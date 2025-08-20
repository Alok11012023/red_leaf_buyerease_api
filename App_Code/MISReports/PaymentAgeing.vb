Imports Microsoft.VisualBasic
Imports System.Web.mail
Imports System.Web
Imports System.Web.Configuration

Public Class PaymentAgeing
    Private MISReportFx As MISReports
    Private ds As DataSet
    Private dtItem, dtTrx As DataTable
    Private dtTemp, dtCol As DataTable

    Private strValue, strValue1, arrParamString(), arrMoreParamInfo(), arrParamText() As String
    Private arrDaysSlab(), strAnchor, strAnchorKey As String
    Private strXCaption(2), strXValue(2), strXValueIDs(2), strXValueIdx(2), strXValueSelIdx(2), strRowDataString As String
    Private strJoinON, strAddOnWhere, strSpecialSelCriteria, strColumnCaptionForValue As String
    Private intReportLevel As Int16
    Private dtDate1, dtDate2 As Date
    Private blnPrintDetail As Boolean
    Private colFinYr As Collection
    Private blnPrintDetails As Boolean
    Private dtFrom, dtTo As Date

    Public Sub New(ByVal objMISRep As MISReports)
        MISReportFx = objMISRep

        ' ---- Selection Criteria ------------------------------------
        arrParamString = MISReportFx.SelectionCriteria.Split("|")
        arrParamText = MISReportFx.SelectionCriteriaText.Split("|")

        If arrParamText.Length < 40 Then ReDim Preserve arrParamText(39)

        If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)
        Dim intLoop As Integer
        For intLoop = 81 To 119
            If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                arrParamString(intLoop) = "'" & Replace(arrParamString(intLoop), ",", "','") & "'"
            End If
        Next

        dtFrom = MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(2), MISReportFx.DateFormat)
        dtTo = MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(3), MISReportFx.DateFormat)

        ' ---- Days Slab ---------------------------------------------
        strValue = Trim(arrParamString(80))
        arrDaysSlab = strValue.Split("~")
        ' ------------------------------------------------------------


        blnPrintDetails = Val(arrParamString(23)) = 1


        ' ------------------------------------------------------------

        ' ---- More Criteria -----------------------------------------
        arrMoreParamInfo = MISReportFx.MoreCriteria.Split("|")
        If arrMoreParamInfo.Length < 10 Then ReDim Preserve arrMoreParamInfo(9)

        ' -- Set Row Data --------------------------------------------------
        strJoinON = SetRowData()
        ' ------------------------------------------------------------------
        ' -- Set Additional Filter Criteria --------------------------------
        strAddOnWhere = GetAdditionalCriteria()
        ' ------------------------------------------------------------------
    End Sub
    Public Sub GenerateMISReport()
        Dim strQry As String
        MISReportFx.ProcessMessage = "Retrieving Data.."

        ' ---- Build Query ----------------------------------------------
        strQry = GetPaymentAgeingQuery()
        ' -- Execute Query ----------------------------------------------
        Try
            ds = MISReportFx.CommonFxn.GetData(strQry)
            dtTemp = ds.Tables(0)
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

        ' -- Generate Report --------------------------------------------
        StockLedgerReport(MISReportFx.OpenMode)
        ' ---------------------------------------------------------------

        ' -- Build Selection Criteria String -------------------------------
        strValue = BuildSelectionCriteriaMIS()
        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        ' ------------------------------------------------------------------

    End Sub




#Region " Format Report "
    Private Sub StockLedgerReport(ByVal intMode As Integer)
        'Dim i, j, k, intColCount As Integer
        'Dim strLastCompanyID, strLastStoreID, strLastItemID, strRowTabString As String
        'Dim dblItemOQty, dblItemOVal, dblItemRQty, dblItemRVal, dblItemIQty, dblItemIVal As Double
        'Dim dblOQty, dblOVal, dblRQty, dblRVal, dblIQty, dblIVal, dblCQty, dblCVal As Double
        'Dim dblGOVal, dblGRVal, dblGIVal As Double
        'Dim blnPrintItemKey As Boolean
        'Dim drTrx() As DataRow

        'intColCount = 5 + IIf(blnShowMinStockLevel, 1, 0) + IIf(blnPrintDetails, 3, 0) + 4 + IIf(blnShowValue, 4, 0)

        '' ============== Print Column Heading ============================================================
        'If InStr("--6--8--", Val(MISReportFx.OpenMode)) < 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
        'StockLedgerHeading(intColCount)
        '' ================================================================================================


        '' ============== Print Report ====================================================================
        'i = 0 : strLastCompanyID = "" : strLastStoreID = "" : strLastItemID = ""
        'dblGOVal = 0 : dblGRVal = 0 : dblGIVal = 0
        'While i < dtItem.Rows.Count              ' Main Loop
        '    dtTrx = Nothing

        '    If blnShowMinStockLevel Or Val(arrParamString(26)) = 11 Then
        '        dtItem.Rows(i).Item("MinStockLevel") = GetMinStockLevel(dtItem.Rows(i).Item("ItemID"), dtItem.Rows(i).Item("ColorID"), dtItem.Rows(i).Item("SizeID"), Val(arrParamString(63)) = 1, Val(arrParamString(64)) = 1)
        '    End If
        '    ' -- Check Status -----------------------------------------------
        '    If InStr("__21__24__", "_" & Format(Val(arrParamString(26)), "00") & "_") > 0 Then      ' 21 or 24 - Check for -ve Stock
        '        If Val(arrParamString(26)) = 24 And IsNothing(dtTrx) Then dtTrx = StockLedgerTrxQuery(dtItem.Rows(i))
        '        blnPrintItemKey = StockLedgerCheckNegativeStock(dtItem.Rows(i), dtTrx)
        '    ElseIf Val(arrParamString(26)) = 11 Then                                                ' 11 - Stock below MIN Levels
        '        blnPrintItemKey = StockLedgerCheckMinStockLevel(dtItem.Rows(i))
        '    Else : blnPrintItemKey = dtItem.Rows(i).Item("YearOpenQty") + dtItem.Rows(i).Item("PeriodOpenQty") <> 0 Or dtItem.Rows(i).Item("PeriodRQty") + dtItem.Rows(i).Item("PeriodIQty") <> 0
        '    End If
        '    ' ---------------------------------------------------------------

        '    If blnPrintItemKey Then
        '        ' -- Print Company ----------------------------------------------
        '        If Trim(dtItem.Rows(i).Item("CompanyName")) <> "" And Trim(arrParamString(81)) = "" And strLastCompanyID <> dtItem.Rows(i).Item("CompanyID") Then
        '            If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
        '                strValue = Trim(dtItem.Rows(i).Item("CompanyName")) & vbTab & vbTab
        '                MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        '            Else
        '                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
        '                MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='5' align=left valign=middle class='BorderLeftSilver BorderTop BorderRight questions Bold'>" & Trim(dtItem.Rows(i).Item("CompanyName")) & "&nbsp;</td>")
        '                For k = 5 To intColCount - 1
        '                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left valign=middle class='BorderTop " & IIf(k < intColCount - 1, "BorderRight", "BorderRightSilver") & " questions Bold'>&nbsp;</td>")
        '                Next
        '                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        '            End If
        '        End If
        '        ' ---------------------------------------------------------------

        '        ' -- Print Store ------------------------------------------------
        '        If Trim(dtItem.Rows(i).Item("StoreName")) <> "" And Trim(arrParamString(82)) = "" And strLastStoreID <> dtItem.Rows(i).Item("StoreID") Then
        '            If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
        '                strValue = Trim(dtItem.Rows(i).Item("StoreName")) & vbTab & vbTab
        '                MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        '            Else
        '                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
        '                MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='5' align=left valign=middle class='BorderLeftSilver BorderTop BorderRight questions Bold'>" & Trim(dtItem.Rows(i).Item("StoreName")) & "&nbsp;</td>")
        '                For k = 5 To intColCount - 1
        '                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left valign=middle class='BorderTop " & IIf(k < intColCount - 1, "BorderRight", "BorderRightSilver") & " questions Bold'>&nbsp;</td>")
        '                Next
        '                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        '            End If
        '        End If
        '        ' ---------------------------------------------------------------

        '        ' -- Calculate Opening Values for the Item Key ------------------
        '        dblItemOQty = (dtItem.Rows(i).Item("YearOpenQty") + dtItem.Rows(i).Item("PeriodOpenQty"))
        '        dblItemOVal = 0
        '        If blnShowValue Then
        '            If IsNothing(dtTrx) Then dtTrx = StockLedgerTrxQuery(dtItem.Rows(i))
        '            strValue = "TrxTypeID = 81 Or intStockDt < " & MISReportFx.CommonFxn.DateCheck.DateToInteger(dtFrom) & ""
        '            dblItemRVal = MISReportFx.FrontObject.ComputeDataTable(dtTrx, "SUM(RVal)", strValue)
        '            dblItemIVal = MISReportFx.FrontObject.ComputeDataTable(dtTrx, "SUM(IVal)", strValue)
        '            If dblItemOQty > 0 Then dblItemOVal = dblItemRVal - dblItemIVal
        '            dblGOVal += dblItemOVal
        '        End If
        '        ' ---------------------------------------------------------------

        '        If Not blnPrintDetails Then     ' Print Summary
        '            ' -- Print Summary ----------------------------------------------
        '            dblItemRVal = 0 : dblItemIVal = 0 : dblCVal = 0
        '            dblCQty = dblItemOQty + dtItem.Rows(i).Item("PeriodRQty") - dtItem.Rows(i).Item("PeriodIQty")
        '            If blnShowValue Then
        '                strValue = "TrxTypeID <> 81 And intStockDt >= " & MISReportFx.CommonFxn.DateCheck.DateToInteger(dtFrom) & " " & _
        '                    " And intStockDt <= " & MISReportFx.CommonFxn.DateCheck.DateToInteger(dtTo) & " "
        '                If dtItem.Rows(i).Item("PeriodRQty") > 0 Then dblItemRVal = MISReportFx.FrontObject.ComputeDataTable(dtTrx, "SUM(RVal)", strValue)
        '                If dtItem.Rows(i).Item("PeriodIQty") > 0 Then dblItemIVal = MISReportFx.FrontObject.ComputeDataTable(dtTrx, "SUM(IVal)", strValue)
        '                If dblCQty > 0 Then dblCVal = dblItemOVal + dblItemRVal - dblItemIVal
        '                dblGRVal += dblItemRVal : dblGIVal += dblItemIVal
        '            End If

        '            ' Build Anchor
        '            strAnchorKey = "60~" & Trim(dtItem.Rows(i).Item("ItemID"))
        '            If Trim(dtItem.Rows(i).Item("CompanyID")) <> "" Then strAnchorKey &= "|81~" & Trim(dtItem.Rows(i).Item("CompanyID")) & "~" & Trim(dtItem.Rows(i).Item("CompanyName"))
        '            If Trim(dtItem.Rows(i).Item("StoreID")) <> "" Then strAnchorKey &= "|82~" & Trim(dtItem.Rows(i).Item("StoreID")) & "~" & Trim(dtItem.Rows(i).Item("StoreName"))
        '            strAnchor = GetAnchorStringSTK078(strAnchorKey, True)

        '            If InStr("--6--8--", Val(MISReportFx.OpenMode)) < 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
        '            strRowTabString = StockLedgerPrintItemKey(dtItem.Rows(i), strAnchor, strLastItemID = Trim(dtItem.Rows(i).Item("ItemID")))
        '            If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
        '                If blnPrintDetails Then strRowTabString &= vbTab & vbTab & vbTab
        '                strRowTabString &= vbTab & IIf(dblItemOQty <> 0, Format(dblItemOQty, "##,##0.##;(##,##0.##)"), "")
        '                If blnShowValue Then strRowTabString &= vbTab & IIf(dblItemOVal > 0, Format(dblItemOVal, "##,##0.##;(##,##0.##)"), "")
        '                strRowTabString &= vbTab & IIf(dtItem.Rows(i).Item("PeriodRQty") <> 0, Format(dtItem.Rows(i).Item("PeriodRQty"), "##,##0.##;(##,##0.##)"), "")
        '                If blnShowValue Then strRowTabString &= vbTab & IIf(dblItemRVal > 0, Format(dblItemRVal, "##,##0.##;(##,##0.##)"), "")
        '                strRowTabString &= vbTab & IIf(dtItem.Rows(i).Item("PeriodIQty") <> 0, Format(dtItem.Rows(i).Item("PeriodIQty"), "##,##0.##;(##,##0.##)"), "")
        '                If blnShowValue Then strRowTabString &= vbTab & IIf(dblItemIVal > 0, Format(dblItemIVal, "##,##0.##;(##,##0.##)"), "")
        '                strRowTabString &= vbTab & IIf(dblCQty <> 0, Format(dblCQty, "##,##0.##;(##,##0.##)"), "")
        '                If blnShowValue Then strRowTabString &= vbTab & IIf(dblCVal > 0, Format(dblCVal, "##,##0.##;(##,##0.##)"), "")
        '                MISReportFx.PutValue(MISReportFx.OpenMode, strRowTabString)
        '            Else
        '                If blnPrintDetails Then     ' Print Details
        '                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='5%' align=left valign=top class='BorderTop BorderRight questions'>&nbsp;</td>")
        '                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='5%' align=left valign=top class='BorderTop BorderRight questions'>&nbsp;</td>")
        '                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=left valign=top class='BorderTop BorderRight questions'>&nbsp;</td>")
        '                End If
        '                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=right valign=top class='BorderTop BorderRight questions'>" & strAnchor & "<span " & IIf(dblItemOQty < 0, " style='color:red'", "") & ">" & IIf(dblItemOQty <> 0, Format(dblItemOQty, "##,##0.##;(##,##0.##)"), "") & "</span></a>&nbsp;</td>")
        '                If blnShowValue Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=right valign=top class='BorderTop BorderRight questions'>" & strAnchor & IIf(dblItemOVal > 0, Format(dblItemOVal, "##,##0.00;(##,##0.00)"), "") & "</a>&nbsp;</td>")
        '                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=right valign=top class='BorderTop BorderRight questions'>" & strAnchor & IIf(dtItem.Rows(i).Item("PeriodRQty") > 0, Format(dtItem.Rows(i).Item("PeriodRQty"), "##,##0.##;(##,##0.##)"), "") & "</a>&nbsp;</td>")
        '                If blnShowValue Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=right valign=top class='BorderTop BorderRight questions'>" & strAnchor & IIf(dblItemRVal > 0, Format(dblItemRVal, "##,##0.00;(##,##0.00)"), "") & "</a>&nbsp;</td>")
        '                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=right valign=top class='BorderTop BorderRight questions'>" & strAnchor & IIf(dtItem.Rows(i).Item("PeriodIQty") > 0, Format(dtItem.Rows(i).Item("PeriodIQty"), "##,##0.##;(##,##0.##)"), "") & "</a>&nbsp;</td>")
        '                If blnShowValue Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=right valign=top class='BorderTop BorderRight questions'>" & strAnchor & IIf(dblItemIVal > 0, Format(dblItemIVal, "##,##0.00;(##,##0.00)"), "") & "</a>&nbsp;</td>")
        '                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=right valign=top class='BorderTop " & IIf(blnShowValue, "BorderRight", "BorderRightSilver") & " questions'>" & strAnchor & "<span " & IIf(dblCQty < 0, " style='color:red'", "") & ">" & IIf(dblCQty <> 0, Format(dblCQty, "##,##0.##;(##,##0.##)"), "") & "</span></a>&nbsp;</td>")
        '                If blnShowValue Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=right valign=top class='BorderTop BorderRightSilver questions'>" & strAnchor & IIf(dblCVal > 0, Format(dblCVal, "##,##0.00;(##,##0.00)"), "") & "</a>&nbsp;</td>")
        '                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        '            End If
        '            ' ---------------------------------------------------------------

        '        ElseIf dtItem.Rows(i).Item("YearOpenQty") + dtItem.Rows(i).Item("PeriodOpenQty") <> 0 And dtItem.Rows(i).Item("PeriodRQty") + dtItem.Rows(i).Item("PeriodIQty") = 0 Then
        '            ' -- Print Detail with No Transaction ---------------------------
        '            ' Build Anchor
        '            strAnchor = ""
        '            If InStr("--6--8--", Val(MISReportFx.OpenMode)) < 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
        '            strRowTabString = StockLedgerPrintItemKey(dtItem.Rows(i), strAnchor, strLastItemID = Trim(dtItem.Rows(i).Item("ItemID")))
        '            If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
        '                If blnPrintDetails Then strRowTabString &= vbTab & vbTab & vbTab
        '                strRowTabString &= vbTab & IIf(dblItemOQty <> 0, Format(dblItemOQty, "##,##0.##;(##,##0.##)"), "")
        '                If blnShowValue Then strRowTabString &= vbTab & IIf(dblItemOVal > 0, Format(dblItemOVal, "##,##0.##;(##,##0.##)"), "")
        '                strRowTabString &= vbTab
        '                If blnShowValue Then strRowTabString &= vbTab
        '                strRowTabString &= vbTab
        '                If blnShowValue Then strRowTabString &= vbTab
        '                strRowTabString &= vbTab & IIf(dblItemOQty <> 0, Format(dblItemOQty, "##,##0.##;(##,##0.##)"), "")
        '                If blnShowValue Then strRowTabString &= vbTab & IIf(dblItemOVal > 0, Format(dblItemOVal, "##,##0.##;(##,##0.##)"), "")
        '                MISReportFx.PutValue(MISReportFx.OpenMode, strRowTabString)
        '            Else
        '                If blnPrintDetails Then     ' Print Details
        '                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='5%' align=left valign=top class='BorderTop BorderRight questions'>&nbsp;</td>")
        '                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='5%' align=left valign=top class='BorderTop BorderRight questions'>&nbsp;</td>")
        '                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=left valign=top class='BorderTop BorderRight questions'>&nbsp;</td>")
        '                End If
        '                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=right valign=top class='BorderTop BorderRight questions'>" & strAnchor & "<span " & IIf(dblItemOQty < 0, " style='color:red'", "") & ">" & IIf(dblItemOQty <> 0, Format(dblItemOQty, "##,##0.##;(##,##0.##)"), "") & "</span></a>&nbsp;</td>")
        '                If blnShowValue Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=right valign=top class='BorderTop BorderRight questions'>" & IIf(dblItemOVal > 0, Format(dblItemOVal, "##,##0.00;(##,##0.00)"), "") & "</a>&nbsp;</td>")
        '                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=right valign=top class='BorderTop BorderRight questions'>&nbsp;</td>")
        '                If blnShowValue Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=right valign=top class='BorderTop BorderRight questions'>&nbsp;</td>")
        '                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=right valign=top class='BorderTop BorderRight questions'>&nbsp;</td>")
        '                If blnShowValue Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=right valign=top class='BorderTop BorderRight questions'>&nbsp;</td>")
        '                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=right valign=top class='BorderTop " & IIf(blnShowValue, "BorderRight", "BorderRightSilver") & " questions'>" & strAnchor & "<span " & IIf(dblItemOQty < 0, " style='color:red'", "") & ">" & IIf(dblItemOQty <> 0, Format(dblItemOQty, "##,##0.##;(##,##0.##)"), "") & "</span></a>&nbsp;</td>")
        '                If blnShowValue Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=right valign=top class='BorderTop BorderRightSilver questions'>" & IIf(dblItemOVal > 0, Format(dblItemOVal, "##,##0.00;(##,##0.00)"), "") & "</a>&nbsp;</td>")
        '                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        '            End If
        '            ' ---------------------------------------------------------------
        '        Else
        '            If IsNothing(dtTrx) Then dtTrx = StockLedgerTrxQuery(dtItem.Rows(i))
        '            strValue = "TrxTypeID <> 81 And intStockDt >= " & MISReportFx.CommonFxn.DateCheck.DateToInteger(dtFrom) & " " & _
        '                " And intStockDt <= " & MISReportFx.CommonFxn.DateCheck.DateToInteger(dtTo) & ""
        '            drTrx = dtTrx.Select(strValue, "intStockDt, recType")

        '            dblOQty = dblItemOQty : dblOVal = dblItemOVal
        '            dblItemRQty = 0 : dblItemRVal = 0 : dblItemIQty = 0 : dblItemIVal = 0
        '            For j = 0 To drTrx.Length - 1

        '                dblRQty = drTrx(j).Item("RQty") : dblRVal = IIf(dblRQty > 0, drTrx(j).Item("RVal"), 0)
        '                dblIQty = drTrx(j).Item("IQty") : dblIVal = IIf(dblIQty > 0, drTrx(j).Item("IVal"), 0)
        '                dblCQty = dblOQty + dblRQty - dblIQty : dblCVal = IIf(dblCQty > 0, dblOVal + dblRVal - dblIVal, 0)

        '                dblItemRQty += dblRQty : dblItemRVal += dblRVal
        '                dblItemIQty += dblIQty : dblItemIVal += dblIVal

        '                ' -- Build Anchor ----------------------------------------------
        '                strAnchor = ""
        '                strAnchorKey = "<a class='questions' href='javascript:CallForm(" _
        '                    & Chr(34) & "CHLNENT" & Chr(34) & ", " _
        '                    & Chr(34) & Trim(drTrx(j).Item("ChallanHdrID")) & Chr(34) & ", " _
        '                    & Chr(34) & ", " & Chr(34) & ", " & Chr(34) & Chr(34) & ")'>"
        '                ' ---------------------------------------------------------------

        '                ' -- Print Detail with Transaction ------------------------------
        '                If InStr("--6--8--", Val(MISReportFx.OpenMode)) < 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
        '                strRowTabString = StockLedgerPrintItemKey(dtItem.Rows(i), strAnchor, strLastItemID = Trim(dtItem.Rows(i).Item("ItemID")), j > 0)

        '                If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
        '                    If blnPrintDetails Then
        '                        strRowTabString &= vbTab & Trim(drTrx(j).Item("ChallanNo")) _
        '                            & vbTab & MISReportFx.CommonFxn.DateCheck.DateToString(drTrx(j).Item("StockDt"), MISReportFx.DateFormat, False, False) _
        '                            & vbTab & Trim(drTrx(j).Item("Particulars"))
        '                    End If
        '                    strRowTabString &= vbTab & IIf(dblOQty <> 0, Format(dblOQty, "##,##0.##;(##,##0.##)"), "")
        '                    If blnShowValue Then strRowTabString &= vbTab & IIf(dblOVal > 0, Format(dblOVal, "##,##0.##;(##,##0.##)"), "")
        '                    strRowTabString &= vbTab & IIf(dblRQty <> 0, Format(dblRQty, "##,##0.##;(##,##0.##)"), "")
        '                    If blnShowValue Then strRowTabString &= vbTab & IIf(dblRVal > 0, Format(dblRVal, "##,##0.##;(##,##0.##)"), "")
        '                    strRowTabString &= vbTab & IIf(dblIQty <> 0, Format(dblIQty, "##,##0.##;(##,##0.##)"), "")
        '                    If blnShowValue Then strRowTabString &= vbTab & IIf(dblIVal > 0, Format(dblIVal, "##,##0.##;(##,##0.##)"), "")
        '                    strRowTabString &= vbTab & IIf(dblCQty <> 0, Format(dblCQty, "##,##0.##;(##,##0.##)"), "")
        '                    If blnShowValue Then strRowTabString &= vbTab & IIf(dblCVal > 0, Format(dblCVal, "##,##0.##;(##,##0.##)"), "")
        '                    MISReportFx.PutValue(MISReportFx.OpenMode, strRowTabString)
        '                Else
        '                    If blnPrintDetails Then     ' Print Details
        '                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='5%' align=left valign=top class='BorderTop BorderRight questions'>" & strAnchorKey & Trim(drTrx(j).Item("ChallanNo")) & "</a>&nbsp;</td>")
        '                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='5%' align=left valign=top class='BorderTop BorderRight questions'>" & strAnchorKey & MISReportFx.CommonFxn.DateCheck.DateToString(drTrx(j).Item("StockDt"), MISReportFx.DateFormat, False, False) & "</a>&nbsp;</td>")
        '                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=left valign=top class='BorderTop BorderRight questions'>" & strAnchorKey & Trim(drTrx(j).Item("Particulars")) & "</a>&nbsp;</td>")
        '                    End If

        '                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=right valign=top class='BorderTop BorderRight questions'>" & strAnchor & "<span " & IIf(dblOQty < 0, " style='color:red'", "") & ">" & IIf(dblOQty <> 0, Format(dblOQty, "##,##0.##;(##,##0.##)"), "") & "</span></a>&nbsp;</td>")
        '                    If blnShowValue Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=right valign=top class='BorderTop BorderRight questions'>" & strAnchor & IIf(dblOVal > 0, Format(dblOVal, "##,##0.00;(##,##0.00)"), "") & "</a>&nbsp;</td>")
        '                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=right valign=top class='BorderTop BorderRight questions'>" & strAnchor & IIf(dblRQty > 0, Format(dblRQty, "##,##0.##;(##,##0.##)"), "") & "</a>&nbsp;</td>")
        '                    If blnShowValue Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=right valign=top class='BorderTop BorderRight questions'>" & IIf(dblRVal > 0, Format(dblRVal, "##,##0.00;(##,##0.00)"), "") & "</a>&nbsp;</td>")
        '                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=right valign=top class='BorderTop BorderRight questions'>" & strAnchor & IIf(dblIQty > 0, Format(dblIQty, "##,##0.##;(##,##0.##)"), "") & "</a>&nbsp;</td>")
        '                    If blnShowValue Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=right valign=top class='BorderTop BorderRight questions'>" & strAnchor & IIf(dblIVal > 0, Format(dblIVal, "##,##0.00;(##,##0.00)"), "") & "</a>&nbsp;</td>")
        '                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=right valign=top class='BorderTop " & IIf(blnShowValue, "BorderRight", "BorderRightSilver") & " questions'>" & strAnchor & "<span " & IIf(dblCQty < 0, " style='color:red'", "") & ">" & IIf(dblCQty <> 0, Format(dblCQty, "##,##0.##;(##,##0.##)"), "") & "</span></a>&nbsp;</td>")
        '                    If blnShowValue Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=right valign=top class='BorderTop BorderRightSilver questions'>" & strAnchor & IIf(dblCVal > 0, Format(dblCVal, "##,##0.00;(##,##0.00)"), "") & "</a>&nbsp;</td>")
        '                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        '                End If
        '                ' ---------------------------------------------------------------
        '                dblOQty = dblCQty : dblOVal = dblCVal
        '            Next

        '            ' -- Print Item Totals ------------------------------------------
        '            dblGRVal += dblItemRVal : dblGIVal += dblItemIVal
        '            If drTrx.Length > 1 Then
        '                dblCQty = dblItemOQty + dblItemRQty - dblItemIQty
        '                dblCVal = IIf(dblCQty > 0, dblItemOVal + dblItemRVal - dblItemIVal, 0)

        '                ' Build Anchor
        '                strAnchor = ""
        '                If InStr("--6--8--", Val(MISReportFx.OpenMode)) < 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
        '                strRowTabString = StockLedgerPrintItemKey(dtItem.Rows(i), strAnchor, strLastItemID = Trim(dtItem.Rows(i).Item("ItemID")), True)
        '                If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
        '                    If blnPrintDetails Then strRowTabString &= vbTab & "Summary" & vbTab & vbTab
        '                    strRowTabString &= vbTab & IIf(dblItemOQty <> 0, Format(dblItemOQty, "##,##0.##;(##,##0.##)"), "")
        '                    If blnShowValue Then strRowTabString &= vbTab & IIf(dblItemOVal > 0, Format(dblItemOVal, "##,##0.##;(##,##0.##)"), "")
        '                    strRowTabString &= vbTab & IIf(dblItemRQty <> 0, Format(dblItemRQty, "##,##0.##;(##,##0.##)"), "")
        '                    If blnShowValue Then strRowTabString &= vbTab & IIf(dblItemRVal > 0, Format(dblItemRVal, "##,##0.##;(##,##0.##)"), "")
        '                    strRowTabString &= vbTab & IIf(dblItemIQty <> 0, Format(dblItemIQty, "##,##0.##;(##,##0.##)"), "")
        '                    If blnShowValue Then strRowTabString &= vbTab & IIf(dblItemIVal > 0, Format(dblItemIVal, "##,##0.##;(##,##0.##)"), "")
        '                    strRowTabString &= vbTab & IIf(dblCQty <> 0, Format(dblCQty, "##,##0.##;(##,##0.##)"), "")
        '                    If blnShowValue Then strRowTabString &= vbTab & IIf(dblCVal > 0, Format(dblCVal, "##,##0.##;(##,##0.##)"), "")
        '                    MISReportFx.PutValue(MISReportFx.OpenMode, strRowTabString)
        '                Else
        '                    If blnPrintDetails Then     ' Print Details
        '                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='20%' colspan='3' align=left valign=top class='BorderTop BorderRight questions Bold'>&nbsp;Summary&nbsp;</td>")
        '                    End If

        '                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=right valign=top class='BorderTop BorderRight questions Bold'>" & strAnchor & "<span " & IIf(dblItemOQty < 0, " style='color:red'", "") & ">" & IIf(dblItemOQty <> 0, Format(dblItemOQty, "##,##0.##;(##,##0.##)"), "") & "</span></a>&nbsp;</td>")
        '                    If blnShowValue Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=right valign=top class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblItemOVal > 0, Format(dblItemOVal, "##,##0.00;(##,##0.00)"), "") & "</a>&nbsp;</td>")
        '                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=right valign=top class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblItemRQty > 0, Format(dblItemRQty, "##,##0.##;(##,##0.##)"), "") & "</a>&nbsp;</td>")
        '                    If blnShowValue Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=right valign=top class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblItemRVal > 0, Format(dblItemRVal, "##,##0.00;(##,##0.00)"), "") & "</a>&nbsp;</td>")
        '                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=right valign=top class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblItemIQty > 0, Format(dblItemIQty, "##,##0.##;(##,##0.##)"), "") & "</a>&nbsp;</td>")
        '                    If blnShowValue Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=right valign=top class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblItemIVal > 0, Format(dblItemIVal, "##,##0.00;(##,##0.00)"), "") & "</a>&nbsp;</td>")
        '                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=right valign=top class='BorderTop " & IIf(blnShowValue, "BorderRight", "BorderRightSilver") & " questions Bold'>" & strAnchor & "<span " & IIf(dblCQty < 0, " style='color:red'", "") & ">" & IIf(dblCQty <> 0, Format(dblCQty, "##,##0.##;(##,##0.##)"), "") & "</span></a>&nbsp;</td>")
        '                    If blnShowValue Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=right valign=top class='BorderTop BorderRightSilver questions Bold'>" & strAnchor & IIf(dblCVal > 0, Format(dblCVal, "##,##0.00;(##,##0.00)"), "") & "</a>&nbsp;</td>")
        '                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        '                End If
        '            End If
        '            ' ---------------------------------------------------------------
        '        End If

        '        strLastCompanyID = dtItem.Rows(i).Item("CompanyID")
        '        strLastStoreID = dtItem.Rows(i).Item("StoreID")
        '        strLastItemID = dtItem.Rows(i).Item("ItemID")
        '    End If

        '    i += 1
        'End While

        '' -- Print Grand Total ------------------------------------------
        'If blnShowValue And dtItem.Rows.Count > 0 And (dblGOVal + dblGRVal + dblGIVal) > 0 Then
        '    dblCVal = dblGOVal + dblGRVal - dblGIVal

        '    ' Build Anchor
        '    strAnchor = ""
        '    If Not blnPrintDetails Then strAnchor = GetAnchorStringSTK078("", True)

        '    If InStr("--6--8--", Val(MISReportFx.OpenMode)) < 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
        '    strRowTabString = StockLedgerPrintItemKey(dtItem.Rows(0), strAnchor, True, True)
        '    If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
        '        If blnPrintDetails Then strRowTabString &= vbTab & vbTab & vbTab
        '        strRowTabString &= vbTab
        '        If blnShowValue Then strRowTabString &= vbTab & IIf(dblGOVal > 0, Format(dblGOVal, "##,##0.##;(##,##0.##)"), "")
        '        strRowTabString &= vbTab
        '        If blnShowValue Then strRowTabString &= vbTab & IIf(dblGRVal > 0, Format(dblGRVal, "##,##0.##;(##,##0.##)"), "")
        '        strRowTabString &= vbTab
        '        If blnShowValue Then strRowTabString &= vbTab & IIf(dblGIVal > 0, Format(dblGIVal, "##,##0.##;(##,##0.##)"), "")
        '        strRowTabString &= vbTab
        '        If blnShowValue Then strRowTabString &= vbTab & IIf(dblCVal > 0, Format(dblCVal, "##,##0.##;(##,##0.##)"), "")
        '        MISReportFx.PutValue(MISReportFx.OpenMode, strRowTabString)
        '    Else
        '        If blnPrintDetails Then     ' Print Details
        '            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='20%' colspan='3' align=left valign=top class='BorderTop BorderRightWhite questions Bold'>&nbsp;Grand Total&nbsp;</td>")
        '        End If
        '        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=right valign=top class='BorderTop BorderRightWhite questions Bold'>&nbsp;</td>")
        '        If blnShowValue Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=right valign=top class='BorderTop BorderRightWhite questions Bold'>" & strAnchor & IIf(dblGOVal > 0, Format(dblGOVal, "##,##0.00;(##,##0.00)"), "") & "</a>&nbsp;</td>")
        '        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=right valign=top class='BorderTop BorderRightWhite questions Bold'>&nbsp;</td>")
        '        If blnShowValue Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=right valign=top class='BorderTop BorderRightWhite questions Bold'>" & strAnchor & IIf(dblGRVal > 0, Format(dblGRVal, "##,##0.00;(##,##0.00)"), "") & "</a>&nbsp;</td>")
        '        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=right valign=top class='BorderTop BorderRightWhite questions Bold'>&nbsp;</td>")
        '        If blnShowValue Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=right valign=top class='BorderTop BorderRightWhite questions Bold'>" & strAnchor & IIf(dblGIVal > 0, Format(dblGIVal, "##,##0.00;(##,##0.00)"), "") & "</a>&nbsp;</td>")
        '        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=right valign=top class='BorderTop BorderRightWhite questions Bold'>&nbsp;</td>")
        '        If blnShowValue Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=right valign=top class='BorderTop BorderRightSilver questions Bold'>" & strAnchor & IIf(dblCVal > 0, Format(dblCVal, "##,##0.00;(##,##0.00)"), "") & "</a>&nbsp;</td>")
        '        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        '    End If
        'End If
        '' ---------------------------------------------------------------
        '' ================================================================================================

        'If InStr("--6--8--", Val(MISReportFx.OpenMode)) < 1 Then
        '    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td colspan='" & intColCount & "' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
        '    MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
        'End If

    End Sub
    Private Function StockLedgerPrintItemKey(ByVal drItem As DataRow, ByVal strAnchorString As String, ByVal blnItemRepeat As Boolean, Optional ByVal blnItemKeyRepeat As Boolean = False) As String
        Dim intWidth, intColSpan As Integer
        Dim strRowString, strItemAnchor As String

        intWidth = 20 : intColSpan = 1
        If Val(arrParamString(63)) <> 1 Then intWidth += 6 : intColSpan += 1 ' Color
        If Val(arrParamString(64)) <> 1 Then intWidth += 4 : intColSpan += 1 ' Size
        If Val(arrParamString(65)) <> 1 Then intWidth += 6 : intColSpan += 1 ' Expiry Date

        strRowString = ""

        strItemAnchor = "<a class='questions' href='javascript:CallForm(" _
            & Chr(34) & "SET" & Chr(34) & ", " _
            & Chr(34) & Trim(drItem.Item("ItemID")) & Chr(34) & ", " _
            & Chr(34) & ", " & Chr(34) & ", " & Chr(34) & Chr(34) & ")'>"

        ' -- Item No. ---------------------------------------------------
        strValue1 &= IIf(blnItemRepeat Or blnItemKeyRepeat, "", MISReportFx.FrontObject.removeZeros(drItem.Item("ItemNo"), 2))
        If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then        ' Item No.
            strRowString &= IIf(blnItemRepeat Or blnItemKeyRepeat, "", MISReportFx.FrontObject.removeZeros(drItem.Item("ItemNo"), 2))
        Else
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=Left valign=top class='BorderLeftSilver " & IIf(blnItemRepeat Or blnItemKeyRepeat, "", "BorderTop ") & "BorderRight questions'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, IIf(blnPrintDetails, strItemAnchor, strAnchorString) & IIf(blnItemRepeat Or blnItemKeyRepeat, "&nbsp;", MISReportFx.FrontObject.removeZeros(drItem.Item("ItemNo"), 2)) & "</a></td>")
        End If
        ' ---------------------------------------------------------------

        ' -- Item Description -------------------------------------------
        If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then        ' Item No.
            strRowString &= vbTab & IIf(blnItemRepeat Or blnItemKeyRepeat Or Trim(drItem.Item("ItemDescr")) = "", "", Replace(Replace(Trim(drItem.Item("ItemDescr")), Chr(10), ""), Chr(13), " "))
        Else
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='" & Format(intWidth, "0") & "%' colspan='" & Format(intColSpan, "0") & "' align=Left valign=top class='" & IIf(blnItemRepeat Or blnItemKeyRepeat, "", "BorderTop ") & "BorderRight questions'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, IIf(blnPrintDetails, strItemAnchor, strAnchorString) & IIf(blnItemRepeat Or blnItemKeyRepeat Or Trim(drItem.Item("ItemDescr")) = "", "&nbsp;", Replace(Replace(Trim(drItem.Item("ItemDescr")), Chr(10), ""), Chr(13), "<br />")) & "</a></td>")
        End If
        ' ---------------------------------------------------------------

        ' -- Color ------------------------------------------------------
        If Val(arrParamString(63)) = 1 Then
            If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                strRowString &= vbTab & IIf(blnItemKeyRepeat Or Trim(drItem.Item("ColorDescr")) = "", "", Trim(drItem.Item("ColorDescr")))
            Else
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=Left valign=top class='" & IIf(blnItemKeyRepeat, "", "BorderTop ") & "BorderRight questions'>")
                MISReportFx.PutValue(MISReportFx.OpenMode, IIf(blnPrintDetails, "", strAnchorString) & IIf(blnItemKeyRepeat Or Trim(drItem.Item("ColorDescr")) = "", "&nbsp;", Trim(drItem.Item("ColorDescr"))) & "</a></td>")
            End If
        End If
        ' ---------------------------------------------------------------

        ' -- Size -------------------------------------------------------
        If Val(arrParamString(64)) = 1 Then
            If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                strRowString &= vbTab & IIf(blnItemKeyRepeat Or Trim(drItem.Item("SizeDescr")) = "", "", Trim(drItem.Item("SizeDescr")))
            Else
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=Left valign=top class='" & IIf(blnItemKeyRepeat, "", "BorderTop ") & "BorderRight questions'>")
                MISReportFx.PutValue(MISReportFx.OpenMode, IIf(blnPrintDetails, "", strAnchorString) & IIf(blnItemKeyRepeat Or Trim(drItem.Item("SizeDescr")) = "", "&nbsp;", Trim(drItem.Item("SizeDescr"))) & "</a></td>")
            End If
        End If
        ' ---------------------------------------------------------------

        ' -- Expiry Date ------------------------------------------------
        If Val(arrParamString(65)) = 1 Then
            If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                strRowString &= vbTab & IIf(blnItemKeyRepeat Or IsDBNull(drItem.Item("ExpiryDt")), "", MISReportFx.CommonFxn.DateCheck.DateToString(drItem.Item("ExpiryDt"), MISReportFx.DateFormat, True, False))
            Else
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=Left valign=top class='" & IIf(blnItemKeyRepeat, "", "BorderTop ") & "BorderRight questions'>")
                MISReportFx.PutValue(MISReportFx.OpenMode, IIf(blnPrintDetails, "", strAnchorString) & IIf(blnItemKeyRepeat Or IsDBNull(drItem.Item("ExpiryDt")), "&nbsp;", MISReportFx.CommonFxn.DateCheck.DateToString(drItem.Item("ExpiryDt"), MISReportFx.DateFormat, True, False)) & "</a></td>")
            End If
        End If
        ' ---------------------------------------------------------------

        '' -- Min Stock Level --------------------------------------------
        'If blnShowMinStockLevel Then
        '    If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
        '        strRowString &= vbTab & IIf(blnItemKeyRepeat Or drItem.Item("MinStockLevel") > 0, Format(drItem.Item("MinStockLevel"), "##,##0.##"), "")
        '    Else
        '        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=right valign=top class='" & IIf(blnItemKeyRepeat, "", "BorderTop ") & "BorderRight questions'>")
        '        MISReportFx.PutValue(MISReportFx.OpenMode, strItemAnchor & IIf(blnItemKeyRepeat, "", IIf(drItem.Item("MinStockLevel") > 0, Format(drItem.Item("MinStockLevel"), "##,##0.##"), "-")) & "</a>&nbsp;</td>")
        '    End If
        'End If
        ' ---------------------------------------------------------------

        Return strRowString
    End Function
    Private Sub StockLedgerHeading(ByVal intColCount As Integer)
        Dim intWidth, intColSpan As Integer
        Dim strReportCaption, strCompanyName, strStoreName, strPeriodCriteria As String

        ' ============== Print Report Caption ============================================================
        ' -- Get Company ------------------------------------------------
        If Trim(arrParamString(81)) <> "" Then       ' Filter for a Company
            strCompanyName = MISReportFx.FrontObject.RetrieveInfo("AssoHeader", "pRowID = " & Trim(arrParamString(81)) & "", "DisplayName")
        ElseIf Val(arrParamString(61)) <> 1 Then             ' All Companies
            strCompanyName = MISReportFx.CommonFxn.Company.Company.Item("CompanyName")
        Else : strCompanyName = ""
        End If
        ' ---------------------------------------------------------------

        ' -- Get Store --------------------------------------------------
        If Trim(arrParamString(82)) <> "" Then       ' Filter for a Store
            strStoreName = MISReportFx.FrontObject.RetrieveInfo("GenMst", "pGenRowID = " & Trim(arrParamString(82)) & "", "MainDescr")
        Else : strStoreName = ""
        End If
        ' ---------------------------------------------------------------

        ' -- Print ------------------------------------------------------
        strReportCaption = Trim(strCompanyName) & IIf(Trim(strCompanyName) <> "" And Trim(strStoreName) <> "", " - ", "") & Trim(strStoreName)
        If Trim(strReportCaption) <> "" Then
            If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                strValue = Trim(strReportCaption) & vbTab & vbTab
                MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
            Else
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='" & intColCount & "' align=left valign=middle class='questions Bold'>" & Trim(strReportCaption) & "&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            End If
        End If
        ' ---------------------------------------------------------------

        ' -- Print Period -----------------------------------------------
        strPeriodCriteria = "For the " & MISReportFx.CommonFxn.DateCheck.GetDateRange(Trim(arrParamString(2)), Trim(arrParamString(3)), MISReportFx.DateFormat, True)
        If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
            strValue = MISReportFx.ReportName & " " & Trim(strPeriodCriteria) & vbTab & vbTab
            MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        Else
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='" & intColCount & "' align=left valign=middle class='questions Bold'>&nbsp;" & Trim(strPeriodCriteria) & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        End If
        ' ---------------------------------------------------------------
        ' ================================================================================================

        ' ============== Print Column Heading ============================================================
        'If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
        '    strValue = "Item" & vbTab & "Description" _
        '        & IIf(Val(arrParamString(63)) = 1, vbTab & "Color", "") _
        '        & IIf(Val(arrParamString(64)) = 1, vbTab & "Size", "") _
        '        & IIf(Val(arrParamString(65)) = 1, vbTab & "Expiry Date", "")
        '    If blnShowMinStockLevel Then strValue &= vbTab & "Min Stock Level"
        '    If blnPrintDetails Then     ' Print Details
        '        strValue &= vbTab & "Challan No." & vbTab & "Date" & vbTab & "Particulars"
        '    End If
        '    strValue &= vbTab & "Opening" & IIf(blnShowValue, vbTab & "Opening", "") _
        '        & vbTab & "Receipt" & IIf(blnShowValue, vbTab & "Receipt", "") _
        '        & vbTab & "Issue" & IIf(blnShowValue, vbTab & "Issue", "") _
        '        & vbTab & "Closing" & IIf(blnShowValue, vbTab & "Closing", "")
        '    MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

        '    If blnShowValue Then
        '        strValue = "" & vbTab & "" _
        '            & IIf(Val(arrParamString(63)) = 1, vbTab & "", "") _
        '            & IIf(Val(arrParamString(64)) = 1, vbTab & "", "") _
        '            & IIf(Val(arrParamString(65)) = 1, vbTab & "", "")
        '        If blnShowMinStockLevel Then strValue &= vbTab & ""
        '        If blnPrintDetails Then     ' Print Details
        '            strValue &= vbTab & "" & vbTab & "" & vbTab & ""
        '        End If
        '        strValue &= vbTab & "Qty" & vbTab & "Value" _
        '            & vbTab & "Qty" & vbTab & "Value" _
        '            & vbTab & "Qty" & vbTab & "Value" _
        '            & vbTab & "Qty" & vbTab & "Value"
        '        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        '    End If
        'Else
        '    intWidth = 24 : intColSpan = 2
        '    If Val(arrParamString(63)) <> 1 Then intWidth += 6 : intColSpan += 1
        '    If Val(arrParamString(64)) <> 1 Then intWidth += 4 : intColSpan += 1
        '    If Val(arrParamString(65)) <> 1 Then intWidth += 6 : intColSpan += 1

        '    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
        '    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='" & intWidth & "%' colspan='" & intColSpan & "' " & IIf(blnShowValue, "rowspan='2'", "") & " align=center valign=middle class='silver BorderLeftSilver BorderTopSilver BorderRightWhite questions Bold'>Item</td>")
        '    If Val(arrParamString(63)) = 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' " & IIf(blnShowValue, "rowspan='2'", "") & " align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Color</td>")
        '    If Val(arrParamString(64)) = 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' " & IIf(blnShowValue, "rowspan='2'", "") & " align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Size</td>")
        '    If Val(arrParamString(65)) = 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' " & IIf(blnShowValue, "rowspan='2'", "") & " align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Expiry Date</td>")
        '    If blnShowMinStockLevel Then
        '        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' " & IIf(blnShowValue, "rowspan='2'", "") & " align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Minimum<br />Stock<br />Level</td>")
        '    End If
        '    If blnPrintDetails Then     ' Print Details
        '        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='5%' " & IIf(blnShowValue, "rowspan='2'", "") & " align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Challan No.</td>")
        '        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='5%' " & IIf(blnShowValue, "rowspan='2'", "") & " align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Date</td>")
        '        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' " & IIf(blnShowValue, "rowspan='2'", "") & " align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Particulars</td>")
        '    End If
        '    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' " & IIf(blnShowValue, "colspan='2'", "") & " align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Opening</td>")
        '    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' " & IIf(blnShowValue, "colspan='2'", "") & " align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Receipts</td>")
        '    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' " & IIf(blnShowValue, "colspan='2'", "") & " align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Issues</td>")
        '    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' " & IIf(blnShowValue, "colspan='2'", "") & " align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Closing</td>")
        '    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

        '    If blnShowValue Then
        '        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
        '        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questions Bold'>Qty</td>")
        '        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questions Bold'>Value</td>")
        '        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questions Bold'>Qty</td>")
        '        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questions Bold'>Value</td>")
        '        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questions Bold'>Qty</td>")
        '        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questions Bold'>Value</td>")
        '        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questions Bold'>Qty</td>")
        '        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=center valign=middle class='silver BorderTopWhite BorderRightSilver questions Bold'>Value</td>")
        '        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        '    End If
        'End If
        '' ================================================================================================


    End Sub
#End Region

#Region " Build Query "
    Private Function GetPaymentAgeingQuery() As String
        Dim strQuery, strView, strDateField, strWhere As String
        Dim strGroupBy, strSelect As String

        strDateField = "" : strWhere = ""

        '----Where Clause-----------------------------------------------------------
        strWhere = " And iHdr.AWBNO is Not Null and VesselHeader.ACTETD is Not Null "
        strDateField = "ISNULL(iHdr.PaymentDueDt,VesselHeader.ACTETD) "
        If Val(arrParamString(26)) = 1 Then    'Payment Received
            strWhere &= " And IsNulL(iHdr.vPaid,0) >   abs(IsNulL(iHdr.vInvoiceValue, 0)- IsNulL(iHdr.vPaid,0)-Isnull((Select Sum(AdjustNow) From ClaimAdjustDtl Where ClaimAdjustDtl.InvID = iHdr.pRowID), 0))"
        ElseIf Val(arrParamString(26)) = 2 Then  'Payment Due
            strWhere &= " And abs(IsNulL(iHdr.vInvoiceValue, 0)- IsNulL(iHdr.vPaid,0)-Isnull((Select Sum(AdjustNow) From ClaimAdjustDtl Where ClaimAdjustDtl.InvID = iHdr.pRowID), 0)) > IsNulL(iHdr.vPaid,0) "
        Else
            strWhere &= ""
        End If

        If Trim(strDateField) <> "" Then
            strWhere &= " And " & strDateField & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                " And DateAdd(d, -1, " & strDateField & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
        End If
        '---------------------------------------------------------------------------

        ' -- Build Query ---------------------------------------------------
        strView = " Select "
        'If blnPrintDetail Then
        '    strView &= " Select ItemHdr.ItemSet, ItemHdr.CustomerItemRef,ItemHdr.CustomerItemRef2, ItemHdr.VendorItemRef, " & _
        '        " ItemHdr.CustomerItemDescr, ISNULL(ItemMst.ItemNo,'') As ItemNo, " & _
        '        " PO.pRowID as POID,PO.IIPoNo, PO.ReciptDate, PO.BuyerPONo  + (CASE ISNULL(PO.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(PO.RevisionNumber,'') END) AS BuyerPONo, " & _
        '        " PO.BuyerPODt, ItemHdr.pRowID as POItemHdrID,ItemHdr.Qty as OrderQty, ISNULL(ItemHdr.AvgPrice,ItemHdr.Price) as OrderPrice," & _
        '        " (ItemHdr.Qty * ISNULL(ItemHdr.AvgPrice,ItemHdr.Price))  As OrderValue, " & _
        '        " Convert(int, iHdr.POType) As POTypeID, " & _
        '        " iHdr.ProwID As InvoiceID,iHdr.InvDt As InvoiceDate,iHdr.InvNo as InvoiceNumber," & _
        '        " iDtl.ShippedQty As InvQty,iHdr.vInvoiceValue as InvValue,ihdr.InvDt As invDate," & _
        '        " IsNulL(iHdr.vInvoiceValue, 0)  as InvoiceAmount,   " & _
        '        " iHdr.PaymentDueDt as DueDate," & _
        '        " iHdr.PayDt As ReceiptDate, " & _
        '        " ISNULL(DateDiff(d, iHdr.PayDt, iHdr.PaymentDueDt),0) as ReceiveDays,  " & _
        '        " ClaimAdjusted = Isnull((Select Sum(AdjustNow) From ClaimAdjustDtl Where ClaimAdjustDtl.InvID = iHdr.pRowID), 0) "
        'End If

        'strJoinON &= " Inner Join InvoicePODtl iDtl on iDtl.InvHdrID=iHdr.pRowID " & _
        '      " Inner Join POItemHdr ItemHdr on ItemHdr.pRowID= iDtl.PoItemHdrID " & _
        '      " Inner Join POHdr PO  on PO.pRowID= ItemHdr.PoID " & _
        '      " Inner Join ItemMst  on ItemMst.pRowID= ItemHdr.ItemID "

        strView &= " " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
                " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
                " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
                " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
                " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
                " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, "

        If Val(arrParamString(26)) = 1 Or Val(arrParamString(26)) = 0 Then    'Payment Received/All
            strView &= " ABS(IsNulL(iHdr.vPaid, 0)) As ReceiptAmount, " & _
                " ISNULL(DateDiff(d,iHdr.PayDt,iHdr.PaymentDueDt),0) As ReceiptDays  "

        ElseIf Val(arrParamString(26)) = 2 Or Val(arrParamString(26)) = 0 Then 'Payment Due/All
            strView &= "  ABS(IsNulL(iHdr.vInvoiceValue, 0)- IsNulL(iHdr.vPaid,0)- Isnull((Select Sum(AdjustNow) From ClaimAdjustDtl Where ClaimAdjustDtl.InvID = iHdr.pRowID), 0)) As DueAmount,  " & _
             "  ISNULL(DateDiff(d,getdate(),ISNULL(DateAdd(d, ISNulL(GenP.NumVal1, 0), iHdr.FCRDate),VesselHeader.ACTETD)),0) As DueDays "
        End If
        strView &= " From invoicehdr iHdr   " & _
                " Inner Join VesselAWBDtl On VesselAWBDtl.pRowID = iHdr.AWBNO " & _
                " Inner Join VesselHeader On VesselHeader.pRowID = VesselAWBDtl.VesselHdrID  " & _
                " " & strJoinON & " " & _
                " Where 1=1 " & strWhere & " " & strAddOnWhere & " "

        ' =================== Build Main Queries ==================================================================
        strQuery = "" : strSelect = "" : strGroupBy = ""

        'If blnPrintDetail Then
        '    strQuery &= " " & strView & " " & _
        '        " Order By GroupName1, GroupName2, GroupName3, InvoiceID,POID,POItemHdrID "
        'Else
        strQuery &= " Select tbl.GroupID1, tbl.GroupName1, tbl.GroupID2, tbl.GroupName2, tbl.GroupID3, tbl.GroupName3, "
        If Val(arrParamString(26)) = 1 Or Val(arrParamString(26)) = 0 Then    'Payment Received/All
            strSelect &= "SUM(tbl.ReceiptAmount) AS  ReceiptAmount, " & _
                " tbl.ReceiptDays  "
            strGroupBy &= " tbl.ReceiptDays "

        ElseIf Val(arrParamString(26)) = 2 Or Val(arrParamString(26)) = 0 Then 'Payment Due/All
            strSelect &= "SUM(tbl.DueAmount) As DueAmount  " & _
             "  tbl.DueDays "
            strGroupBy &= " tbl.DueDays "
        End If
        strQuery &= strSelect & _
              " From ( " & strView & " ) tbl " & _
              " Group by tbl.GroupID1, tbl.GroupName1, tbl.GroupID2, tbl.GroupName2, tbl.GroupID3, tbl.GroupName3," & strGroupBy & " " & _
              " Order By GroupName1, GroupName2, GroupName3," & strGroupBy & ""

        '  End If
        '============================================================================================================
        Return strQuery
    End Function

    Private Function GetAdditionalCriteria() As String
        Dim strSelQry As String
        strSelQry = ""

        '' -- Team Filter --------------------------------------------------
        'strSelQry &= " And " & MISReportFx.POFxn.get(, , MISReportFx.ContactType, MISReportFx.UserID, MISReportFx.IsSrMgmt, MISReportFx.ContactID, MISReportFx.AssoContactID) & " > 0 "
        '' -- End - Team Filter --------------------------------------------

        ' -- Selection Criteria --------------------------------------------
        ' Customer; Buyer; Department; Customer Country
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("iHdr.CustomerID", arrParamString(81))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("Hdr.BuyerId", arrParamString(83), "iHdr.pRowID in (" & _
                            " Select iDtl.InvHdrID from POhdr hdr " & _
                            " Inner Join POItemHdr itemHdr on ItemHdr.POID=hdr.prowID " & _
                            " Inner Join InvoicePOdtl iDtl on iDtl.PoItemHdrID=ItemHdr.pRowID " & _
                            " where iDtl.InvHdrID=iHdr.pRowID  ##WHERE##)")

        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("Hdr.DeptID", arrParamString(84), "iHdr.pRowID in ( " & _
                           " Select iDtl.InvHdrID from POhdr hdr " & _
                            " Inner Join POItemHdr itemHdr on ItemHdr.POID=hdr.prowID " & _
                            " Inner Join InvoicePOdtl iDtl on iDtl.PoItemHdrID=ItemHdr.pRowID " & _
                            " where iDtl.InvHdrID =ihdr.pRowID  ##WHERE##)")
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(85), "iHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = iHdr.CustomerID And aAddr.AddrType = '01'  ##WHERE##)")

        ' Vendor; Vendor Contact; Vendor Country; Vendor Zone
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("iHdr.VendorID", arrParamString(82))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("Hdr.MerchID", arrParamString(86), "iHdr.pRowID in (" & _
                            " Select iDtl.InvHdrID from POhdr hdr " & _
                            " Inner Join POItemHdr itemHdr on ItemHdr.POID=hdr.prowID " & _
                            " Inner Join InvoicePOdtl iDtl on iDtl.PoItemHdrID=ItemHdr.pRowID " & _
                            " where idtl.InvHdrID= Ihdr.pRowID  ##WHERE##)")
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(87), "iHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = iHdr.VendorID And aAddr.AddrType = '01'  ##WHERE##)")
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.ZoneID", arrParamString(88), "iHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = iHdr.VendorID And aAddr.AddrType = '01'  ##WHERE##)")

        ' Product Category
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.chrVal1", arrParamString(89), "iHdr.pRowID in (" & _
                          " Select iDtl.InvHdrID from POhdr hdr " & _
                          " Inner Join POItemHdr itemHdr on ItemHdr.POID=hdr.prowID " & _
                          " Inner Join InvoicePOdtl iDtl on iDtl.PoItemHdrID=ItemHdr.pRowID " & _
                          " where iDtl.InvHdrID =iHdr.pRowID And  itemHdr.ItemID in (Select itm.pRowID From ItemMst itm " & _
                                " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
                                " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
                                " Where itm.pRowID = itemHdr.ItemID  ##WHERE##)")

        ' Product  Sub -Category
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.pGenRowID", arrParamString(90), "iHdr.pRowID in (" & _
                          " Select iDtl.InvHdrID from POhdr hdr " & _
                          " Inner Join POItemHdr itemHdr on ItemHdr.POID=hdr.prowID " & _
                          " Inner Join InvoicePOdtl iDtl on iDtl.PoItemHdrID=ItemHdr.pRowID " & _
                          " where iDtl.InvHdrID =iHdr.pRowID And itemHdr.ItemID in (Select itm.pRowID From ItemMst itm " & _
                                            " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
                                            " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
                                            " Where itm.pRowID = itemHdr.ItemID  ##WHERE##)")

        ' Product
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ProdID", arrParamString(91), "iHdr.pRowID in (" & _
                          " Select iDtl.InvHdrID from POhdr hdr " & _
                          " Inner Join POItemHdr itemHdr on ItemHdr.POID=hdr.prowID " & _
                          " Inner Join InvoicePOdtl iDtl on iDtl.PoItemHdrID=ItemHdr.pRowID " & _
                          " where iDtl.InvHdrID =iHdr.pRowID And itemHdr.ItemID in (Select itm.pRowID From ItemMst itm " & _
                                    " Where itm.pRowID = itemHdr.ItemID  ##WHERE##)")

        ' Team; MR;LR;
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("Hdr.TeamID", arrParamString(92), "iHdr.pRowID in (" & _
                            " Select iDtl.InvHdrID from POhdr hdr " & _
                            " Inner Join POItemHdr itemHdr on ItemHdr.POID=hdr.prowID " & _
                            " Inner Join InvoicePOdtl iDtl on iDtl.PoItemHdrID=ItemHdr.pRowID " & _
                            " where idtl.InvHdrID= Ihdr.pRowID  ##WHERE##)")

        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("Hdr.MRTeam", arrParamString(93), "iHdr.pRowID in ( " & _
                            " Select iDtl.InvHdrID from POhdr hdr " & _
                            " Inner Join POItemHdr itemHdr on ItemHdr.POID=hdr.prowID " & _
                            " Inner Join InvoicePOdtl iDtl on iDtl.PoItemHdrID=ItemHdr.pRowID " & _
                            " where idtl.InvHdrID= Ihdr.pRowID  ##WHERE##)")

        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("iHdr.LRID", arrParamString(94))

        ' Season; Currency; Price Term ; Payment Term

        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("Hdr.SeasonID", arrParamString(95), "iHdr.pRowID in ( " & _
                    " Select iDtl.InvHdrID from POhdr hdr " & _
                    " Inner Join POItemHdr itemHdr on ItemHdr.POID=hdr.prowID " & _
                    " Inner Join InvoicePOdtl iDtl on iDtl.PoItemHdrID=ItemHdr.pRowID " & _
                    " where idtl.InvHdrID= Ihdr.pRowID  ##WHERE##)")

        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("iHdr.CurrencyID", arrParamString(96))

        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("Hdr.PriceTermID", arrParamString(97), "iHdr.pRowID in (" & _
            " Select iDtl.InvHdrID from POhdr hdr " & _
                    " Inner Join POItemHdr itemHdr on ItemHdr.POID=hdr.prowID " & _
                    " Inner Join InvoicePOdtl iDtl on iDtl.PoItemHdrID=ItemHdr.pRowID " & _
                    " where idtl.InvHdrID= Ihdr.pRowID  ##WHERE##)")

        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("iHdr.PaymentID", arrParamString(98))
        ' -- End - Selection Criteria ----------------------------

        Return strSelQry
    End Function
#End Region

#Region " Check Item Status - Min Stock level AND Negative Stock "
    Private Function StockLedgerCheckMinStockLevel(ByVal drItem As DataRow) As Boolean

        If drItem.Item("MinStockLevel") <= 0 Then Return False
        Dim dblClStock As Double
        dblClStock = MISReportFx.FrontObject.ComputeDataTable(dtItem, "Sum(ClStock)", "ItemID = '" & Trim(drItem.Item("ItemID")) & "' " & _
            " And ColorID = '" & Trim(drItem.Item("ColorID")) & "' And SizeID = '" & Trim(drItem.Item("SizeID")) & "' ")
        Return dblClStock < drItem.Item("MinStockLevel")
    End Function
    Private Function StockLedgerCheckNegativeStock(ByVal drItem As DataRow, ByVal dtT As DataTable) As Boolean
        ' -- Check -ve Stock as on date ---------------------------------
        If drItem.Item("YearOpenQty") + drItem.Item("PeriodOpenQty") + drItem.Item("PeriodRQty") < drItem.Item("PeriodIQty") Then
            Return True
        End If
        If Val(arrParamString(26)) = 21 Then Return False
        ' ---------------------------------------------------------------

        ' -- Check -ve Stock during the period --------------------------
        Dim iReceive, iIssue As Integer
        Dim dblAdjust, dblIQty As Double
        Dim drR(), drI() As DataRow
        drI = dtTrx.Select("recType = 'O' And IQty > 0 ", "intStockDt, recType")
        For iIssue = 0 To drI.Length - 1
            dblIQty = drI(iIssue).Item("IQty")
            drR = dtTrx.Select("recType = 'I' And ToAdjustQty2 > 0 And intStockDt <= " & drI(iIssue).Item("intStockDt") & "", "intStockDt, recType")
            For iReceive = 0 To drR.Length - 1
                If System.Math.Round(dblIQty, 0) <= 0 Then Exit For
                dblAdjust = System.Math.Min(dblIQty, drR(iReceive).Item("ToAdjustQty2"))
                drR(iReceive).Item("ToAdjustQty2") -= dblAdjust
                dblIQty -= dblAdjust
            Next
            If System.Math.Round(dblIQty, 0) > 0 Then Return True
        Next
        ' ---------------------------------------------------------------
        Return False
    End Function
    Private Function GetMinStockLevel(ByVal strItemID As String, ByVal strColorID As String, ByVal strSizeID As String, ByVal IsColor As Boolean, ByVal IsSize As Boolean) As Double
        Dim strMSQry, strMSWhere As String
        Dim dsMS As DataSet
        '' -- Build Query for Stock Level --------------------------------
        strMSWhere = ""
        If IsColor Then             ' Color
            strMSWhere &= " And ColorID " & IIf(Trim(strColorID) = "", "is null", " = '" & Trim(strColorID) & "'") & " "
        End If
        If IsSize Then             ' Size
            strMSWhere &= " And SizeID " & IIf(Trim(strSizeID) = "", "is null", " = '" & Trim(strSizeID) & "'") & " "
        End If

        strMSQry = " Select ISNULL(Sum(MinStock),0) As MinStock " & _
          " From MaterialStockTable " & _
          " Where StyleID = '" & Trim(strItemID) & "' " & strMSWhere & " "
        '' ---------------------------------------------------------------

        Try
            dsMS = MISReportFx.CommonFxn.GetData(strMSQry)
            GetMinStockLevel = dsMS.Tables(0).Rows(0).Item(0)
        Catch ex As Exception
            Return 0
        End Try
    End Function
#End Region


#Region " Stock in-hand - Location wise - 080 "
    Private Sub GenerateStockLocationWise()
        Dim strQry As String

        ' ============== Fetch Data ======================================================================
        ' ---- Get Fiscal Tear ------------------------------------------
        colFinYr = MISReportFx.CommonFxn.GetFiscalYear(arrParamString(2))
        dtFrom = MISReportFx.CommonFxn.DateCheck.GetStringToDate(colFinYr.Item("FiscalYearOpeningDate"), MISReportFx.DateFormat)
        Try
            dtTo = MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(2), MISReportFx.DateFormat)
        Catch ex As Exception
            dtTo = MISReportFx.CommonFxn.DateCheck.GetStringToDate(colFinYr.Item("FiscalYearClosingDate"), MISReportFx.DateFormat)
        End Try
        ' ---------------------------------------------------------------

        ' ---- Build Query ----------------------------------------------
        strQry = StockLocationWiseMainQuery()
        ' ---------------------------------------------------------------

        ' -- Execute Query ----------------------------------------------
        Try
            ds = MISReportFx.CommonFxn.GetData(strQry)
            dtItem = ds.Tables(0)
            dtTrx = ds.Tables(1)

        Catch ex As Exception
            MISReportFx.Status = MISReports.enumStatus.ErrorInProcessing
            MISReportFx.ProcessMessage = ex.Message
            Exit Sub
        End Try

        If dtItem.Rows.Count < 1 Then
            MISReportFx.Status = MISReports.enumStatus.NoData
            Exit Sub
        End If
        ' ---------------------------------------------------------------
        ' ================================================================================================

        ' -- Generate XML -----------------------------------------------
        If MISReportFx.OpenMode = 10 Then
            MISReportFx.MakeFileXML(MISReportFx.OpenMode, dtItem)
            MISReportFx.Status = MISReports.enumStatus.Completed
            Exit Sub
        End If
        ' ---------------------------------------------------------------

        ' -- Generate Report --------------------------------------------
        StockLocationWiseReport()
        ' ---------------------------------------------------------------
    End Sub

#Region " Format Report "
    Private Sub StockLocationWiseReport()
        Dim i, intColLoop, k, intColCount, intStoreCount As Integer
        Dim strLastCompanyID, strLastItemID, strItemKey, strItemKey2, strRowTabString As String
        Dim dblQty, dblTQty As Double
        Dim drStore() As DataRow

        intStoreCount = StockLocationWiseIsStore()
        drStore = dtTrx.Select("ToPrint>0")
        intColCount = 5 + drStore.Length + IIf(drStore.Length > 1, 1, 0)

        ' ============== Print Column Heading ============================================================
        If InStr("--6--8--", Val(MISReportFx.OpenMode)) < 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
        StockLocationWiseHeading(intColCount, drStore)
        ' ================================================================================================

        ' ============== Print Report ====================================================================
        i = 0 : strLastCompanyID = "" : strLastItemID = ""
        While i < dtItem.Rows.Count              ' Main Loop
            ' -- Print Company ----------------------------------------------
            If Trim(dtItem.Rows(i).Item("CompanyName")) <> "" And Trim(arrParamString(81)) = "" And strLastCompanyID <> dtItem.Rows(i).Item("CompanyID") Then
                If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                    strValue = Trim(dtItem.Rows(i).Item("CompanyName")) & vbTab & vbTab
                    MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
                Else
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='5' align=left valign=middle class='BorderLeftSilver BorderTop BorderRight questions Bold'>" & Trim(dtItem.Rows(i).Item("CompanyName")) & "&nbsp;</td>")
                    For k = 5 To intColCount - 1
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left valign=middle class='BorderTop " & IIf(k < intColCount - 1, "BorderRight", "BorderRightSilver") & " questions Bold'>&nbsp;</td>")
                    Next
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                End If
            End If
            ' ---------------------------------------------------------------

            strItemKey = "ItemID = '" & Trim(dtItem.Rows(i).Item("ItemID")) & "' " & _
                " And CompanyID = '" & Trim(dtItem.Rows(i).Item("CompanyID")) & "' " & _
                " And ColorID = '" & Trim(dtItem.Rows(i).Item("ColorID")) & "' " & _
                " And SizeID = '" & Trim(dtItem.Rows(i).Item("SizeID")) & "' " & _
                " And intExpiryDt = " & dtItem.Rows(i).Item("intExpiryDt") & " "

            ' -- Build Anchor -----------------------------------------------
            strAnchorKey = "2~" & colFinYr.Item("FiscalYearOpeningDate") & "|3~" & arrParamString(2) & "|60~" & Trim(dtItem.Rows(i).Item("ItemID"))
            If Trim(dtItem.Rows(i).Item("CompanyID")) <> "" Then strAnchorKey &= "|81~" & Trim(dtItem.Rows(i).Item("CompanyID")) & "~" & Trim(dtItem.Rows(i).Item("CompanyName"))
            strAnchor = GetAnchorStringSTK078(strAnchorKey, False)
            ' ---------------------------------------------------------------

            ' -- Print Summary ----------------------------------------------
            If InStr("--6--8--", Val(MISReportFx.OpenMode)) < 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            strRowTabString = StockLocationWisePrintItemKey(dtItem.Rows(i), strAnchor, strLastItemID = Trim(dtItem.Rows(i).Item("ItemID")))
            dblTQty = 0 : intStoreCount = (drStore.Length - 1) + IIf(drStore.Length > 1, 1, 0)
            For intColLoop = 0 To intStoreCount
                dblQty = 0
                If intColLoop < drStore.Length Then
                    strValue = strItemKey & " And StoreID = '" & Trim(drStore(intColLoop).Item("StoreID")) & "' "
                    dblQty = MISReportFx.FrontObject.ComputeDataTable(dtItem, "SUM(StockQty)", strValue)
                    dblTQty += dblQty
                    strAnchor = GetAnchorStringSTK078(strAnchorKey & "|82~" & Trim(drStore(intColLoop).Item("StoreID")) & "~" & Trim(drStore(intColLoop).Item("StoreName")), False)
                Else
                    dblQty = dblTQty
                    strAnchor = GetAnchorStringSTK078(strAnchorKey & "|62~1", False)
                End If
                If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                    strRowTabString &= vbTab & IIf(dblQty <> 0, Format(dblQty, "##,##0.##;(##,##0.##)"), "")
                Else
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=right valign=top class='BorderTop " & IIf(intColLoop < intStoreCount, "BorderRight", "BorderRightSilver") & " questions'>" & Trim(strAnchor) & "<span " & IIf(dblQty < 0, " style='color:red'", "") & ">" & IIf(dblQty <> 0, Format(dblQty, "##,##0.##;(##,##0.##)"), "") & "</span></a>&nbsp;</td>")
                End If
            Next
            If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                MISReportFx.PutValue(MISReportFx.OpenMode, strRowTabString)
            Else
                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            End If
            ' ---------------------------------------------------------------

            ' -- Skip Records -----------------------------------------------
            strLastCompanyID = dtItem.Rows(i).Item("CompanyID")
            strLastItemID = dtItem.Rows(i).Item("ItemID")
            strItemKey = Trim(dtItem.Rows(i).Item("ItemID")) & "|" & Trim(dtItem.Rows(i).Item("CompanyID")) _
                & "|" & Trim(dtItem.Rows(i).Item("ColorID")) & "|" & Trim(dtItem.Rows(i).Item("SizeID")) _
                & "|" & Format(dtItem.Rows(i).Item("intExpiryDt"), "0")
            Do While i < dtItem.Rows.Count
                strItemKey2 = Trim(dtItem.Rows(i).Item("ItemID")) & "|" & Trim(dtItem.Rows(i).Item("CompanyID")) _
                    & "|" & Trim(dtItem.Rows(i).Item("ColorID")) & "|" & Trim(dtItem.Rows(i).Item("SizeID")) _
                    & "|" & Format(dtItem.Rows(i).Item("intExpiryDt"), "0")
                If strItemKey2 <> strItemKey Then Exit Do
                i += 1
            Loop
            ' ---------------------------------------------------------------
        End While
        ' ================================================================================================

        If InStr("--6--8--", Val(MISReportFx.OpenMode)) < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td colspan='" & intColCount & "' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
        End If

    End Sub
    Private Function StockLocationWisePrintItemKey(ByVal drItem As DataRow, ByVal strAnchorString As String, ByVal blnItemRepeat As Boolean, Optional ByVal blnItemKeyRepeat As Boolean = False) As String
        Dim intWidth, intColSpan As Integer
        Dim strRowString As String

        intWidth = 20 : intColSpan = 1
        If Val(arrParamString(63)) <> 1 Then intWidth += 6 : intColSpan += 1 ' Color
        If Val(arrParamString(64)) <> 1 Then intWidth += 4 : intColSpan += 1 ' Size
        If Val(arrParamString(65)) <> 1 Then intWidth += 6 : intColSpan += 1 ' Expiry Date

        strRowString = ""
        ' -- Item No. ---------------------------------------------------
        strValue1 &= IIf(blnItemRepeat Or blnItemKeyRepeat, "", MISReportFx.FrontObject.removeZeros(drItem.Item("ItemNo"), 2))
        If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then        ' Item No.
            strRowString &= IIf(blnItemRepeat Or blnItemKeyRepeat, "", MISReportFx.FrontObject.removeZeros(drItem.Item("ItemNo"), 2))
        Else
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=Left valign=top class='BorderLeftSilver " & IIf(blnItemRepeat Or blnItemKeyRepeat, "", "BorderTop ") & "BorderRight questions'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, Trim(strAnchorString) & IIf(blnItemRepeat Or blnItemKeyRepeat, "&nbsp;", MISReportFx.FrontObject.removeZeros(drItem.Item("ItemNo"), 2)) & "</a></td>")
        End If
        ' ---------------------------------------------------------------

        ' -- Item Description -------------------------------------------
        If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
            strRowString &= vbTab & IIf(blnItemRepeat Or blnItemKeyRepeat Or Trim(drItem.Item("ItemDescr")) = "", "", Replace(Replace(Trim(drItem.Item("ItemDescr")), Chr(10), ""), Chr(13), " "))
        Else
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='" & Format(intWidth, "0") & "%' colspan='" & Format(intColSpan, "0") & "' align=Left valign=top class='" & IIf(blnItemRepeat Or blnItemKeyRepeat, "", "BorderTop ") & "BorderRight questions'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, Trim(strAnchorString) & IIf(blnItemRepeat Or blnItemKeyRepeat Or Trim(drItem.Item("ItemDescr")) = "", "&nbsp;", Replace(Replace(Trim(drItem.Item("ItemDescr")), Chr(10), ""), Chr(13), "<br />")) & "</a></td>")
        End If
        ' ---------------------------------------------------------------

        ' -- Color ------------------------------------------------------
        If Val(arrParamString(63)) = 1 Then
            If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                strRowString &= vbTab & IIf(blnItemKeyRepeat Or Trim(drItem.Item("ColorDescr")) = "", "", Trim(drItem.Item("ColorDescr")))
            Else
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=Left valign=top class='" & IIf(blnItemKeyRepeat, "", "BorderTop ") & "BorderRight questions'>")
                MISReportFx.PutValue(MISReportFx.OpenMode, Trim(strAnchorString) & IIf(blnItemKeyRepeat Or Trim(drItem.Item("ColorDescr")) = "", "&nbsp;", Trim(drItem.Item("ColorDescr"))) & "</a></td>")
            End If
        End If
        ' ---------------------------------------------------------------

        ' -- Size -------------------------------------------------------
        If Val(arrParamString(64)) = 1 Then
            If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                strRowString &= vbTab & IIf(blnItemKeyRepeat Or Trim(drItem.Item("SizeDescr")) = "", "", Trim(drItem.Item("SizeDescr")))
            Else
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=Left valign=top class='" & IIf(blnItemKeyRepeat, "", "BorderTop ") & "BorderRight questions'>")
                MISReportFx.PutValue(MISReportFx.OpenMode, Trim(strAnchorString) & IIf(blnItemKeyRepeat Or Trim(drItem.Item("SizeDescr")) = "", "&nbsp;", Trim(drItem.Item("SizeDescr"))) & "</a></td>")
            End If
        End If
        ' ---------------------------------------------------------------

        ' -- Expiry Date ------------------------------------------------
        If Val(arrParamString(65)) = 1 Then
            If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                strRowString &= vbTab & IIf(blnItemKeyRepeat Or IsDBNull(drItem.Item("ExpiryDt")), "", MISReportFx.CommonFxn.DateCheck.DateToString(drItem.Item("ExpiryDt"), MISReportFx.DateFormat, True, False))
            Else
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=Left valign=top class='" & IIf(blnItemKeyRepeat, "", "BorderTop ") & "BorderRight questions'>")
                MISReportFx.PutValue(MISReportFx.OpenMode, Trim(strAnchorString) & IIf(blnItemKeyRepeat Or IsDBNull(drItem.Item("ExpiryDt")), "&nbsp;", MISReportFx.CommonFxn.DateCheck.DateToString(drItem.Item("ExpiryDt"), MISReportFx.DateFormat, True, False)) & "</a></td>")
            End If
        End If
        ' ---------------------------------------------------------------

        Return strRowString
    End Function
    Private Sub StockLocationWiseHeading(ByVal intColCount As Integer, ByVal drCol() As DataRow)
        Dim intColLoop, intWidth, intColSpan As Integer
        Dim strReportCaption, strCompanyName, strPeriodCriteria As String

        ' ============== Print Report Caption ============================================================
        ' -- Get Company ------------------------------------------------
        If Trim(arrParamString(81)) <> "" Then       ' Filter for a Company
            strCompanyName = MISReportFx.FrontObject.RetrieveInfo("AssoHeader", "pRowID = " & Trim(arrParamString(81)) & "", "DisplayName")
        ElseIf Val(arrParamString(61)) <> 1 Then             ' All Companies
            strCompanyName = MISReportFx.CommonFxn.Company.Company.Item("CompanyName")
        Else : strCompanyName = ""
        End If
        ' ---------------------------------------------------------------

        ' -- Print ------------------------------------------------------
        strReportCaption = Trim(strCompanyName)
        If Trim(strReportCaption) <> "" Then
            If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                strValue = Trim(strReportCaption) & vbTab & vbTab
                MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
            Else
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='" & intColCount & "' align=left valign=middle class='questions Bold'>" & Trim(strReportCaption) & "&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            End If
        End If
        ' ---------------------------------------------------------------

        ' -- Print Period -----------------------------------------------
        strPeriodCriteria = "As on date " & MISReportFx.CommonFxn.DateCheck.DateToString(dtTo, MISReportFx.DateFormat, True)
        If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
            strValue = MISReportFx.ReportName & " " & Trim(strPeriodCriteria) & vbTab & vbTab
            MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        Else
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='" & intColCount & "' align=left valign=middle class='questions Bold'>&nbsp;" & Trim(strPeriodCriteria) & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        End If
        ' ---------------------------------------------------------------
        ' ================================================================================================

        ' ============== Print Column Heading ============================================================
        If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
            strValue = "Item" & vbTab & "Description" _
                & IIf(Val(arrParamString(63)) = 1, vbTab & "Color", "") _
                & IIf(Val(arrParamString(64)) = 1, vbTab & "Size", "") _
                & IIf(Val(arrParamString(65)) = 1, vbTab & "Expiry Date", "")
            For intColLoop = 0 To dtTrx.Rows.Count - 1
                strValue &= vbTab & Trim(dtTrx.Rows(intColLoop).Item("StoreName"))
            Next
            strValue &= vbTab & "Total"
            MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        Else
            intWidth = 24 : intColSpan = 2
            If Val(arrParamString(63)) <> 1 Then intWidth += 6 : intColSpan += 1
            If Val(arrParamString(64)) <> 1 Then intWidth += 4 : intColSpan += 1
            If Val(arrParamString(65)) <> 1 Then intWidth += 6 : intColSpan += 1

            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='" & intWidth & "%' colspan='" & intColSpan & "' align=center valign=middle class='silver BorderLeftSilver BorderTopSilver BorderRightWhite questions Bold'>Item</td>")
            If Val(arrParamString(63)) = 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Color</td>")
            If Val(arrParamString(64)) = 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Size</td>")
            If Val(arrParamString(65)) = 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Expiry Date</td>")
            intColSpan = (drCol.Length - 1) + IIf(drCol.Length > 1, 1, 0)
            For intColLoop = 0 To intColSpan
                strValue = "Total"
                If intColLoop < drCol.Length Then strValue = Trim(drCol(intColLoop).Item("StoreName"))
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver BorderTopSilver " & IIf(intColLoop < intColSpan, "BorderRightWhite", "BorderRightSilver") & " questions Bold'>" & strValue & "</td>")
            Next
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        End If
        ' ================================================================================================
    End Sub
    Private Function StockLocationWiseIsStore() As Integer
        Dim iStore As Integer
        For iStore = 0 To dtTrx.Rows.Count - 1
            If dtItem.Select("StoreID = '" & dtTrx.Rows(iStore).Item("StoreID") & "' And StockQty > 0").Length > 0 Then
                dtTrx.Rows(iStore).Item("ToPrint") = 1
            End If
        Next
        StockLocationWiseIsStore = dtTrx.Select("ToPrint > 0").Length
    End Function
#End Region

#Region " Build Query "
    Private Function StockLocationWiseMainQuery() As String
        Dim strMainQry, strSelect, strJoinON, strGroupBy As String

        ' ==============  Build Main Query ===============================================================
        ' ---- Verify Columns as Included -------------------------------
        strSelect = "" : strJoinON = "" : strGroupBy = ""
        If Val(arrParamString(61)) = 1 Then             ' Company
            strSelect &= "Convert(varchar(10), stk.CompanyID) As CompanyID, ISNULL(gdCompany.DisplayName,'') As CompanyName, "
            strGroupBy &= "Convert(varchar(10), stk.CompanyID), ISNULL(gdCompany.DisplayName,''), "
            strJoinON &= "Inner Join AssoHeader gdCompany on gdCompany.pRowID = stk.CompanyID "
        Else : strSelect &= "Convert(varchar(10), '') As CompanyID, Convert(varchar(100), '') As CompanyName, "
        End If
        If Val(arrParamString(63)) = 1 Then             ' Color
            strSelect &= "Convert(varchar(10), ISNULL(stk.ColorID,'')) As ColorID, ISNULL(gdColor.MainDescr,'') As ColorDescr, "
            strGroupBy &= "Convert(varchar(10), ISNULL(stk.ColorID,'')), ISNULL(gdColor.MainDescr,''), "
            strJoinON &= "Left Join GenMst gdColor On gdColor.GenID = '010' And gdColor.pGenRowID = stk.ColorID "
        Else : strSelect &= "Convert(varchar(10), '') As ColorID, Convert(varchar(100), '') As ColorDescr, "
        End If
        If Val(arrParamString(64)) = 1 Then             ' Size
            strSelect &= "Convert(varchar(10), ISNULL(stk.SizeID,'')) As SizeID, ISNULL(gdSize.SizeGroupDescr,'') As SizeDescr, "
            strGroupBy &= "Convert(varchar(10), ISNULL(stk.SizeID,'')), ISNULL(gdSize.SizeGroupDescr,''), "
            strJoinON &= "Left Join GenSizeGroupMst gdSize on gdSize.pRowID = stk.SizeID "
        Else : strSelect &= "Convert(varchar(10), '') As SizeID, Convert(varchar(100), '') As SizeDescr, "
        End If
        If Val(arrParamString(65)) = 1 Then             ' Expiry
            strSelect &= "stk.ExpiryDt, ISNULL(DatePart(d,stk.ExpiryDt) + (DatePart(m,stk.ExpiryDt)*100) + (DatePart(yy,stk.ExpiryDt)*1000),0) As intExpiryDt, "
            strGroupBy &= "stk.ExpiryDt, "
        Else : strSelect &= "Convert(datetime, null) As ExpiryDt, 0 As intExpiryDt, "
        End If
        ' ---------------------------------------------------------------

        ' ---- Build Main Query -----------------------------------------
        strMainQry = " Select " & strSelect & " stk.StoreID, stk.ItemID, itm.ItemNo, itm.itemDescr, Sum(stk.StockQty) As StockQty " & _
            " From StockDetail stk " & _
            " Inner Join ItemMst itm on itm.pRowID = stk.ItemID " & strJoinON & " " & _
            " Where stk.FinYearID = '" & colFinYr.Item("FiscalYearID") & "' " & _
            "           And stk.StockDt >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(colFinYr.Item("FiscalYearOpeningDate"), MISReportFx.DateFormat) & " " & _
            "           And stk.StockDt <= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " "

        ' -- Selection Criteria
        ' Item
        If Trim(arrParamString(60)) <> "" Then strMainQry &= " And stk.ItemID = '" & Trim(arrParamString(60)) & "' "

        ' Company, Store
        If Trim(arrParamString(81)) <> "" Then strMainQry &= " And stk.CompanyID " & IIf(InStr(Trim(LCase(arrParamString(81))), "null") > 0, " is null ", "in(" & Trim(arrParamString(81)) & ")")
        If Trim(arrParamString(82)) <> "" Then strMainQry &= " And stk.StoreID " & IIf(InStr(Trim(LCase(arrParamString(82))), "null") > 0, " is null ", "in(" & Trim(arrParamString(82)) & ")")

        ' Product Category
        If Trim(arrParamString(83)) <> "" Then strMainQry &= " And stk.ItemID in (Select itm.pRowID From ItemMst itm " & _
            " Inner Join GenMst gdProd on gdProd.pGenRowID = itm.ProdID " & _
            " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
            " Where itm.pRowID = stk.ItemID " & _
            "       And gdSC.chrVal1 " & IIf(InStr(Trim(LCase(arrParamString(83))), "null") > 0, " is null ", "in(" & Trim(arrParamString(83)) & ") ") & " " & _
            "   ) "

        ' Product Sub Category
        If Trim(arrParamString(84)) <> "" Then strMainQry &= " And stk.ItemID in (Select itm.pRowID From ItemMst itm " & _
            " Inner Join GenMst gdProd on gdProd.pGenRowID = itm.ProdID " & _
            " Where itm.pRowID = stk.ItemID " & _
            "       And gdProd.chrVal3 " & IIf(InStr(Trim(LCase(arrParamString(84))), "null") > 0, " is null ", "in(" & Trim(arrParamString(84)) & ") ") & " " & _
            "   ) "

        ' Product
        If Trim(arrParamString(85)) <> "" Then strMainQry &= " And stk.ItemID in (Select itm.pRowID From ItemMst itm " & _
            " Where itm.pRowID = stk.ItemID " & _
            "       And itm.ProdID " & IIf(InStr(Trim(LCase(arrParamString(85))), "null") > 0, " is null ", "in(" & Trim(arrParamString(85)) & ") ") & " " & _
            "   ) "

        ' Group by
        strMainQry &= " Group by " & strGroupBy & " stk.StoreID, stk.ItemID, itm.ItemNo, itm.itemDescr Having Sum(stk.StockQty) <> 0 "
        strMainQry &= "Order by CompanyID, ItemNo, ColorDescr, ExpiryDt, SizeID, StoreID "
        ' ---------------------------------------------------------------
        ' ================================================================================================

        ' ==============  Build Add-on Query =============================================================
        ' ---- Build Store Query ----------------------------------------
        strMainQry &= "         " & Chr(253) & "            " & _
            " Select pGenRowID As StoreID, MainDescr As StoreName, 0 As ToPrint " & _
            " From GenMst Where GenID = '445' " & _
            " Order by StoreName "
        ' ---------------------------------------------------------------
        ' ================================================================================================

        Return strMainQry
    End Function
#End Region

#End Region

#Region " Stock - Age Analysis - 081 "
    Private Sub GenerateStockAgeAnalysis()
        Dim strQry As String

        ' ============== Fetch Data ======================================================================
        ' ---- Get Fiscal Tear ------------------------------------------
        colFinYr = MISReportFx.CommonFxn.GetFiscalYear(arrParamString(2))
        dtFrom = MISReportFx.CommonFxn.DateCheck.GetStringToDate(colFinYr.Item("FiscalYearOpeningDate"), MISReportFx.DateFormat)
        Try
            dtTo = MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(2), MISReportFx.DateFormat)
        Catch ex As Exception
            dtTo = MISReportFx.CommonFxn.DateCheck.GetStringToDate(colFinYr.Item("FiscalYearClosingDate"), MISReportFx.DateFormat)
        End Try
        ' ---------------------------------------------------------------

        ' ---- Days Slab ---------------------------------------------
        strValue = Trim(arrParamString(80))
        arrDaysSlab = strValue.Split("~")
        ' ------------------------------------------------------------

        ' ---- Build Query ----------------------------------------------
        strQry = StockAgeAnalysisMainQuery()
        ' ---------------------------------------------------------------

        ' -- Execute Query ----------------------------------------------
        Try
            ds = MISReportFx.CommonFxn.GetData(strQry)
            dtItem = ds.Tables(0)

        Catch ex As Exception
            MISReportFx.Status = MISReports.enumStatus.ErrorInProcessing
            MISReportFx.ProcessMessage = ex.Message
            Exit Sub
        End Try

        If dtItem.Rows.Count < 1 Then
            MISReportFx.Status = MISReports.enumStatus.NoData
            Exit Sub
        End If
        ' ---------------------------------------------------------------
        ' ================================================================================================

        ' -- Generate XML -----------------------------------------------
        If MISReportFx.OpenMode = 10 Then
            MISReportFx.MakeFileXML(MISReportFx.OpenMode, dtItem)
            MISReportFx.Status = MISReports.enumStatus.Completed
            Exit Sub
        End If
        ' ---------------------------------------------------------------

        ' -- Generate Report --------------------------------------------
        StockAgeAnalysisReport()
        ' ---------------------------------------------------------------
    End Sub

#Region " Format Report "
    Private Sub StockAgeAnalysisReport()
        '    Dim i, intColLoop, k, intColCount As Integer
        '    Dim strLastCompanyID, strLastStoreID, strLastItemID, strRowTabString As String
        '    Dim dblQty, dblVal, dblTQty, dblTVal, dblGVal() As Double

        '    intColCount = 5 + (arrDaysSlab.Length + 1) + IIf(blnShowValue, arrDaysSlab.Length + 1, 0)

        '    ' ============== Print Column Heading ============================================================
        '    If InStr("--6--8--", Val(MISReportFx.OpenMode)) < 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
        '    StockAgeAnalysisHeading(intColCount)
        '    ' ================================================================================================

        '    ' ============== Print Report ====================================================================
        '    i = 0 : strLastCompanyID = "" : strLastStoreID = "" : strLastItemID = ""
        '    ReDim dblGVal(arrDaysSlab.Length)
        '    While i < dtItem.Rows.Count              ' Main Loop
        '        If dtItem.Rows(i).Item("StockQty") > 0 Then
        '            ' -- Print Company ----------------------------------------------
        '            If Trim(dtItem.Rows(i).Item("CompanyName")) <> "" And Trim(arrParamString(81)) = "" And strLastCompanyID <> dtItem.Rows(i).Item("CompanyID") Then
        '                If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
        '                    strValue = Trim(dtItem.Rows(i).Item("CompanyName")) & vbTab & vbTab
        '                    MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        '                Else
        '                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
        '                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='5' align=left valign=middle class='BorderLeftSilver BorderTop BorderRight questions Bold'>" & Trim(dtItem.Rows(i).Item("CompanyName")) & "&nbsp;</td>")
        '                    For k = 5 To intColCount - 1
        '                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left valign=middle class='BorderTop " & IIf(k < intColCount - 1, "BorderRight", "BorderRightSilver") & " questions Bold'>&nbsp;</td>")
        '                    Next
        '                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        '                End If
        '            End If
        '            ' ---------------------------------------------------------------

        '            ' -- Print Store ------------------------------------------------
        '            If Trim(dtItem.Rows(i).Item("StoreName")) <> "" And Trim(arrParamString(82)) = "" And strLastStoreID <> dtItem.Rows(i).Item("StoreID") Then
        '                If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
        '                    strValue = Trim(dtItem.Rows(i).Item("StoreName")) & vbTab & vbTab
        '                    MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        '                Else
        '                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
        '                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='5' align=left valign=middle class='BorderLeftSilver BorderTop BorderRight questions Bold'>" & Trim(dtItem.Rows(i).Item("StoreName")) & "&nbsp;</td>")
        '                    For k = 5 To intColCount - 1
        '                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left valign=middle class='BorderTop " & IIf(k < intColCount - 1, "BorderRight", "BorderRightSilver") & " questions Bold'>&nbsp;</td>")
        '                    Next
        '                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        '                End If
        '            End If
        '            ' ---------------------------------------------------------------

        '            dtTrx = StockAgeAnalysisTrxQuery(dtItem.Rows(i))

        '            ' -- Build Anchor -----------------------------------------------
        '            strAnchorKey = "2~" & colFinYr.Item("FiscalYearOpeningDate") & "|3~" & arrParamString(2) & "|60~" & Trim(dtItem.Rows(i).Item("ItemID"))
        '            If Trim(dtItem.Rows(i).Item("CompanyID")) <> "" Then strAnchorKey &= "|81~" & Trim(dtItem.Rows(i).Item("CompanyID")) & "~" & Trim(dtItem.Rows(i).Item("CompanyName"))
        '            If Trim(dtItem.Rows(i).Item("StoreID")) <> "" Then strAnchorKey &= "|82~" & Trim(dtItem.Rows(i).Item("StoreID")) & "~" & Trim(dtItem.Rows(i).Item("StoreName"))
        '            strAnchor = GetAnchorStringSTK078(strAnchorKey, False)
        '            ' ---------------------------------------------------------------

        '            ' -- Print Summary ----------------------------------------------
        '            If InStr("--6--8--", Val(MISReportFx.OpenMode)) < 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
        '            strRowTabString = StockAgeAnalysisPrintItemKey(dtItem.Rows(i), strAnchor, strLastItemID = Trim(dtItem.Rows(i).Item("ItemID")))
        '            dblTQty = 0 : dblTVal = 0
        '            For intColLoop = 0 To arrDaysSlab.Length

        '                ' -- Calculate Values -------------------------------------------
        '                dblQty = 0 : dblVal = 0
        '                If intColLoop < arrDaysSlab.Length Then
        '                    strValue = "recType ='I' "
        '                    If intColLoop > 0 Or intColLoop = arrDaysSlab.Length - 1 Then strValue &= " And StockDays > " & Val(arrDaysSlab(intColLoop - 1)) & " "
        '                    If intColLoop < arrDaysSlab.Length - 1 Then strValue &= " And StockDays <= " & Val(arrDaysSlab(intColLoop)) & " "
        '                    dblQty = MISReportFx.FrontObject.ComputeDataTable(dtTrx, "SUM(RQty)", strValue)
        '                    If blnShowValue Then
        '                        dblVal = MISReportFx.FrontObject.ComputeDataTable(dtTrx, "SUM(RVal)", strValue)
        '                    End If
        '                    dblTQty += dblQty : dblTVal += dblVal
        '                Else
        '                    dblQty = dblTQty : dblVal = dblTVal
        '                End If
        '                dblGVal(intColLoop) = Val(dblGVal(intColLoop)) + dblVal
        '                ' ---------------------------------------------------------------
        '                If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
        '                    strRowTabString &= vbTab & IIf(dblQty <> 0, Format(dblQty, "##,##0.##;(##,##0.##)"), "")
        '                    If blnShowValue Then strRowTabString &= vbTab & IIf(dblVal > 0, Format(dblVal, "##,##0.00;(##,##0.00)"), "")
        '                Else
        '                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=right valign=top class='BorderTop " & IIf(blnShowValue Or intColLoop < arrDaysSlab.Length, "BorderRight", "BorderRightSilver") & " questions' " & IIf(dblQty < 0, " style='color:red'", "") & ">" & strAnchor & IIf(dblQty <> 0, Format(dblQty, "##,##0.##;(##,##0.##)"), "") & "</a>&nbsp;</td>")
        '                    If blnShowValue Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=right valign=top class='BorderTop " & IIf(intColLoop < arrDaysSlab.Length, "BorderRight", "BorderRightSilver") & " questions'>" & strAnchor & IIf(dblVal > 0, Format(dblVal, "##,##0.00;(##,##0.00)"), "") & "</a>&nbsp;</td>")
        '                End If
        '            Next
        '            If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
        '                MISReportFx.PutValue(MISReportFx.OpenMode, strRowTabString)
        '            Else
        '                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        '            End If
        '            ' ---------------------------------------------------------------

        '            strLastCompanyID = dtItem.Rows(i).Item("CompanyID")
        '            strLastStoreID = dtItem.Rows(i).Item("StoreID")
        '            strLastItemID = dtItem.Rows(i).Item("ItemID")
        '        End If
        '        i += 1
        '    End While

        '    If blnShowValue And dtItem.Rows.Count > 0 Then
        '        ' -- Build Anchor -----------------------------------------------
        '        strAnchorKey = "2~" & colFinYr.Item("FiscalYearOpeningDate") & "|3~" & arrParamString(2)
        '        strAnchor = GetAnchorStringSTK078(strAnchorKey, False)
        '        ' ---------------------------------------------------------------

        '        If InStr("--6--8--", Val(MISReportFx.OpenMode)) < 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
        '        strRowTabString = StockAgeAnalysisPrintItemKey(dtItem.Rows(0), strAnchor, True, True)
        '        For intColLoop = 0 To arrDaysSlab.Length
        '            If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
        '                strRowTabString &= vbTab
        '                If blnShowValue Then strRowTabString &= vbTab & IIf(Val(dblGVal(intColLoop)) > 0, Format(Val(dblGVal(intColLoop)), "##,##0.00;(##,##0.00)"), "")
        '            Else
        '                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=right valign=top class='BorderTop BorderRightWhite questions Bold'>&nbsp;</td>")
        '                If blnShowValue Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=right valign=top class='BorderTop " & IIf(intColLoop < arrDaysSlab.Length, "BorderRightWhite", "BorderRightSilver") & " questions Bold'>" & strAnchor & IIf(Val(dblGVal(intColLoop)) > 0, Format(Val(dblGVal(intColLoop)), "##,##0.00;(##,##0.00)"), "") & "</a>&nbsp;</td>")
        '            End If
        '        Next
        '        If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
        '            MISReportFx.PutValue(MISReportFx.OpenMode, strRowTabString)
        '        Else
        '            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        '        End If
        '    End If
        '    ' ---------------------------------------------------------------
        '    ' ================================================================================================

        '    If InStr("--6--8--", Val(MISReportFx.OpenMode)) < 1 Then
        '        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td colspan='" & intColCount & "' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
        '        MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
        '    End If

        'End Sub
        'Private Function StockAgeAnalysisPrintItemKey(ByVal drItem As DataRow, ByVal strAnchorString As String, ByVal blnItemRepeat As Boolean, Optional ByVal blnItemKeyRepeat As Boolean = False) As String
        '    Dim intWidth, intColSpan As Integer
        '    Dim strRowString As String

        '    intWidth = 20 : intColSpan = 1
        '    If Val(arrParamString(63)) <> 1 Then intWidth += 6 : intColSpan += 1 ' Color
        '    If Val(arrParamString(64)) <> 1 Then intWidth += 4 : intColSpan += 1 ' Size
        '    If Val(arrParamString(65)) <> 1 Then intWidth += 6 : intColSpan += 1 ' Expiry Date

        '    strRowString = ""
        '    ' -- Item No. ---------------------------------------------------
        '    strValue1 &= IIf(blnItemRepeat Or blnItemKeyRepeat, "", MISReportFx.FrontObject.removeZeros(drItem.Item("ItemNo"), 2))
        '    If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then        ' Item No.
        '        strRowString &= IIf(blnItemRepeat Or blnItemKeyRepeat, "", MISReportFx.FrontObject.removeZeros(drItem.Item("ItemNo"), 2))
        '    Else
        '        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=Left valign=top class='BorderLeftSilver " & IIf(blnItemRepeat Or blnItemKeyRepeat, "", "BorderTop ") & "BorderRight questions'>")
        '        MISReportFx.PutValue(MISReportFx.OpenMode, strAnchorString & IIf(blnItemRepeat Or blnItemKeyRepeat, "&nbsp;", MISReportFx.FrontObject.removeZeros(drItem.Item("ItemNo"), 2)) & "</a></td>")
        '    End If
        '    ' ---------------------------------------------------------------

        '    ' -- Item Description -------------------------------------------
        '    If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then        ' Item No.
        '        strRowString &= vbTab & IIf(blnItemRepeat Or blnItemKeyRepeat Or Trim(drItem.Item("ItemDescr")) = "", "", Replace(Replace(Trim(drItem.Item("ItemDescr")), Chr(10), ""), Chr(13), " "))
        '    Else
        '        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='" & Format(intWidth, "0") & "%' colspan='" & Format(intColSpan, "0") & "' align=Left valign=top class='" & IIf(blnItemRepeat Or blnItemKeyRepeat, "", "BorderTop ") & "BorderRight questions'>")
        '        MISReportFx.PutValue(MISReportFx.OpenMode, strAnchorString & IIf(blnItemRepeat Or blnItemKeyRepeat Or Trim(drItem.Item("ItemDescr")) = "", "&nbsp;", Replace(Replace(Trim(drItem.Item("ItemDescr")), Chr(10), ""), Chr(13), "<br />")) & "</a></td>")
        '    End If
        '    ' ---------------------------------------------------------------

        '    ' -- Color ------------------------------------------------------
        '    If Val(arrParamString(63)) = 1 Then
        '        If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
        '            strRowString &= vbTab & IIf(blnItemKeyRepeat Or Trim(drItem.Item("ColorDescr")) = "", "", Trim(drItem.Item("ColorDescr")))
        '        Else
        '            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=Left valign=top class='" & IIf(blnItemKeyRepeat, "", "BorderTop ") & "BorderRight questions'>")
        '            MISReportFx.PutValue(MISReportFx.OpenMode, strAnchorString & IIf(blnItemKeyRepeat Or Trim(drItem.Item("ColorDescr")) = "", "&nbsp;", Trim(drItem.Item("ColorDescr"))) & "</a></td>")
        '        End If
        '    End If
        '    ' ---------------------------------------------------------------

        '    ' -- Size -------------------------------------------------------
        '    If Val(arrParamString(64)) = 1 Then
        '        If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
        '            strRowString &= vbTab & IIf(blnItemKeyRepeat Or Trim(drItem.Item("SizeDescr")) = "", "", Trim(drItem.Item("SizeDescr")))
        '        Else
        '            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=Left valign=top class='" & IIf(blnItemKeyRepeat, "", "BorderTop ") & "BorderRight questions'>")
        '            MISReportFx.PutValue(MISReportFx.OpenMode, strAnchorString & IIf(blnItemKeyRepeat Or Trim(drItem.Item("SizeDescr")) = "", "&nbsp;", Trim(drItem.Item("SizeDescr"))) & "</a></td>")
        '        End If
        '    End If
        '    ' ---------------------------------------------------------------

        '    ' -- Expiry Date ------------------------------------------------
        '    If Val(arrParamString(65)) = 1 Then
        '        If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
        '            strRowString &= vbTab & IIf(blnItemKeyRepeat Or IsDBNull(drItem.Item("ExpiryDt")), "", MISReportFx.CommonFxn.DateCheck.DateToString(drItem.Item("ExpiryDt"), MISReportFx.DateFormat, True, False))
        '        Else
        '            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=Left valign=top class='" & IIf(blnItemKeyRepeat, "", "BorderTop ") & "BorderRight questions'>")
        '            MISReportFx.PutValue(MISReportFx.OpenMode, strAnchorString & IIf(blnItemKeyRepeat Or IsDBNull(drItem.Item("ExpiryDt")), "</a>&nbsp;", MISReportFx.CommonFxn.DateCheck.DateToString(drItem.Item("ExpiryDt"), MISReportFx.DateFormat, True, False)) & "</a></td>")
        '        End If
        '    End If
        '    ' ---------------------------------------------------------------

        '    Return strRowString
    End Sub
    Private Sub StockAgeAnalysisHeading(ByVal intColCount As Integer)
        'Dim intColLoop, intWidth, intColSpan As Integer
        'Dim strReportCaption, strCompanyName, strStoreName, strPeriodCriteria As String

        '' ============== Print Report Caption ============================================================
        '' -- Get Company ------------------------------------------------
        'If Trim(arrParamString(81)) <> "" Then       ' Filter for a Company
        '    strCompanyName = MISReportFx.FrontObject.RetrieveInfo("AssoHeader", "pRowID = " & Trim(arrParamString(81)) & "", "DisplayName")
        'ElseIf Val(arrParamString(61)) <> 1 Then             ' All Companies
        '    strCompanyName = MISReportFx.CommonFxn.Company.Company.Item("CompanyName")
        'Else : strCompanyName = ""
        'End If
        '' ---------------------------------------------------------------

        '' -- Get Store --------------------------------------------------
        'If Trim(arrParamString(82)) <> "" Then       ' Filter for a Store
        '    strStoreName = MISReportFx.FrontObject.RetrieveInfo("GenMst", "pGenRowID = " & Trim(arrParamString(82)) & "", "MainDescr")
        'Else : strStoreName = ""
        'End If
        '' ---------------------------------------------------------------

        '' -- Print ------------------------------------------------------
        'strReportCaption = Trim(strCompanyName) & IIf(Trim(strCompanyName) <> "" And Trim(strStoreName) <> "", " - ", "") & Trim(strStoreName)
        'If Trim(strReportCaption) <> "" Then
        '    If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
        '        strValue = MISReportFx.ReportName & " " & Trim(strReportCaption) & vbTab & vbTab
        '        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        '    Else
        '        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
        '        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='" & intColCount & "' align=left valign=middle class='questions Bold'>" & Trim(strReportCaption) & "&nbsp;</td>")
        '        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        '    End If
        'End If
        '' ---------------------------------------------------------------

        '' -- Print Period -----------------------------------------------
        'strPeriodCriteria = "As on date " & MISReportFx.CommonFxn.DateCheck.DateToString(dtTo, MISReportFx.DateFormat, True)
        'If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
        '    strValue = Trim(strPeriodCriteria) & vbTab & vbTab
        '    MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        'Else
        '    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
        '    MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='" & intColCount & "' align=left valign=middle class='questions Bold'>&nbsp;" & Trim(strPeriodCriteria) & "</td>")
        '    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        'End If
        '' ---------------------------------------------------------------
        '' ================================================================================================

        '' ============== Print Column Heading ============================================================
        'If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
        '    strValue = "Item" & vbTab & "Description" _
        '        & IIf(Val(arrParamString(63)) = 1, vbTab & "Color", "") _
        '        & IIf(Val(arrParamString(64)) = 1, vbTab & "Size", "") _
        '        & IIf(Val(arrParamString(65)) = 1, vbTab & "Expiry Date", "")
        '    For intColLoop = 0 To arrDaysSlab.Length - 1
        '        strValue1 = IIf(intColLoop < arrDaysSlab.Length - 1, "<=", ">") & " " & Format(Val(arrDaysSlab(intColLoop)), "0") & " days"
        '        strValue &= vbTab & strValue1 & IIf(blnShowValue, vbTab & strValue1, "")
        '    Next
        '    strValue &= vbTab & "Total" & IIf(blnShowValue, vbTab & "Total", "")
        '    MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

        '    If blnShowValue Then
        '        strValue = "" & vbTab & "" _
        '            & IIf(Val(arrParamString(63)) = 1, vbTab, "") _
        '            & IIf(Val(arrParamString(64)) = 1, vbTab, "") _
        '            & IIf(Val(arrParamString(65)) = 1, vbTab, "")
        '        For intColLoop = 0 To arrDaysSlab.Length
        '            strValue &= vbTab & "Qty" & vbTab & "Value"
        '        Next
        '        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        '    End If
        'Else
        '    intWidth = 24 : intColSpan = 2
        '    If Val(arrParamString(63)) <> 1 Then intWidth += 6 : intColSpan += 1
        '    If Val(arrParamString(64)) <> 1 Then intWidth += 4 : intColSpan += 1
        '    If Val(arrParamString(65)) <> 1 Then intWidth += 6 : intColSpan += 1

        '    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
        '    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='" & intWidth & "%' colspan='" & intColSpan & "' " & IIf(blnShowValue, "rowspan='2'", "") & " align=center valign=middle class='silver BorderLeftSilver BorderTopSilver BorderRightWhite questions Bold'>Item</td>")
        '    If Val(arrParamString(63)) = 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' " & IIf(blnShowValue, "rowspan='2'", "") & " align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Color</td>")
        '    If Val(arrParamString(64)) = 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' " & IIf(blnShowValue, "rowspan='2'", "") & " align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Size</td>")
        '    If Val(arrParamString(65)) = 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' " & IIf(blnShowValue, "rowspan='2'", "") & " align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Expiry Date</td>")
        '    For intColLoop = 0 To arrDaysSlab.Length - 1
        '        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' " & IIf(blnShowValue, "colspan='2'", "") & " align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>" & IIf(intColLoop < arrDaysSlab.Length - 1, "<=", ">") & "&nbsp;" & Format(Val(arrDaysSlab(intColLoop)), "0") & " days" & "</td>")
        '    Next
        '    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' " & IIf(blnShowValue, "colspan='2'", "") & " align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Total</td>")
        '    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

        '    If blnShowValue Then
        '        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
        '        For intColLoop = 0 To arrDaysSlab.Length
        '            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questions Bold'>Qty</td>")
        '            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=center valign=middle class='silver BorderTopWhite " & IIf(intColLoop < arrDaysSlab.Length, "BorderRightWhite", "BorderRightSilver") & " questions Bold'>Value</td>")
        '        Next
        '        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        '    End If
        'End If
        '' ================================================================================================
    End Sub
#End Region

#Region " Build Query "
    Private Function StockAgeAnalysisMainQuery() As String
        Dim strMainQry, strSelect, strJoinON, strGroupBy As String

        ' ==============  Build Main Query ===============================================================
        ' ---- Verify Columns as Included -------------------------------
        strSelect = "" : strJoinON = "" : strGroupBy = ""
        If Val(arrParamString(61)) = 1 Then             ' Company
            strSelect &= "stk.CompanyID, ISNULL(gdCompany.DisplayName,'') As CompanyName, "
            strGroupBy &= "stk.CompanyID, ISNULL(gdCompany.DisplayName,''), "
            strJoinON &= "Inner Join AssoHeader gdCompany on gdCompany.pRowID = stk.CompanyID "
        Else : strSelect &= "Convert(char(10), '') As CompanyID, Convert(varchar(100), '') As CompanyName, "
        End If
        If Val(arrParamString(62)) = 1 Then             ' Store
            strSelect &= "stk.StoreID, ISNULL(gdStore.MainDescr,'') As StoreName, "
            strGroupBy &= "stk.StoreID, ISNULL(gdStore.MainDescr,''), "
            strJoinON &= "Inner Join GenMst gdStore on gdStore.pGenRowID = stk.StoreID "
        Else : strSelect &= "Convert(char(10), '') As StoreID, Convert(varchar(100), '') As StoreName, "
        End If
        If Val(arrParamString(63)) = 1 Then             ' Color
            strSelect &= "ISNULL(stk.ColorID,'') As ColorID, ISNULL(gdColor.MainDescr,'') As ColorDescr, "
            strGroupBy &= "ISNULL(stk.ColorID,''), ISNULL(gdColor.MainDescr,''), "
            strJoinON &= "Left Join GenMst gdColor On gdColor.GenID = '010' And gdColor.pGenRowID = stk.ColorID "
        Else : strSelect &= "Convert(char(10), '') As ColorID, Convert(varchar(100), '') As ColorDescr, "
        End If
        If Val(arrParamString(64)) = 1 Then             ' Size
            strSelect &= "ISNULL(stk.SizeID,'') As SizeID, ISNULL(gdSize.SizeGroupDescr,'') As SizeDescr, "
            strGroupBy &= "ISNULL(stk.SizeID,''), ISNULL(gdSize.SizeGroupDescr,''), "
            strJoinON &= "Left Join GenSizeGroupMst gdSize on gdSize.pRowID = stk.SizeID "
        Else : strSelect &= "Convert(char(10), '') As SizeID, Convert(varchar(100), '') As SizeDescr, "
        End If
        If Val(arrParamString(65)) = 1 Then             ' Expiry
            strSelect &= "stk.ExpiryDt, " : strGroupBy &= "stk.ExpiryDt, "
        Else : strSelect &= "Convert(datetime, null) As ExpiryDt, "
        End If
        ' ---------------------------------------------------------------

        ' ---- Build Main Query -----------------------------------------
        strMainQry = " Select " & strSelect & " stk.ItemID, itm.ItemNo, itm.itemDescr, Sum(stk.StockQty) As StockQty " & _
            " From StockDetail stk " & _
            " Inner Join ItemMst itm on itm.pRowID = stk.ItemID " & strJoinON & " " & _
            " Where stk.FinYearID = '" & colFinYr.Item("FiscalYearID") & "' " & _
            "           And stk.StockDt >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(colFinYr.Item("FiscalYearOpeningDate"), MISReportFx.DateFormat) & " " & _
            "           And stk.StockDt <= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " "

        ' -- Selection Criteria
        ' Item
        If Trim(arrParamString(60)) <> "" Then strMainQry &= " And stk.ItemID = '" & Trim(arrParamString(60)) & "' "

        ' Company, Store
        If Trim(arrParamString(81)) <> "" Then strMainQry &= " And stk.CompanyID " & IIf(InStr(Trim(LCase(arrParamString(81))), "null") > 0, " is null ", "in(" & Trim(arrParamString(81)) & ")")
        If Trim(arrParamString(82)) <> "" Then strMainQry &= " And stk.StoreID " & IIf(InStr(Trim(LCase(arrParamString(82))), "null") > 0, " is null ", "in(" & Trim(arrParamString(82)) & ")")

        ' Product Category
        If Trim(arrParamString(83)) <> "" Then strMainQry &= " And stk.ItemID in (Select itm.pRowID From ItemMst itm " & _
            " Inner Join GenMst gdProd on gdProd.pGenRowID = itm.ProdID " & _
            " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
            " Where itm.pRowID = stk.ItemID " & _
            "       And gdSC.chrVal1 " & IIf(InStr(Trim(LCase(arrParamString(83))), "null") > 0, " is null ", "in(" & Trim(arrParamString(83)) & ") ") & " " & _
            "   ) "

        ' Product Sub Category
        If Trim(arrParamString(84)) <> "" Then strMainQry &= " And stk.ItemID in (Select itm.pRowID From ItemMst itm " & _
            " Inner Join GenMst gdProd on gdProd.pGenRowID = itm.ProdID " & _
            " Where itm.pRowID = stk.ItemID " & _
            "       And gdProd.chrVal3 " & IIf(InStr(Trim(LCase(arrParamString(84))), "null") > 0, " is null ", "in(" & Trim(arrParamString(84)) & ") ") & " " & _
            "   ) "

        ' Product
        If Trim(arrParamString(85)) <> "" Then strMainQry &= " And stk.ItemID in (Select itm.pRowID From ItemMst itm " & _
            " Where itm.pRowID = stk.ItemID " & _
            "       And itm.ProdID " & IIf(InStr(Trim(LCase(arrParamString(85))), "null") > 0, " is null ", "in(" & Trim(arrParamString(85)) & ") ") & " " & _
            "   ) "

        ' Group by
        strMainQry &= " Group by " & strGroupBy & " stk.ItemID, itm.ItemNo, itm.itemDescr Having Sum(stk.StockQty) > 0 "
        strMainQry &= "Order by CompanyID, StoreID, ItemNo, ColorDescr, ExpiryDt, SizeID "
        ' ---------------------------------------------------------------
        ' ================================================================================================

        Return strMainQry
    End Function
    Private Function StockAgeAnalysisTrxQuery(ByVal drItem As DataRow) As DataTable
        Dim strTrxQry, strBaseQry, strWhere As String
        Dim blnStore, blnCompany As Boolean

        blnCompany = Val(arrParamString(61)) = 0 And Trim(arrParamString(81)) = ""
        blnStore = Val(arrParamString(62)) = 0 And Trim(arrParamString(82)) = ""
        ' ==============  Build Transactional Query ======================================================
        ' ---- Verify Columns as Included -------------------------------
        strWhere = ""
        If Val(arrParamString(61)) = 1 Then             ' Company
            strWhere &= " And cHdr.CompanyID = '" & drItem.Item("CompanyID") & "' "
        End If
        If Val(arrParamString(62)) = 1 Then             ' Store
            strWhere &= " And cHdr.StoreID = '" & drItem.Item("StoreID") & "' "
        End If
        If Val(arrParamString(63)) = 1 Then             ' Color
            strWhere &= " And cDtl.ColorID " & IIf(Trim(drItem.Item("ColorID")) = "", "is null", " = '" & drItem.Item("ColorID") & "'") & " "
        End If
        If Val(arrParamString(64)) = 1 Then             ' Size
            strWhere &= " And cDtl.SizeID " & IIf(Trim(drItem.Item("SizeID")) = "", "is null", " = '" & drItem.Item("SizeID") & "'") & " "
        End If
        If Val(arrParamString(65)) = 1 Then             ' Expiry
            If IsDBNull(drItem.Item("ExpiryDt")) Then
                strWhere &= " And cDtl.ExpiryDt is null"
            Else
                strWhere &= " And cDtl.ExpiryDt = '" & Format(drItem.Item("ExpiryDt"), "dd-MMM-yyyy") & "' "
            End If
        End If
        ' ---------------------------------------------------------------

        ' ---- Build Base Query -----------------------------------------
        strBaseQry = " Select cDtl.recType, cDtl.Rate, ISNULL(cDtl.StockDt,cHdr.StockDt) As StockDt, " & _
            " ISNULL(Case When Convert( int, cHdr.TrxType) = 11 Then cDtl.AcceptedQty " & _
            "           When Convert( int, cHdr.TrxType) in (12, 31) Then cDtl.PhysicalQty " & _
            "           When Convert( int, cHdr.TrxType) = 81 Then cDtl.Qty " & _
            "           When Convert( int, cHdr.TrxType) = 86 And cDtl.recType = 'I' Then cDtl.Qty " & _
            "           Else 0 End,0) As RQty, " & _
            " ISNULL(Case When Convert( int, cHdr.TrxType) = 26 Then cDtl.Qty " & _
            "           When Convert( int, cHdr.TrxType) in (36, 46) Then cDtl.PhysicalQty " & _
            "           When Convert( int, cHdr.TrxType) = 86 And cDtl.recType = 'O' Then cDtl.Qty " & _
            "           Else 0 End,0) As IQty " & _
            " From ChallanDtl cDtl " & _
            " Inner Join ChallanHdr cHdr on cHdr.pRowID = cDtl.ChallanHdrID " & _
            " Where ( (Convert( int, cHdr.TrxType) in (11, 12, 26, 31, 46, 81) And Convert( int, cHdr.Status) = 20) " & _
            "           Or (Convert( int, cHdr.TrxType) in (86) And Convert( int, cHdr.Status) = 65) ) " & _
            "   And cDtl.ItemID = '" & drItem.Item("ItemID") & "' " & strWhere & " " & _
            "   And ISNULL(cDtl.StockDt,cHdr.StockDt) >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(colFinYr.Item("FiscalYearOpeningDate"), MISReportFx.DateFormat) & " " & _
            "           And ISNULL(cDtl.StockDt,cHdr.StockDt) <= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " "
        ' ---------------------------------------------------------------
        ' ================================================================================================

        ' =============== Build Main Query ===============================================================
        ' ---- Build Trx Query ------------------------------------------
        strTrxQry = "Select tbl.recType, tbl.Rate, tbl.StockDt, " & _
            " DateDiff( d, tbl.StockDt, " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & ") As StockDays, " & _
            " SUM(tbl.RQty) As RQty, SUM(tbl.IQty) As IQty, " & _
            " SUM(Convert(money,tbl.RQty*tbl.Rate)) As RVal " & _
            " From (" & strBaseQry & ") tbl " & _
            " Where 1=1 "
        strTrxQry &= "Group by tbl.recType, tbl.Rate, tbl.StockDt " & _
            " Order by StockDt, recType "
        ' ---------------------------------------------------------------
        ds = MISReportFx.CommonFxn.GetData(strTrxQry)
        ' ================================================================================================

        ' =============== Calculate Stock Value ==========================================================
        Dim iReceive, iIssue As Integer
        Dim dblAdjust, dblIQty, dblIVal As Double
        Dim drR(), drI() As DataRow
        drI = ds.Tables(0).Select("recType = 'O' And IQty > 0 ", "StockDt, recType")
        For iIssue = 0 To drI.Length - 1
            drR = ds.Tables(0).Select("recType = 'I' And RQty > 0 ", "StockDt, recType")
            dblIVal = 0 : dblIQty = drI(iIssue).Item("IQty")
            For iReceive = 0 To drR.Length - 1
                If System.Math.Round(dblIQty, 0) <= 0 Then Exit For
                dblAdjust = System.Math.Min(dblIQty, drR(iReceive).Item("RQty"))
                dblIQty -= dblAdjust
                drR(iReceive).Item("RQty") -= dblAdjust
                drR(iReceive).Item("RVal") = drR(iReceive).Item("RQty") * drR(iReceive).Item("Rate")
            Next
        Next
        ' ================================================================================================
        Return ds.Tables(0)
    End Function
#End Region

#End Region


#Region " Support Functions "
    Private Function SetRowData() As String
        Dim strSRJoinON As String
        Dim colXValue As Collection

        strSRJoinON = ""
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
        colXValue = MISReportFx.GetXValueLogistic(Val(strXValueIdx(0)), Val(strXValueIdx(1)), Val(strXValueIdx(2)), 0)
        strXCaption(0) = Trim(colXValue.Item("XValueCaption"))
        strXValue(0) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(0) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(0) = MISReportFx.GetXValueMapping(Val(strXValueIdx(0)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 2 ----------------------------------------------
        colXValue = MISReportFx.GetXValueLogistic(Val(strXValueIdx(1)), Val(strXValueIdx(0)), Val(strXValueIdx(2)), 1)
        strXCaption(1) = Trim(colXValue.Item("XValueCaption"))
        strXValue(1) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(1) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(1) = MISReportFx.GetXValueMapping(Val(strXValueIdx(1)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 3 ----------------------------------------------
        colXValue = MISReportFx.GetXValueLogistic(Val(strXValueIdx(2)), Val(strXValueIdx(0)), Val(strXValueIdx(1)), 2)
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

        ' --------------------------------------------------------------
        If blnHTML Then
            strSelCriteria = "<p class='question'>" & strSelCriteria & "</p>"
        End If

        Return strSelCriteria
    End Function
    Private Function GetAnchorStringSTK078(ByVal ReplaceStringValue As String, Optional ByVal Detail As Boolean = False)
        Dim strAnchorString, strDrillParamInfo, strDrillParamText, strDrillFullText As String

        If MISReportFx.OpenMode > 5 Then Return ""

        ' ---- Initialize Values for Drill ----------------------------------------
        strDrillParamInfo = "" : strDrillParamText = "" : strDrillFullText = ""
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") _
            & "0~MIS088" & "|23~" & IIf(Detail, 1, 0) & "|26~0"
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & "7" & Chr(34) & ", " _
             & Chr(34) & "STK078" & Chr(34) & ", " _
             & Chr(34) & "302078000" & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamInfo, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillFullText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Chr(34) & ")'>"
        ' -------------------------------------------------------------------------

        Return strAnchorString
    End Function

#End Region

End Class
