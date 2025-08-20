Imports Microsoft.VisualBasic
Imports System.Web.mail
Imports System.Web
Imports System.Web.Configuration

Public Class StockReports
    Private MISReportFx As MISReports
    Private ds As DataSet

    Private strValue, strValue1, arrParamString(), arrMoreParamInfo(), arrDaysSlab(), strAnchor, strAnchorKey As String
    Private colFinYr As Collection
    Private dtItem, dtTrx As DataTable
    Private blnPrintDetails, blnShowValue, blnShowMinStockLevel, blnActivityShow As Boolean
    Private dtFrom, dtTo As Date

    Public Sub New(ByVal objMISRep As MISReports)
        MISReportFx = objMISRep
        MISReportFx.blnHeaderFreeze = True
        ' ---- Selection Criteria ------------------------------------
        arrParamString = MISReportFx.SelectionCriteria.Split("|")
        If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)
        Dim intLoop As Integer
        For intLoop = 81 To 119
            If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                arrParamString(intLoop) = "'" & Replace(arrParamString(intLoop), ",", "','") & "'"
            End If
        Next
        blnPrintDetails = Val(arrParamString(23)) = 1
        blnShowValue = Val(arrParamString(66)) = 1
        blnShowMinStockLevel = Val(arrParamString(67)) = 1
        ' ------------------------------------------------------------

        ' ---- More Criteria -----------------------------------------
        arrMoreParamInfo = MISReportFx.MoreCriteria.Split("|")
        If arrMoreParamInfo.Length < 10 Then ReDim Preserve arrMoreParamInfo(9)
        ' ------------------------------------------------------------
    End Sub
    Public Sub GenerateMISReport()

        MISReportFx.ProcessMessage = "Retrieving Data.."

        ' -- Generate Report --------------------------------------------
        Select Case MISReportFx.RepID
            Case "STK078", "STK079"             ' Stock Ledger
                GenerateStockLedger()
            Case "STK080", "STK083"             ' Location wise Stock
                GenerateStockLocationWise()
            Case "STK081", "STK084"             ' Stock - Age Analysis
                GenerateStockAgeAnalysis()
            Case "STK086", "STK087"             ' Min Stock Level
                GenerateMinStckLevel()
            Case "STK088", "STK089"             ' Delv Delay Tgt
                GenerateDelyDelvRpt()
            Case "STK090"                       ' Material Tracking
                GenerateMaterialTracking()
        End Select
        ' ---------------------------------------------------------------

        ' -- Build Selection Criteria String -------------------------------
        If Val(MISReportFx.OpenMode) <> 10 Then
            strValue = BuildSelectionCriteriaMIS()
            MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        End If
        ' ---------------------------------------------------------------

    End Sub

#Region " Stock Ledger - 078 "
    Private Sub GenerateStockLedger()
        Dim strQry As String
        If MISReportFx.RepID = "STK079" Then blnActivityShow = True 'Toram Activity Show in Stock-RM By Deepak(25May2015)
        ' ============== Fetch Data ======================================================================
        ' ---- Get Fiscal Tear ------------------------------------------
        colFinYr = MISReportFx.CommonFxn.GetFiscalYear(arrParamString(2))

        Try
            dtFrom = MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(2), MISReportFx.DateFormat)
        Catch ex As Exception
            dtFrom = MISReportFx.CommonFxn.DateCheck.GetStringToDate(colFinYr.Item("FiscalYearOpeningDate"), MISReportFx.DateFormat)
        End Try
        Try
            dtTo = MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(3), MISReportFx.DateFormat)
        Catch ex As Exception
            dtTo = MISReportFx.CommonFxn.DateCheck.GetStringToDate(colFinYr.Item("FiscalYearClosingDate"), MISReportFx.DateFormat)
        End Try
        ' ---------------------------------------------------------------

        ' ---- Build Query ----------------------------------------------

        strQry = StockLedgerMainQuery()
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
        StockLedgerReport()
        ' ---------------------------------------------------------------
    End Sub

#Region " Format Report "
    Private Sub StockLedgerReport()
        Dim i, j, k, intColCount As Integer
        Dim strLastCompanyID, strLastStoreID, strLastItemID, strRowTabString As String
        Dim dblItemOQty, dblItemOVal, dblItemRQty, dblItemRVal, dblItemIQty, dblItemIVal As Double
        Dim dblOQty, dblOVal, dblRQty, dblRVal, dblIQty, dblIVal, dblCQty, dblCVal As Double
        Dim dblGOVal, dblGRVal, dblGIVal As Double
        Dim blnPrintItemKey As Boolean
        Dim drTrx() As DataRow
        'Toram Activity Show In Stock-RM-By Deepak(25May2015)
        'Previous Colspan value 4, 3 - Changed by Niraj - 05-Jan-2015
        intColCount = 5 + IIf(blnShowMinStockLevel, 1, 0) + IIf(blnPrintDetails, IIf(blnActivityShow, 5, 4), 0) + 4 + IIf(blnShowValue, 4, 0)

        ' ============== Print Column Heading ============================================================
        If InStr("--6--8--", Val(MISReportFx.OpenMode)) < 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
        StockLedgerHeading(intColCount)
        ' ================================================================================================


        ' ============== Print Report ====================================================================
        i = 0 : strLastCompanyID = "" : strLastStoreID = "" : strLastItemID = ""
        dblGOVal = 0 : dblGRVal = 0 : dblGIVal = 0
        While i < dtItem.Rows.Count              ' Main Loop
            dtTrx = Nothing

            If blnShowMinStockLevel Or Val(arrParamString(26)) = 11 Then
                dtItem.Rows(i).Item("MinStockLevel") = GetMinStockLevel(dtItem.Rows(i).Item("ItemID"), dtItem.Rows(i).Item("ColorID"), dtItem.Rows(i).Item("SizeID"), Val(arrParamString(63)) = 1, Val(arrParamString(64)) = 1)
            End If
            ' -- Check Status -----------------------------------------------
            If InStr("__21__24__", "_" & Format(Val(arrParamString(26)), "00") & "_") > 0 Then      ' 21 or 24 - Check for -ve Stock
                If Val(arrParamString(26)) = 24 And IsNothing(dtTrx) Then dtTrx = StockLedgerTrxQuery(dtItem.Rows(i))
                blnPrintItemKey = StockLedgerCheckNegativeStock(dtItem.Rows(i), dtTrx)
            ElseIf Val(arrParamString(26)) = 11 Then                                                ' 11 - Stock below MIN Levels
                blnPrintItemKey = StockLedgerCheckMinStockLevel(dtItem.Rows(i))
            Else : blnPrintItemKey = dtItem.Rows(i).Item("YearOpenQty") + dtItem.Rows(i).Item("PeriodOpenQty") <> 0 Or dtItem.Rows(i).Item("PeriodRQty") + dtItem.Rows(i).Item("PeriodIQty") <> 0
            End If
            ' ---------------------------------------------------------------

            If blnPrintItemKey Then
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

                ' -- Print Store ------------------------------------------------
                If Trim(dtItem.Rows(i).Item("StoreName")) <> "" And Trim(arrParamString(82)) = "" And strLastStoreID <> dtItem.Rows(i).Item("StoreID") Then
                    If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                        strValue = Trim(dtItem.Rows(i).Item("StoreName")) & vbTab & vbTab
                        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
                    Else
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='5' align=left valign=middle class='BorderLeftSilver BorderTop BorderRight questions Bold'>" & Trim(dtItem.Rows(i).Item("StoreName")) & "&nbsp;</td>")
                        For k = 5 To intColCount - 1
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left valign=middle class='BorderTop " & IIf(k < intColCount - 1, "BorderRight", "BorderRightSilver") & " questions Bold'>&nbsp;</td>")
                        Next
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                    End If
                End If
                ' ---------------------------------------------------------------

                ' -- Calculate Opening Values for the Item Key ------------------
                dblItemOQty = (dtItem.Rows(i).Item("YearOpenQty") + dtItem.Rows(i).Item("PeriodOpenQty"))
                dblItemOVal = 0
                If blnShowValue Then
                    If IsNothing(dtTrx) Then dtTrx = StockLedgerTrxQuery(dtItem.Rows(i))
                    strValue = "TrxTypeID = 81 Or intStockDt < " & MISReportFx.CommonFxn.DateCheck.DateToInteger(dtFrom) & ""
                    dblItemRVal = MISReportFx.FrontObject.ComputeDataTable(dtTrx, "SUM(RVal)", strValue)
                    dblItemIVal = MISReportFx.FrontObject.ComputeDataTable(dtTrx, "SUM(IVal)", strValue)
                    If dblItemOQty > 0 Then dblItemOVal = dblItemRVal - dblItemIVal
                    dblGOVal += dblItemOVal
                End If
                ' ---------------------------------------------------------------

                If Not blnPrintDetails Then     ' Print Summary
                    ' -- Print Summary ----------------------------------------------
                    dblItemRVal = 0 : dblItemIVal = 0 : dblCVal = 0
                    dblCQty = dblItemOQty + dtItem.Rows(i).Item("PeriodRQty") - dtItem.Rows(i).Item("PeriodIQty")
                    If blnShowValue Then
                        strValue = "TrxTypeID <> 81 And intStockDt >= " & MISReportFx.CommonFxn.DateCheck.DateToInteger(dtFrom) & " " & _
                            " And intStockDt <= " & MISReportFx.CommonFxn.DateCheck.DateToInteger(dtTo) & " "
                        If dtItem.Rows(i).Item("PeriodRQty") > 0 Then dblItemRVal = MISReportFx.FrontObject.ComputeDataTable(dtTrx, "SUM(RVal)", strValue)
                        If dtItem.Rows(i).Item("PeriodIQty") > 0 Then dblItemIVal = MISReportFx.FrontObject.ComputeDataTable(dtTrx, "SUM(IVal)", strValue)
                        If dblCQty > 0 Then dblCVal = dblItemOVal + dblItemRVal - dblItemIVal
                        dblGRVal += dblItemRVal : dblGIVal += dblItemIVal
                    End If

                    ' Build Anchor
                    strAnchorKey = "60~" & Trim(dtItem.Rows(i).Item("ItemID"))
                    If Trim(dtItem.Rows(i).Item("CompanyID")) <> "" Then strAnchorKey &= "|81~" & Trim(dtItem.Rows(i).Item("CompanyID")) & "~" & Trim(dtItem.Rows(i).Item("CompanyName"))
                    If Trim(dtItem.Rows(i).Item("StoreID")) <> "" Then strAnchorKey &= "|82~" & Trim(dtItem.Rows(i).Item("StoreID")) & "~" & Trim(dtItem.Rows(i).Item("StoreName"))
                    strAnchor = GetAnchorStringSTK078(strAnchorKey, True)

                    If InStr("--6--8--", Val(MISReportFx.OpenMode)) < 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    strRowTabString = StockLedgerPrintItemKey(dtItem.Rows(i), strAnchor, strLastItemID = Trim(dtItem.Rows(i).Item("ItemID")))
                    If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                        'Toram Activity Show In Stock-RM-By Deepak(25May2015)
                        If blnPrintDetails Then strRowTabString &= vbTab & vbTab & vbTab & IIf(blnActivityShow, vbTab, "")
                        strRowTabString &= vbTab & IIf(dblItemOQty <> 0, Format(dblItemOQty, "##,##0.##;(##,##0.##)"), "")
                        If blnShowValue Then strRowTabString &= vbTab & IIf(dblItemOVal > 0, Format(dblItemOVal, "##,##0.##;(##,##0.##)"), "")
                        strRowTabString &= vbTab & IIf(dtItem.Rows(i).Item("PeriodRQty") <> 0, Format(dtItem.Rows(i).Item("PeriodRQty"), "##,##0.##;(##,##0.##)"), "")
                        If blnShowValue Then strRowTabString &= vbTab & IIf(dblItemRVal > 0, Format(dblItemRVal, "##,##0.##;(##,##0.##)"), "")
                        strRowTabString &= vbTab & IIf(dtItem.Rows(i).Item("PeriodIQty") <> 0, Format(dtItem.Rows(i).Item("PeriodIQty"), "##,##0.##;(##,##0.##)"), "")
                        If blnShowValue Then strRowTabString &= vbTab & IIf(dblItemIVal > 0, Format(dblItemIVal, "##,##0.##;(##,##0.##)"), "")
                        strRowTabString &= vbTab & IIf(dblCQty <> 0, Format(dblCQty, "##,##0.##;(##,##0.##)"), "")
                        If blnShowValue Then strRowTabString &= vbTab & IIf(dblCVal > 0, Format(dblCVal, "##,##0.##;(##,##0.##)"), "")
                        MISReportFx.PutValue(MISReportFx.OpenMode, strRowTabString)
                    Else
                        If blnPrintDetails Then     ' Print Details
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='5%' align=left valign=top class='BorderTop BorderRight questions'>&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='5%' align=left valign=top class='BorderTop BorderRight questions'>&nbsp;</td>")
                            'Add column for Party (split from Particular)  Stock Ledger -RM by Niraj - 05-jan-2016
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='8%' align=left valign=top class='BorderTop BorderRight questions'>&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align=left valign=top class='BorderTop BorderRight questions'>&nbsp;</td>")
                            'Toram Activity Show In Stock-RM-By Deepak(25May2015)
                            If blnActivityShow Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=left valign=top class='BorderTop BorderRight questions'>&nbsp;</td>")
                        End If
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=right valign=top class='BorderTop BorderRight questions'>" & strAnchor & "<span " & IIf(dblItemOQty < 0, " style='color:red'", "") & ">" & IIf(dblItemOQty <> 0, Format(dblItemOQty, "##,##0.##;(##,##0.##)"), "") & "</span></a>&nbsp;</td>")
                        If blnShowValue Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=right valign=top class='BorderTop BorderRight questions'>" & strAnchor & IIf(dblItemOVal > 0, Format(dblItemOVal, "##,##0.00;(##,##0.00)"), "") & "</a>&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=right valign=top class='BorderTop BorderRight questions'>" & strAnchor & IIf(dtItem.Rows(i).Item("PeriodRQty") > 0, Format(dtItem.Rows(i).Item("PeriodRQty"), "##,##0.##;(##,##0.##)"), "") & "</a>&nbsp;</td>")
                        If blnShowValue Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=right valign=top class='BorderTop BorderRight questions'>" & strAnchor & IIf(dblItemRVal > 0, Format(dblItemRVal, "##,##0.00;(##,##0.00)"), "") & "</a>&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=right valign=top class='BorderTop BorderRight questions'>" & strAnchor & IIf(dtItem.Rows(i).Item("PeriodIQty") > 0, Format(dtItem.Rows(i).Item("PeriodIQty"), "##,##0.##;(##,##0.##)"), "") & "</a>&nbsp;</td>")
                        If blnShowValue Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=right valign=top class='BorderTop BorderRight questions'>" & strAnchor & IIf(dblItemIVal > 0, Format(dblItemIVal, "##,##0.00;(##,##0.00)"), "") & "</a>&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=right valign=top class='BorderTop " & IIf(blnShowValue, "BorderRight", "BorderRightSilver") & " questions'>" & strAnchor & "<span " & IIf(dblCQty < 0, " style='color:red'", "") & ">" & IIf(dblCQty <> 0, Format(dblCQty, "##,##0.##;(##,##0.##)"), "") & "</span></a>&nbsp;</td>")
                        If blnShowValue Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=right valign=top class='BorderTop BorderRightSilver questions'>" & strAnchor & IIf(dblCVal > 0, Format(dblCVal, "##,##0.00;(##,##0.00)"), "") & "</a>&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                    End If
                    ' ---------------------------------------------------------------

                ElseIf dtItem.Rows(i).Item("YearOpenQty") + dtItem.Rows(i).Item("PeriodOpenQty") <> 0 And dtItem.Rows(i).Item("PeriodRQty") + dtItem.Rows(i).Item("PeriodIQty") = 0 Then
                    ' -- Print Detail with No Transaction ---------------------------
                    ' Build Anchor
                    strAnchor = ""
                    If InStr("--6--8--", Val(MISReportFx.OpenMode)) < 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    strRowTabString = StockLedgerPrintItemKey(dtItem.Rows(i), strAnchor, strLastItemID = Trim(dtItem.Rows(i).Item("ItemID")))
                    If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                        'Toram Activity Show In Stock-RM-By Deepak(25May2015)
                        If blnPrintDetails Then strRowTabString &= vbTab & vbTab & vbTab & IIf(blnActivityShow, vbTab, "")
                        strRowTabString &= vbTab & IIf(dblItemOQty <> 0, Format(dblItemOQty, "##,##0.##;(##,##0.##)"), "")
                        If blnShowValue Then strRowTabString &= vbTab & IIf(dblItemOVal > 0, Format(dblItemOVal, "##,##0.##;(##,##0.##)"), "")
                        strRowTabString &= vbTab
                        If blnShowValue Then strRowTabString &= vbTab
                        strRowTabString &= vbTab
                        If blnShowValue Then strRowTabString &= vbTab
                        strRowTabString &= vbTab & IIf(dblItemOQty <> 0, Format(dblItemOQty, "##,##0.##;(##,##0.##)"), "")
                        If blnShowValue Then strRowTabString &= vbTab & IIf(dblItemOVal > 0, Format(dblItemOVal, "##,##0.##;(##,##0.##)"), "")
                        MISReportFx.PutValue(MISReportFx.OpenMode, strRowTabString)
                    Else
                        If blnPrintDetails Then     ' Print Details
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='5%' align=left valign=top class='BorderTop BorderRight questions'>&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='5%' align=left valign=top class='BorderTop BorderRight questions'>&nbsp;</td>")
                            'Add column for Party (split from Particular) Stock Ledger -RM by Niraj - 05-jan-2016
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='8%' align=left valign=top class='BorderTop BorderRight questions'>&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align=left valign=top class='BorderTop BorderRight questions'>&nbsp;</td>")
                            'Toram Activity Show In Stock-RM-By Deepak(25May2015)
                            If blnActivityShow Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=left valign=top class='BorderTop BorderRight questions'>&nbsp;</td>")
                        End If
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=right valign=top class='BorderTop BorderRight questions'>" & strAnchor & "<span " & IIf(dblItemOQty < 0, " style='color:red'", "") & ">" & IIf(dblItemOQty <> 0, Format(dblItemOQty, "##,##0.##;(##,##0.##)"), "") & "</span></a>&nbsp;</td>")
                        If blnShowValue Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=right valign=top class='BorderTop BorderRight questions'>" & IIf(dblItemOVal > 0, Format(dblItemOVal, "##,##0.00;(##,##0.00)"), "") & "</a>&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=right valign=top class='BorderTop BorderRight questions'>&nbsp;</td>")
                        If blnShowValue Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=right valign=top class='BorderTop BorderRight questions'>&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=right valign=top class='BorderTop BorderRight questions'>&nbsp;</td>")
                        If blnShowValue Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=right valign=top class='BorderTop BorderRight questions'>&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=right valign=top class='BorderTop " & IIf(blnShowValue, "BorderRight", "BorderRightSilver") & " questions'>" & strAnchor & "<span " & IIf(dblItemOQty < 0, " style='color:red'", "") & ">" & IIf(dblItemOQty <> 0, Format(dblItemOQty, "##,##0.##;(##,##0.##)"), "") & "</span></a>&nbsp;</td>")
                        If blnShowValue Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=right valign=top class='BorderTop BorderRightSilver questions'>" & IIf(dblItemOVal > 0, Format(dblItemOVal, "##,##0.00;(##,##0.00)"), "") & "</a>&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                    End If
                    ' ---------------------------------------------------------------
                Else
                    If IsNothing(dtTrx) Then dtTrx = StockLedgerTrxQuery(dtItem.Rows(i))
                    strValue = "TrxTypeID <> 81 And intStockDt >= " & MISReportFx.CommonFxn.DateCheck.DateToInteger(dtFrom) & " " & _
                        " And intStockDt <= " & MISReportFx.CommonFxn.DateCheck.DateToInteger(dtTo) & ""
                    drTrx = dtTrx.Select(strValue, "StockDt, recAddDt, intStockDt, recType")

                    dblOQty = dblItemOQty : dblOVal = dblItemOVal
                    dblItemRQty = 0 : dblItemRVal = 0 : dblItemIQty = 0 : dblItemIVal = 0
                    For j = 0 To drTrx.Length - 1

                        dblRQty = drTrx(j).Item("RQty") : dblRVal = IIf(dblRQty > 0, drTrx(j).Item("RVal"), 0)
                        dblIQty = drTrx(j).Item("IQty") : dblIVal = IIf(dblIQty > 0, drTrx(j).Item("IVal"), 0)
                        dblCQty = dblOQty + dblRQty - dblIQty : dblCVal = IIf(dblCQty > 0, dblOVal + dblRVal - dblIVal, 0)

                        dblItemRQty += dblRQty : dblItemRVal += dblRVal
                        dblItemIQty += dblIQty : dblItemIVal += dblIVal

                        ' -- Build Anchor ----------------------------------------------
                        strAnchor = ""
                        strAnchorKey = "<a class='questions' href='javascript:CallForm(" _
                            & Chr(34) & IIf(MISReportFx.RepID = "STK079", "CHLNENTRM", "CHLNENT") & Chr(34) & ", " _
                            & Chr(34) & Trim(drTrx(j).Item("ChallanHdrID")) & Chr(34) & ", " _
                            & Chr(34) & ", " & Chr(34) & ", " & Chr(34) & Chr(34) & ")'>"
                        ' ---------------------------------------------------------------

                        ' -- Print Detail with Transaction ------------------------------
                        If InStr("--6--8--", Val(MISReportFx.OpenMode)) < 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                        strRowTabString = StockLedgerPrintItemKey(dtItem.Rows(i), strAnchor, strLastItemID = Trim(dtItem.Rows(i).Item("ItemID")), j > 0)

                        If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                            If blnPrintDetails Then
                                strRowTabString &= vbTab & Trim(drTrx(j).Item("ChallanNo")) _
                                    & vbTab & MISReportFx.CommonFxn.DateCheck.DateToString(drTrx(j).Item("StockDt"), MISReportFx.DateFormat, False, False) _
                                    & vbTab & Trim(drTrx(j).Item("Particulars")) & IIf(blnActivityShow, vbTab & Trim(drTrx(j).Item("Activity")), "")
                                'Toram Activity Show In Stock-RM-By Deepak(25May2015)
                            End If
                            strRowTabString &= vbTab & IIf(dblOQty <> 0, Format(dblOQty, "##,##0.##;(##,##0.##)"), "")
                            If blnShowValue Then strRowTabString &= vbTab & IIf(dblOVal > 0, Format(dblOVal, "##,##0.##;(##,##0.##)"), "")
                            strRowTabString &= vbTab & IIf(dblRQty <> 0, Format(dblRQty, "##,##0.##;(##,##0.##)"), "")
                            If blnShowValue Then strRowTabString &= vbTab & IIf(dblRVal > 0, Format(dblRVal, "##,##0.##;(##,##0.##)"), "")
                            strRowTabString &= vbTab & IIf(dblIQty <> 0, Format(dblIQty, "##,##0.##;(##,##0.##)"), "")
                            If blnShowValue Then strRowTabString &= vbTab & IIf(dblIVal > 0, Format(dblIVal, "##,##0.##;(##,##0.##)"), "")
                            strRowTabString &= vbTab & IIf(dblCQty <> 0, Format(dblCQty, "##,##0.##;(##,##0.##)"), "")
                            If blnShowValue Then strRowTabString &= vbTab & IIf(dblCVal > 0, Format(dblCVal, "##,##0.##;(##,##0.##)"), "")
                            MISReportFx.PutValue(MISReportFx.OpenMode, strRowTabString)
                        Else
                            If blnPrintDetails Then     ' Print Details
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='5%' align=left valign=top class='BorderTop BorderRight questions'>" & strAnchorKey & Trim(drTrx(j).Item("ChallanNo")) & "</a>&nbsp;</td>")
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='5%' nowrap align=left valign=top class='BorderTop BorderRight questions'>" & strAnchorKey & MISReportFx.CommonFxn.DateCheck.DateToString(drTrx(j).Item("StockDt"), MISReportFx.DateFormat, False, False) & "</a>&nbsp;</td>")
                                'Add column for Party (split from Particular)  Stock Ledger -RM by Niraj - 05-jan-2016
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='8%' align=left valign=top class='BorderTop BorderRight questions'>" & strAnchorKey & Trim(drTrx(j).Item("Party")) & "</a>&nbsp;</td>")
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align=left valign=top class='BorderTop BorderRight questions'>" & strAnchorKey & Trim(drTrx(j).Item("Particulars")) & "</a>&nbsp;</td>")
                                'Toram Activity Show In Stock-RM-By Deepak(25May2015)
                                If blnActivityShow Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=left valign=top class='BorderTop BorderRight questions'>" & strAnchorKey & Trim(drTrx(j).Item("Activity")) & "</a>&nbsp;</td>")
                            End If

                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=right valign=top class='BorderTop BorderRight questions'>" & strAnchor & "<span " & IIf(dblOQty < 0, " style='color:red'", "") & ">" & IIf(dblOQty <> 0, Format(dblOQty, "##,##0.##;(##,##0.##)"), "") & "</span></a>&nbsp;</td>")
                            If blnShowValue Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=right valign=top class='BorderTop BorderRight questions'>" & strAnchor & IIf(dblOVal > 0, Format(dblOVal, "##,##0.00;(##,##0.00)"), "") & "</a>&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=right valign=top class='BorderTop BorderRight questions'>" & strAnchor & IIf(dblRQty > 0, Format(dblRQty, "##,##0.##;(##,##0.##)"), "") & "</a>&nbsp;</td>")
                            If blnShowValue Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=right valign=top class='BorderTop BorderRight questions'>" & IIf(dblRVal > 0, Format(dblRVal, "##,##0.00;(##,##0.00)"), "") & "</a>&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=right valign=top class='BorderTop BorderRight questions'>" & strAnchor & IIf(dblIQty > 0, Format(dblIQty, "##,##0.##;(##,##0.##)"), "") & "</a>&nbsp;</td>")
                            If blnShowValue Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=right valign=top class='BorderTop BorderRight questions'>" & strAnchor & IIf(dblIVal > 0, Format(dblIVal, "##,##0.00;(##,##0.00)"), "") & "</a>&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=right valign=top class='BorderTop " & IIf(blnShowValue, "BorderRight", "BorderRightSilver") & " questions'>" & strAnchor & "<span " & IIf(dblCQty < 0, " style='color:red'", "") & ">" & IIf(dblCQty <> 0, Format(dblCQty, "##,##0.##;(##,##0.##)"), "") & "</span></a>&nbsp;</td>")
                            If blnShowValue Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=right valign=top class='BorderTop BorderRightSilver questions'>" & strAnchor & IIf(dblCVal > 0, Format(dblCVal, "##,##0.00;(##,##0.00)"), "") & "</a>&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        End If
                        ' ---------------------------------------------------------------
                        dblOQty = dblCQty : dblOVal = dblCVal
                    Next

                    ' -- Print Item Totals ------------------------------------------
                    dblGRVal += dblItemRVal : dblGIVal += dblItemIVal
                    If drTrx.Length > 1 Then
                        dblCQty = dblItemOQty + dblItemRQty - dblItemIQty
                        dblCVal = IIf(dblCQty > 0, dblItemOVal + dblItemRVal - dblItemIVal, 0)

                        ' Build Anchor
                        strAnchor = ""
                        If InStr("--6--8--", Val(MISReportFx.OpenMode)) < 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                        strRowTabString = StockLedgerPrintItemKey(dtItem.Rows(i), strAnchor, strLastItemID = Trim(dtItem.Rows(i).Item("ItemID")), True)
                        If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                            'Toram Activity Show In Stock-RM-By Deepak(25May2015)
                            If blnPrintDetails Then strRowTabString &= vbTab & "Summary" & vbTab & vbTab & IIf(blnActivityShow, vbTab, "")
                            strRowTabString &= vbTab & IIf(dblItemOQty <> 0, Format(dblItemOQty, "##,##0.##;(##,##0.##)"), "")
                            If blnShowValue Then strRowTabString &= vbTab & IIf(dblItemOVal > 0, Format(dblItemOVal, "##,##0.##;(##,##0.##)"), "")
                            strRowTabString &= vbTab & IIf(dblItemRQty <> 0, Format(dblItemRQty, "##,##0.##;(##,##0.##)"), "")
                            If blnShowValue Then strRowTabString &= vbTab & IIf(dblItemRVal > 0, Format(dblItemRVal, "##,##0.##;(##,##0.##)"), "")
                            strRowTabString &= vbTab & IIf(dblItemIQty <> 0, Format(dblItemIQty, "##,##0.##;(##,##0.##)"), "")
                            If blnShowValue Then strRowTabString &= vbTab & IIf(dblItemIVal > 0, Format(dblItemIVal, "##,##0.##;(##,##0.##)"), "")
                            strRowTabString &= vbTab & IIf(dblCQty <> 0, Format(dblCQty, "##,##0.##;(##,##0.##)"), "")
                            If blnShowValue Then strRowTabString &= vbTab & IIf(dblCVal > 0, Format(dblCVal, "##,##0.##;(##,##0.##)"), "")
                            MISReportFx.PutValue(MISReportFx.OpenMode, strRowTabString)
                        Else
                            If blnPrintDetails Then     ' Print Details
                                'Toram Activity Show In Stock-RM-By Deepak(25May2015)
                                'Previous Colspan value 4, 3 - Changed by Niraj - 05-Jan-2015
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='20%' colspan='" & IIf(blnActivityShow, 5, 4) & "' align=left valign=top class='BorderTop BorderRight questions Bold'>&nbsp;Summary&nbsp;</td>")
                            End If

                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=right valign=top class='BorderTop BorderRight questions Bold'>" & strAnchor & "<span " & IIf(dblItemOQty < 0, " style='color:red'", "") & ">" & IIf(dblItemOQty <> 0, Format(dblItemOQty, "##,##0.##;(##,##0.##)"), "") & "</span></a>&nbsp;</td>")
                            If blnShowValue Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=right valign=top class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblItemOVal > 0, Format(dblItemOVal, "##,##0.00;(##,##0.00)"), "") & "</a>&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=right valign=top class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblItemRQty > 0, Format(dblItemRQty, "##,##0.##;(##,##0.##)"), "") & "</a>&nbsp;</td>")
                            If blnShowValue Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=right valign=top class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblItemRVal > 0, Format(dblItemRVal, "##,##0.00;(##,##0.00)"), "") & "</a>&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=right valign=top class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblItemIQty > 0, Format(dblItemIQty, "##,##0.##;(##,##0.##)"), "") & "</a>&nbsp;</td>")
                            If blnShowValue Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=right valign=top class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblItemIVal > 0, Format(dblItemIVal, "##,##0.00;(##,##0.00)"), "") & "</a>&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=right valign=top class='BorderTop " & IIf(blnShowValue, "BorderRight", "BorderRightSilver") & " questions Bold'>" & strAnchor & "<span " & IIf(dblCQty < 0, " style='color:red'", "") & ">" & IIf(dblCQty <> 0, Format(dblCQty, "##,##0.##;(##,##0.##)"), "") & "</span></a>&nbsp;</td>")
                            If blnShowValue Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=right valign=top class='BorderTop BorderRightSilver questions Bold'>" & strAnchor & IIf(dblCVal > 0, Format(dblCVal, "##,##0.00;(##,##0.00)"), "") & "</a>&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        End If
                    End If
                    ' ---------------------------------------------------------------
                End If

                strLastCompanyID = dtItem.Rows(i).Item("CompanyID")
                strLastStoreID = dtItem.Rows(i).Item("StoreID")
                strLastItemID = dtItem.Rows(i).Item("ItemID")
            End If

            i += 1
        End While

        ' -- Print Grand Total ------------------------------------------
        If blnShowValue And dtItem.Rows.Count > 0 And (dblGOVal + dblGRVal + dblGIVal) > 0 Then
            dblCVal = dblGOVal + dblGRVal - dblGIVal

            ' Build Anchor
            strAnchor = ""
            If Not blnPrintDetails Then strAnchor = GetAnchorStringSTK078("", True)

            If InStr("--6--8--", Val(MISReportFx.OpenMode)) < 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
            strRowTabString = StockLedgerPrintItemKey(dtItem.Rows(0), strAnchor, True, True)
            If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                If blnPrintDetails Then strRowTabString &= vbTab & vbTab & vbTab
                strRowTabString &= vbTab
                If blnShowValue Then strRowTabString &= vbTab & IIf(dblGOVal > 0, Format(dblGOVal, "##,##0.##;(##,##0.##)"), "")
                strRowTabString &= vbTab
                If blnShowValue Then strRowTabString &= vbTab & IIf(dblGRVal > 0, Format(dblGRVal, "##,##0.##;(##,##0.##)"), "")
                strRowTabString &= vbTab
                If blnShowValue Then strRowTabString &= vbTab & IIf(dblGIVal > 0, Format(dblGIVal, "##,##0.##;(##,##0.##)"), "")
                strRowTabString &= vbTab
                If blnShowValue Then strRowTabString &= vbTab & IIf(dblCVal > 0, Format(dblCVal, "##,##0.##;(##,##0.##)"), "")
                MISReportFx.PutValue(MISReportFx.OpenMode, strRowTabString)
            Else
                If blnPrintDetails Then     ' Print Details
                    'Toram Activity Show In Stock-RM-By Deepak(25May2015)
                    'Previous Colspan value 4, 3 - Changed by Niraj - 05-Jan-2015
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='20%' colspan='" & IIf(blnActivityShow, 5, 4) & "' align=left valign=top class='BorderTop BorderRightWhite questions Bold'>&nbsp;Grand Total&nbsp;</td>")
                End If
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=right valign=top class='BorderTop BorderRightWhite questions Bold'>&nbsp;</td>")
                If blnShowValue Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=right valign=top class='BorderTop BorderRightWhite questions Bold'>" & strAnchor & IIf(dblGOVal > 0, Format(dblGOVal, "##,##0.00;(##,##0.00)"), "") & "</a>&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=right valign=top class='BorderTop BorderRightWhite questions Bold'>&nbsp;</td>")
                If blnShowValue Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=right valign=top class='BorderTop BorderRightWhite questions Bold'>" & strAnchor & IIf(dblGRVal > 0, Format(dblGRVal, "##,##0.00;(##,##0.00)"), "") & "</a>&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=right valign=top class='BorderTop BorderRightWhite questions Bold'>&nbsp;</td>")
                If blnShowValue Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=right valign=top class='BorderTop BorderRightWhite questions Bold'>" & strAnchor & IIf(dblGIVal > 0, Format(dblGIVal, "##,##0.00;(##,##0.00)"), "") & "</a>&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=right valign=top class='BorderTop BorderRightWhite questions Bold'>&nbsp;</td>")
                If blnShowValue Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=right valign=top class='BorderTop BorderRightSilver questions Bold'>" & strAnchor & IIf(dblCVal > 0, Format(dblCVal, "##,##0.00;(##,##0.00)"), "") & "</a>&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            End If
        End If
        ' ---------------------------------------------------------------
        ' ================================================================================================

        If InStr("--6--8--", Val(MISReportFx.OpenMode)) < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td colspan='" & intColCount & "' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
        End If

    End Sub
    Private Function StockLedgerPrintItemKey(ByVal drItem As DataRow, ByVal strAnchorString As String, ByVal blnItemRepeat As Boolean, Optional ByVal blnItemKeyRepeat As Boolean = False) As String
        Dim intWidth, intColSpan As Integer
        Dim strRowString, strItemAnchor As String

        intWidth = 20 : intColSpan = 1
        If Val(arrParamString(63)) <> 1 Then intWidth += 6 : intColSpan += 1 ' Color
        If Val(arrParamString(64)) <> 1 Then intWidth += 4 : intColSpan += 1 ' Size
        If Val(arrParamString(65)) <> 1 Then intWidth += 6 : intColSpan += 1 ' Expiry Date

        strRowString = ""

        ' If condition added by Mohit to Support MISReport - STK079
        If MISReportFx.RepID = "STK079" Then
            strItemAnchor = "<a class='questions' href='javascript:CallForm(" _
                           & Chr(34) & "MET" & Chr(34) & ", " _
                           & Chr(34) & Trim(drItem.Item("ItemID")) & Chr(34) & ", " _
                           & Chr(34) & Trim(drItem.Item("ItemTypeID")) & Chr(34) & ", " _
                           & Chr(34) & Trim(drItem.Item("CategoryID")) & Chr(34) & ", " _
                           & Chr(34) & Chr(34) & ")'>"
        Else
            strItemAnchor = "<a class='questions' href='javascript:CallForm(" _
                & Chr(34) & "SET" & Chr(34) & ", " _
                & Chr(34) & Trim(drItem.Item("ItemID")) & Chr(34) & ", " _
                & Chr(34) & ", " & Chr(34) & ", " & Chr(34) & Chr(34) & ")'>"
        End If

        ' -- Item No. ---------------------------------------------------
        If MISReportFx.CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
            strValue1 &= IIf(blnItemRepeat Or blnItemKeyRepeat, "", Trim(drItem.Item("ItemNo")))
        Else
            strValue1 &= IIf(blnItemRepeat Or blnItemKeyRepeat, "", MISReportFx.FrontObject.removeZeros(drItem.Item("ItemNo"), 2))
        End If
        If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then        ' Item No.
            If MISReportFx.CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                strRowString &= IIf(blnItemRepeat Or blnItemKeyRepeat, "", Trim(drItem.Item("ItemNo")))
            Else
                strRowString &= IIf(blnItemRepeat Or blnItemKeyRepeat, "", MISReportFx.FrontObject.removeZeros(drItem.Item("ItemNo"), 2))
            End If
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
                    strRowString &= vbTab & IIf(blnItemKeyRepeat Or Trim(drItem.Item("SizeID")) = "", "", Trim(drItem.Item("SizeID")))
                Else
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=Left valign=top class='" & IIf(blnItemKeyRepeat, "", "BorderTop ") & "BorderRight questions'>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, IIf(blnPrintDetails, "", strAnchorString) & IIf(blnItemKeyRepeat Or Trim(drItem.Item("SizeID")) = "", "&nbsp;", Trim(drItem.Item("SizeID"))) & "</a></td>")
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

            ' -- Min Stock Level --------------------------------------------
            If blnShowMinStockLevel Then
                If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                    strRowString &= vbTab & IIf(blnItemKeyRepeat Or drItem.Item("MinStockLevel") > 0, Format(drItem.Item("MinStockLevel"), "##,##0.##"), "")
                Else
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=right valign=top class='" & IIf(blnItemKeyRepeat, "", "BorderTop ") & "BorderRight questions'>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, strItemAnchor & IIf(blnItemKeyRepeat, "", IIf(drItem.Item("MinStockLevel") > 0, Format(drItem.Item("MinStockLevel"), "##,##0.##"), "-")) & "</a>&nbsp;</td>")
                End If
            End If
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
        If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
            strValue = "Item" & vbTab & "Description" _
                & IIf(Val(arrParamString(63)) = 1, vbTab & "Color", "") _
                & IIf(Val(arrParamString(64)) = 1, vbTab & "Size", "") _
                & IIf(Val(arrParamString(65)) = 1, vbTab & "Expiry Date", "")
            If blnShowMinStockLevel Then strValue &= vbTab & "Min Stock Level"
            If blnPrintDetails Then     ' Print Details
                strValue &= vbTab & "Challan No." & vbTab & "Date" & vbTab & "Particulars" & IIf(blnActivityShow, vbTab & "Activity", "")
                'Toram Activity Show In Stock-RM-By Deepak(25May2015)
            End If
            strValue &= vbTab & "Opening" & IIf(blnShowValue, vbTab & "Opening", "") _
                & vbTab & "Receipt" & IIf(blnShowValue, vbTab & "Receipt", "") _
                & vbTab & "Issue" & IIf(blnShowValue, vbTab & "Issue", "") _
                & vbTab & "Closing" & IIf(blnShowValue, vbTab & "Closing", "")
            MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

            If blnShowValue Then
                strValue = "" & vbTab & "" _
                    & IIf(Val(arrParamString(63)) = 1, vbTab & "", "") _
                    & IIf(Val(arrParamString(64)) = 1, vbTab & "", "") _
                    & IIf(Val(arrParamString(65)) = 1, vbTab & "", "")
                If blnShowMinStockLevel Then strValue &= vbTab & ""
                If blnPrintDetails Then     ' Print Details
                    strValue &= vbTab & "" & vbTab & "" & vbTab & "" & IIf(blnActivityShow, vbTab, "")
                    'Toram Activity Show In Stock-RM-By Deepak(25May2015)
                End If
                strValue &= vbTab & "Qty" & vbTab & "Value" _
                    & vbTab & "Qty" & vbTab & "Value" _
                    & vbTab & "Qty" & vbTab & "Value" _
                    & vbTab & "Qty" & vbTab & "Value"
                MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
            End If
        Else
            intWidth = 24 : intColSpan = 2
            If Val(arrParamString(63)) <> 1 Then intWidth += 6 : intColSpan += 1
            If Val(arrParamString(64)) <> 1 Then intWidth += 4 : intColSpan += 1
            If Val(arrParamString(65)) <> 1 Then intWidth += 6 : intColSpan += 1

            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='" & intWidth & "%' colspan='" & intColSpan & "' " & IIf(blnShowValue, "rowspan='2'", "") & " align=center valign=middle class='silver BorderLeftSilver BorderTopSilver BorderRightWhite questions Bold'>" & IIf(MISReportFx.RepID = "STK079", "Material", "Item") & "</td>")
            If Val(arrParamString(63)) = 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' " & IIf(blnShowValue, "rowspan='2'", "") & " align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Color</td>")
            If Val(arrParamString(64)) = 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' " & IIf(blnShowValue, "rowspan='2'", "") & " align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Size</td>")
            If Val(arrParamString(65)) = 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' " & IIf(blnShowValue, "rowspan='2'", "") & " align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Expiry Date</td>")
            If blnShowMinStockLevel Then
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' " & IIf(blnShowValue, "rowspan='2'", "") & " align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Minimum<br />Stock<br />Level</td>")
            End If
            If blnPrintDetails Then     ' Print Details
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='5%' " & IIf(blnShowValue, "rowspan='2'", "") & " align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Challan No.</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='5%' " & IIf(blnShowValue, "rowspan='2'", "") & " align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Date</td>")
                'Add column for Party (split from Particular)  Stock Ledger -RM by Niraj - 05-jan-2016
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='8%' " & IIf(blnShowValue, "rowspan='2'", "") & " align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Party</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' " & IIf(blnShowValue, "rowspan='2'", "") & " align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Particulars</td>")
                'Toram Activity Show In Stock-RM-By Deepak(25May2015)
                If blnActivityShow Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' " & IIf(blnShowValue, "rowspan='2'", "") & " align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Activity</td>")
            End If
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' " & IIf(blnShowValue, "colspan='2'", "") & " align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Opening</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' " & IIf(blnShowValue, "colspan='2'", "") & " align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Receipts</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' " & IIf(blnShowValue, "colspan='2'", "") & " align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Issues</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' " & IIf(blnShowValue, "colspan='2'", "") & " align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Closing</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

            If blnShowValue Then
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questions Bold'>Qty</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questions Bold'>Value</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questions Bold'>Qty</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questions Bold'>Value</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questions Bold'>Qty</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questions Bold'>Value</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questions Bold'>Qty</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=center valign=middle class='silver BorderTopWhite BorderRightSilver questions Bold'>Value</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            End If
        End If
        ' ================================================================================================


    End Sub
#End Region

#Region " Build Query "
    Private Function StockLedgerMainQuery() As String
        Dim strMainQry, strBaseQry, strSelect, strJoinON, strGroupBy As String

        ' ==============  Build Base Query ===============================================================
        ' ---- Verify Columns as Included -------------------------------
        strSelect = "" : strGroupBy = ""
        If Val(arrParamString(61)) = 1 Then             ' Company
            strSelect &= "stk.CompanyID, " : strGroupBy &= "stk.CompanyID, "
        Else : strSelect &= "Convert(char(10), '') As CompanyID, "
        End If
        If Val(arrParamString(62)) = 1 Then             ' Store
            strSelect &= "stk.StoreID, " : strGroupBy &= "stk.StoreID, "
        Else : strSelect &= "Convert(char(10), '') As StoreID, "
        End If
        If Val(arrParamString(63)) = 1 Then             ' Color
            strSelect &= "ISNULL(stk.ColorID,'') As ColorID, " : strGroupBy &= "ISNULL(stk.ColorID,''), "
        Else : strSelect &= "Convert(char(10), '') As ColorID, "
        End If
        If Val(arrParamString(64)) = 1 Then             ' Size
            strSelect &= "ISNULL(stk.SizeID,'') As SizeID, " : strGroupBy &= "ISNULL(stk.SizeID,''), "
        Else : strSelect &= "Convert(char(10), '') As SizeID, "
        End If
        If Val(arrParamString(65)) = 1 Then             ' Expiry
            strSelect &= "stk.ExpiryDt, ISNULL(DatePart(d,stk.ExpiryDt) + (DatePart(m,stk.ExpiryDt)*100) + (DatePart(yy,stk.ExpiryDt)*1000),0) As intExpiryDt, "
            strGroupBy &= "stk.ExpiryDt, "
        Else : strSelect &= "Convert(datetime, null) As ExpiryDt, 0 As intExpiryDt, "
        End If

     
        ' ---------------------------------------------------------------

        ' ---- Build Base Query -----------------------------------------
        strBaseQry = " Select " & strSelect & " stk.ItemID, " & _
            " YearOpenQty = Sum(Case When Convert(int, stk.TrxType) = 81 And stk.FinYearID = '" & colFinYr.Item("FiscalYearID") & "' Then stk.StockQty Else 0 End), " & _
            " PeriodOpenQty = Sum(Case When Convert(int, stk.TrxType) <> 81 " & _
            "           And stk.StockDt >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(colFinYr.Item("FiscalYearOpeningDate"), MISReportFx.DateFormat) & " " & _
            "           And stk.StockDt < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " Then stk.StockQty Else 0 End), " & _
            " PeriodRQty = Sum(Case When Convert(int, stk.TrxType) <> 81 And stk.StockQty > 0 " & _
            "           And stk.StockDt >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
            "           And stk.StockDt <= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " Then stk.StockQty Else 0 End), " & _
            " PeriodIQty = Sum(Case When Convert(int, stk.TrxType) <> 81 And stk.StockQty < 0 " & _
            "           And stk.StockDt >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
            "           And stk.StockDt <= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " Then 0-stk.StockQty Else 0 End), " & _
            " stk.numVal1 " & _
            " From StockDetail stk " & _
            " Where " & IIf(MISReportFx.RepID = "STK079", "stk.numVal1 = 0", "stk.numVal1 = 1") & " And stk.StockDt >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(colFinYr.Item("FiscalYearOpeningDate"), MISReportFx.DateFormat) & " " & _
            "           And stk.StockDt <= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "

        ' Expired by Date
        If Trim(arrParamString(1)) <> "" Then
            strBaseQry &= " And ISNULL(stk.ExpiryDt,getdate()) <= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(1), MISReportFx.DateFormat) & " "
        End If

        '  Status
        If Val(arrParamString(26)) = 50 Then     ' 50 - Goods received but pending to inspect
            strBaseQry &= " And Convert(int,stk.TrxType) in (11,13,31) /*And ((Select Count(pRowID) From  MaterialInspection where ChallanDtlID = stk.StockDetailID And Convert(int,stk.TrxType) in (11,13,31)) < 1) */"
        ElseIf Val(arrParamString(26)) = 51 Then ' 51 - Goods inspected but pending to accept
            strBaseQry &= " And stk.StockDetailID in (Select ChallanDtlID From  MaterialInspection where ChallanDtlID = stk.StockDetailID And Status < 40) "
        End If

        ' -- Selection Criteria
        ' Item
        If Trim(arrParamString(60)) <> "" Then strBaseQry &= " And stk.ItemID = '" & Trim(arrParamString(60)) & "' "

        ' Company, Store
        strBaseQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("stk.CompanyID ", Trim(arrParamString(81)))
        strBaseQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("stk.StoreID ", Trim(arrParamString(82)))

        If (MISReportFx.RepID = "STK079") Then
            ' Material Type
            strBaseQry &= MISReportFx.FrontObject.GetMultiSelectionHelp(" itm.ItemTypeID ", Trim(arrParamString(83)), "stk.ItemID in (Select itm.pRowID From MaterialMst itm" & _
                " Where itm.pRowID = stk.ItemID ##WHERE## )")

            ' Category
            strBaseQry &= MISReportFx.FrontObject.GetMultiSelectionHelp(" itm.CategoryID ", Trim(arrParamString(84)), "stk.ItemID in (Select itm.pRowID From MaterialMst itm" & _
                " Where itm.pRowID = stk.ItemID ##WHERE## )")

        Else
            ' Product Category
            strBaseQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.chrVal1 ", Trim(arrParamString(83)), "stk.ItemID in (Select itm.pRowID From ItemMst itm " & _
                " Inner Join GenMst gdProd on gdProd.pGenRowID = itm.ProdID " & _
                " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
                " Where itm.pRowID = stk.ItemID ##WHERE## )")

            ' Product Sub Category
            strBaseQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdProd.chrVal3 ", Trim(arrParamString(83)), "stk.ItemID in (Select itm.pRowID From ItemMst itm " & _
                " Inner Join GenMst gdProd on gdProd.pGenRowID = itm.ProdID " & _
                " Where itm.pRowID = stk.ItemID ##WHERE## )")

            ' Product
            strBaseQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ProdID ", Trim(arrParamString(85)), "stk.ItemID in (Select itm.pRowID From ItemMst itm " & _
                " Where itm.pRowID = stk.ItemID ##WHERE## )")
        End If

        ' Group by
        strBaseQry &= " Group by " & strGroupBy & " stk.ItemID, stk.numVal1 "
        ' ---------------------------------------------------------------
        ' ================================================================================================

        ' =============== Build Main Query ===============================================================
        ' ---- Verify Columns as Included -------------------------------
        strSelect = "" : strJoinON = "" : strGroupBy = ""
        If Val(arrParamString(61)) = 1 Then             ' Company
            strSelect &= "tbl.CompanyID, ISNULL(gdCompany.DisplayName,'') As CompanyName, "
            strGroupBy &= "tbl.CompanyID, ISNULL(gdCompany.DisplayName,''), "
            strJoinON &= "Inner Join AssoHeader gdCompany on gdCompany.pRowID = tbl.CompanyID "
        Else : strSelect &= "Convert(char(10), '') As CompanyID, Convert(varchar(100), '') As CompanyName, "
        End If
        If Val(arrParamString(62)) = 1 Then             ' Store
            strSelect &= "tbl.StoreID, ISNULL(gdStore.MainDescr,'') As StoreName, "
            strGroupBy &= "tbl.StoreID, ISNULL(gdStore.MainDescr,''), "
            strJoinON &= "Inner Join GenMst gdStore on gdStore.pGenRowID = tbl.StoreID "
        Else : strSelect &= "Convert(char(10), '') As StoreID, Convert(varchar(100), '') As StoreName, "
        End If
        If Val(arrParamString(63)) = 1 Then             ' Color
            strSelect &= "ISNULL(tbl.ColorID,'') As ColorID, ISNULL(gdColor.MainDescr,'') As ColorDescr, "
            strGroupBy &= "ISNULL(tbl.ColorID,''), ISNULL(gdColor.MainDescr,''), "
            strJoinON &= "Left Join GenMst gdColor On gdColor.GenID = '010' And gdColor.pGenRowID = tbl.ColorID "
        Else : strSelect &= "Convert(char(10), '') As ColorID, Convert(varchar(100), '') As ColorDescr, "
        End If
        If Val(arrParamString(64)) = 1 Then             ' Size
            strSelect &= "ISNULL(tbl.SizeID,'') As SizeID, ISNULL(gdSize.SizeGroupDescr,'') As SizeDescr, "
            strGroupBy &= "ISNULL(tbl.SizeID,''), ISNULL(gdSize.SizeGroupDescr,''), "
            strJoinON &= "Left Join GenSizeGroupMst gdSize on gdSize.pRowID = tbl.SizeID "
        Else : strSelect &= "Convert(char(10), '') As SizeID, Convert(varchar(100), '') As SizeDescr, "
        End If
        If Val(arrParamString(65)) = 1 Then             ' Expiry
            strSelect &= "tbl.ExpiryDt, tbl.intExpiryDt, " : strGroupBy &= "tbl.ExpiryDt, "
        Else : strSelect &= "Convert(datetime, null) As ExpiryDt, 0 As intExpiryDt, "
        End If
        ' ---------------------------------------------------------------

        ' ---- Build Main Query -----------------------------------------
        strMainQry = "Select " & strSelect & " tbl.ItemID, itm.ItemNo, itm.itemDescr, " & _
            " tbl.YearOpenQty, tbl.PeriodOpenQty, tbl.PeriodRQty, tbl.PeriodIQty, " & _
            " tbl.YearOpenQty+tbl.PeriodOpenQty+tbl.PeriodRQty-tbl.PeriodIQty As ClStock, Convert(money,0) As MinStockLevel " & _
            " " & IIf(MISReportFx.RepID = "STK079", ",itm.ItemTypeID, itm.CategoryID", "") & _
            " From (" & strBaseQry & ") tbl " & _
            " Inner Join " & IIf(MISReportFx.RepID = "STK079", "vwMaterialMst", "ItemMst") & " itm On itm.pRowID = tbl.ItemID " & _
            " " & strJoinON & " " & _
            " Where ( (tbl.YearOpenQty + tbl.PeriodOpenQty <> 0) Or (tbl.PeriodRQty + tbl.PeriodIQty <> 0) ) "

        '  Status
        If Val(arrParamString(26)) = 21 Then     ' 21 - -ve Stock as on date
            strMainQry &= " And tbl.YearOpenQty + tbl.PeriodOpenQty + tbl.PeriodRQty < tbl.PeriodIQty "
        End If
        strMainQry &= "Order by CompanyID, StoreID," & IIf(MISReportFx.RepID = "STK079", "", " ItemNo,") & " ColorDescr, ExpiryDt, SizeID "
        ' ---------------------------------------------------------------
        ' ================================================================================================

        Return strMainQry
    End Function
    Private Function StockLedgerTrxQuery(ByVal drItem As DataRow) As DataTable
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
        'Toram New Filter for Party Stock Ledger -RM by Niraj - 05-jan-2016
        strWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("cHdr.VendorID ", Trim(arrParamString(85)))

        ' ---------------------------------------------------------------
        'Status Change (20 TO 70 And 65 TO 70) Because Approval Option in Stock
        ' ---- Build Base Query -----------------------------------------
        strBaseQry = " Select cHdr.pRowID as ChallanHdrID, cHdr.ChallanNo, cHdr.TrxDt, Convert( int, cHdr.TrxType) As TrxTypeID, " & _
            " cHdr.TrxType, cDtl.recType, Isnull(cDtl.Rate,0) As Rate_Old, cHdr.recAddDt, "

        strBaseQry &= " (Case When cHdr.numVal1 = 0 " & _
        "               Then (Case When ISNULL((Select Top 1 rl.Rate From RateList rl Where MaterialID = cDtl.ItemID And rl.EffectiveDate <= cHdr.TrxDt Order by rl.EffectiveDate desc),0) > 0 " & _
        "                           Then ISNULL((Select Top 1 rl.Rate From RateList rl Where MaterialID = cDtl.ItemID And rl.EffectiveDate <= cHdr.TrxDt Order by rl.EffectiveDate desc),0) " & _
        "                           Else "
        ' -- Pick Rate from different sources --
        strBaseQry &= "                 ISNULL(Case  " & _
            "                                       When Convert(int,cHdr.TrxType) = 11 " & _
            "                                           Then (Case When ISNULL(cDtl.Rate,0) > 0 Then ISNULL(cDtl.Rate,0) Else ISNULL((Select Top 1 Isnull(vDtl.ItemPrice,0) From VPOItemDtl VDtl " & _
            "                                               Inner Join ChallanPODtl CPDtl On CPDtl.VPOItemDtlID = VDtl.pRowID " & _
            "                                               Where CPDtl.ChallanDtlID = cDtl.pRowID),0) End)" & _
            "                                       When Convert(int,cHdr.TrxType) in (53,54) " & _
            "                                           Then ISNULL((Select cDtl_I.Rate From ChallanDtl cDtl_I " & _
            "                                               Inner Join ChallanHdr hdr_I On hdr_I.pRowID = cDtl_I.ChallanHdrID" & _
            "                                               Where hdr_I.pRowID = cHdr.ChallanRefID And cDtl_I.ItemID = cDtl.ItemID And cDtl_I.ColorID = cDtl.ColorID And cDtl_I.SizeID = cDtl.SizeID),0) " & _
            "                                       When Convert(int,cHdr.TrxType) = 13 " & _
            "                                           Then ISNULL((Select Top 1 Rate From StockRate_PRO Where ChallanDtlID = cDtl.pRowID),0) " & _
            "                                       Else ISNULL(cDtl.Rate,0) " & _
            "                                   End,0) " & _
            "                           End) " & _
            "   Else Isnull(cDtl.Rate,0) End) As Rate, "

        strBaseQry &= " " & _
            " /*Isnull(vDtl.ItemPrice,0) As ItemPrice,*/ ISNULL((Select Top 1 Isnull(vDtl.ItemPrice,0) From VPOItemDtl VDtl " & _
            "                                               Inner Join ChallanPODtl CPDtl On CPDtl.VPOItemDtlID = VDtl.pRowID " & _
            "                                               Where CPDtl.ChallanDtlID = cDtl.pRowID),0) As ItemPrice, " & _
            " ISNULL(cDtl.StockDt,cHdr.StockDt) As StockDt, " & _
            " ISNULL(DatePart(d,ISNULL(cDtl.StockDt,cHdr.StockDt)) + (DatePart(m,ISNULL(cDtl.StockDt,cHdr.StockDt))*100) + (DatePart(yy,ISNULL(cDtl.StockDt,cHdr.StockDt))*1000),0) As intStockDt, " & _
            " Particulars = Case cHdr.numVal1 When 0 Then Replace( ISNULL(opt.OptionName,''),'Vendor','Supplier') Else ISNULL(opt.OptionName,'')end, " & _
            " Party = ( Case When Convert(int, cHdr.TrxType) in (11,12,36,23,13,53,33,24,14,54,34,46) Then ' '+ISNULL(gdVendor.DisplayName,'') " & _
            " 		When Convert(int, cHdr.TrxType) in (26,31,81) Then ' '+ISNULL(gdStore2.MainDescr,'') " & _
            " 		Else '' End) " & _
            " " & IIf(blnStore Or blnCompany, "+' at '", "") & " " & _
            " " & IIf(blnStore, "+ISNULL(gdStore.MainDescr,'')", "") & " " & _
            " " & IIf(blnStore Or blnCompany, "+' & '", "") & " " & _
            " " & IIf(blnCompany, "+ISNULL(gdCompany.DisplayName,'')", "") & ", " & _
            " cDtl.pRowID As ChallanDtlID, " & _
            " ISNULL(Case When Convert( int, cHdr.TrxType) in (11, 13, 14, 53, 54) Then cDtl.AcceptedQty " & _
            "           When Convert( int, cHdr.TrxType) in (12, 31) Then cDtl.PhysicalQty " & _
            "           When Convert( int, cHdr.TrxType) = 81 Then cDtl.Qty " & _
            "           When Convert( int, cHdr.TrxType) = 86 And cDtl.recType = 'I' Then cDtl.Qty " & _
            "           Else 0 End,0) As RQty, " & _
            " ISNULL(Case When Convert( int, cHdr.TrxType) in (23, 24, 26) Then cDtl.Qty " & _
            "           When Convert( int, cHdr.TrxType) in (36, 46) Then cDtl.PhysicalQty " & _
            "           When Convert( int, cHdr.TrxType) = 86 And cDtl.recType = 'O' Then cDtl.Qty " & _
            "           Else 0 End,0) As IQty " & _
            " From ChallanDtl cDtl " & _
            " Inner Join ChallanHdr cHdr on cHdr.pRowID = cDtl.ChallanHdrID " & _
            " " & IIf(blnStore, "Inner Join GenMst gdStore on gdStore.pGenRowID = cHdr.StoreID", "") & " " & _
            " " & IIf(blnCompany, "Inner Join AssoHeader gdCompany on gdCompany.pRowID = cHdr.CompanyID", "") & " " & _
            " Inner Join OptionTable opt on opt.OptionID Like '900071%' And Substring(opt.OptionID,8,2) = cHdr.TrxType " & _
            " Left Join Assoheader gdVendor on gdVendor.pRowID = cHdr.VendorID " & _
            " Left Join GenMst gdStore2 on gdStore2.pGenRowID = cHdr.ToStoreID " & _
            " /*Left Join ChallanPODtl CPDtl On CPDtl.ChallanDtlID = cDtl.pRowID " & _
            " Left Join VPOItemDtl VDtl On VDtl.pRowID = CPDtl.VPOItemDtlID*/  " & _
            " Where ( (Convert( int, cHdr.TrxType) in (11, 12, 26, 31, 46, 81, 13, 23, 33, 53, 14, 24, 34, 54, 36) And Convert( int, cHdr.Status) = 70) " & _
            "           Or (Convert( int, cHdr.TrxType) in (86) And Convert( int, cHdr.Status) = 70) ) " & _
            "   And cDtl.ItemID = '" & drItem.Item("ItemID") & "' " & strWhere & " "
        If blnShowValue Then
            strBaseQry &= "   And ISNULL(cDtl.StockDt,cHdr.StockDt) >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(colFinYr.Item("FiscalYearOpeningDate"), MISReportFx.DateFormat) & " " & _
                "           And ISNULL(cDtl.StockDt,cHdr.StockDt) <= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
        Else
            strBaseQry &= "   And Convert( int, cHdr.TrxType) <> 81 And " & _
                " ISNULL(cDtl.StockDt,cHdr.StockDt) >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                "           And ISNULL(cDtl.StockDt,cHdr.StockDt) <= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
        End If

        '  Status
        If Val(arrParamString(26)) = 50 Then     ' 50 - Goods received but pending to inspect
            strBaseQry &= " And Convert(int,cHdr.TrxType) in (11,13,31) And ((Select Count(pRowID) From  MaterialInspection where ChallanDtlID = cDtl.pRowID) < 1) "
        ElseIf Val(arrParamString(26)) = 51 Then ' 51 - Goods inspected but pending to accept
            strBaseQry &= " And cDtl.pRowID in (Select ChallanDtlID From  MaterialInspection where ChallanDtlID = cDtl.pRowID And Status < 40) "
        End If

        ' ---------------------------------------------------------------
        ' ================================================================================================

        ' =============== Build Main Query ===============================================================
        ' ---- Build Trx Query ------------------------------------------
        strTrxQry = "Select tbl.ChallanHdrID, tbl.ChallanNo, tbl.TrxDt, tbl.TrxTypeID, tbl.recAddDt, tbl.StockDt, tbl.intStockDt, " & _
            " tbl.recType, tbl.TrxType, tbl.Party, tbl.Particulars, Isnull((Case When tbl.Rate = 0 Then tbl.ItemPrice Else tbl.Rate End),0) Rate,  " & _
            " Min(tbl.ChallanDtlID) As ChallanDtlID, Isnull(SUM(tbl.RQty),0) As RQty, Isnull((Case When tbl.Rate = 0 Then SUM(Convert(money,tbl.RQty*tbl.ItemPrice)) Else SUM(Convert(money,tbl.RQty*tbl.Rate)) End),0) RVal, " & _
            " Isnull(SUM(tbl.RQty),0) As ToAdjustQty,Isnull(SUM(tbl.RQty),0) As ToAdjustQty2, " & _
            " Isnull(SUM(tbl.IQty),0) As IQty, Convert(money,0) As IVal_Old, " & _
            " Isnull((Case When tbl.Rate = 0 Then SUM(Convert(money,tbl.IQty*tbl.ItemPrice)) Else SUM(Convert(money,tbl.IQty*tbl.Rate)) End),0) As IVal, "
        If blnActivityShow Then
            strTrxQry &= "Isnull((Case When Convert(int, tbl.TrxTypeID) in (23) Then " & _
                "(Select STUFF((Select ','+ISNULL(gmProc.MainDescr,'') from VPOItemDtl VDTL Inner Join VPORawMaterial VRW on VRW.VPOItemDtlID=VDTL.pRowID " & _
                "Inner Join VPOItemProcess VPR on VPR.VPORawMatID=VRW.pRowID Inner Join GenMst gmProc On gmProc.pGenRowID = VPR.ProcessID And GenID = '045' And numVal3 = 8 " & _
                "Inner Join ChallanPODtl CPDTL on Isnull(CPDTL.VPOInputItemDtlID,'')=VRW.pRowID Inner Join ChallanDtl CDTL on CDTL.pRowID=CPDTL.ChallanDtlID " & _
                "Where CDTL.pRowID=Min(tbl.ChallanDtlID)   FOR XML PATH(''), TYPE ).value('.', 'NVARCHAR(MAX)') ,1,1,'')  ) " & _
                "When Convert(int, tbl.TrxTypeID) in (13) Then " & _
                "( Select STUFF((Select ','+ISNULL(gmProc.MainDescr,'') from VPOItemDtl VDTL Inner Join VPOItemProcess VPR on VPR.VPOItemDtlID=VDTL.pRowID " & _
                "Inner Join GenMst gmProc On gmProc.pGenRowID = VPR.ProcessID And GenID = '045' And numVal3 = 8 Inner Join ChallanPODtl CPDTL on Isnull(CPDTL.VPOItemDtlID,'')=VDTL.pRowID " & _
                "Inner Join ChallanDtl CDTL on CDTL.pRowID=CPDTL.ChallanDtlID Where CDTL.pRowID=Min(tbl.ChallanDtlID)   FOR XML PATH(''), TYPE ).value('.', 'NVARCHAR(MAX)') ,1,1,'')  ) " & _
                "When Convert(int, tbl.TrxTypeID) in (24) Then " & _
                "(Select STUFF((Select ','+ISNULL(gmProc.MainDescr,'') from VPOInputMaterialDtl VINP Inner Join VPOMRPRef VREF on VREF.pRowID=VINP.VPOMRPRefID " & _
                "Inner Join VPOHDR VHDR on VHDR.pRowID=VREF.VPOHDRID Inner Join GenMst gmProc On gmProc.pGenRowID = IsNull(VHDR.PActivity,'') And GenID = '045' And numVal3 = 3 " & _
                "Inner Join ChallanPODtl CPDTL on Isnull(CPDTL.VPOInputItemDtlID,'')=VINP.pRowID Inner Join ChallanDtl CDTL on CDTL.pRowID=CPDTL.ChallanDtlID " & _
                "Where CDTL.pRowID=Min(tbl.ChallanDtlID)   FOR XML PATH(''), TYPE ).value('.', 'NVARCHAR(MAX)') ,1,1,'') ) " & _
                "When Convert(int, tbl.TrxTypeID) in (14) Then " & _
                "(Select STUFF((Select ','+ISNULL(gmProc.MainDescr,'') from VPOOutputMaterialDtl VINP Inner Join VPOMRPRef VREF on VREF.pRowID=VINP.VPOMRPRefID " & _
                "Inner Join VPOHDR VHDR on VHDR.pRowID=VREF.VPOHDRID Inner Join GenMst gmProc On gmProc.pGenRowID = IsNull(VHDR.PActivity,'') And GenID = '045' And numVal3 = 3 " & _
                "Inner Join ChallanPODtl CPDTL on Isnull(CPDTL.VPOInputItemDtlID,'')=VINP.pRowID Inner Join ChallanDtl CDTL on CDTL.pRowID=CPDTL.ChallanDtlID " & _
                "Where CDTL.pRowID=Min(tbl.ChallanDtlID)   FOR XML PATH(''), TYPE ).value('.', 'NVARCHAR(MAX)') ,1,1,'') ) " & _
                " Else '' End),'') As Activity "
        Else
            strTrxQry &= " '' As Activity "
        End If


        strTrxQry &= " From (" & strBaseQry & ") tbl " & _
            " Where 1=1 "
        strTrxQry &= "Group by tbl.ChallanHdrID, tbl.ChallanNo, tbl.TrxDt, tbl.TrxTypeID, tbl.StockDt, tbl.intStockDt, " & _
            "   tbl.recType, tbl.TrxType, tbl.Party, tbl.Particulars, tbl.Rate, tbl.ItemPrice, tbl.recAddDt " & _
            " Order by StockDt, recType, ChallanHdrID, ChallanDtlID "
        ' ---------------------------------------------------------------
        ds = MISReportFx.CommonFxn.GetData(strTrxQry)
        ' ================================================================================================

        If Not blnShowValue Then Return ds.Tables(0)

        ' =============== Calculate Stock Value ==========================================================
        Dim iReceive, iIssue As Integer
        Dim dblAdjust, dblIQty, dblIVal As Double
        Dim drR(), drI() As DataRow
        drI = ds.Tables(0).Select("recType = 'O' And IQty > 0 ", "intStockDt, recType")
        For iIssue = 0 To drI.Length - 1
            drR = ds.Tables(0).Select("recType = 'I' And ToAdjustQty > 0 ", "intStockDt, recType")
            dblIVal = 0 : dblIQty = drI(iIssue).Item("IQty")
            For iReceive = 0 To drR.Length - 1
                If System.Math.Round(dblIQty, 0) <= 0 Then Exit For
                dblAdjust = System.Math.Min(dblIQty, drR(iReceive).Item("ToAdjustQty"))
                drR(iReceive).Item("ToAdjustQty") -= dblAdjust
                dblIQty -= dblAdjust
                dblIVal += dblAdjust * drR(iReceive).Item("Rate")
            Next
            drI(iIssue).Item("IVal") = dblIVal
        Next
        ' ================================================================================================
        Return ds.Tables(0)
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
          " Where " & IIf(MISReportFx.RepID = "STK079", "MaterialID = '", "StyleID = '") & Trim(strItemID) & "' " & strMSWhere & " "
        '' ---------------------------------------------------------------

        Try
            dsMS = MISReportFx.CommonFxn.GetData(strMSQry)
            GetMinStockLevel = dsMS.Tables(0).Rows(0).Item(0)
        Catch ex As Exception
            Return 0
        End Try
    End Function
#End Region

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
#End Region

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
    Private Sub MinStockLevelReport()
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
            strAnchorKey = "2~" & colFinYr.Item("FiscalYearOpeningDate") & "|3~" & IIf(arrParamString(2) <> "", arrParamString(2), colFinYr.Item("FiscalYearClosingDate")) & "|60~" & Trim(dtItem.Rows(i).Item("ItemID"))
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

    Private Sub DelayDelvReport()
       
        Dim i, intColLoop, k, intColCount As Integer
        Dim strLastCompanyID, strLastItemID, strItemKey, strItemKey2, strRowTabString As String
        Dim dblQty, dblTQty As Double
        Dim drStore() As DataRow

        'intStoreCount = StockLocationWiseIsStore()
        drStore = dtTrx.Select("ToPrint>0")
        intColCount = 5

        ' ============== Print Column Heading ============================================================
        If InStr("--6--8--", Val(MISReportFx.OpenMode)) < 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
        DelayReportHeading(intColCount, drStore)
        ' ================================================================================================

        ' ============== Print Report ====================================================================
        i = 0 : strLastCompanyID = "" : strLastItemID = ""
        While i < dtItem.Rows.Count              ' Main Loop
            ' -- Print Company ----------------------------------------------
            If Trim(dtItem.Rows(i).Item("CompanyName")) <> "" And Trim(arrParamString(81)) = "" And strLastCompanyID <> dtItem.Rows(i).Item("CompanyID") Then
                If InStr("--3--4--", Val(MISReportFx.OpenMode)) > 0 Then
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
                " And CompanyID = '" & Trim(dtItem.Rows(i).Item("CompanyID")) & "' "

            ' -- Build Anchor -----------------------------------------------
            strAnchorKey = "2~" & colFinYr.Item("FiscalYearOpeningDate") & "|3~" & IIf(Trim(arrParamString(2)) <> "", arrParamString(2), colFinYr.Item("FiscalYearClosingDate")) & "|60~" & Trim(dtItem.Rows(i).Item("ItemID"))
            If Trim(dtItem.Rows(i).Item("CompanyID")) <> "" Then strAnchorKey &= "|81~" & Trim(dtItem.Rows(i).Item("CompanyID")) & "~" & Trim(dtItem.Rows(i).Item("CompanyName"))
            strAnchor = GetAnchorStringSTK078(strAnchorKey, False)
            ' ---------------------------------------------------------------

            ' -- Print Summary ----------------------------------------------
            If InStr("--3--4--", Val(MISReportFx.OpenMode)) < 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            strRowTabString = DelayRptPrintItemKey(dtItem.Rows(i), strAnchor, strLastItemID = Trim(dtItem.Rows(i).Item("ItemID")))
            dblTQty = 0
           
            If InStr("--3--4--", Val(MISReportFx.OpenMode)) > 0 Then
                MISReportFx.PutValue(MISReportFx.OpenMode, strRowTabString)
            Else
                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            End If
            ' ---------------------------------------------------------------

            ' -- Skip Records -----------------------------------------------
            strLastCompanyID = dtItem.Rows(i).Item("CompanyID")
            strLastItemID = dtItem.Rows(i).Item("ItemID")
            strItemKey = Trim(dtItem.Rows(i).Item("ItemID")) & "|" & Trim(dtItem.Rows(i).Item("CompanyID")) _
                 & "|" & Trim(dtItem.Rows(i).Item("DelvDt"))
            Do While i < dtItem.Rows.Count
                strItemKey2 = Trim(dtItem.Rows(i).Item("ItemID")) & "|" & Trim(dtItem.Rows(i).Item("CompanyID")) _
                    & "|" & Trim(dtItem.Rows(i).Item("DelvDt"))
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
    Private Function DelayRptPrintItemKey(ByVal drItem As DataRow, ByVal strAnchorString As String, ByVal blnItemRepeat As Boolean, Optional ByVal blnItemKeyRepeat As Boolean = False) As String
        Dim intWidth, intColSpan As Integer
        Dim strRowString As String

        intWidth = 20 : intColSpan = 1
        If Val(arrParamString(63)) <> 1 Then intWidth += 6 : intColSpan += 1 ' Color
        If Val(arrParamString(64)) <> 1 Then intWidth += 4 : intColSpan += 1 ' Size
        If Val(arrParamString(65)) <> 1 Then intWidth += 6 : intColSpan += 1 ' Expiry Date

        strRowString = ""
        ' -- Item No. ---------------------------------------------------
        If MISReportFx.CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
            strValue1 &= IIf(blnItemRepeat Or blnItemKeyRepeat, "", Trim(drItem.Item("ItemNo")))
        Else
            strValue1 &= IIf(blnItemRepeat Or blnItemKeyRepeat, "", MISReportFx.FrontObject.removeZeros(drItem.Item("ItemNo"), 2))
        End If
        If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then        ' Item No.
            If MISReportFx.CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                strRowString &= IIf(blnItemRepeat Or blnItemKeyRepeat, "", Trim(drItem.Item("ItemNo")))
            Else
                strRowString &= IIf(blnItemRepeat Or blnItemKeyRepeat, "", MISReportFx.FrontObject.removeZeros(drItem.Item("ItemNo"), 2))
            End If
        Else
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=Left valign=top class='BorderLeftSilver " & IIf(blnItemRepeat Or blnItemKeyRepeat, "", "BorderTop ") & "BorderRight questions'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, Trim(strAnchorString) & IIf(blnItemRepeat Or blnItemKeyRepeat, "&nbsp;", MISReportFx.FrontObject.removeZeros(drItem.Item("ItemNo"), 2)) & "</a></td>")
        End If
        ' ---------------------------------------------------------------

        ' -- Item Description -------------------------------------------
        If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
            strRowString &= vbTab & IIf(blnItemRepeat Or blnItemKeyRepeat Or Trim(drItem.Item("ItemDescr")) = "", "", Replace(Replace(Trim(drItem.Item("ItemDescr")), Chr(10), ""), Chr(13), " "))
        Else
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='" & Format(intWidth, "0") & "%' colspan='" & Format(intColSpan - 1, "0") & "' align=Left valign=top class='" & IIf(blnItemRepeat Or blnItemKeyRepeat, "", "BorderTop ") & "BorderRight questions'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, Trim(strAnchorString) & IIf(blnItemRepeat Or blnItemKeyRepeat Or Trim(drItem.Item("ItemDescr")) = "", "&nbsp;", Replace(Replace(Trim(drItem.Item("ItemDescr")), Chr(10), ""), Chr(13), "<br />")) & "</a></td>")
        End If
        ' ---------------------------------------------------------------


        ' ---------------------------------------------------------------

        ' -- Delv Date ------------------------------------------------
        If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
            strRowString &= vbTab & IIf(blnItemKeyRepeat Or IsDBNull(drItem.Item("DelvDt")), "", MISReportFx.CommonFxn.DateCheck.DateToString(drItem.Item("DelvDt"), MISReportFx.DateFormat, True, False))
        Else
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=Left valign=top class='" & IIf(blnItemKeyRepeat, "", "BorderTop ") & "BorderRight questions'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, Trim(strAnchorString) & IIf(blnItemKeyRepeat Or IsDBNull(drItem.Item("DelvDt")), "&nbsp;", MISReportFx.CommonFxn.DateCheck.DateToString(drItem.Item("DelvDt"), MISReportFx.DateFormat, True, False)) & "</a></td>")
        End If
        ' ---------------------------------------------------------------

        Return strRowString
    End Function


    Private Function StockLocationWisePrintItemKey(ByVal drItem As DataRow, ByVal strAnchorString As String, ByVal blnItemRepeat As Boolean, Optional ByVal blnItemKeyRepeat As Boolean = False) As String
        Dim intWidth, intColSpan As Integer
        Dim strRowString As String

        intWidth = 20 : intColSpan = 1
        If Val(arrParamString(63)) <> 1 Then intWidth += 6 : intColSpan += 1 ' Color
        If Val(arrParamString(64)) <> 1 Then intWidth += 4 : intColSpan += 1 ' Size
        If Val(arrParamString(65)) <> 1 Then intWidth += 6 : intColSpan += 1 ' Expiry Date

        strRowString = ""
        ' -- Item No. ---------------------------------------------------
        If MISReportFx.CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
            strValue1 &= IIf(blnItemRepeat Or blnItemKeyRepeat, "", Trim(drItem.Item("ItemNo")))
        Else
            strValue1 &= IIf(blnItemRepeat Or blnItemKeyRepeat, "", MISReportFx.FrontObject.removeZeros(drItem.Item("ItemNo"), 2))
        End If
        If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then        ' Item No.
            If MISReportFx.CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                strRowString &= IIf(blnItemRepeat Or blnItemKeyRepeat, "", Trim(drItem.Item("ItemNo")))
            Else
                strRowString &= IIf(blnItemRepeat Or blnItemKeyRepeat, "", MISReportFx.FrontObject.removeZeros(drItem.Item("ItemNo"), 2))
            End If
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
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='" & intWidth & "%' colspan='" & intColSpan & "' align=center valign=middle class='silver BorderLeftSilver BorderTopSilver BorderRightWhite questions Bold'>" & IIf(MISReportFx.RepID = "STK083", "Material", "Item") & "</td>")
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
    Private Sub DelayReportHeading(ByVal intColCount As Integer, ByVal drCol() As DataRow)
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
            If InStr("--3--4--", Val(MISReportFx.OpenMode)) > 0 Then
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
        If InStr("--3--4--", Val(MISReportFx.OpenMode)) > 0 Then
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
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='70%' colspan='4' align=center valign=middle class='silver BorderLeftSilver BorderTopSilver BorderRightWhite questions Bold'>" & IIf(MISReportFx.RepID = "STK089", "Material", "Item") & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='30%' align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Delivery Date</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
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
            " Inner Join " & IIf(MISReportFx.RepID = "STK083", "vwMaterialMst", "ItemMst") & " itm on itm.pRowID = stk.ItemID " & strJoinON & " " & _
            " Where  " & IIf(MISReportFx.RepID = "STK083", "stk.numVal1 = 0", "stk.numVal1 = 1") & " And stk.FinYearID = '" & colFinYr.Item("FiscalYearID") & "' " & _
            "           And stk.StockDt >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(colFinYr.Item("FiscalYearOpeningDate"), MISReportFx.DateFormat) & " " & _
            "           And stk.StockDt <= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " "

        ' -- Selection Criteria
        ' Item
        If Trim(arrParamString(60)) <> "" Then strMainQry &= " And stk.ItemID = '" & Trim(arrParamString(60)) & "' "

        ' Company, Store
        strMainQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("stk.CompanyID ", Trim(arrParamString(81)))
        strMainQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("stk.StoreID ", Trim(arrParamString(82)))

        If (MISReportFx.RepID = "STK083") Then
            ' Material Type
            strMainQry &= MISReportFx.FrontObject.GetMultiSelectionHelp(" itm.ItemTypeID ", Trim(arrParamString(83)), "stk.ItemID in (Select itm.pRowID From MaterialMst itm" & _
                " Where itm.pRowID = stk.ItemID ##WHERE## )")

            ' Category
            strMainQry &= MISReportFx.FrontObject.GetMultiSelectionHelp(" itm.CategoryID ", Trim(arrParamString(84)), "stk.ItemID in (Select itm.pRowID From MaterialMst itm" & _
                " Where itm.pRowID = stk.ItemID ##WHERE## )")
        Else
            ' Product Category
            strMainQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.chrVal1 ", Trim(arrParamString(83)), "stk.ItemID in (Select itm.pRowID From ItemMst itm " & _
                " Inner Join GenMst gdProd on gdProd.pGenRowID = itm.ProdID " & _
                " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
                " Where itm.pRowID = stk.ItemID ##WHERE## )")

            ' Product Sub Category
            strMainQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdProd.chrVal3", Trim(arrParamString(84)), "stk.ItemID in (Select itm.pRowID From ItemMst itm " & _
                " Inner Join GenMst gdProd on gdProd.pGenRowID = itm.ProdID " & _
                " Where itm.pRowID = stk.ItemID ##WHERE## )")

            ' Product
            strMainQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ProdID", Trim(arrParamString(85)), "stk.ItemID in (Select itm.pRowID From ItemMst itm " & _
                " Where itm.pRowID = stk.ItemID ##WHERE## )")
        End If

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
#Region "Build Query for Min LevelStock"
    Private Function MinLevelStockQueryFG() As String
        Dim strMainQry, strSelect, strJoinON, strGroupBy As String

        ' ==============  Build Main Query ===============================================================
        ' ---- Verify Columns as Included -------------------------------
        strSelect = "" : strJoinON = "" : strGroupBy = ""

        ' ---------------------------------------------------------------

        ' ---- Build Main Query -----------------------------------------
        strMainQry = "  Select distinct  t.* from ( Select Convert(varchar(10), stk.CompanyID) As CompanyID, ISNULL(gdCompany.DisplayName,'') As CompanyName, " & _
              " Convert(varchar(10), ISNULL(stk.ColorID,'')) As ColorID, ISNULL(gdColor.MainDescr,'') As ColorDescr, Convert(varchar(10), ISNULL(stk.SizeID,'')) As SizeID, " & _
              " ISNULL(gdSize.SizeGroupDescr,'') As SizeDescr, Convert(datetime, null) As ExpiryDt, 0 As intExpiryDt,  stk.StoreID, stk.ItemID, itm.ItemNo, itm.itemDescr, " & _
              " Sum(stk.StockQty) As StockQty   From StockDetail stk Inner Join ItemMst itm on itm.pRowID = stk.ItemID  Inner Join AssoHeader gdCompany on gdCompany.pRowID = stk.CompanyID " & _
              " Left Join GenMst gdColor On gdColor.GenID = '010' And gdColor.pGenRowID = stk.ColorID Left Join GenSizeGroupMst gdSize on gdSize.pRowID = stk.SizeID  " & _
              " Where  stk.numVal1 = 1  Group by stk.CompanyID,gdCompany.DisplayName,ColorID,gdColor.MainDescr,gdSize.SizeGroupDescr,stk.StoreID,stk.SizeID, stk.ItemID , " & _
              " itm.ItemNo,  itm.itemDescr Having Sum(stk.StockQty) <> 0 ) t inner join MaterialStockTable sMin on sMin.StyleID=t.ItemID and t.Stockqty<sMin.minStock "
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
    Private Function MinLevelStockQueryRM() As String
        Dim strMainQry, strSelect, strJoinON, strGroupBy As String

        ' ==============  Build Main Query ===============================================================
        ' ---- Verify Columns as Included -------------------------------
        strSelect = "" : strJoinON = "" : strGroupBy = ""

        ' ---------------------------------------------------------------

        ' ---- Build Main Query -----------------------------------------
        strMainQry = "  Select distinct  t.* from ( Select Convert(varchar(10), stk.CompanyID) As CompanyID, ISNULL(gdCompany.DisplayName,'') As CompanyName, " & _
              " Convert(varchar(10), ISNULL(stk.ColorID,'')) As ColorID, ISNULL(gdColor.MainDescr,'') As ColorDescr, Convert(varchar(10), ISNULL(stk.SizeID,'')) As SizeID, " & _
              " ISNULL(gdSize.SizeGroupDescr,'') As SizeDescr, Convert(datetime, null) As ExpiryDt, 0 As intExpiryDt,  stk.StoreID, stk.ItemID, itm.ItemNo, itm.itemDescr, " & _
              " Sum(stk.StockQty) As StockQty   From StockDetail stk Inner Join vWMaterialMst itm on itm.pRowID = stk.ItemID  Inner Join AssoHeader gdCompany on gdCompany.pRowID = stk.CompanyID " & _
              " Left Join GenMst gdColor On gdColor.GenID = '010' And gdColor.pGenRowID = stk.ColorID Left Join GenSizeGroupMst gdSize on gdSize.pRowID = stk.SizeID  " & _
              " Where  stk.numVal1 = 0  Group by stk.CompanyID,gdCompany.DisplayName,ColorID,gdColor.MainDescr,gdSize.SizeGroupDescr,stk.StoreID,stk.SizeID, stk.ItemID , " & _
              " itm.ItemNo,  itm.itemDescr Having Sum(stk.StockQty) <> 0 ) t inner join MaterialStockTable sMin on sMin.MaterialID=t.ItemID and t.Stockqty<sMin.minStock "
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
    Private Function ItemNotRcvOnDt() As String
        Dim strMainQry, strSelect, strJoinON, strGroupBy As String

        ' ==============  Build Main Query ===============================================================
        ' ---- Verify Columns as Included -------------------------------
        strSelect = "" : strJoinON = "" : strGroupBy = ""

        ' ---------------------------------------------------------------

        ' ---- Build Main Query -----------------------------------------
        strMainQry = "   Select Convert(varchar(10), Hdr.CompanyID) As CompanyID, ISNULL(gdCompany.DisplayName,'') As CompanyName, " & _
                 " pIDTL.ItemID, itm.ItemNo, itm.itemDescr,  hdr.delvtgtDt As DelvDt   from poHdr Hdr Inner JOin POitemHdR pIHdr on " & _
                 " pIHdr.POID = Hdr.pROWID and poType>'70' Inner Join PoItemDtl pIDtl on pIDTL.POitemHdrid=pIhdr.pRowId Inner Join " & _
                 " ItemMst itm on itm.pRowID = pIDTL.ItemID Inner Join AssoHeader gdCompany on gdCompany.pRowID = Hdr.CompanyID where " & _
                 " pIDtl.pRowId not In (Select cpDtl.PoItemDtlID from challanpodtl cpDtl inner Join challanDtl cDtl on cdtl.pRowID=cpDtl.ChallanDtlId " & _
                 " and isnull(cpDtl.PoItemDtlID,'')<>'' inner JOin challanHdr chdr on cdtl.ChallanHdrID=chdr.ProwID and chdr.status>=20) " & _
                 " and Hdr.status not in ('00','50') and hdr.delvtgtDt < getdate() "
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

    Private Function MaterialNotRcvOnDt() As String
        Dim strMainQry, strSelect, strJoinON, strGroupBy As String

        ' ==============  Build Main Query ===============================================================
        ' ---- Verify Columns as Included -------------------------------
        strSelect = "" : strJoinON = "" : strGroupBy = ""

        ' ---------------------------------------------------------------

        ' ---- Build Main Query -----------------------------------------
        strMainQry = "  Select Convert(varchar(10), Vhdr.CompanyID) As CompanyID, ISNULL(gdCompany.DisplayName,'') As CompanyName, " & _
                 " vIdtl.ItemID, itm.ItemNo, itm.itemDescr,  Vhdr.delvDate As DelvDt from vpohdr Vhdr Inner Join vpoItemDtl vIdtl " & _
                 " on vIdtl.vpoHdrId=vhdr.ProwID and vpoTypeID='01' Inner Join vwMaterialMst itm on itm.pRowID = vIdtl.ItemID  Inner Join " & _
                 " AssoHeader gdCompany on gdCompany.pRowID = Vhdr.CompanyID where vIdtl.pRowId not In (Select cpDtl.VpoItemDtlId  " & _
                 " from challanpodtl cpDtl inner Join challanDtl cDtl on cdtl.pRowID=cpDtl.ChallanDtlId and isnull(cpDtl.VpoItemDtlId,'')<>'' " & _
                 " inner JOin challanHdr chdr on cdtl.ChallanHdrID=chdr.ProwID and chdr.status>=20) and vhdr.status not in ('00','50') " & _
                 " and vhdr.delvDate<getdate() "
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
        Dim i, intColLoop, k, intColCount As Integer
        Dim strLastCompanyID, strLastStoreID, strLastItemID, strRowTabString As String
        Dim dblQty, dblVal, dblTQty, dblTVal, dblGVal() As Double

        intColCount = 5 + (arrDaysSlab.Length + 1) + IIf(blnShowValue, arrDaysSlab.Length + 1, 0)

        ' ============== Print Column Heading ============================================================
        If InStr("--6--8--", Val(MISReportFx.OpenMode)) < 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
        StockAgeAnalysisHeading(intColCount)
        ' ================================================================================================

        ' ============== Print Report ====================================================================
        i = 0 : strLastCompanyID = "" : strLastStoreID = "" : strLastItemID = ""
        ReDim dblGVal(arrDaysSlab.Length)
        While i < dtItem.Rows.Count              ' Main Loop
            If dtItem.Rows(i).Item("StockQty") > 0 Then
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

                ' -- Print Store ------------------------------------------------
                If Trim(dtItem.Rows(i).Item("StoreName")) <> "" And Trim(arrParamString(82)) = "" And strLastStoreID <> dtItem.Rows(i).Item("StoreID") Then
                    If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                        strValue = Trim(dtItem.Rows(i).Item("StoreName")) & vbTab & vbTab
                        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
                    Else
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='5' align=left valign=middle class='BorderLeftSilver BorderTop BorderRight questions Bold'>" & Trim(dtItem.Rows(i).Item("StoreName")) & "&nbsp;</td>")
                        For k = 5 To intColCount - 1
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left valign=middle class='BorderTop " & IIf(k < intColCount - 1, "BorderRight", "BorderRightSilver") & " questions Bold'>&nbsp;</td>")
                        Next
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                    End If
                End If
                ' ---------------------------------------------------------------

                dtTrx = StockAgeAnalysisTrxQuery(dtItem.Rows(i))

                ' -- Build Anchor -----------------------------------------------
                strAnchorKey = "2~" & colFinYr.Item("FiscalYearOpeningDate") & "|3~" & arrParamString(2) & "|60~" & Trim(dtItem.Rows(i).Item("ItemID"))
                If Trim(dtItem.Rows(i).Item("CompanyID")) <> "" Then strAnchorKey &= "|81~" & Trim(dtItem.Rows(i).Item("CompanyID")) & "~" & Trim(dtItem.Rows(i).Item("CompanyName"))
                If Trim(dtItem.Rows(i).Item("StoreID")) <> "" Then strAnchorKey &= "|82~" & Trim(dtItem.Rows(i).Item("StoreID")) & "~" & Trim(dtItem.Rows(i).Item("StoreName"))
                strAnchor = GetAnchorStringSTK078(strAnchorKey, False)
                ' ---------------------------------------------------------------

                ' -- Print Summary ----------------------------------------------
                If InStr("--6--8--", Val(MISReportFx.OpenMode)) < 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                strRowTabString = StockAgeAnalysisPrintItemKey(dtItem.Rows(i), strAnchor, strLastItemID = Trim(dtItem.Rows(i).Item("ItemID")))
                dblTQty = 0 : dblTVal = 0
                For intColLoop = 0 To arrDaysSlab.Length

                    ' -- Calculate Values -------------------------------------------
                    dblQty = 0 : dblVal = 0
                    If intColLoop < arrDaysSlab.Length Then
                        strValue = "recType ='I' "
                        If intColLoop > 0 Or intColLoop = arrDaysSlab.Length - 1 Then strValue &= " And StockDays > " & Val(arrDaysSlab(intColLoop - 1)) & " "
                        If intColLoop < arrDaysSlab.Length - 1 Then strValue &= " And StockDays <= " & Val(arrDaysSlab(intColLoop)) & " "
                        dblQty = MISReportFx.FrontObject.ComputeDataTable(dtTrx, "SUM(RQty)", strValue)
                        If blnShowValue Then
                            dblVal = MISReportFx.FrontObject.ComputeDataTable(dtTrx, "SUM(RVal)", strValue)
                        End If
                        dblTQty += dblQty : dblTVal += dblVal
                    Else
                        dblQty = dblTQty : dblVal = dblTVal
                    End If
                    dblGVal(intColLoop) = Val(dblGVal(intColLoop)) + dblVal
                    ' ---------------------------------------------------------------
                    If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                        strRowTabString &= vbTab & IIf(dblQty <> 0, Format(dblQty, "##,##0.##;(##,##0.##)"), "")
                        If blnShowValue Then strRowTabString &= vbTab & IIf(dblVal > 0, Format(dblVal, "##,##0.00;(##,##0.00)"), "")
                    Else
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=right valign=top class='BorderTop " & IIf(blnShowValue Or intColLoop < arrDaysSlab.Length, "BorderRight", "BorderRightSilver") & " questions' " & IIf(dblQty < 0, " style='color:red'", "") & ">" & strAnchor & IIf(dblQty <> 0, Format(dblQty, "##,##0.##;(##,##0.##)"), "") & "</a>&nbsp;</td>")
                        If blnShowValue Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=right valign=top class='BorderTop " & IIf(intColLoop < arrDaysSlab.Length, "BorderRight", "BorderRightSilver") & " questions'>" & strAnchor & IIf(dblVal > 0, Format(dblVal, "##,##0.00;(##,##0.00)"), "") & "</a>&nbsp;</td>")
                    End If
                Next
                If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, strRowTabString)
                Else
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                End If
                ' ---------------------------------------------------------------

                strLastCompanyID = dtItem.Rows(i).Item("CompanyID")
                strLastStoreID = dtItem.Rows(i).Item("StoreID")
                strLastItemID = dtItem.Rows(i).Item("ItemID")
            End If
            i += 1
        End While

        If blnShowValue And dtItem.Rows.Count > 0 Then
            ' -- Build Anchor -----------------------------------------------
            strAnchorKey = "2~" & colFinYr.Item("FiscalYearOpeningDate") & "|3~" & arrParamString(2)
            strAnchor = GetAnchorStringSTK078(strAnchorKey, False)
            ' ---------------------------------------------------------------

            If InStr("--6--8--", Val(MISReportFx.OpenMode)) < 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
            strRowTabString = StockAgeAnalysisPrintItemKey(dtItem.Rows(0), strAnchor, True, True)
            For intColLoop = 0 To arrDaysSlab.Length
                If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                    strRowTabString &= vbTab
                    If blnShowValue Then strRowTabString &= vbTab & IIf(Val(dblGVal(intColLoop)) > 0, Format(Val(dblGVal(intColLoop)), "##,##0.00;(##,##0.00)"), "")
                Else
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=right valign=top class='BorderTop BorderRightWhite questions Bold'>&nbsp;</td>")
                    If blnShowValue Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=right valign=top class='BorderTop " & IIf(intColLoop < arrDaysSlab.Length, "BorderRightWhite", "BorderRightSilver") & " questions Bold'>" & strAnchor & IIf(Val(dblGVal(intColLoop)) > 0, Format(Val(dblGVal(intColLoop)), "##,##0.00;(##,##0.00)"), "") & "</a>&nbsp;</td>")
                End If
            Next
            If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                MISReportFx.PutValue(MISReportFx.OpenMode, strRowTabString)
            Else
                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            End If
        End If
        ' ---------------------------------------------------------------
        ' ================================================================================================

        If InStr("--6--8--", Val(MISReportFx.OpenMode)) < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td colspan='" & intColCount & "' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
        End If

    End Sub
    Private Function StockAgeAnalysisPrintItemKey(ByVal drItem As DataRow, ByVal strAnchorString As String, ByVal blnItemRepeat As Boolean, Optional ByVal blnItemKeyRepeat As Boolean = False) As String
        Dim intWidth, intColSpan As Integer
        Dim strRowString As String

        intWidth = 20 : intColSpan = 1
        If Val(arrParamString(63)) <> 1 Then intWidth += 6 : intColSpan += 1 ' Color
        If Val(arrParamString(64)) <> 1 Then intWidth += 4 : intColSpan += 1 ' Size
        If Val(arrParamString(65)) <> 1 Then intWidth += 6 : intColSpan += 1 ' Expiry Date

        strRowString = ""
        ' -- Item No. ---------------------------------------------------
        If MISReportFx.CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
            strValue1 &= IIf(blnItemRepeat Or blnItemKeyRepeat, "", Trim(drItem.Item("ItemNo")))
        Else
            strValue1 &= IIf(blnItemRepeat Or blnItemKeyRepeat, "", MISReportFx.FrontObject.removeZeros(drItem.Item("ItemNo"), 2))
        End If
        If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then        ' Item No.
            If MISReportFx.CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                strRowString &= IIf(blnItemRepeat Or blnItemKeyRepeat, "", Trim(drItem.Item("ItemNo")))
            Else
                strRowString &= IIf(blnItemRepeat Or blnItemKeyRepeat, "", MISReportFx.FrontObject.removeZeros(drItem.Item("ItemNo"), 2))
            End If
        Else
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=Left valign=top class='BorderLeftSilver " & IIf(blnItemRepeat Or blnItemKeyRepeat, "", "BorderTop ") & "BorderRight questions'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, strAnchorString & IIf(blnItemRepeat Or blnItemKeyRepeat, "&nbsp;", MISReportFx.FrontObject.removeZeros(drItem.Item("ItemNo"), 2)) & "</a></td>")
        End If
        ' ---------------------------------------------------------------

        ' -- Item Description -------------------------------------------
        If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then        ' Item No.
            strRowString &= vbTab & IIf(blnItemRepeat Or blnItemKeyRepeat Or Trim(drItem.Item("ItemDescr")) = "", "", Replace(Replace(Trim(drItem.Item("ItemDescr")), Chr(10), ""), Chr(13), " "))
        Else
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='" & Format(intWidth, "0") & "%' colspan='" & Format(intColSpan, "0") & "' align=Left valign=top class='" & IIf(blnItemRepeat Or blnItemKeyRepeat, "", "BorderTop ") & "BorderRight questions'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, strAnchorString & IIf(blnItemRepeat Or blnItemKeyRepeat Or Trim(drItem.Item("ItemDescr")) = "", "&nbsp;", Replace(Replace(Trim(drItem.Item("ItemDescr")), Chr(10), ""), Chr(13), "<br />")) & "</a></td>")
        End If
        ' ---------------------------------------------------------------

        ' -- Color ------------------------------------------------------
        If Val(arrParamString(63)) = 1 Then
            If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                strRowString &= vbTab & IIf(blnItemKeyRepeat Or Trim(drItem.Item("ColorDescr")) = "", "", Trim(drItem.Item("ColorDescr")))
            Else
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=Left valign=top class='" & IIf(blnItemKeyRepeat, "", "BorderTop ") & "BorderRight questions'>")
                MISReportFx.PutValue(MISReportFx.OpenMode, strAnchorString & IIf(blnItemKeyRepeat Or Trim(drItem.Item("ColorDescr")) = "", "&nbsp;", Trim(drItem.Item("ColorDescr"))) & "</a></td>")
            End If
        End If
        ' ---------------------------------------------------------------

        ' -- Size -------------------------------------------------------
        If Val(arrParamString(64)) = 1 Then
            If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                strRowString &= vbTab & IIf(blnItemKeyRepeat Or Trim(drItem.Item("SizeDescr")) = "", "", Trim(drItem.Item("SizeDescr")))
            Else
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=Left valign=top class='" & IIf(blnItemKeyRepeat, "", "BorderTop ") & "BorderRight questions'>")
                MISReportFx.PutValue(MISReportFx.OpenMode, strAnchorString & IIf(blnItemKeyRepeat Or Trim(drItem.Item("SizeDescr")) = "", "&nbsp;", Trim(drItem.Item("SizeDescr"))) & "</a></td>")
            End If
        End If
        ' ---------------------------------------------------------------

        ' -- Expiry Date ------------------------------------------------
        If Val(arrParamString(65)) = 1 Then
            If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                strRowString &= vbTab & IIf(blnItemKeyRepeat Or IsDBNull(drItem.Item("ExpiryDt")), "", MISReportFx.CommonFxn.DateCheck.DateToString(drItem.Item("ExpiryDt"), MISReportFx.DateFormat, True, False))
            Else
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=Left valign=top class='" & IIf(blnItemKeyRepeat, "", "BorderTop ") & "BorderRight questions'>")
                MISReportFx.PutValue(MISReportFx.OpenMode, strAnchorString & IIf(blnItemKeyRepeat Or IsDBNull(drItem.Item("ExpiryDt")), "</a>&nbsp;", MISReportFx.CommonFxn.DateCheck.DateToString(drItem.Item("ExpiryDt"), MISReportFx.DateFormat, True, False)) & "</a></td>")
            End If
        End If
        ' ---------------------------------------------------------------

        Return strRowString
    End Function
    Private Sub StockAgeAnalysisHeading(ByVal intColCount As Integer)
        Dim intColLoop, intWidth, intColSpan As Integer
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
                strValue = MISReportFx.ReportName & " " & Trim(strReportCaption) & vbTab & vbTab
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
            strValue = Trim(strPeriodCriteria) & vbTab & vbTab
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
            For intColLoop = 0 To arrDaysSlab.Length - 1
                strValue1 = IIf(intColLoop < arrDaysSlab.Length - 1, "<=", ">") & " " & Format(Val(arrDaysSlab(intColLoop)), "0") & " days"
                strValue &= vbTab & strValue1 & IIf(blnShowValue, vbTab & strValue1, "")
            Next
            strValue &= vbTab & "Total" & IIf(blnShowValue, vbTab & "Total", "")
            MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

            If blnShowValue Then
                strValue = "" & vbTab & "" _
                    & IIf(Val(arrParamString(63)) = 1, vbTab, "") _
                    & IIf(Val(arrParamString(64)) = 1, vbTab, "") _
                    & IIf(Val(arrParamString(65)) = 1, vbTab, "")
                For intColLoop = 0 To arrDaysSlab.Length
                    strValue &= vbTab & "Qty" & vbTab & "Value"
                Next
                MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
            End If
        Else
            intWidth = 24 : intColSpan = 2
            If Val(arrParamString(63)) <> 1 Then intWidth += 6 : intColSpan += 1
            If Val(arrParamString(64)) <> 1 Then intWidth += 4 : intColSpan += 1
            If Val(arrParamString(65)) <> 1 Then intWidth += 6 : intColSpan += 1

            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='" & intWidth & "%' colspan='" & intColSpan & "' " & IIf(blnShowValue, "rowspan='2'", "") & " align=center valign=middle class='silver BorderLeftSilver BorderTopSilver BorderRightWhite questions Bold'>" & IIf(MISReportFx.RepID = "STK084", "Material", "Item") & "</td>")
            If Val(arrParamString(63)) = 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' " & IIf(blnShowValue, "rowspan='2'", "") & " align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Color</td>")
            If Val(arrParamString(64)) = 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' " & IIf(blnShowValue, "rowspan='2'", "") & " align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Size</td>")
            If Val(arrParamString(65)) = 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' " & IIf(blnShowValue, "rowspan='2'", "") & " align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Expiry Date</td>")
            For intColLoop = 0 To arrDaysSlab.Length - 1
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' " & IIf(blnShowValue, "colspan='2'", "") & " align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>" & IIf(intColLoop < arrDaysSlab.Length - 1, "<=", ">") & "&nbsp;" & Format(Val(arrDaysSlab(intColLoop)), "0") & " days" & "</td>")
            Next
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' " & IIf(blnShowValue, "colspan='2'", "") & " align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Total</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

            If blnShowValue Then
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                For intColLoop = 0 To arrDaysSlab.Length
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questions Bold'>Qty</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=center valign=middle class='silver BorderTopWhite " & IIf(intColLoop < arrDaysSlab.Length, "BorderRightWhite", "BorderRightSilver") & " questions Bold'>Value</td>")
                Next
                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            End If
        End If
        ' ================================================================================================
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
            " Inner Join " & IIf(MISReportFx.RepID = "STK084", "vwMaterialMst", "ItemMst") & " itm on itm.pRowID = stk.ItemID " & strJoinON & " " & _
            " Where " & IIf(MISReportFx.RepID = "STK084", "stk.numVal1 = 0", "stk.numVal1 = 1") & " And stk.FinYearID = '" & colFinYr.Item("FiscalYearID") & "' " & _
            "           And stk.StockDt >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(colFinYr.Item("FiscalYearOpeningDate"), MISReportFx.DateFormat) & " " & _
            "           And stk.StockDt <= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " "

        ' -- Selection Criteria
        ' Item
        If Trim(arrParamString(60)) <> "" Then strMainQry &= " And stk.ItemID = '" & Trim(arrParamString(60)) & "' "

        ' Company, Store
        strMainQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("stk.CompanyID ", Trim(arrParamString(81)))
        strMainQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("stk.StoreID ", Trim(arrParamString(82)))

        If (MISReportFx.RepID = "STK084") Then
            ' Material Type
            strMainQry &= MISReportFx.FrontObject.GetMultiSelectionHelp(" itm.ItemTypeID ", Trim(arrParamString(83)), "stk.ItemID in (Select itm.pRowID From MaterialMst itm" & _
                " Where itm.pRowID = stk.ItemID ##WHERE## )")

            ' Category
            strMainQry &= MISReportFx.FrontObject.GetMultiSelectionHelp(" itm.CategoryID ", Trim(arrParamString(84)), "stk.ItemID in (Select itm.pRowID From MaterialMst itm" & _
                " Where itm.pRowID = stk.ItemID ##WHERE## )")
        Else
            ' Product Category
            strMainQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.chrVal1 ", Trim(arrParamString(83)), "stk.ItemID in (Select itm.pRowID From ItemMst itm " & _
                " Inner Join GenMst gdProd on gdProd.pGenRowID = itm.ProdID " & _
                " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
                " Where itm.pRowID = stk.ItemID ##WHERE## )")

            ' Product Sub Category
            strMainQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdProd.chrVal3", Trim(arrParamString(84)), "stk.ItemID in (Select itm.pRowID From ItemMst itm " & _
                " Inner Join GenMst gdProd on gdProd.pGenRowID = itm.ProdID " & _
                " Where itm.pRowID = stk.ItemID ##WHERE## )")

            ' Product
            strMainQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ProdID", Trim(arrParamString(85)), "stk.ItemID in (Select itm.pRowID From ItemMst itm " & _
                " Where itm.pRowID = stk.ItemID ##WHERE## )")
        End If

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
        strBaseQry = " Select cDtl.recType, cDtl.Rate As Rate_Old, "

        strBaseQry &= " (Case When cHdr.numVal1 = 0 " & _
            "               Then (Case When ISNULL((Select Top 1 rl.Rate From RateList rl Where MaterialID = cDtl.ItemID And rl.EffectiveDate <= cHdr.TrxDt Order by rl.EffectiveDate desc),0) > 0 " & _
            "                           Then ISNULL((Select Top 1 rl.Rate From RateList rl Where MaterialID = cDtl.ItemID And rl.EffectiveDate <= cHdr.TrxDt Order by rl.EffectiveDate desc),0) " & _
            "                           Else "
        ' -- Pick Rate from different sources --
        strBaseQry &= "                 ISNULL(Case  " & _
            "                                       When Convert(int,cHdr.TrxType) = 11 " & _
            "                                           Then (Case When ISNULL(cDtl.Rate,0) > 0 Then ISNULL(cDtl.Rate,0) Else ISNULL((Select Top 1 Isnull(vDtl.ItemPrice,0) From VPOItemDtl VDtl " & _
            "                                               Inner Join ChallanPODtl CPDtl On CPDtl.VPOItemDtlID = VDtl.pRowID " & _
            "                                               Where CPDtl.ChallanDtlID = cDtl.pRowID),0) End)" & _
            "                                       When Convert(int,cHdr.TrxType) in (53,54) " & _
            "                                           Then ISNULL((Select cDtl_I.Rate From ChallanDtl cDtl_I " & _
            "                                               Inner Join ChallanHdr hdr_I On hdr_I.pRowID = cDtl_I.ChallanHdrID" & _
            "                                               Where hdr_I.pRowID = cHdr.ChallanRefID And cDtl_I.ItemID = cDtl.ItemID And cDtl_I.ColorID = cDtl.ColorID And cDtl_I.SizeID = cDtl.SizeID),0) " & _
            "                                       When Convert(int,cHdr.TrxType) = 13 " & _
            "                                           Then ISNULL((Select Top 1 Rate From StockRate_PRO Where ChallanDtlID = cDtl.pRowID),0) " & _
            "                                       Else ISNULL(cDtl.Rate,0) " & _
            "                                   End,0) " & _
            "                           End) " & _
            "   Else Isnull(cDtl.Rate,0) End) As Rate, "

        strBaseQry &= " ISNULL(cDtl.StockDt,cHdr.StockDt) As StockDt, " & _
            " ISNULL(Case When Convert( int, cHdr.TrxType) in (11, 13, 14, 53, 54) Then cDtl.AcceptedQty " & _
            "           When Convert( int, cHdr.TrxType) in (12, 31) Then cDtl.PhysicalQty " & _
            "           When Convert( int, cHdr.TrxType) = 81 Then cDtl.Qty " & _
            "           When Convert( int, cHdr.TrxType) = 86 And cDtl.recType = 'I' Then cDtl.Qty " & _
            "           Else 0 End,0) As RQty, " & _
            " ISNULL(Case When Convert( int, cHdr.TrxType) in (23, 24, 26) Then cDtl.Qty " & _
            "           When Convert( int, cHdr.TrxType) in (36, 46) Then cDtl.PhysicalQty " & _
            "           When Convert( int, cHdr.TrxType) = 86 And cDtl.recType = 'O' Then cDtl.Qty " & _
            "           Else 0 End,0) As IQty " & _
            " From ChallanDtl cDtl " & _
            " Inner Join ChallanHdr cHdr on cHdr.pRowID = cDtl.ChallanHdrID " & _
            " Where ( (Convert( int, cHdr.TrxType) in (11, 12, 26, 31, 46, 81,14,24,34,54,13,23,33,53,36) And Convert( int, cHdr.Status) >= 65) " & _
            "           Or (Convert( int, cHdr.TrxType) in (86) And Convert( int, cHdr.Status) >= 65) ) " & _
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

#Region " Min Stock Level-FG/RM - 086/87 "
    Private Sub GenerateMinStckLevel()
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
        If MISReportFx.RepID = "STK086" Then
            strQry = MinLevelStockQueryFG()
        Else
            strQry = MinLevelStockQueryRM()
        End If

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
        MinStockLevelReport()
        ' ---------------------------------------------------------------
    End Sub
#End Region
#Region " Min Stock Level-FG/RM - 088/89 "
    Private Sub GenerateDelyDelvRpt()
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
        If MISReportFx.RepID = "STK088" Then
            strQry = ItemNotRcvOnDt()
        Else
            strQry = MaterialNotRcvOnDt()
        End If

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
        DelayDelvReport()
        ' ---------------------------------------------------------------
    End Sub
#End Region

#Region " Stock Ledger - 090 "
    Private Sub GenerateMaterialTracking()
        Dim strQry As String
        ' ============== Fetch Data ======================================================================

        ' ---- Build Query ----------------------------------------------
        strQry = Stock_090_MainQuery()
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
        Stock_090_Report()
        ' ---------------------------------------------------------------
    End Sub

#Region " Format Report "
    Private Sub Stock_090_Report()
        Dim i, j, k, intColCount As Integer
        Dim strAnchor As String
        Dim dblGOVal, dblGRVal, dblGIVal As Double
        Dim drTrx() As DataRow
        Dim dtTemp As DataTable

        ' ============== Print Column Heading ============================================================
        Stock_090_Heading(intColCount)
        ' ================================================================================================

        ' ============== Print Report ====================================================================
        i = 0 : j = 0
        dblGOVal = 0 : dblGRVal = 0 : dblGIVal = 0

        dtTemp = dtItem.Select("VPOTypeID_R='01' " & IIf(Trim(arrParamString(47)) <> "", " And IIVPONo_R = '" & Trim(arrParamString(47)) & "'", "") & "").CopyToDataTable().DefaultView.ToTable(True, "VPOID_R", "VPOItemDtlID_R", "Color_R", "Size_R")
        'dtTemp = dtItem.DefaultView.ToTable(True, "ChallanPODtlID_R", "VPOTypeID_R")

        While i < dtTemp.Rows.Count              ' Main Loop

            'If Val(dtTemp.Rows(i).Item("VPOTypeID_R")) = 11 Then
            '    i += 1
            '    Continue While
            'End If
            drTrx = dtItem.Select("VPOID_R='" & Trim(dtTemp.Rows(i).Item("VPOID_R")) & "' And VPOItemDtlID_R = '" & Trim(dtTemp.Rows(i).Item("VPOItemDtlID_R")) & "' And Color_R = '" & Trim(dtTemp.Rows(i).Item("Color_R")) & "' And Size_R = '" & Trim(dtTemp.Rows(i).Item("Size_R")) & "'")
            'drTrx = dtItem.Select("ChallanPODtlID_R = '" & Trim(dtTemp.Rows(i).Item("ChallanPODtlID_R")) & "'")

            strAnchor = GetAnchorString_090(Trim(drTrx(0).Item("VPOTypeID_R")), Trim(drTrx(0).Item("VPOID_R")))

            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left valign=middle class='BorderLeftSilver BorderTop BorderRight questext2 Bold'>" & Trim(drTrx(0).Item("Vendor_R")) & "&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left valign=middle class='BorderTop BorderRight questext2 Bold'>" & Trim(drTrx(0).Item("VendorType_R")) & "&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left valign=middle class='BorderTop BorderRight questext2 Bold'>" & strAnchor & Trim(drTrx(0).Item("IIVPONo_R")) & "</a>&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left valign=middle class='BorderTop BorderRight questext2 Bold'>&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left valign=middle class='BorderTop BorderRight questext2 Bold'>" & Trim(drTrx(0).Item("MaterialDs_R")) & "&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left valign=middle class='BorderTop BorderRight questext2 Bold'>" & Trim(drTrx(0).Item("Color_R")) & "&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left valign=middle class='BorderTop BorderRight questext2 Bold'>" & Trim(drTrx(0).Item("Size_R")) & "&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left valign=middle class='BorderTop BorderRight questext2 Bold'>" & Trim(drTrx(0).Item("MatCategory_R")) & "&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right valign=middle class='BorderTop BorderRight questext2 Bold'>0&nbsp;</td>")
            'MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right valign=middle class='BorderTop BorderRight questext2 Bold'>" & GetAnchorString_090(Trim(drTrx(0).Item("VPOTypeID_R")), Trim(drTrx(0).Item("VPOItemDtlID_R")), True) & Val(drTrx(0).Item("AcceptedQty_R")) & "</a>&nbsp;</td>")
            'MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right valign=middle class='BorderTop BorderRight questext2 Bold'>" & GetAnchorString_090(Trim(drTrx(0).Item("VPOTypeID_R")), Trim(drTrx(0).Item("VPOItemDtlID_R")), True) & dtItem.Compute("Sum(AcceptedQty_R)", "VPOID_R='" & Trim(dtTemp.Rows(i).Item("VPOID_R")) & "' And VPOItemDtlID_R = '" & Trim(dtTemp.Rows(i).Item("VPOItemDtlID_R")) & "' And Color_R = '" & Trim(dtTemp.Rows(i).Item("Color_R")) & "' And Size_R = '" & Trim(dtTemp.Rows(i).Item("Size_R")) & "'") & "</a>&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right valign=middle class='BorderTop BorderRight questext2 Bold'>" & GetAnchorString_090(Trim(drTrx(0).Item("VPOTypeID_R")), Trim(drTrx(0).Item("VPOItemDtlID_R")), True) & drTrx(0).Item("RecQty_Supplier") & "</a>&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right valign=middle class='BorderTop BorderRight questext2 Bold'>0&nbsp;</td>")

            ' Returned Qty
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right valign=middle class='BorderTop BorderRight questext2 '>")
            If Val(drTrx(0).Item("Returned_Qty")) > 0 And Trim(drTrx(0).Item("VPOTypeID_R")) = "11" Then MISReportFx.PutValue(MISReportFx.OpenMode, GetAnchorString_090("02", Trim(drTrx(0).Item("VPOItemDtlID_I")), True))
            MISReportFx.PutValue(MISReportFx.OpenMode, IIf(Trim(drTrx(0).Item("VPOTypeID_R")) = "01", 0, Format(Val(drTrx(0).Item("Returned_Qty")), "##,##0.##")) & "</a>&nbsp;</td>")

            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign=middle class='BorderTop BorderRight questext2 Bold'>" & "&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign=middle class='BorderTop BorderRightSilver questions Bold'>" & "&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

            ' ----- Dispaly issued qty against this receipt --------------------
            Stock_090_DrillDown(drTrx.CopyToDataTable())
            ' ------------------------------------------------------------------

            i += 1
        End While

        ' ================================================================================================

        If InStr("--6--8--", Val(MISReportFx.OpenMode)) < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td colspan='14' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
        End If

    End Sub

    Private Sub Stock_090_DrillDown(ByVal dt As DataTable)
        Dim j As Int16
        Dim dblTtlRec, dblTtlIssue, dblTtlBalToRec, dblTtlRet, dblRecQty, dblAcceptedQty_I, dblReturned_Qty As Double
        Dim dr(), dRow As DataRow
        Dim drTrx As DataRowCollection
        Dim dtTemp, dtTemp1 As DataTable
        j = 0 : dblTtlRec = 0 : dblTtlIssue = 0 : dblTtlBalToRec = 0 : dblTtlRet = 0

        dtTemp1 = dt.DefaultView.ToTable(True, "VPOTypeID_I", "VPOID_I", "Vendor_I", "VendorType_I", "IIVPONo_I", "Process", "MaterialDs_I", "Color_I", "Size_I", "MatCategory_I", "VPOInputItemDTLID", "VPOItemDtlID_I", "RecQty")
        drTrx = dtTemp1.Rows
        If drTrx.Count < 1 Then Exit Sub

        While j < drTrx.Count
            'dblTtlRec += Val(drTrx(j).Item("RecQty"))
            'dblTtlIssue += Val(drTrx(j).Item("AcceptedQty_I"))
            'dblTtlBalToRec += (Val(drTrx(j).Item("AcceptedQty_I")) - Val(drTrx(j).Item("RecQty")) - Val(drTrx(j).Item("Returned_Qty")))
            'dblTtlRet += Val(drTrx(j).Item("Returned_Qty"))

            dblRecQty = IIf(Trim(drTrx(j).Item("VPOTypeID_I")) <> "31", Val(drTrx(j).Item("RecQty")), 0)  ' Do not add qty received from JWO
            dblTtlRec += dblRecQty

            dblAcceptedQty_I = dt.Compute("Sum(AcceptedQty_I)", "VPOInputItemDTLID='" & Trim(drTrx(j).Item("VPOInputItemDTLID")) & "' And VPOItemDtlID_I='" & Trim(drTrx(j).Item("VPOItemDtlID_I")) & "'")
            dblTtlIssue += dblAcceptedQty_I

            dblReturned_Qty = dt.Compute("Sum(Returned_Qty)", "VPOInputItemDTLID='" & Trim(drTrx(j).Item("VPOInputItemDTLID")) & "' And VPOItemDtlID_I='" & Trim(drTrx(j).Item("VPOItemDtlID_I")) & "'")
            dblTtlRet += dblReturned_Qty

            dblTtlBalToRec += (dblAcceptedQty_I - dblRecQty - dblReturned_Qty)




            strAnchor = GetAnchorString_090(Trim(drTrx(j).Item("VPOTypeID_I")), Trim(drTrx(j).Item("VPOID_I")))

            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left valign=middle class='BorderLeftSilver BorderTop BorderRight questext2 '>" & Trim(drTrx(j).Item("Vendor_I")) & "&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left valign=middle class='BorderTop BorderRight questext2 '>&nbsp;" & Trim(drTrx(j).Item("VendorType_I")) & "&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left valign=middle class='BorderTop BorderRight questext2 '>" & strAnchor & Trim(drTrx(j).Item("IIVPONo_I")) & "</a>&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left valign=middle class='BorderTop BorderRight questext2 '>" & Trim(drTrx(j).Item("Process")) & "&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left valign=middle class='BorderTop BorderRight questext2 '>" & Trim(drTrx(j).Item("MaterialDs_I")) & "&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left valign=middle class='BorderTop BorderRight questext2 '>" & Trim(drTrx(j).Item("Color_I")) & "&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left valign=middle class='BorderTop BorderRight questext2 '>" & Trim(drTrx(j).Item("Size_I")) & "&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=left valign=middle class='BorderTop BorderRight questext2 '>" & Trim(drTrx(j).Item("MatCategory_I")) & "&nbsp;</td>")

            ' Issued Qty
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right valign=middle class='BorderTop BorderRight questext2 '>")
            If dblAcceptedQty_I > 0 Then MISReportFx.PutValue(MISReportFx.OpenMode, GetAnchorString_090("03", Trim(drTrx(j).Item("VPOInputItemDTLID")), True))
            MISReportFx.PutValue(MISReportFx.OpenMode, dblAcceptedQty_I & "</a>&nbsp;</td>")

            If Trim(drTrx(j).Item("VPOTypeID_I")) = "31" Then ' No need to print JobWorkOrder receiving details
                For m = 0 To 4
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right valign=middle class='BorderTop BorderRight questext2 '>&nbsp;0&nbsp;</td>")
                Next
            Else
                ' Received Qty
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right valign=middle class='BorderTop BorderRight questext2 '>&nbsp;")
                If dblRecQty > 0 Then MISReportFx.PutValue(MISReportFx.OpenMode, GetAnchorString_090(Trim(drTrx(j).Item("VPOTypeID_I")), Trim(drTrx(j).Item("VPOItemDtlID_I")), True))
                MISReportFx.PutValue(MISReportFx.OpenMode, Format(dblRecQty, "##,##0.##") & "</a>&nbsp;</td>")

                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right valign=middle class='BorderTop BorderRight questext2 '>" & Format(dblAcceptedQty_I - dblRecQty - dblReturned_Qty, "##,##0.##") & "&nbsp;</td>")

                ' Returned Qty
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right valign=middle class='BorderTop BorderRight questext2 '>")
                If dblReturned_Qty > 0 Then MISReportFx.PutValue(MISReportFx.OpenMode, GetAnchorString_090("02", Trim(drTrx(j).Item("VPOItemDtlID_I")), True))
                MISReportFx.PutValue(MISReportFx.OpenMode, Format(dblReturned_Qty, "##,##0.##") & "</a>&nbsp;</td>")

                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right valign=middle class='BorderTop BorderRight questext2 '>" & Format((((dblAcceptedQty_I - dblRecQty - dblReturned_Qty) / dblAcceptedQty_I) * 100), "##,##0.##") & "&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right valign=middle class='BorderTop BorderRightSilver questext2 '>" & Format(dblAcceptedQty_I - dblRecQty - dblReturned_Qty, "##,##0.##") & "&nbsp;</td>")
            End If
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

            ' ----- Check if received qty further issued -----------------------
            'If IsConditionApplied() Then
            '    dr = Stock_090_SubQuery(Trim(drTrx(j).Item("VPOItemDtlID_I")))
            'Else
            If Trim(drTrx(j).Item("VPOTypeID_I")) <> "31" Then
                dr = dtItem.Select("VPOItemDtlID_R = '" & Trim(drTrx(j).Item("VPOItemDtlID_I")) & "'")
            End If
            'End If

            If Not dr Is Nothing Then
                If dr.Length > 0 Then
                    If dtTemp Is Nothing Then
                        dtTemp = dr.CopyToDataTable()
                    Else
                        For k = 0 To dr.Length - 1
                            dtTemp.ImportRow(dr(k))
                        Next
                    End If
                End If
            End If
            ' ------------------------------------------------------------------

            j += 1
        End While

        ' ----- Print Total ----------------------------------------------------
        If j > 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' colspan='8' valign=middle class='BorderLeftSilver BorderTop BorderRight questext2 Bold'>Total&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign=middle class='BorderTop BorderRight questext2 Bold'>" & Format(dblTtlIssue, "##,##0.##") & "&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign=middle class='BorderTop BorderRight questext2 Bold'>" & Format(dblTtlRec, "##,##0.##") & "&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign=middle class='BorderTop BorderRight questext2 Bold'>" & Format(dblTtlBalToRec, "##,##0.##") & "&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign=middle class='BorderTop BorderRight questext2 Bold'>" & Format(dblTtlRet, "##,##0.##") & "&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' colspan='2' valign=middle class='BorderTop BorderRight questext2 '>" & "&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        End If
        ' ----------------------------------------------------------------------

        ' ----- Display further issued qty -------------------------------------
        If Not dtTemp Is Nothing Then
            Stock_090_DrillDown(dtTemp)
        End If
        ' ----------------------------------------------------------------------
    End Sub
    
    Private Sub Stock_090_Heading(ByVal intColCount As Integer)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<table id='tblHeader1' class='tblHeader1' cellspacing='0' cellpadding='2' border='0' width='100%'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='15%' align=center valign=middle class='FirstHeaderCell silver BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>Party Name</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=center valign=middle class='Header silver BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>&nbsp;Party Type&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=center valign=middle class='Header silver BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>Order No.</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=center valign=middle class='Header silver BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>Process</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='15%' align=center valign=middle class='Header silver BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>Material</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=center valign=middle class='Header silver BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>Color</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=center valign=middle class='Header silver BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>Size</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=center valign=middle class='Header silver BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>Material</br>Catg.</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=center valign=middle class='Header silver BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>Issued Qty.</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=center valign=middle class='Header silver BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>Received Qty.</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=center valign=middle class='Header silver BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>Balance To Receive</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=center valign=middle class='Header silver BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>Return Taken</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=center valign=middle class='Header silver BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>Process Loss %</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=center valign=middle class='Header silver BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>Process Loss Qty.</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
    End Sub

    Private Function GetAnchorString_090(ByVal VPOTypeID As String, ByVal pRowID As String, Optional ByVal IsStock As Boolean = False) As String
        Dim strAnchorString As String
        If IsStock Then
            strAnchorString = "<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "STOCKNAV" & Chr(34) & ", " _
                & Chr(34) & "302022000" & Chr(34) & ", " _
                & Chr(34) & IIf(VPOTypeID = "03", "", pRowID) & Chr(34) & ", " _
                & Chr(34) & IIf(VPOTypeID = "03", pRowID, "") & Chr(34) & ", " _
                & Chr(34) & "0" & Chr(34) & ", " _
                & Chr(34) & IIf(VPOTypeID = "03", "23", IIf(VPOTypeID = "02", "53", IIf(VPOTypeID = "01", "11", "13"))) & Chr(34) & ", " _
                & Chr(34) & "2" & Chr(34) & ", " _
                & Chr(34) & Chr(34) & ")'>"
        Else
            strAnchorString = "<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "VPO_ENT" & Chr(34) & ", " _
                & Chr(34) & IIf(VPOTypeID = "01", "302041000", IIf(VPOTypeID = "11", "302044000", "302046000")) & Chr(34) & ", " _
                & Chr(34) & VPOTypeID & Chr(34) & ", " _
                & Chr(34) & "2" & Chr(34) & ", " _
                & Chr(34) & IIf(VPOTypeID = "01", "32", IIf(VPOTypeID = "11", "34", "36")) & Chr(34) & ", " _
                & Chr(34) & pRowID & Chr(34) & ", " _
                & Chr(34) & Chr(34) & ")'>"
        End If
        
        Return strAnchorString
    End Function
#End Region

#Region " Build Query "
    Private Function Stock_090_MainQuery() As String
        Dim strMainQry, strBaseQry, strSelect, strJoinON, strGroupBy As String

        ' ==============  Build Base Query ===============================================================

        strBaseQry = Stock_090_GetBaseQuery() & _
            " Where 1=1 "
        ' **************** All filters are applied on Supplier PO Only *******************************

        ' Period
        Select Case Val(arrParamString(24))
            Case 1          ' 1 - Transaction Date; 
                strBaseQry &= " And ( (VPO_R.VPOTypeID = '01' And chHdr_R.StockDt >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    " And DateAdd(d, -1, chHdr_R.StockDt) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & ") Or VPO_R.VPOTypeID <> '01') "
            Case 2          ' 2 - Order Date;
                strBaseQry &= " And ( (VPO_R.VPOTypeID = '01' And VPO_R.VPODate >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    " And DateAdd(d,-1,VPO_R.VPODate) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & ") Or VPO_R.VPOTypeID <> '01') "
            Case Else       ' ALL
                ' DO Nothing
        End Select

        ' SPO
        If Trim(arrParamString(47)) <> "" Then
            strValue = Trim(arrParamString(47))
            strBaseQry &= " And '" & Replace(Trim(strValue), "'", "''") & "' = (Case When VPO_R.VPOTypeID = '01' Then ISNULL(VPO_R.IIVPONo,'') Else '" & Replace(Trim(strValue), "'", "''") & "' End) "
        End If

        ' Material
        If Trim(arrParamString(60)) <> "" Then
            strBaseQry &= " And '" & Trim(arrParamString(60)) & "' = (Case When VPO_R.VPOTypeID = '01' Then Mst_R.pRowID Else '" & Trim(arrParamString(60)) & "' End) "
        End If

        ' Company, Party, Material Type, Material Category
        Dim sVal As String
        sVal = MISReportFx.FrontObject.GetMultiSelectionHelp(" VPO_R.CompanyID  ", Trim(arrParamString(81)))
        strBaseQry &= IIf(Trim(sVal) <> "", " And ( (VPO_R.VPOTypeID = '01' " & sVal & ") Or VPO_R.VPOTypeID <> '01')", "")
        sVal = MISReportFx.FrontObject.GetMultiSelectionHelp(" VPO_R.VendorID  ", Trim(arrParamString(82)))
        strBaseQry &= IIf(Trim(sVal) <> "", " And ( (VPO_R.VPOTypeID = '01' " & sVal & ") Or VPO_R.VPOTypeID <> '01')", "")
        sVal = MISReportFx.FrontObject.GetMultiSelectionHelp(" Mst_R.ItemTypeID  ", Trim(arrParamString(83)))
        strBaseQry &= IIf(Trim(sVal) <> "", " And ( (VPO_R.VPOTypeID = '01' " & sVal & ") Or VPO_R.VPOTypeID <> '01')", "")
        sVal = MISReportFx.FrontObject.GetMultiSelectionHelp(" Mst_R.CategoryID  ", Trim(arrParamString(84)))
        strBaseQry &= IIf(Trim(sVal) <> "", " And ( (VPO_R.VPOTypeID = '01' " & sVal & ") Or VPO_R.VPOTypeID <> '01')", "")


        strBaseQry &= "   ) t " & _
            " Group by" & _
            "   t.Vendor_R, t.VendorType_R, t.IIVPONo_R, t.VPOTypeID_R, t.VPOID_R, t.VPOItemDtlID_R, " & _
            "   t.MaterialDs_R, t.MatCategory_R, t.Color_R,t.ChallanPODtlID_R, t.Size_R,  " & _
            "   t.Vendor_I, t.VendorType_I, t.IIVPONo_I, t.VPOTypeID_I, VPOID_I, t.VPOItemDtlID_I, " & _
            "   t.MaterialDs_I, t.MatCategory_I, t.Color_I, t.Size_I, t.VPOInputItemDTLID, " & _
            "   t.Process" & _
            " )p "
        ' ================================================================================================
        strBaseQry &= " Order by VPOID_R--, StockDt_R"

        Return strBaseQry
    End Function

    Private Function Stock_090_SubQuery(ByVal VPOItemDtlID_I As String) As DataRow()
        Dim strMainQry, strBaseQry, strSelect, strJoinON, strGroupBy As String
        Dim dsTemp As DataSet

        ' ==============  Build Base Query ===============================================================
        strBaseQry = Stock_090_GetBaseQuery() & _
            "       Where 1=1 " & _
            "       And dtl_R.pRowID = '" & VPOItemDtlID_I & "' And VPO_R.pRowID <> VPO_I.pRowID " & _
            "   ) t " & _
            " Group by" & _
            "   t.Vendor_R, t.VendorType_R, t.IIVPONo_R, t.VPOTypeID_R, t.VPOID_R, t.VPOItemDtlID_R, " & _
            "   t.MaterialDs_R, t.MatCategory_R, t.Color_R,t.ChallanPODtlID_R, t.Size_R," & _
            "   t.ChallanPODtlID_R, t.Vendor_I, t.VendorType_I, t.IIVPONo_I, t.VPOTypeID_I, VPOID_I, t.VPOItemDtlID_I, " & _
            "   t.MaterialDs_I, t.MatCategory_I, t.Color_I, t.Size_I, t.VPOInputItemDTLID, " & _
            "   t.Process" & _
            " )p "
        ' ================================================================================================
        strBaseQry &= " Order by VPOID_R--, StockDt_R"

        dsTemp = MISReportFx.CommonFxn.GetData(strBaseQry)
        Return dsTemp.Tables(0).Select()
    End Function

    Private Function Stock_090_GetBaseQuery() As String
        Return "Select *, ISNULL((Select Sum(Isnull(chPO_I_R.AcceptedQty,0)) " & _
            "                   From ChallanPODtl chPO_I_R    " & _
            "                   Inner Join Challandtl ch_I_R On ch_I_R.pRowID = chPO_I_R.ChallanDtlID       " & _
            "                   Inner Join ChallanHdr chHdr_I_R On chHdr_I_R.pRowID = ch_I_R.ChallanHdrID" & _
            "                       And chHdr_I_R.NumVal1=0 And chHdr_I_R.TrxType='13' And chHdr_I_R.Status='70' " & _
            "                   Where chPO_I_R.VPOItemDtlID = p.VPOItemDtlID_I And chPO_I_R.recEnable = 1),0) As RecQty," & _
            "           ISNULL((Select Sum(Isnull(chPO_I_R.AcceptedQty,0)) " & _
            "                   From ChallanPODtl chPO_I_R    " & _
            "                   Inner Join Challandtl ch_I_R On ch_I_R.pRowID = chPO_I_R.ChallanDtlID       " & _
            "                   Inner Join ChallanHdr chHdr_I_R On chHdr_I_R.pRowID = ch_I_R.ChallanHdrID" & _
            "                       And chHdr_I_R.NumVal1=0 And chHdr_I_R.TrxType='11' And chHdr_I_R.Status='70' " & _
            "                   Where chPO_I_R.VPOItemDtlID = p.VPOItemDtlID_R And chPO_I_R.recEnable = 1),0) As RecQty_Supplier, " & _
            "           ISNULL((Select Sum(Isnull(chPO_I_R.AcceptedQty,0)) " & _
            "                   From ChallanPODtl chPO_I_R    " & _
            "                   Inner Join Challandtl ch_I_R On ch_I_R.pRowID = chPO_I_R.ChallanDtlID       " & _
            "                   Inner Join ChallanHdr chHdr_I_R On chHdr_I_R.pRowID = ch_I_R.ChallanHdrID" & _
            "                       And chHdr_I_R.NumVal1=0 And chHdr_I_R.TrxType='53' And chHdr_I_R.Status='70' " & _
            "                   Where chPO_I_R.VPOItemDtlID = p.VPOItemDtlID_I And chPO_I_R.recEnable = 1),0) As Returned_Qty " & _
            "   From (" & _
            "       Select t.Vendor_R, t.VendorType_R, t.IIVPONo_R, t.VPOTypeID_R, t.VPOID_R, t.VPOItemDtlID_R, t.MaterialDs_R, t.MatCategory_R, t.Color_R, t.Size_R, " & _
            "       t.ChallanPODtlID_R, Sum(t.AcceptedQty_R) As AcceptedQty_R, " & _
            "       t.Vendor_I, t.VendorType_I, t.IIVPONo_I, t.VPOTypeID_I, t.VPOID_I, " & _
            "       t.VPOItemDtlID_I, t.MaterialDs_I, t.MatCategory_I, t.Color_I, t.Size_I, " & _
            "       Sum(t.AcceptedQty_I) As AcceptedQty_I, t.Process, /*Sum(t.Returned_Qty) As Returned_Qty,*/ t.VPOInputItemDTLID" & _
            "       From ( " & _
            "           Select " & _
            "           Ven_R.DisplayName As Vendor_R, VendorType_R = (Case VPO_R.VPOTypeID When '01' Then 'Supplier' Else 'Processor' End), VPO_R.IIVPONo As IIVPONo_R, " & _
            "           VPO_R.VPOTypeID As VPOTypeID_R, VPO_R.pRowID As VPOID_R, dtl_R.pRowID As VPOItemDtlID_R, " & _
            "           ISNULL(Mst_R.ItemDescr,'') As MaterialDs_R, ISNULL(Mst_R.CategoryDs,'') As MatCategory_R, " & _
            "           ISNULL(Color_R.MainDescr,'') As Color_R, ISNULL(dtl_R.SizeID,'') As Size_R, chPO_R.AcceptedQty As AcceptedQty_R, chHdr_R.pRowID As ChallanHdrID_R, " & _
            "           chHdr_R.ChallanNo As ChallanNo_R, chHdr_R.StockDt As StockDt_R," & _
            "           /*IR.ChallanPODtlID_R,*/" & _
            "           ChallanPODtlID_R = (Case When VPO_R.VPOTypeID = '01' Then IR.ChallanPODtlID_R Else '' End), " & _
            " " & _
            "           Ven_I.DisplayName As Vendor_I, VendorType_I = (Case VPO_I.VPOTypeID When '11' Then 'Processor' Else 'Job Worker' End), VPO_I.IIVPONo As IIVPONo_I, " & _
            "           VPO_I.VPOTypeID As VPOTypeID_I, VPO_I.pRowID As VPOID_I, ISNULL(dtl_I.pRowID,'') As VPOItemDtlID_I, " & _
            "           ISNULL(Mst_I.ItemDescr,'') As MaterialDs_I, ISNULL(Mst_I.CategoryDs,'') As MatCategory_I, " & _
            "           ISNULL(Color_I.MainDescr,'') As Color_I, ISNULL(rm_I.Width,'') As Size_I, " & _
            "           chPO_I.Qty As AcceptedQty_I,chHdr_I.pRowID As ChallanHdrID_I, chHdr_I.ChallanNo As ChallanNo_I, " & _
            "           chHdr_R.StockDt As StockDt_I, ISNULL(chPO_I.VPOInputItemDTLID,'') As VPOInputItemDTLID," & _
            " " & _
            "           (Case When chHdr_I.TrxType = '24' Then Isnull(Activity.MainDescr,'') " & _
            "           Else ISNULL((Stuff((Select ',' + ISNULL(gmProc.MainDescr,'') From VPOItemProcess MProc " & _
            "               Left Join GenMst gmProc On gmProc.pGenRowID = MProc.ProcessID And gmProc.GenID = '045' And gmProc.numVal3 = 8 " & _
            "               Where MProc.VPOItemDtlID = dtl_I.pRowID And MProc.VPORawMatId = rm_I.pRowID" & _
            "               For xml path('')),1,1,'')),'') " & _
            "           End) As Process " & _
            " " & _
            "           /*ISNULL((Select SUM(Isnull(chPO_I_R.AcceptedQty,0))" & _
            "               From ChallanPODtl chPO_I_R " & _
            "               Inner Join Challandtl ch_I_R On ch_I_R.pRowID = chPO_I_R.ChallanDtlID" & _
            "               Inner Join ChallanHdr chHdr_I_R On chHdr_I_R.pRowID = ch_I_R.ChallanHdrID And chHdr_I_R.ChallanRefID = chHdr_I.pRowID And chHdr_I_R.NumVal1=0 And chHdr_I_R.TrxType='13' And chHdr_I_R.Status='70'" & _
            "               Where chPO_I_R.VPOItemDtlID = dtl_I.pRowID And chPO_I_R.recEnable = 1" & _
            "           ),0) As RecQty,*/" & _
            " " & _
            "           /*Isnull((Select Sum(Isnull(CPDTL.AcceptedQty,0)) From ChallanPODTL CPDTL " & _
            "               Inner Join ChallanDTL CDTL on CDTL.pRowID = CPDTL.ChallanDTLID " & _
            "               Inner Join ChallanHdr CHdr on CHdr.pRowID = CDTL.ChallanHdrID" & _
            "               Inner Join VPOItemDTL VDTL on VDTL.pRowID = CPDTL.VPOItemDTLID" & _
            "               Inner Join VPOHdr VPO on VPO.pRowID = VDTL.VPOHdrID And VPO.VPOTypeID = '11' " & _
            "               Where VDTL.pRowID = dtl_I.pRowID And CHdr.TrxType='53' And CHdr.Status='70' " & _
            "           ),0) As Returned_Qty*/" & _
            " " & _
            "           From ChallanIssueAgainstReceived IR" & _
            "           Inner Join ChallanPODtl chPO_R On chPO_R.pRowID = IR.ChallanPODtlID_R" & _
            "           Inner Join ChallanDtl ch_R On ch_R.pRowID = chPO_R.ChallanDtlID" & _
            "           Inner Join ChallanHdr chHdr_R On chHdr_R.pRowID = ch_R.ChallanHdrID And chHdr_R.NumVal1=0 And chHdr_R.Status='70'" & _
            "           Inner Join VPOItemDtl dtl_R On dtl_R.pRowID = chPO_R.VPOItemDtlID" & _
            "           Inner Join VwMaterialMst Mst_R on Mst_R.pRowID = dtl_R.ItemID" & _
            "           Inner Join VPOHdr VPO_R On VPO_R.pRowiD = dtl_R.VPOHdrID " & _
            "           Left JOIN AssoHeader Ven_R On Ven_R.pRowID = VPO_R.VendorID" & _
            "           Left Join GenMst Color_R On Color_R.pGenRowID = dtl_R.ColorID And Color_R.GenID='010'" & _
            "           Left Join GenMst Size_R On Size_R.pGenRowID = dtl_R.SizeID And Size_R.GenID='025'" & _
            " " & _
            "           Inner Join Challandtl ch_I On ch_I.pRowID = IR.ChallanDtlID_I" & _
            "           Inner Join ChallanHdr chHdr_I On chHdr_I.pRowID = ch_I.ChallanHdrID And chHdr_I.NumVal1=0 And chHdr_I.Status='70'" & _
            "           Inner Join ChallanPODtl chPO_I On chPO_I.ChallanDtlID = ch_I.pRowID" & _
            "           Left Join VPORawMaterial rm_I on rm_I.pRowID = chPO_I.VPOInputItemDTLID" & _
            "           Left Join VPOInputMaterialDtl VInp on VInp.pRowID = chPO_I.VPOInputItemDTLID" & _
            "           Left join VPOMRPRef Ref on Ref.pRowID = VInp.VPOMRPRefID " & _
            "           Left Join POMRPCOSTSheet CS on CS.pRowID = Ref.MRPCostSheetID " & _
            "           Left Join GenMst Activity on Activity.pGenRowID=CS.ComponentID And Activity.GenID = '045' And Activity.numVal3 = 3 " & _
            "           Inner Join VwMaterialMst Mst_I on Mst_I.pRowID = Case When chHdr_I.TrxType = '24' Then VInp.MaterialID Else rm_I.RMaterialID End " & _
            "           Left Join VPOItemDtl dtl_I On dtl_I.pRowID = rm_I.VPOItemDtlID And dtl_I.recEnable = 1" & _
            "           Inner Join VPOHdr VPO_I On VPO_I.pRowID = Case When chHdr_I.TrxType = '24' Then Ref.VPOHdrID Else dtl_I.VPOHdrID End " & _
            "           Left JOIN AssoHeader Ven_I On Ven_I.pRowID = VPO_I.VendorID" & _
            "           Left Join GenMst Color_I On Color_I.pGenRowID =Case When chHdr_I.TrxType = '24' Then Vinp.ColorID else dtl_I.ColorID End And Color_I.GenID='010'" & _
            "           Left Join GenMst Size_I On Size_I.pGenRowID = dtl_I.SizeID And Size_I.GenID='025'"
    End Function

    Private Function IsConditionApplied() As Boolean
        Return Trim(arrParamString(81)) <> "" OrElse Trim(arrParamString(82)) <> "" OrElse Trim(arrParamString(83)) <> "" OrElse Trim(arrParamString(84)) <> "" _
            OrElse Trim(arrParamString(60)) <> "" OrElse Trim(arrParamString(47)) <> "" OrElse Val(arrParamString(24)) > 0
    End Function
#End Region

#End Region

#Region " Support Functions "
    Private Function GetAnchorStringSTK078(ByVal ReplaceStringValue As String, Optional ByVal Detail As Boolean = False)
        Dim strAnchorString, strDrillParamInfo, strDrillParamText, strDrillFullText As String

        If MISReportFx.OpenMode > 5 Then Return ""

        ' ---- Initialize Values for Drill ----------------------------------------
        strDrillParamInfo = "" : strDrillParamText = "" : strDrillFullText = ""
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") _
            & "0~" & IIf(InStr("__STK079__STK083__STK084__STK087__STK089__", MISReportFx.RepID), "STK079", "STK078") & "" & "|23~" & IIf(Detail, 1, 0) & "|26~0"
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & "7" & Chr(34) & ", " _
             & Chr(34) & IIf(InStr("__STK079__STK083__STK084__STK087__STK089__", MISReportFx.RepID), "STK079", "STK078") & Chr(34) & ", " _
             & Chr(34) & IIf(InStr("__STK079__STK083__STK084__STK087__STK089__", MISReportFx.RepID), "302079000", "302078000") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamInfo, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillFullText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Chr(34) & ")'>"
        ' -------------------------------------------------------------------------

        Return strAnchorString
    End Function
    Private Function BuildSelectionCriteriaMIS() As String
        Dim strSelCriteria As String

        strSelCriteria = MISReportFx.SelectionCriteriaFullText
        If Trim(MISReportFx.URepID) <> "" And Trim(MISReportFx.ReportFooter) <> "" Then
            strSelCriteria = MISReportFx.ReportFooter
        End If

        ' --- Handling Special Criteria, if any ------------------------
        If Trim(MISReportFx.URepID) = "" Then

        End If
        ' --------------------------------------------------------------
        If InStr("--6--8--10--", "-" & Format(Val(MISReportFx.OpenMode), "0") & "-") < 1 Then
            strSelCriteria = "<p class='question'>" & strSelCriteria & "</p>"
        End If

        Return strSelCriteria
    End Function
#End Region

End Class
