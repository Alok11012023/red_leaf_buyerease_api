Imports Microsoft.VisualBasic
Imports System.DataType
Imports System.Web.Mail
Imports System.Web
Imports System.Web.Configuration

Public Class SKUYearlyStatementV2
    Private MISReportFx As MISReports
    Private ds As DataSet
    Private dtTemp, dtBal As DataTable

    Private strJoinON, strValueFormat, strDateFormat, strAddOnWhere, arrParamString(), arrMoreParamInfo(), strXCaption(2), strXValue(2), strXValueIDs(2), strXValueIdx(2), strXValueSelIdx(2), strRowDataString, strColumnCaptionForValue, strYValueDivisor, startDate, endDate As String
    Private intReportLevel As Int16
    Private StartDt, EndDt As DateTime

    Public Sub New(ByVal objMISRep As MISReports)
        MISReportFx = objMISRep

        ' ---- Selection Criteria ------------------------------------
        arrParamString = MISReportFx.SelectionCriteria.Split("|")
        If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)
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
        startDate = arrParamString(2)
        endDate = arrParamString(3)

        StartDt = ConvertToDate(arrParamString(2), "-")
        EndDt = ConvertToDate(arrParamString(3), "-")

        strYValueDivisor = "1"
        ' -- Set Row Data --------------------------------------------------
        strJoinON = SetRowData()
        ' ------------------------------------------------------------------

        ' -- Set Additional Filter Criteria --------------------------------
        strAddOnWhere = GetAdditionalCriteria()
        ' ------------------------------------------------------------------
    End Sub

    Public Sub GenerateMISReport()
        Dim strQry As String
        ' -- Execute Query ----------------------------------------------
        strQry = GenerateQuery()
        Try
            ds = MISReportFx.CommonFxn.GetData(strQry)
            dtTemp = ds.Tables(0)
            dtBal = ds.Tables(1)

        Catch ex As Exception
            MISReportFx.Status = MISReports.enumStatus.ErrorInProcessing
            MISReportFx.ProcessMessage = ex.Message
            Exit Sub
        End Try

        If dtTemp.Rows.Count < 1 AndAlso dtBal.Rows.Count < 1 Then
            MISReportFx.Status = MISReports.enumStatus.NoData
            Exit Sub
        End If
        ' ---------------------------------------------------------------

        ' -- Generate XML -----------------------------------------------
        If MISReportFx.OpenMode = 10 Then
            MISReportFx.MakeFileXML(MISReportFx.OpenMode, dtTemp)
            MISReportFx.Status = MISReports.enumStatus.Completed
            Exit Sub
        End If
        ' ---------------------------------------------------------------

        ' -- Generate Report --------------------------------------------
        GenerateReport(MISReportFx.OpenMode)
        ' ---------------------------------------------------------------

        ' -- Build Selection Criteria String -------------------------------
        strQry = BuildSelectionCriteriaMIS()
        MISReportFx.PutValue(MISReportFx.OpenMode, strQry)
        ' ------------------------------------------------------------------
    End Sub

    Private Sub GenerateReport(ByVal intMode As Integer)
        Dim i, j, k As Integer
        Dim strDrillAnchor, strAnchor, strDateFormat, strLastVal As String
        Dim dblShipOrder, dblCancelledOrder, dblTotalSKU, dblEarlierOrder, dblShipEarlier, dblShipEarlierC As Double
        Dim dblShipOrderC, dblCancelledOrderC, dblTotalSKUC, dblEarlierOrderC As Double
        Dim dblCancelledEarlier, dblCancelledEarlierC, dblBalance, dblBalanceC, dblBalanceEarlier, dblBalanceEarlierC As Double
        Dim dblSKURec, dblSKURecC As Double
        Dim dblGShipEarlier, dblGShipOrder, dblGRecOrder, dblGCancelledEarlier, dblGCancelledOrder As Double
        Dim dblGShipEarlierC, dblGShipOrderC, dblGRecOrderC, dblGCancelledEarlierC, dblGCancelledOrderC As Double
        Dim tmpEndDt, tmpDt As DateTime
        '----------------------------------------------------------

        FormatReportColumn(intMode)

        strDateFormat = "yyyy-MM-dd"

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 AndAlso dtBal.Rows.Count < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='7' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------


        i = 0
        While StartDt < EndDt     ' Detail Loop

            tmpEndDt = StartDt.AddYears(1)

            ' ----- SKU In Hand at the begining ----------
            ' Value
            dblEarlierOrder = 0
            dblEarlierOrder += Converts.ToDouble(dtTemp.Compute("Sum(ShippedValue)", "PODt < '" & StartDt.ToString(strDateFormat) & "' And ShippedDt IS NULL"))
            dblEarlierOrder += Converts.ToDouble(dtBal.Compute("Sum(BalanceValue)", "PODt < '" & StartDt.ToString(strDateFormat) & "' And (CancelledDt IS NULL Or CancelledDt >= '" & StartDt.ToString(strDateFormat) & "')"))

            ' Get Distinct Item Count
            strLastVal = ""
            k = 0

            For j = 0 To dtTemp.Rows.Count - 1
                tmpDt = Convert.ToDateTime(dtTemp.Rows(j)("PODt"))
                If tmpDt < StartDt AndAlso Not IsDBNull(dtTemp.Rows(j)("ShippedDt")) AndAlso Convert.ToDateTime(dtTemp.Rows(j)("ShippedDt")) >= StartDt Then
                    dblEarlierOrder += Converts.ToDouble(dtTemp.Rows(j)("ShippedValue"))
                    If strLastVal <> dtTemp.Rows(j)("POItemHdrID") Then
                        k += 1
                    End If
                    strLastVal = dtTemp.Rows(j)("POItemHdrID")
                End If
            Next

            ' Count
            dblEarlierOrderC = k
            dblEarlierOrderC += dtTemp.Select("PODt < '" & StartDt.ToString(strDateFormat) & "' And ShippedDt IS NULL").Length
            dblEarlierOrderC += dtBal.Select("PODt < '" & StartDt.ToString(strDateFormat) & "' And (CancelledDt IS NULL Or CancelledDt >= '" & StartDt.ToString(strDateFormat) & "')").Length
            ' -----------------------------------------------

            'If i > 0 Then
            '    dblEarlierOrder = dblBalanceEarlier + dblBalance
            '    dblEarlierOrderC = dblBalanceEarlierC + dblBalanceC
            'End If

            ' ----- SKU Received During the Period ----------
            dblSKURec = 0
            'dblSKURec += Converts.ToDouble(dtTemp.Compute("Sum(ShippedValue)", "PODt >= '" & StartDt.ToString(strDateFormat) & "' And PODt < '" & tmpEndDt.ToString(strDateFormat) & "' And ShippedDt IS NULL"))
            dblSKURec += Converts.ToDouble(dtBal.Compute("Sum(BalanceValue)", "PODt >= '" & StartDt.ToString(strDateFormat) & "' And PODt < '" & tmpEndDt.ToString(strDateFormat) & "'"))

            ' Get Distinct Item Count
            strLastVal = ""
            k = 0
            For j = 0 To dtTemp.Rows.Count - 1
                tmpDt = Convert.ToDateTime(dtTemp.Rows(j)("PODt"))
                If tmpDt >= StartDt AndAlso tmpDt < tmpEndDt Then
                    'dblSKURec += Converts.ToDouble(dtTemp.Rows(j)("ShippedValue"))
                    If strLastVal <> dtTemp.Rows(j)("POItemHdrID") Then
                        k += 1
                        dblSKURec += Converts.ToDouble(dtTemp.Rows(j)("ShipVal"))
                    End If
                    strLastVal = dtTemp.Rows(j)("POItemHdrID")
                End If
            Next

            dblSKURecC = k
            'dblSKURecC += dtTemp.Select("PODt >= '" & StartDt.ToString(strDateFormat) & "' And PODt < '" & tmpEndDt.ToString(strDateFormat) & "' And ShippedDt IS NULL").Length
            dblSKURecC += dtBal.Select("PODt >= '" & StartDt.ToString(strDateFormat) & "' And PODt < '" & tmpEndDt.ToString(strDateFormat) & "' And (CancelledDt >= '" & StartDt.ToString(strDateFormat) & "' Or CancelledDt IS NULL)").Length

            dblGRecOrder += dblSKURec
            dblGRecOrderC += dblSKURecC
            ' -----------------------------------------------

            ' ----- Total Received --------------------------
            dblTotalSKU = dblEarlierOrder + dblSKURec
            dblTotalSKUC = dblEarlierOrderC + dblSKURecC
            ' -----------------------------------------------


            ' ----- Shipped (Received Earlier) --------------
            dblShipEarlier = 0
            'dblShipEarlier = Converts.ToDouble(dtTemp.Compute("Sum(ShippedValue)", "PODt < '" & StartDt.ToString(strDateFormat) & "' And ShippedDt >= '" & StartDt.ToString(strDateFormat) & "' And ShippedDt < '" & tmpEndDt.ToString(strDateFormat) & "'"))

            ' Get Distinct Item Count
            strLastVal = ""
            k = 0
            For j = 0 To dtTemp.Rows.Count - 1
                If IsDBNull(dtTemp.Rows(j)("ShippedDt")) Then Continue For
                tmpDt = Convert.ToDateTime(dtTemp.Rows(j)("ShippedDt"))
                If Convert.ToDateTime(dtTemp.Rows(j)("PODt")) < StartDt AndAlso tmpDt >= StartDt AndAlso tmpDt < tmpEndDt Then
                    dblShipEarlier += Converts.ToDouble(dtTemp.Rows(j)("ShippedValue"))
                    If strLastVal <> dtTemp.Rows(j)("POItemHdrID") Then
                        k += 1
                    End If
                    strLastVal = dtTemp.Rows(j)("POItemHdrID")
                End If
            Next
            dblShipEarlierC = k

            dblGShipEarlier += dblShipEarlier
            dblGShipEarlierC += dblShipEarlierC
            ' -----------------------------------------------


            ' ----- Shipped (Received During the Period) ----
            dblShipOrder = 0
            'dblShipOrder = Converts.ToDouble(dtTemp.Compute("Sum(ShippedValue)", "PODt < '" & tmpEndDt.ToString(strDateFormat) & "' And PODt >= '" & StartDt.ToString(strDateFormat) & "' And ShippedDt >= '" & StartDt.ToString(strDateFormat) & "' And ShippedDt < '" & tmpEndDt.ToString(strDateFormat) & "'"))

            ' Get Distinct Item Count
            strLastVal = ""
            k = 0
            For j = 0 To dtTemp.Rows.Count - 1
                If IsDBNull(dtTemp.Rows(j)("ShippedDt")) Then Continue For
                tmpDt = Convert.ToDateTime(dtTemp.Rows(j)("ShippedDt"))
                If Convert.ToDateTime(dtTemp.Rows(j)("PODt")) < tmpEndDt AndAlso Convert.ToDateTime(dtTemp.Rows(j)("PODt")) >= StartDt AndAlso tmpDt >= StartDt AndAlso tmpDt < tmpEndDt Then
                    dblShipOrder += Converts.ToDouble(dtTemp.Rows(j)("ShippedValue"))
                    If strLastVal <> dtTemp.Rows(j)("POItemHdrID") Then
                        k += 1
                    End If
                    strLastVal = dtTemp.Rows(j)("POItemHdrID")
                End If
            Next
            dblShipOrderC = k

            dblGShipOrder += dblShipOrder
            dblGShipOrderC += dblShipOrderC
            ' -----------------------------------------------


            ' ----- Cancelled (Received Earlier) ------------
            dblCancelledEarlier = Converts.ToDouble(dtBal.Compute("Sum(BalanceValue)", "PODt < '" & StartDt.ToString(strDateFormat) & "' And CancelledDt >= '" & StartDt.ToString(strDateFormat) & "' And CancelledDt < '" & tmpEndDt.ToString(strDateFormat) & "' And CancelledDt IS NOT NULL"))
            dblCancelledEarlierC = dtBal.Select("PODt < '" & StartDt.ToString(strDateFormat) & "' And CancelledDt >= '" & StartDt.ToString(strDateFormat) & "' And CancelledDt < '" & tmpEndDt.ToString(strDateFormat) & "' And CancelledDt IS NOT NULL").Length

            dblGCancelledEarlier += dblCancelledEarlier
            dblGCancelledEarlierC += dblCancelledEarlierC
            ' -----------------------------------------------

            ' ----- Cancelled (Received During the Period) --
            dblCancelledOrder = Converts.ToDouble(dtBal.Compute("Sum(BalanceValue)", "PODt >= '" & StartDt.ToString(strDateFormat) & "' And PODt < '" & tmpEndDt.ToString(strDateFormat) & "' And CancelledDt >= '" & StartDt.ToString(strDateFormat) & "' And CancelledDt < '" & tmpEndDt.ToString(strDateFormat) & "' And CancelledDt IS NOT NULL"))
            dblCancelledOrderC = dtBal.Select("PODt >= '" & StartDt.ToString(strDateFormat) & "' And PODt < '" & tmpEndDt.ToString(strDateFormat) & "' And CancelledDt >= '" & StartDt.ToString(strDateFormat) & "' And CancelledDt < '" & tmpEndDt.ToString(strDateFormat) & "' And CancelledDt IS NOT NULL").Length

            dblGCancelledOrder += dblCancelledOrder
            dblGCancelledOrderC += dblCancelledOrderC
            ' -----------------------------------------------

            ' ----- Balance (Received Earlier) --------------
            dblBalanceEarlier = dblEarlierOrder - dblShipEarlier - dblCancelledEarlier
            dblBalanceEarlierC = dblEarlierOrderC - dblShipEarlierC - dblCancelledEarlierC
            ' -----------------------------------------------

            ' ----- Balance (Received During the Period) ----
            dblBalance = dblSKURec - dblShipOrder - dblCancelledOrder
            dblBalanceC = dblSKURecC - dblShipOrderC - dblCancelledOrderC
            ' -----------------------------------------------


            ' ===== Print Values ============================
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")

            ' Particular
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' colspan='3' nowrap align=right valign='top' class='" & IIf(i > 0, "BorderTop", "BorderTopSilver") & " BorderRight questions'>" & StartDt.ToString("yyyy") & " - " & tmpEndDt.ToString("yyyy") & "</a></td>")


            ' Earlier Orders
            strAnchor = GetAnchorString("25~0", True, StartDt, tmpEndDt)
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(i > 0, "BorderTop", "BorderTopSilver") & " BorderRight questions'>" & strAnchor & IIf(dblEarlierOrderC > 0, Format(dblEarlierOrderC, "0"), "") & "</a></td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(i > 0, "BorderTop", "BorderTopSilver") & " BorderRight questions'>" & strAnchor & IIf(dblEarlierOrder > 0, Format(dblEarlierOrder, strValueFormat), "") & "</a></td>")

            ' Received Orders
            strAnchor = GetAnchorString("25~1", True, StartDt, tmpEndDt)
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(i > 0, "BorderTop", "BorderTopSilver") & " BorderRight questions'>" & strAnchor & IIf(dblSKURecC > 0, Format(dblSKURecC, "0"), "") & "</a></td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(i > 0, "BorderTop", "BorderTopSilver") & " BorderRight questions'>" & strAnchor & IIf(dblSKURec > 0, Format(dblSKURec, strValueFormat), "") & "</a></td>")

            ' Total Orders
            strAnchor = ""
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(i > 0, "BorderTop", "BorderTopSilver") & " BorderRight questions'>" & strAnchor & IIf(dblTotalSKUC > 0, Format(dblTotalSKUC, "0"), "") & "</a></td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(i > 0, "BorderTop", "BorderTopSilver") & " BorderRight questions'>" & strAnchor & IIf(dblTotalSKU > 0, Format(dblTotalSKU, strValueFormat), "") & "</a></td>")

            ' SKU Shipped during the period but received before the period
            strAnchor = GetAnchorString("25~2", True, StartDt, tmpEndDt)
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(i > 0, "BorderTop", "BorderTopSilver") & " BorderRight questions'>" & strAnchor & IIf(dblShipEarlierC > 0, Format(dblShipEarlierC, "0"), "") & "</a></td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(i > 0, "BorderTop", "BorderTopSilver") & " BorderRight questions'>" & strAnchor & IIf(dblShipEarlier > 0, Format(dblShipEarlier, strValueFormat), "") & "</a></td>")

            ' SKU Shipped during the period And also received during the period
            strAnchor = GetAnchorString("25~3", True, StartDt, tmpEndDt)
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(i > 0, "BorderTop", "BorderTopSilver") & " BorderRight questions'>" & strAnchor & IIf(dblShipOrderC > 0, Format(dblShipOrderC, "0"), "") & "</a></td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(i > 0, "BorderTop", "BorderTopSilver") & " BorderRight questions'>" & strAnchor & IIf(dblShipOrder > 0, Format(dblShipOrder, strValueFormat), "") & "</a></td>")

            ' SKU Cancelled during the period but received before the period
            strAnchor = GetAnchorString("25~4", True, StartDt, tmpEndDt)
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(i > 0, "BorderTop", "BorderTopSilver") & " BorderRight questions'>" & strAnchor & IIf(dblCancelledEarlierC > 0, Format(dblCancelledEarlierC, "0"), "") & "</a></td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(i > 0, "BorderTop", "BorderTopSilver") & " BorderRight questions'>" & strAnchor & IIf(dblCancelledEarlier > 0, Format(dblCancelledEarlier, strValueFormat), "") & "</a></td>")

            ' SKU Cancelled during the period And also received during the period
            strAnchor = GetAnchorString("25~5", True, StartDt, tmpEndDt)
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(i > 0, "BorderTop", "BorderTopSilver") & " BorderRight questions'>" & strAnchor & IIf(dblCancelledOrderC > 0, Format(dblCancelledOrderC, "0"), "") & "</a></td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(i > 0, "BorderTop", "BorderTopSilver") & " BorderRight questions'>" & strAnchor & IIf(dblCancelledOrder > 0, Format(dblCancelledOrder, strValueFormat), "") & "</a></td>")

            ' Balance Earlier Period
            strAnchor = GetAnchorString("25~6", True, StartDt, tmpEndDt)
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(i > 0, "BorderTop", "BorderTopSilver") & " BorderRight questions'>" & strAnchor & IIf(dblBalanceEarlierC > 0, Format(dblBalanceEarlierC, "0"), "") & "</a></td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(i > 0, "BorderTop", "BorderTopSilver") & " BorderRight questions'>" & strAnchor & IIf(dblBalanceEarlier > 0, Format(dblBalanceEarlier, strValueFormat), "") & "</a></td>")

            ' Balance During the Period
            strAnchor = GetAnchorString("25~7", True, StartDt, tmpEndDt)
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(i > 0, "BorderTop", "BorderTopSilver") & " BorderRight questions'>" & strAnchor & IIf(dblBalanceC > 0, Format(dblBalanceC, "0"), "") & "</a></td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(i > 0, "BorderTop", "BorderTopSilver") & " BorderRight questions'>" & strAnchor & IIf(dblBalance > 0, Format(dblBalance, strValueFormat), "") & "</a></td>")

            ' Total Balance During + Earlier
            strAnchor = GetAnchorString("25~8", True, StartDt, tmpEndDt)
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(i > 0, "BorderTop", "BorderTopSilver") & " BorderRight questions'>" & strAnchor & IIf(dblBalanceC + dblBalanceEarlierC > 0, Format(dblBalanceC + dblBalanceEarlierC, "0"), "") & "</a></td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(i > 0, "BorderTop", "BorderTopSilver") & " BorderRight questions'>" & strAnchor & IIf(dblBalance + dblBalanceEarlier > 0, Format(dblBalance + dblBalanceEarlier, strValueFormat), "") & "</a></td>")

            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

            StartDt = StartDt.AddYears(1)
            i += 1
        End While       ' Detail Loop


        ' ---- Print Summary - Grand Totals ---------------------------------------
        strDrillAnchor = GetAnchorString("", False)
        strValueFormat = "#,##,###;(#,##,###)"
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' align='left' valign='middle' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>" & strDrillAnchor & "Total</a>&nbsp;</td>")

        ' Earlier Orders
        'strAnchor = GetAnchorString("21~0|24~1|" & strGroupString, True, "", endDate)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td class='BorderTopSilver BorderBottomSilver BorderRightSilver questions'></td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td class='BorderTopSilver BorderBottomSilver BorderRightSilver questions'></td>")

        ' Received Orders
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='middle' class='BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>" & strAnchor & IIf(dblGRecOrderC > 0, Format(dblGRecOrderC, "0"), "") & "</a></td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='middle' class='BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>" & strAnchor & IIf(dblGRecOrder > 0, Format(dblGRecOrder, strValueFormat), "") & "</a></td>")

        ' Total Orders
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td class='BorderTopSilver BorderBottomSilver BorderRightSilver questions'></td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td class='BorderTopSilver BorderBottomSilver BorderRightSilver questions'></td>")

        ' SKU Shipped during the period but received before the period
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='middle' class='BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>" & strAnchor & IIf(dblGShipEarlierC > 0, Format(dblGShipEarlierC, "0"), "") & "</a></td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='middle' class='BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>" & strAnchor & IIf(dblGShipEarlier > 0, Format(dblGShipEarlier, strValueFormat), "") & "</a></td>")

        ' SKU Shipped during the period And also received during the period
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='middle' class='BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>" & strAnchor & IIf(dblGShipOrderC > 0, Format(dblGShipOrderC, "0"), "") & "</a></td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='middle' class='BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>" & strAnchor & IIf(dblGShipOrder > 0, Format(dblGShipOrder, strValueFormat), "") & "</a></td>")

        ' SKU Cancelled during the period but received before the period
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='middle' class='BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>" & strAnchor & IIf(dblGCancelledEarlierC > 0, Format(dblGCancelledEarlierC, "0"), "") & "</a></td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='middle' class='BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>" & strAnchor & IIf(dblGCancelledEarlier > 0, Format(dblGCancelledEarlier, strValueFormat), "") & "</a></td>")

        ' SKU Cancelled during the period And also received during the period
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='middle' class='BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>" & strAnchor & IIf(dblGCancelledOrderC > 0, Format(dblGCancelledOrderC, "0"), "") & "</a></td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='middle' class='BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>" & strAnchor & IIf(dblGCancelledOrder > 0, Format(dblGCancelledOrder, strValueFormat), "") & "</a></td>")

        ' Balance Earlier Period
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td class='BorderTopSilver BorderBottomSilver BorderBottomSilver BorderRightSilver questions'></td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td class='BorderTopSilver BorderBottomSilver BorderBottomSilver BorderRightSilver questions'></td>")

        ' Balance During the Period
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td class='BorderTopSilver BorderBottomSilver BorderBottomSilver BorderRightSilver questions'></td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td class='BorderTopSilver BorderBottomSilver BorderBottomSilver BorderRightSilver questions'></td>")

        ' Total Balance During + Earlier
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td class='BorderTopSilver BorderBottomSilver BorderRightSilver questions'></td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td class='BorderTopSilver BorderBottomSilver BorderRightSilver questions'></td>")

        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr></table><br /><br /><br />")
        ' -------------------------------------------------------------------------

    End Sub

    Public Sub FormatReportColumn(ByVal intMode As Integer)
        Dim strColumnHeading As String
        strColumnHeading = ""

        If Val(arrParamString(25)) = 1 Then
            strColumnHeading = "Month"
            strDateFormat = "MMM-yyyy"
        ElseIf Val(arrParamString(25)) = 2 Then
            strColumnHeading = "Quarter"
            strDateFormat = "MMM-yyyy"
        ElseIf Val(arrParamString(25)) = 3 Then
            strColumnHeading = "Week"
            strDateFormat = "dd-MMM-yyyy"
        Else
            strColumnHeading = "Year"
            strDateFormat = "yyyy"
        End If

        MISReportFx.PutValue(intMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td rowspan='3' colspan='3' width='8%' align=center valign=middle class='silver BorderLeftSilver BorderTopSilver BorderRightSilver questions Bold'>" & strColumnHeading & "</td>")
        MISReportFx.PutValue(intMode, "<td width='92%' colspan='20' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>&nbsp;" & strColumnCaptionForValue & "&nbsp;</td>")
        MISReportFx.PutValue(intMode, "</tr>")

        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td colspan='2' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>SKU in hand at the begining of the period</td>")
        MISReportFx.PutValue(intMode, "<td colspan='2' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>SKU received during the period</td>")
        MISReportFx.PutValue(intMode, "<td colspan='2' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Total<br />SKU</td>")
        MISReportFx.PutValue(intMode, "<td colspan='2' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>SKU Shipped begining of the period</td>")
        MISReportFx.PutValue(intMode, "<td colspan='2' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>SKU Shipped during the period</td>")
        MISReportFx.PutValue(intMode, "<td colspan='2' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>SKU Cancelled begining of the period</td>")
        MISReportFx.PutValue(intMode, "<td colspan='2' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>SKU Cancelled during the period</td>")
        MISReportFx.PutValue(intMode, "<td colspan='2' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Balance of SKU in hand at the begining of the period</td>")
        MISReportFx.PutValue(intMode, "<td colspan='2' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Balance of SKU received during the period</td>")
        MISReportFx.PutValue(intMode, "<td colspan='2' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Total SKU in hand at the end of the period</td>")
        MISReportFx.PutValue(intMode, "</tr>")

        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td width='4%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Count</td>")
        MISReportFx.PutValue(intMode, "<td width='6%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Value</td>")
        MISReportFx.PutValue(intMode, "<td width='4%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Count</td>")
        MISReportFx.PutValue(intMode, "<td width='6%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Value</td>")
        MISReportFx.PutValue(intMode, "<td width='4%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Count</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Value</td>")
        MISReportFx.PutValue(intMode, "<td width='4%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Count</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Value</td>")
        MISReportFx.PutValue(intMode, "<td width='4%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Count</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Value</td>")
        MISReportFx.PutValue(intMode, "<td width='4%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Count</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Value</td>")
        MISReportFx.PutValue(intMode, "<td width='4%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Count</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Value</td>")
        MISReportFx.PutValue(intMode, "<td width='4%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Count</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Value</td>")
        MISReportFx.PutValue(intMode, "<td width='4%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Count</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Value</td>")
        MISReportFx.PutValue(intMode, "<td width='4%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Count</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Value</td>")
        MISReportFx.PutValue(intMode, "</tr>")
    End Sub

    Private Function GetAnchorString(ByVal ReplaceStringValue As String, Optional ByVal Periodic As Boolean = True, Optional ByVal StartDate As DateTime = Nothing, Optional ByVal EndDate As DateTime = Nothing) As String
        Dim strAnchorString, strDrillParamInfo, strDrillParamText, strDrillFullText As String

        If MISReportFx.OpenMode > 5 Then Return ""

        ' ---- Initialize Values for Drill ----------------------------------------
        strDrillParamInfo = "" : strDrillParamText = "" : strDrillFullText = ""
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        If Not Periodic Then
            If Val(strXValueIdx(0)) < 1 And Val(strXValueIdx(1)) < 1 Then
                ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") _
                    & "33~95|34~$$NEXTLEVEL$$"
            ElseIf Val(strXValueIdx(0)) < 1 Then
                ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") _
                    & "33~95|34~" & strXValueIdx(2) & "|35~$$NEXTLEVEL$$"
            Else
                Return ""
            End If
        End If

        If Not IsNothing(StartDate) AndAlso StartDate.Year > 1 Then
            ReplaceStringValue &= "|2~" & StartDate.ToString("dd-MM-yyyy")
        Else : ReplaceStringValue &= "|2~" & Me.startDate
        End If
        If Not IsNothing(EndDate) AndAlso EndDate.Year > 1 Then
            ReplaceStringValue &= "|3~" & EndDate.ToString("dd-MM-yyyy")
        Else : ReplaceStringValue &= "|3~" & Me.endDate
        End If

        'If Periodic Then
        '    ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") & "0~MIS098|21~|22~|23~|24~1|25~1|26~0|27~0|28~|29~|30~" & Val(arrParamString(26)) & "|33~1"
        '    ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") & "38~0"
        'End If
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & IIf(Periodic, "7", "0") & Chr(34) & ", " _
             & Chr(34) & "MIS098" & Chr(34) & ", " _
             & Chr(34) & IIf(Periodic, "402013000", "402015000") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamInfo, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillFullText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strRowDataString, "#", "%23"), "&", "%26") & Chr(34) & ")'>"
        ' -------------------------------------------------------------------------

        Return strAnchorString
    End Function

#Region " Generate Query "
    Public Function GenerateQuery() As String
        Dim strQry, strShipQry, strBalQry, strRepCurrSymbol, sWhere, sDateField, sDate1, sDate2, strShippedDt, strIgnoreDt As String
        Dim iShippedOn = Val(arrParamString(27))
        strQry = "" : sWhere = ""

        strShippedDt = "ISNULL(" & MISReportFx.GetDateField(2, iShippedOn) & ",'2099-01-01')"

        strIgnoreDt = MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(1), MISReportFx.DateFormat)
        sDate1 = MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat)
        sDate2 = MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat)

        ' ============== Fetch Data ======================================================================
        MISReportFx.ProcessMessage = "Retrieving Data.."

        ' -- Date Range -------------------------------------------------
        Select Case Val(arrParamString(24))
            Case 0 : sDateField = "POHdr.recAddDt"
            Case 1 : sDateField = "ISNULL(POHdr.BuyerPODt, ISNULL(POHdr.ReciptDate, POHdr.recDt))"
            Case 3 : sDateField = "POHdr.BuyerPODt"
            Case Else : sDateField = "POHdr.recAddDt"
        End Select

        ' -- If Cell Data is Value -----------------------------------------
        If Val(arrParamString(30)) <= 5 Then
            strValueFormat = "##,##0;(##,###)"
            If Val(arrParamString(30)) = 2 Then
                strRepCurrSymbol = Trim(MISReportFx.CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name))
            Else
                strRepCurrSymbol = Trim(MISReportFx.CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name))
            End If
            strColumnCaptionForValue &= "Value in " & strRepCurrSymbol

            strYValueDivisor = IIf(Val(arrParamString(30)) = 2, "ISNULL(gdCurr.ConvINR,1)", "ISNULL(gdCurr.ConvUS,1)")

            ' -- Currency Conversion -------------------------------------------
            strJoinON &= "Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'') " & vbNewLine & _
                " 	    And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & vbNewLine & _
                " 			Where gdCurr1.GenRowID = gdCurr.GenRowID " & vbNewLine & _
                "               And " & IIf(Val(arrParamString(30)) = 2, "gdCurr.ConvINR", "gdCurr.ConvUS") & " > 0 " & vbNewLine & _
                "               And gdCurr1.ConvDate <= ##Date## " & vbNewLine & _
                "           Order by ConvDate Desc) " & vbNewLine
            ' ------------------------------------------------------------------
        End If

        strShipQry = "SELECT t.PODt, t.ShippedDt, ISNULL(t.ShippedValue,0) As ShippedValue, t.POItemHdrID, t.ShipVal FROM " & vbNewLine & _
            "    (  " & vbNewLine & _
            "       SELECT POIH.pRowID AS POItemHdrID, " & sDateField & " AS PODt, " & strShippedDt & " AS ShippedDt, " & vbNewLine & _
            "       ISNULL(iDtl.ShippedQty * ISNULL(iDtl.AvgPrice,iDtl.NetPrice), 0) * (Case When ISNULL(iHdr.InvValueForMIS,0) > 0 And iHdr.vGoodsValue > 0 Then iHdr.vInvoiceValue / iHdr.vGoodsValue Else 1 End) * " & strYValueDivisor & " AS ShippedValue," & vbNewLine & _
            "       POIH.ShippedValue * " & strYValueDivisor & " As ShipVal " & vbNewLine & _
            "       FROM POHdr" & vbNewLine & _
            "       INNER JOIN POItemHdr POIH ON POIH.POID = POHdr.pRowID " & vbNewLine & _
            "       LEFT JOIN InvoicePoDtl iDtl ON iDtl.POItemHdrID = POIH.pRowID " & vbNewLine & _
            "       LEFT JOIN InvoiceHdr iHdr ON iHdr.pRowID = iDtl.InvHdrID" & vbNewLine

        If iShippedOn = 6 Then
            strShipQry &= " Left JOIN " & vbNewLine & _
                " (" & vbNewLine & _
                "    SELECT DnDtl.InvHdrID, MIN(DnHdr.DNDt) AS DnDt" & vbNewLine & _
                "    FROM DNDtl " & vbNewLine & _
                "    LEFT JOIN DNHdr ON DnHdr.pRowID = DnDtl.DNHdrID " & vbNewLine & _
                "    GROUP BY DnDtl.InvHdrID" & vbNewLine & _
                " ) DnHdr ON DnHdr.InvHdrID = iHdr.pRowID" & vbNewLine
        End If
        strShipQry &= "       " & IIf(iShippedOn < 2, "Left Join VesselAWBDtl iAwb ON iAwb.pRowID = iHdr.AWBNo ", " ") & vbNewLine & _
            "       " & IIf(iShippedOn < 2, "Left Join VesselHeader vsl ON vsl.pRowID = iAwb.VesselHdrID ", " ") & vbNewLine & _
            "       " & Replace(strJoinON, "##Date##", "POIH.ShipDt") & vbNewLine & _
            "       Where 1 = 1 And iHdr.Status <> 50 And iHdr.Status = 20 " & vbNewLine & _
            "       " & strAddOnWhere & vbNewLine & _
            "   )t" & vbNewLine & _
            "   WHERE 1 = 1 " & vbNewLine & _
            "   AND t.PODt > " & strIgnoreDt & "" & vbNewLine & _
            "   /*AND (t.ShippedDt IS NULL Or t.ShippedDt >= " & sDate1 & ")*/" & vbNewLine & _
            "   AND t.ShippedDt > t.PODt" & vbNewLine & _
            "   AND t.ShippedValue > 0 " & vbNewLine & _
            "   ORDER BY POItemHdrID" & vbNewLine

        strBalQry = "SELECT Distinct t.PODt, ISNULL(t.BalanceValue,0) As BalanceValue, t.POItemHdrID, t.CancelledDt FROM " & vbNewLine & _
            "    (  " & vbNewLine & _
            "       SELECT POIH.pRowID AS POItemHdrID, " & sDateField & " AS PODt, " & vbNewLine & _
            "       (POIH.Qty - POIH.shippedQty) * ISNULL(POIH.AvgPrice, POIH.Price) * " & strYValueDivisor & " AS BalanceValue," & vbNewLine & _
            "       ISNULL(POItemModLog.recDt,POModLog.recDt) AS CancelledDt " & vbNewLine & _
            "       FROM POHdr" & vbNewLine & _
            "       INNER JOIN POItemHdr POIH ON POIH.POID = POHdr.pRowID " & vbNewLine & _
            "       " & Replace(strJoinON, "##Date##", "ISNULL(POIH.ExtendedDt, POIH.ConfirmDelDt)") & vbNewLine & _
            "       LEFT JOIN " & vbNewLine & _
            "       (" & vbNewLine & _
            "           SELECT t.Rank, CASE WHEN CONVERT(SMALLINT,t.ContextType) IN (27,28) THEN recDt ELSE NULL END AS recDt, t.ContextID FROM " & vbNewLine & _
            "           (" & vbNewLine & _
            "               SELECT ROW_NUMBER() OVER(PARTITION BY ContextID ORDER BY recDt DESC) AS RANK, ContextType, recDt, ContextID " & vbNewLine & _
            "	              FROM ModLog" & vbNewLine & _
              "	              WHERE ContextTable = 'POHdr'" & vbNewLine & _
              "           )t" & vbNewLine & _
              "           WHERE t.Rank = 1" & vbNewLine & _
              "       ) POModLog ON POModLog.ContextID = POHdr.pRowID" & vbNewLine & _
              "       LEFT JOIN " & vbNewLine & _
              "       (" & vbNewLine & _
              "           SELECT t.Rank, CASE WHEN CONVERT(SMALLINT,t.ContextType) IN (47,48) THEN recDt ELSE NULL END AS recDt, t.ContextID  FROM " & vbNewLine & _
              "	          (" & vbNewLine & _
              "		          SELECT ROW_NUMBER() OVER(PARTITION BY ContextID ORDER BY recDt DESC) AS RANK, ContextType, recDt, ContextID " & vbNewLine & _
              "               FROM ModLog" & vbNewLine & _
              "	              WHERE ContextTable = 'POItemHdr'" & vbNewLine & _
              "           )t" & vbNewLine & _
              "           WHERE t.Rank = 1" & vbNewLine & _
              "       ) POItemModLog ON POItemModLog.ContextID = POIH.pRowID" & vbNewLine & _
              "       Where 1 = 1" & vbNewLine & _
              "       " & strAddOnWhere & vbNewLine & _
              "   )t" & vbNewLine & _
              "   WHERE 1 = 1 " & vbNewLine & _
              "   AND t.PODt > " & strIgnoreDt & "" & vbNewLine & _
              "   AND t.BalanceValue > 0 " & vbNewLine & _
              "   AND (t.CancelledDt IS NULL OR t.CancelledDt >= " & sDate1 & " )" & vbNewLine & _
              "   ORDER BY POItemHdrID" & vbNewLine
        Return strShipQry & Chr(253) & strBalQry
    End Function

    Private Function GetAdditionalCriteria() As String
        Dim strSelQry, strValue As String

        strSelQry = ""
        '' -- Team Filter --------------------------------------------------
        'strSelQry &= "  And " & MISReportFx.POFxn.GetUserInPOTeamCount(, , MISReportFx.ContactType, MISReportFx.UserID, MISReportFx.IsSrMgmt, MISReportFx.ContactID, MISReportFx.AssoContactID) & " > 0  "
        '' -- End - Team Filter --------------------------------------------

        '' -- PO Types ---------------------------------------------------
        'strSelQry &= " And Convert(int, POHdr.POType) < 50 "
        'If Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then
        '    strSelQry &= " And Convert(int, POHdr.POType) in (" & Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) & ") "
        'End If
        ' ------------------------------------------------------------------

        '' -- Date Range -------------------------------------------------
        'Select Case Val(arrParamString(24))
        '    Case 1 : strValue = "POMIS.OrdBookDt"
        '    Case 2 : strValue = "POItemHdr.ConfirmDelDt"
        '    Case 3 : strValue = "ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)"
        '    Case Else : strValue = "POMIS.Dt"
        'End Select
        'strSelQry &= " And " & strValue & " BETWEEN " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
        ' "           And DateAdd(ss, -1, DateAdd(d, 1, " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & ")) "
        '' ------------------------------------------------------------------

        '' --- Handling Filter Criteria ---------------------------------
        ' Customer; Buyer; Department; Customer Country
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CustomerID", arrParamString(81))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.BuyerID", arrParamString(83))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.DeptID", arrParamString(84))
        'strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(85), "POHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
        '    " Where aAddr.AssoID = POHdr.CustomerID And aAddr.AddrType = '01' ##WHERE##)")

        ' Vendor; Vendor Contact; Vendor Country; Vendor Zone
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.VendorID", arrParamString(82))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MerchID", arrParamString(86))
        'strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(87), "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
        '    " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE##)")
        'strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.ZoneID", arrParamString(88), "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
        '    " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE##)")

        ' Product Category
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.chrVal1", arrParamString(89), "POIH.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
            " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")


        ' Product Sub-Category
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.pGenRowID", arrParamString(90), "POIH.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
             " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
             " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
             " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
             " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Product
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ProdID", arrParamString(90), "POIH.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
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
        strValue = "POIH.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join vwItemMstMaterials ItmMat on ItmMat.ItemID = POItemDtl.ItemID " & _
            " Inner Join MaterialMst mm On mm.pRowID = ItmMat.MaterialID " & _
            " Where POItemDtl.POItemHdrID = POIH.pRowID ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("mm.CategoryID", arrParamString(102), strValue)

        ' Base Material
        strValue = "POIH.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join vwItemMstMaterials ItmMat on ItmMat.ItemID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POIH.pRowID ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItmMat.MaterialID", arrParamString(103), strValue)

        ' Production Route
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.TnAID", arrParamString(104), "POIH.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POIH.pRowID ##WHERE##)")

        ' Composition
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ComposID", arrParamString(105), "POIH.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POIH.pRowID ##WHERE##)")


        ' Quota Category
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.QCatgID", arrParamString(106), "POIH.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POIH.pRowID ##WHERE##)")

        ' Ship Via
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POIH.ShipModeID", arrParamString(107))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POIH.PortOfLoadingID", arrParamString(108))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POIH.PortOfDischargeID", arrParamString(109))

        ' Project Name
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.ProjectName", arrParamString(110))

        ' 111 - Reserved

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
        ' -- Check for duplicacy -------------------------------------------
        If Val(arrParamString(35)) = Val(arrParamString(34)) Or Val(arrParamString(35)) = Val(arrParamString(33)) Then arrParamString(35) = 0
        If Val(arrParamString(34)) = Val(arrParamString(33)) Then arrParamString(34) = 0
        ' ------------------------------------------------------------------

        ' -- Shift None Value ----------------------------------------------
        strXValueIdx(2) = Val(arrParamString(35))     ' 14
        strXValueIdx(1) = Val(arrParamString(34))     ' 13
        strXValueIdx(0) = Val(IIf(String.IsNullOrEmpty(arrParamString(33)), "95", arrParamString(33)))     ' 12
        '95=Period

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
        Dim strSelCriteria As String

        strSelCriteria = MISReportFx.SelectionCriteriaFullText
        If Trim(MISReportFx.URepID) <> "" And Trim(MISReportFx.ReportFooter) <> "" Then
            strSelCriteria = MISReportFx.ReportFooter
        End If

        ' --- Handling Special Criteria, if any ------------------------
        If Trim(MISReportFx.URepID) = "" Then
            strSelCriteria &= IIf(Trim(strSelCriteria) <> "", "<br />", "") _
                & "Value in " & MISReportFx.CommonFxn.GetDefaultCurrency(IIf(Val(arrParamString(26)) = 2, CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.CurrencyType.Forex), CommonLayer.Common.ValueType.Name) & " " _
                & " for the" & MISReportFx.CommonFxn.DateCheck.GetDateRange(arrParamString(2), arrParamString(3), MISReportFx.DateFormat, True)
        End If
        ' --------------------------------------------------------------
        If InStr("--6--8--10--", "-" & Format(Val(MISReportFx.OpenMode), "0") & "-") < 1 Then
            strSelCriteria = "<p class='question'>" & strSelCriteria & "</p>"
        End If

        Return strSelCriteria
    End Function
    Private Function IsDate(ByVal sDate As Object) As Boolean
        Try
            Convert.ToDateTime(sDate)
            Return True
        Catch ex As Exception
            Return False
        End Try
    End Function
    Private Function ConvertToDate(ByVal sDate As String, ByVal sep As String) As DateTime
        Dim val = Split(sDate, sep)
        Return New DateTime(val(2), val(1), val(0))
    End Function
#End Region
End Class