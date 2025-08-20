Imports Microsoft.VisualBasic
Imports System.Web.Mail
Imports System.Web
Imports System.Web.Configuration

Public Class OrderAnalysis
    Private MISReportFx As MISReports
    Private ds As DataSet
    Private dtTemp, dtCol As DataTable

    Private ReportType, arrParamString(), arrParamText(), arrMoreParamInfo(), strXCaption(2), strXValue(2), strXValueIDs(2), strXValueIdx(2), strXValueSelIdx(2), strRowDataString As String
    Private strJoinON, strYValueDivisor, strAddOnWhere, strSpecialSelCriteria, strColumnCaptionForValue, strValueFormat, strRepCurrSymbol, strValue As String
    Private intReportLevel As Int16
    Private dtDate1, dtDate2 As Date

    Public Sub New(ByVal objMISRep As MISReports)
        MISReportFx = objMISRep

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
        strSpecialSelCriteria = ""
        dtDate1 = MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(2), MISReportFx.DateFormat)
        dtDate2 = MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(3), MISReportFx.DateFormat)
        ' ------------------------------------------------------------

        ' -- Set Row Data --------------------------------------------------
        strJoinON = SetRowData()
        ' ------------------------------------------------------------------

        ' -- Set Additional Filter Criteria --------------------------------
        strAddOnWhere = GetAdditionalCriteria()
        ' ------------------------------------------------------------------
        ' =========================================================================================================
    End Sub
    Public Sub GenerateMISReport()
        Dim strQry, strValue As String

        strQry = ""
        ' ============== Fetch Data ======================================================================
        MISReportFx.ProcessMessage = "Retrieving Data.."

        ' ---- Build Query ----------------------------------------------
        strQry = GenerateOrderAnalysisQuery()
        ' ---------------------------------------------------------------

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
        GenerateOrderConsolitated(MISReportFx.OpenMode)

        ' ---------------------------------------------------------------

        ' -- Build Selection Criteria String -------------------------------
        strValue = BuildSelectionCriteriaMIS()
        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        ' ------------------------------------------------------------------

    End Sub

#Region " Format Report - Order Analysis - 081 Consolitated "
    Private Sub GenerateOrderConsolitated(ByVal intMode As Integer)
        Dim i, intDisplayColLoop, intResult As Integer
        Dim blnOpening, blnBacklock As Boolean
        Dim dbOpening, dbOrderAdd, dbOrders, dbBacklock, dbTarget, dbShipped, dbCancel, dbBalance, DBPending As Double
        Dim dbNOTotal, dbSTTotal, dbOSTotal, dbOSTotal1, dbCSTotal, dbCSTotal1 As Double

        Dim strAnchor, strValue1 As String
        Dim strPeriod, strValue As String
        Dim dtStart, dtEnd As Date

        i = 0 : intDisplayColLoop = 0
        blnOpening = False : blnBacklock = False
        dbOpening = 0.0 : dbOrderAdd = 0.0 : dbBacklock = 0.0 : dbTarget = 0.0 : dbShipped = 0.0 : dbCancel = 0.0 : dbBalance = 0.0 : DBPending = 0.0 : dbOrders = 0.0
        dbNOTotal = 0.0 : dbSTTotal = 0.0 : dbOSTotal = 0.0 : dbOSTotal1 = 0.0 : dbCSTotal = 0.0 : dbCSTotal1 = 0.0 : intResult = 0

        strAnchor = "" : strValue1 = "" : strPeriod = "" : strValue = ""

        dtStart = Nothing : dtEnd = Nothing
        ' ''----------------------------------------------------------


        FormatReportColumn(intMode)

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='13' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            Exit Sub
        End If


        While i < dtTemp.Rows.Count
            '-----Get Date range----------------------------
            If arrParamString(24) = 3 Then 'Weekly
                intResult = System.Math.DivRem(dtTemp.Rows(i).Item("yValue"), 100, intResult)
                strValue1 = getWeekStartDateandEndDate(dtTemp.Rows(i).Item("yValue") Mod 100, intResult)
            ElseIf arrParamString(24) = 1 Then ' Monthly
                intResult = System.Math.DivRem(dtTemp.Rows(i).Item("yValue"), 100, intResult)
                strValue1 = getMonthStartDateAndEndDate(dtTemp.Rows(i).Item("yValue") Mod 100, intResult)
            Else
                intResult = System.Math.DivRem(dtTemp.Rows(i).Item("yValue"), 100, intResult) 'Fornight 
                strValue1 = getMonthStartDateAndEndDate(dtTemp.Rows(i).Item("yValue") Mod 100, intResult)

            End If


            If Val(arrParamString(24)) > 10 Then      ' Yearly
                strPeriod = 1           'Monthly
            ElseIf Val(arrParamString(24)) = 2 Then   ' Quarterly
                strPeriod = 1           'Monthly
            ElseIf Val(arrParamString(24)) = 3 Then   ' Weekly
                strPeriod = 3           'Weekly
            Else                                      ' Monthly
                strPeriod = 3           'Weekly
            End If

            '-----End date range ----------------------------

            '----------------Print Detail--------------------------------------------
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")

            '-- Date Caption ----------------------------------------------------------
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap class='BorderLeftSilver " & IIf(i = 0, "BorderTopSilver", "BorderTop") & " BorderRightSilver questions'>" & dtTemp.Rows(i).Item("yCaption") & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")

            '-- Open Order -------------------------------------------------------------
            dtEnd = MISReportFx.CommonFxn.DateCheck.GetStringToDate("01-" & Format(dtTemp.Rows(i).Item("yValue") Mod 100, "00") & "-" & System.Math.DivRem(dtTemp.Rows(i).Item("yValue"), 100, intResult).ToString, MISReportFx.DateFormat)
            dtEnd = dtEnd.AddDays(-1)

            strAnchor = GetAnchorString("0~MIS088|2~1-1-2000|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtEnd, MISReportFx.DateFormat) & "|21~11|24~1|25~" & strPeriod & "|31~0|38~0")   ' Qty and Value check need to be put
            If DBPending = 0.0 And blnOpening = False Then
                dbOpening = Val(dbOpening) + Val(dtTemp.Compute("SUM(OrdersAdded)", "")) - Val(dtTemp.Compute("SUM(OrdersShipped)", "")) - Val(dtTemp.Compute("SUM(OrdersCancelled)", ""))
            Else
                dbOpening = DBPending
            End If
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align='right' nowrap class='" & IIf(i = 0, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & IIf(dbOpening > 0, Format(dbOpening, "##,##0"), "") & "</a>&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")

            '-- New Orders -------------------------------------------------------------

            dtStart = MISReportFx.CommonFxn.DateCheck.GetStringToDate("01-" & Format(dtTemp.Rows(i).Item("yValue") Mod 100, "00") & "-" & System.Math.DivRem(dtTemp.Rows(i).Item("yValue"), 100, intResult).ToString, MISReportFx.DateFormat)
            dtStart = MISReportFx.CommonFxn.DateCheck.GetFirstDateOfMonth(dtStart)

            dtEnd = MISReportFx.CommonFxn.DateCheck.GetStringToDate("01-" & Format(dtTemp.Rows(i).Item("yValue") Mod 100, "00") & "-" & System.Math.DivRem(dtTemp.Rows(i).Item("yValue"), 100, intResult).ToString, MISReportFx.DateFormat)
            dtEnd = MISReportFx.CommonFxn.DateCheck.GetLastDateOfMonth(dtEnd)


            strAnchor = GetAnchorString("0~MIS088|2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtStart, MISReportFx.DateFormat) & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtEnd, MISReportFx.DateFormat) & "|21~75|24~1|25~" & strPeriod & "|31~0|38~1")
            dbOrderAdd = Val(dtTemp.Rows(i).Item("OrdersAdded"))
            dbNOTotal += dbOrderAdd

            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align='right' nowrap class='" & IIf(i = 0, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & IIf(dbOrderAdd > 0, Format(dbOrderAdd, "##,##0"), "") & "</a>&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")

            '-- Total Orders to Execute -------------------------------------------------
            strAnchor = ""
            dbOrders = dbOpening + dbOrderAdd
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align='right' nowrap class='" & IIf(i = 0, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & IIf(dbOrders > 0, Format(dbOrders, "##,##0"), "") & "</a>&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")

            '-- Order Shipped NT----------------------------------------------------------
            strAnchor = GetAnchorString("0~MIS088|2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtStart, MISReportFx.DateFormat) & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtEnd, MISReportFx.DateFormat) & "|21~65|24~1|25~" & strPeriod & "|31~0|38~1")
            dbShipped = Val(dtTemp.Rows(i).Item("OrdersShipped"))
            dbOSTotal1 += dbShipped

            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align='right' nowrap class=' " & IIf(i = 0, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & IIf(dbShipped > 0, Format(dbShipped, "##,##0"), "") & "</a>&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")


            '-- Cancelled Shipment NT-------------------------------------------------------
            strAnchor = GetAnchorString("0~MIS088|2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtStart, MISReportFx.DateFormat) & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtEnd, MISReportFx.DateFormat) & "|21~50|24~1|25~" & strPeriod & "|31~0|38~1")
            dbCancel = Val(dtTemp.Rows(i).Item("OrdersCancelled"))
            dbCSTotal1 += dbCancel

            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align='right' nowrap class='" & IIf(i = 0, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & IIf(dbCancel > 0, Format(dbCancel, "##,##0"), "") & "</a>&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")


            '-- Pending Order to Execute NT-------------------------------------------------
            intDisplayColLoop += 1
            strAnchor = GetAnchorString("0~MIS088|2~1-1-2000|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtEnd, MISReportFx.DateFormat) & "|21~11|24~1|25~" & strPeriod & "|31~0|38~0")
            DBPending = Val(dbOpening) + Val(dbOrderAdd) - Val(dbShipped) - Val(dbCancel)

            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align='right' nowrap class='" & IIf(i = 0, "BorderTopSilver", "BorderTop") & " BorderRightSilver questions'>" & strAnchor & IIf(DBPending > 0, Format(DBPending, "##,##0"), "") & "</a>&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")


            '-- Shipment BackLog --------------------------------------------------------
            dtEnd = MISReportFx.CommonFxn.DateCheck.GetStringToDate("01-" & Format(dtTemp.Rows(i).Item("yValue") Mod 100, "00") & "-" & System.Math.DivRem(dtTemp.Rows(i).Item("yValue"), 100, intResult).ToString, MISReportFx.DateFormat)
            dtEnd = dtEnd.AddDays(-1)

            strAnchor = GetAnchorString("0~MIS088|2~1-1-2000|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtEnd, MISReportFx.DateFormat) & "|21~11|24~0|25~" & strPeriod & "|31~0|38~0")

            If dbBalance = 0.0 And blnBacklock = False Then
                dbBacklock = Val(dbBacklock) + Val(dtTemp.Compute("Sum(ShipmentTargeted)", "")) - Val(dtTemp.Compute("Sum(OrdersShipped)", "")) - Val(dtTemp.Compute("Sum(OrdersCancelled)", ""))
                blnBacklock = True
            Else
                dbBacklock = dbBalance
            End If

            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%'  align='right' nowrap class='" & IIf(i = 0, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & IIf(dbBacklock > 0, Format(dbBacklock, "##,##0"), "") & "</a>&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")


            '-- Shipment Targeted--------------------------------------------------------
            dtStart = MISReportFx.CommonFxn.DateCheck.GetStringToDate("01-" & Format(dtTemp.Rows(i).Item("yValue") Mod 100, "00") & "-" & System.Math.DivRem(dtTemp.Rows(i).Item("yValue"), 100, intResult).ToString, MISReportFx.DateFormat)
            dtStart = MISReportFx.CommonFxn.DateCheck.GetFirstDateOfMonth(dtStart)

            dtEnd = MISReportFx.CommonFxn.DateCheck.GetStringToDate("01-" & Format(dtTemp.Rows(i).Item("yValue") Mod 100, "00") & "-" & System.Math.DivRem(dtTemp.Rows(i).Item("yValue"), 100, intResult).ToString, MISReportFx.DateFormat)
            dtEnd = MISReportFx.CommonFxn.DateCheck.GetLastDateOfMonth(dtEnd)


            strAnchor = GetAnchorString("0~MIS088|2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtStart, MISReportFx.DateFormat) & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtEnd, MISReportFx.DateFormat) & "|21~11|24~1|25~" & strPeriod & "|31~0|38~1")
            dbTarget = Val(dtTemp.Rows(i).Item("ShipmentTargeted"))
            dbSTTotal += dbTarget

            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align='right' nowrap class=' " & IIf(i = 0, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & IIf(dbTarget > 0, Format(dbTarget, "##,##0"), "") & "</a>&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")

            '-- Order Shipped ----------------------------------------------------------
            strAnchor = GetAnchorString("0~MIS088|2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtStart, MISReportFx.DateFormat) & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtEnd, MISReportFx.DateFormat) & "|21~65|24~1|25~" & strPeriod & "|31~0|38~1")
            dbShipped = Val(dtTemp.Rows(i).Item("OrdersShipped"))
            dbOSTotal += dbShipped

            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align='right' nowrap class=' " & IIf(i = 0, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & IIf(dbShipped > 0, Format(dbShipped, "##,##0"), "") & "</a>&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")

            '-- Cancelled Shipment-------------------------------------------------------
            strAnchor = GetAnchorString("0~MIS088|2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtStart, MISReportFx.DateFormat) & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtEnd, MISReportFx.DateFormat) & "|21~50|24~1|25~" & strPeriod & "|31~0|38~1")
            dbCancel = Val(dtTemp.Rows(i).Item("OrdersCancelled"))
            dbCSTotal += dbCancel

            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align='right' nowrap class='" & IIf(i = 0, "BorderTopSilver", "BorderTop") & " BorderRightSilver questions'>" & strAnchor & IIf(dbCancel > 0, Format(dbCancel, "##,##0"), "") & "</a>&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")


            '-- Balance Shipment---------------------------------------------------------
            strAnchor = GetAnchorString("0~MIS088|2~1-1-2000|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtEnd, MISReportFx.DateFormat) & "|21~11|24~0|25~" & strPeriod & "|31~0|38~0")
            dbBalance = Val(dbBacklock) + Val(dbTarget) - Val(dbShipped) - Val(dbCancel)

            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align='right' nowrap class='" & IIf(i = 0, "BorderTopSilver", "BorderTop") & " BorderRightSilver questions'>" & strAnchor & IIf(dbBalance > 0, Format(dbBalance, "##,##0"), "") & "</a>&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")


            '-- Pending Order to Execute-------------------------------------------------
            ' intDisplayColLoop += 1
            'strAnchor = GetAnchorString("0~MIS088|2~1-1-2000|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtEnd, MISReportFx.DateFormat) & "|21~11|24~1|25~" & strPeriod & "|31~0|38~0")
            'DBPending = Val(dbOpening) + Val(dbOrderAdd) - Val(dbShipped) - Val(dbCancel)

            ' MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align='right' nowrap class='" & IIf(i = 0, "BorderTopSilver", "BorderTop") & " BorderRightSilver questions'>" & strAnchor & IIf(DBPending > 0, Format(DBPending, "##,##0.00"), "") & "</a>&nbsp;</td>")
            'MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")

            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")

            dbOpening = 0.0 : dbOrders = 0.0 : dbOrderAdd = 0.0 : dbBacklock = 0.0 : dbTarget = 0.0 : dbShipped = 0.0 : dbCancel = 0.0

            i += 1
        End While

        '========================Grand Total===================================================
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")

        '-- Date Caption ----------------------------------------------------------
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap class='BorderLeftSilver BorderTopSilver BorderBottomSilver Bold BorderRightSilver questions'>Total</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")

        '-- Open Order -------------------------------------------------------------
        strAnchor = ""
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align='right' nowrap class='BorderTopSilver BorderBottomSilver Bold BorderRight questions'>" & strAnchor & "</a>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")

        '-- New Orders -------------------------------------------------------------

        strAnchor = GetAnchorString("0~MIS088|21~11|24~1|25~" & strPeriod & "|31~0|38~0")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align='right' nowrap class='BorderTopSilver BorderBottomSilver Bold BorderRight questions'>" & strAnchor & IIf(dbNOTotal > 0, Format(dbNOTotal, "##,##0"), "") & "</a>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")

        '-- Total Orders to Execute -------------------------------------------------
        strAnchor = ""

        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align='right' nowrap class='BorderTopSilver BorderBottomSilver Bold BorderRight questions'>" & strAnchor & "</a>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")


        '-- Order Shipped NT----------------------------------------------------------
        strAnchor = ""
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align='right' nowrap class=' BorderTopSilver BorderBottomSilver Bold BorderRight questions'>" & strAnchor & IIf(dbOSTotal1 > 0, Format(dbOSTotal1, "##,##0"), "") & "</a>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")


        '-- Cancelled Shipment NT-------------------------------------------------------
        strAnchor = ""

        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align='right' nowrap class='BorderTopSilver BorderBottomSilver Bold BorderRight questions'>" & strAnchor & IIf(dbCSTotal1 > 0, Format(dbCSTotal1, "##,##0"), "") & "</a>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")

        '-- Pending Order to Execute NT-------------------------------------------------
        strAnchor = ""
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align='right' nowrap class='BorderTopSilver BorderBottomSilver Bold BorderRightSilver questions'>" & strAnchor & "</a>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")



        '-- Shipment BackLog --------------------------------------------------------

        strAnchor = ""
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%'  align='right' nowrap class='BorderTopSilver BorderBottomSilver Bold BorderRight questions'>" & strAnchor & "</a>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")


        '-- Shipment Targeted--------------------------------------------------------
        dtStart = MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(2), MISReportFx.DateFormat)
        dtStart = MISReportFx.CommonFxn.DateCheck.GetFirstDateOfMonth(dtStart)

        dtEnd = MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(3), MISReportFx.DateFormat)
        dtEnd = MISReportFx.CommonFxn.DateCheck.GetLastDateOfMonth(dtEnd)

        strAnchor = GetAnchorString("0~MIS088|2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtStart, MISReportFx.DateFormat) & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtEnd, MISReportFx.DateFormat) & "|21~11|24~0|25~" & strPeriod & "|31~0|38~0")

        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align='right' nowrap class='BorderTopSilver BorderBottomSilver Bold BorderRight questions'>" & strAnchor & IIf(dbSTTotal > 0, Format(dbSTTotal, "##,##0"), "") & "</a>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")

        '-- Order Shipped ----------------------------------------------------------
        strAnchor = ""
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align='right' nowrap class=' BorderTopSilver BorderBottomSilver Bold BorderRight questions'>" & strAnchor & IIf(dbOSTotal > 0, Format(dbOSTotal, "##,##0"), "") & "</a>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")

        '-- Cancelled Shipment-------------------------------------------------------
        strAnchor = ""

        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align='right' nowrap class='BorderTopSilver BorderBottomSilver Bold BorderRightSilver questions'>" & strAnchor & IIf(dbCSTotal > 0, Format(dbCSTotal, "##,##0"), "") & "</a>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")


        '-- Balance Shipment---------------------------------------------------------
        strAnchor = ""

        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align='right' nowrap class='BorderTopSilver BorderBottomSilver Bold BorderRightSilver questions'>" & strAnchor & "</a>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")


        '-- Pending Order to Execute-------------------------------------------------
        'strAnchor = ""
        'MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align='right' nowrap class='BorderTopSilver BorderBottomSilver Bold BorderRightSilver questions'>" & strAnchor & "</a>&nbsp;</td>")
        'MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
    End Sub
    Public Sub FormatReportColumn(ByVal intMode As Integer)

        MISReportFx.PutValue(intMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
        ' Row 1
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td width='10%' rowspan='3' align=center valign=middle class='silver BorderLeftSilver BorderTopSilver BorderRightSilver questext2 Bold'>" & strColumnCaptionForValue & "</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' colspan='6' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questext2 Bold'>Order</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' colspan='4' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questext2 Bold'>Shipment</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' rowspan='2' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questext2 Bold'>Balance<br> Shipment</td>")
        'MISReportFx.PutValue(intMode, "<td width='10%' rowspan='2' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Pending Order To <br> Execute</td>")
        MISReportFx.PutValue(intMode, "</tr>")

        ' Row 2
        MISReportFx.PutValue(intMode, "<tr>")
        '-- Open Order-----------
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Open Order</td>")
        '-- New Orders Received -----------
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questext2 Bold'>New Orders<br> Received</td>")
        '-- Total Order to Execute-----------
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Total Orders <br>To Execute</td>")

        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Shipped</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Cancelled</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopWhite BorderRightSilver questext2 Bold'>Pending Order To <br> Execute</td>")

        '-- Shipment BackLock-----------
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Shipment<br>Backlog</td>")
        '-- Shipment Targeted-----------
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Shipment<br>Targeted</td>")
        '-- Order Shipped -----------
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Shipped</td>")
        '-- Cancelled Shipment-----------
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopWhite BorderRightSilver questext2 Bold'>Cancelled</td>")
        MISReportFx.PutValue(intMode, "</tr>")

        ' Row 3
        MISReportFx.PutValue(intMode, "<tr>")
        '-- Open Order-----------
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite  XXSmall '>B/F from Last month)</td>")
        '-- New Orders Received -----------
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite  XXSmall '>(during the month)</td>")
        '-- Total Order to Execute-----------
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite XXSmall '>(during the month)</td>")
        '-- Order Shipped -----------
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite XXSmall '>(during the month)</td>")
        '-- Cancelled Shipment-----------
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite  XXSmall '>(during the month)</td>")
        '--  Pending Orders To Execute -----------
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopWhite BorderRightSilver XXSmall '>(C/F to next month)</td>")
        '-- Cancelled Shipment-----------
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite XXSmall '>(during the month)</td>")
        '-- Balance Shipment-----------
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite XXSmall '>(C/F to next month)</td>")
        '-- Pending Orders To Execute -----------
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite XXSmall '>(C/F to next month)</td>")

        '-- Cancelled Shipment NT-----------
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopWhite BorderRightSilver XXSmall '>(during the month)</td>")

        '-- Balance Shipment NT-----------
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopWhite BorderRightSilver XXSmall '>(during the month)</td>")

        '-- Pending Orders To Execute  NT-----------
        'MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopWhite BorderRightSilver XXSmall '>(C/F to next month)</td>")

        MISReportFx.PutValue(intMode, "</tr>")
    End Sub
#End Region
#Region " Build Query "
    Public Function GenerateOrderAnalysisQuery() As String
        Dim strQuery, strValue, strValue1, strYValue As String
        Dim strCurrJoin As String

        strValue = "" : strValue1 = "" : strColumnCaptionForValue = ""
        strQuery = "" : strQuery = "" : strQuery = "" : strCurrJoin = ""
        ' ------------------------------------------------------------------

        '=========Build Main Query===============================================
        strQuery &= " Select "
        ' -- If Cell Data is Value -----------------------------------------
        If Val(arrParamString(30)) <= 5 Then
            strValueFormat = "##,##0.00;(##,###.00)"
            If Val(arrParamString(30)) = 2 Then
                strRepCurrSymbol = Trim(MISReportFx.CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name))
            Else
                strRepCurrSymbol = Trim(MISReportFx.CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name))
            End If
            strColumnCaptionForValue &= "Value in " & strRepCurrSymbol
            ' -- Precision -----------------------------------------------------
            strYValueDivisor = " (" & IIf(Val(arrParamString(30)) = 2, "ISNULL(gdCurr.ConvINR,1)", "ISNULL(gdCurr.ConvUS,1)") _
                & " / Convert(float," & Format(Val(arrParamString(29)), "0") & ") ) "
            Select Case Val(arrParamString(29))
                Case 1000
                    strColumnCaptionForValue &= " in Thousands"
                Case 100000
                    strColumnCaptionForValue &= " in Lacs"
                Case 1000000
                    strColumnCaptionForValue &= " in Millions"
                Case 10000000
                    strColumnCaptionForValue &= " in Crores"
                Case 1000000000
                    strColumnCaptionForValue &= " in Billions"
            End Select
            ' ------------------------------------------------------------------

            ' -- Currency Conversion -------------------------------------------
            strCurrJoin &= " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POMIS.CurrencyID,'') " & _
                " 	And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
                " 			Where gdCurr1.GenRowID = gdCurr.GenRowID " & _
                "               And " & IIf(Val(arrParamString(30)) = 2, "gdCurr.ConvINR", "gdCurr.ConvUS") & " > 0 " & _
                "               And gdCurr1.ConvDate <= POMIS.Dt " & _
                "           Order by ConvDate Desc) "
            ' ------------------------------------------------------------------
        Else
            strValueFormat = "##,##0;(##,###)"
            strColumnCaptionForValue &= "Unit(s)"
        End If

        ' -- Cell Value ----------------------------------------------------
        If Val(arrParamString(30)) > 5 Then       ' Qty
            strYValue = " SUM(POMIS.OrdersAddedQty) As OrdersAdded," & _
                " SUM(POMIS.ShipmentTargetedQty) As ShipmentTargeted," & _
                " Sum(POMIS.OrdersShippedQty) As OrdersShipped ," & _
                " Sum(POMIS.OrdersCancelledQty) As OrdersCancelled "
        Else                                    ' Value
            strYValue = " SUM(POMIS.OrdersAddedValue * " & strYValueDivisor & ") As OrdersAdded," & _
                " SUM(POMIS.ShipmentTargetedValue * " & strYValueDivisor & ") As ShipmentTargeted," & _
                " Sum(POMIS.OrdersShippedValue *  " & strYValueDivisor & ") As OrdersShipped ," & _
                " Sum(POMIS.OrdersCancelledValue * " & strYValueDivisor & ") As OrdersCancelled "
        End If

       

        ' -- Column Value ---------------------------------------------------
        strValue = "" : strValue1 = ""
        If Val(arrParamString(24)) > 10 Then      ' Yearly
            strValue = "DatePart(yy,POMIS.Dt)" : strValue1 = "STR(DatePart(yy,POMIS.Dt),4)"
            strColumnCaptionForValue &= " for the Year"
        Else
            If Val(arrParamString(24)) = 2 Then           ' Quarterly
                strValue = " (DatePart(yy,POMIS.Dt) * 100) + DatePart(qq,POMIS.Dt) "
                strValue1 = " STR(DatePart(qq,POMIS.Dt),1) +'/'+ STR(DatePart(yy,POMIS.Dt),4)"
                strColumnCaptionForValue &= " for the Quarter"
            ElseIf Val(arrParamString(24)) = 3 Then       ' Weekly
                strValue = " (DatePart(yy,POMIS.Dt) * 100) + DatePart(wk,POMIS.Dt) "
                strValue1 = " STR(DatePart(wk,POMIS.Dt),2) +'/'+ STR(DatePart(yy,POMIS.Dt),4)"
                strColumnCaptionForValue &= " for the Week"
            Else                                        ' Monthly
                strValue = " (DatePart(yy,POMIS.Dt) * 100) + DatePart(mm,POMIS.Dt) "
                strValue1 = "Convert(varchar(3),POMIS.Dt, 109) +' '+ STR(DatePart(yy,POMIS.Dt),4)"
                strColumnCaptionForValue &= " for the Month"
            End If
        End If
        '---------------------------------------------------------------------------
      

        strQuery &= " " & strYValue & "," & strValue & " As Yvalue," & _
           " " & strValue1 & " As YCaption " & _
           " From (" & GetInnerMostView() & ") POMIS "
        strQuery &= strCurrJoin
        strQuery &= " Where 1=1 "
        strQuery &= " And POMIS.dt >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                   " And DateAdd(d, -1, POMIS.dt) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
        strQuery &= " " & strAddOnWhere & " "

        If Trim(arrParamString(81)) <> "" Then           ' Customer
            strQuery &= " Group by POMIS.CustomerID, "
        ElseIf Trim(arrParamString(82)) <> "" Then           ' Vendor
            strQuery &= " Group by POMIS.VendorID , "
        ElseIf Trim(arrParamString(83)) <> "" Then           ' Buyer
            strQuery &= " Group by POMIS.BuyerID, "
        ElseIf Trim(arrParamString(84)) <> "" Then           ' Dept
            strQuery &= " Group by POMIS.DeptID, "
        Else
            strQuery &= " Group by "
        End If

        strQuery &= " " & strValue & ", " & strValue1 & " " & _
                "  Order By " & strValue & " "

        '===========================================================================
        Return strQuery
    End Function
    Private Function GetAdditionalCriteria() As String
        Dim strSelQry As String

        strSelQry = ""

        ' -- Team Filter --------------------------------------------------
        strSelQry &= " And " & MISReportFx.POFxn.GetUserInPOTeamCount(, , MISReportFx.ContactType, MISReportFx.UserID, MISReportFx.IsSrMgmt, MISReportFx.ContactID, MISReportFx.AssoContactID) & " > 0 "
        ' -- End - Team Filter --------------------------------------------

        ' -- Selection Criteria --------------------------------------------
        ' Customer; Buyer; Department; Customer Country
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POMIS.CustomerID", Trim(arrParamString(81)))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POMIS.BuyerID", Trim(arrParamString(83)))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POMIS.DeptID", Trim(arrParamString(84)))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(85)), "POHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.CustomerID And aAddr.AddrType = '01' ##WHERE## ) ")

        ' Vendor; Vendor Contact; Vendor Country; Vendor Zone
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POMIS.VendorID", Trim(arrParamString(82)))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POMIS.MerchID", Trim(arrParamString(86)))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(87)), "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE## )")
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.ZoneID", Trim(arrParamString(88)), "And POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE## )")

        ' Product Category
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.chrVal1", Trim(arrParamString(89)), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
            " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE## )")

        ' Product Sub-Category
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.pGenRowID", Trim(arrParamString(90)), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
            " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE## )")

        ' Product
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ProdID", Trim(arrParamString(91)), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE## )")

        ' Team; MR; QR; LR; QPA
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.TeamID", Trim(arrParamString(92)))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MRTeam", Trim(arrParamString(93)))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.QRID", Trim(arrParamString(94)))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.LRID", Trim(arrParamString(95)))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.QPAID", Trim(arrParamString(96)))

        ' Season; Currency; Price Term; Payment Term; Shipment Term
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.SeasonID", Trim(arrParamString(97)))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CurrencyID", Trim(arrParamString(98)))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.PriceTermID", Trim(arrParamString(99)))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.PaymentID", Trim(arrParamString(100)))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.ShipmentTerms", Trim(arrParamString(101)))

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
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.TnAID", Trim(arrParamString(104)), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE## )")

        ' Composition
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ComposID", Trim(arrParamString(105)), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE## )")

        ' Quota Category
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.QCatgID", Trim(arrParamString(105)), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE## )")

        ' Ship Via
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.ShipModeID", Trim(arrParamString(107)))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfLoadingID", Trim(arrParamString(108)))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfDischargeID", Trim(arrParamString(109)))
        ' -- End - Selection Criteria ----------------------------

        Return strSelQry
    End Function
    Private Function GetInnerMostView() As String
        Dim strQuery, strValue, strValue1 As String
        strQuery = "" : strValue = "" : strValue1 = "" : strYValueDivisor = "" : strRepCurrSymbol = ""
        ' ------------- Main Query----------------------
        strQuery &= "  Select " & _
            " /*-----------------Order Added-----------------------------------------*/ " & _
            " ISNULL(POHdr.BuyerPODt,ISNULL(POHdr.ReciptDate, POHdr.recDt)) as dt," & _
            " POhdr.CurrencyID,Sum(POItemHdr.Qty) As OrdersAddedQty," & _
            " Sum(POItemHdr.Qty*ISNULL(POItemHdr.AvgPrice, POItemHdr.Price)) as OrdersAddedValue, " & _
            " 0 As ShipmentTargetedQty,0 as ShipmentTargetedValue," & _
            " 0 as OrdersShippedQty,0 as OrdersShippedValue, " & _
            " 0 as OrdersCancelledQty,0 as OrdersCancelledValue, PoHDr.CustomerID, " & _
            " POHdr.VendorID, ISNULL(POHdr.BuyerID,'') as BuyerID, ISNULL(POHdr.DeptID,'') As DeptID " & _
            " From POHdr " & _
            " Inner Join POItemHdr on POItemHdr.POID = POHdr.pRowID  " & _
            " " & strJoinON & " " & _
            " Group by " & _
            " ISNULL(POHdr.BuyerPODt,ISNULL(POHdr.ReciptDate, POHdr.recDt)),POHdr.CurrencyID, PoHDr.CustomerID, POHdr.VendorID,  ISNULL(POHdr.BuyerID,''), ISNULL(POHdr.DeptID,'') " & _
            "                                           UNION                                           " & _
            " /*------------------------------Shipment Targeted------------------------------------------*/ " & _
            " Select " & _
            " ISNULL(POItemHdr.ExtendedDt, POItemHdr.ConfirmDelDt) as dt," & _
            " POhdr.CurrencyID,0 as OrdersAddedQty,0 as OrdersAddedValue" & _
            " ,sum(POItemHdr.Qty) As ShipmentTargetedQty, " & _
            " Sum(POItemHdr.Qty*POItemHdr.Price)  As ShipmentTargetedValue,  " & _
            " 0 as OrdersShippedQty,0 as OrdersShippedValue, " & _
            " 0 as OrdersCancelledQty,0  As OrdersCancelledValue, PoHDr.CustomerID, " & _
            " POHdr.VendorID, ISNULL(POHdr.BuyerID,'') as BuyerID, ISNULL(POHdr.DeptID,'') As DeptID " & _
            " From POHdr " & _
            " Inner Join POItemHdr on POItemHdr.POID = POHdr.pRowID  " & _
            " " & strJoinON & " " & _
            " Group by " & _
            " ISNULL(POItemHdr.ExtendedDt, POItemHdr.ConfirmDelDt),POHdr.CurrencyID, PoHDr.CustomerID, POHdr.VendorID,  ISNULL(POHdr.BuyerID,''), ISNULL(POHdr.DeptID,'') " & _
            " /*-----------------------Shipped-----------------------------------*/ " & _
            "                                           UNION                       " & _
            " Select " & _
            " ISNULL(POHdr.BuyerPODt,ISNULL(POHdr.ReciptDate, POHdr.recDt)) as dt," & _
            " POhdr.CurrencyID,0 as OrdersAddedQty, 0 as OrdersAddedValue," & _
            " 0 As ShipmentTargetedQty,0 as ShipmentTargetedValue, " & _
            " Sum(ISNULL(POItemHdr.ShippedQty, 0)) As OrdersShippedQty," & _
            " Sum(ISNULL(POItemHdr.ShippedValue, 0))as OrdersShippedValue, " & _
            " 0 as OrdersCancelledQty ,0 as OrdersCancelledValue, PoHDr.CustomerID, " & _
            " POHdr.VendorID, ISNULL(POHdr.BuyerID,'') as BuyerID, ISNULL(POHdr.DeptID,'') As DeptID " & _
            " FROM POHdr  " & _
            " INNER JOIN  POItemHdr ON POItemHdr.POID = POHdr.pRowID   " & _
            " " & strJoinON & " " & _
            " WHERE     1 = 1 " & _
            " AND ISNULL(POItemHdr.ShippedQty, 0) > 0 AND   " & _
            "          POItemHdr.ShipDt IS NOT NULL " & _
            " Group by " & _
            " ISNULL(POHdr.BuyerPODt,ISNULL(POHdr.ReciptDate, POHdr.recDt)),POHdr.CurrencyID, PoHDr.CustomerID, POHdr.VendorID,  ISNULL(POHdr.BuyerID,''), ISNULL(POHdr.DeptID,'') " & _
            "                                            UNION                      " & _
            " /*-----------------Cancelled---------------------------------------------------*/ " & _
            " Select " & _
            " ISNULL(POHdr.BuyerPODt,ISNULL(POHdr.ReciptDate, POHdr.recDt)) as dt," & _
            "  POhdr.CurrencyID, " & _
            " 0 as OrdersAddedQty,0 as OrdersAddedValue, 0 As ShipmentTargetedQty,0 As ShipmentTargetedValue," & _
            " 0 as OrdersShippedQty,0 as OrdersShippedValue " & _
            ",Sum(POItemHdr.Qty - ISNULL(POItemHdr.ShippedQty, 0)) As OrdersCancelledQty," & _
            " Sum((POItemHdr.Qty - ISNULL(POItemHdr.ShippedQty, 0)) *POItemHdr.Price)  as OrdersCancelledValue, PoHDr.CustomerID, " & _
            " POHdr.VendorID, ISNULL(POHdr.BuyerID,'') as BuyerID, ISNULL(POHdr.DeptID,'') As DeptID " & _
            " FROM POHdr " & _
            " INNER JOIN POItemHdr ON POItemHdr.POID = POHdr.pRowID  " & _
            " " & strJoinON & " " & _
            " WHERE     1 = 1 AND (CONVERT(int, POHdr.Status) IN (50, 65) OR  " & _
            " POItemHdr.Status IN (50, 65)) AND POItemHdr.Qty > ISNULL(POItemHdr.ShippedQty, 0)  " & _
            " Group by " & _
            " ISNULL(POHdr.BuyerPODt,ISNULL(POHdr.ReciptDate, POHdr.recDt)),POHdr.CurrencyID, PoHDr.CustomerID, POHdr.VendorID,  ISNULL(POHdr.BuyerID,''), ISNULL(POHdr.DeptID,'') "
        '---------------------------End Main Query--------------------------------------------
        Return strQuery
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
        strValue = ""
        strSelCriteria = MISReportFx.SelectionCriteriaFullText
        If Trim(MISReportFx.URepID) <> "" And Trim(MISReportFx.ReportFooter) <> "" Then
            strSelCriteria = MISReportFx.ReportFooter
        End If

        ' --- Handling Special Criteria, if any ------------------------
        If Trim(MISReportFx.URepID) = "" Then
        End If
        strSelCriteria = "<p class='question'>" & strSelCriteria & "</p>"
        Return strSelCriteria
    End Function
    Private Function getWeekStartDateandEndDate(ByVal weekNumber As Integer, ByVal year As Integer) As String
        Dim dtStart As Date
        Dim dtend As Date
        Dim dt As DateTime = New DateTime(year, 1, 1).AddDays((weekNumber - 1) * 7)

        dtStart = dt
        While dtStart.DayOfWeek <> DayOfWeek.Sunday
            dtStart = dtStart.AddDays(-1)
        End While
        dtend = dtStart.AddDays(6)

        Return "2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtStart, MISReportFx.DateFormat) & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtend, MISReportFx.DateFormat)

    End Function
    Private Function getMonthStartDateAndEndDate(ByVal MonthNumber As Integer, ByVal year As Integer) As String
        Dim strValue As String
        Dim dtStart, dtend As Date

        strValue = "01-" & Format(MonthNumber, "00") & "-" & Format(year, "0000")
        dtStart = MISReportFx.CommonFxn.DateCheck.GetFirstDateOfMonth(MISReportFx.CommonFxn.DateCheck.GetStringToDate(strValue, MISReportFx.DateFormat))
        dtend = MISReportFx.CommonFxn.DateCheck.GetLastDateOfMonth(MISReportFx.CommonFxn.DateCheck.GetStringToDate(strValue, MISReportFx.DateFormat))

        Return "2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtStart, MISReportFx.DateFormat) & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtend, MISReportFx.DateFormat)

    End Function
    Private Function GetAnchorString(ByVal ReplaceStringValue As String)
        Dim strAnchorString, strDrillParamInfo, strDrillParamText, strDrillFullText As String

        ' ---- Initialize Values for Drill ----------------------------------------
        strDrillParamInfo = "" : strDrillParamText = "" : strDrillFullText = ""
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        If Val(strXValueIdx(0)) < 1 And Val(strXValueIdx(1)) < 1 And Val(strXValueIdx(2)) < 1 Then
            ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") _
                & "33~$$NEXTLEVEL$$"
        ElseIf Val(strXValueIdx(0)) < 1 And Val(strXValueIdx(1)) < 1 Then
            ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") _
                & "33~" & strXValueIdx(2) & "|34~$$NEXTLEVEL$$"
        ElseIf Val(strXValueIdx(0)) < 1 Then
            ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") _
                & "33~" & strXValueIdx(1) & "|34~" & strXValueIdx(2) & "|35~$$NEXTLEVEL$$"
        End If
        ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|")
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & "0" & Chr(34) & ", " _
                    & Chr(34) & "MIS088" & Chr(34) & ", " _
                    & Chr(34) & "401071000" & Chr(34) & ", " _
                    & Chr(34) & Replace(Replace(strDrillParamInfo, "#", "%23"), "&", "%26") & Chr(34) & ", " _
                    & Chr(34) & Replace(Replace(strDrillParamText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
                    & Chr(34) & Replace(Replace(strDrillFullText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
                    & Chr(34) & Replace(Replace(strRowDataString, "#", "%23"), "&", "%26") & Chr(34) & ")'>"
        ' -------------------------------------------------------------------------

        Return strAnchorString
    End Function

#End Region

End Class

