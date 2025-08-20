Imports Microsoft.VisualBasic
Imports System.Web.mail
Imports System.Web
Imports System.Web.Configuration

Public Class BusinessSnapshot
    Private MISReportFx As MISReports
    Private ds As DataSet

    Private arrParamString(), arrMoreParamInfo(), strXCaption(2), strXValue(2), strXValueIDs(2), strXValueIdx(2), strReportCaption, strJoinON, strValue, strXValueSelIdx(2), strRowDataString As String
    Private dtCYStart, dtCYMonth, dtLYStart, dtLYMonth As Date
    'Private strFinYearID, strFinYearName, strCYYearStart, strCYMonthEnd,  As String
    Private strCYYearStart, strCYMonthStart, strCYMonthEnd, strLYYearStart, strLYMonthStart, strLYMonthEnd As String
    Private strDateField, ReportQuery, strQry, strBaseQry, strTemp As String
    Dim intReportLevel As Int16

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

        ' ---- Set Variables -----------------------------------------
        dtCYStart = MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(2), MISReportFx.DateFormat)
        dtCYMonth = MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(3), MISReportFx.DateFormat)

        strCYYearStart = MISReportFx.CommonFxn.DateCheck.DateToString(MISReportFx.CommonFxn.DateCheck.GetFirstDateOfMonth(dtCYStart), MISReportFx.DateFormat)
        strCYMonthStart = MISReportFx.CommonFxn.DateCheck.DateToString(MISReportFx.CommonFxn.DateCheck.GetFirstDateOfMonth(dtCYMonth), MISReportFx.DateFormat)
        strCYMonthEnd = MISReportFx.CommonFxn.DateCheck.DateToString(MISReportFx.CommonFxn.DateCheck.GetLastDateOfMonth(dtCYMonth), MISReportFx.DateFormat)

        dtLYStart = dtCYStart.AddYears(-1) : dtLYMonth = dtCYMonth.AddYears(-1)

        strLYYearStart = MISReportFx.CommonFxn.DateCheck.DateToString(MISReportFx.CommonFxn.DateCheck.GetFirstDateOfMonth(dtLYStart), MISReportFx.DateFormat)
        strLYMonthStart = MISReportFx.CommonFxn.DateCheck.DateToString(MISReportFx.CommonFxn.DateCheck.GetFirstDateOfMonth(dtLYMonth), MISReportFx.DateFormat)
        strLYMonthEnd = MISReportFx.CommonFxn.DateCheck.DateToString(MISReportFx.CommonFxn.DateCheck.GetLastDateOfMonth(dtLYMonth), MISReportFx.DateFormat)
        ' ------------------------------------------------------------

        ' -- Date Range ----------------------------------------------
        Select Case Val(arrParamString(24))
            Case 1 : strDateField = "POMIS.OrdBookDt"
            Case 2 : strDateField = "POItemHdr.ConfirmDelDt"
            Case 3 : strDateField = "ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)"
            Case 4 : strDateField = " ISNULL(POItemHdr.DeliveryDt,POItemHdr.ConfirmDelDt)"
            Case Else : strDateField = "POMIS.Dt"
        End Select
        ' ------------------------------------------------------------

        ' -- Set Row Data --------------------------------------------
        strJoinON = SetRowData()
        ' ------------------------------------------------------------
    End Sub
    Public Sub GenerateMISReport()

        Dim colFinYr As Collection
        MISReportFx.ProcessMessage = "Retrieving Data.."
        '' ---- Get Fiscal Tear ------------------------------------------
        'colFinYr = MISReportFx.CommonFxn.GetFiscalYear(MISReportFx.CommonFxn.DateCheck.DateToString(dtCYMonth, MISReportFx.DateFormat))
        'strFinYearID = colFinYr.Item(1)
        'strFinYearName = colFinYr.Item(2)
        'strCYYearStart = colFinYr.Item(4)
        'strCYMonthEnd = colFinYr.Item(5)
        '' ---------------------------------------------------------------

        '' ---- Get Last Fiscal Tear -------------------------------------
        'colFinYr = MISReportFx.CommonFxn.GetFiscalYear(MISReportFx.CommonFxn.DateCheck.DateToString(dtLYMonth, MISReportFx.DateFormat))
        'strLFinYearID = colFinYr.Item(1)
        'strLFinYearName = colFinYr.Item(2)
        'strLYYearStart = colFinYr.Item(4)
        'strLYMonthEnd = colFinYr.Item(5)
        'If Trim(strLYYearStart) = "" Then
        '    strLYYearStart = strCYYearStart
        '    strLYMonthEnd = strCYYearStart
        'End If
        '' ---------------------------------------------------------------

        '' -- Handle Y-T-D versus Entire Fiscal Year ---------------------
        'If Val(arrParamString(26)) = 0 Then
        '    strCYMonthEnd = MISReportFx.CommonFxn.DateCheck.DateToString(dtCYMonth, MISReportFx.DateFormat)
        '    strLYMonthEnd = MISReportFx.CommonFxn.DateCheck.DateToString(dtLYMonth, MISReportFx.DateFormat)
        'End If
        '' ---------------------------------------------------------------

        ' -- Generate Report --------------------------------------------
        If InStr("--6--8--10--", Val(MISReportFx.OpenMode)) < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
        End If

        ' Business Revenue Growth Comparison
        If MISReportFx.RepID = "MIS084A" Or (MISReportFx.RepID = "MIS084" And Val(arrParamString(61)) = 1) Then
            GenerateBussinessRevenue()
        End If

        ' On-Time Deliveries Comparison
        If MISReportFx.RepID = "MIS084B" Or (MISReportFx.RepID = "MIS084" And Val(arrParamString(62)) = 1) Then
            GenerateOnTimeDeliveries()
        End If

        ' Claims Comparison
        If MISReportFx.RepID = "MIS084C" Or (MISReportFx.RepID = "MIS084" And Val(arrParamString(63)) = 1) Then
            GenerateClaimsComparison()
        End If

        ' Inspection Summaries
        If MISReportFx.RepID = "MIS084D" Or (MISReportFx.RepID = "MIS084" And Val(arrParamString(64)) = 1) Then
            GenerateInspectionSummaries()
        End If

        ' Compliance Status
        If MISReportFx.RepID = "MIS084E" Or (MISReportFx.RepID = "MIS084" And Val(arrParamString(65)) = 1) Then
            ComplianceStatus()
        End If

        ' -- Build Selection Criteria String -------------------------------
        If Val(MISReportFx.OpenMode) <> 10 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            strValue = BuildSelectionCriteriaMIS()
            MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        End If
        ' ---------------------------------------------------------------


    End Sub

#Region " Business Revenue "
    Public Sub GenerateBussinessRevenue()
        ' ============== Fetch Data ======================================================================
        ' ---- Build Query ----------------------------------------------
        strQry = GenerateBussinessRevenueQuery()
        ' ---------------------------------------------------------------

        ' -- Execute Query ----------------------------------------------
        Dim dtTemp As DataTable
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
        ' -- Generate XML -----------------------------------------------
        If MISReportFx.OpenMode = 10 Then
            MISReportFx.MakeFileXML(MISReportFx.OpenMode, dtTemp)
            MISReportFx.Status = MISReports.enumStatus.Completed
            Exit Sub
        End If
        ' ---------------------------------------------------------------
        ' ================================================================================================

        ' -- Format Report ----------------------------------------------
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td colspan='2' align='center' valign='top'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
        If MISReportFx.RepID = "MIS084" Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='GroupHead'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='9' align=left valign=middle class=''>Business Revenue</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        End If

        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='40%' colspan='3' align=center valign=middle class='silver GroupBorderLeft GroupBorderTop BorderRightWhite questions Bold'>" & Trim(strReportCaption) & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver GroupBorderTop BorderRightWhite questions Bold'>Shipped<br />during the period<br />" & Format(dtCYStart, "MMM yyyy") & "<br />to " & Format(dtCYMonth, "MMM yyyy") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver GroupBorderTop BorderRightWhite questions Bold'>Shipped<br />during the period<br />" & Format(dtLYStart, "MMM yyyy") & "<br />to " & Format(dtLYMonth, "MMM yyyy") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver GroupBorderTop BorderRightWhite questions Bold'>Shipped<br />during the month<br />" & Format(dtCYMonth, "MMM yyyy") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver GroupBorderTop BorderRightWhite questions Bold'>Shipped<br />during the month<br />" & Format(dtLYMonth, "MMM yyyy") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver GroupBorderTop BorderRightWhite questions Bold'>Growth %age<br />for the Month</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver GroupBorderTop GroupBorderRight questions Bold'>Growth %age<br />for the Year</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        ' ---------------------------------------------------------------

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='9' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------

        Dim i, k, intT1Count, intT2Count, intGroup3Count As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strDrillAnchor, strAnchor, strGroupString As String
        Dim dblShipYTD_CY, dblShipMTD_CY, dblShipYTD_LY, dblShipMTD_LY, dblGrowthMTD, dblGrowthYTD As Double
        Dim dblT1ShipYTD_CY, dblT1ShipMTD_CY, dblT1ShipYTD_LY, dblT1ShipMTD_LY As Double
        Dim dblT2ShipYTD_CY, dblT2ShipMTD_CY, dblT2ShipYTD_LY, dblT2ShipMTD_LY As Double
        Dim dblGShipYTD_CY, dblGShipMTD_CY, dblGShipYTD_LY, dblGShipMTD_LY As Double
        Dim blnGroup1Printed, blnGroup2Printed As Boolean

        i = 0 : dblGShipYTD_CY = 0 : dblGShipMTD_CY = 0 : dblGShipYTD_LY = 0 : dblGShipMTD_LY = 0

        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : blnGroup1Printed = False
            intT1Count = 0 : dblT1ShipYTD_CY = 0 : dblT1ShipMTD_CY = 0 : dblT1ShipYTD_LY = 0 : dblT1ShipMTD_LY = 0

            Do While i < dtTemp.Rows.Count             ' Group 2 Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit Do
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : blnGroup2Printed = False
                intT2Count = 0 : dblT2ShipYTD_CY = 0 : dblT2ShipMTD_CY = 0 : dblT2ShipYTD_LY = 0 : dblT2ShipMTD_LY = 0
                intGroup3Count = dtTemp.Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ").Length

                While i < dtTemp.Rows.Count     ' Detail Loop
                    If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Then Exit While
                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))

                    ' ---- Get Values into Variables ------------------------------------------
                    dblShipYTD_CY = dtTemp.Rows(i).Item("ShipYTDValueCY")
                    dblShipMTD_CY = dtTemp.Rows(i).Item("ShipMTDValueCY")
                    dblShipYTD_LY = dtTemp.Rows(i).Item("ShipYTDValueLY")
                    dblShipMTD_LY = dtTemp.Rows(i).Item("ShipMTDValueLY")

                    dblT2ShipYTD_CY += dblShipYTD_CY : dblT2ShipMTD_CY += dblShipMTD_CY
                    dblT2ShipYTD_LY += dblShipYTD_LY : dblT2ShipMTD_LY += dblShipMTD_LY

                    dblT1ShipYTD_CY += dblShipYTD_CY : dblT1ShipMTD_CY += dblShipMTD_CY
                    dblT1ShipYTD_LY += dblShipYTD_LY : dblT1ShipMTD_LY += dblShipMTD_LY

                    dblGShipYTD_CY += dblShipYTD_CY : dblGShipMTD_CY += dblShipMTD_CY
                    dblGShipYTD_LY += dblShipYTD_LY : dblGShipMTD_LY += dblShipMTD_LY

                    dblGrowthYTD = 0 : dblGrowthMTD = 0
                    If dblShipYTD_CY > 0 And dblShipYTD_LY > 0 Then
                        dblGrowthYTD = System.Math.Round((dblShipYTD_CY - dblShipYTD_LY) * 100 / dblShipYTD_LY, 0)
                    End If
                    If dblShipMTD_CY > 0 And dblShipMTD_LY > 0 Then
                        dblGrowthMTD = System.Math.Round((dblShipMTD_CY - dblShipMTD_LY) * 100 / dblShipMTD_LY, 0)
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 1 -----------------------------------------------
                    If Trim(strGroupID1) <> "" And Not blnGroup1Printed Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' align='left' valign='top' class='GroupBorderLeft BorderRight BorderTopSilver questions Bold'>" & Trim(strGroupName1) & "</td>")
                        For k = 1 To 6
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(k = 6, "GroupBorderRight", "BorderRight") & " BorderTopSilver questions Bold'>&nbsp;</td>")
                        Next
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        blnGroup1Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 2 -----------------------------------------------
                    If Trim(strGroupName2) <> "" And Not blnGroup2Printed And intGroup3Count > 1 Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='GroupBorderLeft " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' align='left' valign='top' class='BorderRight " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>" & Trim(strGroupName2) & "</td>")
                        For k = 1 To 6
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(k = 6, "GroupBorderRight", "BorderRight") & " " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;</td>")
                        Next
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        blnGroup2Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Details ------------------------------------------------------
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3)
                    strDrillAnchor = GetAnchorStringMIS084(strGroupString)

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    If intGroup3Count > 1 Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='GroupBorderLeft BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questions'>" & strDrillAnchor & IIf(Trim(dtTemp.Rows(i).Item("GroupName3")) = "", Trim(dtTemp.Rows(i).Item("GroupName2")), Trim(dtTemp.Rows(i).Item("GroupName3"))) & "</a>&nbsp;</td>")
                    Else
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='GroupBorderLeft " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='38%' align='left' valign='top' class='" & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strDrillAnchor _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName2"))) _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "" Or Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", " - ") _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName3"))) _
                            & "</a>&nbsp;</td>")
                    End If
                    strAnchor = GetAnchorStringMIS088("21~65|2~" & strCYYearStart & "|3~" & strCYMonthEnd & "|" & strGroupString, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & IIf(dblShipYTD_CY > 0, strAnchor & Format(dblShipYTD_CY, "##,##0;(##,###)"), "&nbsp;") & "</a></td>")

                    strAnchor = GetAnchorStringMIS088("21~65|2~" & strLYYearStart & "|3~" & strLYMonthEnd & "|" & strGroupString, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & IIf(dblShipYTD_LY > 0, strAnchor & Format(dblShipYTD_LY, "##,##0;(##,###)"), "&nbsp;") & "</a></td>")

                    strAnchor = GetAnchorStringMIS088("21~65|2~" & strCYMonthStart & "|3~" & strCYMonthEnd & "|" & strGroupString, True)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & IIf(dblShipMTD_CY > 0, strAnchor & Format(dblShipMTD_CY, "##,##0;(##,###)"), "&nbsp;") & "</a></td>")

                    strAnchor = GetAnchorStringMIS088("21~65|2~" & strLYMonthStart & "|3~" & strLYMonthEnd & "|" & strGroupString, True)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & IIf(dblShipMTD_LY > 0, strAnchor & Format(dblShipMTD_LY, "##,##0;(##,###)"), "&nbsp;") & "</a></td>")

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & IIf(dblGrowthMTD <> 0, Format(dblGrowthMTD, "##,##0;(##,##0)") & "%", "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " GroupBorderRight questions'>" & IIf(dblGrowthYTD <> 0, Format(dblGrowthYTD, "##,##0;(##,##0)") & "%", "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                    ' -------------------------------------------------------------------------

                    i += 1 : intT2Count += 1
                End While       ' Detail Loop
                ' ---- Print Group 2 Footer - Totals --------------------------------------
                If Trim(strGroupName2) <> "" Then
                    dblGrowthYTD = 0 : dblGrowthMTD = 0
                    If dblT2ShipYTD_CY > 0 And dblT2ShipYTD_LY > 0 Then
                        dblGrowthYTD = System.Math.Round((dblT2ShipYTD_CY - dblT2ShipYTD_LY) * 100 / dblT2ShipYTD_LY, 0)
                    End If
                    If dblT2ShipMTD_CY > 0 And dblT2ShipMTD_LY > 0 Then
                        dblGrowthMTD = System.Math.Round((dblT2ShipMTD_CY - dblT2ShipMTD_LY) * 100 / dblT2ShipMTD_LY, 0)
                    End If
                End If

                If Trim(strGroupName2) <> "" And intT2Count > 1 Then
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2)
                    strDrillAnchor = GetAnchorStringMIS084(strGroupString)

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='GroupBorderLeft BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strDrillAnchor & "Sub Total</a>&nbsp;</td>")

                    strAnchor = GetAnchorStringMIS088("21~65|2~" & strCYYearStart & "|3~" & strCYMonthEnd & "|" & strGroupString, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT2ShipYTD_CY > 0, Format(dblT2ShipYTD_CY, "##,##0;(##,###)"), "&nbsp;") & "</a></td>")

                    strAnchor = GetAnchorStringMIS088("21~65|2~" & strLYYearStart & "|3~" & strLYMonthEnd & "|" & strGroupString, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT2ShipYTD_LY > 0, Format(dblT2ShipYTD_LY, "##,##0;(##,###)"), "&nbsp;") & "</a></td>")

                    strAnchor = GetAnchorStringMIS088("21~65|2~" & strCYMonthStart & "|3~" & strCYMonthEnd & "|" & strGroupString, True)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT2ShipMTD_CY > 0, Format(dblT2ShipMTD_CY, "##,##0;(##,###)"), "&nbsp;") & "</a></td>")

                    strAnchor = GetAnchorStringMIS088("21~65|2~" & strLYMonthStart & "|3~" & strLYMonthEnd & "|" & strGroupString, True)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT2ShipMTD_LY > 0, Format(dblT2ShipMTD_LY, "##,##0;(##,###)"), "&nbsp;") & "</a></td>")

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & IIf(dblGrowthMTD <> 0, Format(dblGrowthMTD, "##,##0;(##,##0)") & "%", "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop GroupBorderRight questions'>" & IIf(dblGrowthYTD <> 0, Format(dblGrowthYTD, "##,##0;(##,##0)") & "%", "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

                End If
                intT1Count += 1
                ' -------------------------------------------------------------------------
            Loop       ' Group Loop
            ' ---- Print Group 1 Footer - Totals --------------------------------------
            If Trim(strGroupName1) <> "" Then
                dblGrowthYTD = 0 : dblGrowthMTD = 0
                If dblT1ShipYTD_CY > 0 And dblT1ShipYTD_LY > 0 Then
                    dblGrowthYTD = System.Math.Round((dblT1ShipYTD_CY - dblT1ShipYTD_LY) * 100 / dblT1ShipYTD_LY, 0)
                End If
                If dblT2ShipMTD_CY > 0 And dblT2ShipMTD_LY > 0 Then
                    dblGrowthMTD = System.Math.Round((dblT1ShipMTD_CY - dblT1ShipMTD_LY) * 100 / dblT1ShipMTD_LY, 0)
                End If
            End If

            If Trim(strGroupName1) <> "" And intT1Count > 1 Then
                strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1)
                strDrillAnchor = GetAnchorStringMIS084(strGroupString)

                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='GroupBorderLeft BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='38%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & strDrillAnchor & "Total</a>&nbsp;</td>")

                strAnchor = GetAnchorStringMIS088("21~65|2~" & strCYYearStart & "|3~" & strCYMonthEnd & "|" & strGroupString, False)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT1ShipYTD_CY > 0, Format(dblT1ShipYTD_CY, "##,##0;(##,###)"), "&nbsp;") & "</a></td>")

                strAnchor = GetAnchorStringMIS088("21~65|2~" & strLYYearStart & "|3~" & strLYMonthEnd & "|" & strGroupString, False)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT1ShipYTD_LY > 0, Format(dblT1ShipYTD_LY, "##,##0;(##,###)"), "&nbsp;") & "</a></td>")

                strAnchor = GetAnchorStringMIS088("21~65|2~" & strCYMonthStart & "|3~" & strCYMonthEnd & "|" & strGroupString, True)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT1ShipMTD_CY > 0, Format(dblT1ShipMTD_CY, "##,##0;(##,###)"), "&nbsp;") & "</a></td>")

                strAnchor = GetAnchorStringMIS088("21~65|2~" & strLYMonthStart & "|3~" & strLYMonthEnd & "|" & strGroupString, True)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT1ShipMTD_LY > 0, Format(dblT1ShipMTD_LY, "##,##0;(##,###)"), "&nbsp;") & "</a></td>")

                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & IIf(dblGrowthMTD <> 0, Format(dblGrowthMTD, "##,##0;(##,##0)") & "%", "&nbsp;") & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop GroupBorderRight questions'>" & IIf(dblGrowthYTD <> 0, Format(dblGrowthYTD, "##,##0;(##,##0)") & "%", "&nbsp;") & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

            End If
            ' -------------------------------------------------------------------------
        End While       ' Group Loop

        '' ---- Print Summary - Grand Totals ---------------------------------------
        dblGrowthYTD = 0 : dblGrowthMTD = 0
        If dblGShipYTD_CY > 0 And dblGShipYTD_LY > 0 Then
            dblGrowthYTD = System.Math.Round((dblGShipYTD_CY - dblGShipYTD_LY) * 100 / dblGShipYTD_LY, 0)
        End If
        If dblShipMTD_CY > 0 And dblShipMTD_LY > 0 Then
            dblGrowthMTD = System.Math.Round((dblGShipMTD_CY - dblGShipMTD_LY) * 100 / dblGShipMTD_LY, 0)
        End If

        strDrillAnchor = GetAnchorStringMIS084("")

        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='40%' colspan='3' align='left' valign='top' class='GroupBorderLeft GroupBorderTop GroupBorderBottom BorderTopSilver BorderRightWhite questions Bold'>" & strDrillAnchor & "Grand Total</a>&nbsp;</td>")

        strAnchor = GetAnchorStringMIS088("21~65|2~" & strCYYearStart & "|3~" & strCYMonthEnd, False)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='GroupBorderTop BorderTopSilver GroupBorderBottom BorderRightWhite questions Bold'>" & strAnchor & IIf(dblGShipYTD_CY > 0, Format(dblGShipYTD_CY, "##,##0;(##,###)"), "&nbsp;") & "</a></td>")

        strAnchor = GetAnchorStringMIS088("21~65|2~" & strLYYearStart & "|3~" & strLYMonthEnd, False)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='GroupBorderTop BorderTopSilver GroupBorderBottom BorderRightWhite questions Bold'>" & strAnchor & IIf(dblGShipYTD_LY > 0, Format(dblGShipYTD_LY, "##,##0;(##,###)"), "&nbsp;") & "</a></td>")

        strAnchor = GetAnchorStringMIS088("21~65|2~" & strCYMonthStart & "|3~" & strCYMonthEnd, True)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='GroupBorderTop BorderTopSilver GroupBorderBottom BorderRightWhite questions Bold'>" & strAnchor & IIf(dblGShipMTD_CY > 0, Format(dblGShipMTD_CY, "##,##0;(##,###)"), "&nbsp;") & "</a></td>")

        strAnchor = GetAnchorStringMIS088("21~65|2~" & strLYMonthStart & "|3~" & strLYMonthEnd, True)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='GroupBorderTop BorderTopSilver GroupBorderBottom BorderRightWhite questions Bold'>" & strAnchor & IIf(dblGShipMTD_LY > 0, Format(dblGShipMTD_LY, "##,##0;(##,###)"), "&nbsp;") & "</a></td>")

        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='GroupBorderTop BorderTopSilver GroupBorderBottom BorderRightWhite questions Bold'>" & IIf(dblGrowthMTD <> 0, Format(dblGrowthMTD, "##,##0;(##,##0)") & "%", "&nbsp;") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='GroupBorderTop BorderTopSilver GroupBorderBottom GroupBorderRight questions Bold'>" & IIf(dblGrowthYTD <> 0, Format(dblGrowthYTD, "##,##0;(##,##0)") & "%", "&nbsp;") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr></table>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</td></tr>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td colspan='2' class='FourPX'>&nbsp;</td></tr>")
        ' -------------------------------------------------------------------------

        ' ----- Create Graph ---------------------------------------------------
        If MISReportFx.blnDownloadGraph AndAlso MISReportFx.OpenMode > 5 Then ' for download only
            Dim chart As MISChart
            chart = New MISChart("MIS084A", dtTemp, arrParamString)
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td>" & chart.GetImageTag() & "</td></tr>")
        End If
        '-----------------------------------------------------------------------
    End Sub
    Public Function GenerateBussinessRevenueQuery() As String
        Dim i As Int16
        Dim strSQL, strSequel As String
        ' ---- Build Query ----------------------------------------------
        strSQL = " Select " & _
            " " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, " & _
            " ShipMTDValueCY = SUM(Case When dbo.CDateInt(" & strDateField & ",6) = dbo.CDateInt('" & dtCYMonth.ToString("dd-MMM-yyyy") & "',6) Then POMIS.Value * ISNULL(gdCurr.ConvUS,1) Else 0 End), " & _
            " ShipYTDValueCY = SUM(Case When dbo.CDateInt(" & strDateField & ",6) BETWEEN dbo.CDateInt('" & dtCYStart.ToString("dd-MMM-yyyy") & "',6) And dbo.CDateInt('" & dtCYMonth.ToString("dd-MMM-yyyy") & "',6) Then POMIS.Value  * ISNULL(gdCurr.ConvUS,1) Else 0 End), " & _
            " ShipMTDValueLY = SUM(Case When dbo.CDateInt(" & strDateField & ",6) = dbo.CDateInt('" & dtLYMonth.ToString("dd-MMM-yyyy") & "',6) Then POMIS.Value * ISNULL(gdCurr.ConvUS,1) Else 0 End)," & _
            " ShipYTDValueLY = SUM(Case When dbo.CDateInt(" & strDateField & ",6) BETWEEN dbo.CDateInt('" & dtLYStart.ToString("dd-MMM-yyyy") & "',6) And dbo.CDateInt('" & dtLYMonth.ToString("dd-MMM-yyyy") & "',6) Then POMIS.Value  * ISNULL(gdCurr.ConvUS,1) Else 0 End) " & _
            " From POMISSummary POMIS " & _
            " Inner Join POHdr on POHdr.pRowID = POMIS.POID " & _
            " Inner Join POItemHdr on POItemHdr.pRowID = POMIS.POItemHdrID " & _
            " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'') " & _
            " 	    And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
            " 			    Where gdCurr1.GenRowID = gdCurr.GenRowID " & _
            "                   And gdCurr1.ConvUS > 0 And gdCurr1.ConvDate <= POMIS.Dt " & _
            "           Order by ConvDate Desc) " & _
            " " & strJoinON & " " & _
            " Where POMIS.Status = 65 " & _
            "       And dbo.CDateInt(" & strDateField & ",6) BETWEEN dbo.CDateInt('" & dtLYStart.ToString("dd-MMM-yyyy") & "',6) " & _
            "               And dbo.CDateInt('" & dtCYMonth.ToString("dd-MMM-yyyy") & "',6) "

        strSQL &= " And " & MISReportFx.POFxn.GetUserInPOTeamCount(, , MISReportFx.ContactType, MISReportFx.UserID, MISReportFx.IsSrMgmt, MISReportFx.ContactID, MISReportFx.AssoContactID) & " > 0 "
        ' ---------------------------------------------------------------

        ' -- PO Types ---------------------------------------------------
        If Val(arrParamString(22)) > 0 Then
            If Val(arrParamString(22)) = 1 Then
                strSQL &= " And Convert(int, POHdr.POType) <= 1 "
            Else
                strSQL &= " And Convert(int, POHdr.POType) = " & Val(arrParamString(22)) & " "
            End If
        End If
        strSQL &= " And Convert(int, POHdr.POType) < 50 "
        If Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then
            strSQL &= " And Convert(int, POHdr.POType) in (" & Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) & ") "
        End If
        ' ---------------------------------------------------------------

        '' --- Handling Filter Criteria ---------------------------------
        ' Customer; Buyer; Department; Customer Country
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CustomerID", arrParamString(81))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.BuyerID", arrParamString(83))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.DeptID", arrParamString(84))

        ' Customer Country
        strValue = "POHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.CustomerID And aAddr.AddrType = '01' ##WHERE##) "
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(85), strValue)

        ' Vendor; Vendor Contact; Vendor Country; Vendor Zone
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.VendorID", arrParamString(82))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MerchID", arrParamString(86))
        ' Vendor Country
        strValue = "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE##) "
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(87), strValue)
        ' Vendor Zone
        strValue = "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE##) "
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.ZoneID", arrParamString(88), strValue)

        ' Product Category
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
            " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.chrVal1", arrParamString(89), strValue)

        ' Product Sub-Category
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdProd.chrVal3", arrParamString(90), strValue)

        ' Product
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ProdID", arrParamString(91), strValue)

        ' Team; MR; QR; LR; QPA
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.TeamID", arrParamString(92))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MRTeam", arrParamString(93))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.QRID", arrParamString(94))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.LRID", arrParamString(95))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.QPAID", arrParamString(96))

        ' Season; Currency; Price Term; Payment Term; Shipment Term
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.SeasonID", arrParamString(97))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CurrencyID", arrParamString(98))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.PriceTermID", arrParamString(99))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.PaymentID", arrParamString(100))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.ShipmentTerms", arrParamString(101))

        ' Base Material Category
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join vwItemMstMaterials ItmMat on ItmMat.ItemID = POItemDtl.ItemID " & _
            " Inner Join MaterialMst mm On mm.pRowID = ItmMat.MaterialID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("mm.CategoryID", arrParamString(102), strValue)

        ' Base Material
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join vwItemMstMaterials ItmMat on ItmMat.ItemID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItmMat.MaterialID", arrParamString(103), strValue)

        ' Production Route
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.TnAID", arrParamString(104), strValue)

        ' Composition
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ComposID", arrParamString(105), strValue)


        ' Quota Category
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.QCatgID", arrParamString(106), strValue)

        ' Ship Via
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.ShipModeID", arrParamString(107))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfLoadingID", arrParamString(108))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfDischargeID", arrParamString(109))

        ' Project Name
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.ProjectName", arrParamString(110))

        '' 111 - Company
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.Companyid", arrParamString(111))

        ' Team Coordinator
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("th.CoUserID", arrParamString(112), "POHdr.TeamID in (Select th.pRowID From TeamHdr th " & _
            " Where th.pRowID = POHdr.TeamID ##WHERE##)")
        ' -- End - Selection Criteria ----------------------------

        ' -- Group by --------------------------------------------
        strValue = ""
        For i = 0 To 2
            If Trim(strXValueIDs(i)) <> "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & Trim(strXValueIDs(i))
            If Trim(strXValue(i)) <> "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & Trim(strXValue(i))
        Next
        If Trim(strValue) <> "" Then strSQL &= " Group by " & strValue & " "
        ' -- End - Group by --------------------------------------

        ' -- Finalize Query --------------------------------------
        strSequel = " Select IsNull(tbl.GroupID1,'') As GroupID1, IsNull(tbl.GroupName1,'') As GroupName1, IsNull(tbl.GroupID2,'') As GroupID2, IsNull(tbl.GroupName2,'') As GroupName2, IsNull(tbl.GroupID3,'') As GroupID3, IsNull(tbl.GroupName3,'') As GroupName3, " & _
            " tbl.ShipMTDValueCY, tbl.ShipYTDValueCY, tbl.ShipMTDValueLY, tbl.ShipYTDValueLY " & _
            " From (" & strSQL & ") tbl " & _
            " Where tbl.ShipMTDValueCY + tbl.ShipYTDValueCY + tbl.ShipMTDValueLY + tbl.ShipYTDValueLY > 0 " & _
            " Order by tbl.GroupName1, tbl.GroupName2, tbl.GroupName3  "
        ' ---------------------------------------------------------------
        Return strSequel
    End Function
    Private Function GetAnchorStringMIS088(ByVal ReplaceStringValue As String, Optional ByVal Detail As Boolean = False)
        Dim strAnchorString, strDrillParamInfo, strDrillParamText, strDrillFullText As String

        If MISReportFx.OpenMode > 5 Then Return ""

        ' ---- Initialize Values for Drill ----------------------------------------
        strDrillParamInfo = "" : strDrillParamText = "" : strDrillFullText = ""
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") _
            & "0~MIS088|24~0|25~1|26~|27~|28~|29~1|30~0" _
            & "|31~" & Val(arrParamString(27)) _
            & "|38~" & IIf(Detail, 7, 0)
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & "7" & Chr(34) & ", " _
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

#Region " On-time Deliveries "
    Public Sub GenerateOnTimeDeliveries()
        ' ============== Fetch Data ======================================================================
        ' ---- Build Query ----------------------------------------------
        strQry = GenerateOnTimeDeliveriesQuery()
        ' ---------------------------------------------------------------

        ' -- Execute Query ----------------------------------------------
        Dim dtTemp As DataTable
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
        ' -- Generate XML -----------------------------------------------
        If MISReportFx.OpenMode = 10 Then
            MISReportFx.MakeFileXML(MISReportFx.OpenMode, dtTemp)
            MISReportFx.Status = MISReports.enumStatus.Completed
            Exit Sub
        End If
        ' ---------------------------------------------------------------
        ' ================================================================================================
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td colspan='2' align='center' valign='top'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
        If MISReportFx.RepID = "MIS084" Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='GroupHead'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='11' align=left valign=middle class=''>On-Time Deliveries</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        End If

        ' -- Format Report ----------------------------------------------
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='60%' colspan='3' align=center valign=middle class='silver GroupBorderLeft GroupBorderTop BorderRightWhite questions Bold'>" & Trim(strReportCaption) & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' colspan='2' align=center valign=middle class='silver GroupBorderTop BorderRightWhite questions Bold'>Shipped<br />during the period<br />" & Format(dtCYStart, "MMM yyyy") & "<br />to " & Format(dtCYMonth, "MMM yyyy") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' colspan='2' align=center valign=middle class='silver GroupBorderTop BorderRightWhite questions Bold'>Shipped<br />during the period<br />" & Format(dtLYStart, "MMM yyyy") & "<br />to " & Format(dtLYMonth, "MMM yyyy") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' colspan='2' align=center valign=middle class='silver GroupBorderTop BorderRightWhite questions Bold'>Shipped<br />during the month<br />" & Format(dtCYMonth, "MMM yyyy") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' colspan='2' align=center valign=middle class='silver GroupBorderTop GroupBorderRight questions Bold'>Shipped<br />during the month<br />" & Format(dtLYMonth, "MMM yyyy") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        ' ---------------------------------------------------------------

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='11' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------

        Dim i, k, intT1Count, intT2Count, intGroup3Count As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strDrillAnchor, strAnchor, strGroupString As String
        Dim dblShipYTD_CY, dblShipMTD_CY, dblShipYTD_LY, dblShipMTD_LY, dblShipYTD_CY_OT, dblShipMTD_CY_OT, dblShipYTD_LY_OT, dblShipMTD_LY_OT As Double
        Dim dblT2ShipYTD_CY, dblT2ShipMTD_CY, dblT2ShipYTD_LY, dblT2ShipMTD_LY, dblT2ShipYTD_CY_OT, dblT2ShipMTD_CY_OT, dblT2ShipYTD_LY_OT, dblT2ShipMTD_LY_OT As Double
        Dim dblT1ShipYTD_CY, dblT1ShipMTD_CY, dblT1ShipYTD_LY, dblT1ShipMTD_LY, dblT1ShipYTD_CY_OT, dblT1ShipMTD_CY_OT, dblT1ShipYTD_LY_OT, dblT1ShipMTD_LY_OT As Double
        Dim dblGShipYTD_CY, dblGShipMTD_CY, dblGShipYTD_LY, dblGShipMTD_LY, dblGShipYTD_CY_OT, dblGShipMTD_CY_OT, dblGShipYTD_LY_OT, dblGShipMTD_LY_OT As Double
        Dim dblPageYTD_CY_OT, dblPageMTD_CY_OT, dblPageYTD_LY_OT, dblPageMTD_LY_OT As Double
        Dim blnGroup1Printed, blnGroup2Printed As Boolean

        i = 0 : dblGShipYTD_CY = 0 : dblGShipMTD_CY = 0 : dblGShipYTD_LY = 0 : dblGShipMTD_LY = 0
        dblGShipYTD_CY_OT = 0 : dblGShipMTD_CY_OT = 0 : dblGShipYTD_LY_OT = 0 : dblGShipMTD_LY_OT = 0
        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : blnGroup1Printed = False
            intT1Count = 0 : dblT1ShipYTD_CY = 0 : dblT1ShipMTD_CY = 0 : dblT1ShipYTD_LY = 0 : dblT1ShipMTD_LY = 0
            dblT1ShipYTD_CY_OT = 0 : dblT1ShipMTD_CY_OT = 0 : dblT1ShipYTD_LY_OT = 0 : dblT1ShipMTD_LY_OT = 0

            Do While i < dtTemp.Rows.Count             ' Group 2 Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit Do
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : blnGroup2Printed = False
                intT2Count = 0 : dblT2ShipYTD_CY = 0 : dblT2ShipMTD_CY = 0 : dblT2ShipYTD_LY = 0 : dblT2ShipMTD_LY = 0
                dblT2ShipYTD_CY_OT = 0 : dblT2ShipMTD_CY_OT = 0 : dblT2ShipYTD_LY_OT = 0 : dblT2ShipMTD_LY_OT = 0
                intGroup3Count = dtTemp.Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ").Length

                While i < dtTemp.Rows.Count     ' Detail Loop
                    If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Then Exit While
                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))

                    ' ---- Get Values into Variables ------------------------------------------
                    dblShipYTD_CY = dtTemp.Rows(i).Item("ShipYTDValueCY")
                    dblShipMTD_CY = dtTemp.Rows(i).Item("ShipMTDValueCY")
                    dblShipYTD_LY = dtTemp.Rows(i).Item("ShipYTDValueLY")
                    dblShipMTD_LY = dtTemp.Rows(i).Item("ShipMTDValueLY")

                    dblShipYTD_CY_OT = dtTemp.Rows(i).Item("OTShipYTDValueCY")
                    dblShipMTD_CY_OT = dtTemp.Rows(i).Item("OTShipMTDValueCY")
                    dblShipYTD_LY_OT = dtTemp.Rows(i).Item("OTShipYTDValueLY")
                    dblShipMTD_LY_OT = dtTemp.Rows(i).Item("OTShipMTDValueLY")

                    dblT2ShipYTD_CY += dblShipYTD_CY : dblT2ShipMTD_CY += dblShipMTD_CY
                    dblT2ShipYTD_LY += dblShipYTD_LY : dblT2ShipMTD_LY += dblShipMTD_LY
                    dblT2ShipYTD_CY_OT += dblShipYTD_CY_OT : dblT2ShipMTD_CY_OT += dblShipMTD_CY_OT
                    dblT2ShipYTD_LY_OT += dblShipYTD_LY_OT : dblT2ShipMTD_LY_OT += dblShipMTD_LY_OT

                    dblT1ShipYTD_CY += dblShipYTD_CY : dblT1ShipMTD_CY += dblShipMTD_CY
                    dblT1ShipYTD_LY += dblShipYTD_LY : dblT1ShipMTD_LY += dblShipMTD_LY
                    dblT1ShipYTD_CY_OT += dblShipYTD_CY_OT : dblT1ShipMTD_CY_OT += dblShipMTD_CY_OT
                    dblT1ShipYTD_LY_OT += dblShipYTD_LY_OT : dblT1ShipMTD_LY_OT += dblShipMTD_LY_OT

                    dblGShipYTD_CY += dblShipYTD_CY : dblGShipMTD_CY += dblShipMTD_CY
                    dblGShipYTD_LY += dblShipYTD_LY : dblGShipMTD_LY += dblShipMTD_LY
                    dblGShipYTD_CY_OT += dblShipYTD_CY_OT : dblGShipMTD_CY_OT += dblShipMTD_CY_OT
                    dblGShipYTD_LY_OT += dblShipYTD_LY_OT : dblGShipMTD_LY_OT += dblShipMTD_LY_OT

                    dblPageYTD_CY_OT = 0 : dblPageMTD_CY_OT = 0 : dblPageYTD_LY_OT = 0 : dblPageMTD_LY_OT = 0
                    If dblShipYTD_CY > 0 And dblShipYTD_CY_OT > 0 Then
                        dblPageYTD_CY_OT = System.Math.Round(dblShipYTD_CY_OT * 100 / dblShipYTD_CY, 0)
                    End If
                    If dblShipMTD_CY > 0 And dblShipMTD_CY_OT > 0 Then
                        dblPageMTD_CY_OT = System.Math.Round(dblShipMTD_CY_OT * 100 / dblShipMTD_CY, 0)
                    End If
                    If dblShipYTD_LY > 0 And dblShipYTD_LY_OT > 0 Then
                        dblPageYTD_LY_OT = System.Math.Round(dblShipYTD_LY_OT * 100 / dblShipYTD_LY, 0)
                    End If
                    If dblShipMTD_LY > 0 And dblShipMTD_LY_OT > 0 Then
                        dblPageMTD_LY_OT = System.Math.Round(dblShipMTD_LY_OT * 100 / dblShipMTD_LY, 0)
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 1 -----------------------------------------------
                    If Trim(strGroupID1) <> "" And Not blnGroup1Printed Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' width='40%' align='left' valign='top' class='GroupBorderLeft BorderRight BorderTopSilver questions Bold'>" & Trim(strGroupName1) & "</td>")
                        For k = 1 To 8
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(k = 8, "GroupBorderRight", "BorderRight") & " BorderTopSilver questions Bold'>&nbsp;</td>")
                        Next
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        blnGroup1Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 2 -----------------------------------------------
                    If Trim(strGroupID2) <> "" And Not blnGroup2Printed And intGroup3Count > 1 Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='left' valign='top' class='GroupBorderLeft " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='38%' align='left' valign='top' class='BorderRight " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>" & Trim(strGroupName2) & "</td>")
                        For k = 1 To 8
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(k = 8, "GroupBorderRight", "BorderRight") & " " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;</td>")
                        Next
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        blnGroup2Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Details ------------------------------------------------------
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3)
                    strDrillAnchor = GetAnchorStringMIS084(strGroupString)

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    If intGroup3Count > 1 Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='GroupBorderLeft BorderTop questions'>&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questions'>&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questions'>" & strDrillAnchor & IIf(Trim(dtTemp.Rows(i).Item("GroupName3")) = "", Trim(dtTemp.Rows(i).Item("GroupName2")), Trim(dtTemp.Rows(i).Item("GroupName3"))) & "</a>&nbsp;</td>")
                    Else
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='GroupBorderLeft " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions'>&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='38%' align='left' valign='top' class='" & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strDrillAnchor _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName2"))) _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "" Or Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", " - ") _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupName3")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName3"))) _
                            & "&nbsp;</td>")
                    End If

                    strAnchor = GetAnchorStringMIS088("21~65|2~" & strCYYearStart & "|3~" & strCYMonthEnd & "|" & strGroupString, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='9%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & IIf(dblShipYTD_CY > 0, strAnchor & Format(dblShipYTD_CY, "##,##0;(##,###)"), "&nbsp;") & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & IIf(dblShipYTD_CY > 0, strAnchor & Format(dblPageYTD_CY_OT, "##,##0;(##,###)") & "%", "&nbsp;") & "</a></a></td>")

                    strAnchor = GetAnchorStringMIS088("21~65|2~" & strLYYearStart & "|3~" & strLYMonthEnd & "|" & strGroupString, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='9%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & IIf(dblShipYTD_LY > 0, strAnchor & Format(dblShipYTD_LY, "##,##0;(##,###)"), "&nbsp;") & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & IIf(dblShipYTD_LY > 0, strAnchor & Format(dblPageYTD_LY_OT, "##,##0;(##,###)") & "%", "&nbsp;") & "</td>")

                    strAnchor = GetAnchorStringMIS088("21~65|2~" & strCYMonthStart & "|3~" & strCYMonthEnd & "|" & strGroupString, True)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='9%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & IIf(dblShipMTD_CY > 0, strAnchor & Format(dblShipMTD_CY, "##,##0;(##,###)"), "&nbsp;") & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & IIf(dblShipMTD_CY > 0, strAnchor & Format(dblPageMTD_CY_OT, "##,##0;(##,###)") & "%", "&nbsp;") & "</a></td>")

                    strAnchor = GetAnchorStringMIS088("21~65|2~" & strLYMonthStart & "|3~" & strLYMonthEnd & "|" & strGroupString, True)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='9%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & IIf(dblShipMTD_LY > 0, strAnchor & Format(dblShipMTD_LY, "##,##0;(##,###)"), "&nbsp;") & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " GroupBorderRight questions'>" & IIf(dblShipMTD_LY > 0, strAnchor & Format(dblPageMTD_LY_OT, "##,##0;(##,###)") & "%", "&nbsp;") & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                    ' -------------------------------------------------------------------------

                    i += 1 : intT2Count += 1
                End While       ' Detail Loop
                ' ---- Print Group 2 Footer - Totals --------------------------------------
                If Trim(strGroupName2) <> "" Then
                    dblPageYTD_CY_OT = 0 : dblPageMTD_CY_OT = 0 : dblPageYTD_LY_OT = 0 : dblPageMTD_LY_OT = 0
                    If dblT2ShipYTD_CY > 0 And dblT2ShipYTD_CY_OT > 0 Then
                        dblPageYTD_CY_OT = System.Math.Round(dblT2ShipYTD_CY_OT * 100 / dblT2ShipYTD_CY, 0)
                    End If
                    If dblT2ShipMTD_CY > 0 And dblT2ShipMTD_CY_OT > 0 Then
                        dblPageMTD_CY_OT = System.Math.Round(dblT2ShipMTD_CY_OT * 100 / dblT2ShipMTD_CY, 0)
                    End If
                    If dblT2ShipYTD_LY > 0 And dblT2ShipYTD_LY_OT > 0 Then
                        dblPageYTD_LY_OT = System.Math.Round(dblT2ShipYTD_LY_OT * 100 / dblT2ShipYTD_LY, 0)
                    End If
                    If dblT2ShipMTD_LY > 0 And dblT2ShipMTD_LY_OT > 0 Then
                        dblPageMTD_LY_OT = System.Math.Round(dblT2ShipMTD_LY_OT * 100 / dblT2ShipMTD_LY, 0)
                    End If
                End If

                If Trim(strGroupName2) <> "" And intT2Count > 1 Then
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2)
                    strDrillAnchor = GetAnchorStringMIS084(strGroupString)

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeft BorderTop questions'>&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questions'>&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strDrillAnchor & "Sub Total</a>&nbsp;</td>")

                    strAnchor = GetAnchorStringMIS088("21~65|2~" & strCYYearStart & "|3~" & strCYMonthEnd & "|" & strGroupString, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='9%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & IIf(dblT2ShipYTD_CY > 0, strAnchor & Format(dblT2ShipYTD_CY, "##,##0;(##,###)"), "&nbsp;") & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & IIf(dblT2ShipYTD_CY > 0, strAnchor & Format(dblPageYTD_CY_OT, "##,##0;(##,###)") & "%", "&nbsp;") & "</a></td>")

                    strAnchor = GetAnchorStringMIS088("21~65|2~" & strLYYearStart & "|3~" & strLYMonthEnd & "|" & strGroupString, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='9%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & IIf(dblT2ShipYTD_LY > 0, strAnchor & Format(dblT2ShipYTD_LY, "##,##0;(##,###)"), "&nbsp;") & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & IIf(dblT2ShipYTD_LY > 0, strAnchor & Format(dblPageYTD_LY_OT, "##,##0;(##,###)") & "%", "&nbsp;") & "</a></td>")

                    strAnchor = GetAnchorStringMIS088("21~65|2~" & strCYMonthStart & "|3~" & strCYMonthEnd & "|" & strGroupString, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='9%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & IIf(dblT2ShipMTD_CY > 0, strAnchor & Format(dblT2ShipMTD_CY, "##,##0;(##,###)"), "&nbsp;") & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & IIf(dblT2ShipMTD_CY > 0, strAnchor & Format(dblPageMTD_CY_OT, "##,##0;(##,###)") & "%", "&nbsp;") & "</a></td>")

                    strAnchor = GetAnchorStringMIS088("21~65|2~" & strLYMonthStart & "|3~" & strLYMonthEnd & "|" & strGroupString, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='9%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & IIf(dblT2ShipMTD_LY > 0, strAnchor & Format(dblT2ShipMTD_LY, "##,##0;(##,###)"), "&nbsp;") & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' nowrap align=right valign='top' class='BorderTop GroupBorderRight questions Bold'>" & IIf(dblT2ShipMTD_LY > 0, strAnchor & Format(dblPageMTD_LY_OT, "##,##0;(##,###)") & "%", "&nbsp;") & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

                End If
                intT1Count += 1
                ' -------------------------------------------------------------------------
            Loop       ' Group Loop
            ' ---- Print Group 1 Footer - Totals --------------------------------------
            If Trim(strGroupName1) <> "" Then
                dblPageYTD_CY_OT = 0 : dblPageMTD_CY_OT = 0 : dblPageYTD_LY_OT = 0 : dblPageMTD_LY_OT = 0
                If dblT1ShipYTD_CY > 0 And dblT1ShipYTD_CY_OT > 0 Then
                    dblPageYTD_CY_OT = System.Math.Round(dblT1ShipYTD_CY_OT * 100 / dblT1ShipYTD_CY, 0)
                End If
                If dblT1ShipMTD_CY > 0 And dblT1ShipMTD_CY_OT > 0 Then
                    dblPageMTD_CY_OT = System.Math.Round(dblT1ShipMTD_CY_OT * 100 / dblT1ShipMTD_CY, 0)
                End If
                If dblT1ShipYTD_LY > 0 And dblT1ShipYTD_LY_OT > 0 Then
                    dblPageYTD_LY_OT = System.Math.Round(dblT1ShipYTD_LY_OT * 100 / dblT1ShipYTD_LY, 0)
                End If
                If dblT1ShipMTD_LY > 0 And dblT1ShipMTD_LY_OT > 0 Then
                    dblPageMTD_LY_OT = System.Math.Round(dblT1ShipMTD_LY_OT * 100 / dblT1ShipMTD_LY, 0)
                End If
            End If

            If Trim(strGroupName1) <> "" And intT1Count > 1 Then
                strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1)
                strDrillAnchor = GetAnchorStringMIS084(strGroupString)

                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeft BorderTop questions'>&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='38%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strDrillAnchor & "Total</a>&nbsp;</td>")

                strAnchor = GetAnchorStringMIS088("21~65|2~" & strCYYearStart & "|3~" & strCYMonthEnd & "|" & strGroupString, False)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='9%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & IIf(dblT1ShipYTD_CY > 0, strAnchor & Format(dblT1ShipYTD_CY, "##,##0;(##,###)"), "&nbsp;") & "</a></td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & IIf(dblT1ShipYTD_CY > 0, strAnchor & Format(dblPageYTD_CY_OT, "##,##0;(##,###)") & "%", "&nbsp;") & "</a></td>")

                strAnchor = GetAnchorStringMIS088("21~65|2~" & strLYYearStart & "|3~" & strLYMonthEnd & "|" & strGroupString, False)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='9%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & IIf(dblT1ShipYTD_LY > 0, strAnchor & Format(dblT1ShipYTD_LY, "##,##0;(##,###)"), "&nbsp;") & "</a></td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & IIf(dblT1ShipYTD_LY > 0, strAnchor & Format(dblPageYTD_LY_OT, "##,##0;(##,###)") & "%", "&nbsp;") & "</a></td>")

                strAnchor = GetAnchorStringMIS088("21~65|2~" & strCYMonthStart & "|3~" & strCYMonthEnd & "|" & strGroupString, False)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='9%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & IIf(dblT1ShipMTD_CY > 0, strAnchor & Format(dblT1ShipMTD_CY, "##,##0;(##,###)"), "&nbsp;") & "</a></td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & IIf(dblT1ShipMTD_CY > 0, strAnchor & Format(dblPageMTD_CY_OT, "##,##0;(##,###)") & "%", "&nbsp;") & "</a></td>")

                strAnchor = GetAnchorStringMIS088("21~65|2~" & strLYMonthStart & "|3~" & strLYMonthEnd & "|" & strGroupString, False)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='9%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & IIf(dblT1ShipMTD_LY > 0, strAnchor & Format(dblT1ShipMTD_LY, "##,##0;(##,###)"), "&nbsp;") & "</a></td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' nowrap align=right valign='top' class='BorderTop GroupBorderRight questions Bold'>" & IIf(dblT1ShipMTD_LY > 0, strAnchor & Format(dblPageMTD_LY_OT, "##,##0;(##,###)") & "%", "&nbsp;") & "</a></td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            End If
            ' -------------------------------------------------------------------------
        End While       ' Group Loop

        ' ---- Print Summary - Grand Totals ---------------------------------------
        dblPageYTD_CY_OT = 0 : dblPageMTD_CY_OT = 0 : dblPageYTD_LY_OT = 0 : dblPageMTD_LY_OT = 0
        If dblGShipYTD_CY > 0 And dblGShipYTD_CY_OT > 0 Then
            dblPageYTD_CY_OT = System.Math.Round(dblGShipYTD_CY_OT * 100 / dblGShipYTD_CY, 0)
        End If
        If dblGShipMTD_CY > 0 And dblGShipMTD_CY_OT > 0 Then
            dblPageMTD_CY_OT = System.Math.Round(dblGShipMTD_CY_OT * 100 / dblGShipMTD_CY, 0)
        End If
        If dblGShipYTD_LY > 0 And dblGShipYTD_LY_OT > 0 Then
            dblPageYTD_LY_OT = System.Math.Round(dblGShipYTD_LY_OT * 100 / dblGShipYTD_LY, 0)
        End If
        If dblGShipMTD_LY > 0 And dblGShipMTD_LY_OT > 0 Then
            dblPageMTD_LY_OT = System.Math.Round(dblGShipMTD_LY_OT * 100 / dblGShipMTD_LY, 0)
        End If

        strDrillAnchor = GetAnchorStringMIS084("")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='40%' colspan='3' align='left' valign='top' class='GroupBorderLeft GroupBorderTop GroupBorderBottom BorderRightWhite questions Bold'>" & strDrillAnchor & "Grand Total</a>&nbsp;</td>")

        strAnchor = GetAnchorStringMIS088("21~65|2~" & strCYYearStart & "|3~" & strCYMonthEnd, False)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='9%' align=right valign='top' class='GroupBorderTop GroupBorderBottom BorderRightWhite questions Bold'>" & IIf(dblGShipYTD_CY > 0, strAnchor & Format(dblGShipYTD_CY, "##,##0;(##,###)"), "&nbsp;") & "</a></td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' nowrap align=right valign='top' class='GroupBorderTop GroupBorderBottom BorderRightWhite questions Bold'>" & IIf(dblGShipYTD_CY > 0, strAnchor & Format(dblPageYTD_CY_OT, "##,##0;(##,###)") & "%", "&nbsp;") & "</a></td>")

        strAnchor = GetAnchorStringMIS088("21~65|2~" & strLYYearStart & "|3~" & strLYMonthEnd, False)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='9%' align=right valign='top' class='GroupBorderTop GroupBorderBottom BorderRightWhite questions Bold'>" & strAnchor & IIf(dblGShipYTD_LY > 0, Format(dblGShipYTD_LY, "##,##0;(##,###)"), "&nbsp;") & "</a></td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' nowrap align=right valign='top' class='GroupBorderTop GroupBorderBottom BorderRightWhite questions Bold'>" & IIf(dblGShipYTD_LY > 0, strAnchor & Format(dblPageYTD_LY_OT, "##,##0;(##,###)") & "%", "&nbsp;") & "</a></td>")

        strAnchor = GetAnchorStringMIS088("21~65|2~" & strCYMonthStart & "|3~" & strCYMonthEnd, False)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='9%' align=right valign='top' class='GroupBorderTop GroupBorderBottom BorderRightWhite questions Bold'>" & IIf(dblGShipMTD_CY > 0, strAnchor & Format(dblGShipMTD_CY, "##,##0;(##,###)"), "&nbsp;") & "</a></td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' nowrap align=right valign='top' class='GroupBorderTop GroupBorderBottom BorderRightWhite questions Bold'>" & IIf(dblGShipMTD_CY > 0, strAnchor & Format(dblPageMTD_CY_OT, "##,##0;(##,###)") & "%", "&nbsp;") & "</a></td>")

        strAnchor = GetAnchorStringMIS088("21~65|2~" & strLYMonthStart & "|3~" & strLYMonthEnd, False)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='9%' align=right valign='top' class='GroupBorderTop GroupBorderBottom BorderRightWhite questions Bold'>" & IIf(dblGShipMTD_LY > 0, strAnchor & Format(dblGShipMTD_LY, "##,##0;(##,###)"), "&nbsp;") & "</a></td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' nowrap align=right valign='top' class='GroupBorderTop GroupBorderBottom GroupBorderRight questions Bold'>" & IIf(dblGShipMTD_LY > 0, strAnchor & Format(dblPageMTD_LY_OT, "##,##0;(##,###)") & "%", "&nbsp;") & "</a></td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr></table>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</td></tr>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td colspan='2' class='FourPX'>&nbsp;</td></tr>")
        ' -------------------------------------------------------------------------

        ' ----- Create Graph ---------------------------------------------------
        If MISReportFx.blnDownloadGraph AndAlso MISReportFx.OpenMode > 5 Then ' for download only
            Dim chart As MISChart
            chart = New MISChart("MIS084B", dtTemp, arrParamString)
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td>" & chart.GetImageTag() & "</td></tr>")
        End If
        ' ----------------------------------------------------------------------
    End Sub
    Public Function GenerateOnTimeDeliveriesQuery() As String
        Dim i As Int16
        Dim strSQL, strSequel, strShipmentTargetDate As String

        ' ---- Set Shipment Target Date ---------------------------------
        'If Val(arrParamString(27)) > 0 Then
        '    strShipmentTargetDate = "ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ConfirmDelDt,POMIS.Dt))"
        'Else
        '    strShipmentTargetDate = "ISNULL(POItemHdr.ConfirmDelDt,POMIS.Dt)"
        'End If
        '========Change By Vinay Rai
        Select Case Val(arrParamString(27))
            Case 1
                strShipmentTargetDate = "ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ConfirmDelDt,POMIS.Dt))"
            Case 2
                strShipmentTargetDate = " ISNULL(POItemHdr.ETD,POItemHdr.ConfirmDelDt)"
            Case Else
                strShipmentTargetDate = "ISNULL(POItemHdr.ConfirmDelDt,POMIS.Dt)"
        End Select
        ' ---------------------------------------------------------------

        ' ---- Build Query ----------------------------------------------
        '--- Changes By Virendra Singh on data 30-09-2014--------------'
        '--- Sql give exception, must define unique columns, so Insert one space in GroupName2 in case of blank parameter '
        strSQL = " Select " & _
            " " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValue(1)) = "", "' '", Trim(strXValue(1))) & " As GroupName2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, " & _
            " ShipMTDValueCY    = SUM(Case When dbo.CDateInt(" & strDateField & ",6) = dbo.CDateInt('" & dtCYMonth.ToString("dd-MMM-yyyy") & "',6) Then POMIS.Value * ISNULL(gdCurr.ConvUS,1) Else 0 End), " & _
            " ShipYTDValueCY    = SUM(Case When dbo.CDateInt(" & strDateField & ",6) BETWEEN dbo.CDateInt('" & dtCYStart.ToString("dd-MMM-yyyy") & "',6) And dbo.CDateInt('" & dtCYMonth.ToString("dd-MMM-yyyy") & "',6)  Then POMIS.Value  * ISNULL(gdCurr.ConvUS,1) Else 0 End), " & _
            " ShipMTDValueLY    = SUM(Case When dbo.CDateInt(" & strDateField & ",6) = dbo.CDateInt('" & dtLYMonth.ToString("dd-MMM-yyyy") & "',6) Then POMIS.Value * ISNULL(gdCurr.ConvUS,1) Else 0 End)," & _
            " ShipYTDValueLY    = SUM(Case When dbo.CDateInt(" & strDateField & ",6) BETWEEN dbo.CDateInt('" & dtLYStart.ToString("dd-MMM-yyyy") & "',6) And dbo.CDateInt('" & dtLYMonth.ToString("dd-MMM-yyyy") & "',6)  Then POMIS.Value  * ISNULL(gdCurr.ConvUS,1) Else 0 End), " & _
            " " & _
            " OTShipMTDValueCY  = SUM(Case When dbo.CDateInt(" & strDateField & ",6) = dbo.CDateInt('" & dtCYMonth.ToString("dd-MMM-yyyy") & "',6) AND " & strShipmentTargetDate & " >= POMIS.Dt Then POMIS.Value * ISNULL(gdCurr.ConvUS,1) Else 0 End), " & _
            " OTShipYTDValueCY  = SUM(Case When dbo.CDateInt(" & strDateField & ",6) BETWEEN dbo.CDateInt('" & dtCYStart.ToString("dd-MMM-yyyy") & "',6) And dbo.CDateInt('" & dtCYMonth.ToString("dd-MMM-yyyy") & "',6) AND " & strShipmentTargetDate & " >= POMIS.Dt Then POMIS.Value  * ISNULL(gdCurr.ConvUS,1) Else 0 End), " & _
            " OTShipMTDValueLY  = SUM(Case When dbo.CDateInt(" & strDateField & ",6) = dbo.CDateInt('" & dtLYMonth.ToString("dd-MMM-yyyy") & "',6) AND " & strShipmentTargetDate & " >= POMIS.Dt Then POMIS.Value * ISNULL(gdCurr.ConvUS,1) Else 0 End)," & _
            " OTShipYTDValueLY  = SUM(Case When dbo.CDateInt(" & strDateField & ",6) BETWEEN dbo.CDateInt('" & dtLYStart.ToString("dd-MMM-yyyy") & "',6) And dbo.CDateInt('" & dtLYMonth.ToString("dd-MMM-yyyy") & "',6) AND " & strShipmentTargetDate & " >= POMIS.Dt Then POMIS.Value  * ISNULL(gdCurr.ConvUS,1) Else 0 End) " & _
            " " & _
            " From POMISSummary POMIS " & _
            " Inner Join POHdr on POHdr.pRowID = POMIS.POID " & _
            " Inner Join POItemHdr on POItemHdr.pRowID = POMIS.POItemHdrID " & _
            " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'') " & _
            " 	    And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
            " 			    Where gdCurr1.GenRowID = gdCurr.GenRowID " & _
            "                   And gdCurr1.ConvUS > 0 And gdCurr1.ConvDate <= POMIS.Dt " & _
            "           Order by ConvDate Desc) " & _
            " " & strJoinON & " " & _
            " Where POMIS.Status = 65 " & _
            "       And dbo.CDateInt(" & strDateField & ",6) BETWEEN dbo.CDateInt('" & dtLYStart.ToString("dd-MMM-yyyy") & "',6) " & _
            "               And dbo.CDateInt('" & dtCYMonth.ToString("dd-MMM-yyyy") & "',6) "

        strSQL &= " And " & MISReportFx.POFxn.GetUserInPOTeamCount(, , MISReportFx.ContactType, MISReportFx.UserID, MISReportFx.IsSrMgmt, MISReportFx.ContactID, MISReportFx.AssoContactID) & " > 0 "
        ' ---------------------------------------------------------------

        ' -- PO Types ---------------------------------------------------
        If Val(arrParamString(22)) > 0 Then
            If Val(arrParamString(22)) = 1 Then
                strSQL &= " And Convert(int, POHdr.POType) <= 1 "
            Else
                strSQL &= " And Convert(int, POHdr.POType) = " & Val(arrParamString(22)) & " "
            End If
        End If
        strSQL &= " And Convert(int, POHdr.POType) < 50 "
        If Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then
            strSQL &= " And Convert(int, POHdr.POType) in (" & Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) & ") "
        End If
        ' ---------------------------------------------------------------

        '' --- Handling Filter Criteria ---------------------------------
        ' Customer; Buyer; Department; Customer Country
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CustomerID", arrParamString(81))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.BuyerID", arrParamString(83))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.DeptID", arrParamString(84))
        ' Customer Country
        strValue = "POHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.CustomerID And aAddr.AddrType = '01' ##WHERE##) "
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(85), strValue)

        ' Vendor; Vendor Contact; Vendor Country; Vendor Zone
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.VendorID", arrParamString(82))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MerchID", arrParamString(86))
        ' Vendor Country
        strValue = "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE##) "
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(87), strValue)
        ' Vendor Zone
        strValue = "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE##) "
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.ZoneID", arrParamString(88), strValue)

        ' Product Category
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
            " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.chrVal1", arrParamString(89), strValue)

        ' Product Sub-Category
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdProd.chrVal3", arrParamString(90), strValue)

        ' Product
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ProdID", arrParamString(91), strValue)

        ' Team; MR; QR; LR; QPA
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.TeamID", arrParamString(92))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MRTeam", arrParamString(93))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.QRID", arrParamString(94))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.LRID", arrParamString(95))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.QPAID", arrParamString(96))

        ' Season; Currency; Price Term; Payment Term; Shipment Term
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.SeasonID", arrParamString(97))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CurrencyID", arrParamString(98))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.PriceTermID", arrParamString(99))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.PaymentID", arrParamString(100))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.ShipmentTerms", arrParamString(101))

        ' Base Material Category
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join vwItemMstMaterials ItmMat on ItmMat.ItemID = POItemDtl.ItemID " & _
            " Inner Join MaterialMst mm On mm.pRowID = ItmMat.MaterialID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("mm.CategoryID", arrParamString(102), strValue)

        ' Base Material
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join vwItemMstMaterials ItmMat on ItmMat.ItemID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItmMat.MaterialID", arrParamString(103), strValue)

        ' Production Route
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.TnAID", arrParamString(104), strValue)

        ' Composition
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ComposID", arrParamString(105), strValue)

        ' Quota Category
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.QCatgID", arrParamString(106), strValue)

        ' Ship Via
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.ShipModeID", arrParamString(107))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfLoadingID", arrParamString(108))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfDischargeID", arrParamString(109))

        ' Project Name
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.ProjectName", arrParamString(110))
        ' -- End - Selection Criteria ----------------------------
        'Company 
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.Companyid", arrParamString(111))

        ' -- Group by --------------------------------------------
        strValue = ""
        For i = 0 To 2
            If Trim(strXValueIDs(i)) <> "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & Trim(strXValueIDs(i))
            If Trim(strXValue(i)) <> "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & Trim(strXValue(i))
        Next
        If Trim(strValue) <> "" Then strSQL &= " Group by " & strValue & " "
        ' -- End - Group by --------------------------------------

        ' -- Finalize Query --------------------------------------
        strSequel = " Select tbl.GroupID1, tbl.GroupName1, tbl.GroupID2, tbl.GroupName2, tbl.GroupID3, tbl.GroupName3, " & _
            " tbl.ShipMTDValueCY, tbl.ShipYTDValueCY, tbl.ShipMTDValueLY, tbl.ShipYTDValueLY, " & _
            " tbl.OTShipMTDValueCY, tbl.OTShipYTDValueCY, tbl.OTShipMTDValueLY, tbl.OTShipYTDValueLY " & _
            " From (" & strSQL & ") tbl " & _
            " Where tbl.ShipMTDValueCY + tbl.ShipYTDValueCY + tbl.ShipMTDValueLY + tbl.ShipYTDValueLY " & _
            "       + tbl.OTShipMTDValueCY + tbl.OTShipYTDValueCY + tbl.OTShipMTDValueLY + tbl.OTShipYTDValueLY > 0 " & _
            " Order by tbl.GroupName1, tbl.GroupName2, tbl.GroupName3  "
        ' ---------------------------------------------------------------
        Return strSequel
    End Function
#End Region

#Region " Claims versus Business Revenue "
    Public Sub GenerateClaimsComparison()
        ' ============== Fetch Data ======================================================================
        ' ---- Build Query ----------------------------------------------
        strQry = GenerateClaimsComparisonQuery()
        ' ---------------------------------------------------------------

        ' -- Execute Query ----------------------------------------------
        Dim dtTemp As DataTable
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
        ' -- Generate XML -----------------------------------------------
        If MISReportFx.OpenMode = 10 Then
            MISReportFx.MakeFileXML(MISReportFx.OpenMode, dtTemp)
            MISReportFx.Status = MISReports.enumStatus.Completed
            Exit Sub
        End If
        ' ---------------------------------------------------------------
        ' ================================================================================================

        ' -- Format Report ----------------------------------------------
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td colspan='2' align='center' valign='top'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
        If MISReportFx.RepID = "MIS084" Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='GroupHead'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='11' align=left valign=middle class=''>Claims Comparison</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        End If

        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='34%' rowspan='2' colspan='3' align=center valign=middle class='silver GroupBorderLeft GroupBorderTop BorderRightWhite questions Bold'>" & Trim(strReportCaption) & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='32%' colspan='4' align=center valign=middle class='silver GroupBorderTop BorderRightWhite questions Bold'>Claims</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='24%' colspan='4' align=center valign=middle class='silver GroupBorderTop GroupBorderRight questions Bold'>Claims over Shipments %age</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='8%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questions Bold'>Period of<br />" & Format(dtCYStart, "MMM yyyy") & "<br />to " & Format(dtCYMonth, "MMM yyyy") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='8%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questions Bold'>Period of<br />" & Format(dtLYStart, "MMM yyyy") & "<br />to " & Format(dtLYMonth, "MMM yyyy") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='8%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questions Bold'>Month of<br />" & Format(dtCYMonth, "MMM yyyy") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='8%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questions Bold'>Month of<br />" & Format(dtLYMonth, "MMM yyyy") & "</td>")

        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questions Bold'>Period of<br />" & Format(dtCYStart, "MMM yyyy") & "<br />to " & Format(dtCYMonth, "MMM yyyy") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questions Bold'>Period of<br />" & Format(dtLYStart, "MMM yyyy") & "<br />to " & Format(dtLYMonth, "MMM yyyy") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questions Bold'>Month of<br />" & Format(dtCYMonth, "MMM yyyy") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' align=center valign=middle class='silver BorderTopWhite GroupBorderRight questions Bold'>Month of<br />" & Format(dtLYMonth, "MMM yyyy") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        ' ---------------------------------------------------------------

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='11' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------

        Dim i, k, intT1Count, intT2Count, intGroup3Count As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strDrillAnchor, strAnchor, strGroupString As String
        Dim dblClaimOverShipYTD_CY, dblClaimOverShipMTD_CY, dblClaimOverShipYTD_LY, dblClaimOverShipMTD_LY As Double
        Dim dblShipYTD_CY, dblShipMTD_CY, dblShipYTD_LY, dblShipMTD_LY, dblClaimYTD_CY, dblClaimMTD_CY, dblClaimYTD_LY, dblClaimMTD_LY As Double
        Dim dblT2ShipYTD_CY, dblT2ShipMTD_CY, dblT2ShipYTD_LY, dblT2ShipMTD_LY, dblT2ClaimYTD_CY, dblT2ClaimMTD_CY, dblT2ClaimYTD_LY, dblT2ClaimMTD_LY As Double
        Dim dblT1ShipYTD_CY, dblT1ShipMTD_CY, dblT1ShipYTD_LY, dblT1ShipMTD_LY, dblT1ClaimYTD_CY, dblT1ClaimMTD_CY, dblT1ClaimYTD_LY, dblT1ClaimMTD_LY As Double
        Dim dblGShipYTD_CY, dblGShipMTD_CY, dblGShipYTD_LY, dblGShipMTD_LY, dblGClaimYTD_CY, dblGClaimMTD_CY, dblGClaimYTD_LY, dblGClaimMTD_LY As Double
        Dim blnGroup1Printed, blnGroup2Printed As Boolean

        i = 0
        dblGShipYTD_CY = 0 : dblGShipMTD_CY = 0 : dblGShipYTD_LY = 0 : dblGShipMTD_LY = 0
        dblGClaimYTD_CY = 0 : dblGClaimMTD_CY = 0 : dblGClaimYTD_LY = 0 : dblGClaimMTD_LY = 0

        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : blnGroup1Printed = False
            intT1Count = 0 : dblT1ShipYTD_CY = 0 : dblT1ShipMTD_CY = 0 : dblT1ShipYTD_LY = 0 : dblT1ShipMTD_LY = 0
            dblT1ClaimYTD_CY = 0 : dblT1ClaimMTD_CY = 0 : dblT1ClaimYTD_LY = 0 : dblT1ClaimMTD_LY = 0

            Do While i < dtTemp.Rows.Count             ' Group 2 Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit Do
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : blnGroup2Printed = False
                intT2Count = 0 : dblT2ShipYTD_CY = 0 : dblT2ShipMTD_CY = 0 : dblT2ShipYTD_LY = 0 : dblT2ShipMTD_LY = 0
                dblT2ClaimYTD_CY = 0 : dblT2ClaimMTD_CY = 0 : dblT2ClaimYTD_LY = 0 : dblT2ClaimMTD_LY = 0
                intGroup3Count = dtTemp.Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ").Length

                While i < dtTemp.Rows.Count     ' Detail Loop
                    If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Then Exit While
                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))

                    ' ---- Get Values into Variables ------------------------------------------
                    dblShipYTD_CY = dtTemp.Rows(i).Item("ShipYTDValueCY")
                    dblShipMTD_CY = dtTemp.Rows(i).Item("ShipMTDValueCY")
                    dblShipYTD_LY = dtTemp.Rows(i).Item("ShipYTDValueLY")
                    dblShipMTD_LY = dtTemp.Rows(i).Item("ShipMTDValueLY")

                    dblGShipYTD_CY += dblShipYTD_CY : dblGShipMTD_CY += dblShipMTD_CY
                    dblGShipYTD_LY += dblShipYTD_LY : dblGShipMTD_LY += dblShipMTD_LY

                    dblClaimYTD_CY = dtTemp.Rows(i).Item("ClaimYTDValueCY")
                    dblClaimMTD_CY = dtTemp.Rows(i).Item("ClaimMTDValueCY")
                    dblClaimYTD_LY = dtTemp.Rows(i).Item("ClaimYTDValueLY")
                    dblClaimMTD_LY = dtTemp.Rows(i).Item("ClaimMTDValueLY")

                    dblT2ClaimYTD_CY += dblClaimYTD_CY : dblT2ClaimMTD_CY += dblClaimMTD_CY
                    dblT2ClaimYTD_LY += dblClaimYTD_LY : dblT2ClaimMTD_LY += dblClaimMTD_LY

                    dblT1ClaimYTD_CY += dblClaimYTD_CY : dblT1ClaimMTD_CY += dblClaimMTD_CY
                    dblT1ClaimYTD_LY += dblClaimYTD_LY : dblT1ClaimMTD_LY += dblClaimMTD_LY

                    dblGClaimYTD_CY += dblClaimYTD_CY : dblGClaimMTD_CY += dblClaimMTD_CY
                    dblGClaimYTD_LY += dblClaimYTD_LY : dblGClaimMTD_LY += dblClaimMTD_LY

                    dblClaimOverShipYTD_CY = 0 : dblClaimOverShipMTD_CY = 0 : dblClaimOverShipYTD_LY = 0 : dblClaimOverShipMTD_LY = 0
                    If dblShipYTD_CY > 0 And dblClaimYTD_CY > 0 Then
                        dblClaimOverShipYTD_CY = System.Math.Round(dblClaimYTD_CY * 100 / dblShipYTD_CY, 2)
                    End If
                    If dblShipMTD_CY > 0 And dblClaimMTD_CY > 0 Then
                        dblClaimOverShipMTD_CY = System.Math.Round(dblClaimMTD_CY * 100 / dblShipMTD_CY, 2)
                    End If
                    If dblShipYTD_LY > 0 And dblClaimYTD_LY > 0 Then
                        dblClaimOverShipYTD_LY = System.Math.Round(dblClaimYTD_LY * 100 / dblShipYTD_LY, 2)
                    End If
                    If dblShipMTD_LY > 0 And dblClaimMTD_LY > 0 Then
                        dblClaimOverShipMTD_LY = System.Math.Round(dblClaimMTD_LY * 100 / dblShipMTD_LY, 2)
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 1 -----------------------------------------------
                    If Trim(strGroupID1) <> "" And Not blnGroup1Printed Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' width='40%' align='left' valign='top' class='GroupBorderLeft BorderRight BorderTopSilver questions Bold'>" & Trim(strGroupName1) & "</td>")
                        For k = 1 To 8
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(k = 8, "GroupBorderRight", "BorderRight") & " BorderTopSilver questions Bold'>&nbsp;</td>")
                        Next
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        blnGroup1Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 2 -----------------------------------------------
                    If Trim(strGroupID2) <> "" And Not blnGroup2Printed And intGroup3Count > 1 Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='left' valign='top' class='GroupBorderLeft " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='38%' align='left' valign='top' class='BorderRight " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>" & Trim(strGroupName2) & "</td>")
                        For k = 1 To 8
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(k = 8, "GroupBorderRight", "BorderRight") & " " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;</td>")
                        Next
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        blnGroup2Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Details ------------------------------------------------------
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3)
                    strDrillAnchor = GetAnchorStringMIS084(strGroupString)

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    If intGroup3Count > 1 Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='GroupBorderLeft BorderTop questions'>&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questions'>&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questions'>" & strDrillAnchor & "" & IIf(Trim(dtTemp.Rows(i).Item("GroupName3")) = "", Trim(dtTemp.Rows(i).Item("GroupName2")), Trim(dtTemp.Rows(i).Item("GroupName3"))) & "</a>&nbsp;</td>")
                    Else
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='GroupBorderLeft " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions'>&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='38%' align='left' valign='top' class='" & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strDrillAnchor & "" _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName2"))) _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "" Or Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", " - ") _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName3"))) _
                            & "</a>&nbsp;</td>")
                    End If
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>&nbsp;" & IIf(dblClaimYTD_CY > 0, Format(dblClaimYTD_CY, "##,##0.00;(##,###.00)"), "") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>&nbsp;" & IIf(dblClaimYTD_LY > 0, Format(dblClaimYTD_LY, "##,##0.00;(##,###.00)"), "") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='8%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>&nbsp;" & IIf(dblClaimMTD_CY > 0, Format(dblClaimMTD_CY, "##,##0.00;(##,###.00)"), "") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='8%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>&nbsp;" & IIf(dblClaimMTD_LY > 0, Format(dblClaimMTD_LY, "##,##0.00;(##,###.00)"), "") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>&nbsp;" & IIf(dblClaimOverShipYTD_CY <> 0, Format(dblClaimOverShipYTD_CY, "##,##0.00;(##,##0.00)") & "%", "") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>&nbsp;" & IIf(dblClaimOverShipYTD_LY <> 0, Format(dblClaimOverShipYTD_LY, "##,##0.00;(##,##0.00)") & "%", "") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>&nbsp;" & IIf(dblClaimOverShipMTD_CY <> 0, Format(dblClaimOverShipMTD_CY, "##,##0.00;(##,##0.00)") & "%", "") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " GroupBorderRight questions'>&nbsp;" & IIf(dblClaimOverShipMTD_LY <> 0, Format(dblClaimOverShipMTD_LY, "##,##0.00;(##,##0.00)") & "%", "") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                    ' -------------------------------------------------------------------------

                    i += 1 : intT2Count += 1
                End While       ' Detail Loop
                ' ---- Print Group 2 Footer - Totals --------------------------------------
                If Trim(strGroupName2) <> "" Then
                    dblClaimOverShipYTD_CY = 0 : dblClaimOverShipMTD_CY = 0 : dblClaimOverShipYTD_LY = 0 : dblClaimOverShipMTD_LY = 0
                    If dblT2ShipYTD_CY > 0 And dblT2ClaimYTD_CY > 0 Then
                        dblClaimOverShipYTD_CY = System.Math.Round(dblT2ClaimYTD_CY * 100 / dblT2ShipYTD_CY, 2)
                    End If
                    If dblT2ShipMTD_CY > 0 And dblT2ClaimMTD_CY > 0 Then
                        dblClaimOverShipMTD_CY = System.Math.Round(dblT2ClaimMTD_CY * 100 / dblT2ShipMTD_CY, 2)
                    End If
                    If dblT2ShipYTD_LY > 0 And dblT2ClaimYTD_LY > 0 Then
                        dblClaimOverShipYTD_LY = System.Math.Round(dblT2ClaimYTD_LY * 100 / dblT2ShipYTD_LY, 2)
                    End If
                    If dblT2ShipMTD_LY > 0 And dblT2ClaimMTD_LY > 0 Then
                        dblClaimOverShipMTD_LY = System.Math.Round(dblT2ClaimMTD_LY * 100 / dblT2ShipMTD_LY, 2)
                    End If
                End If

                If Trim(strGroupName2) <> "" And intT2Count > 1 Then
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2)
                    strDrillAnchor = GetAnchorStringMIS084(strGroupString)

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeft BorderTop questions'>&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questions'>&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strDrillAnchor & "Sub Total</a>&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & IIf(dblT2ClaimYTD_CY > 0, Format(dblT2ClaimYTD_CY, "##,##0.00;(##,###.00)"), "") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & IIf(dblT2ClaimYTD_LY > 0, Format(dblT2ClaimYTD_LY, "##,##0.00;(##,###.00)"), "") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='8%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & IIf(dblT2ClaimMTD_CY > 0, Format(dblT2ClaimMTD_CY, "##,##0.00;(##,###.00)"), "") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='8%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & IIf(dblT2ClaimMTD_LY > 0, Format(dblT2ClaimMTD_LY, "##,##0.00;(##,###.00)"), "") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & IIf(dblClaimOverShipYTD_CY <> 0, Format(dblClaimOverShipYTD_CY, "##,##0.00;(##,##0.00)") & "%", "") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & IIf(dblClaimOverShipYTD_LY <> 0, Format(dblClaimOverShipYTD_LY, "##,##0.00;(##,##0.00)") & "%", "") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & IIf(dblClaimOverShipMTD_CY <> 0, Format(dblClaimOverShipMTD_CY, "##,##0.00;(##,##0.00)") & "%", "") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' nowrap align=right valign='top' class='BorderTop GroupBorderRight questions Bold'>&nbsp;" & IIf(dblClaimOverShipMTD_LY <> 0, Format(dblClaimOverShipMTD_LY, "##,##0.00;(##,##0.00)") & "%", "") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                End If
                intT1Count += 1
                ' -------------------------------------------------------------------------
            Loop       ' Group Loop
            ' ---- Print Group 1 Footer - Totals --------------------------------------
            If Trim(strGroupName1) <> "" Then
                dblClaimOverShipYTD_CY = 0 : dblClaimOverShipMTD_CY = 0 : dblClaimOverShipYTD_LY = 0 : dblClaimOverShipMTD_LY = 0
                If dblT1ShipYTD_CY > 0 And dblT1ClaimYTD_CY > 0 Then
                    dblClaimOverShipYTD_CY = System.Math.Round(dblT1ClaimYTD_CY * 100 / dblT1ShipYTD_CY, 2)
                End If
                If dblT1ShipMTD_CY > 0 And dblT1ClaimMTD_CY > 0 Then
                    dblClaimOverShipMTD_CY = System.Math.Round(dblT1ClaimMTD_CY * 100 / dblT1ShipMTD_CY, 2)
                End If
                If dblT1ShipYTD_LY > 0 And dblT1ClaimYTD_LY > 0 Then
                    dblClaimOverShipYTD_LY = System.Math.Round(dblT1ClaimYTD_LY * 100 / dblT1ShipYTD_LY, 2)
                End If
                If dblT1ShipMTD_LY > 0 And dblT1ClaimMTD_LY > 0 Then
                    dblClaimOverShipMTD_LY = System.Math.Round(dblT1ClaimMTD_LY * 100 / dblT1ShipMTD_LY, 2)
                End If
            End If

            If Trim(strGroupName1) <> "" And intT1Count > 1 Then
                strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1)
                strDrillAnchor = GetAnchorStringMIS084(strGroupString)

                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeft BorderTop questions'>&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='38%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strDrillAnchor & "Total</a>&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & IIf(dblT1ClaimYTD_CY > 0, Format(dblT1ClaimYTD_CY, "##,##0.00;(##,###.00)"), "") & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & IIf(dblT1ClaimYTD_LY > 0, Format(dblT1ClaimYTD_LY, "##,##0.00;(##,###.00)"), "") & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='8%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & IIf(dblT1ClaimMTD_CY > 0, Format(dblT1ClaimMTD_CY, "##,##0.00;(##,###.00)"), "") & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='8%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & IIf(dblT1ClaimMTD_LY > 0, Format(dblT1ClaimMTD_LY, "##,##0.00;(##,###.00)"), "") & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & IIf(dblClaimOverShipYTD_CY <> 0, Format(dblClaimOverShipYTD_CY, "##,##0.00;(##,##0.00)") & "%", "") & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & IIf(dblClaimOverShipYTD_LY <> 0, Format(dblClaimOverShipYTD_LY, "##,##0.00;(##,##0.00)") & "%", "") & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & IIf(dblClaimOverShipMTD_CY <> 0, Format(dblClaimOverShipMTD_CY, "##,##0.00;(##,##0.00)") & "%", "") & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' nowrap align=right valign='top' class='BorderTop GroupBorderRight questions Bold'>&nbsp;" & IIf(dblClaimOverShipMTD_LY <> 0, Format(dblClaimOverShipMTD_LY, "##,##0.00;(##,##0.00)") & "%", "") & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            End If
            ' -------------------------------------------------------------------------
        End While       ' Group Loop

        ' ---- Print Summary - Grand Totals ---------------------------------------
        dblClaimOverShipYTD_CY = 0 : dblClaimOverShipMTD_CY = 0 : dblClaimOverShipYTD_LY = 0 : dblClaimOverShipMTD_LY = 0
        If dblGShipYTD_CY > 0 And dblGClaimYTD_CY > 0 Then
            dblClaimOverShipYTD_CY = System.Math.Round(dblGClaimYTD_CY * 100 / dblGShipYTD_CY, 2)
        End If
        If dblGShipMTD_CY > 0 And dblGClaimMTD_CY > 0 Then
            dblClaimOverShipMTD_CY = System.Math.Round(dblGClaimMTD_CY * 100 / dblGShipMTD_CY, 2)
        End If
        If dblGShipYTD_LY > 0 And dblGClaimYTD_LY > 0 Then
            dblClaimOverShipYTD_LY = System.Math.Round(dblGClaimYTD_LY * 100 / dblGShipYTD_LY, 2)
        End If
        If dblGShipMTD_LY > 0 And dblGClaimMTD_LY > 0 Then
            dblClaimOverShipMTD_LY = System.Math.Round(dblGClaimMTD_LY * 100 / dblGShipMTD_LY, 2)
        End If

        strDrillAnchor = GetAnchorStringMIS084("")

        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='40%' colspan='3' align='left' valign='top' class='GroupBorderLeft GroupBorderTop GroupBorderBottom BorderRightWhite questions Bold'>" & strDrillAnchor & "Grand Total</a>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='GroupBorderTop GroupBorderBottom BorderRightWhite questions Bold'>&nbsp;" & IIf(dblGClaimYTD_CY > 0, Format(dblGClaimYTD_CY, "##,##0.00;(##,###.00)"), "") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='GroupBorderTop GroupBorderBottom BorderRightWhite questions Bold'>&nbsp;" & IIf(dblGClaimYTD_LY > 0, Format(dblGClaimYTD_LY, "##,##0.00;(##,###.00)"), "") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='8%' nowrap align=right valign='top' class='GroupBorderTop GroupBorderBottom BorderRightWhite questions Bold'>&nbsp;" & IIf(dblGClaimMTD_CY > 0, Format(dblGClaimMTD_CY, "##,##0.00;(##,###.00)"), "") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='8%' nowrap align=right valign='top' class='GroupBorderTop GroupBorderBottom BorderRightWhite questions Bold'>&nbsp;" & IIf(dblGClaimMTD_LY > 0, Format(dblGClaimMTD_LY, "##,##0.00;(##,###.00)"), "") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' nowrap align=right valign='top' class='GroupBorderTop GroupBorderBottom BorderRightWhite questions Bold'>&nbsp;" & IIf(dblClaimOverShipYTD_CY <> 0, Format(dblClaimOverShipYTD_CY, "##,##0.00;(##,##0.00)") & "%", "") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' nowrap align=right valign='top' class='GroupBorderTop GroupBorderBottom BorderRightWhite questions Bold'>&nbsp;" & IIf(dblClaimOverShipYTD_LY <> 0, Format(dblClaimOverShipYTD_LY, "##,##0.00;(##,##0.00)") & "%", "") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' nowrap align=right valign='top' class='GroupBorderTop GroupBorderBottom BorderRightWhite questions Bold'>&nbsp;" & IIf(dblClaimOverShipMTD_CY <> 0, Format(dblClaimOverShipMTD_CY, "##,##0.00;(##,##0.00)") & "%", "") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' nowrap align=right valign='top' class='GroupBorderTop GroupBorderBottom GroupBorderRight questions Bold'>&nbsp;" & IIf(dblClaimOverShipMTD_LY <> 0, Format(dblClaimOverShipMTD_LY, "##,##0.00;(##,##0.00)") & "%", "") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr></table>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</td></tr>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td colspan='2' class='FourPX'>&nbsp;</td></tr>")

        ' -------------------------------------------------------------------------

        ' ----- Create Graph ---------------------------------------------------
        If MISReportFx.blnDownloadGraph AndAlso MISReportFx.OpenMode > 5 Then ' for download only
            Dim chart As MISChart
            chart = New MISChart("MIS084C", dtTemp, arrParamString)
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td>" & chart.GetImageTag() & "</td></tr>")
        End If
        ' ----------------------------------------------------------------------
    End Sub
    Public Function GenerateClaimsComparisonQuery() As String
        Dim i As Int16
        Dim strView, strSQL, strQuery As String
        ' ============ Build PO View =========================================================================
        ' ---- Build Query ----------------------------------------------
        strSQL = " Select " & _
            " " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, " & _
            " ShipMTDValueCY = SUM(Case When dbo.CDateInt(" & strDateField & ",6) = dbo.CDateInt('" & dtCYMonth.ToString("dd-MMM-yyyy") & "',6) Then POMIS.Value * ISNULL(gdCurr.ConvUS,1) Else 0 End), " & _
            " ShipYTDValueCY = SUM(Case When dbo.CDateInt(" & strDateField & ",6) BETWEEN dbo.CDateInt('" & dtCYStart.ToString("dd-MMM-yyyy") & "',6) And dbo.CDateInt('" & dtCYMonth.ToString("dd-MMM-yyyy") & "',6) Then POMIS.Value  * ISNULL(gdCurr.ConvUS,1) Else 0 End), " & _
            " ShipMTDValueLY = SUM(Case When dbo.CDateInt(" & strDateField & ",6) = dbo.CDateInt('" & dtLYMonth.ToString("dd-MMM-yyyy") & "',6) Then POMIS.Value * ISNULL(gdCurr.ConvUS,1) Else 0 End), " & _
            " ShipYTDValueLY = SUM(Case When dbo.CDateInt(" & strDateField & ",6) BETWEEN dbo.CDateInt('" & dtLYStart.ToString("dd-MMM-yyyy") & "',6) And dbo.CDateInt('" & dtLYMonth.ToString("dd-MMM-yyyy") & "',6) Then POMIS.Value  * ISNULL(gdCurr.ConvUS,1) Else 0 End), " & _
            " Convert(money,0) As ClaimMTDValueCY, Convert(money,0) As ClaimYTDValueCY, " & _
            " Convert(money,0) As ClaimMTDValueLY, Convert(money,0) As ClaimYTDValueLY " & _
            " From POMISSummary POMIS " & _
            " Inner Join POHdr on POHdr.pRowID = POMIS.POID " & _
            " Inner Join POItemHdr on POItemHdr.pRowID = POMIS.POItemHdrID " & _
            " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'') " & _
            " 	    And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
            " 			    Where gdCurr1.GenRowID = gdCurr.GenRowID " & _
            "                   And gdCurr1.ConvUS > 0 And gdCurr1.ConvDate <= POMIS.Dt " & _
            "           Order by ConvDate Desc) " & _
            " " & strJoinON & " " & _
            " Where POMIS.Status = 65 " & _
            "       And dbo.CDateInt(" & strDateField & ",6) BETWEEN dbo.CDateInt('" & dtLYStart.ToString("dd-MMM-yyyy") & "',6) " & _
            "               And dbo.CDateInt('" & dtCYMonth.ToString("dd-MMM-yyyy") & "',6) "

        strSQL &= " And " & MISReportFx.POFxn.GetUserInPOTeamCount(, , MISReportFx.ContactType, MISReportFx.UserID, MISReportFx.IsSrMgmt, MISReportFx.ContactID, MISReportFx.AssoContactID) & " > 0 "
        ' ---------------------------------------------------------------

        ' -- PO Types ---------------------------------------------------
        If Val(arrParamString(22)) > 0 Then
            If Val(arrParamString(22)) = 1 Then
                strSQL &= " And Convert(int, POHdr.POType) <= 1 "
            Else
                strSQL &= " And Convert(int, POHdr.POType) = " & Val(arrParamString(22)) & " "
            End If
        End If
        strSQL &= " And Convert(int, POHdr.POType) < 50 "
        If Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then
            strSQL &= " And Convert(int, POHdr.POType) in (" & Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) & ") "
        End If
        ' ---------------------------------------------------------------

        '' --- Handling Filter Criteria ---------------------------------
        ' Customer; Buyer; Department; Customer Country
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CustomerID", arrParamString(81))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.BuyerID", arrParamString(83))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.DeptID", arrParamString(84))
        ' Customer Country
        strValue = "POHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.CustomerID And aAddr.AddrType = '01' ##WHERE##) "
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(85), strValue)

        ' Vendor; Vendor Contact; Vendor Country; Vendor Zone
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.VendorID", arrParamString(82))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MerchID", arrParamString(86))
        ' Vendor Country
        strValue = "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE##) "
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(87), strValue)
        ' Vendor Zone
        strValue = "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE##) "
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.ZoneID", arrParamString(88), strValue)

        ' Product Category
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
            " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.chrVal1", arrParamString(89), strValue)

        ' Product Sub-Category
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdProd.chrVal3", arrParamString(90), strValue)

        ' Product
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ProdID", arrParamString(91), strValue)

        ' Team; MR; QR; LR; QPA
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.TeamID", arrParamString(92))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MRTeam", arrParamString(93))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.QRID", arrParamString(94))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.LRID", arrParamString(95))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.QPAID", arrParamString(96))

        ' Season; Currency; Price Term; Payment Term; Shipment Term
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.SeasonID", arrParamString(97))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CurrencyID", arrParamString(98))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.PriceTermID", arrParamString(99))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.PaymentID", arrParamString(100))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.ShipmentTerms", arrParamString(101))

        ' Base Material Category
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join vwItemMstMaterials ItmMat on ItmMat.ItemID = POItemDtl.ItemID " & _
            " Inner Join MaterialMst mm On mm.pRowID = ItmMat.MaterialID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("mm.CategoryID", arrParamString(102), strValue)

        ' Base Material
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join vwItemMstMaterials ItmMat on ItmMat.ItemID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItmMat.MaterialID", arrParamString(103), strValue)

        ' Production Route
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.TnAID", arrParamString(104), strValue)

        ' Composition
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ComposID", arrParamString(105), strValue)

        ' Quota Category
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.QCatgID", arrParamString(106), strValue)

        ' Ship Via
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.ShipModeID", arrParamString(107))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfLoadingID", arrParamString(108))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfDischargeID", arrParamString(109))

        ' Project Name
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.ProjectName", arrParamString(110))
        ' -- End - Selection Criteria ----------------------------
        'Company 
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.Companyid", arrParamString(111))
        ' -- Group by --------------------------------------------
        strValue = ""
        For i = 0 To 2
            If Trim(strXValueIDs(i)) <> "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & Trim(strXValueIDs(i))
            If Trim(strXValue(i)) <> "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & Trim(strXValue(i))
        Next
        If Trim(strValue) <> "" Then strSQL &= " Group by " & strValue & " "
        ' -- End - Group by --------------------------------------
        ' ====================================================================================================

        ' ============ Build Claim View ======================================================================
        ' -- Work on XValue ------------------------------------------------
        Dim colXValue(2) As Collection
        colXValue(0) = MISReportFx.GetXValueClaim(Val(strXValueIdx(0)), Val(strXValueIdx(1)), Val(strXValueIdx(2)), 0)
        colXValue(1) = MISReportFx.GetXValueClaim(Val(strXValueIdx(1)), Val(strXValueIdx(0)), Val(strXValueIdx(2)), 1)
        colXValue(2) = MISReportFx.GetXValueClaim(Val(strXValueIdx(2)), Val(strXValueIdx(0)), Val(strXValueIdx(1)), 2)
        ' ------------------------------------------------------------------

        ' -- Build Claim View ----------------------------------------------
        strView = GetClaimRefView()
        ' ------------------------------------------------------------------
        strSQL &= "                 UNION           " & _
            " Select " & _
            " " & IIf(Trim(colXValue(0).Item("XValueID")) = "", "''", Trim(colXValue(0).Item("XValueID"))) & " As GroupID1, " & _
            " " & IIf(Trim(colXValue(0).Item("XValueDs")) = "", "''", Trim(colXValue(0).Item("XValueDs"))) & " As GroupName1, " & _
            " " & IIf(Trim(colXValue(1).Item("XValueID")) = "", "''", Trim(colXValue(1).Item("XValueID"))) & " As GroupID2, " & _
            " " & IIf(Trim(colXValue(1).Item("XValueDs")) = "", "''", Trim(colXValue(1).Item("XValueDs"))) & " As GroupName2, " & _
            " " & IIf(Trim(colXValue(2).Item("XValueID")) = "", "''", Trim(colXValue(2).Item("XValueID"))) & " As GroupID3, " & _
            " " & IIf(Trim(colXValue(2).Item("XValueDs")) = "", "''", Trim(colXValue(2).Item("XValueDs"))) & " As GroupName3, " & _
            " Convert(money,0) As ShipMTDValueCY, Convert(money,0) As ShipYTDValueCY, " & _
            " Convert(money,0) As ShipMTDValueLY, Convert(money,0) As ShipYTDValueLY,  " & _
            " ClaimMTDValueCY = SUM(Case When (Month(cHdr.ClaimDt) + (Year(cHdr.ClaimDt) * 100)) = " & (dtCYMonth.Month + (dtCYMonth.Year * 100)) & " Then cHdr.ClaimAmt * ISNULL(gdCurr.ConvUS,1) Else 0 End), " & _
            " ClaimYTDValueCY = SUM(Case When cHdr.ClaimDt BETWEEN " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(strCYYearStart, MISReportFx.DateFormat) & " And DateAdd(ss, -1, DateAdd(d, 1, " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(strCYMonthEnd, MISReportFx.DateFormat) & ")) Then cHdr.ClaimAmt * ISNULL(gdCurr.ConvUS,1) Else 0 End), " & _
            " ClaimMTDValueLY = SUM(Case When (Month(cHdr.ClaimDt) + (Year(cHdr.ClaimDt) * 100)) = " & (dtLYMonth.Month + (dtLYMonth.Year * 100)) & " Then cHdr.ClaimAmt * ISNULL(gdCurr.ConvUS,1) Else 0 End), " & _
            " ClaimYTDValueLY = SUM(Case When cHdr.ClaimDt BETWEEN " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(strLYYearStart, MISReportFx.DateFormat) & " And DateAdd(ss, -1, DateAdd(d, 1, " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(strLYMonthEnd, MISReportFx.DateFormat) & ")) Then cHdr.ClaimAmt * ISNULL(gdCurr.ConvUS,1) Else 0 End) " & _
            " From (" & strView & ") cHdr " & _
            " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(cHdr.CurrencyID,'') " & _
            " 	    And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
            " 			    Where gdCurr1.GenRowID = gdCurr.GenRowID " & _
            "                   And gdCurr1.ConvUS > 0 And gdCurr1.ConvDate <= cHdr.ClaimDt " & _
            "           Order by ConvDate Desc) " & _
            " " & Trim(colXValue(0).Item("JoinON")) & " " & _
            " " & Trim(colXValue(1).Item("JoinON")) & " " & _
            " " & Trim(colXValue(2).Item("JoinON")) & " " & _
            " Where dbo.CDateInt(cHdr.ClaimDt,6) BETWEEN dbo.CDateInt('" & dtLYStart.ToString("dd-MMM-yyyy") & "',6) " & _
            "                   And dbo.CDateInt('" & dtCYMonth.ToString("dd-MMM-yyyy") & "',6) "
        ' ---------------------------------------------------------------

        ' --- Handling Filter Criteria ----------------------------------
        ' Customer; Buyer; Department; Customer Country
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("cHdr.CustomerID", arrParamString(81))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("cHdr.BuyerID", arrParamString(83))
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("cHdr.DeptID", arrParamString(84))
        strValue = "cHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = cHdr.CustomerID And aAddr.AddrType = '01' ##WHERE##) "
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(85), strValue)

        'If Trim(arrParamString(81)) <> "" Then strSQL &= " And cHdr.CustomerID  " & IIf(InStr(Trim(LCase(arrParamString(81))), "null") > 0, " is null ", "in(" & Trim(arrParamString(81)) & ")")
        'If Trim(arrParamString(83)) <> "" Then strSQL &= " And cHdr.BuyerID " & IIf(InStr(Trim(LCase(arrParamString(83))), "null") > 0, " is null ", "in(" & Trim(arrParamString(83)) & ")")
        'If Trim(arrParamString(84)) <> "" Then strSQL &= " And cHdr.DeptID " & IIf(InStr(Trim(LCase(arrParamString(84))), "null") > 0, " is null ", "in(" & Trim(arrParamString(84)) & ")")
        'If Trim(arrParamString(85)) <> "" Then strSQL &= " And cHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
        '    " Where aAddr.AssoID = cHdr.CustomerID And aAddr.AddrType = '01' " & _
        '    "   And aAddr.CountryID " & IIf(InStr(Trim(LCase(arrParamString(85))), "null") > 0, " is null ", "in(" & Trim(arrParamString(85)) & ") ") & " ) "

        ' Vendor; Vendor Contact; Vendor Country; Vendor Zone
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("cHdr.VendorID", arrParamString(82))
        strValue = "cHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = cHdr.VendorID And aAddr.AddrType = '01' ##WHERE##) "
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(87), strValue)
        strValue = "cHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = cHdr.VendorID And aAddr.AddrType = '01' ##WHERE##) "
        strSQL &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.ZoneID", arrParamString(88), strValue)
        ' ---------------------------------------------------------------

        ' -- Group by ---------------------------------------------------
        strValue = ""
        For i = 0 To 2
            If Trim(colXValue(i).Item("XValueID")) <> "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & Trim(colXValue(i).Item("XValueID"))
            If Trim(colXValue(i).Item("XValueDs")) <> "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & Trim(colXValue(i).Item("XValueDs"))
        Next
        If Trim(strValue) <> "" Then strSQL &= " Group by " & strValue & " "
        ' -- End - Group by ---------------------------------------------
        ' ====================================================================================================

        ' -- Build Main Query ------------------------------------
        strQuery = "Select tbl.GroupID1, tbl.GroupName1, tbl.GroupID2, tbl.GroupName2, tbl.GroupID3, tbl.GroupName3, " & _
            " SUM(tbl.ShipMTDValueCY) As ShipMTDValueCY, SUM(tbl.ShipYTDValueCY) As ShipYTDValueCY, " & _
            " SUM(tbl.ShipMTDValueLY) As ShipMTDValueLY, SUM(tbl.ShipYTDValueLY) As ShipYTDValueLY, " & _
            " SUM(tbl.ClaimMTDValueCY) As ClaimMTDValueCY, SUM(tbl.ClaimYTDValueCY) As ClaimYTDValueCY, " & _
            " SUM(tbl.ClaimMTDValueLY) As ClaimMTDValueLY, SUM(tbl.ClaimYTDValueLY) As ClaimYTDValueLY " & _
            " From (" & strSQL & ") tbl " & _
            " Group by tbl.GroupID1, tbl.GroupName1, tbl.GroupID2, tbl.GroupName2, tbl.GroupID3, tbl.GroupName3 " & _
            "      Having SUM(tbl.ClaimMTDValueCY) + SUM(tbl.ClaimYTDValueCY) + SUM(tbl.ClaimMTDValueLY) + SUM(tbl.ClaimYTDValueLY) > 0 " & _
            " Order by GroupName1, GroupID1, GroupName2, GroupID2, GroupName3, GroupID3 "
        ' ---------------------------------------------------------------
        Return strQuery
    End Function
    Public Function GetClaimRefView() As String
        Dim strClaimView, strSubView, sClaimHdrWhere, sPOHdrWhere, sPOItemHdrWhere As String
        Dim IsPOHdr, IsPOItemHdr As Boolean

        ' ------- Build Where -----------------------------
        sClaimHdrWhere = "" : sPOHdrWhere = "" : sPOItemHdrWhere = ""

        sClaimHdrWhere = " AND dbo.CDateInt(cHdr.ClaimDt,6) BETWEEN dbo.CDateInt('" & dtLYStart.ToString("dd-MMM-yyyy") & "',6) " & _
            "                   And dbo.CDateInt('" & dtCYMonth.ToString("dd-MMM-yyyy") & "',6) "

        ' --- Claim Status ----------------------------------------------
        Select Case Val(arrParamString(29))
            Case 1      ' Pending
                sClaimHdrWhere &= " And Convert(int,cHdr.Balance+cHdr.BHBalance) > 0 "
            Case 2      ' Settled
                sClaimHdrWhere &= " And Convert(int,cHdr.Balance+cHdr.BHBalance) <= 0 "
            Case 11     ' Pending (Self)
                sClaimHdrWhere &= " And Convert(int,cHdr.BHBalance) > 0 "
            Case 12     ' Settled (Self)
                sClaimHdrWhere &= " And Convert(int,cHdr.BHBalance) <= 0 "
            Case 21     ' Pending (Vendor)
                sClaimHdrWhere &= " And Convert(int,cHdr.Balance) > 0 "
            Case 22     ' Settled (Vendor)
                sClaimHdrWhere &= " And Convert(int,cHdr.Balance) <= 0 "
        End Select
        ' ---------------------------------------------------------------

        ' --- Claim Type ------------------------------------------------
        If Trim(arrParamString(30)) <> "" Then sClaimHdrWhere &= " And cHdr.ClaimTypeID = '" & Trim(arrParamString(30)) & "' "
        ' ---------------------------------------------------------------

        ' Customer; Buyer; Department; Customer Country
        sClaimHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("cHdr.CustomerID", arrParamString(81))
        sClaimHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("cHdr.BuyerID", arrParamString(83))
        sClaimHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("cHdr.DepartmentID", arrParamString(84))
        strValue = "cHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = cHdr.CustomerID And aAddr.AddrType = '01' ##WHERE##) "
        sClaimHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(85), strValue)


        ' Vendor; Vendor Contact; Vendor Country; Vendor Zone
        sClaimHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("cHdr.VendorID", arrParamString(82))
        sPOHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MerchID", arrParamString(86))
        strValue = "cHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = cHdr.VendorID And aAddr.AddrType = '01' ##WHERE##) "
        sClaimHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(87), strValue)
        strValue = "cHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = cHdr.VendorID And aAddr.AddrType = '01' ##WHERE##) "
        sClaimHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.ZoneID", arrParamString(88), strValue)

        ' Product Category
        strValue = "POItemHdr.ItemID in (Select itm.pRowID From ItemMst itm " & _
            " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
            " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
            " Where itm.pRowID = POItemHdr.ItemID ##WHERE##) "
        sPOItemHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.chrVal1", arrParamString(89), strValue)

        ' Product Sub-Category
        strValue = "POItemHdr.ItemID in (Select itm.pRowID From ItemMst itm " & _
            " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
            " Where itm.pRowID = POItemHdr.ItemID ##WHERE##) "
        sPOItemHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdProd.chrVal3", arrParamString(90), strValue)

        ' Product
        strValue = "POItemHdr.ItemID in (Select itm.pRowID From ItemMst itm " & _
                " Where itm.pRowID = POItemHdr.ItemID ##WHERE##) "
        sPOItemHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ProdID ", arrParamString(91), strValue)

        ' Team; MR; QR; LR; QPA
        sPOHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.TeamID", arrParamString(92))
        sPOHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MRTeam", arrParamString(93))
        sPOHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.QRID", arrParamString(94))
        sPOHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.LRID", arrParamString(95))
        sPOHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.QPAID", arrParamString(96))

        ' Season; Currency; Price Term; Payment Term; Shipment Term
        sPOHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.SeasonID", arrParamString(97))
        sPOHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CurrencyID", arrParamString(98))
        sPOHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.PriceTermID", arrParamString(99))
        sPOHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.PaymentID", arrParamString(100))
        sPOHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.ShipmentTerms", arrParamString(101))

        ' Base Material Category
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join vwItemMstMaterials ItmMat on ItmMat.ItemID = POItemDtl.ItemID " & _
            " Inner Join MaterialMst mm On mm.pRowID = ItmMat.MaterialID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        sPOItemHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("mm.CategoryID", arrParamString(102), strValue)

        ' Base Material
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join vwItemMstMaterials ItmMat on ItmMat.ItemID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        sPOItemHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItmMat.MaterialID", arrParamString(103), strValue)

        ' Production Route
        strValue = "POItemHdr.ItemID in (Select itm.pRowID From ItemMst itm " & _
            " Where itm.pRowID = POItemHdr.ItemID ##WHERE##) "
        sPOItemHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.TnAID ", arrParamString(104), strValue)

        ' Composition
        strValue = "POItemHdr.ItemID in (Select itm.pRowID From ItemMst itm " & _
            " Where itm.pRowID = POItemHdr.ItemID ##WHERE##) "
        sPOItemHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ComposID ", arrParamString(105), strValue)


        ' Quota Category
        strValue = "POItemHdr.ItemID in (Select itm.pRowID From ItemMst itm " & _
            " Where itm.pRowID = POItemHdr.ItemID  ##WHERE##) "
        sPOItemHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.QCatgID ", arrParamString(106), strValue)

        ' Ship Via
        sPOItemHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.ShipModeID ", arrParamString(107))
        sPOItemHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfLoadingID ", arrParamString(108))
        sPOItemHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfDischargeID ", arrParamString(109))
        ' -------------------------------------------------

        IsPOItemHdr = (Val(strXValueIdx(0)) >= 36 And Val(strXValueIdx(0)) <= 55) Or (Val(strXValueIdx(1)) >= 36 And Val(strXValueIdx(1)) <= 55) Or (Val(strXValueIdx(2)) >= 36 And Val(strXValueIdx(2)) <= 55)
        If Not IsPOItemHdr And Trim(sPOItemHdrWhere) <> "" Then IsPOItemHdr = True
        If Not IsPOItemHdr Then
            IsPOHdr = (Val(strXValueIdx(0)) >= 21 And Val(strXValueIdx(0)) <= 35) Or (Val(strXValueIdx(1)) >= 21 And Val(strXValueIdx(1)) <= 35) Or (Val(strXValueIdx(2)) >= 21 And Val(strXValueIdx(2)) <= 35)
        Else : IsPOHdr = True
        End If
        If Not IsPOHdr And Trim(sPOHdrWhere) <> "" Then IsPOHdr = True

        ' ------- Claim Against Purchase Order ------------
        strSubView = ""
        If IsPOHdr Or IsPOItemHdr Then
            strSubView = " Select DISTINCT POHdr.MerchID, POHdr.TeamID, POHdr.MRTeam, POHdr.QRID, POHdr.LRID, POHdr.QPAID, " & _
                " POHdr.SeasonID, POHdr.PriceTermID, POHdr.PaymentID, POHdr.ShipmentTerms, " & _
                " 0 As OrderType, Convert(char(10),null) As POLevelID, 2 As ColorID, "
            If IsPOItemHdr Then
                strSubView &= " POItemHdr.ItemID, POItemHdr.ShipModeID, POItemHdr.PortofLoadingID, POItemHdr.PortOfDischargeID, "
            Else
                strSubView &= " Convert(char(10),null) As ItemID, Convert(char(10),null) As ShipModeID, Convert(char(10),null) As PortofLoadingID, Convert(char(10),null) As PortOfDischargeID, "
            End If
            strSubView &= " ClaimPODtl.ClaimHdrID " & _
                " From ClaimPODtl " & _
                " Inner Join ClaimHdr cHdr on cHdr.pRowID = ClaimPODtl.ClaimHdrID " & _
                " Inner Join POHdr on POHdr.pRowID = ClaimPODtl.POID " & _
                " Left Join GenMst cType On cType.pGenRowID = cHdr.ClaimTypeID And cType.GenID = '352' "
            If IsPOItemHdr Then
                strSubView &= " LEFT JOIN POItemHdr on POItemHdr.POID = ClaimPODtl.POID " & _
                    "                       AND POItemHdr.pRowID in (SELECT MIN(pRowID) FROM POItemHdr POItemHdr1 " & _
                    "                                                   WHERE POItemHdr1.POID = POItemHdr.POID " & Trim(sPOItemHdrWhere) & " ) "
            End If
            strSubView &= " Where 1=1 " & sClaimHdrWhere & " " & Trim(sPOHdrWhere) & " " & Trim(sPOItemHdrWhere) & " "
            strSubView &= "   And ISNULL(cType.numVal1,0) = 0 "
            strSubView &= " And " & MISReportFx.POFxn.GetUserInPOTeamCount(, , MISReportFx.ContactType, MISReportFx.UserID, MISReportFx.IsSrMgmt, MISReportFx.ContactID, MISReportFx.AssoContactID) & " > 0 "

            ' PO Types
            If Val(arrParamString(22)) > 0 Then
                If Val(arrParamString(22)) = 1 Then
                    strSubView &= " And Convert(int, POHdr.POType) <= 1 "
                Else
                    strSubView &= " And Convert(int, POHdr.POType) = " & Val(arrParamString(22)) & " "
                End If
            End If
            strSubView &= " And Convert(int, POHdr.POType) < 50 "
            If Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then
                strSubView &= " And Convert(int, POHdr.POType) in (" & Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) & ") "
            End If

        Else
            strSubView = " Select Convert(char(10),null) As MerchID, " & _
                " Convert(char(10),null) As TeamID, Convert(char(10),null) As MRTeam, Convert(char(10),null) As QRID, Convert(char(10),null) As LRID, Convert(char(10),null) As QPAID, " & _
                " Convert(char(10),null) As SeasonID, Convert(char(10),null) As PriceTermID, Convert(char(10),null) As PaymentID, Convert(char(10),null) As ShipmentTerms, " & _
                " 0 As OrderType, Convert(char(10),null) As POLevelID, 2 As ColorID, " & _
                " Convert(char(10),null) As ItemID, Convert(char(10),null) As ShipModeID, Convert(char(10),null) As PortofLoadingID, Convert(char(10),null) As PortOfDischargeID, " & _
                " Convert(char(10),null) As ClaimHdrID "
        End If

        If Trim(arrParamString(31)) = 1 Then
            strValue = "cHdr.ClaimAmt"
        ElseIf Trim(arrParamString(31)) = 2 Then
            strValue = "cHdr.BHClaimAmt"
        Else : strValue = "(cHdr.ClaimAmt+cHdr.BHClaimAmt)"
        End If
        strClaimView = " Select cHdr.pRowID As ClaimHdrID, cHdr.CustRefNoPo, cHdr.CustRefNoSamp, " & _
            " cHdr.CustomerID, cHdr.BuyerID, cHdr.DepartmentID As DeptID, cHdr.VendorID, " & _
            " PO.MerchID, PO.TeamID, PO.MRTeam, PO.QRID, PO.LRID, PO.QPAID, " & _
            " PO.SeasonID, PO.PriceTermID, PO.PaymentID, PO.ShipmentTerms, " & _
            " PO.OrderType, PO.POLevelID, PO.ColorID, " & _
            " PO.ItemID, PO.ShipModeID, PO.PortofLoadingID, PO.PortOfDischargeID, " & _
            " cHdr.Currency As CurrencyID, cHdr.ClaimDt, " & strValue & " As ClaimAmt " & _
            " From ClaimHdr cHdr " & _
            " Left Join GenMst cType On cType.pGenRowID = cHdr.ClaimTypeID And cType.GenID = '352' " & _
            " " & IIf(IsPOHdr Or IsPOItemHdr, "INNER", "LEFT") & " JOIN (" & strSubView & ") PO on PO.ClaimHdrID = cHdr.pRowID " & _
            " Where 1=1 " & Trim(sClaimHdrWhere) & " " & _
            "   And ISNULL(cType.numVal1,0) = 0 " & _
            "       AND cHdr.pRowID in (SELECT cPODtl.ClaimHdrID From ClaimPODtl cPODtl WHERE cPODtl.ClaimHdrID = cHdr.pRowID) "
        ' ---------------------------------------------------------------

        ' ------- Claim Against Sample Request ------------
        strClaimView &= "               UNION               " & _
            " Select cHdr.pRowID As ClaimHdrID, cHdr.CustRefNoPo, cHdr.CustRefNoSamp, " & _
            " cHdr.CustomerID, cHdr.BuyerID, cHdr.DepartmentID As DeptID, cHdr.VendorID, SampleRqstHdr.VenMerchID As MerchID, " & _
            " SampleRqstHdr.TeamID, SampleRqstHdr.MRTeam, SampleRqstHdr.QRID, SampleRqstHdr.LRID, SampleRqstHdr.QPAID, " & _
            " SampleRqstHdr.SeasonID, SampleRqstHdr.PriceTermID, Convert(char(10),null) As PaymentID, Convert(char(10),null) As ShipmentTerms, " & _
            " 0 As OrderType, Convert(char(10),null) As POLevelID, 2 As ColorID, " & _
            " SampleRqstHdr.ItemID, Convert(char(10),null) As ShipModeID, Convert(char(10),null) As PortofLoadingID, Convert(char(10),null) As PortOfDischargeID, " & _
            " cHdr.Currency As CurrencyID, cHdr.ClaimDt, cHdr.ClaimAmt " & _
            " From ClaimHdr cHdr " & _
            " Left Join GenMst cType On cType.pGenRowID = cHdr.ClaimTypeID And cType.GenID = '352' " & _
            " Inner Join SampleRqstHdr on SampleRqstHdr.pRowID = cHdr.CustRefNoSamp " & _
            " Where cHdr.CustRefNoSamp is not null " & sClaimHdrWhere & " " & _
            "   And ISNULL(cType.numVal1,0) = 0 " & _
            "       AND cHdr.pRowID not in (SELECT cPODtl.ClaimHdrID From ClaimPODtl cPODtl WHERE cPODtl.ClaimHdrID = cHdr.pRowID) "
        If MISReportFx.ContactType = 1 Then          ' Customer
            strClaimView &= " And SampleRqstHdr.CustomerID = '" & MISReportFx.ContactID & "' "
            If Trim(MISReportFx.AssoContactID) <> "" Then strClaimView &= " And (SampleRqstHdr.CustBuyerID is null Or POHdr.BuyerID = '" & Trim(MISReportFx.AssoContactID) & "') "
        ElseIf MISReportFx.ContactType = 2 Then      ' Vendor
            strClaimView &= " And SampleRqstHdr.VendorID = '" & MISReportFx.ContactID & "' "
            If Trim(MISReportFx.AssoContactID) <> "" Then strClaimView &= " And (SampleRqstHdr.VenMerchID is null Or POHdr.MerchID = '" & Trim(MISReportFx.AssoContactID) & "') "
        Else
            strClaimView &= " AND ISNULL((Select Min(Case UserTeams.UserType When '05' Then '00' Else UserTeams.UserType End) From UserTeams " & _
                "           Where (UserTeams.UserType = '05' " & _
                "               Or UserTeams.UserType+'|'+UserTeams.SubTeamID in ('00|'+SampleRqstHdr.TeamID, '01|'+SampleRqstHdr.MRTeam, '03|'+ISNULL(SampleRqstHdr.QRID, ''), '04|'+ISNULL(SampleRqstHdr.QPAID,''), '02|'+ISNULL(SampleRqstHdr.LRID, '')) ) " & _
                "           And UserTeams.UserID = '" & MISReportFx.UserID & "'),'-1') >= 0 "
        End If
        ' -------------------------------------------------
        ' ------- Claim w/o PO Or Sample Request ----------
        strClaimView &= "               UNION                " & _
            " Select cHdr.pRowID As ClaimHdrID, cHdr.CustRefNoPo, cHdr.CustRefNoSamp, " & _
            " cHdr.CustomerID, cHdr.BuyerID, cHdr.DepartmentID As DeptID, cHdr.VendorID, Convert(char(10),null) As MerchID, " & _
            " Convert(char(10),null) As TeamID, Convert(char(10),null) As MRTeam, Convert(char(10),null) As QRID, Convert(char(10),null) As LRID, Convert(char(10),null) As QPAID, " & _
            " Convert(char(10),null) As SeasonID, Convert(char(10),null) As PriceTermID, Convert(char(10),null) As PaymentID, Convert(char(10),null) As ShipmentTerms, " & _
            " 0 As OrderType, Convert(char(10),null) As POLevelID, 2 As ColorID, " & _
            " Convert(char(10),null) As ItemID, Convert(char(10),null) As ShipModeID, Convert(char(10),null) As PortofLoadingID, Convert(char(10),null) As PortOfDischargeID, " & _
            " cHdr.Currency As CurrencyID, cHdr.ClaimDt, cHdr.ClaimAmt " & _
            " From ClaimHdr cHdr " & _
            " Left Join GenMst cType On cType.pGenRowID = cHdr.ClaimTypeID And cType.GenID = '352' " & _
            " Where cHdr.CustRefNoPo is null And cHdr.CustRefNoSamp is null " & sClaimHdrWhere & " " & _
            "   And ISNULL(cType.numVal1,0) = 0 " & _
            "   AND cHdr.pRowID not in (SELECT cPODtl.ClaimHdrID From ClaimPODtl cPODtl WHERE cPODtl.ClaimHdrID = cHdr.pRowID) "
        ' -------------------------------------------------
        Return strClaimView
    End Function
#End Region

#Region " Inspection Summaries "
    Public Sub GenerateInspectionSummaries()
        ' ============== Fetch Data ======================================================================
        ' ---- Build Query ----------------------------------------------
        strQry = GenerateInspectionSummariesQuery()
        ' ---------------------------------------------------------------

        ' -- Execute Query ----------------------------------------------
        Dim dtTemp As DataTable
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
        ' -- Generate XML -----------------------------------------------
        If MISReportFx.OpenMode = 10 Then
            MISReportFx.MakeFileXML(MISReportFx.OpenMode, dtTemp)
            MISReportFx.Status = MISReports.enumStatus.Completed
            Exit Sub
        End If
        ' ---------------------------------------------------------------
        ' ================================================================================================

        ' -- Format Report ----------------------------------------------
        Dim strCaptionValue, strInspectionName As String

        strInspectionName = ""
        If Trim(arrParamString(28)) <> "" Then
            strInspectionName = MISReportFx.FrontObject.RetrieveInfo("GenMst", "pGenRowID = '" & Trim(arrParamString(28)) & "'", "MainDescr") & " "
        End If
        strCaptionValue = "No. Of " & strInspectionName & " Inspections during the period<br />" & Format(dtCYStart, "MMM yyyy") & "<br />to " & Format(dtCYMonth, "MMM yyyy") & ""

        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td colspan='2' align='center' valign='top'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
        If MISReportFx.RepID = "MIS084" Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='GroupHead'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='7' align=left valign=middle class=''>Inspection Summaries</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        End If

        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='40%' rowspan='2' colspan='3' align=center valign=middle class='silver GroupBorderLeft BorderTop BorderRightWhite questions Bold'>" & Trim(strReportCaption) & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='60%' colspan='4' align=center valign=middle class='silver GroupBorderTop GroupBorderRight questions Bold'>" & strCaptionValue & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questions Bold'>Accepted</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questions Bold'>Rejected</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questions Bold'>Aborted</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver BorderTopWhite GroupBorderRight questions Bold'>Total</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        ' ---------------------------------------------------------------

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='7' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------

        Dim i, k, intT1Count, intT2Count, intGroup3Count As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strDrillAnchor, strAnchor, strGroupString As String
        Dim dblInspAccepted, dblInspRejected, dblInspAborted, dblInspTotal As Double
        Dim dblT2InspAccepted, dblT2InspRejected, dblT2InspAborted, dblT2InspTotal As Double
        Dim dblT1InspAccepted, dblT1InspRejected, dblT1InspAborted, dblT1InspTotal As Double
        Dim dblGInspAccepted, dblGInspRejected, dblGInspAborted, dblGInspTotal As Double
        Dim blnGroup1Printed, blnGroup2Printed As Boolean

        i = 0 : dblGInspAccepted = 0 : dblGInspRejected = 0 : dblGInspAborted = 0 : dblGInspTotal = 0
        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : blnGroup1Printed = False
            intT1Count = 0 : dblT1InspAccepted = 0 : dblT1InspRejected = 0 : dblT1InspAborted = 0 : dblT1InspTotal = 0

            Do While i < dtTemp.Rows.Count             ' Group 2 Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit Do
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : blnGroup2Printed = False
                intT2Count = 0 : dblT2InspAccepted = 0 : dblT2InspRejected = 0 : dblT2InspAborted = 0 : dblT2InspTotal = 0
                intGroup3Count = dtTemp.Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ").Length

                While i < dtTemp.Rows.Count     ' Detail Loop
                    If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Then Exit While
                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))

                    ' ---- Get Values into Variables ------------------------------------------
                    dblInspAccepted = dtTemp.Rows(i).Item("InspAccepted")
                    dblInspRejected = dtTemp.Rows(i).Item("InspRejected")
                    dblInspAborted = dtTemp.Rows(i).Item("InspAborted")
                    dblInspTotal = dtTemp.Rows(i).Item("InspTotal")

                    dblT2InspAccepted += dblInspAccepted : dblT2InspRejected += dblInspRejected
                    dblT2InspAborted += dblInspAborted : dblT2InspTotal += dblInspTotal

                    dblT1InspAccepted += dblInspAccepted : dblT1InspRejected += dblInspRejected
                    dblT1InspAborted += dblInspAborted : dblT1InspTotal += dblInspTotal

                    dblGInspAccepted += dblInspAccepted : dblGInspRejected += dblInspRejected
                    dblGInspAborted += dblInspAborted : dblGInspTotal += dblInspTotal
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 1 -----------------------------------------------
                    If Trim(strGroupID1) <> "" And Not blnGroup1Printed Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' align='left' valign='top' class='GroupBorderLeft BorderRight BorderTopSilver questions Bold'>" & Trim(strGroupName1) & "</td>")
                        For k = 1 To 4
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(k = 4, "GroupBorderRight", "BorderRight") & " BorderTopSilver questions Bold'>&nbsp;</td>")
                        Next
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        blnGroup1Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 2 -----------------------------------------------
                    If Trim(strGroupID2) <> "" And Not blnGroup2Printed And intGroup3Count > 1 Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='GroupBorderLeft " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' align='left' valign='top' class='BorderRight " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>" & Trim(strGroupName2) & "</td>")
                        For k = 1 To 4
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(k = 4, "GroupBorderRight", "BorderRight") & " " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;</td>")
                        Next
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        blnGroup2Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Details ------------------------------------------------------
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3)
                    strDrillAnchor = GetAnchorStringMIS084(strGroupString)

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    If intGroup3Count > 1 Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='GroupBorderLeft BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questions'>" & strDrillAnchor & "" & IIf(Trim(dtTemp.Rows(i).Item("GroupName3")) = "", Trim(dtTemp.Rows(i).Item("GroupName2")), Trim(dtTemp.Rows(i).Item("GroupName3"))) & "</a>&nbsp;</td>")
                    Else
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='GroupBorderLeft " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='38%' align='left' valign='top' class='" & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strDrillAnchor & "" _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName2"))) _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "" Or Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", " - ") _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName3"))) _
                            & "</a>&nbsp;</td>")
                    End If
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='15%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & IIf(dblInspAccepted > 0, Format(dblInspAccepted, "##,##0;(##,###)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='15%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & IIf(dblInspRejected > 0, Format(dblInspRejected, "##,##0;(##,###)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='15%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & IIf(dblInspAborted > 0, Format(dblInspAborted, "##,##0;(##,##0)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='15%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " GroupBorderRight questions'>" & IIf(dblInspTotal > 0, Format(dblInspTotal, "##,##0;(##,##0)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                    ' -------------------------------------------------------------------------

                    i += 1 : intT2Count += 1
                End While       ' Detail Loop
                ' ---- Print Group 2 Footer - Totals --------------------------------------
                If Trim(strGroupName2) <> "" Then
                End If

                If Trim(strGroupName2) <> "" And intT2Count > 1 Then
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2)
                    strDrillAnchor = GetAnchorStringMIS084(strGroupString)

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeft BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strDrillAnchor & "Sub Total</a>&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='15%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & IIf(dblT2InspAccepted > 0, Format(dblT2InspAccepted, "##,##0;(##,###)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='15%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & IIf(dblT2InspRejected > 0, Format(dblT2InspRejected, "##,##0;(##,###)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='15%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & IIf(dblT2InspAborted > 0, Format(dblT2InspAborted, "##,##0;(##,##0)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='15%' nowrap align=right valign='top' class='BorderTop GroupBorderRight questions Bold'>" & IIf(dblT2InspTotal > 0, Format(dblT2InspTotal, "##,##0;(##,##0)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                End If
                intT1Count += 1
                ' -------------------------------------------------------------------------
            Loop       ' Group Loop
            ' ---- Print Group 1 Footer - Totals --------------------------------------
            If Trim(strGroupName1) <> "" And intT1Count > 1 Then
                strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1)
                strDrillAnchor = GetAnchorStringMIS084(strGroupString)

                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeft BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='38%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strDrillAnchor & "Total</a>&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='15%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & IIf(dblT1InspAccepted > 0, Format(dblT1InspAccepted, "##,##0;(##,###)"), "&nbsp;") & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='15%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & IIf(dblT1InspRejected > 0, Format(dblT1InspRejected, "##,##0;(##,###)"), "&nbsp;") & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='15%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & IIf(dblT1InspAborted > 0, Format(dblT1InspAborted, "##,##0;(##,##0)"), "&nbsp;") & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='15%' nowrap align=right valign='top' class='BorderTop GroupBorderRight questions Bold'>" & IIf(dblT1InspTotal > 0, Format(dblT1InspTotal, "##,##0;(##,##0)"), "&nbsp;") & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

            End If
            ' -------------------------------------------------------------------------
        End While       ' Group Loop

        ' ---- Print Summary - Grand Totals ---------------------------------------
        strDrillAnchor = GetAnchorStringMIS084("")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='40%' colspan='3' align='left' valign='top' class='GroupBorderLeft GroupBorderTop GroupBorderBottom BorderRightWhite questions Bold'>" & strDrillAnchor & "Grand Total</a>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='15%' nowrap align=right valign='top' class='GroupBorderTop GroupBorderBottom BorderRightWhite questions Bold'>" & IIf(dblGInspAccepted > 0, Format(dblGInspAccepted, "##,##0;(##,###)"), "&nbsp;") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='15%' nowrap align=right valign='top' class='GroupBorderTop GroupBorderBottom BorderRightWhite questions Bold'>" & IIf(dblGInspRejected > 0, Format(dblGInspRejected, "##,##0;(##,###)"), "&nbsp;") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='15%' nowrap align=right valign='top' class='GroupBorderTop GroupBorderBottom BorderRightWhite questions Bold'>" & IIf(dblGInspAborted > 0, Format(dblGInspAborted, "##,##0;(##,##0)"), "&nbsp;") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='15%' nowrap align=right valign='top' class='GroupBorderTop GroupBorderBottom GroupBorderRight questions Bold'>" & IIf(dblGInspTotal > 0, Format(dblGInspTotal, "##,##0;(##,##0)"), "&nbsp;") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr></table>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</td></tr>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td colspan='2' class='FourPX'>&nbsp;</td></tr>")
        ' -------------------------------------------------------------------------

        ' ----- Create Graph ---------------------------------------------------
        If MISReportFx.blnDownloadGraph AndAlso MISReportFx.OpenMode > 5 Then ' for download only
            Dim chart As MISChart
            chart = New MISChart("MIS084D", dtTemp, arrParamString)
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td>" & chart.GetImageTag() & "</td></tr>")
        End If
        ' ----------------------------------------------------------------------
    End Sub
    Public Function GenerateInspectionSummariesQuery() As String
        Dim strSQL, strView As String


        '' --- Get X Value ----------------------------------------------
        Dim colXValue(2) As Collection
        colXValue(0) = MISReportFx.GetXValueQR(Val(strXValueIdx(0)), Val(strXValueIdx(1)), Val(strXValueIdx(2)), 0)
        colXValue(1) = MISReportFx.GetXValueQR(Val(strXValueIdx(1)), Val(strXValueIdx(0)), Val(strXValueIdx(2)), 1)
        colXValue(2) = MISReportFx.GetXValueQR(Val(strXValueIdx(2)), Val(strXValueIdx(0)), Val(strXValueIdx(1)), 2)
        '' --------------------------------------------------------------

        ' ============= Build Inspection View =======================================================================
        ' ---- Build Query ----------------------------------------------
        strView = " Select DISTINCT qHdr.Status, qHdr.pRowID, QHdr.InspectionDt, " & _
            " " & IIf(Trim(colXValue(0).Item("XValueID")) = "", "''", Trim(colXValue(0).Item("XValueID"))) & " As GroupID1, " & _
            " " & IIf(Trim(colXValue(0).Item("XValueDs")) = "", "''", Trim(colXValue(0).Item("XValueDs"))) & " As GroupName1, " & _
            " " & IIf(Trim(colXValue(1).Item("XValueID")) = "", "''", Trim(colXValue(1).Item("XValueID"))) & " As GroupID2, " & _
            " " & IIf(Trim(colXValue(1).Item("XValueDs")) = "", "''", Trim(colXValue(1).Item("XValueDs"))) & " As GroupName2, " & _
            " " & IIf(Trim(colXValue(2).Item("XValueID")) = "", "''", Trim(colXValue(2).Item("XValueID"))) & " As GroupID3, " & _
            " " & IIf(Trim(colXValue(2).Item("XValueDs")) = "", "''", Trim(colXValue(2).Item("XValueDs"))) & " As GroupName3 " & _
            " From QRFeedbackHdr qHdr " & _
            " Inner Join QRPOItemDtl qDtl on qDtl.QRHdrID = qHdr.pRowID " & _
            " Inner Join POItemDtl on POItemDtl.pRowID = qDtl.POItemDtlRowID " & _
            " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
            " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
            " " & Trim(colXValue(0).Item("JoinON")) & " " & _
            " " & Trim(colXValue(1).Item("JoinON")) & " " & _
            " " & Trim(colXValue(2).Item("JoinON")) & " " & _
            " Where QHdr.Status in (20,40,45,50,60,62) " & _
            "       And dbo.CDateInt(QHdr.InspectionDt,6) BETWEEN dbo.CDateInt('" & dtCYStart.ToString("dd-MMM-yyyy") & "',6) " & _
            "               And dbo.CDateInt('" & dtCYMonth.ToString("dd-MMM-yyyy") & "',6) "

        If Trim(arrParamString(28)) <> "" Then strView &= " And qHdr.ActivityID = '" & Trim(arrParamString(28)) & "' "

        strView &= " And " & MISReportFx.POFxn.GetUserInPOTeamCount(, , MISReportFx.ContactType, MISReportFx.UserID, MISReportFx.IsSrMgmt, MISReportFx.ContactID, MISReportFx.AssoContactID) & " > 0 "
        ' ---------------------------------------------------------------

        ' -- PO Types ---------------------------------------------------
        If Val(arrParamString(22)) > 0 Then
            If Val(arrParamString(22)) = 1 Then
                strView &= " And Convert(int, POHdr.POType) <= 1 "
            Else
                strView &= " And Convert(int, POHdr.POType) = " & Val(arrParamString(22)) & " "
            End If
        End If
        strView &= " And Convert(int, POHdr.POType) < 50 "
        If Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then
            strView &= " And Convert(int, POHdr.POType) in (" & Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) & ") "
        End If
        ' ---------------------------------------------------------------

        '' --- Handling Filter Criteria ---------------------------------
        ' Customer; Buyer; Department; Customer Country
        strView &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CustomerID", arrParamString(81))
        strView &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.BuyerID", arrParamString(83))
        strView &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.DeptID", arrParamString(84))
        ' Customer Country
        strValue = "POHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.CustomerID And aAddr.AddrType = '01' ##WHERE##) "
        strView &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(85), strValue)

        ' Vendor; Vendor Contact; Vendor Country; Vendor Zone
        strView &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.VendorID", arrParamString(82))
        strView &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MerchID", arrParamString(86))
        ' Vendor Country
        strValue = "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE##) "
        strView &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(87), strValue)
        ' Vendor Zone
        strValue = "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE##) "
        strView &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.ZoneID", arrParamString(88), strValue)

        ' Product Category
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
            " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strView &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.chrVal1", arrParamString(89), strValue)

        ' Product Sub-Category
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strView &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdProd.chrVal3", arrParamString(90), strValue)

        ' Product
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strView &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ProdID", arrParamString(91), strValue)

        ' Team; MR; QR; LR; QPA
        strView &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.TeamID", arrParamString(92))
        strView &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MRTeam", arrParamString(93))

        strView &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.QRID", arrParamString(94))
        strView &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.LRID", arrParamString(95))
        strView &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.QPAID", arrParamString(96))

        ' Season; Currency; Price Term; Payment Term; Shipment Term
        strView &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.SeasonID", arrParamString(97))
        strView &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CurrencyID", arrParamString(98))
        strView &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.PriceTermID", arrParamString(99))
        strView &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.PaymentID", arrParamString(100))
        strView &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.ShipmentTerms", arrParamString(101))

        ' Base Material Category
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join vwItemMstMaterials ItmMat on ItmMat.ItemID = POItemDtl.ItemID " & _
            " Inner Join MaterialMst mm On mm.pRowID = ItmMat.MaterialID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strView &= MISReportFx.FrontObject.GetMultiSelectionHelp("mm.CategoryID", arrParamString(102), strValue)

        ' Base Material
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join vwItemMstMaterials ItmMat on ItmMat.ItemID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strView &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItmMat.MaterialID", arrParamString(103), strValue)


        ' Production Route
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strView &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.TnAID", arrParamString(104), strValue)

        ' Composition
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strView &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ComposID", arrParamString(105), strValue)

        ' Quota Category
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strView &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.QCatgID", arrParamString(106), strValue)

        ' Ship Via
        strView &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.ShipModeID", arrParamString(107))
        strView &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfLoadingID", arrParamString(108))
        strView &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfDischargeID", arrParamString(109))

        ' Project Name
        strView &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.ProjectName", arrParamString(110))
        ' Company
        strView &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CompanyID", arrParamString(111))

        ' -- End - Selection Criteria ----------------------------

        '' -- Group by --------------------------------------------
        'strView &= " Group by qHdr.Status, qHdr.pRowID "
        'If Trim(colXValue.Item("XValueID")) <> "" Then strView &= ", " & Trim(colXValue.Item("XValueID"))
        'If Trim(colXValue.Item("XValueDs")) <> "" Then strView &= ", " & Trim(colXValue.Item("XValueDs"))
        '' -- End - Group by --------------------------------------
        ' ===========================================================================================================

        ' ---- Build Query ----------------------------------------------
        strSQL = " Select  tbl.GroupID1, tbl.GroupName1, tbl.GroupID2, tbl.GroupName2, tbl.GroupID3, tbl.GroupName3, " & _
            " InspTotal = SUM(1), " & _
            " InspAccepted = SUM(Case When tbl.Status in (40,45,50) Then 1 Else 0 End), " & _
            " InspRejected = SUM(Case When tbl.Status in (60,62) Then 1 Else 0 End), " & _
            " InspAborted = SUM(Case When tbl.Status = 20 Then 1 Else 0 End) " & _
            " From (" & strView & ") tbl " & _
            " Where 1=1 " & _
            " Group by  tbl.GroupID1, tbl.GroupName1, tbl.GroupID2, tbl.GroupName2, tbl.GroupID3, tbl.GroupName3 " & _
            " Order by tbl.GroupName1, tbl.GroupID1, tbl.GroupName2, tbl.GroupID2, tbl.GroupName3, tbl.GroupID3 "
        ' ---------------------------------------------------------------
        Return strSQL
    End Function
    Public Function GenerateInspectionSummariesQueryV1() As String
        Dim strSQL, strWhere As String
        Dim intAddedJoin As Int16
        Dim colXValue As Collection

        '' --- Get X Value ----------------------------------------------
        colXValue = MISReportFx.GetXValueQR(Val(strXValueIdx), 0, 0, 0)
        intAddedJoin = Val(colXValue.Item("AddOnJoin"))
        '' --------------------------------------------------------------


        ' ==================== Handling Filter Criteria ============================================================
        strWhere = ""
        '' --- At 0 Level - No Nested Query Required --------------------
        ' Customer; Buyer; Department; Customer Country
        If Trim(arrParamString(81)) <> "" Then      ' Customer
            strWhere &= " And QHdr.CustomerID  " & IIf(InStr(Trim(LCase(arrParamString(81))), "null") > 0, " is null ", "in(" & Trim(arrParamString(81)) & ")")
        End If

        ' Vendor; Vendor Contact; Vendor Country
        If Trim(arrParamString(82)) <> "" Then      ' Vendor
            strWhere &= " And POHdr.VendorID " & IIf(InStr(Trim(LCase(arrParamString(82))), "null") > 0, " is null ", "in(" & Trim(arrParamString(82)) & ")")
        End If

        If Trim(arrParamString(92)) <> "" Then      ' QR
            strWhere &= " And QHdr.QRID " & IIf(InStr(Trim(LCase(arrParamString(92))), "null") > 0, " is null ", "in(" & Trim(arrParamString(92)) & ")")
        End If

        If Trim(arrParamString(85)) <> "" Then      ' Customer Country
            strWhere &= " And QHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
                " Where aAddr.AssoID = QHdr.CustomerID And aAddr.AddrType = '01' " & _
                "   And aAddr.CountryID " & IIf(InStr(Trim(LCase(arrParamString(85))), "null") > 0, " is null ", "in(" & Trim(arrParamString(85)) & ") ") & " ) "
        End If

        If Trim(arrParamString(87)) <> "" Then      ' Vendor Country
            strWhere &= " And QHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
                " Where aAddr.AssoID = QHdr.VendorID And aAddr.AddrType = '01' " & _
                "   And aAddr.CountryID " & IIf(InStr(Trim(LCase(arrParamString(87))), "null") > 0, " is null ", "in(" & Trim(arrParamString(87)) & ") ") & " ) "
        End If

        '' --------------------------------------------------------------

        '' --- At 1 Level - Nested Query with POItemDtl -----------------
        ' Product Category
        If Trim(arrParamString(88)) <> "" Then      ' Product Category
            If intAddedJoin < 1 Then
                strWhere &= " And qHdr.pRowID " & _
                    "   in (Select qDtl.QRHdrID From QRPOItemDtl qDtl " & _
                    "       Inner Join POItemDtl on POItemDtl.pRowID = qDtl.POItemDtlRowID " & _
                    "       Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                    "       Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
                    "       Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
                    "           And gdSC.chrVal1 " & IIf(InStr(Trim(LCase(arrParamString(88))), "null") > 0, " is null ", "in(" & Trim(arrParamString(88)) & ") ") & _
                    "       Where qDtl.QRHdrID = qHdr.pRowID ) "
            Else
                strWhere &= " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                    " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
                    " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
                    "   And gdSC.chrVal1 " & IIf(InStr(Trim(LCase(arrParamString(88))), "null") > 0, " is null ", "in(" & Trim(arrParamString(88)) & ") ") & "  "
            End If
        End If

        ' Product
        If Trim(arrParamString(89)) <> "" Then      ' Product
            If intAddedJoin < 1 Then
                strWhere &= " And qHdr.pRowID " & _
                    "   in (Select qDtl.QRHdrID From QRPOItemDtl qDtl " & _
                    "       Inner Join POItemDtl on POItemDtl.pRowID = qDtl.POItemDtlRowID " & _
                    "       Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                    "           itm.ProdID " & IIf(InStr(Trim(LCase(arrParamString(89))), "null") > 0, " is null ", "in(" & Trim(arrParamString(89)) & ") ") & _
                    "       Where qDtl.QRHdrID = qHdr.pRowID ) "
            Else
                strWhere &= " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                    "   And itm.ProdID " & IIf(InStr(Trim(LCase(arrParamString(89))), "null") > 0, " is null ", "in(" & Trim(arrParamString(89)) & ") ") & " "
            End If
        End If
        '' --------------------------------------------------------------

        '' --- At 2 Level - Nested Query with POItemHdr -----------------
        ' Ship Via; Port Of Loading; Port Of Discharge
        If Trim(arrParamString(100)) <> "" Then      ' Ship Via
            If intAddedJoin < 2 Then
                strWhere &= " And qHdr.pRowID " & _
                    "   in (Select qDtl.QRHdrID From QRPOItemDtl qDtl " & _
                    "       Inner Join POItemDtl on POItemDtl.pRowID = qDtl.POItemDtlRowID " & _
                    "       Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                    "           And POItemHdr.ShipModeID " & IIf(InStr(Trim(LCase(arrParamString(100))), "null") > 0, " is null ", "in(" & Trim(arrParamString(100)) & ")") & _
                    "       Where qDtl.QRHdrID = qHdr.pRowID ) "
            Else
                strWhere &= " And POItemHdr.ShipModeID " & IIf(InStr(Trim(LCase(arrParamString(100))), "null") > 0, " is null ", "in(" & Trim(arrParamString(100)) & ")")
            End If
        End If

        If Trim(arrParamString(101)) <> "" Then      ' Port Of Loading
            If intAddedJoin < 2 Then
                strWhere &= " And qHdr.pRowID " & _
                    "   in (Select qDtl.QRHdrID From QRPOItemDtl qDtl " & _
                    "       Inner Join POItemDtl on POItemDtl.pRowID = qDtl.POItemDtlRowID " & _
                    "       Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                    "           And POItemHdr.PortOfLoadingID " & IIf(InStr(Trim(LCase(arrParamString(101))), "null") > 0, " is null ", "in(" & Trim(arrParamString(101)) & ")") & _
                    "       Where qDtl.QRHdrID = qHdr.pRowID ) "
            Else
                strWhere &= " And POItemHdr.PortOfLoadingID  " & IIf(InStr(Trim(LCase(arrParamString(101))), "null") > 0, " is null ", "in(" & Trim(arrParamString(101)) & ")")
            End If
        End If

        If Trim(arrParamString(102)) <> "" Then      ' Port Of Discharge
            If intAddedJoin < 2 Then
                strWhere &= " And qHdr.pRowID " & _
                    "   in (Select qDtl.QRHdrID From QRPOItemDtl qDtl " & _
                    "       Inner Join POItemDtl on POItemDtl.pRowID = qDtl.POItemDtlRowID " & _
                    "       Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                    "           And POItemHdr.PortOfDischargeID " & IIf(InStr(Trim(LCase(arrParamString(102))), "null") > 0, " is null ", "in(" & Trim(arrParamString(102)) & ")") & _
                    "       Where qDtl.QRHdrID = qHdr.pRowID ) "
            Else
                strWhere &= " And POItemHdr.PortOfDischargeID  " & IIf(InStr(Trim(LCase(arrParamString(102))), "null") > 0, " is null ", "in(" & Trim(arrParamString(102)) & ")")
            End If
        End If
        '' --------------------------------------------------------------

        '' --- At 3 Level - Nested Query with POHdr ---------------------
        ' Buyer; Department; Vendor Contact
        If Trim(arrParamString(83)) <> "" Then      ' Buyer
            If intAddedJoin < 3 Then
                strWhere &= " And qHdr.pRowID " & _
                    "   in (Select qDtl.QRHdrID From QRPOItemDtl qDtl " & _
                    "       Inner Join POItemDtl on POItemDtl.pRowID = qDtl.POItemDtlRowID " & _
                    "       Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                    "       Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                    "           And POHdr.BuyerID " & IIf(InStr(Trim(LCase(arrParamString(83))), "null") > 0, " is null ", "in(" & Trim(arrParamString(83)) & ")") & _
                    "       Where qDtl.QRHdrID = qHdr.pRowID ) "
            Else
                strWhere &= " And POHdr.BuyerID " & IIf(InStr(Trim(LCase(arrParamString(83))), "null") > 0, " is null ", "in(" & Trim(arrParamString(83)) & ")")
            End If
        End If

        If Trim(arrParamString(84)) <> "" Then      ' Department
            If intAddedJoin < 3 Then
                strWhere &= " And qHdr.pRowID " & _
                    "   in (Select qDtl.QRHdrID From QRPOItemDtl qDtl " & _
                    "       Inner Join POItemDtl on POItemDtl.pRowID = qDtl.POItemDtlRowID " & _
                    "       Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                    "       Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                    "           And POHdr.DeptID " & IIf(InStr(Trim(LCase(arrParamString(84))), "null") > 0, " is null ", "in(" & Trim(arrParamString(84)) & ")") & _
                    "       Where qDtl.QRHdrID = qHdr.pRowID ) "
            Else
                strWhere &= " And POHdr.DeptID " & IIf(InStr(Trim(LCase(arrParamString(84))), "null") > 0, " is null ", "in(" & Trim(arrParamString(84)) & ")")
            End If
        End If

        If Trim(arrParamString(86)) <> "" Then      ' Vendor Contact
            If intAddedJoin < 3 Then
                strWhere &= " And qHdr.pRowID " & _
                    "   in (Select qDtl.QRHdrID From QRPOItemDtl qDtl " & _
                    "       Inner Join POItemDtl on POItemDtl.pRowID = qDtl.POItemDtlRowID " & _
                    "       Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                    "       Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                    "           And POHdr.MerchID " & IIf(InStr(Trim(LCase(arrParamString(86))), "null") > 0, " is null ", "in(" & Trim(arrParamString(86)) & ")") & _
                    "       Where qDtl.QRHdrID = qHdr.pRowID ) "
            Else
                strWhere &= " And POHdr.MerchID " & IIf(InStr(Trim(LCase(arrParamString(86))), "null") > 0, " is null ", "in(" & Trim(arrParamString(86)) & ")")
            End If
        End If

        ' Team; MR; QR; LR; QPA
        If Trim(arrParamString(90)) <> "" Then      ' Team
            If intAddedJoin < 3 Then
                strWhere &= " And qHdr.pRowID " & _
                    "   in (Select qDtl.QRHdrID From QRPOItemDtl qDtl " & _
                    "       Inner Join POItemDtl on POItemDtl.pRowID = qDtl.POItemDtlRowID " & _
                    "       Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                    "       Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                    "           And POHdr.TeamID " & IIf(InStr(Trim(LCase(arrParamString(90))), "null") > 0, " is null ", "in(" & Trim(arrParamString(90)) & ")") & _
                    "       Where qDtl.QRHdrID = qHdr.pRowID ) "
            Else
                strWhere &= " And POHdr.TeamID  " & IIf(InStr(Trim(LCase(arrParamString(90))), "null") > 0, " is null ", "in(" & Trim(arrParamString(90)) & ")")
            End If
        End If

        If Trim(arrParamString(91)) <> "" Then      ' MR
            If intAddedJoin < 3 Then
                strWhere &= " And qHdr.pRowID " & _
                    "   in (Select qDtl.QRHdrID From QRPOItemDtl qDtl " & _
                    "       Inner Join POItemDtl on POItemDtl.pRowID = qDtl.POItemDtlRowID " & _
                    "       Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                    "       Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                    "           And POHdr.MRTeam " & IIf(InStr(Trim(LCase(arrParamString(91))), "null") > 0, " is null ", "in(" & Trim(arrParamString(91)) & ")") & _
                    "       Where qDtl.QRHdrID = qHdr.pRowID ) "
            Else
                strWhere &= " And POHdr.MRTeam  " & IIf(InStr(Trim(LCase(arrParamString(91))), "null") > 0, " is null ", "in(" & Trim(arrParamString(91)) & ")")
            End If
        End If

        If Trim(arrParamString(93)) <> "" Then      ' LR
            If intAddedJoin < 3 Then
                strWhere &= " And qHdr.pRowID " & _
                    "   in (Select qDtl.QRHdrID From QRPOItemDtl qDtl " & _
                    "       Inner Join POItemDtl on POItemDtl.pRowID = qDtl.POItemDtlRowID " & _
                    "       Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                    "       Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                    "           And POHdr.LRID " & IIf(InStr(Trim(LCase(arrParamString(93))), "null") > 0, " is null ", "in(" & Trim(arrParamString(93)) & ")") & _
                    "       Where qDtl.QRHdrID = qHdr.pRowID ) "
            Else
                strWhere &= " And POHdr.LRID  " & IIf(InStr(Trim(LCase(arrParamString(93))), "null") > 0, " is null ", "in(" & Trim(arrParamString(93)) & ")")
            End If
        End If

        If Trim(arrParamString(94)) <> "" Then      ' QPA
            If intAddedJoin < 3 Then
                strWhere &= " And qHdr.pRowID " & _
                    "   in (Select qDtl.QRHdrID From QRPOItemDtl qDtl " & _
                    "       Inner Join POItemDtl on POItemDtl.pRowID = qDtl.POItemDtlRowID " & _
                    "       Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                    "       Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                    "           And POHdr.QPAID " & IIf(InStr(Trim(LCase(arrParamString(94))), "null") > 0, " is null ", "in(" & Trim(arrParamString(94)) & ")") & _
                    "       Where qDtl.QRHdrID = qHdr.pRowID ) "
            Else
                strWhere &= " And POHdr.QPAID  " & IIf(InStr(Trim(LCase(arrParamString(94))), "null") > 0, " is null ", "in(" & Trim(arrParamString(94)) & ")")
            End If
        End If

        ' Season; Currency; Price Term; Payment Term; Shipment Term
        If Trim(arrParamString(95)) <> "" Then      ' Season
            If intAddedJoin < 3 Then
                strWhere &= " And qHdr.pRowID " & _
                    "   in (Select qDtl.QRHdrID From QRPOItemDtl qDtl " & _
                    "       Inner Join POItemDtl on POItemDtl.pRowID = qDtl.POItemDtlRowID " & _
                    "       Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                    "       Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                    "           And POHdr.SeasonID " & IIf(InStr(Trim(LCase(arrParamString(95))), "null") > 0, " is null ", "in(" & Trim(arrParamString(95)) & ")") & _
                    "       Where qDtl.QRHdrID = qHdr.pRowID ) "
            Else
                strWhere &= " And POHdr.SeasonID  " & IIf(InStr(Trim(LCase(arrParamString(95))), "null") > 0, " is null ", "in(" & Trim(arrParamString(95)) & ")")
            End If
        End If

        If Trim(arrParamString(96)) <> "" Then      ' Currency
            If intAddedJoin < 3 Then
                strWhere &= " And qHdr.pRowID " & _
                    "   in (Select qDtl.QRHdrID From QRPOItemDtl qDtl " & _
                    "       Inner Join POItemDtl on POItemDtl.pRowID = qDtl.POItemDtlRowID " & _
                    "       Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                    "       Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                    "           And POHdr.CurrencyID " & IIf(InStr(Trim(LCase(arrParamString(96))), "null") > 0, " is null ", "in(" & Trim(arrParamString(96)) & ")") & _
                    "       Where qDtl.QRHdrID = qHdr.pRowID ) "
            Else
                strWhere &= " And POHdr.CurrencyID " & IIf(InStr(Trim(LCase(arrParamString(96))), "null") > 0, " is null ", "in(" & Trim(arrParamString(96)) & ")")
            End If
        End If

        If Trim(arrParamString(97)) <> "" Then      ' Price Term
            If intAddedJoin < 3 Then
                strWhere &= " And qHdr.pRowID " & _
                    "   in (Select qDtl.QRHdrID From QRPOItemDtl qDtl " & _
                    "       Inner Join POItemDtl on POItemDtl.pRowID = qDtl.POItemDtlRowID " & _
                    "       Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                    "       Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                    "           And POHdr.PriceTermID " & IIf(InStr(Trim(LCase(arrParamString(97))), "null") > 0, " is null ", "in(" & Trim(arrParamString(97)) & ")") & _
                    "       Where qDtl.QRHdrID = qHdr.pRowID ) "
            Else
                strWhere &= " And POHdr.PriceTermID  " & IIf(InStr(Trim(LCase(arrParamString(97))), "null") > 0, " is null ", "in(" & Trim(arrParamString(97)) & ")")
            End If
        End If

        If Trim(arrParamString(98)) <> "" Then      ' Payment Term
            If intAddedJoin < 3 Then
                strWhere &= " And qHdr.pRowID " & _
                    "   in (Select qDtl.QRHdrID From QRPOItemDtl qDtl " & _
                    "       Inner Join POItemDtl on POItemDtl.pRowID = qDtl.POItemDtlRowID " & _
                    "       Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                    "       Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                    "           And POHdr.PaymentID " & IIf(InStr(Trim(LCase(arrParamString(98))), "null") > 0, " is null ", "in(" & Trim(arrParamString(98)) & ")") & _
                    "       Where qDtl.QRHdrID = qHdr.pRowID ) "
            Else
                strWhere &= " And POHdr.PaymentID  " & IIf(InStr(Trim(LCase(arrParamString(98))), "null") > 0, " is null ", "in(" & Trim(arrParamString(98)) & ")")
            End If
        End If

        If Trim(arrParamString(99)) <> "" Then      ' Shipment Term
            If intAddedJoin < 3 Then
                strWhere &= " And qHdr.pRowID " & _
                    "   in (Select qDtl.QRHdrID From QRPOItemDtl qDtl " & _
                    "       Inner Join POItemDtl on POItemDtl.pRowID = qDtl.POItemDtlRowID " & _
                    "       Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                    "       Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                    "           And POHdr.ShipmentTerms " & IIf(InStr(Trim(LCase(arrParamString(99))), "null") > 0, " is null ", "in(" & Trim(arrParamString(99)) & ")") & _
                    "       Where qDtl.QRHdrID = qHdr.pRowID ) "
            Else
                strWhere &= " And POHdr.ShipmentTerms  " & IIf(InStr(Trim(LCase(arrParamString(99))), "null") > 0, " is null ", "in(" & Trim(arrParamString(99)) & ")")
            End If
        End If
        '' --------------------------------------------------------------
        ' ==========================================================================================================

        ' ---- Build Query ----------------------------------------------
        strSQL = " Select " & _
            " " & IIf(Trim(colXValue.Item("XValueID")) = "", "''", Trim(colXValue.Item("XValueID"))) & " As GroupID1, " & _
            " " & IIf(Trim(colXValue.Item("XValueDs")) = "", "''", Trim(colXValue.Item("XValueDs"))) & " As GroupName1, " & _
            " InspTotal = SUM(1), " & _
            " InspAccepted = SUM(Case When qHdr.Status in (40,45,50) Then 1 Else 0 End), " & _
            " InspRejected = SUM(Case When qHdr.Status in (60,62) Then 1 Else 0 End), " & _
            " InspAborted = SUM(Case When qHdr.Status = 20 Then 1 Else 0 End) " & _
            " From QRFeedbackHdr qHdr "
        If intAddedJoin > 0 Then strSQL &= "Inner Join QRPOItemDtl qDtl on qDtl.QRHdrID = qHdr.pRowID " & _
                " Inner Join POItemDtl on POItemDtl.pRowID = qDtl.POItemDtlRowID "
        If intAddedJoin > 1 Then strSQL &= " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID "
        If intAddedJoin > 2 Then strSQL &= " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID "
        strSQL &= " " & Trim(colXValue.Item("JoinON")) & " " & _
            " Where QHdr.Status in (20,40,45,50,60,62) And qHdr.ActivityID = 'SYS0000003' " & _
            "   And QHdr.InspectionDt BETWEEN '" & strCYYearStart & "' And DateAdd(ss, -1, DateAdd(d, 1, '" & strCYMonthEnd & "')) " & _
            "       " & strWhere & " "

        If MISReportFx.ContactType = 1 Then          ' Customer
            strSQL &= " And QHdr.CustomerID = '" & MISReportFx.ContactID & "' "
            '  If Trim(MISReportFx.AssoContactID) <> "" Then strSQL &= " And (POHdr.BuyerID is null Or POHdr.BuyerID = '" & Trim(MISReportFx.AssoContactID) & "') "
        ElseIf MISReportFx.ContactType = 2 Then      ' Vendor
            strSQL &= " And QHdr.VendorID = '" & MISReportFx.ContactID & "' "
            ' If Trim(MISReportFx.AssoContactID) <> "" Then strSQL &= " And (POHdr.MerchID is null Or POHdr.MerchID = '" & Trim(MISReportFx.AssoContactID) & "') "
        ElseIf intAddedJoin > 2 Then
            strSQL &= " AND ISNULL((Select Min(Case UserTeams.UserType When '05' Then '00' Else UserTeams.UserType End) From UserTeams " & _
                "           Where (UserTeams.UserType = '05' " & _
                "               Or UserTeams.UserType+'|'+UserTeams.SubTeamID in ('00|'+POHdr.TeamID, '01|'+POHdr.MRTeam, '03|'+ISNULL(POHdr.QRID, ''), '04|'+ISNULL(POHdr.QPAID,''), '02|'+ISNULL(POHdr.LRID, '')) ) " & _
                "           And UserTeams.UserID = '" & MISReportFx.UserID & "'),'-1') >= 0 "
        End If
        ' ---------------------------------------------------------------

        ' -- Group by ---------------------------------------------------
        strValue = ""
        If Trim(colXValue.Item("XValueID")) <> "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & Trim(colXValue.Item("XValueID"))
        If Trim(colXValue.Item("XValueDs")) <> "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & Trim(colXValue.Item("XValueDs"))
        If Trim(strValue) <> "" Then strSQL &= " Group by " & strValue & " "
        ' -- End - Group by ---------------------------------------------

        strSQL &= " Order by GroupName1 "
        ' ---------------------------------------------------------------
        Return strSQL
    End Function
#End Region

#Region " Compliance Status "
    Private Sub ComplianceStatus()
        ' ---- Load Customer(s) & Vendor(s) -----------------------------
        strQry = " Select POHdr.CustomerID, POHdr.VendorID, "
        Select Case Val(strXValueIdx(2))
            Case 1              ' Customer
                If Trim(arrParamString(82)) = "" Then Exit Sub ' Vendor Not Defined
                strQry &= " POHdr.CustomerID As DetailID, ISNULL(fk10.DisplayName,'') As DetailName, " & _
                    " POHdr.VendorID As GroupID, ISNULL(fk20.DisplayName, '') As GroupName "
            Case 11             ' Vendor
                If Trim(arrParamString(81)) = "" Then Exit Sub ' Customer Not Defined
                strQry &= " POHdr.CustomerID As GroupID, ISNULL(fk10.DisplayName,'') As GroupName, " & _
                    " POHdr.VendorID As DetailID, ISNULL(fk20.DisplayName, '') As DetailName "
            Case Else
                Exit Sub
        End Select
        strQry &= " From POMISSummary POMIS " & _
            " Inner Join POHdr on POHdr.pRowID = POMIS.POID " & _
            " Inner Join POItemHdr on POItemHdr.pRowID = POMIS.POItemHdrID " & _
            " Inner Join AssoHeader fk10 On fk10.pRowID = POHdr.CustomerID  " & _
            " Inner Join AssoHeader fk20 On fk20.pRowID = POHdr.VendorID " & _
            " Inner Join AssoHeader fk30 On fk30.pRowID = POHdr.Companyid " & _
            " Where POMIS.Status in (0,20,65) " & _
            "       And dbo.CDateInt(" & strDateField & ",6) BETWEEN dbo.CDateInt('" & dtLYStart.ToString("dd-MMM-yyyy") & "',6) " & _
            "               And dbo.CDateInt('" & dtCYMonth.ToString("dd-MMM-yyyy") & "',6) "

        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CustomerID", arrParamString(81))
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.VendorID", arrParamString(82))
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.Companyid", arrParamString(111))

        strQry &= " Group by POHdr.CustomerID, POHdr.VendorID, POHdr.Companyid, ISNULL(fk10.DisplayName,''), ISNULL(fk20.DisplayName,''), ISNULL(fk30.DisplayName,'') " & _
            " Order by GroupName, DetailName "
        ' ---------------------------------------------------------------

        ' -- Execute Query ----------------------------------------------
        Dim dtTemp As DataTable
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

        ' -- Format Report ----------------------------------------------

        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td colspan='2' align='center' valign='top'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
        If MISReportFx.RepID = "MIS084" Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='GroupHead'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='6' align=left valign=middle class=''>Compliance Status</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        End If

        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='30%' align=center valign=middle class='silver GroupBorderLeft GroupBorderTop BorderRightWhite questions Bold'>" & IIf(Val(strXValueIdx(2)) = "1", "Customer", "Vendor") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='20%' align=center valign=middle class='silver GroupBorderTop BorderRightWhite questions Bold'>Compliance</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver GroupBorderTop BorderRightWhite questions Bold'>Requirement</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver GroupBorderTop BorderRightWhite questions Bold'>Grade</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver GroupBorderTop BorderRightWhite questions Bold'>Result</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='20%' align=center valign=middle class='silver GroupBorderTop GroupBorderRight questions Bold'>Re-Audit</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        ' ---------------------------------------------------------------

        ' -- Print Group ------------------------------------------------
        strValue = "Compliance " & IIf(Val(strXValueIdx(2)) = 1, "Status of", "Requirements for") & " " & dtTemp.Rows(0).Item("GroupName")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='50%' colspan='2' align='left' valign='top' class='GroupBorderLeft BorderBottom BorderRight questions Bold'>" & Trim(strValue) & "&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderBottom BorderRight questions Bold'>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderBottom BorderRight questions Bold'>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderBottom BorderRight questions Bold'>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='20%' nowrap align=right valign='top' class='BorderBottom GroupBorderRight questions Bold'>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        ' ---------------------------------------------------------------


        Dim i, intLoop As Integer
        Dim strView, strAuditValue, strAnchorString As String
        Dim dtDtl As DataTable

        ' ============== Print Report ====================================================================
        For i = 0 To dtTemp.Rows.Count - 1

            ' -- Load Vendor's Compliance Status as per Customer's Requirements ---------
            strQry = " Select tbl.ComplianceDescr, Grade = ISNULL(tbl.GradeDescr,'') +' ('+ ISNULL(tbl.SignDescr,'') + lTrim(rTrim(ISNULL(tbl.MarksRequired,0))) +')', " & _
                " ISNULL(tbl.VendorComplianceRowID,'') As VendorComplianceRowID, tbl.MarksObtained, tbl.ReauditDate, " & _
                " Pass = (CASE WHEN tbl.Pass > 0 THEN 'P' ELSE 'F' END), " & _
                " GradeObtained = (Case tbl.VendorGradeID  When '' Then '' Else ISNULL(vGrade.CriteriaDescr,'') +' ('+ ISNULL(vGrade.SignDescr,'') + lTrim(rTrim(ISNULL(vGrade.Marks,0))) +')' End) " & _
                " FROM dbo.GetComplianceView ('" & dtTemp.Rows(i).Item("CustomerID") & "','" & dtTemp.Rows(i).Item("VendorID") & "') AS tbl " & _
                " Left Join ComplianceCriteria vGrade on vGrade.pRowID = tbl.VendorGradeID " & _
                " Order by tbl.CustomerComplianceRowID "
            ds = MISReportFx.CommonFxn.GetData(strQry)
            dtDtl = ds.Tables(0)
            ' ---------------------------------------------------------------------------
            '' -- Load Vendor's Compliance Status as per Customer's Requirements ---------
            'strView = MISReportFx.POFxn.GetComplianceView(dtTemp.Rows(i).Item("VendorID"))
            'strQry = " Select tbl.ComplianceDescr, Grade = ISNULL(tbl.GradeDescr,'') +' ('+ ISNULL(tbl.SignDescr,'') + lTrim(rTrim(ISNULL(tbl.MarksRequired,0))) +')', " & _
            '    " ISNULL(tbl.VendorComplianceRowID,'') As VendorComplianceRowID, tbl.MarksObtained, tbl.Pass, tbl.ReauditDate, " & _
            '    " GradeObtained = (Case tbl.VendorGradeID  When '' Then '' Else ISNULL(vGrade.CriteriaDescr,'') +' ('+ ISNULL(vGrade.SignDescr,'') + lTrim(rTrim(ISNULL(vGrade.Marks,0))) +')' End) " & _
            '    " From (" & strView & ") tbl " & _
            '    " Left Join ComplianceCriteria vGrade on vGrade.pRowID = tbl.VendorGradeID " & _
            '    " Where tbl.CustomerID = '" & dtTemp.Rows(i).Item("CustomerID") & "' " & _
            '    " Order by tbl.CustomerComplianceRowID "
            'ds = MISReportFx.CommonFxn.GetData(strQry)
            'dtDtl = ds.Tables(0)
            '' ---------------------------------------------------------------------------

            ' -- Print Detail -----------------------------------------------------------
            For intLoop = 0 To dtDtl.Rows.Count - 1
                strAnchorString = "javascript:CallForm(" & Chr(34) & "VAW" & Chr(34) & ", " & Chr(34) & Trim(dtDtl.Rows(intLoop).Item("VendorComplianceRowID")) & Chr(34) & ", " & Chr(34) & Trim(dtTemp.Rows(i).Item("CustomerID")) & Chr(34) & ", " & Chr(34) & Trim(dtTemp.Rows(i).Item("VendorID")) & Chr(34) & ")'"

                strAuditValue = "Audit Pending"
                If Trim(dtDtl.Rows(intLoop).Item("VendorComplianceRowID")) <> "" Then
                    strAuditValue = "" & Format(dtDtl.Rows(intLoop).Item("MarksObtained"), "##0") & "%&nbsp;" & Trim(dtDtl.Rows(intLoop).Item("GradeObtained")) & ""
                End If

                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='GroupBorderLeft BorderRight BorderBottom questions'>" & Trim(dtTemp.Rows(i).Item("DetailName")) & "&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight BorderBottom questions'>" & Trim(dtDtl.Rows(intLoop).Item("ComplianceDescr")) & "&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='top' class='BorderRight BorderBottom questions'>" & Trim(dtDtl.Rows(intLoop).Item("Grade")) & "&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='top' class='BorderRight BorderBottom questions'><a class='questions' href='" & strAnchorString & "'>" & strAuditValue & "</a>&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='top' class='BorderRight BorderBottom questions'><a class='" & IIf(dtDtl.Rows(intLoop).Item("Pass") = "P", "questions", "ErrorMessage") & "' href='" & strAnchorString & "'>" & IIf(dtDtl.Rows(intLoop).Item("Pass") = "P", "Pass", "Fail") & "</a>&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='top' class='GroupBorderRight BorderBottom questions'>" & MISReportFx.CommonFxn.DateCheck.DateToString(dtDtl.Rows(intLoop).Item("ReauditDate"), MISReportFx.DateFormat, True) & "&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            Next
            ' ---------------------------------------------------------------------------

        Next
        ' ================================================================================================

        ' ---- Print Summary ------------------------------------------------------
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td colspan='6' class='GroupBorderTop FourPX'>&nbsp;</td></tr>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</td></tr>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td colspan='2' class='FourPX'>&nbsp;</td></tr>")
        ' -------------------------------------------------------------------------
    End Sub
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
        ' ------------------------------------------------------------------

        ' -- Work on XValue 2 ----------------------------------------------
        colXValue = MISReportFx.GetXValue(Val(strXValueIdx(1)), Val(strXValueIdx(0)), Val(strXValueIdx(2)), 1)
        strXCaption(1) = Trim(colXValue.Item("XValueCaption"))
        strXValue(1) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(1) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(0) = MISReportFx.GetXValueMapping(Val(strXValueIdx(0)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 3 ----------------------------------------------
        colXValue = MISReportFx.GetXValue(Val(strXValueIdx(2)), Val(strXValueIdx(0)), Val(strXValueIdx(1)), 2)
        strXCaption(2) = Trim(colXValue.Item("XValueCaption"))
        strXValue(2) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(2) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(1) = MISReportFx.GetXValueMapping(Val(strXValueIdx(1)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 1 ----------------------------------------------
        strReportCaption = ""
        If Trim(strXCaption(0)) <> "" Then strReportCaption &= IIf(Trim(strReportCaption) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strReportCaption &= IIf(Trim(strReportCaption) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strReportCaption &= IIf(Trim(strReportCaption) = "", "", ", ") & Trim(strXCaption(2))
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

        End If
        ' --------------------------------------------------------------
        If InStr("--6--8--10--", "-" & Format(Val(MISReportFx.OpenMode), "0") & "-") < 1 Then
            strSelCriteria = "<p class='question'>" & strSelCriteria & "</p>"
        End If

        Return strSelCriteria
    End Function
    Private Function GetAnchorStringMIS084(ByVal ReplaceStringValue As String)
        Dim strAnchorString, strDrillParamInfo, strDrillParamText, strDrillFullText As String

        If MISReportFx.OpenMode > 5 Then Return ""

        ' ---- Initialize Values for Drill ----------------------------------------
        strDrillParamInfo = "" : strDrillParamText = "" : strDrillFullText = ""
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        If Val(strXValueIdx(0)) < 1 And Val(strXValueIdx(1)) < 1 Then
            ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") _
                & "33~" & strXValueIdx(2) & "|34~$$NEXTLEVEL$$"
        ElseIf Val(strXValueIdx(0)) < 1 Then
            ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") _
                & "33~" & strXValueIdx(1) & "|34~" & strXValueIdx(2) & "|35~$$NEXTLEVEL$$"
        Else
            Return ""
        End If
        ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") & "0~" & MISReportFx.RepID
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & "0" & Chr(34) & ", " _
             & Chr(34) & MISReportFx.RepID & Chr(34) & ", " _
             & Chr(34) & MISReportFx.OptionID & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamInfo, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillFullText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strRowDataString, "#", "%23"), "&", "%26") & Chr(34) & ")'>"
        ' -------------------------------------------------------------------------

        Return strAnchorString
    End Function
#End Region

End Class
