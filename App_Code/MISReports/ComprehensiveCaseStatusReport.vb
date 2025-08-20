Imports Microsoft.VisualBasic
Imports System.DataType
Imports System.Web.Mail
Imports System.Web
Imports System.Web.Configuration

Public Class ComprehensiveCaseStatusReport
    Private MISReportFx As MISReports
    Private ds As DataSet
    Private dtTemp As DataTable
    Private isPeriod As Boolean
    Private isOnlyPeriod As Boolean = True
    Private strJoinON, strValueFormat, strDateFormat, strAddOnWhere, arrParamString(), arrMoreParamInfo(), strXCaption(2), strXValue(2), strXValueIDs(2), strXValueIdx(2), strXValueSelIdx(2), strRowDataString, strColumnCaptionForValue, strYValueDivisor, startDate, endDate As String
    Private intReportLevel, intSelectedReportLevel As Int16

    Public Sub New(ByVal objMISRep As MISReports)
        MISReportFx = objMISRep
        intReportLevel = MISReportFx.ReportLevel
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

        MISReportFx.blnForceTitleChange = True
        MISReportFx.ReportName = " for the period " & startDate & " to " & endDate & " (" & "Value in " & MISReportFx.CommonFxn.GetDefaultCurrency(IIf(Val(arrParamString(26)) = 2, CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.CurrencyType.Forex), CommonLayer.Common.ValueType.Name) & ") "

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

        ' -- Generate Report --------------------------------------------
        ReportGenerateBussinessSummary(MISReportFx.OpenMode)
        ' ---------------------------------------------------------------

        ' -- Build Selection Criteria String -------------------------------
        strQry = "" 'BuildSelectionCriteriaMIS()
        MISReportFx.PutValue(MISReportFx.OpenMode, strQry)
        ' ------------------------------------------------------------------
    End Sub
    Private Sub ReportGenerateBussinessSummary(ByVal intMode As Integer)
        Dim k, m, n, intT1Count, intT2Count, intGroup3Count As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strValue, strDrillAnchor, strAnchor, strGroupString As String
        Dim dblShipOrder, dblOpenOrder, dblCancelledOrder, dblHoldOrder, dblTotalBussiness, dblEarlierOrder, dblEndOrder, dblEarlierHoldOrder As Double
        Dim dblShipOrderC, dblOpenOrderC, dblCancelledOrderC, dblHoldOrderC, dblTotalBussinessC, dblEarlierOrderC, dblEndOrderC, dblEarlierHoldOrderC As Double
        Dim dblT2ShipOrder, dblT2OpenOrder, dblT2CancelledOrder, dblT2TotalBussiness, dblT2EarlierOrder, dblT2EndOrder, dblT2EarlierHoldOrder, dblT2HoldOrder As Double
        Dim dblT2ShipOrderC, dblT2OpenOrderC, dblT2CancelledOrderC, dblT2TotalBussinessC, dblT2EarlierOrderC, dblT2EndOrderC, dblT2EarlierHoldOrderC, dblT2HoldOrderC As Double
        Dim dblT1ShipOrder, dblT1OpenOrder, dblT1CancelledOrder, dblT1TotalBussiness, dblT1EarlierOrder, dblT1EndOrder, dblT1EarlierHoldOrder, dblT1HoldOrder As Double
        Dim dblT1ShipOrderC, dblT1OpenOrderC, dblT1CancelledOrderC, dblT1TotalBussinessC, dblT1EarlierOrderC, dblT1EndOrderC, dblT1EarlierHoldOrderC, dblT1HoldOrderC As Double
        Dim dblGShipOrder, dblGOpenOrder, dblGCancelledOrder, dblGHoldOrder, dblGTotalBussiness, dblGEndOrder As Double
        Dim dblGShipOrderC, dblGOpenOrderC, dblGCancelledOrderC, dblGHoldOrderC, dblGTotalBussinessC, dblGEndOrderC, dblGEHoldOrderC, dblGEHoldOrder As Double
        Dim blnGroup1Printed, blnGroup2Printed As Boolean
        Dim DateVal, EndDate As DateTime
        'Dim dtGroup1, dtGroup2, dtGroup3 As DataTable
        '----------------------------------------------------------

        FormatReportColumn(intMode)

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='7' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------
        ' -- Earlier Period Data --------------------------------------------------
        dblEarlierOrder = 0 : dblEarlierOrderC = 0 : dblEarlierHoldOrder = 0 : dblEarlierHoldOrderC = 0
        'If ds.Tables(1).Rows.Count > 0 Then
        '    dblEarlierOrder = ds.Tables(1).Compute("Sum(POValue)", "Status = 0")
        '    dblEarlierOrderC = ds.Tables(1).Compute("Sum(POCount)", "Status = 0")
        '    If ds.Tables(1).Rows.Count > 1 Then
        '        dblEarlierHoldOrder = ds.Tables(1).Compute("Sum(POValue)", "Status = 20")
        '        dblEarlierHoldOrderC = ds.Tables(1).Compute("Sum(POCount)", "Status = 20")
        '    End If
        'End If
        ' -------------------------------------------------------------------------

        'dtGroup1 = dtTemp.DefaultView.ToTable(True, "GroupID1", "GroupName1")
        'dtGroup2 = dtTemp.DefaultView.ToTable(True, "GroupID2", "GroupName2")
        'dtGroup3 = dtTemp.DefaultView.ToTable(True, "GroupID3", "GroupName3")

        k = 0 : m = 0 : n = 0
        dblGShipOrder = 0 : dblGOpenOrder = 0 : dblGCancelledOrder = 0 : dblGTotalBussiness = 0 : dblGHoldOrder = 0
        dblGShipOrderC = 0 : dblGOpenOrderC = 0 : dblGCancelledOrderC = 0 : dblGTotalBussinessC = 0 : dblGHoldOrderC = 0
        While k < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(k).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(k).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : blnGroup1Printed = False
            intT1Count = 0 : dblT1ShipOrder = 0 : dblT1OpenOrder = 0 : dblT1CancelledOrder = 0 : dblT1TotalBussiness = 0 : dblT1HoldOrder = 0
            dblT1ShipOrderC = 0 : dblT1OpenOrderC = 0 : dblT1CancelledOrderC = 0 : dblT1TotalBussinessC = 0 : dblT1EarlierHoldOrder = 0 : dblT1EarlierHoldOrderC = 0
            dblT1EarlierOrder = 0 : dblT1EarlierOrderC = 0 : dblT1HoldOrderC = 0 : dblT1EndOrder = 0 : dblT1EndOrderC = 0

            Do While k < dtTemp.Rows.Count             ' Group 2 Loop
                If strGroupID1 <> dtTemp.Rows(k).Item("GroupID1") Then Exit Do
                strGroupID2 = dtTemp.Rows(k).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(k).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : blnGroup2Printed = False
                intT2Count = 0 : dblT2ShipOrder = 0 : dblT2OpenOrder = 0 : dblT2CancelledOrder = 0 : dblT2TotalBussiness = 0 : dblT2HoldOrder = 0
                dblT2ShipOrderC = 0 : dblT2OpenOrderC = 0 : dblT2CancelledOrderC = 0 : dblT2TotalBussinessC = 0 : dblT2EarlierHoldOrder = 0 : dblT2EarlierHoldOrderC = 0
                dblT2EarlierOrder = 0 : dblT2EarlierOrderC = 0 : dblT2HoldOrderC = 0
                ' dblT2EndOrderC = 0 : dblT2EndOrder = 0
                'intGroup3Count = dtTemp.Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ").Length
                intGroup3Count = 2
                'k = 0
                While k < dtTemp.Rows.Count     ' Detail Loop
                    If strGroupID1 <> dtTemp.Rows(k).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(k).Item("GroupID2") Then Exit While
                    strGroupID3 = dtTemp.Rows(k).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(k).Item("GroupName3"))

                    If intReportLevel > 1 Then
                        n = dtTemp.Select("GroupID3 = '" & Trim(strGroupID3) & "' And " & IIf(intReportLevel = 3, "GroupID1 <= '" & Trim(strGroupID1) & "' And GroupID2 = '" & Trim(strGroupID2) & "'", "GroupID2 <= '" & Trim(strGroupID2) & "'")).Length
                    Else : n = 1
                    End If

                    ' do not print row if no record before or on the selected period
                    If n < 1 Then
                        k += 1
                        Continue While
                    End If

                    ' ---- Get Values into Variables ------------------------------------------
                    ' Earlier Order Values
                    If isPeriod AndAlso ((isOnlyPeriod And k > 0) OrElse intT2Count > 0) Then
                        dblEarlierOrder = dblEndOrder
                        dblEarlierOrderC = dblEndOrderC
                    Else
                        dblEarlierOrder = Converts.ToDouble(dtTemp.Rows(k)("EarlierOpenValue"))
                        dblEarlierOrderC = Converts.ToDouble(dtTemp.Rows(k)("EarlierOpenCount"))
                    End If

                    ' Hold Orders
                    dblEarlierHoldOrderC = Converts.ToDouble(dtTemp.Rows(k)("EarlierHoldCount"))
                    dblEarlierHoldOrder = Converts.ToDouble(dtTemp.Rows(k)("EarlierHoldValue"))
                    ' -------------------------------------------------------------------------

                    dblShipOrderC = Converts.ToDouble(dtTemp.Rows(k)("ShippedCount"))
                    dblShipOrder = Converts.ToDouble(dtTemp.Rows(k)("ShippedValue"))
                    dblOpenOrderC = Converts.ToDouble(dtTemp.Rows(k)("ReceivedOrderCount"))
                    dblOpenOrder = Converts.ToDouble(dtTemp.Rows(k)("ReceivedOrderValue"))
                    dblCancelledOrderC = Converts.ToDouble(dtTemp.Rows(k)("CancelledCount"))
                    dblCancelledOrder = Converts.ToDouble(dtTemp.Rows(k)("CancelledValue"))
                    dblHoldOrderC = Converts.ToDouble(dtTemp.Rows(k)("HoldCount"))
                    dblHoldOrder = Converts.ToDouble(dtTemp.Rows(k)("HoldValue"))

                    dblTotalBussiness = dblEarlierOrder + dblOpenOrder
                    dblTotalBussinessC = dblEarlierOrderC + dblOpenOrderC

                    dblEndOrderC = dblTotalBussinessC - dblShipOrderC - dblCancelledOrderC - dblHoldOrderC
                    dblEndOrder = dblTotalBussiness - dblShipOrder - dblCancelledOrder - dblHoldOrder

                    ' ----- Compute Totals ----------------------------------------------------
                    dblT1EarlierHoldOrder += dblEarlierHoldOrder : dblT2EarlierHoldOrder += dblEarlierHoldOrder
                    dblT1EarlierHoldOrderC += dblEarlierHoldOrderC : dblT2EarlierHoldOrderC += dblEarlierHoldOrderC

                    dblT1EarlierOrder += dblEarlierOrder : dblT2EarlierOrder += dblEarlierOrder
                    dblT1EarlierOrderC += dblEarlierOrderC : dblT2EarlierOrderC += dblEarlierOrderC

                    dblT2HoldOrder += dblHoldOrder : dblT2HoldOrderC += dblHoldOrderC
                    dblT1HoldOrder += dblHoldOrder : dblT1HoldOrderC += dblHoldOrderC

                    dblT2ShipOrder += dblShipOrder : dblT2OpenOrder += dblOpenOrder
                    dblT2CancelledOrder += dblCancelledOrder : dblT2TotalBussiness += dblTotalBussiness

                    dblT2ShipOrderC += dblShipOrderC : dblT2OpenOrderC += dblOpenOrderC
                    dblT2CancelledOrderC += dblCancelledOrderC : dblT2TotalBussinessC += dblTotalBussinessC

                    dblT1ShipOrder += dblShipOrder : dblT1OpenOrder += dblOpenOrder
                    dblT1CancelledOrder += dblCancelledOrder : dblT1TotalBussiness += dblTotalBussiness

                    dblT1ShipOrderC += dblShipOrderC : dblT1OpenOrderC += dblOpenOrderC
                    dblT1CancelledOrderC += dblCancelledOrderC : dblT1TotalBussinessC += dblTotalBussinessC

                    dblGShipOrder += dblShipOrder : dblGOpenOrder += dblOpenOrder : dblGHoldOrder += dblHoldOrder
                    dblGCancelledOrder += dblCancelledOrder : dblGTotalBussiness += dblTotalBussiness

                    dblGShipOrderC += dblShipOrderC : dblGOpenOrderC += dblOpenOrderC : dblGHoldOrderC += dblHoldOrderC
                    dblGCancelledOrderC += dblCancelledOrderC : dblGTotalBussinessC += dblTotalBussinessC
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 1 -----------------------------------------------
                    If Trim(strGroupName1) <> "" And Not blnGroup1Printed Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver questions Bold'>" & Trim(dtTemp.Rows(k).Item("GroupName1")) & "</td>")
                        For m = 0 To 15
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(m = 15, "BorderRightSilver", "BorderRight") & " BorderTopSilver questions Bold'>&nbsp;</td>")
                        Next
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        blnGroup1Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 2 -----------------------------------------------
                    If Trim(strGroupName2) <> "" And Not blnGroup2Printed Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' align='left' valign='top' class='BorderRight " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>" & Trim(dtTemp.Rows(k).Item("GroupName2")) & "</td>")
                        For m = 0 To 15
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(m = 15, "BorderRightSilver", "BorderRight") & " BorderTopSilver BorderTop questions Bold'>&nbsp;</td>")
                        Next
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        blnGroup2Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Details ------------------------------------------------------
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3)
                    strDrillAnchor = GetAnchorString(strGroupString, False)

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    If intGroup3Count > 1 And False Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                        If intReportLevel = 3 Then
                            DateVal = dtTemp.Rows(k)("GroupName1")
                        ElseIf intReportLevel = 2 Then
                            DateVal = dtTemp.Rows(k)("GroupName2")
                        Else
                            DateVal = dtTemp.Rows(k)("GroupName3")
                        End If
                        'DateVal = Convert.ToDateTime(Trim(dtTemp.Rows(i).Item(IIf(intReportLevel = 3, "GroupName1", IIf(intReportLevel = 2, "GroupName2", "GroupName3")))))
                        strValue = IIf(Val(arrParamString(25)) = 2, DateVal.AddMonths(3).ToString(strDateFormat), IIf(Val(arrParamString(25)) = 3, DateVal.AddDays(6).ToString(strDateFormat), ""))
                        strValue = DateVal.ToString(strDateFormat) & IIf(String.IsNullOrEmpty(strValue), "", " - " & strValue)
                        EndDate = IIf(Val(arrParamString(25)) = 2, DateVal.AddMonths(3), IIf(Val(arrParamString(25)) = 3, DateVal.AddDays(6), IIf(Val(arrParamString(25)) = 11, DateVal.AddYears(1), DateVal.AddMonths(1))))
                        strDrillAnchor = GetAnchorString("21~0|" & strGroupString, False, DateVal, EndDate)
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='16%' align='left' valign='top' class='BorderTop BorderRight questions'>" & strDrillAnchor & Trim(Format(dtTemp.Rows(k).Item("GroupName3"), IIf(intReportLevel = 1, strDateFormat, ""))) & "</a>&nbsp;</td>")
                    Else
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='38%' align='left' valign='top' class='BorderTop BorderRight questions'>" & strDrillAnchor _
                            & Trim(dtTemp.Rows(k).Item("GroupName3")) _
                            & "</a>&nbsp;</td>")
                    End If
                    strAnchor = ""

                    strAnchor = GetAnchorStringForAgeingReport("21~0|24~1|25~0|" & strGroupString, True, DateVal, EndDate)

                    dblT1EndOrder += dblEndOrder : dblT2EndOrder += dblEndOrder
                    dblT1EndOrderC += dblEndOrderC
                    dblGEndOrder += dblEndOrder : dblGEndOrderC += dblEndOrderC

                    ' Orders of earlier period

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & Format(dblEarlierOrderC, "0;(0)") & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & IIf(dblEarlierOrder > 0, Format(dblEarlierOrder, strValueFormat), "") & "</a></td>")

                    ' Received Orders
                    strAnchor = GetAnchorString("21~0|24~1|" & strGroupString, True, DateVal, EndDate)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & Format(dblOpenOrderC, "0;(0)") & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & IIf(dblOpenOrder > 0, Format(dblOpenOrder, strValueFormat), "") & "</a></td>")

                    'dblEarlierOrder += (dblOpenOrder + dblHoldOrder)
                    'dblEarlierOrderC += (dblOpenOrderC + dblHoldOrderC)

                    ' Total Orders
                    strAnchor = GetAnchorString("21~11|24~1|" & strGroupString, True, DateVal, EndDate)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & Format(dblTotalBussinessC, "0;(0)") & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & IIf(dblTotalBussiness > 0, Format(dblTotalBussiness, strValueFormat), "") & "</a></td>")

                    ' Shipped Orders
                    strAnchor = GetAnchorString("21~65|24~0|" & strGroupString, True, DateVal, EndDate)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & Format(dblShipOrderC, "0;(0)") & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & IIf(dblShipOrder > 0, Format(dblShipOrder, "0"), "") & "</a></td>")

                    ' Hold Orders Earlier Period
                    strAnchor = GetAnchorStringForAgeingReport("21~11|24~1|25~20|" & strGroupString, True, DateVal, EndDate)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & Format(dblEarlierHoldOrderC, "0;(0)") & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & IIf(dblEarlierHoldOrder > 0, Format(dblEarlierHoldOrder, "0"), "") & "</a></td>")

                    dblEarlierHoldOrder += dblHoldOrder
                    dblEarlierHoldOrderC += dblHoldOrderC

                    ' Hold Orders During the Period
                    strAnchor = GetAnchorString("21~11|24~1|" & strGroupString, True, DateVal, EndDate)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & Format(dblHoldOrderC, "0;(0)") & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & IIf(dblHoldOrder > 0, Format(dblHoldOrder, "0"), "") & "</a></td>")

                    ' Cancelled Orders
                    strAnchor = GetAnchorString("21~50|24~1|" & strGroupString, True, DateVal, EndDate)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & Format(dblCancelledOrderC, "0;(0)") & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & IIf(dblCancelledOrder > 0, Format(dblCancelledOrder, "0"), "") & "</a></td>")

                    ' Orders at the end of the period
                    strAnchor = GetAnchorString("21~11|24~1|" & strGroupString, True, Nothing, EndDate)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & Format(dblEndOrderC, "0;(0)") & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRightSilver questions'>" & strAnchor & IIf(dblEndOrder > 0, Format(dblEndOrder, "0"), "") & "</a></td>")

                    'dblEarlierOrder = dblEndOrder
                    'dblEarlierOrderC = dblEndOrderC

                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                    ' -------------------------------------------------------------------------

                    k += 1 : intT2Count += 1
                End While       ' Detail Loop
                ' ---- Print Group 2 Footer - Totals --------------------------------------
                If Trim(strGroupName2) <> "" And intT2Count > 1 Then
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2)
                    strDrillAnchor = GetAnchorString(strGroupString, False)

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strDrillAnchor & "Sub Total</a>&nbsp;</td>")

                    ' Earlier Period
                    strAnchor = GetAnchorString("21~65|" & strGroupString, True)
                    If isOnlyPeriod AndAlso dblT2EndOrderC > 0 AndAlso dblT2EndOrder > 0 Then
                        dblT2EarlierOrderC = dblT2EndOrderC
                        dblT2EarlierOrder = dblT2EndOrder
                    Else
                        dblT2EarlierOrderC = Converts.ToDouble(dtTemp.Compute("Sum(EarlierOpenCount)", "GroupID2 = '" & strGroupID2 & "' And GroupID1 = '" & strGroupID1 & "'"))
                        dblT2EarlierOrder = Converts.ToDouble(dtTemp.Compute("Sum(EarlierOpenValue)", "GroupID2 = '" & strGroupID2 & "' And GroupID1 = '" & strGroupID1 & "'"))
                    End If
                    
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT2EarlierOrderC > 0, dblT2EarlierOrderC, "") & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT2EarlierOrder > 0, Format(dblT2EarlierOrder, "0"), "") & "</a></td>")

                    ' Received Orders
                    strAnchor = GetAnchorString("21~65|" & strGroupString, True)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT2OpenOrderC > 0, dblT2OpenOrderC, "") & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT2OpenOrder > 0, Format(dblT2OpenOrder, "0"), "") & "</a></td>")

                    ' Total Orders
                    strAnchor = GetAnchorString("21~11|" & strGroupString, True)
                    dblT2TotalBussinessC = dblT2EarlierOrderC + dblT2OpenOrderC
                    dblT2TotalBussiness = dblT2EarlierOrder + dblT2OpenOrder
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT2TotalBussinessC > 0, dblT2TotalBussinessC, "") & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT2TotalBussiness > 0, Format(dblT2TotalBussiness, "0"), "") & "</a></td>")

                    ' Shipped Orders
                    strAnchor = GetAnchorString("21~0|" & strGroupString, True)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT2ShipOrderC > 0, dblT2ShipOrderC, "") & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT2ShipOrder > 0, Format(dblT2ShipOrder, "0"), "") & "</a></td>")

                    ' Hold Orders Earlier Period
                    strAnchor = GetAnchorString("21~50|" & strGroupString, True)
                    dblT2EarlierHoldOrderC = Converts.ToDouble(dtTemp.Compute("Sum(EarlierHoldCount)", "GroupID2 = '" & strGroupID2 & "' And GroupID1 = '" & strGroupID1 & "'"))
                    dblT2EarlierHoldOrder = Converts.ToDouble(dtTemp.Compute("Sum(EarlierHoldValue)", "GroupID2 = '" & strGroupID2 & "' And GroupID1 = '" & strGroupID1 & "'"))
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT2EarlierHoldOrderC > 0, dblT2EarlierHoldOrderC, "") & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT2EarlierHoldOrder > 0, Format(dblT2EarlierHoldOrder, "0"), "") & "</a></td>")

                    ' Hold Orders During the Period
                    strAnchor = GetAnchorString("21~50|" & strGroupString, True)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT2HoldOrderC > 0, dblT2HoldOrderC, "") & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT2HoldOrder > 0, Format(dblT2HoldOrder, "0"), "") & "</a></td>")

                    ' Cancelled Orders
                    strAnchor = GetAnchorString("21~50|24~1|" & strGroupString, True, DateVal, EndDate)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT2CancelledOrderC > 0, dblT2CancelledOrderC, "") & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT2CancelledOrder > 0, Format(dblT2CancelledOrder, "0"), "") & "</a></td>")

                    ' Orders at the end of the period
                    strAnchor = GetAnchorString("21~11|24~1|" & strGroupString, True, Nothing, EndDate)
                    dblT2EndOrderC = dblT2TotalBussinessC - dblT2ShipOrderC - dblT2HoldOrderC - dblT2CancelledOrderC
                    dblT2EndOrder = dblT2TotalBussiness - dblT2ShipOrder - dblT2HoldOrder - dblT2CancelledOrder
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT2EndOrderC > 0, dblT2EndOrderC, "") & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRightSilver questions Bold'>" & strAnchor & IIf(dblT2EndOrder > 0, Format(dblT2EndOrder, "0"), "") & "</a></td>")


                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                End If
                intT1Count += 1
                'k += 1
                ' -------------------------------------------------------------------------
            Loop       ' Group Loop
            ' ---- Print Group 1 Footer - Totals --------------------------------------
            If Trim(strGroupName1) <> "" And intT1Count > 1 Then
                strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1))
                strDrillAnchor = GetAnchorString(strGroupString, False)

                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='38%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strDrillAnchor & "Total</a>&nbsp;</td>")

                ' Earlier Period
                strAnchor = GetAnchorString("21~65|" & strGroupString, True)
                dblT1EarlierOrderC = Converts.ToDouble(dtTemp.Compute("Sum(EarlierOpenCount)", "GroupID1 = '" & strGroupID1 & "'"))
                dblT1EarlierOrder = Converts.ToDouble(dtTemp.Compute("Sum(EarlierOpenValue)", "GroupID1 = '" & strGroupID1 & "'"))
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT1EarlierOrderC > 0, dblT1EarlierOrderC, "") & "</a></td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT1EarlierOrder > 0, Format(dblT1EarlierOrder, "0"), "") & "</a></td>")

                ' Received Orders
                strAnchor = GetAnchorString("21~65|" & strGroupString, True)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT1OpenOrderC > 0, dblT1OpenOrderC, "") & "</a></td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT1OpenOrder > 0, Format(dblT1OpenOrder, "0"), "") & "</a></td>")

                ' Total Orders
                strAnchor = GetAnchorString("21~11|" & strGroupString, True)
                dblT1TotalBussinessC = dblT1EarlierOrderC + dblT1OpenOrderC
                dblT1TotalBussiness = dblT1EarlierOrder + dblT1OpenOrder
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT1TotalBussinessC > 0, dblT1TotalBussinessC, "") & "</a></td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT1TotalBussiness > 0, Format(dblT1TotalBussiness, "0"), "") & "</a></td>")

                ' Shipped Orders
                strAnchor = GetAnchorString("21~0|" & strGroupString, True)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT1ShipOrderC > 0, dblT1ShipOrderC, "") & "</a></td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT1ShipOrder > 0, Format(dblT1ShipOrder, "0"), "") & "</a></td>")

                ' Hold Orders Earlier Period
                strAnchor = GetAnchorString("21~50|" & strGroupString, True)
                dblT1EarlierHoldOrderC = Converts.ToDouble(dtTemp.Compute("Sum(EarlierHoldCount)", "GroupID1 = '" & strGroupID1 & "'"))
                dblT1EarlierHoldOrder = Converts.ToDouble(dtTemp.Compute("Sum(EarlierHoldValue)", "GroupID1 = '" & strGroupID1 & "'"))
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT1EarlierHoldOrderC > 0, dblT1EarlierHoldOrderC, "") & "</a></td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT1EarlierHoldOrder > 0, Format(dblT1EarlierHoldOrder, "0"), "") & "</a></td>")

                ' Hold Orders During the Period
                strAnchor = GetAnchorString("21~50|" & strGroupString, True)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT1HoldOrderC > 0, dblT1HoldOrderC, "") & "</a></td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT1HoldOrder > 0, Format(dblT1HoldOrder, "0"), "") & "</a></td>")

                ' Cancelled Orders
                strAnchor = GetAnchorString("21~50|24~1|" & strGroupString, True, DateVal, EndDate)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT1CancelledOrderC > 0, dblT1CancelledOrderC, "") & "</a></td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT1CancelledOrder > 0, Format(dblT1CancelledOrder, "0"), "") & "</a></td>")

                ' Orders at the end of the period
                strAnchor = GetAnchorString("21~11|24~1|" & strGroupString, True, Nothing, EndDate)
                dblT1EndOrderC = dblT1TotalBussinessC - dblT1ShipOrderC - dblT1HoldOrderC - dblT1CancelledOrderC
                dblT1EndOrder = dblT1TotalBussiness - dblT1ShipOrder - dblT1HoldOrder - dblT1CancelledOrder
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT1EndOrderC > 0, dblT1EndOrderC, "") & "</a></td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRightSilver questions Bold'>" & strAnchor & IIf(dblT1EndOrder > 0, Format(dblT1EndOrder, "0"), "") & "</a></td>")

                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            End If
            'i += 1
            ' -------------------------------------------------------------------------
        End While       ' Group Loop

        ' ---- Print Summary - Grand Totals ---------------------------------------
        strDrillAnchor = GetAnchorString("", False)

        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' width='40%' align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>" & strDrillAnchor & "Grand Total</a>&nbsp;</td>")

        ' Earlier Period
        dblEarlierOrderC = Converts.ToDouble(dtTemp.Compute("Sum(EarlierOpenCount)", ""))
        dblEarlierOrder = Converts.ToDouble(dtTemp.Compute("Sum(EarlierOpenValue)", ""))
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>" & strAnchor & IIf(dblEarlierOrderC > 0, Format(dblEarlierOrderC, "0"), "") & "</a></td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>" & strAnchor & IIf(dblEarlierOrderC > 0, Format(dblEarlierOrder, "0"), "") & "</a></td>")

        ' Received Orders
        strAnchor = GetAnchorString("21~0", True)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>" & strAnchor & IIf(dblGOpenOrderC > 0, Format(dblGOpenOrderC, "0"), "") & "</a></td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>" & strAnchor & IIf(dblGOpenOrder > 0, Format(dblGOpenOrder, "0"), "") & "</a></td>")

        ' Total Orders
        strAnchor = GetAnchorString("21~11", True)
        dblGTotalBussinessC = dblEarlierOrderC + dblGOpenOrderC
        dblGTotalBussiness = dblEarlierOrder + dblGOpenOrder
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>" & strAnchor & IIf(dblGTotalBussinessC > 0, Format(dblGTotalBussinessC, "0"), "") & "</a></td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>" & strAnchor & IIf(dblGTotalBussiness > 0, Format(dblGTotalBussiness, "0"), "") & "</a></td>")

        ' Shipped Orders
        strAnchor = GetAnchorString("21~65", True)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>" & strAnchor & IIf(dblGShipOrderC > 0, Format(dblGShipOrderC, "0"), "") & "</a></td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>" & strAnchor & IIf(dblGShipOrder > 0, Format(dblGShipOrder, "0"), "") & "</a></td>")

        ' Hold Orders Earlier Period
        strAnchor = GetAnchorString("21~11", True)
        dblGEHoldOrderC = Converts.ToDouble(dtTemp.Compute("Sum(EarlierHoldCount)", ""))
        dblGEHoldOrder = Converts.ToDouble(dtTemp.Compute("Sum(EarlierHoldValue)", ""))
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>" & strAnchor & IIf(dblGEHoldOrderC > 0, Format(dblGEHoldOrderC, "0"), "") & "</a></td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>" & strAnchor & IIf(dblGEHoldOrder > 0, Format(dblGEHoldOrder, "0"), "") & "</a></td>")

        ' Hold Orders During the Period
        strAnchor = GetAnchorString("21~11", True)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>" & strAnchor & IIf(dblGHoldOrderC > 0, Format(dblGHoldOrderC, "0"), "") & "</a></td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>" & strAnchor & IIf(dblGHoldOrder > 0, Format(dblGHoldOrder, "0"), "") & "</a></td>")

        ' Cancelled Orders
        strAnchor = GetAnchorString("21~50", True)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>" & strAnchor & IIf(dblGCancelledOrderC > 0, Format(dblGCancelledOrderC, "0"), "") & "</a></td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>" & strAnchor & IIf(dblGCancelledOrder > 0, Format(dblGCancelledOrder, "0"), "") & "</a></td>")

        ' Orders at the end of the period
        strAnchor = GetAnchorString("21~11", True)
        dblGEndOrderC = dblGTotalBussinessC - dblGShipOrderC - dblGCancelledOrderC - dblGHoldOrderC
        dblGEndOrder = dblGTotalBussiness - dblGShipOrder - dblGCancelledOrder - dblGHoldOrder
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>" & strAnchor & IIf(dblGEndOrderC > 0, Format(dblGEndOrderC, "0"), "") & "</a></td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>" & strAnchor & IIf(dblGEndOrder > 0, Format(dblGEndOrder, "0"), "") & "</a></td>")

        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr></table><br /><br /><br />")
        ' -------------------------------------------------------------------------

    End Sub

    Public Sub FormatReportColumn(ByVal intMode As Integer)
        Dim strColumnHeading As String
        strColumnHeading = ""

        If Trim(strXCaption(0)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(2))
        strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", " ") & " "

        MISReportFx.PutValue(intMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
      

        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td rowspan='2' colspan='3' width='20%' align=center valign=middle class='silver BorderLeftSilver BorderTopSilver BorderRightSilver questions Bold'>" & strColumnHeading & "</td>")
        MISReportFx.PutValue(intMode, "<td colspan='2' width='10%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Orders in hand at the begining of the period</td>")
        MISReportFx.PutValue(intMode, "<td colspan='2' width='10%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Orders received during the period</td>")
        MISReportFx.PutValue(intMode, "<td colspan='2' width='10%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Total<br />Orders</td>")
        MISReportFx.PutValue(intMode, "<td colspan='2' width='10%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Orders Shipped during the period</td>")
        MISReportFx.PutValue(intMode, "<td colspan='2' width='10%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Orders On Hold at the begining of the period</td>")
        MISReportFx.PutValue(intMode, "<td colspan='2' width='10%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Orders On Hold during the period</td>")
        MISReportFx.PutValue(intMode, "<td colspan='2' width='10%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Cancelled<br />Orders</td>")
        MISReportFx.PutValue(intMode, "<td colspan='2' width='10%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Orders in hand at the end of the period</td>")
        MISReportFx.PutValue(intMode, "</tr>")

        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Count</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Value</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Count</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Value</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Count</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Value</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Count</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Value</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>&nbsp;Count&nbsp;</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Value</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>&nbsp;Count&nbsp;</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Value</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>&nbsp;Count&nbsp;</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Value</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>&nbsp;Count&nbsp;</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Value</td>")
        MISReportFx.PutValue(intMode, "</tr>")
    End Sub

    Private Function GetAnchorString(ByVal ReplaceStringValue As String, Optional ByVal Periodic As Boolean = True, Optional ByVal StartDate As DateTime = Nothing, Optional ByVal EndDate As DateTime = Nothing) As String
        Dim strAnchorString, strDrillParamInfo, strDrillParamText, strDrillFullText As String

        If MISReportFx.OpenMode > 5 Then Return ""
        If intSelectedReportLevel = intReportLevel Then Return ""

        ' ---- Initialize Values for Drill ----------------------------------------
        strDrillParamInfo = "" : strDrillParamText = "" : strDrillFullText = ""
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        'If Not Periodic Then
        '    If Val(strXValueIdx(0)) < 1 And Val(strXValueIdx(1)) < 1 Then
        '        ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") _
        '            & "33~95|34~$$NEXTLEVEL$$"
        '    ElseIf Val(strXValueIdx(0)) < 1 Then
        '        ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") _
        '            & "33~95|34~" & strXValueIdx(2) & "|35~$$NEXTLEVEL$$"
        '    Else
        '        Return ""
        '    End If
        'End If

        If Not IsNothing(StartDate) AndAlso StartDate.Year > 1 Then
            ReplaceStringValue &= "|2~" & StartDate.ToString("dd-MM-yyyy")
        Else : ReplaceStringValue &= "|2~" & Me.startDate
        End If
        If Not IsNothing(EndDate) AndAlso EndDate.Year > 1 Then
            ReplaceStringValue &= "|3~" & EndDate.ToString("dd-MM-yyyy")
        Else : ReplaceStringValue &= "|3~" & Me.endDate
        End If

        If Periodic Then
            ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") & "0~MIS088|21~|22~|23~|24~1|25~1|26~0|27~0|28~|29~|30~" & Val(arrParamString(26)) & "|33~1"
            ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") & "38~0"
        End If
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & IIf(Periodic, "7", "7") & Chr(34) & ", " _
             & Chr(34) & IIf(Periodic, "MIS088", "MISPOS") & Chr(34) & ", " _
             & Chr(34) & IIf(Periodic, "401071000", "402015000") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamInfo, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillFullText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strRowDataString, "#", "%23"), "&", "%26") & Chr(34) & "," _
             & "2,1," _
             & Chr(34) & intReportLevel + 1 & Chr(34) & "" _
             & ")'>"
        ' -------------------------------------------------------------------------

        Return strAnchorString
    End Function

    Private Function GetAnchorStringForAgeingReport(ByVal ReplaceStringValue As String, Optional ByVal Periodic As Boolean = True, Optional ByVal StartDate As DateTime = Nothing, Optional ByVal EndDate As DateTime = Nothing) As String
        Dim strAnchorString, strDrillParamInfo, strDrillParamText, strDrillFullText As String

        If MISReportFx.OpenMode > 5 Then Return ""

        ' ---- Initialize Values for Drill ----------------------------------------
        strDrillParamInfo = "" : strDrillParamText = "" : strDrillFullText = ""
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        If Not Periodic Then
            If Val(strXValueIdx(0)) < 1 And Val(strXValueIdx(1)) < 1 Then
                ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") _
                    & "33~1|34~$$NEXTLEVEL$$"
            ElseIf Val(strXValueIdx(0)) < 1 Then
                ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") _
                    & "33~1|34~" & strXValueIdx(2) & "|35~$$NEXTLEVEL$$"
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
        ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") & "0~MIS088|26~|27~0|28~|29~1|30~" & Val(arrParamString(26)) & "|33~1"
        ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") & "38~0"
        'End If
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & IIf(Periodic, "7", "0") & Chr(34) & ", " _
             & Chr(34) & "MISPOAGE" & Chr(34) & ", " _
             & Chr(34) & "402016000" & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamInfo, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillFullText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strRowDataString, "#", "%23"), "&", "%26") & Chr(34) & "," _
             & Chr(34) & intReportLevel + 1 & Chr(34) & "" _
             & ")'>"
        ' -------------------------------------------------------------------------

        Return strAnchorString
    End Function

#Region " Generate Query "
    Public Function GenerateQuery() As String
        Dim strQry, strView, strView1, strRepCurrSymbol, strYValue, sWhere, sDateField, strGroupQry, strGroupBy, strGroupByTmp As String
        Dim sDate, eDate
        Dim iPrecision As Integer
        strQry = "" : sWhere = ""

        sDate = MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat)
        eDate = MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat)

        ' ============== Fetch Data ======================================================================
        MISReportFx.ProcessMessage = "Retrieving Data.."
        MISReportFx.ReportName &= " for the period " & sDate & " to " & eDate

        ' -- If Cell Data is Value -----------------------------------------
        If Val(arrParamString(26)) <= 5 Then
            strValueFormat = "0"
            If Val(arrParamString(26)) = 2 Then
                strRepCurrSymbol = Trim(MISReportFx.CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name))
            Else
                strRepCurrSymbol = Trim(MISReportFx.CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name))
            End If
            strColumnCaptionForValue &= "Value in " & strRepCurrSymbol

            ' -- Precision -----------------------------------------------------
            iPrecision = Val(arrParamString(29))
            Select Case iPrecision
                Case 1000
                    strColumnCaptionForValue &= " (in Thousands)"
                Case 100000
                    strColumnCaptionForValue &= " (in Lacs)"
                Case 1000000
                    strColumnCaptionForValue &= " (in Millions)"
                Case 10000000
                    strColumnCaptionForValue &= " (in Crores)"
                Case 1000000000
                    strColumnCaptionForValue &= " (in Billions)"
                Case Else
                    iPrecision = 1
            End Select
            ' ------------------------------------------------------------------

            strYValueDivisor = IIf(Val(arrParamString(26)) = 2, "ISNULL(gdCurr.ConvINR,1)", "ISNULL(gdCurr.ConvUS,1)")


            ' -- Currency Conversion -------------------------------------------
            strJoinON &= " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'') " & _
                " 	And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
                " 			Where gdCurr1.GenRowID = gdCurr.GenRowID " & _
                "               And " & IIf(Val(arrParamString(26)) = 2, "gdCurr.ConvINR", "gdCurr.ConvUS") & " > 0 " & _
                "               And gdCurr1.ConvDate <= POMIS.Dt " & _
                "           Order by ConvDate Desc) "
            ' ------------------------------------------------------------------
        Else
            strValueFormat = "0"
            If Val(arrParamString(26)) = 12 Then
                strColumnCaptionForValue &= "Item Count"
            ElseIf Val(arrParamString(26)) = 11 Then
                strColumnCaptionForValue &= "PO Count"
            Else : strColumnCaptionForValue &= "Unit(s)"
            End If
        End If

        ' -- Date Range -------------------------------------------------
        arrParamString(24) = 1
        Select Case Val(arrParamString(24))
            Case 1 : sDateField = "POMIS.OrdBookDt"
            Case 2 : sDateField = "POItemHdr.ConfirmDelDt"
            Case 3 : sDateField = "ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)"
            Case Else : sDateField = "POMIS.Dt"
        End Select

        ' -- Formate Date ------------------------------------------------

        If sDate = "Null" OrElse eDate = "Null" Then
            sDate = MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), 0)
            eDate = MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), 0)
        End If
        ' ----------------------------------------------------------------
        sWhere &= " And " & sDateField & " BETWEEN " & sDate & " " & _
         "           And DateAdd(ss, -1, DateAdd(d, 1, " & eDate & ")) "
        ' ------------------------------------------------------------------

        ' -- Cell Value ----------------------------------------------------
        strYValue = ""
        If Val(arrParamString(26)) <= 5 Then       ' Value
            strYValue = "((" & " ISNULL(POMIS.Value,0) " & "*" & strYValueDivisor & ") / Convert(float," & Format(iPrecision, "0") & "))"
        ElseIf Val(arrParamString(26)) <= 10 Then       ' Qty
            strYValue = " ISNULL(POMIS.Qty,0) "
        Else                                    ' Qty
            strYValue = " 1 "
        End If
        ' ------------------------------------------------------------------

        strGroupQry = " " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3 "

        'strGroupBy = " " & IIf(Trim(strXValueIDs(0)) = "", "", Trim(strXValueIDs(0)) & ", ") & _
        '    " " & IIf(Trim(strXValue(0)) = "", "", Trim(strXValue(0)) & ", ") & _
        '    " " & IIf(Trim(strXValueIDs(1)) = "", "", Trim(strXValueIDs(1) & ", ")) & _
        '    " " & IIf(Trim(strXValue(1)) = "", "", Trim(strXValue(1)) & ", ") & _
        '    " " & IIf(Trim(strXValueIDs(2)) = "", "", Trim(strXValueIDs(2)) & ", ") & _
        '    " " & IIf(Trim(strXValue(2)) = "", "", Trim(strXValue(2))) & " "

        'strGroupBy = Replace(Replace(strGroupBy, "dbo.CalculateFlexiDate('#Date#',#sDateField#,#PeriodType#,1),", ""), "dbo.CalculateFlexiDate('#Date#',#sDateField#,#PeriodType#,1)", "")

        ' -- Build Basic Query ---------------------------------------------
        strView = " SELECT " & Replace(Replace(Replace(strGroupQry, "'#Date#'", sDate), "#sDateField#", sDateField), "#PeriodType#", Val(arrParamString(25))) & _
            " ," & strYValue & " As YValue, POMIS.Status, POHdr.pRowID As POID" & _
            " FROM POMISSummary3 POMIS " & _
            " INNER JOIN POHdr on POHdr.pRowID = POMIS.POID " & _
            " INNER JOIN POItemHdr on POItemHdr.pRowID = POMIS.POItemHdrID " & _
            " " & strJoinON & " " & _
            " Where 1=1 " & sWhere & " " & strAddOnWhere & " "
        ' ---------------------------------------------------------------

        ' -- Earlier Orders ---------------------------------------------
        strView1 = " Select t.GroupID1, t.GroupName1, t.GroupID2, t.GroupName2, t.GroupID3, t.GroupName3, " & _
            " ISNULL(Sum(t.EarlierOpenCount),0) As EarlierOpenCount, ISNULL(Sum(EarlierOpenValue),0) As EarlierOpenValue, " & _
            " ISNULL(Sum(t.EarlierHoldCount),0) As EarlierHoldCount, ISNULL(Sum(t.EarlierHoldValue),0) As EarlierHoldValue, 0 As ShippedCount, 0 As ShippedValue, " & _
            " 0 As ReceivedOrderCount, 0 As ReceivedOrderValue, 0 As CancelledCount, 0 As CancelledValue, 0 As HoldCount, 0 As HoldValue " & _
            " From " & _
            " (" & _
            "   Select " & Replace(Replace(Replace(strGroupQry, "'#Date#'", sDate), "#sDateField#", "" & sDate & ""), "#PeriodType#", Val(arrParamString(25))) & _
            "   ,1 As EarlierOpenCount, ((POItemHdr.Qty /*- ISNULL(POItemHdr.ShippedQty, 0)*/) * ISNULL(POItemHdr.AvgPrice, POItemHdr.Price) * " & strYValueDivisor & ") / Convert(float," & Format(iPrecision, "0") & ") As EarlierOpenValue, " & _
            "   0 As EarlierHoldCount, 0 As EarlierHoldValue, 0 As Status " & _
            "   From POItemHdr " & _
            "   Inner Join POHdr On POHdr.pRowID = POItemHdr.POID " & _
            " " & Replace(strJoinON, "POMIS.Dt", "POHdr.ReciptDate") & " " & _
            "   Where 1=1 " & _
            "       And ISNULL(POHdr.BuyerPODt, ISNULL(POHdr.ReciptDate, POHdr.recDt)) < " & sDate & " " & _
            "       And Not (POItemHdr.ShipDt < " & sDate & ") " & _
            "       And Not ((POHdr.Status = '50' And POHdr.recDt < " & sDate & ") Or (POItemHdr.Status = '50' And POItemHdr.recDt < " & sDate & ")) " & _
            "       And Not ((POHdr.Status = '20' And POHdr.recDt < " & sDate & ") Or (POItemHdr.Status = '20' And POItemHdr.recDt < " & sDate & ")) " & _
            "       " & strAddOnWhere & _
            "           " & _
            "   UNION ALL  " & _
            "           " & _
            "   Select " & Replace(Replace(Replace(strGroupQry, "'#Date#'", sDate), "#sDateField#", "" & sDate & ""), "#PeriodType#", Val(arrParamString(25))) & _
            "   ,0 As EarlierOpenCount, 0 As EarlierOpenValue, 1 As EarlierHoldCount, ((POItemHdr.Qty - ISNULL(POItemHdr.ShippedQty, 0)) * ISNULL(POItemHdr.AvgPrice, POItemHdr.Price) * " & strYValueDivisor & ") / Convert(float," & Format(iPrecision, "0") & ") As EarlierHoldValue, " & _
            "   20 as [Status] " & _
            "   From POItemHdr " & _
            "   Inner Join POHdr On POHdr.pRowID = POItemHdr.POID " & _
            " " & Replace(strJoinON, "POMIS.Dt", "POHdr.ReciptDate") & " " & _
            "   Where (CONVERT(int, POHdr.[Status]) IN (20) Or (POHdr.Status = 0 And POItemHdr.[Status] IN (20))) AND POItemHdr.Qty > ISNULL(POItemHdr.ShippedQty, 0) " & _
            "       And ISNULL(POHdr.BuyerPODt, ISNULL(POHdr.ReciptDate, POHdr.recDt)) < " & sDate & " " & _
            "       " & strAddOnWhere & _
            " )t " & _
            " Group By t.GroupID1, t.GroupName1, t.GroupID2, t.GroupName2, t.GroupID3, t.GroupName3 "
        ' ---------------------------------------------------------------


        ' -- Main Query -------------------------------------------------
        strQry = " SELECT v1.GroupID1, v1.GroupName1, v1.GroupID2, v1.GroupName2, v1.GroupID3, v1.GroupName3, 0 As EarlierOpenCount, 0 As EarlierOpenValue, " & _
            " 0 As EarlierHoldCount, 0 As EarlierHoldValue, " & _
            " ShippedCount = SUM(CASE WHEN v1.Status = 65 THEN 1 ELSE 0 END), " & _
            " ShippedValue = SUM(CASE WHEN v1.Status = 65 THEN v1.YValue ELSE 0 END), " & _
            " ReceivedOrderCount = SUM(CASE WHEN v1.Status = 99 THEN 1 ELSE 0 END), " & _
            " ReceivedOrderValue = SUM(CASE WHEN v1.Status = 99 THEN v1.YValue ELSE 0 END), " & _
            " CancelledCount = SUM(CASE WHEN v1.Status = 50 THEN 1 ELSE 0 END), " & _
            " CancelledValue = SUM(CASE WHEN v1.Status = 50 THEN v1.YValue ELSE 0 END), " & _
            " HoldCount = SUM(CASE WHEN v1.Status = 20 THEN 1 ELSE 0 END), " & _
            " HoldValue = SUM(CASE WHEN v1.Status = 20 THEN v1.YValue ELSE 0 END) " & _
            " FROM ( " & strView & " ) v1 " & _
            " GROUP BY v1.GroupID1, v1.GroupName1, v1.GroupID2, v1.GroupName2, v1.GroupID3, v1.GroupName3 "
        ' ---------------------------------------------------------------

        ' -- Finalize Query ---------------------------------------------
        strQry = " SELECT /*Dense_Rank() Over(Partition by v2.Groupname1 Order by Sum(v2.POValue) desc) As Rank1," & _
            " Dense_Rank() Over(Partition by v2.Groupname1, v2.GroupName2 Order by Sum(v2.POValue) desc) As Rank2,*/" & _
            " v2.GroupID1, v2.GroupName1, v2.GroupID2, v2.GroupName2, v2.GroupID3, v2.GroupName3, " & _
            " Sum(v2.ShippedValue) As ShippedValue, Sum(v2.ReceivedOrderValue) As ReceivedOrderValue, Sum(v2.CancelledValue) As CancelledValue, " & _
            " CancelledCount = SUM(v2.CancelledCount), " & _
            " ShippedCount = SUM(ShippedCount), " & _
            " ReceivedOrderCount = SUM(ReceivedOrderCount)," & _
            " HoldCount = SUM(v2.HoldCount), Sum(v2.HoldValue) As HoldValue, " & _
            " Sum(v2.EarlierOpenCount) As EarlierOpenCount, Sum(v2.EarlierOpenValue) As EarlierOpenValue, " & _
            " Sum(v2.EarlierHoldCount) As EarlierHoldCount, Sum(v2.EarlierHoldValue) As EarlierHoldValue" & _
            " FROM (" & strQry & " UNION ALL " & strView1 & ") v2 " & _
            " WHERE v2.ShippedValue+v2.CancelledValue+v2.HoldValue+v2.ReceivedOrderValue+v2.EarlierOpenValue > 1 " & _
            " GROUP BY v2.GroupID1, v2.GroupName1, v2.GroupID2, v2.GroupName2, v2.GroupID3, v2.GroupName3" & _
            " ORDER BY /*rank1, rank2,*/ " & IIf(strXValueIdx(0) = "96", "GroupID1", "v2.GroupName1") & ", " & IIf(strXValueIdx(1) = "96", "v2.GroupID2", "v2.GroupName2") & ", " & IIf(strXValueIdx(2) = "96", "v2.GroupID3", "v2.GroupName3")
        ' ---------------------------------------------------------------

        Return strQry
    End Function

    Private Function GetAdditionalCriteria() As String
        Dim strSelQry, strValue As String

        strSelQry = ""
        ' -- Team Filter --------------------------------------------------
        strSelQry &= "  And " & MISReportFx.POFxn.GetUserInPOTeamCount(, , MISReportFx.ContactType, MISReportFx.UserID, MISReportFx.IsSrMgmt, MISReportFx.ContactID, MISReportFx.AssoContactID) & " > 0  "
        ' -- End - Team Filter --------------------------------------------

        ' -- PO Types ---------------------------------------------------
        strSelQry &= " And Convert(int, POHdr.POType) < 50 "
        If Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then
            strSelQry &= " And Convert(int, POHdr.POType) in (" & Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) & ") "
        End If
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
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ProdID", arrParamString(90), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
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
        strXValueIdx(0) = Val(arrParamString(33))     ' 12

        'If Val(strXValueIdx(1)) <= 0 Then
        '    strXValueIdx(1) = Val(strXValueIdx(0))
        '    strXValueIdx(0) = 0
        'End If
        'If Val(strXValueIdx(2)) <= 0 Then
        '    strXValueIdx(2) = Val(strXValueIdx(1))
        '    strXValueIdx(1) = Val(strXValueIdx(0))
        '    strXValueIdx(0) = 0
        'End If

        '' ---- Determine Report Level --------------------------------------
        intSelectedReportLevel = 3
        If strXValueIdx(0) <= 0 Then intSelectedReportLevel -= 1
        If strXValueIdx(1) <= 0 Then intSelectedReportLevel -= 1
        If strXValueIdx(2) <= 0 Then intSelectedReportLevel -= 1
        '' ------------------------------------------------------------------

        If intReportLevel = 1 Then
            strXValueIdx(2) = Val(strXValueIdx(0))
            strXValueIdx(1) = 0
            strXValueIdx(0) = 0
        ElseIf intReportLevel = 2 Then
            strXValueIdx(2) = Val(strXValueIdx(1))
            strXValueIdx(1) = Val(strXValueIdx(0))
            strXValueIdx(0) = 0
        End If


        ' ------------------------------------------------------------------
        If strXValueIdx(2) = "95" Or strXValueIdx(2) = "96" Then
            isPeriod = True
        End If
        If Not "_95_96_0_".Contains("_" & strXValueIdx(2) & "_") OrElse Not "_95_96_0_".Contains("_" & strXValueIdx(1) & "_") OrElse Not "_95_96_0_".Contains("_" & strXValueIdx(0) & "_") Then
            isOnlyPeriod = False
        End If



        If intReportLevel > 2 Then
            ' -- Work on XValue 1 ----------------------------------------------
            colXValue = MISReportFx.GetXValue(Val(strXValueIdx(0)), Val(strXValueIdx(1)), Val(strXValueIdx(2)), 0)
            strXCaption(0) = Trim(colXValue.Item("XValueCaption"))
            strXValue(0) = Trim(colXValue.Item("XValueDs"))
            strXValueIDs(0) = Trim(colXValue.Item("XValueID"))
            strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
            strXValueSelIdx(0) = MISReportFx.GetXValueMapping(Val(strXValueIdx(0)))
            ' ------------------------------------------------------------------
        End If

        If intReportLevel > 1 Then
            ' -- Work on XValue 2 ----------------------------------------------
            colXValue = MISReportFx.GetXValue(Val(strXValueIdx(1)), Val(strXValueIdx(0)), Val(strXValueIdx(2)), 1)
            strXCaption(1) = Trim(colXValue.Item("XValueCaption"))
            strXValue(1) = Trim(colXValue.Item("XValueDs"))
            strXValueIDs(1) = Trim(colXValue.Item("XValueID"))
            strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
            strXValueSelIdx(1) = MISReportFx.GetXValueMapping(Val(strXValueIdx(1)))
        End If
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
#End Region
End Class