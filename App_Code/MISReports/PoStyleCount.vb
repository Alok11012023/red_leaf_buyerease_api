Imports Microsoft.VisualBasic
Imports System.Web.mail
Imports System.Web
Imports System.Web.Configuration

Public Class PoStyleCount
    Private MISReportFx As MISReports
    Private ds As DataSet
    Private dtTemp, dtCol As DataTable

    Private ReportType, arrParamString(), arrParamText(), arrMoreParamInfo(), strXCaption(2), strXValue(2), strXValueIDs(2), strXValueIdx(2), strXValueSelIdx(2), strRowDataString As String
    Private strJoinON, strYValueDivisor, strAddOnWhere, strSpecialSelCriteria, strColumnCaptionForValue, strValueFormat, strRepCurrSymbol As String
    Private intReportLevel As Int16
    Private dtDate1, dtDate2 As Date

    Public Enum ReportLevel
        Consolidated = 0
        Summary = 1
    End Enum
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
        strYValueDivisor = "1"
        strSpecialSelCriteria = ""
        'dtDate1 = MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(2), MISReportFx.DateFormat)
        'dtDate2 = MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(3), MISReportFx.DateFormat)
        ' ------------------------------------------------------------

        ' -- Set Row Data --------------------------------------------------
        If (Trim(arrParamString(33)) = "" And Trim(arrParamString(34)) = "" And Trim(arrParamString(35)) = "") Then
            ReportType = ReportLevel.Consolidated
        Else
            ReportType = ReportLevel.Summary
            strJoinON = SetRowData()
        End If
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

        strQry = GenerateSampleCount()

        ' ---------------------------------------------------------------

        ' -- Execute Query ----------------------------------------------
        Try
            ds = MISReportFx.CommonFxn.GetData(strQry)
            dtTemp = ds.Tables(0)
            'If ReportType = ReportLevel.Summary Then
            'dtCol = ds.Tables(1)
            'End If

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
        GenerateSampleConsolitated(MISReportFx.OpenMode) 'Consolidated
        ' ---------------------------------------------------------------

        ' -- Build Selection Criteria String -------------------------------
        strValue = BuildSelectionCriteriaMIS()
        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        ' ------------------------------------------------------------------

    End Sub

#Region " Format Report - Purchase Orders  "
    Private Sub GenerateSampleConsolitated(ByVal intMode As Integer)
        Dim i, j, k, intT1Count, intT2Count, intGroup3Count As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, _
            strValue, strDrillAnchor, strAnchor, strGroupString As String
        Dim blnGroup1Printed, blnGroup2Printed As Boolean

        Dim dblValue As Double
        Dim intAllCount, intPendingCount, intRejectedCount, intClosedCount, intApprovedCount, _
                intActivityCount, intPOCount As Integer
        Dim dblAllCost, dblPOValue As Double

        Dim intT2AllCount, intT2PendingCount, intT2RejectedCount, intT2ClosedCount, intT2ApprovedCount, _
        intT2ActivityCount, intT2POCount As Integer
        Dim dblT2AllCost, dblT2POValue As Double

        Dim intT1AllCount, intT1PendingCount, intT1RejectedCount, intT1ClosedCount, intT1ApprovedCount, intT1ActivityCount, intT1POCount As Integer
        Dim dblT1AllCost, dblT1POValue As Double

        Dim intGAllCount, intGPendingCount, intGRejectedCount, intGClosedCount, intGApprovedCount, intGActivityCount, intGPOCount As Integer
        Dim dblGAllCost, dblGPOValue As Double


        '----------------------------------------------------------

        FormatReportColumn(intMode)

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='11' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------

        i = 0 : j = 0
        intGAllCount = 0 : dblGAllCost = 0 : intGPendingCount = 0 : intGRejectedCount = 0 : intGClosedCount = 0 : intGApprovedCount = 0 : intGActivityCount = 0 : intGPOCount = 0 : dblGPOValue = 0
        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : blnGroup1Printed = False
            intT1Count = 0
            intT1AllCount = 0 : dblT1AllCost = 0 : intT1PendingCount = 0 : intT1RejectedCount = 0 : intT1ClosedCount = 0 : intT1ApprovedCount = 0 : intT1ActivityCount = 0 : intT1POCount = 0 : dblT1POValue = 0

            Do While i < dtTemp.Rows.Count             ' Group 2 Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit Do
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : blnGroup2Printed = False
                intT2Count = 0
                intT2AllCount = 0 : dblT2AllCost = 0 : intT2PendingCount = 0 : intT2RejectedCount = 0 : intT2ClosedCount = 0 : intT2ApprovedCount = 0 : intT2ActivityCount = 0 : intT2POCount = 0 : dblT2POValue = 0
                intGroup3Count = dtTemp.Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ").Length

                While i < dtTemp.Rows.Count     ' Detail Loop
                    If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Then Exit While
                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))

                    ' ---- Get Values into Variables ------------------------------------------
                    intAllCount = dtTemp.Rows(i).Item("SampleCount")
                    dblAllCost = 0
                    intPendingCount = dtTemp.Rows(i).Item("SampleOpenCount")
                    intRejectedCount = dtTemp.Rows(i).Item("SampleArchivedCount")
                    intClosedCount = dtTemp.Rows(i).Item("SampleCancelCount")
                    intApprovedCount = dtTemp.Rows(i).Item("SampleApprovedCount")
                    intActivityCount = 0
                    intPOCount = 0
                    dblPOValue = 0

                    intT2AllCount += intAllCount : dblT2AllCost += dblAllCost : intT2PendingCount += intPendingCount
                    intT2RejectedCount += intRejectedCount : intT2ClosedCount += intClosedCount : intT2ApprovedCount += intApprovedCount
                    intT2ActivityCount += intActivityCount
                    intT2POCount += intPOCount : dblT2POValue += dblPOValue

                    intT1AllCount += intAllCount : dblT1AllCost += dblAllCost : intT1PendingCount += intPendingCount
                    intT1RejectedCount += intRejectedCount : intT1ClosedCount += intClosedCount : intT1ApprovedCount += intApprovedCount
                    intT1ActivityCount += intActivityCount
                    intT1POCount += intPOCount : dblT1POValue += dblPOValue

                    intGAllCount += intAllCount : dblGAllCost += dblAllCost : intGPendingCount += intPendingCount
                    intGRejectedCount += intRejectedCount : intGClosedCount += intClosedCount : intGApprovedCount += intApprovedCount
                    intGActivityCount += intActivityCount
                    intGPOCount += intPOCount : dblGPOValue += dblPOValue
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 1 -----------------------------------------------
                    If Trim(strGroupID1) <> "" And Not blnGroup1Printed Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver questions Bold'>" & Trim(strGroupName1) & "</td>")
                        For k = 3 To 11
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(InStr("__07__09__11__", "_" & Format(k, "00") & "_") > 0, "BorderRightSilver", "BorderRight") & " BorderTopSilver questions Bold'>&nbsp;</td>")
                        Next
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        blnGroup1Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 2 -----------------------------------------------
                    If Trim(strGroupID2) <> "" And Not blnGroup2Printed And intGroup3Count > 1 Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>" & Trim(strGroupName2) & "</td>")
                        For k = 3 To 11
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(InStr("__07__09__11__", "_" & Format(k, "00") & "_") > 0, "BorderRightSilver", "BorderRight") & " " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;</td>")
                        Next
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        blnGroup2Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Details ------------------------------------------------------
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3)
                    strDrillAnchor = GetAnchorString022(strGroupString)

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    If intGroup3Count > 1 Then
                        'MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                        'MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                        strValue = IIf(Trim(dtTemp.Rows(i).Item("GroupID3")) = "", Trim(dtTemp.Rows(i).Item("GroupName2")), Trim(dtTemp.Rows(i).Item("GroupName3")))
                        If Trim(strValue) = "" Then strValue = Trim(dtTemp.Rows(i).Item("GroupName3"))
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='26%' align='left' valign='top' class='BorderTop BorderRight questions'>" & strDrillAnchor & strValue & "</a>&nbsp;</td>")
                    Else
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions'>&nbsp;&nbsp;&nbsp;</td>")

                        strValue = IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName2"))) _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "" Or Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", " - ") _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName3")))
                        If Trim(strValue) = "" Then strValue = Trim(dtTemp.Rows(i).Item("GroupName3"))
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='28%' align='left' valign='top' class='" & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" _
                            & strDrillAnchor & strValue & "</a>&nbsp;</td>")
                    End If

                    ' All Samples Received - Count & Cost
                    strAnchor = GetAnchorStringMIS022SamplePeriodic("21~1|30~11|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>&nbsp;" & strAnchor & IIf(intAllCount > 0, Format(intAllCount, "##,##0"), "") & "</a></td>")

                    ' Open Sample Count
                    strAnchor = GetAnchorStringMIS022SamplePeriodic("21~2|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>&nbsp;" & strAnchor & IIf(intPendingCount > 0, Format(intPendingCount, "##,##0"), "") & "</a></td>")

                    ' Sample Archived Count
                    strAnchor = GetAnchorStringMIS022SamplePeriodic("21~4|30~11|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRightSilver questions'>&nbsp;" & strAnchor & IIf(intRejectedCount > 0, Format(intRejectedCount, "##,##0"), "") & "</a></td>")

                    ' Sample Approved Count
                    strAnchor = GetAnchorStringMIS022SamplePeriodic("21~4|30~11|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRightSilver questions'>&nbsp;" & strAnchor & IIf(intApprovedCount > 0, Format(intApprovedCount, "##,##0"), "") & "</a></td>")

                    ' Sample Cancel Count
                    strAnchor = GetAnchorStringMIS022SamplePeriodic("21~4|30~11|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRightSilver questions'>&nbsp;" & strAnchor & IIf(intClosedCount > 0, Format(intClosedCount, "##,##0"), "") & "</a></td>")

                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                    ' -------------------------------------------------------------------------

                    i += 1 : intT2Count += 1
                End While       ' Detail Loop
                ' ---- Print Group 2 Footer - Totals --------------------------------------
                If Trim(strGroupName2) <> "" And intT2Count > 1 Then
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2)
                    strDrillAnchor = GetAnchorString022(strGroupString)

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='26%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strDrillAnchor & "Sub Total</a>&nbsp;</td>")

                    ' All Samples Received - Count
                    strAnchor = GetAnchorStringMIS022SamplePeriodic("21~1|30~11|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & strAnchor & IIf(intT2AllCount > 0, Format(intT2AllCount, "##,##0"), "") & "</a></td>")

                    ' Open Sample Count
                    strAnchor = GetAnchorStringMIS022SamplePeriodic("21~2|30~11|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & strAnchor & IIf(intT2PendingCount > 0, Format(intT2PendingCount, "##,##0"), "") & "</a></td>")


                    ' Sample Archived Count
                    strAnchor = GetAnchorStringMIS022SamplePeriodic("21~4|30~11|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRightSilver questions Bold'>&nbsp;" & strAnchor & IIf(intT2RejectedCount > 0, Format(intT2RejectedCount, "##,##0"), "") & "</a></td>")


                    ' Sample Approved Count
                    strAnchor = GetAnchorStringMIS022SamplePeriodic("21~4|30~11|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRightSilver questions Bold'>&nbsp;" & strAnchor & IIf(intT2ApprovedCount > 0, Format(intT2ApprovedCount, "##,##0"), "") & "</a></td>")

                    ' Sample Cancel Count
                    strAnchor = GetAnchorStringMIS022SamplePeriodic("21~4|30~11|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRightSilver questions Bold'>&nbsp;" & strAnchor & IIf(intT2ClosedCount > 0, Format(intT2ClosedCount, "##,##0"), "") & "</a></td>")

                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                End If
                intT1Count += 1
                ' -------------------------------------------------------------------------
            Loop       ' Group Loop
            ' ---- Print Group 1 Footer - Totals --------------------------------------
            If Trim(strGroupName1) <> "" And intT1Count > 1 Then
                strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1))
                strDrillAnchor = GetAnchorString022(strGroupString)

                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='28%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strDrillAnchor & "Total</a>&nbsp;</td>")

                ' All Samples Received - Count
                strAnchor = GetAnchorStringMIS022SamplePeriodic("21~1|30~11|" & strGroupString)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & strAnchor & IIf(intT1AllCount > 0, Format(intT1AllCount, "##,##0"), "") & "</a></td>")

                ' Open Sample Count
                strAnchor = GetAnchorStringMIS022SamplePeriodic("21~2|30~11|" & strGroupString)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & strAnchor & IIf(intT1PendingCount > 0, Format(intT1PendingCount, "##,##0"), "") & "</a></td>")


                ' Sample Archived Count
                strAnchor = GetAnchorStringMIS022SamplePeriodic("21~4|30~11|" & strGroupString)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRightSilver questions Bold'>&nbsp;" & strAnchor & IIf(intT1RejectedCount > 0, Format(intT1RejectedCount, "##,##0"), "") & "</a></td>")


                ' Sample Approved Count
                strAnchor = GetAnchorStringMIS022SamplePeriodic("21~4|30~11|" & strGroupString)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRightSilver questions Bold'>&nbsp;" & strAnchor & IIf(intT1ApprovedCount > 0, Format(intT1ApprovedCount, "##,##0"), "") & "</a></td>")

                ' Sample Cancel Count
                strAnchor = GetAnchorStringMIS022SamplePeriodic("21~4|30~11|" & strGroupString)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRightSilver questions Bold'>&nbsp;" & strAnchor & IIf(intT1ClosedCount > 0, Format(intT1ClosedCount, "##,##0"), "") & "</a></td>")

                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            End If
            ' -------------------------------------------------------------------------
        End While       ' Group Loop

        ' ---- Print Summary - Grand Totals ---------------------------------------
        strDrillAnchor = GetAnchorString022("")

        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='30%' align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & strDrillAnchor & "Grand Total</a>&nbsp;</td>")

        ' All Samples Received - Count 
        strAnchor = GetAnchorStringMIS022SamplePeriodic("21~1|30~11")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>&nbsp;" & strAnchor & IIf(intGAllCount > 0, Format(intGAllCount, "##,##0"), "") & "</a></td>")

        ' Open Sample Count
        strAnchor = GetAnchorStringMIS022SamplePeriodic("21~2|30~11")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>&nbsp;" & strAnchor & IIf(intGPendingCount > 0, Format(intGPendingCount, "##,##0"), "") & "</a></td>")

        ' Sample Archived Count
        strAnchor = GetAnchorStringMIS022SamplePeriodic("21~4|30~11")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>&nbsp;" & strAnchor & IIf(intGRejectedCount > 0, Format(intGRejectedCount, "##,##0"), "") & "</a></td>")


        ' Sample Approved Count
        strAnchor = GetAnchorStringMIS022SamplePeriodic("21~4|30~11")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>&nbsp;" & strAnchor & IIf(intGApprovedCount > 0, Format(intGApprovedCount, "##,##0"), "") & "</a></td>")


        ' Sample Cancel  Count
        strAnchor = GetAnchorStringMIS022SamplePeriodic("21~4|30~11")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>&nbsp;" & strAnchor & IIf(intGClosedCount > 0, Format(intGClosedCount, "##,##0"), "") & "</a></td>")

        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        ' -------------------------------------------------------------------------
        MISReportFx.PutValue(MISReportFx.OpenMode, "</table><br /><br /><br />")

    End Sub
    Private Function GetAnchorStringMIS022SamplePeriodic(ByVal ReplaceStringValue As String)
        Dim strAnchorString, strDrillParamInfo, strDrillParamText, strDrillFullText As String

        If MISReportFx.OpenMode > 5 Then Return ""

        ' ---- Initialize Values for Drill ----------------------------------------
        strDrillParamInfo = "" : strDrillParamText = "" : strDrillFullText = ""
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") & "0~MIS021|25~1"
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & "7" & Chr(34) & ", " _
             & Chr(34) & "MIS021" & Chr(34) & ", " _
             & Chr(34) & MISReportFx.OptionID & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamInfo, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillFullText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strRowDataString, "#", "%23"), "&", "%26") & Chr(34) & ")'>"
        ' -------------------------------------------------------------------------
        Return strAnchorString

    End Function
    Private Function GetAnchorString088POPeriodic(ByVal ReplaceStringValue As String)
        Dim strAnchorString, strDrillParamInfo, strDrillParamText, strDrillFullText As String

        If MISReportFx.OpenMode > 5 Then Return ""

        ' ---- Initialize Values for Drill ----------------------------------------
        strDrillParamInfo = "" : strDrillParamText = "" : strDrillFullText = ""
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") _
            & "0~MIS088|21~75|22~|24~2|25~1|26~|27~0|28~|31~1|38~0"
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        strAnchorString = "<a class='questions' href='javascript:CallForm(" & Chr(34) & "MIS" & Chr(34) & ", " _
            & Chr(34) & "MIS088" & Chr(34) & ", " _
            & Chr(34) & "401071000" & Chr(34) & ", " _
            & Chr(34) & Replace(Replace(strDrillParamInfo, "#", "%23"), "&", "%26") & Chr(34) & ", " _
            & Chr(34) & Replace(Replace(strDrillParamText, "#", "%23"), "&", "%26") & Chr(34) & "," _
            & Chr(34) & Replace(Replace(strDrillFullText, "#", "%23"), "&", "%26") & Chr(34) & ")'> "
        ' -------------------------------------------------------------------------

        Return strAnchorString

    End Function
    Public Sub FormatReportColumn(ByVal intMode As Integer)
        Dim strColumnHeading, strActivityName As String

        ' ------- Load Variables -----------------------
        strActivityName = MISReportFx.FrontObject.RetrieveInfo("GenMst", "pGenRowID='" & Trim(arrParamString(25)) & "'", "MainDescr")
        If Trim(strActivityName) = "" Then strActivityName = "&nbsp;"

        strColumnHeading = ""
        If Trim(strXCaption(0)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(2))
        '------------------------------------------------

        MISReportFx.PutValue(intMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
        ' Row 1
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td width='30%' align=center valign=middle class='silver BorderLeftSilver BorderTopSilver BorderRightWhite questions Bold'>" & strColumnHeading & "</td>")
        MISReportFx.PutValue(intMode, "<td width='15%' align=center valign=middle class='silver BorderLeftSilver BorderTopSilver BorderRightWhite questions Bold'>Total</td>")
        MISReportFx.PutValue(intMode, "<td width='15%' align=center valign=middle class='silver BorderLeftSilver BorderTopSilver BorderRightWhite questions Bold'>Open</td>")
        MISReportFx.PutValue(intMode, "<td width='15%' align=center valign=middle class='silver BorderLeftSilver BorderTopSilver BorderRightWhite questions Bold'>Archived</td>")
        MISReportFx.PutValue(intMode, "<td width='15%' align=center valign=middle class='silver BorderLeftSilver BorderTopSilver BorderRightWhite questions Bold'>Approved</td>")
        MISReportFx.PutValue(intMode, "<td width='15%' align=center valign=middle class='silver BorderLeftSilver BorderTopSilver BorderRightWhite questions Bold'>Cancel</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")


    End Sub
    Private Function GetAnchorString022(ByVal ReplaceStringValue As String)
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
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & "7" & Chr(34) & ", " _
             & Chr(34) & "MIS022" & Chr(34) & ", " _
             & Chr(34) & MISReportFx.OptionID & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamInfo, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillFullText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strRowDataString, "#", "%23"), "&", "%26") & Chr(34) & ")'>"
        ' -------------------------------------------------------------------------

        Return strAnchorString
    End Function

    'Private Sub GenerateSampleConsolitated(ByVal intMode As Integer)
    '    Dim i, intColLoop As Integer
    '    Dim intResult As Integer
    '    Dim strAnchor, strValue1 As String
    '    Dim strCaptionValue, strPeriod, strValue, dtStart, dtEnd As String
    '    Dim strColPeriodWidth, strColValueWidth As String
    '    Dim dblYvalue1, dblYvalue2, dblYvalue3, dblYvalue4, dblYvalue5, dblQTP As Double
    '    Dim dblT2Yvalue1, dblT2Yvalue2, dblT2Yvalue3, dblT2Yvalue4, dblT2Yvalue5, dblT2QTP As Double

    '    '----------------------------------------------------------

    '    ' -- Format Report ----------------------------------------------
    '    strCaptionValue = "" : strPeriod = "" : intColLoop = 0


    '    '---------------Calculate Local Values  ---------------
    '    'strPeriod = "For the Period " & Format(MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(2), MISReportFx.DateFormat), "dd-MMMM-yyyy") & _
    '    '           " To " & Format(MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(3), MISReportFx.DateFormat), "dd-MMMM-yyyy")


    '    strCaptionValue = "Purchase Order Status As on " & System.DateTime.Now.ToString("MMMM dd,yyyy") & IIf(Val(arrParamString(29)) = 1, " Product Category Wise", IIf(Val(arrParamString(29)) = 2, " Vendor Wise ", " Customer Wise "))

    '    ' ------------------------------------------------------
    '    '--------- Preserve Date For total-------------
    '    dtStart = arrParamString(2)
    '    dtEnd = arrParamString(3)
    '    '--------- End  Date For total-------------



    '    If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
    '        strValue = strCaptionValue & vbTab & vbTab & vbTab
    '        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
    '        strValue = strPeriod & vbTab & vbTab & _
    '                  "As on " & System.DateTime.Now.ToString("MMM dd,yyy")
    '        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
    '        strValue = ""
    '        'For intColLoop = 0 To dtCol.Columns.Count - 1
    '        '    strValue &= dtCol.Rows(0).Item(intColLoop) & vbTab
    '        'Next
    '        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
    '        If MISReportFx.RepID = "MIS061" Then        'Quality Analysis
    '            strValue = Trim(strColumnCaptionForValue) & vbTab & vbTab _
    '             & vbTab & "Pending To Plan " _
    '             & vbTab & "Pending to Inspect " _
    '             & vbTab & "Pending to Update "
    '        Else                                        'Quality ThroughPut
    '            strValue = Trim(strColumnCaptionForValue) & vbTab & vbTab _
    '             & vbTab & "Total " _
    '             & vbTab & "Accepted" _
    '             & vbTab & "Rejected" _
    '             & vbTab & "Aborted" _
    '             & vbTab & "Quality ThroughtPut (%)"
    '        End If

    '        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
    '    Else
    '        MISReportFx.PutValue(intMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")

    '        '--------------Row 1-------------------------------
    '        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
    '        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='4' align=center valign=middle class='questions Bold'>" & strCaptionValue & "</td>")
    '        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

    '        '--------------Row 2-------------------------------
    '        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
    '        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' align=left valign=middle class='questions'>" & strPeriod & "</td>")

    '        ' strValue = "As on " & System.DateTime.Now.ToString("MMMM dd,yyyy")
    '        'MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right valign=middle class='questions'>&nbsp;" & strValue & "&nbsp;</td>")

    '        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

    '        '---------------Report Header1---------------------------

    '        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")

    '        MISReportFx.PutValue(MISReportFx.OpenMode, "<td rowspan='2'  align=center valign=middle class='silver BorderLeftSilver BorderTopSilver  BorderRightWhite questions Bold'>" & Trim(strColumnCaptionForValue) & "</td>")

    '        strValue = " Total Item Records"
    '        MISReportFx.PutValue(MISReportFx.OpenMode, "<td Width='75%'colspan='5'  align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>" & strValue & "</td>")
    '        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

    '        '---------------Report Header2---------------------------
    '        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
    '        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='15%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questions Bold'>Total</td>")
    '        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='15%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questions Bold'>Open</td>")
    '        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='15%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questions Bold'>On-Hold</td>")
    '        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='15%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questions Bold'>Cancel</td>")
    '        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='15%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questions Bold'>Closed</td>")

    '        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
    '    End If

    '    ' ---- If No Data ---------------------------------------------------------
    '    If dtTemp.Rows.Count < 1 And InStr("--6--8--", Val(intMode)) < 1 Then
    '        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
    '        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='4' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
    '        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
    '        MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
    '        Exit Sub
    '    End If
    '    ' -------------------------------------------------------------------------

    '    i = 0 : dblT2Yvalue1 = 0 : dblT2Yvalue2 = 0 : dblT2Yvalue3 = 0 : dblT2Yvalue4 = 0 : dblT2QTP = 0
    '    While i < dtTemp.Rows.Count     ' Detail Loop
    '        ' ---- Get Values into Variables ------------------------------------------
    '        dblYvalue1 = dtTemp.Rows(i).Item("yValue1")
    '        dblYvalue2 = dtTemp.Rows(i).Item("yValue2")
    '        dblYvalue3 = dtTemp.Rows(i).Item("yValue3")
    '        dblYvalue4 = dtTemp.Rows(i).Item("yValue4")
    '        dblYvalue5 = dtTemp.Rows(i).Item("yValue5")

    '        dblT2Yvalue1 += dblYvalue1 : dblT2Yvalue2 += dblYvalue2
    '        dblT2Yvalue3 += dblYvalue3 : dblT2Yvalue4 += dblYvalue4
    '        dblT2Yvalue5 += dblYvalue5
    '        dblT2QTP += dblQTP

    '        ' ---- Print Details ------------------------------------------------------
    '        If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
    '            strValue = Trim(dtTemp.Rows(i).Item("GroupName3")) & _
    '                vbTab & Format(dblYvalue1, "##,##0;(##,###)") _
    '                & vbTab & Format(dblYvalue2, "##,##0;(##,###)") _
    '                & vbTab & Format(dblYvalue3, "##,##0;(##,###)")

    '            If MISReportFx.RepID = "MIS062" Then
    '                strValue &= vbTab & Format(dblYvalue4, "##,##0;(##,###)")
    '                strValue &= vbTab & Format(dblQTP, "#0.00")
    '            End If

    '            MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
    '        Else

    '            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
    '            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='25%' nowrap class=' BorderLeftSilver " & IIf(i = 0, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & dtTemp.Rows(i).Item("GroupName3") & "</td>")
    '            MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")

    '            '---Total Ordetrs-------------------------
    '            strAnchor = GetAnchorString(strValue1, 1, False)
    '            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='15%' nowrap align=right valign='top' class='" & IIf(i = 0, "BorderTopSilver", "BorderTop") & " BorderRight questions'>&nbsp;" & strAnchor & IIf(dblYvalue1 > 0, Format(dblYvalue1, "##,##0;(##,###)"), "") & "</a>&nbsp;</td>")

    '            '---Open Orders-------------------
    '            strAnchor = GetAnchorString(strValue1, 2, False)
    '            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='15%' nowrap align=right valign='top' class='" & IIf(i = 0, "BorderTopSilver", "BorderTop") & " BorderRight questions'>&nbsp;" & strAnchor & IIf(dblYvalue2 > 0, Format(dblYvalue2, "##,##0;(##,###)"), "") & "</a>&nbsp;</td>")

    '            '---On-Hold Orders-----------------------
    '            strAnchor = GetAnchorString(strValue1, 3, False)
    '            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='15%' nowrap align=right valign='top' class='" & IIf(i = 0, "BorderTopSilver", "BorderTop") & " BorderRight questions'>&nbsp;" & strAnchor & IIf(dblYvalue3 > 0, Format(dblYvalue3, "##,##0;(##,###)"), "") & "</a>&nbsp;</td>")

    '            '---Cancel Orders-----------------------
    '            strAnchor = GetAnchorString(strValue1, 3, False)
    '            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='15%' nowrap align=right valign='top' class='" & IIf(i = 0, "BorderTopSilver", "BorderTop") & " BorderRight questions'>&nbsp;" & strAnchor & IIf(dblYvalue4 > 0, Format(dblYvalue4, "##,##0;(##,###)"), "") & "</a>&nbsp;</td>")

    '            '---Closed Orders-----------------------
    '            strAnchor = GetAnchorString(strValue1, 3, False)
    '            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='15%' nowrap align=right valign='top' class='" & IIf(i = 0, "BorderTopSilver", "BorderTop") & " BorderRight questions'>&nbsp;" & strAnchor & IIf(dblYvalue5 > 0, Format(dblYvalue5, "##,##0;(##,###)"), "") & "</a>&nbsp;</td>")

    '            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
    '        End If
    '        i = i + 1

    '        ' ----   End Detail -------------------------------------------------------
    '    End While

    '    ' ---- Print Summary - Grand Totals ---------------------------------------
    '    If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
    '        If MISReportFx.RepID = "MIS061" Then
    '            strValue = "Grand Total" & vbTab & vbTab _
    '            & vbTab & Format(dblT2Yvalue1, "##,##0;(##,###)") _
    '            & vbTab & Format(dblYvalue2, "##,##0;(##,###)") _
    '            & vbTab & Format(dblT2Yvalue3, "##,##0;(##,###)")
    '            MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
    '        Else
    '            strValue = "Grand Total" & vbTab & vbTab _
    '            & vbTab & Format(dblT2Yvalue1, "##,##0;(##,###)") _
    '            & vbTab & Format(dblYvalue2, "##,##0;(##,###)") _
    '            & vbTab & Format(dblT2Yvalue3, "##,##0;(##,###)") _
    '            & vbTab & Format(dblT2Yvalue4, "##,##0;(##,###)") _
    '            & vbTab & Format(dblT2QTP / dtTemp.Rows.Count, "##,##0;(##,###)")
    '            MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
    '        End If
    '    Else
    '        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
    '        strValue = "2~" & dtStart & "|3~" & dtEnd

    '        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='25%'  align='left' valign='top' class='BorderTopSilver BorderBottomSilver  BorderRightWhite questions Bold'>Grand Total&nbsp;</td>")

    '        ' ---Total Records--------------------
    '        strAnchor = GetAnchorString(strValue, 1, False)
    '        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='15%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>&nbsp;" & strAnchor & IIf(dblT2Yvalue1 > 0, Format(dblT2Yvalue1, "##,##0;(##,###)"), "") & "</a>&nbsp;</td>")

    '        '---Open Orders-------------------
    '        strAnchor = GetAnchorString(strValue1, 2, False)
    '        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='15%' nowrap align=right valign='top' class='" & IIf(i = 0, "BorderTopSilver", "BorderTop") & " BorderRight questions'>&nbsp;" & strAnchor & IIf(dblT2Yvalue2 > 0, Format(dblT2Yvalue2, "##,##0;(##,###)"), "") & "</a>&nbsp;</td>")

    '        '---On-Hold Orders-----------------------
    '        strAnchor = GetAnchorString(strValue1, 3, False)
    '        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='15%' nowrap align=right valign='top' class='" & IIf(i = 0, "BorderTopSilver", "BorderTop") & " BorderRight questions'>&nbsp;" & strAnchor & IIf(dblT2Yvalue3 > 0, Format(dblT2Yvalue3, "##,##0;(##,###)"), "") & "</a>&nbsp;</td>")

    '        '---Cancel Orders-----------------------
    '        strAnchor = GetAnchorString(strValue1, 3, False)
    '        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='15%' nowrap align=right valign='top' class='" & IIf(i = 0, "BorderTopSilver", "BorderTop") & " BorderRight questions'>&nbsp;" & strAnchor & IIf(dblT2Yvalue4 > 0, Format(dblT2Yvalue4, "##,##0;(##,###)"), "") & "</a>&nbsp;</td>")

    '        '---Closed Orders-----------------------
    '        strAnchor = GetAnchorString(strValue1, 3, False)
    '        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='15%' nowrap align=right valign='top' class='" & IIf(i = 0, "BorderTopSilver", "BorderTop") & " BorderRight questions'>&nbsp;" & strAnchor & IIf(dblT2Yvalue5 > 0, Format(dblT2Yvalue5, "##,##0;(##,###)"), "") & "</a>&nbsp;</td>")

    '    End If

    '    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr></table>")
    '    '---------------------------------Till here--------------------------------
    'End Sub
#End Region

#Region " Format Report - Quality Anaysis - 061  Summary "
    Private Sub GenerateQualitySummary(ByVal intMode As Integer)
        ' -- Format Report ----------------------------------------------
        Dim strReportHeading, strInspectionName, strColumnHeading, strPeriodName, strValue As String
        Dim i, j, k, intT1Count, intT2Count, intGroup3Count As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3 As String
        Dim strAnchorDetail, strGroupString As String
        Dim dblTotal(), dblT2Total(), dblT1Total(), dblGTotal(), dblT0Total As Double
        Dim blnGroup1Printed, blnGroup2Printed As Boolean
        Dim drCol() As DataRow

        '--- Make Column Heading ---------------------------------------
        strColumnHeading = "" : strValue = "" : strReportHeading = "" : strInspectionName = ""
        If Trim(strXCaption(0)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(2))
        '------------------------------------------------------------------

        strInspectionName = "" : strPeriodName = ""


        '' Column Type
        'If Val(arrParamString(26)) > 0 Then
        '    strValue = IIf(Val(arrParamString(26)) = 1, "Total", IIf(Val(arrParamString(26)) = 2, "Accepted", IIf(Val(arrParamString(26)) = 3, "Rejected", IIf(Val(arrParamString(26)) = 4, "Rejected", ""))))
        'End If


        '' Period Caption
        'If Val(arrParamString(24)) = 3 Then   'Week
        '    strPeriodName &= " For Week "
        'ElseIf Val(arrParamString(24)) = 1 Then  'Month
        '    strPeriodName &= " For Month "
        'Else
        '    strPeriodName &= " For Fortnight "
        'End If

        strReportHeading = " Purchase Order " & strValue & " - " & strColumnHeading & "," & strPeriodName

        If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then

            '---------Row1-----------------------
            strValue = strReportHeading & vbTab
            MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

            '---------Row2-----------------------
            strValue = " For the Period " & Format(MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(2), MISReportFx.DateFormat), "dd-MMMM-yyyy") & " to " & Format(MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(3), MISReportFx.DateFormat), "dd-MMMM-yyyy")
            MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

            '---------Row3-----------------------
            strValue = strColumnHeading & vbTab & vbTab
            For i = 0 To dtCol.Rows.Count
                If i < dtCol.Rows.Count Then
                    strValue &= vbTab & dtCol.Rows(i).Item("yCaption")
                Else
                    strValue &= vbTab & "Total"
                End If
            Next
            MISReportFx.PutValue(intMode, strValue)
        Else
            MISReportFx.PutValue(intMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
            '---------Row 1-------------------------
            MISReportFx.PutValue(intMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='" & Format(dtCol.Rows.Count + 4, "0") & "' align=left  class='questions'>" & Trim(strReportHeading) & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

            '---------Row 2-------------------------
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")

            strValue = " For the Period " & Format(MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(2), MISReportFx.DateFormat), "dd-MMMM-yyyy") & " to " & Format(MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(3), MISReportFx.DateFormat), "dd-MMMM-yyyy")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' align=left  class='questions'>" & Trim(strValue) & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=Right nowrap colspan='" & Format(dtCol.Rows.Count, "0") + 1 & "'   class='questions'>" & "As on " & System.DateTime.Now.ToString("MMMM dd,yyyy") & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")


            '---------Row 3-------------------------
            MISReportFx.PutValue(intMode, "<tr>")
            MISReportFx.PutValue(intMode, "<td colspan='3' width='40%' rowspan='2' align=center valign=middle class='silver BorderLeftSilver BorderTopSilver BorderRightWhite questions Bold'>")
            MISReportFx.PutValue(intMode, strColumnHeading & "</td>")


            MISReportFx.PutValue(intMode, "<td width='60%' colspan='" & Format(dtCol.Rows.Count + 1, "0") & "' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>" & strPeriodName & "</td>")
            MISReportFx.PutValue(intMode, "</tr>")


            ' --------Row 4 -------------------------
            MISReportFx.PutValue(intMode, "<tr>")
            For i = 0 To dtCol.Rows.Count
                MISReportFx.PutValue(intMode, "<td nowrap  align=center valign=middle class='silver BorderTopWhite " & IIf(i = dtCol.Rows.Count, "BorderRightSilver", "BorderRightWhite") & " questions Bold'>")
                If i < dtCol.Rows.Count Then
                    MISReportFx.PutValue(intMode, dtCol.Rows(i).Item("yCaption"))
                Else
                    MISReportFx.PutValue(intMode, "Total")
                End If
                MISReportFx.PutValue(intMode, "</td>")
            Next
        End If
        ' ---------------------------------------------------------------

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 And InStr("--6--8--", Val(MISReportFx.OpenMode)) < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='7' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------

        i = 0 : j = 0 : ReDim dblGTotal(dtCol.Rows.Count - 1)
        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : blnGroup1Printed = False
            intT1Count = 0 : ReDim dblT1Total(dtCol.Rows.Count - 1)

            Do While i < dtTemp.Rows.Count             ' Group 2 Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit Do
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : blnGroup2Printed = False
                intT2Count = 0 : ReDim dblT2Total(dtCol.Rows.Count - 1)
                intGroup3Count = dtTemp.Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ").Length

                While i < dtTemp.Rows.Count     ' Detail Loop
                    If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Then Exit While
                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))

                    ' ---- Get Values into Variables ------------------------------------------
                    dblT0Total = 0 : ReDim dblTotal(dtCol.Rows.Count - 1)
                    For k = 0 To dtCol.Rows.Count - 1
                        drCol = dtTemp.Select(" GroupID1 = '" & strGroupID1 & "' " _
                            & " And GroupID2 = '" & strGroupID2 & "' " _
                            & " And GroupID3 = '" & strGroupID3 & "' " _
                            & " And YValue = " & dtCol.Rows(k).Item("YValue") & " ")
                        If drCol.Length > 0 Then
                            dblTotal(k) = drCol(0).Item("YValue1")
                            dblT2Total(k) += drCol(0).Item("YValue1")
                            dblT1Total(k) += drCol(0).Item("YValue1")
                            dblGTotal(k) += drCol(0).Item("YValue1")
                            dblT0Total += drCol(0).Item("YValue1")
                        End If
                    Next
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 1 -----------------------------------------------
                    If Trim(strGroupID1) <> "" And Not blnGroup1Printed Then
                        If InStr("--6--8--", Val(intMode)) > 0 Then
                            strValue = strGroupName1 & Replace(Space(dtCol.Rows.Count + 1), Space(1), vbTab)
                            MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
                        Else
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver questions Bold'>" & Trim(strGroupName1) & "</td>")
                            For k = 1 To dtCol.Rows.Count + 1
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(k = dtCol.Rows.Count + 1, "BorderRightSilver", "BorderRight") & " BorderTopSilver questions Bold'>&nbsp;</td>")
                            Next
                            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        End If
                        blnGroup1Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 2 -----------------------------------------------
                    If Trim(strGroupID2) <> "" And Not blnGroup2Printed And intGroup3Count > 1 Then
                        If InStr("--6--8--", Val(intMode)) > 0 Then
                            strValue = vbTab & strGroupName2 & Replace(Space(dtCol.Rows.Count), Space(1), vbTab)
                            MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
                        Else
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' align='left' valign='top' class='BorderRight " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>" & Trim(strGroupName2) & "</td>")
                            For k = 1 To dtCol.Rows.Count + 1
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(k = dtCol.Rows.Count + 1, "BorderRightSilver", "BorderRight") & " " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;</td>")
                            Next
                            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        End If
                        blnGroup2Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Details ------------------------------------------------------
                    If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                        If intGroup3Count > 1 Then
                            strValue = vbTab & vbTab & IIf(Trim(dtTemp.Rows(i).Item("GroupID3")) = "", Trim(dtTemp.Rows(i).Item("GroupName2")), Trim(dtTemp.Rows(i).Item("GroupName3")))
                        Else
                            strValue = vbTab & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName2"))) _
                                & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "" Or Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", " - ") _
                                & IIf(Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName3"))) _
                                & vbTab
                        End If
                        For k = 0 To dtCol.Rows.Count - 1
                            strValue &= vbTab & Format(dblTotal(k), strValueFormat)
                        Next
                        strValue &= vbTab & Format(dblT0Total, strValueFormat)
                        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
                    Else
                        strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3)
                        strAnchorDetail = GetAnchorString(strGroupString, , intReportLevel > 2)

                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                        If intGroup3Count > 1 Then
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questions'>" & strAnchorDetail & IIf(Trim(dtTemp.Rows(i).Item("GroupID3")) = "", Trim(dtTemp.Rows(i).Item("GroupName2")), Trim(dtTemp.Rows(i).Item("GroupName3"))) & "</a>&nbsp;</td>")
                        Else
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='38%' align='left' valign='top' class='" & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchorDetail _
                                & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName2"))) _
                                & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "" Or Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", " - ") _
                                & IIf(Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName3"))) _
                                & "</a>&nbsp;</td>")
                        End If

                        For k = 0 To dtCol.Rows.Count - 1
                            strValue = "2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("fDate"), MISReportFx.DateFormat) _
                                & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("lDate"), MISReportFx.DateFormat) _
                                & "|" & strGroupString
                            strAnchorDetail = GetAnchorString(strValue)
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>&nbsp;" & strAnchorDetail & "" & IIf(dblTotal(k) > 0, Format(dblTotal(k), strValueFormat), "") & "</a></td>")
                        Next
                        strAnchorDetail = GetAnchorString(strGroupString)
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRightSilver questions'>&nbsp;" & strAnchorDetail & "" & IIf(dblT0Total > 0, Format(dblT0Total, strValueFormat), "") & "</a></td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Skip Records -------------------------------------------------------
                    Do While i < dtTemp.Rows.Count             ' Detail Loop
                        If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Or strGroupID3 <> dtTemp.Rows(i).Item("GroupID3") Then Exit Do
                        i += 1
                    Loop
                    intT2Count += 1
                    ' -------------------------------------------------------------------------
                End While       ' Detail Loop
                '' ---- Print Group 2 Footer - Totals --------------------------------------
                dblT0Total = 0
                If Trim(strGroupName2) <> "" And intT2Count > 1 Then
                    If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                        strValue = vbTab & vbTab & "Sub Total"
                        For k = 0 To dtCol.Rows.Count - 1
                            strValue &= vbTab & Format(dblT2Total(k), strValueFormat)
                            dblT0Total += dblT2Total(k)
                        Next
                        strValue &= vbTab & Format(dblT0Total, strValueFormat)
                        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
                    Else
                        strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2)
                        strAnchorDetail = GetAnchorString(strGroupString, , intReportLevel > 2)

                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchorDetail & "Sub Total</a>&nbsp;</td>")

                        For k = 0 To dtCol.Rows.Count - 1
                            strValue = "2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("fDate"), MISReportFx.DateFormat) _
                                & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("lDate"), MISReportFx.DateFormat) _
                                & "|" & strGroupString
                            strAnchorDetail = GetAnchorString(strValue)
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & strAnchorDetail & IIf(dblT2Total(k) > 0, Format(dblT2Total(k), strValueFormat), "") & "</a></td>")
                            dblT0Total += dblT2Total(k)
                        Next
                        strAnchorDetail = GetAnchorString(strGroupString)
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRightSilver questions Bold'>&nbsp;" & strAnchorDetail & IIf(dblT0Total > 0, Format(dblT0Total, strValueFormat), "") & "</a></td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                    End If
                End If
                intT1Count += 1
                ' -------------------------------------------------------------------------
            Loop       ' Group Loop
            ' ---- Print Group 1 Footer - Totals --------------------------------------
            dblT0Total = 0
            If Trim(strGroupName1) <> "" And intT1Count > 1 Then
                If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                    strValue = vbTab & vbTab & "Total"
                    For k = 0 To dtCol.Rows.Count - 1
                        strValue &= vbTab & Format(dblT1Total(k), strValueFormat)
                        dblT0Total += dblT1Total(k)
                    Next
                    strValue &= vbTab & Format(dblT0Total, strValueFormat)
                    MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
                Else
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1)
                    strAnchorDetail = GetAnchorString(strGroupString, , intReportLevel > 2)

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='38%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchorDetail & "Total</a>&nbsp;</td>")

                    For k = 0 To dtCol.Rows.Count - 1
                        strValue = "2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("fDate"), MISReportFx.DateFormat) _
                            & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("lDate"), MISReportFx.DateFormat) _
                            & "|" & strGroupString
                        strAnchorDetail = GetAnchorString(strValue)
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & strAnchorDetail & IIf(dblT1Total(k) > 0, Format(dblT1Total(k), strValueFormat), "") & "</a></td>")
                        dblT0Total += dblT1Total(k)
                    Next
                    strAnchorDetail = GetAnchorString(strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRightSilver questions Bold'>&nbsp;" & strAnchorDetail & IIf(dblT0Total > 0, Format(dblT0Total, strValueFormat), "") & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                End If
            End If
            ' -------------------------------------------------------------------------
        End While       ' Group Loop

        ' ---- Print Summary - Grand Totals ---------------------------------------
        dblT0Total = 0
        If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
            strValue = vbTab & vbTab & "Grand Total"
            For k = 0 To dtCol.Rows.Count - 1
                strValue &= vbTab & Format(dblGTotal(k), strValueFormat)
                dblT0Total += dblGTotal(k)
            Next
            strValue &= vbTab & Format(dblT0Total, strValueFormat)
            MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        Else
            strAnchorDetail = GetAnchorString("", , intReportLevel > 2)
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' width='40%' align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & strAnchorDetail & "Grand Total</a>&nbsp;</td>")
            For k = 0 To dtCol.Rows.Count - 1
                strValue = "2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("fDate"), MISReportFx.DateFormat) _
                    & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("lDate"), MISReportFx.DateFormat)
                strAnchorDetail = GetAnchorString(strValue)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>&nbsp;" & strAnchorDetail & IIf(dblGTotal(k) > 0, Format(dblGTotal(k), strValueFormat), "") & "<a/></td>")
                dblT0Total += dblGTotal(k)
            Next
            strAnchorDetail = GetAnchorString("")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>&nbsp;" & strAnchorDetail & IIf(dblT0Total > 0, Format(dblT0Total, strValueFormat), "") & "</a></td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr></table><br /><br /><br />")
        End If
        ' -------------------------------------------------------------------------

    End Sub
#End Region



#Region " Build Query "
    Public Function GenerateSampleCountV1() As String
        Dim strQuery, strView, strValue, strValue1 As String

        strValue = "" : strValue1 = "" : strColumnCaptionForValue = ""
        strView = ""
        ' ------------------------------------------------------------------

        ' -- Build Query ---------------------------------------------------
        strView = " Select DISTINCT SmplHDr.Status, SmplHDr.pRowID, " & _
            " " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, "

        strValue = " '' "
        strValue1 = " '' "
        If Trim(strXCaption(0)) <> "" Then strColumnCaptionForValue &= IIf(Trim(strColumnCaptionForValue) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strColumnCaptionForValue &= IIf(Trim(strColumnCaptionForValue) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strColumnCaptionForValue &= IIf(Trim(strColumnCaptionForValue) = "", "", ", ") & Trim(strXCaption(2))

        'strColumnCaptionForValue = IIf(Val(arrParamString(33)) = 1 Or Val(arrParamString(34)) = 1 Or Val(arrParamString(35)) = 1, " Product Category ", IIf(Val(arrParamString(33)) = 2 Or Val(arrParamString(34)) = 2 Or Val(arrParamString(35)) = 2, " Product Sub Category ", IIf(Val(arrParamString(33)) = 2 Or Val(arrParamString(34)) = 2 Or Val(arrParamString(35)) = 2, " Product ", IIf(Val(arrParamString(33)) = 2 Or Val(arrParamString(34)) = 2 Or Val(arrParamString(35)) = 2, "", ""))))

        strView &= " (" & strValue & ") As YValue," & _
               " " & strValue1 & " As YCaption " & _
               " From SampleRqstHdr SmplHDr " & _
               " Inner Join ItemMst on ItemMst.pRowID = SmplHDr.ItemID "
        strView &= strJoinON
        strView &= " Where SmplHDr.Status in (00, 50, 65, 20)  "
        '"   And SmplHDr.CatgID >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
        '"   And DateAdd(d, -1, SmplHDr.InspectionDt) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "

        strView &= strAddOnWhere
        ' ------------------------------------------------------------------

        ' =================== Build Main Queries ==================================================================
        strQuery = "" : strValue = ""

        If Val(arrParamString(26)) = 1 Then         ' Total Records
            strValue &= " SUM(1) As yValue1 "
        ElseIf Val(arrParamString(26)) = 2 Then   ' Approved /Un-Approved 
            strValue &= " SUM(Case When tbl.Status in (00, 50, 65, 20) Then 1 Else 0 End) As Yvalue1 "
        Else
            strValue &= "  SUM(1) As yValue1, SUM(Case When tbl.Status in (00) Then 1 Else 0 End) As Yvalue2,  " & _
                " SUM(Case When tbl.Status in(20) Then 1 Else 0 End) As Yvalue3,  " & _
                " SUM(Case When tbl.Status in(50) Then 1 Else 0 End) As Yvalue4, " & _
                " SUM(Case When tbl.Status in(65) Then 1 Else 0 End) As Yvalue5 "
        End If

        strQuery &= " Select tbl.YCaption, " & strValue & "," & _
                   "tbl.GroupID1, tbl.GroupName1, tbl.GroupID2, tbl.GroupName2, tbl.GroupID3, tbl.GroupName3 "
        strQuery &= "  From ( " & strView & " ) tbl " & _
            " Group by tbl.GroupID1, tbl.GroupName1, tbl.GroupID2, tbl.GroupName2, tbl.GroupID3, tbl.GroupName3, tbl.YCaption " & _
            " Order By GroupName1, GroupName2, GroupName3, YCaption "

        ' =========================================================================================================

        ' =================== Build Column Queries ================================================================
        ' Quality Analysis
        If ReportType = ReportLevel.Summary Then
            strQuery &= "           " & Chr(253) & "            " & _
                " Select tbl.YCaption,   SUM(1) As yValue1,  SUM(Case When tbl.Status in (00) Then 1 Else 0 End) As Yvalue2,  SUM(Case When tbl.Status in(20) Then 1 Else 0 End) As Yvalue3, " & _
                " SUM(Case When tbl.Status in(50) Then 1 Else 0 End) As Yvalue4, SUM(Case When tbl.Status in(65) Then 1 Else 0 End) As Yvalue5 " & _
                " From ( " & strView & " ) tbl " & _
                "       Group by tbl.YValue, tbl.YCaption " & _
                " Order By YValue, YCaption "

        End If
        ' =========================================================================================================
        Return strQuery
    End Function
    Public Function GenerateSampleCount() As String
        Dim strQuery, strValue, strCurrJoin As String
        Dim i As Integer

        strValue = ""

        ' -- If Cell Data is Value -----------------------------------------
        strValueFormat = "##,##0.00;(##,###.00)"
        If Val(arrParamString(30)) = 2 Then         ' Local
            strRepCurrSymbol = Trim(MISReportFx.CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name))
        Else                                        ' Forex
            strRepCurrSymbol = Trim(MISReportFx.CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name))
        End If
        strColumnCaptionForValue &= "Amount in " & strRepCurrSymbol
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
        strCurrJoin = " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(##CURRENCY_ID##,'') " & _
            " 	And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
            " 			Where gdCurr1.GenRowID = gdCurr.GenRowID " & _
            "               And " & IIf(Val(arrParamString(30)) = 2, "gdCurr.ConvINR", "gdCurr.ConvUS") & " > 0 " & _
            "               And gdCurr1.ConvDate <= ##CURRENCY_DATE## " & _
            "           Order by ConvDate Desc) "
        ' ------------------------------------------------------------------

        ' -- Build Query ---------------------------------------------------
        strQuery = " Select " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, "

        strQuery &= " Count(*) As SampleCount, 0 As SampleCost, " & _
            " SampleOpenCount = Sum(Case when Convert(int,SR.Status) = 0 Then 1 Else 0 END), " & _
            " SampleArchivedCount = Sum(Case when Convert(int,SR.Status) = 50 Then 1 Else 0 END), " & _
            " SampleApprovedCount = Sum(Case when Convert(int,SR.Status) = 20 Then 1 Else 0 END),  " & _
            " SampleCancelCount = Sum(Case when Convert(int,SR.Status) = 65 Then 1 Else 0 END)  " & _
            " From SampleRqstHdr SR " & _
            " /* Inner Join ItemMst on ItemMst.pRowID = SR.ItemID " & _
            " " & Replace(Replace(strCurrJoin, "##CURRENCY_ID##", "SR.CurrencyID"), "##CURRENCY_DATE##", "SR.RqstDt") & " " & _
            " Left Join (SELECT Distinct SmplTnA.SRID FROM SmplTnA " & _
            " 		Where SmplTnA.ActivityID = '" & Trim(arrParamString(25)) & "' AND SmplTnA.ActualDt IS NOT NULL) sm on sm.SRID = SR.pRowID " & _
            " Left Join (SELECT POHdr.CustomerID, POHdr.VendorID, POHdr.DeptID, POItemHdr.ItemID, " & _
            " 		        Sum(POItemHdr.Qty*POItemHdr.Price*" & strYValueDivisor & ") As POValue " & _
            " 		     FROM POItemHdr " & _
            " 		        Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
            " 		        " & Replace(Replace(strCurrJoin, "##CURRENCY_ID##", "POHdr.CurrencyID"), "##CURRENCY_DATE##", "ISNULL(POHdr.BuyerPODt,ISNULL(POHdr.ReciptDate,POHdr.recDt))") & " " & _
            " 		    Where POItemHdr.ItemID IS NOT NULL " & _
            " 		    Group by POHdr.CustomerID, POHdr.VendorID, POHdr.DeptID, POItemHdr.ItemID) PO " & _
            " 	    on PO.ItemID = SR.ItemID And PO.CustomerID = SR.CustomerID And PO.VendorID = SR.VendorID " & _
            " 		        And ISNULL(PO.DeptID,'NULL') = ISNULL(SR.CustDeptID,'NULL') */ " & _
            " " & strJoinON & " " & _
            " Where 1=1 /* " & strAddOnWhere & " " & _
            " And SR.pRowID in (Select Top 1 s1.pRowID From SampleRqstHdr s1 " & _
            "               Where s1.CustomerID = SR.CustomerID And s1.VendorID = SR.VendorID " & _
            "               And s1.ItemID = SR.ItemID And ISNULL(s1.ColorID,'') = ISNULL(SR.ColorID,'') " & _
            "               Order by s1.Status Asc, s1.pRowID Desc ) */ "

        ' -- Group by --------------------------------------------
        strValue = ""
        For i = 0 To 2
            If Trim(strXValueIDs(i)) <> "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & Trim(strXValueIDs(i))
            If Trim(strXValue(i)) <> "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & Trim(strXValue(i))
        Next
        If Trim(strValue) <> "" Then strQuery &= " Group by " & strValue & " "

        strQuery &= "  Order by GroupName1, GroupName2, GroupName3 "
        ' ------------------------------------------------------------------
        Return strQuery
    End Function
    Private Function GetAdditionalCriteria() As String
        Dim strSelQry As String

        strSelQry = ""

        ' -- Selection Criteria --------------------------------------------
        ' Customer; Vendor; Location; Vendor Zone
        If Trim(arrParamString(81)) <> "" Then strSelQry &= " And SmplHDr.SourceID  " & IIf(InStr(Trim(LCase(arrParamString(81))), "null") > 0, " is null ", "in(" & Trim(arrParamString(81)) & ")")

        '' Product Category
        If Trim(arrParamString(82)) <> "" Then strSelQry &= " And SmplHDr.CatgID " & IIf(InStr(Trim(LCase(arrParamString(82))), "null") > 0, " is null ", "in(" & Trim(arrParamString(82)) & ") ")

        '' Product Sub - Category
        If Trim(arrParamString(83)) <> "" Then strSelQry &= " And SmplHDr.SubCatgID " & IIf(InStr(Trim(LCase(arrParamString(83))), "null") > 0, " is null ", "in(" & Trim(arrParamString(83)) & ") ")

        '' Product
        If Trim(arrParamString(84)) <> "" Then strSelQry &= " And SmplHDr.ProdID " & IIf(InStr(Trim(LCase(arrParamString(84))), "null") > 0, " is null ", "in(" & Trim(arrParamString(84)) & ") ")


        Return strSelQry
    End Function
    Private Function GetInnerMostView() As String
        Dim strQuery, strValue As String
        strQuery = "" : strValue = ""

        '---------PO Count/SKU Count---------------------
        strValue = IIf(arrParamString(27) = 1, "Hdr.pRowId", "PO.pRowID")
        '------------------------------------------------
        ''Trim(Mid(arrParamString(25), 5, 10))
        strQuery = ""
        If Val(arrParamString(26)) < 2 Then
            strQuery &= " Select " & Trim(strValue) & " as pRowID ," & _
                " Min(POTna.Estimateddt) As Date,1 as yValue1,0 as yValue2,0 As yValue3 " & _
                " From POHdr PO " & _
                " Inner join  POItemHdr Hdr  on hdr.POID=PO.pRowID " & _
                " Inner Join POItemDtl Dtl on Dtl.POItemHdrID = Hdr.pRowID " & _
                " Inner Join GenMst gActivity On gActivity.GenID = '045' And gActivity.LocID='SYS'  " & _
                " Inner Join POTnA on POTnA.POItemDtlRowID = Dtl.pRowID And POTnA.ActivityID =gActivity.pGenRowID " & _
                " And POTna.ActualDt is null " & _
                " Where 1 = 1  " & _
                "   And Dtl.OrderQty > ISNULL((Select Sum(Case " & _
                "                   When AnyQRHdr.Status in ('00','10','30') Then AnyQRPO.OrderQty " & _
                "                   When AnyQRHdr.Status in ('40','45','50') Then AnyQRItem.AcceptedQty " & _
                "                   Else AnyQRItem.AvailableQty " & _
                "               End) " & _
                "           From QRPOItemDtl AnyQRItem " & _
                "           Inner Join QRFeedbackHdr AnyQRHdr on AnyQRHdr.pRowID = AnyQRItem.QRHdrID " & _
                "               And AnyQRHdr.ActivityID = POTnA.ActivityID " & _
                "               And AnyQRHdr.Status in ('00','10','30','40','45','50') " & _
                "           Inner Join POItemDtl AnyQRPO on AnyQRPO.pRowID = AnyQRItem.POItemDtlRowID " & _
                "           Where AnyQRItem.POItemDtlRowID = Dtl.pRowID),0) " & _
                " And POTnA.ActivityID='" & Trim(Mid(arrParamString(25), 5, 10)) & "' " & _
                " And Convert(int,PO.Status) < 50 And Hdr.Status < 50 " & _
                " Group by " & strValue & " "
        End If

        If Val(arrParamString(26)) <> 1 Then
            strQuery &= IIf(Trim(strQuery) <> "", " UNION ", "")

            strQuery &= " Select " & Trim(strValue) & " As pRowID ,QrHdr.InspectionDt As Date,  0 as Yvalue1, " & _
                " Yvalue2=Case when QrHdr.InspectionDt > getdate() then 1 else 0 End , " & _
                " Yvalue3=Case when QrHdr.InspectionDt > getdate() then 0 else 1 End  " & _
                "	From QRFeedbackhdr  QrHdr   " & _
                "	Inner Join QRPOItemDtl QRItem on QRItem.QRHdrID = QRHdr.pRowID    Inner Join POItemDtl Dtl on Dtl.pRowID = QRItem.POItemDtlRowID    " & _
                "	Inner Join POItemHdr Hdr on Hdr.pRowID = Dtl.POItemhdrID    " & _
                "	Inner Join POHdr PO on PO.pRowID = Hdr.POID  	 " & _
                "	And QRHdr.Status in ('00','10','30')  And QRHdr.ActivityID = '" & Trim(Mid(arrParamString(25), 5, 10)) & "'     " & _
                " Where  1 =  1 " & _
                "	Group by " & Trim(strValue) & "  ,QrHdr.InspectionDt "
            'If ReportType = ReportLevel.Summary Then
            '    strQuery &= " And Date >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
            '    " And DateAdd(d, -1, Date) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
            'End If

        End If

        Return strQuery
    End Function
#End Region

#Region " Support Functions "
    Private Function SetRowData() As String
        Dim strSRJoinON As String
        Dim colXValue As Collection

        strSRJoinON = ""
        ' -- Check for duplicacy -------------------------------------------
        If Val(arrParamString(29)) = Val(arrParamString(34)) Or Val(arrParamString(29)) = Val(arrParamString(33)) Then arrParamString(29) = 0
        If Val(arrParamString(34)) = Val(arrParamString(33)) Then arrParamString(34) = 0
        ' ------------------------------------------------------------------

        ' -- Shift None Value ----------------------------------------------
        strXValueIdx(2) = Val(arrParamString(29))     ' 14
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
        colXValue = MISReportFx.GetXValueSampleCount(Val(strXValueIdx(0)), Val(strXValueIdx(1)), Val(strXValueIdx(2)), 0)
        strXCaption(0) = Trim(colXValue.Item("XValueCaption"))
        strXValue(0) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(0) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(0) = MISReportFx.GetXValueMapping(Val(strXValueIdx(0)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 2 ----------------------------------------------
        colXValue = MISReportFx.GetXValueSampleCount(Val(strXValueIdx(1)), Val(strXValueIdx(0)), Val(strXValueIdx(2)), 1)
        strXCaption(1) = Trim(colXValue.Item("XValueCaption"))
        strXValue(1) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(1) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(1) = MISReportFx.GetXValueMapping(Val(strXValueIdx(1)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 3 ----------------------------------------------
        colXValue = MISReportFx.GetXValueSampleCount(Val(strXValueIdx(2)), Val(strXValueIdx(0)), Val(strXValueIdx(1)), 2)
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
            ' -- Count Range --------------------------------------------------
            strValue = ""
            If MISReportFx.RepID = "MIS061" Then
                If Val(arrParamString(27)) = 1 Then       ' Count On
                    strValue &= "SKU"
                Else
                    strValue &= "PO"
                End If
                strSelCriteria &= IIf(Trim(strSelCriteria) = "", "", "; ") & "Count on : " & strValue
            End If

            ' ------------------------------------------------------------------

            ' --  Activity -----------------------------------------------------
            strValue = ""
            strSelCriteria &= IIf(Trim(strSelCriteria) = "", "", "; ") & "Activity : " & strValue
            ' ------------------------------------------------------------------

            ' --- Period Range---------------------------------------------
            If Val(arrParamString(24)) = 3 Then 'Weekly
                strValue = " Week"
            ElseIf Val(arrParamString(24)) = 1 Then 'Monthly
                strValue = "Month"
            Else                                     'Fortnight       

            End If
            strSelCriteria &= IIf(Trim(strSelCriteria) = "", "", "; ") & "Period : " & strValue
            ' -------------------------------------------------------------
        End If
        ' --------------------------------------------------------------
        If blnHTML Then
            strSelCriteria = "<p class='question'>" & strSelCriteria & "</p>"
        End If

        Return strSelCriteria
    End Function
    Private Function GetAnchorString(ByVal ReplaceStringValue As String, Optional ByVal Column As Integer = 0, Optional ByVal Detail As Boolean = True)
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
        ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|")

        '--  Check For Column type----------
        If Column > 0 Then
            ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") & "26~" & Column
        End If

        '--   Make String for Next Level--------------
        ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") & _
                        "24~|26~" & IIf(Val(arrParamString(26)) = 1, 30, IIf(Val(arrParamString(26)) = 2, 50, IIf(Val(arrParamString(26)) = 3, 60, 40))) & "|27~"

        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & IIf(Detail, "7", "0") & Chr(34) & ", " _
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
