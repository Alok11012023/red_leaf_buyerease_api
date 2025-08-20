Imports Microsoft.VisualBasic
Imports System.Web.mail
Imports System.Web
Imports System.Web.Configuration

Public Class SampleAnalysis
    Private MISReportFx As MISReports
    Private ds As DataSet
    Private dtTemp, dtCol As DataTable

    Private arrParamString(), arrParamText(), arrMoreParamInfo(), strXCaption(2), strXValue(2), strXValueIDs(2), strXValueIdx(2), strXValueSelIdx(2), strRowDataString As String
    Private strJoinON, strYValueDivisor, strAddOnWhere, strSpecialSelCriteria As String
    Private strColumnCaptionForValue, strRepCurrSymbol, strValueFormat As String
    Private strPOStringText, strPOString As String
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
        strYValueDivisor = "1"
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
        strQry = GenerateSampleThroughPutQuery()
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
        ReportGenerateSampleThroughtPut(MISReportFx.OpenMode)
        ' ---------------------------------------------------------------

        ' -- Build Selection Criteria String -------------------------------
        strValue = BuildSelectionCriteriaMIS()
        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        ' ------------------------------------------------------------------

    End Sub

#Region " Format Report - Sample Throughput  "
    Private Sub ReportGenerateSampleThroughtput(ByVal intMode As Integer)
        Dim i, j, k, intT1Count, intT2Count, intGroup3Count As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, _
            strValue, strDrillAnchor, strAnchor, strGroupString As String
        Dim blnGroup1Printed, blnGroup2Printed As Boolean

        Dim dblValue As Double
        Dim intAllCount, intPendingCount, intRejectedCount, intActivityCount, intPOCount As Integer
        Dim dblAllCost, dblPOValue As Double

        Dim intT2AllCount, intT2PendingCount, intT2RejectedCount, intT2ActivityCount, intT2POCount As Integer
        Dim dblT2AllCost, dblT2POValue As Double

        Dim intT1AllCount, intT1PendingCount, intT1RejectedCount, intT1ActivityCount, intT1POCount As Integer
        Dim dblT1AllCost, dblT1POValue As Double

        Dim intGAllCount, intGPendingCount, intGRejectedCount, intGActivityCount, intGPOCount As Integer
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
        intGAllCount = 0 : dblGAllCost = 0 : intGPendingCount = 0 : intGRejectedCount = 0 : intGActivityCount = 0 : intGPOCount = 0 : dblGPOValue = 0
        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : blnGroup1Printed = False
            intT1Count = 0
            intT1AllCount = 0 : dblT1AllCost = 0 : intT1PendingCount = 0 : intT1RejectedCount = 0 : intT1ActivityCount = 0 : intT1POCount = 0 : dblT1POValue = 0

            Do While i < dtTemp.Rows.Count             ' Group 2 Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit Do
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : blnGroup2Printed = False
                intT2Count = 0
                intT2AllCount = 0 : dblT2AllCost = 0 : intT2PendingCount = 0 : intT2RejectedCount = 0 : intT2ActivityCount = 0 : intT2POCount = 0 : dblT2POValue = 0
                intGroup3Count = dtTemp.Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ").Length

                While i < dtTemp.Rows.Count     ' Detail Loop
                    If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Then Exit While
                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))

                    ' ---- Get Values into Variables ------------------------------------------
                    intAllCount = dtTemp.Rows(i).Item("SampleCount")
                    dblAllCost = dtTemp.Rows(i).Item("SampleCost")
                    intPendingCount = dtTemp.Rows(i).Item("SamplePendingCount")
                    intRejectedCount = dtTemp.Rows(i).Item("SampleRejectCount")
                    intActivityCount = dtTemp.Rows(i).Item("SampleMilestoneCount")
                    intPOCount = dtTemp.Rows(i).Item("SamplePOCount")
                    dblPOValue = dtTemp.Rows(i).Item("SamplePOCost")

                    intT2AllCount += intAllCount : dblT2AllCost += dblAllCost : intT2PendingCount += intPendingCount
                    intT2RejectedCount += intRejectedCount : intT2ActivityCount += intActivityCount
                    intT2POCount += intPOCount : dblT2POValue += dblPOValue

                    intT1AllCount += intAllCount : dblT1AllCost += dblAllCost : intT1PendingCount += intPendingCount
                    intT1RejectedCount += intRejectedCount : intT1ActivityCount += intActivityCount
                    intT1POCount += intPOCount : dblT1POValue += dblPOValue

                    intGAllCount += intAllCount : dblGAllCost += dblAllCost : intGPendingCount += intPendingCount
                    intGRejectedCount += intRejectedCount : intGActivityCount += intActivityCount
                    intGPOCount += intPOCount : dblGPOValue += dblPOValue
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 1 -----------------------------------------------
                    If Trim(strGroupID1) <> "" And Not blnGroup1Printed Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver questions Bold'>" & Trim(strGroupName1) & "</td>")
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
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' align='left' valign='top' class='BorderRight " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>" & Trim(strGroupName2) & "</td>")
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
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                        strValue = IIf(Trim(dtTemp.Rows(i).Item("GroupID3")) = "", Trim(dtTemp.Rows(i).Item("GroupName2")), Trim(dtTemp.Rows(i).Item("GroupName3")))
                        If Trim(strValue) = "" Then strValue = Trim(dtTemp.Rows(i).Item("GroupName3"))
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='26%' align='left' valign='top' class='BorderTop BorderRight questions'>" & strDrillAnchor & strValue & "</a>&nbsp;</td>")
                    Else
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions'>&nbsp;&nbsp;&nbsp;</td>")

                        strValue = IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName2"))) _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "" Or Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", " - ") _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName3")))
                        If Trim(strValue) = "" Then strValue = Trim(dtTemp.Rows(i).Item("GroupName3"))
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='28%' align='left' valign='top' class='" & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" _
                            & strDrillAnchor & strValue & "</a>&nbsp;</td>")
                    End If

                    ' All Samples Received - Count & Cost
                    strAnchor = GetAnchorStringMIS022SamplePeriodic("21~1|30~11|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>&nbsp;" & strAnchor & IIf(intAllCount > 0, Format(intAllCount, "##,##0"), "") & "</a></td>")
                    strAnchor = GetAnchorStringMIS022SamplePeriodic("21~1|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>&nbsp;" & strAnchor & IIf(dblAllCost > 0, Format(dblAllCost, "##,##0.00"), "") & "</a></td>")

                    ' Pending Sample Count
                    strAnchor = GetAnchorStringMIS022SamplePeriodic("21~2|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>&nbsp;" & strAnchor & IIf(intPendingCount > 0, Format(intPendingCount, "##,##0"), "") & "</a></td>")

                    ' Samples having Milestone Activity Done - Count
                    strAnchor = GetAnchorStringMIS022SamplePeriodic("21~3|26~" & Trim(arrParamString(25)) & "|30~11|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>&nbsp;" & strAnchor & IIf(intActivityCount > 0, Format(intActivityCount, "##,##0"), "") & "</a></td>")

                    ' Sample Rejected Count
                    strAnchor = GetAnchorStringMIS022SamplePeriodic("21~4|30~11|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRightSilver questions'>&nbsp;" & strAnchor & IIf(intRejectedCount > 0, Format(intRejectedCount, "##,##0"), "") & "</a></td>")

                    ' Convert To Order Cost And Count
                    strAnchor = GetAnchorString088POPeriodic("21~0|30~6|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>&nbsp;" & strAnchor & IIf(intPOCount > 0, Format(intPOCount, "##,##0"), "") & "</a></td>")
                    strAnchor = GetAnchorString088POPeriodic("21~0|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRightSilver questions'>&nbsp;" & strAnchor & IIf(dblPOValue > 0, Format(dblPOValue, "##,##0.00"), "") & "</a></td>")

                    ' Sample Versus Order - Count Throughput %age
                    dblValue = 0
                    If intAllCount > 0 Then dblValue = System.Math.Round((intPOCount * 100) / intAllCount, 2)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>&nbsp;" & IIf(dblValue > 0, Format(dblValue, "##,##0.00") & "%", "") & "</td>")

                    ' Sample Versus Order - Cost Throughput %age
                    dblValue = 0
                    If intAllCount > 0 Then dblValue = System.Math.Round((dblAllCost * 100) / dblPOValue, 2)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRightSilver questions'>&nbsp;" & IIf(dblValue > 0, Format(dblValue, "##,##0.00") & "%", "") & "</td>")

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

                    ' All Samples Received - Count & Cost
                    strAnchor = GetAnchorStringMIS022SamplePeriodic("21~1|30~11|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & strAnchor & IIf(intT2AllCount > 0, Format(intT2AllCount, "##,##0"), "") & "</a></td>")
                    strAnchor = GetAnchorStringMIS022SamplePeriodic("21~1|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & strAnchor & IIf(dblT2AllCost > 0, Format(dblT2AllCost, "##,##0.00"), "") & "</a></td>")

                    ' Pending Sample Count
                    strAnchor = GetAnchorStringMIS022SamplePeriodic("21~2|30~11|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & strAnchor & IIf(intT2PendingCount > 0, Format(intT2PendingCount, "##,##0"), "") & "</a></td>")

                    ' Samples having Milestone Activity Done - Count
                    strAnchor = GetAnchorStringMIS022SamplePeriodic("21~3|26~" & Trim(arrParamString(25)) & "|30~11|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & strAnchor & IIf(intT2ActivityCount > 0, Format(intT2ActivityCount, "##,##0"), "") & "</a></td>")

                    ' Sample Rejected Count
                    strAnchor = GetAnchorStringMIS022SamplePeriodic("21~4|30~11|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRightSilver questions Bold'>&nbsp;" & strAnchor & IIf(intT2RejectedCount > 0, Format(intT2RejectedCount, "##,##0"), "") & "</a></td>")

                    ' Convert To Order Cost And Count
                    strAnchor = GetAnchorString088POPeriodic("21~0|30~6|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & strAnchor & IIf(intPOCount > 0, Format(intT2POCount, "##,##0"), "") & "</a></td>")
                    strAnchor = GetAnchorString088POPeriodic("21~0|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRightSilver questions Bold'>&nbsp;" & strAnchor & IIf(dblPOValue > 0, Format(dblT2POValue, "##,##0.00"), "") & "</a></td>")

                    ' Sample Versus Order - Count Throughput %age
                    dblValue = 0
                    If intAllCount > 0 Then dblValue = System.Math.Round((intT2POCount * 100) / intT2AllCount, 2)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & IIf(dblValue > 0, Format(dblValue, "##,##0.00") & "%", "") & "</td>")

                    ' Sample Versus Order - Cost Throughput %age
                    dblValue = 0
                    If intAllCount > 0 Then dblValue = System.Math.Round((dblT2AllCost * 100) / dblT2POValue, 2)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRightSilver questions Bold'>&nbsp;" & IIf(dblValue > 0, Format(dblValue, "##,##0.00") & "%", "") & "</td>")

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
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='28%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strDrillAnchor & "Total</a>&nbsp;</td>")

                ' All Samples Received - Count & Cost
                strAnchor = GetAnchorStringMIS022SamplePeriodic("21~1|30~11|" & strGroupString)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & strAnchor & IIf(intT1AllCount > 0, Format(intT1AllCount, "##,##0"), "") & "</a></td>")
                strAnchor = GetAnchorStringMIS022SamplePeriodic("21~1|" & strGroupString)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & strAnchor & IIf(dblT1AllCost > 0, Format(dblT1AllCost, "##,##0.00"), "") & "</a></td>")

                ' Pending Sample Count
                strAnchor = GetAnchorStringMIS022SamplePeriodic("21~2|30~11|" & strGroupString)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & strAnchor & IIf(intT1PendingCount > 0, Format(intT1PendingCount, "##,##0"), "") & "</a></td>")

                ' Samples having Milestone Activity Done - Count
                strAnchor = GetAnchorStringMIS022SamplePeriodic("21~3|26~" & Trim(arrParamString(25)) & "|30~11|" & strGroupString)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & strAnchor & IIf(intT1ActivityCount > 0, Format(intT1ActivityCount, "##,##0"), "") & "</a></td>")

                ' Sample Rejected Count
                strAnchor = GetAnchorStringMIS022SamplePeriodic("21~4|30~11|" & strGroupString)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRightSilver questions Bold'>&nbsp;" & strAnchor & IIf(intT1RejectedCount > 0, Format(intT1RejectedCount, "##,##0"), "") & "</a></td>")

                ' Convert To Order Cost And Count
                strAnchor = GetAnchorString088POPeriodic("21~0|30~6|" & strGroupString)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & strAnchor & IIf(intPOCount > 0, Format(intT1POCount, "##,##0"), "") & "</a></td>")
                strAnchor = GetAnchorString088POPeriodic("21~0|" & strGroupString)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRightSilver questions Bold'>&nbsp;" & strAnchor & IIf(dblPOValue > 0, Format(dblT1POValue, "##,##0.00"), "") & "</a></td>")

                ' Sample Versus Order - Count Throughput %age
                dblValue = 0
                If intAllCount > 0 Then dblValue = System.Math.Round((intT1POCount * 100) / intT1AllCount, 2)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & IIf(dblValue > 0, Format(dblValue, "##,##0.00") & "%", "") & "</td>")

                ' Sample Versus Order - Cost Throughput %age
                dblValue = 0
                If intAllCount > 0 Then dblValue = System.Math.Round((dblT1AllCost * 100) / dblT1POValue, 2)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRightSilver questions Bold'>&nbsp;" & IIf(dblValue > 0, Format(dblValue, "##,##0.00") & "%", "") & "</td>")

                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            End If
            ' -------------------------------------------------------------------------
        End While       ' Group Loop

        ' ---- Print Summary - Grand Totals ---------------------------------------
        strDrillAnchor = GetAnchorString022("")

        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' width='30%' align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & strDrillAnchor & "Grand Total</a>&nbsp;</td>")

        ' All Samples Received - Count & Cost
        strAnchor = GetAnchorStringMIS022SamplePeriodic("21~1|30~11")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>&nbsp;" & strAnchor & IIf(intGAllCount > 0, Format(intGAllCount, "##,##0"), "") & "</a></td>")
        strAnchor = GetAnchorStringMIS022SamplePeriodic("21~1")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>&nbsp;" & strAnchor & IIf(dblGAllCost > 0, Format(dblGAllCost, "##,##0.00"), "") & "</a></td>")

        ' Pending Sample Count
        strAnchor = GetAnchorStringMIS022SamplePeriodic("21~2|30~11")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>&nbsp;" & strAnchor & IIf(intGPendingCount > 0, Format(intGPendingCount, "##,##0"), "") & "</a></td>")

        ' Samples having Milestone Activity Done - Count
        strAnchor = GetAnchorStringMIS022SamplePeriodic("21~3|26~" & Trim(arrParamString(25)) & "|30~11")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>&nbsp;" & strAnchor & IIf(intGActivityCount > 0, Format(intGActivityCount, "##,##0"), "") & "</a></td>")

        ' Sample Rejected Count
        strAnchor = GetAnchorStringMIS022SamplePeriodic("21~4|30~11")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>&nbsp;" & strAnchor & IIf(intGRejectedCount > 0, Format(intGRejectedCount, "##,##0"), "") & "</a></td>")

        ' Convert To Order Cost And Count
        strAnchor = GetAnchorString088POPeriodic("21~0|30~6")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>&nbsp;" & strAnchor & IIf(intPOCount > 0, Format(intGPOCount, "##,##0"), "") & "</a></td>")
        strAnchor = GetAnchorString088POPeriodic("21~0")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver  BorderRightSilver questions Bold'>&nbsp;" & strAnchor & IIf(dblPOValue > 0, Format(dblGPOValue, "##,##0.00"), "") & "</a></td>")

        ' Sample Versus Order - Count Throughput %age
        dblValue = 0
        If intAllCount > 0 Then dblValue = System.Math.Round((intGPOCount * 100) / intGAllCount, 2)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>&nbsp;" & IIf(dblValue > 0, Format(dblValue, "##,##0.00") & "%", "") & "</td>")

        ' Sample Versus Order - Cost Throughput %age
        dblValue = 0
        If intAllCount > 0 Then dblValue = System.Math.Round((dblGAllCost * 100) / dblGPOValue, 2)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver  BorderRightSilver questions Bold'>&nbsp;" & IIf(dblValue > 0, Format(dblValue, "##,##0.00") & "%", "") & "</td>")

        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        ' -------------------------------------------------------------------------
        MISReportFx.PutValue(MISReportFx.OpenMode, "</table><br /><br /><br />")

    End Sub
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
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td width='30%' colspan='3' rowspan='2' align=center valign=middle class='silver BorderLeftSilver BorderTopSilver BorderRightWhite questions Bold'>" & strColumnHeading & "</td>")
        MISReportFx.PutValue(intMode, "<td width='20%' colspan='2' align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Samples Received</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' rowspan='2' align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Pending Samples</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' rowspan='2' align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>" & Trim(strActivityName) & "</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' rowspan='2' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Samples Rejected</td>")
        MISReportFx.PutValue(intMode, "<td width='20%' colspan='2' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Orders Received</td>")
        MISReportFx.PutValue(intMode, "<td width='20%' colspan='2' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Throughput</td>")
        MISReportFx.PutValue(intMode, "</tr>")

        ' Row 2
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questions Bold'>Count</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questions Bold'>Cost</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questions Bold'>Count</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopWhite BorderRightSilver questions Bold'>Value</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questions Bold'>No. of Samples Received / No. of Orders</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopWhite BorderRightSilver questions Bold'>Sampling Cost / Order Value</td>")
        MISReportFx.PutValue(intMode, "</tr>")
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
    'Private Function InitXValueMappingPurchaseOrder() As Collection
    '    Dim mCol As New Collection
    '    mCol.Add("81", "ROWDATA1")              ' Customer
    '    mCol.Add("84", "ROWDATA2")              ' Customer Department
    '    mCol.Add("83", "ROWDATA3")              ' Buyer
    '    mCol.Add("85", "ROWDATA6")              ' Customer Country
    '    mCol.Add("82", "ROWDATA11")             ' Vendor
    '    mCol.Add("86", "ROWDATA12")             ' Vendor Contact
    '    mCol.Add("88", "ROWDATA16")             ' Vendor Zone
    '    mCol.Add("92", "ROWDATA21")             ' Team
    '    mCol.Add("92", "ROWDATA22")             ' Co-ordinator
    '    mCol.Add("93", "ROWDATA23")             ' MR
    '    mCol.Add("94", "ROWDATA24")             ' QR
    '    mCol.Add("95", "ROWDATA25")             ' LR
    '    mCol.Add("96", "ROWDATA26")             ' QPA
    '    mCol.Add("97", "ROWDATA31")             ' Season
    '    mCol.Add("99", "ROWDATA32")             ' Price Term
    '    mCol.Add("100", "ROWDATA33")            ' Payment Term
    '    mCol.Add("101", "ROWDATA34")            ' Shipment Terms
    '    mCol.Add("89", "ROWDATA36")             ' Product Category
    '    mCol.Add("90", "ROWDATA37")             ' Product Sub-Category
    '    mCol.Add("91", "ROWDATA38")             ' Product
    '    mCol.Add("107", "ROWDATA41")            ' Ship Via
    '    mCol.Add("108", "ROWDATA42")            ' Port Of Loading
    '    mCol.Add("109", "ROWDATA43")            ' Port Of Discharge
    '    mCol.Add("102", "ROWDATA51")            ' Base Material Category
    '    mCol.Add("103", "ROWDATA52")            ' Base Material
    '    mCol.Add("104", "ROWDATA53")            ' Production Route
    '    mCol.Add("105", "ROWDATA54")            ' Composition
    '    mCol.Add("106", "ROWDATA55")            ' Quota Category
    '    mCol.Add("25", "ROWDATA56")             ' Order Type
    '    mCol.Add("29", "ROWDATA57")             ' PO Level
    '    mCol.Add("28", "ROWDATA58")             ' Color Code
    '    Return mCol
    'End Function
    Private Function GetNewIndex(ByVal intGroupIndex As Integer) As Integer
        Select Case intGroupIndex
            Case 81 'Customer
                intGroupIndex = 81
            Case 82
                'Vendor
                intGroupIndex = 82
            Case 83
                'Buyer
                intGroupIndex = 83
            Case 84
                'Department
                intGroupIndex = 84
            Case 85
                'Customer Country
                intGroupIndex = 85
            Case 86
                'Vendor Contact
                intGroupIndex = 86
            Case 87
                'Vendor Country
                intGroupIndex = 87
            Case 88
                'Product Category
                intGroupIndex = 89
            Case 89
                'Product 
                intGroupIndex = 91
            Case 90
                'Team
                intGroupIndex = 92
            Case 91
                'MR
                intGroupIndex = 93
            Case 92
                'QR
                intGroupIndex = 94
            Case 93
                'LR
                intGroupIndex = 95
            Case 94
                'QPA
                intGroupIndex = 96
            Case 95
                'SEASON
                intGroupIndex = 97
            Case 96
                'Currency
                intGroupIndex = 98
            Case 97
                'Price term
                intGroupIndex = 99

        End Select
        Return intGroupIndex

    End Function
#End Region

#Region " Build Query "
    Public Function GenerateSampleThroughputQuery() As String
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

        strQuery &= " Count(*) As SampleCount, SUM(SR.SmplCost * " & strYValueDivisor & ") As SampleCost, " & _
            " SampleRejectCount = Sum(Case when Convert(int,SR.Status) = 50 Then 1 Else 0 END), " & _
            " SamplePendingCount = Sum(Case when Convert(int,SR.Status) = 0 Then 1 Else 0 END), " & _
            " SampleMilestoneCount = Sum(Case when Convert(int,SR.Status) = 0 And sm.SRID is not null Then 1 Else 0 END), " & _
            " SamplePOCount = Sum(Case when po.CustomerID is not null Then 1 Else 0 END), " & _
            " SamplePOCost = Sum(Case when po.CustomerID is not null Then POValue Else 0 END) " & _
            " From SampleRqstHdr SR " & _
            " Inner Join ItemMst on ItemMst.pRowID = SR.ItemID " & _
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
            " 		        And ISNULL(PO.DeptID,'NULL') = ISNULL(SR.CustDeptID,'NULL') " & _
            " " & strJoinON & " " & _
            " Where 1=1 " & strAddOnWhere & " " & _
            " And SR.pRowID in (Select Top 1 s1.pRowID From SampleRqstHdr s1 " & _
            "               Where s1.CustomerID = SR.CustomerID And s1.VendorID = SR.VendorID " & _
            "               And s1.ItemID = SR.ItemID And ISNULL(s1.ColorID,'') = ISNULL(SR.ColorID,'') " & _
            "               Order by s1.Status Asc, s1.pRowID Desc ) "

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
    Public Function GenerateSampleThroughPutQueryV1() As String
        Dim strQuery, strDateField, strValue As String
        Dim i As Integer

        strDateField = "" : strValue = ""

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
        strJoinON &= " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(SR.CurrencyID,'') " & _
            " 	And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
            " 			Where gdCurr1.GenRowID = gdCurr.GenRowID " & _
            "               And " & IIf(Val(arrParamString(30)) = 2, "gdCurr.ConvINR", "gdCurr.ConvUS") & " > 0 " & _
            "               And gdCurr1.ConvDate <= t1.Date " & _
            "           Order by ConvDate Desc) "
        ' ------------------------------------------------------------------

        ' -- Build Query ---------------------------------------------------
        strQuery = " Select " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, "

        strQuery &= " SampleCount = Sum(Case when t1.YCount=0 then 1 else 0 END), " & _
            " SampleCost = Sum(Case when t1.YCount=0 then (t1.YCost* ISNULL(" & IIf(Val(arrParamString(30)) = 2, "gdCurr.ConvINR", "gdCurr.ConvUS") & ",1)) else 0 END), " & _
            " SampleRejectCount = Sum(Case when t1.YCount=1 then 1 else 0 END), " & _
            " SampleRejectCost = Sum(Case when t1.YCount=1 then (t1.YCost*ISNULL(" & IIf(Val(arrParamString(30)) = 2, "gdCurr.ConvINR", "gdCurr.ConvUS") & ",1)) else 0 END), " & _
            " SamplePOcount = Sum(Case when t1.YCount=2 then 1 else 0 END), " & _
            " SamplePOCost = Sum(Case when t1.YCount=2 then (t1.YCost*ISNULL(" & IIf(Val(arrParamString(30)) = 2, "gdCurr.ConvINR", "gdCurr.ConvUS") & ",1)) else 0 END), " & _
            " SampleMileStoneCount = Sum(Case when t1.YCount=4 then 1 else 0 END), " & _
            " SampleMileStoneCost = Sum(Case when t1.YCount=4 then (t1.YCost*ISNULL(" & IIf(Val(arrParamString(30)) = 2, "gdCurr.ConvINR", "gdCurr.ConvUS") & ",1)) else 0 END), " & _
            " SamplePendingCount = Sum(Case when t1.YCount=3 then 1 else 0 END), " & _
            " SamplePendingCost = Sum(Case when t1.YCount=3 then (t1.YCost*ISNULL(" & IIf(Val(arrParamString(30)) = 2, "gdCurr.ConvINR", "gdCurr.ConvUS") & ",1)) else 0 end)" & _
            " From " & _
            " ( " & _
            "   Select SR.pRowID, 0 as YCount, SmplCost as YCost, SR.RecDt As Date " & _
            "	From SampleRqsthdr SR " & _
            "       UNION " & _
            "   Select SR.pRowID,1 as YCount,SmplCost as Ycost,SR.RecDt As Date " & _
            " 	From SampleRqsthdr SR  " & _
            "	where SR.Status='50' " & _
            "       UNION  " & _
            "   Select SR.pRowID,2 as YCount,Sum((POItemHdr.qty * ISNULL(POItemHdr.AvgPrice,POItemHdr.Price))) as Ycost " & _
            "	,min(ISNULL(POHdr.BuyerPODt,ISNULL(POHdr.ReciptDate, POHdr.recDt))) As Date " & _
            "	From SampleRqsthdr SR " & _
            "	Inner Join PoItemHdr on SR.pRowID = POItemHdr.SRID " & _
            "   Inner Join POhdr on PoHdr.pRowID = POItemHdr.POID " & _
            "	Group by SR.pRowID " & _
            "       UNION              " & _
            "  /* Pending Samples */ " & _
            "  Select SR.pRowID,3 as YCount,SmplCost as YCost,SR.RecDt As Date 	 " & _
            "  From SampleRqsthdr SR   " & _
            "  where SR.Status='00'         " & _
            "       UNION                   " & _
            "  /* Sample MileStone */ " & _
            "  Select SR.pRowID,4 as YCount,SmplCost as YCost,SR.RecDt As Date 	 " & _
            "  From SampleRqsthdr SR     " & _
            "  where SR.Status='00' AND SR.pRowID IN ( SELECT DISTINCT SR.pRowID  " & _
            "  FROM  SampleRqsthdr SR1        " & _
            " INNER JOIN SmplTna SRTna ON SRTna.SRID=SR1.pRowID " & _
            " AND SR1.pRowID=SR.pRowID " & _
            " AND SRTna.ActivityID='" & arrParamString(25) & "' AND SRTna.ActualDt IS NOT NULL) " & _
            " )t1 " & _
            " Inner Join SampleRqsthdr SR on SR.pRowID = t1.pRowID " & _
            " Inner Join ItemMst on ItemMst.pRowID = SR.ItemID " & _
            " " & strJoinON & " " & _
            " Where 1=1 " & strAddOnWhere & " "

        ' -- Group by --------------------------------------------
        strValue = ""
        For i = 0 To 2
            If Trim(strXValueIDs(i)) <> "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & Trim(strXValueIDs(i))
            If Trim(strXValue(i)) <> "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & Trim(strXValue(i))
        Next
        If Trim(strValue) <> "" Then strQuery &= " Group by " & strValue & " "

        strQuery &= "  Order by GroupName1,GroupName2,GroupName3 "
        ' ------------------------------------------------------------------
        Return strQuery
    End Function
    Private Function GetAdditionalCriteria() As String
        Dim strSelQry, strValue As String

        strSelQry = ""
        ' -- Team Filter --------------------------------------------------
        If MISReportFx.ContactType = 1 Then          ' Customer
            strSelQry &= " And SR.CustomerID = '" & MISReportFx.ContactID & "' "
            If Trim(MISReportFx.AssoContactID) <> "" Then strSelQry &= " And SR.CustBuyerID = '" & Trim(MISReportFx.AssoContactID) & "' "
        ElseIf MISReportFx.ContactType = 2 Then      ' Vendor
            strSelQry &= " And SR.VendorID = '" & MISReportFx.ContactID & "' "
            If Trim(MISReportFx.AssoContactID) <> "" Then strSelQry &= " And SR.VenMerchID = '" & Trim(MISReportFx.AssoContactID) & "' "
        Else
            strSelQry &= "   And Convert(int,ISNULL((Select Min(Case UserTeams.UserType When '05' Then '00' Else UserTeams.UserType End) From UserTeams " & _
                "           Where (UserTeams.UserType = '05' " & _
                "               Or UserTeams.UserType+'|'+UserTeams.SubTeamID in ('00|'+SR.TeamID, '01|'+SR.MRTeam, '02|'+ISNULL(SR.LRID, ''), '03|'+ISNULL(SR.QRID,''), '04|'+ISNULL(SR.QPAID, '')) ) " & _
                "           And UserTeams.UserID = '" & MISReportFx.UserID & "'),'-1')) >= 0 "
        End If
        ' -- End - Team Filter --------------------------------------------

        ' -- Period -------------------------------------------------------
        strValue = ""
        Select Case Val(arrParamString(24))
            Case 1, 2, 3, 4, 5         ' 1 - Request Date; 2 - Original Request Date ; 3 - Required By Date ; 4 - Vendor's Target Date ; 5 - T & A End Date
                strValue = IIf(Val(arrParamString(24)) = 1, "SR.RqstDt", IIf(Val(arrParamString(24)) = 2, "SR.RecvdDt", IIf(Val(arrParamString(24)) = 3, "SR.ReqdDt", IIf(Val(arrParamString(24)) = 4, "SR.VendorTargetDt", "SR.TnAEndDt"))))
                strSelQry &= " And " & strValue & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    " And DateAdd(d, -1, " & strValue & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Period -------------------------------------------------
        ' -- Selection Criteria --------------------------------------------

        ' Customer; Buyer; Department; Customer Country
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("SR.CustomerID", arrParamString(81))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("SR.CustBuyerID", arrParamString(83))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("SR.CustDeptID", arrParamString(84))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(85), "SR.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
          " Where aAddr.AssoID = SR.CustomerID And aAddr.AddrType = '01' ##WHERE##)")

        ' Vendor; Vendor Contact; Vendor Country;Vendor Zone
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("SR.VendorID", arrParamString(82))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("SR.VenMerchID", arrParamString(86))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(87), "SR.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE##)")
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.ZoneID", arrParamString(88), "SR.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE##)")

        ' Product Category
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.chrVal1", arrParamString(89), "SR.ItemID in (Select itm.pRowID From ItemMst itm " & _
           " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
           " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
           " Where itm.pRowID = SR.ItemID ##WHERE##)")

        ' Product Sub - Category
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.pGenRowID", arrParamString(90), "SR.ItemID in (Select itm.pRowID From ItemMst itm " & _
                  " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
                  " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
                  " Where itm.pRowID = SR.ItemID ##WHERE##)")

        ' Product
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ProdID", arrParamString(91), "And SR.ItemID in (Select itm.pRowID From ItemMst itm " & _
          " Where itm.pRowID = SR.ItemID ##WHERE##)")

        ' Team; MR; QR; LR; QPA
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("SR.TeamID", arrParamString(92))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("SR.MRTeam", arrParamString(93))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("SR.QRID", arrParamString(94))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("SR.LRID", arrParamString(95))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("SR.QPAID", arrParamString(96))

        ' Season; Currency; Price Term
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("SR.SeasonID", arrParamString(97))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("SR.CurrencyID", arrParamString(98))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("SR.PriceTermID", arrParamString(99))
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
        colXValue = MISReportFx.GetXValueSample(Val(strXValueIdx(0)), Val(strXValueIdx(1)), Val(strXValueIdx(2)), 0)
        strXCaption(0) = Trim(colXValue.Item("XValueCaption"))
        strXValue(0) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(0) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(0) = MISReportFx.GetXValueMapping(Val(strXValueIdx(0)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 2 ----------------------------------------------
        colXValue = MISReportFx.GetXValueSample(Val(strXValueIdx(1)), Val(strXValueIdx(0)), Val(strXValueIdx(2)), 1)
        strXCaption(1) = Trim(colXValue.Item("XValueCaption"))
        strXValue(1) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(1) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(1) = MISReportFx.GetXValueMapping(Val(strXValueIdx(1)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 3 ----------------------------------------------
        colXValue = MISReportFx.GetXValueSample(Val(strXValueIdx(2)), Val(strXValueIdx(0)), Val(strXValueIdx(1)), 2)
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
#End Region
End Class
