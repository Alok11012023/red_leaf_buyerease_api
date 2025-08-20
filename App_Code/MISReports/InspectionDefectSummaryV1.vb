Imports Microsoft.VisualBasic

Public Class InspectionDefectSummaryV1
    Private MISReportFx As MISReports
    Private dsReport As DataSet
    Private dtTemp, dtCol As DataTable

    Private arrParamString(), strXCaption(2), strXValue(2), strXValueIDs(2), strXValueIdx(2), strXValueSelIdx(2), strRowDataString As String
    Private strJoinON, strAddOnWhere, strColumnCaptionForValue, strValueFormat, strValue, strValue1, strInclude, arrInclude() As String
    Private intReportLevel As Int16
    Private dtDate1, dtDate2 As Date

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

        ' =================== Load Variables ======================================================================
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
        Dim strQry As String

        strQry = ""
        ' ============== Fetch Data ======================================================================
        MISReportFx.ProcessMessage = "Retrieving Data.."

        ' ---- Build Query ----------------------------------------------
        strQry = GetInspectionSummaryQuery()
        ' ---------------------------------------------------------------

        ' -- Execute Query ----------------------------------------------
        Try
            dsReport = MISReportFx.CommonFxn.GetData(strQry)
            dtTemp = dsReport.Tables(0)
            dtCol = dsReport.Tables(1)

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
        GenerateQualitySummary()
        ' ---------------------------------------------------------------

    End Sub

#Region " Format Report - Inspection Defect Summary "
    Private Sub GenerateQualitySummary()
        ' -- Format Report ----------------------------------------------
        Dim i, j, k, intT1Count, intT2Count, intGroup3Count As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strColumnHeading, strValue, strAnchorDetail, strGroupString, strShow As String
        Dim dblTotalMajor(), dblT2TotalMajor(), dblT1TotalMajor(), dblGTotalMajor() As Double
        Dim dblTotalMinor(), dblT2TotalMinor(), dblT1TotalMinor(), dblGTotalMinor() As Double
        Dim dblTotalCritical(), dblT2TotalCritical(), dblT1TotalCritical(), dblGTotalCritical() As Double
        Dim dblTotal(), dblDefectTotal, dblT0Total As Double
        Dim blnGroup1Printed, blnGroup2Printed As Boolean
        Dim drCol() As DataRow
        Dim dtSome1, dtSome2 As Date

        ' ---- Populate Include ----------------------------------------
        strInclude = ""
        If Val(arrParamString(61)) > 0 Then strInclude &= "Major"
        If Val(arrParamString(62)) > 0 Then strInclude &= IIf(Trim(strInclude) = "", "", "|") & "Minor"
        If Val(arrParamString(63)) > 0 Then strInclude &= IIf(Trim(strInclude) = "", "", "|") & "Critical"
        If Val(arrParamString(61)) + Val(arrParamString(62)) + Val(arrParamString(63)) > 1 AndAlso Val(arrParamString(64)) > 0 Then strInclude &= IIf(Trim(strInclude) = "", "", "|") & "Total"
        arrInclude = Split(strInclude, "|")
        ' --------------------------------------------------------------

        '--- Make Column Heading ---------------------------------------
        strColumnHeading = "" : strValue = ""
        If Trim(strXCaption(0)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(2))
        '------------------------------------------------------------------

        MISReportFx.PutValue(MISReportFx.OpenMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")

        '---------Row 1-------------------------
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' width='40%' rowspan='" & IIf(Trim(strInclude) = "", "2", "3") & "' align='center' valign='middle' class='silver BorderLeftSilver BorderTopSilver BorderRightWhite questions Bold'>" & strColumnHeading & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='60%' colspan='" & (dtCol.Rows.Count * arrInclude.Length) + 1 & "' align='center' valign='middle' class='silver BorderTopSilver BorderRightSilver questions Bold'>Count (" & strColumnCaptionForValue & ")</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

        ' --------Row 2 -------------------------
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
        For i = 0 To dtCol.Rows.Count
            If i < dtCol.Rows.Count Then
                dtSome1 = CDate(dtCol.Rows(i).Item("YDateStart"))
                dtSome2 = CDate(dtCol.Rows(i).Item("YDateEnd"))
                If Val(arrParamString(25)) = 3 Then         ' Weekly
                    strValue = dtSome1.ToString("d-MMM") & " to " & dtSome2.ToString("d-MMM")
                Else
                    strValue = dtSome1.ToString("MMM")
                    If dtSome1.Year <> dtSome2.Year Then strValue &= " " & dtSome1.ToString("yyyy")
                    If dtSome1.Month <> dtSome2.Month Then strValue &= " to " & dtSome2.ToString("MMM")
                    strValue &= " " & dtSome2.ToString("yyyy")
                End If
            Else : strValue = "Total"
            End If
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap " & IIf(i = dtCol.Rows.Count AndAlso Trim(strInclude) <> "", "rowspan = '2'", "colspan = '" & arrInclude.Length & "'") & " align='center' valign='middle' class='silver BorderTopWhite " & IIf(i = dtCol.Rows.Count, "BorderRightSilver", "BorderRightWhite") & " questions Bold'>" & strValue & "</td>")
        Next
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

        ' --------Row 3 -------------------------
        If Trim(strInclude) <> "" Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            For i = 0 To dtCol.Rows.Count - 1
                For j = 0 To arrInclude.Length - 1
                    If Trim(arrInclude(j)) = "" Then Continue For
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap  align='center' valign='middle' class='silver BorderTopWhite " & IIf(i = dtCol.Rows.Count, "BorderRightSilver", "BorderRightWhite") & " questions Bold'>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, Trim(arrInclude(j)))
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")
                Next
            Next
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        End If
        ' -------------------------------------------------------------------------

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 AndAlso InStr("--6--8--", Val(MISReportFx.OpenMode)) < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='" & (dtCol.Rows.Count * arrInclude.Length) + 4 & "' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------

        i = 0 : j = 0
        ReDim dblGTotalMajor(dtCol.Rows.Count - 1) : ReDim dblGTotalMinor(dtCol.Rows.Count - 1) : ReDim dblGTotalCritical(dtCol.Rows.Count - 1)
        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : blnGroup1Printed = False
            intT1Count = 0 : ReDim dblT1TotalMajor(dtCol.Rows.Count - 1) : ReDim dblT1TotalMinor(dtCol.Rows.Count - 1) : ReDim dblT1TotalCritical(dtCol.Rows.Count - 1)

            Do While i < dtTemp.Rows.Count             ' Group 2 Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit Do
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : blnGroup2Printed = False
                intT2Count = 0 : ReDim dblT2TotalMajor(dtCol.Rows.Count - 1) : ReDim dblT2TotalMinor(dtCol.Rows.Count - 1) : ReDim dblT2TotalCritical(dtCol.Rows.Count - 1)
                intGroup3Count = dtTemp.Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ").Length

                While i < dtTemp.Rows.Count     ' Detail Loop
                    If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Then Exit While
                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))

                    ' ---- Get Values into Variables ------------------------------------------
                    ReDim dblTotal(dtCol.Rows.Count - 1) : ReDim dblTotalMajor(dtCol.Rows.Count - 1)
                    ReDim dblTotalMinor(dtCol.Rows.Count - 1) : ReDim dblTotalCritical(dtCol.Rows.Count - 1)
                    For k = 0 To dtCol.Rows.Count - 1

                        drCol = dtTemp.Select(" GroupID1 = '" & strGroupID1 & "' " _
                            & " And GroupID2 = '" & strGroupID2 & "' " _
                            & " And GroupID3 = '" & strGroupID3 & "' " _
                            & " And YDateStart = '" & dtCol.Rows(k).Item("YDateStart") & "' " _
                            & " And YDateEnd = '" & dtCol.Rows(k).Item("YDateEnd") & "' ")

                        If drCol.Length > 0 Then
                            ' ---- Major -----------------------------------------------------------
                            dblTotalMajor(k) = drCol(0).Item("MajorDefect")
                            dblT2TotalMajor(k) += dblTotalMajor(k)
                            dblT1TotalMajor(k) += dblTotalMajor(k)
                            dblGTotalMajor(k) += dblTotalMajor(k)
                            ' ----------------------------------------------------------------------

                            ' ---- Minor -----------------------------------------------------------
                            dblTotalMinor(k) = drCol(0).Item("MinorDefect")
                            dblT2TotalMinor(k) += dblTotalMinor(k)
                            dblT1TotalMinor(k) += dblTotalMinor(k)
                            dblGTotalMinor(k) += dblTotalMinor(k)
                            ' ----------------------------------------------------------------------

                            ' ---- Critical --------------------------------------------------------
                            dblTotalCritical(k) = drCol(0).Item("CriticalDefect")
                            dblT2TotalCritical(k) += dblTotalCritical(k)
                            dblT1TotalCritical(k) += dblTotalCritical(k)
                            dblGTotalCritical(k) += dblTotalCritical(k)
                            ' ----------------------------------------------------------------------
                        End If
                    Next
                    ' -------------------------------------------------------------------------
                    ' ---- Print Group Header 1 -----------------------------------------------
                    If Trim(strGroupID1) <> "" AndAlso Not blnGroup1Printed Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver questions Bold'>" & Trim(strGroupName1) & "</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='" & (dtCol.Rows.Count * arrInclude.Length) + 1 & "' align='left' valign='top' class='BorderRightSilver BorderTopSilver questions Bold'>&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        blnGroup1Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 2 -----------------------------------------------
                    If Trim(strGroupID2) <> "" AndAlso Not blnGroup2Printed AndAlso intGroup3Count > 1 Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' align='left' valign='top' class='BorderRight " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>" & Trim(strGroupName2) & "</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='" & (dtCol.Rows.Count * arrInclude.Length) + 1 & "' align='left' valign='top' class='BorderRightSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        blnGroup2Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Details ------------------------------------------------------
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3)
                    strAnchorDetail = GetAnchorString(strGroupString, intReportLevel > 2)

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

                    dblT0Total = 0
                    For k = 0 To dtCol.Rows.Count - 1
                        strValue = "2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart"), MISReportFx.DateFormat) _
                            & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd"), MISReportFx.DateFormat) _
                            & "|" & strGroupString
                        strAnchorDetail = GetAnchorString(strValue)

                        If Trim(strInclude) <> "" Then
                            dblDefectTotal = 0
                            For j = 0 To arrInclude.Length - 1
                                If Trim(arrInclude(j)) = "" Then Continue For

                                Select Case Trim(arrInclude(j))
                                    Case "Major"
                                        strShow = IIf(dblTotalMajor(k) > 0, Format(dblTotalMajor(k), strValueFormat), "")
                                        dblDefectTotal += dblTotalMajor(k)
                                    Case "Minor"
                                        strShow = IIf(dblTotalMinor(k) > 0, Format(dblTotalMinor(k), strValueFormat), "")
                                        dblDefectTotal += dblTotalMinor(k)
                                    Case "Critical"
                                        strShow = IIf(dblTotalCritical(k) > 0, Format(dblTotalCritical(k), strValueFormat), "")
                                        dblDefectTotal += dblTotalCritical(k)
                                    Case Else
                                        strShow = IIf(dblDefectTotal > 0, Format(dblDefectTotal, strValueFormat), "")
                                End Select
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='right' valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>&nbsp;" & strAnchorDetail & "" & strShow & "</a></td>")
                            Next
                            dblTotal(k) = dblDefectTotal
                        Else
                            dblTotal(k) = dblTotalMajor(k) + dblTotalMinor(k) + dblTotalCritical(k)
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='right' valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>&nbsp;" & strAnchorDetail & "" & IIf(dblTotal(k) > 0, Format(dblTotal(k), strValueFormat), "") & "</a></td>")
                        End If
                        dblT0Total += dblTotal(k)
                    Next
                    strAnchorDetail = GetAnchorString(strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='right' valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRightSilver questions'>&nbsp;" & strAnchorDetail & "" & IIf(dblT0Total > 0, Format(dblT0Total, strValueFormat), "") & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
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
                If Trim(strGroupName2) <> "" And intT2Count > 1 Then
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2)
                    strAnchorDetail = GetAnchorString(strGroupString, intReportLevel > 2)

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchorDetail & "Sub Total</a>&nbsp;</td>")

                    dblT0Total = 0 : ReDim dblTotal(dtCol.Rows.Count - 1)
                    For k = 0 To dtCol.Rows.Count - 1
                        strValue = "2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart"), MISReportFx.DateFormat) _
                                & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd"), MISReportFx.DateFormat) _
                                & "|" & strGroupString

                        If Trim(strInclude) <> "" Then
                            dblDefectTotal = 0
                            For j = 0 To arrInclude.Length - 1
                                If Trim(arrInclude(j)) = "" Then Continue For

                                Select Case Trim(arrInclude(j))
                                    Case "Major"
                                        strShow = IIf(dblT2TotalMajor(k) > 0, Format(dblT2TotalMajor(k), strValueFormat), "")
                                        dblDefectTotal += dblT2TotalMajor(k)
                                    Case "Minor"
                                        strShow = IIf(dblT2TotalMinor(k) > 0, Format(dblT2TotalMinor(k), strValueFormat), "")
                                        dblDefectTotal += dblT2TotalMinor(k)
                                    Case "Critical"
                                        strShow = IIf(dblT2TotalCritical(k) > 0, Format(dblT2TotalCritical(k), strValueFormat), "")
                                        dblDefectTotal += dblT2TotalCritical(k)
                                    Case Else
                                        strShow = IIf(dblDefectTotal > 0, Format(dblDefectTotal, strValueFormat), "")
                                End Select
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='right' valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & strAnchorDetail & strShow & "</a></td>")
                            Next
                            dblTotal(k) = dblDefectTotal
                        Else
                            dblTotal(k) = dblT2TotalMajor(k) + dblT2TotalMinor(k) + dblT2TotalCritical(k)
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='right' valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & strAnchorDetail & IIf(dblTotal(k) > 0, Format(dblTotal(k), strValueFormat), "") & "</a></td>")
                        End If
                        dblT0Total += dblTotal(k)
                    Next
                    strAnchorDetail = GetAnchorString(strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='right' valign='top' class='BorderTop BorderRightSilver questions Bold'>&nbsp;" & strAnchorDetail & IIf(dblT0Total > 0, Format(dblT0Total, strValueFormat), "") & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                End If
                intT1Count += 1
                ' -------------------------------------------------------------------------
            Loop       ' Group Loop
            ' ---- Print Group 1 Footer - Totals --------------------------------------
            If Trim(strGroupName1) <> "" And intT1Count > 1 Then
                strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1)
                strAnchorDetail = GetAnchorString(strGroupString, intReportLevel > 2)

                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='38%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchorDetail & "Total</a>&nbsp;</td>")

                dblT0Total = 0 : ReDim dblTotal(dtCol.Rows.Count - 1)
                For k = 0 To dtCol.Rows.Count - 1
                    strValue = "2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart"), MISReportFx.DateFormat) _
                            & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd"), MISReportFx.DateFormat) _
                            & strGroupString

                    If Trim(strInclude) <> "" Then
                        dblDefectTotal = 0
                        For j = 0 To arrInclude.Length - 1
                            If Trim(arrInclude(j)) = "" Then Continue For

                            Select Case Trim(arrInclude(j))
                                Case "Major"
                                    strShow = IIf(dblT1TotalMajor(k) > 0, Format(dblT1TotalMajor(k), strValueFormat), "")
                                    dblDefectTotal += dblT1TotalMajor(k)
                                Case "Minor"
                                    strShow = IIf(dblT1TotalMinor(k) > 0, Format(dblT1TotalMinor(k), strValueFormat), "")
                                    dblDefectTotal += dblT1TotalMinor(k)
                                Case "Critical"
                                    strShow = IIf(dblT1TotalCritical(k) > 0, Format(dblT1TotalCritical(k), strValueFormat), "")
                                    dblDefectTotal += dblT1TotalCritical(k)
                                Case Else
                                    strShow = IIf(dblDefectTotal > 0, Format(dblDefectTotal, strValueFormat), "")
                            End Select
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='right' valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & strAnchorDetail & strShow & "</a></td>")
                        Next
                        dblTotal(k) = dblDefectTotal
                    Else
                        dblTotal(k) = dblT1TotalMajor(k) + dblT1TotalMinor(k) + dblT1TotalCritical(k)
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='right' valign='top' class='BorderTop BorderRight questions'>&nbsp;" & strAnchorDetail & "" & IIf(dblTotal(k) > 0, Format(dblTotal(k), strValueFormat), "") & "</a></td>")
                    End If
                    dblT0Total += dblTotal(k)
                Next

                strAnchorDetail = GetAnchorString(strGroupString)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='right' valign='top' class='BorderTop BorderRightSilver questions Bold'>&nbsp;" & strAnchorDetail & IIf(dblT0Total > 0, Format(dblT0Total, strValueFormat), "") & "</a></td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            End If
            ' -------------------------------------------------------------------------
        End While       ' Group Loop

        ' ---- Print Summary - Grand Totals ---------------------------------------

        strAnchorDetail = GetAnchorString("", intReportLevel > 2)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' width='40%' align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & strAnchorDetail & "Grand Total</a>&nbsp;</td>")

        dblT0Total = 0 : ReDim dblTotal(dtCol.Rows.Count - 1)
        For k = 0 To dtCol.Rows.Count - 1
            strValue = "2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart"), MISReportFx.DateFormat) _
                    & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd"), MISReportFx.DateFormat)

            If Trim(strInclude) <> "" Then
                dblDefectTotal = 0
                For j = 0 To arrInclude.Length - 1
                    If Trim(arrInclude(j)) = "" Then Continue For

                    Select Case Trim(arrInclude(j))
                        Case "Major"
                            strShow = IIf(dblGTotalMajor(k) > 0, Format(dblGTotalMajor(k), strValueFormat), "")
                            dblDefectTotal += dblGTotalMajor(k)
                        Case "Minor"
                            strShow = IIf(dblGTotalMinor(k) > 0, Format(dblGTotalMinor(k), strValueFormat), "")
                            dblDefectTotal += dblGTotalMinor(k)
                        Case "Critical"
                            strShow = IIf(dblGTotalCritical(k) > 0, Format(dblGTotalCritical(k), strValueFormat), "")
                            dblDefectTotal += dblGTotalCritical(k)
                        Case Else
                            strShow = IIf(dblDefectTotal > 0, Format(dblDefectTotal, strValueFormat), "")
                    End Select
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>&nbsp;" & strAnchorDetail & strShow & "<a/></td>")
                Next
                dblTotal(k) = dblDefectTotal
            Else
                dblTotal(k) = dblGTotalMajor(k) + dblGTotalMinor(k) + dblGTotalCritical(k)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>&nbsp;" & strAnchorDetail & IIf(dblTotal(k) > 0, Format(dblTotal(k), strValueFormat), "") & "<a/></td>")
            End If
            dblT0Total += dblTotal(k)
        Next
        strAnchorDetail = GetAnchorString("")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>&nbsp;" & strAnchorDetail & IIf(dblT0Total > 0, Format(dblT0Total, strValueFormat), "") & "</a></td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr></table><br /><br /><br />")
        ' -------------------------------------------------------------------------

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
        ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|")

        ' Make String
        If Detail Then
            If MISReportFx.RepID = "MIS061" Then
                ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") & _
                        "24~|26~" & IIf(arrParamString(26) = 1, 10, 20) & "|27~"
            Else
                ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") & _
                        "24~|26~" & IIf(Val(arrParamString(26)) = 1, 30, IIf(Val(arrParamString(26)) = 2, 50, IIf(Val(arrParamString(26)) = 3, 60, 40))) & "|27~"
            End If

        End If
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        If Detail Then
            strAnchorString = "<a class='questions' href='javascript:CallForm(" & Chr(34) & "REP" & Chr(34) & ", " _
               & Chr(34) & "120" & Chr(34) & ", " _
               & Chr(34) & "401041000" & Chr(34) & ", " _
               & Chr(34) & Replace(Replace(strDrillParamInfo, "#", "%23"), "&", "%26") & Chr(34) & ", " _
               & Chr(34) & Replace(Replace(strDrillParamText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
               & Chr(34) & Replace(Replace(strDrillFullText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
               & Chr(34) & "" & Chr(34) & ", " & Chr(34) & "1" & Chr(34) & ")'>"
        Else
            strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & IIf(Detail, "7", "0") & Chr(34) & ", " _
                 & Chr(34) & MISReportFx.RepID & Chr(34) & ", " _
                 & Chr(34) & MISReportFx.OptionID & Chr(34) & ", " _
                 & Chr(34) & Replace(Replace(strDrillParamInfo, "#", "%23"), "&", "%26") & Chr(34) & ", " _
                 & Chr(34) & Replace(Replace(strDrillParamText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
                 & Chr(34) & Replace(Replace(strDrillFullText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
                 & Chr(34) & Replace(Replace(strRowDataString, "#", "%23"), "&", "%26") & Chr(34) & ")'>"
        End If
        ' -------------------------------------------------------------------------

        Return strAnchorString
    End Function
#End Region

#Region " Build Query "
    Private Function GetInspectionSummaryQuery() As String

        Dim strSelQuery, strWhere, strYValue, strView As String
        strSelQuery = "" : strWhere = "" : strView = ""

        ' =================== Where Clause ========================================================================
        strWhere &= " And QRHdr.InspectionDt >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
            " And DateAdd(d, -1, QRHdr.InspectionDt) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
        ' =========================================================================================================

        ' -- Select Period ------------------------------------------------
        strValue = "" : strValue1 = ""
        ' "Monthly~1|Quarterly~2|Yearly~11|Weekly~3" 
        If Val(arrParamString(24)) = 1 Then                     ' Monthly
            strColumnCaptionForValue = "Monthly"
        ElseIf Val(arrParamString(24)) = 2 Then                 ' Quaterly
            strColumnCaptionForValue &= "Quaterly"
        ElseIf Val(arrParamString(24)) = 3 Then                 ' Weekly
            strColumnCaptionForValue = "Weekly"
        Else                                                    ' Yearly
            strColumnCaptionForValue = "Yearly"
        End If
        ' -----------------------------------------------------------------
        strYValue = "[dbo].[CalculateFlexiDate](" & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & ", " & _
                  " QRHdr.InspectionDt, " & Val(arrParamString(24)) & ", ##TYPE##)"

        ' =================== Build View ==========================================================================
        strView &= "SELECT " & _
            " " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, " & _
            " " & Replace(strYValue, "##TYPE##", "1") & " As YDateStart, " & Replace(strYValue, "##TYPE##", "2") & " As YDateEnd, " & _
            " QRHdr.Status, QRHdr.pRowID As QRHdrID, ISNULL(DM.DCLTypeID,QRDCL.DCLTypeID) As DCLTypeID, " & _
            " QRHdr.MajorDefect, QRHdr.MinorDefect, QRHdr.CriticalDefect, " & _
            " FROM QRPOItemDtl QRItemDtl" & _
            " INNER JOIN QRPOItemHdr QRItemHdr on QRItemHdr.QRHdrID = QRItemDtl.QRPOItemHdrID " & _
            " INNER JOIN QRFeedbackhdr QHdr on QRHdr.pRowID = QRItemHdr.QRHdrID " & _
            " INNER JOIN POItemDtl on POItemDtl.pRowID = QRItemDtl.POItemDtlRowID" & _
            " INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.POItemhdrID    " & _
            " INNER JOIN POHdr POHdr on POHdr.pRowID = POItemHdr.POID  " & _
            " INNER JOIN QRAuditBatchDetails QRDCL on QRDCL.QRPOItemDtlRowID = QRItemHdr.pRowID  " & _
            "   LEFT JOIN DefectMaster DM on DM.pRowID = QRDCL.DefectID " & _
            "   LEFT JOIN GenMst gdDCLType on gdDCLType.pGenRowID = ISNULL(DM.DCLTypeID,QRDCL.DCLTypeID) " & _
            " " & strJoinON & _
            " WHERE 1=1 " & strWhere & strAddOnWhere
        ' =========================================================================================================

        ' =================== Compress Data =======================================================================
        strSelQuery &= "SELECT tbl1.GroupID1, tbl1.GroupName1, tbl1.GroupID2, tbl1.GroupName2, tbl1.GroupID3, tbl1.GroupName3, tbl1.YDateStart, tbl1.YDateEnd, " & _
             " Sum(tbl1.MajorDefect) as MajorDefect, Sum(tbl1.MinorDefect) as MinorDefect, Sum(tbl1.CriticalDefect) as CriticalDefect " & _
             " FROM (" & strView & ")  tbl1 " & _
             " GROUP BY tbl1.GroupID1, tbl1.GroupName1, tbl1.GroupID2, tbl1.GroupName2, tbl1.GroupID3, tbl1.GroupName3, tbl1.YDateStart, tbl1.YDateEnd " & _
             " ORDER BY tbl1.GroupName1, tbl1.GroupName2, tbl1.GroupName3, tbl1.YDateStart, tbl1.YDateEnd "
        ' =========================================================================================================

        ' =================== Build Column Queries ================================================================
        strSelQuery &= "    " & Chr(253) & "       " & _
            " SELECT tbl.YDateStart, tbl.YDateEnd " & _
            " FROM ( " & strView & " ) tbl " & _
            " GROUP BY tbl.YDateStart, tbl.YDateEnd " & _
            " ORDER BY YDateStart, YDateEnd "
        ' =========================================================================================================
        Return strSelQuery
    End Function
    Private Function GetAdditionalCriteria() As String
        Dim strSelQry As String
        strSelQry = ""

        ' -- Selection Criteria --------------------------------------------
        ' Customer; Vendor; Buyer; Department
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CustomerID", arrParamString(81))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.VendorID", arrParamString(82))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.BuyerID", arrParamString(83))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.DeptID", arrParamString(84))
        ' Customer Country
        strValue = "POHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.CustomerID And aAddr.AddrType = '01' ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(85), strValue)

        ' Vendor Country
        strValue = "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(86), strValue)

        ' Vendor Zone
        strValue = "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.ZoneID", arrParamString(87), strValue)

        ' Product Category
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.chrVal1", arrParamString(88), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
            " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Product Sub-Category
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.pGenRowID", arrParamString(89), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
            " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Product
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ProdID", arrParamString(90), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Team; MR; QR; LR; QPA; QA Inspector
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.TeamID", arrParamString(91))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MRTeam", arrParamString(92))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.QRID", arrParamString(93))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.LRID", arrParamString(94))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.QPAID", arrParamString(95))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.InspectorID", arrParamString(96))

        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.SeasonID", arrParamString(97))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CurrencyID", arrParamString(98))

        ' Base Material Category
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Inner Join MaterialMst mm On mm.pRowID = itm.BaseMatID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("mm.CategoryID", arrParamString(99), strValue)

        ' Base Material
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.BaseMatID", arrParamString(100), strValue)


        ' Production Route
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.TnAID", arrParamString(101), strValue)

        ' Composition
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ComposID", arrParamString(102), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Quota Category
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.QCatgID", arrParamString(103), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Ship Via
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.ShipModeID", arrParamString(104))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfLoadingID", arrParamString(105))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfDischargeID", arrParamString(106))

        ' Stage; 
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("QRHdr.ActivityID", arrParamString(107))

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
        colXValue = MISReportFx.GetXValueInspection(Val(strXValueIdx(0)), Val(strXValueIdx(1)), Val(strXValueIdx(2)), 0)
        strXCaption(0) = Trim(colXValue.Item("XValueCaption"))
        strXValue(0) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(0) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(0) = MISReportFx.GetXValueMapping(Val(strXValueIdx(0)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 2 ----------------------------------------------
        colXValue = MISReportFx.GetXValueInspection(Val(strXValueIdx(1)), Val(strXValueIdx(0)), Val(strXValueIdx(2)), 1)
        strXCaption(1) = Trim(colXValue.Item("XValueCaption"))
        strXValue(1) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(1) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(1) = MISReportFx.GetXValueMapping(Val(strXValueIdx(1)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 3 ----------------------------------------------
        colXValue = MISReportFx.GetXValueInspection(Val(strXValueIdx(2)), Val(strXValueIdx(0)), Val(strXValueIdx(1)), 2)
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
#End Region

End Class
