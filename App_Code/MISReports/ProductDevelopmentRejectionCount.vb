Imports Microsoft.VisualBasic

Public Class ProductDevelopmentRejectionCount
    Private MISReportFx As MISReports
    Private ds As DataSet
    Private dtTemp, dtCol As DataTable

    Private arrParamString(), arrParamText(), arrMoreParamInfo(), strXCaption(3), strXValue(3), strXValueIDs(3), strXValueIdx(3), strXValueSelIdx(3), strRowDataString As String
    Private strJoinON, strAddOnWhere, strSpecialSelCriteria, strColumnCaptionForValue, strValueFormat, strValue, strValue1, strCountType, arrInclude() As String
    Private intTotalColumn, intReportLevel, iActivityStatus As Int16
    Private dtDate1, dtDate2 As Date
    Private bColumns(4) As Boolean

    Public Sub New(ByVal objMISRep As MISReports)
        MISReportFx = objMISRep

        ' ---- Selection Criteria ------------------------------------------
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
        ' ------------------------------------------------------------------

        ' ---- More Criteria -----------------------------------------------
        arrMoreParamInfo = MISReportFx.MoreCriteria.Split("|")
        If arrMoreParamInfo.Length < 10 Then ReDim Preserve arrMoreParamInfo(9)
        ' ------------------------------------------------------------------

        ' =================== Load Variables ======================================================================
        strSpecialSelCriteria = ""
        ' ---- Dates -------------------------------------------------------
        dtDate1 = MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(2), MISReportFx.DateFormat)
        dtDate2 = MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(3), MISReportFx.DateFormat)
        ' ------------------------------------------------------------------

        ' ---- Activity Status ---------------------------------------------
        iActivityStatus = Val(arrParamString(23))
        ' ------------------------------------------------------------------

        ' ---- Populate Include --------------------------------------------
        If Val(arrParamString(61)) > 0 Then bColumns(0) = True
        If Val(arrParamString(62)) > 0 Then bColumns(1) = True
        If Val(arrParamString(63)) > 0 Then bColumns(2) = True
        If Val(arrParamString(64)) > 0 Then bColumns(3) = True
        ' ------------------------------------------------------------------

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
        Dim DataView As DataView
        strQry = ""
        ' ============== Fetch Data ======================================================================
        MISReportFx.ProcessMessage = "Retrieving Data.."

        ' ---- Build Query ----------------------------------------------
        strQry = GenerateSampleRejectionCountQuery()
        ' ---------------------------------------------------------------

        ' -- Execute Query ----------------------------------------------
        Try
            ds = MISReportFx.CommonFxn.GetData(strQry)
            dtTemp = ds.Tables(0)
            dtCol = dtTemp.DefaultView.ToTable(True, "ColumnID1", "ColumnName1")
            DataView = dtCol.DefaultView
            DataView.Sort = "ColumnName1"
            dtCol = DataView.ToTable()

        Catch ex As Exception
            MISReportFx.Status = MISReports.enumStatus.ErrorInProcessing
            MISReportFx.ProcessMessage = ex.Message
            Exit Sub
        End Try

        If dtTemp.Rows.Count < 1 OrElse dtCol.Rows.Count < 1 Then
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
        GenerateSampleRejectionCountReport(MISReportFx.OpenMode)
        ' ---------------------------------------------------------------
    End Sub

#Region " Format Report - Sample Rejection Count"
    Private Sub GenerateSampleRejectionCountReport(ByVal intMode As Integer)
        Dim i, k, intT1Count, intT2Count, intT3Count, intGroup3Count, intGroup4Count As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strGroupID4, strGroupName4, strValue, strAnchor, strAnchorFilter, strGroupString As String
        Dim dblTotalNo, dblRejected, dblTimeRejected, dblPass, dblSubAppCount, dblHTTotalNo, dblHTRejected, dblHTTimeRejected, dblHTPass, dblHTSubAppCount As Double
        Dim dblT3TotalNo(), dblT3Rejected(), dblT3TimeRejected(), dblT3Pass(), dblT3SubAppCount() As Double
        Dim dblT2TotalNo(), dblT2Rejected(), dblT2TimeRejected(), dblT2Pass(), dblT2SubAppCount() As Double
        Dim dblT1TotalNo(), dblT1Rejected(), dblT1TimeRejected(), dblT1Pass(), dblT1SubAppCount() As Double
        Dim dblGTotalNo(), dblGRejected(), dblGTimeRejected(), dblGPass(), dblGSubAppCount() As Double
        Dim blnGroup1Printed, blnGroup2Printed, blnGroup3Printed As Boolean
        Dim drCol() As DataRow

        FormatReportColumn(intMode)

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 Then
            MISReportFx.PutValue(intMode, "<tr>")
            MISReportFx.PutValue(intMode, "<td align='Middle' colspan='" & intTotalColumn & "' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(intMode, "</tr>")
            MISReportFx.PutValue(intMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------

        ReDim dblGTotalNo(dtCol.Rows.Count - 1) : ReDim dblGRejected(dtCol.Rows.Count - 1) : ReDim dblGTimeRejected(dtCol.Rows.Count - 1)
        ReDim dblGPass(dtCol.Rows.Count - 1) : ReDim dblGSubAppCount(dtCol.Rows.Count - 1)
        i = 0
        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : blnGroup1Printed = False : intT1Count = 0
            ReDim dblT1TotalNo(dtCol.Rows.Count - 1) : ReDim dblT1Rejected(dtCol.Rows.Count - 1) : ReDim dblT1TimeRejected(dtCol.Rows.Count - 1)
            ReDim dblT1Pass(dtCol.Rows.Count - 1) : ReDim dblT1SubAppCount(dtCol.Rows.Count - 1)

            Do While i < dtTemp.Rows.Count AndAlso Trim(strGroupID1) = Trim(dtTemp.Rows(i).Item("GroupID1"))             ' Group 2 Loop
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : blnGroup2Printed = False : intT2Count = 0
                ReDim dblT2TotalNo(dtCol.Rows.Count - 1) : ReDim dblT2Rejected(dtCol.Rows.Count - 1) : ReDim dblT2TimeRejected(dtCol.Rows.Count - 1)
                ReDim dblT2Pass(dtCol.Rows.Count - 1) : ReDim dblT2SubAppCount(dtCol.Rows.Count - 1)
                intGroup3Count = dtTemp.DefaultView.ToTable(True, "GroupID1", "GroupID2", "GroupID3").Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ").Length

                While i < dtTemp.Rows.Count AndAlso Trim(strGroupID1) = Trim(dtTemp.Rows(i).Item("GroupID1")) AndAlso Trim(strGroupID2) = Trim(dtTemp.Rows(i).Item("GroupID2"))    ' Detail Loop
                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))
                    strGroupID4 = "" : strGroupName4 = "" : blnGroup3Printed = False : intT3Count = 0
                    ReDim dblT3TotalNo(dtCol.Rows.Count - 1) : ReDim dblT3Rejected(dtCol.Rows.Count - 1) : ReDim dblT3TimeRejected(dtCol.Rows.Count - 1)
                    ReDim dblT3Pass(dtCol.Rows.Count - 1) : ReDim dblT3SubAppCount(dtCol.Rows.Count - 1)

                    intGroup4Count = dtTemp.DefaultView.ToTable(True, "GroupID1", "GroupID2", "GroupID3", "GroupID4").Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' And GroupID3 = '" & strGroupID3 & "' ").Length

                    Do While i < dtTemp.Rows.Count AndAlso Trim(strGroupID1) = Trim(dtTemp.Rows(i).Item("GroupID1")) AndAlso Trim(strGroupID2) = Trim(dtTemp.Rows(i).Item("GroupID2")) AndAlso Trim(strGroupID3) = Trim(dtTemp.Rows(i).Item("GroupID3"))
                        strGroupID4 = Trim(dtTemp.Rows(i).Item("GroupID4"))
                        strGroupName4 = Trim(dtTemp.Rows(i).Item("GroupName4"))

                        ' ---- Print Group Header 1 -----------------------------------------------
                        If Trim(strGroupID1) <> "" AndAlso Not blnGroup1Printed Then
                            MISReportFx.PutValue(intMode, "<tr class='yellow'>")
                            MISReportFx.PutValue(intMode, "<td colspan='4' align='left' width='40%' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver questext2 Bold'>" & Trim(strGroupName1) & "</td>")
                            MISReportFx.PutValue(intMode, "<td colspan='" & intTotalColumn - 4 & "' align='left' width='60%' valign='top' class='BorderRightSilver BorderTopSilver questext2 Bold'>&nbsp;</td>")
                            MISReportFx.PutValue(intMode, "</tr>")
                            blnGroup1Printed = True
                        End If
                        ' -------------------------------------------------------------------------

                        ' ---- Print Group Header 2 -----------------------------------------------
                        If Trim(strGroupID2) <> "" AndAlso Not blnGroup2Printed AndAlso intGroup3Count > 1 Then
                            MISReportFx.PutValue(intMode, "<tr class='yellow'>")
                            MISReportFx.PutValue(intMode, "<td align='left' width='2%' valign='top' class='BorderLeftSilver BorderTopSilver questext2 Bold'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(intMode, "<td colspan='3' align='left' width='38%' valign='top' class='BorderRight BorderTopSilver questext2 Bold'>" & Trim(strGroupName2) & "</td>")
                            MISReportFx.PutValue(intMode, "<td colspan='" & intTotalColumn - 4 & "' align='left' width='60%' valign='top' class='BorderRightSilver BorderTopSilver questext2 Bold'>&nbsp;</td>")
                            MISReportFx.PutValue(intMode, "</tr>")
                            blnGroup2Printed = True
                        End If
                        ' -------------------------------------------------------------------------

                        ' ---- Print Group Header 3 -----------------------------------------------
                        If Trim(strGroupID3) <> "" AndAlso Not blnGroup3Printed AndAlso intGroup4Count > 1 Then
                            MISReportFx.PutValue(intMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                            If intGroup3Count > 1 Then
                                MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver questext2", "BorderTop NinePX") & " Bold'>&nbsp;&nbsp;&nbsp;</td>")
                                MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='" & IIf(intReportLevel < 3, "BorderTopSilver questext2", "BorderTop NinePX") & "'>&nbsp;&nbsp;&nbsp;</td>")
                                MISReportFx.PutValue(intMode, "<td colspan='2' width='36%' align='left' valign='top' class='BorderRight " & IIf(intReportLevel < 3, "BorderTopSilver questext2", "BorderTop NinePX") & "'>" & Trim(strGroupName3) & "&nbsp;</td>")
                            Else
                                strValue = IIf(Trim(dtTemp.Rows(i).Item("GroupName2")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName2")))
                                strValue &= IIf(Trim(strValue) <> "", " - ", "") & IIf(Trim(dtTemp.Rows(i).Item("GroupName3")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName3")))

                                MISReportFx.PutValue(intMode, "<td colspan='2' width='2%' nowrap class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver questext2", "BorderTop NinePX") & " '>&nbsp;&nbsp;&nbsp;</td>")
                                MISReportFx.PutValue(intMode, "<td colspan='2' width='38%' align='left' valign='top' class='" & IIf(intReportLevel < 3, "BorderTopSilver questext2", "BorderTop NinePX") & " BorderRight questions'>" & strValue & "</a>&nbsp;</td>")
                            End If

                            MISReportFx.PutValue(intMode, "<td colspan='" & intTotalColumn - 4 & "' align='left' width='60%' valign='top' class='BorderRightSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>&nbsp;</td>")
                            MISReportFx.PutValue(intMode, "</tr>")
                            blnGroup3Printed = True
                        End If
                        ' -------------------------------------------------------------------------

                        ' ---- Print Details ------------------------------------------------------
                        strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3)
                        strGroupString &= "|107~" & strGroupID4 & "~" & strGroupName4
                        strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^0", intReportLevel > 2)

                        MISReportFx.PutValue(intMode, "<tr>")
                        If intGroup4Count > 1 Then
                            MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop  " & IIf(intReportLevel < 3, "questext2", "NinePX") & "'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderTop  " & IIf(intReportLevel < 3, "questext2", "NinePX") & "'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderTop  " & IIf(intReportLevel < 3, "questext2", "NinePX") & "'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(intMode, "<td width='34%' align='left' valign='top' class='BorderTop BorderRight  " & IIf(intReportLevel < 3, "questext2", "NinePX") & "'>" & strAnchor & IIf(Trim(dtTemp.Rows(i).Item("GroupID4")) = "" AndAlso Trim(dtTemp.Rows(i).Item("GroupName3")) <> "", Trim(dtTemp.Rows(i).Item("GroupName3")), Trim(dtTemp.Rows(i).Item("GroupName4"))) & "</a>&nbsp;</td>")
                        Else
                            strValue = ""
                            If Not blnGroup2Printed Then strValue = IIf(Trim(dtTemp.Rows(i).Item("GroupName2")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName2")))
                            If Not blnGroup3Printed Then strValue &= IIf(Trim(strValue) <> "", " - ", "") & IIf(Trim(dtTemp.Rows(i).Item("GroupName3")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName3")))
                            strValue &= IIf(Trim(strValue) <> "", " - ", "") & IIf(Trim(dtTemp.Rows(i).Item("GroupName4")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName4")))

                            MISReportFx.PutValue(intMode, "<td colspan='3' width='2%' nowrap class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver questext2", "BorderTop NinePX") & " '>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(intMode, "<td width='38%' align='left' valign='top' class='" & IIf(intReportLevel < 3, "BorderTopSilver questext2", "BorderTop NinePX") & " BorderRight questions'>" & strAnchor & strValue & "</a>&nbsp;</td>")
                        End If

                        dblHTTotalNo = 0 : dblHTRejected = 0 : dblHTTimeRejected = 0 : dblHTPass = 0 : dblHTSubAppCount = 0
                        For k = 0 To dtCol.Rows.Count
                            dblTotalNo = 0 : dblRejected = 0 : dblTimeRejected = 0 : dblPass = 0 : dblSubAppCount = 0
                            strAnchorFilter = ""

                            If k < dtCol.Rows.Count Then
                                strValue = "GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' And GroupID3 = '" & strGroupID3 & "'  And GroupID4 = '" & strGroupID4 & "' AND ColumnID1 = '" & Trim(dtCol.Rows(k).Item("ColumnID1")) & "' "
                                drCol = dtTemp.Select(strValue)

                                If drCol.Length > 0 Then
                                    dblTotalNo = Val(drCol(0).Item("TotalNo"))
                                    dblRejected = Val(drCol(0).Item("RejectionCount"))
                                    dblTimeRejected = Val(drCol(0).Item("TimeRejectionCount"))
                                    dblPass = Val(drCol(0).Item("PassCount"))
                                    dblSubAppCount = Val(drCol(0).Item("SubAppCount"))
                                End If

                                dblHTTotalNo += dblTotalNo : dblHTRejected += dblRejected : dblHTTimeRejected += dblTimeRejected : dblHTPass += dblPass : dblHTSubAppCount += dblSubAppCount
                                dblT3TotalNo(k) = Val(dblT3TotalNo(k)) + dblTotalNo : dblT3Rejected(k) = Val(dblT3Rejected(k)) + dblRejected : dblT3TimeRejected(k) = Val(dblT3TimeRejected(k)) + dblTimeRejected : dblT3Pass(k) = Val(dblT3Pass(k)) + dblPass : dblT3SubAppCount(k) = Val(dblT3SubAppCount(k)) + dblSubAppCount
                                dblT2TotalNo(k) = Val(dblT2TotalNo(k)) + dblTotalNo : dblT2Rejected(k) = Val(dblT2Rejected(k)) + dblRejected : dblT2TimeRejected(k) = Val(dblT2TimeRejected(k)) + dblTimeRejected : dblT2Pass(k) = Val(dblT2Pass(k)) + dblPass : dblT2SubAppCount(k) = Val(dblT2SubAppCount(k)) + dblSubAppCount
                                dblT1TotalNo(k) = Val(dblT1TotalNo(k)) + dblTotalNo : dblT1Rejected(k) = Val(dblT1Rejected(k)) + dblRejected : dblT1TimeRejected(k) = Val(dblT1TimeRejected(k)) + dblTimeRejected : dblT1Pass(k) = Val(dblT1Pass(k)) + dblPass : dblT1SubAppCount(k) = Val(dblT1SubAppCount(k)) + dblSubAppCount
                                dblGTotalNo(k) = Val(dblGTotalNo(k)) + dblTotalNo : dblGRejected(k) = Val(dblGRejected(k)) + dblRejected : dblGTimeRejected(k) = Val(dblGTimeRejected(k)) + dblTimeRejected : dblGPass(k) = Val(dblGPass(k)) + dblPass : dblGSubAppCount(k) = Val(dblGSubAppCount(k)) + dblSubAppCount
                                If Trim(dtCol.Rows(k).Item("ColumnName1")) = "" Then Continue For
                                strAnchorFilter = "|" & strXValueSelIdx(3) & "~" & Trim(dtCol.Rows(k).Item("ColumnID1")) & "~" & Trim(dtCol.Rows(k).Item("ColumnName1"))
                            Else
                                dblTotalNo = dblHTTotalNo : dblRejected = dblHTRejected : dblTimeRejected = dblHTTimeRejected : dblPass = dblHTPass : dblSubAppCount = dblHTSubAppCount
                            End If

                            strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3 & strAnchorFilter)
                            strGroupString &= "|107~" & strGroupID4 & "~" & strGroupName4
                            strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^0", True)
                            MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='" & IIf(intReportLevel < 3 AndAlso intGroup4Count < 2, "BorderTopSilver", "BorderTop") & " " & IIf(bColumns(0) OrElse bColumns(1) OrElse bColumns(2) OrElse bColumns(3) OrElse k < dtCol.Rows.Count, "BorderRight", "BorderRightSilver") & " questions'>" & "" & IIf(dblTotalNo = 0, "&nbsp;", strAnchor & Format(dblTotalNo, "##,##0;(##,###)")) & "</a></td>")

                            If bColumns(0) Then
                                strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^2", True)
                                MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='" & IIf(intReportLevel < 3 AndAlso intGroup4Count < 2, "BorderTopSilver", "BorderTop") & " " & IIf(bColumns(1) OrElse bColumns(2) OrElse bColumns(3) OrElse k < dtCol.Rows.Count, "BorderRight", "BorderRightSilver") & " questions'>" & "" & IIf(dblSubAppCount = 0, "&nbsp;", strAnchor & Format(dblSubAppCount, "##,##0;(##,###)")) & "</a></td>")
                            End If

                            If bColumns(1) Then
                                strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^1", True)
                                MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='" & IIf(intReportLevel < 3 AndAlso intGroup4Count < 2, "BorderTopSilver", "BorderTop") & " " & IIf(bColumns(2) OrElse bColumns(3) OrElse k < dtCol.Rows.Count, "BorderRight", "BorderRightSilver") & " questions'>" & "" & IIf(dblRejected = 0, "&nbsp;", strAnchor & Format(dblRejected, "##,##0;(##,###)")) & "</a></td>")
                            End If

                            If bColumns(2) Then
                                strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^1", True)
                                MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='" & IIf(intReportLevel < 3 AndAlso intGroup4Count < 2, "BorderTopSilver", "BorderTop") & " " & IIf(bColumns(3) OrElse k < dtCol.Rows.Count, "BorderRight", "BorderRightSilver") & " questions'>" & "" & IIf(dblTimeRejected = 0, "&nbsp;", strAnchor & Format(dblTimeRejected, "##,##0;(##,###)")) & "</a></td>")
                            End If

                            If bColumns(3) Then
                                strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^3", True)
                                MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='" & IIf(intReportLevel < 3 AndAlso intGroup4Count < 2, "BorderTopSilver", "BorderTop") & " " & IIf(k < dtCol.Rows.Count, "BorderRight", "BorderRightSilver") & " questions'>" & "" & IIf(dblPass = 0, "&nbsp;", strAnchor & Format(dblPass, "##,##0;(##,###)")) & "</a></td>")
                            End If
                        Next
                        MISReportFx.PutValue(intMode, "</tr>")
                        ' -------------------------------------------------------------------------

                        ' ---- Skip Records -------------------------------------------------------
                        Do While i < dtTemp.Rows.Count AndAlso Trim(dtTemp.Rows(i).Item("GroupID1")) = Trim(strGroupID1) AndAlso Trim(dtTemp.Rows(i).Item("GroupID2")) = Trim(strGroupID2) AndAlso Trim(dtTemp.Rows(i).Item("GroupID3")) = Trim(strGroupID3) AndAlso Trim(dtTemp.Rows(i).Item("GroupID4")) = Trim(strGroupID4)     ' Detail Loop
                            i += 1
                        Loop
                        intT3Count += 1
                        ' -------------------------------------------------------------------------
                    Loop
                    '' ---- Print Group 3 Footer - Totals --------------------------------------
                    If Trim(strGroupName3) <> "" AndAlso intT3Count > 1 Then
                        strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3)
                        strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^0", intReportLevel > 2)

                        MISReportFx.PutValue(intMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                        MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop " & IIf(intReportLevel < 3, "questext2", "NinePX") & "'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderTop " & IIf(intReportLevel < 3, "questext2", "NinePX") & "'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderTop " & IIf(intReportLevel < 3, "questext2", "NinePX") & "'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='34%' align='left' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel < 3, "questext2", "NinePX") & " Bold'>" & strAnchor & "Sub Total for " & Trim(strGroupName3) & "</a>&nbsp;</td>")

                        ' Print Column Value
                        dblHTTotalNo = 0 : dblHTRejected = 0 : dblHTTimeRejected = 0 : dblHTPass = 0 : dblHTSubAppCount = 0
                        For k = 0 To dtCol.Rows.Count
                            dblTotalNo = 0 : dblRejected = 0 : dblTimeRejected = 0 : dblPass = 0 : dblSubAppCount = 0
                            strAnchorFilter = ""
                            If k < dtCol.Rows.Count Then
                                dblTotalNo = Val(dblT3TotalNo(k))
                                dblRejected = Val(dblT3Rejected(k))
                                dblTimeRejected = Val(dblT3TimeRejected(k))
                                dblPass = Val(dblT3Pass(k))
                                dblSubAppCount = Val(dblT3SubAppCount(k))

                                dblHTTotalNo += dblTotalNo : dblHTRejected += dblRejected : dblHTTimeRejected += dblTimeRejected : dblHTPass += dblPass : dblHTSubAppCount += dblSubAppCount
                                If Trim(dtCol.Rows(k).Item("ColumnName1")) = "" Then Continue For
                                strAnchorFilter = "|" & strXValueSelIdx(3) & "~" & Trim(dtCol.Rows(k).Item("ColumnID1")) & "~" & Trim(dtCol.Rows(k).Item("ColumnName1"))
                            Else
                                dblTotalNo = dblHTTotalNo : dblRejected = dblHTRejected : dblTimeRejected = dblHTTimeRejected : dblPass = dblHTPass : dblSubAppCount = dblHTSubAppCount
                            End If

                            strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3 & strAnchorFilter)
                            strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^0", True)
                            MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTop " & IIf(bColumns(0) OrElse bColumns(1) OrElse bColumns(2) OrElse bColumns(3) OrElse k < dtCol.Rows.Count, "BorderRight", "BorderRightSilver") & " " & IIf(intReportLevel < 3, "questext2", "NinePX") & " Bold'>" & "" & IIf(dblTotalNo = 0, "&nbsp;", strAnchor & Format(dblTotalNo, "##,##0;(##,###)")) & "</a></td>")

                            If bColumns(0) Then
                                strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^2", True)
                                MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTop " & IIf(bColumns(1) OrElse bColumns(2) OrElse bColumns(3) OrElse k < dtCol.Rows.Count, "BorderRight", "BorderRightSilver") & " " & IIf(intReportLevel < 3, "questext2", "NinePX") & " Bold'>" & "" & IIf(dblSubAppCount = 0, "&nbsp;", strAnchor & Format(dblSubAppCount, "##,##0;(##,###)")) & "</a></td>")
                            End If

                            If bColumns(1) Then
                                strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^1", True)
                                MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTop " & IIf(bColumns(2) OrElse bColumns(3) OrElse k < dtCol.Rows.Count, "BorderRight", "BorderRightSilver") & " " & IIf(intReportLevel < 3, "questext2", "NinePX") & " Bold'>" & "" & IIf(dblRejected = 0, "&nbsp;", strAnchor & Format(dblRejected, "##,##0;(##,###)")) & "</a></td>")
                            End If

                            If bColumns(2) Then
                                strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^1", True)
                                MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTop " & IIf(bColumns(3) OrElse k < dtCol.Rows.Count, "BorderRight", "BorderRightSilver") & " " & IIf(intReportLevel < 3, "questext2", "NinePX") & " Bold'>" & "" & IIf(dblTimeRejected = 0, "&nbsp;", strAnchor & Format(dblTimeRejected, "##,##0;(##,###)")) & "</a></td>")
                            End If

                            If bColumns(3) Then
                                strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^3", True)
                                MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTop " & IIf(k < dtCol.Rows.Count, "BorderRight", "BorderRightSilver") & " " & IIf(intReportLevel < 3, "questext2", "NinePX") & " Bold'>" & "" & IIf(dblPass = 0, "&nbsp;", strAnchor & Format(dblPass, "##,##0;(##,###)")) & "</a></td>")
                            End If
                        Next
                        MISReportFx.PutValue(intMode, "</tr>")
                    End If
                    intT2Count += 1
                    ' -------------------------------------------------------------------------
                End While       ' Detail Loop

                '' ---- Print Group 2 Footer - Totals --------------------------------------
                If Trim(strGroupName2) <> "" AndAlso intT2Count > 1 Then
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2)
                    strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^0", intReportLevel > 2)

                    MISReportFx.PutValue(intMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                    MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(intMode, "<td width='36%' colspan = '2' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & "Sub Total for " & Trim(strGroupName2) & "</a>&nbsp;</td>")

                    ' Print Column Value
                    dblHTTotalNo = 0 : dblHTRejected = 0 : dblHTTimeRejected = 0 : dblHTPass = 0 : dblHTSubAppCount = 0
                    For k = 0 To dtCol.Rows.Count
                        dblTotalNo = 0 : dblRejected = 0 : dblTimeRejected = 0 : dblPass = 0 : dblSubAppCount = 0
                        strAnchorFilter = ""
                        If k < dtCol.Rows.Count Then
                            dblTotalNo = Val(dblT2TotalNo(k))
                            dblRejected = Val(dblT2Rejected(k))
                            dblTimeRejected = Val(dblT2TimeRejected(k))
                            dblPass = Val(dblT2Pass(k))
                            dblSubAppCount = Val(dblT2SubAppCount(k))

                            dblHTTotalNo += dblTotalNo : dblHTRejected += dblRejected : dblHTTimeRejected += dblTimeRejected : dblHTPass += dblPass : dblHTSubAppCount += dblSubAppCount
                            If Trim(dtCol.Rows(k).Item("ColumnName1")) = "" Then Continue For
                            strAnchorFilter = "|" & strXValueSelIdx(3) & "~" & Trim(dtCol.Rows(k).Item("ColumnID1")) & "~" & Trim(dtCol.Rows(k).Item("ColumnName1"))
                        Else
                            dblTotalNo = dblHTTotalNo : dblRejected = dblHTRejected : dblTimeRejected = dblHTTimeRejected : dblPass = dblHTPass : dblSubAppCount = dblHTSubAppCount
                        End If

                        strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & strAnchorFilter)
                        strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^0", True)
                        MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTop " & IIf(bColumns(0) OrElse bColumns(1) OrElse bColumns(2) OrElse bColumns(3) OrElse k < dtCol.Rows.Count, "BorderRight", "BorderRightSilver") & " questions Bold'>" & "" & IIf(dblTotalNo = 0, "&nbsp;", strAnchor & Format(dblTotalNo, "##,##0;(##,###)")) & "</a></td>")

                        If bColumns(0) Then
                            strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^2", True)
                            MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTop " & IIf(bColumns(1) OrElse bColumns(2) OrElse bColumns(3) OrElse k < dtCol.Rows.Count, "BorderRight", "BorderRightSilver") & " questions Bold'>" & "" & IIf(dblSubAppCount = 0, "&nbsp;", strAnchor & Format(dblSubAppCount, "##,##0;(##,###)")) & "</a></td>")
                        End If

                        If bColumns(1) Then
                            strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^1", True)
                            MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTop " & IIf(bColumns(2) OrElse bColumns(3) OrElse k < dtCol.Rows.Count, "BorderRight", "BorderRightSilver") & " questions Bold'>" & "" & IIf(dblRejected = 0, "&nbsp;", strAnchor & Format(dblRejected, "##,##0;(##,###)")) & "</a></td>")
                        End If

                        If bColumns(2) Then
                            strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^1", True)
                            MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTop " & IIf(bColumns(3) OrElse k < dtCol.Rows.Count, "BorderRight", "BorderRightSilver") & " questions Bold'>" & "" & IIf(dblTimeRejected = 0, "&nbsp;", strAnchor & Format(dblTimeRejected, "##,##0;(##,###)")) & "</a></td>")
                        End If

                        If bColumns(3) Then
                            strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^3", True)
                            MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTop " & IIf(k < dtCol.Rows.Count, "BorderRight", "BorderRightSilver") & " questions Bold'>" & "" & IIf(dblPass = 0, "&nbsp;", strAnchor & Format(dblPass, "##,##0;(##,###)")) & "</a></td>")
                        End If
                    Next
                    MISReportFx.PutValue(intMode, "</tr>")
                End If
                intT1Count += 1
                ' -------------------------------------------------------------------------
            Loop       ' Group Loop
            ' ---- Print Group 1 Footer - Totals --------------------------------------
            If Trim(strGroupName1) <> "" And intT1Count > 1 Then
                strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1)
                strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^0", intReportLevel > 2)

                MISReportFx.PutValue(intMode, "<tr class='yellow'>")
                MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                MISReportFx.PutValue(intMode, "<td colspan='3' width='38%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & "Total for " & Trim(strGroupName1) & "</a>&nbsp;</td>")

                ' Print Column Value
                dblHTTotalNo = 0 : dblHTRejected = 0 : dblHTTimeRejected = 0 : dblHTPass = 0 : dblHTSubAppCount = 0
                For k = 0 To dtCol.Rows.Count
                    dblTotalNo = 0 : dblRejected = 0 : dblTimeRejected = 0 : dblPass = 0 : dblSubAppCount = 0
                    strAnchorFilter = ""
                    If k < dtCol.Rows.Count Then
                        dblTotalNo = Val(dblT1TotalNo(k))
                        dblRejected = Val(dblT1Rejected(k))
                        dblTimeRejected = Val(dblT1TimeRejected(k))
                        dblPass = Val(dblT1Pass(k))
                        dblSubAppCount = Val(dblT1SubAppCount(k))

                        dblHTTotalNo += dblTotalNo : dblHTRejected += dblRejected : dblHTTimeRejected += dblTimeRejected : dblHTPass += dblPass : dblHTSubAppCount += dblSubAppCount
                        If Trim(dtCol.Rows(k).Item("ColumnName1")) = "" Then Continue For
                        strAnchorFilter = "|" & strXValueSelIdx(3) & "~" & Trim(dtCol.Rows(k).Item("ColumnID1")) & "~" & Trim(dtCol.Rows(k).Item("ColumnName1"))
                    Else
                        dblTotalNo = dblHTTotalNo : dblRejected = dblHTRejected : dblTimeRejected = dblHTTimeRejected : dblPass = dblHTPass : dblSubAppCount = dblHTSubAppCount
                    End If

                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & strAnchorFilter)
                    strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^0", True)
                    MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTop " & IIf(bColumns(0) OrElse bColumns(1) OrElse bColumns(2) OrElse bColumns(3) OrElse k < dtCol.Rows.Count, "BorderRight", "BorderRightSilver") & " questions Bold'>" & "" & IIf(dblTotalNo = 0, "&nbsp;", strAnchor & Format(dblTotalNo, "##,##0;(##,###)")) & "</a></td>")

                    If bColumns(0) Then
                        strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^2", True)
                        MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTop " & IIf(bColumns(1) OrElse bColumns(2) OrElse bColumns(3) OrElse k < dtCol.Rows.Count, "BorderRight", "BorderRightSilver") & " questions Bold'>" & "" & IIf(dblSubAppCount = 0, "&nbsp;", strAnchor & Format(dblSubAppCount, "##,##0;(##,###)")) & "</a></td>")
                    End If

                    If bColumns(1) Then
                        strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^1", True)
                        MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTop " & IIf(bColumns(2) OrElse bColumns(2) OrElse k < dtCol.Rows.Count, "BorderRight", "BorderRightSilver") & " questions Bold'>" & "" & IIf(dblRejected = 0, "&nbsp;", strAnchor & Format(dblRejected, "##,##0;(##,###)")) & "</a></td>")
                    End If

                    If bColumns(2) Then
                        strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^1", True)
                        MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTop " & IIf(bColumns(3) OrElse k < dtCol.Rows.Count, "BorderRight", "BorderRightSilver") & " questions Bold'>" & "" & IIf(dblTimeRejected = 0, "&nbsp;", strAnchor & Format(dblTimeRejected, "##,##0;(##,###)")) & "</a></td>")
                    End If

                    If bColumns(3) Then
                        strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^3", True)
                        MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTop " & IIf(k < dtCol.Rows.Count, "BorderRight", "BorderRightSilver") & " questions Bold'>" & "" & IIf(dblPass = 0, "&nbsp;", strAnchor & Format(dblPass, "##,##0;(##,###)")) & "</a></td>")
                    End If
                Next
                MISReportFx.PutValue(intMode, "</tr>")
            End If
            ' -------------------------------------------------------------------------
        End While       ' Group Loop

        ' ---- Print Summary - Grand Totals ---------------------------------------
        strGroupString = ""
        strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^0", intReportLevel > 2)
        MISReportFx.PutValue(intMode, "<tr class='silver'>")
        MISReportFx.PutValue(intMode, "<td colspan='4' width='40%' align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & strAnchor & "Grand Total</a>&nbsp;</td>")

        ' Print Column Value
        dblHTTotalNo = 0 : dblHTRejected = 0 : dblHTTimeRejected = 0 : dblHTPass = 0 : dblHTSubAppCount = 0
        For k = 0 To dtCol.Rows.Count
            dblTotalNo = 0 : dblRejected = 0 : dblTimeRejected = 0 : dblPass = 0 : dblSubAppCount = 0
            strAnchorFilter = ""
            If k < dtCol.Rows.Count Then
                dblTotalNo = Val(dblGTotalNo(k))
                dblRejected = Val(dblGRejected(k))
                dblTimeRejected = Val(dblGTimeRejected(k))
                dblPass = Val(dblGPass(k))
                dblSubAppCount = Val(dblGSubAppCount(k))

                dblHTTotalNo += dblTotalNo : dblHTRejected += dblRejected : dblHTTimeRejected += dblTimeRejected : dblHTPass += dblPass : dblHTSubAppCount += dblSubAppCount
                If Trim(dtCol.Rows(k).Item("ColumnName1")) = "" Then Continue For
                strAnchorFilter = strXValueSelIdx(3) & "~" & Trim(dtCol.Rows(k).Item("ColumnID1")) & "~" & Trim(dtCol.Rows(k).Item("ColumnName1"))
            Else
                dblTotalNo = dblHTTotalNo : dblRejected = dblHTRejected : dblTimeRejected = dblHTTimeRejected : dblPass = dblHTPass : dblSubAppCount = dblHTSubAppCount
            End If

            strGroupString = MISReportFx.GetGroupString(strAnchorFilter)
            strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^0", True)
            MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTopSilver BorderBottomSilver " & IIf(bColumns(0) OrElse bColumns(1) OrElse bColumns(2) OrElse bColumns(3) OrElse k < dtCol.Rows.Count, "BorderRightWhite", "BorderRightSilver") & " questions Bold'>" & "" & IIf(dblTotalNo = 0, "&nbsp;", strAnchor & Format(dblTotalNo, "##,##0;(##,###)")) & "</a></td>")

            If bColumns(0) Then
                strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^2", True)
                MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTopSilver BorderBottomSilver " & IIf(bColumns(1) OrElse bColumns(2) OrElse bColumns(3) OrElse k < dtCol.Rows.Count, "BorderRightWhite", "BorderRightSilver") & " questions Bold'>" & "" & IIf(dblSubAppCount = 0, "&nbsp;", strAnchor & Format(dblSubAppCount, "##,##0;(##,###)")) & "</a></td>")
            End If

            If bColumns(1) Then
                strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^1", True)
                MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTopSilver BorderBottomSilver " & IIf(bColumns(2) OrElse bColumns(3) OrElse k < dtCol.Rows.Count, "BorderRightWhite", "BorderRightSilver") & " questions Bold'>" & "" & IIf(dblRejected = 0, "&nbsp;", strAnchor & Format(dblRejected, "##,##0;(##,###)")) & "</a></td>")
            End If

            If bColumns(2) Then
                strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^1", True)
                MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTopSilver BorderBottomSilver " & IIf(bColumns(3) OrElse k < dtCol.Rows.Count, "BorderRightWhite", "BorderRightSilver") & " questions Bold'>" & "" & IIf(dblTimeRejected = 0, "&nbsp;", strAnchor & Format(dblTimeRejected, "##,##0;(##,###)")) & "</a></td>")
            End If

            If bColumns(3) Then
                strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^3", True)
                MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTopSilver BorderBottomSilver " & IIf(k < dtCol.Rows.Count, "BorderRightWhite", "BorderRightSilver") & " questions Bold'>" & "" & IIf(dblPass = 0, "&nbsp;", strAnchor & Format(dblPass, "##,##0;(##,###)")) & "</a></td>")
            End If
        Next
        MISReportFx.PutValue(intMode, "</tr>")
        ' -------------------------------------------------------------------------
        MISReportFx.PutValue(intMode, "</table><br /><br /><br />")
    End Sub

    Public Sub FormatReportColumn(ByVal intMode As Integer)
        Dim strRow1, strRow2, strColumnHeading As String
        Dim intCol, i As Integer

        intCol = 1 + IIf(bColumns(0), 1, 0) + IIf(bColumns(1), 1, 0) + IIf(bColumns(2), 1, 0) + IIf(bColumns(3), 1, 0)
        intTotalColumn = 4 + (dtCol.Rows.Count * intCol) + intCol

        strColumnHeading = ""
        If Trim(strXCaption(0)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(2))
        strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & "Activity"
        strCountType = IIf(Val(arrParamString(26)) > 0, "Item", "SMS")

        MISReportFx.PutValue(intMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")

        ' -- Print Period ---------------------------------------------------------
        strValue = "For the Period From " & dtDate1.ToString("dd-MMM-yyyy") & " Till " & dtDate2.ToString("dd-MMM-yyyy")
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td colspan='" & intTotalColumn & "' align='left' valign='middle' class='questext2 Bold'>&nbsp;" & Trim(strValue) & "</td>")
        MISReportFx.PutValue(intMode, "</tr>")
        ' -------------------------------------------------------------------------

        ' ---- Print Particulars Column -------------------------------------------
        strRow1 = "<tr>" & vbNewLine _
            & "<td nowrap colspan='4' rowspan='" & IIf(intCol > 1, 2, 1) & "' width='25%' align='center' valign='middle' class='silver BorderLeftSilver BorderTopSilver BorderRightWhite questext2 Bold'>" & vbNewLine _
            & "<big>" & strColumnHeading & "</big></td>" & vbNewLine
        strRow2 = "<tr>" & vbNewLine
        ' -------------------------------------------------------------------------

        ' ---- Print Dynamic Columns ----------------------------------------------
        For i = 0 To dtCol.Rows.Count
            If i < dtCol.Rows.Count Then
                strValue = Trim(dtCol.Rows(i).Item("ColumnName1"))
            Else
                strValue = "Total"
            End If

            If Trim(strValue) = "" Then Continue For
            strRow1 &= "<td nowrap colspan='" & intCol & "' width='" & intCol & "%' align='center' valign='middle' class='silver BorderTopSilver " & IIf(i < dtCol.Rows.Count, "BorderRightWhite", "BorderRightSilver") & " questext2 Bold'>" & strValue & "</td>" & vbNewLine

            strRow2 &= "<td nowrap width='1%' align='center' valign='middle' class='silver BorderTopSilver " & IIf(bColumns(0) OrElse bColumns(1) OrElse bColumns(2) OrElse bColumns(3) OrElse i < dtCol.Rows.Count, "BorderRightWhite", "BorderRightSilver") & " questext2 Bold'>No of <br/>" & strCountType & IIf(i < dtCol.Rows.Count, "", " + Activity") & "</td>" & vbNewLine
            If bColumns(0) Then strRow2 &= "<td nowrap width='1%' align='center' valign='middle' class='silver BorderTopSilver " & IIf(bColumns(1) OrElse bColumns(2) OrElse bColumns(3) OrElse i < dtCol.Rows.Count, "BorderRightWhite", "BorderRightSilver") & " questext2 Bold'>No. of<br/>" & strCountType & IIf(i < dtCol.Rows.Count, "", " + Activity") & "<br/>Submitted</td>" & vbNewLine
            If bColumns(1) Then strRow2 &= "<td nowrap width='1%' align='center' valign='middle' class='silver BorderTopSilver " & IIf(bColumns(2) OrElse bColumns(3) OrElse i < dtCol.Rows.Count, "BorderRightWhite", "BorderRightSilver") & " questext2 Bold'>" & strCountType & IIf(i < dtCol.Rows.Count, "", " + Activity") & "<br/>Rejected</td>" & vbNewLine
            If bColumns(2) Then strRow2 &= "<td nowrap width='1%' align='center' valign='middle' class='silver BorderTopSilver " & IIf(bColumns(3) OrElse i < dtCol.Rows.Count, "BorderRightWhite", "BorderRightSilver") & " questext2 Bold'>No Of Time<br/>Rejected</td>" & vbNewLine
            If bColumns(3) Then strRow2 &= "<td nowrap width='1%' align='center' valign='middle' class='silver BorderTopSilver " & IIf(i < dtCol.Rows.Count, "BorderRightWhite", "BorderRightSilver") & " questext2 Bold'>Pass<br/>Count</td>" & vbNewLine
        Next
        ' -------------------------------------------------------------------------

        strRow1 &= "</tr>" & vbNewLine
        strRow2 &= "</tr>" & vbNewLine

        MISReportFx.PutValue(intMode, strRow1)
        If intCol > 1 Then MISReportFx.PutValue(intMode, strRow2)
    End Sub

    Private Function GetAnchorString(ByVal strReplaceValue As String, ByVal strSlabValue As String, Optional ByVal blnDetail As Boolean = True) As String
        Dim strAnchorString, strDrillParamInfo, strDrillParamText, strDrillFullText As String

        If MISReportFx.OpenMode > 5 Then Return ""

        ' ---- Initialize Values for Drill ----------------------------------------
        strDrillParamInfo = "" : strDrillParamText = "" : strDrillFullText = ""
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        If Not blnDetail Then
            If Val(strXValueIdx(0)) < 1 And Val(strXValueIdx(1)) < 1 Then
                strReplaceValue &= IIf(Trim(strReplaceValue) = "", "", "|") _
                    & "33~" & strXValueIdx(2) & "|34~$$NEXTLEVEL$$"
            ElseIf Val(strXValueIdx(0)) < 1 Then
                strReplaceValue &= IIf(Trim(strReplaceValue) = "", "", "|") _
                    & "33~" & strXValueIdx(1) & "|34~" & strXValueIdx(2) & "|35~$$NEXTLEVEL$$"
            Else
                blnDetail = True
            End If
        End If
        strReplaceValue &= IIf(Trim(strReplaceValue) = "", "", "|")

        '---- Make String for Qualtiy Calander ------------------------------------
        If blnDetail Then strReplaceValue &= "0~016|23~|26~|27~|33~|34~|35~|58~" & Trim(strSlabValue) & "|61~|62~|63~|64~|80~"
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = MISReportFx.GetParamString2Drill(strReplaceValue, strDrillParamText)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        If blnDetail Then
            strAnchorString = "<a class='questions' href='javascript:CallForm(" & Chr(34) & "REP" & Chr(34) & ", " _
               & Chr(34) & "016" & Chr(34) & ", " _
               & Chr(34) & "401036000" & Chr(34) & ", " _
               & Chr(34) & Replace(Replace(strDrillParamInfo, "#", "%23"), "&", "%26") & Chr(34) & ", " _
               & Chr(34) & Replace(Replace(strDrillParamText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
               & Chr(34) & Replace(Replace(strDrillFullText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
               & Chr(34) & "" & Chr(34) & ", " & Chr(34) & "1" & Chr(34) & ")'>"
        Else
            strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & "0" & Chr(34) & ", " _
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
    Private Function GenerateSampleRejectionCountQuery() As String
        Dim strQry, strWhere, strView1, strView2 As String
        strWhere = ""
        ' =================== Where Clause ========================================================================

        ' -- Activity Status ----------------------------------------------
        If iActivityStatus > 0 Then strWhere &= " And SmplTnA.ActualDt IS " & IIf(iActivityStatus < 2, " NOT ", " ") & " NULL"
        ' -----------------------------------------------------------------

        ' -- Period -------------------------------------------------------
        Select Case Val(arrParamString(24))
            Case 1, 2, 3, 4, 5, 98, 99           ' 1 - Request Date; 2 - Original Request Date; 3 - Required By Date; 4 - Vendor's Target Date; 5 - T & A End Date; 98 - Date of Modified; 99 - Date of Creation
                strValue = IIf(Val(arrParamString(24)) = 99, "recAddDt", IIf(Val(arrParamString(24)) = 98, "recDt", IIf(Val(arrParamString(24)) = 5, "TnAEndDt", IIf(Val(arrParamString(24)) = 4, "VendorTargetDt", IIf(Val(arrParamString(24)) = 3, "ReqdDt", IIf(Val(arrParamString(24)) = 2, "RecvdDt", "RqstDt"))))))
                strWhere &= " And SR." & strValue & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    " And DateAdd(d, -1, SR." & strValue & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "

            Case 41, 42           ' 41 - Order Projection; 42 - Shipment Projection
                strValue = IIf(Val(arrParamString(24)) = 42, "ExpOrderShipDt", "ExpOrderDt")
                If Trim(arrParamString(2)) <> "" Then strWhere &= " And SR." & strValue & " is not null AND SR." & strValue & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " "
                If Trim(arrParamString(3)) <> "" Then strWhere &= " And SR." & strValue & " is not null AND DateAdd(d, -1, SR." & strValue & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "

            Case 81, 82           ' 81 - Approved; 82 - Archieved
                strValue = IIf(Val(arrParamString(24)) = 82, "'50', '65'", "'20'")
                strWhere &= " And SR.Status in (" & strValue & ") " & _
                    "       And SR.recStatusDt >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    "       And DateAdd(d, -1, SR.recStatusDt) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & ""


            Case 60, 61                         ' 60 - Date of Cancellation; 61 - Date of Recontinue 
                strValue = " RecStatusDt"
                strWhere &= " And SR." & strValue & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    "       And DateAdd(d, -1, SR." & strValue & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & "" & _
                    "       And  " & IIf(Val(arrParamString(24)) = 60, "SR.Status='65'", "SR.Status='00' And ISNULL(gdRecontinueReasonSR.MainDescr,SR.SRCancelReasonDescr) <>'' ") & ""
            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Period -------------------------------------------------        
        ' =========================================================================================================

        ' =================== Build View's ========================================================================
        strView1 = " SELECT DISTINCT " & _
            " " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, " & _
            " " & IIf(Trim(strXValueIDs(3)) = "", "''", Trim(strXValueIDs(3))) & " As ColumnID1, " & _
            " " & IIf(Trim(strXValue(3)) = "", "''", Trim(strXValue(3))) & " As ColumnName1, " & _
            " SmplTnA.ActivityID As GroupID4, ISNULL(gdAct.MainDescr,'') As GroupName4, ISNULL(gmSq.SeqNo, 99999) As GroupSeq4, " & _
            " " & IIf(Val(arrParamString(26)) > 0, "SR.ItemID", "SR.pRowID") & " AS CountID, " & _
            " SmplTnA.ActualDt, SmplTnA.StartActualDt " & _
            " FROM SmplTnA " & _
            " INNER JOIN SampleRqstHdr SR on SR.pRowID = SmplTnA.SRID " & _
            " INNER JOIN GenMst gdAct on gdAct.pGenRowID = SmplTnA.ActivityID " & _
            " LEFT JOIN GenMst gdSeason on gdSeason.pGenRowID = SR.SeasonID " & _
            " LEFT JOIN SubTeamHeader sh on sh.pRowID = SR.MRTeam " & _
            " LEFT JOIN TeamHdr th on th.pRowID = SR.TeamID  " & _
            " LEFT JOIN ItemMst on ItemMst.pRowID = SR.ItemID " & _
            " LEFT JOIN (SELECT d.ActivityID, MAX(d.SeqNo) As SeqNo " & _
            "               FROM TnAInspecRoute d " & _
            "               INNER JOIN TnAMasterRoute h on h.pRowID = d.TnAHdrID " & _
            "               WHERE h.ActivityCalendarType = 10 AND d.ActivityID is not null " & _
            "               GROUP BY d.ActivityID" & _
            "           ) gmSq on gmSq.ActivityID = SmplTnA.ActivityID " & _
            " " & strJoinON & " " & _
            " WHERE gdAct.numVal3 = 2 " & _
            "       " & strWhere & " " & strAddOnWhere & " "

        strView1 = " SELECT v1.GroupID1, v1.GroupName1, v1.GroupID2, v1.GroupName2, v1.GroupID3, v1.GroupName3, v1.GroupID4, v1.GroupSeq4, v1.GroupName4, v1.ColumnID1, v1.ColumnName1, v1.CountID, " & _
           " MAX(CASE WHEN v1.ActualDt IS NOT NULL THEN 1 ELSE 0 END) As PassCount, MAX(CASE WHEN v1.StartActualDt IS NOT NULL THEN 1 ELSE 0 END) As SubAppCount " & _
           " FROM (" & strView1 & ") v1 " & _
           " GROUP BY v1.GroupID1, v1.GroupName1, v1.GroupID2, v1.GroupName2, v1.GroupID3, v1.GroupName3, v1.GroupID4, v1.GroupSeq4, v1.GroupName4, v1.ColumnID1, v1.ColumnName1, v1.CountID "

        strView2 = " SELECT DISTINCT " & _
            " " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValueIDs(3)) = "", "''", Trim(strXValueIDs(3))) & " As ColumnID1, " & _
            " SmplTnA.ActivityID As GroupID4, " & _
            " " & IIf(Val(arrParamString(26)) > 0, "SR.ItemID", "SR.pRowID") & " AS CountID, " & _
            " dbo.CDate(TnARev.recDt) As RejectDt " & _
            " FROM SmplTnA " & _
            " INNER JOIN SampleRqstHdr SR on SR.pRowID = SmplTnA.SRID " & _
            " INNER JOIN GenMst gdAct on gdAct.pGenRowID = SmplTnA.ActivityID " & _
            " INNER JOIN SmplTnATargetRevision TnARev on TnARev.SmplTnAID = SmplTnA.pRowID " & _
            " LEFT JOIN GenMst gdSeason on gdSeason.pGenRowID = SR.SeasonID " & _
            " LEFT JOIN SubTeamHeader sh on sh.pRowID = SR.MRTeam " & _
            " LEFT JOIN TeamHdr th on th.pRowID = SR.TeamID  " & _
            " " & strJoinON & " " & _
            " WHERE gdAct.numVal3 = 2 AND TnARev.recStatus > 0 " & _
            "        " & strWhere & " " & strAddOnWhere & " "

        strView2 = " SELECT v2.GroupID1, v2.GroupID2, v2.GroupID3, v2.GroupID4, v2.ColumnID1, v2.CountID, " & _
           " Count(*) As RejectCount" & _
           " FROM (" & strView2 & ") v2 " & _
           " GROUP BY v2.GroupID1, v2.GroupID2, v2.GroupID3, v2.GroupID4, v2.ColumnID1, v2.CountID"
        ' =========================================================================================================

        ' =================== Compress Data =======================================================================
        strQry = " SELECT v3.GroupID1, v3.GroupName1, v3.GroupID2, v3.GroupName2, v3.GroupID3, v3.GroupName3, v3.GroupID4, v3.GroupSeq4, v3.GroupName4, v3.ColumnID1, v3.ColumnName1," & _
           " COUNT(*) As TotalNo, SUM(v3.PassCount) As PassCount, " & _
           " (SUM(v3.SubAppCount) + SUM(CASE WHEN ISNULL(v4.GroupID4,'') <> '' THEN 1 ELSE 0 END)) As SubAppCount, " & _
           " SUM(CASE WHEN ISNULL(v4.GroupID4,'') <> '' THEN 1 ELSE 0 END) As RejectionCount, ISNULL(Sum(v4.RejectCount),0) As TimeRejectionCount " & _
           " FROM (" & strView1 & ") v3 " & _
           " LEFT JOIN (" & strView2 & ") v4 on v3.GroupID1 = v4.GroupID1 AND v3.GroupID2 = v4.GroupID2  AND v3.GroupID3 = v4.GroupID3 AND v3.GroupID4 = v4.GroupID4 AND v3.ColumnID1 = v4.ColumnID1 AND v3.CountID = v4.CountID " & _
           " GROUP BY v3.GroupID1, v3.GroupName1, v3.GroupID2, v3.GroupName2, v3.GroupID3, v3.GroupName3, v3.GroupID4, v3.GroupSeq4, v3.GroupName4, v3.ColumnID1, v3.ColumnName1" & _
           " ORDER BY v3.GroupName1, v3.GroupName2, v3.GroupName3, v3.GroupSeq4, v3.GroupName4, v3.ColumnName1 "
        ' =========================================================================================================

        Return strQry
    End Function

    Private Function GetAdditionalCriteria() As String
        Dim strSelQry As String
        strSelQry = ""
        ' -- Team Filter ---------------------------------------------------
        If MISReportFx.ContactType = 1 Then          ' Customer
            strSelQry &= " And SR.CustomerID = '" & MISReportFx.ContactID & "' "
            If Trim(MISReportFx.AssoContactID) <> "" Then strSelQry &= " And SR.CustBuyerID = '" & Trim(MISReportFx.AssoContactID) & "' "
        ElseIf MISReportFx.ContactType = 2 Then      ' Vendor
            strSelQry &= " And SR.VendorID = '" & MISReportFx.ContactID & "' "
            If Trim(MISReportFx.AssoContactID) <> "" Then strSelQry &= " And SR.VenMerchID = '" & Trim(MISReportFx.AssoContactID) & "' "
        ElseIf Val(arrParamString(25)) <> 49 Then
            strSelQry &= "   And Convert(int,ISNULL((Select Min(Case UserTeams.UserType When '05' Then '00' Else UserTeams.UserType End) From UserTeams " & _
                "           Where (UserTeams.UserType = '05' " & _
                "               Or UserTeams.UserType+'|'+UserTeams.SubTeamID in ('00|'+SR.TeamID, '01|'+SR.MRTeam, '02|'+ISNULL(SR.LRID, ''), '03|'+ISNULL(SR.QRID,''), '04|'+ISNULL(SR.QPAID, '')) ) " & _
                "           And UserTeams.UserID = '" & MISReportFx.UserID & "'),'-1')) >= 0 "
        End If
        If Val(arrParamString(25)) <> 49 Then strSelQry &= " AND ISNULL(SR.MRTeam,'') <> '' "
        ' -- End - Team Filter ---------------------------------------------

        ' -- Filter History Out --------------------------------------------
        strSelQry &= " And SR.pRowID in (Select Top 1 s1.pRowID " & _
            "               From SampleRqstHdr s1 " & _
            "               Where s1.CustomerID = SR.CustomerID And s1.VendorID = SR.VendorID " & _
            "                   And s1.ItemID = SR.ItemID And ISNULL(s1.ColorID,'') = ISNULL(SR.ColorID,'') " & _
            "               Order by s1.Status Asc, s1.pRowID Desc ) "
        ' -- End - Filter History Out --------------------------------------

        ' -- SR Status -------------------------------------------
        Select Case Val(arrParamString(25))
            Case 0        ' Open
                strSelQry &= " And SR.Status = '00' "
            Case 2        ' Archieve
                strSelQry &= " And (SR.Status = '50' or SR.Status = '65') "
            Case 3        ' Approved
                strSelQry &= " And SR.Status = '20' "
            Case 4        ' Cancel
                strSelQry &= " And SR.Status = '50' "
            Case 7        ' All Samples, but not cancelled
                strSelQry &= " And SR.Status <> '65' "
            Case 49        ' Pending to Allocate
                strSelQry &= " And SR.MRTeam is null "
            Case 12, 14, 16        ' 12 - Price Okay, but No PO; 14 - PO Received; 16 - Active POs
                If Val(arrParamString(25)) = 12 Then strSelQry &= " And ISNULL(SR.IsPriceOkay,0) > 0 "
                strValue1 = "0,20,70" & IIf(Val(arrParamString(25)) = 16, "", ",65")
                strSelQry &= " And SR.ItemID " & IIf(Val(arrParamString(25)) = 12, " NOT IN ", " IN ") & " " & _
                    "           (SELECT POItemDtl.ItemID FROM POItemDtl " & _
                    "               INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                    "               INNER JOIN POHdr on POHdr.pRowID = POItemHdr.POID " & _
                    "               WHERE POItemDtl.ItemID = SR.ItemID AND POHdr.CustomerID = SR.CustomerID " & _
                    "                   AND CONVERT(int,POHdr.Status) IN (" & strValue1 & ") AND POItemHdr.Status IN (" & strValue1 & ") " & _
                    "           ) "
            Case 18         ' 18 - Season Changed
                strSelQry &= " And ISNULL(SR.POSeasonID,'') <> '' AND ISNULL(SR.POSeasonID,'') <> ISNULL(SR.SeasonID,'') "
            Case Else        'All
        End Select
        ' -- End - SR Status -------------------------------------

        ' -- Selection Criteria --------------------------------------------
        ' Customer; Buyer; Department; Customer Country
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("SR.CustomerID", arrParamString(81))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("SR.CustBuyerID", arrParamString(83))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("SR.CustDeptID", arrParamString(84))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(85), "SR.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
                                " Where aAddr.AssoID = SR.CustomerID And aAddr.AddrType = '01' ##WHERE##)")

        ' Vendor; Vendor Country; Vendor Zone
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("SR.VendorID", arrParamString(82))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(87)), "SR.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
                                " Where aAddr.AssoID = SR.VendorID And aAddr.AddrType = '01' ##WHERE## )")
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.ZoneID", arrParamString(88), "SR.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
                                " Where aAddr.AssoID = SR.VendorID And aAddr.AddrType = '01' ##WHERE##)")

        ' Product Category
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.chrVal1", arrParamString(89), "ItemMst.ProdID in (Select gdProd.pGenRowID From GenMst gdProd " & _
                                " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
                                " Where gdProd.pGenRowID = ItemMst.ProdID ##WHERE##)")

        ' Product Sub - Category
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdProd.chrVal3", arrParamString(90), "ItemMst.ProdID in (Select gdProd.pGenRowID From GenMst gdProd " & _
                                " Where gdProd.pGenRowID = ItemMst.ProdID ##WHERE##)")

        ' Product
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItemMst.ProdID", Trim(arrParamString(91)))

        ' Division; MR;
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("SR.TeamID", arrParamString(92))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("SR.MRTeam", arrParamString(93))

        ' Season; Theme;
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("SR.SeasonID", arrParamString(97))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("SR.ThemeID", arrParamString(100))

        ' PO Season
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("SR.POSeasonID", Trim(arrParamString(101)))

        ' Season + Part
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ISNULL(SR.SeasonID,ItemMst.SeasonID) + ')SI(' + ISNULL(ItemMst.IntroCode2,'')", Trim(arrParamString(102)))

        ' Brand
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItemMst.BrandID", Trim(arrParamString(103)))

        ' Classification
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItemMst.ClassificationID", Trim(arrParamString(104)))

        ' Base Material Category
        strValue = "ItemMst.pRowID in (Select ItmMat.ItemID From vwItemMstMaterials ItmMat " & _
            " Inner Join MaterialMst mm On mm.pRowID = ItmMat.MaterialID " & _
            " Where ItmMat.ItemID = ItemMst.pRowID ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("mm.CategoryID", arrParamString(105), strValue)

        ' Base Material
        strValue = "ItemMst.pRowID in (Select ItmMat.ItemID From vwItemMstMaterials ItmMat " & _
            " Where ItmMat.ItemID = ItemMst.pRowID ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItmMat.MaterialID", Trim(arrParamString(106)), strValue)

        ' Activity
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("SmplTnA.ActivityID", Trim(arrParamString(107)))

        ' Responsibility
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("SmplTnA.recUser", Trim(arrParamString(108)))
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
        strXValueIdx(3) = Val(arrParamString(39))     ' 18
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

        ' -- Work on XValue 4 ----------------------------------------------
        colXValue = MISReportFx.GetXValueSample(Val(strXValueIdx(3)), 0, 0, 3)
        strXCaption(3) = Trim(colXValue.Item("XValueCaption"))
        strXValue(3) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(3) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(3) = MISReportFx.GetXValueMapping(Val(strXValueIdx(3)))
        ' ------------------------------------------------------------------

        ' -- Make Row Data String ------------------------------------------
        strRowDataString = ""
        If Val(strXValueIdx(0)) > 0 Then strRowDataString &= "__" & strXValueIdx(0) & "__"
        If Val(strXValueIdx(1)) > 0 Then strRowDataString &= "__" & strXValueIdx(1) & "__"
        If Val(strXValueIdx(2)) > 0 Then strRowDataString &= "__" & strXValueIdx(2) & "__"
        If Val(strXValueIdx(3)) > 0 Then strRowDataString &= "__" & strXValueIdx(3) & "__"
        ' ------------------------------------------------------------------

        Return strSRJoinON
    End Function
#End Region
End Class
