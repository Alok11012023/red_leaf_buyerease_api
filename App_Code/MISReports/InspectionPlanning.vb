Imports Microsoft.VisualBasic

Public Class InspectionPlanning
    Private MISReportFx As MISReports
    Private ds As DataSet
    Private dtTemp, dtHdrCol, dtUserColumnHdr As DataTable

    Private arrParamString(), arrParamText(), arrMoreParamInfo(), strXCaption(3), strXValue(3), strXValueIDs(3), strXValueSeq(3), strXValueIdx(3), strXValueSelIdx(3), strRowDataString, arrDaysSlab() As String
    Private strJoinON, strAddOnWhere, strSpecialSelCriteria, strColumnCaptionForValue, strValueFormat, strValue, strValue1, arrInclude() As String
    Private intTotalColumn, intReportLevel, iActivityStatus, iActivityCriteria As Int16
    Private dtDate1, dtDate2 As Date
    Private blnShowPage, blnShowTotal, bSingleSelection As Boolean
    Private blnPrintDetail, IsInspection, IsPOTnA, IsCompliance, bColumns(5) As Boolean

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

        ' ------- Check If Detailed Or Summary -----------------------
        blnPrintDetail = Val(arrParamString(38)) > 5
        ' ------------------------------------------------------------

        ' ---- Populate Include --------------------------------------
        strValue = "" : bColumns(3) = True : bColumns(4) = True
        If Val(arrParamString(61)) > 0 Then bColumns(0) = True
        If Val(arrParamString(62)) > 0 Then bColumns(1) = True
        If Val(arrParamString(63)) > 0 Then bColumns(2) = True
        If (Val(arrParamString(61)) + Val(arrParamString(62)) + Val(arrParamString(63))) < 1 Then bColumns(0) = True
        If (Val(arrParamString(61)) + Val(arrParamString(62)) + Val(arrParamString(63))) < 2 Then bColumns(3) = False
        ' ------------------------------------------------------------

        ' -- Identify Data To Include --------------------------------
        IsInspection = True : IsPOTnA = True : IsCompliance = True

        If Trim(arrParamString(110)) <> "" Then
            If InStr(arrParamString(110), "(INS)") < 1 Then IsInspection = False
            If InStr(arrParamString(110), "(TNA)") < 1 Then IsPOTnA = False
            If InStr(arrParamString(110), "(COMP)") < 1 Then IsCompliance = False
        End If
        ' ------------------------------------------------------------
        ' =========================================================================================================
    End Sub

    Public Sub GenerateMISReport()
        Dim strQry As String
        Dim dr() As DataRow
        ' ============== Fetch Data ======================================================================
        MISReportFx.ProcessMessage = "Retrieving Data.."

        ' ---- Build Query ----------------------------------------------
        If blnPrintDetail Then
        Else : strQry = BuildQuery()
        End If
        ' ---------------------------------------------------------------

        ' -- Execute Query ----------------------------------------------
        Try
            If blnPrintDetail Then
                dtTemp = BuildDTDetailed()
            Else
                ds = MISReportFx.CommonFxn.GetData(strQry)
                dtTemp = ds.Tables(0)

                dr = dtTemp.Select("(ScheduleCount + REPlanCount + CompleteCount) > 0", "Date")
                If dr.Length > 0 Then
                    dtHdrCol = dr.CopyToDataTable().DefaultView.ToTable(True, "Date")
                Else
                    dtHdrCol = New DataTable()
                End If
            End If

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
        If blnPrintDetail Then
            GenerateDetails(MISReportFx.OpenMode)
        Else : GenerateSummary(MISReportFx.OpenMode)
        End If
        ' ---------------------------------------------------------------

        ' -- Build Selection Criteria String -------------------------------
        strValue = BuildSelectionCriteriaMIS()
        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        ' ------------------------------------------------------------------

    End Sub

#Region " Summary & Statistics "
    Private Sub GenerateSummary(ByVal intMode As Integer)
        ' -- Format Report ----------------------------------------------
        Dim strColumnHeading, strValue As String
        Dim i, j, k, intT1Count, intT2Count, intGroup3Count, iColSpan As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strShow, strAnchorDetail, strGroupString, sClass, strVal As String
        Dim blnGroup1Printed, blnGroup2Printed As Boolean

        Dim dblPrev, dblSchedule, dblNotComplete, dblComplete, dblTotal As Double
        Dim dblT2Prev, dblT2Schedule(), dblT2NotComplete(), dblT2Complete() As Double
        Dim dblT1Prev, dblT1Schedule(), dblT1NotComplete(), dblT1Complete() As Double
        Dim dblGTPrev, dblGSchedule(), dblGNotComplete(), dblGComplete() As Double
        Dim drCol() As DataRow

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 Then Exit Sub
        ' -------------------------------------------------------------------------

        FormatReportColumn(intMode)

        i = 0 : j = 0 : dblGTPrev = 0 : ReDim dblGSchedule(dtHdrCol.Rows.Count) : ReDim dblGNotComplete(dtHdrCol.Rows.Count) : ReDim dblGComplete(dtHdrCol.Rows.Count)
        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : blnGroup1Printed = False
            intT1Count = 0 : dblT1Prev = 0 : ReDim dblT1Schedule(dtHdrCol.Rows.Count) : ReDim dblT1NotComplete(dtHdrCol.Rows.Count) : ReDim dblT1Complete(dtHdrCol.Rows.Count)

            Do While i < dtTemp.Rows.Count AndAlso Trim(strGroupID1) = Trim(dtTemp.Rows(i).Item("GroupID1"))            ' Group 2 Loop
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : blnGroup2Printed = False
                intT2Count = 0 : dblT2Prev = 0 : ReDim dblT2Schedule(dtHdrCol.Rows.Count) : ReDim dblT2NotComplete(dtHdrCol.Rows.Count) : ReDim dblT2Complete(dtHdrCol.Rows.Count)
                intGroup3Count = dtTemp.Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ").Length

                While i < dtTemp.Rows.Count AndAlso Trim(strGroupID1) = Trim(dtTemp.Rows(i).Item("GroupID1")) AndAlso Trim(strGroupID2) = Trim(dtTemp.Rows(i).Item("GroupID2"))     ' Detail Loop
                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))


                    ' ---- Print Group Header 1 -----------------------------------------------
                    If Trim(strGroupID1) <> "" And Not blnGroup1Printed Then
                        MISReportFx.PutValue(intMode, "<tr class='yellow'>")
                        MISReportFx.PutValue(intMode, "<td colspan='4' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver questions Bold'>" & Trim(strGroupName1) & "</td>")
                        MISReportFx.PutValue(intMode, "<td align='left' valign='top' colspan ='" & intTotalColumn - 4 & "' class='BorderRightSilver BorderTopSilver questions Bold'>&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "</tr>")
                        blnGroup1Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 2 -----------------------------------------------
                    If Trim(strGroupID2) <> "" And Not blnGroup2Printed And intGroup3Count > 1 Then
                        MISReportFx.PutValue(intMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                        MISReportFx.PutValue(intMode, "<td colspan='2' align='left' valign='top' class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td colspan='2' align='left' valign='top' class='BorderRight " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>" & Trim(strGroupName2) & "</td>")
                        MISReportFx.PutValue(intMode, "<td align='left' valign='top'  colspan ='" & intTotalColumn - 4 & "' class='BorderRightSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "</tr>")
                        blnGroup2Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Details ------------------------------------------------------
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3)
                    strAnchorDetail = GetAnchorString(strGroupString, intReportLevel > 2)

                    MISReportFx.PutValue(intMode, "<tr>")
                    If intGroup3Count > 1 Then
                        MISReportFx.PutValue(intMode, "<td colspan='2' width='2%' nowrap class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='" & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='36%' align='left' valign='top' class='" & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchorDetail & IIf(Trim(dtTemp.Rows(i).Item("GroupID3")) = "", Trim(dtTemp.Rows(i).Item("GroupName2")), Trim(dtTemp.Rows(i).Item("GroupName3"))) & "</a>&nbsp;</td>")
                    Else
                        MISReportFx.PutValue(intMode, "<td colspan='2' width='2%' nowrap class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td colspan='2' width='38%' align='left' valign='top' class='" & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchorDetail _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName2"))) _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "" Or Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", " - ") _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName3"))) _
                            & "</a>&nbsp;</td>")
                    End If
                    dblPrev = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "Sum(PrevCount)", " GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' And GroupID3 = '" & strGroupID3 & "' ")
                    dblT2Prev = Val(dblT2Prev) + dblPrev : dblT1Prev = Val(dblT1Prev) + dblPrev : dblGTPrev = Val(dblGTPrev) + dblPrev
                    strAnchorDetail = ""
                    iColSpan = 1 : sClass = "BorderRight"
                    If dtHdrCol.Rows.Count < 1 Then
                        iColSpan = 2 : sClass = "BorderRightSilver"
                    End If
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='" & iColSpan & "' nowrap align='right' valign='top' class='" & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " " & sClass & " questions'>&nbsp;" & IIf(dblPrev > 0, strAnchorDetail & Format(dblPrev, "##,##0") & "</a>", "&nbsp;") & "</td>")

                    For k = 0 To dtHdrCol.Rows.Count - 1
                        dblSchedule = 0 : dblNotComplete = 0 : dblComplete = 0
                        drCol = dtTemp.Select(" GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' And GroupID3 = '" & strGroupID3 & "' " _
                            & " And Date = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtHdrCol.Rows(k).Item("Date")) & "' ")

                        If drCol.Length > 0 Then
                            dblSchedule = Val(drCol(0).Item("ScheduleCount"))
                            dblNotComplete = Val(drCol(0).Item("REPlanCount"))
                            dblComplete = Val(drCol(0).Item("CompleteCount"))
                        End If

                        strVal = "|2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtHdrCol.Rows(k).Item("Date"), MISReportFx.DateFormat) _
                                & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtHdrCol.Rows(k).Item("Date"), MISReportFx.DateFormat)
                        strGroupString = strGroupString & strVal

                        dblTotal = 0
                        If bColumns(0) Then
                            strAnchorDetail = GetAnchorString(strGroupString & "|61~1|62~0|63~0", True)
                            iColSpan = 1 : sClass = "BorderRight"
                            If (k >= dtHdrCol.Rows.Count - 1 AndAlso Not bColumns(1) AndAlso Not bColumns(2) AndAlso Not bColumns(3)) Then
                                iColSpan = 2 : sClass = "BorderRightSilver"
                            End If
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='" & iColSpan & "' nowrap align='right' valign='top' class='" & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " " & sClass & " questions'>&nbsp;" & IIf(dblSchedule > 0, strAnchorDetail & Format(dblSchedule, "##,##0") & "</a>", "&nbsp;") & "</td>")
                            dblTotal += dblSchedule
                        End If

                        If bColumns(1) Then
                            strAnchorDetail = GetAnchorString(strGroupString & "|61~0|62~1|63~0", True)
                            iColSpan = 1 : sClass = "BorderRight"
                            If (k >= dtHdrCol.Rows.Count - 1 AndAlso Not bColumns(2) AndAlso Not bColumns(3)) Then
                                iColSpan = 2 : sClass = "BorderRightSilver"
                            End If
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='" & iColSpan & "' nowrap align='right' valign='top' class='" & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " " & sClass & " questions'>&nbsp;" & IIf(dblNotComplete > 0, strAnchorDetail & Format(dblNotComplete, "##,##0") & "</a>", "&nbsp;") & "</td>")
                            dblTotal += dblNotComplete
                        End If

                        If bColumns(2) Then
                            strAnchorDetail = GetAnchorString(strGroupString & "|61~0|62~0|63~1", True)
                            iColSpan = 1 : sClass = "BorderRight"
                            If (k >= dtHdrCol.Rows.Count - 1 AndAlso Not bColumns(3)) Then
                                iColSpan = 2 : sClass = "BorderRightSilver"
                            End If
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='" & iColSpan & "' nowrap align='right' valign='top' class='" & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " " & sClass & " questions'>&nbsp;" & IIf(dblComplete > 0, strAnchorDetail & Format(dblComplete, "##,##0") & "</a>", "&nbsp;") & "</td>")
                            dblTotal += dblComplete
                        End If

                        If bColumns(3) Then
                            strAnchorDetail = GetAnchorString(strGroupString & "|61~" & IIf(bColumns(0), 1, 0) & "|62~" & IIf(bColumns(1), 1, 0) & "|63~" & IIf(bColumns(2), 1, 0) & "", True)
                            iColSpan = 1 : sClass = "BorderRight"
                            If k >= dtHdrCol.Rows.Count - 1 Then
                                iColSpan = 2 : sClass = "BorderRightSilver"
                            End If
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='" & iColSpan & "' nowrap align='right' valign='top' class='" & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " " & sClass & " questions'>&nbsp;" & IIf(dblTotal > 0, strAnchorDetail & Format(dblTotal, "##,##0") & "</a>", "&nbsp;") & "</td>")
                        End If

                        dblT2Schedule(k) = Val(dblT2Schedule(k)) + dblSchedule : dblT1Schedule(k) = Val(dblT1Schedule(k)) + dblSchedule : dblGSchedule(k) = Val(dblGSchedule(k)) + dblSchedule
                        dblT2NotComplete(k) = Val(dblT2NotComplete(k)) + dblNotComplete : dblT1NotComplete(k) = Val(dblT1NotComplete(k)) + dblNotComplete : dblGNotComplete(k) = dblGNotComplete(k) + dblNotComplete
                        dblT2Complete(k) = Val(dblT2Complete(k)) + dblComplete : dblT1Complete(k) = Val(dblT1Complete(k)) + dblComplete : dblGComplete(k) = Val(dblGComplete(k)) + dblComplete
                    Next
                    MISReportFx.PutValue(intMode, "</tr>")
                    ' -------------------------------------------------------------------------

                    ' ---- Skip Records -------------------------------------------------------
                    Do While i < dtTemp.Rows.Count AndAlso Trim(strGroupID1) = Trim(dtTemp.Rows(i).Item("GroupID1")) AndAlso Trim(strGroupID2) = Trim(dtTemp.Rows(i).Item("GroupID2")) AndAlso Trim(strGroupID3) = Trim(dtTemp.Rows(i).Item("GroupID3"))            ' Detail Loop
                        i += 1
                    Loop
                    intT2Count += 1
                    ' -------------------------------------------------------------------------
                End While       ' Detail Loop
                '' ---- Print Group 2 Footer - Totals --------------------------------------
                If Trim(strGroupName2) <> "" And intT2Count > 1 Then
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2)
                    strAnchorDetail = GetAnchorString(strGroupString, intReportLevel > 2)

                    MISReportFx.PutValue(intMode, "<tr " & IIf(intReportLevel < 3, "class='yellow Bold'", "") & ">")
                    MISReportFx.PutValue(intMode, "<td colspan='2' width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(intMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchorDetail & "Sub Total</a>&nbsp;</td>")

                    dblPrev = Val(dblT2Prev)
                    strAnchorDetail = ""
                    iColSpan = 1 : sClass = "BorderRight"
                    If dtHdrCol.Rows.Count < 1 Then
                        iColSpan = 2 : sClass = "BorderRightSilver"
                    End If
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='" & iColSpan & "' nowrap align='right' valign='top' class='BorderTop " & sClass & " questions Bold'>&nbsp;" & IIf(dblPrev > 0, strAnchorDetail & Format(dblPrev, "##,##0") & "</a>", "&nbsp;") & "</td>")

                    For k = 0 To dtHdrCol.Rows.Count - 1

                        dblSchedule = Val(dblT2Schedule(k))
                        dblNotComplete = Val(dblT2NotComplete(k))
                        dblComplete = Val(dblT2Complete(k))

                        strVal = "|2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtHdrCol.Rows(k).Item("Date"), MISReportFx.DateFormat) _
                                & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtHdrCol.Rows(k).Item("Date"), MISReportFx.DateFormat)
                        strGroupString = strGroupString & strVal

                        dblTotal = 0
                        If bColumns(0) Then
                            strAnchorDetail = GetAnchorString(strGroupString & "|61~1|62~0|63~0", True)
                            iColSpan = 1 : sClass = "BorderRight"
                            If (k >= dtHdrCol.Rows.Count - 1 AndAlso Not bColumns(1) AndAlso Not bColumns(2) AndAlso Not bColumns(3)) Then
                                iColSpan = 2 : sClass = "BorderRightSilver"
                            End If
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='" & iColSpan & "' nowrap align='right' valign='top' class='BorderTop  " & sClass & _
                                                 " questions Bold'>&nbsp;" & IIf(dblSchedule > 0, strAnchorDetail & Format(dblSchedule, "##,##0") & "</a>", "&nbsp;") & "</td>")
                            dblTotal += dblSchedule
                        End If
                        If bColumns(1) Then
                            strAnchorDetail = GetAnchorString(strGroupString & "|61~0|62~1|63~0", True)
                            iColSpan = 1 : sClass = "BorderRight"
                            If (k >= dtHdrCol.Rows.Count - 1 AndAlso Not bColumns(2) AndAlso Not bColumns(3)) Then
                                iColSpan = 2 : sClass = "BorderRightSilver"
                            End If
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='" & iColSpan & "' nowrap align='right' valign='top' class='BorderTop  " & sClass & _
                                                 " questions Bold'>&nbsp;" & IIf(dblNotComplete > 0, strAnchorDetail & Format(dblNotComplete, "##,##0") & "</a>", "&nbsp;") & "</td>")
                            dblTotal += dblNotComplete
                        End If
                        If bColumns(2) Then
                            strAnchorDetail = GetAnchorString(strGroupString & "|61~0|62~0|63~1", True)
                            iColSpan = 1 : sClass = "BorderRight"
                            If (k >= dtHdrCol.Rows.Count - 1 AndAlso Not bColumns(3)) Then
                                iColSpan = 2 : sClass = "BorderRightSilver"
                            End If
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='" & iColSpan & "' nowrap align='right' valign='top' class='BorderTop " & sClass & _
                                                 " questions Bold'>&nbsp;" & IIf(dblComplete > 0, strAnchorDetail & Format(dblComplete, "##,##0") & "</a>", "&nbsp;") & "</td>")
                            dblTotal += dblComplete
                        End If

                        If bColumns(3) Then
                            strAnchorDetail = GetAnchorString(strGroupString & "|61~" & IIf(bColumns(0), 1, 0) & "|62~" & IIf(bColumns(1), 1, 0) & "|63~" & IIf(bColumns(2), 1, 0) & "", True)
                            iColSpan = 1 : sClass = "BorderRight"
                            If k >= dtHdrCol.Rows.Count - 1 Then
                                iColSpan = 2 : sClass = "BorderRightSilver"
                            End If
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='" & iColSpan & "' nowrap align='right' valign='top' class='BorderTop  " & sClass & _
                                                 " questions Bold'>&nbsp;" & IIf(dblTotal > 0, strAnchorDetail & Format(dblTotal, "##,##0") & "</a>", "&nbsp;") & "</td>")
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
                strAnchorDetail = GetAnchorString(strGroupString, intReportLevel > 2)

                MISReportFx.PutValue(intMode, "<tr class='yellow'>")
                MISReportFx.PutValue(intMode, "<td colspan='2' width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                MISReportFx.PutValue(intMode, "<td colspan='2' width='38%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchorDetail & "Total</a>&nbsp;</td>")

                dblPrev = Val(dblT1Prev)
                strAnchorDetail = ""
                iColSpan = 1 : sClass = "BorderRight"
                If dtHdrCol.Rows.Count < 1 Then
                    iColSpan = 2 : sClass = "BorderRightSilver"
                End If
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='" & iColSpan & "' nowrap align='right' valign='top' class='BorderTop " & sClass & " questions Bold'>&nbsp;" & IIf(dblPrev > 0, strAnchorDetail & Format(dblPrev, "##,##0") & "</a>", "&nbsp;") & "</td>")

                For k = 0 To dtHdrCol.Rows.Count - 1
                    dblSchedule = Val(dblT1Schedule(k))
                    dblNotComplete = Val(dblT1NotComplete(k))
                    dblComplete = Val(dblT1Complete(k))

                    strVal = "|2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtHdrCol.Rows(k).Item("Date"), MISReportFx.DateFormat) _
                              & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtHdrCol.Rows(k).Item("Date"), MISReportFx.DateFormat)
                    strGroupString = strGroupString & strVal

                    dblTotal = 0
                    If bColumns(0) Then
                        strAnchorDetail = GetAnchorString(strGroupString & "|61~1|62~0|63~0", True)
                        iColSpan = 1 : sClass = "BorderRight"
                        If (k >= dtHdrCol.Rows.Count - 1 AndAlso Not bColumns(1) AndAlso Not bColumns(2) AndAlso Not bColumns(3)) Then
                            iColSpan = 2 : sClass = "BorderRightSilver"
                        End If
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='" & iColSpan & "' nowrap align='right' valign='top' class='BorderTop  " & sClass & " questions Bold'>&nbsp;" & IIf(dblSchedule > 0, strAnchorDetail & Format(dblSchedule, "##,##0") & "</a>", "&nbsp;") & "</td>")
                        dblTotal += dblSchedule
                    End If
                    If bColumns(1) Then
                        strAnchorDetail = GetAnchorString(strGroupString & "|61~0|62~1|63~0", True)
                        iColSpan = 1 : sClass = "BorderRight"
                        If (k >= dtHdrCol.Rows.Count - 1 AndAlso Not bColumns(2) AndAlso Not bColumns(3)) Then
                            iColSpan = 2 : sClass = "BorderRightSilver"
                        End If
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='" & iColSpan & "' nowrap align='right' valign='top' class='BorderTop  " & sClass & " questions Bold'>&nbsp;" & IIf(dblNotComplete > 0, strAnchorDetail & Format(dblNotComplete, "##,##0") & "</a>", "&nbsp;") & "</td>")
                        dblTotal += dblNotComplete
                    End If
                    If bColumns(2) Then
                        strAnchorDetail = GetAnchorString(strGroupString & "|61~0|62~0|63~1", True)
                        iColSpan = 1 : sClass = "BorderRight"
                        If (k >= dtHdrCol.Rows.Count - 1 AndAlso Not bColumns(3)) Then
                            iColSpan = 2 : sClass = "BorderRightSilver"
                        End If
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='" & iColSpan & "' nowrap align='right' valign='top' class='BorderTop  " & sClass & " questions Bold'>&nbsp;" & IIf(dblComplete > 0, strAnchorDetail & Format(dblComplete, "##,##0") & "</a>", "&nbsp;") & "</td>")
                        dblTotal += dblComplete
                    End If

                    If bColumns(3) Then
                        strAnchorDetail = GetAnchorString(strGroupString & "|61~" & IIf(bColumns(0), 1, 0) & "|62~" & IIf(bColumns(1), 1, 0) & "|63~" & IIf(bColumns(2), 1, 0) & "", True)
                        iColSpan = 1 : sClass = "BorderRight"
                        If k >= dtHdrCol.Rows.Count - 1 Then
                            iColSpan = 2 : sClass = "BorderRightSilver"
                        End If
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='" & iColSpan & "' nowrap align='right' valign='top' class='BorderTop " & sClass & " questions Bold'>&nbsp;" & IIf(dblTotal > 0, strAnchorDetail & Format(dblTotal, "##,##0") & "</a>", "&nbsp;") & "</td>")
                    End If
                Next

                MISReportFx.PutValue(intMode, "</tr>")
            End If
            '' -------------------------------------------------------------------------
        End While       ' Group Loop

        ' ---- Print Summary - Grand Totals ---------------------------------------
        strGroupString = ""
        strAnchorDetail = GetAnchorString(strGroupString, intReportLevel > 2)

        MISReportFx.PutValue(intMode, "<tr class='silver'>")
        MISReportFx.PutValue(intMode, "<td colspan='4' width='40%' align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & strAnchorDetail & "Grand Total</a>&nbsp;</td>")

        dblPrev = Val(dblGTPrev)
        strAnchorDetail = ""
        iColSpan = 1 : sClass = "BorderRightWhite"
        If dtHdrCol.Rows.Count < 1 Then
            iColSpan = 2 : sClass = "BorderRightSilver"
        End If
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='" & iColSpan & "' nowrap align='right' valign='top' class='BorderTopSilver BorderBottomSilver " & sClass & " questions Bold'>&nbsp;" & IIf(dblPrev > 0, strAnchorDetail & Format(dblPrev, "##,##0") & "</a>", "&nbsp;") & "</td>")

        For k = 0 To dtHdrCol.Rows.Count - 1
            dblSchedule = Val(dblGSchedule(k))
            dblNotComplete = Val(dblGNotComplete(k))
            dblComplete = Val(dblGComplete(k))

            strVal = "|2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtHdrCol.Rows(k).Item("Date"), MISReportFx.DateFormat) _
                              & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtHdrCol.Rows(k).Item("Date"), MISReportFx.DateFormat)
            strGroupString = strGroupString & strVal

            dblTotal = 0
            If bColumns(0) Then
                strAnchorDetail = GetAnchorString(strGroupString & "|61~1|62~0|63~0", True)
                iColSpan = 1 : sClass = "BorderRightWhite"
                If (k >= dtHdrCol.Rows.Count - 1 AndAlso Not bColumns(1) AndAlso Not bColumns(2) AndAlso Not bColumns(3)) Then
                    iColSpan = 2 : sClass = "BorderRightSilver"
                End If
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='" & iColSpan & "' nowrap align='right' valign='top' class='BorderTopSilver BorderBottomSilver " & sClass & " questions Bold'>&nbsp;" & IIf(dblSchedule > 0, strAnchorDetail & Format(dblSchedule, "##,##0") & "</a>", "&nbsp;") & "</td>")
                dblTotal += dblSchedule
            End If
            If bColumns(1) Then
                strAnchorDetail = GetAnchorString(strGroupString & "|61~0|62~1|63~0", True)
                iColSpan = 1 : sClass = "BorderRightWhite"
                If (k >= dtHdrCol.Rows.Count - 1 AndAlso Not bColumns(2) AndAlso Not bColumns(3)) Then
                    iColSpan = 2 : sClass = "BorderRightSilver"
                End If
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='" & iColSpan & "' nowrap align='right' valign='top' class='BorderTopSilver BorderBottomSilver " & sClass & " questions Bold'>&nbsp;" & IIf(dblNotComplete > 0, strAnchorDetail & Format(dblNotComplete, "##,##0") & "</a>", "&nbsp;") & "</td>")
                dblTotal += dblNotComplete
            End If
            If bColumns(2) Then
                strAnchorDetail = GetAnchorString(strGroupString & "|61~0|62~0|63~1", True)
                iColSpan = 1 : sClass = "BorderRightWhite"
                If (k >= dtHdrCol.Rows.Count - 1 AndAlso Not bColumns(3)) Then
                    iColSpan = 2 : sClass = "BorderRightSilver"
                End If
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='" & iColSpan & "' nowrap align='right' valign='top' class='BorderTopSilver BorderBottomSilver " & sClass & " questions Bold'>&nbsp;" & IIf(dblComplete > 0, strAnchorDetail & Format(dblComplete, "##,##0") & "</a>", "&nbsp;") & "</td>")
                dblTotal += dblComplete
            End If

            If bColumns(3) Then
                strAnchorDetail = GetAnchorString(strGroupString & "|61~" & IIf(bColumns(0), 1, 0) & "|62~" & IIf(bColumns(1), 1, 0) & "|63~" & IIf(bColumns(2), 1, 0) & "", True)
                iColSpan = 1 : sClass = "BorderRightWhite"
                If k >= dtHdrCol.Rows.Count - 1 Then
                    iColSpan = 2 : sClass = "BorderRightSilver"
                End If
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='" & iColSpan & "' nowrap align='right' valign='top' class='BorderTopSilver BorderBottomSilver " & sClass & " questions Bold'>&nbsp;" & IIf(dblTotal > 0, strAnchorDetail & Format(dblTotal, "##,##0") & "</a>", "&nbsp;") & "</td>")
            End If
        Next

        MISReportFx.PutValue(intMode, "</tr>")
        MISReportFx.PutValue(intMode, "</table><br /><br /><br />")
        ' -------------------------------------------------------------------------
    End Sub

    Private Sub FormatReportColumn(ByVal intMode As Integer)
        Dim intCol, iColCount As Integer
        Dim strValue, strValue1, strRow3, strColumnHeading, strColName As String

        iColCount = IIf(bColumns(0), 1, 0) + IIf(bColumns(1), 1, 0) + IIf(bColumns(2), 1, 0) + IIf(bColumns(3), 1, 0)
        intTotalColumn = 5 + IIf(bColumns(4), 1, 0) + (dtHdrCol.Rows.Count * iColCount)

        '--- Initialize Variable ------------------------------------------
        bSingleSelection = (iColCount = 1)
        strColName = ""
        '------------------------------------------------------------------

        '--- Make Column Heading ------------------------------------------
        strColumnHeading = ""
        If Trim(strXCaption(0)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(2))
        '------------------------------------------------------------------

        '--- Row 1 --------------------------------------------------------
        MISReportFx.PutValue(intMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")

        ' -- Print Period -----------------------------------------------
        If MISReportFx.ViewType < 1 Then
            strValue = "For the Period From " & dtDate1.ToString("dd-MMM-yyyy") & " Till " & dtDate2.ToString("dd-MMM-yyyy")
            MISReportFx.PutValue(intMode, "<tr>")
            MISReportFx.PutValue(intMode, "<td colspan='" & intTotalColumn & "' align='left' valign='middle' class='questext2 Bold'>&nbsp;" & Trim(strValue) & "</td>")
            MISReportFx.PutValue(intMode, "</tr>")
        End If
        ' ---------------------------------------------------------------

        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td rowspan='2' width='1%' align='right' valign='middle' class='silver BorderLeftSilver BorderTopSilver questext2 Bold'>")
        MISReportFx.PutValue(intMode, "&nbsp;<img src='../sysImages/move_first.gif' alt='Previous' onclick='jsShowNextPrevReport(0)' style='cursor: pointer' width='25px' height='25px' />")
        MISReportFx.PutValue(intMode, "</td>")
        MISReportFx.PutValue(intMode, "<td colspan='3' rowspan='2' width='40%' align='center' valign='middle' class='silver BorderTopSilver BorderRightWhite questext2 Bold'>" & strColumnHeading & "&nbsp;</td>")
        If bColumns(4) Then MISReportFx.PutValue(intMode, "<td width='1%' rowspan='2' align='center' valign='middle' class='silver BorderTopSilver BorderRightWhite questext2 Bold'>Previous<br/>Schedule</td>")
        '------------------------------------------------------------------
        strValue = ""

        If bColumns(0) Then strColName = "Schedule" : strValue &= "<td width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2'>" & strColName & "</td>"
        If bColumns(1) Then strColName = "Done, Not Complete" : strValue &= "<td width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2'>" & strColName & "</td>"
        If bColumns(2) Then strColName = "Complete" : strValue &= "<td width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2'>" & strColName & "</td>"
        If bColumns(3) Then strColName = "Total" : strValue &= "<td width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2'>" & strColName & "</td>"

        '--- Row 2 --------------------------------------------------------
        strRow3 = "<tr>"

        If bSingleSelection Then
            If dtHdrCol.Rows.Count > 0 Then MISReportFx.PutValue(intMode, "<td colspan='" & dtHdrCol.Rows.Count & "' align='center' valign='middle' class='silver BorderTopSilver BorderRightWhite questext2 Bold'>" & strColName & "</td>")
            MISReportFx.PutValue(intMode, "<td rowspan='2' width='1%' align='left' valign='middle' class='silver BorderRightSilver BorderTopSilver questext2 Bold'>")
            MISReportFx.PutValue(intMode, "&nbsp;<img src='../sysImages/move_last.gif' alt='Next' onclick='jsShowNextPrevReport(1)' style='cursor: pointer' width='25px' height='25px' />")
            MISReportFx.PutValue(intMode, "</td>")
            MISReportFx.PutValue(intMode, "</tr><tr>")
        End If

        For intCol = 0 To dtHdrCol.Rows.Count - 1
            strValue1 = MISReportFx.CommonFxn.DateCheck.DateToString(MISReportFx.CommonFxn.DateCheck.GetStringToDate(dtHdrCol.Rows(intCol).Item("Date")))
            MISReportFx.PutValue(intMode, "<td width='" & iColCount & "%' colspan='" & iColCount & "' align='center' valign='middle' class='silver BorderTopSilver BorderRightWhite questext2 Bold'>" & strValue1 & "</td>")
            If Not bSingleSelection Then strRow3 &= strValue
        Next
        If Not bSingleSelection Then
            MISReportFx.PutValue(intMode, "<td rowspan='2' width='1%' align='left' valign='middle' class='silver BorderRightSilver BorderTopSilver questext2 Bold'>")
            MISReportFx.PutValue(intMode, "&nbsp;<img src='../sysImages/move_last.gif' alt='Next' onclick='jsShowNextPrevReport(1)' style='cursor: pointer' width='25px' height='25px' />")
            MISReportFx.PutValue(intMode, "</td>")
        End If
        MISReportFx.PutValue(intMode, "</tr>")
        If Not bSingleSelection Then strRow3 &= "</tr>"
        '------------------------------------------------------------------

        '--- Row 3 --------------------------------------------------------
        If Trim(strRow3) <> "" Then MISReportFx.PutValue(intMode, strRow3)
        '------------------------------------------------------------------
    End Sub

    Private Function GetAnchorString(ByVal ReplaceStringValue As String, Optional ByVal Detail As Boolean = True) As String
        Dim strAnchorString, strDrillParamInfo, strDrillParamText, strDrillFullText, strPrefixActivity() As String

        If MISReportFx.OpenMode > 5 Then Return ""

        strPrefixActivity = ("(INS)|(TNA)|(COMP)").Split("|")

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
            Else : Detail = True
            End If
        End If
        ' -------------------------------------------------------------------------

        ' -- Make String for Qualtiy Calander -------------------------------------
        If Detail Then ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") & "38~" & IIf(Detail, 7, 0)
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        'strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & IIf(Detail, "7", "0") & Chr(34) & ", " _
        '        & Chr(34) & MISReportFx.RepID & Chr(34) & ", " _
        '        & Chr(34) & MISReportFx.OptionID & Chr(34) & ", " _
        '        & Chr(34) & Replace(Replace(strDrillParamInfo, "#", "%23"), "&", "%26") & Chr(34) & ", " _
        '        & Chr(34) & Replace(Replace(strDrillParamText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
        '        & Chr(34) & Replace(Replace(strDrillFullText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
        '        & Chr(34) & Replace(Replace(strRowDataString, "#", "%23"), "&", "%26") & Chr(34) & ")' >"
        strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & IIf(Detail, "7", "0") & Chr(34) & ", " _
                      & Chr(34) & MISReportFx.RepID & Chr(34) & ", " _
                      & Chr(34) & MISReportFx.OptionID & Chr(34) & ", " _
                      & Chr(34) & MISReportFx.FrontObject.FixURL(strDrillParamInfo, False) & Chr(34) & ", " _
                      & Chr(34) & MISReportFx.FrontObject.FixURL(strDrillParamText, False) & Chr(34) & ", " _
                      & Chr(34) & MISReportFx.FrontObject.FixURL(strDrillFullText, False) & Chr(34) & ", " _
                      & Chr(34) & MISReportFx.FrontObject.FixURL(strRowDataString, False) & Chr(34) & ")' >"
        'End If
        ' -------------------------------------------------------------------------

        Return strAnchorString
    End Function
#End Region

#Region " Build Query - Summary "
    Private Function BuildQuery() As String
        Dim sView, sQuery As String

        ' ==== Build View ============================================
        sView = ""
        ' ---- Inspection --------------------------------------------
        If IsInspection Then
            If bColumns(0) OrElse bColumns(4) Then
                sQuery = GetQuery_Inspection_TnA()
                If Trim(sQuery) <> "" Then sView &= IIf(Trim(sView) = "", "", " UNION ") & sQuery
            End If

            If bColumns(1) OrElse bColumns(2) Then
                sQuery = GetQuery_Inspection()
                If Trim(sQuery) <> "" Then sView &= IIf(Trim(sView) = "", "", " UNION ") & sQuery
            End If
        End If
        ' ------------------------------------------------------------

        ' ---- PO Check List -----------------------------------------
        If IsPOTnA Then
            sQuery = GetQuery_POTnA()
            If Trim(sQuery) <> "" Then sView &= IIf(Trim(sView) = "", "", " UNION ") & sQuery
        End If
        ' ------------------------------------------------------------

        ' ---- Complaince Audit --------------------------------------
        If IsCompliance Then
            sQuery = GetQuery_ComplianceAudit()
            If Trim(sQuery) <> "" Then sView &= IIf(Trim(sView) = "", "", " UNION ") & sQuery
        End If
        ' ------------------------------------------------------------
        ' ============================================================

        ' ---- Finalize Query ----------------------------------------
        sQuery = " SELECT q.GroupID1, q.GroupSeq1, q.GroupName1, q.GroupID2, q.GroupSeq2, q.GroupName2, q.GroupID3, q.GroupSeq3, q.GroupName3, q.Date," & _
            "  SUM(q.PrevCount) As PrevCount, SUM(q.ScheduleCount) As ScheduleCount, SUM(q.REPlanCount) AS REPlanCount, SUM(q.CompleteCount) AS CompleteCount " & _
            "  FROM (" & sView & ") q " & _
            "  GROUP BY q.GroupID1, q.GroupSeq1, q.GroupName1, q.GroupID2, q.GroupSeq2, q.GroupName2, q.GroupID3, q.GroupSeq3, q.GroupName3, q.Date " & _
            " ORDER BY q.GroupSeq1, q.GroupName1, q.GroupID1, q.GroupSeq2, q.GroupName2, q.GroupID2, q.GroupSeq3, q.GroupName3, q.GroupID3, q.Date"
        ' ------------------------------------------------------------
        Return sQuery
    End Function

#Region " Build PO TnA (Check List) "
    Private Function GetQuery_POTnA() As String
        Dim strReturnView, strWhere, strView, strPlan, strCountField As String
        strReturnView = "" : strWhere = "" : strView = ""
        ' -- Set Row Data --------------------------------------------------
        strJoinON = SetRowData(1)
        strAddOnWhere = GetAdditionalCriteriaPOTnA(1)
        ' ------------------------------------------------------------------

        If Val(arrParamString(26)) > 1 Then
            strCountField = "POItemDtl.ItemID"
        ElseIf Val(arrParamString(26)) > 0 Then
            strCountField = "POItemDtl.pRowID"
        Else : strCountField = "POHdr.pRowID"
        End If
        strPlan = IIf(Val(arrParamString(31)) > 1, "ISNULL(POTnA.PlanDt,POTnA.EstimatedDt)", IIf(Val(arrParamString(31)) > 0, "POTnA.PlanDt", "POTnA.EstimatedDt"))
        ' =================== Where Clause ========================================================================
        ' -- Check List Activity ------------------------------------------
        strWhere &= " And POTnA.ActivityID in (Select TnAChkList.GenRowID from GenSizeGroupMst TnAChkList Where TnAChkList.GenRowID = POTnA.ActivityID) "
        ' -----------------------------------------------------------------
       ' =========================================================================================================

        ' =================== Build View ==========================================================================
        strView = "SELECT DISTINCT " & _
            " " & IIf(Trim(strXValueIDs(0)) = "", "''", IIf(strXValueSelIdx(0) = "110", "'(TNA)'+", "") & Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValueSeq(0)) = "", "''", Trim(strXValueSeq(0))) & " As GroupSeq1, " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", IIf(strXValueSelIdx(1) = "110", "'(TNA)'+", "") & Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValueSeq(1)) = "", "''", Trim(strXValueSeq(1))) & " As GroupSeq2, " & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", IIf(strXValueSelIdx(2) = "110", "'(TNA)'+", "") & Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValueSeq(2)) = "", "''", Trim(strXValueSeq(2))) & " As GroupSeq3, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, " & _
            " " & strCountField & " As CountID, " & strPlan & " As PlanDate, POTnA.ActualDt " & _
            " FROM POTnA " & _
            " INNER JOIN POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
            " INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.PoItemHdrID " & _
            " INNER JOIN POHdr on POHdr.pRowID = POItemHdr.POID " & _
            " INNER JOIN ItemMst on ItemMst.pRowID = POItemDtl.ItemID  " & _
            " " & strJoinON & " "
        strView &= " WHERE 1=1 " & strWhere & strAddOnWhere & " "
        ' =========================================================================================================

        ' =================== Build Previous & Schedule Count View ================================================
        If bColumns(4) Then
            strWhere = " And DATEADD(d,-1,p1.PlanDate) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " "
            strReturnView &= "SELECT p1.GroupID1, p1.GroupSeq1, p1.GroupName1, p1.GroupID2, p1.GroupSeq2, p1.GroupName2, p1.GroupID3, p1.GroupSeq3, p1.GroupName3, p1.CountID, p1.PlanDate As Date, " & _
                " PrevCount = (CASE WHEN p1.ActualDt IS NULL THEN 1 ELSE 0 END), 0 As ScheduleCount, 0 As REPlanCount, 0 As CompleteCount " & _
                " FROM (" & strView & ") p1 " & _
                " WHERE 1=1 " & strWhere
        End If

        If bColumns(0) OrElse bColumns(2) Then
            strWhere = " And p2.PlanDate >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " _
                & " And DATEADD(d,-1,p2.PlanDate) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "

            strReturnView &= IIf(Trim(strReturnView) <> "", "   UNION    ", "") & _
                " SELECT p2.GroupID1, p2.GroupSeq1, p2.GroupName1, p2.GroupID2, p2.GroupSeq2, p2.GroupName2, p2.GroupID3, p2.GroupSeq3, p2.GroupName3, p2.CountID, dbo.cDate(p2.PlanDate) As Date, " & _
                " 0 As PrevCount, ScheduleCount = (CASE WHEN p2.ActualDt IS NULL THEN 1 ELSE 0 END), 0 As REPlanCount, CompleteCount = (CASE WHEN p2.ActualDt IS NOT NULL THEN 1 ELSE 0 END) " & _
                " FROM (" & strView & ") p2 " & _
                " WHERE 1=1 " & strWhere
        End If
        ' =========================================================================================================
        Return strReturnView
    End Function
#End Region

#Region " Build Inspection Query "
    Private Function GetQuery_Inspection_TnA() As String
        Dim strWhere, strView, strPlan, strCountField, strReturnView As String
        strView = ""
        ' -- Set Row Data --------------------------------------------------
        strJoinON = SetRowData(1)
        ' If Trim(strJoinON) = "" Then Return ""
        strAddOnWhere = GetAdditionalCriteriaPOTnA()

        If Val(arrParamString(26)) > 1 Then                     ' Item Wise
            strCountField = "POItemDtl.ItemID"
        ElseIf Val(arrParamString(26)) > 0 Then                     ' Item Wise
            strCountField = "POItemDtl.pRowID"
        Else : strCountField = "POHdr.pRowID"
        End If
        ' ------------------------------------------------------------------

        strPlan = IIf(Val(arrParamString(31)) > 1, "ISNULL(POTnA.PlanDt,POTnA.EstimatedDt)", IIf(Val(arrParamString(31)) > 0, "POTnA.PlanDt", "POTnA.EstimatedDt"))

        ' =================== Build Basic View ====================================================================
        strView = "SELECT " & _
            " " & IIf(Trim(strXValueIDs(0)) = "", "''", IIf(strXValueSelIdx(0) = "110", "'(INS)'+", "") & Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValueSeq(0)) = "", "''", Trim(strXValueSeq(0))) & " As GroupSeq1, " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", IIf(strXValueSelIdx(1) = "110", "'(INS)'+", "") & Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValueSeq(1)) = "", "''", Trim(strXValueSeq(1))) & " As GroupSeq2, " & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", IIf(strXValueSelIdx(2) = "110", "'(INS)'+", "") & Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValueSeq(2)) = "", "''", Trim(strXValueSeq(2))) & " As GroupSeq3, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, " & _
            " " & strCountField & " As CountID, " & strPlan & " AS PlanDate, POTnA.ActualDt,  " & _
            " INSP_DATE = (SELECT MAX(QRHdr.InspectionDt) " & _
            "           FROM QRPOItemDtl QRItem " & _
            "           INNER JOIN QRPOItemHdr on QRPOItemHdr.pRowID = QRItem.QRPOItemHdrID " & _
            "           INNER JOIN QRFeedbackHdr QRHdr on QRHdr.pRowID = QRPOItemHdr.QRHdrID " & _
            "           WHERE QRItem.POItemDtlRowID = POTnA.POItemDtlRowID " & _
            "                       AND QRHdr.ActivityID = POTnA.ActivityID " & _
            "                       AND CONVERT(INT, QRHdr.Status) NOT IN(0, 10, 30) " & _
            "           ) " & _
            " FROM POTnA " & _
            " INNER JOIN POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
            " INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.PoItemHdrID " & _
            " INNER JOIN POHdr on POHdr.pRowID = POItemHdr.POID " & _
            " INNER JOIN ItemMst on ItemMst.pRowID = POItemDtl.ItemID  " & _
            " " & strJoinON & " " & _
            " WHERE POTnA.ActivityID Like('SYS%') " & _
            "   " & strAddOnWhere & " "
        ' =========================================================================================================


        strReturnView = " "
        ' =================== Build Previous & Schedule Count View ================================================
        If bColumns(4) Then
            strWhere = " And DATEADD(d,-1,v1.PlanDate) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " "
            strReturnView &= "SELECT v1.GroupID1, v1.GroupSeq1, v1.GroupName1, v1.GroupID2, v1.GroupSeq2, v1.GroupName2, v1.GroupID3, v1.GroupSeq3, v1.GroupName3, v1.CountID, v1.PlanDate As Date, " & _
                " PrevCount = (CASE WHEN v1.ActualDt IS NULL AND ISNULL(v1.INSP_DATE,'1-Jan-1990') < v1.PlanDate THEN 1 ELSE 0 END), 0 As ScheduleCount, 0 As REPlanCount, 0 As CompleteCount " & _
                " FROM (" & strView & ") v1 " & _
                " WHERE 1=1 " & strWhere
        End If

        If bColumns(0) Then
            strWhere = " And v2.PlanDate >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " _
                & " And DATEADD(d,-1,v2.PlanDate) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "

            strReturnView &= IIf(Trim(strReturnView) <> "", "   UNION    ", "") & _
                " SELECT v2.GroupID1, v2.GroupSeq1, v2.GroupName1, v2.GroupID2, v2.GroupSeq2, v2.GroupName2, v2.GroupID3, v2.GroupSeq3, v2.GroupName3, v2.CountID, dbo.cDate(v2.PlanDate) As Date, " & _
                " 0 As PrevCount, ScheduleCount = (CASE WHEN v2.ActualDt IS NULL AND ISNULL(v2.INSP_DATE,'1-Jan-1990') < v2.PlanDate THEN 1 ELSE 0 END), 0 As REPlanCount, 0 As CompleteCount " & _
                " FROM (" & strView & ") v2 " & _
                " WHERE 1=1 " & strWhere
        End If
        ' =========================================================================================================
        Return strReturnView
    End Function

    Private Function GetQuery_Inspection() As String
        Dim strWhere, strView, strCountField, strPlan As String
        strWhere = "" : strView = "" : strCountField = "" : strPlan = ""

        ' -- Set Row Data --------------------------------------------------
        strJoinON = SetRowData(0)
        ' If Trim(strJoinON) = "" Then Return ""
        strAddOnWhere = GetAdditionalCriteriaInspection()
        ' ------------------------------------------------------------------
        If Val(arrParamString(26)) > 1 Then                     ' Item Wise
            strCountField = "POItemDtl.ItemID"
        ElseIf Val(arrParamString(26)) > 0 Then                     ' Item Wise
            strCountField = "POItemDtl.pRowID"
        Else : strCountField = "POHdr.pRowID"
        End If

        ' =================== Where Clause ========================================================================
        ' -- Select Period ------------------------------------------------
        strWhere &= " And QRHdr.InspectionDt >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
            " And DateAdd(d, -1, QRHdr.InspectionDt) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
        ' -----------------------------------------------------------------
        ' =========================================================================================================
        'strPlan = IIf(Val(arrParamString(31)) > 1, "ISNULL(POTnA.PlanDt,POTnA.EstimatedDt)", IIf(Val(arrParamString(31)) > 0, "POTnA.PlanDt", "POTnA.EstimatedDt"))

        ' =================== Build View ==========================================================================
        strView = "SELECT DISTINCT " & _
            " " & IIf(Trim(strXValueIDs(0)) = "", "''", IIf(strXValueSelIdx(0) = "110", "'(INS)'+", "") & Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValueSeq(0)) = "", "''", Trim(strXValueSeq(0))) & " As GroupSeq1, " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", IIf(strXValueSelIdx(1) = "110", "'(INS)'+", "") & Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValueSeq(1)) = "", "''", Trim(strXValueSeq(1))) & " As GroupSeq2, " & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", IIf(strXValueSelIdx(2) = "110", "'(INS)'+", "") & Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValueSeq(2)) = "", "''", Trim(strXValueSeq(2))) & " As GroupSeq3, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, " & _
            " " & strCountField & " As CountID, POTnA.ActualDt, QRHdr.InspectionDt " & _
            " FROM QRPOItemDtl QRItemDtl " & _
            " INNER JOIN QRPOItemHdr on QRPOItemHdr.pRowID = QRItemDtl.QRPOItemHdrID  " & _
            " INNER JOIN QRFeedbackHdr QRHdr on QRHdr.pRowID = QRItemDtl.QRHdrID " & _
            " INNER JOIN POTnA on POTnA.POItemDtlRowID = QRItemDtl.POItemDtlRowID AND POTnA.ActivityID = QRHdr.ActivityID " & _
            " INNER JOIN POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
            " INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.POItemhdrID    " & _
            " INNER JOIN POHdr on POHdr.pRowID = POItemHdr.POID " & _
            " INNER JOIN ItemMst on ItemMst.pRowID = POItemDtl.ItemID " & _
            " " & strJoinON & " " & _
            " WHERE CONVERT(INT, QRHdr.Status) NOT IN (0, 10, 30)  " & strWhere & strAddOnWhere & " "
        ' =========================================================================================================

        strView = "SELECT v2.GroupID1, v2.GroupSeq1, v2.GroupName1, v2.GroupID2, v2.GroupSeq2, v2.GroupName2, v2.GroupID3, v2.GroupSeq3, v2.GroupName3, v2.CountID, dbo.cDate(v2.InspectionDt) As Date, " & _
             " 0 As PrevCount, 0 As ScheduleCount, REPlanCount = " & IIf(bColumns(1), " (CASE WHEN v2.ActualDt IS NULL THEN 1 ELSE 0 END)", "0") & ", " & _
             " CompleteCount = " & IIf(bColumns(2), "(CASE WHEN v2.ActualDt IS NOT NULL THEN 1 ELSE 0 END)", "0") & " " & _
             " FROM (" & strView & ") v2 "

        Return strView
    End Function

    Private Function GetAdditionalCriteriaPOTnA(Optional ByVal iRecType As Integer = 0) As String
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

        ' Vendor Locaton
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MerchID", Trim(arrParamString(86)))
        '' strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("QRHdr.VendorAddress", Trim(arrParamString(87)))

        ' Vendor Zone
        strValue = "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
           " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.ZoneID", arrParamString(88), strValue)

        ' Product Category
        strValue = "ItemMst.ProdID in (Select gdP.pGenRowID From GenMst gdP " & _
            " Inner Join GenMst gdSc on gdSC.pGenRowID = gdP.chrVal3 " & _
            " Where gdP.pGenRowID = ItemMst.ProdID ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.chrVal1", arrParamString(89), strValue)

        ' Product Sub-Category
        strValue = "ItemMst.ProdID in (Select gdP.pGenRowID From GenMst gdP " & _
            " Where gdP.pGenRowID = ItemMst.ProdID ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdP.chrVal3", arrParamString(90), strValue)

        ' Product
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItemMst.ProdID", Trim(arrParamString(91)))

        ' Team; MR; QR; QA Inspector; LR; QPA
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.TeamID", arrParamString(92))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MRTeam", arrParamString(93))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.QRID", arrParamString(94))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ISNULL(POTnA.SubTeamMemberID, POTnA.SubTeamID)", arrParamString(95))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.LRID", arrParamString(96))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.QPAID", arrParamString(97))

        ' Season, Season + Part 
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.SeasonID", arrParamString(98))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.SeasonID + ')SI(' + ISNULL(ItemMst.IntroCode2,'')", arrParamString(99))

        ' PO Level, Project Name
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.POLevelID", arrParamString(100))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.ProjectName", arrParamString(101))

        ' Theme, Brand, Classification
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItemMst.ThemeID", arrParamString(102))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItemMst.BrandID", arrParamString(103))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItemMst.ClassificationID", arrParamString(104))

        ' Base Material Category
        strValue = "ItemMst.pRowID in (Select ItmMat.ItemID From vwItemMstMaterials ItmMat " & _
            " Inner Join MaterialMst mm On mm.pRowID = ItmMat.MaterialID " & _
            " Where ItmMat.ItemID = ItemMst.pRowID ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("mm.CategoryID", arrParamString(105), strValue)

        ' Base Material
        strValue = "ItemMst.pRowID in (Select ItmMat.ItemID From vwItemMstMaterials ItmMat " & _
            " Where ItmMat.ItemID = ItemMst.pRowID ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItmMat.MaterialID", arrParamString(106), strValue)

        ' Production Route, Composition, Quota Category
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItemMst.TnAID", arrParamString(107))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItemMst.ComposID", arrParamString(108))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItemMst.QCatgID", arrParamString(109))

        ' Activity
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp(IIf(iRecType < 1, "'(INS)'", "'(TNA)'") & "+POTnA.ActivityID", arrParamString(110))
        ' -- End - Selection Criteria ----------------------------

        Return strSelQry
    End Function

    Private Function GetAdditionalCriteriaInspection() As String
        Dim strSelQry As String
        strSelQry = ""

        ' -- Selection Criteria --------------------------------------------
        ' Customer; Vendor; Buyer; Department
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("QRHdr.CustomerID", arrParamString(81))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("QRHdr.VendorID", arrParamString(82))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.BuyerID", arrParamString(83))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.DeptID", arrParamString(84))

        ' Customer Country
        strValue = "QRHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = QRHdr.CustomerID And aAddr.AddrType = '01' ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(85), strValue)

        ' Vendor Locaton
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("QRHdr.VendorContact", Trim(arrParamString(86)))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("QRHdr.VendorAddress", Trim(arrParamString(87)))

        ' Vendor Zone
        strValue = "QRHdr.VendorAddress in (Select aAddr.pRowID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = QRHdr.VendorID And aAddr.pRowID = QRHdr.VendorAddress ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.ZoneID", arrParamString(88), strValue)

        ' Product Category
        strValue = "ItemMst.ProdID in (Select gdP.pGenRowID From GenMst gdP " & _
            " Inner Join GenMst gdSc on gdSC.pGenRowID = gdP.chrVal3 " & _
            " Where gdP.pGenRowID = ItemMst.ProdID ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.chrVal1", arrParamString(89), strValue)

        ' Product Sub-Category
        strValue = "ItemMst.ProdID in (Select gdP.pGenRowID From GenMst gdP " & _
            " Where gdP.pGenRowID = ItemMst.ProdID ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdP.chrVal3", arrParamString(90), strValue)

        ' Product
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItemMst.ProdID", Trim(arrParamString(91)))

        ' Team; MR; QR; QA Inspector; LR; QPA
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.TeamID", arrParamString(92))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MRTeam", arrParamString(93))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("QRHdr.QRID", arrParamString(94))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("QRHdr.InspectorID", arrParamString(95))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.LRID", arrParamString(96))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.QPAID", arrParamString(97))

        ' Season, Season + Part 
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.SeasonID", arrParamString(98))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.SeasonID + ')SI(' + ISNULL(ItemMst.IntroCode2,'')", arrParamString(99))

        ' PO Level, Project Name
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.POLevelID", arrParamString(100))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.ProjectName", arrParamString(101))

        ' Theme, Brand, Classification
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItemMst.ThemeID", arrParamString(102))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItemMst.BrandID", arrParamString(103))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItemMst.ClassificationID", arrParamString(104))

        ' Base Material Category
        strValue = "ItemMst.pRowID in (Select ItmMat.ItemID From vwItemMstMaterials ItmMat " & _
            " Inner Join MaterialMst mm On mm.pRowID = ItmMat.MaterialID " & _
            " Where ItmMat.ItemID = ItemMst.pRowID ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("mm.CategoryID", arrParamString(105), strValue)

        ' Base Material
        strValue = "ItemMst.pRowID in (Select ItmMat.ItemID From vwItemMstMaterials ItmMat " & _
            " Where ItmMat.ItemID = ItemMst.pRowID ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItmMat.MaterialID", arrParamString(106), strValue)

        ' Production Route, Composition, Quota Category
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItemMst.TnAID", arrParamString(107))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItemMst.ComposID", arrParamString(108))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItemMst.QCatgID", arrParamString(109))

        ' Activity, QL Major; QL Minor; Inspection Level
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("'(INS)'+QRHdr.ActivityID", arrParamString(110))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("QRHdr.QLMajor", arrParamString(111))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("QRHdr.QLMInor", arrParamString(112))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("QRHdr.InspectionLevel", arrParamString(113))

        ' Type Of Inspection, Inspection Plan, Sampling Plan
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("QRHdr.TypeofInspection", arrParamString(114))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("QRHdr.InspectionPlan", arrParamString(115))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("QRHdr.SamplingPlan", arrParamString(116))

        ' -- End - Selection Criteria ----------------------------

        Return strSelQry
    End Function
#End Region

#Region " Build Compliance Query "
    Private Function GetQuery_ComplianceAudit() As String
        Dim strReturnView, strWhere, strView, strView1 As String
        strReturnView = "" : strWhere = "" : strView = "" : strView1 = ""

        ' -- Set Row Data --------------------------------------------------
        strJoinON = SetRowData(2)
        strAddOnWhere = GetAdditionalCriteriaCompliance()
        ' If Trim(strJoinON) = "" Then Return ""
        ' ------------------------------------------------------------------

        ' =================== Build Previous & Schedule Count View ================================================
        If bColumns(0) OrElse bColumns(4) Then
            ' -- Build Where ---------------------------------------------------
            strWhere &= " And ACHdr.pRowID IN (SELECT TOP 1 a1.pRowID " & _
                "               FROM AssoComplianceHeaderByQR a1 " & _
                "               WHERE a1.ComplianceID = ACHdr.ComplianceID And a1.VendorID = ACHdr.VendorID " & _
                "                   And ISNULL(a1.CustomerID, '') = ISNULL(ACHdr.CustomerID, '') " & _
                "               ORDER BY a1.pRowID Desc ) "
            ' ------------------------------------------------------------------

            ' -- Build View ----------------------------------------------------
            strView = "SELECT DISTINCT " & _
               " " & IIf(Trim(strXValueIDs(0)) = "", "''", IIf(strXValueSelIdx(0) = "110", "'(COMP)'+", "") & Trim(strXValueIDs(0))) & " As GroupID1, " & _
               " " & IIf(Trim(strXValueSeq(0)) = "", "''", Trim(strXValueSeq(0))) & " As GroupSeq1, " & _
               " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
               " " & IIf(Trim(strXValueIDs(1)) = "", "''", IIf(strXValueSelIdx(1) = "110", "'(COMP)'+", "") & Trim(strXValueIDs(1))) & " As GroupID2, " & _
               " " & IIf(Trim(strXValueSeq(1)) = "", "''", Trim(strXValueSeq(1))) & " As GroupSeq2, " & _
               " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
               " " & IIf(Trim(strXValueIDs(2)) = "", "''", IIf(strXValueSelIdx(2) = "110", "'(COMP)'+", "") & Trim(strXValueIDs(2))) & " As GroupID3, " & _
               " " & IIf(Trim(strXValueSeq(2)) = "", "''", Trim(strXValueSeq(2))) & " As GroupSeq3, " & _
               " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, " & _
               " (CASE WHEN ACHdr.Status > 0 THEN ACHdr.ReauditDate ELSE ACHdr.AuditDate END) As AuditDate, " & _
               " CountID = (ACHdr.ComplianceID + '' + ISNULL(ACHdr.VendorID,'') + '' + ISNULL(ACHdr.CustomerID, ''))  " & _
               " FROM AssoComplianceHeaderByQR ACHdr " & _
               " " & strJoinON & " " & _
               " WHERE 1=1 " & strWhere & strAddOnWhere & " "
            ' ------------------------------------------------------------------

            If bColumns(4) Then
                strWhere = " And DATEADD(d,-1,c1.AuditDate) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " "
                strReturnView &= "SELECT c1.GroupID1, c1.GroupSeq1, c1.GroupName1, c1.GroupID2, c1.GroupSeq2, c1.GroupName2, c1.GroupID3, c1.GroupSeq3, c1.GroupName3, c1.CountID, c1.AuditDate As Date, " & _
                    " 1 AS PrevCount, 0 As ScheduleCount, 0 As REPlanCount, 0 As CompleteCount " & _
                    " FROM (" & strView & ") c1 " & _
                    " WHERE 1=1 " & strWhere
            End If

            If bColumns(0) Then
                strWhere = " And c2.AuditDate >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " _
                    & " And DATEADD(d,-1,c2.AuditDate) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "

                strReturnView &= IIf(Trim(strReturnView) <> "", "   UNION    ", "") & _
                    " SELECT c2.GroupID1, c2.GroupSeq1, c2.GroupName1, c2.GroupID2, c2.GroupSeq2, c2.GroupName2, c2.GroupID3, c2.GroupSeq3, c2.GroupName3, c2.CountID, dbo.cDate(c2.AuditDate) As Date, " & _
                    " 0 As PrevCount, 1 As ScheduleCount, 0 As REPlanCount, 0 As CompleteCount " & _
                    " FROM (" & strView & ") c2 " & _
                    " WHERE 1=1 " & strWhere
            End If
        End If

        If bColumns(2) Then
            ' -- Build Where ---------------------------------------------------
            strWhere = " And ACHdr.Status > 0 "
            ' ------------------------------------------------------------------

            ' -- Build View ----------------------------------------------------
            strView = "SELECT DISTINCT " & _
               " " & IIf(Trim(strXValueIDs(0)) = "", "''", IIf(strXValueSelIdx(0) = "110", "'(COMP)'+", "") & Trim(strXValueIDs(0))) & " As GroupID1, " & _
               " " & IIf(Trim(strXValueSeq(0)) = "", "''", Trim(strXValueSeq(0))) & " As GroupSeq1, " & _
               " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
               " " & IIf(Trim(strXValueIDs(1)) = "", "''", IIf(strXValueSelIdx(1) = "110", "'(COMP)'+", "") & Trim(strXValueIDs(1))) & " As GroupID2, " & _
               " " & IIf(Trim(strXValueSeq(1)) = "", "''", Trim(strXValueSeq(1))) & " As GroupSeq2, " & _
               " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
               " " & IIf(Trim(strXValueIDs(2)) = "", "''", IIf(strXValueSelIdx(2) = "110", "'(COMP)'+", "") & Trim(strXValueIDs(2))) & " As GroupID3, " & _
               " " & IIf(Trim(strXValueSeq(2)) = "", "''", Trim(strXValueSeq(2))) & " As GroupSeq3, " & _
               " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, " & _
               " ACHdr.AuditDate, ACHdr.pRowID As CountID " & _
               " FROM AssoComplianceHeaderByQR ACHdr " & _
               " " & strJoinON & " " & _
               " WHERE 1=1 " & strWhere & strAddOnWhere & " "
            ' ------------------------------------------------------------------

            strWhere = " And c3.AuditDate >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " _
                & " And DATEADD(d,-1,c3.AuditDate) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "

            strReturnView &= IIf(Trim(strReturnView) <> "", "   UNION    ", "") & _
                " SELECT c3.GroupID1, c3.GroupSeq1, c3.GroupName1, c3.GroupID2, c3.GroupSeq2, c3.GroupName2, c3.GroupID3, c3.GroupSeq3, c3.GroupName3, c3.CountID, dbo.cDate(c3.AuditDate) As Date, " & _
                " 0 As PrevCount, 0 As ScheduleCount, 0 As REPlanCount, 1 As CompleteCount " & _
                " FROM (" & strView & ") c3 " & _
                " WHERE 1=1 " & strWhere
        End If
        ' =========================================================================================================

        Return strReturnView
    End Function

    Private Function GetAdditionalCriteriaCompliance() As String
        Dim strSelQry As String
        strSelQry = ""

        ' -- Selection Criteria --------------------------------------------
        ' Customer; Vendor;
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ACHdr.CustomerID", arrParamString(81))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ACHdr.VendorID", arrParamString(82))

        ' Customer Country
        strValue = "ACHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = ACHdr.CustomerID And aAddr.AddrType = '01' ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(85), strValue)

        ' Vendor Locaton
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ACHdr.LocationID", Trim(arrParamString(87)))

        ' Vendor Zone
        strValue = "ACHdr.LocationID in (Select aAddr.pRowID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = ACHdr.VendorID And aAddr.pRowID = ACHdr.LocationID ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.ZoneID", arrParamString(88), strValue)

        ' MR; QR; LR; QPA
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ACHdr.QRID", Trim(arrParamString(94)))
        'strValue = "ACHdr.AuditorID in (Select sd.UserID From SubTeamDetail sd " & _
        '    " Where sd.UserID = ACHdr.AuditorID ##WHERE##) "
        'strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("sd.SubTeamHdrID", arrParamString(93), strValue)
        'strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("sd.SubTeamHdrID", arrParamString(94), strValue)
        'strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("sd.SubTeamHdrID", arrParamString(96), strValue)
        'strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("sd.SubTeamHdrID", arrParamString(97), strValue)

        ' QA Inspector
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ACHdr.InspectorID", Trim(arrParamString(95)))
        'strValue = "ACHdr.AuditorID in (Select sd.UserID From SubTeamDetail sd " & _
        '    " Where sd.UserID = ACHdr.AuditorID ##WHERE##) "
        'strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("sd.pRowID", arrParamString(95), strValue)

        ' Activity
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("'(COMP)'+ACHdr.ComplianceID", arrParamString(110))


        ' -- End - Selection Criteria ----------------------------

        Return strSelQry
    End Function
#End Region

#End Region

#Region " Build Query - Detailed "
    Private Function BuildDTDetailed() As DataTable
        Dim sView, sQuery As String
        Dim dtPOTnA, dtDetails As DataTable

        ' ---- Build DataTable ---------------------------------------
        sQuery = BuildQueryDetailed()
        If Trim(sQuery) = "" Then Return Nothing
        ds = MISReportFx.CommonFxn.GetData(sQuery)
        dtPOTnA = ds.Tables(0)


        If dtUserColumnHdr.Select("(Substring(FieldName,1,8)='Invoice_')").Length < 1 Then
            Return dtPOTnA
            Exit Function
        End If

        ' == Populate Data for PO T n A into Activity Columns ==========================================
        For intRowLoop = 0 To dtPOTnA.Rows.Count - 1
            ' Populate Shipment Details
            If dtUserColumnHdr.Select("(Substring(FieldName,1,8)='Invoice_')").Length > 0 Then
                GetQuery_POTnADetailed_Populate_Shipment_Details(dtPOTnA.Rows(intRowLoop))
            End If
        Next
        ' ==============================================================================================
        Return dtPOTnA
    End Function

    Private Function BuildQueryDetailed() As String
        Dim sView, sQuery, strOrderByString As String
        Dim dtPOTnA, dtDetails As DataTable

        dtUserColumnHdr = MISReportFx.FrontObject.GetUserColumn(MISReportFx.RepID, strOrderByString, MISReportFx.URepID, , MISReportFx.UserID)
        ' ==== Build View ============================================
        ' ---- Inspection --------------------------------------------
        sView = ""
        If IsInspection Then
            If bColumns(0) Then
                sQuery = GetQuery_POTnA_Detailed()
                If Trim(sQuery) <> "" Then sView &= IIf(Trim(sView) = "", "", " UNION ") & sQuery
            End If

            If bColumns(1) OrElse bColumns(2) Then
                sQuery = GetQuery_Inspection_Detailed()
                If Trim(sQuery) <> "" Then sView &= IIf(Trim(sView) = "", "", " UNION ") & sQuery
            End If
        End If
        ' ------------------------------------------------------------

        ' ---- PO TnA Check List -------------------------------------
        If IsPOTnA AndAlso (bColumns(0) OrElse bColumns(2)) Then
            If bColumns(0) Then
                sQuery = GetQuery_POTnA_Detailed(1)
                If Trim(sQuery) <> "" Then sView &= IIf(Trim(sView) = "", "", " UNION ") & sQuery
            End If
            If bColumns(2) Then
                sQuery = GetQuery_POTnA_Detailed(2)
                If Trim(sQuery) <> "" Then sView &= IIf(Trim(sView) = "", "", " UNION ") & sQuery
            End If
        End If
        ' ------------------------------------------------------------

        ' ---- Compliance Audit --------------------------------------
        If IsCompliance AndAlso (bColumns(0) OrElse bColumns(2)) Then
            If bColumns(0) Then
                sQuery = GetQuery_Compliance_Detailed(0)
                If Trim(sQuery) <> "" Then sView &= IIf(Trim(sView) = "", "", " UNION ") & sQuery
            End If

            If bColumns(2) Then
                sQuery = GetQuery_Compliance_Detailed(1)
                If Trim(sQuery) <> "" Then sView &= IIf(Trim(sView) = "", "", " UNION ") & sQuery
            End If

        End If
        ' ------------------------------------------------------------
        ' ============================================================
        Return sView
    End Function

    Private Function GetQuery_POTnA_Detailed(Optional ByVal iRecType As Integer = 0) As String          ' 0~Inspection|1~TnA(Sechudle)|2~TnA(Complete)
        Dim strQuery, strSql, strPOTypes, strWhere, strPlan, strView, strValue, strExtraView As String
        Dim blnShowCommercialInfo, IsPOApprovalEnabled As Boolean
        strAddOnWhere = GetAdditionalCriteriaPOTnA(IIf(iRecType < 1, 0, 1))
        strPOTypes = "900011"
        blnShowCommercialInfo = MISReportFx.CommonFxn.GetOption("301015011") Or Not MISReportFx.CommonFxn.GetOption("301015044")
        IsPOApprovalEnabled = Val(MISReportFx.CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0
        strValue = ""

        ' == Build Where ===============================================================================
        strPlan = IIf(Val(arrParamString(31)) > 1, "ISNULL(POTnA.PlanDt,POTnA.EstimatedDt)", IIf(Val(arrParamString(31)) > 0, "POTnA.PlanDt", "POTnA.EstimatedDt"))
        strWhere = ""

        strWhere &= " And " & strPlan & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " _
            & " And DateAdd(d, -1, " & strPlan & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "

        If iRecType < 1 Then
            strWhere &= " AND POTnA.ActivityID LIKE('SYS%') " & _
                " AND POTnA.ActualDt IS NULL "
        Else
            strWhere &= " And POTnA.ActivityID IN (SELECT TnAChkList.GenRowID from GenSizeGroupMst TnAChkList Where TnAChkList.GenRowID = POTnA.ActivityID) "

            strWhere &= " AND POTnA.ActualDt IS " & IIf(iRecType > 1, "NOT", "") & " NULL "

        End If
        ' ==============================================================================================

        ' == If Columns are Picked to VIEW =============================================================
        If dtUserColumnHdr.Select("FieldName='No_of_Extensions'").Length > 0 Then
            strValue &= "(Select Count(*) From POItemHdrDeliveryExtension DlyExtn Where DlyExtn.POItemHdrID = POItemHdr.pRowID) As No_of_Extensions, "
        Else
            strValue &= "0 As No_of_Extensions, "
        End If

        If dtUserColumnHdr.Select("FieldName='Reason_for_Extension'").Length > 0 Then
            strValue &= "ISNULL((Select Top 1 DlyExtn.ExtnRemarks From POItemHdrDeliveryExtension DlyExtn Where DlyExtn.POItemHdrID = POItemHdr.pRowID And DlyExtn.ExtnRemarks <> '' Order by pRowID Desc),'') As Reason_for_Extension, "
        Else
            strValue &= "0 As Reason_for_Extension, "
        End If

        If dtUserColumnHdr.Select("(FieldName='Inspected_Quantity_Till_Date' Or FieldName='Shipped_versus_Inspected_Quantity')").Length > 0 Then
            strValue &= "ISNULL((Select MIN(Round(ISNULL(tbl.AcceptedQty,0) / (Case When QRPO.QtySet <= 0 Then 1 Else QRPO.QtySet End),0)) As AcceptedSetQty  " & _
                    "	    From POItemDtl QRPO  " & _
                    "	    Left Join (Select QRP.POItemDtlRowID, Sum(QRP.AcceptedQty) As AcceptedQty From QRPOItemDtl QRP  " & _
                    "		        Inner Join QRFeedbackhdr QRH on QRH.pRowID = QRP.QRHdrID  " & _
                    "                         And QRH.ActivityID = 'SYS0000003' And QRH.Status in ('40','45','50')  " & _
                    "		        Group by QRP.POItemDtlRowID) tbl On tbl.POItemDtlRowID = QRPO.pRowID  " & _
                    "	    Where QRPO.POItemHdrID = POItemHdr.pRowID),0) As Inspected_Quantity_Till_Date, "
        Else
            strValue &= "0 As Inspected_Quantity_Till_Date, "
        End If

        If dtUserColumnHdr.Select("FieldName='Comments_'").Length > 0 Then
            strValue &= "Convert(varchar(10), (Select Count(*) from Comment c1 " & _
                    "                   Where ( (c1.ContextType = '51' And c1.ContextID = POHdr.pRowID) " & _
                    "                           Or (c1.ContextType = '52' And c1.ContextID = POItemHdr.pRowID) ) " & _
                    "                       And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
                    "                               Where cl1.CommentHdrID = c1.pRowID And cl1.recUser = '" & MISReportFx.UserID & "') /* Not Read */ " & _
                    "       )) " & _
                    " + ' of ' + " & _
                    " Convert(varchar(10), (Select Count(*) from Comment c1 " & _
                    "                   Where ( (c1.ContextType = '51' And c1.ContextID = POHdr.pRowID) " & _
                    "                           Or (c1.ContextType = '52' And c1.ContextID = POItemHdr.pRowID) ) " & _
                    "       )) + ' Unread' as Comments_, "
        Else
            strValue &= "0 As Comments_, "
        End If

        If dtUserColumnHdr.Select("FieldName='Enclosures_'").Length > 0 Then
            strValue &= "Convert(varchar(10),(Select Count(*) From Enclosures e1 " & _
                "                           Where (e1.ContextType = '51' And e1.ContextID = POHdr.pRowID) " & _
                "                               Or (e1.ContextType = '52' And e1.ContextID = POItemHdr.pRowID) " & _
                "                   )) + ' Enclosure(s)' as Enclosures_, "
        Else
            strValue &= "0 As Enclosures_, "
        End If
        If dtUserColumnHdr.Select("FieldName='Item_Type'").Length > 0 Then
            strValue &= " Item_Type = (Case When (Case When POItemHdr.ItemRepeat is not null Then POItemHdr.ItemRepeat Else dbo.IsSKURepeat(POItemHdr.pRowID) End) > 0 Then 'Repeat' Else 'New' End), "
        Else
            strValue &= "'' As Item_Type, "
        End If

        If dtUserColumnHdr.Select("FieldName='POTnA_Message'").Length > 0 Then
            strValue &= " POTnA_Message = ISNULL(dbo.GetPOTnAMessage(POItemDtl.pRowID, 0), ''), "
        Else
            strValue &= "'' As POTnA_Message, "
        End If

        ' ==============================================================================================

        ' == Base Query ================================================================================
        strView = " Select " & IIf(iRecType < 1, 0, 1) & " As RecType, POItemDtl.pRowID As AddOnVal1, '' As RowID, " & _
            " POHdr.pRowID As PO_ID, POHdr.IIPONo as Temporary_PO_No, POHdr.ReciptDate As Order_Receipt_Date, " & _
            " Convert(int, POHdr.POType) As POTypeID," & _
            " ISNULL(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS Buyer_PO_No, " & _
            " ISNULL(POHdr.FileNumber,'') AS FileNumber, POHdr.BuyerPODt AS Buyer_PO_Date, " & _
            " ISNULL(Cust.DisplayName,'') as Customer, ISNULL(co.DisplayName,'') as Company_, " & _
            " ISNULL(gdCustomerStore.DisplayName,'') + (CASE WHEN ISNULL(gdCustomerStore.chrVal1,'') <> '' THEN ' (' + ISNULL(gdCustomerStore.chrVal1,'') + ')' ELSE '' END) As Customer_Store, " & _
            " ISNULL(Ven.DisplayName,'') as Vendor, ISNULL(Ven2.DisplayName,'') as Vendor2, ISNULL(VenAddZone.MainDescr,'') As Vendor_Zone, " & _
            " ISNULL(ItemMst.ItemNo,'') As Item_No, ISNULL(ItemMst.ItemDescr,'') As Item_Description, ISNULL(gdDtlClr.MainDescr,'') As Color_, " & _
            " Unit_ = (Case ISNULL(gdUnitID.Abbrv,'') When '' Then ISNULL(gdUnitID.MainDescr,'') Else ISNULL(gdUnitID.Abbrv,'') End), " & _
            " ISNULL(POItemHdr.HotStatus,0) As _IMG_HotStatus, ISNULL(POItemHdr.pRowID,'') As _H_IMG_HotStatus, " & _
            " ISNULL(POItemHdr.Status, 0) As POItemStatus, ISNULL(POHdr.Status, 0) As POStatus, " & _
            " " & strValue & " " & _
            " ISNULL(ItemMst.DesignerID,'') As DesignerID, ISNULL(CustDesigner.DisplayName,'') as Technician, " & _
            " ISNULL(ItemMst.ProductManagerID,'') As ProductManagerID, ISNULL(CustProductManager.DisplayName,'') as Product_Manager, " & _
            " ISNULL(POItemDtl.OrderQty,0) As Order_Quantity, ISNULL(POItemHdr.PurPrice,0) As Purchase_Set_Price_per_unit, " & _
            " Vendor_Purchase_Order_Value = (ISNULL(POItemHdr.PurPrice,0)*ISNULL(POItemHdr.Qty,0)), " & _
            " Balance_Vendor_Purchase_Order_Value = (Case " & _
            "           When Convert(int,POHdr.Status) in (0,20,70) And ISNULL(POItemHdr.Status,0) in (0,20)  And ISNULL(POItemHdr.Qty,0) >= ISNULL(POItemHdr.ShippedQty,0) " & _
            "                           Then ( ISNULL(POItemHdr.Qty,0) - ISNULL(POItemHdr.ShippedQty,0) ) * ISNULL(POItemHdr.PurPrice,0) " & _
            "           Else 0 End), "
        If blnShowCommercialInfo Then
            strView &= " ISNULL(POItemHdr.Price,0) as Set_Price_per_unit, POItemHdr.LDP As Retail_Price, " & _
                " Order_Value = (ISNULL(POItemHdr.Price,0)*ISNULL(POItemHdr.Qty,0)), POStat.Amount As Purchase_Order_Value, " & _
                " Price_After_Discount = (ISNULL(POItemHdr.Price,0) * (100 - ISNULL(GenPay.numVal2,0)) / 100), " & _
                " Order_Value_After_Discount = (ISNULL(POItemHdr.Qty,0) * ISNULL(POItemHdr.Price,0) * (100 - ISNULL(GenPay.numVal2,0)) / 100), " & _
                " Balance_Value = (Case " & _
                "           When Convert(int,POHdr.Status) in (0,20,70) And ISNULL(POItemHdr.Status,0) in (0,20)  And ISNULL(POItemHdr.Qty,0) >= ISNULL(POItemHdr.ShippedQty,0) " & _
                "                           Then ( ISNULL(POItemHdr.Qty,0) - ISNULL(POItemHdr.ShippedQty,0) ) * ISNULL(POItemHdr.Price,0) " & _
                "           Else 0 End), " & _
                " " & _
                " POItemHdr.DeliveryDt as Delivery_Date, POItemHdr.ConfirmDelDt as Confirm_Delivery_Date, " & _
                " ISNULL(POItemHdr.ETD,ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)) As ETD," & _
                " ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt) as Latest_Delivery_Date ," & _
                " POItemHdr.InDCDate as In_DC_Date, POItemHdr.InStoreDate as In_Store_Date, "
        Else
            strView &= " 0 As Set_Price_per_unit, 0 As  Retail_Price, 0 As Order_Value, 0 As Purchase_Order_Value, " & _
                " 0 As Price_After_Discount, 0 As Order_Value_After_Discount, 0 As Balance_Value, " & _
                " Convert(datetime, null) As Delivery_Date, Convert(datetime, null) As Confirm_Delivery_Date, " & _
                " ISNULL(POItemHdr.ETD,ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt))) As ETD," & _
                " ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt)) as Latest_Delivery_Date ," & _
                " Convert(datetime, null) As In_DC_Date, Convert(datetime, null) As In_Store_Date, "
        End If

        strView &= " ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt) As Shipment_Target_Date, POItemHdr.ConfirmDelDt, POItemHdr.ETD AS ETDDate," & _
            " POItemHdr.ExFactory as Ex_Factory_Date, POItemHdr.ExtendedDt As Extended_Date, " & _
            " POItemDtl.StartDt As TnA_Start_Date, POItemDtl.EndDt As TnA_Delivery_Target, POItemDtl.TnAAddDt As TnA_Generation_Date, " & _
            " " & MISReportFx.POFxn.GetUserInPOTeamCount(Val(MISReportFx.CommonFxn.Company.Company.Item("POTnAOwner"))) & " As IsTnAOwner ," & _
            " ISNULL(Team.TeamDescr,'') as Team_, ISNULL(teamCo.UserName,'') as Coordinator_,  ISNULL(umMR.UserName,'') as M_R, " & _
            " ISNULL(umLR.UserName,'') as L_R,  ISNULL(umQR.UserName,'') as Q_R, '' as Inspector, ISNULL(umQPA.UserName,'') as Q_P_A, " & _
            " ISNULL(GenProdCatg.MainDescr,'') As Product_Category, ISNULL(GenProdSubCatg.MainDescr,'') As Product_Sub_Category, " & _
            " ISNULL(GenProd.MainDescr,'') As Product_, ISNULL(I1.ItemNo,'') As Set_No, " & _
            " Set_Description = (Case When ISNULL(I1.ItemNo,'') = '' then  ISNULL(POItemHdr.ItemSet,'') else ISNULL(I1.ItemDescr,'') End), " & _
            " ISNULL(gdHdrClr.MainDescr,'') As Set_Color_, " & _
            " ISNULL(POItemHdr.CustomerItemRef,'') as Customer_Item_Reference, " & _
            " ISNULL(POItemHdr.CustomerItemRef2,'') as Customer_Article_No, " & _
            " ISNULL(GenFab.MainDescr,'') As FabricationProcedureDescr,  " & _
            " ISNULL(POItemHdr.CustomerItemDescr,'') as Customer_Item_Description, " & _
            " ISNULL(POItemHdr.VendorItemRef,'') as Vendor_Item_Reference, " & _
            " ISNULL(AssoBuy.DisplayName,'') as Buyer, ISNULL(gdDept.MainDescr,'') as Buyer_Department, " & _
            " ISNULL(Mer.DisplayName,'') as Vendor_Contact_Person, " & _
            " Currency = (Case ISNULL(GenC.Abbrv,'') When '' Then ISNULL(GenC.MainDescr,'') Else ISNULL(GenC.Abbrv,'') End), " & _
            " Price_Term = (Case ISNULL(GenP.Abbrv,'') When '' Then ISNULL(GenP.MainDescr,'') Else ISNULL(GenP.Abbrv,'') End), " & _
            " Payment_Term = (Case ISNULL(GenPay.Abbrv,'') When '' Then ISNULL(GenPay.MainDescr,'') Else ISNULL(GenPay.Abbrv,'') End), " & _
            " Vendor_Currency = (Case ISNULL(GenCVen.Abbrv,'') When '' Then ISNULL(GenCVen.MainDescr,'') Else ISNULL(GenCVen.Abbrv,'') End), " & _
            " Vendor_Payment_Term = (Case ISNULL(GenPayVen.Abbrv,'') When '' Then ISNULL(GenPayVen.MainDescr,'') Else ISNULL(GenPayVen.Abbrv,'') End), " & _
            " ISNULL(VenAdd.Address, '') As venAddress, ISNULL(VenAdd.City,'') As venCity, ISNULL(VenAdd.State,'') As venState, " & _
            " venEmail = (CASE WHEN ISNULL(VenAdd.Email,'') <> '' THEN ISNULL(VenAdd.Email,'') ELSE ISNULL(Ven.Email,'') END), " & _
            " ISNULL(GenSea.MainDescr,'') as Season_,  ISNULL(GenShip.MainDescr, '') As Ship_Via, " & _
            " ISNULL(GenPortL.MainDescr, '') As Port_of_Loading, " & _
            " ISNULL(GenPortD.MainDescr, '') As Port_of_Discharge, POItemHdr.Destination As Final_Destination, " & _
            " ISNULL(GenS.MainDescr,'') as Shipment_Terms, POHdr.PaddingDays As Padding_Days, " & _
            " ISNULL(POTnA.ActivityID,'') as ActivityID, ISNULL(GenActivity.MainDescr,'') As Activity_, " & _
            " POTnA.EstimatedDt As Target_Date, POTnA.PlanDt As Plan_Date,  " & _
            " TNA_Status = (Case When DateDiff(day, POTnA.EstimatedDt, getdate()) >= 0 Then 'Overdue' Else 'Pending' End), " & _
            " " & strPlan & " As PlanDate,  " & _
            " " & _
            " '' As Inspection_Status, Inspection_Date = (SELECT MAX(QRHdr.InspectionDt) " & _
            "           FROM QRPOItemDtl QRItem " & _
            "           INNER JOIN QRPOItemHdr on QRPOItemHdr.pRowID = QRItem.QRPOItemHdrID " & _
            "           INNER JOIN QRFeedbackHdr QRHdr on QRHdr.pRowID = QRPOItemHdr.QRHdrID " & _
            "           WHERE QRItem.POItemDtlRowID = POTnA.POItemDtlRowID " & _
            "                       AND QRHdr.ActivityID = POTnA.ActivityID " & _
            "                       AND CONVERT(INT, QRHdr.Status) NOT IN(0, 10, 30) " & _
            "           ), " & _
            " " & _
            " POTnA.ActualDt As Actual_Date, " & _
            " Status = (Case " & _
            "           When (POHdr.Status = '50' And ISNULL(POItemHdr.Status,0) <> 65) Or ISNULL(POItemHdr.Status,0) = 50 Then 'Cancel' " & _
            "           When (POHdr.Status = '65' And ISNULL(POItemHdr.Status,0) <> 50) Or ISNULL(POItemHdr.Status,0) = 65 Then 'Close' " & _
            "           When (Convert(int,POHdr.Status) = 20 And ISNULL(POItemHdr.Status,0) in (0,20) ) Or (Convert(int,POHdr.Status) in (0,20,70) And ISNULL(POItemHdr.Status,0) = 20) Then 'On Hold' " & _
            "           When (Convert(int,POHdr.Status) = 0 And " & IIf(IsPOApprovalEnabled, "1", "0") & " > 0) Then 'On Hold' " & _
            "           Else 'In-progress' " & _
            "       End), " & _
            " Order_Type = (Case POHdr.OrderType When 1 Then 'Repeat'  when '2' then 'Promotional' Else 'Initial' End), " & _
            " ISNULL(gdPOLevel.MainDescr,'') As PO_Level, ISNULL(gdPOCategory.MainDescr,'') As PO_Category, " & _
            " ISNULL(dbo.getItemMaterialDescr(ItemMst.pRowID),'') As Base_Material, POItemDtl.TnARemarks As TnA_Remarks, " & _
            " POItemDtl.QtySet As Qty_per_set, " & _
            " POHdr.PORemarks As PO_Remarks, POItemHdr.Remarks As Item_Remarks, " & _
            " " & _
            " POHdr.POVerifiedON As PO_Verified_ON, POHdr.PIReceivedON As P_I_Received_ON, POHdr.PINO As P_I_No, POHdr.PIDate As P_I_Date, " & _
            " POHdr.PIModifiedON As P_I_Last_Modified_ON, POHdr.PISentON As P_I_Sent_ON, ISNULL(gdVenBank.DisplayName,'') As Vendor_Bank_, " & _
            " ISNULL(POHdr.LCNotRequired,0) As _h_LC_Not_Required, POHdr.LCExpectedON As LC_Expected_ON, POHdr.LCReceivedON As LC_Received_ON, " & _
            " ISNULL(POHdr.LCNo,'') As LC_No, POHdr.LCDate As LC_Date, POHdr.LCExpiryON As LC_Expiry_ON, ISNULL(gdCustBank.DisplayName,'') As Customer_Bank_, " & _
            " " & _
            " Item_Image = Case ISNULL(ItemMst.ImageName,'') When '' Then null Else Rtrim(Ltrim('Community\Images\' + ISNULL(ItemMst.ImageName,'') )) End, " & _
            " Convert(int,120) as _h_Item_Image_Width, Convert(int,120) as _h_Item_Image_Height,Isnull(ItemMst.ImageExtn,'') as _h_Item_Image_ReportExtn, " & _
            " " & _
            " ISNULL(ItemMst.IntroCode, '') As IntroCode, ISNULL(ItemMst.IntroCode2, '') As IntroCode2, " & _
            " ISNULL(ItemMst.ItemBriefDescr,'') as ItemBriefDescr, ISNULL(ItemMst.HSCode,'') as HS_Code," & _
            " ISNULL(GenTheme.MainDescr,'') As Theme_, ISNULL(GenClass.MainDescr,'') As Classification_, " & _
            " ISNULL(GenBrand.MainDescr,'') As Brand_, ISNULL(gdSzGrp.MainDescr,'') As Size_Group_, " & _
            " ISNULL(GenComp.MainDescr,ItemMst.ComposDescr) As Composition_, ISNULL(GenQuot.MainDescr,'') As Quota_Category_, " & _
            " ISNULL(GenWCareD.MainDescr,'') As Washcare_Drying_, ISNULL(GenWCareW.MainDescr,'') As Washcare_Washing_, " & _
            " ISNULL(GenWCareC.MainDescr,'') As Washcare_Color_Fastness_, ISNULL(GenWCareCl.MainDescr,'') As Washcare_Cleaning_, " & _
            " ISNULL(GenWCareI.MainDescr,'') As Washcare_Ironing_, " & _
            " " & _
            " ISNULL(gdContainer.MainDescr,(Case POHdr.ContainerTEUDs When '' Then 'Custom' Else ContainerTEUDs End)) As Container_, " & _
            " ISNULL(gdContainer.numVal1,0) As Container_CBM, " & _
            " ISNULL(gdContainer.numVal3,POHdr.ContainerTEU) As Container_TEU, " & _
            " Container_Weight = (Case When ISNULL(gdContainer.numVal2,0) > 0 Then lTrim(RTrim(Str(ISNULL(gdContainer.numVal2,0),12,3))) " & _
            "               +' '+ 'Kgs' Else '' End), " & _
            " " & _
            " ISNULL(AssoAddShip.DisplayName,'') as Ship_To, ISNULL(AssoAddBill.DisplayName,'') as Bill_To, " & _
            " POStat.NoOfSKU As Number_of_Items, " & _
            " Purchase_Order_CBM = (Case When ISNULL(POHdr.CBM,0) > 0 Then lTrim(RTrim(Str(ISNULL(POHdr.CBM,0),12,3))) Else '' End), " & _
            " Purchase_Order_Weight = (Case When ISNULL(POHdr.Weight,0) > 0 Then lTrim(RTrim(Str(ISNULL(POHdr.Weight,0),12,3))) " & _
            "               +' '+ (Case ISNULL(POHdr.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End), " & _
            " " & _
            " ISNULL(POItemHdr.IDescr,'') As Item_Specifications, " & _
            " Item_Dimensions = (Case LTRIM(RTRIM(ISNULL(POItemHdr.IDimn,''))) When '' Then '' Else Substring(ISNULL(POItemHdr.IDimn,''),3,100) " & _
            "               +' '+ (Case Substring(ISNULL(POItemHdr.IDimn,''),1,1) When '1' Then 'cm' Else 'inches' End) End), " & _
            " Item_Barcode = lTrim(RTrim((Case lTrim(RTrim(POItemHdr.UPCNo)) When '' Then '' " & _
            "               Else lTrim(RTrim(ISNULL(POItemHdr.BarCodeCaption,''))) +' '+ lTrim(RTrim(ISNULL(POItemHdr.UPCNo,''))) End))), " & _
            " ISNULL(POItemHdr.ItQtyContainer,0) As Item_Loadability, ISNULL(POItemHdr.CBM,0) As Item_CBM, " & _
            " Item_Weight = (Case When ISNULL(POItemHdr.Weight,0) > 0 Then lTrim(RTrim(Str(ISNULL(POItemHdr.Weight,0),12,3))) " & _
            "               +' '+ (Case ISNULL(POItemHdr.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End), " & _
            " " & _
            " ISNULL(POItemHdr.IPDescr,'') As Inner_Pack_Specifications, " & _
            " Inner_Pack_Dimensions = (Case LTRIM(RTRIM(ISNULL(POItemHdr.IPDimn,''))) When '' Then '' Else Substring(ISNULL(POItemHdr.IPDimn,''),3,100) " & _
            "               +' '+ (Case Substring(ISNULL(POItemHdr.IPDimn,''),1,1) When '1' Then 'cm' Else 'inches' End) End), " & _
            " ISNULL(POItemHdr.IPQty,0) As No_of_Items_per_Inner_Pack, ISNULL(POItemHdr.IPCBM,0) As Inner_Pack_CBM, " & _
            " Inner_Pack_Loadability = (Case When ISNULL(POItemHdr.IPQty,0) > 0 Then Convert(float, ISNULL(POItemHdr.ItQtyContainer,0)) / ISNULL(POItemHdr.IPQty,0) Else 0 End), " & _
            " Inner_Pack_Weight = (Case When ISNULL(POItemHdr.IPWt,0) > 0 Then lTrim(RTrim(Str(ISNULL(POItemHdr.IPWt,0),12,3))) " & _
            "               +' '+ (Case ISNULL(POItemHdr.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End), " & _
            " Inner_Pack_Barcode = lTrim(RTrim((Case lTrim(RTrim(POItemHdr.InnerBarcodeValue)) When '' Then '' " & _
            "               Else lTrim(RTrim(ISNULL(POItemHdr.InnerBarcode,''))) +' '+ lTrim(RTrim(ISNULL(POItemHdr.InnerBarcodeValue,''))) End))), " & _
            " " & _
            " ISNULL(sysMP.MainDescr,'') As Master_Pack_Type, " & _
            " Master_Pack_Dimensions = (Case LTRIM(RTRIM(ISNULL(POItemHdr.OPDescr,''))) When '' Then '' Else Substring(ISNULL(POItemHdr.OPDescr,''),3,100) " & _
            "               +' '+ (Case Substring(ISNULL(POItemHdr.OPDescr,''),1,1) When '1' Then 'cm' Else 'inches' End) End), " & _
            " ISNULL(POItemHdr.OPQty,0) As No_of_Items_per_Master_Pack, ISNULL(POItemHdr.OPCBM,0) As Master_Pack_CBM, " & _
            " Master_Pack_Loadability = (Case When ISNULL(POItemHdr.OPQty,0) > 0 Then Convert(float, ISNULL(POItemHdr.ItQtyContainer,0)) / ISNULL(POItemHdr.OPQty,0) Else 0 End), " & _
            " Master_Pack_Weight = (Case When ISNULL(POItemHdr.OPWt,0) > 0 Then lTrim(RTrim(Str(ISNULL(POItemHdr.OPWt,0),12,3))) " & _
            "               +' '+ (Case ISNULL(POItemHdr.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End), " & _
            " Master_Pack_Barcode = lTrim(RTrim((Case lTrim(RTrim(POItemHdr.MstPackBarcodeValue)) When '' Then '' " & _
            "               Else lTrim(RTrim(ISNULL(POItemHdr.MstPackBarcode,''))) +' '+ lTrim(RTrim(ISNULL(POItemHdr.MstPackBarcodeValue,''))) End))), " & _
            " " & _
            " ISNULL(POItemHdr.PalletDescr,'') As Pallet_Specifications, " & _
            " Pallet_Dimensions = (Case LTRIM(RTRIM(ISNULL(POItemHdr.PalletDimn,''))) When '' Then '' Else Substring(ISNULL(POItemHdr.PalletDimn,''),3,100) " & _
            "               +' '+ (Case Substring(ISNULL(POItemHdr.PalletDimn,''),1,1) When '1' Then 'cm' Else 'inches' End) End), " & _
            " ISNULL(POItemHdr.PalletQty,0) As No_of_Items_per_Pallet, ISNULL(POItemHdr.PalletCBM,0) As Pallet_CBM, " & _
            " Pallet_Loadability = (Case When ISNULL(POItemHdr.PalletQty,0) > 0 Then Convert(float, ISNULL(POItemHdr.ItQtyContainer,0)) / ISNULL(POItemHdr.PalletQty,0) Else 0 End), " & _
            " Pallet_Weight = (Case When ISNULL(POItemHdr.PalletWt,0) > 0 Then lTrim(RTrim(Str(ISNULL(POItemHdr.PalletWt,0),12,3))) " & _
            "               +' '+ (Case ISNULL(POItemHdr.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End), " & _
            " Pallet_Barcode = lTrim(RTrim((Case lTrim(RTrim(POItemHdr.PalletBarcodeValue)) When '' Then ''                 " & _
            "                                 Else Case lTrim(RTrim(POItemHdr.PalletBarcodeValue)) when '' then ''    " & _
            "	                                    else lTrim(RTrim(ISNULL(POItemHdr.PalletBarcode,''))) " & _
            "                                           +' '+ lTrim(RTrim(ISNULL(POItemHdr.PalletBarcodeValue,'')))End  End))), " & _
            " " & _
            " ISNULL(umAdd.UserName,'') As Created_by, POHdr.recAddDt As Created_on, " & _
            " ISNULL(um.UserName,'') As Modified_by, POHdr.recDt As Modified_on, " & _
            " Color_Code =(Case POHdr.ColorID When 1 Then 'Yellow' When 2 Then 'Green' Else 'Red' End)," & _
            " ISNULL(POItemHdr.ShippedQty,0) As Shipped_Quantity, ISNULL(POItemHdr.ShippedValue,0) as Shipped_Value, " & _
            " POItemHdr.ShipDt As Shipment_Date, " & _
            " Shipment_Delay_In_Days = (CASE WHEN POItemHdr.ShipDt is not null AND DateDiff(dd, ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt), POItemHdr.ShipDt) > 0 THEN DateDiff(dd, ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt), POItemHdr.ShipDt) ELSE 0 END), " & _
            " Shipment_Delay_In_Weeks = (CASE WHEN POItemHdr.ShipDt is not null AND DateDiff(wk, ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt), POItemHdr.ShipDt) > 0 THEN DateDiff(wk, ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt), POItemHdr.ShipDt) ELSE 0 END), " & _
            "  " & _
            " Balance_Quantity = (Case " & _
            "           When Convert(int,POHdr.Status) in (0,20,70) And ISNULL(POItemHdr.Status,0) in (0,20) And ISNULL(POItemHdr.Qty,0) >= ISNULL(POItemHdr.ShippedQty,0) " & _
            "                           Then ( ISNULL(POItemHdr.Qty,0) - ISNULL(POItemHdr.ShippedQty,0) ) " & _
            "           Else 0 End), " & _
            " " & _
            " Shipment_Status = (Case When ISNULL(POItemHdr.ShippedQty,0) <= 0 Then 'Not Shipped' " & _
            "                When ISNULL(POItemHdr.ShippedQty,0) >= ISNULL(POItemHdr.Qty,0) Then 'Shipped' " & _
            "                Else (Case When Convert(int,POHdr.Status) in (0,20,70) And ISNULL(POItemHdr.Status,0) in (0,20) Then 'Part Shipped' " & _
            "                           Else 'Short Shipped' End) " & _
            "       End), " & _
            " ISNULL(POHdr.POCancelReasonID, '') as _H_POCancelReasonID, ISNULL(gdCancelReasonPO.MainDescr, POHdr.POCancelReasonDescr) as POCancelReasonDescr, " & _
            " ISNULL(POItemHdr.POItemCancelReasonID, '') as _H_POItemCancelReasonID, ISNULL(gdCancelReasonPOItem.MainDescr, POItemHdr.POItemCancelReasonDescr) as POItemCancelReasonDescr, " & _
            " POHdr.pRowID as _H_POID, ISNULL(POItemHdr.pRowID,'') as _H_HdrID, ISNULL(POItemDtl.pRowID,'') as _H_DtlID, " & _
            " " & _
            " Convert(VarChar(100),null) as Invoice_No, Convert(Datetime,null) as Invoice_Date, " & _
            " Convert(Varchar(100),null) as Invoice_Status, Convert(Datetime,null) as Invoice_GoodReceiving_Date, Convert(Datetime,null) as Invoice_DocumentReceiving_Date, " & _
            " Convert(Varchar(100),null) as Invoice_Vessel_Name, Convert(Varchar(100),null) as Invoice_Vessel_Container_No, " & _
            " Convert(Varchar(100),null) as Invoice_AWB_BL_No, Convert(Datetime,null) as Invoice_AWB_BL_Date, " & _
            " Convert(Datetime,null) as Invoice_ETD, Convert(Datetime,null) as Invoice_SailOut_Date, Convert(Datetime,null) as Invoice_Vessel_ETA, " & _
            " Convert(Varchar(100),null) as Invoice_Ship_Via, Convert(Varchar(100),null) as Invoice_Port_Of_Loading, Convert(Varchar(100),null) as Invoice_Port_Of_Discharge, " & _
            " Convert(int,0) as Invoice_Payment_Lead_Days, Convert(Datetime,null) as Invoice_Payment_Due_Date, " & _
            " Convert(int,0) as Invoice_Payment_Overdue_Days, Convert(Datetime,null) as Invoice_Payment_Date, " & _
            " " & _
            " Original_Qty = dbo.POSKUQty(POItemHdr.pRowID), ISNULL(gdPrjname.MainDescr,'') As Project_Name, " & _
            " " & _
            " '' As Audit_No, Convert(Datetime,null) As Audit_Date, Convert(Datetime,null) As ReAudit_Date, '' As ComplianceDs, '' Auditor " & _
            " FROM POTnA " & _
            " INNER JOIN POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
            " INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.PoItemHdrID " & _
            " INNER JOIN POHdr on POHdr.pRowID = POItemHdr.POID " & _
            " INNER JOIN ItemMst on ItemMst.pRowID = POItemDtl.ItemID  " & _
            " INNER JOIN GenMst GenActivity On GenActivity.pGenRowID = POTnA.ActivityID " & _
            " Left Join ItemMst I1 on I1.pRowID = POItemHdr.ItemID " & _
            " Inner Join POStat on POStat.POID = POHdr.pRowID " & _
            " Inner Join AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
            " Inner Join AssoHeader Ven On Ven.pRowID = POHdr.VendorID " & _
            " Left join AssoAddress VenAdd on VenAdd.AssoID = POHdr.VendorID And VenAdd.AddrType='01' " & _
            " Left join GenMst VenAddZone on VenAddZone.pGenRowID = VenAdd.ZoneID " & _
            " Left Join AssoHeader co On co.pRowID = POHdr.CompanyID " & _
            " Left Join AssoContact AssoBuy On AssoBuy.pRowID = POHdr.BuyerID " & _
            " Left Join AssoContact Mer On Mer.pRowID = POHdr.MerchID " & _
            " Left Join AssoDepartment AssoDept on AssoDept.AssoID = Cust.pRowID and AssoDept.pRowID = POHdr.DeptID " & _
            " Left Join AssoAddress AssoAddShip On AssoAddShip.pRowID = POHdr.ShipTo " & _
            " Left Join AssoAddress AssoAddBill On AssoAddBill.pRowID = POHdr.BillTo " & _
            " Left Join AssoAddress gdCustBank On gdCustBank.pRowID = POHdr.CustomerBankID " & _
            " Left Join AssoAddress gdVenBank On gdVenBank.pRowID = POHdr.VendorBankID " & _
            " Left Join GenMst gdDept On gdDept.pGenRowID = AssoDept.DeptID " & _
            " Left Join TeamHdr Team On Team.pRowID = POHdr.TeamID " & _
            " Left Join UserMaster teamCo On teamCo.pUserID = team.COUserID " & _
            " Left Join SubTeamHeader umMR on umMR.pRowID = POHdr.MRTeam " & _
            " Left Join SubTeamHeader umLR on umLR.pRowID = POHdr.LRID " & _
            " Left Join SubTeamHeader umQR on umQR.pRowID = POHdr.QRID " & _
            " Left Join SubTeamHeader umQPA on umQPA.pRowID = POHdr.QPAID " & _
            " Left Join UserMaster um On um.pUserID = POHdr.recUser " & _
            " Left Join UserMaster umAdd On umAdd.pUserID = POHdr.recAddUser " & _
            " Left Join GenMst GenC On GenC.pGenRowID = POHdr.CurrencyID " & _
            " Left Join GenMst GenP On GenP.pGenRowID = POHdr.PriceTermID  " & _
            " Left Join GenMst GenPay On GenPay.pGenRowID = POHdr.PaymentID " & _
            " Left Join GenMst GenCVen On GenCVen.pGenRowID = POHdr.PurCurrencyID " & _
            " Left Join GenMst GenPayVen On GenPayVen.pGenRowID = POHdr.PurPaymentID " & _
            " Left Join GenMst GenS On GenS.pGenRowID = POHdr.ShipmentTerms  " & _
            " Left Join GenMst GenSea On GenSea.pGenRowID = POHdr.SeasonID " & _
            " Left Join GenMst gdPOLevel On gdPOLevel.GenID='350' And gdPOLevel.pGenRowID =  POHdr.POLevelID " & _
            " Left Join GenMst gdPOCategory On gdPOCategory.GenID='450' And gdPOCategory.pGenRowID =  POHdr.POCatgID " & _
            " Left Join AssoAddress gdCustomerStore On gdCustomerStore.pRowID = POItemHdr.CustomerStoreID " & _
            " Left join GenMst gdHdrClr On gdHdrClr.pGenRowID = POItemHdr.ColorID And gdHdrClr.GenID = '010' " & _
            " Left join GenMst gdDtlClr On gdDtlClr.pGenRowID = POItemDtl.ColorID And gdDtlClr.GenID = '010' " & _
            " Left join GenMst GenProd On GenProd.pGenRowID = ItemMst.ProdID  " & _
            " Left join GenMst GenProdSubCatg On GenProdSubCatg.pGenRowID = GenProd.chrVal3 " & _
            " Left join GenMst GenProdCatg On GenProdCatg.pGenRowID = GenProdSubCatg.chrVal1 " & _
            " Left join GenMst GenShip On GenShip.pGenRowID = POItemHdr.ShipModeID " & _
            " Left join GenMst GenPortL On GenPortL.pGenRowID = POItemHdr.PortOfLoadingID " & _
            " Left join GenMst GenPortD On GenPortD.pGenRowID = POItemHdr.PortOfDischargeID " & _
            " Left join GenMst gdUnitID On gdUnitID.pGenRowID = POItemHdr.UnitID " & _
            " Left join GenMst gdContainer On gdContainer.pGenRowID = POHdr.ContainerID " & _
            " Left join sysData22 sysMP On sysMP.GenID = '40' And sysMP.MainID = POItemHdr.MPType " & _
            " Left Join GenMst gdCancelReasonPO On gdCancelReasonPO.GenID = '345' And gdCancelReasonPO.pGenRowID = POHdr.POCancelReasonID " & _
            " Left Join GenMst gdCancelReasonPOItem On gdCancelReasonPOItem.GenID = '345' And gdCancelReasonPOItem.pGenRowID = POItemHdr.POItemCancelReasonID  " & _
            " Left Join GenMst gdPrjName On gdPrjName.GenID='485' And gdPrjName.pGenRowID =  POHdr.ProjectName " & _
            " Left Join AssoHeader Ven2 On Ven2.pRowID = POHdr.VendorID2 " & _
            " Left Join AssoContact CustDesigner On CustDesigner.AssoID = ItemMst.CustomerID AND CustDesigner.pRowID = ItemMst.DesignerID  " & _
            " Left Join AssoContact CustProductManager On CustProductManager.AssoID = ItemMst.CustomerID AND CustProductManager.pRowID = ItemMst.ProductManagerID " & _
            " Left join GenMst GenTheme On GenTheme.pGenRowID = ItemMst.ThemeID " & _
            " Left join GenMst GenClass On GenClass.pGenRowID = ItemMst.ClassificationID " & _
            " Left join GenMst GenFab On GenFab.pGenRowID = ItemMst.FabricationProcedureID " & _
            " Left join GenMst GenBrand On GenBrand.pGenRowID = ItemMst.BrandID " & _
            " Left join GenMst GenComp On GenComp.pGenRowID = ItemMst.ComposID " & _
            " Left join GenMst GenQuot On GenQuot.pGenRowID = ItemMst.QCatgID " & _
            " Left join GenMst gdSzGrp On gdSzGrp.pGenRowID = ItemMst.SizeGroupID " & _
            " Left Join TnAMasterRoute TnAMst on TnAMst.pRowID = ISNULL(ItemMst.TnAID,ISNULL(Cust.WorkFlowID,GenProd.ChrVal2)) " & _
            " Left join GenMst GenWCareD On GenWCareD.pGenRowID = ItemMst.WashcareDryingID" & _
            " Left join GenMst GenWCareW On GenWCareW.pGenRowID = ItemMst.WashcareWashingID " & _
            " Left join GenMst GenWCareC On GenWCareC.pGenRowID = ItemMst.WashcareColorfastnessID " & _
            " Left join GenMst GenWCareCl On GenWCareCl.pGenRowID = ItemMst.WashcareCleaningID " & _
            " Left join GenMst GenWCareI On GenWCareI.pGenRowID = ItemMst.WashcareIroningID "
        ' ==============================================================================================

        ' == Advance Search ============================================================================
        strView &= " WHERE 1=1 " & strWhere
        strView &= " " & strAddOnWhere & " "
        ' ==============================================================================================

        ' == Finalize Query ============================================================================
        strWhere = ""
        If iRecType < 1 Then
            strWhere &= " AND ISNULL(v.Inspection_Date,'1-Jan-1990') < v.PlanDate "
        Else

        End If
        strSql = " Select v.*, Shipped_versus_Inspected_Quantity = (v.Shipped_Quantity - v.Inspected_Quantity_Till_Date) " & _
            " FROM (" & strView & ") v" & _
            " WHERE 1=1 " & strWhere
        ' ==============================================================================================
        Return strSql
    End Function

    Private Function GetQuery_Inspection_Detailed() As String
        Dim strQuery, strSql, strPOTypes, strWhere, strPlan, strView, strValue, strExtraView As String
        Dim blnShowCommercialInfo, IsPOApprovalEnabled As Boolean
        strAddOnWhere = GetAdditionalCriteriaInspection()
        strPOTypes = "900011"
        blnShowCommercialInfo = MISReportFx.CommonFxn.GetOption("301015011") Or Not MISReportFx.CommonFxn.GetOption("301015044")
        IsPOApprovalEnabled = Val(MISReportFx.CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0
        strValue = ""

        ' == Build Where ===============================================================================
        strWhere = ""
        ' ------------------- Build Done, But Not Completed Where Clause / Build Completed Where Clause -----------
        strWhere = " And QRHdr.InspectionDt >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " _
            & " And DateAdd(d, -1, QRHdr.InspectionDt) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
        ' ---------------------------------------------------------------------------------------------------------
        ' ==============================================================================================

        ' == If Columns are Picked to VIEW =============================================================
        If dtUserColumnHdr.Select("FieldName='No_of_Extensions'").Length > 0 Then
            strValue &= "(Select Count(*) From POItemHdrDeliveryExtension DlyExtn Where DlyExtn.POItemHdrID = POItemHdr.pRowID) As No_of_Extensions, "
        Else
            strValue &= "0 As No_of_Extensions, "
        End If

        If dtUserColumnHdr.Select("FieldName='Reason_for_Extension'").Length > 0 Then
            strValue &= "ISNULL((Select Top 1 DlyExtn.ExtnRemarks From POItemHdrDeliveryExtension DlyExtn Where DlyExtn.POItemHdrID = POItemHdr.pRowID And DlyExtn.ExtnRemarks <> '' Order by pRowID Desc),'') As Reason_for_Extension, "
        Else
            strValue &= "0 As Reason_for_Extension, "
        End If

        If dtUserColumnHdr.Select("(FieldName='Inspected_Quantity_Till_Date' Or FieldName='Shipped_versus_Inspected_Quantity')").Length > 0 Then
            strValue &= "ISNULL((Select MIN(Round(ISNULL(tbl.AcceptedQty,0) / (Case When QRPO.QtySet <= 0 Then 1 Else QRPO.QtySet End),0)) As AcceptedSetQty  " & _
                    "	    From POItemDtl QRPO  " & _
                    "	    Left Join (Select QRP.POItemDtlRowID, Sum(QRP.AcceptedQty) As AcceptedQty From QRPOItemDtl QRP  " & _
                    "		        Inner Join QRFeedbackhdr QRH on QRH.pRowID = QRP.QRHdrID  " & _
                    "                         And QRH.ActivityID = 'SYS0000003' And QRH.Status in ('40','45','50')  " & _
                    "		        Group by QRP.POItemDtlRowID) tbl On tbl.POItemDtlRowID = QRPO.pRowID  " & _
                    "	    Where QRPO.POItemHdrID = POItemHdr.pRowID),0) As Inspected_Quantity_Till_Date, "
        Else
            strValue &= "0 As Inspected_Quantity_Till_Date, "
        End If

        If dtUserColumnHdr.Select("FieldName='Comments_'").Length > 0 Then
            strValue &= "Convert(varchar(10), (Select Count(*) from Comment c1 " & _
                    "                   Where ( (c1.ContextType = '51' And c1.ContextID = POHdr.pRowID) " & _
                    "                           Or (c1.ContextType = '52' And c1.ContextID = POItemHdr.pRowID) ) " & _
                    "                       And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
                    "                               Where cl1.CommentHdrID = c1.pRowID And cl1.recUser = '" & MISReportFx.UserID & "') /* Not Read */ " & _
                    "       )) " & _
                    " + ' of ' + " & _
                    " Convert(varchar(10), (Select Count(*) from Comment c1 " & _
                    "                   Where ( (c1.ContextType = '51' And c1.ContextID = POHdr.pRowID) " & _
                    "                           Or (c1.ContextType = '52' And c1.ContextID = POItemHdr.pRowID) ) " & _
                    "       )) + ' Unread' as Comments_, "
        Else
            strValue &= "0 As Comments_, "
        End If

        If dtUserColumnHdr.Select("FieldName='Enclosures_'").Length > 0 Then
            strValue &= "Convert(varchar(10),(Select Count(*) From Enclosures e1 " & _
                "                           Where (e1.ContextType = '51' And e1.ContextID = POHdr.pRowID) " & _
                "                               Or (e1.ContextType = '52' And e1.ContextID = POItemHdr.pRowID) " & _
                "                   )) + ' Enclosure(s)' as Enclosures_, "
        Else
            strValue &= "0 As Enclosures_, "
        End If
        If dtUserColumnHdr.Select("FieldName='Item_Type'").Length > 0 Then
            strValue &= " Item_Type = (Case When (Case When POItemHdr.ItemRepeat is not null Then POItemHdr.ItemRepeat Else dbo.IsSKURepeat(POItemHdr.pRowID) End) > 0 Then 'Repeat' Else 'New' End), "
        Else
            strValue &= "'' As Item_Type, "
        End If

        If dtUserColumnHdr.Select("FieldName='POTnA_Message'").Length > 0 Then
            strValue &= " POTnA_Message = ISNULL(dbo.GetPOTnAMessage(POItemDtl.pRowID, 0), ''), "
        Else
            strValue &= "'' As POTnA_Message, "
        End If

        ' ==============================================================================================

        ' == Base Query ================================================================================
        strView = " Select 0 As RecType, POItemDtl.pRowID As AddOnVal1, QRHdr.pRowID AS RowID, " & _
            " POHdr.pRowID As PO_ID, POHdr.IIPONo as Temporary_PO_No, POHdr.ReciptDate As Order_Receipt_Date, " & _
            " Convert(int, POHdr.POType) As POTypeID," & _
            " ISNULL(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS Buyer_PO_No, " & _
            " ISNULL(POHdr.FileNumber,'') AS FileNumber, POHdr.BuyerPODt AS Buyer_PO_Date, " & _
            " ISNULL(Cust.DisplayName,'') as Customer, ISNULL(co.DisplayName,'') as Company_, " & _
            " ISNULL(gdCustomerStore.DisplayName,'') + (CASE WHEN ISNULL(gdCustomerStore.chrVal1,'') <> '' THEN ' (' + ISNULL(gdCustomerStore.chrVal1,'') + ')' ELSE '' END) As Customer_Store, " & _
            " ISNULL(Ven.DisplayName,'') as Vendor, ISNULL(Ven2.DisplayName,'') as Vendor2, ISNULL(VenAddZone.MainDescr,'') As Vendor_Zone, " & _
            " ISNULL(ItemMst.ItemNo,'') As Item_No, ISNULL(ItemMst.ItemDescr,'') As Item_Description, ISNULL(gdDtlClr.MainDescr,'') As Color_, " & _
            " Unit_ = (Case ISNULL(gdUnitID.Abbrv,'') When '' Then ISNULL(gdUnitID.MainDescr,'') Else ISNULL(gdUnitID.Abbrv,'') End), " & _
            " ISNULL(POItemHdr.HotStatus,0) As _IMG_HotStatus, ISNULL(POItemHdr.pRowID,'') As _H_IMG_HotStatus, " & _
            " ISNULL(POItemHdr.Status, 0) As POItemStatus, ISNULL(POHdr.Status, 0) As POStatus, " & _
            " " & strValue & " " & _
            " ISNULL(ItemMst.DesignerID,'') As DesignerID, ISNULL(CustDesigner.DisplayName,'') as Technician, " & _
            " ISNULL(ItemMst.ProductManagerID,'') As ProductManagerID, ISNULL(CustProductManager.DisplayName,'') as Product_Manager, " & _
            " ISNULL(POItemDtl.OrderQty,0) As Order_Quantity, ISNULL(POItemHdr.PurPrice,0) As Purchase_Set_Price_per_unit, " & _
            " Vendor_Purchase_Order_Value = (ISNULL(POItemHdr.PurPrice,0)*ISNULL(POItemHdr.Qty,0)), " & _
            " Balance_Vendor_Purchase_Order_Value = (Case " & _
            "           When Convert(int,POHdr.Status) in (0,20,70) And ISNULL(POItemHdr.Status,0) in (0,20)  And ISNULL(POItemHdr.Qty,0) >= ISNULL(POItemHdr.ShippedQty,0) " & _
            "                           Then ( ISNULL(POItemHdr.Qty,0) - ISNULL(POItemHdr.ShippedQty,0) ) * ISNULL(POItemHdr.PurPrice,0) " & _
            "           Else 0 End), "
        If blnShowCommercialInfo Then
            strView &= " ISNULL(POItemHdr.Price,0) as Set_Price_per_unit, POItemHdr.LDP As Retail_Price, " & _
                " Order_Value = (ISNULL(POItemHdr.Price,0)*ISNULL(POItemHdr.Qty,0)), POStat.Amount As Purchase_Order_Value, " & _
                " Price_After_Discount = (ISNULL(POItemHdr.Price,0) * (100 - ISNULL(GenPay.numVal2,0)) / 100), " & _
                " Order_Value_After_Discount = (ISNULL(POItemHdr.Qty,0) * ISNULL(POItemHdr.Price,0) * (100 - ISNULL(GenPay.numVal2,0)) / 100), " & _
                " Balance_Value = (Case " & _
                "           When Convert(int,POHdr.Status) in (0,20,70) And ISNULL(POItemHdr.Status,0) in (0,20)  And ISNULL(POItemHdr.Qty,0) >= ISNULL(POItemHdr.ShippedQty,0) " & _
                "                           Then ( ISNULL(POItemHdr.Qty,0) - ISNULL(POItemHdr.ShippedQty,0) ) * ISNULL(POItemHdr.Price,0) " & _
                "           Else 0 End), " & _
                " " & _
                " POItemHdr.DeliveryDt as Delivery_Date, POItemHdr.ConfirmDelDt as Confirm_Delivery_Date, " & _
                " ISNULL(POItemHdr.ETD,ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)) As ETD," & _
                " ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt) as Latest_Delivery_Date ," & _
                " POItemHdr.InDCDate as In_DC_Date, POItemHdr.InStoreDate as In_Store_Date, "
        Else
            strView &= " 0 As Set_Price_per_unit, 0 As Retail_Price, 0 As Order_Value, 0 As Purchase_Order_Value, " & _
                " 0 As Price_After_Discount, 0 As Order_Value_After_Discount, 0 As Balance_Value, " & _
                " Convert(datetime, null) As Delivery_Date, Convert(datetime, null) As Confirm_Delivery_Date, " & _
                " ISNULL(POItemHdr.ETD,ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt))) As ETD," & _
                " ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt)) as Latest_Delivery_Date ," & _
                " Convert(datetime, null) As In_DC_Date, Convert(datetime, null) As In_Store_Date, "
        End If

        strView &= " ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt) As Shipment_Target_Date, POItemHdr.ConfirmDelDt, POItemHdr.ETD AS ETDDate," & _
            " POItemHdr.ExFactory as Ex_Factory_Date, POItemHdr.ExtendedDt As Extended_Date, " & _
            " POItemDtl.StartDt As TnA_Start_Date, POItemDtl.EndDt As TnA_Delivery_Target, POItemDtl.TnAAddDt As TnA_Generation_Date, " & _
            " " & MISReportFx.POFxn.GetUserInPOTeamCount(Val(MISReportFx.CommonFxn.Company.Company.Item("POTnAOwner"))) & " As IsTnAOwner ," & _
            " ISNULL(Team.TeamDescr,'') as Team_, ISNULL(teamCo.UserName,'') as Coordinator_,  ISNULL(umMR.UserName,'') as M_R, " & _
            " ISNULL(umLR.UserName,'') as L_R,  ISNULL(umQR.UserName,'') as Q_R, ISNULL(sdQR.UserName,'') as Inspector, ISNULL(umQPA.UserName,'') as Q_P_A, " & _
            " ISNULL(GenProdCatg.MainDescr,'') As Product_Category, ISNULL(GenProdSubCatg.MainDescr,'') As Product_Sub_Category, " & _
            " ISNULL(GenProd.MainDescr,'') As Product_, ISNULL(I1.ItemNo,'') As Set_No, " & _
            " Set_Description = (Case When ISNULL(I1.ItemNo,'') = '' then  ISNULL(POItemHdr.ItemSet,'') else ISNULL(I1.ItemDescr,'') End), " & _
            " ISNULL(gdHdrClr.MainDescr,'') As Set_Color_, " & _
            " ISNULL(POItemHdr.CustomerItemRef,'') as Customer_Item_Reference, " & _
            " ISNULL(POItemHdr.CustomerItemRef2,'') as Customer_Article_No, " & _
            " ISNULL(GenFab.MainDescr,'') As FabricationProcedureDescr,  " & _
            " ISNULL(POItemHdr.CustomerItemDescr,'') as Customer_Item_Description, " & _
            " ISNULL(POItemHdr.VendorItemRef,'') as Vendor_Item_Reference, " & _
            " ISNULL(AssoBuy.DisplayName,'') as Buyer, ISNULL(gdDept.MainDescr,'') as Buyer_Department, " & _
            " ISNULL(Mer.DisplayName,'') as Vendor_Contact_Person, " & _
            " Currency = (Case ISNULL(GenC.Abbrv,'') When '' Then ISNULL(GenC.MainDescr,'') Else ISNULL(GenC.Abbrv,'') End), " & _
            " Price_Term = (Case ISNULL(GenP.Abbrv,'') When '' Then ISNULL(GenP.MainDescr,'') Else ISNULL(GenP.Abbrv,'') End), " & _
            " Payment_Term = (Case ISNULL(GenPay.Abbrv,'') When '' Then ISNULL(GenPay.MainDescr,'') Else ISNULL(GenPay.Abbrv,'') End), " & _
            " Vendor_Currency = (Case ISNULL(GenCVen.Abbrv,'') When '' Then ISNULL(GenCVen.MainDescr,'') Else ISNULL(GenCVen.Abbrv,'') End), " & _
            " Vendor_Payment_Term = (Case ISNULL(GenPayVen.Abbrv,'') When '' Then ISNULL(GenPayVen.MainDescr,'') Else ISNULL(GenPayVen.Abbrv,'') End), " & _
            " ISNULL(VenAdd.Address, '') As venAddress, ISNULL(VenAdd.City,'') As venCity, ISNULL(VenAdd.State,'') As venState, " & _
            " venEmail = (CASE WHEN ISNULL(VenAdd.Email,'') <> '' THEN ISNULL(VenAdd.Email,'') ELSE ISNULL(Ven.Email,'') END), " & _
            " ISNULL(GenSea.MainDescr,'') as Season_,  ISNULL(GenShip.MainDescr, '') As Ship_Via, " & _
            " ISNULL(GenPortL.MainDescr, '') As Port_of_Loading, " & _
            " ISNULL(GenPortD.MainDescr, '') As Port_of_Discharge, POItemHdr.Destination As Final_Destination, " & _
            " ISNULL(GenS.MainDescr,'') as Shipment_Terms, POHdr.PaddingDays As Padding_Days, " & _
            " ISNULL(POTnA.ActivityID,'') as ActivityID, ISNULL(GenActivity.MainDescr,'') As Activity_, " & _
            " POTnA.EstimatedDt As Target_Date, POTnA.PlanDt As Plan_Date,  " & _
            " TNA_Status = (Case When DateDiff(day, POTnA.EstimatedDt, getdate()) >= 0 Then 'Overdue' Else 'Pending' End), " & _
            " " & IIf(Val(arrParamString(31)) > 1, "ISNULL(POTnA.PlanDt,POTnA.EstimatedDt)", IIf(Val(arrParamString(31)) > 0, "POTnA.PlanDt", "POTnA.EstimatedDt")) & " As PlanDate, " & _
            " ISNULL(sysStatus.MainDescr,'') AS Inspection_Status, " & _
            " QRHdr.InspectionDt As Inspection_Date, " & _
            " POTnA.ActualDt As Actual_Date, " & _
            " Status = (Case " & _
            "           When (POHdr.Status = '50' And ISNULL(POItemHdr.Status,0) <> 65) Or ISNULL(POItemHdr.Status,0) = 50 Then 'Cancel' " & _
            "           When (POHdr.Status = '65' And ISNULL(POItemHdr.Status,0) <> 50) Or ISNULL(POItemHdr.Status,0) = 65 Then 'Close' " & _
            "           When (Convert(int,POHdr.Status) = 20 And ISNULL(POItemHdr.Status,0) in (0,20) ) Or (Convert(int,POHdr.Status) in (0,20,70) And ISNULL(POItemHdr.Status,0) = 20) Then 'On Hold' " & _
            "           When (Convert(int,POHdr.Status) = 0 And " & IIf(IsPOApprovalEnabled, "1", "0") & " > 0) Then 'On Hold' " & _
            "           Else 'In-progress' " & _
            "       End), " & _
            " Order_Type = (Case POHdr.OrderType When 1 Then 'Repeat'  when '2' then 'Promotional' Else 'Initial' End), " & _
            " ISNULL(gdPOLevel.MainDescr,'') As PO_Level, ISNULL(gdPOCategory.MainDescr,'') As PO_Category, " & _
            " ISNULL(dbo.getItemMaterialDescr(ItemMst.pRowID),'') As Base_Material, POItemDtl.TnARemarks As TnA_Remarks, " & _
            " POItemDtl.QtySet As Qty_per_set, " & _
            " POHdr.PORemarks As PO_Remarks, POItemHdr.Remarks As Item_Remarks, " & _
            " " & _
            " POHdr.POVerifiedON As PO_Verified_ON, POHdr.PIReceivedON As P_I_Received_ON, POHdr.PINO As P_I_No, POHdr.PIDate As P_I_Date, " & _
            " POHdr.PIModifiedON As P_I_Last_Modified_ON, POHdr.PISentON As P_I_Sent_ON, ISNULL(gdVenBank.DisplayName,'') As Vendor_Bank_, " & _
            " ISNULL(POHdr.LCNotRequired,0) As _h_LC_Not_Required, POHdr.LCExpectedON As LC_Expected_ON, POHdr.LCReceivedON As LC_Received_ON, " & _
            " ISNULL(POHdr.LCNo,'') As LC_No, POHdr.LCDate As LC_Date, POHdr.LCExpiryON As LC_Expiry_ON, ISNULL(gdCustBank.DisplayName,'') As Customer_Bank_, " & _
            " " & _
            " Item_Image = Case ISNULL(ItemMst.ImageName,'') When '' Then null Else Rtrim(Ltrim('Community\Images\' + ISNULL(ItemMst.ImageName,'') )) End, " & _
            " Convert(int,120) as _h_Item_Image_Width, Convert(int,120) as _h_Item_Image_Height,Isnull(ItemMst.ImageExtn,'') as _h_Item_Image_ReportExtn, " & _
            " " & _
            " ISNULL(ItemMst.IntroCode, '') As IntroCode, ISNULL(ItemMst.IntroCode2, '') As IntroCode2, " & _
            " ISNULL(ItemMst.ItemBriefDescr,'') as ItemBriefDescr, ISNULL(ItemMst.HSCode,'') as HS_Code," & _
            " ISNULL(GenTheme.MainDescr,'') As Theme_, ISNULL(GenClass.MainDescr,'') As Classification_, " & _
            " ISNULL(GenBrand.MainDescr,'') As Brand_, ISNULL(gdSzGrp.MainDescr,'') As Size_Group_, " & _
            " ISNULL(GenComp.MainDescr,ItemMst.ComposDescr) As Composition_, ISNULL(GenQuot.MainDescr,'') As Quota_Category_, " & _
            " ISNULL(GenWCareD.MainDescr,'') As Washcare_Drying_, ISNULL(GenWCareW.MainDescr,'') As Washcare_Washing_, " & _
            " ISNULL(GenWCareC.MainDescr,'') As Washcare_Color_Fastness_, ISNULL(GenWCareCl.MainDescr,'') As Washcare_Cleaning_, " & _
            " ISNULL(GenWCareI.MainDescr,'') As Washcare_Ironing_, " & _
            " " & _
            " ISNULL(gdContainer.MainDescr,(Case POHdr.ContainerTEUDs When '' Then 'Custom' Else ContainerTEUDs End)) As Container_, " & _
            " ISNULL(gdContainer.numVal1,0) As Container_CBM, " & _
            " ISNULL(gdContainer.numVal3,POHdr.ContainerTEU) As Container_TEU, " & _
            " Container_Weight = (Case When ISNULL(gdContainer.numVal2,0) > 0 Then lTrim(RTrim(Str(ISNULL(gdContainer.numVal2,0),12,3))) " & _
            "               +' '+ 'Kgs' Else '' End), " & _
            " " & _
            " ISNULL(AssoAddShip.DisplayName,'') as Ship_To, ISNULL(AssoAddBill.DisplayName,'') as Bill_To, " & _
            " POStat.NoOfSKU As Number_of_Items, " & _
            " Purchase_Order_CBM = (Case When ISNULL(POHdr.CBM,0) > 0 Then lTrim(RTrim(Str(ISNULL(POHdr.CBM,0),12,3))) Else '' End), " & _
            " Purchase_Order_Weight = (Case When ISNULL(POHdr.Weight,0) > 0 Then lTrim(RTrim(Str(ISNULL(POHdr.Weight,0),12,3))) " & _
            "               +' '+ (Case ISNULL(POHdr.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End), " & _
            " " & _
            " ISNULL(POItemHdr.IDescr,'') As Item_Specifications, " & _
            " Item_Dimensions = (Case LTRIM(RTRIM(ISNULL(POItemHdr.IDimn,''))) When '' Then '' Else Substring(ISNULL(POItemHdr.IDimn,''),3,100) " & _
            "               +' '+ (Case Substring(ISNULL(POItemHdr.IDimn,''),1,1) When '1' Then 'cm' Else 'inches' End) End), " & _
            " Item_Barcode = lTrim(RTrim((Case lTrim(RTrim(POItemHdr.UPCNo)) When '' Then '' " & _
            "               Else lTrim(RTrim(ISNULL(POItemHdr.BarCodeCaption,''))) +' '+ lTrim(RTrim(ISNULL(POItemHdr.UPCNo,''))) End))), " & _
            " ISNULL(POItemHdr.ItQtyContainer,0) As Item_Loadability, ISNULL(POItemHdr.CBM,0) As Item_CBM, " & _
            " Item_Weight = (Case When ISNULL(POItemHdr.Weight,0) > 0 Then lTrim(RTrim(Str(ISNULL(POItemHdr.Weight,0),12,3))) " & _
            "               +' '+ (Case ISNULL(POItemHdr.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End), " & _
            " " & _
            " ISNULL(POItemHdr.IPDescr,'') As Inner_Pack_Specifications, " & _
            " Inner_Pack_Dimensions = (Case LTRIM(RTRIM(ISNULL(POItemHdr.IPDimn,''))) When '' Then '' Else Substring(ISNULL(POItemHdr.IPDimn,''),3,100) " & _
            "               +' '+ (Case Substring(ISNULL(POItemHdr.IPDimn,''),1,1) When '1' Then 'cm' Else 'inches' End) End), " & _
            " ISNULL(POItemHdr.IPQty,0) As No_of_Items_per_Inner_Pack, ISNULL(POItemHdr.IPCBM,0) As Inner_Pack_CBM, " & _
            " Inner_Pack_Loadability = (Case When ISNULL(POItemHdr.IPQty,0) > 0 Then Convert(float, ISNULL(POItemHdr.ItQtyContainer,0)) / ISNULL(POItemHdr.IPQty,0) Else 0 End), " & _
            " Inner_Pack_Weight = (Case When ISNULL(POItemHdr.IPWt,0) > 0 Then lTrim(RTrim(Str(ISNULL(POItemHdr.IPWt,0),12,3))) " & _
            "               +' '+ (Case ISNULL(POItemHdr.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End), " & _
            " Inner_Pack_Barcode = lTrim(RTrim((Case lTrim(RTrim(POItemHdr.InnerBarcodeValue)) When '' Then '' " & _
            "               Else lTrim(RTrim(ISNULL(POItemHdr.InnerBarcode,''))) +' '+ lTrim(RTrim(ISNULL(POItemHdr.InnerBarcodeValue,''))) End))), " & _
            " " & _
            " ISNULL(sysMP.MainDescr,'') As Master_Pack_Type, " & _
            " Master_Pack_Dimensions = (Case LTRIM(RTRIM(ISNULL(POItemHdr.OPDescr,''))) When '' Then '' Else Substring(ISNULL(POItemHdr.OPDescr,''),3,100) " & _
            "               +' '+ (Case Substring(ISNULL(POItemHdr.OPDescr,''),1,1) When '1' Then 'cm' Else 'inches' End) End), " & _
            " ISNULL(POItemHdr.OPQty,0) As No_of_Items_per_Master_Pack, ISNULL(POItemHdr.OPCBM,0) As Master_Pack_CBM, " & _
            " Master_Pack_Loadability = (Case When ISNULL(POItemHdr.OPQty,0) > 0 Then Convert(float, ISNULL(POItemHdr.ItQtyContainer,0)) / ISNULL(POItemHdr.OPQty,0) Else 0 End), " & _
            " Master_Pack_Weight = (Case When ISNULL(POItemHdr.OPWt,0) > 0 Then lTrim(RTrim(Str(ISNULL(POItemHdr.OPWt,0),12,3))) " & _
            "               +' '+ (Case ISNULL(POItemHdr.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End), " & _
            " Master_Pack_Barcode = lTrim(RTrim((Case lTrim(RTrim(POItemHdr.MstPackBarcodeValue)) When '' Then '' " & _
            "               Else lTrim(RTrim(ISNULL(POItemHdr.MstPackBarcode,''))) +' '+ lTrim(RTrim(ISNULL(POItemHdr.MstPackBarcodeValue,''))) End))), " & _
            " " & _
            " ISNULL(POItemHdr.PalletDescr,'') As Pallet_Specifications, " & _
            " Pallet_Dimensions = (Case LTRIM(RTRIM(ISNULL(POItemHdr.PalletDimn,''))) When '' Then '' Else Substring(ISNULL(POItemHdr.PalletDimn,''),3,100) " & _
            "               +' '+ (Case Substring(ISNULL(POItemHdr.PalletDimn,''),1,1) When '1' Then 'cm' Else 'inches' End) End), " & _
            " ISNULL(POItemHdr.PalletQty,0) As No_of_Items_per_Pallet, ISNULL(POItemHdr.PalletCBM,0) As Pallet_CBM, " & _
            " Pallet_Loadability = (Case When ISNULL(POItemHdr.PalletQty,0) > 0 Then Convert(float, ISNULL(POItemHdr.ItQtyContainer,0)) / ISNULL(POItemHdr.PalletQty,0) Else 0 End), " & _
            " Pallet_Weight = (Case When ISNULL(POItemHdr.PalletWt,0) > 0 Then lTrim(RTrim(Str(ISNULL(POItemHdr.PalletWt,0),12,3))) " & _
            "               +' '+ (Case ISNULL(POItemHdr.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End), " & _
            " Pallet_Barcode = lTrim(RTrim((Case lTrim(RTrim(POItemHdr.PalletBarcodeValue)) When '' Then ''                 " & _
            "                                 Else Case lTrim(RTrim(POItemHdr.PalletBarcodeValue)) when '' then ''    " & _
            "	                                    else lTrim(RTrim(ISNULL(POItemHdr.PalletBarcode,''))) " & _
            "                                           +' '+ lTrim(RTrim(ISNULL(POItemHdr.PalletBarcodeValue,'')))End  End))), " & _
            " " & _
            " ISNULL(umAdd.UserName,'') As Created_by, POHdr.recAddDt As Created_on, " & _
            " ISNULL(um.UserName,'') As Modified_by, POHdr.recDt As Modified_on, " & _
            " Color_Code =(Case POHdr.ColorID When 1 Then 'Yellow' When 2 Then 'Green' Else 'Red' End)," & _
            " ISNULL(POItemHdr.ShippedQty,0) As Shipped_Quantity, ISNULL(POItemHdr.ShippedValue,0) as Shipped_Value, " & _
            " POItemHdr.ShipDt As Shipment_Date, " & _
            " Shipment_Delay_In_Days = (CASE WHEN POItemHdr.ShipDt is not null AND DateDiff(dd, ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt), POItemHdr.ShipDt) > 0 THEN DateDiff(dd, ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt), POItemHdr.ShipDt) ELSE 0 END), " & _
            " Shipment_Delay_In_Weeks = (CASE WHEN POItemHdr.ShipDt is not null AND DateDiff(wk, ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt), POItemHdr.ShipDt) > 0 THEN DateDiff(wk, ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt), POItemHdr.ShipDt) ELSE 0 END), " & _
            "  " & _
            " Balance_Quantity = (Case " & _
            "           When Convert(int,POHdr.Status) in (0,20,70) And ISNULL(POItemHdr.Status,0) in (0,20) And ISNULL(POItemHdr.Qty,0) >= ISNULL(POItemHdr.ShippedQty,0) " & _
            "                           Then ( ISNULL(POItemHdr.Qty,0) - ISNULL(POItemHdr.ShippedQty,0) ) " & _
            "           Else 0 End), " & _
            " " & _
            " Shipment_Status = (Case When ISNULL(POItemHdr.ShippedQty,0) <= 0 Then 'Not Shipped' " & _
            "                When ISNULL(POItemHdr.ShippedQty,0) >= ISNULL(POItemHdr.Qty,0) Then 'Shipped' " & _
            "                Else (Case When Convert(int,POHdr.Status) in (0,20,70) And ISNULL(POItemHdr.Status,0) in (0,20) Then 'Part Shipped' " & _
            "                           Else 'Short Shipped' End) " & _
            "       End), " & _
            " ISNULL(POHdr.POCancelReasonID, '') as _H_POCancelReasonID, ISNULL(gdCancelReasonPO.MainDescr, POHdr.POCancelReasonDescr) as POCancelReasonDescr, " & _
            " ISNULL(POItemHdr.POItemCancelReasonID, '') as _H_POItemCancelReasonID, ISNULL(gdCancelReasonPOItem.MainDescr, POItemHdr.POItemCancelReasonDescr) as POItemCancelReasonDescr, " & _
            " POHdr.pRowID as _H_POID, ISNULL(POItemHdr.pRowID,'') as _H_HdrID, ISNULL(POItemDtl.pRowID,'') as _H_DtlID, " & _
            " " & _
            " Convert(VarChar(100),null) as Invoice_No, Convert(Datetime,null) as Invoice_Date, " & _
            " Convert(Varchar(100),null) as Invoice_Status, Convert(Datetime,null) as Invoice_GoodReceiving_Date, Convert(Datetime,null) as Invoice_DocumentReceiving_Date, " & _
            " Convert(Varchar(100),null) as Invoice_Vessel_Name, Convert(Varchar(100),null) as Invoice_Vessel_Container_No, " & _
            " Convert(Varchar(100),null) as Invoice_AWB_BL_No, Convert(Datetime,null) as Invoice_AWB_BL_Date, " & _
            " Convert(Datetime,null) as Invoice_ETD, Convert(Datetime,null) as Invoice_SailOut_Date, Convert(Datetime,null) as Invoice_Vessel_ETA, " & _
            " Convert(Varchar(100),null) as Invoice_Ship_Via, Convert(Varchar(100),null) as Invoice_Port_Of_Loading, Convert(Varchar(100),null) as Invoice_Port_Of_Discharge, " & _
            " Convert(int,0) as Invoice_Payment_Lead_Days, Convert(Datetime,null) as Invoice_Payment_Due_Date, " & _
            " Convert(int,0) as Invoice_Payment_Overdue_Days, Convert(Datetime,null) as Invoice_Payment_Date, " & _
            " " & _
            " Original_Qty = dbo.POSKUQty(POItemHdr.pRowID), ISNULL(gdPrjname.MainDescr,'') As Project_Name, " & _
            " " & _
            " '' As Audit_No, Convert(Datetime,null) As Audit_Date, Convert(Datetime,null) As ReAudit_Date, '' As ComplianceDs, '' Auditor " & _
            " FROM QRPOItemDtl QRItemDtl " & _
            " INNER JOIN QRPOItemHdr on QRPOItemHdr.pRowID = QRItemDtl.QRPOItemHdrID  " & _
            " INNER JOIN QRFeedbackHdr QRHdr on QRHdr.pRowID = QRItemDtl.QRHdrID " & _
            " INNER JOIN POTnA on POTnA.POItemDtlRowID = QRItemDtl.POItemDtlRowID AND POTnA.ActivityID = QRHdr.ActivityID  " & _
            " INNER JOIN POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
            " INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.PoItemHdrID " & _
            " INNER JOIN POHdr on POHdr.pRowID = POItemHdr.POID " & _
            " INNER JOIN ItemMst on ItemMst.pRowID = POItemDtl.ItemID  " & _
            " Left Join sysdata22 sysStatus On sysStatus.GenID = '36' And CONVERT(INT, sysStatus.MainID) = CONVERT(INT, QRHdr.Status) " & _
            " Left Join AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
            " Left Join AssoHeader Ven On Ven.pRowID = POHdr.VendorID " & _
            " Left join AssoAddress VenAdd on VenAdd.AssoID = POHdr.VendorID And VenAdd.AddrType='01' " & _
            " Left join GenMst VenAddZone on VenAddZone.pGenRowID = VenAdd.ZoneID " & _
            " Left JOIN GenMst GenActivity On GenActivity.pGenRowID = POTnA.ActivityID AND POTnA.ActivityID Like('SYS%') " & _
            " Left Join ItemMst I1 on I1.pRowID = POItemHdr.ItemID " & _
            " Left Join POStat on POStat.POID = POHdr.pRowID " & _
            " Left Join AssoHeader co On co.pRowID = POHdr.CompanyID " & _
            " Left Join AssoContact AssoBuy On AssoBuy.pRowID = POHdr.BuyerID " & _
            " Left Join AssoContact Mer On Mer.pRowID = POHdr.MerchID " & _
            " Left Join AssoDepartment AssoDept on AssoDept.AssoID = Cust.pRowID and AssoDept.pRowID = POHdr.DeptID " & _
            " Left Join AssoAddress AssoAddShip On AssoAddShip.pRowID = POHdr.ShipTo " & _
            " Left Join AssoAddress AssoAddBill On AssoAddBill.pRowID = POHdr.BillTo " & _
            " Left Join AssoAddress gdCustBank On gdCustBank.pRowID = POHdr.CustomerBankID " & _
            " Left Join AssoAddress gdVenBank On gdVenBank.pRowID = POHdr.VendorBankID " & _
            " Left Join GenMst gdDept On gdDept.pGenRowID = AssoDept.DeptID " & _
            " Left Join TeamHdr Team On Team.pRowID = POHdr.TeamID " & _
            " Left Join UserMaster teamCo On teamCo.pUserID = team.COUserID " & _
            " Left Join SubTeamHeader umMR on umMR.pRowID = POHdr.MRTeam " & _
            " Left Join SubTeamHeader umLR on umLR.pRowID = POHdr.LRID " & _
            " Left Join SubTeamHeader umQR on umQR.pRowID = POHdr.QRID " & _
            " Left Join SubTeamHeader umQPA on umQPA.pRowID = POHdr.QPAID " & _
            " Left join SubTeamDetail sdQR ON sdQR.pRowID = QRHdr.InspectorID " & _
            " Left Join UserMaster um On um.pUserID = POHdr.recUser " & _
            " Left Join UserMaster umAdd On umAdd.pUserID = POHdr.recAddUser " & _
            " Left Join GenMst GenC On GenC.pGenRowID = POHdr.CurrencyID " & _
            " Left Join GenMst GenP On GenP.pGenRowID = POHdr.PriceTermID  " & _
            " Left Join GenMst GenPay On GenPay.pGenRowID = POHdr.PaymentID " & _
            " Left Join GenMst GenCVen On GenCVen.pGenRowID = POHdr.PurCurrencyID " & _
            " Left Join GenMst GenPayVen On GenPayVen.pGenRowID = POHdr.PurPaymentID " & _
            " Left Join GenMst GenS On GenS.pGenRowID = POHdr.ShipmentTerms  " & _
            " Left Join GenMst GenSea On GenSea.pGenRowID = POHdr.SeasonID " & _
            " Left Join GenMst gdPOLevel On gdPOLevel.GenID='350' And gdPOLevel.pGenRowID =  POHdr.POLevelID " & _
            " Left Join GenMst gdPOCategory On gdPOCategory.GenID='450' And gdPOCategory.pGenRowID =  POHdr.POCatgID " & _
            " Left Join AssoAddress gdCustomerStore On gdCustomerStore.pRowID = POItemHdr.CustomerStoreID " & _
            " Left join GenMst gdHdrClr On gdHdrClr.pGenRowID = POItemHdr.ColorID And gdHdrClr.GenID = '010' " & _
            " Left join GenMst gdDtlClr On gdDtlClr.pGenRowID = POItemDtl.ColorID And gdDtlClr.GenID = '010' " & _
            " Left join GenMst GenProd On GenProd.pGenRowID = ItemMst.ProdID  " & _
            " Left join GenMst GenProdSubCatg On GenProdSubCatg.pGenRowID = GenProd.chrVal3 " & _
            " Left join GenMst GenProdCatg On GenProdCatg.pGenRowID = GenProdSubCatg.chrVal1 " & _
            " Left join GenMst GenShip On GenShip.pGenRowID = POItemHdr.ShipModeID " & _
            " Left join GenMst GenPortL On GenPortL.pGenRowID = POItemHdr.PortOfLoadingID " & _
            " Left join GenMst GenPortD On GenPortD.pGenRowID = POItemHdr.PortOfDischargeID " & _
            " Left join GenMst gdUnitID On gdUnitID.pGenRowID = POItemHdr.UnitID " & _
            " Left join GenMst gdContainer On gdContainer.pGenRowID = POHdr.ContainerID " & _
            " Left join sysData22 sysMP On sysMP.GenID = '40' And sysMP.MainID = POItemHdr.MPType " & _
            " Left Join GenMst gdCancelReasonPO On gdCancelReasonPO.GenID = '345' And gdCancelReasonPO.pGenRowID = POHdr.POCancelReasonID " & _
            " Left Join GenMst gdCancelReasonPOItem On gdCancelReasonPOItem.GenID = '345' And gdCancelReasonPOItem.pGenRowID = POItemHdr.POItemCancelReasonID  " & _
            " Left Join GenMst gdPrjName On gdPrjName.GenID='485' And gdPrjName.pGenRowID =  POHdr.ProjectName " & _
            " Left Join AssoHeader Ven2 On Ven2.pRowID = POHdr.VendorID2 " & _
            " Left Join AssoContact CustDesigner On CustDesigner.AssoID = ItemMst.CustomerID AND CustDesigner.pRowID = ItemMst.DesignerID  " & _
            " Left Join AssoContact CustProductManager On CustProductManager.AssoID = ItemMst.CustomerID AND CustProductManager.pRowID = ItemMst.ProductManagerID " & _
            " Left outer join GenMst GenTheme On GenTheme.pGenRowID = ItemMst.ThemeID " & _
            " Left outer join GenMst GenClass On GenClass.pGenRowID = ItemMst.ClassificationID " & _
            " Left outer join GenMst GenFab On GenFab.pGenRowID = ItemMst.FabricationProcedureID " & _
            " Left outer join GenMst GenBrand On GenBrand.pGenRowID = ItemMst.BrandID " & _
            " Left outer join GenMst GenComp On GenComp.pGenRowID = ItemMst.ComposID " & _
            " Left outer join GenMst GenQuot On GenQuot.pGenRowID = ItemMst.QCatgID " & _
            " Left outer join GenMst gdSzGrp On gdSzGrp.pGenRowID = ItemMst.SizeGroupID " & _
            " Left outer Join TnAMasterRoute TnAMst on TnAMst.pRowID = ISNULL(ItemMst.TnAID,ISNULL(Cust.WorkFlowID,GenProd.ChrVal2)) " & _
            " Left outer join GenMst GenWCareD On GenWCareD.pGenRowID = ItemMst.WashcareDryingID" & _
            " Left outer join GenMst GenWCareW On GenWCareW.pGenRowID = ItemMst.WashcareWashingID " & _
            " Left outer join GenMst GenWCareC On GenWCareC.pGenRowID = ItemMst.WashcareColorfastnessID " & _
            " Left outer join GenMst GenWCareCl On GenWCareCl.pGenRowID = ItemMst.WashcareCleaningID " & _
            " Left outer join GenMst GenWCareI On GenWCareI.pGenRowID = ItemMst.WashcareIroningID "
        ' ==============================================================================================

        ' == Advance Search ============================================================================
        strView &= " WHERE CONVERT(INT, QRHdr.Status) NOT IN (0, 10, 30) " & strWhere
        strView &= " " & strAddOnWhere & " "
        ' ==============================================================================================

        ' == Finalize View =============================================================================
        strSql = " Select v.*,  " & _
                " Shipped_versus_Inspected_Quantity = (v.Shipped_Quantity - v.Inspected_Quantity_Till_Date)" & _
                " FROM (" & strView & ") v "
        If Not (bColumns(1) AndAlso bColumns(2)) Then strSql &= " WHERE v.Actual_Date IS " & IIf(bColumns(2), " NOT ", "") & " NULL "
        ' ==============================================================================================
        Return strSql
    End Function

    Private Function GetQuery_Compliance_Detailed(Optional ByVal iRecType As Integer = 0) As String
        Dim strView, strWhere, strValue As String
        strAddOnWhere = GetAdditionalCriteriaCompliance()


        ' == Build Where ===============================================================================
        strWhere = ""
        strValue = IIf(iRecType > 0, "ACHdr.AuditDate", "(CASE WHEN ACHdr.Status > 0 THEN ACHdr.ReauditDate ELSE ACHdr.AuditDate END)")

        ' ------------------- Build Done, But Not Completed Where Clause / Build Completed Where Clause -----------
        strWhere &= " AND " & strValue & "  >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " _
            & " AND DATEADD(d,-1, " & strValue & " ) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "

        If iRecType > 0 Then
            strWhere &= " And ACHdr.Status > 0 "
        Else
            strWhere &= " And ACHdr.pRowID IN (SELECT TOP 1 a1.pRowID " & _
                "               FROM AssoComplianceHeaderByQR a1 " & _
                "               WHERE a1.ComplianceID = ACHdr.ComplianceID And a1.VendorID = ACHdr.VendorID " & _
                "                   And ISNULL(a1.CustomerID, '') = ISNULL(ACHdr.CustomerID, '') " & _
                "               ORDER BY a1.pRowID Desc ) "
        End If
        ' ---------------------------------------------------------------------------------------------------------
        ' ==============================================================================================

        ' == If Columns are Picked to VIEW =============================================================
        strValue = ""
        strValue &= " 0 As No_of_Extensions, 0 As Reason_for_Extension, 0 As Inspected_Quantity_Till_Date, "

        If dtUserColumnHdr.Select("FieldName='Comments_'").Length > 0 Then
            strValue &= "Convert(varchar(10), (Select Count(*) from Comment c1 " & _
                    "                   Where c1.ContextType = '72' And c1.ContextID = ACHdr.pRowID " & _
                    "                       And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
                    "                               Where cl1.CommentHdrID = c1.pRowID And cl1.recUser = '" & MISReportFx.UserID & "') /* Not Read */ " & _
                    "       )) " & _
                    " + ' of ' + " & _
                    " Convert(varchar(10), (Select Count(*) from Comment c1 " & _
                    "                   Where c1.ContextType = '72' And c1.ContextID = ACHdr.pRowID " & _
                    "       )) + ' Unread' as Comments_, "
        Else
            strValue &= "0 As Comments_, "
        End If

        If dtUserColumnHdr.Select("FieldName='Enclosures_'").Length > 0 Then
            strValue &= "Convert(varchar(10),(Select Count(*) From Enclosures e1 " & _
                "                           Where e1.ContextType = '72' And e1.ContextID = ACHdr.pRowID " & _
                "                   )) + ' Enclosure(s)' as Enclosures_, "
        Else
            strValue &= "0 As Enclosures_, "
        End If

        strValue &= "'' As Item_Type, '' As POTnA_Message, "

        ' ==============================================================================================

        ' == Base Query ================================================================================
        strView = " Select 2 As RecType, ACHdr.VendorID As AddOnVal1, ACHdr.pRowID AS RowID, " & _
            " '' As PO_ID, '' as Temporary_PO_No, Convert(datetime, null) As Order_Receipt_Date, " & _
            " 0 As POTypeID, '' AS Buyer_PO_No, '' AS FileNumber, Convert(datetime, null) AS Buyer_PO_Date, " & _
            " ISNULL(Cust.DisplayName,'') as Customer, '' as Company_, " & _
            " '' As Customer_Store, " & _
            " ISNULL(Ven.DisplayName,'') as Vendor, '' as Vendor2, ISNULL(VenAddZone.MainDescr,'') As Vendor_Zone, " & _
            " '' As Item_No, '' As Item_Description, '' As Color_, '' As Unit_ , " & _
            " 0 As _IMG_HotStatus, '' As _H_IMG_HotStatus, 0 As POItemStatus, 0 As POStatus, " & _
            " " & strValue & " " & _
            " '' As DesignerID, '' as Technician, '' As ProductManagerID, '' as Product_Manager, " & _
            " 0 As Order_Quantity, 0 As Purchase_Set_Price_per_unit, " & _
            " 0 AS Vendor_Purchase_Order_Value, 0 AS Balance_Vendor_Purchase_Order_Value, "

        strView &= " 0 as Set_Price_per_unit, 0 As Retail_Price, 0 As Order_Value, 0 As Purchase_Order_Value, " & _
            " 0 As Price_After_Discount, 0 As Order_Value_After_Discount, 0 As Balance_Value, " & _
            " Convert(datetime, null) as Delivery_Date, Convert(datetime, null) as Confirm_Delivery_Date, " & _
            " Convert(datetime, null) As ETD, Convert(datetime, null) as Latest_Delivery_Date, " & _
            " Convert(datetime, null) as In_DC_Date, Convert(datetime, null) as In_Store_Date, "
        
        strView &= " Convert(datetime, null) As Shipment_Target_Date, Convert(datetime, null) As ConfirmDelDt, Convert(datetime, null) AS ETDDate," & _
            " Convert(datetime, null) as Ex_Factory_Date, Convert(datetime, null) As Extended_Date, " & _
            " Convert(datetime, null) As TnA_Start_Date, Convert(datetime, null) As TnA_Delivery_Target, Convert(datetime, null) As TnA_Generation_Date, " & _
            " 0 As IsTnAOwner,  '' AS Team_, '' as Coordinator_,  '' as M_R,  '' AS L_R,  '' as Q_R, '' as Inspector, '' as Q_P_A, " & _
            " '' AS Product_Category, '' As Product_Sub_Category,  '' AS Product_, '' As Set_No, '' AS Set_Description, " & _
            " '' AS Set_Color_, '' AS Customer_Item_Reference,'' AS Customer_Article_No, '' AS FabricationProcedureDescr,  " & _
            " '' AS Customer_Item_Description, '' AS Vendor_Item_Reference, '' AS Buyer, '' as Buyer_Department, '' AS Vendor_Contact_Person, " & _
            " '' AS Currency, '' AS Price_Term, '' AS Payment_Term, '' AS Vendor_Currency, '' AS Vendor_Payment_Term,  " & _
            " ISNULL(VenAdd.Address, '') As venAddress, ISNULL(VenAdd.City,'') As venCity, ISNULL(VenAdd.State,'') As venState, " & _
            " venEmail = (CASE WHEN ISNULL(VenAdd.Email,'') <> '' THEN ISNULL(VenAdd.Email,'') ELSE ISNULL(Ven.Email,'') END), " & _
            " '' as Season_, '' As Ship_Via, '' As Port_of_Loading, '' As Port_of_Discharge, '' As Final_Destination, '' As Shipment_Terms, '' As Padding_Days, " & _
            " '' As ActivityID, '' As Activity_, Convert(datetime, null) As Target_Date, Convert(datetime, null) As Plan_Date,  '' AS TNA_Status, " & _
            " Convert(datetime, null) As PlanDate, '' AS Inspection_Status, Convert(datetime, null) As Inspection_Date, Convert(datetime, null) As Actual_Date, " & _
            " '' AS Status, '' AS Order_Type, '' As PO_Level, '' As PO_Category, '' As Base_Material, '' As TnA_Remarks, 0 As Qty_per_set, '' As PO_Remarks, '' As Item_Remarks, " & _
            " " & _
            " Convert(datetime, null) As PO_Verified_ON, Convert(datetime, null) As P_I_Received_ON, '' As P_I_No, Convert(datetime, null) As P_I_Date, " & _
            " Convert(datetime, null) As P_I_Last_Modified_ON, Convert(datetime, null) As P_I_Sent_ON, '' As Vendor_Bank_, " & _
            " 0 As _h_LC_Not_Required, Convert(datetime, null) As LC_Expected_ON, Convert(datetime, null) As LC_Received_ON, " & _
            " '' As LC_No, Convert(datetime, null) As LC_Date, Convert(datetime, null) As LC_Expiry_ON, '' As Customer_Bank_, " & _
            " '' AS Item_Image, Convert(int,120) as _h_Item_Image_Width, Convert(int,120) as _h_Item_Image_Height, '' as _h_Item_Image_ReportExtn, " & _
            " '' As IntroCode, '' As IntroCode2, '' as ItemBriefDescr, '' as HS_Code," & _
            " '' As Theme_, '' As Classification_, '' As Brand_, '' As Size_Group_, " & _
            " '' As Composition_, '' As Quota_Category_, '' As Washcare_Drying_, '' As Washcare_Washing_, " & _
            " '' As Washcare_Color_Fastness_, '' As Washcare_Cleaning_, '' As Washcare_Ironing_, " & _
            " '' As Container_,  0 As Container_CBM, 0 As Container_TEU, '' AS Container_Weight, " & _
            " '' as Ship_To, '' as Bill_To, 0 As Number_of_Items,  '' AS Purchase_Order_CBM, '' AS  Purchase_Order_Weight," & _
            " '' As Item_Specifications, '' As Item_Dimensions, '' As Item_Barcode, 0 As Item_Loadability, 0 As Item_CBM, '' As Item_Weight, " & _
            " '' As Inner_Pack_Specifications, '' As  Inner_Pack_Dimensions, 0 As No_of_Items_per_Inner_Pack, 0 As Inner_Pack_CBM, 0 As Inner_Pack_Loadability,  '' As Inner_Pack_Weight, '' As Inner_Pack_Barcode, " & _
            " '' As Master_Pack_Type, '' As Master_Pack_Dimensions, 0 As No_of_Items_per_Master_Pack, 0 As Master_Pack_CBM, 0 As Master_Pack_Loadability, '' As Master_Pack_Weight, '' As Master_Pack_Barcode, " & _
            " '' As Pallet_Specifications, '' As Pallet_Dimensions, 0 As No_of_Items_per_Pallet, 0 As Pallet_CBM, 0 As Pallet_Loadability, '' As Pallet_Weight, '' As Pallet_Barcode, " & _
            " '' As Created_by, Convert(datetime, null) As Created_on, '' As Modified_by, Convert(datetime, null) As Modified_on, " & _
            " '' As Color_Code, 0 As Shipped_Quantity, 0 as Shipped_Value, Convert(datetime, null) As Shipment_Date, 0 As Shipment_Delay_In_Days, 0 As Shipment_Delay_In_Weeks, " & _
            "  0 As Balance_Quantity, '' As Shipment_Status, '' as _H_POCancelReasonID, '' as POCancelReasonDescr, " & _
            " '' as _H_POItemCancelReasonID, '' as POItemCancelReasonDescr, '' as _H_POID, '' as _H_HdrID, '' as _H_DtlID, " & _
            " " & _
            " Convert(VarChar(100),null) as Invoice_No, Convert(Datetime,null) as Invoice_Date, " & _
            " Convert(Varchar(100),null) as Invoice_Status, Convert(Datetime,null) as Invoice_GoodReceiving_Date, Convert(Datetime,null) as Invoice_DocumentReceiving_Date, " & _
            " Convert(Varchar(100),null) as Invoice_Vessel_Name, Convert(Varchar(100),null) as Invoice_Vessel_Container_No, " & _
            " Convert(Varchar(100),null) as Invoice_AWB_BL_No, Convert(Datetime,null) as Invoice_AWB_BL_Date, " & _
            " Convert(Datetime,null) as Invoice_ETD, Convert(Datetime,null) as Invoice_SailOut_Date, Convert(Datetime,null) as Invoice_Vessel_ETA, " & _
            " Convert(Varchar(100),null) as Invoice_Ship_Via, Convert(Varchar(100),null) as Invoice_Port_Of_Loading, Convert(Varchar(100),null) as Invoice_Port_Of_Discharge, " & _
            " Convert(int,0) as Invoice_Payment_Lead_Days, Convert(Datetime,null) as Invoice_Payment_Due_Date, " & _
            " Convert(int,0) as Invoice_Payment_Overdue_Days, Convert(Datetime,null) as Invoice_Payment_Date, " & _
            " " & _
            " 0 As Original_Qty, '' As Project_Name, " & _
            " " & _
            " ACHdr.pRowID As Audit_No, AuditDate As Audit_Date, ReAuditDate As ReAudit_Date, ISNULL(gActivity.Descr,'') As ComplianceDs, ISNULL(shQR.UserName, '') Auditor, 0 As Shipped_versus_Inspected_Quantity " & _
            " FROM AssoComplianceHeaderByQR ACHdr " & _
            " Left Join AssoHeader Cust On Cust.pRowID = ACHdr.CustomerID " & _
            " Left Join AssoHeader Ven On Ven.pRowID = ACHdr.VendorID " & _
            " Left join AssoAddress VenAdd on VenAdd.AssoID = ACHdr.VendorID And VenAdd.AddrType='01' " & _
            " Left join GenMst VenAddZone on VenAddZone.pGenRowID = VenAdd.ZoneID " & _
            " LEFT JOIN UserMaster shQR ON shQR.pUserID = ACHdr.AuditorID " & _
            " Left Join ComplianceHeader gActivity On gActivity.pRowID = ACHdr.ComplianceID "
        ' ==============================================================================================

        ' == Advance Search ============================================================================
        strView &= " WHERE 1=1 " & strWhere & " " & strAddOnWhere & " "
        ' ==============================================================================================
        Return strView
    End Function

    Private Sub GetQuery_POTnADetailed_Populate_Shipment_Details(ByRef drPO217 As DataRow)
        Dim iLoop As Integer
        Dim sSql As String
        Dim ds0 As DataSet

        ' == Load Data for PO T n A into Activity Columns ==============================================
        sSql = "SELECT iHdr.pRowID, iDtl.MRApproval, " & _
            " ISNULL(iDtl.ShippedQty, 0) AS ShippedQty, ISNULL(iDtl.ShippedQty * iDtl.NetPrice, 0) AS ShippedValue, " & _
            " ISNULL(iHdr.InvNo,'') AS InvNo, iHdr.InvDt, iHdr.GoodRecDt, iHdr.DcoumentRecDt, " & _
            " iHdr.PaymentDueDt, ISNulL(gdPayTerm.NumVal1, 0) As PaymentLeadDays, iHdr.PayDt, " & _
            " PaymentOverdueDays = (CASE WHEN iHdr.PaymentDueDt is not null AND iHdr.PayDt is null AND DateDiff(dd, iHdr.PaymentDueDt, getdate()) > 0 THEN DateDiff(dd, iHdr.PaymentDueDt, getdate()) ELSE 0 END), " & _
            " ISNULL(vsl.ETD,iHdr.ETD) As InvETD, vsl.ActETD AS SailedOutDate, vsl.ETA, " & _
            " ISNULL(iAwb.AWBNo,'') As AWBNo, iAwb.AWBDate, ISNULL(vsl.VesselDescr,'') As VesselDescr, " & _
            " ContainerNo = (CASE WHEN ISNULL(iHdr.InvContainerNo,'') <> '' THEN ISNULL(iHdr.InvContainerNo,'') ELSE  dbo.GetContainerStringFromInvoice(iHdr.pRowID) END), " & _
            " ISNULL(gdShipVia.MainDescr, '') As ShipViaDs, ISNULL(gdPortL.MainDescr, '') As PortofLoadingDs, ISNULL(gdPortD.MainDescr, '') As PortofDischargeDs, " & _
            " Status = (Case When (vsl.pRowID is not null And vsl.ActETD is not null) Then 'Vessel Sailed Out' " & _
            "       Else (Case When (vsl.pRowID is not null And vsl.ActETD is null) then 'Invoice Loaded' " & _
            "       Else (Case When (iDtl.MRApproval is null) Then 'MR Approval Pending'  " & _
            "       Else (Case When (Ihdr.Status ='20') Then 'Ready' ELSE 'IN-progress' End) End) END) END) " & _
            " From InvoicePODtl iDtl  " & _
            " Left JOIN  InvoiceHdr iHdr ON iHdr.pRowID = iDtl.InvHdrID  " & _
            " Left join GenMst gdShipVia On gdShipVia.pGenRowID = iHdr.ShipVia " & _
            " Left Join GenMst gdPortL On gdPortL.pGenRowID = iHdr.PortofLoading " & _
            " Left Join GenMst gdPortD On gdPortD.pGenRowID = iHdr.PortofDischarge " & _
            " Left Join GenMst gdPayTerm On gdPayTerm.pGenRowID = iHdr.PaymentID  " & _
            " Left JOIN VesselAWBDtl iAwb ON iAwb.pRowID = iHdr.AWBNo " & _
            " Left JOIN VesselHeader vsl ON vsl.pRowID = iAwb.VesselHdrID  " & _
            " Where Idtl.POItemHdrID = '" & drPO217.Item("_H_HdrID") & "' " & _
            " Order by Ihdr.InvDt "
        ds0 = MISReportFx.CommonFxn.GetData(sSql)
        If IsNothing(ds0.Tables(0)) OrElse ds0.Tables(0).Rows.Count < 1 Then Exit Sub
        ' ==============================================================================================
        '" 
        ' == Populate Data for PO T n A into Activity Columns ==========================================
        Dim sValue, sInvoiceNo, sInvoiceStatus, sVesselName, sAWBBLNo, sContainerNo, sShipVia, sPortOfLoading, sPortOfDischarge As String
        Dim dtInvoiceDt, dtGoodReceivingDt, dtDocumentReceivingDt, dtAWBBLDt, dtInvoice_ETD, dtSailOutDt, dtETA, dtPaymentDueDt, dtPayDt As Date
        Dim dPaymentLeadDays, dPaymentOverdueDays As Integer

        sInvoiceNo = "" : sInvoiceStatus = "" : sVesselName = "" : sAWBBLNo = "" : sContainerNo = "" : sShipVia = "" : sPortOfLoading = "" : sPortOfDischarge = ""
        dtInvoiceDt = Date.Now.AddYears(20) : dtGoodReceivingDt = dtInvoiceDt : dtDocumentReceivingDt = dtInvoiceDt
        dtAWBBLDt = dtInvoiceDt : dtInvoice_ETD = dtInvoiceDt : dtSailOutDt = dtInvoiceDt : dtETA = dtInvoiceDt : dtPaymentDueDt = dtInvoiceDt : dtPayDt = dtInvoiceDt
        dPaymentLeadDays = 0 : dPaymentOverdueDays = 0

        For iLoop = 0 To ds0.Tables(0).Rows.Count - 1

            sValue = Trim(ds0.Tables(0).Rows(iLoop).Item("InvNo"))
            If Trim(sValue) <> "" And InStr(sInvoiceNo, sValue) < 1 Then sInvoiceNo &= IIf(sInvoiceNo = "", "", ",") & sValue

            sValue = Trim(ds0.Tables(0).Rows(iLoop).Item("Status"))
            If Trim(sValue) <> "" And InStr(sInvoiceStatus, sValue) < 1 Then sInvoiceStatus &= IIf(sInvoiceStatus = "", "", ",") & sValue

            sValue = Trim(ds0.Tables(0).Rows(iLoop).Item("VesselDescr"))
            If Trim(sValue) <> "" And InStr(sVesselName, sValue) < 1 Then sVesselName &= IIf(sVesselName = "", "", ",") & sValue

            sValue = Trim(ds0.Tables(0).Rows(iLoop).Item("AWBNo"))
            If Trim(sValue) <> "" And InStr(sAWBBLNo, sValue) < 1 Then sAWBBLNo &= IIf(sAWBBLNo = "", "", ",") & sValue

            sValue = Trim(ds0.Tables(0).Rows(iLoop).Item("ContainerNo"))
            If Trim(sValue) <> "" And InStr(sContainerNo, sValue) < 1 Then sContainerNo &= IIf(sContainerNo = "", "", ",") & sValue

            sValue = Trim(ds0.Tables(0).Rows(iLoop).Item("ShipViaDs"))
            If Trim(sValue) <> "" And InStr(sShipVia, sValue) < 1 Then sShipVia &= IIf(sShipVia = "", "", ",") & sValue

            sValue = Trim(ds0.Tables(0).Rows(iLoop).Item("PortofLoadingDs"))
            If Trim(sValue) <> "" And InStr(sPortOfLoading, sValue) < 1 Then sPortOfLoading &= IIf(sPortOfLoading = "", "", ",") & sValue

            sValue = Trim(ds0.Tables(0).Rows(iLoop).Item("PortofDischargeDs"))
            If Trim(sValue) <> "" And InStr(sPortOfDischarge, sValue) < 1 Then sPortOfDischarge &= IIf(sPortOfDischarge = "", "", ",") & sValue

            '' Payment
            If Val(ds0.Tables(0).Rows(iLoop).Item("PaymentLeadDays")) > dPaymentLeadDays Then dPaymentLeadDays = Val(ds0.Tables(0).Rows(iLoop).Item("PaymentLeadDays"))
            If Val(ds0.Tables(0).Rows(iLoop).Item("PaymentOverdueDays")) > dPaymentOverdueDays Then dPaymentOverdueDays = Val(ds0.Tables(0).Rows(iLoop).Item("PaymentOverdueDays"))

            '' Dates
            If Not IsDBNull(ds0.Tables(0).Rows(iLoop).Item("InvDt")) AndAlso MISReportFx.CommonFxn.DateCheck.GetDatesDifference(ds0.Tables(0).Rows(iLoop).Item("InvDt"), dtInvoiceDt) > 0 Then
                dtInvoiceDt = ds0.Tables(0).Rows(iLoop).Item("InvDt")
            End If
            If Not IsDBNull(ds0.Tables(0).Rows(iLoop).Item("GoodRecDt")) AndAlso MISReportFx.CommonFxn.DateCheck.GetDatesDifference(ds0.Tables(0).Rows(iLoop).Item("GoodRecDt"), dtGoodReceivingDt) > 0 Then
                dtGoodReceivingDt = ds0.Tables(0).Rows(iLoop).Item("GoodRecDt")
            End If
            If Not IsDBNull(ds0.Tables(0).Rows(iLoop).Item("DcoumentRecDt")) AndAlso MISReportFx.CommonFxn.DateCheck.GetDatesDifference(ds0.Tables(0).Rows(iLoop).Item("DcoumentRecDt"), dtDocumentReceivingDt) > 0 Then
                dtDocumentReceivingDt = ds0.Tables(0).Rows(iLoop).Item("DcoumentRecDt")
            End If
            If Not IsDBNull(ds0.Tables(0).Rows(iLoop).Item("AWBDate")) AndAlso MISReportFx.CommonFxn.DateCheck.GetDatesDifference(ds0.Tables(0).Rows(iLoop).Item("AWBDate"), dtAWBBLDt) > 0 Then
                dtAWBBLDt = ds0.Tables(0).Rows(iLoop).Item("AWBDate")
            End If
            If Not IsDBNull(ds0.Tables(0).Rows(iLoop).Item("InvETD")) AndAlso MISReportFx.CommonFxn.DateCheck.GetDatesDifference(ds0.Tables(0).Rows(iLoop).Item("InvETD"), dtInvoice_ETD) > 0 Then
                dtInvoice_ETD = ds0.Tables(0).Rows(iLoop).Item("InvETD")
            End If
            If Not IsDBNull(ds0.Tables(0).Rows(iLoop).Item("SailedOutDate")) AndAlso MISReportFx.CommonFxn.DateCheck.GetDatesDifference(ds0.Tables(0).Rows(iLoop).Item("SailedOutDate"), dtSailOutDt) > 0 Then
                dtSailOutDt = ds0.Tables(0).Rows(iLoop).Item("SailedOutDate")
            End If
            If Not IsDBNull(ds0.Tables(0).Rows(iLoop).Item("ETA")) AndAlso MISReportFx.CommonFxn.DateCheck.GetDatesDifference(ds0.Tables(0).Rows(iLoop).Item("ETA"), dtETA) > 0 Then
                dtETA = ds0.Tables(0).Rows(iLoop).Item("ETA")
            End If
            If Not IsDBNull(ds0.Tables(0).Rows(iLoop).Item("PaymentDueDt")) AndAlso MISReportFx.CommonFxn.DateCheck.GetDatesDifference(ds0.Tables(0).Rows(iLoop).Item("PaymentDueDt"), dtPaymentDueDt) > 0 Then
                dtPaymentDueDt = ds0.Tables(0).Rows(iLoop).Item("PaymentDueDt")
            End If
            If Not IsDBNull(ds0.Tables(0).Rows(iLoop).Item("PayDt")) AndAlso MISReportFx.CommonFxn.DateCheck.GetDatesDifference(ds0.Tables(0).Rows(iLoop).Item("PayDt"), dtPayDt) > 0 Then
                dtPayDt = ds0.Tables(0).Rows(iLoop).Item("PayDt")
            End If
        Next

        drPO217.Item("Invoice_No") = sInvoiceNo
        If dtInvoiceDt.Year - Date.Now.Year < 10 Then drPO217.Item("Invoice_Date") = dtInvoiceDt
        If dtGoodReceivingDt.Year - Date.Now.Year < 10 Then drPO217.Item("Invoice_GoodReceiving_Date") = dtGoodReceivingDt
        If dtDocumentReceivingDt.Year - Date.Now.Year < 10 Then drPO217.Item("Invoice_DocumentReceiving_Date") = dtDocumentReceivingDt

        drPO217.Item("Invoice_Vessel_Name") = sVesselName
        drPO217.Item("Invoice_Vessel_Container_No") = sContainerNo
        drPO217.Item("Invoice_AWB_BL_No") = sAWBBLNo
        If dtAWBBLDt.Year - Date.Now.Year < 10 Then drPO217.Item("Invoice_AWB_BL_Date") = dtAWBBLDt
        If dtInvoice_ETD.Year - Date.Now.Year < 10 Then drPO217.Item("Invoice_ETD") = dtInvoice_ETD
        If dtSailOutDt.Year - Date.Now.Year < 10 Then drPO217.Item("Invoice_SailOut_Date") = dtSailOutDt
        If dtETA.Year - Date.Now.Year < 10 Then drPO217.Item("Invoice_Vessel_ETA") = dtETA
        drPO217.Item("Invoice_Status") = sPortOfDischarge

        drPO217.Item("Invoice_Ship_Via") = sInvoiceStatus
        drPO217.Item("Invoice_Port_Of_Loading") = sShipVia
        drPO217.Item("Invoice_Port_Of_Discharge") = sPortOfLoading

        drPO217.Item("Invoice_Payment_Lead_Days") = dPaymentLeadDays
        If dtPaymentDueDt.Year - Date.Now.Year < 10 Then drPO217.Item("Invoice_Payment_Due_Date") = dtPaymentDueDt
        drPO217.Item("Invoice_Payment_Overdue_Days") = dPaymentOverdueDays
        If dtPayDt.Year - Date.Now.Year < 10 Then drPO217.Item("Invoice_Payment_Date") = dtPayDt


        ' ==============================================================================================

    End Sub

#End Region
#Region " Detailed "
    Private Sub GenerateDetails(ByVal intMode As Integer)
        Dim strValue, strAnchor As String
        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 Then Exit Sub
        ' -------------------------------------------------------------------------

        FormatReportColumnDetails(intMode)

        ' -- Print Detail -----------------------------------------------
        For iRow = 0 To dtTemp.Rows.Count - 1
            MISReportFx.PutValue(intMode, "<tr>")
            MISReportFx.PutValue(intMode, "<td width='1%' align='center' valign='middle' class='BorderLeftSilver BorderTopSilver questext2'>" & iRow + 1 & ".</td>")
            For iCol = 0 To dtUserColumnHdr.Rows.Count - 1
                strValue = ""
                strValue = Trim(GetCellValueString(dtTemp.Rows(iRow), dtUserColumnHdr.Rows(iCol)))
                If Trim(strValue) = "" Then strValue = "&nbsp;"

                strAnchor = GetDetailAnchor(Trim(dtUserColumnHdr.Rows(iCol).Item("FieldName")), Val(dtTemp.Rows(iRow).Item("RecType")), _
                                            Trim(dtTemp.Rows(iRow).Item("RowID")), Trim(dtTemp.Rows(iRow).Item("AddOnVal1")), "")

                MISReportFx.PutValue(intMode, "<td width='1%' align='" & IIf(Trim(dtUserColumnHdr.Rows(iCol).Item("FieldType")) = "N", "right", "left") & "' valign='middle' class='BorderLeftSilver BorderTopSilver questext2'>")
                MISReportFx.PutValue(intMode, strAnchor & Trim(strValue))
                MISReportFx.PutValue(intMode, "</a></td>")
            Next
            MISReportFx.PutValue(intMode, "</tr>")
        Next

        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td colspan='" & dtUserColumnHdr.Rows.Count + 1 & "' align='left' valign='middle' class='BorderTopSilver'>&nbsp;</td>")
        MISReportFx.PutValue(intMode, "</tr>")
        ' ---------------------------------------------------------------
        MISReportFx.PutValue(intMode, "</table>")


    End Sub
    Private Sub FormatReportColumnDetails(ByVal intMode As Integer)
        Dim strValue As String

        MISReportFx.PutValue(intMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
        '--- Row 1 ------------------------------------------------------------------------------
        ' -- Print Period -----------------------------------------------
        If MISReportFx.ViewType < 1 Then
            strValue = "For the Period From " & dtDate1.ToString("dd-MMM-yyyy") & " Till " & dtDate2.ToString("dd-MMM-yyyy")
            MISReportFx.PutValue(intMode, "<tr>")
            MISReportFx.PutValue(intMode, "<td colspan='" & dtUserColumnHdr.Rows.Count & "' align='left' valign='middle' class='questext2 Bold'>&nbsp;" & Trim(strValue) & "</td>")
            MISReportFx.PutValue(intMode, "</tr>")
        End If
        ' ---------------------------------------------------------------
        ' ---------------------------------------------------------------------------------------

        '--- Row 2 ------------------------------------------------------------------------------
        ' -- Print Header -----------------------------------------------
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td width='1%' align='center' valign='middle' class='silver BorderLeftSilver BorderTopSilver questext2 Bold'>Sr.No.</td>")
        For iLoop = 0 To dtUserColumnHdr.Rows.Count - 1
            MISReportFx.PutValue(intMode, "<td width='1%' align='center' valign='middle' class='silver BorderLeftSilver BorderTopSilver questext2 Bold'>")
            MISReportFx.PutValue(intMode, Trim(dtUserColumnHdr.Rows(iLoop).Item("ColumnName")))
            MISReportFx.PutValue(intMode, "</td>")
        Next
        MISReportFx.PutValue(intMode, "</tr>")
        ' ---------------------------------------------------------------
        ' ---------------------------------------------------------------------------------------
    End Sub
    Private Function GetCellValueString(ByVal dataRow As DataRow, ByVal dataCol As DataRow) As String
        Dim strVal, strFieldType, strFieldName, strValue As String
        Dim intFieldPrecision As Integer

        strFieldType = Trim(dataCol.Item("FieldType"))
        strFieldName = Trim(dataCol.Item("FieldName"))
        intFieldPrecision = Val(dataCol.Item("FieldPrecision"))

        If IsDBNull(dataRow.Item(Trim(dataCol.Item("FieldName")))) OrElse _
                  IsNothing(dataRow.Item(Trim(dataCol.Item("FieldName")))) Then

            strValue = ""
        Else : strValue = Trim(dataRow.Item(Trim(dataCol.Item("FieldName"))))
        End If

        Select Case strFieldType
            Case "N"
                strVal = "0" & IIf(intFieldPrecision > 0, "." & Replace(Space(intFieldPrecision), " ", "0"), "")
                Return Format(Val(strValue), strVal)
            Case "D"
                Return MISReportFx.CommonFxn.DateCheck.DateToString(dataRow.Item(strFieldName))
            Case "Z"
                If intFieldPrecision > 0 Then Return MISReportFx.FrontObject.removeZeros(dataRow.Item(strFieldName), intFieldPrecision)
            Case Else
                Return Trim(Trim(strValue))
        End Select

    End Function
    Private Function GetDetailAnchor(ByVal strFieldName As String, ByVal iRecType As Integer, ByVal sRowID As String, ByVal sAddOnVal1 As String, ByVal sAddOnVal2 As String) As String
        Dim sAnchorString, sMasterType, sParam1, sParam2, sParam3, sParam4, sParam5, sParam6 As String

        If MISReportFx.OpenMode > 5 Then Return ""

        ' ---- Initialize Values --------------------------------------------------
        sMasterType = "" : sParam1 = "" : sParam2 = "" : sParam3 = "" : sParam4 = "" : sParam5 = "" : sParam6 = ""
        Select Case iRecType
            Case 0          '' Inspection Entry
                If Trim(strFieldName).StartsWith("Inspect") Then
                    sMasterType = "QRE" : sParam1 = sRowID '': sParam2 = sAddOnVal2 : sParam3 = sAddOnVal3
                Else
                    sMasterType = "CAL" : sParam1 = sAddOnVal1 : sParam2 = "301016000"
                End If
            Case 1          '' PO TnA
                sMasterType = "CAL" : sParam1 = sAddOnVal1 : sParam2 = "301016000"
            Case 2          '' Compliance Audit Entry
                sMasterType = "AUDIT" : sParam1 = sAddOnVal1 : sParam2 = sRowID
        End Select
        ' -------------------------------------------------------------------------

        If Trim(sMasterType) = "" Then Return ""

        ' ---- Build Anchor -------------------------------------------------------
        sAnchorString = "<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & sMasterType & Chr(34) & ", " _
            & Chr(34) & sParam1 & Chr(34) & ", " _
            & Chr(34) & sParam2 & Chr(34) & ", " _
            & Chr(34) & sParam3 & Chr(34) & ", " _
            & Chr(34) & sParam4 & Chr(34) & ", " _
            & Chr(34) & sParam5 & Chr(34) & ", " _
            & Chr(34) & sParam6 & Chr(34) & ")'>"
        ' -------------------------------------------------------------------------

        Return sAnchorString
    End Function

#End Region

#Region " Support Functions "
    Private Function SetRowData(ByVal recType As Integer) As String ' 0 - Inspection; 1 - POTnA; 2 - Compliance 
        Dim sJoin As String
        Dim colXValue As Collection

        sJoin = ""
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
        If recType = 1 Then
            colXValue = MISReportFx.GetXValue(Val(strXValueIdx(0)), Val(strXValueIdx(1)), Val(strXValueIdx(2)), 0)
        ElseIf recType = 2 Then
            colXValue = MISReportFx.GetXValueCompliance(Val(strXValueIdx(0)), Val(strXValueIdx(1)), Val(strXValueIdx(2)), 0)
        Else    'If recType = 0 Then
            colXValue = MISReportFx.GetXValueInspection(Val(strXValueIdx(0)), Val(strXValueIdx(1)), Val(strXValueIdx(2)), 0)
        End If
        strXCaption(0) = Trim(colXValue.Item("XValueCaption"))
        strXValue(0) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(0) = Trim(colXValue.Item("XValueID"))
        strXValueSeq(0) = Trim(colXValue.Item("XValueSeq"))
        sJoin &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(0) = MISReportFx.GetXValueMapping(Val(strXValueIdx(0)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 2 ----------------------------------------------
        If recType = 1 Then
            colXValue = MISReportFx.GetXValue(Val(strXValueIdx(1)), Val(strXValueIdx(0)), Val(strXValueIdx(2)), 1)
        ElseIf recType = 2 Then
            colXValue = MISReportFx.GetXValueCompliance(Val(strXValueIdx(1)), Val(strXValueIdx(0)), Val(strXValueIdx(2)), 1)
        Else    'If recType = 0 Then
            colXValue = MISReportFx.GetXValueInspection(Val(strXValueIdx(1)), Val(strXValueIdx(0)), Val(strXValueIdx(2)), 1)
        End If
        strXCaption(1) = Trim(colXValue.Item("XValueCaption"))
        strXValue(1) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(1) = Trim(colXValue.Item("XValueID"))
        strXValueSeq(1) = Trim(colXValue.Item("XValueSeq"))
        sJoin &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(1) = MISReportFx.GetXValueMapping(Val(strXValueIdx(1)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 3 ----------------------------------------------
        If recType = 1 Then
            colXValue = MISReportFx.GetXValue(Val(strXValueIdx(2)), Val(strXValueIdx(0)), Val(strXValueIdx(1)), 2)
        ElseIf recType = 2 Then
            colXValue = MISReportFx.GetXValueCompliance(Val(strXValueIdx(2)), Val(strXValueIdx(0)), Val(strXValueIdx(1)), 2)
        Else    'If recType = 0 Then
            colXValue = MISReportFx.GetXValueInspection(Val(strXValueIdx(2)), Val(strXValueIdx(0)), Val(strXValueIdx(1)), 2)
        End If
        strXCaption(2) = Trim(colXValue.Item("XValueCaption"))
        strXValue(2) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(2) = Trim(colXValue.Item("XValueID"))
        strXValueSeq(2) = Trim(colXValue.Item("XValueSeq"))
        sJoin &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(2) = MISReportFx.GetXValueMapping(Val(strXValueIdx(2)))
        ' ------------------------------------------------------------------

        ' -- Make Row Data String ------------------------------------------
        strRowDataString = ""
        If Val(strXValueIdx(0)) > 0 Then strRowDataString &= "__" & strXValueIdx(0) & "__"
        If Val(strXValueIdx(1)) > 0 Then strRowDataString &= "__" & strXValueIdx(1) & "__"
        If Val(strXValueIdx(2)) > 0 Then strRowDataString &= "__" & strXValueIdx(2) & "__"
        ' ------------------------------------------------------------------

        Return sJoin
    End Function
    Private Function IsHierachy(ByVal iID As Integer) As Boolean
        Return Val(arrParamString(33)) = iID Or Val(arrParamString(34)) = iID Or Val(arrParamString(35)) = iID
    End Function
    Private Function BuildSelectionCriteriaMIS() As String
        Dim strSelCriteria, strValue As String
        Dim blnHTML As Boolean

        strValue = ""
        blnHTML = InStr("--6--8--10--", "-" & Microsoft.VisualBasic.Format(Val(MISReportFx.OpenMode), "0") & "-") < 1
        strSelCriteria = MISReportFx.SelectionCriteriaFullText

        If Trim(MISReportFx.URepID) <> "" And Trim(MISReportFx.ReportFooter) <> "" Then
            strSelCriteria = MISReportFx.ReportFooter
        End If

        ' --- Handling Special Criteria, if any ------------------------
        If Trim(MISReportFx.URepID) = "" Then
            ' -- Period Range --------------------------------------------------
            'strSelCriteria &= IIf(Trim(strSelCriteria) = "", "", "; ") & "Period: " & GetDateCaption()
            ' ------------------------------------------------------------------
        End If
        ' --------------------------------------------------------------
        If blnHTML Then
            strSelCriteria = "<p class='question'>" & strSelCriteria & "</p>"
        End If

        Return strSelCriteria
    End Function
#End Region
End Class
