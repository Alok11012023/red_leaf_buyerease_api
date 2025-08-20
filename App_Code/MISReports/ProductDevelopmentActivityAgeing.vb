Imports Microsoft.VisualBasic

Public Class ProductDevelopmentActivityAgeing
    Private MISReportFx As MISReports
    Private ds As DataSet
    Private dtTemp, dtHdrCol As DataTable

    Private arrParamString(), arrParamText(), arrMoreParamInfo(), strXCaption(3), strXValue(3), strXValueIDs(3), strXValueSeq(3), strXValueIdx(3), strXValueSelIdx(3), strRowDataString, arrDaysSlab() As String
    Private strJoinON, strAddOnWhere, strSpecialSelCriteria, strColumnCaptionForValue, strValueFormat, strValue, strValue1 As String
    Private intTotalColumn, intReportLevel, iActivityStatus, iActivityCriteria As Int16
    Private dtDate1, dtDate2 As Date
    Private blnShowPage, blnShowTotal As Boolean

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
        ' ---- Initialize Variable -----------------------------------------
        strSpecialSelCriteria = ""
        blnShowPage = Val(arrParamString(61)) > 0
        blnShowTotal = Val(arrParamString(62)) > 0
        ' ------------------------------------------------------------------

        ' ---- Dates -------------------------------------------------------
        dtDate1 = MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(2), MISReportFx.DateFormat)
        dtDate2 = MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(3), MISReportFx.DateFormat)
        ' ------------------------------------------------------------------

        ' ---- Days Slab ---------------------------------------------------
        iActivityStatus = Val(arrParamString(23))
        iActivityCriteria = Val(arrParamString(27))
        strValue = Trim(arrParamString(80))
        arrDaysSlab = strValue.Split("~")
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

        strQry = ""
        ' ============== Fetch Data ======================================================================
        MISReportFx.ProcessMessage = "Retrieving Data.."
        ' ---- Build Query ----------------------------------------------
        strQry = GenerateProductDevelopmentTrackQuery()
        ' ---------------------------------------------------------------

        ' -- Execute Query ----------------------------------------------
        Try
            ds = MISReportFx.CommonFxn.GetData(strQry)
            dtTemp = ds.Tables(0)
            dtHdrCol = dtTemp.DefaultView.ToTable(True, "ColumnID1", "ColumnName1")
        Catch ex As Exception
            MISReportFx.Status = MISReports.enumStatus.ErrorInProcessing
            MISReportFx.ProcessMessage = ex.Message
            Exit Sub
        End Try

        If dtTemp.Rows.Count < 1 Then
            'Common Funtion Define in MISReports.vb------------------------------------By Deepak 27Nov 2014
            'If InStr("--6--8--", Val(MISReportFx.OpenMode)) < 1 Then
            '    MISReportFx.PutValue(MISReportFx.OpenMode, "<table width='100%' >")
            '    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            '    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='50%' align='right' valign='middle' >")
            '    MISReportFx.PutValue(MISReportFx.OpenMode, "<img src='../sysImages/frown.gif' alt='No Records Found'/>")
            '    MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")
            '    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='50%' align='left' valign='middle' >")
            '    MISReportFx.PutValue(MISReportFx.OpenMode, "<abbr class='questext2Big Bold'>&nbsp;&nbsp;No Records Found.</abbr>")
            '    MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")
            '    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            '    MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            'End If
            'Common Funtion Define in MISReports.vb------------------------------------By Deepak 27Nov 2014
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
        GenerateProductDevelopmentTrackStatusReport(MISReportFx.OpenMode)
        ' ---------------------------------------------------------------

    End Sub

#Region " Format Report - Sample Track Status"
    Private Sub GenerateProductDevelopmentTrackStatusReport(ByVal intMode As Integer)
        Dim i, j, k, iDay, intT1Count, intT2Count, intGroup3Count As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strValue, strAnchor, strGroupString As String
        Dim dblNotDoneCount(), dblDoneCount(), dblTOCount, dblT0ColNotDoneCount(,), dblT0ColDoneCount(,), dblVal, dblPage As Double
        Dim dblT2NotDoneCount(), dblT2DoneCount(), dblT2TOCount, dblT2ColNotDoneCount(,), dblT2ColDoneCount(,) As Double
        Dim dblT1NotDoneCount(), dblT1DoneCount(), dblT1TOCount, dblT1ColNotDoneCount(,), dblT1ColDoneCount(,) As Double
        Dim dblGNotDoneCount(), dblGDoneCount(), dblGTOCount, dblGColNotDoneCount(,), dblGColDoneCount(,) As Double
        Dim blnGroup1Printed, blnGroup2Printed As Boolean
        Dim drCol() As DataRow

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 Then Exit Sub
        ' -------------------------------------------------------------------------

        FormatReportColumn(intMode)

        ReDim dblGNotDoneCount(dtHdrCol.Rows.Count) : ReDim dblGDoneCount(dtHdrCol.Rows.Count) : dblGTOCount = 0
        ReDim dblGColNotDoneCount(dtHdrCol.Rows.Count, arrDaysSlab.Length - 1) : ReDim dblGColDoneCount(dtHdrCol.Rows.Count, arrDaysSlab.Length - 1)
        i = 0
        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : blnGroup1Printed = False : intT1Count = 0
            ReDim dblT1NotDoneCount(dtHdrCol.Rows.Count) : ReDim dblT1DoneCount(dtHdrCol.Rows.Count) : dblT1TOCount = 0
            ReDim dblT1ColNotDoneCount(dtHdrCol.Rows.Count, arrDaysSlab.Length - 1) : ReDim dblT1ColDoneCount(dtHdrCol.Rows.Count, arrDaysSlab.Length - 1)

            Do While i < dtTemp.Rows.Count AndAlso Trim(strGroupID1) = Trim(dtTemp.Rows(i).Item("GroupID1"))             ' Group 2 Loop
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : blnGroup2Printed = False : intT2Count = 0
                ReDim dblT2NotDoneCount(dtHdrCol.Rows.Count) : ReDim dblT2DoneCount(dtHdrCol.Rows.Count) : dblT2TOCount = 0
                ReDim dblT2ColNotDoneCount(dtHdrCol.Rows.Count, arrDaysSlab.Length - 1) : ReDim dblT2ColDoneCount(dtHdrCol.Rows.Count, arrDaysSlab.Length - 1)

                intGroup3Count = dtTemp.DefaultView.ToTable(True, "GroupID1", "GroupID2", "GroupID3").Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ").Length

                While i < dtTemp.Rows.Count AndAlso Trim(strGroupID1) = Trim(dtTemp.Rows(i).Item("GroupID1")) AndAlso Trim(strGroupID2) = Trim(dtTemp.Rows(i).Item("GroupID2"))    ' Detail Loop
                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))

                    ' ---- Initialize Variables -----------------------------------------------
                    strAnchor = "" : dblTOCount = 0 : ReDim dblT0ColNotDoneCount(dtHdrCol.Rows.Count, arrDaysSlab.Length - 1) : ReDim dblT0ColDoneCount(dtHdrCol.Rows.Count, arrDaysSlab.Length - 1)
                    ReDim dblNotDoneCount(dtHdrCol.Rows.Count) : ReDim dblDoneCount(dtHdrCol.Rows.Count)

                    For j = 0 To dtHdrCol.Rows.Count - 1
                        strValue = " GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' And GroupID3 = '" & strGroupID3 & "' AND ColumnID1 = '" & Trim(dtHdrCol.Rows(j).Item("ColumnID1")) & "' "
                        drCol = dtTemp.Select(strValue)
                        dblNotDoneCount(j) = 0 : dblDoneCount(j) = 0
                        If drCol.Length > 0 Then
                            dblNotDoneCount(j) = Val(drCol(0).Item("NotDoneCount"))
                            dblDoneCount(j) = Val(drCol(0).Item("DoneCount"))
                        End If

                        dblT2NotDoneCount(j) += dblNotDoneCount(j) : dblT1NotDoneCount(j) += dblNotDoneCount(j) : dblGNotDoneCount(j) += dblNotDoneCount(j)
                        dblT2DoneCount(j) += dblDoneCount(j) : dblT1DoneCount(j) += dblDoneCount(j) : dblGDoneCount(j) += dblDoneCount(j)

                        If iActivityStatus <> 1 Then dblTOCount += dblNotDoneCount(j) ' Not Done Count
                        If iActivityStatus < 2 Then dblTOCount += dblDoneCount(j) ' Done Count

                        iDay = 0
                        For k = 0 To arrDaysSlab.Length - 1
                            Try
                                dblT0ColNotDoneCount(j, k) = 0 : dblT0ColDoneCount(j, k) = 0
                                If drCol.Length > 0 Then
                                    dblT0ColNotDoneCount(j, k) = drCol(0).Item("NotDoneCount" & k) : dblT0ColDoneCount(j, k) = drCol(0).Item("DoneCount" & k)
                                End If
                            Catch ex As Exception
                                dblT0ColNotDoneCount(j, k) = 0 : dblT0ColDoneCount(j, k) = 0
                            End Try

                            dblT2ColNotDoneCount(j, k) = Val(dblT2ColNotDoneCount(j, k)) + dblT0ColNotDoneCount(j, k) : dblT1ColNotDoneCount(j, k) = Val(dblT1ColNotDoneCount(j, k)) + dblT0ColNotDoneCount(j, k) : dblGColNotDoneCount(j, k) = Val(dblGColNotDoneCount(j, k)) + dblT0ColNotDoneCount(j, k)
                            dblT2ColDoneCount(j, k) = Val(dblT2ColDoneCount(j, k)) + dblT0ColDoneCount(j, k) : dblT1ColDoneCount(j, k) = Val(dblT1ColDoneCount(j, k)) + dblT0ColDoneCount(j, k) : dblGColDoneCount(j, k) = Val(dblGColDoneCount(j, k)) + dblT0ColDoneCount(j, k)

                            If iActivityStatus <> 1 Then dblTOCount += dblT0ColNotDoneCount(j, k) ' Not Done Count
                            If iActivityStatus < 2 Then dblTOCount += dblT0ColDoneCount(j, k) ' Done Count
                            iDay = Val(arrDaysSlab(k))
                        Next
                    Next
                    dblT2TOCount += dblTOCount : dblT1TOCount += dblTOCount : dblGTOCount += dblTOCount
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 1 -----------------------------------------------
                    If Trim(strGroupID1) <> "" AndAlso Not blnGroup1Printed Then
                        MISReportFx.PutValue(intMode, "<tr class='yellow'>")
                        MISReportFx.PutValue(intMode, "<td colspan='3' align='left' valign='top' class='BorderLeftSilver BorderRightSilver BorderTopSilver questions Bold'>" & Trim(strGroupName1) & "</td>")
                        MISReportFx.PutValue(intMode, "<td colspan='" & intTotalColumn - 3 & "' align='left' valign='top' class='BorderRightSilver BorderTopSilver questions Bold'>&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "</tr>")
                        blnGroup1Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 2 -----------------------------------------------
                    If Trim(strGroupID2) <> "" AndAlso Not blnGroup2Printed AndAlso intGroup3Count > 1 Then
                        MISReportFx.PutValue(intMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                        MISReportFx.PutValue(intMode, "<td align='left' valign='top' class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td colspan='2' align='left' valign='top' class='BorderRightSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>" & Trim(strGroupName2) & "</td>")
                        MISReportFx.PutValue(intMode, "<td colspan='" & intTotalColumn - 3 & "' align='left' valign='top' class='BorderRightSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "</tr>")
                        blnGroup2Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Details ------------------------------------------------------
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3)
                    strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^" & iActivityCriteria, intReportLevel > 2)
                    MISReportFx.PutValue(intMode, "<tr>")
                    If intGroup3Count > 1 Then
                        MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRightSilver questions'>" & strAnchor & IIf(Trim(dtTemp.Rows(i).Item("GroupID3")) = "" AndAlso Trim(dtTemp.Rows(i).Item("GroupName2")) <> "", Trim(dtTemp.Rows(i).Item("GroupName2")), Trim(dtTemp.Rows(i).Item("GroupName3"))) & "</a>&nbsp;</td>")
                    Else
                        MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td colspan='2' width='38%' align='left' valign='top' class='" & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " BorderRightSilver questions'>" & strAnchor _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupName2")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName2"))) _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupName2")) = "" OrElse Trim(dtTemp.Rows(i).Item("GroupName3")) = "", "", " - ") _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupName3")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName3"))) _
                            & "</a>&nbsp;</td>")
                    End If

                    For j = 0 To dtHdrCol.Rows.Count - 1
                        strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3 & "|" & strXValueSelIdx(3) & "~" & Trim(dtHdrCol.Rows(j).Item("ColumnID1")) & "~" & Trim(dtHdrCol.Rows(j).Item("ColumnName1")))
                        ' Print On-Time
                        If iActivityStatus <> 1 Then
                            strAnchor = GetAnchorString(strGroupString, "2^" & iActivityCriteria & "^0^0", True)
                            MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='" & IIf(intReportLevel < 3 AndAlso intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & IIf(dblNotDoneCount(j) = 0, "&nbsp;", strAnchor & Format(dblNotDoneCount(j), "##,##0;(##,###)")) & "</a></td>")
                            If blnShowPage Then
                                dblPage = IIf(dblNotDoneCount(j) > 0 AndAlso dblTOCount > 0, (dblNotDoneCount(j) * 100) / dblTOCount, 0)
                                MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='" & IIf(intReportLevel < 3 AndAlso intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & IIf(dblPage = 0, "&nbsp;", strAnchor & Format(dblPage, "##,##0;(##,###)") & "%") & "</a></td>")
                            End If
                        End If

                        ' Print Done
                        If iActivityStatus < 2 Then
                            strAnchor = GetAnchorString(strGroupString, "1^" & iActivityCriteria & "^0^0", True)
                            MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='" & IIf(intReportLevel < 3 AndAlso intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & IIf(dblDoneCount(j) = 0, "&nbsp;", strAnchor & Format(dblDoneCount(j), "##,##0;(##,###)")) & "</a></td>")
                            If blnShowPage Then
                                dblPage = IIf(dblDoneCount(j) > 0 AndAlso dblTOCount > 0, (dblDoneCount(j) * 100) / dblTOCount, 0)
                                MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='" & IIf(intReportLevel < 3 AndAlso intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & IIf(dblPage = 0, "&nbsp;", strAnchor & Format(dblPage, "##,##0;(##,###)") & "%") & "</a></td>")
                            End If
                        End If

                        iDay = 0
                        For k = 0 To arrDaysSlab.Length - 1
                            strValue = IIf(k = arrDaysSlab.Length - 1, Val(arrDaysSlab(k)) & "^", iDay & "^" & Val(arrDaysSlab(k)))

                            ' Not Done Count
                            If iActivityStatus <> 1 Then
                                dblVal = dblT0ColNotDoneCount(j, k)
                                strAnchor = GetAnchorString(strGroupString, "2^" & iActivityCriteria & "^" & strValue, True)
                                MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='" & IIf(intReportLevel < 3 AndAlso intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & "" & IIf(dblVal = 0, "&nbsp;", strAnchor & Format(dblVal, "##,##0;(##,###)")) & "</a></td>")
                                If blnShowPage Then
                                    dblPage = IIf(dblVal > 0 AndAlso dblTOCount > 0, (dblVal * 100) / dblTOCount, 0)
                                    MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='" & IIf(intReportLevel < 3 AndAlso intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & "" & IIf(dblPage = 0, "&nbsp;", strAnchor & Format(dblPage, "##,##0;(##,###)") & "%") & "</a></td>")
                                End If
                            End If

                            ' Done Count
                            If iActivityStatus < 2 Then
                                dblVal = dblT0ColDoneCount(j, k)
                                strAnchor = GetAnchorString(strGroupString, "1^" & iActivityCriteria & "^" & strValue, True)
                                MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='" & IIf(intReportLevel < 3 AndAlso intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & "" & IIf(dblVal = 0, "&nbsp;", strAnchor & Format(dblVal, "##,##0;(##,###)")) & "</a></td>")
                                If blnShowPage Then
                                    dblPage = IIf(dblVal > 0 AndAlso dblTOCount > 0, (dblVal * 100) / dblTOCount, 0)
                                    MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='" & IIf(intReportLevel < 3 AndAlso intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " " & IIf(k = arrDaysSlab.Length - 1, "BorderRightSilver", "BorderRight") & " questions'>" & "" & IIf(dblPage = 0, "&nbsp;", strAnchor & Format(dblPage, "##,##0;(##,###)") & "%") & "</a></td>")
                                End If
                            End If
                            iDay = Val(arrDaysSlab(k))
                        Next
                    Next

                    ' Total
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3)
                    strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^" & iActivityCriteria, True)
                    MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='" & IIf(intReportLevel < 3 AndAlso intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRightSilver questions'>" & "" & IIf(dblTOCount = 0, "&nbsp;", strAnchor & Format(dblTOCount, "##,##0;(##,###)")) & "</a></td>")
                    MISReportFx.PutValue(intMode, "</tr>")
                    ' -------------------------------------------------------------------------

                    ' ---- Skip Records -------------------------------------------------------
                    Do While i < dtTemp.Rows.Count AndAlso Trim(strGroupID1) = Trim(dtTemp.Rows(i).Item("GroupID1")) AndAlso Trim(strGroupID2) = Trim(dtTemp.Rows(i).Item("GroupID2")) _
                            AndAlso Trim(strGroupID3) = Trim(dtTemp.Rows(i).Item("GroupID3"))
                        i += 1
                    Loop
                    intT2Count += 1
                    ' -------------------------------------------------------------------------
                End While       ' Detail Loop

                '' ---- Print Group 2 Footer - Totals --------------------------------------
                If blnShowTotal AndAlso Trim(strGroupName2) <> "" And intT2Count > 1 Then
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2)
                    strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^" & iActivityCriteria, intReportLevel > 2)

                    MISReportFx.PutValue(intMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                    MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(intMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRightSilver questions Bold'>" & strAnchor & "Sub Total</a>&nbsp;</td>")

                    For j = 0 To dtHdrCol.Rows.Count - 1
                        strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(3) & "~" & Trim(dtHdrCol.Rows(j).Item("ColumnID1")) & "~" & Trim(dtHdrCol.Rows(j).Item("ColumnName1")))

                        ' Print On-Time
                        If iActivityStatus <> 1 Then
                            strAnchor = GetAnchorString(strGroupString, "2^" & iActivityCriteria & "^0^0", True)
                            MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTop BorderRight questions Bold'>" & IIf(dblT2NotDoneCount(j) = 0, "&nbsp;", strAnchor & Format(dblT2NotDoneCount(j), "##,##0;(##,###)")) & "</a></td>")
                            If blnShowPage Then
                                dblPage = IIf(dblT2NotDoneCount(j) > 0 AndAlso dblT2TOCount > 0, (dblT2NotDoneCount(j) * 100) / dblT2TOCount, 0)
                                MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTop BorderRight questions Bold'>" & IIf(dblPage = 0, "&nbsp;", strAnchor & Format(dblPage, "##,##0;(##,###)") & "%") & "</a></td>")
                            End If
                        End If

                        ' Print Done
                        If iActivityStatus < 2 Then
                            strAnchor = GetAnchorString(strGroupString, "1^" & iActivityCriteria & "^0^0", True)
                            MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTop BorderRight questions Bold'>" & IIf(dblT2DoneCount(j) = 0, "&nbsp;", strAnchor & Format(dblT2DoneCount(j), "##,##0;(##,###)")) & "</a></td>")
                            If blnShowPage Then
                                dblPage = IIf(dblT2DoneCount(j) > 0 AndAlso dblT2TOCount > 0, (dblT2DoneCount(j) * 100) / dblT2TOCount, 0)
                                MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTop BorderRight questions Bold'>" & IIf(dblPage = 0, "&nbsp;", strAnchor & Format(dblPage, "##,##0;(##,###)") & "%") & "</a></td>")
                            End If
                        End If

                        ' Print Column Value
                        iDay = 0
                        For k = 0 To arrDaysSlab.Length - 1
                            strValue = IIf(k = arrDaysSlab.Length - 1, Val(arrDaysSlab(k)) & "^", iDay & "^" & Val(arrDaysSlab(k)))

                            ' Not Done Count
                            If iActivityStatus <> 1 Then
                                dblVal = dblT2ColNotDoneCount(j, k)
                                strAnchor = GetAnchorString(strGroupString, "2^" & iActivityCriteria & "^" & strValue, True)
                                MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTop BorderRight questions Bold'>" & IIf(dblVal = 0, "&nbsp;", strAnchor & Format(dblVal, "##,##0;(##,###)")) & "</a></td>")
                                If blnShowPage Then
                                    dblPage = IIf(dblVal > 0 AndAlso dblT2TOCount > 0, (dblVal * 100) / dblT2TOCount, 0)
                                    MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTop " & IIf(k = arrDaysSlab.Length - 1, "BorderRightSilver", "BorderRight") & " questions Bold'>" & IIf(dblPage = 0, "&nbsp;", strAnchor & Format(dblPage, "##,##0;(##,###)") & "%") & "</a></td>")
                                End If
                            End If

                            ' Done Count
                            If iActivityStatus < 2 Then
                                dblVal = dblT2ColDoneCount(j, k)
                                strAnchor = GetAnchorString(strGroupString, "1^" & iActivityCriteria & "^" & strValue, True)
                                MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTop BorderRight questions Bold'>" & IIf(dblVal = 0, "&nbsp;", strAnchor & Format(dblVal, "##,##0;(##,###)")) & "</a></td>")
                                If blnShowPage Then
                                    dblPage = IIf(dblVal > 0 AndAlso dblT2TOCount > 0, (dblVal * 100) / dblT2TOCount, 0)
                                    MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTop BorderRight questions Bold'>" & IIf(dblPage = 0, "&nbsp;", strAnchor & Format(dblPage, "##,##0;(##,###)") & "%") & "</a></td>")
                                End If
                            End If
                            iDay = Val(arrDaysSlab(k))
                        Next
                    Next

                    ' Total
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2)
                    strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^" & iActivityCriteria, True)
                    MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTop BorderRightSilver questions Bold'>" & IIf(dblT2TOCount = 0, "&nbsp;", strAnchor & Format(dblT2TOCount, "##,##0;(##,###)")) & "</a></td>")
                    MISReportFx.PutValue(intMode, "</tr>")
                End If
                intT1Count += 1
                ' -------------------------------------------------------------------------
            Loop       ' Group Loop
            ' ---- Print Group 1 Footer - Totals --------------------------------------
            If blnShowTotal AndAlso Trim(strGroupName1) <> "" And intT1Count > 1 Then
                strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1)
                strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^" & iActivityCriteria, intReportLevel > 2)

                MISReportFx.PutValue(intMode, "<tr class='yellow'>")
                MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                MISReportFx.PutValue(intMode, "<td colspan='2' width='38%' align='left' valign='top' class='BorderTop BorderRightSilver questions Bold'>" & strAnchor & "Total</a>&nbsp;</td>")
                For j = 0 To dtHdrCol.Rows.Count - 1
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(3) & "~" & Trim(dtHdrCol.Rows(j).Item("ColumnID1")) & "~" & Trim(dtHdrCol.Rows(j).Item("ColumnName1")))

                    ' Print On time
                    If iActivityStatus <> 1 Then
                        strAnchor = GetAnchorString(strGroupString, "2^" & iActivityCriteria & "^0^0", True)
                        MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTop BorderRight questions Bold'>" & IIf(dblT1NotDoneCount(j) = 0, "&nbsp;", strAnchor & Format(dblT1NotDoneCount(j), "##,##0;(##,###)")) & "</a></td>")
                        If blnShowPage Then
                            dblPage = IIf(dblT1NotDoneCount(j) > 0 AndAlso dblT1TOCount > 0, (dblT1NotDoneCount(j) * 100) / dblT1TOCount, 0)
                            MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTop BorderRight questions Bold'>" & IIf(dblPage = 0, "&nbsp;", strAnchor & Format(dblPage, "##,##0;(##,###)") & "%") & "</a></td>")
                        End If
                    End If

                    ' Print Done
                    If iActivityStatus < 2 Then
                        strAnchor = GetAnchorString(strGroupString, "1^" & iActivityCriteria & "^0^0", True)
                        MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTop BorderRight questions Bold'>" & IIf(dblT1DoneCount(j) = 0, "&nbsp;", strAnchor & Format(dblT1DoneCount(j), "##,##0;(##,###)")) & "</a></td>")
                        If blnShowPage Then
                            dblPage = IIf(dblT1DoneCount(j) > 0 AndAlso dblT1TOCount > 0, (dblT1DoneCount(j) * 100) / dblT1TOCount, 0)
                            MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTop BorderRight questions Bold'>" & IIf(dblPage = 0, "&nbsp;", strAnchor & Format(dblPage, "##,##0;(##,###)") & "%") & "</a></td>")
                        End If
                    End If

                    ' Print Column Value
                    iDay = 0
                    For k = 0 To arrDaysSlab.Length - 1
                        strValue = IIf(k = arrDaysSlab.Length - 1, Val(arrDaysSlab(k)) & "^", iDay & "^" & Val(arrDaysSlab(k)))

                        ' Not Done Count
                        If iActivityStatus <> 1 Then
                            dblVal = dblT1ColNotDoneCount(j, k)
                            strAnchor = GetAnchorString(strGroupString, "2^" & iActivityCriteria & "^" & strValue, True)
                            MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTop BorderRight questions Bold'>" & IIf(dblVal = 0, "&nbsp;", strAnchor & Format(dblVal, "##,##0;(##,###)")) & "</a></td>")
                            If blnShowPage Then
                                dblPage = IIf(dblVal > 0 AndAlso dblT1TOCount > 0, (dblVal * 100) / dblT1TOCount, 0)
                                MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTop BorderRight questions Bold'>" & IIf(dblPage = 0, "&nbsp;", strAnchor & Format(dblPage, "##,##0;(##,###)") & "%") & "</a></td>")
                            End If
                        End If

                        ' Done Count
                        If iActivityStatus < 2 Then
                            dblVal = dblT1ColDoneCount(j, k)
                            strAnchor = GetAnchorString(strGroupString, "1^" & iActivityCriteria & "^" & strValue, True)
                            MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTop BorderRight questions Bold'>" & IIf(dblVal = 0, "&nbsp;", strAnchor & Format(dblVal, "##,##0;(##,###)")) & "</a></td>")
                            If blnShowPage Then
                                dblPage = IIf(dblVal > 0 AndAlso dblT1TOCount > 0, (dblVal * 100) / dblT1TOCount, 0)
                                MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTop " & IIf(k = arrDaysSlab.Length - 1, "BorderRightSilver", "BorderRight") & " questions Bold'>" & IIf(dblPage = 0, "&nbsp;", strAnchor & Format(dblPage, "##,##0;(##,###)") & "%") & "</a></td>")
                            End If
                        End If

                        iDay = Val(arrDaysSlab(k))
                    Next
                Next
                ' Total
                strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1)
                strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^" & iActivityCriteria, True)
                MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTop BorderRightSilver questions Bold'>" & IIf(dblT1TOCount = 0, "&nbsp;", strAnchor & Format(dblT1TOCount, "##,##0;(##,###)")) & "</a></td>")
                MISReportFx.PutValue(intMode, "</tr>")
            End If
            ' -------------------------------------------------------------------------
        End While       ' Group Loop

        ' ---- Print Summary - Grand Totals ---------------------------------------
        strGroupString = ""
        MISReportFx.PutValue(intMode, "<tr class='" & IIf(blnShowTotal, "silver", "") & "'>")
        If blnShowTotal Then
            strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^" & iActivityCriteria, intReportLevel > 2)

            MISReportFx.PutValue(intMode, "<td colspan='3' width='25%' align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>" & strAnchor & "Grand Total</a>&nbsp;</td>")
            For j = 0 To dtHdrCol.Rows.Count - 1
                strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(3) & "~" & Trim(dtHdrCol.Rows(j).Item("ColumnID1")) & "~" & Trim(dtHdrCol.Rows(j).Item("ColumnName1")))

                ' Print On Time
                If iActivityStatus <> 1 Then
                    strAnchor = GetAnchorString(strGroupString, "2^" & iActivityCriteria & "^0^0", True)
                    MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & IIf(dblGNotDoneCount(j) = 0, "&nbsp;", strAnchor & Format(dblGNotDoneCount(j), "##,##0;(##,###)")) & "<a/></td>")
                    If blnShowPage Then
                        dblPage = IIf(dblGNotDoneCount(j) > 0 AndAlso dblGTOCount > 0, (dblGNotDoneCount(j) * 100) / dblGTOCount, 0)
                        MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & IIf(dblPage = 0, "&nbsp;", strAnchor & Format(dblPage, "##,##0;(##,###)") & "%") & "<a/></td>")
                    End If
                End If
                ' Print Done
                If iActivityStatus < 2 Then
                    strAnchor = GetAnchorString(strGroupString, "1^" & iActivityCriteria & "^0^0", True)
                    MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & IIf(dblGDoneCount(j) = 0, "&nbsp;", strAnchor & Format(dblGDoneCount(j), "##,##0;(##,###)")) & "<a/></td>")
                    If blnShowPage Then
                        dblPage = IIf(dblGDoneCount(j) > 0 AndAlso dblGTOCount > 0, (dblGDoneCount(j) * 100) / dblGTOCount, 0)
                        MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & IIf(dblPage = 0, "&nbsp;", strAnchor & Format(dblPage, "##,##0;(##,###)") & "%") & "<a/></td>")
                    End If
                End If
                ' Print Column Value
                iDay = 0
                For k = 0 To arrDaysSlab.Length - 1
                    strValue = IIf(k = arrDaysSlab.Length - 1, Val(arrDaysSlab(k)) & "^", iDay & "^" & Val(arrDaysSlab(k)))

                    ' Not Done Count
                    If iActivityStatus <> 1 Then
                        dblVal = dblGColNotDoneCount(j, k)
                        strAnchor = GetAnchorString(strGroupString, "2^" & iActivityCriteria & "^" & strValue, True)
                        MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & IIf(dblVal = 0, "&nbsp;", strAnchor & Format(dblVal, "##,##0;(##,###)")) & "<a/></td>")
                        If blnShowPage Then
                            dblPage = IIf(dblVal > 0 AndAlso dblGTOCount > 0, (dblVal * 100) / dblGTOCount, 0)
                            MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & IIf(dblPage = 0, "&nbsp;", strAnchor & Format(dblPage, "##,##0;(##,###)") & "%") & "<a/></td>")
                        End If
                    End If
                    ' Done Count
                    If iActivityStatus < 2 Then
                        dblVal = dblGColDoneCount(j, k)
                        strAnchor = GetAnchorString(strGroupString, "1^" & iActivityCriteria & "^" & strValue, True)
                        MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & IIf(dblVal = 0, "&nbsp;", strAnchor & Format(dblVal, "##,##0;(##,###)")) & "<a/></td>")
                        If blnShowPage Then
                            dblPage = IIf(dblVal > 0 AndAlso dblGTOCount > 0, (dblVal * 100) / dblGTOCount, 0)
                            MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTopSilver BorderBottomSilver " & IIf(k = arrDaysSlab.Length - 1, "BorderRightSilver", "BorderRightWhite") & " questions Bold'>" & strAnchor & IIf(dblPage = 0, "&nbsp;", Format(dblPage, "##,##0;(##,###)") & "%") & "<a/></td>")
                        End If
                    End If

                    iDay = Val(arrDaysSlab(k))
                Next
            Next
            'Total
            strGroupString = ""
            strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^" & iActivityCriteria, True)
            MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>" & IIf(dblGTOCount = 0, "&nbsp;", strAnchor & Format(dblGTOCount, "##,##0;(##,###)")) & "<a/></td>")
        Else
            MISReportFx.PutValue(intMode, "<td colspan='" & intTotalColumn & "' class='BorderTopSilver' >&nbsp;</td>")
        End If : MISReportFx.PutValue(intMode, "</tr>")
        ' -------------------------------------------------------------------------
        MISReportFx.PutValue(intMode, "</table><br /><br /><br />")
    End Sub

    Public Sub FormatReportColumn(ByVal intMode As Integer)
        Dim strRow1, strRow2, strRow3, strRow4, strValue, strValue2, strValue3, strColumnHeading As String
        Dim iLoop, intCol, iVal, iVal2, iRowSpan As Integer
        Dim blnShowCol, blnShowRow3, blnShowRow4 As Boolean

        strColumnHeading = "" : strValue = "" : strValue2 = "" : strValue3 = ""
        iVal = IIf(blnShowPage, 2, 1)
        iVal2 = IIf(iActivityStatus <> 1, iVal, 0) + IIf(iActivityStatus < 2, iVal, 0)
        intTotalColumn = 4 + ((iVal2 + (arrDaysSlab.Length * iVal2)) * dtHdrCol.Rows.Count) + 1
        blnShowCol = (dtHdrCol.Rows.Count > 0 AndAlso dtHdrCol.Select("ColumnName1 <> ''").Length > 0)
        blnShowRow3 = (iActivityStatus < 1)
        blnShowRow4 = blnShowPage
        iRowSpan = 1 + IIf(blnShowCol, 1, 0) + IIf(blnShowRow3, 1, 0) + IIf(blnShowRow4, 1, 0)

        If Trim(strXCaption(0)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(2))

        MISReportFx.PutValue(intMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")

        ' -- Print Period -----------------------------------------------
        If MISReportFx.ViewType < 1 Then
            strValue = "For the Period From " & dtDate1.ToString("dd-MMM-yyyy") & " Till " & dtDate2.ToString("dd-MMM-yyyy")
            MISReportFx.PutValue(intMode, "<tr>")
            MISReportFx.PutValue(intMode, "<td colspan='" & intTotalColumn & "' align='left' valign='middle' class='questext2 Bold'>&nbsp;" & Trim(strValue) & "</td>")
            MISReportFx.PutValue(intMode, "</tr>")
        End If
        ' ---------------------------------------------------------------

        ' ---- Print Particulars Column -------------------------------------------
        strColumnHeading = "<td colspan='3' rowspan ='" & iRowSpan & "' width='25%' align='center' valign='middle' class='silver BorderLeftSilver BorderTopSilver BorderRightSilver questext2 Bold'>" & vbNewLine _
            & "<big>" & strColumnHeading & "</big></td>" & vbNewLine
        strRow1 = "" & vbNewLine
        strRow2 = "" & vbNewLine
        strRow3 = "" & vbNewLine
        strRow4 = "" & vbNewLine
        ' -------------------------------------------------------------------------
        For iLoop = 0 To dtHdrCol.Rows.Count - 1
            If blnShowCol Then strRow1 &= "<td width='" & (iVal2 + (arrDaysSlab.Length * iVal2)) & "%' colspan='" & (iVal2 + (arrDaysSlab.Length * iVal2)) & "' align='center' valign='middle' class='silver BorderTopSilver BorderRightSilver questext2 Bold' > " & Trim(dtHdrCol.Rows(iLoop).Item("ColumnName1")) & "</td>"

            ' ---- Print Pending Column -----------------------------------------------
            If iActivityStatus <> 1 Then
                strRow2 &= "<td nowrap colspan='" & IIf(blnShowRow4, 2, 1) & "' rowspan='" & iRowSpan - IIf(blnShowCol, 1, 0) - IIf(blnShowRow4, 1, 0) & "' width='2%' align='center' valign='middle' class='silver BorderTopSilver BorderRightWhite questext2 Bold'>Pending<br/>[Not Due]</td>" & vbNewLine
                If blnShowRow4 Then
                    strRow4 &= "<td nowrap width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite NinePX Bold'>Count</td>" & vbNewLine
                    strRow4 &= "<td nowrap width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite NinePX Bold'>%age</td>" & vbNewLine
                End If
            End If
            ' -------------------------------------------------------------------------

            ' ---- Print Done Column --------------------------------------------------
            If iActivityStatus < 2 Then
                strRow2 &= "<td colspan='" & IIf(blnShowRow4, 2, 1) & "' rowspan='" & iRowSpan - IIf(blnShowCol, 1, 0) - IIf(blnShowRow4, 1, 0) & "' width='2%' align='center' valign='middle' class='silver BorderTopSilver BorderRightWhite questext2 Bold'>Done<br/>[In Time]</td>" & vbNewLine
                If blnShowRow4 Then
                    strRow4 &= "<td width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite NinePX Bold'>Count</td>" & vbNewLine
                    strRow4 &= "<td width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite NinePX Bold'>%age</td>" & vbNewLine
                End If
            End If
            ' -------------------------------------------------------------------------

            ' ---- Print Dynamic Columns ----------------------------------------------
            iVal = 1
            strValue2 = ""
            If iActivityStatus <> 1 Then strValue2 &= "<td nowrap colspan='" & IIf(blnShowRow4, 2, 1) & "' width='2%' align='center' valign='middle' class='silver BorderTopWhite " & IIf(iActivityStatus > 0, "#######", "BorderRightWhite") & " questext2 Bold'>Overdue</td>" & vbNewLine
            If iActivityStatus < 2 Then strValue2 &= "<td nowrap colspan='" & IIf(blnShowRow4, 2, 1) & "' width='2%' align='center' valign='middle' class='silver BorderTopWhite ####### questext2 Bold'>Done</td>" & vbNewLine
            If blnShowRow4 Then
                strValue3 = "<td nowrap width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite NinePX Bold'>Count</td>" & vbNewLine
                strValue3 &= "<td nowrap width='1%' align='center' valign='middle' class='silver BorderTopWhite ####### NinePX Bold'>%age</td>" & vbNewLine
            End If

            For intCol = 0 To arrDaysSlab.Length - 1
                strValue = IIf(intCol < arrDaysSlab.Length - 1, Format(iVal, "0") & "-", "> ") & Format(Val(arrDaysSlab(intCol)), "0") & " days"
                iVal = Val(arrDaysSlab(intCol)) + 1
                strRow2 &= "<td colspan='" & iVal2 & "' width='" & iVal2 & "%' align='center' valign='middle' class='silver BorderTopSilver " & IIf(intCol = arrDaysSlab.Length - 1, "BorderRightSilver", "BorderRightWhite") & "  questext2 Bold'>" & strValue & "</td>" & vbNewLine
                strRow3 &= Replace(strValue2, "#######", IIf(intCol = arrDaysSlab.Length - 1, "BorderRightSilver", "BorderRightWhite"))

                If blnShowRow4 AndAlso iActivityStatus <> 1 Then strRow4 &= Replace(strValue3, "#######", IIf(iActivityStatus > 0 AndAlso intCol = arrDaysSlab.Length - 1, "BorderRightSilver", "BorderRightWhite"))
                If blnShowRow4 AndAlso iActivityStatus < 2 Then strRow4 &= Replace(strValue3, "#######", IIf(intCol = arrDaysSlab.Length - 1, "BorderRightSilver", "BorderRightWhite"))
            Next
        Next
        ' -------------------------------------------------------------------------

        ' ---- Build Columns ------------------------------------------------------
        strValue = "<td rowspan='" & iRowSpan & "' width='2%' align='center' valign='middle' class='silver BorderTopSilver BorderRightSilver questext2 Bold'>Total</td></tr>" & vbNewLine
        If blnShowCol Then
            strRow1 = "<tr>" & strColumnHeading & strRow1 & strValue & "</tr>"
            MISReportFx.PutValue(intMode, strRow1)
        Else
            strRow2 = strColumnHeading & strRow2 & strValue
        End If

        strRow2 = "<tr>" & strRow2 & "</tr>" & vbNewLine
        strRow3 = "<tr>" & strRow3 & "</tr>" & vbNewLine
        strRow4 = "<tr>" & strRow4 & "</tr>" & vbNewLine
        ' -------------------------------------------------------------------------

        MISReportFx.PutValue(intMode, strRow2)
        If blnShowRow3 Then MISReportFx.PutValue(intMode, strRow3)
        If blnShowRow4 Then MISReportFx.PutValue(intMode, strRow4)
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
        If blnDetail Then strReplaceValue &= "0~016|23~|26~|27~|33~|34~|35~|58~SA^" & Trim(strSlabValue) & "|80~"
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
    Private Function GenerateProductDevelopmentTrackQuery() As String
        Dim strQry, strWhere, sSelect2, sSelect3, strVal, strVal1, sNotDoneCriteria, sDoneCriteria, sNotDoneClause, sDoneClause As String
        Dim iDays, intColLoop As Integer
        strWhere = ""

        ' =================== Where Clause ========================================================================
        ' -- Activity Status ----------------------------------------------
        If iActivityStatus > 0 Then strWhere &= " And SmplTnA.ActualDt IS " & IIf(iActivityStatus < 2, " NOT ", " ") & " NULL"
        ' -----------------------------------------------------------------

        ' -- Period -------------------------------------------------------
        Select Case Val(arrParamString(24))
            Case 1, 2, 3, 4, 5, 98, 99           ' 1 - Request Date; 2 - Original Request Date; 3 - Required By Date; 4 - Vendor's Target Date; 5 - T & A End Date; 98 - Date of Modified; 99 - Date of Creation
                strVal = IIf(Val(arrParamString(24)) = 99, "recAddDt", IIf(Val(arrParamString(24)) = 98, "recDt", IIf(Val(arrParamString(24)) = 5, "TnAEndDt", IIf(Val(arrParamString(24)) = 4, "VendorTargetDt", IIf(Val(arrParamString(24)) = 3, "ReqdDt", IIf(Val(arrParamString(24)) = 2, "RecvdDt", "RqstDt"))))))
                strWhere &= " And SR." & strVal & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    " And DateAdd(d, -1, SR." & strVal & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "

            Case 41, 42           ' 41 - Order Projection; 42 - Shipment Projection
                strVal = IIf(Val(arrParamString(24)) = 42, "ExpOrderShipDt", "ExpOrderDt")
                If Trim(arrParamString(2)) <> "" Then strWhere &= " And SR." & strVal & " is not null AND SR." & strVal & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " "
                If Trim(arrParamString(3)) <> "" Then strWhere &= " And SR." & strVal & " is not null AND DateAdd(d, -1, SR." & strVal & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "

            Case 81, 82           ' 81 - Approved; 82 - Archieved
                strVal = IIf(Val(arrParamString(24)) = 82, "'50', '65'", "'20'")
                strWhere &= " And SR.Status in (" & strVal & ") " & _
                    "       And SR.recStatusDt >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    "       And DateAdd(d, -1, SR.recStatusDt) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & ""


            Case 60, 61                         ' 60 - Date of Cancellation; 61 - Date of Recontinue 
                strVal = " RecStatusDt"
                strWhere &= " And SR." & strVal & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    "       And DateAdd(d, -1, SR." & strVal & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & "" & _
                    "       And  " & IIf(Val(arrParamString(24)) = 60, "SR.Status='65'", "SR.Status='00' And ISNULL(gdRecontinueReasonSR.MainDescr,SR.SRCancelReasonDescr) <>'' ") & ""
            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Period -------------------------------------------------

        ' =========================================================================================================

        ' =================== Build View ==========================================================================
        strQry = " SELECT " & _
            " " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            " " & IIf(Trim(strXValueSeq(0)) = "", "''", Trim(strXValueSeq(0))) & " As GroupSeq1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
            " " & IIf(Trim(strXValueSeq(1)) = "", "''", Trim(strXValueSeq(1))) & " As GroupSeq2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, " & _
            " " & IIf(Trim(strXValueSeq(2)) = "", "''", Trim(strXValueSeq(2))) & " As GroupSeq3, " & _
            " " & IIf(Trim(strXValueIDs(3)) = "", "''", Trim(strXValueIDs(3))) & " As ColumnID1, " & _
            " " & IIf(Trim(strXValue(3)) = "", "''", Trim(strXValue(3))) & " As ColumnName1, " & _
            " " & IIf(Trim(strXValueSeq(3)) = "", "''", Trim(strXValueSeq(3))) & " As ColumnSeq3, " & _
            " " & IIf(Val(arrParamString(26)) > 0, "SR.ItemID", "SR.pRowID") & " AS CountID, " & _
            " SmplTnA.ActivityID, ISNULL(gdAct.numVal3, 0) As ActivityType, " & _
            " SmplTnA.StartEstimatedDt, SmplTnA.EstimatedDt, " & _
            " SmplTnA.StartActualDt, SmplTnA.ActualDt " & _
            " FROM SmplTnA " & _
            " INNER JOIN SampleRqstHdr SR on SR.pRowID = SmplTnA.SRID " & _
            " INNER JOIN GenMst gdAct on gdAct.pGenRowID = SmplTnA.ActivityID " & _
            " LEFT JOIN GenMst gdSeason on gdSeason.pGenRowID = SR.SeasonID " & _
            " LEFT JOIN SubTeamHeader sh on sh.pRowID = SR.MRTeam " & _
            " LEFT JOIN TeamHdr th on th.pRowID = SR.TeamID " & _
            " LEFT JOIN ItemMst on ItemMst.pRowID = SR.ItemID " & _
            " " & strJoinON & " " & _
            " WHERE 1=1 " & strWhere & " " & strAddOnWhere & " "

        strQry = "SELECT v1.GroupID1, v1.GroupSeq1, v1.GroupName1, v1.GroupID2, v1.GroupSeq2, v1.GroupName2, v1.GroupID3, v1.GroupSeq3, v1.GroupName3, v1.ColumnID1, v1.ColumnSeq3, v1.ColumnName1, v1.CountID, v1.ActivityID, v1.ActivityType, " & _
           " MIN(v1.StartEstimatedDt) As StartEstimatedDt, MIN(v1.EstimatedDt) As EstimatedDt, MAX(v1.StartActualDt) as StartActualDt, MAX(v1.ActualDt) as ActualDt " & _
           " FROM (" & strQry & ") v1 " & _
           " GROUP BY  v1.GroupID1, v1.GroupSeq1, v1.GroupName1, v1.GroupID2, v1.GroupSeq2, v1.GroupName2, v1.GroupID3, v1.GroupSeq3, v1.GroupName3, v1.ColumnID1, v1.ColumnSeq3, v1.ColumnName1, v1.CountID, v1.ActivityID, v1.ActivityType "
        ' =========================================================================================================

        ' =================== Build Day Slab Columns ==============================================================
        sSelect2 = "" : sDoneClause = "" : sNotDoneClause = "" : sDoneCriteria = "" : sNotDoneCriteria = ""

        If iActivityCriteria = 1 Then
            sNotDoneClause &= " DateDiff(dd, (CASE WHEN v2.ActivityType = 2 THEN v2.StartEstimatedDt ELSE v2.EstimatedDt END), getDate()) "
        Else
            sNotDoneClause &= "DateDiff(dd, v2.EstimatedDt, getDate())"
        End If


        sNotDoneCriteria &= " v2.ActualDt IS NULL "
        If iActivityCriteria > 0 Then
            sNotDoneCriteria &= " AND (CASE WHEN v2.ActivityType = 2 THEN (CASE WHEN v2.StartActualDt IS " & IIf(iActivityCriteria > 1, "NOT", "") & " NULL THEN 1 ELSE 0 END) ELSE 1 END) > 0 "
        End If

        sDoneCriteria &= " v2.ActualDt IS NOT NULL "
        If iActivityCriteria = 1 Then
            sDoneCriteria &= " AND (CASE WHEN v2.ActivityType = 2 THEN (CASE WHEN v2.StartActualDt IS NOT NULL THEN 1 ELSE 0 END) ELSE 1 END) > 0 "
            sDoneClause &= " (CASE WHEN v2.ActivityType = 2 THEN DATEDIFF(dd, v2.StartEstimatedDt, v2.StartActualDt) ELSE DATEDIFF(dd, v2.EstimatedDt, v2.ActualDt) END) "
        Else
            sDoneClause &= "DATEDIFF(dd, v2.EstimatedDt, v2.ActualDt)"
        End If

        sSelect2 = " NotDoneCount = (CASE WHEN " & sNotDoneCriteria & " AND " & sNotDoneClause & " <= 0 THEN 1 ELSE 0 END), " _
            & " DoneCount = (CASE WHEN " & sDoneCriteria & " AND " & sDoneClause & " <= 0 THEN 1 ELSE 0 END), "
        sSelect3 = "SUM(v3.NotDoneCount) As NotDoneCount, SUM(v3.DoneCount) As DoneCount, "

        iDays = 0
        For intColLoop = 0 To arrDaysSlab.Length - 1

            If intColLoop = arrDaysSlab.Length - 1 Then
                strVal = "" & sNotDoneClause & " > " & Val(arrDaysSlab(intColLoop)) & " "
                strVal1 = "" & sDoneClause & " > " & Val(arrDaysSlab(intColLoop)) & " "
            Else
                strVal = "" & sNotDoneClause & " > " & iDays & " And " & sNotDoneClause & " <= " & Val(arrDaysSlab(intColLoop)) & " "
                strVal1 = "" & sDoneClause & " > " & iDays & " And " & sDoneClause & " <= " & Val(arrDaysSlab(intColLoop)) & " "
            End If

            sSelect2 &= " NotDoneCount" & intColLoop & " = (CASE WHEN " & sNotDoneCriteria & " AND " & strVal & " THEN 1 ELSE 0 END), " _
                & " DoneCount" & intColLoop & " = (CASE WHEN " & sDoneCriteria & " AND " & strVal1 & " THEN 1 ELSE 0 END), "

            sSelect3 &= " SUM(v3.NotDoneCount" & intColLoop & ") As NotDoneCount" & intColLoop & ", " & _
                " SUM(v3.DoneCount" & intColLoop & ") As DoneCount" & intColLoop & ", "

            iDays = Val(arrDaysSlab(intColLoop))
        Next
        ' =========================================================================================================

        ' =================== Translate Date to Slabs =============================================================
        strQry = " SELECT v2.GroupID1, v2.GroupSeq1, v2.GroupName1, v2.GroupID2, v2.GroupSeq2, v2.GroupName2, v2.GroupID3, v2.GroupSeq3, v2.GroupName3, v2.ColumnID1, v2.ColumnSeq3, v2.ColumnName1, v2.CountID, v2.ActivityID, " & _
           " " & sSelect2 & " 1 As TotalCount" & _
           " FROM (" & strQry & ") v2 " & _
           " WHERE 1=1 "
        ' =========================================================================================================

        ' =================== Compress Data =======================================================================
        strQry = " SELECT v3.GroupID1, v3.GroupSeq1, v3.GroupName1, v3.GroupID2, v3.GroupSeq2, v3.GroupName2, v3.GroupID3, v3.GroupSeq3, v3.GroupName3, v3.ColumnID1, v3.ColumnSeq3, v3.ColumnName1, " & _
           " " & sSelect3 & " SUM(v3.TotalCount) As TotalCount" & _
           " FROM (" & strQry & ") v3 " & _
           " GROUP BY v3.GroupID1, v3.GroupSeq1, v3.GroupName1, v3.GroupID2, v3.GroupSeq2, v3.GroupName2, v3.GroupID3, v3.GroupSeq3, v3.GroupName3, v3.ColumnID1, v3.ColumnSeq3, v3.ColumnName1 " & _
           " ORDER BY v3.GroupSeq1, v3.GroupName1, v3.GroupSeq2, v3.GroupName2, v3.GroupSeq3, v3.GroupName3, v3.ColumnSeq3, v3.ColumnName1 "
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
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("SmplTnA.SubTeamID", Trim(arrParamString(108)))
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
        strXValueSeq(0) = Trim(colXValue.Item("XValueSeq"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(0) = MISReportFx.GetXValueMapping(Val(strXValueIdx(0)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 2 ----------------------------------------------
        colXValue = MISReportFx.GetXValueSample(Val(strXValueIdx(1)), Val(strXValueIdx(0)), Val(strXValueIdx(2)), 1)
        strXCaption(1) = Trim(colXValue.Item("XValueCaption"))
        strXValue(1) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(1) = Trim(colXValue.Item("XValueID"))
        strXValueSeq(1) = Trim(colXValue.Item("XValueSeq"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(1) = MISReportFx.GetXValueMapping(Val(strXValueIdx(1)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 3 ----------------------------------------------
        colXValue = MISReportFx.GetXValueSample(Val(strXValueIdx(2)), Val(strXValueIdx(0)), Val(strXValueIdx(1)), 2)
        strXCaption(2) = Trim(colXValue.Item("XValueCaption"))
        strXValue(2) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(2) = Trim(colXValue.Item("XValueID"))
        strXValueSeq(2) = Trim(colXValue.Item("XValueSeq"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(2) = MISReportFx.GetXValueMapping(Val(strXValueIdx(2)))
        ' ------------------------------------------------------------------


        ' -- Work on XValue 4 ----------------------------------------------
        colXValue = MISReportFx.GetXValueSample(Val(strXValueIdx(3)), Val(strXValueIdx(0)), Val(strXValueIdx(1)), 3)
        strXCaption(3) = Trim(colXValue.Item("XValueCaption"))
        strXValue(3) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(3) = Trim(colXValue.Item("XValueID"))
        strXValueSeq(3) = Trim(colXValue.Item("XValueSeq"))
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
