Imports Microsoft.VisualBasic

Public Class POActivityAgeing
    Private MISReportFx As MISReports
    Private ds As DataSet
    Private dtTemp, dtHdrCol As DataTable

    Private arrParamString(), arrParamText(), arrMoreParamInfo(), strXCaption(3), strXValue(3), strXValueIDs(3), strXValueSeq(3), strXValueIdx(3), strXValueSelIdx(3), strRowDataString, arrDaysSlab() As String
    Private strJoinON, strAddOnWhere, strSpecialSelCriteria, strColumnCaptionForValue, strValueFormat, strValue, strValue1 As String
    Private blnShowCommercialInfo, IsPOApprovalEnabled, blnShowPage, blnShowTotal As Boolean
    Private intTotalColumn, intReportLevel, iActivityStatus, iActivityCriteria As Int16
    Private dtDate1, dtDate2 As Date

    Public Sub New(ByVal objMISRep As MISReports)
        MISReportFx = objMISRep

        blnShowCommercialInfo = MISReportFx.CommonFxn.GetOption("301015011") Or Not MISReportFx.CommonFxn.GetOption("301015044")
        IsPOApprovalEnabled = Val(MISReportFx.CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0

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

        ' ---- Initialize Variable -----------------------------------------  
        blnShowPage = Val(arrParamString(61)) > 0
        blnShowTotal = Val(arrParamString(62)) > 0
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

        ' ---- Days Slab ---------------------------------------------------
        iActivityStatus = Val(arrParamString(23))
        iActivityCriteria = Val(arrParamString(28))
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
        strQry = GeneratePOTrackQuery()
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
        GeneratePOTrackStatusReport(MISReportFx.OpenMode)
        ' ---------------------------------------------------------------

    End Sub

#Region " Format Report - PO Track Status"
    Private Sub GeneratePOTrackStatusReport(ByVal intMode As Integer)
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
        If blnDetail Then
            strReplaceValue &= "0~217|23~0|27~0|28~|33~|34~|35~|58~PA^" & Trim(strSlabValue)
        End If
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = MISReportFx.GetParamString2Drill(strReplaceValue, strDrillParamText)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        If blnDetail Then
            strAnchorString = "<a class='questions' href='javascript:CallForm(" & Chr(34) & "REP" & Chr(34) & ", " _
               & Chr(34) & "217" & Chr(34) & ", " _
               & Chr(34) & "401032000" & Chr(34) & ", " _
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
    Private Function GeneratePOTrackQuery() As String
        Dim strQry, strWhere, sSelect2, sSelect3, strVal, strVal1, sNotDoneCriteria, sDoneCriteria, sNotDoneClause, sDoneClause As String
        Dim iDays, intColLoop As Integer
        strWhere = ""

        ' =================== Where Clause ========================================================================
        ' -- Period -------------------------------------------------------
        strVal1 = ""
        Select Case Val(arrParamString(24))
            Case 1              ' Receiving Period
                strVal1 = "POHdr.ReciptDate"
            Case 2              ' Buyer PO Date
                strVal1 = "POHdr.BuyerPODt"
            Case 11             ' Delivery Date
                strVal1 = "POItemHdr.DeliveryDt"
            Case 12             ' Confirmed for
                strVal1 = "POItemHdr.ConfirmDelDt"
            Case 13             ' Ex-Factory
                strVal1 = "POItemHdr.ExFactory"
            Case 14             ' Ext. Delivery Date
                strVal1 = "POItemHdr.ExtendedDt"
            Case 15             ' Latest Delivery Date
                If blnShowCommercialInfo Then
                    strVal1 = "ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)"
                Else
                    strVal1 = "ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt))"
                End If
            Case 17             ' ETD
                If blnShowCommercialInfo Then
                    strVal1 = "ISNULL(POItemHdr.ETD,ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt))"
                Else
                    strVal1 = "ISNULL(POItemHdr.ETD,ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt)))"
                End If
            Case 18             ' Shipment Target Date
                strVal1 = "ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt)"
                'Case 30             ' Activity due for
                '    strVal1 = "POTnA.EstimatedDt"

            Case Else       ' ALL
                ' DO Nothing
        End Select
        If Trim(strVal1) <> "" Then
            strWhere &= " And " & Trim(strVal1) & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                " And DateAdd(d, -1, " & Trim(strVal1) & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
        End If
        ' -- End - Period -------------------------------------------------

        ' -- PO Types -----------------------------------------------------
        If Val(arrParamString(22)) > 0 Then
            If Val(arrParamString(22)) < 20 Then
                strWhere &= " And Convert(int, POHdr.POType) < 20 "
            Else
                strWhere &= " And Convert(int, POHdr.POType) = " & Val(arrParamString(22)) & " "
            End If
        End If
        strWhere &= " And Convert(int, POHdr.POType) < 50 "
        If Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then
            strWhere &= " And Convert(int, POHdr.POType) in (" & Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) & ") "
        End If
        ' -- End - PO Types -----------------------------------------------

        ' -- Activity Status ----------------------------------------------
        If iActivityStatus > 0 Then
            strWhere &= " And POTnA.ActualDt IS " & IIf(iActivityStatus < 2, " NOT ", " ") & " NULL"
        End If
        ' -----------------------------------------------------------------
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
            " " & IIf(Val(arrParamString(27)) > 1, "POItemDtl.ItemID", IIf(Val(arrParamString(27)) > 0, "POItemDtl.pRowID", "POHdr.pRowID")) & " AS CountID, " & _
            " POTnA.ActivityID, ISNULL(gdAct.numVal3, 0) As ActivityType, " & _
            " POTnA.StartEstimatedDt, ISNULL(POTnA.PlanDt, POTnA.EstimatedDt) As EstimatedDt, " & _
            " POTnA.StartActualDt, POTnA.ActualDt " & _
            " FROM POTnA " & _
            " INNER JOIN GenMst gdAct on gdAct.pGenRowID = POTnA.ActivityID " & _
            " INNER JOIN POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
            " INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
            " INNER JOIN POHdr on POHdr.pRowID = POItemHdr.POID " & _
            " INNER JOIN GenMst gdSeason on gdSeason.pGenRowID = POHdr.SeasonID " & _
            " INNER JOIN SubTeamHeader sh on sh.pRowID = POHdr.MRTeam " & _
            " INNER JOIN TeamHdr th on th.pRowID = POHdr.TeamID  " & _
            " " & strJoinON & " " & _
            " WHERE 1=1 " & _
            " " & strWhere & " " & strAddOnWhere & " "

        strQry = "SELECT v1.GroupID1, v1.GroupSeq1, v1.GroupName1, v1.GroupID2, v1.GroupSeq2, v1.GroupName2, v1.GroupID3, v1.GroupSeq3, v1.GroupName3, v1.ColumnID1, v1.ColumnSeq3, v1.ColumnName1, v1.CountID, v1.ActivityID, v1.ActivityType, " & _
           " MIN(v1.StartEstimatedDt) As StartEstimatedDt, MIN(v1.EstimatedDt) As EstimatedDt, MAX(v1.StartActualDt) as StartActualDt, MAX(v1.ActualDt) as ActualDt " & _
           " FROM (" & strQry & ") v1 " & _
           " GROUP BY v1.GroupID1, v1.GroupSeq1, v1.GroupName1, v1.GroupID2, v1.GroupSeq2, v1.GroupName2, v1.GroupID3, v1.GroupSeq3, v1.GroupName3, v1.ColumnID1, v1.ColumnSeq3, v1.ColumnName1, v1.CountID, v1.ActivityID, v1.ActivityType "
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
        ' -- Order Type ---------------------------------------------------
        If Val(arrParamString(25)) > 0 Then
            strSelQry &= " and POHdr.OrderType = " & (Val(arrParamString(25)) - 1) & " "
        End If
        ' -- End - Order Type ---------------------------------------------

        ' -- Order Status -------------------------------------------------
        Select Case Val(arrParamString(26))
            Case 0                  ' 0 - Open
                strSelQry &= " And Convert(int,POHdr.Status) in (0,20,70) And Convert(int,POItemHdr.Status) in (0,20)  "
            Case 20                 ' 20 - Hold
                strSelQry &= " And ( ( Convert(int,POHdr.Status) in (20) And ISNULL(POItemHdr.Status,0) in (0,20) ) Or ( Convert(int,POHdr.Status) in (0,20,70) And ISNULL(POItemHdr.Status,0) = 20) ) "
            Case 10                 ' 10 - Pending to Approve
                If IsPOApprovalEnabled Then strSelQry &= " And ( Convert(int,POHdr.Status) in (0) And ISNULL(POItemHdr.Status,0) in (0,20) ) "
            Case 70                 ' 70 - Approved
                If IsPOApprovalEnabled Then strSelQry &= " And ( Convert(int,POHdr.Status) in (70) And ISNULL(POItemHdr.Status,0) in (0,20) ) "

            Case 50                  ' 50 - Cancelled
                strSelQry &= " And ((POHdr.Status = '50' And ISNULL(POItemHdr.Status,0) <> 65) Or ISNULL(POItemHdr.Status,0) = 50) "
            Case 65                  ' 65 - Closed
                strSelQry &= " And ( (POHdr.Status = '65' And ISNULL(POItemHdr.Status,0) <> 50) Or ISNULL(POItemHdr.Status,0) = 65) "

            Case 97                  ' 97 - Open POos
                strSelQry &= " And Convert(int,POHdr.Status) in (0,20,70) AND ISNULL(POItemHdr.Status,0) in (0,20) AND ISNULL(POItemHdr.Qty,0) > ISNULL(POItemHdr.ShippedQty,0) "
            Case 98                  ' 98 - Business (Open, Shipped, Hold), i.e., Shipped + Balance to Ship > 0
                strSelQry &= " And ( ISNULL(POItemHdr.ShippedQty,0) > 0 " & _
                    "                   Or ( " & _
                    "                           Convert(int,POHdr.Status) in (0,20,70) And ISNULL(POItemHdr.Status,0) in (0,20) " & _
                    "                               And ISNULL(POItemHdr.Qty,0) >= ISNULL(POItemHdr.ShippedQty,0) " & _
                    "                       ) " & _
                    "           ) "

            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Order Status --------------------------------------------

        ' -- Selection Criteria --------------------------------------------
        ' Customer; Buyer; Department; Customer Country
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CustomerID", Trim(arrParamString(81)))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.BuyerID", Trim(arrParamString(83)))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.DeptID", Trim(arrParamString(84)))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(85)), "POHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
                " Where aAddr.AssoID = POHdr.CustomerID And aAddr.AddrType = '01'  ##WHERE## )")

        ' Vendor; Vendor Contact; Vendor Country; Vendor Zone
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.VendorID", Trim(arrParamString(82)))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MerchID", Trim(arrParamString(86)))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(87)), "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE## )")
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.ZoneID", Trim(arrParamString(88)), "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE## )")

        ' Product Category
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.chrVal1", arrParamString(89), "POItemDtl.ItemID in (Select itm.pRowID From ItemMst itm " & _
          " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
          " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
          " Where itm.pRowID = POItemDtl.ItemID ##WHERE##)")

        ' Product Sub Category
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.pGenRowID", arrParamString(90), "POItemDtl.ItemID in (Select itm.pRowID From ItemMst itm " & _
          " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
          " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
          " Where itm.pRowID = POItemDtl.ItemID ##WHERE##)")

        ' Product
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ProdID", arrParamString(91), "POItemDtl.ItemID in (Select itm.pRowID From ItemMst itm " & _
            " Where itm.pRowID = POItemDtl.ItemID ##WHERE##)")

        ' Team; MR; QR; LR; QPA
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.TeamID", arrParamString(92))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MRTeam", arrParamString(93))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.QRID", arrParamString(94))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.LRID", arrParamString(95))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.QPAID", arrParamString(96))

        ' Season; Currency; Price Term; Payment Term; Shipment Term
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.SeasonID", Trim(arrParamString(97)))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CurrencyID", Trim(arrParamString(98)))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.PriceTermID", Trim(arrParamString(99)))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.PaymentID", Trim(arrParamString(100)))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.ShipmentTerms", Trim(arrParamString(101)))


        ' Base Material Category
        strValue = "POItemDtl.ItemID in (Select ItmMat.ItemID From vwItemMstMaterials ItmMat " & _
            " Inner Join MaterialMst mm On mm.pRowID = ItmMat.MaterialID " & _
            " Where ItmMat.ItemID = POItemDtl.ItemID ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("mm.CategoryID", arrParamString(102), strValue)

        ' Base Material
        strValue = "POItemDtl.ItemID in (Select ItmMat.ItemID From vwItemMstMaterials ItmMat " & _
            " Where ItmMat.ItemID = POItemDtl.ItemID ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItmMat.MaterialID", arrParamString(103), strValue)


        ' Ship Via; Port of Loading; Port of Discharge
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.ShipModeID", Trim(arrParamString(107)))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfLoadingID", Trim(arrParamString(108)))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfDischargeID", Trim(arrParamString(109)))

        ' Project Name
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.ProjectName", Trim(arrParamString(110)))

        ' Activity
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POTnA.ActivityID", arrParamString(111))

        ' Team Co-Ordinator
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("th.CoUserID", arrParamString(112))


        ' Production Route; Composition; Quota Category; Theme; Size Group
        strValue = "POItemDtl.ItemID in (Select itm.pRowID From ItemMst itm " & _
            " Where itm.pRowID = POItemDtl.ItemID ##WHERE##)"
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.TnAID", Trim(arrParamString(104)), strValue)
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ComposID", Trim(arrParamString(105)), strValue)
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.QCatgID", Trim(arrParamString(106)), strValue)
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ThemeID", Trim(arrParamString(113)), strValue)
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ISNULL(POItemHdr.SizeGroupID, itm.SizeGroupID)", Trim(arrParamString(114)), strValue)

        ' Responsibility
        strValue = "POTnA.SubTeamID in (SELECT res.pRowID FROM SubTeamHeader res " & _
            " WHERE res.pRowID = POTnA.SubTeamID ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("res.HeadUserID", Trim(arrParamString(115)), strValue)

        Return strSelQry
    End Function
#End Region

#Region " Support Functions "
    Private Function SetRowData() As String
        Dim strPOJoinON As String
        Dim colXValue As Collection

        strPOJoinON = ""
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
        colXValue = MISReportFx.GetXValue(Val(strXValueIdx(0)), Val(strXValueIdx(1)), Val(strXValueIdx(2)), 0)
        strXCaption(0) = Trim(colXValue.Item("XValueCaption"))
        strXValue(0) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(0) = Trim(colXValue.Item("XValueID"))
        strXValueSeq(0) = Trim(colXValue.Item("XValueSeq"))
        strPOJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(0) = MISReportFx.GetXValueMapping(Val(strXValueIdx(0)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 2 ----------------------------------------------
        colXValue = MISReportFx.GetXValue(Val(strXValueIdx(1)), Val(strXValueIdx(0)), Val(strXValueIdx(2)), 1)
        strXCaption(1) = Trim(colXValue.Item("XValueCaption"))
        strXValue(1) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(1) = Trim(colXValue.Item("XValueID"))
        strXValueSeq(1) = Trim(colXValue.Item("XValueSeq"))
        strPOJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(1) = MISReportFx.GetXValueMapping(Val(strXValueIdx(1)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 3 ----------------------------------------------
        colXValue = MISReportFx.GetXValue(Val(strXValueIdx(2)), Val(strXValueIdx(0)), Val(strXValueIdx(1)), 2)
        strXCaption(2) = Trim(colXValue.Item("XValueCaption"))
        strXValue(2) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(2) = Trim(colXValue.Item("XValueID"))
        strXValueSeq(2) = Trim(colXValue.Item("XValueSeq"))
        strPOJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(2) = MISReportFx.GetXValueMapping(Val(strXValueIdx(2)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 4 ----------------------------------------------
        colXValue = MISReportFx.GetXValue(Val(strXValueIdx(3)), Val(strXValueIdx(0)), Val(strXValueIdx(1)), 3)
        strXCaption(3) = Trim(colXValue.Item("XValueCaption"))
        strXValue(3) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(3) = Trim(colXValue.Item("XValueID"))
        strXValueSeq(3) = Trim(colXValue.Item("XValueSeq"))
        strPOJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(3) = MISReportFx.GetXValueMapping(Val(strXValueIdx(3)))
        ' ------------------------------------------------------------------


        ' -- Make Row Data String ------------------------------------------
        strRowDataString = ""
        If Val(strXValueIdx(0)) > 0 Then strRowDataString &= "__" & strXValueIdx(0) & "__"
        If Val(strXValueIdx(1)) > 0 Then strRowDataString &= "__" & strXValueIdx(1) & "__"
        If Val(strXValueIdx(2)) > 0 Then strRowDataString &= "__" & strXValueIdx(2) & "__"
        If Val(strXValueIdx(3)) > 0 Then strRowDataString &= "__" & strXValueIdx(3) & "__"
        ' ------------------------------------------------------------------

        Return strPOJoinON
    End Function
#End Region
End Class
