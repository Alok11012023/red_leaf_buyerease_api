Imports Microsoft.VisualBasic
Imports System.Web.mail
Imports System.Web
Imports System.Web.Configuration

Public Class SamplePeriodicComparison
    Private MISReportFx As MISReports
    Private ds As DataSet
    Private dtTemp, dtCol As DataTable

    Private arrParamString(), arrParamText(), arrMoreParamInfo(), strXCaption(2), strXValue(2), strXValueIDs(2), strXValueIdx(2), strXValueSelIdx(2), strRowDataString As String
    Private strJoinON, strYValueDivisor, strAddOnWhere, strSpecialSelCriteria, strColumnCaptionForValue, strRepCurrSymbol, strValueFormat As String
    Private intBusinessTarget, intReportLevel As Int16
    Private dtDate1, dtDate2 As Date
    Private blnPrintDetail As Boolean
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
        strQry = GenerateSamplePeriodicComparisonQuery()
        ' ---------------------------------------------------------------

        ' -- Execute Query ----------------------------------------------
        Try
            ds = MISReportFx.CommonFxn.GetData(strQry)
            dtTemp = ds.Tables(0)
            dtCol = ds.Tables(1)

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
        GenerateSamplePeriodicComparisonReport(MISReportFx.OpenMode)
        ' ---------------------------------------------------------------

        ' -- Build Selection Criteria String -------------------------------
        strValue = BuildSelectionCriteriaMIS()
        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        ' ------------------------------------------------------------------

    End Sub

#Region " Format Report - Sampling Periodic Comparison "
    Private Sub GenerateSamplePeriodicComparisonReport(ByVal intMode As Integer)
        Dim i, j, k, intT1Count, intT2Count, intGroup3Count As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strValue, strAnchor, strGroupString As String
        Dim dblCost(), dblT2Cost(), dblT1Cost(), dblGCost(), dblT0Cost As Double
        Dim blnGroup1Printed, blnGroup2Printed As Boolean
        Dim drCol() As DataRow


        FormatReportColumn021(intMode)

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 And InStr("--6--8--", Val(intMode)) < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='7' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------

        i = 0 : j = 0 : ReDim dblGCost(dtCol.Rows.Count - 1)
        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : blnGroup1Printed = False
            intT1Count = 0 : ReDim dblT1Cost(dtCol.Rows.Count - 1)

            Do While i < dtTemp.Rows.Count             ' Group 2 Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit Do
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : blnGroup2Printed = False
                intT2Count = 0 : ReDim dblT2Cost(dtCol.Rows.Count - 1)
                intGroup3Count = dtTemp.Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ").Length

                While i < dtTemp.Rows.Count     ' Detail Loop
                    If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Then Exit While
                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))

                    ' ---- Get Values into Variables ------------------------------------------
                    dblT0Cost = 0 : ReDim dblCost(dtCol.Rows.Count - 1)
                    For k = 0 To dtCol.Rows.Count - 1
                        drCol = dtTemp.Select(" GroupID1 = '" & strGroupID1 & "' " _
                            & " And GroupID2 = '" & strGroupID2 & "' " _
                            & " And GroupID3 = '" & strGroupID3 & "' " _
                            & " And YValue = " & dtCol.Rows(k).Item("YValue") & " ")
                        If drCol.Length > 0 Then
                            dblCost(k) = drCol(0).Item("YValue1")
                            dblT2Cost(k) += drCol(0).Item("YValue1")
                            dblT1Cost(k) += drCol(0).Item("YValue1")
                            dblGCost(k) += drCol(0).Item("YValue1")
                            dblT0Cost += drCol(0).Item("YValue1")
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
                            strValue &= vbTab & Format(dblCost(k), strValueFormat)
                        Next
                        strValue &= vbTab & Format(dblT0Cost, strValueFormat)
                        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
                    Else
                        strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3)
                        strAnchor = GetAnchorString021Detail(strGroupString, intReportLevel > 2)

                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                        If intGroup3Count > 1 Then
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questions'>" & strAnchor & IIf(Trim(dtTemp.Rows(i).Item("GroupID3")) = "", Trim(dtTemp.Rows(i).Item("GroupName2")), Trim(dtTemp.Rows(i).Item("GroupName3"))) & "</a>&nbsp;</td>")
                        Else
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='38%' align='left' valign='top' class='" & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor _
                                & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName2"))) _
                                & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "" Or Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", " - ") _
                                & IIf(Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName3"))) _
                                & "</a>&nbsp;</td>")
                        End If

                        For k = 0 To dtCol.Rows.Count - 1
                            strValue = "2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("fDate"), MISReportFx.DateFormat) _
                                 & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("lDate"), MISReportFx.DateFormat) _
                                 & "|" & strGroupString
                            strAnchor = GetAnchorString021Detail(strValue)
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>&nbsp;" & strAnchor & "" & IIf(dblCost(k) > 0, Format(dblCost(k), strValueFormat), "") & "</a></td>")
                        Next
                        strAnchor = GetAnchorString021Detail(strGroupString)
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRightSilver questions'>&nbsp;" & strAnchor & "" & IIf(dblT0Cost > 0, Format(dblT0Cost, strValueFormat), "") & "</a></td>")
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
                dblT0Cost = 0
                If Trim(strGroupName2) <> "" And intT2Count > 1 Then
                    If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                        strValue = vbTab & vbTab & "Sub Total"
                        For k = 0 To dtCol.Rows.Count - 1
                            strValue &= vbTab & Format(dblT2Cost(k), strValueFormat)
                            dblT0Cost += dblT2Cost(k)
                        Next
                        strValue &= vbTab & Format(dblT0Cost, strValueFormat)
                        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
                    Else
                        strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2)
                        strAnchor = GetAnchorString021Detail(strGroupString, intReportLevel > 2)

                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & "Sub Total</a>&nbsp;</td>")

                        For k = 0 To dtCol.Rows.Count - 1
                            strValue = "2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("fDate"), MISReportFx.DateFormat) _
                                & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("lDate"), MISReportFx.DateFormat) _
                                & "|" & strGroupString
                            strAnchor = GetAnchorString021Detail(strValue)
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & strAnchor & IIf(dblT2Cost(k) > 0, Format(dblT2Cost(k), strValueFormat), "") & "</a></td>")
                            dblT0Cost += dblT2Cost(k)
                        Next
                        strAnchor = GetAnchorString021Detail(strGroupString)
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRightSilver questions Bold'>&nbsp;" & strAnchor & IIf(dblT0Cost > 0, Format(dblT0Cost, strValueFormat), "") & "</a></td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                    End If
                End If
                intT1Count += 1
                ' -------------------------------------------------------------------------
            Loop       ' Group Loop
            ' ---- Print Group 1 Footer - Totals --------------------------------------
            dblT0Cost = 0
            If Trim(strGroupName1) <> "" And intT1Count > 1 Then
                If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
                    strValue = vbTab & vbTab & "Total"
                    For k = 0 To dtCol.Rows.Count - 1
                        strValue &= vbTab & Format(dblT1Cost(k), strValueFormat)
                        dblT0Cost += dblT1Cost(k)
                    Next
                    strValue &= vbTab & Format(dblT0Cost, strValueFormat)
                    MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
                Else
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1)
                    strAnchor = GetAnchorString021Detail(strGroupString, intReportLevel > 2)

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='38%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & "Total</a>&nbsp;</td>")

                    For k = 0 To dtCol.Rows.Count - 1
                        strValue = "2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("fDate"), MISReportFx.DateFormat) _
                            & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("lDate"), MISReportFx.DateFormat) _
                            & "|" & strGroupString
                        strAnchor = GetAnchorString021Detail(strValue)
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & strAnchor & IIf(dblT1Cost(k) > 0, Format(dblT1Cost(k), strValueFormat), "") & "</a></td>")
                        dblT0Cost += dblT1Cost(k)
                    Next
                    strAnchor = GetAnchorString021Detail(strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRightSilver questions Bold'>&nbsp;" & strAnchor & IIf(dblT0Cost > 0, Format(dblT0Cost, strValueFormat), "") & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                End If
            End If
            ' -------------------------------------------------------------------------
        End While       ' Group Loop

        ' ---- Print Summary - Grand Totals ---------------------------------------
        dblT0Cost = 0
        If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
            strValue = vbTab & vbTab & "Grand Total"
            For k = 0 To dtCol.Rows.Count - 1
                strValue &= vbTab & Format(dblGCost(k), strValueFormat)
                dblT0Cost += dblGCost(k)
            Next
            strValue &= vbTab & Format(dblT0Cost, strValueFormat)
            MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        Else
            strAnchor = GetAnchorString021Detail("", intReportLevel > 2)
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' width='40%' align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & strAnchor & "Grand Total</a>&nbsp;</td>")
            For k = 0 To dtCol.Rows.Count - 1
                strValue = "2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("fDate"), MISReportFx.DateFormat) _
                    & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("lDate"), MISReportFx.DateFormat)
                strAnchor = GetAnchorString021Detail(strValue)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>&nbsp;" & strAnchor & IIf(dblGCost(k) > 0, Format(dblGCost(k), strValueFormat), "") & "<a/></td>")
                dblT0Cost += dblGCost(k)
            Next
            strAnchor = GetAnchorString021Detail("")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>&nbsp;" & strAnchor & IIf(dblT0Cost > 0, Format(dblT0Cost, strValueFormat), "") & "</a></td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr></table><br /><br /><br />")
        End If
        ' -------------------------------------------------------------------------

    End Sub
    Public Sub FormatReportColumn021(ByVal intMode As Integer)
        Dim intCol As Integer
        Dim strValue, strColumnHeading As String
        strColumnHeading = "" : strValue = ""
        If Trim(strXCaption(0)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(2))

        Select Case Val(arrParamString(21))
            Case 2                 ' Open Only
                strValue &= "Pending Samples "
            Case 3                  ' Milestone
                strValue &= "Milestone " & Trim(MISReportFx.FrontObject.RetrieveInfo("GenMst", "pGenRowID = '" & Trim(arrParamString(26)) & "'", "MainDescr")) & " Achieved "
            Case 4                  ' Rejected
                strValue &= "Sample Rejected "
            Case Else               ' All
                strValue &= "Samples Received "
        End Select

        If InStr("--6--8--", Val(intMode)) > 0 Then
            strValue = strValue & " for " & strColumnHeading & vbTab & vbTab
            For intCol = 0 To dtCol.Rows.Count
                If intCol < dtCol.Rows.Count Then
                    strValue &= vbTab & dtCol.Rows(intCol).Item("yCaption")
                Else
                    strValue &= vbTab & "Total"
                End If
            Next
            MISReportFx.PutValue(intMode, strValue)
        Else
            MISReportFx.PutValue(intMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
            MISReportFx.PutValue(intMode, "<tr>")
            MISReportFx.PutValue(intMode, "<td colspan='3' width='40%' align=center valign=middle class='silver BorderLeftSilver BorderTopSilver BorderRightWhite questions Bold'>")
            MISReportFx.PutValue(intMode, "<big>" & strValue & "</big></td>")
            MISReportFx.PutValue(intMode, "<td width='60%' colspan='" & Format(dtCol.Rows.Count + 1, "0") & "' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>" & strColumnCaptionForValue & "</td>")
            MISReportFx.PutValue(intMode, "</tr>")

            MISReportFx.PutValue(intMode, "<tr>")
            MISReportFx.PutValue(intMode, "<td colspan='3' width='40%' align=center valign=middle class='silver BorderLeftSilver BorderRightWhite questions Bold'>")
            MISReportFx.PutValue(intMode, "" & strColumnHeading & "</td>")
            For intCol = 0 To dtCol.Rows.Count
                MISReportFx.PutValue(intMode, "<td align=center valign=middle class='silver BorderTopWhite " & IIf(intCol = dtCol.Rows.Count, "BorderRightSilver", "BorderRightWhite") & " questions Bold'>")
                If intCol < dtCol.Rows.Count Then
                    MISReportFx.PutValue(intMode, dtCol.Rows(intCol).Item("yCaption"))
                Else
                    MISReportFx.PutValue(intMode, "Total")
                End If
                MISReportFx.PutValue(intMode, "</td>")
            Next
        End If
    End Sub
    Private Function GetAnchorString021Detail(ByVal ReplaceStringValue As String, Optional ByVal Detail As Boolean = True)
        Dim strAnchorString, strDrillParamInfo, strDrillParamText, strDrillFullText, strStatus As String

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
        If Detail Then
            ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") & "0~016|26~|61~1|62~0"
            Select Case Val(arrParamString(21))
                Case 2                  ' Open Only
                    ReplaceStringValue &= "|25~0"
                Case 3                  ' Milestone Achieved
                    ReplaceStringValue &= "|25~0|27~" & Trim(arrParamString(26)) & ""
                Case 4                  ' Rejected
                    ReplaceStringValue &= "|25~50"
                Case Else               ' All
                    ReplaceStringValue &= "|25~9"
            End Select
        Else
            ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") & "38~" & IIf(Detail, 7, 0)
        End If
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)
        ' -------------------------------------------------------------------------


        ' ---- Initialize Values for Drill ----------------------------------------
        If Not Detail Then
            strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & IIf(Detail, "7", "0") & Chr(34) & ", " _
                 & Chr(34) & "MIS021" & Chr(34) & ", " _
                 & Chr(34) & "402021000" & Chr(34) & ", " _
                 & Chr(34) & Replace(Replace(strDrillParamInfo, "#", "%23"), "&", "%26") & Chr(34) & ", " _
                 & Chr(34) & Replace(Replace(strDrillParamText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
                 & Chr(34) & Replace(Replace(strDrillFullText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
                 & Chr(34) & Replace(Replace(strRowDataString, "#", "%23"), "&", "%26") & Chr(34) & ")'>"
        Else
            strAnchorString = "<a class='questions' href='javascript:CallForm(" & Chr(34) & "REP" & Chr(34) & ", " _
               & Chr(34) & "016" & Chr(34) & ", " _
               & Chr(34) & "401036000" & Chr(34) & ", " _
               & Chr(34) & Replace(Replace(strDrillParamInfo, "#", "%23"), "&", "%26") & Chr(34) & ", " _
               & Chr(34) & Replace(Replace(strDrillParamText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
               & Chr(34) & Replace(Replace(strDrillFullText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
               & Chr(34) & "" & Chr(34) & ", " & Chr(34) & "1" & Chr(34) & ")'>"
        End If
        ' -------------------------------------------------------------------------

        Return strAnchorString
    End Function

#End Region

#Region " Build Query "
    Public Function GenerateSamplePeriodicComparisonQuery() As String
        Dim strQuery, strView, strYValue, strDateField, strWhere, strValue, strValue1 As String

        strRepCurrSymbol = "" : strYValue = "" : strDateField = "" : strWhere = "" : strValue = "" : strValue1 = "" : strColumnCaptionForValue = ""

        ' --  Where Clause -------------------------------------------------
        ' -- Period -------------------------------------------------------
        strDateField = ""
        Select Case Val(arrParamString(24))
            Case 1, 2, 3, 4, 5         ' 1 - Request Date; 2 - Original Request Date ; 3 - Required By Date ; 4 - Vendor's Target Date ; 5 - T & A End Date
                strDateField = IIf(Val(arrParamString(24)) = 1, "SR.RqstDt", IIf(Val(arrParamString(24)) = 2, "SR.RecvdDt", IIf(Val(arrParamString(24)) = 3, "SR.ReqdDt", IIf(Val(arrParamString(24)) = 4, "SR.VendorTargetDt", "SR.TnAEndDt"))))
                strWhere &= " And " & strDateField & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    " And DateAdd(d, -1, " & strDateField & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Period --------------------------------------------------

        ' -- Report Type --------------------------------------------------
        If Val(arrParamString(21)) = 2 Then                     ' Pending Samples
            strWhere &= " And Convert(int,SR.Status) = 0 "
        ElseIf Val(arrParamString(21)) = 3 Then                 ' Activity Done
            strWhere &= " And Convert(int,SR.Status) = 0 And sm.SRID is not null "
            strJoinON &= " Left Join (SELECT Distinct SmplTnA.SRID FROM SmplTnA " & _
                " Where SmplTnA.ActivityID = '" & Trim(arrParamString(26)) & "'  " & _
                "       And SmplTnA.ActualDt IS NOT NULL) sm on sm.SRID = SR.pRowID    "
        ElseIf Val(arrParamString(21)) = 4 Then                 ' Samples Rejected
            strWhere &= " And Convert(int,SR.Status) = 50 "
        Else                                                    ' Samples Received
        End If
        ' ------------------------------------------------------------------

        ' -- If Cell Data is Value -----------------------------------------
        If Val(arrParamString(30)) < 10 Then
            strValueFormat = "##,##0.00"
            If Val(arrParamString(30)) = 2 Then
                strRepCurrSymbol = Trim(MISReportFx.CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name))
            Else
                strRepCurrSymbol = Trim(MISReportFx.CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name))
            End If
            strColumnCaptionForValue &= "Value in " & strRepCurrSymbol
            ' -- Precision -----------------------------------------------------
            strYValueDivisor = " " & IIf(Val(arrParamString(30)) = 2, "ISNULL(gdCurr.ConvINR,1)", "ISNULL(gdCurr.ConvUS,1)")
            ' ------------------------------------------------------------------

            ' -- Currency Conversion -------------------------------------------
            strJoinON &= " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(SR.CurrencyID,'') " & _
                " 	And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
                " 			Where gdCurr1.GenRowID = gdCurr.GenRowID " & _
                "               And " & IIf(Val(arrParamString(30)) = 2, "gdCurr.ConvINR", "gdCurr.ConvUS") & " > 0 " & _
                "               And gdCurr1.ConvDate <= " & strDateField & " " & _
                "           Order by ConvDate Desc) "
            ' ------------------------------------------------------------------
            strYValue = "(" & " SR.SmplCost " & "*" & strYValueDivisor & ")"
        Else
            strValueFormat = "##,##0"
            strColumnCaptionForValue &= "Count"
            strYValue = " 1 "
        End If
        ' ------------------------------------------------------------------

        ' -- Build Query ---------------------------------------------------
        strView = " Select "
        strView &= " " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, "

        ' Column Value
        strValue = "" : strValue1 = ""
        If Val(arrParamString(25)) > 10 Then      ' Yearly
            strValue = "DatePart(yy, " & strDateField & ")" : strValue1 = "STR(DatePart(yy, " & strDateField & "),4)"
            strColumnCaptionForValue &= " for the Year"
        Else
            If Val(arrParamString(25)) = 2 Then           ' Quarterly
                strValue = " (DatePart(yy, " & strDateField & ") * 100) + DatePart(qq, " & strDateField & ") "
                strValue1 = " STR(DatePart(qq, " & strDateField & "),1) +'/'+ STR(DatePart(yy, " & strDateField & "),4)"
                strColumnCaptionForValue &= " for the Quarter"
            ElseIf Val(arrParamString(25)) = 3 Then       ' Weekly
                strValue = " (DatePart(yy, " & strDateField & ") * 100) + DatePart(wk, " & strDateField & ") "
                strValue1 = " STR(DatePart(wk, " & strDateField & "),2) +'/'+ STR(DatePart(yy, " & strDateField & "),4)"
                strColumnCaptionForValue &= " for the Week"
            Else                                        ' Monthly
                strValue = " (DatePart(yy, " & strDateField & ") * 100) + DatePart(mm, " & strDateField & ") "
                strValue1 = "Convert(varchar(3), " & strDateField & ", 109) +' '+ STR(DatePart(yy, " & strDateField & "),4)"
                strColumnCaptionForValue &= " for the Month"
            End If
        End If

        strView &= " (" & strYValue & ") As YValue1," & _
            " " & strValue1 & " As YCaption, " & strValue & " As YValue " & _
            " From SampleRqstHdr SR  " & _
            " Inner Join ItemMst on ItemMst.pRowID = SR.ItemID    " & _
            " " & strJoinON & " " & _
            " Where 1=1 " & strWhere & " " & strAddOnWhere & " " & _
            " And SR.pRowID in (Select Top 1 s1.pRowID From SampleRqstHdr s1 " & _
            "               Where s1.CustomerID = SR.CustomerID And s1.VendorID = SR.VendorID " & _
            "               And s1.ItemID = SR.ItemID And ISNULL(s1.ColorID,'') = ISNULL(SR.ColorID,'') " & _
            "               Order by s1.Status Asc, s1.pRowID Desc ) "
        ' ------------------------------------------------------------------

        ' =================== Build Main Queries ==================================================================
        strQuery = ""

        strQuery &= " Select tbl.GroupID1, tbl.GroupName1, tbl.GroupID2, tbl.GroupName2, tbl.GroupID3, tbl.GroupName3, " & _
            " SUM(tbl.YValue1) As YValue1,"

        strQuery &= " tbl.YCaption, tbl.YValue " & _
            " From ( " & strView & " ) tbl " & _
            " Group by tbl.GroupID1, tbl.GroupName1, tbl.GroupID2, tbl.GroupName2, tbl.GroupID3, tbl.GroupName3, tbl.YCaption, tbl.YValue " & _
            " Order By GroupName1, GroupName2, GroupName3, YValue, YCaption "

        ' =========================================================================================================

        ' =================== Build Column Queries ================================================================
        strQuery &= "           " & Chr(253) & "            " & _
            " Select tl.YCaption, tl.YValue, " & _
            " fDate = Case When tl.FromDate<tl.fDate Then tl.fDate Else tl.FromDate End, " & _
            " lDate = Case When tl.ToDate>tl.lDate Then tl.lDate Else tl.ToDate End " & _
            " From ( Select tbl.YCaption, tbl.YValue, " & _
            "               Convert(datetime, " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & ") As FromDate, " & _
            "               Convert(datetime, " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & ") As ToDate, " & _
            "               dbo.CalculateDate(" & Val(arrParamString(25)) & ", tbl.YValue, 0) As fDate, " & _
            "               dbo.CalculateDate(" & Val(arrParamString(25)) & ", tbl.YValue, 1) As lDate " & _
            "       From ( " & strView & " ) tbl " & _
            "       Group by tbl.YValue, tbl.YCaption ) tl " & _
            " Order By YValue, YCaption "
        ' =========================================================================================================

        Return strQuery
    End Function
    Private Function GetAdditionalCriteria() As String
        Dim strSelQry As String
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
        Dim blnHTML As Boolean

        strValue = ""
        blnHTML = InStr("--6--8--10--", "-" & Format(Val(MISReportFx.OpenMode), "0") & "-") < 1
        strSelCriteria = MISReportFx.SelectionCriteriaFullText

        If Trim(MISReportFx.URepID) <> "" And Trim(MISReportFx.ReportFooter) <> "" Then
            strSelCriteria = MISReportFx.ReportFooter
        End If

        ' --------------------------------------------------------------
        If blnHTML Then
            strSelCriteria = "<p class='question'>" & strSelCriteria & "</p>"
        End If

        Return strSelCriteria
    End Function
#End Region
End Class
