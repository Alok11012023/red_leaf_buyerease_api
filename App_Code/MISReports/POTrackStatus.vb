Imports Microsoft.VisualBasic

Public Class POTrackStatus
    Private MISReportFx As MISReports
    Private ds As DataSet
    Private dtTemp, dtCol As DataTable

    Private arrParamString(), arrParamText(), arrMoreParamInfo(), strXCaption(2), strXValue(2), strXValueIDs(2), strXValueIdx(2), strXValueSelIdx(2), strRowDataString As String
    Private strJoinON, strYValueDivisor, strAddOnWhere, strSpecialSelCriteria, strColumnCaptionForValue, strRepCurrSymbol, strValueFormat, strValue, strValue1 As String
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
        GeneratePOTrackStatusReport()
        ' ---------------------------------------------------------------

    End Sub
#Region " Format Report - PO Track Status "
    Private Sub GeneratePOTrackStatusReport()
        ' -- Format Report ----------------------------------------------
        Dim i, j, k, intT1Count, intT2Count, intGroup3Count, intResult As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strAnchorDetail, strGroupString, strColumnHeading, strValue As String
        Dim dblTotal(), dblT1Total(), dblT2Total(), dblGTotal(), dblT0Total, dblVal As Double
        Dim blnGroup1Printed, blnGroup2Printed As Boolean
        Dim drCol() As DataRow
        Dim dtSome1, dtSome2 As Date


        '--- Make Column Heading ---------------------------------------
        strColumnHeading = "" : strValue = ""
        If Trim(strXCaption(0)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(2))
        '------------------------------------------------------------------
        MISReportFx.PutValue(MISReportFx.OpenMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
      
        '---------Row 1-------------------------
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' width='40%' rowspan='2' align='center' valign='middle' class='silver BorderLeftSilver BorderTopSilver BorderRightWhite questions Bold'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, strColumnHeading & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='60%' colspan='" & (dtCol.Rows.Count + 1) & "' align='center' valign='middle' class='silver BorderTopSilver BorderRightSilver questions Bold'>" & strColumnCaptionForValue & "</td>")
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
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='middle' class='silver BorderTopWhite " & IIf(i = dtCol.Rows.Count, "BorderRightSilver", "BorderRightWhite") & " questext2 Bold'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, strValue & "</td>")
        Next
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 AndAlso InStr("--6--8--", Val(MISReportFx.OpenMode)) < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='" & (dtCol.Rows.Count + 4) & "' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------

        i = 0 : j = 0 : ReDim dblGTotal(dtCol.Rows.Count - 1)
        ReDim dblGTotal(dtCol.Rows.Count - 1)
        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : blnGroup1Printed = False
            intT1Count = 0 : ReDim dblT1Total(dtCol.Rows.Count - 1)

            Do While i < dtTemp.Rows.Count AndAlso Trim(strGroupID1) = Trim(dtTemp.Rows(i).Item("GroupID1"))             ' Group 2 Loop
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : blnGroup2Printed = False
                intT2Count = 0 : ReDim dblT2Total(dtCol.Rows.Count - 1)
                intGroup3Count = dtTemp.Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ").Length

                While i < dtTemp.Rows.Count AndAlso Trim(strGroupID1) = Trim(dtTemp.Rows(i).Item("GroupID1")) AndAlso Trim(strGroupID2) = Trim(dtTemp.Rows(i).Item("GroupID2"))   ' Detail Loop
                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))
                    ' ---- Get Values into Variables ------------------------------------------
                    dblT0Total = 0 : ReDim dblTotal(dtCol.Rows.Count - 1)

                    For k = 0 To dtCol.Rows.Count - 1
                        drCol = dtTemp.Select("GroupID1 = '" & strGroupID1 & "' " _
                            & " And GroupID2 = '" & strGroupID2 & "' " _
                            & " And GroupID3 = '" & strGroupID3 & "' " _
                            & " And YDateStart = '" & dtCol.Rows(k).Item("YDateStart") & "' " _
                            & " And YDateEnd = '" & dtCol.Rows(k).Item("YDateEnd") & "' ")

                        If drCol.Length > 0 Then
                            dblTotal(k) = drCol(0).Item("PendingActivities")
                            dblT2Total(k) += dblTotal(k)
                            dblT1Total(k) += dblTotal(k)
                            dblGTotal(k) += dblTotal(k)
                        End If
                    Next
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 1 -----------------------------------------------
                    If Trim(strGroupID1) <> "" And Not blnGroup1Printed Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver questions Bold'>" & Trim(strGroupName1) & "</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' colspan='" & dtCol.Rows.Count + 1 & "'  class='BorderRightSilver BorderTopSilver questions Bold'>&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        blnGroup1Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 2 -----------------------------------------------
                    If Trim(strGroupID2) <> "" And Not blnGroup2Printed And intGroup3Count > 1 Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' align='left' valign='top' class='BorderRight " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>" & Trim(strGroupName2) & "</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' colspan='" & dtCol.Rows.Count + 1 & "' class='BorderRightSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;</td>")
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
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions '>&nbsp;" & strAnchorDetail & "" & IIf(dblTotal(k) > 0, Format(dblTotal(k), strValueFormat), "") & "</a></td>")
                        dblT0Total += dblTotal(k)
                    Next
                    strAnchorDetail = GetAnchorString(strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRightSilver questions'>&nbsp;" & strAnchorDetail & "" & IIf(dblT0Total > 0, Format(dblT0Total, strValueFormat), "") & "</a></td>")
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
                ' ---- Print Group 2 Footer - Totals --------------------------------------
                If Trim(strGroupName2) <> "" And intT2Count > 1 Then
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2)
                    strAnchorDetail = GetAnchorString(strGroupString, intReportLevel > 2)

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchorDetail & "Sub Total</a>&nbsp;</td>")

                    dblT0Total = 0
                    For k = 0 To dtCol.Rows.Count - 1
                        strValue = "2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart"), MISReportFx.DateFormat) _
                           & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd"), MISReportFx.DateFormat) _
                           & "|" & strGroupString
                        strAnchorDetail = GetAnchorString(strValue)
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & strAnchorDetail & IIf(dblT2Total(k) > 0, Format(dblT2Total(k), strValueFormat), "") & "</a></td>")
                        dblT0Total += dblT2Total(k)
                    Next
                    strAnchorDetail = GetAnchorString(strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRightSilver questions Bold'>&nbsp;" & strAnchorDetail & IIf(dblT0Total > 0, Format(dblT0Total, strValueFormat), "") & "</a></td>")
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
                dblT0Total = 0
                For k = 0 To dtCol.Rows.Count - 1
                    strValue = "2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart"), MISReportFx.DateFormat) _
                        & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd"), MISReportFx.DateFormat) _
                        & "|" & strGroupString
                    strAnchorDetail = GetAnchorString(strValue)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & strAnchorDetail & IIf(dblT1Total(k) > 0, Format(dblT1Total(k), strValueFormat), "") & "</a></td>")
                    dblT0Total += dblT1Total(k)
                Next
                strAnchorDetail = GetAnchorString(strGroupString)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRightSilver questions Bold'>&nbsp;" & strAnchorDetail & IIf(dblT0Total > 0, Format(dblT0Total, strValueFormat), "") & "</a></td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            End If
            ' -------------------------------------------------------------------------
        End While       ' Group Loop

        ' ---- Print Summary - Grand Totals ---------------------------------------
        strAnchorDetail = GetAnchorString("", intReportLevel > 2)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' width='40%' align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & strAnchorDetail & "Grand Total</a>&nbsp;</td>")
        dblT0Total = 0
        For k = 0 To dtCol.Rows.Count - 1
            strValue = "2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart"), MISReportFx.DateFormat) _
                 & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd"), MISReportFx.DateFormat)
            strAnchorDetail = GetAnchorString(strValue, intReportLevel > 2)
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>&nbsp;" & strAnchorDetail & IIf(dblGTotal(k) > 0, Format(dblGTotal(k), strValueFormat), "") & "<a/></td>")
            dblT0Total += dblGTotal(k)
        Next
        strAnchorDetail = GetAnchorString("")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>&nbsp;" & strAnchorDetail & IIf(dblT0Total > 0, Format(dblT0Total, strValueFormat), "") & "</a></td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr></table><br/><br/><br/>")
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

        '---- Make String for Qualtiy Calander ------------------------------------
        If Detail Then
            ReplaceStringValue &= "0~017|23~0|24~30|25~" & Val(arrParamString(23)) & "|26~95|33~|34~|35~"
        End If
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        If Detail Then
            strAnchorString = "<a class='questions' href='javascript:CallForm(" & Chr(34) & "REP" & Chr(34) & ", " _
               & Chr(34) & "017" & Chr(34) & ", " _
               & Chr(34) & "401092000" & Chr(34) & ", " _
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
    Private Function GeneratePOTrackQuery() As String
        Dim strQry, strYValue, strWhere, strView As String
        strYValue = "" : strWhere = ""

        ' =================== Where Clause ========================================================================
        ' --  Date Range --------------------------------------------------
        strWhere &= " And POTnA.EstimatedDt >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
            " And DateAdd(d, -1, POTnA.EstimatedDt) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
        ' -----------------------------------------------------------------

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
        ' =========================================================================================================

        ' Column Value
        strValue = "" : strValue1 = ""
        ' "Monthly~1|Quarterly~2|Yearly~11|Weekly~3"
        If Val(arrParamString(24)) = 1 Then                     ' Monthly
            strColumnCaptionForValue = "Month"
        ElseIf Val(arrParamString(24)) = 2 Then                 ' Quaterly
            strColumnCaptionForValue &= "For the Quarter"
        ElseIf Val(arrParamString(24)) = 3 Then                 ' Weekly
            strColumnCaptionForValue = "Week"
        Else                                                    ' Yearly
            strColumnCaptionForValue = "Year"
        End If

        ' =================== Build View ==========================================================================
        strView = " SELECT " & _
            " " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, " & _
            "  POItemHdr.ItemID, POHdr.pRowID As PoHdrRowID, POTnA.pRowID As TnARowID, "

        strYValue = "[dbo].[CalculateFlexiDate](" & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & ", " & _
            " POTnA.EstimatedDt, " & Val(arrParamString(24)) & ", ##TYPE##)"

        strView &= " " & Replace(strYValue, "##TYPE##", "1") & " As YDateStart, " & Replace(strYValue, "##TYPE##", "2") & " As YDateEnd " & _
            " FROM POTnA " & _
            " INNER JOIN GenMst gdAct on gdAct.pGenRowID = POTnA.ActivityID " & _
            " INNER JOIN POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
            " INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
            " INNER JOIN POHdr on POHdr.pRowID = POItemHdr.POID " & _
            " INNER JOIN GenMst gdSeason on gdSeason.pGenRowID = POHdr.SeasonID " & _
            " INNER JOIN SubTeamHeader sh on sh.pRowID = POHdr.MRTeam " & _
            " INNER JOIN TeamHdr th on th.pRowID = POHdr.TeamID  " & _
            " " & strJoinON & " " & _
            " WHERE CONVERT(int, POHdr.[Status]) = 0 " & _
            " AND POTnA.ActualDt IS NULL " & _
            " " & strWhere & " " & strAddOnWhere & " "
        ' =========================================================================================================

        ' =================== Compress Data =======================================================================
        strQry = " SELECT tbl.GroupID1, tbl.GroupName1, tbl.GroupID2, tbl.GroupName2, tbl.GroupID3, tbl.GroupName3, tbl.YDateStart, tbl.YDateEnd, " & _
            " COUNT(Distinct tbl.ItemID) As ItemCount, COUNT(Distinct tbl.PoHdrRowID) As POCount, Count(tbl.TnARowID) As PendingActivities " & _
            " FROM (" & strView & ") tbl " & _
            " GROUP BY tbl.GroupID1, tbl.GroupName1, tbl.GroupID2, tbl.GroupName2, tbl.GroupID3, tbl.GroupName3, tbl.YDateStart, tbl.YDateEnd " & _
            " ORDER BY tbl.GroupName1, tbl.GroupName2, tbl.GroupName3  "
        ' =========================================================================================================

        ' =================== Build Column Queries ================================================================
        strQry &= "    " & Chr(253) & "       " & _
            " SELECT tbl.YDateStart, tbl.YDateEnd " & _
            " FROM ( " & strView & " ) tbl " & _
            " GROUP BY tbl.YDateStart, tbl.YDateEnd " & _
            " ORDER BY YDateStart, YDateEnd "
        ' =========================================================================================================
        Return strQry
    End Function
    Private Function GetAdditionalCriteria() As String
        Dim strSelQry As String

        strSelQry = ""
        ' -- Order Type ---------------------------------------------------
        If Val(arrParamString(23)) > 0 Then
            strSelQry &= " and POHdr.OrderType = " & (Val(arrParamString(23)) - 1) & " "
        End If
        ' -- End - Order Type ---------------------------------------------

        ' -- Selection Criteria --------------------------------------------
        ' Customer; Vendor; Buyer; Department; Customer Country
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CustomerID", arrParamString(81))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.VendorID", arrParamString(82))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.BuyerID", arrParamString(83))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.DeptID", arrParamString(84))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(85), "POHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.CustomerID And aAddr.AddrType = '01' ##WHERE##)")

        ' Vendor Zone
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.ZoneID", arrParamString(86), "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE##)")

        ' Team; MR; QR; LR; QPA
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.TeamID", arrParamString(87))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MRTeam", arrParamString(88))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.QRID", arrParamString(89))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.LRID", arrParamString(90))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.QPAID", arrParamString(91))

        ' Product Category
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.chrVal1", arrParamString(92), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
            " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Product Sub-Category
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.pGenRowID", arrParamString(93), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
            " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Product
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ProdID", arrParamString(94), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")


        ' Season
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("Hdr.SeasonID", arrParamString(95), "iHdr.pRowID in ( " & _
                    " Select iDtl.InvHdrID from POhdr hdr " & _
                    " Inner Join POItemHdr itemHdr on ItemHdr.POID=hdr.prowID " & _
                    " Inner Join InvoicePOdtl iDtl on iDtl.PoItemHdrID=ItemHdr.pRowID " & _
                    " where idtl.InvHdrID= Ihdr.pRowID  ##WHERE##)")

        ' Base Material Category
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join vwItemMstMaterials ItmMat on ItmMat.ItemID = POItemDtl.ItemID " & _
            " Inner Join MaterialMst mm On mm.pRowID = ItmMat.MaterialID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("mm.CategoryID", arrParamString(96), strValue)

        ' Base Material
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join vwItemMstMaterials ItmMat on ItmMat.ItemID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItmMat.MaterialID", arrParamString(97), strValue)

        ' PO Level
        If Trim(arrParamString(98)) <> "" Then
            strSelQry &= " And POHdr.POLevelID = '" & Trim(arrParamString(98)) & "' "
        End If

        ' Activity
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POTnA.ActivityID", arrParamString(99))

        ' Responsiblity
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POTnA.recUser", arrParamString(100))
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
        colXValue = MISReportFx.GetXValue(Val(strXValueIdx(0)), Val(strXValueIdx(1)), Val(strXValueIdx(2)), 0)
        strXCaption(0) = Trim(colXValue.Item("XValueCaption"))
        strXValue(0) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(0) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(0) = MISReportFx.GetXValueMapping(Val(strXValueIdx(0)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 2 ----------------------------------------------
        colXValue = MISReportFx.GetXValue(Val(strXValueIdx(1)), Val(strXValueIdx(0)), Val(strXValueIdx(2)), 1)
        strXCaption(1) = Trim(colXValue.Item("XValueCaption"))
        strXValue(1) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(1) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(1) = MISReportFx.GetXValueMapping(Val(strXValueIdx(1)))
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
#End Region


End Class
