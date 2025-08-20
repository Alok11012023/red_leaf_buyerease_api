Imports Microsoft.VisualBasic
Imports System.Web.Mail
Imports System.Web
Imports System.Web.Configuration

Public Class PurchaseRateComparison
    Private MISReportFx As MISReports
    Public CommonFxn As CommonLayer.Common
    Public FrontObject As BuyerEaseBH.FrontCommon
    Private ds As DataSet
    Private dtTemp, dtCol As DataTable

    Private arrParamString(), arrParamText(), arrMoreParamInfo(), strXCaption(2), strXValue(2), strXValueIDs(2), strXValueIdx(2), strXValueSelIdx(2), strRowDataString As String
    Private strJoinON, strYValueDivisor, strAddOnWhere, strSpecialSelCriteria, strColumnCaptionForValue, strRepCurrSymbol, strValueFormat, strValue As String
    Private intBusinessTarget, intReportLevel As Int16
    Private dtDate1, dtDate2 As Date
    Private blnPrintDetail As Boolean

    Public Sub New(ByVal objMISRep As MISReports)
        MISReportFx = objMISRep
        CommonFxn = objMISRep.CommonFxn
        FrontObject = New BuyerEaseBH.FrontCommon(CommonFxn)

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
        If Val(arrParamString(26)) = 1 Then
            strQry = GeneratePurchaseRateComparisonQueryForFG()
        ElseIf Val(arrParamString(26)) = 2 Then
            strQry = GeneratePurchaseRateComparisonQueryForRM()
        Else
        End If
        ' ---------------------------------------------------------------

        ' -- Execute Query ----------------------------------------------
        Try
            ds = MISReportFx.CommonFxn.GetData(strQry)
            dtTemp = ds.Tables(0)
            dtCol = dtTemp.DefaultView.ToTable(True, "YDateStart", "YDateEnd")
            dtCol.DefaultView.Sort = "YDateStart ASC"
            dtCol = dtCol.DefaultView.ToTable()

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
        GeneratePurchaseRateComparisonReport(MISReportFx.OpenMode)
        ' ---------------------------------------------------------------

        ' -- Build Selection Criteria String -------------------------------
        strValue = BuildSelectionCriteriaMIS()
        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        ' ------------------------------------------------------------------

    End Sub

#Region " Generate/Format Report - Purchase Rate Comparison "

    Public Sub FormatReportColumnMISPurRateComparison(ByVal intMode As Integer)
        Dim intCol As Integer
        Dim strValue, strColumnHeading As String
        Dim dtSome1, dtSome2 As Date

        '--- Make Column Heading ------------------------------------------
        strColumnHeading = "" : strValue = ""
        If Trim(strXCaption(0)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(2))
        strValue = "Purchase Rate Comparison"
        '------------------------------------------------------------------

        MISReportFx.PutValue(intMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td colspan='3' width='40%' align=center valign=middle class='silver BorderLeftSilver BorderTopSilver BorderRightWhite questext2 Bold'>")
        MISReportFx.PutValue(intMode, "<big>" & strValue & "</big></td>")
        MISReportFx.PutValue(intMode, "<td width='60%' colspan='" & Format(dtCol.Rows.Count + 1, "0") & "' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questext2 Bold'>" & strColumnCaptionForValue & "</td>")
        MISReportFx.PutValue(intMode, "</tr>")

        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td colspan='3' width='40%' align=center valign=middle class='silver BorderLeftSilver BorderRightWhite questext2 Bold'>")
        MISReportFx.PutValue(intMode, "" & strColumnHeading & "</td>")
        For intCol = 0 To dtCol.Rows.Count
            If intCol < dtCol.Rows.Count Then
                dtSome1 = CDate(dtCol.Rows(intCol).Item("YDateStart"))
                dtSome2 = CDate(dtCol.Rows(intCol).Item("YDateEnd"))
                If Val(arrParamString(24)) = 3 Then     '' Weekly
                    strValue = dtSome1.ToString("d-MMM") & " to " & dtSome2.ToString("d-MMM")
                Else
                    strValue = dtSome1.ToString("MMM")
                    If dtSome1.Year <> dtSome2.Year Then strValue &= " " & dtSome1.ToString("yyyy")
                    If dtSome1.Month <> dtSome2.Month Then strValue &= " to " & dtSome2.ToString("MMM")
                    strValue &= " " & dtSome2.ToString("yyyy")
                End If
            Else : strValue = "Total"
            End If

            MISReportFx.PutValue(intMode, "<td align=center valign=middle class='silver BorderTopWhite " & IIf(intCol = dtCol.Rows.Count, "BorderRightSilver", "BorderRightWhite") & " questext2 Bold'>")
            MISReportFx.PutValue(intMode, strValue & "</td>")

        Next
        MISReportFx.PutValue(intMode, "</tr>")

    End Sub
    Private Sub GeneratePurchaseRateComparisonReport(ByVal intMode As Integer)
        Dim i, j, k, intT1Count, intT2Count, intGroup3Count As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strValue, strAnchor, strGroupString As String
        Dim dblCommValue(), dblT2CommValue(), dblT1CommValue(), dblGCommValue(), dblT0CommValue As Double
        Dim blnGroup1Printed, blnGroup2Printed As Boolean
        Dim drCol() As DataRow
        '----------------------------------------------------------

        FormatReportColumnMISPurRateComparison(intMode)

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 Then
            MISReportFx.PutValue(intMode, "<tr>")
            MISReportFx.PutValue(intMode, "<td align='Middle' colspan='7' valign='middle' style='font-weight: bold; font-size: x-small; color: black; font-family: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(intMode, "</tr>")
            MISReportFx.PutValue(intMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------

        i = 0 : j = 0 : ReDim dblGCommValue(dtCol.Rows.Count - 1)
        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : blnGroup1Printed = False
            intT1Count = 0 : ReDim dblT1CommValue(dtCol.Rows.Count - 1)

            Do While i < dtTemp.Rows.Count             ' Group 2 Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit Do
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : blnGroup2Printed = False
                intT2Count = 0 : ReDim dblT2CommValue(dtCol.Rows.Count - 1)
                intGroup3Count = dtTemp.Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ").Length

                While i < dtTemp.Rows.Count     ' Detail Loop
                    If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Then Exit While
                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))
                    ' ---- Get Values into Variables ------------------------------------------
                    dblT0CommValue = 0 : ReDim dblCommValue(dtCol.Rows.Count - 1)
                    For k = 0 To dtCol.Rows.Count - 1
                        drCol = dtTemp.Select(" GroupID1 = '" & strGroupID1 & "' " _
                            & " And GroupID2 = '" & strGroupID2 & "' " _
                            & " And GroupID3 = '" & strGroupID3 & "' " _
                            & " And YDateStart = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart")) & "' " _
                            & " And YDateEnd = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd")) & "' ")
                        If drCol.Length > 0 Then
                            dblCommValue(k) = drCol(0).Item("Rate")
                            dblT2CommValue(k) += drCol(0).Item("Rate")
                            dblT1CommValue(k) += drCol(0).Item("Rate")
                            dblGCommValue(k) += drCol(0).Item("Rate")
                            dblT0CommValue += drCol(0).Item("Rate")
                        End If
                    Next
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 1 -----------------------------------------------
                    If Trim(strGroupID1) <> "" And Not blnGroup1Printed Then
                        MISReportFx.PutValue(intMode, "<tr class='yellow'>")
                        MISReportFx.PutValue(intMode, "<td colspan='3' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver questext2 Bold'>" & Trim(strGroupName1) & "</td>")
                        MISReportFx.PutValue(intMode, "<td align='left' colspan='" & dtCol.Rows.Count + 1 & "' valign='top' class='" & IIf(k = dtCol.Rows.Count + 1, "BorderRightSilver", "BorderRight") & " BorderTopSilver questext2 Bold'>&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "</tr>")
                        blnGroup1Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 2 -----------------------------------------------
                    If Trim(strGroupID2) <> "" And Not blnGroup2Printed And intGroup3Count > 1 Then
                        MISReportFx.PutValue(intMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                        MISReportFx.PutValue(intMode, "<td align='left' valign='top' class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td colspan='2' align='left' valign='top' class='BorderRight " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>" & Trim(strGroupName2) & "</td>")
                        MISReportFx.PutValue(intMode, "<td align='left' colspan='" & dtCol.Rows.Count + 1 & "' valign='top' class='" & IIf(k = dtCol.Rows.Count + 1, "BorderRightSilver", "BorderRight") & " " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "</tr>")
                        blnGroup2Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Details ------------------------------------------------------
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3)
                    strAnchor = GetAnchorString(strGroupString, intReportLevel > 2)

                    MISReportFx.PutValue(intMode, "<tr>")
                    If intGroup3Count > 1 Then
                        MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questext2'>" & IIf(Trim(dtTemp.Rows(i).Item("GroupID3")) = "", Trim(dtTemp.Rows(i).Item("GroupName2")), Trim(dtTemp.Rows(i).Item("GroupName3"))) & "</a>&nbsp;</td>")
                    Else
                        MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td colspan='2' width='38%' align='left' valign='top' class='" & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & _
                             IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName2"))) _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "" Or Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", " - ") _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName3"))) _
                            & "</a>&nbsp;</td>")
                    End If

                    For k = 0 To dtCol.Rows.Count - 1
                        strValue = "2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart"), MISReportFx.DateFormat) _
                            & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd"), MISReportFx.DateFormat) _
                            & "|" & strGroupString
                        strAnchor = GetAnchorString(strValue)
                        MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & "" & IIf(dblCommValue(k) > 0, Format(dblCommValue(k), strValueFormat), "&nbsp;") & "</a></td>")
                    Next
                    strAnchor = GetAnchorString(strGroupString)
                    MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRightSilver questext2'>" & "" & IIf(dblT0CommValue > 0, Format(dblT0CommValue, strValueFormat), "&nbsp;") & "</a></td>")
                    MISReportFx.PutValue(intMode, "</tr>")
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
                dblT0CommValue = 0
                If Trim(strGroupName2) <> "" And intT2Count > 1 Then
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2)
                    strAnchor = GetAnchorString(strGroupString, intReportLevel > 2)

                    MISReportFx.PutValue(intMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                    MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(intMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questext2 Bold'>" & "Sub Total</a>&nbsp;</td>")

                    For k = 0 To dtCol.Rows.Count - 1
                        strValue = "2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart"), MISReportFx.DateFormat) _
                            & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd"), MISReportFx.DateFormat) _
                            & "|" & strGroupString
                        strAnchor = GetAnchorString(strValue)
                        MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & IIf(dblT2CommValue(k) > 0, Format(dblT2CommValue(k), strValueFormat), "&nbsp;") & "</a></td>")
                        dblT0CommValue += dblT2CommValue(k)
                    Next
                    strAnchor = GetAnchorString(strGroupString)
                    MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTop BorderRightSilver questext2 Bold'>" & IIf(dblT0CommValue > 0, Format(dblT0CommValue, strValueFormat), "&nbsp;") & "</a></td>")
                    MISReportFx.PutValue(intMode, "</tr>")
                End If
                intT1Count += 1
                ' -------------------------------------------------------------------------
            Loop       ' Group Loop
            ' ---- Print Group 1 Footer - Totals --------------------------------------
            dblT0CommValue = 0
            If Trim(strGroupName1) <> "" And intT1Count > 1 Then
                strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1)
                strAnchor = GetAnchorString(strGroupString, intReportLevel > 2)

                MISReportFx.PutValue(intMode, "<tr class='yellow'>")
                MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                MISReportFx.PutValue(intMode, "<td colspan='2' width='38%' align='left' valign='top' class='BorderTop BorderRight questext2 Bold'>" & "Total</a>&nbsp;</td>")

                For k = 0 To dtCol.Rows.Count - 1
                    strValue = "2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart"), MISReportFx.DateFormat) _
                        & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd"), MISReportFx.DateFormat) _
                        & "|" & strGroupString
                    strAnchor = GetAnchorString(strValue)
                    MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & IIf(dblT1CommValue(k) > 0, Format(dblT1CommValue(k), strValueFormat), "&nbsp;") & "</a></td>")
                    dblT0CommValue += dblT1CommValue(k)
                Next
                strAnchor = GetAnchorString(strGroupString)
                MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTop BorderRightSilver questext2 Bold'>" & IIf(dblT0CommValue > 0, Format(dblT0CommValue, strValueFormat), "&nbsp;") & "</a></td>")
                MISReportFx.PutValue(intMode, "</tr>")
            End If
            ' -------------------------------------------------------------------------
        End While       ' Group Loop

        ' ---- Print Summary - Grand Totals ---------------------------------------
        dblT0CommValue = 0
        strAnchor = GetAnchorString("", intReportLevel > 2)
        MISReportFx.PutValue(intMode, "<tr class='silver'>")
        MISReportFx.PutValue(intMode, "<td colspan='3' width='40%' align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & "Grand Total</a>&nbsp;</td>")
        For k = 0 To dtCol.Rows.Count - 1
            strValue = "2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart"), MISReportFx.DateFormat) _
                & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd"), MISReportFx.DateFormat)
            strAnchor = GetAnchorString(strValue)
            MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & IIf(dblGCommValue(k) > 0, Format(dblGCommValue(k), strValueFormat), "&nbsp;") & "<a/></td>")
            dblT0CommValue += dblGCommValue(k)
        Next
        strAnchor = GetAnchorString("")
        MISReportFx.PutValue(intMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>" & IIf(dblT0CommValue > 0, Format(dblT0CommValue, strValueFormat), "&nbsp;") & "</a></td>")
        MISReportFx.PutValue(intMode, "</tr></table><br /><br /><br />")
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
            Else : Detail = True
            End If
        End If
        ' -------------------------------------------------------------------------

        ' -- Make String for Qualtiy Calander -------------------------------------
        'If Detail Then
        '    ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") & "0~120|24~1|33~|34~|35~|61~1|62~|63~|64~|65~|66~"
        'End If

        If Detail Then ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") & "38~" & IIf(Detail, 7, 0)

        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & IIf(Detail, "7", "0") & Chr(34) & ", " _
                     & Chr(34) & MISReportFx.RepID & Chr(34) & ", " _
                     & Chr(34) & MISReportFx.OptionID & Chr(34) & ", " _
                     & Chr(34) & FrontObject.FixURL(strDrillParamInfo, False) & Chr(34) & ", " _
                     & Chr(34) & FrontObject.FixURL(strDrillParamText, False) & Chr(34) & ", " _
                     & Chr(34) & FrontObject.FixURL(strDrillFullText, False) & Chr(34) & ", " _
                     & Chr(34) & FrontObject.FixURL(strRowDataString, False) & Chr(34) & ")' >"
        ' -------------------------------------------------------------------------

        Return strAnchorString
    End Function

#End Region

#Region " Build Query "
    Public Function GeneratePurchaseRateComparisonQueryForFG() As String
        Dim strQuery, strView, strYValue, strDateField, strWhere, strValue, strValue1 As String

        strRepCurrSymbol = "" : strYValue = "" : strDateField = "" : strWhere = "" : strValue = "" : strValue1 = "" : strColumnCaptionForValue = ""

        ' --  Where Clause -------------------------------------------------
        ' -- Period -------------------------------------------------------
        strDateField = "CHDR.recAddDt"
        'Select Case Val(arrParamString(24))
        'Case 3, 4           ' 3 - Date of Modified; 4 - Date of Creation
        'strDateField = IIf(Val(arrParamString(24)) = 4, "CHDR.recAddDt", "CHDR.recDt")
        strWhere &= " And " & strDateField & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
            " And DateAdd(d, -1, " & strDateField & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
        'End Select
        ' -- End - Period --------------------------------------------------

        strValue = "[dbo].[CalculateFlexiDate](" & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & ", " _
           & " " & strDateField & ", " & Val(arrParamString(24)) & ", ##TYPE##)"

        ' -- Build View ----------------------------------------------------
        strView = " Select Distinct " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, " & _
            " " & Replace(strValue, "##TYPE##", "1") & " As YDateStart, " & Replace(strValue, "##TYPE##", "2") & " As YDateEnd, "
        ' ------------------------------------------------------------------

        ' Column Value
        strValue = "" : strValue1 = ""
        If Val(arrParamString(24)) = 11 Then      ' Yearly
            strValue = "DatePart(yy, " & strDateField & ")" : strValue1 = "STR(DatePart(yy, " & strDateField & "),4)"
            strColumnCaptionForValue &= " Rate for the Year"
        Else ' Monthly
            strValue = " (DatePart(yy, " & strDateField & ") * 100) + DatePart(mm, " & strDateField & ") "
            strValue1 = "Convert(varchar(3), " & strDateField & ", 109) +' '+ STR(DatePart(yy, " & strDateField & "),4)"
            strColumnCaptionForValue &= " Rate for the Month"
        End If

        strView &= " CDTL.Rate, " & strValue1 & " As YCaption, " & strValue & " As YValue " & _
           " From ChallanHdr CHDR  " & _
           " INNER JOIN ASSOHEADER ASSOHDR ON ASSOHDR.PROWID = CHDR.VENDORID AND CHDR.NUMVAL1 = 1 AND CHDR.TRXTYPE = 11  " & _
           " LEFT JOIN CHALLANDTL CDTL ON CDTL.CHALLANHDRID = CHDR.PROWID " & _
           " INNER JOIN ITEMMST IM ON IM.PROWID = CDTL.ITEMID AND CHDR.NUMVAL1 = 1 " & _
           " Where 1=1 " & strWhere & " " & strAddOnWhere & " "
        ' ------------------------------------------------------------------

        ' =================== Build Main Queries ==================================================================
        strQuery = " Select PRC.GroupID1, PRC.GroupName1, " & _
                " PRC.GroupID2, PRC.GroupName2, " & _
                " PRC.GroupID3, PRC.GroupName3, " & _
                " ISNULL(PRC.RATE, '') AS Rate, "

        strQuery &= " PRC.YDateStart, PRC.YDateEnd " & _
            " From ( " & strView & " ) PRC " & _
            " Group by PRC.GroupID1, PRC.GroupName1, PRC.GroupID2, PRC.GroupName2, PRC.GroupID3, PRC.GroupName3, PRC.RATE, PRC.YDateStart, PRC.YDateEnd " & _
            " Order By PRC.GroupName1, PRC.GroupName2, PRC.GroupName3, PRC.YDateStart, PRC.YDateEnd, PRC.RATE "



        ' =========================================================================================================
        Return strQuery
    End Function
    Public Function GeneratePurchaseRateComparisonQueryForRM() As String
        Dim strQuery, strView, strYValue, strDateField, strWhere, strValue, strValue1 As String

        strRepCurrSymbol = "" : strYValue = "" : strDateField = "" : strWhere = "" : strValue = "" : strValue1 = "" : strColumnCaptionForValue = ""

        ' --  Where Clause -------------------------------------------------
        ' -- Period -------------------------------------------------------
        strDateField = "CHDR.recAddDt"
        'Select Case Val(arrParamString(24))
        'Case 3, 4           ' 3 - Date of Modified; 4 - Date of Creation
        'strDateField = IIf(Val(arrParamString(24)) = 4, "CHDR.recAddDt", "CHDR.recDt")
        strWhere &= " And " & strDateField & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
            " And DateAdd(d, -1, " & strDateField & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
        'End Select
        ' -- End - Period --------------------------------------------------

        strValue = "[dbo].[CalculateFlexiDate](" & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & ", " _
           & " " & strDateField & ", " & Val(arrParamString(24)) & ", ##TYPE##)"

        ' -- Build View ----------------------------------------------------
        strView = " Select Distinct " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, " & _
            " " & Replace(strValue, "##TYPE##", "1") & " As YDateStart, " & Replace(strValue, "##TYPE##", "2") & " As YDateEnd, "
        ' ------------------------------------------------------------------

        ' Column Value
        strValue = "" : strValue1 = ""
        If Val(arrParamString(24)) = 11 Then      ' Yearly
            strValue = "DatePart(yy, " & strDateField & ")" : strValue1 = "STR(DatePart(yy, " & strDateField & "),4)"
            strColumnCaptionForValue &= " Rate for the Year"
        Else ' Monthly
            strValue = " (DatePart(yy, " & strDateField & ") * 100) + DatePart(mm, " & strDateField & ") "
            strValue1 = "Convert(varchar(3), " & strDateField & ", 109) +' '+ STR(DatePart(yy, " & strDateField & "),4)"
            strColumnCaptionForValue &= " Rate for the Month"
        End If

        strView &= " CDTL.Rate, " & strValue1 & " As YCaption, " & strValue & " As YValue " & _
           " From ChallanHdr CHDR  " & _
           " INNER JOIN ASSOHEADER ASSOHDR ON ASSOHDR.PROWID = CHDR.VENDORID AND CHDR.NUMVAL1 = 0 AND CHDR.TRXTYPE = 11  " & _
           " LEFT JOIN CHALLANDTL CDTL ON CDTL.CHALLANHDRID = CHDR.PROWID " & _
           " INNER JOIN VWMATERIALMST MM ON MM.PROWID = CDTL.ITEMID AND CHDR.NUMVAL1 = 0 " & _
           " Where 1=1 " & strWhere & " " & strAddOnWhere & " "
        ' ------------------------------------------------------------------

        ' =================== Build Main Queries ==================================================================
        strQuery = " Select PRC.GroupID1, PRC.GroupName1, " & _
                " PRC.GroupID2, PRC.GroupName2, " & _
                " PRC.GroupID3, PRC.GroupName3, " & _
                " ISNULL(PRC.RATE, '') As Rate, "

        strQuery &= " PRC.YDateStart, PRC.YDateEnd " & _
            " From ( " & strView & " ) PRC " & _
            " Group by PRC.GroupID1, PRC.GroupName1, PRC.GroupID2, PRC.GroupName2, PRC.GroupID3, PRC.GroupName3, PRC.RATE, PRC.YDateStart, PRC.YDateEnd " & _
            " Order By PRC.GroupName1, PRC.GroupName2, PRC.GroupName3, PRC.YDateStart, PRC.YDateEnd, PRC.RATE "



        ' =========================================================================================================
        Return strQuery
    End Function
    Private Function GetAdditionalCriteria() As String
        Dim strSelQry As String = ""
        Dim strValue As String = ""

        ' == Advance Search Start ============================================================================

        ' -- Material --------------------------------------------
        'If Trim(arrParamString(60)) <> "" Then strSelQry &= " And CS.MaterialID = '" & Trim(arrParamString(60)) & "' "

        ' == Advance Search End ============================================================================

        ' -- Selection Criteria Start --------------------------------------------

        If Val(arrParamString(26)) = 1 Then   ' For Finished Goods

            ' Vendor
            strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("CHDR.VendorID ", arrParamString(81))

            ' Vendor Country
            strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(85)), "CHDR.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
                " Where aAddr.AssoID = CHDR.VendorID And aAddr.AddrType = '01' AND CHDR.NUMVAL1 = 1 AND CHDR.TRXTYPE = 11  ##WHERE## )")

            ' Product Category
            strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.chrVal1", arrParamString(87), "CHDR.pRowID in (Select CDTL.CHALLANHDRID From CHALLANDTL CDTL " & _
                " Inner Join ItemMst itm on itm.pRowID = CDTL.ItemID " & _
                " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
                " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
                " Where CDTL.CHALLANHDRID = CHDR.pRowID ##WHERE##)")

            ' Product Sub-Category
            strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.pGenRowID", arrParamString(88), "CHDR.pRowID in (Select CDTL.CHALLANHDRID From CHALLANDTL CDTL " & _
                " Inner Join ItemMst itm on itm.pRowID = CDTL.ItemID " & _
                " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
                " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
                " Where CDTL.CHALLANHDRID = CHDR.pRowID ##WHERE##)")

            ' Product
            strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ProdID", arrParamString(89), "CHDR.PROWID in (Select CDTL.CHALLANHDRID From CHALLANDTL CDTL " & _
                " Inner Join ItemMst itm on itm.pRowID = CDTL.ItemID " & _
                " INNER JOIN GENMST GM ON GM.PGENROWID = ITM.PRODID " & _
                " Where CDTL.CHALLANHDRID = CHDR.pRowID ##WHERE##)")

        ElseIf Val(arrParamString(26)) = 2 Then  ' For Raw Material

            ' Supplier
            strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("CHDR.VendorID ", arrParamString(82))

            ' Material Type
            strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ItemTypeID ", Trim(arrParamString(83)), "CDTL.ITEMID in (Select itm.pRowID From VWMATERIALMST itm" & _
                        " LEFT JOIN CHALLANDTL CDTL ON CDTL.CHALLANHDRID = CHDR.PROWID " & _
                        " Where itm.pRowID = CDTL.ITEMID AND CHDR.NUMVAL1 = 0 ##WHERE## )")

            ' Category
            strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.CategoryID ", Trim(arrParamString(84)), "CDTL.ITEMID in (Select itm.pRowID From VWMATERIALMST itm" & _
                " LEFT JOIN CHALLANDTL CDTL ON CDTL.CHALLANHDRID = CHDR.PROWID " & _
                " Where itm.pRowID = CDTL.ITEMID AND CHDR.NUMVAL1 = 0 ##WHERE## )")

            ' Supplier Country
            strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(86)), "CHDR.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
                " Where aAddr.AssoID = CHDR.VendorID And aAddr.AddrType = '01' AND CHDR.NUMVAL1 = 0 AND CHDR.TRXTYPE = 11 ##WHERE## )")
        Else
        End If
        ' -- Selection Criteria End ----------------------------------------------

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
        colXValue = MISReportFx.GetXValueMISPurRateComparison(Val(strXValueIdx(0)), Val(strXValueIdx(1)), Val(strXValueIdx(2)), 0)
        strXCaption(0) = Trim(colXValue.Item("XValueCaption"))
        strXValue(0) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(0) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(0) = MISReportFx.GetXValueMapping(Val(strXValueIdx(0)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 2 ----------------------------------------------
        colXValue = MISReportFx.GetXValueMISPurRateComparison(Val(strXValueIdx(1)), Val(strXValueIdx(0)), Val(strXValueIdx(2)), 1)
        strXCaption(1) = Trim(colXValue.Item("XValueCaption"))
        strXValue(1) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(1) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(1) = MISReportFx.GetXValueMapping(Val(strXValueIdx(1)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 3 ----------------------------------------------
        colXValue = MISReportFx.GetXValueMISPurRateComparison(Val(strXValueIdx(2)), Val(strXValueIdx(0)), Val(strXValueIdx(1)), 2)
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
