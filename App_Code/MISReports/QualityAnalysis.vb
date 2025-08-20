Imports Microsoft.VisualBasic
Imports System.Web.mail
Imports System.Web
Imports System.Web.Configuration

Public Class QualityAnalysis
    Private MISReportFx As MISReports
    Private ds As DataSet
    Private dtTemp, dtCol As DataTable

    Private ReportType, arrParamString(), arrParamText(), arrMoreParamInfo(), strXCaption(2), strXValue(2), strXValueIDs(2), strXValueIdx(2), strXValueSelIdx(2), strRowDataString As String
    Private strJoinON, strAddOnWhere, strSpecialSelCriteria, strColumnCaptionForValue, strValueFormat, strRepCurrSymbol As String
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
        strSpecialSelCriteria = ""
        dtDate1 = MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(2), MISReportFx.DateFormat)
        dtDate2 = MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(3), MISReportFx.DateFormat)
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
        If MISReportFx.RepID = "MIS061" Then
            strQry = GenerateQualtityAnalysisQuery()
        Else
            strQry = GenerateQualtityThroughPut()
        End If

        ' ---------------------------------------------------------------

        ' -- Execute Query ----------------------------------------------
        Try
            ds = MISReportFx.CommonFxn.GetData(strQry)
            dtTemp = ds.Tables(0)
            If ReportType = ReportLevel.Summary Then
                dtCol = ds.Tables(1)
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
        If ReportType = ReportLevel.Summary Then            ' Summary
            GenerateQualitySummary(MISReportFx.OpenMode)
        Else
            GenerateQualityConsolitated(MISReportFx.OpenMode) 'Consolidated
        End If
        ' ---------------------------------------------------------------

        ' -- Build Selection Criteria String -------------------------------
        strValue = BuildSelectionCriteriaMIS()
        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        ' ------------------------------------------------------------------

    End Sub

#Region " Format Report - Quality Analysis - 061 Consolitated "
    Private Sub GenerateQualityConsolitated(ByVal intMode As Integer)
        Dim i, intColLoop As Integer
        Dim intResult As Integer
        Dim strAnchor, strValue1 As String
        Dim strCaptionValue, strInspectionName, strPeriod, strValue, dtStart, dtEnd As String
        Dim strColPeriodWidth, strColValueWidth As String
        Dim dblYvalue1, dblYvalue2, dblYvalue3, dblYvalue4, dblQTP As Double
        Dim dblT2Yvalue1, dblT2Yvalue2, dblT2Yvalue3, dblT2Yvalue4, dblT2QTP As Double

        '----------------------------------------------------------

        ' -- Format Report ----------------------------------------------
        strInspectionName = "" : strCaptionValue = "" : strPeriod = "" : intColLoop = 0


        '---------------Calculate Local Values  ---------------
        strInspectionName = GetInspectionName(Trim(Mid(arrParamString(25), 5, 10)))
        strInspectionName &= " Inspection"
        strPeriod = "For the Period " & Format(MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(2), MISReportFx.DateFormat), "dd-MMMM-yyyy") & _
                    " To " & Format(MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(3), MISReportFx.DateFormat), "dd-MMMM-yyyy")


        If MISReportFx.RepID = "MIS061" Then   'Quality Analysis
            strCaptionValue = " Quality Status of " & strInspectionName & " ,For " & strColumnCaptionForValue
        Else                                   ' Qualtiy Throught put 
            strCaptionValue = " Quality Throught Put of " & strInspectionName & " ,For " & strColumnCaptionForValue
        End If

        strColPeriodWidth = IIf(MISReportFx.RepID = "MIS061", "width='40%'", "width='25%'")
        strColValueWidth = IIf(MISReportFx.RepID = "MIS061", "width='20%'", "width='15%'")

        ' ------------------------------------------------------
        '--------- Preserve Date For total-------------
        dtStart = arrParamString(2)
        dtEnd = arrParamString(3)
        '--------- End  Date For total-------------    



        If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
            strValue = strCaptionValue & vbTab & vbTab & vbTab
            MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
            strValue = strPeriod & vbTab & vbTab & _
                      "As on " & System.DateTime.Now.ToString("MMM dd,yyy")
            MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
            strValue = ""
            'For intColLoop = 0 To dtCol.Columns.Count - 1
            '    strValue &= dtCol.Rows(0).Item(intColLoop) & vbTab
            'Next
            MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
            If MISReportFx.RepID = "MIS061" Then        'Quality Analysis
                strValue = Trim(strColumnCaptionForValue) & vbTab & vbTab _
                 & vbTab & "Pending To Plan " _
                 & vbTab & "Pending to Inspect " _
                 & vbTab & "Pending to Update "
            Else                                        'Quality ThroughPut
                strValue = Trim(strColumnCaptionForValue) & vbTab & vbTab _
                 & vbTab & "Total " _
                 & vbTab & "Accepted" _
                 & vbTab & "Rejected" _
                 & vbTab & "Aborted" _
                 & vbTab & "Quality ThroughtPut (%)"
            End If

            MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        Else
            MISReportFx.PutValue(intMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")

            '--------------Row 1-------------------------------
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='4' align=left valign=middle class='questions'>" & strCaptionValue & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

            '--------------Row 2-------------------------------
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' align=left valign=middle class='questions'>" & strPeriod & "</td>")

            strValue = "As on " & System.DateTime.Now.ToString("MMMM dd,yyyy")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align=right valign=middle class='questions'>&nbsp;" & strValue & "&nbsp;</td>")

            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

            '---------------Report Header1---------------------------

            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")

            MISReportFx.PutValue(MISReportFx.OpenMode, "<td " & strColPeriodWidth & " rowspan='2'  align=center valign=middle class='silver BorderLeftSilver BorderTopSilver  BorderRightWhite questions Bold'>" & Trim(strColumnCaptionForValue) & "</td>")

            strValue = " No. of " & strInspectionName
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td " & IIf(MISReportFx.RepID = "MIS061", "Width='60%'", "Width='75%'") & "  colspan='" & IIf(MISReportFx.RepID = "MIS061", 3, 5) & "'  align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>" & strValue & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

            '---------------Report Header2---------------------------

            'MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            ''For intColLoop = 1 To dtCol.Columns.Count - 1
            ''    strValue = "<td nowrap " & strColValueWidth & " align=center valign=middle " & _
            ''               " class='silver BorderTopWhite " & IIf(intColLoop = dtCol.Columns.Count - 1, "BorderRightSilver", "BorderRightWhite") & " questions Bold'>" & _
            ''               dtCol.Rows(0).Item(intColLoop) & "</td>"
            ''    MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
            ''Next
            'MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            '--------------------------------------------------------

            If MISReportFx.RepID = "MIS061" Then
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='20%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questions Bold'>Pending to Plan</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='20%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questions Bold'>Pending to Inspect</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='20%' align=center valign=middle class='silver BorderTopWhite BorderRightSilver questions Bold'>Pending To update</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            Else
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='15%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questions Bold'>Total</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='15%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questions Bold'>Acepted</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='15%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questions Bold'>Rejected</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='15%' align=center valign=middle class='silver BorderTopWhite BorderRightWhite questions Bold'>Aborted</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='15%' align=center valign=middle class='silver BorderTopWhite BorderRightSilver questions Bold'>Quality <br/>ThroughtPut (%)</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            End If
        End If

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 And InStr("--6--8--", Val(intMode)) < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='4' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------

        i = 0 : dblT2Yvalue1 = 0 : dblT2Yvalue2 = 0 : dblT2Yvalue3 = 0 : dblT2Yvalue4 = 0 : dblT2QTP = 0
        While i < dtTemp.Rows.Count     ' Detail Loop
            ' ---- Get Values into Variables ------------------------------------------
            dblYvalue1 = dtTemp.Rows(i).Item("yValue1")
            dblYvalue2 = dtTemp.Rows(i).Item("yValue2")
            dblYvalue3 = dtTemp.Rows(i).Item("yValue3")
            dblYvalue4 = dtTemp.Rows(i).Item("yValue4")
            dblQTP = (Val(dtTemp.Rows(i).Item("yValue2")) / Val(dtTemp.Rows(i).Item("yValue1"))) * 100

            dblT2Yvalue1 += dblYvalue1 : dblT2Yvalue2 += dblYvalue2
            dblT2Yvalue3 += dblYvalue3 : dblT2Yvalue4 += dblYvalue4
            dblT2QTP += dblQTP

            '-----Get Date range----------------------------
            If arrParamString(24) = 3 Then 'Weekly
                intResult = System.Math.DivRem(dtTemp.Rows(i).Item("yValue"), 100, intResult)
                strValue1 = getWeekStartDateandEndDate(dtTemp.Rows(i).Item("yValue") Mod 100, intResult)
            ElseIf arrParamString(24) = 1 Then ' Monthly
                intResult = System.Math.DivRem(dtTemp.Rows(i).Item("yValue"), 100, intResult)
                strValue1 = getMonthStartDateAndEndDate(dtTemp.Rows(i).Item("yValue") Mod 100, intResult)
            Else
                intResult = System.Math.DivRem(dtTemp.Rows(i).Item("yValue"), 100, intResult) 'Fornight 
                strValue1 = getMonthStartDateAndEndDate(dtTemp.Rows(i).Item("yValue") Mod 100, intResult)

            End If
            '-----End date range ----------------------------

            ' -------------------------------------------------------------------------

            '  dblQTP = (Val(dtTemp.Rows(i).Item("yValue2")) / Val(dtTemp.Rows(i).Item("yValue1"))) * 100

            ' ---- Print Details ------------------------------------------------------
            If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then

                strValue = Trim(dtTemp.Rows(i).Item("yCaption")) & _
                    vbTab & Format(dblYvalue1, "##,##0;(##,###)") _
                    & vbTab & Format(dblYvalue2, "##,##0;(##,###)") _
                    & vbTab & Format(dblYvalue3, "##,##0;(##,###)")

                If MISReportFx.RepID = "MIS062" Then
                    strValue &= vbTab & Format(dblYvalue4, "##,##0;(##,###)")
                    strValue &= vbTab & Format(dblQTP, "#0.00")
                End If

                MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
            Else

                'MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")

                ''-------Period Caption-------------------------
                'strValue = " class='BorderLeftSilver BorderRight questions " & IIf(i = 0, " BorderTopSilver ", " BorderTop ")
                'strValue &= IIf(MISReportFx.RepID = "MIS061", "width='40%'", "width='25%'")
                'MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Left' valign='Top'" & strValue & " >" & Trim(dtTemp.Rows(i).Item("yCaption")) & "</td>")
                'MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")

                'For intColLoop = 1 To dtCol.Columns.Count
                '    If (intColLoop = dtCol.Columns.Count - 1) Then
                '        strAnchor = ""
                '    Else
                '        strAnchor = GetAnchorString(strValue1, intColLoop, False)
                '    End If
                '    strValue = IIf(MISReportFx.RepID = "MIS061", "width='40%'", "width='25%'")
                '    MISReportFx.PutValue(MISReportFx.OpenMode, "<td " & strValue & " nowrap align=right valign='top' class='" & IIf(i = 0, "BorderTopSilver", "BorderTop") & IIf(intColLoop = dtCol.Columns.Count, " BorderRight ", " BorderRightSilver ") & " questions'>&nbsp;" & strAnchor & IIf(Val(dtTemp.Rows(i).Item()) > 0, Format(dblYvalue2, "##,##0;(##,###)"), "") & "</a>&nbsp;</td>")
                'Next

                'If MISReportFx.RepID = "MIS062" Then
                '    '-------Addtional Column of Quality Throught Put %---------
                '    MISReportFx.PutValue(MISReportFx.OpenMode, "<td " & strValue & " nowrap >&nbsp;</td>")
                '    '----------------------------------------------------------
                'End If

                'MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

                If MISReportFx.RepID = "MIS061" Then        ' Qualty Analysis
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='40%' nowrap class=' BorderLeftSilver " & IIf(i = 0, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & dtTemp.Rows(i).Item("yCaption") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")

                    '---Pending to Plan-----------------------
                    strAnchor = GetAnchorString(strValue1, 1, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='20%' nowrap align=right valign='top' class='" & IIf(i = 0, "BorderTopSilver", "BorderTop") & " BorderRight questions'>&nbsp;" & strAnchor & IIf(dblYvalue1 > 0, Format(dblYvalue1, "##,##0;(##,###)"), "") & "</a>&nbsp;</td>")

                    '---Pending to Inspect-------------------
                    strAnchor = GetAnchorString(strValue1, 2, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='20%' nowrap align=right valign='top' class='" & IIf(i = 0, "BorderTopSilver", "BorderTop") & " BorderRight questions'>&nbsp;" & strAnchor & IIf(dblYvalue2 > 0, Format(dblYvalue2, "##,##0;(##,###)"), "") & "</a>&nbsp;</td>")

                    '---Pending to Update-------------------
                    strAnchor = GetAnchorString(strValue1, 3, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='20%' nowrap align=right valign='top' class='" & IIf(i = 0, "BorderTopSilver", "BorderTop") & " BorderRightSilver questions'>&nbsp;" & strAnchor & IIf(dblYvalue3 > 0, Format(dblYvalue3, "##,##0;(##,###)"), "") & "</a>&nbsp;</td>")

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                Else                                        ' Qualty Throughtput
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='25%' nowrap class=' BorderLeftSilver " & IIf(i = 0, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & dtTemp.Rows(i).Item("yCaption") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")

                    '---Total Inspection -------------------------
                    strAnchor = GetAnchorString(strValue1, 1, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='15%' nowrap align=right valign='top' class='" & IIf(i = 0, "BorderTopSilver", "BorderTop") & " BorderRight questions'>&nbsp;" & strAnchor & IIf(dblYvalue1 > 0, Format(dblYvalue1, "##,##0;(##,###)"), "") & "</a>&nbsp;</td>")

                    '---Accepted -------------------
                    strAnchor = GetAnchorString(strValue1, 2, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='15%' nowrap align=right valign='top' class='" & IIf(i = 0, "BorderTopSilver", "BorderTop") & " BorderRight questions'>&nbsp;" & strAnchor & IIf(dblYvalue2 > 0, Format(dblYvalue2, "##,##0;(##,###)"), "") & "</a>&nbsp;</td>")

                    '---Rejected -----------------------
                    strAnchor = GetAnchorString(strValue1, 3, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='15%' nowrap align=right valign='top' class='" & IIf(i = 0, "BorderTopSilver", "BorderTop") & " BorderRight questions'>&nbsp;" & strAnchor & IIf(dblYvalue3 > 0, Format(dblYvalue3, "##,##0;(##,###)"), "") & "</a>&nbsp;</td>")

                    '---Aborted -----------------------
                    strAnchor = GetAnchorString(strValue1, 4, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='15%' nowrap align=right valign='top' class='" & IIf(i = 0, "BorderTopSilver", "BorderTop") & " BorderRight questions'>&nbsp;" & strAnchor & IIf(dblYvalue4 > 0, Format(dblYvalue4, "##,##0;(##,###)"), "") & "</a>&nbsp;</td>")


                    '---Quality ThroughtPut -----------------------
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='15%' nowrap align=right valign='top' class='" & IIf(i = 0, "BorderTopSilver", "BorderTop") & " BorderRightSilver questions'>&nbsp;" & IIf(dblQTP > 0, Format(dblQTP, "#0.00"), "") & "&nbsp;</td>")

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")

                End If

            End If
            i = i + 1

            ' ----   End Detail -------------------------------------------------------
        End While

        ' ---- Print Summary - Grand Totals ---------------------------------------
        If InStr("--6--8--", Val(MISReportFx.OpenMode)) > 0 Then
            If MISReportFx.RepID = "MIS061" Then
                strValue = "Grand Total" & vbTab & vbTab _
                & vbTab & Format(dblT2Yvalue1, "##,##0;(##,###)") _
                & vbTab & Format(dblYvalue2, "##,##0;(##,###)") _
                & vbTab & Format(dblT2Yvalue3, "##,##0;(##,###)")
                MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
            Else
                strValue = "Grand Total" & vbTab & vbTab _
                & vbTab & Format(dblT2Yvalue1, "##,##0;(##,###)") _
                & vbTab & Format(dblYvalue2, "##,##0;(##,###)") _
                & vbTab & Format(dblT2Yvalue3, "##,##0;(##,###)") _
                & vbTab & Format(dblT2Yvalue4, "##,##0;(##,###)") _
                & vbTab & Format(dblT2QTP / dtTemp.Rows.Count, "##,##0;(##,###)")
                MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
            End If

        Else

            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
            strValue = "2~" & dtStart & "|3~" & dtEnd

            If MISReportFx.RepID = "MIS061" Then
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='40%'  align='left' valign='top' class='BorderTopSilver BorderLeftSilver  BorderBottomSilver  BorderRightWhite questions Bold'>Grand Total&nbsp;</td>")

                '-----Pending to Plan-------------------
                strAnchor = GetAnchorString(strValue, 1, False)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='20%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>&nbsp;" & strAnchor & IIf(dblT2Yvalue1 > 0, Format(dblT2Yvalue1, "##,##0;(##,###)"), "") & "</a>&nbsp;</td>")

                '------Pending to Inspect---------------
                strAnchor = GetAnchorString(strValue, 2, False)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='20%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>&nbsp;" & strAnchor & IIf(dblT2Yvalue2 > 0, Format(dblT2Yvalue2, "##,##0;(##,###)"), "") & "</a>&nbsp;</td>")

                '-------Pending To Upadte----------------------
                strAnchor = GetAnchorString(strValue, 3, False)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='20%' nowrap align=right valign='top' class='BorderBottomSilver BorderTopSilver BorderRightSilver questions Bold'>&nbsp;" & strAnchor & IIf(dblT2Yvalue3 > 0, Format(dblT2Yvalue3, "##,##0;(##,##0)"), "") & "</a>&nbsp;</td>")
            Else

                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='25%'  align='left' valign='top' class='BorderTopSilver BorderBottomSilver  BorderRightWhite questions Bold'>Grand Total&nbsp;</td>")

                ' ---Total inspection --------------------
                strAnchor = GetAnchorString(strValue, 1, False)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='15%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>&nbsp;" & strAnchor & IIf(dblT2Yvalue1 > 0, Format(dblT2Yvalue1, "##,##0;(##,###)"), "") & "</a>&nbsp;</td>")

                '------Accepted---------------
                strAnchor = GetAnchorString(strValue, 2, False)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='15%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>&nbsp;" & strAnchor & IIf(dblT2Yvalue2 > 0, Format(dblT2Yvalue2, "##,##0;(##,###)"), "") & "</a>&nbsp;</td>")

                '-------Rejected----------------------
                strAnchor = GetAnchorString(strValue, 3, False)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='15%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>&nbsp;" & strAnchor & IIf(dblT2Yvalue3 > 0, Format(dblT2Yvalue3, "##,##0;(##,##0)"), "") & "</a>&nbsp;</td>")

                '-------Aborted----------------------
                strAnchor = GetAnchorString(strValue, 4, False)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='15%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>&nbsp;" & strAnchor & IIf(dblT2Yvalue4 > 0, Format(dblT2Yvalue4, "##,##0;(##,##0)"), "") & "</a>&nbsp;</td>")

                '-------Trhorught Put----------------------
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='15%' nowrap align=right valign='top' class='BorderBottomSilver BorderTopSilver BorderRightSilver questions Bold'>&nbsp;" & IIf(dblT2QTP > 0, Format(dblT2QTP / dtTemp.Rows.Count, "#0.00"), "") & "&nbsp;</td>")

            End If

            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr></table>")

        End If
        '---------------------------------Till here--------------------------------
    End Sub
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

        ' Inspection name
        If Trim(Mid(arrParamString(25), 5, 10)) <> "" Then
            strInspectionName = GetInspectionName(Trim(Mid(arrParamString(25), 5, 10)))

        End If


        ' Column Type
        If Val(arrParamString(26)) > 0 Then
            If MISReportFx.RepID = "MIS061" Then
                strValue = IIf(Val(arrParamString(26)) = 1, "Pending To Plan", IIf(Val(arrParamString(26)) = 2, "Pending To Inspect", "Pending to Update"))
            Else
                strValue = IIf(Val(arrParamString(26)) = 1, "Total", IIf(Val(arrParamString(26)) = 2, "Accepted", IIf(Val(arrParamString(26)) = 3, "Rejected", IIf(Val(arrParamString(26)) = 4, "Rejected", ""))))
            End If
        End If


        ' Period Caption
        If Val(arrParamString(24)) = 3 Then   'Week
            strPeriodName &= " For Week "
        ElseIf Val(arrParamString(24)) = 1 Then  'Month
            strPeriodName &= " For Month "
        Else
            strPeriodName &= " For Fortnight "
        End If

        strReportHeading = strInspectionName & " Inspection " & strValue & " - " & strColumnHeading & "," & strPeriodName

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
    Public Function GenerateQualtityAnalysisQuery() As String
        Dim strQuery, strViewL1, strViewL2, strYValue, strDateField, strWhere, strValue, strValue1, strGroupBy As String

        strYValue = "" : strDateField = "" : strWhere = "" : strValue = "" : strValue1 = "" : strColumnCaptionForValue = ""
        strViewL1 = "" : strViewL2 = "" : strGroupBy = ""

        ' ------------------------------------------------------------------
        '-------------Get Inner Most Query-----------------------------------
        strViewL1 = GetInnerMostView()
        '--------------------------------------------------------------------

        ' --  Date Range --------------------------------------------------
        strWhere &= " And t1.Date >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
            " And DateAdd(d, -1, t1.Date) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "

        ' -----------------------------------------------------------------
        ' -- Build Query ---------------------------------------------------
        strViewL2 = " Select "
        strViewL2 &= " " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, "

        ' Column Value
        strValue = "" : strValue1 = ""
        If Val(arrParamString(24)) = 3 Then           ' Weekly
            strValue = " (DatePart(yy,t1.Date) * 100) + DatePart(wk,t1.Date) "
            strValue1 = " Convert(varchar,DatePart(wk,t1.Date)) + dbo.GetFirstAndLastDate(t1.Date,3) "
            strColumnCaptionForValue = " Week "
        ElseIf Val(arrParamString(24)) = 12 Then       ' FortnightlY
            strValue = " (DatePart(yy,t1.Date) * 10000) + (DatePart(mm,t1.Date)*10) + case when datepart(dd,t1.date) < 16 then 1 else 2 end )    "
            strValue1 = " "
            strColumnCaptionForValue = " Fornight "
        Else                                        ' Monthly
            strValue = " (DatePart(yy, t1.Date) * 100) + DatePart(mm, t1.Date) "
            strValue1 = " dbo.GetFirstAndLastDate(t1.Date,1) "
            strColumnCaptionForValue = "  Month "
        End If


        strViewL2 &= " Yvalue1 As Yvalue1,Yvalue2 As Yvalue2,Yvalue3 As Yvalue3" & _
                     " ," & strValue1 & " As YCaption, " & strValue & " As YValue " & _
                     " From ( " & strViewL1 & " )  t1 "
        If Val(arrParamString(27)) = 0 Then
            strGroupBy = " group by Pohdr.pRowID,t1.Date,Yvalue1,Yvalue2,Yvalue3 "
            If Trim(strXValueIDs(0)) <> "" Then
                strGroupBy &= "," & Trim(strXValueIDs(0)) & "," & Trim(strXValue(0))
            End If
            If Trim(strXValueIDs(1)) <> "" Then
                strGroupBy &= "," & Trim(strXValueIDs(1)) & "," & Trim(strXValue(1))
            End If
            If Trim(strXValueIDs(2)) <> "" Then
                strGroupBy &= "," & Trim(strXValueIDs(2)) & "," & Trim(strXValue(2))
            End If

            strViewL2 &= " Inner Join Pohdr on Pohdr.pRowId =t1.pRowID "
            strViewL2 &= " Inner Join POItemHdr on POItemHdr.POID = POhdr.pRowID "
        Else
            strViewL2 &= " Inner join POItemHdr on POItemHdr.pRowID = t1.pRowID " & _
                      " Inner join POhdr on POHdr.pRowID=POItemHdr.POID "
        End If
        strViewL2 &= strJoinON & " Where 1=1 " & strWhere & strAddOnWhere & strGroupBy

        ' ------------------------------------------------------------------

        ' =================== Build Main Queries ==================================================================
        strQuery = "" : strValue = ""

        If Val(arrParamString(26)) = 1 Then
            strValue &= " SUM(tbl.yValue1) As yValue1 "
        ElseIf Val(arrParamString(26)) = 2 Then
            strValue &= " SUM(tbl.yValue2) As Yvalue1 "
        ElseIf Val(arrParamString(26)) = 3 Then
            strValue &= " SUM(tbl.yValue3) As Yvalue1  "
        Else
            strValue &= " SUM(tbl.yValue1) As yValue1,sum(tbl.yValue2) As Yvalue2,Sum(tbl.yValue3) As Yvalue3 "
        End If

        strQuery &= "Select  tbl.YCaption, " & strValue & ",0 as YValue4 ," & _
                  "tbl.YValue,tbl.GroupID1, tbl.GroupName1, tbl.GroupID2, tbl.GroupName2, tbl.GroupID3, tbl.GroupName3 "
        strQuery &= "  From ( " & strViewL2 & " ) tbl " & _
            " Group by tbl.GroupID1, tbl.GroupName1, tbl.GroupID2, tbl.GroupName2, tbl.GroupID3, tbl.GroupName3, tbl.YCaption, tbl.YValue " & _
            " Order By GroupName1, GroupName2, GroupName3, YValue, YCaption "

        ' =========================================================================================================

        ' =================== Build Column Queries ================================================================
        ' Quality Analysis
        If ReportType = ReportLevel.Summary Then
            strQuery &= "           " & Chr(253) & "            " & _
                " Select tl.YCaption, tl.YValue, " & _
                " fDate = Case When tl.FromDate<tl.fDate Then tl.fDate Else tl.FromDate End, " & _
                " lDate = Case When tl.ToDate>tl.lDate Then tl.lDate Else tl.ToDate End " & _
                " From ( Select tbl.YCaption, tbl.YValue, " & _
                "               Convert(datetime, " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & ") As FromDate, " & _
                "               Convert(datetime, " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & ") As ToDate, " & _
                "               dbo.CalculateDate(" & Val(arrParamString(24)) & ", tbl.YValue, 0) As fDate, " & _
                "               dbo.CalculateDate(" & Val(arrParamString(24)) & ", tbl.YValue, 1) As lDate " & _
                "       From ( " & strViewL2 & " ) tbl " & _
                "       Group by tbl.YValue, tbl.YCaption ) tl " & _
                " Order By YValue, YCaption "

        End If
        ' =========================================================================================================
        Return strQuery
    End Function
    Public Function GenerateQualtityThroughPut() As String
        Dim strQuery, strView, strValue, strValue1 As String

        strValue = "" : strValue1 = "" : strColumnCaptionForValue = ""
        strView = ""
        ' ------------------------------------------------------------------



        ' -- Build Query ---------------------------------------------------
        strView = " Select DISTINCT qHdr.Status, qHdr.pRowID, QHdr.InspectionDt, " & _
            " " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, "

        ' Column Value
        strValue = "" : strValue1 = ""
        If Val(arrParamString(24)) = 3 Then           ' Weekly
            strValue = " (DatePart(yy,QHdr.InspectionDt) * 100) + DatePart(wk,QHdr.InspectionDt) "
            strValue1 = " Convert(varchar,DatePart(wk,QHdr.InspectionDt)) + dbo.GetFirstAndLastDate(QHdr.InspectionDt,3) "
            strColumnCaptionForValue = " Week "
        ElseIf Val(arrParamString(24)) = 12 Then       ' FortnightlY
            strValue = " (DatePart(yy,QHdr.InspectionDt) * 10000) + (DatePart(mm,QHdr.InspectionDt)*10) + case when datepart(dd,QHdr.InspectionDt) < 16 then 1 else 2 end )    "
            strValue1 = " "
            strColumnCaptionForValue = " Fornight "
        Else                                        ' Monthly
            strValue = " (DatePart(yy, QHdr.InspectionDt) * 100) + DatePart(mm, QHdr.InspectionDt) "
            strValue1 = " dbo.GetFirstAndLastDate(QHdr.InspectionDt,1) "
            strColumnCaptionForValue = "  Month "
        End If


        strView &= " (" & strValue & ") As YValue," & _
               " " & strValue1 & " As YCaption " & _
               " From QRFeedbackHdr qHdr " & _
               " Inner Join QRPOItemDtl qDtl on qDtl.QRHdrID = qHdr.pRowID " & _
               " Inner Join POItemDtl on POItemDtl.pRowID = qDtl.POItemDtlRowID " & _
               " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
               " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID "
        strView &= strJoinON
        strView &= " Where QHdr.Status in (20,40,45,50,60,62,65) " & _
            "   And QHdr.InspectionDt >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
            "   And DateAdd(d, -1, QHdr.InspectionDt) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
        If Trim(arrParamString(25)) <> "" Then strView &= " And qHdr.ActivityID = '" & Trim(Mid(arrParamString(25), 5, 10)) & "' "
        strView &= strAddOnWhere
        ' ------------------------------------------------------------------

        ' =================== Build Main Queries ==================================================================
        strQuery = "" : strValue = ""

        If Val(arrParamString(26)) = 1 Then         ' Total Inspection
            strValue &= " SUM(1) As yValue1 "
        ElseIf Val(arrParamString(26)) = 2 Then   ' Accepted/Partially Acception/Accepted with Deviation
            strValue &= " SUM(Case When tbl.Status in (40,45,50) Then 1 Else 0 End) As Yvalue1 "
        ElseIf Val(arrParamString(26)) = 3 Then  ' Rejected/ReSubmit/On Hold
            strValue &= " SUM(Case When tbl.Status in(60,62,65) Then 1 Else 0 End) As Yvalue1  "
        ElseIf Val(arrParamString(26)) = 4 Then  ' Aborted
            strValue &= "  SUM(Case When tbl.Status = 20 Then 1 Else 0 End) As Yvalue1 "
        Else
            strValue &= "  SUM(1) As yValue1,SUM(Case When tbl.Status in (40,50,45) Then 1 Else 0 End) As Yvalue2," & _
                " SUM(Case When tbl.Status in(60,62,65) Then 1 Else 0 End) As Yvalue3," & _
                " SUM(Case When tbl.Status = 20 Then 1 Else 0 End) As Yvalue4 "
        End If

        strQuery &= " Select tbl.YCaption, " & strValue & "," & _
                   "tbl.YValue,tbl.GroupID1, tbl.GroupName1, tbl.GroupID2, tbl.GroupName2, tbl.GroupID3, tbl.GroupName3 "
        strQuery &= "  From ( " & strView & " ) tbl " & _
            " Group by tbl.GroupID1, tbl.GroupName1, tbl.GroupID2, tbl.GroupName2, tbl.GroupID3, tbl.GroupName3, tbl.YCaption, tbl.YValue " & _
            " Order By GroupName1, GroupName2, GroupName3, YValue, YCaption "

        ' =========================================================================================================

        ' =================== Build Column Queries ================================================================
        ' Quality Analysis
        If ReportType = ReportLevel.Summary Then
            strQuery &= "           " & Chr(253) & "            " & _
                " Select tl.YCaption, tl.YValue, " & _
                " fDate = Case When tl.FromDate<tl.fDate Then tl.fDate Else tl.FromDate End, " & _
                " lDate = Case When tl.ToDate>tl.lDate Then tl.lDate Else tl.ToDate End " & _
                " From ( Select tbl.YCaption, tbl.YValue, " & _
                "               Convert(datetime, " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & ") As FromDate, " & _
                "               Convert(datetime, " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & ") As ToDate, " & _
                "               dbo.CalculateDate(" & Val(arrParamString(24)) & ", tbl.YValue, 0) As fDate, " & _
                "               dbo.CalculateDate(" & Val(arrParamString(24)) & ", tbl.YValue, 1) As lDate " & _
                "       From ( " & strView & " ) tbl " & _
                "       Group by tbl.YValue, tbl.YCaption ) tl " & _
                " Order By YValue, YCaption "

        End If
        ' =========================================================================================================
        Return strQuery
    End Function
    Private Function GetAdditionalCriteria() As String
        Dim strSelQry As String

        strSelQry = ""

        ' -- Team Filter --------------------------------------------------
        'If MISReportFx.CommonFxn.User.ContactType = 1 Then          ' Customer
        '    strSelQry &= " (Case ISNULL(QRHdr.CustomerID,'') When '" & MISReportFx.CommonFxn.User.ContactID & "' Then '05' Else '-1' End) As TeamMode, "
        'ElseIf MISReportFx.CommonFxn.User.ContactType = 2 Then      ' Vendor
        '    strSelQry &= " (Case ISNULL(QRHdr.VendorID,'') When '" & MISReportFx.CommonFxn.User.ContactID & "' Then '05' Else '-1' End) As TeamMode, "
        'Else
        '    strSelQry &= " ISNULL((" & MISReportFx.POFxn.GetQRTeamMode("QRHdr", MISReportFx.CommonFxn.User.ID) & "),'-1') As TeamMode, "
        'End If
        ' -- End - Team Filter --------------------------------------------

        ' -- Selection Criteria --------------------------------------------
        ' Customer; Vendor; Location; Vendor Zone
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CustomerID", arrParamString(81))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.VendorID", arrParamString(82))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("QrHdr.VendorAddress", arrParamString(83), "POItemHdr.pRowID in (Select POItemHdrID from PoItemDtl PODtl " & _
                    " Inner Join QRPOItemDtl QRDtl on QrDtl.POItemDtlRowID = POdtl.pRowID " & _
                    " Inner Join QRFeedBackHdr QrHdr on QrHdr.pRowID = QRDtl.QRHdrID " & _
                    " Inner Join AssoAddress Addr on Addr.pRowID = QRHdr.VendorAddress and Addr.AssoMainID='02' " & _
                    " where 1=1 ##WHERE##)")
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.ZoneID", arrParamString(84), "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE##)")

        ' Product Category
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.chrVal1", arrParamString(85), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
            " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Product
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ProdID", arrParamString(86), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Team; MR; QR; LR; QPA
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.TeamID", arrParamString(87))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MRTeam", arrParamString(88))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.LRID", arrParamString(89))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.QPAID", arrParamString(90))
        ' -- End - Selection Criteria ----------------------------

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
        colXValue = MISReportFx.GetXValueQRMIS(Val(strXValueIdx(0)), Val(strXValueIdx(1)), Val(strXValueIdx(2)), 0)
        strXCaption(0) = Trim(colXValue.Item("XValueCaption"))
        strXValue(0) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(0) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(0) = MISReportFx.GetXValueMapping(Val(strXValueIdx(0)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 2 ----------------------------------------------
        colXValue = MISReportFx.GetXValueQRMIS(Val(strXValueIdx(1)), Val(strXValueIdx(0)), Val(strXValueIdx(2)), 1)
        strXCaption(1) = Trim(colXValue.Item("XValueCaption"))
        strXValue(1) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(1) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(1) = MISReportFx.GetXValueMapping(Val(strXValueIdx(1)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 3 ----------------------------------------------
        colXValue = MISReportFx.GetXValueQRMIS(Val(strXValueIdx(2)), Val(strXValueIdx(0)), Val(strXValueIdx(1)), 2)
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
            strValue = GetInspectionName(Trim(Mid(arrParamString(25), 5, 10)))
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
    Private Function getWeekStartDateandEndDate(ByVal weekNumber As Integer, ByVal year As Integer) As String
        Dim dtStart As Date
        Dim dtend As Date
        Dim dt As DateTime = New DateTime(year, 1, 1).AddDays((weekNumber - 1) * 7)

        dtStart = dt
        While dtStart.DayOfWeek <> DayOfWeek.Sunday
            dtStart = dtStart.AddDays(-1)
        End While
        dtend = dtStart.AddDays(6)

        Return "2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtStart, MISReportFx.DateFormat) & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtend, MISReportFx.DateFormat)

    End Function
    Private Function getMonthStartDateAndEndDate(ByVal MonthNumber As Integer, ByVal year As Integer) As String
        Dim strValue As String
        Dim dtStart, dtend As Date

        strValue = "01-" & Format(MonthNumber, "00") & "-" & Format(year, "0000")
        dtStart = MISReportFx.CommonFxn.DateCheck.GetFirstDateOfMonth(MISReportFx.CommonFxn.DateCheck.GetStringToDate(strValue, MISReportFx.DateFormat))
        dtend = MISReportFx.CommonFxn.DateCheck.GetLastDateOfMonth(MISReportFx.CommonFxn.DateCheck.GetStringToDate(strValue, MISReportFx.DateFormat))

        Return "2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtStart, MISReportFx.DateFormat) & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtend, MISReportFx.DateFormat)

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

        '--   Make String for Qualtiy Calander--------------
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
               & Chr(34) & "220" & Chr(34) & ", " _
               & Chr(34) & "401041000" & Chr(34) & ", " _
               & Chr(34) & Replace(Replace(strDrillParamInfo, "#", "%23"), "&", "%26") & Chr(34) & ", " _
               & Chr(34) & Replace(Replace(strDrillParamText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
               & Chr(34) & Replace(Replace(strDrillFullText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
               & Chr(34) & "" & Chr(34) & ", " & Chr(34) & "1" & Chr(34) & ")'>"
            'strAnchorString = "<a class='questions' href='javascript:CallListing(" & Chr(34) & "220" & Chr(34) & ", " _
            '     & Chr(34) & "401041000" & Chr(34) & ", " _
            '     & Chr(34) & Replace(Replace(strDrillParamInfo, "#", "%23"), "&", "%26") & Chr(34) & ", " _
            '     & Chr(34) & Replace(Replace(strDrillParamText, "#", "%23"), "&", "%26") & Chr(34) & "," _
            '     & Chr(34) & Replace(Replace(strDrillFullText, "#", "%23"), "&", "%26") & Chr(34) & ")'> "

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
    Private Function GetInspectionName(ByVal ActivityID As String) As String
        GetInspectionName = ""
        GetInspectionName = MISReportFx.FrontObject.RetrieveInfo("GenMst", "pGenRowID = '" & Trim(ActivityID) & "'", "MainDescr") & " "
    End Function

#End Region

End Class
