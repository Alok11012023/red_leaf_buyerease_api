Imports Microsoft.VisualBasic
Imports System.DataType
Imports System.Web.mail
Imports System.Web
Imports System.Web.Configuration

Public Class POAgeingAnalysisV2
    Private MISReportFx As MISReports
    Private ds As DataSet
    Private dtTemp As DataTable

    Private strJoinON, strValueFormat, strDateFormat, strAddOnWhere, arrParamString(), arrMoreParamInfo(), strXCaption(2), strXValue(2), strXValueIDs(2), _
        strXValueIdx(2), strXValueSelIdx(2), strRowDataString, strColumnCaptionForValue, strYValueDivisor, startDate, endDate, strValue, arrDaysSlab() As String
    Private intReportLevel, iPrevSlab As Int16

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

        ' ---- More Criteria -----------------------------------------
        arrMoreParamInfo = MISReportFx.MoreCriteria.Split("|")
        If arrMoreParamInfo.Length < 10 Then ReDim Preserve arrMoreParamInfo(9)
        ' ------------------------------------------------------------
        startDate = arrParamString(2)
        endDate = arrParamString(3)

        strYValueDivisor = "1"


        ' ---- Days Slab ---------------------------------------------
        strValue = Trim(arrParamString(80))
        arrDaysSlab = strValue.Split("~")
        ' ------------------------------------------------------------


        ' -- Set Row Data --------------------------------------------------
        strJoinON = SetRowData()
        ' ------------------------------------------------------------------

        ' -- Set Additional Filter Criteria --------------------------------
        strAddOnWhere = GetAdditionalCriteria()
        ' ------------------------------------------------------------------
    End Sub
    Public Sub GenerateMISReport()
        Dim strQry As String
        ' -- Execute Query ----------------------------------------------
        strQry = GenerateQuery()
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

        ' -- Generate XML -----------------------------------------------
        If MISReportFx.OpenMode = 10 Then
            MISReportFx.MakeFileXML(MISReportFx.OpenMode, dtTemp)
            MISReportFx.Status = MISReports.enumStatus.Completed
            Exit Sub
        End If
        ' ---------------------------------------------------------------

        ' -- Generate Report --------------------------------------------
        ReportGenerateBussinessSummary(MISReportFx.OpenMode)
        ' ---------------------------------------------------------------

        ' -- Build Selection Criteria String -------------------------------
        strQry = BuildSelectionCriteriaMIS()
        MISReportFx.PutValue(MISReportFx.OpenMode, strQry)
        ' ------------------------------------------------------------------
    End Sub
    Private Sub ReportGenerateBussinessSummary(ByVal intMode As Integer)
        Dim i, j, k, intT1Count, intT2Count, intGroup3Count, iPOCount As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strValue, strDrillAnchor, strAnchor, strGroupString As String
        Dim dblPOValue As Double
        Dim blnGroup1Printed, blnGroup2Printed As Boolean
        Dim DateVal, EndDate As DateTime
        '----------------------------------------------------------

        FormatReportColumn(intMode)

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 2 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='7' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------      

        i = 0 : j = 0

        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : blnGroup1Printed = False
            intT1Count = 0

            Do While i < dtTemp.Rows.Count             ' Group 2 Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit Do
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : blnGroup2Printed = False
                intT2Count = 0
                intGroup3Count = dtTemp.Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ").Length

                While i < dtTemp.Rows.Count     ' Detail Loop
                    If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Then Exit While

                    If strGroupID3 = dtTemp.Rows(i).Item("GroupID3") Then
                        i += 1 : Continue While
                    End If

                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))

                    ' ---- Print Group Header 1 -----------------------------------------------
                    If Trim(strGroupName1) <> "" And Not blnGroup1Printed Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver questions Bold'>" & Trim(strGroupName1) & "</td>")
                        For k = 0 To 11
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight BorderTopSilver questions Bold'>&nbsp;</td>")
                        Next
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        blnGroup1Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 2 -----------------------------------------------
                    If Trim(strGroupName2) <> "" And Not blnGroup2Printed And intGroup3Count > 1 Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' align='left' valign='top' class='BorderRight " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>" & Trim(strGroupName2) & "</td>")
                        For k = 0 To 11
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;</td>")
                        Next
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        blnGroup2Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Details ------------------------------------------------------
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3)
                    strDrillAnchor = GetAnchorString(strGroupString, False)

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    If intGroup3Count > 1 Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='16%' align='left' valign='top' class='BorderTop BorderRight questions'>" & strDrillAnchor & Trim(dtTemp.Rows(i).Item("GroupName3")) & "</a>&nbsp;</td>")
                    Else
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='38%' align='left' valign='top' class='" & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strDrillAnchor _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName2"))) _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "" Or Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", " - ") _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName3"))) _
                            & "</a>&nbsp;</td>")
                    End If
                    strAnchor = ""

                    ' Total Pending
                    PrintSlabValue(strGroupID1, strGroupID2, strGroupID3, -1, iPOCount, dblPOValue, strGroupString, IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight")

                    ' Day's Slabing
                    iPrevSlab = 0
                    For k = 0 To arrDaysSlab.Length - 1
                        PrintSlabValue(strGroupID1, strGroupID2, strGroupID3, iPrevSlab, iPOCount, dblPOValue, strGroupString, IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight")
                        iPrevSlab = arrDaysSlab(k)
                    Next

                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                    ' -------------------------------------------------------------------------

                    i += 1 : intT2Count += 1
                End While       ' Detail Loop
                ' ---- Print Group 2 Footer - Totals --------------------------------------
                If Trim(strGroupName2) <> "" And intT2Count > 1 Then
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2)
                    strDrillAnchor = GetAnchorString(strGroupString, False)

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strDrillAnchor & "Sub Total</a>&nbsp;</td>")

                    strAnchor = GetAnchorString("21~65|" & strGroupString, True)

                    ' Total Pending
                    PrintSlabValue(strGroupID1, strGroupID2, "", -1, iPOCount, dblPOValue, strGroupString, IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight Bold")

                    ' Day's Slabing
                    iPrevSlab = 0
                    For k = 0 To arrDaysSlab.Length - 1
                        PrintSlabValue(strGroupID1, strGroupID2, "", iPrevSlab, iPOCount, dblPOValue, strGroupString, IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight Bold")
                        iPrevSlab = Val(arrDaysSlab(k))
                    Next

                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                End If
                intT1Count += 1
                ' -------------------------------------------------------------------------
            Loop       ' Group Loop
            ' ---- Print Group 1 Footer - Totals --------------------------------------
            If Trim(strGroupName1) <> "" And intT1Count > 1 Then
                strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1))
                strDrillAnchor = GetAnchorString(strGroupString, False)

                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='38%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strDrillAnchor & "Total</a>&nbsp;</td>")

                ' Total Pending
                PrintSlabValue(strGroupID1, "", "", -1, iPOCount, dblPOValue, strGroupString, IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight Bold")

                ' Day's Slabing
                iPrevSlab = 0
                For k = 0 To arrDaysSlab.Length - 1
                    PrintSlabValue(strGroupID1, "", "", iPrevSlab, iPOCount, dblPOValue, strGroupString, IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight Bold")
                    iPrevSlab = Val(arrDaysSlab(k))
                Next
               
                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            End If
            ' -------------------------------------------------------------------------
        End While       ' Group Loop

        ' ---- Print Summary - Grand Totals ---------------------------------------
        strDrillAnchor = GetAnchorString("", True)

        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' width='40%' align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>" & strDrillAnchor & "Grand Total</a>&nbsp;</td>")

        ' Total Pending
        PrintSlabValue("", "", "", -1, iPOCount, dblPOValue, intGroup3Count, "Bold BorderTopSilver BorderRightSilver BorderBottomSilver")

        ' Day's Slabing
        iPrevSlab = 0
        For k = 0 To arrDaysSlab.Length - 1
            PrintSlabValue("", "", "", iPrevSlab, iPOCount, dblPOValue, intGroup3Count, "Bold BorderTopSilver BorderRightSilver BorderBottomSilver")
            iPrevSlab = Val(arrDaysSlab(k))
        Next

        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr></table><br /><br /><br />")
        ' -------------------------------------------------------------------------

    End Sub

    Private Sub PrintSlabValue(ByVal strGroupID1 As String, ByVal strGroupID2 As String, ByVal strGroupID3 As String, ByVal SlabNo As Integer, ByRef POCount As Integer, ByRef POValue As Double, ByVal strGroupString As String, Optional ByVal sClass As String = "")
        Dim filter, strAnchor As String

        filter = "" : strAnchor = ""
        POCount = 0 : POValue = 0

        If strGroupID1 <> "" Then filter &= "GroupID1 = '" & strGroupID1 & "'"
        If strGroupID2 <> "" Then filter &= IIf(filter <> "", " And ", "") & "GroupID2 = '" & strGroupID2 & "'"
        If strGroupID3 <> "" Then filter &= IIf(filter <> "", " And ", "") & "GroupID3 = '" & strGroupID3 & "'"

        Dim dr() = dtTemp.Select(filter & IIf(SlabNo > -1, IIf(filter <> "", " And ", "") & " DayCount = " & SlabNo, ""))
        If dr.Length > 0 Then
            For m = 0 To dr.Length - 1
                POCount += Converts.ToInt32(dr(m)("POCount"))
                POValue += Converts.ToDouble(dr(m)("POValue"))
            Next
        End If

        strAnchor = GetAnchorString("21~0|24~1|2~" & DateTime.ParseExact(formatDate(Me.startDate), "dd-MM-yyyy", System.Globalization.CultureInfo.InvariantCulture).AddMonths(0 - (Math.Max(SlabNo, 3))).ToString("dd-MM-yyyy") & "|3~" & DateTime.ParseExact(formatDate(Me.startDate), "dd-MM-yyyy", System.Globalization.CultureInfo.InvariantCulture).AddMonths(0 - (Math.Max(SlabNo, 3) - 3)).ToString("dd-MM-yyyy") & "|" & strGroupString, True)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & sClass & " questions'>" & strAnchor & IIf(POCount > 0, POCount.ToString(), "") & "</a></td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & sClass & " questions'>" & strAnchor & IIf(POValue > 0, Format(POValue, strValueFormat), "") & "</a></td>")
    End Sub

    Public Sub FormatReportColumn(ByVal intMode As Integer)
        Dim strColumnHeading As String
        strColumnHeading = ""
        If Trim(strXCaption(0)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(2))

        MISReportFx.PutValue(intMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td rowspan='3' colspan='3' width='20%' align=center valign=middle class='silver BorderLeftSilver BorderTopSilver BorderRightSilver questions Bold'>" & strColumnHeading & "</td>")
        MISReportFx.PutValue(intMode, "<td width='80%' colspan='16' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>&nbsp;" & strColumnCaptionForValue & "&nbsp;</td>")
        MISReportFx.PutValue(intMode, "</tr>")

        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td colspan='2' width='10%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Total Pending</td>")
        iPrevSlab = 0
        For k = 0 To arrDaysSlab.Length - 2
            MISReportFx.PutValue(intMode, "<td colspan='2' width='10%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>" & iPrevSlab & "-" & Val(arrDaysSlab(k)) & " Days</td>")
            iPrevSlab = Val(arrDaysSlab(k))
        Next
        MISReportFx.PutValue(intMode, "<td colspan='2' width='10%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>More Than " & Val(arrDaysSlab(arrDaysSlab.Length - 1)) & " Days</td>")
        MISReportFx.PutValue(intMode, "</tr>")

        MISReportFx.PutValue(intMode, "<tr>")
        For k = 0 To arrDaysSlab.Length
            MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Count</td>")
            MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Value</td>")
        Next
        MISReportFx.PutValue(intMode, "</tr>")
    End Sub

    Private Function GetAnchorString(ByVal ReplaceStringValue As String, Optional ByVal Periodic As Boolean = True, Optional ByVal StartDate As DateTime = Nothing, Optional ByVal EndDate As DateTime = Nothing) As String
        Dim strAnchorString, strDrillParamInfo, strDrillParamText, strDrillFullText As String

        If MISReportFx.OpenMode > 5 Then Return ""

        ' ---- Initialize Values for Drill ----------------------------------------
        strDrillParamInfo = "" : strDrillParamText = "" : strDrillFullText = ""
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        If Not Periodic Then
            If Val(strXValueIdx(0)) < 1 And Val(strXValueIdx(1)) < 1 Then
                ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") _
                    & "33~1|34~$$NEXTLEVEL$$"
            ElseIf Val(strXValueIdx(0)) < 1 Then
                ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") _
                    & "33~1|34~" & strXValueIdx(2) & "|35~$$NEXTLEVEL$$"
            Else
                Return ""
            End If
        End If

        'If Not IsNothing(StartDate) AndAlso StartDate.Year > 1 Then
        '    ReplaceStringValue &= "|2~" & StartDate.ToString("dd-MM-yyyy")
        'Else : ReplaceStringValue &= "|2~" & Me.startDate
        'End If
        'If Not IsNothing(EndDate) AndAlso EndDate.Year > 1 Then
        '    ReplaceStringValue &= "|3~" & EndDate.ToString("dd-MM-yyyy")
        'Else : ReplaceStringValue &= "|3~" & Me.endDate
        'End If

        'If Periodic Then
        ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") & "0~MIS088|25~1|26~|27~0|28~|29~1|30~" & Val(arrParamString(26)) & "|33~1"
        ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") & "38~0"
        'End If
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & IIf(Periodic, "7", "0") & Chr(34) & ", " _
             & Chr(34) & IIf(Periodic, "MIS088", "MIS074") & Chr(34) & ", " _
             & Chr(34) & IIf(Periodic, "401071000", "401085000") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamInfo, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillFullText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strRowDataString, "#", "%23"), "&", "%26") & Chr(34) & ")'>"
        ' -------------------------------------------------------------------------

        Return strAnchorString
    End Function

    Private Function formatDate(ByVal sDate As String) As String
        Dim arr() As String = Split(sDate, "-")
        arr(0) = IIf(arr(0).Length = 1, "0" & arr(0), arr(0))
        arr(1) = IIf(arr(1).Length = 1, "0" + arr(1), arr(1))
        Return arr(0) & "-" + arr(1) & "-" + arr(2)
    End Function

#Region " Generate Query "
    Public Function GenerateQuery() As String
        Dim strQry, strView, strRepCurrSymbol, strYValue, sWhere, sDateField, strGroupQry, strSlabQry As String

        strQry = "" : sWhere = ""
        ' ============== Fetch Data ======================================================================
        MISReportFx.ProcessMessage = "Retrieving Data.."

        ' -- If Cell Data is Value -----------------------------------------
        If Val(arrParamString(26)) <= 5 Then
            strValueFormat = "##,##0.00;(##,###.00)"
            If Val(arrParamString(26)) = 2 Then
                strRepCurrSymbol = Trim(MISReportFx.CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name))
            Else
                strRepCurrSymbol = Trim(MISReportFx.CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name))
            End If
            strColumnCaptionForValue &= "Value in " & strRepCurrSymbol

            strYValueDivisor = IIf(Val(arrParamString(26)) = 2, "ISNULL(gdCurr.ConvINR,1)", "ISNULL(gdCurr.ConvUS,1)")


            ' -- Currency Conversion -------------------------------------------
            strJoinON &= " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'') " & _
                " 	And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
                " 			Where gdCurr1.GenRowID = gdCurr.GenRowID " & _
                "               And " & IIf(Val(arrParamString(26)) = 2, "gdCurr.ConvINR", "gdCurr.ConvUS") & " > 0 " & _
                "               And gdCurr1.ConvDate <= POMIS.Dt " & _
                "           Order by ConvDate Desc) "
            ' ------------------------------------------------------------------
        Else
            strValueFormat = "##,##0;(##,###)"
            If Val(arrParamString(26)) = 12 Then
                strColumnCaptionForValue &= "Item Count"
            ElseIf Val(arrParamString(26)) = 11 Then
                strColumnCaptionForValue &= "PO Count"
            Else : strColumnCaptionForValue &= "Unit(s)"
            End If
        End If

        ' -- Date Range -------------------------------------------------
        arrParamString(24) = 1
        Select Case Val(arrParamString(24))
            Case 1 : sDateField = "POMIS.OrdBookDt"
            Case 2 : sDateField = "POItemHdr.ConfirmDelDt"
            Case 3 : sDateField = "ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)"
            Case Else : sDateField = "POMIS.Dt"
        End Select

        sWhere &= " And " & sDateField & " BETWEEN " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
         "           And DateAdd(ss, -1, DateAdd(d, 1, " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & ")) "
        ' ------------------------------------------------------------------

        ' -- Cell Value ----------------------------------------------------
        strYValue = ""
        If Val(arrParamString(26)) <= 5 Then       ' Value
            strYValue = "(" & " ISNULL(POMIS.Value,0) " & "*" & strYValueDivisor & ")"
        ElseIf Val(arrParamString(26)) <= 10 Then       ' Qty
            strYValue = " ISNULL(POMIS.Qty,0) "
        Else                                    ' Qty
            strYValue = " 1 "
        End If
        ' ------------------------------------------------------------------

        strGroupQry = " " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3 "

        strGroupQry = Replace(Replace(Replace(strGroupQry, "#Date#", arrParamString(2)), "#sDateField#", sDateField), "#PeriodType#", Val(arrParamString(25)))


        strGroupQry = Replace(strGroupQry, "POMIS.OrdBookDt", "ISNULL(POHdr.BuyerPODt, ISNULL(POHdr.ReciptDate, POHdr.recDt))")
        If arrDaysSlab.Length < 2 Then
            arrDaysSlab = Split("15|30|45|60|90|90", "|")
        End If
        iPrevSlab = 0
        strSlabQry = " Case "
        If arrDaysSlab.Length > 1 Then
            For k = 0 To arrDaysSlab.Length - 2
                strSlabQry &= "   When t.DayCount Between " & iPrevSlab & " and " & Val(arrDaysSlab(k)) & " then " & iPrevSlab & " "
                iPrevSlab = Val(arrDaysSlab(k))
            Next
        End If
        strSlabQry &= "Else " & Val(arrDaysSlab(arrDaysSlab.Length - 1)) & " End As DayCount"


        ' -- Earlier Orders ---------------------------------------------
        strQry &= "" & _
            " Select t.GroupID1, t.GroupName1, t.GroupID2, t.GroupName2, t.GroupID3, t.GroupName3, " & _
            " ISNULL(Sum(t.POCount),0) As POCount, ISNULL(Sum(Value),0) As POValue, t.[Status], " & _
            " " & strSlabQry

        strQry &= " From " & _
            " ("
        If Val(arrParamString(25)) = 0 Then
            strQry &= "   Select " & strGroupQry & _
                "   ,1 As POCount, Sum((POItemHdr.Qty - ISNULL(POItemHdr.ShippedQty, 0)) * ISNULL(POItemHdr.AvgPrice, POItemHdr.Price) * " & strYValueDivisor & ") As Value, " & _
                "   0 as [Status], DateDiff(Day,ISNULL(POHdr.BuyerPODt,ISNULL(POHdr.ReciptDate, POHdr.recDt))," & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & ") As DayCount " & _
                "   From POItemHdr " & _
                "   Inner Join POHdr On POHdr.pRowID = POItemHdr.POID " & _
                " " & Replace(strJoinON, "POMIS.Dt", "POHdr.ReciptDate") & " " & _
                "   Where 1=1 " & _
                "       And ISNULL(POHdr.BuyerPODt, ISNULL(POHdr.ReciptDate, POHdr.recDt)) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                "       And Not (ISNULL(POItemHdr.ShippedQty, 0) >= POItemHdr.Qty And POItemHdr.ShipDt < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & ") " & _
                "       And Not ((POHdr.Status = '50' Or POItemHdr.Status = '50') And POItemHdr.recDt < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & ") " & _
                "       And (CONVERT(int, POHdr.[Status]) IN (0) Or (POHdr.Status = 0 And POItemHdr.[Status] IN (0))) AND POItemHdr.Qty > ISNULL(POItemHdr.ShippedQty, 0) " & _
                "       " & strAddOnWhere & _
                "   Group By POHdr.pRowID, " & Replace(Replace(Replace(Replace(Replace(Replace(Replace(strGroupQry, "As GroupID1", ""), "As GroupName1", ""), "As GroupID2", ""), "As GroupName2", ""), "As GroupID3", ""), "As GroupName3", ""), "'' ,", "") & _
                "       ,ISNULL(POHdr.BuyerPODt,ISNULL(POHdr.ReciptDate, POHdr.recDt))" & _
                " "
        ElseIf Val(arrParamString(25)) = 20 Then    ' Hold
            strQry &= "           " & _
                "   Select " & strGroupQry & _
                "   ,1 As POCount, Sum((POItemHdr.Qty - ISNULL(POItemHdr.ShippedQty, 0)) * ISNULL(POItemHdr.AvgPrice, POItemHdr.Price) * " & strYValueDivisor & ") As Value, " & _
                "   20 as [Status], DateDiff(Day,ISNULL(POItemModLog.recDt,POModLog.recDt)," & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & ") As DayCount " & _
                "   From POItemHdr POItemHdr " & _
                "   Inner Join POHdr On POHdr.pRowID = POItemHdr.POID " & _
                "   LEFT JOIN " & _
                "   (" & _
                "       SELECT t.Rank, CASE WHEN CONVERT(SMALLINT,t.ContextType) IN (29) THEN recDt ELSE NULL END AS recDt, t.ContextID FROM " & _
                "       (" & _
                "           SELECT ROW_NUMBER() OVER(PARTITION BY ContextID ORDER BY recDt DESC) AS RANK, ContextType, recDt, ContextID " & _
                "           FROM ModLog" & _
                "           WHERE ContextTable = 'POHdr'" & _
                "       )t" & _
                "       WHERE t.Rank = 1" & _
                "   ) POModLog ON POModLog.ContextID = POHdr.pRowID" & _
                "   LEFT JOIN " & _
                "   (" & _
                "       SELECT t.Rank, CASE WHEN CONVERT(SMALLINT,t.ContextType) IN (49) THEN recDt ELSE NULL END AS recDt, t.ContextID  FROM " & _
                "         (" & _
                "            SELECT ROW_NUMBER() OVER(PARTITION BY ContextID ORDER BY recDt DESC) AS RANK, ContextType, recDt, ContextID " & _
                "            FROM ModLog" & _
                "            WHERE ContextTable = 'POItemHdr'" & _
                "       )t" & _
                "       WHERE t.Rank = 1" & _
                "   ) POItemModLog ON POItemModLog.ContextID = POItemHdr.pRowID" & _
                " " & Replace(strJoinON, "POMIS.Dt", "POHdr.ReciptDate") & " " & _
                "   Where (CONVERT(int, POHdr.[Status]) IN (20) Or POItemHdr.[Status] IN (20)) AND POItemHdr.Qty > ISNULL(POItemHdr.ShippedQty, 0) " & _
                "       And ISNULL(POHdr.BuyerPODt, ISNULL(POHdr.ReciptDate, POHdr.recDt)) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                "       " & strAddOnWhere & _
                "   Group By POHdr.pRowID, " & Replace(Replace(Replace(Replace(Replace(Replace(Replace(strGroupQry, "As GroupID1", ""), "As GroupName1", ""), "As GroupID2", ""), "As GroupName2", ""), "As GroupID3", ""), "As GroupName3", ""), "'' ,", "") & _
                "       ,ISNULL(POHdr.BuyerPODt,ISNULL(POHdr.ReciptDate, POHdr.recDt)),ISNULL(POItemModLog.recDt,POModLog.recDt)"
        ElseIf Val(arrParamString(25)) = 40 Then    'Open & OnHold
            strQry &= "   Select " & strGroupQry & _
               "   ,1 As POCount, Sum((POItemHdr.Qty - ISNULL(POItemHdr.ShippedQty, 0)) * ISNULL(POItemHdr.AvgPrice, POItemHdr.Price) * " & strYValueDivisor & ") As Value, " & _
               "   0 as [Status], DateDiff(Day,ISNULL(POHdr.BuyerPODt,ISNULL(POHdr.ReciptDate, POHdr.recDt))," & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & ") As DayCount " & _
               "   From POItemHdr " & _
               "   Inner Join POHdr On POHdr.pRowID = POItemHdr.POID " & _
               " " & Replace(strJoinON, "POMIS.Dt", "POHdr.ReciptDate") & " " & _
               "   Where 1=1 " & _
               "       And ISNULL(POHdr.BuyerPODt, ISNULL(POHdr.ReciptDate, POHdr.recDt)) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
               "       And Not (ISNULL(POItemHdr.ShippedQty, 0) >= POItemHdr.Qty And POItemHdr.ShipDt < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & ") " & _
               "       And Not ((POHdr.Status = '50' Or POItemHdr.Status = '50') And POItemHdr.recDt < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & ") " & _
               "       And (CONVERT(int, POHdr.[Status]) IN (0) Or (POHdr.Status in (0,20) And POItemHdr.[Status] IN (0,20))) AND POItemHdr.Qty > ISNULL(POItemHdr.ShippedQty, 0) " & _
               "       " & strAddOnWhere & _
               "   Group By POHdr.pRowID, " & Replace(Replace(Replace(Replace(Replace(Replace(Replace(strGroupQry, "As GroupID1", ""), "As GroupName1", ""), "As GroupID2", ""), "As GroupName2", ""), "As GroupID3", ""), "As GroupName3", ""), "'' ,", "") & _
               "       ,ISNULL(POHdr.BuyerPODt,ISNULL(POHdr.ReciptDate, POHdr.recDt))" & _
               " "
        Else    ' 50 - Cancelled
            strQry &= "           " & _
                "   Select " & strGroupQry & _
                "   ,1 As POCount, Sum((POItemHdr.Qty - ISNULL(POItemHdr.ShippedQty, 0)) * ISNULL(POItemHdr.AvgPrice, POItemHdr.Price) * " & strYValueDivisor & ") As Value, " & _
                "   50 as [Status], DateDiff(Day,ISNULL(POItemModLog.recDt,POModLog.recDt)," & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & ") As DayCount " & _
                "   From POItemHdr POItemHdr " & _
                "   Inner Join POHdr On POHdr.pRowID = POItemHdr.POID " & _
                "   LEFT JOIN " & _
                "   (" & _
                "       SELECT t.Rank, CASE WHEN CONVERT(SMALLINT,t.ContextType) IN (27,28) THEN recDt ELSE NULL END AS recDt, t.ContextID FROM " & _
                "       (" & _
                "           SELECT ROW_NUMBER() OVER(PARTITION BY ContextID ORDER BY recDt DESC) AS RANK, ContextType, recDt, ContextID " & _
                "             FROM ModLog" & _
                "             WHERE ContextTable = 'POHdr'" & _
                "       )t" & _
                "       WHERE t.Rank = 1" & _
                "   ) POModLog ON POModLog.ContextID = POHdr.pRowID" & _
                "   LEFT JOIN " & _
                "   (" & _
                "       SELECT t.Rank, CASE WHEN CONVERT(SMALLINT,t.ContextType) IN (47,48) THEN recDt ELSE NULL END AS recDt, t.ContextID  FROM " & _
                "         (" & _
                "            SELECT ROW_NUMBER() OVER(PARTITION BY ContextID ORDER BY recDt DESC) AS RANK, ContextType, recDt, ContextID " & _
                "           FROM ModLog" & _
                "             WHERE ContextTable = 'POItemHdr'" & _
                "       )t" & _
                "       WHERE t.Rank = 1" & _
                "   ) POItemModLog ON POItemModLog.ContextID = POItemHdr.pRowID" & _
                " " & Replace(strJoinON, "POMIS.Dt", "POHdr.ReciptDate") & " " & _
                "   Where (CONVERT(int, POHdr.[Status]) IN (50) Or POItemHdr.[Status] IN (50)) AND POItemHdr.Qty > ISNULL(POItemHdr.ShippedQty, 0) " & _
                "       And ISNULL(POHdr.BuyerPODt, ISNULL(POHdr.ReciptDate, POHdr.recDt)) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                "       " & strAddOnWhere & _
                "   Group By POHdr.pRowID, " & Replace(Replace(Replace(Replace(Replace(Replace(Replace(strGroupQry, "As GroupID1", ""), "As GroupName1", ""), "As GroupID2", ""), "As GroupName2", ""), "As GroupID3", ""), "As GroupName3", ""), "'' ,", "") & _
                "       ,ISNULL(POHdr.BuyerPODt,ISNULL(POHdr.ReciptDate, POHdr.recDt)),ISNULL(POItemModLog.recDt,POModLog.recDt)"
        End If
        strQry &= " )t " & _
            " Group By [Status], t.GroupID1, t.GroupName1, t.GroupID2, t.GroupName2, t.GroupID3, t.GroupName3, " & _
            " " & Replace(strSlabQry, "As DayCount", "") & _
            " Order By [Status], GroupName1, GroupName2, GroupName3 "
        ' ---------------------------------------------------------------

        Return strQry
    End Function

    Private Function GetAdditionalCriteria() As String
        Dim strSelQry, strValue As String

        strSelQry = ""
        ' -- Team Filter --------------------------------------------------
        strSelQry &= "  And " & MISReportFx.POFxn.GetUserInPOTeamCount(, , MISReportFx.ContactType, MISReportFx.UserID, MISReportFx.IsSrMgmt, MISReportFx.ContactID, MISReportFx.AssoContactID) & " > 0  "
        ' -- End - Team Filter --------------------------------------------

        ' -- PO Types ---------------------------------------------------
        strSelQry &= " And Convert(int, POHdr.POType) < 50 "
        If Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then
            strSelQry &= " And Convert(int, POHdr.POType) in (" & Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) & ") "
        End If
        ' ------------------------------------------------------------------

        '' -- Date Range -------------------------------------------------
        'Select Case Val(arrParamString(24))
        '    Case 1 : strValue = "POMIS.OrdBookDt"
        '    Case 2 : strValue = "POItemHdr.ConfirmDelDt"
        '    Case 3 : strValue = "ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)"
        '    Case Else : strValue = "POMIS.Dt"
        'End Select
        'strSelQry &= " And " & strValue & " BETWEEN " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
        ' "           And DateAdd(ss, -1, DateAdd(d, 1, " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & ")) "
        '' ------------------------------------------------------------------

        '' --- Handling Filter Criteria ---------------------------------
        ' Customer; Buyer; Department; Customer Country
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CustomerID", arrParamString(81))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.BuyerID", arrParamString(83))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.DeptID", arrParamString(84))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(85), "POHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.CustomerID And aAddr.AddrType = '01' ##WHERE##)")

        ' Vendor; Vendor Contact; Vendor Country; Vendor Zone
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.VendorID", arrParamString(82))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MerchID", arrParamString(86))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(87), "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE##)")
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.ZoneID", arrParamString(88), "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE##)")

        ' Product Category
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.chrVal1", arrParamString(89), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
            " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")


        ' Product Sub-Category
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.pGenRowID", arrParamString(90), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
             " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
             " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
             " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
             " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Product
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ProdID", arrParamString(90), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Team; MR; QR; LR; QPA
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.TeamID", arrParamString(92))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MRTeam", arrParamString(93))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.QRID", arrParamString(94))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.LRID", arrParamString(95))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.QPAID", arrParamString(96))

        ' Season; Currency; Price Term; Payment Term; Shipment Term
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.SeasonID", arrParamString(97))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CurrencyID", arrParamString(98))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.PriceTermID", arrParamString(99))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.PaymentID", arrParamString(100))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.ShipmentTerms", arrParamString(101))

        ' Base Material Category
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join vwItemMstMaterials ItmMat on ItmMat.ItemID = POItemDtl.ItemID " & _
            " Inner Join MaterialMst mm On mm.pRowID = ItmMat.MaterialID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("mm.CategoryID", arrParamString(102), strValue)

        ' Base Material
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join vwItemMstMaterials ItmMat on ItmMat.ItemID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItmMat.MaterialID", arrParamString(103), strValue)

        ' Production Route
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.TnAID", arrParamString(104), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Composition
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ComposID", arrParamString(105), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")


        ' Quota Category
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.QCatgID", arrParamString(106), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Ship Via
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.ShipModeID", arrParamString(107))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfLoadingID", arrParamString(108))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfDischargeID", arrParamString(109))

        ' Project Name
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.ProjectName", arrParamString(110))

        ' 111 - Reserved

        ' Team Coordinator
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("th.CoUserID", arrParamString(112), "POHdr.TeamID in (Select th.pRowID From TeamHdr th " & _
            " Where th.pRowID = POHdr.TeamID ##WHERE##)")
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
        strXValueIdx(0) = Val(IIf(String.IsNullOrEmpty(arrParamString(33)), "95", arrParamString(33)))     ' 12
        '95=Period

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
    Private Function BuildSelectionCriteriaMIS() As String
        Dim strSelCriteria As String

        strSelCriteria = MISReportFx.SelectionCriteriaFullText
        If Trim(MISReportFx.URepID) <> "" And Trim(MISReportFx.ReportFooter) <> "" Then
            strSelCriteria = MISReportFx.ReportFooter
        End If

        ' --- Handling Special Criteria, if any ------------------------
        If Trim(MISReportFx.URepID) = "" Then
            strSelCriteria &= IIf(Trim(strSelCriteria) <> "", "<br />", "") _
                & "Value in " & MISReportFx.CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name) & " " _
                & " for the" & MISReportFx.CommonFxn.DateCheck.GetDateRange(arrParamString(2), arrParamString(3), MISReportFx.DateFormat, True)
        End If
        ' --------------------------------------------------------------
        If InStr("--6--8--10--", "-" & Format(Val(MISReportFx.OpenMode), "0") & "-") < 1 Then
            strSelCriteria = "<p class='question'>" & strSelCriteria & "</p>"
        End If

        Return strSelCriteria
    End Function
#End Region
End Class