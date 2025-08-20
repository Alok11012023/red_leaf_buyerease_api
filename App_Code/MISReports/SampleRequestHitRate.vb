Imports Microsoft.VisualBasic
Imports System.Web.Mail
Imports System.Web
Imports System.Web.Configuration

Public Class SampleRequestHitRate
    Private MISReportFx As MISReports
    Private ds As DataSet
    Private dtHdr, dtHdrCol As DataTable

    Private arrParamString(), arrParamText(), arrMoreParamInfo(), strXCaption(3), strXValue(3), strXValueIDs(3), strXValueSeq(3), strXValueIdx(3), strXValueSelIdx(3), strRowDataString As String
    Private strJoinON, strAddOnWhere, strValueFormat As String
    Private intReportLevel As Int16
    Private IsVendor, IsMR As Boolean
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
        strQry = GenerateSampleRequestHitRateQuery()
        ' ---------------------------------------------------------------

        ' -- Execute Query ----------------------------------------------
        Try
            ds = MISReportFx.CommonFxn.GetData(strQry)
            dtHdr = ds.Tables(0)
            dtHdrCol = dtHdr.DefaultView.ToTable(True, "ColumnID1", "ColumnName1")
        Catch ex As Exception
            MISReportFx.Status = MISReports.enumStatus.ErrorInProcessing
            MISReportFx.ProcessMessage = ex.Message
            Exit Sub
        End Try

        If dtHdr.Rows.Count < 1 Then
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
            MISReportFx.MakeFileXML(MISReportFx.OpenMode, dtHdr)
            MISReportFx.Status = MISReports.enumStatus.Completed
            Exit Sub
        End If
        ' ---------------------------------------------------------------

        ' -- Generate Report --------------------------------------------
        GenerateampleRequestStatisticalAnalysisReport(MISReportFx.OpenMode)
        ' ---------------------------------------------------------------

        ' -- Build Selection Criteria String -------------------------------
        strValue = BuildSelectionCriteriaMIS()
        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        ' ------------------------------------------------------------------

    End Sub

#Region " Report - Sample Request Statistical Analysis "
    Private Sub GenerateampleRequestStatisticalAnalysisReport(ByVal intMode As Integer)
        Dim i, k, intT1Count, intT2Count, intGroup3Count, intTotalColCount As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strValue, strAnchor, strGroupString, strColumnString As String
        Dim blnGroup1Printed, blnGroup2Printed As Boolean
        Dim dblVal, dblSRCount, dblPOCount, dblPOValue As Double
        Dim dblHTSRCount, dblHTPOCount, dblHTPOValue As Double
        Dim dblT2SRCount(), dblT2POCount(), dblT2POValue() As Double
        Dim dblT1SRCount(), dblT1POCount(), dblT1POValue() As Double
        Dim dblT0SRCount(), dblT0POCount(), dblT0POValue() As Double
        Dim drCol() As DataRow

        ' ---- If No Data ---------------------------------------------------------
        If dtHdr.Rows.Count < 1 Then Exit Sub
        ' -------------------------------------------------------------------------

        FormatReportColumn(intMode, intTotalColCount)

        i = 0 : ReDim dblT0SRCount(dtHdrCol.Rows.Count) : ReDim dblT0POCount(dtHdrCol.Rows.Count) : ReDim dblT0POValue(dtHdrCol.Rows.Count)

        While i < dtHdr.Rows.Count             ' Group 1 Loop
            strGroupID1 = Trim(dtHdr.Rows(i).Item("GroupID1"))
            strGroupName1 = Trim(dtHdr.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : blnGroup1Printed = False : intT1Count = 0
            ReDim dblT1SRCount(dtHdrCol.Rows.Count) : ReDim dblT1POCount(dtHdrCol.Rows.Count) : ReDim dblT1POValue(dtHdrCol.Rows.Count)

            Do While i < dtHdr.Rows.Count AndAlso strGroupID1 = Trim(dtHdr.Rows(i).Item("GroupID1"))
                strGroupID2 = Trim(dtHdr.Rows(i).Item("GroupID2"))
                strGroupName2 = Trim(dtHdr.Rows(i).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : blnGroup2Printed = False
                intT2Count = 0 : intGroup3Count = dtHdr.Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ").Length
                ReDim dblT2SRCount(dtHdrCol.Rows.Count) : ReDim dblT2POCount(dtHdrCol.Rows.Count) : ReDim dblT2POValue(dtHdrCol.Rows.Count)

                While i < dtHdr.Rows.Count AndAlso strGroupID1 = Trim(dtHdr.Rows(i).Item("GroupID1")) AndAlso strGroupID2 = Trim(dtHdr.Rows(i).Item("GroupID2"))   ' Detail Loop
                    strGroupID3 = Trim(dtHdr.Rows(i).Item("GroupID3"))
                    strGroupName3 = Trim(dtHdr.Rows(i).Item("GroupName3"))

                    ' ---- Print Group Header 1 -----------------------------------------------
                    If Trim(strGroupID1) <> "" AndAlso Not blnGroup1Printed Then
                        MISReportFx.PutValue(intMode, "<tr class='yellow'>")
                        MISReportFx.PutValue(intMode, "<td colspan='3' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver questions Bold'>" & Trim(strGroupName1) & "</td>")
                        MISReportFx.PutValue(intMode, "<td colspan='" & (intTotalColCount - 3) & "' align='left' valign='top' class='BorderRightSilver BorderTopSilver questions Bold'>&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "</tr>")
                        blnGroup1Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 2 -----------------------------------------------
                    If Trim(strGroupID2) <> "" AndAlso Not blnGroup2Printed AndAlso intGroup3Count > 1 Then
                        MISReportFx.PutValue(intMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                        MISReportFx.PutValue(intMode, "<td align='left' valign='top' class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td colspan='2' align='left' valign='top' class='BorderRight " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>" & Trim(strGroupName2) & "</td>")
                        MISReportFx.PutValue(intMode, "<td colspan='" & (intTotalColCount - 3) & "' align='left' valign='top' class='BorderRightSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "</tr>")
                        blnGroup2Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Detail -------------------------------------------------------
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3)
                    strAnchor = GetAnchorStringMIS020Detail(strGroupString, intReportLevel > 2)

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    If intGroup3Count > 1 Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questext2'>" & strAnchor & IIf(Trim(dtHdr.Rows(i).Item("GroupID3")) = "" And Trim(dtHdr.Rows(i).Item("GroupName2")) <> "", Trim(dtHdr.Rows(i).Item("GroupName2")), Trim(dtHdr.Rows(i).Item("GroupName3"))) & "</a>&nbsp;</td>")
                    Else
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='38%' align='left' valign='top' class='" & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strAnchor _
                            & IIf(Trim(dtHdr.Rows(i).Item("GroupName2")) = "", "", Trim(dtHdr.Rows(i).Item("GroupName2"))) _
                            & IIf(Trim(dtHdr.Rows(i).Item("GroupName2")) = "" OrElse Trim(dtHdr.Rows(i).Item("GroupName3")) = "", "", " - ") _
                            & IIf(Trim(dtHdr.Rows(i).Item("GroupName3")) = "", "", Trim(dtHdr.Rows(i).Item("GroupName3"))) _
                            & "</a>&nbsp;</td>")
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Column Data --------------------------------------------------
                    dblHTSRCount = 0 : dblHTPOCount = 0 : dblHTPOValue = 0
                    For k = 0 To dtHdrCol.Rows.Count

                        dblSRCount = 0 : dblPOCount = 0 : dblPOValue = 0 : strColumnString = ""

                        If k < dtHdrCol.Rows.Count Then
                            strValue = " GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' And GroupID3 = '" & strGroupID3 & "' AND ColumnID1 = '" & Trim(dtHdrCol.Rows(k).Item("ColumnID1")) & "' "
                            drCol = dtHdr.Select(strValue)
                            If drCol.Length > 0 Then
                                dblSRCount = Val(drCol(0).Item("SRCount"))
                                dblPOCount = Val(drCol(0).Item("POCount"))
                                dblPOValue = Val(drCol(0).Item("POValue"))
                            End If
                            dblHTSRCount += dblSRCount : dblHTPOCount += dblPOCount : dblHTPOValue += dblPOValue
                            dblT2SRCount(k) = Val(dblT2SRCount(k)) + dblSRCount : dblT2POCount(k) = Val(dblT2POCount(k)) + dblPOCount : dblT2POValue(k) = Val(dblT2POValue(k)) + dblPOValue
                            dblT1SRCount(k) = Val(dblT1SRCount(k)) + dblSRCount : dblT1POCount(k) = Val(dblT1POCount(k)) + dblPOCount : dblT1POValue(k) = Val(dblT1POValue(k)) + dblPOValue
                            dblT0SRCount(k) = Val(dblT0SRCount(k)) + dblSRCount : dblT0POCount(k) = Val(dblT0POCount(k)) + dblPOCount : dblT0POValue(k) = Val(dblT0POValue(k)) + dblPOValue

                            If Trim(dtHdrCol.Rows(k).Item("ColumnName1")) = "" Then Continue For
                            strColumnString = strXValueSelIdx(3) & "~" & Trim(dtHdrCol.Rows(k).Item("ColumnID1")) & "~" & Trim(dtHdrCol.Rows(k).Item("ColumnName1"))
                        Else
                            dblSRCount = dblHTSRCount : dblPOCount = dblHTPOCount : dblPOValue = dblHTPOValue
                        End If


                        '' SR Count
                        strAnchor = GetAnchorStringMIS020Detail(strGroupString & "|" & strColumnString, True)
                        MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & IIf(dblSRCount > 0, strAnchor & Format(dblSRCount, "##,##0") & "</a>", "&nbsp;") & "</td>")

                        '' Nom Apple not in PO
                        strAnchor = GetAnchorStringMIS020Detail(strGroupString & "|" & strColumnString, True, False, 13)
                        dblVal = dblSRCount - dblPOCount
                        MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & IIf(dblVal > 0, strAnchor & Format(dblVal, "##,##0") & "</a>", "&nbsp;") & "</td>")

                        '' PO Value
                        strAnchor = GetAnchorStringMIS020Detail(strGroupString & "|" & strColumnString, True, True)
                        dblVal = IIf(Val(arrParamString(26)) > 5, dblPOValue, dblPOCount)
                        MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & IIf(dblVal > 0, strAnchor & Format(dblVal, "##,##0") & "</a>", "&nbsp;") & "</td>")

                        '' %age
                        strAnchor = "" : dblVal = 0
                        If dblSRCount > 0 And dblPOCount > 0 Then dblVal = (dblPOCount * 100) / dblSRCount
                        MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRightSilver questext2'>" & IIf(dblVal > 0, strAnchor & Format(dblVal, "##,##0.00") & "</a>", "&nbsp;") & "</td>")

                    Next
                    ' -------------------------------------------------------------------------

                    MISReportFx.PutValue(intMode, "</tr>")

                    ' ---- Skip Records -------------------------------------------------------
                    Do While i < dtHdr.Rows.Count AndAlso Trim(dtHdr.Rows(i).Item("GroupID1")) = Trim(strGroupID1) AndAlso Trim(dtHdr.Rows(i).Item("GroupID2")) = Trim(strGroupID2) AndAlso Trim(dtHdr.Rows(i).Item("GroupID3")) = Trim(strGroupID3)     ' Detail Loop
                        i += 1
                    Loop
                    intT2Count += 1
                    ' -------------------------------------------------------------------------
                End While
                '' ---- Print Group 2 Footer - Totals --------------------------------------
                If Trim(strGroupName2) <> "" And intT2Count > 1 Then
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2)
                    strAnchor = GetAnchorStringMIS020Detail(strGroupString, intReportLevel > 2)

                    MISReportFx.PutValue(intMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                    MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(intMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & "Sub Total</a>&nbsp;</td>")

                    dblHTSRCount = 0 : dblHTPOCount = 0 : dblHTPOValue = 0
                    For k = 0 To dtHdrCol.Rows.Count

                        dblSRCount = 0 : dblPOCount = 0 : dblPOValue = 0 : strColumnString = ""

                        If k < dtHdrCol.Rows.Count Then
                            dblSRCount = Val(dblT2SRCount(k)) : dblPOCount = Val(dblT2POCount(k)) : dblPOValue = Val(dblT2POValue(k))
                            dblHTSRCount += dblSRCount : dblHTPOCount += dblPOCount : dblHTPOValue += dblPOValue

                            If Trim(dtHdrCol.Rows(k).Item("ColumnName1")) = "" Then Continue For
                            strColumnString = strXValueSelIdx(3) & "~" & Trim(dtHdrCol.Rows(k).Item("ColumnID1")) & "~" & Trim(dtHdrCol.Rows(k).Item("ColumnName1"))
                        Else
                            dblSRCount = dblHTSRCount : dblPOCount = dblHTPOCount : dblPOValue = dblHTPOValue
                        End If

                        '' SR Count
                        strAnchor = GetAnchorStringMIS020Detail(strGroupString & "|" & strColumnString, True)
                        MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTop BorderRight questext2'>" & IIf(dblSRCount > 0, strAnchor & Format(dblSRCount, "##,##0") & "</a>", "&nbsp;") & "</td>")

                        '' Nom Apple not in PO
                        strAnchor = GetAnchorStringMIS020Detail(strGroupString & "|" & strColumnString, True, False, 13)
                        dblVal = dblSRCount - dblPOCount
                        MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTop BorderRight questext2'>" & IIf(dblVal > 0, strAnchor & Format(dblVal, "##,##0") & "</a>", "&nbsp;") & "</td>")

                        '' PO Value
                        strAnchor = GetAnchorStringMIS020Detail(strGroupString & "|" & strColumnString, True, True)
                        dblVal = IIf(Val(arrParamString(26)) > 5, dblPOValue, dblPOCount)
                        MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTop BorderRight questext2'>" & IIf(dblVal > 0, strAnchor & Format(dblVal, "##,##0") & "</a>", "&nbsp;") & "</td>")

                        '' %age
                        strAnchor = "" : dblVal = 0
                        If dblSRCount > 0 And dblPOCount > 0 Then dblVal = (dblPOCount * 100) / dblSRCount
                        MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTop BorderRightSilver questext2'>" & IIf(dblVal > 0, strAnchor & Format(dblVal, "##,##0.00") & "</a>", "&nbsp;") & "</td>")

                    Next

                    MISReportFx.PutValue(intMode, "</tr>")
                End If
                intT1Count += 1
            Loop
            ' ---- Print Group 1 Footer - Totals --------------------------------------
            If Trim(strGroupName1) <> "" And intT1Count > 1 Then
                strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1)
                strAnchor = GetAnchorStringMIS020Detail(strGroupString, intReportLevel > 2)

                MISReportFx.PutValue(intMode, "<tr class='yellow'>")
                MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                MISReportFx.PutValue(intMode, "<td colspan='2' width='38%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & "Total</a>&nbsp;</td>")

                dblHTSRCount = 0 : dblHTPOCount = 0 : dblHTPOValue = 0
                For k = 0 To dtHdrCol.Rows.Count

                    dblSRCount = 0 : dblPOCount = 0 : dblPOValue = 0 : strColumnString = ""

                    If k < dtHdrCol.Rows.Count Then
                        dblSRCount = Val(dblT1SRCount(k)) : dblPOCount = Val(dblT1POCount(k)) : dblPOValue = Val(dblT1POValue(k))
                        dblHTSRCount += dblSRCount : dblHTPOCount += dblPOCount : dblHTPOValue += dblPOValue

                        If Trim(dtHdrCol.Rows(k).Item("ColumnName1")) = "" Then Continue For
                        strColumnString = strXValueSelIdx(3) & "~" & Trim(dtHdrCol.Rows(k).Item("ColumnID1")) & "~" & Trim(dtHdrCol.Rows(k).Item("ColumnName1"))
                    Else
                        dblSRCount = dblHTSRCount : dblPOCount = dblHTPOCount : dblPOValue = dblHTPOValue
                    End If

                    '' SR Count
                    strAnchor = GetAnchorStringMIS020Detail(strGroupString & "|" & strColumnString, True)
                    MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>" & IIf(dblSRCount > 0, strAnchor & Format(dblSRCount, "##,##0") & "</a>", "&nbsp;") & "</td>")

                    '' Nom Apple not in PO
                    strAnchor = GetAnchorStringMIS020Detail(strGroupString & "|" & strColumnString, True, False, 13)
                    dblVal = dblSRCount - dblPOCount
                    MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>" & IIf(dblVal > 0, strAnchor & Format(dblVal, "##,##0") & "</a>", "&nbsp;") & "</td>")

                    '' PO Value
                    strAnchor = GetAnchorStringMIS020Detail(strGroupString & "|" & strColumnString, True, True)
                    dblVal = IIf(Val(arrParamString(26)) > 5, dblPOValue, dblPOCount)
                    MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>" & IIf(dblVal > 0, strAnchor & Format(dblVal, "##,##0") & "</a>", "&nbsp;") & "</td>")

                    '' %age
                    strAnchor = "" : dblVal = 0
                    If dblSRCount > 0 And dblPOCount > 0 Then dblVal = (dblPOCount * 100) / dblSRCount
                    MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTop BorderRightSilver questext2 Bold'>" & IIf(dblVal > 0, strAnchor & Format(dblVal, "##,##0.00") & "</a>", "&nbsp;") & "</td>")

                Next

                MISReportFx.PutValue(intMode, "</tr>")
            End If
            ' -------------------------------------------------------------------------
        End While

        ' ---- Print Summary - Grand Totals ---------------------------------------
        strGroupString = ""
        strAnchor = GetAnchorStringMIS020Detail(strGroupString, intReportLevel > 2)
        MISReportFx.PutValue(intMode, "<tr class='silver'>")
        MISReportFx.PutValue(intMode, "<td colspan='3' width='40%' align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & strAnchor & "Grand Total</a>&nbsp;</td>")

        dblHTSRCount = 0 : dblHTPOCount = 0 : dblHTPOValue = 0
        For k = 0 To dtHdrCol.Rows.Count

            dblSRCount = 0 : dblPOCount = 0 : dblPOValue = 0 : strColumnString = ""

            If k < dtHdrCol.Rows.Count Then
                dblSRCount = Val(dblT0SRCount(k)) : dblPOCount = Val(dblT0POCount(k)) : dblPOValue = Val(dblT0POValue(k))
                dblHTSRCount += dblSRCount : dblHTPOCount += dblPOCount : dblHTPOValue += dblPOValue

                If Trim(dtHdrCol.Rows(k).Item("ColumnName1")) = "" Then Continue For
                strColumnString = strXValueSelIdx(3) & "~" & Trim(dtHdrCol.Rows(k).Item("ColumnID1")) & "~" & Trim(dtHdrCol.Rows(k).Item("ColumnName1"))
            Else
                dblSRCount = dblHTSRCount : dblPOCount = dblHTPOCount : dblPOValue = dblHTPOValue
            End If

            '' SR Count
            strAnchor = GetAnchorStringMIS020Detail(strGroupString & "|" & strColumnString, True)
            MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & IIf(dblSRCount > 0, strAnchor & Format(dblSRCount, "##,##0") & "</a>", "&nbsp;") & "</td>")

            '' Nom Apple not in PO
            strAnchor = GetAnchorStringMIS020Detail(strGroupString & "|" & strColumnString, True, False, 13)
            dblVal = dblSRCount - dblPOCount
            MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & IIf(dblVal > 0, strAnchor & Format(dblVal, "##,##0") & "</a>", "&nbsp;") & "</td>")

            '' PO Value
            strAnchor = GetAnchorStringMIS020Detail(strGroupString & "|" & strColumnString, True, True)
            dblVal = IIf(Val(arrParamString(26)) > 5, dblPOValue, dblPOCount)
            MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & IIf(dblVal > 0, strAnchor & Format(dblVal, "##,##0") & "</a>", "&nbsp;") & "</td>")

            '' %age
            strAnchor = "" : dblVal = 0
            If dblSRCount > 0 And dblPOCount > 0 Then dblVal = (dblPOCount * 100) / dblSRCount
            MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>" & IIf(dblVal > 0, strAnchor & Format(dblVal, "##,##0.00") & "</a>", "&nbsp;") & "</td>")

        Next

        MISReportFx.PutValue(intMode, "</tr>")
        ' -------------------------------------------------------------------------
        MISReportFx.PutValue(intMode, "</table><br /><br /><br />")
    End Sub
    Public Sub FormatReportColumn(ByVal intMode As Integer, ByRef intTotalColCount As Integer)
        Dim k As Integer
        Dim strValue, strValue2, strRow2 As String

        strValue = "" : strValue2 = ""
        ' ---- Build Caption ------------------------------------------------------
        If Trim(strXCaption(0)) <> "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & Trim(strXCaption(2))
        ' -------------------------------------------------------------------------

        ' ---- Row 2 --------------------------------------------------------------
        'If Val(arrParamString(26)) = 7 Then
        '    strRow2 = "PO Value in " & Trim(MISReportFx.CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name))
        'ElseIf Val(arrParamString(26)) = 6 Then
        '    strRow2 = "PO Value in " & Trim(MISReportFx.CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name))
        'ElseIf Val(arrParamString(26)) > 0 Then
        '    strRow2 = "PO "  ' "No. Of <br/>PO" 
        'Else : strRow2 = "Style in PO " ' Trim(MISReportFx.CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~22")) & " in " & Trim(MISReportFx.CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~02"))
        'End If

        strRow2 = "PO Receive"
        If Val(arrParamString(26)) = 6 OrElse Val(arrParamString(26)) = 7 Then
            strRow2 &= "<br/>[" & Trim(MISReportFx.CommonFxn.GetDefaultCurrency(IIf(Val(arrParamString(26)) = 7, CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.CurrencyType.Forex), CommonLayer.Common.ValueType.Name)) & "]"
        End If

        strValue2 = "<td width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Original<br/>Style</td>"
        strValue2 &= "<td width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>NOT<br/>in PO</td>"
        strValue2 &= "<td width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>" & strRow2 & "</td>"
        strValue2 &= "<td width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightSilver questext2 Bold'>Hit Rate<br/>%age</td>"
        ' -------------------------------------------------------------------------

        ' ---- Row 1 --------------------------------------------------------------
        intTotalColCount = 3
        MISReportFx.PutValue(intMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
        MISReportFx.PutValue(intMode, "<tr>") : strRow2 = "<tr>"
        MISReportFx.PutValue(intMode, "<td width='20%' colspan='3' rowspan='2' align='center' valign='middle' class='silver BorderLeftSilver BorderTopSilver BorderRightWhite questext2 Bold'>" & strValue & "</td>")
        For k = 0 To dtHdrCol.Rows.Count - 1
            If Trim(dtHdrCol.Rows(k).Item("ColumnName1")) = "" Then Continue For
            MISReportFx.PutValue(intMode, "<td width='3%' colspan='4' align='center' valign='middle' class='silver BorderTopSilver BorderRightSilver questext2 Bold'>" & Trim(dtHdrCol.Rows(k).Item("ColumnName1")) & "</td>")
            strRow2 &= strValue2
            intTotalColCount += 4
        Next
        MISReportFx.PutValue(intMode, "<td width='2%' colspan='4' align='center' valign='middle' class='silver BorderTopSilver BorderRightSilver questext2 Bold'>Total</td>")
        strRow2 &= strValue2
        intTotalColCount += 4

        MISReportFx.PutValue(intMode, "</tr>") : strRow2 &= "</tr>"
        MISReportFx.PutValue(intMode, strRow2)
        ' -------------------------------------------------------------------------

    End Sub
    Private Function GetAnchorStringMIS020Detail(ByVal ReplaceStringValue As String, Optional ByVal IsDetail As Boolean = True, Optional ByVal PODetail As Boolean = False, Optional ByVal iSMSStatus As Integer = 7) As String
        Dim strAnchorString, strDrillParamInfo, strDrillParamText, strDrillFullText As String

        If MISReportFx.OpenMode > 5 Then Return ""

        If PODetail Then IsDetail = True
        ' ---- Initialize Values for Drill ----------------------------------------
        strDrillParamInfo = "" : strDrillParamText = "" : strDrillFullText = ""
        ' -------------------------------------------------------------------------

        ' ---- If MIS Report ------------------------------------------------------
        If Not IsDetail Then
            If Val(strXValueIdx(0)) < 1 And Val(strXValueIdx(1)) < 1 Then
                ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") _
                    & "33~" & strXValueIdx(2) & "|34~$$NEXTLEVEL$$"
            ElseIf Val(strXValueIdx(0)) < 1 Then
                ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") _
                    & "33~" & strXValueIdx(1) & "|34~" & strXValueIdx(2) & "|35~$$NEXTLEVEL$$"
            Else : IsDetail = True
            End If
        End If
        ' -------------------------------------------------------------------------

        ' ---- If SR Listing ------------------------------------------------------
        If IsDetail Then
            ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") & "0~016|25~" & IIf(Not PODetail, iSMSStatus, "") & "|26~|33~|34~|35~|39~|61~1"
            If PODetail Then
                ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") & "10~" & IIf(IsVendor OrElse IsMR, "1", "0")
            End If
        End If
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)
        ' -------------------------------------------------------------------------

        ' ---- If PO --------------------------------------------------------------
        If PODetail Then
            strDrillParamInfo = "017" & Replace(Space(10), " ", "|") & Replace(strDrillParamInfo, "|", ")BE(") _
                & Replace(Space(16), " ", "|") & "96" & Replace(Space(35), " ", "|") & "1" & Replace(Space(100), " ", "|") & ""
        End If
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        If Not IsDetail Then
            strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & "0" & Chr(34) & ", " _
                 & Chr(34) & "MIS020" & Chr(34) & ", " _
                 & Chr(34) & "402095000" & Chr(34) & ", " _
                 & Chr(34) & Replace(Replace(strDrillParamInfo, "#", "%23"), "&", "%26") & Chr(34) & ", " _
                 & Chr(34) & Replace(Replace(strDrillParamText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
                 & Chr(34) & Replace(Replace(strDrillFullText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
                 & Chr(34) & Replace(Replace(strRowDataString, "#", "%23"), "&", "%26") & Chr(34) & ")'>"
        ElseIf PODetail Then
            strAnchorString = "<a class='questions' href='javascript:CallForm(" & Chr(34) & "REP" & Chr(34) & ", " _
               & Chr(34) & "017" & Chr(34) & ", " _
               & Chr(34) & "401031000" & Chr(34) & ", " _
               & Chr(34) & Replace(Replace(strDrillParamInfo, "#", "%23"), "&", "%26") & Chr(34) & ", " _
               & Chr(34) & Replace(Replace(strDrillParamText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
               & Chr(34) & Replace(Replace(strDrillFullText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
               & Chr(34) & "" & Chr(34) & ", " & Chr(34) & "1" & Chr(34) & ")'>"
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
    Public Function GenerateSampleRequestHitRateQuery() As String
        Dim strQuery, strView, strPOView, strWhere As String

        strWhere = ""
        ' -- Status --------------------------------------------------------
        strWhere &= " And CONVERT(int,SR.Status) <> 65 "
        ' -- End - Status -------------------------------------------------

        ' -- Not Allocated -------------------------------------------------
        strWhere &= " And SR.MRTeam is not null "
        ' -- End - Not Allocated -------------------------------------------


        ' =================== Build Views =========================================================================
        ' ---- PO View ------------------------------------------------------------
        strPOView = GenerateSampleRequestHitRateQuery_POView()
        ' -------------------------------------------------------------------------

        ' ---- Sample View --------------------------------------------------------
        strView = " SELECT DISTINCT " & _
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
            " " & IIf(Trim(strXValueSeq(3)) = "", "''", Trim(strXValueSeq(3))) & " As ColumnSeq1, " & _
            " SR.CustomerID, " & IIf(IsVendor OrElse IsMR, " SR.VendorID, ", "") & " SR.ItemID " & _
            " FROM SampleRqstHdr SR " & _
            " INNER JOIN ItemMst ItemMst ON ItemMst.pRowID = SR.ItemID " & _
            " " & strJoinON & " " & _
            " WHERE 1=1 " & strWhere & " " & strAddOnWhere & " "
        ' -------------------------------------------------------------------------
        ' =========================================================================================================

        '' =================== Compress Data =======================================================================
        strQuery = " SELECT s.GroupID1, s.GroupSeq1, s.GroupName1, s.GroupID2, s.GroupSeq2, s.GroupName2, s.GroupID3, s.GroupSeq3, s.GroupName3, s.ColumnID1, s.ColumnSeq1, s.ColumnName1, " & _
            "   POCount = ISNULL(SUM(CASE WHEN ISNULL(po.POCount,0) > 0 THEN " & IIf(Val(arrParamString(26)) > 0, "ISNULL(po.POCount,0)", "1") & " ELSE 0 END),0), " & _
            "   ISNULL(SUM(po.POValue),0) As POValue, COUNT(" & IIf(IsMR AndAlso Val(arrParamString(26)) < 1, "Distinct s.GroupID1+ '|' +s.GroupID2+ '|' +s.GroupID3+ '|' +s.ColumnID1+ '|' +S.CustomerID+ '|' +S.ItemID", "*") & ") As SRCount " & _
            " FROM ( " & strView & " ) s " & _
            " LEFT JOIN (" & strPOView & ") po  ON po.ItemID = s.ItemID And po.CustomerID = s.CustomerID " & _
            "               " & IIf(IsVendor OrElse IsMR, " AND po.VendorID = s.VendorID ", "") & " " & _
            " WHERE 1=1 " & _
            " GROUP BY s.GroupID1, s.GroupSeq1, s.GroupName1, s.GroupID2, s.GroupSeq2, s.GroupName2, s.GroupID3, s.GroupSeq3, s.GroupName3, s.ColumnID1, s.ColumnSeq1, s.ColumnName1 " & _
            " ORDER BY s.GroupSeq1, s.GroupName1, s.GroupSeq2, s.GroupName2, s.GroupSeq3, s.GroupName3, s.ColumnSeq1, s.ColumnName1 "
        '' =========================================================================================================
        Return strQuery
    End Function
    Private Function GenerateSampleRequestHitRateQuery_POView() As String
        Dim sView, sWhere, sJoinON, strYValueDivisor As String

        sWhere = "" : sJoinON = ""
        ' ---- Build Where CLause -------------------------------------------------
        sWhere &= " And Convert(int,POHdr.Status) not in (50) AND ISNULL(POItemHdr.Status,0) not in (50) "     '' Total Business
        sWhere &= " And Convert(int, POHdr.POType) < 50 "
        If Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then
            sWhere &= " And Convert(int, POHdr.POType) in (" & Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) & ") "
        End If
        ' -------------------------------------------------------------------------

        ' ---- Currency Conversion ------------------------------------------------
        If Val(arrParamString(26)) > 5 Then
            strYValueDivisor = "" & IIf(Val(arrParamString(26)) = 7, "ISNULL(gdCurr.ConvINR,1)", "ISNULL(gdCurr.ConvUS,1)") & " "
            sJoinON &= " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'') " & _
                " 	And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
                " 			Where gdCurr1.GenRowID = gdCurr.GenRowID " & _
                "               And " & strYValueDivisor & " > 0 And gdCurr1.ConvDate <= POMIS.Dt " & _
                "           Order by ConvDate Desc) "
        Else : strYValueDivisor = "1"
        End If
        ' -------------------------------------------------------------------------

        ' ---- PO View ------------------------------------------------------------
        sView = " SELECT POHdr.CustomerID, POHdr.VendorID, POItemHdr.ItemID, " & _
            " COUNT(DISTINCT POHdr.pRowID) As POCount, SUM(ISNULL(POMIS.Value,0) * " & strYValueDivisor & ") As POValue " & _
            " From POMISSummary POMIS " & _
            " Inner Join POHdr on POHdr.pRowID = POMIS.POID " & _
            " Inner Join POItemHdr on POItemHdr.pRowID = POMIS.POItemHdrID " & _
            " " & sJoinON & " " & _
            " WHERE 1=1 " & sWhere & " " & _
            " GROUP BY POHdr.CustomerID, POHdr.VendorID, POItemHdr.ItemID "
        ' -------------------------------------------------------------------------

        Return sView
    End Function
    Private Function GetAdditionalCriteria() As String
        Dim strSelQry, strValue As String
        strSelQry = ""

        ' -- Team Filter ---------------------------------------------------
        If MISReportFx.ContactType = 1 Then          ' Customer
            strSelQry &= " And SR.CustomerID = '" & MISReportFx.ContactID & "' "
            If Trim(MISReportFx.AssoContactID) <> "" Then strSelQry &= " And SR.CustBuyerID = '" & Trim(MISReportFx.AssoContactID) & "' "
        ElseIf MISReportFx.ContactType = 2 Then      ' Vendor
            strSelQry &= " And SR.VendorID = '" & MISReportFx.ContactID & "' "
            If Trim(MISReportFx.AssoContactID) <> "" Then strSelQry &= " And SR.VenMerchID = '" & Trim(MISReportFx.AssoContactID) & "' "
        Else
            strSelQry &= "   And Convert(int,ISNULL((Select Min(Case UserTeams.UserType When '05' Then '00' Else UserTeams.UserType End) From UserTeams " & _
                "                                   Where (UserTeams.UserType = '05' " & _
                "                                       Or UserTeams.UserType+'|'+UserTeams.SubTeamID in ('00|'+SR.TeamID, '01|'+SR.MRTeam, '02|'+ISNULL(SR.LRID, ''), '03|'+ISNULL(SR.QRID,''), '04|'+ISNULL(SR.QPAID, '')) ) " & _
                "                                   And UserTeams.UserID = '" & MISReportFx.UserID & "'),'-1')) >= 0 "
        End If
        ' -- End - Team Filter ---------------------------------------------

        ' -- Filter History Out --------------------------------------------
        strSelQry &= " And SR.pRowID in (Select Top 1 s1.pRowID " & _
            "               From SampleRqstHdr s1 " & _
            "               Where s1.CustomerID = SR.CustomerID And s1.VendorID = SR.VendorID " & _
            "                   And s1.ItemID = SR.ItemID And ISNULL(s1.ColorID,'') = ISNULL(SR.ColorID,'') " & _
            "               Order by s1.Status Asc, s1.pRowID Desc ) "
        ' -- End - Filter History Out --------------------------------------

        ' -- Period --------------------------------------------------------
        Select Case Val(arrParamString(24))
            Case 1, 2, 3, 4, 5, 98, 99      ' 1 - Request Date; 2 - Original Request Date; 3 - Required By Date; 4 - Vendor's Target Date; 5 - T & A End Date; 98 - Date of Modified; 99 - Date of Creation
                strValue = IIf(Val(arrParamString(24)) = 99, "recAddDt", IIf(Val(arrParamString(24)) = 98, "recDt", IIf(Val(arrParamString(24)) = 5, "TnAEndDt", IIf(Val(arrParamString(24)) = 4, "VendorTargetDt", IIf(Val(arrParamString(24)) = 3, "ReqdDt", IIf(Val(arrParamString(24)) = 2, "RecvdDt", "RqstDt"))))))
                strSelQry &= " And SR." & strValue & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                  " And DateAdd(d, -1, SR." & strValue & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "

            Case 81, 82      ' 81 - Approved; 82 - Archieved
                strValue = IIf(Val(arrParamString(24)) = 82, "'50', '65'", "'20'")
                strSelQry &= " And SR.Status in (" & strValue & ") " & _
                  "    And SR.recStatusDt >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                  "    And DateAdd(d, -1, SR.recStatusDt) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & ""

            Case 30, 50      ' Activity Target/Actual: 30/50 - Any Activity
                strValue = IIf(Val(arrParamString(24)) < 50, "SmplTnA.EstimatedDt", "ISNULL(SmplTnA.ActualDt,SmplTnA.StartActualDt)")
                strSelQry &= " And SR.pRowID in (Select SmplTnA.SRID From SmplTnA " & _
                  "  Where SmplTnA.SRID = SR.pRowID " & _
                  "    And " & strValue & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                  "    And DateAdd(d, -1, " & strValue & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " " & _
                  "  ) "

            Case 60, 61       ' 60 - Date of Cancellation; 61 - Date of Recontinue 
                strValue = " RecStatusDt"
                strSelQry &= " And SR." & strValue & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                  "    And DateAdd(d, -1, SR." & strValue & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & "" & _
                  "    And " & IIf(Val(arrParamString(24)) = 60, "SR.Status='65'", "SR.Status='00' And ISNULL(gdRecontinueReasonSR.MainDescr,SR.SRCancelReasonDescr) <>'' ") & ""

            Case Else    ' ALL
                ' DO Nothing
        End Select
        ' -- End - Period --------------------------------------------------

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

        '' Activity
        'strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("SmplTnA.ActivityID", Trim(arrParamString(107)), "SR.pRowID in (Select SmplTnA.SRID " & _
        '                        " FROM SmplTnA WHERE SmplTnA.SRID = SR.pRowID ##WHERE## )")

        '' Responsibility
        'strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("SmplTnA.recUser", Trim(arrParamString(108)), "SR.pRowID in (Select SmplTnA.SRID " & _
        '                        " FROM SmplTnA WHERE SmplTnA.SRID = SR.pRowID ##WHERE## )")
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

        ' ---- Identify If Vendor Level ------------------------------------
        IsVendor = Val(strXValueIdx(0)) = 11 OrElse Val(strXValueIdx(1)) = 11 OrElse Val(strXValueIdx(2)) = 11 OrElse Val(strXValueIdx(3)) = 11
        IsMR = Val(strXValueIdx(0)) = 23 OrElse Val(strXValueIdx(1)) = 23 OrElse Val(strXValueIdx(2)) = 23 OrElse Val(strXValueIdx(3)) = 23
        ' ------------------------------------------------------------------

        ' ---- Determine Report Level --------------------------------------
        intReportLevel = 3
        If strXValueIdx(0) <= 0 Then intReportLevel -= 1
        If strXValueIdx(1) <= 0 Then intReportLevel -= 1
        ' ------------------------------------------------------------------

        ' -- Work on XValue 1 ----------------------------------------------
        colXValue = MISReportFx.GetXValueSample(Val(strXValueIdx(0)), Val(strXValueIdx(1)), Val(strXValueIdx(2)), 0, Val(strXValueIdx(3)))
        strXCaption(0) = Trim(colXValue.Item("XValueCaption"))
        strXValue(0) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(0) = Trim(colXValue.Item("XValueID"))
        strXValueSeq(0) = Trim(colXValue.Item("XValueSeq"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(0) = MISReportFx.GetXValueMapping(Val(strXValueIdx(0)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 2 ----------------------------------------------
        colXValue = MISReportFx.GetXValueSample(Val(strXValueIdx(1)), Val(strXValueIdx(0)), Val(strXValueIdx(2)), 1, Val(strXValueIdx(3)))
        strXCaption(1) = Trim(colXValue.Item("XValueCaption"))
        strXValue(1) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(1) = Trim(colXValue.Item("XValueID"))
        strXValueSeq(1) = Trim(colXValue.Item("XValueSeq"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(1) = MISReportFx.GetXValueMapping(Val(strXValueIdx(1)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 3 ----------------------------------------------
        colXValue = MISReportFx.GetXValueSample(Val(strXValueIdx(2)), Val(strXValueIdx(0)), Val(strXValueIdx(1)), 2, Val(strXValueIdx(3)))
        strXCaption(2) = Trim(colXValue.Item("XValueCaption"))
        strXValue(2) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(2) = Trim(colXValue.Item("XValueID"))
        strXValueSeq(2) = Trim(colXValue.Item("XValueSeq"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(2) = MISReportFx.GetXValueMapping(Val(strXValueIdx(2)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 4 ----------------------------------------------
        colXValue = MISReportFx.GetXValueSample(Val(strXValueIdx(3)), Val(strXValueIdx(0)), Val(strXValueIdx(1)), 3, Val(strXValueIdx(2)))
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
