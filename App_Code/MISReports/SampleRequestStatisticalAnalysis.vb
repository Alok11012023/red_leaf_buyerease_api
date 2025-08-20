Imports Microsoft.VisualBasic
Imports System.Web.Mail
Imports System.Web
Imports System.Web.Configuration

Public Class SampleRequestStatisticalAnalysis
    Private MISReportFx As MISReports
    Private ds As DataSet
    Private dtSR, dtCol, dtPlan, dtColPlan As DataTable

    Private arrParamString(), arrParamText(), arrMoreParamInfo(), strXCaption(3), strXValue(3), strXValueIDs(3), strXValueIdx(3), strXValueSelIdx(3), strRowDataString, strActivityDs As String
    Private strJoinON, strAddOnWhere, strValueFormat As String
    Private intReportLevel, intPlanningFrequency As Int16
    Private iCountColumn, iCountSubColumn, iPlanColumn As Integer
    Private dtPlanFrom, dtPlanTo As Date
    Private IsVendor As Boolean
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

        ' ---- Load Activity Descr -----------------------------------------
        strActivityDs = MISReportFx.FrontObject.RetrieveInfo("GenMst", "pGenRowID = '" & Trim(arrParamString(27)) & "'", "MainDescr")
        ' ------------------------------------------------------------------

        ' ---- Identify Dispatch Planning ----------------------------------
        intPlanningFrequency = Val(arrParamString(26))
        dtPlanFrom = MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(1), MISReportFx.DateFormat)
        dtPlanTo = MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(4), MISReportFx.DateFormat)
        ' ------------------------------------------------------------------

        ' -- Set Additional Filter Criteria --------------------------------
        strAddOnWhere = GetAdditionalCriteria()
        ' ------------------------------------------------------------------
        ' =========================================================================================================
    End Sub

    Public Sub GenerateMISReport()
        Dim strQry, strValue As String
        Dim dataView As DataView

        strQry = ""
        ' ============== Fetch Data ======================================================================
        MISReportFx.ProcessMessage = "Retrieving Data.."
        ' ---- Build Query ----------------------------------------------
        strQry = GenerateSampleRequestStatisticalAnalysisQuery()
        ' ---------------------------------------------------------------

        ' -- Execute Query ----------------------------------------------
        Try
            ds = MISReportFx.CommonFxn.GetData(strQry)
            dtSR = ds.Tables(0)
            dtCol = dtSR.DefaultView.ToTable(True, "ColumnID1", "ColumnName1")

            If intPlanningFrequency > 0 AndAlso ds.Tables.Count > 1 Then
                dtPlan = ds.Tables(1)
                dataView = dtPlan.DefaultView
                dataView.Sort = "YDateStart, YDateEnd"
                dtColPlan = dataView.ToTable(True, "YDateStart", "YDateEnd")
            End If

        Catch ex As Exception
            MISReportFx.Status = MISReports.enumStatus.ErrorInProcessing
            MISReportFx.ProcessMessage = ex.Message
            Exit Sub
        End Try

        If dtSR.Rows.Count < 1 Then
            MISReportFx.Status = MISReports.enumStatus.NoData
            Exit Sub
        End If
        ' ---------------------------------------------------------------
        ' ================================================================================================

        ' -- Generate XML -----------------------------------------------
        If MISReportFx.OpenMode = 10 Then
            MISReportFx.MakeFileXML(MISReportFx.OpenMode, dtSR)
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
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strValue, strFilter, _
            strAnchor, strAnchorRcvd, strAnchorSent, strAnchorDuplicate, strAnchorPlan, strGroupString As String
        Dim blnGroup1Printed, blnGroup2Printed As Boolean

        Dim dblT3HTStyleRcvd, dblT3HTStyleSent, dblT3HTSMSRcvd, dblT3HTSMSSent, dblT3HTSMSDuplicate, dblT3HTPlanned, _
            dblT3SMSRcvd(), dblT3SMSSent(), dblT3SMSDuplicate(), dblT3Planned() As Double
        Dim dblT2HTStyleRcvd, dblT2HTStyleSent, dblT2HTSMSRcvd, dblT2HTSMSSent, dblT2HTSMSDuplicate, dblT2HTPlanned, _
            dblT2SMSRcvd(), dblT2SMSSent(), dblT2SMSDuplicate(), dblT2Planned() As Double
        Dim dblT1HTStyleRcvd, dblT1HTStyleSent, dblT1HTSMSRcvd, dblT1HTSMSSent, dblT1HTSMSDuplicate, dblT1HTPlanned, _
            dblT1SMSRcvd(), dblT1SMSSent(), dblT1SMSDuplicate(), dblT1Planned() As Double
        Dim dblT0HTStyleRcvd, dblT0HTStyleSent, dblT0HTSMSRcvd, dblT0HTSMSSent, dblT0HTSMSDuplicate, dblT0HTPlanned, _
            dblT0SMSRcvd(), dblT0SMSSent(), dblT0SMSDuplicate(), dblT0Planned() As Double


        FormatReportColumn(intMode)
        intTotalColCount = 3 + iCountSubColumn + IIf(IsVendor, 0, iCountSubColumn) + (iCountColumn * iCountSubColumn)
        If intPlanningFrequency > 0 Then intTotalColCount += iPlanColumn + 1

        ' ---- If No Data ---------------------------------------------------------
        If dtSR.Rows.Count < 1 AndAlso InStr("--6--8--", Val(intMode)) < 1 Then
            MISReportFx.PutValue(intMode, "<tr>")
            MISReportFx.PutValue(intMode, "<td align='Middle' colspan='" & intTotalColCount & "' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(intMode, "</tr>")
            MISReportFx.PutValue(intMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------
        i = 0 : dblT0HTStyleRcvd = 0 : dblT0HTStyleSent = 0 : dblT0HTSMSRcvd = 0 : dblT0HTSMSSent = 0 : dblT0HTSMSDuplicate = 0 : dblT0HTPlanned = 0
        ReDim dblT0SMSRcvd(dtCol.Rows.Count - 1) : ReDim dblT0SMSSent(dtCol.Rows.Count - 1) : ReDim dblT0SMSDuplicate(dtCol.Rows.Count - 1) : ReDim dblT0Planned(iPlanColumn)
        While i < dtSR.Rows.Count             ' Group 1 Loop
            strGroupID1 = Trim(dtSR.Rows(i).Item("GroupID1"))
            strGroupName1 = Trim(dtSR.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : blnGroup1Printed = False : intT1Count = 0
            dblT1HTStyleRcvd = 0 : dblT1HTStyleSent = 0 : dblT1HTSMSRcvd = 0 : dblT1HTSMSSent = 0 : dblT1HTSMSDuplicate = 0 : dblT1HTPlanned = 0
            ReDim dblT1SMSRcvd(dtCol.Rows.Count - 1) : ReDim dblT1SMSSent(dtCol.Rows.Count - 1) : ReDim dblT1SMSDuplicate(dtCol.Rows.Count - 1) : ReDim dblT1Planned(iPlanColumn)

            Do While i < dtSR.Rows.Count AndAlso strGroupID1 = Trim(dtSR.Rows(i).Item("GroupID1"))
                strGroupID2 = Trim(dtSR.Rows(i).Item("GroupID2"))
                strGroupName2 = Trim(dtSR.Rows(i).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : blnGroup2Printed = False
                intT2Count = 0 : intGroup3Count = dtSR.Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ").Length
                dblT2HTStyleRcvd = 0 : dblT2HTStyleSent = 0 : dblT2HTSMSRcvd = 0 : dblT2HTSMSSent = 0 : dblT2HTSMSDuplicate = 0 : dblT2HTPlanned = 0
                ReDim dblT2SMSRcvd(dtCol.Rows.Count - 1) : ReDim dblT2SMSSent(dtCol.Rows.Count - 1) : ReDim dblT2SMSDuplicate(dtCol.Rows.Count - 1) : ReDim dblT2Planned(iPlanColumn)

                While i < dtSR.Rows.Count AndAlso strGroupID1 = Trim(dtSR.Rows(i).Item("GroupID1")) AndAlso strGroupID2 = Trim(dtSR.Rows(i).Item("GroupID2"))   ' Detail Loop
                    strGroupID3 = Trim(dtSR.Rows(i).Item("GroupID3"))
                    strGroupName3 = Trim(dtSR.Rows(i).Item("GroupName3"))
                    strFilter = " GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' And GroupID3 = '" & strGroupID3 & "' "

                    dblT3HTStyleRcvd = 0 : dblT3HTStyleSent = 0 : dblT3HTSMSRcvd = 0 : dblT3HTSMSSent = 0 : dblT3HTSMSDuplicate = 0 : dblT3HTPlanned = 0
                    ReDim dblT3SMSRcvd(dtCol.Rows.Count - 1) : ReDim dblT3SMSSent(dtCol.Rows.Count - 1) : ReDim dblT3SMSDuplicate(dtCol.Rows.Count - 1) : ReDim dblT3Planned(iPlanColumn)

                    ' ---- Fetch Columnar Count -----------------------------------------------
                    For k = 0 To dtCol.Rows.Count - 1
                        If Trim(dtCol.Rows(k).Item("ColumnName1")) = "" Then Continue For
                        strValue = strFilter & " AND ColumnID1 = '" & Trim(dtCol.Rows(k).Item("ColumnID1")) & "' "

                        If IsVendor Then
                            dblT3SMSRcvd(k) = MISReportFx.FrontObject.ComputeDataTable(dtSR, "Sum(Received_SMSCount)", strValue)
                            dblT3SMSSent(k) = MISReportFx.FrontObject.ComputeDataTable(dtSR, "Sum(Sent_SMSCount)", strValue)
                            dblT3SMSDuplicate(k) = MISReportFx.FrontObject.ComputeDataTable(dtSR, "Sum(DuplicateCount)", strValue)
                        Else
                            dblT3SMSRcvd(k) = MISReportFx.FrontObject.ComputeDataTable(dtSR, "Sum(Received_StyleCount)", strValue)
                            dblT3SMSSent(k) = MISReportFx.FrontObject.ComputeDataTable(dtSR, "Sum(Sent_StyleCount)", strValue)
                            dblT3SMSDuplicate(k) = 0
                        End If
                        dblT2SMSRcvd(k) = Val(dblT2SMSRcvd(k)) + Val(dblT3SMSRcvd(k)) : dblT2SMSSent(k) = Val(dblT2SMSSent(k)) + Val(dblT3SMSSent(k)) : dblT2SMSDuplicate(k) = Val(dblT2SMSDuplicate(k)) + Val(dblT3SMSDuplicate(k))
                        dblT1SMSRcvd(k) = Val(dblT1SMSRcvd(k)) + Val(dblT3SMSRcvd(k)) : dblT1SMSSent(k) = Val(dblT1SMSSent(k)) + Val(dblT3SMSSent(k)) : dblT1SMSDuplicate(k) = Val(dblT1SMSDuplicate(k)) + Val(dblT3SMSDuplicate(k))
                        dblT0SMSRcvd(k) = Val(dblT0SMSRcvd(k)) + Val(dblT3SMSRcvd(k)) : dblT0SMSSent(k) = Val(dblT0SMSSent(k)) + Val(dblT3SMSSent(k)) : dblT0SMSDuplicate(k) = Val(dblT0SMSDuplicate(k)) + Val(dblT3SMSDuplicate(k))
                    Next
                    ' -------------------------------------------------------------------------

                    ' ---- Fetch Total Count --------------------------------------------------
                    dblT3HTSMSRcvd = MISReportFx.FrontObject.ComputeDataTable(dtSR, "Sum(Received_SMSCount)", strFilter)
                    dblT3HTSMSSent = MISReportFx.FrontObject.ComputeDataTable(dtSR, "Sum(Sent_SMSCount)", strFilter)
                    If IsVendor Then
                        dblT3HTSMSDuplicate = MISReportFx.FrontObject.ComputeDataTable(dtSR, "Sum(DuplicateCount)", strFilter)
                    Else
                        dblT3HTStyleRcvd = MISReportFx.FrontObject.ComputeDataTable(dtSR, "Sum(Received_StyleCount)", strFilter)
                        dblT3HTStyleSent = MISReportFx.FrontObject.ComputeDataTable(dtSR, "Sum(Sent_StyleCount)", strFilter)
                    End If

                    dblT2HTStyleRcvd += dblT3HTStyleRcvd : dblT2HTStyleSent += dblT3HTStyleSent : dblT2HTSMSRcvd += dblT3HTSMSRcvd : dblT2HTSMSSent += dblT3HTSMSSent : dblT2HTSMSDuplicate += dblT3HTSMSDuplicate
                    dblT1HTStyleRcvd += dblT3HTStyleRcvd : dblT1HTStyleSent += dblT3HTStyleSent : dblT1HTSMSRcvd += dblT3HTSMSRcvd : dblT1HTSMSSent += dblT3HTSMSSent : dblT1HTSMSDuplicate += dblT3HTSMSDuplicate
                    dblT0HTStyleRcvd += dblT3HTStyleRcvd : dblT0HTStyleSent += dblT3HTStyleSent : dblT0HTSMSRcvd += dblT3HTSMSRcvd : dblT0HTSMSSent += dblT3HTSMSSent : dblT0HTSMSDuplicate += dblT3HTSMSDuplicate
                    ' -------------------------------------------------------------------------

                    ' ---- Fetch Planning Count -----------------------------------------------
                    If intPlanningFrequency > 0 AndAlso Not IsNothing(dtPlan) AndAlso Not IsNothing(dtColPlan) Then
                        For k = 0 To dtColPlan.Rows.Count - 1
                            strValue = strFilter & " And YDateStart = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtColPlan.Rows(k).Item("YDateStart")) & "' " _
                                & " And YDateEnd = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtColPlan.Rows(k).Item("YDateEnd")) & "' "
                            dblT3Planned(k) = MISReportFx.FrontObject.ComputeDataTable(dtPlan, "SUM(Count)", strValue)
                            dblT3HTPlanned += Val(dblT3Planned(k)) : dblT2HTPlanned += Val(dblT3Planned(k)) : dblT1HTPlanned += Val(dblT3Planned(k)) : dblT0HTPlanned += Val(dblT3Planned(k))
                            dblT2Planned(k) = Val(dblT2Planned(k)) + Val(dblT3Planned(k)) : dblT1Planned(k) = Val(dblT1Planned(k)) + Val(dblT3Planned(k)) : dblT0Planned(k) = Val(dblT0Planned(k)) + Val(dblT3Planned(k))
                        Next
                    End If
                    ' -------------------------------------------------------------------------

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

                    ' ---- Print Details ------------------------------------------------------
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3)
                    strAnchor = GetAnchorStringMIS017Detail(strGroupString, intReportLevel > 2, 0)

                    MISReportFx.PutValue(intMode, "<tr>")
                    If intGroup3Count > 1 Then
                        MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questions'>" & strAnchor & IIf(Trim(dtSR.Rows(i).Item("GroupID3")) = "" And Trim(dtSR.Rows(i).Item("GroupName2")) <> "", Trim(dtSR.Rows(i).Item("GroupName2")), Trim(dtSR.Rows(i).Item("GroupName3"))) & "</a>&nbsp;</td>")
                    Else
                        MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td colspan='2' width='38%' align='left' valign='top' class='" & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor _
                            & IIf(Trim(dtSR.Rows(i).Item("GroupName2")) = "", "", Trim(dtSR.Rows(i).Item("GroupName2"))) _
                            & IIf(Trim(dtSR.Rows(i).Item("GroupName2")) = "" OrElse Trim(dtSR.Rows(i).Item("GroupName3")) = "", "", " - ") _
                            & IIf(Trim(dtSR.Rows(i).Item("GroupName3")) = "", "", Trim(dtSR.Rows(i).Item("GroupName3"))) _
                            & "</a>&nbsp;</td>")
                    End If
                    strAnchorRcvd = GetAnchorStringMIS017Detail(strGroupString, True, 0)
                    strAnchorSent = GetAnchorStringMIS017Detail(strGroupString, True, 1)

                    ' ---- Print Total Count --------------------------------------------------
                    MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & IIf(dblT3HTSMSRcvd > 0, strAnchorRcvd & Format(dblT3HTSMSRcvd, "##,##0") & "</a>", "&nbsp;") & "</td>")
                    MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " " & IIf(IsVendor, "BorderRight", "BorderRightSilver") & " questext2'>" & IIf(dblT3HTSMSSent > 0, strAnchorSent & Format(dblT3HTSMSSent, "##,##0") & "</a>", "&nbsp;") & "</td>")
                    If IsVendor Then
                        strAnchorDuplicate = GetAnchorStringMIS017Detail(strGroupString & "|10~1", True, 2)
                        MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRightSilver questext2'>" & IIf(dblT3HTSMSDuplicate > 0, strAnchorDuplicate & Format(dblT3HTSMSDuplicate, "##,##0") & "</a>", "&nbsp;") & "</td>")
                    Else
                        MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & IIf(dblT3HTStyleRcvd > 0, strAnchorRcvd & Format(dblT3HTStyleRcvd, "##,##0") & "</a>", "&nbsp;") & "</td>")
                        MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRightSilver questext2'>" & IIf(dblT3HTStyleSent > 0, strAnchorSent & Format(dblT3HTStyleSent, "##,##0") & "</a>", "&nbsp;") & "</td>")
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Column Data --------------------------------------------------
                    For k = 0 To dtCol.Rows.Count - 1
                        If Trim(dtCol.Rows(k).Item("ColumnName1")) = "" Then Continue For

                        strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3 & "|" & strXValueSelIdx(3) & "~" & Trim(dtCol.Rows(k).Item("ColumnID1")) & "~" & Trim(dtCol.Rows(k).Item("ColumnName1")))
                        strAnchorRcvd = GetAnchorStringMIS017Detail(strGroupString, True, 0)
                        strAnchorSent = GetAnchorStringMIS017Detail(strGroupString, True, 1)

                        MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & IIf(Val(dblT3SMSRcvd(k)) > 0, strAnchorRcvd & Format(Val(dblT3SMSRcvd(k)), "##,##0") & "</a>", "&nbsp;") & "</td>")
                        MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " " & IIf(IsVendor, "BorderRight", "BorderRightSilver") & " questext2'>" & IIf(Val(dblT3SMSSent(k)) > 0, strAnchorSent & Format(Val(dblT3SMSSent(k)), "##,##0") & "</a>", "&nbsp;") & "</td>")
                        If IsVendor Then
                            strAnchorDuplicate = GetAnchorStringMIS017Detail(strGroupString & "|10~1", True, 2)
                            MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRightSilver questext2'>" & IIf(Val(dblT3SMSDuplicate(k)) > 0, strAnchorDuplicate & Format(Val(dblT3SMSDuplicate(k)), "##,##0") & "</a>", "&nbsp;") & "</td>")
                        End If
                    Next
                    ' -------------------------------------------------------------------------

                    ' ---- Print Planning Count -----------------------------------------------
                    If intPlanningFrequency > 0 AndAlso Not IsNothing(dtPlan) AndAlso Not IsNothing(dtColPlan) Then
                        strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3)
                        strGroupString &= "|10~0)BE(" & Trim(arrParamString(27)) & ")BE(" & IIf(IsVendor, 1, 0)
                        For k = 0 To dtColPlan.Rows.Count - 1
                            strValue = strGroupString & ")BE(" & MISReportFx.CommonFxn.DateCheck.DateToString(dtColPlan.Rows(k).Item("YDateStart")) & _
                                ")BE(" & MISReportFx.CommonFxn.DateCheck.DateToString(dtColPlan.Rows(k).Item("YDateEnd"))

                            strAnchorPlan = GetAnchorStringMIS017Detail(strValue, True, 3)
                            MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & IIf(dblT3Planned(k) > 0, strAnchorPlan & Format(dblT3Planned(k), "##,##0") & "</a>", "&nbsp;") & "</td>")
                        Next
                        strValue = strGroupString & ")BE(" & MISReportFx.CommonFxn.DateCheck.DateToString(DateTime.Today.AddYears(-10)) & _
                            ")BE(" & MISReportFx.CommonFxn.DateCheck.DateToString(DateTime.Today.AddYears(10))
                        strAnchorPlan = GetAnchorStringMIS017Detail(strValue, True, 3)
                        MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRightSilver questext2'>" & IIf(dblT3HTPlanned > 0, strAnchorPlan & Format(dblT3HTPlanned, "##,##0") & "</a>", "&nbsp;") & "</td>")
                    End If
                    ' -------------------------------------------------------------------------
                    MISReportFx.PutValue(intMode, "</tr>")
                    ' -------------------------------------------------------------------------

                    ' ---- Skip Records -------------------------------------------------------
                    Do While i < dtSR.Rows.Count AndAlso Trim(dtSR.Rows(i).Item("GroupID1")) = Trim(strGroupID1) AndAlso Trim(dtSR.Rows(i).Item("GroupID2")) = Trim(strGroupID2) AndAlso Trim(dtSR.Rows(i).Item("GroupID3")) = Trim(strGroupID3)     ' Detail Loop
                        i += 1
                    Loop
                    intT2Count += 1
                    ' -------------------------------------------------------------------------
                End While

                '' ---- Print Group 2 Footer - Totals --------------------------------------
                If Trim(strGroupName2) <> "" And intT2Count > 1 Then
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2)
                    strAnchor = GetAnchorStringMIS017Detail(strGroupString, intReportLevel > 2, 0)

                    MISReportFx.PutValue(intMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                    MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(intMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & "Sub Total</a>&nbsp;</td>")

                    strAnchorRcvd = GetAnchorStringMIS017Detail(strGroupString, True, 0)
                    strAnchorSent = GetAnchorStringMIS017Detail(strGroupString, True, 1)

                    ' ---- Print Total Count --------------------------------------------------
                    MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTop BorderRight questext2'>" & IIf(dblT2HTSMSRcvd > 0, strAnchorRcvd & Format(dblT2HTSMSRcvd, "##,##0") & "</a>", "&nbsp;") & "</td>")
                    MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTop " & IIf(IsVendor, "BorderRight", "BorderRightSilver") & " questext2'>" & IIf(dblT2HTSMSSent > 0, strAnchorSent & Format(dblT2HTSMSSent, "##,##0") & "</a>", "&nbsp;") & "</td>")
                    If IsVendor Then
                        strAnchorDuplicate = GetAnchorStringMIS017Detail(strGroupString & "|10~1", True, 2)
                        MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTop BorderRightSilver questext2'>" & IIf(dblT2HTSMSDuplicate > 0, strAnchorDuplicate & Format(dblT2HTSMSDuplicate, "##,##0") & "</a>", "&nbsp;") & "</td>")
                    Else
                        MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTop BorderRight questext2'>" & IIf(dblT2HTStyleRcvd > 0, strAnchorRcvd & Format(dblT2HTStyleRcvd, "##,##0") & "</a>", "&nbsp;") & "</td>")
                        MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTop BorderRightSilver questext2'>" & IIf(dblT2HTStyleSent > 0, strAnchorSent & Format(dblT2HTStyleSent, "##,##0") & "</a>", "&nbsp;") & "</td>")
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Column Data --------------------------------------------------
                    For k = 0 To dtCol.Rows.Count - 1
                        If Trim(dtCol.Rows(k).Item("ColumnName1")) = "" Then Continue For

                        strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(3) & "~" & Trim(dtCol.Rows(k).Item("ColumnID1")) & "~" & Trim(dtCol.Rows(k).Item("ColumnName1")))
                        strAnchorRcvd = GetAnchorStringMIS017Detail(strGroupString, True, 0)
                        strAnchorSent = GetAnchorStringMIS017Detail(strGroupString, True, 1)

                        MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTop BorderRight questext2'>" & IIf(Val(dblT2SMSRcvd(k)) > 0, strAnchorRcvd & Format(Val(dblT2SMSRcvd(k)), "##,##0") & "</a>", "&nbsp;") & "</td>")
                        MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTop " & IIf(IsVendor, "BorderRight", "BorderRightSilver") & " questext2'>" & IIf(Val(dblT2SMSSent(k)) > 0, strAnchorSent & Format(Val(dblT2SMSSent(k)), "##,##0") & "</a>", "&nbsp;") & "</td>")
                        If IsVendor Then
                            strAnchorDuplicate = GetAnchorStringMIS017Detail(strGroupString & "|10~1", True, 2)
                            MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTop BorderRightSilver questext2'>" & IIf(Val(dblT2SMSDuplicate(k)) > 0, strAnchorDuplicate & Format(Val(dblT2SMSDuplicate(k)), "##,##0") & "</a>", "&nbsp;") & "</td>")
                        End If
                    Next
                    ' -------------------------------------------------------------------------

                    ' ---- Print Planning Count -----------------------------------------------
                    If intPlanningFrequency > 0 AndAlso Not IsNothing(dtPlan) AndAlso Not IsNothing(dtColPlan) Then
                        strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2)
                        strGroupString &= "|10~0)BE(" & Trim(arrParamString(27)) & ")BE(" & IIf(IsVendor, 1, 0)
                        For k = 0 To dtColPlan.Rows.Count - 1
                            strValue = strGroupString & ")BE(" & MISReportFx.CommonFxn.DateCheck.DateToString(dtColPlan.Rows(k).Item("YDateStart")) & _
                                ")BE(" & MISReportFx.CommonFxn.DateCheck.DateToString(dtColPlan.Rows(k).Item("YDateEnd"))

                            strAnchorPlan = GetAnchorStringMIS017Detail(strValue, True, 3)
                            MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTop BorderRight questext2'>" & IIf(dblT2Planned(k) > 0, strAnchorPlan & Format(dblT2Planned(k), "##,##0") & "</a>", "&nbsp;") & "</td>")
                        Next
                        strValue = strGroupString & ")BE(" & MISReportFx.CommonFxn.DateCheck.DateToString(DateTime.Today.AddYears(-10)) & _
                          ")BE(" & MISReportFx.CommonFxn.DateCheck.DateToString(DateTime.Today.AddYears(10))
                        strAnchorPlan = GetAnchorStringMIS017Detail(strValue, True, 3)
                        MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTop BorderRightSilver questext2'>" & IIf(dblT2HTPlanned > 0, strAnchorPlan & Format(dblT2HTPlanned, "##,##0") & "</a>", "&nbsp;") & "</td>")
                    End If
                    ' -------------------------------------------------------------------------
                    MISReportFx.PutValue(intMode, "</tr>")
                End If
                intT1Count += 1
            Loop
            ' -------------------------------------------------------------------------

            ' ---- Print Group 1 Footer - Totals --------------------------------------
            If Trim(strGroupName1) <> "" And intT1Count > 1 Then
                strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1)
                strAnchor = GetAnchorStringMIS017Detail(strGroupString, intReportLevel > 2, 0)

                MISReportFx.PutValue(intMode, "<tr class='yellow'>")
                MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                MISReportFx.PutValue(intMode, "<td colspan='2' width='38%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & "Total</a>&nbsp;</td>")

                strAnchorRcvd = GetAnchorStringMIS017Detail(strGroupString, True, 0)
                strAnchorSent = GetAnchorStringMIS017Detail(strGroupString, True, 1)

                ' ---- Print Total Count --------------------------------------------------
                MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTop BorderRight questext2'>&nbsp;" & IIf(dblT1HTSMSRcvd > 0, strAnchorRcvd & Format(dblT1HTSMSRcvd, "##,##0") & "</a>", "&nbsp;") & "</td>")
                MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTop " & IIf(IsVendor, "BorderRight", "BorderRightSilver") & " questext2 Bold'>&nbsp;" & IIf(dblT1HTSMSSent > 0, strAnchorSent & Format(dblT1HTSMSSent, "##,##0") & "</a>", "&nbsp;") & "</td>")
                If IsVendor Then
                    strAnchorDuplicate = GetAnchorStringMIS017Detail(strGroupString & "|10~1", True, 2)
                    MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTop BorderRightSilver questext2 Bold'>&nbsp;" & IIf(dblT1HTSMSDuplicate > 0, strAnchorDuplicate & Format(dblT1HTSMSDuplicate, "##,##0") & "</a>", "&nbsp;") & "</td>")
                Else
                    MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>" & IIf(dblT1HTStyleRcvd > 0, strAnchorRcvd & Format(dblT1HTStyleRcvd, "##,##0") & "</a>", "&nbsp;") & "</td>")
                    MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTop BorderRightSilver questext2 Bold'>" & IIf(dblT1HTStyleSent > 0, strAnchorSent & Format(dblT1HTStyleSent, "##,##0") & "</a>", "&nbsp;") & "</td>")
                End If
                ' -------------------------------------------------------------------------

                ' ---- Print Column Data --------------------------------------------------
                For k = 0 To dtCol.Rows.Count - 1
                    If Trim(dtCol.Rows(k).Item("ColumnName1")) = "" Then Continue For

                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(3) & "~" & Trim(dtCol.Rows(k).Item("ColumnID1")) & "~" & Trim(dtCol.Rows(k).Item("ColumnName1")))
                    strAnchorRcvd = GetAnchorStringMIS017Detail(strGroupString, True, 0)
                    strAnchorSent = GetAnchorStringMIS017Detail(strGroupString, True, 1)

                    MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTop BorderRight questext2'>" & IIf(Val(dblT1SMSRcvd(k)) > 0, strAnchorRcvd & Format(Val(dblT1SMSRcvd(k)), "##,##0") & "</a>", "&nbsp;") & "</td>")
                    MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTop " & IIf(IsVendor, "BorderRight", "BorderRightSilver") & " questext2 Bold'>" & IIf(Val(dblT1SMSSent(k)) > 0, strAnchorSent & Format(Val(dblT1SMSSent(k)), "##,##0") & "</a>", "&nbsp;") & "</td>")
                    If IsVendor Then
                        strAnchorDuplicate = GetAnchorStringMIS017Detail(strGroupString & "|10~1", True, 2)
                        MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTop BorderRightSilver questext2 Bold'>" & IIf(Val(dblT1SMSDuplicate(k)) > 0, strAnchorDuplicate & Format(Val(dblT1SMSDuplicate(k)), "##,##0") & "</a>", "&nbsp;") & "</td>")
                    End If
                Next
                ' -------------------------------------------------------------------------

                ' ---- Print Planning Count -----------------------------------------------
                If intPlanningFrequency > 0 AndAlso Not IsNothing(dtPlan) AndAlso Not IsNothing(dtColPlan) Then
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1)
                    strGroupString &= "|10~0)BE(" & Trim(arrParamString(27)) & ")BE(" & IIf(IsVendor, 1, 0)
                    For k = 0 To dtColPlan.Rows.Count - 1
                        strValue = strGroupString & ")BE(" & MISReportFx.CommonFxn.DateCheck.DateToString(dtColPlan.Rows(k).Item("YDateStart")) & _
                            ")BE(" & MISReportFx.CommonFxn.DateCheck.DateToString(dtColPlan.Rows(k).Item("YDateEnd"))

                        strAnchorPlan = GetAnchorStringMIS017Detail(strValue, True, 3)
                        MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>" & IIf(dblT1Planned(k) > 0, strAnchorPlan & Format(dblT1Planned(k), "##,##0") & "</a>", "&nbsp;") & "</td>")
                    Next

                    strValue = strGroupString & ")BE(" & MISReportFx.CommonFxn.DateCheck.DateToString(DateTime.Today.AddYears(-10)) & _
                          ")BE(" & MISReportFx.CommonFxn.DateCheck.DateToString(DateTime.Today.AddYears(10))
                    strAnchorPlan = GetAnchorStringMIS017Detail(strValue, True, 3)
                    MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTop BorderRightSilver questext2 Bold'>" & IIf(dblT1HTPlanned > 0, strAnchorPlan & Format(dblT1HTPlanned, "##,##0") & "</a>", "&nbsp;") & "</td>")
                End If
                ' -------------------------------------------------------------------------
                MISReportFx.PutValue(intMode, "</tr>")
            End If
        End While
        ' -------------------------------------------------------------------------

        ' ---- Print Summary - Grand Totals ---------------------------------------        
        strGroupString = ""
        strAnchor = GetAnchorStringMIS017Detail(strGroupString, intReportLevel > 2, 0)

        MISReportFx.PutValue(intMode, "<tr class='silver'>")
        MISReportFx.PutValue(intMode, "<td colspan='3' width='40%' align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & strAnchor & "Grand Total</a>&nbsp;</td>")

        strAnchorRcvd = GetAnchorStringMIS017Detail(strGroupString, True, 0)
        strAnchorSent = GetAnchorStringMIS017Detail(strGroupString, True, 1)

        ' ---- Print Total Count --------------------------------------------------
        MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & IIf(dblT0HTSMSRcvd > 0, strAnchorRcvd & Format(dblT0HTSMSRcvd, "##,##0") & "</a>", "&nbsp;") & "</td>")
        MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver " & IIf(IsVendor, "BorderRightWhite", "BorderRightSilver") & " questext2 Bold'>" & IIf(dblT0HTSMSSent > 0, strAnchorSent & Format(dblT0HTSMSSent, "##,##0") & "</a>", "&nbsp;") & "</td>")
        If IsVendor Then
            strAnchorDuplicate = GetAnchorStringMIS017Detail(strGroupString & "|10~1", True, 2)
            MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>" & IIf(dblT0HTSMSDuplicate > 0, strAnchorDuplicate & Format(dblT0HTSMSDuplicate, "##,##0") & "</a>", "&nbsp;") & "</td>")
        Else
            MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & IIf(dblT0HTStyleRcvd > 0, strAnchorRcvd & Format(dblT0HTStyleRcvd, "##,##0") & "</a>", "&nbsp;") & "</td>")
            MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>" & IIf(dblT0HTStyleSent > 0, strAnchorSent & Format(dblT0HTStyleSent, "##,##0") & "</a>", "&nbsp;") & "</td>")
        End If
        ' -------------------------------------------------------------------------

        ' ---- Print Column Data --------------------------------------------------
        For k = 0 To dtCol.Rows.Count - 1
            If Trim(dtCol.Rows(k).Item("ColumnName1")) = "" Then Continue For

            strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(3) & "~" & Trim(dtCol.Rows(k).Item("ColumnID1")) & "~" & Trim(dtCol.Rows(k).Item("ColumnName1")))
            strAnchorRcvd = GetAnchorStringMIS017Detail(strGroupString, True, 0)
            strAnchorSent = GetAnchorStringMIS017Detail(strGroupString, True, 1)

            MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & IIf(Val(dblT0SMSRcvd(k)) > 0, strAnchorRcvd & Format(Val(dblT0SMSRcvd(k)), "##,##0") & "</a>", "&nbsp;") & "</td>")
            MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver " & IIf(IsVendor, "BorderRightWhite", "BorderRightSilver") & " questext2 Bold'>" & IIf(Val(dblT0SMSSent(k)) > 0, strAnchorSent & Format(Val(dblT0SMSSent(k)), "##,##0") & "</a>", "&nbsp;") & "</td>")
            If IsVendor Then
                strAnchorDuplicate = GetAnchorStringMIS017Detail(strGroupString & "|10~1", True, 2)
                MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>" & IIf(Val(dblT0SMSDuplicate(k)) > 0, strAnchorDuplicate & Format(Val(dblT0SMSDuplicate(k)), "##,##0") & "</a>", "&nbsp;") & "</td>")
            End If
        Next
        ' -------------------------------------------------------------------------

        ' ---- Print Planning Count -----------------------------------------------
        If intPlanningFrequency > 0 AndAlso Not IsNothing(dtPlan) AndAlso Not IsNothing(dtColPlan) Then
            strGroupString = "10~0)BE(" & Trim(arrParamString(27)) & ")BE(" & IIf(IsVendor, 1, 0)
            For k = 0 To dtColPlan.Rows.Count - 1
                strValue = strGroupString & ")BE(" & MISReportFx.CommonFxn.DateCheck.DateToString(dtColPlan.Rows(k).Item("YDateStart")) & _
                    ")BE(" & MISReportFx.CommonFxn.DateCheck.DateToString(dtColPlan.Rows(k).Item("YDateEnd"))

                strAnchorPlan = GetAnchorStringMIS017Detail(strValue, True, 3)
                MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>&nbsp;" & IIf(dblT0Planned(k) > 0, strAnchorPlan & Format(dblT0Planned(k), "##,##0") & "</a>", "&nbsp;") & "</td>")
            Next
            strValue = strGroupString & ")BE(" & MISReportFx.CommonFxn.DateCheck.DateToString(DateTime.Today.AddYears(-10)) & _
                          ")BE(" & MISReportFx.CommonFxn.DateCheck.DateToString(DateTime.Today.AddYears(10))
            strAnchorPlan = GetAnchorStringMIS017Detail(strValue, True, 3)

            MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>" & IIf(dblT0HTPlanned > 0, strAnchorPlan & Format(dblT0HTPlanned, "##,##0") & "</a>", "&nbsp;") & "</td>")
        End If
        ' -------------------------------------------------------------------------
        MISReportFx.PutValue(intMode, "</tr>")
        ' -------------------------------------------------------------------------
        MISReportFx.PutValue(intMode, "</table><br /><br /><br />")
    End Sub

    Public Sub FormatReportColumn(ByVal intMode As Integer)
        Dim intLoop As Integer
        Dim strValue, strValue2, strRow2 As String
        Dim dtSome As DateTime

        iCountColumn = 0 : iCountSubColumn = 0 : iPlanColumn = 0
        strValue = "" : strRow2 = ""

        ' ---- Build Caption ------------------------------------------------------
        If Trim(strXCaption(0)) <> "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & Trim(strXCaption(2))
        ' -------------------------------------------------------------------------

        ' ================================== Print Rows ===========================================
        ' ---- Print Details ------------------------------------------------------
        MISReportFx.PutValue(intMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
        MISReportFx.PutValue(intMode, "<tr>") : strRow2 &= "<tr>"
        MISReportFx.PutValue(intMode, "<td width='20%' colspan='3' rowspan='2' align='center' valign='middle' class='silver BorderLeftSilver BorderTopSilver BorderRightWhite questext2 Bold'>" & strValue & "</td>")
        ' -------------------------------------------------------------------------

        ' ---- Total Column -------------------------------------------------------
        If IsVendor Then
            iCountSubColumn = 3
            MISReportFx.PutValue(intMode, "<td width='3%' colspan='3' align='center' valign='middle' class='silver BorderTopSilver BorderRightSilver questext2 Bold'>Total Count</td>")

            strValue2 = "<td width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Style</td>"
            strValue2 &= "<td width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Sent</td>"
            strValue2 &= "<td width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightSilver questext2 Bold'>Duplicate</td>"
            strRow2 &= strValue2
        Else
            iCountSubColumn = 2
            MISReportFx.PutValue(intMode, "<td width='2%' colspan='2' align='center' valign='middle' class='silver BorderTopSilver BorderRightSilver questext2 Bold'>SMS Count</td>")
            MISReportFx.PutValue(intMode, "<td width='2%' colspan='2' align='center' valign='middle' class='silver BorderTopSilver BorderRightSilver questext2 Bold'>Style Count</td>")

            strValue2 = "<td width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Recieved</td>"
            strValue2 &= "<td width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightSilver questext2 Bold'>Sent</td>"
            strRow2 &= strValue2 & strValue2
        End If
        ' -------------------------------------------------------------------------

        ' ---- Column Row Values --------------------------------------------------
        For intLoop = 0 To dtCol.Rows.Count - 1
            If Trim(dtCol.Rows(intLoop).Item("ColumnName1")) = "" Then Continue For

            iCountColumn += 1
            MISReportFx.PutValue(intMode, "<td width='3%' colspan='" & iCountSubColumn & "' align='center' valign='middle' class='silver BorderTopSilver BorderRightSilver questext2 Bold'>" & Trim(dtCol.Rows(intLoop).Item("ColumnName1")) & "</td>")
            strRow2 &= strValue2
        Next
        ' -------------------------------------------------------------------------

        ' ---- Date Column --------------------------------------------------------
        If intPlanningFrequency > 0 AndAlso Not IsNothing(dtPlan) AndAlso Not IsNothing(dtColPlan) Then
            strValue = strActivityDs & " Planning (" & IIf(intPlanningFrequency = 3, "Weekly", "Monthly") & ") for " & IIf(IsVendor, "SMS", "Style") & ""
            MISReportFx.PutValue(intMode, "<td width='1%' colspan='" & (dtColPlan.Rows.Count + 1) & "' align='center' valign='middle' class='silver BorderTopSilver BorderRightSilver questext2 Bold'>&nbsp;" & Trim(strValue) & "&nbsp;</td>")

            ' Row 2
            For intLoop = 0 To dtColPlan.Rows.Count - 1
                strValue = ""

                dtSome = MISReportFx.CommonFxn.DateCheck.DateToString(dtColPlan.Rows(intLoop).Item("YDateEnd"), 0)
                If dtSome.Year - DateTime.Now.Year < 5 Then
                    strValue = "by " & MISReportFx.CommonFxn.DateCheck.DateToString(dtColPlan.Rows(intLoop).Item("YDateEnd"), MISReportFx.DateFormat, True, False)
                Else
                    strValue = "beyond " & MISReportFx.CommonFxn.DateCheck.DateToString(dtColPlan.Rows(intLoop).Item("YDateStart"), MISReportFx.DateFormat, True, False)
                End If

                iPlanColumn += 1
                strRow2 &= "<td align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>" & strValue & "</td>"
            Next
            strRow2 &= "<td align='center' valign='middle' class='silver BorderTopWhite BorderRightSilver questext2 Bold'>Total</td>"
        End If
        ' -------------------------------------------------------------------------
        MISReportFx.PutValue(intMode, "</tr>") : strRow2 &= "</tr>"
        MISReportFx.PutValue(intMode, strRow2)
        ' =========================================================================================
    End Sub
    Private Function GetAnchorStringMIS017Detail(ByVal ReplaceStringValue As String, Optional ByVal Detail As Boolean = True, Optional ByVal iAnchorType As Integer = 0) As String
        Dim strAnchorString, strDrillParamInfo, strDrillParamText, strDrillFullText, strValue As String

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
        If Detail Then
            ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") & "0~016|25~" & Trim(arrParamString(29)) & "|26~|29~|33~|34~|35~|39~|61~1"
            If iAnchorType <> 1 Then ReplaceStringValue &= "|27~"
        End If
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        If Not Detail Then
            strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & "0" & Chr(34) & ", " _
                 & Chr(34) & "MIS017" & Chr(34) & ", " _
                 & Chr(34) & "402094000" & Chr(34) & ", " _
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
    Public Function GenerateSampleRequestStatisticalAnalysisQuery() As String
        Dim strQuery, strView, strView1, strViewSent, strWhere, strWhere1 As String

        ' =================== Where Clause ========================================================================
        strWhere = "" : strWhere1 = ""
        ' =========================================================================================================

        ' =================== Build Sample View ===================================================================
        ' ------- Basic View -----------------------------------------------
        strView = " SELECT " & _
            " " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, " & _
            " " & IIf(Trim(strXValueIDs(3)) = "", "''", Trim(strXValueIDs(3))) & " As ColumnID1, " & _
            " " & IIf(Trim(strXValue(3)) = "", "''", Trim(strXValue(3))) & " As ColumnName1, "

        If IsVendor Then
            strView &= " Duplicate = ISNULL((SELECT COUNT(DISTINCT SRV.ItemID) " & _
                "                       FROM SampleRqstHdr SRV " & _
                "                       WHERE SRV.CustomerID = SR.CustomerID " & _
                "                           And SRV.pRowID in (Select Top 1 s1.pRowID " & _
                "                                               From SampleRqstHdr s1 " & _
                "                                               Where s1.CustomerID = SRV.CustomerID And s1.VendorID = SRV.VendorID " & _
                "                                                   And s1.ItemID = SRV.ItemID And ISNULL(s1.ColorID,'') = ISNULL(SRV.ColorID,'') " & _
                "                                               Order by s1.Status Asc, s1.pRowID Desc) " & _
                "                           And SRV.ItemID = SR.ItemID AND SRV.VendorID <> SR.VendorID " & _
                "                           /* And SRV.ItemID = SR.ItemID And ISNULL(SRV.ColorID,'') = ISNULL(SR.ColorID,'') */ " & _
                "                           /* AND SRV.CustRefNo = SR.CustRefNo */ " & _
                "                           AND SRV.pRowID <> SR.pRowID AND Convert(int, SRV.Status) <> 65),0), "
        Else : strView &= " 0 As Duplicate, "
        End If

        strView &= " SR.pRowID AS SRID, SR.ItemID " & _
            " FROM SampleRqstHdr SR " & _
            " INNER JOIN ItemMst ItemMst ON ItemMst.pRowID = SR.ItemID " & _
            " " & strJoinON & " " & _
            " WHERE 1=1 " & strWhere & " " & strAddOnWhere & " ##WHERE## "
        ' ------------------------------------------------------------------

        ' ------- Compress Data --------------------------------------------
        strView = " SELECT v.GroupID1, v.GroupName1, v.GroupID2, v.GroupName2, v.GroupID3, v.GroupName3, v.ColumnID1, v.ColumnName1, " & _
            "       COUNT(v.SRID) As SMSCount, COUNT(DISTINCT v.ItemID) As StyleCount, SUM(v.Duplicate) As DuplicateCount " & _
            " FROM ( " & strView & " ) v " & _
            " WHERE 1=1 " & _
            " GROUP BY v.GroupID1, v.GroupName1, v.GroupID2, v.GroupName2, v.GroupID3, v.GroupName3, v.ColumnID1, v.ColumnName1 "
        ' ------------------------------------------------------------------

        ' ------- Build View SRs where Activity is Done / Sent -------------
        strWhere1 = " And SR.pRowID IN " & _
            "               (SELECT SmplTnA.SRID FROM SmplTnA WHERE SmplTnA.ActualDt IS NOT NULL" & _
            "                    AND SmplTnA.ActivityID = '" & Trim(arrParamString(27)) & "'" & _
            "                    AND SR.pRowID = SmplTnA.SRID) "
        strViewSent = Replace(strView, "##WHERE##", strWhere1)
        ' ------------------------------------------------------------------
        strView = Replace(strView, "##WHERE##", "")
        ' =========================================================================================================

        ' =================== Build Query =========================================================================
        strQuery = " SELECT sr.GroupID1, sr.GroupName1, sr.GroupID2, sr.GroupName2, " & _
            " sr.GroupID3, sr.GroupName3, sr.ColumnID1, sr.ColumnName1, " & _
            " SUM(sr.SMSCount) As Received_SMSCount, SUM(sr.StyleCount) As Received_StyleCount, SUM(sr.DuplicateCount) As DuplicateCount, " & _
            " SUM(tbl2.SMSCount) As Sent_SMSCount, SUM(tbl2.StyleCount) As Sent_StyleCount " & _
            " FROM ( " & strView & " ) sr " & _
            " LEFT JOIN ( " & strViewSent & " ) tbl2 ON sr.GroupID1 = tbl2.GroupID1 AND sr.GroupID2 = tbl2.GroupID2 " & _
            "                      AND sr.GroupID3 = tbl2.GroupID3 AND sr.ColumnID1 = tbl2.ColumnID1 " & _
            " GROUP BY sr.GroupID1, sr.GroupName1, sr.GroupID2, sr.GroupName2, sr.GroupID3, sr.GroupName3, sr.ColumnID1, sr.ColumnName1 " & _
            " ORDER BY sr.GroupName1, sr.GroupName2, sr.GroupName3, sr.ColumnName1  "
        ' =========================================================================================================

        If intPlanningFrequency < 1 Then Return strQuery

        ' =================== Dispatch Planning - Basic View ======================================================
        ' -- Build Where ---------------------------------------------------
        strWhere1 = " AND SmplTnA.ActualDt IS NULL "
        If Trim(arrParamString(27)) <> "" Then strWhere1 &= " AND SmplTnA.ActivityID  " & IIf(InStr(Trim(LCase(arrParamString(27))), "null") > 0, " is null ", " = '" & Trim(arrParamString(27)) & "' ")

        ' If not Sent by Other Vendor
        If Not IsVendor Then
            strWhere1 &= " AND SR.CustomerID +'|' + SR.ItemID +'|' + SmplTnA.ActivityID " & _
                "            NOT IN (SELECT OthSR.CustomerID +'|' + OthSR.ItemID +'|' + OthTnA.ActivityID " & _
                "                       FROM SmplTnA OthTnA " & _
                "                       INNER JOIN SampleRqstHdr OthSR on OthSR.pRowID = OthTnA.SRID " & _
                "                       WHERE OthTnA.ActualDt IS NOT NULL " & _
                "                           AND OthSR.CustomerID = SR.CustomerID AND OthSR.ItemID = SR.ItemID " & _
                "                           AND OthTnA.ActivityID = SmplTnA.ActivityID " & _
                "                    ) "
        End If
        ' ------------------------------------------------------------------

        ' -- Build View  ---------------------------------------------------
        strView1 = " SELECT " & _
            " " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, " & _
            "   " & IIf(IsVendor, "SR.pRowID", "SR.ItemID") & " As _ID, SmplTnA.EstimatedDt " & _
            " FROM  SmplTnA SmplTnA " & _
            " INNER JOIN SampleRqstHdr SR on SR.pRowID = SmplTnA.SRID " & _
            " INNER JOIN ItemMst ItemMst ON ItemMst.pRowID = SR.ItemID " & _
            " " & strJoinON & " " & _
            " WHERE 1=1 " & strWhere & " " & strWhere1 & " " & strAddOnWhere & " "
        ' ------------------------------------------------------------------
        ' =========================================================================================================

        ' =================== Planning - For the Period ===========================================================
        ' -- For the Period-------------------------------------------------
        strWhere1 = " AND v.EstimatedDt >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(1), MISReportFx.DateFormat) & " " & _
            " AND DATEADD(d, -1, v.EstimatedDt) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(4), MISReportFx.DateFormat) & " "
        ' ------------------------------------------------------------------

        ' -- Build Date Column ---------------------------------------------
        strViewSent = "[dbo].[CalculateFlexiDate](" & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(1), MISReportFx.DateFormat) & ", " _
           & " MIN(v.EstimatedDt), " & intPlanningFrequency & ", ##TYPE##)"
        ' ------------------------------------------------------------------

        ' ------- Compress Data --------------------------------------------
        strView = " SELECT v.GroupID1, v.GroupName1, v.GroupID2, v.GroupName2, v.GroupID3, v.GroupName3, v._ID, " & _
            "       " & Replace(strViewSent, "##TYPE##", "1") & " As YDateStart, " & Replace(strViewSent, "##TYPE##", "2") & " As YDateEnd " & _
            " FROM ( " & strView1 & " ) v " & _
            " WHERE 1=1 " & strWhere1 & " " & _
            " GROUP BY v.GroupID1, v.GroupName1, v.GroupID2, v.GroupName2, v.GroupID3, v.GroupName3, v._ID "
        ' ------------------------------------------------------------------
        ' =========================================================================================================

        ' =================== Planning - Prior to Period ==========================================================
        ' -- For the Period-------------------------------------------------
        strViewSent = MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(1), MISReportFx.DateFormat)
        strWhere1 = " AND v.EstimatedDt < " & strViewSent & " "
        ' ------------------------------------------------------------------

        ' ------- Compress Data --------------------------------------------
        strView &= " UNION " & _
            "   SELECT v.GroupID1, v.GroupName1, v.GroupID2, v.GroupName2, v.GroupID3, v.GroupName3, v._ID, " & _
            "       dbo.CDate(DATEADD(yy,-10,getdate())) As YDateStart, DATEADD(d, -1, " & strViewSent & ") As YDateEnd " & _
            " FROM ( " & strView1 & " ) v " & _
            " WHERE 1=1 " & strWhere1 & " " & _
            " GROUP BY v.GroupID1, v.GroupName1, v.GroupID2, v.GroupName2, v.GroupID3, v.GroupName3, v._ID "
        ' ------------------------------------------------------------------
        ' =========================================================================================================

        ' =================== Planning - Later than Period ========================================================
        ' -- For the Period-------------------------------------------------
        strViewSent = MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(4), MISReportFx.DateFormat)
        strWhere1 = " AND v.EstimatedDt > " & strViewSent & " "
        ' ------------------------------------------------------------------

        ' ------- Compress Data --------------------------------------------
        strView &= " UNION " & _
            "   SELECT v.GroupID1, v.GroupName1, v.GroupID2, v.GroupName2, v.GroupID3, v.GroupName3, v._ID, " & _
            "       DATEADD(d, 1, " & strViewSent & ") As YDateStart, dbo.CDate(DATEADD(yy,10,getdate())) As YDateEnd " & _
            " FROM ( " & strView1 & " ) v " & _
            " WHERE 1=1 " & strWhere1 & " " & _
            " GROUP BY v.GroupID1, v.GroupName1, v.GroupID2, v.GroupName2, v.GroupID3, v.GroupName3, v._ID "
        ' ------------------------------------------------------------------
        ' =========================================================================================================

        ' =================== Dispatch Planning - Finalize Query ==================================================
        ' -- Build Query ---------------------------------------------------
        strQuery &= "           " & Chr(253) & "              " & _
            " SELECT sr.GroupID1, sr.GroupName1, sr.GroupID2, sr.GroupName2, sr.GroupID3, sr.GroupName3, " & _
            "       sr.YDateStart, sr.YDateEnd, COUNT(*) As Count " & _
            " FROM ( " & strView & " ) sr " & _
            " GROUP BY sr.GroupID1, sr.GroupName1, sr.GroupID2, sr.GroupName2, " & _
            "  sr.GroupID3, sr.GroupName3, sr.YDateStart, sr.YDateEnd " & _
            " ORDER BY sr.GroupName1, sr.GroupName2, sr.GroupName3, sr.YDateStart, sr.YDateEnd "
        ' ------------------------------------------------------------------
        ' =========================================================================================================

        Return strQuery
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

        ' -- Status --------------------------------------------------------
        Select Case Val(arrParamString(29))
            Case 0        ' Open
                strSelQry &= " And SR.Status = '00' "
            Case 2        ' Archieve
                strSelQry &= " And (SR.Status = '50' or SR.Status = '65') "
            Case 3        ' Approved
                strSelQry &= " And SR.Status = '20' "
            Case 4        ' Cancel
                strSelQry &= " And SR.Status = '65' "
            Case 12, 14        ' 12 - Price Okay, but No PO; 14 - PO Received
                If Val(arrParamString(29)) = 12 Then strSelQry &= " And ISNULL(SR.IsPriceOkay,0) > 0 "
                strSelQry &= " And SR.ItemID " & IIf(Val(arrParamString(29)) = 14, " IN ", " NOT IN ") & " " & _
                    "           (SELECT POItemDtl.ItemID FROM POItemDtl " & _
                    "               INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                    "               INNER JOIN POHdr on POHdr.pRowID = POItemHdr.POID " & _
                    "               WHERE POItemDtl.ItemID = SR.ItemID AND POHdr.CustomerID = SR.CustomerID " & _
                    "           ) "
            Case 18         ' 18 - Season Changed
                strSelQry &= " And ISNULL(SR.POSeasonID,'') <> '' AND ISNULL(SR.POSeasonID,'') <> ISNULL(SR.SeasonID,'') "
            Case Else        'All
        End Select
        ' -- End - Status -------------------------------------------------

        ' -- Selection Criteria --------------------------------------------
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
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(0) = MISReportFx.GetXValueMapping(Val(strXValueIdx(0)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 2 ----------------------------------------------
        colXValue = MISReportFx.GetXValueSample(Val(strXValueIdx(1)), Val(strXValueIdx(0)), Val(strXValueIdx(2)), 1, Val(strXValueIdx(3)))
        strXCaption(1) = Trim(colXValue.Item("XValueCaption"))
        strXValue(1) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(1) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(1) = MISReportFx.GetXValueMapping(Val(strXValueIdx(1)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 3 ----------------------------------------------
        colXValue = MISReportFx.GetXValueSample(Val(strXValueIdx(2)), Val(strXValueIdx(0)), Val(strXValueIdx(1)), 2, Val(strXValueIdx(3)))
        strXCaption(2) = Trim(colXValue.Item("XValueCaption"))
        strXValue(2) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(2) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(2) = MISReportFx.GetXValueMapping(Val(strXValueIdx(2)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 4 ----------------------------------------------
        colXValue = MISReportFx.GetXValueSample(Val(strXValueIdx(3)), Val(strXValueIdx(0)), Val(strXValueIdx(1)), 3, Val(strXValueIdx(2)))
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
