Imports Microsoft.VisualBasic
Imports System.Linq
Imports System.Data
Imports System.Data.DataException
Imports System.Collections.Generic
Imports DocumentFormat.OpenXml
Imports A1 = DocumentFormat.OpenXml.Drawing
Imports C = DocumentFormat.OpenXml.Drawing.Charts
Imports Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports System.Web.Configuration

Public Class PORejectionCount
    Private MISReportFx As MISReports
    Private ds As DataSet
    Private dtTemp, dtCol As DataTable

    'Public CommonFxn As CommonLayer.Common

    Private openXmlCommon As OpenXMLCommon
    Private xlsDoc As SpreadsheetDocument

    Private arrParamString(), arrParamText(), arrMoreParamInfo(), strXCaption(3), strXValue(3), strXValueIDs(3), strXValueIdx(3), strXValueSelIdx(3), strRowDataString As String
    Private strJoinON, strAddOnWhere, strSpecialSelCriteria, strColumnCaptionForValue, strValueFormat, strValue, strValue1, strCountType, arrInclude() As String
    Private intTotalColumn, intReportLevel, iActivityStatus As Int16
    Private dtDate1, dtDate2 As Date
    Private blnShowCommercialInfo, IsPOApprovalEnabled As Boolean
    Private bColumns(4) As Boolean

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

        ' ---- Activity Status ---------------------------------------------
        iActivityStatus = Val(arrParamString(23))
        ' ------------------------------------------------------------------

        ' ---- Populate Include --------------------------------------------
        If Val(arrParamString(61)) > 0 Then bColumns(0) = True
        If Val(arrParamString(62)) > 0 Then bColumns(1) = True
        If Val(arrParamString(63)) > 0 Then bColumns(2) = True
        If Val(arrParamString(64)) > 0 Then bColumns(3) = True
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
        Dim DataView As DataView
        strQry = ""
        ' ============== Fetch Data ======================================================================
        MISReportFx.ProcessMessage = "Retrieving Data.."

        ' ---- Build Query ----------------------------------------------
        strQry = GeneratePORejectionCountQuery()
        ' ---------------------------------------------------------------

        ' -- Execute Query ----------------------------------------------
        Try
            ds = MISReportFx.CommonFxn.GetData(strQry)
            dtTemp = ds.Tables(0)
            dtCol = dtTemp.DefaultView.ToTable(True, "ColumnID1", "ColumnName1")
            DataView = dtCol.DefaultView
            DataView.Sort = "ColumnName1"
            dtCol = DataView.ToTable()

        Catch ex As Exception
            MISReportFx.Status = MISReports.enumStatus.ErrorInProcessing
            MISReportFx.ProcessMessage = ex.Message
            Exit Sub
        End Try

        If dtTemp.Rows.Count < 1 OrElse dtCol.Rows.Count < 1 Then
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

        ' -- Generate Graph ---------------------------------------------
        If MISReportFx.OpenMode = 11 Then
            GenareteGraph()
            MISReportFx.Status = MISReports.enumStatus.Completed
            Exit Sub
        End If
        ' ---------------------------------------------------------------

        ' -- Generate Report --------------------------------------------
        GeneratePORejectionCountReport(MISReportFx.OpenMode)
        ' ---------------------------------------------------------------
    End Sub

#Region " Format Report - PO Rejection Count"
    Private Sub GeneratePORejectionCountReport(ByVal intMode As Integer)
        Dim i, k, intT1Count, intT2Count, intT3Count, intGroup3Count, intGroup4Count As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strGroupID4, strGroupName4, strValue, strAnchor, strAnchorFilter, strGroupString As String
        Dim dblTotalNo, dblRejected, dblTimeRejected, dblPass, dblSubAppCount, dblHTTotalNo, dblHTRejected, dblHTTimeRejected, dblHTPass, dblHTSubAppCount As Double
        Dim dblT3TotalNo(), dblT3Rejected(), dblT3TimeRejected(), dblT3Pass(), dblT3SubAppCount() As Double
        Dim dblT2TotalNo(), dblT2Rejected(), dblT2TimeRejected(), dblT2Pass(), dblT2SubAppCount() As Double
        Dim dblT1TotalNo(), dblT1Rejected(), dblT1TimeRejected(), dblT1Pass(), dblT1SubAppCount() As Double
        Dim dblGTotalNo(), dblGRejected(), dblGTimeRejected(), dblGPass(), dblGSubAppCount() As Double
        Dim blnGroup1Printed, blnGroup2Printed, blnGroup3Printed As Boolean
        Dim drCol() As DataRow

        FormatReportColumn(intMode)

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 Then
            MISReportFx.PutValue(intMode, "<tr>")
            MISReportFx.PutValue(intMode, "<td align='Middle' colspan='" & intTotalColumn & "' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(intMode, "</tr>")
            MISReportFx.PutValue(intMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------

        ReDim dblGTotalNo(dtCol.Rows.Count - 1) : ReDim dblGRejected(dtCol.Rows.Count - 1) : ReDim dblGTimeRejected(dtCol.Rows.Count - 1)
        ReDim dblGPass(dtCol.Rows.Count - 1) : ReDim dblGSubAppCount(dtCol.Rows.Count - 1)
        i = 0
        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : blnGroup1Printed = False : intT1Count = 0
            ReDim dblT1TotalNo(dtCol.Rows.Count - 1) : ReDim dblT1Rejected(dtCol.Rows.Count - 1) : ReDim dblT1TimeRejected(dtCol.Rows.Count - 1)
            ReDim dblT1Pass(dtCol.Rows.Count - 1) : ReDim dblT1SubAppCount(dtCol.Rows.Count - 1)

            Do While i < dtTemp.Rows.Count AndAlso Trim(strGroupID1) = Trim(dtTemp.Rows(i).Item("GroupID1"))             ' Group 2 Loop
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : blnGroup2Printed = False : intT2Count = 0
                ReDim dblT2TotalNo(dtCol.Rows.Count - 1) : ReDim dblT2Rejected(dtCol.Rows.Count - 1) : ReDim dblT2TimeRejected(dtCol.Rows.Count - 1)
                ReDim dblT2Pass(dtCol.Rows.Count - 1) : ReDim dblT2SubAppCount(dtCol.Rows.Count - 1)
                intGroup3Count = dtTemp.DefaultView.ToTable(True, "GroupID1", "GroupID2", "GroupID3").Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ").Length

                While i < dtTemp.Rows.Count AndAlso Trim(strGroupID1) = Trim(dtTemp.Rows(i).Item("GroupID1")) AndAlso Trim(strGroupID2) = Trim(dtTemp.Rows(i).Item("GroupID2"))    ' Detail Loop
                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))
                    strGroupID4 = "" : strGroupName4 = "" : blnGroup3Printed = False : intT3Count = 0
                    ReDim dblT3TotalNo(dtCol.Rows.Count - 1) : ReDim dblT3Rejected(dtCol.Rows.Count - 1) : ReDim dblT3TimeRejected(dtCol.Rows.Count - 1)
                    ReDim dblT3Pass(dtCol.Rows.Count - 1) : ReDim dblT3SubAppCount(dtCol.Rows.Count - 1)

                    intGroup4Count = dtTemp.DefaultView.ToTable(True, "GroupID1", "GroupID2", "GroupID3", "GroupID4").Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' And GroupID3 = '" & strGroupID3 & "' ").Length

                    Do While i < dtTemp.Rows.Count AndAlso Trim(strGroupID1) = Trim(dtTemp.Rows(i).Item("GroupID1")) AndAlso Trim(strGroupID2) = Trim(dtTemp.Rows(i).Item("GroupID2")) AndAlso Trim(strGroupID3) = Trim(dtTemp.Rows(i).Item("GroupID3"))
                        strGroupID4 = Trim(dtTemp.Rows(i).Item("GroupID4"))
                        strGroupName4 = Trim(dtTemp.Rows(i).Item("GroupName4"))

                        ' ---- Print Group Header 1 -----------------------------------------------
                        If Trim(strGroupID1) <> "" AndAlso Not blnGroup1Printed Then
                            MISReportFx.PutValue(intMode, "<tr class='yellow'>")
                            MISReportFx.PutValue(intMode, "<td colspan='4' align='left' width='40%' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver questext2 Bold'>" & Trim(strGroupName1) & "</td>")
                            MISReportFx.PutValue(intMode, "<td colspan='" & intTotalColumn - 4 & "' align='left' width='60%' valign='top' class='BorderRightSilver BorderTopSilver questext2 Bold'>&nbsp;</td>")
                            MISReportFx.PutValue(intMode, "</tr>")
                            blnGroup1Printed = True
                        End If
                        ' -------------------------------------------------------------------------

                        ' ---- Print Group Header 2 -----------------------------------------------
                        If Trim(strGroupID2) <> "" AndAlso Not blnGroup2Printed AndAlso intGroup3Count > 1 Then
                            MISReportFx.PutValue(intMode, "<tr class='yellow'>")
                            MISReportFx.PutValue(intMode, "<td align='left' width='2%' valign='top' class='BorderLeftSilver BorderTopSilver questext2 Bold'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(intMode, "<td colspan='3' align='left' width='38%' valign='top' class='BorderRight BorderTopSilver questext2 Bold'>" & Trim(strGroupName2) & "</td>")
                            MISReportFx.PutValue(intMode, "<td colspan='" & intTotalColumn - 4 & "' align='left' width='60%' valign='top' class='BorderRightSilver BorderTopSilver questext2 Bold'>&nbsp;</td>")
                            MISReportFx.PutValue(intMode, "</tr>")
                            blnGroup2Printed = True
                        End If
                        ' -------------------------------------------------------------------------

                        ' ---- Print Group Header 3 -----------------------------------------------
                        If Trim(strGroupID3) <> "" AndAlso Not blnGroup3Printed AndAlso intGroup4Count > 1 Then
                            MISReportFx.PutValue(intMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                            If intGroup3Count > 1 Then
                                MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver questext2", "BorderTop NinePX") & " Bold'>&nbsp;&nbsp;&nbsp;</td>")
                                MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='" & IIf(intReportLevel < 3, "BorderTopSilver questext2", "BorderTop NinePX") & "'>&nbsp;&nbsp;&nbsp;</td>")
                                MISReportFx.PutValue(intMode, "<td colspan='2' width='36%' align='left' valign='top' class='BorderRight " & IIf(intReportLevel < 3, "BorderTopSilver questext2", "BorderTop NinePX") & "'>" & Trim(strGroupName3) & "&nbsp;</td>")
                            Else
                                strValue = IIf(Trim(dtTemp.Rows(i).Item("GroupName2")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName2")))
                                strValue &= IIf(Trim(strValue) <> "", " - ", "") & IIf(Trim(dtTemp.Rows(i).Item("GroupName3")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName3")))

                                MISReportFx.PutValue(intMode, "<td colspan='2' width='2%' nowrap class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver questext2", "BorderTop NinePX") & " '>&nbsp;&nbsp;&nbsp;</td>")
                                MISReportFx.PutValue(intMode, "<td colspan='2' width='38%' align='left' valign='top' class='" & IIf(intReportLevel < 3, "BorderTopSilver questext2", "BorderTop NinePX") & " BorderRight questions'>" & strValue & "</a>&nbsp;</td>")
                            End If

                            MISReportFx.PutValue(intMode, "<td colspan='" & intTotalColumn - 4 & "' align='left' width='60%' valign='top' class='BorderRightSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>&nbsp;</td>")
                            MISReportFx.PutValue(intMode, "</tr>")
                            blnGroup3Printed = True
                        End If
                        ' -------------------------------------------------------------------------

                        ' ---- Print Details ------------------------------------------------------
                        strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3)
                        strGroupString &= "|111~" & strGroupID4 & "~" & strGroupName4
                        strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^0", intReportLevel > 2)

                        MISReportFx.PutValue(intMode, "<tr>")
                        If intGroup4Count > 1 Then
                            MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop  " & IIf(intReportLevel < 3, "questext2", "NinePX") & "'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderTop  " & IIf(intReportLevel < 3, "questext2", "NinePX") & "'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderTop  " & IIf(intReportLevel < 3, "questext2", "NinePX") & "'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(intMode, "<td width='34%' align='left' valign='top' class='BorderTop BorderRight  " & IIf(intReportLevel < 3, "questext2", "NinePX") & "'>" & strAnchor & IIf(Trim(dtTemp.Rows(i).Item("GroupID4")) = "" AndAlso Trim(dtTemp.Rows(i).Item("GroupName3")) <> "", Trim(dtTemp.Rows(i).Item("GroupName3")), Trim(dtTemp.Rows(i).Item("GroupName4"))) & "</a>&nbsp;</td>")
                        Else
                            strValue = ""
                            If Not blnGroup2Printed Then strValue = IIf(Trim(dtTemp.Rows(i).Item("GroupName2")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName2")))
                            If Not blnGroup3Printed Then strValue &= IIf(Trim(strValue) <> "", " - ", "") & IIf(Trim(dtTemp.Rows(i).Item("GroupName3")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName3")))
                            strValue &= IIf(Trim(strValue) <> "", " - ", "") & IIf(Trim(dtTemp.Rows(i).Item("GroupName4")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName4")))

                            MISReportFx.PutValue(intMode, "<td colspan='3' width='2%' nowrap class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver questext2", "BorderTop NinePX") & " '>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(intMode, "<td width='38%' align='left' valign='top' class='" & IIf(intReportLevel < 3, "BorderTopSilver questext2", "BorderTop NinePX") & " BorderRight questions'>" & strAnchor & strValue & "</a>&nbsp;</td>")
                        End If

                        dblHTTotalNo = 0 : dblHTRejected = 0 : dblHTTimeRejected = 0 : dblHTPass = 0 : dblHTSubAppCount = 0
                        For k = 0 To dtCol.Rows.Count
                            dblTotalNo = 0 : dblRejected = 0 : dblTimeRejected = 0 : dblPass = 0 : dblSubAppCount = 0
                            strAnchorFilter = ""

                            If k < dtCol.Rows.Count Then
                                strValue = "GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' And GroupID3 = '" & strGroupID3 & "'  And GroupID4 = '" & strGroupID4 & "' AND ColumnID1 = '" & Trim(dtCol.Rows(k).Item("ColumnID1")) & "' "
                                drCol = dtTemp.Select(strValue)

                                If drCol.Length > 0 Then
                                    dblTotalNo = Val(drCol(0).Item("TotalNo"))
                                    dblRejected = Val(drCol(0).Item("RejectionCount"))
                                    dblTimeRejected = Val(drCol(0).Item("TimeRejectionCount"))
                                    dblPass = Val(drCol(0).Item("PassCount"))
                                    dblSubAppCount = Val(drCol(0).Item("SubAppCount"))
                                End If

                                dblHTTotalNo += dblTotalNo : dblHTRejected += dblRejected : dblHTTimeRejected += dblTimeRejected : dblHTPass += dblPass : dblHTSubAppCount += dblSubAppCount
                                dblT3TotalNo(k) = Val(dblT3TotalNo(k)) + dblTotalNo : dblT3Rejected(k) = Val(dblT3Rejected(k)) + dblRejected : dblT3TimeRejected(k) = Val(dblT3TimeRejected(k)) + dblTimeRejected : dblT3Pass(k) = Val(dblT3Pass(k)) + dblPass : dblT3SubAppCount(k) = Val(dblT3SubAppCount(k)) + dblSubAppCount
                                dblT2TotalNo(k) = Val(dblT2TotalNo(k)) + dblTotalNo : dblT2Rejected(k) = Val(dblT2Rejected(k)) + dblRejected : dblT2TimeRejected(k) = Val(dblT2TimeRejected(k)) + dblTimeRejected : dblT2Pass(k) = Val(dblT2Pass(k)) + dblPass : dblT2SubAppCount(k) = Val(dblT2SubAppCount(k)) + dblSubAppCount
                                dblT1TotalNo(k) = Val(dblT1TotalNo(k)) + dblTotalNo : dblT1Rejected(k) = Val(dblT1Rejected(k)) + dblRejected : dblT1TimeRejected(k) = Val(dblT1TimeRejected(k)) + dblTimeRejected : dblT1Pass(k) = Val(dblT1Pass(k)) + dblPass : dblT1SubAppCount(k) = Val(dblT1SubAppCount(k)) + dblSubAppCount
                                dblGTotalNo(k) = Val(dblGTotalNo(k)) + dblTotalNo : dblGRejected(k) = Val(dblGRejected(k)) + dblRejected : dblGTimeRejected(k) = Val(dblGTimeRejected(k)) + dblTimeRejected : dblGPass(k) = Val(dblGPass(k)) + dblPass : dblGSubAppCount(k) = Val(dblGSubAppCount(k)) + dblSubAppCount
                                If Trim(dtCol.Rows(k).Item("ColumnName1")) = "" Then Continue For
                                strAnchorFilter = "|" & strXValueSelIdx(3) & "~" & Trim(dtCol.Rows(k).Item("ColumnID1")) & "~" & Trim(dtCol.Rows(k).Item("ColumnName1"))
                            Else
                                dblTotalNo = dblHTTotalNo : dblRejected = dblHTRejected : dblTimeRejected = dblHTTimeRejected : dblPass = dblHTPass : dblSubAppCount = dblHTSubAppCount
                            End If

                            strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3 & strAnchorFilter)
                            strGroupString &= "|111~" & strGroupID4 & "~" & strGroupName4
                            strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^0", True)
                            MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='" & IIf(intReportLevel < 3 AndAlso intGroup4Count < 2, "BorderTopSilver", "BorderTop") & " " & IIf(bColumns(0) OrElse bColumns(1) OrElse bColumns(2) OrElse bColumns(3) OrElse k < dtCol.Rows.Count, "BorderRight", "BorderRightSilver") & " questions'>" & "" & IIf(dblTotalNo = 0, "&nbsp;", strAnchor & Microsoft.VisualBasic.Format(dblTotalNo, "##,##0;(##,###)")) & "</a></td>")

                            If bColumns(0) Then
                                strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^2", True)
                                MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='" & IIf(intReportLevel < 3 AndAlso intGroup4Count < 2, "BorderTopSilver", "BorderTop") & " " & IIf(bColumns(1) OrElse bColumns(2) OrElse bColumns(3) OrElse k < dtCol.Rows.Count, "BorderRight", "BorderRightSilver") & " questions'>" & "" & IIf(dblSubAppCount = 0, "&nbsp;", strAnchor & Microsoft.VisualBasic.Format(dblSubAppCount, "##,##0;(##,###)")) & "</a></td>")
                            End If

                            If bColumns(1) Then
                                strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^1", True)
                                MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='" & IIf(intReportLevel < 3 AndAlso intGroup4Count < 2, "BorderTopSilver", "BorderTop") & " " & IIf(bColumns(2) OrElse bColumns(3) OrElse k < dtCol.Rows.Count, "BorderRight", "BorderRightSilver") & " questions'>" & "" & IIf(dblRejected = 0, "&nbsp;", strAnchor & Microsoft.VisualBasic.Format(dblRejected, "##,##0;(##,###)")) & "</a></td>")
                            End If

                            If bColumns(2) Then
                                strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^1", True)
                                MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='" & IIf(intReportLevel < 3 AndAlso intGroup4Count < 2, "BorderTopSilver", "BorderTop") & " " & IIf(bColumns(3) OrElse k < dtCol.Rows.Count, "BorderRight", "BorderRightSilver") & " questions'>" & "" & IIf(dblTimeRejected = 0, "&nbsp;", strAnchor & Microsoft.VisualBasic.Format(dblTimeRejected, "##,##0;(##,###)")) & "</a></td>")
                            End If

                            If bColumns(3) Then
                                strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^3", True)
                                MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='" & IIf(intReportLevel < 3 AndAlso intGroup4Count < 2, "BorderTopSilver", "BorderTop") & " " & IIf(k < dtCol.Rows.Count, "BorderRight", "BorderRightSilver") & " questions'>" & "" & IIf(dblPass = 0, "&nbsp;", strAnchor & Microsoft.VisualBasic.Format(dblPass, "##,##0;(##,###)")) & "</a></td>")
                            End If
                        Next
                        MISReportFx.PutValue(intMode, "</tr>")
                        ' -------------------------------------------------------------------------

                        ' ---- Skip Records -------------------------------------------------------
                        Do While i < dtTemp.Rows.Count AndAlso Trim(dtTemp.Rows(i).Item("GroupID1")) = Trim(strGroupID1) AndAlso Trim(dtTemp.Rows(i).Item("GroupID2")) = Trim(strGroupID2) AndAlso Trim(dtTemp.Rows(i).Item("GroupID3")) = Trim(strGroupID3) AndAlso Trim(dtTemp.Rows(i).Item("GroupID4")) = Trim(strGroupID4)     ' Detail Loop
                            i += 1
                        Loop
                        intT3Count += 1
                        ' -------------------------------------------------------------------------
                    Loop
                    '' ---- Print Group 3 Footer - Totals --------------------------------------
                    If Trim(strGroupName3) <> "" AndAlso intT3Count > 1 Then
                        strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3)
                        strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^0", intReportLevel > 2)

                        MISReportFx.PutValue(intMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                        MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop " & IIf(intReportLevel < 3, "questext2", "NinePX") & "'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderTop " & IIf(intReportLevel < 3, "questext2", "NinePX") & "'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderTop " & IIf(intReportLevel < 3, "questext2", "NinePX") & "'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='34%' align='left' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel < 3, "questext2", "NinePX") & " Bold'>" & strAnchor & "Sub Total for " & Trim(strGroupName3) & "</a>&nbsp;</td>")

                        ' Print Column Value
                        dblHTTotalNo = 0 : dblHTRejected = 0 : dblHTTimeRejected = 0 : dblHTPass = 0 : dblHTSubAppCount = 0
                        For k = 0 To dtCol.Rows.Count
                            dblTotalNo = 0 : dblRejected = 0 : dblTimeRejected = 0 : dblPass = 0 : dblSubAppCount = 0
                            strAnchorFilter = ""
                            If k < dtCol.Rows.Count Then
                                dblTotalNo = Val(dblT3TotalNo(k))
                                dblRejected = Val(dblT3Rejected(k))
                                dblTimeRejected = Val(dblT3TimeRejected(k))
                                dblPass = Val(dblT3Pass(k))
                                dblSubAppCount = Val(dblT3SubAppCount(k))

                                dblHTTotalNo += dblTotalNo : dblHTRejected += dblRejected : dblHTTimeRejected += dblTimeRejected : dblHTPass += dblPass : dblHTSubAppCount += dblSubAppCount
                                If Trim(dtCol.Rows(k).Item("ColumnName1")) = "" Then Continue For
                                strAnchorFilter = "|" & strXValueSelIdx(3) & "~" & Trim(dtCol.Rows(k).Item("ColumnID1")) & "~" & Trim(dtCol.Rows(k).Item("ColumnName1"))
                            Else
                                dblTotalNo = dblHTTotalNo : dblRejected = dblHTRejected : dblTimeRejected = dblHTTimeRejected : dblPass = dblHTPass : dblSubAppCount = dblHTSubAppCount
                            End If

                            strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3 & strAnchorFilter)
                            strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^0", True)
                            MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTop " & IIf(bColumns(0) OrElse bColumns(1) OrElse bColumns(2) OrElse bColumns(3) OrElse k < dtCol.Rows.Count, "BorderRight", "BorderRightSilver") & " " & IIf(intReportLevel < 3, "questext2", "NinePX") & " Bold'>" & "" & IIf(dblTotalNo = 0, "&nbsp;", strAnchor & Microsoft.VisualBasic.Format(dblTotalNo, "##,##0;(##,###)")) & "</a></td>")

                            If bColumns(0) Then
                                strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^2", True)
                                MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTop " & IIf(bColumns(1) OrElse bColumns(2) OrElse bColumns(3) OrElse k < dtCol.Rows.Count, "BorderRight", "BorderRightSilver") & " " & IIf(intReportLevel < 3, "questext2", "NinePX") & " Bold'>" & "" & IIf(dblSubAppCount = 0, "&nbsp;", strAnchor & Microsoft.VisualBasic.Format(dblSubAppCount, "##,##0;(##,###)")) & "</a></td>")
                            End If

                            If bColumns(1) Then
                                strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^1", True)
                                MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTop " & IIf(bColumns(2) OrElse bColumns(3) OrElse k < dtCol.Rows.Count, "BorderRight", "BorderRightSilver") & " " & IIf(intReportLevel < 3, "questext2", "NinePX") & " Bold'>" & "" & IIf(dblRejected = 0, "&nbsp;", strAnchor & Microsoft.VisualBasic.Format(dblRejected, "##,##0;(##,###)")) & "</a></td>")
                            End If

                            If bColumns(2) Then
                                strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^1", True)
                                MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTop " & IIf(bColumns(3) OrElse k < dtCol.Rows.Count, "BorderRight", "BorderRightSilver") & " " & IIf(intReportLevel < 3, "questext2", "NinePX") & " Bold'>" & "" & IIf(dblTimeRejected = 0, "&nbsp;", strAnchor & Microsoft.VisualBasic.Format(dblTimeRejected, "##,##0;(##,###)")) & "</a></td>")
                            End If

                            If bColumns(3) Then
                                strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^3", True)
                                MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTop " & IIf(k < dtCol.Rows.Count, "BorderRight", "BorderRightSilver") & " " & IIf(intReportLevel < 3, "questext2", "NinePX") & " Bold'>" & "" & IIf(dblPass = 0, "&nbsp;", strAnchor & Microsoft.VisualBasic.Format(dblPass, "##,##0;(##,###)")) & "</a></td>")
                            End If
                        Next
                        MISReportFx.PutValue(intMode, "</tr>")
                    End If
                    intT2Count += 1
                    ' -------------------------------------------------------------------------
                End While       ' Detail Loop

                '' ---- Print Group 2 Footer - Totals --------------------------------------
                If Trim(strGroupName2) <> "" AndAlso intT2Count > 1 Then
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2)
                    strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^0", intReportLevel > 2)

                    MISReportFx.PutValue(intMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                    MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(intMode, "<td width='36%' colspan = '2' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & "Sub Total for " & Trim(strGroupName2) & "</a>&nbsp;</td>")

                    ' Print Column Value
                    dblHTTotalNo = 0 : dblHTRejected = 0 : dblHTTimeRejected = 0 : dblHTPass = 0 : dblHTSubAppCount = 0
                    For k = 0 To dtCol.Rows.Count
                        dblTotalNo = 0 : dblRejected = 0 : dblTimeRejected = 0 : dblPass = 0 : dblSubAppCount = 0
                        strAnchorFilter = ""
                        If k < dtCol.Rows.Count Then
                            dblTotalNo = Val(dblT2TotalNo(k))
                            dblRejected = Val(dblT2Rejected(k))
                            dblTimeRejected = Val(dblT2TimeRejected(k))
                            dblPass = Val(dblT2Pass(k))
                            dblSubAppCount = Val(dblT2SubAppCount(k))

                            dblHTTotalNo += dblTotalNo : dblHTRejected += dblRejected : dblHTTimeRejected += dblTimeRejected : dblHTPass += dblPass : dblHTSubAppCount += dblSubAppCount
                            If Trim(dtCol.Rows(k).Item("ColumnName1")) = "" Then Continue For
                            strAnchorFilter = "|" & strXValueSelIdx(3) & "~" & Trim(dtCol.Rows(k).Item("ColumnID1")) & "~" & Trim(dtCol.Rows(k).Item("ColumnName1"))
                        Else
                            dblTotalNo = dblHTTotalNo : dblRejected = dblHTRejected : dblTimeRejected = dblHTTimeRejected : dblPass = dblHTPass : dblSubAppCount = dblHTSubAppCount
                        End If

                        strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & strAnchorFilter)
                        strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^0", True)
                        MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTop " & IIf(bColumns(0) OrElse bColumns(1) OrElse bColumns(2) OrElse bColumns(3) OrElse k < dtCol.Rows.Count, "BorderRight", "BorderRightSilver") & " questions Bold'>" & "" & IIf(dblTotalNo = 0, "&nbsp;", strAnchor & Microsoft.VisualBasic.Format(dblTotalNo, "##,##0;(##,###)")) & "</a></td>")

                        If bColumns(0) Then
                            strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^2", True)
                            MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTop " & IIf(bColumns(1) OrElse bColumns(2) OrElse bColumns(3) OrElse k < dtCol.Rows.Count, "BorderRight", "BorderRightSilver") & " questions Bold'>" & "" & IIf(dblSubAppCount = 0, "&nbsp;", strAnchor & Microsoft.VisualBasic.Format(dblSubAppCount, "##,##0;(##,###)")) & "</a></td>")
                        End If

                        If bColumns(1) Then
                            strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^1", True)
                            MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTop " & IIf(bColumns(2) OrElse bColumns(3) OrElse k < dtCol.Rows.Count, "BorderRight", "BorderRightSilver") & " questions Bold'>" & "" & IIf(dblRejected = 0, "&nbsp;", strAnchor & Microsoft.VisualBasic.Format(dblRejected, "##,##0;(##,###)")) & "</a></td>")
                        End If

                        If bColumns(2) Then
                            strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^1", True)
                            MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTop " & IIf(bColumns(3) OrElse k < dtCol.Rows.Count, "BorderRight", "BorderRightSilver") & " questions Bold'>" & "" & IIf(dblTimeRejected = 0, "&nbsp;", strAnchor & Microsoft.VisualBasic.Format(dblTimeRejected, "##,##0;(##,###)")) & "</a></td>")
                        End If

                        If bColumns(3) Then
                            strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^3", True)
                            MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTop " & IIf(k < dtCol.Rows.Count, "BorderRight", "BorderRightSilver") & " questions Bold'>" & "" & IIf(dblPass = 0, "&nbsp;", strAnchor & Microsoft.VisualBasic.Format(dblPass, "##,##0;(##,###)")) & "</a></td>")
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
                strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^0", intReportLevel > 2)

                MISReportFx.PutValue(intMode, "<tr class='yellow'>")
                MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                MISReportFx.PutValue(intMode, "<td colspan='3' width='38%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & "Total for " & Trim(strGroupName1) & "</a>&nbsp;</td>")

                ' Print Column Value
                dblHTTotalNo = 0 : dblHTRejected = 0 : dblHTTimeRejected = 0 : dblHTPass = 0 : dblHTSubAppCount = 0
                For k = 0 To dtCol.Rows.Count
                    dblTotalNo = 0 : dblRejected = 0 : dblTimeRejected = 0 : dblPass = 0 : dblSubAppCount = 0
                    strAnchorFilter = ""
                    If k < dtCol.Rows.Count Then
                        dblTotalNo = Val(dblT1TotalNo(k))
                        dblRejected = Val(dblT1Rejected(k))
                        dblTimeRejected = Val(dblT1TimeRejected(k))
                        dblPass = Val(dblT1Pass(k))
                        dblSubAppCount = Val(dblT1SubAppCount(k))

                        dblHTTotalNo += dblTotalNo : dblHTRejected += dblRejected : dblHTTimeRejected += dblTimeRejected : dblHTPass += dblPass : dblHTSubAppCount += dblSubAppCount
                        If Trim(dtCol.Rows(k).Item("ColumnName1")) = "" Then Continue For
                        strAnchorFilter = "|" & strXValueSelIdx(3) & "~" & Trim(dtCol.Rows(k).Item("ColumnID1")) & "~" & Trim(dtCol.Rows(k).Item("ColumnName1"))
                    Else
                        dblTotalNo = dblHTTotalNo : dblRejected = dblHTRejected : dblTimeRejected = dblHTTimeRejected : dblPass = dblHTPass : dblSubAppCount = dblHTSubAppCount
                    End If

                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & strAnchorFilter)
                    strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^0", True)
                    MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTop " & IIf(bColumns(0) OrElse bColumns(1) OrElse bColumns(2) OrElse bColumns(3) OrElse k < dtCol.Rows.Count, "BorderRight", "BorderRightSilver") & " questions Bold'>" & "" & IIf(dblTotalNo = 0, "&nbsp;", strAnchor & Microsoft.VisualBasic.Format(dblTotalNo, "##,##0;(##,###)")) & "</a></td>")

                    If bColumns(0) Then
                        strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^2", True)
                        MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTop " & IIf(bColumns(1) OrElse bColumns(2) OrElse bColumns(3) OrElse k < dtCol.Rows.Count, "BorderRight", "BorderRightSilver") & " questions Bold'>" & "" & IIf(dblSubAppCount = 0, "&nbsp;", strAnchor & Microsoft.VisualBasic.Format(dblSubAppCount, "##,##0;(##,###)")) & "</a></td>")
                    End If

                    If bColumns(1) Then
                        strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^1", True)
                        MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTop " & IIf(bColumns(2) OrElse bColumns(2) OrElse k < dtCol.Rows.Count, "BorderRight", "BorderRightSilver") & " questions Bold'>" & "" & IIf(dblRejected = 0, "&nbsp;", strAnchor & Microsoft.VisualBasic.Format(dblRejected, "##,##0;(##,###)")) & "</a></td>")
                    End If

                    If bColumns(2) Then
                        strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^1", True)
                        MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTop " & IIf(bColumns(3) OrElse k < dtCol.Rows.Count, "BorderRight", "BorderRightSilver") & " questions Bold'>" & "" & IIf(dblTimeRejected = 0, "&nbsp;", strAnchor & Microsoft.VisualBasic.Format(dblTimeRejected, "##,##0;(##,###)")) & "</a></td>")
                    End If

                    If bColumns(3) Then
                        strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^3", True)
                        MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTop " & IIf(k < dtCol.Rows.Count, "BorderRight", "BorderRightSilver") & " questions Bold'>" & "" & IIf(dblPass = 0, "&nbsp;", strAnchor & Microsoft.VisualBasic.Format(dblPass, "##,##0;(##,###)")) & "</a></td>")
                    End If
                Next
                MISReportFx.PutValue(intMode, "</tr>")
            End If
            ' -------------------------------------------------------------------------
        End While       ' Group Loop

        ' ---- Print Summary - Grand Totals ---------------------------------------
        strGroupString = ""
        strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^0", intReportLevel > 2)
        MISReportFx.PutValue(intMode, "<tr class='silver'>")
        MISReportFx.PutValue(intMode, "<td colspan='4' width='40%' align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & strAnchor & "Grand Total</a>&nbsp;</td>")

        ' Print Column Value
        dblHTTotalNo = 0 : dblHTRejected = 0 : dblHTTimeRejected = 0 : dblHTPass = 0 : dblHTSubAppCount = 0
        For k = 0 To dtCol.Rows.Count
            dblTotalNo = 0 : dblRejected = 0 : dblTimeRejected = 0 : dblPass = 0 : dblSubAppCount = 0
            strAnchorFilter = ""
            If k < dtCol.Rows.Count Then
                dblTotalNo = Val(dblGTotalNo(k))
                dblRejected = Val(dblGRejected(k))
                dblTimeRejected = Val(dblGTimeRejected(k))
                dblPass = Val(dblGPass(k))
                dblSubAppCount = Val(dblGSubAppCount(k))

                dblHTTotalNo += dblTotalNo : dblHTRejected += dblRejected : dblHTTimeRejected += dblTimeRejected : dblHTPass += dblPass : dblHTSubAppCount += dblSubAppCount
                If Trim(dtCol.Rows(k).Item("ColumnName1")) = "" Then Continue For
                strAnchorFilter = strXValueSelIdx(3) & "~" & Trim(dtCol.Rows(k).Item("ColumnID1")) & "~" & Trim(dtCol.Rows(k).Item("ColumnName1"))
            Else
                dblTotalNo = dblHTTotalNo : dblRejected = dblHTRejected : dblTimeRejected = dblHTTimeRejected : dblPass = dblHTPass : dblSubAppCount = dblHTSubAppCount
            End If

            strGroupString = MISReportFx.GetGroupString(strAnchorFilter)
            strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^0", True)
            MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTopSilver BorderBottomSilver " & IIf(bColumns(0) OrElse bColumns(1) OrElse bColumns(2) OrElse bColumns(3) OrElse k < dtCol.Rows.Count, "BorderRightWhite", "BorderRightSilver") & " questions Bold'>" & "" & IIf(dblTotalNo = 0, "&nbsp;", strAnchor & Microsoft.VisualBasic.Format(dblTotalNo, "##,##0;(##,###)")) & "</a></td>")

            If bColumns(0) Then
                strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^2", True)
                MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTopSilver BorderBottomSilver " & IIf(bColumns(1) OrElse bColumns(2) OrElse bColumns(3) OrElse k < dtCol.Rows.Count, "BorderRightWhite", "BorderRightSilver") & " questions Bold'>" & "" & IIf(dblSubAppCount = 0, "&nbsp;", strAnchor & Microsoft.VisualBasic.Format(dblSubAppCount, "##,##0;(##,###)")) & "</a></td>")
            End If

            If bColumns(1) Then
                strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^1", True)
                MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTopSilver BorderBottomSilver " & IIf(bColumns(2) OrElse bColumns(3) OrElse k < dtCol.Rows.Count, "BorderRightWhite", "BorderRightSilver") & " questions Bold'>" & "" & IIf(dblRejected = 0, "&nbsp;", strAnchor & Microsoft.VisualBasic.Format(dblRejected, "##,##0;(##,###)")) & "</a></td>")
            End If

            If bColumns(2) Then
                strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^1", True)
                MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTopSilver BorderBottomSilver " & IIf(bColumns(3) OrElse k < dtCol.Rows.Count, "BorderRightWhite", "BorderRightSilver") & " questions Bold'>" & "" & IIf(dblTimeRejected = 0, "&nbsp;", strAnchor & Microsoft.VisualBasic.Format(dblTimeRejected, "##,##0;(##,###)")) & "</a></td>")
            End If

            If bColumns(3) Then
                strAnchor = GetAnchorString(strGroupString, iActivityStatus & "^0^0^3", True)
                MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='BorderTopSilver BorderBottomSilver " & IIf(k < dtCol.Rows.Count, "BorderRightWhite", "BorderRightSilver") & " questions Bold'>" & "" & IIf(dblPass = 0, "&nbsp;", strAnchor & Microsoft.VisualBasic.Format(dblPass, "##,##0;(##,###)")) & "</a></td>")
            End If
        Next
        MISReportFx.PutValue(intMode, "</tr>")
        ' -------------------------------------------------------------------------
        MISReportFx.PutValue(intMode, "</table><br /><br /><br />")
    End Sub

    Public Sub FormatReportColumn(ByVal intMode As Integer)
        Dim strRow1, strRow2, strColumnHeading As String
        Dim intCol, i As Integer

        intCol = 1 + IIf(bColumns(0), 1, 0) + IIf(bColumns(1), 1, 0) + IIf(bColumns(2), 1, 0) + IIf(bColumns(3), 1, 0)
        intTotalColumn = 4 + (dtCol.Rows.Count * intCol) + intCol

        strColumnHeading = ""
        If Trim(strXCaption(0)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(2))
        strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & "Activity"
        strCountType = IIf(Val(arrParamString(27)) > 1, "Item", IIf(Val(arrParamString(27)) > 0, "Order Line", "PO"))

        MISReportFx.PutValue(intMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")

        ' -- Print Period ---------------------------------------------------------
        strValue = "For the Period From " & dtDate1.ToString("dd-MMM-yyyy") & " Till " & dtDate2.ToString("dd-MMM-yyyy")
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td colspan='" & intTotalColumn & "' align='left' valign='middle' class='questext2 Bold'>&nbsp;" & Trim(strValue) & "</td>")
        MISReportFx.PutValue(intMode, "</tr>")
        ' -------------------------------------------------------------------------

        ' ---- Print Particulars Column -------------------------------------------
        strRow1 = "<tr>" & vbNewLine _
            & "<td nowrap colspan='4' rowspan='" & IIf(intCol > 1, 2, 1) & "' width='25%' align='center' valign='middle' class='silver BorderLeftSilver BorderTopSilver BorderRightWhite questext2 Bold'>" & vbNewLine _
            & "<big>" & strColumnHeading & "</big></td>" & vbNewLine
        strRow2 = "<tr>" & vbNewLine
        ' -------------------------------------------------------------------------

        ' ---- Print Dynamic Columns ----------------------------------------------
        For i = 0 To dtCol.Rows.Count
            If i < dtCol.Rows.Count Then
                strValue = Trim(dtCol.Rows(i).Item("ColumnName1"))
            Else
                strValue = "Total"
            End If

            If Trim(strValue) = "" Then Continue For
            strRow1 &= "<td nowrap colspan='" & intCol & "' width='" & intCol & "%' align='center' valign='middle' class='silver BorderTopSilver " & IIf(i < dtCol.Rows.Count, "BorderRightWhite", "BorderRightSilver") & " questext2 Bold'>" & strValue & "</td>" & vbNewLine

            strRow2 &= "<td nowrap width='1%' align='center' valign='middle' class='silver BorderTopSilver " & IIf(bColumns(0) OrElse bColumns(1) OrElse bColumns(2) OrElse bColumns(3) OrElse i < dtCol.Rows.Count, "BorderRightWhite", "BorderRightSilver") & " questext2 Bold'>No of <br/>" & strCountType & IIf(i < dtCol.Rows.Count, "", " + Activity") & "</td>" & vbNewLine
            If bColumns(0) Then strRow2 &= "<td nowrap width='1%' align='center' valign='middle' class='silver BorderTopSilver " & IIf(bColumns(1) OrElse bColumns(2) OrElse bColumns(3) OrElse i < dtCol.Rows.Count, "BorderRightWhite", "BorderRightSilver") & " questext2 Bold'>No. of<br/>" & strCountType & IIf(i < dtCol.Rows.Count, "", " + Activity") & "<br/>Submitted</td>" & vbNewLine
            If bColumns(1) Then strRow2 &= "<td nowrap width='1%' align='center' valign='middle' class='silver BorderTopSilver " & IIf(bColumns(2) OrElse bColumns(3) OrElse i < dtCol.Rows.Count, "BorderRightWhite", "BorderRightSilver") & " questext2 Bold'>" & strCountType & IIf(i < dtCol.Rows.Count, "", " + Activity") & "<br/>Rejected</td>" & vbNewLine
            If bColumns(2) Then strRow2 &= "<td nowrap width='1%' align='center' valign='middle' class='silver BorderTopSilver " & IIf(bColumns(3) OrElse i < dtCol.Rows.Count, "BorderRightWhite", "BorderRightSilver") & " questext2 Bold'>No Of Time<br/>Rejected</td>" & vbNewLine
            If bColumns(3) Then strRow2 &= "<td nowrap width='1%' align='center' valign='middle' class='silver BorderTopSilver " & IIf(i < dtCol.Rows.Count, "BorderRightWhite", "BorderRightSilver") & " questext2 Bold'>Pass<br/>Count</td>" & vbNewLine
        Next
        ' -------------------------------------------------------------------------

        strRow1 &= "</tr>" & vbNewLine
        strRow2 &= "</tr>" & vbNewLine

        MISReportFx.PutValue(intMode, strRow1)
        If intCol > 1 Then MISReportFx.PutValue(intMode, strRow2)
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
        If blnDetail Then strReplaceValue &= "0~217|23~0|27~0|33~|34~|35~|58~" & Trim(strSlabValue) & "|80~"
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
    Private Function GeneratePORejectionCountQuery() As String
        Dim strQry, strWhere, strView1, strView2 As String
        strWhere = ""
        ' =================== Where Clause ========================================================================
        ' -- Period -------------------------------------------------------
        strValue = ""
        Select Case Val(arrParamString(24))
            Case 1              ' Receiving Period
                strValue = "POHdr.ReciptDate"
            Case 2              ' Buyer PO Date
                strValue = "POHdr.BuyerPODt"
            Case 11             ' Delivery Date
                strValue = "POItemHdr.DeliveryDt"
            Case 12             ' Confirmed for
                strValue = "POItemHdr.ConfirmDelDt"
            Case 13             ' Ex-Factory
                strValue = "POItemHdr.ExFactory"
            Case 14             ' Ext. Delivery Date
                strValue = "POItemHdr.ExtendedDt"
            Case 15             ' Latest Delivery Date
                If blnShowCommercialInfo Then
                    strValue = "ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)"
                Else
                    strValue = "ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt))"
                End If
            Case 17             ' ETD
                If blnShowCommercialInfo Then
                    strValue = "ISNULL(POItemHdr.ETD,ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt))"
                Else
                    strValue = "ISNULL(POItemHdr.ETD,ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt)))"
                End If
            Case 18             ' Shipment Target Date
                strValue = "ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt)"
                'Case 30             ' Activity due for
                '    strVal1 = "POTnA.EstimatedDt"

            Case Else       ' ALL
                ' DO Nothing
        End Select
        If Trim(strValue) <> "" Then
            strWhere &= " And " & Trim(strValue) & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                " And DateAdd(d, -1, " & Trim(strValue) & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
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
        If iActivityStatus > 0 Then strWhere &= " And POTnA.ActualDt IS " & IIf(iActivityStatus < 2, " NOT ", " ") & " NULL"
        ' -----------------------------------------------------------------
        ' =========================================================================================================

        ' =================== Build View's ========================================================================
        strView1 = " SELECT DISTINCT " & _
            " " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, " & _
            " " & IIf(Trim(strXValueIDs(3)) = "", "''", Trim(strXValueIDs(3))) & " As ColumnID1, " & _
            " " & IIf(Trim(strXValue(3)) = "", "''", Trim(strXValue(3))) & " As ColumnName1, " & _
            " POTnA.ActivityID As GroupID4, ISNULL(gdAct.MainDescr,'') As GroupName4, ISNULL(gmSq.SeqNo, 99999) As GroupSeq4, " & _
            " " & IIf(Val(arrParamString(27)) > 1, "POItemDtl.ItemID", IIf(Val(arrParamString(27)) > 0, "POItemDtl.pRowID", "POHdr.pRowID")) & " AS CountID, " & _
            " POTnA.ActualDt, POTnA.StartActualDt " & _
            " FROM POTnA " & _
            " INNER JOIN GenMst gdAct on gdAct.pGenRowID = POTnA.ActivityID " & _
            " INNER JOIN POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
            " INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
            " INNER JOIN POHdr on POHdr.pRowID = POItemHdr.POID " & _
            " INNER JOIN GenMst gdSeason on gdSeason.pGenRowID = POHdr.SeasonID " & _
            " INNER JOIN SubTeamHeader sh on sh.pRowID = POHdr.MRTeam " & _
            " INNER JOIN TeamHdr th on th.pRowID = POHdr.TeamID  " & _
            " LEFT JOIN (SELECT d.ActivityID, MAX(d.SeqNo) As SeqNo " & _
            "               FROM TnAInspecRoute d " & _
            "               INNER JOIN TnAMasterRoute h on h.pRowID = d.TnAHdrID " & _
            "               WHERE h.ActivityCalendarType = 0 AND d.ActivityID is not null " & _
            "               GROUP BY d.ActivityID" & _
            "           ) gmSq on gmSq.ActivityID = POTnA.ActivityID " & _
            " " & strJoinON & " " & _
            " WHERE gdAct.numVal3 = 2 " & _
            "       " & strWhere & " " & strAddOnWhere & " "

        strView1 = " SELECT v1.GroupID1, v1.GroupName1, v1.GroupID2, v1.GroupName2, v1.GroupID3, v1.GroupName3, v1.GroupID4, v1.GroupSeq4, v1.GroupName4, v1.ColumnID1, v1.ColumnName1, v1.CountID, " & _
           " MAX(CASE WHEN v1.ActualDt IS NOT NULL THEN 1 ELSE 0 END) As PassCount, MAX(CASE WHEN v1.StartActualDt IS NOT NULL THEN 1 ELSE 0 END) As SubAppCount " & _
           " FROM (" & strView1 & ") v1 " & _
           " GROUP BY v1.GroupID1, v1.GroupName1, v1.GroupID2, v1.GroupName2, v1.GroupID3, v1.GroupName3, v1.GroupID4, v1.GroupSeq4, v1.GroupName4, v1.ColumnID1, v1.ColumnName1, v1.CountID "

        strView2 = " SELECT DISTINCT " & _
            " " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValueIDs(3)) = "", "''", Trim(strXValueIDs(3))) & " As ColumnID1, " & _
            " POTnA.ActivityID As GroupID4, " & _
            " " & IIf(Val(arrParamString(27)) > 1, "POItemDtl.ItemID", IIf(Val(arrParamString(27)) > 0, "POItemDtl.pRowID", "POHdr.pRowID")) & " AS CountID, " & _
            " dbo.CDate(TnARev.recDt) As RejectDt " & _
            " FROM POTnA " & _
            " INNER JOIN GenMst gdAct on gdAct.pGenRowID = POTnA.ActivityID " & _
            " INNER JOIN POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
            " INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
            " INNER JOIN POHdr on POHdr.pRowID = POItemHdr.POID " & _
            " INNER JOIN POTnATargetRevision TnARev on TnARev.POTnAID = POTnA.pRowID " & _
            " INNER JOIN GenMst gdSeason on gdSeason.pGenRowID = POHdr.SeasonID " & _
            " INNER JOIN SubTeamHeader sh on sh.pRowID = POHdr.MRTeam " & _
            " INNER JOIN TeamHdr th on th.pRowID = POHdr.TeamID  " & _
            " " & strJoinON & " " & _
            " WHERE gdAct.numVal3 = 2 AND TnARev.recStatus > 0 " & _
            "        " & strWhere & " " & strAddOnWhere & " "

        strView2 = " SELECT v2.GroupID1, v2.GroupID2, v2.GroupID3, v2.GroupID4, v2.ColumnID1, v2.CountID, " & _
           " Count(*) As RejectCount" & _
           " FROM (" & strView2 & ") v2 " & _
           " GROUP BY v2.GroupID1, v2.GroupID2, v2.GroupID3, v2.GroupID4, v2.ColumnID1, v2.CountID"
        ' =========================================================================================================

        ' =================== Compress Data =======================================================================
        strQry = " SELECT v3.GroupID1, v3.GroupName1, v3.GroupID2, v3.GroupName2, v3.GroupID3, v3.GroupName3, v3.GroupID4, v3.GroupSeq4, v3.GroupName4, v3.ColumnID1, v3.ColumnName1," & _
           " COUNT(*) As TotalNo, SUM(v3.PassCount) As PassCount, " & _
           " (SUM(v3.SubAppCount) + SUM(CASE WHEN ISNULL(v4.GroupID4,'') <> '' THEN 1 ELSE 0 END)) As SubAppCount, " & _
           " SUM(CASE WHEN ISNULL(v4.GroupID4,'') <> '' THEN 1 ELSE 0 END) As RejectionCount, ISNULL(Sum(v4.RejectCount),0) As TimeRejectionCount " & _
           " FROM (" & strView1 & ") v3 " & _
           " LEFT JOIN (" & strView2 & ") v4 on v3.GroupID1 = v4.GroupID1 AND v3.GroupID2 = v4.GroupID2  AND v3.GroupID3 = v4.GroupID3 AND v3.GroupID4 = v4.GroupID4 AND v3.ColumnID1 = v4.ColumnID1 AND v3.CountID = v4.CountID " & _
           " GROUP BY v3.GroupID1, v3.GroupName1, v3.GroupID2, v3.GroupName2, v3.GroupID3, v3.GroupName3, v3.GroupID4, v3.GroupSeq4, v3.GroupName4, v3.ColumnID1, v3.ColumnName1" & _
           " ORDER BY v3.GroupName1, v3.GroupName2, v3.GroupName3, v3.GroupSeq4, v3.GroupName4, v3.ColumnName1 "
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
        strValue = "POItemDtl.ItemID IN (SELECT itm.pRowID FROM ItemMst itm WHERE itm.pRowID = POItemDtl.ItemID ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.TnAID", Trim(arrParamString(104)), strValue)
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ComposID", Trim(arrParamString(105)), strValue)
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.QCatgID", Trim(arrParamString(106)), strValue)
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ThemeID", Trim(arrParamString(113)), strValue)
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ISNULL(POItemHdr.SizeGroupID, itm.SizeGroupID)", Trim(arrParamString(114)), strValue)

        ' Responsibility
        strValue = "POTnA.SubTeamID IN (SELECT res.pRowID FROM SubTeamHeader res WHERE res.pRowID = POTnA.SubTeamID ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("res.HeadUserID", Trim(arrParamString(115)), strValue)

        ' Season + Part
        strValue = "POHdr.pRowID in (SELECT PO1.pRowID FROM POHdr PO1 " & _
                " INNER JOIN POItemHdr Hdr1 ON Hdr1.POID = PO1.pRowID " & _
                " INNER JOIN POItemDtl Dtl1 ON Dtl1.POItemHdrID = Hdr1.pRowID " & _
                " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                " Where PO1.pRowID = POHdr.pRowID  ##WHERE## )"
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ISNULL(PO1.SeasonID, itm.SeasonID) + ')SI(' + ISNULL(itm.IntroCode2,'')", Trim(arrParamString(116)), strValue)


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

        ' -- Work on XValue 4 ----------------------------------------------
        colXValue = MISReportFx.GetXValue(Val(strXValueIdx(3)), 0, 0, 3)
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
#End Region

#Region " GENERATE GRAPH "
    Dim iColIndex, iRowIndex, iStyleIndex, iColCount, iCol, iRow, iAccepted, iRejected, iSubmitted, iInspection, iGroupCount As Integer
    Dim strSheetName, strType, strPercentage, arrValue(), strTitle, strColumnName As String

    Private Sub GenareteGraph()
        If (Not MISReportFx.blnHasGraph) OrElse MISReportFx.OpenMode <> 11 Then Exit Sub
        openXmlCommon = New OpenXMLCommon(MISReportFx.CommonFxn)

        iColIndex = 1 : iRowIndex = 1 : iStyleIndex = ExcelStyle.StyleIndex.Default
        strValue = ""
        iCol = 0
        ' ------------------ CREATE EXCEL FILE ------------------------------
        strSheetName = "Sheet1"
        openXmlCommon.CreateExcelFile(MISReportFx.ReportFilePath & MISReportFx.ReportFileName, strSheetName)
        openXmlCommon.ActivateExcelFile()
        xlsDoc = openXmlCommon.SpreadSheet
        If IsNothing(xlsDoc) Then Exit Sub
        ' -------------------------------------------------------------------
        strValue = "" : strType = "" : strTitle = ""

        If Val(arrParamString(62)) > 0 Then iColCount += 1 : strValue &= IIf(String.IsNullOrEmpty(strValue), "", "|") & "Rejected"
        If Val(arrParamString(64)) > 0 Then iColCount += 1 : strValue &= IIf(String.IsNullOrEmpty(strValue), "", "|") & "Pass"
        arrInclude = Split(strValue, "|")

        Select Case Val(arrParamString(24))
            Case 1              ' Receiving Period
                strTitle = "Receiving Period"
            Case 2              ' Buyer PO Date
                strTitle = Trim(MISReportFx.CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~16"))
            Case 11             ' Delivery Date
                strTitle = Trim(MISReportFx.CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~21"))
            Case 12             ' Confirmed for
                strTitle = Trim(MISReportFx.CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~22"))
            Case 13             ' Ex-Factory
                strTitle = Trim(MISReportFx.CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~24"))
            Case 14             ' Ext. Delivery Date
                strTitle = "Extended " & Trim(MISReportFx.CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~21"))
            Case 15             ' Latest Delivery Date
                strTitle = "Latest " & Trim(MISReportFx.CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~21"))
            Case 17             ' ETD
                strTitle = Trim(MISReportFx.CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~25"))
            Case 18             ' Shipment Target Date
                strTitle = Trim(MISReportFx.CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~23"))
            Case Else       ' ALL
                ' DO Nothing
        End Select
        strTitle = strTitle & " From " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " To " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat)

        For intRow = 0 To dtTemp.Rows.Count - 1

            iStyleIndex = ExcelStyle.StyleIndex.Bold
            iColIndex = 1

            strValue = Trim(dtTemp.Rows(intRow).Item("GroupName1"))
            If strValue <> "" Then
                iGroupCount += 1
                openXmlCommon.CreateCell(strSheetName, strValue, iColIndex, iRowIndex, , , iStyleIndex, , , , , , , True)
                iRowIndex += 1
            End If

            strValue = Trim(dtTemp.Rows(intRow).Item("GroupName2"))
            If strValue <> "" Then
                iGroupCount += 1
                openXmlCommon.CreateCell(strSheetName, strValue, iColIndex, iRowIndex, , , iStyleIndex, , , , , , , True)
                iRowIndex += 1
            End If

            strValue = Trim(dtTemp.Rows(intRow).Item("GroupName3"))
            If strValue <> "" Then
                iGroupCount += 1
                openXmlCommon.CreateCell(strSheetName, strValue, iColIndex, iRowIndex, , , iStyleIndex, , , , , , , True)
                iRowIndex += 1
            End If

            strValue = Trim(dtTemp.Rows(intRow).Item("GroupName4"))
            If strValue <> "" Then
                iGroupCount += 1
                openXmlCommon.CreateCell(strSheetName, strValue, iColIndex, iRowIndex, , , iStyleIndex, , , , , , , True)
                iRowIndex += 1
            End If

            strValue = Trim(dtTemp.Rows(intRow).Item("ColumnName1"))
            If strValue <> "" Then
                iGroupCount += 1
                openXmlCommon.CreateCell(strSheetName, strValue, iColIndex, iRowIndex, , , iStyleIndex, , , , , , , True)
                iRowIndex += 1
            End If

            If strTitle <> "" Then
                iGroupCount += 1
                openXmlCommon.CreateCell(strSheetName, Replace(strTitle, "'", ""), iColIndex, iRowIndex, , , iStyleIndex, , , , , , , True)
                iRowIndex += 1
            End If

            If intRow = 0 Then AddDrawingPart(strSheetName)

            iStyleIndex = openXmlCommon.GenerateBorderStyleByStyleID(iStyleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)

            openXmlCommon.CreateCell(strSheetName, "S. No.", iColIndex, iRowIndex, , , iStyleIndex, , , , , , , True) : iColIndex += 1

            strValue = ""
            If Val(arrParamString(61)) > 0 Then
                openXmlCommon.CreateCell(strSheetName, "No. Of Sample submitted", iColIndex, iRowIndex, 25, , iStyleIndex, , , , , , , True) : iColIndex += 1
                iSubmitted = Val(dtTemp.Rows(intRow).Item("TotalNo"))
            End If

            If Val(arrParamString(64)) > 0 Then
                openXmlCommon.CreateCell(strSheetName, "Pass", iColIndex, iRowIndex, , , iStyleIndex, , , , , , , True) : iColIndex += 1
                openXmlCommon.CreateCell(strSheetName, "Pass %", iColIndex, iRowIndex, , , iStyleIndex, , , , , , , True) : iColIndex += 1
                iAccepted = Val(dtTemp.Rows(intRow).Item("PassCount"))
                strValue &= iAccepted
            End If

            If Val(arrParamString(62)) > 0 Then
                openXmlCommon.CreateCell(strSheetName, "Rejected", iColIndex, iRowIndex, , , iStyleIndex, , , , , , , True) : iColIndex += 1
                openXmlCommon.CreateCell(strSheetName, "Rejected %", iColIndex, iRowIndex, , , iStyleIndex, , , , , , , True) : iColIndex += 1
                iRejected = Val(dtTemp.Rows(intRow).Item("RejectionCount"))
                strValue &= IIf(String.IsNullOrEmpty(strValue), "", "|") & iRejected
            End If

            arrValue = Split(strValue, "|")

            iColIndex = 1 : iRowIndex += 1
            iStyleIndex = openXmlCommon.GenerateFontStyleByStyleID(iStyleIndex)

            iInspection = iSubmitted

            If iSubmitted > 0 Then
                strValue = iSubmitted
                strType = "N"
            Else
                strValue = ""
                strType = ""
            End If

            openXmlCommon.CreateCell(strSheetName, "1.", iColIndex, iRowIndex, , , iStyleIndex, , , , , , , True) : iColIndex += 1
            openXmlCommon.CreateCell(strSheetName, strValue, iColIndex, iRowIndex, , strType, iStyleIndex, , , , , , , True) : iColIndex += 1

            iStyleIndex = ExcelStyle.StyleIndex.Numeric0
            iStyleIndex = openXmlCommon.GenerateBorderStyleByStyleID(iStyleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)

            If Val(arrParamString(64)) > 0 Then
                If iAccepted > 0 Then
                    strValue = iAccepted
                    strType = "N"
                Else
                    strValue = ""
                    strType = ""
                End If

                openXmlCommon.CreateCell(strSheetName, strValue, iColIndex, iRowIndex, , strType, iStyleIndex, , , , , , , True) : iColIndex += 1

                If ((iAccepted / iInspection) * 100) > 0 Then
                    iStyleIndex = ExcelStyle.StyleIndex.Percentage
                    strPercentage = (iAccepted / iInspection) '* 100 & " %"
                    strType = "N"
                Else
                    iStyleIndex = ExcelStyle.StyleIndex.Default
                    strPercentage = ""
                    strType = ""
                End If

                iStyleIndex = openXmlCommon.GenerateBorderStyleByStyleID(iStyleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)
                openXmlCommon.CreateCell(strSheetName, strPercentage, iColIndex, iRowIndex, , strType, iStyleIndex, , , , , , , True) : iColIndex += 1
            End If

            iStyleIndex = ExcelStyle.StyleIndex.Numeric0
            iStyleIndex = openXmlCommon.GenerateBorderStyleByStyleID(iStyleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)

            If Val(arrParamString(62)) > 0 Then
                If iRejected > 0 Then
                    strValue = iRejected
                    strType = "N"
                Else
                    strValue = ""
                    strType = ""
                End If
                openXmlCommon.CreateCell(strSheetName, strValue, iColIndex, iRowIndex, , strType, iStyleIndex, , , , , , , True) : iColIndex += 1
                If ((iRejected / iInspection) * 100) > 0 Then
                    iStyleIndex = ExcelStyle.StyleIndex.Percentage
                    strPercentage = (iRejected / iInspection) '* 100 & " %"
                    strType = "N"
                Else
                    iStyleIndex = ExcelStyle.StyleIndex.Default
                    strPercentage = ""
                    strType = ""
                End If
                iStyleIndex = openXmlCommon.GenerateBorderStyleByStyleID(iStyleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)
                openXmlCommon.CreateCell(strSheetName, strPercentage, iColIndex, iRowIndex, , strType, iStyleIndex, , , , , , , True) : iColIndex += 1

            End If

            AddChartPart(strSheetName, intRow, iRow, MISReportFx.ReportName)
            iRowIndex += 25
            iRow += 26
        Next

        openXmlCommon.CloseExcelFile(strSheetName)
    End Sub

    Private Sub AddDrawingPart(ByVal strSheetName As String)
        Dim worksheetpart As WorksheetPart = openXmlCommon.GetPart(xlsDoc, openXmlCommon.XlsPartType.WorkSheetPart, strSheetName)
        Dim worksheet As Worksheet = openXmlCommon.GetPart(xlsDoc, openXmlCommon.XlsPartType.WorkSheet, strSheetName)
        If IsNothing(worksheetpart) Then Exit Sub
        Dim drawPart As DrawingsPart = worksheetpart.AddNewPart(Of DrawingsPart)("rId2")
        Dim draw As New Drawing With { _
            .Id = "rId2" _
            }

        worksheet.Append(draw)
        GenerateDrawingPartContent(drawPart)

    End Sub

    Private Sub GenerateDrawingPartContent(ByVal drawingsPart1 As DrawingsPart)
        Dim iRow1 As Integer

        Dim worksheetDrawing1 As New Xdr.WorksheetDrawing()
        worksheetDrawing1.AddNamespaceDeclaration("xdr", "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing")
        worksheetDrawing1.AddNamespaceDeclaration("a", "http://schemas.openxmlformats.org/drawingml/2006/main")
        For intRow = 1 To dtTemp.Rows.Count
            Dim twoCellAnchor1 As New Xdr.TwoCellAnchor()

            Dim fromMarker1 As New Xdr.FromMarker()
            Dim columnId1 As New Xdr.ColumnId()
            columnId1.Text = "0"
            Dim columnOffset1 As New Xdr.ColumnOffset()
            columnOffset1.Text = "142875"
            Dim rowId1 As New Xdr.RowId()
            iRow1 += IIf(intRow = 1, iGroupCount + 3, 29 - (3 - iGroupCount))
            rowId1.Text = iRow1
            Dim rowOffset1 As New Xdr.RowOffset()
            rowOffset1.Text = "180975"

            fromMarker1.Append(columnId1)
            fromMarker1.Append(columnOffset1)
            fromMarker1.Append(rowId1)
            fromMarker1.Append(rowOffset1)

            Dim toMarker1 As New Xdr.ToMarker()
            Dim columnId2 As New Xdr.ColumnId()
            columnId2.Text = "6"
            Dim columnOffset2 As New Xdr.ColumnOffset()
            columnOffset2.Text = "180975"
            Dim rowId2 As New Xdr.RowId()
            rowId2.Text = iRow1 + 15
            Dim rowOffset2 As New Xdr.RowOffset()
            rowOffset2.Text = "66675"

            toMarker1.Append(columnId2)
            toMarker1.Append(columnOffset2)
            toMarker1.Append(rowId2)
            toMarker1.Append(rowOffset2)

            Dim graphicFrame1 As New Xdr.GraphicFrame() With { _
              .Macro = "" _
            }

            Dim nonVisualGraphicFrameProperties1 As New Xdr.NonVisualGraphicFrameProperties()
            Dim nonVisualDrawingProperties1 As New Xdr.NonVisualDrawingProperties() With { _
              .Id = intRow, _
              .Name = "Chart " & intRow _
            }
            Dim nonVisualGraphicFrameDrawingProperties1 As New Xdr.NonVisualGraphicFrameDrawingProperties()

            nonVisualGraphicFrameProperties1.Append(nonVisualDrawingProperties1)
            nonVisualGraphicFrameProperties1.Append(nonVisualGraphicFrameDrawingProperties1)

            Dim transform1 As New Xdr.Transform()
            Dim offset1 As New A1.Offset() With { _
              .X = 0L, _
              .Y = 0L _
            }
            Dim extents1 As New A1.Extents() With { _
              .Cx = 0L, _
              .Cy = 0L _
            }

            transform1.Append(offset1)
            transform1.Append(extents1)

            Dim graphic1 As New A1.Graphic()

            Dim graphicData1 As New A1.GraphicData() With { _
              .Uri = "http://schemas.openxmlformats.org/drawingml/2006/chart" _
            }

            Dim chartReference1 As New C.ChartReference() With { _
              .Id = "rId" & intRow _
            }
            chartReference1.AddNamespaceDeclaration("c", "http://schemas.openxmlformats.org/drawingml/2006/chart")
            chartReference1.AddNamespaceDeclaration("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")

            graphicData1.Append(chartReference1)

            graphic1.Append(graphicData1)

            graphicFrame1.Append(nonVisualGraphicFrameProperties1)
            graphicFrame1.Append(transform1)
            graphicFrame1.Append(graphic1)
            Dim clientData1 As New Xdr.ClientData()

            twoCellAnchor1.Append(fromMarker1)
            twoCellAnchor1.Append(toMarker1)
            twoCellAnchor1.Append(graphicFrame1)
            twoCellAnchor1.Append(clientData1)
            worksheetDrawing1.Append(twoCellAnchor1)

        Next
        drawingsPart1.WorksheetDrawing = worksheetDrawing1
    End Sub

    Private Sub AddChartPart(ByVal strSheetName As String, ByVal id As Integer, ByVal rowId As Integer, ByVal strTitle As String)
        Dim worksheetpart As WorksheetPart = openXmlCommon.GetPart(xlsDoc, openXmlCommon.XlsPartType.WorkSheetPart, strSheetName)
        Dim drawPart As DrawingsPart = worksheetpart.GetPartsOfType(Of DrawingsPart)().FirstOrDefault
        Dim chartPart As ChartPart = drawPart.AddNewPart(Of ChartPart)("rId" & (id + 1).ToString)
        GenerateChartPartContent(chartPart, strSheetName, id, rowId, strTitle)

    End Sub

    Private Sub GenerateChartPartContent(ByVal chartPart As ChartPart, ByVal strSheetName As String, ByVal id As Integer, ByVal rowId As Integer, Optional ByVal strTitle As String = "")
        Dim chartSpace As New C.ChartSpace()

        chartSpace.AddNamespaceDeclaration("c", "http://schemas.openxmlformats.org/drawingml/2006/chart")
        chartSpace.AddNamespaceDeclaration("a", "http://schemas.openxmlformats.org/drawingml/2006/main")
        chartSpace.AddNamespaceDeclaration("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")


        Dim alternateContent1 As New AlternateContent()
        alternateContent1.AddNamespaceDeclaration("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006")

        Dim alternateContentChoice1 As New AlternateContentChoice() With { _
          .Requires = "c14" _
        }
        alternateContentChoice1.AddNamespaceDeclaration("c14", "http://schemas.microsoft.com/office/drawing/2007/8/2/chart")
        Dim style1 As New C.Style() With { _
          .Val = 102 _
        }

        alternateContentChoice1.Append(style1)

        Dim alternateContentFallback1 As New AlternateContentFallback()
        Dim style2 As New C.Style() With { _
         .Val = 2 _
        }

        alternateContentFallback1.Append(style2)

        alternateContent1.Append(alternateContentChoice1)
        alternateContent1.Append(alternateContentFallback1)


        Dim editingLanguage As New C.EditingLanguage() With { _
          .Val = "en-US" _
        }

        Dim chart As New C.Chart()

        Dim roundedCorners As New C.RoundedCorners With {.Val = False}

        Dim autoTitleDeleted As New C.AutoTitleDeleted With {.Val = False}
        chart.Append(autoTitleDeleted)

        Dim varyColor As New C.VaryColors With {.Val = True}


        '-------------- ADD TITLE ----------------------
        If Trim(strTitle) <> "" Then
            Dim title1 As New C.Title()

            Dim chartText1 As New C.ChartText()

            Dim richText1 As New C.RichText()
            Dim bodyProperties1 As New A1.BodyProperties()
            Dim listStyle1 As New A1.ListStyle()

            Dim paragraph1 As New A1.Paragraph()

            Dim paragraphProperties1 As New A1.ParagraphProperties()
            Dim defaultRunProperties1 As New A1.DefaultRunProperties()

            paragraphProperties1.Append(defaultRunProperties1)

            Dim run1 As New A1.Run()
            Dim runProperties1 As New A1.RunProperties() With { _
              .Language = "en-US" _
            }
            Dim text1 As New A1.Text()
            text1.Text = strTitle

            run1.Append(runProperties1)
            run1.Append(text1)

            paragraph1.Append(paragraphProperties1)
            paragraph1.Append(run1)

            richText1.Append(bodyProperties1)
            richText1.Append(listStyle1)
            richText1.Append(paragraph1)

            chartText1.Append(richText1)
            title1.Append(chartText1)
            Dim layoutText As New C.Layout()
            Dim overLay As New C.Overlay With {.Val = False}
            title1.Append(layoutText)
            title1.Append(overLay)
            chart.Append(title1)
        End If
        '-----------------------------------------------


        Dim plotArea As New C.PlotArea()
        Dim layout As New C.Layout()

        Dim barChart As New C.BarChart()
        Dim barDirection As New C.BarDirection() With { _
          .Val = C.BarDirectionValues.Column _
        }
        Dim barGrouping As New C.BarGrouping() With { _
          .Val = C.BarGroupingValues.Clustered _
        }

        Dim barChartSeries As New C.BarChartSeries()
        Dim index As New C.Index() With { _
          .Val = 0 _
        }
        Dim order As New C.Order() With { _
          .Val = 0 _
        }

        Dim categoryAxisData As New C.CategoryAxisData()

        Dim stringReference As New C.StringReference()
        Dim formula As New C.Formula()

        formula.Text = GetReference(strSheetName, rowId)

        Dim stringCache As New C.StringCache()

        Dim pointCount As New C.PointCount() With { _
          .Val = arrInclude.Length _
        }
        stringCache.Append(pointCount)

        For intLoop = 0 To arrInclude.Length - 1
            Dim stringPoint1 As New C.StringPoint() With { _
                   .Index = intLoop _
                 }
            Dim numericValue1 As New C.NumericValue()
            numericValue1.Text = arrInclude(intLoop)
            stringPoint1.Append(numericValue1)
            stringCache.Append(stringPoint1)
        Next

        stringReference.Append(formula)
        stringReference.Append(stringCache)

        categoryAxisData.Append(stringReference)

        Dim values2 As New C.Values()

        Dim numberReference2 As New C.NumberReference()
        Dim formula4 As New C.Formula()
        formula4.Text = GetReference(strSheetName, rowId + 1)

        Dim numberingCache2 As New C.NumberingCache()
        Dim formatCode2 As New C.FormatCode()
        formatCode2.Text = "General"

        Dim pointCount4 As New C.PointCount() With { _
          .Val = arrInclude.Length _
        }

        numberingCache2.Append(formatCode2)
        numberingCache2.Append(pointCount4)

        For intLoop = 0 To arrInclude.Length - 1

            Dim numericPoint3 As New C.NumericPoint() With { _
              .Index = intLoop _
            }
            Dim numericValue9 As New C.NumericValue()
            numericValue9.Text = arrValue(intLoop)

            numericPoint3.Append(numericValue9)
            numberingCache2.Append(numericPoint3)

        Next



        numberReference2.Append(formula4)
        numberReference2.Append(numberingCache2)

        values2.Append(numberReference2)

        barChartSeries.Append(index)
        barChartSeries.Append(order)
        barChartSeries.Append(categoryAxisData)
        barChartSeries.Append(values2)
        Dim axisId5 As New C.AxisId() With { _
          .Val = CType(36513280UI, UInt32Value) _
        }
        Dim axisId6 As New C.AxisId() With { _
          .Val = CType(36514816UI, UInt32Value) _
        }

        Dim dataLabels1 As New C.DataLabels()
        Dim showLegendKey1 As New C.ShowLegendKey() With { _
          .Val = False _
        }
        Dim showValue1 As New C.ShowValue() With { _
          .Val = False _
        }
        Dim showCategoryName1 As New C.ShowCategoryName() With { _
          .Val = False _
        }
        Dim showSeriesName1 As New C.ShowSeriesName() With { _
          .Val = False _
        }
        Dim showPercent1 As New C.ShowPercent() With { _
          .Val = False _
        }
        Dim showBubbleSize1 As New C.ShowBubbleSize() With { _
          .Val = False _
        }

        dataLabels1.Append(showLegendKey1)
        dataLabels1.Append(showValue1)
        dataLabels1.Append(showCategoryName1)
        dataLabels1.Append(showSeriesName1)
        dataLabels1.Append(showPercent1)
        dataLabels1.Append(showBubbleSize1)

        barChart.Append(barDirection)
        barChart.Append(barGrouping)
        barChart.Append(varyColor)
        barChart.Append(barChartSeries)
        barChart.Append(dataLabels1)
        barChart.Append(axisId5)
        barChart.Append(axisId6)

        Dim categoryAxis2 As New C.CategoryAxis()
        Dim axisId7 As New C.AxisId() With { _
          .Val = CType(36513280UI, UInt32Value) _
        }

        Dim scaling3 As New C.Scaling()
        Dim orientation3 As New C.Orientation() With { _
          .Val = C.OrientationValues.MinMax _
        }

        scaling3.Append(orientation3)

        Dim del As New C.Delete With {.Val = False}

        Dim axisPosition3 As New C.AxisPosition() With { _
          .Val = C.AxisPositionValues.Bottom _
        }

        Dim majorTickMark1 As New C.MajorTickMark With {.Val = C.TickMarkValues.Outside}
        Dim minorTickMark1 As New C.MinorTickMark With {.Val = C.TickMarkValues.None}

        Dim tickLabelPosition3 As New C.TickLabelPosition() With { _
          .Val = C.TickLabelPositionValues.NextTo _
        }
        Dim crossingAxis3 As New C.CrossingAxis() With { _
          .Val = CType(36514816UI, UInt32Value) _
        }
        Dim crosses3 As New C.Crosses() With { _
          .Val = C.CrossesValues.AutoZero _
        }
        Dim autoLabeled2 As New C.AutoLabeled() With { _
          .Val = True _
        }
        Dim labelAlignment2 As New C.LabelAlignment() With { _
          .Val = C.LabelAlignmentValues.Center _
        }
        Dim labelOffset2 As New C.LabelOffset() With { _
          .Val = CType(100UI, UInt16Value) _
        }

        Dim noMultiLevelLabels1 As New C.NoMultiLevelLabels With {.Val = False}


        categoryAxis2.Append(axisId7)
        categoryAxis2.Append(scaling3)
        categoryAxis2.Append(del)
        categoryAxis2.Append(axisPosition3)
        categoryAxis2.Append(majorTickMark1)
        categoryAxis2.Append(minorTickMark1)
        categoryAxis2.Append(tickLabelPosition3)
        categoryAxis2.Append(crossingAxis3)
        categoryAxis2.Append(crosses3)
        categoryAxis2.Append(autoLabeled2)
        categoryAxis2.Append(labelAlignment2)
        categoryAxis2.Append(labelOffset2)
        categoryAxis2.Append(noMultiLevelLabels1)

        Dim valueAxis2 As New C.ValueAxis()
        Dim axisId8 As New C.AxisId() With { _
          .Val = CType(36514816UI, UInt32Value) _
        }

        Dim scaling4 As New C.Scaling()
        Dim orientation4 As New C.Orientation() With { _
          .Val = C.OrientationValues.MinMax _
        }

        scaling4.Append(orientation4)

        Dim delete2 As New C.Delete With {.Val = False}

        Dim axisPosition4 As New C.AxisPosition() With { _
          .Val = C.AxisPositionValues.Left _
        }
        Dim majorGridlines2 As New C.MajorGridlines()
        Dim numberingFormat2 As New C.NumberingFormat() With { _
          .FormatCode = "General", _
          .SourceLinked = True _
        }

        Dim majorTickMark2 As New C.MajorTickMark With {.Val = C.TickMarkValues.Outside}
        Dim minorTickMark2 As New C.MinorTickMark With {.Val = C.TickMarkValues.None}

        Dim tickLabelPosition4 As New C.TickLabelPosition() With { _
          .Val = C.TickLabelPositionValues.NextTo _
        }
        Dim crossingAxis4 As New C.CrossingAxis() With { _
          .Val = CType(36513280UI, UInt32Value) _
        }
        Dim crosses4 As New C.Crosses() With { _
          .Val = C.CrossesValues.AutoZero _
        }
        Dim crossBetween2 As New C.CrossBetween() With { _
          .Val = C.CrossBetweenValues.Between _
        }

        valueAxis2.Append(axisId8)
        valueAxis2.Append(scaling4)
        valueAxis2.Append(delete2)
        valueAxis2.Append(axisPosition4)
        valueAxis2.Append(majorGridlines2)
        valueAxis2.Append(numberingFormat2)
        valueAxis2.Append(majorTickMark2)
        valueAxis2.Append(minorTickMark2)
        valueAxis2.Append(tickLabelPosition4)
        valueAxis2.Append(crossingAxis4)
        valueAxis2.Append(crosses4)
        valueAxis2.Append(crossBetween2)

        plotArea.Append(layout)
        plotArea.Append(barChart)
        plotArea.Append(categoryAxis2)
        plotArea.Append(valueAxis2)

        Dim legend1 As New C.Legend()
        Dim legendPosition1 As New C.LegendPosition() With { _
          .Val = C.LegendPositionValues.Right _
        }
        Dim layout3 As New C.Layout()
        Dim overlay2 As New C.Overlay() With { _
          .Val = False _
        }

        legend1.Append(legendPosition1)
        legend1.Append(layout3)
        legend1.Append(overlay2)


        Dim plotVisibleOnly2 As New C.PlotVisibleOnly() With { _
          .Val = True _
        }

        Dim displayBlanksAs1 As New C.DisplayBlanksAs() With { _
             .Val = C.DisplayBlanksAsValues.Gap _
        }

        Dim showDataLabelsOverMaximum1 As New C.ShowDataLabelsOverMaximum() With { _
          .Val = False _
        }


        chart.Append(plotArea)
        chart.Append(plotVisibleOnly2)
        chart.Append(legend1)
        chart.Append(displayBlanksAs1)
        chart.Append(showDataLabelsOverMaximum1)

        Dim printSettings2 As New C.PrintSettings()
        Dim headerFooter2 As New C.HeaderFooter()
        Dim pageMargins2 As New C.PageMargins() With { _
          .Left = 0.7, _
          .Right = 0.7, _
          .Top = 0.75, _
          .Bottom = 0.75, _
          .Header = 0.3, _
          .Footer = 0.3 _
        }
        Dim pageSetup2 As New C.PageSetup()

        printSettings2.Append(headerFooter2)
        printSettings2.Append(pageMargins2)
        printSettings2.Append(pageSetup2)

        chartSpace.Append(roundedCorners)
        chartSpace.Append(editingLanguage)
        chartSpace.Append(chart)
        chartSpace.Append(printSettings2)
        chartSpace.Append(alternateContent1)

        chartPart.ChartSpace = chartSpace
    End Sub

    Private Function GetReference(ByVal strSheetName As String, ByVal iRow As Integer) As String
        Dim strValue As String = ""
        Dim iCol As Integer = 3
        iRow += iGroupCount + 1

        For intLoop = 0 To arrInclude.Length - 1
            strValue &= IIf(Trim(strValue) <> "", ",", "(") & strSheetName & "!$" & openXmlCommon.GetColumnNameFromIndex(iCol) & "$" & iRow
            iCol += 2
        Next
        strValue &= IIf(Trim(strValue) <> "", ")", "")

        Return strValue
    End Function
#End Region

End Class
