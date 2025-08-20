Imports Microsoft.VisualBasic
Imports System.Web.Configuration
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports System.Linq
Imports System.Data
Imports System.Data.DataException
Imports System.Collections.Generic
Imports Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet
Imports DocumentFormat.OpenXml
Imports A1 = DocumentFormat.OpenXml.Drawing
Imports C = DocumentFormat.OpenXml.Drawing.Charts

Public Class InspectionDefectSummary
    Private MISReportFx As MISReports
    Private dsReport As DataSet
    Private dtTemp, dtCol As DataTable

    Public CommonFxn As CommonLayer.Common
    Private openXmlCommon As OpenXMLCommon
    Private xlsDoc As SpreadsheetDocument

    Private ReportType, arrParamString(), arrParamText(), arrMoreParamInfo(), strXCaption(2), strXValue(2), strXValueIDs(2), strXValueIdx(2), strXValueSelIdx(2), strRowDataString As String
    Private strJoinON, strAddOnWhere, strSpecialSelCriteria, strValueFormat, strRepCurrSymbol, strValue, arrInclude(), arrGroup(), strSheetName As String
    Private intReportLevel, j, intShow, intTotalColumn As Int16
    Private dtDate1, dtDate2 As Date
    Private bColumns(3), bShowPageH, bShowPageV As Boolean

    Public Sub New(ByVal objMISRep As MISReports)
        MISReportFx = objMISRep
        CommonFxn = objMISRep.CommonFxn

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

        ' ---- Populate Include --------------------------------------
        strValue = ""
        If Val(arrParamString(61)) > 0 Then bColumns(0) = True : strValue &= IIf(String.IsNullOrEmpty(strValue), "", "|") & "Critical"
        If Val(arrParamString(62)) > 0 Then bColumns(1) = True : strValue &= IIf(String.IsNullOrEmpty(strValue), "", "|") & "Major"
        If Val(arrParamString(63)) > 0 Then bColumns(2) = True : strValue &= IIf(String.IsNullOrEmpty(strValue), "", "|") & "Minor"
        If Val(arrParamString(64)) > 0 OrElse String.IsNullOrEmpty(strValue) Then bColumns(3) = True : strValue &= IIf(String.IsNullOrEmpty(strValue), "", "|") _
            & "" & IIf(Val(arrParamString(26)) > 0, "Total", "Any") & ""
        arrInclude = Split(strValue, "|")
        bShowPageH = (Val(arrParamString(65)) > 0)
        bShowPageV = (Val(arrParamString(66)) > 0)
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
        strQry = GetInspectionSummaryQuery()
        ' ---------------------------------------------------------------

        ' -- Execute Query ----------------------------------------------
        Try
            dsReport = MISReportFx.CommonFxn.GetData(strQry)
            dtTemp = dsReport.Tables(0)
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

        ' -- Generate Graph ---------------------------------------------
        If MISReportFx.OpenMode = 11 Then
            GenareteGraph()
            MISReportFx.Status = MISReports.enumStatus.Completed
            Exit Sub
        End If
        ' ---------------------------------------------------------------

        ' -- Generate Report --------------------------------------------
        GenerateDefectSummary(MISReportFx.OpenMode)
        ' ---------------------------------------------------------------

        ' -- Build Selection Criteria String -------------------------------
        strValue = BuildSelectionCriteriaMIS()
        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        ' ------------------------------------------------------------------

    End Sub

#Region " Report - Inspection Periodic Summary "
    Private Sub GenerateDefectSummary(ByVal intMode As Integer)
        ' -- Format Report ----------------------------------------------
        Dim i, j, k, intT1Count, intT2Count, intGroup2Count, intGroup3Count As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strAnchorDetail, strGroupString As String
        Dim blnGroup1Printed, blnGroup2Printed As Boolean
        Dim dblT3Critical(), dblT3Major(), dblT3Minor(), dblT3Total() As Double
        Dim dblT2Critical(), dblT2Major(), dblT2Minor(), dblT2Total() As Double
        Dim dblT1Critical(), dblT1Major(), dblT1Minor(), dblT1Total() As Double
        Dim dblGCritical(), dblGMajor(), dblGMinor(), dblGTotal(), dblTemp() As Double
        Dim drCol() As DataRow


        FormatReportColumn066(intMode)

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 And InStr("--6--8--", Val(MISReportFx.OpenMode)) < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='" & intTotalColumn & "' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------

        i = 0 : j = 0 : ReDim dblGCritical(dtCol.Rows.Count) : ReDim dblGMajor(dtCol.Rows.Count) : ReDim dblGMinor(dtCol.Rows.Count) : ReDim dblGTotal(dtCol.Rows.Count) : ReDim dblTemp(dtCol.Rows.Count)
        ' ---- Compute Totals -----------------------------------------------------
        For k = 0 To dtCol.Rows.Count - 1
            strValue = " YDateStart = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart")) & "' " _
                & " And YDateEnd = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd")) & "' "
            dblGTotal(k) = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(TotalDefect)", strValue)
            dblGTotal(dtCol.Rows.Count) += Val(dblGTotal(k))
        Next
        ' -------------------------------------------------------------------------

        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : blnGroup1Printed = False
            intT1Count = 0 : ReDim dblT1Critical(dtCol.Rows.Count) : ReDim dblT1Major(dtCol.Rows.Count) : ReDim dblT1Minor(dtCol.Rows.Count) : ReDim dblT1Total(dtCol.Rows.Count)
            intGroup2Count = dtTemp.DefaultView.ToTable(True, "GroupID1", "GroupID2", "GroupID3").Select("GroupID1 = '" & strGroupID1 & "' ").Length

            ' ---- Compute Totals -----------------------------------------------------
            For k = 0 To dtCol.Rows.Count - 1
                strValue = " GroupID1 = '" & strGroupID1 & "' " _
                  & " And YDateStart = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart")) & "' " _
                  & " And YDateEnd = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd")) & "' "
                dblT1Total(k) = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(TotalDefect)", strValue)
                dblT1Total(dtCol.Rows.Count) += Val(dblT1Total(k))
            Next
            ' -------------------------------------------------------------------------

            Do While i < dtTemp.Rows.Count             ' Group 2 Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit Do
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : blnGroup2Printed = False
                intT2Count = 0 : ReDim dblT2Critical(dtCol.Rows.Count) : ReDim dblT2Major(dtCol.Rows.Count) : ReDim dblT2Minor(dtCol.Rows.Count) : ReDim dblT2Total(dtCol.Rows.Count)
                intGroup3Count = dtTemp.DefaultView.ToTable(True, "GroupID1", "GroupID2", "GroupID3").Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ").Length

                ' ---- Compute Totals -----------------------------------------------------
                For k = 0 To dtCol.Rows.Count - 1
                    strValue = " GroupID1 = '" & strGroupID1 & "' " _
                        & " And GroupID2 = '" & strGroupID2 & "' " _
                        & " And YDateStart = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart")) & "' " _
                        & " And YDateEnd = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd")) & "' "
                    dblT2Total(k) = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(TotalDefect)", strValue)
                    dblT2Total(dtCol.Rows.Count) += Val(dblT2Total(k))
                Next
                ' -------------------------------------------------------------------------

                While i < dtTemp.Rows.Count     ' Detail Loop
                    If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Then Exit While
                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))
                    : ReDim dblT3Critical(dtCol.Rows.Count) : ReDim dblT3Major(dtCol.Rows.Count) : ReDim dblT3Minor(dtCol.Rows.Count) : ReDim dblT3Total(dtCol.Rows.Count)

                    ' ---- Get Values into Variables ------------------------------------------
                    For k = 0 To dtCol.Rows.Count - 1
                        drCol = dtTemp.Select(" GroupID1 = '" & strGroupID1 & "' " _
                            & " And GroupID2 = '" & strGroupID2 & "' " _
                            & " And GroupID3 = '" & strGroupID3 & "' " _
                            & " And YDateStart = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart")) & "' " _
                            & " And YDateEnd = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd")) & "' ")

                        If drCol.Length > 0 Then
                            dblT3Critical(k) = Val(drCol(0).Item("CriticalDefect"))
                            dblT3Critical(dtCol.Rows.Count) += Val(dblT3Critical(k))
                            dblT2Critical(k) += Val(dblT3Critical(k)) : dblT1Critical(k) += Val(dblT3Critical(k)) : dblGCritical(k) += Val(dblT3Critical(k))
                            dblT2Critical(dtCol.Rows.Count) += Val(dblT3Critical(k)) : dblT1Critical(dtCol.Rows.Count) += Val(dblT3Critical(k)) : dblGCritical(dtCol.Rows.Count) += Val(dblT3Critical(k))

                            dblT3Major(k) = Val(drCol(0).Item("MajorDefect"))
                            dblT3Major(dtCol.Rows.Count) += Val(dblT3Major(k))
                            dblT2Major(k) += Val(dblT3Major(k)) : dblT1Major(k) += Val(dblT3Major(k)) : dblGMajor(k) += Val(dblT3Major(k))
                            dblT2Major(dtCol.Rows.Count) += Val(dblT3Major(k)) : dblT1Major(dtCol.Rows.Count) += Val(dblT3Major(k)) : dblGMajor(dtCol.Rows.Count) += Val(dblT3Major(k))

                            dblT3Minor(k) = Val(drCol(0).Item("MinorDefect"))
                            dblT3Minor(dtCol.Rows.Count) += Val(dblT3Minor(k))
                            dblT2Minor(k) += Val(dblT3Minor(k)) : dblT1Minor(k) += Val(dblT3Minor(k)) : dblGMinor(k) += Val(dblT3Minor(k))
                            dblT2Minor(dtCol.Rows.Count) += Val(dblT3Minor(k)) : dblT1Minor(dtCol.Rows.Count) += Val(dblT3Minor(k)) : dblGMinor(dtCol.Rows.Count) += Val(dblT3Minor(k))

                            dblT3Total(k) = Val(drCol(0).Item("TotalDefect"))
                            dblT3Total(dtCol.Rows.Count) += Val(dblT3Total(k))
                            ' dblT2Total(k) += Val(dblT3Total(k)) : dblT1Total(k) += Val(dblT3Total(k)) : dblGTotal(k) += Val(dblT3Total(k))
                            ' dblT2Total(dtCol.Rows.Count) += Val(dblT3Total(k)) : dblT1Total(dtCol.Rows.Count) += Val(dblT3Total(k)) : dblGTotal(dtCol.Rows.Count) += Val(dblT3Total(k))
                        End If
                    Next
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 1 -----------------------------------------------
                    If Trim(strGroupID1) <> "" And Not blnGroup1Printed Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver questions Bold'>" & Trim(strGroupName1) & "</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' colspan ='" & Microsoft.VisualBasic.Format(intTotalColumn - 3, "0") & "' class='BorderRightSilver BorderTopSilver questions Bold'>&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        blnGroup1Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 2 -----------------------------------------------
                    If Trim(strGroupID2) <> "" And Not blnGroup2Printed And intGroup3Count > 1 Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' align='left' valign='top' class='BorderRight " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>" & Trim(strGroupName2) & "</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top'  colspan ='" & Microsoft.VisualBasic.Format(intTotalColumn - 3, "0") & "' class='BorderRightSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;</td>")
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
                    PrintRow(strGroupString, dblT3Critical, dblT3Major, dblT3Minor, dblT3Total, IIf(intGroup3Count > 1, dblT2Total, IIf(intGroup2Count > 1, dblT1Total, dblGTotal)), IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop"))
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
                '' ---- Print Group 2 Footer - Totals --------------------------------------
                If Trim(strGroupName2) <> "" And intT2Count > 1 Then
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2)
                    strAnchorDetail = GetAnchorString(strGroupString, intReportLevel > 2)

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow Bold'", "") & ">")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchorDetail & "Sub Total</a>&nbsp;</td>")

                    PrintRow(strGroupString, dblT2Critical, dblT2Major, dblT2Minor, dblT2Total, IIf(intGroup2Count > 1, dblT1Total, dblGTotal), IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop"))
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                End If

                intT1Count += 1
                ' -------------------------------------------------------------------------
            Loop       ' Group Loop
            ' ---- Print Group 1 Footer - Totals --------------------------------------
            If Trim(strGroupName1) <> "" And intT1Count > 1 Then
                strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1)
                strAnchorDetail = GetAnchorString(strGroupString, intReportLevel > 2)

                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow Bold'>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='38%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchorDetail & "Total</a>&nbsp;</td>")

                PrintRow(strGroupString, dblT1Critical, dblT1Major, dblT1Minor, dblT1Total, dblGTotal, "Bold " & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop"))
                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            End If
            '' -------------------------------------------------------------------------
        End While       ' Group Loop

        ' ---- Print Summary - Grand Totals ---------------------------------------
        strGroupString = ""
        strAnchorDetail = GetAnchorString(strGroupString, intReportLevel > 2)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' width='40%' align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & strAnchorDetail & "Grand Total</a>&nbsp;</td>")
        PrintRow(strGroupString, dblGCritical, dblGMajor, dblGMinor, dblGTotal, dblTemp, "Bold BorderTopSilver BorderBottomSilver")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</table><br /><br /><br />")
        ' -------------------------------------------------------------------------
    End Sub

    Private Sub PrintRow(ByVal sGroupString As String, ByVal dCol0() As Double, ByVal dCol1() As Double, ByVal dCol2() As Double, ByVal dCol3() As Double, ByVal dTotalV() As Double, ByVal sClass As String)
        Dim k As Integer
        Dim dVal, dPer, dTotalH As Double
        Dim strAnchorDetail As String
        For k = 0 To dtCol.Rows.Count
            strValue = "|35~$$DEFECT$$|" & sGroupString
            If k < dtCol.Rows.Count - 1 Then
                strValue &= "2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart"), MISReportFx.DateFormat) _
                    & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd"), MISReportFx.DateFormat)
            End If
            strAnchorDetail = GetAnchorString(strValue, True)
            dTotalH = Val(dCol0(k)) + Val(dCol1(k)) + Val(dCol2(k))

            '' Critical
            If bColumns(0) Then
                dVal = Val(dCol0(k)) : strValue = Replace(strAnchorDetail, "$$DEFECT$$", "1")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='" & sClass & " BorderRight questext2'>&nbsp;" & strValue & "" & IIf(dVal > 0, Microsoft.VisualBasic.Format(dVal, "##,##0"), "&nbsp;") & "</a></td>")
                If bShowPageH Then
                    dPer = 0 : If dVal > 0 AndAlso dTotalH > 0 Then dPer = (dVal * 100) / dTotalH
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='1%' nowrap align='right' valign='top' class='" & sClass & " BorderRight questext2'>&nbsp;" & IIf(dPer > 0, strValue & Microsoft.VisualBasic.Format(dPer, "##,##0.00") & "%</a>", "") & "&nbsp;</td>")
                End If
            End If

            '' Major
            If bColumns(1) Then
                dVal = Val(dCol1(k)) : strValue = Replace(strAnchorDetail, "$$DEFECT$$", "2")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='" & sClass & " BorderRight questext2'>&nbsp;" & strValue & "" & IIf(dVal > 0, Microsoft.VisualBasic.Format(dVal, "##,##0"), "&nbsp;") & "</a></td>")
                If bShowPageH Then
                    dPer = 0 : If dVal > 0 AndAlso dTotalH > 0 Then dPer = (dVal * 100) / dTotalH
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='1%' nowrap align='right' valign='top' class='" & sClass & " BorderRight questext2'>&nbsp;" & IIf(dPer > 0, strValue & Microsoft.VisualBasic.Format(dPer, "##,##0.00") & "%</a>", "") & "&nbsp;</td>")
                End If
            End If

            '' Minor
            If bColumns(2) Then
                dVal = Val(dCol2(k)) : strValue = Replace(strAnchorDetail, "$$DEFECT$$", "3")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='" & sClass & " BorderRight questext2'>&nbsp;" & strValue & "" & IIf(dVal > 0, Microsoft.VisualBasic.Format(dVal, "##,##0"), "&nbsp;") & "</a></td>")
                If bShowPageH Then
                    dPer = 0 : If dVal > 0 AndAlso dTotalH > 0 Then dPer = (dVal * 100) / dTotalH
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='1%' nowrap align='right' valign='top' class='" & sClass & " BorderRight questext2'>&nbsp;" & IIf(dPer > 0, strValue & Microsoft.VisualBasic.Format(dPer, "##,##0.00") & "%</a>", "") & "&nbsp;</td>")
                End If
            End If

            '' Total
            If bColumns(3) Then
                dVal = Val(dCol3(k)) : strValue = Replace(strAnchorDetail, "$$DEFECT$$", "9")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='" & sClass & " BorderRight questext2'>&nbsp;" & strValue & "" & IIf(dVal > 0, Microsoft.VisualBasic.Format(dVal, "##,##0"), "&nbsp;") & "</a></td>")
                If bShowPageV Then
                    dPer = 0 : If dVal > 0 AndAlso Val(dTotalV(k)) > 0 Then dPer = (dVal * 100) / Val(dTotalV(k))
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='1%' nowrap align='right' valign='top' class='" & sClass & " BorderRight questext2'>&nbsp;" & IIf(dPer > 0, strValue & Microsoft.VisualBasic.Format(dPer, "##,##0.00") & "%</a>", "") & "&nbsp;</td>")
                End If
            End If
        Next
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
        If Detail Then
            ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") & "0~120|24~1|26~999|33~|34~|61~1|62~|63~|64~"
        End If
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        If Detail Then
            strAnchorString = "<a class='questions' href='javascript:CallForm(" & Chr(34) & "REP" & Chr(34) & ", " _
               & Chr(34) & "120" & Chr(34) & ", " _
               & Chr(34) & "401092000" & Chr(34) & ", " _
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

    Public Sub FormatReportColumn066(ByVal intMode As Integer)
        Dim iLoop, iLoop1, intColumn, iCol As Integer
        Dim strValue, strRow3, strColumnHeading As String
        Dim dtSome1, dtSome2 As Date

        intColumn = IIf(bColumns(0), 1, 0) + IIf(bColumns(1), 1, 0) + IIf(bColumns(2), 1, 0)
        If bShowPageH Then intColumn *= 2
        If bColumns(3) Then intColumn += IIf(bShowPageV, 2, 1)
        intTotalColumn = 3 + ((dtCol.Rows.Count + 1) * intColumn)

        '--- Make Column Heading ------------------------------------------
        strColumnHeading = "" : strValue = ""
        If Trim(strXCaption(0)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(2))

        strValue = "Inspections " & IIf(arrInclude.Length < 2, "(" & Trim(arrInclude(0)) & ") ", "") & IIf(Val(arrParamString(26)) > 0, " Defect ", "") & "Count"
        '------------------------------------------------------------------

        '--- Row 1 --------------------------------------------------------
        MISReportFx.PutValue(intMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td colspan='3' rowspan='" & IIf(arrInclude.Length < 2, "2", "3") & "' width='40%' align=center valign=middle class='silver BorderLeftSilver BorderTopSilver BorderRightWhite questext2 Bold'>" & strColumnHeading & "&nbsp;</td>")
        MISReportFx.PutValue(intMode, "<td colspan='" & Microsoft.VisualBasic.Format(intTotalColumn - 3, "0") & "' width='60%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questext2 Bold'>" & strValue & "</td>")
        MISReportFx.PutValue(intMode, "</tr>")
        '------------------------------------------------------------------

        '--- Row 2 --------------------------------------------------------
        MISReportFx.PutValue(intMode, "<tr>") : strRow3 = "<tr>"
        For iLoop = 0 To dtCol.Rows.Count
            If iLoop < dtCol.Rows.Count Then
                dtSome1 = CDate(dtCol.Rows(iLoop).Item("YDateStart"))
                dtSome2 = CDate(dtCol.Rows(iLoop).Item("YDateEnd"))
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

            MISReportFx.PutValue(intMode, "<td colspan='" & intColumn & "' align=center valign=middle class='silver BorderTopWhite " & IIf(iLoop = dtCol.Rows.Count, "BorderRightSilver", "BorderRightWhite") & " questext2 Bold'>" & strValue & "</td>")
            For iLoop1 = 0 To arrInclude.Length - 1
                iCol = 1
                If (bShowPageH AndAlso UCase(Trim(arrInclude(iLoop1))) <> IIf(Val(arrParamString(26)) > 0, "TOTAL", "ANY")) Then : iCol = 2
                ElseIf (bShowPageV AndAlso UCase(Trim(arrInclude(iLoop1))) = IIf(Val(arrParamString(26)) > 0, "TOTAL", "ANY")) Then : iCol = 2
                End If
                strRow3 &= "<td colspan='" & iCol & "' align=center valign=middle class='silver BorderTopWhite " & IIf(iLoop = dtCol.Rows.Count AndAlso iLoop1 = arrInclude.Length - 1, "BorderRightSilver", "BorderRightWhite") & " questext2 Bold'>" & Trim(arrInclude(iLoop1)) & "</td>"
            Next
        Next
        MISReportFx.PutValue(intMode, "</tr>") : strRow3 &= "</tr>"
        '------------------------------------------------------------------

        '--- Row 3 --------------------------------------------------------
        If arrInclude.Length > 1 Then
            MISReportFx.PutValue(intMode, strRow3)
        End If
        '------------------------------------------------------------------
    End Sub
#End Region

#Region " Build Query "
    Private Function GetInspectionSummaryQuery() As String
        Dim strSelQuery, strWhere, strYValue, strView As String
        strSelQuery = "" : strWhere = "" : strView = ""

        ' =================== Where Clause ========================================================================
        ' -- Select Period ------------------------------------------------
        strWhere &= " And QRHdr.InspectionDt >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
            " And DateAdd(d, -1, QRHdr.InspectionDt) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
        ' -----------------------------------------------------------------
        ' =========================================================================================================

        ' -- Select Period ------------------------------------------------
        strYValue = "[dbo].[CalculateFlexiDate](" & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & ", " & _
            " QRHdr.InspectionDt, " & Val(arrParamString(24)) & ", ##TYPE##)"
        ' -----------------------------------------------------------------

        ' =================== Build View ==========================================================================
        strView &= "SELECT DISTINCT " & _
            " " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, " & _
            " " & Replace(strYValue, "##TYPE##", "1") & " As YDateStart, " & Replace(strYValue, "##TYPE##", "2") & " As YDateEnd, " & _
            " ISNULL(QRDCL.CriticalDefect,0) As CriticalDefect, ISNULL(QRDCL.MajorDefect,0) As MajorDefect, ISNULL(QRDCL.MinorDefect,0) As MinorDefect, " & _
            " QRHdr.pRowID As QRHdrID, QRDCL.pRowID As QRDCLID " & _
            " FROM QRPOItemDtl QRItemDtl " & _
            " INNER JOIN QRPOItemHdr QRItemHdr on QRItemHdr.pRowID = QRItemDtl.QRPOItemHdrID " & _
            " INNER JOIN QRFeedbackhdr QRHdr on QRHdr.pRowID = QRItemHdr.QRHdrID " & _
            " INNER JOIN POItemDtl on POItemDtl.pRowID = QRItemDtl.POItemDtlRowID" & _
            " INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.POItemhdrID    " & _
            " INNER JOIN POHdr POHdr on POHdr.pRowID = POItemHdr.POID  " & _
            " INNER JOIN ItemMst on ItemMst.pRowID = POItemDtl.ItemID  " & _
            " INNER JOIN QRAuditBatchDetails QRDCL on QRDCL.QRPOItemHdrID = QRItemHdr.pRowID  " & _
            " LEFT JOIN DefectMaster DM on DM.pRowID = QRDCL.DefectID " & _
            " " & strJoinON & _
            " WHERE 1=1 " & strWhere & strAddOnWhere & " " & _
            "   AND ISNULL(QRDCL.CriticalDefect,0) + ISNULL(QRDCL.MajorDefect,0) + ISNULL(QRDCL.MinorDefect,0) > 0 "
        ' =========================================================================================================

        ' =================== Compress Data =======================================================================
        strView = "SELECT v.GroupID1, v.GroupName1, v.GroupID2, v.GroupName2, v.GroupID3, v.GroupName3, v.YDateStart, v.YDateEnd, v.QRHdrID, " & _
             " SUM(v.CriticalDefect) AS CriticalDefect, SUM(v.MajorDefect) AS MajorDefect, SUM(v.MinorDefect) as MinorDefect, " & _
             " SUM(v.CriticalDefect+v.MajorDefect+v.MinorDefect) AS TotalDefect " & _
             " FROM (" & strView & ") v " & _
             " GROUP BY v.GroupID1, v.GroupName1, v.GroupID2, v.GroupName2, v.GroupID3, v.GroupName3, v.YDateStart, v.YDateEnd, v.QRHdrID "
        ' =========================================================================================================

        ' =================== FInalize Data =======================================================================
        strSelQuery = "SELECT f.GroupID1, f.GroupName1, f.GroupID2, f.GroupName2, f.GroupID3, f.GroupName3, f.YDateStart, f.YDateEnd, " & _
             " CriticalDefect = SUM(CASE WHEN f.CriticalDefect > 0 THEN " & IIf(Val(arrParamString(26)) > 0, "f.CriticalDefect", "1") & " ELSE 0 END), " & _
             " MajorDefect = SUM(CASE WHEN f.MajorDefect > 0 THEN " & IIf(Val(arrParamString(26)) > 0, "f.MajorDefect", "1") & " ELSE 0 END), " & _
             " MinorDefect = SUM(CASE WHEN f.MinorDefect > 0 THEN " & IIf(Val(arrParamString(26)) > 0, "f.MinorDefect", "1") & " ELSE 0 END), " & _
             " TotalDefect = SUM(CASE WHEN f.TotalDefect > 0 THEN " & IIf(Val(arrParamString(26)) > 0, "f.TotalDefect", "1") & " ELSE 0 END) " & _
             " FROM (" & strView & ") f " & _
             " GROUP BY f.GroupID1, f.GroupName1, f.GroupID2, f.GroupName2, f.GroupID3, f.GroupName3, f.YDateStart, f.YDateEnd " & _
             " ORDER BY f.GroupName1, f.GroupName2, f.GroupName3, f.YDateStart, f.YDateEnd "
        ' =========================================================================================================

        Return strSelQuery
    End Function
    Private Function GetAdditionalCriteria() As String
        Dim strSelQry As String
        strSelQry = ""

        ' -- Selection Criteria --------------------------------------------
        ' Customer; Vendor; Buyer; Department
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("QRHdr.CustomerID", arrParamString(81))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("QRHdr.VendorID", arrParamString(82))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.BuyerID", arrParamString(83))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.DeptID", arrParamString(84))

        ' Customer Country
        strValue = "QRHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = QRHdr.CustomerID And aAddr.AddrType = '01' ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(85), strValue)

        ' Vendor Locaton
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("QRHdr.VendorContact", Trim(arrParamString(86)))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("QRHdr.VendorAddress", Trim(arrParamString(87)))

        ' Vendor Zone
        strValue = "QRHdr.VendorAddress in (Select aAddr.pRowID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = QRHdr.VendorID And aAddr.pRowID = QRHdr.VendorAddress ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.ZoneID", arrParamString(88), strValue)

        ' Product Category
        strValue = "ItemMst.ProdID in (Select gdP.pGenRowID From GenMst gdP " & _
            " Inner Join GenMst gdSc on gdSC.pGenRowID = gdP.chrVal3 " & _
            " Where gdP.pGenRowID = ItemMst.ProdID ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.chrVal1", arrParamString(89), strValue)

        ' Product Sub-Category
        strValue = "ItemMst.ProdID in (Select gdP.pGenRowID From GenMst gdP " & _
            " Where gdP.pGenRowID = ItemMst.ProdID ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdP.chrVal3", arrParamString(90), strValue)

        ' Product
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItemMst.ProdID", Trim(arrParamString(91)))

        ' Team; MR; QR; QA Inspector; LR; QPA
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.TeamID", arrParamString(92))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MRTeam", arrParamString(93))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("QRHdr.QRID", arrParamString(94))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("QRHdr.InspectorID", arrParamString(95))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.LRID", arrParamString(96))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.QPAID", arrParamString(97))

        ' Season, Season + Part 
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.SeasonID", arrParamString(98))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.SeasonID + ')SI(' + ISNULL(ItemMst.IntroCode2,'')", arrParamString(99))

        ' PO Level, Project Name
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.POLevelID", arrParamString(100))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.ProjectName", arrParamString(101))

        ' Theme, Brand, Classification
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItemMst.ThemeID", arrParamString(102))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItemMst.BrandID", arrParamString(103))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItemMst.ClassificationID", arrParamString(104))

        ' Base Material Category
        strValue = "ItemMst.pRowID in (Select ItmMat.ItemID From vwItemMstMaterials ItmMat " & _
            " Inner Join MaterialMst mm On mm.pRowID = ItmMat.MaterialID " & _
            " Where ItmMat.ItemID = ItemMst.pRowID ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("mm.CategoryID", arrParamString(105), strValue)

        ' Base Material
        strValue = "ItemMst.pRowID in (Select ItmMat.ItemID From vwItemMstMaterials ItmMat " & _
             " Where ItmMat.ItemID = ItemMst.pRowID ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItmMat.MaterialID", arrParamString(106), strValue)

        ' Production Route, Composition, Quota Category
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItemMst.TnAID", arrParamString(107))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItemMst.ComposID", arrParamString(108))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItemMst.QCatgID", arrParamString(109))

        ' Activity, QL Major; QL Minor; Inspection Level
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("QRHdr.ActivityID", arrParamString(110))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("QRHdr.QLMajor", arrParamString(111))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("QRHdr.QLMInor", arrParamString(112))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("QRHdr.InspectionLevel", arrParamString(113))

        ' Type Of Inspection, Inspection Plan, Sampling Plan
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("QRHdr.TypeofInspection", arrParamString(114))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("QRHdr.InspectionPlan", arrParamString(115))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("QRHdr.SamplingPlan", arrParamString(116))

        '' Defect Group
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ISNULL(DM.DCLTypeID,QRDCL.DCLTypeID)", arrParamString(117))


        'Item 
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItemMst.pRowID", arrParamString(118))

        '' Defect

        ' strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("DM.pRowID", arrParamString(118))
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
        colXValue = MISReportFx.GetXValueInspection(Val(strXValueIdx(0)), Val(strXValueIdx(1)), Val(strXValueIdx(2)), 0)
        strXCaption(0) = Trim(colXValue.Item("XValueCaption"))
        strXValue(0) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(0) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(0) = MISReportFx.GetXValueMapping(Val(strXValueIdx(0)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 2 ----------------------------------------------
        colXValue = MISReportFx.GetXValueInspection(Val(strXValueIdx(1)), Val(strXValueIdx(0)), Val(strXValueIdx(2)), 1)
        strXCaption(1) = Trim(colXValue.Item("XValueCaption"))
        strXValue(1) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(1) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(1) = MISReportFx.GetXValueMapping(Val(strXValueIdx(1)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 3 ----------------------------------------------
        colXValue = MISReportFx.GetXValueInspection(Val(strXValueIdx(2)), Val(strXValueIdx(0)), Val(strXValueIdx(1)), 2)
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
        blnHTML = InStr("--6--8--10--", "-" & Microsoft.VisualBasic.Format(Val(MISReportFx.OpenMode), "0") & "-") < 1
        strSelCriteria = MISReportFx.SelectionCriteriaFullText

        If Trim(MISReportFx.URepID) <> "" And Trim(MISReportFx.ReportFooter) <> "" Then
            strSelCriteria = MISReportFx.ReportFooter
        End If

        ' --- Handling Special Criteria, if any ------------------------
        If Trim(MISReportFx.URepID) = "" Then
            ' -- Period Range --------------------------------------------------
            ''strSelCriteria &= IIf(Trim(strSelCriteria) = "", "", "; ") & "Period: " & GetDateCaption()
            ' ------------------------------------------------------------------
        End If
        ' --------------------------------------------------------------
        If blnHTML Then
            strSelCriteria = "<p class='question'>" & strSelCriteria & "</p>"
        End If

        Return strSelCriteria
    End Function
#End Region

#Region " GENERATE GRAPH "
    Dim iColIndex, iRowIndex, iStyleIndex, iColCount, iCol, iRow, iCritical, iMajor, iMinor, iTotal, iGroupCount As Integer
    Dim dtSome1, dtSome2 As Date
    Dim dtGraph, dtFinal As DataTable
    Dim dr(), drTemp As DataRow
    Dim strType, strPercentage, arrValue(), strTitle, strColumnName As String

    Private Sub GenareteGraph()
        Dim intRowID, intStart As Integer
        Dim strGroup As String

        If (Not MISReportFx.blnHasGraph) OrElse MISReportFx.OpenMode <> 11 Then Exit Sub
        openXmlCommon = New OpenXMLCommon(CommonFxn)

        iColIndex = 1 : iRowIndex = 1 : iStyleIndex = ExcelStyle.StyleIndex.Default
        strValue = "" : iCol = 0
        ' ------------------ CREATE EXCEL FILE ------------------------------
        strSheetName = "Sheet1"
        openXmlCommon.CreateExcelFile(MISReportFx.ReportFilePath & MISReportFx.ReportFileName, strSheetName)
        openXmlCommon.ActivateExcelFile()
        xlsDoc = openXmlCommon.SpreadSheet
        If IsNothing(xlsDoc) Then Exit Sub
        ' -------------------------------------------------------------------
        strValue = "" : strType = "" : intRowID = 0

        If Val(arrParamString(61)) > 0 Then iColCount += 1 : strValue &= IIf(String.IsNullOrEmpty(strValue), "", "|") & "Critical"
        If Val(arrParamString(62)) > 0 Then iColCount += 1 : strValue &= IIf(String.IsNullOrEmpty(strValue), "", "|") & "Major"
        If Val(arrParamString(63)) > 0 Then iColCount += 1 : strValue &= IIf(String.IsNullOrEmpty(strValue), "", "|") & "Minor"
        arrInclude = Split(strValue, "|")

        dtCol = dtTemp.DefaultView.ToTable(True, "GroupName1", "GroupName2", "YDateStart", "YDateEnd")
        dtCol.DefaultView.Sort = "YDateStart ASC"
        dtCol = dtCol.DefaultView.ToTable()

        For intLoop = 0 To dtCol.Rows.Count - 1

            Dim dValue As New Dictionary(Of String, List(Of String))
            Dim lstCatAxis, lstCritical, lstMajor, lstMinor, lstTotal As New List(Of String)

            intStart = iRowIndex
            iGroupCount = 0
            iStyleIndex = ExcelStyle.StyleIndex.Bold : iColIndex = 1

            dtSome1 = CDate(dtCol.Rows(intLoop).Item("YDateStart"))
            dtSome2 = CDate(dtCol.Rows(intLoop).Item("YDateEnd"))
            If Val(arrParamString(24)) = 3 Then     '' Weekly
                strTitle = dtSome1.ToString("d-MMM") & " to " & dtSome2.ToString("d-MMM")
            Else
                strTitle = dtSome1.ToString("MMM")
                If dtSome1.Year <> dtSome2.Year Then strTitle &= " " & dtSome1.ToString("yyyy")
                If dtSome1.Month <> dtSome2.Month Then strTitle &= " to " & dtSome2.ToString("MMM")
                strTitle &= " " & dtSome2.ToString("yyyy")
            End If



            strGroup = ""
            strValue = Trim(dtCol.Rows(intLoop).Item("GroupName1"))
            If strValue <> "" Then
                iGroupCount += 1
                openXmlCommon.CreateCell(strSheetName, strValue, iColIndex, iRowIndex, , , iStyleIndex, , , , , , , True)
                iRowIndex += 1
            End If

            strValue = Trim(dtCol.Rows(intLoop).Item("GroupName2"))
            If strValue <> "" Then
                iGroupCount += 1
                openXmlCommon.CreateCell(strSheetName, strValue, iColIndex, iRowIndex, , , iStyleIndex, , , , , , , True)
                iRowIndex += 1
            End If

            If strTitle <> "" Then
                iGroupCount += 1
                openXmlCommon.CreateCell(strSheetName, strTitle, iColIndex, iRowIndex, , , iStyleIndex, , , , , , , True)
                iRowIndex += 1
            End If

            If intLoop = 0 Then AddDrawingPart(strSheetName)

            dr = dtTemp.Select("GroupName1 = '" & Replace(dtCol.Rows(intLoop).Item("GroupName1"), "'", "''") & "' And " & _
                               "GroupName2 = '" & Replace(dtCol.Rows(intLoop).Item("GroupName2"), "'", "''") & "' And " & _
                               "YDateStart = #" & dtCol.Rows(intLoop).Item("YDateStart") & "# And " & _
                               "YDateEnd = #" & dtCol.Rows(intLoop).Item("YDateEnd") & "# ")

            iStyleIndex = openXmlCommon.GenerateBorderStyleByStyleID(iStyleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin) : strValue = ""
            openXmlCommon.CreateCell(strSheetName, "", iColIndex, iRowIndex, , , iStyleIndex, , , , , , , True) : iColIndex += 1

            If Val(arrParamString(61)) > 0 Or Val(arrParamString(62)) > 0 Or Val(arrParamString(63)) > 0 Then
                If Val(arrParamString(61)) > 0 Then
                    openXmlCommon.CreateCell(strSheetName, "Critical", iColIndex, iRowIndex, , , iStyleIndex, , , , , , , True) : iColIndex += 1
                    openXmlCommon.CreateCell(strSheetName, "Critical %", iColIndex, iRowIndex, , , iStyleIndex, , , , , , , True) : iColIndex += 1
                End If
                If Val(arrParamString(62)) > 0 Then
                    openXmlCommon.CreateCell(strSheetName, "Major", iColIndex, iRowIndex, , , iStyleIndex, , , , , , , True) : iColIndex += 1
                    openXmlCommon.CreateCell(strSheetName, "Major %", iColIndex, iRowIndex, , , iStyleIndex, , , , , , , True) : iColIndex += 1
                End If
                If Val(arrParamString(63)) > 0 Then
                    openXmlCommon.CreateCell(strSheetName, "Minor", iColIndex, iRowIndex, , , iStyleIndex, , , , , , , True) : iColIndex += 1
                    openXmlCommon.CreateCell(strSheetName, "Minor %", iColIndex, iRowIndex, , , iStyleIndex, , , , , , , True) : iColIndex += 1
                End If
            Else
                openXmlCommon.CreateCell(strSheetName, "Total", iColIndex, iRowIndex, , , iStyleIndex, , , , , , , True) : iColIndex += 1
            End If

            iRowIndex += 1 : iColIndex = 1

            For intRow = 0 To dr.Length - 1

                iStyleIndex = openXmlCommon.GenerateBorderStyleByStyleID(iStyleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin) : strValue = ""
                openXmlCommon.CreateCell(strSheetName, "", iColIndex, iRowIndex, , , iStyleIndex, , , , , , , True)

                If Val(arrParamString(61)) > 0 Or Val(arrParamString(62)) > 0 Or Val(arrParamString(63)) > 0 Then
                    If Val(arrParamString(61)) > 0 Then
                        iCritical = Val(dr(intRow).Item("CriticalDefect"))
                        lstCritical.Add(iCritical)
                        strValue = iCritical
                    End If
                    If Val(arrParamString(62)) > 0 Then
                        iMajor = Val(dr(intRow).Item("MajorDefect"))
                        lstMajor.Add(iMajor)
                        strValue &= IIf(String.IsNullOrEmpty(strValue), "", "|") & iMajor
                    End If
                    If Val(arrParamString(63)) > 0 Then
                        iMinor = Val(dr(intRow).Item("MinorDefect"))
                        lstMinor.Add(iMinor)
                        strValue &= IIf(String.IsNullOrEmpty(strValue), "", "|") & iMinor
                    End If
                    arrValue = Split(strValue, "|")

                    iColIndex = 1
                    iStyleIndex = openXmlCommon.GenerateFontStyleByStyleID(iStyleIndex)
                    iTotal = iCritical + iMajor + iMinor

                    openXmlCommon.CreateCell(strSheetName, Trim(dr(intRow).Item("GroupName3")), iColIndex, iRowIndex, , , iStyleIndex, , , , , , , True) : iColIndex += 1
                    lstCatAxis.Add(Trim(dr(intRow).Item("GroupName3")))
                    'strGroup &= IIf(String.IsNullOrEmpty(strGroup), "", "|") & Trim(dtTemp.Rows(intRow).Item("GroupName3"))

                    iStyleIndex = ExcelStyle.StyleIndex.Numeric0
                    iStyleIndex = openXmlCommon.GenerateBorderStyleByStyleID(iStyleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)

                    If Val(arrParamString(61)) > 0 Then
                        If iCritical > 0 Then
                            strValue = iCritical
                            strType = "N"
                        Else
                            strValue = ""
                            strType = ""
                        End If

                        openXmlCommon.CreateCell(strSheetName, strValue, iColIndex, iRowIndex, , strType, iStyleIndex, , , , , , , True) : iColIndex += 1
                        If ((iCritical / iTotal) * 100) > 0 Then
                            iStyleIndex = ExcelStyle.StyleIndex.Percentage
                            strPercentage = (iCritical / iTotal) '* 100 & " %"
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
                        If iMajor > 0 Then
                            strValue = iMajor
                            strType = "N"
                        Else
                            strValue = ""
                            strType = ""
                        End If
                        openXmlCommon.CreateCell(strSheetName, strValue, iColIndex, iRowIndex, , strType, iStyleIndex, , , , , , , True) : iColIndex += 1
                        If ((iMajor / iTotal) * 100) > 0 Then
                            iStyleIndex = ExcelStyle.StyleIndex.Percentage
                            strPercentage = (iMajor / iTotal) '* 100 & " %"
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

                    If Val(arrParamString(63)) > 0 Then
                        If iMinor > 0 Then
                            strValue = iMinor
                            strType = "N"
                        Else
                            strValue = ""
                            strType = ""
                        End If
                        openXmlCommon.CreateCell(strSheetName, strValue, iColIndex, iRowIndex, , strType, iStyleIndex, , , , , , , True) : iColIndex += 1
                        If ((iMinor / iTotal) * 100) > 0 Then
                            iStyleIndex = ExcelStyle.StyleIndex.Percentage
                            strPercentage = (iMinor / iTotal) '* 100 & " %"
                            strType = "N"
                        Else
                            iStyleIndex = ExcelStyle.StyleIndex.Default
                            strPercentage = ""
                            strType = ""
                        End If
                        iStyleIndex = openXmlCommon.GenerateBorderStyleByStyleID(iStyleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)
                        openXmlCommon.CreateCell(strSheetName, strPercentage, iColIndex, iRowIndex, , strType, iStyleIndex, , , , , , , True)
                    End If

                Else
                    iStyleIndex = openXmlCommon.GenerateBorderStyleByStyleID(ExcelStyle.StyleIndex.Default, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin) : strValue = ""
                    openXmlCommon.CreateCell(strSheetName, Trim(dr(intRow).Item("GroupName3")), iColIndex, iRowIndex, , , iStyleIndex, , , , , , , True) : iColIndex += 1
                    lstCatAxis.Add(Trim(dr(intRow).Item("GroupName3")))
                    iTotal = Val(dr(intRow).Item("TotalDefect"))
                    If iTotal > 0 Then
                        strValue = iTotal
                        strType = "N"
                    Else
                        strValue = ""
                        strType = ""
                    End If
                    iStyleIndex = ExcelStyle.StyleIndex.Numeric0
                    iStyleIndex = openXmlCommon.GenerateBorderStyleByStyleID(iStyleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)
                    openXmlCommon.CreateCell(strSheetName, strValue, iColIndex, iRowIndex, , strType, iStyleIndex, , , , , , , True)
                    lstTotal.Add(iTotal)
                End If
                iRowIndex += 1 : iColIndex = 1
            Next

            dValue.Add("CatAxis", lstCatAxis)

            If Val(arrParamString(61)) > 0 Or Val(arrParamString(62)) > 0 Or Val(arrParamString(63)) > 0 Then
                If Val(arrParamString(61)) > 0 Then dValue.Add("Critical", lstCritical)
                If Val(arrParamString(62)) > 0 Then dValue.Add("Major", lstMajor)
                If Val(arrParamString(63)) > 0 Then dValue.Add("Minor", lstMinor)
            Else
                dValue.Add("Total", lstTotal)
            End If

            arrGroup = Split(strGroup, "|")

            AddChartPart(strSheetName, intLoop, iRow, MISReportFx.ReportName & " for Period " & strTitle, intStart + iGroupCount, iRowIndex, dValue)
            iRowIndex += 24 : iColIndex = 1
            iRow += 25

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
        ' = new Drawing(){ Id = "rId2" };
        worksheet.Append(draw)
        GenerateDrawingPartContent(drawPart)

    End Sub

    Private Sub GenerateDrawingPartContent(ByVal drawingsPart1 As DrawingsPart)
        Dim iRow1, iRow2 As Integer

        Dim worksheetDrawing1 As New Xdr.WorksheetDrawing()
        worksheetDrawing1.AddNamespaceDeclaration("xdr", "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing")
        worksheetDrawing1.AddNamespaceDeclaration("a", "http://schemas.openxmlformats.org/drawingml/2006/main")
        For intRow = 0 To dtCol.Rows.Count - 1

            dr = dtTemp.Select("GroupName1 = '" & Replace(dtCol.Rows(intRow).Item("GroupName1"), "'", "''") & "' And " & _
                             "GroupName2 = '" & Replace(dtCol.Rows(intRow).Item("GroupName2"), "'", "''") & "' And " & _
                             "YDateStart = #" & dtCol.Rows(intRow).Item("YDateStart") & "# And " & _
                             "YDateEnd = #" & dtCol.Rows(intRow).Item("YDateEnd") & "# ")

            ''If intRow = 0 OrElse (intRow > 0 AndAlso (Trim(dtTemp.Rows(intRow).Item("GroupName1")) <> Trim(dtTemp.Rows(intRow - 1).Item("GroupName1")) OrElse Trim(dtTemp.Rows(intRow).Item("GroupName2")) <> Trim(dtTemp.Rows(intRow - 1).Item("GroupName2")))) Then
            Dim twoCellAnchor1 As New Xdr.TwoCellAnchor()

            Dim fromMarker1 As New Xdr.FromMarker()
            Dim columnId1 As New Xdr.ColumnId()
            columnId1.Text = "0"
            Dim columnOffset1 As New Xdr.ColumnOffset()
            columnOffset1.Text = "142875"
            Dim rowId1 As New Xdr.RowId()
            iRow1 += IIf(intRow = 0, iGroupCount + 4, 29 - (4 - iGroupCount) + dr.Length)
            rowId1.Text = iRow1
            Dim rowOffset1 As New Xdr.RowOffset()
            rowOffset1.Text = "180975"

            fromMarker1.Append(columnId1)
            fromMarker1.Append(columnOffset1)
            fromMarker1.Append(rowId1)
            fromMarker1.Append(rowOffset1)

            Dim toMarker1 As New Xdr.ToMarker()
            Dim columnId2 As New Xdr.ColumnId()
            columnId2.Text = "8"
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
              .Id = intRow + 1, _
              .Name = "Chart " & intRow + 1 _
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
              .Id = "rId" & intRow + 1 _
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
            'End If
            'If intRow = 3 Then Exit For
        Next
        drawingsPart1.WorksheetDrawing = worksheetDrawing1
    End Sub

    Private Sub AddChartPart(ByVal strSheetName As String, ByVal id As Integer, ByVal rowId As Integer, ByVal strTitle As String, ByVal intStartRow As Integer, _
                             ByVal intEndRow As Integer, ByVal dValue As Dictionary(Of String, List(Of String)))
        Dim worksheetpart As WorksheetPart = openXmlCommon.GetPart(xlsDoc, openXmlCommon.XlsPartType.WorkSheetPart, strSheetName)
        Dim drawPart As DrawingsPart = worksheetpart.GetPartsOfType(Of DrawingsPart)().FirstOrDefault
        Dim chartPart As ChartPart = drawPart.AddNewPart(Of ChartPart)("rId" & (id + 1).ToString)
        GenerateChartPartContent(chartPart, "Sheet1", strTitle, intStartRow, intEndRow, dValue)
    End Sub
    ' Generates content of chartPart1.
    Private Sub GenerateChartPartContent(ByVal chartPart1 As ChartPart, ByVal strSheetName As String, ByVal strChartTitle As String, ByVal iStartRow As Integer, ByVal iEndRow As Integer, _
                                         ByVal dValue As Dictionary(Of String, List(Of String)))
        Dim iCol, iC1, iC2 As Integer

        Dim chartSpace1 As New C.ChartSpace()
        chartSpace1.AddNamespaceDeclaration("c", "http://schemas.openxmlformats.org/drawingml/2006/chart")
        chartSpace1.AddNamespaceDeclaration("a", "http://schemas.openxmlformats.org/drawingml/2006/main")
        chartSpace1.AddNamespaceDeclaration("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")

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

        Dim editingLanguage1 As New C.EditingLanguage() With { _
         .Val = "en-US" _
        }

        Dim chart1 As New C.Chart()
        Dim roundedCorners As New C.RoundedCorners With {.Val = False}

        Dim autoTitleDeleted As New C.AutoTitleDeleted With {.Val = False}
        chart1.Append(autoTitleDeleted)

        Dim varyColor As New C.VaryColors With {.Val = dValue.Count > 2}


        Dim plotArea1 As New C.PlotArea()
        Dim layout1 As New C.Layout()

        Dim barChart1 As New C.BarChart()
        Dim barDirection1 As New C.BarDirection() With { _
         .Val = C.BarDirectionValues.Column _
        }
        Dim barGrouping1 As New C.BarGrouping() With { _
         .Val = C.BarGroupingValues.Clustered _
        }

        '-------------- ADD TITLE ----------------------
        If Trim(strChartTitle) <> "" Then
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
            text1.Text = strChartTitle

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
            chart1.Append(title1)
        End If
        '-----------------------------------------------


        '' ADD STRING TEXT
        iCol = 1
        For iLoop = 1 To dValue.Count - 1

            Dim barChartSeries1 As New C.BarChartSeries()
            Dim index1 As New C.Index() With { _
             .Val = iLoop - 1 _
            }
            Dim order1 As New C.Order() With { _
             .Val = iLoop - 1 _
            }
            Dim seriesText1 As New C.SeriesText()

            Dim stringReference1 As New C.StringReference()
            Dim formula1 As New C.Formula()
            iC1 += 2
            formula1.Text = strSheetName & "!$" & openXmlCommon.GetColumnNameFromIndex(iC1) & "$" & iStartRow 'B2

            Dim stringCache1 As New C.StringCache()
            Dim pointCount1 As New C.PointCount() With { _
             .Val = CType(1UI, UInt32Value) _
            }

            'If iLoop <> 0 Then
            Dim stringPoint1 As New C.StringPoint() With { _
             .Index = CType(0UI, UInt32Value) _
            }
            Dim numericValue1 As New C.NumericValue()
            numericValue1.Text = dValue.Keys(iLoop) 'Critical,Major,Minor

            stringPoint1.Append(numericValue1)

            stringCache1.Append(pointCount1)
            stringCache1.Append(stringPoint1)
            'End If

            stringReference1.Append(formula1)
            stringReference1.Append(stringCache1)
            seriesText1.Append(stringReference1)


            Dim categoryAxisData1 As New C.CategoryAxisData()

            Dim stringReference2 As New C.StringReference()
            Dim formula2 As New C.Formula()
            formula2.Text = strSheetName & "!$" & openXmlCommon.GetColumnNameFromIndex(iCol) & "$" & iStartRow + 1 & ":$" & openXmlCommon.GetColumnNameFromIndex(iCol) & "$" & iEndRow - 1

            Dim lstCatAxis As List(Of String) = dValue("CatAxis")

            Dim stringCache2 As New C.StringCache()
            Dim pointCount2 As New C.PointCount() With { _
             .Val = lstCatAxis.Count _
            }
            stringCache2.Append(pointCount2)

            For i = 0 To lstCatAxis.Count - 1
                Dim strPoint1 As New C.StringPoint() With { _
                        .Index = i _
                       }
                Dim numVal1 As New C.NumericValue()
                numVal1.Text = lstCatAxis(i)
                strPoint1.Append(numVal1)
                stringCache2.Append(strPoint1)
            Next

            stringReference2.Append(formula2)
            stringReference2.Append(stringCache2)

            categoryAxisData1.Append(stringReference2)

            'If iLoop <> 0 Then
            If iLoop = 1 Then iC2 = iCol + 1 Else iC2 += 2

            Dim values1 As New C.Values()

            Dim numberReference1 As New C.NumberReference()
            Dim formula3 As New C.Formula()
            formula3.Text = strSheetName & "!$" & openXmlCommon.GetColumnNameFromIndex(iC2) & "$" & iStartRow + 1 & ":$" & openXmlCommon.GetColumnNameFromIndex(iC2) & "$" & iEndRow - 1

            Dim numberingCache1 As New C.NumberingCache()
            Dim formatCode1 As New C.FormatCode()
            formatCode1.Text = "#,##0"

            Dim lst As New List(Of String)
            lst = dValue(dValue.Keys(iLoop))

            Dim pointCount3 As New C.PointCount() With { _
             .Val = lst.Count _
            }

            numberingCache1.Append(formatCode1)
            numberingCache1.Append(pointCount3)

            For i = 0 To lst.Count - 1
                Dim numericPoint1 As New C.NumericPoint() With { _
                        .Index = i _
                       }
                Dim numericValue22 As New C.NumericValue()
                numericValue22.Text = lst(i)
                numericPoint1.Append(numericValue22)
                numberingCache1.Append(numericPoint1)

            Next

            numberReference1.Append(formula3)
            numberReference1.Append(numberingCache1)

            values1.Append(numberReference1)
            'End If

            barChartSeries1.Append(index1)
            barChartSeries1.Append(order1)
            barChartSeries1.Append(seriesText1)
            barChartSeries1.Append(categoryAxisData1)
            barChartSeries1.Append(values1)
            barChart1.Append(barChartSeries1)

        Next

        Dim axisId1 As New C.AxisId() With { _
         .Val = CType(110949120UI, UInt32Value) _
        }
        Dim axisId2 As New C.AxisId() With { _
         .Val = CType(116619520UI, UInt32Value) _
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

        barChart1.Append(barDirection1)
        barChart1.Append(barGrouping1)
        barChart1.Append(varyColor)
        barChart1.Append(axisId1)
        barChart1.Append(dataLabels1)
        barChart1.Append(axisId2)

        Dim categoryAxis1 As New C.CategoryAxis()
        Dim axisId3 As New C.AxisId() With { _
         .Val = CType(110949120UI, UInt32Value) _
        }

        Dim scaling1 As New C.Scaling()
        Dim orientation1 As New C.Orientation() With { _
         .Val = C.OrientationValues.MinMax _
        }

        scaling1.Append(orientation1)
        Dim del As New C.Delete With {.Val = False}

        Dim majorTickMark1 As New C.MajorTickMark With {.Val = C.TickMarkValues.Outside}
        Dim minorTickMark1 As New C.MinorTickMark With {.Val = C.TickMarkValues.None}

        Dim axisPosition1 As New C.AxisPosition() With { _
         .Val = C.AxisPositionValues.Bottom _
        }
        Dim tickLabelPosition1 As New C.TickLabelPosition() With { _
         .Val = C.TickLabelPositionValues.NextTo _
        }
        Dim crossingAxis1 As New C.CrossingAxis() With { _
         .Val = CType(116619520UI, UInt32Value) _
        }
        Dim crosses1 As New C.Crosses() With { _
         .Val = C.CrossesValues.AutoZero _
        }
        Dim autoLabeled1 As New C.AutoLabeled() With { _
         .Val = True _
        }
        Dim labelAlignment1 As New C.LabelAlignment() With { _
         .Val = C.LabelAlignmentValues.Center _
        }
        Dim labelOffset1 As New C.LabelOffset() With { _
         .Val = CType(100UI, UInt16Value) _
        }
        Dim noMultiLevelLabels1 As New C.NoMultiLevelLabels With {.Val = False}

        categoryAxis1.Append(axisId3)
        categoryAxis1.Append(scaling1)
        categoryAxis1.Append(del)
        categoryAxis1.Append(axisPosition1)
        categoryAxis1.Append(majorTickMark1)
        categoryAxis1.Append(minorTickMark1)
        categoryAxis1.Append(tickLabelPosition1)
        categoryAxis1.Append(crossingAxis1)
        categoryAxis1.Append(crosses1)
        categoryAxis1.Append(autoLabeled1)
        categoryAxis1.Append(labelAlignment1)
        categoryAxis1.Append(labelOffset1)
        categoryAxis1.Append(noMultiLevelLabels1)

        Dim valueAxis1 As New C.ValueAxis()
        Dim axisId4 As New C.AxisId() With { _
         .Val = CType(116619520UI, UInt32Value) _
        }

        Dim scaling2 As New C.Scaling()
        Dim orientation2 As New C.Orientation() With { _
         .Val = C.OrientationValues.MinMax _
        }

        scaling2.Append(orientation2)

        Dim delete2 As New C.Delete With {.Val = False}


        Dim axisPosition2 As New C.AxisPosition() With { _
         .Val = C.AxisPositionValues.Left _
        }
        Dim majorGridlines1 As New C.MajorGridlines()
        Dim numberingFormat1 As New C.NumberingFormat() With { _
         .FormatCode = "#,##0", _
         .SourceLinked = True _
        }
        Dim majorTickMark2 As New C.MajorTickMark With {.Val = C.TickMarkValues.Outside}
        Dim minorTickMark2 As New C.MinorTickMark With {.Val = C.TickMarkValues.None}
        Dim tickLabelPosition2 As New C.TickLabelPosition() With { _
         .Val = C.TickLabelPositionValues.NextTo _
        }
        Dim crossingAxis2 As New C.CrossingAxis() With { _
         .Val = CType(110949120UI, UInt32Value) _
        }
        Dim crosses2 As New C.Crosses() With { _
         .Val = C.CrossesValues.AutoZero _
        }
        Dim crossBetween1 As New C.CrossBetween() With { _
         .Val = C.CrossBetweenValues.Between _
        }

        valueAxis1.Append(axisId4)
        valueAxis1.Append(scaling2)
        valueAxis1.Append(delete2)
        valueAxis1.Append(axisPosition2)
        valueAxis1.Append(majorGridlines1)
        valueAxis1.Append(numberingFormat1)
        valueAxis1.Append(majorTickMark2)
        valueAxis1.Append(minorTickMark2)
        valueAxis1.Append(tickLabelPosition2)
        valueAxis1.Append(crossingAxis2)
        valueAxis1.Append(crosses2)
        valueAxis1.Append(crossBetween1)

        plotArea1.Append(layout1)
        plotArea1.Append(barChart1)
        plotArea1.Append(categoryAxis1)
        plotArea1.Append(valueAxis1)

        If dValue.Count > 2 Then
            Dim legend1 As New C.Legend()
            Dim legendPosition1 As New C.LegendPosition() With { _
             .Val = C.LegendPositionValues.Right _
            }
            Dim layout2 As New C.Layout()
            Dim overlay2 As New C.Overlay() With { _
            .Val = False _
          }
            legend1.Append(legendPosition1)
            legend1.Append(layout2)
            legend1.Append(overlay2)
            chart1.Append(legend1)
        End If

        Dim plotVisibleOnly1 As New C.PlotVisibleOnly() With { _
         .Val = True _
        }

        chart1.Append(plotArea1)

        chart1.Append(plotVisibleOnly1)

        Dim printSettings1 As New C.PrintSettings()
        Dim headerFooter1 As New C.HeaderFooter()
        Dim pageMargins1 As New C.PageMargins() With { _
         .Left = 0.7, _
         .Right = 0.7, _
         .Top = 0.75, _
         .Bottom = 0.75, _
         .Header = 0.3, _
         .Footer = 0.3 _
        }
        Dim pageSetup1 As New C.PageSetup()

        printSettings1.Append(headerFooter1)
        printSettings1.Append(pageMargins1)
        printSettings1.Append(pageSetup1)

        chartSpace1.Append(roundedCorners)
        chartSpace1.Append(editingLanguage1)
        chartSpace1.Append(chart1)
        chartSpace1.Append(printSettings1)
        chartSpace1.Append(alternateContent1)

        chartPart1.ChartSpace = chartSpace1
    End Sub

    Private Function GetReference(ByVal strSheetName As String, ByVal iRow As Integer) As String
        Dim strValue As String
        Dim iCol As Integer = 1
        iRow += iGroupCount + 1

        For intLoop = 0 To arrInclude.Length - 1
            strValue &= IIf(Trim(strValue) <> "", ",", "(") & strSheetName & "!$" & openXmlCommon.GetColumnNameFromIndex(iCol) & "$" & iRow
            If iCol = 1 Then : iCol += 1
            Else : iCol += 2
            End If
        Next
        strValue &= IIf(Trim(strValue) <> "", ")", "")

        Return strValue
    End Function

#End Region

End Class
