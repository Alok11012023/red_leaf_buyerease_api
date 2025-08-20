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


Public Class InspectionPeriodicSummary
    Private MISReportFx As MISReports
    Private dsReport As DataSet
    Private dtTemp, dtTempInspDtl, dtTempPOTnADtl, dtTempComplDtl, dtCol As DataTable
    Public CommonFxn As CommonLayer.Common
    Public FrontObject As BuyerEaseBH.FrontCommon

    Private openXmlCommon As OpenXMLCommon
    Private xlsDoc As SpreadsheetDocument

    Private ReportType, arrParamString(), arrParamText(), arrMoreParamInfo(), strXCaption(2), strXValue(2), strXValueIDs(2), strXValueSeq(2), strXValueIdx(2), strXValueSelIdx(2), strRowDataString As String
    Private strJoinON, strAddOnWhere, strSpecialSelCriteria, strValueFormat, strRepCurrSymbol, strValue, arrInclude(), strSheetName As String
    Private intReportLevel, j, intShow, iDataMode As Int16
    Private dtDate1, dtDate2 As Date
    Private bColumns(3), IsInspection, IsPOTnA, IsCompliance, blnPrintDetail As Boolean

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

        ' ---- Populate Include --------------------------------------
        strValue = ""
        If Val(arrParamString(61)) > 0 Then bColumns(0) = True : strValue &= IIf(String.IsNullOrEmpty(strValue), "", "|") & "Accepted (Done)"
        If Val(arrParamString(62)) > 0 Then bColumns(1) = True : strValue &= IIf(String.IsNullOrEmpty(strValue), "", "|") & "Rejected (Pending)"
        If Val(arrParamString(63)) > 0 Then bColumns(2) = True : strValue &= IIf(String.IsNullOrEmpty(strValue), "", "|") & "Aborted (Overdue)"
        If Val(arrParamString(64)) > 0 OrElse String.IsNullOrEmpty(strValue) Then bColumns(3) = True : strValue &= IIf(String.IsNullOrEmpty(strValue), "", "|") & "Total"
        arrInclude = Split(strValue, "|")

        iDataMode = 0                                 ' 0~Count Only|1~Count & Percentage|2~Percentage Only
        If Val(arrParamString(65)) > 0 AndAlso Val(arrParamString(66)) > 0 Then
            iDataMode = 1
        ElseIf Val(arrParamString(65)) < 1 AndAlso Val(arrParamString(66)) > 0 Then
            iDataMode = 2
        End If
        ' ------------------------------------------------------------

        ' ------- Check If Detailed Or Summary -----------------------
        blnPrintDetail = Val(arrParamString(38)) > 5
        If blnPrintDetail Then MISReportFx.blnHasGraph = False
        ' ------------------------------------------------------------

        ' -- Identify Data To Include --------------------------------
        IsInspection = True : IsPOTnA = True : IsCompliance = True

        If Trim(arrParamString(110)) <> "" Then
            If InStr(arrParamString(110), "(INS)") < 1 Then IsInspection = False
            If InStr(arrParamString(110), "(TNA)") < 1 Then IsPOTnA = False
            If InStr(arrParamString(110), "(COMP)") < 1 Then IsCompliance = False
        End If
        ' ------------------------------------------------------------

        ' -- Set Additional Filter Criteria --------------------------
        'strAddOnWhere = GetAdditionalCriteria()
        ' ------------------------------------------------------------
        ' =========================================================================================================
    End Sub

    Public Sub GenerateMISReport()
        Dim strQry As String

        ' ============== Fetch Data ======================================================================
        MISReportFx.ProcessMessage = "Retrieving Data.."

        ' ---- Build Query ----------------------------------------------
        strQry = BuildQuery()
        ' ---------------------------------------------------------------

        ' -- Execute Query ----------------------------------------------
        Try
            dsReport = MISReportFx.CommonFxn.GetData(strQry)
            dtTemp = dsReport.Tables(0)

            If blnPrintDetail Then
            Else
                dtCol = dtTemp.DefaultView.ToTable(True, "YDateStart", "YDateEnd")
                dtCol.DefaultView.Sort = "YDateStart ASC"
                dtCol = dtCol.DefaultView.ToTable()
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

        ' -- Generate Graph ---------------------------------------------
        If MISReportFx.OpenMode = 11 Then
            GenareteGraph()
            MISReportFx.Status = MISReports.enumStatus.Completed
            Exit Sub
        End If
        ' ---------------------------------------------------------------

        ' -- Generate Report --------------------------------------------
        If blnPrintDetail Then
            GenerateDetail(MISReportFx.OpenMode)
        Else : GenerateSummary(MISReportFx.OpenMode)
        End If

        ' ---------------------------------------------------------------

        ' -- Build Selection Criteria String -------------------------------
        strValue = BuildSelectionCriteriaMIS()
        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        ' ------------------------------------------------------------------

    End Sub

#Region " Summary & Statistics "
    Private Sub GenerateSummary(ByVal intMode As Integer)
        ' -- Format Report ----------------------------------------------
        Dim strColumnHeading, strValue As String
        Dim i, j, k, intT1Count, intT2Count, intGroup3Count, intColCount As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strShow, strAnchorDetail, strGroupString As String
        Dim blnGroup1Printed, blnGroup2Printed As Boolean

        Dim dblVal As Double
        Dim dblT3Accepted(), dblT3Rejected(), dblT3Aborted() As Double
        Dim dblT2Accepted(), dblT2Rejected(), dblT2Aborted() As Double
        Dim dblT1Accepted(), dblT1Rejected(), dblT1Aborted() As Double
        Dim dblGAccepted(), dblGRejected(), dblGAborted() As Double
        Dim drCol() As DataRow
        Dim dtSome1, dtSome2 As Date

        FormatReportColumn064(intMode, intColCount)

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 AndAlso InStr("__6__8__", "_" & Val(intMode) & "_") < 1 Then
            MISReportFx.PutValue(intMode, "<tr>")
            MISReportFx.PutValue(intMode, "<td align='Middle' colspan='" & (intColCount + 3) & "' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(intMode, "</tr>")
            MISReportFx.PutValue(intMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------

        i = 0 : j = 0 : ReDim dblGAccepted(dtCol.Rows.Count) : ReDim dblGRejected(dtCol.Rows.Count) : ReDim dblGAborted(dtCol.Rows.Count)
        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : blnGroup1Printed = False
            intT1Count = 0 : ReDim dblT1Accepted(dtCol.Rows.Count) : ReDim dblT1Rejected(dtCol.Rows.Count) : ReDim dblT1Aborted(dtCol.Rows.Count)

            Do While i < dtTemp.Rows.Count AndAlso Trim(strGroupID1) = Trim(dtTemp.Rows(i).Item("GroupID1"))            ' Group 2 Loop
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : blnGroup2Printed = False
                intT2Count = 0 : ReDim dblT2Accepted(dtCol.Rows.Count) : ReDim dblT2Rejected(dtCol.Rows.Count) : ReDim dblT2Aborted(dtCol.Rows.Count)
                intGroup3Count = dtTemp.Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ").Length

                While i < dtTemp.Rows.Count AndAlso Trim(strGroupID1) = Trim(dtTemp.Rows(i).Item("GroupID1")) AndAlso Trim(strGroupID2) = Trim(dtTemp.Rows(i).Item("GroupID2"))     ' Detail Loop
                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))
                    ReDim dblT3Accepted(dtCol.Rows.Count) : ReDim dblT3Rejected(dtCol.Rows.Count) : ReDim dblT3Aborted(dtCol.Rows.Count)
                    ' ---- Get Values into Variables ------------------------------------------

                    For k = 0 To dtCol.Rows.Count - 1
                        '-----End date range ----------------------------
                        drCol = dtTemp.Select(" GroupID1 = '" & strGroupID1 & "' " _
                            & " And GroupID2 = '" & strGroupID2 & "' " _
                            & " And GroupID3 = '" & strGroupID3 & "' " _
                            & " And YDateStart = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart")) & "' " _
                            & " And YDateEnd = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd")) & "' ")

                        If drCol.Length > 0 Then
                            dblT3Accepted(k) = Val(drCol(0).Item("InspectionAccepted"))
                            dblT3Accepted(dtCol.Rows.Count) += Val(dblT3Accepted(k))
                            dblT2Accepted(k) += Val(dblT3Accepted(k)) : dblT1Accepted(k) += Val(dblT3Accepted(k)) : dblGAccepted(k) += Val(dblT3Accepted(k))
                            dblT2Accepted(dtCol.Rows.Count) += Val(dblT3Accepted(k)) : dblT1Accepted(dtCol.Rows.Count) += Val(dblT3Accepted(k)) : dblGAccepted(dtCol.Rows.Count) += Val(dblT3Accepted(k))

                            dblT3Rejected(k) = Val(drCol(0).Item("InspectionRejected"))
                            dblT3Rejected(dtCol.Rows.Count) += Val(dblT3Rejected(k))
                            dblT2Rejected(k) += Val(dblT3Rejected(k)) : dblT1Rejected(k) += Val(dblT3Rejected(k)) : dblGRejected(k) += Val(dblT3Rejected(k))
                            dblT2Rejected(dtCol.Rows.Count) += Val(dblT3Rejected(k)) : dblT1Rejected(dtCol.Rows.Count) += Val(dblT3Rejected(k)) : dblGRejected(dtCol.Rows.Count) += Val(dblT3Rejected(k))

                            dblT3Aborted(k) = Val(drCol(0).Item("InspectionAborted"))
                            dblT3Aborted(dtCol.Rows.Count) += Val(dblT3Aborted(k))
                            dblT2Aborted(k) += Val(dblT3Aborted(k)) : dblT1Aborted(k) += Val(dblT3Aborted(k)) : dblGAborted(k) += Val(dblT3Aborted(k))
                            dblT2Aborted(dtCol.Rows.Count) += Val(dblT3Aborted(k)) : dblT1Aborted(dtCol.Rows.Count) += Val(dblT3Aborted(k)) : dblGAborted(dtCol.Rows.Count) += Val(dblT3Aborted(k))
                        End If
                    Next
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 1 -----------------------------------------------
                    If Trim(strGroupID1) <> "" And Not blnGroup1Printed Then
                        MISReportFx.PutValue(intMode, "<tr class='yellow'>")
                        MISReportFx.PutValue(intMode, "<td colspan='3' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver questions Bold'>" & Trim(strGroupName1) & "</td>")
                        MISReportFx.PutValue(intMode, "<td align='left' valign='top' colspan ='" & intColCount & "' class='BorderRightSilver BorderTopSilver questions Bold'>&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "</tr>")
                        blnGroup1Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 2 -----------------------------------------------
                    If Trim(strGroupID2) <> "" And Not blnGroup2Printed And intGroup3Count > 1 Then
                        MISReportFx.PutValue(intMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                        MISReportFx.PutValue(intMode, "<td align='left' valign='top' class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td colspan='2' align='left' valign='top' class='BorderRight " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>" & Trim(strGroupName2) & "</td>")
                        MISReportFx.PutValue(intMode, "<td align='left' valign='top'  colspan ='" & intColCount & "' class='BorderRightSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "</tr>")
                        blnGroup2Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Details ------------------------------------------------------
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3)
                    strAnchorDetail = GetAnchorString(strGroupString, intReportLevel > 2)

                    MISReportFx.PutValue(intMode, "<tr>")
                    If intGroup3Count > 1 Then
                        MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questions'>" & strAnchorDetail & IIf(Trim(dtTemp.Rows(i).Item("GroupID3")) = "", Trim(dtTemp.Rows(i).Item("GroupName2")), Trim(dtTemp.Rows(i).Item("GroupName3"))) & "</a>&nbsp;</td>")
                    Else
                        MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td colspan='2' width='38%' align='left' valign='top' class='" & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchorDetail _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName2"))) _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "" Or Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", " - ") _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName3"))) _
                            & "</a>&nbsp;</td>")
                    End If
                    PrintSummaryRow(strGroupString, dblT3Accepted, dblT3Rejected, dblT3Aborted, IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop"))
                    MISReportFx.PutValue(intMode, "</tr>")
                    ' -------------------------------------------------------------------------

                    ' ---- Skip Records -------------------------------------------------------
                    Do While i < dtTemp.Rows.Count AndAlso Trim(strGroupID1) = Trim(dtTemp.Rows(i).Item("GroupID1")) AndAlso Trim(strGroupID2) = Trim(dtTemp.Rows(i).Item("GroupID2")) AndAlso Trim(strGroupID3) = Trim(dtTemp.Rows(i).Item("GroupID3"))            ' Detail Loop
                        i += 1
                    Loop
                    intT2Count += 1
                    ' -------------------------------------------------------------------------
                End While       ' Detail Loop
                '' ---- Print Group 2 Footer - Totals --------------------------------------
                If Trim(strGroupName2) <> "" And intT2Count > 1 Then
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2)
                    strAnchorDetail = GetAnchorString(strGroupString, intReportLevel > 2)

                    MISReportFx.PutValue(intMode, "<tr " & IIf(intReportLevel < 3, "class='yellow Bold'", "") & ">")
                    MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(intMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchorDetail & "Sub Total</a>&nbsp;</td>")

                    PrintSummaryRow(strGroupString, dblT2Accepted, dblT2Rejected, dblT2Aborted, IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop"))
                    MISReportFx.PutValue(intMode, "</tr>")
                End If

                intT1Count += 1
                ' -------------------------------------------------------------------------
            Loop       ' Group Loop
            ' ---- Print Group 1 Footer - Totals --------------------------------------
            If Trim(strGroupName1) <> "" And intT1Count > 1 Then
                strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1)
                strAnchorDetail = GetAnchorString(strGroupString, intReportLevel > 2)

                MISReportFx.PutValue(intMode, "<tr class='yellow'>")
                MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                MISReportFx.PutValue(intMode, "<td colspan='2' width='38%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchorDetail & "Total</a>&nbsp;</td>")

                PrintSummaryRow(strGroupString, dblT1Accepted, dblT1Rejected, dblT1Aborted, "Bold " & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop"))
                MISReportFx.PutValue(intMode, "</tr>")
            End If
            '' -------------------------------------------------------------------------
        End While       ' Group Loop

        ' ---- Print Summary - Grand Totals ---------------------------------------
        strGroupString = ""
        strAnchorDetail = GetAnchorString(strGroupString, intReportLevel > 2)
        MISReportFx.PutValue(intMode, "<tr class='silver'>")
        MISReportFx.PutValue(intMode, "<td colspan='3' width='40%' align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & strAnchorDetail & "Grand Total</a>&nbsp;</td>")
        PrintSummaryRow(strGroupString, dblGAccepted, dblGRejected, dblGAborted, "Bold BorderTopSilver BorderBottomSilver")
        MISReportFx.PutValue(intMode, "</tr>")
        MISReportFx.PutValue(intMode, "</table><br /><br /><br />")
        ' -------------------------------------------------------------------------

    End Sub
    Private Function PrintSummaryRow(ByVal sGroupString As String, ByVal dCol0() As Double, ByVal dCol1() As Double, ByVal dCol2() As Double, ByVal sClass As String)
        Dim k As Integer
        Dim dVal, dTotal, dPer As Double
        Dim strAnchorDetail As String
        For k = 0 To dtCol.Rows.Count

            If k < dtCol.Rows.Count Then
                sGroupString &= "|2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart"), MISReportFx.DateFormat) _
                    & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd"), MISReportFx.DateFormat)
            Else
                sGroupString &= "|2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(0).Item("YDateStart"), MISReportFx.DateFormat) _
                    & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(dtCol.Rows.Count - 1).Item("YDateEnd"), MISReportFx.DateFormat)
            End If
            '' strAnchorDetail = GetAnchorString(sGroupString, True)

            '' Total 
            dTotal = Val(dCol0(k)) + Val(dCol1(k)) + Val(dCol2(k))

            '' Accepted
            If bColumns(0) Then
                dVal = Val(dCol0(k)) : strValue = GetAnchorString(sGroupString & "|61~1|62~0|63~0|64~0", True) '' strValue = Replace(strAnchorDetail, "$$STATUS$$", "996")
                If iDataMode < 2 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='right' valign='top' class='" & sClass & " BorderRight questions'>&nbsp;" & IIf(dVal > 0, strValue & Microsoft.VisualBasic.Format(dVal, "##,##0") & "</a>", "") & "&nbsp;</td>")

                If iDataMode > 0 Then
                    dPer = 0 : If dVal > 0 AndAlso dTotal > 0 Then dPer = (dVal * 100) / dTotal
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='right' valign='top' class='" & sClass & " BorderRight questions'>&nbsp;" & IIf(dPer > 0, strValue & Microsoft.VisualBasic.Format(dPer, "##,##0.00") & "%</a>", "") & "&nbsp;</td>")
                End If
            End If

            '' Rejected
            If bColumns(1) Then
                dVal = Val(dCol1(k)) : strValue = GetAnchorString(sGroupString & "|61~0|62~1|63~0|64~0", True) '' strValue = Replace(strAnchorDetail, "$$STATUS$$", "995")
                If iDataMode < 2 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='right' valign='top' class='" & sClass & " BorderRight questions'>&nbsp;" & IIf(dVal > 0, strValue & Microsoft.VisualBasic.Format(dVal, "##,##0") & "</a>", "") & "&nbsp;</td>")

                If iDataMode > 0 Then
                    dPer = 0 : If dVal > 0 AndAlso dTotal > 0 Then dPer = (dVal * 100) / dTotal
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='right' valign='top' class='" & sClass & " BorderRight questions'>&nbsp;" & IIf(dPer > 0, strValue & Microsoft.VisualBasic.Format(dPer, "##,##0.00") & "%</a>", "") & "&nbsp;</td>")
                End If
            End If

            '' Aborted
            If bColumns(2) Then
                dVal = Val(dCol2(k)) : strValue = GetAnchorString(sGroupString & "|61~0|62~0|63~1|64~0", True) '' strValue = Replace(strAnchorDetail, "$$STATUS$$", "20")
                If iDataMode < 2 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='right' valign='top' class='" & sClass & " BorderRight questions'>&nbsp;" & IIf(dVal > 0, strValue & Microsoft.VisualBasic.Format(dVal, "##,##0") & "</a>", "") & "&nbsp;</td>")

                If iDataMode > 0 Then
                    dPer = 0 : If dVal > 0 AndAlso dTotal > 0 Then dPer = (dVal * 100) / dTotal
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='right' valign='top' class='" & sClass & " BorderRight questions'>&nbsp;" & IIf(dPer > 0, strValue & Microsoft.VisualBasic.Format(dPer, "##,##0.00") & "%</a>", "") & "&nbsp;</td>")
                End If
            End If

            '' Total
            If bColumns(3) Then
                dVal = dTotal : strValue = GetAnchorString(sGroupString & "|61~0|62~0|63~0|64~1", True) '' strValue = Replace(strAnchorDetail, "$$STATUS$$", "994")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='right' valign='top' class='" & sClass & " BorderRight questions'>&nbsp;" & IIf(dVal > 0, strValue & Microsoft.VisualBasic.Format(dVal, "##,##0") & "</a>", "") & "&nbsp;</td>")
            End If

        Next

    End Function
    Private Function GetAnchorString(ByVal ReplaceStringValue As String, Optional ByVal Detail As Boolean = True) As String
        Dim strAnchorString, strDrillParamInfo, strDrillParamText, strDrillFullText, strPrefixActivity() As String

        If MISReportFx.OpenMode > 5 Then Return ""

        strPrefixActivity = ("(INS)|(TNA)|(COMP)").Split("|")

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
        If Detail Then ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") & "38~" & IIf(Detail, 7, 0)
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        'strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & IIf(Detail, "7", "0") & Chr(34) & ", " _
        '        & Chr(34) & MISReportFx.RepID & Chr(34) & ", " _
        '        & Chr(34) & MISReportFx.OptionID & Chr(34) & ", " _
        '        & Chr(34) & Replace(Replace(strDrillParamInfo, "#", "%23"), "&", "%26") & Chr(34) & ", " _
        '        & Chr(34) & Replace(Replace(strDrillParamText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
        '        & Chr(34) & Replace(Replace(strDrillFullText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
        '        & Chr(34) & Replace(Replace(strRowDataString, "#", "%23"), "&", "%26") & Chr(34) & ")' >"
        strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & IIf(Detail, "7", "0") & Chr(34) & ", " _
                      & Chr(34) & MISReportFx.RepID & Chr(34) & ", " _
                      & Chr(34) & MISReportFx.OptionID & Chr(34) & ", " _
                      & Chr(34) & FrontObject.FixURL(strDrillParamInfo, False) & Chr(34) & ", " _
                      & Chr(34) & FrontObject.FixURL(strDrillParamText, False) & Chr(34) & ", " _
                      & Chr(34) & FrontObject.FixURL(strDrillFullText, False) & Chr(34) & ", " _
                      & Chr(34) & FrontObject.FixURL(strRowDataString, False) & Chr(34) & ")' >"
        'End If
        ' -------------------------------------------------------------------------

        Return strAnchorString
    End Function

    Public Sub FormatReportColumn064(ByVal intMode As Integer, ByRef intColCount As Integer)
        Dim intCol, intCol2, iColCount As Integer
        Dim strValue, strRow3, strColumnHeading As String
        Dim dtSome1, dtSome2 As Date

        '--- Make Column Heading ------------------------------------------
        strColumnHeading = "" : strValue = ""
        If Trim(strXCaption(0)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(2))
        strValue = "Inspections " & IIf(arrInclude.Length < 2, "(" & Trim(arrInclude(0)) & ") ", "") & "Count"
        '------------------------------------------------------------------

        '--- Row 1 --------------------------------------------------------
        iColCount = arrInclude.Length * IIf(iDataMode = 1, 2, 1)
        intColCount = (dtCol.Rows.Count + 1) * (iColCount - IIf(iDataMode = 1 AndAlso bColumns(3), 1, 0))

        MISReportFx.PutValue(intMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td colspan='3' rowspan='" & IIf(arrInclude.Length < 2, "2", "3") & "' width='40%' align='center' valign='middle' class='silver BorderLeftSilver BorderTopSilver BorderRightWhite questext2 Bold'>" & strColumnHeading & "&nbsp;</td>")
        MISReportFx.PutValue(intMode, "<td colspan='" & intColCount & "' width='60%' align='center' valign='middle' class='silver BorderTopSilver BorderRightSilver questext2 Bold'>" & strValue & "</td>")
        MISReportFx.PutValue(intMode, "</tr>")
        '------------------------------------------------------------------

        '--- Row 2 --------------------------------------------------------
        MISReportFx.PutValue(intMode, "<tr>") : strRow3 = "<tr>"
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

            iColCount = (arrInclude.Length * IIf(iDataMode = 1, 2, 1))
            If iDataMode = 1 AndAlso bColumns(3) Then iColCount -= 1
            MISReportFx.PutValue(intMode, "<td colspan='" & iColCount & "' align='center' valign='middle' class='silver BorderTopWhite " & IIf(intCol = dtCol.Rows.Count, "BorderRightSilver", "BorderRightWhite") & " questext2 Bold'>" & strValue & "</td>")
            For intCol2 = 0 To arrInclude.Length - 1
                iColCount = IIf(iDataMode = 1 AndAlso Trim(arrInclude(intCol2)) <> "Total", 2, 1)
                strRow3 &= "<td colspan='" & iColCount & "' align='center' valign='middle' class='silver BorderTopWhite " & IIf(intCol = dtCol.Rows.Count AndAlso intCol2 = arrInclude.Length - 1, "BorderRightSilver", "BorderRightWhite") & " questext2 Bold'>" & Trim(arrInclude(intCol2)) & "</td>"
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

#Region " Detail Report "
    Private Sub GenerateDetail(ByVal intMode As Integer)
        ' -- Format Report ----------------------------------------------
        Dim strValue As String
        Dim i, intColCount As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strGroupID4, strGroupName4, sPOString, sItemString, strAnchorDetail As String
        Dim blnGroup1Printed, blnGroup2Printed, blnGroup3Printed As Boolean
        Dim drDtl As DataRow

        FormatDetailColumn(intMode, intColCount)

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 AndAlso InStr("__6__8__", "_" & Val(intMode) & "_") < 1 Then
            MISReportFx.PutValue(intMode, "<tr>")
            MISReportFx.PutValue(intMode, "<td align='Middle' colspan='" & (intColCount + 3) & "' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(intMode, "</tr>")
            MISReportFx.PutValue(intMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------

        i = 0
        While i < dtTemp.Rows.Count             ' Group 1 Loop

            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : strGroupID3 = "" : strGroupName3 = "" : strGroupID4 = "" : strGroupName4 = ""
            blnGroup1Printed = False

            Do While i < dtTemp.Rows.Count AndAlso Trim(strGroupID1) = Trim(dtTemp.Rows(i).Item("GroupID1"))        ' Group 2 Loop


                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : strGroupID4 = "" : strGroupName4 = ""
                blnGroup2Printed = False

                While i < dtTemp.Rows.Count AndAlso Trim(strGroupID1) = Trim(dtTemp.Rows(i).Item("GroupID1")) AndAlso Trim(strGroupID2) = Trim(dtTemp.Rows(i).Item("GroupID2"))   ' Group 3 Loop
                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))
                    strGroupID4 = "" : strGroupName4 = "" : blnGroup3Printed = False

                    Do While i < dtTemp.Rows.Count AndAlso Trim(strGroupID1) = Trim(dtTemp.Rows(i).Item("GroupID1")) AndAlso Trim(strGroupID2) = Trim(dtTemp.Rows(i).Item("GroupID2")) AndAlso Trim(strGroupID3) = Trim(dtTemp.Rows(i).Item("GroupID3"))             ' Row IDLoop
                        strGroupID4 = Val(dtTemp.Rows(i).Item("RecType")) & "|" & Trim(dtTemp.Rows(i).Item("RowID"))
                        strGroupName4 = Trim(dtTemp.Rows(i).Item("Activity"))
                        sPOString = "" : sItemString = ""
                        drDtl = dtTemp.Rows(i)
                        If Val(drDtl.Item("RecType")) > 0 Or True Then sPOString = Trim(drDtl.Item("PONo")) : sItemString = Trim(drDtl.Item("ItemNo"))

                        ' ---- Build PO No & Item Ref String --------------------------------------
                        While i < dtTemp.Rows.Count AndAlso Trim(strGroupID1) = Trim(dtTemp.Rows(i).Item("GroupID1")) AndAlso Trim(strGroupID2) = Trim(dtTemp.Rows(i).Item("GroupID2")) _
                            AndAlso Trim(strGroupID3) = Trim(dtTemp.Rows(i).Item("GroupID3")) AndAlso Trim(strGroupID4) = Val(dtTemp.Rows(i).Item("RecType")) & "|" & Trim(dtTemp.Rows(i).Item("RowID"))

                            If InStr("|" & Trim(drDtl.Item("PONo")) & "|", sPOString) < 1 Then sPOString &= "|" & Trim(drDtl.Item("PONo")) & "|"
                            If InStr("|" & Trim(drDtl.Item("ItemNo")) & "|", sItemString) < 1 Then sItemString &= "|" & Trim(drDtl.Item("ItemNo")) & "|"
                            i += 1
                        End While
                        sPOString = Replace(Replace(sPOString, "||", ","), "", "")
                        sItemString = Replace(Replace(sItemString, "||", ","), "", "")
                        ' -------------------------------------------------------------------------

                        ' ---- Print Group Header 1 -----------------------------------------------
                        If Trim(strGroupID1) <> "" And Not blnGroup1Printed Then
                            MISReportFx.PutValue(intMode, "<tr class='yellow'>")
                            MISReportFx.PutValue(intMode, "<td colspan='4' width='30%' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver questext2 Bold'>" & Trim(strGroupName1) & "</td>")
                            MISReportFx.PutValue(intMode, "<td align='left' valign='top' colspan ='" & intColCount & "' class='BorderRightSilver BorderTopSilver questext2 Bold'>&nbsp;</td>")
                            MISReportFx.PutValue(intMode, "</tr>")
                            blnGroup1Printed = True
                        End If
                        ' -------------------------------------------------------------------------

                        ' ---- Print Group Header 2 -----------------------------------------------
                        If Trim(strGroupID2) <> "" And Not blnGroup2Printed Then
                            MISReportFx.PutValue(intMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                            MISReportFx.PutValue(intMode, "<td align='left' valign='top' class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(intMode, "<td colspan='3' width='28%' align='left' valign='top' class='BorderRight " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>" & Trim(strGroupName2) & "</td>")
                            MISReportFx.PutValue(intMode, "<td align='left' valign='top'  colspan ='" & intColCount & "' class='BorderRightSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>&nbsp;</td>")
                            MISReportFx.PutValue(intMode, "</tr>")
                            blnGroup2Printed = True
                        End If
                        ' -------------------------------------------------------------------------

                        ' ---- Print Group Header3 -----------------------------------------------
                        If Trim(strGroupID3) <> "" And Not blnGroup3Printed Then
                            MISReportFx.PutValue(intMode, "<tr>")
                            MISReportFx.PutValue(intMode, "<td colspan='2' align='left' valign='top' class='BorderLeftSilver BorderTop questext2 Bold'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(intMode, "<td colspan='2' width='26%' align='left' valign='top' class='BorderRight BorderTop questext2 Bold'>" & Trim(strGroupName3) & "</td>")
                            MISReportFx.PutValue(intMode, "<td align='left' valign='top' colspan ='" & intColCount & "' class='BorderRightSilver BorderTop questext2 Bold'>&nbsp;</td>")
                            MISReportFx.PutValue(intMode, "</tr>")
                            blnGroup3Printed = True
                        End If
                        ' -------------------------------------------------------------------------

                        ' ---- Print Details ------------------------------------------------------
                        strAnchorDetail = GetDetailAnchor(Val(drDtl.Item("RecType")), Trim(drDtl.Item("RowID")), Trim(drDtl.Item("AddOnVal1")), Trim(drDtl.Item("AddOnVal2")))

                        MISReportFx.PutValue(intMode, "<tr>")
                        MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='24%' align='left' valign='top' class='BorderTop BorderRight questext2'>" & strAnchorDetail & Trim(strGroupName4) & "</a>&nbsp;</td>")

                        MISReportFx.PutValue(intMode, "<td nowrap width='4%' align='left' valign='top' class='BorderTop BorderRight questext2'>" & strAnchorDetail & FrontObject.removeZeros(Trim(drDtl.Item("RefNo")), 3) & "</a>&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td nowrap width='6%' align='left' valign='top' class='BorderTop BorderRight questext2'>" & strAnchorDetail & MISReportFx.CommonFxn.DateCheck.DateToString(drDtl.Item("TargetDate"), 1, True, False) & "</a>&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td nowrap width='6%' align='left' valign='top' class='BorderTop BorderRight questext2'>" & strAnchorDetail & MISReportFx.CommonFxn.DateCheck.DateToString(drDtl.Item("DoneDate"), 1, True, False) & "</a>&nbsp;</td>")

                        If Not IsHierachy(1) Then MISReportFx.PutValue(intMode, "<td width='10%' align='left' valign='top' class='BorderTop BorderRight questext2'>" & strAnchorDetail & Trim(drDtl.Item("Customer")) & "</a>&nbsp;</td>")
                        If Not IsHierachy(11) Then MISReportFx.PutValue(intMode, "<td width='10%' align='left' valign='top' class='BorderTop BorderRight questext2'>" & strAnchorDetail & Trim(drDtl.Item("Vendor")) & "</a>&nbsp;</td>")

                        MISReportFx.PutValue(intMode, "<td width='10%' align='left' valign='top' class='BorderTop BorderRight questext2'>" & strAnchorDetail & Trim(sPOString) & "</a>&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='10%' align='left' valign='top' class='BorderTop BorderRight questext2'>" & strAnchorDetail & Trim(sItemString) & "</a>&nbsp;</td>")

                        MISReportFx.PutValue(intMode, "<td width='6%' align='left' valign='top' class='BorderTop BorderRight questext2'>" & strAnchorDetail & Trim(drDtl.Item("Responsibilty")) & "</a>&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='8%' align='left' valign='top' class='BorderTop BorderRightSilver questext2'>" & strAnchorDetail & Trim(drDtl.Item("StatusDs")) & "</a>&nbsp;</td>")

                        MISReportFx.PutValue(intMode, "</tr>")
                        ' -------------------------------------------------------------------------

                    Loop            ' ONE Group 3 Loop
                End While       ' ONE Group 2 Loop
            Loop            ' ONE Group 1 Loop
        End While       ' Main Loop

        ' ---- Print Summary - Grand Totals ---------------------------------------
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td colspan='" & (4 + intColCount) & "' align='left' valign='top' class='BorderTopSilver FourPX'>&nbsp;</td>")
        MISReportFx.PutValue(intMode, "</tr>")
        MISReportFx.PutValue(intMode, "</table><br /><br /><br />")
        ' -------------------------------------------------------------------------

    End Sub
    Private Function GetDetailAnchor(ByVal iRecType As Integer, ByVal sRowID As String, ByVal sAddOnVal1 As String, ByVal sAddOnVal2 As String) As String
        Dim sAnchorString, sMasterType, sParam1, sParam2, sParam3, sParam4, sParam5, sParam6 As String

        If MISReportFx.OpenMode > 5 Then Return ""

        ' ---- Initialize Values --------------------------------------------------
        sMasterType = "" : sParam1 = "" : sParam2 = "" : sParam3 = "" : sParam4 = "" : sParam5 = "" : sParam6 = ""
        Select Case iRecType
            Case 0          '' Inspection Entry
                sMasterType = "QRE" : sParam1 = sRowID : sParam2 = sAddOnVal1 : sParam3 = sAddOnVal2
            Case 1          '' PO TnA
                sMasterType = "CAL" : sParam1 = sAddOnVal1 : sParam2 = "301016000"
            Case 2          '' Compliance Audit Entry
                sMasterType = "AUDIT" : sParam1 = sAddOnVal1 : sParam2 = sRowID
        End Select
        ' -------------------------------------------------------------------------

        If Trim(sMasterType) = "" Then Return ""

        ' ---- Build Anchor -------------------------------------------------------
        sAnchorString = "<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & sMasterType & Chr(34) & ", " _
            & Chr(34) & sParam1 & Chr(34) & ", " _
            & Chr(34) & sParam2 & Chr(34) & ", " _
            & Chr(34) & sParam3 & Chr(34) & ", " _
            & Chr(34) & sParam4 & Chr(34) & ", " _
            & Chr(34) & sParam5 & Chr(34) & ", " _
            & Chr(34) & sParam6 & Chr(34) & ")'>"
        ' -------------------------------------------------------------------------

        Return sAnchorString
    End Function

    Public Sub FormatDetailColumn(ByVal intMode As Integer, ByRef intColCount As Integer)
        Dim strValue, strColumnHeading As String

        '--- Make Column Heading ------------------------------------------
        strColumnHeading = "" : strValue = ""
        If Trim(strXCaption(0)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(2))
        strValue = "Inspections " & IIf(arrInclude.Length < 2, "(" & Trim(arrInclude(0)) & ") ", "") & " Details"
        '------------------------------------------------------------------


        '--- Row 1 --------------------------------------------------------
        intColCount = 7 + IIf(Not IsHierachy(1), 1, 0) + IIf(Not IsHierachy(11), 1, 0)

        MISReportFx.PutValue(intMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td colspan='4' width='30%' align='center' valign='middle' class='silver BorderLeftSilver BorderTopSilver BorderRightWhite questext2 Bold'>" & strColumnHeading & "&nbsp;</td>")

        MISReportFx.PutValue(intMode, "<td width='4%' align=center valign=middle class='silver BorderTopSilver BorderRightWhite questext2 Bold'>Ref No</td>")
        MISReportFx.PutValue(intMode, "<td width='6%' align=center valign=middle class='silver BorderTopSilver BorderRightWhite questext2 Bold'>Plan Date</td>")
        MISReportFx.PutValue(intMode, "<td width='6%' align=center valign=middle class='silver BorderTopSilver BorderRightWhite questext2 Bold'>Done Date</td>")
        If Not IsHierachy(1) Then MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopSilver BorderRightWhite questext2 Bold'>Customer</td>")
        If Not IsHierachy(11) Then MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopSilver BorderRightWhite questext2 Bold'>Vendor</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopSilver BorderRightWhite questext2 Bold'>PO No</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopSilver BorderRightWhite questext2 Bold'>Item Ref</td>")
        MISReportFx.PutValue(intMode, "<td width='6%' align=center valign=middle class='silver BorderTopSilver BorderRightWhite questext2 Bold'>Responsiblity</td>")
        MISReportFx.PutValue(intMode, "<td width='8%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questext2 Bold'>Status</td>")
        MISReportFx.PutValue(intMode, "</tr>")

        MISReportFx.PutValue(intMode, "</tr>")
        '------------------------------------------------------------------


    End Sub

#End Region

#Region " Build Query "
    Private Function BuildQuery() As String
        Dim sView, sQuery As String

        ' ---- Build View --------------------------------------------
        sView = ""
        sQuery = GetQuery_POTnA()
        If Trim(sQuery) <> "" Then sView &= IIf(Trim(sView) = "", "", " UNION ") & sQuery

        sQuery = GetQuery_ComplianceAudit()
        If Trim(sQuery) <> "" Then sView &= IIf(Trim(sView) = "", "", " UNION ") & sQuery

        sQuery = GetQuery_QualityInspection()
        If Trim(sQuery) <> "" Then sView &= IIf(Trim(sView) = "", "", " UNION ") & sQuery
        ' ------------------------------------------------------------

        ' ---- Finalize Query ----------------------------------------
        sQuery = "SELECT q.GroupID1, q.GroupSeq1, q.GroupName1, q.GroupID2, q.GroupSeq2, q.GroupName2, q.GroupID3, q.GroupSeq3, q.GroupName3, "

        If blnPrintDetail Then
            sQuery &= " q.RefNo, q.TargetDate, q.DoneDate, q.PONo, q.ItemNo, q.Customer, q.Vendor, q.Responsibilty, q.Activity, " & _
                "   q.StatusDs, q.InspectionAccepted, q.InspectionRejected, q.InspectionAborted, " & _
                "   q.StatusID, q.RowID, q.AddOnVal1, q.AddOnVal2, q.RecType, "
        Else
            sQuery &= " SUM(q.InspectionAccepted) As InspectionAccepted, SUM(q.InspectionRejected) AS InspectionRejected, SUM(q.InspectionAborted) AS InspectionAborted, "
        End If

        sQuery &= " q.YDateStart, q.YDateEnd " & _
        " FROM (" & sView & ")  q "
        If blnPrintDetail Then
            sQuery &= " ORDER BY q.GroupSeq1, q.GroupName1, q.GroupID1, q.GroupSeq2, q.GroupName2, q.GroupID2, q.GroupSeq3, q.GroupName3, q.GroupID3, q.YDateStart, q.YDateEnd, q.DoneDate, q.TargetDate, q.RefNo "
        Else
            sQuery &= " GROUP BY q.GroupID1, q.GroupSeq1, q.GroupName1, q.GroupID2, q.GroupSeq2, q.GroupName2, q.GroupID3, q.GroupSeq3, q.GroupName3, q.YDateStart, q.YDateEnd " & _
                " ORDER BY q.GroupSeq1, q.GroupName1, q.GroupID1, q.GroupSeq2, q.GroupName2, q.GroupID2, q.GroupSeq3, q.GroupName3, q.GroupID3, q.YDateStart, q.YDateEnd "
        End If
        ' ------------------------------------------------------------

        Return sQuery
    End Function

#Region " Build Inspection Query "
    Private Function GetQuery_QualityInspection() As String
        If Not IsInspection Then Return ""

        Dim strSelQuery, strWhere, strYValue, strView, strStatus As String
        strSelQuery = "" : strWhere = "" : strView = ""
        ' -- Set Row Data --------------------------------------------------
        strJoinON = SetRowData(0)
        strAddOnWhere = GetAdditionalCriteriaInspection()
        ' ------------------------------------------------------------------

        ' =================== Where Clause ========================================================================
        ' -- Status Filter ------------------------------------------------
        strStatus = ""
        If Val(arrParamString(61)) > 0 Then strStatus &= "'40','45','50'"
        If Val(arrParamString(62)) > 0 Then strStatus &= IIf(strStatus = "", "", ",") & "'60','62','65'"
        If Val(arrParamString(63)) > 0 Then strStatus &= IIf(strStatus = "", "", ",") & "'20'"
        If Trim(strStatus) <> "" Then strWhere &= " And QRHdr.Status IN (" & strStatus & ") "

        strWhere &= " And QRHdr.Status IN ('20', '40', '45', '50', '60', '62', '65') "
        ' -----------------------------------------------------------------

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
        strView = "SELECT DISTINCT " & _
            " " & IIf(Trim(strXValueIDs(0)) = "", "''", IIf(strXValueSelIdx(0) = "110", "'(INS)'+", "") & Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValueSeq(0)) = "", "''", Trim(strXValueSeq(0))) & " As GroupSeq1, " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", IIf(strXValueSelIdx(1) = "110", "'(INS)'+", "") & Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValueSeq(1)) = "", "''", Trim(strXValueSeq(1))) & " As GroupSeq2, " & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", IIf(strXValueSelIdx(2) = "110", "'(INS)'+", "") & Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValueSeq(2)) = "", "''", Trim(strXValueSeq(2))) & " As GroupSeq3, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, " & _
            " " & Replace(strYValue, "##TYPE##", "1") & " As YDateStart, " & Replace(strYValue, "##TYPE##", "2") & " As YDateEnd, "

        If blnPrintDetail Then
            strView &= " QRHdr.pRowID As RefNo, QRHdr.InspectionDt As TargetDate, QRHdr.InspectionDt As DoneDate, " & _
                "   CONVERT(varchar, ISNULL(QRHdr.InspectionVersion,0)) As AddOnVal1, CONVERT(varchar, ISNULL(QRHdr.InspectionMode,0)) As AddOnVal2,  " & _
                "   PONo = (CASE WHEN ISNULL(POHdr.BuyerPONo,'') <> '' THEN POHdr.BuyerPONo ELSE POHdr.IIPONo END),   " & _
                "   ItemNo = (CASE WHEN ISNULL(POItemHdr.CustomerItemRef,'') <> '' THEN POItemHdr.CustomerItemRef ELSE ItemMst.IntroCode END),   " & _
                "   ISNULL(Cust.DisplayName,'') As Customer,  ISNULL(Ven.DisplayName,'') As Vendor, " & _
                "   Responsibilty = ISNULL(sdQR.UserName,'') + (CASE WHEN ISNULL(sdQR.UserName,'') = ISNULL(shQR.UserName,'') THEN '' ELSE ' (' + ISNULL(shQR.UserName,'') + ')' END), " & _
                "   ISNULL(gActivity.MainDescr,'') As Activity," & _
                "   StatusDs = (CASE WHEN QRHdr.Status IN ('40','45','50') THEN 'Accepted'" & _
                "			WHEN QRHdr.Status IN ('60','62','65') THEN 'Rejected'" & _
                "			WHEN QRHdr.Status IN ('20') THEN 'Aborted' END), " & _
                "   InspectionAccepted = (CASE WHEN QRHdr.Status IN ('40','45','50') THEN 1 ELSE 0 END), " & _
                "   InspectionRejected = (CASE WHEN QRHdr.Status IN ('60','62','65') THEN 1 ELSE 0 END), " & _
                "   InspectionAborted = (CASE WHEN QRHdr.Status IN ('20') THEN 1 ELSE 0 END), "
        End If

        strView &= " QRHdr.InspectionDt As ActualDt, QRHdr.InspectionDt As PlanDt, QRHdr.InspectionDt As EstimatedDt, " & _
                 "   QRHdr.Status As StatusID, QRHdr.pRowID As RowID, 0 As RecType " & _
            " FROM QRPOItemDtl QRItemDtl " & _
            " INNER JOIN QRPOItemHdr on QRPOItemHdr.pRowID = QRItemDtl.QRPOItemHdrID  " & _
            " INNER JOIN QRFeedbackHdr QRHdr on QRHdr.pRowID = QRItemDtl.QRHdrID " & _
            " INNER JOIN POItemDtl on POItemDtl.pRowID = QRItemDtl.POItemDtlRowID" & _
            " INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.POItemhdrID    " & _
            " INNER JOIN POHdr on POHdr.pRowID = POItemHdr.POID  " & _
            " INNER JOIN ItemMst on ItemMst.pRowID = POItemDtl.ItemID " & _
            " " & strJoinON & " "

        If blnPrintDetail Then
            strView &= "   INNER JOIN AssoHeader Cust On Cust.pRowID = QRHdr.CustomerID   " & _
                "   INNER JOIN AssoHeader Ven On Ven.pRowID = QRHdr.VendorID  " & _
                "   LEFT JOIN SubTeamHeader shQR ON shQR.pRowID = QRHdr.QRID" & _
                "   LEFT JOIN SubTeamDetail sdQR ON sdQR.pRowID = QRHdr.InspectorID" & _
                "   Left Join GenMst gActivity On gActivity.pGenRowID = QRHdr.ActivityID "
        End If
        strView &= " WHERE 1=1 " & strWhere & strAddOnWhere & " "
        ' =========================================================================================================

        If blnPrintDetail Then Return strView
        ' =================== Compress Data =======================================================================
        strSelQuery = "SELECT tbl0.GroupID1, tbl0.GroupSeq1, tbl0.GroupName1, tbl0.GroupID2, tbl0.GroupSeq2, tbl0.GroupName2, tbl0.GroupID3, tbl0.GroupSeq3, tbl0.GroupName3, tbl0.YDateStart, tbl0.YDateEnd, " & _
            "   InspectionAccepted = SUM(CASE WHEN  tbl0.StatusID IN ('40','45','50') THEN 1 ELSE 0 END), " & _
            "   InspectionRejected = SUM(CASE WHEN  tbl0.StatusID IN ('60','62','65') THEN 1 ELSE 0 END), " & _
            "   InspectionAborted = SUM(CASE WHEN  tbl0.StatusID IN ('20') THEN 1 ELSE 0 END) " & _
            " FROM (" & strView & ")  tbl0 " & _
            " GROUP BY tbl0.GroupID1, tbl0.GroupSeq1, tbl0.GroupName1, tbl0.GroupID2, tbl0.GroupSeq2, tbl0.GroupName2, tbl0.GroupID3, tbl0.GroupSeq3, tbl0.GroupName3, tbl0.YDateStart, tbl0.YDateEnd " & _
            "  "
        ' =========================================================================================================

        Return strSelQuery
    End Function
    Private Function GetAdditionalCriteriaInspection() As String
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
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("'(INS)'+QRHdr.ActivityID", arrParamString(110))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("QRHdr.QLMajor", arrParamString(111))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("QRHdr.QLMInor", arrParamString(112))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("QRHdr.InspectionLevel", arrParamString(113))

        ' Type Of Inspection, Inspection Plan, Sampling Plan
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("QRHdr.TypeofInspection", arrParamString(114))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("QRHdr.InspectionPlan", arrParamString(115))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("QRHdr.SamplingPlan", arrParamString(116))

        ' -- End - Selection Criteria ----------------------------

        Return strSelQry
    End Function
#End Region

#Region " Build POTnA Query "
    Private Function GetQuery_POTnA() As String
        If Not IsPOTnA Then Return ""

        Dim strSelQuery, strWhere, strYValue, strView As String
        strSelQuery = "" : strWhere = "" : strView = ""
        ' -- Set Row Data --------------------------------------------------
        strJoinON = SetRowData(1)
        strAddOnWhere = GetAdditionalCriteriaPOTnA()
        If Trim(strJoinON) = "" Then IsPOTnA = False : Return ""
        ' ------------------------------------------------------------------
        ' =================== Where Clause ========================================================================
        ' -- Status Filter ------------------------------------------------
        If Val(arrParamString(62)) < 1 AndAlso Val(arrParamString(63)) < 1 AndAlso Val(arrParamString(64)) < 1 Then
            '' If Not Rejected (Pending), Not Aborted (Overdue), and Not Total; Include Done
            strWhere &= " And POTnA.ActualDt is not null "
        ElseIf Val(arrParamString(61)) < 1 AndAlso Val(arrParamString(64)) < 1 Then
            '' If Not Accepted(Done) and Not Total; Include Pending
            strWhere &= " And POTnA.ActualDt is null "
            If Val(arrParamString(63)) < 1 Then
                '' If Not Aborted (Overdue); Include Pending, but not due
                strWhere &= " And DATEDIFF(DAY,ISNULL(POTnA.PlanDt,POTnA.EstimatedDt),GETDATE()) <= 0 "
            Else
                '' If Not Rejected (Pending); Include Pending and Overdue
                strWhere &= " And DATEDIFF(DAY,ISNULL(POTnA.PlanDt,POTnA.EstimatedDt),GETDATE()) > 0 "
            End If
        End If
        ' -----------------------------------------------------------------

        ' -- Check List Activity ------------------------------------------
        strWhere &= " And POTnA.ActivityID in (Select TnAChkList.GenRowID from GenSizeGroupMst TnAChkList Where TnAChkList.GenRowID = POTnA.ActivityID) "
        ' -----------------------------------------------------------------

        ' -- Select Period ------------------------------------------------
        strWhere &= " And ISNULL(POTnA.ActualDt,ISNULL(POTnA.PlanDt,POTnA.EstimatedDt)) >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
            " And DateAdd(d, -1, ISNULL(POTnA.ActualDt,ISNULL(POTnA.PlanDt,POTnA.EstimatedDt)) ) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
        ' -----------------------------------------------------------------
        ' =========================================================================================================

        ' -- Select Period ------------------------------------------------
        strYValue = "[dbo].[CalculateFlexiDate](" & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & ", " & _
            " ISNULL(POTnA.ActualDt,ISNULL(POTnA.PlanDt,POTnA.EstimatedDt)), " & Val(arrParamString(24)) & ", ##TYPE##)"
        ' -----------------------------------------------------------------

        ' =================== Build View ==========================================================================
        strView = "SELECT DISTINCT " & _
            " " & IIf(Trim(strXValueIDs(0)) = "", "''", IIf(strXValueSelIdx(0) = "110", "'(TNA)'+", "") & Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValueSeq(0)) = "", "''", Trim(strXValueSeq(0))) & " As GroupSeq1, " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", IIf(strXValueSelIdx(1) = "110", "'(TNA)'+", "") & Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValueSeq(1)) = "", "''", Trim(strXValueSeq(1))) & " As GroupSeq2, " & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", IIf(strXValueSelIdx(2) = "110", "'(TNA)'+", "") & Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValueSeq(2)) = "", "''", Trim(strXValueSeq(2))) & " As GroupSeq3, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, " & _
            " " & Replace(strYValue, "##TYPE##", "1") & " As YDateStart, " & Replace(strYValue, "##TYPE##", "2") & " As YDateEnd, "

        If blnPrintDetail Then
            strView &= " '' As RefNo, ISNULL(POTnA.PlanDt,POTnA.EstimatedDt) As TargetDate, POTnA.ActualDt As DoneDate, " & _
                "   POItemDtl.pRowID As AddOnVal1, '' As AddOnVal2,  " & _
                "   PONo = (CASE WHEN ISNULL(POHdr.BuyerPONo,'') <> '' THEN POHdr.BuyerPONo ELSE POHdr.IIPONo END),   " & _
                "   ItemNo = (CASE WHEN ISNULL(POItemHdr.CustomerItemRef,'') <> '' THEN POItemHdr.CustomerItemRef ELSE ItemMst.IntroCode END),   " & _
                "   ISNULL(Cust.DisplayName,'') As Customer,  ISNULL(Ven.DisplayName,'') As Vendor, " & _
                "   ISNULL(shQR.UserName,'') AS Responsibilty, ISNULL(gActivity.MainDescr,'') As Activity," & _
                "   StatusDs = (CASE WHEN POTnA.ActualDt is not null THEN 'Done'" & _
                "			ELSE (CASE WHEN POTnA.ActualDt is null AND DATEDIFF(DAY,ISNULL(POTnA.PlanDt,POTnA.EstimatedDt),GETDATE()) <= 0 " & _
                "			        THEN 'Pending' ELSE 'Overdue' END) " & _
                "			END), " & _
                 "   InspectionAccepted = (CASE WHEN POTnA.ActualDt is not null THEN 1 ELSE 0 END), " & _
                 "   InspectionRejected = (CASE WHEN POTnA.ActualDt is null AND DATEDIFF(DAY,ISNULL(POTnA.PlanDt,POTnA.EstimatedDt),GETDATE()) <= 0 THEN 1 ELSE 0 END), " & _
                 "   InspectionAborted = (CASE WHEN POTnA.ActualDt is null AND DATEDIFF(DAY,ISNULL(POTnA.PlanDt,POTnA.EstimatedDt),GETDATE()) > 0 THEN 1 ELSE 0 END), "
        End If

        strView &= " POTnA.ActualDt, POTnA.PlanDt, POTnA.EstimatedDt, '00' As StatusID, POTnA.pRowID As RowID, 1 As RecType " & _
            " FROM POTnA " & _
            " INNER JOIN POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
            " INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.PoItemHdrID " & _
            " INNER JOIN POHdr on POHdr.pRowID = POItemHdr.POID " & _
            " INNER JOIN ItemMst on ItemMst.pRowID = POItemDtl.ItemID  " & _
            " " & strJoinON & " "

        If blnPrintDetail Then
            strView &= "   INNER JOIN AssoHeader Cust On Cust.pRowID = POHdr.CustomerID   " & _
                "   INNER JOIN AssoHeader Ven On Ven.pRowID = POHdr.VendorID  " & _
                "   LEFT JOIN SubTeamHeader shQR ON shQR.pRowID = POTnA.SubTeamID " & _
                "   Left Join GenMst gActivity On gActivity.pGenRowID = POTnA.ActivityID "
        End If

        strView &= " WHERE 1=1 " & strWhere & strAddOnWhere & " "
        ' =========================================================================================================

        If blnPrintDetail Then Return strView

        ' =================== Compress Data =======================================================================
        strSelQuery = "SELECT tbl1.GroupID1, tbl1.GroupSeq1, tbl1.GroupName1, tbl1.GroupID2, tbl1.GroupSeq2, tbl1.GroupName2, tbl1.GroupID3, tbl1.GroupSeq3, tbl1.GroupName3, tbl1.YDateStart, tbl1.YDateEnd, " & _
             "   InspectionAccepted = SUM(CASE WHEN tbl1.ActualDt is not null THEN 1 ELSE 0 END) , " & _
             "   InspectionRejected = SUM(CASE WHEN tbl1.ActualDt is null AND DATEDIFF(DAY,ISNULL(tbl1.PlanDt,tbl1.EstimatedDt),GETDATE()) <= 0 THEN 1 ELSE 0 END), " & _
             "   InspectionAborted = SUM(CASE WHEN tbl1.ActualDt is null AND DATEDIFF(DAY,ISNULL(tbl1.PlanDt,tbl1.EstimatedDt),GETDATE()) > 0 THEN 1 ELSE 0 END) " & _
             "  FROM (" & strView & ")  tbl1 " & _
             "  GROUP BY tbl1.GroupID1, tbl1.GroupSeq1, tbl1.GroupName1, tbl1.GroupID2, tbl1.GroupSeq2, tbl1.GroupName2, tbl1.GroupID3, tbl1.GroupSeq3, tbl1.GroupName3, tbl1.YDateStart, tbl1.YDateEnd " & _
             "  "
        ' =========================================================================================================

        Return strSelQuery
    End Function
    Private Function GetAdditionalCriteriaPOTnA() As String
        Dim strSelQry As String
        strSelQry = ""


        ' -- Selection Criteria --------------------------------------------
        ' Customer; Vendor; Buyer; Department
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CustomerID", arrParamString(81))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.VendorID", arrParamString(82))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.BuyerID", arrParamString(83))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.DeptID", arrParamString(84))

        ' Customer Country
        strValue = "POHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.CustomerID And aAddr.AddrType = '01' ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(85), strValue)

        ' Vendor Locaton
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MerchID", Trim(arrParamString(86)))
        '' strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("QRHdr.VendorAddress", Trim(arrParamString(87)))

        ' Vendor Zone
        strValue = "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
           " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE##) "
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
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.QRID", arrParamString(94))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POTnA.SubTeamMemberID", arrParamString(95))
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

        ' Activity
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("'(TNA)'+POTnA.ActivityID", arrParamString(110))

        ' -- End - Selection Criteria ----------------------------

        Return strSelQry
    End Function
#End Region

#Region " Build Compliance Query "
    Private Function GetQuery_ComplianceAudit() As String
        If Not IsCompliance Then Return ""
        Dim strSelQuery, strWhere, strYValue, strView, strView1 As String
        strSelQuery = "" : strWhere = "" : strView = "" : strView1 = ""

        ' -- Set Row Data --------------------------------------------------
        strJoinON = SetRowData(2)
        strAddOnWhere = GetAdditionalCriteriaCompliance()
        If Trim(strJoinON) = "" Then IsCompliance = False : Return ""
        ' ------------------------------------------------------------------

        ' =================== Where Clause ========================================================================
        ' -- Status Filter ------------------------------------------------
        strWhere &= ""
        ' -----------------------------------------------------------------

        ' -- Select Period ------------------------------------------------
        strWhere &= " And ACHdr.AuditDate >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
            " And DateAdd(d, -1, ACHdr.AuditDate) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
        ' -----------------------------------------------------------------
        ' =========================================================================================================

        ' -- Select Period ------------------------------------------------
        strYValue = "[dbo].[CalculateFlexiDate](" & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & ", " & _
            " ACHdr.AuditDate, " & Val(arrParamString(24)) & ", ##TYPE##)"
        ' -----------------------------------------------------------------

        ' =================== Build View ==========================================================================
        strView = "SELECT DISTINCT " & _
            " " & IIf(Trim(strXValueIDs(0)) = "", "''", IIf(strXValueSelIdx(0) = "110", "'(COMP)'+", "") & Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValueSeq(0)) = "", "''", Trim(strXValueSeq(0))) & " As GroupSeq1, " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", IIf(strXValueSelIdx(1) = "110", "'(COMP)'+", "") & Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValueSeq(1)) = "", "''", Trim(strXValueSeq(1))) & " As GroupSeq2, " & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", IIf(strXValueSelIdx(2) = "110", "'(COMP)'+", "") & Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValueSeq(2)) = "", "''", Trim(strXValueSeq(2))) & " As GroupSeq3, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, " & _
            " " & Replace(strYValue, "##TYPE##", "1") & " As YDateStart, " & Replace(strYValue, "##TYPE##", "2") & " As YDateEnd, "

        If blnPrintDetail Then
            strView &= "  ISNULL(Cust.DisplayName,'') As Customer,  ISNULL(Ven.DisplayName,'') As Vendor, ACHdr.VendorID, " & _
                "   ISNULL(shQR.UserName,'') AS Responsibilty, ISNULL(gActivity.Descr,'') As Activity, "
        End If

        strView &= " ACHdr.AuditDate, dbo.GetComplianceAuditResult(ACHdr.CustomerID, ACHdr.VendorID, ACHdr.ComplianceID, ACHdr.MarksObtained) AS StatusID, ACHdr.pRowID " & _
            "   FROM AssoComplianceHeaderByQR ACHdr  " & _
            " " & strJoinON & " "

        If blnPrintDetail Then
            strView &= "   INNER JOIN AssoHeader Ven On Ven.pRowID = ACHdr.VendorID  " & _
                "   LEFT JOIN AssoHeader Cust On Cust.pRowID = ACHdr.CustomerID   " & _
                "   LEFT JOIN UserMaster shQR ON shQR.pUserID = ACHdr.AuditorID " & _
                "   Left Join ComplianceHeader gActivity On gActivity.pRowID = ACHdr.ComplianceID "
        End If

        strView &= " WHERE 1=1 " & strWhere & strAddOnWhere & " "
        ' =========================================================================================================

        ' =================== Expand Data =========================================================================
        strView1 = "SELECT t.GroupID1, t.GroupSeq1, t.GroupName1, t.GroupID2, t.GroupSeq2, t.GroupName2, t.GroupID3, t.GroupSeq3, t.GroupName3, t.YDateStart, t.YDateEnd, "

        If blnPrintDetail Then
            strView1 &= " t.pRowID As RefNo, t.AuditDate As TargetDate, t.AuditDate As DoneDate, " & _
                "   t.VendorID As AddOnVal1, '' As AddOnVal2, '' As PONo, '' As ItemNo, " & _
                "   t.Customer, t.Vendor, t.Responsibilty, t.Activity, " & _
                "   StatusDs = (CASE WHEN ISNULL(t.StatusID,0) > 0 THEN 'Pass' ELSE 'Fail' END), " & _
                "   InspectionAccepted = (CASE WHEN ISNULL(t.StatusID,0) > 0 THEN 1 ELSE 0 END), " & _
                "   InspectionRejected = (CASE WHEN ISNULL(t.StatusID,0) < 1 THEN 1 ELSE 0 END), " & _
                "   InspectionAborted = 0, "
        End If

        strView1 &= " t.AuditDate As ActualDt, t.AuditDate As PlanDt, t.AuditDate As EstimatedDt, t.StatusID, t.pRowID As RowID, 2 As RecType " & _
            " FROM (" & strView & ") t " & _
            "  WHERE 1=1 "
        ' =========================================================================================================

        If blnPrintDetail Then Return strView1

        ' =================== Compress Data =======================================================================
        strSelQuery = "SELECT tbl2.GroupID1, tbl2.GroupSeq1, tbl2.GroupName1, tbl2.GroupID2, tbl2.GroupSeq2, tbl2.GroupName2, tbl2.GroupID3, tbl2.GroupSeq3, tbl2.GroupName3, tbl2.YDateStart, tbl2.YDateEnd, " & _
             "   InspectionAccepted = SUM((CASE WHEN ISNULL(tbl2.StatusID,0) > 0 THEN 1 ELSE 0 END)) ," & _
             "   InspectionRejected = SUM((CASE WHEN ISNULL(tbl2.StatusID,0) < 1 THEN 1 ELSE 0 END)) ," & _
             "   InspectionAborted = 0 " & _
             " FROM (" & strView1 & ")  tbl2 " & _
             " GROUP BY tbl2.GroupID1, tbl2.GroupSeq1, tbl2.GroupName1, tbl2.GroupID2, tbl2.GroupSeq2, tbl2.GroupName2, tbl2.GroupID3, tbl2.GroupSeq3, tbl2.GroupName3, tbl2.YDateStart, tbl2.YDateEnd " & _
             "  "
        ' =========================================================================================================

        Return strSelQuery
    End Function
    Private Function GetAdditionalCriteriaCompliance() As String
        Dim strSelQry As String
        strSelQry = ""

        ' -- Selection Criteria --------------------------------------------
        ' Customer; Vendor;
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ACHdr.CustomerID", arrParamString(81))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ACHdr.VendorID", arrParamString(82))

        ' Customer Country
        strValue = "ACHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = ACHdr.CustomerID And aAddr.AddrType = '01' ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(85), strValue)

        ' Vendor Locaton
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ACHdr.LocationID", Trim(arrParamString(87)))

        ' Vendor Zone
        strValue = "ACHdr.LocationID in (Select aAddr.pRowID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = ACHdr.VendorID And aAddr.pRowID = ACHdr.LocationID ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.ZoneID", arrParamString(88), strValue)

        ' MR; QR; LR; QPA
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ACHdr.QRID", Trim(arrParamString(94)))
        'strValue = "ACHdr.AuditorID in (Select sd.UserID From SubTeamDetail sd " & _
        '    " Where sd.UserID = ACHdr.AuditorID ##WHERE##) "
        'strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("sd.SubTeamHdrID", arrParamString(93), strValue)
        'strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("sd.SubTeamHdrID", arrParamString(94), strValue)
        'strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("sd.SubTeamHdrID", arrParamString(96), strValue)
        'strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("sd.SubTeamHdrID", arrParamString(97), strValue)

        ' QA Inspector
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ACHdr.InspectorID", Trim(arrParamString(95)))
        'strValue = "ACHdr.AuditorID in (Select sd.UserID From SubTeamDetail sd " & _
        '    " Where sd.UserID = ACHdr.AuditorID ##WHERE##) "
        'strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("sd.pRowID", arrParamString(95), strValue)

        ' Activity
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("'(COMP)'+ACHdr.ComplianceID", arrParamString(110))


        ' -- End - Selection Criteria ----------------------------

        Return strSelQry
    End Function
#End Region

#End Region

#Region " GENERATE GRAPH "
    Dim iColIndex, iRowIndex, iStyleIndex, iColCount, iCol, iRow, iAccepted, iRejected, iAborted, iInspection, iGroupCount As Integer
    Dim dtSome1, dtSome2 As Date
    Dim dtGraph, dtFinal As DataTable
    Dim strType, strPercentage, arrValue(), strTitle, strColumnName As String

    Private Sub GenareteGraph()
        If (Not MISReportFx.blnHasGraph) OrElse MISReportFx.OpenMode <> 11 Then Exit Sub
        openXmlCommon = New OpenXMLCommon(CommonFxn)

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
        strValue = "" : strType = ""

        If Val(arrParamString(61)) > 0 Then iColCount += 1 : strValue &= IIf(String.IsNullOrEmpty(strValue), "", "|") & "Pass"
        If Val(arrParamString(62)) > 0 Then iColCount += 1 : strValue &= IIf(String.IsNullOrEmpty(strValue), "", "|") & "Fail"
        If Val(arrParamString(63)) > 0 Then iColCount += 1 : strValue &= IIf(String.IsNullOrEmpty(strValue), "", "|") & "Not Ready"
        arrInclude = Split(strValue, "|")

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

            dtSome1 = CDate(dtTemp.Rows(intRow).Item("YDateStart"))
            dtSome2 = CDate(dtTemp.Rows(intRow).Item("YDateEnd"))
            If Val(arrParamString(24)) = 3 Then     '' Weekly
                strTitle = dtSome1.ToString("d-MMM") & " to " & dtSome2.ToString("d-MMM")
            Else
                strTitle = dtSome1.ToString("MMM")
                If dtSome1.Year <> dtSome2.Year Then strTitle &= " " & dtSome1.ToString("yyyy")
                If dtSome1.Month <> dtSome2.Month Then strTitle &= " to " & dtSome2.ToString("MMM")
                strTitle &= " " & dtSome2.ToString("yyyy")
            End If

            If strTitle <> "" Then
                iGroupCount += 1
                openXmlCommon.CreateCell(strSheetName, strTitle, iColIndex, iRowIndex, , , iStyleIndex, , , , , , , True)
                iRowIndex += 1
            End If

            If intRow = 0 Then AddDrawingPart(strSheetName)

            iStyleIndex = openXmlCommon.GenerateBorderStyleByStyleID(iStyleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)

            openXmlCommon.CreateCell(strSheetName, "S. No.", iColIndex, iRowIndex, , , iStyleIndex, , , , , , , True) : iColIndex += 1
            openXmlCommon.CreateCell(strSheetName, "No. Of Inspection", iColIndex, iRowIndex, , , iStyleIndex, , , , , , , True) : iColIndex += 1
            strValue = ""
            If Val(arrParamString(61)) > 0 Then
                openXmlCommon.CreateCell(strSheetName, "Pass", iColIndex, iRowIndex, , , iStyleIndex, , , , , , , True) : iColIndex += 1
                openXmlCommon.CreateCell(strSheetName, "Pass %", iColIndex, iRowIndex, , , iStyleIndex, , , , , , , True) : iColIndex += 1
                iAccepted = Val(dtTemp.Rows(intRow).Item("InspectionAccepted"))
                strValue = iAccepted
            End If
            If Val(arrParamString(62)) > 0 Then
                openXmlCommon.CreateCell(strSheetName, "Fail", iColIndex, iRowIndex, , , iStyleIndex, , , , , , , True) : iColIndex += 1
                openXmlCommon.CreateCell(strSheetName, "Fail %", iColIndex, iRowIndex, , , iStyleIndex, , , , , , , True) : iColIndex += 1
                iRejected = Val(dtTemp.Rows(intRow).Item("InspectionRejected"))
                strValue &= IIf(String.IsNullOrEmpty(strValue), "", "|") & iRejected
            End If
            If Val(arrParamString(63)) > 0 Then
                openXmlCommon.CreateCell(strSheetName, "Not Ready", iColIndex, iRowIndex, , , iStyleIndex, , , , , , , True) : iColIndex += 1
                openXmlCommon.CreateCell(strSheetName, "Not Ready %", iColIndex, iRowIndex, , , iStyleIndex, , , , , , , True) : iColIndex += 1
                iAborted = Val(dtTemp.Rows(intRow).Item("InspectionAborted"))
                strValue &= IIf(String.IsNullOrEmpty(strValue), "", "|") & iAborted
            End If
            arrValue = Split(strValue, "|")

            iColIndex = 1 : iRowIndex += 1
            iStyleIndex = openXmlCommon.GenerateFontStyleByStyleID(iStyleIndex)

            iInspection = iAccepted + iRejected + iAborted

            If iInspection > 0 Then
                strValue = iInspection
                strType = "N"
            Else
                strValue = ""
                strType = ""
            End If

            openXmlCommon.CreateCell(strSheetName, "1.", iColIndex, iRowIndex, , , iStyleIndex, , , , , , , True) : iColIndex += 1
            openXmlCommon.CreateCell(strSheetName, strValue, iColIndex, iRowIndex, , strType, iStyleIndex, , , , , , , True) : iColIndex += 1

            iStyleIndex = ExcelStyle.StyleIndex.Numeric0
            iStyleIndex = openXmlCommon.GenerateBorderStyleByStyleID(iStyleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)

            If Val(arrParamString(61)) > 0 Then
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

            iStyleIndex = ExcelStyle.StyleIndex.Numeric0
            iStyleIndex = openXmlCommon.GenerateBorderStyleByStyleID(iStyleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)

            If Val(arrParamString(63)) > 0 Then
                If iAborted > 0 Then
                    strValue = iAborted
                    strType = "N"
                Else
                    strValue = ""
                    strType = ""
                End If
                openXmlCommon.CreateCell(strSheetName, strValue, iColIndex, iRowIndex, , strType, iStyleIndex, , , , , , , True) : iColIndex += 1
                If ((iAborted / iInspection) * 100) > 0 Then
                    iStyleIndex = ExcelStyle.StyleIndex.Percentage
                    strPercentage = (iAborted / iInspection) '* 100 & " %"
                    strType = "N"
                Else
                    iStyleIndex = ExcelStyle.StyleIndex.Default
                    strPercentage = ""
                    strType = ""
                End If
                iStyleIndex = openXmlCommon.GenerateBorderStyleByStyleID(iStyleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)
                openXmlCommon.CreateCell(strSheetName, strPercentage, iColIndex, iRowIndex, , strType, iStyleIndex, , , , , , , True) : iColIndex += 1
            End If

            AddChartPart(strSheetName, intRow, iRow, MISReportFx.ReportName & " for Period " & strTitle)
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
        ' = new Drawing(){ Id = "rId2" };
        worksheet.Append(draw)
        GenerateDrawingPartContent(drawPart)

    End Sub

    Private Sub GenerateDrawingPartContent(ByVal drawingsPart1 As DrawingsPart)
        Dim iRow1, iRow2 As Integer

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
        Dim strRef As String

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
        Dim strValue As String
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

#Region " Support Functions "
    Private Function SetRowData(ByVal recType As Integer) As String ' 0 - Inspection; 1 - POTnA; 2 - Compliance 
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
        If recType = 1 Then
            colXValue = MISReportFx.GetXValue(Val(strXValueIdx(0)), Val(strXValueIdx(1)), Val(strXValueIdx(2)), 0)
        ElseIf recType = 2 Then
            colXValue = MISReportFx.GetXValueCompliance(Val(strXValueIdx(0)), Val(strXValueIdx(1)), Val(strXValueIdx(2)), 0)
        Else    'If recType = 0 Then
            colXValue = MISReportFx.GetXValueInspection(Val(strXValueIdx(0)), Val(strXValueIdx(1)), Val(strXValueIdx(2)), 0)
        End If
        strXCaption(0) = Trim(colXValue.Item("XValueCaption"))
        strXValue(0) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(0) = Trim(colXValue.Item("XValueID"))
        strXValueSeq(0) = Trim(colXValue.Item("XValueSeq"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(0) = MISReportFx.GetXValueMapping(Val(strXValueIdx(0)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 2 ----------------------------------------------
        If recType = 1 Then
            colXValue = MISReportFx.GetXValue(Val(strXValueIdx(1)), Val(strXValueIdx(0)), Val(strXValueIdx(2)), 1)
        ElseIf recType = 2 Then
            colXValue = MISReportFx.GetXValueCompliance(Val(strXValueIdx(1)), Val(strXValueIdx(0)), Val(strXValueIdx(2)), 1)
        Else    'If recType = 0 Then
            colXValue = MISReportFx.GetXValueInspection(Val(strXValueIdx(1)), Val(strXValueIdx(0)), Val(strXValueIdx(2)), 1)
        End If
        strXCaption(1) = Trim(colXValue.Item("XValueCaption"))
        strXValue(1) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(1) = Trim(colXValue.Item("XValueID"))
        strXValueSeq(1) = Trim(colXValue.Item("XValueSeq"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(1) = MISReportFx.GetXValueMapping(Val(strXValueIdx(1)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 3 ----------------------------------------------
        If recType = 1 Then
            colXValue = MISReportFx.GetXValue(Val(strXValueIdx(2)), Val(strXValueIdx(0)), Val(strXValueIdx(1)), 2)
        ElseIf recType = 2 Then
            colXValue = MISReportFx.GetXValueCompliance(Val(strXValueIdx(2)), Val(strXValueIdx(0)), Val(strXValueIdx(1)), 2)
        Else    'If recType = 0 Then
            colXValue = MISReportFx.GetXValueInspection(Val(strXValueIdx(2)), Val(strXValueIdx(0)), Val(strXValueIdx(1)), 2)
        End If
        strXCaption(2) = Trim(colXValue.Item("XValueCaption"))
        strXValue(2) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(2) = Trim(colXValue.Item("XValueID"))
        strXValueSeq(2) = Trim(colXValue.Item("XValueSeq"))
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
    Private Function IsHierachy(ByVal iID As Integer) As Boolean
        Return Val(arrParamString(33)) = iID Or Val(arrParamString(34)) = iID Or Val(arrParamString(35)) = iID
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

End Class
