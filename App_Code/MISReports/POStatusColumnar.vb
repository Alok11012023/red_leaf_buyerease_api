Imports Microsoft.VisualBasic
Imports System.Web.mail
Imports System.Web
Imports System.Web.Configuration

Public Class POStatusColumnar
    Private MISReportFx As MISReports
    Private ds As DataSet
    Private dtTemp, dtCol, dtCurr As DataTable

    Private arrParamString(), arrParamText(), arrMoreParamInfo(), strRowDataString, _
        strXCaption(3), strXValue(3), strXValueIDs(3), strXValueIdx(3), strXValueSelIdx(3) As String
    Private strJoinON, strAddOnWhere, strValue As String
    Private intTotalColumn, intReportLevel As Integer


    Public Sub New(ByVal objMISRep As MISReports)
        MISReportFx = objMISRep
        MISReportFx.blnHeaderFreeze = True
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
        strQry = GeneratePOStatusColumnarQuery()
        ' ---------------------------------------------------------------

        ' -- Execute Query ----------------------------------------------
        Try
            ds = MISReportFx.CommonFxn.GetData(strQry)
            dtTemp = ds.Tables(0)
            ds.Tables(0).DefaultView.Sort = "ColumnID1, ColumnName1, ColumnID2, ColumnName2"
            dtCol = ds.Tables(0).DefaultView.ToTable(True, "ColumnID1", "ColumnName1", "ColumnID2", "ColumnName2")

            ds.Tables(0).DefaultView.Sort = "ColumnID2, ColumnName2"
            dtCurr = ds.Tables(0).DefaultView.ToTable(True, "ColumnID2", "ColumnName2")

            'dtCol = ds.Tables(1)
            'dtCurr = ds.Tables(2)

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
        GeneratePOStatusColumnarReport(MISReportFx.OpenMode)
        ' ---------------------------------------------------------------

        ' -- Build Selection Criteria String -------------------------------
        strValue = BuildSelectionCriteriaMIS()
        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        ' ------------------------------------------------------------------

    End Sub

#Region " Generate Report "
    Private Sub GeneratePOStatusColumnarReport(ByVal intMode As Integer)
        Dim i, j, k, kj, intT1Count, intT2Count, intGroup3Count As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strColumnID1, strValue, strAnchor, strGroupString As String
        Dim dblPOQty, dblHTPOQty, dblT2POQty(), dblT1POQty(), dblGPOQty() As Double
        Dim dblPOValue, dblT2POValue(), dblT1POValue(), dblGPOValue() As Double
        Dim dblT2TPOQty(), dblT1TPOQty(), dblGTPOQty() As Double
        Dim dblT2TPOValue(), dblT1TPOValue(), dblGTPOValue() As Double
        Dim blnGroup1Printed, blnGroup2Printed As Boolean
        Dim drCol() As DataRow
        '----------------------------------------------------------

        FormatReportColumn(intMode)

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='7' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------

        i = 0 : j = 0
        ReDim dblGPOQty(dtCol.Rows.Count - 1) : ReDim dblGPOValue(dtCol.Rows.Count - 1)
        ReDim dblGTPOQty(dtCurr.Rows.Count - 1) : ReDim dblGTPOValue(dtCurr.Rows.Count - 1)
        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : blnGroup1Printed = False
            intT1Count = 0 : ReDim dblT1POQty(dtCol.Rows.Count - 1) : ReDim dblT1POValue(dtCol.Rows.Count - 1)
            ReDim dblT1TPOQty(dtCol.Rows.Count - 1) : ReDim dblT1TPOValue(dtCurr.Rows.Count - 1)

            Do While i < dtTemp.Rows.Count             ' Group 2 Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit Do
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : blnGroup2Printed = False
                intT2Count = 0 : ReDim dblT2POQty(dtCol.Rows.Count - 1) : ReDim dblT2POValue(dtCol.Rows.Count - 1)
                ReDim dblT2TPOQty(dtCol.Rows.Count - 1) : ReDim dblT2TPOValue(dtCurr.Rows.Count - 1)
                intGroup3Count = dtTemp.Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ").Length

                While i < dtTemp.Rows.Count     ' Detail Loop
                    If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Then Exit While
                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))

                    ' ---- Print Group Header 1 -----------------------------------------------
                    If Trim(strGroupID1) <> "" And Not blnGroup1Printed Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver questions Bold'>" & Trim(strGroupName1) & "</td>")
                        For k = 1 To intTotalColumn - 3 '' dtCol.Rows.Count + dtCurr.Rows.Count
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(k = intTotalColumn - 3, "BorderRightSilver", "BorderRight") & " BorderTopSilver questions Bold'>&nbsp;</td>")
                        Next
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        blnGroup1Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 2 -----------------------------------------------
                    If Trim(strGroupID2) <> "" And Not blnGroup2Printed And intGroup3Count > 1 Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' align='left' valign='top' class='BorderRight " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>" & Trim(strGroupName2) & "</td>")
                        For k = 1 To intTotalColumn - 3 '' dtCol.Rows.Count + dtCurr.Rows.Count
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(k = intTotalColumn - 3, "BorderRightSilver", "BorderRight") & " " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;</td>")
                        Next
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        blnGroup2Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Details ------------------------------------------------------
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3)
                    strAnchor = GetAnchorString(strGroupString, intReportLevel > 2)

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    If intGroup3Count > 1 Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questions'>" & strAnchor & IIf(Trim(dtTemp.Rows(i).Item("GroupName3")) = "", Trim(dtTemp.Rows(i).Item("GroupName2")), Trim(dtTemp.Rows(i).Item("GroupName3"))) & "</a>&nbsp;</td>")
                    Else
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='38%' align='left' valign='top' class='" & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName2"))) _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "" Or Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", " - ") _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName3"))) _
                            & "</a>&nbsp;</td>")
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Column Values ------------------------------------------------
                    k = 0 : dblHTPOQty = 0
                    Do While k < dtCol.Rows.Count
                        strColumnID1 = Trim(dtCol.Rows(k).Item("ColumnID1"))

                        While k < dtCol.Rows.Count
                            If Trim(dtCol.Rows(k).Item("ColumnID1")) <> strColumnID1 Then Exit While

                            drCol = dtTemp.Select(" GroupID1 = '" & Trim(strGroupID1) & "' " _
                                & " And GroupID2 = '" & Trim(strGroupID2) & "' " _
                                & " And GroupID3 = '" & Trim(strGroupID3) & "' " _
                                & " And ColumnID1 = '" & Trim(strColumnID1) & "' " _
                                & " And ColumnID2 = '" & Trim(dtCol.Rows(k).Item("ColumnID2")) & "' ")
                            dblPOQty = 0 : dblPOValue = 0
                            If drCol.Length > 0 Then
                                dblPOQty = drCol(0).Item("POQty")
                                dblPOValue = drCol(0).Item("POValue")
                                dblT2POQty(k) += dblPOQty : dblT2POValue(k) += dblPOValue
                                dblT1POQty(k) += dblPOQty : dblT1POValue(k) += dblPOValue
                                dblGPOQty(k) += dblPOQty : dblGPOValue(k) += dblPOValue
                            End If

                            strValue = strXValueSelIdx(3) & "~" & Trim(dtCol.Rows(k).Item("ColumnID1")) & "~" & Trim(dtCol.Rows(k).Item("ColumnName1")) _
                                & "|" & strGroupString
                            strAnchor = GetAnchorString(strValue)
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & "" & IIf(dblPOQty = 0, "&nbsp;", Format(dblPOQty, "##,##0;(##,###)")) & "</a></td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & "" & IIf(dblPOValue = 0, "&nbsp;", Format(dblPOValue, "##,##0.00;(##,###.00)")) & "</a></td>")

                            k = k + 1
                        End While
                    Loop
                    ' -------------------------------------------------------------------------

                    ' ---- Print Hotizontal Totals --------------------------------------------
                    '' MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " " & IIf(k = dtCurr.Rows.Count - 1, "BorderRightSilver", "BorderRight") & " questions Bold'>&nbsp;" & strAnchor & "" & IIf(dblHTPOQty = 0, "", Format(dblHTPOQty, "##,##0;(##,###)")) & "</a></td>")
                    For k = 0 To dtCurr.Rows.Count - 1
                        drCol = dtTemp.Select(" GroupID1 = '" & Trim(strGroupID1) & "' " _
                            & " And GroupID2 = '" & Trim(strGroupID2) & "' " _
                            & " And GroupID3 = '" & Trim(strGroupID3) & "' " _
                            & " And ColumnID2 = '" & Trim(dtCurr.Rows(k).Item("ColumnID2")) & "' ")
                        dblPOQty = 0 : dblPOValue = 0
                        For kj = 0 To drCol.Length - 1
                            dblPOQty += drCol(kj).Item("POQty")
                            dblPOValue += drCol(kj).Item("POValue")
                        Next
                        dblT2TPOQty(k) += dblPOQty : dblT2TPOValue(k) += dblPOValue
                        dblT1TPOQty(k) += dblPOQty : dblT1TPOValue(k) += dblPOValue
                        dblGTPOQty(k) += dblPOQty : dblGTPOValue(k) += dblPOValue

                        strValue = "|98~" & Trim(dtCurr.Rows(k).Item("ColumnID2")) & "~" & Trim(dtCurr.Rows(k).Item("ColumnName2")) _
                            & "|" & strGroupString
                        strAnchor = GetAnchorString(strValue)
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions Bold'>" & strAnchor & "" & IIf(dblPOQty = 0, "&nbsp;", Format(dblPOQty, "##,##0;(##,###)")) & "</a></td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " " & IIf(k = dtCurr.Rows.Count - 1, "BorderRightSilver", "BorderRight") & " questions Bold'>" & strAnchor & "" & IIf(dblPOValue = 0, "&nbsp;", Format(dblPOValue, "##,##0.00;(##,###.00)")) & "</a></td>")
                    Next
                    ' -------------------------------------------------------------------------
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
                    strAnchor = GetAnchorString(strGroupString, intReportLevel > 2)

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & "Sub Total</a>&nbsp;</td>")

                    ' ---- Print Column Values ------------------------------------------------
                    k = 0 : dblHTPOQty = 0
                    Do While k < dtCol.Rows.Count
                        strColumnID1 = Trim(dtCol.Rows(k).Item("ColumnID1"))

                        While k < dtCol.Rows.Count
                            If Trim(dtCol.Rows(k).Item("ColumnID1")) <> strColumnID1 Then Exit While

                            strValue = strXValueSelIdx(3) & "~" & Trim(dtCol.Rows(k).Item("ColumnID1")) & "~" & Trim(dtCol.Rows(k).Item("ColumnName1")) _
                                & "|98~" & Trim(dtCol.Rows(k).Item("ColumnID2")) & "~" & Trim(dtCol.Rows(k).Item("ColumnName2")) _
                                & "|" & strGroupString
                            strAnchor = GetAnchorString(strValue)
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT2POQty(k) = 0, "&nbsp;", Format(dblT2POQty(k), "##,##0;(##,###)")) & "</a></td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT2POValue(k) = 0, "&nbsp;", Format(dblT2POValue(k), "##,##0.00;(##,###.00)")) & "</a></td>")

                            k = k + 1
                        End While
                    Loop
                    ' -------------------------------------------------------------------------

                    For k = 0 To dtCurr.Rows.Count - 1
                        strValue = "|98~" & Trim(dtCurr.Rows(k).Item("ColumnID2")) & "~" & Trim(dtCurr.Rows(k).Item("ColumnName2")) _
                            & "|" & strGroupString
                        strAnchor = GetAnchorString(strValue)
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT2TPOQty(k) = 0, "&nbsp;", Format(dblT2TPOQty(k), "##,##0;(##,###)")) & "</a></td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop " & IIf(k = dtCurr.Rows.Count - 1, "BorderRightSilver", "BorderRight") & " questions Bold'>" & strAnchor & IIf(dblT2TPOValue(k) = 0, "&nbsp;", Format(dblT2TPOValue(k), "##,##0.00;(##,###.00)")) & "</a></td>")
                    Next
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                End If
                intT1Count += 1
                ' -------------------------------------------------------------------------
            Loop       ' Group Loop
            ' ---- Print Group 1 Footer - Totals --------------------------------------
            If Trim(strGroupName1) <> "" And intT1Count > 1 Then
                strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1)
                strAnchor = GetAnchorString(strGroupString, intReportLevel > 2)

                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='38%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & "Total</a>&nbsp;</td>")

                ' ---- Print Column Values ------------------------------------------------
                k = 0 : dblHTPOQty = 0
                Do While k < dtCol.Rows.Count
                    strColumnID1 = Trim(dtCol.Rows(k).Item("ColumnID1"))

                    While k < dtCol.Rows.Count
                        If Trim(dtCol.Rows(k).Item("ColumnID1")) <> strColumnID1 Then Exit While

                        strValue = strXValueSelIdx(3) & "~" & Trim(dtCol.Rows(k).Item("ColumnID1")) & "~" & Trim(dtCol.Rows(k).Item("ColumnName1")) _
                            & "|98~" & Trim(dtCol.Rows(k).Item("ColumnID2")) & "~" & Trim(dtCol.Rows(k).Item("ColumnName2")) _
                            & "|" & strGroupString
                        strAnchor = GetAnchorString(strValue)
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT1POQty(k) = 0, "&nbsp;", Format(dblT1POQty(k), "##,##0;(##,###)")) & "</a></td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT1POValue(k) = 0, "&nbsp;", Format(dblT1POValue(k), "##,##0.00;(##,###.00)")) & "</a></td>")

                        k = k + 1
                    End While
                Loop
                ' -------------------------------------------------------------------------

                For k = 0 To dtCurr.Rows.Count - 1
                    strValue = "|98~" & Trim(dtCurr.Rows(k).Item("ColumnID2")) & "~" & Trim(dtCurr.Rows(k).Item("ColumnName2")) _
                        & "|" & strGroupString
                    strAnchor = GetAnchorString(strValue)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & strAnchor & IIf(dblT1TPOQty(k) = 0, "", Format(dblT1TPOQty(k), "##,##0;(##,###)")) & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop " & IIf(k = dtCurr.Rows.Count - 1, "BorderRightSilver", "BorderRight") & "  questions Bold'>" & strAnchor & IIf(dblT1TPOValue(k) = 0, "&nbsp;", Format(dblT1TPOValue(k), "##,##0.00;(##,###.00)")) & "</a></td>")
                Next
                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            End If
            ' -------------------------------------------------------------------------
        End While       ' Group Loop

        ' ---- Print Summary - Grand Totals ---------------------------------------
        strAnchor = GetAnchorString("", intReportLevel > 2)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' width='25%' align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & strAnchor & "Grand Total</a>&nbsp;</td>")
        ' ---- Print Column Values ------------------------------------------------
        k = 0 : dblHTPOQty = 0
        Do While k < dtCol.Rows.Count
            strColumnID1 = Trim(dtCol.Rows(k).Item("ColumnID1"))

            'dblHTPOQty += dblGPOQty(k)
            'strValue = strXValueSelIdx(3) & "~" & Trim(dtCol.Rows(k).Item("ColumnID1")) & "~" & Trim(dtCol.Rows(k).Item("ColumnName1"))
            'strAnchor = GetAnchorString(strValue)
            'MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>&nbsp;" & strAnchor & IIf(dblGPOQty(k) = 0, "", Format(dblGPOQty(k), "##,##0;(##,###)")) & "<a/></td>")

            While k < dtCol.Rows.Count
                If Trim(dtCol.Rows(k).Item("ColumnID1")) <> strColumnID1 Then Exit While
                strValue = strXValueSelIdx(3) & "~" & Trim(dtCol.Rows(k).Item("ColumnID1")) & "~" & Trim(dtCol.Rows(k).Item("ColumnName1")) _
                    & "|98~" & Trim(dtCol.Rows(k).Item("ColumnID2")) & "~" & Trim(dtCol.Rows(k).Item("ColumnName2"))
                strAnchor = GetAnchorString(strValue)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & strAnchor & IIf(dblGPOQty(k) = 0, "&nbsp;", Format(dblGPOQty(k), "##,##0;(##,###)")) & "<a/></td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & strAnchor & IIf(dblGPOValue(k) = 0, "&nbsp;", Format(dblGPOValue(k), "##,##0.00;(##,###.00)")) & "<a/></td>")

                k = k + 1
            End While
        Loop
        ' -------------------------------------------------------------------------

        'MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>&nbsp;" & strAnchor & IIf(dblHTPOQty = 0, "", Format(dblHTPOQty, "##,##0;(##,###)")) & "<a/></td>")
        For k = 0 To dtCurr.Rows.Count - 1
            strValue = "|98~" & Trim(dtCurr.Rows(k).Item("ColumnID2")) & "~" & Trim(dtCurr.Rows(k).Item("ColumnName2"))
            strAnchor = GetAnchorString(strValue)
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & strAnchor & IIf(dblGTPOQty(k) = 0, "&nbsp;", Format(dblGTPOQty(k), "##,##0;(##,###)")) & "<a/></td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver " & IIf(k = dtCurr.Rows.Count - 1, "BorderRightSilver", "BorderRightWhite") & "  questions Bold'>" & strAnchor & IIf(dblGTPOValue(k) = 0, "&nbsp;", Format(dblGTPOValue(k), "##,##0.00;(##,###.00)")) & "<a/></td>")
        Next
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr></table><br /><br /><br />")
        ' -------------------------------------------------------------------------

    End Sub
    Public Sub FormatReportColumn(ByVal intMode As Integer)
        Dim strValue, strValue2, strColumnHeading As String
        strColumnHeading = "" : strValue = "" : strValue2 = ""
        If Trim(strXCaption(0)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(2))

        Select Case Val(arrParamString(21))
            Case 11                 ' Open Only
                strValue &= "Open Orders (Open or On Hold, which are balance to ship)"
            Case 50                 ' Cancelled POs only
                strValue &= "Orders Cancelled"
            Case 80                 ' Short Shipped or Open POs only
                strValue &= "Short Shipped"
            Case 65                 ' Shipped Only
                strValue &= "Orders actually Shipped"
            Case 75                 ' Order Booking
                strValue &= "Order Booking"
            Case Else               ' Total Business
                strValue &= "Total Business (Shipped + Balance to Ship)"
        End Select
        strValue2 = IIf(Val(arrParamString(24)) = 1, "Order Booking", "Shipment Target / Actual")

        MISReportFx.PutValue(intMode, "<table id='tblHeader1' class='tblHeader1' cellspacing='0' cellpadding='2' border='0' width='100%'>")


        Dim intCol, intCol1Count As Integer
        Dim strRow1, strRow2, strRow3, strColID1, strColDs1 As String

        ' ---- Print Particulars Column -------------------------------------------
        strRow1 = "<tr>" & vbNewLine _
            & "<td colspan='3' width='25%' align=center valign=middle class='Header silver BorderLeftSilver BorderTopSilver BorderRightWhite questions Bold'>" & vbNewLine _
            & "<big>" & strValue & "</big></td>" & vbNewLine
        strRow2 = "<tr>" & vbNewLine _
            & "<td colspan='3' rowspan='2' width='25%' align=center valign=middle class='Header silver BorderLeftSilver BorderTopWhite BorderRightWhite questions Bold'>" & vbNewLine _
            & "" & strColumnHeading & "</td>" & vbNewLine
        strRow3 = "<tr>" & vbNewLine
        intTotalColumn = 3
        ' -------------------------------------------------------------------------

        ' ---- Print Dynamic Columns ----------------------------------------------
        intCol = 0
        While intCol < dtCol.Rows.Count             ' Group 1 Loop
            strColID1 = dtCol.Rows(intCol).Item("ColumnID1")
            strColDs1 = Trim(dtCol.Rows(intCol).Item("ColumnName1"))
            intCol1Count = 0
            Do While intCol < dtCol.Rows.Count             ' Group 2 Loop
                If dtCol.Rows(intCol).Item("ColumnID1") <> strColID1 Then Exit Do

                '' strColumnName2 = Trim(dtCol.Rows(intCol).Item("ColumnName2"))
                strValue = Trim(dtCol.Rows(intCol).Item("ColumnName2"))
                If Trim(strValue) = "" Then strValue = "--"
                strRow2 &= "<td colspan='2' align='center' valign='middle' class='Header silver BorderTopWhite BorderRightWhite questions Bold'>" & vbNewLine _
                     & "" & strValue & "</td>" & vbNewLine

                strRow3 &= "<td align='center' valign='middle' class='Header silver BorderTopWhite BorderRightWhite questions Bold'>Qty</td>" & vbNewLine _
                    & "<td align='center' valign='middle' class='Header silver BorderTopWhite BorderRightWhite questions Bold'>Value</td>" & vbNewLine

                intTotalColumn += 2
                intCol1Count += 2
                intCol += 1
            Loop
            strRow1 &= "<td align='center' valign='middle' colspan='" & intCol1Count & "' class='Header silver BorderTopSilver BorderRightWhite questions Bold'>" & vbNewLine _
                 & "" & Trim(strColDs1) & "</td>" & vbNewLine
        End While
        ' -------------------------------------------------------------------------

        ' ---- Print Total Columns ------------------------------------------------
        strRow1 &= "<td align='center' valign='middle' colspan='" & (dtCurr.Rows.Count * 2) & "' class='Header silver BorderTopSilver BorderRightSilver questions Bold'>" & vbNewLine _
             & "TOTAL</td>" & vbNewLine

        For intCol = 0 To dtCurr.Rows.Count - 1
            strValue = Trim(dtCurr.Rows(intCol).Item("ColumnName2"))
            If Trim(strValue) = "" Then strValue = "--"
            strRow2 &= "<td colspan='2' align='center' valign='middle' class='Header silver BorderTopWhite " & IIf(intCol = dtCurr.Rows.Count - 1, "BorderRightSilver", "BorderRightWhite") & " questions Bold'>" & vbNewLine _
                 & "" & strValue & "</td>" & vbNewLine
            strRow3 &= "<td align='center' valign='middle' class='Header silver BorderTopWhite BorderRightWhite questions Bold'>Qty</td>" & vbNewLine _
                & "<td align='center' valign='middle' class='Header silver BorderTopWhite " & IIf(intCol = dtCurr.Rows.Count - 1, "BorderRightSilver", "BorderRightWhite") & " questions Bold'>Value</td>" & vbNewLine
            intTotalColumn += 2
        Next
        ' -------------------------------------------------------------------------

        MISReportFx.PutValue(intMode, strRow1)
        MISReportFx.PutValue(intMode, strRow2)
        MISReportFx.PutValue(intMode, strRow3)
    End Sub
    Private Function GetAnchorString(ByVal ReplaceStringValue As String, Optional ByVal Detail As Boolean = True)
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
        Else

            ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") & "25~0|26~0|27~0|29~1|38~7" _
                & "|59~" & (arrParamString(25) & "," & arrParamString(26) & "," & arrParamString(27))
        End If
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & IIf(Detail, "7", "0") & Chr(34) & ", " _
             & Chr(34) & IIf(Detail, "MIS088", "MIS085") & Chr(34) & ", " _
             & Chr(34) & IIf(Detail, "401071000", "401073000") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamInfo, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillFullText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strRowDataString, "#", "%23"), "&", "%26") & Chr(34) & ")'>"
        ' -------------------------------------------------------------------------

        Return strAnchorString
    End Function
#End Region

#Region " Version 1 "
    Private Sub GeneratePOStatusColumnarReportV1(ByVal intMode As Integer)
        Dim i, j, k, kj, intT1Count, intT2Count, intGroup3Count As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strColumnID1, strValue, strAnchor, strGroupString As String
        Dim dblPOQty, dblHTPOQty, dblT2POQty(), dblT1POQty(), dblGPOQty() As Double
        Dim dblPOValue, dblT2POValue(), dblT1POValue(), dblGPOValue() As Double
        Dim dblT2TPOValue(), dblT1TPOValue(), dblGTPOValue() As Double
        Dim blnGroup1Printed, blnGroup2Printed As Boolean
        Dim drCol() As DataRow
        '----------------------------------------------------------

        FormatReportColumn(intMode)

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='7' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------

        i = 0 : j = 0 : ReDim dblGPOQty(dtCol.Rows.Count - 1) : ReDim dblGPOValue(dtCol.Rows.Count - 1) : ReDim dblGTPOValue(dtCurr.Rows.Count - 1)
        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : blnGroup1Printed = False
            intT1Count = 0 : ReDim dblT1POQty(dtCol.Rows.Count - 1) : ReDim dblT1POValue(dtCol.Rows.Count - 1) : ReDim dblT1TPOValue(dtCurr.Rows.Count - 1)

            Do While i < dtTemp.Rows.Count             ' Group 2 Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit Do
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : blnGroup2Printed = False
                intT2Count = 0 : ReDim dblT2POQty(dtCol.Rows.Count - 1) : ReDim dblT2POValue(dtCol.Rows.Count - 1) : ReDim dblT2TPOValue(dtCurr.Rows.Count - 1)
                intGroup3Count = dtTemp.Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ").Length

                While i < dtTemp.Rows.Count     ' Detail Loop
                    If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Then Exit While
                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))

                    ' ---- Print Group Header 1 -----------------------------------------------
                    If Trim(strGroupID1) <> "" And Not blnGroup1Printed Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver questions Bold'>" & Trim(strGroupName1) & "</td>")
                        For k = 1 To intTotalColumn - 3 '' dtCol.Rows.Count + dtCurr.Rows.Count
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(k = intTotalColumn - 3, "BorderRightSilver", "BorderRight") & " BorderTopSilver questions Bold'>&nbsp;</td>")
                        Next
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        blnGroup1Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 2 -----------------------------------------------
                    If Trim(strGroupID2) <> "" And Not blnGroup2Printed And intGroup3Count > 1 Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' align='left' valign='top' class='BorderRight " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>" & Trim(strGroupName2) & "</td>")
                        For k = 1 To intTotalColumn - 3 '' dtCol.Rows.Count + dtCurr.Rows.Count
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(k = intTotalColumn - 3, "BorderRightSilver", "BorderRight") & " " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;</td>")
                        Next
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        blnGroup2Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Details ------------------------------------------------------
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3)
                    strAnchor = GetAnchorString(strGroupString, intReportLevel > 2)

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    If intGroup3Count > 1 Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questions'>" & strAnchor & IIf(Trim(dtTemp.Rows(i).Item("GroupName3")) = "", Trim(dtTemp.Rows(i).Item("GroupName2")), Trim(dtTemp.Rows(i).Item("GroupName3"))) & "</a>&nbsp;</td>")
                    Else
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='38%' align='left' valign='top' class='" & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName2"))) _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "" Or Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", " - ") _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName3"))) _
                            & "</a>&nbsp;</td>")
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Column Values ------------------------------------------------
                    k = 0 : dblHTPOQty = 0
                    Do While k < dtCol.Rows.Count
                        strColumnID1 = Trim(dtCol.Rows(k).Item("ColumnID1"))

                        dblPOQty = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "Sum(POQty)", _
                            "GroupID1 = '" & Trim(strGroupID1) & "' And GroupID2 = '" & Trim(strGroupID2) & "' " _
                                & " And GroupID3 = '" & Trim(strGroupID3) & "' And ColumnID1 = '" & Trim(strColumnID1) & "'")
                        dblHTPOQty += dblPOQty
                        dblT2POQty(k) += dblPOQty
                        dblT1POQty(k) += dblPOQty
                        dblGPOQty(k) += dblPOQty

                        strValue = strXValueSelIdx(3) & "~" & Trim(dtCol.Rows(k).Item("ColumnID1")) & "~" & Trim(dtCol.Rows(k).Item("ColumnName1")) _
                            & "|" & strGroupString
                        strAnchor = GetAnchorString(strValue)
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>&nbsp;" & strAnchor & "" & IIf(dblPOQty = 0, "", Format(dblPOQty, "##,##0;(##,###)")) & "</a></td>")

                        While k < dtCol.Rows.Count
                            If Trim(dtCol.Rows(k).Item("ColumnID1")) <> strColumnID1 Then Exit While

                            drCol = dtTemp.Select(" GroupID1 = '" & Trim(strGroupID1) & "' " _
                                & " And GroupID2 = '" & Trim(strGroupID2) & "' " _
                                & " And GroupID3 = '" & Trim(strGroupID3) & "' " _
                                & " And ColumnID1 = '" & Trim(strColumnID1) & "' " _
                                & " And ColumnID2 = '" & Trim(dtCol.Rows(k).Item("ColumnID2")) & "' ")
                            dblPOValue = 0
                            If drCol.Length > 0 Then
                                dblPOValue = drCol(0).Item("POValue")
                                dblT2POValue(k) += dblPOValue
                                dblT1POValue(k) += dblPOValue
                                dblGPOValue(k) += dblPOValue
                            End If

                            strValue = strXValueSelIdx(3) & "~" & Trim(dtCol.Rows(k).Item("ColumnID1")) & "~" & Trim(dtCol.Rows(k).Item("ColumnName1")) _
                                & "|98~" & Trim(dtCol.Rows(k).Item("ColumnID2")) & "~" & Trim(dtCol.Rows(k).Item("ColumnName2")) _
                                & "|" & strGroupString
                            strAnchor = GetAnchorString(strValue)
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>&nbsp;" & strAnchor & "" & IIf(dblPOValue = 0, "", Format(dblPOValue, "##,##0.00;(##,###.00)")) & "</a></td>")

                            k = k + 1
                        End While
                    Loop
                    ' -------------------------------------------------------------------------

                    ' ---- Print Hotizontal Totals --------------------------------------------
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " " & IIf(k = dtCurr.Rows.Count - 1, "BorderRightSilver", "BorderRight") & " questions Bold'>&nbsp;" & strAnchor & "" & IIf(dblHTPOQty = 0, "", Format(dblHTPOQty, "##,##0;(##,###)")) & "</a></td>")
                    For k = 0 To dtCurr.Rows.Count - 1
                        drCol = dtTemp.Select(" GroupID1 = '" & Trim(strGroupID1) & "' " _
                            & " And GroupID2 = '" & Trim(strGroupID2) & "' " _
                            & " And GroupID3 = '" & Trim(strGroupID3) & "' " _
                            & " And ColumnID2 = '" & Trim(dtCurr.Rows(k).Item("ColumnID2")) & "' ")
                        dblPOValue = 0
                        For kj = 0 To drCol.Length - 1
                            dblPOValue += drCol(kj).Item("POValue")
                        Next
                        dblT2TPOValue(k) += dblPOValue
                        dblT1TPOValue(k) += dblPOValue
                        dblGTPOValue(k) += dblPOValue

                        strValue = "|98~" & Trim(dtCurr.Rows(k).Item("ColumnID2")) & "~" & Trim(dtCurr.Rows(k).Item("ColumnName2")) _
                            & "|" & strGroupString
                        strAnchor = GetAnchorString(strValue)
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " " & IIf(k = dtCurr.Rows.Count - 1, "BorderRightSilver", "BorderRight") & " questions Bold'>&nbsp;" & strAnchor & "" & IIf(dblPOValue = 0, "", Format(dblPOValue, "##,##0.00;(##,###.00)")) & "</a></td>")
                    Next
                    ' -------------------------------------------------------------------------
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
                    strAnchor = GetAnchorString(strGroupString, intReportLevel > 2)

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & "Sub Total</a>&nbsp;</td>")

                    ' ---- Print Column Values ------------------------------------------------
                    k = 0 : dblHTPOQty = 0
                    Do While k < dtCol.Rows.Count
                        strColumnID1 = Trim(dtCol.Rows(k).Item("ColumnID1"))

                        dblHTPOQty += dblT2POQty(k)
                        strValue = strXValueSelIdx(3) & "~" & Trim(dtCol.Rows(k).Item("ColumnID1")) & "~" & Trim(dtCol.Rows(k).Item("ColumnName1")) _
                            & "|" & strGroupString
                        strAnchor = GetAnchorString(strValue)
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & strAnchor & IIf(dblT2POQty(k) = 0, "", Format(dblT2POQty(k), "##,##0;(##,###)")) & "</a></td>")

                        While k < dtCol.Rows.Count
                            If Trim(dtCol.Rows(k).Item("ColumnID1")) <> strColumnID1 Then Exit While

                            strValue = strXValueSelIdx(3) & "~" & Trim(dtCol.Rows(k).Item("ColumnID1")) & "~" & Trim(dtCol.Rows(k).Item("ColumnName1")) _
                                & "|98~" & Trim(dtCol.Rows(k).Item("ColumnID2")) & "~" & Trim(dtCol.Rows(k).Item("ColumnName2")) _
                                & "|" & strGroupString
                            strAnchor = GetAnchorString(strValue)
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & strAnchor & IIf(dblT2POValue(k) = 0, "", Format(dblT2POValue(k), "##,##0.00;(##,###.00)")) & "</a></td>")

                            k = k + 1
                        End While
                    Loop
                    ' -------------------------------------------------------------------------

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & strAnchor & IIf(dblHTPOQty = 0, "", Format(dblHTPOQty, "##,##0;(##,###)")) & "</a></td>")

                    For k = 0 To dtCurr.Rows.Count - 1
                        strValue = "|98~" & Trim(dtCurr.Rows(k).Item("ColumnID2")) & "~" & Trim(dtCurr.Rows(k).Item("ColumnName2")) _
                            & "|" & strGroupString
                        strAnchor = GetAnchorString(strValue)
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop " & IIf(k = dtCurr.Rows.Count - 1, "BorderRightSilver", "BorderRight") & " questions Bold'>&nbsp;" & strAnchor & IIf(dblT2TPOValue(k) = 0, "", Format(dblT2TPOValue(k), "##,##0.00;(##,###.00)")) & "</a></td>")
                    Next
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                End If
                intT1Count += 1
                ' -------------------------------------------------------------------------
            Loop       ' Group Loop
            ' ---- Print Group 1 Footer - Totals --------------------------------------
            If Trim(strGroupName1) <> "" And intT1Count > 1 Then
                strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1)
                strAnchor = GetAnchorString(strGroupString, intReportLevel > 2)

                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='38%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & "Total</a>&nbsp;</td>")

                ' ---- Print Column Values ------------------------------------------------
                k = 0 : dblHTPOQty = 0
                Do While k < dtCol.Rows.Count
                    strColumnID1 = Trim(dtCol.Rows(k).Item("ColumnID1"))

                    dblHTPOQty += dblT1POQty(k)
                    strValue = strXValueSelIdx(3) & "~" & Trim(dtCol.Rows(k).Item("ColumnID1")) & "~" & Trim(dtCol.Rows(k).Item("ColumnName1")) _
                        & "|" & strGroupString
                    strAnchor = GetAnchorString(strValue)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & strAnchor & IIf(dblT1POQty(k) = 0, "", Format(dblT1POQty(k), "##,##0;(##,###)")) & "</a></td>")

                    While k < dtCol.Rows.Count
                        If Trim(dtCol.Rows(k).Item("ColumnID1")) <> strColumnID1 Then Exit While

                        strValue = strXValueSelIdx(3) & "~" & Trim(dtCol.Rows(k).Item("ColumnID1")) & "~" & Trim(dtCol.Rows(k).Item("ColumnName1")) _
                            & "|98~" & Trim(dtCol.Rows(k).Item("ColumnID2")) & "~" & Trim(dtCol.Rows(k).Item("ColumnName2")) _
                            & "|" & strGroupString
                        strAnchor = GetAnchorString(strValue)
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & strAnchor & IIf(dblT1POValue(k) = 0, "", Format(dblT1POValue(k), "##,##0.00;(##,###.00)")) & "</a></td>")

                        k = k + 1
                    End While
                Loop
                ' -------------------------------------------------------------------------

                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & strAnchor & IIf(dblHTPOQty = 0, "", Format(dblHTPOQty, "##,##0;(##,###)")) & "</a></td>")
                For k = 0 To dtCurr.Rows.Count - 1
                    strValue = "|98~" & Trim(dtCurr.Rows(k).Item("ColumnID2")) & "~" & Trim(dtCurr.Rows(k).Item("ColumnName2")) _
                        & "|" & strGroupString
                    strAnchor = GetAnchorString(strValue)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop " & IIf(k = dtCurr.Rows.Count - 1, "BorderRightSilver", "BorderRight") & "  questions Bold'>&nbsp;" & strAnchor & IIf(dblT1TPOValue(k) = 0, "", Format(dblT1TPOValue(k), "##,##0.00;(##,###.00)")) & "</a></td>")
                Next
                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            End If
            ' -------------------------------------------------------------------------
        End While       ' Group Loop

        ' ---- Print Summary - Grand Totals ---------------------------------------
        strAnchor = GetAnchorString("", intReportLevel > 2)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' width='25%' align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & strAnchor & "Grand Total</a>&nbsp;</td>")
        ' ---- Print Column Values ------------------------------------------------
        k = 0 : dblHTPOQty = 0
        Do While k < dtCol.Rows.Count
            strColumnID1 = Trim(dtCol.Rows(k).Item("ColumnID1"))

            dblHTPOQty += dblGPOQty(k)
            strValue = strXValueSelIdx(3) & "~" & Trim(dtCol.Rows(k).Item("ColumnID1")) & "~" & Trim(dtCol.Rows(k).Item("ColumnName1"))
            strAnchor = GetAnchorString(strValue)
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>&nbsp;" & strAnchor & IIf(dblGPOQty(k) = 0, "", Format(dblGPOQty(k), "##,##0;(##,###)")) & "<a/></td>")

            While k < dtCol.Rows.Count
                If Trim(dtCol.Rows(k).Item("ColumnID1")) <> strColumnID1 Then Exit While
                strValue = strXValueSelIdx(3) & "~" & Trim(dtCol.Rows(k).Item("ColumnID1")) & "~" & Trim(dtCol.Rows(k).Item("ColumnName1")) _
                    & "|98~" & Trim(dtCol.Rows(k).Item("ColumnID2")) & "~" & Trim(dtCol.Rows(k).Item("ColumnName2"))
                strAnchor = GetAnchorString(strValue)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>&nbsp;" & strAnchor & IIf(dblGPOValue(k) = 0, "", Format(dblGPOValue(k), "##,##0.00;(##,###.00)")) & "<a/></td>")

                k = k + 1
            End While
        Loop
        ' -------------------------------------------------------------------------

        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>&nbsp;" & strAnchor & IIf(dblHTPOQty = 0, "", Format(dblHTPOQty, "##,##0;(##,###)")) & "<a/></td>")
        For k = 0 To dtCurr.Rows.Count - 1
            strValue = "|98~" & Trim(dtCurr.Rows(k).Item("ColumnID2")) & "~" & Trim(dtCurr.Rows(k).Item("ColumnName2"))
            strAnchor = GetAnchorString(strValue)
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver " & IIf(k = dtCurr.Rows.Count - 1, "BorderRightSilver", "BorderRightWhite") & "  questions Bold'>&nbsp;" & strAnchor & IIf(dblGTPOValue(k) = 0, "", Format(dblGTPOValue(k), "##,##0.00;(##,###.00)")) & "<a/></td>")
        Next
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr></table><br /><br /><br />")
        ' -------------------------------------------------------------------------

    End Sub
    Public Sub FormatReportColumnV1(ByVal intMode As Integer)
        Dim strValue, strValue2, strColumnHeading As String
        strColumnHeading = "" : strValue = "" : strValue2 = ""
        If Trim(strXCaption(0)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(2))

        Select Case Val(arrParamString(21))
            Case 11                 ' Open Only
                strValue &= "Open Orders (Open or On Hold, which are balance to ship)"
            Case 50                 ' Cancelled POs only
                strValue &= "Orders Cancelled"
            Case 80                 ' Short Shipped
                strValue &= "Short Shipped"
            Case 65                 ' Shipped Only
                strValue &= "Orders actually Shipped"
            Case 75                 ' Order Booking
                strValue &= "Order Booking"
            Case Else               ' Total Business
                strValue &= "Total Business (Shipped + Balance to Ship)"
        End Select
        strValue2 = IIf(Val(arrParamString(24)) = 1, "Order Booking", "Shipment Target / Actual")

        MISReportFx.PutValue(intMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")


        Dim intCol, intCol1Count As Integer
        Dim strRow1, strRow2, strColID1, strColDs1 As String

        ' ---- Print Particulars Column -------------------------------------------
        strRow1 = "<tr>" & vbNewLine _
            & "<td colspan='3' width='25%' align=center valign=middle class='silver BorderLeftSilver BorderTopSilver BorderRightWhite questions Bold'>" & vbNewLine _
            & "<big>" & strValue & "</big></td>" & vbNewLine
        strRow2 = "<tr>" & vbNewLine _
            & "<td colspan='3' width='25%' align=center valign=middle class='silver BorderLeftSilver BorderTopWhite BorderRightWhite questions Bold'>" & vbNewLine _
            & "" & strColumnHeading & "</td>" & vbNewLine
        intTotalColumn = 3
        ' -------------------------------------------------------------------------

        ' ---- Print Dynamic Columns ----------------------------------------------
        intCol = 0
        While intCol < dtCol.Rows.Count             ' Group 1 Loop
            strColID1 = dtCol.Rows(intCol).Item("ColumnID1")
            strColDs1 = Trim(dtCol.Rows(intCol).Item("ColumnName1"))
            intCol1Count = 1
            strRow2 &= "<td align=center valign=middle class='silver BorderTopWhite BorderRightWhite questions Bold'>Qty</td>" & vbNewLine
            intTotalColumn += 1
            Do While intCol < dtCol.Rows.Count             ' Group 2 Loop
                If dtCol.Rows(intCol).Item("ColumnID1") <> strColID1 Then Exit Do

                '' strColumnName2 = Trim(dtCol.Rows(intCol).Item("ColumnName2"))
                strValue = Trim(dtCol.Rows(intCol).Item("ColumnName2"))
                If Trim(strValue) = "" Then strValue = "--"
                strRow2 &= "<td align=center valign=middle class='silver BorderTopWhite BorderRightWhite questions Bold'>" & vbNewLine _
                     & "" & strValue & "</td>" & vbNewLine
                intTotalColumn += 1

                intCol1Count += 1
                intCol += 1
            Loop
            strRow1 &= "<td align=center valign=middle colspan='" & intCol1Count & "' class='silver BorderTopSilver BorderRightWhite questions Bold'>" & vbNewLine _
                 & "" & Trim(strColDs1) & "</td>" & vbNewLine
        End While
        ' -------------------------------------------------------------------------

        ' ---- Print Total Columns ------------------------------------------------
        strRow1 &= "<td align=center valign=middle colspan='" & (dtCurr.Rows.Count + 1) & "' class='silver BorderTopSilver BorderRightSilver questions Bold'>" & vbNewLine _
             & "TOTAL</td>" & vbNewLine
        strRow2 &= "<td align=center valign=middle class='silver BorderTopWhite BorderRightWhite questions Bold'>Qty</td>" & vbNewLine
        intTotalColumn += 1

        For intCol = 0 To dtCurr.Rows.Count - 1
            strValue = Trim(dtCurr.Rows(intCol).Item("ColumnName2"))
            If Trim(strValue) = "" Then strValue = "--"
            strRow2 &= "<td align=center valign=middle class='silver BorderTopWhite " & IIf(intCol = dtCurr.Rows.Count - 1, "BorderRightSilver", "BorderRightWhite") & " questions Bold'>" & vbNewLine _
                 & "" & strValue & "</td>" & vbNewLine
            intTotalColumn += 1
        Next
        ' -------------------------------------------------------------------------

        MISReportFx.PutValue(intMode, strRow1)
        MISReportFx.PutValue(intMode, strRow2)
    End Sub
#End Region

#Region " Build Query "
    Public Function GeneratePOStatusColumnarQuery() As String
        Dim strQuery, strView, strMISView, strDateField, strWhere, strPOCur, strJoinPOAmt, strCurrCap, strCurrID As String

        strDateField = "" : strWhere = ""
        ' -- Date Field ----------------------------------------------------
        If Val(arrParamString(24)) = 1 Then                     ' Order Booking - Receipt Period
            strDateField = "POMIS.OrdBookDt"
        Else                                                    ' Shippment - Target / Actual
            strDateField = "POMIS.Dt"
        End If
        If Trim(strDateField) <> "" Then
            strWhere &= " And " & strDateField & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                " And DateAdd(d, -1, " & strDateField & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
        End If
        ' ------------------------------------------------------------------

        ' -- Where Clause --------------------------------------------------
        Select Case Val(arrParamString(21))
            Case 11                 ' Open Only
                strWhere &= " And POMIS.Status = 0 "
            Case 50                 ' Cancelled POs only
                strWhere &= " And POMIS.Status = 50 "
            Case 65                 ' Shipped Only
                strWhere &= " And POMIS.Status = 65 "
            Case 75                 ' Order Booking
                strWhere &= " And POMIS.Status in (0,20,50,65)"
            Case 80                 ' Short Shipped         Added by Vijay 2015-07-15
                ' strWhere &= " And POMIS.Status in ('00')"
                strWhere &= " And POMIS.Status in (0,20,50,65) "
            Case Else               ' Total Business
                strWhere &= " And POMIS.Status in (0,65) "
        End Select
        ' ------------------------------------------------------------------

        ' -- PO Types ------------------------------------------------------
        strWhere &= " And Convert(int, POHdr.POType) < 50 "
        If Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then
            strWhere &= " And Convert(int, POHdr.POType) in (" & Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) & ") "
        End If
        ' ------------------------------------------------------------------

        strMISView = MISReportFx.GetPOMISView(Val(arrParamString(21)), Val(arrParamString(25)), Val(arrParamString(26)), Val(arrParamString(27)))

        ' -- Currency Conversion -------------------------------------------
        ' PO Value
        strJoinPOAmt = " Left Join GenCurrecyMst gdPOCurr on gdPOCurr.GenRowID = ISNULL(POHdr.CurrencyID,'') " & _
            " 	And gdPOCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
            " 			Where gdCurr1.GenRowID = gdPOCurr.GenRowID " & _
            "               And gdCurr1.ConvDate <= POMIS.Dt " & _
            "           Order by ConvDate Desc) "
        ' ------------------------------------------------------------------

        If Val(arrParamString(30)) = 0 Then
            strPOCur = "ISNULL(gdPOCurr.ConvUS,1)"
            strCurrCap = "'" & Trim(MISReportFx.CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name)) & "'"
            strCurrID = "'" & Trim(MISReportFx.CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.ID)) & "'"
        ElseIf Val(arrParamString(30)) = 2 Then
            strPOCur = "ISNULL(gdPOCurr.ConvINR,1)"
            strCurrCap = "'" & Trim(MISReportFx.CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name)) & "'"
            strCurrID = "'" & Trim(MISReportFx.CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.ID)) & "'"
        Else
            strPOCur = "1"
            strCurrCap = "(Case When ISNULL(gdCurr.Abbrv,'') <> '' Then ISNULL(gdCurr.Abbrv,'') Else ISNULL(gdCurr.MainDescr,'') End)"
            strCurrID = "ISNULL(POHdr.CurrencyID,'')"
        End If

        ' -- Build View ----------------------------------------------------
        strView = " Select " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, " & _
            " " & IIf(Trim(strXValueIDs(3)) = "", "''", Trim(strXValueIDs(3))) & " As ColumnID1, " & _
            " " & IIf(Trim(strXValue(3)) = "", "''", Trim(strXValue(3))) & " As ColumnName1, " & _
            " " & Trim(strCurrID) & " As ColumnID2, " & _
            " ColumnName2 = " & strCurrCap & ", " & _
            " ISNULL(POMIS.Qty,0) As POQty, ISNULL(POMIS.Value,0) * " & strPOCur & " As POValue " & _
            " From (" & strMISView & ") POMIS " & _
            " Inner Join POHdr on POHdr.pRowID = POMIS.POID " & _
            " Inner Join POItemHdr on POItemHdr.pRowID = POMIS.POItemHdrID " & _
            " Left Join GenMst gdCurr on gdCurr.pGenRowID = ISNULL(POHdr.CurrencyID,'') And gdCurr.GenID ='180' " & _
            " " & strJoinPOAmt & " " & _
            " 	" & strJoinON & " " & _
            " Where 1=1 " & strWhere & " " & strAddOnWhere & " "
        ' ------------------------------------------------------------------

        ' =================== Build Main Queries ==================================================================
        ' -- Load Data -----------------------------------------------------
        strQuery = " Select tbl.GroupID1, tbl.GroupName1, tbl.GroupID2, tbl.GroupName2, tbl.GroupID3, tbl.GroupName3, " & _
            " tbl.ColumnID1, tbl.ColumnName1, tbl.ColumnID2, tbl.ColumnName2, " & _
            " SUM(tbl.POQty) As POQty, SUM(tbl.POValue) As POValue " & _
            " From ( " & strView & " ) tbl " & _
            " Group by tbl.GroupID1, tbl.GroupName1, tbl.GroupID2, tbl.GroupName2, tbl.GroupID3, tbl.GroupName3, " & _
            "   tbl.ColumnID1, tbl.ColumnName1, tbl.ColumnID2, tbl.ColumnName2 " & _
            " Order By GroupName1, GroupName2, GroupName3, ColumnID1, ColumnName1, ColumnID2, ColumnName2 "
        ' ------------------------------------------------------------------

        '' -- Load Column Values --------------------------------------------
        'strQuery &= "           " & Chr(253) & "            " & _
        '    " Select tbl.ColumnID1, tbl.ColumnName1, tbl.ColumnID2, tbl.ColumnName2 " & _
        '    " From ( " & strView & " ) tbl " & _
        '    " Group by tbl.ColumnID1, tbl.ColumnName1, tbl.ColumnID2, tbl.ColumnName2 " & _
        '    " Order By ColumnID1, ColumnName1, ColumnID2, ColumnName2 "
        '' ------------------------------------------------------------------

        '' -- Load Distinct Currency ----------------------------------------
        'strQuery &= "           " & Chr(253) & "            " & _
        '    " Select tbl.ColumnID2, tbl.ColumnName2 " & _
        '    " From ( " & strView & " ) tbl " & _
        '    " Group by tbl.ColumnID2, tbl.ColumnName2 " & _
        '    " Order By ColumnID2, ColumnName2 "
        '' ------------------------------------------------------------------
        ' =========================================================================================================
        Return strQuery
    End Function
    Private Function GetAdditionalCriteria() As String
        Dim strSelQry As String

        strSelQry = ""

        ' -- Team Filter --------------------------------------------------
        strSelQry &= " And " & MISReportFx.POFxn.GetUserInPOTeamCount(, , MISReportFx.ContactType, MISReportFx.UserID, MISReportFx.IsSrMgmt, MISReportFx.ContactID, MISReportFx.AssoContactID) & " > 0 "
        ' -- End - Team Filter --------------------------------------------

        ' -- Selection Criteria --------------------------------------------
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


        '' 111 - Reserved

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

        '' Column Value = 18 => 39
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
            ' -- Period Range --------------------------------------------------
            strValue = ""
            If Val(arrParamString(24)) = 1 Then         ' Order Booking - Receipt Period
                strValue &= "Order Booking"
            Else                                            ' Shippment - Target / Actual
                strValue &= "Shipment Target / Actual"
            End If
            strSelCriteria &= IIf(Trim(strSelCriteria) = "", "", "; ") & "Period: " & strValue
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
