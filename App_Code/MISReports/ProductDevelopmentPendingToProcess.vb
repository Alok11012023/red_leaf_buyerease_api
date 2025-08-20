Imports Microsoft.VisualBasic

Public Class ProductDevelopmentPendingToProcess
    Private MISReportFx As MISReports
    Private ds As DataSet
    Private dtTemp, dtHdrCol As DataTable

    Private arrParamString(), arrParamText(), arrMoreParamInfo(), strXCaption(3), strXValue(3), strXValueIDs(3), strXValueSeq(3), strXValueIdx(3), strXValueSelIdx(3), strRowDataString As String
    Private strJoinON, strAddOnWhere, strSpecialSelCriteria, strColumnCaptionForValue, strValueFormat, strValue, strValue1 As String
    Private intTotalColumn, intReportLevel, iBColumnCount As Int16
    Private dtDate1, dtDate2 As Date
    Private bColumns(4) As Boolean

    Public Sub New(ByVal objMISRep As MISReports)
        MISReportFx = objMISRep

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
        strSpecialSelCriteria = "" : iBColumnCount = 0
        ' ---- Populate Include --------------------------------------------
        If Val(arrParamString(61)) > 0 Then bColumns(0) = True : iBColumnCount += 1
        If Val(arrParamString(62)) > 0 Then bColumns(1) = True : iBColumnCount += 1
        If Val(arrParamString(63)) > 0 Then bColumns(2) = True : iBColumnCount += 1
        If Val(arrParamString(64)) > 0 Then bColumns(3) = True : iBColumnCount += 1
        If Val(arrParamString(65)) > 0 Then bColumns(4) = True : iBColumnCount += 1
        If (Val(arrParamString(61)) + Val(arrParamString(62)) + Val(arrParamString(63)) + Val(arrParamString(64)) + Val(arrParamString(65))) < 1 Then bColumns(0) = True : iBColumnCount += 1
        ' ------------------------------------------------------------------

        ' ---- Dates -------------------------------------------------------
        dtDate1 = MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(2), MISReportFx.DateFormat)
        dtDate2 = MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(3), MISReportFx.DateFormat)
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
        Dim dv As DataView
        strQry = ""
        ' ============== Fetch Data ======================================================================
        MISReportFx.ProcessMessage = "Retrieving Data.."
        ' ---- Build Query ----------------------------------------------
        strQry = GenerateProductDevelopmentPendingToProcessQuery()
        ' ---------------------------------------------------------------

        ' -- Execute Query ----------------------------------------------
        Try
            ds = MISReportFx.CommonFxn.GetData(strQry)
            dtTemp = ds.Tables(0)

            dtHdrCol = dtTemp.DefaultView.ToTable(True, "ColumnID1", "ColumnName1")
            dv = dtHdrCol.DefaultView
            dv.Sort = "ColumnName1"
            dtHdrCol = dv.ToTable()

        Catch ex As Exception
            MISReportFx.Status = MISReports.enumStatus.ErrorInProcessing
            MISReportFx.ProcessMessage = ex.Message
            Exit Sub
        End Try

        If dtTemp.Rows.Count < 1 Then
            'Common Funtion Define in MISReports.vb------------------------------------By Deepak 27Nov 2014
            'If InStr("--6--8--", Val(MISReportFx.OpenMode)) < 1 Then
            '    MISReportFx.PutValue(MISReportFx.OpenMode, "<table width='100%' >")
            '    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            '    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='50%' align='right' valign='middle' >")
            '    MISReportFx.PutValue(MISReportFx.OpenMode, "<img src='../sysImages/smiley.gif' alt='No Records Found'/>")
            '    MISReportFx.PutValue(MISReportFx.OpenMode, "</td>")
            '    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='50%' align='left' valign='middle' >")
            '    MISReportFx.PutValue(MISReportFx.OpenMode, "<abbr class='questext2 Bold'>&nbsp;&nbsp;Congratulations...</abbr><br/><abbr class='questext2Big Bold'>&nbsp;&nbsp;Nothing is pending.</abbr>")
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
            MISReportFx.MakeFileXML(MISReportFx.OpenMode, dtTemp)
            MISReportFx.Status = MISReports.enumStatus.Completed
            Exit Sub
        End If
        ' ---------------------------------------------------------------

        ' -- Generate Report --------------------------------------------
        GenerateProductDevelopmentPendingToProcessReport(MISReportFx.OpenMode)
        ' ---------------------------------------------------------------

        ' -- Build Selection Criteria String -------------------------------
        strValue = BuildSelectionCriteriaMIS()
        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        ' ------------------------------------------------------------------

    End Sub

#Region " Format Report - Sample Pending to Process"
    Private Sub GenerateProductDevelopmentPendingToProcessReport(ByVal intMode As Integer)
        ' -- Format Report ----------------------------------------------
        Dim i, k, intT1Count, intT2Count, intT3Count, intGroup3Count, intGroup4Count As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strGroupID4, strGroupName4, strGroupString, strValue, strAnchor, strAnchorFilter, strColumnString As String
        Dim blnGroup1Printed, blnGroup2Printed, blnGroup3Printed As Boolean
        Dim intSMCount, intHTSMCount, intT3SMCount(), intT2SMCount(), intT1SMCount(), intGTSMCount() As Integer

        Dim drCol() As DataRow

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 Then Exit Sub
        ' -------------------------------------------------------------------------

        FormatReportColumn(intMode)
        i = 0 : strAnchorFilter = "" : ReDim intGTSMCount(dtHdrCol.Rows.Count)
        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : blnGroup1Printed = False
            intT1Count = 0
            ReDim intT1SMCount(dtHdrCol.Rows.Count)

             Do While i < dtTemp.Rows.Count AndAlso Trim(strGroupID1) = Trim(dtTemp.Rows(i).Item("GroupID1"))           ' Group 2 Loop
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : blnGroup2Printed = False : intT2Count = 0
                intGroup3Count = dtTemp.DefaultView.ToTable(True, "GroupID1", "GroupID2", "GroupID3").Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ").Length
                ReDim intT2SMCount(dtHdrCol.Rows.Count)

               While i < dtTemp.Rows.Count AndAlso Trim(strGroupID1) = Trim(dtTemp.Rows(i).Item("GroupID1")) AndAlso Trim(strGroupID2) = Trim(dtTemp.Rows(i).Item("GroupID2"))    ' Detail Loop
                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))
                    strGroupID4 = "" : strGroupName4 = "" : blnGroup3Printed = False : intT3Count = 0
                    intGroup4Count = dtTemp.DefaultView.ToTable(True, "GroupID1", "GroupID2", "GroupID3", "GroupID4").Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' And GroupID3 = '" & strGroupID3 & "' ").Length
                    'intGroup4Count = dtTemp.Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' And GroupID3 = '" & strGroupID3 & "' ").Length
                    ReDim intT3SMCount(dtHdrCol.Rows.Count)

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

                        ' ---- Print Detail -------------------------------------------------------
                        strAnchorFilter = "|25~" & Val(strGroupID4)
                        strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3)
                        strAnchor = GetAnchorString(strGroupString, strAnchorFilter, intReportLevel > 2)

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

                            MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver questext2", "BorderTop NinePX") & " '>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(intMode, "<td colspan='3' width='38%' align='left' valign='top' class='" & IIf(intReportLevel < 3, "BorderTopSilver questext2", "BorderTop NinePX") & " BorderRight questions'>&nbsp;&nbsp;" & strAnchor & strValue & "</a>&nbsp;</td>")
                        End If
                        ' -------------------------------------------------------------------------

                        ' ---- Print Column Data --------------------------------------------------
                        intHTSMCount = 0
                        For k = 0 To dtHdrCol.Rows.Count
                            intSMCount = 0 : strColumnString = ""
                            If k < dtHdrCol.Rows.Count Then
                                strValue = " GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' And GroupID3 = '" & strGroupID3 & "' And GroupID4 = '" & strGroupID4 & "' AND ColumnID1 = '" & Trim(dtHdrCol.Rows(k).Item("ColumnID1")) & "' "
                                drCol = dtTemp.Select(strValue)
                                If drCol.Length > 0 Then
                                    intSMCount = Val(drCol(0).Item("TotalCount"))
                                End If
                                intHTSMCount += intSMCount
                                intT3SMCount(k) = Val(intT3SMCount(k)) + intSMCount : intT2SMCount(k) = Val(intT2SMCount(k)) + intSMCount
                                intT1SMCount(k) = Val(intT1SMCount(k)) + intSMCount : intGTSMCount(k) = Val(intGTSMCount(k)) + intSMCount

                                If Trim(dtHdrCol.Rows(k).Item("ColumnName1")) = "" Then Continue For
                                strColumnString = "|" & strXValueSelIdx(3) & "~" & Trim(dtHdrCol.Rows(k).Item("ColumnID1")) & "~" & Trim(dtHdrCol.Rows(k).Item("ColumnName1"))
                            Else
                                intSMCount = intHTSMCount
                            End If


                            '' Count
                            strColumnString = strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3 & strColumnString
                            strGroupString = MISReportFx.GetGroupString(strColumnString)
                            strAnchor = GetAnchorString(strGroupString, strAnchorFilter, True)
                            MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='" & IIf(intReportLevel < 3 And intGroup4Count < 2, "BorderTopSilver", "BorderTop") & " " & IIf(k < dtHdrCol.Rows.Count, "BorderRight", "BorderRightSilver") & " questext2'>" & IIf(intSMCount > 0, strAnchor & Format(intSMCount, "##,##0") & "</a>", "&nbsp;") & "</td>")
                        Next
                        ' -------------------------------------------------------------------------
                        MISReportFx.PutValue(intMode, "</tr>")

                        ' ---- Skip Records -------------------------------------------------------
                        Do While i < dtTemp.Rows.Count AndAlso Trim(dtTemp.Rows(i).Item("GroupID1")) = Trim(strGroupID1) AndAlso Trim(dtTemp.Rows(i).Item("GroupID2")) = Trim(strGroupID2) AndAlso Trim(dtTemp.Rows(i).Item("GroupID3")) = Trim(strGroupID3) AndAlso Trim(dtTemp.Rows(i).Item("GroupID4")) = Trim(strGroupID4)     ' Detail Loop
                            i += 1
                        Loop
                        intT3Count += 1
                        ' -------------------------------------------------------------------------
                    Loop       ' Detail Loop
                    If iBColumnCount > 1 Then strAnchorFilter = ""
                    ' ---- Print Group 3 Footer - Totals --------------------------------------
                    If Trim(strGroupName3) <> "" AndAlso intT3Count > 1 Then
                        strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3)
                        strAnchor = GetAnchorString(strGroupString, strAnchorFilter, intReportLevel > 2)

                        MISReportFx.PutValue(intMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                        MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop " & IIf(intReportLevel < 3, "questext2", "NinePX") & "'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderTop " & IIf(intReportLevel < 3, "questext2", "NinePX") & "'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderTop " & IIf(intReportLevel < 3, "questext2", "NinePX") & "'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='34%' align='left' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel < 3, "questext2", "NinePX") & " Bold'>" & strAnchor & "Sub Total for " & Trim(strGroupName3) & "</a>&nbsp;</td>")

                        intHTSMCount = 0
                        For k = 0 To dtHdrCol.Rows.Count
                            intSMCount = 0 : strColumnString = ""

                            If k < dtHdrCol.Rows.Count Then
                                intSMCount = Val(intT3SMCount(k))
                                intHTSMCount += intSMCount

                                If Trim(dtHdrCol.Rows(k).Item("ColumnName1")) = "" Then Continue For
                                strColumnString = "|" & strXValueSelIdx(3) & "~" & Trim(dtHdrCol.Rows(k).Item("ColumnID1")) & "~" & Trim(dtHdrCol.Rows(k).Item("ColumnName1"))
                            Else
                                intSMCount = intHTSMCount
                            End If

                            '' Count
                            strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3 & strColumnString)
                            strAnchor = GetAnchorString(strGroupString, strAnchorFilter, True)
                            MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTop " & IIf(k < dtHdrCol.Rows.Count, "BorderRight", "BorderRightSilver") & " questext2'>" & IIf(intSMCount > 0, strAnchor & Format(intSMCount, "##,##0") & "</a>", "&nbsp;") & "</td>")
                        Next

                        MISReportFx.PutValue(intMode, "</tr>")
                    End If
                    intT2Count += 1
                    ' -------------------------------------------------------------------------
                End While       ' Detail Loop

                '' ---- Print Group 2 Footer - Totals --------------------------------------
                If Trim(strGroupName2) <> "" And intT2Count > 1 Then
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2)
                    strAnchor = GetAnchorString(strGroupString, strAnchorFilter, intReportLevel > 2)

                    MISReportFx.PutValue(intMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                    MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(intMode, "<td width='36%' colspan = '2' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & "Sub Total for " & Trim(strGroupName2) & "</a>&nbsp;</td>")

                    intHTSMCount = 0
                    For k = 0 To dtHdrCol.Rows.Count
                        intSMCount = 0 : strColumnString = ""

                        If k < dtHdrCol.Rows.Count Then
                            intSMCount = Val(intT2SMCount(k))
                            intHTSMCount += intSMCount

                            If Trim(dtHdrCol.Rows(k).Item("ColumnName1")) = "" Then Continue For
                            strColumnString = "|" & strXValueSelIdx(3) & "~" & Trim(dtHdrCol.Rows(k).Item("ColumnID1")) & "~" & Trim(dtHdrCol.Rows(k).Item("ColumnName1"))
                        Else
                            intSMCount = intHTSMCount
                        End If

                        '' Count
                        strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & strColumnString)
                        strAnchor = GetAnchorString(strGroupString, strAnchorFilter, True)
                        MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTop " & IIf(k < dtHdrCol.Rows.Count, "BorderRight", "BorderRightSilver") & " questext2'>" & IIf(intSMCount > 0, strAnchor & Format(intSMCount, "##,##0") & "</a>", "&nbsp;") & "</td>")
                    Next

                    MISReportFx.PutValue(intMode, "</tr>")
                End If
                intT1Count += 1
            Loop

            ' ---- Print Group 1 Footer - Totals --------------------------------------
            If Trim(strGroupName1) <> "" And intT1Count > 1 Then
                strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1)
                strAnchor = GetAnchorString(strGroupString, strAnchorFilter, intReportLevel > 2)

                MISReportFx.PutValue(intMode, "<tr class='yellow'>")
                MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                MISReportFx.PutValue(intMode, "<td colspan='3' width='38%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & "Total for " & Trim(strGroupName1) & "</a>&nbsp;</td>")

                intHTSMCount = 0
                For k = 0 To dtHdrCol.Rows.Count
                    intSMCount = 0 : strColumnString = ""

                    If k < dtHdrCol.Rows.Count Then
                        intSMCount = Val(intT1SMCount(k))
                        intHTSMCount += intSMCount

                        If Trim(dtHdrCol.Rows(k).Item("ColumnName1")) = "" Then Continue For
                        strColumnString = "|" & strXValueSelIdx(3) & "~" & Trim(dtHdrCol.Rows(k).Item("ColumnID1")) & "~" & Trim(dtHdrCol.Rows(k).Item("ColumnName1"))
                    Else
                        intSMCount = intHTSMCount
                    End If

                    '' Count
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & strColumnString)
                    strAnchor = GetAnchorString(strGroupString, strAnchorFilter, True)
                    MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTop " & IIf(k < dtHdrCol.Rows.Count, "BorderRight", "BorderRightSilver") & " questext2 Bold'>" & IIf(intSMCount > 0, strAnchor & Format(intSMCount, "##,##0") & "</a>", "&nbsp;") & "</td>")
                Next

                MISReportFx.PutValue(intMode, "</tr>")
            End If
            ' -------------------------------------------------------------------------
        End While

        ' ---- Print Summary - Grand Totals ---------------------------------------
        strGroupString = ""
        strAnchor = GetAnchorString(strGroupString, strAnchorFilter, intReportLevel > 2)
        MISReportFx.PutValue(intMode, "<tr class='silver'>")
        MISReportFx.PutValue(intMode, "<td colspan='4' width='40%' align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & strAnchor & "Grand Total</a>&nbsp;</td>")

        intHTSMCount = 0
        For k = 0 To dtHdrCol.Rows.Count
            intSMCount = 0 : strColumnString = ""
            strColumnString = ""

            If k < dtHdrCol.Rows.Count Then

                intSMCount = Val(intGTSMCount(k))
                intHTSMCount += intSMCount

                If Trim(dtHdrCol.Rows(k).Item("ColumnName1")) = "" Then Continue For
                strColumnString = "|" & strXValueSelIdx(3) & "~" & Trim(dtHdrCol.Rows(k).Item("ColumnID1")) & "~" & Trim(dtHdrCol.Rows(k).Item("ColumnName1"))
            Else
                intSMCount = intHTSMCount
            End If

            '' Count
            strGroupString = MISReportFx.GetGroupString(strColumnString)
            strAnchor = GetAnchorString(strGroupString, strAnchorFilter, True)
            MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver " & IIf(k < dtHdrCol.Rows.Count, "BorderRightWhite", "BorderRightSilver") & " questext2 Bold'>" & IIf(intSMCount > 0, strAnchor & Format(intSMCount, "##,##0") & "</a>", "&nbsp;") & "</td>")
        Next

        MISReportFx.PutValue(intMode, "</tr>")
        ' -------------------------------------------------------------------------
        MISReportFx.PutValue(intMode, "</table><br /><br /><br />")
    End Sub

    Public Sub FormatReportColumn(ByVal intMode As Integer)
        Dim k As Integer
        Dim strColumnHeading, strValue As String

        strValue = ""
        ' ---- Build Caption ------------------------------------------------------
        strColumnHeading = ""
        If Trim(strXCaption(0)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(2))
        strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & "Status"
        ' -------------------------------------------------------------------------

        ' ---- Row 1 --------------------------------------------------------------
        intTotalColumn = 5 + dtHdrCol.Rows.Count
        MISReportFx.PutValue(intMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td colspan ='4' width='40%' align='center' valign='middle' class='silver BorderLeftSilver BorderTopSilver BorderRightWhite questext2 Bold'>" & strColumnHeading & "</td>")
        For k = 0 To dtHdrCol.Rows.Count - 1
            If Trim(dtHdrCol.Rows(k).Item("ColumnName1")) = "" Then Continue For
            MISReportFx.PutValue(intMode, "<td width='1%' align='center' valign='middle' class='silver BorderTopSilver BorderRightWhite questext2 Bold'>" & Trim(dtHdrCol.Rows(k).Item("ColumnName1")) & "</td>")
        Next
        MISReportFx.PutValue(intMode, "<td width='1%' align='center' valign='middle' class='silver BorderTopSilver BorderRightSilver questext2 Bold'>Total</td>")
        MISReportFx.PutValue(intMode, "</tr>")
        ' -------------------------------------------------------------------------

    End Sub

    Private Function GetAnchorString(ByVal ReplaceStringValue As String, ByVal ReplaceAdditionalStringValue As String, Optional ByVal Detail As Boolean = True) As String
        Dim strAnchorString, strDrillParamInfo, strDrillParamText, strDrillFullText As String

        If MISReportFx.OpenMode > 5 Then Return ""
        If Detail And Trim(ReplaceAdditionalStringValue) = "" Then Return ""

        If Detail Then ReplaceStringValue &= ReplaceAdditionalStringValue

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

        ' Make String
        If Detail Then ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") & "0~016|23~|26~|33~|34~|35~|38~|61~|62~|63~|64~"
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        If Not Detail Then
            strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & "0" & Chr(34) & ", " _
                 & Chr(34) & "MIS018N" & Chr(34) & ", " _
                 & Chr(34) & "401047000" & Chr(34) & ", " _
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
    Private Function GenerateProductDevelopmentPendingToProcessQuery() As String
        Dim sView, sQuery, sActivityDescr As String

        sView = "" : sActivityDescr = ""
        If Trim(arrParamString(20)) <> "" AndAlso bColumns(4) Then sActivityDescr = MISReportFx.POFxn.GetActivityCriteriaFilterDescr(Trim(arrParamString(20)))

        ' -- 49 - Sample Not Allocated -------------------------------------
        If bColumns(0) Then sView &= GenerateProductDevelopmentPendingToProcessQueryView(49, MISReportFx.CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & " - Pending to Allocate", 0)
        ' ------------------------------------------------------------------

        ' -- 41 - Sample TNA Not Generated ---------------------------------
        If bColumns(1) Then sView &= IIf(Trim(sView) = "", "", " UNION ") & GenerateProductDevelopmentPendingToProcessQueryView(41, MISReportFx.CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & " - TnA Not Generated", 1)
        ' ------------------------------------------------------------------

        ' -- 12 - Price OK, Not PO -----------------------------------------
        If bColumns(2) Then sView &= IIf(Trim(sView) = "", "", " UNION ") & GenerateProductDevelopmentPendingToProcessQueryView(12, "Price Okay, but No " & MISReportFx.CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~02"), 2)
        ' ------------------------------------------------------------------

        ' -- 15 - Order Received Overdue -----------------------------------
        If bColumns(3) Then sView &= IIf(Trim(sView) = "", "", " UNION ") & GenerateProductDevelopmentPendingToProcessQueryView(15, MISReportFx.CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~02") & " Received Overdue", 3)
        ' ------------------------------------------------------------------

        ' -- 13 - PO pending To Receive ------------------------------------
        If bColumns(4) Then
            strValue = sActivityDescr
            strValue &= IIf(Trim(strValue) <> "", " And ", "") & MISReportFx.CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~02") & " pending to receive"
            sView &= IIf(Trim(sView) = "", "", " UNION ") & GenerateProductDevelopmentPendingToProcessQueryView(13, strValue, 4)
        End If
        ' ------------------------------------------------------------------

        sQuery = " SELECT v1.GroupName1, v1.GroupID1, v1.GroupName2, v1.GroupID2, v1.GroupName3, v1.GroupID3," & _
            "    v1.GroupName4, v1.GroupID4, v1.GroupSqn4, v1.ColumnName1, v1.ColumnID1, SUM(v1.TotalCount) As TotalCount " & _
            " FROM (" & sView & ") v1 " & _
            " WHERE 1=1 " & _
            " GROUP BY v1.GroupName1, v1.GroupID1, v1.GroupName2, v1.GroupID2, v1.GroupName3, v1.GroupID3, v1.GroupSqn4, v1.GroupName4, v1.GroupID4, v1.ColumnName1, v1.ColumnID1 " & _
            " ORDER BY v1.GroupID1, v1.GroupName1, v1.GroupID2, v1.GroupName2, v1.GroupID3, v1.GroupName3, v1.GroupSqn4, v1.GroupID4, v1.GroupName4, v1.ColumnName1, v1.ColumnID1 "

        Return sQuery
    End Function

    Public Function GenerateProductDevelopmentPendingToProcessQueryView(iAttentionType As Integer, sAttentionType As String, iSqnNo As Integer) As String
        Dim strQry, strWhere, strVal As String
        strWhere = ""
        ' =================== Where Clause ========================================================================
        ' -- Team Filter ---------------------------------------------------
        If MISReportFx.ContactType = 1 Then          ' Customer
            strWhere &= " And SR.CustomerID = '" & MISReportFx.ContactID & "' "
            If Trim(MISReportFx.AssoContactID) <> "" Then strWhere &= " And SR.CustBuyerID = '" & Trim(MISReportFx.AssoContactID) & "' "
        ElseIf MISReportFx.ContactType = 2 Then      ' Vendor
            strWhere &= " And SR.VendorID = '" & MISReportFx.ContactID & "' "
            If Trim(MISReportFx.AssoContactID) <> "" Then strWhere &= " And SR.VenMerchID = '" & Trim(MISReportFx.AssoContactID) & "' "
        ElseIf iAttentionType <> 49 Then
            strWhere &= "   And Convert(int,ISNULL((Select Min(Case UserTeams.UserType When '05' Then '00' Else UserTeams.UserType End) From UserTeams " & _
                "           Where (UserTeams.UserType = '05' " & _
                "               Or UserTeams.UserType+'|'+UserTeams.SubTeamID in ('00|'+SR.TeamID, '01|'+SR.MRTeam, '02|'+ISNULL(SR.LRID, ''), '03|'+ISNULL(SR.QRID,''), '04|'+ISNULL(SR.QPAID, '')) ) " & _
                "           And UserTeams.UserID = '" & MISReportFx.UserID & "'),'-1')) >= 0 "
        End If
        ' -- End - Team Filter ---------------------------------------------

        ' ------ Activity Filter -------------------------------------------
        If Trim(arrParamString(20)) <> "" AndAlso InStr("__41__49__", "_" & iAttentionType & "_") < 1 Then
            strValue = " SR.pRowID IN (SELECT TnA.SRID FROM SmplTnA TnA " & _
                    "   Where TnA.SRID = SR.pRowID ##WHERE##) "
            strWhere &= MISReportFx.POFxn.GetActivityCriteriaFilter(arrParamString(20), strValue, 0)
        End If
        ' -----------------------------------------------------------------

        ' -- Report Type --------------------------------------------------
        If iAttentionType <> 49 Then strWhere &= " And ISNULL(SR.MRTeam, '') <> '' "

        Select Case iAttentionType
            Case 49                 ' Sample Not Allocated
                strWhere &= " AND CONVERT(INT,SR.Status) = 0 AND ISNULL(SR.MRTeam, '') = '' "
            Case 41                 ' Sample TNA Not Generated
                strWhere &= " AND CONVERT(INT,SR.Status) = 0 AND SR.pRowID Not IN (Select SmplTnA.SRID From SmplTnA WHERE SmplTnA.SRID = SR.pRowID) "
            Case 12, 13, 15                 ' 12 - Price OK, Not PO | 13 - PO Pending to Receive | 15 - Order Received Overdue
                strVal = IIf(iAttentionType = 12, " AND ISNULL(SR.IsPriceOkay,0) > 0 ", "")
                strWhere &= strVal & " AND CONVERT(INT,SR.Status) < 65 AND SR.ItemID " & IIf(InStr("__12__13__", "_" & iAttentionType & "_") > 0, " NOT IN ", " IN ") & " " & _
                    "           (SELECT POItemDtl.ItemID FROM POItemDtl " & _
                    "               INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                    "               INNER JOIN POHdr on POHdr.pRowID = POItemHdr.POID " & _
                    "               WHERE POItemDtl.ItemID = SR.ItemID AND POHdr.CustomerID = SR.CustomerID " & _
                    "                   AND CONVERT(INT, POHdr.Status) IN (0, 20, 65, 70) AND CONVERT(INT, POItemHdr.Status) IN (0, 20, 65, 70) " & _
                    "           ) "
                If iAttentionType = 15 Then strWhere &= " AND SR.ExpOrderDt IS NOT NULL AND DATEDIFF(dd, SR.ExpOrderDt, getDate()) > 0  "
        End Select
        ' ------------------------------------------------------------------

        ' -- Period -------------------------------------------------------
        Select Case Val(arrParamString(24))
            Case 1, 2, 3, 4, 5, 98, 99           ' 1 - Request Date; 2 - Original Request Date; 3 - Required By Date; 4 - Vendor's Target Date; 5 - T & A End Date; 98 - Date of Modified; 99 - Date of Creation
                strVal = IIf(Val(arrParamString(24)) = 99, "recAddDt", IIf(Val(arrParamString(24)) = 98, "recDt", IIf(Val(arrParamString(24)) = 5, "TnAEndDt", IIf(Val(arrParamString(24)) = 4, "VendorTargetDt", IIf(Val(arrParamString(24)) = 3, "ReqdDt", IIf(Val(arrParamString(24)) = 2, "RecvdDt", "RqstDt"))))))
                strWhere &= " And SR." & strVal & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    " And DateAdd(d, -1, SR." & strVal & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "

            Case 41, 42           ' 41 - Order Projection; 42 - Shipment Projection
                strVal = IIf(Val(arrParamString(24)) = 42, "ExpOrderShipDt", "ExpOrderDt")
                If Trim(arrParamString(2)) <> "" Then strWhere &= " And SR." & strVal & " is not null AND SR." & strVal & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " "
                If Trim(arrParamString(3)) <> "" Then strWhere &= " And SR." & strVal & " is not null AND DateAdd(d, -1, SR." & strVal & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "

            Case 81, 82           ' 81 - Approved; 82 - Archieved
                strVal = IIf(Val(arrParamString(24)) = 82, "'50', '65'", "'20'")
                strWhere &= " And SR.Status in (" & strVal & ") " & _
                    "       And SR.recStatusDt >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    "       And DateAdd(d, -1, SR.recStatusDt) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & ""


            Case 60, 61                         ' 60 - Date of Cancellation; 61 - Date of Recontinue 
                strVal = " RecStatusDt"
                strWhere &= " And SR." & strVal & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    "       And DateAdd(d, -1, SR." & strVal & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & "" & _
                    "       And  " & IIf(Val(arrParamString(24)) = 60, "SR.Status='65'", "SR.Status='00' And ISNULL(gdRecontinueReasonSR.MainDescr,SR.SRCancelReasonDescr) <>'' ") & ""
            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Period -------------------------------------------------
        ' =========================================================================================================

        ' =================== Build View ==========================================================================
        strQry = " SELECT DISTINCT " & _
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
            " " & IIf(Val(arrParamString(26)) > 0, "SR.ItemID", "SR.pRowID") & " AS CountID " & _
            " FROM SampleRqstHdr SR  " & _
            " LEFT JOIN SmplTnA on SmplTnA.SRID = SR.pRowID " & _
            " LEFT JOIN GenMst gdAct on gdAct.pGenRowID = SmplTnA.ActivityID  " & _
            " LEFT JOIN GenMst gdSeason on gdSeason.pGenRowID = SR.SeasonID  " & _
            " LEFT JOIN SubTeamHeader sh on sh.pRowID = SR.MRTeam  " & _
            " LEFT JOIN TeamHdr th on th.pRowID = SR.TeamID  " & _
            " LEFT JOIN ItemMst on ItemMst.pRowID = SR.ItemID " & _
            " " & strJoinON & " " & _
            " WHERE 1=1 " & strWhere & " " & strAddOnWhere & " "

        ' -- Build Query ---------------------------------------------------
        strQry = " Select v.GroupName1, v.GroupID1, v.GroupName2, v.GroupID2, v.GroupName3, v.GroupID3, " & _
            " '" & Replace(Trim(sAttentionType), "'", "''") & "' As GroupName4, '" & iAttentionType & "' As GroupID4, " & iSqnNo & " As GroupSqn4, " & _
            " v.ColumnName1, v.ColumnID1, Count(*) As TotalCount " & _
            " FROM (" & strQry & ") v " & _
            " WHERE 1=1 " & _
            " GROUP BY v.GroupName1, v.GroupID1, v.GroupName2, v.GroupID2, v.GroupName3, v.GroupID3, v.ColumnName1, v.ColumnID1 "
        ' ------------------------------------------------------------------

        Return strQry
    End Function

    Private Function GetAdditionalCriteria() As String
        Dim strSelQry As String
        strSelQry = ""
        
        ' -- Filter History Out --------------------------------------------
        strSelQry &= " And SR.pRowID in (Select Top 1 s1.pRowID " & _
            "               From SampleRqstHdr s1 " & _
            "               Where s1.CustomerID = SR.CustomerID And s1.VendorID = SR.VendorID " & _
            "                   And s1.ItemID = SR.ItemID And ISNULL(s1.ColorID,'') = ISNULL(SR.ColorID,'') " & _
            "               Order by s1.Status Asc, s1.pRowID Desc ) "
        ' -- End - Filter History Out --------------------------------------

        ' -- SR Status -------------------------------------------
        'Select Case Val(arrParamString(25))
        '    Case 0        ' Open
        '        strSelQry &= " And SR.Status = '00' "
        '    Case 2        ' Archieve
        '        strSelQry &= " And (SR.Status = '50' or SR.Status = '65') "
        '    Case 3        ' Approved
        '        strSelQry &= " And SR.Status = '20' "
        '    Case 4        ' Cancel
        '        strSelQry &= " And SR.Status = '50' "
        '    Case 7        ' All Samples, but not cancelled
        '        strSelQry &= " And SR.Status <> '65' "
        '    Case 49        ' Pending to Allocate
        '        strSelQry &= " And SR.MRTeam is null "
        '    Case 12, 14, 16        ' 12 - Price Okay, but No PO; 14 - PO Received; 16 - Active POs
        '        If Val(arrParamString(25)) = 12 Then strSelQry &= " And ISNULL(SR.IsPriceOkay,0) > 0 "
        '        strValue1 = "0,20,70" & IIf(Val(arrParamString(25)) = 16, "", ",65")
        '        strSelQry &= " And SR.ItemID " & IIf(Val(arrParamString(25)) = 12, " NOT IN ", " IN ") & " " & _
        '            "           (SELECT POItemDtl.ItemID FROM POItemDtl " & _
        '            "               INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
        '            "               INNER JOIN POHdr on POHdr.pRowID = POItemHdr.POID " & _
        '            "               WHERE POItemDtl.ItemID = SR.ItemID AND POHdr.CustomerID = SR.CustomerID " & _
        '            "                   AND CONVERT(int,POHdr.Status) IN (" & strValue1 & ") AND POItemHdr.Status IN (" & strValue1 & ") " & _
        '            "           ) "
        '    Case 18         ' 18 - Season Changed
        '        strSelQry &= " And ISNULL(SR.POSeasonID,'') <> '' AND ISNULL(SR.POSeasonID,'') <> ISNULL(SR.SeasonID,'') "
        '    Case Else        'All
        'End Select
        ' -- End - SR Status -------------------------------------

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

        ' Division; MR
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("SR.TeamID", arrParamString(92))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("SR.MRTeam", arrParamString(93))

        ' Season; Theme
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
        'strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("SmplTnA.ActivityID", Trim(arrParamString(107)))

        '' Responsibility
        'strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("SmplTnA.recUser", Trim(arrParamString(108)))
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

        ' ---- Determine Report Level --------------------------------------
        intReportLevel = 3
        If strXValueIdx(0) <= 0 Then intReportLevel -= 1
        If strXValueIdx(1) <= 0 Then intReportLevel -= 1
        ' ------------------------------------------------------------------

        ' -- Work on XValue 1 ----------------------------------------------
        colXValue = MISReportFx.GetXValueSample(Val(strXValueIdx(0)), Val(strXValueIdx(1)), Val(strXValueIdx(2)), 0)
        strXCaption(0) = Trim(colXValue.Item("XValueCaption"))
        strXValue(0) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(0) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(0) = MISReportFx.GetXValueMapping(Val(strXValueIdx(0)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 2 ----------------------------------------------
        colXValue = MISReportFx.GetXValueSample(Val(strXValueIdx(1)), Val(strXValueIdx(0)), Val(strXValueIdx(2)), 1)
        strXCaption(1) = Trim(colXValue.Item("XValueCaption"))
        strXValue(1) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(1) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(1) = MISReportFx.GetXValueMapping(Val(strXValueIdx(1)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 3 ----------------------------------------------
        colXValue = MISReportFx.GetXValueSample(Val(strXValueIdx(2)), Val(strXValueIdx(0)), Val(strXValueIdx(1)), 2)
        strXCaption(2) = Trim(colXValue.Item("XValueCaption"))
        strXValue(2) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(2) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(2) = MISReportFx.GetXValueMapping(Val(strXValueIdx(2)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 4 ----------------------------------------------
        colXValue = MISReportFx.GetXValueSample(Val(strXValueIdx(3)), 0, 0, 3)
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

            ' -- Date Field ----------------------------------------------------
            If Val(arrParamString(24)) = 98 Then                     ' Date Of Modification
                strValue &= ""
            ElseIf Val(arrParamString(24)) = 99 Then                 ' Date Of Creation
                strValue &= ""
            End If
            ' ------------------------------------------------------------------
            strSelCriteria &= IIf(Trim(strSelCriteria) = "", "", "; ") & "" & strValue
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
