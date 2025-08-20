Imports Microsoft.VisualBasic
Imports System.Web.Mail
Imports System.Web
Imports System.Web.Configuration

Public Class POStatusCount
    Private MISReportFx As MISReports
    Private ds As DataSet
    Private dtTemp, dtHdrCol As DataTable

    Private arrParamString(), arrParamText(), arrMoreParamInfo(), strRowDataString, _
        strXCaption(3), strXValue(3), strXValueIDs(3), strXValueIdx(3), strXValueSelIdx(3) As String
    Private strJoinON, strAddOnWhere, strValue As String
    Private intReportLevel, intTotalColumn, iBColumnCount As Integer
    Private blnShowCommercialInfo, IsPOApprovalEnabled, bColumns(5) As Boolean


    Public Sub New(ByVal objMISRep As MISReports)
        MISReportFx = objMISRep

        blnShowCommercialInfo = MISReportFx.CommonFxn.GetOption("301015011") Or Not MISReportFx.CommonFxn.GetOption("301015044")
        IsPOApprovalEnabled = Val(MISReportFx.CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0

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
        iBColumnCount = 0
        ' ---- Populate Include --------------------------------------------
        If Val(arrParamString(61)) > 0 Then bColumns(0) = True : iBColumnCount += 1
        If Val(arrParamString(62)) > 0 Then bColumns(1) = True : iBColumnCount += 1
        If Val(arrParamString(63)) > 0 Then bColumns(2) = True : iBColumnCount += 1
        If Val(arrParamString(64)) > 0 Then bColumns(3) = True : iBColumnCount += 1
        If Val(arrParamString(65)) > 0 Then bColumns(4) = True : iBColumnCount += 1
        If Val(arrParamString(66)) > 0 Then bColumns(5) = True : iBColumnCount += 1
        If (Val(arrParamString(61)) + Val(arrParamString(62)) + Val(arrParamString(63)) + Val(arrParamString(64)) + Val(arrParamString(65)) + Val(arrParamString(66))) < 1 Then bColumns(0) = True : iBColumnCount += 1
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
        Dim strQry, strValue As String
        Dim dv As DataView

        strQry = ""
        ' ============== Fetch Data ======================================================================
        MISReportFx.ProcessMessage = "Retrieving Data.."
        ' ---- Build Query ----------------------------------------------
        strQry = GeneratePOStatusCountQuery()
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
        GeneratePOStatusCountReport(MISReportFx.OpenMode)
        ' ---------------------------------------------------------------

        ' -- Build Selection Criteria String -------------------------------
        strValue = BuildSelectionCriteriaMIS()
        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        ' ------------------------------------------------------------------

    End Sub

#Region " Format Report - Customer PO Status Count "
    Private Sub GeneratePOStatusCountReport(ByVal intMode As Integer)
        ' -- Format Report ----------------------------------------------
        Dim i, k, intT1Count, intT2Count, intT3Count, intGroup3Count, intGroup4Count As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strGroupID4, strGroupName4, strValue, strAnchor, strGroupString, strAnchorFilter, strColumnString As String
        Dim blnGroup1Printed, blnGroup2Printed, blnGroup3Printed, blnOpen217 As Boolean
        Dim intPOCount, intHTPOCount, intT3POCount(), intT2POCount(), intT1POCount(), intGTPOCount() As Integer

        Dim drCol() As DataRow

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 Then Exit Sub
        ' -------------------------------------------------------------------------

        FormatReportColumn(intMode)
        blnOpen217 = IIf((bColumns(0) OrElse bColumns(1)) AndAlso Not (bColumns(2) OrElse bColumns(3) OrElse bColumns(4) OrElse bColumns(5)), False, True)

        i = 0 : strAnchorFilter = "" : ReDim intGTPOCount(dtHdrCol.Rows.Count)
        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : blnGroup1Printed = False
            intT1Count = 0
            ReDim intT1POCount(dtHdrCol.Rows.Count)

            Do While i < dtTemp.Rows.Count AndAlso Trim(strGroupID1) = Trim(dtTemp.Rows(i).Item("GroupID1"))           ' Group 2 Loop
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : blnGroup2Printed = False : intT2Count = 0
                intGroup3Count = dtTemp.DefaultView.ToTable(True, "GroupID1", "GroupID2", "GroupID3").Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ").Length
                ReDim intT2POCount(dtHdrCol.Rows.Count)

                While i < dtTemp.Rows.Count AndAlso Trim(strGroupID1) = Trim(dtTemp.Rows(i).Item("GroupID1")) AndAlso Trim(strGroupID2) = Trim(dtTemp.Rows(i).Item("GroupID2"))    ' Detail Loop
                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))
                    strGroupID4 = "" : strGroupName4 = "" : blnGroup3Printed = False : intT3Count = 0
                    intGroup4Count = dtTemp.DefaultView.ToTable(True, "GroupID1", "GroupID2", "GroupID3", "GroupID4").Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' And GroupID3 = '" & strGroupID3 & "' ").Length
                    'intGroup4Count = dtTemp.Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' And GroupID3 = '" & strGroupID3 & "' ").Length
                    ReDim intT3POCount(dtHdrCol.Rows.Count)

                    Do While i < dtTemp.Rows.Count AndAlso Trim(strGroupID1) = Trim(dtTemp.Rows(i).Item("GroupID1")) AndAlso Trim(strGroupID2) = Trim(dtTemp.Rows(i).Item("GroupID2")) AndAlso Trim(strGroupID3) = Trim(dtTemp.Rows(i).Item("GroupID3"))
                        strGroupID4 = Trim(dtTemp.Rows(i).Item("GroupID4"))
                        strGroupName4 = Trim(dtTemp.Rows(i).Item("GroupName4"))
                        strAnchorFilter = "|23~" & Val(strGroupID4)

                        ' ---- Print Group Header 1 -----------------------------------------------
                        If Trim(strGroupID1) <> "" AndAlso Not blnGroup1Printed Then
                            MISReportFx.PutValue(intMode, "<tr class='yellow'>")
                            MISReportFx.PutValue(intMode, "<td colspan='4' width='40%' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver questext2 Bold'>" & Trim(strGroupName1) & "</td>")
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
                        strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3)
                        strAnchor = GetAnchorString(strGroupString, strAnchorFilter, intReportLevel > 2, blnOpen217)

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
                        intHTPOCount = 0
                        For k = 0 To dtHdrCol.Rows.Count
                            intPOCount = 0 : strColumnString = ""
                            If k < dtHdrCol.Rows.Count Then
                                strValue = " GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' And GroupID3 = '" & strGroupID3 & "' And GroupID4 = '" & strGroupID4 & "' AND ColumnID1 = '" & Trim(dtHdrCol.Rows(k).Item("ColumnID1")) & "' "
                                drCol = dtTemp.Select(strValue)
                                If drCol.Length > 0 Then
                                    intPOCount = Val(drCol(0).Item("POCount"))
                                End If
                                intHTPOCount += intPOCount
                                intT3POCount(k) = Val(intT3POCount(k)) + intPOCount : intT2POCount(k) = Val(intT2POCount(k)) + intPOCount
                                intT1POCount(k) = Val(intT1POCount(k)) + intPOCount : intGTPOCount(k) = Val(intGTPOCount(k)) + intPOCount

                                If Trim(dtHdrCol.Rows(k).Item("ColumnName1")) = "" Then Continue For
                                strColumnString = "|" & strXValueSelIdx(3) & "~" & Trim(dtHdrCol.Rows(k).Item("ColumnID1")) & "~" & Trim(dtHdrCol.Rows(k).Item("ColumnName1"))
                            Else
                                intPOCount = intHTPOCount
                            End If

                            ' Count
                            strColumnString = strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3 & strColumnString
                            strGroupString = MISReportFx.GetGroupString(strColumnString)
                            strAnchor = GetAnchorString(strGroupString, strAnchorFilter, True, InStr("___41___49___", "_" & Val(strGroupID4) & "_") < 1)
                            MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='" & IIf(intReportLevel < 3 And intGroup4Count < 2, "BorderTopSilver", "BorderTop") & " " & IIf(k < dtHdrCol.Rows.Count, "BorderRight", "BorderRightSilver") & " questext2'>" & IIf(intPOCount > 0, strAnchor & Format(intPOCount, "##,##0") & "</a>", "&nbsp;") & "</td>")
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
                        strAnchor = GetAnchorString(strGroupString, strAnchorFilter, intReportLevel > 2, blnOpen217)

                        MISReportFx.PutValue(intMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                        MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop " & IIf(intReportLevel < 3, "questext2", "NinePX") & "'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderTop " & IIf(intReportLevel < 3, "questext2", "NinePX") & "'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderTop " & IIf(intReportLevel < 3, "questext2", "NinePX") & "'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='34%' align='left' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel < 3, "questext2", "NinePX") & " Bold'>" & strAnchor & "Sub Total for " & Trim(strGroupName3) & "</a>&nbsp;</td>")

                        intHTPOCount = 0
                        For k = 0 To dtHdrCol.Rows.Count
                            intPOCount = 0 : strColumnString = ""
                            If k < dtHdrCol.Rows.Count Then
                                intPOCount = Val(intT3POCount(k))
                                intHTPOCount += intPOCount

                                If Trim(dtHdrCol.Rows(k).Item("ColumnName1")) = "" Then Continue For
                                strColumnString = "|" & strXValueSelIdx(3) & "~" & Trim(dtHdrCol.Rows(k).Item("ColumnID1")) & "~" & Trim(dtHdrCol.Rows(k).Item("ColumnName1"))
                            Else
                                intPOCount = intHTPOCount
                            End If

                            '' Count
                            strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3 & strColumnString)
                            strAnchor = GetAnchorString(strGroupString, strAnchorFilter, True, blnOpen217)
                            MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTop " & IIf(k < dtHdrCol.Rows.Count, "BorderRight", "BorderRightSilver") & " questext2'>" & IIf(intPOCount > 0, strAnchor & Format(intPOCount, "##,##0") & "</a>", "&nbsp;") & "</td>")
                        Next

                        MISReportFx.PutValue(intMode, "</tr>")
                    End If
                    intT2Count += 1
                    ' -------------------------------------------------------------------------
                End While

                '' ---- Print Group 2 Footer - Totals --------------------------------------
                If Trim(strGroupName2) <> "" And intT2Count > 1 Then
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2)
                    strAnchor = GetAnchorString(strGroupString, strAnchorFilter, intReportLevel > 2, blnOpen217)

                    MISReportFx.PutValue(intMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                    MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(intMode, "<td width='36%' colspan = '2' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & "Sub Total for " & Trim(strGroupName2) & "</a>&nbsp;</td>")

                    intHTPOCount = 0
                    For k = 0 To dtHdrCol.Rows.Count
                        intPOCount = 0 : strColumnString = ""

                        If k < dtHdrCol.Rows.Count Then
                            intPOCount = Val(intT2POCount(k))
                            intHTPOCount += intPOCount

                            If Trim(dtHdrCol.Rows(k).Item("ColumnName1")) = "" Then Continue For
                            strColumnString = "|" & strXValueSelIdx(3) & "~" & Trim(dtHdrCol.Rows(k).Item("ColumnID1")) & "~" & Trim(dtHdrCol.Rows(k).Item("ColumnName1"))
                        Else
                            intPOCount = intHTPOCount
                        End If

                        '' Count
                        strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & strColumnString)
                        strAnchor = GetAnchorString(strGroupString, strAnchorFilter, True, blnOpen217)
                        MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTop " & IIf(k < dtHdrCol.Rows.Count, "BorderRight", "BorderRightSilver") & " questext2'>" & IIf(intPOCount > 0, strAnchor & Format(intPOCount, "##,##0") & "</a>", "&nbsp;") & "</td>")
                    Next

                    MISReportFx.PutValue(intMode, "</tr>")
                End If
                intT1Count += 1
            Loop

            ' ---- Print Group 1 Footer - Totals --------------------------------------
            If Trim(strGroupName1) <> "" And intT1Count > 1 Then
                strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1)
                strAnchor = GetAnchorString(strGroupString, strAnchorFilter, intReportLevel > 2, blnOpen217)

                MISReportFx.PutValue(intMode, "<tr class='yellow'>")
                MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                MISReportFx.PutValue(intMode, "<td colspan='3' width='38%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & "Total for " & Trim(strGroupName1) & "</a>&nbsp;</td>")

                intHTPOCount = 0
                For k = 0 To dtHdrCol.Rows.Count
                    intPOCount = 0 : strColumnString = ""

                    If k < dtHdrCol.Rows.Count Then
                        intPOCount = Val(intT1POCount(k))
                        intHTPOCount += intPOCount

                        If Trim(dtHdrCol.Rows(k).Item("ColumnName1")) = "" Then Continue For
                        strColumnString = "|" & strXValueSelIdx(3) & "~" & Trim(dtHdrCol.Rows(k).Item("ColumnID1")) & "~" & Trim(dtHdrCol.Rows(k).Item("ColumnName1"))
                    Else
                        intPOCount = intHTPOCount
                    End If

                    '' Count
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & strColumnString)
                    strAnchor = GetAnchorString(strGroupString, strAnchorFilter, True, blnOpen217)
                    MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTop " & IIf(k < dtHdrCol.Rows.Count, "BorderRight", "BorderRightSilver") & " questext2 Bold'>" & IIf(intPOCount > 0, strAnchor & Format(intPOCount, "##,##0") & "</a>", "&nbsp;") & "</td>")
                Next

                MISReportFx.PutValue(intMode, "</tr>")
            End If
            ' -------------------------------------------------------------------------
        End While

        ' ---- Print Summary - Grand Totals ---------------------------------------
        strGroupString = ""
        strAnchor = GetAnchorString(strGroupString, strAnchorFilter, intReportLevel > 2, blnOpen217)
        MISReportFx.PutValue(intMode, "<tr class='silver'>")
        MISReportFx.PutValue(intMode, "<td colspan='4' width='40%' align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & strAnchor & "Grand Total</a>&nbsp;</td>")

        intHTPOCount = 0
        For k = 0 To dtHdrCol.Rows.Count
            intPOCount = 0 : strColumnString = ""
            strColumnString = ""
            If k < dtHdrCol.Rows.Count Then
                intPOCount = Val(intGTPOCount(k))
                intHTPOCount += intPOCount
                If Trim(dtHdrCol.Rows(k).Item("ColumnName1")) = "" Then Continue For
                strColumnString = strXValueSelIdx(3) & "~" & Trim(dtHdrCol.Rows(k).Item("ColumnID1")) & "~" & Trim(dtHdrCol.Rows(k).Item("ColumnName1"))
            Else
                intPOCount = intHTPOCount
            End If

            '' Count
            strGroupString = MISReportFx.GetGroupString(strColumnString)
            strAnchor = GetAnchorString(strGroupString, strAnchorFilter, True, blnOpen217)
            MISReportFx.PutValue(intMode, "<td width='1%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver " & IIf(k < dtHdrCol.Rows.Count, "BorderRightWhite", "BorderRightSilver") & " questext2 Bold'>" & IIf(intPOCount > 0, strAnchor & Format(intPOCount, "##,##0") & "</a>", "&nbsp;") & "</td>")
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

    Private Function GetAnchorString(ByVal ReplaceStringValue As String, ByVal ReplaceAdditionalStringValue As String, Optional ByVal Detail As Boolean = True, Optional ByVal Is217 As Boolean = True) As String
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
        If Detail Then ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") & "0~" & IIf(Is217, "217", "017") & "|27~0|28~|31~|33~|34~|35~|38~|61~|62~|63~|64~|65~"
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        If Not Detail Then
            strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & "0" & Chr(34) & ", " _
                 & Chr(34) & "MIS219N" & Chr(34) & ", " _
                 & Chr(34) & "401069000" & Chr(34) & ", " _
                 & Chr(34) & Replace(Replace(strDrillParamInfo, "#", "%23"), "&", "%26") & Chr(34) & ", " _
                 & Chr(34) & Replace(Replace(strDrillParamText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
                 & Chr(34) & Replace(Replace(strDrillFullText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
                 & Chr(34) & Replace(Replace(strRowDataString, "#", "%23"), "&", "%26") & Chr(34) & ")'>"
        Else
            strAnchorString = "<a class='questions' href='javascript:CallForm(" & Chr(34) & "REP" & Chr(34) & ", " _
               & Chr(34) & IIf(Is217, "217", "017") & Chr(34) & ", " _
               & Chr(34) & IIf(Is217, "401032000", "401031000") & Chr(34) & ", " _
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
    Public Function GeneratePOStatusCountQuery() As String
        Dim sView, sQuery, strVal, sActivityDescr As String

        sView = "" : sActivityDescr = ""
        If Trim(arrParamString(20)) <> "" AndAlso (bColumns(4) OrElse bColumns(5)) Then sActivityDescr = MISReportFx.POFxn.GetActivityCriteriaFilterDescr(Trim(arrParamString(20)))
        ' -- 49 - PO Not Allocated ----------------------------------------
        If bColumns(0) Then sView &= GeneratePOStatusCountView(49, "PO Not Allocated", 0)
        ' ------------------------------------------------------------------

        ' -- 41 - PO TnA Not Generated -------------------------------------
        If bColumns(1) Then sView &= IIf(Trim(sView) = "", "", " UNION ") & GeneratePOStatusCountView(41, "PO TnA Not Generated", 1)
        ' ------------------------------------------------------------------

        ' -- 81 - PI Not Sent ----------------------------------------------
        If bColumns(2) Then sView &= IIf(Trim(sView) = "", "", " UNION ") & GeneratePOStatusCountView(81, "PI Not Sent", 2)
        ' ------------------------------------------------------------------

        ' -- 85 - PI Sent, LC Not Received ---------------------------------
        If bColumns(3) Then sView &= IIf(Trim(sView) = "", "", " UNION ") & GeneratePOStatusCountView(85, "PI Sent, LC Not Received", 3)
        ' ------------------------------------------------------------------

        ' -- 67 - Not Shipped, 68 - Shipped --------------------------------
        If bColumns(4) OrElse bColumns(5) Then
            strVal = sActivityDescr
            strVal &= IIf(Trim(strVal) <> "", " And ", "")
            If bColumns(4) Then sView &= IIf(Trim(sView) = "", "", " UNION ") & GeneratePOStatusCountView(67, strVal & "Not Shipped", 4)
            If bColumns(5) Then sView &= IIf(Trim(sView) = "", "", " UNION ") & GeneratePOStatusCountView(68, strVal & "Shipped", 5)
        End If
        ' ------------------------------------------------------------------

        sQuery = " SELECT v1.GroupName1, v1.GroupID1, v1.GroupName2, v1.GroupID2, v1.GroupName3, v1.GroupID3," & _
            "    v1.GroupName4, v1.GroupID4, v1.GroupSqn4, v1.ColumnName1, v1.ColumnID1, SUM(v1.POCount) As POCount " & _
            " FROM (" & sView & ") v1 " & _
            " WHERE 1=1 " & _
            " GROUP BY v1.GroupName1, v1.GroupID1, v1.GroupName2, v1.GroupID2, v1.GroupName3, v1.GroupID3, v1.GroupSqn4, v1.GroupName4, v1.GroupID4, v1.ColumnName1, v1.ColumnID1 " & _
            " ORDER BY v1.GroupID1, v1.GroupName1, v1.GroupID2, v1.GroupName2, v1.GroupID3, v1.GroupName3, v1.GroupSqn4, v1.GroupID4, v1.GroupName4, v1.ColumnName1, v1.ColumnID1 "

        Return sQuery
    End Function

    Public Function GeneratePOStatusCountView(iAttentionType As Integer, sAttentionType As String, iSqnNo As Integer) As String
        Dim sView, strQuery, strDateField, strCountField, strWhere, strVal1 As String

        strDateField = "" : strCountField = "" : strWhere = ""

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

        ' ------ Activity Filter -------------------------------------------
        If Trim(arrParamString(20)) <> "" AndAlso InStr("__41__49__", "_" & iAttentionType & "_") < 1 Then
            strValue = " POItemDtl.pRowID in (SELECT TnA.POItemDtlRowID From POTnA TnA " & _
                    "   Where TnA.POItemDtlRowID = POItemDtl.pRowID ##WHERE##) "
            strWhere &= MISReportFx.POFxn.GetActivityCriteriaFilter(arrParamString(20), strValue, 0)
        End If
        ' -----------------------------------------------------------------

        ' -- Report Type --------------------------------------------------
        If iAttentionType <> 49 Then
            strWhere &= " AND ISNULL(POHdr.MRTeam, '') <> '' "
        End If

        Select Case iAttentionType
            Case 49                 ' PO Not Allocated
                strWhere &= " AND ISNULL(POHdr.MRTeam, '') = '' "
            Case 41                 ' PO TnA Not Generated
                strWhere &= " AND POItemDtl.pRowID NOT IN (SELECT POTnA.POItemDtlRowID FROM POTnA WHERE POTnA.POItemDtlRowID = POItemDtl.pRowID) "
            Case 81                 ' PI Not Sent
                strWhere &= " AND POHdr.PISentON IS NULL "
            Case 85                 ' PI Send, LC Not Received
                strWhere &= " AND ISNULL(POHdr.LCNotRequired,0) < 1 AND POHdr.PISentON IS NOT NULL AND POHdr.LCReceivedOn IS NULL "
            Case 67, 68                 ' 67~Not shipped| 68~Shipped
                strWhere &= " AND POItemHdr.ShipDt IS " & IIf(iAttentionType = 68, " NOT ", "") & " NULL "
        End Select
        ' ------------------------------------------------------------------

        ' -- Period -------------------------------------------------------
        strVal1 = ""
        Select Case Val(arrParamString(24))
            Case 1              ' Receiving Period
                strVal1 = "POHdr.ReciptDate"
            Case 2              ' Buyer PO Date
                strVal1 = "POHdr.BuyerPODt"
            Case 11             ' Delivery Date
                strVal1 = "POItemHdr.DeliveryDt"
            Case 12             ' Confirmed for
                strVal1 = "POItemHdr.ConfirmDelDt"
            Case 13             ' Ex-Factory
                strVal1 = "POItemHdr.ExFactory"
            Case 14             ' Ext. Delivery Date
                strVal1 = "POItemHdr.ExtendedDt"
            Case 15             ' Latest Delivery Date
                If blnShowCommercialInfo Then
                    strVal1 = "ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)"
                Else
                    strVal1 = "ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt))"
                End If
            Case 17             ' ETD
                If blnShowCommercialInfo Then
                    strVal1 = "ISNULL(POItemHdr.ETD,ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt))"
                Else
                    strVal1 = "ISNULL(POItemHdr.ETD,ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt)))"
                End If
            Case 18             ' Shipment Target Date
                strVal1 = "ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt)"
                'Case 30             ' Activity due for
                '    strVal1 = "POTnA.EstimatedDt"

            Case Else       ' ALL
                ' DO Nothing
        End Select
        If Trim(strVal1) <> "" Then
            strWhere &= " And " & Trim(strVal1) & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                " And DateAdd(d, -1, " & Trim(strVal1) & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
        End If
        ' -- End - Period -------------------------------------------------

        ' -- Count Field ---------------------------------------------------
        If Val(arrParamString(27)) > 1 Then                     ' Item Wise
            strCountField = "POItemDtl.ItemID"
        ElseIf Val(arrParamString(27)) > 0 Then                     ' Item Wise
            strCountField = "POItemDtl.pRowID"
        Else : strCountField = "POHdr.pRowID"
        End If
        ' ------------------------------------------------------------------

        ' -- Build View ----------------------------------------------------
        sView = " SELECT DISTINCT " & _
            " " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, " & _
            " " & IIf(Trim(strXValueIDs(3)) = "", "''", Trim(strXValueIDs(3))) & " As ColumnID1, " & _
            " " & IIf(Trim(strXValue(3)) = "", "''", Trim(strXValue(3))) & " As ColumnName1, "
        sView &= " " & strCountField & " As CountID " & _
            " FROM POItemDtl " & _
            " INNER JOIN POItemHdr ON POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
            " INNER JOIN POHdr ON POHdr.pRowID = POItemHdr.POID " & _
            " " & strJoinON & " " & _
            " WHERE 1=1 " & strWhere & " " & strAddOnWhere & " "
        ' ------------------------------------------------------------------

        ' -- Build Query ---------------------------------------------------
        strQuery = " SELECT v.GroupName1, v.GroupID1, v.GroupName2, v.GroupID2, v.GroupName3, v.GroupID3," & _
            " '" & Replace(Trim(sAttentionType), "'", "''") & "' As GroupName4, '" & iAttentionType & "' As GroupID4, " & iSqnNo & " As GroupSqn4, " & _
            " v.ColumnName1, v.ColumnID1, COUNT(*) As POCount " & _
            " FROM (" & sView & ") v " & _
            " GROUP BY v.GroupName1, v.GroupID1, v.GroupName2, v.GroupID2, v.GroupName3, v.GroupID3, v.ColumnName1, v.ColumnID1 "
        ' ------------------------------------------------------------------
        ' =========================================================================================================

        Return strQuery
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
        '' strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POTnA.ActivityID", arrParamString(111))

        ' Team Co-Ordinator
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("th.CoUserID", arrParamString(112))

        ' Production Route; Composition; Quota Category; Theme; Size Group
        strValue = "POItemDtl.ItemID IN (SELECT itm.pRowID FROM ItemMst itm WHERE itm.pRowID = POItemDtl.ItemID ##WHERE##)"
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.TnAID", Trim(arrParamString(104)), strValue)
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ComposID", Trim(arrParamString(105)), strValue)
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.QCatgID", Trim(arrParamString(106)), strValue)
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ThemeID", Trim(arrParamString(113)), strValue)
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ISNULL(POItemHdr.SizeGroupID, itm.SizeGroupID)", Trim(arrParamString(114)), strValue)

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
