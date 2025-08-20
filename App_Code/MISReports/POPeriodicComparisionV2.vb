Imports Microsoft.VisualBasic
Imports System.Web.Mail
Imports System.Web
Imports System.Web.Configuration

Public Class POPeriodicComparisonV2
    Private MISReportFx As MISReports
    Private ds As DataSet
    Private dtTemp, dtCol As DataTable
    Public CommonFxn As CommonLayer.Common

    Private arrParamString(), arrParamText(), arrMoreParamInfo(), strXCaption(3), strXValue(3), strXValueIDs(3), strXValueIdx(3), strXValueSelIdx(3) As String
    Private strJoinON, strRowDataString, strYValueDivisor, strAddOnWhere, strSpecialSelCriteria, strColumnCaptionForValue, strRepCurrSymbol, strValueFormat, strValue As String
    Private intBusinessTarget, intReportLevel, intTopN As Integer
    Private dtDate1, dtDate2 As Date
    Private blnPrintDetail, bShowPage, bIncludeOthers, blnShowShipmentCount, blnShowItemDescr As Boolean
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
        strYValueDivisor = "1"
        strSpecialSelCriteria = ""
        dtDate1 = MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(2), MISReportFx.DateFormat)
        dtDate2 = MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(3), MISReportFx.DateFormat)
        bShowPage = Val(arrParamString(61)) > 0
        ' ------------------------------------------------------------

        ' -- Set Row Data --------------------------------------------------
        strJoinON = SetRowData()
        ' ------------------------------------------------------------------

        ' -- Set Additional Filter Criteria --------------------------------
        strAddOnWhere = GetAdditionalCriteria()
        ' ------------------------------------------------------------------

        MISReportFx.ReportName &= " For the Period " & dtDate1.ToString("dd-MMM-yyyy") & " to " & dtDate2.ToString("dd-MMM-yyyy")

        ' =========================================================================================================
    End Sub

    Public Sub GenerateMISReport()
        Dim strQry, strValue As String
        Dim ShipmentBreakUp As Boolean = False
        If (Val(arrParamString(62)) = 1 OrElse Val(arrParamString(23)) > 0) Then
            ShipmentBreakUp = True
        End If
        bIncludeOthers = Val(arrParamString(63)) > 0
        blnShowItemDescr = Val(arrParamString(64)) > 0

        blnShowShipmentCount = MISReportFx.RepID = "MIS088" AndAlso Val(arrParamString(21)) = 65 AndAlso Val(arrParamString(30)) = 15 AndAlso intTopN = 0
        If Val(arrParamString(30)) = 15 Then    'Value in $ with Shipment Count
            arrParamString(30) = "0"    ' Value in $
        End If

        strQry = ""
        ' ============== Fetch Data ======================================================================
        MISReportFx.ProcessMessage = "Retrieving Data.."
        ' ---- Build Query ----------------------------------------------
        If MISReportFx.RepID = "MIS088" And Not blnPrintDetail And Val(arrParamString(25)) < 1 Then            ' PO Summary - Consolidated
            strQry = GeneratePOConsolidatedQuery(ShipmentBreakUp)
        Else : strQry = GeneratePOPeriodicComparisonQuery(ShipmentBreakUp)
        End If
        ' ---------------------------------------------------------------

        ' -- Execute Query ----------------------------------------------
        Try
            ds = MISReportFx.CommonFxn.GetData(strQry)
            dtTemp = ds.Tables(0)
            If (ds.Tables.Count > 1) Then dtCol = ds.Tables(1)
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
            MISReportFx.MakeFileXML(MISReportFx.OpenMode, dtTemp)
            MISReportFx.Status = MISReports.enumStatus.Completed
            Exit Sub
        End If
        ' ---------------------------------------------------------------

        ' -- Generate Report --------------------------------------------
        If blnPrintDetail Then                              ' PO List
            If (ShipmentBreakUp) Then
                GeneratePODetailReportShipmentBreakUp(MISReportFx.OpenMode)
            Else : GeneratePODetailReport(MISReportFx.OpenMode)
            End If
        ElseIf MISReportFx.RepID = "MIS089" Then            ' PO Growth Comparison 
            GeneratePOGrowthComparisonReport(MISReportFx.OpenMode)
        ElseIf Val(arrParamString(25)) < 1 Then            ' PO Summary - Consolidated
            GeneratePOConsolidatedReport(MISReportFx.OpenMode)
        Else                                                ' PO Periodic Comparison 
            GeneratePOPeriodicComparisonReport(MISReportFx.OpenMode)
        End If
        ' ---------------------------------------------------------------

        ' -- Build Selection Criteria String -------------------------------
        strValue = BuildSelectionCriteriaMIS()
        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        ' ------------------------------------------------------------------

    End Sub

#Region " Format Report - PO Periodic Comparison - 088 "
    Private Sub GeneratePOPeriodicComparisonReport(ByVal intMode As Integer)
        Dim i, j, k, intT1Count, intT2Count, intGroup2Count, intGroup3Count As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strValue, strAnchor, strGroupString As String
        Dim dblShipValue(), dblT2ShipValue(), dblT1ShipValue(), dblGShipValue(), dblHShipValue, dblHT2ShipValue, dblHT1ShipValue, dblHGShipValue, dblPage, dblVal As Double
        Dim dblShipCount(), dblT2ShipCount(), dblT1ShipCount(), dblGShipCount(), dblHShipCount, dblHT2ShipCount, dblHT1ShipCount, dblHGShipCount As Double
        Dim blnGroup1Printed, blnGroup2Printed As Boolean
        Dim drCol() As DataRow
        '----------------------------------------------------------
        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 Then Exit Sub
        ' -------------------------------------------------------------------------

        FormatReportColumn088(intMode)

        i = 0 : j = 0 : dblHGShipValue = 0 : ReDim dblGShipValue(dtCol.Rows.Count - 1) : dblHGShipCount = 0 : ReDim dblGShipCount(dtCol.Rows.Count - 1)
        For k = 0 To dtCol.Rows.Count - 1
            strValue = " YDateStart = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart")) & "' " _
                & " AND YDateEnd = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd")) & "' "
            dblGShipValue(k) = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(YValue1)", strValue)
            dblHGShipValue += dblGShipValue(k)
            If blnShowShipmentCount Then
                dblGShipCount(k) = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(ShipmentCount)", strValue)
                dblHGShipCount += dblGShipCount(k)
            End If
        Next

        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : blnGroup1Printed = False
            intT1Count = 0 : dblHT1ShipValue = 0 : ReDim dblT1ShipValue(dtCol.Rows.Count - 1) : dblHT1ShipCount = 0 : ReDim dblT1ShipCount(dtCol.Rows.Count - 1)
            intGroup2Count = dtTemp.DefaultView.ToTable(True, "GroupID1", "GroupID2", "GroupID3").Select("GroupID1 = '" & strGroupID1 & "'").Length

            For k = 0 To dtCol.Rows.Count - 1
                strValue = " GroupID1 = '" & strGroupID1 & "' " _
                    & " AND YDateStart = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart")) & "' " _
                    & " AND YDateEnd = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd")) & "' "
                dblT1ShipValue(k) = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(YValue1)", strValue)
                dblHT1ShipValue += dblT1ShipValue(k)
                If blnShowShipmentCount Then
                    dblT1ShipCount(k) = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(ShipmentCount)", strValue)
                    dblHT1ShipCount += dblT1ShipCount(k)
                End If
            Next

            Do While i < dtTemp.Rows.Count             ' Group 2 Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit Do
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : blnGroup2Printed = False
                intT2Count = 0 : dblHT2ShipValue = 0 : ReDim dblT2ShipValue(dtCol.Rows.Count - 1) : dblHT2ShipCount = 0 : ReDim dblT2ShipCount(dtCol.Rows.Count - 1)
                intGroup3Count = dtTemp.DefaultView.ToTable(True, "GroupID1", "GroupID2", "GroupID3").Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ").Length
                'intGroup3Count = dtTemp.Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ").Length

                For k = 0 To dtCol.Rows.Count - 1
                    strValue = " GroupID1 = '" & strGroupID1 & "' AND GroupID2 = '" & strGroupID2 & "' " _
                        & " AND YDateStart = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart")) & "' " _
                        & " AND YDateEnd = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd")) & "' "
                    dblT2ShipValue(k) = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(YValue1)", strValue)
                    dblHT2ShipValue += dblT2ShipValue(k)
                    If blnShowShipmentCount Then
                        dblT2ShipCount(k) = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(ShipmentCount)", strValue)
                        dblHT2ShipCount += dblT2ShipCount(k)
                    End If
                Next

                While i < dtTemp.Rows.Count     ' Detail Loop
                    If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Then Exit While
                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))
                    If Not bIncludeOthers Then
                        If intTopN > 0 And intT2Count >= intTopN Then
                            i += 1 : Continue While
                        End If
                    End If
                    ' ---- Get Values into Variables ------------------------------------------
                    dblHShipValue = 0 : ReDim dblShipValue(dtCol.Rows.Count - 1)
                    dblHShipCount = 0 : ReDim dblShipCount(dtCol.Rows.Count - 1)
                    'For k = 0 To dtCol.Rows.Count - 1
                    If strGroupName3 = "[Others]" Then
                        For k = 0 To dtCol.Rows.Count - 1
                            drCol = dtTemp.Select(" GroupID1 = '" & strGroupID1 & "' " _
                                                       & " And GroupID2 = '" & strGroupID2 & "' " _
                                                       & " And GroupName3 = '[Others]' " _
                                                       & " And YDateStart = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart")) & "' " _
                                                       & " And YDateEnd = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd")) & "' ")
                            For b = 0 To drCol.Length - 1
                                dblShipValue(k) += drCol(b).Item("YValue1")
                                dblHShipValue += drCol(b).Item("YValue1")
                                If blnShowShipmentCount Then
                                    dblShipCount(k) += drCol(b).Item("ShipmentCount")
                                    dblHShipCount += drCol(b).Item("ShipmentCount")
                                End If
                            Next
                        Next
                        strGroupID3 = "0000000000"
                    Else
                        For k = 0 To dtCol.Rows.Count - 1
                            drCol = dtTemp.Select(" GroupID1 = '" & strGroupID1 & "' " _
                                                       & " And GroupID2 = '" & strGroupID2 & "' " _
                                                       & " And GroupID3 = '" & strGroupID3 & "' " _
                                                       & " And YDateStart = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart")) & "' " _
                                                       & " And YDateEnd = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd")) & "' ")
                            If drCol.Length > 0 Then
                                dblShipValue(k) = drCol(0).Item("YValue1")
                                dblHShipValue += drCol(0).Item("YValue1")
                                If blnShowShipmentCount Then
                                    dblShipCount(k) = drCol(0).Item("ShipmentCount")
                                    dblHShipCount += drCol(0).Item("ShipmentCount")
                                End If

                                ' dblT2ShipValue(k) += drCol(0).Item("YValue1")
                                ' dblT1ShipValue(k) += drCol(0).Item("YValue1")
                                ' dblGShipValue(k) += drCol(0).Item("YValue1")
                            End If
                        Next
                    End If
                    'Next
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 1 -----------------------------------------------
                    If Trim(strGroupID1) <> "" And Not blnGroup1Printed Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver questext2 Bold'>" & Trim(strGroupName1) & "</td>")
                        For k = 1 To ((dtCol.Rows.Count + 1) * (IIf(bShowPage, 2, 1) + IIf(blnShowShipmentCount, 1, 0)))
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(k = ((dtCol.Rows.Count + 1) * (IIf(bShowPage, 2, 1) + IIf(blnShowShipmentCount, 1, 0))), "BorderRightSilver", "BorderRight") & " BorderTopSilver questext2 Bold'>&nbsp;</td>")
                        Next
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        blnGroup1Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 2 -----------------------------------------------
                    If Trim(strGroupID2) <> "" And Not blnGroup2Printed And intGroup3Count > 1 Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' align='left' valign='top' class='BorderRight " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>" & Trim(strGroupName2) & "</td>")
                        For k = 1 To ((dtCol.Rows.Count + 1) * (IIf(bShowPage, 2, 1) + IIf(blnShowShipmentCount, 1, 0)))
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(k = ((dtCol.Rows.Count + 1) * (IIf(bShowPage, 2, 1) + IIf(blnShowShipmentCount, 1, 0))), "BorderRightSilver", "BorderRight") & " " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>&nbsp;</td>")
                        Next
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        blnGroup2Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Details ------------------------------------------------------
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & IIf(intTopN > 0 AndAlso strGroupName3 = "[Others]", GetGroupID3(dtTemp, strGroupID1, strGroupID2, strGroupName3), strGroupID3) & "~" & strGroupName3)
                    strAnchor = GetAnchorString088Detail(strGroupString, intReportLevel > 2)

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    If intGroup3Count > 1 Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questext2'>" & strAnchor & IIf(Trim(dtTemp.Rows(i).Item("GroupName3")) = "", Trim(dtTemp.Rows(i).Item("GroupName2")), Trim(dtTemp.Rows(i).Item("GroupName3"))) & "</a>&nbsp;</td>")
                    Else
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='38%' align='left' valign='top' class='" & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strAnchor _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName2"))) _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "" Or Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", " - ") _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName3"))) _
                            & "</a>&nbsp;</td>")
                    End If

                    For k = 0 To dtCol.Rows.Count - 1
                        strValue = "2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart"), MISReportFx.DateFormat) _
                            & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd"), MISReportFx.DateFormat) _
                            & "|" & strGroupString
                        strAnchor = GetAnchorString088Detail(strValue)
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strAnchor & "" & IIf(dblShipValue(k) > 0, Format(dblShipValue(k), strValueFormat), "&nbsp;") & "</a></td>")
                        dblVal = IIf(intGroup3Count > 1, dblT2ShipValue(k), IIf(intGroup2Count > 1, dblT1ShipValue(k), dblGShipValue(k)))
                        dblPage = 0 : If dblVal > 0 Then dblPage = (dblShipValue(k) * 100) / dblVal
                        If blnShowShipmentCount Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='2%' align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strAnchor & "" & IIf(dblShipCount(k) > 0, Format(dblShipCount(k), "##,##0") & "", "&nbsp;") & "</a></td>")
                        If bShowPage Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='2%' align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strAnchor & "" & IIf(dblPage > 0, Format(dblPage, "##,##0;(##,##0)") & "%", "&nbsp;") & "</a></td>")
                    Next
                    strAnchor = GetAnchorString088Detail(strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " " & IIf(bShowPage, "BorderRight", "BorderRightSilver") & " questext2'>" & strAnchor & "" & IIf(dblHShipValue > 0, Format(dblHShipValue, strValueFormat), "&nbsp;") & "</a></td>")

                    dblVal = IIf(intGroup3Count > 1, dblHT2ShipValue, IIf(intGroup2Count > 1, dblHT1ShipValue, dblHGShipValue))
                    dblPage = 0 : If dblVal > 0 Then dblPage = (dblHShipValue * 100) / dblVal
                    If blnShowShipmentCount Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='2%' align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRightSilver questext2'>" & strAnchor & "" & IIf(dblHShipCount > 0, Format(dblHShipCount, "##,##0") & "", "&nbsp;") & "</a></td>")
                    If bShowPage Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='2%' align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRightSilver questext2'>" & strAnchor & "" & IIf(dblPage > 0, Format(dblPage, "##,##0.00;(##,##0.00)") & "%", "&nbsp;") & "</a></td>")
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
                    strAnchor = GetAnchorString088Detail(strGroupString, intReportLevel > 2)

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & "Sub Total</a>&nbsp;</td>")

                    For k = 0 To dtCol.Rows.Count - 1
                        strValue = "2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart"), MISReportFx.DateFormat) _
                            & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd"), MISReportFx.DateFormat) _
                            & "|" & strGroupString
                        strAnchor = GetAnchorString088Detail(strValue)
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT2ShipValue(k) > 0, Format(dblT2ShipValue(k), strValueFormat), "&nbsp;") & "</a></td>")
                        dblVal = IIf(dblT2ShipValue(k) < dblT1ShipValue(k), dblT1ShipValue(k), dblGShipValue(k))
                        dblPage = 0 : If dblVal > 0 Then dblPage = (dblT2ShipValue(k) * 100) / dblVal
                        If blnShowShipmentCount Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='2%' align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT2ShipCount(k) > 0, Format(dblT2ShipCount(k), "##,##0") & "", "&nbsp;") & "</a></td>")
                        If bShowPage Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='2%' align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblPage > 0, Format(dblPage, "##,##0;(##,##0)") & "%", "&nbsp;") & "</a></td>")
                    Next

                    strAnchor = GetAnchorString088Detail(strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop " & IIf(bShowPage, "BorderRight", "BorderRightSilver") & " questext2 Bold'>" & strAnchor & IIf(dblHT2ShipValue > 0, Format(dblHT2ShipValue, strValueFormat), "&nbsp;") & "</a></td>")
                    dblVal = IIf(dblHT2ShipValue < dblHT1ShipValue, dblHT1ShipValue, dblHGShipValue)
                    dblPage = 0 : If dblVal > 0 Then dblPage = (dblHT2ShipValue * 100) / dblVal
                    If blnShowShipmentCount Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='2%' align=right valign='top' class='BorderTop BorderRightSilver questext2 Bold'>" & strAnchor & IIf(dblHT2ShipCount > 0, Format(dblHT2ShipCount, "##,##0") & "", "&nbsp;") & "</a></td>")
                    If bShowPage Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='2%' align=right valign='top' class='BorderTop BorderRightSilver questext2 Bold'>" & strAnchor & IIf(dblPage > 0, Format(dblPage, "##,##0.00;(##,##0.00)") & "%", "&nbsp;") & "</a></td>")

                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                End If
                intT1Count += 1
                ' -------------------------------------------------------------------------
            Loop       ' Group Loop
            ' ---- Print Group 1 Footer - Totals --------------------------------------
            If Trim(strGroupName1) <> "" And intT1Count > 1 Then
                strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1)
                strAnchor = GetAnchorString088Detail(strGroupString, intReportLevel > 2)

                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='38%' align='left' valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & "Total</a>&nbsp;</td>")

                For k = 0 To dtCol.Rows.Count - 1
                    strValue = "2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart"), MISReportFx.DateFormat) _
                        & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd"), MISReportFx.DateFormat) _
                        & "|" & strGroupString
                    strAnchor = GetAnchorString088Detail(strValue)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT1ShipValue(k) > 0, Format(dblT1ShipValue(k), strValueFormat), "&nbsp;") & "</a></td>")
                    dblPage = 0 : If dblGShipValue(k) > 0 Then dblPage = (dblT1ShipValue(k) * 100) / dblGShipValue(k)
                    If blnShowShipmentCount Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='2%' align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT1ShipCount(k) > 0, Format(dblT1ShipCount(k), "##,##0") & "", "&nbsp;") & "</a></td>")
                    If bShowPage Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='2%' align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblPage > 0, Format(dblPage, "##,##0;(##,##0)") & "%", "&nbsp;") & "</a></td>")
                Next
                strAnchor = GetAnchorString088Detail(strGroupString)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop " & IIf(bShowPage, "BorderRight", "BorderRightSilver") & " questext2 Bold'>" & strAnchor & IIf(dblHT1ShipValue > 0, Format(dblHT1ShipValue, strValueFormat), "&nbsp;") & "</a></td>")
                dblPage = 0 : If dblHGShipValue > 0 Then dblPage = (dblHT1ShipValue * 100) / dblHGShipValue
                If blnShowShipmentCount Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='2%' align=right valign='top' class='BorderTop BorderRightSilver questext2 Bold'>" & strAnchor & IIf(dblHT1ShipCount > 0, Format(dblHT1ShipCount, "##,##0") & "", "&nbsp;") & "</a></td>")
                If bShowPage Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='2%' align=right valign='top' class='BorderTop BorderRightSilver questext2 Bold'>" & strAnchor & IIf(dblPage > 0, Format(dblPage, "##,##0.00;(##,##0.00)") & "%", "&nbsp;") & "</a></td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            End If
            ' -------------------------------------------------------------------------
        End While       ' Group Loop

        ' ---- Print Summary - Grand Totals ---------------------------------------
        strAnchor = GetAnchorString088Detail("", intReportLevel > 2)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' width='40%' align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & strAnchor & "Grand Total</a>&nbsp;</td>")
        For k = 0 To dtCol.Rows.Count - 1
            strValue = "2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart"), MISReportFx.DateFormat) _
                & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd"), MISReportFx.DateFormat)
            strAnchor = GetAnchorString088Detail(strValue)
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & strAnchor & IIf(dblGShipValue(k) > 0, Format(dblGShipValue(k), strValueFormat), "&nbsp;") & "<a/></td>")
            If blnShowShipmentCount Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & strAnchor & IIf(dblGShipCount(k) > 0, Format(dblGShipCount(k), "##,##0"), "&nbsp;") & "<a/></td>")
            If bShowPage Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='2%' align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>&nbsp;</td>")
        Next

        strAnchor = GetAnchorString088Detail("")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver " & IIf(bShowPage, "BorderRightWhite", "BorderRightSilver") & " questext2 Bold'>" & strAnchor & IIf(dblHGShipValue > 0, Format(dblHGShipValue, strValueFormat), "&nbsp;") & "</a></td>")
        If blnShowShipmentCount Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver " & IIf(bShowPage, "BorderRightWhite", "BorderRightSilver") & " questext2 Bold'>" & strAnchor & IIf(dblHGShipCount > 0, Format(dblHGShipCount, "##,##0"), "&nbsp;") & "</a></td>")
        If bShowPage Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='2%' align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr></table><br /><br /><br />")
        ' -------------------------------------------------------------------------

        ' ----- Create Graph ---------------------------------------------------
        If MISReportFx.blnDownloadGraph AndAlso MISReportFx.OpenMode > 5 AndAlso Not blnPrintDetail Then ' for download only
            Dim chart As MISChart
            chart = New MISChart(MISReportFx.RepID, dtTemp, arrParamString, IIf(Not bIncludeOthers, intTopN, 0))
            MISReportFx.PutValue(MISReportFx.OpenMode, chart.GetImageTag())
        End If
        ' ----------------------------------------------------------------------

    End Sub

    Public Sub FormatReportColumn088(ByVal intMode As Integer)
        Dim intCol As Integer
        Dim strValue, strValue2, strColumnHeading As String
        Dim dtSome1, dtSome2 As Date
        strColumnHeading = "" : strValue = "" : strValue2 = ""
        If Trim(strXCaption(0)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(2))

        Select Case Val(arrParamString(21))
            Case 11                 ' Open Only
                strValue &= "Open Orders" & IIf(MISReportFx.ViewType < 1, " (Open or On Hold, which are balance to ship)", "")
            Case 50                 ' Cancelled POs only
                strValue &= "Orders Cancelled"
            Case 80                 'Open or Short Shipped POs
                strValue &= "Short Shipped"
            Case 65                 ' Shipped Only
                strValue &= "Orders actually Shipped"
            Case 75                 ' Order Booking
                strValue &= "Order Booking"
            Case Else               ' Total Business
                strValue &= "Total Business" & IIf(MISReportFx.ViewType < 1, " (Shipped + Balance to Ship)", "")
        End Select
        strValue2 = GetDateCaption()

        MISReportFx.PutValue(intMode, "<table id='tblHeader1' class='tblHeader1' cellspacing='0' cellpadding='2' border='0' width='100%'>")
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td colspan='3' width='40%' align=center valign=middle class='FirstHeaderCell silver BorderLeftSilver BorderTopSilver BorderRightWhite questext2 Bold'>")
        MISReportFx.PutValue(intMode, "<big>" & strValue & "</big></td>")
        MISReportFx.PutValue(intMode, "<td width='60%' colspan='" & Format(((dtCol.Rows.Count + 1) * (IIf(bShowPage, 2, 1) + IIf(blnShowShipmentCount, 1, 0))), "0") & "' align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>" & strColumnCaptionForValue & "</td>")
        MISReportFx.PutValue(intMode, "</tr>")

        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td colspan='3' width='40%' align=center valign=middle class='Header silver BorderLeftSilver BorderRightWhite questext2 Bold'>")
        MISReportFx.PutValue(intMode, "" & strColumnHeading & "</td>")
        For intCol = 0 To dtCol.Rows.Count
            If intCol < dtCol.Rows.Count Then
                dtSome1 = CDate(dtCol.Rows(intCol).Item("YDateStart"))
                dtSome2 = CDate(dtCol.Rows(intCol).Item("YDateEnd"))
                If Val(arrParamString(25)) = 3 Then     '' Weekly
                    strValue = dtSome1.ToString("d-MMM") & " to " & dtSome2.ToString("d-MMM")
                Else
                    strValue = dtSome1.ToString("MMM")
                    If dtSome1.Year <> dtSome2.Year Then strValue &= " " & dtSome1.ToString("yyyy")
                    If dtSome1.Month <> dtSome2.Month Then strValue &= " to " & dtSome2.ToString("MMM")
                    strValue &= " " & dtSome2.ToString("yyyy")
                End If
            Else : strValue = "Total"
            End If
            MISReportFx.PutValue(intMode, "<td colspan='" & (1 + IIf(bShowPage, 1, 0) + IIf(blnShowShipmentCount, 1, 0)) & "' align=center valign=middle class='Header silver BorderTopWhite " & IIf(intCol = dtCol.Rows.Count, "BorderRightSilver", "BorderRightWhite") & " questext2 Bold'>")
            MISReportFx.PutValue(intMode, strValue & "</td>")
        Next
        MISReportFx.PutValue(intMode, "</tr>")

        If blnShowShipmentCount Then
            MISReportFx.PutValue(intMode, "<tr>")
            MISReportFx.PutValue(intMode, "<td colspan='3' width='40%' align=center valign=middle class='Header silver BorderLeftSilver BorderRightWhite questext2 Bold'>")
            MISReportFx.PutValue(intMode, "" & "</td>")
            For intCol = 0 To dtCol.Rows.Count
                MISReportFx.PutValue(intMode, "<td align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questext2 Bold'>")
                MISReportFx.PutValue(intMode, "&nbsp;Value</td>")

                MISReportFx.PutValue(intMode, "<td align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questext2 Bold'>")
                MISReportFx.PutValue(intMode, "&nbsp;Count</td>")
                If bShowPage Then
                    MISReportFx.PutValue(intMode, "<td align=center valign=middle class='Header silver BorderTopWhite " & IIf(intCol = dtCol.Rows.Count, "BorderRightSilver", "BorderRightWhite") & " questext2 Bold'>")
                    MISReportFx.PutValue(intMode, "&nbsp;%</td>")
                End If
            Next
            MISReportFx.PutValue(intMode, "</tr>")
        End If

    End Sub
    Private Function GetAnchorString088Detail(ByVal ReplaceStringValue As String, Optional ByVal Detail As Boolean = True) As String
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
        ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") & "38~" & IIf(Detail, 7, 0)
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & IIf(Detail, "7", "0") & Chr(34) & ", " _
             & Chr(34) & "MIS088" & Chr(34) & ", " _
             & Chr(34) & "401071000" & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamInfo, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillFullText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strRowDataString, "#", "%23"), "&", "%26") & Chr(34) & ")'>"
        ' -------------------------------------------------------------------------

        Return strAnchorString
    End Function
#End Region

#Region " Format Report - PO Growth Comparison - 089 "
    Private Sub GeneratePOGrowthComparisonReport(ByVal intMode As Integer)
        Dim i, j, k, intT1Count, intT2Count, intGroup2Count, intGroup3Count As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strDrillAnchor, strAnchor, strGroupString As String
        Dim dblShipValue, dblLShipValue, dblVariance, dblPageChange, dblPage, dblVal As Double
        Dim dblT2ShipValue, dblT2LShipValue As Double
        Dim dblT1ShipValue, dblT1LShipValue As Double
        Dim dblGShipValue, dblGLShipValue As Double
        Dim blnGroup1Printed, blnGroup2Printed As Boolean
        '----------------------------------------------------------
        '   Dim dblShipValue(), dblT2ShipValue(), dblT1ShipValue(), dblGShipValue(), dblT0ShipValue As Double

        FormatReportColumn089(intMode)

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='7' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------

        i = 0 : j = 0 : dblGShipValue = 0 : dblGLShipValue = 0
        dblGShipValue = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(YValue2)", "1=1")
        dblGLShipValue = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(YValue1)", "1=1")

        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : blnGroup1Printed = False
            intT1Count = 0 : dblT1ShipValue = 0 : dblT1LShipValue = 0
            dblT1ShipValue = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(YValue2)", "GroupID1 = '" & strGroupID1 & "' ")
            dblT1LShipValue = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(YValue1)", "GroupID1 = '" & strGroupID1 & "' ")
            intGroup2Count = dtTemp.Select("GroupID1 = '" & strGroupID1 & "'").Length

            Do While i < dtTemp.Rows.Count             ' Group 2 Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit Do
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : blnGroup2Printed = False
                intT2Count = 0 : dblT2ShipValue = 0 : dblT2LShipValue = 0
                dblT2ShipValue = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(YValue2)", "GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ")
                dblT2LShipValue = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(YValue1)", "GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ")
                intGroup3Count = dtTemp.Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ").Length

                While i < dtTemp.Rows.Count     ' Detail Loop
                    If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Then Exit While
                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))

                    ' ---- Get Values into Variables ------------------------------------------
                    dblShipValue = dtTemp.Rows(i).Item("YValue2")
                    dblLShipValue = dtTemp.Rows(i).Item("YValue1")

                    '' dblT2ShipValue += dblShipValue : dblT2LShipValue += dblLShipValue
                    '' dblT1ShipValue += dblShipValue : dblT1LShipValue += dblLShipValue
                    '' dblGShipValue += dblShipValue : dblGLShipValue += dblLShipValue
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 1 -----------------------------------------------
                    If Trim(strGroupID1) <> "" And Not blnGroup1Printed Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver questext2 Bold'>" & Trim(strGroupName1) & "</td>")
                        For k = 1 To (4 + IIf(bShowPage, 2, 0))
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(k = (4 + IIf(bShowPage, 2, 0)), "BorderRightSilver", "BorderRight") & " BorderTopSilver questext2 Bold'>&nbsp;</td>")
                        Next
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        blnGroup1Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 2 -----------------------------------------------
                    If Trim(strGroupID2) <> "" And Not blnGroup2Printed And intGroup3Count > 1 Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' align='left' valign='top' class='BorderRight " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>" & Trim(strGroupName2) & "</td>")
                        For k = 1 To (4 + IIf(bShowPage, 2, 0))
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(k = (4 + IIf(bShowPage, 2, 0)), "BorderRightSilver", "BorderRight") & " " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>&nbsp;</td>")
                        Next
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        blnGroup2Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Details ------------------------------------------------------
                    dblVariance = 0 : dblPageChange = 0
                    If dblShipValue > 0 And dblLShipValue > 0 Then
                        dblVariance = dblShipValue - dblLShipValue
                        dblPageChange = System.Math.Round((dblVariance * 100) / dblLShipValue, 2)
                    End If


                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3)
                    strDrillAnchor = GetAnchorString089(strGroupString, False)

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    If intGroup3Count > 1 Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questext2'>" & strDrillAnchor & IIf(Trim(dtTemp.Rows(i).Item("GroupName3")) = "", Trim(dtTemp.Rows(i).Item("GroupName2")), Trim(dtTemp.Rows(i).Item("GroupName3"))) & "</a>&nbsp;</td>")
                    Else
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='38%' align='left' valign='top' class='" & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strDrillAnchor _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName2"))) _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "" Or Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", " - ") _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName3"))) _
                            & "</a>&nbsp;</td>")
                    End If

                    strAnchor = GetAnchorString089("2~" & arrParamString(1) & "|3~" & arrParamString(4) & "|5~" & arrParamString(6) & "|6~|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strAnchor & IIf(dblLShipValue > 0, Format(dblLShipValue, strValueFormat), "&nbsp;") & "</a></td>")
                    dblVal = IIf(intGroup3Count > 1, dblT2LShipValue, IIf(intGroup2Count > 1, dblT1LShipValue, dblGLShipValue))
                    dblPage = 0 : If dblVal > 0 Then dblPage = (dblLShipValue * 100) / dblVal
                    If bShowPage Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strAnchor & IIf(dblPage > 0, Format(dblPage, "##,##0;(##,##0)") & "%", "&nbsp;") & "</a></td>")

                    strAnchor = GetAnchorString089("2~" & arrParamString(2) & "|3~" & arrParamString(3) & "|5~" & arrParamString(5) & "|6~|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strAnchor & IIf(dblShipValue > 0, Format(dblShipValue, strValueFormat), "&nbsp;") & "</a></td>")
                    dblVal = IIf(intGroup3Count > 1, dblT2ShipValue, IIf(intGroup2Count > 1, dblT1ShipValue, dblGShipValue))
                    dblPage = 0 : If dblVal > 0 Then dblPage = (dblShipValue * 100) / dblVal
                    If bShowPage Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strAnchor & IIf(dblPage > 0, Format(dblPage, "##,##0;(##,##0)") & "%", "&nbsp;") & "</a></td>")


                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strAnchor & IIf(dblVariance <> 0, Format(dblVariance, strValueFormat), "&nbsp;") & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRightSilver questext2'>" & strAnchor & IIf(dblPageChange <> 0, Format(dblPageChange, "##,##0;(##,##0)") & "%", "&nbsp;") & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                    ' -------------------------------------------------------------------------

                    i += 1 : intT2Count += 1
                End While       ' Detail Loop
                ' ---- Print Group 2 Footer - Totals --------------------------------------
                If Trim(strGroupName2) <> "" Then
                    dblVariance = 0 : dblPageChange = 0
                    If dblT2ShipValue > 0 And dblT2LShipValue > 0 Then
                        dblVariance = dblT2ShipValue - dblT2LShipValue
                        dblPageChange = System.Math.Round((dblVariance * 100) / dblT2LShipValue, 2)
                    End If
                End If

                If Trim(strGroupName2) <> "" And intT2Count > 1 Then
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2)
                    strDrillAnchor = GetAnchorString089(strGroupString, False)

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questext2 Bold'>" & strDrillAnchor & "Sub Total</a>&nbsp;</td>")

                    strAnchor = GetAnchorString089("2~" & arrParamString(1) & "|3~" & arrParamString(4) & "|5~" & arrParamString(6) & "|6~|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT2LShipValue > 0, Format(dblT2LShipValue, strValueFormat), "&nbsp;") & "</a></td>")
                    dblVal = IIf(dblT2LShipValue < dblT1LShipValue, dblT1LShipValue, dblGLShipValue)
                    dblPage = 0 : If dblVal > 0 Then dblPage = (dblT2LShipValue * 100) / dblVal
                    If bShowPage Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblPage > 0, Format(dblPage, "##,##0;(##,##0)") & "%", "&nbsp;") & "</a></td>")

                    strAnchor = GetAnchorString089("2~" & arrParamString(2) & "|3~" & arrParamString(3) & "|5~" & arrParamString(5) & "|6~|" & strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT2ShipValue > 0, Format(dblT2ShipValue, strValueFormat), "&nbsp;") & "</a></td>")
                    dblVal = IIf(dblT2ShipValue < dblT1ShipValue, dblT1ShipValue, dblGShipValue)
                    dblPage = 0 : If dblVal > 0 Then dblPage = (dblT2ShipValue * 100) / dblVal
                    If bShowPage Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblPage > 0, Format(dblPage, "##,##0;(##,##0)") & "%", "&nbsp;") & "</a></td>")

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strDrillAnchor & IIf(dblVariance > 0, Format(dblVariance, strValueFormat), "&nbsp;") & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRightSilver questext2 Bold'>" & strDrillAnchor & IIf(dblPageChange <> 0, Format(dblPageChange, "##,##0;(##,##0)") & "%", "&nbsp;") & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                End If
                intT1Count += 1
                ' -------------------------------------------------------------------------
            Loop       ' Group Loop
            ' ---- Print Group 1 Footer - Totals --------------------------------------
            If Trim(strGroupName1) <> "" Then
                dblVariance = 0 : dblPageChange = 0
                If dblT1ShipValue > 0 And dblT1LShipValue > 0 Then
                    dblVariance = dblT1ShipValue - dblT1LShipValue
                    dblPageChange = System.Math.Round((dblVariance * 100) / dblT1LShipValue, 2)
                End If
            End If

            If Trim(strGroupName1) <> "" And intT1Count > 1 Then
                strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1)
                strDrillAnchor = GetAnchorString089(strGroupString, False)

                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='38%' align='left' valign='top' class='BorderTop BorderRight questext2 Bold'>" & strDrillAnchor & "Total</a>&nbsp;</td>")

                strAnchor = GetAnchorString089("2~" & arrParamString(1) & "|3~" & arrParamString(4) & "|5~" & arrParamString(6) & "|6~|" & strGroupString)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT1LShipValue > 0, Format(dblT1LShipValue, strValueFormat), "&nbsp;") & "</a></td>")
                dblPage = 0 : If dblGLShipValue > 0 Then dblPage = (dblT1LShipValue * 100) / dblGLShipValue
                If bShowPage Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblPage > 0, Format(dblPage, "##,##0;(##,##0)") & "%", "&nbsp;") & "</a></td>")

                strAnchor = GetAnchorString089("2~" & arrParamString(2) & "|3~" & arrParamString(3) & "|5~" & arrParamString(5) & "|6~|" & strGroupString)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT1ShipValue > 0, Format(dblT1ShipValue, strValueFormat), "&nbsp;") & "<a/></td>")
                dblPage = 0 : If dblGShipValue > 0 Then dblPage = (dblT1ShipValue * 100) / dblGShipValue
                If bShowPage Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblPage > 0, Format(dblPage, "##,##0;(##,##0)") & "%", "&nbsp;") & "</a></td>")

                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strDrillAnchor & IIf(dblVariance > 0, Format(dblVariance, strValueFormat), "&nbsp;") & "</a></td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRightSilver questext2 Bold'>" & strDrillAnchor & IIf(dblPageChange <> 0, Format(dblPageChange, "##,##0;(##,##0)") & "%", "&nbsp;") & "</a></td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            End If
            ' -------------------------------------------------------------------------
        End While       ' Group Loop

        ' ---- Print Summary - Grand Totals ---------------------------------------
        dblVariance = 0 : dblPageChange = 0
        If dblGShipValue > 0 And dblGLShipValue > 0 Then
            dblVariance = dblGShipValue - dblGLShipValue
            dblPageChange = System.Math.Round((dblVariance * 100) / dblGLShipValue, 2)
        End If

        strDrillAnchor = GetAnchorString089("", False)

        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' width='40%' align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & strDrillAnchor & "Grand Total</a>&nbsp;</td>")

        strAnchor = GetAnchorString089("2~" & arrParamString(1) & "|3~" & arrParamString(4) & "|5~" & arrParamString(6) & "|6~")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & strAnchor & IIf(dblGLShipValue > 0, Format(dblGLShipValue, strValueFormat), "&nbsp;") & "</td>")
        If bShowPage Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>&nbsp;</td>")

        strAnchor = GetAnchorString089("2~" & arrParamString(2) & "|3~" & arrParamString(3) & "|5~" & arrParamString(5) & "|6~")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & strAnchor & IIf(dblGShipValue > 0, Format(dblGShipValue, strValueFormat), "&nbsp;") & "</a></td>")
        If bShowPage Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>&nbsp;</td>")

        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & strDrillAnchor & IIf(dblVariance > 0, Format(dblVariance, strValueFormat), "&nbsp;") & "</a></td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>" & strDrillAnchor & IIf(dblPageChange <> 0, Format(dblPageChange, "##,##0;(##,##0)") & "%", "&nbsp;") & "</a></td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr></table><br /><br /><br />")
        ' -------------------------------------------------------------------------

        ' ----- Create Graph ---------------------------------------------------
        If MISReportFx.blnDownloadGraph AndAlso MISReportFx.OpenMode > 5 AndAlso Not blnPrintDetail Then ' for download only
            Dim chart As MISChart
            chart = New MISChart(MISReportFx.RepID, dtTemp, arrParamString, IIf(Not bIncludeOthers, intTopN, 0))
            MISReportFx.PutValue(MISReportFx.OpenMode, chart.GetImageTag())
        End If
        ' ----------------------------------------------------------------------
    End Sub
    Public Sub FormatReportColumn089(ByVal intMode As Integer)
        Dim strValue, strValue2, strColumnHeading As String
        Dim blnShowColumn As Boolean
        Dim iLoop, jLoop As Integer

        blnShowColumn = dtCol.Rows.Count > 0 AndAlso Trim(dtCol.Rows(0).Item("ColumnName")) <> ""
        strColumnHeading = "" : strValue = "" : strValue2 = ""
        If Trim(strXCaption(0)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(2))

        Select Case Val(arrParamString(21))
            Case 11                 ' Open Only
                strValue &= "Open Orders" & IIf(MISReportFx.ViewType < 1, " (Open or On Hold, which are balance to ship)", "")
            Case 50                 ' Cancelled POs only
                strValue &= "Orders Cancelled"
            Case 80                 ' Short Shipped POs
                strValue &= "Short Shipped"
            Case 65                 ' Shipped Only
                strValue &= "Orders actually Shipped"
            Case 75
                strValue &= "Order Booking "
            Case Else               ' Total Business
                strValue &= "Total Business" & IIf(MISReportFx.ViewType < 1, " (Shipped + Balance to Ship)", "")
        End Select
        strValue2 = GetDateCaption()

        MISReportFx.PutValue(intMode, "<table id='tblHeader1' class='tblHeader1' cellspacing='0' cellpadding='2' border='0' width='100%'>")
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td colspan='3' width='60%' align=center valign=middle class='FirstHeaderCell silver BorderLeftSilver BorderTopSilver BorderRightWhite questext2 Bold'>")
        MISReportFx.PutValue(intMode, "<big>" & strValue & "</big></td>")
        MISReportFx.PutValue(intMode, "<td width='20%' colspan='" & (dtCol.Rows.Count * 2 * IIf(bShowPage, 2, 1)) & "' align=center valign=middle class='Header silver BorderTopSilver BorderRightWhite questext2 Bold'>" & strColumnCaptionForValue & "</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' rowspan='2' colspan='" & (dtCol.Rows.Count) & "' align=center valign=middle class='Header silver BorderTopSilver BorderRightWhite questext2 Bold'>Variance</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' rowspan='2' colspan='" & (dtCol.Rows.Count) & "' align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>%age<br />Change</td>")
        MISReportFx.PutValue(intMode, "</tr>")

        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td colspan='3' rowspan='" & IIf(blnShowColumn, "2", "1") & "' width='60%' align=center valign=middle class='Header silver BorderLeftSilver BorderRightWhite questext2 Bold'>" & strColumnHeading & "</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' colspan='" & (dtCol.Rows.Count * IIf(bShowPage, 2, 1)) & "' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questext2 Bold'>")
        MISReportFx.PutValue(intMode, "" & MISReportFx.CommonFxn.DateCheck.DateToString(MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(1), MISReportFx.DateFormat), MISReportFx.DateFormat, True, False) & "<br />")
        MISReportFx.PutValue(intMode, "to<br />")
        MISReportFx.PutValue(intMode, "" & MISReportFx.CommonFxn.DateCheck.DateToString(MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(4), MISReportFx.DateFormat), MISReportFx.DateFormat, True, False) & "")
        MISReportFx.PutValue(intMode, "</td>")

        MISReportFx.PutValue(intMode, "<td width='10%' colspan='" & (dtCol.Rows.Count * IIf(bShowPage, 2, 1)) & "' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questext2 Bold'>")
        MISReportFx.PutValue(intMode, "" & MISReportFx.CommonFxn.DateCheck.DateToString(MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(2), MISReportFx.DateFormat), MISReportFx.DateFormat, True, False) & "<br />")
        MISReportFx.PutValue(intMode, "to<br />")
        MISReportFx.PutValue(intMode, "" & MISReportFx.CommonFxn.DateCheck.DateToString(MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(3), MISReportFx.DateFormat), MISReportFx.DateFormat, True, False) & "")
        MISReportFx.PutValue(intMode, "</td>")
        MISReportFx.PutValue(intMode, "</tr>")

        If blnShowColumn Then
            MISReportFx.PutValue(intMode, "<tr>")
            For iLoop = 1 To 4
                For jLoop = 0 To dtCol.Rows.Count - 1
                    MISReportFx.PutValue(intMode, "<td width='1%' colspan='" & IIf(iLoop < 2 AndAlso bShowPage, "2", "1") & "' align=center valign=middle class='Header silver BorderTopWhite " & IIf(iLoop = 4 And jLoop = dtCol.Rows.Count - 1, "BorderRightSilver ", "BorderRightWhite ") & "questext2 Bold'>")
                    MISReportFx.PutValue(intMode, "" & Trim(dtCol.Rows(jLoop).Item("ColumnName")) & "</td>")
                Next
            Next
            MISReportFx.PutValue(intMode, "</tr>")
        End If
    End Sub
    Private Function GetAnchorString089(ByVal ReplaceStringValue As String, Optional ByVal Periodic As Boolean = True) As String
        Dim strAnchorString, strDrillParamInfo, strDrillParamText, strDrillFullText As String

        If MISReportFx.OpenMode > 5 Then Return ""

        ' ---- Initialize Values for Drill ----------------------------------------
        strDrillParamInfo = "" : strDrillParamText = "" : strDrillFullText = ""
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        If Not Periodic Then
            If Val(strXValueIdx(0)) < 1 And Val(strXValueIdx(1)) < 1 Then
                ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") _
                    & "33~" & strXValueIdx(2) & "|34~$$NEXTLEVEL$$"
            ElseIf Val(strXValueIdx(0)) < 1 Then
                ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") _
                    & "33~" & strXValueIdx(1) & "|34~" & strXValueIdx(2) & "|35~$$NEXTLEVEL$$"
            Else
                Return ""
            End If
        End If
        If Periodic Then ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") & "0~MIS088|25~1|1~|4~"
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & IIf(Periodic, "7", "0") & Chr(34) & ", " _
             & Chr(34) & IIf(Periodic, "MIS088", "MIS089") & Chr(34) & ", " _
             & Chr(34) & IIf(Periodic, "401071000", "401072000") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamInfo, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillFullText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strRowDataString, "#", "%23"), "&", "%26") & Chr(34) & ")'>"
        ' -------------------------------------------------------------------------

        Return strAnchorString
    End Function
#End Region

#Region " Format Report - PO Detail - 088Dtl "
    Private Sub GeneratePODetailReport(ByVal intMode As Integer)
        Dim i, j, k, intT1Count, intT2Count, intT3Count, intDelay As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strPOID, strPOItemHdrID, strValue, strAnchor As String
        Dim dblOrderQ, dblOrder, dblShippedQ, dblShipped, dblCancelledQ, dblCancelled, dblBalanceQ, dblBalance, dblBusiness As Double
        Dim dblT3OrderQ, dblT3Order, dblT3ShippedQ, dblT3Shipped, dblT3CancelledQ, dblT3Cancelled, dblT3BalanceQ, dblT3Balance, dblT3Business As Double
        Dim dblT2OrderQ, dblT2Order, dblT2ShippedQ, dblT2Shipped, dblT2CancelledQ, dblT2Cancelled, dblT2BalanceQ, dblT2Balance, dblT2Business As Double
        Dim dblT1OrderQ, dblT1Order, dblT1ShippedQ, dblT1Shipped, dblT1CancelledQ, dblT1Cancelled, dblT1BalanceQ, dblT1Balance, dblT1Business As Double
        Dim dblGOrderQ, dblGOrder, dblGShippedQ, dblGShipped, dblGCancelledQ, dblGCancelled, dblGBalanceQ, dblGBalance, dblGBusiness As Double
        Dim blnGroup1Printed, blnGroup2Printed, blnGroup3Printed As Boolean
        '----------------------------------------------------------

        FormatReportColumn088Detail(intMode)

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='19' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------

        i = 0 : j = 0 : dblGOrderQ = 0 : dblGShippedQ = 0 : dblGCancelledQ = 0 : dblGBalanceQ = 0
        dblGOrder = 0 : dblGShipped = 0 : dblGCancelled = 0 : dblGBalance = 0 : dblGBusiness = 0
        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : blnGroup1Printed = False
            intT1Count = 0 : dblT1OrderQ = 0 : dblT1ShippedQ = 0 : dblT1CancelledQ = 0 : dblT1BalanceQ = 0
            dblT1Order = 0 : dblT1Shipped = 0 : dblT1Cancelled = 0 : dblT1Balance = 0 : dblT1Business = 0

            Do While i < dtTemp.Rows.Count             ' Group 2 Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit Do
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : blnGroup2Printed = False
                intT2Count = 0 : dblT2OrderQ = 0 : dblT2ShippedQ = 0 : dblT2CancelledQ = 0 : dblT2BalanceQ = 0
                dblT2Order = 0 : dblT2Shipped = 0 : dblT2Cancelled = 0 : dblT2Balance = 0 : dblT2Business = 0

                While i < dtTemp.Rows.Count     ' Group 3 Loop
                    If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Then Exit While
                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))
                    strPOID = "" : strPOItemHdrID = "" : blnGroup3Printed = False
                    intT3Count = 0 : dblT3OrderQ = 0 : dblT3ShippedQ = 0 : dblT3CancelledQ = 0 : dblT3BalanceQ = 0
                    dblT3Order = 0 : dblT3Shipped = 0 : dblT3Cancelled = 0 : dblT3Balance = 0 : dblT3Business = 0

                    Do While i < dtTemp.Rows.Count             ' Detail Loop
                        If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Or strGroupID3 <> dtTemp.Rows(i).Item("GroupID3") Then Exit Do

                        ' ---- Print Group Header 1 -----------------------------------------------
                        If Trim(strGroupID1) <> "" And Not blnGroup1Printed Then
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='5' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver questext2 Bold'>" & Trim(strGroupName1) & "</td>")
                            For k = 1 To 14
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(k = 14, "BorderRightSilver", "BorderRight") & " BorderTopSilver questext2 Bold'>&nbsp;</td>")
                            Next
                            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                            blnGroup1Printed = True
                        End If
                        ' -------------------------------------------------------------------------

                        ' ---- Print Group Header 2 -----------------------------------------------
                        If Trim(strGroupID2) <> "" And Not blnGroup2Printed Then
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='4' align='left' valign='top' class='BorderRight " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>" & Trim(strGroupName2) & "</td>")
                            For k = 1 To 14
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(k = 14, "BorderRightSilver", "BorderRight") & " " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>&nbsp;</td>")
                            Next
                            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                            blnGroup2Printed = True
                        End If
                        ' -------------------------------------------------------------------------

                        ' ---- Print Group Header 3 -----------------------------------------------
                        If Trim(strGroupName3) <> "" And Not blnGroup3Printed Then
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 2, "class='yellow'", "") & ">")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver " & IIf(intReportLevel < 2, "BorderTopSilver", "BorderTop") & " " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='" & IIf(intReportLevel < 2, "BorderTopSilver", "BorderTop") & " " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' colspan='3' align='left' valign='top' class='BorderRight " & IIf(intReportLevel < 2, "BorderTopSilver", "BorderTop") & " " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>" & Trim(dtTemp.Rows(i).Item("GroupName3")) & "&nbsp;</td>")
                            For k = 1 To 14
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(k = 14, "BorderRightSilver", "BorderRight") & " " & IIf(intReportLevel < 2, "BorderTopSilver", "BorderTop") & " " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;</td>")
                            Next
                            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                            blnGroup3Printed = True
                        End If
                        ' -------------------------------------------------------------------------

                        ' ---- Get Values into Variables ------------------------------------------
                        ' Order
                        dblOrderQ = dtTemp.Rows(i).Item("OrderQty") : dblOrder = dblOrderQ * dtTemp.Rows(i).Item("OrderPrice")

                        'Shipped
                        dblShippedQ = dtTemp.Rows(i).Item("ShippedQty") : dblShipped = dtTemp.Rows(i).Item("ShippedValue")

                        ' Cancelled / Balance
                        dblCancelledQ = 0 : dblBalanceQ = 0
                        If dtTemp.Rows(i).Item("POStatus") >= 50 And dtTemp.Rows(i).Item("POStatus") < 70 And dblOrderQ > dblShippedQ Then
                            dblCancelledQ = dblOrderQ - dblShippedQ
                            If dblCancelledQ < 0 Then dblCancelledQ = 0
                        Else
                            dblBalanceQ = dblOrderQ - dblShippedQ
                            If dblBalanceQ < 0 Then dblBalanceQ = 0
                        End If
                        dblCancelled = dblCancelledQ * dtTemp.Rows(i).Item("OrderPrice")
                        dblBalance = dblBalanceQ * dtTemp.Rows(i).Item("OrderPrice")

                        ' Total Business
                        dblBusiness = dblShipped + dblBalance

                        If dtTemp.Rows(i).Item("ValueDiv") > 0 Then
                            dblOrder *= dtTemp.Rows(i).Item("ValueDiv")
                            dblShipped *= dtTemp.Rows(i).Item("ValueDiv")
                            dblCancelled *= dtTemp.Rows(i).Item("ValueDiv")
                            dblBalance *= dtTemp.Rows(i).Item("ValueDiv")
                            dblBusiness *= dtTemp.Rows(i).Item("ValueDiv")
                        End If

                        dblT3OrderQ += dblOrderQ : dblT3ShippedQ += dblShippedQ : dblT3CancelledQ += dblCancelledQ : dblT3BalanceQ += dblBalanceQ
                        dblT3Order += dblOrder : dblT3Shipped += dblShipped : dblT3Cancelled += dblCancelled
                        dblT3Balance += dblBalance : dblT3Business += dblBusiness

                        dblT2OrderQ += dblOrderQ : dblT2ShippedQ += dblShippedQ : dblT2CancelledQ += dblCancelledQ : dblT2BalanceQ += dblBalanceQ
                        dblT2Order += dblOrder : dblT2Shipped += dblShipped : dblT2Cancelled += dblCancelled
                        dblT2Balance += dblBalance : dblT2Business += dblBusiness

                        dblT1OrderQ += dblOrderQ : dblT1ShippedQ += dblShippedQ : dblT1CancelledQ += dblCancelledQ : dblT1BalanceQ += dblBalanceQ
                        dblT1Order += dblOrder : dblT1Shipped += dblShipped : dblT1Cancelled += dblCancelled
                        dblT1Balance += dblBalance : dblT1Business += dblBusiness

                        dblGOrderQ += dblOrderQ : dblGShippedQ += dblShippedQ : dblGCancelledQ += dblCancelledQ : dblGBalanceQ += dblBalanceQ
                        dblGOrder += dblOrder : dblGShipped += dblShipped : dblGCancelled += dblCancelled
                        dblGBalance += dblBalance : dblGBusiness += dblBusiness
                        ' -------------------------------------------------------------------------

                        ' ---- Print Details ------------------------------------------------------
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver " & IIf(strPOID = dtTemp.Rows(i).Item("POID"), "", "BorderTop ") & " questext2'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='" & IIf(strPOID = dtTemp.Rows(i).Item("POID"), "", "BorderTop ") & " questext2'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='" & IIf(strPOID = dtTemp.Rows(i).Item("POID"), "", "BorderTop ") & " questext2'>&nbsp;&nbsp;&nbsp;</td>")

                        ' -------- PO Ref
                        strAnchor = ""
                        If MISReportFx.OpenMode <= 5 Then
                            strAnchor = "<A class='questions' href='javascript:CallForm(" _
                                & Chr(34) & "BPO" & Chr(34) & ", " _
                                & Chr(34) & dtTemp.Rows(i).Item("POID") & Chr(34) & ", " _
                                & Chr(34) & Chr(34) & ", " _
                                & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ")'>"
                        End If

                        strValue = ""
                        If strPOID <> dtTemp.Rows(i).Item("POID") Then
                            strValue = Trim(dtTemp.Rows(i).Item("BuyerPONo"))
                            If Trim(strValue) = "" Then strValue = Trim(dtTemp.Rows(i).Item("IIPONo"))
                            If Trim(strValue) = "" Then strValue = MISReportFx.FrontObject.removeZeros(dtTemp.Rows(i).Item("POID"), 3)
                            strValue = strAnchor & strValue
                        End If
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='20%' align='left' valign='top' class='" & IIf(strPOID = dtTemp.Rows(i).Item("POID"), "", "BorderTop ") & "BorderRight questext2'>" & strValue & "</a>&nbsp;</td>")

                        ' -------- Item Ref
                        strValue = ""
                        If Trim(dtTemp.Rows(i).Item("CustomerItemRef")) <> "" Then
                            strValue &= Trim(dtTemp.Rows(i).Item("CustomerItemRef"))
                        ElseIf Trim(dtTemp.Rows(i).Item("CustomerItemRef2")) <> "" Then
                            strValue &= Trim(dtTemp.Rows(i).Item("CustomerItemRef"))
                        ElseIf Trim(dtTemp.Rows(i).Item("ItemNo")) <> "" Then
                            If MISReportFx.CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                                strValue &= Trim(dtTemp.Rows(i).Item("ItemNo"))
                            Else
                                strValue &= MISReportFx.FrontObject.removeZeros(dtTemp.Rows(i).Item("ItemNo"), 2)
                            End If
                        Else
                            strValue &= Trim(dtTemp.Rows(i).Item("ItemSet"))
                        End If
                        If blnShowItemDescr Then
                            If Trim(dtTemp.Rows(i).Item("CustomerItemDescr")) <> "" Then
                                strValue &= " (" & Trim(dtTemp.Rows(i).Item("CustomerItemDescr")) & ") "
                            End If
                        End If
                        If Trim(dtTemp.Rows(i).Item("ItemBriefDescr")) <> "" Then strValue &= " [" & Trim(dtTemp.Rows(i).Item("ItemBriefDescr")) & "]"
                        If Trim(dtTemp.Rows(i).Item("ColorDescr")) <> "" Then strValue &= " (" & Trim(dtTemp.Rows(i).Item("ColorDescr")) & ")"

                        strAnchor = ""
                        If MISReportFx.OpenMode <= 5 Then
                            strAnchor = "<a class='questions' href='javascript:CallForm(" _
                             & Chr(34) & "POI" & Chr(34) & ", " _
                             & Chr(34) & dtTemp.Rows(i).Item("POItemHdrID") & Chr(34) & ", " _
                             & Chr(34) & dtTemp.Rows(i).Item("POID") & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ")'>"
                        End If

                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='14%' align='left' valign='top' class='BorderTop BorderRight questext2'>" & strAnchor & Trim(strValue) & "</a>&nbsp;</td>")

                        ' -------- Order
                        ' Order Qty
                        strValue = "<td nowrap width='4%' align='right' valign='top' class='BorderTop BorderRight questext2'>" & strAnchor & ""
                        strValue &= IIf(dblOrderQ > 0, Format(dblOrderQ, "##,##0;(##,###)"), "&nbsp;")
                        strValue &= "</a></td>"
                        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

                        ' Order Price
                        strValue = "<td nowrap width='4%' align='right' valign='top' class='BorderTop BorderRight questext2'>&nbsp;" & strAnchor & ""
                        If Trim(dtTemp.Rows(i).Item("CurrSymbol")) <> "" And dtTemp.Rows(i).Item("OrderPrice") > 0 Then strValue &= Trim(dtTemp.Rows(i).Item("CurrSymbol")) & " "
                        If dtTemp.Rows(i).Item("OrderPrice") > 0 Then strValue &= Format(dtTemp.Rows(i).Item("OrderPrice"), "##,##0.00;(##,###.00)")
                        strValue &= "</a></td>"
                        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

                        ' Order Value
                        strValue = "<td nowrap width='4%' align='right' valign='top' class='BorderTop BorderRight questext2'>" & strAnchor & ""
                        strValue &= IIf(dblOrder > 0, Format(dblOrder, "##,##0.00;(##,###.00)"), "&nbsp;")
                        strValue &= "</a></td>"
                        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

                        ' Order Booking Date
                        strValue = "<td nowrap width='4%' align='right' valign='top' class='BorderTop BorderRight questext2'>&nbsp;" & strAnchor & "" _
                            & MISReportFx.CommonFxn.DateCheck.DateToString(dtTemp.Rows(i).Item("OrdBookDt"), MISReportFx.DateFormat, True, False) _
                            & "</a></td>"
                        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

                        ' -------- Shipped
                        ' Shipped Qty
                        strValue = "<td nowrap width='4%' align='right' valign='top' class='BorderTop BorderRight questext2'>" & strAnchor & ""
                        strValue &= IIf(dblShippedQ > 0, Format(dblShippedQ, "##,##0;(##,###)"), "&nbsp;")
                        strValue &= "</a></td>"
                        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

                        ' Shipped Value
                        strValue = "<td nowrap width='4%' align='right' valign='top' class='BorderTop BorderRight questext2'>" & strAnchor & ""
                        strValue &= IIf(dblShipped > 0, Format(dblShipped, "##,##0.00;(##,###.00)"), "&nbsp;")
                        strValue &= "</a></td>"
                        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

                        ' Shipped Date
                        intDelay = 0
                        If Not IsDBNull(dtTemp.Rows(i).Item("ShipTgtDt")) And Not IsDBNull(dtTemp.Rows(i).Item("ShipDt")) Then
                            intDelay = DateDiff(DateInterval.Day, dtTemp.Rows(i).Item("ShipTgtDt"), dtTemp.Rows(i).Item("ShipDt"))
                        End If
                        strValue = "<td nowrap width='4%' align='right' valign='top' class='BorderTop BorderRight questext2'>&nbsp;" & strAnchor & "" _
                            & "<span " & IIf(intDelay > 0, "style='color:Red'", "") & ">" _
                            & MISReportFx.CommonFxn.DateCheck.DateToString(dtTemp.Rows(i).Item("ShipDt"), MISReportFx.DateFormat, True, False) _
                            & "</span></a></td>"
                        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

                        ' -------- Cancelled
                        ' Cancelled Qty
                        strValue = "<td nowrap width='4%' align='right' valign='top' class='BorderTop BorderRight questext2'>" & strAnchor & ""
                        strValue &= IIf(dblCancelledQ > 0, Format(dblCancelledQ, "##,##0;(##,###)"), "&nbsp;")
                        strValue &= "</a></td>"
                        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

                        ' Cancelled Value
                        strValue = "<td nowrap width='4%' align='right' valign='top' class='BorderTop BorderRight questext2'>" & strAnchor & ""
                        strValue &= IIf(dblCancelled > 0, Format(dblCancelled, "##,##0.00;(##,###.00)"), "&nbsp;")
                        strValue &= "</a></td>"
                        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

                        ' -------- Balance
                        ' Balance Qty
                        strValue = "<td nowrap width='4%' align='right' valign='top' class='BorderTop BorderRight questext2'>" & strAnchor & ""
                        strValue &= IIf(dblBalanceQ > 0, Format(dblBalanceQ, "##,##0;(##,###)"), "&nbsp;")
                        strValue &= "</a></td>"
                        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

                        ' Balance Value
                        strValue = "<td nowrap width='4%' align='right' valign='top' class='BorderTop BorderRight questext2'>" & strAnchor & ""
                        strValue &= IIf(dblBalance > 0, Format(dblBalance, "##,##0.00;(##,###.00)"), "&nbsp;")
                        strValue &= "</a></td>"
                        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

                        ' Shipment Target
                        intDelay = 0
                        If dblBalanceQ > 0 And Not IsDBNull(dtTemp.Rows(i).Item("ShipTgtDt")) Then
                            intDelay = DateDiff(DateInterval.Day, dtTemp.Rows(i).Item("ShipTgtDt"), dtTemp.Rows(i).Item("sysDt"))
                        End If
                        strValue = "<td nowrap width='4%' align='right' valign='top' class='BorderTop BorderRight questext2'>&nbsp;" & strAnchor & "" _
                            & "<span " & IIf(intDelay > 0, "style='color:Red'", "") & ">" _
                            & MISReportFx.CommonFxn.DateCheck.DateToString(dtTemp.Rows(i).Item("ShipTgtDt"), MISReportFx.DateFormat, True, False) _
                            & "</span></a></td>"
                        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

                        ' -------- Business
                        strValue = "<td nowrap width='4%' align='right' valign='top' class='BorderTop BorderRight questext2'>" & strAnchor & ""
                        strValue &= IIf(dblBusiness > 0, Format(dblBusiness, "##,##0.00;(##,###.00)"), "&nbsp;")
                        strValue &= "</a></td>"
                        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

                        ' -------- Order Status
                        strValue = "<td width='4%' align='left' valign='top' class='BorderTop BorderRightSilver questext2'>&nbsp;" & strAnchor & ""
                        strValue &= IIf(dtTemp.Rows(i).Item("POStatus") = 65, "Closed", IIf(dtTemp.Rows(i).Item("POStatus") = 50, "Cancelled", IIf(dtTemp.Rows(i).Item("POStatus") = 20, "On-hold", "Open")))
                        strValue &= "</a></td>"
                        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        ' -------------------------------------------------------------------------
                        strPOID = dtTemp.Rows(i).Item("POID")
                        intT3Count += 1

                        ' --- Skip Same PO Item Header Records ------------------------------------
                        strPOItemHdrID = dtTemp.Rows(i).Item("POItemHdrID")
                        While i < dtTemp.Rows.Count     ' Skip Same POItemHdrID
                            If strPOItemHdrID <> dtTemp.Rows(i).Item("POItemHdrID") Then Exit While
                            i += 1
                        End While
                        ' -------------------------------------------------------------------------

                    Loop        ' Detail Loop
                    '' ---- Print Group 3 Footer - Totals --------------------------------------
                    If Trim(strGroupName3) <> "" And intT3Count > 1 Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 2, "class='yellow'", "") & ">")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='34%' colspan='2' align='left' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>Sub Total&nbsp;</td>")

                        ' Order
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>" & IIf(dblT3OrderQ > 0, Format(dblT3OrderQ, "##,##0;(##,###)"), "&nbsp;") & "</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>" & IIf(dblT3Order > 0, Format(dblT3Order, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'></td>")

                        ' Shipped
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>" & IIf(dblT3ShippedQ > 0, Format(dblT3ShippedQ, "##,##0;(##,###)"), "&nbsp;") & "</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>" & IIf(dblT3Shipped > 0, Format(dblT3Shipped, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;</td>")

                        ' Cancelled Qty
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>" & IIf(dblT3CancelledQ > 0, Format(dblT3CancelledQ, "##,##0;(##,###)"), "&nbsp;") & "</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>" & IIf(dblT3Cancelled > 0, Format(dblT3Cancelled, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")

                        ' Balance Qty
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>" & IIf(dblT3BalanceQ > 0, Format(dblT3BalanceQ, "##,##0;(##,###)"), "&nbsp;") & "</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>" & IIf(dblT3Balance > 0, Format(dblT3Balance, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;</td>")

                        ' Business
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>" & IIf(dblT3Business > 0, Format(dblT3Business, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")

                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRightSilver " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                    End If
                    intT2Count += 1
                    ' -------------------------------------------------------------------------
                End While       ' Group Loop
                ' ---- Print Group 2 Footer - Totals --------------------------------------
                If Trim(strGroupName2) <> "" And intT2Count > 1 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel > 2, "", "class='yellow'") & ">")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2 Bold'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questext2 Bold'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' colspan='3' align='left' valign='top' class='BorderTop BorderRight questext2 Bold'>Total&nbsp;</td>")

                    ' Order
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>" & IIf(dblT2OrderQ > 0, Format(dblT2OrderQ, "##,##0;(##,###)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>" & IIf(dblT2Order > 0, Format(dblT2Order, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>&nbsp;</td>")

                    ' Shipped
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>" & IIf(dblT2ShippedQ > 0, Format(dblT2ShippedQ, "##,##0;(##,###)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>" & IIf(dblT2Shipped > 0, Format(dblT2Shipped, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>&nbsp;</td>")

                    ' Cancelled Qty
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>" & IIf(dblT2CancelledQ > 0, Format(dblT2CancelledQ, "##,##0;(##,###)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>" & IIf(dblT2Cancelled > 0, Format(dblT2Cancelled, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")

                    ' Balance Qty
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>" & IIf(dblT2BalanceQ > 0, Format(dblT2BalanceQ, "##,##0;(##,###)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>" & IIf(dblT2Balance > 0, Format(dblT2Balance, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>&nbsp;</td>")

                    ' Business
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>" & IIf(dblT2Business > 0, Format(dblT2Business, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRightSilver questext2 Bold'>&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                End If
                intT1Count += 1
                ' -------------------------------------------------------------------------
            Loop       ' Group Loop
            ' ---- Print Group 1 Footer - Totals --------------------------------------
            If Trim(strGroupName1) <> "" And intT1Count > 1 Then
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2 Bold'>&nbsp;&nbsp;&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='38%' colspan='4' align='left' valign='top' class='BorderTop BorderRight questext2 Bold'>Total&nbsp;</td>")

                ' Order
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>" & IIf(dblT1OrderQ > 0, Format(dblT1OrderQ, "##,##0;(##,###)"), "&nbsp;") & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>" & IIf(dblT1Order > 0, Format(dblT1Order, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>&nbsp;</td>")

                ' Shipped
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>" & IIf(dblT1ShippedQ > 0, Format(dblT1ShippedQ, "##,##0;(##,###)"), "&nbsp;") & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>" & IIf(dblT1Shipped > 0, Format(dblT1Shipped, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>&nbsp;</td>")

                ' Cancelled Qty
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>" & IIf(dblT1CancelledQ > 0, Format(dblT1CancelledQ, "##,##0;(##,###)"), "&nbsp;") & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>" & IIf(dblT1Cancelled > 0, Format(dblT1Cancelled, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")

                ' Balance Qty
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>" & IIf(dblT1BalanceQ > 0, Format(dblT1BalanceQ, "##,##0;(##,###)"), "&nbsp;") & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>" & IIf(dblT1Balance > 0, Format(dblT1Balance, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>&nbsp;</td>")

                ' Business
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>" & IIf(dblT1Business > 0, Format(dblT1Business, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")

                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRightSilver questext2 Bold'>&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            End If
            ' -------------------------------------------------------------------------
        End While       ' Group Loop

        ' ---- Print Summary - Grand Totals ---------------------------------------
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='40%' colspan='5' align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>Grand Total&nbsp;</td>")

        ' Order
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRight questext2 Bold'>" & IIf(dblGOrderQ > 0, Format(dblGOrderQ, "##,##0;(##,###)"), "&nbsp;") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRight questext2 Bold'>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRight questext2 Bold'>" & IIf(dblGOrder > 0, Format(dblGOrder, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>&nbsp;</td>")

        ' Shipped
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRight questext2 Bold'>" & IIf(dblGShippedQ > 0, Format(dblGShippedQ, "##,##0;(##,###)"), "&nbsp;") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRight questext2 Bold'>" & IIf(dblGShipped > 0, Format(dblGShipped, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>&nbsp;</td>")

        ' Cancelled Qty
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRight questext2 Bold'>" & IIf(dblGCancelledQ > 0, Format(dblGCancelledQ, "##,##0;(##,###)"), "&nbsp;") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & IIf(dblGCancelled > 0, Format(dblGCancelled, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")

        ' Balance Qty
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRight questext2 Bold'>" & IIf(dblGBalanceQ > 0, Format(dblGBalanceQ, "##,##0;(##,###)"), "&nbsp;") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRight questext2 Bold'>" & IIf(dblGBalance > 0, Format(dblGBalance, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>&nbsp;</td>")

        ' Business
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & IIf(dblGBusiness > 0, Format(dblGBusiness, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")

        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr></table><br /><br /><br />")
        ' -------------------------------------------------------------------------

    End Sub
    Private Sub GeneratePODetailReportShipmentBreakUp(ByVal intMode As Integer)
        Dim i, iTemp, j, k, intT1Count, intT2Count, intT3Count, intDelay, iRowSpan As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strPOID, strPOItemHdrID, strPOItemHdrIDTemp, strValue, strAnchor As String
        Dim dblOrderQ, dblOrder, dblShippedQ, dblShippedQTemp, dblShipped, dblShippedTemp, dblCancelledQ, dblCancelled, dblBalanceQ, dblBalance, dblBusiness As Double
        Dim dblT3OrderQ, dblT3Order, dblT3ShippedQ, dblT3Shipped, dblT3CancelledQ, dblT3Cancelled, dblT3BalanceQ, dblT3Balance, dblT3Business As Double
        Dim dblT2OrderQ, dblT2Order, dblT2ShippedQ, dblT2Shipped, dblT2CancelledQ, dblT2Cancelled, dblT2BalanceQ, dblT2Balance, dblT2Business As Double
        Dim dblT1OrderQ, dblT1Order, dblT1ShippedQ, dblT1Shipped, dblT1CancelledQ, dblT1Cancelled, dblT1BalanceQ, dblT1Balance, dblT1Business As Double
        Dim dblGOrderQ, dblGOrder, dblGShippedQ, dblGShipped, dblGCancelledQ, dblGCancelled, dblGBalanceQ, dblGBalance, dblGBusiness As Double
        Dim blnGroup1Printed, blnGroup2Printed, blnGroup3Printed As Boolean
        '----------------------------------------------------------

        FormatReportColumn088Detail(intMode)

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='19' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------

        i = 0 : j = 0 : dblGOrderQ = 0 : dblGShippedQ = 0 : dblGCancelledQ = 0 : dblGBalanceQ = 0
        dblGOrder = 0 : dblGShipped = 0 : dblGCancelled = 0 : dblGBalance = 0 : dblGBusiness = 0
        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : blnGroup1Printed = False
            intT1Count = 0 : dblT1OrderQ = 0 : dblT1ShippedQ = 0 : dblT1CancelledQ = 0 : dblT1BalanceQ = 0
            dblT1Order = 0 : dblT1Shipped = 0 : dblT1Cancelled = 0 : dblT1Balance = 0 : dblT1Business = 0

            Do While i < dtTemp.Rows.Count             ' Group 2 Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit Do
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : blnGroup2Printed = False
                intT2Count = 0 : dblT2OrderQ = 0 : dblT2ShippedQ = 0 : dblT2CancelledQ = 0 : dblT2BalanceQ = 0
                dblT2Order = 0 : dblT2Shipped = 0 : dblT2Cancelled = 0 : dblT2Balance = 0 : dblT2Business = 0

                While i < dtTemp.Rows.Count     ' Group 3 Loop
                    If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Then Exit While
                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))
                    strPOID = "" : strPOItemHdrID = "" : strPOItemHdrIDTemp = "" : blnGroup3Printed = False
                    intT3Count = 0 : dblT3OrderQ = 0 : dblT3ShippedQ = 0 : dblT3CancelledQ = 0 : dblT3BalanceQ = 0
                    dblT3Order = 0 : dblT3Shipped = 0 : dblT3Cancelled = 0 : dblT3Balance = 0 : dblT3Business = 0

                    Do While i < dtTemp.Rows.Count             ' Detail Loop
                        If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Or strGroupID3 <> dtTemp.Rows(i).Item("GroupID3") Then Exit Do

                        ' ---- Print Group Header 1 -----------------------------------------------
                        If Trim(strGroupID1) <> "" And Not blnGroup1Printed Then
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='5' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver questext2 Bold'>" & Trim(strGroupName1) & "</td>")
                            For k = 1 To 14
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(k = 14, "BorderRightSilver", "BorderRight") & " BorderTopSilver questext2 Bold'>&nbsp;</td>")
                            Next
                            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                            blnGroup1Printed = True
                        End If
                        ' -------------------------------------------------------------------------

                        ' ---- Print Group Header 2 -----------------------------------------------
                        If Trim(strGroupID2) <> "" And Not blnGroup2Printed Then
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='4' align='left' valign='top' class='BorderRight " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>" & Trim(strGroupName2) & "</td>")
                            For k = 1 To 14
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(k = 14, "BorderRightSilver", "BorderRight") & " " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>&nbsp;</td>")
                            Next
                            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                            blnGroup2Printed = True
                        End If
                        ' -------------------------------------------------------------------------

                        ' ---- Print Group Header 3 -----------------------------------------------
                        If Trim(strGroupName3) <> "" And Not blnGroup3Printed Then
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 2, "class='yellow'", "") & ">")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver " & IIf(intReportLevel < 2, "BorderTopSilver", "BorderTop") & " " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='" & IIf(intReportLevel < 2, "BorderTopSilver", "BorderTop") & " " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' colspan='3' align='left' valign='top' class='BorderRight " & IIf(intReportLevel < 2, "BorderTopSilver", "BorderTop") & " " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>" & Trim(dtTemp.Rows(i).Item("GroupName3")) & "&nbsp;</td>")
                            For k = 1 To 14
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(k = 14, "BorderRightSilver", "BorderRight") & " " & IIf(intReportLevel < 2, "BorderTopSilver", "BorderTop") & " " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;</td>")
                            Next
                            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                            blnGroup3Printed = True
                        End If
                        ' -------------------------------------------------------------------------

                        ' ---- Get Values into Variables ------------------------------------------
                        ' Order
                        dblOrderQ = dtTemp.Rows(i).Item("OrderQty") : dblOrder = dblOrderQ * dtTemp.Rows(i).Item("OrderPrice")

                        'Shipped
                        dblShippedQ = dtTemp.Rows(i).Item("ShippedQty") : dblShipped = dtTemp.Rows(i).Item("ShippedValue")

                        ' Cancelled / Balance
                        dblCancelledQ = 0 : dblBalanceQ = 0
                        iTemp = i : iRowSpan = 0
                        dblShippedQTemp = 0 : dblShippedTemp = 0

                        If (strPOItemHdrID <> dtTemp.Rows(i).Item("POItemHdrID")) Then
                            strPOItemHdrIDTemp = dtTemp.Rows(i).Item("POItemHdrID")

                            ' Calculate total Shipped Qty and Value for single POItemHdrId that is shipped in multiple invoices on multiple dates
                            While (iTemp < dtTemp.Rows.Count AndAlso strPOItemHdrIDTemp = dtTemp.Rows(iTemp).Item("POItemHdrID"))
                                dblShippedQTemp += dtTemp.Rows(iTemp).Item("ShippedQty")
                                dblShippedTemp += dtTemp.Rows(iTemp).Item("ShippedValue")

                                iRowSpan += 1
                                iTemp += 1
                            End While
                        End If

                        If (strPOItemHdrID <> dtTemp.Rows(i).Item("POItemHdrID")) Then
                            If dtTemp.Rows(i).Item("POStatus") >= 50 And dtTemp.Rows(i).Item("POStatus") < 70 And dblOrderQ > dblShippedQTemp Then

                                dblCancelledQ = dblOrderQ - dtTemp.Rows(i).Item("TotalShipped")
                                If dblCancelledQ < 0 Then dblCancelledQ = 0
                            Else
                                dblBalanceQ = dblOrderQ - dtTemp.Rows(i).Item("TotalShipped")
                                If dblBalanceQ < 0 Then dblBalanceQ = 0
                            End If
                            dblCancelled = dblCancelledQ * dtTemp.Rows(i).Item("OrderPrice")
                            dblBalance = dblBalanceQ * dtTemp.Rows(i).Item("OrderPrice")

                            ' Total Business
                            dblBusiness = dblShippedTemp + dblBalance

                            If dtTemp.Rows(i).Item("ValueDiv") > 0 Then
                                dblOrder *= dtTemp.Rows(i).Item("ValueDiv")
                                dblShipped *= dtTemp.Rows(i).Item("ValueDiv")
                                dblCancelled *= dtTemp.Rows(i).Item("ValueDiv")
                                dblBalance *= dtTemp.Rows(i).Item("ValueDiv")
                                dblBusiness *= dtTemp.Rows(i).Item("ValueDiv")
                                dblShippedTemp *= dtTemp.Rows(i).Item("ValueDiv")
                            End If

                            ' ---- Total , SubTotal Calculations ---------------------
                            dblT3OrderQ += dblOrderQ : dblT3ShippedQ += dblShippedQTemp : dblT3CancelledQ += dblCancelledQ : dblT3BalanceQ += dblBalanceQ
                            dblT3Order += dblOrder : dblT3Shipped += dblShippedTemp : dblT3Cancelled += dblCancelled
                            dblT3Balance += dblBalance : dblT3Business += dblBusiness

                            dblT2OrderQ += dblOrderQ : dblT2ShippedQ += dblShippedQTemp : dblT2CancelledQ += dblCancelledQ : dblT2BalanceQ += dblBalanceQ
                            dblT2Order += dblOrder : dblT2Shipped += dblShippedTemp : dblT2Cancelled += dblCancelled
                            dblT2Balance += dblBalance : dblT2Business += dblBusiness

                            dblT1OrderQ += dblOrderQ : dblT1ShippedQ += dblShippedQTemp : dblT1CancelledQ += dblCancelledQ : dblT1BalanceQ += dblBalanceQ
                            dblT1Order += dblOrder : dblT1Shipped += dblShippedTemp : dblT1Cancelled += dblCancelled
                            dblT1Balance += dblBalance : dblT1Business += dblBusiness

                            dblGOrderQ += dblOrderQ : dblGShippedQ += dblShippedQTemp : dblGCancelledQ += dblCancelledQ : dblGBalanceQ += dblBalanceQ
                            dblGOrder += dblOrder : dblGShipped += dblShippedTemp : dblGCancelled += dblCancelled
                            dblGBalance += dblBalance : dblGBusiness += dblBusiness
                            ' --------------------------------------------------------
                        End If

                        ' -------------------------------------------------------------------------

                        ' ---- Print Details ------------------------------------------------------
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver " & IIf(strPOID = dtTemp.Rows(i).Item("POID"), "", "BorderTop ") & " questext2'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='" & IIf(strPOID = dtTemp.Rows(i).Item("POID"), "", "BorderTop ") & " questext2'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='" & IIf(strPOID = dtTemp.Rows(i).Item("POID"), "", "BorderTop ") & " questext2'>&nbsp;&nbsp;&nbsp;</td>")

                        ' -------- PO Ref
                        strAnchor = ""
                        If MISReportFx.OpenMode <= 5 Then
                            strAnchor = "<A class='questions' href='javascript:CallForm(" _
                                & Chr(34) & "BPO" & Chr(34) & ", " _
                                & Chr(34) & dtTemp.Rows(i).Item("POID") & Chr(34) & ", " _
                                & Chr(34) & Chr(34) & ", " _
                                & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ")'>"
                        End If

                        strValue = ""
                        If strPOID <> dtTemp.Rows(i).Item("POID") Then
                            strValue = Trim(dtTemp.Rows(i).Item("BuyerPONo"))
                            If Trim(strValue) = "" Then strValue = Trim(dtTemp.Rows(i).Item("IIPONo"))
                            If Trim(strValue) = "" Then strValue = MISReportFx.FrontObject.removeZeros(dtTemp.Rows(i).Item("POID"), 3)
                            strValue = strAnchor & strValue
                        End If
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='20%' align='left' valign='top' class='" & IIf(strPOID = dtTemp.Rows(i).Item("POID"), "", "BorderTop ") & "BorderRight questext2'>" & strValue & "</a>&nbsp;</td>")

                        ' -------- Item Ref
                        strValue = ""

                        If Trim(dtTemp.Rows(i).Item("CustomerItemRef")) <> "" Then
                            strValue &= Trim(dtTemp.Rows(i).Item("CustomerItemRef"))
                        ElseIf Trim(dtTemp.Rows(i).Item("CustomerItemRef2")) <> "" Then
                            strValue &= Trim(dtTemp.Rows(i).Item("CustomerItemRef"))
                        ElseIf Trim(dtTemp.Rows(i).Item("ItemNo")) <> "" Then
                            If MISReportFx.CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                                strValue &= Trim(dtTemp.Rows(i).Item("ItemNo"))
                            Else
                                strValue &= MISReportFx.FrontObject.removeZeros(dtTemp.Rows(i).Item("ItemNo"), 2)
                            End If
                        Else
                            strValue &= Trim(dtTemp.Rows(i).Item("ItemSet"))
                        End If
                        If blnShowItemDescr Then
                            If Trim(dtTemp.Rows(i).Item("CustomerItemDescr")) <> "" Then
                                strValue &= " (" & Trim(dtTemp.Rows(i).Item("CustomerItemDescr")) & ") "
                            End If
                        End If
                        If Trim(dtTemp.Rows(i).Item("ItemBriefDescr")) <> "" Then strValue &= " [" & Trim(dtTemp.Rows(i).Item("ItemBriefDescr")) & "]"
                        If Trim(dtTemp.Rows(i).Item("ColorDescr")) <> "" Then strValue &= " (" & Trim(dtTemp.Rows(i).Item("ColorDescr")) & ")"

                        strAnchor = ""
                        If MISReportFx.OpenMode <= 5 Then
                            strAnchor = "<a class='questions' href='javascript:CallForm(" _
                             & Chr(34) & "POI" & Chr(34) & ", " _
                             & Chr(34) & dtTemp.Rows(i).Item("POItemHdrID") & Chr(34) & ", " _
                             & Chr(34) & dtTemp.Rows(i).Item("POID") & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ")'>"
                        End If
                        If (strPOItemHdrID <> dtTemp.Rows(i).Item("POItemHdrID")) Then
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='14%' align='left' rowspan=" & iRowSpan & " valign='top' class='BorderTop BorderRight questext2'>" & strAnchor & Trim(strValue) & "</a>&nbsp;</td>")
                        End If
                        ' -------- Order
                        ' Order Qty
                        strValue = "<td nowrap width='4%' rowspan=" & iRowSpan & " align='right' valign='top' class='BorderTop BorderRight questext2'>" & strAnchor & ""
                        strValue &= IIf(dblOrderQ > 0, Format(dblOrderQ, "##,##0;(##,###)"), "&nbsp;")
                        strValue &= "</a></td>"
                        If (strPOItemHdrID <> dtTemp.Rows(i).Item("POItemHdrID")) Then MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

                        ' Order Price
                        strValue = "<td nowrap width='4%' rowspan=" & iRowSpan & " align='right' valign='top' class='BorderTop BorderRight questext2'>&nbsp;" & strAnchor & ""

                        If Trim(dtTemp.Rows(i).Item("CurrSymbol")) <> "" And dtTemp.Rows(i).Item("OrderPrice") > 0 Then strValue &= Trim(dtTemp.Rows(i).Item("CurrSymbol")) & " "
                        If dtTemp.Rows(i).Item("OrderPrice") > 0 Then strValue &= Format(dtTemp.Rows(i).Item("OrderPrice"), "##,##0.00;(##,###.00)")

                        strValue &= "</a></td>"
                        If (strPOItemHdrID <> dtTemp.Rows(i).Item("POItemHdrID")) Then MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

                        ' Order Value
                        strValue = "<td nowrap width='4%' rowspan=" & iRowSpan & " align='right' valign='top' class='BorderTop BorderRight questext2'>" & strAnchor & ""
                        strValue &= IIf(dblOrder > 0, Format(dblOrder, "##,##0.00;(##,###.00)"), "&nbsp;")
                        strValue &= "</a></td>"
                        If (strPOItemHdrID <> dtTemp.Rows(i).Item("POItemHdrID")) Then MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

                        ' Order Booking Date
                        strValue = "<td nowrap width='4%' rowspan=" & iRowSpan & " align='right' valign='top' class='BorderTop BorderRight questext2'>&nbsp;" & strAnchor & "" _
                            & MISReportFx.CommonFxn.DateCheck.DateToString(dtTemp.Rows(i).Item("OrdBookDt"), MISReportFx.DateFormat, True, False) _
                            & "</a></td>"
                        If (strPOItemHdrID <> dtTemp.Rows(i).Item("POItemHdrID")) Then MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

                        ' -------- Shipped
                        ' Shipped Qty
                        strValue = "<td nowrap width='4%' align='right' valign='top' class='BorderTop BorderRight questext2'>" & strAnchor & ""
                        strValue &= IIf(dblShippedQ > 0, Format(dblShippedQ, "##,##0;(##,###)"), "&nbsp;")
                        strValue &= "</a></td>"
                        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

                        ' Shipped Value
                        strValue = "<td nowrap width='4%' align='right' valign='top' class='BorderTop BorderRight questext2'>" & strAnchor & ""
                        strValue &= IIf(dblShipped > 0, Format(dblShipped, "##,##0.00;(##,###.00)"), "&nbsp;")
                        strValue &= "</a></td>"
                        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

                        ' Shipped Date
                        intDelay = 0
                        If Not IsDBNull(dtTemp.Rows(i).Item("ShipTgtDt")) And Not IsDBNull(dtTemp.Rows(i).Item("ShipDt")) Then
                            intDelay = DateDiff(DateInterval.Day, dtTemp.Rows(i).Item("ShipTgtDt"), dtTemp.Rows(i).Item("ShipDt"))
                        End If
                        strValue = "<td nowrap width='4%' align='right' valign='top' class='BorderTop BorderRight questext2'>&nbsp;" & strAnchor & "" _
                            & "<span " & IIf(intDelay > 0, "style='color:Red'", "") & ">" _
                            & MISReportFx.CommonFxn.DateCheck.DateToString(dtTemp.Rows(i).Item("ShipDt"), MISReportFx.DateFormat, True, False) _
                            & "</span></a></td>"
                        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

                        ' -------- Cancelled
                        ' Cancelled Qty
                        strValue = "<td nowrap width='4%' rowspan=" & iRowSpan & " align='right' valign='top' class='BorderTop BorderRight questext2'>" & strAnchor & ""
                        strValue &= IIf(dblCancelledQ > 0, Format(dblCancelledQ, "##,##0;(##,###)"), "&nbsp;")
                        strValue &= "</a></td>"
                        If (strPOItemHdrID <> dtTemp.Rows(i).Item("POItemHdrID")) Then MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

                        ' Cancelled Value
                        strValue = "<td nowrap width='4%' rowspan=" & iRowSpan & " align='right' valign='top' class='BorderTop BorderRight questext2'>" & strAnchor & ""
                        strValue &= IIf(dblCancelled > 0, Format(dblCancelled, "##,##0.00;(##,###.00)"), "&nbsp;")
                        strValue &= "</a></td>"
                        If (strPOItemHdrID <> dtTemp.Rows(i).Item("POItemHdrID")) Then MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

                        ' -------- Balance
                        ' Balance Qty
                        strValue = "<td nowrap width='4%' rowspan=" & iRowSpan & " align='right' valign='top' class='BorderTop BorderRight questext2'>" & strAnchor & ""
                        strValue &= IIf(dblBalanceQ > 0, Format(dblBalanceQ, "##,##0;(##,###)"), "&nbsp;")
                        strValue &= "</a></td>"
                        If (strPOItemHdrID <> dtTemp.Rows(i).Item("POItemHdrID")) Then MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

                        ' Balance Value
                        strValue = "<td nowrap width='4%' rowspan=" & iRowSpan & " align='right' valign='top' class='BorderTop BorderRight questext2'>" & strAnchor & ""
                        strValue &= IIf(dblBalance > 0, Format(dblBalance, "##,##0.00;(##,###.00)"), "&nbsp;")
                        strValue &= "</a></td>"
                        If (strPOItemHdrID <> dtTemp.Rows(i).Item("POItemHdrID")) Then MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

                        ' Shipment Target
                        intDelay = 0
                        If dblBalanceQ > 0 And Not IsDBNull(dtTemp.Rows(i).Item("ShipTgtDt")) Then
                            intDelay = DateDiff(DateInterval.Day, dtTemp.Rows(i).Item("ShipTgtDt"), dtTemp.Rows(i).Item("sysDt"))
                        End If
                        strValue = "<td nowrap width='4%' rowspan=" & iRowSpan & " align='right' valign='top' class='BorderTop BorderRight questext2'>&nbsp;" & strAnchor & "" _
                            & "<span " & IIf(intDelay > 0, "style='color:Red'", "") & ">" _
                            & MISReportFx.CommonFxn.DateCheck.DateToString(dtTemp.Rows(i).Item("ShipTgtDt"), MISReportFx.DateFormat, True, False) _
                            & "</span></a></td>"
                        If (strPOItemHdrID <> dtTemp.Rows(i).Item("POItemHdrID")) Then MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

                        ' -------- Business
                        strValue = "<td nowrap width='4%' rowspan=" & iRowSpan & " align='right' valign='top' class='BorderTop BorderRight questext2'>" & strAnchor & ""
                        strValue &= IIf(dblBusiness > 0, Format(dblBusiness, "##,##0.00;(##,###.00)"), "&nbsp;")
                        strValue &= "</a></td>"
                        If (strPOItemHdrID <> dtTemp.Rows(i).Item("POItemHdrID")) Then MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

                        ' -------- Order Status
                        strValue = "<td width='4%' rowspan=" & iRowSpan & " align='left' valign='top' class='BorderTop BorderRightSilver questext2'>&nbsp;" & strAnchor & ""

                        strValue &= IIf(dtTemp.Rows(i).Item("POStatus") = 65, "Closed", IIf(dtTemp.Rows(i).Item("POStatus") = 50, "Cancelled", IIf(dtTemp.Rows(i).Item("POStatus") = 20, "On-hold", "Open")))

                        strValue &= "</a></td>"
                        If (strPOItemHdrID <> dtTemp.Rows(i).Item("POItemHdrID")) Then MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        ' -------------------------------------------------------------------------
                        strPOID = dtTemp.Rows(i).Item("POID")
                        intT3Count += 1

                        ' --- Skip Same PO Item Header Records ------------------------------------
                        strPOItemHdrID = dtTemp.Rows(i).Item("POItemHdrID")
                        'Dim strShipDt As String
                        'strShipDt = dtTemp.Rows(i).Item("ShipDt")
                        'While i < dtTemp.Rows.Count     ' Skip Same POItemHdrID

                        '    If (strPOItemHdrID <> dtTemp.Rows(i).Item("POItemHdrID") OrElse dblShippedQ <> dtTemp.Rows(i).Item("ShippedQty") OrElse dblShipped <> dtTemp.Rows(i).Item("ShippedValue") OrElse strShipDt <> dtTemp.Rows(i).Item("ShipDt")) Then
                        '        Exit While
                        '    End If

                        i += 1
                        'End While
                        ' -------------------------------------------------------------------------

                    Loop        ' Detail Loop
                    '' ---- Print Group 3 Footer - Totals --------------------------------------
                    If Trim(strGroupName3) <> "" And intT3Count > 1 Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 2, "class='yellow'", "") & ">")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='34%' colspan='2' align='left' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>Sub Total&nbsp;</td>")

                        ' Order
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>" & IIf(dblT3OrderQ > 0, Format(dblT3OrderQ, "##,##0;(##,###)"), "&nbsp;") & "</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>" & IIf(dblT3Order > 0, Format(dblT3Order, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'></td>")

                        ' Shipped
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>" & IIf(dblT3ShippedQ > 0, Format(dblT3ShippedQ, "##,##0;(##,###)"), "&nbsp;") & "</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>" & IIf(dblT3Shipped > 0, Format(dblT3Shipped, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;</td>")

                        ' Cancelled Qty
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>" & IIf(dblT3CancelledQ > 0, Format(dblT3CancelledQ, "##,##0;(##,###)"), "&nbsp;") & "</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>" & IIf(dblT3Cancelled > 0, Format(dblT3Cancelled, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")

                        ' Balance Qty
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>" & IIf(dblT3BalanceQ > 0, Format(dblT3BalanceQ, "##,##0;(##,###)"), "&nbsp;") & "</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>" & IIf(dblT3Balance > 0, Format(dblT3Balance, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;</td>")

                        ' Business
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>" & IIf(dblT3Business > 0, Format(dblT3Business, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")

                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRightSilver " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                    End If
                    intT2Count += 1
                    ' -------------------------------------------------------------------------
                End While       ' Group Loop
                ' ---- Print Group 2 Footer - Totals --------------------------------------
                If Trim(strGroupName2) <> "" And intT2Count > 1 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel > 2, "", "class='yellow'") & ">")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2 Bold'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questext2 Bold'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' colspan='3' align='left' valign='top' class='BorderTop BorderRight questext2 Bold'>Total&nbsp;</td>")

                    ' Order
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>" & IIf(dblT2OrderQ > 0, Format(dblT2OrderQ, "##,##0;(##,###)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>" & IIf(dblT2Order > 0, Format(dblT2Order, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>&nbsp;</td>")

                    ' Shipped
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>" & IIf(dblT2ShippedQ > 0, Format(dblT2ShippedQ, "##,##0;(##,###)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>" & IIf(dblT2Shipped > 0, Format(dblT2Shipped, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>&nbsp;</td>")

                    ' Cancelled Qty
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>" & IIf(dblT2CancelledQ > 0, Format(dblT2CancelledQ, "##,##0;(##,###)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>" & IIf(dblT2Cancelled > 0, Format(dblT2Cancelled, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")

                    ' Balance Qty
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>" & IIf(dblT2BalanceQ > 0, Format(dblT2BalanceQ, "##,##0;(##,###)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>" & IIf(dblT2Balance > 0, Format(dblT2Balance, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>&nbsp;</td>")

                    ' Business
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>" & IIf(dblT2Business > 0, Format(dblT2Business, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRightSilver questext2 Bold'>&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                End If
                intT1Count += 1
                ' -------------------------------------------------------------------------
            Loop       ' Group Loop
            ' ---- Print Group 1 Footer - Totals --------------------------------------
            If Trim(strGroupName1) <> "" And intT1Count > 1 Then
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2 Bold'>&nbsp;&nbsp;&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='38%' colspan='4' align='left' valign='top' class='BorderTop BorderRight questext2 Bold'>Total&nbsp;</td>")

                ' Order
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>" & IIf(dblT1OrderQ > 0, Format(dblT1OrderQ, "##,##0;(##,###)"), "&nbsp;") & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>" & IIf(dblT1Order > 0, Format(dblT1Order, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>&nbsp;</td>")

                ' Shipped
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>" & IIf(dblT1ShippedQ > 0, Format(dblT1ShippedQ, "##,##0;(##,###)"), "&nbsp;") & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>" & IIf(dblT1Shipped > 0, Format(dblT1Shipped, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>&nbsp;</td>")

                ' Cancelled Qty
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>" & IIf(dblT1CancelledQ > 0, Format(dblT1CancelledQ, "##,##0;(##,###)"), "&nbsp;") & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>" & IIf(dblT1Cancelled > 0, Format(dblT1Cancelled, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")

                ' Balance Qty
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>" & IIf(dblT1BalanceQ > 0, Format(dblT1BalanceQ, "##,##0;(##,###)"), "&nbsp;") & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>" & IIf(dblT1Balance > 0, Format(dblT1Balance, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>&nbsp;</td>")

                ' Business
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>" & IIf(dblT1Business > 0, Format(dblT1Business, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")

                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRightSilver questext2 Bold'>&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            End If
            ' -------------------------------------------------------------------------
        End While       ' Group Loop

        ' ---- Print Summary - Grand Totals ---------------------------------------
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='40%' colspan='5' align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>Grand Total&nbsp;</td>")

        ' Order
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRight questext2 Bold'>" & IIf(dblGOrderQ > 0, Format(dblGOrderQ, "##,##0;(##,###)"), "&nbsp;") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRight questext2 Bold'>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRight questext2 Bold'>" & IIf(dblGOrder > 0, Format(dblGOrder, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>&nbsp;</td>")

        ' Shipped
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRight questext2 Bold'>" & IIf(dblGShippedQ > 0, Format(dblGShippedQ, "##,##0;(##,###)"), "&nbsp;") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRight questext2 Bold'>" & IIf(dblGShipped > 0, Format(dblGShipped, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>&nbsp;</td>")

        ' Cancelled Qty
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRight questext2 Bold'>" & IIf(dblGCancelledQ > 0, Format(dblGCancelledQ, "##,##0;(##,###)"), "&nbsp;") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & IIf(dblGCancelled > 0, Format(dblGCancelled, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")

        ' Balance Qty
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRight questext2 Bold'>" & IIf(dblGBalanceQ > 0, Format(dblGBalanceQ, "##,##0;(##,###)"), "&nbsp;") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRight questext2 Bold'>" & IIf(dblGBalance > 0, Format(dblGBalance, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>&nbsp;</td>")

        ' Business
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & IIf(dblGBusiness > 0, Format(dblGBusiness, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")

        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr></table><br /><br /><br />")
        ' -------------------------------------------------------------------------

    End Sub
    Public Sub FormatReportColumn088Detail(ByVal intMode As Integer)
        Dim strValue, strValue2, strColumnHeading As String
        strColumnHeading = "" : strValue = "" : strValue2 = ""
        If Trim(strXCaption(0)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(2))
        strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & " PO No., Item"

        Select Case Val(arrParamString(21))
            Case 11                 ' Open Only
                strValue &= "Open Orders" & IIf(MISReportFx.ViewType < 1, " (Open or On Hold, which are balance to ship)", "")
            Case 50                 ' Cancelled POs only
                strValue &= "Orders Cancelled"
            Case 80                 ' Short Shipped
                strValue &= "Short Shipped"
            Case 65                 ' Shipped Only
                strValue &= "Orders actually Shipped"
            Case 75                 ' Shipped Only
                strValue &= "Order Booking "
            Case Else               ' Total Business
                strValue &= "Total Business" & IIf(MISReportFx.ViewType < 1, " (Shipped + Balance to Ship)", "")
        End Select
        strValue2 = GetDateCaption()

        ' -- Print Period -----------------------------------------------
        strValue = "For the shipment period from " & dtDate1.ToString("dd-MMM-yyyy") & " till " & dtDate2.ToString("dd-MMM-yyyy")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td style='background-color:white;' colspan='19' align=left valign='middle' class='Header questions Bold'>&nbsp;" & Trim(strValue) & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        ' ---------------------------------------------------------------

        MISReportFx.PutValue(intMode, "<table id='tblHeader1' class='tblHeader1' cellspacing='0' cellpadding='2' border='0' width='100%'>")
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td colspan='5' width='40%' align=center valign=middle class='FirstHeaderCell silver BorderLeftSilver BorderTopSilver BorderRightWhite questext2 Bold'>")
        MISReportFx.PutValue(intMode, "<big>" & strValue & "</big></td>")
        MISReportFx.PutValue(intMode, "<td width='16%' colspan='4' align=center valign=middle class='Header silver BorderTopSilver BorderRightWhite questext2 Bold'>Order</td>")
        MISReportFx.PutValue(intMode, "<td width='12%' colspan='3' align=center valign=middle class='Header silver BorderTopSilver BorderRightWhite questext2 Bold'>Shipped</td>")
        MISReportFx.PutValue(intMode, "<td width='8%' colspan='2' align=center valign=middle class='Header silver BorderTopSilver BorderRightWhite questext2 Bold'>Cancelled</td>")
        MISReportFx.PutValue(intMode, "<td width='12%' colspan='3' align=center valign=middle class='Header silver BorderTopSilver BorderRightWhite questext2 Bold'>Balance</td>")
        MISReportFx.PutValue(intMode, "<td width='4%' rowspan='2' align=center valign=middle class='Header silver BorderTopSilver BorderRightWhite questext2 Bold'>Total<br />Business</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' rowspan='2' align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Status</td>")
        MISReportFx.PutValue(intMode, "</tr>")

        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td colspan='5' width='40%' align=center valign=middle class='Header silver BorderLeftSilver BorderRightWhite questext2 Bold'>")
        MISReportFx.PutValue(intMode, "" & strColumnHeading & "</td>")

        ' Order
        MISReportFx.PutValue(intMode, "<td width='4%' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questext2 Bold'>Qty</td>")
        MISReportFx.PutValue(intMode, "<td width='4%' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questext2 Bold'>Price</td>")
        MISReportFx.PutValue(intMode, "<td width='4%' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questext2 Bold'>Value" & IIf(Trim(strRepCurrSymbol) <> "", " in " & strRepCurrSymbol, "") & "</td>")
        MISReportFx.PutValue(intMode, "<td width='4%' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questext2 Bold'>Date</td>")

        ' Shipped
        MISReportFx.PutValue(intMode, "<td width='4%' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questext2 Bold'>Qty</td>")
        MISReportFx.PutValue(intMode, "<td width='4%' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questext2 Bold'>Value" & IIf(Trim(strRepCurrSymbol) <> "", " in " & strRepCurrSymbol, "") & "</td>")
        MISReportFx.PutValue(intMode, "<td width='4%' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questext2 Bold'>Date</td>")

        ' Cancelled
        MISReportFx.PutValue(intMode, "<td width='4%' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questext2 Bold'>Qty</td>")
        MISReportFx.PutValue(intMode, "<td width='4%' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questext2 Bold'>Value" & IIf(Trim(strRepCurrSymbol) <> "", " in " & strRepCurrSymbol, "") & "</td>")

        ' Balance
        MISReportFx.PutValue(intMode, "<td width='4%' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questext2 Bold'>Qty</td>")
        MISReportFx.PutValue(intMode, "<td width='4%' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questext2 Bold'>Value" & IIf(Trim(strRepCurrSymbol) <> "", " in " & strRepCurrSymbol, "") & "</td>")
        MISReportFx.PutValue(intMode, "<td width='4%' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questext2 Bold'>Target</td>")
    End Sub
#End Region

#Region " Format Report - PO Consolidated Summary - 088Sum "
    Private Sub GeneratePOConsolidatedReport(ByVal intMode As Integer)
        Dim i, j, k, intT1Count, intT2Count, intGroup2Count, intGroup3Count As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strDrillAnchor, strAnchor, strGroupString As String

        Dim dblPage, dblVal, dblPOCount, dblItemCount, dblQty, dblForexValue, dblLocalValue As Double
        Dim dblT2POCount, dblT2ItemCount, dblT2Qty, dblT2ForexValue, dblT2LocalValue As Double
        Dim dblT1POCount, dblT1ItemCount, dblT1Qty, dblT1ForexValue, dblT1LocalValue As Double
        Dim dblGPOCount, dblGItemCount, dblGQty, dblGForexValue, dblGLocalValue As Double
        Dim blnGroup1Printed, blnGroup2Printed As Boolean

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 Then Exit Sub
        ' -------------------------------------------------------------------------

        FormatPOConsolidatedReport(intMode)

        ' ---- Compute Totals -----------------------------------------------------
        dblGPOCount = 0 : dblGItemCount = 0 : dblGQty = 0 : dblGForexValue = 0 : dblGLocalValue = 0
        dblGPOCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(POCount)", "1=1")
        dblGItemCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(ItemCount)", "1=1")
        dblGQty = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(POQty)", "1=1")
        If MISReportFx.ViewType < 1 Then
            dblGForexValue = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(POValueInForex)", "1=1")
            dblGLocalValue = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(POValueInLocal)", "1=1")
        End If
        ' -------------------------------------------------------------------------

        i = 0 : j = 0
        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : blnGroup1Printed = False
            intT1Count = 0 : dblT1POCount = 0 : dblT1ItemCount = 0 : dblT1Qty = 0 : dblT1ForexValue = 0 : dblT1LocalValue = 0
            intGroup2Count = dtTemp.Select("GroupID1 = '" & strGroupID1 & "' ").Length

            ' ---- Compute Totals -----------------------------------------------------
            dblT1POCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(POCount)", "GroupID1 = '" & strGroupID1 & "'")
            dblT1ItemCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(ItemCount)", "GroupID1 = '" & strGroupID1 & "'")
            dblT1Qty = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(POQty)", "GroupID1 = '" & strGroupID1 & "'")
            If MISReportFx.ViewType < 1 Then
                dblT1ForexValue = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(POValueInForex)", "GroupID1 = '" & strGroupID1 & "'")
                dblT1LocalValue = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(POValueInLocal)", "GroupID1 = '" & strGroupID1 & "'")
            End If
            ' -------------------------------------------------------------------------

            Do While i < dtTemp.Rows.Count             ' Group 2 Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit Do
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : blnGroup2Printed = False
                intT2Count = 0 : dblT2POCount = 0 : dblT2ItemCount = 0 : dblT2Qty = 0 : dblT2ForexValue = 0 : dblT2LocalValue = 0

                ' ---- Compute Totals -----------------------------------------------------
                dblT2POCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(POCount)", "GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ")
                dblT2ItemCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(ItemCount)", "GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ")
                dblT2Qty = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(POQty)", "GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ")
                If MISReportFx.ViewType < 1 Then
                    dblT2ForexValue = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(POValueInForex)", "GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ")
                    dblT2LocalValue = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(POValueInLocal)", "GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ")
                End If
                intGroup3Count = dtTemp.Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ").Length
                ' -------------------------------------------------------------------------

                While i < dtTemp.Rows.Count     ' Detail Loop
                    If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Then Exit While
                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))

                    ' ---- Get Values into Variables ------------------------------------------
                    dblPOCount = Val(dtTemp.Rows(i).Item("POCount"))
                    dblItemCount = Val(dtTemp.Rows(i).Item("ItemCount"))
                    dblQty = Val(dtTemp.Rows(i).Item("POQty"))
                    dblForexValue = Val(dtTemp.Rows(i).Item("POValueInForex"))
                    dblLocalValue = Val(dtTemp.Rows(i).Item("POValueInLocal"))

                    '' dblT2POCount += dblPOCount : dblT2ItemCount += dblItemCount : dblT2Qty += dblQty : dblT2ForexValue += dblForexValue : dblT2LocalValue += dblLocalValue
                    '' dblT1POCount += dblPOCount : dblT1ItemCount += dblItemCount : dblT1Qty += dblQty : dblT1ForexValue += dblForexValue : dblT1LocalValue += dblLocalValue
                    '' dblGPOCount += dblPOCount : dblGItemCount += dblItemCount : dblGQty += dblQty : dblGForexValue += dblForexValue : dblGLocalValue += dblLocalValue
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 1 -----------------------------------------------
                    If Trim(strGroupID1) <> "" And Not blnGroup1Printed Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver questext2 Bold'>" & Trim(strGroupName1) & "</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' colspan='" & (IIf(bShowPage, 2, 1) * IIf(MISReportFx.ViewType < 1, 5, 3)) & "' class='BorderRightSilver BorderTopSilver questext2 Bold'>&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        blnGroup1Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 2 -----------------------------------------------
                    If Trim(strGroupID2) <> "" And Not blnGroup2Printed And intGroup3Count > 1 Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' align='left' valign='top' class='BorderRight " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>" & Trim(strGroupName2) & "</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' colspan='" & (IIf(bShowPage, 2, 1) * IIf(MISReportFx.ViewType < 1, 5, 3)) & "' class='BorderRightSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        blnGroup2Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Details ------------------------------------------------------
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3)
                    strDrillAnchor = GetAnchorString088Detail(strGroupString, intReportLevel > 2)

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    If intGroup3Count > 1 Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questext2'>" & strDrillAnchor & IIf(Trim(dtTemp.Rows(i).Item("GroupName3")) = "", Trim(dtTemp.Rows(i).Item("GroupName2")), Trim(dtTemp.Rows(i).Item("GroupName3"))) & "</a>&nbsp;</td>")
                    Else
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='38%' align='left' valign='top' class='" & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strDrillAnchor _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName2"))) _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "" Or Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", " - ") _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName3"))) _
                            & "</a>&nbsp;</td>")
                    End If

                    strAnchor = GetAnchorString088Detail(strGroupString)

                    dblVal = IIf(intGroup3Count > 1, dblT2POCount, IIf(intGroup2Count > 1, dblT1POCount, dblGPOCount))
                    dblPage = 0 : If dblVal > 0 Then dblPage = (dblPOCount * 100) / dblVal
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strAnchor & IIf(dblPOCount > 0, Format(dblPOCount, "##,##0;(##,##0)"), "&nbsp;") & "</a></td>")
                    If bShowPage Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strAnchor & IIf(dblPage > 0, Format(dblPage, "##,##0;(##,##0)") & "%", "&nbsp;") & "</a></td>")

                    dblVal = IIf(intGroup3Count > 1, dblT2ItemCount, IIf(intGroup2Count > 1, dblT1ItemCount, dblGItemCount))
                    dblPage = 0 : If dblVal > 0 Then dblPage = (dblItemCount * 100) / dblVal
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strAnchor & IIf(dblItemCount > 0, Format(dblItemCount, "##,##0;(##,##0)"), "&nbsp;") & "</a></td>")
                    If bShowPage Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strAnchor & IIf(dblPage > 0, Format(dblPage, "##,##0;(##,##0)") & "%", "&nbsp;") & "</a></td>")

                    dblVal = IIf(intGroup3Count > 1, dblT2Qty, IIf(intGroup2Count > 1, dblT1Qty, dblGQty))
                    dblPage = 0 : If dblVal > 0 Then dblPage = (dblQty * 100) / dblVal
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='8%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " " & IIf(MISReportFx.ViewType < 1 Or bShowPage, "BorderRight", "BorderRightSilver") & " questext2'>" & strDrillAnchor & IIf(dblQty > 0, Format(dblQty, "##,##0;(##,##0)"), "&nbsp;") & "</a></td>")
                    If bShowPage Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " " & IIf(MISReportFx.ViewType < 1, "BorderRight", "BorderRightSilver") & " questext2'>" & strAnchor & IIf(dblPage > 0, Format(dblPage, "##,##0;(##,##0)") & "%", "&nbsp;") & "</a></td>")

                    If MISReportFx.ViewType < 1 Then
                        dblVal = IIf(intGroup3Count > 1, dblT2ForexValue, IIf(intGroup2Count > 1, dblT1ForexValue, dblGForexValue))
                        dblPage = 0 : If dblVal > 0 Then dblPage = (dblForexValue * 100) / dblVal
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strDrillAnchor & IIf(dblForexValue > 0, Format(dblForexValue, "##,##0.00;(##,##0.00)"), "&nbsp;") & "</a></td>")
                        If bShowPage Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strAnchor & IIf(dblPage > 0, Format(dblPage, "##,##0;(##,##0)") & "%", "&nbsp;") & "</a></td>")

                        dblVal = IIf(intGroup3Count > 1, dblT2LocalValue, IIf(intGroup2Count > 1, dblT1LocalValue, dblGLocalValue))
                        dblPage = 0 : If dblVal > 0 Then dblPage = (dblLocalValue * 100) / dblVal
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " " & IIf(bShowPage, "BorderRight", "BorderRightSilver") & " questext2'>" & strDrillAnchor & IIf(dblLocalValue <> 0, Format(dblLocalValue, "##,##0.00;(##,##0.00)"), "&nbsp;") & "</a></td>")
                        If bShowPage Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRightSilver questext2'>" & strAnchor & IIf(dblPage > 0, Format(dblPage, "##,##0;(##,##0)") & "%", "&nbsp;") & "</a></td>")
                    End If
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                    ' -------------------------------------------------------------------------
                    i += 1 : intT2Count += 1
                End While       ' Detail Loop

                ' ---- Print Group 2 Footer - Totals --------------------------------------
                If Trim(strGroupName2) <> "" And intT2Count > 1 Then
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2)
                    strDrillAnchor = GetAnchorString088Detail(strGroupString, intReportLevel > 2)

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questext2 Bold'>" & strDrillAnchor & "Sub Total</a>&nbsp;</td>")

                    strAnchor = GetAnchorString088Detail(strGroupString)

                    dblVal = IIf(dblT2POCount < dblT1POCount, dblT1POCount, dblGPOCount)
                    dblPage = 0 : If dblVal > 0 Then dblPage = (dblT2POCount * 100) / dblVal
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT2POCount > 0, Format(dblT2POCount, "##,##0;(##,##0)"), "&nbsp;") & "</a></td>")
                    If bShowPage Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblPage > 0, Format(dblPage, "##,##0;(##,##0)") & "%", "&nbsp;") & "</a></td>")

                    dblVal = IIf(dblT2ItemCount < dblT1ItemCount, dblT1ItemCount, dblGItemCount)
                    dblPage = 0 : If dblVal > 0 Then dblPage = (dblT2POCount * 100) / dblVal
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT2ItemCount > 0, Format(dblT2ItemCount, "##,##0;(##,##0)"), "&nbsp;") & "</a></td>")
                    If bShowPage Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblPage > 0, Format(dblPage, "##,##0;(##,##0)") & "%", "&nbsp;") & "</a></td>")

                    dblVal = IIf(dblT2Qty < dblT1Qty, dblT1Qty, dblGQty)
                    dblPage = 0 : If dblVal > 0 Then dblPage = (dblT2Qty * 100) / dblVal
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='8%' nowrap align=right valign='top' class='BorderTop " & IIf(MISReportFx.ViewType < 1 Or bShowPage, "BorderRight", "BorderRightSilver") & " questext2 Bold'>" & strAnchor & IIf(dblT2Qty > 0, Format(dblT2Qty, "##,##0;(##,##0)"), "&nbsp;") & "</a></td>")
                    If bShowPage Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap align=right valign='top' class='BorderTop " & IIf(MISReportFx.ViewType < 1, "BorderRight", "BorderRightSilver") & " questext2 Bold'>" & strAnchor & IIf(dblPage > 0, Format(dblPage, "##,##0;(##,##0)") & "%", "&nbsp;") & "</a></td>")

                    If MISReportFx.ViewType < 1 Then
                        dblVal = IIf(dblT2ForexValue < dblT1ForexValue, dblT1ForexValue, dblGForexValue)
                        dblPage = 0 : If dblVal > 0 Then dblPage = (dblT2ForexValue * 100) / dblVal
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strDrillAnchor & IIf(dblT2ForexValue > 0, Format(dblT2ForexValue, "##,##0.00;(##,##0.00)"), "&nbsp;") & "</a></td>")
                        If bShowPage Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblPage > 0, Format(dblPage, "##,##0;(##,##0)") & "%", "&nbsp;") & "</a></td>")

                        dblVal = IIf(dblT2LocalValue < dblT1LocalValue, dblT1LocalValue, dblGLocalValue)
                        dblPage = 0 : If dblVal > 0 Then dblPage = (dblT2LocalValue * 100) / dblVal
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop " & IIf(bShowPage, "BorderRight", "BorderRightSilver") & " questext2 Bold'>" & strDrillAnchor & IIf(dblT2LocalValue <> 0, Format(dblT2LocalValue, "##,##0.00;(##,##0.00)"), "&nbsp;") & "</a></td>")
                        If bShowPage Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap align=right valign='top' class='BorderTop BorderRightSilver questext2 Bold'>" & strAnchor & IIf(dblPage > 0, Format(dblPage, "##,##0;(##,##0)") & "%", "&nbsp;") & "</a></td>")
                    End If
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                End If
                intT1Count += 1
                ' -------------------------------------------------------------------------
            Loop       ' Group Loop
            ' ---- Print Group 1 Footer - Totals --------------------------------------
            If Trim(strGroupName1) <> "" And intT1Count > 1 Then
                strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1)
                strDrillAnchor = GetAnchorString088Detail(strGroupString, intReportLevel > 2)

                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='38%' align='left' valign='top' class='BorderTop BorderRight questext2 Bold'>" & strDrillAnchor & "Total</a>&nbsp;</td>")

                strAnchor = GetAnchorString088Detail(strGroupString)

                dblPage = 0 : If dblGPOCount > 0 Then dblPage = (dblT1POCount * 100) / dblGPOCount
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT1POCount > 0, Format(dblT1POCount, "##,##0;(##,##0)"), "&nbsp;") & "</a></td>")
                If bShowPage Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblPage > 0, Format(dblPage, "##,##0;(##,##0)") & "%", "&nbsp;") & "</a></td>")

                dblPage = 0 : If dblGItemCount > 0 Then dblPage = (dblT1ItemCount * 100) / dblGItemCount
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT1ItemCount > 0, Format(dblT1ItemCount, "##,##0;(##,##0)"), "&nbsp;") & "</a></td>")
                If bShowPage Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblPage > 0, Format(dblPage, "##,##0;(##,##0)") & "%", "&nbsp;") & "</a></td>")

                dblPage = 0 : If dblGQty > 0 Then dblPage = (dblT1Qty * 100) / dblGQty
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='8%' nowrap align=right valign='top' class='BorderTop " & IIf(MISReportFx.ViewType < 1 Or bShowPage, "BorderRight", "BorderRightSilver") & " questext2 Bold'>" & strAnchor & IIf(dblT1Qty > 0, Format(dblT1Qty, "##,##0;(##,##0)"), "&nbsp;") & "<a/></td>")
                If bShowPage Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap align=right valign='top' class='BorderTop " & IIf(MISReportFx.ViewType < 1, "BorderRight", "BorderRightSilver") & " questext2 Bold'>" & strAnchor & IIf(dblPage > 0, Format(dblPage, "##,##0;(##,##0)") & "%", "&nbsp;") & "</a></td>")

                If MISReportFx.ViewType < 1 Then
                    dblPage = 0 : If dblGForexValue > 0 Then dblPage = (dblT1ForexValue * 100) / dblGForexValue
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strDrillAnchor & IIf(dblT1ForexValue > 0, Format(dblT1ForexValue, "##,##0.00;(##,##0.00)"), "&nbsp;") & "</a></td>")
                    If bShowPage Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap align=right valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblPage > 0, Format(dblPage, "##,##0;(##,##0)") & "%", "&nbsp;") & "</a></td>")

                    dblPage = 0 : If dblGLocalValue > 0 Then dblPage = (dblT1LocalValue * 100) / dblGLocalValue
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop " & IIf(bShowPage, "BorderRight", "BorderRightSilver") & " questext2 Bold'>" & strDrillAnchor & IIf(dblT1LocalValue <> 0, Format(dblT1LocalValue, "##,##0.00;(##,##0.00)"), "&nbsp;") & "</a></td>")
                    If bShowPage Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap align=right valign='top' class='BorderTop BorderRightSilver questext2 Bold'>" & strAnchor & IIf(dblPage > 0, Format(dblPage, "##,##0;(##,##0)") & "%", "&nbsp;") & "</a></td>")
                End If
                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            End If
            ' -------------------------------------------------------------------------
        End While       ' Group Loop

        ' ---- Print Summary - Grand Totals ---------------------------------------
        strDrillAnchor = GetAnchorString088Detail("", intReportLevel > 2)

        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' width='40%' align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & strDrillAnchor & "Grand Total</a>&nbsp;</td>")

        strAnchor = GetAnchorString088Detail("")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & strAnchor & IIf(dblGPOCount > 0, Format(dblGPOCount, "##,##0;(##,##0)"), "&nbsp;") & "</td>")
        If bShowPage Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>&nbsp;</td>")

        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='6%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & strAnchor & IIf(dblGItemCount > 0, Format(dblGItemCount, "##,##0;(##,##0)"), "&nbsp;") & "</a></td>")
        If bShowPage Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>&nbsp;</td>")

        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='8%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver " & IIf(MISReportFx.ViewType < 1 Or bShowPage, "BorderRightWhite", "BorderRightSilver") & " questext2 Bold'>" & strAnchor & IIf(dblGQty > 0, Format(dblGQty, "##,##0;(##,##0)"), "&nbsp;") & "</a></td>")
        If bShowPage Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver " & IIf(MISReportFx.ViewType < 1, "BorderRightWhite", "BorderRightSilver") & " questext2 Bold'>&nbsp;</td>")
        If MISReportFx.ViewType < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & strDrillAnchor & IIf(dblGForexValue > 0, Format(dblGForexValue, "##,##0.00;(##,##0.00)"), "&nbsp;") & "</a></td>")
            If bShowPage Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>&nbsp;</td>")

            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver " & IIf(bShowPage, "BorderRightWhite", "BorderRightSilver") & " questext2 Bold'>" & strDrillAnchor & IIf(dblGLocalValue <> 0, Format(dblGLocalValue, "##,##0.00;(##,##0.00)"), "&nbsp;") & "</a></td>")
            If bShowPage Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>&nbsp;</td>")
        End If
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr></table><br /><br /><br />")
        ' -------------------------------------------------------------------------

    End Sub
    Public Sub FormatPOConsolidatedReport(ByVal intMode As Integer)
        Dim strValue, strValue2, strColumnHeading As String
        strColumnHeading = "" : strValue = "" : strValue2 = ""
        If Trim(strXCaption(0)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(2))

        Select Case Val(arrParamString(21))
            Case 11                 ' Open Only
                strValue &= "Open Orders" & IIf(MISReportFx.ViewType < 1, " (Open or On Hold, which are balance to ship)", "")
            Case 50                 ' Cancelled POs only
                strValue &= "Orders Cancelled"
            Case 80                 ' Short Shipped
                strValue &= "Short Shipped"
            Case 65                 ' Shipped Only
                strValue &= "Orders actually Shipped"
            Case 75
                strValue &= "Order Booking "
            Case Else               ' Total Business
                strValue &= "Total Business" & IIf(MISReportFx.ViewType < 1, " (Shipped + Balance to Ship)", "")
        End Select
        strValue2 = GetDateCaption()

        MISReportFx.PutValue(intMode, "<table id='tblHeader1' class='tblHeader1' cellspacing='0' cellpadding='2' border='0' width='100%'>")
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td colspan='3' width='50%' align=center valign=middle class='FirstHeaderCell silver BorderLeftSilver BorderTopSilver BorderRightWhite questext2 Bold'>")
        MISReportFx.PutValue(intMode, "<big>" & strValue & "</big></td>")
        MISReportFx.PutValue(intMode, "<td width='8%' rowspan='2' colspan='" & IIf(bShowPage, "2", "1") & "' align=center valign=middle class='Header silver BorderTopSilver BorderRightWhite questext2 Bold'>No. of<br />Purchase Orders</td>")
        MISReportFx.PutValue(intMode, "<td width='8%' rowspan='2' colspan='" & IIf(bShowPage, "2", "1") & "' align=center valign=middle class='Header silver BorderTopSilver BorderRightWhite questext2 Bold'>No. of<br />Items</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' rowspan='2' colspan='" & IIf(bShowPage, "2", "1") & "' align=center valign=middle class='Header silver BorderTopSilver " & IIf(MISReportFx.ViewType < 1, "BorderRightWhite", "BorderRightSilver") & " questext2 Bold'>Quantities</td>")
        If MISReportFx.ViewType < 1 Then MISReportFx.PutValue(intMode, "<td width='24%' colspan='" & IIf(bShowPage, "4", "2") & "' align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Value in " & strColumnCaptionForValue & "</td>")
        MISReportFx.PutValue(intMode, "</tr>")

        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td colspan='3' width='50%' align=center valign=middle class='Header silver BorderLeftSilver BorderRightWhite questext2 Bold'>")
        MISReportFx.PutValue(intMode, "" & strColumnHeading & "</td>")
        If MISReportFx.ViewType < 1 Then
            MISReportFx.PutValue(intMode, "<td width='12%' colspan='" & IIf(bShowPage, "2", "1") & "' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questext2 Bold'>")
            MISReportFx.PutValue(intMode, "in " & Trim(MISReportFx.CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name)) & "</td>")
            MISReportFx.PutValue(intMode, "<td width='12%' colspan='" & IIf(bShowPage, "2", "1") & "' align=center valign=middle class='Header silver BorderTopWhite BorderRightSilver questext2 Bold'>")
            MISReportFx.PutValue(intMode, "in " & Trim(MISReportFx.CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name)) & "</td>")
        End If
        MISReportFx.PutValue(intMode, "</tr>")
    End Sub

    Public Function GeneratePOConsolidatedQuery(Optional ByVal ShipmentBreakUp As Boolean = False) As String
        Dim strQuery, strView, strWhere, strPOMIS2View, strValue2 As String
        Dim iPrecision As Integer
        strWhere = "" : strColumnCaptionForValue = "" : strPOMIS2View = ""

        ' -- Precision -----------------------------------------------------
        iPrecision = Val(arrParamString(29))
        Select Case iPrecision
            Case 1000
                strColumnCaptionForValue &= "Thousands"
            Case 100000
                strColumnCaptionForValue &= "Lacs"
            Case 1000000
                strColumnCaptionForValue &= "Millions"
            Case 10000000
                strColumnCaptionForValue &= "Crores"
            Case 1000000000
                strColumnCaptionForValue &= "Billions"
            Case Else
                iPrecision = 1
        End Select
        ' ------------------------------------------------------------------

        ' -- Special Date Filter -------------------------------------------
        If (ShipmentBreakUp) Then
            ' (2) ==> Order Booling Date - CustomerPODate,
            ' (11) ==> Shipment Target - Delivery Date ,
            ' (4) ==> Shipped Date - Invoice Date (Goods Receiving Date)
            strPOMIS2View = MISReportFx.GetPOMISView(Val(arrParamString(21)), 2, 11, 4, True, arrParamString(2), arrParamString(3))
            strJoinON &= " Inner Join (" & strPOMIS2View & ") POMIS2 on POMIS2.POItemHdrID = POMIS.POItemHdrID "
        End If

        ' -- Currency Conversion -------------------------------------------
        strJoinON &= " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'') " & _
            " 	And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
            " 			Where gdCurr1.GenRowID = gdCurr.GenRowID " & _
            "               And gdCurr.ConvUS > 0 AND gdCurr.ConvINR > 0 And gdCurr1.ConvDate <= POMIS.Dt " & _
            "           Order by ConvDate Desc) "
        ' ------------------------------------------------------------------

        ' -- Date Field ----------------------------------------------------
        strValue2 = ""
        If Val(arrParamString(24)) = 2 Then             ' Sampling Period
            strWhere &= " And POItemHdr.ItemID " & _
                "   in ( Select SR.ItemID From SampleRqstHdr SR " & _
                "           Where SR.ItemID = POItemHdr.ItemID And SR.CustomerID = POHdr.CustomerID " & _
                "               And SR.VendorID = POHdr.VendorID And ISNULL(SR.CustDeptID,'NULL') = ISNULL(POHdr.DeptID,'NULL') " & _
                "               And SR.RqstDt >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                "                       And DateAdd(d, -1, SR.RqstDt) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " " & _
                "       ) "
        ElseIf Val(arrParamString(24)) = 1 Then         ' Order Booking - Receipt Period
            'strValue2 = "POMIS.OrdBookDt"
            strValue2 = IIf(Trim(strPOMIS2View) <> "", "POMIS2.OrdBookDt", "POMIS.OrdBookDt")
        ElseIf Val(arrParamString(24)) = 8 Then         ' Confirm Delivery Date
            strValue2 = "POItemHdr.ConfirmDelDt"
        ElseIf Val(arrParamString(24)) = 9 Then         ' Latest
            strValue2 = "ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)"
        ElseIf Val(arrParamString(24)) = 3 Then
            strValue2 = "POItemHdr.ExFactory"
        Else                                            ' Shippment - Target / Actual
            'strValue2 = "POMIS.Dt"
            strValue2 = IIf(Trim(strPOMIS2View) <> "", "POMIS2.Dt", "POMIS.Dt")
        End If
        If Trim(strValue2) <> "" Then
            strWhere &= " And " & strValue2 & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                " And DateAdd(d, -1, " & strValue2 & " ) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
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
            Case 75                 ' Shipped Only
                strWhere &= " And POMIS.Status in (0,20,50,65)"
            Case Else               ' Total Business
                strWhere &= " And POMIS.Status in (0,65) "
        End Select
        ' ------------------------------------------------------------------

        ' -- PO Types ------------------------------------------------------
        If Val(arrParamString(22)) > 0 Then
            If Val(arrParamString(22)) = 1 Then
                strWhere &= " And Convert(int, POHdr.POType) <= 1 "
            Else
                strWhere &= " And Convert(int, POHdr.POType) = " & Val(arrParamString(22)) & " "
            End If
        End If
        strWhere &= " And Convert(int, POHdr.POType) < 50 "
        If Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then
            strWhere &= " And Convert(int, POHdr.POType) in (" & Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) & ") "
        End If
        ' ------------------------------------------------------------------

        ' =================== Build View ==========================================================================
        ' -- Build Qty or Values View --------------------------------------
        strView = " Select " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
            "   " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            "   " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
            "   " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
            "   " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
            "   " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, " & _
            "   ISNULL(" & IIf(Trim(strPOMIS2View) <> "", "POMIS2.Qty", "POMIS.Qty") & ",0) As POQty, " & _
            "   ((ISNULL(" & IIf(Trim(strPOMIS2View) <> "", "POMIS2.Value", "POMIS.Value") & ",0) * ISNULL(gdCurr.ConvUS,1) )  / Convert(float," & Format(iPrecision, "0") & ") ) As POValueInForex, " & _
            "   ((ISNULL(" & IIf(Trim(strPOMIS2View) <> "", "POMIS2.Value", "POMIS.Value") & ",0) * ISNULL(gdCurr.ConvINR,1) )  / Convert(float," & Format(iPrecision, "0") & ") ) As POValueInLocal, "

        '" POItemHdr.POID, ISNULL(POItemHdr.ItemID,'') As ItemID "
        ' Item Count is based on Rules & Policy
        strView &= " POItemHdr.POID, " & IIf(Val(MISReportFx.CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~67")) > 0, "ISNULL(POItemHdr.pRowID,'')", "POItemHdr.ItemID") & " As ItemID " & _
            " From POMISSummary2 POMIS " & _
            " Inner Join POHdr on POHdr.pRowID = POMIS.POID " & _
            " Inner Join POItemHdr on POItemHdr.pRowID = POMIS.POItemHdrID " & _
            " " & strJoinON & " " & _
            " Where 1=1 " & strWhere & " " & strAddOnWhere & " "
        ' ------------------------------------------------------------------
        ' =========================================================================================================

        ' =================== Build Main Queries ==================================================================
        strQuery = " Select tbl.GroupID1, tbl.GroupName1, tbl.GroupID2, tbl.GroupName2, tbl.GroupID3, tbl.GroupName3, " & _
            "   COUNT(DISTINCT tbl.POID) As POCount, COUNT(DISTINCT ISNULL(tbl.ItemID,'')) As ItemCount, " & _
            "   SUM(tbl.POQty) As POQty, SUM(tbl.POValueInForex) As POValueInForex, SUM(tbl.POValueInLocal) As POValueInLocal " & _
            " From ( " & strView & " ) tbl " & _
            " Group by tbl.GroupID1, tbl.GroupName1, tbl.GroupID2, tbl.GroupName2, tbl.GroupID3, tbl.GroupName3 " & _
            " Order By GroupName1, GroupName2, GroupName3 "
        ' =========================================================================================================

        Return strQuery
    End Function
#End Region

#Region " Build Query "
    Public Function GeneratePOPeriodicComparisonQuery(Optional ByVal ShipmentBreakUp As Boolean = False) As String
        Dim strQuery, strView, strPOMIS2View, strYValue, strDateField, strValue2, strWhere, strValue, strValue1, strDateFilterString(), strAmountWiseFilterArry(), _
            strAmountWiseFilter, strViewShipmentCount As String
        Dim intStartDateIndex As Int16

        intStartDateIndex = IIf(MISReportFx.RepID = "MIS089", 1, 2)
        strPOMIS2View = "" : strRepCurrSymbol = "" : strYValue = "" : strDateField = "" : strWhere = "" : strValue = "" : strValue1 = "" : strColumnCaptionForValue = ""
        strViewShipmentCount = ""

        ' -- Special Delay Performance Filter ------------------------------
        If blnPrintDetail Then
            strDateFilterString = arrParamString(58).Split(",")
            If strDateFilterString.Length > 1 Then
                If Val(arrParamString(31)) = 1 Then
                    strValue1 = " ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ConfirmDelDt,POMIS.Dt))"
                ElseIf Val(arrParamString(31)) = 2 Then
                    'For VOGUESERV Customization----------20July15(By DK)
                    strValue1 = " ISNULL(POItemHdr.ETD,POItemHdr.ConfirmDelDt)"
                Else
                    strValue1 = " ISNULL(POItemHdr.ConfirmDelDt,POMIS.Dt)"
                End If
                strValue = "DateDiff(dd, " & strValue1 & ", PoItemHdr.ShipDt)"
                If Val(strDateFilterString(0)) <= 0 And Val(strDateFilterString(1)) <= 0 Then       '' On Time Deliveries
                    strWhere &= " And " & strValue & " <= 0 "
                ElseIf Val(strDateFilterString(0)) > 0 And Val(strDateFilterString(1)) <= 0 Then       '' Past strDateFilterString(0)
                    strWhere &= " And " & strValue & " > " & strDateFilterString(0) & " "
                Else    '' If Val(strDateFilterString(0)) > 0 And Val(strDateFilterString(1)) > 0 Then       '' Days Slab
                    strWhere &= " And " & strValue & " > " & strDateFilterString(0) & " And " & strValue & " <= " & strDateFilterString(1) & " "
                End If
            End If
        End If
        ' ------------------------------------------------------------------

        ' -- Special Date Filter -------------------------------------------
        If (ShipmentBreakUp) Then
            ' (2) ==> Order Booling Date - CustomerPODate,
            ' (11) ==> Shipment Target - Delivery Date ,
            ' (4) ==> Shipped Date - Invoice Date (Goods Receiving Date)
            strPOMIS2View = MISReportFx.GetPOMISView(Val(arrParamString(21)), 2, 11, 4, ShipmentBreakUp, arrParamString(intStartDateIndex), arrParamString(3))
            strJoinON &= " Inner Join (" & strPOMIS2View & ") POMIS2 on POMIS2.POItemHdrID = POMIS.POItemHdrID "
        ElseIf blnPrintDetail Then
            strDateFilterString = arrParamString(59).Split(",")
            If strDateFilterString.Length > 2 Then
                If Val(strDateFilterString(0)) > 0 And Val(strDateFilterString(1)) > 0 And Val(strDateFilterString(2)) > 0 Then
                    strPOMIS2View = MISReportFx.GetPOMISView(Val(arrParamString(21)), Val(strDateFilterString(0)), Val(strDateFilterString(1)), Val(strDateFilterString(2)))
                    strJoinON &= " Inner Join (" & strPOMIS2View & ") POMIS2 on POMIS2.POItemHdrID = POMIS.POItemHdrID "
                End If
            End If
        End If
        ' ------------------------------------------------------------------

        ' -- If Cell Data is Value -----------------------------------------
        If Val(arrParamString(30)) <= 5 Then
            strValueFormat = "##,##0.00;(##,###.00)"
            If Val(arrParamString(30)) = 2 Then
                strRepCurrSymbol = Trim(MISReportFx.CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name))
            Else
                strRepCurrSymbol = Trim(MISReportFx.CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name))
            End If
            strColumnCaptionForValue &= "Value in " & strRepCurrSymbol
            ' -- Precision -----------------------------------------------------
            strYValueDivisor = " (" & IIf(Val(arrParamString(30)) = 2, "ISNULL(gdCurr.ConvINR,1)", "ISNULL(gdCurr.ConvUS,1)") _
                & " / Convert(float," & Format(Val(arrParamString(29)), "0") & ") ) "
            Select Case Val(arrParamString(29))
                Case 1000
                    strColumnCaptionForValue &= " in Thousands"
                Case 100000
                    strColumnCaptionForValue &= " in Lacs"
                Case 1000000
                    strColumnCaptionForValue &= " in Millions"
                Case 10000000
                    strColumnCaptionForValue &= " in Crores"
                Case 1000000000
                    strColumnCaptionForValue &= " in Billions"
            End Select
            ' ------------------------------------------------------------------

            ' -- Currency Conversion -------------------------------------------
            strJoinON &= " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'') " & _
                " 	And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
                " 			Where gdCurr1.GenRowID = gdCurr.GenRowID " & _
                "               And " & IIf(Val(arrParamString(30)) = 2, "gdCurr.ConvINR", "gdCurr.ConvUS") & " > 0 " & _
                "               And gdCurr1.ConvDate <= POMIS.Dt " & _
                "           Order by ConvDate Desc) "
            ' ------------------------------------------------------------------
        Else
            strValueFormat = "##,##0;(##,###)"
            If Val(arrParamString(30)) = 12 Then
                strColumnCaptionForValue &= "Item Count"
            ElseIf Val(arrParamString(30)) = 11 Then
                strColumnCaptionForValue &= "PO Count"
            Else : strColumnCaptionForValue &= "Unit(s)"
            End If

        End If

        ' -- Columnar Data Caption -----------------------------------------
        If Not blnPrintDetail And MISReportFx.RepID = "MIS088" Then
            If Val(arrParamString(25)) > 10 Then      ' Yearly
                strColumnCaptionForValue &= " for the Year"
            ElseIf Val(arrParamString(25)) = 2 Then           ' Quarterly
                strColumnCaptionForValue &= " for the Quarter"
            ElseIf Val(arrParamString(25)) = 3 Then       ' Weekly
                strColumnCaptionForValue &= " for the Week"
            Else                                        ' Monthly
                strColumnCaptionForValue &= " for the Month"
            End If
        End If
        ' ------------------------------------------------------------------

        ' -- Cell Value ----------------------------------------------------
        If Val(arrParamString(30)) <= 5 Then       ' Value
            If Val(arrParamString(40)) = 66 Then
                strYValue = "(" & " ISNULL(POMIS.LDPValue,0) " & "*" & strYValueDivisor & ")"
            Else
                strYValue = "(" & " ISNULL(POMIS.Value,0) " & "*" & strYValueDivisor & ")"
            End If
            strAmountWiseFilter = "(" & " ISNULL(POMIS.Value,0) " & "*" & strYValueDivisor & ")" 'Amount Wise Filter Abaze Customization 12OCT2015
        ElseIf Val(arrParamString(30)) <= 10 Then       ' Qty
            strYValue = " ISNULL(POMIS.Qty,0) "
            strAmountWiseFilter = "(" & " ISNULL(POMIS.Value,0) " & "*" & strYValueDivisor & ")" 'Amount Wise Filter Abaze Customization 12OCT2015
        Else                                    ' Qty
            strYValue = " 1 "
        End If
        ' ------------------------------------------------------------------

        ' -- Cell Value for Shipment BreakUp -------------------------------
        If (ShipmentBreakUp) Then
            If Val(arrParamString(30)) <= 5 Then       ' Value
                If Val(arrParamString(40)) = 66 Then    ' Retail Price wise report for Apparel Sourcing chagned by Anoop 
                    strYValue = "(" & " ISNULL(POMIS2.LDPValue,0) " & "*" & strYValueDivisor & ")"
                Else
                    strYValue = "(" & " ISNULL(POMIS2.Value,0) " & "*" & strYValueDivisor & ")"
                End If
                strAmountWiseFilter = "(" & " ISNULL(POMIS2.Value,0) " & "*" & strYValueDivisor & ")"  'Amount Wise Filter Abaze Customization By DK 12OCT2015
            ElseIf Val(arrParamString(30)) <= 10 Then       ' Qty
                strYValue = " ISNULL(POMIS2.Qty,0) "
                strAmountWiseFilter = "(" & " ISNULL(POMIS2.Value,0) " & "*" & strYValueDivisor & ")"  'Amount Wise Filter Abaze Customization By DK 12OCT2015
            Else                                    ' Qty
                strYValue = " 1 "
            End If
        End If
        ' ------------------------------------------------------------------

        'Amount Wise Filter Abaze Customization By DK 12OCT2015
        If Trim(arrParamString(79)) <> "" AndAlso Not String.IsNullOrEmpty(strAmountWiseFilter) Then
            strAmountWiseFilterArry = Split(Trim(arrParamString(79)), "~")
            If strAmountWiseFilterArry.Length > 1 Then
                If Val(strAmountWiseFilterArry(1)) > 0 Then
                    strAmountWiseFilter = " And (" & strAmountWiseFilter & " >= " & Val(strAmountWiseFilterArry(0)) & "  And  " & strAmountWiseFilter & "< " & Val(strAmountWiseFilterArry(1)) & " )"
                ElseIf Val(strAmountWiseFilterArry(0)) > 0 Then
                    strAmountWiseFilter = " And " & strAmountWiseFilter & " >= " & Val(strAmountWiseFilterArry(0)) & " "
                Else
                    strAmountWiseFilter = ""
                End If
            Else
                strAmountWiseFilter = ""
            End If
        Else
            strAmountWiseFilter = ""
        End If
        'Amount Wise Filter Abaze Customization By DK 12OCT2015

        ' -- Date Field ----------------------------------------------------
        strValue2 = ""
        If Val(arrParamString(24)) = 2 Then             ' Sampling Period
            strDateField = "POMIS.OrdBookDt"
            strWhere &= " And POItemHdr.ItemID " & _
                "   in ( Select SR.ItemID From SampleRqstHdr SR " & _
                "           Where SR.ItemID = POItemHdr.ItemID And SR.CustomerID = POHdr.CustomerID " & _
                "               And SR.VendorID = POHdr.VendorID And ISNULL(SR.CustDeptID,'NULL') = ISNULL(POHdr.DeptID,'NULL') " & _
                "               And SR.RqstDt >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(intStartDateIndex), MISReportFx.DateFormat) & " " & _
                "                       And DateAdd(d, -1, SR.RqstDt) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " " & _
                "       ) "
        ElseIf Val(arrParamString(24)) = 1 Then         ' Order Booking - Receipt Period
            strValue2 = IIf(Trim(strPOMIS2View) <> "", "POMIS2.OrdBookDt", "POMIS.OrdBookDt")
        ElseIf Val(arrParamString(24)) = 8 Then         ' Confirm Delivery Date
            strValue2 = "POItemHdr.ConfirmDelDt"
        ElseIf Val(arrParamString(24)) = 9 Then         ' Latest
            strValue2 = "ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)"
        ElseIf Val(arrParamString(24)) = 3 Then         ' Ex Factory
            strValue2 = "POItemHdr.ExFactory"
        ElseIf Val(arrParamString(24)) = 10 Then
            strValue2 = "ISNULL(POItemHdr.DeliveryDt,'')"
        Else                                            ' Shippment - Target / Actual
            strValue2 = IIf(Trim(strPOMIS2View) <> "", "POMIS2.Dt", "POMIS.Dt")
        End If
        If Trim(strValue2) <> "" Then
            strDateField = strValue2
            strWhere &= " And " & strValue2 & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(intStartDateIndex), MISReportFx.DateFormat) & " " & _
                " And DateAdd(d, -1, " & strValue2 & " ) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
        End If
        If MISReportFx.RepID <> "MIS089" And Trim(arrParamString(5)) <> "" Then
            strWhere &= " And DateAdd(d, -1, " & IIf(Trim(strPOMIS2View) <> "", "POMIS2.OrdBookDt", "POMIS.OrdBookDt") & " ) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(5), MISReportFx.DateFormat) & " "
        End If
        ' ------------------------------------------------------------------

        ' -- Where Clause --------------------------------------------------
        'Select Case Val(arrParamString(21))
        '    Case 11                 ' Open Only
        '        strWhere &= " And POMIS.Status = 0 "
        '    Case 50                 ' Cancelled POs only
        '        strWhere &= " And POMIS.Status = 50 "
        '    Case 80                 ' Pending POs Only
        '        strWhere &= " And POMIS.Status = '00' "
        '    Case 65                 ' Shipped Only
        '        strWhere &= " And POMIS.Status = 65 "
        '    Case 75                 ' Shipped Only
        '        strWhere &= " And POMIS.Status in (0,20,50,65)"
        '    Case Else               ' Total Business
        '        strWhere &= " And POMIS.Status in (0,65) "
        'End Select

        Select Case Val(arrParamString(21))
            Case 11                 ' Open Only
                strWhere &= " And POMIS.Status = 0 "
            Case 50                 ' Cancelled POs only
                strWhere &= " And POMIS.Status = 50 "
            Case 80                 ' CANCEL WITH SHORT SHIPMENT
                strWhere &= " And POMIS.Status=65 And POMIS.Qty<POMIS.AQTY "
            Case 65                 ' Shipped Only
                strWhere &= " And POMIS.Status = 65 "
            Case 75                 ' Shipped Only
                strWhere &= " And POMIS.Status in (0,20,50,65)"
            Case Else               ' Total Business
                strWhere &= " And POMIS.Status in (0,65) "
        End Select

        ' ------------------------------------------------------------------

        ' -- PO Types ------------------------------------------------------
        If Val(arrParamString(22)) > 0 Then
            If Val(arrParamString(22)) = 1 Then
                strWhere &= " And Convert(int, POHdr.POType) <= 1 "
            Else
                strWhere &= " And Convert(int, POHdr.POType) = " & Val(arrParamString(22)) & " "
            End If
        End If
        strWhere &= " And Convert(int, POHdr.POType) < 50 "
        If Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then
            strWhere &= " And Convert(int, POHdr.POType) in (" & Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) & ") "
        End If
        ' ------------------------------------------------------------------

        ' -- Partial Shipment ----------------------------------------------
        If Val(arrParamString(56)) > 0 Then ' Redirecting from 'MIS077' (Customer PO Performance Columnar Report)
            'strWhere &= " And ISNULL((Select Count(Distinct iHdr.pRowID) From InvoiceHdr iHdr Inner Join InvoicePODtl iDtl On iDtl.InvHdrID = iHdr.pRowID " & vbNewLine & _
            '    " Inner Join POItemHdr POIH On POIH.pRowID = iDtl.POItemHdrID Where POIH.POID = POHdr.pRowID ),0) > 1 " & vbNewLine

            strJoinON &= "Left Join " & vbNewLine & _
                "( " & vbNewLine & _
                "   Select Count(Distinct iHdr.pRowID) As InvCount, Count(*) As ItemCount, " & vbNewLine & _
                "   Sum((Case When DateDiff(dd, POIH.ConfirmDelDt , POIH.ShipDt) > 0 Then 1 Else 0 End)) As DelayCount, " & vbNewLine & _
                "   Sum((Case When DateDiff(dd, POIH.ConfirmDelDt , POIH.ShipDt) <= 0 Then 1 Else 0 End)) As OnTimeCount," & vbNewLine & _
                "   POIH.POID" & vbNewLine & _
                "   From InvoiceHdr iHdr " & vbNewLine & _
                "   Inner Join InvoicePODtl iDtl On iDtl.InvHdrID = iHdr.pRowID " & vbNewLine & _
                "   Inner Join POItemHdr POIH On POIH.pRowID = iDtl.POItemHdrID " & vbNewLine & _
                "   Group By POIH.POID" & vbNewLine & _
                ")t On t.POID = POHdr.pRowID " & vbNewLine

            strWhere &= " And t.InvCount > 0 And t.DelayCount > 0 And t.OnTimeCount > 0 "
        End If
        ' ------------------------------------------------------------------

        ' =================== Build View ==========================================================================
        If Not blnPrintDetail And Val(arrParamString(30)) > 10 Then
            ' -- Count View ----------------------------------------------------
            strQuery = " Select "

            'strQuery &= " " & IIf(Val(arrParamString(30)) = 12, "ISNULL(POItemHdr.ItemID)", "POHdr.pRowID") & " As CountID, "
            ' Item Count is based on Rules & Policy 
            strQuery &= " " & IIf(Val(arrParamString(30)) = 12, "" & _
                                  IIf(Val(MISReportFx.CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~67")) > 0, "ISNULL(POItemHdr.pRowID,'SET')", "ISNULL(POItemHdr.ItemID,'SET')"), "" & _
                                  "POHdr.pRowID") & " As CountID, "

            strQuery &= " " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
                " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
                " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
                " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
                " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
                " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, " & _
                " " & IIf(Trim(strXValueIDs(3)) = "", "''", Trim(strXValueIDs(3))) & " As ColumnID, " & _
                " " & IIf(Trim(strXValue(3)) = "", "''", Trim(strXValue(3))) & " As ColumnName, "
            If MISReportFx.RepID = "MIS089" Then           ' PO Growth Comparison 
                strValue = "" : strValue1 = ""
                If Trim(arrParamString(6)) <> "" Then strValue = " AND DateAdd(d, -1, " & IIf(Trim(strPOMIS2View) <> "", "POMIS2.OrdBookDt", "POMIS.OrdBookDt") & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(6), MISReportFx.DateFormat) & " "
                If Trim(arrParamString(5)) <> "" Then strValue1 = " AND DateAdd(d, -1, " & IIf(Trim(strPOMIS2View) <> "", "POMIS2.OrdBookDt", "POMIS.OrdBookDt") & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(5), MISReportFx.DateFormat) & " "
                strQuery &= " YValue1 = (CASE When " & strDateField & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(1), MISReportFx.DateFormat) & " " & _
                    "                               And DateAdd(d, -1, " & strDateField & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(4), MISReportFx.DateFormat) & " " & _
                    "                               " & strValue & " " & _
                    "                   Then 1 Else 0 End), " & _
                    " YValue2 = (CASE When " & strDateField & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    "                               And DateAdd(d, -1, " & strDateField & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " " & _
                    "                               " & strValue1 & " " & _
                    "                   Then 1 Else 0 End), " & _
                    " Convert(datetime,null) As YDateStart, Convert(datetime,null) As YDateEnd "
            Else                                    ' PO Periodic Comparison 
                strValue = "[dbo].[CalculateFlexiDate](" & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & ", " _
                    & " " & strDateField & ", " & Val(arrParamString(25)) & ", ##TYPE##)"

                strQuery &= " (" & strYValue & ") As YValue1, 0 As YValue2, " & _
                    " " & Replace(strValue, "##TYPE##", "1") & " As YDateStart, " & Replace(strValue, "##TYPE##", "2") & " As YDateEnd "
            End If
            strQuery &= " From POMISSummary POMIS " & _
                 " Inner Join POHdr on POHdr.pRowID = POMIS.POID " & _
                 " Inner Join POItemHdr on POItemHdr.pRowID = POMIS.POItemHdrID " & _
                 " " & strJoinON & " " & _
                 " Where 1=1 " & strAmountWiseFilter & " " & strWhere & " " & strAddOnWhere & " "
            ' ------------------------------------------------------------------

            ' -- Finalize View -------------------------------------------------
            strView = " Select DISTINCT tbl1.GroupID1, tbl1.GroupName1, tbl1.GroupID2, tbl1.GroupName2, tbl1.GroupID3, tbl1.GroupName3, tbl1.ColumnID, tbl1.ColumnName, " & _
                "       tbl1.CountID, tbl1.YValue1, tbl1.YValue2, tbl1.YDateStart, tbl1.YDateEnd " & _
                " From ( " & strQuery & " ) tbl1 "
            ' ------------------------------------------------------------------
        Else
            ' -- Build Qty or Values View --------------------------------------
            strView = " Select "
            If blnPrintDetail Then
                strView &= " POHdr.IIPoNo, POHdr.ReciptDate, POHdr.BuyerPONo + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS BuyerPONo, " & _
                    " POHdr.BuyerPODt, POStatus = (Case When POItemHdr.Status < 50 Then Convert(int,POHdr.Status) Else POItemHdr.Status End), " & _
                    " POItemHdr.ItemSet, POItemHdr.CustomerItemRef,POItemHdr.CustomerItemRef2, POItemHdr.VendorItemRef, " & _
                    " POItemHdr.CustomerItemDescr, ISNULL(gdItem.ItemNo,'') As ItemNo, ISNULL(gdItem.ItemBriefDescr,'') As ItemBriefDescr, ISNULL(gdColor.MainDescr,'') As ColorDescr, " & _
                    " POItemHdr.Qty as OrderQty,  POMIS.OrdBookDt, POMIS.Dt, "
                If Val(arrParamString(40)) = 66 Then    ' Retail Price wise report for Apparel Sourcing chagned by Anoop 
                    strView &= " ISNULL(POItemHdr.LDP,0) as OrderPrice,   "
                Else
                    strView &= " ISNULL(POItemHdr.AvgPrice,POItemHdr.Price) as OrderPrice, "
                End If

                If (ShipmentBreakUp) Then
                    strView &= " ISNULL(Case When POMIS2.Status = '65' Then POMIS2.Qty Else 0 End,0) as ShippedQty, POMIS2.Dt As ShipDt, ISNULL(POItemHdr.ShippedQty,0) As TotalShipped, "
                    If Val(arrParamString(40)) = 66 Then
                        strView &= "  ISNULL(Case When POMIS2.Status = '65' Then POMIS2.LDPValue Else 0 End,0) as ShippedValue, "
                    Else
                        strView &= " ISNULL(Case When POMIS2.Status = '65' Then POMIS2.Value Else 0 End,0) as ShippedValue, "
                    End If
                Else
                    strView &= " ISNULL(POItemHdr.ShippedQty,0) as ShippedQty,  POItemHdr.ShipDt, "
                    If Val(arrParamString(40)) = 66 Then
                        strView &= " ShippedValue = (ISNULL(POItemHdr.ShippedQty,0) * ISNULL(POItemHdr.LDP,0)), "
                    Else
                        strView &= " ISNULL(POItemHdr.ShippedValue,0) as ShippedValue, "
                    End If
                End If

                strView &= " " & _
                   " " & IIf(Val(arrParamString(30)) > 5, "1", IIf(Val(arrParamString(30)) = 2, "ISNULL(gdCurr.ConvINR,1)", "ISNULL(gdCurr.ConvUS,1)")) & " As ValueDiv, " & _
                   " ISNULL(gdCurrency.Abbrv,'') As CurrSymbol, " & _
                   " POMIS.POID, POMIS.POItemHdrID, POMIS.Status, getdate() as sysDt, "

                If Val(arrParamString(31)) = 1 Then
                    strView &= " ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ConfirmDelDt,POMIS.Dt)) As ShipTgtDt, "
                ElseIf Val(arrParamString(31)) = 2 Then
                    ''Add Vendor Shipment Dt For VOGUESERV Customization----------20July15(By DK)
                    strView &= " ISNULL(POItemHdr.ETD,POItemHdr.ConfirmDelDt) As ShipTgtDt, "
                Else
                    strView &= " ISNULL(POItemHdr.ConfirmDelDt,POMIS.Dt) As ShipTgtDt, "
                End If
                strJoinON &= " Left Join GenMst gdCurrency on gdCurrency.pGenRowID = POHdr.CurrencyID " & _
                    " Left Join ItemMst gdItem on gdItem.pRowID = POItemHdr.ItemID " & _
                    " Left Join GenMst gdColor on gdColor.pGenRowID = POItemHdr.ColorID "
            End If
            strView &= " " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
                " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
                " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
                " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
                " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
                " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, " & _
                " " & IIf(Trim(strXValueIDs(3)) = "", "''", Trim(strXValueIDs(3))) & " As ColumnID, " & _
                " " & IIf(Trim(strXValue(3)) = "", "''", Trim(strXValue(3))) & " As ColumnName, "

            If MISReportFx.RepID = "MIS089" Then           ' PO Growth Comparison 
                strValue = "" : strValue1 = ""
                If Trim(arrParamString(6)) <> "" Then strValue = " AND DateAdd(d, -1, " & IIf(Trim(strPOMIS2View) <> "", "POMIS2.OrdBookDt", "POMIS.OrdBookDt") & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(6), MISReportFx.DateFormat) & " "
                If Trim(arrParamString(5)) <> "" Then strValue1 = " AND DateAdd(d, -1, " & IIf(Trim(strPOMIS2View) <> "", "POMIS2.OrdBookDt", "POMIS.OrdBookDt") & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(5), MISReportFx.DateFormat) & " "
                strView &= " YValue1 = (CASE When " & strDateField & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(1), MISReportFx.DateFormat) & " " & _
                    "                               And DateAdd(d, -1, " & strDateField & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(4), MISReportFx.DateFormat) & " " & _
                    "                   " & strValue & " " & _
                    "                   Then " & strYValue & " Else 0 End), " & _
                    " YValue2 = (CASE When " & strDateField & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    "                               And DateAdd(d, -1, " & strDateField & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " " & _
                    "                   " & strValue1 & " " & _
                    "                   Then " & strYValue & " Else 0 End), " & _
                    " Convert(datetime,null) As YDateStart, Convert(datetime,null) As YDateEnd "
            Else                                    ' PO Periodic Comparison 
                ' Column Value
                strValue = "[dbo].[CalculateFlexiDate](" & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & ", " _
                    & " " & strDateField & ", " & Val(arrParamString(25)) & ", ##TYPE##)"

                strView &= " (" & strYValue & ") As YValue1, 0 As YValue2, " & _
                    " " & Replace(strValue, "##TYPE##", "1") & " As YDateStart, " & Replace(strValue, "##TYPE##", "2") & " As YDateEnd "

                If blnShowShipmentCount Then
                    strViewShipmentCount &= Replace(strView, strYValue, "0") & ", iHdr.pRowID As InvHdrID "
                    strView &= ", '' As InvHdrID"
                End If
            End If

            strView &= " From POMISSummary2 POMIS " & _
                " Inner Join POHdr on POHdr.pRowID = POMIS.POID " & _
                " Inner Join POItemHdr on POItemHdr.pRowID = POMIS.POItemHdrID " & _
                " " & strJoinON & " " & _
                " Where 1=1 " & strAmountWiseFilter & " " & strWhere & " " & strAddOnWhere & " "
            ' ------------------------------------------------------------------

            If blnShowShipmentCount Then
                strViewShipmentCount &= " From POMISSummary2 POMIS " & _
                    " Inner Join POHdr on POHdr.pRowID = POMIS.POID " & _
                    " Inner Join POItemHdr on POItemHdr.pRowID = POMIS.POItemHdrID " & _
                    " Inner Join InvoicePoDtl iDtl On iDtl.POItemHdrID = POItemHdr.pRowID " & _
                    " Inner Join InvoiceHdr iHdr On iHdr.pRowID = iDtl.InvHdrID " & _
                    " " & strJoinON & " " & _
                    " Where 1=1 " & strAmountWiseFilter & " " & strWhere & " " & strAddOnWhere & " "
            End If
        End If
        ' =========================================================================================================

        ' =================== Build Main Queries ==================================================================
        strQuery = ""
        If blnPrintDetail Then
            strQuery &= " " & strView & " " & _
                " Order By GroupName1, GroupName2, GroupName3, ColumnName, POMIS.POID, POMIS.POItemHdrID," & IIf(ShipmentBreakUp, "POMIS2.Dt,", "") & " POMIS.Status "
        Else
            ' [Others] row
            If (MISReportFx.RepID = "MIS088" AndAlso intTopN > 0 AndAlso bIncludeOthers) Then
                strQuery &= "Select r.GroupID1,  r.GroupName1, r.GroupID2, r.GroupName2, r.GroupID3, r.GroupName3 , r.ColumnID, r.ColumnName, Sum(r.YValue1) As YValue1, " & _
                    " 0 As YValue2, Sum(r.TotalValue) As TotalValue, r.YDateStart, r.YDateEnd " & _
                    " From  (  " & _
                    "           Select t.GroupID1,  t.GroupName1, t.GroupID2, t.GroupName2, " & _
                    "           t.GroupID3, Case When t.[Rank] > " & intTopN & " Then '[Others]' Else t.GroupName3 End As GroupName3, t.ColumnID, t.ColumnName, " & _
                    "           t.YValue1 As YValue1, 0 As YValue2,  t.TotalValue As TotalValue, t.YDateStart, t.YDateEnd  " & _
                    "           From  ("
            End If
            strQuery &= " Select tbl.GroupID1, tbl.GroupName1, tbl.GroupID2, tbl.GroupName2, tbl.GroupID3, tbl.GroupName3, tbl.ColumnID, tbl.ColumnName, "
            If MISReportFx.RepID = "MIS089" Then           ' PO Growth Comparison 
                strQuery &= " SUM(tbl.YValue1) As YValue1, SUM(tbl.YValue2) As YValue2, 0 As TotalValue, "
            Else                                    ' PO Periodic Comparison 
                strQuery &= " SUM(tbl.YValue1) As YValue1, 0 As YValue2, " & IIf(intTopN > 0, "Dense_Rank() Over(partition by tbl.GroupName1, tbl.GroupName2 Order by tTot.TotalValue desc, tbl.GroupName3) As [Rank], tTot.TotalValue", "0") & " As TotalValue,  "
            End If
            strQuery &= " tbl.YDateStart, tbl.YDateEnd " & IIf(blnShowShipmentCount, ", Count(Distinct tbl.InvHdrID) -1 As ShipmentCount ", "") & _
                " From ( " & strView & IIf(blnShowShipmentCount, " UNION ALL " & strViewShipmentCount, "") & " ) tbl "
            If intTopN > 0 Then
                strQuery &= " INNER JOIN ( " & _
                    "       Select tbl.GroupID1, tbl.GroupName1, tbl.GroupID2, tbl.GroupName2, tbl.GroupID3, tbl.GroupName3, tbl.ColumnID, tbl.ColumnName, SUM(tbl.YValue1) As TotalValue " & _
                    "       From ( " & strView & " ) tbl " & _
                    "       Group by tbl.GroupID1, tbl.GroupName1, tbl.GroupID2, tbl.GroupName2, tbl.GroupID3, tbl.GroupName3, tbl.ColumnID, tbl.ColumnName " & _
                    " ) tTot on tTot.GroupID1 = tbl.GroupID1 AND tTot.GroupID2 = tbl.GroupID2 AND tTot.GroupID3 = tbl.GroupID3 AND tTot.ColumnID = tbl.ColumnID "
            End If
            strQuery &= " Group by tbl.GroupID1, tbl.GroupName1, tbl.GroupID2, tbl.GroupName2, tbl.GroupID3, tbl.GroupName3, " & _
                "       tbl.ColumnID, tbl.ColumnName, " & IIf(intTopN > 0, "tTot.TotalValue,", "") & " tbl.YDateStart, tbl.YDateEnd "

            '[Others] row
            If (MISReportFx.RepID = "MIS088" AndAlso intTopN > 0 AndAlso bIncludeOthers) Then
                strQuery &= " )t " & _
                        " )r " & _
                        " Group By GroupID1, GroupName1, GroupID2, GroupName2, GroupID3, GroupName3, ColumnID, ColumnName, YDateStart, YDateEnd " & _
                        " Order By GroupName1, GroupName2, TotalValue Desc, GroupName3, YDateStart, YDateEnd, ColumnName"
            Else
                strQuery &= " Order By tbl.GroupName1, tbl.GroupName2, TotalValue Desc, tbl.GroupName3, YDateStart, YDateEnd, tbl.ColumnName "
            End If

        End If
        ' =========================================================================================================

        ' =================== Build Column Queries ================================================================
        If MISReportFx.RepID = "MIS089" Then           ' PO Growth Comparison 
            strQuery &= "           " & Chr(253) & "            " & _
                " Select tbl.ColumnID, tbl.ColumnName " & _
                " From ( " & strView & " ) tbl " & _
                " Group by tbl.ColumnID, tbl.ColumnName Order By ColumnID, ColumnName "
        Else                                    ' PO Periodic Comparison 
            strQuery &= "           " & Chr(253) & "            " & _
                " Select tbl.YDateStart, tbl.YDateEnd " & _
                " From ( " & strView & " ) tbl " & _
                " Group by tbl.YDateStart, tbl.YDateEnd Order By YDateStart, YDateEnd "
        End If
        ' =========================================================================================================

        Return strQuery
    End Function
    Private Function GetAdditionalCriteria() As String
        Dim strSelQry As String

        strSelQry = ""

        ' -- Team Filter --------------------------------------------------
        strSelQry &= " And " & MISReportFx.POFxn.GetUserInPOTeamCount(, , MISReportFx.ContactType, MISReportFx.UserID, MISReportFx.IsSrMgmt, MISReportFx.ContactID, MISReportFx.AssoContactID) & " > 0 "
        ' -- End - Team Filter --------------------------------------------

        ' -- Order Type ---------------------------------------------------
        If Val(arrParamString(26)) > 0 Then
            strSelQry &= " and POHdr.OrderType = " & (Val(arrParamString(26)) - 1) & " "
            strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & "Order Type: " & IIf(Val(arrParamString(26)) = 3, "Promotional", IIf(Val(arrParamString(26)) = 2, "Repeat", "Initial"))
        End If
        ' -- End - Order Type ---------------------------------------------

        ' -- Color Code ---------------------------------------------------
        If Val(arrParamString(27)) > 0 Then
            strSelQry &= " And POHdr.ColorID = " & (Val(arrParamString(27)) - 1) & " "
            strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & "PO Color Level: " & IIf(Val(arrParamString(27)) = 3, "Green", IIf(Val(arrParamString(27)) = 2, "Yellow", "Red"))
        End If
        ' -- End - Color Code ---------------------------------------------

        ' -- PO Level -----------------------------------------------------
        If Trim(arrParamString(28)) <> "" Then
            strSelQry &= " And POHdr.POLevelID = '" & Trim(arrParamString(28)) & "' "
            strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & "PO Level: " & MISReportFx.FrontObject.RetrieveInfo("GenMst", "pGenRowID = '" & Trim(arrParamString(28)) & "' ", "MainDescr")
        End If
        ' -- End - PO Level -----------------------------------------------

        ' -- Item Repeat Status -------------------------------------------
        If Val(arrParamString(32)) > 0 Then
            strSelQry &= " And ISNULL(POItemHdr.ItemRepeat,dbo.IsSKURepeat(POItemHdr.pRowID)) " & IIf(Val(arrParamString(32)) = 1, " < 1", " > 0") & " "
            strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & "" & IIf(Val(arrParamString(32)) = 1, "New", "Repeat") & " Items"
        End If
        ' -- End - Color Code ---------------------------------------------

        ' -- Item ID ------------------------------------------------------
        If Trim(arrParamString(60)) <> "" Then
            strSelQry &= " And POItemHdr.ItemID = '" & Trim(arrParamString(60)) & "' "
        End If
        ' -- End - PO Level -----------------------------------------------

        ' -- Quick Search --------------------------------------------------
        If Trim(arrParamString(47)) <> "" Then
            strSelQry &= " And (POHdr.BuyerPONo like '%" & Replace(Trim(Trim(arrParamString(47))), "'", "''") & "%' " & _
            " Or POHdr.IIPONo like '%" & Replace(Trim(Trim(arrParamString(47))), "'", "''") & "%' " & _
            " Or POHdr.pRowID like '%" & Replace(Trim(Trim(arrParamString(47))), "'", "''") & "%' " & _
            " Or POHdr.pRowID like '%" & Replace(MISReportFx.FrontObject.PadZeros(Trim(Trim(arrParamString(47))), 3), "'", "''") & "%' " & _
            " Or POItemHdr.CustomerItemRef like '%" & Replace(Trim(Trim(arrParamString(47))), "'", "''") & "%' " & _
            " Or POItemHdr.VendorItemRef like '%" & Replace(Trim(Trim(arrParamString(47))), "'", "''") & "%' " & _
            " Or POItemHdr.UPCNo like '%" & Replace(Trim(Trim(arrParamString(47))), "'", "''") & "%' " & _
            " Or POItemHdr.CustomerItemDescr like '%" & Replace(Trim(Trim(arrParamString(47))), "'", "''") & "%' " & _
            " " & IIf(Trim(strXValue(0)) = "", "", " Or " & Trim(strXValue(0)) & " like '%" & Replace(Trim(Trim(arrParamString(47))), "'", "''") & "%' ") & " " & _
            " " & IIf(Trim(strXValue(1)) = "", "", " Or " & Trim(strXValue(1)) & " like '%" & Replace(Trim(Trim(arrParamString(47))), "'", "''") & "%' ") & " " & _
            " " & IIf(Trim(strXValue(2)) = "", "", " Or " & Trim(strXValue(2)) & " like '%" & Replace(Trim(Trim(arrParamString(47))), "'", "''") & "%' ") & " " & _
            "   ) "
        End If
        ' ------------------------------------------------------------------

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
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ProdID", arrParamString(91), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        'Customer Group
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ISNULL(AH.GroupID, POHdr.CustomerID)", arrParamString(116), "POHdr.CustomerID in (Select AH.pRowID From AssoHeader AH " & _
            " Where AH.pRowID = POHdr.CustomerID  ##WHERE##)")

        ' Vendor Group
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ISNULL(AH.GroupID, POHdr.VendorID)", arrParamString(117), "POHdr.VendorID in (Select AH.pRowID From AssoHeader AH " & _
            " Where AH.pRowID = POHdr.VendorID  ##WHERE##)")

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

        ' Company 
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CompanyID", arrParamString(111))

        '  Factory 
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.VendorID2", arrParamString(112))

        '' Team Coordinator
        'strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("th.CoUserID", arrParamString(112), "POHdr.TeamID in (Select th.pRowID From TeamHdr th " & _
        '    " Where th.pRowID = POHdr.TeamID ##WHERE##)")
        ' -- End - Selection Criteria ----------------------------

        Return strSelQry
    End Function
#End Region

#Region " Support Functions "
    Private Function GetDateCaption() As String
        Select Case Val(arrParamString(24))
            Case 1 : Return "Order Booking"
            Case 2 : Return "Sampling"
            Case 8 : Return Trim(MISReportFx.CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~22"))
            Case 9 : Return "Latest " & Trim(MISReportFx.CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~22"))
            Case Else : Return "Shipment Target / Actual"
        End Select
    End Function
    Private Function SetRowData() As String
        Dim strSRJoinON As String
        Dim colXValue As Collection

        strSRJoinON = ""
        ' -- Check for duplicacy -------------------------------------------
        If Val(arrParamString(35)) = Val(arrParamString(34)) Or Val(arrParamString(35)) = Val(arrParamString(33)) Then arrParamString(35) = 0
        If Val(arrParamString(34)) = Val(arrParamString(33)) Then arrParamString(34) = 0

        '' Column
        If MISReportFx.RepID <> "MIS089" Or Val(arrParamString(39)) = Val(arrParamString(35)) _
            Or Val(arrParamString(39)) = Val(arrParamString(34)) _
            Or Val(arrParamString(39)) = Val(arrParamString(33)) Then arrParamString(39) = 0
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
        blnPrintDetail = MISReportFx.RepID = "MIS088" And Val(arrParamString(38)) > 5
        intTopN = 0 : If MISReportFx.RepID = "MIS088" And Not blnPrintDetail Then intTopN = Val(arrParamString(48))
        ' ------------------------------------------------------------------

        ' ---- Set Business Target -----------------------------------------
        intBusinessTarget = 0
        If (strXValueIdx(0) = 1 And strXValueIdx(1) = 2) _
                Or (strXValueIdx(0) = 0 And strXValueIdx(1) = 1 And strXValueIdx(2) = 2) Then
            intBusinessTarget = 2
        ElseIf strXValueIdx(0) = 1 Or (strXValueIdx(0) = 0 And strXValueIdx(1) = 1) _
                    Or (strXValueIdx(0) = 0 And strXValueIdx(1) = 0 And strXValueIdx(2) = 1) Then
            intBusinessTarget = 1
        Else
            intBusinessTarget = 0
        End If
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
            strSelCriteria &= IIf(Trim(strSelCriteria) = "", "", "; ") & "Period: " & GetDateCaption()
            ' ------------------------------------------------------------------
        End If
        ' --------------------------------------------------------------
        If blnHTML Then
            strSelCriteria = "<p class='question'>" & strSelCriteria & "</p>"
        End If

        Return strSelCriteria
    End Function
    Private Function GetGroupID3(ByRef dt As DataTable, ByVal GroupID1 As String, ByVal GroupID2 As String, ByVal GroupName3 As String)
        If GroupName3 <> "[Others]" Then Return ""
        Dim dRow() As DataRow = dt.Select("GroupID1 = '" & GroupID1 & "' And GroupID2 = '" & GroupID2 & "' And GroupName3 = '" & GroupName3 & "'")
        Dim sVal, sTemp As String
        For i = 0 To dRow.Length - 1
            sTemp = dRow(i)("GroupID3").ToString()
            sVal &= IIf(InStr(sVal, sTemp) < 1, IIf(Trim(sVal) <> "", ",", "") & sTemp, "")
            dRow(i)("GroupID3") = "0000000000"
        Next
        Return sVal
    End Function
#End Region
End Class
