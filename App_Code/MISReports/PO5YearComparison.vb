Imports Microsoft.VisualBasic
Imports System.Web.Mail
Imports System.Web
Imports System.Web.Configuration

Public Class PO5YearComparison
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

        blnShowShipmentCount = MISReportFx.RepID = "MIS095" AndAlso Val(arrParamString(21)) = 65 AndAlso Val(arrParamString(30)) = 15 AndAlso intTopN = 0
        If Val(arrParamString(30)) = 15 Then    'Value in $ with Shipment Count
            arrParamString(30) = "0"    ' Value in $
        End If

        strQry = ""
        ' ============== Fetch Data ======================================================================
        MISReportFx.ProcessMessage = "Retrieving Data.."
        ' ---- Build Query ----------------------------------------------
        'If MISReportFx.RepID = "MIS095" And Not blnPrintDetail And Val(arrParamString(25)) < 1 Then            ' PO Summary - Consolidated
        '    strQry = GeneratePOConsolidatedQuery(ShipmentBreakUp)
        strQry = GeneratePOPeriodicComparisonQuery(ShipmentBreakUp)
        'End If
        ' ---------------------------------------------------------------

        ' -- Execute Query ----------------------------------------------
        Try
            ds = MISReportFx.CommonFxn.GetData(strQry)
            dtTemp = ds.Tables(0)
            dtTemp.DefaultView.Sort = "YDateStart"
            dtCol = dtTemp.DefaultView.ToTable(True, "YDateStart", "YDateEnd")

        Catch ex As Exception
            MISReportFx.Status = MISReports.enumStatus.ErrorInProcessing
            MISReportFx.ProcessMessage = ex.Message
            Exit Sub
        End Try

        If dtTemp.Rows.Count < 1 Then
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
                                                        ' PO Periodic Comparison 
        GeneratePOPeriodicComparisonReport(MISReportFx.OpenMode)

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
            dblGShipValue(k) = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(TotalValue)", strValue)
            dblHGShipValue += dblGShipValue(k)
        Next


        While i < dtTemp.Rows.Count     ' Detail Loop
            'If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Then Exit While
            strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
            strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))
            'If Not bIncludeOthers Then
            '    If intTopN > 0 And intT2Count >= intTopN Then
            '        i += 1 : Continue While
            '    End If
            'End If
            ' ---- Get Values into Variables ------------------------------------------
            dblHShipValue = 0 : ReDim dblShipValue(dtCol.Rows.Count - 1)
            dblHShipCount = 0 : ReDim dblShipCount(dtCol.Rows.Count - 1)
            'For k = 0 To dtCol.Rows.Count - 1
            If strGroupName3 = "[Others]" Then
                'For k = 0 To dtCol.Rows.Count - 1
                '    drCol = dtTemp.Select(" GroupID1 = '" & strGroupID1 & "' " _
                '                               & " And GroupID2 = '" & strGroupID2 & "' " _
                '                               & " And GroupName3 = '[Others]' " _
                '                               & " And YDateStart = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart")) & "' " _
                '                               & " And YDateEnd = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd")) & "' ")
                '    For b = 0 To drCol.Length - 1
                '        dblShipValue(k) += drCol(b).Item("YValue1")
                '        dblHShipValue += drCol(b).Item("YValue1")
                '        If blnShowShipmentCount Then
                '            dblShipCount(k) += drCol(b).Item("ShipmentCount")
                '            dblHShipCount += drCol(b).Item("ShipmentCount")
                '        End If
                '    Next
                'Next
                'strGroupID3 = "0000000000"
            Else
                For k = 0 To dtCol.Rows.Count - 1
                    drCol = dtTemp.Select(" GroupID3 = '" & strGroupID3 & "' " _
                                               & " And YDateStart = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart")) & "' " _
                                               & " And YDateEnd = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd")) & "' ")
                    If drCol.Length > 0 Then
                        dblShipValue(k) = drCol(0).Item("TotalValue")
                        dblHShipValue += drCol(0).Item("TotalValue")
                    End If
                Next
            End If
            'Next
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
                    & IIf(Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName3"))) _
                    & "</a>&nbsp;</td>")
            End If

            For k = 0 To dtCol.Rows.Count - 1
                strValue = "2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart"), MISReportFx.DateFormat) _
                    & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd"), MISReportFx.DateFormat) _
                    & "|" & strGroupString
                strAnchor = GetAnchorString088Detail(strValue)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strAnchor & "" & IIf(dblShipValue(k) > 0, Format(dblShipValue(k), strValueFormat), "&nbsp;") & "</a></td>")
                'dblVal = IIf(intGroup3Count > 1, dblT2ShipValue(k), IIf(intGroup2Count > 1, dblT1ShipValue(k), dblGShipValue(k)))
                'dblPage = 0 : If dblVal > 0 Then dblPage = (dblShipValue(k) * 100) / dblVal

                'If bShowPage Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='2%' align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strAnchor & "" & IIf(dblPage > 0, Format(dblPage, "##,##0;(##,##0)") & "%", "&nbsp;") & "</a></td>")
            Next
            strAnchor = GetAnchorString088Detail(strGroupString)
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " " & IIf(bShowPage, "BorderRight", "BorderRightSilver") & " questext2'>" & strAnchor & "" & IIf(dblHShipValue > 0, Format(dblHShipValue, strValueFormat), "&nbsp;") & "</a></td>")

            'dblVal = IIf(intGroup3Count > 1, dblHT2ShipValue, IIf(intGroup2Count > 1, dblHT1ShipValue, dblHGShipValue))
            'dblPage = 0 : If dblVal > 0 Then dblPage = (dblHShipValue * 100) / dblVal

            'If bShowPage Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='2%' align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRightSilver questext2'>" & strAnchor & "" & IIf(dblPage > 0, Format(dblPage, "##,##0.00;(##,##0.00)") & "%", "&nbsp;") & "</a></td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            ' -------------------------------------------------------------------------

            ' ---- Skip Records -------------------------------------------------------
            Do While i < dtTemp.Rows.Count             ' Detail Loop
                If strGroupID3 <> dtTemp.Rows(i).Item("GroupID3") Then Exit Do
                i += 1
            Loop
            intT2Count += 1
            ' -------------------------------------------------------------------------
        End While       ' Detail Loop
        '' ---- Print Group 2 Footer - Totals --------------------------------------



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
             & Chr(34) & "MIS095" & Chr(34) & ", " _
             & Chr(34) & "401071000" & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamInfo, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillFullText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strRowDataString, "#", "%23"), "&", "%26") & Chr(34) & ")'>"
        ' -------------------------------------------------------------------------

        Return strAnchorString
    End Function
#End Region

#Region " Build Query "
    Public Function GeneratePOPeriodicComparisonQuery(Optional ByVal ShipmentBreakUp As Boolean = False) As String
        Dim strQuery, strView, strPOMIS2View, strYValue, strDateField, strValue2, strWhere, strValue, strValue1, strDateFilterString(), strAmountWiseFilterArry(), _
            strAmountWiseFilter, strViewShipmentCount As String
        Dim intStartDateIndex As Int16
        Dim dt As DateTime

        intStartDateIndex = IIf(MISReportFx.RepID = "MIS089", 1, 2)
        strPOMIS2View = "" : strRepCurrSymbol = "" : strYValue = "" : strDateField = "" : strWhere = "" : strValue = "" : strValue1 = "" : strColumnCaptionForValue = ""
        strViewShipmentCount = ""

       

        ' -- Special Date Filter -------------------------------------------
        If (ShipmentBreakUp) Then
            ' (2) ==> Order Booling Date - CustomerPODate,
            ' (11) ==> Shipment Target - Delivery Date ,
            ' (4) ==> Shipped Date - Invoice Date (Goods Receiving Date)
            strPOMIS2View = MISReportFx.GetPOMISView(Val(arrParamString(21)), 2, 11, 4, ShipmentBreakUp, arrParamString(intStartDateIndex), arrParamString(3))
          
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
        If Not blnPrintDetail And MISReportFx.RepID = "MIS095" Then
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

        ''Amount Wise Filter Abaze Customization By DK 12OCT2015
        'If Trim(arrParamString(79)) <> "" AndAlso Not String.IsNullOrEmpty(strAmountWiseFilter) Then
        '    strAmountWiseFilterArry = Split(Trim(arrParamString(79)), "~")
        '    If strAmountWiseFilterArry.Length > 1 Then
        '        If Val(strAmountWiseFilterArry(1)) > 0 Then
        '            strAmountWiseFilter = " And (" & strAmountWiseFilter & " >= " & Val(strAmountWiseFilterArry(0)) & "  And  " & strAmountWiseFilter & "< " & Val(strAmountWiseFilterArry(1)) & " )"
        '        ElseIf Val(strAmountWiseFilterArry(0)) > 0 Then
        '            strAmountWiseFilter = " And " & strAmountWiseFilter & " >= " & Val(strAmountWiseFilterArry(0)) & " "
        '        Else
        '            strAmountWiseFilter = ""
        '        End If
        '    Else
        '        strAmountWiseFilter = ""
        '    End If
        'Else
        strAmountWiseFilter = ""
        'End If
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
            strWhere &= " And " & strValue2 & " >= '##DateStart##' " & _
                " And DateAdd(d, -1, " & strValue2 & " ) < '##DateEnd##' "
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


        strValue = "[dbo].[CalculateFlexiDate]('" & "##Date##" & "'," & strDateField & ", 11, ##TYPE##)"


        strView = ""
        dt = DateTime.Now
        For i = 1 To 5
            strView &= IIf(Not String.IsNullOrEmpty(strView), " UNION ALL ", "")

            strView &= "Select * " & vbNewLine & _
                    " From " & vbNewLine & _
                    " ( " & vbNewLine & _
                    "       Select tbl.GroupID3, tbl.GroupName3, tbl.TotalValue, tbl.YDateStart, tbl.YDateEnd, " & vbNewLine & _
                    "       Dense_Rank() Over(Order by tbl.TotalValue desc) As [Rank] " & vbNewLine & _
                    "       From " & vbNewLine & _
                    "       ( " & vbNewLine & _
                    "	        Select tbl.GroupID3, tbl.GroupName3, Sum(YValue1) As TotalValue, tbl.YDateStart, tbl.	YDateEnd " & vbNewLine & _
                    "           From " & vbNewLine & _
                    "           ( "

            ' =================== Build View ==========================================================================
            If Not blnPrintDetail And Val(arrParamString(30)) > 10 Then
                ' -- Count View ----------------------------------------------------
                strView &= " Select "

                'strQuery &= " " & IIf(Val(arrParamString(30)) = 12, "ISNULL(POItemHdr.ItemID)", "POHdr.pRowID") & " As CountID, "
                ' Item Count is based on Rules & Policy 
                strView &= " " & IIf(Val(arrParamString(30)) = 12, "" & _
                                      IIf(Val(MISReportFx.CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~67")) > 0, "ISNULL(POItemHdr.pRowID,'SET')", "ISNULL(POItemHdr.ItemID,'SET')"), "" & _
                                      "POHdr.pRowID") & " As CountID, "

                strView &= " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
                    " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, "


                strView &= " (" & strYValue & ") As YValue1, " & _
                            " " & Replace(strValue, "##TYPE##", "1").Replace("##Date##", dt.AddYears(-1).ToString("dd-MMM-yyyy")) & " As YDateStart, " & _
                                Replace(strValue, "##TYPE##", "2").Replace("##Date##", dt.AddYears(-1).ToString("dd-MMM-yyyy")) & " As YDateEnd "

                strView &= " From POMISSummary POMIS " & _
                     " Inner Join POHdr on POHdr.pRowID = POMIS.POID " & _
                     " Inner Join POItemHdr on POItemHdr.pRowID = POMIS.POItemHdrID " & _
                     " " & strJoinON & " " & _
                     " Where 1=1 " & strAmountWiseFilter & " " & strWhere.Replace("##DateStart##", dt.AddYears(-1).ToString("dd-MMM-yyyy")).Replace("##DateEnd##", dt.ToString("dd-MMM-yyyy")) & " " & strAddOnWhere & " "
                ' ------------------------------------------------------------------

                ' -- Finalize View -------------------------------------------------
                strView = " Select DISTINCT tbl1.GroupID3, tbl1.GroupName3, " & _
                    "       tbl1.CountID, tbl1.YValue1, tbl1.YValue2, tbl1.YDateStart, tbl1.YDateEnd " & _
                    " From ( " & strQuery & " ) tbl1 "
                ' ------------------------------------------------------------------
            Else
                ' -- Build Qty or Values View --------------------------------------
                strView &= " Select "

                strView &= " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
                    " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, "

                strView &= " (" & strYValue & ") As YValue1, " & _
                            " " & Replace(strValue, "##TYPE##", "1").Replace("##Date##", dt.AddYears(-1).ToString("dd-MMM-yyyy")) & " As YDateStart, " & _
                                Replace(strValue, "##TYPE##", "2").Replace("##Date##", dt.AddYears(-1).ToString("dd-MMM-yyyy")) & " As YDateEnd "


                strView &= " From POMISSummary2 POMIS " & _
                    " Inner Join POHdr on POHdr.pRowID = POMIS.POID " & _
                    " Inner Join POItemHdr on POItemHdr.pRowID = POMIS.POItemHdrID " & _
                    " " & strJoinON & " " & _
                    " Where 1=1 " & strAmountWiseFilter & " " & strWhere.Replace("##DateStart##", dt.AddYears(-1).ToString("dd-MMM-yyyy")).Replace("##DateEnd##", dt.ToString("dd-MMM-yyyy")) & " " & strAddOnWhere & " "
                ' ------------------------------------------------------------------

            End If

            strView &= "             ) tbl" & vbNewLine & _
                    "           Group By tbl.GroupID3, tbl.GroupName3, tbl.YDateStart, tbl.YDateEnd" & vbNewLine & _
                    "           )tbl" & vbNewLine & _
                    "   )tbl" & vbNewLine & _
                    "   Where tbl.Rank <= " & intTopN & ""
            dt = dt.AddYears(0 - 1)
        Next
        ' =========================================================================================================

        ' =================== Build Main Queries ==================================================================

        strView &= " Order by GroupName3 "

        ' =========================================================================================================

        Return strView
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
        blnPrintDetail = MISReportFx.RepID = "MIS095" And Val(arrParamString(38)) > 5
        intTopN = 0 : If MISReportFx.RepID = "MIS095" And Not blnPrintDetail Then intTopN = Val(arrParamString(48))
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
