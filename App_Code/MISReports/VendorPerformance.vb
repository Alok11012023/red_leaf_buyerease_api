Imports Microsoft.VisualBasic

Public Class VendorPerformance
    Private MISReportFx As MISReports
    Private ds As DataSet
    Private dtTemp, dtUserColumnHdr, dtCol As DataTable

    Private arrParamString(), arrParamText(), arrMoreParamInfo(), strXCaption(3), strXValue(3), strXValueIDs(3), strXValueSeq(3), strXValueIdx(3), strXValueSelIdx(3), strRowDataString, arrDaysSlab() As String
    Private strJoinON, strAddOnWhere, strSpecialSelCriteria, strColumnCaptionForValue, strValueFormat, strValue, strValue1 As String

    Private strJoinONValue, strWhereValue, strDateField, strRepCurrSymbol, strYValueDivisor, strOnTimeDelivery, strYValue, strFiscalYearID As String
    Private intTotalColumn, intReportLevel, iActivityStatus, iActivityCriteria, iDataMode, iOnTimeCalculation, iRightMostColumn As Int16

    Private dtDate1, dtDate2 As Date
    Dim colFinYr As Collection

    Private blnConsolidated, bOnTimeAmount, bOnTimePage, bClaimAmount, bClaimPage, bVendorTurnOverAmount, bVendorTurnOverPage As Boolean
    Private IsPOHdr, IsPOItemHdr, IsVendorTurnOver As Boolean

    Public Sub New(ByVal objMISRep As MISReports)
        MISReportFx = objMISRep

        Dim intLoop As Integer
        Dim dtSome As Date

        ' ---- Selection Criteria ------------------------------------
        arrParamString = MISReportFx.SelectionCriteria.Split("|")
        If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)
        arrParamText = MISReportFx.SelectionCriteriaText.Split("|")
        If arrParamText.Length < 40 Then ReDim Preserve arrParamText(39)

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

        ' -- Set Row Data --------------------------------------------
        CheckHierarchy()
        ' ------------------------------------------------------------

        ' ---- Populate Include --------------------------------------
        iOnTimeCalculation = Val(arrParamString(32))
        blnConsolidated = Val(arrParamString(25)) < 1
        bOnTimeAmount = Val(arrParamString(61)) > 0
        bOnTimePage = Val(arrParamString(62)) > 0
        bClaimAmount = Val(arrParamString(63)) > 0
        bClaimPage = Val(arrParamString(64)) > 0
        bVendorTurnOverAmount = Val(arrParamString(65)) > 0
        bVendorTurnOverPage = Val(arrParamString(66)) > 0
        ' ------------------------------------------------------------

        ' ------- Check If TurnOver ----------------------------------
        '' If Turn-Over is to be discplayed
        IsVendorTurnOver = bVendorTurnOverAmount OrElse bVendorTurnOverPage

        '' If Vendor is part of hierarchy
        If IsVendorTurnOver Then IsVendorTurnOver = (Val(strXValueIdx(0)) = 11 OrElse Val(strXValueIdx(1)) = 11 OrElse Val(strXValueIdx(2)) = 11)

        '' If Yearly and Aligned to Fixcal Year
        If IsVendorTurnOver AndAlso (Val(arrParamString(25)) = 11 OrElse blnConsolidated) Then
            colFinYr = MISReportFx.CommonFxn.GetFiscalYear(arrParamString(2))
            dtSome = MISReportFx.CommonFxn.DateCheck.GetStringToDate(colFinYr.Item(4), MISReportFx.DateFormat)
            IsVendorTurnOver = (dtSome.Day = dtDate1.Day AndAlso dtSome.Month = dtDate1.Month)
            If blnConsolidated Then
                dtSome = MISReportFx.CommonFxn.DateCheck.GetStringToDate(colFinYr.Item(5), MISReportFx.DateFormat)
                IsVendorTurnOver = (dtSome.Day = dtDate2.Day AndAlso dtSome.Month = dtDate2.Month)
            End If
        End If

        If Not IsVendorTurnOver Then bVendorTurnOverAmount = False : bVendorTurnOverPage = False
        ' ------------------------------------------------------------

        ' ------- Check If TurnOver ----------------------------------
        iRightMostColumn = 0
        If Not bVendorTurnOverPage Then iRightMostColumn = 1
        If Not bVendorTurnOverAmount AndAlso Not bVendorTurnOverPage Then iRightMostColumn = 2
        If Not bClaimPage AndAlso Not bVendorTurnOverAmount AndAlso Not bVendorTurnOverPage Then iRightMostColumn = 3
        If Not bClaimAmount AndAlso Not bClaimPage AndAlso Not bVendorTurnOverAmount AndAlso Not bVendorTurnOverPage Then iRightMostColumn = 4
        If Not bOnTimePage AndAlso Not bClaimAmount AndAlso Not bClaimPage AndAlso Not bVendorTurnOverAmount AndAlso Not bVendorTurnOverPage Then iRightMostColumn = 5
        If Not bOnTimeAmount AndAlso Not bOnTimePage AndAlso Not bClaimAmount AndAlso Not bClaimPage AndAlso Not bVendorTurnOverAmount AndAlso Not bVendorTurnOverPage Then iRightMostColumn = 6
        ' ------------------------------------------------------------
        ' =========================================================================================================
    End Sub

    Public Sub GenerateMISReport()
        Dim strQry As String

        strQry = ""
        ' ============== Fetch Data ======================================================================
        MISReportFx.ProcessMessage = "Retrieving Data.."

        ' -- Execute Query ----------------------------------------------
        Try
            strQry = BuildVendorPerformanceQuery()
            ds = MISReportFx.CommonFxn.GetData(strQry)
            dtTemp = ds.Tables(0)

            If blnConsolidated Then
                'dtCol = dtTemp.Select("1=2").CopyToDataTable()
                dtCol = New DataTable()
            Else
                dtCol = dtTemp.DefaultView.ToTable(True, "YDateStart", "YDateEnd")
                dtCol.DefaultView.Sort = "YDateStart DESC"
                dtCol = dtCol.DefaultView.ToTable()
            End If

            ''If IsNothing(dtCol) Then dtCol = New DataTable()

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
        GenerateSummary(MISReportFx.OpenMode)
        ' ---------------------------------------------------------------

        ' -- Build Selection Criteria String -------------------------------
        strValue = BuildSelectionCriteriaMIS()
        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        ' ------------------------------------------------------------------

    End Sub

#Region " Summary & Statistics "
    Private Sub GenerateSummary(ByVal intMode As Integer)
        ' -- Format Report ----------------------------------------------
        Dim i, k, intT1Count, intT2Count, intGroup2Count, intGroup3Count As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strAnchorDetail, strGroupString As String
        Dim blnGroup1Printed, blnGroup2Printed As Boolean

        Dim dblVal As Double
        Dim dblT3Shipped(), dblT3ShippedQ(), dblT3ShippedC(), dblT3Open(), dblT3OpenQ(), dblT3OpenC(), _
            dblT3Total(), dblT3TotalQ(), dblT3TotalC(), dblT3OnTime(), dblT3OnTimeQ(), dblT3OnTimeC(), dblT3Claim(), dblT3TurnOver() As Double
        Dim dblT2Shipped(), dblT2ShippedQ(), dblT2ShippedC(), dblT2Open(), dblT2OpenQ(), dblT2OpenC(), _
            dblT2Total(), dblT2TotalQ(), dblT2TotalC(), dblT2OnTime(), dblT2OnTimeQ(), dblT2OnTimeC(), dblT2Claim(), dblT2TurnOver() As Double
        Dim dblT1Shipped(), dblT1ShippedQ(), dblT1ShippedC(), dblT1Open(), dblT1OpenQ(), dblT1OpenC(), _
            dblT1Total(), dblT1TotalQ(), dblT1TotalC(), dblT1OnTime(), dblT1OnTimeQ(), dblT1OnTimeC(), dblT1Claim(), dblT1TurnOver() As Double
        Dim dblGShipped(), dblGShippedQ(), dblGShippedC(), dblGOpen(), dblGOpenQ(), dblGOpenC(), _
            dblGTotal(), dblGTotalQ(), dblGTotalC(), dblGOnTime(), dblGOnTimeQ(), dblGOnTimeC(), dblGClaim(), dblGTurnOver() As Double
        Dim drCol() As DataRow

        FormatReportColumn(intMode)

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 AndAlso InStr("__6__8__", "_" & Val(intMode) & "_") < 1 Then
            MISReportFx.PutValue(intMode, "<tr>")
            MISReportFx.PutValue(intMode, "<td align='Middle' colspan='" & (intTotalColumn + 3) & "' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(intMode, "</tr>")
            MISReportFx.PutValue(intMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------


        i = 0 : ReDim dblGClaim(dtCol.Rows.Count) : ReDim dblGTurnOver(dtCol.Rows.Count)
        ReDim dblGShipped(dtCol.Rows.Count) : ReDim dblGShippedQ(dtCol.Rows.Count) : ReDim dblGShippedC(dtCol.Rows.Count)
        ReDim dblGOpen(dtCol.Rows.Count) : ReDim dblGOpenQ(dtCol.Rows.Count) : ReDim dblGOpenC(dtCol.Rows.Count)
        ReDim dblGTotal(dtCol.Rows.Count) : ReDim dblGTotalQ(dtCol.Rows.Count) : ReDim dblGTotalC(dtCol.Rows.Count)
        ReDim dblGOnTime(dtCol.Rows.Count) : ReDim dblGOnTimeQ(dtCol.Rows.Count) : ReDim dblGOnTimeC(dtCol.Rows.Count)

        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : blnGroup1Printed = False
            intT1Count = 0 : ReDim dblT1Claim(dtCol.Rows.Count) : ReDim dblT1TurnOver(dtCol.Rows.Count)
            ReDim dblT1Shipped(dtCol.Rows.Count) : ReDim dblT1ShippedQ(dtCol.Rows.Count) : ReDim dblT1ShippedC(dtCol.Rows.Count)
            ReDim dblT1Open(dtCol.Rows.Count) : ReDim dblT1OpenQ(dtCol.Rows.Count) : ReDim dblT1OpenC(dtCol.Rows.Count)
            ReDim dblT1Total(dtCol.Rows.Count) : ReDim dblT1TotalQ(dtCol.Rows.Count) : ReDim dblT1TotalC(dtCol.Rows.Count)
            ReDim dblT1OnTime(dtCol.Rows.Count) : ReDim dblT1OnTimeQ(dtCol.Rows.Count) : ReDim dblT1OnTimeC(dtCol.Rows.Count)
            intGroup2Count = dtTemp.Select("GroupID1 = '" & strGroupID1 & "'").Length

            ' ---- Initialize Vendor Turn-Over ----------------------------
            If IsVendorTurnOver AndAlso Val(strXValueIdx(0)) = 11 And Trim(strGroupID1) <> "" Then
                If blnConsolidated Then
                    dblVal = GetTurnOver(MISReportFx.CommonFxn.DateCheck.DateToString(dtDate1), strGroupID1)
                    dblT1TurnOver(dtCol.Rows.Count) = Val(dblT1TurnOver(dtCol.Rows.Count)) + dblVal
                    'dblGTurnOver(dtCol.Rows.Count) = Val(dblGTurnOver(dtCol.Rows.Count)) + dblVal
                Else
                    For k = 0 To dtCol.Rows.Count - 1
                        dblVal = GetTurnOver(MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart")), strGroupID1)
                        dblT1TurnOver(k) = Val(dblT1TurnOver(k)) + dblVal
                        dblT1TurnOver(dtCol.Rows.Count) = Val(dblT1TurnOver(dtCol.Rows.Count)) + dblVal
                        'dblGTurnOver(k) = Val(dblGTurnOver(k)) + dblVal
                        'dblGTurnOver(dtCol.Rows.Count) = Val(dblGTurnOver(dtCol.Rows.Count)) + dblVal
                    Next
                End If
            End If
            ' -------------------------------------------------------------

            Do While i < dtTemp.Rows.Count AndAlso Trim(strGroupID1) = Trim(dtTemp.Rows(i).Item("GroupID1"))            ' Group 2 Loop
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : blnGroup2Printed = False
                intT2Count = 0 : ReDim dblT2Claim(dtCol.Rows.Count) : ReDim dblT2TurnOver(dtCol.Rows.Count)
                ReDim dblT2Shipped(dtCol.Rows.Count) : ReDim dblT2ShippedQ(dtCol.Rows.Count) : ReDim dblT2ShippedC(dtCol.Rows.Count)
                ReDim dblT2Open(dtCol.Rows.Count) : ReDim dblT2OpenQ(dtCol.Rows.Count) : ReDim dblT2OpenC(dtCol.Rows.Count)
                ReDim dblT2Total(dtCol.Rows.Count) : ReDim dblT2TotalQ(dtCol.Rows.Count) : ReDim dblT2TotalC(dtCol.Rows.Count)
                ReDim dblT2OnTime(dtCol.Rows.Count) : ReDim dblT2OnTimeQ(dtCol.Rows.Count) : ReDim dblT2OnTimeC(dtCol.Rows.Count)
                intGroup3Count = dtTemp.Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ").Length

                ' ---- Initialize Vendor Turn-Over ----------------------------
                If IsVendorTurnOver AndAlso Val(strXValueIdx(1)) = 11 And Trim(strGroupID2) <> "" Then
                    If blnConsolidated Then
                        dblVal = GetTurnOver(MISReportFx.CommonFxn.DateCheck.DateToString(dtDate1), strGroupID2)
                        dblT2TurnOver(dtCol.Rows.Count) = Val(dblT2TurnOver(dtCol.Rows.Count)) + dblVal
                        'dblT1TurnOver(dtCol.Rows.Count) = Val(dblT1TurnOver(dtCol.Rows.Count)) + dblVal
                        'dblGTurnOver(dtCol.Rows.Count) = Val(dblGTurnOver(dtCol.Rows.Count)) + dblVal
                    Else
                        For k = 0 To dtCol.Rows.Count - 1
                            dblVal = GetTurnOver(MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart")), strGroupID2)
                            dblT2TurnOver(k) = Val(dblT2TurnOver(k)) + dblVal
                            dblT2TurnOver(dtCol.Rows.Count) = Val(dblT2TurnOver(dtCol.Rows.Count)) + dblVal
                            'dblT1TurnOver(k) = Val(dblT1TurnOver(k)) + dblVal
                            'dblT1TurnOver(dtCol.Rows.Count) = Val(dblT1TurnOver(dtCol.Rows.Count)) + dblVal
                            'dblGTurnOver(k) = Val(dblGTurnOver(k)) + dblVal
                            'dblGTurnOver(dtCol.Rows.Count) = Val(dblGTurnOver(dtCol.Rows.Count)) + dblVal
                        Next
                    End If
                End If
                ' -------------------------------------------------------------

                While i < dtTemp.Rows.Count AndAlso Trim(strGroupID1) = Trim(dtTemp.Rows(i).Item("GroupID1")) AndAlso Trim(strGroupID2) = Trim(dtTemp.Rows(i).Item("GroupID2"))     ' Detail Loop
                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))
                    ReDim dblT3Claim(dtCol.Rows.Count) : ReDim dblT3TurnOver(dtCol.Rows.Count)
                    ReDim dblT3Shipped(dtCol.Rows.Count) : ReDim dblT3ShippedQ(dtCol.Rows.Count) : ReDim dblT3ShippedC(dtCol.Rows.Count)
                    ReDim dblT3Open(dtCol.Rows.Count) : ReDim dblT3OpenQ(dtCol.Rows.Count) : ReDim dblT3OpenC(dtCol.Rows.Count)
                    ReDim dblT3Total(dtCol.Rows.Count) : ReDim dblT3TotalQ(dtCol.Rows.Count) : ReDim dblT3TotalC(dtCol.Rows.Count)
                    ReDim dblT3OnTime(dtCol.Rows.Count) : ReDim dblT3OnTimeQ(dtCol.Rows.Count) : ReDim dblT3OnTimeC(dtCol.Rows.Count)

                    ' ---- Get Values into Variables ------------------------------------------
                    If blnConsolidated Then
                        If IsVendorTurnOver AndAlso Val(strXValueIdx(2)) = 11 And Trim(strGroupID3) <> "" Then
                            dblVal = GetTurnOver(MISReportFx.CommonFxn.DateCheck.DateToString(dtDate1), strGroupID3)
                            dblT3TurnOver(dtCol.Rows.Count) = Val(dblT3TurnOver(dtCol.Rows.Count)) + dblVal
                            'dblT2TurnOver(dtCol.Rows.Count) = Val(dblT2TurnOver(dtCol.Rows.Count)) + dblVal
                            'dblT1TurnOver(dtCol.Rows.Count) = Val(dblT1TurnOver(dtCol.Rows.Count)) + dblVal
                            'dblGTurnOver(dtCol.Rows.Count) = Val(dblGTurnOver(dtCol.Rows.Count)) + dblVal
                        End If

                        drCol = dtTemp.Select(" GroupID1 = '" & Trim(strGroupID1) & "' " _
                            & " And GroupID2 = '" & Trim(strGroupID2) & "' And GroupID3 = '" & Trim(strGroupID3) & "' ")
                        If drCol.Length > 0 Then

                            dblVal = Val(drCol(0).Item("ShippedValue"))
                            dblT3Shipped(dtCol.Rows.Count) = Val(dblT3Shipped(dtCol.Rows.Count)) + dblVal
                            dblT2Shipped(dtCol.Rows.Count) = Val(dblT2Shipped(dtCol.Rows.Count)) + dblVal
                            dblT1Shipped(dtCol.Rows.Count) = Val(dblT1Shipped(dtCol.Rows.Count)) + dblVal
                            dblGShipped(dtCol.Rows.Count) = Val(dblGShipped(dtCol.Rows.Count)) + dblVal

                            dblVal = Val(drCol(0).Item("ShippedQty"))
                            dblT3ShippedQ(dtCol.Rows.Count) = Val(dblT3ShippedQ(dtCol.Rows.Count)) + dblVal
                            dblT2ShippedQ(dtCol.Rows.Count) = Val(dblT2ShippedQ(dtCol.Rows.Count)) + dblVal
                            dblT1ShippedQ(dtCol.Rows.Count) = Val(dblT1ShippedQ(dtCol.Rows.Count)) + dblVal
                            dblGShippedQ(dtCol.Rows.Count) = Val(dblGShippedQ(dtCol.Rows.Count)) + dblVal

                            dblVal = Val(drCol(0).Item("ShippedCount"))
                            dblT3ShippedC(dtCol.Rows.Count) = Val(dblT3ShippedC(dtCol.Rows.Count)) + dblVal
                            dblT2ShippedC(dtCol.Rows.Count) = Val(dblT2ShippedC(dtCol.Rows.Count)) + dblVal
                            dblT1ShippedC(dtCol.Rows.Count) = Val(dblT1ShippedC(dtCol.Rows.Count)) + dblVal
                            dblGShippedC(dtCol.Rows.Count) = Val(dblGShippedC(dtCol.Rows.Count)) + dblVal

                            dblVal = Val(drCol(0).Item("OpenValue"))
                            dblT3Open(dtCol.Rows.Count) = Val(dblT3Open(dtCol.Rows.Count)) + dblVal
                            dblT2Open(dtCol.Rows.Count) = Val(dblT2Open(dtCol.Rows.Count)) + dblVal
                            dblT1Open(dtCol.Rows.Count) = Val(dblT1Open(dtCol.Rows.Count)) + dblVal
                            dblGOpen(dtCol.Rows.Count) = Val(dblGOpen(dtCol.Rows.Count)) + dblVal

                            dblVal = Val(drCol(0).Item("OpenQty"))
                            dblT3OpenQ(dtCol.Rows.Count) = Val(dblT3OpenQ(dtCol.Rows.Count)) + dblVal
                            dblT2OpenQ(dtCol.Rows.Count) = Val(dblT2OpenQ(dtCol.Rows.Count)) + dblVal
                            dblT1OpenQ(dtCol.Rows.Count) = Val(dblT1OpenQ(dtCol.Rows.Count)) + dblVal
                            dblGOpenQ(dtCol.Rows.Count) = Val(dblGOpenQ(dtCol.Rows.Count)) + dblVal

                            dblVal = Val(drCol(0).Item("OpenCount"))
                            dblT3OpenC(dtCol.Rows.Count) = Val(dblT3OpenC(dtCol.Rows.Count)) + dblVal
                            dblT2OpenC(dtCol.Rows.Count) = Val(dblT2OpenC(dtCol.Rows.Count)) + dblVal
                            dblT1OpenC(dtCol.Rows.Count) = Val(dblT1OpenC(dtCol.Rows.Count)) + dblVal
                            dblGOpenC(dtCol.Rows.Count) = Val(dblGOpenC(dtCol.Rows.Count)) + dblVal

                            dblVal = Val(drCol(0).Item("TotalValue"))
                            dblT3Total(dtCol.Rows.Count) = Val(dblT3Total(dtCol.Rows.Count)) + dblVal
                            dblT2Total(dtCol.Rows.Count) = Val(dblT2Total(dtCol.Rows.Count)) + dblVal
                            dblT1Total(dtCol.Rows.Count) = Val(dblT1Total(dtCol.Rows.Count)) + dblVal
                            dblGTotal(dtCol.Rows.Count) = Val(dblGTotal(dtCol.Rows.Count)) + dblVal

                            dblVal = Val(drCol(0).Item("TotalQty"))
                            dblT3TotalQ(dtCol.Rows.Count) = Val(dblT3TotalQ(dtCol.Rows.Count)) + dblVal
                            dblT2TotalQ(dtCol.Rows.Count) = Val(dblT2TotalQ(dtCol.Rows.Count)) + dblVal
                            dblT1TotalQ(dtCol.Rows.Count) = Val(dblT1TotalQ(dtCol.Rows.Count)) + dblVal
                            dblGTotalQ(dtCol.Rows.Count) = Val(dblGTotalQ(dtCol.Rows.Count)) + dblVal

                            dblVal = Val(drCol(0).Item("TotalCount"))
                            dblT3TotalC(dtCol.Rows.Count) = Val(dblT3TotalC(dtCol.Rows.Count)) + dblVal
                            dblT2TotalC(dtCol.Rows.Count) = Val(dblT2TotalC(dtCol.Rows.Count)) + dblVal
                            dblT1TotalC(dtCol.Rows.Count) = Val(dblT1TotalC(dtCol.Rows.Count)) + dblVal
                            dblGTotalC(dtCol.Rows.Count) = Val(dblGTotalC(dtCol.Rows.Count)) + dblVal

                            dblVal = Val(drCol(0).Item("OnTimeValue"))
                            dblT3OnTime(dtCol.Rows.Count) = Val(dblT3OnTime(dtCol.Rows.Count)) + dblVal
                            dblT2OnTime(dtCol.Rows.Count) = Val(dblT2OnTime(dtCol.Rows.Count)) + dblVal
                            dblT1OnTime(dtCol.Rows.Count) = Val(dblT1OnTime(dtCol.Rows.Count)) + dblVal
                            dblGOnTime(dtCol.Rows.Count) = Val(dblGOnTime(dtCol.Rows.Count)) + dblVal

                            dblVal = Val(drCol(0).Item("OnTimeQty"))
                            dblT3OnTimeQ(dtCol.Rows.Count) = Val(dblT3OnTimeQ(dtCol.Rows.Count)) + dblVal
                            dblT2OnTimeQ(dtCol.Rows.Count) = Val(dblT2OnTimeQ(dtCol.Rows.Count)) + dblVal
                            dblT1OnTimeQ(dtCol.Rows.Count) = Val(dblT1OnTimeQ(dtCol.Rows.Count)) + dblVal
                            dblGOnTimeQ(dtCol.Rows.Count) = Val(dblGOnTimeQ(dtCol.Rows.Count)) + dblVal

                            dblVal = Val(drCol(0).Item("OnTimeCount"))
                            dblT3OnTimeC(dtCol.Rows.Count) = Val(dblT3OnTimeC(dtCol.Rows.Count)) + dblVal
                            dblT2OnTimeC(dtCol.Rows.Count) = Val(dblT2OnTimeC(dtCol.Rows.Count)) + dblVal
                            dblT1OnTimeC(dtCol.Rows.Count) = Val(dblT1OnTimeC(dtCol.Rows.Count)) + dblVal
                            dblGOnTimeC(dtCol.Rows.Count) = Val(dblGOnTimeC(dtCol.Rows.Count)) + dblVal

                            dblVal = Val(drCol(0).Item("ClaimValue"))
                            dblT3Claim(dtCol.Rows.Count) = Val(dblT3Claim(dtCol.Rows.Count)) + dblVal
                            dblT2Claim(dtCol.Rows.Count) = Val(dblT2Claim(dtCol.Rows.Count)) + dblVal
                            dblT1Claim(dtCol.Rows.Count) = Val(dblT1Claim(dtCol.Rows.Count)) + dblVal
                            dblGClaim(dtCol.Rows.Count) = Val(dblGClaim(dtCol.Rows.Count)) + dblVal
                        End If
                    Else
                        For k = 0 To dtCol.Rows.Count - 1
                            If IsVendorTurnOver AndAlso Val(strXValueIdx(2)) = 11 And Trim(strGroupID3) <> "" Then
                                dblVal = GetTurnOver(MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart")), strGroupID3)
                                dblT3TurnOver(k) = Val(dblT3TurnOver(k)) + dblVal
                                dblT3TurnOver(dtCol.Rows.Count) = Val(dblT3TurnOver(dtCol.Rows.Count)) + dblVal
                                'dblT2TurnOver(k) = Val(dblT2TurnOver(k)) + dblVal
                                'dblT2TurnOver(dtCol.Rows.Count) = Val(dblT2TurnOver(dtCol.Rows.Count)) + dblVal
                                'dblT1TurnOver(k) = Val(dblT1TurnOver(k)) + dblVal
                                'dblT1TurnOver(dtCol.Rows.Count) = Val(dblT1TurnOver(dtCol.Rows.Count)) + dblVal
                                'dblGTurnOver(k) = Val(dblGTurnOver(k)) + dblVal
                                'dblGTurnOver(dtCol.Rows.Count) = Val(dblGTurnOver(dtCol.Rows.Count)) + dblVal
                            End If

                            drCol = dtTemp.Select(" GroupID1 = '" & Trim(strGroupID1) & "' " _
                                & " And GroupID2 = '" & Trim(strGroupID2) & "' And GroupID3 = '" & Trim(strGroupID3) & "' " _
                                & " And YDateStart = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart")) & "' " _
                                & " And YDateEnd = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd")) & "' ")
                            If drCol.Length > 0 Then

                                dblVal = Val(drCol(0).Item("ShippedValue"))
                                dblT3Shipped(k) = Val(dblT3Shipped(k)) + dblVal : dblT3Shipped(dtCol.Rows.Count) = Val(dblT3Shipped(dtCol.Rows.Count)) + dblVal
                                dblT2Shipped(k) = Val(dblT2Shipped(k)) + dblVal : dblT2Shipped(dtCol.Rows.Count) = Val(dblT2Shipped(dtCol.Rows.Count)) + dblVal
                                dblT1Shipped(k) = Val(dblT1Shipped(k)) + dblVal : dblT1Shipped(dtCol.Rows.Count) = Val(dblT1Shipped(dtCol.Rows.Count)) + dblVal
                                dblGShipped(k) = Val(dblGShipped(k)) + dblVal : dblGShipped(dtCol.Rows.Count) = Val(dblGShipped(dtCol.Rows.Count)) + dblVal

                                dblVal = Val(drCol(0).Item("ShippedQty"))
                                dblT3ShippedQ(k) = Val(dblT3ShippedQ(k)) + dblVal : dblT3ShippedQ(dtCol.Rows.Count) = Val(dblT3ShippedQ(dtCol.Rows.Count)) + dblVal
                                dblT2ShippedQ(k) = Val(dblT2ShippedQ(k)) + dblVal : dblT2ShippedQ(dtCol.Rows.Count) = Val(dblT2ShippedQ(dtCol.Rows.Count)) + dblVal
                                dblT1ShippedQ(k) = Val(dblT1ShippedQ(k)) + dblVal : dblT1ShippedQ(dtCol.Rows.Count) = Val(dblT1ShippedQ(dtCol.Rows.Count)) + dblVal
                                dblGShippedQ(k) = Val(dblGShippedQ(k)) + dblVal : dblGShippedQ(dtCol.Rows.Count) = Val(dblGShippedQ(dtCol.Rows.Count)) + dblVal

                                dblVal = Val(drCol(0).Item("ShippedCount"))
                                dblT3ShippedC(k) = Val(dblT3ShippedC(k)) + dblVal : dblT3ShippedC(dtCol.Rows.Count) = Val(dblT3ShippedC(dtCol.Rows.Count)) + dblVal
                                dblT2ShippedC(k) = Val(dblT2ShippedC(k)) + dblVal : dblT2ShippedC(dtCol.Rows.Count) = Val(dblT2ShippedC(dtCol.Rows.Count)) + dblVal
                                dblT1ShippedC(k) = Val(dblT1ShippedC(k)) + dblVal : dblT1ShippedC(dtCol.Rows.Count) = Val(dblT1ShippedC(dtCol.Rows.Count)) + dblVal
                                dblGShippedC(k) = Val(dblGShippedC(k)) + dblVal : dblGShippedC(dtCol.Rows.Count) = Val(dblGShippedC(dtCol.Rows.Count)) + dblVal

                                dblVal = Val(drCol(0).Item("OpenValue"))
                                dblT3Open(k) = Val(dblT3Open(k)) + dblVal : dblT3Open(dtCol.Rows.Count) = Val(dblT3Open(dtCol.Rows.Count)) + dblVal
                                dblT2Open(k) = Val(dblT2Open(k)) + dblVal : dblT2Open(dtCol.Rows.Count) = Val(dblT2Open(dtCol.Rows.Count)) + dblVal
                                dblT1Open(k) = Val(dblT1Open(k)) + dblVal : dblT1Open(dtCol.Rows.Count) = Val(dblT1Open(dtCol.Rows.Count)) + dblVal
                                dblGOpen(k) = Val(dblGOpen(k)) + dblVal : dblGOpen(dtCol.Rows.Count) = Val(dblGOpen(dtCol.Rows.Count)) + dblVal

                                dblVal = Val(drCol(0).Item("OpenQty"))
                                dblT3OpenQ(k) = Val(dblT3OpenQ(k)) + dblVal : dblT3OpenQ(dtCol.Rows.Count) = Val(dblT3OpenQ(dtCol.Rows.Count)) + dblVal
                                dblT2OpenQ(k) = Val(dblT2OpenQ(k)) + dblVal : dblT2OpenQ(dtCol.Rows.Count) = Val(dblT2OpenQ(dtCol.Rows.Count)) + dblVal
                                dblT1OpenQ(k) = Val(dblT1OpenQ(k)) + dblVal : dblT1OpenQ(dtCol.Rows.Count) = Val(dblT1OpenQ(dtCol.Rows.Count)) + dblVal
                                dblGOpenQ(k) = Val(dblGOpenQ(k)) + dblVal : dblGOpenQ(dtCol.Rows.Count) = Val(dblGOpenQ(dtCol.Rows.Count)) + dblVal

                                dblVal = Val(drCol(0).Item("OpenCount"))
                                dblT3OpenC(k) = Val(dblT3OpenC(k)) + dblVal : dblT3OpenC(dtCol.Rows.Count) = Val(dblT3OpenC(dtCol.Rows.Count)) + dblVal
                                dblT2OpenC(k) = Val(dblT2OpenC(k)) + dblVal : dblT2OpenC(dtCol.Rows.Count) = Val(dblT2OpenC(dtCol.Rows.Count)) + dblVal
                                dblT1OpenC(k) = Val(dblT1OpenC(k)) + dblVal : dblT1OpenC(dtCol.Rows.Count) = Val(dblT1OpenC(dtCol.Rows.Count)) + dblVal
                                dblGOpenC(k) = Val(dblGOpenC(k)) + dblVal : dblGOpenC(dtCol.Rows.Count) = Val(dblGOpenC(dtCol.Rows.Count)) + dblVal

                                dblVal = Val(drCol(0).Item("TotalValue"))
                                dblT3Total(k) = Val(dblT3Total(k)) + dblVal : dblT3Total(dtCol.Rows.Count) = Val(dblT3Total(dtCol.Rows.Count)) + dblVal
                                dblT2Total(k) = Val(dblT2Total(k)) + dblVal : dblT2Total(dtCol.Rows.Count) = Val(dblT2Total(dtCol.Rows.Count)) + dblVal
                                dblT1Total(k) = Val(dblT1Total(k)) + dblVal : dblT1Total(dtCol.Rows.Count) = Val(dblT1Total(dtCol.Rows.Count)) + dblVal
                                dblGTotal(k) = Val(dblGTotal(k)) + dblVal : dblGTotal(dtCol.Rows.Count) = Val(dblGTotal(dtCol.Rows.Count)) + dblVal

                                dblVal = Val(drCol(0).Item("TotalQty"))
                                dblT3TotalQ(k) = Val(dblT3TotalQ(k)) + dblVal : dblT3TotalQ(dtCol.Rows.Count) = Val(dblT3TotalQ(dtCol.Rows.Count)) + dblVal
                                dblT2TotalQ(k) = Val(dblT2TotalQ(k)) + dblVal : dblT2TotalQ(dtCol.Rows.Count) = Val(dblT2TotalQ(dtCol.Rows.Count)) + dblVal
                                dblT1TotalQ(k) = Val(dblT1TotalQ(k)) + dblVal : dblT1TotalQ(dtCol.Rows.Count) = Val(dblT1TotalQ(dtCol.Rows.Count)) + dblVal
                                dblGTotalQ(k) = Val(dblGTotalQ(k)) + dblVal : dblGTotalQ(dtCol.Rows.Count) = Val(dblGTotalQ(dtCol.Rows.Count)) + dblVal

                                dblVal = Val(drCol(0).Item("TotalCount"))
                                dblT3TotalC(k) = Val(dblT3TotalC(k)) + dblVal : dblT3TotalC(dtCol.Rows.Count) = Val(dblT3TotalC(dtCol.Rows.Count)) + dblVal
                                dblT2TotalC(k) = Val(dblT2TotalC(k)) + dblVal : dblT2TotalC(dtCol.Rows.Count) = Val(dblT2TotalC(dtCol.Rows.Count)) + dblVal
                                dblT1TotalC(k) = Val(dblT1TotalC(k)) + dblVal : dblT1TotalC(dtCol.Rows.Count) = Val(dblT1TotalC(dtCol.Rows.Count)) + dblVal
                                dblGTotalC(k) = Val(dblGTotalC(k)) + dblVal : dblGTotalC(dtCol.Rows.Count) = Val(dblGTotalC(dtCol.Rows.Count)) + dblVal

                                dblVal = Val(drCol(0).Item("OnTimeValue"))
                                dblT3OnTime(k) = Val(dblT3OnTime(k)) + dblVal : dblT3OnTime(dtCol.Rows.Count) = Val(dblT3OnTime(dtCol.Rows.Count)) + dblVal
                                dblT2OnTime(k) = Val(dblT2OnTime(k)) + dblVal : dblT2OnTime(dtCol.Rows.Count) = Val(dblT2OnTime(dtCol.Rows.Count)) + dblVal
                                dblT1OnTime(k) = Val(dblT1OnTime(k)) + dblVal : dblT1OnTime(dtCol.Rows.Count) = Val(dblT1OnTime(dtCol.Rows.Count)) + dblVal
                                dblGOnTime(k) = Val(dblGOnTime(k)) + dblVal : dblGOnTime(dtCol.Rows.Count) = Val(dblGOnTime(dtCol.Rows.Count)) + dblVal

                                dblVal = Val(drCol(0).Item("OnTimeQty"))
                                dblT3OnTimeQ(k) = Val(dblT3OnTimeQ(k)) + dblVal : dblT3OnTimeQ(dtCol.Rows.Count) = Val(dblT3OnTimeQ(dtCol.Rows.Count)) + dblVal
                                dblT2OnTimeQ(k) = Val(dblT2OnTimeQ(k)) + dblVal : dblT2OnTimeQ(dtCol.Rows.Count) = Val(dblT2OnTimeQ(dtCol.Rows.Count)) + dblVal
                                dblT1OnTimeQ(k) = Val(dblT1OnTimeQ(k)) + dblVal : dblT1OnTimeQ(dtCol.Rows.Count) = Val(dblT1OnTimeQ(dtCol.Rows.Count)) + dblVal
                                dblGOnTimeQ(k) = Val(dblGOnTimeQ(k)) + dblVal : dblGOnTimeQ(dtCol.Rows.Count) = Val(dblGOnTimeQ(dtCol.Rows.Count)) + dblVal

                                dblVal = Val(drCol(0).Item("OnTimeCount"))
                                dblT3OnTimeC(k) = Val(dblT3OnTimeC(k)) + dblVal : dblT3OnTimeC(dtCol.Rows.Count) = Val(dblT3OnTimeC(dtCol.Rows.Count)) + dblVal
                                dblT2OnTimeC(k) = Val(dblT2OnTimeC(k)) + dblVal : dblT2OnTimeC(dtCol.Rows.Count) = Val(dblT2OnTimeC(dtCol.Rows.Count)) + dblVal
                                dblT1OnTimeC(k) = Val(dblT1OnTimeC(k)) + dblVal : dblT1OnTimeC(dtCol.Rows.Count) = Val(dblT1OnTimeC(dtCol.Rows.Count)) + dblVal
                                dblGOnTimeC(k) = Val(dblGOnTimeC(k)) + dblVal : dblGOnTimeC(dtCol.Rows.Count) = Val(dblGOnTimeC(dtCol.Rows.Count)) + dblVal

                                dblVal = Val(drCol(0).Item("ClaimValue"))
                                dblT3Claim(k) = Val(dblT3Claim(k)) + dblVal : dblT3Claim(dtCol.Rows.Count) = Val(dblT3Claim(dtCol.Rows.Count)) + dblVal
                                dblT2Claim(k) = Val(dblT2Claim(k)) + dblVal : dblT2Claim(dtCol.Rows.Count) = Val(dblT2Claim(dtCol.Rows.Count)) + dblVal
                                dblT1Claim(k) = Val(dblT1Claim(k)) + dblVal : dblT1Claim(dtCol.Rows.Count) = Val(dblT1Claim(dtCol.Rows.Count)) + dblVal
                                dblGClaim(k) = Val(dblGClaim(k)) + dblVal : dblGClaim(dtCol.Rows.Count) = Val(dblGClaim(dtCol.Rows.Count)) + dblVal
                            End If
                        Next
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 1 -----------------------------------------------
                    If Trim(strGroupID1) <> "" And Not blnGroup1Printed Then
                        MISReportFx.PutValue(intMode, "<tr class='yellow'>")
                        MISReportFx.PutValue(intMode, "<td colspan='3' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver questext2 Bold'>" & Trim(strGroupName1) & "</td>")
                        MISReportFx.PutValue(intMode, "<td align='left' valign='top' colspan='" & intTotalColumn & "' class='BorderRightSilver BorderTopSilver questext2 Bold'>&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "</tr>")
                        blnGroup1Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 2 -----------------------------------------------
                    If Trim(strGroupID2) <> "" And Not blnGroup2Printed And intGroup3Count > 1 Then
                        MISReportFx.PutValue(intMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                        MISReportFx.PutValue(intMode, "<td align='left' valign='top' class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td colspan='2' align='left' valign='top' class='BorderRight " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>" & Trim(strGroupName2) & "</td>")
                        MISReportFx.PutValue(intMode, "<td align='left' valign='top' colspan='" & intTotalColumn & "' class='BorderRightSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "</tr>")
                        blnGroup2Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Details ------------------------------------------------------
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3)
                    strAnchorDetail = GetAnchorString(strGroupString, intReportLevel > 2, AnchorType.Total)

                    MISReportFx.PutValue(intMode, "<tr>")
                    If intGroup3Count > 1 Then
                        MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questext2'>" & strAnchorDetail & IIf(Trim(dtTemp.Rows(i).Item("GroupID3")) = "", Trim(dtTemp.Rows(i).Item("GroupName2")), Trim(dtTemp.Rows(i).Item("GroupName3"))) & "</a>&nbsp;</td>")
                    Else
                        MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(intMode, "<td colspan='2' width='38%' align='left' valign='top' class='" & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strAnchorDetail _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName2"))) _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "" Or Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", " - ") _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName3"))) _
                            & "</a>&nbsp;</td>")
                    End If

                    PrintSummaryRow(dblT3Shipped, dblT3ShippedQ, dblT3ShippedC, dblT3Open, dblT3OpenQ, dblT3OpenC, _
                                    dblT3Total, dblT3TotalQ, dblT3TotalC, dblT3OnTime, dblT3OnTimeQ, dblT3OnTimeC, dblT3Claim, _
                                    IIf(intGroup2Count < 2 AndAlso Val(dblT1TurnOver(dtCol.Rows.Count)) > 0, dblT1TurnOver, IIf(intGroup3Count < 2 AndAlso Val(dblT2TurnOver(dtCol.Rows.Count)) > 0, dblT2TurnOver, dblT3TurnOver)), _
                                    strGroupID3, strGroupString, IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop"))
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
                    strAnchorDetail = GetAnchorString(strGroupString, intReportLevel > 2, AnchorType.Total)

                    MISReportFx.PutValue(intMode, "<tr " & IIf(intReportLevel < 3, "class='yellow Bold'", "") & ">")
                    MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(intMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchorDetail & "Sub Total</a>&nbsp;</td>")

                    PrintSummaryRow(dblT2Shipped, dblT2ShippedQ, dblT2ShippedC, dblT2Open, dblT2OpenQ, dblT2OpenC, _
                                    dblT2Total, dblT2TotalQ, dblT2TotalC, dblT2OnTime, dblT2OnTimeQ, dblT2OnTimeC, dblT2Claim, dblT2TurnOver, _
                                    strGroupID2, strGroupString, IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop"))
                    MISReportFx.PutValue(intMode, "</tr>")
                End If

                intT1Count += 1
                ' -------------------------------------------------------------------------
            Loop       ' Group Loop
            ' ---- Print Group 1 Footer - Totals --------------------------------------
            If Trim(strGroupName1) <> "" And intT1Count > 1 Then
                strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1)
                strAnchorDetail = GetAnchorString(strGroupString, intReportLevel > 2, AnchorType.Total)

                MISReportFx.PutValue(intMode, "<tr class='yellow'>")
                MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                MISReportFx.PutValue(intMode, "<td colspan='2' width='38%' align='left' valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchorDetail & "Total</a>&nbsp;</td>")

                PrintSummaryRow(dblT1Shipped, dblT1ShippedQ, dblT1ShippedC, dblT1Open, dblT1OpenQ, dblT1OpenC, _
                                    dblT1Total, dblT1TotalQ, dblT1TotalC, dblT1OnTime, dblT1OnTimeQ, dblT1OnTimeC, dblT1Claim, dblT1TurnOver, _
                                strGroupID1, strGroupString, "Bold " & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop"))
                MISReportFx.PutValue(intMode, "</tr>")
            End If
            '' -------------------------------------------------------------------------
        End While       ' Group Loop

        ' ---- Print Summary - Grand Totals ---------------------------------------
        strGroupString = ""
        strAnchorDetail = GetAnchorString(strGroupString, intReportLevel > 2, AnchorType.Total)
        MISReportFx.PutValue(intMode, "<tr class='silver'>")
        MISReportFx.PutValue(intMode, "<td colspan='3' width='40%' align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & strAnchorDetail & "Grand Total</a>&nbsp;</td>")

        PrintSummaryRow(dblGShipped, dblGShippedQ, dblGShippedC, dblGOpen, dblGOpenQ, dblGOpenC, _
                                    dblGTotal, dblGTotalQ, dblGTotalC, dblGOnTime, dblGOnTimeQ, dblGOnTimeC, _
                                    dblGClaim, dblGTurnOver, "", strGroupString, "Bold BorderTopSilver BorderBottomSilver")
        MISReportFx.PutValue(intMode, "</tr>")
        MISReportFx.PutValue(intMode, "</table><br /><br /><br />")
        ' -------------------------------------------------------------------------

    End Sub

    Private Sub PrintSummaryRow(ByVal dColShip() As Double, ByVal dColShipQ() As Double, ByVal dColShipC() As Double, _
                                ByVal dColOpen() As Double, ByVal dColOpenQ() As Double, ByVal dColOpenC() As Double, _
                                ByVal dColTotal() As Double, ByVal dColTotalQ() As Double, ByVal dColTotalC() As Double, _
                                ByVal dColOnTime() As Double, ByVal dColOnTimeQ() As Double, ByVal dColOnTimeC() As Double, _
                                ByVal dColClaim() As Double, ByVal dColTurnOver() As Double, _
                                ByVal sVendorID As String, ByVal sGroupString As String, ByVal sClass As String)

        Dim k As Integer
        Dim dVal As Double
        Dim sClass2, sVal, sGroupString2, sAnchor As String

        For k = 0 To dtCol.Rows.Count
            sGroupString2 = sGroupString
            If k < dtCol.Rows.Count Then
                sGroupString2 &= "|2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart"), MISReportFx.DateFormat) _
                    & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd"), MISReportFx.DateFormat)
            Else        '' Either Total Or Conslidated
                sGroupString2 &= "|2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtDate1, MISReportFx.DateFormat) _
                    & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtDate2, MISReportFx.DateFormat)
            End If

            '' Shipped
            sAnchor = GetAnchorString(sGroupString, True, AnchorType.Shipped)
            dVal = Val(dColShip(k)) : sVal = IIf(dVal > 0, sAnchor & Microsoft.VisualBasic.Format(dVal, strValueFormat) & "</a>", "&nbsp;")
            sClass2 = sClass & " " & "BorderRight"
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='right' valign='top' class='" & sClass2 & " questext2'>" & sVal & "</td>")

            '' Shipped - Additional Value
            If iOnTimeCalculation > 5 Then
                dVal = IIf(iOnTimeCalculation < 10, Val(dColShipQ(k)), Val(dColShipC(k)))
                sVal = IIf(dVal > 0, sAnchor & Microsoft.VisualBasic.Format(dVal, IIf(iOnTimeCalculation < 10, strValueFormat, "##,##0")) & "</a>", "&nbsp;")
                sClass2 = sClass & " " & "BorderRight"
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='right' valign='top' class='" & sClass2 & " questext2'>" & sVal & "</td>")
            End If

            '' Open
            sAnchor = GetAnchorString(sGroupString, True, AnchorType.Open)
            dVal = Val(dColOpen(k)) : sVal = IIf(dVal > 0, sAnchor & Microsoft.VisualBasic.Format(dVal, strValueFormat) & "</a>", "&nbsp;")
            sClass2 = sClass & " " & "BorderRight"
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='right' valign='top' class='" & sClass2 & " questext2'>" & sVal & "</td>")

            '' Total Business
            sAnchor = GetAnchorString(sGroupString, True, AnchorType.Total)
            dVal = Val(dColTotal(k)) : sVal = IIf(dVal > 0, sAnchor & Microsoft.VisualBasic.Format(dVal, strValueFormat) & "</a>", "&nbsp;")
            sClass2 = sClass & " " & IIf(iRightMostColumn = 6, "BorderRightSilver", "BorderRight")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='right' valign='top' class='" & sClass2 & " questext2'>" & sVal & "</td>")

            '' On Time
            If bOnTimeAmount OrElse bOnTimePage Then
                sAnchor = GetAnchorString(sGroupString, True, AnchorType.OnTIme)
                If bOnTimeAmount Then
                    dVal = Val(dColOnTime(k)) : sVal = IIf(dVal > 0, sAnchor & Microsoft.VisualBasic.Format(dVal, strValueFormat) & "</a>", "&nbsp;")
                    sClass2 = sClass & " " & IIf(iRightMostColumn = 5, "BorderRightSilver", "BorderRight")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='right' valign='top' class='" & sClass2 & " questext2'>" & sVal & "</td>")
                End If

                '' On Time - Additional Value
                If bOnTimePage AndAlso iOnTimeCalculation > 5 Then
                    dVal = IIf(iOnTimeCalculation < 10, Val(dColOnTimeQ(k)), Val(dColOnTimeC(k)))
                    sVal = IIf(dVal > 0, sAnchor & Microsoft.VisualBasic.Format(dVal, IIf(iOnTimeCalculation < 10, strValueFormat, "##,##0")) & "</a>", "&nbsp;")
                    sClass2 = sClass & " " & "BorderRight"
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='right' valign='top' class='" & sClass2 & " questext2'>" & sVal & "</td>")
                End If

                '' On Time %
                If bOnTimePage Then
                    dVal = 0
                    If iOnTimeCalculation > 10 Then
                        If Val(dColShipC(k)) > 0 And Val(dColOnTimeC(k)) > 0 Then dVal = (Val(dColOnTimeC(k)) * 100) / Val(dColShipC(k))
                    ElseIf iOnTimeCalculation > 5 Then
                        If Val(dColShipQ(k)) > 0 And Val(dColOnTimeQ(k)) > 0 Then dVal = (Val(dColOnTimeQ(k)) * 100) / Val(dColShipQ(k))
                    Else
                        If Val(dColShip(k)) > 0 And Val(dColOnTime(k)) > 0 Then dVal = (Val(dColOnTime(k)) * 100) / Val(dColShip(k))
                    End If
                    sVal = IIf(dVal > 0, sAnchor & Format(dVal, "#,##0") & "%</a>", "&nbsp;")
                    sClass2 = sClass & " " & IIf(iRightMostColumn = 4, "BorderRightSilver", "BorderRight")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='right' valign='top' class='" & sClass2 & " questext2'>" & sVal & "</td>")
                End If
            End If

            '' Claim
            If bClaimAmount OrElse bClaimPage Then
                sAnchor = GetAnchorString(sGroupString, True, AnchorType.Claim)
                If bClaimAmount Then
                    dVal = Val(dColClaim(k)) : sVal = IIf(dVal > 0, sAnchor & Microsoft.VisualBasic.Format(dVal, strValueFormat) & "</a>", "&nbsp;")
                    sClass2 = sClass & " " & IIf(iRightMostColumn = 3, "BorderRightSilver", "BorderRight")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='right' valign='top' class='" & sClass2 & " questext2'>" & sVal & "</td>")
                End If

                '' Claim %
                If bClaimPage Then
                    dVal = 0 : If Val(dColTotal(k)) > 0 And Val(dColClaim(k)) > 0 Then dVal = (Val(dColClaim(k)) * 100) / Val(dColTotal(k))
                    sVal = IIf(dVal > 0, sAnchor & Microsoft.VisualBasic.Format(dVal, strValueFormat) & "%</a>", "&nbsp;")
                    sClass2 = sClass & " " & IIf(iRightMostColumn = 2, "BorderRightSilver", "BorderRight")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='right' valign='top' class='" & sClass2 & " questext2'>" & sVal & "</td>")
                End If
            End If

            '' Turn Over
            If IsVendorTurnOver Then
                If k < dtCol.Rows.Count Then
                    sVal = MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart"))
                Else        '' Either Total Or Conslidated
                    sVal = MISReportFx.CommonFxn.DateCheck.DateToString(dtDate1)
                End If
                sAnchor = GetVendorAnchorString(sVendorID, sVal)

                If bVendorTurnOverAmount Then
                    dVal = Val(dColTurnOver(k)) : sVal = IIf(dVal > 0, sAnchor & Microsoft.VisualBasic.Format(dVal, strValueFormat) & "</a>", "&nbsp;")
                    sClass2 = sClass & " " & IIf(iRightMostColumn = 1, "BorderRightSilver", "BorderRight")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='right' valign='top' class='" & sClass2 & " questext2'>" & sVal & "</td>")
                End If

                '' Turn Over %
                If bVendorTurnOverPage Then
                    dVal = 0 : If Val(dColTotal(k)) > 0 And Val(dColTurnOver(k)) > 0 Then dVal = (Val(dColTotal(k)) * 100) / Val(dColTurnOver(k))
                    sVal = IIf(dVal > 0, sAnchor & Microsoft.VisualBasic.Format(dVal, strValueFormat) & "%</a>", "&nbsp;")
                    sClass2 = sClass & " BorderRightSilver"
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='right' valign='top' class='" & sClass2 & " questext2'>" & sVal & "</td>")
                End If
            End If
        Next

    End Sub

    Public Sub FormatReportColumn(ByVal intMode As Integer)
        Dim intCol, iColCount As Integer
        Dim strValue, strRow3, strAddOnValue, strColumnHeading As String
        Dim dtSome1, dtSome2 As Date

        '--- Make Column Heading ------------------------------------------
        strColumnHeading = "" : strValue = ""
        If Trim(strXCaption(0)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(2))
        '------------------------------------------------------------------

        '--- Row 1 --------------------------------------------------------
        iColCount = 3 + IIf(iOnTimeCalculation > 5, 1, 0) _
            + IIf(bOnTimeAmount, 1, 0) + IIf(bOnTimePage AndAlso iOnTimeCalculation > 5, 1, 0) + IIf(bOnTimePage, 1, 0) _
            + IIf(bClaimAmount, 1, 0) + IIf(bClaimPage, 1, 0) _
            + IIf(bVendorTurnOverAmount, 1, 0) + IIf(bVendorTurnOverPage, 1, 0)
        intTotalColumn = (dtCol.Rows.Count + 1) * (iColCount)

        MISReportFx.PutValue(intMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td colspan='3' rowspan='" & IIf(blnConsolidated, "2", "3") & "' width='40%' align='center' valign='middle' class='silver BorderLeftSilver BorderTopSilver BorderRightWhite questext2 Bold'>" & strColumnHeading & "&nbsp;</td>")
        MISReportFx.PutValue(intMode, "<td colspan='" & intTotalColumn & "' width='60%' align='center' valign='middle' class='silver BorderTopSilver BorderRightSilver questext2 Bold'>" & strColumnCaptionForValue & "</td>")
        MISReportFx.PutValue(intMode, "</tr>")
        '------------------------------------------------------------------

        '--- Row 3 --------------------------------------------------------
        strAddOnValue = IIf(iOnTimeCalculation = 12, "Item Count", IIf(iOnTimeCalculation = 11, "PO Count", IIf(iOnTimeCalculation = 6, "Quantity", "")))
        strColumnHeading = ""
        strColumnHeading &= "<td align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Shipped</td>"
        If iOnTimeCalculation > 5 Then strColumnHeading &= "<td align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Shipped<br />" & Trim(strAddOnValue) & "</td>"
        strColumnHeading &= "<td align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Open</td>"
        strColumnHeading &= "<td align='center' valign='middle' class='silver BorderTopWhite " & IIf(iRightMostColumn = 6, "BorderRightSilver", "BorderRightWhite") & " questext2 Bold'>Total<br />Business</td>"
        If bOnTimeAmount Then strColumnHeading &= "<td align='center' valign='middle' class='silver BorderTopWhite " & IIf(iRightMostColumn = 5, "BorderRightSilver", "BorderRightWhite") & " questext2 Bold'>On Time<br />Amount</td>"
        If bOnTimePage AndAlso iOnTimeCalculation > 5 Then strColumnHeading &= "<td align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>On Time<br />" & Trim(strAddOnValue) & "</td>"
        If bOnTimePage Then strColumnHeading &= "<td align='center' valign='middle' class='silver BorderTopWhite " & IIf(iRightMostColumn = 4, "BorderRightSilver", "BorderRightWhite") & " questext2 Bold'>On Time<br />%age<br />over Total<br />Shipped</td>"
        If bClaimAmount Then strColumnHeading &= "<td align='center' valign='middle' class='silver BorderTopWhite " & IIf(iRightMostColumn = 3, "BorderRightSilver", "BorderRightWhite") & " questext2 Bold'>Claim<br />Amount</td>"
        If bClaimPage Then strColumnHeading &= "<td align='center' valign='middle' class='silver BorderTopWhite " & IIf(iRightMostColumn = 2, "BorderRightSilver", "BorderRightWhite") & " questext2 Bold'>Claim<br />%age<br />over Total<br />Business</td>"
        If bVendorTurnOverAmount Then strColumnHeading &= "<td align='center' valign='middle' class='silver BorderTopWhite " & IIf(iRightMostColumn = 1, "BorderRightSilver", "BorderRightWhite") & " questext2 Bold'>Vendor<br />Turn-Over</td>"
        If bVendorTurnOverPage Then strColumnHeading &= "<td align='center' valign='middle' class='silver BorderTopWhite BorderRightSilver questext2 Bold'>Business %age<br />over Vendor's<br />Turn-Over</td>"
        '------------------------------------------------------------------

        '--- Row 2 --------------------------------------------------------
        strRow3 = ""
        If Not blnConsolidated Then MISReportFx.PutValue(intMode, "<tr>")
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
            Else
                strValue = "Total"
            End If

            If Not blnConsolidated Then
                MISReportFx.PutValue(intMode, "<td colspan='" & iColCount & "' align='center' valign='middle' class='silver BorderTopWhite BorderRightSilver questext2 Bold'>" & strValue & "</td>")
            End If
            strRow3 &= strColumnHeading
        Next
        If Not blnConsolidated Then MISReportFx.PutValue(intMode, "</tr>")
        '------------------------------------------------------------------

        '--- Row 3 --------------------------------------------------------
        MISReportFx.PutValue(intMode, "<tr>" & strRow3 & "</tr>")
        '------------------------------------------------------------------
    End Sub

    Private Enum AnchorType
        None = 0
        Shipped = 1
        Open = 2
        Total = 3
        OnTIme = 11
        Claim = 21
    End Enum

    Private Function GetAnchorString(ByVal ReplaceStringValue As String, ByVal Detail As Boolean, ByVal iAnchorType As AnchorType) As String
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

        ' -- Validate Detail Type -------------------------------------------------

        If Detail Then
            If iAnchorType = AnchorType.Claim Then
                Return ""

            ElseIf iAnchorType = AnchorType.Shipped Or iAnchorType = AnchorType.Open Or iAnchorType = AnchorType.Total Or iAnchorType = AnchorType.OnTIme Then
                ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") & "0~MIS088|28~|32~0|38~7|61~0|62~0|63~0|64~0|65~0|66~0"
                ReplaceStringValue &= "|21~" & IIf(iAnchorType = AnchorType.Open, "11", IIf(iAnchorType = AnchorType.Total, "0", "65"))
            Else
                Return ""
            End If
        End If
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        If Not Detail Then
            strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & "0" & Chr(34) & ", " _
                & Chr(34) & MISReportFx.RepID & Chr(34) & ", " _
                & Chr(34) & MISReportFx.OptionID & Chr(34) & ", " _
                & Chr(34) & MISReportFx.FrontObject.FixURL(strDrillParamInfo, False) & Chr(34) & ", " _
                & Chr(34) & MISReportFx.FrontObject.FixURL(strDrillParamText, False) & Chr(34) & ", " _
                & Chr(34) & MISReportFx.FrontObject.FixURL(strDrillFullText, False) & Chr(34) & ", " _
                & Chr(34) & MISReportFx.FrontObject.FixURL(strRowDataString, False) & Chr(34) & ")' >"
        ElseIf iAnchorType = AnchorType.Claim Then
            strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & IIf(Detail, "7", "0") & Chr(34) & ", " _
                & Chr(34) & MISReportFx.RepID & Chr(34) & ", " _
                & Chr(34) & MISReportFx.OptionID & Chr(34) & ", " _
                & Chr(34) & MISReportFx.FrontObject.FixURL(strDrillParamInfo, False) & Chr(34) & ", " _
                & Chr(34) & MISReportFx.FrontObject.FixURL(strDrillParamText, False) & Chr(34) & ", " _
                & Chr(34) & MISReportFx.FrontObject.FixURL(strDrillFullText, False) & Chr(34) & ", " _
                & Chr(34) & MISReportFx.FrontObject.FixURL(strRowDataString, False) & Chr(34) & ")' >"
        Else        '' MIS088
            strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & "7" & Chr(34) & ", " _
                 & Chr(34) & "MIS088" & Chr(34) & ", " _
                 & Chr(34) & "401071000" & Chr(34) & ", " _
                 & Chr(34) & Replace(Replace(strDrillParamInfo, "#", "%23"), "&", "%26") & Chr(34) & ", " _
                 & Chr(34) & Replace(Replace(strDrillParamText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
                 & Chr(34) & Replace(Replace(strDrillFullText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
                 & Chr(34) & Replace(Replace(strRowDataString, "#", "%23"), "&", "%26") & Chr(34) & ")'>"
        End If
        ' -------------------------------------------------------------------------

        Return strAnchorString
    End Function
    Private Function GetVendorAnchorString(ByVal sVendorID As String, ByVal sDate As String) As String
        Dim sFinYr, sAnchor As String

        If MISReportFx.OpenMode > 5 Then Return ""
        If Trim(sVendorID) = "" Then Return ""

        colFinYr = MISReportFx.CommonFxn.GetFiscalYear(sDate, 0, 0)
        sFinYr = Trim(colFinYr.Item(1))
        If Trim(sFinYr) = "" Then Return ""

        sAnchor = "<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "VEN" & Chr(34) & ", " _
            & Chr(34) & Trim(sVendorID) & Chr(34) & ", " _
            & Chr(34) & "" & Chr(34) & ", " _
            & Chr(34) & "" & Chr(34) & ", " _
            & Chr(34) & Trim(sFinYr) & Chr(34) & ", " _
            & Chr(34) & "" & Chr(34) & ", " _
            & Chr(34) & "" & Chr(34) & ")' >"
        Return sAnchor
    End Function

    Private Function GetTurnOver(ByVal strStartDate As String, ByVal strVendorID As String) As Double
        Dim strQry, strValue, strJoin As String
        Dim dSet As DataSet

        strJoin = ""
        ' -- Currency Conversion -------------------------------------------
        If Val(arrParamString(30)) = 2 Then
            strValue = "( vto.BusinessProjection * ISNULL(gdCurr.ConvINR,1) ) "
            strJoin = " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = '" & Trim(MISReportFx.CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.ID)) & "' " & _
                " 	And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
                " 			Where gdCurr1.GenRowID = gdCurr.GenRowID " & _
                "               And gdCurr.ConvINR > 0 " & _
                "               And gdCurr1.ConvDate <= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(strStartDate) & " " & _
                "           Order by ConvDate Desc) "
        Else : strValue = " vto.BusinessProjection"
        End If
        strValue &= " / Convert(float," & Format(Val(arrParamString(29)), "0") & ") "
        ' ------------------------------------------------------------------

        ' -- Fetch TurnOver ------------------------------------------------
        strQry = " Select " & strValue & " As TurnOver FROM AssoBusinessProjection vto " & strJoin & " " & _
           " Where vto.AssoID = '" & Trim(strVendorID) & "' " & _
           "       AND vto.FinYrID IN ( Select TOP 1 pRowID From FinancialYear  " & _
           "                            Where " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(strStartDate) & " Between FromDate And DateAdd(ss, -1, DateAdd(d, 1, ToDate)) " & _
           "                            Order by ToDate Desc " & _
           "                        ) "
        dSet = MISReportFx.CommonFxn.GetData(strQry)
        If IsNothing(dSet) OrElse dSet.Tables.Count < 1 OrElse dSet.Tables(0).Rows.Count < 1 Then Return 0
        ' ------------------------------------------------------------------

        Return Convert.ToDouble(dSet.Tables(0).Rows(0).Item("TurnOver"))
    End Function
#End Region

#Region " Build Query - Summary "
    Private Function BuildVendorPerformanceQuery() As String
        Dim sView, sQuery, strVal As String

        sView = "" : strVal = "" : sQuery = ""

        ' ==== Initiate Variable =====================================
        InitiateVariables()
        ' ============================================================

        ' ==== Build View ============================================
        ' ---- Order - Total, Open, Shipped, On-time -----------------
        sView = BuildVendorPerformanceQuery_Order()
        ' ------------------------------------------------------------

        ' ---- Claim -------------------------------------------------
        If bClaimAmount OrElse bClaimPage Then
            sQuery = BuildVendorPerformanceQuery_Claim()
            If Trim(sQuery) <> "" Then sView &= IIf(Trim(sView) = "", "", " UNION All ") & sQuery
        End If
        ' ------------------------------------------------------------
        ' ============================================================

        ' ---- Finalize Query ----------------------------------------        
        sQuery = " SELECT q.GroupID1, q.GroupName1, q.GroupID2, q.GroupName2, q.GroupID3, q.GroupName3, " & _
            "       ISNULL(SUM(q.ShippedValue),0) As ShippedValue, ISNULL(SUM(q.ShippedQty),0) As ShippedQty, "
        sQuery &= IIf(iOnTimeCalculation = 11, " ISNULL(COUNT(Distinct q.ShippedCount),0)", " ISNULL(COUNT(q.ShippedCount),0)") & " As ShippedCount, " & _
            "       ISNULL(SUM(q.OpenValue),0) As OpenValue, ISNULL(SUM(q.OpenQty),0) As OpenQty, " & _
            "       ISNULL(COUNT(DISTINCT q.OpenCount),0) As OpenCount, " & _
            "       ISNULL(SUM(q.TotalValue),0) As TotalValue, ISNULL(SUM(q.TotalQty),0) As TotalQty, " & _
            "       ISNULL(COUNT(DISTINCT q.TotalCount),0) As TotalCount, " & _
            "       ISNULL(SUM(q.OnTimeValue),0) As OnTimeValue, ISNULL(SUM(q.OnTimeQty),0) As OnTimeQty, "

        sQuery &= IIf(iOnTimeCalculation = 11, " ( ISNULL(COUNT(Distinct q.ShippedCount),0) - ISNULL(COUNT(Distinct q.DelayCount),0)) ", " ISNULL(COUNT( q.OnTimeCount),0) ") & " As OnTimeCount, " & _
            "       ISNULL(SUM(q.ClaimValue),0) As ClaimValue, " & _
            "       q.YDateStart, q.YDateEnd " & _
            " FROM (" & sView & ") q " & _
        " GROUP BY q.GroupID1, q.GroupName1, q.GroupID2, q.GroupName2, q.GroupID3, q.GroupName3, q.YDateStart, q.YDateEnd  " & _
        " ORDER BY q.GroupName1, q.GroupID1, q.GroupName2, q.GroupID2, q.GroupName3, q.GroupID3, q.YDateStart, q.YDateEnd "
        ' ------------------------------------------------------------
        Return sQuery
    End Function

    Private Function BuildVendorPerformanceQuery_Order() As String
        Dim strView, strValue, strWhere, strCountID As String

        strView = "" : strValue = ""
        strWhere = strWhereValue

        ' -- Set Row Data --------------------------------------------
        strJoinON = SetRowData(0)
        ' If Trim(strJoinON) = "" Then Return ""
        strAddOnWhere = GetAdditionalCriteria_Order()
        ' ------------------------------------------------------------

        ' -- Initialize Variables ------------------------------------
        strJoinON &= strJoinONValue

        strValue = " ((ISNULL(POMIS.Value,0) * " & strYValueDivisor & ")) "

        ' On-Time Performance On
        If Val(arrParamString(31)) > 0 Then
            strOnTimeDelivery = "ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ConfirmDelDt,POMIS.Dt))"
        Else : strOnTimeDelivery = "ISNULL(POItemHdr.ConfirmDelDt,POMIS.Dt)"
        End If

        ' Count On
        'strCountID = IIf(iOnTimeCalculation = 12, "POItemHdr.pRowID", IIf(iOnTimeCalculation = 11, "POItemHdr.POID", "CONVERT(varchar(10),NULL)"))
        ' Item Count is based on Rules & Policy
        strCountID = IIf(iOnTimeCalculation = 12, _
                        IIf(Val(MISReportFx.CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~67")) > 0, "POItemHdr.pRowID", "POItemHdr.ItemID"), _
                         IIf(iOnTimeCalculation = 11, "POItemHdr.POID", "CONVERT(varchar(10),NULL)"))
        ' ------------------------------------------------------------

        ' =================== Build Basic View ====================================================================
        strView = "SELECT " & _
            " " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, " & _
            " ShippedValue = (CASE WHEN POMIS.Status IN (65) THEN " & Trim(strValue) & " ELSE 0 END), " & _
            " ShippedQty = (CASE WHEN POMIS.Status IN (65) THEN POMIS.Qty ELSE 0 END), " & _
            " ShippedCount = (CASE WHEN POMIS.Status IN (65) THEN " & Trim(strCountID) & " ELSE CONVERT(varchar(10),NULL) END), " & _
            " OpenValue = (CASE WHEN POMIS.Status IN (0) THEN " & Trim(strValue) & " ELSE 0 END), " & _
            " OpenQty = (CASE WHEN POMIS.Status IN (0) THEN POMIS.Qty ELSE 0 END), " & _
            " OpenCount = (CASE WHEN POMIS.Status IN (0) THEN " & Trim(strCountID) & " ELSE CONVERT(varchar(10),NULL) END), " & _
            " TotalValue = " & Trim(strValue) & ", TotalQty = POMIS.Qty, TotalCount = " & Trim(strCountID) & ", " & _
            " OnTimeValue = (CASE WHEN POMIS.Status IN (65) AND DATEDIFF(dd," & strOnTimeDelivery & ", POMIS.Dt) <= 0 THEN " & Trim(strValue) & " ELSE 0 END), " & _
            " OnTimeQty = (CASE WHEN POMIS.Status IN (65) AND DATEDIFF(dd," & strOnTimeDelivery & ", POMIS.Dt) <= 0 THEN POMIS.Qty ELSE 0 END), " & _
            " OnTimeCount = (CASE WHEN POMIS.Status IN (65) AND DATEDIFF(dd," & strOnTimeDelivery & ", POMIS.Dt) <= 0 THEN " & Trim(strCountID) & " ELSE CONVERT(varchar(10),NULL) END), " & _
            " DelayCount = ( Select CASE WHEN  DATEDIFF(dd,MIN(ISNULL(pih.ExtendedDt,pih.ConfirmDelDt)), MAX(ISNULL(pih.ShipDt ,getdate()))) <= 0 THEN CONVERT(varchar(10),NULL)   ELSE  pih.POID END" & _
            "   From POHdr ph JOin POItemHdr pih On pih.POID = ph.pRowID " & _
            "   Where pih.ShipDt >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
            "   And DateAdd(d, -1, pih.ShipDt ) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & _
            "   And Convert(int, ph.POType) < 50 And Convert(int, ph.POType) in ('00','01')   " & _
            "   And Convert(int,ph.Status) <> '50' And ISNULL(pih.Status,0) <> 50  And  ph.pRowID  = POMIS.POID Group BY pih.POID  )," & _
            " 0 As ClaimValue, "

        strView &= " " & Replace(strYValue, "##TYPE##", "1") & " As YDateStart, " & Replace(strYValue, "##TYPE##", "2") & " As YDateEnd "

        strView &= " FROM POMISSummary2 POMIS" & _
            "	INNER JOIN POHdr ON POHdr.pRowID = POMIS.POID  " & _
            "	INNER JOIN POItemHdr ON POItemHdr.pRowID = POMIS.POItemHdrID " & _
            " " & strJoinON & " " & _
            " WHERE 1=1 AND POMIS.Status IN (0,65) " & strWhere & _
            " " & strAddOnWhere & " "
        ' =========================================================================================================

        Return strView
    End Function
    
    Private Function GetAdditionalCriteria_Order() As String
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
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ProdID", arrParamString(91), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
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
    Private Sub InitiateVariables()
        strWhereValue = "" : strJoinONValue = ""

        ' -- PO Types ------------------------------------------------------
        If Val(arrParamString(22)) > 0 Then
            If Val(arrParamString(22)) = 1 Then
                strWhereValue &= " And Convert(int, POHdr.POType) <= 1 "
            Else
                strWhereValue &= " And Convert(int, POHdr.POType) = " & Val(arrParamString(22)) & " "
            End If
        End If
        strWhereValue &= " And Convert(int, POHdr.POType) < 50 "
        If Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then
            strWhereValue &= " And Convert(int, POHdr.POType) in (" & Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) & ") "
        End If
        ' ------------------------------------------------------------------

        ' -- Date Field ----------------------------------------------------
        If Val(arrParamString(24)) = 1 Then         ' Order Booking - Receipt Period
            strDateField = "POMIS.OrdBookDt"
        ElseIf Val(arrParamString(24)) = 8 Then         ' Confirm Delivery Date
            strDateField = "POItemHdr.ConfirmDelDt"
        ElseIf Val(arrParamString(24)) = 9 Then         ' Latest
            strDateField = "ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)"
        Else                                            ' Shippment - Target / Actual
            strDateField = "POMIS.Dt"
        End If
        If Trim(strDateField) <> "" Then
            strWhereValue &= " And " & strDateField & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                " And DateAdd(d, -1, " & strDateField & " ) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
            ' -- Select Period ------------------------------------------------
            strYValue = "[dbo].[CalculateFlexiDate](" & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & ", " & _
                strDateField & ", " & Val(arrParamString(25)) & ", ##TYPE##)"
            ' -----------------------------------------------------------------
        End If
        ' ------------------------------------------------------------------

        ' -- If Cell Data is Value -----------------------------------------
        strValueFormat = "##,##0.00;(##,###.00)"
        If Val(arrParamString(30)) = 2 Then
            strRepCurrSymbol = Trim(MISReportFx.CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name))
        Else
            strRepCurrSymbol = Trim(MISReportFx.CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name))
        End If
        strColumnCaptionForValue &= "Value in " & strRepCurrSymbol
        ' ------------------------------------------------------------------

        ' -- Columnar Data Caption -----------------------------------------
        If Val(arrParamString(25)) > 10 Then                ' Yearly
            strColumnCaptionForValue &= " for the Year"
        ElseIf Val(arrParamString(25)) = 2 Then             ' Quarterly
            strColumnCaptionForValue &= " for the Quarter"
        ElseIf Val(arrParamString(25)) = 3 Then             ' Weekly
            strColumnCaptionForValue &= " for the Week"
        ElseIf Val(arrParamString(25)) = 1 Then             ' Monthly
            strColumnCaptionForValue &= " for the Month"
        End If
        ' ------------------------------------------------------------------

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
        strJoinONValue &= " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'') " & _
            " 	And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
            " 			Where gdCurr1.GenRowID = gdCurr.GenRowID " & _
            "               And " & IIf(Val(arrParamString(30)) = 2, "gdCurr.ConvINR", "gdCurr.ConvUS") & " > 0 " & _
            "               And gdCurr1.ConvDate <= POMIS.Dt " & _
            "           Order by ConvDate Desc) "
        ' ------------------------------------------------------------------
    End Sub

#Region " Build Claim Query "
    Private Function BuildVendorPerformanceQuery_Claim() As String
        If Not bClaimAmount AndAlso Not bClaimPage Then Return ""

        Dim strView, sClaimHdrWhere, sPOHdrWhere, sPOItemHdrWhere, strClaimView, strWhere As String
        strView = "" : strClaimView = "" : strWhere = ""

        ' -- Set Row Data --------------------------------------------------
        strJoinON = SetRowData(1)
        ' ------------------------------------------------------------------

        ' == Set Where =====================================================
        sClaimHdrWhere = GetAdditionalCriteria_Claim()
        sPOHdrWhere = GetAdditionalCriteria_POHdr()
        sPOItemHdrWhere = GetAdditionalCriteria_POItemHdr()

        ' -- PO Types ------------------------------------------------------
        strDateField = " cHdr.ClaimDt "
        If Trim(strDateField) <> "" Then
            strWhere &= " And " & strDateField & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                " And DateAdd(d, -1, " & strDateField & " ) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
            ' -- Select Period ------------------------------------------------
            strYValue = "[dbo].[CalculateFlexiDate](" & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & ", " & _
                strDateField & ", " & Val(arrParamString(25)) & ", ##TYPE##)"
            ' -----------------------------------------------------------------
        End If
        ' ------------------------------------------------------------------
        ' ==================================================================

        ' -- Check Status --------------------------------------------------
        IsPOItemHdr = (Val(strXValueIdx(0)) >= 36 And Val(strXValueIdx(0)) <= 55) Or (Val(strXValueIdx(1)) >= 36 And Val(strXValueIdx(1)) <= 55) Or (Val(strXValueIdx(2)) >= 36 And Val(strXValueIdx(2)) <= 55)
        If Not IsPOItemHdr And Trim(sPOItemHdrWhere) <> "" Then IsPOItemHdr = True
        If Not IsPOItemHdr Then
            IsPOHdr = (Val(strXValueIdx(0)) >= 21 And Val(strXValueIdx(0)) <= 35) Or (Val(strXValueIdx(1)) >= 21 And Val(strXValueIdx(1)) <= 35) Or (Val(strXValueIdx(2)) >= 21 And Val(strXValueIdx(2)) <= 35)
        Else : IsPOHdr = True
        End If
        If Not IsPOHdr And Trim(sPOHdrWhere) <> "" Then IsPOHdr = True
        ' -------------------------------------------------------------------

        ' -- Currency Conversion --------------------------------------------
        strJoinON &= " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(cHdr.CurrencyID,'') " & _
            " 	And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
            " 			Where gdCurr1.GenRowID = gdCurr.GenRowID " & _
            "               And " & IIf(Val(arrParamString(30)) = 2, "gdCurr.ConvINR", "gdCurr.ConvUS") & " > 0 " & _
            "               And gdCurr1.ConvDate <= cHdr.ClaimDt " & _
            "           Order by ConvDate Desc) "
        ' ------------------------------------------------------------------

        ' -- Build Claim View -----------------------------------------------
        strClaimView = ClaimAgainstPO(sClaimHdrWhere, sPOHdrWhere, sPOItemHdrWhere)
        strClaimView &= " UNION "
        strClaimView &= ClaimAgainstSR(sClaimHdrWhere)
        strClaimView &= " UNION "
        strClaimView &= ClaimWOSRNPO(sClaimHdrWhere)
        ' ------------------------------------------------------------------

        strValue = " ((ISNULL(cHdr.ClaimAmt,0) * " & strYValueDivisor & ")) "

        ' =================== Build Query =========================================================================
        strView = "SELECT " & _
            " " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
           " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
           " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
           " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
           " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
           " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, " & _
            " 0 As ShippedValue, 0 As ShippedQty, CONVERT(varchar(10),NULL) As ShippedCount, " & _
            " 0 As OpenValue, 0 As OpenQty, CONVERT(varchar(10),NULL) As OpenCount, " & _
            " 0 As TotalValue, 0 As TotalQty, CONVERT(varchar(10),NULL) As TotalCount, " & _
            " 0 As OnTimeValue, 0 As OnTimeQty, CONVERT(varchar(10),NULL) As OnTimeCount, CONVERT(varchar(10),NULL) As DelayCount, " & _
            "  " & strValue & " As ClaimValue, "
        strView &= " " & Replace(strYValue, "##TYPE##", "1") & " As YDateStart, " & Replace(strYValue, "##TYPE##", "2") & " As YDateEnd " & _
            " From (" & strClaimView & ") cHdr " & _
            " " & strJoinON & " "
        strView &= " WHERE 1=1 " & strWhere & " "
        ' =========================================================================================================

        ' --- Handling Filter Criteria ----------------------------------
        ' Customer; Buyer; Department; Customer Country
        strView &= MISReportFx.FrontObject.GetMultiSelectionHelp("cHdr.CustomerID", arrParamString(81))
        strView &= MISReportFx.FrontObject.GetMultiSelectionHelp("cHdr.BuyerID", arrParamString(83))
        strView &= MISReportFx.FrontObject.GetMultiSelectionHelp("cHdr.DeptID", arrParamString(84))
        strValue = "cHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = cHdr.CustomerID And aAddr.AddrType = '01' ##WHERE##) "
        strView &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(85), strValue)

        'If Trim(arrParamString(81)) <> "" Then strSQL &= " And cHdr.CustomerID  " & IIf(InStr(Trim(LCase(arrParamString(81))), "null") > 0, " is null ", "in(" & Trim(arrParamString(81)) & ")")
        'If Trim(arrParamString(83)) <> "" Then strSQL &= " And cHdr.BuyerID " & IIf(InStr(Trim(LCase(arrParamString(83))), "null") > 0, " is null ", "in(" & Trim(arrParamString(83)) & ")")
        'If Trim(arrParamString(84)) <> "" Then strSQL &= " And cHdr.DeptID " & IIf(InStr(Trim(LCase(arrParamString(84))), "null") > 0, " is null ", "in(" & Trim(arrParamString(84)) & ")")
        'If Trim(arrParamString(85)) <> "" Then strSQL &= " And cHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
        '    " Where aAddr.AssoID = cHdr.CustomerID And aAddr.AddrType = '01' " & _
        '    "   And aAddr.CountryID " & IIf(InStr(Trim(LCase(arrParamString(85))), "null") > 0, " is null ", "in(" & Trim(arrParamString(85)) & ") ") & " ) "

        ' Vendor; Vendor Contact; Vendor Country; Vendor Zone
        strView &= MISReportFx.FrontObject.GetMultiSelectionHelp("cHdr.VendorID", arrParamString(82))
        strValue = "cHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = cHdr.VendorID And aAddr.AddrType = '01' ##WHERE##) "
        strView &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(87), strValue)
        strValue = "cHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = cHdr.VendorID And aAddr.AddrType = '01' ##WHERE##) "
        strView &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.ZoneID", arrParamString(88), strValue)
        ' ---------------------------------------------------------------


        Return strView
    End Function

    Private Function ClaimAgainstPO(ByVal sClaimHdrWhere As String, ByVal sPOHdrWhere As String, ByVal sPOItemHdrWhere As String) As String
        Dim strSubView, strClaimView, strClaimAmtField As String
        strSubView = "" : strClaimView = "" : strClaimAmtField = ""

        '    ' ------- Claim Against Purchase Order ------------
        If IsPOHdr Or IsPOItemHdr Then
            strSubView = " Select DISTINCT POHdr.MerchID, POHdr.TeamID, POHdr.MRTeam, POHdr.QRID, POHdr.LRID, POHdr.QPAID, " & _
                " POHdr.SeasonID, POHdr.PriceTermID, POHdr.PaymentID, POHdr.ShipmentTerms, " & _
                " 0 As OrderType, Convert(char(10),null) As POLevelID, 2 As ColorID, "
            If IsPOItemHdr Then
                strSubView &= " POItemHdr.ItemID, POItemHdr.ShipModeID, POItemHdr.PortofLoadingID, POItemHdr.PortOfDischargeID, "
            Else
                strSubView &= " Convert(char(10),null) As ItemID, Convert(char(10),null) As ShipModeID, Convert(char(10),null) As PortofLoadingID, Convert(char(10),null) As PortOfDischargeID, "
            End If
            strSubView &= " ClaimPODtl.ClaimHdrID " & _
                " From ClaimPODtl " & _
                " Inner Join ClaimHdr cHdr on cHdr.pRowID = ClaimPODtl.ClaimHdrID " & _
                " Left Join GenMst cType On cType.pGenRowID = cHdr.ClaimTypeID And cType.GenID = '352' " & _
                " Inner Join POHdr on POHdr.pRowID = ClaimPODtl.POID "
            If IsPOItemHdr Then
                strSubView &= " LEFT JOIN POItemHdr on POItemHdr.POID = ClaimPODtl.POID " & _
                    "                       AND POItemHdr.pRowID in (SELECT MIN(pRowID) FROM POItemHdr POItemHdr1 " & _
                    "                                                   WHERE POItemHdr1.POID = POItemHdr.POID " & Trim(sPOItemHdrWhere) & " ) "
            End If
            strSubView &= " Where 1=1 " & sClaimHdrWhere & " " & Trim(sPOHdrWhere) & " " & Trim(sPOItemHdrWhere) & " "
            strSubView &= "   And ISNULL(cType.numVal1,0) = 0 "
            strSubView &= " And " & MISReportFx.POFxn.GetUserInPOTeamCount(, , MISReportFx.ContactType, MISReportFx.UserID, MISReportFx.IsSrMgmt, MISReportFx.ContactID, MISReportFx.AssoContactID) & " > 0 "

            ' PO Types
            If Val(arrParamString(22)) > 0 Then
                If Val(arrParamString(22)) = 1 Then
                    strSubView &= " And Convert(int, POHdr.POType) <= 1 "
                Else
                    strSubView &= " And Convert(int, POHdr.POType) = " & Val(arrParamString(22)) & " "
                End If
            End If
            strSubView &= " And Convert(int, POHdr.POType) < 50 "
            If Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then
                strSubView &= " And Convert(int, POHdr.POType) in (" & Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) & ") "
            End If

        Else
            strSubView = " Select Convert(char(10),null) As MerchID, " & _
                " Convert(char(10),null) As TeamID, Convert(char(10),null) As MRTeam, Convert(char(10),null) As QRID, Convert(char(10),null) As LRID, Convert(char(10),null) As QPAID, " & _
                " Convert(char(10),null) As SeasonID, Convert(char(10),null) As PriceTermID, Convert(char(10),null) As PaymentID, Convert(char(10),null) As ShipmentTerms, " & _
                " 0 As OrderType, Convert(char(10),null) As POLevelID, 2 As ColorID, " & _
                " Convert(char(10),null) As ItemID, Convert(char(10),null) As ShipModeID, Convert(char(10),null) As PortofLoadingID, Convert(char(10),null) As PortOfDischargeID, " & _
                " Convert(char(10),null) As ClaimHdrID "
        End If


        ' ------- Set Claim Amount Field ------------------------------------
        If Trim(arrParamString(28)) = 1 Then
            strClaimAmtField = "cHdr.ClaimAmt"
        ElseIf Trim(arrParamString(28)) = 2 Then
            strClaimAmtField = "cHdr.BHClaimAmt"
        Else : strClaimAmtField = "(cHdr.ClaimAmt+cHdr.BHClaimAmt)"
        End If
        ' -------------------------------------------------------------------


        strClaimView = " Select cHdr.pRowID As ClaimHdrID, cHdr.CustRefNoPo, cHdr.CustRefNoSamp, " & _
            " cHdr.CustomerID, cHdr.BuyerID, cHdr.DepartmentID As DeptID, cHdr.VendorID, " & _
            " PO.MerchID, PO.TeamID, PO.MRTeam, PO.QRID, PO.LRID, PO.QPAID, " & _
            " PO.SeasonID, PO.PriceTermID, PO.PaymentID, PO.ShipmentTerms, " & _
            " PO.OrderType, PO.POLevelID, PO.ColorID, " & _
            " PO.ItemID, PO.ShipModeID, PO.PortofLoadingID, PO.PortOfDischargeID, " & _
            " cHdr.Currency As CurrencyID, cHdr.ClaimDt, " & strClaimAmtField & " As ClaimAmt " & _
            " From ClaimHdr cHdr " & _
            " Left Join GenMst cType On cType.pGenRowID = cHdr.ClaimTypeID And cType.GenID = '352' " & _
            " " & IIf(IsPOHdr Or IsPOItemHdr, "INNER", "LEFT") & " JOIN (" & strSubView & ") PO on PO.ClaimHdrID = cHdr.pRowID " & _
            " Where 1=1 " & Trim(sClaimHdrWhere) & " " & _
            "   And ISNULL(cType.numVal1,0) = 0 " & _
            "       AND cHdr.pRowID in (SELECT cPODtl.ClaimHdrID From ClaimPODtl cPODtl WHERE cPODtl.ClaimHdrID = cHdr.pRowID) "
        ' ---------------------------------------------------------------


        Return strClaimView
    End Function

    Private Function ClaimAgainstSR(ByVal sClaimHdrWhere As String) As String
        Dim strClaimView As String
        strClaimView = ""

        ' ------- Claim Against Sample Request ------------
        strClaimView &= " Select cHdr.pRowID As ClaimHdrID, cHdr.CustRefNoPo, cHdr.CustRefNoSamp, " & _
            " cHdr.CustomerID, cHdr.BuyerID, cHdr.DepartmentID As DeptID, cHdr.VendorID, SampleRqstHdr.VenMerchID As MerchID, " & _
            " SampleRqstHdr.TeamID, SampleRqstHdr.MRTeam, SampleRqstHdr.QRID, SampleRqstHdr.LRID, SampleRqstHdr.QPAID, " & _
            " SampleRqstHdr.SeasonID, SampleRqstHdr.PriceTermID, Convert(char(10),null) As PaymentID, Convert(char(10),null) As ShipmentTerms, " & _
            " 0 As OrderType, Convert(char(10),null) As POLevelID, 2 As ColorID, " & _
            " SampleRqstHdr.ItemID, Convert(char(10),null) As ShipModeID, Convert(char(10),null) As PortofLoadingID, Convert(char(10),null) As PortOfDischargeID, " & _
            " cHdr.Currency As CurrencyID, cHdr.ClaimDt, cHdr.ClaimAmt " & _
            " From ClaimHdr cHdr " & _
            " Left Join GenMst cType On cType.pGenRowID = cHdr.ClaimTypeID And cType.GenID = '352' " & _
            " Inner Join SampleRqstHdr on SampleRqstHdr.pRowID = cHdr.CustRefNoSamp " & _
            " Where cHdr.CustRefNoSamp is not null " & sClaimHdrWhere & " " & _
            "   And ISNULL(cType.numVal1,0) = 0 " & _
            "       AND cHdr.pRowID not in (SELECT cPODtl.ClaimHdrID From ClaimPODtl cPODtl WHERE cPODtl.ClaimHdrID = cHdr.pRowID) "
        If MISReportFx.ContactType = 1 Then          ' Customer
            strClaimView &= " And SampleRqstHdr.CustomerID = '" & MISReportFx.ContactID & "' "
            If Trim(MISReportFx.AssoContactID) <> "" Then strClaimView &= " And (SampleRqstHdr.CustBuyerID is null Or POHdr.BuyerID = '" & Trim(MISReportFx.AssoContactID) & "') "
        ElseIf MISReportFx.ContactType = 2 Then      ' Vendor
            strClaimView &= " And SampleRqstHdr.VendorID = '" & MISReportFx.ContactID & "' "
            If Trim(MISReportFx.AssoContactID) <> "" Then strClaimView &= " And (SampleRqstHdr.VenMerchID is null Or POHdr.MerchID = '" & Trim(MISReportFx.AssoContactID) & "') "
        Else
            strClaimView &= " AND ISNULL((Select Min(Case UserTeams.UserType When '05' Then '00' Else UserTeams.UserType End) From UserTeams " & _
                "           Where (UserTeams.UserType = '05' " & _
                "               Or UserTeams.UserType+'|'+UserTeams.SubTeamID in ('00|'+SampleRqstHdr.TeamID, '01|'+SampleRqstHdr.MRTeam, '03|'+ISNULL(SampleRqstHdr.QRID, ''), '04|'+ISNULL(SampleRqstHdr.QPAID,''), '02|'+ISNULL(SampleRqstHdr.LRID, '')) ) " & _
                "           And UserTeams.UserID = '" & MISReportFx.UserID & "'),'-1') >= 0 "
        End If
        ' -------------------------------------------------
        Return strClaimView

    End Function

    Private Function ClaimWOSRNPO(ByVal sClaimHdrWhere As String) As String
        Dim strClaimView As String
        strClaimView = ""

        ' ------- Claim w/o PO Or Sample Request ----------
        strClaimView &= "  Select cHdr.pRowID As ClaimHdrID, cHdr.CustRefNoPo, cHdr.CustRefNoSamp, " & _
            " cHdr.CustomerID, cHdr.BuyerID, cHdr.DepartmentID As DeptID, cHdr.VendorID, Convert(char(10),null) As MerchID, " & _
            " Convert(char(10),null) As TeamID, Convert(char(10),null) As MRTeam, Convert(char(10),null) As QRID, Convert(char(10),null) As LRID, Convert(char(10),null) As QPAID, " & _
            " Convert(char(10),null) As SeasonID, Convert(char(10),null) As PriceTermID, Convert(char(10),null) As PaymentID, Convert(char(10),null) As ShipmentTerms, " & _
            " 0 As OrderType, Convert(char(10),null) As POLevelID, 2 As ColorID, " & _
            " Convert(char(10),null) As ItemID, Convert(char(10),null) As ShipModeID, Convert(char(10),null) As PortofLoadingID, Convert(char(10),null) As PortOfDischargeID, " & _
            " cHdr.Currency As CurrencyID, cHdr.ClaimDt, cHdr.ClaimAmt " & _
            " From ClaimHdr cHdr " & _
            " Left Join GenMst cType On cType.pGenRowID = cHdr.ClaimTypeID And cType.GenID = '352' " & _
            " Where cHdr.CustRefNoPo is null And cHdr.CustRefNoSamp is null " & sClaimHdrWhere & " " & _
            "   And ISNULL(cType.numVal1,0) = 0 " & _
            "   AND cHdr.pRowID not in (SELECT cPODtl.ClaimHdrID From ClaimPODtl cPODtl WHERE cPODtl.ClaimHdrID = cHdr.pRowID) "
        ' -------------------------------------------------
        Return strClaimView
    End Function

    Private Function GetAdditionalCriteria_Claim() As String
        Dim sClaimHdrWhere, strClaimDateField As String
        sClaimHdrWhere = "" : strClaimDateField = ""

        strClaimDateField = " cHdr.ClaimDt "

        sClaimHdrWhere = " AND dbo.CDateInt(" & strClaimDateField & ",6) BETWEEN dbo.CDateInt('" & dtDate1.ToString("dd-MMM-yyyy") & "',6) " & _
                        " And dbo.CDateInt('" & dtDate2.ToString("dd-MMM-yyyy") & "',6) "


        '' --- Claim Status ----------------------------------------------
        'Select Case Val(arrParamString(29))
        '    Case 1      ' Pending
        '        sClaimHdrWhere &= " And Convert(int,cHdr.Balance+cHdr.BHBalance) > 0 "
        '    Case 2      ' Settled
        '        sClaimHdrWhere &= " And Convert(int,cHdr.Balance+cHdr.BHBalance) <= 0 "
        '    Case 11     ' Pending (Self)
        '        sClaimHdrWhere &= " And Convert(int,cHdr.BHBalance) > 0 "
        '    Case 12     ' Settled (Self)
        '        sClaimHdrWhere &= " And Convert(int,cHdr.BHBalance) <= 0 "
        '    Case 21     ' Pending (Vendor)
        '        sClaimHdrWhere &= " And Convert(int,cHdr.Balance) > 0 "
        '    Case 22     ' Settled (Vendor)
        '        sClaimHdrWhere &= " And Convert(int,cHdr.Balance) <= 0 "
        'End Select
        '' ---------------------------------------------------------------

        '' --- Claim Type ------------------------------------------------
        'If Trim(arrParamString(30)) <> "" Then sClaimHdrWhere &= " And cHdr.ClaimTypeID = '" & Trim(arrParamString(30)) & "' "
        '' ---------------------------------------------------------------

        ' Customer; Buyer; Department; Customer Country
        sClaimHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("cHdr.CustomerID", arrParamString(81))
        sClaimHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("cHdr.BuyerID", arrParamString(83))
        sClaimHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("cHdr.DeptID", arrParamString(84))
        strValue = "cHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = cHdr.CustomerID And aAddr.AddrType = '01' ##WHERE##) "
        sClaimHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(85), strValue)


        ' Vendor; Vendor Contact; Vendor Country; Vendor Zone 
        sClaimHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("cHdr.VendorID", arrParamString(82))
        strValue = "cHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
                   " Where aAddr.AssoID = cHdr.VendorID And aAddr.AddrType = '01' ##WHERE##) "
        sClaimHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(87), strValue)
        strValue = "cHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = cHdr.VendorID And aAddr.AddrType = '01' ##WHERE##) "
        sClaimHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.ZoneID", arrParamString(88), strValue)

        Return sClaimHdrWhere


    End Function
    Private Function GetAdditionalCriteria_POHdr() As String
        Dim sPOHdrWhere As String
        sPOHdrWhere = ""

        sPOHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MerchID", arrParamString(86))
        ' Team; MR; QR; LR; QPA
        sPOHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.TeamID", arrParamString(92))
        sPOHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MRTeam", arrParamString(93))
        sPOHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.QRID", arrParamString(94))
        sPOHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.LRID", arrParamString(95))
        sPOHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.QPAID", arrParamString(96))

        ' Season; Currency; Price Term; Payment Term; Shipment Term
        sPOHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.SeasonID", arrParamString(97))
        sPOHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CurrencyID", arrParamString(98))
        sPOHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.PriceTermID", arrParamString(99))
        sPOHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.PaymentID", arrParamString(100))
        sPOHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.ShipmentTerms", arrParamString(101))

        Return sPOHdrWhere
    End Function
    Private Function GetAdditionalCriteria_POItemHdr() As String
        Dim sPOItemHdrWhere As String
        sPOItemHdrWhere = ""

        ' Product Category
        strValue = "POItemHdr.ItemID in (Select itm.pRowID From ItemMst itm " & _
            " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
            " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
            " Where itm.pRowID = POItemHdr.ItemID ##WHERE##) "
        sPOItemHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.chrVal1", arrParamString(89), strValue)

        ' Product Sub-Category
        strValue = "POItemHdr.ItemID in (Select itm.pRowID From ItemMst itm " & _
            " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
            " Where itm.pRowID = POItemHdr.ItemID ##WHERE##) "
        sPOItemHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdProd.chrVal3", arrParamString(90), strValue)

        ' Product
        strValue = "POItemHdr.ItemID in (Select itm.pRowID From ItemMst itm " & _
                " Where itm.pRowID = POItemHdr.ItemID ##WHERE##) "
        sPOItemHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ProdID ", arrParamString(91), strValue)



        ' Base Material Category
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join vwItemMstMaterials ItmMat on ItmMat.ItemID = POItemDtl.ItemID " & _
            " Inner Join MaterialMst mm On mm.pRowID = ItmMat.MaterialID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        sPOItemHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("mm.CategoryID", arrParamString(102), strValue)

        ' Base Material
        strValue = "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join vwItemMstMaterials ItmMat on ItmMat.ItemID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        sPOItemHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItmMat.MaterialID", arrParamString(103), strValue)

        ' Production Route
        strValue = "POItemHdr.ItemID in (Select itm.pRowID From ItemMst itm " & _
            " Where itm.pRowID = POItemHdr.ItemID ##WHERE##) "
        sPOItemHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.TnAID ", arrParamString(104), strValue)

        ' Composition
        strValue = "POItemHdr.ItemID in (Select itm.pRowID From ItemMst itm " & _
            " Where itm.pRowID = POItemHdr.ItemID ##WHERE##) "
        sPOItemHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ComposID ", arrParamString(105), strValue)


        ' Quota Category
        strValue = "POItemHdr.ItemID in (Select itm.pRowID From ItemMst itm " & _
            " Where itm.pRowID = POItemHdr.ItemID  ##WHERE##) "
        sPOItemHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.QCatgID ", arrParamString(106), strValue)

        ' Ship Via
        sPOItemHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.ShipModeID ", arrParamString(107))
        sPOItemHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfLoadingID ", arrParamString(108))
        sPOItemHdrWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfDischargeID ", arrParamString(109))

        Return sPOItemHdrWhere
    End Function
#End Region

#End Region

#Region " Support Functions "
    Private Sub CheckHierarchy()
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
    End Sub
    Private Function SetRowData(ByVal recType As Integer) As String ' 0 - Shiping; 1 - Claim;
        Dim sJoin As String = ""
        Dim colXValue As Collection

        ' -- Work on XValue 1 ----------------------------------------------
        If recType > 0 Then
            colXValue = MISReportFx.GetXValueClaim(Val(strXValueIdx(0)), Val(strXValueIdx(1)), Val(strXValueIdx(2)), 0)
        Else 'If recType = 0 Then
            colXValue = MISReportFx.GetXValue(Val(strXValueIdx(0)), Val(strXValueIdx(1)), Val(strXValueIdx(2)), 0)
        End If
        strXCaption(0) = Trim(colXValue.Item("XValueCaption"))
        strXValue(0) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(0) = Trim(colXValue.Item("XValueID"))
        strXValueSeq(0) = Trim(colXValue.Item("XValueSeq"))
        sJoin &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(0) = MISReportFx.GetXValueMapping(Val(strXValueIdx(0)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 2 ----------------------------------------------
        If recType > 0 Then
            colXValue = MISReportFx.GetXValueClaim(Val(strXValueIdx(1)), Val(strXValueIdx(0)), Val(strXValueIdx(2)), 1)
        Else 'If recType = 0 Then
            colXValue = MISReportFx.GetXValue(Val(strXValueIdx(1)), Val(strXValueIdx(0)), Val(strXValueIdx(2)), 1)
        End If
        strXCaption(1) = Trim(colXValue.Item("XValueCaption"))
        strXValue(1) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(1) = Trim(colXValue.Item("XValueID"))
        strXValueSeq(1) = Trim(colXValue.Item("XValueSeq"))
        sJoin &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(1) = MISReportFx.GetXValueMapping(Val(strXValueIdx(1)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 3 ----------------------------------------------
        If recType > 0 Then
            colXValue = MISReportFx.GetXValueClaim(Val(strXValueIdx(2)), Val(strXValueIdx(0)), Val(strXValueIdx(1)), 2)
        Else 'If recType = 0 Then
            colXValue = MISReportFx.GetXValue(Val(strXValueIdx(2)), Val(strXValueIdx(0)), Val(strXValueIdx(1)), 2)
        End If
        strXCaption(2) = Trim(colXValue.Item("XValueCaption"))
        strXValue(2) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(2) = Trim(colXValue.Item("XValueID"))
        strXValueSeq(2) = Trim(colXValue.Item("XValueSeq"))
        sJoin &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(2) = MISReportFx.GetXValueMapping(Val(strXValueIdx(2)))
        ' ------------------------------------------------------------------

        ' -- Make Row Data String ------------------------------------------
        strRowDataString = ""
        If Val(strXValueIdx(0)) > 0 Then strRowDataString &= "__" & strXValueIdx(0) & "__"
        If Val(strXValueIdx(1)) > 0 Then strRowDataString &= "__" & strXValueIdx(1) & "__"
        If Val(strXValueIdx(2)) > 0 Then strRowDataString &= "__" & strXValueIdx(2) & "__"
        ' ------------------------------------------------------------------

        Return sJoin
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
            'strSelCriteria &= IIf(Trim(strSelCriteria) = "", "", "; ") & "Period: " & GetDateCaption()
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
