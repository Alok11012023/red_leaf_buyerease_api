Imports Microsoft.VisualBasic
Imports System.Web.mail
Imports System.Web
Imports System.Web.Configurationf

Public Class PerformanceReport
    Private MISReportFx As MISReports
    Private ds As DataSet
    Private dtTemp, dtCol As DataTable

    Private arrParamString(), arrParamText(), arrMoreParamInfo(), strXCaption(2), strXValue(2), strXValueIDs(2), strXValueIdx(2), strXValueSelIdx(2), strRowDataString As String
    Private strJoinON, strAddOnWhere, strSpecialSelCriteria, strColumnCaptionForValue, strRepCurrSymbol, strValueFormat, strValue As String
    Private intBusinessTarget, intReportLevel, intDtlColCount, intDelayReason As Int16
    Private dtDate1, dtDate2 As Date
    Private blnPrintDetail, blnShowPort As Boolean
    Private blnLdate, blnCustomer, blnDivision, blnMR, blnQR, blnShipDate, blnPODt, blnInspDt As Boolean
    Private GrandintPoCount, GrandintDelayedPOCount, GrandintPortCount, GrandintportDelayed As Integer
    Public Sub New(ByVal objMISRep As MISReports)
        MISReportFx = objMISRep
        MISReportFx.blnHeaderFreeze = True
        intDelayReason = Val(MISReportFx.CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~71~69"))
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

        ' -- Set Row Data --------------------------------------------
        strJoinON = SetRowData()
        ' ------------------------------------------------------------

        ' -- Set Additional Filter Criteria --------------------------
        strAddOnWhere = GetAdditionalCriteria()
        ' ------------------------------------------------------------
        ' =========================================================================================================
    End Sub

    Public Sub GenerateMISReport()
        Dim strQry As String
        Dim strValue As String

        strQry = ""
        ' ============== Fetch Data ======================================================================
        MISReportFx.ProcessMessage = "Retrieving Data.."
        ' ---- Build Query -------------------------------------------
        If (Val(arrParamString(32)) >= 1) Then
            strQry = GeneratePerformanceReportDetailQuery()
        Else
            strQry = GeneratePerformanceReportQuery()
        End If
        ' ------------------------------------------------------------

        ' -- Execute Query -------------------------------------------
        Try
            ds = MISReportFx.CommonFxn.GetData(strQry)
            dtTemp = ds.Tables(0)

        Catch ex As Exception
            MISReportFx.Status = MISReports.enumStatus.ErrorInProcessing
            MISReportFx.ProcessMessage = ex.Message
            Exit Sub
        End Try

        If dtTemp.Rows.Count < 1 Then
            MISReportFx.Status = MISReports.enumStatus.NoData
            Exit Sub
        End If
        ' ------------------------------------------------------------
        ' ================================================================================================

        ' -- Generate XML --------------------------------------------
        If MISReportFx.OpenMode = 10 Then
            MISReportFx.MakeFileXML(MISReportFx.OpenMode, dtTemp)
            MISReportFx.Status = MISReports.enumStatus.Completed
            Exit Sub
        End If
        ' ------------------------------------------------------------

        ' -- Generate Report -----------------------------------------
        If (Val(arrParamString(32)) >= 1) Then
            GeneratePerformanceReportDetail(MISReportFx.OpenMode)
        Else
            GeneratePerformanceReport(MISReportFx.OpenMode)
        End If
        ' ------------------------------------------------------------

        ' -- Build Selection Criteria String -------------------------
        strValue = BuildSelectionCriteriaMIS()
        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        ' ------------------------------------------------------------

    End Sub

#Region " Performance Report - Summary "
    Private Sub GeneratePerformanceReport(ByVal intMode As Integer)
        Dim i, j, k, intT1Count, intT2Count, intT3Count As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strPOID, strPOItemHdrID, strValue, strAnchor, strGroupString As String
        Dim intPoCount, intDelayedPOCount, intPortCount, intportDelayed As Integer
        Dim dblPoPercent, dblPortPercent, dblPOValue, dbldelayedPortValue, dblportValuePercent As Double

        Dim intPoCountGrp1, intPoCountGrp2, intPoCountGrp3, intDelayedPOCountGrp1, intDelayedPOCountGrp2, intDelayedPOCountGrp3, _
            intPortCountGrp1, intPortCountGrp2, intPortCountGrp3, intportDelayedGrp1, intportDelayedGrp2, intportDelayedGrp3 As Integer

        Dim dblPoPercentGrp1, dblPoPercentGrp2, dblPoPercentGrp3, dblPortPercentGrp1, dblPortPercentGrp2, dblPortPercentGrp3, _
        dblPOValueGrp1, dblPOValueGrp2, dblPOValueGrp3, dbldelayedPortValueGrp1, dbldelayedPortValueGrp2, dbldelayedPortValueGrp3, _
        dblportValuePercentGrp1, dblportValuePercentGrp2, dblportValuePercentGrp3 As Double

        Dim GrandintPoCount, GrandintDelayedPOCount, GrandintPortCount, GrandintportDelayed As Integer
        Dim GranddblPoPercent, GranddblPortPercent, GranddblPOValue, GranddbldelayedPortValue, GranddblportValuePercent As Double

        Dim dblGOrderQ, dblGOrder, dblGShippedQ, dblGShipped, dblGCancelledQ, dblGCancelled, dblGBalanceQ, dblGBalance, dblGBusiness As Double

        Dim blnGroup1Printed, blnGroup2Printed, blnGroup3Printed As Boolean
        '----------------------------------------------------------

        ' ---- If No Data ---------------------------------------------------------
        blnShowPort = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(TotalPos)", "1=1") <> MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(TotalPOPort)", "1=1")
        intDtlColCount = 6 + IIf(blnShowPort, 3, 0)
        ' -------------------------------------------------------------------------
        If (Val(arrParamString(32)) = -1) Then
            blnShowPort = False
            intDtlColCount = 6 + IIf(blnShowPort, 3, 0)
        End If
        FormatReportColumn076Summary(intMode)
        ' -------------------------------------------------------------------------

        i = 0 : j = 0 : dblGOrderQ = 0 : dblGShippedQ = 0 : dblGCancelledQ = 0 : dblGBalanceQ = 0
        dblGOrder = 0 : dblGShipped = 0 : dblGCancelled = 0 : dblGBalance = 0 : dblGBusiness = 0
        GrandintPoCount = 0 : GrandintDelayedPOCount = 0 : GrandintPortCount = 0 : GrandintportDelayed = 0
        GranddblPoPercent = 0 : GranddblPortPercent = 0 : GranddblPOValue = 0 : GranddbldelayedPortValue = 0 : GranddblportValuePercent = 0

        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : blnGroup1Printed = False
            intPoCountGrp1 = 0 : intDelayedPOCountGrp1 = 0 : intPortCountGrp1 = 0 : intportDelayedGrp1 = 0
            dblPoPercentGrp1 = 0 : dblPortPercentGrp1 = 0 : dblPOValueGrp1 = 0 : dbldelayedPortValueGrp1 = 0 : dblportValuePercentGrp1 = 0


            Do While i < dtTemp.Rows.Count             ' Group 2 Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit Do
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : blnGroup2Printed = False
                intPoCountGrp2 = 0 : intDelayedPOCountGrp2 = 0 : intPortCountGrp2 = 0 : intportDelayedGrp2 = 0
                dblPoPercentGrp2 = 0 : dblPortPercentGrp2 = 0 : dblPOValueGrp2 = 0 : dbldelayedPortValueGrp2 = 0 : dblportValuePercentGrp2 = 0


                While i < dtTemp.Rows.Count     ' Group 3 Loop
                    If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Then Exit While
                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))
                    strPOID = "" : strPOItemHdrID = "" : blnGroup3Printed = False
                    intPoCountGrp3 = 0 : intDelayedPOCountGrp3 = 0 : intPortCountGrp3 = 0 : intportDelayedGrp3 = 0
                    dblPoPercentGrp3 = 0 : dblPortPercentGrp3 = 0 : dblPOValueGrp3 = 0 : dbldelayedPortValueGrp3 = 0 : dblportValuePercentGrp3 = 0

                    Do While i < dtTemp.Rows.Count             ' Detail Loop
                        If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Or strGroupID3 <> dtTemp.Rows(i).Item("GroupID3") Then Exit Do

                        ' ---- Get Values into Variables ------------------------------------------
                        intPoCount = dtTemp.Rows(i).Item("TotalPos") : intPoCountGrp1 += intPoCount : intPoCountGrp2 += intPoCount : intPoCountGrp3 += intPoCount : GrandintPoCount += intPoCount
                        intDelayedPOCount = dtTemp.Rows(i).Item("DelayedPos") : intDelayedPOCountGrp1 += intDelayedPOCount : intDelayedPOCountGrp2 += intDelayedPOCount : intDelayedPOCountGrp3 += intDelayedPOCount : GrandintDelayedPOCount += intDelayedPOCount
                        dblPoPercent = dtTemp.Rows(i).Item("PoPercent") : dblPoPercentGrp1 += dblPoPercent : dblPoPercentGrp2 += dblPoPercent : dblPoPercentGrp3 += dblPoPercent : GranddblPoPercent += dblPoPercent

                        ' Port
                        intPortCount = dtTemp.Rows(i).Item("TotalPOPort") : intPortCountGrp1 += intPortCount : intPortCountGrp2 += intPortCount : intPortCountGrp3 += intPortCount : GrandintPortCount += intPortCount
                        intportDelayed = dtTemp.Rows(i).Item("totalPOPortDelays") : intportDelayedGrp1 += intportDelayed : intportDelayedGrp2 += intportDelayed : intportDelayedGrp3 += intportDelayed : GrandintportDelayed += intportDelayed
                        dblPortPercent = dtTemp.Rows(i).Item("POPortDelaysPercent") : dblPortPercentGrp1 += dblPortPercent : dblPortPercentGrp2 += dblPortPercent : dblPortPercentGrp3 += dblPortPercent : GranddblPortPercent += dblPortPercent

                        ' Value
                        dblPOValue = dtTemp.Rows(i).Item("TotalValue") : dblPOValueGrp1 += dblPOValue : dblPOValueGrp2 += dblPOValue : dblPOValueGrp3 += dblPOValue : GranddblPOValue += dblPOValue
                        dbldelayedPortValue = dtTemp.Rows(i).Item("totalPortValueDelayed") : dbldelayedPortValueGrp1 += dbldelayedPortValue : dbldelayedPortValueGrp2 += dbldelayedPortValue : dbldelayedPortValueGrp3 += dbldelayedPortValue : GranddbldelayedPortValue += dbldelayedPortValue
                        dblportValuePercent = dtTemp.Rows(i).Item("POValueDelayedPercent") : dblportValuePercentGrp1 += dblportValuePercent : dblportValuePercentGrp2 += dblportValuePercent : dblportValuePercentGrp3 += dblportValuePercent : GranddblportValuePercent += dblportValuePercent
                        ' -------------------------------------------------------------------------

                        ' ---- Print Group Header 1 -----------------------------------------------
                        If Trim(strGroupID1) <> "" And Not blnGroup1Printed Then
                            strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1)
                            strAnchor = GetAnchorString076Detail(strGroupString, False)

                            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='40%' colspan='5' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver questions Bold' >" & strAnchor & Trim(strGroupName1) & "</a></td>")
                            For k = 1 To intDtlColCount
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(k = intDtlColCount, "BorderRightSilver", "BorderRight") & " BorderTopSilver questions Bold'>&nbsp;</td>")
                            Next
                            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

                            blnGroup1Printed = True
                            intT2Count = 0
                            intT1Count = 0
                        End If
                        ' -------------------------------------------------------------------------

                        ' ---- Print Group Header 2 -----------------------------------------------
                        If Trim(strGroupName2) <> "" And Not blnGroup2Printed Then
                            strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2)
                            strAnchor = GetAnchorString076Detail(strGroupString, False)

                            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='1%' align='left' valign='top' class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='4' width='38%' align='left' valign='top' class='BorderRight " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>" & strAnchor & Trim(strGroupName2) & "</a></td>")
                            For k = 1 To intDtlColCount
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(k = intDtlColCount, "BorderRightSilver", "BorderRight") & " " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;</td>")
                            Next
                            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

                            blnGroup2Printed = True
                            intT3Count = 0
                            intT2Count = 0
                        End If
                        ' -------------------------------------------------------------------------

                        ' ---- Print Details ------------------------------------------------------
                        strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3)
                        strAnchor = GetAnchorString076Detail(strGroupString, False)

                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='1%' nowrap class='BorderLeftSilver BorderTop " & IIf(intReportLevel > 2, "NinePX", "questions") & "'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='1%' nowrap class='BorderTop " & IIf(intReportLevel > 2, "NinePX", "questions") & " '>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='38%' colspan='3' align='left' valign='top' class='BorderRight BorderTop " & IIf(intReportLevel > 2, "NinePX", "questions") & " '>" & strAnchor & Trim(dtTemp.Rows(i).Item("GroupName3")) & "</a>&nbsp;</td>")

                        strAnchor = GetAnchorString076Detail(strGroupString, True)

                        strValue = "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questions'>" & strAnchor & ""
                        strValue &= IIf(intPoCount > 0, Format(intPoCount, "##,##0"), "&nbsp;")
                        strValue &= "</a></td>"
                        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

                        ' Total PO Delayed
                        strValue = "<td width='4%' align='right' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questions") & "'>" & strAnchor & ""
                        strValue &= IIf(intDelayedPOCount > 0, Format(intDelayedPOCount, "##,##0"), "&nbsp;")
                        strValue &= "</a></td>"
                        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

                        ' Po Percent
                        strValue = "<td width='4%' align='right' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questions") & "'>" & strAnchor & ""
                        strValue &= IIf(dblPoPercent > 0, Format(dblPoPercent, "##,##0") & "%", "&nbsp;")
                        strValue &= "</a></td>"
                        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

                        If blnShowPort Then
                            ' Port Count
                            strValue = "<td width='4%' align='right' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questions") & "'>" & strAnchor & ""
                            strValue &= IIf(intPortCount > 0, Format(intPortCount, "##,##0"), "&nbsp;")
                            strValue &= "</a></td>"
                            MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

                            ' Port Delayed
                            strValue = "<td width='4%' align='right' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questions") & "'>" & strAnchor & ""
                            strValue &= IIf(intportDelayed > 0, Format(intportDelayed, "##,##0"), "&nbsp;")
                            strValue &= "</a></td>"
                            MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

                            ' Port delayed Percent
                            strValue = "<td width='4%' align='right' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questions") & "'>" & strAnchor & ""
                            strValue &= IIf(dblPortPercent > 0, Format(dblPortPercent, "##,##0") & "%", "&nbsp;")
                            strValue &= "</a></td>"
                            MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
                        End If

                        ' Total Value
                        strValue = "<td width='4%' align='right' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questions") & "'>" & strAnchor & ""
                        strValue &= IIf(dblPOValue > 0, Format(dblPOValue, "##,##0.00"), "&nbsp;")
                        strValue &= "</a></td>"
                        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

                        ' Value Delayed
                        strValue = "<td width='4%' align='right' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questions") & "'>" & strAnchor & ""
                        strValue &= IIf(dbldelayedPortValue > 0, Format(dbldelayedPortValue, "##,##0.00"), "&nbsp;")
                        strValue &= "</a></td>"
                        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

                        ' Value Delayed Percent
                        strValue = "<td width='4%' align='right' valign='top' class='BorderTop BorderRightSilver " & IIf(intReportLevel > 2, "NinePX", "questions") & "'>" & strAnchor & ""
                        strValue &= IIf(dblportValuePercent > 0, Format(dblportValuePercent, "##,##0") & "%", "&nbsp;")
                        strValue &= "</a></td>"
                        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        '' -----------------------------------------------
                        i += 1
                        intT3Count += 1
                    Loop        ' Detail Loop
                    intT2Count += 1
                    ' -------------------------------------------------------------------------
                End While       ' Group Loop
                ' ---- Print Group 2 Footer - Totals --------------------------------------
                If Trim(strGroupName2) <> "" And intT2Count > 1 Then
                    dblPoPercentGrp2 = (intDelayedPOCountGrp2 / intPoCountGrp2) * 100
                    dblPortPercentGrp2 = (intportDelayedGrp2 / intPortCountGrp2) * 100
                    dblportValuePercentGrp2 = (dbldelayedPortValueGrp2 / dblPOValueGrp2) * 100

                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2)
                    strAnchor = GetAnchorString076Detail(strGroupString, False)

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel > 2, "", "class='yellow'") & ">")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions Bold'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questions Bold'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' colspan='3' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & "Sub Total</a>&nbsp;</td>")

                    strAnchor = GetAnchorString076Detail(strGroupString, True)
                    ' PO Count
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & "" & IIf(intPoCountGrp2 > 0, Format(intPoCountGrp2, "##,##0"), "&nbsp;") & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & "" & IIf(intDelayedPOCountGrp2 > 0, Format(intDelayedPOCountGrp2, "##,##0"), "&nbsp;") & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & "" & IIf(dblPoPercentGrp2 > 0, Format(dblPoPercentGrp2, "##,##0") & "%", "&nbsp;") & "</a></td>")

                    If blnShowPort Then   ' Port Count
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & "" & IIf(intPortCountGrp2 > 0, Format(intPortCountGrp2, "##,##0"), "&nbsp;") & "</a></td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & "" & IIf(intportDelayedGrp2 > 0, Format(intportDelayedGrp2, "##,##0"), "&nbsp;") & "</a></td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & "" & IIf(dblPortPercentGrp2 > 0, Format(dblPortPercentGrp2, "##,##0") & "%", "&nbsp;") & "</a></td>")
                    End If

                    ' Values
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & "" & IIf(dblPOValueGrp2 > 0, Format(dblPOValueGrp2, "##,##0.00"), "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & "" & IIf(dbldelayedPortValueGrp2 > 0, Format(dbldelayedPortValueGrp2, "##,##0.00"), "&nbsp;") & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRightSilver questions Bold'>" & strAnchor & "" & IIf(dblportValuePercentGrp2 > 0, Format(dblportValuePercentGrp2, "##,##0.00") & "%", "&nbsp;") & "</a></td>")


                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                End If

                intT1Count += 1
                ' -------------------------------------------------------------------------
            Loop       ' Group Loop
            ' ---- Print Group 1 Footer - Totals --------------------------------------
            If Trim(strGroupName1) <> "" And intT1Count > 1 Then

                dblPoPercentGrp1 = (intDelayedPOCountGrp1 / intPoCountGrp1) * 100
                dblPortPercentGrp1 = (intportDelayedGrp1 / intPortCountGrp1) * 100
                dblportValuePercentGrp1 = (dbldelayedPortValueGrp1 / dblPOValueGrp1) * 100

                strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1)
                strAnchor = GetAnchorString076Detail(strGroupString, False)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions Bold'>&nbsp;&nbsp;&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='38%' colspan='4' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & "Total</a>&nbsp;</td>")

                strAnchor = GetAnchorString076Detail(strGroupString, True)
                ' PO Count
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & "" & IIf(intPoCountGrp1 > 0, Format(intPoCountGrp1, "##,##0"), "&nbsp;") & "</a></td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & "" & IIf(intDelayedPOCountGrp1 > 0, Format(intDelayedPOCountGrp1, "##,##0"), "&nbsp;") & "</a></td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & "" & IIf(dblPoPercentGrp1 > 0, Format(dblPoPercentGrp1, "##,##0.00") & "%", "&nbsp;") & "</a></td>")

                If blnShowPort Then   ' Port Count
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & "" & IIf(intPortCountGrp1 > 0, Format(intPortCountGrp1, "##,##0"), "&nbsp;") & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & "" & IIf(intportDelayedGrp1 > 0, Format(intportDelayedGrp1, "##,##0"), "&nbsp;") & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & "" & IIf(dblPortPercentGrp1 > 0, Format(dblPortPercentGrp1, "##,##0.00") & "%", "&nbsp;") & "</a></td>")
                End If

                ' Values
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & "" & IIf(dblPOValueGrp1 > 0, Format(dblPOValueGrp1, "##,##0.00"), "&nbsp;") & "</a></td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & "" & IIf(dbldelayedPortValueGrp1 > 0, Format(dbldelayedPortValueGrp1, "##,##0.00"), "&nbsp;") & "</a></td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTop BorderRightSilver questions Bold'>" & strAnchor & "" & IIf(dblportValuePercentGrp1 > 0, Format(dblportValuePercentGrp1, "##,##0.00") & "%", "&nbsp;") & "</a></td>")

                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            End If

            ' -------------------------------------------------------------------------
        End While       ' Group Loop

        ' ---- Print Summary - Grand Totals ---------------------------------------

        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
        strAnchor = GetAnchorString076Detail("", False)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='40%' colspan='5' align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & strAnchor & "Grand Total</a>&nbsp;</td>")

        GranddblPoPercent = (GrandintDelayedPOCount / GrandintPoCount) * 100
        GranddblPortPercent = (GrandintportDelayed / GrandintPortCount) * 100
        GranddblportValuePercent = (GranddbldelayedPortValue / GranddblPOValue) * 100

        strAnchor = GetAnchorString076Detail("", True)
        ' PO Count
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRight questions Bold'>" & strAnchor & "" & IIf(GrandintPoCount > 0, Format(GrandintPoCount, "##,##0"), "&nbsp;") & "</a></td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRight questions Bold'>" & strAnchor & "" & IIf(GrandintDelayedPOCount > 0, Format(GrandintDelayedPOCount, "##,##0"), "&nbsp;") & "</a></td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRight questions Bold'>" & strAnchor & "" & IIf(GranddblPoPercent > 0, Format(GranddblPoPercent, "##,##0.00") & "%", "&nbsp;") & "</a></td>")

        If blnShowPort Then   ' Port Count
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & strAnchor & "" & IIf(GrandintPortCount > 0, Format(GrandintPortCount, "##,##0"), "&nbsp;") & "</a></td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRight questions Bold'>" & strAnchor & "" & IIf(GrandintportDelayed > 0, Format(GrandintportDelayed, "##,##0"), "&nbsp;") & "</a></td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRight questions Bold'>" & strAnchor & "" & IIf(GranddblPortPercent > 0, Format(GranddblPortPercent, "##,##0.00") & "%", "&nbsp;") & "</a></td>")
        End If

        ' Values
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & strAnchor & "" & IIf(GranddblPOValue > 0, Format(GranddblPOValue, "##,##0.00"), "&nbsp;") & "</a></td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRight questions Bold'>" & strAnchor & "" & IIf(GranddbldelayedPortValue > 0, Format(GranddbldelayedPortValue, "##,##0.00"), "&nbsp;") & "</a></td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>" & strAnchor & "" & IIf(GranddblportValuePercent > 0, Format(GranddblportValuePercent, "##,##0.00") & "%", "&nbsp;") & "</a></td>")

        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr></table><br /><br /><br />")

        ' -------------------------------------------------------------------------

    End Sub
    Public Sub FormatReportColumn076Summary(ByVal intMode As Integer)
        Dim strValue, strValue2, strColumnHeading As String

        strColumnHeading = "" : strValue = "" : strValue2 = ""

        If Trim(strXCaption(0)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(2))
        strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", " ") & " "

        MISReportFx.PutValue(intMode, "<table id='tblHeader1' class='tblHeader1' cellspacing='0' cellpadding='2' border='0' width='100%'>")
        MISReportFx.PutValue(intMode, "<tr>")

        MISReportFx.PutValue(intMode, "<td colspan='5' width='40%'  align=center valign=middle class='Header silver BorderLeftSilver BorderTopSilver  BorderRightWhite  questions Bold'>")
        MISReportFx.PutValue(intMode, "<big>&nbsp;</big></td>")
        MISReportFx.PutValue(intMode, "<td width='16%' colspan='3' align=center valign=middle class='Header silver BorderTopSilver BorderRightWhite questions Bold'>" & IIf(Val(arrParamString(32)) = -1, "PO Item", "PO") & "</td>")
        If blnShowPort Then MISReportFx.PutValue(intMode, "<td width='12%' colspan='3' align=center valign=middle class='Header silver BorderTopSilver BorderRightWhite questions Bold'>Ports</td>")
        MISReportFx.PutValue(intMode, "<td width='8%' colspan='3' align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questions Bold'>Value in " & strRepCurrSymbol & "</td>")
        MISReportFx.PutValue(intMode, "</tr>")

        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td colspan='5' width='40%' align=center valign=middle class='Header silver BorderLeftSilver BorderRightWhite questions Bold'>")
        MISReportFx.PutValue(intMode, "" & strColumnHeading & "</td>")

        ' Order
        MISReportFx.PutValue(intMode, "<td width='4%' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questions Bold'>Total</td>")
        MISReportFx.PutValue(intMode, "<td width='4%' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questions Bold'>Delayed</td>")
        MISReportFx.PutValue(intMode, "<td width='4%' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questions Bold'>% age</td>")

        If blnShowPort Then             ' Port 
            MISReportFx.PutValue(intMode, "<td width='4%' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questions Bold'>Total</td>")
            MISReportFx.PutValue(intMode, "<td width='4%' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questions Bold'>Delayed</td>")
            MISReportFx.PutValue(intMode, "<td width='4%' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questions Bold'>% age</td>")
        End If

        ' Value
        MISReportFx.PutValue(intMode, "<td width='4%' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questions Bold'>Total</td>")
        MISReportFx.PutValue(intMode, "<td width='4%' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questions Bold'>Delayed</td>")
        MISReportFx.PutValue(intMode, "<td width='4%' align=center valign=middle class='Header silver BorderTopWhite BorderRightSilver questions Bold'>% age</td>")
    End Sub
    Private Function GetAnchorString076Detail(ByVal ReplaceStringValue As String, Optional ByVal Detail As Boolean = True, Optional ByVal CalledFromDetail As Boolean = False) As String
        If MISReportFx.OpenMode > 5 Then Return ""

        Dim strAnchorString, strDrillParamInfo, strDrillParamText, strDrillFullText As String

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
        ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") & "32~" & IIf(CalledFromDetail, 1, IIf(Detail, 1, 0))
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & IIf(Detail, 1, 0) & Chr(34) & ", " _
             & Chr(34) & "MIS076" & Chr(34) & ", " _
             & Chr(34) & "401097000" & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamInfo, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillFullText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strRowDataString, "#", "%23"), "&", "%26") & Chr(34) & ")'>"
        ' -------------------------------------------------------------------------

        Return strAnchorString
    End Function

    Public Function GeneratePerformanceReportQuery() As String
        Dim strQuery, strView, strView_2, strDelayedPOCount, strDelayedPortCount, strDelayedPortValue, strTgtDtField, strPOShpDtField, strPortShpDtField, strWhere As String

        strRepCurrSymbol = "" : strWhere = "" : strColumnCaptionForValue = ""

        ' -- Date Field ----------------------------------------------------
        If Val(arrParamString(25)) = 1 Then       ' Original Delivery Target Date
            strTgtDtField = "POItemHdr.ConfirmDelDt"
        Else                                    ' Latest Delivery Target Date
            strTgtDtField = "ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)"
        End If

        If Val(arrParamString(26)) = 2 Then       ' Inspection
            strPOShpDtField = " dbo.FinalInspectionDateWithoutPort(POItemHdr.pRowID,'SYS0000003') "
            strPortShpDtField = " dbo.FinalInspectionDateWithPort(POItemHdrShipToDtl.POItemHdrID,POItemHdrShipToDtl.ShipToID,'SYS0000003')  "
        Else                                    ' Shipment
            strPOShpDtField = "POItemHdr.ShipDt"
            strPortShpDtField = "POItemHdrShipToDtl.ShipDt"
        End If
        ' ------------------------------------------------------------------

        ' -- Cell Value ----------------------------------------------------

        If (Val(arrParamString(32)) = -1) Then
            strDelayedPOCount = "SUM((Case When DateDiff(dd," & strTgtDtField & ", ISNULL(" & strPOShpDtField & ",getdate()) ) <= 0 Then 0 Else 1 End)) "
        Else
            strDelayedPOCount = "(Case When DateDiff(dd, Min(" & strTgtDtField & "), Max(ISNULL(" & strPOShpDtField & ",getdate()) ) ) <= 0 Then 0 Else 1 End) "
        End If

        strDelayedPortCount = "(Case When DateDiff(dd, Min(" & strTgtDtField & "), Max(ISNULL(" & strPortShpDtField & ",ISNULL(" & strPOShpDtField & ",getdate())) ) ) <= 0 Then 0 Else 1 End) "

        strDelayedPortValue = "SUM((Case When DateDiff(dd," & strTgtDtField & ", ISNULL(" & strPortShpDtField & ",ISNULL(" & strPOShpDtField & ",getdate())) ) <= 0 Then 0 " & _
                        " Else ISNULL(POItemHdrShipToDtl.ShippedValue,POItemHdr.ShippedValue) * Convert(float,ISNULL(gdCurr.ConvUS,1)) End)) "
        'If (Val(arrParamString(32)) = -1) Then
        '    strDelayedPortValue = "SUM((Case When DateDiff(dd," & strTgtDtField & ", ISNULL(" & strPortShpDtField & ",ISNULL(" & strPOShpDtField & ",getdate())) ) <= 0 Then 0 " & _
        '        " Else ISNULL(POItemHdrShipToDtl.ShippedValue,POItemHdr.ShippedValue) * Convert(float,ISNULL(gdCurr.ConvUS,1)) End)) "
        'Else
        '    strDelayedPortValue = "(Case When DateDiff(dd, Min(" & strTgtDtField & "), Max(ISNULL(" & strPortShpDtField & ",ISNULL(" & strPOShpDtField & ",getdate())) ) ) <= 0 Then 0 " & _
        '        " Else SUM(ISNULL(POItemHdrShipToDtl.ShippedValue,POItemHdr.ShippedValue)) * Convert(float,Min(ISNULL(gdCurr.ConvUS,1))) End) "
        'End If



        'strDelayedPOCount = "(Case When DateDiff(dd, Min(" & strTgtDtField & "), Max(ISNULL(" & strPOShpDtField & ",getdate()) ) ) <= 0 Then 0 Else 1 End) "
        'strDelayedPortCount = "(Case When DateDiff(dd, Min(" & strTgtDtField & "), ISNULL(Max(" & strPortShpDtField & "),ISNULL(Max(" & strPOShpDtField & "),getdate())) ) <= 0 Then 0 Else 1 End) "
        'strDelayedPortValue = "(Case When DateDiff(dd, Min(" & strTgtDtField & "), ISNULL(Max(" & strPortShpDtField & "),ISNULL(Max(" & strPOShpDtField & "),getdate())) ) <= 0 Then 0 " & _
        '    " Else SUM(ISNULL(POItemHdrShipToDtl.ShippedValue,POItemHdr.ShippedValue)) / Convert(float,Min(ISNULL(gdCurr.ConvUS,1))) End) "
        'strDelayedPOCount = "(Case When DateDiff(dd, Min(" & strTgtDtField & "), ISNULL(Max(" & strPOShpDtField & "),getdate()) ) <= 0 Then 0 Else 1 End) "
        'strDelayedPortCount = "(Case When DateDiff(dd, Min(" & strTgtDtField & "), ISNULL(Max(" & strPortShpDtField & "),ISNULL(Max(" & strPOShpDtField & "),getdate())) ) <= 0 Then 0 Else 1 End) "
        'strDelayedPortValue = "(Case When DateDiff(dd, Min(" & strTgtDtField & "), ISNULL(Max(" & strPortShpDtField & "),ISNULL(Max(" & strPOShpDtField & "),getdate())) ) <= 0 Then 0 " & _
        '    " Else SUM(ISNULL(POItemHdrShipToDtl.ShippedValue,POItemHdr.ShippedValue)) / Convert(float,Min(ISNULL(gdCurr.ConvUS,1))) End) "
        ' ------------------------------------------------------------------

        ' -- To calc Curr Conv ' -- Cell Value ----------------------------------
        strRepCurrSymbol = Trim(MISReportFx.CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name))
        strColumnCaptionForValue &= "Value in " & strRepCurrSymbol
        strJoinON &= " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'') " & _
            " 	And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
            " 			Where gdCurr1.GenRowID = gdCurr.GenRowID " & _
            "               And gdCurr.ConvUS > 0 And gdCurr1.ConvDate <= POItemHdr.ShipDt" & _
            "           Order by ConvDate Desc) "
        ' ------------------------------------------------------------------

        ' -- Where Clause - Date Type & Range ------------------------------
        Select Case Val(arrParamString(22))
            Case 1
                strWhere &= " and  ISNULL(POHdr.BuyerPODt, POHdr.ReciptDate)>=" & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " _
                    & " And ISNULL(POHdr.BuyerPODt, POHdr.ReciptDate)<=" & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & "  "
            Case 2
                strWhere &= " and  POItemHdr.ConfirmDelDt >=" & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " _
                    & " And  POItemHdr.ConfirmDelDt <=" & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
            Case 3
                strWhere &= " and  ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt) >=" & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " _
                    & " And ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt) <=" & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
            Case 4
                strWhere &= " and  POItemHdr.ShipDt >=" & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " _
                    & " And POItemHdr.ShipDt <=" & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
            Case Else
                ' - DO Nothing
        End Select
        '=============================Added by Vinay Rai================================
        Select Case Val(arrParamString(36))
            Case 1
                strWhere &= " And POItemHdr.ShippedQty<POItemHdr.Qty "

            Case 2
                strWhere &= " And POItemHdr.ShippedQty>=POItemHdr.Qty "
            Case Else
                ' DO Nothing
        End Select
        ' ------------------------------------------------------------------

        ' -- PO Types ------------------------------------------------------
        strWhere &= " And Convert(int, POHdr.POType) < 50 "
        If Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then
            strWhere &= " And Convert(int, POHdr.POType) in (" & Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) & ") "
        End If
        ' ------------------------------------------------------------------

        ' -- Build Query ---------------------------------------------------

        If (Val(arrParamString(32)) = -1) Then ' Item Wise
            strView = " Select a.GroupName1, a.GroupName2, a.GroupName3, a.GroupID1, a.GroupID2, a.GroupID3, " & _
                       " SUM(a.ItemCount) AS TotalPOS, SUM(a.YValue1) as DelayedPOs, " & _
                       " ((Convert(float,SUM(a.YValue1))/Convert(float,SUM(a.ItemCount))) * 100) as POPercent,  SUM(a.YValue2) as TotalValue " & _
                       " From (Select POHdr.pRowID, Count(" & IIf(Val(MISReportFx.CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~67")) > 0, _
                                                                "POItemHdr.pRowID", "Distinct POItemHdr.ItemID") & ") As ItemCount, POHdr.BuyerPONo, POhdr.IIPONo, "
        Else ' PO Wise
            strView = " Select a.GroupName1, a.GroupName2, a.GroupName3, a.GroupID1, a.GroupID2, a.GroupID3, " & _
                " Count(a.pRowID) AS TotalPOS, SUM(a.YValue1) as DelayedPOs, " & _
                " ((Convert(float,SUM(a.YValue1))/Convert(float,Count(a.pRowID))) * 100) as POPercent,  SUM(a.YValue2) as TotalValue " & _
                " From (Select POHdr.pRowID, POHdr.BuyerPONo, POhdr.IIPONo, "
        End If

        strView_2 = " Select b.GroupName1, b.GroupName2, b.GroupName3, b.GroupID1, b.GroupID2, b.GroupID3, " & _
            " Count(b.pRowID) AS TotalPOS, SUM(b.YValue1) as DelayedPOs, " & _
            " ((Convert(float,SUM(b.YValue1))/Convert(float,Count(b.pRowID))) * 100) as POpercent, SUM(b.YValue2) as TotalPortValuedelayed " & _
            " From (Select POHdr.pRowID, ISNULL(POItemHdrShipToDtl.ShipToID, ISNULL(POHdr.ShipTo,'')) as ShipToID, "


        strView &= " " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, "

        strView_2 &= " " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, "

        strView &= " (" & strDelayedPOCount & ") As YValue1, (SUM(POItemHdr.ShippedValue)) * convert(float,Max(ISNULL(gdCurr.ConvUS,1))) As YValue2 "

        strView_2 &= " (" & strDelayedPortCount & ") As YValue1,(" & strDelayedPortValue & ") As YValue2 "

        Dim strViewGroup As String = ""

        strViewGroup &= " Group By POHdr.pRowID, " & IIf(Trim(strXValueIDs(0)) = "", "", Trim(strXValueIDs(0)) & IIf(Trim(strXValue(0)) = "", "", ",")) & " " & _
            " " & IIf(Trim(strXValue(0)) = "", "", Trim(strXValue(0)) & IIf(Trim(strXValueIDs(1)) = "", "", ",")) & " " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "", Trim(strXValueIDs(1)) & IIf(Trim(strXValue(1)) = "", "", ",")) & " " & _
            " " & IIf(Trim(strXValue(1)) = "", "", Trim(strXValue(1)) & IIf(Trim(strXValueIDs(2)) = "", "", ",")) & " " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "", Trim(strXValueIDs(2)) & IIf(Trim(strXValue(2)) = "", "", ",")) & " " & _
            " " & IIf(Trim(strXValue(2)) = "", "", Trim(strXValue(2)) & " ") & " "


        strView &= " From POHdr " & _
            " Inner Join POItemHdr on POHdr.pRowID = POItemHdr.POID /* And POItemHdr.ShipDt is not null */ " & _
            " " & strJoinON & " " & _
            " Where 1=1 " & strWhere & " " & strAddOnWhere & " " & strViewGroup & ",POHdr.BuyerPONo,POHdr.IIPONo "

        strView_2 &= " From POHdr " & _
            " Inner Join POItemHdr on POHdr.pRowID = POItemHdr.POID /* And POItemHdr.ShipDt is not null */ " & _
            " Left join POItemHdrShipToDtl on POItemHdr.pRowID=  POItemHdrShipToDtl.POItemHdrID " & _
            " " & strJoinON & " " & _
            " Where 1=1 " & strWhere & " " & strAddOnWhere & " " & strViewGroup & ", POItemHdrShipToDtl.ShipToID,POHdr.ShipTo "

        strView &= " ) a Group by a.GroupName1,a.GroupName2,a.GroupName3,a.GroupID1,a.GroupID2, a.GroupID3  "
        strView_2 &= " ) b Group by b.GroupName1, b.GroupName2, b.GroupName3, b.GroupID1, b.GroupID2, b.GroupID3 "
        ' ------------------------------------------------------------------

        ' =================== Build Main Queries ==================================================================
        strQuery = " Select ao.GroupName1, ao.GroupName2, ao.GroupName3, ao.GroupID1, ao.GroupID2, ao.GroupID3, " & _
            " ao.TotalPOS, ao.DelayedPOS, ao.POPercent, BO.TotalPOs as TotalPOPort, BO.DelayedPOS as TotalPOPortDelays, " & _
            " BO.PoPercent as POPortDelaysPercent, AO.totalValue, BO.totalPortValuedelayed, " & _
            " case when AO.totalValue=0 then 0 else  (BO.totalPortValuedelayed/AO.totalValue)*100 end as PoValueDelayedPercent" & _
            " From (" & strView & ") ao " & _
            " Left join (" & strView_2 & ") bo on bo.GroupName1 = ao.GroupName1 and ao.GroupName2 = bo.GroupName2 and ao.GroupName3 = bo.GroupName3 " & _
            " Order By ao.GroupName1, ao.GroupName2, ao.GroupName3"
        ' =========================================================================================================

        Return strQuery
    End Function
#End Region

#Region " Performance Report - Details "
    Private Sub GeneratePerformanceReportDetail(ByVal intMode As Integer)
        Dim i, j, k, intT1Count, intT2Count, intT3Count, iVal As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strPOID, strPOItemHdrID, sVal, strValue, strAnchor As String


        Dim intPoCountGrp1, intPoCountGrp2, intPoCountGrp3, intDelayedPOCountGrp1, intDelayedPOCountGrp2, intDelayedPOCountGrp3, _
            intPortCountGrp1, intPortCountGrp2, intPortCountGrp3, intportDelayedGrp1, intportDelayedGrp2, intportDelayedGrp3 As Integer


        Dim GroupcolSpan, PortcolSpan As Integer


        Dim blnGroup1Printed, blnGroup2Printed, blnGroup3Printed As Boolean

        '----------------------------------------------------------
        Dim arrPorts As New ArrayList()
        Dim arrColConfig As New ArrayList()
        Dim blnPODelayed As Boolean
        Dim xyz, portIndex, intinnerloop As Integer
        Dim arrColValues As ArrayList
        Dim dr0() As DataRow
        FormatReportColumn076Detail(intMode, arrPorts, arrColConfig)

        ' ---- If No Data ---------------------------------------------------------

        ' -------------------------------------------------------------------------

        i = 0 : j = 0

        GrandintPoCount = 0 : GrandintDelayedPOCount = 0 : GrandintPortCount = 0 : GrandintportDelayed = 0
        GroupcolSpan = 0 : PortcolSpan = 0

        While i < dtTemp.Rows.Count             ' Main Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : blnGroup1Printed = False
            intPoCountGrp1 = 0 : intDelayedPOCountGrp1 = 0 : intPortCountGrp1 = 0 : intportDelayedGrp1 = 0

            Do While i < dtTemp.Rows.Count             ' One Group 1 Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit Do
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : blnGroup2Printed = False
                intPoCountGrp2 = 0 : intDelayedPOCountGrp2 = 0 : intPortCountGrp2 = 0 : intportDelayedGrp2 = 0

                While i < dtTemp.Rows.Count     ' One Group 2 Loop
                    If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Then Exit While
                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))
                    strPOItemHdrID = "" : blnGroup3Printed = False
                    intPoCountGrp3 = 0 : intDelayedPOCountGrp3 = 0 : intPortCountGrp3 = 0 : intportDelayedGrp3 = 0

                    Do While i < dtTemp.Rows.Count             ' One Group 3 Loop
                        If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Or strGroupID3 <> dtTemp.Rows(i).Item("GroupID3") Then Exit Do
                        strPOID = Trim(dtTemp.Rows(i).Item("pRowID"))

                        If Val(arrParamString(32)) = 1 Then
                            iVal = dtTemp.Select("pRowID = '" & strPOID & "' AND DelayDays > 0").Length
                            If iVal < 1 Then
                                iVal = dtTemp.Select("pRowID = '" & strPOID & "'").Length
                                intPortCountGrp1 += iVal : intPortCountGrp2 += iVal : intPortCountGrp3 += iVal : GrandintPortCount += iVal
                                intPoCountGrp1 += 1 : intPoCountGrp2 += 1 : intPoCountGrp3 += 1 : GrandintPoCount += 1
                                While i < dtTemp.Rows.Count AndAlso strPOID = Trim(dtTemp.Rows(i).Item("pRowID"))
                                    i += 1
                                End While
                                'Exit Do
                                Continue Do
                            End If
                        End If

                        ' ---- Print Group Header 1 -----------------------------------------------
                        If Trim(strGroupID1) <> "" And Not blnGroup1Printed Then
                            'strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1)
                            'strAnchor = GetAnchorString076Detail(strGroupString, False, True)

                            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='40%'  colspan='" & IIf(blnLdate, 6, 5) + IIf(blnShipDate, 1, 0) + IIf(blnPODt, 1, 0) + IIf(blnInspDt, 1, 0) & "' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver questions Bold' >" & Trim(strGroupName1) & "</td>")
                            For k = 1 To arrColConfig.Item(6) + intDelayReason
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight BorderTopSilver questions Bold'>&nbsp;</td>")
                            Next
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRightSilver BorderTopSilver questions Bold'>&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

                            blnGroup1Printed = True : intT2Count = 0 : intT1Count = 0
                        End If

                        ' -------------------------------------------------------------------------

                        ' ---- Print Group Header 2 -----------------------------------------------
                        If Trim(strGroupName2) <> "" And Not blnGroup2Printed Then

                            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='1%' align='left' valign='top' class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td  colspan='" & IIf(blnLdate, 5, 4) + IIf(blnShipDate, 1, 0) + IIf(blnPODt, 1, 0) + IIf(blnInspDt, 1, 0) & "' width='38%' align='left' valign='top' class='BorderRight " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>" & Trim(strGroupName2) & "</td>")
                            For k = 1 To arrColConfig.Item(6) + intDelayReason
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;</td>")
                            Next
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRightSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

                            blnGroup2Printed = True : intT3Count = 0 : intT2Count = 0
                        End If
                        ' -------------------------------------------------------------------------

                        ' ---- Print Group Header 3 -----------------------------------------------
                        If Trim(strGroupName3) <> "" And Not blnGroup3Printed Then
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 2, "class='yellow'", "") & ">")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='1%' align='left' valign='top' class='BorderLeftSilver " & IIf(intReportLevel < 2, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='1%' align='left' valign='top' class=' " & IIf(intReportLevel < 2, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td  colspan='" & IIf(blnLdate, 4, 3) + IIf(blnShipDate, 1, 0) + IIf(blnPODt, 1, 0) + IIf(blnInspDt, 1, 0) & "' width='38%' align='left' valign='top' class='BorderRight " & IIf(intReportLevel < 2, "BorderTopSilver", "BorderTop") & " " & IIf(intReportLevel > 2, "NinePX", "questions") & "'" & IIf(intReportLevel < 3, " bold ", "") & "   >" & Trim(dtTemp.Rows(i).Item("GroupName3")) & "&nbsp;</td>")
                            For k = 1 To arrColConfig.Item(6) + intDelayReason
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight " & IIf(intReportLevel < 2, "BorderTopSilver", "BorderTop") & " " & IIf(intReportLevel > 2, "NinePX", "questions") & "' Bold>&nbsp;</td>")
                            Next
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRightSilver " & IIf(intReportLevel < 2, "BorderTopSilver", "BorderTop") & " " & IIf(intReportLevel > 2, "NinePX", "questions") & "' Bold>&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

                            blnGroup3Printed = True : intT3Count = 0
                        End If
                        ' -------------------------------------------------------------------------

                        ' ---- Print Details - Left Side ------------------------------------------
                        GroupcolSpan = 0
                        If MISReportFx.OpenMode = 0 Then
                            strAnchor = "<a  class='questions'  href=javascript:CallForm(" & Chr(34) & "BPO" & Chr(34) & "," & Chr(34) & Trim(strPOID) & Chr(34) & "," & Chr(34) & Chr(34) & ")>"
                        End If
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                        strValue = "<td width='1%' colspan=3 align='center' valign='top' class='BorderTop BorderLeftSilver questions '>&nbsp;</td>"
                        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

                        strValue = "<td width='4%'  align='center' valign='top' class='BorderTop BorderRight  questions '>" & strAnchor & IIf(Trim(dtTemp.Rows(i).Item("BuyerPONo")) <> "", Trim(dtTemp.Rows(i).Item("BuyerPONo")), IIf(Trim(dtTemp.Rows(i).Item("IIPONo")) <> "", Trim(dtTemp.Rows(i).Item("IIPONo")), MISReportFx.FrontObject.removeZeros(Trim(strPOID), 3))) & " "
                        strValue &= "</a></td>"
                        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

                        ' PO Date
                        If blnPODt Then
                            strValue = "<td width='4%' align='center' valign='top' class='BorderTop BorderRight questions' nowrap>"
                            strValue &= MISReportFx.CommonFxn.DateCheck.DateToString(dtTemp.Rows(i).Item("BuyerPODt"), MISReportFx.DateFormat, True, False)
                            strValue &= "</td>"
                            MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
                        End If

                        ' Original Delivery Date
                        strValue = "<td width='4%' align='center' valign='top' class='BorderTop BorderRight questions' nowrap>"
                        strValue &= MISReportFx.CommonFxn.DateCheck.DateToString(dtTemp.Rows(i).Item("CancelDt"), MISReportFx.DateFormat, True, False)
                        strValue &= "</td>"
                        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

                        If blnLdate Then
                            strValue = "<td width='4%' align='center' valign='top' class='BorderTop BorderRight questions' nowrap>"
                            strValue &= MISReportFx.CommonFxn.DateCheck.DateToString(dtTemp.Rows(i).Item("latestdate"), MISReportFx.DateFormat, True, False)
                            strValue &= "</td>"
                            MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
                        End If
                        If blnShipDate Then
                            strValue = "<td width='4%' align='center' valign='top' class='BorderTop BorderRight questions' nowrap>"
                            strValue &= MISReportFx.CommonFxn.DateCheck.DateToString(dtTemp.Rows(i).Item("ShipDt"), MISReportFx.DateFormat, True, False)
                            strValue &= "</td>"
                            MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
                        End If

                        ' Final Inspection Date
                        If blnInspDt Then
                            strValue = "<td width='4%' align='center' valign='top' class='BorderTop BorderRight questions' nowrap>"
                            strValue &= MISReportFx.CommonFxn.DateCheck.DateToString(dtTemp.Rows(i).Item("FinalInspDt"), MISReportFx.DateFormat, True, False)
                            strValue &= "</td>"
                            MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
                        End If

                        If (arrColConfig(0) = 1) Then
                            strValue = "<td width='4%' align='left' valign='top' class='BorderTop BorderRight questions'>&nbsp;"
                            strValue &= Trim(dtTemp.Rows(i).Item("Customer"))
                            strValue &= "</td>"
                            MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
                            GroupcolSpan += 1
                        End If
                        If (arrColConfig(1) = 1) Then
                            strValue = "<td width='4%' align='left' valign='top' class='BorderTop BorderRight questions'>&nbsp; "
                            strValue &= Trim(dtTemp.Rows(i).Item("Department"))
                            strValue &= "</td>"
                            MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
                            GroupcolSpan += 1
                        End If
                        If (arrColConfig(2) = 1) Then
                            strValue = "<td width='4%' align='left' valign='top' class='BorderTop BorderRight questions'>&nbsp; "
                            strValue &= Trim(dtTemp.Rows(i).Item("Vendor"))
                            strValue &= "</td>"
                            MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
                            GroupcolSpan += 1
                        End If
                        If (arrColConfig(3) = 1) Then
                            strValue = "<td width='4%' align='left' valign='top' class='BorderTop BorderRight questions'>&nbsp; "
                            strValue &= Trim(dtTemp.Rows(i).Item("Team"))
                            strValue &= "</td>"
                            MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
                            GroupcolSpan += 1
                        End If
                        If (arrColConfig(4) = 1) Then
                            strValue = "<td width='4%' align='left' valign='top' class='BorderTop BorderRight questions'>&nbsp; "
                            strValue &= Trim(dtTemp.Rows(i).Item("MR"))
                            strValue &= "</td>"
                            MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
                            GroupcolSpan += 1
                        End If

                        If (arrColConfig(5) = 1) Then
                            strValue = "<td width='4%' align='left' valign='top' class='BorderTop BorderRight questions'>&nbsp; "
                            strValue &= Trim(dtTemp.Rows(i).Item("QR"))
                            strValue &= "</td>"
                            MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
                            GroupcolSpan += 1
                        End If

                        ' ------ Print Ports ------------------------------------------------------
                        intPoCountGrp1 += 1 : intPoCountGrp2 += 1 : intPoCountGrp3 += 1 : GrandintPoCount += 1
                        blnPODelayed = False : arrColValues = New ArrayList()
                        For xyz = 0 To arrPorts.Count - 1


                            dr0 = dtTemp.Select("pRowID = '" & strPOID & "' AND Port = '" & Trim(arrPorts(xyz)) & "'")
                            sVal = "-"
                            If dr0.Length > 0 Then
                                sVal = "0"
                                intPortCountGrp1 += 1 : intPortCountGrp2 += 1 : intPortCountGrp3 += 1 : GrandintPortCount += 1
                                If dr0(0).Item("DelayDays") > 0 Then
                                    sVal = Format(dr0(0).Item("DelayDays"), "##,##0")
                                    blnPODelayed = True
                                    intportDelayedGrp1 += 1 : intportDelayedGrp2 += 1 : intportDelayedGrp3 += 1 : GrandintportDelayed += 1
                                End If
                            End If

                            strValue = "<td width='4%' align='right' valign='top' class='BorderTop " & IIf(xyz = arrPorts.Count - 1 + intDelayReason, "BorderRightSilver", "BorderRight") & " questions'>&nbsp;" & sVal & "</td>"
                            MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

                        Next

                        If intDelayReason > 0 Then
                            strValue = "<td width='4%' align='left' valign='top' class='BorderTop BorderRight questions'>&nbsp; "
                            strValue &= Trim(dtTemp.Rows(i).Item("DelayRemarks"))
                            strValue &= "</td>"
                            MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
                            GroupcolSpan += 1
                        End If

                        strValue = "<td width='4%' align='left' valign='top' class='BorderTop BorderRightSilver questions'>&nbsp; "
                        strValue &= Trim(dtTemp.Rows(i).Item("PORemarks"))
                        strValue &= "</td>"
                        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

                        Do While i < dtTemp.Rows.Count             ' One Group 4 Loop
                            If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") _
                                Or strGroupID3 <> dtTemp.Rows(i).Item("GroupID3") Or strPOID <> Trim(dtTemp.Rows(i).Item("pRowID")) Then Exit Do
                            i += 1
                        Loop
                        ' -------------------------------------------------------------------------

                        '' ------ Print Ports - OLD LOGIC ------------------------------------------
                        'intPoCountGrp1 += 1 : intPoCountGrp2 += 1 : intPoCountGrp3 += 1 : GrandintPoCount += 1
                        'blnPODelayed = False : arrColValues = New ArrayList()
                        'For xyz = 0 To arrPorts.Count - 1
                        '    arrColValues.Add("-")
                        'Next

                        'Do While i < dtTemp.Rows.Count             ' One Group 4 Loop
                        '    If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") _
                        '        Or strGroupID3 <> dtTemp.Rows(i).Item("GroupID3") Or strPOID <> Trim(dtTemp.Rows(i).Item("pRowID")) Then Exit Do

                        '    portIndex = arrPorts.BinarySearch(dtTemp.Rows(i).Item("Port"))
                        '    If (portIndex >= 0) Then
                        '        arrColValues(portIndex) = dtTemp.Rows(i).Item("DelayDays")

                        '        intPortCountGrp1 += 1 : intPortCountGrp2 += 1 : intPortCountGrp3 += 1 : GrandintPortCount += 1

                        '        If (dtTemp.Rows(i).Item("DelayDays") > 0) Then
                        '            blnPODelayed = True
                        '            intportDelayedGrp1 += 1 : intportDelayedGrp2 += 1 : intportDelayedGrp3 += 1 : GrandintportDelayed += 1
                        '        End If
                        '    End If
                        '    i += 1
                        'Loop

                        'For intinnerloop = 0 To arrColValues.Count - 1
                        '    strValue = "<td width='4%' align='right' valign='top' class='BorderTop " & IIf(intinnerloop = arrColValues.Count - 1, "BorderRightSilver", "BorderRight") & " questions'>&nbsp; "
                        '    strValue &= arrColValues(intinnerloop)
                        '    strValue &= "</td>"
                        '    MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
                        'Next
                        '' -------------------------------------------------------------------------

                        If blnPODelayed Then
                            intDelayedPOCountGrp1 += 1 : intDelayedPOCountGrp2 += 1 : intDelayedPOCountGrp3 += 1 : GrandintDelayedPOCount += 1
                        End If

                        intT3Count += 1
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                    Loop        ' Detail Loop
                    '' ---- Print Group 3 Footer - Totals --------------------------------------

                    If Trim(strGroupName3) <> "" And intT3Count > 0 And Val(arrParamString(72)) = 1 And (Val(arrParamString(32)) <> 1 Or intDelayedPOCountGrp3 > 0) Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 2, "class='yellow'", "") & ">")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' colspan='2' align='left' valign='top' class='BorderTop BorderLeftSilver  " & IIf(intReportLevel > 2, "NinePX", "questions") & " Bold'>&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='38%'  colspan='" & IIf(blnLdate, 4, 3) + IIf(blnShipDate, 1, 0) + IIf(blnPODt, 1, 0) + IIf(blnInspDt, 1, 0) & "' align='left' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questions") & " Bold'>Sub Total&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' colspan=" & GroupcolSpan & " align='Center' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questions") & " Bold'>" & Format(intDelayedPOCountGrp3, "##,##0") & " POs delayed out of total " & Format(intPoCountGrp3, "##,##0") & " POs" & "</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' colspan=" & arrPorts.Count & " align='Center' valign='top' class='BorderTop BorderRightSilver " & IIf(intReportLevel > 2, "NinePX", "questions") & " Bold'>" & IIf(arrPorts.Count > 1, Format(intportDelayedGrp3, "##,##0") & " Ports delayed out of total " & Format(intPortCountGrp3, "##,##0") & " Ports", "&nbsp;") & "</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='Center' valign='top' class='BorderTop BorderRightSilver " & IIf(intReportLevel > 2, "NinePX", "questions") & " Bold'></td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                    End If
                    intT2Count += 1
                    ' -------------------------------------------------------------------------
                End While       ' Group Loop
                ' ---- Print Group 2 Footer - Totals --------------------------------------
                If Trim(strGroupName2) <> "" And intT2Count > 0 And Val(arrParamString(72)) = 1 And (Val(arrParamString(32)) <> 1 Or intDelayedPOCountGrp2 > 0) Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel > 2, "", "class='yellow'") & ">")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td  align='left' valign='top' class='BorderTop  BorderLeftSilver questions Bold'>&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td  align='left' colspan=" & IIf(blnLdate, 5, 4) + IIf(blnShipDate, 1, 0) + IIf(blnPODt, 1, 0) + IIf(blnInspDt, 1, 0) & " valign='top' class='BorderTop BorderRight questions Bold'>Sub Total&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' colspan=" & GroupcolSpan & " align='Center' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questions") & " Bold'>" & Format(intDelayedPOCountGrp2, "##,##0") & " POs delayed out of total " & Format(intPoCountGrp2, "##,##0") & " POs" & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' colspan=" & arrPorts.Count & " align='Center' valign='top' class='BorderTop BorderRightSilver " & IIf(intReportLevel > 2, "NinePX", "questions") & " Bold'>" & IIf(arrPorts.Count > 1, Format(intportDelayedGrp2, "##,##0") & " Ports delayed out of total " & Format(intPortCountGrp2, "##,##0") & " Ports", "&nbsp;") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='Center' valign='top' class='BorderTop BorderRightSilver " & IIf(intReportLevel > 2, "NinePX", "questions") & " Bold'></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                End If
                intT1Count += 1
                ' -------------------------------------------------------------------------
            Loop       ' Group Loop
            ' ---- Print Group 1 Footer - Totals --------------------------------------
            If Trim(strGroupName1) <> "" And intT1Count > 0 And Val(arrParamString(72)) = 1 And (Val(arrParamString(32)) <> 1 Or intDelayedPOCountGrp1 > 0) Then
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='38%' colspan='" & IIf(blnLdate, 6, 5) + IIf(blnShipDate, 1, 0) + IIf(blnPODt, 1, 0) + IIf(blnInspDt, 1, 0) & "' align='left' valign='top' class='BorderTop BorderLeftSilver BorderRight questions Bold'> Total&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' colspan=" & GroupcolSpan & " align='center' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questions") & " Bold'>" & Format(intDelayedPOCountGrp1, "##,##0") & " POs delayed out of total " & Format(intPoCountGrp1, "##,##0") & " POs" & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' colspan=" & arrPorts.Count & " align='center' valign='top' class='BorderTop BorderRightSilver " & IIf(intReportLevel > 2, "NinePX", "questions") & " Bold'>" & IIf(arrPorts.Count > 1, Format(intportDelayedGrp1, "##,##0") & " Ports delayed out of total " & Format(intPortCountGrp1, "##,##0") & " Ports", "&nbsp;") & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='center' valign='top' class='BorderTop BorderRightSilver " & IIf(intReportLevel > 2, "NinePX", "questions") & " Bold'></td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            End If
            ' -------------------------------------------------------------------------
        End While       ' Group Loop

        ' ---- Put Header Values---------------------------------------------------
        If Val(arrParamString(71)) = 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<script>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "document.all.tdHd1.innerHTML='" & Format(GrandintPoCount, "#,##0.##") & "&nbsp;';")
            MISReportFx.PutValue(MISReportFx.OpenMode, "document.all.tdHd2.innerHTML='" & Format(GrandintPortCount, "#,##0.##") & "&nbsp;';")
            MISReportFx.PutValue(MISReportFx.OpenMode, "document.all.tdHd3.innerHTML='" & Format(GrandintDelayedPOCount, "#,##0.##") & "&nbsp;';")
            MISReportFx.PutValue(MISReportFx.OpenMode, "document.all.tdHd4.innerHTML='" & Format(GrandintportDelayed, "#,##0.##") & "&nbsp;';")
            MISReportFx.PutValue(MISReportFx.OpenMode, "document.all.tdHd5.innerHTML='" & Format((GrandintDelayedPOCount / GrandintPoCount) * 100, "#,##0.00") & "&nbsp;%';")
            MISReportFx.PutValue(MISReportFx.OpenMode, "document.all.tdHd6.innerHTML='" & Format((GrandintportDelayed / GrandintPortCount) * 100, "#,##0.00") & "&nbsp;%';")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</script>")
            '--------------------------------------------------------------------------------------------------------

        End If

        ' ---- Print Summary - Grand Totals ---------------------------------------
        If Val(arrParamString(73)) = 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='40%' colspan='" & IIf(blnLdate, 6, 5) + IIf(blnShipDate, 1, 0) + IIf(blnPODt, 1, 0) + IIf(blnInspDt, 1, 0) & "' align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>Grand Total&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' colspan=" & Math.Max(1, GroupcolSpan) & " align='center' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite  questions Bold'>" & Format(GrandintDelayedPOCount, "##,##0") & " POs delayed out of total " & Format(GrandintPoCount, "##,##0") & " POs" & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' colspan=" & arrPorts.Count & " align='center' valign='top' class='BorderTopSilver BorderBottomSilver BorderRight questions Bold'>" & IIf(arrPorts.Count > 1, Format(GrandintportDelayed, "##,##0") & " Ports delayed out of total " & Format(GrandintPortCount, "##,##0") & " Ports", "&nbsp;") & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' align='center' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'></td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr></table><br /><br /><br />")
        Else
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='40%' colspan='" & IIf(blnLdate, 6, 5) + IIf(blnShipDate, 1, 0) + IIf(blnPODt, 1, 0) + IIf(blnInspDt, 1, 0) & "' align='left' valign='top' class='BorderTopSilver'>&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' colspan=" & GroupcolSpan & " align='center' valign='top' class='BorderTopSilver questions Bold'>&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' colspan=" & arrPorts.Count & " align='center' valign='top' class='BorderTopSilver questions Bold'>&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr></table><br /><br /><br />")
        End If

        ' -------------------------------------------------------------------------

    End Sub

    Private Sub GeneratePerformanceReportDetailV1(ByVal intMode As Integer)
        Dim i, j, k, intT1Count, intT2Count, intT3Count As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strPOID, strPOItemHdrID, strValue, strAnchor As String


        Dim intPoCountGrp1, intPoCountGrp2, intPoCountGrp3, intDelayedPOCountGrp1, intDelayedPOCountGrp2, intDelayedPOCountGrp3, _
            intPortCountGrp1, intPortCountGrp2, intPortCountGrp3, intportDelayedGrp1, intportDelayedGrp2, intportDelayedGrp3 As Integer


        Dim GrandintPoCount, GrandintDelayedPOCount, GrandintPortCount, GrandintportDelayed, GroupcolSpan, PortcolSpan As Integer


        Dim blnGroup1Printed, blnGroup2Printed, blnGroup3Printed As Boolean

        '----------------------------------------------------------
        Dim arrPorts As New ArrayList()
        Dim arrColConfig As New ArrayList()
        FormatReportColumn076Detail(intMode, arrPorts, arrColConfig)

        ' ---- If No Data ---------------------------------------------------------

        ' -------------------------------------------------------------------------

        i = 0 : j = 0

        GrandintPoCount = 0 : GrandintDelayedPOCount = 0 : GrandintPortCount = 0 : GrandintportDelayed = 0
        GroupcolSpan = 0 : PortcolSpan = 0

        While i < dtTemp.Rows.Count             ' Main Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : blnGroup1Printed = False
            intPoCountGrp1 = 0 : intDelayedPOCountGrp1 = 0 : intPortCountGrp1 = 0 : intportDelayedGrp1 = 0

            Do While i < dtTemp.Rows.Count             ' One Group 1 Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit Do
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : blnGroup2Printed = False
                intPoCountGrp2 = 0 : intDelayedPOCountGrp2 = 0 : intPortCountGrp2 = 0 : intportDelayedGrp2 = 0

                While i < dtTemp.Rows.Count     ' One Group 2 Loop
                    If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Then Exit While
                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))
                    strPOItemHdrID = "" : blnGroup3Printed = False
                    intPoCountGrp3 = 0 : intDelayedPOCountGrp3 = 0 : intPortCountGrp3 = 0 : intportDelayedGrp3 = 0

                    Do While i < dtTemp.Rows.Count             ' One Group 3 Loop
                        If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Or strGroupID3 <> dtTemp.Rows(i).Item("GroupID3") Then Exit Do

                        ' ---- Print Group Header 1 -----------------------------------------------
                        If Trim(strGroupID1) <> "" And Not blnGroup1Printed Then
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='40%' colspan='" & IIf(blnLdate, 6, 5) + IIf(blnShipDate, 1, 0) + IIf(blnPODt, 1, 0) + IIf(blnInspDt, 1, 0) & "' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver questions Bold' >" & Trim(strGroupName1) & "</td>")
                            For k = 1 To arrColConfig.Item(6)
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(k = arrColConfig.Item(6), "BorderRightSilver", "BorderRight") & " BorderTopSilver questions Bold'>&nbsp;</td>")
                            Next
                            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

                            blnGroup1Printed = True : intT2Count = 0 : intT1Count = 0
                        End If

                        ' -------------------------------------------------------------------------

                        ' ---- Print Group Header 2 -----------------------------------------------
                        If Trim(strGroupName2) <> "" And Not blnGroup2Printed Then

                            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='1%' align='left' valign='top' class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='" & IIf(blnLdate, 5, 4) + IIf(blnShipDate, 1, 0) + IIf(blnPODt, 1, 0) + IIf(blnInspDt, 1, 0) & "' width='38%' align='left' valign='top' class='BorderRight " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>" & Trim(strGroupName2) & "</td>")
                            For k = 1 To arrColConfig.Item(6)
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(k = arrColConfig.Item(6), "BorderRightSilver", "BorderRight") & " " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;</td>")
                            Next
                            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

                            blnGroup2Printed = True : intT3Count = 0 : intT2Count = 0
                        End If
                        ' -------------------------------------------------------------------------

                        ' ---- Print Group Header 3 -----------------------------------------------
                        If Trim(strGroupName3) <> "" And Not blnGroup3Printed Then
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 2, "class='yellow'", "") & ">")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='1%' align='left' valign='top' class='BorderLeftSilver " & IIf(intReportLevel < 2, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='1%' align='left' valign='top' class=' " & IIf(intReportLevel < 2, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='" & IIf(blnLdate, 4, 3) + IIf(blnShipDate, 1, 0) + IIf(blnPODt, 1, 0) + IIf(blnInspDt, 1, 0) & "' width='38%' align='left' valign='top' class='BorderRight " & IIf(intReportLevel < 2, "BorderTopSilver", "BorderTop") & " " & IIf(intReportLevel > 2, "NinePX", "questions") & "'" & IIf(intReportLevel < 3, " bold ", "") & "   >" & Trim(dtTemp.Rows(i).Item("GroupName3")) & "&nbsp;</td>")
                            For k = 1 To arrColConfig.Item(6)
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(k = arrColConfig.Item(6), "BorderRightSilver", "BorderRight") & " " & IIf(intReportLevel < 2, "BorderTopSilver", "BorderTop") & " " & IIf(intReportLevel > 2, "NinePX", "questions") & "' Bold>&nbsp;</td>")
                            Next
                            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

                            blnGroup3Printed = True : intT3Count = 0
                        End If
                        ' -------------------------------------------------------------------------
                        Dim blnPOPrinted, blnPODelayed As Boolean
                        blnPOPrinted = False : blnPODelayed = False
                        Dim arrColValues As New ArrayList()
                        Dim xyz As Integer
                        For xyz = 0 To arrPorts.Count - 1
                            arrColValues.Add("-")
                        Next
                        GroupcolSpan = 0
                        Do While i < dtTemp.Rows.Count             ' One Group 4 Loop
                            If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Or strGroupID3 <> dtTemp.Rows(i).Item("GroupID3") Then Exit Do
                            strPOID = Trim(dtTemp.Rows(i).Item("pRowID"))
                            If MISReportFx.OpenMode = 0 Then
                                strAnchor = "<a  class='questions'  href=javascript:CallForm(" & Chr(34) & "BPO" & Chr(34) & "," & Chr(34) & Trim(strPOID) & Chr(34) & "," & Chr(34) & Chr(34) & ")>"
                            End If
                            If (blnPOPrinted = False) Then
                                strValue = "<td width='1%' colspan=3 align='center' valign='top' class='BorderTop BorderLeftSilver questions '>&nbsp;</td>"
                                MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

                                strValue = "<td width='4%'  align='center' valign='top' class='BorderTop BorderRight  questions '>" & strAnchor & IIf(Trim(dtTemp.Rows(i).Item("BuyerPONo")) <> "", Trim(dtTemp.Rows(i).Item("BuyerPONo")), IIf(Trim(dtTemp.Rows(i).Item("IIPONo")) <> "", Trim(dtTemp.Rows(i).Item("IIPONo")), MISReportFx.FrontObject.removeZeros(Trim(strPOID), 3))) & " "
                                strValue &= "</a></td>"
                                MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

                                ' PO Date
                                If blnPODt Then
                                    strValue = "<td width='4%' align='center' valign='top' class='BorderTop BorderRight questions' nowrap>"
                                    strValue &= MISReportFx.CommonFxn.DateCheck.DateToString(dtTemp.Rows(i).Item("BuyerPODt"), MISReportFx.DateFormat, True, False)
                                    strValue &= "</td>"
                                    MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
                                End If

                                ' Original Delivery Date
                                strValue = "<td width='4%' align='center' valign='top' class='BorderTop BorderRight questions' nowrap>"
                                strValue &= MISReportFx.CommonFxn.DateCheck.DateToString(dtTemp.Rows(i).Item("CancelDt"), MISReportFx.DateFormat, True, False)
                                strValue &= "</td>"
                                MISReportFx.PutValue(MISReportFx.OpenMode, strValue)

                                If blnLdate Then
                                    strValue = "<td width='4%' align='center' valign='top' class='BorderTop BorderRight questions' nowrap>"
                                    strValue &= MISReportFx.CommonFxn.DateCheck.DateToString(dtTemp.Rows(i).Item("latestdate"), MISReportFx.DateFormat, True, False)
                                    strValue &= "</td>"
                                    MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
                                End If

                                If blnShipDate Then
                                    strValue = "<td width='4%' align='center' valign='top' class='BorderTop BorderRight questions' nowrap>"
                                    strValue &= MISReportFx.CommonFxn.DateCheck.DateToString(dtTemp.Rows(i).Item("ShipDt"), MISReportFx.DateFormat, True, False)
                                    strValue &= "</td>"
                                    MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
                                End If

                                ' Final Inspection Date
                                If blnInspDt Then
                                    strValue = "<td width='4%' align='center' valign='top' class='BorderTop BorderRight questions' nowrap>"
                                    strValue &= MISReportFx.CommonFxn.DateCheck.DateToString(dtTemp.Rows(i).Item("FinalInspDt"), MISReportFx.DateFormat, True, False)
                                    strValue &= "</td>"
                                    MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
                                End If

                                If (arrColConfig(0) = 1) Then
                                    strValue = "<td width='4%' align='left' valign='top' class='BorderTop BorderRight questions'>&nbsp;"
                                    strValue &= Trim(dtTemp.Rows(i).Item("Customer"))
                                    strValue &= "</td>"
                                    MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
                                    GroupcolSpan += 1
                                End If
                                If (arrColConfig(1) = 1) Then
                                    strValue = "<td width='4%' align='left' valign='top' class='BorderTop BorderRight questions'>&nbsp; "
                                    strValue &= Trim(dtTemp.Rows(i).Item("Department"))
                                    strValue &= "</td>"
                                    MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
                                    GroupcolSpan += 1
                                End If
                                If (arrColConfig(2) = 1) Then
                                    strValue = "<td width='4%' align='left' valign='top' class='BorderTop BorderRight questions'>&nbsp; "
                                    strValue &= Trim(dtTemp.Rows(i).Item("Vendor"))
                                    strValue &= "</td>"
                                    MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
                                    GroupcolSpan += 1
                                End If
                                If (arrColConfig(3) = 1) Then
                                    strValue = "<td width='4%' align='left' valign='top' class='BorderTop BorderRight questions'>&nbsp; "
                                    strValue &= Trim(dtTemp.Rows(i).Item("Team"))
                                    strValue &= "</td>"
                                    MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
                                    GroupcolSpan += 1
                                End If
                                If (arrColConfig(4) = 1) Then
                                    strValue = "<td width='4%' align='left' valign='top' class='BorderTop BorderRight questions'>&nbsp; "
                                    strValue &= Trim(dtTemp.Rows(i).Item("MR"))
                                    strValue &= "</td>"
                                    MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
                                    GroupcolSpan += 1
                                End If

                                If (arrColConfig(5) = 1) Then
                                    strValue = "<td width='4%' align='left' valign='top' class='BorderTop BorderRight questions'>&nbsp; "
                                    strValue &= Trim(dtTemp.Rows(i).Item("QR"))
                                    strValue &= "</td>"
                                    MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
                                    GroupcolSpan += 1
                                End If

                                intPoCountGrp1 += 1
                                intPoCountGrp2 += 1
                                intPoCountGrp3 += 1
                                GrandintPoCount += 1
                                blnPOPrinted = True
                            End If

                            Dim portIndex As Integer

                            portIndex = arrPorts.BinarySearch(dtTemp.Rows(i).Item("Port"))
                            arrColValues(portIndex) = dtTemp.Rows(i).Item("DelayDays")

                            If (portIndex >= 0) Then
                                intPortCountGrp1 += 1
                                intPortCountGrp2 += 1
                                intPortCountGrp3 += 1
                                GrandintPortCount += 1

                                If (dtTemp.Rows(i).Item("DelayDays") > 0) Then
                                    blnPODelayed = True
                                    intportDelayedGrp1 += 1
                                    intportDelayedGrp2 += 1
                                    intportDelayedGrp3 += 1
                                    GrandintportDelayed += 1
                                End If
                            End If
                            i += 1
                            If (i < dtTemp.Rows.Count) Then
                                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Or _
                                                            strGroupID3 <> dtTemp.Rows(i).Item("GroupID3") Or strPOID <> dtTemp.Rows(i).Item("pRowID") Then
                                    Dim intinnerloop As Integer
                                    For intinnerloop = 0 To arrColValues.Count - 1
                                        strValue = "<td width='4%' align='right' valign='top' class='BorderTop " & IIf(intinnerloop = arrColValues.Count - 1, "BorderRightSilver", "BorderRight") & " questions'>&nbsp; "
                                        strValue &= arrColValues(intinnerloop)

                                        strValue &= "</td>"
                                        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
                                    Next
                                    If blnPODelayed Then
                                        intDelayedPOCountGrp1 += 1
                                        intDelayedPOCountGrp2 += 1
                                        intDelayedPOCountGrp3 += 1
                                        GrandintDelayedPOCount += 1
                                    End If

                                    Exit Do
                                End If
                            Else
                                Dim intinnerloop As Integer
                                For intinnerloop = 0 To arrColValues.Count - 1
                                    strValue = "<td width='4%' align='right' valign='top' class='BorderTop " & IIf(intinnerloop = arrColValues.Count - 1, "BorderRightSilver", "BorderRight") & " questions'>&nbsp; "
                                    strValue &= arrColValues(intinnerloop)
                                    strValue &= "</td>"
                                    MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
                                Next
                                If blnPODelayed Then
                                    intDelayedPOCountGrp1 += 1
                                    intDelayedPOCountGrp2 += 1
                                    intDelayedPOCountGrp3 += 1
                                    GrandintDelayedPOCount += 1
                                End If
                            End If
                        Loop
                        intT3Count += 1
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                    Loop        ' Detail Loop
                    '' ---- Print Group 3 Footer - Totals --------------------------------------

                    If Trim(strGroupName3) <> "" And intT3Count > 1 Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 2, "class='yellow'", "") & ">")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' colspan='2' align='left' valign='top' class='BorderTop BorderLeftSilver  " & IIf(intReportLevel > 2, "NinePX", "questions") & " Bold'>&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='38%'  colspan='" & IIf(blnLdate, 4, 3) + IIf(blnShipDate, 1, 0) + IIf(blnPODt, 1, 0) + IIf(blnInspDt, 1, 0) & "' align='left' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questions") & " Bold'>Sub Total&nbsp;</td>")



                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' colspan=" & GroupcolSpan & " align='Center' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questions") & " Bold'>&nbsp;" & intDelayedPOCountGrp3 & " / " & intPoCountGrp3 & "</td>")

                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' colspan=" & arrPorts.Count & " align='Center' valign='top' class='BorderTop BorderRightSilver " & IIf(intReportLevel > 2, "NinePX", "questions") & " Bold'>" & intportDelayedGrp3 & " / " & intPortCountGrp3 & "</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                    End If
                    intT2Count += 1
                    ' -------------------------------------------------------------------------
                End While       ' Group Loop
                ' ---- Print Group 2 Footer - Totals --------------------------------------
                If Trim(strGroupName2) <> "" And intT2Count > 1 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel > 2, "", "class='yellow'") & ">")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td  align='left' valign='top' class='BorderTop  BorderLeftSilver questions Bold'>&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td  align='left' colspan='" & IIf(blnLdate, 5, 4) + IIf(blnShipDate, 1, 0) + IIf(blnPODt, 1, 0) + IIf(blnInspDt, 1, 0) & "' valign='top' class='BorderTop BorderRight questions Bold'>Sub Total&nbsp;</td>")



                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' colspan=" & GroupcolSpan & " align='Center' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questions") & " Bold'>&nbsp;" & intDelayedPOCountGrp2 & " / " & intPoCountGrp2 & "</td>")

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' colspan=" & arrPorts.Count & " align='Center' valign='top' class='BorderTop BorderRightSilver " & IIf(intReportLevel > 2, "NinePX", "questions") & " Bold'>" & intportDelayedGrp2 & " / " & intPortCountGrp2 & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                End If
                intT1Count += 1
                ' -------------------------------------------------------------------------
            Loop       ' Group Loop
            ' ---- Print Group 1 Footer - Totals --------------------------------------
            If Trim(strGroupName1) <> "" And intT1Count > 1 Then
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='38%' colspan='" & IIf(blnLdate, 6, 5) + IIf(blnShipDate, 1, 0) + IIf(blnPODt, 1, 0) + IIf(blnInspDt, 1, 0) & "' align='left' valign='top' class='BorderTop BorderLeftSilver BorderRight questions Bold'> Total&nbsp;</td>")


                ' Order
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' colspan=" & GroupcolSpan & " align='center' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questions") & " Bold'>&nbsp;" & intDelayedPOCountGrp1 & " / " & intPoCountGrp1 & "</td>")

                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' colspan=" & arrPorts.Count & " align='center' valign='top' class='BorderTop BorderRightSilver " & IIf(intReportLevel > 2, "NinePX", "questions") & " Bold'>" & intportDelayedGrp1 & " / " & intPortCountGrp1 & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            End If
            ' -------------------------------------------------------------------------
        End While       ' Group Loop

        ' ---- Print Summary - Grand Totals ---------------------------------------
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='40%' colspan='" & IIf(blnLdate, 6, 5) + IIf(blnShipDate, 1, 0) + IIf(blnPODt, 1, 0) + IIf(blnInspDt, 1, 0) & "' align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>Grand Total&nbsp;</td>")


        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' colspan=" & GroupcolSpan & " align='center' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite  questions Bold'>&nbsp;" & GrandintDelayedPOCount & " / " & GrandintPoCount & "</td>")

        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' colspan=" & arrPorts.Count & " align='center' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>" & GrandintportDelayed & " / " & GrandintPortCount & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr></table><br /><br /><br />")
        ' -------------------------------------------------------------------------

    End Sub
    Public Sub FormatReportHeader(ByVal intMode As Integer)
        If Val(arrParamString(71)) = 0 Then Exit Sub
        'Print Report Header
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td>")
        MISReportFx.PutValue(intMode, "<table id='tblHeader1' class='tblHeader1' cellspacing='0' cellpadding='2' border='0' width='100%'>")
        'Row1
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td nowrap  width='15%' align='Right' style='text-align:Right' class='Header questions Bold'>&nbsp;&nbsp;Number of PO's " & IIf(Val(arrParamString(26)) = 1, "Shiped", "Inspected") & " :")
        MISReportFx.PutValue(intMode, "</td>")
        MISReportFx.PutValue(intMode, "<td id='tdHd1' name='tdHd1' nowrap='width='5%' align='Left' style='text-align:right' class='Header questions Bold'>" & IIf(InStr("_8_9_6_", "_" & intMode & "_") > 0, "##POCount##", "&nbsp;&nbsp;"))
        MISReportFx.PutValue(intMode, "</td>")

        ' Give Blank Space
        MISReportFx.PutValue(intMode, "<td width='35%' class='Header ' >&nbsp;&nbsp;")
        MISReportFx.PutValue(intMode, "</td>")


        MISReportFx.PutValue(intMode, "<td nowrap  width='15%' align='Right' style='text-align:Right' class='Header questions Bold'>&nbsp;&nbsp;Total Number of Ports :")
        MISReportFx.PutValue(intMode, "</td>")
        MISReportFx.PutValue(intMode, "<td  id='tdHd2' name='tdHd2' nowrap='width='5%' align='Left' style='text-align:right' class='Header questions Bold'>" & IIf(InStr("_8_9_6_", "_" & intMode & "_") > 0, "##PortCount##", "&nbsp;&nbsp;"))
        MISReportFx.PutValue(intMode, "</td>")

        ' Blank Space
        MISReportFx.PutValue(intMode, "<td width='5%' class='Header '>&nbsp;&nbsp;")
        MISReportFx.PutValue(intMode, "</td>")
        MISReportFx.PutValue(intMode, "<tr>")

        'Row2
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td nowrap  width='15%' align='Right' style='text-align:Right' class='Header questions Bold'>&nbsp;&nbsp;Total Delayed PO's :")
        MISReportFx.PutValue(intMode, "</td>")
        MISReportFx.PutValue(intMode, "<td id='tdHd3' name='tdHd3' nowrap='width='5%' align='Left' style='text-align:right' class='Header questions Bold'>" & IIf(InStr("_8_9_6_", "_" & intMode & "_") > 0, "##PODelay##", "&nbsp;&nbsp;"))
        MISReportFx.PutValue(intMode, "</td>")

        ' Give Blank Space
        MISReportFx.PutValue(intMode, "<td width='35%' class='Header ' >&nbsp;&nbsp;")
        MISReportFx.PutValue(intMode, "</td>")

        MISReportFx.PutValue(intMode, "<td nowrap  width='15%' align='Right' style='text-align:Right' class='Header questions Bold'>&nbsp;&nbsp;Total Delayed Ports :")
        MISReportFx.PutValue(intMode, "</td>")
        MISReportFx.PutValue(intMode, "<td id='tdHd4' name='tdHd4' nowrap='width='5%' align='Left' style='text-align:right' class='Header questions Bold'>" & IIf(InStr("_8_9_6_", "_" & intMode & "_") > 0, "##PortDelay##", "&nbsp;&nbsp;"))
        MISReportFx.PutValue(intMode, "</td>")

        ' Blank Space
        MISReportFx.PutValue(intMode, "<td width='5%' class='Header ' >&nbsp;&nbsp;")
        MISReportFx.PutValue(intMode, "</td>")
        MISReportFx.PutValue(intMode, "<tr>")
        'Row3
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td nowrap  width='15%' align='Right' style='text-align:Right' class='Header questions Bold'>&nbsp;&nbsp;Percenrage of Delay :")
        MISReportFx.PutValue(intMode, "</td>")
        MISReportFx.PutValue(intMode, "<td id='tdHd5' name='tdHd5' no wrap='width='5%' align='Left' style='text-align:right' class='Header questions Bold'>" & IIf(InStr("_8_9_6_", "_" & intMode & "_") > 0, "##Delay%PO##", "&nbsp;&nbsp;"))
        MISReportFx.PutValue(intMode, "</td>")

        ' Give Blank Space
        MISReportFx.PutValue(intMode, "<td width='35%' class='Header ' >&nbsp;&nbsp;")
        MISReportFx.PutValue(intMode, "</td>")


        MISReportFx.PutValue(intMode, "<td nowrap  width='15%' align='Right' style='text-align:Right' class='Header questions Bold'>&nbsp;&nbsp;Percentage of Delay :")
        MISReportFx.PutValue(intMode, "</td>")
        MISReportFx.PutValue(intMode, "<td id='tdHd6' name='tdHd6' nowrap='width='5%' align='Left' style='text-align:right' class='Header questions Bold'>" & IIf(InStr("_8_9_6_", "_" & intMode & "_") > 0, "##Delay%Port##", "&nbsp;&nbsp;"))
        MISReportFx.PutValue(intMode, "</td>")

        ' Blank Space
        MISReportFx.PutValue(intMode, "<td width='5%' class='Header ' >&nbsp;&nbsp;")
        MISReportFx.PutValue(intMode, "</td>")
        MISReportFx.PutValue(intMode, "<tr>")

        MISReportFx.PutValue(intMode, "</table>")
        MISReportFx.PutValue(intMode, "</td>")
        MISReportFx.PutValue(intMode, "</tr>")
        '--- End Header-------------------------------
    End Sub

    ' This method reads the file, replace some values and overwrite the file
    ' Reason --> Some values in Report set by Javascript, was not printed in .xls or .doc file
    ' changes done by Mohit on 15 Jan 2015 on request of Krimson (Client)
    Public Sub FormatReportHeaderForDownload(ByVal ReportFileName As String)
        If Val(arrParamString(71)) = 0 Then Exit Sub

        Dim strVal As String = System.IO.File.ReadAllText(ReportFileName)

        strVal = Replace(strVal, "##POCount##", Format(GrandintPoCount, "#,##0.##"))
        strVal = Replace(strVal, "##PortCount##", Format(GrandintPortCount, "#,##0.##"))
        strVal = Replace(strVal, "##PODelay##", Format(GrandintDelayedPOCount, "#,##0.##"))
        strVal = Replace(strVal, "##PortDelay##", Format(GrandintportDelayed, "#,##0.##"))
        strVal = Replace(strVal, "##Delay%PO##", Format((GrandintDelayedPOCount / GrandintPoCount) * 100, "#,##0.00") & "%")
        strVal = Replace(strVal, "##Delay%Port##", Format((GrandintportDelayed / GrandintPortCount) * 100, "#,##0.00") & "%")

        System.IO.File.WriteAllText(ReportFileName, strVal)

    End Sub
    Public Sub FormatReportColumn076Detail(ByVal intMode As Integer, ByRef arrCols As ArrayList, ByRef arrColConfig As ArrayList)
        Dim intColLoop, colcnt As Integer
        Dim strPort, strValue, strValue2, strColumnHeading As String
        Dim i As Integer
        colcnt = 0

        strColumnHeading = "" : strValue = "" : strValue2 = ""
        If Trim(strXCaption(0)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(2))
        strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", " ") & " "
        strValue &= ""

        FormatReportHeader(intMode)
        ' -- Calculate Visibilty of Columns------------
        For i = 61 To 68
            Select Case i
                Case 61
                    If Val(arrParamString(61)) = 1 Then blnLdate = True
                Case 65
                    If Val(arrParamString(65)) = 1 Then blnCustomer = True
                Case 66
                    If Val(arrParamString(66)) = 1 Then blnMR = True
                Case 67
                    If Val(arrParamString(67)) = 1 Then blnQR = True
                Case 68
                    If Val(arrParamString(68)) = 1 Then blnDivision = True
                Case Else
                    'do nothing
            End Select
        Next
        If Val(arrParamString(74)) = 1 Then blnShipDate = True
        If Val(arrParamString(75)) = 1 Then blnPODt = True
        If Val(arrParamString(76)) = 1 Then blnInspDt = True
        ' ---------------------------------------------
        ' -- Get Ports --------------------------------
        Dim drCol() As DataRow
        drCol = dtTemp.Select("1=1", "PortSeq, Port")
        While intColLoop < drCol.Length
            strPort = drCol(intColLoop).Item("Port")
            arrCols.Add(strPort)

            Do While intColLoop < drCol.Length
                If strPort <> drCol(intColLoop).Item("Port") Then Exit Do
                intColLoop += 1
            Loop
        End While
        ' ------------------------------------------------


        MISReportFx.PutValue(intMode, "<table id='tblHeader1' class='tblHeader1' cellspacing='0' cellpadding='2' border='0' width='100%'>")
        MISReportFx.PutValue(intMode, "<tr>")

        MISReportFx.PutValue(intMode, "<td colspan='" & IIf(blnLdate, 6, 5) + IIf(blnShipDate, 1, 0) + IIf(blnPODt, 1, 0) + IIf(blnInspDt, 1, 0) & "' width='40%'  align=center valign=middle class='Header silver BorderLeftSilver BorderTopSilver  BorderRightWhite  questions Bold'>")
        MISReportFx.PutValue(intMode, "<big>" & strColumnHeading & "</big></td>")

        If blnCustomer Then
            'If strXValueSelIdx(0) <> 81 And strXValueSelIdx(1) <> 81 And strXValueSelIdx(2) <> 81 Then
            MISReportFx.PutValue(intMode, "<td width='8%' Rowspan='2' align=center valign=middle class='Header silver BorderTopSilver BorderRightWhite questions Bold'>Customer</td>")
            colcnt += 1
            arrColConfig.Add(1)
        Else
            arrColConfig.Add(0)
        End If
        If strXValueSelIdx(0) <> 84 And strXValueSelIdx(1) <> 84 And strXValueSelIdx(2) <> 84 Then
            MISReportFx.PutValue(intMode, "<td width='8%' Rowspan='2' align=center valign=middle class='Header silver BorderTopSilver BorderRightWhite questions Bold'>Department</td>")
            colcnt += 1
            arrColConfig.Add(1)
        Else
            arrColConfig.Add(0)

        End If
        If strXValueSelIdx(0) <> 82 And strXValueSelIdx(1) <> 82 And strXValueSelIdx(2) <> 82 Then
            MISReportFx.PutValue(intMode, "<td width='8%' Rowspan='2' align=center valign=middle class='Header silver BorderTopSilver BorderRightWhite questions Bold'>Vendor</td>")
            colcnt += 1
            arrColConfig.Add(1)
        Else
            arrColConfig.Add(0)
        End If

        If blnDivision Then
            'If strXValueSelIdx(0) <> 92 And strXValueSelIdx(1) <> 92 And strXValueSelIdx(2) <> 92 Then
            MISReportFx.PutValue(intMode, "<td width='8%' Rowspan='2' align=center valign=middle class='Header silver BorderTopSilver BorderRightWhite questions Bold'>Division / Team</td>")
            colcnt += 1
            arrColConfig.Add(1)
        Else
            arrColConfig.Add(0)

        End If

        If blnMR Then
            'If strXValueSelIdx(0) <> 93 And strXValueSelIdx(1) <> 93 And strXValueSelIdx(2) <> 93 Then
            MISReportFx.PutValue(intMode, "<td width='8%' Rowspan='2' align=center valign=middle class='Header silver BorderTopSilver BorderRightWhite questions Bold'>MR</td>")
            colcnt += 1
            arrColConfig.Add(1)
        Else
            arrColConfig.Add(0)

        End If

        If blnQR Then
            'If strXValueSelIdx(0) <> 94 And strXValueSelIdx(1) <> 94 And strXValueSelIdx(2) <> 94 Then

            MISReportFx.PutValue(intMode, "<td width='8%' Rowspan='2' align=center valign=middle class='Header silver BorderTopSilver BorderRightWhite questions Bold'>QR</td>")
            colcnt += 1
            arrColConfig.Add(1)
        Else
            arrColConfig.Add(0)

        End If

        MISReportFx.PutValue(intMode, "<td " & IIf(arrCols.Count > 1, "colspan='" & arrCols.Count & "'", "rowspan='2'") & _
            " align=center valign=middle class='Header silver BorderTopSilver " & IIf(intDelayReason > 0, "BorderRightWhite", "BorderRightSilver") & " questions Bold'>Delay" & IIf(arrCols.Count > 1, "&nbsp;", "<br>") & "In Days</td>")

        ' Delay Reason
        If intDelayReason > 0 Then
            MISReportFx.PutValue(intMode, "<td rowspan='2' align='center' valign='middle' nowrap class='Header silver BorderTopSilver BorderRightWhite questions Bold'>Delay Reason</td>")
        End If

        MISReportFx.PutValue(intMode, "<td rowspan='2' align='center' valign='middle' nowrap class='Header silver BorderTopSilver BorderRightSilver questions Bold'>PO Remarks</td>")
        MISReportFx.PutValue(intMode, "</tr>")


        MISReportFx.PutValue(intMode, "<tr class='silver'>")
        MISReportFx.PutValue(intMode, "<td  width='12%' colspan=4 align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questions Bold'>")
        MISReportFx.PutValue(intMode, "PO number</td>")
        If blnPODt Then
            MISReportFx.PutValue(intMode, "<td  width='12%' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questions Bold'>")
            MISReportFx.PutValue(intMode, "PO Date</td>")
        End If
        'If blnLdate Then MISReportFx.PutValue(intMode, "<td width='12%' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questions Bold'>" & Trim(MISReportFx.CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~21")) & "</td>")
        'MISReportFx.PutValue(intMode, "<td width='12%' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questions Bold'>" & Trim(MISReportFx.CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~22")) & "</td>")

        MISReportFx.PutValue(intMode, "<td width='12%' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questions Bold'>Original " & Trim(MISReportFx.CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~22")) & "</td>")
        If blnLdate Then MISReportFx.PutValue(intMode, "<td width='12%' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questions Bold'>Latest " & Trim(MISReportFx.CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~22")) & "</td>")

        If blnShipDate Then MISReportFx.PutValue(intMode, "<td width='12%' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questions Bold'>Ship Date</td>")
        If blnInspDt Then MISReportFx.PutValue(intMode, "<td width='12%' align=center valign=middle class='Header silver BorderTopWhite BorderRightWhite questions Bold'>Final Inspection Date</td>")

        If arrCols.Count > 1 Then
            For intColLoop = 0 To arrCols.Count - 1
                strValue = "<td width='4%' align='center' valign='middle' class='Header silver BorderTopWhite " & IIf(intColLoop = arrCols.Count - 1 + intDelayReason, "BorderRightSilver", "BorderRightWhite") & " questions Bold'>"
                strValue &= IIf(Trim(arrCols(intColLoop)) = "", "-", Trim(arrCols(intColLoop)))
                strValue &= "</td>"
                MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
            Next
        End If
        MISReportFx.PutValue(intMode, "</tr>")
        arrColConfig.Add(arrCols.Count + colcnt)
    End Sub

    Public Function GeneratePerformanceReportDetailQuery() As String
        Dim strQuery, strView, strYValue, strDateField, strWhere, strValue, strValue1 As String
        Dim strTgtDtField, strPOShpDtField, strPortShpDtField As String
        strRepCurrSymbol = "" : strYValue = "" : strDateField = "" : strWhere = "" : strValue = "" : strValue1 = "" : strColumnCaptionForValue = ""

        ' -- Date Field ----------------------------------------------------
        If Val(arrParamString(25)) = 1 Then       ' Original Delivery Target Date
            strTgtDtField = "POItemHdr.ConfirmDelDt"
        Else                                    ' Latest Delivery Target Date
            strTgtDtField = "ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)"
        End If

        If Val(arrParamString(26)) = 2 Then       ' Inspection
            strPOShpDtField = " dbo.FinalInspectionDateWithoutPort(POItemHdr.pRowID,'SYS0000003') "
            strPortShpDtField = " dbo.FinalInspectionDateWithPort(POItemHdrShipToDtl.POItemHdrID,POItemHdrShipToDtl.ShipToID,'SYS0000003')  "
        Else                                    ' Shipment
            strPOShpDtField = "POItemHdr.ShipDt"
            strPortShpDtField = "POItemHdrShipToDtl.ShipDt"
        End If
        ' ------------------------------------------------------------------

        ' -- Cell Value ----------------------------------------------------
        strYValue = "DateDiff(dd, Min(" & strTgtDtField & "), Max(ISNULL(" & strPortShpDtField & ", ISNULL(" & strPOShpDtField & ", getdate()))) )"
        strYValue = "ISNULL((Case When " & strYValue & " < 0 Then 0 Else " & strYValue & " End),0) as DelayDays, "
        ' ------------------------------------------------------------------

        ' -- Where - Date Type & Period ------------------------------------
        Select Case Val(arrParamString(22))
            Case 1
                strWhere &= " And ISNULL(POHdr.BuyerPODt, POHdr.ReciptDate) >=" & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    " And ISNULL(POHdr.BuyerPODt, POHdr.ReciptDate)<=" & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & "  "
            Case 2
                strWhere &= " And POItemHdr.ConfirmDelDt >=" & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    " And  POItemHdr.ConfirmDelDt <=" & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
            Case 3
                strWhere &= " And ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt) >=" & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    " And ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt) <=" & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
            Case 4
                strWhere &= " And POItemHdr.ShipDt >=" & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    " And POItemHdr.ShipDt <=" & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
            Case Else
                ' DO Nothing
        End Select
        '============================Added by vinay Rai '''''''''''''''''''''''''''''''''''
        Select Case Val(arrParamString(36))
            Case 1
                strWhere &= " And POItemHdr.ShippedQty<POItemHdr.Qty "

            Case 2
                strWhere &= " And POItemHdr.ShippedQty>=POItemHdr.Qty "
            Case Else
                ' DO Nothing
        End Select
        '===================================================================================
        ' ------------------------------------------------------------------

        ' -- PO Types ------------------------------------------------------
        strWhere &= " And Convert(int, POHdr.POType) < 50 "
        If Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then
            strWhere &= " And Convert(int, POHdr.POType) in (" & Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) & ") "
        End If
        ' ------------------------------------------------------------------

        ' -- Build Query ---------------------------------------------------
        strView = " Select " & IIf(intDelayReason > 0, " Distinct ", "") & " POHdr.pRowID, POHdr.BuyerPONo, " & _
            " POHdr.IIPONo, Min(ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)) as LatestDate, " & _
            " Min(POItemHdr.DeliveryDt) As CancelDt, Max(ISNULL(" & strPortShpDtField & ", ISNULL(" & strPOShpDtField & ", getdate()))) As ShipDt, " & _
            " ISNULL(POItemHdrShipToDtl.ShipToID,ISNULL(POHdr.ShipTo,'')) as ShipToID " & _
            " ,ISNULL(fk90.DisplayName,'[Customer not Specified]') as Customer " & _
            " ,ISNULL(fk92.MainDescr,'[Department not Specified]') as Department" & _
            " ,ISNULL(fk93.DisplayName,'[Vendor not Specified]') as Vendor " & _
            " ,ISNULL(fk94.TeamDescr,'[Team not Specified]') as Team " & _
            " ,ISNULL(fk95.UserName,'[MR not Specified]') as MR " & _
            " ,ISNULL(fk96.UserName,'[QR not Specified]')as QR " & _
            " ,Port = (Case ISNULL(fk97.chrVal1,'') When '' Then ISNULL(fk97.DisplayName,'') Else ISNULL(fk97.chrVal1,'') End) " & _
            " , ISNULL(fk97.ShipToSeq,0) As PortSeq, " & strYValue & "/*ISNULL(InvoicePODtl.DelayRemarks,'') As DelayRemarks, */" & _
            " DelayRemarks = ISNULL(Stuff((Select Distinct ', ' + DelayRemarks From InvoicePODtl Where InvoicePODtl.POItemHdrID = POItemHdr.pRowID For xml Path('')),1,2,''),''), " & _
            " POHdr.BuyerPODt, (Select Max(QRHdr.InspectionDt) From QRFeedBackHdr QRHdr Inner Join QRPOItemDtl dtl on dtl.QRHdrID = QRHdr.pRowID " & _
            "   Inner Join POItemDtl PODtl on PODtl.pRowID = dtl.POItemDtlRowID Inner Join POItemHdr POIH on POIH.pRowID = PODtl.POItemHdrID " & _
            "   Where POIH.POID = POHdr.pRowID And QRHdr.ActivityID = 'SYS0000003') As FinalInspDt, "


        strView &= " " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, "

        strJoinON &= " Left Join AssoHeader fk90 on fk90.pRowID = POHdr.CustomerID " & _
            " Left Join AssoDepartment fk91 on fk91.AssoID = fk90.pRowID And fk91.pRowID = POHdr.DeptID " & _
            " Left Join GenMst fk92 on fk92.pGenRowID = fk91.DeptID " & _
            " Left Join AssoHeader fk93 on fk93.pRowID = POHdr.VendorID  " & _
            " Left Join TeamHdr fk94 on fk94.pRowID = POHdr.TeamID " & _
            " Left Join SubTeamHeader fk95 on fk95.pRowID = POHdr.MRTeam " & _
            " Left Join SubTeamHeader fk96 on fk96.pRowID = POHdr.QRID " & _
            " Left Join AssoAddress fk97 on fk97.pRowID = POItemHdrShipToDtl.ShipToID "

        Dim strViewGroup As String = ""

        strViewGroup &= " Group by POHdr.pRowID,POHdr.BuyerPONo, POHdr.IIPONo, POItemHdrShipToDtl.ShipToID, POHdr.ShipTo,  " & _
            " POHdr.CancelDt,fk90.DisplayName,fk92.MainDescr,fk93.DisplayName,fk94.TeamDescr,fk95.UserName,fk96.UserName, fk97.ShipToSeq, " & _
            " (Case ISNULL(fk97.chrVal1,'') When '' Then ISNULL(fk97.DisplayName,'') Else ISNULL(fk97.chrVal1,'') End), /*ISNULL(InvoicePODtl.DelayRemarks,''),*/ " & IIf(Trim(strXValueIDs(0)) = "", "", Trim(strXValueIDs(0)) & IIf(Trim(strXValue(0)) = "", "", ",")) & " " & _
            " " & IIf(Trim(strXValue(0)) = "", "", Trim(strXValue(0)) & IIf(Trim(strXValueIDs(1)) = "", "", ",")) & " " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "", Trim(strXValueIDs(1)) & IIf(Trim(strXValue(1)) = "", "", ",")) & " " & _
            " " & IIf(Trim(strXValue(1)) = "", "", Trim(strXValue(1)) & IIf(Trim(strXValueIDs(2)) = "", "", ",")) & " " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "", Trim(strXValueIDs(2)) & IIf(Trim(strXValue(2)) = "", "", ",")) & " " & _
            " " & IIf(Trim(strXValue(2)) = "", "", Trim(strXValue(2)) & " ") & ", POItemHdr.pRowID, POHdr.BuyerPODt, POHdr.PORemarks "


        strView &= " '' as blankval, POHdr.PORemarks From POHdr " & _
            " Inner Join POItemHdr on POHdr.pRowID = POItemHdr.POID /* and shipdt is not null */ " & _
            " /*Left Join InvoicePODtl On InvoicePODtl.POItemHdrID = POItemHdr.pRowID*/ " & _
            " Left join POItemHdrShipToDtl on POItemHdr.pRowID=  POItemHdrShipToDtl.POItemHdrId " & _
            " " & strJoinON & " " & _
            " Where 1=1 " & strWhere & " " & strAddOnWhere & " " & strViewGroup & " " & _
            " Order By GroupName1, GroupName2, GroupName3, POHdr.pRowID "
        ' ------------------------------------------------------------------

        ' =================== Build Main Queries ==================================================================
        strQuery = strView

        ' =========================================================================================================

        Return strQuery
    End Function
#End Region

#Region " Support Functions "
    Private Function GetAdditionalCriteria() As String
        Dim strSelQry As String

        strSelQry = ""

        ' -- Team Filter --------------------------------------------------
        strSelQry &= " And " & MISReportFx.POFxn.GetUserInPOTeamCount(, , MISReportFx.ContactType, MISReportFx.UserID, MISReportFx.IsSrMgmt, MISReportFx.ContactID, MISReportFx.AssoContactID) & " > 0 "
        ' -- End - Team Filter --------------------------------------------

        ' -- Order Type ---------------------------------------------------
        'If Val(arrParamString(26)) > 0 Then
        '    strSelQry &= " and POHdr.OrderType = " & (Val(arrParamString(28)) - 1) & " "
        '    strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & "Order Type: " & IIf(Val(arrParamString(26)) = 3, "Promotional", IIf(Val(arrParamString(26)) = 2, "Repeat", "Initial"))
        'End If
        ' -- End - Order Type ---------------------------------------------

        ' -- Status -------------------------------------------------------
        strSelQry &= " And Convert(int,POHdr.Status) <> '50' And ISNULL(POItemHdr.Status,0) <> 50 "
        ' -- End - Status -------------------------------------------------

        ' -- Color Code ---------------------------------------------------
        If Val(arrParamString(27)) > 0 Then
            strSelQry &= " And POHdr.ColorID = " & (Val(arrParamString(27)) - 1) & " "
            strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & "PO Color Level: " & IIf(Val(arrParamString(27)) = 3, "Green", IIf(Val(arrParamString(27)) = 2, "Yellow", "Red"))
        End If
        ' -- End - Color Code ---------------------------------------------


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
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ProdID", arrParamString(90), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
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

        '' 111 - Reserved

        ' Team Coordinator
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("th.CoUserID", arrParamString(112), "POHdr.TeamID in (Select th.pRowID From TeamHdr th " & _
            " Where th.pRowID = POHdr.TeamID ##WHERE##)")
        ' -- End - Selection Criteria ----------------------------

        Return strSelQry
    End Function
    Private Function SetRowData() As String
        Dim strSRJoinON As String
        Dim colXValue As Collection

        strSRJoinON = ""
        ' -- Check for duplicacy -------------------------------------------
        If Val(arrParamString(35)) = Val(arrParamString(33)) Or Val(arrParamString(34)) = Val(arrParamString(33)) Then arrParamString(35) = 0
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
        blnPrintDetail = MISReportFx.RepID = "MIS076" And Val(arrParamString(38)) > 5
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

        strValue = "" : strSelCriteria = ""


        blnHTML = InStr("--6--8--10--", "-" & Format(Val(MISReportFx.OpenMode), "0") & "-") < 1

        If Trim(MISReportFx.URepID) = "" Then
            strSelCriteria &= IIf(Trim(strSelCriteria) <> "", "<br />", "") _
               & " For the" & MISReportFx.CommonFxn.DateCheck.GetDateRange(arrParamString(2), arrParamString(3), MISReportFx.DateFormat, True)

        End If

        strSelCriteria &= IIf(Trim(strSelCriteria) <> "", "<br />", "") & MISReportFx.SelectionCriteriaFullText

        If Trim(MISReportFx.URepID) <> "" And Trim(MISReportFx.ReportFooter) <> "" Then
            strSelCriteria = MISReportFx.ReportFooter
        End If

        ' --- Handling Special Criteria, if any ------------------------
        If Trim(MISReportFx.URepID) = "" Then

            ' -- Period Range --------------------------------------------------
            strValue = ""
            If Val(arrParamString(24)) = 1 Then       ' Order Booking - Receipt Period
                strValue &= "Order Booking"
            Else                                    ' Shippment - Target / Actual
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
