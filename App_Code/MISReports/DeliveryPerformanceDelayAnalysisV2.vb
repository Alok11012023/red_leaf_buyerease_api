Imports Microsoft.VisualBasic
Imports System.Web.mail
Imports System.Web
Imports System.Web.Configuration

Public Class DeliveryPerformanceDelayAnalysisV2
    Private MISReportFx As MISReports
    Private ds As DataSet
    Private dtTemp As DataTable
    Public CommonFxn As CommonLayer.Common
    Private arrParamString(), arrParamText(), arrMoreParamInfo(), strRowDataString, arrDaysSlab(), _
        strXCaption(3), strXValue(3), strXValueIDs(3), strXValueIdx(3), strXValueSelIdx(3) As String
    Private dtDate1, dtDate2 As Date
    Private strValue, strJoinON, strAddOnWhere As String
    Private intTotalColumn, intReportLevel As Integer
    Private bPartialShipment As Boolean


    Public Sub New(ByVal objMISRep As MISReports, ByVal objCommon As CommonLayer.Common)
        MISReportFx = objMISRep
        MISReportFx.blnHeaderFreeze = True
        CommonFxn = objCommon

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
        dtDate1 = MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(2), MISReportFx.DateFormat)
        dtDate2 = MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(3), MISReportFx.DateFormat)
        bPartialShipment = Val(arrParamString(61)) > 0
        ' ------------------------------------------------------------------

        ' ---- Days Slab ---------------------------------------------
        strValue = Trim(arrParamString(80))
        arrDaysSlab = strValue.Split("~")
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
        Dim strQry, strValue As String

        strQry = ""
        ' ============== Fetch Data ======================================================================
        MISReportFx.ProcessMessage = "Retrieving Data.."
        ' ---- Build Query ----------------------------------------------
        strQry = GenerateDeliveryPerformanceColumnarQuery()
        ' ---------------------------------------------------------------

        ' -- Execute Query ----------------------------------------------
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
        GenerateDeliveryPerformanceColumnarReport(MISReportFx.OpenMode)
        ' ---------------------------------------------------------------

        ' -- Build Selection Criteria String -------------------------------
        strValue = BuildSelectionCriteriaMIS()
        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        ' ------------------------------------------------------------------

    End Sub

#Region " Generate Report "
    Private Sub GenerateDeliveryPerformanceColumnarReport(ByVal intMode As Integer)
        Dim i, k, iDay, intT1Count, intT2Count, intGroup3Count As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strColumnID1, strValue, strAnchor, strGroupString As String
        Dim dblPOCount, dblPOQty, dblPOValue, dblPOShipQty, dblPOShipValue, dblOTQty, dblPage, dblVal, dblVal2, dblPOPartialShipCount, dBalQty, dBalValue As Double
        Dim dblT2POCount, dblT2POQty, dblT2POValue, dblT2POShipQty, dblT2POShipValue, dblT2OTQty, dblT2Qty(), dblT2Count(), dblT2POPartialShipCount, dT2BalQty, dT2BalValue As Double
        Dim dblT1POCount, dblT1POQty, dblT1POValue, dblT1POShipQty, dblT1POShipValue, dblT1OTQty, dblT1Qty(), dblT1Count(), dblT1POPartialShipCount, dT1BalQty, dT1BalValue As Double
        Dim dblGPOCount, dblGPOQty, dblGPOValue, dblGPOShipQty, dblGPOShipValue, dblGOTQty, dblGQty(), dblGCount(), dblGPOPartialShipCount, dGBalQty, dGBalValue As Double
        Dim dblDelPOCount, dblT2DelPOCount, dblT1DelPOCount, dblGDelPOCount As Double
        Dim blnGroup1Printed, blnGroup2Printed As Boolean
        '----------------------------------------------------------

        FormatReportColumn(intMode)

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='" & intTotalColumn & "' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------

        dblGPOCount = 0 : dblGPOQty = 0 : dblGPOValue = 0 : dblGPOShipQty = 0 : dblGPOShipValue = 0 : dblGOTQty = 0 : ReDim dblGQty(arrDaysSlab.Length - 1)
        dblGPOPartialShipCount = 0 : dblGDelPOCount = 0 : ReDim dblGCount(arrDaysSlab.Length - 1)
        i = 0
        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : blnGroup1Printed = False : intT1Count = 0
            dblT1POCount = 0 : dblT1POQty = 0 : dblT1POValue = 0 : dblT1POShipQty = 0 : dblT1POShipValue = 0 : dblT1OTQty = 0 : ReDim dblT1Qty(arrDaysSlab.Length - 1)
            dblT1POPartialShipCount = 0 : dblT1DelPOCount = 0 : ReDim dblT1Count(arrDaysSlab.Length - 1)

            Do While i < dtTemp.Rows.Count             ' Group 2 Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit Do
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : blnGroup2Printed = False : intT2Count = 0
                dblT2POCount = 0 : dblT2POQty = 0 : dblT2POValue = 0 : dblT2POShipQty = 0 : dblT2POShipValue = 0 : dblT2OTQty = 0 : ReDim dblT2Qty(arrDaysSlab.Length - 1)
                dblT2POPartialShipCount = 0 : dblT2DelPOCount = 0 : ReDim dblT2Count(arrDaysSlab.Length - 1)

                intGroup3Count = dtTemp.Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ").Length

                While i < dtTemp.Rows.Count     ' Detail Loop
                    If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Then Exit While
                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))

                    ' ---- Initialize Variables -----------------------------------------------
                    strAnchor = ""
                    dblPOCount = dtTemp.Rows(i).Item("POCount")
                    dblPOShipQty = dtTemp.Rows(i).Item("ShippedQty")
                    dblPOShipValue = dtTemp.Rows(i).Item("ShippedValue")
                    dblOTQty = dtTemp.Rows(i).Item("QtyOnTime")
                    dblPOQty = dtTemp.Rows(i).Item("POQty")
                    dblPOValue = dtTemp.Rows(i).Item("POValue")
                    dblPOPartialShipCount = dtTemp.Rows(i).Item("PartialShipment")
                    dblDelPOCount = Val(dtTemp.Rows(i).Item("DelayedPOCount"))

                    dBalQty = Val(dtTemp.Rows(i).Item("BalanceQty"))
                    dBalValue = Val(dtTemp.Rows(i).Item("BalanceValue"))

                    dblT2POCount += dblPOCount : dblT2POQty += dblPOQty : dblT2POValue += dblPOValue : dblT2POShipQty += dblPOShipQty : dblT2POShipValue += dblPOShipValue : dblT2OTQty += dblOTQty
                    dblT1POCount += dblPOCount : dblT1POQty += dblPOQty : dblT1POValue += dblPOValue : dblT1POShipQty += dblPOShipQty : dblT1POShipValue += dblPOShipValue : dblT1OTQty += dblOTQty
                    dblGPOCount += dblPOCount : dblGPOQty += dblPOQty : dblGPOValue += dblPOValue : dblGPOShipQty += dblPOShipQty : dblGPOShipValue += dblPOShipValue : dblGOTQty += dblOTQty
                    dblGDelPOCount += dblDelPOCount : dblT2DelPOCount += dblDelPOCount : dblT1DelPOCount += dblDelPOCount

                    dblT2POPartialShipCount += dblPOPartialShipCount : dblT1POPartialShipCount += dblPOPartialShipCount : dblGPOPartialShipCount += dblPOPartialShipCount
                    dT2BalQty += dBalQty : dT2BalValue += dBalValue : dT1BalQty += dBalQty : dT1BalValue += dBalValue : dGBalQty += dBalQty : dGBalValue += dBalValue
                    ' -------------------------------------------------------------------------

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
                    strAnchor = GetAnchorString(strGroupString, "", intReportLevel > 2)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    If intGroup3Count > 1 Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questions'>" & strAnchor & IIf(Trim(dtTemp.Rows(i).Item("GroupID3")) = "" AndAlso Trim(dtTemp.Rows(i).Item("GroupName2")) <> "", Trim(dtTemp.Rows(i).Item("GroupName2")), Trim(dtTemp.Rows(i).Item("GroupName3"))) & "</a>&nbsp;</td>")
                    Else
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='38%' align='left' valign='top' class='" & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupName2")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName2"))) _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupName2")) = "" Or Trim(dtTemp.Rows(i).Item("GroupName3")) = "", "", " - ") _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupName3")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName3"))) _
                            & "</a>&nbsp;</td>")
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print PO Values ----------------------------------------------
                    strAnchor = GetAnchorString(strGroupString, "", True)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & "" & IIf(dblPOCount = 0, "&nbsp;", Format(dblPOCount, "##,##0;(##,###)")) & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & "" & IIf(dblPOValue = 0, "&nbsp;", Format(dblPOValue, "##,##0.00;(##,###.00)")) & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & "" & IIf(dblPOQty = 0, "&nbsp;", Format(dblPOQty, "##,##0;(##,###)")) & "</a></td>")
                    ' -------------------------------------------------------------------------

                    ' ---- Print Shipment Values ----------------------------------------------
                    strAnchor = GetAnchorString(strGroupString, "", True)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & "" & IIf(dblPOCount = 0, "&nbsp;", Format(dblPOCount, "##,##0;(##,###)")) & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & "" & IIf(dblPOShipValue = 0, "&nbsp;", Format(dblPOShipValue, "##,##0.00;(##,###.00)")) & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & "" & IIf(dblPOShipQty = 0, "&nbsp;", Format(dblPOShipQty, "##,##0;(##,###)")) & "</a></td>")

                    ' ---- Print Partial Shipment Values --------------------------------------
                    If bPartialShipment Then
                        strAnchor = GetAnchorString(strGroupString & "|56~1", "", True)
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & "" & IIf(dblPOPartialShipCount = 0, "&nbsp;", Format(dblPOPartialShipCount, "##,##0;(##,###)")) & "</a></td>")
                    End If

                    ' ---- Print Balance Values ----------------------------------------------
                    strAnchor = GetAnchorString(strGroupString, "", True)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & "" & IIf(dBalQty = 0, "&nbsp;", Format(dBalQty, "##,##0;(##,###)")) & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & "" & IIf(dBalValue = 0, "&nbsp;", Format(dBalValue, "##,##0.00;(##,###.00)")) & "</a></td>")

                    ' ---- Print Ontime Shipment Values ---------------------------------------
                    strAnchor = GetAnchorString(strGroupString, "0,0", True)
                    dblPage = IIf(dblOTQty > 0 And dblPOShipQty > 0, (dblOTQty * 100) / dblPOShipQty, 0)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & "" & IIf(dblPOCount - dblDelPOCount - dblPOPartialShipCount = 0, "&nbsp;", Format(dblPOCount - dblDelPOCount - dblPOPartialShipCount, "##,##0;(##,###)")) & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & "" & IIf(dblOTQty = 0, "&nbsp;", Format(dblOTQty, "##,##0;(##,###)")) & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & "" & IIf(dblPage = 0, "&nbsp;", Format(dblPage, "##,##0;(##,###)") & "%") & "</a></td>")
                    ' -------------------------------------------------------------------------

                    ' ---- Print Delay PO Count -----------------------------------------------
                    strAnchor = GetAnchorString(strGroupString, "1,", True)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & "" & IIf(dblDelPOCount = 0, "&nbsp;", Format(dblDelPOCount, "##,##0;(##,###)")) & "</a></td>")

                    ' ---- Print Column Values ------------------------------------------------
                    iDay = 0
                    For k = 0 To arrDaysSlab.Length - 1

                        Try
                            dblVal = dtTemp.Rows(i).Item("Qty" & k)
                            dblVal2 = dtTemp.Rows(i).Item("Count" & k)
                        Catch ex As Exception
                            dblVal = 0
                            dblVal2 = 0
                        End Try

                        dblT2Qty(k) = Val(dblT2Qty(k)) + dblVal
                        dblT1Qty(k) = Val(dblT1Qty(k)) + dblVal
                        dblGQty(k) = Val(dblGQty(k)) + dblVal

                        dblT2Count(k) = Val(dblT2Count(k)) + dblVal2
                        dblT1Count(k) = Val(dblT1Count(k)) + dblVal2
                        dblGCount(k) = Val(dblGCount(k)) + dblVal2

                        dblPage = IIf(dblVal > 0 And dblPOShipQty > 0, (dblVal * 100) / dblPOShipQty, 0)

                        strValue = IIf(k = arrDaysSlab.Length - 1, Val(arrDaysSlab(k)) & ",", iDay & "," & Val(arrDaysSlab(k)))
                        strAnchor = GetAnchorString(strGroupString, strValue, True)

                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & "" & IIf(dblVal2 = 0, "&nbsp;", Format(dblVal2, "##,##0;(##,###)")) & "</a></td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & "" & IIf(dblVal = 0, "&nbsp;", Format(dblVal, "##,##0;(##,###)")) & "</a></td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " " & IIf(k < arrDaysSlab.Length - 1, "BorderRight", "BorderRightSilver") & " questions'>" & strAnchor & "" & IIf(dblPage = 0, "&nbsp;", Format(dblPage, "##,##0;(##,###)") & "%") & "</a></td>")
                        iDay = Val(arrDaysSlab(k))
                    Next
                    ' -------------------------------------------------------------------------
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                    ' -------------------------------------------------------------------------

                    intT2Count += 1
                    i += 1
                End While       ' Detail Loop
                '' ---- Print Group 2 Footer - Totals --------------------------------------
                If Trim(strGroupName2) <> "" And intT2Count > 1 Then
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2)
                    strAnchor = GetAnchorString(strGroupString, "", intReportLevel > 2)

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & "Sub Total</a>&nbsp;</td>")

                    ' Print PO Values
                    strAnchor = GetAnchorString(strGroupString, "", True)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT2POCount = 0, "&nbsp;", Format(dblT2POCount, "##,##0;(##,###)")) & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT2POValue = 0, "&nbsp;", Format(dblT2POValue, "##,##0.00;(##,###.00)")) & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT2POQty = 0, "&nbsp;", Format(dblT2POQty, "##,##0;(##,###)")) & "</a></td>")

                    ' Print Shipment Values
                    strAnchor = GetAnchorString(strGroupString, "", True)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT2POCount = 0, "&nbsp;", Format(dblT2POCount, "##,##0;(##,###)")) & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT2POShipValue = 0, "&nbsp;", Format(dblT2POShipValue, "##,##0.00;(##,###.00)")) & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT2POShipQty = 0, "&nbsp;", Format(dblT2POShipQty, "##,##0;(##,###)")) & "</a></td>")

                    ' Print Parital Shipment Values
                    If bPartialShipment Then
                        strAnchor = GetAnchorString(strGroupString & "|56~1", "", True)
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT2POPartialShipCount = 0, "&nbsp;", Format(dblT2POPartialShipCount, "##,##0;(##,###)")) & "</a></td>")
                    End If

                    ' Print Balance Values
                    strAnchor = GetAnchorString(strGroupString, "", True)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dT2BalQty = 0, "&nbsp;", Format(dT2BalQty, "##,##0;(##,###)")) & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dT2BalValue = 0, "&nbsp;", Format(dT2BalValue, "##,##0.00;(##,###.00)")) & "</a></td>")

                    ' Print OnTime Values
                    strAnchor = GetAnchorString(strGroupString, "0,0", True)
                    dblPage = IIf(dblT2OTQty > 0 And dblT2POShipQty > 0, (dblT2OTQty * 100) / dblT2POShipQty, 0)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT2POCount - dblT2DelPOCount - dblT2POPartialShipCount = 0, "&nbsp;", Format(dblT2POCount - dblT2DelPOCount - dblT2POPartialShipCount, "##,##0;(##,###)")) & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT2OTQty = 0, "&nbsp;", Format(dblT2OTQty, "##,##0;(##,###)")) & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblPage = 0, "&nbsp;", Format(dblPage, "##,##0;(##,###)") & "%") & "</a></td>")

                    ' Print Delay PO Count
                    strAnchor = GetAnchorString(strGroupString, "0,0", True)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT2DelPOCount = 0, "&nbsp;", Format(dblT2DelPOCount, "##,##0;(##,###)")) & "</a></td>")

                    ' Print Column Value
                    iDay = 0
                    For k = 0 To arrDaysSlab.Length - 1
                        dblVal = dblT2Qty(k)
                        dblVal2 = dblT2Count(k)
                        dblPage = IIf(dblVal > 0 And dblT2POShipQty > 0, (dblVal * 100) / dblT2POShipQty, 0)

                        strValue = IIf(k = arrDaysSlab.Length - 1, Val(arrDaysSlab(k)) & ",", iDay & "," & Val(arrDaysSlab(k)))
                        strAnchor = GetAnchorString(strGroupString, strValue, True)

                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblVal2 = 0, "&nbsp;", Format(dblVal2, "##,##0;(##,###)")) & "</a></td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblVal = 0, "&nbsp;", Format(dblVal, "##,##0;(##,###)")) & "</a></td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop " & IIf(k < arrDaysSlab.Length - 1, "BorderRight", "BorderRightSilver") & " questions Bold'>" & strAnchor & IIf(dblPage = 0, "&nbsp;", Format(dblPage, "##,##0;(##,###)") & "%") & "</a></td>")
                        iDay = Val(arrDaysSlab(k))
                    Next

                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                End If
                intT1Count += 1
                ' -------------------------------------------------------------------------
            Loop       ' Group Loop
            ' ---- Print Group 1 Footer - Totals --------------------------------------
            If Trim(strGroupName1) <> "" And intT1Count > 1 Then
                strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1)
                strAnchor = GetAnchorString(strGroupString, "", intReportLevel > 2)

                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='38%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & "Total</a>&nbsp;</td>")

                ' Print PO Values
                strAnchor = GetAnchorString(strGroupString, "", True)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT1POCount = 0, "&nbsp;", Format(dblT1POCount, "##,##0;(##,###)")) & "</a></td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT1POValue = 0, "&nbsp;", Format(dblT1POValue, "##,##0.00;(##,###.00)")) & "</a></td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT1POQty = 0, "&nbsp;", Format(dblT1POQty, "##,##0;(##,###)")) & "</a></td>")

                ' Print Shipment Values
                strAnchor = GetAnchorString(strGroupString, "", True)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT1POCount = 0, "&nbsp;", Format(dblT1POCount, "##,##0;(##,###)")) & "</a></td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT1POShipValue = 0, "&nbsp;", Format(dblT1POShipValue, "##,##0.00;(##,###.00)")) & "</a></td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT1POShipQty = 0, "&nbsp;", Format(dblT1POShipQty, "##,##0;(##,###)")) & "</a></td>")

                ' Print Partial Shipment Values
                If bPartialShipment Then
                    strAnchor = GetAnchorString(strGroupString & "|56~1", "", True)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT1POPartialShipCount = 0, "&nbsp;", Format(dblT1POPartialShipCount, "##,##0;(##,###)")) & "</a></td>")
                End If

                ' Print Balance Values
                strAnchor = GetAnchorString(strGroupString, "", True)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dT1BalQty = 0, "&nbsp;", Format(dT1BalQty, "##,##0;(##,###)")) & "</a></td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dT1BalValue = 0, "&nbsp;", Format(dT1BalValue, "##,##0.00;(##,###.00)")) & "</a></td>")

                ' Print OnTime Values
                strAnchor = GetAnchorString(strGroupString, "0,0", True)
                dblPage = IIf(dblT1OTQty > 0 And dblT1POShipQty > 0, (dblT1OTQty * 100) / dblT1POShipQty, 0)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT1POCount - dblT1DelPOCount = 0 - dblT1POPartialShipCount, "&nbsp;", Format(dblT1POCount - dblT1DelPOCount - dblT1POPartialShipCount, "##,##0;(##,###)")) & "</a></td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT1OTQty = 0, "&nbsp;", Format(dblT1OTQty, "##,##0;(##,###)")) & "</a></td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblPage = 0, "&nbsp;", Format(dblPage, "##,##0;(##,###)") & "%") & "</a></td>")

                ' Print Delay PO Count
                strAnchor = GetAnchorString(strGroupString, "0,0", True)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT1DelPOCount = 0, "&nbsp;", Format(dblT1DelPOCount, "##,##0;(##,###)")) & "</a></td>")

                ' Print Column Value
                iDay = 0
                For k = 0 To arrDaysSlab.Length - 1
                    dblVal = dblT1Qty(k)
                    dblVal2 = dblT1Count(k)
                    dblPage = IIf(dblVal > 0 And dblT1POShipQty > 0, (dblVal * 100) / dblT1POShipQty, 0)

                    strValue = IIf(k = arrDaysSlab.Length - 1, Val(arrDaysSlab(k)) & ",", iDay & "," & Val(arrDaysSlab(k)))
                    strAnchor = GetAnchorString(strGroupString, strValue, True)

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblVal2 = 0, "&nbsp;", Format(dblVal2, "##,##0;(##,###)")) & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblVal = 0, "&nbsp;", Format(dblVal, "##,##0;(##,###)")) & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTop " & IIf(k < arrDaysSlab.Length - 1, "BorderRight", "BorderRightSilver") & " questions Bold'>" & strAnchor & IIf(dblPage = 0, "&nbsp;", Format(dblPage, "##,##0;(##,###)") & "%") & "</a></td>")
                    iDay = Val(arrDaysSlab(k))
                Next

                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            End If
            ' -------------------------------------------------------------------------
        End While       ' Group Loop

        ' ---- Print Summary - Grand Totals ---------------------------------------
        strGroupString = ""
        strAnchor = GetAnchorString(strGroupString, "", intReportLevel > 2)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' width='25%' align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & strAnchor & "Grand Total</a>&nbsp;</td>")

        ' Print PO Values
        strAnchor = GetAnchorString(strGroupString, "", True)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & strAnchor & IIf(dblGPOCount = 0, "&nbsp;", Format(dblGPOCount, "##,##0;(##,###)")) & "<a/></td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & strAnchor & IIf(dblGPOValue = 0, "&nbsp;", Format(dblGPOValue, "##,##0.00;(##,###.00)")) & "<a/></td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & strAnchor & IIf(dblGPOQty = 0, "&nbsp;", Format(dblGPOQty, "##,##0;(##,###)")) & "<a/></td>")

        ' Print Shipment Values
        strAnchor = GetAnchorString(strGroupString, "", True)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & strAnchor & IIf(dblGPOCount = 0, "&nbsp;", Format(dblGPOCount, "##,##0;(##,###)")) & "<a/></td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & strAnchor & IIf(dblGPOShipValue = 0, "&nbsp;", Format(dblGPOShipValue, "##,##0.00;(##,###.00)")) & "<a/></td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & strAnchor & IIf(dblGPOShipQty = 0, "&nbsp;", Format(dblGPOShipQty, "##,##0;(##,###)")) & "<a/></td>")

        ' Print Parital Shipment Values
        If bPartialShipment Then
            strAnchor = GetAnchorString(strGroupString & "|56~1", "", True)
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & strAnchor & IIf(dblGPOPartialShipCount = 0, "&nbsp;", Format(dblGPOPartialShipCount, "##,##0;(##,###)")) & "<a/></td>")
        End If

        ' Print Balance Values
        strAnchor = GetAnchorString(strGroupString, "", True)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & strAnchor & IIf(dGBalQty = 0, "&nbsp;", Format(dGBalQty, "##,##0;(##,###)")) & "<a/></td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & strAnchor & IIf(dGBalValue = 0, "&nbsp;", Format(dGBalValue, "##,##0.00;(##,###.00)")) & "<a/></td>")

        ' Print OnTime Values
        strAnchor = GetAnchorString(strGroupString, "0,0", True)
        dblPage = IIf(dblGOTQty > 0 And dblGPOShipQty > 0, (dblGOTQty * 100) / dblGPOShipQty, 0)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & strAnchor & IIf(dblGPOCount - dblGDelPOCount - dblGPOPartialShipCount = 0, "&nbsp;", Format(dblGPOCount - dblGDelPOCount - dblGPOPartialShipCount, "##,##0;(##,###)")) & "<a/></td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & strAnchor & IIf(dblGOTQty = 0, "&nbsp;", Format(dblGOTQty, "##,##0;(##,###)")) & "<a/></td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & strAnchor & IIf(dblPage = 0, "&nbsp;", Format(dblPage, "##,##0;(##,###)") & "%") & "<a/></td>")

        ' Print Delay PO Count
        strAnchor = GetAnchorString(strGroupString, "0,0", True)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & strAnchor & IIf(dblGDelPOCount = 0, "&nbsp;", Format(dblGDelPOCount, "##,##0;(##,###)")) & "<a/></td>")

        ' Print Column Value
        iDay = 0
        For k = 0 To arrDaysSlab.Length - 1
            dblVal = dblGQty(k)
            dblVal2 = dblGCount(k)
            dblPage = IIf(dblVal > 0 And dblGPOShipQty > 0, (dblVal * 100) / dblGPOShipQty, 0)

            strValue = IIf(k = arrDaysSlab.Length - 1, Val(arrDaysSlab(k)) & ",", iDay & "," & Val(arrDaysSlab(k)))
            strAnchor = GetAnchorString(strGroupString, strValue, True)

            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & strAnchor & IIf(dblVal2 = 0, "&nbsp;", Format(dblVal2, "##,##0;(##,###)")) & "<a/></td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & strAnchor & IIf(dblVal = 0, "&nbsp;", Format(dblVal, "##,##0;(##,###)")) & "<a/></td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver " & IIf(k < arrDaysSlab.Length - 1, "BorderRightWhite", "BorderRightSilver") & " questions Bold'>" & strAnchor & IIf(dblPage = 0, "&nbsp;", Format(dblPage, "##,##0;(##,###)") & "%") & "<a/></td>")
            iDay = Val(arrDaysSlab(k))
        Next
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        ' -------------------------------------------------------------------------
        MISReportFx.PutValue(MISReportFx.OpenMode, "</table><br /><br /><br />")

    End Sub
    Public Sub FormatReportColumn(ByVal intMode As Integer)
        Dim strValue, strValue2, strColumnHeading As String
        Dim intCol, iVal As Integer
        Dim strRow1, strRow2 As String

        strColumnHeading = "" : strValue = "" : strValue2 = ""
        intTotalColumn = 15 + (arrDaysSlab.Length * 2) + IIf(bPartialShipment, 1, 0)


        If Trim(strXCaption(0)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(2))

        MISReportFx.PutValue(intMode, "<table id='tblHeader1' class='tblHeader1' cellspacing='0' cellpadding='2' border='0' width='100%'>")


        ' -- Print Period -----------------------------------------------
        strValue = "For the shipment period from " & dtDate1.ToString("dd-MMM-yyyy") & " till " & dtDate2.ToString("dd-MMM-yyyy")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td style='background-color:white;' colspan='" & intTotalColumn & "' align=left valign='middle' class='Header questions Bold'>&nbsp;" & Trim(strValue) & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        ' ---------------------------------------------------------------

        ' ---- Print Particulars Column -------------------------------------------
        'For VOGUESERV Customization----------08AUG15(By DK)
        strValue = "Delivery Performance on " & IIf(Val(arrParamString(27)) = 2, Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~25")), IIf(Val(arrParamString(27)) > 0, "Latest" & " Delivery Date", "Original" & " Delivery Date"))
        strRow1 = "<tr>" & vbNewLine _
            & "<td colspan='3' width='25%' align='center' valign='middle' class='Header silver BorderLeftSilver BorderTopSilver BorderRightWhite questions Bold'>" & vbNewLine _
            & "<big>" & strValue & "</big></td>" & vbNewLine
        strRow2 = "<tr>" & vbNewLine _
            & "<td colspan='3' width='25%' align='center' valign='middle' class='Header silver BorderLeftSilver BorderTopWhite BorderRightWhite questions Bold'>" & vbNewLine _
            & "" & strColumnHeading & "</td>" & vbNewLine
        ' -------------------------------------------------------------------------

        ' ---- Print PO Column ----------------------------------------------
        strValue = Trim(MISReportFx.CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name))
        strRow1 &= "<td colspan='3' width='3%' align='center' valign='middle' class='Header silver BorderTopSilver BorderRightWhite questions Bold'>PO</td>" & vbNewLine
        strRow2 &= "<td width='1%' align='center' valign='middle' class='Header silver BorderTopWhite BorderRightWhite questions Bold'>PO Count</td>" & vbNewLine _
            & "<td width='1%' align='center' valign='middle' class='Header silver BorderTopWhite BorderRightWhite questions Bold'>Value (" & strValue & ")</td>" & vbNewLine _
            & "<td width='1%' align='center' valign='middle' class='Header silver BorderTopWhite BorderRightWhite questions Bold'>Qty</td>" & vbNewLine
        ' -------------------------------------------------------------------------

        ' ---- Print Shipment Column ----------------------------------------------
        strValue = Trim(MISReportFx.CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name))
        strRow1 &= "<td colspan='3' width='3%' align='center' valign='middle' class='Header silver BorderTopSilver BorderRightWhite questions Bold'>Shipped</td>" & vbNewLine
        strRow2 &= "<td width='1%' align='center' valign='middle' class='Header silver BorderTopWhite BorderRightWhite questions Bold'>PO</td>" & vbNewLine _
            & "<td width='1%' align='center' valign='middle' class='Header silver BorderTopWhite BorderRightWhite questions Bold'>Value (" & strValue & ")</td>" & vbNewLine _
            & "<td width='1%' align='center' valign='middle' class='Header silver BorderTopWhite BorderRightWhite questions Bold'>Qty</td>" & vbNewLine
        ' -------------------------------------------------------------------------

        ' ---- Print Partial Shipment Column ----------------------------------------------
        If bPartialShipment Then
            strValue = Trim(MISReportFx.CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name))
            strRow1 &= "<td colspan='1' width='1%' align='center' valign='middle' class='Header silver BorderTopSilver BorderRightWhite questions Bold'>Partially Delayed</td>" & vbNewLine
            strRow2 &= "<td width='1%' align='center' valign='middle' class='Header silver BorderTopWhite BorderRightWhite questions Bold'>PO Count</td>" & vbNewLine
        End If
        ' -------------------------------------------------------------------------

        ' ---- Print Balance Column ----------------------------------------------
        strValue = Trim(MISReportFx.CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name))
        strRow1 &= "<td colspan='2' width='2%' align='center' valign='middle' class='Header silver BorderTopSilver BorderRightWhite questions Bold'>Balance / Cancelled</td>" & vbNewLine
        strRow2 &= "<td width='1%' align='center' valign='middle' class='Header silver BorderTopWhite BorderRightWhite questions Bold'>Qty</td>" & vbNewLine _
            & "<td width='1%' align='center' valign='middle' class='Header silver BorderTopWhite BorderRightWhite questions Bold'>Value (" & strValue & ")</td>" & vbNewLine
        ' -------------------------------------------------------------------------

        ' ---- Print On-Time Column -----------------------------------------------
        strRow1 &= "<td colspan='3' width='2%' align='center' valign='middle' class='Header silver BorderTopSilver BorderRightWhite questions Bold'>On-Time</td>" & vbNewLine
        strRow2 &= "<td width='1%' align='center' valign='middle' class='Header silver BorderTopWhite BorderRightWhite questions Bold'>Count</td>" & vbNewLine _
            & "<td width='1%' align='center' valign='middle' class='Header silver BorderTopWhite BorderRightWhite questions Bold'>Qty</td>" & vbNewLine _
            & "<td width='1%' align='center' valign='middle' class='Header silver BorderTopWhite BorderRightWhite questions Bold'>%age</td>" & vbNewLine
        ' -------------------------------------------------------------------------

        ' ---- Print Delay PO Count Column ----------------------------------------
        strRow1 &= "<td colspan='1' width='2%' align='center' valign='middle' class='Header silver BorderTopSilver BorderRightWhite questions Bold'>Delay</td>" & vbNewLine
        strRow2 &= "<td width='1%' align='center' valign='middle' class='Header silver BorderTopWhite BorderRightWhite questions Bold'>PO Count</td>" & vbNewLine
        ' -------------------------------------------------------------------------

        ' ---- Print Dynamic Columns ----------------------------------------------
        iVal = 1
        For intCol = 0 To arrDaysSlab.Length - 1
            '' strValue = IIf(intCol < arrDaysSlab.Length - 1, "<= ", "> ") & Format(Val(arrDaysSlab(intCol)), "0") & " days"
            strValue = IIf(intCol < arrDaysSlab.Length - 1, Format(iVal, "0") & "-", "> ") & Format(Val(arrDaysSlab(intCol)), "0") & " days"
            iVal = Val(arrDaysSlab(intCol)) + 1 ' By Abhishek 29-June-2012 - Add 1 to format a caption 1-7, 8-14 likely
            strRow1 &= "<td colspan='3' width='2%' align='center' valign='middle' class='Header silver BorderTopSilver " & IIf(intCol < arrDaysSlab.Length - 1, "BorderRightWhite", "BorderRightSilver") & " questions Bold'>" & strValue & "</td>" & vbNewLine
            strRow2 &= "<td width='1%' align='center' valign='middle' class='Header silver BorderTopWhite BorderRightWhite questions Bold'>Count</td>" & vbNewLine _
                & "<td width='1%' align='center' valign='middle' class='Header silver BorderTopWhite BorderRightWhite questions Bold'>Qty</td>" & vbNewLine _
                & "<td width='1%' align='center' valign='middle' class='Header silver BorderTopWhite " & IIf(intCol < arrDaysSlab.Length - 1, "BorderRightWhite", "BorderRightSilver") & " questions Bold'>%age</td>" & vbNewLine
        Next
        ' -------------------------------------------------------------------------

        MISReportFx.PutValue(intMode, strRow1)
        MISReportFx.PutValue(intMode, strRow2)
    End Sub

    Private Function GetAnchorString(ByVal ReplaceStringValue As String, ByVal DaySlab As String, Optional ByVal Detail As Boolean = True) As String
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
        If Detail Then
            ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") _
                & "21~65|24~0|25~0|26~|27~0|28~|29~0|30~6|31~" & Val(arrParamString(27)) & "" & "|38~7" _
                & "|58~" & DaySlab
        End If
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & IIf(Detail, "7", "0") & Chr(34) & ", " _
             & Chr(34) & IIf(Detail, "MIS088", "MIS077") & Chr(34) & ", " _
             & Chr(34) & IIf(Detail, "401071000", "401098000") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamInfo, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillFullText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strRowDataString, "#", "%23"), "&", "%26") & Chr(34) & ")'>"
        ' -------------------------------------------------------------------------

        Return strAnchorString
    End Function
#End Region

#Region " Build Query "
    Public Function GenerateDeliveryPerformanceColumnarQuery() As String
        Dim intColLoop, iDays As Int16
        Dim strSQL, strView, strValue1, strShipmentTargetDate As String

        ' ====================== Build Innermost View ==================================================================
        ' ---- Set Shipment Target Date ---------------------------------
        If Val(arrParamString(27)) = 1 Then
            strShipmentTargetDate = "ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ConfirmDelDt,POMIS.Dt))"
        ElseIf Val(arrParamString(27)) = 2 Then
            'For VOGUESERV Customization----------07AUG15(By DK)
            strShipmentTargetDate = " ISNULL(POItemHdr.ETD,POItemHdr.ConfirmDelDt) "
        Else
            strShipmentTargetDate = "ISNULL(POItemHdr.ConfirmDelDt,POMIS.Dt) "
        End If
        ' ---------------------------------------------------------------

        ' ---- Build Days Slab Values -----------------------------------
        strView = ""
        strValue1 = "DateDiff(dd, " & strShipmentTargetDate & ", POItemHdr.ShipDt)"
        strView &= " QtyOnTime = (Case When " & strValue1 & " <= 0 Then POItemHdr.ShippedQty Else 0 End), " & vbNewLine & _
            " ValueOnTime = (Case When " & strValue1 & " <= 0 Then POItemHdr.ShippedValue * ISNULL(gdCurr.ConvUS,1) Else 0 End), " & vbNewLine & _
            " DelayedItemCount = (Case When " & strValue1 & " > 0 Then 1 Else 0 End), "

        iDays = 0
        For intColLoop = 0 To arrDaysSlab.Length - 1
            If intColLoop = arrDaysSlab.Length - 1 Then
                strValue = "" & strValue1 & " > " & arrDaysSlab(intColLoop) & " "
            Else
                strValue = "" & strValue1 & " > " & iDays & " And " & strValue1 & " <= " & arrDaysSlab(intColLoop) & " "
            End If
            strView &= " Qty" & intColLoop & " = (Case When " & strValue & " Then POItemHdr.ShippedQty Else 0 End), " & _
                " Value" & intColLoop & " = (Case When " & strValue & " Then POItemHdr.ShippedValue * ISNULL(gdCurr.ConvUS,1) Else 0 End), " & vbNewLine
            iDays = Val(arrDaysSlab(intColLoop)) '+ 1  ' By Abhishek 29-June-2012 - Add 1 to format a Data 1-7, 8-14 likely

        Next
        ' ---------------------------------------------------------------

        ' ---- Build Query ----------------------------------------------
        strSQL = " Select " & _
            " " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & vbNewLine & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & vbNewLine & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & vbNewLine & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & vbNewLine & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & vbNewLine & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, " & vbNewLine & _
            " " & strView & " " & vbNewLine & _
            " POHdr.pRowID As POID, POItemHdr.ShippedQty As ShippedQty, " & vbNewLine & _
            "   (POItemHdr.ShippedValue * ISNULL(gdCurr.ConvUS,1)) As ShippedValue, " & vbNewLine & _
            " POItemHdr.Qty As POQty, (POItemHdr.Qty * ISNULL(POItemHdr.AvgPrice,POItemHdr.Price) * ISNULL(gdCurr.ConvUS,1)) As POValue," & _
            " (Case When POItemHdr.Qty - POItemHdr.ShippedQty < 0 Then 0 Else (POItemHdr.Qty - POItemHdr.ShippedQty) End) As BalanceQty, " & vbNewLine & _
            " Case When (POItemHdr.Qty - POItemHdr.ShippedQty) < 0 Then 0 Else (POItemHdr.Qty - POItemHdr.ShippedQty) * ISNULL(POItemHdr.AvgPrice,POItemHdr.Price) * ISNULL(gdCurr.ConvUS,1) End As BalanceValue " & vbNewLine & _
            " From POMISSummary POMIS " & vbNewLine & _
            " Inner Join POHdr on POHdr.pRowID = POMIS.POID " & vbNewLine & _
            " Inner Join POItemHdr on POItemHdr.pRowID = POMIS.POItemHdrID " & vbNewLine & _
            " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'') " & vbNewLine & _
            " 	    And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & vbNewLine & _
            " 			    Where gdCurr1.GenRowID = gdCurr.GenRowID " & vbNewLine & _
            "                   And gdCurr1.ConvUS > 0 And gdCurr1.ConvDate <= POMIS.Dt " & vbNewLine & _
            "           Order by ConvDate Desc) " & vbNewLine & _
            " " & strJoinON & " " & vbNewLine & _
            " Where POMIS.Status = 65 " & strAddOnWhere & " " & vbNewLine
        ' ---------------------------------------------------------------
        ' ==============================================================================================================

        ' ====================== Build PO wise Summary =================================================================
        ' ---- Build Days Slab Values -----------------------------------
        strValue = ""
        For intColLoop = 0 To arrDaysSlab.Length - 1
            strValue &= " SUM(v.Qty" & intColLoop & ") As Qty" & intColLoop & ", " & _
                " SUM(v.Value" & intColLoop & ") As Value" & intColLoop & ", " & _
                " Count" & intColLoop & " = (" & String.Format(GetCountQuery(arrDaysSlab.Length, intColLoop), "(Case When Sum(Qty" & intColLoop & ") > 0 And Sum(QtyOnTime) < 1 Then 1 Else 0 End)") & "),"
        Next
        ' ---------------------------------------------------------------

        ' ---- Build Query ----------------------------------------------
        strView = " Select v.GroupID1, v.GroupName1, v.GroupID2, v.GroupName2, v.GroupID3, v.GroupName3, v.POID, " & vbNewLine & _
             "      SUM(v.QtyOnTime) As QtyOnTime, SUM(v.ValueOnTime) As ValueOnTime, " & strValue & " " & vbNewLine & _
             "      SUM(v.ShippedQty) As ShippedQty, SUM(v.ShippedValue) As ShippedValue, SUM(v.POQty) As POQty, SUM(v.POValue) As POValue, " & vbNewLine & _
             "      SUM(v.BalanceQty) As BalanceQty,SUM(v.BalanceValue) As BalanceValue, " & vbNewLine & _
             "      (Case When Sum(v.DelayedItemCount) > 0 Then 1 Else 0 End) As DelayedPOCount, Count(*) As ItemCount, Sum(DelayedItemCount) As DelayedItemCount, "
        If bPartialShipment Then
            strView &= "    PartialShipment = (Case When ISNULL((Select Count(Distinct iHdr.pRowID) From InvoiceHdr iHdr " & _
             "                      Inner Join InvoicePODtl iDtl On iDtl.InvHdrID = iHdr.pRowID Inner Join POItemHdr POIH On POIH.pRowID = iDtl.POItemHdrID " & _
             "                      Where POIH.POID = v.POID) ,0) > 1 Then 1 Else 0 End) "
        Else
            strView &= "    0 As PartialShipment "
        End If

        strView &= " From (" & strSQL & ") v " & vbNewLine & _
             " Where 1=1 " & vbNewLine & _
             " Group by v.GroupID1, v.GroupName1, v.GroupID2, v.GroupName2, v.GroupID3, v.GroupName3, v.POID " & vbNewLine
        ' ---------------------------------------------------------------
        ' ==============================================================================================================

        ' ====================== FInalize Query ========================================================================
        ' ---- Build Days Slab Values -----------------------------------
        strValue = ""
        For intColLoop = 0 To arrDaysSlab.Length - 1
            strValue &= " SUM(v.Qty" & intColLoop & ") As Qty" & intColLoop & ",SUM(v.Count" & intColLoop & ") As Count" & intColLoop & ", "
        Next
        ' ---------------------------------------------------------------

        ' ---- Build Query ----------------------------------------------
        ' ---------------------------------------------------------------
        ' ==============================================================================================================

        ' -- Finalize Query --------------------------------------
        strSQL = " Select t.GroupID1, t.GroupName1, t.GroupID2, t.GroupName2, t.GroupID3, t.GroupName3, " & vbNewLine & _
            "      Count(*) As POCount, SUM(t.QtyOnTime) As QtyOnTime, SUM(t.ValueOnTime) As ValueOnTime, " & Replace(strValue, "v.", "t.") & " " & vbNewLine & _
            "      SUM(t.ShippedQty) As ShippedQty, SUM(t.ShippedValue) As ShippedValue, SUM(t.POQty) As POQty, SUM(t.POValue) As POValue, " & vbNewLine & _
            "      SUM(Case When t.PartialShipment > 0 And t.DelayedPOCount > 0 And t.QtyOnTime > 0 Then 1 Else 0 End) As PartialShipment, " & vbNewLine & _
            "      SUM(t.BalanceQty) As BalanceQty, SUM(t.BalanceValue) As BalanceValue, " & _
            "      Sum(Case When t.ItemCount > 0 And t.ItemCount = t.DelayedItemCount Then 1 Else 0 End) As DelayedPOCount " & vbNewLine & _
            " From (" & strView & ") t " & vbNewLine & _
            " Where 1=1 " & vbNewLine & _
            " Group by t.GroupID1, t.GroupName1, t.GroupID2, t.GroupName2, t.GroupID3, t.GroupName3 " & vbNewLine & _
            " Order by t.GroupName1, t.GroupName2, t.GroupName3  "
        ' ---------------------------------------------------------------
        Return strSQL
    End Function
    Private Function GetAdditionalCriteria() As String
        Dim strSelQry As String

        strSelQry = ""

        ' -- Team Filter --------------------------------------------------
        strSelQry &= " And " & MISReportFx.POFxn.GetUserInPOTeamCount(, , MISReportFx.ContactType, MISReportFx.UserID, MISReportFx.IsSrMgmt, MISReportFx.ContactID, MISReportFx.AssoContactID) & " > 0 "
        ' -- End - Team Filter --------------------------------------------

        ' -- Shipment Period --------------------------------------------
        strSelQry &= " And POMIS.Dt >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
            " And DateAdd(d, -1, POMIS.Dt) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
        ' -- End - Shipment Period --------------------------------------

        ' -- PO Types ---------------------------------------------------
        If Val(arrParamString(22)) > 0 Then
            If Val(arrParamString(22)) = 1 Then
                strSelQry &= " And Convert(int, POHdr.POType) <= 1 "
            Else
                strSelQry &= " And Convert(int, POHdr.POType) = " & Val(arrParamString(22)) & " "
            End If
        End If
        strSelQry &= " And Convert(int, POHdr.POType) < 50 "
        If Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then
            strSelQry &= " And Convert(int, POHdr.POType) in (" & Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) & ") "
        End If
        ' ---------------------------------------------------------------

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

        ' -- Work on XValue 3 ----------------------------------------------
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
        End If
        ' --------------------------------------------------------------
        If blnHTML Then
            strSelCriteria = "<p class='question'>" & strSelCriteria & "</p>"
        End If

        Return strSelCriteria
    End Function
    Private Function GetCountQuery(ByVal count As Integer, ByVal current As Integer) As String
        Dim qry As String = ""
        For i = current + 1 To count - 1
            qry &= IIf(Not String.IsNullOrEmpty(qry), " + ", "") & "Sum(v.Qty" & i & ") "
        Next
        Return "Case When " & IIf(String.IsNullOrEmpty(qry), "1=2", qry & " > 0") & " Then 0 Else {0} End"
    End Function
#End Region

End Class
