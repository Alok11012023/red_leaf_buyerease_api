Imports Microsoft.VisualBasic
Imports System.Web.Mail
Imports System.Web
Imports System.Web.Configuration

Public Class MRPProfitability
    Private MISReportFx As MISReports
    Private ds As DataSet
    Private dtTemp As DataTable

    Private arrParamString(), arrParamText(), arrMoreParamInfo(), strRowDataString, _
        strXCaption(2), strXValue(2), strXValueIDs(2), strXValueIdx(2), strXValueSelIdx(2) As String
    Private strJoinON, strAddOnWhere, strGroupString, sTypeOfReport As String
    Private intReportLevel, intColumnCount As Int16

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
        'Type Of Report Using In MRP Actual Cost Report----26AUG15
        sTypeOfReport = Trim(arrParamString(0))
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
        Dim dr() As DataRow

        strQry = ""
        ' ============== Fetch Data ======================================================================
        MISReportFx.ProcessMessage = "Retrieving Data.."
        ' ---- Build Query ----------------------------------------------
        If sTypeOfReport = "MIS_MRPCOST" Then
            'Type Of Report Using In MRP Actual Cost Report----26AUG15
            strQry = GetActualCostDetailQuery(Trim(arrParamString(1)))
        Else
            strQry = GenerateMRPProfitabilityQuery()
        End If
        ' ---------------------------------------------------------------

        ' -- Execute Query ----------------------------------------------
        Try
            ds = MISReportFx.CommonFxn.GetData(strQry)
            'dtTemp = New DataTable
            'dr = ds.Tables(0).Select("ActualCost is not null") ' Actual Cost Refers to Value of All Vendor POs against MRP
            'If dr.Length > 0 Then
            'dtTemp = dr.CopyToDataTable()
            'End If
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
        If sTypeOfReport = "MIS_MRPCOST" Then
            GenerateActualCostReport(MISReportFx.OpenMode)
        Else
            GenerateMRPProfitabilityReport(MISReportFx.OpenMode)
        End If
        ' ---------------------------------------------------------------

        ' -- Build Selection Criteria String ----------------------------
        strValue = BuildSelectionCriteriaMIS()
        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        ' ---------------------------------------------------------------

    End Sub

#Region " Generate Report "
    Private Sub GenerateMRPProfitabilityReport(ByVal intMode As Integer)
        Dim i, iSr, intT1Count, intT2Count, intT3Count, intPOColSpan As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strValue, strAnchor As String
        Dim blnGroup1Printed, blnGroup2Printed, blnGroup3Printed, blnPrintPO As Boolean
        Dim dMRPCost_PO, dMRPCost_POIH, dMRPCost_POIDtl, dMRPCost, dMRPCostGrp1, dMRPCostGrp2, dMRPCostGrp3, GdMRPCost As Double
        Dim dPOValue, dPOValueGrp1, dPOValueGrp2, dPOValueGrp3, GdPOValue As Double
        Dim dPL, dPLGrp1, dPLGrp2, dPLGrp3, GdPL As Double
        Dim dItemVsMRP, dItemVsMRP_Grp1, dItemVsMRP_Grp2, dItemVsMRP_Grp3, GdItemVsMRP As Double
        Dim dMRPVsActual, dMRPVsActual_Grp1, dMRPVsActual_Grp2, dMRPVsActual_Grp3, GdMRPVsActual As Double
        Dim dActualCost, dActualCostGrp1, dActualCostGrp2, dActualCostGrp3, GdActualCost As Double
        Dim dItemValue As Double

        Dim dblPrO, dblPO, sItemDescr, sPOID As String
        '----------------------------------------------------------

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<table width='100%'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='" & intColumnCount & "' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------

        FormatReportColumn(intMode)

        i = 0 : iSr = 0 : intT1Count = 0 : intT2Count = 0 : intT3Count = 0 : intPOColSpan = 1
        sPOID = ""
        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            blnGroup1Printed = False
            dMRPCostGrp1 = 0 : dPLGrp1 = 0 : dPOValueGrp1 = 0 : intT1Count = 0 : dActualCostGrp1 = 0 : dMRPVsActual_Grp1 = 0 : dItemVsMRP_Grp1 = 0
            sPOID = ""
            Do While i < dtTemp.Rows.Count             ' Group 2 Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit Do
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                blnGroup2Printed = False
                dMRPCostGrp2 = 0 : dPLGrp2 = 0 : dPOValueGrp2 = 0 : intT2Count = 0 : dActualCostGrp2 = 0 : dMRPVsActual_Grp2 = 0 : dItemVsMRP_Grp2 = 0
                sPOID = ""
                While i < dtTemp.Rows.Count     ' Group 3 Loop
                    If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Then Exit While
                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))
                    blnGroup3Printed = False
                    dMRPCostGrp3 = 0 : dPLGrp3 = 0 : dPOValueGrp3 = 0 : intT3Count = 0 : dActualCostGrp3 = 0 : dMRPVsActual_Grp3 = 0 : dItemVsMRP_Grp3 = 0
                    sPOID = ""
                    Do While i < dtTemp.Rows.Count     ' Group 3 Loop
                        If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Or strGroupID3 <> dtTemp.Rows(i).Item("GroupID3") Then Exit Do

                        ' ---- Print Group Header 1 -----------------------------------------------
                        If Not blnGroup1Printed And Trim(strGroupID1) <> "" Then
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver questext2 Bold'>&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='4' align='left' valign='top' class=' BorderTopSilver questext2 Bold'>" & Trim(strGroupName1) & "</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='8' align='left' valign='top' class=' BorderRightSilver BorderTopSilver questext2 Bold'>&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                            blnGroup1Printed = True
                            'intT2Count = 0
                            'intT1Count = 0
                        End If
                        ' -------------------------------------------------------------------------

                        ' ---- Print Group Header 2 -----------------------------------------------
                        If Not blnGroup2Printed And Trim(strGroupID2) <> "" Then
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTop questext2 Bold'>&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='left' valign='top' class='BorderTop questext2 Bold'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' align='left' valign='top' class='BorderRight BorderTop questext2 Bold'>" & Trim(strGroupName2) & "</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='8' align='left' valign='top' class=' BorderRightSilver BorderTop questext2 Bold'>&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                            blnGroup2Printed = True
                            'intT3Count = 0
                            'intT2Count = 0
                        End If
                        ' -------------------------------------------------------------------------

                        ' ---- Print Group 3 Details ----------------------------------------------
                        iSr += 1
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='Right' valign='top' class='BorderLeftSilver BorderRight BorderTop questext2'>" & Format(iSr, "0") & "&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='4%' align='left' valign='top' class='BorderTop questext2'>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' align='left' valign='top' class='BorderRight BorderTop questext2'>" & IIf(blnGroup3Printed, "&nbsp;", Trim(strGroupName3)) & "</td>")

                        blnGroup3Printed = True

                        ' ----- Calculation ------------------------------------                        
                        dItemValue = dtTemp.Rows(i).Item("ItemValue") '* dtTemp.Rows(i).Item("ProfitabilityConvRate")
                        dPL = dItemValue - IIf(IsDBNull(dtTemp.Rows(i).Item("ActualCost")), 0, dtTemp.Rows(i).Item("ActualCost"))
                        dItemVsMRP = dItemValue - dtTemp.Rows(i).Item("MRPCost")
                        dMRPVsActual = dtTemp.Rows(i).Item("MRPCost") - IIf(IsDBNull(dtTemp.Rows(i).Item("ActualCost")), 0, dtTemp.Rows(i).Item("ActualCost"))
                        sItemDescr = dtTemp.Rows(i).Item("ItemDescr")

                        dMRPCost = Val(dtTemp.Rows(i).Item("MRPCost"))
                        GdMRPCost += dMRPCost : dMRPCostGrp1 += dMRPCost : dMRPCostGrp2 += dMRPCost : dMRPCostGrp3 += dMRPCost

                        dActualCost = Val(IIf(IsDBNull(dtTemp.Rows(i).Item("ActualCost")), 0, dtTemp.Rows(i).Item("ActualCost")))
                        GdActualCost += dActualCost : dActualCostGrp1 += dActualCost : dActualCostGrp2 += dActualCost : dActualCostGrp3 += dActualCost

                        dPOValue = dItemValue
                        GdPOValue += dPOValue : dPOValueGrp1 += dPOValue : dPOValueGrp2 += dPOValue : dPOValueGrp3 += dPOValue

                        GdPL += dPL : dPLGrp1 += dPL : dPLGrp2 += dPL : dPLGrp3 += dPL
                        GdItemVsMRP += dItemVsMRP : dItemVsMRP_Grp1 += dItemVsMRP : dItemVsMRP_Grp2 += dItemVsMRP : dItemVsMRP_Grp3 += dItemVsMRP
                        GdMRPVsActual += dMRPVsActual : dMRPVsActual_Grp1 += dMRPVsActual : dMRPVsActual_Grp2 += dMRPVsActual : dMRPVsActual_Grp3 += dMRPVsActual

                        ' ------------------------------------------------------

                        ' PO No.
                        strAnchor = ""
                        If MISReportFx.OpenMode <= 5 Then
                            strAnchor = "<A class='questions' href='javascript:CallForm(" _
                                & Chr(34) & "BPO" & Chr(34) & ", " _
                                & Chr(34) & dtTemp.Rows(i).Item("POID") & Chr(34) & ", " _
                                & Chr(34) & Chr(34) & ", " _
                                & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ")'>"
                        End If

                        strValue = Trim(dtTemp.Rows(i).Item("BuyerPONo"))
                        If Trim(strValue) = "" Then strValue = Trim(dtTemp.Rows(i).Item("IIPONo"))
                        If Trim(strValue) = "" Then strValue = MISReportFx.FrontObject.removeZeros(dtTemp.Rows(i).Item("POID"), 3)
                        strValue = strAnchor & strValue

                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' rowspan='" & intPOColSpan & "' valign='top' class=' " & IIf(sPOID <> Trim(dtTemp.Rows(i).Item("POID")), "BorderTop", "") & " BorderRight questext2'> " & IIf(sPOID <> Trim(dtTemp.Rows(i).Item("POID")), strValue, "") & "</a>&nbsp;</td>")

                        ' Item Descr
                        strValue = ""
                        If Trim(dtTemp.Rows(i).Item("CustomerItemRef")) <> "" Then
                            strValue &= Trim(dtTemp.Rows(i).Item("CustomerItemRef"))
                        ElseIf Trim(dtTemp.Rows(i).Item("CustomerItemRef2")) <> "" Then
                            strValue &= Trim(dtTemp.Rows(i).Item("CustomerItemRef"))
                        ElseIf Trim(dtTemp.Rows(i).Item("ItemNo")) <> "" Then
                            strValue &= MISReportFx.FrontObject.removeZeros(dtTemp.Rows(i).Item("ItemNo"), 2)
                        Else
                            strValue &= Trim(dtTemp.Rows(i).Item("ItemSet"))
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

                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight BorderTop questext2'>&nbsp; " & strAnchor & Trim(strValue) & "</a>&nbsp;</td>")

                        ' Item Value
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight BorderTop questext2'> " & strAnchor & Format(dItemValue, "##,##0.00;(##,###.00)") & "</a>&nbsp;&nbsp;</td>")

                        ' MRP Value
                        If MISReportFx.OpenMode <= 5 Then
                            strAnchor = "<a class='questions' href=javascript:CallForm(" & "'MRP','" & dtTemp.Rows(i).Item("MRPID") & "','" & dtTemp.Rows(i).Item("POItemDtlID") & "','','','') >"
                        End If
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight BorderTop questext2'>" & strAnchor & Format(dtTemp.Rows(i).Item("MRPCost"), "##,##0.00;(##,###.00)") & "</a>&nbsp;&nbsp;</td>")

                        ' Actual Value
                        If Val(dtTemp.Rows(i).Item("ActualCost")) > 0 Then
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight BorderTop questext2'><a class='questions' href=javascript:CallForm(" & "'MIS','MIS_MRP27','403013000','MIS_MRPCOST|" & dtTemp.Rows(i).Item("MRPID") & "|" & Val(arrParamString(30)) & "','')> " & IIf(IsDBNull(dtTemp.Rows(i).Item("ActualCost")), "-", Format(dActualCost, "##,##0.00;(##,###.00)")) & "</a>&nbsp;&nbsp;</td>")
                        Else
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight BorderTop questext2'> " & IIf(IsDBNull(dtTemp.Rows(i).Item("ActualCost")), "-", Format(dActualCost, "##,##0.00;(##,###.00)")) & "&nbsp;&nbsp;</td>")
                        End If


                        ' ItemValue Vs Actual
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' " & IIf(dPL < 0, "style='color:red;'", "") & " class='BorderRightSilver BorderTop questext2'>" & Format(IIf(dPL < 0, dPL * -1, dPL), "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")

                        ' ItemValue Vs MRP
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' " & IIf(dItemVsMRP < 0, "style='color:red;'", "") & " class='BorderRightSilver BorderTop questext2'>" & Format(IIf(dItemVsMRP < 0, dItemVsMRP * -1, dItemVsMRP), "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")

                        ' MRP Vs Actual
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' " & IIf(dMRPVsActual < 0, "style='color:red;'", "") & " class='BorderRightSilver BorderTop questext2'>" & Format(IIf(dMRPVsActual < 0, dMRPVsActual * -1, dMRPVsActual), "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        ' -------------------------------------------------------------------------

                        sPOID = Trim(dtTemp.Rows(i).Item("POID"))

                        i += 1
                        intT3Count += 1
                    Loop    ' Detail Loop
                    ' ---- Print Group 2 Footer - Totals --------------------------------------
                    If Trim(strGroupName3) <> "" And intT3Count > 1 Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 2, "", "class='yellow'") & ">")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td  align='center' valign='top' class='BorderRight BorderTop " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' align='center' valign='top' class=' BorderTop " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' align='left' valign='top' class='BorderRight BorderTop " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>Sub Total</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='top' class='BorderRight BorderTop " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='top' class='BorderRight BorderTop " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight BorderTop " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>" & Format(dPOValueGrp3, "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight BorderTop " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>" & Format(dMRPCostGrp3, "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight BorderTop " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>" & Format(dActualCostGrp3, "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' " & IIf(dPLGrp3 < 0, "style='color:red;'", "") & " class='BorderRightSilver BorderTop " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>" & Format(IIf(dPLGrp3 < 0, dPLGrp3 * -1, dPLGrp3), "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' " & IIf(dItemVsMRP_Grp3 < 0, "style='color:red;'", "") & " class='BorderRightSilver BorderTop " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>" & Format(IIf(dItemVsMRP_Grp3 < 0, dItemVsMRP_Grp3 * -1, dItemVsMRP_Grp3), "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' " & IIf(dMRPVsActual_Grp3 < 0, "style='color:red;'", "") & " class='BorderRightSilver BorderTop " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>" & Format(IIf(dMRPVsActual_Grp3 < 0, dMRPVsActual_Grp3 * -1, dMRPVsActual_Grp3), "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                    End If
                    intT2Count += 1
                End While   ' Group 3 Loop
                ' ---- Print Group 2 Footer - Totals --------------------------------------
                If Trim(strGroupName2) <> "" And intT2Count > 1 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "", "class='yellow'") & ">")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td  align='center' valign='top' class='BorderRight BorderTop questext2 Bold'>&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' align='center' valign='top' class=' BorderTop questext2 Bold'>&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' align='left' valign='top' class='BorderRight BorderTop questext2 Bold'>Total</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='top' class='BorderRight BorderTop questext2 Bold'>&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='top' class='BorderRight BorderTop questext2 Bold'>&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight BorderTop questext2 Bold'>" & Format(dPOValueGrp2, "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight BorderTop questext2 Bold'>" & Format(dMRPCostGrp2, "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight BorderTop questext2 Bold'>" & Format(dActualCostGrp2, "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' " & IIf(dPLGrp2 < 0, "style='color:red;'", "") & " class='BorderRightSilver BorderTop questext2 Bold'>" & Format(IIf(dPLGrp2 < 0, dPLGrp2 * -1, dPLGrp2), "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' " & IIf(dItemVsMRP_Grp2 < 0, "style='color:red;'", "") & " class='BorderRightSilver BorderTop " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>" & Format(IIf(dItemVsMRP_Grp2 < 0, dItemVsMRP_Grp2 * -1, dItemVsMRP_Grp2), "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' " & IIf(dMRPVsActual_Grp2 < 0, "style='color:red;'", "") & " class='BorderRightSilver BorderTop " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>" & Format(IIf(dMRPVsActual_Grp2 < 0, dMRPVsActual_Grp2 * -1, dMRPVsActual_Grp2), "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                End If
                intT1Count += 1
            Loop    ' Group Loop
            ' ---- Print Group 1 Footer - Totals --------------------------------------
            If Trim(strGroupName1) <> "" And intT1Count > 1 Then
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='top' class='BorderRight BorderTop questext2 Bold'>&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='top' class=' BorderTop questions Bold'>&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' align='left' valign='top' class='BorderRight BorderTop questext2 Bold'>Total</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='top' class='BorderRight BorderTop questext2 Bold'>&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='top' class='BorderRight BorderTop questext2 Bold'>&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight BorderTop questext2 Bold'>" & Format(dPOValueGrp1, "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight BorderTop questext2 Bold'>" & Format(dMRPCostGrp1, "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight BorderTop questext2 Bold'>" & Format(dActualCostGrp1, "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' " & IIf(dPLGrp1 < 0, "style='color:red;'", "") & " class='BorderRightSilver BorderTop questext2 Bold'>" & Format(IIf(dPLGrp1 < 0, dPLGrp1 * -1, dPLGrp1), "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' " & IIf(dItemVsMRP_Grp1 < 0, "style='color:red;'", "") & " class='BorderRightSilver BorderTop " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>" & Format(IIf(dItemVsMRP_Grp1 < 0, dItemVsMRP_Grp1 * -1, dItemVsMRP_Grp1), "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' " & IIf(dMRPVsActual_Grp1 < 0, "style='color:red;'", "") & " class='BorderRightSilver BorderTop " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>" & Format(IIf(dMRPVsActual_Grp1 < 0, dMRPVsActual_Grp1 * -1, dMRPVsActual_Grp1), "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            End If
        End While   ' Group Loop

        ' ---- Print Summary - Grand Totals ---------------------------------------

        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='top' class='BorderRight BorderTop questext2 Bold'>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='4' align='left' valign='top' class='BorderRight BorderTop questext2 Bold'>Grand Total</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='top' class='BorderRight BorderTop questext2 Bold'>&nbsp;&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='top' class='BorderRightSilver BorderTop questext2 Bold'>&nbsp;&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRightSilver BorderTop questext2 Bold'>" & Format(GdPOValue, "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRightSilver BorderTop questext2 Bold'>" & Format(GdMRPCost, "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRightSilver BorderTop questext2 Bold'>" & Format(GdActualCost, "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' " & IIf(GdPL < 0, "style='color:red;'", "") & "class='BorderRightSilver BorderTop questext2 Bold'>" & Format(IIf(GdPL < 0, GdPL * -1, GdPL), "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' " & IIf(GdItemVsMRP < 0, "style='color:red;'", "") & "class='BorderRightSilver BorderTop questext2 Bold'>" & Format(IIf(GdItemVsMRP < 0, GdItemVsMRP * -1, GdItemVsMRP), "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' " & IIf(GdMRPVsActual < 0, "style='color:red;'", "") & "class='BorderRightSilver BorderTop questext2 Bold'>" & Format(IIf(GdMRPVsActual < 0, GdMRPVsActual * -1, GdMRPVsActual), "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

        ' Bottom Border
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='BorderTopSilver'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='13' class='BorderTopSilver'>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</table><br /><br /><br />")
        ' -------------------------------------------------------------------------

    End Sub
    Public Sub FormatReportColumn(ByVal intMode As Integer)
        Dim strColumnHeading, strValueType As String

        strColumnHeading = ""
        If Trim(strXCaption(0)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(2))

        ' ----- Value in US$ / Rs. ---------------------------------------------
        If Val(arrParamString(30)) = 0 Then
            strValueType = Trim(MISReportFx.CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name))
        Else
            strValueType = Trim(MISReportFx.CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name))
        End If

        intColumnCount = 11
        MISReportFx.PutValue(intMode, "<table id='tblHeader1' class='tblHeader1' cellspacing='0' cellpadding='2' border='0' width='100%'>")
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td width='2%' rowspan='2' align=center valign=middle class='Header silver BorderLeftSilver BorderTopSilver BorderRightSilver questext2 Bold'>Sr.</td>")
        MISReportFx.PutValue(intMode, "<td colspan='4' rowspan='2' width='25%' align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>")
        MISReportFx.PutValue(intMode, "" & strColumnHeading & "</td>")

        MISReportFx.PutValue(intMode, "<td align=center rowspan='2' valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>PO No.</td>")
        MISReportFx.PutValue(intMode, "<td align=center rowspan='2' valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Item</td>")
        MISReportFx.PutValue(intMode, "<td align=center colspan='6' valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Value in " & strValueType & "</td>")
        MISReportFx.PutValue(intMode, "</tr>")
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Item Value</td>")
        MISReportFx.PutValue(intMode, "<td align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>MRP Cost</td>")
        MISReportFx.PutValue(intMode, "<td align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Actual Cost</td>")
        MISReportFx.PutValue(intMode, "<td align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Item vs Actual</td>")
        MISReportFx.PutValue(intMode, "<td align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>Item vs MRP</td>")
        MISReportFx.PutValue(intMode, "<td align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>MRP vs Actual</td>")
        MISReportFx.PutValue(intMode, "</tr>")
    End Sub
#End Region

#Region " Build Query "
    Public Function GenerateMRPProfitabilityQuery() As String
        Dim strView, strDateField, strWhere, strQry, strValue, strJoinPOAmt, strPOCur, strJoinVPOAmt, strVPOCur, strJoinMRPAmt, strMRPCur As String

        strDateField = "" : strWhere = ""

        ' -- Build View ----------------------------------------------------
        strView = " Select " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, "
        ' ------------------------------------------------------------------
        strValue = ""
        For i = 0 To 2
            If Trim(strXValueIDs(i)) <> "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & Trim(strXValueIDs(i))
            If Trim(strXValue(i)) <> "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & Trim(strXValue(i))
        Next


        ' -- Currency Conversion -----------------------------------------------
        strPOCur = IIf(Val(arrParamString(30)) = 0, "ISNULL(gdPOCurr.ConvINR,1)", "ISNULL(gdPOCurr.ConvUS,1)")
        strVPOCur = IIf(Val(arrParamString(30)) = 0, "ISNULL(gdVPOCurr.ConvINR,1)", "ISNULL(gdVPOCurr.ConvUS,1)")
        strMRPCur = IIf(Val(arrParamString(30)) = 0, "ISNULL(gdMRPCurr.ConvINR,1)", "ISNULL(gdMRPCurr.ConvUS,1)")

        ' PO Value
        strJoinPOAmt = " Left Join GenCurrecyMst gdPOCurr on gdPOCurr.GenRowID = ISNULL(POHdr.CurrencyID,'') " & _
            " 	And gdPOCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
            " 			Where gdCurr1.GenRowID = gdPOCurr.GenRowID " & _
            "               And " & IIf(Val(arrParamString(30)) = 0, "gdPOCurr.ConvINR", "gdPOCurr.ConvUS") & " > 0 " & _
            "               And gdCurr1.ConvDate <= POHdr.ReciptDate " & _
            "           Order by ConvDate Desc) "

        ' VPO Value
        strJoinVPOAmt = " Left Join GenCurrecyMst gdVPOCurr on gdVPOCurr.GenRowID =  (Case ISNULL(MAV.CurrencyID,'') When '' Then (Select LCurrencyID From CompanyMaster) " & _
            "                           Else ISNULL(MAV.CurrencyID,'') End) " & _
            " 	And gdVPOCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
            " 			Where gdCurr1.GenRowID = gdVPOCurr.GenRowID " & _
            "               And " & IIf(Val(arrParamString(30)) = 0, "gdVPOCurr.ConvINR", "gdVPOCurr.ConvUS") & " > 0 " & _
            "               And gdCurr1.ConvDate <= MAV.VPODate " & _
            "           Order by ConvDate Desc) "

        ' MRP Value
        strJoinMRPAmt = " Left Join GenCurrecyMst gdMRPCurr on gdMRPCurr.GenRowID = (Select LCurrencyID From CompanyMaster) " & _
            " 	And gdMRPCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
            " 			Where gdCurr1.GenRowID = gdMRPCurr.GenRowID " & _
            "               And " & IIf(Val(arrParamString(30)) = 0, "gdMRPCurr.ConvINR", "gdMRPCurr.ConvUS") & " > 0 " & _
            "               And gdCurr1.ConvDate <= POMRPHdr.recAddDt " & _
            "           Order by ConvDate Desc) "
        ' =================== Build Main Queries ==================================================================
        'Old Actual Cost Column Query Change By Deepak(14July2015)
        '" ActualCost = (Select  SUM(ISNULL(ComponentValue,0) * " & strVPOCur & " + ISNULL(Dtl.TAmount,0) * " & strVPOCur & ")" & _
        '"           From VPOMRPRef MRPRef" & _
        '"           Left Join VPOItemDtl Dtl On Dtl.pRowID = MRPRef.VPOItemDtlID " & _
        '"           Left Join VPOHdr On VPOHdr.pRowID = ISNULL(Dtl.VPOHdrID,MRPRef.VPOHdrID) " & _
        '            strJoinVPOAmt & _
        '"           Where MRPRef.MRPCostSheetID in (Select pRowID " & _
        '"                                           From POMRPCOSTSheet CS" & _
        '"                                           Where CS.POMRPHdrID = POMRPHdr.pRowID))" & _
        ' -- [Select Query - MRP Profitability] --------------------------------
        strQry = strView & " POHdr.pRowID As POID, POItemHdr.ItemSet, POItemHdr.CustomerItemRef,POItemHdr.CustomerItemRef2, " & _
            " POHdr.BuyerPONo + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS BuyerPONo, POHdr.IIPONo, " & _
            " POItemHdr.pRowID As POItemHdrID, POItemDtl.pRowID As POItemDtlID, " & _
            " ISNULL(im.ItemDescr,'') As ItemDescr, POMRPHdr.pRowID As MRPID, " & _
            " ISNULL(im.ItemNo,'') As ItemNo, ISNULL(im.ItemBriefDescr,'') As ItemBriefDescr, ISNULL(gdColor.MainDescr,'') As ColorDescr, " & _
            " MRPCost = ( POMRPHdr.Cost1 + POMRPHdr.Cost2 + ISNULL(POMRPHdr.Cost8,0) + ISNULL(POMRPHdr.Cost9,0) ) * " & strMRPCur & ", POItemHdr.Price As ItemPrice, POItemHdr.Qty, ItemValue = (POItemHdr.Price * POItemHdr.Qty) * " & strPOCur & ",  " & _
            " POMRPHdr.ProfitabilityConvRate,  " & _
            " ActualCost = Isnull((Select Sum((Isnull(MAV.Value,0)  + Isnull(MAV.MaterialCost,0)) * " & strVPOCur & ") From MRP_ActualValue MAV " & _
                         strJoinVPOAmt & _
            " Where MAV.pRowID = POMRPHdr.pRowID),0)" & _
            " From POMRPHdr " & _
            " Inner Join POItemDtl On POItemDtl.pRowID = POMRPHdr.POItemDtlID  " & _
            " Left Join ItemMst im On im.pRowID = POItemDtl.ItemID " & _
            " Inner Join POItemHdr On POItemHdr.pRowID = POItemDtl.POItemHdrID  " & _
            " Inner Join POHdr On POHdr.pRowID = POItemHdr.POID  " & _
            " Left Join GenMst gdColor on gdColor.pGenRowID = POItemHdr.ColorID " & _
            " " & strJoinON & " " & strJoinPOAmt & " " & strJoinMRPAmt & " " & _
            " Where 1=1 And POMRPHdr.recEnable = 1 " & strWhere & " " & strAddOnWhere & _
            " /*And POMRPHdr.pRowID = (Select Max(m.pRowID) From POMRPHdr m Where m.POItemDtlID = POMRPHdr.POItemDtlID)*/"

        'If (Trim(arrParamString(47)) <> "") Then ' Select By BuyerPO NUmber Added by Vivek Singh 02 Jan 2016
        '    strQry &= " and  POHdr.buyerPoNo like '%" & Trim(arrParamString(47)) & "%' "
        'End If

        ' -- Quick Search --------------------------------------------------
        If Trim(arrParamString(47)) <> "" Then
            strQry &= " And (POHdr.BuyerPONo like '%" & Replace(Trim(Trim(arrParamString(47))), "'", "''") & "%' " & _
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

        ' Period
        If (Val(arrParamString(24)) = 1) Then
            strQry &= " And POMRPHdr.recAddDt >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                " And DateAdd(d, -1, POMRPHdr.recAddDt) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
        ElseIf (Val(arrParamString(24)) = 2) Then
            strQry &= " And POHdr.ReciptDate >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                           " And DateAdd(d, -1, POHdr.ReciptDate) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
        End If

        ' Item ID
        'If (Trim(arrParamString(60)) <> "") Then strQry &= " And POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
        '        " Where POItemDtl.POItemHdrID = POItemHdr.pRowID And POItemDtl.ItemID = '" & Trim(arrParamString(60)) & "') "

        ' Order Type (Initial, Repeat, Promotional)
        If Val(arrParamString(25)) > 0 Then strQry &= " And POHdr.OrderType = " & (Val(arrParamString(25)) - 1) & " "

        ' -- Order Status ----------------------------------------
        Select Case Val(arrParamString(26))
            Case 0                  ' 0 - Open or On Hold
                strQry &= " And Convert(int,POHdr.Status) in (0,20,70) And Convert(int,POItemHdr.Status) in (0,20)  "
            Case 11                  ' 11 - Open Only
                strQry &= " And Convert(int,POHdr.Status) in (0,70) And Convert(int,POItemHdr.Status) in (0)  "
            Case 20                 ' 20 - Hold
                strQry &= " And ( ( Convert(int,POHdr.Status) in (20) And ISNULL(POItemHdr.Status,0) in (0,20) ) Or ( Convert(int,POHdr.Status) in (0,20,70) And ISNULL(POItemHdr.Status,0) = 20) ) "
            Case 10                 ' 10 - Pending to Approve
                If MISReportFx.IsPOApprovalEnabled Then strQry &= " And ( Convert(int,POHdr.Status) in (0) And ISNULL(POItemHdr.Status,0) in (0,20) ) "
            Case 70                 ' 70 - Approved
                If MISReportFx.IsPOApprovalEnabled Then strQry &= " And ( Convert(int,POHdr.Status) in (70) And ISNULL(POItemHdr.Status,0) in (0,20) ) "

            Case 50                  ' 50 - Cancelled
                strQry &= " And ((POHdr.Status = '50' And ISNULL(POItemHdr.Status,0) <> 65) Or ISNULL(POItemHdr.Status,0) = 50) "
            Case 65                  ' 65 - Closed
                strQry &= " And ( (POHdr.Status = '65' And ISNULL(POItemHdr.Status,0) <> 50) Or ISNULL(POItemHdr.Status,0) = 65) "
            Case 95                  ' 95 - Open POos
                strQry &= " And Convert(int,POHdr.Status) in (0) "
            Case 96                  ' 96 - Not Cancelled
                strQry &= " And Convert(int,POHdr.Status) not in (50) AND ISNULL(POItemHdr.Status,0) not in (50) "

            Case Else       ' ALL
                ' DO Nothing
        End Select
        '-- End - Order Status ----------------------------------

        Select Case Val(arrParamString(27))
            Case 0                  ' 0 - Open or On Hold
                strQry &= " And Convert(int,POMRPHdr.Status) in (0,20,70,75) "

            Case 20                 ' 20 - Hold
                strQry &= " And Convert(int,POMRPHdr.Status) = 20 "

            Case 70                 ' 70 - Approved
                strQry &= " And Convert(int,POMRPHdr.Status) in (70) "

            Case 75                 ' 75 - Verified
                strQry &= " And Convert(int,POMRPHdr.Status) in (75) "

            Case 65                  ' 65 - Closed
                strQry &= " And Convert(int,POMRPHdr.Status) = 65 "

            Case Else       ' ALL
                ' DO Nothing
        End Select
        '-- End - Order Status ----------------------------------

        strQry &= " Order By GroupName1, GroupName2, GroupName3, POID, POItemHdrID, POItemDtlID "
        ' ------------------------------------------------------------------
        ' =========================================================================================================
        Return strQry
    End Function

    Private Function GetAdditionalCriteria() As String
        Dim strSelQry As String = ""

        ' == Advance Search ============================================================================
       
        ' -- Selection Criteria --------------------------------------------

        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CustomerID", arrParamString(81))              ' Customer
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.VendorID", arrParamString(82))                ' Vendor
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.BuyerID", arrParamString(83))                 ' Buyer
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.DeptID", arrParamString(84))                  ' Department
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MerchID", arrParamString(86))                 ' MR (Vendor Contact)
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.TeamID", arrParamString(92))                  ' Team
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MRTeam", arrParamString(93))                  ' MRTeam
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.SeasonID", arrParamString(94))                ' Season
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CurrencyID", arrParamString(95))              ' Currency
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.PriceTermID", arrParamString(96))             ' Price Term
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("im.ProdID", Trim(arrParamString(91)))               ' Product
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.PaymentID", Trim(arrParamString(97)))         ' Payment Term
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.ShipmentDateTerm", Trim(arrParamString(98)))  ' Shipment Term
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("im.TnAID", Trim(arrParamString(101)))               ' Production Route
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("im.ComposID", Trim(arrParamString(102)))            ' Composition
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("im.QCatgID", Trim(arrParamString(103)))             ' Quota Category
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.ShipmentPort", Trim(arrParamString(104)))     ' Post of Loading
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.DischargePort", Trim(arrParamString(105)))    ' Port of Discharge
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("im.SizeGroupID", Trim(arrParamString(106)))         ' Size Group
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.ProjectName", Trim(arrParamString(107)))      ' ProjectName

        ' Customer Country
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(85)), "POHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.CustomerID And aAddr.AddrType = '01'  ##WHERE## )")

        ' Vendor Country
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(87)), "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE## )")

        ' Vendor Zone
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.ZoneID", Trim(arrParamString(88)), "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE## )")

        ' Product Category
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.chrVal1", Trim(arrParamString(89)), "im.ProdID in (Select gdProd.pGenRowID From GenMst gdProd " & _
            " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
            " Where gdProd.pGenRowID = im.ProdID ##WHERE## )")

        ' Product Sub-Category
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdProd.chrVal3", Trim(arrParamString(90)), "im.ProdID in (Select gdProd.pGenRowID From GenMst gdProd " & _
            " Where gdProd.pGenRowID = im.ProdID ##WHERE## )")

        ' Base Material Category      
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("mm.CategoryID", Trim(arrParamString(99)), "im.pRowID in (Select mat.ItemID From vwItemMstMaterials mat " & _
            " Inner Join MaterialMst mm On mm.pRowID = mat.MaterialID " & _
            " Where mat.ItemID = im.pRowID ##WHERE## )")

        ' Base Material    
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("mat.MaterialID", Trim(arrParamString(100)), "im.pRowID in (Select mat.ItemID From vwItemMstMaterials mat " & _
            " Where mat.ItemID = im.pRowID ##WHERE## )")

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

        ' -- Make Row Data String ------------------------------------------
        strRowDataString = ""
        If Val(strXValueIdx(0)) > 0 Then strRowDataString &= "__" & strXValueIdx(0) & "__"
        If Val(strXValueIdx(1)) > 0 Then strRowDataString &= "__" & strXValueIdx(1) & "__"
        If Val(strXValueIdx(2)) > 0 Then strRowDataString &= "__" & strXValueIdx(2) & "__"
        ' ------------------------------------------------------------------

        Return strSRJoinON
    End Function
    Private Function BuildSelectionCriteriaMIS() As String
        Dim strSelCriteria As String

        strSelCriteria = MISReportFx.SelectionCriteriaFullText
        If Trim(MISReportFx.URepID) <> "" And Trim(MISReportFx.ReportFooter) <> "" Then
            strSelCriteria = MISReportFx.ReportFooter
        End If

        ' --- Handling Special Criteria, if any ------------------------
        If Trim(MISReportFx.URepID) = "" AndAlso Trim(arrParamString(24)) <> "0" Then
            strSelCriteria &= IIf(Trim(strSelCriteria) <> "", "<br />", "") _
                & "&nbsp; for the" & MISReportFx.CommonFxn.DateCheck.GetDateRange(arrParamString(2), arrParamString(3), MISReportFx.DateFormat, True)
        End If
        ' --------------------------------------------------------------
        If InStr("--6--8--10--", "-" & Format(Val(MISReportFx.OpenMode), "0") & "-") < 1 Then
            strSelCriteria = "<p class='question'>" & strSelCriteria & "</p>"
        End If

        Return strSelCriteria
    End Function
#End Region

#Region "MRP Actual Cost"
    Private Sub GenerateActualCostReport(ByVal intMode As Integer)
        Dim i As Integer
        Dim sLastRow, strAnchor As String
        Dim blnRecord As Boolean
        Dim iTotal, iGrandTotal, iMatCostTotal, iValueTotal As Decimal
        iGrandTotal = 0 : iTotal = 0 : sLastRow = "" : i = 0 : iMatCostTotal = 0 : iValueTotal = 0
        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<table width='100%'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='" & intColumnCount & "' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------
        FormatReportColumn_Cost(intMode)

        While i < dtTemp.Rows.Count
            If sLastRow <> Trim(dtTemp.Rows(i).Item("MRPID")) Then
                blnRecord = True : iTotal = 0
                If i > 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='Right' valign='top' class='BorderLeftSilver BorderRight BorderTop questext2'>&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='10' width='4%' align='left' valign='top' class='BorderTop questext2'><b>Sub Total</b></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRightSilver BorderTop questext2'>" & Format(iTotal, "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                End If
            End If
            iGrandTotal = iGrandTotal + Val(dtTemp.Rows(i).Item("VPOCost"))
            iMatCostTotal = iMatCostTotal + Val(dtTemp.Rows(i).Item("MaterialCost"))
            iTotal = iTotal + Val(dtTemp.Rows(i).Item("VPOCost"))
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            strAnchor = "<a class='questions' href=javascript:CallForm(" & "'BPO','" & dtTemp.Rows(i).Item("POID") & "') >"
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='Right' valign='top' class='BorderLeftSilver BorderRight BorderTop questext2'>" & Format(i + 1, "0") & "&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='1' width='5%' align='left' valign='top' class='BorderRight BorderTop questext2'>" & IIf(blnRecord, strAnchor & Trim(dtTemp.Rows(i).Item("IIPONO")) & "</a>", "&nbsp;&nbsp;") & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='1' width='5%' align='left' valign='top' class='BorderRight BorderTop questext2'>" & IIf(blnRecord, strAnchor & Trim(dtTemp.Rows(i).Item("BuyerPONo")) & "</a>", "&nbsp;&nbsp;") & "</td>")
            strAnchor = "<a class='questions' href=javascript:CallForm(" & "'POI','" & dtTemp.Rows(i).Item("PoItemHdrID") & "','" & dtTemp.Rows(i).Item("POID") & "') >"
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='1' width='5%' align='left' valign='top' class='BorderRight BorderTop questext2'>" & IIf(blnRecord, strAnchor & Trim(dtTemp.Rows(i).Item("ItemDescr")) & "</a>", "&nbsp;&nbsp;") & "</td>")
            strAnchor = "<a class='questions' href=javascript:CallForm(" & "'MRP','" & dtTemp.Rows(i).Item("MRPID") & "','" & dtTemp.Rows(i).Item("POItemDtlID") & "','','','') >"
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='1' width='5%' align='left' valign='top' class='BorderRight BorderTop questext2'>" & strAnchor & IIf(blnRecord, Trim(dtTemp.Rows(i).Item("MRPID")), "&nbsp;&nbsp;") & "</a>&nbsp;</td>")
            If dtTemp.Rows(i).Item("VPOTypeID") = "01" Then
                strAnchor = "<a class='questions' href=javascript:CallForm(" & "'VPO','" & dtTemp.Rows(i).Item("_OrderpRowID") & "','302041000','01','32',2) >"
            ElseIf dtTemp.Rows(i).Item("VPOTypeID") = "11" Then
                strAnchor = "<a class='questions' href=javascript:CallForm(" & "'VPO','" & dtTemp.Rows(i).Item("_OrderpRowID") & "','302044000','11','34',2) >"
            ElseIf dtTemp.Rows(i).Item("VPOTypeID") = "31" Then
                strAnchor = "<a class='questions' href=javascript:CallForm(" & "'VPO','" & dtTemp.Rows(i).Item("_OrderpRowID") & "','302046000','31','36',2) >"
            ElseIf dtTemp.Rows(i).Item("VPOTypeID") = "36" Then
                strAnchor = "<a class='questions' href=javascript:CallForm(" & "'VPO','" & dtTemp.Rows(i).Item("_OrderpRowID") & "','302048000','36','38',2) >"
            ElseIf dtTemp.Rows(i).Item("VPOTypeID") = "40" Then
                strAnchor = "<a class='questions' href=javascript:jsCallMasterForm(" & "'GeneralInvoiceEntry','301035000',1,'" & dtTemp.Rows(i).Item("_OrderpRowID") & "') >"
            Else
                strAnchor = "<a class='questions' href=javascript:jsCallMasterForm(" & "'PO_MATAllocation','302051000',2,'" & dtTemp.Rows(i).Item("_OrderpRowID") & "') >"
            End If

            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' nowrap valign='top' class='BorderRight BorderTop questext2'>&nbsp;" & strAnchor & Trim(dtTemp.Rows(i).Item("VPOType")) & "</a>&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight BorderTop questext2'>&nbsp;" & strAnchor & Trim(dtTemp.Rows(i).Item("IIVPONO")) & "</a>&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight BorderTop questext2'>&nbsp;" & strAnchor & Trim(dtTemp.Rows(i).Item("VPODate")) & "</a>&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight BorderTop questext2'>&nbsp;" & strAnchor & Trim(dtTemp.Rows(i).Item("CompanyDS")) & "</a>&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight BorderTop questext2'>&nbsp;" & strAnchor & Trim(dtTemp.Rows(i).Item("VendorDS")) & "</a>&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight BorderTop questext2'>&nbsp;" & strAnchor & Trim(dtTemp.Rows(i).Item("VPOStatus")) & "</a>&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight BorderTop questext2'>" & strAnchor & Format(dtTemp.Rows(i).Item("VPOCost"), "##,##0.00;(##,###.00)") & "</a>&nbsp;&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight BorderTop questext2'>" & Format(dtTemp.Rows(i).Item("MaterialCost"), "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRightSilver BorderTop questext2'>" & Format(dtTemp.Rows(i).Item("VPOCost") + dtTemp.Rows(i).Item("MaterialCost"), "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            sLastRow = Trim(dtTemp.Rows(i).Item("MRPID"))
            blnRecord = False
            i = i + 1
        End While

        ' ---- Print Summary - Grand Totals ---------------------------------------

        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='top' class='BorderRight BorderTopSilver questext2 Bold'>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='10' align='left' valign='top' class='BorderRight BorderTopSilver questext2 Bold'>Grand Total</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' " & IIf(iGrandTotal < 0, "style='color:red;'", "") & "class='BorderRightSilver BorderTopSilver questext2 Bold'>" & Format(IIf(iGrandTotal < 0, iGrandTotal * -1, iGrandTotal), "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' " & IIf(iMatCostTotal < 0, "style='color:red;'", "") & "class='BorderRightSilver BorderTopSilver questext2 Bold'>" & Format(IIf(iMatCostTotal < 0, iMatCostTotal * -1, iMatCostTotal), "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' " & IIf(iGrandTotal + iMatCostTotal < 0, "style='color:red;'", "") & "class='BorderRightSilver BorderTopSilver questext2 Bold'>" & Format(IIf(iGrandTotal + iMatCostTotal < 0, (iGrandTotal + iMatCostTotal) * -1, iGrandTotal + iMatCostTotal), "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

        ' Bottom Border
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='BorderTopSilver'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='14' class='BorderTopSilver'>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</table><br /><br /><br />")
    End Sub
    Public Function GetActualCostDetailQuery(ByVal sPOMRPHdrID As String)
        Dim strVPOCur, strJoinVPOAmt, strWhere, strQry As String
        strVPOCur = IIf(Val(arrParamString(2)) = 0, "ISNULL(gdVPOCurr.ConvINR,1)", "ISNULL(gdVPOCurr.ConvUS,1)")
        strJoinVPOAmt = " Left Join GenCurrecyMst gdVPOCurr on gdVPOCurr.GenRowID =  (Case ISNULL(MAV.CurrencyID,'') When '' Then (Select LCurrencyID From CompanyMaster) " & _
          "                           Else ISNULL(MAV.CurrencyID,'') End) " & _
          " 	And gdVPOCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
          " 			Where gdCurr1.GenRowID = gdVPOCurr.GenRowID " & _
          "               And " & IIf(Val(arrParamString(2)) = 0, "gdVPOCurr.ConvINR", "gdVPOCurr.ConvUS") & " > 0 " & _
          "               And gdCurr1.ConvDate <= MAV.VPODate " & _
          "           Order by ConvDate Desc) "
        strQry = "Select "
        strQry &= "(Case When VPOTypeID='31' Then 'JobWork Order' When VPOTypeID='11' Then 'Process Order' When VPOTypeID='01' Then 'Supplier Order' Else 'Internal Work Order' End) As VPOType,"
        strQry &= "VPO.VPOTypeID,VPO.IIVPONO,VPO.CompanyID,VPO.VendorID,VPO.DelvDate,VPO.DelvPlace,VPO.Status,Isnull(Co.DisplayName,'') As CompanyDS,"
        strQry &= "(Case When VPOTypeID='36' Then Isnull(PU.MainDescr,'') Else Isnull(Ven.DisplayName,'') End) As VendorDS,"
        strQry &= "Isnull(DPlace.MainDescr,'') As DPlace,ISNULL(Curr.Abbrv,'') As CurrencyDS,"
        strQry &= "(Case When VPO.Status='70' Then 'Approved' When VPO.Status='65' Then 'Closed' When VPO.Status='18' Then 'Hold' When VPO.Status='20' Then 'Ready' Else 'In Process' End) AS VPOStatus,"
        strQry &= "MAV.ValueType,MAV.VPODate,(Isnull(MAV.Value,0) * " & strVPOCur & ") As VPOCost,MAV.pRowID AS MRPID, "
        strQry &= "MRP.POItemDtlID,POItemDtl.ItemID,Isnull(POHdr.BuyerPONo,'') As BuyerPONo,Isnull(POHdr.IIPONO,'') AS IIPONO,"
        strQry &= "PoItemHdr.POID,PoItemHdr.pRowID As PoItemHdrID,Isnull(Itm.ItemDescr,'')  As ItemDescr,MAV._OrderpRowID, MAV.MaterialCost "
        strQry &= "From MRP_ActualValue MAV "
        strQry &= "Inner Join VPOHdr VPO on VPO.pRowID=MAV._OrderpRowID "
        strQry &= "Left JOIN GenMst PU On PU.pGenRowID = VPO.VendorID And PU.GenID='445' And numVal3=1 "
        strQry &= "Left JOIN AssoHeader Ven On Ven.pRowID = VPO.VendorID "
        strQry &= "Left JOIN AssoHeader Co On Co.pRowID = VPO.CompanyID "
        strQry &= "Left Join GenMst DPlace On DPlace.pGenRowID = VPo.DelvPlace And DPlace.GenID='445' "
        strQry &= "Left Join GenMst Curr on Curr.pGenRowID = VPO.CurrencyID "
        strQry &= "Inner Join POMRPHdr MRP on MRP.pRowID=MAV.pRowID "
        strQry &= "Inner Join POItemDtl  on POItemDtl.pRowID=MRP.POItemDtlID "
        strQry &= "Inner Join PoItemHdr  on PoItemHdr.pRowID=POItemDtl.PoItemHdrID "
        strQry &= "Inner Join POHdr  on POHdr.pRowID=PoItemHdr.POID "
        strQry &= "Left Join ItemMst Itm on Itm.pRowID=POItemDtl.ItemID "
        strQry &= strJoinVPOAmt
        strQry &= "Where 1=1 And Isnull(MAV.Value,0)>0 And MAV.pRowID='" & sPOMRPHdrID & "' "
        strQry &= " And MAV.ValueType Not In ('IMC','GeneralInvoice') "

        strQry &= "     UNION   "

        strQry &= " Select 'Initial Matrial Cost' As VPOType, '' As VPOTypeID, '' As IIVPONO, '' As CompanyID, '' As VendorID, MAV.VPODate As DelvDate, '' As DelvPlace, '' As Status, "
        strQry &= " '' As CompanyDS,''As VendorDS, '' As DPlace, '' As CurrencyDS, '' As VPOStatus, MAV.ValueType, MAV.VPODate As VPODate, (Isnull(MAV.Value,0) * " & strVPOCur & ") As VPOCost, "
        strQry &= " MAV.pRowID AS MRPID, MRP.POItemDtlID, POItemDtl.ItemID, Isnull(POHdr.BuyerPONo,'') As BuyerPONo, Isnull(POHdr.IIPONO,'') AS IIPONO, "
        strQry &= " PoItemHdr.POID, PoItemHdr.pRowID As PoItemHdrID, Isnull(Itm.ItemDescr,'')  As ItemDescr, MAV._OrderpRowID,0 As MaterialCost "
        strQry &= " From MRP_ActualValue MAV "
        strQry &= " Inner Join POMRPHdr MRP on MRP.pRowID=MAV.pRowID "
        strQry &= " Inner Join POItemDtl On POItemDtl.pRowID=MRP.POItemDtlID "
        strQry &= " Inner Join PoItemHdr On PoItemHdr.pRowID=POItemDtl.PoItemHdrID "
        strQry &= " Inner Join POHdr On POHdr.pRowID=PoItemHdr.POID "
        strQry &= " Left Join ItemMst Itm on Itm.pRowID=POItemDtl.ItemID "
        strQry &= strJoinVPOAmt
        strQry &= " Where 1=1 And Isnull(MAV.Value,0)>0 And MAV.pRowID='" & sPOMRPHdrID & "' And MAV.ValueType = 'IMC'"

        strQry &= "     UNION   "

        strQry &= " Select 'General Invoice' As VPOType, '40' As VPOTypeID, ISNULL(InvHdr.InvoiceDescription,'') As IIVPONO, InvHdr.CompanyID As CompanyID, '' As VendorID, MAV.VPODate As DelvDate, '' As DelvPlace, '' As Status, "
        strQry &= " Isnull(Co.DisplayName,'') As CompanyDS,''As VendorDS, '' As DPlace, '' As CurrencyDS, "
        strQry &= "(Case When InvHdr.Status='70' Then 'Approved' When InvHdr.Status='65' Then 'Closed' When InvHdr.Status='20' Then 'Hold' Else 'Open' End) AS VPOStatus, "
        strQry &= " MAV.ValueType, MAV.VPODate As VPODate, (Isnull(MAV.Value,0) * " & strVPOCur & ") As VPOCost, "
        strQry &= " MAV.pRowID AS MRPID, POItemDtl.pRowID As POItemDtlID, POItemDtl.ItemID, Isnull(POHdr.BuyerPONo,'') As BuyerPONo, Isnull(POHdr.IIPONO,'') AS IIPONO, "
        strQry &= " PoItemHdr.POID, PoItemHdr.pRowID As PoItemHdrID, Isnull(Itm.ItemDescr,'')  As ItemDescr, InvHdr.prowID As _OrderpRowID,0 As MaterialCost "
        strQry &= " From MRP_ActualValue MAV "
        strQry &= " Inner Join PoItemHdr On PoItemHdr.pRowID=MAV._OrderpRowID "
        strQry &= " Inner Join POItemDtl On POItemDtl.pRowID=PoItemHdr.pRowID  "
        strQry &= " Inner Join POHdr On POHdr.pRowID=PoItemHdr.POID "
        strQry &= " Inner Join vpoinvoicehdr InvHdr on InvHdr.pRowID = Mav.VPOID "
        strQry &= " Inner join vpoinvoicePOdtl InvDtl on InvDtl.OrderRefNo = MAV._OrderpRowID And InvDtl.InvoiceHdrID = InvHdr.pRowID "
        strQry &= " Left JOIN AssoHeader Co On Co.pRowID = InvHdr.CompanyID "
        strQry &= " Left Join ItemMst Itm on Itm.pRowID=POItemDtl.ItemID "
        strQry &= strJoinVPOAmt
        strQry &= " Where 1=1 And Isnull(MAV.Value,0)>0 And MAV.pRowID='" & sPOMRPHdrID & "' And MAV.ValueType = 'GeneralInvoice'"
        strQry &= " Order by VPODate"

        Return strQry
    End Function
    Public Sub FormatReportColumn_Cost(ByVal intMode As Integer)
        Dim strColumnHeading, strValueType As String

        strColumnHeading = "MRP No"

        ' ----- Value in US$ / Rs. ---------------------------------------------
        If Val(arrParamString(2)) = 0 Then
            strValueType = Trim(MISReportFx.CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name))
        Else
            strValueType = Trim(MISReportFx.CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name))
        End If

        intColumnCount = 14
        MISReportFx.PutValue(intMode, "<table id='tblHeader1' class='tblHeader1' cellspacing='0' cellpadding='2' border='0' width='100%'>")
        MISReportFx.PutValue(intMode, "<tr height='28'>")
        MISReportFx.PutValue(intMode, "<td width='2%' rowspan='2' align=center valign=middle class='Header silver BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>&nbsp;Sr.&nbsp;</td>")
        MISReportFx.PutValue(intMode, "<td colspan='4' rowspan='1' width='10%' align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>&nbsp;PO Details&nbsp;</td>")
        MISReportFx.PutValue(intMode, "<td align=center colspan='12' rowspan='1' valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>&nbsp;Order Details&nbsp;</td>")
        MISReportFx.PutValue(intMode, "</tr>")
        MISReportFx.PutValue(intMode, "<tr height='28'>")
        MISReportFx.PutValue(intMode, "<td colspan='1' rowspan='1' width='10%' align=center valign=middle class='Header silver BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>&nbsp;PO No&nbsp;</td>")
        MISReportFx.PutValue(intMode, "<td colspan='1' rowspan='1' width='10%' align=center valign=middle class='Header silver BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>&nbsp;Buyer Po No&nbsp;</td>")
        MISReportFx.PutValue(intMode, "<td colspan='1' rowspan='1' width='10%' align=center valign=middle class='Header silver BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>&nbsp;Item&nbsp;</td>")
        MISReportFx.PutValue(intMode, "<td colspan='1' rowspan='1' align='center' valign='middle' class='Header silver BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>&nbsp;MRP No&nbsp;</td>")
        MISReportFx.PutValue(intMode, "<td align=center rowspan='1' valign=middle class='Header silver BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>&nbsp;Order Type&nbsp;</td>")
        MISReportFx.PutValue(intMode, "<td align=center rowspan='1' valign=middle class='Header silver BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>&nbsp;Order No&nbsp;</td>")
        MISReportFx.PutValue(intMode, "<td align=center rowspan='1' valign=middle class='Header silver BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>&nbsp;Order Date&nbsp;</td>")
        MISReportFx.PutValue(intMode, "<td align=center rowspan='1' valign=middle class='Header silver BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>&nbsp;Company&nbsp;</td>")
        MISReportFx.PutValue(intMode, "<td align=center rowspan='1' valign=middle class='Header silver BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>&nbsp;Particulars&nbsp;</td>")
        MISReportFx.PutValue(intMode, "<td align=center rowspan='1' valign=middle class='Header silver BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>&nbsp;Status&nbsp;</td>")
        MISReportFx.PutValue(intMode, "<td align=center rowspan='1' valign=middle class='Header silver BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>&nbsp;Value in " & strValueType & "&nbsp;</td>")
        MISReportFx.PutValue(intMode, "<td align=center rowspan='1' valign=middle class='Header silver BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>&nbsp;Stock&nbsp;</br>Used (" & strValueType & ")&nbsp;</td>")
        MISReportFx.PutValue(intMode, "<td align=center rowspan='1' valign=middle class='Header silver BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>&nbsp;Total Value (" & strValueType & ")&nbsp;</td>")
        MISReportFx.PutValue(intMode, "</tr>")
    End Sub
#End Region
End Class
