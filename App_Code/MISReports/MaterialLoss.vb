Imports Microsoft.VisualBasic
Imports System.Web.Mail
Imports System.Web
Imports System.Web.Configuration

Public Class MaterialLoss
    Private MISReportFx As MISReports
    Private ds As DataSet
    Private dtTemp As DataTable

    Private arrParamString(), arrParamText(), arrMoreParamInfo(), strRowDataString, _
        strXCaption(2), strXValue(2), strXValueIDs(2), strXValueIdx(2), strXValueSelIdx(2) As String
    Private strJoinON, strAddOnWhere, strGroupString As String
    Private intReportLevel, intColumnCount As Int16

    Public Sub New(ByVal objMISRep As MISReports)
        MISReportFx = objMISRep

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
        Dim dr() As DataRow

        strQry = ""
        ' ============== Fetch Data ======================================================================
        MISReportFx.ProcessMessage = "Retrieving Data.."
        ' ---- Build Query ----------------------------------------------
        strQry = GenerateMatLossQuery()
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
        GenerateMRPProfitabilityReport(MISReportFx.OpenMode)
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
        Dim dPlannedQty, dPlannedQtyGrp1, dPlannedQtyGrp2, dPlannedQtyGrp3, GdPlannedQty As Double
        Dim dPOValue, dPOValueGrp1, dPOValueGrp2, dPOValueGrp3, GdPOValue As Double
        Dim dPL, dPLGrp1, dPLGrp2, dPLGrp3, GdPL As Double
        Dim dIssuedQty, dIssuedQtyGrp1, dIssuedQtyGrp2, dIssuedQtyGrp3, GdIssuedQty As Double
        Dim dItemValue As Double

        Dim dblPrO, dblPO, sItemDescr, sPOID, sItemID, sMRPID As String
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

        i = 0 : iSr = 0 : intT1Count = 0 : intT2Count = 0 : intT3Count = 0 : intPOColSpan = 0
        sPOID = "" : sItemID = ""
        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            blnGroup1Printed = False
            dPlannedQtyGrp1 = 0 : dPLGrp1 = 0 : dPOValueGrp1 = 0 : intT1Count = 0 : dIssuedQtyGrp1 = 0
            sPOID = "" : sItemID = "" : sMRPID = ""
            Do While i < dtTemp.Rows.Count             ' Group 2 Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit Do
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                blnGroup2Printed = False
                dPlannedQtyGrp2 = 0 : dPLGrp2 = 0 : dPOValueGrp2 = 0 : intT2Count = 0 : dIssuedQtyGrp2 = 0
                sPOID = "" : sItemID = "" : sMRPID = ""
                While i < dtTemp.Rows.Count     ' Group 3 Loop
                    If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Then Exit While
                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))
                    blnGroup3Printed = False
                    dPlannedQtyGrp3 = 0 : dPLGrp3 = 0 : dPOValueGrp3 = 0 : intT3Count = 0 : dIssuedQtyGrp3 = 0
                    sPOID = "" : sItemID = "" : sMRPID = ""
                    Do While i < dtTemp.Rows.Count     ' Group 3 Loop
                        If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Or strGroupID3 <> dtTemp.Rows(i).Item("GroupID3") Then Exit Do

                        ' ---- Print Group Header 1 -----------------------------------------------
                        If Not blnGroup1Printed And Trim(strGroupID1) <> "" Then
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver questext2 Bold'>&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='4' align='left' valign='top' class=' BorderTopSilver questext2 Bold'>" & Trim(strGroupName1) & "</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='7' align='left' valign='top' class=' BorderRightSilver BorderTopSilver questext2 Bold'>&nbsp;</td>")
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
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='7' align='left' valign='top' class=' BorderRightSilver BorderTop questext2 Bold'>&nbsp;</td>")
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
                        'dItemValue = dtTemp.Rows(i).Item("ItemValue") * dtTemp.Rows(i).Item("ProfitabilityConvRate")
                        'dPL = dItemValue - IIf(IsDBNull(dtTemp.Rows(i).Item("ActualCost")), 0, dtTemp.Rows(i).Item("ActualCost"))
                        'sItemDescr = dtTemp.Rows(i).Item("ItemDescr")

                        dPlannedQty = Val(dtTemp.Rows(i).Item("PlanningQty"))
                        GdPlannedQty += dPlannedQty : dPlannedQtyGrp1 += dPlannedQty : dPlannedQtyGrp2 += dPlannedQty : dPlannedQtyGrp3 += dPlannedQty

                        dIssuedQty = Val(dtTemp.Rows(i).Item("IssuedToStock"))
                        GdIssuedQty += dIssuedQty : dIssuedQtyGrp1 += dIssuedQty : dIssuedQtyGrp2 += dIssuedQty : dIssuedQtyGrp3 += dIssuedQty

                        'dPOValue = dItemValue
                        'GdPOValue += dPOValue : dPOValueGrp1 += dPOValue : dPOValueGrp2 += dPOValue : dPOValueGrp3 += dPOValue

                        dPL = ((dtTemp.Rows(i).Item("IssuedToStock") - dtTemp.Rows(i).Item("PlanningQty")) / dtTemp.Rows(i).Item("PlanningQty")) * 100
                        GdPL += dPL : dPLGrp1 += dPL : dPLGrp2 += dPL : dPLGrp3 += dPL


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
                        'If Trim(dtTemp.Rows(i).Item("ColorDescr")) <> "" Then strValue &= " (" & Trim(dtTemp.Rows(i).Item("ColorDescr")) & ")"

                        strAnchor = ""
                        If MISReportFx.OpenMode <= 5 Then
                            strAnchor = "<a class='questions' href='javascript:CallForm(" _
                             & Chr(34) & "POI" & Chr(34) & ", " _
                             & Chr(34) & dtTemp.Rows(i).Item("POItemHdrID") & Chr(34) & ", " _
                             & Chr(34) & dtTemp.Rows(i).Item("POID") & Chr(34) & ", " _
                             & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ")'>"
                        End If

                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' rowspan='" & intPOColSpan & "' valign='top' class=' " & IIf(sItemID <> Trim(dtTemp.Rows(i).Item("PO_ItemID")), "BorderTop", "") & " BorderRight questext2'> " & strAnchor & IIf(sItemID <> Trim(dtTemp.Rows(i).Item("PO_ItemID")), strValue, "") & "</a>&nbsp;</td>")

                        ' MRP Anchor
                        If MISReportFx.OpenMode <= 5 Then
                            strAnchor = "<a class='questions' href=javascript:CallForm(" & "'MRP','" & dtTemp.Rows(i).Item("MRP_RowID") & "','" & dtTemp.Rows(i).Item("PODTL_ID") & "','','','') >"
                        End If
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' rowspan='" & intPOColSpan & "' valign='top' class=' " & IIf(sMRPID <> Trim(dtTemp.Rows(i).Item("MRP_RowID")), "BorderTop", "") & " BorderRight questext2'> " & strAnchor & IIf(sMRPID <> Trim(dtTemp.Rows(i).Item("MRP_RowID")), Trim(dtTemp.Rows(i).Item("MRP_RowID")), "") & "</a>&nbsp;</td>")

                        ' Material Descr
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='top' class='BorderRight BorderTop questext2'>&nbsp;" & Trim(dtTemp.Rows(i).Item("Mat_Ds")) & "&nbsp;</td>")



                        ' MRP Qty
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight BorderTop questext2'> " & Format(dtTemp.Rows(i).Item("PlanningQty"), "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")

                        ' MRP Value


                        ' Issued Qty.
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight BorderTop questext2'>" & Format(dtTemp.Rows(i).Item("IssuedToStock"), "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")

                        ' Loss %
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' style='" & IIf(dPL > 0, "color:red", "") & "' class='BorderRight BorderTop questext2'> " & Format(dPL, "##,##0.00;(##,##0.00)") & "&nbsp;&nbsp;</td>")

                        ' Profit / Loss
                        'MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' " & IIf(dPL < 0, "style='color:red;'", "") & " class='BorderRightSilver BorderTop questext2'>" & Format(IIf(dPL < 0, dPL * -1, dPL), "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        ' -------------------------------------------------------------------------

                        sPOID = Trim(dtTemp.Rows(i).Item("POID"))
                        sItemID = Trim(dtTemp.Rows(i).Item("PO_ItemID"))
                        sMRPID = Trim(dtTemp.Rows(i).Item("MRP_RowID"))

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
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='top' class='BorderRight BorderTop " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight BorderTop " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight BorderTop " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>" & Format(dPlannedQtyGrp3, "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight BorderTop " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>" & Format(dIssuedQtyGrp3, "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' " & IIf(((dIssuedQtyGrp3 - dPlannedQtyGrp3) / dPlannedQtyGrp3) * 100 > 0, "style='color:red;'", "") & " class='BorderRightSilver BorderTop " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>" & Format(((dIssuedQtyGrp3 - dPlannedQtyGrp3) / dPlannedQtyGrp3) * 100, "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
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
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='top' class='BorderRight BorderTop questext2 Bold'>&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight BorderTop questext2 Bold'>&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight BorderTop questext2 Bold'>" & Format(dPlannedQtyGrp2, "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight BorderTop questext2 Bold'>" & Format(dIssuedQtyGrp2, "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' " & IIf(((dIssuedQtyGrp2 - dPlannedQtyGrp2) / dPlannedQtyGrp2) * 100 > 0, "style='color:red;'", "") & " class='BorderRightSilver BorderTop questext2 Bold'>" & Format(((dIssuedQtyGrp2 - dPlannedQtyGrp2) / dPlannedQtyGrp2) * 100, "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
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
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='top' class='BorderRight BorderTop questext2 Bold'>&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight BorderTop questext2 Bold'>&nbsp;&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight BorderTop questext2 Bold'>" & Format(dPlannedQtyGrp1, "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight BorderTop questext2 Bold'>" & Format(dIssuedQtyGrp1, "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' " & IIf(((dIssuedQtyGrp1 - dPlannedQtyGrp1) / dPlannedQtyGrp1) * 100 > 0, "style='color:red;'", "") & " class='BorderRightSilver BorderTop questext2 Bold'>" & Format(((dIssuedQtyGrp1 - dPlannedQtyGrp1) / dPlannedQtyGrp1) * 100, "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            End If
        End While   ' Group Loop

        ' ---- Print Summary - Grand Totals ---------------------------------------

        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='top' class='BorderRight BorderTop questext2 Bold'>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='6' align='left' valign='top' class='BorderRight BorderTop questext2 Bold'>Grand Total</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='top' class='BorderRight BorderTop questext2 Bold'>&nbsp;&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRightSilver BorderTop questext2 Bold'>&nbsp;&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRightSilver BorderTop questext2 Bold'>" & Format(GdPlannedQty, "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRightSilver BorderTop questext2 Bold'>" & Format(GdIssuedQty, "##,##0.00;(##,###.00)") & "&nbsp;&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' style='" & IIf(((GdIssuedQty - GdPlannedQty) / GdPlannedQty) * 100 > 0, "color:red", "") & "' class='BorderRightSilver BorderTop questext2 Bold'>" & Format(((GdIssuedQty - GdPlannedQty) / GdPlannedQty) * 100, "##,##0.00;(##,##0.00)") & "&nbsp;&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

        ' Bottom Border
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='BorderTopSilver'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='12' class='BorderTopSilver'>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</table><br /><br /><br />")
        ' -------------------------------------------------------------------------

    End Sub
    Public Sub FormatReportColumn(ByVal intMode As Integer)
        Dim strColumnHeading As String

        strColumnHeading = ""
        If Trim(strXCaption(0)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(2))

        intColumnCount = 11
        MISReportFx.PutValue(intMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td width='2%' align=center valign=middle class='silver BorderLeftSilver BorderBottom BorderTopSilver BorderRightSilver questext2 Bold'>Sr.</td>")
        MISReportFx.PutValue(intMode, "<td colspan='4' width='25%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questext2 Bold'>")
        MISReportFx.PutValue(intMode, "" & strColumnHeading & "</td>")

        MISReportFx.PutValue(intMode, "<td align=center valign=middle class='silver BorderTopSilver BorderRightSilver questext2 Bold'>PO No</td>")
        MISReportFx.PutValue(intMode, "<td align=center valign=middle class='silver BorderTopSilver BorderRightSilver questext2 Bold'>Item Descr</td>")
        MISReportFx.PutValue(intMode, "<td align=center valign=middle class='silver BorderTopSilver BorderRightSilver questext2 Bold'>MRP ID</td>")
        MISReportFx.PutValue(intMode, "<td align=center valign=middle class='silver BorderTopSilver BorderRightSilver questext2 Bold'>Material Descr</td>")
        'MISReportFx.PutValue(intMode, "<td align=center valign=middle class='silver BorderTopSilver BorderRightSilver questext2 Bold'>Material No.</td>")
        MISReportFx.PutValue(intMode, "<td align=center valign=middle class='silver BorderTopSilver BorderRightSilver questext2 Bold'>Planned Qty.</td>")
        MISReportFx.PutValue(intMode, "<td align=center valign=middle class='silver BorderTopSilver BorderRightSilver questext2 Bold'>Issued Qty.</td>")
        MISReportFx.PutValue(intMode, "<td align=center valign=middle class='silver BorderTopSilver BorderRightSilver questext2 Bold'>Loss %</td>")
        MISReportFx.PutValue(intMode, "</tr>")
    End Sub
#End Region

#Region " Build Query "
    Public Function GenerateMatLossQuery() As String
        Dim strView, strDateField, strWhere, strQry, strValue As String

        strDateField = "" : strWhere = "" : strQry = ""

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

        ' =================== Build Main Queries ==================================================================

        ' Period
        If (Val(arrParamString(24)) = 1) Then
            strWhere &= " And MRP.recAddDt >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                " And DateAdd(d, -1, MRP.recAddDt) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
        ElseIf (Val(arrParamString(24)) = 2) Then
            strWhere &= " And POHdr.ReciptDate >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                           " And DateAdd(d, -1, POHdr.ReciptDate) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
        End If

        ' Item ID
        'If (Trim(arrParamString(60)) <> "") Then strQry &= " And POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
        '        " Where POItemDtl.POItemHdrID = POItemHdr.pRowID And POItemDtl.ItemID = '" & Trim(arrParamString(60)) & "') "

        ' Order Type (Initial, Repeat, Promotional)
        If Val(arrParamString(25)) > 0 Then strWhere &= " And POHdr.OrderType = " & (Val(arrParamString(25)) - 1) & " "

        ' -- Order Status ----------------------------------------
        Select Case Val(arrParamString(26))
            Case 0                  ' 0 - Open or On Hold
                strWhere &= " And Convert(int,POHdr.Status) in (0,20,70) And Convert(int,POItemHdr.Status) in (0,20)  "
            Case 11                  ' 11 - Open Only
                strWhere &= " And Convert(int,POHdr.Status) in (0,70) And Convert(int,POItemHdr.Status) in (0)  "
            Case 20                 ' 20 - Hold
                strWhere &= " And ( ( Convert(int,POHdr.Status) in (20) And ISNULL(POItemHdr.Status,0) in (0,20) ) Or ( Convert(int,POHdr.Status) in (0,20,70) And ISNULL(POItemHdr.Status,0) = 20) ) "
            Case 10                 ' 10 - Pending to Approve
                If MISReportFx.IsPOApprovalEnabled Then strQry &= " And ( Convert(int,POHdr.Status) in (0) And ISNULL(POItemHdr.Status,0) in (0,20) ) "
            Case 70                 ' 70 - Approved
                If MISReportFx.IsPOApprovalEnabled Then strQry &= " And ( Convert(int,POHdr.Status) in (70) And ISNULL(POItemHdr.Status,0) in (0,20) ) "

            Case 50                  ' 50 - Cancelled
                strWhere &= " And ((POHdr.Status = '50' And ISNULL(POItemHdr.Status,0) <> 65) Or ISNULL(POItemHdr.Status,0) = 50) "
            Case 65                  ' 65 - Closed
                strWhere &= " And ( (POHdr.Status = '65' And ISNULL(POItemHdr.Status,0) <> 50) Or ISNULL(POItemHdr.Status,0) = 65) "
            Case 95                  ' 95 - Open POos
                strWhere &= " And Convert(int,POHdr.Status) in (0) "
            Case 96                  ' 96 - Not Cancelled
                strWhere &= " And Convert(int,POHdr.Status) not in (50) AND ISNULL(POItemHdr.Status,0) not in (50) "

            Case Else       ' ALL
                ' DO Nothing
        End Select
        '-- End - Order Status ----------------------------------


        'If Trim(arrParamString(60)) <> "" Then strWhere &= " And CS.MaterialID = '" & Trim(arrParamString(60)) & "' "
        'Select Case Val(arrParamString(27))
        '    Case 0                  ' 0 - Open or On Hold
        '        strQry &= " And Convert(int,MRP.Status) in (0,20,70,75) "

        '    Case 20                 ' 20 - Hold
        '        strQry &= " And Convert(int,MRP.Status) = 20 "

        '    Case 70                 ' 70 - Approved
        '        strQry &= " And Convert(int,MRP.Status) in (70) "

        '    Case 75                 ' 75 - Verified
        '        strQry &= " And Convert(int,MRP.Status) in (75) "

        '    Case 65                  ' 65 - Closed
        '        strQry &= " And Convert(int,MRP.Status) = 65 "

        '    Case Else       ' ALL
        '        ' DO Nothing
        'End Select
        '-- End - Order Status ----------------------------------

        strView &= " T.PO_ItemID, T.BuyerPONo, T.IIPONO, T.PODTL_ID, T.MRP_RowID,  T.PO_ID As POID, T.POItemHdrID , T.MaterialID, T.Mat_No, T.Mat_Ds, Sum(T.PlanningQty) As PlanningQty, Sum(T.VPOPlanningQty) As VPOPlanningQty, Sum(IssuedToStock) As IssuedToStock, " & _
            " T.ItemSet, T.CustomerItemRef, T.CustomerItemRef2, T.ItemDescr, T.ItemNo, T.ItemBriefDescr "
        strQry = " " & strView & "  From ( "
        strQry &= "Select 0 As 'MatType', " & _
"POHdr.pRowID As PO_ID, POItemDtl.pRowID As PODTL_ID, POItemHdr.pRowID As POItemHdrID, POHdr.IIPONO, POHdr.ReciptDate As PO_Date, ISNULL(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) As BuyerPONo, " & _
"POHdr.BuyerPOdt, " & _
"POItemDtl.ItemID As PO_ItemID, POItemHdr.ItemSet, POItemHdr.CustomerItemRef,POItemHdr.CustomerItemRef2, ISNULL(im.ItemDescr,'') As ItemDescr, " & _
" ISNULL(im.ItemNo,'') As ItemNo, ISNULL(im.ItemBriefDescr,'') As ItemBriefDescr," & _
"MRP.pRowID As MRP_RowID,CS.pRowID As CS_RowID,CS.MaterialID, " & _
"Isnull(Mat.ItemNo,'') As Mat_No,Isnull(Mat.ItemDescr,'') As Mat_DS, " & _
"Isnull(CS.TotalConsumptionQty,0)  As PlanningQty, " & _
"Isnull(( " & _
"Select Sum(Isnull(VInp.Qty ,0)) As VPOPlanning " & _
"from VPOHDR VHDR  " & _
"Inner Join VPOMRPRef VRef on Isnull(VRef.VPOHdrID,'')=VHDR.pRowID " & _
"Inner Join VPOInputMaterialDtl VInp on VInp.VPOMRPRefID=VRef.pRowID " & _
"Inner Join POMRPInputMaterial MInp on MInp.pRowID=VInp.MRPInputMaterialID " & _
"inner Join POMRPCostsheet MCS on MCS.pRowID=MInp.POMRPCostSheetID " & _
"Where VHDR.VPOTypeID in ('31','36')   And VHDR.Status=(Case When Isnull(VHDR.ApprovalStatus,0)=2 Then '70' Else '20' End) " & _
"And Isnull(MInp.Numval1,0)=0 And Isnull(VInp.Numval1,0)=0 " & _
"And MCS.POMRPHDRID=MRP.pRowID And MInp.MaterialID=CS.MaterialID " & _
" ),0)As VPOPlanningQty " & _
", " & _
"Isnull(( " & _
"Select Sum(Isnull(CPDTL.Qty ,0)) As StockIssueQty " & _
"from VPOHDR VHDR  " & _
"Inner Join VPOMRPRef VRef on Isnull(VRef.VPOHdrID,'')=VHDR.pRowID " & _
"Inner Join VPOInputMaterialDtl VInp on VInp.VPOMRPRefID=VRef.pRowID " & _
"Inner Join POMRPInputMaterial MInp on MInp.pRowID=VInp.MRPInputMaterialID " & _
"inner Join POMRPCostsheet MCS on MCS.pRowID=MInp.POMRPCostSheetID " & _
"Inner Join ChallanPODtl CPDTL on Isnull(CPDTL.VPOInputItemDtlID,'')=VInp.prowID " & _
"Inner Join ChallanDtl CDTL on CDTL.pRowID=CPDTL.ChallanDtlID " & _
"Inner Join ChallanHdr CHdr on CHdr.pRowID=CDTL.ChallanHdrID " & _
"Where VHDR.VPOTypeID in ('31','36')  And VHDR.Status=(Case When Isnull(VHDR.ApprovalStatus,0)=2 Then '70' Else '20' End) " & _
" And Isnull(MInp.Numval1,0)=0 And Isnull(VInp.Numval1,0)=0 And CHdr.Status='70' And CHdr.TrxType in ('24','26') " & _
"And MCS.POMRPHDRID=MRP.pRowID And MInp.MaterialID=CS.MaterialID " & _
 "),0)As IssuedToStock " & _
"from POMRPHDR MRP " & _
"Inner Join POMRPCostSheet CS on CS.POMRPHDRID=MRP.pRowID " & _
"Inner Join POItemDtl POItemDtl on POItemDtl.pRowID=MRP.POItemDtlID " & _
" Left Join ItemMst im On im.pRowID = POItemDtl.ItemID " & _
"Inner Join POItemHdr POItemHdr on POItemHdr.pRowID=POItemDtl.POItemHdrID " & _
"Inner Join POHdr POHdr on POHdr.pRowID=POItemHdr.POID " & _
"Left Join vwMaterialMst Mat on Mat.pRowID=CS.MaterialID " & _
"        Where CS.ComponentType = 1 And CS.recEnable = 1 " & strWhere & strAddOnWhere

        strQry &= "Union " & _
"Select 1 As 'MatType', " & _
"POHdr.pRowID As PO_ID,POItemDtl.pRowID As PODTL_ID, POItemHdr.pRowID As POItemHdrID, POHdr.IIPONO,POHdr.ReciptDate As PO_Date,ISNULL(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) As BuyerPONo, " & _
"POHdr.BuyerPOdt, " & _
"POItemDtl.ItemID As PO_ItemID, POItemHdr.ItemSet, POItemHdr.CustomerItemRef,POItemHdr.CustomerItemRef2, ISNULL(im.ItemDescr,'') As ItemDescr, " & _
" ISNULL(im.ItemNo,'') As ItemNo, ISNULL(im.ItemBriefDescr,'') As ItemBriefDescr," & _
"MRP.pRowID As MRP_RowID,CS.pRowID As CS_RowID,MRW.RMaterialID As MaterialID, " & _
"Isnull(Mat.ItemNo,'') As Mat_No,Isnull(Mat.ItemDescr,'') As Mat_DS, " & _
"Isnull(MRW.ReqTotalQty,0)  As PlanningQty, " & _
"Isnull(( " & _
"Select Sum(Isnull(VRW.IssueQty,0)) As IssueQty from  " & _
        "VPORawMaterial VRW " & _
"Inner Join VPOItemDtl VDTL on VDTL.pRowID=VRW.VPOItemDtlID " & _
"Inner Join VPOHdr VHdr on VHdr.pRowID=VDTL.VPOHdrID " & _
"Inner Join VPOMRPRef VRef on Isnull(VRef.VPOItemDtlID,'')=VDTL.pRowID " & _
"Inner Join POMRPCostSheet VCS on VCS.pRowID=Isnull(VRef.MRPCostSheetID,'') " & _
"Where VHDR.VPOTypeID='11' And  " & _
"VHDR.Status=(Case When Isnull(VHDR.ApprovalStatus,0)=2 Then '70' Else '20' End) " & _
"And VCS.pRowID=CS.pRowID And MRW.RMaterialID=VRW.RMaterialID " & _
"),0) As VPOPlanningQty, " & _
"Isnull(( " & _
"Select Sum(Isnull(CPDTL.Qty,0)) As IssueQty from  " & _
        "VPORawMaterial VRW " & _
"Inner Join VPOItemDtl VDTL on VDTL.pRowID=VRW.VPOItemDtlID " & _
"Inner Join VPOHdr VHdr on VHdr.pRowID=VDTL.VPOHdrID " & _
"Inner Join VPOMRPRef VRef on Isnull(VRef.VPOItemDtlID,'')=VDTL.pRowID " & _
"Inner Join POMRPCostSheet VCS on VCS.pRowID=Isnull(VRef.MRPCostSheetID,'') " & _
"Inner Join ChallanPODtl CPDTL on Isnull(CPDTL.VPOInputItemDtlID,'')=VRW.pRowID " & _
"Inner Join ChallanDtl CDTL on CDTL.pRowID=CPDTL.ChallanDtlID " & _
"Inner Join ChallanHdr CHdr on CHdr.pRowID=CDTL.ChallanHdrID " & _
"Where VHDR.VPOTypeID='11' And  " & _
"VHDR.Status=(Case When Isnull(VHDR.ApprovalStatus,0)=2 Then '70' Else '20' End) " & _
"And CHdr.Status='70' And CHdr.TrxType='23' " & _
"And VCS.pRowID=CS.pRowID And MRW.RMaterialID=VRW.RMaterialID " & _
"),0)As IssuedToStock " & _
"from POMRPRawMaterial MRW  " & _
"Inner Join POMRPCostSheet CS on CS.pRowID=MRW.POMRPCSID " & _
"Inner Join POMRPHDR MRP on MRP.pRowID=CS.POMRPHDRID " & _
"Left Join vwMaterialMst Mat on Mat.pRowID=MRW.RMaterialID " & _
"Inner Join POItemDtl POItemDtl on POItemDtl.pRowID=MRP.POItemDtlID " & _
" Left Join ItemMst im On im.pRowID = POItemDtl.ItemID " & _
"Inner Join POItemHdr POItemHdr on POItemHdr.pRowID=POItemDtl.POItemHdrID " & _
"Inner Join POHdr POHdr on POHdr.pRowID=POItemHdr.POID " & _
 "       Where CS.ComponentType = 1 And CS.Buy = 1 And CS.recEnable = 1 " & strWhere & strAddOnWhere
        strQry &= " ) T "
        strQry &= " Inner Join POItemDtl POItemDtl on POItemDtl.pRowID=T.PODTL_ID "
        strQry &= " Inner Join POItemHdr POItemHdr on POItemHdr.pRowID=POItemDtl.POItemHdrID "
        strQry &= " Inner Join POHdr POHdr on POHdr.pRowID=POItemHdr.POID "
        strQry &= " " & strJoinON & " " & " Where 1=1 " & IIf(Trim(arrParamString(60)) <> "", " And T.MaterialID = '" & Trim(arrParamString(60)) & "' ", "")
        strQry &= "Group By " & IIf(Trim(strXValueIDs(0)) = "", "", Trim(strXValueIDs(0)) & IIf(Trim(strXValue(0)) = "", "", ",")) & " " & _
            " " & IIf(Trim(strXValue(0)) = "", "", Trim(strXValue(0)) & IIf(Trim(strXValueIDs(1)) = "", "", ",")) & " " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "", Trim(strXValueIDs(1)) & IIf(Trim(strXValue(1)) = "", "", ",")) & " " & _
            " " & IIf(Trim(strXValue(1)) = "", "", Trim(strXValue(1)) & IIf(Trim(strXValueIDs(2)) = "", "", ",")) & " " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "", Trim(strXValueIDs(2)) & IIf(Trim(strXValue(2)) = "", "", ",")) & " " & _
            " " & IIf(Trim(strXValue(2)) = "", "", Trim(strXValue(2)) & " ") & " " & ",T.MaterialID, T.Mat_No, T.Mat_Ds, " & _
            " T.BuyerPONo, T.IIPONO, T.PO_ID, T.POItemHdrID, T.ItemSet, T.CustomerItemRef, T.CustomerItemRef2, T.ItemDescr, T.ItemNo, T.ItemBriefDescr, T.PO_ItemID, T.PODTL_ID, T.MRP_RowID" & _
            " Having Sum(IssuedToStock) > 0"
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
        'strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.ShipmentDateTerm", Trim(arrParamString(98)))  ' Shipment Term
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("im.TnAID", Trim(arrParamString(101)))               ' Production Route
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("im.ComposID", Trim(arrParamString(102)))            ' Composition
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("im.QCatgID", Trim(arrParamString(103)))             ' Quota Category
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.ShipmentPort", Trim(arrParamString(104)))     ' Post of Loading
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.DischargePort", Trim(arrParamString(105)))    ' Port of Discharge
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("im.SizeGroupID", Trim(arrParamString(106)))         ' Size Group
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("im.ThemeID", Trim(arrParamString(107)))             ' Theme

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
End Class
