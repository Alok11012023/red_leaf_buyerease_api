Imports Microsoft.VisualBasic
Imports System.Web.mail
Imports System.Web
Imports System.Web.Configuration

Public Class POStatement
    Private MISReportFx As MISReports
    Private ds As DataSet
    Private dtTemp, dtCol As DataTable


    Private arrParamString(), arrParamText(), arrMoreParamInfo(), strXCaption(2), strXValue(2), strXValueIDs(2), strXValueIdx(2), strXValueSelIdx(2), strRowDataString As String
    Private strJoinON, strYValueDivisor, strAddOnWhere, strSpecialSelCriteria, strGroup4Caption As String
    Private intShipToColumnCount, intValueColumnCount, intValueColumnCount1, intReportLevel, intTotalColumns As Int16
    Private dtDate1, dtDate2 As Date
    Private blnShowShipToColumns, blnShowTnARow, blnSKUWise, blnShowSKUNo, blnShowVendorRef As Boolean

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
        strYValueDivisor = "1"
        strSpecialSelCriteria = ""
        dtDate1 = MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(2), MISReportFx.DateFormat)
        dtDate2 = MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(3), MISReportFx.DateFormat)
        blnSKUWise = Val(arrParamString(36)) = 6
        blnShowShipToColumns = Val(arrParamString(38)) > 0
        blnShowTnARow = Val(arrParamString(61)) > 0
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
        strQry = GeneratePODetailQuery()
        ' ---------------------------------------------------------------

        ' -- Execute Query ----------------------------------------------
        Try
            ds = MISReportFx.CommonFxn.GetData(strQry)
            dtTemp = ds.Tables(0)
            If ds.Tables.Count > 1 Then dtCol = ds.Tables(1)
            If blnShowShipToColumns Then blnShowShipToColumns = Not IsNothing(dtCol)
            If blnShowShipToColumns Then blnShowShipToColumns = dtCol.Rows.Count > 0
            If blnShowShipToColumns Then intShipToColumnCount = dtCol.Rows.Count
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
        Try
            GeneratePODetailReport(MISReportFx.OpenMode)
        Catch ex As Exception
            MISReportFx.Status = MISReports.enumStatus.ErrorInProcessing
            MISReportFx.ProcessMessage = ex.Message
            Exit Sub
        End Try

        ' ---------------------------------------------------------------

        ' -- Build Selection Criteria String -------------------------------
        strValue = BuildSelectionCriteriaMIS()
        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        ' ------------------------------------------------------------------

    End Sub

#Region " Format Report - PO Detail "
    Private Sub GeneratePODetailReport(ByVal intMode As Integer)
        Dim i, j, k, intT1Count, intT2Count, intT3Count, intT4Count As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strGroupID4, strGroupName4, strGroupString, strPOID, strPOItemHdrID, strValue, strAnchor As String
        Dim strPONo, strPODt, strReceiptDt, strChrVal1, strChrVal2, strCustomerRefNo, strVendorRefNo, strItemDescr, strPOItemRemarks, strPORemarks, strCurr, strShipDt1, strShipDt2, strShipDt3, strStatus As String
        Dim dblQty, dblPrice, dblValue, dblForex, dblT4Qty, dblT4Forex, dblT3Qty, dblT3Forex, dblT2Qty, dblT2Forex, dblT1Qty, dblT1Forex, dblGQty, dblGForex As Double
        Dim blnGroup1Printed, blnGroup2Printed, blnGroup3Printed, blnGroup4Printed, IsItemRepeat, blnShowItemRemarks, blnShowPORemarks, blnShowItemDescriptionColumn, blnCanEditPO As Boolean
        '----------------------------------------------------------

        FormatReportColumn(intMode)

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 And InStr("--6--8--", Val(intMode)) < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='19' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------
        blnShowItemDescriptionColumn = Not blnSKUWise And Val(arrParamString(73)) = 1
        blnCanEditPO = MISReportFx.CommonFxn.GetOption("301015011")
        i = 0 : j = 0 : dblGQty = 0 : dblGForex = 0
        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : blnGroup1Printed = False
            intT1Count = 0 : dblT1Qty = 0 : dblT1Forex = 0

            Do While i < dtTemp.Rows.Count             ' Group 2 Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit Do
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : blnGroup2Printed = False
                intT2Count = 0 : dblT2Qty = 0 : dblT2Forex = 0

                While i < dtTemp.Rows.Count     ' Group 3 Loop
                    If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Then Exit While
                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))
                    strPOID = "" : strPOItemHdrID = "" : blnGroup3Printed = False
                    intT3Count = 0 : dblT3Qty = 0 : dblT3Forex = 0

                    Do While i < dtTemp.Rows.Count     ' Group 4 Loop
                        If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Or strGroupID3 <> dtTemp.Rows(i).Item("GroupID3") Then Exit Do
                        strGroupID4 = Trim(dtTemp.Rows(i).Item("GroupID4"))
                        strGroupName4 = Trim(dtTemp.Rows(i).Item("GroupName4"))
                        strPOID = "" : strPOItemHdrID = "" : blnGroup4Printed = False
                        intT4Count = 0 : dblT4Qty = 0 : dblT4Forex = 0

                        While i < dtTemp.Rows.Count             ' Detail Loop
                            If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Or strGroupID3 <> dtTemp.Rows(i).Item("GroupID3") Or strGroupID4 <> Trim(dtTemp.Rows(i).Item("GroupID4")) Then Exit While

                            ' ---- Get Values into Variables ------------------------------------------
                            Select Case Val(arrParamString(37))
                                Case 1              ' Shipped
                                    dblQty = dtTemp.Rows(i).Item("ShippedQty")
                                    strShipDt1 = MISReportFx.CommonFxn.DateCheck.DateToString(dtTemp.Rows(i).Item("ShipDt"), MISReportFx.DateFormat, True, False)
                                    strShipDt2 = IIf(Val(arrParamString(62)) = 1, MISReportFx.CommonFxn.DateCheck.DateToString(dtTemp.Rows(i).Item("LatestDelDt"), MISReportFx.DateFormat, True, False), "&nbsp;")
                                Case 2              ' Order
                                    dblQty = dtTemp.Rows(i).Item("OrderQty")
                                    strShipDt1 = MISReportFx.CommonFxn.DateCheck.DateToString(dtTemp.Rows(i).Item("DeliveryDt"), MISReportFx.DateFormat, True, False)
                                    strShipDt2 = IIf(Val(arrParamString(62)) = 1, MISReportFx.CommonFxn.DateCheck.DateToString(dtTemp.Rows(i).Item("ExtendedDt"), MISReportFx.DateFormat, True, False), "&nbsp;")
                                Case Else           ' Balance To Ship
                                    dblQty = dtTemp.Rows(i).Item("OrderQty") - dtTemp.Rows(i).Item("ShippedQty")
                                    strShipDt1 = MISReportFx.CommonFxn.DateCheck.DateToString(dtTemp.Rows(i).Item("DeliveryDt"), MISReportFx.DateFormat, True, False)
                                    strShipDt2 = IIf(Val(arrParamString(62)) = 1, MISReportFx.CommonFxn.DateCheck.DateToString(dtTemp.Rows(i).Item("ExtendedDt"), MISReportFx.DateFormat, True, False), "&nbsp;")
                            End Select
                            dblPrice = dtTemp.Rows(i).Item("OrderPrice")
                            dblValue = dblQty * dblPrice
                            strShipDt3 = MISReportFx.CommonFxn.DateCheck.DateToString(dtTemp.Rows(i).Item("ConfirmDelDt"), MISReportFx.DateFormat, True, False)

                            strPONo = Trim(dtTemp.Rows(i).Item("BuyerPONo"))
                            If Trim(strPONo) = "" Then strPONo = Trim(dtTemp.Rows(i).Item("IIPoNo"))
                            strPODt = MISReportFx.CommonFxn.DateCheck.DateToString(dtTemp.Rows(i).Item("BuyerPODt"), MISReportFx.DateFormat, True, False)
                            '-------------------------------------------------------------

                            strReceiptDt = MISReportFx.CommonFxn.DateCheck.DateToString(dtTemp.Rows(i).Item("ReciptDate"), MISReportFx.DateFormat, True, False)

                            strChrVal1 = Trim(dtTemp.Rows(i).Item("VendorName"))
                            strChrVal2 = Trim(dtTemp.Rows(i).Item("DeptName"))
                            strCurr = Trim(dtTemp.Rows(i).Item("CurrSymbol"))

                            IsItemRepeat = dtTemp.Rows(i).Item("IsItemRepeat") > 0
                            strCustomerRefNo = Trim(dtTemp.Rows(i).Item("CustomerItemRef"))
                            If Trim(strCustomerRefNo) = "" Then
                                If MISReportFx.CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                                    strCustomerRefNo = Trim(dtTemp.Rows(i).Item("ItemNo"))
                                Else
                                    strCustomerRefNo = MISReportFx.FrontObject.removeZeros(dtTemp.Rows(i).Item("ItemNo"), 2)
                                End If
                            End If
                            If Trim(dtTemp.Rows(i).Item("ColorDescr")) <> "" Then strCustomerRefNo &= " (" & Trim(dtTemp.Rows(i).Item("ColorDescr")) & ")"
                            If Trim(dtTemp.Rows(i).Item("ItemBriefDescr")) <> "" Then strCustomerRefNo &= " (" & Trim(dtTemp.Rows(i).Item("ItemBriefDescr")) & ")"
                            strVendorRefNo = Trim(dtTemp.Rows(i).Item("VendorItemRef"))
                            strItemDescr = Trim(dtTemp.Rows(i).Item("CustomerItemDescr"))
                            If Trim(strItemDescr) = "" Then strItemDescr = Trim(dtTemp.Rows(i).Item("ItemDescr"))
                            If Trim(dtTemp.Rows(i).Item("ThemeDescr")) <> "" Then strItemDescr &= " (" & Trim(dtTemp.Rows(i).Item("ThemeDescr")) & ")"
                            strPOItemRemarks = Trim(dtTemp.Rows(i).Item("POItemRemarks"))
                            strPORemarks = Trim(dtTemp.Rows(i).Item("PORemarks"))
                            blnShowItemRemarks = Val(arrParamString(77)) > 0 And Trim(strPOItemRemarks) <> ""
                            blnShowPORemarks = Val(arrParamString(78)) > 0 And Trim(strPORemarks) <> ""

                            strStatus = ""
                            If dtTemp.Rows(i).Item("IsDelayed") > 0 Then strStatus &= "Delayed "
                            If dtTemp.Rows(i).Item("POStatus") < 50 Then
                                If dtTemp.Rows(i).Item("ShippedQty") > 0 Then
                                    strStatus &= IIf(dtTemp.Rows(i).Item("ShippedQty") < dtTemp.Rows(i).Item("OrderQty"), "Part ", "") & "Shipped"
                                End If
                            Else
                                If dtTemp.Rows(i).Item("ShippedQty") > 0 Then
                                    strStatus &= IIf(dtTemp.Rows(i).Item("ShippedQty") < dtTemp.Rows(i).Item("OrderQty"), "Short ", "") & "Shipped"
                                Else : strStatus &= "Canceled"
                                End If
                            End If
                            ' -------------------------------------------------------------------------

                            ' ---- Calc Totals --------------------------------------------------------
                            dblForex = dblValue
                            If dtTemp.Rows(i).Item("ValueDiv") > 0 Then dblForex *= dtTemp.Rows(i).Item("ValueDiv")

                            dblT4Qty += dblQty : dblT4Forex += dblForex
                            dblT3Qty += dblQty : dblT3Forex += dblForex
                            dblT2Qty += dblQty : dblT2Forex += dblForex
                            dblT1Qty += dblQty : dblT1Forex += dblForex
                            dblGQty += dblQty : dblGForex += dblForex
                            ' -------------------------------------------------------------------------

                            ' ---- Print Group Header 1 -----------------------------------------------
                            If Trim(strGroupID1) <> "" And Not blnGroup1Printed Then
                                strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2)
                                strAnchor = GetAnchorString054(strGroupString)
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='" & (6 + intValueColumnCount1) & "' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver questext2 Bold'>" & strAnchor & Trim(strGroupName1) & "</a>&nbsp;</td>")
                                For k = 1 To 1 + intValueColumnCount + intShipToColumnCount + IIf(Val(arrParamString(74)) = 1, 1, 0)
                                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(k = 1 + intValueColumnCount + intShipToColumnCount + IIf(Val(arrParamString(74)) = 1, 1, 0), "BorderRightSilver", "BorderRight") & " BorderTopSilver questext2 Bold'>&nbsp;</td>")
                                Next
                                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                                blnGroup1Printed = True
                            End If
                            ' -------------------------------------------------------------------------

                            ' ---- Print Group Header 2 -----------------------------------------------
                            If Trim(strGroupID2) <> "" And Not blnGroup2Printed Then
                                strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2)
                                strAnchor = GetAnchorString054(strGroupString)
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>&nbsp;&nbsp;&nbsp;</td>")
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='" & (5 + intValueColumnCount1) & "' align='left' valign='top' class='BorderRight " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>" & strAnchor & Trim(strGroupName2) & "</a>&nbsp;</td>")
                                For k = 1 To 1 + intValueColumnCount + intShipToColumnCount + IIf(Val(arrParamString(74)) = 1, 1, 0)
                                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(k = 1 + intValueColumnCount + intShipToColumnCount + IIf(Val(arrParamString(74)) = 1, 1, 0), "BorderRightSilver", "BorderRight") & " " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>&nbsp;</td>")
                                Next
                                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                                blnGroup2Printed = True
                            End If
                            ' -------------------------------------------------------------------------

                            ' ---- Print Group Header 3 -----------------------------------------------
                            If Trim(strGroupID3) <> "" And Not blnGroup3Printed Then
                                strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3)
                                strAnchor = GetAnchorString054(strGroupString)

                                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 2, "class='yellow'", "") & ">")
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver " & IIf(intReportLevel < 2, "BorderTopSilver", "BorderTop") & " " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;&nbsp;&nbsp;</td>")
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='" & IIf(intReportLevel < 2, "BorderTopSilver", "BorderTop") & " " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;&nbsp;&nbsp;</td>")
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' colspan='" & (4 + intValueColumnCount1) & "' align='left' valign='top' class='BorderRight " & IIf(intReportLevel < 2, "BorderTopSilver", "BorderTop") & " " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>" & strAnchor & Trim(strGroupName3) & "</a>&nbsp;</td>")
                                For k = 1 To 1 + intValueColumnCount + intShipToColumnCount + IIf(Val(arrParamString(74)) = 1, 1, 0)
                                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(k = 1 + intValueColumnCount + intShipToColumnCount + IIf(Val(arrParamString(74)) = 1, 1, 0), "BorderRightSilver", "BorderRight") & " " & IIf(intReportLevel < 2, "BorderTopSilver", "BorderTop") & " " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;</td>")
                                Next
                                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                                blnGroup3Printed = True
                            End If
                            ' -------------------------------------------------------------------------

                            ' ---- Print Group Header 4 -----------------------------------------------
                            If Trim(strGroupID4) <> "" And Trim(strGroupName4) <> "" And Not blnGroup4Printed Then
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;&nbsp;&nbsp;</td>")
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;&nbsp;&nbsp;</td>")
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;&nbsp;&nbsp;</td>")
                                If Not blnSKUWise Then
                                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='34%' colspan='" & 3 + intValueColumnCount1 & "' align='left' valign='top' class='BorderRight BorderTop " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>" & IIf(Trim(strGroupName4) = "", "", strGroup4Caption & ":&nbsp;" & Trim(strGroupName4)) & "&nbsp;</td>")
                                Else
                                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='4%' colspan='2' align='left' valign='top' class='BorderRight BorderTop " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>" & Trim(strCustomerRefNo) & "&nbsp;</td>")
                                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='30%' colspan='1' align='left' valign='top' class='BorderRight BorderTop " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>" & Trim(strItemDescr) & "&nbsp;</td>")
                                End If
                                For k = 1 To 1 + intValueColumnCount + intShipToColumnCount + IIf(Val(arrParamString(74)) = 1, 1, 0)
                                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(k = 1 + intValueColumnCount + intShipToColumnCount + IIf(Val(arrParamString(74)) = 1, 1, 0), "BorderRightSilver", "BorderRight") & " BorderTop " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;</td>")
                                Next
                                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                                blnGroup4Printed = True
                            End If
                            ' -------------------------------------------------------------------------

                            ' ---- Print Details - Row 1 ----------------------------------------------
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' rowspan='" & (3 + IIf(blnShowItemRemarks, 1, 0) + IIf(blnShowPORemarks, 1, 0) + IIf(blnShowTnARow, 1, 0)) & "' nowrap class='BorderLeftSilver " & IIf(strPOID = dtTemp.Rows(i).Item("POID"), "", "BorderTop ") & " questext2'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' rowspan='" & (3 + IIf(blnShowItemRemarks, 1, 0) + IIf(blnShowPORemarks, 1, 0) + IIf(blnShowTnARow, 1, 0)) & "' nowrap class='" & IIf(strPOID = dtTemp.Rows(i).Item("POID"), "", "BorderTop ") & " questext2'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' rowspan='" & (3 + IIf(blnShowItemRemarks, 1, 0) + IIf(blnShowPORemarks, 1, 0) + IIf(blnShowTnARow, 1, 0)) & "' nowrap class='" & IIf(strPOID = dtTemp.Rows(i).Item("POID"), "", "BorderTop ") & " questext2'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' rowspan='" & (3 + IIf(blnShowItemRemarks, 1, 0) + IIf(blnShowPORemarks, 1, 0) + IIf(blnShowTnARow, 1, 0)) & "' nowrap class='" & IIf(strPOID = dtTemp.Rows(i).Item("POID"), "", "BorderTop ") & " questext2'>&nbsp;&nbsp;&nbsp;</td>")

                            ' PO Ref
                            strAnchor = "<A class='questions' href='javascript:CallForm(" _
                                & Chr(34) & "BPO" & Chr(34) & ", " _
                                & Chr(34) & dtTemp.Rows(i).Item("POID") & Chr(34) & ", " _
                                & Chr(34) & Chr(34) & ", " _
                                & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ")'>"
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='left' valign='top' " _
                                & " class='" & IIf(strPOID = dtTemp.Rows(i).Item("POID"), "", "BorderTop ") & "BorderRight questext2'>" _
                                & IIf(strPOID = dtTemp.Rows(i).Item("POID"), "", strAnchor & Trim(strPONo) & "</a>") & "&nbsp;</td>")

                            ' Vendor
                            strValue = Trim(strChrVal1)
                            If Trim(strChrVal2) <> "" And Val(arrParamString(63)) = 1 Then strValue &= "<br />" & Trim(strChrVal2)
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' rowspan='" & (3 + IIf(blnShowItemRemarks And blnShowItemDescriptionColumn, 1, 0) + IIf(blnShowPORemarks And blnShowItemDescriptionColumn, 1, 0) + IIf(blnShowTnARow And blnShowItemDescriptionColumn, 1, 0)) & "' align='left' valign='top' " _
                                & " class='" & IIf(strPOID = dtTemp.Rows(i).Item("POID"), "", "BorderTop ") & "BorderRight questext2'>" _
                                & IIf(strPOID = dtTemp.Rows(i).Item("POID"), "", strValue) & "&nbsp;</td>")

                            ' Customer Item Ref
                            If Not blnSKUWise And (blnShowSKUNo Or blnShowVendorRef) Then
                                strValue = ""
                                If Val(MISReportFx.CommonFxn.GetValidationValue(10)) > 0 Then
                                    strValue &= "<img style='cursor: pointer' alt='Set Item Visibility' " _
                                     & " src='" & MISReportFx.POFxn.GetPOItemVisibilityIcon(Val(dtTemp.Rows(i).Item("HotStatus"))) & "' " _
                                     & " " & IIf(blnCanEditPO, "onclick='TogglePOItemVisibility(this," & Chr(34) & Trim(dtTemp.Rows(i).Item("POItemHdrID")) & Chr(34) & ", " & Val(MISReportFx.CommonFxn.GetValidationValue(10)) & ")' ", "") & " " _
                                     & " name='imgPODtlItemVisibility' id='imgPODtlItemVisibility' />"
                                End If
                                strAnchor = "<A class='questions' href='javascript:CallForm(" _
                                    & Chr(34) & "POI" & Chr(34) & ", " _
                                    & Chr(34) & dtTemp.Rows(i).Item("POItemHdrID") & Chr(34) & ", " _
                                    & Chr(34) & dtTemp.Rows(i).Item("POID") & Chr(34) & ", " _
                                    & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ")'>"
                                If blnShowSKUNo Then
                                    strValue &= strAnchor & Trim(strCustomerRefNo) & "</a>"
                                End If

                                If Trim(strVendorRefNo) <> "" And blnShowVendorRef Then strValue &= "<br />" & Trim(strVendorRefNo)
                                strValue &= "<br />" & IIf(IsItemRepeat, "Repeat", "New")
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' rowspan='" & (3 + IIf(blnShowItemRemarks, 1, 0) + IIf(blnShowPORemarks, 1, 0) + IIf(blnShowTnARow, 1, 0)) & "' align='left' valign='top' " _
                                    & " class='BorderTop BorderRight questext2'>" & strValue & "&nbsp;</td>")
                            End If


                            ' Item Description
                            If blnShowItemDescriptionColumn Then      '  If Not blnSKUWise And Val(arrParamString(73)) = 1 Then
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td wrap width='20%' rowspan='3' align='left' valign='top' " _
                                       & " class='BorderTop BorderRight questext2'>" & Trim(strItemDescr) & "&nbsp;</td>")
                            End If

                            ' Qty
                            If Val(arrParamString(68)) = 1 Then
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='2%' rowspan='" & (3 + IIf(blnShowItemRemarks, 1, 0) + IIf(blnShowPORemarks, 1, 0) + IIf(blnShowTnARow, 1, 0)) & "' align='right' valign='top' " _
                                    & " class='BorderTop BorderRight questext2'>&nbsp;" & Format(dblQty, "##,##0.##") & "</td>")
                            End If

                            ' Price
                            If Val(arrParamString(69)) = 1 Then
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='2%' rowspan='" & (3 + IIf(blnShowItemRemarks, 1, 0) + IIf(blnShowPORemarks, 1, 0) + IIf(blnShowTnARow, 1, 0)) & "' align='right' valign='top' " _
                                    & " class='BorderTop BorderRight questext2'>&nbsp;" & Format(dblPrice, "##,##0.####") & "</td>")
                            End If

                            ' Value
                            If Val(arrParamString(70)) = 1 Then
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='2%' rowspan='" & (3 + IIf(blnShowItemRemarks, 1, 0) + IIf(blnShowPORemarks, 1, 0) + IIf(blnShowTnARow, 1, 0)) & "' align='right' valign='top' " _
                                    & " class='BorderTop BorderRight questext2'>" & strCurr & "&nbsp;" & Format(dblValue, "##,##0.00") & "</td>")
                            End If

                            ' Ship Date / ConfirmDelDt
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='2%' align='left' valign='top' " _
                                & " class='BorderTop BorderRight questext2'>" & Trim(strShipDt1) & "&nbsp;</td>")

                            If blnShowShipToColumns Then
                                strValue = ShowShipToDetails(dtTemp.Rows(i))
                                If Trim(strValue) <> "" Then strStatus = strValue
                            End If

                            ' Status
                            If Val(arrParamString(74)) = 1 Then
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' rowspan='" & (3 + IIf(blnShowItemRemarks, 1, 0) + IIf(blnShowPORemarks, 1, 0) + IIf(blnShowTnARow, 1, 0)) & "' align='left' valign='top' " _
                                    & " class='BorderTop BorderRightSilver questext2'>" & Trim(strStatus) & "&nbsp;</td>")
                            End If
                            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                            ' -------------------------------------------------------------------------

                            ' ---- Print Details - Row 2 ----------------------------------------------
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                            ' PO Date
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='2%' align='left' valign='top' " _
                                & " class='" & IIf(strPOID = dtTemp.Rows(i).Item("POID"), "", "") & "BorderRight questext2'>" _
                                & IIf(strPOID = dtTemp.Rows(i).Item("POID") Or Val(arrParamString(66)) <> 1, "", Trim(strPODt)) & "&nbsp;</td>")

                            ' LatestDelDt / ExtendedDt
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='2%' align='left' valign='top' " _
                                & " class='BorderRight questext2'>" & Trim(strShipDt2) & "&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                            ' -------------------------------------------------------------------------

                            ' ---- Print Details - Row 3 ----------------------------------------------
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                            ' Receipt Date
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='2%' rowspan='" & (1 + IIf(blnShowItemRemarks, 1, 0) + IIf(blnShowPORemarks, 1, 0) + IIf(blnShowTnARow, 1, 0)) & "' align='left' valign='top' " _
                                & " class='" & IIf(strPOID = dtTemp.Rows(i).Item("POID"), "", "") & "BorderRight questext2'>" _
                                & IIf(strPOID = dtTemp.Rows(i).Item("POID"), "", Trim(strReceiptDt)) & "&nbsp;</td>")

                            ' Cancel Date
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='2%' rowspan='" & (1 + IIf(blnShowItemRemarks, 1, 0) + IIf(blnShowPORemarks, 1, 0) + IIf(blnShowTnARow, 1, 0)) & "' align='left' valign='top' " _
                                & " class='BorderRight questext2'>" & Trim(strShipDt3) & "&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                            ' -------------------------------------------------------------------------

                            ' ---- Print PO Item Remarks -  Row 4 -------------------------------------
                            If blnShowItemRemarks Then
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td wrap width='20%' align='left' valign='top' " _
                                    & " class='BorderRight " & IIf(Trim(strPOItemRemarks) = "", "", "BorderTop ") & "questext2'>" _
                                    & IIf(Trim(strPOItemRemarks) = "", "&nbsp;", "Item Remarks: " + Trim(strPOItemRemarks)) & "</td>")
                                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                            End If
                            ' -------------------------------------------------------------------------

                            ' ---- Print PO Remarks -  Row 5 ------------------------------------------
                            If blnShowPORemarks Then
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td wrap width='20%' align='left' valign='top' " _
                                    & " class='BorderRight " & IIf(Trim(strPORemarks) = "", "", "BorderTop ") & "questext2'>" _
                                    & IIf(Trim(strPORemarks) = "", "&nbsp;", "PO Remarks: " + Trim(strPORemarks)) & "</td>")
                                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                            End If
                            ' -------------------------------------------------------------------------

                            ' ---- Print TnA Details - Row 5 ------------------------------------------
                            If blnShowTnARow Then
                                strValue = GetTnAString(dtTemp.Rows(i))
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td wrap width='20%' align='left' valign='top' " _
                                    & " class='BorderRight " & IIf(Trim(strValue) = "", "", "BorderTop ") & "questext2'>" _
                                    & IIf(Trim(strValue) = "", "&nbsp;", Trim(strValue)) & "</td>")
                                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                            End If
                            ' -------------------------------------------------------------------------

                            strPOID = dtTemp.Rows(i).Item("POID")
                            intT4Count += 1

                            ' --- Skip Same PO Item Header Records ------------------------------------
                            strPOItemHdrID = dtTemp.Rows(i).Item("POItemHdrID")
                            Do While i < dtTemp.Rows.Count     ' Skip Same POItemHdrID
                                If strPOItemHdrID <> dtTemp.Rows(i).Item("POItemHdrID") Then Exit Do
                                i += 1
                            Loop
                            ' -------------------------------------------------------------------------
                        End While        ' Detail Loop

                        '' ---- Print Group 4 Footer - Totals --------------------------------------
                        If Val(arrParamString(75)) = 1 Then
                            If Trim(strGroupName4) <> "" And intT4Count > 1 And Val(arrParamString(68)) + Val(arrParamString(70)) > 0 Then
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;&nbsp;&nbsp;</td>")
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;&nbsp;&nbsp;</td>")
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;&nbsp;&nbsp;</td>")
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;&nbsp;&nbsp;</td>")

                                'Check For Sku No.
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='32%' colspan='" & (2 + intValueColumnCount1) & "' align='left' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>Sub Total for " & Trim(strGroupName4) & "&nbsp;</td>")
                                If Val(arrParamString(68)) = 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='right' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;" & IIf(dblT4Qty > 0, Format(dblT4Qty, "##,##0;(##,###)"), "") & "</td>")
                                If Val(arrParamString(69)) = 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='right' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;</td>")
                                If Val(arrParamString(70)) = 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='right' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;" & IIf(dblT4Forex > 0, Format(dblT4Forex, "##,##0.00;(##,###.00)"), "") & "</td>")
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='right' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;</td>")

                                If blnShowShipToColumns Then
                                    For k = 0 To dtCol.Rows.Count - 1
                                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='right' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;</td>")
                                    Next
                                End If

                                'Supress Final Status Column
                                If Val(arrParamString(74)) = 1 Then
                                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='right' valign='top' class='BorderTop BorderRightSilver " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;</td>")
                                End If

                                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                            End If
                        End If      ' End Supress Subtotal
                        intT3Count += intT4Count
                        ' -------------------------------------------------------------------------
                    Loop       ' Group 4 Loop
                    '' ---- Print Group 3 Footer - Totals --------------------------------------
                    If Val(arrParamString(75)) = 1 Then
                        If Trim(strGroupName3) <> "" And intT3Count > 1 And Val(arrParamString(68)) + Val(arrParamString(70)) > 0 Then
                            strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3)
                            strAnchor = GetAnchorString054(strGroupString)
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 2, "class='yellow'", "") & ">")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='34%' colspan='" & (3 + intValueColumnCount1) & "' align='left' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>Sub Total for " & Trim(strGroupName3) & "&nbsp;</td>")

                            If Val(arrParamString(68)) = 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='right' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;" & IIf(dblT3Qty > 0, Format(dblT3Qty, "##,##0;(##,###)"), "") & "</td>")
                            If Val(arrParamString(69)) = 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='right' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;</td>")
                            If Val(arrParamString(70)) = 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='right' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;" & IIf(dblT3Forex > 0, Format(dblT3Forex, "##,##0.00;(##,###.00)"), "") & "</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='right' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;</td>")
                            If blnShowShipToColumns Then
                                For k = 0 To dtCol.Rows.Count - 1
                                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='right' valign='top' class='BorderTop BorderRight " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;</td>")
                                Next
                            End If
                            ' Supress Final Status
                            If Val(arrParamString(74)) = 1 Then
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='right' valign='top' class='BorderTop BorderRightSilver " & IIf(intReportLevel > 2, "NinePX", "questext2") & " Bold'>&nbsp;</td>")
                            End If
                            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        End If
                    End If     'End supress Subtotal
                    intT2Count += 1
                    ' -------------------------------------------------------------------------
                End While       ' Group 3 Loop
                ' ---- Print Group 2 Footer - Totals --------------------------------------
                If Val(arrParamString(75)) = 1 Then
                    If Trim(strGroupName2) <> "" And intT2Count > 1 And Val(arrParamString(68)) + Val(arrParamString(70)) > 0 Then
                        strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2)
                        strAnchor = GetAnchorString054(strGroupString)
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel > 2, "", "class='yellow'") & ">")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2 Bold'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questext2 Bold'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' colspan='" & (4 + intValueColumnCount1) & "' align='left' valign='top' class='BorderTop BorderRight questext2 Bold'>Total for " & Trim(strGroupName2) & "&nbsp;</td>")

                        If Val(arrParamString(68)) = 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>&nbsp;" & IIf(dblT2Qty > 0, Format(dblT2Qty, "##,##0;(##,###)"), "") & "</td>")
                        If Val(arrParamString(69)) = 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>&nbsp;</td>")
                        If Val(arrParamString(70)) = 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>&nbsp;" & IIf(dblT2Forex > 0, Format(dblT2Forex, "##,##0.00;(##,###.00)"), "") & "</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>&nbsp;</td>")
                        If blnShowShipToColumns Then
                            For k = 0 To dtCol.Rows.Count - 1
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>&nbsp;</td>")
                            Next
                        End If
                        ' Supress Final Status
                        If Val(arrParamString(74)) = 1 Then
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='right' valign='top' class='BorderTop BorderRightSilver questext2 Bold'>&nbsp;</td>")
                        End If
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                    End If
                End If     'end Supress Total
                intT1Count += 1
                ' -------------------------------------------------------------------------
            Loop       ' Group 2 Loop
            ' ---- Print Group 1 Footer - Totals --------------------------------------
            If Val(arrParamString(75)) = 1 Then
                If Trim(strGroupName1) <> "" And intT1Count > 1 And Val(arrParamString(68)) + Val(arrParamString(70)) > 0 Then
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1)
                    strAnchor = GetAnchorString054(strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2 Bold'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='38%' colspan='" & (5 + intValueColumnCount1) & "' align='left' valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & "Total for " & Trim(strGroupName1) & "</a>&nbsp;</td>")

                    If Val(arrParamString(68)) = 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>&nbsp;" & IIf(dblT1Qty > 0, Format(dblT1Qty, "##,##0;(##,###)"), "") & "</td>")
                    If Val(arrParamString(69)) = 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>&nbsp;</td>")
                    If Val(arrParamString(70)) = 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>&nbsp;" & IIf(dblT1Forex > 0, Format(dblT1Forex, "##,##0.00;(##,###.00)"), "") & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>&nbsp;</td>")
                    If blnShowShipToColumns Then
                        For k = 0 To dtCol.Rows.Count - 1
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='right' valign='top' class='BorderTop BorderRight questext2 Bold'>&nbsp;</td>")
                        Next
                    End If
                    ' Supress Final Status
                    If Val(arrParamString(74)) = 1 Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='right' valign='top' class='BorderTop BorderRightSilver questext2 Bold'>&nbsp;</td>")
                    End If
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                End If
                ' -------------------------------------------------------------------------
            End If      'Supress Total
        End While       ' Group Loop

        ' ---- Print Summary - Grand Totals ---------------------------------------
        ' If Commented as to enable users to be able to drill-down on all Values
        ' If Val(arrParamString(68)) + Val(arrParamString(70)) > 0 Then 
        strAnchor = GetAnchorString054("")
        If Val(arrParamString(76)) = 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='40%' colspan='" & (6 + intValueColumnCount1) & "' align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & strAnchor & "Grand Total</a>&nbsp;</td>")

            If Val(arrParamString(68)) = 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRight questext2 Bold'>&nbsp;" & IIf(dblGForex > 0, Format(dblGQty, "##,##0;(##,###)"), "") & "</td>")
            If Val(arrParamString(69)) = 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRight questext2 Bold'>&nbsp;</td>")
            If Val(arrParamString(70)) = 1 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRight questext2 Bold'>&nbsp;" & IIf(dblGForex > 0, Format(dblGForex, "##,##0.00;(##,###.00)"), "") & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>&nbsp;</td>")
            If blnShowShipToColumns Then
                For k = 0 To dtCol.Rows.Count - 1
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>&nbsp;</td>")
                Next
            End If

            ' Supress Final Status
            If Val(arrParamString(74)) = 1 Then
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>&nbsp;</td>")
            End If
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            ' End If
            ' -------------------------------------------------------------------------
        Else
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='" & intTotalColumns & "'align='right' valign='top' class='BorderTopSilver '>&nbsp;</td>")
        End If ' Supress Grand Total
        MISReportFx.PutValue(MISReportFx.OpenMode, "</table><br /><br /><br />")

    End Sub
    Public Sub FormatReportColumn(ByVal intMode As Integer)
        Dim intColLoop As Integer
        Dim strValue, strValue2, strColumnHeading As String
        Dim strDisplayColumnCaption As String

        strColumnHeading = "" : strDisplayColumnCaption = ""

        If Trim(strXCaption(0)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(2))
        If Trim(strGroup4Caption) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strGroup4Caption)


        blnShowSKUNo = Val(arrParamString(72)) > 0
        blnShowVendorRef = Val(arrParamString(67)) > 0

        Select Case Val(arrParamString(37))
            Case 1              ' Shipped
                strValue = "Shipped"
            Case 2              ' Order
                strValue = "Order"
            Case Else           ' Balance To Ship
                strValue = "Balance to Ship"
        End Select
        Select Case Val(arrParamString(38))
            Case 11              ' Quantites
                strValue2 = "Quantites - " & strValue
            Case 21, 22              ' Final Inspection
                strValue2 = "Final Inspection - Date & Quantites"
            Case 26, 27              ' Final Inspection + Penalties
                strValue2 = "Final Inspection - Date, Quantites & Discounts"
            Case 31              ' Shipment Details
                strValue2 = "Shipment Details - Date & Quantites"
            Case 41              ' Shipment Details + Penalties
                strValue2 = "Shipment Details - Date, Value & Discounts"
            Case Else           ' None
                strValue2 = ""
        End Select
        intValueColumnCount1 = 0

        If Not blnShowSKUNo And Not blnShowVendorRef Then
            intValueColumnCount1 = IIf(blnSKUWise, 0, 1)
        ElseIf blnShowSKUNo Or blnShowVendorRef Then
            intValueColumnCount1 = IIf(blnSKUWise, 0, 2)
        End If

        'Check For Item Description
        If Val(arrParamString(73)) = 0 Then
            If intValueColumnCount1 > 0 Then
                intValueColumnCount1 = intValueColumnCount1 - 1
            End If
        End If

        MISReportFx.PutValue(intMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
        MISReportFx.PutValue(intMode, "<tr>")
        intTotalColumns = 6 + intValueColumnCount1
        MISReportFx.PutValue(intMode, "<td colspan='" & (6 + intValueColumnCount1) & "' width='40%' align='center' valign='middle' class='silver BorderLeftSilver BorderTopSilver BorderRightWhite questext2 Bold'>")
        MISReportFx.PutValue(intMode, "<big>" & strColumnHeading & "</big></td>")

        intValueColumnCount = 0
        If Val(arrParamString(68)) = 1 Then
            intValueColumnCount += 1
            intTotalColumns += 1
        End If

        If Val(arrParamString(69)) = 1 Then
            intValueColumnCount += 1
            intTotalColumns += 1
        End If

        If Val(arrParamString(70)) = 1 Then
            intValueColumnCount += 1
            intTotalColumns += 1
        End If

        If intValueColumnCount > 0 Then
            Select Case (Val(arrParamString(37)))
                Case 1
                    strDisplayColumnCaption = "Shipped"
                Case 2
                    strDisplayColumnCaption = "Order"
                Case Else
                    strDisplayColumnCaption = "Balance to Ship"
            End Select
            MISReportFx.PutValue(intMode, "<td width='6%' colspan='" & intValueColumnCount & "' align='center' valign='middle' class='silver BorderTopSilver BorderRightWhite questext2 Bold'>" & strDisplayColumnCaption & "</td>")
        End If

        MISReportFx.PutValue(intMode, "<td width='2%' align='center' valign='middle' class='silver BorderTopSilver " & IIf(Val(arrParamString(74)) = 0 And Not blnShowShipToColumns, "BorderRightSilver", "BorderRightWhite") & " questext2 Bold'>" & IIf(Val(arrParamString(37)) = 1, "Shipped On", Trim(MISReportFx.CommonFxn.CodeGenerationLogic.GetFieldCaption(MISReportFx.CaptionConfigPrefix & "21"))) & " </td>")
        intTotalColumns += 1
        If blnShowShipToColumns Then
            MISReportFx.PutValue(intMode, "<td width='6%' colspan='" & dtCol.Rows.Count & "' align='center' valign='middle' class='silver BorderTopSilver " & IIf(Val(arrParamString(74)) = 1, "BorderRightWhite", "BorderRightSilver") & " questext2 Bold'>" & strValue2 & "</td>")
            intTotalColumns += dtCol.Rows.Count
        End If
        If Val(arrParamString(74)) = 1 Then
            MISReportFx.PutValue(intMode, "<td width='2%' rowspan='3' align='center' valign='middle' class='silver BorderTopSilver BorderRightSilver questext2 Bold'> Status</td>")
            intTotalColumns += 1
        End If

        MISReportFx.PutValue(intMode, "</tr>")

        ' Row 2
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td nowrap colspan='4' width='6%' align='center' valign='middle' class='silver BorderLeftSilver BorderRightWhite questext2 Bold'>&nbsp;</td>")
        MISReportFx.PutValue(intMode, "<td nowrap width='2%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>PO No.</td>")
        MISReportFx.PutValue(intMode, "<td nowrap width='10%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Vendor</td>")
        If blnShowSKUNo Or blnShowVendorRef Then
            If Not blnSKUWise Then MISReportFx.PutValue(intMode, "<td width='2%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>" & IIf(blnShowSKUNo, Trim(MISReportFx.CommonFxn.CodeGenerationLogic.GetFieldCaption(MISReportFx.CaptionConfigPrefix & "32")), "&nbsp;") & "</td>")
        End If

        If Val(arrParamString(73)) = 1 Then
            If Not blnSKUWise Then MISReportFx.PutValue(intMode, "<td nowrap width='20%' rowspan='2' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Item Description</td>")
        End If
        If Val(arrParamString(68)) = 1 Then MISReportFx.PutValue(intMode, "<td nowrap width='2%' rowspan='2' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Qty</td>")
        If Val(arrParamString(69)) = 1 Then MISReportFx.PutValue(intMode, "<td nowrap width='2%' rowspan='2' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Price</td>")
        If Val(arrParamString(70)) = 1 Then MISReportFx.PutValue(intMode, "<td nowrap width='2%' rowspan='2' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Value</td>")

        'MISReportFx.PutValue(intMode, "<td npwrap width='2%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>" & IIf(Val(arrParamString(37)) = 1, "Latest<br />Delivery", "Date of<br />" & Trim(MISReportFx.CommonFxn.CodeGenerationLogic.GetFieldCaption(MISReportFx.CaptionConfigPrefix & "28"))) & "</td>")
        'MISReportFx.PutValue(intMode, "<td nowrap width='2%' align='center' valign='middle' class='silver BorderTopWhite " & IIf(Val(arrParamString(74)) = 0 And Not blnShowShipToColumns, "BorderRightSilver", "BorderRightWhite") & " questext2 Bold'>" & IIf(Val(arrParamString(37)) = 1, IIf(Val(arrParamString(62)) = 1, "Date of <br/>" & Trim(MISReportFx.CommonFxn.CodeGenerationLogic.GetFieldCaption(MISReportFx.CaptionConfigPrefix & "28")) & "", "&nbsp;"), "Date of<br />" & Trim(MISReportFx.CommonFxn.CodeGenerationLogic.GetFieldCaption(MISReportFx.CaptionConfigPrefix & "28"))) & "</td>")
        MISReportFx.PutValue(intMode, "<td nowrap width='2%' align='center' valign='middle' class='silver BorderTopWhite " & IIf(Val(arrParamString(74)) = 0 And Not blnShowShipToColumns, "BorderRightSilver", "BorderRightWhite") & " questext2 Bold'>" & IIf(Val(arrParamString(37)) = 1, IIf(Val(arrParamString(62)) = 1, "Date of <br/>" & Trim(MISReportFx.CommonFxn.CodeGenerationLogic.GetFieldCaption(MISReportFx.CaptionConfigPrefix & "28")) & "", "&nbsp;"), IIf(Val(arrParamString(62)) = 1, "Date of<br />" & Trim(MISReportFx.CommonFxn.CodeGenerationLogic.GetFieldCaption(MISReportFx.CaptionConfigPrefix & "28")), "&nbsp;")) & "</td>")

        strValue = ""
        If blnShowShipToColumns Then
            For intColLoop = 0 To dtCol.Rows.Count - 1
                If intColLoop = dtCol.Rows.Count - 1 And Val(arrParamString(74)) = 0 Then
                    strValue = "BorderRightSilver"
                Else
                    strValue = "BorderRightWhite"
                End If
                MISReportFx.PutValue(intMode, "<td width='2%' rowspan='2' align='center' valign='middle' class='silver BorderTopWhite " & strValue & " questext2 Bold'>" & IIf(Trim(dtCol.Rows(intColLoop).Item("ShipToName")) = "", "-", Trim(dtCol.Rows(intColLoop).Item("ShipToName"))) & "</td>")
            Next
        End If

        ' Row 3
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td nowrap colspan='4' width='6%' align='center' valign='middle' class='silver BorderLeftSilver BorderRightWhite questext2 Bold'>&nbsp;</td>")
        MISReportFx.PutValue(intMode, "<td nowrap width='2%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>Date</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>" & IIf(Val(arrParamString(63)) = 1, "Department", "&nbsp;") & "</td>")

        strValue = ""

        If blnShowSKUNo Or blnShowVendorRef Then
            If Val(arrParamString(67)) = 1 Then
                strValue = Trim(MISReportFx.CommonFxn.CodeGenerationLogic.GetFieldCaption(MISReportFx.CaptionConfigPrefix & "33"))
            Else : strValue = "&nbsp;"
            End If
            If Not blnSKUWise Then MISReportFx.PutValue(intMode, "<td width='2%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'>" & strValue & "</td>")

        End If
        MISReportFx.PutValue(intMode, "<td width='2%' align='center' valign='middle' class='silver BorderTopWhite " & IIf(Val(arrParamString(74)) = 0 And Not blnShowShipToColumns, "BorderRightSilver", "BorderRightWhite") & " questext2 Bold'>" & Trim(MISReportFx.CommonFxn.CodeGenerationLogic.GetFieldCaption(MISReportFx.CaptionConfigPrefix & "22")) & "</td>")


    End Sub
    Private Function GetAnchorString054(ByVal ReplaceStringValue As String) As String
        Dim strAnchorString, strDrillParamInfo, strDrillParamText, strDrillFullText As String

        If MISReportFx.OpenMode > 5 Then Return ""

        ' ---- Initialize Values for Drill ----------------------------------------
        strDrillParamInfo = "" : strDrillParamText = "" : strDrillFullText = ""
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        If Val(strXValueIdx(0)) < 1 And Val(strXValueIdx(1)) < 1 Then
            ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") _
                & "33~" & strXValueIdx(2) & "|34~$$NEXTLEVEL$$"
        ElseIf Val(strXValueIdx(0)) < 1 Then
            ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") _
                & "33~" & strXValueIdx(1) & "|34~" & strXValueIdx(2) & "|35~$$NEXTLEVEL$$"
        Else
            Return ""
        End If
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & "0" & Chr(34) & ", " _
             & Chr(34) & "MIS054" & Chr(34) & ", " _
             & Chr(34) & IIf(Val(MISReportFx.POTypes) = 900012, "302073000", "401029000") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamInfo, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillFullText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strRowDataString, "#", "%23"), "&", "%26") & Chr(34) & ")'>"
        ' -------------------------------------------------------------------------

        Return strAnchorString
    End Function
    Private Function ShowShipToDetails(ByVal drPOItem As DataRow) As String
        Dim strQry, strSelect, strJoin, strCellValue As String
        Dim dblShipToQty As Double
        Dim drShip() As DataRow
        Dim IsBreakUp As Boolean

        IsBreakUp = Val(arrParamString(38)) = 22 Or Val(arrParamString(38)) = 27

        If Val(arrParamString(38)) > 20 And Val(arrParamString(38)) < 30 Then              ' Final Inspection
            strJoin = " Left Join ( " & _
                " 	Select " & IIf(IsBreakUp, "QRHdr.InspectionDt", "Max(QRHdr.InspectionDt)") & " As InspectionDt, " & _
                " 		" & IIf(IsBreakUp, "QRHdr.pRowID", "Max(QRHdr.pRowID)") & " As QRHdrID, " & _
                " 		POItemDtl.POItemHdrID, QRShp.ShipToID, Sum(QRShp.AcceptedQty/POItemDtl.QtySet) As AcceptedQty " & _
                " 		From POItemDtl " & _
                " 		Inner Join QRPOItemDtl QRDtl on QRDtl.POItemDtlRowID = POItemDtl.pRowID " & _
                " 		Inner Join QRFeedbackHdr QRHdr on QRHdr.pRowID = QRDtl.QRHdrID And QRHdr.Status in ('40','45','50') And QRHdr.ActivityID = 'SYS0000003' " & _
                " 		Inner Join (Select QRShp.QRPOItemDtlID, QRShp.ShipTOID, QRShp.AcceptedQty From QRPOItemShipToDtl QRShp  " & _
                " 			            UNION " & _
                " 			        Select QRShpSz.QRPOItemDtlID, QRShpSz.ShipTOID, QRShpSz.AcceptedQty From QRPOItemShipToSizeDtl QRShpSz" & _
                " 			       ) QRShp on QRShp.QRPOItemDtlID = QRDtl.pRowID " & _
                " Where 1=1 Group by " & IIf(IsBreakUp, "QRHdr.InspectionDt,QRHdr.pRowID,", "") & " POItemDtl.POItemHdrID, QRShp.ShipToID " & _
                " ) t on t.POItemHdrID = POShip.POItemHdrID And t.ShipToID = POShip.ShipToID "
            strSelect = "ISNULL(t.AcceptedQty,0) as InspectedQty, t.InspectionDt As InspectionDt, t.QRHdrID, "
        Else
            strJoin = "" : strSelect = "0 as InspectedQty, Convert(datetime,null) As InspectionDt, "
        End If

        ' -- Build Query ---------------------------------------------------
        strQry = " Select POShip.ShipToID, POShip.OrderQty, POShip.ShippedQty, POShip.ShippedValue, " & _
            " " & strSelect & " POShip.ShipDt " & _
            " From POItemHdrShipToDtl POShip " & strJoin & " " & _
            " Where POShip.POItemHdrID = '" & drPOItem.Item("POItemHdrID") & "' "
        ds = MISReportFx.CommonFxn.GetData(strQry)
        ' ------------------------------------------------------------------

        Dim intColLoop, intRowLoop, intQRDelayDays, intDelayDays, intDelayedPorts As Integer
        Dim strCellBorder, strQRAnchor As String
        Dim dblInspectedQty As Double
        strCellBorder = "" : intDelayedPorts = 0 : dblInspectedQty = 0

        ' Dim intDelayDays > 0 As Boolean
        For intColLoop = 0 To dtCol.Rows.Count - 1
            strCellValue = "" : intDelayDays = 0
            drShip = ds.Tables(0).Select("ShipToID = '" & dtCol.Rows(intColLoop).Item("ShipToID") & "'", "InspectionDt")

            If drShip.Length > 0 Then
                Select Case Val(arrParamString(38))
                    Case 11              ' Quantites
                        Select Case Val(arrParamString(37))
                            Case 1              ' Shipped
                                dblShipToQty = drShip(0).Item("ShippedQty")
                            Case 2              ' Order
                                dblShipToQty = drShip(0).Item("OrderQty")
                            Case Else           ' Balance To Ship
                                dblShipToQty = drShip(0).Item("OrderQty") - drShip(0).Item("ShippedQty")
                        End Select
                        If dblShipToQty > 0 Then strCellValue = Format(dblShipToQty, "##,##0.##")
                        '' Case 21              ' Final Inspection
                    Case 21, 26              ' Final Inspection
                        If Not IsDBNull(drPOItem.Item("LatestDelDt")) And Not IsDBNull(drShip(0).Item("InspectionDt")) Then
                            intDelayDays = DateDiff(DateInterval.Day, drPOItem.Item("LatestDelDt"), drShip(0).Item("InspectionDt"))
                        End If
                        strCellValue = IIf(intDelayDays > 0, "<span class='ErrorMessage'>", "") _
                            & Mid(MISReportFx.CommonFxn.DateCheck.DateToString(drShip(0).Item("InspectionDt"), MISReportFx.DateFormat, True, False), 1, 6) _
                            & IIf(intDelayDays > 0, "</span>", "")
                        If drShip(0).Item("InspectedQty") > 0 Then strCellValue &= "<br /><br />" & Format(drShip(0).Item("InspectedQty"), "##,##0.##")
                        If Val(arrParamString(38)) = 26 Then
                            strCellValue &= GetDelayPenality(drPOItem, intDelayDays)
                        End If
                        dblInspectedQty += Val(drShip(0).Item("InspectedQty"))
                        If intDelayDays > 0 Then intDelayedPorts += 1

                    Case 22, 27              ' Final Inspection
                        For intRowLoop = 0 To drShip.Length - 1
                            intQRDelayDays = 0
                            If Not IsDBNull(drPOItem.Item("LatestDelDt")) And Not IsDBNull(drShip(intRowLoop).Item("InspectionDt")) Then
                                intQRDelayDays = DateDiff(DateInterval.Day, drPOItem.Item("LatestDelDt"), drShip(intRowLoop).Item("InspectionDt"))
                            End If
                            strQRAnchor = "<a class='" & IIf(intQRDelayDays > 0, "ErrorMessage", "questions") & "' " _
                                & " href='javascript:javascript:jsCallMasterForm(" _
                                & Chr(34) & "QRE" & Chr(34) & ", " & Chr(34) & Trim(drShip(intRowLoop).Item("QRHdrID")) & Chr(34) & ", " _
                                & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & "0" & Chr(34) & ")' >"

                            strCellValue &= IIf(Trim(strCellValue) = "", "", "<br />") & strQRAnchor _
                                & Mid(MISReportFx.CommonFxn.DateCheck.DateToString(drShip(intRowLoop).Item("InspectionDt"), MISReportFx.DateFormat, True, False), 1, 6)
                            If drShip(intRowLoop).Item("InspectedQty") > 0 Then strCellValue &= "<br />" & Format(drShip(intRowLoop).Item("InspectedQty"), "##,##0.##")
                            strCellValue &= "</a>"
                            dblInspectedQty += Val(drShip(intRowLoop).Item("InspectedQty"))
                            If intQRDelayDays > intDelayDays Then intDelayDays = intDelayDays
                        Next
                        If Val(arrParamString(38)) = 27 Then
                            strCellValue &= GetDelayPenality(drPOItem, intDelayDays)
                        End If
                        If intDelayDays > 0 Then intDelayedPorts += 1

                    Case 31              ' Shipment Details
                        If Not IsDBNull(drPOItem.Item("LatestDelDt")) And Not IsDBNull(drShip(0).Item("ShipDt")) Then
                            intDelayDays = DateDiff(DateInterval.Day, drPOItem.Item("LatestDelDt"), drShip(0).Item("ShipDt"))
                        End If
                        strCellValue = IIf(intDelayDays > 0, "<span class='ErrorMessage'>", "") _
                            & Mid(MISReportFx.CommonFxn.DateCheck.DateToString(drShip(0).Item("ShipDt"), MISReportFx.DateFormat, True, False), 1, 6) _
                            & IIf(intDelayDays > 0, "</span>", "")
                        If drShip(0).Item("ShippedQty") > 0 Then strCellValue &= "<br /><br />" & Format(drShip(0).Item("ShippedQty"), "##,##0.##")
                    Case 41              ' Shipment Penalty
                        If Not IsDBNull(drPOItem.Item("LatestDelDt")) And Not IsDBNull(drShip(0).Item("ShipDt")) Then
                            intDelayDays = DateDiff(DateInterval.Day, drPOItem.Item("LatestDelDt"), drShip(0).Item("ShipDt"))
                        End If
                        strCellValue = IIf(intDelayDays > 0, "<span class='ErrorMessage'>", "") _
                            & Mid(MISReportFx.CommonFxn.DateCheck.DateToString(drShip(0).Item("ShipDt"), MISReportFx.DateFormat, True, False), 1, 6) _
                            & IIf(intDelayDays > 0, "</span>", "")
                        If drShip(0).Item("ShippedValue") > 0 Then strCellValue &= "<br />" & Trim(drPOItem.Item("CurrSymbol")) & " " & Format(drShip(0).Item("ShippedValue"), "##,##0.##")
                        strCellValue &= GetDelayPenality(drPOItem, intDelayDays)
                        ' If intDelayDays > 0 And drPOItem.Item("PenaltyPage") > 0 Then strCellValue &= "<br /><span class='ErrorMessage'>" & Format(drPOItem.Item("PenaltyPage"), "#0.##") & "%</span>"
                End Select
            End If
            If Trim(strCellValue) = "" Then strCellValue = "&nbsp;"

            'To set Cell Border if Status is Not Selected
            If intColLoop = dtCol.Rows.Count - 1 And Val(arrParamString(74)) = 0 Then
                strCellBorder = "BorderRightSilver"
            Else
                strCellBorder = "BorderRight"
            End If
            '---------------------------------------------
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap width='2%' rowspan='" & (3 + IIf(blnShowTnARow, 1, 0)) & "' " _
                & " align='" & IIf(Val(arrParamString(38)) = 11, "right", "center") & "' valign='top' " _
                & " class='BorderTop " & strCellBorder & " questext2'>" & strCellValue & "</td>")
        Next


        ' ----- Build Inspection Status ---------------------------------------------------
        strCellValue = ""
        If Val(arrParamString(38)) > 20 And Val(arrParamString(38)) < 30 Then              ' Final Inspection
            If intDelayedPorts > 0 Then strCellValue &= "Delayed "
            If drPOItem.Item("POStatus") >= 50 Or drPOItem.Item("POStatus") < 70 Then
                If dblInspectedQty > 0 Then
                    strCellValue &= IIf(dblInspectedQty < drPOItem.Item("OrderQty"), "Short ", "") & "Cleared"
                Else : strCellValue &= "Cancelled"
                End If
            Else
                If dblInspectedQty > 0 Then
                    strCellValue &= IIf(dblInspectedQty < drPOItem.Item("OrderQty"), "Part ", "") & "Cleared"
                End If
            End If
        End If
        ' ---------------------------------------------------------------------------------

        Return strCellValue
    End Function
    Private Function GetTnAString(ByVal drPOItem As DataRow) As String
        If Not blnShowTnARow Then Return ""

        Dim intColLoop As Integer
        Dim strQry, strTnAString, strCellValue As String
        Dim IsPending As Boolean

        ' -- Build Query ---------------------------------------------------
        strTnAString = "'" & IIf(Trim(MISReportFx.CommonFxn.Company.Company.Item("POActSYR10")) <> "", Trim(MISReportFx.CommonFxn.Company.Company.Item("POActSYR10")), "SYR0000010") & "', " _
            & "'" & IIf(Trim(MISReportFx.CommonFxn.Company.Company.Item("POActSYS01")) <> "", Trim(MISReportFx.CommonFxn.Company.Company.Item("POActSYS01")), "SYS0000001") & "', " _
            & "'" & IIf(Trim(MISReportFx.CommonFxn.Company.Company.Item("POActSYS02")) <> "", Trim(MISReportFx.CommonFxn.Company.Company.Item("POActSYS02")), "SYS0000002") & "', "

        strQry = " Select POTnA.ActivityID, ActivityDescr = (Case gdActivity.Abbrv When '' Then gdActivity.MainDescr Else gdActivity.Abbrv End), " & _
            " Min(POTnA.EstimatedDt) As TargetDt, Max(ActualDt) As ActualDt, " & _
            " DateDiff(dd, Min(POTnA.EstimatedDt), ISNULL(Max(ActualDt),getdate())) As IsDelayed " & _
            " From POItemDtl " & _
            " Inner Join POTnA on POTnA.POItemDtlRowID = POItemDtl.pRowID And POTnA.ActivityID in (" & strTnAString & " 'SYS0000003')" & _
            " Inner Join GenMst gdActivity on gdActivity.pGenRowID = POTnA.ActivityID " & _
            " Where POItemDtl.POItemHdrID = '" & drPOItem.Item("POItemHdrID") & "' " & _
            " Group by POTnA.ActivityID, (Case gdActivity.Abbrv When '' Then gdActivity.MainDescr Else gdActivity.Abbrv End) " & _
            " Order by POTnA.ActivityID "
        ds = MISReportFx.CommonFxn.GetData(strQry)
        ' ------------------------------------------------------------------

        strTnAString = ""
        For intColLoop = 0 To ds.Tables(0).Rows.Count - 1
            IsPending = False
            If Not IsDBNull(ds.Tables(0).Rows(intColLoop).Item("ActualDt")) Then
                strCellValue = Mid(MISReportFx.CommonFxn.DateCheck.DateToString(ds.Tables(0).Rows(intColLoop).Item("ActualDt"), MISReportFx.DateFormat, True, False), 1, 6)
            ElseIf Not IsDBNull(ds.Tables(0).Rows(intColLoop).Item("TargetDt")) Then
                IsPending = True
                strCellValue = Mid(MISReportFx.CommonFxn.DateCheck.DateToString(ds.Tables(0).Rows(intColLoop).Item("TargetDt"), MISReportFx.DateFormat, True, False), 1, 6)
            Else : strCellValue = Replace(Space(8), Space(1), "&nbsp;")
            End If
            strTnAString &= IIf(Trim(strTnAString) = "", "", ";&nbsp;&nbsp;") _
                & "<span " & IIf(ds.Tables(0).Rows(intColLoop).Item("IsDelayed") > 0, "class='ErrorMessage'", "") & ">" _
                & IIf(IsPending, "<img src=' " & MISReportFx.FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.Hourglass) & "' />", "") _
                & Trim(ds.Tables(0).Rows(intColLoop).Item("ActivityDescr")) _
                & ":&nbsp;" & strCellValue & "</span>"
        Next

        Return strTnAString
    End Function
    Private Function GetDelayPenality(ByVal drPOItem As DataRow, ByVal intDelayDays As Integer) As String
        Dim dsTemp As DataSet
        If intDelayDays <= 0 Then Return ""
        '  Return "<br /><span class='ErrorMessage'>" & Format(intDelayDays, "#0") & " days</span>"

        Dim strQuery As String
        Dim strvalue As String

        strQuery = "Select Top 1 PenaltyPage " & _
            " From AssoDelayPenalties " & _
            " Where AssoID = '" & Trim(drPOItem.Item("CustomerID")) & "' " & _
            "       And (PenaltySlab >= " & intDelayDays & " Or PenaltySymbol = '>') " & _
            " Order by PenaltySymbol, PenaltySlab "
        dsTemp = MISReportFx.CommonFxn.GetData(strQuery)
        If dsTemp.Tables(0).Rows.Count < 1 Then Return ""
        If dsTemp.Tables(0).Rows(0).Item("PenaltyPage") <= 0 Then Return ""

        strvalue = "<br /><span class='ErrorMessage'>" & Format(dsTemp.Tables(0).Rows(0).Item("PenaltyPage"), "#0.##") & "%</span>"
        If intDelayDays > 0 Then
            strvalue &= "<br /><span class='ErrorMessage'>" & Format(intDelayDays, "#0.##") & "</span>"
        End If
        GetDelayPenality = Trim(strvalue)

    End Function
#End Region

#Region " Build Query "
    Public Function GeneratePODetailQuery() As String
        Dim strQuery, strDateField As String

        strDateField = "" : strGroup4Caption = ""
        ' -- Date Field ----------------------------------------------------
        Select Case Val(arrParamString(36))
            Case 1          ' Order Booking - Receipt Period
                strDateField = "ISNULL(POHdr.BuyerPODt, ISNULL(POHdr.ReciptDate, POHdr.recAddDt))"
                strGroup4Caption = "Order Booking"
            Case 6          ' SKU wise
                strGroup4Caption = Trim(MISReportFx.CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~32"))
            Case 11         ' Original Delivery Date
                strDateField = "POItemHdr.ConfirmDelDt"
                strGroup4Caption = "Delivery Target"
            Case 12         ' Latest Delivery Date
                strDateField = "ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)"
                strGroup4Caption = "Latest Delivery"
            Case 31         ' Ship Date
                strDateField = "POItemHdr.ShipDt"
                strGroup4Caption = "Ship"
        End Select
        ' -----------------------------------------------------------------

        ' -- Currency Conversion -------------------------------------------
        strJoinON &= " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'') " & _
            " 	And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
            " 			Where gdCurr1.GenRowID = gdCurr.GenRowID " & _
            "               And " & IIf(Val(arrParamString(30)) = 2, "gdCurr.ConvINR", "gdCurr.ConvUS") & " > 0 " & _
            "               And gdCurr1.ConvDate <= " & IIf(Trim(strDateField) <> "", strDateField, "ISNULL(POItemHdr.ShipDt,ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt))") & " " & _
            "           Order by ConvDate Desc) "
        ' ------------------------------------------------------------------

        ' -- Build Query ---------------------------------------------------
        strQuery = " Select POHdr.pRowID As POID, POItemHdr.pRowID As POItemHdrID, POItemHdr.HotStatus, " & _
            " " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, "
        If Trim(strDateField) <> "" Then
            strQuery &= " ISNULL(Convert(varchar(10), DatePart(yy, " & strDateField & ") * 100) + DatePart(mm, " & strDateField & "),'') As GroupID4, " & _
                " ISNULL(Convert(varchar(3), " & strDateField & ", 109) +' '+ STR(DatePart(yy, " & strDateField & "),4),'') As GroupName4, "
        ElseIf blnSKUWise Then
            strQuery &= " GroupID4 = (Case POItemHdr.CustomerItemRef When '' Then ISNULL(gdItem.ItemNo,'') Else POItemHdr.CustomerItemRef End), " & _
                " GroupName4 = (Case POItemHdr.CustomerItemRef When '' Then ISNULL(gdItem.ItemNo,'') Else POItemHdr.CustomerItemRef End), "
        Else
            strQuery &= " '' As GroupID4, '' As GroupName4, "
        End If
        strQuery &= " POHdr.IIPoNo, POHdr.ReciptDate, POHdr.BuyerPONo + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS BuyerPONo, " & _
            "  POHdr.BuyerPODt, POStatus =  dbo.fnPOItemStatus(POHdr.Status, POItemHdr.Status, " & IIf(MISReportFx.IsPOApprovalEnabled, 1, 0) & "), " & _
            " " & _
            " IsItemRepeat = (Case When POItemHdr.ItemRepeat is not null Then POItemHdr.ItemRepeat Else dbo.IsSKURepeat(POItemHdr.pRowID) End), " & _
            " POHdr.PORemarks, POItemHdr.Remarks as POItemRemarks, " & _
            " POHdr.CustomerID, ISNULL(Ven.DisplayName,'') as VendorName, ISNULL(gdDept.MainDescr,'') as DeptName, " & _
            " POItemHdr.ItemSet, POItemHdr.CustomerItemRef, POItemHdr.CustomerItemRef2, POItemHdr.VendorItemRef, " & _
            " ISNULL(gdItem.ItemBriefDescr,'') As ItemBriefDescr, ISNULL(gdItem.IntroCode,'') As IntroCode, ISNULL(gdItem.IntroCode2,'') As IntroCode2, " & _
            " POItemHdr.CustomerItemDescr, ISNULL(gdItem.ItemNo,'') As ItemNo, ISNULL(gdItem.ItemDescr,'') As ItemDescr, " & _
            " ISNULL(gdColor.MainDescr,'') As ColorDescr, " & _
            " ISNULL(gdTheme.MainDescr,'') As ThemeDescr, ISNULL(gdSeason.MainDescr,'') As SeasonDescr, " & _
            " POItemHdr.Qty as OrderQty, ISNULL(POItemHdr.AvgPrice,POItemHdr.Price) as OrderPrice, " & _
            " POItemHdr.ShippedQty as ShippedQty, POItemHdr.ShippedValue as ShippedValue, " & _
            " POItemHdr.DeliveryDt, POItemHdr.ConfirmDelDt, POItemHdr.ExtendedDt, " & _
            " ISNULL(POItemHdr.ExtendedDt, POItemHdr.ConfirmDelDt) As LatestDelDt, POItemHdr.ShipDt, getdate() as sysDt, " & _
            " IsDelayed = (Case When DateDiff(dd, ISNULL(POItemHdr.ExtendedDt, POItemHdr.ConfirmDelDt), ISNULL(POItemHdr.ShipDt,getdate())) <= 0 Then 0 Else 1 End), " & _
            " cust.PenaltyPage, ISNULL(gdCurr.ConvUS,1) As ValueDiv, ISNULL(gdCurrency.Abbrv,'') As CurrSymbol " & _
            " From POHdr " & _
            " Inner Join POItemHdr on POItemHdr.POID = POHdr.pRowID " & _
            " " & strJoinON & " " & _
            " Left Join GenMst gdCurrency on gdCurrency.pGenRowID = POHdr.CurrencyID " & _
            " Left Join ItemMst gdItem on gdItem.pRowID = POItemHdr.ItemID " & _
            " Left Join GenMst gdColor on gdColor.pGenRowID = POItemHdr.ColorID " & _
            " Left join GenMst gdTheme On gdTheme.pGenRowID = gdItem.ThemeID And gdTheme.GenID = '007' " & _
            " Inner Join AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
            " Inner Join AssoHeader Ven On Ven.pRowID = POHdr.VendorID " & _
            " Left Join AssoDepartment AssoDept on AssoDept.AssoID = POHdr.CustomerID and AssoDept.pRowID = POHdr.DeptID " & _
            " Left Join GenMst gdDept On gdDept.pGenRowID = AssoDept.DeptID  " & _
            " Left Join GenMst gdSeason On gdSeason.pGenRowID = POHdr.SeasonID " & _
            " Where 1=1 " & strAddOnWhere & " " & _
            " Order By GroupName1, GroupName2, GroupName3, GroupID4, POHdr.pRowID, POItemHdr.pRowID, POStatus "
        ' ------------------------------------------------------------------

        ' =================== Build Column Queries ================================================================
        If blnShowShipToColumns Then
            strQuery &= "           " & Chr(253) & "            " & _
                " Select ISNULL(POItemHdrShipToDtl.ShipToID,'') As ShipToID, aAddr.AssoID As CustomerID, aAddr.ShipToSeq As SeqNo, " & _
                " ShipToName = (Case ISNULL(aAddr.ChrVal1,'') When '' Then ISNULL(aAddr.DisplayName,'') Else ISNULL(aAddr.ChrVal1,'') End) " & _
                " From POItemHdr " & _
                " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                " Left Join ItemMst gdItem on gdItem.pRowID = POItemHdr.ItemID " & _
                " Inner Join POItemHdrShipToDtl on POItemHdrShipToDtl.POItemHdrID = POItemHdr.pRowID " & _
                " Inner Join AssoAddress aAddr on aAddr.pRowID = POItemHdrShipToDtl.ShipToID " & _
                " Where 1=1 " & strAddOnWhere & " " & _
                " Group by ISNULL(POItemHdrShipToDtl.ShipToID,''), (Case ISNULL(aAddr.ChrVal1,'') When '' Then ISNULL(aAddr.DisplayName,'') Else ISNULL(aAddr.ChrVal1,'') End), aAddr.AssoID, aAddr.ShipToSeq " & _
                " Order By CustomerID, SeqNo, ShipToID "
        End If
        ' =========================================================================================================

        Return strQuery
    End Function
    Private Function GetAdditionalCriteria() As String
        Dim strSelQry, strValue, strValue1, strCommentView As String

        strSelQry = ""
        ' -- Team Filter --------------------------------------------------
        strSelQry &= " And " & MISReportFx.POFxn.GetUserInPOTeamCount(, , MISReportFx.ContactType, MISReportFx.UserID, MISReportFx.IsSrMgmt, MISReportFx.ContactID, MISReportFx.AssoContactID) & " > 0 "
        ' -- End - Team Filter --------------------------------------------

        ' -- PO Types -----------------------------------------------------
        If Val(arrParamString(22)) > 0 Then
            If Val(arrParamString(22)) < 20 Then
                strSelQry &= " And Convert(int, POHdr.POType) < 20 "
            Else
                strSelQry &= " And Convert(int, POHdr.POType) = " & Val(arrParamString(22)) & " "
            End If
        End If
        If Val(MISReportFx.POTypes) = 900012 Then
            strSelQry &= " And Convert(int, POHdr.POType) > 50 "
            If Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("POTypes")) <> "" Then
                strSelQry &= " And Convert(int, POHdr.POType) in (" & Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("POTypes")) & ") "
            End If
        Else
            strSelQry &= " And Convert(int, POHdr.POType) < 50 "
            If Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then
                strSelQry &= " And Convert(int, POHdr.POType) in (" & Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) & ") "
            End If
        End If
        ' -- End - PO Types -----------------------------------------------

        ' -- Order Action -------------------------------------------------
        Select Case Val(arrParamString(23))
            Case 44                     ' 44 - POs not Confirmed
                strSelQry &= " And POItemHdr.ConfirmDelDt is Null "
                strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & "POs not Confirmed"

            Case 41                     ' 41 - T & A not made
                strSelQry &= " And POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                    "   Where POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                    "       And POItemDtl.pRowID not in (Select POTnA.POItemDtlRowID From POTnA " & _
                    "                   Where POTnA.POItemDtlRowID = POItemDtl.pRowID) " & _
                    "   ) "
                strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & "T & A not made"

            Case 31, 32                     ' 31 - Comments Unread, 32- Have Comments
                strCommentView = " Select cp1.pRowID, cp1.ContextType, cp1.ContextID " & _
                    " From Comment cp1 " & _
                    " Where cp1.ContextType = '51' " & _
                    " UNION " & _
                    " Select cp2.pRowID, cp2.ContextType, POItemHdr.POID as ContextID " & _
                    " From Comment cp2 " & _
                    " Inner Join POItemHdr POI on POI.pRowID = cp2.ContextID " & _
                    " Where cp2.ContextType = '52' " & _
                    " UNION " & _
                    " Select cp3.pRowID, cp3.ContextType, POItemHdr.POID as ContextID " & _
                    " From Comment cp3 " & _
                    " Inner Join POTnA on POTnA.pRowID = cp3.ContextID " & _
                    " Inner Join POItemDtl POD on POD.pRowID = POTnA.POItemDtlRowID " & _
                    " Inner Join POItemHdr POH on POH.pRowID = POD.POItemHdrID " & _
                    " Where cp3.ContextType = '41' "

                strSelQry &= " And (Select Count(*) from (" & strCommentView & ") c1 " & _
                    "               Where c1.ContextID = POHdr.pRowID "
                If Val(arrParamString(23)) = 31 Then
                    strSelQry &= " /* Comment Not Read by User */ " & _
                        " And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
                        "                           Where cl1.CommentHdrID = c1.pRowID " & _
                        "                               And cl1.recUser = '" & MISReportFx.UserID & "') " & _
                        " /* Comment have No Attention or Me as Attention */ " & _
                        " And ( " & _
                        " 	        ( c1.pRowID not in (Select ca1.CommentID From CommentAttention ca1 Where ca1.CommentID = c1.pRowID) ) " & _
                        "       OR " & _
                        " 	        ( c1.pRowID in (Select ca1.CommentID From CommentAttention ca1 Where ca1.CommentID = c1.pRowID And ca1.UserID = '" & MISReportFx.UserID & "') ) " & _
                        "      ) "
                End If
                strSelQry &= "           ) > 0 "
                strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & IIf(Val(arrParamString(23)) = 31, "Have Unread Comments", "Have Comments")

            Case 51, 52, 53, 56                     ' 50 - Any Activity; 51 - Inline; 52 - Mid; 53 - Final; 56 - Activity Not done
                strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ")
                If InStr("--31--51--", Val(arrParamString(23))) > 0 Then
                    strValue1 = " And POTnA.ActivityID = 'SYS0000001' "
                    strSpecialSelCriteria &= " Initial Inspection"
                ElseIf InStr("--32--52--", Val(arrParamString(23))) > 0 Then
                    strValue1 = " And POTnA.ActivityID = 'SYS0000002' "
                    strSpecialSelCriteria &= " Mid Inspection"
                ElseIf InStr("--33--53--", Val(arrParamString(23))) > 0 Then
                    strValue1 = " And POTnA.ActivityID = 'SYS0000003' "
                    strSpecialSelCriteria &= " Final Inspection"
                Else
                    strValue1 = ""
                    strSpecialSelCriteria &= " Any Activity"
                End If
                strSpecialSelCriteria &= " pending"
                strSelQry &= " And POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                    "   Inner Join POTnA on POTnA.POItemDtlRowID = POItemDtl.pRowID " & _
                    "   Where POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                    "       And POTnA.ActualDt is null " & _
                    "       " & strValue1 & " " & _
                    "   ) "

            Case 61, 62, 63, 66                    ' 61 - Invoice not made; 62 - Invoice made, but MR Approval pending; 63 - Invoice not Ready; 66 - Invoice Ready, but not Loaded
                strValue = "" : strValue1 = "" : strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ")
                If Val(arrParamString(23)) = 62 Then            ' 62 - Invoice made, but MR Approval pending
                    strValue = " And inv.MRApproval is null "
                    strSpecialSelCriteria &= "Have Invoice made, but MR Approval pending"
                ElseIf Val(arrParamString(23)) = 63 Then        ' 63 - Invoice not Ready
                    strValue = " And invH.Status <> '20' "
                    strSpecialSelCriteria &= "Invoice not Ready"
                ElseIf Val(arrParamString(23)) = 66 Then        ' 66 - Invoice Ready, but not Loaded 
                    strValue = " And invH.Status = '20' And invH.AWBNo is null "
                    strSpecialSelCriteria &= "Invoice Ready, but not Loaded "
                Else
                    strSpecialSelCriteria &= "Have Invoice not made"
                End If
                strSelQry &= " And POItemHdr.pRowID " & IIf(Val(arrParamString(23)) = 61, "not", "") & " in " & _
                    "           ( Select inv.POItemHdrID From InvoicePODtl inv " & _
                    "                   Inner Join InvoiceHdr invH on invH.pRowID = inv.InvHdrID And InvH.Status <> '50' " & _
                    "                   Where inv.POItemHdrID = POItemHdr.pRowID " & strValue & " " & _
                    "           ) "

            Case 71, 79             ' 71 - Invoice Loaded, but not Shipped; 79 - Invoice Shipped
                strSelQry &= " And POItemHdr.pRowID in " & _
                    "           ( Select inv.POItemHdrID From InvoicePODtl inv " & _
                    "                   Inner Join InvoiceHdr invH on invH.pRowID = inv.InvHdrID And InvH.Status = '20' " & _
                    "                   Inner Join VesselAWBDtl awb on awb.pRowID = invH.AWBNo " & _
                    "                   Inner Join VesselHeader vsl on vsl.pRowID = awb.VesselHdrID " & _
                    "                   Where inv.POItemHdrID = POItemHdr.pRowID " & _
                    "                       And vsl.ActETD is " & IIf(Val(arrParamString(23)) = 79, "not", "") & " null   " & _
                    "           ) "
                strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & IIf(Val(arrParamString(23)) = 79, "Have Invoice Shipped", "Have Invoice Loaded, but not Shipped")

            Case 78        ' 78 - Intial Consolidation not done
                strSelQry &= " And POItemHdr.pRowID not in (Select vslItm.POItemHdrRowID From VesselPOItemDtl vslItm " & _
                    "                   Where vslItm.POItemHdrRowID = POItemHdr.pRowID) "
                strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & "Intial Consolidation not done"

            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Order Status -------------------------------------------

        ' -- Period -------------------------------------------------------
        strValue = ""
        Select Case Val(arrParamString(24))
            Case 1, 2, 98, 99           ' 1 - Receiving Period; 2 - Buyer PO Date; 98 - Date of Modified; 99 - Date of Creation
                strValue = IIf(Val(arrParamString(24)) = 99, "recAddDt", IIf(Val(arrParamString(24)) = 98, "recDt", IIf(Val(arrParamString(24)) = 2, "BuyerPODt", "ReciptDate")))
                strValue1 = IIf(Val(arrParamString(24)) = 99, "PO Creation", IIf(Val(arrParamString(24)) = 98, "PO Modification", IIf(Val(arrParamString(24)) = 2, "Buyer PO Date", "Recieving Date")))
                strSelQry &= " And POHdr." & strValue & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    " And DateAdd(d, -1, POHdr." & strValue & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
                strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") _
                    & "For the " & strValue1 & MISReportFx.CommonFxn.DateCheck.GetDateRange(arrParamString(2), arrParamString(3), MISReportFx.DateFormat, True)

            Case 11, 12, 13, 14, 15, 17, 18, 19
                If Val(arrParamString(24)) = 19 Then        ' 19 - Ship Date
                    strValue = "POItemHdr.ShipDt" : strValue1 = "Shipment"
                ElseIf Val(arrParamString(24)) = 18 Then    ' 18 - Shipment Target Date
                    strValue = "ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt)"
                    strValue1 = Trim(MISReportFx.CommonFxn.CodeGenerationLogic.GetFieldCaption(MISReportFx.CaptionConfigPrefix & "23"))
                ElseIf Val(arrParamString(24)) = 17 Then    ' 17 - ETD
                    If MISReportFx.ShowCommercialInfo Then
                        strValue = "ISNULL(POItemHdr.ETD,ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt))"
                    Else
                        strValue = "ISNULL(POItemHdr.ETD,ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt)))"
                    End If
                    strValue1 = Trim(MISReportFx.CommonFxn.CodeGenerationLogic.GetFieldCaption(MISReportFx.CaptionConfigPrefix & "25"))
                ElseIf Val(arrParamString(24)) = 15 Then    ' 15 - Latest Delivery Date
                    If MISReportFx.ShowCommercialInfo Then
                        strValue = "ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)"
                    Else
                        strValue = "ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt))"
                    End If
                    strValue1 = "Latest Delivery"
                ElseIf Val(arrParamString(24)) = 14 Then    ' 14 - Ext. Delivery Date
                    strValue = "POItemHdr.ExtendedDt"
                    strValue1 = "Delivery" & Trim(MISReportFx.CommonFxn.CodeGenerationLogic.GetFieldCaption(MISReportFx.CaptionConfigPrefix & "28"))
                ElseIf Val(arrParamString(24)) = 13 Then    ' 13 - Ex-Factory
                    strValue = "POItemHdr.ExFactory"
                    strValue1 = Trim(MISReportFx.CommonFxn.CodeGenerationLogic.GetFieldCaption(MISReportFx.CaptionConfigPrefix & "24"))
                ElseIf Val(arrParamString(24)) = 12 Then    ' 12 - Confirmed for
                    strValue = "POItemHdr.ConfirmDelDt"
                    strValue1 = Trim(MISReportFx.CommonFxn.CodeGenerationLogic.GetFieldCaption(MISReportFx.CaptionConfigPrefix & "22"))
                Else                                        ' 11 - Delivery Date
                    strValue = "POItemHdr.DeliveryDt"
                    strValue1 = Trim(MISReportFx.CommonFxn.CodeGenerationLogic.GetFieldCaption(MISReportFx.CaptionConfigPrefix & "21"))
                End If
                strSelQry &= " And " & strValue & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    "       And DateAdd(d, -1, " & strValue & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
                strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") _
                    & "For the " & strValue1 & MISReportFx.CommonFxn.DateCheck.GetDateRange(arrParamString(2), arrParamString(3), MISReportFx.DateFormat, True)

            Case 16                     ' 16 - Shipment Planned for
                strSelQry &= " And POItemHdr.pRowID in (Select vslItm.POItemHdrRowID From VesselPOItemDtl vslItm " & _
                    "   Inner Join VesselHeader vsl on vsl.pRowID = vslItm.VesselHdrID " & _
                    "   Where vslItm.POItemHdrRowID = POItemHdr.pRowID " & _
                    "       And vsl.ETD >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    "       And DateAdd(d, -1, vsl.ETD) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " " & _
                    "   ) "
                strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") _
                    & "For the Initial Conolidation" & MISReportFx.CommonFxn.DateCheck.GetDateRange(arrParamString(2), arrParamString(3), MISReportFx.DateFormat, True)

            Case 26, 27, 29                    ' 26 - TnA Start Date; 27 - TnA End Date; 29 - TnA Generation Date
                strValue = IIf(Val(arrParamString(24)) = 26, "StartDt", IIf(Val(arrParamString(24)) = 27, "EndDt", "TnAAddDt"))
                strValue1 = IIf(Val(arrParamString(24)) = 26, "TnA Start", IIf(Val(arrParamString(24)) = 27, "TnA End", "TnA Generation"))
                strSelQry &= " And POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                    "   Where POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                    "       And POItemDtl." & strValue & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    "       And DateAdd(d, -1, POItemDtl." & strValue & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " " & _
                    "   ) "
                strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") _
                    & "For the " & strValue1 & MISReportFx.CommonFxn.DateCheck.GetDateRange(arrParamString(2), arrParamString(3), MISReportFx.DateFormat, True)

            Case 30, 31, 32, 33, 50, 51, 52, 53                     ' Activity Target/Actual: 30/50 - Any Activity; 31/51 - Inline; 32/52 - Mid; 33/53 - Final
                strValue = "" : strValue1 = "" : strCommentView = ""
                If Val(arrParamString(24)) < 50 Then
                    strValue = "POTnA.EstimatedDt"
                    strValue1 &= " And POTnA.ActualDt is null "
                Else
                    strValue = "ISNULL(POTnA.ActualDt,POTnA.StartActualDt)"
                End If

                If InStr("--31--51--", Val(arrParamString(24))) > 0 Then
                    strValue1 &= " And POTnA.ActivityID = 'SYS0000001' " : strCommentView = "Inline Inspection"
                ElseIf InStr("--32--52--", Val(arrParamString(24))) > 0 Then
                    strValue1 &= " And POTnA.ActivityID = 'SYS0000002' " : strCommentView = "Mid Inspection"
                ElseIf InStr("--33--53--", Val(arrParamString(24))) > 0 Then
                    strValue1 &= " And POTnA.ActivityID = 'SYS0000003' " : strCommentView = "Final Inspection"
                Else : strCommentView = "Activity"
                End If

                strSelQry &= " And POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                    "   Inner Join POTnA on POTnA.POItemDtlRowID = POItemDtl.pRowID " & _
                    "   Where POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                    "       And " & strValue & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    "       And DateAdd(d, -1, " & strValue & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " " & _
                    "       " & strValue1 & " " & _
                    "   ) "
                strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") _
                    & "For the " & strCommentView & " " & IIf(Val(arrParamString(24)) < 50, "Target", "Completion") _
                    & MISReportFx.CommonFxn.DateCheck.GetDateRange(arrParamString(2), arrParamString(3), MISReportFx.DateFormat, True)

            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Period -------------------------------------------------

        ' -- Order Type ---------------------------------------------------
        If Val(arrParamString(25)) > 0 Then
            strSelQry &= " and POHdr.OrderType = " & (Val(arrParamString(25)) - 1) & " "
            strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & "Order Type: " & IIf(Val(arrParamString(25)) = 3, "Promotional", IIf(Val(arrParamString(25)) = 2, "Repeat", "Initial"))
        End If
        ' -- End - Order Type ---------------------------------------------

        ' -- Order Status ----------------------------------------
        Select Case Val(arrParamString(26))
            Case 0                  ' 0 - Open
                strSelQry &= " And Convert(int,POHdr.Status) in (0,20,70) And Convert(int,POItemHdr.Status) in (0,20)  "
            Case 20                 ' 20 - Hold
                strSelQry &= " And ( ( Convert(int,POHdr.Status) in (20) And ISNULL(POItemHdr.Status,0) in (0,20) ) Or ( Convert(int,POHdr.Status) in (0,20,70) And ISNULL(POItemHdr.Status,0) = 20) ) "
            Case 10                 ' 10 - Pending to Approve
                If MISReportFx.IsPOApprovalEnabled Then strSelQry &= " And ( Convert(int,POHdr.Status) in (0) And ISNULL(POItemHdr.Status,0) in (0,20) ) "
            Case 70                 ' 70 - Approved
                If MISReportFx.IsPOApprovalEnabled Then strSelQry &= " And ( Convert(int,POHdr.Status) in (70) And ISNULL(POItemHdr.Status,0) in (0,20) ) "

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
        ' -- End - Order Status ----------------------------------

        ' -- Ship Status --------------------------------------------------
        Select Case Val(arrParamString(27))
            Case 1                      ' 1 - Not Shipped
                strSelQry &= " And ISNULL(POItemHdr.ShippedQty,0) <= 0 "
                strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & "Item Not Shipped"

            Case 2                      ' 2 - Shipment Started
                strSelQry &= " And (ISNULL(POItemHdr.ShippedQty,0) > 0) "
                strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & "Shipment Started"

            Case 3                      ' 3 - Part Shipped
                strSelQry &= " And ( Convert(int,POHdr.Status) in (0,20) And ISNULL(POItemHdr.Status,0) in (0,20) ) " & _
                    " And ISNULL(POItemHdr.ShippedQty,0) > 0 And ISNULL(POItemHdr.ShippedQty,0) < ISNULL(POItemHdr.Qty,0) "
                strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & "Item Part Shipped"

            Case 4                      ' 4 - Balance to Ship
                strSelQry &= " And ( Convert(int,POHdr.Status) in (0,20) And ISNULL(POItemHdr.Status,0) in (0,20) ) " & _
                    " And ISNULL(POItemHdr.ShippedQty,0) < ISNULL(POItemHdr.Qty,0) "
                strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & "Have Balance to Ship"

            Case 7                      ' 7 - Short Shipped
                strSelQry &= " And ( Convert(int,POHdr.Status) in (50,65) Or ISNULL(POItemHdr.Status,0) in (50,65) ) " & _
                    " And ISNULL(POItemHdr.ShippedQty,0) > 0 And ISNULL(POItemHdr.ShippedQty,0) < ISNULL(POItemHdr.Qty,0) "
                strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & "Item Short Shipped"

            Case 9                      ' 9 - Fully Shipped
                strSelQry &= " And (ISNULL(POItemHdr.ShippedQty,0) > 0) And (ISNULL(POItemHdr.ShippedQty,0) >= ISNULL(POItemHdr.Qty,0) Or (ISNULL(POItemHdr.ShippedQty,0) > 0 And ( Convert(int,POHdr.Status) in (50,65) Or ISNULL(POItemHdr.Status,0) in (50,65) ) ) ) "
                strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & "Item Fully Shipped"

            Case Else                   ' ALL
                ' DO Nothing
        End Select
        ' -- End - Ship Status -----------------------------------

        ' -- Color Code ---------------------------------------------------
        If Val(arrParamString(28)) > 0 Then
            strSelQry &= " And POHdr.ColorID = " & (Val(arrParamString(28)) - 1) & " "
            strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & "PO Color Level: " & IIf(Val(arrParamString(28)) = 3, "Green", IIf(Val(arrParamString(28)) = 2, "Yellow", "Red"))
        End If
        ' -- End - Color Code ---------------------------------------------

        ' -- PO Level -----------------------------------------------------
        If Trim(arrParamString(29)) <> "" Then
            strSelQry &= " And POHdr.POLevelID = '" & Trim(arrParamString(29)) & "' "
            strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & "PO Level: " & MISReportFx.FrontObject.RetrieveInfo("GenMst", "pGenRowID = '" & Trim(arrParamString(29)) & "' ", "MainDescr")
        End If
        ' -- End - PO Level -----------------------------------------------

        ' -- Search -------------------------------------------------------
        If Trim(arrParamString(46)) <> "" Then
            strValue = Trim(arrParamString(46))
            Select Case Val(arrParamString(30))
                Case 11             ' 11 - PO
                    strSelQry &= " And (POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POHdr.pRowID like '%" & Replace(MISReportFx.FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                        "   ) "

                Case 12             ' 12 - Customer                 
                Case 13             ' 13 - Vendor
                Case 14             ' 14 - Team
                Case 16             ' 16 - Company
                    strSelQry &= " And (ISNULL(co.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' ) "

                Case 21             ' 21 - Item
                    strSelQry &= " And ( POItemHdr.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POItemHdr.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POItemHdr.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POItemHdr.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POItemHdr.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POItemHdr.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(gdItem.ItemNo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(gdItem.ItemNo,'') like '%" & Replace(MISReportFx.FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                        " Or ISNULL(gdItem.ItemDescr,'') like '%" & Replace(MISReportFx.FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                        " Or POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                        "           Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                        "           Inner Join GenMst gdP on gdP.pGenRowID = itm.ProdID " & _
                        "           Inner Join GenMst gdSC on gdSC.pGenRowID = gdP.chrVal3 " & _
                        "           Inner Join GenMst gdC on gdC.pGenRowID = gdSC.chrVal1 " & _
                        "           Left join GenMst gdDtlClr On gdDtlClr.pGenRowID = POItemDtl.ColorID And gdDtlClr.GenID = '010' " & _
                        "           Where POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                        "               And ( itm.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "                   Or itm.ItemNo like '%" & Replace(MISReportFx.FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                        "                   Or itm.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "                   Or ISNULL(gdDtlClr.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "                   Or ISNULL(gdP.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "                   Or ISNULL(gdSC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "                   Or ISNULL(gdC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "                   ) " & _
                        "           ) " & _
                        "   ) "
                Case 22             ' 22 - Voyage

                Case 24             ' 24 - Packing
                    strSelQry &= " And ( lTrim(RTrim(lTrim(RTrim(ISNULL(POItemHdr.BarCodeCaption,''))) +' '+ lTrim(RTrim(ISNULL(POItemHdr.UPCNo,''))))) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case When ISNULL(POItemHdr.CBM,0) > 0 Then lTrim(RTrim(Str(ISNULL(POItemHdr.CBM,0),12,3))) Else '' End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case When ISNULL(POItemHdr.Weight,0) > 0 Then lTrim(RTrim(Str(ISNULL(POItemHdr.Weight,0),12,3))) +' '+ (Case ISNULL(POItemHdr.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case LTRIM(RTRIM(ISNULL(POItemHdr.OPDescr,''))) When '' Then '' Else Substring(ISNULL(POItemHdr.OPDescr,''),3,100) +' '+ (Case Substring(ISNULL(POItemHdr.OPDescr,''),1,1) When '1' Then 'cm' Else 'inches' End) End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case When ISNULL(POItemHdr.OPCBM,0) > 0 Then lTrim(RTrim(Str(ISNULL(POItemHdr.OPCBM,0),12,3))) Else '' End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case When ISNULL(POItemHdr.OPWt,0) > 0 Then lTrim(RTrim(Str(ISNULL(POItemHdr.OPWt,0),12,3))) +' '+ (Case ISNULL(POItemHdr.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or lTrim(RTrim(ISNULL(POItemHdr.MstPackBarcode,''))) +' '+ lTrim(RTrim(ISNULL(POItemHdr.MstPackBarcodeValue,''))) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(POItemHdr.IPDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case When ISNULL(POItemHdr.IPCBM,0) > 0 Then lTrim(RTrim(Str(ISNULL(POItemHdr.IPCBM,0),12,3))) Else '' End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case When ISNULL(POItemHdr.IPWt,0) > 0 Then lTrim(RTrim(Str(ISNULL(POItemHdr.IPWt,0),12,3))) +' '+ (Case ISNULL(POItemHdr.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "   ) "

                Case Else           ' ALL
                    strSelQry &= " And (POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POHdr.pRowID like '%" & Replace(MISReportFx.FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                        " Or POItemHdr.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POItemHdr.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POItemHdr.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POItemHdr.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POItemHdr.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POItemHdr.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(gdItem.ItemNo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(gdItem.ItemNo,'') like '%" & Replace(MISReportFx.FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                        " Or ISNULL(gdItem.ItemDescr,'') like '%" & Replace(MISReportFx.FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                        " Or lTrim(RTrim(lTrim(RTrim(ISNULL(POItemHdr.BarCodeCaption,''))) +' '+ lTrim(RTrim(ISNULL(POItemHdr.UPCNo,''))))) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case When ISNULL(POItemHdr.CBM,0) > 0 Then lTrim(RTrim(Str(ISNULL(POItemHdr.CBM,0),12,3))) Else '' End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case When ISNULL(POItemHdr.Weight,0) > 0 Then lTrim(RTrim(Str(ISNULL(POItemHdr.Weight,0),12,3))) +' '+ (Case ISNULL(POItemHdr.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case LTRIM(RTRIM(ISNULL(POItemHdr.OPDescr,''))) When '' Then '' Else Substring(ISNULL(POItemHdr.OPDescr,''),3,100) +' '+ (Case Substring(ISNULL(POItemHdr.OPDescr,''),1,1) When '1' Then 'cm' Else 'inches' End) End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case When ISNULL(POItemHdr.OPCBM,0) > 0 Then lTrim(RTrim(Str(ISNULL(POItemHdr.OPCBM,0),12,3))) Else '' End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case When ISNULL(POItemHdr.OPWt,0) > 0 Then lTrim(RTrim(Str(ISNULL(POItemHdr.OPWt,0),12,3))) +' '+ (Case ISNULL(POItemHdr.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or lTrim(RTrim(ISNULL(POItemHdr.MstPackBarcode,''))) +' '+ lTrim(RTrim(ISNULL(POItemHdr.MstPackBarcodeValue,''))) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(POItemHdr.IPDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case When ISNULL(POItemHdr.IPCBM,0) > 0 Then lTrim(RTrim(Str(ISNULL(POItemHdr.IPCBM,0),12,3))) Else '' End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case When ISNULL(POItemHdr.IPWt,0) > 0 Then lTrim(RTrim(Str(ISNULL(POItemHdr.IPWt,0),12,3))) +' '+ (Case ISNULL(POItemHdr.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                        "           Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                        "           Inner Join GenMst gdP on gdP.pGenRowID = itm.ProdID " & _
                        "           Inner Join GenMst gdSC on gdSC.pGenRowID = gdP.chrVal3 " & _
                        "           Inner Join GenMst gdC on gdC.pGenRowID = gdSC.chrVal1 " & _
                        "           Left join GenMst gdDtlClr On gdDtlClr.pGenRowID = POItemDtl.ColorID And gdDtlClr.GenID = '010' " & _
                        "           Where POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                        "               And ( itm.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "                   Or itm.ItemNo like '%" & Replace(MISReportFx.FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                        "                   Or itm.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "                   Or ISNULL(gdDtlClr.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "                   Or ISNULL(gdP.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "                   Or ISNULL(gdSC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "                   Or ISNULL(gdC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "                   ) " & _
                        "           ) " & _
                        " Or POItemHdr.Destination like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "   ) "
            End Select
        End If
        ' -- End - Search ----------------------------------------

        ' -- Financial Year --------------------------------------
        If Trim(arrParamString(31)) <> "" Then
            strSelQry &= " And dbo.GetFiscalYear(ISNULL(POHdr.BuyerPODt,POHdr.ReciptDate)) = '" & Trim(arrParamString(31)) & "' "
            strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & "Financial Year: " & MISReportFx.FrontObject.RetrieveInfo("FinancialYear", "pRowID = '" & Trim(arrParamString(31)) & "' ", "YearName")
        End If
        ' -- End - Financial Year --------------------------------

        ' -- Item - New / Repeat ---------------------------------
        If Val(arrParamString(32)) > 0 Then
            strSelQry &= " And (Case When POItemHdr.ItemRepeat is not null Then POItemHdr.ItemRepeat Else dbo.IsSKURepeat(POItemHdr.pRowID) End) " & IIf(Val(arrParamString(32)) = 1, " < 1", " > 0") & " "
            strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & IIf(Val(arrParamString(32)) = 1, "New Items", "Repeat Items")
        End If
        ' -- End - Item - New / Repeat ---------------------------

        ' -- Item Visibility -------------------------------------
        If Val(arrParamString(39)) > 0 Then strSelQry &= " And POItemHdr.HotStatus =  " & (Val(arrParamString(39)) - 1) & " "
        ' -- End - Item Visibility -------------------------------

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
        Dim strSelCriteria, strValue As String

        strValue = ""
        strSelCriteria = MISReportFx.SelectionCriteriaFullText

        If Trim(MISReportFx.URepID) <> "" And Trim(MISReportFx.ReportFooter) <> "" Then
            strSelCriteria = MISReportFx.ReportFooter
        End If

        ' --- Handling Special Criteria, if any ------------------------
        If Trim(MISReportFx.URepID) = "" Then
            strSelCriteria &= IIf(Trim(strSelCriteria) <> "", "<br />", "") _
                & " for the" & MISReportFx.CommonFxn.DateCheck.GetDateRange(arrParamString(2), arrParamString(3), MISReportFx.DateFormat, True)
        End If
        If InStr("--6--8--10--", "-" & Format(Val(MISReportFx.OpenMode), "0") & "-") < 1 Then
            strSelCriteria = "<p class='question'>" & strSelCriteria & "</p>"
        End If
        Return strSelCriteria
    End Function
#End Region
End Class
