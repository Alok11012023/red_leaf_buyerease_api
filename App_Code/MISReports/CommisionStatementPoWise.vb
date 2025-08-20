Imports Microsoft.VisualBasic
Imports System.Web.mail
Imports System.Web
Imports System.Web.Configuration

Public Class CommisionStatementPoWise
    Private MISReportFx As MISReports
    Private ds As DataSet
    Private dtTemp, dtCurr As DataTable

    Private arrParamString(), arrParamText(), arrMoreParamInfo(), strRowDataString, _
        strXCaption(2), strXValue(2), strXValueIDs(2), strXValueIdx(2), strXValueSelIdx(2) As String
    Private strJoinON, strAddOnWhere As String
    Private intReportLevel, intColumnCount As Int16
    Private blnPrintParty As Boolean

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
        blnPrintParty = Val(arrParamString(29)) = 9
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
        strQry = GenerateCommissionStatementQuery()
        ' ---------------------------------------------------------------

        ' -- Execute Query ----------------------------------------------
        Try
            ds = MISReportFx.CommonFxn.GetData(strQry)
            dtTemp = ds.Tables(0)

            Dim dvCurr As DataView
            dvCurr = dtTemp.DefaultView
            dvCurr.Sort = "CurrencyID"
            dtCurr = dvCurr.ToTable(True, "CurrencyID", "CurrencyDs")
            '' dtCurr = dtTemp.DefaultView.ToTable(True, "CurrencyID", "CurrencyDs")
            '' dtTemp.Select("1=1","CurrencyID")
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
        GenerateCommissionStatementReport(MISReportFx.OpenMode)
        ' ---------------------------------------------------------------

        ' -- Build Selection Criteria String -------------------------------
        strValue = BuildSelectionCriteriaMIS()
        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        ' ------------------------------------------------------------------

    End Sub

#Region " Generate Report "
    Private Sub GenerateCommissionStatementReport(ByVal intMode As Integer)
        Dim i, k, iCol, iSr As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strValue, strAnchor As String
        Dim blnGroup1Printed, blnGroup2Printed, blnGroup3Printed As Boolean
        Dim dblValue, dblT3InvValue(), dblT2InvValue(), dblT1InvValue(), dblGInvValue() As Double
        Dim dblValue1, dblT3CommValue(), dblT2CommValue(), dblT1CommValue(), dblGCommValue() As Double
        Dim dblOrdQty, dblT3OrdQty, dblT2OrdQty, dblT1OrdQty, dblGOrdQty As Double
        Dim dblShpQty, dblT3ShpQty, dblT2ShpQty, dblT1ShpQty, dblGShpQty As Double
        '----------------------------------------------------------

        FormatReportColumn(intMode)

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='" & intColumnCount & "' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------

        i = 0 : iSr = 0 : dblGOrdQty = 0 : dblGShpQty = 0 : ReDim Preserve dblGInvValue(dtCurr.Rows.Count - 1) : ReDim Preserve dblGCommValue(dtCurr.Rows.Count - 1)
        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            blnGroup1Printed = False : dblT1OrdQty = 0 : dblT1ShpQty = 0 : ReDim dblT1InvValue(dtCurr.Rows.Count - 1) : ReDim dblT1CommValue(dtCurr.Rows.Count - 1)

            Do While i < dtTemp.Rows.Count             ' Group 2 Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit Do
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                blnGroup2Printed = False : dblT2OrdQty = 0 : dblT2ShpQty = 0 : ReDim dblT2InvValue(dtCurr.Rows.Count - 1) : ReDim dblT2CommValue(dtCurr.Rows.Count - 1)

                While i < dtTemp.Rows.Count     ' Group 3 Loop
                    If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Then Exit While
                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))
                    blnGroup3Printed = False : dblT3OrdQty = 0 : dblT3ShpQty = 0 : ReDim dblT3InvValue(dtCurr.Rows.Count - 1) : ReDim dblT3CommValue(dtCurr.Rows.Count - 1)

                    Do While i < dtTemp.Rows.Count     ' Group 3 Loop
                        If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Or strGroupID3 <> dtTemp.Rows(i).Item("GroupID3") Then Exit Do

                        ' ---- Initialize Variables -----------------------------------------------
                        ' -------------------------------------------------------------------------

                        ' ---- Print Group Header 1 -----------------------------------------------
                        If Trim(strGroupID1) <> "" And Not blnGroup1Printed Then
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver questext2 Bold'>&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='4' align='left' valign='top' class='BorderRight BorderTopSilver questext2 Bold'>" & Trim(strGroupName1) & "</td>")
                            For k = 1 To intColumnCount - 5
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(k = intColumnCount - 5, "BorderRightSilver", "BorderRight") & " BorderTopSilver questext2 Bold'>&nbsp;</td>")
                            Next
                            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                            blnGroup1Printed = True
                        End If
                        ' -------------------------------------------------------------------------

                        ' ---- Print Group Header 2 -----------------------------------------------
                        If Trim(strGroupID2) <> "" And Not blnGroup2Printed Then
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTop questext2 Bold'>&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='left' valign='top' class='BorderTop questext2 Bold'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' align='left' valign='top' class='BorderRight BorderTop questext2 Bold'>" & Trim(strGroupName2) & "</td>")
                            For k = 1 To intColumnCount - 5
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(k = intColumnCount - 5, "BorderRightSilver", "BorderRight") & " BorderTop questext2 Bold'>&nbsp;</td>")
                            Next
                            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                            blnGroup2Printed = True
                        End If
                        ' -------------------------------------------------------------------------

                        ' ---- Print Group 3 Details ----------------------------------------------
                        iSr += 1
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTop questext2'>&nbsp;" & Format(iSr, "0") & "</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='4%' align='left' valign='top' class='BorderTop questext2'>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' align='left' valign='top' class='BorderRight BorderTop questext2'>" & IIf(blnGroup3Printed, "&nbsp;", Trim(strGroupName3)) & "</td>")
                        blnGroup3Printed = True

                        If Val(strXValueIdx(0)) <> 1 And Val(strXValueIdx(1)) <> 1 And Val(strXValueIdx(2)) <> 1 Then
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='left' valign='top' class='BorderRight BorderTop questext2'>" & Trim(dtTemp.Rows(i).Item("Customer_Name")) & "&nbsp;</td>")
                        End If
                        If Val(strXValueIdx(0)) <> 3 And Val(strXValueIdx(1)) <> 3 And Val(strXValueIdx(2)) <> 3 Then
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='left' valign='top' class='BorderRight BorderTop questext2'>" & Trim(dtTemp.Rows(i).Item("Buyer_Name")) & "&nbsp;</td>")
                        End If
                        If Val(strXValueIdx(0)) <> 11 And Val(strXValueIdx(1)) <> 11 And Val(strXValueIdx(2)) <> 11 Then
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='left' valign='top' class='BorderRight BorderTop questext2'>" & Trim(dtTemp.Rows(i).Item("Vendor_Name")) & "&nbsp;</td>")
                        End If

                        ' Style No.
                        If MISReportFx.OpenMode <= 5 Then
                            strAnchor = "<a class='questions' href='javascript:CallForm(" _
                                & Chr(34) & "POI" & Chr(34) & ", " _
                                & Chr(34) & dtTemp.Rows(i).Item("POItemHdrID") & Chr(34) & ", " _
                                & Chr(34) & dtTemp.Rows(i).Item("POHdrID") & Chr(34) & ", " _
                                & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ")'>"
                        End If
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='left' valign='top' class='BorderRight BorderTop questions'>" & strAnchor & Trim(dtTemp.Rows(i).Item("ItemNo")) & "</a>&nbsp;</td>")

                        ' PO No.
                        If MISReportFx.OpenMode <= 5 Then
                            strAnchor = "<A class='questions' href='javascript:CallForm(" _
                                & Chr(34) & "BPO" & Chr(34) & ", " _
                                & Chr(34) & dtTemp.Rows(i).Item("POHdrID") & Chr(34) & ", " _
                                & Chr(34) & Chr(34) & ", " _
                                & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ")'>"
                        End If
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='left' valign='top' class='BorderRight BorderTop questions'>" & strAnchor & Trim(dtTemp.Rows(i).Item("Buyer_PONo")) & "</a>&nbsp;</td>")

                        ' Item Description
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight BorderTop questext2'>" & Trim(dtTemp.Rows(i).Item("ItemDescr")) & "&nbsp;</td>")

                        ' Color
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='left' valign='top' class='BorderRight BorderTop questext2'>" & Trim(dtTemp.Rows(i).Item("ColorDescr")) & "&nbsp;</td>")

                        ' Inspection Certificate No.
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='left' valign='top' class='BorderRight BorderTop questext2'>" & Trim(dtTemp.Rows(i).Item("IC_No")) & "&nbsp;</td>")

                        ' Vendor Invoice No.
                        If MISReportFx.OpenMode <= 5 Then
                            strAnchor = "<A class='questions' href='javascript:CallForm(" _
                                 & Chr(34) & "INVE" & Chr(34) & ", " _
                                 & Chr(34) & dtTemp.Rows(i).Item("InvRowID") & Chr(34) & ", " _
                                 & Chr(34) & Chr(34) & ", " _
                                 & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ")'>"
                        End If
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='left' valign='top' class='BorderRight BorderTop questions'>" & strAnchor & Trim(dtTemp.Rows(i).Item("InvNo")) & "</a>&nbsp;</td>")

                        dblOrdQty = dtTemp.Rows(i).Item("OrderQty")
                        dblShpQty = dtTemp.Rows(i).Item("ShippedQty")

                        dblT1OrdQty = Val(dblT1OrdQty) + dblOrdQty : dblT1ShpQty = Val(dblT1ShpQty) + dblShpQty
                        dblT2OrdQty = Val(dblT2OrdQty) + dblOrdQty : dblT2ShpQty = Val(dblT2ShpQty) + dblShpQty
                        dblT3OrdQty = Val(dblT3OrdQty) + dblOrdQty : dblT3ShpQty = Val(dblT3ShpQty) + dblShpQty
                        dblGOrdQty = Val(dblGOrdQty) + dblOrdQty : dblGShpQty = Val(dblGShpQty) + dblShpQty

                        '' Order Qty
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='right' valign='top' class='BorderRight BorderTop questext2'>" & IIf(dblOrdQty > 0, Format(dblOrdQty, "##,##0;(##,##0)"), "&nbsp;") & "</td>")

                        '' Shipped Qty
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='right' valign='top' class='BorderRight BorderTop questext2'>" & IIf(dblShpQty > 0, Format(dblShpQty, "##,##0;(##,##0)"), "&nbsp;") & "</td>")

                        ' AWB / BL No.
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='left' valign='top' class='BorderRight BorderTop questext2'>" & Trim(dtTemp.Rows(i).Item("AWBNO")) & "&nbsp;</td>")

                        ' AWB / BL Date
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='left' valign='top' class='BorderRight BorderTop questext2'>" & MISReportFx.CommonFxn.DateCheck.DateToString(dtTemp.Rows(i).Item("AWBDate"), MISReportFx.DateFormat, True) & "&nbsp;</td>")

                        ' Invoice & Commission Amount
                        For k = 0 To dtCurr.Rows.Count - 1
                            If Trim(dtCurr.Rows(k).Item("CurrencyID")) = Trim(dtTemp.Rows(i).Item("CurrencyID")) Then
                                dblValue = dtTemp.Rows(i).Item("ShippedValue")
                                dblValue1 = dtTemp.Rows(i).Item("CommissionAmount")

                                dblT1InvValue(k) = Val(dblT1InvValue(k)) + dblValue : dblT1CommValue(k) = Val(dblT1CommValue(k)) + dblValue1
                                dblT2InvValue(k) = Val(dblT2InvValue(k)) + dblValue : dblT2CommValue(k) = Val(dblT2CommValue(k)) + dblValue1
                                dblT3InvValue(k) = Val(dblT3InvValue(k)) + dblValue : dblT3CommValue(k) = Val(dblT3CommValue(k)) + dblValue1
                                dblGInvValue(k) = Val(dblGInvValue(k)) + dblValue : dblGCommValue(k) = Val(dblGCommValue(k)) + dblValue1

                            Else : dblValue = 0 : dblValue1 = 0
                            End If
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='right' valign='top' class='BorderRight BorderTop questext2'>" & IIf(dblValue = 0, "&nbsp;", Format(dblValue, "##,##0.00;(##,##0.00)")) & "</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='right' valign='top' class='BorderRight BorderTop questext2'>" & IIf(dblValue1 = 0, "&nbsp;", Format(dblValue1, "##,##0.00;(##,##0.00)")) & "</td>")
                        Next

                        ' Commission %age
                        strValue = "" : dblValue1 = IIf(Val(dtTemp.Rows(i).Item("AssociateTypeID")) > 1, Val(dtTemp.Rows(i).Item("CommissionVendorPage")), Val(dtTemp.Rows(i).Item("CommissionCustomerPage")))
                        If dblValue1 <> 0 Then strValue = Format(dblValue1, "##,##0.00") & "&nbsp;%"
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='right' valign='top' class='BorderRight BorderTop questext2'>" & IIf(Trim(strValue) = "", "&nbsp;", Trim(strValue)) & "</td>")

                        ' Debit Party
                        If blnPrintParty Then
                            strValue = IIf(Val(dtTemp.Rows(i).Item("AssociateTypeID")) > 1, Trim(dtTemp.Rows(i).Item("Vendor_Name")), Trim(dtTemp.Rows(i).Item("Customer_Name")))
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight BorderTop questext2'>" & Trim(strValue) & "&nbsp;</td>")
                        End If

                        ' Debit Note No.
                        If MISReportFx.OpenMode <= 5 Then
                            strAnchor = "<a class='questions' href='javascript:CallForm(" _
                                 & Chr(34) & "DEBITNOTE" & Chr(34) & ", " _
                                 & Chr(34) & dtTemp.Rows(i).Item("DNHdrID") & Chr(34) & ", " _
                                 & Chr(34) & Chr(34) & ", " _
                                 & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ")'>"
                        End If
                        strValue = Trim(dtTemp.Rows(i).Item("DNNo"))
                        If Trim(strValue) = "" Then strValue = MISReportFx.FrontObject.removeZeros(dtTemp.Rows(i).Item("DNhdrID"), 3)
                        If Trim(dtTemp.Rows(i).Item("DNRefNo")) <> "" Then strValue &= " (" & Trim(dtTemp.Rows(i).Item("DNRefNo")) & ")"
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='left' valign='top' class='BorderRight BorderTop questions'>" & strAnchor & Trim(strValue) & "</a>&nbsp;</td>")

                        ' Payment Receipt Date
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='left' valign='top' class='BorderRightSilver BorderTop questext2'>" & MISReportFx.CommonFxn.DateCheck.DateToString(dtTemp.Rows(i).Item("PaymentReceiptDate"), MISReportFx.DateFormat, True) & "&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        ' -------------------------------------------------------------------------

                        i += 1
                    Loop       ' Detail Loop
                    '' ---- Print Group 3 Footer - Totals --------------------------------------
                    If Trim(strGroupName3) <> "" Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderRight BorderTop questext2'>&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' width='6%' nowrap class='BorderTop questext2'>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='19%' align='left' valign='top' class='BorderTop BorderRight questext2 Bold'>Sub Total&nbsp;</td>")
                        For k = 1 To intColumnCount - (dtCurr.Rows.Count * 2) - (12 + IIf(blnPrintParty, 1, 0))
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight BorderTop questext2 Bold'>&nbsp;</td>")
                        Next

                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight BorderTop questext2 Bold'>" & IIf(dblT3OrdQty = 0, "&nbsp;", Format(dblT3OrdQty, "##,##0;(##,##0)")) & "</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight BorderTop questext2 Bold'>" & IIf(dblT3ShpQty = 0, "&nbsp;", Format(dblT3ShpQty, "##,##0;(##,##0)")) & "</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap class='BorderRight BorderTop questext2 Bold'>&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap class='BorderRight BorderTop questext2 Bold'>&nbsp;</td>")

                        For k = 0 To dtCurr.Rows.Count - 1
                            dblValue = Val(dblT3InvValue(k)) : dblValue1 = Val(dblT3CommValue(k))
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight BorderTop questext2 Bold'>" & IIf(dblValue = 0, "&nbsp;", Format(dblValue, "##,##0.00;(##,##0.00)")) & "</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight BorderTop questext2 Bold'>" & IIf(dblValue1 = 0, "&nbsp;", Format(dblValue1, "##,##0.00;(##,##0.00)")) & "</td>")
                        Next

                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap class='BorderRight BorderTop questext2 Bold'>&nbsp;</td>")
                        If blnPrintParty Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap class='BorderRight BorderTop questext2 Bold'>&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap class='BorderRight BorderTop questext2 Bold'>&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap class='BorderRightSilver BorderTop questext2 Bold'>&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                    End If
                    ' -------------------------------------------------------------------------
                End While       ' Group 3 Loop
                '' ---- Print Group 2 Footer - Totals --------------------------------------
                If Trim(strGroupName2) <> "" Then 'And dblT2InvValue > dblT3InvValue Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderRight BorderTop questext2'>&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='4%' nowrap class='BorderTop questext2'>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='21%' align='left' valign='top' class='BorderTop BorderRight questext2 Bold'>Sub Total&nbsp;</td>")
                    For k = 1 To intColumnCount - (dtCurr.Rows.Count * 2) - (12 + IIf(blnPrintParty, 1, 0))
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight BorderTop questext2 Bold'>&nbsp;</td>")
                    Next

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight BorderTop questext2 Bold'>" & IIf(dblT2OrdQty = 0, "&nbsp;", Format(dblT2OrdQty, "##,##0;(##,##0)")) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight BorderTop questext2 Bold'>" & IIf(dblT2ShpQty = 0, "&nbsp;", Format(dblT2ShpQty, "##,##0;(##,##0)")) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap class='BorderRight BorderTop questext2 Bold'>&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap class='BorderRight BorderTop questext2 Bold'>&nbsp;</td>")

                    For k = 0 To dtCurr.Rows.Count - 1
                        dblValue = Val(dblT2InvValue(k)) : dblValue1 = Val(dblT2CommValue(k))
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight BorderTop questext2 Bold'>" & IIf(dblValue = 0, "&nbsp;", Format(dblValue, "##,##0.00;(##,##0.00)")) & "</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight BorderTop questext2 Bold'>" & IIf(dblValue1 = 0, "&nbsp;", Format(dblValue1, "##,##0.00;(##,##0.00)")) & "</td>")
                    Next

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap class='BorderRight BorderTop questext2 Bold'>&nbsp;</td>")
                    If blnPrintParty Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap class='BorderRight BorderTop questext2 Bold'>&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap class='BorderRight BorderTop questext2 Bold'>&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap class='BorderRightSilver BorderTop questext2 Bold'>&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                End If
                ' -------------------------------------------------------------------------
            Loop       ' Group Loop
            ' ---- Print Group 1 Footer - Totals --------------------------------------
            If Trim(strGroupName1) <> "" Then 'And dblT1InvValue > dblT2InvValue Then
                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderRight BorderTop questext2'>&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='1' width='2%' nowrap class='BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' width='23%' align='left' valign='top' class='BorderTop BorderRight questext2 Bold'>Total [" & Trim(strGroupName1) & "]&nbsp;</td>")
                For k = 1 To intColumnCount - (dtCurr.Rows.Count * 2) - (12 + IIf(blnPrintParty, 1, 0))
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight BorderTop questext2 Bold'>&nbsp;</td>")
                Next

                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight BorderTop questext2 Bold'>" & IIf(dblT1OrdQty = 0, "&nbsp;", Format(dblT1OrdQty, "##,##0;(##,##0)")) & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight BorderTop questext2 Bold'>" & IIf(dblT1ShpQty = 0, "&nbsp;", Format(dblT1ShpQty, "##,##0;(##,##0)")) & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap class='BorderRight BorderTop questext2 Bold'>&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap class='BorderRight BorderTop questext2 Bold'>&nbsp;</td>")

                For k = 0 To dtCurr.Rows.Count - 1
                    dblValue = Val(dblT1InvValue(k)) : dblValue1 = Val(dblT1CommValue(k))
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight BorderTop questext2 Bold'>" & IIf(dblValue = 0, "&nbsp;", Format(dblValue, "##,##0.00;(##,##0.00)")) & "</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight BorderTop questext2 Bold'>" & IIf(dblValue1 = 0, "&nbsp;", Format(dblValue1, "##,##0.00;(##,##0.00)")) & "</td>")
                Next

                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap class='BorderRight BorderTop questions Bold'>&nbsp;</td>")
                If blnPrintParty Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap class='BorderRight BorderTop questions Bold'>&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap class='BorderRight BorderTop questext2 Bold'>&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap class='BorderRightSilver BorderTop questext2 Bold'>&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            End If
            ' -------------------------------------------------------------------------
        End While       ' Group Loop

        ' ---- Print Summary - Grand Totals ---------------------------------------
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questext2'>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='4' width='25%' align='left' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>Grand Total&nbsp;</td>")
        For k = 1 To intColumnCount - (dtCurr.Rows.Count * 2) - (12 + IIf(blnPrintParty, 1, 0))
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRightWhite BorderTopSilver BorderBottomSilver questext2 Bold'>&nbsp;</td>")
        Next

        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRightWhite BorderTopSilver BorderBottomSilver questext2 Bold'>" & IIf(dblGOrdQty = 0, "&nbsp;", Format(dblGOrdQty, "##,##0;(##,##0)")) & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRightWhite BorderTopSilver BorderBottomSilver questext2 Bold'>" & IIf(dblGShpQty = 0, "&nbsp;", Format(dblGShpQty, "##,##0;(##,##0)")) & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap class='BorderRightWhite BorderTopSilver BorderBottomSilver questext2 Bold'>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap class='BorderRightSilver BorderTopSilver BorderBottomSilver questext2 Bold'>&nbsp;</td>")

        For k = 0 To dtCurr.Rows.Count - 1
            dblValue = Val(dblGInvValue(k)) : dblValue1 = Val(dblGCommValue(k))
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRightWhite BorderTopSilver BorderBottomSilver questext2 Bold'>" & IIf(dblValue = 0, "&nbsp;", Format(dblValue, "##,##0.00;(##,##0.00)")) & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRightWhite BorderTopSilver BorderBottomSilver questext2 Bold'>" & IIf(dblValue1 = 0, "&nbsp;", Format(dblValue1, "##,##0.00;(##,##0.00)")) & "</td>")
        Next

        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap class='BorderRightWhite BorderTopSilver BorderBottomSilver questions Bold'>&nbsp;</td>")
        If blnPrintParty Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap class='BorderRightWhite BorderTopSilver BorderBottomSilver questions Bold'>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap class='BorderRightWhite BorderTopSilver BorderBottomSilver questext2 Bold'>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap class='BorderRightSilver BorderTopSilver BorderBottomSilver questext2 Bold'>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</table><br /><br /><br />")
        ' -------------------------------------------------------------------------

    End Sub
    Public Sub FormatReportColumn(ByVal intMode As Integer)
        Dim iCol As Integer
        Dim strValue, strColumnHeading As String

        strColumnHeading = ""
        If Trim(strXCaption(0)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(2))

        intColumnCount = 18 + IIf(blnPrintParty, 1, 0)
        MISReportFx.PutValue(intMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td width='2%' align=center valign=middle class='silver BorderLeftSilver BorderTopSilver BorderRightWhite questext2 Bold'>Sr.</td>")
        MISReportFx.PutValue(intMode, "<td colspan='4' width='25%' align=center valign=middle class='silver BorderTopSilver BorderRightWhite questext2 Bold'>")
        MISReportFx.PutValue(intMode, "" & strColumnHeading & "</td>")


        If Val(strXValueIdx(0)) <> 1 And Val(strXValueIdx(1)) <> 1 And Val(strXValueIdx(2)) <> 1 Then
            MISReportFx.PutValue(intMode, "<td align=center valign=middle class='silver BorderTopSilver BorderRightWhite questext2 Bold'>Customer</td>")
            intColumnCount += 1
        End If
        If Val(strXValueIdx(0)) <> 3 And Val(strXValueIdx(1)) <> 3 And Val(strXValueIdx(2)) <> 3 Then
            MISReportFx.PutValue(intMode, "<td align=center valign=middle class='silver BorderTopSilver BorderRightWhite questext2 Bold'>Buyer</td>")
            intColumnCount += 1
        End If
        If Val(strXValueIdx(0)) <> 11 And Val(strXValueIdx(1)) <> 11 And Val(strXValueIdx(2)) <> 11 Then
            MISReportFx.PutValue(intMode, "<td align=center valign=middle class='silver BorderTopSilver BorderRightWhite questext2 Bold'>Vendor</td>")
            intColumnCount += 1
        End If

        MISReportFx.PutValue(intMode, "<td align=center valign=middle class='silver BorderTopSilver BorderRightWhite questext2 Bold'>Style<br />No.</td>")
        MISReportFx.PutValue(intMode, "<td align=center valign=middle class='silver BorderTopSilver BorderRightWhite questext2 Bold'>Order<br />No.</td>")
        MISReportFx.PutValue(intMode, "<td align=center valign=middle class='silver BorderTopSilver BorderRightWhite questext2 Bold'>Description</td>")
        MISReportFx.PutValue(intMode, "<td align=center valign=middle class='silver BorderTopSilver BorderRightWhite questext2 Bold'>Color</td>")
        MISReportFx.PutValue(intMode, "<td align=center valign=middle class='silver BorderTopSilver BorderRightWhite questext2 Bold'>Inspection<br />Certificate<br />No.</td>")
        MISReportFx.PutValue(intMode, "<td align=center valign=middle class='silver BorderTopSilver BorderRightWhite questext2 Bold'>Vendor<br />Invoice No.</td>")
        MISReportFx.PutValue(intMode, "<td align=center valign=middle class='silver BorderTopSilver BorderRightWhite questext2 Bold'>Order<br />Qty</td>")
        MISReportFx.PutValue(intMode, "<td align=center valign=middle class='silver BorderTopSilver BorderRightWhite questext2 Bold'>Shipped<br />Qty</td>")
        MISReportFx.PutValue(intMode, "<td align=center valign=middle class='silver BorderTopSilver BorderRightWhite questext2 Bold'>AWB / BL<br />No.</td>")
        MISReportFx.PutValue(intMode, "<td align=center valign=middle class='silver BorderTopSilver BorderRightWhite questext2 Bold'>AWB / BL<br />Date</td>")

        For iCol = 0 To dtCurr.Rows.Count - 1
            strValue = Trim(dtCurr.Rows(iCol).Item("CurrencyDs"))
            If Trim(strValue) = "" Then strValue = "_"
            MISReportFx.PutValue(intMode, "<td align=center valign=middle class='silver BorderTopSilver BorderRightWhite questext2 Bold'>Invoice<br />Amount<br />" & strValue & "</td>")
            MISReportFx.PutValue(intMode, "<td align=center valign=middle class='silver BorderTopSilver BorderRightWhite questext2 Bold'>Commission<br />Amount<br />" & strValue & "</td>")
            intColumnCount += 2
        Next
        MISReportFx.PutValue(intMode, "<td align=center valign=middle class='silver BorderTopSilver BorderRightWhite questext2 Bold'>Commission<br />%age</td>")
        If blnPrintParty Then MISReportFx.PutValue(intMode, "<td align=center valign=middle class='silver BorderTopSilver BorderRightWhite questext2 Bold'>Debit To<br />Party</td>")
        MISReportFx.PutValue(intMode, "<td align=center valign=middle class='silver BorderTopSilver BorderRightWhite questext2 Bold'>Debit<br />Note No.</td>")
        MISReportFx.PutValue(intMode, "<td align=center valign=middle class='silver BorderTopSilver BorderRightSilver questext2 Bold'>Payment<br />Recd Date</td>")
        MISReportFx.PutValue(intMode, "</tr>")
    End Sub
    Private Function GetAnchorString(ByVal ReplaceStringValue As String, Optional ByVal Detail As Boolean = True)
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
        If MISReportFx.OpenMode > 5 Then Return ""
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

#Region " Build Query "
    Public Function GenerateCommissionStatementQuery() As String
        Dim strView, strDateField, strWhere As String

        strDateField = "" : strWhere = ""
        ' -- Date Field ----------------------------------------------------
        Select Case Val(arrParamString(24))
            Case 1        ' Date of Invoice
                strDateField = "iHdr.InvDt"
            Case 11          ' Date of AWB
                strDateField = "VesselAWBDtl.AWBDate"
            Case 12          ' Date of AWB
                strDateField = "VesselHeader.ActETD"
            Case 21         ' FCR Date
                strDateField = "iHdr.FCRDate"
            Case 23         ' Doc Sent Due
                strDateField = "iHdr.DocSentDt"
            Case 24         ' Confirm Rec Date
                strDateField = "iHdr.DocRcptDt"
            Case Else       ' ALL
                ' DO Nothing
        End Select
        If Trim(strDateField) <> "" Then
            strWhere &= " And " & strDateField & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                " And DateAdd(d, -1, " & strDateField & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
        End If
        If MISReportFx.ContactType > 0 Then
            strWhere &= " And Convert(int,DNHdr.AssociateTypeID) = " & MISReportFx.ContactType & " " & _
                " And DNHdr.AssoID = '" & MISReportFx.ContactID & "' "
            If Trim(MISReportFx.AssoContactID) <> "" Then strWhere &= " And DNHdr.AssoContactID = '" & Trim(MISReportFx.AssoContactID) & "' "
        End If
        ' ------------------------------------------------------------------

        ' -- Debit Party ---------------------------------------------------
        If Val(arrParamString(29)) < 9 Then
            strWhere &= " And CONVERT(int,DNHdr.AssociateTypeID) = " & (Val(arrParamString(29)) + 1) & " "
        End If
        ' ------------------------------------------------------------------

        ' -- Build View ----------------------------------------------------
        strView = " Select " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, "

        strView &= " DNHdr.pRowID As DNHdrID, DNHdr.DNNo, DNHdr.DNRefNo, DNHdr.DNDt, ISNULL(DNHdr.DNDueDt,DNHdr.DNDt) As DNDueDt, " & _
            " iHdr.pRowID As InvRowID, iHdr.InvNo, iHdr.InvDt, iHdr.DocSentDt, iHdr.DocRcptDt, iHdr.FCRNo, iHdr.FCRDate, VesselAWBDtl.AWBNO, VesselAWBDtl.AWBDate, VesselHeader.ActETD, " & _
            " " & _
            " IC_Sr_No = (CASE cust.ICNumber WHEN 2 THEN ISNULL(iHdr.ICSeqNo1,0) WHEN 7 THEN '' ELSE ISNULL(iHdr.ICSeqNo,0) END), " & _
            " IC_No = ISNULL((CASE WHEN ISNULL(iHdr.ICNo,'') <> '' Or ISNULL(cust.ICNumber,0) = 7 THEN ISNULL(iHdr.ICNo,'') " & _
            "               ELSE dbo.GetInvoiceICNo( cust.ICFormat, cust.ICNumber, iHdr.ICSeqNo, iHdr.ICSeqNo1, iHdr.ICNo, '" & Replace(Trim(MISReportFx.CommonFxn.Company.Company.Item("CompanyAbbrv")), "'", "''") & "', Zone.Abbrv, Right(Datepart(yy,iHdr.InvDt),2)," & Val(MISReportFx.CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~71~64")) & ") " & _
            "           END),''), " & _
            " " & _
            " ISNULL(Cust.DisplayName,'') as Customer_Name, PODtl.Buyer_Name, PODtl.Customer_Department, " & _
            " ISNULL(Ven.DisplayName,'') as Vendor_Name,  PODtl.TeamDescr, PODtl.M_R, ISNULL(umLR.UserName,'') as L_R, " & _
            " DNHdr.AssociateTypeID, CommissionParty = (CASE WHEN CONVERT(int,DNHdr.AssociateTypeID) > 1 THEN ISNULL(Ven.DisplayName,'') ELSE ISNULL(Cust.DisplayName,'') END), " & _
            " " & _
            " PODtl.ItemNo, PODtl.ItemDescr, ISNULL(gdColor.MainDescr,'') as ColorDescr, PODtl.Buyer_PONo, PODtl.Qty As OrderQty, PODtl.ShippedQty, " & _
            " PODtl.ShippedValue, PODtl.CommissionCustomerValue, PODtl.CommissionVendorValue, " & _
            " ISNULL(PODtl.CommissionCustomerPage,0) As CommissionCustomerPage, ISNULL(PODtl.CommissionVendorPage,0) As CommissionVendorPage, " & _
            " " & _
            " CommissionAmount = (CASE WHEN CONVERT(int,DNHdr.AssociateTypeID) > 1 THEN PODtl.CommissionVendorValue ELSE PODtl.CommissionCustomerValue END), " & _
            " iHdr.CurrencyID, PODtl.CommissionCustomerValue As CommissionAmount /*dn.CommissionAmount */, " & _
            " CurrencyDs = (Case ISNULL(gdCurr.Abbrv,'') When '' Then ISNULL(gdCurr.MainDescr,'') Else ISNULL(gdCurr.Abbrv,'') End), " & _
            " " & _
            " DNHdr.CurrencyID As DNCurrencyID, DNDtl.DNAmount, " & _
            " DNCurrencyDs = (Case ISNULL(gdCurrDN.Abbrv,'') When '' Then ISNULL(gdCurrDN.MainDescr,'') Else ISNULL(gdCurrDN.Abbrv,'') End), " & _
            " " & _
            " PaymentReceiptDate = (Select MAX(DNRcptHdr.RcptDt) From DNRcptDtl " & _
            "         	Inner Join DNRcptHdr on DNRcptHdr.pRowID = DNRcptDtl.RcptHdrID And DNRcptHdr.Status <> 50 " & _
            " 	        Where DNRcptDtl.DNDtlID = DNDtl.pRowID), " & _
            " PODtl.POHdrID, PODtl.POItemHdrID " & _
            " From DNHdr " & _
            " INNER Join DNDtl on DNDtl.DNHdrID = DNHdr.pRowID  " & _
            " INNER Join DNInvoiceDtl dn on DNHdr.AssociateTypeID = dn.AssociateTypeID " & _
            "           And DNHdr.AssoID = dn.AssoID And DNDtl.InvHdrID = dn.InvHdrID  " & _
            " INNER Join InvoiceHdr iHdr on iHdr.pRowID=DNDtl.InvHdrID  " & _
            " Left Join SubTeamHeader umLR on umLR.pRowID = iHdr.LRID " & _
            " INNER Join VesselAwbDtl on VesselAWBDtl.pRowID=iHdr.AwbNo  " & _
            " INNER Join VesselHeader on VesselHeader.pRowID=VesselAWBDtl.VesselHdrID  " & _
            " INNER Join DNPOItemDtl PODtl on PODtl.InvHdrID = iHdr.pRowID  " & _
            " Inner Join AssoHeader cust On cust.pRowID = iHdr.CustomerID " & _
            " Left join AssoAddress CustZ on CustZ.AddrType='01' And CustZ.AssoID = Cust.pRowID " & _
            " Left join GenMst Zone on Zone.GenID = '205' And Zone.pGenRowID = CustZ.ZoneID " & _
            " Inner Join AssoHeader Ven On Ven.pRowID = iHdr.VendorID " & _
            " Inner Join POItemHdr on POItemHdr.pRowID = PODtl.POItemHdrID " & _
            " Inner Join POHdr on POHdr.pRowID = PODtl.POHdrID " & _
            " Left join GenMst gdColor on gdColor.GenID = '010' And gdColor.pGenRowID = POItemHdr.ColorID " & _
            " Left Join GenMst gdCurr on gdCurr.pGenRowID = iHdr.CurrencyID " & _
            " Left Join GenMst gdCurrDN on gdCurrDN.pGenRowID = DNHdr.CurrencyID " & _
            " " & strJoinON & " " & _
            " Where 1=1 " & strWhere & " " & strAddOnWhere & " "
        ' ------------------------------------------------------------------

        ' =================== Build Main Queries ==================================================================
        ' -- Load Data -----------------------------------------------------
        strView &= " Order By GroupName1, GroupName2, GroupName3, IC_Sr_No, " & _
            "       VesselAWBDtl.AWBDate, DNHdr.DNDt, iHdr.InvDt, " & _
            "       iHdr.InvNo,DNDtl.pRowID, POHdr.pRowID, POItemHdr.pRowID "
        ' ------------------------------------------------------------------
        ' =========================================================================================================
        Return strView
    End Function
    Private Function GetAdditionalCriteria() As String
        Dim strSelQry As String

        strSelQry = ""
        ' -- Team Filter --------------------------------------------------
        strSelQry &= " And " & MISReportFx.POFxn.GetUserInPOTeamCount(, "POHdr", MISReportFx.ContactType, MISReportFx.UserID, MISReportFx.IsSrMgmt, MISReportFx.ContactID, MISReportFx.AssoContactID) & " > 0 "
        'If MISReportFx.ContactType > 0 Then
        '    strSelQry &= " And " & IIf(MISReportFx.ContactType = 2, "iHdr.VendorID", "iHdr.CustomerID") _
        '        & " = '" & MISReportFx.ContactID & "' "
        '    If Trim(MISReportFx.AssoContactID) <> "" Then
        '        strSelQry &= " And " & IIf(MISReportFx.ContactType = 2, "BOHdr.MerchID", "BOHdr.BuyerID") & _
        '            "                               = '" & Trim(MISReportFx.AssoContactID) & "' "
        '    End If
        'End If
        ' -- End - Team Filter --------------------------------------------

        ' -- Selection Criteria --------------------------------------------

        ' Customer
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("iHdr.CustomerID", arrParamString(81))
       
        ' Vendor
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("iHdr.VendorID", arrParamString(82))
       
        ' Team
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.TeamID", arrParamString(83))

        ' PO Category
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.POCatgID", arrParamString(84))

        ' L R
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("iHdr.LRID", arrParamString(85))
      
        ' Currency
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("DNHdr.CurrencyID", arrParamString(86))
        
        ' PO Level
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.POLevelID", arrParamString(87))
        
        ' Project Name
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.ProjectName", arrParamString(88))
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
        colXValue = MISReportFx.GetXValueLogistic(Val(strXValueIdx(0)), Val(strXValueIdx(1)), Val(strXValueIdx(2)), 0)
        strXCaption(0) = Trim(colXValue.Item("XValueCaption"))
        strXValue(0) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(0) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(0) = MISReportFx.GetXValueMapping(Val(strXValueIdx(0)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 2 ----------------------------------------------
        colXValue = MISReportFx.GetXValueLogistic(Val(strXValueIdx(1)), Val(strXValueIdx(0)), Val(strXValueIdx(2)), 1)
        strXCaption(1) = Trim(colXValue.Item("XValueCaption"))
        strXValue(1) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(1) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(1) = MISReportFx.GetXValueMapping(Val(strXValueIdx(1)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 3 ----------------------------------------------
        colXValue = MISReportFx.GetXValueLogistic(Val(strXValueIdx(2)), Val(strXValueIdx(0)), Val(strXValueIdx(1)), 2)
        strXCaption(2) = Trim(colXValue.Item("XValueCaption"))
        strXValue(2) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(2) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(2) = MISReportFx.GetXValueMapping(Val(strXValueIdx(2)))
        ' ------------------------------------------------------------------

        ' -- Identify Detail for Column 2 ----------------------------------
        'blnCustomer = Val(strXValueIdx(0)) = 1 Or Val(strXValueIdx(1)) = 1 Or Val(strXValueIdx(2)) = 1
        'blnVendor = Val(strXValueIdx(0)) = 11 Or Val(strXValueIdx(1)) = 11 Or Val(strXValueIdx(2)) = 11
        'blnLR = Val(strXValueIdx(0)) = 25 Or Val(strXValueIdx(1)) = 25 Or Val(strXValueIdx(2)) = 25
        'blnPOLevel = Val(strXValueIdx(0)) = 57 Or Val(strXValueIdx(1)) = 57 Or Val(strXValueIdx(2)) = 57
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
            strValue = ""
            If Val(arrParamString(24)) = 1 Then         ' Order Booking - Receipt Period
                strValue &= "Order Booking"
            Else                                            ' Shippment - Target / Actual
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
