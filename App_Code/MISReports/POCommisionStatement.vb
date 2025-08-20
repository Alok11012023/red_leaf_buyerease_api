Imports Microsoft.VisualBasic
Imports System.Web.mail
Imports System.Web
Imports System.Web.Configuration

Public Class POCommisionStatement
    Private MISReportFx As MISReports
    Private ds As DataSet
    Private dtTemp, dtCurr As DataTable

    Private arrParamString(), arrParamText(), arrMoreParamInfo(), strRowDataString, _
        strXCaption(2), strXValue(2), strXValueIDs(2), strXValueIdx(2), strXValueSelIdx(2) As String
    Private strJoinON, strAddOnWhere As String
    'Private blnCustomer, blnVendor, blnLR, blnPOLevel As Boolean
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
            dtCurr = ds.Tables(1)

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
        Dim i, k, iSr As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strValue, strAnchor As String
        Dim dblInvValue, dblT3InvValue, dblT2InvValue, dblT1InvValue, dblGInvValue, dblTaxAmount, dblNetAmount As Double
        Dim blnGroup1Printed, blnGroup2Printed, blnGroup3Printed As Boolean
        Dim strInvRowID, strInvoiceNo, strInvoiceDt, strCommissionDt, strICNo, strPOLevel, strPOCategory, strCustomer, strVendor, strInvCurrencyID, strInvCurrency, _
            strPONo, strItemRef, strPortOfDischarge, strShipToName, strFCRDt, strAWBNo, strAWBDt, strSailOutDt As String
        '----------------------------------------------------------
        Dim TaxStatus As Boolean = Val(MISReportFx.CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~93~01")) > 0
        FormatReportColumn(intMode)

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='7' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------

        i = 0 : iSr = 0 : dblGInvValue = 0
        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            blnGroup1Printed = False : dblT1InvValue = 0
            InitializeCurrencyTotals(1)

            Do While i < dtTemp.Rows.Count             ' Group 2 Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit Do
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                blnGroup2Printed = False : dblT2InvValue = 0
                InitializeCurrencyTotals(2)

                While i < dtTemp.Rows.Count     ' Group 3 Loop
                    If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Then Exit While
                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))
                    blnGroup3Printed = False : dblT3InvValue = 0
                    InitializeCurrencyTotals(3)

                    Do While i < dtTemp.Rows.Count     ' Group 3 Loop
                        If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Or strGroupID3 <> dtTemp.Rows(i).Item("GroupID3") Then Exit Do

                        ' ---- Print Group Header 1 -----------------------------------------------
                        If Trim(strGroupID1) <> "" And Not blnGroup1Printed Then
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver questions Bold'>&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='4' align='left' valign='top' class='BorderRight BorderTopSilver questions Bold'>" & Trim(strGroupName1) & "</td>")
                            If TaxStatus = True Then
                                For k = 1 To intColumnCount - 3
                                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(k = intColumnCount - 3, "BorderRightSilver", "BorderRight") & " BorderTopSilver questions Bold'>&nbsp;</td>")
                                Next
                            Else
                                For k = 1 To intColumnCount - 5
                                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(k = intColumnCount - 5, "BorderRightSilver", "BorderRight") & " BorderTopSilver questions Bold'>&nbsp;</td>")
                                Next
                            End If
                            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                            blnGroup1Printed = True
                        End If
                        ' -------------------------------------------------------------------------

                        ' ---- Print Group Header 2 -----------------------------------------------
                        If Trim(strGroupID2) <> "" And Not blnGroup2Printed Then
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTop questions Bold'>&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='left' valign='top' class='BorderTop questions Bold'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' align='left' valign='top' class='BorderRight BorderTop questions Bold'>" & Trim(strGroupName2) & "</td>")
                            If TaxStatus = True Then
                                For k = 1 To intColumnCount - 3
                                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(k = intColumnCount - 3, "BorderRightSilver", "BorderRight") & " BorderTop questions Bold'>&nbsp;</td>")
                                Next
                            Else
                                For k = 1 To intColumnCount - 5
                                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(k = intColumnCount - 5, "BorderRightSilver", "BorderRight") & " BorderTop questions Bold'>&nbsp;</td>")
                                Next
                            End If
                            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                            blnGroup2Printed = True
                        End If
                        ' -------------------------------------------------------------------------

                        ' ---- Print Group Header 3 -----------------------------------------------
                        If Trim(strGroupID3) <> "" And Not blnGroup3Printed Then
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTop questions Bold'>&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='4%' align='left' valign='top' class='BorderTop questions Bold'>&nbsp;&nbsp;&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' align='left' valign='top' class='BorderRight BorderTop questions Bold'>" & Trim(strGroupName3) & "</td>")
                            If TaxStatus = True Then
                                For k = 1 To intColumnCount - 3
                                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(k = intColumnCount - 3, "BorderRightSilver", "BorderRight") & " BorderTop questions Bold'>&nbsp;</td>")
                                Next
                            Else
                                For k = 1 To intColumnCount - 5
                                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(k = intColumnCount - 5, "BorderRightSilver", "BorderRight") & " BorderTop questions Bold'>&nbsp;</td>")
                                Next
                            End If
                            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                            blnGroup3Printed = True
                        End If
                        ' -------------------------------------------------------------------------

                        ' ---- Initialize Variables -----------------------------------------------
                        strInvRowID = Trim(dtTemp.Rows(i).Item("_h_pRowID"))
                        strInvoiceNo = Trim(dtTemp.Rows(i).Item("Invoice_Number"))
                        strInvoiceDt = MISReportFx.CommonFxn.DateCheck.DateToString(dtTemp.Rows(i).Item("Invoice_Date"), MISReportFx.DateFormat, False)
                        strICNo = Trim(dtTemp.Rows(i).Item("IC_No"))
                        strCommissionDt = MISReportFx.CommonFxn.DateCheck.DateToString(dtTemp.Rows(i).Item("Commission_Note_Date"), MISReportFx.DateFormat, False)
                        strCustomer = Trim(dtTemp.Rows(i).Item("Customer_"))
                        strVendor = Trim(dtTemp.Rows(i).Item("Vendor_"))
                        strPOLevel = Trim(dtTemp.Rows(i).Item("PO_Level"))
                        strPOCategory = Trim(dtTemp.Rows(i).Item("PO_Category"))

                        strPortOfDischarge = Trim(dtTemp.Rows(i).Item("Port_of_Discharge"))
                        strShipToName = Trim(dtTemp.Rows(i).Item("ShipToName"))

                        strInvCurrencyID = Trim(dtTemp.Rows(i).Item("Invoice_CurrencyID"))
                        strInvCurrency = Trim(dtTemp.Rows(i).Item("Invoice_Currency"))
                        strFCRDt = MISReportFx.CommonFxn.DateCheck.DateToString(dtTemp.Rows(i).Item("FCR_Date"), MISReportFx.DateFormat, False)
                        strAWBNo = Trim(dtTemp.Rows(i).Item("AWB_No"))
                        strAWBDt = MISReportFx.CommonFxn.DateCheck.DateToString(dtTemp.Rows(i).Item("AWB_Date"), MISReportFx.DateFormat, False)
                        strSailOutDt = MISReportFx.CommonFxn.DateCheck.DateToString(dtTemp.Rows(i).Item("Sailed_out"), MISReportFx.DateFormat, False)
                        If TaxStatus = True Then
                            dblTaxAmount = dtTemp.Rows(i).Item("TaxAmount")
                            dblNetAmount = dtTemp.Rows(i).Item("NetAmount")
                        End If
                        dblInvValue = dtTemp.Rows(i).Item("Invoice_Value")
                        dblT3InvValue += dblInvValue : dblT2InvValue += dblInvValue
                        dblT1InvValue += dblInvValue : dblGInvValue += dblInvValue
                        AddToCurrencyTotals(strInvCurrencyID, dblInvValue)
                        ' -------------------------------------------------------------------------

                        ' ---- Compute PO / Item String & SKIP Records ----------------------------
                        strPONo = "" : strItemRef = ""
                        While i < dtTemp.Rows.Count     ' Group 3 Loop
                            If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") _
                                Or strGroupID3 <> dtTemp.Rows(i).Item("GroupID3") Or strInvRowID <> Trim(dtTemp.Rows(i).Item("_h_pRowID")) Then Exit While

                            strValue = Trim(dtTemp.Rows(i).Item("Buyer_PO_No"))
                            If Trim(strValue) = "" Then strValue = Trim(dtTemp.Rows(i).Item("IIPONo"))
                            If InStr(strPONo, "|" & strValue & "|") < 1 Then strPONo &= "|" & strValue & "|"

                            strValue = Trim(dtTemp.Rows(i).Item("CustomerItemRef"))
                            If Trim(strValue) = "" Then
                                If MISReportFx.CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                                    strValue = Trim(dtTemp.Rows(i).Item("ItemNo"))
                                Else
                                    strValue = MISReportFx.FrontObject.removeZeros(dtTemp.Rows(i).Item("ItemNo"), 2)
                                End If
                            End If
                            If InStr(strItemRef, "|" & strValue & "|") < 1 Then strItemRef &= "|" & strValue & "|"

                            i += 1
                        End While
                        strPONo = Replace(Replace(strPONo, "||", ", "), "|", "")
                        strItemRef = Replace(Replace(strItemRef, "||", ", "), "|", "")
                        ' -------------------------------------------------------------------------

                        ' ---- Print Details ------------------------------------------------------
                        iSr += 1
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTop questions'>&nbsp;" & Format(iSr, "0") & "</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' width='6%' align='left' valign='top' class='BorderTop questions'>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</td>")

                        strAnchor = "<A class='questions' href='javascript:CallForm(" _
                            & Chr(34) & "INVE" & Chr(34) & ", " & Chr(34) & strInvRowID & Chr(34) & ", " _
                            & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ")'>"

                        ' Invoice Number
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight BorderTop questions'>" & strAnchor & strInvoiceNo & "</a>&nbsp;</td>")

                        '' Invoice Date
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='left' valign='top' class='BorderRight BorderTop questions'>" & strInvoiceDt & "&nbsp;</td>")

                        ' Customer
                        If Val(strXValueIdx(0)) <> 1 And Val(strXValueIdx(1)) <> 1 And Val(strXValueIdx(2)) <> 1 Then
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight BorderTop questions'>" & strCustomer & "&nbsp;</td>")
                        End If

                        ' Vendor
                        If Val(strXValueIdx(0)) <> 11 And Val(strXValueIdx(1)) <> 11 And Val(strXValueIdx(2)) <> 11 Then
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight BorderTop questions'>" & strVendor & "&nbsp;</td>")
                        End If

                        ' PO Level
                        If Val(strXValueIdx(0)) <> 57 And Val(strXValueIdx(1)) <> 57 And Val(strXValueIdx(2)) <> 57 Then
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight BorderTop questions'>" & strPOLevel & "&nbsp;</td>")
                        End If

                        ' PO No.
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight BorderTop questions'>" & strPONo & "&nbsp;</td>")

                        ' Item Ref
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight BorderTop questions'>" & strItemRef & "&nbsp;</td>")

                        ' PO Category
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight BorderTop questions'>" & strPOCategory & "&nbsp;</td>")

                        ' Ship To
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight BorderTop questions'>" & strShipToName & "&nbsp;</td>")

                        ' Port of Discharge
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight BorderTop questions'>" & strPortOfDischarge & "&nbsp;</td>")

                        ' Sailed-out Date
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='left' valign='top' class='BorderRight BorderTop questions'>" & strSailOutDt & "&nbsp;</td>")

                        ' IC No.
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight BorderTop questions'>" & strICNo & "&nbsp;</td>")

                        ' Commission Date
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='left' valign='top' class='BorderRight BorderTop questions'>" & strCommissionDt & "&nbsp;</td>")

                        If TaxStatus = True Then
                            ' Tax Value ------by vijay
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='right' valign='top' class='BorderRight BorderTop questions'>" & dblTaxAmount.ToString & "&nbsp;</td>")

                            ' Net Value ------by vijay
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='right' valign='top' class='BorderRight BorderTop questions'>" & dblNetAmount.ToString & "&nbsp;</td>")

                        End If
                        ' Invoice Currency
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight BorderTop questions'>" & strInvCurrency & "&nbsp;</td>")


                        ' Invoice Value
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='right' valign='top' class='BorderRightSilver BorderTop questions'>" & IIf(dblInvValue = 0, "&nbsp;", Format(dblInvValue, "##,##0.00;(##,##0.00)")) & "</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        ' -------------------------------------------------------------------------

                    Loop       ' Detail Loop
                    '' ---- Print Group 3 Footer - Totals --------------------------------------
                    If Trim(strGroupName3) <> "" And dblT3InvValue > dblInvValue Then
                        PrintCurrencyTotals(3, "Sub Total [" & Trim(strGroupName3) & "]")
                        'MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                        'MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderRight BorderTop questions'>&nbsp;</td>")
                        'MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' width='6%' width='2%' nowrap class='BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                        'MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='19%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>Sub Total&nbsp;</td>")
                        'For k = 1 To intColumnCount - 7
                        '    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight BorderTop questions Bold'>&nbsp;</td>")
                        'Next
                        'MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap colspan='2' align='right' valign='top' class='BorderRightSilver BorderTop questions Bold'>" & IIf(dblT3InvValue = 0, "", Format(dblT3InvValue, "##,##0.00;(##,##0.00)")) & "</td>")
                        'MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                    End If
                    ' -------------------------------------------------------------------------
                End While       ' Group 3 Loop
                '' ---- Print Group 2 Footer - Totals --------------------------------------
                If Trim(strGroupName2) <> "" And dblT2InvValue > dblT3InvValue Then
                    PrintCurrencyTotals(2, "Sub Total [" & Trim(strGroupName2) & "]")
                    'MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                    'MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderRight BorderTop questions'>&nbsp;</td>")
                    'MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='4%' width='2%' nowrap class='BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                    'MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='21%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>Sub Total&nbsp;</td>")
                    'For k = 1 To intColumnCount - 7
                    '    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight BorderTop questions Bold'>&nbsp;</td>")
                    'Next
                    'MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap colspan='2' align='right' valign='top' class='BorderRightSilver BorderTop questions Bold'>" & IIf(dblT2InvValue = 0, "", Format(dblT2InvValue, "##,##0.00;(##,##0.00)")) & "</td>")
                    'MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                End If
                ' -------------------------------------------------------------------------
            Loop       ' Group Loop
            ' ---- Print Group 1 Footer - Totals --------------------------------------
            If Trim(strGroupName1) <> "" And dblT1InvValue > dblT2InvValue Then
                PrintCurrencyTotals(1, "Total [" & Trim(strGroupName1) & "]")
                'MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                'MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderRight BorderTop questions'>&nbsp;</td>")
                'MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='1' width='2%' width='2%' nowrap class='BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                'MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' width='23%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>Total&nbsp;</td>")
                'For k = 1 To intColumnCount - 7
                '    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRight BorderTop questions Bold'>&nbsp;</td>")
                'Next
                'MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap colspan='2' align='right' valign='top' class='BorderRightSilver BorderTop questions Bold'>" & IIf(dblT1InvValue = 0, "", Format(dblT1InvValue, "##,##0.00;(##,##0.00)")) & "</td>")
                'MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            End If
            ' -------------------------------------------------------------------------
        End While       ' Group Loop

        ' ---- Print Summary - Grand Totals ---------------------------------------
        PrintCurrencyTotals(0, "Grand Total")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td colspan='" & intColumnCount & "' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
        'MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
        'MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questions'>&nbsp;</td>")
        'MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='4' width='25%' align='left' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>Grand Total&nbsp;</td>")
        'For k = 1 To intColumnCount - 7
        '    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>&nbsp;</td>")
        'Next
        'MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap colspan='2' align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>" & IIf(dblGInvValue = 0, "", Format(dblGInvValue, "##,##0.00;(##,##0.00)")) & "</td>")
        'MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</table><br /><br /><br />")
        ' -------------------------------------------------------------------------

    End Sub
    Public Sub FormatReportColumn(ByVal intMode As Integer)
        Dim strColumnHeading As String
        strColumnHeading = ""
        If Trim(strXCaption(0)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(2))
        Dim TaxStatus As Boolean = Val(MISReportFx.CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~93~01")) > 0
        strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & "Invoice No."

        intColumnCount = 16
        MISReportFx.PutValue(intMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td width='2%' align=center valign=middle class='silver BorderLeftSilver BorderTopSilver BorderRightWhite questions Bold'>Sr.</td>")
        MISReportFx.PutValue(intMode, "<td colspan='4' width='25%' align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>")
        MISReportFx.PutValue(intMode, "" & strColumnHeading & "</td>")

        MISReportFx.PutValue(intMode, "<td align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Invoice Date</td>")

        If Val(strXValueIdx(0)) <> 1 And Val(strXValueIdx(1)) <> 1 And Val(strXValueIdx(2)) <> 1 Then
            MISReportFx.PutValue(intMode, "<td align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Customer</td>")
            intColumnCount += 1
        End If
        If Val(strXValueIdx(0)) <> 11 And Val(strXValueIdx(1)) <> 11 And Val(strXValueIdx(2)) <> 11 Then
            MISReportFx.PutValue(intMode, "<td align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Vendor</td>")
            intColumnCount += 1
        End If
        If Val(strXValueIdx(0)) <> 57 And Val(strXValueIdx(1)) <> 57 And Val(strXValueIdx(2)) <> 57 Then
            MISReportFx.PutValue(intMode, "<td align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>PO Level</td>")
            intColumnCount += 1
        End If

        MISReportFx.PutValue(intMode, "<td align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>PO No.</td>")
        MISReportFx.PutValue(intMode, "<td align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Item Ref</td>")
        MISReportFx.PutValue(intMode, "<td align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>PO Category</td>")
        MISReportFx.PutValue(intMode, "<td align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Ship To</td>")
        MISReportFx.PutValue(intMode, "<td align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Port of<br />Discharge</td>")
        MISReportFx.PutValue(intMode, "<td align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Sailed-out</td>")
        MISReportFx.PutValue(intMode, "<td align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>IC No.</td>")
        MISReportFx.PutValue(intMode, "<td align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Commission<br />Note Date</td>")
        If TaxStatus = True Then
            MISReportFx.PutValue(intMode, "<td align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Tax<br />Value</td>")
            MISReportFx.PutValue(intMode, "<td align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Net<br />Value</td>")
        End If
        MISReportFx.PutValue(intMode, "<td colspan='2' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Invoice Value</td>")
        MISReportFx.PutValue(intMode, "</tr>")


    End Sub
    Private Function GetAnchorString(ByVal ReplaceStringValue As String, Optional ByVal Detail As Boolean = True) As String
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

#Region " Currency wise Totals "
    Private Sub InitializeCurrencyTotals(ByVal intLevel As Integer)
        Dim iRowLoop, iColLoop As Integer
        For iRowLoop = 0 To dtCurr.Rows.Count - 1
            For iColLoop = intLevel To 3
                dtCurr.Rows(iRowLoop).Item("T" & iColLoop & "Value") = 0
            Next
        Next
    End Sub
    Private Sub AddToCurrencyTotals(ByVal strCurrencyID As String, ByVal dblInvoiceValue As Double)

        Dim drCurr() As DataRow
        drCurr = dtCurr.Select("Invoice_CurrencyID = '" & Trim(strCurrencyID) & "' ")
        If drCurr.Length < 1 Then Exit Sub

        drCurr(0).Item("T3Value") = Val(drCurr(0).Item("T3Value")) + dblInvoiceValue
        drCurr(0).Item("T2Value") = Val(drCurr(0).Item("T2Value")) + dblInvoiceValue
        drCurr(0).Item("T1Value") = Val(drCurr(0).Item("T1Value")) + dblInvoiceValue
        drCurr(0).Item("T0Value") = Val(drCurr(0).Item("T0Value")) + dblInvoiceValue
    End Sub
    Private Sub PrintCurrencyTotals(ByVal intLevel As Integer, ByVal strCaption As String)
        Dim iRowLoop, k, iSr As Integer
        Dim dblInvoiceValue As Double
        Dim strCurrencyDs, strTop, strRight, strBG As String
        Dim TaxStatus As Boolean = Val(MISReportFx.CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~93~01")) > 0

        strBG = IIf(intLevel < 1, "class='silver'", IIf((intReportLevel < 3 And intLevel = 2) Or (intLevel = 1), "class='yellow'", ""))
        strTop = IIf(intLevel < 1, "BorderTopWhite ", "BorderTop ")
        strRight = IIf(intLevel < 1, "BorderRightWhite ", "BorderRight ")
        iSr = 0
        For iRowLoop = 0 To dtCurr.Rows.Count - 1
            strCurrencyDs = Trim(dtCurr.Rows(iRowLoop).Item("Invoice_Currency"))
            If Trim(strCurrencyDs) = "" Then strCurrencyDs = "&nbsp;"
            dblInvoiceValue = Val(dtCurr.Rows(iRowLoop).Item("T" & intLevel & "Value"))
            If dblInvoiceValue > 0 Then
                strTop = IIf(intLevel < 1, IIf(iSr < 1, "BorderTopSilver ", "BorderTopWhite "), "BorderTop ")

                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & strBG & ">")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver " & strRight & " " & IIf(iSr < 1, strTop, "") & " questions'>&nbsp;</td>")
                If intLevel > 0 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='" & (intLevel) & "' nowrap class='" & IIf(iSr < 1, strTop, "") & " questions'>&nbsp;&nbsp;&nbsp;</td>")
                End If
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='" & (4 - intLevel) & "' align='left' valign='top' class='" & strRight & " " & IIf(iSr < 1, strTop, "") & " questions Bold'>" & IIf(iSr < 1, strCaption, "") & "&nbsp;</td>")
                If TaxStatus = True Then
                    For k = 1 To intColumnCount - 5
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & strRight & " " & IIf(iSr < 1, strTop, "") & " questions Bold'>&nbsp;</td>")
                    Next
                Else
                    For k = 1 To intColumnCount - 7
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & strRight & " " & IIf(iSr < 1, strTop, "") & " questions Bold'>&nbsp;</td>")
                    Next
                End If
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='right' valign='top' class='" & strRight & " " & strTop & " questions Bold'>" & Trim(strCurrencyDs) & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='right' valign='top' class='BorderRightSilver " & strTop & " questions Bold'>" & Format(dblInvoiceValue, "##,##0.00;(##,##0.00)") & "</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

                iSr += 1
            End If
        Next
    End Sub
#End Region

#Region " Build Query "
    Public Function GenerateCommissionStatementQuery() As String
        Dim strQuery, strView, strDateField, strWhere As String
        Dim TaxStatus As Boolean = Val(MISReportFx.CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~93~01")) > 0
        strDateField = "" : strWhere = ""
        ' -- Date Field ----------------------------------------------------
        Select Case Val(arrParamString(24))
            Case 1        ' Date of Invoice
                strDateField = "iHdr.InvDt"
            Case 11          ' Date of AWB
                strDateField = "VesselAWBDtl.AWBDate"
            Case 12          ' Date of AWB
                strDateField = "VesselHeader.ActETD"
            Case 19         ' Commission Note Date
                strDateField = "iHdr.CommissionDt"
            Case 21         ' FCR Date
                strDateField = "iHdr.FCRDate"
            Case 22         ' Payment Due
                strDateField = "iHdr.PaymentDueDt"
            Case 23         ' Doc Sent Due
                strDateField = "iHdr.DocSentDt"
            Case 24         ' Confirm Rec Date
                strDateField = "iHdr.DocRcptDt"
            Case 25         ' Payment Receipt Date
                strDateField = "iHdr.PayDt"
            Case Else       ' ALL
                ' DO Nothing
        End Select
        If Trim(strDateField) <> "" Then
            strWhere &= " And " & strDateField & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                " And DateAdd(d, -1, " & strDateField & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
        End If
        ' ------------------------------------------------------------------

        ' -- Status --------------------------------------------------------
        Select Case Val(arrParamString(25))
            Case 0        ' Payment Not Received
                strWhere &= " And iHdr.PayDt is null "
            Case 1        ' FCR Not Define
                strWhere &= " And iHdr.FCRDate is null "
            Case 2        ' Docs Sent Date
                strWhere &= " And iHdr.DocSentDt is null "
            Case 3        ' Docs Not Recipt
                strWhere &= " And iHdr.DocRcptDt is null "
            Case 18       ' Commission Note Pending
                strWhere &= " And iHdr.CommissionDt is null "
            Case 19       ' Commission Note Raised
                strWhere &= " And iHdr.CommissionDt is not null "
            Case Else        'All
        End Select
        ' ------------------------------------------------------------------

        ' -- Build View ----------------------------------------------------
        strView = " Select " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, "

        strView &= " iHdr.pRowID As _h_pRowID, ISNULL(Cust.DisplayName,'') as Customer_, ISNULL(gdShipTo.DisplayName,'') as ShipToName, " & _
            " ISNULL(Ven.DisplayName,'') as Vendor_, ISNULL(lrST.UserName,'') as LR_, " & _
            " iHdr.InvNo As Invoice_Number, iHdr.InvDt As Invoice_Date, " & _
            " VesselAWBDtl.AWBNO AS AWB_No, VesselAWBDtl.AWBDate As AWB_Date, VesselHeader.ActETD As Sailed_out, " & _
            " ISNULL(iHdr.vInvoiceValue, 0) As Invoice_Value, " & _
            " " & _
            " IC_Sr_No = (CASE cust.ICNumber WHEN 2 THEN ISNULL(iHdr.ICSeqNo1,0) WHEN 7 THEN '' ELSE ISNULL(iHdr.ICSeqNo,0) END), " & _
            " IC_No = (CASE WHEN ISNULL(iHdr.ICNo,'') <> '' Or ISNULL(cust.ICNumber,0) = 7 THEN ISNULL(iHdr.ICNo,'') " & _
            "               ELSE dbo.GetInvoiceICNo( cust.ICFormat, cust.ICNumber, iHdr.ICSeqNo, iHdr.ICSeqNo1, iHdr.ICNo, '" & Replace(Trim(MISReportFx.CommonFxn.Company.Company.Item("CompanyAbbrv")), "'", "''") & "', Zone.Abbrv, Right(Datepart(yy,iHdr.InvDt),2)," & Val(MISReportFx.CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~71~64")) & ") " & _
            "           END), " & _
            " " & _
            " iHdr.CommissionDt As Commission_Note_Date, iHdr.FCRNo as FCR_No, iHdr.FCRDate as FCR_Date, iHdr.PaymentDueDt As Payment_Due_Date, " & _
            " DateDiff( day, iHdr.PaymentDueDt, getdate()) As No_of_Days_Overdue, " & _
            " iHdr.DocSentDt As Document_Sent_Date, iHdr.DocRcptDt  As Document_Receiving_Date, " & _
            " iHdr.PayDt As Payment_Receipt_Date, ISNULL(iHdr.vPaid,0) As Payment_Receipt_Amount, " & _
            " ISNULL(GenPortD.MainDescr, '') As Port_of_Discharge, " & _
            " ISNULL(iHdr.CurrencyID,'') As Invoice_CurrencyID, Invoice_Currency=Case ISNULL(CurInv.Abbrv,'') when '' then ISNULL(CurInv.MainDescr,'') else ISNULL(CurInv.Abbrv,'') end, " & _
            " " & _
            " BOHdr.pRowID As _h_POHdrID, ISNULL(BOHdr.BuyerPoNo,'') As Buyer_PO_No, BOHdr.IIPONo, " & _
            " BOSet.pRowID As _h_BOSetID, ISNULL(BOSet.CustomerItemRef,'') as CustomerItemRef, ISNULL(BOSetItem.ItemNo,'') As ItemNo, " & _
            " ISNULL(gdPOLevel.MainDescr,'') As PO_Level, ISNULL(gdPOCategory.MainDescr,'') As PO_Category " & _
          IIf(TaxStatus = True, "  ,isnull(dn1.TaxAmount,0)TaxAmount,isnull(dn1.NetAmount,0)NetAmount ", "") & _
            " " & _
            " From InvoiceHdr iHdr " & _
            " Inner Join AssoHeader Cust On Cust.pRowID = iHdr.CustomerID " & _
            " Inner Join AssoHeader Ven On Ven.pRowID = iHdr.VendorID " & _
            " Inner Join VesselAWBDtl On VesselAWBDtl.pRowID = iHdr.AWBNO " & _
            " Inner Join VesselHeader On VesselHeader.pRowID = VesselAWBDtl.VesselHdrID " & _
            " Left Join GenMSt GenP On GenP.pGenRowID = iHdr.PaymentID " & _
            " Left Join SubTeamHeader lrST on lrST.pRowID = iHdr.LRID " & _
            " Left join GenMst GenPortD On GenPortD.pGenRowID = iHdr.PortOfDischarge " & _
            " Left Join Genmst CurInv on CurInv.pGenRowID=iHdr.CurrencyID and CurInv.Genid='180' " & _
            " " & _
            " Inner Join InvoicePODtl InvItem  On InvItem.InvHdrID = iHdr.pRowID " & _
            " Inner Join POItemHdr BOSet On BOSet.pRowID = InvItem.PoItemHdrID  " & _
            " Inner Join POHdr BOHdr On BOHdr.pRowID = BOSet.POID  " & _
            " Left Join ItemMst BOSetItem on BOSetItem.pRowID = BOSet.ItemID " & _
            " Left Join GenMst gdPOLevel On gdPOLevel.GenID='350' And gdPOLevel.pGenRowID = BOHdr.POLevelID " & _
            " Left Join GenMst gdPOCategory On gdPOCategory.GenID='450' And gdPOCategory.pGenRowID = BOHdr.POCatgID  " & _
            " Left join AssoAddress CustZ on CustZ.AddrType='01' And CustZ.AssoID = Cust.pRowID   " & _
            " Left join GenMst Zone on Zone.GenID = '205' And CustZ.ZoneID = Zone.pGenRowID  " & _
            " Left join AssoAddress gdShipTo on gdShipTo.pRowID = iHdr.ShipTo " & _
            "  LEFT JOIN DNHdr DN1 on dn1.AssoID =ven.pRowID " & _
            " 	" & strJoinON & " " & _
            " Where Convert(int, iHdr.POType) < 20 And iHdr.AWBNO is not null And VesselHeader.ActETD is not null " & _
            "       " & strWhere & " " & strAddOnWhere & " "
        ' ------------------------------------------------------------------

        ' =================== Build Main Queries ==================================================================
        ' -- Load Data -----------------------------------------------------
        strQuery = " " & strView & " " & _
            " Order By GroupName1, GroupName2, GroupName3, " & _
            "       Commission_Note_Date, AWB_Date, Invoice_Date, " & _
            "       Invoice_Number, _h_pRowID, _h_POHdrID, _h_BOSetID "
        ' ------------------------------------------------------------------
        ' -- Load Currency wise Records ------------------------------------
        strQuery &= "           " & Chr(253) & "           " & _
            " Select v.Invoice_CurrencyID, v.Invoice_Currency, /*SUM(Invoice_Value) */ " & _
            "       Convert(money,0) As T0Value, Convert(money,0) As T1Value, " & _
            "       Convert(money,0) As T2Value, Convert(money,0) As T3Value " & _
            " From (" & strView & ") v " & _
            " Group By v.Invoice_CurrencyID, v.Invoice_Currency " & _
            " Order By v.Invoice_Currency "
        ' ------------------------------------------------------------------
        ' =========================================================================================================
        Return strQuery
    End Function
    Private Function GetAdditionalCriteria() As String
        Dim strSelQry As String

        strSelQry = ""
        ' -- Team Filter --------------------------------------------------
        strSelQry &= " And " & MISReportFx.POFxn.GetUserInPOTeamCount(, "BOHdr", MISReportFx.ContactType, MISReportFx.UserID, MISReportFx.IsSrMgmt, MISReportFx.ContactID, MISReportFx.AssoContactID) & " > 0 "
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

        ' PO Category
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("BOHdr.POCatgID", arrParamString(83))

        ' L R
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("iHdr.LRID", arrParamString(84))

        ' Currency
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("iHdr.CurrencyID", arrParamString(85))

        ' PO Level
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("BOHdr.POLevelID", arrParamString(86))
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
