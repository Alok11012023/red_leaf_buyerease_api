Imports Microsoft.VisualBasic
Imports System.Web.Mail
Imports System.Web
Imports System.Web.Configuration

Public Class CashRequirement
    Private MISReportFx As MISReports
    Private ds As DataSet
    Private dtTemp, dtCol As DataTable

    Private arrParamString(), arrParamText(), arrMoreParamInfo(), strRowDataString As String
    Private intReportLevel, intColumnCount As Int16
    Private blnDetailed As Boolean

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

    End Sub

    Public Sub GenerateMISReport()
        Dim strQry, strValue As String
        strQry = ""
        If arrParamString(26) = "7" Then blnDetailed = True
        If Trim(arrParamString(58)) = "" Then
            If arrParamString(27) = "1" Then        'Value = Invoice
                arrParamString(58) = "_2_3_4_"
            Else : arrParamString(58) = "_0_1_2_"   'Value = Order
            End If
        End If

        ' ============== Fetch Data ======================================================================
        MISReportFx.ProcessMessage = "Retrieving Data.."

        ' ---- Build Query ----------------------------------------------
        strQry = GenerateCashReqQuery()
        ' ---------------------------------------------------------------

        ' -- Execute Query ----------------------------------------------
        Try
            ds = MISReportFx.CommonFxn.GetData(strQry)

            dtTemp = ds.Tables(0)
            dtTemp.DefaultView.Sort = "PaymentStartDate,PaymentEndDate"
            dtCol = dtTemp.DefaultView.ToTable(True, "PaymentStartDate", "PaymentEndDate")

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
        If blnDetailed Then
            GenerateCashReqDetailedReport(MISReportFx.OpenMode)
        Else : GenerateCashReqReport(MISReportFx.OpenMode)
        End If

        ' ---------------------------------------------------------------

    End Sub

#Region " Generate Report "
    Private Sub GenerateCashReqReport(ByVal intMode As Integer)
        Dim sPOID, strAnchor As String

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

        Dim sVal1, sVal2 As String
        sVal1 = "" : sVal2 = ""
        Dim dr() As DataRow
        Dim dToPay, dToRec, dPartyToPayTtl, dPartyToRecTtl, dToPayTtl(dtCol.Rows.Count), dToRecTtl(dtCol.Rows.Count), dGrandToPayTtl, dGrandToRecTtl As Double

        For i = 0 To dtTemp.Rows.Count - 1
            sVal1 = Trim(dtTemp.Rows(i).Item("PartyID"))
            If sVal1 = sVal2 Then Continue For

            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' nowrap valign='top' class=' BorderRight BorderTop questext2'>&nbsp;" & Trim(dtTemp.Rows(i).Item("Party")) & "&nbsp;</td>")
            dPartyToPayTtl = 0 : dPartyToRecTtl = 0

            For j = 0 To dtCol.Rows.Count - 1
                dToPay = 0 : dToRec = 0
                dr = dtTemp.Select("PartyID = '" & sVal1 & "' And PaymentStartDate = '" & dtCol.Rows(j).Item("PaymentStartDate") & "' And PaymentEndDate = '" & dtCol.Rows(j).Item("PaymentEndDate") & "'")

                If dr.Length > 0 Then
                    For k = 0 To dr.Length - 1
                        dToPay = dToPay + dr(k).Item("ToPay")
                        dToRec = dToRec + dr(k).Item("ToReceive")
                    Next
                End If

                ' Calculate Right Side Totals
                dPartyToPayTtl = dPartyToPayTtl + dToPay
                dPartyToRecTtl = dPartyToRecTtl + dToRec

                ' Calculate Bottom Totals
                dToPayTtl(j) = dToPayTtl(j) + dToPay
                dToRecTtl(j) = dToRecTtl(j) + dToRec

                strAnchor = GetAnchorString("2~" & Format(CDate(dtCol.Rows(j).Item("PaymentStartDate")), "dd-MM-yyyy") & _
                                            "|3~" & Format(CDate(dtCol.Rows(j).Item("PaymentEndDate")), "dd-MM-yyyy") & "|82~" & sVal1 & _
                                            "|26~7|58~" & dtTemp.Rows(i).Item("Seq") & "|59~" & dtTemp.Rows(i).Item("Type"))
                ' Print  To Receive / To Pay
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class=' BorderRight BorderTop questext2 '>&nbsp;" & strAnchor & IIf(dToRec > 0, Format(dToRec, "##,##0.00;(##,###.00)"), "") & "&nbsp;</a></td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class=' BorderRight BorderTop questext2 '>&nbsp;" & strAnchor & IIf(dToPay > 0, Format(dToPay, "##,##0.00;(##,###.00)"), "") & "&nbsp;</a></td>")

            Next

            ' Calculate Grand Totals
            dGrandToPayTtl = dGrandToPayTtl + dPartyToPayTtl
            dGrandToRecTtl = dGrandToRecTtl + dPartyToRecTtl

            ' Print Right Side Total
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;" & Format(dPartyToRecTtl, "##,##0.00;(##,###.00)") & "&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;" & Format(dPartyToPayTtl, "##,##0.00;(##,###.00)") & "&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            sVal2 = sVal1
        Next

        ' ----- Print Bottom Totals --------------------------------------------
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>&nbsp;Grand Total&nbsp;</td>")

        For i = 0 To dtCol.Rows.Count - 1
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>&nbsp;" & Format(dToRecTtl(i), "##,##0.00;(##,###.00)") & "&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>&nbsp;" & Format(dToPayTtl(i), "##,##0.00;(##,###.00)") & "&nbsp;</td>")
        Next

        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>&nbsp;" & Format(dGrandToRecTtl, "##,##0.00;(##,###.00)") & "&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>&nbsp;" & Format(dGrandToPayTtl, "##,##0.00;(##,###.00)") & "&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

        ' ----- Print Differences ----------------------------------------------
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr >")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='left' valign='top' class='BorderLeftSilver BorderBottomSilver BorderRightSilver questext2 Bold'>&nbsp;Net Receive/<span style='color:red;'>Pay</span>&nbsp;</td>")

        For i = 0 To dtCol.Rows.Count - 1
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap colspan='2' align='center' valign='top' style='color:" & IIf(dToRecTtl(i) - dToPayTtl(i) < 0, "Red", "") & ";' class=' BorderBottomSilver BorderRightSilver questext2 Bold'>&nbsp;" & Format(dToRecTtl(i) - dToPayTtl(i), "##,##0.00;(##,###.00)") & "&nbsp;</td>")
        Next

        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' colspan='2' valign='top' style='color:" & IIf(dGrandToRecTtl - dGrandToPayTtl < 0, "Red", "") & ";'  class=' BorderBottomSilver BorderRightSilver questext2 Bold'>&nbsp;" & Format(dGrandToRecTtl - dGrandToPayTtl, "##,##0.00;(##,###.00)") & "&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr></table><br /><br /><br />")

    End Sub
    
    Private Function GetAnchorString(ByVal ReplaceStringValue As String, Optional ByVal Periodic As Boolean = True, Optional ByVal Detail As Boolean = False) As String
        Dim strAnchorString, strDrillParamInfo, strDrillParamText, strDrillFullText As String

        If MISReportFx.OpenMode > 5 Then Return ""

        ' ---- Initialize Values for Drill ----------------------------------------
        strDrillParamInfo = "" : strDrillParamText = "" : strDrillFullText = ""
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & "7" & Chr(34) & ", " _
             & Chr(34) & "MIS_CashReq" & Chr(34) & ", " _
             & Chr(34) & "403015000" & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamInfo, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillFullText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strRowDataString, "#", "%23"), "&", "%26") & Chr(34) & ")'>"
        ' -------------------------------------------------------------------------

        Return strAnchorString
    End Function
#End Region

#Region " Generate Report Detailed"
    Private Sub GenerateCashReqDetailedReport(ByVal intMode As Integer)
        Dim dblPrO, dblPO, sItemDescr, sPOID, strAnchor As String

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

        Dim sVal1, sVal2 As String
        sVal1 = "" : sVal2 = ""
        Dim dr() As DataRow
        Dim dToPay, dToRec, dPartyToPayTtl, dPartyToRecTtl, dToPayTtl(dtCol.Rows.Count), dToRecTtl(dtCol.Rows.Count), dGrandToPayTtl, dGrandToRecTtl As Double

        For i = 0 To dtTemp.Rows.Count - 1
            sVal1 = Trim(dtTemp.Rows(i).Item("PartyID"))

            strAnchor = GetDetailAnchor(dtTemp.Rows(i).Item("Seq"), dtTemp.Rows(i).Item("pRowID"), dtTemp.Rows(i).Item("Type"))

            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' nowrap valign='top' class=' BorderRight " & IIf(sVal1 <> sVal2, "BorderTop", "") & " questext2'>&nbsp;" & IIf(sVal1 <> sVal2, Trim(dtTemp.Rows(i).Item("Party")), "") & "&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' nowrap valign='top' class=' BorderRight BorderTop questext2'>&nbsp;" & strAnchor & Trim(dtTemp.Rows(i).Item("IDNo")) & "&nbsp;</a></td>")
            dPartyToPayTtl = 0 : dPartyToRecTtl = 0

            For j = 0 To dtCol.Rows.Count - 1
                dToPay = 0 : dToRec = 0
                dr = dtTemp.Select("PartyID = '" & sVal1 & "' And PaymentStartDate = '" & dtCol.Rows(j).Item("PaymentStartDate") & "' And PaymentEndDate = '" & dtCol.Rows(j).Item("PaymentEndDate") & "'")

                dToPay = dtTemp.Rows(i).Item("ToPay")
                dToRec = dtTemp.Rows(i).Item("ToReceive")

                ' Calculate Right Side Totals
                dPartyToPayTtl = dPartyToPayTtl + dToPay
                dPartyToRecTtl = dPartyToRecTtl + dToRec

                ' Calculate Vertical Totals
                dToPayTtl(j) = dToPayTtl(j) + dToPay
                dToRecTtl(j) = dToRecTtl(j) + dToRec

                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class=' BorderRight BorderTop questext2 '>&nbsp;" & IIf(dToRec > 0, strAnchor & Format(dToRec, "##,##0.00;(##,###.00)"), "") & "&nbsp;</a></td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class=' BorderRight BorderTop questext2 '>&nbsp;" & IIf(dToPay > 0, strAnchor & Format(dToPay, "##,##0.00;(##,###.00)"), "") & "&nbsp;</a></td>")

            Next

            ' Calculate Grand Totals
            dGrandToPayTtl = dGrandToPayTtl + dPartyToPayTtl
            dGrandToRecTtl = dGrandToRecTtl + dPartyToRecTtl

            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;" & Format(dPartyToRecTtl, "##,##0.00;(##,###.00)") & "&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;" & Format(dPartyToPayTtl, "##,##0.00;(##,###.00)") & "&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            sVal2 = sVal1
        Next

        ' ----- Print Bottom Totals --------------------------------------------
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>&nbsp;Grand Total&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderTopSilver BorderBottomSilver  questext2 Bold'>&nbsp;</td>")

        For i = 0 To dtCol.Rows.Count - 1
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>&nbsp;" & Format(dToRecTtl(i), "##,##0.00;(##,###.00)") & "&nbsp;</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>&nbsp;" & Format(dToPayTtl(i), "##,##0.00;(##,###.00)") & "&nbsp;</td>")
        Next

        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>&nbsp;" & Format(dGrandToRecTtl, "##,##0.00;(##,###.00)") & "&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>&nbsp;" & Format(dGrandToPayTtl, "##,##0.00;(##,###.00)") & "&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")


        '' ----- Print Differences ----------------------------------------------
        'MISReportFx.PutValue(MISReportFx.OpenMode, "<tr >")
        'MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='left' valign='top' class='BorderLeftSilver BorderBottomSilver BorderRightSilver questext2 Bold'>&nbsp;Net Receive/<span style='color:red;'>Pay</span>&nbsp;</td>")
        'MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align='left' valign='top' class='BorderBottomSilver  questext2 Bold'>&nbsp;</td>")

        'For i = 0 To dtCol.Rows.Count - 1
        '    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap colspan='2' align='center' valign='top' style='color:" & IIf(dToRecTtl(i) - dToPayTtl(i) < 0, "Red", "") & ";' class=' BorderBottomSilver BorderRightSilver questext2 Bold'>&nbsp;" & Format(dToRecTtl(i) - dToPayTtl(i), "##,##0.00;(##,###.00)") & "&nbsp;</td>")
        'Next

        'MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' colspan='2' valign='top' style='color:" & IIf(dGrandToRecTtl - dGrandToPayTtl < 0, "Red", "") & ";'  class=' BorderBottomSilver BorderRightSilver questext2 Bold'>&nbsp;" & Format(dGrandToRecTtl - dGrandToPayTtl, "##,##0.00;(##,###.00)") & "&nbsp;</td>")
        'MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</table><br /><br /><br />")

    End Sub
    Public Sub FormatReportColumn(ByVal intMode As Integer)
        Dim strColumnHeading, strValue, strCaptionID As String
        Dim dtSome1, dtSome2 As Date

        ' ----- Value in US$ / Rs. ---------------------------------------------
        If Val(arrParamString(30)) = 0 Then
            strColumnHeading = Trim(MISReportFx.CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name))
        Else
            strColumnHeading = Trim(MISReportFx.CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name))
        End If

        If blnDetailed Then
            ' ----- Get Caption for Second column ----------------------------------
            If Trim(arrParamString(59)) = "90" Then
                strValue = "PO No"
            ElseIf Trim(arrParamString(59)) = "99" OrElse arrParamString(27) = "1" Then
                strValue = "Invoice No"
            Else
                strCaptionID = IIf(Trim(arrParamString(59)) = "01", "32", IIf(Trim(arrParamString(59)) = "11", "34", IIf(Trim(arrParamString(59)) = "31", "36", "38")))
                strValue = MISReportFx.CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & strCaptionID & "~16")
            End If
        End If

        MISReportFx.PutValue(intMode, "<table id='tblHeader1' class='tblHeader1' cellspacing='0' cellpadding='2' border='0' width='100%'>")
        ' Row 1
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td width='2%' rowspan='3' align=center valign=middle class='Header silver BorderLeftSilver BorderTopSilver BorderRightSilver questext2 Bold'>&nbsp;Particular /</br> Party Name&nbsp;</td>")

        If blnDetailed Then
            MISReportFx.PutValue(intMode, "<td width='2%' rowspan='3' align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>&nbsp;" & strValue & "&nbsp;</td>")
        End If

        MISReportFx.PutValue(intMode, "<td colspan='" & ((dtCol.Rows.Count * 2) + 2) & "' align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>")
        MISReportFx.PutValue(intMode, "Value in " & strColumnHeading & "</td>")
        MISReportFx.PutValue(intMode, "</tr>")

        ' Row 2
        MISReportFx.PutValue(intMode, "<tr>")
        Dim sVal1 As String = ""
        For i = 0 To dtCol.Rows.Count
            If i < dtCol.Rows.Count Then
                dtSome1 = CDate(dtCol.Rows(i).Item("PaymentStartDate"))
                dtSome2 = CDate(dtCol.Rows(i).Item("PaymentEndDate"))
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
            MISReportFx.PutValue(intMode, "<td colspan='2' align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>")
            MISReportFx.PutValue(intMode, strValue & "</td>")
        Next
        MISReportFx.PutValue(intMode, "</tr>")

        ' Row 3
        MISReportFx.PutValue(intMode, "<tr>")
        For i = 0 To dtCol.Rows.Count
            MISReportFx.PutValue(intMode, "<td align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>&nbsp;To Receive&nbsp;</td>")
            MISReportFx.PutValue(intMode, "<td align=center valign=middle class='Header silver BorderTopSilver BorderRightSilver questext2 Bold'>&nbsp;To Pay&nbsp;</td>")
        Next
        MISReportFx.PutValue(intMode, "</tr>")
    End Sub
    Private Function GetDetailAnchor(ByVal iRecType As Integer, ByVal sRowID As String, ByVal sType As String) As String
        Dim sMasterType, sAnchorString, sParam1, sParam2, sParam3, sParam4, sParam5, sParam6 As String

        If MISReportFx.OpenMode > 5 Then Return ""

        ' ---- Initialize Values --------------------------------------------------
        sParam1 = "" : sParam2 = "" : sParam3 = "" : sParam4 = "" : sParam5 = "" : sParam6 = ""

        Select Case iRecType
            Case 0          ' Vendor PO
                sMasterType = "VPO_ENT"
                sParam1 = IIf(sType = "01", "302041000", IIf(sType = "11", "302044000", IIf(sType = "31", "302046000", "302048000"))) ' OptionID
                sParam2 = sType             ' Type
                sParam3 = "2"               ' Mode
                sParam4 = IIf(sType = "01", "32", IIf(sType = "11", "34", IIf(sType = "31", "36", "38"))) ' Caption ID
                sParam5 = sRowID            ' pRowID
            Case 1          ' Customer PO
                sMasterType = "BPO"
                sParam1 = sRowID            ' pRowID
                sParam2 = "301015000"       ' OptionID
            Case 2          ' General Invoice
                sMasterType = "GeneralInvoiceEntry"
                sParam1 = "301035000"       ' OptionID
                sParam2 = "1"               ' Mode
                sParam3 = sRowID            ' pRowID   
            Case 3          ' VPO Invoice
                sMasterType = "VPOINV"
                sParam1 = sRowID            ' pRowID
                sParam2 = sType             ' Order Type
                sParam3 = "301035000"       ' OptionID 
            Case 4          ' Customer PO Invoice
                sMasterType = "INVE"
                sParam1 = sRowID            ' pRowID
        End Select
        ' -------------------------------------------------------------------------

        ' ---- Build Anchor -------------------------------------------------------
        sAnchorString = "<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & sMasterType & Chr(34) & ", " _
            & Chr(34) & sParam1 & Chr(34) & ", " _
            & Chr(34) & sParam2 & Chr(34) & ", " _
            & Chr(34) & sParam3 & Chr(34) & ", " _
            & Chr(34) & sParam4 & Chr(34) & ", " _
            & Chr(34) & sParam5 & Chr(34) & ", " _
            & Chr(34) & sParam6 & Chr(34) & ")'>"
        ' -------------------------------------------------------------------------

        Return sAnchorString
    End Function
#End Region

#Region " Build Query "
    Public Function GenerateCashReqQuery() As String
        Dim strView, strQry, strVPODate, strPODate, strInvDate, strPOInvDate, strVPOCur, strPOCur, strInvCur, strJoinVPOAmt, strJoinPOAmt, strJoinInvAmt, _
            strJoinPOInvAmt As String
        strQry = ""

        ' ----- Get Conversion Rate --------------------------------------------
        strVPOCur = IIf(Val(arrParamString(30)) = 0, "ISNULL(gdVPOCurr.ConvINR,1)", "ISNULL(gdVPOCurr.ConvUS,1)")
        strPOCur = IIf(Val(arrParamString(30)) = 0, "ISNULL(gdPOCurr.ConvINR,1)", "ISNULL(gdPOCurr.ConvUS,1)")
        strInvCur = IIf(Val(arrParamString(30)) = 0, "ISNULL(gdInvCurr.ConvINR,1)", "ISNULL(gdInvCurr.ConvUS,1)")


        ' ---- Get StartDate and EndDate ---------------------------------------
        strVPODate = "[dbo].[CalculateFlexiDate](" & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & ", " _
                    & " DateAdd(dd,ISNULL(gdPayTerm.numVal1,0),VPO.VPODate), " & Val(arrParamString(25)) & ", ##TYPE##)"

        strPODate = "[dbo].[CalculateFlexiDate](" & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & ", " _
                    & " DateAdd(dd,ISNULL(gdPayTerm.numVal1,0), ISNULL(POHdr.BuyerPODt,POHdr.ReciptDate)), " & Val(arrParamString(25)) & ", ##TYPE##)"

        strInvDate = "[dbo].[CalculateFlexiDate](" & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & ", " _
            & " ISNULL(inv.PmtDueDt, inv.InvoiceDate), " & Val(arrParamString(25)) & ", ##TYPE##)"

        strPOInvDate = "[dbo].[CalculateFlexiDate](" & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & ", " _
            & " inv.InvDt, " & Val(arrParamString(25)) & ", ##TYPE##)"

        ' -- Currency Conversion Joins -----------------------------------------
        ' VPO Amount
        strJoinVPOAmt = " Left Join GenCurrecyMst gdVPOCurr on gdVPOCurr.GenRowID = ISNULL(VPO.CurrencyID,'') " & _
            " 	And gdVPOCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
            " 			Where gdCurr1.GenRowID = gdVPOCurr.GenRowID " & _
            "               And " & IIf(Val(arrParamString(30)) = 0, "gdVPOCurr.ConvINR", "gdVPOCurr.ConvUS") & " > 0 " & _
            "               And gdCurr1.ConvDate <= VPO.VPODate " & _
            "           Order by ConvDate Desc) "

        ' Payment Amount
        strJoinPOAmt = " Left Join GenCurrecyMst gdPOCurr on gdPOCurr.GenRowID = ISNULL(POHdr.CurrencyID,'') " & _
            " 	And gdPOCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
            " 			Where gdCurr1.GenRowID = gdPOCurr.GenRowID " & _
            "               And " & IIf(Val(arrParamString(30)) = 0, "gdPOCurr.ConvINR", "gdPOCurr.ConvUS") & " > 0 " & _
            "               And gdCurr1.ConvDate <= POHdr.ReciptDate " & _
            "           Order by ConvDate Desc) "

        ' Invoice Amount
        strJoinInvAmt = " Left Join GenCurrecyMst gdInvCurr on gdInvCurr.GenRowID = (Select LCurrencyID From CompanyMaster) " & _
            " 	And gdInvCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
            " 			Where gdCurr1.GenRowID = gdInvCurr.GenRowID " & _
            "               And " & IIf(Val(arrParamString(30)) = 0, "gdInvCurr.ConvINR", "gdInvCurr.ConvUS") & " > 0 " & _
            "               And gdCurr1.ConvDate <= inv.InvoiceDate " & _
            "           Order by ConvDate Desc) "

        ' Invoice Amount
        strJoinPOInvAmt = " Left Join GenCurrecyMst gdInvCurr on gdInvCurr.GenRowID = ISNULL(inv.CurrencyID,'') " & _
            " 	And gdInvCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
            " 			Where gdCurr1.GenRowID = gdInvCurr.GenRowID " & _
            "               And " & IIf(Val(arrParamString(30)) = 0, "gdInvCurr.ConvINR", "gdInvCurr.ConvUS") & " > 0 " & _
            "               And gdCurr1.ConvDate <= inv.InvDt " & _
            "           Order by ConvDate Desc) "
        ' ------------------------------------------------------------------
        ' =================== Build Main Queries ==================================================================

        ' -- [Select Query - Cash Requirement] -------------------------------------------

        If InStr(arrParamString(58), "0") Then  ' Vendor PO
            strQry = " Select VPO.companyid,VPO.pRowID, VPO.IIVPONo As IDNo, VPO.VendorID As PartyID, Party = (Case VPO.VPOTypeID When '36' Then ISNULL(gmVen.MainDescr,'') Else ISNULL(Ven.DisplayName,'') End),  " & _
                " ToPay = (Case VPO.VPOTypeID When '36' Then (Select Sum(ISNULL(VPOMRPRef.ComponentValue,0)) From VPOMRPRef Where VPOMRPRef.VPOHdrID = VPO.pRowID ) " & _
                "           ELse (ISNULL(VPO.VPO_TotalAmt,0) + ISNULL(VPO.VPO_TotalTax,0)) End) * " & strVPOCur & " , 0 As ToReceive, " & _
                " " & Replace(strVPODate, "##TYPE##", "1") & " As PaymentStartDate ," & Replace(strVPODate, "##TYPE##", "2") & " As PaymentEndDate, 0 As Seq, " & _
                " VPO.VPOTypeID As Type " & _
                " From VPOHdr VPO  " & _
                " Left Join GenMst gdPayTerm On gdPayTerm.pGenRowID = VPO.PaymentTermID And gdPayTerm.GenID = '170' " & _
                " Left Join AssoHeader Ven On Ven.pRowID = VPO.VendorID  " & _
                " Left Join GenMst gmVen On gmVen.pGenRowID = VPO.VendorID And gmVen.GenID='445' And gmVen.numVal3=1  			" & _
                " " & strJoinVPOAmt & _
                " Where VPO.Status not in ('65','50') " & _
                 " And DateAdd(dd,ISNULL(gdPayTerm.numVal1,0),VPO.VPODate) >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    " And DateAdd(d, -1, DateAdd(dd,ISNULL(gdPayTerm.numVal1,0),VPO.VPODate) ) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " " & _
                " And ISNULL(VPO.VPO_TotalAmt,0) > 0  "
            '" " & IIf(Trim(arrParamString(81)) <> "", " And VPO.VendorID in ( " & Trim(arrParamString(81)) & ")", "")
        End If

        If InStr(arrParamString(58), "1") Then  ' Customer PO
            strQry &= IIf(strQry <> "", " UNION ", "")
            strQry &= " Select PoHdr.companyid,POHdr.pRowID, IDNo = (Case ISNULL(POHdr.BuyerPONo,'') When '' Then ISNULL(POHdr.IIPONo,'') Else ISNULL(POHdr.BuyerPONo,'') End) , " & _
                " POHdr.CustomerID As PartyID, ISNULL(Cust.DisplayName,'') as Party, 0 As ToPay," & _
                " ToReceive = ISNULL((Select Case When POHdr.POType = '01' Then Sum(((Qty * Price) * CommissionCustomerPage / 100) + ((Qty * Price) * CommissionVendorPage / 100))  Else Sum(Qty * Price) End From POItemHdr Where POID = POHdr.pRowID And Status not in (50,65) And Price > 0 And Qty > 0),0) * " & strPOCur & ",  " & _
                " " & Replace(strPODate, "##TYPE##", "1") & " As PaymentStartDate ," & Replace(strPODate, "##TYPE##", "2") & " As PaymentEndDate, 1 As Seq, " & _
                " '90' As Type " & _
                " From POHdr " & _
                " Left Join AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
                " Left Join GenMst gdPayTerm On gdPayTerm.pGenRowID = POHdr.PaymentID And gdPayTerm.GenID = '170' " & _
                " " & strJoinPOAmt & _
                " Where POHdr.Status Not In ('50','65') " & _
                " And DateAdd(dd,ISNULL(gdPayTerm.numVal1,0), ISNULL(POHdr.BuyerPODt,POHdr.ReciptDate))  >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                " And DateAdd(d, -1, DateAdd(dd,ISNULL(gdPayTerm.numVal1,0), ISNULL(POHdr.BuyerPODt,POHdr.ReciptDate)) ) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
            '" " & IIf(Trim(arrParamString(81)) <> "", " And POHdr.CustomerID in (" & Trim(arrParamString(81)) & ")", "")
        End If

        If InStr(arrParamString(58), "2") Then  ' General Invoice
            strQry &= IIf(strQry <> "", " UNION ", "")
            strQry &= " Select inv.companyid,inv.pRowID, IDNo = ISNULL(inv.InvoiceNo,'') , '1' As PartyID, 'General Invoice' as Party, " & _
                " ToPay = ISNULL(((Select Sum(TotalAmt) From VPOInvoicePODtl Where InvoiceHdrID = inv.pRowID) + inv.TaxAmount) * " & strInvCur & ",0), " & _
                " 0 As ToReceive , " & _
                " " & Replace(strInvDate, "##TYPE##", "1") & " As PaymentStartDate ," & Replace(strInvDate, "##TYPE##", "2") & " As PaymentEndDate, " & IIf(arrParamString(27) = "1", "5", "2") & " As Seq, " & _
                " '99' As Type " & _
                " From VPOInvoiceHdr inv " & _
                " " & strJoinInvAmt & _
                " Where inv.Status Not In ('50','65') " & _
                " And ISNULL(inv.PmtDueDt, inv.InvoiceDate)  >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                " And DateAdd(d, -1, ISNULL(inv.PmtDueDt, inv.InvoiceDate) ) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & _
                " And ISNULL(inv.OrderType,'') = ''"
        End If

        If InStr(arrParamString(58), "3") Then  ' VPO Invoice
            strQry &= IIf(strQry <> "", " UNION ", "")
            strQry &= " Select inv.companyid,inv.pRowID, IDNo = ISNULL(inv.InvoiceNo,'') , ISNULL(inv.VendorID,'') As PartyID, ISNULL(Ven.DisplayName,'') as Party, " & _
                " ToPay = ISNULL(((Select Sum(TotalAmt) From VPOInvoicePODtl Where InvoiceHdrID = inv.pRowID) + inv.TaxAmount) * " & strInvCur & ",0), " & _
                " 0 As ToReceive , " & _
                " " & Replace(strInvDate, "##TYPE##", "1") & " As PaymentStartDate ," & Replace(strInvDate, "##TYPE##", "2") & " As PaymentEndDate, 3 As Seq, " & _
                " ISNULL(inv.OrderType,'') As Type " & _
                " From VPOInvoiceHdr inv " & _
                " Left Join AssoHeader Ven On Ven.pRowID = inv.VendorID " & _
                " " & strJoinInvAmt & _
                " Where inv.Status Not In ('50') " & _
                " And inv.InvoiceDate >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                " And DateAdd(d, -1, inv.InvoiceDate ) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & _
                " And ISNULL(inv.OrderType,'') != ''"
        End If

        If InStr(arrParamString(58), "4") Then  ' Customer PO Invoice
            strQry &= IIf(strQry <> "", " UNION ", "")
            strQry &= " Select inv.companyid,inv.pRowID, IDNo = ISNULL(inv.InvNo,'') , ISNULL(inv.CustomerID,'') As PartyID, ISNULL(Cust.DisplayName,'') as Party, " & _
                " 0 As ToPay, " & _
                " sum((POItemHdr.CommissionCustomerPage*InvPO.NetValue* " & strInvCur & ")/100) As ToReceive , " & _
                " " & Replace(strPOInvDate, "##TYPE##", "1") & " As PaymentStartDate ," & Replace(strPOInvDate, "##TYPE##", "2") & " As PaymentEndDate, 4 As Seq, " & _
                " '99' As Type " & _
                " From InvoiceHdr inv " & _
                " left join InvoicePoDtl InvPO on inv.pRowID=InvPO.InvHdrID " & _
                " left join POItemHdr on POItemHdr.pRowID= InvPO.POItemHdrID " & _
                " Left Join AssoHeader Cust On Cust.pRowID = inv.CustomerID " & _
                " " & strJoinPOInvAmt & _
                " Where inv.Status Not In ('50') " & _
                " And inv.InvDt >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                " And DateAdd(d, -1, inv.InvDt ) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & _
                " group by inv.companyid,inv.pRowID,inv.InvNo,inv.CustomerID,Cust.DisplayName,inv.InvDt "
        End If
        strQry = "Select * from ( " & strQry & " )tbl where 1=1  "
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("tbl.CompanyID", arrParamString(81)) 'Added by Vivek Singh 05-sep-2015 \\ Searching according to Companies
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("tbl.PartyID", arrParamString(82)) 'Added by Vivek Singh 05-sep-2015 \\ Searching according to Companies
        strQry &= "Order by Seq, PartyID, PaymentStartDate, PaymentEndDate"

        ' =========================================================================================================

        Return strQry
    End Function
#End Region

End Class
