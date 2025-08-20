Imports Microsoft.VisualBasic
Imports System.DataType
Imports System.Web.Mail
Imports System.Web
Imports System.Web.Configuration

Public Class WorkCompletionDetail
    Private MISReportFx As MISReports
    Private ds As DataSet
    Private dtTemp, dtBal As DataTable

    Private strJoinON, strValueFormat, strDateFormat, strAddOnWhere, arrParamString(), arrMoreParamInfo(), strXCaption(2), strXValue(2), strXValueIDs(2), strXValueIdx(2), strXValueSelIdx(2), strRowDataString, strColumnCaptionForValue, strYValueDivisor, startDate, endDate As String
    Private intReportLevel, iReportType As Int16
    Private StartDt, EndDt As DateTime

    Public Sub New(ByVal objMISRep As MISReports)
        MISReportFx = objMISRep

        ' ---- Selection Criteria ------------------------------------
        arrParamString = MISReportFx.SelectionCriteria.Split("|")
        If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)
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
        startDate = arrParamString(2)
        endDate = arrParamString(3)

        StartDt = ConvertToDate(arrParamString(2), "-")
        EndDt = ConvertToDate(arrParamString(3), "-")

        iReportType = Val(arrParamString(25))

        strYValueDivisor = "1"
        ' -- Set Row Data --------------------------------------------------
        strJoinON = SetRowData()
        ' ------------------------------------------------------------------

        ' -- Set Additional Filter Criteria --------------------------------
        strAddOnWhere = GetAdditionalCriteria()
        ' ------------------------------------------------------------------
    End Sub

    Public Sub GenerateMISReport()
        Dim strQry As String
        ' -- Execute Query ----------------------------------------------
        strQry = GenerateQuery()
        Try
            ds = MISReportFx.CommonFxn.GetData(strQry)
            dtTemp = ds.Tables(0)

            If ds.Tables.Count > 1 Then
                dtBal = ds.Tables(1)
            End If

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

        ' -- Generate XML -----------------------------------------------
        If MISReportFx.OpenMode = 10 Then
            MISReportFx.MakeFileXML(MISReportFx.OpenMode, dtTemp)
            MISReportFx.Status = MISReports.enumStatus.Completed
            Exit Sub
        End If
        ' ---------------------------------------------------------------

        ' -- Generate Report --------------------------------------------
        GenerateReport(MISReportFx.OpenMode)
        ' ---------------------------------------------------------------

        ' -- Build Selection Criteria String -------------------------------
        strQry = BuildSelectionCriteriaMIS()
        MISReportFx.PutValue(MISReportFx.OpenMode, strQry)
        ' ------------------------------------------------------------------
    End Sub

    Private Sub GenerateReport(ByVal intMode As Integer)
        Dim i, iLoop As Integer
        Dim commAmt, ShippedValue, BalanceValue, CancelledValue, OrderValue As Double
        Dim TtlcommAmt, TtlShippedValue, TtlBalanceValue, TtlCancelledValue, TtlOrderValue As Double
        Dim strDrillAnchor, strAnchor, strPOItemHdrID, strInvDtlID, commNo, commDt As String
        Dim dr() As DataRow
        '----------------------------------------------------------
        commAmt = 0 : ShippedValue = 0 : BalanceValue = 0 : CancelledValue = 0 : OrderValue = 0
        strPOItemHdrID = "" : strInvDtlID = 0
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


        i = 0 : iLoop = 0
        For i = 0 To dtTemp.Rows.Count - 1
            ' ===== Print Values ============================
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")

            BalanceValue = 0 : CancelledValue = 0

            If strPOItemHdrID <> Trim(dtTemp.Rows(i)("POItemHdrID")) Then
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right class='BorderTop BorderRight questext2'>" & (iLoop + 1).ToString() & "&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=Left class='BorderTop BorderRight questext2'>&nbsp;" & dtTemp.Rows(i)("Customer") & "&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=Left class='BorderTop BorderRight questext2'>&nbsp;" & dtTemp.Rows(i)("Department") & "&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=Left class='BorderTop BorderRight questext2'>&nbsp;" & dtTemp.Rows(i)("OrderType") & "&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=Left class='BorderTop BorderRight'>&nbsp;<a class='questions' href=javascript:CallForm('BPO','" & dtTemp.Rows(i)("POID") & "')>" & dtTemp.Rows(i)("PONO") & "</a>&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=center class='BorderTop BorderRight questext2'>&nbsp;" & Convert.ToDateTime(dtTemp.Rows(i)("PODt")).ToString("dd-MMM-yyyy") & "</a>&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=Left class='BorderTop BorderRight questext2'>&nbsp;" & dtTemp.Rows(i)("Vendor") & "</a>&nbsp;</td>")
                If IsDBNull(dtTemp.Rows(i)("LatestDelDt")) Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td class='BorderTop BorderRight'>&nbsp;</td>")
                Else
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=Left valign='top' class='BorderTop BorderRight questext2'>&nbsp;" & Convert.ToDateTime(dtTemp.Rows(i)("LatestDelDt")).ToString("dd-MMM-yyyy") & "</a>&nbsp;</td>")
                End If
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=Left class='BorderTop BorderRight questext2'>&nbsp;<a class='questions' href=javascript:CallForm('POI','" & dtTemp.Rows(i)("POItemHdrID") & "','" & dtTemp.Rows(i)("POID") & "')>" & dtTemp.Rows(i)("CustomerItemRef") & "</a>&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right class='BorderTop BorderRight questext2'>" & Format(dtTemp.Rows(i)("OrderValue"), "#,###.##") & "</a></td>")

                dr = dtTemp.Select("POItemHdrID = '" & Trim(dtTemp.Rows(i)("POItemHdrID")) & "'")

                For k = 0 To dr.Length - 1
                    If IsDBNull(dr(k)("CancelledDt")) Then
                        BalanceValue += dr(k)("BalanceValue")
                    Else
                        CancelledValue += dr(k)("BalanceValue")
                    End If

                    'If Not IsDBNull(dr(k)("ShippedDt")) Then
                    '    If Convert.ToDateTime(dr(k)("ShippedDt")) = Convert.ToDateTime("2099-01-01") Then
                    '        BalanceValue += dr(k)("ShippedValue")
                    '    End If
                    'End If
                Next

                OrderValue = dtTemp.Rows(i)("OrderValue")
                
                If dr.Length > 0 Then
                    ShippedValue = Converts.ToDouble(dr.CopyToDataTable().DefaultView.ToTable(True, "POItemHdrID", "InvDtlID", "ShippedValue", "ShippedDt").Compute("Sum(ShippedValue)", "ShippedDt IS NOT NULL And ShippedDt <> '2099-01-01'"))
                Else
                    ShippedValue = 0
                End If

                ' -- Show (Shipped & Cancelled) Amt as Balance Amt if (Balance Columns clicked in previous report)
                If InStr("_0_6_7_8_", iReportType) > 0 Then
                    BalanceValue += (ShippedValue + CancelledValue)
                    ShippedValue = 0
                    CancelledValue = 0
                End If

                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right class='BorderTop BorderRight questext2'>" & Format(ShippedValue, "#,###.##") & "</a></td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right class='BorderTop BorderRight questext2'>" & Format(CancelledValue, "#,###.##") & "</a></td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right class='BorderTop BorderRight questext2'>" & Format(BalanceValue, "#,###.##") & "</a></td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=Left class='BorderTop BorderRight questext2'>&nbsp;<a class='questions' href=javascript:CallForm('POTNA','" & dtTemp.Rows(i)("POItemDtlRowID") & "')>" & dtTemp.Rows(i)("ActivityDescr") & "</a>&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right class='BorderTop BorderRight questext2'>&nbsp;" & Format(Converts.ToDouble(dtTemp.Rows(i)("WorkPage")), "0") & "</a>&nbsp;</td>")

                dr = dtTemp.Select("POItemHdrID = '" & Trim(dtTemp.Rows(i)("POItemHdrID")) & "' And CommissionAmt > 0")

                commAmt = 0 : commNo = "" : commDt = ""
                For j = 0 To dr.Length - 1
                    commAmt += dr(j)("CommissionAmt")
                    commNo &= "<a class='questions' href=javascript:CallForm('DEBITNOTE','" & dr(j)("DNHdrID") & "')>" & dr(j)("DNNo") & "</a>" & IIf(j < dr.Length - 1, ",", "") & "</br>"
                    If Not IsDBNull(dr(j)("DNDt")) Then
                        commDt &= Convert.ToDateTime(dr(j)("DNDt")).ToString("dd-MMM-yyyy") & IIf(j < dr.Length - 1, ",", "") & "</br>"
                    End If
                Next

                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right class='BorderTop BorderRight questext2'>" & Format(commAmt, "##,###.##") & "</a></td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right class='BorderTop BorderRight questext2'>" & Format(Converts.ToDouble(dtTemp.Rows(i)("CommissionPage")), "0.00") & "</a></td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' style='padding-left:5px;' nowrap align=Left class='BorderTop BorderRight questext2'>" & commNo & "&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' style='padding-left:5px;' nowrap align=center valign='top' class='BorderTop BorderRight questext2'>&nbsp;" & commDt & "&nbsp;</td>")

                TtlcommAmt += commAmt
                TtlShippedValue += ShippedValue
                TtlCancelledValue += CancelledValue
                TtlBalanceValue += BalanceValue
                TtlOrderValue += OrderValue

                iLoop += 1
            Else
                Continue For
            End If

            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
           
            strInvDtlID = dtTemp.Rows(i)("InvDtlID")
            strPOItemHdrID = Trim(dtTemp.Rows(i)("POItemHdrID"))
        Next

        ' ---- Print Summary - Grand Totals ---------------------------------------
        strDrillAnchor = GetAnchorString("", False)
        strValueFormat = "#,##,###;(#,##,###)"
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderBottomSilver BorderTopSilver BorderRight questions Bold'>&nbsp;Total&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align='Left' valign='top' class='BorderBottomSilver BorderTopSilver BorderRight '>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=Left valign='top' class='BorderBottomSilver BorderTopSilver BorderRight '>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=Left valign='top' class='BorderBottomSilver BorderTopSilver BorderRight '>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=Left valign='top' class='BorderBottomSilver BorderTopSilver BorderRight '>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=center valign='top' class='BorderBottomSilver BorderTopSilver BorderRight '>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=Left valign='top' class='BorderBottomSilver BorderTopSilver BorderRight '>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=Left valign='top' class='BorderBottomSilver BorderTopSilver BorderRight '>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderBottomSilver BorderTopSilver BorderRightSilver '>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderBottomSilver BorderTopSilver BorderRightSilver questext Bold'>" & Format(TtlOrderValue, "##,###") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderBottomSilver BorderTopSilver BorderRightSilver questext Bold'>" & Format(TtlShippedValue, "##,###") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderBottomSilver BorderTopSilver BorderRightSilver questext Bold'>" & Format(TtlCancelledValue, "##,###") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderBottomSilver BorderTopSilver BorderRightSilver questext Bold'>" & Format(TtlBalanceValue, "##,###") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=Left valign='top' class='BorderBottomSilver BorderTopSilver BorderRight '>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=Left valign='top' class='BorderBottomSilver BorderTopSilver BorderRightSilver '>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderBottomSilver BorderTopSilver BorderRightSilver questions Bold'>&nbsp;" & Format(TtlcommAmt, "##,###") & "</a>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderBottomSilver BorderTopSilver BorderRight '>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=Left valign='top' class='BorderBottomSilver BorderTopSilver BorderRight '>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=center valign='top' class='BorderBottomSilver BorderTopSilver BorderRight '>&nbsp;</td>")

        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr></table><br /><br /><br />")
        ' -------------------------------------------------------------------------

    End Sub

    Public Sub FormatReportColumn(ByVal intMode As Integer)
        Dim strColumnHeading As String
        strColumnHeading = ""

        MISReportFx.PutValue(intMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")

        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td width='4%' align=center valign=middle class='silver BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>Sr. No.</td>")
        MISReportFx.PutValue(intMode, "<td width='4%' align=center valign=middle class='silver BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>Customer</td>")
        MISReportFx.PutValue(intMode, "<td width='6%' align=center valign=middle class='silver BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>Department</td>")
        MISReportFx.PutValue(intMode, "<td width='4%' align=center valign=middle class='silver BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>Order Type</td>")
        MISReportFx.PutValue(intMode, "<td width='4%' align=center valign=middle class='silver BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>PO No</td>")
        MISReportFx.PutValue(intMode, "<td width='6%' align=center valign=middle class='silver BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>PO Creation Date</td>")
        MISReportFx.PutValue(intMode, "<td width='4%' align=center valign=middle class='silver BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>Vendor</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='silver BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>Latest Delivery Date</td>")
        MISReportFx.PutValue(intMode, "<td width='4%' align=center valign=middle class='silver BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>Customer Item Ref</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='silver BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>Order Value</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='silver BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>Shipped Value</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='silver BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>Cancelled Value</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='silver BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>Balance Value</td>")
        MISReportFx.PutValue(intMode, "<td width='4%' align=center valign=middle class='silver BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>Activity Done</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='silver BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>Work Completion (%)</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='silver BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>Customer Commission</td>")
        MISReportFx.PutValue(intMode, "<td width='4%' align=center valign=middle class='silver BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>Commission (%)</td>")
        MISReportFx.PutValue(intMode, "<td width='5%' align=center valign=middle class='silver BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>Commission Note No.</td>")
        MISReportFx.PutValue(intMode, "<td width='4%' align=center valign=middle class='silver BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>Commission Note Date</td>")
        MISReportFx.PutValue(intMode, "</tr>")
    End Sub

    Private Function GetAnchorString(ByVal ReplaceStringValue As String, Optional ByVal Periodic As Boolean = True, Optional ByVal StartDate As DateTime = Nothing, Optional ByVal EndDate As DateTime = Nothing) As String
        Dim strAnchorString, strDrillParamInfo, strDrillParamText, strDrillFullText As String

        If MISReportFx.OpenMode > 5 Then Return ""

        ' ---- Initialize Values for Drill ----------------------------------------
        strDrillParamInfo = "" : strDrillParamText = "" : strDrillFullText = ""
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        If Not Periodic Then
            If Val(strXValueIdx(0)) < 1 And Val(strXValueIdx(1)) < 1 Then
                ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") _
                    & "33~95|34~$$NEXTLEVEL$$"
            ElseIf Val(strXValueIdx(0)) < 1 Then
                ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") _
                    & "33~95|34~" & strXValueIdx(2) & "|35~$$NEXTLEVEL$$"
            Else
                Return ""
            End If
        End If

        If Not IsNothing(StartDate) AndAlso StartDate.Year > 1 Then
            ReplaceStringValue &= "|2~" & StartDate.ToString("dd-MM-yyyy")
        Else : ReplaceStringValue &= "|2~" & Me.startDate
        End If
        If Not IsNothing(EndDate) AndAlso EndDate.Year > 1 Then
            ReplaceStringValue &= "|3~" & EndDate.ToString("dd-MM-yyyy")
        Else : ReplaceStringValue &= "|3~" & Me.endDate
        End If

        If Periodic Then
            ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") & "0~MIS088|21~|22~|23~|24~1|25~1|26~0|27~0|28~|29~|30~" & Val(arrParamString(26)) & "|33~1"
            ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") & "38~0"
        End If
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & IIf(Periodic, "7", "0") & Chr(34) & ", " _
             & Chr(34) & IIf(Periodic, "MIS088", "MISPOS") & Chr(34) & ", " _
             & Chr(34) & IIf(Periodic, "401071000", "402015000") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamInfo, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillFullText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strRowDataString, "#", "%23"), "&", "%26") & Chr(34) & ")'>"
        ' -------------------------------------------------------------------------

        Return strAnchorString
    End Function

#Region " Generate Query "
    Public Function GenerateQuery() As String
        Dim strQry, strShipQry, strBalQry, strRepCurrSymbol, sWhere, sDateField, sDate1, sDate2, strShippedDt, strIgnoreDt As String
        Dim iShippedOn = Val(arrParamString(27))
        strQry = "" : sWhere = ""

        strShippedDt = MISReportFx.GetDateField(2, iShippedOn)

        strIgnoreDt = MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(1), MISReportFx.DateFormat)
        sDate1 = MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat)
        sDate2 = MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat)

        ' ============== Fetch Data ======================================================================
        MISReportFx.ProcessMessage = "Retrieving Data.."

        ' -- Date Range -------------------------------------------------
        Select Case Val(arrParamString(24))
            Case 0 : sDateField = "POHdr.recAddDt"
            Case 1 : sDateField = "ISNULL(POHdr.BuyerPODt, ISNULL(POHdr.ReciptDate, POHdr.recDt))"
            Case 3 : sDateField = "POHdr.BuyerPODt"
            Case Else : sDateField = "POHdr.recAddDt"
        End Select

        ' -- If Cell Data is Value -----------------------------------------
        If Val(arrParamString(30)) <= 5 Then
            strValueFormat = "##,##0;(##,###)"
            If Val(arrParamString(30)) = 2 Then
                strRepCurrSymbol = Trim(MISReportFx.CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name))
            Else
                strRepCurrSymbol = Trim(MISReportFx.CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Forex, CommonLayer.Common.ValueType.Name))
            End If
            strColumnCaptionForValue &= "Value in " & strRepCurrSymbol

            strYValueDivisor = IIf(Val(arrParamString(30)) = 2, "ISNULL(gdCurr.ConvINR,1)", "ISNULL(gdCurr.ConvUS,1)")

            ' -- Currency Conversion -------------------------------------------
            strJoinON &= " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'') " & _
                " 	And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
                " 			Where gdCurr1.GenRowID = gdCurr.GenRowID " & _
                "               And " & IIf(Val(arrParamString(30)) = 2, "gdCurr.ConvINR", "gdCurr.ConvUS") & " > 0 " & _
                "               And gdCurr1.ConvDate <= ##Date##" & " " & _
                "           Order by ConvDate Desc) "
            ' ------------------------------------------------------------------
        End If
       
        strShipQry = "Select cus.Name As Customer, gDept.MainDescr As Department, POHdr.BuyerPONo As PONo, POHdr.pRowID As POID, " & _
            " ven.Name As Vendor,IsNull(POIH.ExtendedDt, IsNull(POIH.ShipTargetDt, POIH.ConfirmDelDt)) As LatestDelDt, " & _
            " Case POHdr.OrderType When 0 Then 'Initial' When 1 Then 'Repeat' Else 'Promotional' End As OrderType, POIH.pRowID As POItemHdrID, " & _
            " " & sDateField & " As PODt, ISNULL(" & strShippedDt & ",'2099-01-01') As ShippedDt, act.ActivityDescr, act.WorkCompleted As WorkPage, POIH.CustomerItemRef, " & _
            " iDtl.ShippedQty * IsNull(POIH.AvgPrice, POIH.Price) * " & strYValueDivisor & " As ShippedValue," & _
            " POIH.Qty * IsNull(POIH.AvgPrice, POIH.Price) * " & strYValueDivisor & " As OrderValue," & _
            " ((iDtl.ShippedQty * ISNULL(POIH.AvgPrice,POIH.Price)) * (Case ISNULL(DnHdr.DivisionCode,'') When 'PM' Then (POIH.CommissionCustomerPage * ISNULL(ah.PMPage,100))/100 " & _
            "   When 'DC' Then (POIH.CommissionCustomerPage * ISNULL(ah.DCPage,100))/100 Else POIH.CommissionCustomerPage End))/100 As CommissionAmt, " & _
            "" & _
            " Case ISNULL(DnHdr.DivisionCode,'') " & _
            "   When 'PM' Then (POIH.CommissionCustomerPage * ISNULL(ah.PMPage,100))/100 " & _
            "   When 'DC' Then (POIH.CommissionCustomerPage * ISNULL(ah.DCPage,100))/100 Else POIH.CommissionCustomerPage " & _
            " End As CommissionPage, " & _
            " DnHdr.DNNo, DnHdr.DNDt, act.POItemDtlRowID, DnHdr.pRowID As DNHdrID," & _
            " 0 AS BalanceValue, NULL AS CancelledDt, iDtl.pRowID As InvDtlID " & _
            " From POHdr " & _
            " Inner Join POItemHdr POIH On POIH.POID = POHdr.pRowID " & _
            " Left Join AssoHeader cus On cus.pRowID = POHdr.CustomerID " & _
            " Left Join AssoHeader ven On ven.pRowID = POHdr.VendorID " & _
            " Left Join AssoDepartment dept On dept.pRowID = POHdr.DeptID " & _
            " Left Join GenMst gDept On gDept.pGenRowID = dept.DeptID " & _
            " Left Join GenMst cur On cur.pGenRowID = POHdr.CurrencyID " & _
            " Inner Join InvoicePoDtl iDtl On iDtl.POItemHdrID = POIH.pRowID" & _
            " Inner Join InvoiceHdr iHdr On iHdr.pRowID = iDtl.InvHdrID" & _
            " Left Join DNDtl On DnDtl.InvHdrID = iHdr.pRowID " & _
            " Left Join DNHdr On DnHdr.pRowID = DnDtl.DNHdrID " & _
            " Left Join AssoHeader ah ON ah.pRowID = DnHdr.AssoID " & _
            " Left Join " & _
            " ( " & _
            "     Select Row_Number() Over(Partition by dtl.POItemHdrID Order by POTnA.ActualDt desc) As Rank, g.MainDescr As ActivityDescr, dtl.POItemHdrID, " & _
            "     POTnA.ActualDt, POTnA.POItemDtlRowID, IsNull(g.numVal11,0) As WorkCompleted " & _
            "     From POTnA " & _
            "     Inner Join POItemDtl dtl On dtl.pRowID = POTnA.POItemDtlRowID " & _
            "     Inner Join GenMst g On g.pGenRowID  = POTnA.ActivityID " & _
            "     Where POTnA.ActualDt Is Not Null And POTnA.ActualDt < " & sDate1 & "" & _
            " ) act On act.POItemHdrID = POIH.pRowID  And act.Rank = 1" & _
            " " & IIf(iShippedOn < 2, " Left Join VesselAWBDtl iAwb On iAwb.pRowID = iHdr.AWBNo ", " ") & _
            " " & IIf(iShippedOn < 2, " Left Join VesselHeader vsl On vsl.pRowID = iAwb.VesselHdrID ", " ") & _
            "       " & Replace(strJoinON, "##Date##", "POIH.ShipDt") & vbNewLine & _
            " Where 1 = 1 And iHdr.Status <> 50 " & _
            "   AND " & sDateField & " > " & strIgnoreDt & "" & vbNewLine & _
            "   AND ((" & strShippedDt & " >= " & sDate1 & " AND " & strShippedDt & " > " & sDateField & ") Or " & strShippedDt & " Is Null)" & _
            "   AND iDtl.ShippedQty > 0 " & _
            " " & strAddOnWhere


        strBalQry = "Select cus.Name As Customer, gDept.MainDescr As Department, POHdr.BuyerPONo As PONo, POHdr.pRowID As POID, " & _
            " ven.Name As Vendor,IsNull(POIH.ExtendedDt, IsNull(POIH.ShipTargetDt, POIH.ConfirmDelDt)) As LatestDelDt, " & _
            " Case POHdr.OrderType When 0 Then 'Initial' When 1 Then 'Repeat' Else 'Promotional' End As OrderType, POIH.pRowID As POItemHdrID, " & _
            " " & sDateField & " As PODt, NULL As ShippedDt, act.ActivityDescr, act.WorkCompleted As WorkPage, POIH.CustomerItemRef, " & _
            " 0 As ShippedValue," & _
            " POIH.Qty * IsNull(POIH.AvgPrice, POIH.Price) * " & strYValueDivisor & " As OrderValue," & _
            " 0 As CommissionAmt, " & _
            " POIH.CommissionCustomerPage As CommissionPage, '' As DNNo, Null As DNDt, act.POItemDtlRowID, '' As DNHdrID, " & _
            " (POIH.Qty - POIH.shippedQty) * ISNULL(POIH.AvgPrice, POIH.Price) * " & strYValueDivisor & " AS BalanceValue," & _
            " ISNULL(POItemModLog.recDt,POModLog.recDt) AS CancelledDt, '' As InvDtlID " & _
            " FROM POHdr" & _
            " Inner Join POItemHdr POIH ON POIH.POID = POHdr.pRowID	" & _
            " Left Join AssoHeader cus On cus.pRowID = POHdr.CustomerID " & _
            " Left Join AssoHeader ven On ven.pRowID = POHdr.VendorID " & _
            " Left Join AssoDepartment dept On dept.pRowID = POHdr.DeptID " & _
            " Left Join GenMst gDept On gDept.pGenRowID = dept.DeptID " & _
            " Left Join GenMst cur On cur.pGenRowID = POHdr.CurrencyID " & _
            " /*Left Join InvoicePoDtl iDtl On iDtl.POItemHdrID = POIH.pRowID" & _
            " Left Join InvoiceHdr iHdr On iHdr.pRowID = iDtl.InvHdrID" & _
            " Left Join DNDtl On DnDtl.InvHdrID = iHdr.pRowID " & _
            " Left Join DNHdr On DnHdr.pRowID = DnDtl.DNHdrID*/" & _
            " Left Join " & _
            " ( " & _
            "     Select Row_Number() Over(Partition by dtl.POItemHdrID Order by POTnA.ActualDt desc) As Rank, g.MainDescr As ActivityDescr, dtl.POItemHdrID, " & _
            "     POTnA.ActualDt, POTnA.POItemDtlRowID, IsNull(g.numVal11,0) As WorkCompleted " & _
            "     From POTnA " & _
            "     Inner Join POItemDtl dtl On dtl.pRowID = POTnA.POItemDtlRowID " & _
            "     Inner Join GenMst g On g.pGenRowID  = POTnA.ActivityID " & _
            "     Where POTnA.ActualDt Is Not Null And POTnA.ActualDt < " & sDate1 & "" & _
            " ) act On act.POItemHdrID = POIH.pRowID  And act.Rank = 1" & _
            "       " & Replace(strJoinON, "##Date##", "ISNULL(POIH.ExtendedDt, POIH.ConfirmDelDt)") & vbNewLine & _
            " LEFT JOIN " & _
            " (" & _
            "     SELECT t.Rank, CASE WHEN CONVERT(SMALLINT,t.ContextType) IN (27,28) THEN recDt ELSE NULL END AS recDt, t.ContextID FROM " & _
            "     (" & _
            "         SELECT ROW_NUMBER() OVER(PARTITION BY ContextID ORDER BY recDt DESC) AS RANK, ContextType, recDt, ContextID " & _
            "           FROM ModLog" & _
            "           WHERE ContextTable = 'POHdr'" & _
            "     )t" & _
            "     WHERE t.Rank = 1" & _
            " ) POModLog ON POModLog.ContextID = POHdr.pRowID" & _
            " LEFT JOIN " & _
            " (" & _
            "     SELECT t.Rank, CASE WHEN CONVERT(SMALLINT,t.ContextType) IN (47,48) THEN recDt ELSE NULL END AS recDt, t.ContextID  FROM " & _
            "       (" & _
            "          SELECT ROW_NUMBER() OVER(PARTITION BY ContextID ORDER BY recDt DESC) AS RANK, ContextType, recDt, ContextID " & _
            "         FROM ModLog" & _
            "           WHERE ContextTable = 'POItemHdr'" & _
            "     )t" & _
            "     WHERE t.Rank = 1" & _
            " ) POItemModLog ON POItemModLog.ContextID = POIH.pRowID" & _
            " Where 1 = 1" & _
            "   AND (POIH.Qty - POIH.shippedQty) > 0 " & _
            "   AND " & sDateField & " > " & strIgnoreDt & "" & vbNewLine & _
            "   AND (ISNULL(POItemModLog.recDt,POModLog.recDt) IS NULL OR ISNULL(POItemModLog.recDt,POModLog.recDt) >= " & sDate1 & " )" & _
            " " & strAddOnWhere

        Select Case iReportType
            Case 0  'SKU in hand at the begining of the period
                strQry = "Select t.* From " & _
                    " (  " & _
                    " " & strShipQry & " UNION ALL " & strBalQry & _
                    " )t" & _
                    " Where 1 = 1 " & _
                    " And (t.ShippedValue > 0 Or t.BalanceValue > 0) " & _
                    " And t.PODt < " & sDate1
            Case 1  'SKU received during the period
                strQry = "Select t.* From " & _
                  " (  " & _
                  " " & strShipQry & " UNION ALL " & strBalQry & _
                  " )t" & _
                  " Where 1 = 1 " & _
                  " And (t.ShippedValue > 0 Or t.BalanceValue > 0) " & _
                  " And t.PODt >= " & sDate1 & " And t.PODt < " & sDate2
            Case 2  'SKU received before the period and shipped during the period
                strQry = "Select t.* From " & _
                  " (  " & _
                  " " & strShipQry & _
                  " )t" & _
                  " Where 1 = 1 " & _
                  " And t.PODt < " & sDate1 & "" & _
                  " And t.ShippedDt >= " & sDate1 & " And t.ShippedDt < " & sDate2 & _
                  " And t.ShippedDt > t.PODt " & _
                  " And t.ShippedValue > 0 "
            Case 3  'SKU received during the period and shipped during the period
                strQry = "Select t.* From " & _
                  " (  " & _
                  " " & strShipQry & _
                  " )t" & _
                  " Where 1 = 1 " & _
                  " And t.PODt >= " & sDate1 & " And t.PODt < " & sDate2 & _
                  " And t.ShippedDt >= " & sDate1 & " And t.ShippedDt < " & sDate2 & _
                  " And t.ShippedDt > t.PODt " & _
                  " And t.ShippedValue > 0 "
            Case 4  'SKU received before the period and cancelled during the period
                strQry = "Select Distinct t.* From " & _
                  " (  " & _
                  " " & strBalQry & _
                  " )t" & _
                  " Where 1 = 1 " & _
                  " And t.BalanceValue > 0 " & _
                  " And PODt < " & sDate1 & "" & _
                  " And t.CancelledDt >= " & sDate1 & " And t.CancelledDt < " & sDate2
            Case 5  'SKU received during the period and cancelled during the period
                strQry = "Select t.* From " & _
                  " (  " & _
                  " " & strBalQry & _
                  " )t" & _
                  " Where 1 = 1 " & _
                  " And t.BalanceValue > 0 " & _
                  " And PODt >= " & sDate1 & " And PODt < " & sDate2 & _
                  " And t.CancelledDt >= " & sDate1 & " And t.CancelledDt < " & sDate2
            Case 6  'SKU in hand at the end of the period (received before the period)
                strQry = "Select t.* From " & _
                  " (  " & _
                  " " & strShipQry & " UNION ALL " & strBalQry & _
                  " )t" & _
                  " Where 1 = 1 " & _
                  " And (t.ShippedValue > 0 Or t.BalanceValue > 0) " & _
                  " And PODt <= " & sDate1 & "" & _
                  " And (t.ShippedDt Is Null Or (t.ShippedDt > " & sDate2 & " And t.ShippedDt > t.PODt)) " & _
                  " And (t.CancelledDt IS NULL Or t.CancelledDt > " & sDate2 & ")"
            Case 7  'SKU in hand at the end of the period (received during the period)
                strQry = "Select t.* From " & _
                  " (  " & _
                  " " & strShipQry & " UNION ALL " & strBalQry & _
                  " )t" & _
                  " Where 1 = 1 " & _
                  " And (t.ShippedValue > 0 Or t.BalanceValue > 0) " & _
                  " And PODt <= " & sDate2 & " And PODt >= " & sDate1 & "" & _
                  " And (t.ShippedDt Is Null Or (t.ShippedDt > " & sDate2 & " And t.ShippedDt > t.PODt)) " & _
                  " And (t.CancelledDt IS NULL Or t.CancelledDt > " & sDate2 & ")"
            Case 8  'SKU in hand at the end of the period
                strQry = "Select t.* From " & _
                  " (  " & _
                  " " & strShipQry & " UNION ALL " & strBalQry & _
                  " )t" & _
                  " Where 1 = 1 " & _
                  " And t.PODt <= " & sDate2 & _
                  " And (t.ShippedValue > 0 Or t.BalanceValue > 0) " & _
                  " And (t.ShippedDt Is Null Or (t.ShippedDt > " & sDate2 & " And t.ShippedDt > t.PODt)) " & _
                  " And (t.CancelledDt IS NULL Or t.CancelledDt > " & sDate2 & ")"
        End Select

        Return strQry & " Order By Customer, PODt, PONO, POItemHdrID"
    End Function

    Private Function GetAdditionalCriteria() As String
        Dim strSelQry, strValue As String

        strSelQry = ""
        '' -- Team Filter --------------------------------------------------
        'strSelQry &= "  And " & MISReportFx.POFxn.GetUserInPOTeamCount(, , MISReportFx.ContactType, MISReportFx.UserID, MISReportFx.IsSrMgmt, MISReportFx.ContactID, MISReportFx.AssoContactID) & " > 0  "
        '' -- End - Team Filter --------------------------------------------

        ' -- Status ---------------------------------------------------
        Select Case Val(arrParamString(26))
            Case 1  'Work Done
                strSelQry = " And act.WorkCompleted = 100 "
            Case 2  ' Some Work Done
                strSelQry = " And act.WorkCompleted > 0 And act.WorkCompleted < 100 "
            Case 3  ' No Work Done
                strSelQry = " And act.WorkCompleted = 0 "
        End Select
        '------------------------------------------------------------------

        '' -- Date Range -------------------------------------------------
        'Select Case Val(arrParamString(24))
        '    Case 1 : strValue = "POMIS.OrdBookDt"
        '    Case 2 : strValue = "POItemHdr.ConfirmDelDt"
        '    Case 3 : strValue = "ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)"
        '    Case Else : strValue = "POMIS.Dt"
        'End Select
        'strSelQry &= " And " & strValue & " BETWEEN " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
        ' "           And DateAdd(ss, -1, DateAdd(d, 1, " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & ")) "
        '' ------------------------------------------------------------------

        '' --- Handling Filter Criteria ---------------------------------
        ' Customer; Buyer; Department; Customer Country
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CustomerID", arrParamString(81))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.BuyerID", arrParamString(83))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.DeptID", arrParamString(84))
        'strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(85), "POHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
        '    " Where aAddr.AssoID = POHdr.CustomerID And aAddr.AddrType = '01' ##WHERE##)")

        ' Vendor; Vendor Contact; Vendor Country; Vendor Zone
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.VendorID", arrParamString(82))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MerchID", arrParamString(86))
        'strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(87), "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
        '    " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE##)")
        'strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.ZoneID", arrParamString(88), "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
        '    " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE##)")

        ' Product Category
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.chrVal1", arrParamString(89), "POIH.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
            " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")


        ' Product Sub-Category
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.pGenRowID", arrParamString(90), "POIH.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
             " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
             " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
             " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
             " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Product
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ProdID", arrParamString(90), "POIH.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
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
        strValue = "POIH.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join vwItemMstMaterials ItmMat on ItmMat.ItemID = POItemDtl.ItemID " & _
            " Inner Join MaterialMst mm On mm.pRowID = ItmMat.MaterialID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("mm.CategoryID", arrParamString(102), strValue)

        ' Base Material
        strValue = "POIH.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join vwItemMstMaterials ItmMat on ItmMat.ItemID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##) "
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItmMat.MaterialID", arrParamString(103), strValue)

        ' Production Route
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.TnAID", arrParamString(104), "POIH.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Composition
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ComposID", arrParamString(105), "POIH.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")


        ' Quota Category
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.QCatgID", arrParamString(106), "POIH.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Ship Via
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POIH.ShipModeID", arrParamString(107))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POIH.PortOfLoadingID", arrParamString(108))
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POIH.PortOfDischargeID", arrParamString(109))

        ' Project Name
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.ProjectName", arrParamString(110))

        ' 111 - Reserved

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
        strXValueIdx(0) = Val(IIf(String.IsNullOrEmpty(arrParamString(33)), "95", arrParamString(33)))     ' 12
        '95=Period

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
        If Trim(MISReportFx.URepID) = "" Then
            strSelCriteria &= IIf(Trim(strSelCriteria) <> "", "<br />", "") _
                & "Value in " & MISReportFx.CommonFxn.GetDefaultCurrency(IIf(Val(arrParamString(26)) = 2, CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.CurrencyType.Forex), CommonLayer.Common.ValueType.Name) & " " _
                & " for the" & MISReportFx.CommonFxn.DateCheck.GetDateRange(arrParamString(2), arrParamString(3), MISReportFx.DateFormat, True)
        End If
        ' --------------------------------------------------------------
        If InStr("--6--8--10--", "-" & Format(Val(MISReportFx.OpenMode), "0") & "-") < 1 Then
            strSelCriteria = "<p class='question'>" & strSelCriteria & "</p>"
        End If

        Return strSelCriteria
    End Function
    Private Function IsDate(ByVal sDate As Object) As Boolean
        Try
            Convert.ToDateTime(sDate)
            Return True
        Catch ex As Exception
            Return False
        End Try
    End Function
    Private Function ConvertToDate(ByVal sDate As String, ByVal sep As String) As DateTime
        Dim val = Split(sDate, sep)
        Return New DateTime(val(2), val(1), val(0))
    End Function
#End Region
End Class