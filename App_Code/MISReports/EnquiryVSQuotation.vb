Imports Microsoft.VisualBasic
Imports System.Web.mail
Imports System.Web
Imports System.Web.Configuration
Imports System.Collections.Generic

Public Class EnquiryVSQuotation
    Private MISReportFx As MISReports
    Private ds As DataSet
    Private dtTemp, dtCol, dtAll As DataTable

    Private arrParamString(), arrParamText(), arrMoreParamInfo(), strXCaption(3), strXValue(3), strXValueIDs(3), strXValueIdx(3), strXValueSelIdx(3) As String
    Private strJoinON, strRowDataString, strYValueDivisor, strAddOnWhere, strSpecialSelCriteria, strColumnCaptionForValue, strRepCurrSymbol, strValueFormat, strValue As String
    Private intBusinessTarget, intReportLevel, intTopN, intReportType, iDtl_Col, iDtl_ReportShow As Integer
    Private dtDate1, dtDate2 As Date
    Private blnPrintDetail, bShowPage, blnShowPrice, blnSummaryFlag As Boolean

    Public Sub New(ByVal objMISRep As MISReports, Optional ByVal ItemPriceShow As Integer = 0)
        MISReportFx = objMISRep
        blnShowPrice = ItemPriceShow > 0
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
        bShowPage = Val(arrParamString(61)) > 0
        ' ------------------------------------------------------------
        intReportType = Val(arrParamString(38))
        iDtl_ReportShow = Val(arrParamString(26))
        ' -- Set Row Data --------------------------------------------------
        strJoinON = SetRowData()
        ' ------------------------------------------------------------------

        ' -- Set Additional Filter Criteria --------------------------------
        'strAddOnWhere = GetAdditionalCriteria()
        ' ------------------------------------------------------------------
        ' =========================================================================================================
    End Sub

    
    Public Sub GenerateMISReport()
        Dim strQry, strValue As String

        strQry = ""
        ' ============== Fetch Data ======================================================================
        MISReportFx.ProcessMessage = "Retrieving Data.."

        ' ---- Build Query ----------------------------------------------
        If intReportType < 1 Then
            strQry = GenerateEnquirySummaryQuery()
        Else
            strQry = GenerateEnquiryDetailQuery()
        End If
        ' ---------------------------------------------------------------


        ' -- Execute Query ----------------------------------------------
        Try
            ds = MISReportFx.CommonFxn.GetData(strQry)

            If intReportType < 1 Then
                dtTemp = ds.Tables(0)
                dtCol = dtTemp.DefaultView.ToTable(True, "YDateStart", "YDateEnd")
                dtCol.DefaultView.Sort = "YDateStart ASC"
                dtCol = dtCol.DefaultView.ToTable()
            Else
                ds = MISReportFx.CommonFxn.GetData(strQry)
                dtAll = ds.Tables(0)
                dtTemp = dtAll.DefaultView.ToTable(True, "GroupID1", "GroupName1", "GroupID2", "GroupName2", "GroupID3", "GroupName3")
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

        ' ================================================================================================

        ' -- Generate XML -----------------------------------------------
        If MISReportFx.OpenMode = 10 Then
            MISReportFx.MakeFileXML(MISReportFx.OpenMode, dtTemp)
            MISReportFx.Status = MISReports.enumStatus.Completed
            Exit Sub
        End If
        ' ---------------------------------------------------------------
        If intReportType < 1 Then
            ' -- Generate Report --------------------------------------------
            GenerateEnquirySummary(MISReportFx.OpenMode)
            ' ---------------------------------------------------------------
        Else
            GenerateEnquiryDetail(MISReportFx.OpenMode)
        End If
        

        ' -- Build Selection Criteria String -------------------------------
        strValue = BuildSelectionCriteriaMIS()
        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        ' ------------------------------------------------------------------

    End Sub

#Region " Format Report - Summary "
    Private Sub GenerateEnquirySummary(ByVal intMode As Integer)
        Dim i, j, k, intT1Count, intT2Count, intGroup2Count, intGroup3Count As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strValue, strAnchor, strAnchor_Q, strGroupString As String
        Dim dblShipValue(), dblT2ShipValue(), dblT1ShipValue(), dblGShipValue(), dblHShipValue, dblHT2ShipValue, dblHT1ShipValue, dblHGShipValue, dblPage, dblVal As Double

        Dim FTotal_Q(), FGTotal_Q, G1_Total_Q(), G1_GTotal_Q, G2_Total_Q(), G2_GTotal_Q, G_Total_Q(), G_GTotal_Q As Double

        Dim blnGroup1Printed, blnGroup2Printed As Boolean
        Dim drCol() As DataRow
        '----------------------------------------------------------
        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 Then Exit Sub
        ' -------------------------------------------------------------------------

        FormatReportColumnSUM(intMode)

        i = 0 : j = 0 : dblHGShipValue = 0 : ReDim dblGShipValue(dtCol.Rows.Count - 1)

        FGTotal_Q = 0 : ReDim FTotal_Q(dtCol.Rows.Count - 1)

        For k = 0 To dtCol.Rows.Count - 1
            strValue = " YDateStart = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart")) & "' " _
                & " AND YDateEnd = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd")) & "' "
            dblGShipValue(k) = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(TotalCount)", strValue)


            FTotal_Q(k) = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(QuotationSent)", strValue)
            dblHGShipValue += dblGShipValue(k)
            FGTotal_Q += FTotal_Q(k)
        Next

        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : blnGroup1Printed = False
            intT1Count = 0 : dblHT1ShipValue = 0 : ReDim dblT1ShipValue(dtCol.Rows.Count - 1) : G1_GTotal_Q = 0 : ReDim G1_Total_Q(dtCol.Rows.Count - 1)
            intGroup2Count = dtTemp.DefaultView.ToTable(True, "GroupID1", "GroupID2", "GroupID3").Select("GroupID1 = '" & strGroupID1 & "'").Length

            For k = 0 To dtCol.Rows.Count - 1
                strValue = " GroupID1 = '" & strGroupID1 & "' " _
                    & " AND YDateStart = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart")) & "' " _
                    & " AND YDateEnd = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd")) & "' "
                dblT1ShipValue(k) = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(TotalCount)", strValue)
                dblHT1ShipValue += dblT1ShipValue(k)

                G1_Total_Q(k) = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(QuotationSent)", strValue)
                G1_GTotal_Q += G1_Total_Q(k)

            Next

            Do While i < dtTemp.Rows.Count             ' Group 2 Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit Do
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : blnGroup2Printed = False
                intT2Count = 0 : dblHT2ShipValue = 0 : ReDim dblT2ShipValue(dtCol.Rows.Count - 1) : G2_GTotal_Q = 0 : ReDim G2_Total_Q(dtCol.Rows.Count - 1)
                intGroup3Count = dtTemp.DefaultView.ToTable(True, "GroupID1", "GroupID2", "GroupID3").Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ").Length
                'intGroup3Count = dtTemp.Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ").Length

                For k = 0 To dtCol.Rows.Count - 1
                    strValue = " GroupID1 = '" & strGroupID1 & "' AND GroupID2 = '" & strGroupID2 & "' " _
                        & " AND YDateStart = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart")) & "' " _
                        & " AND YDateEnd = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd")) & "' "
                    dblT2ShipValue(k) = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(TotalCount)", strValue)
                    dblHT2ShipValue += dblT2ShipValue(k)

                    G2_Total_Q(k) = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(QuotationSent)", strValue)
                    G2_GTotal_Q += G2_Total_Q(k)
                Next

                While i < dtTemp.Rows.Count     ' Detail Loop
                    If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Then Exit While
                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))
                    If intTopN > 0 And intT2Count >= intTopN Then
                        i += 1 : Continue While
                    End If
                    ' ---- Get Values into Variables ------------------------------------------
                    dblHShipValue = 0 : ReDim dblShipValue(dtCol.Rows.Count - 1)
                    G_GTotal_Q = 0 : ReDim G_Total_Q(dtCol.Rows.Count - 1)
                    For k = 0 To dtCol.Rows.Count - 1
                        drCol = dtTemp.Select(" GroupID1 = '" & strGroupID1 & "' " _
                            & " And GroupID2 = '" & strGroupID2 & "' " _
                            & " And GroupID3 = '" & strGroupID3 & "' " _
                            & " And YDateStart = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart")) & "' " _
                            & " And YDateEnd = '" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd")) & "' ")
                        If drCol.Length > 0 Then
                            dblShipValue(k) = drCol(0).Item("TotalCount")
                            dblHShipValue += drCol(0).Item("TotalCount")

                            G_Total_Q(k) = drCol(0).Item("QuotationSent")
                            G_GTotal_Q += drCol(0).Item("QuotationSent")
                        End If
                    Next
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 1 -----------------------------------------------
                    If Trim(strGroupName1) <> "" And Not blnGroup1Printed Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver questext2 Bold'>" & Trim(strGroupName1) & "</td>")
                        For k = 1 To ((dtCol.Rows.Count + 1) * IIf(blnSummaryFlag, 2, 1))
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(k = ((dtCol.Rows.Count + 1) * IIf(blnSummaryFlag, 2, 1)), "BorderRightSilver", "BorderRight") & " BorderTopSilver questext2 Bold'>&nbsp;</td>")
                        Next
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        blnGroup1Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 2 -----------------------------------------------
                    If Trim(strGroupName2) <> "" And Not blnGroup2Printed And intGroup3Count > 1 Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' align='left' valign='top' class='BorderRight " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>" & Trim(strGroupName2) & "</td>")
                        For k = 1 To ((dtCol.Rows.Count + 1) * IIf(blnSummaryFlag, 2, 1))
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(k = ((dtCol.Rows.Count + 1) * IIf(blnSummaryFlag, 2, 1)), "BorderRightSilver", "BorderRight") & " " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2 Bold'>&nbsp;</td>")
                        Next
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        blnGroup2Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Details ------------------------------------------------------
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3)
                    strAnchor = GetAnchorString(strGroupString, intReportLevel > 2)

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    If intGroup3Count > 1 Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questext2'>" & strAnchor & IIf(Trim(dtTemp.Rows(i).Item("GroupID3")) = "", Trim(dtTemp.Rows(i).Item("GroupName2")), Trim(dtTemp.Rows(i).Item("GroupName3"))) & "</a>&nbsp;</td>")
                    Else
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questext2'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='38%' align='left' valign='top' class='" & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strAnchor _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName2"))) _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "" Or Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", " - ") _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName3"))) _
                            & "</a>&nbsp;</td>")
                    End If

                    For k = 0 To dtCol.Rows.Count - 1
                        strValue = "2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart"), MISReportFx.DateFormat) _
                            & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd"), MISReportFx.DateFormat) _
                            & "|" & strGroupString
                        strAnchor = GetAnchorString(strValue)
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap  align=center valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strAnchor & "" & IIf(dblShipValue(k) > 0, Format(dblShipValue(k), strValueFormat), "&nbsp;") & "</a></td>")
                        strAnchor_Q = GetAnchorString(strValue & "|26~1")
                        If blnSummaryFlag Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap  align=center valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questext2'>" & strAnchor_Q & "" & IIf(G_Total_Q(k) > 0, Format(G_Total_Q(k), strValueFormat), "&nbsp;") & "</a></td>")
                    Next
                    strAnchor = GetAnchorString(strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=center valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " " & IIf(blnSummaryFlag, "BorderRight", "BorderRightSilver") & " questext2'>" & strAnchor & "" & IIf(dblHShipValue > 0, Format(dblHShipValue, strValueFormat), "&nbsp;") & "</a></td>")

                   
                    If blnSummaryFlag Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap  align=center valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRightSilver questext2'>" & strAnchor & "" & IIf(G_GTotal_Q > 0, Format(G_GTotal_Q, strValueFormat), "&nbsp;") & "</a></td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                    ' -------------------------------------------------------------------------

                    ' ---- Skip Records -------------------------------------------------------
                    Do While i < dtTemp.Rows.Count             ' Detail Loop
                        If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Or strGroupID3 <> dtTemp.Rows(i).Item("GroupID3") Then Exit Do
                        i += 1
                    Loop
                    intT2Count += 1
                    ' -------------------------------------------------------------------------
                End While       ' Detail Loop
                '' ---- Print Group 2 Footer - Totals --------------------------------------

                If Trim(strGroupName2) <> "" And intT2Count > 1 Then
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2)
                    strAnchor = GetAnchorString(strGroupString, intReportLevel > 2)

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & "Sub Total</a>&nbsp;</td>")

                    For k = 0 To dtCol.Rows.Count - 1
                        strValue = "2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart"), MISReportFx.DateFormat) _
                            & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd"), MISReportFx.DateFormat) _
                            & "|" & strGroupString
                        strAnchor = GetAnchorString(strValue)
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap  align=center valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT2ShipValue(k) > 0, Format(dblT2ShipValue(k), strValueFormat), "&nbsp;") & "</a></td>")
                        strAnchor_Q = GetAnchorString(strValue & "|26~1")
                        If blnSummaryFlag Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap  align=center valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor_Q & IIf(G2_Total_Q(k) > 0, Format(G2_Total_Q(k), strValueFormat), "&nbsp;") & "</a></td>")
                    Next

                    strAnchor = GetAnchorString(strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap  align=center valign='top' class='BorderTop " & IIf(blnSummaryFlag, "BorderRight", "BorderRightSilver") & " questext2 Bold'>" & strAnchor & IIf(dblHT2ShipValue > 0, Format(dblHT2ShipValue, strValueFormat), "&nbsp;") & "</a></td>")
                 
                    If blnSummaryFlag Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap  align=center valign='top' class='BorderTop BorderRightSilver questext2 Bold'>" & strAnchor & IIf(G2_GTotal_Q > 0, Format(G2_GTotal_Q, strValueFormat), "&nbsp;") & "</a></td>")

                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                End If
                intT1Count += 1
                ' -------------------------------------------------------------------------
            Loop       ' Group Loop
            ' ---- Print Group 1 Footer - Totals --------------------------------------
            If Trim(strGroupName1) <> "" And intT1Count > 1 Then
                strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1)
                strAnchor = GetAnchorString(strGroupString, intReportLevel > 2)

                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='38%' align='left' valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & "Total</a>&nbsp;</td>")

                For k = 0 To dtCol.Rows.Count - 1
                    strValue = "2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart"), MISReportFx.DateFormat) _
                        & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd"), MISReportFx.DateFormat) _
                        & "|" & strGroupString
                    strAnchor = GetAnchorString(strValue)
                    strAnchor_Q = GetAnchorString(strValue & "|26~1")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap  align=center valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor & IIf(dblT1ShipValue(k) > 0, Format(dblT1ShipValue(k), strValueFormat), "&nbsp;") & "</a></td>")

                    If blnSummaryFlag Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=center valign='top' class='BorderTop BorderRight questext2 Bold'>" & strAnchor_Q & IIf(G1_Total_Q(k) > 0, Format(G1_Total_Q(k), strValueFormat), "&nbsp;") & "</a></td>")
                Next
                strAnchor = GetAnchorString(strGroupString)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap  align=right valign='top' class='BorderTop " & IIf(blnSummaryFlag, "BorderRight", "BorderRightSilver") & " questext2 Bold'>" & strAnchor & IIf(dblHT1ShipValue > 0, Format(dblHT1ShipValue, strValueFormat), "&nbsp;") & "</a></td>")

                If blnSummaryFlag Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=center valign='top' class='BorderTop BorderRightSilver questext2 Bold'>" & strAnchor & IIf(G1_GTotal_Q > 0, Format(G1_GTotal_Q, strValueFormat), "&nbsp;") & "</a></td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            End If
            ' -------------------------------------------------------------------------
        End While       ' Group Loop

        ' ---- Print Summary - Grand Totals ---------------------------------------
        strAnchor = GetAnchorString("", intReportLevel > 2)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' width='40%' align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & strAnchor & "Grand Total</a>&nbsp;</td>")
        For k = 0 To dtCol.Rows.Count - 1
            strValue = "2~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateStart"), MISReportFx.DateFormat) _
                & "|3~" & MISReportFx.CommonFxn.DateCheck.DateToString(dtCol.Rows(k).Item("YDateEnd"), MISReportFx.DateFormat)
            strAnchor = GetAnchorString(strValue)
            strAnchor_Q = GetAnchorString(strValue & "|26~1")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=center valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & strAnchor & IIf(dblGShipValue(k) > 0, Format(dblGShipValue(k), strValueFormat), "&nbsp;") & "<a/></td>")
            If blnSummaryFlag Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap  align=center valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & strAnchor_Q & IIf(FTotal_Q(k) > 0, Format(FTotal_Q(k), strValueFormat), "&nbsp;") & "</td>")
        Next

        strAnchor = GetAnchorString("")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=center valign='top' class='BorderTopSilver BorderBottomSilver " & IIf(blnSummaryFlag, "BorderRightWhite", "BorderRightSilver") & " questext2 Bold'>" & strAnchor & IIf(dblHGShipValue > 0, Format(dblHGShipValue, strValueFormat), "&nbsp;") & "</a></td>")
        If blnSummaryFlag Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td nowrap align=center valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questext2 Bold'>" & strAnchor & IIf(FGTotal_Q > 0, Format(FGTotal_Q, strValueFormat), "&nbsp;") & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr></table><br /><br /><br />")
        ' -------------------------------------------------------------------------
    End Sub

    Private Sub GenerateEnquiryDetail(ByVal intMode As Integer)
        Dim i, iSr, iSrNo, idr As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strValue, strAnchor, strEnquiryID, strGroupString As String
        Dim blnGroup1Printed, blnGroup2Printed, blnGroup3Printed, BlnEnquiryPrinted As Boolean
        Dim drENQ As DataRow()
        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 Then Exit Sub
        ' -------------------------------------------------------------------------
        FormatReportColumnDTL(intMode)
        i = 0 : iSr = 0
        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            blnGroup1Printed = False
            Do While i < dtTemp.Rows.Count ' Group 2 Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit Do
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                blnGroup2Printed = False

                While i < dtTemp.Rows.Count ' Group 3 Loop
                    If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Then Exit While
                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))
                    blnGroup3Printed = False
                    drENQ = dtAll.Select("GroupID1='" & strGroupID1 & "' And GroupID2='" & strGroupID2 & "' And GroupID3='" & strGroupID3 & "' ")
                    idr = 0 : iSrNo = 0

                    Do While idr < drENQ.Length ' EnQuiry Loop
                        strEnquiryID = Trim(drENQ(idr).Item("CH_RowID"))
                        BlnEnquiryPrinted = False
                        iSrNo = iSrNo + 1
                        While idr < drENQ.Length ' Item And Final Loop
                            If strEnquiryID <> Trim(drENQ(idr).Item("CH_RowID")) Then Exit While

                            If (strGroupID1 <> "" Or strGroupName1 <> "") And Not blnGroup1Printed Then
                                iSr = iSr + 1
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                                'MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTop questext2 Bold'>" & Trim(iSr) & "</td>")
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='4' align='left' valign='top' class='BorderRightSilver BorderTop questext2 Bold'>" & Trim(strGroupName1) & "</td>")

                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '0
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '0
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(iDtl_ReportShow > 0, "BorderRight", "BorderRightSilver") & " BorderTop questext2 Bold'>&nbsp;</td>") '

                                'Status Hide Show
                                If iDtl_ReportShow = 99 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '1


                                If iDtl_ReportShow > 0 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '1
                                If iDtl_ReportShow > 0 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '1

                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '2
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRightSilver BorderTop questext2 Bold'>&nbsp;</td>") '3

                                If blnShowPrice Then
                                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '4
                                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '5
                                End If

                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRightSilver BorderTop questext2 Bold'>&nbsp;</td>") '6

                                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                                blnGroup1Printed = True
                            End If

                            If (strGroupID2 <> "" Or strGroupName2 <> "") And Not blnGroup2Printed Then
                                iSr = IIf(strGroupName1 = "", iSr + 1, iSr)
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")

                                'MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTop questext2 Bold'>" & IIf(strGroupName1 = "", Trim(iSr), "") & "</td>")
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='left' valign='top' class='BorderTop questext2 Bold'>&nbsp;&nbsp;&nbsp;</td>")
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' align='left' valign='top' class='BorderRightSilver BorderTop questext2 Bold'>" & Trim(strGroupName2) & "</td>")

                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '0
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '0
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(iDtl_ReportShow > 0, "BorderRight", "BorderRightSilver") & " BorderTop questext2 Bold'>&nbsp;</td>")


                                'Status Hide Show
                                If iDtl_ReportShow = 99 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '1


                                If iDtl_ReportShow > 0 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '1
                                If iDtl_ReportShow > 0 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRightSilver BorderTop questext2 Bold'>&nbsp;</td>") '1

                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '2
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '3

                                If blnShowPrice Then
                                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '4
                                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '5
                                End If

                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRightSilver BorderTop questext2 Bold'>&nbsp;</td>") '6
                                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                                blnGroup2Printed = True
                            End If


                            ' ---- Print Group Header 3 -----------------------------------------------
                            If (strGroupID3 <> "" Or strGroupName3 <> "") And Not blnGroup3Printed Then
                                'strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3)
                                'strAnchor = GetAnchorString(strGroupString)
                                strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3)
                                strAnchor = GetAnchorString(strGroupString, intReportLevel > 2)

                                iSr = IIf(strGroupName1 = "" And strGroupName2 = "", iSr + 1, iSr)
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow' >")
                                ' MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTop questext2 Bold'>" & IIf(strGroupName1 = "" And strGroupName2 = "", Trim(iSr), "") & "</td>")
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='left' valign='top' class='BorderTop questext2 Bold'>&nbsp;&nbsp;&nbsp;</td>")
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' align='left' valign='top' class='BorderTop questext2 Bold'>&nbsp;&nbsp;&nbsp;</td>")
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' align='left' valign='top' class='BorderRightSilver BorderTop questext2 Bold'>" & strAnchor & "" & Trim(strGroupName3) & "</a></td>")

                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '0
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") 'RowID
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(iDtl_ReportShow > 0, "BorderRight", "BorderRightSilver") & " BorderTop questext2 Bold'>&nbsp;</td>")

                                'Status Hide Show
                                If iDtl_ReportShow = 99 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '1


                                If iDtl_ReportShow > 0 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '1
                                If iDtl_ReportShow > 0 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRightSilver BorderTop questext2 Bold'>&nbsp;</td>") '1

                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '2
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '3
                                If blnShowPrice Then
                                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '4
                                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;</td>") '5
                                End If
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRightSilver BorderTop questext2 Bold'>&nbsp;</td>") '6

                                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                                blnGroup3Printed = True
                            End If
                            ' '' -------------------------------------------------------------------------

                            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                            'MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='1' valign='top' class='BorderLeftSilver BorderRight BorderTop questext2 Bold'>&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' colspan='4' valign='top' class=' BorderRightSilver BorderTop questext2 Bold'>&nbsp;</td>")
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='top' class=' BorderRight BorderTop questext2'>" & IIf(Not BlnEnquiryPrinted, Trim(iSrNo) & ".", "") & "</td>") '0
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='top' class=' BorderRight BorderTop questext2'><a class='questions' > " & IIf(Not BlnEnquiryPrinted, Trim(drENQ(idr).Item("CH_RowID")), "") & "</a></td>") '0

                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='top' class='" & IIf(iDtl_ReportShow > 0, "BorderRight", "BorderRightSilver") & " BorderTop questext2'>" & IIf(Not BlnEnquiryPrinted, MISReportFx.CommonFxn.DateCheck.DateToString(drENQ(idr).Item("CH_RequestDate"), MISReportFx.DateFormat), "") & "</td>") '1

                            If iDtl_ReportShow = 99 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='top' class=' BorderRight BorderTop questext2'>" & IIf(Not BlnEnquiryPrinted, IIf(Val(drENQ(idr).Item("CH_Status")) > 0, "Responded", "Pending"), "") & "</td>") '1

                            If iDtl_ReportShow > 0 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='top' class=' BorderRight BorderTop questext2'>" & IIf(Not BlnEnquiryPrinted, Trim(drENQ(idr).Item("POffer_No")), "") & "</td>") 'Product No
                            If iDtl_ReportShow > 0 Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='center' valign='top' class=' BorderRightSilver BorderTop questext2'>" & IIf(Not BlnEnquiryPrinted, Trim(drENQ(idr).Item("POffer_Name")), "") & "</td>") 'Product Name

                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTop questext2'><a class='questions' href=javascript:CallForm(" & Chr(34) & "SET" & Chr(34) & "," & Chr(34) & Trim(drENQ(idr).Item("CD_ItemID")) & Chr(34) & ") >" & Trim(drENQ(idr).Item("CD_ItemNo")) & "</a></td>") '3
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class=' BorderRight BorderTop questext2'>" & Val(drENQ(idr).Item("CD_Qty")) & "</td>") '4
                            If blnShowPrice Then
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRight BorderTop questext2'>" & Trim(drENQ(idr).Item("CD_ItemUnit")) & "</td>") '5
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class=' BorderRightSilver BorderTop questext2'>" & Val(drENQ(idr).Item("CD_Price")) & "</td>") '6
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class=' BorderRightSilver BorderTop questext2'>" & Val(drENQ(idr).Item("CD_Price")) * Val(drENQ(idr).Item("CD_Qty")) & "</td>") '6
                            Else
                                MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class=' BorderRightSilver BorderTop questext2'>" & Trim(drENQ(idr).Item("CD_ItemUnit")) & "</td>") '5
                            End If

                            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")


                            If Not BlnEnquiryPrinted Then BlnEnquiryPrinted = True

                            idr = idr + 1
                        End While 'Item And Final Loop End

                    Loop 'Enquiry Loop End

            i += 1

        End While 'Group3 Loop End

            Loop 'Group2 Loop End

        End While 'Group1 Loop End
        ' Bottom Border
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='BorderTopSilver'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='" & iDtl_Col & "' class='BorderTopSilver'>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</table><br /><br /><br />")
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
             & Chr(34) & "MIS_ENQ01" & Chr(34) & ", " _
             & Chr(34) & "401026000" & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamInfo, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillFullText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strRowDataString, "#", "%23"), "&", "%26") & Chr(34) & ")'>"
        ' -------------------------------------------------------------------------

        Return strAnchorString
    End Function
#End Region

#Region " Format Report - Header "
    Public Sub FormatReportColumnDTL(ByVal intMode As Integer)
        Dim strColumnHeading As String
        Dim iEnqCol, FixCol, iTtemCol As Integer
        strColumnHeading = ""
        If Trim(strXCaption(0)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(2))

        iEnqCol = IIf(iDtl_ReportShow = 99, 6, IIf(iDtl_ReportShow = 1, 5, 3))
        iTtemCol = IIf(blnShowPrice, 5, 3)

        FixCol = 4

        iDtl_Col = FixCol + iEnqCol + iTtemCol




        MISReportFx.PutValue(intMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
        MISReportFx.PutValue(intMode, "<tr height='24px'>")
        'MISReportFx.PutValue(intMode, "<td width='2%' align=center valign=middle class='silver BorderLeftSilver BorderBottom BorderTopSilver BorderRightWhite questext2 Bold'>Sr.</td>")
        MISReportFx.PutValue(intMode, "<td colspan='4' width='25%' align=center valign=middle class='silver BorderLeftSilver BorderTopSilver BorderBottom BorderRightSilver questext2 Bold'>")
        MISReportFx.PutValue(intMode, "" & strColumnHeading & "</td>")
        MISReportFx.PutValue(intMode, "<td align=center valign=middle colspan='" & iEnqCol & "' class='silver BorderTopSilver BorderRightSilver BorderBottom questext2 Bold'>Enquiry Detail</td>")
        MISReportFx.PutValue(intMode, "<td align=center valign=middle colspan='" & iTtemCol & "' class='silver BorderTopSilver BorderRightSilver BorderBottom questext2 Bold'>Item Detail</td>")

        MISReportFx.PutValue(intMode, "</tr>")

        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td colspan='4' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questext2 Bold'></td>")
        MISReportFx.PutValue(intMode, "<td width='2%' align=center valign=middle class='silver  BorderBottom BorderTopSilver BorderRightWhite questext2 Bold'>Sr.</td>")
        MISReportFx.PutValue(intMode, "<td colspan='1' align=center valign=middle class='silver BorderTopSilver BorderRightWhite questext2 Bold'>Enquiry No</td>")
        MISReportFx.PutValue(intMode, "<td colspan='1' align=center valign=middle class='silver BorderTopSilver BorderRightWhite questext2 Bold'>Enquiry Date</td>")



        If iDtl_ReportShow = 99 Then MISReportFx.PutValue(intMode, "<td colspan='1' align=center valign=middle class='silver BorderTopSilver BorderRightWhite questext2 Bold'>Request Status</td>")

        If iDtl_ReportShow > 0 Then MISReportFx.PutValue(intMode, "<td colspan='1' align=center valign=middle class='silver BorderTopSilver BorderRightWhite questext2 Bold'>Offer No</td>")
        If iDtl_ReportShow > 0 Then MISReportFx.PutValue(intMode, "<td colspan='1' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questext2 Bold'>Offer Name</td>")

        MISReportFx.PutValue(intMode, "<td align=center valign=middle colspan='1' class='silver BorderTopSilver BorderRightWhite BorderBottom questext2 Bold'>Item Desc</td>")
        MISReportFx.PutValue(intMode, "<td align=center valign=middle colspan='2' class='silver BorderTopSilver BorderBottom questext2 Bold " & IIf(Not blnShowPrice, "BorderRightSilver", "BorderRightWhite") & "'>Item Qty</td>")

        If blnShowPrice Then
            MISReportFx.PutValue(intMode, "<td align=center valign=middle colspan='1' class='silver BorderTopSilver BorderRightWhite BorderBottom questext2 Bold'>Price(Per Unit)</td>")
            MISReportFx.PutValue(intMode, "<td align=center valign=middle colspan='1' class='silver BorderTopSilver BorderRightSilver BorderBottom questext2 Bold'>Total Price</td>")
        End If

        MISReportFx.PutValue(intMode, "</tr>")
    End Sub
    Public Sub FormatReportColumnSUM(ByVal intMode As Integer)
        Dim intCol As Integer
        Dim strValue, strValue2, strColumnHeading, sSubHeading As String
        Dim dtSome1, dtSome2 As Date
        strColumnHeading = "" : strValue = "" : strValue2 = "" : sSubHeading = ""
        If Trim(strXCaption(0)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(2))


        MISReportFx.PutValue(intMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td colspan='3' width='40%' align=center valign=middle class='silver BorderLeftSilver BorderTopSilver BorderRightWhite questext2 Bold'>")
        MISReportFx.PutValue(intMode, "</td>")
        MISReportFx.PutValue(intMode, "<td width='60%' colspan='" & Format(((dtCol.Rows.Count + 1) * IIf(blnSummaryFlag, 2, 1)), "0") & "' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questext2 Bold'>" & strColumnCaptionForValue & "</td>")
        MISReportFx.PutValue(intMode, "</tr>")

        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td colspan='3' width='40%' align=center valign=middle class='silver BorderLeftSilver BorderRightWhite questext2 Bold'>")
        MISReportFx.PutValue(intMode, "" & strColumnHeading & "</td>")

        If blnSummaryFlag Then sSubHeading = "<tr><td colspan='3' width='40%' align=center valign=middle class='silver BorderLeftSilver BorderRightWhite questext2 Bold'></td>"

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
            Else : strValue = "Total"
            End If

            If blnSummaryFlag Then
                sSubHeading &= "<td colspan='1' align=center valign=middle class='silver BorderTopWhite " & IIf(intCol = dtCol.Rows.Count, "BorderRightSilver", "BorderRightWhite") & " questext2 Bold'>Enquiry</td>"
                sSubHeading &= "<td colspan='1' align=center valign=middle class='silver BorderTopWhite " & IIf(intCol = dtCol.Rows.Count, "BorderRightSilver", "BorderRightWhite") & " questext2 Bold'>Quotation</td>"
            End If
            MISReportFx.PutValue(intMode, "<td colspan='" & IIf(blnSummaryFlag, "2", "1") & "' align=center valign=middle class='silver BorderTopWhite " & IIf(intCol = dtCol.Rows.Count, "BorderRightSilver", "BorderRightWhite") & " questext2 Bold'>")
            MISReportFx.PutValue(intMode, strValue & "</td>")
        Next
        MISReportFx.PutValue(intMode, "</tr>")

        If blnSummaryFlag Then
            sSubHeading &= "</tr>"
            MISReportFx.PutValue(intMode, sSubHeading)
        End If




    End Sub
#End Region


#Region " Build Query "
    Public Function GenerateEnquiryDetailQuery() As String
        Dim strQuery, strView, strPOMIS2View, strYValue, strDateField, strValue2, strWhere, strValue, strValue1, strDateFilterString() As String
        Dim intStartDateIndex As Int16
        intStartDateIndex = IIf(MISReportFx.RepID = "MIS089", 1, 2)
        strPOMIS2View = "" : strRepCurrSymbol = "" : strYValue = "" : strDateField = "" : strWhere = "" : strValue = "" : strValue1 = "" : strColumnCaptionForValue = ""

        ' -- Select Period ------------------------------------------------
        If Val(arrParamString(24)) > 0 Then
            strWhere &= " And CHdr.RequestDate >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
           " And DateAdd(d, -1, CHdr.RequestDate) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "

        End If

        If Val(arrParamString(26)) < 99 Then
            strWhere &= " And  (Case When Isnull(POffer.pRowID,'')<>'' Then 1 Else 0 End) =" & Val(arrParamString(26)) & " "
        End If

        If Trim(arrParamString(47)) <> "" Then
            strWhere &= " And (CHdr.pRowID Like '%" & Trim(arrParamString(47)) & "%' Or "
            strWhere &= " ENQ.FirstName Like '%" & Trim(arrParamString(47)) & "%' Or "
            strWhere &= " ENQ.LastName Like '%" & Trim(arrParamString(47)) & "%' "
            strWhere &= " ) "
        End If


        If Trim(arrParamString(81)) <> "" Then strWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("AssoCont.AssoID", arrParamString(81))

        If Trim(arrParamString(82)) <> "" Then strWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("ENQ.pRowID", arrParamString(82))

        If Trim(arrParamString(83)) <> "" Then strWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("ENQ.CountryCode", arrParamString(83))

        If Trim(arrParamString(84)) <> "" Then strWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("ENQ.EnqSource", arrParamString(84))

        If Trim(arrParamString(85)) <> "" Then strWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("Item.chrVal1", arrParamString(85))

        If Trim(arrParamString(86)) <> "" Then strWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("Item.chrVal3", arrParamString(86))

        If Trim(arrParamString(87)) <> "" Then strWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("Item.ProdID", arrParamString(87))


        If Trim(arrParamString(81)) <> "" Then strJoinON &= " Left Join AssoContact AssoCont on Isnull(AssoCont.BuyerID,'') = ENQ.pRowID "
        'If Trim(arrParamString(85)) <> "" Or Trim(arrParamString(86)) <> "" Or Trim(arrParamString(87)) <> "" Then strJoinON &= " Left Join ItemMst ItmTbl on ItmTbl.pRowID = CItem.ItemID "

        ' -----------------------------------------------------------------
        ' =========================================================================================================

        ' -- Select Period ------------------------------------------------
        strYValue = "[dbo].[CalculateFlexiDate](" & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & ", " & _
            " CHdr.RequestDate, " & Val(arrParamString(25)) & ", ##TYPE##)"
        ' -----------------------------------------------------------------


        ' =========================================================================================================

        strView = "Select "
        strView &= " " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
               " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
               " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
               " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
               " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
               " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, " & _
               " " & IIf(Trim(strXValueIDs(3)) = "", "''", Trim(strXValueIDs(3))) & " As ColumnID, " & _
               " " & IIf(Trim(strXValue(3)) = "", "''", Trim(strXValue(3))) & " As ColumnName, "

        'strView &= " " & Replace(strYValue, "##TYPE##", "1") & " As YDateStart, " & Replace(strYValue, "##TYPE##", "2") & " As YDateEnd, "
        '--Buyer Detail
        strView &= "ENQ.pRowID As Buyer_ID, "
        strView &= "ENQ.FirstName As Buyer_FName, "
        strView &= "ENQ.EMail As Buyer_EMail, "
        strView &= "ENQ.JobPosition As Buyer_JobPosition, "
        strView &= "ENQ.CountryCode As Buyer_CountryID, "
        strView &= "ENQ.PhoneNo As Buyer_PhoneNo, "
        strView &= "ENQ.ZIP As Buyer_ZIP, "
        strView &= "ENQ.Industry As Buyer_Industry, "
        strView &= "ENQ.BusinessNature As Buyer_BNature, "
        strView &= " Isnull(GMst_ENQ.MainDescr,'') As ENQ_Source, "
        '--Cart Hdr
        strView &= " CHdr.pRowID As CH_RowID, "
        strView &= " (Case When Isnull(POffer.pRowID,'')<>'' Then 1 Else 0 End)  As CH_Status,"
        strView &= " CHdr.RequestDate As CH_RequestDate,"
        '--Cart ItemDetail
        strView &= "CItem.pRowID As CD_RowID,"
        strView &= "CItem.ItemID  As CD_ItemID, "
        strView &= "Isnull(CItem.Qty,0)  As CD_Qty, "
        strView &= "Isnull(CItem.ItemPrice,0)  As CD_Price, "
        strView &= "Isnull(LTRIM(RTRIM(Item.ItemDescr)),'') As CD_ItemDescr, "
        strView &= " Isnull(Left(Item.ItemNo,2) + Convert(varchar,Convert(int,Substring(Item.ItemNo,3,8))),'') As CD_ItemNo, "
        strView &= " Isnull(GMst_ItemUnit.MainDescr,'') As CD_ItemUnit, "
        '--Product Offer Detail
        strView &= ""
        strView &= " Isnull(POffer.pRowID,'') As POffer_ID, "
        strView &= " Isnull(POffer.OfferNo,'') As POffer_No, "
        strView &= " Isnull(POffer.OfferName,'') As POffer_Name "
        strView &= ""
        strView &= " from CartItemDtl CItem "
        strView &= " Left Join CartHdr CHdr on CHdr.pRowID=CItem.CartHdrID "
        strView &= " Left Join product_OfferHdr POffer On POffer.EnquiryId=CHdr.pRowID "

        strView &= " Inner Join Enqury ENQ on ENQ.pRowID=CHdr.UserID "
        strView &= " Left Join ItemMst Item on Item.pRowID=CItem.ItemID "
        strView &= " Left Join GenMst GMst_ItemUnit On GMst_ItemUnit.pGenRowID=Item.UnitID And GMst_ItemUnit.GenID='050' "

        strView &= " Left Join GenMst GMst_ENQ On GMst_ENQ.pGenRowID=ENQ.EnqSource And GMst_ENQ.GenID='570' "

        strView &= strJoinON
        strView &= " Where 1=1 "
        strView &= strWhere
        strView &= " Order By GroupName1, GroupName2, GroupName3 "
        strQuery = strView
        ' =========================================================================================================

        Return strQuery
    End Function

    Public Function GenerateEnquirySummaryQuery() As String
        Dim strQuery, strView, strPOMIS2View, strYValue, strDateField, strValue2, strWhere, strValue, strValue1, strDateFilterString() As String
        Dim intStartDateIndex As Int16

        strPOMIS2View = "" : strRepCurrSymbol = "" : strYValue = "" : strDateField = "" : strWhere = "" : strValue = "" : strValue1 = "" : strColumnCaptionForValue = ""


        ' -- Columnar Data Caption -----------------------------------------
        If Val(arrParamString(25)) > 10 Then      ' Yearly
            strColumnCaptionForValue &= " for the Year"
        ElseIf Val(arrParamString(25)) = 2 Then           ' Quarterly
            strColumnCaptionForValue &= " for the Quarter"
        ElseIf Val(arrParamString(25)) = 3 Then       ' Weekly
            strColumnCaptionForValue &= " for the Week"
        ElseIf Val(arrParamString(25)) = 0 Then 'Consolidate
            strColumnCaptionForValue &= " for the Period"
        Else                                        ' Monthly
            strColumnCaptionForValue &= " for the Month"
        End If
        ' ------------------------------------------------------------------

        ' -- Select Period ------------------------------------------------
        If Val(arrParamString(24)) > 0 Then
            strWhere &= " And CHdr.RequestDate >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
           " And DateAdd(d, -1, CHdr.RequestDate) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "

        End If

        blnSummaryFlag = Val(arrParamString(26)) >= 99

        If Val(arrParamString(26)) < 99 Then
            strWhere &= " And (Case When Isnull(POffer.pRowID,'')<>'' Then 1 Else 0 End)=" & Val(arrParamString(26)) & " "
        End If

        If Trim(arrParamString(47)) <> "" Then
            strWhere &= " And (CHdr.pRowID Like '%" & Trim(arrParamString(47)) & "%' Or "
            strWhere &= " ENQ.FirstName Like '%" & Trim(arrParamString(47)) & "%' Or "
            strWhere &= " ENQ.LastName Like '%" & Trim(arrParamString(47)) & "%' "
            strWhere &= " ) "
        End If

        If Trim(arrParamString(81)) <> "" Then strWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("AssoCont.AssoID", arrParamString(81))

        If Trim(arrParamString(82)) <> "" Then strWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("ENQ.pRowID", arrParamString(82))

        If Trim(arrParamString(83)) <> "" Then strWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("ENQ.CountryCode", arrParamString(83))

        If Trim(arrParamString(84)) <> "" Then strWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("ENQ.EnqSource", arrParamString(84))

        If Trim(arrParamString(85)) <> "" Then strWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItmTbl.chrVal1", arrParamString(85))

        If Trim(arrParamString(86)) <> "" Then strWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItmTbl.chrVal3", arrParamString(86))

        If Trim(arrParamString(87)) <> "" Then strWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItmTbl.ProdID", arrParamString(87))

        'If Trim(arrParamString(101)) <> "" Then strWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("ENQ.pRowID", arrParamString(101))

        'If Trim(arrParamString(102)) <> "" Then strWhere &= MISReportFx.FrontObject.GetMultiSelectionHelp("ENQ.CountryCode", arrParamString(102))
        ' =========================================================================================================

        'Join 
        If Trim(arrParamString(81)) <> "" Then strJoinON &= " Left Join AssoContact AssoCont on Isnull(AssoCont.BuyerID,'') = ENQ.pRowID "
        If Trim(arrParamString(85)) <> "" Or Trim(arrParamString(86)) <> "" Or Trim(arrParamString(87)) <> "" Then strJoinON &= " Left Join ItemMst ItmTbl on ItmTbl.pRowID = CItem.ItemID "


        ' -- Select Period ------------------------------------------------
        strYValue = "[dbo].[CalculateFlexiDate](" & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & ", " & _
            " CHdr.RequestDate, " & Val(arrParamString(25)) & ", ##TYPE##)"
        ' -----------------------------------------------------------------

       
       


        ' =========================================================================================================

        strView = "Select Distinct CHdr.pRowID  As CH_RowID, "
        strView &= " " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
               " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
               " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
               " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
               " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
               " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, " & _
               " " & IIf(Trim(strXValueIDs(3)) = "", "''", Trim(strXValueIDs(3))) & " As ColumnID, " & _
               " " & IIf(Trim(strXValue(3)) = "", "''", Trim(strXValue(3))) & " As ColumnName, "
        If Val(arrParamString(25)) = 0 Then
            strView &= " " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " As YDateStart, " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " As YDateEnd, "
        Else
            strView &= " " & Replace(strYValue, "##TYPE##", "1") & " As YDateStart, " & Replace(strYValue, "##TYPE##", "2") & " As YDateEnd, "
        End If

        '--Buyer Detail
        strView &= "ENQ.pRowID As Buyer_ID, "
        strView &= "ENQ.FirstName As Buyer_FName, "
        strView &= "ENQ.EMail As Buyer_EMail, "
        strView &= "ENQ.JobPosition As Buyer_JobPosition, "
        strView &= "ENQ.CountryCode As Buyer_CountryID, "
        strView &= "ENQ.PhoneNo As Buyer_PhoneNo, "
        strView &= "ENQ.ZIP As Buyer_ZIP, "
        strView &= "ENQ.Industry As Buyer_Industry, "
        strView &= "ENQ.BusinessNature As Buyer_BNature, "
        '--Cart Hdr
        strView &= " CHdr.pRowID As CH_Status,"
        strView &= " CHdr.RequestDate As CH_RequestDate, "
        strView &= " (Case When Isnull(POffer.pRowID,'')<>'' Then 1 Else 0 End) As  QuotationStatus "

        'Cart ItemDtl
        strView &= "From CartItemDtl CItem "

        strView &= " Left Join CartHdr CHdr on CHdr.pRowID=CItem.CartHdrID "
        strView &= " Left Join product_OfferHdr POffer On POffer.EnquiryId=CHdr.pRowID "
        strView &= " Inner Join Enqury ENQ on ENQ.pRowID=CHdr.UserID "
        strView &= strJoinON
        strView &= " Where 1=1 "
        strView &= strWhere
        'strView &= " Order By GroupName1, GroupName2, GroupName3 "

        ' =================== Compress Data =======================================================================
        strQuery = "SELECT v.GroupID1, v.GroupName1, v.GroupID2, v.GroupName2, v.GroupID3, v.GroupName3, v.YDateStart, v.YDateEnd, " & _
             " Sum(Case When QuotationStatus=0 Then 1 Else 0 End) As QuotationPending,Sum(Case When QuotationStatus=1 Then 1 Else 0 End) As QuotationSent,Count(CH_RowID) AS TotalCount " & _
             " FROM (" & strView & ") v "
        strQuery &= " GROUP BY v.GroupID1, v.GroupName1, v.GroupID2, v.GroupName2, v.GroupID3, v.GroupName3, v.YDateStart, v.YDateEnd " & _
        " ORDER BY v.GroupName1, v.GroupName2, v.GroupName3, v.YDateStart, v.YDateEnd "
        ' =========================================================================================================

        Return strQuery
    End Function

    Private Function GetAdditionalCriteria() As String
        Dim strSelQry As String

        strSelQry = ""

        ' -- Team Filter --------------------------------------------------
        strSelQry &= " And " & MISReportFx.POFxn.GetUserInPOTeamCount(, , MISReportFx.ContactType, MISReportFx.UserID, MISReportFx.IsSrMgmt, MISReportFx.ContactID, MISReportFx.AssoContactID) & " > 0 "
        ' -- End - Team Filter --------------------------------------------

        ' -- Order Type ---------------------------------------------------
        If Val(arrParamString(26)) > 0 Then
            strSelQry &= " and POHdr.OrderType = " & (Val(arrParamString(26)) - 1) & " "
            strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & "Order Type: " & IIf(Val(arrParamString(26)) = 3, "Promotional", IIf(Val(arrParamString(26)) = 2, "Repeat", "Initial"))
        End If
        ' -- End - Order Type ---------------------------------------------

        ' -- Color Code ---------------------------------------------------
        If Val(arrParamString(27)) > 0 Then
            strSelQry &= " And POHdr.ColorID = " & (Val(arrParamString(27)) - 1) & " "
            strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & "PO Color Level: " & IIf(Val(arrParamString(27)) = 3, "Green", IIf(Val(arrParamString(27)) = 2, "Yellow", "Red"))
        End If
        ' -- End - Color Code ---------------------------------------------

        ' -- PO Level -----------------------------------------------------
        If Trim(arrParamString(28)) <> "" Then
            strSelQry &= " And POHdr.POLevelID = '" & Trim(arrParamString(28)) & "' "
            strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & "PO Level: " & MISReportFx.FrontObject.RetrieveInfo("GenMst", "pGenRowID = '" & Trim(arrParamString(28)) & "' ", "MainDescr")
        End If
        ' -- End - PO Level -----------------------------------------------

        ' -- Item Repeat Status -------------------------------------------
        If Val(arrParamString(32)) > 0 Then
            strSelQry &= " And POItemHdr.ItemRepeat " & IIf(Val(arrParamString(32)) = 1, " < 1", " > 0") & " "
            strSpecialSelCriteria &= IIf(Trim(strSpecialSelCriteria) = "", "", "; ") & "" & IIf(Val(arrParamString(32)) = 1, "New", "Repeat") & " Items"
        End If
        ' -- End - Color Code ---------------------------------------------

        ' -- Item ID ------------------------------------------------------
        If Trim(arrParamString(60)) <> "" Then
            strSelQry &= " And POItemHdr.ItemID = '" & Trim(arrParamString(60)) & "' "
        End If
        ' -- End - PO Level -----------------------------------------------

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
        strSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.DeptID", arrParamString(84), )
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
