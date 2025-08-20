Imports Microsoft.VisualBasic
Imports System.Web.Mail
Imports System.Web
Imports System.Web.Configuration
Imports BuyerEaseBH

Public Class ItemStatusSummary
    Private MISReportFx As MISReports
    Public FrontObject As FrontCommon
    Private ds As DataSet
    Private dtTemp As DataTable

    Private arrParamString(), arrMoreParamInfo(), strXCaption(2), strXValue(2), strXValueIDs(2), strXValueIdx(2), strXValueSelIdx(2), strRowDataString As String
    Private strMonth1, strMonth2, strDate1, strDate2, strFinYearID, strFinYearName, strJoinON, strAddOnWhereForSubQry, strAddOnWhereForMainQry As String '' dtYearOpen, dtYearClose, dtMonth, dtMonthEndDt, 
    Private intBusinessTarget, intReportLevel As Int16
    Private dtDate1, dtDate2, dtMonth As Date
#Region " Generate a Constructor "
    Public Sub New(ByVal objMISRep As MISReports)
        MISReportFx = objMISRep
        ' =========================================================================================================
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

        ' ---- Get Fiscal Tear ------------------------------------------
        Dim colFinYr As Collection
        colFinYr = MISReportFx.CommonFxn.GetFiscalYear(strMonth2)
        strFinYearID = colFinYr.Item(1)
        strFinYearName = colFinYr.Item(2)
        ' ---------------------------------------------------------------

        ' -- Set Row Data --------------------------------------------------
        strJoinON = SetRowData()
        ' ------------------------------------------------------------------
        ' -- Set Additional Filter Criteria --------------------------------
        strAddOnWhereForSubQry = GetAdditionalCriteriaForSubQry()
        ' ------------------------------------------------------------------
        ' =========================================================================================================
    End Sub
#End Region

#Region " Generate MIS Report Fuction "
    Public Sub GenerateMISReport()
        Dim i As Int16
        Dim strQry, strValue As String

        strQry = ""
        ' ============== Fetch Data ======================================================================
        MISReportFx.ProcessMessage = "Retrieving Data.."
        strQry = GenerateItemStatusQueryForFG()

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
        ReportGenerateItemStatusSummary(MISReportFx.OpenMode)
        ' ---------------------------------------------------------------

        ' -- Build Selection Criteria String -------------------------------
        strValue = BuildSelectionCriteriaMIS()
        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        ' ------------------------------------------------------------------

    End Sub
#End Region

#Region " Report Generation Design Format "
    Private Sub ReportGenerateItemStatusSummary(ByVal intMode As Integer)
        Dim i, j, k, intT1Count, intT2Count, intGroup3Count As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strValue, strAnchor, strGroupString As String
        Dim strItemNo, strItemDescr, strStatus, strItemNoT2, strItemNoT1, strStatusT1, strItemDescrT2, strItemDescrT1, strStatusT2 As String
        Dim dblOpenOrder As Double
        Dim dblT2OpenOrder As Double
        Dim dblT1ShipMTD, dblT1ShipYTD, dblT1OpenOrder As Double
        Dim dblGOpenOrder, dblGBusinessTarget As Double
        Dim blnGroup1Printed, blnGroup2Printed As Boolean
        '----------------------------------------------------------

        FormatReportColumn(intMode)

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='5' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------

        i = 0 : j = 0
        dblGOpenOrder = 0 : dblGBusinessTarget = 0
        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : blnGroup1Printed = False
            intT1Count = 0 : dblT1ShipMTD = 0 : dblT1ShipYTD = 0 : dblT1OpenOrder = 0

            Do While i < dtTemp.Rows.Count             ' Group 2 Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit Do
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : blnGroup2Printed = False
                intT2Count = 0 : dblT2OpenOrder = 0
                intGroup3Count = dtTemp.Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ").Length

                While i < dtTemp.Rows.Count     ' Detail Loop
                    If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Then Exit While
                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))

                    ' ---- Get Values into Variables ------------------------------------------
                    strItemNo = dtTemp.Rows(i).Item("ItemNo")
                    strItemDescr = dtTemp.Rows(i).Item("ItemDescr")
                    dblOpenOrder = dtTemp.Rows(i).Item("OrderQty")
                    strStatus = dtTemp.Rows(i).Item("Status")

                    dblT2OpenOrder += dblOpenOrder
                    dblT1OpenOrder += dblOpenOrder
                    dblGOpenOrder += dblOpenOrder
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 1 -----------------------------------------------
                    If Trim(strGroupID1) <> "" And Not blnGroup1Printed Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver questions Bold'>" & Trim(strGroupName1) & "</td>")
                        For k = 0 To 3
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='" & IIf(k = 3, "BorderRightSilver", "BorderRight") & " BorderTopSilver BorderBottom questions Bold'>&nbsp;</td>")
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
                        For k = 0 To 3
                            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderRightSilver BorderRight BorderTop" & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;</td>")
                        Next
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        blnGroup2Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Details ------------------------------------------------------

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    If intGroup3Count > 1 Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questions'>" & IIf(Trim(dtTemp.Rows(i).Item("GroupID3")) = "", Trim(dtTemp.Rows(i).Item("GroupName3")), Trim(dtTemp.Rows(i).Item("GroupName3"))) & "</a>&nbsp;</td>")
                        'MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questions'>" & Trim(dtTemp.Rows(i).Item("GroupName3")) & "</a>&nbsp;</td>")
                    Else
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='38%' align='left' valign='top' class='" & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & _
                            IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "", Trim(dtTemp.Rows(i).Item("GroupName2")), Trim(dtTemp.Rows(i).Item("GroupName2"))) _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "" Or Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", " - ") _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID3")) = "", Trim(dtTemp.Rows(i).Item("GroupName3")), Trim(dtTemp.Rows(i).Item("GroupName3"))) _
                            & "</a>&nbsp;</td>")
                    End If
                    'strAnchor = GetAnchorString083("21~65|2~" & strMonth1 & "|3~" & strMonth2 & "|" & strGroupString, True, True)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='5%' nowrap align=left valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strItemNo & "</td>")

                    'strAnchor = GetAnchorString083("21~65|2~" & strDate1 & "|3~" & strDate2 & "|" & strGroupString, True, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='25%' wrap align=left valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strItemDescr & "</td>")

                    'strAnchor = GetAnchorString083("21~11|2~" & strDate1 & "|3~" & strDate2 & "|" & strGroupString, True, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & IIf(dblOpenOrder > 0, Format(dblOpenOrder, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")

                    'strAnchor = GetAnchorString083("21~0|2~" & strDate1 & "|3~" & strDate2 & "|" & strGroupString, True, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='40%' wrap align=left valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strStatus & "</td>")

                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                    ' -------------------------------------------------------------------------

                    i += 1 : intT2Count += 1
                End While       ' Detail Loop
                ' ---- Print Group 2 Footer - Totals --------------------------------------

                If Trim(strGroupName2) <> "" And intT2Count > 1 Then
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2)

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>Sub Total&nbsp;</td>")

                    'strAnchor = GetAnchorString083("21~65|2~" & strMonth1 & "|3~" & strMonth2 & "|" & strGroupString, True, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='5%' nowrap align=left valign='top' class='BorderTop BorderRight questions Bold'>" & strItemNoT2 & "</td>")

                    'strAnchor = GetAnchorString083("21~65|2~" & strDate1 & "|3~" & strDate2 & "|" & strGroupString, True, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='25%' wrap align=left valign='top' class='BorderTop BorderRight questions Bold'>" & strItemDescrT2 & "</td>")

                    'strAnchor = GetAnchorString083("21~11|2~" & strDate1 & "|3~" & strDate2 & "|" & strGroupString, True, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT2OpenOrder > 0, Format(dblT2OpenOrder, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")

                    'strAnchor = GetAnchorString083("21~0|2~" & strDate1 & "|3~" & strDate2 & "|" & strGroupString, True, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='40%' nowrap align=left valign='top' class='BorderTop BorderRight questions Bold'>" & strStatusT2 & "</td>")

                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                End If
                intT1Count += 1
                ' -------------------------------------------------------------------------
            Loop       ' Group Loop
            ' ---- Print Group 1 Footer - Totals --------------------------------------

            If Trim(strGroupName1) <> "" And intT1Count >= 1 Then
                strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1))

                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='38%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>Total&nbsp;</td>")

                'strAnchor = GetAnchorString083("21~65|2~" & strMonth1 & "|3~" & strMonth2 & "|" & strGroupString, True, False)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='5%' nowrap align=left valign='top' class='BorderTop BorderRight questions Bold'>" & strItemNoT1 & "</td>")

                'strAnchor = GetAnchorString083("21~65|2~" & strDate1 & "|3~" & strDate2 & "|" & strGroupString, True, False)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='25%' wrap align=left valign='top' class='BorderTop BorderRight questions Bold'>" & strItemDescrT1 & "</td>")

                'strAnchor = GetAnchorString083("21~11|2~" & strDate1 & "|3~" & strDate2 & "|" & strGroupString, True, False)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>" & strAnchor & IIf(dblT1OpenOrder > 0, Format(dblT1OpenOrder, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")

                'strAnchor = GetAnchorString083("21~0|2~" & strDate1 & "|3~" & strDate2 & "|" & strGroupString, True, False)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='40%' nowrap align=left valign='top' class='BorderTop BorderRight questions Bold'>" & strStatusT1 & "</td>")

                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            End If
            ' -------------------------------------------------------------------------
        End While       ' Group Loop

        ' ---- Print Summary - Grand Totals ---------------------------------------

        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' width='40%' align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>Grand Total&nbsp;</td>")

        'strAnchor = GetAnchorString083("21~65|2~" & strMonth1 & "|3~" & strMonth2, True, False)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='5%' nowrap align=left valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>&nbsp;&nbsp;</td>")

        'strAnchor = GetAnchorString083("21~65|2~" & strDate1 & "|3~" & strDate2, True, False)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='25%' wrap align=left valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>&nbsp;&nbsp;</td>")

        'strAnchor = GetAnchorString083("21~11|2~" & strDate1 & "|3~" & strDate2, True, False)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & strAnchor & IIf(dblGOpenOrder > 0, Format(dblGOpenOrder, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")

        'strAnchor = GetAnchorString083("21~0|2~" & strDate1 & "|3~" & strDate2, True, False)
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='40%' wrap align=left valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>&nbsp;&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr></table><br /><br /><br />")
        ' -------------------------------------------------------------------------

    End Sub
#End Region

#Region " Format Report Column Heading "
    Public Sub FormatReportColumn(ByVal intMode As Integer)
        Dim strColumnHeading As String
        strColumnHeading = ""
        If Trim(strXCaption(0)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(2))

        MISReportFx.PutValue(intMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td colspan='3' width='40%' align=center valign=middle class='silver BorderLeftSilver BorderTopSilver BorderRightWhite questions Bold'>" & strColumnHeading & "</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Item Code</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Item Description</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Quantity</td>")
        MISReportFx.PutValue(intMode, "<td width='10%' align=center valign=middle class='silver BorderTopSilver BorderRightWhite questions Bold'>Status</td>")

        MISReportFx.PutValue(intMode, "</tr>")
    End Sub
#End Region

#Region " Make an Anchor String "
    Private Function GetAnchorString083(ByVal ReplaceStringValue As String, Optional ByVal Periodic As Boolean = True, Optional ByVal Detail As Boolean = False) As String
        Dim strAnchorString, strDrillParamInfo, strDrillParamText, strDrillFullText As String

        If MISReportFx.OpenMode > 5 Then Return ""

        ' ---- Initialize Values for Drill ----------------------------------------
        strDrillParamInfo = "" : strDrillParamText = "" : strDrillFullText = ""
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        If Not Periodic Then
            If Val(strXValueIdx(0)) < 1 And Val(strXValueIdx(1)) < 1 Then
                ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") _
                    & "33~" & strXValueIdx(2) & "|34~$$NEXTLEVEL$$"
            ElseIf Val(strXValueIdx(0)) < 1 Then
                ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") _
                    & "33~" & strXValueIdx(1) & "|34~" & strXValueIdx(2) & "|35~$$NEXTLEVEL$$"
            Else
                Return ""
            End If
        End If

        If Periodic Then
            ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") & "0~MIS088|24~0|25~1|26~|27~0|28~|29~1|30~0"
            ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") & "38~" & IIf(Detail, 7, 0)
        End If
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & IIf(Periodic, "7", "0") & Chr(34) & ", " _
             & Chr(34) & IIf(Periodic, "MIS088", "MIS083") & Chr(34) & ", " _
             & Chr(34) & IIf(Periodic, "401071000", "401083000") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamInfo, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillFullText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strRowDataString, "#", "%23"), "&", "%26") & Chr(34) & ")'>"
        ' -------------------------------------------------------------------------

        Return strAnchorString
    End Function
#End Region

#Region " Build Query "
    Public Function GenerateItemStatusQueryForFG() As String
        Dim strQuery, strView, strValue, strWhereForSubQry, strWhereForMainQry, strDateField As String

        strWhereForSubQry = "" : strWhereForMainQry = "" : strDateField = "" : strValue = ""

        ' --  Where Clause -------------------------------------------------

        ' -- Date Range -------------------------------------------------
        If Val(arrParamString(24)) <> 0 Then
            Select Case Val(arrParamString(24))
                Case 1 : strDateField = " POHdr.BuyerPODt "                        '' PO Date
                Case 2 : strDateField = " IHdr.InvDt "                             '' Invoice Date
                Case 3 : strDateField = " POHdr.recAddDt "                         '' PO Date Of Creation  
                Case 4 : strDateField = " IHdr.recAddDt "                          '' Invoice Date Of Creation 
                Case 5 : strDateField = " Item.recAddDt "                          '' Item Receiving Date  
            End Select
            strWhereForSubQry &= " And " & strDateField & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
            " And DateAdd(d, -1, " & strDateField & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
        End If

        ' -- Status Wise Search ----------------------------------------------
        If Val(arrParamString(26)) <> 0 Then
            Select Case Val(arrParamString(26))
                Case 1 : strWhereForMainQry &= " And ItmStatus.MRP_ID = '' "                                                                                                                                  '' MRP Not Generated
                Case 2 : strWhereForMainQry &= " And ItmStatus.MRP_ID <> '' And ItmStatus.VPO_ID = '' "                                                                                                       '' MRP Generated But Vendor PO Not Raised
                Case 3 : strWhereForMainQry &= " And ItmStatus.MRP_ID <> '' And ItmStatus.VPO_ID <> '' And ItmStatus.PROD_ID = '' "                                                                           '' Vendor PO Raised But Production Activity Not Generated
                Case 4 : strWhereForMainQry &= " And ItmStatus.MRP_ID <> '' And ItmStatus.VPO_ID <> '' And ItmStatus.PROD_ID <> '' And ItmStatus.Stock_ID = '' "                                              '' Vendor PO Raised But Item Not Received
                Case 5 : strWhereForMainQry &= " And ItmStatus.MRP_ID <> '' And ItmStatus.VPO_ID <> '' And ItmStatus.PROD_ID <> '' And ItmStatus.Stock_ID <> '' And ItmStatus.Invoice_ID = '' "               '' Item Received But Invoice Not Generated
                Case 6 : strWhereForMainQry &= " And ItmStatus.MRP_ID <> '' And ItmStatus.VPO_ID <> '' And ItmStatus.PROD_ID <> '' And ItmStatus.Stock_ID <> '' And ItmStatus.Invoice_ID <> '' "              '' Item Delivered
            End Select
        End If

        ' -- Search (According to Invoice, Item and PO wise) --------------------
        strValue = Trim(arrParamString(46))
        If Trim(strValue) <> "" Then
            Select Case Val(arrParamString(30))
                Case 0                         ' Invoice No
                    strWhereForSubQry &= " And (IHdr.InvNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "           Or IHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "           Or IHdr.pRowID like '%" & Replace(MISReportFx.FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                        "       ) "
                Case 1                         ' Item No
                    strWhereForSubQry &= " And (Item.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "           Or Item.ItemNo like '%" & Replace(MISReportFx.FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                        "           Or Item.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "       ) "
                Case 2                         ' PO No
                    strWhereForSubQry &= " And (POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "           Or POHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "           Or POHdr.pRowID like '%" & Replace(MISReportFx.FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                        "       ) "
            End Select
        End If

        ' -- Build View ----------------------------------------------------
        strView = " Select Distinct " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, "
        ' ------------------------------------------------------------------

        strView &= "  POHdr.pRowID As PO_RowID,Isnull(POHdr.BuyerPONo,'') As PO_BuyerNo,Isnull(POHdr.IIPONO,'') As PO_IIPONO," & _
                    " PDTL.pRowID As PODTL_RowID,PDTL.ItemID As PDTL_ItemID,Isnull(PDTL.OrderQty,0) As OrderQty," & _
                    " Isnull(Item.ItemDescr,'') As ItemDescr,Left(Item.ItemNo,2) + Convert(varchar,Convert(int,Substring(Item.ItemNo,3,8))) As ItemNo," & _
                    " Isnull(MRP.pRowID ,'') As MRP_ID, " & _
                    " " & _
                    " Isnull((Select Top 1 HDr.pRowID from VPOMRPRef Ref " & _
                    " Inner Join VPOItemDtl Dtl on Dtl.pRowID=Ref.VPOItemDtlID " & _
                    " Inner Join POMRPCostsheet CS on CS.pRowID=Ref.MRPCostsheetID " & _
                    " Left  Join VPOHdr HDr on HDr.pRowID=Dtl.VPOHdrID " & _
                    " Where(Ref.recEnable = 1 And CS.recEnable = 1 And Dtl.recEnable = 1 And CS.ComponentType = 1) " & _
                    " And HDr.recEnable=1 And CS.POMRPHdrID=Isnull(MRP.pRowID ,'')),'' ) As VPO_ID, " & _
                    " " & _
                    " Isnull((Select Top 1  HDr.pRowID " & _
                    " from VPOMRPRef Ref " & _
                    " Inner Join POMRPCostsheet CS on CS.pRowID=Ref.MRPCostsheetID " & _
                    " Left Join VPOHdr HDr on HDr.pRowID=Ref.VPOHdrID " & _
                    " Where(Ref.recEnable = 1 And Ref.ComponentType = 2) " & _
                    " And CS.recEnable=1 And CS.ComponentType=2 And CS.POMRPHdrID=Isnull(MRP.pRowID ,'') ),'' ) As PROD_ID, " & _
                    " " & _
                    " Isnull((Select Top 1 CHdr.pRowID " & _
                    " From VPOMRPRef Ref " & _
                    " Inner Join VPOItemDtl Dtl On Dtl.pRowID = Ref.VPOItemDtlID " & _
                    " Inner Join ChallanPODtl CPDtl On CPDtl.VPOItemDtlID = Dtl.pRowID " & _
                    " Inner Join ChallanDtl CDtl On CDtl.pRowID = CPDtl.ChallanDtlID " & _
                    " Inner Join CHallanHdr CHdr On CHdr.pRowID = CDtl.ChallanHdrID " & _
                    " Inner Join POMRPCostsheet CS On CS.pRowID = Ref.MRPCostsheetID " & _
                    " Left Join VPOHdr HDr On HDr.pRowID = Ref.VPOHdrID " & _
                    " Where Ref.recEnable = 1 And Dtl.recEnable = 1 And CPDtl.recEnable = 1 And CS.recEnable=1 And CS.POMRPHdrID=Isnull(MRP.pRowID, '')), '') " & _
                    " As Stock_ID, " & _
                    " " & _
                    " Isnull((Select Top 1 InvHdr.pRowID " & _
                    " From VPOMRPRef Ref " & _
                    " Inner Join VPOItemDtl Dtl On Dtl.pRowID = Ref.VPOItemDtlID " & _
                    " Inner Join ChallanPODtl CPDtl On CPDtl.VPOItemDtlID = Dtl.pRowID " & _
                    " Inner Join ChallanDtl CDtl On CDtl.pRowID = CPDtl.ChallanDtlID " & _
                    " Inner Join CHallanHdr CHdr On CHdr.pRowID = CDtl.ChallanHdrID " & _
                    " Inner Join VPOInvoicePODtl InvPDtl On InvPDtl.VPOItemDtlID = Dtl.pRowID " & _
                    " Inner Join InvoiceHdr InvHdr On InvHdr.pRowID = InvPDtl.InvoiceHdrID " & _
                    " Inner Join POMRPCostsheet CS On CS.pRowID = Ref.MRPCostsheetID " & _
                    " Left Join VPOHdr HDr On HDr.pRowID = Ref.VPOHdrID " & _
                    " Where Ref.recEnable = 1 And Dtl.recEnable = 1 And InvPDtl.recEnable = 1 And CS.recEnable=1 And CS.POMRPHdrID=Isnull(MRP.pRowID, '')), '')" & _
                    " As Invoice_ID " & _
                    " from POItemDtl PDTL " & _
                    " Left Join ItemMst Item on Item.pRowID=PDTL.ItemID " & _
                    " Left Join POMRPHdr MRP on Isnull(MRP.POItemDtlID,'')=Isnull(PDTL.pRowID,'') " & _
                    " Inner Join POItemHdr PHdr on PHdr.pRowID=PDTL.POItemHdrID " & _
                    " Inner Join POHdr on POHdr.pRowID=PHdr.POID " & _
                    " Left Join InvoicePODtl IDtl On IDtl.POItemHdrID = PHdr.pRowID " & _
                    " Left Join InvoiceHdr IHdr On IHdr.pRowID = IDtl.InvHdrID " & _
                    " " & strJoinON & " " & _
                    " Where 1=1 " & strWhereForSubQry & " " & strAddOnWhereForSubQry & " "

        ' ------------------------------------------------------------------

        ' =================== Build Main Queries ==================================================================
        strQuery = " Select ItmStatus.GroupID1, ItmStatus.GroupName1, ItmStatus.GroupID2, ItmStatus.GroupName2, ItmStatus.GroupID3, ItmStatus.GroupName3, " & _
                " ItmStatus.ItemNo, ItmStatus.ItemDescr, ItmStatus.OrderQty, (Case When MRP_ID = '' Then 'MRP Not Generated'" & _
                " When MRP_ID <> '' And VPO_ID = '' Then 'MRP Generated But Vendor PO Not Raised' " & _
                " When MRP_ID <> '' And VPO_ID <> '' And PROD_ID = '' Then 'Vendor PO Raised But Production Activity Not Generated' " & _
                " When MRP_ID <> '' And VPO_ID <> '' And PROD_ID <> '' And Stock_ID = '' Then 'Vendor PO Raised But Item Not Received' " & _
                " When MRP_ID <> '' And VPO_ID <> '' And PROD_ID <> '' And Stock_ID <> '' And Invoice_ID = '' Then 'Item Received But Invoice Not Generated' " & _
                " When MRP_ID <> '' And VPO_ID <> '' And PROD_ID <> '' And Stock_ID <> '' And Invoice_ID <> '' Then 'Item Delivered' " & _
                " Else 'MRP Not Generated' End " & _
                " ) As Status " & _
                " From ( " & strView & " ) ItmStatus " & _
                " Where 1=1 " & strWhereForMainQry & " "

        ' =========================================================================================================
        Return strQuery
    End Function
    Private Function GetAdditionalCriteriaForSubQry() As String
        Dim strQry As String = ""
        Dim strValue As String = ""

        ' == Advance Search Start ============================================================================

        '' --- Handling Filter Criteria ---------------------------------
        ' Customer; Buyer; Department; Customer Country
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CustomerID", arrParamString(81))
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.BuyerID", arrParamString(83))
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.DeptID", arrParamString(84))
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(85), "POHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.CustomerID And aAddr.AddrType = '01' ##WHERE##)")

        ' Vendor; Vendor Contact; Vendor Country; Vendor Zone
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.VendorID", arrParamString(82))
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MerchID", arrParamString(86))
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", arrParamString(87), "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE##)")
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.ZoneID", arrParamString(88), "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE##)")

        ' Product Category
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.chrVal1", arrParamString(89), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
            " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Product Sub-Category
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdSC.pGenRowID", arrParamString(90), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
             " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
             " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
             " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
             " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Product
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("itm.ProdID", arrParamString(91), "POItemHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = POItemHdr.pRowID ##WHERE##)")

        ' Material Type
        strValue = "PHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join vwItemMstMaterials ItmMat on ItmMat.ItemID = POItemDtl.ItemID " & _
            " Inner Join MaterialMst mm On mm.pRowID = ItmMat.MaterialID " & _
            " Where POItemDtl.POItemHdrID = PHdr.pRowID ##WHERE##) "
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("mm.ItemTypeID", arrParamString(92), strValue)

        ' Material Category
        strValue = "PHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join vwItemMstMaterials ItmMat on ItmMat.ItemID = POItemDtl.ItemID " & _
            " Inner Join MaterialMst mm On mm.pRowID = ItmMat.MaterialID " & _
            " Where POItemDtl.POItemHdrID = PHdr.pRowID ##WHERE##) "
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("mm.CategoryID", arrParamString(93), strValue)

        ' Currency
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("GenC.pGenRowID", arrParamString(94), "POHdr.CurrencyID in (Select GenC.pGenRowID From GenMst GenC " & _
                " Where GenC.pGenRowID = POHdr.CurrencyID ##WHERE##)")
        ' Production Activity
        'strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("gdPActivity.pGenRowID", Trim(arrParamString(99)))

        ' Base Material Category
        strValue = "PHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join vwItemMstMaterials ItmMat on ItmMat.ItemID = POItemDtl.ItemID " & _
            " Inner Join MaterialMst mm On mm.pRowID = ItmMat.MaterialID " & _
            " Where POItemDtl.POItemHdrID = PHdr.pRowID ##WHERE##) "
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("mm.CategoryID", arrParamString(95), strValue)

        ' Base Material
        strValue = "PHdr.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
            " Inner Join vwItemMstMaterials ItmMat on ItmMat.ItemID = POItemDtl.ItemID " & _
            " Where POItemDtl.POItemHdrID = PHdr.pRowID ##WHERE##) "
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ItmMat.MaterialID", arrParamString(96), strValue)

        'strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("VPO.VendorID", Trim(arrParamString(82)))
        'strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp(" mm.ItemTypeID  ", Trim(arrParamString(83)))
        'strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp(" mm.CategoryID  ", Trim(arrParamString(84)))

        ' -- End - Selection Criteria ----------------------------

        ' == Advance Search End ===============================================================================
        Return strQry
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

        ' ---- Set Business Target -----------------------------------------
        'intBusinessTarget = 0
        'If (strXValueIdx(0) = 1 And strXValueIdx(1) = 2) _
        '        Or (strXValueIdx(0) = 0 And strXValueIdx(1) = 1 And strXValueIdx(2) = 2) Then
        '    intBusinessTarget = 2
        'ElseIf strXValueIdx(0) = 1 Or (strXValueIdx(0) = 0 And strXValueIdx(1) = 1) _
        '            Or (strXValueIdx(0) = 0 And strXValueIdx(1) = 0 And strXValueIdx(2) = 1) Then
        '    intBusinessTarget = 1
        'Else
        '    intBusinessTarget = 0
        'End If
        ' ------------------------------------------------------------------

        ' -- Work on XValue 1 ----------------------------------------------
        colXValue = MISReportFx.GetXValueItemStatus(Val(strXValueIdx(0)), Val(strXValueIdx(1)), Val(strXValueIdx(2)), 0)
        strXCaption(0) = Trim(colXValue.Item("XValueCaption"))
        strXValue(0) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(0) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(0) = MISReportFx.GetXValueMapping(Val(strXValueIdx(0)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 2 ----------------------------------------------
        colXValue = MISReportFx.GetXValueItemStatus(Val(strXValueIdx(1)), Val(strXValueIdx(0)), Val(strXValueIdx(2)), 1)
        strXCaption(1) = Trim(colXValue.Item("XValueCaption"))
        strXValue(1) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(1) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(1) = MISReportFx.GetXValueMapping(Val(strXValueIdx(1)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 3 ----------------------------------------------
        colXValue = MISReportFx.GetXValueItemStatus(Val(strXValueIdx(2)), Val(strXValueIdx(0)), Val(strXValueIdx(1)), 2)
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

        End If
        ' --------------------------------------------------------------
        If InStr("--6--8--10--", "-" & Format(Val(MISReportFx.OpenMode), "0") & "-") < 1 Then
            strSelCriteria = "<p class='question'>" & strSelCriteria & "</p>"
        End If

        Return strSelCriteria
    End Function
#End Region
End Class
