Imports Microsoft.VisualBasic
Imports System.Web.Mail
Imports System.Web
Imports System.Web.Configuration

Public Class ItemMstAnalysis
    Private MISReportFx As MISReports
    Private ds As DataSet
    Private dtTemp, dtCol As DataTable
    Private arrParamString(), arrParamText(), arrMoreParamInfo(), strValue, strXCaption(2), strXValue(2), strXValueIDs(2), strXValueIdx(2), strXValueSelIdx(2), strRowDataString As String
    Private strJoinON, strYValueDivisor, strAddOnWhere, strSpecialSelCriteria As String
    Private strColumnCaptionForValue, strRepCurrSymbol, strValueFormat As String
    Private strPOStringText, strPOString As String
    Private intReportLevel, iIsSourceIncluded As Int16
    Private dtDate1, dtDate2 As Date
    Private bSubCatg, bProduct As Boolean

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
        Dim strQry As String

        strQry = ""
        ' ============== Fetch Data ======================================================================
        MISReportFx.ProcessMessage = "Retrieving Data.."
        ' ---- Build Query ----------------------------------------------
        strQry = GenerateItemCountAnalysisQuery()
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
        ReportGenerateItemCount(MISReportFx.OpenMode)
        ' ---------------------------------------------------------------

        ' -- Build Selection Criteria String -------------------------------
        strValue = BuildSelectionCriteriaMIS()
        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        ' ------------------------------------------------------------------

    End Sub


#Region " Format Report - Item Count "
    Private Sub ReportGenerateItemCount(ByVal intMode As Integer)
        Dim i, j, intT1Count, intT2Count, intGroup3Count As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, _
            strDrillAnchor, strAnchor, strGroupString As String
        Dim blnGroup1Printed, blnGroup2Printed As Boolean

        Dim intAllCount, intAllProdCount, intAllSubProdCount, intOpenCount, intRejectedCount, intClosedCount, intOnHoldCount, _
                intActivityCount, intPOCount As Integer
        Dim dblAllCost, dblPOValue As Double

        Dim intT2AllCount, intT2AllProdCount, intT2AllSubProdCount, intT2OpenCount, intT2RejectedCount, intT2ClosedCount, intT2OnHoldCount, _
        intT2ActivityCount, intT2POCount As Integer
        Dim dblT2AllCost, dblT2POValue As Double

        Dim intT1AllCount, intT1AllProdCount, intT1AllSubProdCount, intT1OpenCount, intT1RejectedCount, intT1ClosedCount, intT1OnHoldCount, intT1ActivityCount, intT1POCount As Integer
        Dim dblT1AllCost, dblT1POValue As Double

        Dim intGAllCount, intGAllProdCount, intGAllSubProdCount, intGOpenCount, intGRejectedCount, intGClosedCount, intGOnHoldCount, intGActivityCount, intGPOCount As Integer
        Dim dblGAllCost, dblGPOValue As Double
        '----------------------------------------------------------

        FormatReportColumn(intMode)

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='11' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------

        i = 0 : j = 0
        intGAllCount = 0 : intGAllProdCount = 0 : intGAllSubProdCount = 0 : dblGAllCost = 0 : intGOpenCount = 0 : intGRejectedCount = 0 : intGClosedCount = 0 : intGOnHoldCount = 0 : intGActivityCount = 0 : intGPOCount = 0 : dblGPOValue = 0
        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : blnGroup1Printed = False
            intT1Count = 0
            intT1AllCount = 0 : intT1AllProdCount = 0 : intT1AllSubProdCount = 0 : dblT1AllCost = 0 : intT1OpenCount = 0 : intT1RejectedCount = 0 : intT1ClosedCount = 0 : intT1OnHoldCount = 0 : intT1ActivityCount = 0 : intT1POCount = 0 : dblT1POValue = 0

            Do While i < dtTemp.Rows.Count             ' Group 2 Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit Do
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
                strGroupID3 = "" : strGroupName3 = "" : blnGroup2Printed = False
                intT2Count = 0
                intT2AllCount = 0 : intT2AllProdCount = 0 : intT2AllSubProdCount = 0 : dblT2AllCost = 0 : intT2OpenCount = 0 : intT2RejectedCount = 0 : intT2ClosedCount = 0 : intT2OnHoldCount = 0 : intT2ActivityCount = 0 : intT2POCount = 0 : dblT2POValue = 0
                intGroup3Count = dtTemp.Select("GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' ").Length

                While i < dtTemp.Rows.Count     ' Detail Loop
                    If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Or strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Then Exit While
                    strGroupID3 = dtTemp.Rows(i).Item("GroupID3")
                    strGroupName3 = Trim(dtTemp.Rows(i).Item("GroupName3"))

                    ' ---- Get Values into Variables ------------------------------------------
                    intAllCount = dtTemp.Rows(i).Item("ItemCount")
                    intAllProdCount = dtTemp.Rows(i).Item("ProdCount")
                    intAllSubProdCount = dtTemp.Rows(i).Item("ProdSubCatgCount")
                    dblAllCost = 0

                    intActivityCount = 0
                    intPOCount = 0
                    dblPOValue = 0

                    intT2AllCount += intAllCount : intT2AllProdCount += intAllProdCount : intT2AllSubProdCount += intAllSubProdCount : dblT2AllCost += dblAllCost : intT2OpenCount += intOpenCount
                    intT2RejectedCount += intRejectedCount : intT2ClosedCount += intClosedCount : intT2OnHoldCount += intOnHoldCount
                    intT2ActivityCount += intActivityCount
                    intT2POCount += intPOCount : dblT2POValue += dblPOValue

                    intT1AllCount += intAllCount : dblT1AllCost += dblAllCost : intT1OpenCount += intOpenCount
                    intT1AllProdCount += intAllProdCount
                    intT1AllSubProdCount += intAllSubProdCount
                    intT1RejectedCount += intRejectedCount : intT1ClosedCount += intClosedCount : intT1OnHoldCount += intOnHoldCount
                    intT1ActivityCount += intActivityCount
                    intT1POCount += intPOCount : dblT1POValue += dblPOValue

                    intGAllCount += intAllCount : dblGAllCost += dblAllCost : intGOpenCount += intOpenCount
                    intGAllProdCount += intAllProdCount
                    intGAllSubProdCount += intAllSubProdCount
                    intGRejectedCount += intRejectedCount : intGClosedCount += intClosedCount : intGOnHoldCount += intOnHoldCount
                    intGActivityCount += intActivityCount
                    intGPOCount += intPOCount : dblGPOValue += dblPOValue
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 1 -----------------------------------------------
                    If Trim(strGroupID1) <> "" And Not blnGroup1Printed Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' align='left' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver questions Bold'>" & Trim(strGroupName1) & "</td>")
                        If Not bSubCatg Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight BorderTopSilver questions Bold'>&nbsp;</td>")
                        If Not bProduct Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight BorderTopSilver questions Bold'>&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRightSilver BorderTopSilver questions Bold'>&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        blnGroup1Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Group Header 2 -----------------------------------------------
                    If Trim(strGroupID2) <> "" And Not blnGroup2Printed And intGroup3Count > 1 Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' valign='top' class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' align='left' valign='top' class='BorderRight " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>" & Trim(strGroupName2) & "</td>")
                        If Not bSubCatg Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;</td>")
                        If Not bProduct Then MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRight " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='right' valign='top' class='BorderRightSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions Bold'>&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                        blnGroup2Printed = True
                    End If
                    ' -------------------------------------------------------------------------

                    ' ---- Print Details ------------------------------------------------------
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2 & "|" & strXValueSelIdx(2) & "~" & strGroupID3 & "~" & strGroupName3)
                    strDrillAnchor = GetAnchorStringStyleCount(strGroupString)

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    If intGroup3Count > 1 Then
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questions'>" & strDrillAnchor & IIf(Trim(dtTemp.Rows(i).Item("GroupID3")) = "", Trim(dtTemp.Rows(i).Item("GroupName2")), Trim(dtTemp.Rows(i).Item("GroupName3"))) & "</a>&nbsp;</td>")
                    Else
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver " & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " questions'>&nbsp;&nbsp;&nbsp;</td>")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='2' width='38%' align='left' valign='top' class='" & IIf(intReportLevel < 3, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strDrillAnchor _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName2"))) _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "" Or Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", " - ") _
                            & IIf(Trim(dtTemp.Rows(i).Item("GroupID3")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName3"))) _
                            & "</a>&nbsp;</td>")
                    End If

                    If Not bSubCatg Then
                        ' All POs Received - Product Sub Category Count
                        strAnchor = GetAnchorStringStyleCount(strGroupString, "36")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRightSilver questions'>&nbsp;" & strDrillAnchor & IIf(intAllSubProdCount > 0, Format(intAllSubProdCount, "##,##0"), "") & "</a></td>")
                    End If

                    If Not bProduct Then
                        ' All POs Received - Product Count
                        strAnchor = GetAnchorStringStyleCount(strGroupString, "37")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRightSilver questions'>&nbsp;" & strDrillAnchor & IIf(intAllProdCount > 0, Format(intAllProdCount, "##,##0"), "") & "</a></td>")
                    End If

                    ' All POs Received - Count
                    strAnchor = GetAnchorStringStyleListing(strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRightSilver questions'>&nbsp;" & strAnchor & IIf(intAllCount > 0, Format(intAllCount, "##,##0"), "") & "</a></td>")

                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                    ' -------------------------------------------------------------------------

                    i += 1 : intT2Count += 1
                End While       ' Detail Loop
                ' ---- Print Group 2 Footer - Totals --------------------------------------
                If Trim(strGroupName2) <> "" And intT2Count > 1 Then
                    strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1) & "~" & strGroupID2 & "~" & strGroupName2)
                    strDrillAnchor = GetAnchorStringStyleCount(strGroupString)

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr " & IIf(intReportLevel < 3, "class='yellow'", "") & ">")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strDrillAnchor & "Sub Total</a>&nbsp;</td>")

                    If Not bSubCatg Then
                        ' All POs Received - Product Count
                        strAnchor = GetAnchorStringStyleCount(strGroupString, "36")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & strAnchor & IIf(intT2AllSubProdCount > 0, Format(intT2AllSubProdCount, "##,##0"), "") & "</a></td>")
                    End If

                    If Not bProduct Then
                        ' All POs Received - Product Sub Category Count
                        strAnchor = GetAnchorStringStyleCount(strGroupString, "37")
                        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & strAnchor & IIf(intT2AllProdCount > 0, Format(intT2AllProdCount, "##,##0"), "") & "</a></td>")
                    End If


                    ' All POs Received - Count & Cost
                    strAnchor = GetAnchorStringStyleListing(strGroupString)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & strAnchor & IIf(intT2AllCount > 0, Format(intT2AllCount, "##,##0"), "") & "</a></td>")

                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                End If
                intT1Count += 1
                ' -------------------------------------------------------------------------
            Loop       ' Group Loop
            ' ---- Print Group 1 Footer - Totals --------------------------------------
            If Trim(strGroupName1) <> "" And intT1Count > 1 Then
                strGroupString = MISReportFx.GetGroupString(strXValueSelIdx(0) & "~" & strGroupID1 & "~" & strGroupName1 & "|" & strXValueSelIdx(1))
                strDrillAnchor = GetAnchorStringStyleCount(strGroupString)

                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='yellow'>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questions'>&nbsp;&nbsp;&nbsp;</td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan = '2' width='38%' align='left' valign='top' class='BorderTop BorderRight questions Bold'>" & strDrillAnchor & "Total</a>&nbsp;</td>")

                If Not bSubCatg Then
                    ' All POs Received - Product Count
                    strAnchor = GetAnchorStringStyleCount(strGroupString, "36")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & strAnchor & IIf(intT1AllSubProdCount > 0, Format(intT1AllSubProdCount, "##,##0"), "") & "</a></td>")
                End If

                If Not bProduct Then
                    ' All POs Received - Product Sub Category Count
                    strAnchor = GetAnchorStringStyleCount(strGroupString, "37")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & strAnchor & IIf(intT1AllProdCount > 0, Format(intT1AllProdCount, "##,##0"), "") & "</a></td>")

                End If

                ' All POs Received - Count & Cost
                strAnchor = GetAnchorStringStyleListing(strGroupString)
                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTop BorderRight questions Bold'>&nbsp;" & strAnchor & IIf(intT1AllCount > 0, Format(intT1AllCount, "##,##0"), "") & "</a></td>")

                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            End If
            ' -------------------------------------------------------------------------
        End While       ' Group Loop

        ' ---- Print Summary - Grand Totals ---------------------------------------
        strDrillAnchor = GetAnchorStringStyleCount("")

        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' width='40%' align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & strDrillAnchor & "Grand Total</a>&nbsp;</td>")

        If Not bSubCatg Then
            ' All POs Received - Product Count 
            strAnchor = GetAnchorStringStyleCount("", "36")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>&nbsp;" & strAnchor & IIf(intGAllSubProdCount > 0, Format(intGAllSubProdCount, "##,##0"), "") & "</a></td>")
        End If

        If Not bProduct Then
            ' All POs Received - Product Sub Category Count 
            strAnchor = GetAnchorStringStyleCount("", "37")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>&nbsp;" & strAnchor & IIf(intGAllProdCount > 0, Format(intGAllProdCount, "##,##0"), "") & "</a></td>")
        End If

        ' All POs Received - Count 
        strAnchor = GetAnchorStringStyleListing("")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>&nbsp;" & strAnchor & IIf(intGAllCount > 0, Format(intGAllCount, "##,##0"), "") & "</a></td>")
        'MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='BorderTopSilver BorderBottomSilver BorderRightSilver questions Bold'>&nbsp;" & strAnchor & IIf(intGRejectedCount > 0, Format(intGRejectedCount, "##,##0"), "") & "</a></td>")

        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        ' -------------------------------------------------------------------------
        MISReportFx.PutValue(MISReportFx.OpenMode, "</table><br /><br /><br />")

    End Sub
    Public Sub FormatReportColumn(ByVal intMode As Integer)
        Dim strColumnHeading, strActivityName As String

        ' ------- Load Variables -----------------------
        strActivityName = MISReportFx.FrontObject.RetrieveInfo("GenMst", "pGenRowID='" & Trim(arrParamString(25)) & "'", "MainDescr")
        If Trim(strActivityName) = "" Then strActivityName = "&nbsp;"

        strColumnHeading = ""
        If Trim(strXCaption(0)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(2))

        MISReportFx.PutValue(intMode, "<table cellspacing= '0' cellpadding='2' border='0' width='100%'>")
        ' Row 1
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
        MISReportFx.PutValue(intMode, "<td colspan = '3' width='40%' align=center valign=middle class='silver BorderLeftSilver BorderTopSilver BorderRightSilver questions Bold'>" & strColumnHeading & "</td>")

        If Not bSubCatg Then MISReportFx.PutValue(intMode, "<td width = '10%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Sub Category Count</td>")
        If Not bProduct Then MISReportFx.PutValue(intMode, "<td width = '10%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>Product Count</td>")

        MISReportFx.PutValue(intMode, "<td width = '10%' align=center valign=middle class='silver BorderTopSilver BorderRightSilver questions Bold'>" + GetTotalColumnName() + "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")

    End Sub
    Private Function GetTotalColumnName() As String
        Select Case Val(arrParamString(25))

            Case 1
                Return "Total Approved"
            Case 2     ' 2 - Not Approved
                Return "Total Not Approved"
            Case 3
                Return "Total Discontinued"
            Case 4
                Return "Total Recontinued"
            Case 11
                Return "Total Sample Request Recieved"
            Case 12
                Return "Total Sample Request In Progress"
            Case 13
                Return "Total Sample Request Rejected"
            Case 21
                Return "Total PO Recieved"
            Case 22
                Return "Total PO In progress"
            Case 41
                Return "Total Shipped"
            Case Else       ' ALL
                Return "Item Count"
        End Select


    End Function
    Private Function GetAnchorStringStyleCount(ByVal ReplaceStringValue As String, Optional ByVal NextLevelID As String = "") As String
        Dim strAnchorString, strDrillParamInfo, strDrillParamText, strDrillFullText As String

        If MISReportFx.OpenMode > 5 Then Return ""

        ' ---- Initialize Values for Drill ----------------------------------------
        strDrillParamInfo = "" : strDrillParamText = "" : strDrillFullText = ""
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        If Trim(NextLevelID) = "" Then NextLevelID = "$$NEXTLEVEL$$"
        If Val(strXValueIdx(0)) < 1 And Val(strXValueIdx(1)) < 1 Then
            ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") _
                & "33~" & strXValueIdx(2) & "|34~" & Trim(NextLevelID)
        ElseIf Val(strXValueIdx(0)) < 1 Then
            ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") _
                & "33~" & strXValueIdx(1) & "|34~" & strXValueIdx(2) & "|35~" & Trim(NextLevelID)
        Else
            Return ""
        End If
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & "0" & Chr(34) & ", " _
             & Chr(34) & "MISItemMst" & Chr(34) & ", " _
             & Chr(34) & MISReportFx.OptionID & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamInfo, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillFullText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strRowDataString, "#", "%23"), "&", "%26") & Chr(34) & ")'>"
        ' -------------------------------------------------------------------------

        Return strAnchorString
    End Function
    Private Function GetAnchorStringStyleListing(ByVal ReplaceStringValue As String) As String
        Dim strAnchorString, strDrillParamInfo, strDrillParamText, strDrillFullText As String

        If MISReportFx.OpenMode > 5 Then Return ""

        ' ---- Initialize Values for Drill ----------------------------------------
        strDrillParamInfo = "" : strDrillParamText = "" : strDrillFullText = ""
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        strAnchorString = "<a class='questions' href='javascript:CallForm(" & Chr(34) & "REP" & Chr(34) & ", " _
             & Chr(34) & "011" & Chr(34) & ", " _
             & Chr(34) & "401037000" & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamInfo, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillFullText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & " 0, 1)'>"
        ' -------------------------------------------------------------------------
        '' ParamInfo=011&OptionID=401037000&CommunityID=&setDefValue=011||27/8/2011|27/8/2011|||||||||||||||||||||0|0|0|0|0|0||||||||||||||||||||||||||||||||1||||||||||||||||||||||DEL0002055||||&SetText=||Dinning Set||||&FullSetText=Period: All - 27/8/2011 - 27/8/2011; Status: All; Image: All; Comments: All; Usage: All; Color Code: All; Product: Dinning Set&SearchID=&SearchText=&MoreCriteria=&SkipSelSetting=&DONOTLoadSelSetting=0&URepName=Advance Search - Style Library
        Return strAnchorString
    End Function
#End Region

#Region " Build Query "
    Public Function GenerateItemCountAnalysisQuery() As String
        Dim strQuery, strView, strDateField As String
        Dim strValue As String
        Dim i As Integer

        strDateField = "" 'strGroup4Caption = ""
        ' -- Date Field ----------------------------------------------------
        'Select Case Val(arrParamString(36))
        '    Case 1          ' Order Booking - Receipt Period
        '        strDateField = "ISNULL(POHdr.BuyerPODt, ISNULL(POHdr.ReciptDate, POHdr.recAddDt))"
        '        strGroup4Caption = "Order Booking"
        '    Case 6          ' SKU wise
        '        strGroup4Caption = Trim(MISReportFx.CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~32"))
        '    Case 11         ' Original Delivery Date
        '        strDateField = "POItemHdr.ConfirmDelDt"
        '        strGroup4Caption = "Delivery Target"
        '    Case 12         ' Latest Delivery Date
        '        strDateField = "ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)"
        '        strGroup4Caption = "Latest Delivery"
        '    Case 31         ' Ship Date
        '        strDateField = "POItemHdr.ShipDt"
        '        strGroup4Caption = "Ship"
        'End Select
        ' -----------------------------------------------------------------

        ' -- Currency Conversion -------------------------------------------
        'strJoinON &= " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'') " & _
        '    " 	And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
        '    " 			Where gdCurr1.GenRowID = gdCurr.GenRowID " & _
        '    "               And " & IIf(Val(arrParamString(30)) = 2, "gdCurr.ConvINR", "gdCurr.ConvUS") & " > 0 " & _
        '    "               And gdCurr1.ConvDate <= " & IIf(Trim(strDateField) <> "", strDateField, "ISNULL(POItemHdr.ShipDt,ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt))") & " " & _
        '    "           Order by ConvDate Desc) "
        ' ------------------------------------------------------------------

        ' -- Build Query ---------------------------------------------------
        strView = " Select DISTINCT bq.CatgID, bq.CatgDescr, bq.SubCatgID, bq.SubCatgDescr, bq.ProdID, bq.ProdDescr, bq.ItemID "
        If iIsSourceIncluded = 1 Or iIsSourceIncluded = 3 Then strView &= ", bq.CustomerID, bq.CustomerName "
        If iIsSourceIncluded = 2 Or iIsSourceIncluded = 3 Then strView &= ", bq.VendorID, bq.VendorName "
        strView &= " From " & IIf(iIsSourceIncluded > 0, "vuwItemMstEx", "vuwItemMst") & " bq " & _
            " " & strJoinON & " " & _
            " Where 1=1 " & strAddOnWhere & " "
        strView = strView.Replace("rl.", "bq.")
        ' ------------------------------------------------------------------

        ' -- Group by --------------------------------------------
        strQuery = " Select " & IIf(Trim(strXValueIDs(0)) = "", "''", Trim(strXValueIDs(0))) & " As GroupID1, " & _
            " " & IIf(Trim(strXValue(0)) = "", "''", Trim(strXValue(0))) & " As GroupName1, " & _
            " " & IIf(Trim(strXValueIDs(1)) = "", "''", Trim(strXValueIDs(1))) & " As GroupID2, " & _
            " " & IIf(Trim(strXValue(1)) = "", "''", Trim(strXValue(1))) & " As GroupName2, " & _
            " " & IIf(Trim(strXValueIDs(2)) = "", "''", Trim(strXValueIDs(2))) & " As GroupID3, " & _
            " " & IIf(Trim(strXValue(2)) = "", "''", Trim(strXValue(2))) & " As GroupName3, " & _
            " Count(*) As itemCount, Count(DISTINCT ProdID) As ProdCount, Count(DISTINCT SubCatgID) As ProdSubCatgCount   " & _
            " From (" & strView & ") rl "
        strValue = ""
        For i = 0 To 2
            If Trim(strXValueIDs(i)) <> "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & Trim(strXValueIDs(i))
            If Trim(strXValue(i)) <> "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & Trim(strXValue(i))
        Next
        If Trim(strValue) <> "" Then strQuery &= " Group by " & strValue & " "
        strQuery &= "  Order by GroupName1, GroupName2, GroupName3 "
        ' ------------------------------------------------------------------

        ' =================== Build Column Queries ================================================================

        ' =========================================================================================================

        Return strQuery
    End Function
    Private Function GetAdditionalCriteria() As String
        Dim strQry As String

        strQry = ""
        ' -- Period ------------------------------------
        Select Case Val(arrParamString(24))
            Case 1, 2     ' 1 - Date of Creation; 2 - Date of Modification; 0 - All
                strValue = IIf(Val(arrParamString(24)) = 1, "recAddDt", "recDt")
                '' strQry &= " Inner join ItemMst itm on itm.pRowID = rl.ItemID "
                strQry &= " And Itm." & strValue & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    " And DateAdd(d, -1, Itm." & strValue & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "
            Case 3, 4     ' 3 - Date of Discontinued; 2 - Date of Recontinued; 0 - All
                '' strQry &= " Inner join ItemMst itm on itm.pRowID = rl.ItemID "
                strQry &= " And Itm.StatusDate >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    " And DateAdd(d, -1, Itm.StatusDate) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " " & _
                    " And Itm.StatusDate is not null And " & IIf(Val(arrParamString(24)) = 3, "Itm.recEnable=0", "Itm.recEnable=1") & ""
            Case 12         ' 12 - Date Sample Request Recieved
                strQry &= " And rl.ItemId in (Select sr.ItemID From SampleRqstHdr sr " & _
                    "                           Where sr.ItemID = Itm.pRowID " & _
                    "                               And ISNULL(sr.RqstDt,sr.RecvdDt) >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    "                               And DateAdd(d, -1, ISNULL(sr.RqstDt,sr.RecvdDt)) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " " & _
                    "                           ) "
                'Case 22, 42         ' 22 - Date PO Recieved; 42 - Shipped / Target
                '    strValue = IIf(Val(arrParamString(24)) = 42, "ISNULL(POItemHdr.ShipDt,ISNULL(POIH.ExtendedDt,POIH.ConfirmDelDt))", "ISNULL(POHdr.BuyerPODt,POHdr.ReciptDate)")
                '    strQry &= " And rl.ItemId in (Select POItemDtl.ItemID From POItemDtl " & _
                '        "                           Inner join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                '        "                           Inner join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                '        "                           Where POItemDtl.ItemID = Itm.pRowID " & _
                '        "                               And " & strValue & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                '        "                               And DateAdd(d, -1, " & strValue & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " " & _
                '        "                           ) "
            Case 22, 42         ' 22 - Date PO Recieved; 42 - Shipped / Target
                strValue = IIf(Val(arrParamString(24)) = 42, "ISNULL(POItemHdr.ShipDt,ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt))", "ISNULL(POHdr.BuyerPODt,POHdr.ReciptDate)")
                strQry &= " And rl.ItemId in (Select POItemDtl.ItemID From POItemDtl " & _
                    "                           Inner join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                    "                           Inner join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                    "                           Where POItemDtl.ItemID = Itm.pRowID " & _
                    "                               And " & strValue & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    "                               And DateAdd(d, -1, " & strValue & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " " & _
                    "                           ) "
            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Period ------------------------------
        ' -- Status ------------------------------------
        Select Case Val(arrParamString(25))

            Case 1     ' 1 - Approved
                strQry &= " And Itm.Status = '3' "

            Case 2     ' 2 - Not Approved
                strQry &= " And Itm.Status <> '3' "
            Case 3     ' 3 - Discontinued
                strQry &= " And Itm.recEnable <> 1  and Itm.StatusDate is not null "
            Case 4     ' 2 - Recontinued
                strQry &= " And Itm.recEnable <> 0 and Itm.StatusDate is not null "

            Case 11, 12, 15     ' Sample Request => 11 - Recieved; 12 - In Progress; 15 - Rejected
                If Val(arrParamString(25)) = 15 Then            ' 15 - Rejected
                    strValue = " And Convert(int,sr.Status) in (50,65) "
                ElseIf Val(arrParamString(25)) = 12 Then        ' 12 - In Progress
                    strValue = " And Convert(int,sr.Status) = 20 "
                Else : strValue = ""                            ' 11 - Recieved
                End If
                strQry &= " And Itm.pRowID in (Select sr.ItemID From SampleRqstHdr sr Where sr.ItemID = Itm.pRowID " & strValue & " ) "

            Case 21, 22, 41     ' PO => 21 - Recieved; 22 - In Progress; 41 - Shipped
                If Val(arrParamString(25)) = 41 Then            ' 41 - Shipped
                    strValue = " And POItemHdr.ShipDt is not null "
                ElseIf Val(arrParamString(25)) = 22 Then        ' 22 - In Progress
                    strValue = " And Convert(int,POHdr.Status) in (0,20) And Convert(int,POItemHdr.Status) in (0,20) "
                Else : strValue = ""                            ' 21 - Recieved
                End If

                strQry &= " And Itm.pRowID in (Select POItemDtl.ItemID From POItemDtl " & _
                    "                           Inner join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                    "                           Inner join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                    "                           Where POItemDtl.ItemID = Itm.pRowID " & strValue & " ) "

            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Status ------------------------------

        '------Item Show-------------------
        Select Case Val(arrParamString(30))
            Case 0
                strQry &= " And Itm.ItemShow = '0' "
            Case 1
                strQry &= " And Itm.ItemShow = '1' "
            Case 2
                strQry &= " And Itm.ItemShow = '2' "
            Case Else
                ' DO Nothing
        End Select

        '------End Item Show-------------------

        '------Artworkavlble------------------
        If Val(arrParamString(62)) > 0 Then
            strQry &= " And isnull(Itm.Artworkavlble,'') <>'' "
        End If

        '------Artworkavlble------------------


        '------Sampleavlble------------------
        If Val(arrParamString(63)) > 0 Then
            strQry &= " And isnull(Itm.Sampleavlble,'') <>'' "
        End If

        '------Sampleavlble-------------------


        ' -- Selection Criteria --------------------------------------------
        ' Customer

        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("rl1.CustomerID", arrParamString(81), "rl.ItemID in (Select rl1.ItemID From vuwItemMstEx rl1 " & _
            "                           Where rl1.ItemID = rl.ItemID ##WHERE##)")

        ' Vendor
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("rl1.VendorID", arrParamString(82), "rl.ItemID in (Select rl1.ItemID From vuwItemMstEx rl1 " & _
            "                           Where rl1.ItemID = rl.ItemID ##WHERE##)")
        '' Product Category
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("rl.CatgID", arrParamString(83))
        
        '' Product Sub - Category
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("rl.SubCatgID", arrParamString(84))

        '' Product
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("rl.ProdID", arrParamString(85))

        ''Item Collection
        strQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("col.CollectionID", arrParamString(86), "rl.ItemID in (Select ItemID From ItemCollection col inner join ItemMst Itm on Itm.pRowID=col.ItemID where 1=1 ##WHERE##)")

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

        ' -- Work on XValue 1 ----------------------------------------------
        colXValue = MISReportFx.GetXValueItemMaster(Val(strXValueIdx(0)), Val(strXValueIdx(1)), Val(strXValueIdx(2)), 0)
        strXCaption(0) = Trim(colXValue.Item("XValueCaption"))
        strXValue(0) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(0) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(0) = MISReportFx.GetXValueMapping(Val(strXValueIdx(0)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 2 ----------------------------------------------
        colXValue = MISReportFx.GetXValueItemMaster(Val(strXValueIdx(1)), Val(strXValueIdx(0)), Val(strXValueIdx(2)), 1)
        strXCaption(1) = Trim(colXValue.Item("XValueCaption"))
        strXValue(1) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(1) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(1) = MISReportFx.GetXValueMapping(Val(strXValueIdx(1)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 3 ----------------------------------------------
        colXValue = MISReportFx.GetXValueItemMaster(Val(strXValueIdx(2)), Val(strXValueIdx(0)), Val(strXValueIdx(1)), 2)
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

        ' -- Make Row Data String ------------------------------------------
        bProduct = Val(strXValueIdx(0)) = 37 Or Val(strXValueIdx(1)) = 37 Or Val(strXValueIdx(2)) = 37
        bSubCatg = bProduct Or Val(strXValueIdx(0)) = 36 Or Val(strXValueIdx(1)) = 36 Or Val(strXValueIdx(2)) = 36
        ' ------------------------------------------------------------------

        ' -- Make Row Data String ------------------------------------------
        iIsSourceIncluded = 0
        If Val(strXValueIdx(0)) = 1 Or Val(strXValueIdx(1)) = 1 Or Val(strXValueIdx(2)) = 1 Then iIsSourceIncluded += 1
        If Val(strXValueIdx(0)) = 11 Or Val(strXValueIdx(1)) = 11 Or Val(strXValueIdx(2)) = 11 Then iIsSourceIncluded += 2
        ' ------------------------------------------------------------------

        Return strSRJoinON + " Inner join ItemMst itm on itm.pRowId = rl.ItemID "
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
        End If
        strSelCriteria = "<p class='question'>" & strSelCriteria & "</p>"

        Return strSelCriteria
    End Function
#End Region
End Class
