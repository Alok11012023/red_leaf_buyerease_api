Imports Microsoft.VisualBasic
Imports System.Web.mail
Imports System.Web
Imports System.Web.Configuration

Public Class POProductionPlanning
    Private MISReportFx As MISReports
    Private ds As DataSet
    Private dtTemp, dtHdrCol, dtVendorAvailable As DataTable
    Private arrParamString(), arrParamText(), arrMoreParamInfo() As String
    Private intReportLevel, intTotalColumn As Integer
    Private dtDate1, dtDate2 As Date
    Private blnShowCommercialInfo, IsPOApprovalEnabled As Boolean

    Public Sub New(ByVal objMISRep As MISReports)
        MISReportFx = objMISRep
        blnShowCommercialInfo = MISReportFx.CommonFxn.GetOption("301015011") Or Not MISReportFx.CommonFxn.GetOption("301015044")
        IsPOApprovalEnabled = Val(MISReportFx.CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0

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
        ' ---- Determine Report Level --------------------------------------
        intReportLevel = Val(arrParamString(24))
        ' ------------------------------------------------------------------

        ' ---- Dates -------------------------------------------------------
        dtDate1 = MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(2), MISReportFx.DateFormat)
        dtDate2 = MISReportFx.CommonFxn.DateCheck.GetStringToDate(arrParamString(3), MISReportFx.DateFormat)
        ' ------------------------------------------------------------------

        ' =========================================================================================================
    End Sub

    Public Sub GenerateMISReport()
        Dim strQry, strValue As String
        strQry = ""
        ' ============== Fetch Data ======================================================================
        MISReportFx.ProcessMessage = "Retrieving Data.."
        ' ---- Build Query ----------------------------------------------
        strQry = GenerateProductionPlanningQuery()
        ' ---------------------------------------------------------------

        ' -- Execute Query ----------------------------------------------
        Try
            ds = MISReportFx.CommonFxn.GetData(strQry)
            dtTemp = ds.Tables(0)
            dtVendorAvailable = ds.Tables(1)
            dtHdrCol = ds.Tables(2)
        Catch ex As Exception
            MISReportFx.Status = MISReports.enumStatus.ErrorInProcessing
            MISReportFx.ProcessMessage = ex.Message
            Exit Sub
        End Try

        If dtTemp.Rows.Count < 1 Then
            'Common Funtion Define in MISReports.vb------------------------------------By Deepak 27Nov 2014
            'If InStr("--6--8--", Val(MISReportFx.OpenMode)) < 1 Then
            '    MISReportFx.PutValue(MISReportFx.OpenMode, "No Records Found")
            'End If
            'Common Funtion Define in MISReports.vb------------------------------------By Deepak 27Nov 2014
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
        GenerateProductionPlanningReport(MISReportFx.OpenMode)
        ' ---------------------------------------------------------------

        ' -- Build Selection Criteria String -------------------------------
        strValue = BuildSelectionCriteriaMIS()
        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        ' ------------------------------------------------------------------

    End Sub

#Region " Format Report - PO Production Planning"
    Private Sub GenerateProductionPlanningReport(ByVal intMode As Integer)
        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 Then Exit Sub
        ' -------------------------------------------------------------------------

        FormatReportColumn(intMode)

        Dim iLoop, iCol As Integer
        Dim sVendorID, sVendorName, sDate, strAnchor, strClass As String
        Dim dtVendor As DataTable
        Dim dblGAvailable(), dblGAllocated(), dblVAvailable() As Double
        Dim dblAvailable, dblAllocated, dblVal As Double

        ReDim dblGAvailable(dtHdrCol.Rows.Count) : ReDim dblGAllocated(dtHdrCol.Rows.Count)

        dtVendor = dtTemp.DefaultView.ToTable(True, "VendorID", "VendorName")
        While iLoop < dtVendor.Rows.Count             ' Group 1 Loop
            sVendorID = Trim(dtVendor.Rows(iLoop).Item("VendorID"))
            sVendorName = Trim(dtVendor.Rows(iLoop).Item("VendorName"))
            ReDim dblVAvailable(dtHdrCol.Rows.Count)

            '' Print Vendor Name
            MISReportFx.PutValue(intMode, "<tr>")
            If intReportLevel > 1 Then
                strClass = "questext2 Bold yellow"
                strAnchor = GetAnchorString("", 2, True, Trim(sVendorID))
            Else
                strClass = "questext2"
                strAnchor = GetAnchorString("82~" & Trim(sVendorID), 0, False)
            End If
            MISReportFx.PutValue(intMode, "<td width='40%' colspan='3' align='left' valign='top' class='" & strClass & " BorderLeftSilver BorderRight " & IIf(intReportLevel > 1, "BorderTopSilver", "BorderTop") & "'>" & strAnchor & Trim(sVendorName) & "</a>&nbsp;</td>")

            For iCol = 0 To dtHdrCol.Rows.Count - 1
                sDate = MISReportFx.CommonFxn.DateCheck.DateToString(dtHdrCol.Rows(iCol).Item("Dates"))
                dblAvailable = GetAvailableQty(Trim(sVendorID), sDate)
                dblVAvailable(iCol) = dblAvailable : dblGAvailable(iCol) = Val(dblGAvailable(iCol)) + dblAvailable

                strClass = "questext2"
                If intReportLevel > 1 Then strClass &= " Bold yellow"
                If Trim(dtHdrCol.Rows(iCol).Item("DateDescr")) <> "" Then strClass &= " lightsilver"
                strClass &= " " & IIf(intReportLevel > 1, "BorderTopSilver", "BorderTop")
                strClass &= " " & IIf(intReportLevel > 1 And iCol = dtHdrCol.Rows.Count - 1, "BorderRightSilver", "BorderRight")

                ' Available
                strAnchor = GetAnchorString("", 2, True, Trim(sVendorID))
                MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='" & strClass & "'>" & IIf(dblAvailable = 0, "&nbsp;", strAnchor & Format(dblAvailable, "##,##0;(##,###)") & "</a>") & "</td>")

                If intReportLevel < 2 Then
                    dblAllocated = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(AllocatedQty)", "VendorID = '" & Trim(sVendorID) & "' AND Dates = '" & Trim(sDate) & "' ")
                    dblGAllocated(iCol) = Val(dblGAllocated(iCol)) + dblAllocated
                    dblVal = dblAvailable - dblAllocated

                    ' Allocated
                    strClass = "questext2 BorderRight BorderTop"
                    If Trim(dtHdrCol.Rows(iCol).Item("DateDescr")) <> "" Then strClass &= " lightsilver"
                    MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='" & strClass & " BorderRight'>" & IIf(dblAllocated = 0, "&nbsp;", Format(dblAllocated, "##,##0;(##,###)")) & "</td>")

                    ' Un-Allocated
                    strClass = "questext2 BorderRight BorderTop"
                    If Trim(dtHdrCol.Rows(iCol).Item("DateDescr")) <> "" Then strClass &= " lightsilver"
                    strClass &= " " & IIf(iCol = dtHdrCol.Rows.Count - 1, "BorderRightSilver", "BorderRight")
                    MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='" & strClass & "' " & IIf(dblVal < 0, "style='color: #ef5518;'", "") & ">" & IIf(dblVal = 0, "&nbsp;", Format(dblVal, "##,##0;(##,###)")) & "</td>")
                End If
            Next
            MISReportFx.PutValue(intMode, "<tr>")

            If intReportLevel > 1 Then GenerateProductionPlanningDetailReport(intMode, sVendorID, dblVAvailable)
            iLoop += 1
        End While

        ' ---- Print Summary - Grand Totals ---------------------------------------
        If intReportLevel < 2 Then
            MISReportFx.PutValue(intMode, "<tr class='silver'>")
            strAnchor = GetAnchorString("", 0, False)
            MISReportFx.PutValue(intMode, "<td nowrap colspan='3' width='40%' align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questext2 Bold'>" & strAnchor & "Total</a>&nbsp;</td>")
            For iCol = 0 To dtHdrCol.Rows.Count - 1
                strClass = "questext2 Bold " '' & IIf(Trim(dtHdrCol.Rows(iCol).Item("DateDescr")) <> "", "lightsilver ", "")
                strClass &= " BorderTopSilver BorderBottomSilver "

                ' Total
                MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='" & strClass & " BorderRightWhite'>" & IIf(Val(dblGAvailable(iCol)) = 0, "&nbsp;", Format(Val(dblGAvailable(iCol)), "##,##0;(##,###)")) & "</td>")

                ' Allocated
                MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='" & strClass & " BorderRightWhite'>" & IIf(Val(dblGAllocated(iCol)) = 0, "&nbsp;", Format(Val(dblGAllocated(iCol)), "##,##0;(##,###)")) & "</td>")

                ' Un-Allocated
                dblVal = Val(dblGAvailable(iCol)) - Val(dblGAllocated(iCol))
                MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='" & strClass & " " & IIf(iCol < dtHdrCol.Rows.Count - 1, "BorderRightWhite", "BorderRightSilver") & "' " & IIf(dblVal < 0, "style='color: #ef5518;'", "") & ">" & IIf(dblVal = 0, "&nbsp;", Format(dblVal, "##,##0;(##,###)")) & "</td>")
            Next
            MISReportFx.PutValue(intMode, "</tr>")
        Else
            MISReportFx.PutValue(intMode, "<tr><td colspan='" & intTotalColumn & "' width='100%' align='left' valign='top' class='BorderTopSilver'>&nbsp;</td></tr>")
        End If
        ' -------------------------------------------------------------------------
        MISReportFx.PutValue(intMode, "</table><br /><br /><br />")
    End Sub

    Private Sub GenerateProductionPlanningDetailReport(ByVal intMode As Integer, ByVal sVendorID As String, ByRef dblVendorAvailable() As Double)
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strValue, sDate, strAnchor, strClass As String
        Dim i, j, intGroup2Count As Integer
        Dim dblAllocatedCount As Double
        Dim blnGroup1Printed As Boolean

        i = 0
        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            strGroupID2 = "" : strGroupName2 = "" : blnGroup1Printed = False
            intGroup2Count = dtTemp.DefaultView.ToTable(True, "VendorID", "GroupID1", "GroupID2").Select("VendorID = '" & sVendorID & "' And GroupID1 = '" & strGroupID1 & "' ").Length

            Do While i < dtTemp.Rows.Count AndAlso Trim(strGroupID1) = Trim(dtTemp.Rows(i).Item("GroupID1"))             ' Group 2 Loop
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
                strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))

                ' ---- Print Group Header 1 -----------------------------------------------
                If Trim(strGroupID1) <> "" AndAlso Not blnGroup1Printed AndAlso intGroup2Count > 1 Then
                    MISReportFx.PutValue(intMode, "<tr>")
                    MISReportFx.PutValue(intMode, "<td align='left' valign='top' class='BorderLeftSilver BorderTop questext2 Bold'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(intMode, "<td colspan='2' align='left' valign='top' class='BorderRight BorderTop questext2 Bold'>" & Trim(strGroupName1) & "</td>")
                    For j = 0 To dtHdrCol.Rows.Count - 1
                        MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='" & IIf(j = dtHdrCol.Rows.Count - 1, "BorderRightSilver", "BorderRight") & " BorderTop questext2 Bold'>&nbsp;</td>")
                    Next
                    MISReportFx.PutValue(intMode, "</tr>")
                    blnGroup1Printed = True
                End If
                ' -------------------------------------------------------------------------

                ' ---- Print Details ------------------------------------------------------
                strAnchor = ""
                If intReportLevel = 2 Then strAnchor = "26~" & strGroupID2
                strAnchor = GetAnchorString(strAnchor, 1, intReportLevel > 2, Trim(dtTemp.Rows(i).Item("POItemDtlID")))
                MISReportFx.PutValue(intMode, "<tr>")
                If intGroup2Count > 1 Then
                    MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(intMode, "<td width='36%' align='left' valign='top' class='BorderTop BorderRight questext2'>" & strAnchor & IIf(Trim(dtTemp.Rows(i).Item("GroupID2")) = "" AndAlso Trim(dtTemp.Rows(i).Item("GroupName1")) <> "", Trim(dtTemp.Rows(i).Item("GroupName1")), Trim(dtTemp.Rows(i).Item("GroupName2"))) & "&nbsp;</a></td>")
                Else
                    MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
                    MISReportFx.PutValue(intMode, "<td colspan='2' width='38%' align='left' valign='top' class='BorderRight BorderTop questext2 " & IIf(intReportLevel > 2, "Bold", "") & "'>" & strAnchor _
                        & IIf(Trim(dtTemp.Rows(i).Item("GroupName1")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName1"))) _
                        & IIf(Trim(dtTemp.Rows(i).Item("GroupName1")) = "" OrElse Trim(dtTemp.Rows(i).Item("GroupName2")) = "", "", " - ") _
                        & IIf(Trim(dtTemp.Rows(i).Item("GroupName2")) = "", "", Trim(dtTemp.Rows(i).Item("GroupName2"))) _
                        & "&nbsp;</a></td>")
                End If

                For j = 0 To dtHdrCol.Rows.Count - 1
                    sDate = MISReportFx.CommonFxn.DateCheck.DateToString(dtHdrCol.Rows(j).Item("Dates"))

                    strValue = " GroupID1 = '" & strGroupID1 & "' And GroupID2 = '" & strGroupID2 & "' And VendorID = '" & sVendorID & "' AND Dates = '" & Trim(sDate) & "' "
                    dblAllocatedCount = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "SUM(AllocatedQty)", strValue)
                    dblVendorAvailable(j) = Val(dblVendorAvailable(j)) - dblAllocatedCount

                    strClass = "questext2 BorderTop " & IIf(Trim(dtHdrCol.Rows(j).Item("DateDescr")) <> "", "lightsilver ", "")
                    strClass &= IIf(j = dtHdrCol.Rows.Count - 1, "BorderRightSilver", "BorderRight") & "  "

                    ' Allocated
                    strAnchor = ""
                    If intReportLevel > 2 AndAlso Trim(dtTemp.Rows(i).Item("POItemDtlID")) <> "" Then strAnchor = GetAnchorString("", 1, True, Trim(dtTemp.Rows(i).Item("POItemDtlID")))
                    MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='" & strClass & "'>" & IIf(dblAllocatedCount = 0, "&nbsp;", strAnchor & Format(dblAllocatedCount, "##,##0;(##,###)")) & "</a></td>")

                Next
                MISReportFx.PutValue(intMode, "</tr>")
                ' -------------------------------------------------------------------------

                ' ---- Skip Records -------------------------------------------------------
                Do While i < dtTemp.Rows.Count AndAlso Trim(strGroupID1) = Trim(dtTemp.Rows(i).Item("GroupID1")) AndAlso Trim(strGroupID2) = Trim(dtTemp.Rows(i).Item("GroupID2"))
                    i += 1
                Loop
                ' -------------------------------------------------------------------------
            Loop    ' Detail Loop
            ' -------------------------------------------------------------------------
        End While   ' Group Loop

        ' ---- Show Un-Allocated --------------------------------------------------
        MISReportFx.PutValue(intMode, "<tr class=''>")
        MISReportFx.PutValue(intMode, "<td width='2%' nowrap class='BorderLeftSilver BorderTop questext2'>&nbsp;&nbsp;&nbsp;</td>")
        If intReportLevel < 3 Then
            strAnchor = GetAnchorString("", 1, False)
        Else : strAnchor = ""
        End If
        MISReportFx.PutValue(intMode, "<td colspan='2' width='38%' align='left' valign='top' class='BorderRight BorderTop questext2 Bold'>" & strAnchor & " Balance&nbsp;</a></td>")

        For iCol = 0 To dtHdrCol.Rows.Count - 1
            strClass = "questext2 Bold BorderTop " & IIf(Trim(dtHdrCol.Rows(iCol).Item("DateDescr")) <> "", "lightsilver ", "")
            strClass &= IIf(iCol = dtHdrCol.Rows.Count - 1, "BorderRightSilver", "BorderRight") & "  "

            ' Un-Allocated
            MISReportFx.PutValue(intMode, "<td nowrap align='right' valign='top' class='" & strClass & "' " & IIf(Val(dblVendorAvailable(iCol)) < 0, "style='color: #ef5518;'", "") & ">" & IIf(Val(dblVendorAvailable(iCol)) = 0, "&nbsp;", Format(Val(dblVendorAvailable(iCol)), "##,##0;(##,###)")) & "</td>")
        Next
        MISReportFx.PutValue(intMode, "</tr>")
        ' -------------------------------------------------------------------------
    End Sub

    Private Function GetAvailableQty(ByVal sVendorID As String, ByVal sAsOnDt As String) As Double
        Dim dr0() As DataRow
        If Trim(sVendorID) = "" OrElse Trim(sAsOnDt) = "" Then Return 0
        dr0 = dtVendorAvailable.Select("VendorID = '" & Trim(sVendorID) & "' AND Dates <= '" & Trim(sAsOnDt) & "' ", "Dates Desc")
        If IsNothing(dr0) OrElse dr0.Length < 1 Then Return 0
        Return dr0(0).Item("AvailableQty")
    End Function

    Public Sub FormatReportColumn(ByVal intMode As Integer)
        Dim strRow, strRowValue, strValue, sVal2, strColumnHeading As String
        Dim iLoop As Integer
        Dim dtObj As Date
        intTotalColumn = 3 + (IIf(intReportLevel < 2, 3, 1) * dtHdrCol.Rows.Count)

        strColumnHeading = "Vendor"
        If intReportLevel > 1 Then strColumnHeading &= ", Style"
        If intReportLevel > 2 Then strColumnHeading &= ", PO"
        MISReportFx.PutValue(intMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")

        ' -- Print Period -----------------------------------------------
        If MISReportFx.ViewType < 1 Then
            strValue = "For the Period From " & dtDate1.ToString("dd-MMM-yyyy") & " Till " & dtDate2.ToString("dd-MMM-yyyy")
            MISReportFx.PutValue(intMode, "<tr>")
            MISReportFx.PutValue(intMode, "<td colspan='" & intTotalColumn & "' align='left' valign='middle' class='questext2 Bold'>&nbsp;" & Trim(strValue) & "</td>")
            MISReportFx.PutValue(intMode, "</tr>")
        End If
        ' ---------------------------------------------------------------

        ' ---- Print Particulars Column -------------------------------------------
        MISReportFx.PutValue(intMode, "<tr>")
        strColumnHeading = "<td colspan='3' " & IIf(intReportLevel < 2, "rowspan='2'", "") & " width='25%' align='center' valign='middle' class='silver BorderLeftSilver BorderTopSilver BorderRightSilver questext2 Bold'>" _
            & "" & strColumnHeading & "</td>" & vbNewLine
        MISReportFx.PutValue(intMode, strColumnHeading)
        ' -------------------------------------------------------------------------

        ' ---- Print Dynamic Columns ----------------------------------------------
        strRow = "" : strRowValue = ""
        If intReportLevel < 2 Then
            strRowValue &= "<td width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'><span class='NinePX'>Available</span></td>"
            strRowValue &= "<td width='1%' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite questext2 Bold'><span class='NinePX'>Allocated</span></td>"
            strRowValue &= "<td width='1%' align='center' valign='middle' class='silver BorderTopWhite ##### questext2 Bold'><span class='NinePX'>Balance</span></td>"
        End If
        For iLoop = 0 To dtHdrCol.Rows.Count - 1
            dtObj = MISReportFx.CommonFxn.DateCheck.GetStringToDate(dtHdrCol.Rows(iLoop).Item("Dates"))
            sVal2 = Trim(dtHdrCol.Rows(iLoop).Item("DateDescr"))
            MISReportFx.PutValue(intMode, "<td " & IIf(intReportLevel < 2, "colspan='3'", "") & " width='3%' align='center' valign='middle' class='silver BorderTopSilver " & IIf(iLoop < dtHdrCol.Rows.Count - 1, "BorderRightWhite", "BorderRightSilver") & " questext2 Bold'>" _
                    & "<span class='questext2Small'>" & dtObj.ToString("dd-MMM") & "</span>" _
                    & "<br /><span class='NinePX'>" & IIf(Trim(sVal2) <> "", Trim(sVal2), dtObj.ToString("ddd")) & "</span>" _
                    & "</td>" & vbNewLine)
            If intReportLevel < 2 Then strRow &= Replace(strRowValue, "#####", IIf(iLoop < dtHdrCol.Rows.Count - 1, "BorderRightWhite", "BorderRightSilver"))
        Next
        ' -------------------------------------------------------------------------
        MISReportFx.PutValue(intMode, "</tr>")
        If intReportLevel < 2 Then MISReportFx.PutValue(intMode, "<tr>" & strRow & "</tr>")
    End Sub

    Private Function GetAnchorString(ByVal strReplaceValue As String, ByVal iDetailType As Integer, Optional ByVal blnDetail As Boolean = True, Optional ByVal sRowID As String = "") As String
        Dim strAnchorString, strParamInfo, strParamText, strDrillFullText As String
        Dim iRepLev As Integer
        If MISReportFx.OpenMode > 5 Then Return ""

        ' ---- Initialize Values for Drill ----------------------------------------
        strParamInfo = "" : strParamText = "" : strDrillFullText = ""
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        If Not blnDetail Then
            iRepLev = intReportLevel
            iRepLev += 1
            If iRepLev < 4 Then : strReplaceValue &= "|24~" & iRepLev
            Else : blnDetail = True
            End If
        End If
        strReplaceValue &= IIf(Trim(strReplaceValue) = "", "", "|")

        ' ---- Replace Values -----------------------------------------------------
        strParamInfo = MISReportFx.GetParamString2Drill(strReplaceValue, strParamText)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        If blnDetail Then
            strAnchorString = "<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & IIf(iDetailType > 1, "VEN", "CAL") & Chr(34) & ", " _
               & Chr(34) & Trim(sRowID) & Chr(34) & ", " & Chr(34) & IIf(iDetailType > 1, "#ancAssoMachineInfo", "301016000") & Chr(34) & ", " _
               & Chr(34) & IIf(iDetailType > 1 OrElse Val(MISReportFx.CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~52")) < 1, "", "52") & Chr(34) & ")'>"
        Else
            strAnchorString = "<a class='questions' href='javascript:jsOpenReport(" & Chr(34) & MISReportFx.RepID & Chr(34) & ", " _
                & Chr(34) & MISReportFx.OptionID & Chr(34) & ", 2, 0, 0, 0, " _
                & Chr(34) & MISReportFx.FrontObject.FixURL(Trim(strParamInfo), False) & Chr(34) & ", " _
                & Chr(34) & MISReportFx.FrontObject.FixURL(Trim(strParamText), False) & Chr(34) & ", " _
                & Chr(34) & Chr(34) & ")'>"
        End If
        ' -------------------------------------------------------------------------

        Return strAnchorString
    End Function
#End Region

#Region " Build Query "
    Public Function GenerateProductionPlanningQuery() As String
        Dim sQry As String
        sQry = MISReportFx.GetSPParamString()

        sQry = "EXEC GenerateProductionPlanningMIS230 " & IIf(Trim(sQry) = "", "", sQry & ", ") & " " _
            & " @SOTypes ='" & Replace(Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")), "'", "") & "' "
        Return sQry
    End Function
#End Region

#Region " Support Functions "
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
            ' ------------------------------------------------------------------
            strSelCriteria &= IIf(Trim(strSelCriteria) = "", "", "; ") & "" & strValue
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