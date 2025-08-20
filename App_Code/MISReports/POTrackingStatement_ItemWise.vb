Imports Microsoft.VisualBasic
Imports System.Web.Mail
Imports System.Web
Imports System.Web.Configuration
Imports xls = DocumentFormat.OpenXml.Spreadsheet

Public Class POTrackingStatement_ItemWise
    Private MISReportFx As MISReports
    Private ds As DataSet
    Private dtItem, dtUserColumnName As DataTable
    Private openXMLCommon As OpenXMLCommon
    Private arrParamString(), arrParamText(), arrMoreParamInfo(), strJoinON, strAddOnWhere As String
    Private strItemQry, strPOQry, strTnAQry As String
    Private colIndex, rowIndex, styleIndex, iTotalCount As Integer
    Dim blnShowCommercialInfo, IsPOApprovalEnabled As Boolean

    Public Sub New(ByVal objMISRep As MISReports)
        MISReportFx = objMISRep
        blnShowCommercialInfo = MISReportFx.CommonFxn.GetOption("301015011") OrElse Not MISReportFx.CommonFxn.GetOption("301015044")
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
        dtUserColumnName = MISReportFx.FrontObject.GetUserColumn("MIS217ITEM", "", MISReportFx.URepID, MISReportFx.OptionID, MISReportFx.UserID, , blnShowCommercialInfo)

        ' -- Set Additional Filter Criteria --------------------------
        strAddOnWhere = GetAdditionalCriteria()
        ' ------------------------------------------------------------
        ' =========================================================================================================
    End Sub

    Public Sub GenerateMISReport()
        ' ============== Fetch Data ======================================================================
        MISReportFx.ProcessMessage = "Retrieving Data.."

        ' ---- Build Query ----------------------------------------------
        GeneratePOTrackingStatementQuery()
        ' ---------------------------------------------------------------

        If dtUserColumnName.Rows.Count < 1 OrElse (Trim(strItemQry) = "" AndAlso Trim(strPOQry) = "") Then
            MISReportFx.Status = MISReports.enumStatus.NoData
            Exit Sub
        End If

        ' -- Execute Query ----------------------------------------------
        Try
            If Trim(strItemQry) <> "" Then
                ds = MISReportFx.CommonFxn.GetData(strItemQry)
                dtItem = ds.Tables(0)
            End If
        Catch ex As Exception
            MISReportFx.Status = MISReports.enumStatus.ErrorInProcessing
            MISReportFx.ProcessMessage = ex.Message
            Exit Sub
        End Try
        ' ---------------------------------------------------------------
        ' ================================================================================================

        ' -- Generate Report --------------------------------------------
        Try
            If MISReportFx.OpenMode = 8 Then
                GeneratePOTrackingStatementReportExcel()
            Else
                GeneratePOTrackingStatementReport(MISReportFx.OpenMode)
            End If
        Catch ex As Exception
            MISReportFx.Status = MISReports.enumStatus.ErrorInProcessing
            MISReportFx.ProcessMessage = ex.Message
            Exit Sub
        End Try
        ' ---------------------------------------------------------------
    End Sub

#Region " Format Report "
#Region " Format Report - PO Tracking Detail - HTML "
    Private Sub GeneratePOTrackingStatementReport(ByVal intMode As Integer)
        Dim iCol, iItmLoop, iItmCount, iPOLoop, iPOCount, iTnACount, iCount As Integer
        Dim strItemID, strValue, strWhere, strPODtlID, strAnchor, strBackGroundColor As String
        Dim dtPO, dtTnA As DataTable
        Dim bTnAField, bItemLevel As Boolean

        strAnchor = ""
        FormatReportColumn(intMode)

        iCol = 0 : iItmLoop = 0 : iItmCount = 0 : iCount = 0
        If Not IsNothing(dtItem) AndAlso dtItem.Rows.Count > 0 Then iItmCount = dtItem.Rows.Count

        While (iItmLoop < Math.Max(iItmCount, 1))
            strItemID = "" : If iItmCount > 0 Then strItemID = Trim(dtItem.Rows(iItmLoop)("_H_ItemID"))

            dtPO = Nothing : dtTnA = Nothing : iPOLoop = 0 : iPOCount = 0 : iTnACount = 0

            If Trim(strPOQry) <> "" OrElse Trim(strTnAQry) <> "" Then
                strWhere = ""
                If Trim(strItemID) <> "" Then strWhere &= " AND POItemDtl.ItemID = '" & Trim(strItemID) & "' "

                If Trim(strPOQry) <> "" Then
                    ds = MISReportFx.CommonFxn.GetData(Replace(Trim(strPOQry), "##WHERE##", strWhere))
                    If Not IsNothing(ds) AndAlso ds.Tables.Count > 0 Then
                        dtPO = ds.Tables(0) : iPOCount = dtPO.Rows.Count
                    End If
                End If

                If Trim(strTnAQry) <> "" Then
                    ds = MISReportFx.CommonFxn.GetData(Replace(Trim(strTnAQry), "##WHERE##", strWhere))
                    If Not IsNothing(ds) AndAlso ds.Tables.Count > 0 Then
                        dtTnA = ds.Tables(0) : iTnACount = dtTnA.Rows.Count
                    End If
                End If
            End If

            While (iPOLoop < Math.Max(iPOCount, 1))
                strPODtlID = "" : If iPOCount > 0 Then strPODtlID = Trim(dtPO.Rows(iPOLoop).Item("_H_DtlID"))

                MISReportFx.PutValue(intMode, "<tr>")
                If iPOLoop < 1 AndAlso Val(arrParamString(61)) > 0 Then MISReportFx.PutValue(intMode, "<td nowrap rowspan='" & IIf(iPOCount > 1, iPOCount, 1) & "' width='1%' align='left' valign='top' class='BorderTop BorderLeftSilver BorderRight questions'>" & (iCount + 1) & ".</td>")
                For iCol = 0 To dtUserColumnName.Rows.Count - 1
                    strValue = "" : strAnchor = "" : strBackGroundColor = ""
                    If Trim(dtUserColumnName.Rows(iCol).Item("TableColumn")) = "" Then Continue For
                    bItemLevel = InStr("__2__100__110__120__", "_" & Val(dtUserColumnName.Rows(iCol).Item("FormulaType")) & "_") < 1
                    bTnAField = Trim(dtUserColumnName.Rows(iCol).Item("ColumnNo")).StartsWith("011~")
                    If bItemLevel AndAlso iPOLoop > 0 Then Continue For

                    If Not bTnAField Then
                        If iPOCount > 0 AndAlso Not bItemLevel Then      ' PO
                            strValue = GetCellValueString(dtPO.Rows(iPOLoop), dtUserColumnName.Rows(iCol), intMode)
                            strAnchor = "<a class='questions' href=" & Chr(34) & "javascript:jsCallMasterForm('BPO','" & Trim(dtPO.Rows(iPOLoop)("_H_POID")) & "','301015000');" & Chr(34) & ">"
                        ElseIf iItmCount > 0 Then
                            strValue = ComputeFormula(dtUserColumnName.Rows(iCol), dtItem, iItmLoop, "_H_ItemID ='" & Trim(strItemID) & "'", "_H_POID", intMode)
                            strAnchor = "<a class='questions' href=" & Chr(34) & "javascript:jsCallMasterForm('POPROCESSING','" & Trim(strItemID) & "','301017000');" & Chr(34) & ">"
                        End If
                    ElseIf bTnAField AndAlso iTnACount > 0 Then
                        strValue = PrintActivityColumns(dtUserColumnName.Rows(iCol), dtTnA, strPODtlID, intMode, strBackGroundColor)
                        strAnchor = "<a class='questions' href=" & Chr(34) & "javascript:jsCallMasterForm('CAL','" & strPODtlID & "','301015000');" & Chr(34) & ">"
                    End If

                    If Trim(strBackGroundColor) <> "" Then strBackGroundColor = MISReportFx.FrontObject.ColorName2Code(strBackGroundColor)

                    MISReportFx.PutValue(intMode, "<td " & IIf(Val(dtUserColumnName.Rows(iCol)("FieldWrap")) > 0, "", "nowrap") & " rowspan = '" & IIf(bItemLevel AndAlso iPOCount > 1, iPOCount, 1) & "' " & _
                        " valign='top' align='" & IIf(Trim(dtUserColumnName.Rows(iCol)("FieldType")) <> "N", "left", "right") & "' " & _
                        " style='width:" & IIf(Val(dtUserColumnName.Rows(iCol)("FieldWidth")) > 0, Val(dtUserColumnName.Rows(iCol)("FieldWidth")), 0) & "; " & IIf(Trim(strBackGroundColor) <> "", "background-color:" & Trim(strBackGroundColor), "") & "' " & _
                        " class=' " & IIf(iCol > 0 OrElse Val(arrParamString(61)) > 0, "", "BorderLeftSilver") & " " & IIf(iCol < dtUserColumnName.Rows.Count - 1, "BorderRight", "BorderRightSilver") & " BorderTop questext2'>" & IIf(Trim(strValue) <> "", strAnchor & strValue & "</a>", "&nbsp;") & "</td>")
                Next
                MISReportFx.PutValue(intMode, "</tr>")
                iPOLoop += 1
            End While

            ' ---- Skip Records For Item ----------------------------------------------
            If iItmCount > 0 Then
                Do While iItmLoop < dtItem.Rows.Count AndAlso Trim(strItemID) = Trim(dtItem.Rows(iItmLoop)("_H_ItemID"))
                    iItmLoop += 1
                Loop
            Else
                iItmLoop += 1
            End If
            ' -------------------------------------------------------------------------
            iCount += 1
        End While
        MISReportFx.PutValue(intMode, "<tr><td align='middle' colspan='" & iTotalCount & "' class='BorderTopSilver'>&nbsp; </td></tr>")
        MISReportFx.PutValue(intMode, "</table><br /><br /><br />")
    End Sub

    Private Sub FormatReportColumn(ByVal intMode As Integer)
        Dim iLoop As Integer
        iTotalCount = dtUserColumnName.Rows.Count + IIf(Val(arrParamString(61)) > 0, 1, 0)
        MISReportFx.PutValue(intMode, "<table cellspacing='0' cellpadding='0' border='0' width='100%'>")
        ' Row 1
        MISReportFx.PutValue(intMode, "<tr sytle = 'height:24px'>")
        If Val(arrParamString(61)) > 0 Then MISReportFx.PutValue(intMode, "<td width='1%' align='left' valign='top' class='silver BorderTopSilver BorderLeftSilver BorderRightWhite questions'>SR.</td>")
        For iLoop = 0 To dtUserColumnName.Rows.Count - 1
            If Trim(dtUserColumnName.Rows(iLoop).Item("TableColumn")) = "" Then Continue For
            MISReportFx.PutValue(intMode, "<td colspan='1' align = 'center' valign = 'middle' class='silver " & IIf(iLoop > 0 OrElse Val(arrParamString(61)) > 0, "", "BorderLeftSilver") & " " & IIf(iLoop < dtUserColumnName.Rows.Count - 1, "BorderRightWhite", "BorderRightSilver") & "  BorderTopSilver questions Bold'>" & Trim(dtUserColumnName.Rows(iLoop).Item("ColumnName")) & "</td>")
        Next
        MISReportFx.PutValue(intMode, "</tr>")
    End Sub

#End Region

#Region " Format Report - PO Tracking Detail - Excel "
    Private Sub GeneratePOTrackingStatementReportExcel()
        Dim i, iCol, iItmLoop, iItmCount, iPOLoop, iPOCount, iTnACount, iVal, iCount, intMode As Integer
        Dim strItemID, strValue, strWhere, strPODtlID, strBackGroundColor As String
        Dim dtPO, dtTnA As DataTable
        Dim bTnAField, bItemLevel, blnAnyPOField As Boolean


        '' ------------------ CREATE AND ACTIVATE EXCEL FILE ------------------------------
        openXMLCommon = New OpenXMLCommon(MISReportFx.CommonFxn)
        If Not openXMLCommon.CreateExcelFile(MISReportFx.ReportFilePath & MISReportFx.ReportFileName) Then Exit Sub
        openXMLCommon.ActivateExcelFile()
        '' --------------------------------------------------------------------------------
        FormatReportColumnExcel()

        iCol = 0 : iItmLoop = 0 : iItmCount = 0 : iCount = 0 : intMode = 8
        If Not IsNothing(dtItem) AndAlso dtItem.Rows.Count > 0 Then iItmCount = dtItem.Rows.Count
        blnAnyPOField = (dtUserColumnName.Select("FormulaType in (2,100,110,120)").Length > 0)

        While (iItmLoop < Math.Max(iItmCount, 1))
            strItemID = "" : If iItmCount > 0 Then strItemID = Trim(dtItem.Rows(iItmLoop)("_H_ItemID"))
            dtPO = Nothing : dtTnA = Nothing : iPOLoop = 0 : iPOCount = 0 : iTnACount = 0

            If Trim(strPOQry) <> "" OrElse Trim(strTnAQry) <> "" Then
                strWhere = ""
                If Trim(strItemID) <> "" Then strWhere &= " AND POItemDtl.ItemID = '" & Trim(strItemID) & "' "

                If Trim(strPOQry) <> "" Then
                    ds = MISReportFx.CommonFxn.GetData(Replace(Trim(strPOQry), "##WHERE##", strWhere))
                    If Not IsNothing(ds) AndAlso ds.Tables.Count > 0 Then
                        dtPO = ds.Tables(0) : iPOCount = dtPO.Rows.Count
                    End If
                End If

                If Trim(strTnAQry) <> "" Then
                    ds = MISReportFx.CommonFxn.GetData(Replace(Trim(strTnAQry), "##WHERE##", strWhere))
                    If Not IsNothing(ds) AndAlso ds.Tables.Count > 0 Then
                        dtTnA = ds.Tables(0) : iTnACount = dtTnA.Rows.Count
                    End If
                End If
            End If
            If Not blnAnyPOField Then rowIndex += 1
            While (iPOLoop < Math.Max(iPOCount, 1))
                strPODtlID = "" : If iPOCount > 0 Then strPODtlID = Trim(dtPO.Rows(iPOLoop).Item("_H_DtlID"))
                If blnAnyPOField Then rowIndex += 1
                colIndex = 1
                If Val(arrParamString(61)) > 0 Then
                    If iPOLoop < 1 Then
                        styleIndex = ExcelStyle.StyleIndex.GeneralTopAligned
                        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, xls.BorderStyleValues.Dashed, xls.BorderStyleValues.Dashed, xls.BorderStyleValues.Hair)
                        openXMLCommon.CreateCell("Sheet1", (iCount + 1) & ".", colIndex, rowIndex, 10, , styleIndex)

                        If blnAnyPOField AndAlso iPOCount > 1 Then
                            For i = 1 To iPOCount - 1
                                openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex + i, , , styleIndex, , , , True, True)
                            Next
                            openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, colIndex, rowIndex + iPOCount - 1)
                        End If
                    End If
                    colIndex += 1
                End If

                For iCol = 0 To dtUserColumnName.Rows.Count - 1
                    strValue = "" : strBackGroundColor = ""
                    If Trim(dtUserColumnName.Rows(iCol).Item("TableColumn")) = "" Then Continue For
                    iVal = Val(dtUserColumnName.Rows(iCol).Item("FormulaType"))
                    bItemLevel = InStr("__2__100__110__120__", "_" & iVal & "_") < 1
                    bTnAField = Trim(dtUserColumnName.Rows(iCol).Item("ColumnNo")).StartsWith("011~")
                    If bItemLevel AndAlso iPOLoop > 0 Then
                        colIndex += 1
                        Continue For
                    End If

                    If Not bTnAField Then
                        If iPOCount > 0 AndAlso Not bItemLevel Then      ' PO
                            strValue = GetCellValueString(dtPO.Rows(iPOLoop), dtUserColumnName.Rows(iCol), intMode)
                        ElseIf iItmCount > 0 Then
                            strValue = ComputeFormula(dtUserColumnName.Rows(iCol), dtItem, iItmLoop, "_H_ItemID ='" & Trim(strItemID) & "'", "_H_POID", intMode)
                        End If
                    ElseIf bTnAField AndAlso iTnACount > 0 Then
                        strValue = PrintActivityColumns(dtUserColumnName.Rows(iCol), dtTnA, strPODtlID, intMode, strBackGroundColor)
                    End If

                    styleIndex = ExcelStyle.StyleIndex.GeneralTopAligned
                    If Not Trim(dtUserColumnName.Rows(iCol)("FieldName")).StartsWith("STT_") AndAlso Not Trim(dtUserColumnName.Rows(iCol)("FieldName")).StartsWith("DAY_") AndAlso Not Trim(dtUserColumnName.Rows(iCol)("FieldName")).StartsWith("DAYS_") Then '"__STT__DAY__DAYS__"
                        Select Case Trim(dtUserColumnName.Rows(iCol)("FieldType"))
                            Case "D"
                                styleIndex = ExcelStyle.StyleIndex.Date
                            Case "N"
                                If Trim(dtUserColumnName.Rows(iCol)("FieldPrecision")) = 0 Then
                                    styleIndex = ExcelStyle.StyleIndex.Numeric0
                                ElseIf Trim(dtUserColumnName.Rows(iCol)("FieldPrecision")) = 2 Then
                                    styleIndex = ExcelStyle.StyleIndex.Numeric2
                                ElseIf Trim(dtUserColumnName.Rows(iCol)("FieldPrecision")) = 3 Then
                                    styleIndex = ExcelStyle.StyleIndex.Numeric3
                                ElseIf Trim(dtUserColumnName.Rows(iCol)("FieldPrecision")) = 4 Then
                                    styleIndex = ExcelStyle.StyleIndex.Numeric4
                                Else
                                    styleIndex = ExcelStyle.StyleIndex.GeneralTopAligned
                                End If
                            Case Else
                                If Trim(dtUserColumnName.Rows(iCol)("FieldWrap")) = 1 Then
                                    styleIndex = ExcelStyle.StyleIndex.Wrap
                                Else
                                    styleIndex = ExcelStyle.StyleIndex.GeneralTopAligned
                                End If
                        End Select
                    End If

                    If Trim(strBackGroundColor) <> "" Then
                        strBackGroundColor = MISReportFx.FrontObject.ColorName2Code(strBackGroundColor, False, True)
                        styleIndex = openXMLCommon.GenerateFillStyleByStyleID(styleIndex, strBackGroundColor, "", True, 1)
                    End If

                    styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, xls.BorderStyleValues.Dashed, xls.BorderStyleValues.Dashed, xls.BorderStyleValues.Hair)

                    If Trim(dtUserColumnName.Rows(iCol)("FieldType")) = "I" Then openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex)
                    openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, Val(dtUserColumnName.Rows(iCol)("FieldWidth")), Trim(dtUserColumnName.Rows(iCol)("FieldType")), styleIndex, , , True, True)
                    If blnAnyPOField AndAlso bItemLevel AndAlso iPOCount > 1 Then
                        For i = 1 To iPOCount - 1
                            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex + i, Val(dtUserColumnName.Rows(iCol).Item("FieldWidth")), Trim(dtUserColumnName.Rows(iCol)("FieldType")), styleIndex, , , , True, True)
                        Next
                        openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, colIndex, rowIndex + iPOCount - 1)
                    End If
                    colIndex += 1
                    openXMLCommon.SetRowHeight("Sheet1", rowIndex, 20)
                Next
                iPOLoop += 1
            End While

            ' ---- Skip Records -------------------------------------------------------
            If iItmCount > 0 Then
                Do While iItmLoop < dtItem.Rows.Count AndAlso Trim(strItemID) = Trim(dtItem.Rows(iItmLoop)("_H_ItemID"))
                    iItmLoop += 1
                Loop
            Else
                iItmLoop += 1
            End If
            ' -------------------------------------------------------------------------
            iCount += 1
        End While
        rowIndex += 1 : styleIndex = ExcelStyle.StyleIndex.GeneralTopAligned
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , , xls.BorderStyleValues.Hair)
        For i = 1 To iTotalCount
            openXMLCommon.CreateCell("Sheet1", "", i, rowIndex, , , styleIndex)
        Next
        openXMLCommon.CloseExcelFile("Sheet1")
    End Sub

    Public Sub FormatReportColumnExcel()
        Dim iLoop As Integer
        iTotalCount = dtUserColumnName.Rows.Count + IIf(Val(arrParamString(61)) > 0, 1, 0)

        rowIndex = 1 : colIndex = 1
        styleIndex = ExcelStyle.StyleIndex.BoldAllCenter
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, xls.BorderStyleValues.Dashed, xls.BorderStyleValues.Dashed, xls.BorderStyleValues.Hair, xls.BorderStyleValues.Hair)
        If Val(arrParamString(61)) > 0 Then
            openXMLCommon.CreateCell("Sheet1", "SR.", colIndex, rowIndex, , , styleIndex)
            colIndex += 1
        End If

        For iLoop = 0 To dtUserColumnName.Rows.Count - 1
            If Trim(dtUserColumnName.Rows(iLoop).Item("TableColumn")) = "" Then Continue For
            openXMLCommon.CreateCell("Sheet1", Trim(dtUserColumnName.Rows(iLoop).Item("ColumnName")), colIndex, rowIndex, , , styleIndex)
            colIndex += 1
        Next
    End Sub
#End Region

#Region " Support Function "
    Private Function GetCellValueString(ByVal dataRow As DataRow, ByVal drConfig As DataRow, ByVal iMode As Integer, Optional ByVal strFieldName As String = "") As String
        Dim intFieldPrecision, iFormulaType As Integer
        Dim strValue, strFieldType As String
        Dim dateFlag As Boolean = False

        GetCellValueString = ""

        If Trim(strFieldName) = "" Then strFieldName = Trim(drConfig.Item("FieldName"))
        strFieldType = Trim(drConfig.Item("FieldType"))
        intFieldPrecision = Val(drConfig.Item("FieldPrecision"))
        iFormulaType = Val(drConfig.Item("FormulaType"))

        Try
            If IsDBNull(dataRow.Item(strFieldName)) Then
                GetCellValueString = ""
            Else
                If strFieldType = "D" OrElse iFormulaType = 120 Then
                    If iMode = 8 Then
                        GetCellValueString = MISReportFx.CommonFxn.DateCheck.DateToString(dataRow.Item(strFieldName))
                        If Trim(GetCellValueString) <> "" Then GetCellValueString = Convert.ToDateTime(GetCellValueString).ToOADate.ToString
                    Else
                        GetCellValueString = MISReportFx.CommonFxn.DateCheck.DateToString(dataRow.Item(strFieldName), MISReportFx.DateFormat)
                    End If
                ElseIf strFieldType = "W" Then
                    GetCellValueString = Format(dataRow.Item(strFieldName), "ddd")
                ElseIf strFieldType = "N" OrElse iFormulaType = 100 Then
                    If iMode = 8 Then
                        GetCellValueString = Val(dataRow.Item(strFieldName))
                    Else
                        strValue = "##,##0" & IIf(intFieldPrecision > 0, "." & Replace(Space(intFieldPrecision), " ", "0"), "")
                        GetCellValueString = Format(dataRow.Item(strFieldName), strValue)
                    End If
                ElseIf strFieldType = "I" Then
                    If iMode = 8 Then
                        GetCellValueString = MISReportFx.CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & Trim(dataRow.Item(strFieldName))
                    Else
                        strValue = MISReportFx.CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                            "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(MISReportFx.CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & Replace(Trim(dataRow.Item(strFieldName)), "/", "!~|"), "\", "|~!") & _
                            "&Width=120&Height=120"
                        GetCellValueString = "<img src=" & Chr(34) & strValue & Chr(34) & " alt='' border='0' />"
                    End If

                ElseIf strFieldType = "Z" And intFieldPrecision > 0 Then
                    GetCellValueString = MISReportFx.FrontObject.removeZeros(Trim(dataRow.Item(strFieldName)), intFieldPrecision)
                    If iMode = 8 Then GetCellValueString = Replace(GetCellValueString, "<br/>", vbNewLine)
                Else
                    GetCellValueString = Trim(dataRow.Item(strFieldName))
                    If iMode = 8 Then GetCellValueString = Replace(GetCellValueString, "<br/>", vbNewLine)
                End If
            End If
        Catch ex As Exception
            GetCellValueString = "Error: " & ex.Message
        End Try
    End Function

    Private Function ComputeFormula(ByVal drConfig As DataRow, ByVal dtTemp As DataTable, ByVal iRow As Integer, ByVal sFilter As String, ByVal sOrderField As String, ByVal iMode As Integer, Optional ByVal sFieldName As String = "") As String
        Dim sRtnVal, sVal, sPrecision As String
        Dim dr() As DataRow
        Dim iVal1, iVal2, iFormulaType As Integer

        '1~Item|2~PO
        'Sum~101|Min~102|Max~103|First~104|Last~105|Avg~106(Numeric Type 1)
        'Collapse~111|First~112|Last~113(Char Type 1)
        'Min~121|Max~122|First~123|Last~124(Date Type 1)
        iFormulaType = Val(drConfig.Item("FormulaType"))
        If InStr("__1__2__100__110__120__", "_" & Format(iFormulaType, 0) & "_") > 0 Then
            Return GetCellValueString(dtTemp.Rows(iRow), drConfig, iMode, sFieldName)
        End If

        If Trim(sFieldName) = "" Then sFieldName = Trim(drConfig.Item("FieldName"))
        iVal1 = Val(drConfig.Item("FieldPrecision")) : sPrecision = "##,##0" & IIf(iVal1 > 0, "." & Replace(Space(iVal1), " ", "0"), "")
        If Trim(sFieldName) = "" Then Return ""
        sRtnVal = ""

        Select Case iFormulaType
            Case 101, 102, 103
                sVal = IIf(iFormulaType = 101, "SUM", IIf(iFormulaType = 102, "MIN", "MAX")) & "(" & sFieldName & ")"
                sRtnVal = MISReportFx.FrontObject.ComputeDataTable(dtTemp, sVal, sFilter)
                If iMode <> 8 Then sRtnVal = Format(Val(sRtnVal), sPrecision)

            Case 106
                sRtnVal = 0
                iVal1 = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "Sum(" & sFieldName & ")", sFilter)
                iVal2 = MISReportFx.FrontObject.ComputeDataTable(dtTemp, "Count(" & sFieldName & ")", sFilter)
                If iVal1 > 0 AndAlso iVal2 > 0 Then sRtnVal = Val(iVal1 / iVal2)
                If iMode <> 8 Then sRtnVal = Format(Val(sRtnVal), sPrecision)

            Case 111
                sRtnVal = ""
                dr = dtTemp.Select(sFilter, sOrderField)
                If IsNothing(dr) Then Return ""
                For iVal1 = 0 To dr.Length - 1
                    If Trim(dr(iVal1)(sFieldName)) = "" OrElse InStr(sRtnVal, Trim(dr(iVal1)(sFieldName))) > 0 Then Continue For
                    sRtnVal &= IIf(Trim(sRtnVal) <> "", ", ", "") & Trim(dr(iVal1)(sFieldName))
                Next

            Case 121, 122
                sVal = IIf(iFormulaType = 121, "MIN", "MAX") & "(" & sFieldName & ")"
                sRtnVal = MISReportFx.FrontObject.ComputeDataTableDate(dtTemp, sVal, sFilter, IIf(iMode = 8, 0, MISReportFx.DateFormat))
                If iMode = 8 AndAlso Trim(sRtnVal) <> "" Then sRtnVal = Convert.ToDateTime(sRtnVal).ToOADate.ToString

            Case 104, 105, 112, 113, 123, 124
                sVal = sOrderField & " " & IIf(iFormulaType = 105 OrElse iFormulaType = 113 OrElse iFormulaType = 124, "Desc", "Asc")
                dr = dtTemp.Select(sFilter, sVal)
                If dr.Length > 0 Then
                    If iFormulaType = 104 OrElse iFormulaType = 105 Then
                        sRtnVal = Val(dr(0)(sFieldName))
                        If iMode <> 8 Then sRtnVal = Format(Val(sRtnVal), sPrecision)
                    ElseIf iFormulaType = 112 OrElse iFormulaType = 113 Then
                        sRtnVal = Trim(dr(0)(sFieldName))
                    ElseIf iFormulaType = 123 OrElse iFormulaType = 124 Then
                        sRtnVal = MISReportFx.CommonFxn.DateCheck.DateToString(dr(0)(sFieldName), IIf(iMode = 8, 0, MISReportFx.DateFormat))
                        If iMode = 8 AndAlso Trim(sRtnVal) <> "" Then sRtnVal = Convert.ToDateTime(sRtnVal).ToOADate.ToString
                    End If
                End If
        End Select
        If iMode = 8 Then sRtnVal = Replace(sRtnVal, "<br/>", vbNewLine)
        Return sRtnVal
    End Function

    Private Function PrintActivityColumns(ByVal drConfig As DataRow, ByVal dtTemp As DataTable, ByVal strPODtlID As String, ByVal iMode As Integer, ByRef strBGColor As String) As String
        Dim strRtnVal, arrVal(), sPrecision, strActivityID, strFieldName, sFieldName, sFieldType, strColorConfig, sStatus As String
        Dim intActivityType, intDays, iDelayDay, iFormulaType As Integer
        Dim dtTnA As DataTable
        Dim dtTarget As Date
        Dim dtPlan, dtEst, dtStartEst, dtAct, dtStartAct As Object

        If IsNothing(dtTemp) OrElse dtTemp.Rows.Count < 1 Then Return ""

        strRtnVal = "" : strBGColor = ""
        sFieldName = Trim(drConfig.Item("FieldName"))
        sFieldType = Trim(drConfig.Item("FieldType"))
        iFormulaType = Val(drConfig.Item("FormulaType"))
        If Trim(sFieldName) = "" Then sFieldName = Trim(drConfig.Item("FieldName"))
        sPrecision = "##,##0" & IIf(Val(drConfig.Item("FieldPrecision")) > 0, "." & Replace(Space(Val(drConfig.Item("FieldPrecision"))), " ", "0"), "")

        arrVal = Split(Trim(sFieldName), "_")
        strFieldName = Trim(arrVal(0)) : strActivityID = ""
        If arrVal.Length > 1 Then strActivityID = arrVal(1)
        If Trim(strActivityID) = "" Then Return ""

        sStatus = "ActivityID = '" & Trim(strActivityID) & "' "
        If Trim(strPODtlID) <> "" AndAlso InStr("__1__2__100__110__120__", "_" & Format(iFormulaType, 0) & "_") > 0 Then
            sStatus &= " AND _H_DtlID = '" & Trim(strPODtlID) & "' "
        End If

        Try
            dtTnA = dtTemp.Select(sStatus).CopyToDataTable()
            If IsNothing(dtTnA) OrElse dtTnA.Rows.Count < 1 OrElse Trim(strActivityID) = "" Then Return ""

            intActivityType = Val(dtTnA.Rows(0).Item("ActivityType"))
            strColorConfig = Trim(dtTnA.Rows(0).Item("ColorConfig"))
            If Trim(strColorConfig) = "" Then strColorConfig = Trim(MISReportFx.CommonFxn.Company.Company.Item("DelayDaysCriteria"))

            If InStr("__TGT__STT__DAY__", "_" & Trim(strFieldName) & "_") > 0 Then
                dtPlan = MISReportFx.CommonFxn.DateCheck.GetStringToDate(ComputeFormula(drConfig, dtTnA, 0, "", "_H_POID", 0, "PLN"), MISReportFx.DateFormat)
                dtEst = MISReportFx.CommonFxn.DateCheck.GetStringToDate(ComputeFormula(drConfig, dtTnA, 0, "", "_H_POID", 0, "TGT"), MISReportFx.DateFormat)
                dtAct = MISReportFx.CommonFxn.DateCheck.GetStringToDate(ComputeFormula(drConfig, dtTnA, 0, "", "_H_POID", 0, "ACT"), MISReportFx.DateFormat)
                dtStartAct = MISReportFx.CommonFxn.DateCheck.GetStringToDate(ComputeFormula(drConfig, dtTnA, 0, "", "_H_POID", 0, "StartACT"), MISReportFx.DateFormat)

                If InStr("__2__3__", "_" & Format(intActivityType, "0") & "_") < 1 Then
                    If Val(arrParamString(31)) > 0 AndAlso Not IsDBNull(dtPlan) Then
                        dtTarget = dtPlan
                    ElseIf Val(arrParamString(31)) <> 1 Then
                        dtTarget = dtEst
                    Else : dtTarget = Date.Now.AddYears(20)
                    End If
                Else : dtTarget = dtEst
                End If

                sStatus = "" : iDelayDay = 0
                '' Compute Days, Status and Color Code
                If Not IsDBNull(dtAct) Then       ' Completed
                    intDays = 0
                    If dtTarget.Year - Date.Now.Year < 10 Then intDays = DateDiff(DateInterval.Day, dtTarget, dtAct)
                    sStatus = "Completed" & IIf(intDays > 0, " but Delayed", "")
                Else                                                                                ' Pending
                    intDays = 0
                    If dtTarget.Year - Date.Now.Year < 10 Then intDays = DateDiff(DateInterval.Day, dtTarget, DateTime.Now)
                    If intDays > 0 Then
                        sStatus = "Delayed"
                        If InStr("__2__3__", "_" & Format(intActivityType, "0") & "_") < 1 OrElse Not IsDBNull(dtStartAct) Then
                            iDelayDay = intDays
                            strBGColor = MISReportFx.FrontObject.DelayDaysToColorConfig(intDays, strColorConfig)
                        End If
                    Else
                        sStatus = "In Progress"
                    End If
                End If

                If Trim(strFieldName) = "STT" Then
                    Return sStatus
                ElseIf Trim(strFieldName) = "DAY" Then
                    Return IIf(iMode <> 8, Format(iDelayDay, sPrecision), iDelayDay)
                End If

            ElseIf InStr("__StartTGT__DAYS__", "_" & Trim(strFieldName) & "_") > 0 Then
                If InStr("__2__3__", "_" & Format(intActivityType, "0") & "_") < 1 Then Return ""

                dtPlan = MISReportFx.CommonFxn.DateCheck.GetStringToDate(ComputeFormula(drConfig, dtTnA, 0, "", "_H_POID", 0, "PLN"), MISReportFx.DateFormat)
                dtStartEst = MISReportFx.CommonFxn.DateCheck.GetStringToDate(ComputeFormula(drConfig, dtTnA, 0, "", "_H_POID", 0, "StartTGT"), MISReportFx.DateFormat)
                dtStartAct = MISReportFx.CommonFxn.DateCheck.GetStringToDate(ComputeFormula(drConfig, dtTnA, 0, "", "_H_POID", 0, "StartACT"), MISReportFx.DateFormat)

                If Val(arrParamString(31)) > 0 AndAlso Not IsDBNull(dtPlan) Then
                    dtTarget = Convert.ToDateTime(dtPlan)
                ElseIf Val(arrParamString(31)) <> 1 Then
                    dtTarget = dtStartEst
                Else : dtTarget = Date.Now.AddYears(20)
                End If

                '' Compute Days
                iDelayDay = 0 : intDays = 0
                If Not IsDBNull(dtStartAct) Then
                    If dtTarget.Year - Date.Now.Year < 10 Then intDays = DateDiff(DateInterval.Day, dtTarget, dtStartAct)
                    If intDays > 0 Then
                        'iDelayDay = intDays
                    End If
                Else
                    If dtTarget.Year - Date.Now.Year < 10 Then intDays = DateDiff(DateInterval.Day, dtTarget, DateTime.Now)
                    If intDays > 0 Then
                        iDelayDay = intDays
                        strBGColor = MISReportFx.FrontObject.DelayDaysToColorConfig(intDays, strColorConfig)
                    End If
                End If
                If Trim(strFieldName) = "DAYS" Then Return IIf(iMode <> 8, Format(iDelayDay, sPrecision), iDelayDay)
            End If

            Return ComputeFormula(drConfig, dtTnA, 0, "", "_H_POID", iMode, Trim(arrVal(0)))
        Catch
            Return ""
        End Try
    End Function
#End Region
#End Region

#Region " Build Query "
    Private Sub GeneratePOTrackingStatementQuery()
        If IsNothing(dtUserColumnName) OrElse dtUserColumnName.Rows.Count < 1 Then Exit Sub
        Dim sSelect, sJoin, sFieldName, sItemSelect, sItemJoin, sPOSelect, sPOJoin, sActivityIds As String
        Dim iLoop, iFormulaType As Integer

        strItemQry = "" : strPOQry = "" : strTnAQry = ""
        sItemSelect = "" : sItemJoin = "" : sPOSelect = "" : sPOJoin = ""

        sActivityIds = GetSelectedActivityList("011")
        For iLoop = 0 To dtUserColumnName.Rows.Count - 1
            sSelect = Trim(dtUserColumnName.Rows(iLoop).Item("TableColumn"))
            sFieldName = Trim(dtUserColumnName.Rows(iLoop).Item("FieldName"))
            iFormulaType = Val(dtUserColumnName.Rows(iLoop).Item("FormulaType"))

            If sSelect = "" OrElse sFieldName = "" OrElse iFormulaType < 1 OrElse Trim(dtUserColumnName.Rows(iLoop).Item("ColumnNo")).StartsWith("011~") Then Continue For

            sJoin = ""
            If Trim(dtUserColumnName.Rows(iLoop).Item("TableJoin")) <> "" AndAlso Not strJoinON.Contains(Trim(dtUserColumnName.Rows(iLoop).Item("TableJoin"))) Then
                sJoin = Trim(dtUserColumnName.Rows(iLoop).Item("TableJoin"))
            End If

            If InStr("__2__100__110__120__", "_" & iFormulaType & "_") > 0 Then      ' PO
                sPOSelect &= IIf(sPOSelect <> "", ", ", "") & sSelect & " As " & sFieldName
                If Trim(sJoin) <> "" AndAlso Not sPOJoin.Contains(Trim(sJoin)) Then
                    sPOJoin &= vbNewLine & sJoin
                End If
            Else
                sItemSelect &= IIf(sItemSelect <> "", ", ", "") & sSelect & " As " & sFieldName
                If Trim(sJoin) <> "" AndAlso Not sItemJoin.Contains(Trim(sJoin)) Then
                    sItemJoin &= vbNewLine & sJoin
                End If
            End If
        Next

        ' -- Load PO Item Details ------------------------------------------
        If Trim(sItemSelect) <> "" OrElse Trim(sActivityIds) <> "" Then
            strItemQry = " SELECT POItemDtl.ItemID As _H_ItemID " & _
                " " & IIf(Trim(sItemSelect) <> "", ", POItemHdr.POID As _H_POID, " & sItemSelect, "") & " " & _
                " FROM POItemDtl " & _
                " INNER JOIN POItemHdr On POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                " INNER JOIN POHdr on POHdr.pRowID = POItemHdr.POID " & _
                " INNER JOIN ItemMst DtlItm On DtlItm.pRowID = POItemDtl.ItemID " & _
                " INNER JOIN ItemMst HdrItm On HdrItm.pRowID = POItemHdr.ItemID " & _
                " INNER JOIN AssoHeader cust on cust.pRowID = POHdr.CustomerID " & _
                " INNER JOIN AssoHeader Ven On Ven.pRowID = POHdr.VendorID " & _
                " INNER JOIN POStat on POStat.POID = POHdr.pRowID " & _
                " LEFT JOIN TeamHdr Team On Team.pRowID = POHdr.TeamID " & _
                " LEFT JOIN MaterialMst mm On mm.pRowID = DtlItm.BaseMatID " & _
                " LEFT JOIN GenMst GenProd On GenProd.pGenRowID = DtlItm.ProdID " & _
                " LEFT JOIN GenMst GenProdSubCatg On GenProdSubCatg.pGenRowID = GenProd.chrVal3 " & _
                " LEFT JOIN GenMst GenProdCatg On GenProdCatg.pGenRowID = GenProdSubCatg.chrVal1 " & _
                "    " & strJoinON & "   " & sItemJoin & "   " & _
                " WHERE 1=1 " & strAddOnWhere & " " & _
                " Order BY POItemDtl.ItemID "
        End If
        ' ------------------------------------------------------------------

        ' -- Load PO Details -----------------------------------------------
        If Trim(sPOSelect) <> "" OrElse Trim(sActivityIds) <> "" Then
            strPOQry = " SELECT POItemDtl.pRowID As _H_DtlID " & _
                " " & IIf(Trim(sPOSelect) <> "", ", POHdr.pRowID As _H_POID, POItemHdr.pRowID As _H_HdrID, " & sPOSelect, "") & " " & _
                " FROM POHdr " & _
                " INNER JOIN POItemHdr On POItemHdr.POID = POHdr.pRowID " & _
                " INNER JOIN POItemDtl On POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                " INNER JOIN ItemMst HdrItm On HdrItm.pRowID = POItemHdr.ItemID  " & _
                " INNER JOIN ItemMst DtlItm On DtlItm.pRowID = POItemDtl.ItemID  " & _
                " INNER JOIN AssoHeader cust on cust.pRowID = POHdr.CustomerID " & _
                " INNER JOIN AssoHeader Ven On Ven.pRowID = POHdr.VendorID " & _
                " INNER JOIN POStat on POStat.POID = POHdr.pRowID " & _
                " LEFT JOIN TeamHdr Team On Team.pRowID = POHdr.TeamID " & _
                " LEFT JOIN MaterialMst mm On mm.pRowID = DtlItm.BaseMatID " & _
                " LEFT JOIN GenMst GenProd On GenProd.pGenRowID = DtlItm.ProdID " & _
                " LEFT JOIN GenMst GenProdSubCatg On GenProdSubCatg.pGenRowID = GenProd.chrVal3 " & _
                " LEFT JOIN GenMst GenProdCatg On GenProdCatg.pGenRowID = GenProdSubCatg.chrVal1 " & _
                "    " & strJoinON & "   " & sPOJoin & " " & _
                " WHERE 1=1 " & strAddOnWhere & " ##WHERE## "
        End If
        ' ------------------------------------------------------------------

        ' -- Load PO T n A into Activity Columns ---------------------------
        If Trim(sActivityIds) = "" Then Exit Sub
        strTnAQry = " SELECT POItemHdr.POID As _H_POID, POTnA.pRowID As POTnARowID, POItemDtl.pRowID As _H_DtlID, " & _
            " POItemDtl.ItemID As _H_ItemID, ISNULL(gdAct.chrVal2,'') As ColorConfig, " & _
            " POTnA.ActivityID, gdAct.numVal3 as ActivityType, gdAct.numVal6 as ActivityStage,  " & _
            " POTnA.ActualDt As ACT, POTnA.StartActualDt As StartACT, " & _
            " Convert(int, PoTnA.JointResponsibilityID) As JointResponsibilityID, " & _
            " POTnA.EstimatedDt As TGT, POTnA.StartEstimatedDt As StartTGT, " & _
            " POTnA.PlanDt As PLN, POTnA.SubTeamMemberID, ISNULL(sd.UserName,'') As STM, "

        If dtUserColumnName.Select("Substring(FieldName,1,4)='TRC_'").Length > 0 Then
            strTnAQry &= " TRC = ISNULL((SELECT COUNT(*) FROM POTnATargetRevision POTnAHistory Where POTnAHistory.POTnAID = POTnA.pRowID AND POTnAHistory.recStatus = 0),0), "
        End If

        If dtUserColumnName.Select("Substring(FieldName,1,4)='TRL_'").Length > 0 Then
            strTnAQry &= " Replace([dbo].[POTnARevisionLog] (POTnA.pRowID,0), ')SEP(','<br/>') As TRL, "
        End If

        If dtUserColumnName.Select("Substring(FieldName,1,4)='AFC_'").Length > 0 Then
            strTnAQry &= " AFC = ISNULL((SELECT COUNT(*) FROM POTnATargetRevision POTnAHistory Where POTnAHistory.POTnAID = POTnA.pRowID AND POTnAHistory.recStatus = 1),0), "
        End If

        If dtUserColumnName.Select("Substring(FieldName,1,4)='AFL_'").Length > 0 Then
            strTnAQry &= " Replace([dbo].[POTnARevisionLog] (POTnA.pRowID,1), ')SEP(','<br/>') As AFL, "
        End If

        If dtUserColumnName.Select("Substring(FieldName,1,7)='INSPDT_'").Length > 0 Then
            strTnAQry &= " ( SELECT TOP 1 QRHdr.InspectionDt From QRPOItemDtl QRItem " & _
                       " INNER JOIN QRPOItemHdr on QRPOItemHdr.pRowID = QRItem.QRPOItemHdrID " & _
                       " INNER JOIN QRFeedbackHdr QRHdr on QRHdr.pRowID = QRPOItemHdr.QRHdrID " & _
                       " WHERE QRItem.POItemDtlRowID = POTnA.POItemDtlRowID AND QRHdr.ActivityID = POTnA.ActivityID " & _
                       " ORDER BY QRHdr.InspectionDt DESC ) As INSPDT, "
        End If

        If dtUserColumnName.Select("Substring(FieldName,1,9)='INSPSTAT_'").Length > 0 Then
            strTnAQry &= " ISNULL((SELECT TOP 1 ISNULL(sysStatus.MainDescr,'') " & _
                       " From QRPOItemDtl QRItem " & _
                       " INNER JOIN QRPOItemHdr on QRPOItemHdr.pRowID = QRItem.QRPOItemHdrID " & _
                       " INNER JOIN QRFeedbackHdr QRHdr on QRHdr.pRowID = QRPOItemHdr.QRHdrID " & _
                       " INNER JOIN sysdata22 sysStatus On sysStatus.GenID = '36' And CONVERT(INT, sysStatus.MainID) = CONVERT(INT, QRHdr.Status) " & _
                       " WHERE QRItem.POItemDtlRowID = POTnA.POItemDtlRowID " & _
                       "       AND QRHdr.ActivityID = POTnA.ActivityID " & _
                       " ORDER BY QRHdr.InspectionDt Desc), '') As INSPSTAT, "
        End If

        strTnAQry &= " ISNULL(POTnA.ProdQty,0) As ProdQty, ISNULL(POTna.Remarks,'') As Remarks " & _
            " FROM POTnA " & _
            " INNER JOIN POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
            " INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
            " INNER JOIN GenMst gdAct on gdAct.GenID = '045' And gdAct.recEnable = 1 And gdAct.pGenRowID = POTnA.ActivityID " & _
            " LEFT JOIN SubTeamDetail sd on sd.pRowID = POTnA.SubTeamMemberID " & _
            " WHERE POTnA.ActivityID in (" & Trim(sActivityIds) & ") ##WHERE## " & _
            " ORDER BY POItemDtl.pRowID "
        ' ------------------------------------------------------------------
    End Sub

    Private Function GetAdditionalCriteria() As String
        Dim strSql, strValue, strValue1 As String
        strSql = "" : strJoinON = ""
        If Val(arrParamString(23)) <> 49 Then
            strSql &= " AND " & MISReportFx.POFxn.GetUserInPOTeamCount(, , MISReportFx.ContactType, MISReportFx.UserID, MISReportFx.IsSrMgmt, MISReportFx.ContactID, MISReportFx.AssoContactID) & " > 0 "
            strSql &= " AND ISNULL(POHdr.MRTeam,'') <> '' "
        End If

        ' -- PO Types --------------------------------------------
        If Val(arrParamString(22)) > 0 Then
            If Val(arrParamString(22)) < 20 Then
                strSql &= " And Convert(int, POHdr.POType) < 20 "
            Else
                strSql &= " And Convert(int, POHdr.POType) = " & Val(arrParamString(22)) & " "
            End If
        End If

        strSql &= " And Convert(int, POHdr.POType) < 50 "
        If Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then
            strSql &= " And Convert(int, POHdr.POType) in (" & Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) & ") "
        End If
        ' -- End - PO Types --------------------------------------

        ' == Advance Search ==============================================================================
        ' ------ Activity Filter ---------------------------------
        strValue = " POItemDtl.pRowID IN (SELECT TnA.POItemDtlRowID FROM POTnA TnA WHERE TnA.POItemDtlRowID = POItemDtl.pRowID ##WHERE##) "
        strSql &= MISReportFx.POFxn.GetActivityCriteriaFilter(arrParamString(20), strValue, Val(arrParamString(31)))
        ' ------ End Activity Filter ----------------------------

        ' -- Period ----------------------------------------------
        Select Case Val(arrParamString(24))
            Case 1, 2, 98, 99           ' 1 - Receiving Period; 2 - Buyer PO Date; 98 - Date of Modified; 99 - Date of Creation
                strValue = IIf(Val(arrParamString(24)) = 99, "recAddDt", IIf(Val(arrParamString(24)) = 98, "recDt", IIf(Val(arrParamString(24)) = 2, "BuyerPODt", "ReciptDate")))
                strSql &= " And POHdr." & strValue & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    " And DateAdd(d, -1, POHdr." & strValue & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "

            Case 82, 87                 ' 82 - PI Sent ON; 87 - LC Receipt ON
                strValue = IIf(Val(arrParamString(24)) = 87, "LCReceivedON", "PISentON")
                strSql &= " And POHdr." & strValue & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    " And DateAdd(d, -1, POHdr." & strValue & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "

            Case 11, 12, 13, 14, 15, 17, 18, 19
                If Val(arrParamString(24)) = 19 Then        ' 19 - Ship Date
                    strValue = "POItemHdr.ShipDt"
                ElseIf Val(arrParamString(24)) = 18 Then    ' 18 - Shipment Target Date
                    strValue = "ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt)"
                ElseIf Val(arrParamString(24)) = 17 Then    ' 17 - ETD
                    If blnShowCommercialInfo Then
                        strValue = "ISNULL(POItemHdr.ETD,ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt))"
                    Else
                        strValue = "ISNULL(POItemHdr.ETD,ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt)))"
                    End If
                ElseIf Val(arrParamString(24)) = 15 Then    ' 15 - Latest Delivery Date
                    If blnShowCommercialInfo Then
                        strValue = "ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)"
                    Else
                        strValue = "ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt))"
                    End If
                ElseIf Val(arrParamString(24)) = 14 Then    ' 14 - Ext. Delivery Date
                    strValue = "POItemHdr.ExtendedDt"
                ElseIf Val(arrParamString(24)) = 13 Then    ' 13 - Ex-Factory
                    strValue = "POItemHdr.ExFactory"
                ElseIf Val(arrParamString(24)) = 12 Then    ' 12 - Confirmed for
                    strValue = "POItemHdr.ConfirmDelDt"
                Else                                        ' 11 - Delivery Date
                    strValue = "POItemHdr.DeliveryDt"
                End If
                strSql &= " And " & strValue & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    "       And DateAdd(d, -1, " & strValue & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "

            Case 6, 7, 9                   ' 6 - TnA Start Date; 7 - TnA End Date; 9 - TnA Generation Date
                strValue = IIf(Val(arrParamString(24)) = 6, "StartDt", IIf(Val(arrParamString(24)) = 7, "EndDt", "TnAAddDt"))
                strSql &= " And POItemDtl." & strValue & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    "       And DateAdd(d, -1, POItemDtl." & strValue & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "

            Case 16                     ' 16 - Shipment Planned for
                strSql &= " And POItemHdr.pRowID IN (SELECT vslItm.POItemHdrRowID FROM VesselPOItemDtl vslItm " & _
                    " INNER JOIN VesselHeader vsl on vsl.pRowID = vslItm.VesselHdrID " & _
                    " WHERE vslItm.POItemHdrRowID = POItemHdr.pRowID " & _
                    "     And vsl.ETD >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    "     And DateAdd(d, -1, vsl.ETD) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " " & _
                    " ) "

            Case 26, 27, 29                    ' 26 - TnA Start Date; 27 - TnA End Date; 29 - TnA Generation Date
                strValue = IIf(Val(arrParamString(24)) = 26, "StartDt", IIf(Val(arrParamString(24)) = 27, "EndDt", "TnAAddDt"))
                strSql &= " And POItemHdr.pRowID IN (SELECT POItemDtl.POItemHdrID FROM POItemDtl " & _
                    "   WHERE POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                    "       And POItemDtl." & strValue & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    "       And DateAdd(d, -1, POItemDtl." & strValue & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " " & _
                    "   ) "

            Case 30, 31, 32, 33, 34, 50, 51, 52, 53                     ' Activity Target/Actual: 30/50 - Any Activity; 31/51 - Inline; 32/52 - Mid; 33/53 - Final
                strValue = "" : strValue1 = ""
                If Val(arrParamString(24)) < 50 Then
                    strValue = IIf(Val(arrParamString(31)) > 1, "ISNULL(POTnA.PlanDt,POTnA.EstimatedDt)", IIf(Val(arrParamString(31)) > 0, "POTnA.PlanDt", "POTnA.EstimatedDt"))
                    strValue1 &= " And POTnA.ActualDt is null " & IIf(Val(arrParamString(31)) = 1, " AND POTnA.PlanDt is not null ", "")
                Else
                    strValue = "ISNULL(POTnA.ActualDt,POTnA.StartActualDt)"
                End If

                If InStr("--30--50--", Val(arrParamString(24))) > 0 Then
                    strValue1 &= MISReportFx.FrontObject.GetMultiSelectionHelp("POTnA.ActivityID", arrParamString(111))
                ElseIf InStr("--31--51--", Val(arrParamString(24))) > 0 Then
                    strValue1 &= " And POTnA.ActivityID = 'SYS0000001' "
                ElseIf InStr("--32--52--", Val(arrParamString(24))) > 0 Then
                    strValue1 &= " And POTnA.ActivityID = 'SYS0000002' "
                ElseIf InStr("--33--53--", Val(arrParamString(24))) > 0 Then
                    strValue1 &= " And POTnA.ActivityID = 'SYS0000003' "
                End If

                strSql &= " And POItemDtl.pRowID IN (SELECT POTnA.POItemDtlRowID From POTnA " & _
                    "   Where POTnA.POItemDtlRowID = POItemDtl.pRowID " & _
                    "       And " & strValue & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    "       And DateAdd(d, -1, " & strValue & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " " & _
                    "       " & strValue1 & " " & _
                    "   ) "
            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Period ----------------------------------------

        ' -- Order Type ------------------------------------------
        If Val(arrParamString(25)) > 0 Then strSql &= " AND POHdr.OrderType = " & (Val(arrParamString(25)) - 1) & " "
        ' -- End - Order Type ------------------------------------

        ' -- Order Status ----------------------------------------
        Select Case Val(arrParamString(26))
            Case 0                  ' 0 - Open or On Hold
                strSql &= " And Convert(int,POHdr.Status) in (0,20,70) And Convert(int,POItemHdr.Status) in (0,20)  "
            Case 11                  ' 11 - Open Only
                strSql &= " And Convert(int,POHdr.Status) in (0,70) And Convert(int,POItemHdr.Status) in (0)  "
            Case 20                 ' 20 - Hold
                strSql &= " And ( ( Convert(int,POHdr.Status) in (20) And ISNULL(POItemHdr.Status,0) in (0,20) ) Or ( Convert(int,POHdr.Status) in (0,20,70) And ISNULL(POItemHdr.Status,0) = 20) ) "
            Case 10                 ' 10 - Pending to Approve
                If IsPOApprovalEnabled Then strSql &= " And ( Convert(int,POHdr.Status) in (0) And ISNULL(POItemHdr.Status,0) in (0,20) ) "
            Case 70                 ' 70 - Approved
                If IsPOApprovalEnabled Then strSql &= " And ( Convert(int,POHdr.Status) in (70) And ISNULL(POItemHdr.Status,0) in (0,20) ) "

            Case 50                  ' 50 - Cancelled
                strSql &= " And ((POHdr.Status = '50' And ISNULL(POItemHdr.Status,0) <> 65) Or ISNULL(POItemHdr.Status,0) = 50) "
            Case 65                  ' 65 - Closed
                strSql &= " And ( (POHdr.Status = '65' And ISNULL(POItemHdr.Status,0) <> 50) Or ISNULL(POItemHdr.Status,0) = 65) "

            Case 97                  ' 97 - Open POos
                strSql &= " And Convert(int,POHdr.Status) in (0,20,70) AND ISNULL(POItemHdr.Status,0) in (0,20) AND ISNULL(POItemHdr.Qty,0) > ISNULL(POItemHdr.ShippedQty,0) "
            Case 98                  ' 98 - Business (Open, Shipped, Hold), i.e., Shipped + Balance to Ship > 0
                strSql &= " And ( ISNULL(POItemHdr.ShippedQty,0) > 0 " & _
                    "                   Or ( " & _
                    "                           Convert(int,POHdr.Status) in (0,20,70) And ISNULL(POItemHdr.Status,0) in (0,20) " & _
                    "                               And ISNULL(POItemHdr.Qty,0) >= ISNULL(POItemHdr.ShippedQty,0) " & _
                    "                       ) " & _
                    "           ) "

            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Order Status ----------------------------------

        ' -- Ship Status -----------------------------------------
        Select Case Val(arrParamString(27))
            Case 1                      ' 1 - Not Shipped
                strSql &= " And ISNULL(POItemHdr.ShippedQty,0) <= 0 "

            Case 2                      ' 2 - Shipment Started
                strSql &= " And (ISNULL(POItemHdr.ShippedQty,0) > 0) "

            Case 3                      ' 3 - Part Shipped
                strSql &= " And ( Convert(int,POHdr.Status) in (0,20,70) And ISNULL(POItemHdr.Status,0) in (0,20) ) " & _
                    " And ISNULL(POItemHdr.ShippedQty,0) > 0 And ISNULL(POItemHdr.ShippedQty,0) < ISNULL(POItemHdr.Qty,0) "

            Case 4                      ' 4 - Balance to Ship
                strSql &= " And ( Convert(int,POHdr.Status) in (0,20,70) And ISNULL(POItemHdr.Status,0) in (0,20) ) " & _
                    " And ISNULL(POItemHdr.ShippedQty,0) < ISNULL(POItemHdr.Qty,0) "

            Case 7                      ' 7 - Short Shipped
                strSql &= " And ( Convert(int,POHdr.Status) in (50,65) Or ISNULL(POItemHdr.Status,0) in (50,65) ) " & _
                    " And ISNULL(POItemHdr.ShippedQty,0) > 0 And ISNULL(POItemHdr.ShippedQty,0) < ISNULL(POItemHdr.Qty,0) "

            Case 9                      ' 9 - Fully Shipped
                strSql &= " And (ISNULL(POItemHdr.ShippedQty,0) > 0) And (ISNULL(POItemHdr.ShippedQty,0) >= ISNULL(POItemHdr.Qty,0) Or (ISNULL(POItemHdr.ShippedQty,0) > 0 And ( Convert(int,POHdr.Status) in (50,65) Or ISNULL(POItemHdr.Status,0) in (50,65) ) ) ) "
            Case Else                   ' ALL
                ' DO Nothing
        End Select
        ' -- End - Ship Status -----------------------------------

        ' -- Order Action ----------------------------------------
        Select Case Val(arrParamString(23))
            Case 81, 82                 ' 81 - PI Not Sent; 82 - PI Sent
                strSql &= " And POHdr.PISentOn is " & IIf(Val(arrParamString(23)) = 82, "not", "") & " Null "
            Case 86, 87                 ' 86 - LC not Received; 87 - LC Received
                strSql &= " And POHdr.LCReceivedOn is " & IIf(Val(arrParamString(23)) = 87, "not", "") & " Null "
            Case 85                     ' 85 - PI Sent, but LC not Received
                strSql &= " AND ISNULL(POHdr.LCNotRequired,0) < 1 AND POHdr.PISentOn IS NOT NULL AND POHdr.LCReceivedOn IS NULL "

            Case 80        ' 80 - Less Shipment Days Allowed
                strSql &= "  AND ISNULL(DateDiff(d, POItemDtl.StartDt, POItemDtl.EndDt),0) > 0 AND ISNULL(DateDiff(d, POItemDtl.StartDt, POItemDtl.EndDt),0) < ISNULL(TnAMst.CalenderDays,0) "

            Case 49        ' Pending to Allocate
                strSql &= " And POHdr.MRTeam is null "

            Case 41, 42              ' 41 - T & A not made; 42 - Me as Owner
                strSql &= " And POItemDtl.pRowID NOT IN (SELECT POTnA.POItemDtlRowID From POTnA " & _
                    "                   Where POTnA.POItemDtlRowID = POItemDtl.pRowID) "
                If Val(arrParamString(23)) = 42 Then strSql &= " And " & MISReportFx.POFxn.GetUserInPOTeamCount(Val(MISReportFx.CommonFxn.Company.Company.Item("POTnAOwner")), , MISReportFx.ContactType, MISReportFx.UserID, MISReportFx.IsSrMgmt, MISReportFx.ContactID, MISReportFx.AssoContactID) & " > 0 "

            Case 44                  ' 44 - POs not Confirmed
                strSql &= " And POItemHdr.ConfirmDelDt IS NULL "

            Case 36, 37              ' 36 - T&A is planned beyond End Date; 37 - T&A is planned beyond Latest Delivery Date
                strValue = IIf(Val(arrParamString(23)) = 37, "ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)", "POItemDtl.EndDt")
                strSql &= " And POItemDtl.pRowID NOT IN (SELECT POTnA.POItemDtlRowID From POTnA " & _
                    "                   Where POTnA.POItemDtlRowID = POItemDtl.pRowID" & _
                    "                       AND POTnA.PlanDt is not null AND DATEDIFF(dd, " & strValue & ", POTnA.PlanDt) > 0 " & _
                    "                   ) "

            Case 46, 47              ' 46 - POs having Material missing; 47 -POs having Less Material defined
                strValue = " (SELECT COUNT(*) From ItemCostsheet itmBOM Where itmBOM.ItemID = DtlItm.pRowID And itmBOM.ComponentType = 1) "
                If Val(arrParamString(23)) = 47 Then
                    strSql &= " And " & strValue & " < ISNULL(GenProd.numVal5,0) "
                Else
                    strSql &= " And " & strValue & " < 1 "
                End If

            Case 51, 52, 53, 56                     ' 50 - Any Activity; 51 - Inline; 52 - Mid; 53 - Final; 56 - Activity Not done
                If InStr("--31--51--", Val(arrParamString(23))) > 0 Then
                    strValue1 = " And POTnA.ActivityID = 'SYS0000001' "
                ElseIf InStr("--32--52--", Val(arrParamString(23))) > 0 Then
                    strValue1 = " And POTnA.ActivityID = 'SYS0000002' "
                ElseIf InStr("--33--53--", Val(arrParamString(23))) > 0 Then
                    strValue1 = " And POTnA.ActivityID = 'SYS0000003' "
                Else
                    strValue1 = ""
                End If

                strSql &= " And POItemDtl.pRowID in (Select POTnA.POItemDtlRowID From POTnA " & _
                    "   Where POTnA.POItemDtlRowID = POItemDtl.pRowID " & _
                    "       And POTnA.ActualDt is null " & _
                    "       " & strValue1 & " " & _
                    "   ) "

            Case 31, 32                     ' 31 - Comments Unread, 32- Have Comments
                strValue = " SELECT cp1.pRowID, cp1.ContextType, cp1.ContextID " & _
                    " From Comment cp1 " & _
                    " Where cp1.ContextType = '51' " & _
                    " UNION " & _
                    " Select cp2.pRowID, cp2.ContextType, POItemHdr.POID as ContextID " & _
                    " From Comment cp2 " & _
                    " Inner Join POItemHdr on POItemHdr.pRowID = cp2.ContextID " & _
                    " Where cp2.ContextType = '52' " & _
                    " UNION " & _
                    " Select cp3.pRowID, cp3.ContextType, POItemHdr.POID as ContextID " & _
                    " From Comment cp3 " & _
                    " Inner Join POTnA on POTnA.pRowID = cp3.ContextID " & _
                    " Inner Join POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
                    " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                    " Where cp3.ContextType = '41' "

                strSql &= " AND (SELECT COUNT(*) from (" & strValue & ") c1 " & _
                    "               Where c1.ContextID = POHdr.pRowID "
                If Val(arrParamString(23)) = 31 Then
                    strSql &= " /* Comment Not Read by User */ " & _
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
                strSql &= "           ) > 0 "

            Case 60, 65                               ' 60 - PO Ready for Invoicing, 65 - Final Inspection Done, yet not shipped    
                strSql &= " And POItemHdr.pRowID IN (SELECT tbl.POItemHdrID " & _
                    "           From (" & MISReportFx.POFxn.GetShippablePOView(False, True) & ") tbl " & _
                    "           Where tbl.POItemHdrID = POItemHdr.pRowID) "
                If Val(arrParamString(23)) = 65 Then strSql &= " AND POItemHdr.ShipDt IS NULL "

            Case 61, 62, 63, 66                    ' 61 - Invoice not made; 62 - Invoice made, but MR Approval pending; 63 - Invoice not Ready; 66 - Invoice Ready, but not Loaded
                strValue = "" : strValue1 = ""
                If Val(arrParamString(23)) = 62 Then            ' 62 - Invoice made, but MR Approval pending
                    strValue = " And inv.MRApproval is null "
                ElseIf Val(arrParamString(23)) = 63 Then        ' 63 - Invoice not Ready
                    strValue = " And invH.Status <> '20' "
                ElseIf Val(arrParamString(23)) = 66 Then        ' 66 - Invoice Ready, but not Loaded 
                    strValue = " And invH.Status = '20' And invH.AWBNo is null "
                End If
                strSql &= " And POItemHdr.pRowID " & IIf(Val(arrParamString(23)) = 61, "not", "") & " in " & _
                    "           ( Select inv.POItemHdrID From InvoicePODtl inv " & _
                    "                   Inner Join InvoiceHdr invH on invH.pRowID = inv.InvHdrID And InvH.Status <> '50' " & _
                    "                   Where inv.POItemHdrID = POItemHdr.pRowID " & strValue & " " & _
                    "           ) "

            Case 71, 79             ' 71 - Invoice Loaded, but not Shipped; 79 - Invoice Shipped
                strSql &= " And POItemHdr.pRowID in " & _
                    "           ( SELECT inv.POItemHdrID From InvoicePODtl inv " & _
                    "                   Inner Join InvoiceHdr invH on invH.pRowID = inv.InvHdrID And InvH.Status = '20' " & _
                    "                   Inner Join VesselAWBDtl awb on awb.pRowID = invH.AWBNo " & _
                    "                   Inner Join VesselHeader vsl on vsl.pRowID = awb.VesselHdrID " & _
                    "                   Where inv.POItemHdrID = POItemHdr.pRowID " & _
                    "                       And vsl.ActETD is " & IIf(Val(arrParamString(23)) = 79, "not", "") & " null   " & _
                    "           ) "

            Case 78        ' 78 - Intial Consolidation not done
                strSql &= " And POItemHdr.pRowID NOT IN (SELECT vslItm.POItemHdrRowID From VesselPOItemDtl vslItm " & _
                    "                   Where vslItm.POItemHdrRowID = POItemHdr.pRowID) "
            Case 90, 91, 92, 93, 94, 95        ' T & A Can Not Generate (90 - All; 91 - Team(s) is missing; 92 - ConfirmDelDt is missing; 93 - ExFactory is missing; 94 - Production Route is missing; 95 - Material is missing )
                strSql &= " AND ISNULL(dbo.GetPOTnAMessage(POItemDtl.pRowID, " & (Val(arrParamString(23)) - 90) & "),'') <> '' "

            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Order Status ----------------------------------

        ' -- PO Level --------------------------------------------
        If Trim(arrParamString(28)) <> "" Then
            strSql &= " And POHdr.POLevelID = '" & Trim(arrParamString(28)) & "' "
        End If
        ' -- End - PO Level --------------------------------------

        ' -- Project Name-----------------------------------------
        If Trim(arrParamString(34)) <> "" Then
            strSql &= " And POHdr.ProjectName = '" & Trim(arrParamString(34)) & "' "
        End If
        ' -- End - Project Name------------------------------------

        ' -- Color Code  --------------------------------------------
        If Val(arrParamString(29)) > 0 Then
            strSql &= " And POHdr.ColorID = " & (Val(arrParamString(29)) - 1) & " "
        End If
        ' -- End - Color Code --------------------------------------

        ' -- Search ----------------------------------------------
        If Trim(arrParamString(46)) <> "" Then
            strValue = Trim(arrParamString(46))
            Select Case Val(arrParamString(30))
                Case 11             ' 11 - PO
                    strJoinON &= " Left Join GenMst GenSea On GenSea.pGenRowID = POHdr.SeasonID " & _
                        " Left Join GenMst GenC On GenC.pGenRowID = POHdr.CurrencyID " & _
                        " Left Join GenMst GenP On GenP.pGenRowID = POHdr.PriceTermID " & _
                        " Left Join GenMst GenPay On GenPay.pGenRowID = POHdr.PaymentID " & _
                        " Left Join GenMst GenCVen On GenCVen.pGenRowID = POHdr.PurCurrencyID " & _
                        " Left Join GenMst GenPayVen On GenPayVen.pGenRowID = POHdr.PurPaymentID " & _
                        " Left Join GenMst GenS On GenS.pGenRowID = POHdr.ShipmentTerms " & _
                        " Left Join UserMaster um On um.pUserID = POHdr.recUser "

                    strSql &= " And (POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(POHdr.FileNumber,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POHdr.pRowID like '%" & Replace(MISReportFx.FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                        " Or ISNULL(GenSea.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenSea.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenC.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenP.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenP.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenPay.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenPay.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenCVen.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenCVen.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenPayVen.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenPayVen.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenS.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenS.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(um.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "   ) "

                Case 12             ' 12 - Customer
                    strJoinON = " Left Join AssoContact AssoBuy On AssoBuy.pRowID = POHdr.BuyerID " & _
                        " LEFT JOIN vwAssoDepartment AssoDept on AssoDept.AssoID = POHdr.CustomerID and AssoDept.pRowID = POHdr.DeptID "

                    strSql &= " And (ISNULL(Cust.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(AssoBuy.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(AssoDept.Department,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "   ) "

                Case 13             ' 13 - Vendor
                    strJoinON = " Left Join AssoContact Mer On Mer.pRowID = POHdr.MerchID "
                    strSql &= " And (ISNULL(Ven.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(Mer.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "   ) "

                Case 14             ' 14 - Team
                    strJoinON = " Left Join UserMaster teamCo On teamCo.pUserID = team.COUserID " & _
                        " Left Join SubTeamHeader umMR on umMR.pRowID = POHdr.MRTeam " & _
                        " Left Join SubTeamHeader umQR on umQR.pRowID = POHdr.QRID " & _
                        " Left Join SubTeamHeader umLR on umLR.pRowID = POHdr.LRID " & _
                        " Left Join SubTeamHeader umQPA on umQPA.pRowID = POHdr.QPAID "

                    strSql &= " And (ISNULL(Team.TeamDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(teamCo.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(umMR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(umQR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(umLR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(umQPA.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "   ) "

                Case 16             ' 16 - Company
                    strJoinON = " LEFT JOIN AssoHeader co On co.pRowID = POHdr.CompanyID "
                    strSql &= " And (ISNULL(co.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' ) "

                Case 21             ' 21 - Item
                    strSql &= " And ( POItemHdr.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POItemHdr.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POItemHdr.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POItemHdr.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POItemHdr.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POItemHdr.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(HdrItm.ItemNo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(HdrItm.ItemNo,'') like '%" & Replace(MISReportFx.FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                        " Or ISNULL(HdrItm.ItemDescr,'') like '%" & Replace(MISReportFx.FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                        " Or ISNULL(gdHdrClr.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or DtlItm.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or DtlItm.ItemNo like '%" & Replace(MISReportFx.FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                        " Or DtlItm.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(gdDtlClr.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenProd.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenProdSubCatg.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenProdCatg.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "   ) "

                Case 22             ' 22 - Voyage
                    strJoinON = " Left join GenMst GenShip On GenShip.pGenRowID = POItemHdr.ShipModeID " & _
                        " Left join GenMst GenPortL On GenPortL.pGenRowID = POItemHdr.PortOfLoadingID " & _
                        " Left join GenMst GenPortD On GenPortD.pGenRowID = POItemHdr.PortOfDischargeID "

                    strSql &= " And ( POItemHdr.Destination like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenShip.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenShip.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenPortL.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenPortL.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenPortD.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenPortD.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "   ) "

                Case 24             ' 24 - Packing
                    strSql &= " And ( lTrim(RTrim(lTrim(RTrim(ISNULL(POItemHdr.BarCodeCaption,''))) +' '+ lTrim(RTrim(ISNULL(POItemHdr.UPCNo,''))))) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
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
                    strJoinON &= " Left Join GenMst GenSea On GenSea.pGenRowID = POHdr.SeasonID " & _
                        " Left Join GenMst GenC On GenC.pGenRowID = POHdr.CurrencyID " & _
                        " Left Join GenMst GenP On GenP.pGenRowID = POHdr.PriceTermID " & _
                        " Left Join GenMst GenPay On GenPay.pGenRowID = POHdr.PaymentID " & _
                        " Left Join GenMst GenCVen On GenCVen.pGenRowID = POHdr.PurCurrencyID " & _
                        " Left Join GenMst GenPayVen On GenPayVen.pGenRowID = POHdr.PurPaymentID " & _
                        " Left Join GenMst GenS On GenS.pGenRowID = POHdr.ShipmentTerms " & _
                        " " & _
                        " Left Join UserMaster um On um.pUserID = POHdr.recUser " & _
                        " Left Join UserMaster teamCo On teamCo.pUserID = team.COUserID " & _
                        " Left Join SubTeamHeader umMR on umMR.pRowID = POHdr.MRTeam " & _
                        " Left Join SubTeamHeader umQR on umQR.pRowID = POHdr.QRID " & _
                        " Left Join SubTeamHeader umLR on umLR.pRowID = POHdr.LRID " & _
                        " Left Join SubTeamHeader umQPA on umQPA.pRowID = POHdr.QPAID " & _
                        " " & _
                        " Left join GenMst GenShip On GenShip.pGenRowID = POItemHdr.ShipModeID " & _
                        " Left join GenMst GenPortL On GenPortL.pGenRowID = POItemHdr.PortOfLoadingID " & _
                        " Left join GenMst GenPortD On GenPortD.pGenRowID = POItemHdr.PortOfDischargeID  "

                    strSql &= " And (POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(POHdr.FileNumber,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POHdr.pRowID like '%" & Replace(MISReportFx.FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                        " " & _
                        " Or POItemHdr.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POItemHdr.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POItemHdr.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POItemHdr.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POItemHdr.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POItemHdr.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(HdrItm.ItemNo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(HdrItm.ItemNo,'') like '%" & Replace(MISReportFx.FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                        " Or ISNULL(HdrItm.ItemDescr,'') like '%" & Replace(MISReportFx.FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                        " Or DtlItm.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or DtlItm.ItemNo like '%" & Replace(MISReportFx.FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                        " Or DtlItm.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " " & _
                        " Or ISNULL(GenSea.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenSea.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenC.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenP.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenP.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenPay.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenPay.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenCVen.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenCVen.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenPayVen.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenPayVen.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenS.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenS.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " " & _
                        " Or ISNULL(um.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(Team.TeamDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(teamCo.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(umMR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(umQR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(umLR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(umQPA.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(gdHdrClr.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(gdDtlClr.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " " & _
                        " Or ISNULL(GenShip.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenShip.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenPortL.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenPortL.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenPortD.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenPortD.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " " & _
                        " Or POItemHdr.Destination like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenProd.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenProdSubCatg.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenProdCatg.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " " & _
                        " Or LTrim(RTrim(lTrim(RTrim(ISNULL(POItemHdr.BarCodeCaption,''))) +' '+ lTrim(RTrim(ISNULL(POItemHdr.UPCNo,''))))) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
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
            End Select
        End If
        ' -- End - Search ----------------------------------------

        ' -- Item - New / Repeat ---------------------------------
        If Val(arrParamString(32)) > 0 Then
            strSql &= " And (Case When POItemHdr.ItemRepeat IS NOT NULL Then POItemHdr.ItemRepeat Else dbo.IsSKURepeat(POItemHdr.pRowID) End) " & IIf(Val(arrParamString(32)) = 1, " < 1", " > 0") & " "
        End If
        ' -- End - Item - New / Repeat ---------------------------

        ' -- Item Visibility -------------------------------------
        If Val(arrParamString(33)) > 0 Then strSql &= " And ISNULL(POItemHdr.HotStatus,0) =  " & (Val(arrParamString(33)) - 1) & " "
        ' -- End - Item Visibility -------------------------------

        ' -- Day Slab --------------------------------------------
        ' If Trim(arrParamString(58)) <> "" Then strSql &= POTracking217_DaySlabFilter()
        ' -- End - Daye Slab -------------------------------------


        ' -- Selection Criteria ----------------------------------
        ' Customer; Buyer; Department; Customer Country
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CustomerID", Trim(arrParamString(81)))
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.BuyerID", Trim(arrParamString(83)))
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.DeptID", Trim(arrParamString(84)))
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(85)), "POHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.CustomerID And aAddr.AddrType = '01'  ##WHERE## )")


        ' Vendor; Vendor Contact; Vendor Country; Vendor Zone
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.VendorID", Trim(arrParamString(82)))
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MerchID", Trim(arrParamString(86)))
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(87)), "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE## )")
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.ZoneID", Trim(arrParamString(88)), "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE## )")

        ' Product Category
        strValue = " DtlItm.ProdID in (SELECT GenProd.pGenRowID From GenMst GenProd " & _
            " LEFT JOIN GenMst GenProdSubCatg On GenProdSubCatg.pGenRowID = GenProd.chrVal3 " & _
            " WHERE GenProd.pGenRowID = DtlItm.ProdID ##WHERE##) "
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("GenProdSubCatg.chrVal1", Trim(arrParamString(89)))

        ' Product Sub Category
        strValue = " DtlItm.ProdID in (SELECT GenProd.pGenRowID From GenMst GenProd " & _
            " WHERE GenProd.pGenRowID = DtlItm.ProdID ##WHERE##) "
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("GenProd.chrVal3", Trim(arrParamString(90)))

        ' Product
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("DtlItm.ProdID", Trim(arrParamString(91)))

        ' Team; MR; QR; LR; QPA
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.TeamID", Trim(arrParamString(92)))
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MRTeam", Trim(arrParamString(93)))
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.QRID", Trim(arrParamString(94)))
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.LRID", Trim(arrParamString(95)))
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.QPAID", Trim(arrParamString(96)))

        ' Season; Currency; Price Term; Payment Term; Shipment Term
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.SeasonID", Trim(arrParamString(97)))
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CurrencyID", Trim(arrParamString(98)))
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.PriceTermID", Trim(arrParamString(99)))
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.PaymentID", Trim(arrParamString(100)))
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.ShipmentTerms", Trim(arrParamString(101)))

        ' Base Material Category      
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("mm.CategoryID", Trim(arrParamString(102)), "POItemDtl.ItemID in (SELECT im.ItemID From vwItemMstMaterials im " & _
            " Inner Join MaterialMst mm On mm.pRowID = im.MaterialID " & _
            " Where im.ItemID = POItemDtl.ItemID ##WHERE## )")

        ' Base Material    
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("im.MaterialID", Trim(arrParamString(103)), "POItemDtl.ItemID in (SELECT im.ItemID From vwItemMstMaterials im " & _
            " Where im.ItemID = POItemDtl.ItemID ##WHERE## )")

        ' Production Route
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("DtlItm.TnAID", Trim(arrParamString(104)))

        ' Composition
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("DtlItm.ComposID", Trim(arrParamString(105)))

        ' Quota Category
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("DtlItm.QCatgID", Trim(arrParamString(106)))

        ' Ship Via; Port of Loading; Port of Discharge
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.ShipModeID", Trim(arrParamString(107)))
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfLoadingID", Trim(arrParamString(108)))
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfDischargeID", Trim(arrParamString(109)))

        ' Project Name
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.ProjectName", Trim(arrParamString(110)))

        ' Activity
        strValue = " POItemDtl.pRowID in (Select TnA.POItemDtlRowID From POTnA TnA " & _
            " WHERE TnA.POItemDtlRowID = POItemDtl.pRowID ##WHERE##) "
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("TnA.ActivityID", arrParamString(111), strValue)

        ' Team Coordinator
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("Team.CoUserID", arrParamString(112))

        ' Theme
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("DtlItm.ThemeID", Trim(arrParamString(113)))

        ' Size Group
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("ISNULL(POItemHdr.SizeGroupID, DtlItm.SizeGroupID)", Trim(arrParamString(114)))

        ' Responsibility
        strValue = " POItemDtl.pRowID in (SELECT TnA.POItemDtlRowID FROM POTnA TnA " & _
            " INNER JOIN SubTeamHeader res ON res.pRowID = TnA.SubTeamID " & _
            " WHERE TnA.POItemDtlRowID = POItemDtl.pRowID ##WHERE##) "
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("res.HeadUserID", Trim(arrParamString(115)), strValue)

        ' Season + Part
        strSql &= MISReportFx.FrontObject.GetMultiSelectionHelp("ISNULL(POHdr.SeasonID, DtlItm.SeasonID) + ')SI(' + ISNULL(DtlItm.IntroCode2,'')", Trim(arrParamString(116)))
        ' -- End - Selection Criteria ----------------------------
        ' == End - Advance Search ======================================================================

        Return strSql
    End Function

    Private Function GetSelectedActivityList(ByVal strColumnNoPrefix As String) As String
        Dim iLoop As Integer
        Dim strValue, arrValue() As String
        Dim drAcivity() As DataRow

        drAcivity = dtUserColumnName.Select("ColumnNo like '" & Replace(Trim(strColumnNoPrefix), "'", "''") & "~%'")
        strValue = ""
        For iLoop = 0 To drAcivity.Length - 1
            arrValue = Trim(drAcivity(iLoop).Item("ColumnNo")).Split("~")
            If arrValue.Length > 1 And InStr(strValue, "'" & Trim(arrValue(1)) & "'") < 1 Then
                strValue &= IIf(Trim(strValue) = "", "", ",") & "'" & Trim(arrValue(1)) & "'"
            End If
        Next
        Return strValue
    End Function
#End Region
End Class
