Imports Microsoft.VisualBasic
Imports System.Web.Mail
Imports System.Web
Imports System.Web.Configuration
Imports xls = DocumentFormat.OpenXml.Spreadsheet

Public Class POTrackingAdvanced
    Private MISReportFx As MISReports
    Private ds As DataSet
    Private openXMLCommon As OpenXMLCommon
    Private dtTemp, dtUserColumnName As DataTable
    Private strReportName, strFormatID, strAddOnWhere, strSelectedActivityList, arrParamString(), arrMoreParamInfo() As String
    Private blnShowCommercialInfo, IsPOApprovalEnabled As Boolean
    Private colIndex, rowIndex, styleIndex As Integer

    Public Sub New(ByVal objMISRep As MISReports)
        MISReportFx = objMISRep
        blnShowCommercialInfo = MISReportFx.CommonFxn.GetOption("301015011") Or Not MISReportFx.CommonFxn.GetOption("301015044")
        IsPOApprovalEnabled = Val(MISReportFx.CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0

        ' ---- Selection Criteria ------------------------------------------
        arrParamString = MISReportFx.SelectionCriteria.Split("|")
        If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)
        Dim intLoop As Integer
        For intLoop = 81 To 119
            If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                arrParamString(intLoop) = "'" & Replace(arrParamString(intLoop), ",", "','") & "'"
            End If
        Next
        ' ------------------------------------------------------------------

        ' ---- More Criteria -----------------------------------------------
        arrMoreParamInfo = MISReportFx.MoreCriteria.Split("|")
        If arrMoreParamInfo.Length < 10 Then ReDim Preserve arrMoreParamInfo(9)
        ' ------------------------------------------------------------------

        ' ---- Set Variables -----------------------------------------------
        strFormatID = Trim(arrParamString(39))
        ' ------------------------------------------------------------------

        ' -- Set Additional Filter Criteria --------------------------------
        strAddOnWhere = GetAdditionalCriteria()
        ' ------------------------------------------------------------------
    End Sub

    Public Sub GenerateMISReport()
        Dim strSql As String
        Dim intRowLoop As Integer
        ' ============== Fetch Data ======================================================================
        MISReportFx.ProcessMessage = "Retrieving Data.."

        ' ---- Select User Columns --------------------------------------
        strSql = " SELECT RepID, ISNULL(RowName,'') As RowName, ColumnName,   " & _
            " FieldName = FieldName + (CASE WHEN ISNULL(ActivityID,'') <> '' THEN ISNULL(ActivityID,'') ELSE '' END), " & _
            " ISNULL(ActivityID,'') As ActivityID, CapColumnNo, CapRowNo, CapRowSpan, CapColSpan, " & _
            " FieldColumnNo, FieldRowNo, FieldRowSpan, FieldColSpan, Fieldvalign, Fieldhalign, Fieldborderleft, Fieldborderbottom, " & _
            " Fieldborderright, Fieldbordertop, FieldWrap, FieldHeight, FieldWidth, FieldType, FieldPrecision" & _
            " FROM ReportConfig217 " & _
            " WHERE FormatID = '" & strFormatID & "' " & _
            " ORDER BY FieldColumnNo "
        ds = MISReportFx.CommonFxn.GetData(strSql)
        dtUserColumnName = ds.Tables(0)
        ' ---------------------------------------------------------------

        ' ---- Build Query ----------------------------------------------
        strSql = GenerateQuery()
        ' ---------------------------------------------------------------

        ' -- Execute Query ----------------------------------------------
        Try
            ds = MISReportFx.CommonFxn.GetData(strSql)
            dtTemp = ds.Tables(0)

            ' == Populate Data for PO T n A into Activity Columns ==========================================
            For intRowLoop = 0 To dtTemp.Rows.Count - 1
                ' Populate PO TnA Details
                If dtUserColumnName.Select("(Substring(FieldName,1,4)='TGT_' " & _
                    " Or Substring(FieldName,1,4)='ACT_' " & _
                    " Or Substring(FieldName,1,9)='StartTGT_' " & _
                    " Or Substring(FieldName,1,9)='StartACT_' " & _
                    " Or Substring(FieldName,1,4)='PLN_' " & _
                    " Or Substring(FieldName,1,4)='STM_' " & _
                    " Or Substring(FieldName,1,7)='INSPDT_' " & _
                    " Or Substring(FieldName,1,9)='INSPSTAT_' " & _
                    " Or Substring(FieldName,1,4)='DAY_' " & _
                    " Or Substring(FieldName,1,5)='DAYS_' " & _
                    " Or Substring(FieldName,1,4)='STT_' " & _
                    " Or Substring(FieldName,1,4)='TRC_' " & _
                    " Or Substring(FieldName,1,4)='TRL_' " & _
                    " Or Substring(FieldName,1,4)='AFC_' " & _
                    " Or Substring(FieldName,1,4)='AFL_' " & _
                    " Or Substring(FieldName,1,8)='ProdQty_' " & _
                    " Or Substring(FieldName,1,8)='Remarks_')").Length > 0 Then
                    MISReportFx.POFxn.POTracking217_Populate_PO_TnA(dtTemp.Rows(intRowLoop), strSelectedActivityList, dtUserColumnName, Val(arrParamString(31)))
                End If

                ' Populate Shipment Details
                If dtUserColumnName.Select("(Substring(FieldName,1,8)='Invoice_')").Length > 0 Then
                    MISReportFx.POFxn.POTracking217_Populate_Shipment_Details(dtTemp.Rows(intRowLoop))
                End If
            Next
            ' ==============================================================================================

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
            If MISReportFx.OpenMode = 8 Then
                GenerateMIS217Excel()
            Else
                GenerateMIS217(MISReportFx.OpenMode)
            End If
        Catch ex As Exception
            MISReportFx.Status = MISReports.enumStatus.ErrorInProcessing
            MISReportFx.ProcessMessage = ex.Message
            Exit Sub
        End Try
        ' ---------------------------------------------------------------
    End Sub

#Region " Generate Report "
    Private Sub GenerateMIS217(ByVal intMode As Integer)
        Dim strClass, strHTML, strAnchor, strValue As String
        Dim iLoop, jLoop, kLoop, iWidth, iTotalWidth, intTotalRows As Integer
        Dim drHeading As DataRow()

        FormatReport(intMode)
        strAnchor = ""

        intTotalRows = MISReportFx.FrontObject.ComputeDataTable(dtUserColumnName, "Max(FieldRowNo)", "1=1")
        iTotalWidth = MISReportFx.FrontObject.ComputeDataTable(dtUserColumnName, "Sum(FieldWidth)", "1=1")

        For iLoop = 0 To ds.Tables(0).Rows.Count - 1
            If MISReportFx.OpenMode < 6 Then strAnchor = "<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "CAL" & Chr(34) & "," & Chr(34) & Trim(ds.Tables(0).Rows(iLoop)("_H_DtlID")) & Chr(34) & "," & Chr(34) & "301016000" & Chr(34) & ");' > "
            For jLoop = 1 To intTotalRows
                MISReportFx.PutValue(intMode, "<tr>")
                drHeading = dtUserColumnName.Select("FieldRowNo = " & jLoop & " ", "FieldColumnNo")
                If drHeading.Length < 1 Then Continue For

                For kLoop = 0 To drHeading.Length - 1
                    If Trim(drHeading(kLoop).Item("FieldName")) = "" Then Continue For
                    strValue = GetCellValueString(ds.Tables(0).Rows(iLoop), drHeading(kLoop))
                    iWidth = Val(drHeading(kLoop)("FieldWidth"))
                    If (iWidth > 0 AndAlso iTotalWidth > 0) Then iWidth = (iWidth / iTotalWidth) * 100

                    strClass = "questext2 "
                    If Val(drHeading(kLoop)("Fieldborderleft")) > 0 Then strClass &= IIf(Val(drHeading(kLoop)("Fieldborderleft")) = 1, "BorderLeft ", "BorderLeftSilver ")
                    If Val(drHeading(kLoop)("Fieldborderright")) > 0 Then strClass &= IIf(Val(drHeading(kLoop)("Fieldborderright")) = 1, "BorderRight ", "BorderRightSilver ")
                    If Val(drHeading(kLoop)("Fieldbordertop")) > 0 Then strClass &= IIf(Val(drHeading(kLoop)("Fieldbordertop")) = 1, "BorderTop ", "BorderTopSilver ")
                    If Val(drHeading(kLoop)("Fieldborderbottom")) > 0 Then strClass &= IIf(Val(drHeading(kLoop)("Fieldborderbottom")) = 1, "BorderBottom ", "BorderBottomSilver ")

                    strHTML = "<td " & IIf(Val(drHeading(kLoop)("FieldWrap")) > 0, "", "nowrap='nowrap'") & " " & _
                        " valign='" & IIf(Val(drHeading(kLoop)("Fieldvalign")) = 0, "bottom", IIf(Val(drHeading(kLoop)("Fieldvalign")) = 1, "middle", "top")) & "' " & _
                        " align='" & IIf(Val(drHeading(kLoop)("Fieldhalign")) = 0, "left", IIf(Val(drHeading(kLoop)("Fieldhalign")) = 1, "center", "right")) & "' " & _
                        " width='" & IIf(iWidth > 1, iWidth, "1") & "%' "
                    If Val(drHeading(kLoop)("FieldHeight")) > 0 Then strHTML &= " height='" & Val(drHeading(kLoop)("FieldHeight")) & "%' "
                    If Val(drHeading(kLoop)("FieldRowSpan")) > 1 Then strHTML &= " rowspan='" & Val(drHeading(kLoop)("FieldRowSpan")) & "' "
                    If Val(drHeading(kLoop)("FieldColSpan")) > 1 Then strHTML &= " colspan='" & Val(drHeading(kLoop)("FieldColSpan")) & "' "

                    strHTML &= " class = '" & strClass & "' > " & IIf(strValue <> "", strAnchor & strValue & "</a>", "&nbsp;")
                    strHTML &= "</td>"

                    MISReportFx.PutValue(intMode, strHTML)
                Next
                MISReportFx.PutValue(intMode, "</tr>")
            Next
        Next
        MISReportFx.PutValue(intMode, "</table>")
    End Sub

    Public Sub FormatReport(ByVal intMode As Integer)
        Dim strColumnHeading, strHtml, strClass As String
        Dim iLoop, jLoop, iWidth, iTotalWidth, intTotalRows As Integer
        Dim drHeading As DataRow()
        strColumnHeading = ""

        intTotalRows = MISReportFx.FrontObject.ComputeDataTable(dtUserColumnName, "Max(CapRowNo)", "1=1")
        iTotalWidth = MISReportFx.FrontObject.ComputeDataTable(dtUserColumnName, "Sum(FieldWidth)", "1=1")

        MISReportFx.PutValue(intMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
        For iLoop = 1 To intTotalRows
            drHeading = dtUserColumnName.Select("CapRowNo = " & iLoop & " ", "CapColumnNo")
            If drHeading.Length < 1 Then Continue For
            strHtml = "<tr>" & vbNewLine
            For jLoop = 0 To drHeading.Length - 1
                iWidth = Val(drHeading(jLoop)("FieldWidth"))
                If (iWidth > 0 AndAlso iTotalWidth > 0) Then iWidth = (iWidth / iTotalWidth) * 100

                strClass = "silver questext2 Bold " & IIf(iLoop > 1, "BorderTopWhite", "BorderTopSilver")
                If Val(drHeading(jLoop)("Fieldborderleft")) > 0 Then strClass &= IIf(Val(drHeading(jLoop)("Fieldborderleft")) = 1, " BorderLeftWhite", " BorderLeftSilver")
                If Val(drHeading(jLoop)("Fieldborderright")) > 0 Then strClass &= IIf(Val(drHeading(jLoop)("Fieldborderright")) = 1, " BorderRightWhite", " BorderRightSilver")

                strHtml &= "<td align='center' valign='top' width='" & IIf(iWidth > 1, iWidth, "1") & "%' " & _
                    IIf(Val(drHeading(jLoop)("CapRowSpan")) > 1, " rowspan='" & Val(drHeading(jLoop)("CapRowSpan")) & "' ", "") & _
                    IIf(drHeading(jLoop)("CapColSpan") > 1, " colspan='" & Val(drHeading(jLoop)("CapColSpan")) & "' ", "") & _
                    "class='" & strClass & "'>" & Trim(drHeading(jLoop)("ColumnName")) & "</td>" & vbNewLine
            Next
            strHtml &= "</tr>" & vbNewLine
            MISReportFx.PutValue(intMode, strHtml)
        Next

    End Sub

    Private Function GetCellValueString(ByVal dataRow As DataRow, ByVal drConfig As DataRow) As String
        Dim intFieldPrecision As Integer
        Dim strValue, strFieldName, strFieldType As String
        Dim dateFlag As Boolean = False
        GetCellValueString = ""

        strFieldName = Trim(drConfig.Item("FieldName"))
        strFieldType = Trim(drConfig.Item("FieldType"))
        intFieldPrecision = Val(drConfig.Item("FieldPrecision"))

        Try
            If IsDBNull(dataRow.Item(strFieldName)) Then
                GetCellValueString = ""
            Else
                If strFieldType = "D" Then
                    If MISReportFx.OpenMode = 8 Then
                        GetCellValueString = MISReportFx.CommonFxn.DateCheck.DateToString(dataRow.Item(strFieldName))
                        If Trim(GetCellValueString) <> "" Then GetCellValueString = Convert.ToDateTime(GetCellValueString).ToOADate.ToString
                    Else
                        GetCellValueString = MISReportFx.CommonFxn.DateCheck.DateToString(dataRow.Item(strFieldName), 0)
                    End If
                    'GetCellValueString = MISReportFx.CommonFxn.DateCheck.DateToString(dataRow.Item(strFieldName), MISReportFx.DateFormat, True, False)
                ElseIf strFieldType = "W" Then
                    GetCellValueString = Format(dataRow.Item(strFieldName), "ddd")
                ElseIf strFieldType = "N" Then
                    If MISReportFx.OpenMode = 8 Then
                        GetCellValueString = Val(dataRow.Item(strFieldName))
                    Else
                        strValue = "##,##0" & IIf(intFieldPrecision > 0, "." & Replace(Space(intFieldPrecision), " ", "0"), "")
                        GetCellValueString = Format(dataRow.Item(strFieldName), strValue)
                    End If
                ElseIf strFieldType = "I" Then
                    If MISReportFx.OpenMode = 8 Then
                        GetCellValueString = MISReportFx.CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & Trim(dataRow.Item(strFieldName))
                    Else
                        strValue = MISReportFx.CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                            "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(MISReportFx.CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & Replace(Trim(dataRow.Item(strFieldName)), "/", "!~|"), "\", "|~!") & _
                            "&Width=" & Val(dataRow.Item("_h_" & strFieldName & "_Width")) & _
                            "&Height=" & Val(dataRow.Item("_h_" & strFieldName & "_Height"))
                        GetCellValueString = "<img src=" & Chr(34) & strValue & Chr(34) & " alt='' border='0' />"
                    End If

                ElseIf strFieldType = "Z" And intFieldPrecision > 0 Then
                    GetCellValueString = MISReportFx.FrontObject.removeZeros(Trim(dataRow.Item(strFieldName)), intFieldPrecision)
                Else
                    GetCellValueString = Trim(dataRow.Item(strFieldName))
                End If
            End If
        Catch ex As Exception
            GetCellValueString = "Error: " & ex.Message
        End Try
    End Function
#End Region

#Region " Format Report - SMS Detail - EXCEL ONLY "
    Private Sub GenerateMIS217Excel()

        Dim strValue As String
        Dim iLoop, jLoop, kLoop, intTotalRows, prevColIndex, i As Integer
        Dim drHeading As DataRow()

        prevColIndex = 0
        '' ------------------ CREATE AND ACTIVATE EXCEL FILE ------------------------------
        openXMLCommon = New OpenXMLCommon(MISReportFx.CommonFxn)
        If Not openXMLCommon.CreateExcelFile(MISReportFx.ReportFilePath & MISReportFx.ReportFileName) Then Exit Sub
        openXMLCommon.ActivateExcelFile()
        '' --------------------------------------------------------------------------------

        FormatReportColumnExcel()

        intTotalRows = MISReportFx.FrontObject.ComputeDataTable(dtUserColumnName, "Max(FieldRowNo)", "1=1")
        For iLoop = 0 To ds.Tables(0).Rows.Count - 1

            For jLoop = 1 To intTotalRows
                rowIndex += 1
                colIndex = 1
                drHeading = dtUserColumnName.Select("FieldRowNo = " & jLoop & " ", "FieldColumnNo")
                If drHeading.Length < 1 Then Continue For
                prevColIndex = Val(Trim(drHeading(0)("FieldColumnNo")))
                For kLoop = 0 To drHeading.Length - 1
                    If Trim(drHeading(kLoop).Item("FieldName")) = "" Then Continue For
                    strValue = GetCellValueString(ds.Tables(0).Rows(iLoop), drHeading(kLoop))
                    colIndex = Val(Trim(drHeading(kLoop)("FieldColumnNo")))
                    styleIndex = ExcelStyle.StyleIndex.GeneralTopAligned

                    Select Case Trim(drHeading(kLoop)("FieldType"))
                        Case "D"
                            styleIndex = ExcelStyle.StyleIndex.Date
                        Case "N"
                            If Trim(drHeading(kLoop)("FieldPrecision")) = 0 Then
                                styleIndex = ExcelStyle.StyleIndex.Numeric0
                            ElseIf Trim(drHeading(kLoop)("FieldPrecision")) = 2 Then
                                styleIndex = ExcelStyle.StyleIndex.Numeric2
                            ElseIf Trim(drHeading(kLoop)("FieldPrecision")) = 3 Then
                                styleIndex = ExcelStyle.StyleIndex.Numeric3
                            ElseIf Trim(drHeading(kLoop)("FieldPrecision")) = 4 Then
                                styleIndex = ExcelStyle.StyleIndex.Numeric4
                            Else
                                styleIndex = ExcelStyle.StyleIndex.GeneralTopAligned
                            End If
                        Case Else
                            If Trim(drHeading(kLoop)("FieldWrap")) = 1 Then
                                styleIndex = ExcelStyle.StyleIndex.Wrap
                            Else
                                styleIndex = ExcelStyle.StyleIndex.GeneralTopAligned
                            End If
                    End Select

                    styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, xls.BorderStyleValues.Dashed, xls.BorderStyleValues.Dashed, _
                                    IIf(Val(drHeading(kLoop)("Fieldbordertop")) > 0, xls.BorderStyleValues.Hair, xls.BorderStyleValues.None), _
                                    IIf(Val(drHeading(kLoop)("Fieldborderbottom")) > 0, xls.BorderStyleValues.Hair, xls.BorderStyleValues.None))

                    If colIndex - prevColIndex > 1 Then colIndex = prevColIndex + 1
                    If Trim(drHeading(kLoop)("FieldType")) = "I" Then openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex, , , True, True)
                    openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, Val(drHeading(kLoop)("FieldWidth")), Trim(drHeading(kLoop)("FieldType")), styleIndex, , , True, True)
                    If Val(drHeading(kLoop)("FieldColSpan")) > 1 Then

                        For i = 1 To Val(drHeading(kLoop)("FieldColSpan")) - 1
                            openXMLCommon.CreateCell("Sheet1", "", colIndex + i, rowIndex, Val(drHeading(kLoop)("FieldWidth")), Trim(drHeading(kLoop)("FieldType")), styleIndex, , , , True)
                        Next

                        openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, colIndex + Val(drHeading(kLoop)("FieldColSpan")) - 1, rowIndex)
                        colIndex = colIndex + Val(drHeading(kLoop)("FieldColSpan")) - 1
                    End If
                    If Val(drHeading(kLoop)("FieldRowSpan")) > 1 Then
                        For i = 1 To Val(drHeading(kLoop)("FieldRowSpan")) - 1
                            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex + i, , , styleIndex, , , , True)
                        Next
                        openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, colIndex, rowIndex + Val(drHeading(kLoop)("FieldRowSpan")) - 1)
                    End If
                    prevColIndex = colIndex
                Next
            Next
        Next
        openXMLCommon.CloseExcelFile("Sheet1")
    End Sub

    Public Sub FormatReportColumnExcel()
        Dim iLoop, jLoop, intTotalRows, prevColIndex As Integer
        Dim drHeading As DataRow()
        rowIndex = 1 : colIndex = 1 : prevColIndex = 0 : styleIndex = ExcelStyle.StyleIndex.BoldAllCenter

        intTotalRows = MISReportFx.FrontObject.ComputeDataTable(dtUserColumnName, "Max(CapRowNo)", "1=1")
        For iLoop = 1 To intTotalRows
            drHeading = dtUserColumnName.Select("CapRowNo = " & iLoop & " ", "CapColumnNo")
            If drHeading.Length < 1 Then Continue For
            rowIndex += 1 : colIndex = 1 : prevColIndex = Val(Trim(drHeading(0)("CapColumnNo")))
            For jLoop = 0 To drHeading.Length - 1
                colIndex = Val(Trim(drHeading(jLoop)("CapColumnNo")))

                styleIndex = ExcelStyle.StyleIndex.BoldAllCenter
                styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, xls.BorderStyleValues.Dashed, xls.BorderStyleValues.Dashed, _
                                                                        xls.BorderStyleValues.Hair, xls.BorderStyleValues.Hair)

                If colIndex - prevColIndex > 1 Then colIndex = prevColIndex + 1
                openXMLCommon.CreateCell("Sheet1", Trim(drHeading(jLoop)("ColumnName")), colIndex, Val(drHeading(jLoop)("CapRowNo")), Val(drHeading(jLoop)("FieldWidth")), , styleIndex)
                If Val(drHeading(jLoop)("CapColSpan")) > 1 Then
                    For i = 1 To Val(drHeading(jLoop)("CapColSpan")) - 1
                        openXMLCommon.CreateCell("Sheet1", Trim(drHeading(jLoop)("ColumnName")), colIndex + i, Val(drHeading(jLoop)("CapRowNo")), Val(drHeading(jLoop)("FieldWidth")), , styleIndex)
                    Next
                    openXMLCommon.CreateMergedCells("Sheet1", colIndex, Val(drHeading(jLoop)("CapRowNo")), colIndex + Val(drHeading(jLoop)("CapColSpan")) - 1, Val(drHeading(jLoop)("CapRowNo")))
                    colIndex = colIndex + Val(drHeading(jLoop)("CapColSpan")) - 1
                End If
                If Val(drHeading(jLoop)("CapRowSpan")) > 1 Then

                    For i = 1 To Val(drHeading(jLoop)("CapRowSpan")) - 1
                        openXMLCommon.CreateCell("Sheet1", "", colIndex, Val(drHeading(jLoop)("CapRowNo")) + i, Val(drHeading(jLoop)("FieldWidth")), , styleIndex)
                    Next

                    openXMLCommon.CreateMergedCells("Sheet1", colIndex, Val(drHeading(jLoop)("CapRowNo")), colIndex, Val(drHeading(jLoop)("CapRowNo")) + Val(drHeading(jLoop)("CapRowSpan")) - 1)
                End If
                prevColIndex = colIndex
            Next
        Next
        rowIndex = iLoop - 1
        ''------------------------------------------------------------------------------------------------------------
    End Sub

#End Region

#Region " Generate Query "
    Public Function GenerateQuery() As String
        Dim strQry, strValue As String
        Dim intColLoop As Integer
        strReportName = MISReportFx.POFxn.GetPOTypeDescr("900011") & " Tracking (Advance) "
        strValue = ""
        ' == Build Activity Columns ====================================================================
        strSelectedActivityList = GetSelectedActivityList()
        strQry = "Select pGenRowID From GenMst " & _
            " Where GenID = '045' And recEnable = 1 "
        If Trim(strSelectedActivityList) <> "" Then
            strQry &= " And pGenRowID in (" & Trim(strSelectedActivityList) & ")"
        Else : strQry &= " And pGenRowID like 'SYS%' "
        End If
        strQry &= " Order by pGenRowID "
        ds = MISReportFx.CommonFxn.GetData(strQry)

        For intColLoop = 0 To ds.Tables(0).Rows.Count - 1
            strValue &= " Convert(datetime,null) As TGT_" & ds.Tables(0).Rows(intColLoop).Item("pGenRowID") & ", " & _
                " Convert(datetime,null) As ACT_" & ds.Tables(0).Rows(intColLoop).Item("pGenRowID") & ", " & _
                " Convert(datetime,null) As StartTGT_" & ds.Tables(0).Rows(intColLoop).Item("pGenRowID") & ", " & _
                " Convert(datetime,null) As StartACT_" & ds.Tables(0).Rows(intColLoop).Item("pGenRowID") & ", " & _
                " Convert(datetime,null) As PLN_" & ds.Tables(0).Rows(intColLoop).Item("pGenRowID") & ", " & _
                " Convert(varchar(100),null) As STM_" & ds.Tables(0).Rows(intColLoop).Item("pGenRowID") & ", " & _
                " Convert(datetime,null) As INSPDT_" & ds.Tables(0).Rows(intColLoop).Item("pGenRowID") & ", " & _
                " Convert(varchar(100),null) As INSPSTAT_" & ds.Tables(0).Rows(intColLoop).Item("pGenRowID") & ", " & _
                " Convert(int,0) As DAY_" & ds.Tables(0).Rows(intColLoop).Item("pGenRowID") & ", " & _
                " Convert(int,0) As DAYS_" & ds.Tables(0).Rows(intColLoop).Item("pGenRowID") & ", " & _
                " Convert(varchar(20),'') As STT_" & ds.Tables(0).Rows(intColLoop).Item("pGenRowID") & ", " & _
                " Convert(int,0) As TRC_" & ds.Tables(0).Rows(intColLoop).Item("pGenRowID") & ", " & _
                " Convert(varchar(max), null) As TRL_" & ds.Tables(0).Rows(intColLoop).Item("pGenRowID") & ", " & _
                " Convert(int,0) As AFC_" & ds.Tables(0).Rows(intColLoop).Item("pGenRowID") & ", " & _
                " Convert(varchar(max), null) As AFL_" & ds.Tables(0).Rows(intColLoop).Item("pGenRowID") & ", " & _
                " Convert(money,0) As ProdQty_" & ds.Tables(0).Rows(intColLoop).Item("pGenRowID") & ", " & _
                " Convert(varchar(2000),'') As Remarks_" & ds.Tables(0).Rows(intColLoop).Item("pGenRowID") & ", " & _
                " Convert(varchar(20),null) As _h_StartTGT_COLOR_STAT_" & ds.Tables(0).Rows(intColLoop).Item("pGenRowID") & ", " & _
                " Convert(varchar(20),null) As _h_TGT_COLOR_STAT_" & ds.Tables(0).Rows(intColLoop).Item("pGenRowID") & ", " & _
                " Convert(varchar(20),null) As _h_StartACT_COLOR_STAT_" & ds.Tables(0).Rows(intColLoop).Item("pGenRowID") & ", " & _
                " Convert(varchar(20),null) As _h_ACT_COLOR_STAT_" & ds.Tables(0).Rows(intColLoop).Item("pGenRowID") & ", " & _
                " Convert(varchar(100),null) As _h_STMID_" & ds.Tables(0).Rows(intColLoop).Item("pGenRowID") & ", " & _
                " Convert(int,'') As _h_POTnA_ActivityType_" & ds.Tables(0).Rows(intColLoop).Item("pGenRowID") & ", " & _
                " Convert(int,'') As _h_POTnA_JointResponsibilityID_" & ds.Tables(0).Rows(intColLoop).Item("pGenRowID") & ", " & _
                " Convert(int,'') As _h_POTnA_ActivityStage_" & ds.Tables(0).Rows(intColLoop).Item("pGenRowID") & ", " & _
                " Convert(char(10),'') As _h_POTnA_RowID" & ds.Tables(0).Rows(intColLoop).Item("pGenRowID") & ", "
        Next
        ' ==============================================================================================

        ' == If Columns are Picked to VIEW =============================================================
        If dtUserColumnName.Select("FieldName='No_of_Extensions'").Length > 0 Then
            strValue &= "(Select Count(*) From POItemHdrDeliveryExtension DlyExtn Where DlyExtn.POItemHdrID = POIH.pRowID) As No_of_Extensions, "
        Else
            strValue &= "0 As No_of_Extensions, "
        End If

        If dtUserColumnName.Select("FieldName='Reason_for_Extension'").Length > 0 Then
            strValue &= "ISNULL((Select Top 1 DlyExtn.ExtnRemarks From POItemHdrDeliveryExtension DlyExtn Where DlyExtn.POItemHdrID = POIH.pRowID And DlyExtn.ExtnRemarks <> '' Order by pRowID Desc),'') As Reason_for_Extension, "
        Else
            strValue &= "0 As Reason_for_Extension, "
        End If

        If dtUserColumnName.Select("(FieldName='Inspected_Quantity_Till_Date' Or FieldName='Shipped_versus_Inspected_Quantity')").Length > 0 Then
            strValue &= "ISNULL((Select MIN(Round(ISNULL(tbl.AcceptedQty,0) / (Case When QRPO.QtySet <= 0 Then 1 Else QRPO.QtySet End),0)) As AcceptedSetQty  " & _
                    "	    From POItemDtl QRPO  " & _
                    "	    Left Join (Select QRP.POItemDtlRowID, Sum(QRP.AcceptedQty) As AcceptedQty From QRPOItemDtl QRP  " & _
                    "		        Inner Join QRFeedbackhdr QRH on QRH.pRowID = QRP.QRHdrID  " & _
                    "                         And QRH.ActivityID = 'SYS0000003' And QRH.Status in ('40','45','50')  " & _
                    "		        Group by QRP.POItemDtlRowID) tbl On tbl.POItemDtlRowID = QRPO.pRowID  " & _
                    "	    Where QRPO.POItemHdrID = POIH.pRowID),0) As Inspected_Quantity_Till_Date, "
        Else
            strValue &= "0 As Inspected_Quantity_Till_Date, "
        End If

        If dtUserColumnName.Select("FieldName='Comments_'").Length > 0 Then
            strValue &= "Convert(varchar(10), (Select Count(*) from Comment c1 " & _
                    "                   Where ( (c1.ContextType = '51' And c1.ContextID = POHdr.pRowID) " & _
                    "                           Or (c1.ContextType = '52' And c1.ContextID = POIH.pRowID) ) " & _
                    "                       And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
                    "                               Where cl1.CommentHdrID = c1.pRowID And cl1.recUser = '" & MISReportFx.UserID & "') /* Not Read */ " & _
                    "       )) " & _
                    " + ' of ' + " & _
                    " Convert(varchar(10), (Select Count(*) from Comment c1 " & _
                    "                   Where ( (c1.ContextType = '51' And c1.ContextID = POHdr.pRowID) " & _
                    "                           Or (c1.ContextType = '52' And c1.ContextID = POIH.pRowID) ) " & _
                    "       )) + ' Unread' as Comments_, "
        Else
            strValue &= "0 As Comments_, "
        End If

        If dtUserColumnName.Select("FieldName='Enclosures_'").Length > 0 Then
            strValue &= "Convert(varchar(10),(Select Count(*) From Enclosures e1 " & _
                "                           Where (e1.ContextType = '51' And e1.ContextID = POHdr.pRowID) " & _
                "                               Or (e1.ContextType = '52' And e1.ContextID = POIH.pRowID) " & _
                "                   )) + ' Enclosure(s)' as Enclosures_, "
        Else
            strValue &= "0 As Enclosures_, "
        End If
        If dtUserColumnName.Select("FieldName='Item_Type'").Length > 0 Then
            strValue &= " Item_Type = (Case When (Case When POIH.ItemRepeat is not null Then POIH.ItemRepeat Else dbo.IsSKURepeat(POIH.pRowID) End) > 0 Then 'Repeat' Else 'New' End), "
        Else
            strValue &= "'' As Item_Type, "
        End If
        ' ==============================================================================================

        ' == Base Query ================================================================================
        strQry = " Select POHdr.pRowID As PO_ID, POHdr.IIPONo as Temporary_PO_No, POHdr.ReciptDate As Order_Receipt_Date, " & _
            " Convert(int, POHdr.POType) As POTypeID," & _
            " ISNULL(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS Buyer_PO_No, " & _
            " ISNULL(POHdr.FileNumber,'') AS FileNumber, POHdr.BuyerPODt AS Buyer_PO_Date, " & _
            " ISNULL(Cust.DisplayName,'') as Customer, ISNULL(co.DisplayName,'') as Company_, " & _
            " ISNULL(Ven.DisplayName,'') as Vendor, ISNULL(Ven2.DisplayName,'') as Vendor2, " & _
            " ISNULL(I2.ItemNo,'') As Item_No, ISNULL(I2.ItemDescr,'') As Item_Description, ISNULL(gdDtlClr.MainDescr,'') As Color_, " & _
            " Unit_ = (Case ISNULL(gdUnitID.Abbrv,'') When '' Then ISNULL(gdUnitID.MainDescr,'') Else ISNULL(gdUnitID.Abbrv,'') End), " & _
            " ISNULL(POIH.HotStatus,0) As _IMG_HotStatus, ISNULL(POIH.pRowID,'') As _H_IMG_HotStatus, " & _
            " ISNULL(POIH.Status, 0) As POItemStatus, ISNULL(POHdr.Status, 0) As POStatus, " & _
            " " & strValue & " " & _
            " ISNULL(POID.OrderQty,0) As Order_Quantity, ISNULL(POIH.PurPrice,0) As Purchase_Set_Price_per_unit, " & _
            " Vendor_Purchase_Order_Value = (ISNULL(POIH.PurPrice,0)*ISNULL(POIH.Qty,0)), " & _
            " Balance_Vendor_Purchase_Order_Value = (Case " & _
            "           When Convert(int,POHdr.Status) in (0,20,70) And ISNULL(POIH.Status,0) in (0,20)  And ISNULL(POIH.Qty,0) >= ISNULL(POIH.ShippedQty,0) " & _
            "                           Then ( ISNULL(POIH.Qty,0) - ISNULL(POIH.ShippedQty,0) ) * ISNULL(POIH.PurPrice,0) " & _
            "           Else 0 End), "
        If blnShowCommercialInfo Then
            strQry &= " ISNULL(POIH.Price,0) as Set_Price_per_unit, POIH.LDP As Retail_Price, " & _
                " Order_Value = (ISNULL(POIH.Price,0)*ISNULL(POIH.Qty,0)), POStat.Amount As Purchase_Order_Value, " & _
                " Price_After_Discount = (ISNULL(POIH.Price,0) * (100 - ISNULL(GenPay.numVal2,0)) / 100), " & _
                " Order_Value_After_Discount = (ISNULL(POIH.Qty,0) * ISNULL(POIH.Price,0) * (100 - ISNULL(GenPay.numVal2,0)) / 100), " & _
                " Balance_Value = (Case " & _
                "           When Convert(int,POHdr.Status) in (0,20,70) And ISNULL(POIH.Status,0) in (0,20)  And ISNULL(POIH.Qty,0) >= ISNULL(POIH.ShippedQty,0) " & _
                "                           Then ( ISNULL(POIH.Qty,0) - ISNULL(POIH.ShippedQty,0) ) * ISNULL(POIH.Price,0) " & _
                "           Else 0 End), " & _
                " " & _
                " POIH.DeliveryDt as Delivery_Date, POIH.ConfirmDelDt as Confirm_Delivery_Date, " & _
                " ISNULL(POIH.ETD,ISNULL(POIH.ExtendedDt,POIH.ConfirmDelDt)) As ETD," & _
                " ISNULL(POIH.ExtendedDt,POIH.ConfirmDelDt) as Latest_Delivery_Date ," & _
                " POIH.InDCDate as In_DC_Date, POIH.InStoreDate as In_Store_Date, "
        Else
            strQry &= " 0 As Set_Price_per_unit, 0 As  Retail_Price, 0 As Order_Value, 0 As Purchase_Order_Value, 0 As Balance_Value, " & _
                " Convert(datetime, null) As Delivery_Date, Convert(datetime, null) As Confirm_Delivery_Date, " & _
                " ISNULL(POIH.ETD,ISNULL(POIH.ExtendedDt,ISNULL(POIH.ShipTargetDt,POIH.ConfirmDelDt))) As ETD," & _
                " ISNULL(POIH.ExtendedDt,ISNULL(POIH.ShipTargetDt,POIH.ConfirmDelDt)) as Latest_Delivery_Date ," & _
                " Convert(datetime, null) As In_DC_Date, Convert(datetime, null) As In_Store_Date, "
        End If
        strQry &= " ISNULL(POIH.ShipTargetDt,POIH.ConfirmDelDt) As Shipment_Target_Date, ISNULL(POIH.ConfirmDelDt,'') As ConfirmDelDt, ISNULL(POIH.ETD,'') AS ETDDate," & _
            " POIH.ExFactory as Ex_Factory_Date, POIH.ExtendedDt As Extended_Date, " & _
            " POID.StartDt As TnA_Start_Date, POID.EndDt As TnA_Delivery_Target, POID.TnAAddDt As TnA_Generation_Date, " & _
            " " & MISReportFx.POFxn.GetUserInPOTeamCount(Val(MISReportFx.CommonFxn.Company.Company.Item("POTnAOwner"))) & " As IsTnAOwner ," & _
            " ISNULL(Team.TeamDescr,'') as Team_, ISNULL(teamCo.UserName,'') as Coordinator_,  ISNULL(umMR.UserName,'') as M_R, " & _
            " ISNULL(umLR.UserName,'') as L_R,  ISNULL(umQR.UserName,'') as Q_R, ISNULL(umQPA.UserName,'') as Q_P_A, " & _
            " ISNULL(GenProdCatg.MainDescr,'') As Product_Category, ISNULL(GenProdSubCatg.MainDescr,'') As Product_Sub_Category, " & _
            " ISNULL(GenProd.MainDescr,'') As Product_, ISNULL(I1.ItemNo,'') As Set_No, " & _
            " Set_Description = (Case When ISNULL(I1.ItemNo,'') = '' then  ISNULL(POIH.ItemSet,'') else ISNULL(I1.ItemDescr,'') End), " & _
            " ISNULL(gdHdrClr.MainDescr,'') As Set_Color_, " & _
            " ISNULL(POIH.CustomerItemRef,'') as Customer_Item_Reference, " & _
            " ISNULL(POIH.CustomerItemRef2,'') as Customer_Article_No, " & _
            " ISNULL(GenFab.MainDescr,'') As FabricationProcedureDescr,  " & _
            " ISNULL(POIH.CustomerItemDescr,'') as Customer_Item_Description, " & _
            " ISNULL(POIH.VendorItemRef,'') as Vendor_Item_Reference, " & _
            " ISNULL(AssoBuy.DisplayName,'') as Buyer, ISNULL(gdDept.MainDescr,'') as Buyer_Department, " & _
            " ISNULL(Mer.DisplayName,'') as Vendor_Contact_Person, " & _
            " Currency = (Case ISNULL(GenC.Abbrv,'') When '' Then ISNULL(GenC.MainDescr,'') Else ISNULL(GenC.Abbrv,'') End), " & _
            " Price_Term = (Case ISNULL(GenP.Abbrv,'') When '' Then ISNULL(GenP.MainDescr,'') Else ISNULL(GenP.Abbrv,'') End), " & _
            " Payment_Term = (Case ISNULL(GenPay.Abbrv,'') When '' Then ISNULL(GenPay.MainDescr,'') Else ISNULL(GenPay.Abbrv,'') End), " & _
            " Vendor_Currency = (Case ISNULL(GenCVen.Abbrv,'') When '' Then ISNULL(GenCVen.MainDescr,'') Else ISNULL(GenCVen.Abbrv,'') End), " & _
            " Vendor_Payment_Term = (Case ISNULL(GenPayVen.Abbrv,'') When '' Then ISNULL(GenPayVen.MainDescr,'') Else ISNULL(GenPayVen.Abbrv,'') End), " & _
            " ISNULL(GenSea.MainDescr,'') as Season_,  ISNULL(GenShip.MainDescr, '') As Ship_Via, " & _
            " ISNULL(GenPortL.MainDescr, '') As Port_of_Loading, " & _
            " ISNULL(GenPortD.MainDescr, '') As Port_of_Discharge, POIH.Destination As Final_Destination, " & _
            " ISNULL(GenS.MainDescr,'') as Shipment_Terms, POHdr.PaddingDays As Padding_Days, " & _
            " Status = (Case " & _
            "           When (POHdr.Status = '50' And ISNULL(POIH.Status,0) <> 65) Or ISNULL(POIH.Status,0) = 50 Then 'Cancel' " & _
            "           When (POHdr.Status = '65' And ISNULL(POIH.Status,0) <> 50) Or ISNULL(POIH.Status,0) = 65 Then 'Close' " & _
            "           When (Convert(int,POHdr.Status) = 20 And ISNULL(POIH.Status,0) in (0,20) ) Or (Convert(int,POHdr.Status) in (0,20,70) And ISNULL(POIH.Status,0) = 20) Then 'On Hold' " & _
            "           When (Convert(int,POHdr.Status) = 0 And " & IIf(IsPOApprovalEnabled, "1", "0") & " > 0) Then 'On Hold' " & _
            "           Else 'In-progress' " & _
            "       End), " & _
            " Order_Type = (Case POHdr.OrderType When 1 Then 'Repeat'  when '2' then 'Promotional' Else 'Initial' End), " & _
            " ISNULL(gdPOLevel.MainDescr,'') As PO_Level, ISNULL(gdPOCategory.MainDescr,'') As PO_Category, " & _
            " ISNULL(dbo.getItemMaterialDescr(I2.pRowID),'') As Base_Material, POID.TnARemarks As TnA_Remarks, " & _
            " POID.QtySet As Qty_per_set, " & _
            " POHdr.PORemarks As PO_Remarks, POIH.Remarks As Item_Remarks, " & _
            " " & _
            " POHdr.POVerifiedON As PO_Verified_ON, POHdr.PIReceivedON As P_I_Received_ON, POHdr.PINO As P_I_No, POHdr.PIDate As P_I_Date, " & _
            " POHdr.PIModifiedON As P_I_Last_Modified_ON, POHdr.PISentON As P_I_Sent_ON, ISNULL(gdVenBank.DisplayName,'') As Vendor_Bank_, " & _
            " ISNULL(POHdr.LCNotRequired,0) As _h_LC_Not_Required, POHdr.LCExpectedON As LC_Expected_ON, POHdr.LCReceivedON As LC_Received_ON, " & _
            " ISNULL(POHdr.LCNo,'') As LC_No, POHdr.LCDate As LC_Date, POHdr.LCExpiryON As LC_Expiry_ON, ISNULL(gdCustBank.DisplayName,'') As Customer_Bank_, " & _
            " " & _
            " Item_Image = Case ISNULL(I2.ImageName,'') When '' Then null Else Rtrim(Ltrim('Community/Images/' + ISNULL(I2.ImageName,'') )) End, " & _
            " Convert(int,120) as _h_Item_Image_Width, Convert(int,120) as _h_Item_Image_Height,Isnull(I2.ImageExtn,'') as _h_Item_Image_ReportExtn, " & _
            " " & _
            " ISNULL(I2.IntroCode, '') As IntroCode, ISNULL(I2.IntroCode2, '') As IntroCode2, " & _
            " ISNULL(I2.ItemBriefDescr,'') as ItemBriefDescr, ISNULL(I2.HSCode,'') as HS_Code," & _
            " ISNULL(GenTheme.MainDescr,'') As Theme_, ISNULL(GenClass.MainDescr,'') As Classification_, " & _
            " ISNULL(GenBrand.MainDescr,'') As Brand_, ISNULL(gdSzGrp.MainDescr,'') As Size_Group_, " & _
            " ISNULL(GenComp.MainDescr,I2.ComposDescr) As Composition_, ISNULL(GenQuot.MainDescr,'') As Quota_Category_, " & _
            " ISNULL(GenWCareD.MainDescr,'') As Washcare_Drying_, ISNULL(GenWCareW.MainDescr,'') As Washcare_Washing_, " & _
            " ISNULL(GenWCareC.MainDescr,'') As Washcare_Color_Fastness_, ISNULL(GenWCareCl.MainDescr,'') As Washcare_Cleaning_, " & _
            " ISNULL(GenWCareI.MainDescr,'') As Washcare_Ironing_,  " & _
            " " & _
            " ISNULL(gdContainer.MainDescr,(Case POHdr.ContainerTEUDs When '' Then 'Custom' Else ContainerTEUDs End)) As Container_, " & _
            " ISNULL(gdContainer.numVal1,0) As Container_CBM, " & _
            " ISNULL(gdContainer.numVal3,POHdr.ContainerTEU) As Container_TEU, " & _
            " Container_Weight = (Case When ISNULL(gdContainer.numVal2,0) > 0 Then lTrim(RTrim(Str(ISNULL(gdContainer.numVal2,0),12,3))) " & _
            "               +' '+ 'Kgs' Else '' End), " & _
            " " & _
            " ISNULL(AssoAddShip.DisplayName,'') as Ship_To, ISNULL(AssoAddBill.DisplayName,'') as Bill_To, " & _
            " POStat.NoOfSKU As Number_of_Items, " & _
            " Purchase_Order_CBM = (Case When ISNULL(POHdr.CBM,0) > 0 Then lTrim(RTrim(Str(ISNULL(POHdr.CBM,0),12,3))) Else '' End), " & _
            " Purchase_Order_Weight = (Case When ISNULL(POHdr.Weight,0) > 0 Then lTrim(RTrim(Str(ISNULL(POHdr.Weight,0),12,3))) " & _
            "               +' '+ (Case ISNULL(POHdr.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End), " & _
            " " & _
            " ISNULL(POIH.IDescr,'') As Item_Specifications, " & _
            " Item_Dimensions = (Case LTRIM(RTRIM(ISNULL(POIH.IDimn,''))) When '' Then '' Else Substring(ISNULL(POIH.IDimn,''),3,100) " & _
            "               +' '+ (Case Substring(ISNULL(POIH.IDimn,''),1,1) When '1' Then 'cm' Else 'inches' End) End), " & _
            " Item_Barcode = lTrim(RTrim((Case lTrim(RTrim(POIH.UPCNo)) When '' Then '' " & _
            "               Else lTrim(RTrim(ISNULL(POIH.BarCodeCaption,''))) +' '+ lTrim(RTrim(ISNULL(POIH.UPCNo,''))) End))), " & _
            " ISNULL(POIH.ItQtyContainer,0) As Item_Loadability, ISNULL(POIH.CBM,0) As Item_CBM, " & _
            " Item_Weight = (Case When ISNULL(POIH.Weight,0) > 0 Then lTrim(RTrim(Str(ISNULL(POIH.Weight,0),12,3))) " & _
            "               +' '+ (Case ISNULL(POIH.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End), " & _
            " " & _
            " ISNULL(POIH.IPDescr,'') As Inner_Pack_Specifications, " & _
            " Inner_Pack_Dimensions = (Case LTRIM(RTRIM(ISNULL(POIH.IPDimn,''))) When '' Then '' Else Substring(ISNULL(POIH.IPDimn,''),3,100) " & _
            "               +' '+ (Case Substring(ISNULL(POIH.IPDimn,''),1,1) When '1' Then 'cm' Else 'inches' End) End), " & _
            " ISNULL(POIH.IPQty,0) As No_of_Items_per_Inner_Pack, ISNULL(POIH.IPCBM,0) As Inner_Pack_CBM, " & _
            " Inner_Pack_Loadability = (Case When ISNULL(POIH.IPQty,0) > 0 Then Convert(float, ISNULL(POIH.ItQtyContainer,0)) / ISNULL(POIH.IPQty,0) Else 0 End), " & _
            " Inner_Pack_Weight = (Case When ISNULL(POIH.IPWt,0) > 0 Then lTrim(RTrim(Str(ISNULL(POIH.IPWt,0),12,3))) " & _
            "               +' '+ (Case ISNULL(POIH.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End), " & _
            " Inner_Pack_Barcode = lTrim(RTrim((Case lTrim(RTrim(POIH.InnerBarcodeValue)) When '' Then '' " & _
            "               Else lTrim(RTrim(ISNULL(POIH.InnerBarcode,''))) +' '+ lTrim(RTrim(ISNULL(POIH.InnerBarcodeValue,''))) End))), " & _
            " " & _
            " ISNULL(sysMP.MainDescr,'') As Master_Pack_Type, " & _
            " Master_Pack_Dimensions = (Case LTRIM(RTRIM(ISNULL(POIH.OPDescr,''))) When '' Then '' Else Substring(ISNULL(POIH.OPDescr,''),3,100) " & _
            "               +' '+ (Case Substring(ISNULL(POIH.OPDescr,''),1,1) When '1' Then 'cm' Else 'inches' End) End), " & _
            " ISNULL(POIH.OPQty,0) As No_of_Items_per_Master_Pack, ISNULL(POIH.OPCBM,0) As Master_Pack_CBM, " & _
            " Master_Pack_Loadability = (Case When ISNULL(POIH.OPQty,0) > 0 Then Convert(float, ISNULL(POIH.ItQtyContainer,0)) / ISNULL(POIH.OPQty,0) Else 0 End), " & _
            " Master_Pack_Weight = (Case When ISNULL(POIH.OPWt,0) > 0 Then lTrim(RTrim(Str(ISNULL(POIH.OPWt,0),12,3))) " & _
            "               +' '+ (Case ISNULL(POIH.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End), " & _
            " Master_Pack_Barcode = lTrim(RTrim((Case lTrim(RTrim(POIH.MstPackBarcodeValue)) When '' Then '' " & _
            "               Else lTrim(RTrim(ISNULL(POIH.MstPackBarcode,''))) +' '+ lTrim(RTrim(ISNULL(POIH.MstPackBarcodeValue,''))) End))), " & _
            " " & _
            " ISNULL(POIH.PalletDescr,'') As Pallet_Specifications, " & _
            " Pallet_Dimensions = (Case LTRIM(RTRIM(ISNULL(POIH.PalletDimn,''))) When '' Then '' Else Substring(ISNULL(POIH.PalletDimn,''),3,100) " & _
            "               +' '+ (Case Substring(ISNULL(POIH.PalletDimn,''),1,1) When '1' Then 'cm' Else 'inches' End) End), " & _
            " ISNULL(POIH.PalletQty,0) As No_of_Items_per_Pallet, ISNULL(POIH.PalletCBM,0) As Pallet_CBM, " & _
            " Pallet_Loadability = (Case When ISNULL(POIH.PalletQty,0) > 0 Then Convert(float, ISNULL(POIH.ItQtyContainer,0)) / ISNULL(POIH.PalletQty,0) Else 0 End), " & _
            " Pallet_Weight = (Case When ISNULL(POIH.PalletWt,0) > 0 Then lTrim(RTrim(Str(ISNULL(POIH.PalletWt,0),12,3))) " & _
            "               +' '+ (Case ISNULL(POIH.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End), " & _
            " Pallet_Barcode = lTrim(RTrim((Case lTrim(RTrim(POIH.PalletBarcodeValue)) When '' Then ''                 " & _
            "                                 Else Case lTrim(RTrim(POIH.PalletBarcodeValue)) when '' then ''    " & _
            "	                                    else lTrim(RTrim(ISNULL(POIH.PalletBarcode,''))) " & _
            "                                           +' '+ lTrim(RTrim(ISNULL(POIH.PalletBarcodeValue,'')))End  End))), " & _
            " " & _
            " ISNULL(umAdd.UserName,'') As Created_by, POHdr.recAddDt As Created_on, " & _
            " ISNULL(um.UserName,'') As Modified_by, POHdr.recDt As Modified_on, " & _
            " Color_Code =(Case POHdr.ColorID When 1 Then 'Yellow' When 2 Then 'Green' Else 'Red' End)," & _
            " ISNULL(POIH.ShippedQty,0) As Shipped_Quantity, ISNULL(POIH.ShippedValue,0) as Shipped_Value, " & _
            " POIH.ShipDt As Shipment_Date, " & _
            " Shipment_Delay_In_Days = (CASE WHEN POIH.ShipDt is not null AND DateDiff(dd, ISNULL(POIH.ExtendedDt,POIH.ConfirmDelDt), POIH.ShipDt) > 0 THEN DateDiff(dd, ISNULL(POIH.ExtendedDt,POIH.ConfirmDelDt), POIH.ShipDt) ELSE 0 END), " & _
            " Shipment_Delay_In_Weeks = (CASE WHEN POIH.ShipDt is not null AND DateDiff(wk, ISNULL(POIH.ExtendedDt,POIH.ConfirmDelDt), POIH.ShipDt) > 0 THEN DateDiff(wk, ISNULL(POIH.ExtendedDt,POIH.ConfirmDelDt), POIH.ShipDt) ELSE 0 END), " & _
            "  " & _
            " Balance_Quantity = (Case " & _
            "           When Convert(int,POHdr.Status) in (0,20,70) And ISNULL(POIH.Status,0) in (0,20) And ISNULL(POIH.Qty,0) >= ISNULL(POIH.ShippedQty,0) " & _
            "                           Then ( ISNULL(POIH.Qty,0) - ISNULL(POIH.ShippedQty,0) ) " & _
            "           Else 0 End), " & _
            " " & _
            " Shipment_Status = (Case When ISNULL(POIH.ShippedQty,0) <= 0 Then 'Not Shipped' " & _
            "                When ISNULL(POIH.ShippedQty,0) >= ISNULL(POIH.Qty,0) Then 'Shipped' " & _
            "                Else (Case When Convert(int,POHdr.Status) in (0,20,70) And ISNULL(POIH.Status,0) in (0,20) Then 'Part Shipped' " & _
            "                           Else 'Short Shipped' End) " & _
            "       End), " & _
            " ISNULL(POHdr.POCancelReasonID, '') as _H_POCancelReasonID, ISNULL(gdCancelReasonPO.MainDescr, POHdr.POCancelReasonDescr) as POCancelReasonDescr, " & _
            " ISNULL(POIH.POItemCancelReasonID, '') as _H_POItemCancelReasonID, ISNULL(gdCancelReasonPOItem.MainDescr, POIH.POItemCancelReasonDescr) as POItemCancelReasonDescr, " & _
            " POHdr.pRowID as _H_POID, ISNULL(POIH.pRowID,'') as _H_HdrID, ISNULL(POID.pRowID,'') as _H_DtlID, " & _
            " " & _
            " Convert(VarChar(100),null) as Invoice_No, Convert(Datetime,null) as Invoice_Date, " & _
            " Convert(Varchar(100),null) as Invoice_Status, Convert(Datetime,null) as Invoice_GoodReceiving_Date, Convert(Datetime,null) as Invoice_DocumentReceiving_Date, " & _
            " Convert(Varchar(100),null) as Invoice_Vessel_Name, Convert(Varchar(100),null) as Invoice_Vessel_Container_No, " & _
            " Convert(Varchar(100),null) as Invoice_AWB_BL_No, Convert(Datetime,null) as Invoice_AWB_BL_Date, " & _
            " Convert(Datetime,null) as Invoice_ETD, Convert(Datetime,null) as Invoice_SailOut_Date, Convert(Datetime,null) as Invoice_Vessel_ETA, " & _
            " Convert(Varchar(100),null) as Invoice_Ship_Via, Convert(Varchar(100),null) as Invoice_Port_Of_Loading, Convert(Varchar(100),null) as Invoice_Port_Of_Discharge, " & _
            " Convert(int,0) as Invoice_Payment_Lead_Days, Convert(Datetime,null) as Invoice_Payment_Due_Date, " & _
            " Convert(int,0) as Invoice_Payment_Overdue_Days, Convert(Datetime,null) as Invoice_Payment_Date, " & _
            " " & _
            " Original_Qty = dbo.POSKUQty(POIH.pRowID), ISNULL(gdPrjname.MainDescr,'') As Project_Name " & _
            " From POItemDtl POID " & _
            " Inner Join POItemHdr POIH on POIH.pRowID = POID.POItemHdrID " & _
            " Inner Join POHdr on POHdr.pRowID = POIH.POID " & _
            " Inner Join AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
            " Inner Join AssoHeader Ven On Ven.pRowID = POHdr.VendorID "
        strQry &= " Inner Join POStat on POStat.POID = POHdr.pRowID "
        strQry &= " Left Join AssoHeader co On co.pRowID = POHdr.CompanyID "
        strQry &= " Left Join AssoContact AssoBuy On AssoBuy.pRowID = POHdr.BuyerID "
        strQry &= " Left Join AssoContact Mer On Mer.pRowID = POHdr.MerchID "
        strQry &= " Left Join AssoDepartment AssoDept on AssoDept.AssoID = Cust.pRowID and AssoDept.pRowID = POHdr.DeptID "
        strQry &= " Left Join AssoAddress AssoAddShip On AssoAddShip.pRowID = POHdr.ShipTo "
        strQry &= " Left Join AssoAddress AssoAddBill On AssoAddBill.pRowID = POHdr.BillTo "
        strQry &= " Left Join AssoAddress gdCustBank On gdCustBank.pRowID = POHdr.CustomerBankID "
        strQry &= " Left Join AssoAddress gdVenBank On gdVenBank.pRowID = POHdr.VendorBankID "
        strQry &= " Left Join GenMst gdDept On gdDept.pGenRowID = AssoDept.DeptID "
        strQry &= " Left Join TeamHdr Team On Team.pRowID = POHdr.TeamID "
        strQry &= " Left Join UserMaster teamCo On teamCo.pUserID = team.COUserID "
        strQry &= " Left Join SubTeamHeader umMR on umMR.pRowID = POHdr.MRTeam "
        strQry &= " Left Join SubTeamHeader umLR on umLR.pRowID = POHdr.LRID "
        strQry &= " Left Join SubTeamHeader umQR on umQR.pRowID = POHdr.QRID "
        strQry &= " Left Join SubTeamHeader umQPA on umQPA.pRowID = POHdr.QPAID "
        strQry &= " Left Join UserMaster um On um.pUserID = POHdr.recUser "
        strQry &= " Left Join UserMaster umAdd On umAdd.pUserID = POHdr.recAddUser "
        strQry &= " Left Join GenMst GenC On GenC.pGenRowID = POHdr.CurrencyID "
        strQry &= " Left Join GenMst GenP On GenP.pGenRowID = POHdr.PriceTermID  "
        strQry &= " Left Join GenMst GenPay On GenPay.pGenRowID = POHdr.PaymentID "
        strQry &= " Left Join GenMst GenCVen On GenCVen.pGenRowID = POHdr.PurCurrencyID "
        strQry &= " Left Join GenMst GenPayVen On GenPayVen.pGenRowID = POHdr.PurPaymentID "
        strQry &= " Left Join GenMst GenS On GenS.pGenRowID = POHdr.ShipmentTerms  "
        strQry &= " Left Join GenMst GenSea On GenSea.pGenRowID = POHdr.SeasonID "
        strQry &= " Left Join GenMst gdPOLevel On gdPOLevel.GenID='350' And gdPOLevel.pGenRowID =  POHdr.POLevelID "
        strQry &= " Left Join GenMst gdPOCategory On gdPOCategory.GenID='450' And gdPOCategory.pGenRowID =  POHdr.POCatgID "
        strQry &= " Left Join ItemMst I1 on I1.pRowID = POIH.ItemID "
        strQry &= " Left join GenMst gdHdrClr On gdHdrClr.pGenRowID = POIH.ColorID And gdHdrClr.GenID = '010' "
        strQry &= " Left Join ItemMst I2 on I2.pRowID = POID.ItemID "
        strQry &= " Left join GenMst gdDtlClr On gdDtlClr.pGenRowID = POID.ColorID And gdDtlClr.GenID = '010' "
        strQry &= " Left join GenMst GenProd On GenProd.pGenRowID = I2.ProdID  "
        strQry &= " Left join GenMst GenProdSubCatg On GenProdSubCatg.pGenRowID = GenProd.chrVal3 "
        strQry &= " Left join GenMst GenProdCatg On GenProdCatg.pGenRowID = GenProdSubCatg.chrVal1 "
        strQry &= " Left join GenMst GenShip On GenShip.pGenRowID = POIH.ShipModeID "
        strQry &= " Left join GenMst GenPortL On GenPortL.pGenRowID = POIH.PortOfLoadingID "
        strQry &= " Left join GenMst GenPortD On GenPortD.pGenRowID = POIH.PortOfDischargeID "
        strQry &= " Left join GenMst gdUnitID On gdUnitID.pGenRowID = POIH.UnitID "
        strQry &= " Left join GenMst gdContainer On gdContainer.pGenRowID = POHdr.ContainerID "
        strQry &= " Left join sysData22 sysMP On sysMP.GenID = '40' And sysMP.MainID = POIH.MPType "
        strQry &= " Left Join GenMst gdCancelReasonPO On gdCancelReasonPO.GenID = '345' And gdCancelReasonPO.pGenRowID = POHdr.POCancelReasonID "
        strQry &= " Left Join GenMst gdCancelReasonPOItem On gdCancelReasonPOItem.GenID = '345' And gdCancelReasonPOItem.pGenRowID = POIH.POItemCancelReasonID  "
        strQry &= " Left Join GenMst gdPrjName On gdPrjName.GenID='485' And gdPrjName.pGenRowID =  POHdr.ProjectName "
        strQry &= " Left Join AssoHeader Ven2 On Ven2.pRowID = POHdr.VendorID2 " & _
            " Left outer join GenMst GenTheme On GenTheme.pGenRowID = I2.ThemeID " & _
            " Left outer join GenMst GenClass On GenClass.pGenRowID = I2.ClassificationID " & _
            " Left outer join GenMst GenFab On GenFab.pGenRowID = I2.FabricationProcedureID " & _
            " Left outer join GenMst GenBrand On GenBrand.pGenRowID = I2.BrandID " & _
            " Left outer join GenMst GenComp On GenComp.pGenRowID = I2.ComposID " & _
            " Left outer join GenMst GenQuot On GenQuot.pGenRowID = I2.QCatgID " & _
            " Left outer join GenMst gdSzGrp On gdSzGrp.pGenRowID = ISNULL(POIH.SizeGroupID, I2.SizeGroupID) " & _
            " Left outer Join TnAMasterRoute TnAMst on TnAMst.pRowID = ISNULL(I2.TnAID,ISNULL(Cust.WorkFlowID,GenProd.ChrVal2)) " & _
            " Left outer join GenMst GenWCareD On GenWCareD.pGenRowID = I2.WashcareDryingID" & _
            " Left outer join GenMst GenWCareW On GenWCareW.pGenRowID = I2.WashcareWashingID " & _
            " Left outer join GenMst GenWCareC On GenWCareC.pGenRowID = I2.WashcareColorfastnessID " & _
            " Left outer join GenMst GenWCareCl On GenWCareCl.pGenRowID = I2.WashcareCleaningID " & _
            " Left outer join GenMst GenWCareI On GenWCareI.pGenRowID = I2.WashcareIroningID "
        ' ==============================================================================================

        ' == Advance Search ============================================================================
        strQry &= " Where 1=1 " & strAddOnWhere


        ' == Finalize Query ============================================================================
        strQry = " SELECT t.*, Shipped_versus_Inspected_Quantity = (t.Shipped_Quantity - t.Inspected_Quantity_Till_Date) " & _
            " FROM (" & strQry & ") t " & _
            " WHERE 1=1 " & _
            " ORDER BY t.Buyer_PO_No"
        ' ------------------------------------------------------------
        ' ==============================================================================================
        Return strQry
    End Function

    Public Function GetAdditionalCriteria() As String
        Dim sSelQry, strValue, strValue1 As String
        sSelQry = ""
        If Val(arrParamString(23)) <> 49 Then
            sSelQry &= " AND " & MISReportFx.POFxn.GetUserInPOTeamCount(, , MISReportFx.ContactType, MISReportFx.UserID, MISReportFx.IsSrMgmt, MISReportFx.ContactID, MISReportFx.AssoContactID) & " > 0 "
            sSelQry &= " AND ISNULL(POHdr.MRTeam,'') <> '' "
        End If

        ' -- PO Types --------------------------------------------
        If Val(arrParamString(22)) > 0 Then
            If Val(arrParamString(22)) < 20 Then
                sSelQry &= " And Convert(int, POHdr.POType) < 20 "
            Else
                sSelQry &= " And Convert(int, POHdr.POType) = " & Val(arrParamString(22)) & " "
            End If
        End If

        sSelQry &= " And Convert(int, POHdr.POType) < 50 "
        If Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then
            sSelQry &= " And Convert(int, POHdr.POType) in (" & Trim(MISReportFx.CommonFxn.User.UserPreferences.Item("SOTypes")) & ") "
        End If
        ' -- End - PO Types --------------------------------------

        ' ------ Activity Filter ---------------------------------
        strValue = " POID.pRowID in (Select TnA.POItemDtlRowID From POTnA TnA " & _
            "   Where TnA.POItemDtlRowID = POID.pRowID ##WHERE##) "
        sSelQry &= MISReportFx.POFxn.GetActivityCriteriaFilter(arrParamString(20), strValue, Val(arrParamString(31)))
        ' ------ End Activity Filter ----------------------------

        ' -- Period ----------------------------------------------
        Select Case Val(arrParamString(24))
            Case 1, 2, 98, 99           ' 1 - Receiving Period; 2 - Buyer PO Date; 98 - Date of Modified; 99 - Date of Creation
                strValue = IIf(Val(arrParamString(24)) = 99, "recAddDt", IIf(Val(arrParamString(24)) = 98, "recDt", IIf(Val(arrParamString(24)) = 2, "BuyerPODt", "ReciptDate")))
                sSelQry &= " And POHdr." & strValue & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    " And DateAdd(d, -1, POHdr." & strValue & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "

            Case 82, 87                 ' 82 - PI Sent ON; 87 - LC Receipt ON
                strValue = IIf(Val(arrParamString(24)) = 87, "LCReceivedON", "PISentON")
                sSelQry &= " And POHdr." & strValue & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    " And DateAdd(d, -1, POHdr." & strValue & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "

            Case 11, 12, 13, 14, 15, 17, 18, 19
                If Val(arrParamString(24)) = 19 Then        ' 19 - Ship Date
                    strValue = "POIH.ShipDt"
                ElseIf Val(arrParamString(24)) = 18 Then    ' 18 - Shipment Target Date
                    strValue = "ISNULL(POIH.ShipTargetDt,POIH.ConfirmDelDt)"
                ElseIf Val(arrParamString(24)) = 17 Then    ' 17 - ETD
                    If blnShowCommercialInfo Then
                        strValue = "ISNULL(POIH.ETD,ISNULL(POIH.ExtendedDt,POIH.ConfirmDelDt))"
                    Else
                        strValue = "ISNULL(POIH.ETD,ISNULL(POIH.ExtendedDt,ISNULL(POIH.ShipTargetDt,POIH.ConfirmDelDt)))"
                    End If
                ElseIf Val(arrParamString(24)) = 15 Then    ' 15 - Latest Delivery Date
                    If blnShowCommercialInfo Then
                        strValue = "ISNULL(POIH.ExtendedDt,POIH.ConfirmDelDt)"
                    Else
                        strValue = "ISNULL(POIH.ExtendedDt,ISNULL(POIH.ShipTargetDt,POIH.ConfirmDelDt))"
                    End If
                ElseIf Val(arrParamString(24)) = 14 Then    ' 14 - Ext. Delivery Date
                    strValue = "POIH.ExtendedDt"
                ElseIf Val(arrParamString(24)) = 13 Then    ' 13 - Ex-Factory
                    strValue = "POIH.ExFactory"
                ElseIf Val(arrParamString(24)) = 12 Then    ' 12 - Confirmed for
                    strValue = "POIH.ConfirmDelDt"
                Else                                        ' 11 - Delivery Date
                    strValue = "POIH.DeliveryDt"
                End If
                sSelQry &= " And " & strValue & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    "       And DateAdd(d, -1, " & strValue & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "

            Case 6, 7, 9                   ' 6 - TnA Start Date; 7 - TnA End Date; 7 - TnA Generation Date
                strValue = IIf(Val(arrParamString(24)) = 6, "StartDt", IIf(Val(arrParamString(24)) = 7, "EndDt", "TnAAddDt"))
                sSelQry &= " And POID." & strValue & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    "       And DateAdd(d, -1, POID." & strValue & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " "

            Case 16                     ' 16 - Shipment Planned for
                sSelQry &= " And POIH.pRowID in (Select vslItm.POItemHdrRowID From VesselPOItemDtl vslItm " & _
                    "   Inner Join VesselHeader vsl on vsl.pRowID = vslItm.VesselHdrID " & _
                    "   Where vslItm.POItemHdrRowID = POIH.pRowID " & _
                    "       And vsl.ETD >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    "       And DateAdd(d, -1, vsl.ETD) < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " " & _
                    "   ) "

            Case 26, 27, 29                    ' 26 - TnA Start Date; 27 - TnA End Date; 29 - TnA Generation Date
                strValue = IIf(Val(arrParamString(24)) = 26, "StartDt", IIf(Val(arrParamString(24)) = 27, "EndDt", "TnAAddDt"))
                sSelQry &= " And POIH.pRowID in (Select POItemDtl.POItemHdrID From POItemDtl " & _
                    "   Where POItemDtl.POItemHdrID = POIH.pRowID " & _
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

                sSelQry &= " And POID.pRowID in (Select POTnA.POItemDtlRowID From POTnA " & _
                    "   Where POTnA.POItemDtlRowID = POID.pRowID " & _
                    "       And " & strValue & " >= " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), MISReportFx.DateFormat) & " " & _
                    "       And DateAdd(d, -1, " & strValue & ") < " & MISReportFx.CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), MISReportFx.DateFormat) & " " & _
                    "       " & strValue1 & " " & _
                    "   ) "
            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Period ----------------------------------------

        ' -- Order Type ------------------------------------------
        If Val(arrParamString(25)) > 0 Then sSelQry &= " and POHdr.OrderType = " & (Val(arrParamString(25)) - 1) & " "
        ' -- End - Order Type ------------------------------------

        ' -- Order Status ----------------------------------------
        Select Case Val(arrParamString(26))
            Case 0                  ' 0 - Open
                sSelQry &= " And Convert(int,POHdr.Status) in (0,20,70) And Convert(int,POIH.Status) in (0,20)  "
            Case 20                 ' 20 - Hold
                sSelQry &= " And ( ( Convert(int,POHdr.Status) in (20) And ISNULL(POIH.Status,0) in (0,20) ) Or ( Convert(int,POHdr.Status) in (0,20,70) And ISNULL(POIH.Status,0) = 20) ) "
            Case 10                 ' 10 - Pending to Approve
                If IsPOApprovalEnabled Then sSelQry &= " And ( Convert(int,POHdr.Status) in (0) And ISNULL(POIH.Status,0) in (0,20) ) "
            Case 70                 ' 70 - Approved
                If IsPOApprovalEnabled Then sSelQry &= " And ( Convert(int,POHdr.Status) in (70) And ISNULL(POIH.Status,0) in (0,20) ) "

            Case 50                  ' 50 - Cancelled
                sSelQry &= " And ((POHdr.Status = '50' And ISNULL(POIH.Status,0) <> 65) Or ISNULL(POIH.Status,0) = 50) "
            Case 65                  ' 65 - Closed
                sSelQry &= " And ( (POHdr.Status = '65' And ISNULL(POIH.Status,0) <> 50) Or ISNULL(POIH.Status,0) = 65) "

            Case 97                  ' 97 - Open POos
                sSelQry &= " And Convert(int,POHdr.Status) in (0,20,70) AND ISNULL(POIH.Status,0) in (0,20) AND ISNULL(POIH.Qty,0) > ISNULL(POIH.ShippedQty,0) "
            Case 98                  ' 98 - Business (Open, Shipped, Hold), i.e., Shipped + Balance to Ship > 0
                sSelQry &= " And ( ISNULL(POIH.ShippedQty,0) > 0 " & _
                    "                   Or ( " & _
                    "                           Convert(int,POHdr.Status) in (0,20,70) And ISNULL(POIH.Status,0) in (0,20) " & _
                    "                               And ISNULL(POIH.Qty,0) >= ISNULL(POIH.ShippedQty,0) " & _
                    "                       ) " & _
                    "           ) "

            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Order Status ----------------------------------

        ' -- Ship Status -----------------------------------------
        Select Case Val(arrParamString(27))
            Case 1                      ' 1 - Not Shipped
                sSelQry &= " And ISNULL(POIH.ShippedQty,0) <= 0 "

            Case 2                      ' 2 - Shipment Started
                sSelQry &= " And (ISNULL(POIH.ShippedQty,0) > 0) "

            Case 3                      ' 3 - Part Shipped
                sSelQry &= " And ( Convert(int,POHdr.Status) in (0,20,70) And ISNULL(POIH.Status,0) in (0,20) ) " & _
                    " And ISNULL(POIH.ShippedQty,0) > 0 And ISNULL(POIH.ShippedQty,0) < ISNULL(POIH.Qty,0) "

            Case 4                      ' 4 - Balance to Ship
                sSelQry &= " And ( Convert(int,POHdr.Status) in (0,20,70) And ISNULL(POIH.Status,0) in (0,20) ) " & _
                    " And ISNULL(POIH.ShippedQty,0) < ISNULL(POIH.Qty,0) "

            Case 7                      ' 7 - Short Shipped
                sSelQry &= " And ( Convert(int,POHdr.Status) in (50,65) Or ISNULL(POIH.Status,0) in (50,65) ) " & _
                    " And ISNULL(POIH.ShippedQty,0) > 0 And ISNULL(POIH.ShippedQty,0) < ISNULL(POIH.Qty,0) "

            Case 9                      ' 9 - Fully Shipped
                sSelQry &= " And (ISNULL(POIH.ShippedQty,0) > 0) And (ISNULL(POIH.ShippedQty,0) >= ISNULL(POIH.Qty,0) Or (ISNULL(POIH.ShippedQty,0) > 0 And ( Convert(int,POHdr.Status) in (50,65) Or ISNULL(POIH.Status,0) in (50,65) ) ) ) "
            Case Else                   ' ALL
                ' DO Nothing
        End Select
        ' -- End - Ship Status -----------------------------------

        ' -- Order Action ----------------------------------------
        Select Case Val(arrParamString(23))
            Case 81, 82                 ' 81 - PI Not Sent; 82 - PI Sent
                sSelQry &= " And POHdr.PISentOn is " & IIf(Val(arrParamString(23)) = 82, "not", "") & " Null "
            Case 86, 87                 ' 86 - LC not Received; 87 - LC Received
                sSelQry &= " And POHdr.LCReceivedOn is " & IIf(Val(arrParamString(23)) = 87, "not", "") & " Null "
            Case 85                     ' 85 - PI Sent, but LC not Received
                sSelQry &= " AND ISNULL(POHdr.LCNotRequired,0) < 1 AND POHdr.PISentOn IS NOT NULL AND POHdr.LCReceivedOn IS NULL "

            Case 80        ' 80 - Less Shipment Days Allowed
                sSelQry &= "  AND ISNULL(DateDiff(d, POID.StartDt, POID.EndDt),0) > 0 AND ISNULL(DateDiff(d, POID.StartDt, POID.EndDt),0) < ISNULL(TnAMst.CalenderDays,0) "

            Case 49        ' Pending to Allocate
                sSelQry &= " And POHdr.MRTeam is null "

            Case 41, 42              ' 41 - T & A not made; 42 - Me as Owner
                sSelQry &= " And POID.pRowID not in (Select POTnA.POItemDtlRowID From POTnA " & _
                    "                   Where POTnA.POItemDtlRowID = POID.pRowID) "
                If Val(arrParamString(23)) = 42 Then sSelQry &= " And " & MISReportFx.POFxn.GetUserInPOTeamCount(Val(MISReportFx.CommonFxn.Company.Company.Item("POTnAOwner")), , MISReportFx.ContactType, MISReportFx.UserID, MISReportFx.IsSrMgmt, MISReportFx.ContactID, MISReportFx.AssoContactID) & " > 0 "

            Case 44                  ' 44 - POs not Confirmed
                sSelQry &= " And POIH.ConfirmDelDt is Null "

            Case 36, 37              ' 36 - T&A is planned beyond End Date; 37 - T&A is planned beyond Latest Delivery Date
                strValue = IIf(Val(arrParamString(23)) = 37, "ISNULL(POIH.ExtendedDt,POIH.ConfirmDelDt)", "POID.EndDt")
                sSelQry &= " And POID.pRowID not in (Select POTnA.POItemDtlRowID From POTnA " & _
                    "                   Where POTnA.POItemDtlRowID = POID.pRowID" & _
                    "                       AND POTnA.PlanDt is not null AND DATEDIFF(dd, " & strValue & ", POTnA.PlanDt) > 0 " & _
                    "                   ) "

            Case 46, 47              ' 46 - POs having Material missing; 47 -POs having Less Material defined
                strValue = " (Select Count(*) From ItemCostsheet itmBOM Where itmBOM.ItemID = I2.pRowID And itmBOM.ComponentType = 1) "
                If Val(arrParamString(23)) = 47 Then
                    sSelQry &= " And " & strValue & " < ISNULL(GenProd.numVal5,0) "
                Else
                    sSelQry &= " And " & strValue & " < 1 "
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

                sSelQry &= " And POID.pRowID in (Select POTnA.POItemDtlRowID From POTnA " & _
                    "   Where POTnA.POItemDtlRowID = POID.pRowID " & _
                    "       And POTnA.ActualDt is null " & _
                    "       " & strValue1 & " " & _
                    "   ) "

            Case 31, 32                     ' 31 - Comments Unread, 32- Have Comments
                strValue = " Select cp1.pRowID, cp1.ContextType, cp1.ContextID " & _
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

                sSelQry &= " And (Select Count(*) from (" & strValue & ") c1 " & _
                    "               Where c1.ContextID = POHdr.pRowID "
                If Val(arrParamString(23)) = 31 Then
                    sSelQry &= " /* Comment Not Read by User */ " & _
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
                sSelQry &= "           ) > 0 "

            Case 60, 65                               ' 60 - PO Ready for Invoicing, 65 - Final Inspection Done, yet not shipped    
                sSelQry &= " And POIH.pRowID in (Select tbl.POItemHdrID " & _
                    "           From (" & MISReportFx.POFxn.GetShippablePOView(False, True) & ") tbl " & _
                    "           Where  tbl.POItemHdrID = POIH.pRowID) "
                If Val(arrParamString(23)) = 65 Then sSelQry &= " AND POIH.ShipDt IS NULL "

            Case 61, 62, 63, 66                    ' 61 - Invoice not made; 62 - Invoice made, but MR Approval pending; 63 - Invoice not Ready; 66 - Invoice Ready, but not Loaded
                strValue = "" : strValue1 = ""
                If Val(arrParamString(23)) = 62 Then            ' 62 - Invoice made, but MR Approval pending
                    strValue = " And inv.MRApproval is null "
                ElseIf Val(arrParamString(23)) = 63 Then        ' 63 - Invoice not Ready
                    strValue = " And invH.Status <> '20' "
                ElseIf Val(arrParamString(23)) = 66 Then        ' 66 - Invoice Ready, but not Loaded 
                    strValue = " And invH.Status = '20' And invH.AWBNo is null "
                End If
                sSelQry &= " And POIH.pRowID " & IIf(Val(arrParamString(23)) = 61, "not", "") & " in " & _
                    "           ( Select inv.POItemHdrID From InvoicePODtl inv " & _
                    "                   Inner Join InvoiceHdr invH on invH.pRowID = inv.InvHdrID And InvH.Status <> '50' " & _
                    "                   Where inv.POItemHdrID = POIH.pRowID " & strValue & " " & _
                    "           ) "

            Case 71, 79             ' 71 - Invoice Loaded, but not Shipped; 79 - Invoice Shipped
                sSelQry &= " And POIH.pRowID in " & _
                    "           ( Select inv.POItemHdrID From InvoicePODtl inv " & _
                    "                   Inner Join InvoiceHdr invH on invH.pRowID = inv.InvHdrID And InvH.Status = '20' " & _
                    "                   Inner Join VesselAWBDtl awb on awb.pRowID = invH.AWBNo " & _
                    "                   Inner Join VesselHeader vsl on vsl.pRowID = awb.VesselHdrID " & _
                    "                   Where inv.POItemHdrID = POIH.pRowID " & _
                    "                       And vsl.ActETD is " & IIf(Val(arrParamString(23)) = 79, "not", "") & " null   " & _
                    "           ) "

            Case 78        ' 78 - Intial Consolidation not done
                sSelQry &= " And POIH.pRowID not in (Select vslItm.POItemHdrRowID From VesselPOItemDtl vslItm " & _
                    "                   Where vslItm.POItemHdrRowID = POIH.pRowID) "
            Case 90, 91, 92, 93, 94, 95        ' T & A Can Not Generate (90 - All; 91 - Team(s) is missing; 92 - ConfirmDelDt is missing; 93 - ExFactory is missing; 94 - Production Route is missing; 95 - Material is missing )
                sSelQry &= " AND ISNULL(dbo.GetPOTnAMessage(POID.pRowID, " & (Val(arrParamString(23)) - 90) & "),'') <> '' "

            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Order Status ----------------------------------

        ' -- PO Level --------------------------------------------
        If Trim(arrParamString(28)) <> "" Then
            sSelQry &= " And POHdr.POLevelID = '" & Trim(arrParamString(28)) & "' "
        End If
        ' -- End - PO Level --------------------------------------

        '' -- Project Name-----------------------------------------
        'If Trim(arrParamString(34)) <> "" Then
        '    sSelQry &= " And POHdr.ProjectName = '" & Trim(arrParamString(34)) & "' "
        'End If
        '' -- End - Project Name------------------------------------

        ' -- Color Code  --------------------------------------------
        If Val(arrParamString(29)) > 0 Then sSelQry &= " And POHdr.ColorID = " & (Val(arrParamString(29)) - 1) & " "
        ' -- End - Color Code --------------------------------------

        ' -- Search ----------------------------------------------
        If Trim(arrParamString(46)) <> "" Then
            strValue = Trim(arrParamString(46))
            Select Case Val(arrParamString(30))
                Case 11             ' 11 - PO
                    sSelQry &= " And (POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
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
                    sSelQry &= " And (ISNULL(Cust.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(AssoBuy.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenDept.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "   ) "

                Case 13             ' 13 - Vendor
                    sSelQry &= " And (ISNULL(Ven.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(Mer.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "   ) "

                Case 14             ' 14 - Team
                    sSelQry &= " And (ISNULL(Team.TeamDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(teamCo.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(umMR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(umQR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(umLR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(umQPA.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "   ) "

                Case 16             ' 16 - Company
                    sSelQry &= " And (ISNULL(co.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' ) "

                Case 21             ' 21 - Item
                    sSelQry &= " And ( POIH.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POIH.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POIH.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POIH.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POIH.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POIH.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(I1.ItemNo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(I1.ItemNo,'') like '%" & Replace(MISReportFx.FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                        " Or ISNULL(I1.ItemDescr,'') like '%" & Replace(MISReportFx.FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                        " Or ISNULL(gdHdrClr.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or I2.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or I2.ItemNo like '%" & Replace(MISReportFx.FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                        " Or I2.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(gdDtlClr.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenProd.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenProdSubCatg.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenProdCatg.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "   ) "

                Case 22             ' 22 - Voyage
                    sSelQry &= " And ( POIH.Destination like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenShip.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenShip.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenPortL.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenPortL.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenPortD.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenPortD.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "   ) "

                Case 24             ' 24 - Packing
                    sSelQry &= " And ( lTrim(RTrim(lTrim(RTrim(ISNULL(POIH.BarCodeCaption,''))) +' '+ lTrim(RTrim(ISNULL(POIH.UPCNo,''))))) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case When ISNULL(POIH.CBM,0) > 0 Then lTrim(RTrim(Str(ISNULL(POIH.CBM,0),12,3))) Else '' End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case When ISNULL(POIH.Weight,0) > 0 Then lTrim(RTrim(Str(ISNULL(POIH.Weight,0),12,3))) +' '+ (Case ISNULL(POIH.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case LTRIM(RTRIM(ISNULL(POIH.OPDescr,''))) When '' Then '' Else Substring(ISNULL(POIH.OPDescr,''),3,100) +' '+ (Case Substring(ISNULL(POIH.OPDescr,''),1,1) When '1' Then 'cm' Else 'inches' End) End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case When ISNULL(POIH.OPCBM,0) > 0 Then lTrim(RTrim(Str(ISNULL(POIH.OPCBM,0),12,3))) Else '' End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case When ISNULL(POIH.OPWt,0) > 0 Then lTrim(RTrim(Str(ISNULL(POIH.OPWt,0),12,3))) +' '+ (Case ISNULL(POIH.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or lTrim(RTrim(ISNULL(POIH.MstPackBarcode,''))) +' '+ lTrim(RTrim(ISNULL(POIH.MstPackBarcodeValue,''))) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(POIH.IPDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case When ISNULL(POIH.IPCBM,0) > 0 Then lTrim(RTrim(Str(ISNULL(POIH.IPCBM,0),12,3))) Else '' End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case When ISNULL(POIH.IPWt,0) > 0 Then lTrim(RTrim(Str(ISNULL(POIH.IPWt,0),12,3))) +' '+ (Case ISNULL(POIH.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "   ) "


                Case Else           ' ALL
                    sSelQry &= " And (POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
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
                        " Or ISNULL(Team.TeamDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(teamCo.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(umMR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(umQR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(umLR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(umQPA.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " " & _
                        " Or POIH.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POIH.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POIH.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POIH.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POIH.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or POIH.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(I1.ItemNo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(I1.ItemNo,'') like '%" & Replace(MISReportFx.FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                        " Or ISNULL(I1.ItemDescr,'') like '%" & Replace(MISReportFx.FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                        " Or ISNULL(gdHdrClr.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or I2.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or I2.ItemNo like '%" & Replace(MISReportFx.FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                        " Or I2.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(gdDtlClr.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenProd.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenProdSubCatg.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenProdCatg.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " " & _
                        " Or POIH.Destination like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenShip.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenShip.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenPortL.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenPortL.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenPortD.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(GenPortD.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " " & _
                        " Or lTrim(RTrim(lTrim(RTrim(ISNULL(POIH.BarCodeCaption,''))) +' '+ lTrim(RTrim(ISNULL(POIH.UPCNo,''))))) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case When ISNULL(POIH.CBM,0) > 0 Then lTrim(RTrim(Str(ISNULL(POIH.CBM,0),12,3))) Else '' End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case When ISNULL(POIH.Weight,0) > 0 Then lTrim(RTrim(Str(ISNULL(POIH.Weight,0),12,3))) +' '+ (Case ISNULL(POIH.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case LTRIM(RTRIM(ISNULL(POIH.OPDescr,''))) When '' Then '' Else Substring(ISNULL(POIH.OPDescr,''),3,100) +' '+ (Case Substring(ISNULL(POIH.OPDescr,''),1,1) When '1' Then 'cm' Else 'inches' End) End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case When ISNULL(POIH.OPCBM,0) > 0 Then lTrim(RTrim(Str(ISNULL(POIH.OPCBM,0),12,3))) Else '' End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case When ISNULL(POIH.OPWt,0) > 0 Then lTrim(RTrim(Str(ISNULL(POIH.OPWt,0),12,3))) +' '+ (Case ISNULL(POIH.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or lTrim(RTrim(ISNULL(POIH.MstPackBarcode,''))) +' '+ lTrim(RTrim(ISNULL(POIH.MstPackBarcodeValue,''))) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(POIH.IPDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case When ISNULL(POIH.IPCBM,0) > 0 Then lTrim(RTrim(Str(ISNULL(POIH.IPCBM,0),12,3))) Else '' End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or (Case When ISNULL(POIH.IPWt,0) > 0 Then lTrim(RTrim(Str(ISNULL(POIH.IPWt,0),12,3))) +' '+ (Case ISNULL(POIH.WeightUnit,0) When 1 Then 'Lbs' Else 'Kgs' End) Else '' End) like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "   ) "
            End Select
        End If
        ' -- End - Search ----------------------------------------

        ' -- Item - New / Repeat ---------------------------------
        If Val(arrParamString(32)) > 0 Then
            sSelQry &= " And (Case When POIH.ItemRepeat is not null Then POIH.ItemRepeat Else dbo.IsSKURepeat(POIH.pRowID) End) " & IIf(Val(arrParamString(32)) = 1, " < 1", " > 0") & " "
        End If
        ' -- End - Item - New / Repeat ---------------------------

        ' -- Item Visibility -------------------------------------
        If Val(arrParamString(33)) > 0 Then sSelQry &= " And ISNULL(POIH.HotStatus,0) =  " & (Val(arrParamString(33)) - 1) & " "
        ' -- End - Item Visibility -------------------------------

        ' -- Day Slab --------------------------------------------
        ' If Trim(arrParamString(58)) <> "" Then sSelQry &= POTracking217_DaySlabFilter()
        ' -- End - Daye Slab -------------------------------------

        ' -- Selection Criteria ----------------------------------
        ' Customer; Buyer; Department; Customer Country
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CustomerID", Trim(arrParamString(81)))
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.BuyerID", Trim(arrParamString(83)))
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.DeptID", Trim(arrParamString(84)))
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(85)), "POHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.CustomerID And aAddr.AddrType = '01'  ##WHERE## )")


        ' Vendor; Vendor Contact; Vendor Country; Vendor Zone
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.VendorID", Trim(arrParamString(82)))
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MerchID", Trim(arrParamString(86)))
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(87)), "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE## )")
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("aAddr.ZoneID", Trim(arrParamString(88)), "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE## )")

        ' Product Category
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("GenProdSubCatg.chrVal1", Trim(arrParamString(89)))

        ' Product Sub Category
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("GenProd.chrVal3", Trim(arrParamString(90)))

        ' Product
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("I2.ProdID", Trim(arrParamString(91)))

        ' Team; MR; QR; LR; QPA
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.TeamID", Trim(arrParamString(92)))
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.MRTeam", Trim(arrParamString(93)))
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.QRID", Trim(arrParamString(94)))
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.LRID", Trim(arrParamString(95)))
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.QPAID", Trim(arrParamString(96)))

        ' Season; Currency; Price Term; Payment Term; Shipment Term
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.SeasonID", Trim(arrParamString(97)))
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.CurrencyID", Trim(arrParamString(98)))
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.PriceTermID", Trim(arrParamString(99)))
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.PaymentID", Trim(arrParamString(100)))
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.ShipmentTerms", Trim(arrParamString(101)))

        ' Base Material Category      
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("mm.CategoryID", Trim(arrParamString(102)), "POID.ItemID in (Select im.ItemID From vwItemMstMaterials im " & _
            " Inner Join MaterialMst mm On mm.pRowID = im.MaterialID " & _
            " Where im.ItemID = POID.ItemID ##WHERE## )")

        ' Base Material    
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("im.MaterialID", Trim(arrParamString(103)), "POID.ItemID in (Select im.ItemID From vwItemMstMaterials im " & _
            " Where im.ItemID = POID.ItemID ##WHERE## )")

        ' Production Route
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("I2.TnAID", Trim(arrParamString(104)))

        ' Composition
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("I2.ComposID", Trim(arrParamString(105)))

        ' Quota Category
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("I2.QCatgID", Trim(arrParamString(106)))

        ' Ship Via; Port of Loading; Port of Discharge
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POIH.ShipModeID", Trim(arrParamString(107)))
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POIH.PortOfLoadingID", Trim(arrParamString(108)))
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POIH.PortOfDischargeID", Trim(arrParamString(109)))

        ' Project Name
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("POHdr.ProjectName", Trim(arrParamString(110)))

        ' Activity
        strValue = " POID.pRowID in (Select TnA.POItemDtlRowID From POTnA TnA " & _
            " WHERE TnA.POItemDtlRowID = POID.pRowID ##WHERE##) "
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("TnA.ActivityID", arrParamString(111), strValue)

        ' Team Coordinator
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("Team.CoUserID", arrParamString(112))

        ' Theme
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("I2.ThemeID", Trim(arrParamString(113)))

        ' Size Group
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ISNULL(POIH.SizeGroupID, I2.SizeGroupID)", Trim(arrParamString(114)))

        ' Responsibility
        strValue = " POID.pRowID in (SELECT TnA.POItemDtlRowID FROM POTnA TnA " & _
            " INNER JOIN SubTeamHeader res ON res.pRowID = TnA.SubTeamID " & _
            " WHERE TnA.POItemDtlRowID = POID.pRowID ##WHERE##) "
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("res.HeadUserID", Trim(arrParamString(115)), strValue)

        ' Season + Part
        sSelQry &= MISReportFx.FrontObject.GetMultiSelectionHelp("ISNULL(POHdr.SeasonID, I2.SeasonID) + ')SI(' + ISNULL(I2.IntroCode2,'')", Trim(arrParamString(116)))
        ' -- End - Selection Criteria ----------------------------
        ' == End - Advance Search ======================================================================
        Return sSelQry
    End Function

    Private Function GetSelectedActivityList() As String
        Dim iLoop As Integer
        Dim strRtnVal As String
        Dim dt As DataTable

        dt = dtUserColumnName.DefaultView.ToTable(True, "ActivityID")
        strRtnVal = ""
        For iLoop = 0 To dt.Rows.Count - 1
            If Trim(dt.Rows(iLoop).Item("ActivityID")) = "" Then Continue For
            strRtnVal &= IIf(Trim(strRtnVal) = "", "", ",") & "'" & Trim(dt.Rows(iLoop).Item("ActivityID")) & "'"
        Next
        Return strRtnVal
    End Function
#End Region

End Class
