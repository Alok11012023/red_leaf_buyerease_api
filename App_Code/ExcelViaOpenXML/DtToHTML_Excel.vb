Imports System.IO
Imports System.Collections.Generic
Imports System.Linq
Imports System.Text
Imports System.Drawing
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet
Imports Draw = DocumentFormat.OpenXml.Drawing
Imports System.ComponentModel

Public Class DtToHTML_Excel

#Region " CLASS LEVEL VARIABLES & CONSTRUCTOR "
    Private CommonFxn As CommonLayer.Common
    Private FrontObject As BuyerEaseBH.FrontCommon
    Private _xlsWorkbook As SpreadsheetDocument

    Private dtUserColumnHdr, dtSkip As DataTable
    Private drData() As DataRow

    Private _strFilePath, _strImagePath, strRepID, strReportName, strFullSetText, strReportFooter As String
    Private _styleIndex, intContactType, intDtFormat, intReportMode As Integer

    Public Sub New(ByVal objCommon As CommonLayer.Common, Optional ByVal RepID As String = "", Optional ByVal strUReportName As String = "", Optional ByVal FullSetText As String = "", _
                       Optional ByVal ReportFooter As String = "", Optional ByVal drDetail() As DataRow = Nothing, Optional ByVal dtToSkip As DataTable = Nothing, _
                       Optional ByVal DtColumnToPrint As DataTable = Nothing)

        CommonFxn = objCommon
        FrontObject = New BuyerEaseBH.FrontCommon(CommonFxn)
        intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

        strRepID = RepID
        dtUserColumnHdr = DtColumnToPrint
        dtSkip = dtToSkip
        drData = drDetail
        strFullSetText = FullSetText
        strReportFooter = ReportFooter
        strReportName = strUReportName
    End Sub
#End Region

#Region " DTTOHTML "
    Public Sub MakeOpenXMLExcelFileWithFieldPicker(ByVal strExcelFilePath As String, ByVal strExcelFileName As String, Optional ByVal strSheetName As String = "Sheet1")

        If IsNothing(drData) OrElse IsNothing(dtUserColumnHdr) OrElse IsNothing(dtSkip) Then Exit Sub
        If dtUserColumnHdr.Rows.Count < 1 Then Exit Sub

        Dim strValue, strBGColor, strFile, strActivityID, strRowString, strLastRowString As String
        Dim intColLoop, intRowLoop, intRowLoopCount, intColLoopCount, intStyleIndex, intColumnWidth, intInnerCol, intInnerRow, intColMergeIndex, sumFieldPrecision, intFieldLength As Integer
        Dim lstInnerRow As List(Of Integer)
        Dim blnIsAlreadyAdded, blnCellCreated, blnApplicable As Boolean
        Dim dblGTotal() As Double
        Dim dtDataWithTable As DataTable

        ReDim dblGTotal(dtUserColumnHdr.Rows.Count - 1)

        intStyleIndex = ExcelStyle.StyleIndex.Default

        ' -- Create and Open XML Workbook ----------------------------------------
        CreateExcelFile(strExcelFilePath & strExcelFileName)
        ActivateExcelFile()
        If (_xlsWorkbook Is Nothing) Then Exit Sub
        ' ------------------------------------------------------------------------

        ' -- Add Header & Footer to the Sheet ------------------------------------
        'AddHeader(strSheetName, "Report Name : " & strReportName, "", "As On Date :" & DateTime.Today.ToString("dd-MMM-yyyy"), ExcelHelper.HeaderType.AllHeader)
        'AddFooter(strSheetName, "User Name : " & CommonFxn.User.Name, "Created By BuyerEase", "&P of &N", ExcelHelper.FooterType.AllFooter)
        ' ------------------------------------------------------------------------

        ' -- Populate Column Headings --------------------------------------------
        intColLoopCount = 0 : intStyleIndex = ExcelStyle.StyleIndex.BoldWrap
        For intColLoop = 0 To dtUserColumnHdr.Rows.Count - 1
            If dtUserColumnHdr.Rows(intColLoop).Item("FieldWidth") > 0 Then intColumnWidth = dtUserColumnHdr.Rows(intColLoop).Item("FieldWidth")
            CreateCell(strSheetName, Replace(Replace(dtUserColumnHdr.Rows(intColLoop).Item("ColumnName"), "_", " "), vbTab, " "), intColLoopCount + 1, 1, intColumnWidth, , intStyleIndex)
            If dtUserColumnHdr.Rows(intColLoop).Item("FieldType") = "T" Then
                CreateMergedCells(strSheetName, intColLoopCount + 1, 1, (intColLoopCount + Val(dtUserColumnHdr.Rows(intColLoop).Item("FieldPrecision"))), 1)
                intColLoopCount += Val(dtUserColumnHdr.Rows(intColLoop).Item("FieldPrecision"))
            Else
                intColLoopCount += 1
            End If

        Next
        ' ------------------------------------------------------------------------

        ' -- Populate Data -------------------------------------------------------
        intRowLoopCount = 2

        For intRowLoop = 0 To drData.Length - 1
            intColLoopCount = 0 : strValue = "" : lstInnerRow = New List(Of Integer) : intColMergeIndex = 0

            ' -- Suppress Duplicate Rows -----------------------------------------
            Do While intRowLoop < drData.Length
                strRowString = ""
                For intColLoop = 0 To dtUserColumnHdr.Rows.Count - 1
                    ' -- Calculate Grand Total ---------
                    If dtUserColumnHdr.Rows(intColLoop).Item("TotalFormula") > 0 Then       ' 1 - Count; 2 - Sum
                        blnIsAlreadyAdded = IsAlreadyAdded(dtSkip, dtUserColumnHdr.Rows(intColLoop).Item("ColumnNo"), drData(intRowLoop).Item(dtUserColumnHdr.Rows(intColLoop).Item("FormulaField")))
                        If Not blnIsAlreadyAdded Then
                            If dtUserColumnHdr.Rows(intColLoop).Item("TotalFormula") = 1 Then         ' Count
                                dblGTotal(intColLoop) += 1
                            ElseIf dtUserColumnHdr.Rows(intColLoop).Item("TotalFormula") = 2 Then         ' Sum
                                dblGTotal(intColLoop) += drData(intRowLoop).Item(dtUserColumnHdr.Rows(intColLoop).Item("FieldName"))
                            End If
                        End If
                    End If
                    ' ----------------------------------

                    If dtUserColumnHdr.Rows(intColLoop).Item("FieldFormula") < 1 Then
                        strRowString &= "|" & GetCellValueString(drData(intRowLoop), dtUserColumnHdr.Rows(intColLoop)) & "|"
                    End If
                Next
                If strRowString <> strLastRowString Then Exit Do
                intRowLoop += 1
            Loop
            If intRowLoop >= drData.Length Then Exit For
            ' --------------------------------------------------------------------

            For intColLoop = 0 To dtUserColumnHdr.Rows.Count - 1

                blnApplicable = True
                strActivityID = ""
                If strRepID = "217" Then
                    intFieldLength = Trim(dtUserColumnHdr.Rows(intColLoop).Item("FieldName")).Length
                    If intFieldLength > 10 Then
                        strActivityID = Trim(dtUserColumnHdr.Rows(intColLoop).Item("FieldName")).Substring(intFieldLength - 10, 10)
                    End If
                    If drData.CopyToDataTable.Columns.Contains("_h_Applicability_" & strActivityID) And Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~59")) > 0 Then
                        blnApplicable = IIf(drData(intRowLoop).Item("_h_Applicability_" & strActivityID) = "NA", False, True)
                    End If
                End If
                If Not blnApplicable Then
                    strValue = "N/A"
                Else
                    strValue = GetCellValueString(drData(intRowLoop), dtUserColumnHdr.Rows(intColLoop)) : intStyleIndex = ExcelStyle.StyleIndex.GeneralTopAligned
                End If
                Select Case Trim(dtUserColumnHdr.Rows(intColLoop).Item("FieldType"))
                    Case "D"
                        If Trim(strValue) <> "" Then intStyleIndex = ExcelStyle.StyleIndex.Date
                    Case "N"
                        If dtUserColumnHdr.Rows(intColLoop).Item("FieldPrecision") = 0 Then
                            intStyleIndex = ExcelStyle.StyleIndex.Numeric0
                        ElseIf dtUserColumnHdr.Rows(intColLoop).Item("FieldPrecision") = 2 Then
                            intStyleIndex = ExcelStyle.StyleIndex.Numeric2
                        ElseIf dtUserColumnHdr.Rows(intColLoop).Item("FieldPrecision") = 3 Then
                            intStyleIndex = ExcelStyle.StyleIndex.Numeric3
                        ElseIf dtUserColumnHdr.Rows(intColLoop).Item("FieldPrecision") = 4 Then
                            intStyleIndex = ExcelStyle.StyleIndex.Numeric4
                        Else
                            intStyleIndex = ExcelStyle.StyleIndex.GeneralTopAligned
                        End If
                    Case Else
                        If dtUserColumnHdr.Rows(intColLoop).Item("FieldWrap") = 1 Then
                            intStyleIndex = ExcelStyle.StyleIndex.Wrap
                        Else
                            intStyleIndex = ExcelStyle.StyleIndex.GeneralTopAligned
                        End If
                End Select

                strBGColor = GetColorCode(drData(intRowLoop), dtUserColumnHdr.Rows(intColLoop))
                If Trim(strBGColor) <> "" Then
                    intStyleIndex = GenerateFillStyleByStyleID(intStyleIndex, strBGColor, "", True, 1)
                End If

                Dim fld(), fldValue, fldType As String
                Dim fldWidth As Integer

                Try
                    'styleIndex = GenerateIndentStyleByStyleID(styleIndex, 2)
                    If Trim(dtUserColumnHdr.Rows(intColLoop).Item("FieldType")) = "T" Then
                        blnCellCreated = False

                        dtDataWithTable = GetDTDataWithTable(Replace(strValue, "&", "&amp;")) : intInnerRow = intRowLoopCount
                        intStyleIndex = ExcelStyle.StyleIndex.Wrap
                        If Not IsNothing(dtDataWithTable) Then
                            For Each dr As DataRow In dtDataWithTable.Rows : intInnerCol = intColLoopCount
                                For Each col As DataColumn In dtDataWithTable.Columns
                                    fld = dr(col).ToString.Split(New String() {")S("}, StringSplitOptions.None)
                                    fldValue = fld(0)
                                    fldType = fld(1)
                                    fldWidth = Val(fld(2))
                                    CreateCell(strSheetName, Replace(Replace(fldValue, ")LT(", "<"), ")GT(", ">"), intInnerCol + 1, intInnerRow, fldWidth, fldType, intStyleIndex)
                                    intInnerCol += 1
                                Next
                                intInnerRow += 1
                            Next

                            'CreateTableCell(dtDataWithTable, strSheetName, intColLoopCount + 1, intRowLoopCount, intColLoopCount + Val(dtUserColumnHdr.Rows(intColLoop).Item("FieldPrecision")), intInnerRow - 1)
                            If dtDataWithTable.Rows.Count > 0 AndAlso Not lstInnerRow.Contains(intInnerRow) Then lstInnerRow.Add(intInnerRow)
                        End If
                        intColLoopCount += Val(dtUserColumnHdr.Rows(intColLoop).Item("FieldPrecision")) - 1
                        'intRowLoopCount = innerRow
                    Else
                        CreateCell(strSheetName, Trim(Replace(Replace(strValue, "<br /> ", vbNewLine & vbNewLine), "<br />", vbNewLine & vbNewLine)), intColLoopCount + 1, intRowLoopCount, Val(dtUserColumnHdr.Rows(intColLoop).Item("FieldWidth")), Trim(dtUserColumnHdr.Rows(intColLoop).Item("FieldType")), intStyleIndex)
                    End If
                Catch ex As Exception
                    strValue = "Error: " & ex.Message
                    CreateCell(strSheetName, strValue, intColLoopCount + 1, intRowLoopCount)
                End Try

                'If dtUserColumnHdr.Rows(intColLoop).Item("TotalFormula") > 0 Then       ' 1 - Count; 2 - Sum
                '    blnIsAlreadyAdded = IsAlreadyAdded(dtSkip, dtUserColumnHdr.Rows(intColLoop).Item("ColumnNo"), drData(intRowLoop).Item(dtUserColumnHdr.Rows(intColLoop).Item("FormulaField")))
                '    If Not blnIsAlreadyAdded Then
                '        If dtUserColumnHdr.Rows(intColLoop).Item("TotalFormula") = 1 Then         ' Count
                '            dblGTotal(intColLoop) += 1
                '        ElseIf dtUserColumnHdr.Rows(intColLoop).Item("TotalFormula") = 2 Then         ' Sum
                '            dblGTotal(intColLoop) += drData(intRowLoop).Item(dtUserColumnHdr.Rows(intColLoop).Item("FieldName"))
                '        End If
                '    End If
                'End If
                intColLoopCount += 1
            Next
            ' ------------------ MERGING ROWS ----------------------------------
            If lstInnerRow.Count > 0 AndAlso lstInnerRow.Max > 1 Then
                For intLoop As Integer = 0 To dtUserColumnHdr.Rows.Count - 1
                    If Trim(dtUserColumnHdr.Rows(intLoop).Item("FieldType")) = "T" Then
                        intColMergeIndex += Val(dtUserColumnHdr.Rows(intLoop).Item("FieldPrecision"))
                        Continue For
                    End If
                    intColMergeIndex += 1
                    CreateMergedCells(strSheetName, intColMergeIndex, intRowLoopCount, intColMergeIndex, lstInnerRow.Max - 1)
                Next
                ' ------------------------------------------------------------------
                For i As Integer = intRowLoopCount To lstInnerRow.Max - 1
                    SetRowHeight(strSheetName, i, 20)
                Next
            End If

            intRowLoopCount += 1
            If lstInnerRow.Count > 0 Then intRowLoopCount = lstInnerRow.Max
            strLastRowString = strRowString
        Next

        ' -------------- PRINT GRAND TOTAL -------------------------------------
        strValue = "" : blnIsAlreadyAdded = False
        If dtUserColumnHdr.Select("TotalFormula > 0").Length > 0 Then
            For intColLoop = 0 To dtUserColumnHdr.Rows.Count - 1
                If UCase(Mid(dtUserColumnHdr.Rows(intColLoop).Item("FieldName"), 1, 3)) <> "_H_" Then

                    strValue = dblGTotal(intColLoop)
                    intStyleIndex = ExcelStyle.StyleIndex.Default

                    If dtUserColumnHdr.Rows(intColLoop).Item("TotalFormula") = 2 Then
                        intStyleIndex = ExcelStyle.StyleIndex.Numeric2
                    ElseIf dtUserColumnHdr.Rows(intColLoop).Item("TotalFormula") = 1 Then
                        intStyleIndex = ExcelStyle.StyleIndex.Numeric0
                    Else
                        strValue = ""
                    End If

                    If Not blnIsAlreadyAdded And Trim(strValue) = "" Then strValue = "Total" : blnIsAlreadyAdded = True
                    If dtUserColumnHdr.Rows(intColLoop).Item("FieldWidth") > 0 Then intColumnWidth = Val(dtUserColumnHdr.Rows(intColLoop).Item("FieldWidth"))

                    CreateCell(strSheetName, Replace(Replace(strValue, Chr(10), ""), Chr(13), " "), intColLoop + 1, intRowLoopCount, intColumnWidth, , intStyleIndex)
                End If
            Next
            intRowLoopCount += 1
        End If
        ' ----------------------------------------------------------------------

        '' ------------------------------------------------------------------------
        intColMergeIndex = 0
        sumFieldPrecision = 0
        If Not IsDBNull(dtUserColumnHdr.Compute("Sum(FieldPrecision)", "FieldType='T'")) AndAlso Not IsNothing(dtUserColumnHdr.Compute("Sum(FieldPrecision)", "FieldType='T'")) Then sumFieldPrecision = Val(dtUserColumnHdr.Compute("Sum(FieldPrecision)", "FieldType='T'"))

        intColMergeIndex = (dtUserColumnHdr.Rows.Count + sumFieldPrecision - Val(dtUserColumnHdr.Compute("Count(FieldPrecision)", "FieldType='T'")))
        If Trim(strFullSetText) <> "" Then
            intStyleIndex = ExcelStyle.StyleIndex.SmallWrapped
            CreateCell(strSheetName, "Criteria: " & Trim(strFullSetText), 1, intRowLoopCount, , , intStyleIndex)
            CreateMergedCells(strSheetName, 1, intRowLoopCount, intColMergeIndex, intRowLoopCount)
            intRowLoopCount += 1
        End If
        If Trim(strReportFooter) <> "" Then
            intStyleIndex = ExcelStyle.StyleIndex.SmallWrapped
            CreateCell(strSheetName, strReportFooter, 1, intRowLoopCount, , , intStyleIndex)
            CreateMergedCells(strSheetName, 1, intRowLoopCount, intColMergeIndex, intRowLoopCount)
            intRowLoopCount += 1
        End If
        ' ------------------------------------------------------------------------
        CloseExcelFile(strSheetName)
        ' ------------------------------------------------------------------------

    End Sub

    Private Function GetDTDataWithTable(ByVal strValue As String) As DataTable
        If Trim(strValue) = "" Then Exit Function
        Dim theReader As New StringReader(strValue)
        Dim theDataSet As New DataSet()
        Try
            theDataSet.ReadXml(theReader)
        Catch ex As Exception
            Exit Function
        End Try

        Return theDataSet.Tables(0)
    End Function

    Private Function GetCellValueString(ByVal dataRow As DataRow, ByVal configRow As DataRow) As String
        Dim intFieldPrecision As Integer
        Dim strNumberFormat, strFieldName, strFieldType, strColumnName As String
        Dim dateFlag As Boolean = False

        GetCellValueString = ""

        strFieldName = configRow.Item("FieldName")
        strFieldType = configRow.Item("FieldType")
        intFieldPrecision = configRow.Item("FieldPrecision")

        Try

            If IsDBNull(dataRow.Item(strFieldName)) Then
                GetCellValueString = ""
            Else
                If strFieldType = "D" Then
                    GetCellValueString = CommonFxn.DateCheck.DateToString(dataRow.Item(strFieldName))
                    If Trim(GetCellValueString) <> "" Then GetCellValueString = Convert.ToDateTime(GetCellValueString).ToOADate.ToString
                ElseIf strFieldType = "W" Then
                    GetCellValueString = Microsoft.VisualBasic.Format(dataRow.Item(strFieldName), "ddd")
                ElseIf strFieldType = "I" AndAlso Trim(dataRow.Item(strFieldName)) <> "" Then
                    GetCellValueString = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & Replace(Trim(dataRow.Item(strFieldName)), "/", "!~|")
                ElseIf strFieldType = "Z" And intFieldPrecision > 0 Then
                    GetCellValueString = FrontObject.removeZeros(dataRow.Item(strFieldName), intFieldPrecision)
                Else
                    GetCellValueString = dataRow.Item(strFieldName)
                End If
            End If
        Catch ex As Exception
            GetCellValueString = "Error: " & ex.Message
        End Try
    End Function
    Private Function ColorName2RGB(ByVal strColorName As String) As String
        Dim cc As New System.Drawing.ColorConverter
        Dim cn As System.Drawing.Color

        If Trim(strColorName) = "" Or Trim(strColorName).ToUpper() = "WHITE" Then Return ""

        Try
            cn = cc.ConvertFromString(strColorName)
            Return cn.ToArgb.ToString("x8")
        Catch ex As Exception
            Return ""
        End Try

    End Function
    Private Function GetColorCode(ByVal dataRow As DataRow, ByVal configRow As DataRow) As String
        If InStr("__217__217PO__217QA__221__016__127__", "_" & strRepID & "_") < 1 Then Return ""

        Dim strColorCode, arr(), strFieldName, strActivityCode, strFieldName2 As String
        Dim intDelayDays As Integer

        strFieldName = configRow.Item("FieldName")
        intDelayDays = 0 : strColorCode = "" : strActivityCode = ""
        arr = strFieldName.Split("_")
        If arr.Length > 1 Then strActivityCode = arr(1)

        If strRepID = "217QA" Then
            If UCase(Mid(strFieldName, 1, 4)) <> "STT_" Then Return ""
            strFieldName2 = "_h_COLOR_STAT_" & strActivityCode
            Try
                strColorCode = dataRow.Item(strFieldName2)
            Catch ex As Exception
            End Try
            strColorCode = ColorName2RGB(strColorCode)
            Return strColorCode

        ElseIf strRepID = "127" Then       ' Compliance Audit Listing
            If InStr("--marks_obtained--grade_achieved--", "-" & LCase(strFieldName) & "-") < 1 Then Return ""
            strFieldName2 = "_H_GradeColor"
            Try
                strColorCode = dataRow.Item(strFieldName2)
            Catch ex As Exception
            End Try
            strColorCode = ColorName2RGB(strColorCode)
            Return strColorCode

        ElseIf InStr("__217__217PO__016__", "_" & strRepID & "_") > 0 Then

            If UCase(Trim(strFieldName)) = "SEASON_WHEN_ORDER_EXPECTED" Then
                If Trim(dataRow.Item(strFieldName)) <> "" Then Return ColorName2RGB("#FFFF66")
            ElseIf UCase(Trim(strFieldName)) = "NO_OF_PO_RECEIVED" Then
                If Val(dataRow.Item(strFieldName)) > 0 Then Return ColorName2RGB("#33FF33")
            End If

            strFieldName2 = ""
            If UCase(Mid(strFieldName, 1, 4)) = "TGT_" Or UCase(Mid(strFieldName, 1, 4)) = "DAY_" Then
                strFieldName2 = "_h_TGT_COLOR_STAT_" & strActivityCode
            ElseIf UCase(Mid(strFieldName, 1, 9)) = "STARTTGT_" Or UCase(Mid(strFieldName, 1, 5)) = "DAYS_" Then
                strFieldName2 = "_h_StartTGT_COLOR_STAT_" & strActivityCode
            ElseIf UCase(Mid(strFieldName, 1, 4)) = "ACT_" Then '' Or UCase(Mid(strFieldName, 1, 4)) = "DAY_" Then
                strFieldName2 = "_h_ACT_COLOR_STAT_" & strActivityCode
            ElseIf UCase(Mid(strFieldName, 1, 9)) = "STARTACT_" Then '' Or UCase(Mid(strFieldName, 1, 5)) = "DAYS_" Then
                strFieldName2 = "_h_StartACT_COLOR_STAT_" & strActivityCode
            ElseIf UCase(Mid(strFieldName, 1, 9)) = "STARTACT_" Then '' Or UCase(Mid(strFieldName, 1, 5)) = "DAYS_" Then
                strFieldName2 = "_h_StartACT_COLOR_STAT_" & strActivityCode
            ElseIf UCase(Trim(strFieldName)) = "SEASON_WHEN_ORDER_EXPECTED" Or UCase(Trim(strFieldName)) = "NO_OF_PO_RECEIVED" Then
                strFieldName2 = "_h_" & strFieldName & "_COLOR_CODE_"
            End If
            If Trim(strFieldName2) = "" Then Return ""

            Try
                strColorCode = dataRow.Item(strFieldName2)
            Catch ex As Exception
            End Try
            strColorCode = ColorName2RGB(strColorCode)
            Return strColorCode
        End If

        If strRepID <> "221" Then Return ""
        If strRepID = "221" And UCase(Mid(strFieldName, 1, 8)) = "REMARKS_" Then
            If Not IsDBNull(dataRow.Item("ACT_" & strActivityCode)) Then        ' Activity Comppleted
                strColorCode = "green"
            ElseIf IsDBNull(dataRow.Item("ACT_" & strActivityCode)) And Not IsDBNull(dataRow.Item("STARTACT_" & strActivityCode)) Then  ' Submitted, but approval pending
                If IsDBNull(dataRow.Item("TGT_" & strActivityCode)) Then Return ""
                intDelayDays = DateDiff(DateInterval.Day, dataRow.Item("TGT_" & strActivityCode), Now())
                If intDelayDays < 1 Then Return ""
                strColorCode = "orange"
            ElseIf IsDBNull(dataRow.Item("ACT_" & strActivityCode)) And IsDBNull(dataRow.Item("STARTACT_" & strActivityCode)) Then  ' Pending to Submit
                If IsDBNull(dataRow.Item("STARTTGT_" & strActivityCode)) Then Return ""
                intDelayDays = DateDiff(DateInterval.Day, dataRow.Item("STARTTGT_" & strActivityCode), Now())
                If intDelayDays < 1 Then Return ""
                strColorCode = "yellow"
            End If
            strColorCode = ColorName2RGB(strColorCode)
            Return strColorCode

        End If

        If IsDBNull(dataRow.Item(strFieldName)) Then Return ""

        If UCase(Mid(strFieldName, 1, 4)) = "TGT_" Then
            strFieldName2 = "ACT_" & strActivityCode
            If Not IsDBNull(dataRow.Item(strFieldName2)) Then Return ""
            intDelayDays = DateDiff(DateInterval.Day, dataRow.Item(strFieldName), Now())

        ElseIf UCase(Mid(strFieldName, 1, 9)) = "STARTTGT_" Then
            strFieldName2 = "STARTACT_" & strActivityCode
            If Not IsDBNull(dataRow.Item(strFieldName2)) Then Return ""
            intDelayDays = DateDiff(DateInterval.Day, dataRow.Item(strFieldName), Now())

        ElseIf UCase(Mid(strFieldName, 1, 4)) = "ACT_" Then
            strFieldName2 = "TGT_" & strActivityCode
            If IsDBNull(dataRow.Item(strFieldName2)) Then Return ""
            intDelayDays = DateDiff(DateInterval.Day, dataRow.Item(strFieldName2), dataRow.Item(strFieldName))

        ElseIf UCase(Mid(strFieldName, 1, 9)) = "STARTACT_" Then
            strFieldName2 = "STARTTGT_" & strActivityCode
            If IsDBNull(dataRow.Item(strFieldName2)) Then Return ""
            intDelayDays = DateDiff(DateInterval.Day, dataRow.Item(strFieldName2), dataRow.Item(strFieldName))

        Else
            Return ""
        End If

        If intDelayDays > 10 Then
            strColorCode = ColorName2RGB("orange")
        ElseIf intDelayDays > 0 Then
            strColorCode = ColorName2RGB("yellow")
        End If

        Return strColorCode
    End Function
    Private Function IsAlreadyAdded(ByRef dt00 As DataTable, ByVal strColNo As String, ByVal strFormulaFieldValue As String) As Boolean
        IsAlreadyAdded = dt00.Select("ColumnNo = '" & Trim(strColNo) & "' And FormulaFieldValue = '" & Trim(strFormulaFieldValue) & "' ").Length > 0
        If IsAlreadyAdded Then Return True

        '' Add to dt00
        Dim drow As DataRow
        drow = dt00.NewRow()
        drow.Item("ColumnNo") = Trim(strColNo)
        drow.Item("FormulaFieldValue") = Trim(strFormulaFieldValue)
        dt00.Rows.Add(drow)
    End Function
#End Region

#Region " EXCEL FILE CREATION "

#Region " CREATE EXCEL FILE "
    Private Sub CreateExcelFile(ByVal strFilePath As String, Optional ByVal strSheetName As String = "Sheet1")

        If Trim(strFilePath) = "" Then Exit Sub
        _strFilePath = strFilePath
        Using _xlsWorkbook = ExcelHelper.CreateWorkbook(Trim(strFilePath))

            If (_xlsWorkbook Is Nothing) Then Exit Sub

            '' --------------- CREATE BASIC STYLE SHEET ---------------------
            ExcelStyle.AddBasicStyles(_xlsWorkbook)
            '' --------------------------------------------------------------

            '' --------------- CREATE WORKSHEET -----------------------------
            ExcelHelper.AddWorksheet(_xlsWorkbook, strSheetName)
            '' --------------------------------------------------------------

            ExcelHelper.SetPageMargins(_xlsWorkbook, strSheetName)
            ExcelHelper.SetPageSetup(_xlsWorkbook, strSheetName, OrientationValues.Landscape, ExcelHelper.PaperSize.A4)

            _xlsWorkbook.Close()

        End Using
    End Sub
#End Region

#Region " ACTIVATE / CLOSE EXCEL FILE "
    Private Sub ActivateExcelFile(Optional ByVal sFilePath As String = "")
        If Trim(sFilePath) <> "" Then _strFilePath = Trim(sFilePath)
        If Trim(_strFilePath) = "" OrElse Not File.Exists(_strFilePath) Then Exit Sub
        _xlsWorkbook = ExcelHelper.ActivateExcelFile(_strFilePath)
    End Sub
    Private Sub CloseExcelFile(ByVal WorkSheetName As String)
        If Trim(WorkSheetName) = "" Then Exit Sub

        Dim worksheet As DocumentFormat.OpenXml.Spreadsheet.Worksheet
        worksheet = ExcelHelper.GetWorkSheet(_xlsWorkbook, WorkSheetName)

        If IsNothing(worksheet) Then Exit Sub

        worksheet.Save()
        ExcelHelper.CloseExcelFile(_xlsWorkbook)
    End Sub
#End Region

#Region " CREATE CELL "
    Private Function CreateCell(ByVal WorkSheetName As String, ByVal strValue As String, ByVal iColIndex As Integer, ByVal iRowIndex As Integer, _
                                Optional ByVal columnWidth As Integer = 0, Optional ByVal strFieldType As String = "", Optional ByVal styleIndex As UInt32 = Nothing, _
                                Optional ByVal hLinkUri As String = "", Optional ByVal isExternal As Boolean = False) As Boolean

        Dim worksheet As DocumentFormat.OpenXml.Spreadsheet.Worksheet

        worksheet = ExcelHelper.GetWorkSheet(_xlsWorkbook, WorkSheetName) ' worksheetPart.Worksheet ''  _xlsWorkbook.WorkbookPart.WorksheetParts.First().Worksheet

        If IsNothing(worksheet) Then Return False

        If Trim(strFieldType).ToUpper() = "I" Then
            If Trim(strRepID) <> "QI018" Then strValue = CreateOptimizedImage(strValue, IIf(columnWidth > 0, columnWidth * 10, 64), 100)
            InsertImage(strValue, WorkSheetName, iColIndex, iRowIndex, IIf(columnWidth > 0, columnWidth, 64), 100, 0, 0, hLinkUri, isExternal, IIf(Trim(strRepID) = "QI018", True, False))
            Return True
        End If

        ExcelHelper.SetStringCellValue(worksheet, iColIndex, iRowIndex, strValue, strFieldType, styleIndex, hLinkUri, False)
        If columnWidth > 0 Then ExcelHelper.SetColumnWidth(worksheet, iColIndex, columnWidth)

        Return True

    End Function

    Private Function CreateTableCell(ByVal dtCell As DataTable, ByVal strSheetName As String, _
                                     ByVal ColStartIndex As Integer, ByVal RowStartIndex As Integer, ByVal ColEndIndex As Integer, ByVal RowEndIndex As Integer) As Boolean

        If IsNothing(_xlsWorkbook) OrElse IsNothing(dtCell) OrElse dtCell.Rows.Count < 1 Then Return False


        Dim worksheetPart = DirectCast(_xlsWorkbook.WorkbookPart.GetPartById( _
                            _xlsWorkbook.WorkbookPart.Workbook.Sheets.Elements(Of Sheet)().[Single](Function(s) s.Name = strSheetName).Id.Value), Packaging.WorksheetPart)

        Dim strTablePartID As String = "rIdTD" & (worksheetPart.GetPartsOfType(Of TableDefinitionPart).Count + 1).ToString
        Dim tableDefinitionPart = worksheetPart.AddNewPart(Of TableDefinitionPart)(strTablePartID)


        Dim worksheet = worksheetPart.Worksheet

        Dim table = ExcelHelper.CreateTable(_xlsWorkbook, strSheetName, ColStartIndex, RowStartIndex, ColEndIndex, RowEndIndex)
        Dim tblCols As New TableColumns
        Dim tblCol As TableColumn
        Dim iLoop As Integer = 1

        For Each cols As DataColumn In dtCell.Columns
            tblCol = New TableColumn With { _
                .Id = iLoop, _
                .Name = cols.ColumnName _
                }
            tblCols.Append(tblCol)
            iLoop += 1
        Next

        Dim tblStyle As New TableStyleInfo With {.Name = "TableStyleMedium15", .ShowFirstColumn = False, .ShowLastColumn = False, .ShowRowStripes = True, .ShowColumnStripes = False}

        table.Append(tblCols)
        table.Append(tblStyle)
        tableDefinitionPart.Table = table

        Dim tblParts = worksheet.GetFirstChild(Of TableParts)()

        If IsNothing(tblParts) Then
            tblParts = New TableParts
            If IsNothing(worksheet.GetFirstChild(Of Drawing)()) Then
                worksheet.Append(tblParts)
            Else
                worksheet.InsertAt(tblParts, 7)
            End If
        End If

        Dim tblPart As New TablePart With { _
            .Id = strTablePartID _
            }

        tblParts.Append(tblPart)

        _xlsWorkbook.WorkbookPart.Workbook.Save()

        Return True
    End Function

#End Region

#Region " CREATE MERGED CELL "
    Private Sub CreateMergedCells(ByVal strSheetName As String, ByVal ColStartIndex As Integer, _
                    ByVal RowStartIndex As Integer, ByVal ColEndIndex As Integer, ByVal RowEndIndex As Integer)

        Dim worksheetPart = ExcelHelper.GetWorkSheetPart(_xlsWorkbook, strSheetName)
        If IsNothing(worksheetPart) Then Exit Sub
        ExcelHelper.CreateMergedCells(worksheetPart.Worksheet, ColStartIndex, RowStartIndex, ColEndIndex, RowEndIndex)
    End Sub
#End Region

#Region " MANAGE ROW "
    Private Sub SetRowHeight(ByVal strSheetName As String, ByVal rowIndex As Int32, ByVal height As Int32)
        Dim worksheet As DocumentFormat.OpenXml.Spreadsheet.Worksheet

        worksheet = ExcelHelper.GetWorkSheet(_xlsWorkbook, strSheetName)
        If IsNothing(worksheet) Then Exit Sub

        ExcelHelper.SetRowHeight(worksheet, rowIndex, height)
    End Sub
#End Region

#Region " ADD HEADER / FOOTER "
    Private Sub SetSheetView(ByVal strSheetName As String)
        ActivateExcelFile()
        'ExcelHelper.SetSheetView(_xlsWorkbook, strSheetName)
        CloseExcelFile(strSheetName)
    End Sub
    Private Sub AddHeader(ByVal strSheetName As String, ByVal LeftHeaderText As String, ByVal CenterHeaderText As String, ByVal RightHeaderText As String, ByVal hType As ExcelHelper.HeaderType)
        Dim worksheetPart = ExcelHelper.GetWorkSheetPart(_xlsWorkbook, strSheetName)
        If IsNothing(worksheetPart) Then Exit Sub
        ExcelHelper.AddHeader(worksheetPart.Worksheet, LeftHeaderText, CenterHeaderText, RightHeaderText, hType)
    End Sub
    Private Sub AddFooter(ByVal strSheetName As String, ByVal LeftFooterText As String, ByVal CenterFooterText As String, ByVal RightFooterText As String, ByVal fType As ExcelHelper.FooterType)
        If IsNothing(_xlsWorkbook) Then Exit Sub

        Dim worksheetPart = DirectCast(_xlsWorkbook.WorkbookPart.GetPartById( _
                            _xlsWorkbook.WorkbookPart.Workbook.Sheets.Elements(Of Sheet)().[Single](Function(s) s.Name = strSheetName).Id.Value), Packaging.WorksheetPart)
        ExcelHelper.AddFooter(worksheetPart.Worksheet, LeftFooterText, CenterFooterText, RightFooterText, fType)

    End Sub
#End Region

#Region " INSERT IMAGE IN CELL "
    Private Sub InsertImage(ByVal imageFileName As String, ByVal strSheetName As String, _
                           ByVal colIndex As Integer, ByVal rowIndex As Integer, _
                           ByVal maxWidth As Integer, ByVal maxHeight As Integer, _
                           ByVal offsetX As Integer, ByVal offsetY As Integer, ByVal hLinkUri As String, ByVal isExternal As Boolean, ByVal setColWidth As Boolean)
        If IsNothing(_xlsWorkbook) Then Exit Sub

        Dim worksheetPart = DirectCast(_xlsWorkbook.WorkbookPart.GetPartById( _
                            _xlsWorkbook.WorkbookPart.Workbook.Sheets.Elements(Of Sheet)().[Single](Function(s) s.Name = strSheetName).Id.Value), Packaging.WorksheetPart)

        ExcelHelper.InsertImage(worksheetPart, imageFileName, colIndex, rowIndex, maxWidth, maxHeight, offsetX, offsetY, hLinkUri, isExternal, setColWidth)
    End Sub
#End Region

#Region " CREATE DYNAMIC STYLE SHEET "
    Public Sub CreateStyleSheet(Optional ByVal _iNumberFormatID As Integer = 0, _
                                        Optional ByVal strFormatCode As String = "", _
                                        Optional ByVal _FontSize As Integer = 9, _
                                        Optional ByVal _FontName As String = "Arial", _
                                        Optional ByVal _IsBold As Boolean = False, _
                                        Optional ByVal _IsItalic As Boolean = False, _
                                        Optional ByVal _IsUnderline As Boolean = False, _
                                        Optional ByVal _ApplyAlignment As Boolean = True, _
                                        Optional ByVal _ApplyNumberFormat As Boolean = True, _
                                        Optional ByVal _FormatId As Integer = 0, _
                                        Optional ByVal _ForeColor As String = "", _
                                        Optional ByVal _BackColor As String = "", _
                                        Optional ByVal _ApplyFill As Boolean = False, _
                                        Optional ByVal _PatternType As Integer = 0, _
                                        Optional ByVal _IsLeft As Boolean = False, _
                                        Optional ByVal _IsRight As Boolean = False, _
                                        Optional ByVal _IsTop As Boolean = False, _
                                        Optional ByVal _IsBottom As Boolean = False, _
                                        Optional ByVal _IsDiagonal As Boolean = False, _
                                        Optional ByVal _Vertical As Integer = 0, _
                                        Optional ByVal _Horizontal As Integer = 0, _
                                        Optional ByVal _WrapText As Boolean = False)

        If (_xlsWorkbook Is Nothing) Then Exit Sub
        ExcelStyle.CreateStyle(_xlsWorkbook, _iNumberFormatID, strFormatCode, _FontSize, _FontName, _IsBold, _IsItalic, _
                                _IsUnderline, _ApplyAlignment, _ApplyNumberFormat, _FormatId, _ForeColor, _BackColor, _ApplyFill, _PatternType, _IsLeft, _
                                _IsRight, _IsTop, _IsBottom, _IsDiagonal, _Vertical, _Horizontal, _WrapText)
        _styleIndex = ExcelStyle.NewStyleIndex

    End Sub

    Dim _dictionaryFillStyles As New Dictionary(Of List(Of String), String)
    Dim _dictionaryIndentStyle As New Dictionary(Of List(Of String), String)

    Public Function GenerateFillStyleByStyleID(ByVal iStyle As Integer, _
                                                  ByVal ForeColor As String, _
                                                  ByVal BackColor As String, _
                                                  Optional ByVal ApplyFill As Boolean = True, _
                                                  Optional ByVal Pattern As Integer = 0) As Integer

        If (_xlsWorkbook Is Nothing) Then Exit Function

        Dim fillKey As New List(Of String)
        fillKey.Add(iStyle)
        fillKey.Add(ForeColor)
        fillKey.Add(BackColor)
        fillKey.Add(ApplyFill)
        fillKey.Add(Pattern)

        For Each lstKey As List(Of String) In _dictionaryFillStyles.Keys
            If lstKey.Item(0) = fillKey.Item(0) AndAlso lstKey.Item(1) = fillKey.Item(1) _
                AndAlso lstKey.Item(2) = fillKey.Item(2) AndAlso lstKey.Item(3) = fillKey.Item(3) AndAlso lstKey.Item(4) = fillKey.Item(4) Then Return _dictionaryFillStyles.Item(lstKey)
        Next

        _styleIndex = ExcelStyle.GenerateFillStyleByStyleID(_xlsWorkbook, iStyle, ForeColor, BackColor, ApplyFill, Pattern)

        _dictionaryFillStyles.Add(fillKey, _styleIndex)

        Return _styleIndex
    End Function

    Public Function GenerateIndentStyleByStyleID(ByVal iStyle As Integer, _
                                                       Optional ByVal iIndent As Integer = 0) As Integer

        If (_xlsWorkbook Is Nothing) Then Exit Function

        Dim indentKey As New List(Of String)
        indentKey.Add(iStyle)
        indentKey.Add(iIndent)

        For Each lstKey As List(Of String) In _dictionaryIndentStyle.Keys
            If lstKey.Item(0) = indentKey.Item(0) AndAlso lstKey.Item(1) = indentKey.Item(1) Then Return _dictionaryIndentStyle.Item(lstKey)
        Next

        _styleIndex = ExcelStyle.GenerateIndentStyleByStyleID(_xlsWorkbook, iStyle, iIndent)

        _dictionaryIndentStyle.Add(indentKey, _styleIndex)

        Return _styleIndex
    End Function
#End Region

#End Region

#Region " SUPPORT FUNCTIONS "
    Public Function CreateOptimizedImage(ByVal lcFilename As String, Optional ByVal lnWidth As Integer = 144, Optional ByVal lnHeight As Integer = 144, Optional ByVal lcTempFilename As String = "", Optional ByVal isOrignal As Boolean = False) As String

        If Trim(lcFilename) = "" Then Return ""

        Dim bmp As System.Drawing.Bitmap
        If Not isOrignal Then
            bmp = FrontObject.CreateBitmap(lcFilename, lnWidth, lnHeight)
        Else : bmp = New System.Drawing.Bitmap(lcFilename)
        End If

        If lcTempFilename = "" Then
            lcFilename = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "temp.jpg"
        Else : lcFilename = lcTempFilename
        End If

        Try
            bmp.Save(lcFilename, System.Drawing.Imaging.ImageFormat.Jpeg)
            bmp.Dispose()
            Return lcFilename
        Catch ex As Exception
            Return ""
        End Try

    End Function
#End Region

End Class



