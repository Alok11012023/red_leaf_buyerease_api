Imports Microsoft.VisualBasic
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet
Imports Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet
Imports Draw = DocumentFormat.OpenXml.Drawing
Imports System.Collections.Generic
Imports System.Linq
Imports System.IO

Public Class OpenXMLCommon
    Private CommonFxn As CommonLayer.Common
    Private FrontObject As BuyerEaseBH.FrontCommon
    Private _xlsWorkbook As SpreadsheetDocument
    Private _strFilePath, _strImagePath As String
    Private _styleIndex As Integer

    Public Property SpreadSheet() As SpreadsheetDocument
        Get
            Return _xlsWorkbook
        End Get
        Set(ByVal value As SpreadsheetDocument)
            _xlsWorkbook = value
        End Set
    End Property


    Public Sub New(ByVal objCommon As CommonLayer.Common)
        CommonFxn = objCommon
        FrontObject = New BuyerEaseBH.FrontCommon(CommonFxn)
    End Sub

#Region " EXCEL FILE CREATION "

#Region " CREATE EXCEL FILE "
    Public Function CreateExcelFile(ByVal strFilePath As String, Optional ByVal strSheetName As String = "Sheet1", _
                                    Optional ByVal paperOrientation As OrientationValues = OrientationValues.Landscape, Optional ByVal paperSize As ExcelHelper.PaperSize = ExcelHelper.PaperSize.A4) As Boolean

        If Trim(strFilePath) = "" Then Return False
        _strFilePath = strFilePath
        Using _xlsWorkbook = ExcelHelper.CreateWorkbook(Trim(strFilePath))

            If (_xlsWorkbook Is Nothing) Then Return False

            '' --------------- CREATE BASIC STYLE SHEET ---------------------
            ExcelStyle.AddBasicStyles(_xlsWorkbook)
            '' --------------------------------------------------------------

            '' --------------- CREATE WORKSHEET -----------------------------
            'ExcelHelper.AddWorksheet(_xlsWorkbook, strSheetName)
            If strSheetName <> "" Then
                CreateSheet(_xlsWorkbook, strSheetName)
                '' --------------------------------------------------------------

                'SetPageMargins(_xlsWorkbook, strSheetName)
                'SetPageSetup(_xlsWorkbook, strSheetName, paperOrientation, paperSize)
            End If

            _xlsWorkbook.Close()

        End Using
        Return True
    End Function
    Public Function CreateExcelFile(ByVal strFromFilePath As String, ByVal strToFilePath As String, ByVal bOverWrite As Boolean) As Boolean
        If Trim(strFromFilePath) = "" OrElse Trim(strToFilePath) = "" Then Return False
        _strFilePath = strFromFilePath

        Try
            File.Copy(strFromFilePath, strToFilePath, bOverWrite)
        Catch ex As Exception
            Return False
        End Try
        Return True
    End Function
#End Region

#Region " ACTIVATE / CLOSE EXCEL FILE "
    Public Sub CreateSheet(ByVal xlsDoc As SpreadsheetDocument, Optional ByVal strSheetName As String = "", _
                           Optional ByVal definedNameCol As Integer = 0, Optional ByVal definedNameRow As Integer = 0, _
                           Optional ByVal strDimensionReference As String = "", Optional ByVal strActiveCell As String = "", _
                           Optional ByVal fitToPage As Boolean = False, Optional ByVal bTabSelected As Boolean = False)
        If IsNothing(xlsDoc) Then Exit Sub
        If strSheetName = "" Then
            Dim sheets As Sheets = GetPart(xlsDoc, XlsPartType.Sheets)
            strSheetName = "Sheet" & sheets.Count + 1
        End If
        ExcelHelper.AddWorksheet(xlsDoc, strSheetName, definedNameCol, definedNameRow, strDimensionReference, strActiveCell, fitToPage, bTabSelected)
    End Sub
    Public Sub ActivateExcelFile(Optional ByVal sFilePath As String = "")
        If Trim(sFilePath) <> "" Then _strFilePath = Trim(sFilePath)
        If Trim(_strFilePath) = "" OrElse Not File.Exists(_strFilePath) Then Exit Sub
        _xlsWorkbook = ExcelHelper.ActivateExcelFile(_strFilePath)
    End Sub
    Public Sub CloseExcelFile(Optional ByVal WorkSheetName As String = "")
        If IsNothing(_xlsWorkbook) Then Exit Sub
        If Trim(WorkSheetName) <> "" Then SaveExcelFile(WorkSheetName)
        ExcelHelper.CloseExcelFile(_xlsWorkbook)
    End Sub
    Public Sub SaveExcelFile(ByVal WorkSheetName As String)
        If IsNothing(_xlsWorkbook) OrElse Trim(WorkSheetName) = "" Then Exit Sub

        Dim worksheet As DocumentFormat.OpenXml.Spreadsheet.Worksheet
        worksheet = ExcelHelper.GetWorkSheet(_xlsWorkbook, WorkSheetName)

        If IsNothing(worksheet) Then Exit Sub

        worksheet.Save()
    End Sub
#End Region

#Region " CREATE CELL "
    Public Function CreateCell(ByVal WorkSheetName As String, ByVal strValue As String, ByVal iColIndex As Integer, ByVal iRowIndex As Integer, _
                                Optional ByVal columnWidth As Double = 0, Optional ByVal strFieldType As String = "", Optional ByVal styleIndex As UInt32 = Nothing, _
                                Optional ByVal hLinkUri As String = "", Optional ByVal isExternal As Boolean = False, Optional ByVal bImageOptimized As Boolean = False, _
                                Optional ByVal bSetImageColWidth As Boolean = False, Optional ByVal isFormula As Boolean = False, Optional ByVal strToolTip As String = "", _
                                Optional ByVal useSharedString As Boolean = False) As Boolean

        Dim worksheet As DocumentFormat.OpenXml.Spreadsheet.Worksheet

        worksheet = ExcelHelper.GetWorkSheet(_xlsWorkbook, WorkSheetName)
        If IsNothing(worksheet) Then Return False

        Select Case Trim(strFieldType).ToUpper()
            Case "N", "D", "I"
            Case Else


                Dim sharedStringTable As SharedStringTable = GetPart(_xlsWorkbook, XlsPartType.SharedStringTable)

                If (useSharedString) Then
                    If (ExcelHelper.IndexOfSharedString(_xlsWorkbook, strValue) = -1) Then
                        ExcelHelper.AddSharedString(_xlsWorkbook, strValue, True)
                    End If
                    strValue = ExcelHelper.IndexOfSharedString(_xlsWorkbook, strValue).ToString()
                End If

        End Select

        If Trim(strFieldType).ToUpper() = "I" Then
            If bImageOptimized Then strValue = CreateOptimizedImage(strValue, IIf(columnWidth > 0, columnWidth * 10, 64), 100)
            InsertImage(strValue, WorkSheetName, iColIndex, iRowIndex, IIf(columnWidth > 0, columnWidth, 64), 100, 0, 0, hLinkUri, isExternal, bSetImageColWidth)
            Return True
        End If

        ExcelHelper.SetStringCellValue(worksheet, iColIndex, iRowIndex, strValue, strFieldType, styleIndex, hLinkUri, isExternal, isFormula, strToolTip, useSharedString)
        If columnWidth > 0 Then ExcelHelper.SetColumnWidth(worksheet, iColIndex, columnWidth)

        Return True

    End Function
    Public Sub CreateBlankCell(ByVal WorkSheetName As String, ByVal iColStartIndex As Integer, ByVal iRowStartIndex As Integer, _
                               ByVal iColEndIndex As Integer, ByVal iRowEndIndex As Integer, _
                               Optional ByVal columnWidth As Double = 0, Optional ByVal styleIndex As UInt32 = Nothing)

        If Trim(WorkSheetName) = "" OrElse iColStartIndex = 0 OrElse iRowStartIndex = 0 _
            OrElse iColEndIndex = 0 OrElse iRowEndIndex = 0 OrElse iColStartIndex > iColEndIndex OrElse iRowStartIndex > iRowEndIndex Then Exit Sub

        Dim iRowLoop, iColLoop As Integer

        For iColLoop = iColStartIndex To iColEndIndex
            For iRowLoop = iRowStartIndex To iRowEndIndex
                CreateCell(WorkSheetName, "", iColLoop, iRowLoop, columnWidth, , styleIndex)
            Next
        Next

    End Sub
    Public Function CreateTableCell(ByVal dtCell As DataTable, ByVal strSheetName As String, _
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
    Public Sub SetCellStyle(ByVal strSheetName As String, ByVal iStyleIndex As Integer, ByVal colIndex As Integer, ByVal rowIndex As Integer)
        If colIndex < 1 OrElse rowIndex < 1 Then Exit Sub
        Dim worksheet As Worksheet = GetPart(_xlsWorkbook, XlsPartType.WorkSheet, strSheetName)
        If IsNothing(worksheet) Then Exit Sub
        ExcelHelper.SetCellStyle(worksheet, iStyleIndex, colIndex, rowIndex)
    End Sub
#End Region

#Region " CREATE MERGED CELL "
    Public Sub CreateMergedCells(ByVal strSheetName As String, ByVal ColStartIndex As Integer, _
                    ByVal RowStartIndex As Integer, ByVal ColEndIndex As Integer, ByVal RowEndIndex As Integer, Optional ByVal colWidth As Double = 0, Optional ByVal styleIndex As Integer = 0)
        Dim worksheetPart = ExcelHelper.GetWorkSheetPart(_xlsWorkbook, strSheetName)
        If IsNothing(worksheetPart) Then Exit Sub

        If styleIndex <> 0 Then
            CreateBlankCell(strSheetName, ColStartIndex, RowStartIndex, ColEndIndex, RowEndIndex, colWidth, styleIndex)
        End If
        ExcelHelper.CreateMergedCells(worksheetPart.Worksheet, ColStartIndex, RowStartIndex, ColEndIndex, RowEndIndex)
    End Sub
#End Region

#Region " MANAGE ROW "
    Public Sub SetRowHeight(ByVal strSheetName As String, ByVal rowIndex As Int32, ByVal height As Int32)
        Dim worksheet As DocumentFormat.OpenXml.Spreadsheet.Worksheet

        worksheet = ExcelHelper.GetWorkSheet(_xlsWorkbook, strSheetName)
        If IsNothing(worksheet) Then Exit Sub

        ExcelHelper.SetRowHeight(worksheet, rowIndex, height)
    End Sub
#End Region

#Region " MANAGE COLUMN "
    Public Sub SetColumnWidth(ByVal strSheetName As String, ByVal colIndex As Integer, ByVal iWidth As Integer)
        If IsNothing(_xlsWorkbook) Then Exit Sub

        Dim workSheet As Worksheet = GetPart(_xlsWorkbook, XlsPartType.WorkSheet, strSheetName)
        If IsNothing(workSheet) Then Exit Sub

        ExcelHelper.SetColumnWidth(workSheet, colIndex, iWidth)

    End Sub
    Public Sub SetColumnHidden(ByVal strSheetName As String, ByVal colIndex As Int32, ByVal colVisiblity As Boolean)
        If IsNothing(_xlsWorkbook) Then Exit Sub

        Dim workSheet As Worksheet = GetPart(_xlsWorkbook, XlsPartType.WorkSheet, strSheetName)
        If IsNothing(workSheet) Then Exit Sub

        ExcelHelper.SetColumnHidden(workSheet, colIndex, colVisiblity)

    End Sub
#End Region
#Region " ADD HEADER / FOOTER "
    Public Sub SetSheetView(ByVal xlsDoc As SpreadsheetDocument, ByVal strSheetName As String, ByVal viewType As SheetViewValues)
        'ActivateExcelFile()
        If IsNothing(xlsDoc) Then Exit Sub
        Dim workSheet As Worksheet = GetPart(xlsDoc, XlsPartType.WorkSheet, strSheetName)
        If IsNothing(workSheet) Then Exit Sub
        ExcelHelper.AddSheetView(xlsDoc, strSheetName, viewType)
        'CloseExcelFile(strSheetName)
    End Sub
    Public Sub AddHeader(ByVal strSheetName As String, ByVal LeftHeaderText As String, ByVal CenterHeaderText As String, ByVal RightHeaderText As String, ByVal hType As ExcelHelper.HeaderType)
        Dim workSheet = ExcelHelper.GetWorkSheet(_xlsWorkbook, strSheetName)
        If IsNothing(workSheet) Then Exit Sub
        ExcelHelper.AddHeader(workSheet, LeftHeaderText, CenterHeaderText, RightHeaderText, hType)
    End Sub
    Public Sub AddFooter(ByVal strSheetName As String, ByVal LeftFooterText As String, ByVal CenterFooterText As String, ByVal RightFooterText As String, ByVal fType As ExcelHelper.FooterType)
        Dim workSheet = ExcelHelper.GetWorkSheet(_xlsWorkbook, strSheetName)
        If IsNothing(workSheet) Then Exit Sub
        ExcelHelper.AddFooter(workSheet, LeftFooterText, CenterFooterText, RightFooterText, fType)
    End Sub
#End Region

#Region " Print Options "
    Public Sub SetPrintOptions(ByVal xlsDoc As SpreadsheetDocument, ByVal strWorkSheetName As String, _
                                       Optional ByVal HCentered As Boolean = False, Optional ByVal VCentered As Boolean = False)

        If IsNothing(xlsDoc) OrElse Trim(strWorkSheetName) = "" Then Exit Sub
        ExcelHelper.PrintOptions(xlsDoc, strWorkSheetName, HCentered, VCentered)

    End Sub
#End Region

#Region " PAGE SETUP "
    Public Sub SetPageMargins(ByVal xlsDoc As SpreadsheetDocument, ByVal strWorkSheetName As String, _
                                    Optional ByVal leftMargin As Double = 0.7, Optional ByVal rightMargin As Double = 0.7, Optional ByVal topMargin As Double = 0.7, Optional ByVal bottomMargin As Double = 0.7, _
                                    Optional ByVal headerMargin As Double = 0.3, Optional ByVal footerMargin As Double = 0.3)

        If IsNothing(xlsDoc) OrElse Trim(strWorkSheetName) = "" Then Exit Sub
        ExcelHelper.SetPageMargins(xlsDoc, strWorkSheetName, leftMargin, rightMargin, topMargin, bottomMargin, headerMargin, footerMargin)

    End Sub
    Public Sub SetPageSetup(ByVal xlsDoc As SpreadsheetDocument, ByVal strWorkSheetName As String, _
                                   ByVal paperOrientation As OrientationValues, ByVal paperSize As ExcelHelper.PaperSize, _
                                   Optional ByVal verticalDpi As Integer = 1, Optional ByVal horizontalDpi As Integer = 1, Optional ByVal IsParinterDefaults As Boolean = True, Optional ByVal scale As Integer = 100)

        If IsNothing(xlsDoc) OrElse Trim(strWorkSheetName) = "" Then Exit Sub
        ExcelHelper.SetPageSetup(xlsDoc, strWorkSheetName, paperOrientation, paperSize, verticalDpi, horizontalDpi, IsParinterDefaults, scale)
    End Sub

#End Region

#Region " INSERT IMAGE IN CELL "
    Public Sub InsertImage(ByVal imageFileName As String, ByVal strSheetName As String, _
                           ByVal colIndex As Integer, ByVal rowIndex As Integer, _
                           ByVal maxWidth As Integer, ByVal maxHeight As Integer, _
                           ByVal offsetX As Integer, ByVal offsetY As Integer, ByVal hLinkUri As String, ByVal isExternal As Boolean, ByVal setColWidth As Boolean)

        Dim worksheetPart = ExcelHelper.GetWorkSheetPart(_xlsWorkbook, strSheetName)
        If IsNothing(worksheetPart) Then Exit Sub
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
    Dim _dictionaryBorderStyle As New Dictionary(Of List(Of Integer), String)
    Dim _dictionaryFontStyle As New Dictionary(Of List(Of Object), String)
    Dim _dictionaryAlignmentStyle As New Dictionary(Of List(Of Object), String)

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
    Public Function GenerateBorderStyleByStyleID(ByVal iStyle As Integer, _
                                                Optional ByVal LeftStyle As BorderStyleValues = BorderStyleValues.None, _
                                                Optional ByVal RightStyle As BorderStyleValues = BorderStyleValues.None, _
                                                Optional ByVal TopStyle As BorderStyleValues = BorderStyleValues.None, _
                                                Optional ByVal BottomStyle As BorderStyleValues = BorderStyleValues.None, _
                                                Optional ByVal DiagonalStyle As BorderStyleValues = BorderStyleValues.None) As Integer

        If (_xlsWorkbook Is Nothing) Then Exit Function

        Dim borderKey As New List(Of Integer)
        borderKey.Add(iStyle)
        borderKey.Add(LeftStyle)
        borderKey.Add(RightStyle)
        borderKey.Add(TopStyle)
        borderKey.Add(BottomStyle)
        borderKey.Add(DiagonalStyle)

        For Each lstKey As List(Of Integer) In _dictionaryBorderStyle.Keys
            If lstKey.Item(0) = borderKey.Item(0) AndAlso lstKey.Item(1) = borderKey.Item(1) AndAlso lstKey.Item(2) = borderKey.Item(2) _
                AndAlso lstKey.Item(3) = borderKey.Item(3) AndAlso lstKey.Item(4) = borderKey.Item(4) AndAlso lstKey.Item(5) = borderKey.Item(5) _
                Then Return _dictionaryBorderStyle.Item(lstKey)
        Next

        _styleIndex = ExcelStyle.GenerateBorderStyleByStyleID(_xlsWorkbook, iStyle, LeftStyle, RightStyle, TopStyle, _
                                                              BottomStyle, DiagonalStyle)

        _dictionaryBorderStyle.Add(borderKey, _styleIndex)

        Return _styleIndex
    End Function
    Public Function GenerateFontStyleByStyleID(ByVal iStyle As Integer, _
                                            Optional ByVal fontSize As Double = 9, Optional ByVal fontName As String = "Arial", _
                                            Optional ByVal isBold As Boolean = False, Optional ByVal isItalic As Boolean = False, _
                                            Optional ByVal Underline As UnderlineValues = UnderlineValues.None, Optional ByVal FontColor As String = "") As Integer

        If (_xlsWorkbook Is Nothing) Then Exit Function

        If Trim(FontColor) = "" Then FontColor = ColorName2RGB("Black")

        Dim fontKey As New List(Of Object)
        fontKey.Add(iStyle)
        fontKey.Add(fontSize)
        fontKey.Add(fontName)
        fontKey.Add(isBold)
        fontKey.Add(isItalic)
        fontKey.Add(Underline)
        fontKey.Add(FontColor)

        For Each lstKey As List(Of Object) In _dictionaryFontStyle.Keys
            If lstKey.Item(0) = fontKey.Item(0) AndAlso lstKey.Item(1) = fontKey.Item(1) AndAlso lstKey.Item(2) = fontKey.Item(2) _
                AndAlso lstKey.Item(3) = fontKey.Item(3) AndAlso lstKey.Item(4) = fontKey.Item(4) AndAlso lstKey.Item(5) = fontKey.Item(5) AndAlso lstKey.Item(6) = fontKey.Item(6) _
                Then Return _dictionaryFontStyle.Item(lstKey)
        Next

        _styleIndex = ExcelStyle.GenerateFontStyleByStyleID(_xlsWorkbook, iStyle, fontSize, fontName, isBold, isItalic, Underline, FontColor)

        _dictionaryFontStyle.Add(fontKey, _styleIndex)

        Return _styleIndex
    End Function
    Public Function GenerateAlignmentStyleByStyleID(ByVal iStyle As Integer, _
                                                   Optional ByVal vertical As VerticalAlignmentValues = VerticalAlignmentValues.Top, _
                                                   Optional ByVal horizontal As HorizontalAlignmentValues = HorizontalAlignmentValues.Left, _
                                                   Optional ByVal isWrap As Boolean = False) As Integer

        If (_xlsWorkbook Is Nothing) Then Exit Function

        Dim alignmentKey As New List(Of Object)
        alignmentKey.Add(iStyle)
        alignmentKey.Add(vertical)
        alignmentKey.Add(horizontal)
        alignmentKey.Add(isWrap)


        For Each lstKey As List(Of Object) In _dictionaryAlignmentStyle.Keys
            If lstKey.Item(0) = alignmentKey.Item(0) AndAlso lstKey.Item(1) = alignmentKey.Item(1) AndAlso lstKey.Item(2) = alignmentKey.Item(2) _
                AndAlso lstKey.Item(3) = alignmentKey.Item(3) Then Return _dictionaryAlignmentStyle.Item(lstKey)
        Next

        _styleIndex = ExcelStyle.GenerateAlignmentStyleByStyleID(_xlsWorkbook, iStyle, vertical, horizontal, isWrap)

        _dictionaryAlignmentStyle.Add(alignmentKey, _styleIndex)

        Return _styleIndex
    End Function

#End Region

#Region " SUPPORT FUNCTIONS "
    Public Enum XlsPartType
        SpreadSheet = 0
        WorkBookPart = 1
        WorkBook = 2
        WorkSheetPart = 3
        WorkSheet = 4
        Sheets = 5
        Sheet = 6
        SheetData = 7
        SharedStringTableParts = 8
        SheetDimension = 9

        PivotTableCacheDefinitionPart = 10
        PivotTableCacheRecordsPart = 11
        PivotTablePart = 12
        SharedStringTable = 13
    End Enum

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

    Public Function GetPart(ByVal spreadSheet As Packaging.SpreadsheetDocument, ByVal partType As XlsPartType, Optional ByVal WorkSheetName As String = "") As Object
        If IsNothing(spreadSheet) Then Return Nothing
        Select Case partType
            Case XlsPartType.SpreadSheet

            Case XlsPartType.WorkBookPart
                Return ExcelHelper.GetWorkBookPart(spreadSheet)
            Case XlsPartType.WorkBook
                Return ExcelHelper.GetWorkBook(spreadSheet)
            Case XlsPartType.WorkSheetPart
                Return ExcelHelper.GetWorkSheetPart(spreadSheet, WorkSheetName)
            Case XlsPartType.WorkSheet
                Return ExcelHelper.GetWorkSheet(spreadSheet, WorkSheetName)
            Case XlsPartType.Sheets
                Return ExcelHelper.GetSheets(spreadSheet)
            Case XlsPartType.Sheet
                Return ExcelHelper.GetSheet(spreadSheet, WorkSheetName)
            Case XlsPartType.SheetData
                Return ExcelHelper.GetSheetData(spreadSheet, WorkSheetName)
            Case XlsPartType.SharedStringTableParts
                Return ExcelHelper.GetSharedStringTableParts(spreadSheet)
            Case XlsPartType.SheetDimension
                Return ExcelHelper.GetSheetDimension(spreadSheet, WorkSheetName)
            Case XlsPartType.PivotTableCacheDefinitionPart
                Return ExcelHelper.GetPivotTableCacheDefinitionPart(spreadSheet)
            Case XlsPartType.PivotTableCacheRecordsPart
                Return ExcelHelper.GetPivotTableCacheRecordsPart(spreadSheet)
            Case XlsPartType.PivotTablePart
                Return ExcelHelper.GetPivotTablePart(spreadSheet, WorkSheetName)
            Case XlsPartType.SharedStringTable
                Return ExcelHelper.GetSharedStringTable(spreadSheet)
        End Select

    End Function

    Public Function GetRow(ByVal worksheet As DocumentFormat.OpenXml.Spreadsheet.Worksheet, ByVal rowIndex As Integer) As Row
        If IsNothing(worksheet) Then Return Nothing
        Return ExcelHelper.GetRow(worksheet, rowIndex)
    End Function
    Public Function GetCell(ByVal row As Row, ByVal colIndex As Integer, ByVal rowIndex As Integer) As Cell
        If IsNothing(row) OrElse rowIndex < 1 OrElse colIndex < 1 Then Return Nothing
        Return ExcelHelper.GetCell(row, colIndex, rowIndex)
    End Function
    Public Function GetCell(ByVal worksheet As DocumentFormat.OpenXml.Spreadsheet.Worksheet, ByVal colIndex As Integer, ByVal rowIndex As Integer) As Cell
        If IsNothing(worksheet) OrElse rowIndex < 1 OrElse colIndex < 1 Then Return Nothing
        Return ExcelHelper.GetCell(worksheet, colIndex, rowIndex)
    End Function
    Public Function GetCell(ByVal row As Row, ByVal colIndex As Integer) As Cell
        If IsNothing(row) OrElse colIndex < 1 Then Return Nothing
        Return ExcelHelper.GetCell(row, colIndex, row.RowIndex.Value)
    End Function
    Public Function GetColumns(ByVal worksheet As DocumentFormat.OpenXml.Spreadsheet.Worksheet, ByVal colIndex As Integer) As Columns
        If IsNothing(worksheet) OrElse colIndex < 1 Then Return Nothing
        Return ExcelHelper.GetColumns(worksheet, colIndex)
    End Function
    Public Function GetColumn(ByVal worksheet As DocumentFormat.OpenXml.Spreadsheet.Worksheet, ByVal colIndex As Integer) As Column
        If IsNothing(worksheet) OrElse colIndex < 1 Then Return Nothing
        Return ExcelHelper.GetColumn(worksheet, colIndex)
    End Function
    Public Function GenerateImage(ByVal file As Byte(), ByVal strPath As String, ByVal strImageName As String) As String
        If IsNothing(file) OrElse String.IsNullOrEmpty(strPath) OrElse String.IsNullOrEmpty(strImageName) Then Return ""
        Dim fullPath As String = strPath & strImageName
        If Not Directory.Exists(Path.GetDirectoryName(fullPath)) Then Return ""
        Return ExcelHelper.GenerateImage(file, strPath, strImageName)
    End Function

    Public Function GenerateImage(ByVal xlsDoc As SpreadsheetDocument, ByVal colIndex As Integer, ByVal rowIndex As Integer, ByVal strPath As String, ByVal strImageName As String) As String
        If String.IsNullOrEmpty(strPath) OrElse String.IsNullOrEmpty(strImageName) Then Return ""
        Dim file As Byte() = ReadImages(xlsDoc, colIndex, rowIndex)
        If IsNothing(file) Then Return ""
        Dim fullPath As String = strPath & strImageName
        If Not Directory.Exists(Path.GetDirectoryName(fullPath)) Then Return ""
        Return ExcelHelper.GenerateImage(file, strPath, strImageName)
    End Function

    Public Function GenerateMultipleImages(ByVal xlsDoc As SpreadsheetDocument, ByVal colIndex As Integer, ByVal rowIndex As Integer, ByVal strPath As String, ByVal strImageName As String, ByVal strSheetName As String) As String
        If String.IsNullOrEmpty(strPath) OrElse String.IsNullOrEmpty(strImageName) Then Return Nothing
        Dim lstFile As List(Of Byte()) = ReadMultipleImages(xlsDoc, colIndex, rowIndex, strSheetName)
        If IsNothing(lstFile) Then Return Nothing

        Dim strImage, strBuildImageName As String
        strImage = "" : strBuildImageName = ""

        For iLoop = 0 To lstFile.Count - 1
            strImage = ExcelHelper.GenerateImage(lstFile(iLoop), strPath, strImageName & "_" & iLoop & ".gif")
            strBuildImageName &= IIf(Trim(strBuildImageName) <> "", "|", "") & strImage
        Next

        Return strBuildImageName

    End Function

    Public Function ColorName2RGB(ByVal strColorName As String) As String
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

    Public Function GetColumnNameFromIndex(ByVal colIndex As Integer) As String
        If colIndex < 1 Then Return ""
        Return ExcelHelper.ColumnNameFromIndex(colIndex)
    End Function

#End Region

#End Region

#Region " READ EXCEL FILE "
    Public Function ReadCellValue(ByVal cell As Cell, ByVal stringTablePart As Packaging.SharedStringTablePart) As String
        If IsNothing(cell) OrElse IsNothing(stringTablePart) Then Return ""
        Return ExcelHelper.ReadCellValue(cell, stringTablePart)
    End Function
    Public Function ReadCellValue(ByVal xlsDoc As SpreadsheetDocument, ByVal strSheetName As String, ByVal colIndex As Integer, ByVal rowIndex As Integer) As String
        If IsNothing(xlsDoc) Then Return ""
        Dim stringTablePart As Packaging.SharedStringTablePart = GetPart(xlsDoc, XlsPartType.SharedStringTableParts, strSheetName)
        If IsNothing(stringTablePart) Then Return ""
        Dim worksheet As Worksheet = GetPart(xlsDoc, XlsPartType.WorkSheet, strSheetName)
        Dim row As Row = GetRow(worksheet, rowIndex)
        Dim cell As Cell = GetCell(row, colIndex)
        Return ExcelHelper.ReadCellValue(cell, stringTablePart)
    End Function
    Public Function ReadExcel(ByVal xlsDoc As SpreadsheetDocument, Optional ByVal strSheetName As String = "", Optional ByVal blnFirstRowAsHeader As Boolean = True, _
                             Optional ByVal hasImage As Boolean = False, Optional ByVal strImagePath As String = "") As DataTable
        Dim dtExcel As DataTable
        Dim sheets As Sheets = xlsDoc.WorkbookPart.Workbook.Sheets

        For Each s As Sheet In sheets
            strSheetName = s.Name
            dtExcel = Excel2Dt(xlsDoc, strSheetName, blnFirstRowAsHeader, hasImage, strImagePath)
            If Trim(strSheetName) = "" And (IsNothing(dtExcel) OrElse dtExcel.Rows.Count < 1) Then Continue For
            Exit For
        Next
        Return dtExcel

    End Function
    Public Function ReadExcel(ByVal xlsxFilePath As String, Optional ByVal strSheetName As String = "", Optional ByVal blnFirstRowAsHeader As Boolean = True, _
                                 Optional ByVal hasImage As Boolean = False, Optional ByVal strImagePath As String = "") As DataTable
        Dim dtExcel As DataTable
        Using xlsDoc As Packaging.SpreadsheetDocument = SpreadsheetDocument.Open(xlsxFilePath, True)
            If IsNothing(xlsDoc) Then Return Nothing
            Dim sheets As Sheets = xlsDoc.WorkbookPart.Workbook.Sheets

            For Each s As Sheet In sheets
                strSheetName = s.Name
                dtExcel = Excel2Dt(xlsDoc, strSheetName, blnFirstRowAsHeader, hasImage, strImagePath)
                If Trim(strSheetName) = "" And (IsNothing(dtExcel) OrElse dtExcel.Rows.Count < 1) Then Continue For
                Exit For
            Next
            Return dtExcel
        End Using
        Return dtExcel

    End Function
    Public Function ReadImages(ByVal xlsDoc As SpreadsheetDocument, ByVal colIndex As Integer, ByVal rowIndex As Integer) As Byte()
        If IsNothing(xlsDoc) Then Return Nothing
        Dim workbookPart As Packaging.WorkbookPart = GetPart(xlsDoc, XlsPartType.WorkBookPart)
        Return ExcelHelper.ReadImages(workbookPart, colIndex, rowIndex)
    End Function
    Public Function ReadMultipleImages(ByVal xlsDoc As SpreadsheetDocument, ByVal colIndex As Integer, ByVal rowIndex As Integer, ByVal strSheetName As String) As List(Of Byte())
        If IsNothing(xlsDoc) Then Return Nothing
        Dim workbookPart As Packaging.WorkbookPart = GetPart(xlsDoc, XlsPartType.WorkBookPart)
        Return ExcelHelper.ReadMultipleImages(workbookPart, colIndex, rowIndex, strSheetName)
    End Function
    Public Function Excel2Dt(ByVal xlsDoc As SpreadsheetDocument, Optional ByVal strSheetName As String = "", Optional ByVal blnFirstRowAsHeader As Boolean = True, _
                             Optional ByVal hasImage As Boolean = False, Optional ByVal strImagePath As String = "") As DataTable

        Dim dt As New DataTable
        Dim dr As DataRow

        Dim rowIndex, colIndex, totCol, rowLoop, cellLoop As Integer
        Dim strValue As String
        Dim isEmpty As Boolean = True

        rowIndex = 1 : colIndex = 1
        strValue = ""

        Dim workbookPart As Packaging.WorkbookPart = GetPart(xlsDoc, XlsPartType.WorkBookPart, strSheetName)
        Dim workSheet As Spreadsheet.Worksheet = GetPart(xlsDoc, XlsPartType.WorkSheet, strSheetName)
        Dim stringTablePart As Packaging.SharedStringTablePart = GetPart(xlsDoc, XlsPartType.SharedStringTableParts, strSheetName)

        If Not IsNothing(workSheet) Then
            Dim lastRow As DocumentFormat.OpenXml.Spreadsheet.Row = workSheet.Descendants(Of DocumentFormat.OpenXml.Spreadsheet.Row)().LastOrDefault()
            Dim firstRow As DocumentFormat.OpenXml.Spreadsheet.Row = workSheet.Descendants(Of DocumentFormat.OpenXml.Spreadsheet.Row)().FirstOrDefault()

            If IsNothing(firstRow) OrElse IsNothing(lastRow) Then Return Nothing

            For Each c As DocumentFormat.OpenXml.Spreadsheet.Cell In firstRow.ChildElements
                strValue = IIf(blnFirstRowAsHeader, ReadCellValue(c, stringTablePart), "COL_" & totCol.ToString)
                If dt.Columns.Contains(strValue) Then strValue &= "_" & New Random(100).Next.ToString
                dt.Columns.Add(strValue)
                totCol += 1
            Next

            If dt.Columns.Count > 0 Then

                For rowLoop = IIf(blnFirstRowAsHeader, 2, 1) To lastRow.RowIndex.Value

                    rowIndex = rowLoop - 1 : colIndex = 0 : isEmpty = True
                    dr = dt.NewRow()

                    Dim row As Row = GetRow(workSheet, rowIndex) ''   workSheet.Descendants(Of Row)().Where(Function(r) r.RowIndex.Value = rowLoop).FirstOrDefault()

                    If Not IsNothing(row) Then

                        'For Each c As Cell In row.ChildElements
                        For cellLoop = 1 To totCol

                            Dim cell As Cell = GetCell(row, colIndex, rowIndex) ''row.Descendants(Of Cell)().Where(Function(c) c.CellReference.Value = ExcelHelper.ColumnNameFromIndex(cellLoop) & rowLoop).FirstOrDefault()

                            strValue = ""

                            If hasImage AndAlso Trim(strImagePath) <> "" Then strValue = GenerateImage(ReadImages(xlsDoc, cellLoop, rowIndex), strImagePath & "\", cellLoop & rowIndex & ".jpg")
                            If Trim(strValue) = "" Then strValue = ReadCellValue(cell, stringTablePart)

                            If Not String.IsNullOrEmpty(strValue) AndAlso strValue <> "" Then isEmpty = False

                            dr(cellLoop - 1) = strValue
                            If cellLoop = dt.Columns.Count Then Exit For
                        Next

                        'If isEmpty Then Exit For

                        dt.Rows.Add(dr)

                    End If

                Next

            End If

        End If

        Return dt
    End Function
    Public Function Excel2Dt(ByVal xlsxFilePath As String, Optional ByVal strSheetName As String = "", Optional ByVal blnFirstRowAsHeader As Boolean = True, _
                                 Optional ByVal hasImage As Boolean = False, Optional ByVal strImagePath As String = "") As DataTable

        Dim dt As New DataTable
        Dim dr As DataRow

        Dim rowIndex, colIndex As Integer
        Dim strValue As String
        Dim isEmpty As Boolean = True

        rowIndex = 1 : colIndex = 1
        strValue = ""

        Using xlsDoc As Packaging.SpreadsheetDocument = SpreadsheetDocument.Open(xlsxFilePath, True)

            Dim workbookPart As Packaging.WorkbookPart = GetPart(xlsDoc, XlsPartType.WorkBookPart, strSheetName)
            Dim workSheet As Spreadsheet.Worksheet = GetPart(xlsDoc, XlsPartType.WorkSheet, strSheetName)
            Dim stringTablePart As Packaging.SharedStringTablePart = GetPart(xlsDoc, XlsPartType.SharedStringTableParts, strSheetName)

            If Not IsNothing(workSheet) Then
                Dim lastRow As DocumentFormat.OpenXml.Spreadsheet.Row = workSheet.Descendants(Of DocumentFormat.OpenXml.Spreadsheet.Row)().LastOrDefault()
                Dim firstRow As DocumentFormat.OpenXml.Spreadsheet.Row = workSheet.Descendants(Of DocumentFormat.OpenXml.Spreadsheet.Row)().FirstOrDefault()


                For Each c As DocumentFormat.OpenXml.Spreadsheet.Cell In firstRow.ChildElements
                    dt.Columns.Add(IIf(blnFirstRowAsHeader, ReadCellValue(c, stringTablePart), "COL_" & colIndex))
                    colIndex += 1
                Next

                If IsNothing(firstRow) OrElse IsNothing(lastRow) Then Return Nothing

                If dt.Columns.Count > 0 Then

                    For i As Int32 = IIf(blnFirstRowAsHeader, 2, 1) To lastRow.RowIndex.Value

                        rowIndex = i - 1 : colIndex = 0 : isEmpty = True
                        dr = dt.NewRow()

                        Dim row As Row = workSheet.Descendants(Of Row)().Where(Function(r) r.RowIndex.Value = i).FirstOrDefault()

                        If Not IsNothing(row) Then

                            For Each c As Cell In row.ChildElements
                                strValue = ""

                                If hasImage AndAlso Trim(strImagePath) <> "" Then strValue = GenerateImage(ReadImages(xlsDoc, colIndex, rowIndex), strImagePath & "\", colIndex & rowIndex & ".jpg")
                                If Trim(strValue) = "" Then strValue = ReadCellValue(c, stringTablePart)

                                If Not String.IsNullOrEmpty(strValue) AndAlso strValue <> "" Then isEmpty = False

                                dr(colIndex) = strValue
                                colIndex += 1
                                If colIndex = dt.Columns.Count Then Exit For
                            Next

                            If isEmpty Then Exit For

                            dt.Rows.Add(dr)

                        End If

                    Next

                End If

            End If
        End Using

        Return dt
    End Function
#End Region
End Class
