Option Infer On
Imports System.Linq
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Spreadsheet
Imports System.IO
Imports System.Collections.Generic
Imports DocumentFormat.OpenXml.Packaging

Public Class ExcelHelper
    Public Enum PaperSize
        Letter = 1
        Lettersmall = 2
        Tabloid = 3
        Ledger = 4
        Legal = 5
        Statement = 6
        Executive = 7
        A3 = 8
        A4 = 9
        A4small = 10
        A5 = 11
        B4 = 12
        B5 = 13
        Folio = 14
        Quarto = 15
        [Standard1] = 16
        [Standard2] = 17
        Note = 18
        No9 = 19
        No10 = 20
        No11 = 21
        No12 = 22
        No14 = 23
        C = 24
        D = 25
        E = 26
        DL = 27
        C5 = 28
        C3 = 29
        C4 = 30
        C6 = 31
        C65 = 32
        'B4 = 33
        'B5 = 34
        B6 = 35
        Italy = 36
        Monarch = 37
        '[63BY4]=38
        USstandardfanfold = 39
        Germanstandardfanfold = 40
        Germanlegalfanfold = 41
        ISOB4 = 42
        Japanesedoublepostcard = 43
        Standardpaper = 44
        'Standardpaper=45
        'Standardpaper=46
        Invite = 47
        Letterextra = 50
        Legalextra = 51
        Tabloidextra = 52
        A4extra = 53
        Lettertransverse = 54
        A4transverse = 55
        Letterextratransverse = 56
        'SuperA/SuperA/A4=57
        'SuperB/SuperB/A3=58
        Letterplus = 59
        A4plus = 60
        A5transverse = 61
        JISB5transverse = 62
        A3extra = 63
        A5extra = 64
        ISOB5extra = 65
        A2 = 66
        A3transverse = 67
        A3extratransverse = 68
    End Enum

#Region " CREATE WORKBOOK "
    Public Shared Function CreateWorkbook(ByVal fileName As String ) As DocumentFormat.OpenXml.Packaging.SpreadsheetDocument

        If Trim(fileName) = "" OrElse Not Directory.Exists(Path.GetDirectoryName(fileName)) Then Exit Function

        Dim spreadSheet As DocumentFormat.OpenXml.Packaging.SpreadsheetDocument = Nothing
        Dim sharedStringTablePart As DocumentFormat.OpenXml.Packaging.SharedStringTablePart
        Dim workbookStylesPart As DocumentFormat.OpenXml.Packaging.WorkbookStylesPart
        Dim printerSetting As DocumentFormat.OpenXml.Packaging.SpreadsheetPrinterSettingsPart

        Try
            ' Create the Excel workbook
            spreadSheet = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Create(fileName, DocumentFormat.OpenXml.SpreadsheetDocumentType.Workbook, False)

            ' Create the parts and the corresponding objects

            Dim bookViews1 As New BookViews()
            Dim workbookView1 As New WorkbookView() With { _
              .XWindow = 240, _
              .YWindow = 525, _
              .WindowWidth = CType(15015UI, UInt32Value), _
              .WindowHeight = CType(7365UI, UInt32Value) _
            }

            bookViews1.Append(workbookView1)

            ' Workbook
            spreadSheet.AddWorkbookPart()
            spreadSheet.WorkbookPart.Workbook = New DocumentFormat.OpenXml.Spreadsheet.Workbook()

            spreadSheet.WorkbookPart.Workbook.Append(bookViews1)
            spreadSheet.WorkbookPart.Workbook.Save()


            ' Shared string table
            sharedStringTablePart = spreadSheet.WorkbookPart.AddNewPart(Of DocumentFormat.OpenXml.Packaging.SharedStringTablePart)()
            sharedStringTablePart.SharedStringTable = New DocumentFormat.OpenXml.Spreadsheet.SharedStringTable()
            sharedStringTablePart.SharedStringTable.Save()

            ' Sheets collection
            spreadSheet.WorkbookPart.Workbook.Sheets = New DocumentFormat.OpenXml.Spreadsheet.Sheets()
            spreadSheet.WorkbookPart.Workbook.Save()

            ' Stylesheet
            workbookStylesPart = spreadSheet.WorkbookPart.AddNewPart(Of DocumentFormat.OpenXml.Packaging.WorkbookStylesPart)()
            workbookStylesPart.Stylesheet = New DocumentFormat.OpenXml.Spreadsheet.Stylesheet()
            workbookStylesPart.Stylesheet.Save()
        Catch exception As System.Exception
            spreadSheet = Nothing
        End Try

        Return spreadSheet
    End Function
#End Region

#Region " ADD WORKSHEET "

    Public Shared Function AddWorksheet(ByVal spreadsheet As DocumentFormat.OpenXml.Packaging.SpreadsheetDocument, ByVal name As String, _
                                        Optional ByVal definedNameCol As Integer = 0, Optional ByVal definedNameRow As Integer = 0, _
                                        Optional ByVal sDimensionReference As String = "", Optional ByVal sActiveCell As String = "", _
                                        Optional ByVal fitToPage As Boolean = False, Optional ByVal bTabSelected As Boolean = False) As Boolean

        If IsNothing(spreadsheet) Or Trim(name) = "" Then Exit Function

        Dim sheets As DocumentFormat.OpenXml.Spreadsheet.Sheets
        Dim sheet As DocumentFormat.OpenXml.Spreadsheet.Sheet
        Dim worksheet As New DocumentFormat.OpenXml.Spreadsheet.Worksheet
        Dim worksheetPart As DocumentFormat.OpenXml.Packaging.WorksheetPart
        Dim bPageBreak As Boolean

        bPageBreak = Trim(sDimensionReference) <> "" AndAlso Trim(sActiveCell) <> ""

        sheets = spreadsheet.WorkbookPart.Workbook.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.Sheets)()
        worksheetPart = spreadsheet.WorkbookPart.AddNewPart(Of DocumentFormat.OpenXml.Packaging.WorksheetPart)()

        If IsNothing(sheets) Or IsNothing(worksheetPart) Then Exit Function

        ' Add the sheet and make relation to workbook
        sheet = New Sheet With { _
                      .Id = spreadsheet.WorkbookPart.GetIdOfPart(worksheetPart), _
                      .SheetId = (spreadsheet.WorkbookPart.Workbook.Sheets.Count() + 1), _
                      .Name = name _
                  }
        sheets.Append(sheet)

        If bPageBreak Then
            AddSheetProperties(worksheet, fitToPage)
            AddDimension(worksheet, sDimensionReference)
            AddSheetView(worksheet, SheetViewValues.PageBreakPreview, sActiveCell, sDimensionReference, bTabSelected)
            AddSheetFormatProperties(worksheet)
        End If

        worksheetPart.Worksheet = worksheet

        CreateWorkSheetHierarchy(worksheetPart.Worksheet)
        worksheetPart.Worksheet.Save()

        '' ----------------- Add Defined Name --------------------------------------------------
        AddDefinedNames(spreadsheet.WorkbookPart.Workbook, name, definedNameCol, definedNameRow)
        '' -------------------------------------------------------------------------------------

        spreadsheet.WorkbookPart.Workbook.Save()
        Return True
    End Function
    Private Shared Sub AddDimension(ByRef worksheet As DocumentFormat.OpenXml.Spreadsheet.Worksheet, ByVal ref As String)
        If IsNothing(worksheet) Or Trim(ref) = "" Then Exit Sub

        Dim sheetDimension = worksheet.GetFirstChild(Of SheetDimension)()
        If IsNothing(sheetDimension) Then
            sheetDimension = New SheetDimension() With { _
                .Reference = ref _
                }
            worksheet.Append(sheetDimension)
        Else
            sheetDimension.Reference = ref
        End If
    End Sub
    Public Shared Sub AddSheetView(ByVal xlsDocument As SpreadsheetDocument, ByVal strSheetName As String, ByVal viewType As SheetViewValues)

        If IsNothing(xlsDocument) Then Exit Sub

        Dim workSheet As Worksheet = GetWorkSheet(xlsDocument, strSheetName)

        If IsNothing(workSheet) Then Exit Sub

        Dim sheetViews = workSheet.GetFirstChild(Of SheetViews)()
        If IsNothing(sheetViews) Then
            sheetViews = New SheetViews
            '' ---------------- Get Sheet View -------------------------
            Dim sheetView = sheetViews.GetFirstChild(Of SheetView)()
            If IsNothing(sheetView) Then
                sheetView = New SheetView With { _
                .WorkbookViewId = 0, _
                .View = viewType, _
                .TabSelected = True _
                }

                'Dim freezePane As New Pane With { _
                '          .VerticalSplit = 1, _
                '          .TopLeftCell = "A2", _
                '          .ActivePane = PaneValues.BottomLeft, _
                '          .State = PaneStateValues.Frozen _
                '          }


                'Dim sel As New Selection() With { _
                '    .Pane = PaneValues.BottomLeft, _
                '    .SequenceOfReferences = New ListValue(Of StringValue) With {.InnerText = "A1:XFD1"} _
                '    }

                'sheetView.Append(freezePane)
                'sheetView.Append(sel)
                sheetViews.Append(sheetView)
            End If
            '' ---------------------------------------------------------
            Dim sheetDimension As SheetDimension = GetSheetDimension(xlsDocument, strSheetName)
            If IsNothing(sheetDimension) Then
                workSheet.InsertAt(sheetViews, 0)
            Else
                workSheet.InsertAfter(sheetViews, sheetDimension)
            End If
        End If


    End Sub
    Public Shared Sub AddSheetView(ByRef worksheet As DocumentFormat.OpenXml.Spreadsheet.Worksheet, ByVal viewType As SheetViewValues, ByVal sActiveCell As String, ByVal sDimensionReference As String, Optional ByVal bTabSelected As Boolean = False)
        If IsNothing(worksheet) OrElse Trim(sActiveCell) = "" OrElse Trim(sDimensionReference) = "" Then Exit Sub

        Dim sheetViews1 As New SheetViews()

        Dim sheetView1 As New SheetView() With { _
          .TabSelected = bTabSelected, _
          .View = viewType, _
          .ZoomScale = CType(40UI, UInt32Value), _
          .ZoomScaleNormal = CType(40UI, UInt32Value), _
          .ZoomScaleSheetLayoutView = CType(40UI, UInt32Value), _
          .WorkbookViewId = CType(0UI, UInt32Value) _
        }

        Dim selection1 As New Selection() With { _
          .ActiveCell = sActiveCell, _
          .SequenceOfReferences = New ListValue(Of StringValue)() With { _
           .InnerText = sDimensionReference _
         } _
        }

        sheetView1.Append(selection1)

        sheetViews1.Append(sheetView1)

        worksheet.Append(sheetViews1)
    End Sub

    Private Shared Sub AddSheetFormatProperties(ByRef worksheet As DocumentFormat.OpenXml.Spreadsheet.Worksheet)
        If IsNothing(worksheet) Then Exit Sub
        Dim sheetformat As New SheetFormatProperties With { _
            .DefaultRowHeight = 15 _
            }
        worksheet.Append(sheetformat)
    End Sub
    Private Shared Sub AddSheetProperties(ByRef worksheet As DocumentFormat.OpenXml.Spreadsheet.Worksheet, Optional ByVal fitToPage As Boolean = False)
        If IsNothing(worksheet) Then Exit Sub
        Dim sheetProperties1 As New SheetProperties()
        Dim pageSetupProperties1 As New PageSetupProperties() With { _
             .FitToPage = fitToPage _
            }

        sheetProperties1.Append(pageSetupProperties1)
        worksheet.Append(sheetProperties1)
    End Sub
    Private Shared Sub AddSheetData(ByRef worksheet As DocumentFormat.OpenXml.Spreadsheet.Worksheet)
        If IsNothing(worksheet) Then Exit Sub
        Dim sheetData = worksheet.GetFirstChild(Of SheetData)()
        If IsNothing(sheetData) Then
            sheetData = New DocumentFormat.OpenXml.Spreadsheet.SheetData
            worksheet.Append(sheetData)
        End If
    End Sub
    Private Shared Sub AddDefinedNames(ByVal workbook As DocumentFormat.OpenXml.Spreadsheet.Workbook, ByVal strSheetName As String, ByVal colIndex As Integer, ByVal rowIndex As Integer)
        If colIndex < 1 AndAlso rowIndex < 1 OrElse IsNothing(workbook) Then Exit Sub

        Dim definedText As String = ""
        If colIndex > 0 Then definedText = strSheetName & "!$" & ColumnNameFromIndex(colIndex) & ":$" & ColumnNameFromIndex(colIndex)
        If rowIndex > 0 Then definedText &= IIf(Trim(definedText) <> "", ",", "") & strSheetName & "!$" & rowIndex & ":$" & rowIndex

        Dim definedNames = workbook.GetFirstChild(Of DefinedNames)()
        If IsNothing(definedNames) Then
            definedNames = New DefinedNames
        End If

        Dim definedName As New DefinedName With { _
            .Name = "_xlnm.Print_Titles", _
            .LocalSheetId = workbook.Sheets.Elements(Of Sheet)().[Single](Function(s) s.Name = strSheetName).SheetId.Value - 1, _
            .Text = definedText _
            }

        definedNames.Append(definedName)
        workbook.Append(definedNames)
    End Sub
#End Region

#Region " PAGE MARGIN / PAGE SETUP "
    Public Shared Sub SetPageMargins(ByVal spreadsheet As DocumentFormat.OpenXml.Packaging.SpreadsheetDocument, ByVal strWorkSheetName As String, _
                                     Optional ByVal leftMargin As Double = 0.7, Optional ByVal rightMargin As Double = 0.7, Optional ByVal topMargin As Double = 0.7, Optional ByVal bottomMargin As Double = 0.7, _
                                     Optional ByVal headerMargin As Double = 0.3, Optional ByVal footerMargin As Double = 0.3)

        'If IsNothing(spreadsheet) Then Exit Sub

        'Dim worksheetPart = DirectCast(spreadsheet.WorkbookPart.GetPartById( _
        '                    spreadsheet.WorkbookPart.Workbook.Sheets.Elements(Of Sheet)().[Single](Function(s) s.Name = strWorkSheetName).Id.Value), Packaging.WorksheetPart)

        'If IsNothing(worksheetPart) Then Exit Sub

        Dim workSheet = GetWorkSheet(spreadsheet, strWorkSheetName)
        If IsNothing(workSheet) Then Exit Sub

        Dim pageMargin As New PageMargins With { _
             .Left = leftMargin, _
             .Right = rightMargin, _
             .Top = topMargin, _
             .Bottom = bottomMargin, _
             .Header = headerMargin, _
             .Footer = footerMargin _
            }


        workSheet.Append(pageMargin)

    End Sub
    Public Shared Sub PrintOptions(ByVal spreadsheet As DocumentFormat.OpenXml.Packaging.SpreadsheetDocument, ByVal strWorkSheetName As String, _
                                   Optional ByVal HCentered As Boolean = False, Optional ByVal VCentered As Boolean = False)
        Dim workSheet = GetWorkSheet(spreadsheet, strWorkSheetName)
        If IsNothing(workSheet) Then Exit Sub

        Dim printOptions As New PrintOptions With { _
            .HorizontalCentered = HCentered, _
            .VerticalCentered = VCentered _
            }

        workSheet.Append(printOptions)

    End Sub
    Public Shared Sub SetPageSetup(ByVal spreadsheet As DocumentFormat.OpenXml.Packaging.SpreadsheetDocument, ByVal strWorkSheetName As String, _
                                   ByVal paperOrientation As OrientationValues, ByVal paperSize As PaperSize, _
                                   Optional ByVal verticalDpi As Integer = 1, Optional ByVal horizontalDpi As Integer = 1, Optional ByVal IsParinterDefaults As Boolean = True, Optional ByVal scale As Integer = 100)

        Dim workSheet = GetWorkSheet(spreadsheet, strWorkSheetName)
        If IsNothing(workSheet) Then Exit Sub

        Dim pageSetUp As New PageSetup() With { _
            .Scale = scale, _
            .Orientation = paperOrientation, _
            .VerticalDpi = verticalDpi, _
            .HorizontalDpi = horizontalDpi, _
            .PaperSize = paperSize, _
            .UsePrinterDefaults = IsParinterDefaults _
        }
        workSheet.Append(pageSetUp)

    End Sub
#End Region

#Region " CREATE CELLS "
    Public Shared Function SetStringCellValue(ByVal worksheet As DocumentFormat.OpenXml.Spreadsheet.Worksheet, _
                                              ByVal columnIndex As UInt32, ByVal rowIndex As UInt32, _
                                              ByVal stringValue As String, Optional ByVal strFieldType As String = "", _
                                              Optional ByVal styleIndex As UInt32 = Nothing, Optional ByVal hLinkUri As String = "", _
                                              Optional ByVal save As Boolean = True, Optional ByVal isFormula As Boolean = False, Optional ByVal strToolTip As String = "", _
                                              Optional ByVal useSharedString As Boolean = False) As Boolean

        Dim columnValue As String = stringValue
        Dim cellValueType As DocumentFormat.OpenXml.Spreadsheet.CellValues

        Select Case strFieldType
            Case "D"
                If Trim(stringValue) <> "" Then
                    cellValueType = DocumentFormat.OpenXml.Spreadsheet.CellValues.Number
                Else
                    If useSharedString Then
                        cellValueType = DocumentFormat.OpenXml.Spreadsheet.CellValues.SharedString
                    Else
                        cellValueType = DocumentFormat.OpenXml.Spreadsheet.CellValues.String
                    End If
                End If
            Case "N"
                cellValueType = DocumentFormat.OpenXml.Spreadsheet.CellValues.Number
            Case Else
                If useSharedString Then
                    cellValueType = DocumentFormat.OpenXml.Spreadsheet.CellValues.SharedString
                Else
                    cellValueType = DocumentFormat.OpenXml.Spreadsheet.CellValues.String
                End If
        End Select

        If Trim(hLinkUri) <> "" Then ExcelHelper.CreateBookmark(worksheet, columnIndex, rowIndex, hLinkUri, columnValue, strToolTip)
        Return SetCellValue(worksheet, columnIndex, rowIndex, cellValueType, columnValue, styleIndex, save, isFormula)
    End Function

    Public Shared Function AddSharedString(ByVal spreadsheet As SpreadsheetDocument, ByVal stringItem As String, Optional ByVal save As Boolean = True) As Boolean
        Dim sharedStringTable As SharedStringTable = spreadsheet.WorkbookPart.SharedStringTablePart.SharedStringTable

        Dim stringQuery = (From item In sharedStringTable _
                          Where item.InnerText = stringItem _
                          Select item).Count()

        If 0 = stringQuery Then
            sharedStringTable.AppendChild( _
               New DocumentFormat.OpenXml.Spreadsheet.SharedStringItem( _
                  New DocumentFormat.OpenXml.Spreadsheet.Text(stringItem)))

            ' Save the changes
            If save Then
                sharedStringTable.Save()
            End If
        End If

        Return True
    End Function
    Public Shared Function IndexOfSharedString(ByVal spreadsheet As SpreadsheetDocument, ByVal stringItem As String) As Int32
        Dim sharedStringTable As SharedStringTable = spreadsheet.WorkbookPart.SharedStringTablePart.SharedStringTable
        Dim found As Boolean = False
        Dim index As Int32 = 0

        For Each sharedString As SharedStringItem In SharedStringTable.Elements(Of SharedStringItem)()
            If sharedString.InnerText = stringItem Then
                found = True
                Exit For
            End If
            index = index + 1
        Next

        If found Then
            Return index
        Else
            Return -1
        End If
    End Function


    Public Shared Sub CreateBookmark(ByVal worksheet As DocumentFormat.OpenXml.Spreadsheet.Worksheet, _
                                      ByVal columnIndex As Integer, ByVal rowIndex As Integer, _
                                      ByVal strLocation As String, ByVal stringValue As String, Optional ByVal strToolTip As String = "")
        If IsNothing(worksheet) Then Exit Sub

        Dim hLinks = worksheet.GetFirstChild(Of Hyperlinks)()
        Dim mergeCells = worksheet.GetFirstChild(Of MergeCells)()
        Dim sheetData = worksheet.GetFirstChild(Of SheetData)()
        Dim autoFilter = worksheet.GetFirstChild(Of AutoFilter)()

        If IsNothing(hLinks) Then
            hLinks = New Hyperlinks
            If Not IsNothing(mergeCells) Then
                worksheet.InsertAfter(hLinks, mergeCells)
            ElseIf Not IsNothing(autoFilter) Then
                worksheet.InsertAfter(hLinks, autoFilter)
            ElseIf Not IsNothing(sheetData) Then
                worksheet.InsertAfter(hLinks, sheetData)
            End If

        End If

        Dim hLink As New Hyperlink With { _
            .Reference = ColumnNameFromIndex(columnIndex) & rowIndex, _
            .Location = strLocation, _
            .Display = stringValue, _
            .Tooltip = strToolTip _
            }

        hLinks.Append(hLink)


    End Sub
    Public Shared Sub SetCellStyle(ByVal worksheet As Worksheet, ByVal iStyleIndex As Integer, ByVal colIndex As Integer, ByVal rowIndex As Integer)
        If IsNothing(worksheet) OrElse colIndex < 1 OrElse rowIndex < 1 Then Exit Sub
        Dim cell As Cell = GetCell(worksheet, colIndex, rowIndex)
        If IsNothing(cell) Then Exit Sub
        cell.StyleIndex = iStyleIndex
    End Sub

#End Region

    Private Shared Sub CreateWorkSheetHierarchy(ByVal worksheet As Worksheet)
        ''Col
        'worksheet.InsertAt(New Columns, 0)
        ''SheetData
        worksheet.Append(New SheetData)
        ''AutoFilter
        'worksheet.Append(New AutoFilter)
        ''MergeCells
        'worksheet.Append(New MergeCells)
        ''Hyperlink
        'worksheet.InsertAt(New Hyperlink, 4)


    End Sub

#Region " READ CELLS "
    Public Shared Function ReadCellValue(ByVal cell As Cell, ByVal stringTablePart As Packaging.SharedStringTablePart) As String
        If cell.ChildElements.Count = 0 Then Return ""
        Dim value As String = cell.ElementAt(0).InnerText ''CellValue.InnerText;
        If Not IsNothing(cell.DataType) AndAlso (cell.DataType.Value = CellValues.SharedString) Then
            value = stringTablePart.SharedStringTable.ChildElements(Int32.Parse(value)).InnerText
        End If

        Return value
    End Function
    Public Shared Function ReadCellValue(ByVal worksheet As DocumentFormat.OpenXml.Spreadsheet.Worksheet, ByVal colIndex As Integer, ByVal rowIndex As Integer) As String

        If IsNothing(worksheet) OrElse colIndex < 1 OrElse rowIndex < 1 Then Return ""

        Dim cell As Cell = GetCell(worksheet, colIndex, rowIndex)
        If IsNothing(cell) Then Return ""

        Return cell.CellValue.Text
    End Function
    Public Shared Function ReadCellValue(ByVal worksheet As DocumentFormat.OpenXml.Spreadsheet.Worksheet, ByVal colIndex As Integer, _
                              ByVal rowIndex As Integer, ByVal stringTablePart As Packaging.SharedStringTablePart) As String

        If IsNothing(worksheet) OrElse colIndex < 1 OrElse rowIndex < 1 Then Return ""

        Dim cell As Cell = GetCell(worksheet, colIndex, rowIndex)
        If IsNothing(cell) Then Return ""

        If cell.ChildElements.Count = 0 Then Return ""

        Dim value As String = cell.ElementAt(0).InnerText ''CellValue.InnerText;

        If Not IsNothing(cell.DataType) AndAlso (cell.DataType.Value = CellValues.SharedString) Then
            value = stringTablePart.SharedStringTable.ChildElements(Int32.Parse(value)).InnerText
        End If

        Return value
    End Function
#End Region

#Region " INSERT IMAGE IN CELL "
    Public Shared Sub InsertImage(ByVal worksheetPart As DocumentFormat.OpenXml.Packaging.WorksheetPart, ByVal imageFileName As String, _
                           ByVal colIndex As Integer, ByVal rowIndex As Integer, _
                           ByVal maxWidth As Integer, ByVal maxHeight As Integer, _
                           ByVal offsetX As Integer, ByVal offsetY As Integer, _
                           Optional ByVal hLinkUrl As String = "", Optional ByVal isExternal As Boolean = False, Optional ByVal setColWidth As Boolean = False)

        If Trim(imageFileName) = "" OrElse Not File.Exists(imageFileName) Then Exit Sub

        ' ------------------- SET A VALUE TO ROW AND COLUMN -------------------
        ExcelHelper.SetStringCellValue(worksheetPart.Worksheet, colIndex, rowIndex, "", "", Nothing, , False)
        ' ---------------------------------------------------------------------

        ' ------------------- SET ROW HEIGHT ----------------------------------
        ExcelHelper.SetRowHeight(worksheetPart.Worksheet, rowIndex, maxHeight / 2)
        ' ---------------------------------------------------------------------

        ' ------------------- SET COLUMN WIDTH --------------------------------
        If setColWidth Then ExcelHelper.SetColumnWidth(worksheetPart.Worksheet, colIndex, maxWidth / 10)
        ' ---------------------------------------------------------------------

        Dim drawingsPart = If(worksheetPart.DrawingsPart, worksheetPart.AddNewPart(Of Packaging.DrawingsPart)())

        If Not worksheetPart.Worksheet.ChildElements.OfType(Of Drawing)().Any() Then
            If Not worksheetPart.Worksheet.ChildElements.OfType(Of TableParts)().Any() Then
                worksheetPart.Worksheet.Append(New Drawing() With { _
                    .Id = worksheetPart.GetIdOfPart(drawingsPart) _
                })
            Else
                worksheetPart.Worksheet.InsertAt(New Drawing() With { _
                    .Id = worksheetPart.GetIdOfPart(drawingsPart) _
                }, 6)
            End If
        End If

        If drawingsPart.WorksheetDrawing Is Nothing Then
            drawingsPart.WorksheetDrawing = New DocumentFormat.OpenXml.Drawing.Spreadsheet.WorksheetDrawing()
        End If

        Dim worksheetDrawing = drawingsPart.WorksheetDrawing

        Dim imagePart = drawingsPart.AddImagePart(Packaging.ImagePartType.Jpeg)

        Using stream = New FileStream(imageFileName, FileMode.Open)
            imagePart.FeedData(stream)
        End Using

        Dim positioningEMU = New ImagePositioningEMU(imageFileName, maxWidth, maxHeight, offsetX, offsetY)

        Dim extentsCx = positioningEMU.Width
        Dim extentsCy = positioningEMU.Height

        If extentsCy > positioningEMU.MaxHeight OrElse extentsCx > positioningEMU.MaxWidth Then
            Dim scaleX = CDbl(extentsCx) / CDbl(positioningEMU.MaxWidth)
            Dim scaleY = CDbl(extentsCy) / CDbl(positioningEMU.MaxHeight)
            Dim scale = System.Math.Max(scaleX, scaleY)
            extentsCx = CInt(CDbl(extentsCx) / scale)
            extentsCy = CInt(CDbl(extentsCy) / scale)
        End If

        Dim colOffset = positioningEMU.OffsetX
        Dim rowOffset = positioningEMU.OffsetY

        Dim nvps = worksheetDrawing.Descendants(Of DocumentFormat.OpenXml.Drawing.Spreadsheet.NonVisualDrawingProperties)()
        Dim nvpId = If(nvps.Count() > 0, CType(worksheetDrawing.Descendants(Of DocumentFormat.OpenXml.Drawing.Spreadsheet.NonVisualDrawingProperties)().Max(Function(p) p.Id.Value), UInteger) + 1, 1UI)

        If Trim(hLinkUrl) <> "" Then
            If Not isExternal AndAlso Not Trim(hLinkUrl).StartsWith("#") Then hLinkUrl = "#" & hLinkUrl
            drawingsPart.AddHyperlinkRelationship(New Uri(hLinkUrl, UriKind.Relative), isExternal, "rId" & Convert.ToString(nvpId))
        End If

        Dim oneCellAnchor = _
            New DocumentFormat.OpenXml.Drawing.Spreadsheet.OneCellAnchor(New DocumentFormat.OpenXml.Drawing.Spreadsheet.FromMarker() With { _
                 .ColumnId = New DocumentFormat.OpenXml.Drawing.Spreadsheet.ColumnId((colIndex - 1).ToString()), _
                 .RowId = New DocumentFormat.OpenXml.Drawing.Spreadsheet.RowId((rowIndex - 1).ToString()), _
                 .ColumnOffset = New DocumentFormat.OpenXml.Drawing.Spreadsheet.ColumnOffset(colOffset.ToString()), _
                 .RowOffset = New DocumentFormat.OpenXml.Drawing.Spreadsheet.RowOffset(rowOffset.ToString()) _
            }, _
            New DocumentFormat.OpenXml.Drawing.Spreadsheet.Extent() With { _
                 .Cx = extentsCx, _
                 .Cy = extentsCy _
            }, _
            New DocumentFormat.OpenXml.Drawing.Spreadsheet.Picture( _
                New DocumentFormat.OpenXml.Drawing.Spreadsheet.NonVisualPictureProperties( _
                    New DocumentFormat.OpenXml.Drawing.Spreadsheet.NonVisualDrawingProperties() With { _
                        .Id = nvpId, _
                        .Name = "Picture " & Convert.ToString(nvpId), _
                        .Description = imageFileName, _
                        .HyperlinkOnClick = IIf(Trim(hLinkUrl) <> "", New DocumentFormat.OpenXml.Drawing.HyperlinkOnClick With { _
                                                .Id = "rId" & Convert.ToString(nvpId) _
                                            }, Nothing) _
            }, _
                    New DocumentFormat.OpenXml.Drawing.Spreadsheet.NonVisualPictureDrawingProperties( _
                        New DocumentFormat.OpenXml.Drawing.PictureLocks() With { _
                        .NoChangeAspect = True _
            })), _
            New DocumentFormat.OpenXml.Drawing.Spreadsheet.BlipFill(New DocumentFormat.OpenXml.Drawing.Blip() With { _
                 .Embed = drawingsPart.GetIdOfPart(imagePart), _
                 .CompressionState = DocumentFormat.OpenXml.Drawing.BlipCompressionValues.Print _
            }, _
            New DocumentFormat.OpenXml.Drawing.Stretch( _
                New DocumentFormat.OpenXml.Drawing.FillRectangle())), _
                New DocumentFormat.OpenXml.Drawing.Spreadsheet.ShapeProperties( _
                    New DocumentFormat.OpenXml.Drawing.Transform2D(New DocumentFormat.OpenXml.Drawing.Offset() With { _
                         .X = 0, _
                         .Y = 0 _
            }, _
            New DocumentFormat.OpenXml.Drawing.Extents() With { _
                 .Cx = extentsCx, _
                 .Cy = extentsCy _
            }), _
            New DocumentFormat.OpenXml.Drawing.PresetGeometry() With { _
                .Preset = DocumentFormat.OpenXml.Drawing.ShapeTypeValues.Rectangle _
            })), _
            New DocumentFormat.OpenXml.Drawing.Spreadsheet.ClientData())

        worksheetDrawing.Append(oneCellAnchor)

    End Sub
    Public Shared Function ReadImages(ByVal workBookPart As Packaging.WorkbookPart, ByVal colIndex As Integer, ByVal rowIndex As Integer) As Byte()

        If IsNothing(workBookPart) Then Return Nothing

        Dim workSheet = workBookPart.WorksheetParts.Where(Function(d) IsNothing(d.DrawingsPart) = False).FirstOrDefault

        If IsNothing(workSheet) Then Return Nothing

        Dim cellHoldingPicture As DocumentFormat.OpenXml.Drawing.Spreadsheet.TwoCellAnchor = workSheet.DrawingsPart.WorksheetDrawing.OfType(Of DocumentFormat.OpenXml.Drawing.Spreadsheet.TwoCellAnchor)().Where(Function(c) c.FromMarker.RowId.Text = rowIndex.ToString AndAlso c.FromMarker.ColumnId.Text = colIndex.ToString).FirstOrDefault()

        If IsNothing(cellHoldingPicture) Then Return Nothing

        Dim picture = cellHoldingPicture.OfType(Of DocumentFormat.OpenXml.Drawing.Spreadsheet.Picture)().FirstOrDefault()
        Dim rIdofPicture As String = picture.BlipFill.Blip.Embed
        Dim imageInThisCell As DocumentFormat.OpenXml.Packaging.ImagePart = DirectCast(workSheet.DrawingsPart.GetPartById(rIdofPicture), DocumentFormat.OpenXml.Packaging.ImagePart)

        Dim stream As IO.Stream = imageInThisCell.GetStream()
        Dim length As Long = stream.Length
        Dim byteStream As Byte() = New Byte(length - 1) {}
        stream.Read(byteStream, 0, CInt(length))

        'Dim imageAsString = Convert.ToBase64String(byteStream)
        Return byteStream

    End Function

    Public Shared Function ReadMultipleImages(ByVal workBookPart As Packaging.WorkbookPart, ByVal colIndex As Integer, ByVal rowIndex As Integer, ByVal strSheetName As String) As List(Of Byte())
        Dim lstByteStream As List(Of Byte()) = New List(Of Byte())

        If IsNothing(workBookPart) Then Return Nothing

        Dim workSheet = workBookPart.WorksheetParts.Where(Function(d) IsNothing(d.DrawingsPart) = False).FirstOrDefault

        If IsNothing(workSheet) Then Return Nothing

        Dim iImageCount As Integer = workSheet.DrawingsPart.WorksheetDrawing.OfType(Of DocumentFormat.OpenXml.Drawing.Spreadsheet.TwoCellAnchor)().Where(Function(c) c.FromMarker.RowId.Text = rowIndex.ToString AndAlso c.FromMarker.ColumnId.Text = colIndex.ToString).Count


        For iLoop = 0 To iImageCount - 1
            Dim cellHoldingPicture As DocumentFormat.OpenXml.Drawing.Spreadsheet.TwoCellAnchor = workSheet.DrawingsPart.WorksheetDrawing.OfType(Of DocumentFormat.OpenXml.Drawing.Spreadsheet.TwoCellAnchor)().Where(Function(c) c.FromMarker.RowId.Text = rowIndex.ToString AndAlso c.FromMarker.ColumnId.Text = colIndex.ToString).ElementAt(iLoop)

            If IsNothing(cellHoldingPicture) Then Return Nothing

            Dim picture = cellHoldingPicture.OfType(Of DocumentFormat.OpenXml.Drawing.Spreadsheet.Picture)().FirstOrDefault()

            If IsNothing(picture) Then Continue For

            Dim rIdofPicture As String = picture.BlipFill.Blip.Embed
            Dim imageInThisCell As DocumentFormat.OpenXml.Packaging.ImagePart = DirectCast(workSheet.DrawingsPart.GetPartById(rIdofPicture), DocumentFormat.OpenXml.Packaging.ImagePart)

            If IsNothing(imageInThisCell) Then Continue For

            Dim stream As IO.Stream = imageInThisCell.GetStream()
            Dim length As Long = stream.Length
            Dim byteStream As Byte() = New Byte(length - 1) {}
            stream.Read(byteStream, 0, CInt(length))
            lstByteStream.Add(byteStream)
        Next

        Return lstByteStream

    End Function
#End Region

#Region " CREATE / MANIPULATE CELL "
    Private Shared Function SetCellValue(ByVal worksheet As DocumentFormat.OpenXml.Spreadsheet.Worksheet, _
                                         ByVal columnIndex As UInt32, ByVal rowIndex As UInt32, _
                                         ByVal valueType As DocumentFormat.OpenXml.Spreadsheet.CellValues, _
                                         ByVal value As String, ByVal styleIndex As UInt32?, Optional ByVal save As Boolean = True, _
                                         Optional ByVal isFormula As Boolean = False) As Boolean

        Dim row As DocumentFormat.OpenXml.Spreadsheet.Row
        Dim cell As DocumentFormat.OpenXml.Spreadsheet.Cell
        Dim columns As DocumentFormat.OpenXml.Spreadsheet.Columns

        ' Create Row
        row = GetRow(worksheet, rowIndex)
        If IsNothing(row) Then Return False

        ' Create Cell
        cell = GetCell(row, columnIndex, rowIndex)
        If IsNothing(cell) Then Return False

        ' Create Column
        columns = GetColumns(worksheet, columnIndex)

        ' Add the value 

        If isFormula Then
            cell.CellFormula = New CellFormula(Trim(value))
        Else
            cell.CellValue = IIf(Trim(value) <> "", New DocumentFormat.OpenXml.Spreadsheet.CellValue(value), Nothing)
        End If

        If Not (styleIndex Is Nothing) Then
            cell.StyleIndex = styleIndex
        End If
        If (valueType <> DocumentFormat.OpenXml.Spreadsheet.CellValues.Date) Then
            cell.DataType = New DocumentFormat.OpenXml.EnumValue(Of DocumentFormat.OpenXml.Spreadsheet.CellValues)(valueType)
        End If



        If (save) Then
            worksheet.Save()
        End If

        Return True
    End Function
    Public Shared Function CreateMergedCells(ByVal worksheet As DocumentFormat.OpenXml.Spreadsheet.Worksheet, ByVal ColStartIndex As Integer, _
                    ByVal RowStartIndex As Integer, ByVal ColEndIndex As Integer, ByVal RowEndIndex As Integer) As Boolean

        If (worksheet Is Nothing) Then Return False

        Dim mergeCells As MergeCells

        If worksheet.Elements(Of MergeCells)().Count() > 0 Then
            mergeCells = worksheet.Elements(Of MergeCells)().First()
        Else
            mergeCells = New MergeCells()

            ' Insert a MergeCells object into the specified position.
            If worksheet.Elements(Of CustomSheetView)().Count() > 0 Then
                worksheet.InsertAfter(mergeCells, worksheet.Elements(Of CustomSheetView)().First())
            Else
                worksheet.InsertAfter(mergeCells, worksheet.Elements(Of SheetData)().First())
            End If
        End If

        ' Create the merged cell and append it to the MergeCells collection.
        Dim mergeCell As New MergeCell() With { _
         .Reference = New StringValue(ExcelHelper.ColumnNameFromIndex(ColStartIndex) & RowStartIndex & ":" & ExcelHelper.ColumnNameFromIndex(ColEndIndex) & RowEndIndex) _
        }
        mergeCells.Append(mergeCell)
        'worksheet.Save()

        Return True
    End Function
    Public Shared Function CreateTable(ByVal spreadsheet As DocumentFormat.OpenXml.Packaging.SpreadsheetDocument, ByVal strSheetName As String, _
                                       ByVal ColStartIndex As Integer, ByVal RowStartIndex As Integer, ByVal ColEndIndex As Integer, ByVal RowEndIndex As Integer) As Table


        Dim worksheetPart = GetWorkSheetPart(spreadsheet, strSheetName)

        If IsNothing(worksheetPart) Then Return Nothing

        Dim table As New Table With { _
                .Id = worksheetPart.TableDefinitionParts.Count, _
                .Name = "Table" & (worksheetPart.TableDefinitionParts.Count).ToString, _
                .DisplayName = "Table" & (worksheetPart.TableDefinitionParts.Count).ToString, _
                .Reference = ColumnNameFromIndex(ColStartIndex) & RowStartIndex & ":" & ColumnNameFromIndex(ColEndIndex) & RowEndIndex _
            }

        Return table
    End Function
#End Region

#Region " ADD HEADER / FOOTER "
    Public Enum HeaderType
        AllHeader
        OddHeader
        EvenHeader
        FirstHeader
    End Enum
    Public Enum FooterType
        AllFooter
        OddFooter
        EvenFooter
        FirstFooter
    End Enum

    Public Shared Sub AddHeader(ByVal worksheet As DocumentFormat.OpenXml.Spreadsheet.Worksheet, ByVal LeftHeaderText As String, ByVal CenterHeaderText As String, ByVal RightHeaderText As String, ByVal hType As HeaderType)
        If IsNothing(worksheet) Then Exit Sub

        Dim hf As HeaderFooter = worksheet.Descendants(Of HeaderFooter).FirstOrDefault()

        Dim strValue As String = ""

        If (Trim(LeftHeaderText) <> "") Then strValue = "&L" & LeftHeaderText
        If (Trim(CenterHeaderText) <> "") Then strValue &= "&C" & CenterHeaderText
        If (Trim(RightHeaderText) <> "") Then strValue &= "&R" & RightHeaderText


        If IsNothing(hf) Then
            hf = New HeaderFooter()
            worksheet.AppendChild(Of HeaderFooter)(hf)
        End If



        If Not IsNothing(hf) Then

            Select Case hType
                Case HeaderType.EvenHeader, HeaderType.OddHeader
                    hf.DifferentOddEven = True
                Case HeaderType.FirstHeader
                    hf.DifferentFirst = True
            End Select

            Select Case hType

                Case HeaderType.AllHeader
                    hf.EvenHeader = New EvenHeader
                    hf.EvenHeader.Text = strValue

                    hf.OddHeader = New OddHeader
                    hf.OddHeader.Text = strValue

                Case HeaderType.EvenHeader
                    hf.EvenHeader = New EvenHeader
                    hf.EvenHeader.Text = strValue

                Case HeaderType.OddHeader
                    hf.OddHeader = New OddHeader
                    hf.OddHeader.Text = strValue

                Case HeaderType.FirstHeader
                    hf.FirstHeader = New FirstHeader
                    hf.FirstHeader.Text = strValue

            End Select
        End If
        'worksheet.Save()

    End Sub
    Public Shared Sub AddFooter(ByVal worksheet As DocumentFormat.OpenXml.Spreadsheet.Worksheet, ByVal LeftFooterText As String, ByVal CenterFooterText As String, ByVal RightFooterText As String, ByVal fType As FooterType)
        If IsNothing(worksheet) Then Exit Sub

        Dim hf As HeaderFooter = worksheet.Descendants(Of HeaderFooter).FirstOrDefault()

        Dim strValue As String = ""

        If (Trim(LeftFooterText) <> "") Then strValue = "&L" & LeftFooterText
        If (Trim(CenterFooterText) <> "") Then strValue &= "&C" & CenterFooterText
        If (Trim(RightFooterText) <> "") Then strValue &= "&R" & RightFooterText


        If IsNothing(hf) Then
            hf = New HeaderFooter()
            worksheet.AppendChild(Of HeaderFooter)(hf)
        End If

        If Not IsNothing(hf) Then

            Select Case fType
                Case FooterType.EvenFooter, FooterType.OddFooter
                    hf.DifferentOddEven = True
                Case FooterType.FirstFooter
                    hf.DifferentFirst = True
            End Select

            Select Case fType

                Case FooterType.AllFooter
                    hf.EvenFooter = New EvenFooter
                    hf.EvenFooter.Text = strValue

                    hf.OddFooter = New OddFooter
                    hf.OddFooter.Text = strValue

                Case FooterType.EvenFooter
                    hf.EvenFooter = New EvenFooter
                    hf.EvenFooter.Text = strValue

                Case FooterType.OddFooter
                    hf.OddFooter = New OddFooter
                    hf.OddFooter.Text = strValue

                Case FooterType.FirstFooter
                    hf.FirstFooter = New FirstFooter
                    hf.FirstFooter.Text = strValue

            End Select
        End If
        'worksheet.Save()

    End Sub
#End Region

#Region " ACTIVATE / CLOSE EXCEL FILE "
    Public Shared Function ActivateExcelFile(ByVal strFilePath As String, Optional ByVal isEditable As Boolean = True) As DocumentFormat.OpenXml.Packaging.SpreadsheetDocument
        If Trim(strFilePath) = "" OrElse Not File.Exists(strFilePath) Then Exit Function
        Try
            Return DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(strFilePath, isEditable)
        Catch ex As Exception
            Return Nothing
        End Try

    End Function
    Public Shared Function CloseExcelFile(ByVal spreadsheet As DocumentFormat.OpenXml.Packaging.SpreadsheetDocument) As Boolean
        If IsNothing(spreadsheet) Then Return False
        Try
            spreadsheet.Close()
            Return True
        Catch ex As Exception
            Return False
        End Try
    End Function
#End Region

#Region " SUPPORT FUNCTIONS "

#Region " SET ROW HEIGHT "
    Public Shared Sub SetRowHeight(ByVal worksheet As DocumentFormat.OpenXml.Spreadsheet.Worksheet, ByVal rowIndex As Int32, ByVal height As Int32)

        Dim row As DocumentFormat.OpenXml.Spreadsheet.Row
        Dim previousRow As DocumentFormat.OpenXml.Spreadsheet.Row = Nothing
        Dim loopCounter As Int32

        Dim sheetData As DocumentFormat.OpenXml.Spreadsheet.SheetData = worksheet.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.SheetData)()

        Dim rowQuery = From item In sheetData.Elements(Of DocumentFormat.OpenXml.Spreadsheet.Row)() _
                             Where DocumentFormat.OpenXml.UInt32Value.ToUInt32(item.RowIndex) = rowIndex _
                             Select item
        row = rowQuery.First()

        If Not IsNothing(row) Then
            row.Height.Value = height
            row.CustomHeight.Value = True
        End If

    End Sub
#End Region

#Region " SET COLUMN "
    Public Shared Function SetColumnWidth(ByVal worksheet As DocumentFormat.OpenXml.Spreadsheet.Worksheet, ByVal columnIndex As Int32, ByVal width As Double) As Boolean
        Dim columns As DocumentFormat.OpenXml.Spreadsheet.Columns
        Dim column As DocumentFormat.OpenXml.Spreadsheet.Column

        ' Get the column collection exists
        columns = worksheet.Elements(Of DocumentFormat.OpenXml.Spreadsheet.Columns)().FirstOrDefault()
        If (columns Is Nothing) Then
            Return False
        End If
        ' Get the column DocumentFormat.OpenXml.UInt32Value.FromUInt32(System.Convert.ToUInt32(
        Dim colQuery = From item In columns.Elements(Of DocumentFormat.OpenXml.Spreadsheet.Column)() _
                       Where DocumentFormat.OpenXml.UInt32Value.ToUInt32(item.Min) = columnIndex _
                       Select item
        column = colQuery.FirstOrDefault()
        'column = columns.Elements(Of DocumentFormat.OpenXml.Spreadsheet.Column)().Where(Function(item) item.Min = columnIndex).FirstOrDefault()
        If (columns Is Nothing) Then
            Return False
        End If
        column.Width = width
        column.CustomWidth = True

        'worksheet.Save()

        Return True
    End Function
    Public Shared Sub SetColumnHidden(ByVal workSheet As Worksheet, ByVal colIndex As Int32, ByVal colVisiblity As Boolean)
        If IsNothing(workSheet) Then Exit Sub
        Dim column As DocumentFormat.OpenXml.Spreadsheet.Column
        column = GetColumn(workSheet, colIndex)
        If IsNothing(column) Then Exit Sub
        'column.Width = 0
        column.Hidden = colVisiblity
    End Sub
#End Region

    Public Shared Function ColumnNameFromIndex(ByVal columnIndex As UInt32) As String
        Dim remainder As UInt32
        Dim columnName As String = ""

        While (columnIndex > 0)
            remainder = (columnIndex - 1) Mod 26
            columnName = System.Convert.ToChar(65 + remainder).ToString() + columnName
            columnIndex = ((columnIndex - remainder) / 26)
        End While

        Return columnName
    End Function

    '' WorkBookPart
    Public Shared Function GetWorkBookPart(ByVal spreadSheet As Packaging.SpreadsheetDocument) As Packaging.WorkbookPart
        If IsNothing(spreadSheet) Then Return Nothing
        Return spreadSheet.WorkbookPart
    End Function

    '' WorkBook
    Public Shared Function GetWorkBook(ByVal spreadSheet As Packaging.SpreadsheetDocument) As Spreadsheet.Workbook
        Dim workBookPart As Packaging.WorkbookPart = GetWorkBookPart(spreadSheet)
        If IsNothing(workBookPart) Then Return Nothing
        Return workBookPart.Workbook
    End Function

    '' WorkSheetPart
    Public Shared Function GetWorkSheetPart(ByVal spreadSheet As Packaging.SpreadsheetDocument, Optional ByVal WorkSheetName As String = "") As Packaging.WorksheetPart
        Dim workBookPart As Packaging.WorkbookPart = GetWorkBookPart(spreadSheet)
        If IsNothing(workBookPart) Then Return Nothing

        Dim worksheetPart
        If Not String.IsNullOrEmpty(WorkSheetName) Then
            worksheetPart = DirectCast(workBookPart.GetPartById( _
                      workBookPart.Workbook.Sheets.Elements(Of Sheet)().[Single](Function(s) s.Name = WorkSheetName).Id.Value), Packaging.WorksheetPart)
        Else
            worksheetPart = workBookPart.WorksheetParts.FirstOrDefault()
        End If


        If IsNothing(worksheetPart) Then Return Nothing
        Return worksheetPart
    End Function

    '' WorkSheet
    Public Shared Function GetWorkSheet(ByVal spreadSheet As Packaging.SpreadsheetDocument, Optional ByVal WorkSheetName As String = "") As Spreadsheet.Worksheet
        Dim worksheetPart = GetWorkSheetPart(spreadSheet, WorkSheetName)
        If IsNothing(worksheetPart) Then Return Nothing
        Return worksheetPart.Worksheet
    End Function
    '' Sheets
    Public Shared Function GetSheets(ByVal spreadSheet As Packaging.SpreadsheetDocument) As Spreadsheet.Sheets
        Dim workBook = GetWorkBook(spreadSheet)
        If IsNothing(workBook) Then Return Nothing
        Dim sheets As Spreadsheet.Sheets
        sheets = workBook.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.Sheets)()
        Return sheets
    End Function

    '' Sheet
    Public Shared Function GetSheet(ByVal spreadSheet As Packaging.SpreadsheetDocument, Optional ByVal WorkSheetName As String = "") As Spreadsheet.Sheet
        Dim workBook = GetWorkBook(spreadSheet)
        If IsNothing(workBook) Then Return Nothing
        Dim sheet As Spreadsheet.Sheet
        If Not String.IsNullOrEmpty(WorkSheetName) Then
            sheet = workBook.Descendants(Of DocumentFormat.OpenXml.Spreadsheet.Sheet)().Where(Function(s) s.Name.Value = WorkSheetName).FirstOrDefault()
        Else
            sheet = workBook.Descendants(Of DocumentFormat.OpenXml.Spreadsheet.Sheet)().FirstOrDefault()
        End If
        Return sheet
    End Function

    '' SheetData
    Public Shared Function GetSheetData(ByVal spreadSheet As Packaging.SpreadsheetDocument, Optional ByVal WorkSheetName As String = "") As Spreadsheet.SheetData
        Dim worksheet As Spreadsheet.Worksheet = GetWorkSheet(spreadSheet, WorkSheetName)
        If IsNothing(worksheet) Then Return Nothing
        Dim sheetData = worksheet.GetFirstChild(Of SheetData)()
        Return sheetData
    End Function
    Public Shared Function GetSheetData(ByVal worksheet As Worksheet) As Spreadsheet.SheetData
        If IsNothing(worksheet) Then Return Nothing
        Dim sheetData = worksheet.GetFirstChild(Of SheetData)()
        Return sheetData
    End Function
    ''SharedStringParts
    Public Shared Function GetSharedStringTableParts(ByVal spreadSheet As Packaging.SpreadsheetDocument) As Packaging.SharedStringTablePart

        Dim workbookPart As DocumentFormat.OpenXml.Packaging.WorkbookPart = GetWorkBookPart(spreadSheet)

        If IsNothing(workbookPart) Then Return Nothing

        Return workbookPart.SharedStringTablePart

    End Function

    ''SharedStringTable
    Public Shared Function GetSharedStringTable(ByVal spreadSheet As Packaging.SpreadsheetDocument) As SharedStringTable

        Dim sharedStringTblPart As DocumentFormat.OpenXml.Packaging.SharedStringTablePart = GetSharedStringTableParts(spreadSheet)

        If IsNothing(sharedStringTblPart) Then Return Nothing

        Return sharedStringTblPart.SharedStringTable

    End Function
    ''PivotTableCacheDefinitionPart
    Public Shared Function GetPivotTableCacheDefinitionPart(ByVal spreadSheet As Packaging.SpreadsheetDocument) As PivotTableCacheDefinitionPart

        Dim workbookPart As DocumentFormat.OpenXml.Packaging.WorkbookPart = GetWorkBookPart(spreadSheet)

        If IsNothing(workbookPart) Then Return Nothing

        Return workbookPart.GetPartsOfType(Of PivotTableCacheDefinitionPart)().FirstOrDefault()

    End Function
    ''PivotTableCacheRecordsPart
    Public Shared Function GetPivotTableCacheRecordsPart(ByVal spreadSheet As Packaging.SpreadsheetDocument) As PivotTableCacheRecordsPart
        Dim workbookPart As DocumentFormat.OpenXml.Packaging.WorkbookPart = GetWorkBookPart(spreadSheet)
        If IsNothing(workbookPart) Then Return Nothing
        Dim pivotTblDefPart As PivotTableCacheDefinitionPart = GetPivotTableCacheDefinitionPart(spreadSheet)
        Return pivotTblDefPart.PivotTableCacheRecordsPart
    End Function
    ''PivotTablePart
    Public Shared Function GetPivotTablePart(ByVal spreadSheet As Packaging.SpreadsheetDocument, Optional ByVal WorkSheetName As String = "") As PivotTablePart
        Dim worksheetPart As DocumentFormat.OpenXml.Packaging.WorksheetPart = GetWorkSheetPart(spreadSheet, WorkSheetName)
        If IsNothing(worksheetPart) Then Return Nothing
        Return worksheetPart.GetPartsOfType(Of PivotTablePart)().FirstOrDefault
    End Function
    Public Shared Function GetMergeCells(ByVal worksheet As Worksheet) As MergeCells
        If IsNothing(worksheet) Then Return Nothing
        Dim mergeCells = worksheet.GetFirstChild(Of MergeCells)()
        Return mergeCells
    End Function

    Public Shared Function GetRow(ByVal worksheet As DocumentFormat.OpenXml.Spreadsheet.Worksheet, ByVal rowIndex As Integer) As Row

        Dim sheetData As DocumentFormat.OpenXml.Spreadsheet.SheetData = worksheet.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.SheetData)()
        If IsNothing(sheetData) Then Return Nothing

        Dim loopCounter As Int32

        Dim row, previousRow As Row
        row = Nothing : previousRow = Nothing

        Dim rowQuery = From item In sheetData.Elements(Of DocumentFormat.OpenXml.Spreadsheet.Row)() _
                      Where DocumentFormat.OpenXml.UInt32Value.ToUInt32(item.RowIndex) = rowIndex _
                      Select item
        If rowQuery.Count() <> 0 Then
            row = rowQuery.First()
        Else
            row = New DocumentFormat.OpenXml.Spreadsheet.Row() With { _
                .RowIndex = rowIndex, _
                .Height = 20, _
                .CustomHeight = False _
            }
            Dim prevRowQuery = From item In sheetData.Elements(Of DocumentFormat.OpenXml.Spreadsheet.Row)() _
                               Where DocumentFormat.OpenXml.UInt32Value.ToUInt32(item.RowIndex) = loopCounter _
                               Select item
            For counter As Int32 = rowIndex - 1 To 1 Step -1
                loopCounter = counter
                previousRow = prevRowQuery.FirstOrDefault()
                If Not (previousRow Is Nothing) Then
                    Exit For
                End If
            Next
            sheetData.InsertAfter(row, previousRow)
        End If
        Return row
    End Function
    Public Shared Function GetCell(ByVal row As Row, ByVal colIndex As Integer, ByVal rowIndex As Integer) As Cell

        If IsNothing(row) OrElse rowIndex < 1 OrElse colIndex < 1 Then Return Nothing

        Dim cell, previousCell As Cell
        Dim loopCounter As Int32
        Dim cellAddress As String = ExcelHelper.ColumnNameFromIndex(colIndex) & rowIndex

        previousCell = Nothing

        Dim cellQuery = From item In row.Elements(Of DocumentFormat.OpenXml.Spreadsheet.Cell)() _
                        Where item.CellReference.Value = cellAddress _
                        Select item
        If (cellQuery.Count() > 0) Then
            cell = cellQuery.First()
        Else
            ' Find the previous existing cell in the row
            Dim prevCellQuery = From item In row.Elements(Of DocumentFormat.OpenXml.Spreadsheet.Cell)() _
                                Where item.CellReference.Value = ExcelHelper.ColumnNameFromIndex(loopCounter) & rowIndex
            For counter As Int32 = colIndex - 1 To 1 Step -1
                loopCounter = counter
                previousCell = prevCellQuery.FirstOrDefault()
                If Not (previousCell Is Nothing) Then
                    Exit For
                End If
            Next
            cell = New DocumentFormat.OpenXml.Spreadsheet.Cell() With { _
                .CellReference = cellAddress _
            }
            row.InsertAfter(cell, previousCell)
        End If

        Return cell
    End Function
    Public Shared Function GetCell(ByVal worksheet As DocumentFormat.OpenXml.Spreadsheet.Worksheet, ByVal colIndex As Integer, ByVal rowIndex As Integer) As Cell

        If IsNothing(worksheet) OrElse rowIndex < 1 OrElse colIndex < 1 Then Return Nothing

        Dim row As Row = GetRow(worksheet, rowIndex)

        If IsNothing(row) Then Return Nothing

        Dim cell, previousCell As Cell
        Dim loopCounter As Int32
        Dim cellAddress As String = ExcelHelper.ColumnNameFromIndex(colIndex) & rowIndex

        previousCell = Nothing

        Dim cellQuery = From item In row.Elements(Of DocumentFormat.OpenXml.Spreadsheet.Cell)() _
                        Where item.CellReference.Value = cellAddress _
                        Select item
        If (cellQuery.Count() > 0) Then
            cell = cellQuery.First()
        Else
            ' Find the previous existing cell in the row
            Dim prevCellQuery = From item In row.Elements(Of DocumentFormat.OpenXml.Spreadsheet.Cell)() _
                                Where item.CellReference.Value = ExcelHelper.ColumnNameFromIndex(loopCounter) & rowIndex
            For counter As Int32 = colIndex - 1 To 1 Step -1
                loopCounter = counter
                previousCell = prevCellQuery.FirstOrDefault()
                If Not (previousCell Is Nothing) Then
                    Exit For
                End If
            Next
            cell = New DocumentFormat.OpenXml.Spreadsheet.Cell() With { _
                .CellReference = cellAddress _
            }
            row.InsertAfter(cell, previousCell)
        End If

        Return cell
    End Function
    Public Shared Function GetColumns(ByVal worksheet As DocumentFormat.OpenXml.Spreadsheet.Worksheet, ByVal colIndex As Integer) As Columns
        If IsNothing(worksheet) OrElse colIndex < 1 Then Return Nothing

        Dim columns As DocumentFormat.OpenXml.Spreadsheet.Columns
        Dim previousColumn As DocumentFormat.OpenXml.Spreadsheet.Column = Nothing

        Dim loopCounter As Int32 = 0
        columns = worksheet.Elements(Of DocumentFormat.OpenXml.Spreadsheet.Columns)().FirstOrDefault()
        Dim sheetFormatPr = worksheet.Elements(Of DocumentFormat.OpenXml.Spreadsheet.SheetFormatProperties)().FirstOrDefault()
        If (columns Is Nothing) Then
            If IsNothing(sheetFormatPr) Then
                columns = worksheet.InsertAt(New DocumentFormat.OpenXml.Spreadsheet.Columns(), 0)
            Else
                columns = worksheet.InsertAfter(New DocumentFormat.OpenXml.Spreadsheet.Columns(), sheetFormatPr)
            End If
        End If
        ' Check if the column exists
        Dim colQuery = From item In columns.Elements(Of DocumentFormat.OpenXml.Spreadsheet.Column)() _
                       Where DocumentFormat.OpenXml.UInt32Value.ToUInt32(item.Min) = colIndex _
                       Select item
        If colQuery.Count() = 0 Then
            ' Find the previous existing column in the columns
            Dim prevColQuery = From item In columns.Elements(Of DocumentFormat.OpenXml.Spreadsheet.Column)() _
                   Where DocumentFormat.OpenXml.UInt32Value.ToUInt32(item.Min) = loopCounter _
                   Select item
            For counter As Int32 = colIndex - 1 To 1 Step -1
                loopCounter = counter
                previousColumn = prevColQuery.FirstOrDefault()
                If Not (previousColumn Is Nothing) Then
                    Exit For
                End If
            Next
            columns.InsertAfter( _
               New DocumentFormat.OpenXml.Spreadsheet.Column() With { _
                  .Min = colIndex, _
                  .Max = colIndex, _
                  .CustomWidth = True, _
                  .Width = 9 _
               }, previousColumn)
        End If
        Return columns
    End Function
    Public Shared Function GetColumn(ByVal worksheet As DocumentFormat.OpenXml.Spreadsheet.Worksheet, ByVal colIndex As Integer) As Column
        If IsNothing(worksheet) OrElse colIndex < 1 Then Return Nothing

        Dim columns As DocumentFormat.OpenXml.Spreadsheet.Columns
        columns = GetColumns(worksheet, colIndex)

        If IsNothing(columns) Then Return Nothing

        Dim column As DocumentFormat.OpenXml.Spreadsheet.Column = Nothing
        Dim prevColumn As DocumentFormat.OpenXml.Spreadsheet.Column = Nothing

        Dim loopCounter As Int32 = 0

        ' Check if the column exists
        Dim colQuery = From item In columns.Elements(Of DocumentFormat.OpenXml.Spreadsheet.Column)() _
                       Where DocumentFormat.OpenXml.UInt32Value.ToUInt32(item.Min) = colIndex _
                       Select item
        If colQuery.Count() <> 0 Then
            column = colQuery.FirstOrDefault()
        Else
            ' Find the previous existing column in the columns
            Dim prevColQuery = From item In columns.Elements(Of DocumentFormat.OpenXml.Spreadsheet.Column)() _
                   Where DocumentFormat.OpenXml.UInt32Value.ToUInt32(item.Min) = loopCounter _
                   Select item
            For counter As Int32 = colIndex - 1 To 1 Step -1
                loopCounter = counter
                prevColumn = prevColQuery.FirstOrDefault()
                If Not (prevColumn Is Nothing) Then
                    Exit For
                End If
            Next
            column = New Column() With { _
                  .Min = colIndex, _
                  .Max = colIndex, _
                  .CustomWidth = True, _
                  .Width = 9 _
               }
            columns.InsertAfter(column, prevColumn)
        End If
        Return column
    End Function
    Public Shared Function GetSheetDimension(ByVal spreadSheet As Packaging.SpreadsheetDocument, ByVal strWorkSheetName As String) As SheetDimension
        Dim workSheet As Worksheet = GetWorkSheet(spreadSheet, strWorkSheetName)
        If IsNothing(workSheet) Then Return Nothing
        Dim sheetDimension As SheetDimension = workSheet.GetFirstChild(Of SheetDimension)()
        Return sheetDimension
    End Function

    Public Shared Function GenerateImage(ByVal file As Byte(), ByVal strPath As String, ByVal strImageName As String) As String
        If IsNothing(file) OrElse String.IsNullOrEmpty(strPath) OrElse String.IsNullOrEmpty(strImageName) Then Return ""
        Dim fullPath As String = strPath & strImageName

        If Not Directory.Exists(Path.GetDirectoryName(fullPath)) Then Return ""

        Try
            Dim fs As IO.FileStream = New IO.FileStream(fullPath, IO.FileMode.OpenOrCreate, IO.FileAccess.Write)
            Dim bw As IO.BinaryWriter = New IO.BinaryWriter(fs)
            bw.Write(file)
            bw.Flush()
            bw.Close()
            fs.Close()
            bw = Nothing
            fs.Dispose()
            Return (strImageName)
        Catch ex As Exception
            Return ""
        End Try
        Return strImageName
    End Function

#End Region

End Class

Public Class ExcelStyle
#Region " GENERATE STYLE SHEETS / ADD STYLE SHEET "
    Public Enum StyleIndex
        [Default] = 0
        [Date] = 1
        [Currency] = 2
        [Percentage] = 3
        [Bold] = 4
        [BoldItalic] = 5
        [BoldWrap] = 6
        [Wrap] = 7
        [Numeric0] = 8
        [Numeric2] = 9
        [Numeric3] = 10
        [Numeric4] = 11
        [GeneralTopAligned] = 12
        [SmallWrapped] = 13
        [BoldAllCenter] = 14
        [SmallWrappedBold] = 15
        [BoldWrapRightAlign] = 16   'General text - BOLD/WRAP/TOP VALIGN, Right HAlign
        [DefaultRightAlign] = 17   'General text - Default, Right HAlign
        [NormalWrapCenterAlign] = 18   'General text - Default, Center HAlign

    End Enum
    Public Shared Function AddBasicStyles(ByVal spreadsheet As DocumentFormat.OpenXml.Packaging.SpreadsheetDocument) As Boolean

        If IsNothing(spreadsheet) Then Return False

        Dim stylesheet As DocumentFormat.OpenXml.Spreadsheet.Stylesheet = spreadsheet.WorkbookPart.WorkbookStylesPart.Stylesheet

        If IsNothing(stylesheet) Then Return False

        ' Numbering formats (x:numFmts)
        stylesheet = GenerateNumberingFormat(spreadsheet)

        ' Fonts (x:fonts)
        stylesheet = GenerateFonts(spreadsheet)

        ' Fills (x:fills)
        stylesheet = GenerateFills(spreadsheet)

        ' Borders (x:borders)
        stylesheet = GenerateBorders(spreadsheet)

        ' Cell style formats (x:CellStyleXfs)
        stylesheet = GenerateCellStyleFormat(spreadsheet)

        ' ============================== Generate Style Index ========================================================
        stylesheet = GenerateCellFormat(spreadsheet)
        ' =============================End - Generate Style Index =====================================================

        ' Cell style (x:cellStyles)
        stylesheet = GenerateCellStyles(spreadsheet)

        stylesheet.Save()

        Return True
    End Function
    Private Shared Function GenerateNumberingFormat(ByVal spreadsheet As DocumentFormat.OpenXml.Packaging.SpreadsheetDocument) As DocumentFormat.OpenXml.Spreadsheet.Stylesheet

        If IsNothing(spreadsheet) Then Exit Function

        Dim stylesheet As DocumentFormat.OpenXml.Spreadsheet.Stylesheet = spreadsheet.WorkbookPart.WorkbookStylesPart.Stylesheet

        If IsNothing(stylesheet) Then Exit Function

        ' Numbering formats (x:numFmts)
        stylesheet.Append(New DocumentFormat.OpenXml.Spreadsheet.NumberingFormats())
        ' Currency
        stylesheet.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.NumberingFormats)().InsertAt(Of DocumentFormat.OpenXml.Spreadsheet.NumberingFormat)( _
           New DocumentFormat.OpenXml.Spreadsheet.NumberingFormat() With { _
              .NumberFormatId = 164, _
              .FormatCode = "#,##0.00" _
           }, 0)
        ' FieldPrecision  - 3
        stylesheet.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.NumberingFormats)().InsertAt(Of DocumentFormat.OpenXml.Spreadsheet.NumberingFormat)( _
           New DocumentFormat.OpenXml.Spreadsheet.NumberingFormat() With { _
              .NumberFormatId = 165, _
              .FormatCode = "#,##0.000" _
           }, 1)
        ' FieldPrecision  - 4
        stylesheet.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.NumberingFormats)().InsertAt(Of DocumentFormat.OpenXml.Spreadsheet.NumberingFormat)( _
           New DocumentFormat.OpenXml.Spreadsheet.NumberingFormat() With { _
              .NumberFormatId = 166, _
              .FormatCode = "#,##0.0000" _
           }, 2)
        Return stylesheet
    End Function
    Private Shared Function GenerateFonts(ByVal spreadsheet As DocumentFormat.OpenXml.Packaging.SpreadsheetDocument) As DocumentFormat.OpenXml.Spreadsheet.Stylesheet
        If IsNothing(spreadsheet) Then Exit Function
        Dim stylesheet As DocumentFormat.OpenXml.Spreadsheet.Stylesheet = spreadsheet.WorkbookPart.WorkbookStylesPart.Stylesheet
        If IsNothing(stylesheet) Then Exit Function

        ' Fonts (x:fonts)
        stylesheet.InsertAt(Of DocumentFormat.OpenXml.Spreadsheet.Fonts)(New DocumentFormat.OpenXml.Spreadsheet.Fonts(), 1)
        stylesheet.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.Fonts)().InsertAt(Of DocumentFormat.OpenXml.Spreadsheet.Font)( _
           New DocumentFormat.OpenXml.Spreadsheet.Font() With { _
              .FontSize = New DocumentFormat.OpenXml.Spreadsheet.FontSize() With { _
                 .Val = 9 _
              }, _
              .FontName = New DocumentFormat.OpenXml.Spreadsheet.FontName() With { _
                 .Val = "Arial" _
              } _
           }, 0)

        stylesheet.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.Fonts)().InsertAt(Of DocumentFormat.OpenXml.Spreadsheet.Font)( _
            New DocumentFormat.OpenXml.Spreadsheet.Font() With { _
                .FontSize = New DocumentFormat.OpenXml.Spreadsheet.FontSize() With { _
                .Val = 9 _
            }, _
                .FontName = New DocumentFormat.OpenXml.Spreadsheet.FontName() With { _
                .Val = "Arial" _
            }, _
                .Bold = New DocumentFormat.OpenXml.Spreadsheet.Bold() With { _
                .Val = True _
            } _
        }, 1)

        stylesheet.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.Fonts)().InsertAt(Of DocumentFormat.OpenXml.Spreadsheet.Font)( _
                New DocumentFormat.OpenXml.Spreadsheet.Font() With { _
                    .FontSize = New DocumentFormat.OpenXml.Spreadsheet.FontSize() With { _
                    .Val = 9 _
                }, _
                    .FontName = New DocumentFormat.OpenXml.Spreadsheet.FontName() With { _
                    .Val = "Arial" _
                }, _
                    .Bold = New DocumentFormat.OpenXml.Spreadsheet.Bold() With { _
                    .Val = True _
                }, _
                   .Italic = New DocumentFormat.OpenXml.Spreadsheet.Italic() With { _
                    .Val = True _
                } _
            }, 2)

        stylesheet.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.Fonts)().InsertAt(Of DocumentFormat.OpenXml.Spreadsheet.Font)( _
                    New DocumentFormat.OpenXml.Spreadsheet.Font() With { _
                        .FontSize = New DocumentFormat.OpenXml.Spreadsheet.FontSize() With { _
                        .Val = 8 _
                    }, _
                        .FontName = New DocumentFormat.OpenXml.Spreadsheet.FontName() With { _
                        .Val = "Arial" _
                    } _
                }, 3)

        stylesheet.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.Fonts)().InsertAt(Of DocumentFormat.OpenXml.Spreadsheet.Font)( _
                    New DocumentFormat.OpenXml.Spreadsheet.Font() With { _
                        .FontSize = New DocumentFormat.OpenXml.Spreadsheet.FontSize() With { _
                        .Val = 8 _
                    }, _
                        .Bold = New DocumentFormat.OpenXml.Spreadsheet.Bold() With { _
                        .Val = True _
                    }, _
                        .FontName = New DocumentFormat.OpenXml.Spreadsheet.FontName() With { _
                        .Val = "Arial" _
                    } _
                }, 4)

        Return stylesheet
    End Function
    Private Shared Function GenerateFills(ByVal spreadsheet As DocumentFormat.OpenXml.Packaging.SpreadsheetDocument) As DocumentFormat.OpenXml.Spreadsheet.Stylesheet
        If IsNothing(spreadsheet) Then Exit Function
        Dim stylesheet As DocumentFormat.OpenXml.Spreadsheet.Stylesheet = spreadsheet.WorkbookPart.WorkbookStylesPart.Stylesheet
        If IsNothing(stylesheet) Then Exit Function

        ' Fills (x:fills)
        stylesheet.Append(New DocumentFormat.OpenXml.Spreadsheet.Fills())
        'stylesheet.InsertAt(Of DocumentFormat.OpenXml.Spreadsheet.Fills)(New DocumentFormat.OpenXml.Spreadsheet.Fills(), 2)
        stylesheet.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.Fills)().InsertAt(Of DocumentFormat.OpenXml.Spreadsheet.Fill)( _
           New DocumentFormat.OpenXml.Spreadsheet.Fill() With { _
              .PatternFill = New DocumentFormat.OpenXml.Spreadsheet.PatternFill() With { _
                 .PatternType = New DocumentFormat.OpenXml.EnumValue(Of DocumentFormat.OpenXml.Spreadsheet.PatternValues)() With { _
                     .Value = DocumentFormat.OpenXml.Spreadsheet.PatternValues.None _
                 } _
              } _
           }, 0)

        stylesheet.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.Fills)().InsertAt(Of DocumentFormat.OpenXml.Spreadsheet.Fill)( _
                  New DocumentFormat.OpenXml.Spreadsheet.Fill() With { _
                     .PatternFill = New DocumentFormat.OpenXml.Spreadsheet.PatternFill() With { _
                        .PatternType = New DocumentFormat.OpenXml.EnumValue(Of DocumentFormat.OpenXml.Spreadsheet.PatternValues)() With { _
                            .Value = DocumentFormat.OpenXml.Spreadsheet.PatternValues.Gray125 _
                        } _
                     } _
                  }, 1)

        Return stylesheet
    End Function
    Private Shared Function GenerateBorders(ByVal spreadsheet As DocumentFormat.OpenXml.Packaging.SpreadsheetDocument) As DocumentFormat.OpenXml.Spreadsheet.Stylesheet
        If IsNothing(spreadsheet) Then Exit Function
        Dim stylesheet As DocumentFormat.OpenXml.Spreadsheet.Stylesheet = spreadsheet.WorkbookPart.WorkbookStylesPart.Stylesheet
        If IsNothing(stylesheet) Then Exit Function

        ' Borders (x:borders)
        stylesheet.Append(New DocumentFormat.OpenXml.Spreadsheet.Borders())
        'stylesheet.InsertAt(Of DocumentFormat.OpenXml.Spreadsheet.Borders)(New DocumentFormat.OpenXml.Spreadsheet.Borders(), 3)
        stylesheet.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.Borders)().InsertAt(Of DocumentFormat.OpenXml.Spreadsheet.Border)( _
           New DocumentFormat.OpenXml.Spreadsheet.Border() With { _
              .LeftBorder = New DocumentFormat.OpenXml.Spreadsheet.LeftBorder(), _
              .RightBorder = New DocumentFormat.OpenXml.Spreadsheet.RightBorder(), _
              .TopBorder = New DocumentFormat.OpenXml.Spreadsheet.TopBorder(), _
              .BottomBorder = New DocumentFormat.OpenXml.Spreadsheet.BottomBorder(), _
              .DiagonalBorder = New DocumentFormat.OpenXml.Spreadsheet.DiagonalBorder() _
           }, 0)
        Return stylesheet
    End Function
    Private Shared Function GenerateCellStyleFormat(ByVal spreadsheet As DocumentFormat.OpenXml.Packaging.SpreadsheetDocument) As DocumentFormat.OpenXml.Spreadsheet.Stylesheet
        If IsNothing(spreadsheet) Then Exit Function
        Dim stylesheet As DocumentFormat.OpenXml.Spreadsheet.Stylesheet = spreadsheet.WorkbookPart.WorkbookStylesPart.Stylesheet
        If IsNothing(stylesheet) Then Exit Function

        ' Cell style formats (x:CellStyleXfs)
        stylesheet.Append(New DocumentFormat.OpenXml.Spreadsheet.CellStyleFormats())
        'stylesheet.InsertAt(Of DocumentFormat.OpenXml.Spreadsheet.CellStyleFormats)(New DocumentFormat.OpenXml.Spreadsheet.CellStyleFormats(), 4)
        stylesheet.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.CellStyleFormats)().InsertAt(Of DocumentFormat.OpenXml.Spreadsheet.CellFormat)( _
           New DocumentFormat.OpenXml.Spreadsheet.CellFormat() With { _
              .FormatId = 0, _
              .NumberFormatId = 0, _
              .FontId = 0, _
              .FillId = 0, _
              .BorderId = 0 _
           }, 0)

        Return stylesheet
    End Function
    Private Shared Function GenerateCellStyles(ByVal spreadsheet As DocumentFormat.OpenXml.Packaging.SpreadsheetDocument) As DocumentFormat.OpenXml.Spreadsheet.Stylesheet
        If IsNothing(spreadsheet) Then Exit Function
        Dim stylesheet As DocumentFormat.OpenXml.Spreadsheet.Stylesheet = spreadsheet.WorkbookPart.WorkbookStylesPart.Stylesheet
        If IsNothing(stylesheet) Then Exit Function

        ' Cell style formats (x:CellStyleXfs)
        stylesheet.Append(New DocumentFormat.OpenXml.Spreadsheet.CellStyles())
        'stylesheet.InsertAt(Of DocumentFormat.OpenXml.Spreadsheet.CellStyleFormats)(New DocumentFormat.OpenXml.Spreadsheet.CellStyleFormats(), 4)
        stylesheet.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.CellStyles)().InsertAt(Of DocumentFormat.OpenXml.Spreadsheet.CellStyle)( _
           New DocumentFormat.OpenXml.Spreadsheet.CellStyle() With { _
                .Name = "Normal", _
                .FormatId = 0, _
                .BuiltinId = 0 _
           }, 0)

        Return stylesheet
    End Function
    Private Shared Function GenerateCellFormat(ByVal spreadsheet As DocumentFormat.OpenXml.Packaging.SpreadsheetDocument) As DocumentFormat.OpenXml.Spreadsheet.Stylesheet
        If IsNothing(spreadsheet) Then Exit Function
        Dim stylesheet As DocumentFormat.OpenXml.Spreadsheet.Stylesheet = spreadsheet.WorkbookPart.WorkbookStylesPart.Stylesheet
        If IsNothing(stylesheet) Then Exit Function

        ' ============================== Generate Style Index ========================================================
        ' Cell formats (x:CellXfs)
        stylesheet.Append(New DocumentFormat.OpenXml.Spreadsheet.CellFormats())
        'stylesheet.InsertAt(Of DocumentFormat.OpenXml.Spreadsheet.CellFormats)(New DocumentFormat.OpenXml.Spreadsheet.CellFormats(), 5)
        '---------------------- 0 - General text ---------------------------------------------------------------------
        stylesheet.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.CellFormats)().InsertAt(Of DocumentFormat.OpenXml.Spreadsheet.CellFormat)( _
           New DocumentFormat.OpenXml.Spreadsheet.CellFormat() With { _
              .ApplyAlignment = True, _
              .FormatId = 0, _
              .NumberFormatId = 0, _
              .FontId = 0, _
              .FillId = 0, _
              .BorderId = 0, _
              .Alignment = New Alignment() With { _
                  .Vertical = DocumentFormat.OpenXml.Spreadsheet.VerticalAlignmentValues.Top _
              } _
           }, 0)

        '1 - Date
        stylesheet.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.CellFormats)().InsertAt(Of DocumentFormat.OpenXml.Spreadsheet.CellFormat)( _
           New DocumentFormat.OpenXml.Spreadsheet.CellFormat() With { _
              .ApplyAlignment = True, _
              .ApplyNumberFormat = True, _
              .FormatId = 0, _
              .NumberFormatId = 15, _
              .FontId = 0, _
              .FillId = 0, _
              .BorderId = 0, _
              .Alignment = New Alignment() With { _
                  .Vertical = DocumentFormat.OpenXml.Spreadsheet.VerticalAlignmentValues.Top, _
                  .Horizontal = DocumentFormat.OpenXml.Spreadsheet.HorizontalAlignmentValues.Left _
              } _
           }, 1)
        ' 2 - Currency
        stylesheet.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.CellFormats)().InsertAt(Of DocumentFormat.OpenXml.Spreadsheet.CellFormat)( _
           New DocumentFormat.OpenXml.Spreadsheet.CellFormat() With { _
              .ApplyNumberFormat = True, _
              .FormatId = 0, _
              .NumberFormatId = 164, _
              .FontId = 0, _
              .FillId = 0, _
              .BorderId = 0 _
           }, 2)
        ' 3 - Percentage
        stylesheet.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.CellFormats)().InsertAt(Of DocumentFormat.OpenXml.Spreadsheet.CellFormat)( _
           New DocumentFormat.OpenXml.Spreadsheet.CellFormat() With { _
              .ApplyNumberFormat = True, _
              .FormatId = 0, _
              .NumberFormatId = 10, _
              .FontId = 0, _
              .FillId = 0, _
              .BorderId = 0 _
           }, 3)

        ' 4 - General text - BOLD
        stylesheet.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.CellFormats)().InsertAt(Of DocumentFormat.OpenXml.Spreadsheet.CellFormat)( _
           New DocumentFormat.OpenXml.Spreadsheet.CellFormat() With { _
              .FormatId = 0, _
              .FontId = 1, _
              .NumberFormatId = 0 _
           }, 4)

        ' 5 - General text - BOLD & ITALIC
        stylesheet.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.CellFormats)().InsertAt(Of DocumentFormat.OpenXml.Spreadsheet.CellFormat)( _
           New DocumentFormat.OpenXml.Spreadsheet.CellFormat() With { _
              .FormatId = 0, _
              .FontId = 2, _
              .NumberFormatId = 0 _
           }, 5)

        ' 6 - General text - BOLD/WRAP/TOP ALIGN
        stylesheet.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.CellFormats)().InsertAt(Of DocumentFormat.OpenXml.Spreadsheet.CellFormat)( _
           New DocumentFormat.OpenXml.Spreadsheet.CellFormat() With { _
              .ApplyAlignment = True, _
              .FormatId = 0, _
              .FontId = 1, _
              .NumberFormatId = 0, _
              .Alignment = New Alignment() With { _
                  .Vertical = DocumentFormat.OpenXml.Spreadsheet.VerticalAlignmentValues.Top, _
                  .Horizontal = DocumentFormat.OpenXml.Spreadsheet.HorizontalAlignmentValues.Left, _
                  .WrapText = True _
              } _
           }, 6)
        ' 7 - General text - WRAP/TOP ALIGN
        stylesheet.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.CellFormats)().InsertAt(Of DocumentFormat.OpenXml.Spreadsheet.CellFormat)( _
           New DocumentFormat.OpenXml.Spreadsheet.CellFormat() With { _
              .ApplyAlignment = True, _
              .FormatId = 0, _
              .FontId = 0, _
              .NumberFormatId = 0, _
              .Alignment = New Alignment() With { _
                  .Vertical = DocumentFormat.OpenXml.Spreadsheet.VerticalAlignmentValues.Top, _
                  .Horizontal = DocumentFormat.OpenXml.Spreadsheet.HorizontalAlignmentValues.Left, _
                  .WrapText = True _
              } _
           }, 7)

        ' 8 - Numeric Precision 0
        stylesheet.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.CellFormats)().InsertAt(Of DocumentFormat.OpenXml.Spreadsheet.CellFormat)( _
           New DocumentFormat.OpenXml.Spreadsheet.CellFormat() With { _
              .ApplyAlignment = True, _
              .ApplyNumberFormat = True, _
              .FormatId = 0, _
              .NumberFormatId = 3, _
              .FontId = 0, _
              .FillId = 0, _
              .BorderId = 0, _
               .Alignment = New Alignment() With { _
                  .Vertical = DocumentFormat.OpenXml.Spreadsheet.VerticalAlignmentValues.Top, _
                  .WrapText = False _
              } _
           }, 8)

        ' 9 - Numeric Precision 2
        stylesheet.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.CellFormats)().InsertAt(Of DocumentFormat.OpenXml.Spreadsheet.CellFormat)( _
           New DocumentFormat.OpenXml.Spreadsheet.CellFormat() With { _
              .ApplyAlignment = True, _
              .ApplyNumberFormat = True, _
              .FormatId = 0, _
              .NumberFormatId = 4, _
              .FontId = 0, _
              .FillId = 0, _
              .BorderId = 0, _
               .Alignment = New Alignment() With { _
                  .Vertical = DocumentFormat.OpenXml.Spreadsheet.VerticalAlignmentValues.Top, _
                  .WrapText = False _
              } _
           }, 9)

        ' 10 - Numeric Precision 3
        stylesheet.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.CellFormats)().InsertAt(Of DocumentFormat.OpenXml.Spreadsheet.CellFormat)( _
           New DocumentFormat.OpenXml.Spreadsheet.CellFormat() With { _
              .ApplyAlignment = True, _
              .ApplyNumberFormat = True, _
              .FormatId = 0, _
              .NumberFormatId = 165, _
              .FontId = 0, _
              .FillId = 0, _
              .BorderId = 0, _
               .Alignment = New Alignment() With { _
                  .Vertical = DocumentFormat.OpenXml.Spreadsheet.VerticalAlignmentValues.Top, _
                  .WrapText = False _
              } _
           }, 10)

        ' 11 - Numeric Precision 4
        stylesheet.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.CellFormats)().InsertAt(Of DocumentFormat.OpenXml.Spreadsheet.CellFormat)( _
           New DocumentFormat.OpenXml.Spreadsheet.CellFormat() With { _
              .ApplyAlignment = True, _
              .ApplyNumberFormat = True, _
              .FormatId = 0, _
              .NumberFormatId = 166, _
              .FontId = 0, _
              .FillId = 0, _
              .BorderId = 0, _
               .Alignment = New Alignment() With { _
                  .Vertical = DocumentFormat.OpenXml.Spreadsheet.VerticalAlignmentValues.Top, _
                  .WrapText = False _
              } _
           }, 11)

        stylesheet.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.CellFormats)().InsertAt(Of DocumentFormat.OpenXml.Spreadsheet.CellFormat)( _
         New DocumentFormat.OpenXml.Spreadsheet.CellFormat() With { _
            .ApplyAlignment = True, _
            .FormatId = 0, _
            .NumberFormatId = 0, _
            .FontId = 0, _
            .FillId = 0, _
            .BorderId = 0, _
            .Alignment = New Alignment() With { _
                .Vertical = DocumentFormat.OpenXml.Spreadsheet.VerticalAlignmentValues.Top, _
                .WrapText = True _
            } _
         }, 12)

        stylesheet.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.CellFormats)().InsertAt(Of DocumentFormat.OpenXml.Spreadsheet.CellFormat)( _
          New DocumentFormat.OpenXml.Spreadsheet.CellFormat() With { _
             .ApplyAlignment = True, _
             .FormatId = 0, _
             .NumberFormatId = 0, _
             .FontId = 3, _
             .FillId = 0, _
             .BorderId = 0, _
             .Alignment = New Alignment() With { _
                 .Vertical = DocumentFormat.OpenXml.Spreadsheet.VerticalAlignmentValues.Top, _
                 .Horizontal = DocumentFormat.OpenXml.Spreadsheet.HorizontalAlignmentValues.Left, _
                 .WrapText = True _
             } _
          }, 13)

        stylesheet.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.CellFormats)().InsertAt(Of DocumentFormat.OpenXml.Spreadsheet.CellFormat)( _
        New DocumentFormat.OpenXml.Spreadsheet.CellFormat() With { _
            .FormatId = 0, _
            .FontId = 1, _
            .NumberFormatId = 0, _
            .Alignment = New Alignment() With { _
                .Vertical = DocumentFormat.OpenXml.Spreadsheet.VerticalAlignmentValues.Center, _
                .Horizontal = DocumentFormat.OpenXml.Spreadsheet.HorizontalAlignmentValues.Center, _
                .WrapText = True _
            } _
        }, 14)

        stylesheet.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.CellFormats)().InsertAt(Of DocumentFormat.OpenXml.Spreadsheet.CellFormat)( _
       New DocumentFormat.OpenXml.Spreadsheet.CellFormat() With { _
          .ApplyAlignment = True, _
          .FormatId = 0, _
          .NumberFormatId = 0, _
          .FontId = 4, _
          .FillId = 0, _
          .BorderId = 0, _
          .Alignment = New Alignment() With { _
              .Vertical = DocumentFormat.OpenXml.Spreadsheet.VerticalAlignmentValues.Top, _
              .Horizontal = DocumentFormat.OpenXml.Spreadsheet.HorizontalAlignmentValues.Left, _
              .WrapText = True _
          } _
       }, 15)

        ' 16 - General text - BOLD/WRAP/TOP VALIGN, Right HAlign
        stylesheet.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.CellFormats)().InsertAt(Of DocumentFormat.OpenXml.Spreadsheet.CellFormat)( _
           New DocumentFormat.OpenXml.Spreadsheet.CellFormat() With { _
              .ApplyAlignment = True, _
              .FormatId = 0, _
              .FontId = 1, _
              .NumberFormatId = 0, _
              .Alignment = New Alignment() With { _
                  .Vertical = DocumentFormat.OpenXml.Spreadsheet.VerticalAlignmentValues.Top, _
                  .Horizontal = DocumentFormat.OpenXml.Spreadsheet.HorizontalAlignmentValues.Right, _
                  .WrapText = True _
              } _
           }, 16)

        ' 17 - General text - Default, Right HAlign
        stylesheet.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.CellFormats)().InsertAt(Of DocumentFormat.OpenXml.Spreadsheet.CellFormat)( _
         New DocumentFormat.OpenXml.Spreadsheet.CellFormat() With { _
            .ApplyAlignment = True, _
            .FormatId = 0, _
            .NumberFormatId = 0, _
            .FontId = 0, _
            .FillId = 0, _
            .BorderId = 0, _
            .Alignment = New Alignment() With { _
                .Vertical = VerticalAlignmentValues.Top, _
                .Horizontal = HorizontalAlignmentValues.Right _
            } _
         }, 17)

        ' 18 - General text - Default, Center HAlign
        stylesheet.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.CellFormats)().InsertAt(Of DocumentFormat.OpenXml.Spreadsheet.CellFormat)( _
         New DocumentFormat.OpenXml.Spreadsheet.CellFormat() With { _
            .ApplyAlignment = True, _
            .FormatId = 0, _
            .NumberFormatId = 0, _
            .FontId = 0, _
            .FillId = 0, _
            .BorderId = 0, _
            .Alignment = New Alignment() With { _
                .Vertical = VerticalAlignmentValues.Top, _
                .Horizontal = HorizontalAlignmentValues.Center, _
                .WrapText = True _
            } _
         }, 18)
        ' =============================End - Generate Style Index =====================================================

        Return stylesheet
    End Function
#End Region

#Region " GENERATE STYLE SHEETS / ADD STYLE SHEET (DYNAMICALLY) "
    Private Shared _FontID As Integer = 0
    Private Shared _FillID As Integer = 0
    Private Shared _BorderID As Integer = 0
    Private Shared _styleIndex As Integer = 0

    Public Shared ReadOnly Property NewStyleIndex As Integer
        Get
            Return _styleIndex
        End Get
    End Property

    Public Shared Function CreateStyle(ByVal spreadsheet As DocumentFormat.OpenXml.Packaging.SpreadsheetDocument, _
                                        Optional ByVal _iNumberFormatID As Integer = 0, _
                                        Optional ByVal strFormatCode As String = "", _
                                        Optional ByVal _FontSize As Integer = 9, _
                                        Optional ByVal _FontName As String = "Arial", _
                                        Optional ByVal _IsBold As Boolean = False, _
                                        Optional ByVal _IsItalic As Boolean = False, _
                                        Optional ByVal UnderLine As UnderlineValues = UnderlineValues.None, _
                                        Optional ByVal _ApplyAlignment As Boolean = True, _
                                        Optional ByVal _ApplyNumberFormat As Boolean = True, _
                                        Optional ByVal _FormatId As Integer = 0, _
                                        Optional ByVal _ForeColor As String = "", _
                                        Optional ByVal _BackColor As String = "", _
                                        Optional ByVal _ApplyFill As Boolean = True, _
                                        Optional ByVal _PatternType As Integer = 0, _
                                        Optional ByVal _IsLeft As Boolean = False, _
                                        Optional ByVal _IsRight As Boolean = False, _
                                        Optional ByVal _IsTop As Boolean = False, _
                                        Optional ByVal _IsBottom As Boolean = False, _
                                        Optional ByVal _IsDiagonal As Boolean = False, _
                                        Optional ByVal _Vertical As Integer = 0, _
                                        Optional ByVal _Horizontal As Integer = 0, _
                                        Optional ByVal _WrapText As Boolean = False) As Boolean

        Dim stylesheet As DocumentFormat.OpenXml.Spreadsheet.Stylesheet = spreadsheet.WorkbookPart.WorkbookStylesPart.Stylesheet
        ' Numbering formats (x:numFmts)
        stylesheet = GenerateNumberingFormatAuto(spreadsheet, _iNumberFormatID, strFormatCode)

        ' Generate Fonts
        stylesheet = GenerateFontsAuto(spreadsheet, _FontSize, _FontName, _IsBold, _IsItalic, Underline)

        ' Generate Fills
        stylesheet = GenerateFillsAuto(spreadsheet, _ForeColor, _BackColor, _PatternType)

        ' Generate Borders
        stylesheet = GenerateBordersAuto(spreadsheet, _IsLeft, _IsRight, _IsTop, _IsBottom, _IsDiagonal)

        '  Generate Cell Style Format
        GenerateCellStyleFormatAuto(spreadsheet)

        ' ============================== Generate Style Index ========================================================
        stylesheet = GenerateCellFormatAuto(spreadsheet, _ApplyAlignment, _ApplyNumberFormat, _ApplyFill, _FormatId, _iNumberFormatID, _FontID, _
                                         _FillID, _BorderID, _Vertical, _Horizontal, _WrapText)
        ' =============================End - Generate Style Index =====================================================

        stylesheet.Save()
    End Function

    Private Shared Function GenerateNumberingFormatAuto(ByVal spreadsheet As DocumentFormat.OpenXml.Packaging.SpreadsheetDocument, _
                                                    ByVal iNumberFormatID As Integer, ByVal strFormatCode As String) As DocumentFormat.OpenXml.Spreadsheet.Stylesheet
        Dim stylesheet As DocumentFormat.OpenXml.Spreadsheet.Stylesheet = spreadsheet.WorkbookPart.WorkbookStylesPart.Stylesheet
        ' Numbering formats (x:numFmts)
        If IsNothing(stylesheet.NumberingFormats) Then stylesheet.Append(New DocumentFormat.OpenXml.Spreadsheet.NumberingFormats())

        Dim numFormat As New DocumentFormat.OpenXml.Spreadsheet.NumberingFormat() With { _
                    .NumberFormatId = iNumberFormatID, _
                    .FormatCode = strFormatCode _
            }
        stylesheet.NumberingFormats.AppendChild(numFormat)

        Return stylesheet
    End Function
    Private Shared Function GenerateFontsAuto(ByVal spreadsheet As DocumentFormat.OpenXml.Packaging.SpreadsheetDocument, _
                                          Optional ByVal _FontSize As Double = 9, _
                                          Optional ByVal _FontName As String = "Arial", _
                                          Optional ByVal _IsBold As Boolean = False, _
                                          Optional ByVal _IsItalic As Boolean = False, _
                                          Optional ByVal _Underline As UnderlineValues = UnderlineValues.None, _
                                          Optional ByVal _FontColor As String = "") As DocumentFormat.OpenXml.Spreadsheet.Stylesheet

        Dim stylesheet As DocumentFormat.OpenXml.Spreadsheet.Stylesheet = spreadsheet.WorkbookPart.WorkbookStylesPart.Stylesheet

        ' Fonts (x:fonts)
        If IsNothing(stylesheet.Fonts) Then stylesheet.Append(New DocumentFormat.OpenXml.Spreadsheet.Fonts())

        Dim font As New DocumentFormat.OpenXml.Spreadsheet.Font() With { _
                    .FontSize = New DocumentFormat.OpenXml.Spreadsheet.FontSize() With { _
                    .Val = _FontSize _
                }, _
                    .FontName = New DocumentFormat.OpenXml.Spreadsheet.FontName() With { _
                    .Val = _FontName _
                }, _
                    .Bold = New DocumentFormat.OpenXml.Spreadsheet.Bold() With { _
                    .Val = _IsBold _
                }, _
                   .Italic = New DocumentFormat.OpenXml.Spreadsheet.Italic() With { _
                    .Val = _IsItalic _
                }, _
                    .Underline = New DocumentFormat.OpenXml.Spreadsheet.Underline() With { _
                    .Val = _Underline _
                }, _
                    .Color = New Color With { _
                        .Rgb = _FontColor _
                } _
            }
        stylesheet.Fonts.AppendChild(font)

        _FontID = Val(stylesheet.Fonts.ChildElements.Count - 1)

        Return stylesheet
    End Function
    Private Shared Function GenerateFillsAuto(ByVal spreadsheet As DocumentFormat.OpenXml.Packaging.SpreadsheetDocument, _
                                              ByVal _ForeColor As String, _
                                              ByVal _BackColor As String, _
                                              Optional ByVal _PatternType As Integer = 0) As DocumentFormat.OpenXml.Spreadsheet.Stylesheet
        Dim stylesheet As DocumentFormat.OpenXml.Spreadsheet.Stylesheet = spreadsheet.WorkbookPart.WorkbookStylesPart.Stylesheet

        ' Fills (x:fills)
        If IsNothing(stylesheet.Fills) Then stylesheet.Append(New DocumentFormat.OpenXml.Spreadsheet.Fills())

        Dim foreColor As New ForegroundColor With { _
                .Rgb = _ForeColor _
            }

        Dim backColor As New BackgroundColor With { _
            .Indexed = 64 _
        }

        Dim pattern As New DocumentFormat.OpenXml.Spreadsheet.PatternFill() With { _
            .PatternType = _PatternType, _
            .ForegroundColor = foreColor, _
            .BackgroundColor = backColor _
           }

        Dim objfill As New DocumentFormat.OpenXml.Spreadsheet.Fill() With { _
              .PatternFill = pattern _
           }

        stylesheet.Fills.Append(objfill)

        _FillID = Val(stylesheet.Fills.ChildElements.Count - 1)

        Return stylesheet
    End Function
    Private Shared Function GenerateBordersAuto(ByVal spreadsheet As DocumentFormat.OpenXml.Packaging.SpreadsheetDocument, _
                                               Optional ByVal _leftStyle As BorderStyleValues = BorderStyleValues.None, _
                                               Optional ByVal _rightStyle As BorderStyleValues = BorderStyleValues.None, _
                                               Optional ByVal _topStyle As BorderStyleValues = BorderStyleValues.None, _
                                               Optional ByVal _bottomStyle As BorderStyleValues = BorderStyleValues.None, _
                                               Optional ByVal _diagonalStyle As BorderStyleValues = BorderStyleValues.None) As DocumentFormat.OpenXml.Spreadsheet.Stylesheet
        Dim stylesheet As DocumentFormat.OpenXml.Spreadsheet.Stylesheet = spreadsheet.WorkbookPart.WorkbookStylesPart.Stylesheet

        ' Borders (x:borders)
        If IsNothing(stylesheet.Borders) Then stylesheet.Append(New DocumentFormat.OpenXml.Spreadsheet.Borders())

        stylesheet.Borders.AppendChild( _
            New DocumentFormat.OpenXml.Spreadsheet.Border() With { _
              .LeftBorder = New DocumentFormat.OpenXml.Spreadsheet.LeftBorder() With {.Style = _leftStyle}, _
              .RightBorder = New DocumentFormat.OpenXml.Spreadsheet.RightBorder() With {.Style = _rightStyle}, _
              .TopBorder = New DocumentFormat.OpenXml.Spreadsheet.TopBorder() With {.Style = _topStyle}, _
              .BottomBorder = New DocumentFormat.OpenXml.Spreadsheet.BottomBorder() With {.Style = _bottomStyle}, _
              .DiagonalBorder = New DocumentFormat.OpenXml.Spreadsheet.DiagonalBorder() With {.Style = _diagonalStyle} _
           } _
       )
        _BorderID = Val(stylesheet.Borders.ChildElements.Count - 1)

        Return stylesheet
    End Function
    Private Shared Function GenerateCellStyleFormatAuto(ByVal spreadsheet As DocumentFormat.OpenXml.Packaging.SpreadsheetDocument, _
                                                    Optional ByVal _FormatId As Integer = 0, _
                                                    Optional ByVal _iNumberFormatID As Integer = 0, _
                                                    Optional ByVal _FontId As Integer = 0, _
                                                    Optional ByVal _FillId As Integer = 0, _
                                                    Optional ByVal _BorderId As Integer = 0) As DocumentFormat.OpenXml.Spreadsheet.Stylesheet

        Dim stylesheet As DocumentFormat.OpenXml.Spreadsheet.Stylesheet = spreadsheet.WorkbookPart.WorkbookStylesPart.Stylesheet

        ' Cell style formats (x:CellStyleXfs)
        If IsNothing(stylesheet.CellStyleFormats) Then stylesheet.Append(New DocumentFormat.OpenXml.Spreadsheet.CellStyleFormats())
        stylesheet.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.CellStyleFormats)().Append( _
           New DocumentFormat.OpenXml.Spreadsheet.CellFormat() With { _
              .FormatId = _FormatId, _
              .NumberFormatId = _iNumberFormatID, _
              .FontId = _FontId, _
              .FillId = _FillId, _
              .BorderId = _BorderId _
           })

        Return stylesheet
    End Function
    Private Shared Function GenerateCellFormatAuto(ByVal spreadsheet As DocumentFormat.OpenXml.Packaging.SpreadsheetDocument, _
                                                    Optional ByVal _ApplyAlignment As Boolean = True, _
                                                     Optional ByVal _ApplyNumberFormat As Boolean = False, _
                                                     Optional ByVal _ApplyFill As Boolean = False, _
                                                     Optional ByVal _FormatId As Integer = 0, _
                                                     Optional ByVal _iNumberFormatID As Integer = 0, _
                                                     Optional ByVal _FontId As Integer = 0, _
                                                     Optional ByVal _FillId As Integer = 0, _
                                                     Optional ByVal _BorderId As Integer = 0, _
                                                     Optional ByVal _Vertical As Integer = 0, _
                                                     Optional ByVal _Horizontal As Integer = 0, _
                                                     Optional ByVal _WrapText As Boolean = False, Optional ByVal iIndent As Integer = 0, Optional ByVal _ApplyBorder As Boolean = True) As DocumentFormat.OpenXml.Spreadsheet.Stylesheet
        Dim stylesheet As DocumentFormat.OpenXml.Spreadsheet.Stylesheet = spreadsheet.WorkbookPart.WorkbookStylesPart.Stylesheet

        ' ============================== Generate Style Index ========================================================
        ' Cell formats (x:CellXfs)
        If IsNothing(stylesheet.CellFormats) Then stylesheet.Append(New DocumentFormat.OpenXml.Spreadsheet.CellFormats())
        'stylesheet.InsertAt(Of DocumentFormat.OpenXml.Spreadsheet.CellFormats)(New DocumentFormat.OpenXml.Spreadsheet.CellFormats(), 5)
        '---------------------- 0 - General text ---------------------------------------------------------------------
        stylesheet.GetFirstChild(Of DocumentFormat.OpenXml.Spreadsheet.CellFormats)().Append( _
            New DocumentFormat.OpenXml.Spreadsheet.CellFormat() With { _
               .ApplyAlignment = _ApplyAlignment, _
               .ApplyFill = _ApplyFill, _
               .ApplyBorder = _ApplyBorder, _
               .ApplyNumberFormat = _ApplyNumberFormat, _
               .FormatId = _FormatId, _
               .NumberFormatId = _iNumberFormatID, _
               .FontId = _FontId, _
               .FillId = _FillId, _
               .BorderId = _BorderId, _
               .Alignment = New Alignment() With { _
                   .Vertical = _Vertical, _
                   .Horizontal = _Horizontal, _
                   .WrapText = _WrapText, _
                   .Indent = iIndent _
               } _
            })

        _styleIndex = Val(stylesheet.CellFormats.ChildElements.Count - 1)

        ' =============================End - Generate Style Index =====================================================

        Return stylesheet
    End Function

    Public Shared Function GenerateFontStyleByStyleID(ByVal spreadsheet As SpreadsheetDocument, ByVal iStyle As Integer, Optional ByVal fontSize As Double = 9, _
                                            Optional ByVal fontName As String = "Arial", Optional ByVal isBold As Boolean = False, Optional ByVal isItalic As Boolean = False, _
                                            Optional ByVal Underline As UnderlineValues = UnderlineValues.None, Optional ByVal FontColor As String = "") As Integer

        Dim stylesheet As DocumentFormat.OpenXml.Spreadsheet.Stylesheet = spreadsheet.WorkbookPart.WorkbookStylesPart.Stylesheet
        Dim ApplyAlignment, ApplyNumberFormat, WrapText, ApplyFill, ApplyBorder As Boolean
        Dim FormatId, iNumberFormatID, BorderID, FillID, Vertical, Horizontal As Integer


        Dim query = (From c In stylesheet.CellFormats.Elements(Of CellFormat)().AsEnumerable _
                     Select c).ToList()

        If query.Count < 1 Then Exit Function

        If Not IsNothing(query.Item(iStyle).ApplyAlignment) Then ApplyAlignment = query.Item(iStyle).ApplyAlignment
        If Not IsNothing(query.Item(iStyle).ApplyNumberFormat) Then ApplyNumberFormat = query.Item(iStyle).ApplyNumberFormat
        If Not IsNothing(query.Item(iStyle).FormatId) Then FormatId = Val(query.Item(iStyle).FormatId.Value)
        If Not IsNothing(query.Item(iStyle).NumberFormatId) Then iNumberFormatID = Val(query.Item(iStyle).NumberFormatId.Value)
        If Not IsNothing(query.Item(iStyle).BorderId) Then BorderID = Val(query.Item(iStyle).BorderId.Value)
        If Not IsNothing(query.Item(iStyle).FillId) Then FillID = Val(query.Item(iStyle).FillId.Value)

        Dim align As New Alignment
        align = query.Item(iStyle).Alignment
        If Not IsNothing(align) Then
            Vertical = Val(align.Vertical.Value)
            If Not IsNothing(align.Horizontal) Then Horizontal = Val(align.Horizontal.Value)
            If Not IsNothing(align.WrapText) Then WrapText = align.WrapText.Value
        End If

        stylesheet = GenerateFontsAuto(spreadsheet, fontSize, fontName, isBold, isItalic, Underline, FontColor)

        ' ============================== Generate Style Index ========================================================
        stylesheet = GenerateCellFormatAuto(spreadsheet, ApplyAlignment, ApplyNumberFormat, ApplyFill, FormatId, iNumberFormatID, _FontID, _
                                         FillID, BorderID, Vertical, Horizontal, WrapText)
        ' =============================End - Generate Style Index =====================================================
        stylesheet.Save()


        Return _styleIndex

    End Function
    Public Shared Function GenerateFillStyleByStyleID(ByVal spreadsheet As SpreadsheetDocument, ByVal iStyle As Integer, _
                                                  ByVal ForeColor As String, _
                                                  ByVal BackColor As String, _
                                                  Optional ByVal ApplyFill As Boolean = True, _
                                                  Optional ByVal Pattern As Integer = 0) As Integer

        Dim stylesheet As DocumentFormat.OpenXml.Spreadsheet.Stylesheet = spreadsheet.WorkbookPart.WorkbookStylesPart.Stylesheet
        Dim ApplyAlignment, ApplyNumberFormat, WrapText As Boolean
        Dim FormatId, iNumberFormatID, FontID, BorderID, Vertical, Horizontal As Integer


        Dim query = (From c In stylesheet.CellFormats.Elements(Of CellFormat)().AsEnumerable _
                     Select c).ToList()

        If query.Count < 1 Then Exit Function

        If Not IsNothing(query.Item(iStyle).ApplyAlignment) Then ApplyAlignment = query.Item(iStyle).ApplyAlignment
        If Not IsNothing(query.Item(iStyle).ApplyNumberFormat) Then ApplyNumberFormat = query.Item(iStyle).ApplyNumberFormat
        If Not IsNothing(query.Item(iStyle).FormatId) Then FormatId = Val(query.Item(iStyle).FormatId.Value)
        If Not IsNothing(query.Item(iStyle).NumberFormatId) Then iNumberFormatID = Val(query.Item(iStyle).NumberFormatId.Value)
        If Not IsNothing(query.Item(iStyle).FontId) Then FontID = Val(query.Item(iStyle).FontId.Value)
        If Not IsNothing(query.Item(iStyle).BorderId) Then BorderID = Val(query.Item(iStyle).BorderId.Value)

        Dim align As New Alignment
        align = query.Item(iStyle).Alignment
        If Not IsNothing(align) Then
            Vertical = Val(align.Vertical.Value)
            If Not IsNothing(align.Horizontal) Then Horizontal = Val(align.Horizontal.Value)
            If Not IsNothing(align.WrapText) Then WrapText = align.WrapText.Value
        End If

        stylesheet = GenerateFillsAuto(spreadsheet, ForeColor, BackColor, Pattern)

        ' ============================== Generate Style Index ========================================================
        stylesheet = GenerateCellFormatAuto(spreadsheet, ApplyAlignment, ApplyNumberFormat, ApplyFill, FormatId, iNumberFormatID, FontID, _
                                         _FillID, BorderID, Vertical, Horizontal, WrapText)
        ' =============================End - Generate Style Index =====================================================
        stylesheet.Save()


        Return _styleIndex
    End Function
    Public Shared Function GenerateIndentStyleByStyleID(ByVal spreadsheet As DocumentFormat.OpenXml.Packaging.SpreadsheetDocument, _
                                                        ByVal iStyle As Integer, _
                                                        Optional ByVal iIndent As Integer = 0) As Integer

        Dim stylesheet As DocumentFormat.OpenXml.Spreadsheet.Stylesheet = spreadsheet.WorkbookPart.WorkbookStylesPart.Stylesheet
        Dim ApplyAlignment, ApplyNumberFormat, WrapText, ApplyFill As Boolean
        Dim FormatId, iNumberFormatID, FontID, BorderID, Vertical, Horizontal, FillID As Integer


        Dim query = (From c In stylesheet.CellFormats.Elements(Of CellFormat)().AsEnumerable _
                     Select c).ToList()

        If query.Count < 1 Then Exit Function

        If Not IsNothing(query.Item(iStyle).ApplyAlignment) Then ApplyAlignment = query.Item(iStyle).ApplyAlignment
        If Not IsNothing(query.Item(iStyle).ApplyNumberFormat) Then ApplyNumberFormat = query.Item(iStyle).ApplyNumberFormat
        If Not IsNothing(query.Item(iStyle).FormatId) Then FormatId = Val(query.Item(iStyle).FormatId.Value)
        If Not IsNothing(query.Item(iStyle).NumberFormatId) Then iNumberFormatID = Val(query.Item(iStyle).NumberFormatId.Value)
        If Not IsNothing(query.Item(iStyle).FontId) Then FontID = Val(query.Item(iStyle).FontId.Value)
        If Not IsNothing(query.Item(iStyle).BorderId) Then BorderID = Val(query.Item(iStyle).BorderId.Value)
        If Not IsNothing(query.Item(iStyle).FillId) Then FillID = Val(query.Item(iStyle).FillId.Value)
        If Not IsNothing(query.Item(iStyle).ApplyFill) Then ApplyFill = Val(query.Item(iStyle).ApplyFill.Value)

        Dim align As New Alignment
        align = query.Item(iStyle).Alignment
        If Not IsNothing(align) Then
            Vertical = Val(align.Vertical.Value)
            If Not IsNothing(align.Horizontal) Then Horizontal = Val(align.Horizontal.Value)
            If Not IsNothing(align.WrapText) Then WrapText = align.WrapText.Value
        End If

        ' ============================== Generate Style Index ========================================================
        stylesheet = GenerateCellFormatAuto(spreadsheet, ApplyAlignment, ApplyNumberFormat, ApplyFill, FormatId, iNumberFormatID, FontID, _
                                         FillID, BorderID, Vertical, Horizontal, WrapText, iIndent)
        ' =============================End - Generate Style Index =====================================================
        stylesheet.Save()


        Return _styleIndex

    End Function
    Public Shared Function GenerateBorderStyleByStyleID(ByVal spreadsheet As DocumentFormat.OpenXml.Packaging.SpreadsheetDocument, ByVal iStyle As Integer, _
                                                Optional ByVal LeftStyle As BorderStyleValues = BorderStyleValues.None, _
                                                Optional ByVal RightStyle As BorderStyleValues = BorderStyleValues.None, _
                                                Optional ByVal TopStyle As BorderStyleValues = BorderStyleValues.None, _
                                                Optional ByVal BottomStyle As BorderStyleValues = BorderStyleValues.None, _
                                                Optional ByVal DiagonalStyle As BorderStyleValues = BorderStyleValues.None) As Integer

        Dim stylesheet As DocumentFormat.OpenXml.Spreadsheet.Stylesheet = spreadsheet.WorkbookPart.WorkbookStylesPart.Stylesheet
        Dim ApplyAlignment, ApplyNumberFormat, WrapText, ApplyFill, ApplyBorder As Boolean
        Dim FormatId, iNumberFormatID, FontID, FillID, Vertical, Horizontal As Integer


        Dim query = (From c In stylesheet.CellFormats.Elements(Of CellFormat)().AsEnumerable _
                     Select c).ToList()

        If query.Count < 1 Then Exit Function

        If Not IsNothing(query.Item(iStyle).ApplyAlignment) Then ApplyAlignment = query.Item(iStyle).ApplyAlignment
        If Not IsNothing(query.Item(iStyle).ApplyNumberFormat) Then ApplyNumberFormat = query.Item(iStyle).ApplyNumberFormat
        If Not IsNothing(query.Item(iStyle).FormatId) Then FormatId = Val(query.Item(iStyle).FormatId.Value)
        If Not IsNothing(query.Item(iStyle).NumberFormatId) Then iNumberFormatID = Val(query.Item(iStyle).NumberFormatId.Value)
        If Not IsNothing(query.Item(iStyle).FontId) Then FontID = Val(query.Item(iStyle).FontId.Value)
        If Not IsNothing(query.Item(iStyle).FillId) Then FillID = Val(query.Item(iStyle).FillId.Value)

        Dim align As New Alignment
        align = query.Item(iStyle).Alignment
        If Not IsNothing(align) Then
            Vertical = Val(align.Vertical.Value)
            If Not IsNothing(align.Horizontal) Then Horizontal = Val(align.Horizontal.Value)
            If Not IsNothing(align.WrapText) Then WrapText = align.WrapText.Value
        End If

        stylesheet = GenerateBordersAuto(spreadsheet, LeftStyle, RightStyle, TopStyle, BottomStyle, DiagonalStyle)

        ' ============================== Generate Style Index ========================================================
        stylesheet = GenerateCellFormatAuto(spreadsheet, ApplyAlignment, ApplyNumberFormat, ApplyFill, FormatId, iNumberFormatID, FontID, _
                                         FillID, _BorderID, Vertical, Horizontal, WrapText)
        ' =============================End - Generate Style Index =====================================================
        stylesheet.Save()


        Return _styleIndex
    End Function
    Public Shared Function GenerateAlignmentStyleByStyleID(ByVal spreadsheet As DocumentFormat.OpenXml.Packaging.SpreadsheetDocument, ByVal iStyle As Integer, _
                                                   Optional ByVal vertical As VerticalAlignmentValues = VerticalAlignmentValues.Top, _
                                                   Optional ByVal horizontal As HorizontalAlignmentValues = HorizontalAlignmentValues.Left, _
                                                   Optional ByVal isWrap As Boolean = False) As Integer

        Dim stylesheet As DocumentFormat.OpenXml.Spreadsheet.Stylesheet = spreadsheet.WorkbookPart.WorkbookStylesPart.Stylesheet
        Dim ApplyAlignment, ApplyNumberFormat, ApplyFill, ApplyBorder As Boolean
        Dim FormatId, iNumberFormatID, FontID, FillID, BorderID As Integer


        Dim query = (From c In stylesheet.CellFormats.Elements(Of CellFormat)().AsEnumerable _
                     Select c).ToList()

        If query.Count < 1 Then Exit Function

        If Not IsNothing(query.Item(iStyle).ApplyAlignment) Then ApplyAlignment = query.Item(iStyle).ApplyAlignment
        If Not IsNothing(query.Item(iStyle).ApplyNumberFormat) Then ApplyNumberFormat = query.Item(iStyle).ApplyNumberFormat
        If Not IsNothing(query.Item(iStyle).FormatId) Then FormatId = Val(query.Item(iStyle).FormatId.Value)
        If Not IsNothing(query.Item(iStyle).NumberFormatId) Then iNumberFormatID = Val(query.Item(iStyle).NumberFormatId.Value)
        If Not IsNothing(query.Item(iStyle).FontId) Then FontID = Val(query.Item(iStyle).FontId.Value)
        If Not IsNothing(query.Item(iStyle).FillId) Then FillID = Val(query.Item(iStyle).FillId.Value)
        If Not IsNothing(query.Item(iStyle).BorderId) Then BorderID = Val(query.Item(iStyle).BorderId.Value)


        ' ============================== Generate Style Index ========================================================
        stylesheet = GenerateCellFormatAuto(spreadsheet, ApplyAlignment, ApplyNumberFormat, ApplyFill, FormatId, iNumberFormatID, FontID, _
                                         FillID, BorderID, vertical, horizontal, isWrap)
        ' =============================End - Generate Style Index =====================================================
        stylesheet.Save()


        Return _styleIndex
    End Function


    Public Shared Function GenerateStyle(ByVal iStyle As Integer, ByVal numberFormats As NumberFormatStyles, ByVal fonts As FontStyles, ByVal fills As FillStyles, _
                                         ByVal borders As BorderStyles, ByVal style As CellFormatStyles) As Integer



    End Function

#End Region
End Class

Public Class NumberFormatStyles
    Private Shared _numberFormatID As UInt32Value
    Private Shared _formatCode As StringValue
    Public Shared Property NumberFormatID As UInt32Value
        Get
            Return _numberFormatID
        End Get
        Set(ByVal value As UInt32Value)
            _numberFormatID = value
        End Set
    End Property

    Public Shared Property FormatCode As StringValue
        Get
            Return _formatCode
        End Get
        Set(ByVal value As StringValue)
            _formatCode = value
        End Set
    End Property

End Class

Public Class FontStyles
    Private Shared _fontSize As DoubleValue
    Private Shared _fontName As StringValue
    Private Shared _bold As BooleanValue
    Private Shared _italic As BooleanValue
    Private Shared _underline As UnderlineValues
    Private Shared _color As Color

    Public Shared Property FontSize As DoubleValue
        Get
            Return _fontSize
        End Get
        Set(ByVal value As DoubleValue)
            _fontSize = value
        End Set
    End Property

    Public Shared Property FontName As StringValue
        Get
            Return _fontName
        End Get
        Set(ByVal value As StringValue)
            _fontName = value
        End Set
    End Property

    Public Shared Property Bold As BooleanValue
        Get
            Return _bold
        End Get
        Set(ByVal value As BooleanValue)
            _bold = value
        End Set
    End Property
    Public Shared Property Italic As BooleanValue
        Get
            Return _italic
        End Get
        Set(ByVal value As BooleanValue)
            _italic = value
        End Set
    End Property

    Public Shared Property Underline As UnderlineValues
        Get
            Return _underline
        End Get
        Set(ByVal value As UnderlineValues)
            _underline = value
        End Set
    End Property

    Public Shared Property Color As Color
        Get
            Return _color
        End Get
        Set(ByVal value As Color)
            _color = value
        End Set
    End Property


End Class

Public Class FillStyles
    Private Shared _patternType As PatternValues
    Private Shared _foreColor As String
    Private Shared _backColor As String

    Public Shared Property PatternType As PatternValues
        Get
            Return _patternType
        End Get
        Set(ByVal value As PatternValues)
            _patternType = value
        End Set
    End Property

    Public Shared Property ForeColor As String
        Get
            Return _foreColor
        End Get
        Set(ByVal value As String)
            _foreColor = value
        End Set
    End Property

    Public Shared Property BackColor As String
        Get
            Return _backColor
        End Get
        Set(ByVal value As String)
            _backColor = value
        End Set
    End Property

End Class

Public Class BorderStyles
    Private Shared _leftBorder As BorderStyleValues
    Private Shared _rightBorder As BorderStyleValues
    Private Shared _topBorder As BorderStyleValues
    Private Shared _bottomBorder As BorderStyleValues

    Public Shared Property LeftBorder As BorderStyleValues
        Get
            Return _leftBorder
        End Get
        Set(ByVal value As BorderStyleValues)
            _leftBorder = value
        End Set
    End Property

    Public Shared Property RightBorder As BorderStyleValues
        Get
            Return _rightBorder
        End Get
        Set(ByVal value As BorderStyleValues)
            _rightBorder = value
        End Set
    End Property

    Public Shared Property TopBorder As BorderStyleValues
        Get
            Return _topBorder
        End Get
        Set(ByVal value As BorderStyleValues)
            _topBorder = value
        End Set
    End Property
    Public Shared Property BottomBorder As BorderStyleValues
        Get
            Return _bottomBorder
        End Get
        Set(ByVal value As BorderStyleValues)
            _bottomBorder = value
        End Set
    End Property


End Class

Public Class CellFormatStyles
    Private Shared _applyAlignment As BooleanValue
    Private Shared _applyFill As BooleanValue
    Private Shared _applyBorder As BooleanValue
    Private Shared _applyNumberFormat As BooleanValue
    Private Shared _formatId As UInt32Value
    Private Shared _numberFormatId As UInt32Value
    Private Shared _fontId As UInt32Value
    Private Shared _fillId As UInt32Value
    Private Shared _borderId As UInt32Value
    Private Shared _vertical As VerticalAlignmentValues
    Private Shared _horizontal As HorizontalAlignmentValues
    Private Shared _wrapText As BooleanValue
    Private Shared _indent As UInt32Value

    Public Shared Property ApplyAlignment As BooleanValue
        Get
            Return _applyAlignment
        End Get
        Set(ByVal value As BooleanValue)
            _applyAlignment = value
        End Set
    End Property

    Public Shared Property ApplyFill As BooleanValue
        Get
            Return _applyFill
        End Get
        Set(ByVal value As BooleanValue)
            _applyFill = value
        End Set
    End Property

    Public Shared Property ApplyBorder As BooleanValue
        Get
            Return _applyBorder
        End Get
        Set(ByVal value As BooleanValue)
            _applyBorder = value
        End Set
    End Property

    Public Shared Property ApplyNumberFormat As BooleanValue
        Get
            Return _applyNumberFormat
        End Get
        Set(ByVal value As BooleanValue)
            _applyNumberFormat = value
        End Set
    End Property

    Public Shared Property FormatId As UInt32Value
        Get
            Return _formatId
        End Get
        Set(ByVal value As UInt32Value)
            _formatId = value
        End Set
    End Property

    Public Shared Property NumberFormatId As UInt32Value
        Get
            Return _numberFormatId
        End Get
        Set(ByVal value As UInt32Value)
            _numberFormatId = value
        End Set
    End Property

    Public Shared Property FontId As UInt32Value
        Get
            Return _fontId
        End Get
        Set(ByVal value As UInt32Value)
            _fontId = value
        End Set
    End Property

    Public Shared Property FillId As UInt32Value
        Get
            Return _fillId
        End Get
        Set(ByVal value As UInt32Value)
            _fillId = value
        End Set
    End Property

    Public Shared Property BorderId As UInt32Value
        Get
            Return _borderId
        End Get
        Set(ByVal value As UInt32Value)
            _borderId = value
        End Set
    End Property

    Public Shared Property Vertical As VerticalAlignmentValues
        Get
            Return _vertical
        End Get
        Set(ByVal value As VerticalAlignmentValues)
            _vertical = value
        End Set
    End Property

    Public Shared Property Horizontal As HorizontalAlignmentValues
        Get
            Return _horizontal
        End Get
        Set(ByVal value As HorizontalAlignmentValues)
            _horizontal = value
        End Set
    End Property

    Public Shared Property WrapText As BooleanValue
        Get
            Return _wrapText
        End Get
        Set(ByVal value As BooleanValue)
            _wrapText = value
        End Set
    End Property

    Public Shared Property Indent As UInt32Value
        Get
            Return _indent
        End Get
        Set(ByVal value As UInt32Value)
            _indent = value
        End Set
    End Property

End Class