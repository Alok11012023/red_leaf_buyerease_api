Imports Microsoft.VisualBasic
Imports DocumentFormat.OpenXml.Spreadsheet

Partial Public Class Inspection_Excel

    Dim iCheckListCount, iProductionStatusCount, iSheetCount, iRefIndex, iDetailCount As Integer
    Private Enum Row_Type
        Header1 = 0
        Header2 = 1
        GroupHeader = 2
        Row = 3
        SizeDescrRow = 4
    End Enum

#Region " Inspection Report "
    Public Sub Generate_InspectionReport(ByVal strInfo As String)

        If Trim(strInfo) = "" Then Exit Sub

        strParamInfo = Trim(strInfo)

        '' ------------------ LOAD DATA ---------------------------------------------------
        LoadDetails_InspectionReport()
        '' --------------------------------------------------------------------------------

        If IsNothing(ds) Then Exit Sub
        If ds.Tables.Count < 3 Then Exit Sub
        '' ------------------ CREATE AND ACTIVATE EXCEL FILE ------------------------------
        CreateExcelFile()
        '' --------------------------------------------------------------------------------

        '' ------------------ CREATE INSPECTION FORM --------------------------------------
        Generate_InspectionForm()
        '' --------------------------------------------------------------------------------

        openXMLCommon.CloseExcelFile()


    End Sub
    Private Sub LoadDetails_InspectionReport()
        ' ------ Load Data ----------------------------------------------------------------------------
        strQuery = "Exec [dbo].[QRInspectionReport_Print] " & _
            " @QRHdrID = '" & Trim(strParamInfo) & "', " & _
            " @CompanyName = '" & Replace(CommonFxn.SystemValues.Item("CompanyName"), "'", "''") & "' "
        ds = CommonFxn.GetData(strQuery)
        ' ---------------------------------------------------------------------------------------------
    End Sub
    Private Sub CreateExcelFile()
        '' ------------------ CREATE AND ACTIVATE EXCEL FILE ------------------------------
        openXMLCommon = New OpenXMLCommon(CommonFxn)
        If Not openXMLCommon.CreateExcelFile(_strFilePath & _strFileName, "") Then Exit Sub
        openXMLCommon.ActivateExcelFile()
        xlsDoc = openXMLCommon.SpreadSheet
        '' --------------------------------------------------------------------------------
    End Sub


#Region " INSPECTION FORM "

    Private Sub Generate_InspectionForm()
        If IsNothing(xlsDoc) Then Exit Sub

        '' ------------------ CREATE SHEET - INSPECTION REPORT ----------------------------
        strSheetName = "Inspection Form"
        openXMLCommon.CreateSheet(xlsDoc, strSheetName, , , "B1:AA32", "B1", , True) : iSheetCount += 1
        'openXMLCommon.SetPrintOptions(xlsDoc, strSheetName, True)
        openXMLCommon.SetPageMargins(xlsDoc, strSheetName, 0.3, 0.3, 0.7, 0.3, 0.3, 0.3)
        openXMLCommon.SetPageSetup(xlsDoc, strSheetName, OrientationValues.Landscape, ExcelHelper.PaperSize.A4, 300, 300, , 50)

        Dim worksheet = openXMLCommon.GetPart(xlsDoc, Global.OpenXMLCommon.XlsPartType.WorkSheet, strSheetName)

        'openXMLCommon.SetSheetView(xlsDoc, strSheetName, SheetViewValues.PageBreakPreview)
        'openXMLCommon.SetPageMargins(xlsDoc, strSheetName)
        'openXMLCommon.SetPageSetup(xlsDoc, strSheetName, OrientationValues.Landscape, ExcelHelper.PaperSize.A4)
        '' --------------------------------------------------------------------------------

        rowIndex = 1 : colIndex = 1

        Generate_InspectionFormHeader()

        Generate_CheckList()
        Generate_ProductionStatus()


        If iProductionStatusCount > iCheckListCount Then
            For intLoop As Integer = 0 To iProductionStatusCount - iCheckListCount
                Generate_CheckListRow(9 + iCheckListCount + intLoop, "", False)
                rowIndex += 1
            Next
        End If

        If iCheckListCount > iProductionStatusCount Then
            For intLoop As Integer = 0 To iCheckListCount - iProductionStatusCount - 2
                Generate_ProductionStatusRow(rowIndex, "", "", "", "", "", "", False)
                rowIndex += 1
            Next
        End If

        Generate_Details()
        Generate_Comment()
        Generate_Footer()
        '' ----------- SET COLUMN VISIBLITY -------------------------------------------------
        ''openXMLCommon.CreateBlankCell(strSheetName, 2, 1, 27, 1, 20)
        openXMLCommon.SetColumnHidden(strSheetName, 5, True)
        openXMLCommon.SetColumnHidden(strSheetName, 6, True)
        openXMLCommon.SetColumnHidden(strSheetName, 9, True)
        openXMLCommon.SetColumnHidden(strSheetName, 11, True)
        openXMLCommon.SetColumnHidden(strSheetName, 13, True)
        openXMLCommon.SetColumnHidden(strSheetName, 15, True)
        openXMLCommon.SetColumnHidden(strSheetName, 17, True)
        openXMLCommon.SetColumnHidden(strSheetName, 21, True)
        openXMLCommon.SetColumnHidden(strSheetName, 25, True)
        '' ----------------------------------------------------------------------------------
        'Dim sheetDimension As SheetDimension
        'sheetDimension = openXMLCommon.GetPart(xlsDoc, Global.OpenXMLCommon.XlsPartType.SheetDimension, "Inspection Form")
        'sheetDimension.Reference = "B1:AA25"
        'Dim ws As Worksheet
        'ws = openXMLCommon.GetPart(xlsDoc, Global.OpenXMLCommon.XlsPartType.WorkSheet, "Inspection Form")

        'Dim svs As SheetViews
        'svs = ws.GetFirstChild(Of SheetViews)()

        'Dim sv As SheetView
        'sv = svs.GetFirstChild(Of SheetView)()

        'Dim sel As Selection
        'sel = sv.GetFirstChild(Of Selection)()
        'sel.SequenceOfReferences.InnerText = "B1:AA25"


    End Sub
    Private Sub Generate_InspectionFormHeader()

        If ds.Tables(0).Rows.Count <> 0 Then
            openXMLCommon.CreateCell(strSheetName, "", colIndex, rowIndex, 3)

            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 14, , True)
            styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center, HorizontalAlignmentValues.Left, True)
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Medium, BorderStyleValues.Thin)
            colIndex += 1

            '' ----------- ROW #1 ---------------------------------------------------------------
            strValue = ds.Tables(0).Rows(0).Item("CompanyName").ToString().ToUpper()
            'If Trim(CommonFxn.Company.Company.Item("Company_CIN")) <> "" Then
            '    strValue = strValue & vbNewLine & "CIN: " & Replace(Trim(CommonFxn.Company.Company.Item("Company_CIN")), "'", "''")
            'End If
            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 10, rowIndex, 20, styleIndex)
            openXMLCommon.CreateCell(strSheetName, strValue, colIndex, rowIndex, 20, , styleIndex)

            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 14, , True)
            styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center, HorizontalAlignmentValues.Center, True)
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Medium, BorderStyleValues.Thin)

            colIndex += 11
            openXMLCommon.CreateCell(strSheetName, "", colIndex, rowIndex, 20, , styleIndex)

            colIndex += 1
            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 6, rowIndex, 20, styleIndex)
            openXMLCommon.CreateCell(strSheetName, "INSPECTION FORM", colIndex, rowIndex, 20, , styleIndex)

            styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center, HorizontalAlignmentValues.Left, True)
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)

            colIndex += 7
            openXMLCommon.CreateCell(strSheetName, "BUYER:", colIndex, rowIndex, 20, , styleIndex)

            colIndex += 1
            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 1, rowIndex, 20, styleIndex)
            openXMLCommon.CreateCell(strSheetName, "CUSTOMER", colIndex, rowIndex, 20, , styleIndex)

            colIndex += 2
            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 14, "Arial", True, , , openXMLCommon.ColorName2RGB("Blue"))
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Medium, BorderStyleValues.Medium, BorderStyleValues.Thin)
            If ds.Tables(1).Rows.Count > 0 Then strValue = ds.Tables(1).Rows(0).Item("Customer")
            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 3, rowIndex, 25, styleIndex)
            openXMLCommon.CreateCell(strSheetName, strValue, colIndex, rowIndex, 25, , styleIndex)

            'openXMLCommon.SetRowHeight(strSheetName, rowIndex, 40)
            rowIndex += 1

            '' ----------------------------------------------------------------------------------

            '' ----------- ROW #2 ---------------------------------------------------------------
            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 14, , True)
            styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center, HorizontalAlignmentValues.Left, True)
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)
            colIndex = 2

            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 11, rowIndex, 20, styleIndex)
            openXMLCommon.CreateCell(strSheetName, ds.Tables(0).Rows(0).Item("CompanyAddress").ToString().ToUpper(), colIndex, rowIndex, 20, , styleIndex)

            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 14, , True)
            styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center, HorizontalAlignmentValues.Left, True)
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)

            colIndex += 12
            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 14, "Arial", True, , , openXMLCommon.ColorName2RGB("Blue"))
            strValue = FrontObject.ComputeDataTable(ds.Tables(2), "ProdCatg")
            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 6, rowIndex, 20, styleIndex)
            openXMLCommon.CreateCell(strSheetName, strValue, colIndex, rowIndex, 20, , styleIndex)

            colIndex += 7
            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 14, "Arial", True, , , openXMLCommon.ColorName2RGB("Black"))
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)

            openXMLCommon.CreateCell(strSheetName, "", colIndex, rowIndex, 20, , styleIndex)

            colIndex += 1
            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 1, rowIndex, 20, styleIndex)
            openXMLCommon.CreateCell(strSheetName, "VENDOR", colIndex, rowIndex, 20, , styleIndex)

            colIndex += 2
            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 14, "Arial", True, , , openXMLCommon.ColorName2RGB("Blue"))
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin)
            If ds.Tables(1).Rows.Count > 0 Then strValue = ds.Tables(1).Rows(0).Item("Vendor")
            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 3, rowIndex, 25, styleIndex)
            openXMLCommon.CreateCell(strSheetName, strValue, colIndex, rowIndex, 25, , styleIndex)

            openXMLCommon.SetRowHeight(strSheetName, rowIndex, 20)
            rowIndex += 1

            '' ----------------------------------------------------------------------------------

            '' ----------- ROW #3 ---------------------------------------------------------------
            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 14, , True)
            styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center, HorizontalAlignmentValues.Left, True)
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)
            colIndex = 2

            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 11, rowIndex, 20, styleIndex)
            openXMLCommon.CreateCell(strSheetName, "PHONE : " & ds.Tables(0).Rows(0).Item("Phone").ToString().ToUpper(), colIndex, rowIndex, 20, , styleIndex)

            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 14, , True)
            styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center, HorizontalAlignmentValues.Left, True)
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)

            colIndex += 12
            : strValue = "Inspection Report No.:"
            If ds.Tables(1).Rows.Count > 0 Then strValue &= " " & FrontObject.removeZeros(ds.Tables(1).Rows(0).Item("QRHdrID"), 3)
            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 6, rowIndex, 20, styleIndex)
            openXMLCommon.CreateCell(strSheetName, strValue, colIndex, rowIndex, 20, , styleIndex)

            colIndex += 7
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)

            openXMLCommon.CreateCell(strSheetName, "BUYER:", colIndex, rowIndex, 20, , styleIndex)

            colIndex += 1
            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 1, rowIndex, 20, styleIndex)
            openXMLCommon.CreateCell(strSheetName, "P.O. #", colIndex, rowIndex, 20, , styleIndex)

            colIndex += 2
            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 14, "Arial", True, , , openXMLCommon.ColorName2RGB("Blue"))
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin)
            strValue = FrontObject.ComputeDataTable(ds.Tables(2), "BuyerPONo")
            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 3, rowIndex, 25, styleIndex)
            openXMLCommon.CreateCell(strSheetName, strValue, colIndex, rowIndex, 25, , styleIndex)

            openXMLCommon.SetRowHeight(strSheetName, rowIndex, 20)
            rowIndex += 1

            '' ----------------------------------------------------------------------------------

            '' ----------- ROW #4 ---------------------------------------------------------------
            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 14, , True)
            styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center, HorizontalAlignmentValues.Left, True)
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)
            colIndex = 2

            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 11, rowIndex, 20, styleIndex)
            openXMLCommon.CreateCell(strSheetName, "FAX : " & ds.Tables(0).Rows(0).Item("Fax").ToString().ToUpper(), colIndex, rowIndex, 20, , styleIndex)


            colIndex += 12
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)
            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 6, rowIndex, 20, styleIndex)
            openXMLCommon.CreateCell(strSheetName, "", colIndex, rowIndex, 20, , styleIndex)

            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 14, , True)
            styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center, HorizontalAlignmentValues.Left, True)

            colIndex += 7
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)

            openXMLCommon.CreateCell(strSheetName, "", colIndex, rowIndex, 20, , styleIndex)

            colIndex += 1
            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 1, rowIndex, 20, styleIndex)
            openXMLCommon.CreateCell(strSheetName, "DEPTT.", colIndex, rowIndex, 20, , styleIndex)

            colIndex += 2
            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 14, "Arial", True, , , openXMLCommon.ColorName2RGB("Blue"))
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin)
            strValue = FrontObject.ComputeDataTable(ds.Tables(2), "Buyer_Dept")
            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 3, rowIndex, 25, styleIndex)
            openXMLCommon.CreateCell(strSheetName, strValue, colIndex, rowIndex, 25, , styleIndex)

            openXMLCommon.SetRowHeight(strSheetName, rowIndex, 20)
            rowIndex += 1

            '' ----------------------------------------------------------------------------------

            '' ----------- ROW #5 ---------------------------------------------------------------
            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 14, , True)
            styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center, HorizontalAlignmentValues.Left, True)
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)
            colIndex = 2

            strValue = ""
            If Trim(CommonFxn.Company.Company.Item("Company_CIN")) <> "" Then
                strValue = "CIN: " & Replace(Trim(CommonFxn.Company.Company.Item("Company_CIN")), "'", "''")
            End If

            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 19, rowIndex, 20, styleIndex)
            openXMLCommon.CreateCell(strSheetName, strValue, colIndex, rowIndex, 20, , styleIndex)


            colIndex += 20
            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 1, rowIndex, 20, styleIndex)
            openXMLCommon.CreateCell(strSheetName, "DEL. DATE", colIndex, rowIndex, 20, , styleIndex)

            colIndex += 2
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin)
            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 3, rowIndex, 25, styleIndex)
            openXMLCommon.CreateCell(strSheetName, CommonFxn.DateCheck.DateToString(ds.Tables(2).Rows(0).Item("POETD")), colIndex, rowIndex, 25, , styleIndex)

            openXMLCommon.SetRowHeight(strSheetName, rowIndex, 20)
            rowIndex += 1

            '' ----------------------------------------------------------------------------------

            '' ----------- ROW #6 ---------------------------------------------------------------
            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 14, , True)
            styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center, HorizontalAlignmentValues.Left, True)
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)
            colIndex = 2

            openXMLCommon.CreateCell(strSheetName, "DATE :- ", colIndex, rowIndex, 20, , styleIndex)

            colIndex += 1
            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Date, 14, "Arial", True, , , openXMLCommon.ColorName2RGB("Blue"))
            styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center, HorizontalAlignmentValues.Left, True)
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)

            If ds.Tables(1).Rows.Count > 0 Then strValue = Convert.ToDateTime(CommonFxn.DateCheck.DateToString(ds.Tables(1).Rows(0).Item("InspectionDt"), intDtFormat, True, True, "-")).ToOADate.ToString
            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 1, rowIndex, 20, styleIndex)
            openXMLCommon.CreateCell(strSheetName, strValue, colIndex, rowIndex, 20, "D", styleIndex)

            colIndex += 2
            openXMLCommon.CreateCell(strSheetName, "", colIndex, rowIndex, 20, , styleIndex)
            colIndex += 1
            openXMLCommon.CreateCell(strSheetName, "", colIndex, rowIndex, 20, , styleIndex)
            colIndex += 1
            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 14)
            openXMLCommon.CreateCell(strSheetName, "FIT", colIndex, rowIndex, 20, , styleIndex)

            colIndex += 1
            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 3, rowIndex, 20, styleIndex)
            openXMLCommon.CreateCell(strSheetName, "SIZE SET", colIndex, rowIndex, 20, , styleIndex)

            colIndex += 4
            openXMLCommon.CreateCell(strSheetName, "PILOT", colIndex, rowIndex, 20, , styleIndex)

            colIndex += 1
            openXMLCommon.CreateCell(strSheetName, "", colIndex, rowIndex, 20, , styleIndex)

            colIndex += 1
            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.BoldAllCenter, 14, "Arial", True)
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)
            If ds.Tables(1).Rows.Count > 0 Then strValue = ds.Tables(1).Rows(0).Item("Activity").ToString().ToUpper()
            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 6, rowIndex, 20, styleIndex)
            openXMLCommon.CreateCell(strSheetName, strValue, colIndex, rowIndex, 20, , styleIndex)

            colIndex += 7
            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 14, "Arial", True)
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)
            openXMLCommon.CreateCell(strSheetName, "", colIndex, rowIndex, 20, , styleIndex)

            colIndex += 1
            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 1, rowIndex, 20, styleIndex)
            openXMLCommon.CreateCell(strSheetName, "MODE", colIndex, rowIndex, 20, , styleIndex)

            colIndex += 2
            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 14, "Arial", True, , , openXMLCommon.ColorName2RGB("Blue"))
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin)
            If ds.Tables(2).Rows.Count > 0 Then strValue = ds.Tables(2).Rows(0).Item("ShipVia")
            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 3, rowIndex, 25, styleIndex)
            openXMLCommon.CreateCell(strSheetName, strValue, colIndex, rowIndex, 25, , styleIndex)

            openXMLCommon.SetRowHeight(strSheetName, rowIndex, 20)
            rowIndex += 1

            '' ----------------------------------------------------------------------------------

            '' ----------- ROW #7 ---------------------------------------------------------------
            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 14, , True)
            styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center, HorizontalAlignmentValues.Left, True)
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)
            colIndex = 2

            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 19, rowIndex, 20, styleIndex)
            openXMLCommon.CreateCell(strSheetName, "", colIndex, rowIndex, 20, , styleIndex)


            colIndex += 20
            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 1, rowIndex, 20, styleIndex)
            openXMLCommon.CreateCell(strSheetName, "INVOICE NO.", colIndex, rowIndex, 20, , styleIndex)

            colIndex += 2
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin)
            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 3, rowIndex, 25, styleIndex)
            openXMLCommon.CreateCell(strSheetName, "", colIndex, rowIndex, 25, , styleIndex)

            openXMLCommon.SetRowHeight(strSheetName, rowIndex, 20)
            rowIndex += 1

            '' ----------------------------------------------------------------------------------

            '' ==================================================================================


        End If

    End Sub

    Private Sub Generate_CheckListRow(ByVal iRowIndex As Integer, ByVal strDescr As String, ByVal isOffSet As Boolean)

        rowIndex = iRowIndex



        styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center, HorizontalAlignmentValues.Left, True)
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)

        If Not isOffSet Then
            colIndex = 2
            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 4, rowIndex, 20, styleIndex)
            openXMLCommon.CreateCell(strSheetName, strDescr, colIndex, rowIndex, 20, , styleIndex)

            colIndex += 5
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)
            openXMLCommon.CreateCell(strSheetName, "", colIndex, rowIndex, 20, , styleIndex)

            colIndex += 1
            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 6, rowIndex, 20, styleIndex)
            openXMLCommon.CreateCell(strSheetName, "", colIndex, rowIndex, 20, , styleIndex)

            colIndex += 7
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin)
            openXMLCommon.CreateCell(strSheetName, "", colIndex, rowIndex, 20, , styleIndex)

            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin)
            colIndex += 1
            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 1, rowIndex, 20, styleIndex)
            openXMLCommon.CreateCell(strSheetName, "", colIndex, rowIndex, 20, , styleIndex)
        Else
            colIndex = 8
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)
            openXMLCommon.CreateCell(strSheetName, strDescr, colIndex, rowIndex, 20, , styleIndex)
        End If


    End Sub
    Private Sub Generate_CheckList()
        colIndex = 2
        styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center, HorizontalAlignmentValues.Center, True)
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Medium, BorderStyleValues.Medium, BorderStyleValues.Medium)

        '' ------------------------- HEADER ------------------------------------------------
        openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 15, rowIndex, 20, styleIndex)
        openXMLCommon.CreateCell(strSheetName, "CHECK LIST", colIndex, rowIndex, 20, , styleIndex)
        openXMLCommon.SetRowHeight(strSheetName, rowIndex, 20)

        rowIndex += 1 : colIndex = 2

        Dim iRowCount, iRecOffset, iRow As Integer
        Dim hasData As Boolean
        iRowCount = 5 : iRecOffset = iRowCount

        If ds.Tables.Count < 6 OrElse ds.Tables(5).Rows.Count < 1 Then
            iCheckListCount = iRecOffset
            For intLoop As Integer = 0 To iRecOffset - 1
                Generate_CheckListRow(rowIndex, "", False)
                rowIndex += 1
            Next
            Exit Sub
        End If


        If ds.Tables(5).Rows.Count > (iRowCount * 2) Then
            iRecOffset = ds.Tables(5).Rows.Count / 2
            If iRecOffset * 2 < ds.Tables(5).Rows.Count Then iRecOffset += 1
        End If

        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 14, "Arial")

        iRow = 0
        While iRow < iRecOffset
            hasData = False
            If ds.Tables(5).Rows.Count > iRow Then
                Generate_CheckListRow(rowIndex, ds.Tables(5).Rows(iRow).Item("DefectDescription").ToString().Trim(), False)
                hasData = True
            End If
            If ds.Tables(5).Rows.Count > iRow + iRecOffset Then
                Generate_CheckListRow(rowIndex, ds.Tables(5).Rows(iRow + iRecOffset).Item("DefectDescription").ToString().Trim(), True)
                hasData = True
            End If

            If Not hasData Then
                Generate_CheckListRow(rowIndex, "", False)
            End If

            iRow += 1
            rowIndex += 1

        End While

        iCheckListCount = iRecOffset

        '' ---------------------------------------------------------------------------------

    End Sub

    Private Sub Generate_ProductionStatusRow(ByVal iRowIndex As Integer, ByVal strColor As String, ByVal strQty As String, ByVal strCutQty As String, _
                                             ByVal strOffMC As String, ByVal strPack As String, ByVal strRemarks As String, ByVal isHeader As Boolean)
        Dim fieldType As String = "C"
        colIndex = 18 : rowIndex = iRowIndex
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)
        openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 1, rowIndex, 20, styleIndex)
        openXMLCommon.CreateCell(strSheetName, strColor, colIndex, rowIndex, 20, , styleIndex)

        colIndex += 2
        If Not isHeader AndAlso Double.TryParse(strQty, New Double) Then
            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Numeric0, 14, "Arial", True, , , openXMLCommon.ColorName2RGB("Blue"))
            fieldType = "N"
        End If
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)
        openXMLCommon.CreateCell(strSheetName, strQty, colIndex, rowIndex, 20, fieldType, styleIndex)

        If Not isHeader Then
            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 14, "Arial", True, , , openXMLCommon.ColorName2RGB("Blue"))
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)
        End If

        colIndex += 1
        openXMLCommon.CreateCell(strSheetName, "", colIndex, rowIndex, 20, , styleIndex)

        colIndex += 1
        openXMLCommon.CreateCell(strSheetName, strCutQty, colIndex, rowIndex, 20, , styleIndex)

        colIndex += 1
        openXMLCommon.CreateCell(strSheetName, strOffMC, colIndex, rowIndex, 20, , styleIndex)

        colIndex += 1
        openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 1, rowIndex, 20, styleIndex)
        openXMLCommon.CreateCell(strSheetName, strPack, colIndex, rowIndex, 20, , styleIndex)

        colIndex += 2
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin)
        openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 1, rowIndex, 20, styleIndex)
        openXMLCommon.CreateCell(strSheetName, strRemarks, colIndex, rowIndex, 20, , styleIndex)

    End Sub
    Private Sub Generate_ProductionStatus()
        colIndex = 18 : rowIndex = 8

        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 14, "Arial", True)
        styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center, HorizontalAlignmentValues.Center, True)
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Medium, BorderStyleValues.Medium, BorderStyleValues.Medium)

        '' ------------------------- HEADER ------------------------------------------------
        openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 9, rowIndex, 20, styleIndex)
        openXMLCommon.CreateCell(strSheetName, "PRODUCTION STATUS", colIndex, rowIndex, 20, , styleIndex)
        openXMLCommon.SetRowHeight(strSheetName, rowIndex, 20)

        rowIndex += 1
        Generate_ProductionStatusRow(rowIndex, "COLOR", "O. QTY.", "CUT QTY.", "OFF M/C", "PACK", "REMARKS", True)
        '' ---------------------------------------------------------------------------------

        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 14, "Arial", True, , , openXMLCommon.ColorName2RGB("Blue"))

        Dim iLoop, iRow, iStartRow As Integer
        Dim dtData As DataTable
        Dim sItemRefPrint As String
        Dim dOrdQty, dTOrdQty As Double
        rowIndex += 1

        If ds.Tables(2).Rows.Count < 1 Then
            iProductionStatusCount = iCheckListCount
            For intloop As Integer = 0 To iProductionStatusCount - 1
                Generate_ProductionStatusRow(rowIndex, "", "", "", "", "", "", False)
                rowIndex += 1
            Next
        End If

        dtData = ds.Tables(2).DefaultView.ToTable(True, "ItemRefPrint", "BuyerPONo", "ColorDescr", "OrderQty")


        iLoop = 0 : iRow = 0 : dTOrdQty = 0 : dOrdQty = 0
        While iLoop < dtData.Rows.Count
            sItemRefPrint = Trim(dtData.Rows(iLoop).Item("ItemRefPrint"))
            dTOrdQty = 0 : dOrdQty = 0
            Do While iLoop < dtData.Rows.Count
                If Trim(dtData.Rows(iLoop).Item("ItemRefPrint")) <> sItemRefPrint Then Exit Do
                colIndex = 18

                dOrdQty = Val(dtData.Rows(iLoop).Item("OrderQty"))
                dTOrdQty += dOrdQty

                Generate_ProductionStatusRow(rowIndex, Trim(dtData.Rows(iLoop).Item("ColorDescr")), dOrdQty, "", "", "", "STYLE " & sItemRefPrint, False)
                rowIndex += 1

                iRow += 1

                iLoop += 1
            Loop
            If dOrdQty < dTOrdQty Then
                Generate_ProductionStatusRow(rowIndex, "", dTOrdQty, "", "", "", "", False)
                rowIndex += 1
                iRow += 1
            End If
        End While
        iProductionStatusCount = iRow



    End Sub

    Private Sub Generate_DetailsRow(ByVal iRowIndex As Integer, ByVal strStyleNo As String, ByVal strDescription As String, ByVal strFabricMaterial As String, _
                                    ByVal strOrderQty As String, ByVal strOfferedQty As String, _
                                    ByVal strInsepctedQty As String, ByVal strDefectsAllowedMajor As String, ByVal strDefectsAllowedMinor As String, _
                                    ByVal strDefectsFoundMajor As String, ByVal strDefectsFoundMinor As String, _
                                    ByVal strSealer As String, ByVal strLabtest As String, ByVal strWashTest As String, ByVal strTotal As String, _
                                    ByVal strCartons As String, ByVal strCartonsVerified As String, _
                                     ByVal defectVal1 As String, ByVal defectVal2 As String, ByVal drMearurementChart As DataRow, _
                                    ByVal rowType As Row_Type, Optional ByVal rowHeight As Integer = 40)

        Dim fieldType, hLinkUri, strWSName, strToolTip As String

        fieldType = "C" : hLinkUri = "" : strWSName = ""


        rowIndex = iRowIndex
        colIndex = 2
        styleIndex = ExcelStyle.StyleIndex.BoldAllCenter

        Select Case rowType
            Case Row_Type.Header1
                styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Medium, BorderStyleValues.Medium, BorderStyleValues.Medium)
            Case Row_Type.Header2
                styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)
            Case Else
                styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 14, "Arial", True, , , openXMLCommon.ColorName2RGB("Blue"))
                styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)
        End Select


        If rowType = Row_Type.GroupHeader Then
            'styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 14, "Arial", True, , , openXMLCommon.ColorName2RGB("Blue"))
            'styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)

            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 5, rowIndex, 20, styleIndex)
            openXMLCommon.CreateCell(strSheetName, strStyleNo, colIndex, rowIndex, 20, , styleIndex)
            colIndex += 6
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)
            openXMLCommon.CreateBlankCell(strSheetName, colIndex, rowIndex, colIndex + 18, rowIndex, , styleIndex)
            colIndex += 19
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin)
            openXMLCommon.CreateBlankCell(strSheetName, colIndex, rowIndex, colIndex, rowIndex, , styleIndex)

            openXMLCommon.SetRowHeight(strSheetName, rowIndex, rowHeight)
            Exit Sub
        ElseIf rowType = Row_Type.SizeDescrRow Then

            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 10, rowIndex, 20, styleIndex)
            openXMLCommon.CreateCell(strSheetName, strStyleNo, colIndex, rowIndex, 20, , styleIndex)
            colIndex += 11
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)
            openXMLCommon.CreateBlankCell(strSheetName, colIndex, rowIndex, colIndex + 13, rowIndex, , styleIndex)
            colIndex += 14
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin)
            openXMLCommon.CreateBlankCell(strSheetName, colIndex, rowIndex, colIndex, rowIndex, , styleIndex)
            openXMLCommon.SetRowHeight(strSheetName, rowIndex, rowHeight)
            Exit Sub

        End If

        If rowType = Row_Type.Row AndAlso Trim(strStyleNo) <> "" Then
            strWSName = "Measurement " & openXMLCommon.GetColumnNameFromIndex(iRefIndex)
            hLinkUri = "'" & strWSName & "'" & "!A1" : strToolTip = "Open Measurement Chart"
            Generate_MeasurementSheet(strWSName, drMearurementChart)
        End If

        openXMLCommon.CreateCell(strSheetName, strStyleNo, colIndex, rowIndex, 20, , styleIndex, hLinkUri, , , , , strToolTip)

        If Not rowType = Row_Type.Header1 Then
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)
        End If

        If rowType = Row_Type.Row AndAlso Trim(strDescription) <> "" Then
            strWSName = "Defect List " & openXMLCommon.GetColumnNameFromIndex(iRefIndex)
            hLinkUri = "'" & strWSName & "'" & "!A1" : strToolTip = "Open Defect List"
            Generate_DefectListSheet(strWSName, defectVal1, defectVal2)
            iRefIndex += 1
            iSheetCount += 2
        End If

        colIndex += 1
        openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 1, rowIndex, 20, styleIndex)
        openXMLCommon.CreateCell(strSheetName, strDescription, colIndex, rowIndex, 20, , IIf(rowType = Row_Type.Row, openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, , , True), styleIndex), hLinkUri, , , , , strToolTip)

        colIndex += 2
        openXMLCommon.CreateCell(strSheetName, "", colIndex, rowIndex, 20, , styleIndex)

        colIndex += 1
        openXMLCommon.CreateCell(strSheetName, "", colIndex, rowIndex, 20, , styleIndex)

        colIndex += 1
        openXMLCommon.CreateCell(strSheetName, strFabricMaterial, colIndex, rowIndex, 20, , styleIndex)


        If rowType = Row_Type.Row Or rowType = Row_Type.GroupHeader Then
            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Numeric0, 14, "Arial", True, , , openXMLCommon.ColorName2RGB("Blue"))
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)
            fieldType = "N"
        End If
        colIndex += 1
        openXMLCommon.CreateCell(strSheetName, strOrderQty, colIndex, rowIndex, 20, fieldType, styleIndex)

        colIndex += 1
        openXMLCommon.CreateCell(strSheetName, "", colIndex, rowIndex, 20, , styleIndex)

        colIndex += 1
        If rowType = Row_Type.Header1 Then
            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 1, rowIndex, 20, styleIndex)
            openXMLCommon.CreateCell(strSheetName, strOfferedQty, colIndex, rowIndex, 20, fieldType, styleIndex)
        Else
            openXMLCommon.CreateCell(strSheetName, strOfferedQty, colIndex, rowIndex, 20, fieldType, styleIndex)
            openXMLCommon.CreateCell(strSheetName, "", colIndex + 1, rowIndex, 20, , styleIndex)
        End If

        colIndex += 2
        openXMLCommon.CreateCell(strSheetName, strInsepctedQty, colIndex, rowIndex, 20, fieldType, styleIndex)

        colIndex += 1
        openXMLCommon.CreateCell(strSheetName, "", colIndex, rowIndex, 20, , styleIndex)

        colIndex += 1
        If rowType = Row_Type.Header1 Then
            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 2, rowIndex, 20, styleIndex)
            openXMLCommon.CreateCell(strSheetName, strDefectsAllowedMajor, colIndex, rowIndex, 20, fieldType, styleIndex)
        Else
            openXMLCommon.CreateCell(strSheetName, strDefectsAllowedMajor, colIndex, rowIndex, 20, fieldType, styleIndex)
            openXMLCommon.CreateCell(strSheetName, "", colIndex + 1, rowIndex, 20, , styleIndex)
            openXMLCommon.CreateCell(strSheetName, strDefectsAllowedMinor, colIndex + 2, rowIndex, 20, fieldType, styleIndex)
        End If

        colIndex += 3
        openXMLCommon.CreateCell(strSheetName, "", colIndex, rowIndex, 20, , styleIndex)

        colIndex += 1
        If rowType = Row_Type.Header1 Then
            openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 1, rowIndex, 20, styleIndex)
            openXMLCommon.CreateCell(strSheetName, strDefectsFoundMajor, colIndex, rowIndex, 20, fieldType, styleIndex)
        Else
            openXMLCommon.CreateCell(strSheetName, strDefectsFoundMajor, colIndex, rowIndex, 20, fieldType, styleIndex)
            openXMLCommon.CreateCell(strSheetName, strDefectsFoundMinor, colIndex + 1, rowIndex, 20, fieldType, styleIndex)
        End If

        colIndex += 2
        openXMLCommon.CreateCell(strSheetName, strSealer, colIndex, rowIndex, 20, , styleIndex)

        colIndex += 1
        openXMLCommon.CreateCell(strSheetName, "", colIndex, rowIndex, 20, , styleIndex)

        colIndex += 1
        openXMLCommon.CreateCell(strSheetName, strLabtest, colIndex, rowIndex, 20, , styleIndex)

        colIndex += 1
        openXMLCommon.CreateCell(strSheetName, strWashTest, colIndex, rowIndex, 20, , styleIndex)

        colIndex += 1
        openXMLCommon.CreateCell(strSheetName, strTotal, colIndex, rowIndex, 20, fieldType, styleIndex)

        colIndex += 1
        openXMLCommon.CreateCell(strSheetName, "", colIndex, rowIndex, 20, , styleIndex)

        colIndex += 1
        openXMLCommon.CreateCell(strSheetName, strCartons, colIndex, rowIndex, 20, fieldType, styleIndex)

        colIndex += 1
        If Not rowType = Row_Type.Header1 Then
            styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, , , True)
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin)
        End If
        openXMLCommon.CreateCell(strSheetName, strCartonsVerified, colIndex, rowIndex, 20, fieldType, styleIndex)

        openXMLCommon.SetRowHeight(strSheetName, rowIndex, rowHeight)

    End Sub
    Private Sub Generate_Details()

        ' ---------------------------- HEADER - ROW #1 ----------------------
        Generate_DetailsRow(rowIndex, "STYLE NO -", "DESCRIPTION", "FABRIC/ MATERIAL", "ORDER", "OFFERED", "INSPECTED", "DEFECTS ALLOWED AS PER AQL", "", "DEFECTS FOUND", _
        "", "SEALER", "LAB TEST", "WASH TEST", "TOTAL", "CARTONS", "CARTONS NO VERIFIED", "", "", Nothing, Row_Type.Header1, 50)
        ' -------------------------------------------------------------------

        ' ---------------------------- HEADER - ROW #2 ----------------------
        rowIndex += 1
        Generate_DetailsRow(rowIndex, "ARTICLE NO.", "", "", "QTY.", "QTY.", "QTY.", "MAJOR", "MINOR", "MAJOR", _
              "MINOR", "YES/NO", "PASS / FAIL", "PASS / FAIL", "CARTONS", "INSPECTED", "FOR QTY. / RATIO ETC.", "", "", Nothing, Row_Type.Header2)
        ' -------------------------------------------------------------------

        Dim iRowCount, iRow, iLoop, iNoOfPOs As Integer
        Dim strLastPONo, strValue As String
        Dim dr2() As DataRow

        iRowCount = 5 : iRefIndex = 1

        If ds.Tables(2).Rows.Count < 1 Then
            For iRow = 0 To iRowCount - 1
                Generate_DetailsRow(rowIndex, "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", Nothing, Row_Type.Row)
                rowIndex += 1
            Next
            Exit Sub
        End If

        '' ------ Initialize Data -----------------------------------------------------------
        iNoOfPOs = ds.Tables(2).DefaultView.ToTable(True, "BuyerPONo").Rows.Count
        dr2 = ds.Tables(2).Select("1=1", "POID, pRowID")
        rowIndex += 1
        '' ----------------------------------------------------------------------------------
        iLoop = 0 : iRow = 0
        While iLoop < dr2.Length
            strLastPONo = Trim(dr2(iLoop).Item("BuyerPONo"))

            '' ------ Print PO No. --------------------------------------------------------------
            If iNoOfPOs > 1 Then
                Generate_DetailsRow(rowIndex, Trim(dr2(iLoop).Item("BuyerPONo")), "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", Nothing, Row_Type.GroupHeader)
                'PopulateCell("'" & Trim(dr2(iLoop).Item("BuyerPONo")), iStartRow + iRow, 2, iStartRow + iRow, 7, True, False, 14, 1, 1)
                rowIndex += 1
                iRow += 1
            End If
            '' ----------------------------------------------------------------------------------

            Do While iLoop < dr2.Length
                If Trim(dr2(iLoop).Item("BuyerPONo")) <> strLastPONo Then Exit Do

                '' ------ Print Item Details --------------------------------------------------------
                strValue = Trim(dr2(iLoop).Item("MainDescr")) & " (" & Trim(dr2(iLoop).Item("ItemRefPrint")) & ")"
                If iNoOfPOs > 1 Then strValue = strLastPONo & ": " + strValue

                Generate_DetailsRow(rowIndex, Trim(dr2(iLoop).Item("ItemRefPrint")), Trim(dr2(iLoop).Item("MainDescr")), Trim(dr2(iLoop).Item("MaterialName")), _
                                    IIf(Val(dr2(iLoop).Item("OrderQty")) > 0, Val(dr2(iLoop).Item("OrderQty")), ""), _
                                    IIf(Val(dr2(iLoop).Item("AvailableQty")) > 0, Val(dr2(iLoop).Item("AvailableQty")), ""), _
                                    IIf(Val(dr2(iLoop).Item("InspectedQty")) > 0, Val(dr2(iLoop).Item("InspectedQty")), ""), _
                                    IIf(Val(dr2(iLoop).Item("MajorDefectsAllowed")) > 0, Val(dr2(iLoop).Item("MajorDefectsAllowed")), ""), _
                                    IIf(Val(dr2(iLoop).Item("MinorDefectsAllowed")) > 0, Val(dr2(iLoop).Item("MinorDefectsAllowed")), ""), _
                                    IIf(Val(dr2(iLoop).Item("MajorDefect")) > 0, Val(dr2(iLoop).Item("MajorDefect")), ""), _
                                    IIf(Val(dr2(iLoop).Item("MinorDefect")) > 0, Val(dr2(iLoop).Item("MinorDefect")), ""), _
                                    "", "", "", _
                                    IIf(Val(dr2(iLoop).Item("CartonsPacked")) > 0, Val(dr2(iLoop).Item("CartonsPacked")), ""), _
                                    IIf(Val(dr2(iLoop).Item("CartonsInspected")) > 0, Val(dr2(iLoop).Item("CartonsInspected")), ""), _
                                    "", Trim(dr2(iLoop).Item("pRowID")), strValue, dr2(iLoop), Row_Type.Row, 50)

                '' ---------------------------------------------------------- ------------------------
                ' ------ Size Break-up ------------------------------------------------------------------------
                strValue = ""
                strValue = Format_InspectionReport_ItemSizeString(Trim(dr2(iLoop).Item("pRowID")))

                If Trim(strValue) <> "" Then
                    rowIndex += 1
                    Generate_DetailsRow(rowIndex, Trim(strValue), Trim(dr2(iLoop).Item("MainDescr")), Trim(dr2(iLoop).Item("MaterialName")), Val(dr2(iLoop).Item("OrderQty")), Val(dr2(iLoop).Item("AvailableQty")), _
                                                       Val(dr2(iLoop).Item("InspectedQty")), Val(dr2(iLoop).Item("MajorDefectsAllowed")), Val(dr2(iLoop).Item("MinorDefectsAllowed")), _
                                                      Val(dr2(iLoop).Item("MajorDefect")), Val(dr2(iLoop).Item("MinorDefect")), "", "", "", "", Val(dr2(iLoop).Item("CartonsPacked")), _
                                                      Val(dr2(iLoop).Item("CartonsInspected")), "", "", Nothing, Row_Type.SizeDescrRow)
                End If


                '' ---------------------------------------------------------- ------------------------

                '        ' ------ Measurement Annexure -----------------------------------------------------------------
                '        If iLoop < 1 Then
                '            ws2 = ExcelObj.Application.Sheets(2)
                '        Else
                '            ExcelObj.Application.Sheets.Add(After:=ExcelObj.Application.Sheets(ExcelObj.Application.Sheets.Count))
                '            ws2 = ExcelObj.Application.Sheets(ExcelObj.Application.Sheets.Count)
                '        End If
                '        ws2.Name = "Measurement " + FrontObject.GetNextSrNo(iLoop + 1, "C")

                '        ExcelObj.Application.Sheets(2).Select()
                '        ExcelObj.Application.Sheets(2).Cells.Select()
                '        ExcelObj.Application.Selection.Copy()

                '        ws2.Select()
                '        ws2.Cells.Select()
                '        ws2.Paste()

                '        Format_InspectionReport_ItemMeasurementChart(dr2(iLoop))

                '        ws1.Select()
                '        '' ws1.Cells(iStartRow + iRow, 2).Value = Trim(dr2(iLoop).Item("ItemRefPrint"))
                '        PopulateCell("'" & Trim(dr2(iLoop).Item("ItemRefPrint")), iStartRow + iRow, 2, , , True, False, 14, , )
                '        ws1.Cells.Hyperlinks.Add(Anchor:=ws1.Cells(iStartRow + iRow, 2), Address:="", _
                '            SubAddress:="'" & ws2.Name & "'!A1", ScreenTip:="Open Measurement Chart", _
                '            TextToDisplay:=Trim(dr2(iLoop).Item("ItemRefPrint")))
                '        ws1.Cells(iStartRow + iRow, 2).Select()
                '        With ExcelObj.Application.Selection
                '            .Font.Bold = False
                '            .Font.Underline = -4142     '' xlUnderlineStyleNone
                '            .Font.Size = 14
                '            .HorizontalAlignment = 1
                '            .VerticalAlignment = 1
                '            .WrapText = True
                '        End With
                '        ' ---------------------------------------------------------------------------------------------


                rowIndex += 1
                iRow += 1
                iLoop += 1
            Loop

        End While

        'iRowCount += 1
        If iLoop < iRowCount Then
            For intloop As Integer = 0 To iRowCount - iLoop - 1
                Generate_DetailsRow(rowIndex, "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", Nothing, Row_Type.Row)
                rowIndex += 1
            Next
        End If

        'If iRow > iRowCount Then iRowCount = iRow

        'ws1.Select()
        'PutBorder(iStartRow - 1, 2, iStartRow + iRowCount - 1, 27, 3, 3, 3, 3, 2, 2)


        'Return iRowCount




    End Sub

    Private Sub Generate_CommentRow(ByVal iRowIndex As Integer, ByVal strSrNo As String, ByVal strComments As String, ByVal rowType As Row_Type)
        colIndex = 2 : rowIndex = iRowIndex
        Select Case rowType
            Case Row_Type.Header1
                styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 14, "Arial", True)
                styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Medium, BorderStyleValues.Medium, BorderStyleValues.Thin)
                openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 25, rowIndex, 20, styleIndex)
                openXMLCommon.CreateCell(strSheetName, strComments, colIndex, rowIndex, 20, , styleIndex)
            Case Row_Type.Row
                styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 14, "Arial", False)
                styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center, HorizontalAlignmentValues.Center)
                styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)

                openXMLCommon.CreateCell(strSheetName, strSrNo, colIndex, rowIndex, 20, , styleIndex)

                colIndex += 1
                styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center, HorizontalAlignmentValues.Left)
                styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin)
                openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 24, rowIndex, 20, styleIndex)
                openXMLCommon.CreateCell(strSheetName, strComments, colIndex, rowIndex, 20, , styleIndex)
        End Select
        openXMLCommon.SetRowHeight(strSheetName, iRowIndex, 30)

    End Sub
    Private Sub Generate_Comment()
        Dim iRowCount, iRow, iLoop As Integer
        iRowCount = 5

        Generate_CommentRow(rowIndex, "", "COMMENTS :-", Row_Type.Header1)
        rowIndex += 1
        If ds.Tables.Count < 4 OrElse ds.Tables(3).Rows.Count < 1 Then
            For iRow = 0 To iRowCount - 1
                Generate_CommentRow(rowIndex, "", "", Row_Type.Row)
                rowIndex += 1
            Next
            Exit Sub
        End If

        For iRow = 0 To ds.Tables(3).Rows.Count - 1
            Generate_CommentRow(rowIndex, iRow + 1, ds.Tables(3).Rows(iRow).Item("Comments").ToString().Trim(), Row_Type.Row)
            rowIndex += 1
            iLoop += 1
        Next

        If iLoop < iRowCount Then
            For iRow = 0 To iRowCount - iLoop - 1
                Generate_CommentRow(rowIndex, "", "", Row_Type.Row)
                rowIndex += 1
            Next
        End If


    End Sub

    Private Sub Generate_Footer()
        colIndex = 2 ': rowIndex += 1

        '' Row #1
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.BoldAllCenter, 14, "Arial", True)
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Medium, BorderStyleValues.Medium, BorderStyleValues.Thin)

        openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 14, rowIndex, 15, styleIndex)
        openXMLCommon.CreateCell(strSheetName, "INSPECTION RESULT", colIndex, rowIndex, 15, , styleIndex)

        colIndex += 15
        openXMLCommon.CreateCell(strSheetName, "", colIndex, rowIndex, 15, , styleIndex)

        colIndex += 1
        openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 5, rowIndex + 1, 15, styleIndex)
        openXMLCommon.CreateCell(strSheetName, "", colIndex, rowIndex, 15, , styleIndex)

        colIndex += 6
        openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 3, rowIndex + 1, 15, styleIndex)
        openXMLCommon.CreateCell(strSheetName, "", colIndex, rowIndex, 15, , styleIndex)

        openXMLCommon.SetRowHeight(strSheetName, rowIndex, 45)
        '' Row #2
        colIndex = 2 : rowIndex += 1
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.BoldAllCenter, 14, "Arial", True, , , openXMLCommon.ColorName2RGB("Blue"))
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin)

        strValue = ""
        If ds.Tables(1).Rows.Count > 0 Then strValue = ds.Tables(1).Rows(0).Item("StatusDescr").ToString().ToUpper()
        openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 14, rowIndex, 15, styleIndex)
        openXMLCommon.CreateCell(strSheetName, strValue, colIndex, rowIndex, 15, , styleIndex)

        colIndex += 15
        openXMLCommon.CreateCell(strSheetName, "", colIndex, rowIndex, 15, , styleIndex)
        openXMLCommon.SetRowHeight(strSheetName, rowIndex, 40)

        '' Row #3
        colIndex = 2 : rowIndex += 1
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 14, "Arial", True)
        styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center, HorizontalAlignmentValues.Left, True)
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin)

        openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 14, rowIndex, 15, styleIndex)
        openXMLCommon.CreateCell(strSheetName, "THE ABOVE RESULTS REFLECT FINDINGS AT TIME AND LOCATION. NOTED FINDING ARE SUBJECT TO", colIndex, rowIndex, 20, , styleIndex)

        colIndex += 15
        openXMLCommon.CreateCell(strSheetName, "", colIndex, rowIndex, 15, , styleIndex)

        colIndex += 1
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 14, "Arial", True)
        styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center, HorizontalAlignmentValues.Center, True)
        openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 5, rowIndex, 15, styleIndex)
        openXMLCommon.CreateCell(strSheetName, "INSPECTED BY", colIndex, rowIndex, 15, , styleIndex)

        colIndex += 6
        openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 3, rowIndex, 20, styleIndex)
        openXMLCommon.CreateCell(strSheetName, "VENDOR'S STAMP & SIGNATURE", colIndex, rowIndex, 20, , styleIndex)
        openXMLCommon.SetRowHeight(strSheetName, rowIndex, 30)

        '' Row #4
        colIndex = 2 : rowIndex += 1
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 14, "Arial", True)
        styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center, HorizontalAlignmentValues.Left, True)
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Medium)

        openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 14, rowIndex, 20, styleIndex)
        openXMLCommon.CreateCell(strSheetName, "FINAL APPROVAL AND DO NOT RELIEVE MANUFATURER OF HIS CONTRACTUAL RESPONSIBILITIES.", colIndex, rowIndex, 20, , styleIndex)

        openXMLCommon.SetColumnWidth(strSheetName, colIndex, 15)
        openXMLCommon.SetColumnWidth(strSheetName, colIndex + 2, 15)
        openXMLCommon.SetColumnWidth(strSheetName, colIndex + 3, 15)
        openXMLCommon.SetColumnWidth(strSheetName, colIndex + 4, 15)

        colIndex += 15
        openXMLCommon.CreateCell(strSheetName, "", colIndex, rowIndex, 15, , styleIndex)

        colIndex += 1
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.BoldAllCenter, 14, "Arial", True, , , openXMLCommon.ColorName2RGB("Blue"))
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Medium, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Medium)

        strValue = ""
        If ds.Tables(1).Rows.Count > 0 Then strValue = ds.Tables(1).Rows(0).Item("Inspector").ToString().ToUpper()

        openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 5, rowIndex, 15, styleIndex)
        openXMLCommon.CreateCell(strSheetName, strValue, colIndex, rowIndex, 15, , styleIndex)

        colIndex += 6
        openXMLCommon.CreateMergedCells(strSheetName, colIndex, rowIndex, colIndex + 3, rowIndex, 20, styleIndex)
        openXMLCommon.CreateCell(strSheetName, "", colIndex, rowIndex, 20, , styleIndex)
        openXMLCommon.SetRowHeight(strSheetName, rowIndex, 30)

    End Sub

    Private Function Format_InspectionReport_ItemSizeString(ByVal sQRPOItemDtlID As String) As String
        Dim iLoop4 As Integer
        Dim strSizeString As String
        Dim dr4() As DataRow

        dr4 = ds.Tables(4).Select("QRPOItemDtlID = '" & sQRPOItemDtlID & "'", "SeqNo")
        strSizeString = ""
        For iLoop4 = 0 To dr4.Length - 1
            strSizeString &= IIf(Trim(strSizeString) = "", "", "; ") _
                & Trim(dr4(iLoop4).Item("SizeGroupDescr")) _
                & ": " & Microsoft.VisualBasic.Strings.Format(Val(dr4(iLoop4).Item("AvailableQty")), "0")
        Next

        Return strSizeString
    End Function

#End Region

#Region " MEASUREMENT SHEET "

    Private Function Generate_MeasurementSheet(ByVal strName As String, ByVal drMeasurement As DataRow) As Boolean
        Dim iCol, iRow, iStyle As Integer

        iCol = 1 : iRow = 1 : iStyle = ExcelStyle.StyleIndex.Default

        openXMLCommon.CreateSheet(xlsDoc, strName, , , "B1:AD47", "B1")
        openXMLCommon.SetPageMargins(xlsDoc, strName, 0.3, 0.3, 0.3, 0.3, 0.3, 0.3)
        openXMLCommon.SetPageSetup(xlsDoc, strName, OrientationValues.Landscape, ExcelHelper.PaperSize.A4, , , , 50)

        openXMLCommon.CreateBlankCell(strName, iCol, iRow, iCol + 29, iRow, iStyle)

        iRow += 1 : iCol = 2

        '' Header - Row #1
        iStyle = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 14, , True)
        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Medium, BorderStyleValues.Medium, BorderStyleValues.Medium)

        strValue = Trim(ds.Tables(0).Rows(0).Item("CompanyName")).ToUpper()
        'If Trim(CommonFxn.Company.Company.Item("Company_CIN")) <> "" Then
        '    strValue = strValue & vbNewLine & "CIN: " & Replace(Trim(CommonFxn.Company.Company.Item("Company_CIN")), "'", "''")
        'End If
        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 8, iRow, 10, iStyle)
        openXMLCommon.CreateCell(strName, strValue, iCol, iRow, , , iStyle) : iCol += 9

        iStyle = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.BoldAllCenter, 16, , True)
        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Medium, BorderStyleValues.Medium, BorderStyleValues.Medium)

        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 10, iRow, 10, iStyle)
        openXMLCommon.CreateCell(strName, "MEASUREMENT SHEET", iCol, iRow, , , iStyle) : iCol += 11

        iStyle = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 11, , True)
        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Medium, BorderStyleValues.Thin)

        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 1, iRow, , iStyle)
        openXMLCommon.CreateCell(strName, "CUSTOMER", iCol, iRow, , , iStyle) : iCol += 2
        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1

        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Thin, BorderStyleValues.Medium, BorderStyleValues.Medium, BorderStyleValues.Thin)
        iStyle = openXMLCommon.GenerateFontStyleByStyleID(iStyle, 11, , True, , , openXMLCommon.ColorName2RGB("Blue"))
        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 5, iRow + 1, , iStyle)
        strValue = ""
        If ds.Tables(1).Rows.Count > 0 Then strValue = Trim(ds.Tables(1).Rows(0).Item("Customer"))
        openXMLCommon.CreateCell(strName, strValue, iCol, iRow, , , iStyle) : iCol += 1

        openXMLCommon.SetRowHeight(strName, iRow, 20)
        'If Trim(CommonFxn.Company.Company.Item("Company_CIN")) <> "" Then openXMLCommon.SetRowHeight(strName, iRow, 40)
        '' End - Header - Row #1

        iRow += 1 : iCol = 2

        '' Header - Row #2
        iStyle = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 14, , True)
        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Medium, BorderStyleValues.Medium)

        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 8, iRow, 10, iStyle)
        openXMLCommon.CreateCell(strName, Trim(ds.Tables(0).Rows(0).Item("CompanyAddress")).ToUpper(), iCol, iRow, , , iStyle) : iCol += 9

        iStyle = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.BoldAllCenter, 16, , True)
        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Medium, BorderStyleValues.Medium)

        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 10, iRow, 10, iStyle)
        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 11

        iStyle = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 11, , True)
        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)

        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1
        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1
        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1

        openXMLCommon.SetRowHeight(strName, iRow, 20)
        '' End - Header - Row #2

        iRow += 1 : iCol = 2

        '' Header - Row #3
        iStyle = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 14, , True)
        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Medium, BorderStyleValues.Medium)

        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 8, iRow, 10, iStyle)
        openXMLCommon.CreateCell(strName, " PHONE: " & Trim(ds.Tables(0).Rows(0).Item("Phone")).ToUpper(), iCol, iRow, , , iStyle) : iCol += 9

        iStyle = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 16, , True)

        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1

        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1

        strValue = ""
        If ds.Tables(1).Rows.Count > 0 Then strValue = "Report No.:" & " " & FrontObject.removeZeros(ds.Tables(1).Rows(0).Item("QRHdrID"), 3)

        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 7, iRow, 10, iStyle)
        openXMLCommon.CreateCell(strName, strValue, iCol, iRow, , , iStyle) : iCol += 8

        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, , BorderStyleValues.Medium)
        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1

        iStyle = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 11, , True)
        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)

        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 1, iRow, , iStyle)
        openXMLCommon.CreateCell(strName, "VENDOR", iCol, iRow, , , iStyle) : iCol += 2
        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1

        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Thin, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin)
        iStyle = openXMLCommon.GenerateFontStyleByStyleID(iStyle, 11, , True, , , openXMLCommon.ColorName2RGB("Blue"))
        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 5, iRow + 1, , iStyle)
        strValue = ""
        If ds.Tables(1).Rows.Count > 0 Then strValue = Trim(ds.Tables(1).Rows(0).Item("Vendor"))
        openXMLCommon.CreateCell(strName, strValue, iCol, iRow, , , iStyle)

        openXMLCommon.SetRowHeight(strName, iRow, 20)
        '' End - Header - Row #3

        iRow += 1 : iCol = 2

        '' Header - Row #4
        iStyle = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 14, , True)
        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Medium, BorderStyleValues.Medium)

        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 8, iRow, 10, iStyle)
        openXMLCommon.CreateCell(strName, "FAX: " & Trim(ds.Tables(0).Rows(0).Item("Fax")).ToUpper(), iCol, iRow, , , iStyle) : iCol += 9

        iStyle = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.BoldAllCenter, 16, , True)
        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Medium, BorderStyleValues.Medium)

        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 10, iRow, 10, iStyle)
        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 11

        iStyle = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 11, , True)
        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)

        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1
        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1
        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1

        openXMLCommon.SetRowHeight(strName, iRow, 20)
        '' End - Header - Row #4

        iRow += 1 : iCol = 2

        '' Header - Row #5
        iStyle = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 14, , True)
        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Medium, BorderStyleValues.Medium, , BorderStyleValues.Medium)

        strValue = ""
        If Trim(CommonFxn.Company.Company.Item("Company_CIN")) <> "" Then
            strValue = "CIN: " & Replace(Trim(CommonFxn.Company.Company.Item("Company_CIN")), "'", "''")
        End If

        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 8, iRow, 10, iStyle)
        openXMLCommon.CreateCell(strName, strValue, iCol, iRow, , , iStyle) : iCol += 9

        iStyle = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.BoldAllCenter, 16, , True)
        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Medium, BorderStyleValues.Medium, , BorderStyleValues.Medium)

        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 10, iRow, 10, iStyle)
        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 11

        iStyle = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 11, , True)
        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)

        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 1, iRow, , iStyle)
        openXMLCommon.CreateCell(strName, "P.O. #", iCol, iRow, , , iStyle) : iCol += 2
        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1

        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Thin, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin)
        iStyle = openXMLCommon.GenerateFontStyleByStyleID(iStyle, 11, , True, , , openXMLCommon.ColorName2RGB("Blue"))
        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 5, iRow + 1, , iStyle)
        strValue = ""
        strValue = Trim(drMeasurement.Item("BuyerPONo"))
        openXMLCommon.CreateCell(strName, strValue, iCol, iRow, , , iStyle) : iCol += 1

        openXMLCommon.SetRowHeight(strName, iRow, 20)
        '' End - Header - Row #5

        iRow += 1 : iCol = 2

        '' Header - Row #6
        iStyle = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 11, , True)
        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Thin, BorderStyleValues.Thin, , BorderStyleValues.Thin)

        openXMLCommon.CreateCell(strName, "Date ", iCol, iRow, , , iStyle) : iCol += 1

        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 1, iRow, 10, iStyle)
        openXMLCommon.CreateCell(strName, CommonFxn.DateCheck.DateToString(ds.Tables(1).Rows(0).Item("InspectionDt"), intDtFormat, True, True, "-"), iCol, iRow, , , iStyle) : iCol += 2


        openXMLCommon.CreateCell(strName, "FIT", iCol, iRow, 10, , iStyle) : iCol += 1
        openXMLCommon.CreateCell(strName, "", iCol, iRow, 10, , iStyle) : iCol += 1
        openXMLCommon.CreateCell(strName, "SIZE SET", iCol, iRow, 10, , iStyle) : iCol += 1
        openXMLCommon.CreateCell(strName, "", iCol, iRow, 10, , iStyle) : iCol += 1
        openXMLCommon.CreateCell(strName, "PILOT", iCol, iRow, 10, , iStyle) : iCol += 1
        openXMLCommon.CreateCell(strName, "", iCol, iRow, 10, , iStyle) : iCol += 1

        iStyle = openXMLCommon.GenerateAlignmentStyleByStyleID(iStyle, , HorizontalAlignmentValues.Center)
        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Thin, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin)
        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 10, iRow, 10, iStyle)
        openXMLCommon.CreateCell(strName, Trim(ds.Tables(1).Rows(0).Item("Activity")).ToUpper, iCol, iRow, , , iStyle) : iCol += 11

        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)
        openXMLCommon.CreateCell(strName, "", iCol, iRow, 10, , iStyle) : iCol += 1
        openXMLCommon.CreateCell(strName, "", iCol, iRow, 10, , iStyle) : iCol += 1
        openXMLCommon.CreateCell(strName, "", iCol, iRow, 10, , iStyle)

        openXMLCommon.SetRowHeight(strName, iRow, 20)
        '' End - Header - Row #6 

        iRow += 1 : iCol = 2

        '' Header - Row #7
        iStyle = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 11, , True)
        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Thin, BorderStyleValues.Medium)

        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 19, iRow, 10, iStyle) : iCol += 20

        iStyle = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 11, , True)
        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)

        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 1, iRow, , iStyle)
        openXMLCommon.CreateCell(strName, "DEPTT.", iCol, iRow, , , iStyle) : iCol += 2
        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1

        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Thin, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin)
        iStyle = openXMLCommon.GenerateFontStyleByStyleID(iStyle, 11, , True, , , openXMLCommon.ColorName2RGB("Blue"))
        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 5, iRow + 1, , iStyle)
        strValue = ""
        strValue = Trim(drMeasurement.Item("Buyer_Dept"))
        openXMLCommon.CreateCell(strName, strValue, iCol, iRow, , , iStyle)

        openXMLCommon.SetRowHeight(strName, iRow, 20)
        '' End - Header - Row #7

        iRow += 1 : iCol = 2

        '' Header - Row #8
        iStyle = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 11)
        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Medium)

        openXMLCommon.CreateCell(strName, "STYLE NO :", iCol, iRow, , , iStyle) : iCol += 1

        iStyle = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 16, , True)
        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Medium)

        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1

        iStyle = openXMLCommon.GenerateFontStyleByStyleID(iStyle, 11, , True, , , openXMLCommon.ColorName2RGB("Blue"))
        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Thin, BorderStyleValues.Medium, BorderStyleValues.Medium)

        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 3, iRow, 10, iStyle)
        openXMLCommon.CreateCell(strName, Trim(drMeasurement.Item("ItemRefPrint")), iCol, iRow, , , iStyle) : iCol += 4

        iStyle = openXMLCommon.GenerateFontStyleByStyleID(iStyle, 11)
        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Medium, BorderStyleValues.Thin)

        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 1, iRow, , iStyle)
        openXMLCommon.CreateCell(strName, "DESCRIPTION", iCol, iRow, , , iStyle) : iCol += 2
        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1
        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1

        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 2, iRow, , iStyle)
        openXMLCommon.CreateCell(strName, Trim(drMeasurement.Item("MainDescr")), iCol, iRow, , , iStyle) : iCol += 3

        openXMLCommon.CreateCell(strName, "FABRIC", iCol, iRow, , , iStyle) : iCol += 1
        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1

        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Thin, BorderStyleValues.Medium, BorderStyleValues.Medium, BorderStyleValues.Thin)
        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 4, iRow, , iStyle)
        openXMLCommon.CreateCell(strName, Trim(drMeasurement.Item("MaterialName")), iCol, iRow, , , iStyle) : iCol += 5

        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)
        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1
        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1
        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle)

        openXMLCommon.SetRowHeight(strName, iRow, 20)
        '' End - Header - Row #8

        iRow += 1 : iCol = 2

        '' Header - Row #9
        iStyle = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 11)
        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)

        openXMLCommon.CreateCell(strName, "ORDER QTY.", iCol, iRow, , , iStyle) : iCol += 1

        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)

        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1

        iStyle = openXMLCommon.GenerateFontStyleByStyleID(iStyle, 11, , True, , , openXMLCommon.ColorName2RGB("Blue"))
        openXMLCommon.CreateCell(strName, IIf(Val(drMeasurement.Item("OrderQty")) > 0, Val(drMeasurement.Item("OrderQty")), ""), iCol, iRow, , , iStyle) : iCol += 1

        iStyle = openXMLCommon.GenerateFontStyleByStyleID(iStyle, 11, , True)
        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1
        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1
        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1

        iStyle = openXMLCommon.GenerateFontStyleByStyleID(iStyle, 11)
        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)

        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 1, iRow, 10, iStyle)
        openXMLCommon.CreateCell(strName, "INSPECTED QTY", iCol, iRow, , , iStyle) : iCol += 2

        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, , , BorderStyleValues.Thin, BorderStyleValues.Thin)
        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1
        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1

        iStyle = openXMLCommon.GenerateFontStyleByStyleID(iStyle, 11, , True, , , openXMLCommon.ColorName2RGB("Blue"))
        openXMLCommon.CreateCell(strName, IIf(Val(drMeasurement.Item("InspectedQty")) > 0, Val(drMeasurement.Item("InspectedQty")), ""), iCol, iRow, , , iStyle) : iCol += 1

        iStyle = openXMLCommon.GenerateFontStyleByStyleID(iStyle, 11)

        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1
        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1
        openXMLCommon.CreateCell(strName, "COLOR", iCol, iRow, , , iStyle) : iCol += 1
        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1

        iStyle = openXMLCommon.GenerateFontStyleByStyleID(iStyle, 11, , True, , , openXMLCommon.ColorName2RGB("Blue"))
        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, , BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin)
        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 4, iRow, 10, iStyle)
        openXMLCommon.CreateCell(strName, Trim(drMeasurement.Item("ColorDescr")), iCol, iRow, , , iStyle) : iCol += 5

        iStyle = openXMLCommon.GenerateFontStyleByStyleID(iStyle, 11)
        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, , , BorderStyleValues.Thin, BorderStyleValues.Thin)
        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 1, iRow, 10, iStyle)
        openXMLCommon.CreateCell(strName, "DEL. DATE", iCol, iRow, , , iStyle) : iCol += 2

        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, , BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)
        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1

        iStyle = openXMLCommon.GenerateFontStyleByStyleID(iStyle, 11, , True, , , openXMLCommon.ColorName2RGB("Blue"))
        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, , BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin)
        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 5, iRow, 10, iStyle)
        openXMLCommon.CreateCell(strName, CommonFxn.DateCheck.DateToString(drMeasurement.Item("DeliveryDt"), intDtFormat, True, True, "-"), iCol, iRow, , , iStyle)

        openXMLCommon.SetRowHeight(strName, iRow, 20)
        '' End - Header - Row #9

        iRow += 1 : iCol = 2

        '' Header - Row #10
        iStyle = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 11)
        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)

        openXMLCommon.CreateCell(strName, "OFFERED QTY.", iCol, iRow, , , iStyle) : iCol += 1

        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)

        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1

        iStyle = openXMLCommon.GenerateFontStyleByStyleID(iStyle, 11, , True, , , openXMLCommon.ColorName2RGB("Blue"))
        openXMLCommon.CreateCell(strName, IIf(Val(drMeasurement.Item("AvailableQty")) > 0, Val(drMeasurement.Item("AvailableQty")), ""), iCol, iRow, , , iStyle) : iCol += 1

        iStyle = openXMLCommon.GenerateFontStyleByStyleID(iStyle, 11, , True)
        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1
        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1
        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1

        iStyle = openXMLCommon.GenerateFontStyleByStyleID(iStyle, 11)
        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)

        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 3, iRow, 10, iStyle)
        openXMLCommon.CreateCell(strName, "DEFECT ALLOWED AS PER AQL", iCol, iRow, , , iStyle) : iCol += 4

        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, , , BorderStyleValues.Thin, BorderStyleValues.Thin)
        'openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1
        'openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1

        iStyle = openXMLCommon.GenerateFontStyleByStyleID(iStyle, 11)
        openXMLCommon.CreateCell(strName, "MAJOR", iCol, iRow, , , iStyle) : iCol += 1
        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1
        openXMLCommon.CreateCell(strName, "MINOR", iCol, iRow, , , iStyle) : iCol += 1

        iStyle = openXMLCommon.GenerateFontStyleByStyleID(iStyle, 11)
        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1
        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1

        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, , BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin)
        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 4, iRow, 10, iStyle)
        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 5

        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, , , BorderStyleValues.Thin, BorderStyleValues.Thin)
        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 1, iRow, 10, iStyle)
        openXMLCommon.CreateCell(strName, "MODE", iCol, iRow, , , iStyle) : iCol += 2

        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, , BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)
        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1

        iStyle = openXMLCommon.GenerateFontStyleByStyleID(iStyle, 11, , True, , , openXMLCommon.ColorName2RGB("Blue"))
        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, , BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin)
        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 5, iRow, 10, iStyle)
        openXMLCommon.CreateCell(strName, Trim(drMeasurement.Item("ShipVia")), iCol, iRow, , , iStyle)

        openXMLCommon.SetRowHeight(strName, iRow, 20)
        '' End - Header - Row #10

        iRow += 1 : iCol = 2

        '' Header - Row #11
        iStyle = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 11)
        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Medium)

        openXMLCommon.CreateCell(strName, "SHIP QTY.", iCol, iRow, , , iStyle) : iCol += 1

        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Medium)

        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1

        iStyle = openXMLCommon.GenerateFontStyleByStyleID(iStyle, 11, , True, , , openXMLCommon.ColorName2RGB("Blue"))
        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1

        iStyle = openXMLCommon.GenerateFontStyleByStyleID(iStyle, 11, , True)
        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1
        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1
        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1

        iStyle = openXMLCommon.GenerateFontStyleByStyleID(iStyle, 11)
        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Medium)

        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 3, iRow, 10, iStyle)
        openXMLCommon.CreateCell(strName, "DEFECT ALLOWED AS PER AQL", iCol, iRow, , , iStyle) : iCol += 4

        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, , , BorderStyleValues.Thin, BorderStyleValues.Medium)
        'openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1
        'openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1

        iStyle = openXMLCommon.GenerateFontStyleByStyleID(iStyle, 11)
        openXMLCommon.CreateCell(strName, "MAJOR", iCol, iRow, , , iStyle) : iCol += 1
        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1
        openXMLCommon.CreateCell(strName, "MINOR", iCol, iRow, , , iStyle) : iCol += 1

        iStyle = openXMLCommon.GenerateFontStyleByStyleID(iStyle, 11)
        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1
        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1

        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, , BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Medium)
        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 4, iRow, 10, iStyle)
        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 5

        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, , , BorderStyleValues.Thin, BorderStyleValues.Medium)
        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 1, iRow, 10, iStyle)
        openXMLCommon.CreateCell(strName, "INVOICE NO.", iCol, iRow, , , iStyle) : iCol += 2

        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, , BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Medium)
        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1

        iStyle = openXMLCommon.GenerateFontStyleByStyleID(iStyle, 11, , True, , , openXMLCommon.ColorName2RGB("Blue"))
        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, , BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Medium)
        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 5, iRow, 10, iStyle)
        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle)

        openXMLCommon.SetRowHeight(strName, iRow, 20)
        '' End - Header - Row #11 

        iRow += 1 : iCol = 2

        '' Header - Row #12
        iStyle = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.BoldAllCenter, 11, , True)
        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Medium, BorderStyleValues.Medium, BorderStyleValues.Medium, BorderStyleValues.Medium)


        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 3, iRow, 10, iStyle) : iCol += 4

        openXMLCommon.CreateCell(strName, "TOPS", iCol, iRow, , , iStyle) : iCol += 1
        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1

        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 7, iRow, 10, iStyle) : iCol += 8

        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Medium, BorderStyleValues.Medium, BorderStyleValues.Medium)
        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1

        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Medium, BorderStyleValues.Medium, BorderStyleValues.Medium, BorderStyleValues.Medium)

        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 1, iRow, 10, iStyle) : iCol += 2
        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 1, iRow, 10, iStyle)
        openXMLCommon.CreateCell(strName, "BOTTOMS", iCol, iRow, , , iStyle) : iCol += 2

        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 9, iRow, 10, iStyle) : iCol += 2

        openXMLCommon.SetRowHeight(strName, iRow, 20)
        '' End - Header - Row #12

        iRow += 1 : iCol = 2


        '' Header - Row #12
        iStyle = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.BoldAllCenter, 11, , True)
        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Medium, BorderStyleValues.Medium, , BorderStyleValues.Thin)
        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 13, iRow, 10, iStyle) : iCol += 14
        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Medium, BorderStyleValues.Medium)
        openXMLCommon.CreateCell(strName, "", iCol, iRow, , , iStyle) : iCol += 1
        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Medium, BorderStyleValues.Medium, , BorderStyleValues.Thin)
        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 13, iRow, 10, iStyle) : iCol += 14

        openXMLCommon.SetRowHeight(strName, iRow, 5)
        '' End - Header - Row #12
        Dim iTemp As Integer

        iRow += 1 : iCol = 2 : iTemp = iRow

        '' Header - Row #13+ (Details)
        Generate_MeasurementSheetDetails(strName, iCol, iRow, "DESCRIPTION/SIZE", Row_Type.Header1, False) : iRow += 1
        Generate_MeasurementSheetDetails(strName, iCol, iRow, "BUST", Row_Type.Row, False) : iRow += 1
        Generate_MeasurementSheetDetails(strName, iCol, iRow, "WAIST", Row_Type.Row, False) : iRow += 1
        Generate_MeasurementSheetDetails(strName, iCol, iRow, "BOTTOM/SWEEP", Row_Type.Row, False) : iRow += 1
        Generate_MeasurementSheetDetails(strName, iCol, iRow, "ACROSS FRONT", Row_Type.Row, False) : iRow += 1
        Generate_MeasurementSheetDetails(strName, iCol, iRow, "ACROSS BACK", Row_Type.Row, False) : iRow += 1
        Generate_MeasurementSheetDetails(strName, iCol, iRow, "ACROSS SHOULDER ", Row_Type.Row, False) : iRow += 1
        Generate_MeasurementSheetDetails(strName, iCol, iRow, "ARMHOLE FRONT", Row_Type.Row, False) : iRow += 1
        Generate_MeasurementSheetDetails(strName, iCol, iRow, "ARMHOLE BACK", Row_Type.Row, False) : iRow += 1
        Generate_MeasurementSheetDetails(strName, iCol, iRow, "HPS/C.B. LENGTH", Row_Type.Row, False) : iRow += 1
        Generate_MeasurementSheetDetails(strName, iCol, iRow, "SLEEVE LENGTH", Row_Type.Row, False) : iRow += 1
        Generate_MeasurementSheetDetails(strName, iCol, iRow, "SLEEVE OPENING", Row_Type.Row, False) : iRow += 1
        Generate_MeasurementSheetDetails(strName, iCol, iRow, "NECK WIDTH", Row_Type.Row, False) : iRow += 1
        Generate_MeasurementSheetDetails(strName, iCol, iRow, "FRONT NECK DROP", Row_Type.Row, False) : iRow += 1
        Generate_MeasurementSheetDetails(strName, iCol, iRow, "BACK NECK DROP", Row_Type.Row, False) : iRow += 1
        Generate_MeasurementSheetDetails(strName, iCol, iRow, "COLLAR LENGTH", Row_Type.Row, False) : iRow += 1
        Generate_MeasurementSheetDetails(strName, iCol, iRow, "COLLAR POINT", Row_Type.Row, False) : iRow += 1
        Generate_MeasurementSheetDetails(strName, iCol, iRow, "YOKE HEIGHT", Row_Type.Row, False) : iRow += 1
        Generate_MeasurementSheetDetails(strName, iCol, iRow, "STRAP LENGTH", Row_Type.Row, False) : iRow += 1

        Generate_MeasurementSheetDetails(strName, iCol, iRow, "", Row_Type.Row, False) : iRow += 1
        Generate_MeasurementSheetDetails(strName, iCol, iRow, "", Row_Type.Row, False) : iRow += 1
        Generate_MeasurementSheetDetails(strName, iCol, iRow, "", Row_Type.Row, False) : iRow += 1
        Generate_MeasurementSheetDetails(strName, iCol, iRow, "", Row_Type.Row, False) : iRow += 1
        Generate_MeasurementSheetDetails(strName, iCol, iRow, "", Row_Type.Row, False) : iRow += 1

        Generate_MeasurementSheetDetails(strName, iCol, iRow, "COMMENTS :-", Row_Type.Header1, False) : iRow += 1
        Generate_MeasurementSheetDetails(strName, iCol, iRow, "", Row_Type.Row, False) : iRow += 1
        Generate_MeasurementSheetDetails(strName, iCol, iRow, "", Row_Type.Row, False) : iRow += 1
        Generate_MeasurementSheetDetails(strName, iCol, iRow, "", Row_Type.Row, False) : iRow += 1
        Generate_MeasurementSheetDetails(strName, iCol, iRow, "", Row_Type.Row, True) : iRow += 1

        iRow = iTemp : iCol += 15

        Generate_MeasurementSheetDetails(strName, iCol, iRow, "DESCRIPTION/SIZE", Row_Type.Header1, False) : iRow += 1
        Generate_MeasurementSheetDetails(strName, iCol, iRow, "WAIST ", Row_Type.Row, False) : iRow += 1
        Generate_MeasurementSheetDetails(strName, iCol, iRow, "W/B HEIGHT", Row_Type.Row, False) : iRow += 1
        Generate_MeasurementSheetDetails(strName, iCol, iRow, "HIP 10 CM FROM TOP", Row_Type.Row, False) : iRow += 1
        Generate_MeasurementSheetDetails(strName, iCol, iRow, "HIP 15 CM FROM TOP", Row_Type.Row, False) : iRow += 1
        Generate_MeasurementSheetDetails(strName, iCol, iRow, "HIP 20 CM FROM TOP", Row_Type.Row, False) : iRow += 1
        Generate_MeasurementSheetDetails(strName, iCol, iRow, "THIGH", Row_Type.Row, False) : iRow += 1
        Generate_MeasurementSheetDetails(strName, iCol, iRow, "OUTSEAM/C.B LENGTH", Row_Type.Row, False) : iRow += 1
        Generate_MeasurementSheetDetails(strName, iCol, iRow, "INSEAM", Row_Type.Row, False) : iRow += 1
        Generate_MeasurementSheetDetails(strName, iCol, iRow, "FRONT RISE", Row_Type.Row, False) : iRow += 1
        Generate_MeasurementSheetDetails(strName, iCol, iRow, "BACK RISE", Row_Type.Row, False) : iRow += 1
        Generate_MeasurementSheetDetails(strName, iCol, iRow, "BOTTOM", Row_Type.Row, False) : iRow += 1
        Generate_MeasurementSheetDetails(strName, iCol, iRow, "ZIP LENGTH", Row_Type.Row, False) : iRow += 1
        Generate_MeasurementSheetDetails(strName, iCol, iRow, "POCKET OPENING", Row_Type.Row, False) : iRow += 1
        Generate_MeasurementSheetDetails(strName, iCol, iRow, "YOKE HEIGHT", Row_Type.Row, False) : iRow += 1

        For i As Integer = 0 To 12
            Generate_MeasurementSheetDetails(strName, iCol, iRow, "", Row_Type.Row, False) : iRow += 1
        Next
        Generate_MeasurementSheetDetails(strName, iCol, iRow, "", Row_Type.Row, True)

        'openXMLCommon.SetRowHeight(strName, iRow, 20)
        '' End - Header - Row #13+ (Details)

        'For i As Integer = iTemp To iTemp + 29
        '    openXMLCommon.SetRowHeight(strName, i, 20)
        'Next

        iRow += 1 : iCol = 2

        '' Header - FOOTER
        iStyle = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 12)
        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Medium, BorderStyleValues.Thin)
        iStyle = openXMLCommon.GenerateAlignmentStyleByStyleID(iStyle, , HorizontalAlignmentValues.Right)
        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 3, iRow, 10, iStyle)
        openXMLCommon.CreateCell(strName, "INSPECTION RESULT", iCol, iRow, , , iStyle) : iCol += 4

        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Medium, BorderStyleValues.Thin)
        openXMLCommon.CreateBlankCell(strName, iCol, iRow, iCol + 7, iRow, , iStyle) : iCol += 8

        'openXMLCommon.CreateBlankCell(strName, iCol, iRow, iCol, iRow, , iStyle) : iCol += 1

        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Medium, BorderStyleValues.Medium, BorderStyleValues.Medium)
        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 9, iRow, , iStyle) : iCol += 10
        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 6, iRow, , iStyle)

        iRow += 1 : iCol = 2
        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Medium)
        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 1, iRow, 10, iStyle) : iCol += 2

        iStyle = openXMLCommon.GenerateFontStyleByStyleID(iStyle, 11, , True, , , openXMLCommon.ColorName2RGB("Blue"))
        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Thin, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin)
        iStyle = openXMLCommon.GenerateAlignmentStyleByStyleID(iStyle, , HorizontalAlignmentValues.Center)

        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 9, iRow, , iStyle)
        strValue = ""
        If ds.Tables(1).Rows.Count > 0 Then strValue = ds.Tables(1).Rows(0).Item("StatusDescr").ToString().ToUpper()
        openXMLCommon.CreateCell(strName, strValue, iCol, iRow, , , iStyle) : iCol += 10

        iStyle = openXMLCommon.GenerateFontStyleByStyleID(iStyle, 11)
        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Medium, BorderStyleValues.Medium)
        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 9, iRow, , iStyle) : iCol += 10
        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 6, iRow, , iStyle)

        iRow += 1 : iCol = 2

        iStyle = openXMLCommon.GenerateAlignmentStyleByStyleID(iStyle, , HorizontalAlignmentValues.Left)
        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Medium, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin)
        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 11, iRow, , iStyle)
        openXMLCommon.CreateCell(strName, "THE ABOVE RESULTS REFLECT FINDINGS AT TIME AND LOCATION. NOTED FINDING ARE SUBJECT TO", iCol, iRow, , , iStyle) : iCol += 12

        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Medium, BorderStyleValues.Medium)
        iStyle = openXMLCommon.GenerateAlignmentStyleByStyleID(iStyle, , HorizontalAlignmentValues.Center)
        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 9, iRow, , iStyle)
        openXMLCommon.CreateCell(strName, "INSPECTED BY", iCol, iRow, , , iStyle) : iCol += 10

        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 6, iRow, , iStyle)
        openXMLCommon.CreateCell(strName, "VENDOR'S SIGNATURE", iCol, iRow, , , iStyle)

        iRow += 1 : iCol = 2

        iStyle = openXMLCommon.GenerateAlignmentStyleByStyleID(iStyle, , HorizontalAlignmentValues.Left)
        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Medium, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Medium)
        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 11, iRow, , iStyle)
        openXMLCommon.CreateCell(strName, "FINAL APPROVAL AND DO NOT RELIEVE MANUFATURER OF HIS CONTRACTUAL RESPONSIBILITIES.", iCol, iRow, , , iStyle) : iCol += 12

        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Medium, BorderStyleValues.Medium, , BorderStyleValues.Medium)
        iStyle = openXMLCommon.GenerateAlignmentStyleByStyleID(iStyle, , HorizontalAlignmentValues.Center)
        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 9, iRow, , iStyle)
        strValue = ""
        If ds.Tables(1).Rows.Count > 0 Then strValue = Trim(ds.Tables(1).Rows(0).Item("Inspector"))

        openXMLCommon.CreateCell(strName, strValue, iCol, iRow, , , iStyle) : iCol += 10

        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 6, iRow, , iStyle)
        '' End - Header - FOOTER

        openXMLCommon.SetColumnWidth(strName, 1, 2)
        openXMLCommon.SetColumnWidth(strName, 2, 22)
        openXMLCommon.SetColumnWidth(strName, 16, 2)
        openXMLCommon.SetColumnWidth(strName, 17, 30)

        Return True
    End Function

    Private Function Generate_MeasurementSheetDetails(ByVal strName As String, ByVal iColIndex As Integer, ByVal iRowIndex As Integer, ByVal strValue As String, _
                                                      ByVal rowType As Row_Type, ByVal isLastRow As Boolean)
        Dim iStyle As Integer

        If rowType = Row_Type.Header1 Then iStyle = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 12, , True)
        If rowType = Row_Type.Row Then iStyle = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 11)
        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Medium, BorderStyleValues.Thin, BorderStyleValues.Thin, IIf(isLastRow, BorderStyleValues.Medium, BorderStyleValues.Thin))

        If rowType = Row_Type.Header1 Then
            openXMLCommon.CreateMergedCells(strName, iColIndex, iRowIndex, iColIndex + 1, iRowIndex, 10, iStyle)
            openXMLCommon.CreateCell(strName, strValue, iColIndex, iRowIndex, , , iStyle) : iColIndex += 2

            iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, IIf(isLastRow, BorderStyleValues.Medium, BorderStyleValues.Thin))
            openXMLCommon.CreateBlankCell(strName, iColIndex, iRowIndex, iColIndex + 10, iRowIndex, , iStyle) : iColIndex += 11

            iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Thin, BorderStyleValues.Medium, BorderStyleValues.Thin, IIf(isLastRow, BorderStyleValues.Medium, BorderStyleValues.Thin))
            openXMLCommon.CreateCell(strName, "", iColIndex, iRowIndex, , , iStyle)
        Else
            openXMLCommon.CreateCell(strName, strValue, iColIndex, iRowIndex, , , iStyle) : iColIndex += 1
            iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, IIf(isLastRow, BorderStyleValues.Medium, BorderStyleValues.Thin))
            openXMLCommon.CreateBlankCell(strName, iColIndex, iRowIndex, iColIndex + 11, iRowIndex, , iStyle) : iColIndex += 12
            iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Thin, BorderStyleValues.Medium, BorderStyleValues.Thin, IIf(isLastRow, BorderStyleValues.Medium, BorderStyleValues.Thin))
            openXMLCommon.CreateCell(strName, "", iColIndex, iRowIndex, , , iStyle)
        End If

    End Function


#End Region

#Region " DEFECT LIST SHEET "

    Private Function Generate_DefectListSheet(ByVal strName As String, ByVal sQRPOItemDtlRowID As String, ByVal sItemDescr As String) As Boolean
        If Trim(strName) = "" Then Exit Function
        Dim iCol, iRow, iStyle, iLoop, iMin As Integer

        openXMLCommon.CreateSheet(xlsDoc, strName)

        iCol = 1 : iRow = 1 : iMin = 10
        iStyle = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 10, "Arial", True)
        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 4, iRow, 10, iStyle)
        openXMLCommon.CreateCell(strName, "Item Description", iCol, iRow, 10, , iStyle)

        iRow += 1
        iStyle = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 11, "Arial", True)
        openXMLCommon.CreateMergedCells(strName, iCol, iRow, iCol + 4, iRow, 10, iStyle)
        openXMLCommon.CreateCell(strName, sItemDescr, iCol, iRow, 10, , iStyle)

        iRow += 1 : iStyle = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 10, "Arial", True)
        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Hair)

        openXMLCommon.CreateCell(strName, "Defect Description", iCol, iRow, 10, , iStyle) : iCol += 1
        openXMLCommon.CreateCell(strName, "Critical", iCol, iRow, 10, , iStyle) : iCol += 1
        openXMLCommon.CreateCell(strName, "Major", iCol, iRow, 10, , iStyle) : iCol += 1
        openXMLCommon.CreateCell(strName, "Minor", iCol, iRow, 10, , iStyle) : iCol += 1
        openXMLCommon.CreateCell(strName, "Total", iCol, iRow, 10, , iStyle) : iCol += 1

        iRow += 1 : iCol = 1
        ' ------ Fill Data ----------------------------------------------------------------------------
        dr = ds.Tables(6).Select("QRPOItemDtlRowID = '" & sQRPOItemDtlRowID & "'")


        For iLoop = 0 To dr.Length - 1
            iCol = 1
            iStyle = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 10, , True)
            iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Hair, BorderStyleValues.Hair)


            openXMLCommon.CreateCell(strName, Trim(dr(iLoop).Item("DefectDescription")), iCol, iRow, 10, , iStyle)

            iStyle = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Numeric0, 10, , True)
            iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Hair, BorderStyleValues.Hair)

            iCol += 1
            If Val(dr(iLoop).Item("CriticalDefect")) > 0 Then
                openXMLCommon.CreateCell(strName, Val(dr(iLoop).Item("CriticalDefect")), iCol, iRow, 10, "N", iStyle)
            Else
                openXMLCommon.CreateBlankCell(strName, iCol, iRow, iCol, iRow, 10, iStyle)
            End If

            iCol += 1
            If Val(dr(iLoop).Item("MajorDefect")) > 0 Then
                openXMLCommon.CreateCell(strName, Val(dr(iLoop).Item("MajorDefect")), iCol, iRow, 10, "N", iStyle)
            Else
                openXMLCommon.CreateBlankCell(strName, iCol, iRow, iCol, iRow, 10, iStyle)
            End If

            iCol += 1
            If Val(dr(iLoop).Item("MinorDefect")) > 0 Then
                openXMLCommon.CreateCell(strName, Val(dr(iLoop).Item("MinorDefect")), iCol, iRow, 10, "N", iStyle)
            Else
                openXMLCommon.CreateBlankCell(strName, iCol, iRow, iCol, iRow, 10, iStyle)
            End If

            iCol += 1
            If Val(dr(iLoop).Item("Total")) > 0 Then
                openXMLCommon.CreateCell(strName, Val(dr(iLoop).Item("Total")), iCol, iRow, 10, "N", iStyle) : iCol += 1
            Else
                openXMLCommon.CreateBlankCell(strName, iCol, iRow, iCol, iRow, 10, iStyle)
            End If

            iRow += 1
        Next
        ' ---------------------------------------------------------------------------------------------

        If iLoop < iMin Then
            For iLoop = 0 To iMin - iLoop - 1
                iCol = 1
                iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Hair, _
                                                                IIf(iLoop = (iMin - iLoop - 1), BorderStyleValues.Thin, BorderStyleValues.Hair))
                openXMLCommon.CreateCell(strName, "", iCol, iRow, 10, "N", iStyle) : iCol += 1
                openXMLCommon.CreateCell(strName, "", iCol, iRow, 10, "N", iStyle) : iCol += 1
                openXMLCommon.CreateCell(strName, "", iCol, iRow, 10, "N", iStyle) : iCol += 1
                openXMLCommon.CreateCell(strName, "", iCol, iRow, 10, "N", iStyle) : iCol += 1
                openXMLCommon.CreateCell(strName, "", iCol, iRow, 10, "N", iStyle) : iCol += 1

                iRow += 1
            Next
        End If

        iStyle = openXMLCommon.GenerateBorderStyleByStyleID(iStyle, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Hair, BorderStyleValues.Thin)
        openXMLCommon.SetCellStyle(strName, iStyle, 1, iRow)
        openXMLCommon.SetCellStyle(strName, iStyle, 2, iRow)
        openXMLCommon.SetCellStyle(strName, iStyle, 3, iRow)
        openXMLCommon.SetCellStyle(strName, iStyle, 4, iRow)
        openXMLCommon.SetCellStyle(strName, iStyle, 5, iRow)

        openXMLCommon.SaveExcelFile(strName)

        Return True
    End Function



#End Region

#End Region
End Class
