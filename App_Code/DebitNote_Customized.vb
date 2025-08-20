Imports Microsoft.VisualBasic

Public Class DebitNote_Customized
    Private RepPDfView As PDFReportFunction
    Public CommonFxn As CommonLayer.Common

    Dim ExcelObj As Excel.Application
    Dim wb As Object
    Dim ws As Object
    Dim wbook As Excel.Workbook
    Dim ws1 As Excel.Worksheet

    Private ds As DataSet
    Dim dtColumn As DataTable

    Dim strDNHdrID, sOrderBy, strValue, strValue2, DuplicatePONo, DuplicateLastPONo, DuplicateComm As String
    Dim intRow, intCol, intColCount, intDNAmtColumn As Integer
    Dim blnIsPODetails As Boolean
    Public Sub New(ByVal obj As PDFReportFunction, ByVal objCommon As CommonLayer.Common, ByVal DNHdrID As String)
        RepPDfView = obj
        strDNHdrID = DNHdrID
        CommonFxn = objCommon
        ' ------ Load Columns ---------------------------------------------
        sOrderBy = ""
        dtColumn = RepPDfView.FrontObject.GetUserColumn(RepPDfView.strRptType, sOrderBy)
        blnIsPODetails = dtColumn.Select("IsDefault < 1").Length > 0
        intColCount = dtColumn.Rows.Count + 1
        If intColCount < 5 Then intColCount = 5
        ' -----------------------------------------------------------------

        GenerateReport()

    End Sub

    Private Sub GenerateReport()
        ' ------ Load Data ------------------------------------------------
        LoadData()
        If IsNothing(ds) Then Exit Sub
        If ds.Tables.Count < 2 Then Exit Sub
        If ds.Tables(0).Rows.Count < 1 Then Exit Sub
        ' -----------------------------------------------------------------

        ' ------ Initialize Excel Workbook --------------------------------
        MakeExcelFile()
        ' -----------------------------------------------------------------

        ' ------ Populate Header ------------------------------------------
        PopulateHeader()
        PopulateColumnHeading()
        ' -----------------------------------------------------------------

        ' ------ Populate Data --------------------------------------------
        Dim intLoop As Integer
        Dim dblTDNAmount As Double
        dblTDNAmount = 0
        For intLoop = 0 To ds.Tables(1).Rows.Count - 1
            dblTDNAmount += Val(ds.Tables(1).Rows(intLoop).Item("Commission_Value"))
            PopulateRowData(ds.Tables(1).Rows(intLoop), intLoop + 1)
        Next
        ' -----------------------------------------------------------------

        ' ------ Populate Footer ------------------------------------------
        PopulateTotalRow(dblTDNAmount)
        PopulateFooter()
        ' -----------------------------------------------------------------

        wbook.Save()
        wbook.Close()
        ExcelObj.Quit()
        ' -----------------------------------------------------------------

    End Sub


#Region " Generate Report Data "
    Private Sub MakeExcelFile()
        Dim strPath, strFile As String

        strPath = RepPDfView.CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "Temp\"
        strFile = "Commission_Note_" & strDNHdrID & "_" & Format(Now, "yyyyMMddhhmmss") & ".xls"
        RepPDfView.ReportName = strFile

        ExcelObj = New Excel.Application
        wb = ExcelObj.Workbooks.Open(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "Temp\template.xls")
        '' wb = ExcelObj.Workbooks.Add
        ws = wb.Worksheets(1)

        Dim sFile As New SaveFile(CommonFxn)
        sFile.SaveExcelFile(wb, CommonFxn.DBValues("ServerUserName"), CommonFxn.DBValues("ServerPassword"), CommonFxn.DBValues("ServerDomain"), strFile)
        'This change done on 24-Aug-2011 to generate Excel in MS Office 2003 if '0' and MS Office 2007 if '1'
        'Dim str As Object
        'str = RepPDfView.CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~11")
        'If Val(str) < 1 Then
        '    wb.SaveAs(strPath & strFile)   ' Excel.XlFileFormat.xlExcel8()
        'Else
        '    wb.SaveAs(strPath & strFile, 56)   ' Excel.XlFileFormat.xlExcel8()
        'End If


        wbook = ExcelObj.Workbooks.Open(strPath & strFile)
        '' ExcelObj.Visible = True

    End Sub
    Private Sub PopulateHeader()
        ' ------ Populate Row Company Name & Address ----------------------
        strValue = Trim(ds.Tables(0).Rows(0).Item("CompanyName"))
        PopulateCell(strValue, 1, 1, , intColCount, False, True, 12, -4108, 1)

        strValue = Trim(ds.Tables(0).Rows(0).Item("CompanyAddress"))
        PopulateCell(strValue, 2, 1, , intColCount, True, False, 11, -4108, 1)
        wbook.Application.Rows("2:2").RowHeight = 45
        ' -----------------------------------------------------------------

        ' ------ Populate Row 1 -------------------------------------------
        strValue = Trim(ds.Tables(0).Rows(0).Item("AssoName"))
        PopulateCell(strValue, 3, 1, , intColCount - 3, False, True, 12, 1, 1)

        strValue = "INV#: " & Trim(ds.Tables(0).Rows(0).Item("DNNo"))
        PopulateCell(strValue, 3, intColCount - 2, , intColCount, False, True, 11, -4152, 1)
        ' -----------------------------------------------------------------

        ' ------ Populate Row 2 -------------------------------------------
        strValue = Trim(ds.Tables(0).Rows(0).Item("AssoAddress"))
        PopulateCell(strValue, 4, 1, , intColCount - 3, True, True, 10, 1, 1)
        wbook.Application.Rows("4:4").RowHeight = 30

        strValue = "Date: " & RepPDfView.CommonFxn.DateCheck.DateToString(ds.Tables(0).Rows(0).Item("DNDt"), 1, True, True)
        PopulateCell(strValue, 4, intColCount - 2, , intColCount, True, True, 10, -4152, 1)
        ' -----------------------------------------------------------------

        ' ------ Populate Row 3 & 4 ---------------------------------------
        intRow = 5 : PopulateCell("ATTN:", 5, 1, , , False, True, 11, 1, 1)
        strValue = Trim(ds.Tables(0).Rows(0).Item("AssoContactName"))
        If Trim(strValue) <> "" Then
            PopulateCell(strValue, intRow, 2, , intColCount - 3, False, True, 11, 1, 1)
            intRow += 1
        End If
        strValue = Trim(ds.Tables(0).Rows(0).Item("DepartmentName"))
        If Trim(strValue) <> "" Then
            PopulateCell(strValue, intRow, 2, , intColCount - 3, False, True, 10, 1, 1)
            intRow += 1
        End If
        ' -----------------------------------------------------------------
    End Sub
    Private Sub PopulateColumnHeading()
        Dim iCol As Integer

        'intRow += 1
        intDNAmtColumn = -1

        PopulateCell("Sr. No.", intRow, 1, intRow + 1, , True, True, 10, -4108, -4108)

        For iCol = 0 To dtColumn.Rows.Count - 1
            If Trim(LCase(dtColumn.Rows(iCol).Item("FieldName"))) = "commission_value" Then
                intDNAmtColumn = iCol + 1
                strValue = "Amount"
                PopulateCell(strValue, intRow, iCol + 2, , , True, True, 10, -4108, -4108)

                strValue = ""
                strValue2 = Trim(ds.Tables(0).Rows(0).Item("CurrencyName"))
                If Trim(strValue2) <> "" Then strValue &= " In " & strValue2

                strValue2 = Trim(ds.Tables(0).Rows(0).Item("Commission_Page"))
                If Trim(strValue2) <> "" Then strValue &= " " & strValue2
                PopulateCell(strValue, intRow + 1, iCol + 2, , , True, True, 8, -4108, -4108)

            Else
                strValue = Replace(dtColumn.Rows(iCol).Item("ColumnName"), "_", " ")
                PopulateCell(strValue, intRow, iCol + 2, intRow + 1, , True, True, 10, -4108, -4108)
            End If

        Next
        PutBorder(intRow, 1, intRow + 1, dtColumn.Rows.Count + 1, 2, 2, 2, 2, 2, 1)
        intRow += 2
    End Sub
    Private Sub PopulateRowData(ByVal drInv As DataRow, ByVal iSr As Integer)

        Dim drPO() As DataRow
        drPO = ds.Tables(2).Select("_h_InvHdrID = '" & Trim(drInv.Item("_h_InvHdrID")) & "' ")

        Dim iLoop, iCol, iRowCount, iStartRow As Integer
        Dim strRowValue As String

        iStartRow = intRow
        iRowCount = IIf(blnIsPODetails And drPO.Length > 0, drPO.Length, 1)

        For iLoop = 0 To iRowCount - 1
            strRowValue = ""
            If iLoop = 0 Then PopulateCell(Format(iSr, "0"), intRow, 1, , , False, False, 10, 1, 1)
            For iCol = 0 To dtColumn.Rows.Count - 1
                strValue = ""
                If Val(dtColumn.Rows(iCol).Item("IsDefault")) > 0 Then
                    If iLoop = 0 Then strValue = GetCellValueString(drInv, dtColumn.Rows(iCol))
                ElseIf iLoop < drPO.Length Then
                    strValue = GetCellValueString(drPO(iLoop), dtColumn.Rows(iCol))
                End If
                strRowValue &= strValue
                '' wbook.Application.Cells(intRow, iCol + 1) = strValue
                PopulateCell(strValue, intRow, iCol + 2, , , False, False, 10, 1, 1)
            Next
            If Trim(strRowValue) <> "" Then intRow += 1
        Next

        PutBorder(iStartRow, 1, intRow - 1, dtColumn.Rows.Count + 1, 2, 2, 2, 2, 2, 1)
    End Sub
    Private Function GetCellValueString(ByVal dataRow As DataRow, ByVal configRow As DataRow) As String
        Dim intFieldPrecision As Integer
        Dim strNumberFormat, strFieldName, strFieldType As String

        GetCellValueString = ""
        'DuplicateLastPONo = 0

        strFieldName = configRow.Item("FieldName")
        strFieldType = configRow.Item("FieldType")
        intFieldPrecision = configRow.Item("FieldPrecision")
        Try

            If IsDBNull(dataRow.Item(strFieldName)) Then
                GetCellValueString = ""
            Else
                If strFieldType = "D" Then
                    GetCellValueString = RepPDfView.CommonFxn.DateCheck.DateToString(dataRow.Item(strFieldName), RepPDfView.intDtFormat, True, False)
                ElseIf strFieldType = "W" Then
                    GetCellValueString = Format(dataRow.Item(strFieldName), "ddd")
                ElseIf strFieldType = "N" Then
                    If (strFieldName <> "Commission_Page") Then
                        strNumberFormat = "##,##0" & IIf(intFieldPrecision > 0, "." & Replace(Space(intFieldPrecision), " ", "0"), "")
                        GetCellValueString = Format(dataRow.Item(strFieldName), strNumberFormat)
                    ElseIf (strFieldName = "Commission_Page") Then
                        strNumberFormat = "##,##0" & IIf(intFieldPrecision > 0, "." & Replace(Space(intFieldPrecision), " ", "0"), "")
                        If DuplicateLastPONo <> DuplicatePONo Then
                            GetCellValueString = Format(dataRow.Item(strFieldName), strNumberFormat)
                            DuplicateComm = GetCellValueString
                        Else
                            GetCellValueString = ""
                            DuplicateComm = GetCellValueString
                        End If
                    End If
                    'ElseIf strFieldType = "I" Then
                    '    If Trim(dataRow.Item(strFieldName)) <> "" Then        ' Export to Excel
                    '        GetCellValueString = RepPDfView.CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & Replace(Trim(dataRow.Item(strFieldName)), "/", "!~|")
                    '    Else
                    '        GetCellValueString = "&nbsp;"
                    '    End If

                ElseIf strFieldType = "Z" And intFieldPrecision > 0 Then
                    GetCellValueString = RepPDfView.FrontObject.removeZeros(dataRow.Item(strFieldName), intFieldPrecision)
                Else
                    GetCellValueString = Trim(dataRow.Item(strFieldName))
                    If (strFieldName = "Customer_PO_No") Then
                        If (DuplicatePONo = GetCellValueString) Then
                            GetCellValueString = ""
                            DuplicateLastPONo = DuplicatePONo
                        Else
                            DuplicatePONo = GetCellValueString
                        End If
                    End If
                End If
            End If
        Catch ex As Exception
            GetCellValueString = "Error: " & ex.Message
        End Try
    End Function

    Private Sub PopulateTotalRow(ByVal dblTDNAmount As Double)
        If intDNAmtColumn >= 0 Then
            strValue = "TOTAL"
            strValue2 = Trim(ds.Tables(0).Rows(0).Item("CurrencyName"))
            If Trim(strValue2) <> "" Then strValue &= " in " & strValue2
            PopulateCell(strValue, intRow, intDNAmtColumn, , , False, True, 10, -4152, 1)

            strValue = Format(dblTDNAmount, "##,##0.00")
            PopulateCell(strValue, intRow, intDNAmtColumn + 1, , , False, True, 10, -4152, 1)

            PutBorder(intRow, 1, , dtColumn.Rows.Count + 1, 2, 2, 2, 2, 2, 1)
            intRow += 1
        End If

        strValue = RepPDfView.FrontObject.AmountToWords(dblTDNAmount.ToString())
        If Trim(strValue) = "" Then Exit Sub

        strValue2 = Trim(ds.Tables(0).Rows(0).Item("CurrencyName"))
        If Trim(strValue2) <> "" And Trim(strValue) <> "" Then
            strValue = strValue2 & " " & strValue
        End If

        If intDNAmtColumn < 0 Then
            strValue = "TOTAL: " & Trim(ds.Tables(0).Rows(0).Item("CurrencyName")) & Format(dblTDNAmount, "##,##0.00") _
                & " (i.e., " & UCase(strValue) & " ONLY)"
        Else : strValue = "(TOTAL " & UCase(strValue) & " ONLY)"
        End If

        PopulateCell(strValue, intRow, 1, , intColCount, True, True, 10, 1, 1)
        intRow += 1
    End Sub
    Private Sub PopulateFooter()

        intRow += 1
        ' ------ Populate Payment Details ---------------------------------
        PopulateCell("PAYMENT DETAILS:", intRow, 1, , intColCount - 3, False, True, 11, 1, 1)
        intRow += 1

        strValue = Trim(ds.Tables(0).Rows(0).Item("PaymentDetails"))
        PopulateCell(strValue, intRow, 1, , intColCount - 3, True, False, 10, 1, 1)
        wbook.Application.Rows(intRow & ":" & intRow).RowHeight = 30
        intRow += 1
        ' -----------------------------------------------------------------

        ' ------ Populate Signature ---------------------------------------
        PopulateCell("SIGNED:", intRow, intColCount - 2, , , False, False, 10, 1, 1)
        intRow += 1
        ' -----------------------------------------------------------------
    End Sub
#End Region

#Region " Excel Related Functions "
    Private Sub PopulateCell(ByVal sVal As String, ByVal iRow As Integer, ByVal iCol As Integer, _
            Optional ByVal iRow2 As Integer = 0, Optional ByVal iCol2 As Integer = 0, _
            Optional ByVal bWrap As Boolean = False, Optional ByVal bBold As Boolean = False, _
            Optional ByVal iFontSize As Int16 = 9, Optional ByVal iHAlign As Int16 = 1, Optional ByVal iVAlign As Int16 = 1)

        If iRow2 < 1 Then iRow2 = iRow
        If iCol2 < 1 Then iCol2 = iCol
        wbook.Application.Cells(iRow, iCol) = Replace(sVal, Chr(13), Chr(10))
        wbook.Application.Range(Chr(64 + iCol) & iRow & ":" & Chr(64 + iCol2) & iRow2).Select()
        With wbook.Application.Selection
            .HorizontalAlignment = iHAlign
            .VerticalAlignment = iVAlign
            .Orientation = 0
            .AddIndent = False
            .ShrinkToFit = False
            .MergeCells = True
            .WrapText = bWrap
        End With

        With wbook.Application.Selection.Font
            .Name = "Arial"
            If bBold Then .FontStyle = "Bold"
            .Size = iFontSize
            .Strikethrough = False
            .Superscript = False
            .Subscript = False
            .OutlineFont = False
            .Shadow = False
        End With
    End Sub
    Private Sub PutBorder(ByVal iRow As Integer, ByVal iCol As Integer, _
                Optional ByVal iRow2 As Integer = 0, Optional ByVal iCol2 As Integer = 0, _
                Optional ByVal iBorderLeft As Int16 = -1, Optional ByVal iBorderTop As Int16 = -1, _
                Optional ByVal iBorderBottom As Int16 = -1, Optional ByVal iBorderRight As Int16 = -1, _
                Optional ByVal iInsideVertical As Int16 = -1, Optional ByVal iInsideHorizontal As Int16 = -1)

        If iRow2 < 1 Then iRow2 = iRow
        If iCol2 < 1 Then iCol2 = iCol

        wbook.Application.Range(Chr(64 + iCol) & iRow & ":" & Chr(64 + iCol2) & iRow2).Select()

        PutOneBorder(5, 0)                  '' xlDiagonalDown
        PutOneBorder(6, 0)                  '' xlDiagonalUp
        PutOneBorder(7, iBorderLeft)            '' xlEdgeLeft
        PutOneBorder(8, iBorderTop)             '' xlEdgeTop
        PutOneBorder(9, iBorderBottom)          '' xlEdgeBottom
        PutOneBorder(10, iBorderRight)          '' xlEdgeRight
        PutOneBorder(11, iInsideVertical)       '' xlInsideVertical
        PutOneBorder(12, iInsideHorizontal)     '' xlInsideHorizontal


    End Sub
    Private Sub PutOneBorder(ByVal iBorder As Int16, ByVal iWeight As Int16)
        ''  5 - xlDiagonalDown
        ''  6 - xlDiagonalUp
        ''  7 - xlEdgeLeft
        ''  8 - xlEdgeTop
        ''  9 - xlEdgeBottom
        '' 10 - xlEdgeRight
        '' 11 - xlInsideVertical
        '' 12 - xlInsideHorizontal

        If iWeight < 0 Then Exit Sub

        If iWeight < 1 Then
            wbook.Application.Selection.Borders(iBorder).LineStyle = -4142
            Exit Sub
        End If

        If Val(RepPDfView.CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~11")) < 1 Then
            With wbook.Application.Selection.Borders(iBorder)
                '.LineStyle = 1
                '.ColorIndex = RGB(0, 0, 0)
                '.TintAndShade = 0
                .Weight = iWeight ' Excel.XlFileFormat.xlExcel8()
            End With
        Else
            With wbook.Application.Selection.Borders(iBorder)
                .LineStyle = 1
                .ColorIndex = RGB(0, 0, 0)
                .TintAndShade = 0
                .Weight = iWeight  ' Excel.XlFileFormat.xlExcel8()
            End With
        End If

    End Sub
#End Region

#Region " Load Data "
    Private Sub LoadData()
        Dim strQuery As String

        ' ====== Load Data =================================================================================
        ' ------ Load Commission Note Header ------------------------------
        strQuery = " Select DNHdr.pRowID As HeaderID, DNHdr.DNNo, DNHdr.DNRefNo, DNHdr.DNDt, " & _
            " DNHdr.DNDueDt, DNHdr.DNAmount, DNHdr.DNRemarks, DNHdr.AutoCompute,  " & _
            " DNHdr.AssociateTypeID, sys.SubDescr As AssociateTypeName, " & _
            " " & _
            " ISNULL(DNHdr.AssoID,'') As AssoID, " & _
            " AssoName = (CASE WHEN ISNULL(DNHdr.AssoAddressID,'') <> '' THEN ISNULL(gdBilltoAddr.DisplayName,'') ELSE ISNULL(gdAsso.DisplayName,'') END) , " & _
            " AssoAddress = (CASE WHEN ISNULL(DNHdr.AssoAddressID,'') <> '' THEN ISNULL(gdBilltoAddr.Address,'') ELSE ISNULL(gdAssoAddr.Address,'') END) , " & _
            " AssoCity = (CASE WHEN ISNULL(DNHdr.AssoAddressID,'') <> '' THEN ISNULL(gdBilltoAddr.City,'') ELSE ISNULL(gdAssoAddr.City,'') END) , " & _
            " AssoZip = (CASE WHEN ISNULL(DNHdr.AssoAddressID,'') <> '' THEN ISNULL(gdBilltoAddr.Zip,'') ELSE ISNULL(gdAssoAddr.Zip,'') END) , " & _
            " AssoState = (CASE WHEN ISNULL(DNHdr.AssoAddressID,'') <> '' THEN ISNULL(gdBilltoAddr.State,'') ELSE ISNULL(gdAssoAddr.State,'') END) , " & _
            " AssoCountryID = (CASE WHEN ISNULL(DNHdr.AssoAddressID,'') <> '' THEN ISNULL(gdBilltoAddr.CountryID,'') ELSE ISNULL(gdAssoAddr.CountryID,'') END) , " & _
            " AssoCountryDescr = (CASE WHEN ISNULL(DNHdr.AssoAddressID,'') <> '' THEN ISNULL(gdBilltoCountry.MainDescr,'') ELSE ISNULL(gdAssoAddrCountry.MainDescr,'') END) , " & _
            " AssoCountryCode = (CASE WHEN ISNULL(DNHdr.AssoAddressID,'') <> '' THEN ISNULL(gdBilltoAddr.CountryCode,'') ELSE ISNULL(gdAssoAddr.CountryCode,'') END) , " & _
            " AssoCityCode = (CASE WHEN ISNULL(DNHdr.AssoAddressID,'') <> '' THEN ISNULL(gdBilltoAddr.CityCode,'') ELSE ISNULL(gdAssoAddr.CityCode,'') END) , " & _
            " AssoPhoneNo1 = (CASE WHEN ISNULL(DNHdr.AssoAddressID,'') <> '' THEN ISNULL(gdBilltoAddr.PhoneNo1,'') ELSE ISNULL(gdAssoAddr.PhoneNo1,'') END) , " & _
            " AssoPhoneNo2 = (CASE WHEN ISNULL(DNHdr.AssoAddressID,'') <> '' THEN ISNULL(gdBilltoAddr.PhoneNo2,'') ELSE ISNULL(gdAssoAddr.PhoneNo2,'') END) , " & _
            " AssoPhoneNo3 = (CASE WHEN ISNULL(DNHdr.AssoAddressID,'') <> '' THEN ISNULL(gdBilltoAddr.PhoneNo3,'') ELSE ISNULL(gdAssoAddr.PhoneNo3,'') END) , " & _
            " AssoFax = (CASE WHEN ISNULL(DNHdr.AssoAddressID,'') <> '' THEN ISNULL(gdBilltoAddr.Fax,'') ELSE ISNULL(gdAssoAddr.Fax,'') END) , " & _
            " AssoEmail = (CASE WHEN ISNULL(DNHdr.AssoAddressID,'') <> '' THEN ISNULL(gdBilltoAddr.Email,'') ELSE ISNULL(gdAssoAddr.Email,'') END) , " & _
            " AssoWebURL = (CASE WHEN ISNULL(DNHdr.AssoAddressID,'') <> '' THEN ISNULL(gdBilltoAddr.WebURL,'') ELSE ISNULL(gdAssoAddr.WebURL,'') END) , " & _
            " " & _
            " ISNULL(DNHdr.CompanyID,'') As CompanyID, " & _
            " CompanyName = (Case ISNULL(gdCompany.Name,'') When '' Then ISNULL(gdCompany.DisplayName,'') Else ISNULL(gdCompany.Name,'') End), " & _
            " ISNULL(gdCompanyAddr.Address,'') As CompanyAddress, ISNULL(gdCompanyAddr.City,'') As CompanyCity, " & _
            " ISNULL(gdCompanyAddr.Zip,'') As CompanyZip, ISNULL(gdCompanyAddr.State,'') As CompanyState, " & _
            " ISNULL(gdCompanyAddr.CountryID,'') As CompanyCountryID, ISNULL(gdCompanyAddrCountry.MainDescr,'') As CompanyCountryDescr, " & _
            " ISNULL(gdCompanyAddr.CountryCode,'') As CompanyCountryCode, ISNULL(gdCompanyAddr.CityCode,'') As CompanyCityCode, " & _
            " ISNULL(gdCompanyAddr.PhoneNo1,'') As CompanyPhoneNo1, ISNULL(gdCompanyAddr.PhoneNo2,'') As CompanyPhoneNo2, ISNULL(gdCompanyAddr.PhoneNo3,'') As CompanyPhoneNo3, " & _
            " ISNULL(gdCompanyAddr.Fax,'') As CompanyFax, ISNULL(gdCompanyAddr.Email,'') As CompanyEmail, ISNULL(gdCompanyAddr.WebURL,'') As CompanyWebURL, " & _
            " " & _
            " ISNULL(DNHdr.BankID,'') As BankID, Convert(varchar(max), '') As BankAddress, " & _
            " BankName = (Case ISNULL(gdBankAddr.Name,'') When '' Then ISNULL(gdBankAddr.DisplayName,'') Else ISNULL(gdBankAddr.Name,'') End), " & _
            " ISNULL(gdBankAddr.Address,'') As BankAddress, ISNULL(gdBankAddr.City,'') As BankCity, " & _
            " ISNULL(gdBankAddr.Zip,'') As BankZip, ISNULL(gdBankAddr.State,'') As BankState, " & _
            " ISNULL(gdBankAddr.CountryID,'') As BankCountryID, ISNULL(gdBankAddrCountry.MainDescr,'') As BankCountryDescr, " & _
            " ISNULL(gdBankAddr.CountryCode,'') As BankCountryCode, ISNULL(gdBankAddr.CityCode,'') As BankCityCode, " & _
            " ISNULL(gdBankAddr.PhoneNo1,'') As BankPhoneNo1, ISNULL(gdBankAddr.PhoneNo2,'') As BankPhoneNo2, ISNULL(gdBankAddr.PhoneNo3,'') As BankPhoneNo3, " & _
            " ISNULL(gdBankAddr.Fax,'') As BankFax, ISNULL(gdBankAddr.Email,'') As BankEmail, ISNULL(gdBankAddr.WebURL,'') As BankWebURL, " & _
            " ISNULL(gdBankAddr.chrVal1,'') As BankAccountNo, ISNULL(gdBankAddr.chrVal2,'') As BankSwiftCode, ISNULL(gdBankAddr.chrVal3,'') As BankTelexNo, " & _
            " " & _
            " ISNULL(DNHdr.DepartmentID,'') as DepartmentID, ISNULL(gdDept.MainDescr,'') As DepartmentName, " & _
            " ISNULL(DNHdr.AssoContactID,'') As AssoContactID, " & _
            " AssoContactName = (Case ISNULL(gdAssoContact.Name,'') When '' Then ISNULL(gdAssoContact.DisplayName,'') Else ISNULL(gdAssoContact.Name,'') End), " & _
            " ISNULL(DNHdr.CurrencyID,'') as CurrencyID, " & _
            " CurrencyName = (Case ISNULL(gdCurr.Abbrv,'') When '' Then ISNULL(gdCurr.MainDescr,'') Else ISNULL(gdCurr.Abbrv,'') End), " & _
            " " & _
            " DateAdd(ss,1, DNHdr.recAddDt) As recAddDt,  DateAdd(ss,1, DNHdr.recDt) As recDt,  " & _
            " ISNULL(um.UserName,'') As recUserName, DNHdr.Status, " & _
            " Convert(varchar(max), '') As Commission_Page, Convert(varchar(max), '') As PaymentDetails " & _
            " " & _
            " From DNHdr " & _
            " Inner Join sysData22 sys on sys.GenID='31' And sys.MainID='10' And sys.SubID = DNHdr.AssociateTypeID  " & _
            " Inner Join AssoHeader gdAsso On gdAsso.pRowID = DNHdr.AssoID   " & _
            " Left join AssoAddress gdAssoAddr on gdAssoAddr.AssoID = gdAsso.pRowID and gdAssoAddr.AddrType='01'  " & _
            " Left join GenMst gdAssoAddrCountry on gdAssoAddrCountry.pGenRowID = gdAssoAddr.CountryID " & _
            " Left join AssoAddress gdBilltoAddr on gdBilltoAddr.pRowID = DNHdr.AssoAddressID  " & _
            " Left join GenMst gdBilltoCountry on gdBilltoCountry.pGenRowID = gdBilltoAddr.CountryID " & _
            " Left join AssoDepartment gdAssoDepartment on gdAssoDepartment.pRowID = DNHdr.DepartmentID " & _
            " Left join GenMst gdDept on gdDept.pGenRowID = gdAssoDepartment.DeptID " & _
            " Left join AssoContact gdAssoContact on gdAssoContact.pRowID = DNHdr.AssoContactID " & _
            " " & _
            " Left Join AssoHeader gdCompany on gdCompany.pRowID = DNHdr.CompanyID  " & _
            " Left Join AssoAddress gdCompanyAddr on gdCompanyAddr.AddrType = '01' And gdCompanyAddr.AssoID = gdCompany.pRowID " & _
            " Left Join GenMst gdCompanyAddrCountry on gdCompanyAddrCountry.pGenRowID = gdCompanyAddr.CountryID  " & _
            " " & _
            " Left Join AssoAddress gdBankAddr on gdBankAddr.AddrType = '35' And gdBankAddr.pRowID = DNHdr.BankID  " & _
            " Left Join GenMst gdBankAddrCountry on gdBankAddrCountry.pGenRowID = gdBankAddr.CountryID  " & _
            " " & _
            " Left Join GenMst gdCurr on gdCurr.pGenRowID=DNHdr.CurrencyID and gdCurr.GenID='180'  " & _
            " Left Join UserMaster um On um.pUserID = DNHdr.recUser  " & _
            " Where DNHdr.pRowID = '" & Trim(strDNHdrID) & "' "
        ' -----------------------------------------------------------------

        ' ------ Load Invoice Details -------------------------------------
        strQuery &= "         " & Chr(253) & " " & _
            " Select DNDtl.InvHdrID As _h_InvHdrID, iHdr.InvNo As Invoice_Number, iHdr.InvDt As Invoice_Date, vAWB.AWBNo As BL_Or_AWB_Number, vAWB.AWBDate As BL_Or_AWB_Date, " & _
            "       vAWB.HAWBNo As Master_BL_Number, dbo.GetContainerStringFromInvoice(dn.InvHdrID) As Container_Number, " & _
            "       vsl.VesselDescr As Vessel_Name, vsl.ETD As Vessel_ETD, " & _
            "       iHdr.vGoodsValue As Total_Invoice_Net_Value, iHdr.vInvoiceValue As Invoice_Value, DNDtl.DNAmount As Commission_Value, " & _
            "       " & _
            "       Party_Name = (Case ISNULL(gdAsso2.Name,'') When '' Then ISNULL(gdAsso2.DisplayName,'') Else ISNULL(gdAsso2.Name,'') End), " & _
            "       Currency_ = (Case ISNULL(gdCurr.Abbrv,'') When '' Then ISNULL(gdCurr.MainDescr,'') Else ISNULL(gdCurr.Abbrv,'') End), " & _
            "       Ship_To = (Case ISNULL(gdShipToAddr.Name,'') When '' Then ISNULL(gdShipToAddr.DisplayName,'') Else ISNULL(gdShipToAddr.Name,'') End), " & _
            "       ISNULL(gdPortD.MainDescr,'') As Port_of_Discharge, " & _
            "       " & _
            "       Convert(varchar(100), '') As Customer_PO_No, Convert(varchar(100), '') As Customer_Department, " & _
            "       Convert(varchar(100), '') As Customer_Item_Ref, Convert(Money,0) As Shipped_Qty, Convert(Money,0) As Price_Per_Unit, " & _
            "       Convert(Money,0) As Commission_Page " & _
            "       " & _
            " From DNDtl " & _
            " Inner Join DNHdr on DNHdr.pRowID = DNDtl.DNHdrID " & _
            " Inner Join DNInvoiceDtl dn on DNHdr.AssociateTypeID = dn.AssociateTypeID " & _
            "       And DNHdr.AssoID = dn.AssoID And DNDtl.InvHdrID = dn.InvHdrID " & _
            " Inner join InvoiceHdr iHdr on iHdr.pRowID = DNDtl.InvHdrID " & _
            " Inner join VesselAWBDtl vAWB on vAWB.pRowID = iHdr.AWBNo " & _
            " Inner Join VesselHeader vsl On vsl.pRowID = vAWB.VesselHdrID " & _
            " Inner Join sysData22 sys on sys.GenID='31' And sys.MainID='10' And sys.SubID = dn.AssociateTypeID  " & _
            " Inner Join AssoHeader gdAsso2 On gdAsso2.pRowID = dn.AssoID2 " & _
            " Left Join AssoAddress gdShipToAddr on gdShipToAddr.pRowID = iHdr.ShipTo " & _
            " Left Join GenMst gdCurr on gdCurr.pGenRowID = iHdr.CurrencyID " & _
            " Left Join GenMst gdPortD On gdPortD.pGenRowID = iHdr.PortofDischarge " & _
            " Where DNDtl.DNHdrID = '" & Trim(strDNHdrID) & "' "
        ' -----------------------------------------------------------------

        ' ------ Load Invoice - PO & Item Details -------------------------
        strQuery &= "         " & Chr(253) & " " & _
            " Select DNDtl.InvHdrID As _h_InvHdrID, " & _
            "       Customer_PO_No = (Case When ISNULL(POHdr.BuyerPONo,'') <> '' Then ISNULL(POHdr.BuyerPONo,'') " & _
            "                        + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END)  Else ISNULL(POHdr.IIPONo,'') End), " & _
            "       ISNULL(gdDept.MainDescr,'') As Customer_Department, " & _
            "       Customer_Item_Ref = (Case When ISNULL(POItemHdr.CustomerItemRef,'') <> '' Then ISNULL(POItemHdr.CustomerItemRef,'') Else ISNULL(im.ItemNo,'') End), " & _
            "       iDtl.ShippedQty As Shipped_Qty, iDtl.Price As Price_Per_Unit, " & _
            "       Commission_Page = (Case When Convert(int,DNHdr.AssociateTypeID) > 1 Then ISNULL(POItemHdr.CommissionVendorPage,0) Else ISNULL(POItemHdr.CommissionCustomerPage,0) End) " & _
            "       " & _
            " From DNDtl " & _
            " Inner Join DNHdr on DNHdr.pRowID = DNDtl.DNHdrID " & _
            " Inner join InvoiceHdr iHdr on iHdr.pRowID = DNDtl.InvHdrID " & _
            " Inner join InvoicePODtl iDtl on iDtl.InvHdrID = iHdr.pRowID " & _
            " Inner join POItemHdr on POItemHdr.pRowID = iDtl.POItemHdrID " & _
            " Inner join POHdr on POHdr.pRowID = POItemHdr.POID " & _
            " Left Join ItemMst im On im.pRowID = POItemHdr.ItemID " & _
            " Left Join AssoDepartment AssoDept on AssoDept.AssoID = DNHdr.AssoID and AssoDept.pRowID = POHdr.DeptID " & _
            " Left Join GenMst gdDept On gdDept.pGenRowID = AssoDept.DeptID  " & _
            " Where DNDtl.DNHdrID = '" & Trim(strDNHdrID) & "' Order by Customer_PO_No"
        ' -----------------------------------------------------------------
        ds = RepPDfView.CommonFxn.GetData(strQuery)
        ' ==================================================================================================

        ' ====== Populate Data ====================================================================================
        ' ------ Build Address --------------------------------------------
        ds.Tables(0).Rows(0).Item("CompanyAddress") = RepPDfView.FrontObject.BuildAddress(ds.Tables(0).Rows(0), "Company", True, True, , True)
        ds.Tables(0).Rows(0).Item("AssoAddress") = RepPDfView.FrontObject.BuildAddress(ds.Tables(0).Rows(0), "Asso", False, False, False, False, False)
        ds.Tables(0).Rows(0).Item("BankAddress") = RepPDfView.FrontObject.BuildAddress(ds.Tables(0).Rows(0), "Bank", False, False, False, False, False)
        ' -----------------------------------------------------------------

        ' ------ Build Commission %age Range ------------------------------
        Dim dblVal1, dblVal2 As Double
        dblVal1 = RepPDfView.FrontObject.ComputeDataTable(ds.Tables(2), "Min(Commission_Page)", "Commission_Page > 0")
        dblVal2 = RepPDfView.FrontObject.ComputeDataTable(ds.Tables(2), "Max(Commission_Page)", "Commission_Page > 0")
        If dblVal1 <> dblVal2 Then
            strValue = "@ " & dblVal1.ToString("0.##") & "% - " & dblVal2.ToString("0.##") & "%"
        ElseIf dblVal1 = dblVal2 And dblVal2 > 0 Then
            strValue = "@ " & dblVal2.ToString("0.##") & "%"
        Else : strValue = ""
        End If
        ds.Tables(0).Rows(0).Item("Commission_Page") = strValue
        ' -----------------------------------------------------------------

        ' ------ Build Payment Details ------------------------------------
        strValue = "KINDLY REMIT THIS AMOUNT TO OUR "
        strValue2 = Trim(ds.Tables(0).Rows(0).Item("BankAccountNo"))
        If Trim(strValue2) = "" Then strValue2 = Replace(Space(10), " ", "_")
        strValue &= "ACCOUNT No. " & strValue2 & " "

        strValue2 = Trim(ds.Tables(0).Rows(0).Item("BankName"))
        If Trim(strValue2) = "" Then strValue2 = Replace(Space(50), " ", "_")
        strValue &= "WITH THE " & strValue2 & ", "

        strValue2 = Trim(ds.Tables(0).Rows(0).Item("BankCity"))
        If Trim(strValue2) = "" Then strValue2 = Replace(Space(20), " ", "_")
        strValue &= strValue2 & " BRANCH, "

        strValue2 = Trim(ds.Tables(0).Rows(0).Item("CompanyName"))
        If Trim(strValue2) = "" Then strValue2 = Replace(Space(20), " ", "_")
        strValue &= "IN FAVOR OF " & Chr(34) & strValue2 & Chr(34) & " "

        strValue2 = Trim(ds.Tables(0).Rows(0).Item("BankSwiftCode"))
        If Trim(strValue2) = "" Then strValue2 = Replace(Space(10), " ", "_")
        strValue &= "SWIFT CODE No. " & Chr(34) & strValue2 & Chr(34) & " "

        strValue2 = Trim(ds.Tables(0).Rows(0).Item("BankTelexNo"))
        If Trim(strValue2) = "" Then strValue2 = Replace(Space(20), " ", "_")
        strValue &= "TELEX No. " & strValue2 & " "

        ds.Tables(0).Rows(0).Item("PaymentDetails") = strValue
        ' -----------------------------------------------------------------
    End Sub
#End Region

End Class
