Imports Microsoft.VisualBasic

Public Class DebitNote_CustomizedViaXML
    Private RepPDfView As PDFReportFunction
    Public CommonFxn As CommonLayer.Common
    Public CommonXML As XMLCommon

    Private ds As DataSet
    Dim dtColumn As DataTable
    Dim sFileContent As StringBuilder
    Dim strFilePath, strFileName, strRedirectPath As String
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
        CommonXML = New XMLCommon
        sFileContent = New StringBuilder
        ' -----------------------------------------------------------------

        ' ------ Initialize Excel Workbook --------------------------------
        sFileContent = CommonXML.StartWorkbook(sFileContent, "", "System")
        ' -----------------------------------------------------------------
        ' ------ Initialize Styles ----------------------------------------
        sFileContent = CommonXML.StartStyle(sFileContent)
        sFileContent = CommonXML.CreateNewStyle(sFileContent, "L1L", "FRHDRL", True, "Calibri", "Swiss", "12", "#000000", True, False, "", "0", False, "Left", "Top", "", "", False, False, False, False)
        sFileContent = CommonXML.CreateNewStyle(sFileContent, "L1C", "FRHDRC", True, "Calibri", "Swiss", "12", "#000000", True, False, "", "0", True, "Center", "Top", "", "", False, False, False, False)
        sFileContent = CommonXML.CreateNewStyle(sFileContent, "L1R", "FRHDRR", True, "Calibri", "Swiss", "12", "#000000", True, False, "", "0", False, "Right", "Top", "", "", False, False, False, False)
        sFileContent = CommonXML.CreateNewStyle(sFileContent, "S1L", "FRHDRSL", True, "Calibri", "Swiss", "11", "#000000", True, False, "", "0", False, "Left", "Top", "", "", False, False, False, False)
        sFileContent = CommonXML.CreateNewStyle(sFileContent, "S1C", "FRHDRSC", True, "Calibri", "Swiss", "11", "#000000", True, False, "", "0", True, "Center", "Top", "", "", False, False, False, False)
        sFileContent = CommonXML.CreateNewStyle(sFileContent, "S1R", "FRHDRSR", True, "Calibri", "Swiss", "11", "#000000", True, False, "", "0", False, "Right", "Top", "", "", False, False, False, False)
        sFileContent = CommonXML.CreateNewStyle(sFileContent, "BH", "BLHDR", True, "Calibri", "Swiss", "12", "#000000", True, False, "", "0", False, "Left", "Top", "", "", False, True, False, True)
        sFileContent = CommonXML.CreateNewStyle(sFileContent, "NWH", "NWHDR", True, "Calibri", "Swiss", "12", "#000000", True, False, "", "0", False, "Left", "Top", "", "", True, True, True, True)
        sFileContent = CommonXML.CreateNewStyle(sFileContent, "NW", "NW", True, "Calibri", "Swiss", "11", "#000000", True, False, "", "0", False, "Left", "Top", "", "", True, True, True, True)
        sFileContent = CommonXML.CreateNewStyle(sFileContent, "NWB", "NWD", True, "Calibri", "Swiss", "11", "#000000", True, False, "", "0", False, "Left", "Top", "", "", True, True, True, True)
        sFileContent = CommonXML.CreateNewStyle(sFileContent, "BAB", "BAB", True, "Calibri", "Swiss", "11", "#000000", True, False, "", "0", True, "Left", "Top", "", "", True, True, True, True)
        sFileContent = CommonXML.CreateNewStyle(sFileContent, "BABR", "BABR", True, "Calibri", "Swiss", "11", "#000000", True, False, "", "0", True, "Right", "Top", "", "", True, True, True, True)
        sFileContent = CommonXML.CreateNewStyle(sFileContent, "BA", "BA", True, "Calibri", "Swiss", "11", "#000000", False, False, "", "0", True, "Left", "Top", "", "", True, True, True, True)
        sFileContent = CommonXML.CreateNewStyle(sFileContent, "NBP", "NBP", True, "Calibri", "Swiss", "11", "#000000", False, False, "", "0", True, "Left", "Top", "", "", False, False, False, False)
        sFileContent = CommonXML.CreateNewStyle(sFileContent, "DBlack", "DBlack", True, "Calibri", "Swiss", 11, "Black", False, False, "", 0, True, "Left", "Top", "White", "Medium Date", True, True, True, True)
        sFileContent = CommonXML.EndStyle(sFileContent)
        ' -----------------------------------------------------------------

        ' ------ Start Worksheet ------------------------------------------
        sFileContent = CommonXML.StartWorksheet(sFileContent, "", "")
        ' -----------------------------------------------------------------

        ' ------ Populate Header ------------------------------------------
        PopulateHeader()
        PopulateColumnHeading()
        ' -----------------------------------------------------------------
        '' ------ Populate Data --------------------------------------------
        Dim intLoop As Integer
        Dim dblTDNAmount As Double
        dblTDNAmount = 0
        For intLoop = 0 To ds.Tables(1).Rows.Count - 1
            dblTDNAmount += Val(ds.Tables(1).Rows(intLoop).Item("Commission_Value"))
            PopulateRowData(ds.Tables(1).Rows(intLoop), intLoop + 1)
        Next
        '' -----------------------------------------------------------------
        ' ------ Populate Footer ------------------------------------------
        PopulateTotalRow(dblTDNAmount)
        PopulateFooter()
        ' -----------------------------------------------------------------

        ' ------ End Worksheet --------------------------------------------
        sFileContent = CommonXML.EndWorkSheet(sFileContent, False, 1, 1)
        ' -----------------------------------------------------------------

        ' ------ End Excel Workbook ---------------------------------------
        sFileContent = CommonXML.EndWorkbook(sFileContent)
        ' -----------------------------------------------------------------

        ' ------ Create XML File ------------------------------------------
        strFilePath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "Temp/"
        strFileName = "Commission_Note_" & strDNHdrID & "_" & Format(Now, "yyyyMMddhhmmss") & ".xls"

        RepPDfView.ReportName = strFileName

        CommonXML.CreateXMLFile(strFileName, strFilePath, sFileContent.ToString())
        ' -----------------------------------------------------------------
    End Sub
#Region " Generate Report Data "

    Private Sub PopulateHeader()
        ' ------ Populate Row Company Name & Address ----------------------
        intColCount = intColCount - 1

        sFileContent = CommonXML.StartRows(sFileContent, 15)
        strValue = Trim(ds.Tables(0).Rows(0).Item("CompanyName"))
        sFileContent = CommonXML.AddCell(sFileContent, 0, strValue.ToUpper(), "C", "", "L1C", intColCount)
        sFileContent = CommonXML.EndRow(sFileContent)

        sFileContent = CommonXML.StartRows(sFileContent, 30)
        strValue = Trim(ds.Tables(0).Rows(0).Item("CompanyAddress"))
        sFileContent = CommonXML.AddCell(sFileContent, 1, strValue, "C", "", "L1C", intColCount)
        sFileContent = CommonXML.EndRow(sFileContent)
        ' -----------------------------------------------------------------

        ' ------ Populate Row 1 -------------------------------------------
        sFileContent = CommonXML.StartRows(sFileContent, 15)
        strValue = Trim(ds.Tables(0).Rows(0).Item("AssoName"))
        sFileContent = CommonXML.AddCell(sFileContent, 0, strValue.ToUpper(), "C", "", "S1L", intColCount - 3)

        strValue = "INV#: " & Trim(ds.Tables(0).Rows(0).Item("DNNo"))
        sFileContent = CommonXML.AddCell(sFileContent, 0, strValue, "C", "", "S1L", 2)
        sFileContent = CommonXML.EndRow(sFileContent)
        ' -----------------------------------------------------------------

        ' ------ Populate Row 2 -------------------------------------------
        sFileContent = CommonXML.StartRows(sFileContent, 15)
        strValue = Trim(ds.Tables(0).Rows(0).Item("AssoAddress"))
        '        wbook.Application.Rows("4:4").RowHeight = 30
        sFileContent = CommonXML.AddCell(sFileContent, 0, strValue, "C", "", "S1L", intColCount - 3)

        strValue = "Date: " & RepPDfView.CommonFxn.DateCheck.DateToString(ds.Tables(0).Rows(0).Item("DNDt"), 1, True, True)
        sFileContent = CommonXML.AddCell(sFileContent, 0, strValue, "C", "", "S1L", 2)
        sFileContent = CommonXML.EndRow(sFileContent)
        ' -----------------------------------------------------------------

        ' ------ Populate Row 3 & 4 ---------------------------------------
        sFileContent = CommonXML.StartRows(sFileContent, 15)
        sFileContent = CommonXML.AddCell(sFileContent, 0, "", "C", "", "S1L", intColCount - 3)
        sFileContent = CommonXML.AddCell(sFileContent, 0, "ATTN:", "C", "", "S1L", 2)
        sFileContent = CommonXML.EndRow(sFileContent)

        strValue = Trim(ds.Tables(0).Rows(0).Item("AssoContactName"))
        If Trim(strValue) <> "" Then
            sFileContent = CommonXML.StartRows(sFileContent, 15)
            sFileContent = CommonXML.AddCell(sFileContent, 0, "", "C", "", "S1L", intColCount - 3)
            sFileContent = CommonXML.AddCell(sFileContent, 0, strValue, "C", "", "S1L", 2)
            sFileContent = CommonXML.EndRow(sFileContent)
            intRow += 1
        End If
        strValue = Trim(ds.Tables(0).Rows(0).Item("DepartmentName"))
        If Trim(strValue) <> "" Then
            sFileContent = CommonXML.StartRows(sFileContent, 15)
            sFileContent = CommonXML.AddCell(sFileContent, 0, "", "C", "", "S1L", intColCount - 3)
            sFileContent = CommonXML.AddCell(sFileContent, 0, strValue, "C", "", "S1L", 2)
            sFileContent = CommonXML.EndRow(sFileContent)
            intRow += 1
        End If
        ' -----------------------------------------------------------------
    End Sub
    Private Sub PopulateColumnHeading()
        Dim iCol As Integer
        iCol = 0
        'intRow += 1
        intDNAmtColumn = -1

        sFileContent = CommonXML.StartRows(sFileContent, 15)
        sFileContent = CommonXML.AddCell(sFileContent, iCol + 1, "Sr. No.", "C", "", "BAB", 0)

        For iCol = 0 To dtColumn.Rows.Count - 1
            If Trim(LCase(dtColumn.Rows(iCol).Item("FieldName"))) = "commission_value" Then
                intDNAmtColumn = iCol + 1
                strValue = "Amount"

                strValue &= " &#10;‎"
                strValue2 = Trim(ds.Tables(0).Rows(0).Item("CurrencyName"))
                If Trim(strValue2) <> "" Then strValue &= " In " & strValue2

                strValue2 = Trim(ds.Tables(0).Rows(0).Item("Commission_Page"))
                If Trim(strValue2) <> "" Then strValue &= " " & strValue2
                sFileContent = CommonXML.AddCell(sFileContent, iCol + 2, strValue, "C", "", "BAB", 0)

            Else
                strValue = Replace(dtColumn.Rows(iCol).Item("ColumnName"), "_", " ")
                sFileContent = CommonXML.AddCell(sFileContent, iCol + 2, strValue, "C", "", "BAB", 0)
            End If

        Next
        sFileContent = CommonXML.EndRow(sFileContent)
    End Sub
    Private Sub PopulateRowData(ByVal drInv As DataRow, ByVal iSr As Integer)

        Dim drPO() As DataRow
        drPO = ds.Tables(2).Select("_h_InvHdrID = '" & Trim(drInv.Item("_h_InvHdrID")) & "' ")
        Dim sDuplicatePO As String
        Dim iLoop, iCol, iRowCount, iStartRow As Integer
        Dim strRowValue As String
        sDuplicatePO = ""
        iStartRow = intRow
        iRowCount = IIf(blnIsPODetails And drPO.Length > 0, drPO.Length, 1)

        For iLoop = 0 To iRowCount - 1
            If sDuplicatePO <> drPO(iLoop)("Customer_PO_No") Then
                sFileContent = CommonXML.StartRows(sFileContent, 15)
                strRowValue = ""
                If iLoop = 0 Then sFileContent = CommonXML.AddCell(sFileContent, iCol + 1, Format(iSr, "0"), "C", "", "BA", 0)
                For iCol = 0 To dtColumn.Rows.Count - 1
                    strValue = ""
                    If Val(dtColumn.Rows(iCol).Item("IsDefault")) > 0 Then
                        If iLoop = 0 Then strValue = GetCellValueString(drInv, dtColumn.Rows(iCol))
                    ElseIf iLoop < drPO.Length Then
                        strValue = GetCellValueString(drPO(iLoop), dtColumn.Rows(iCol))
                    End If
                    strRowValue &= strValue
                    '' wbook.Application.Cells(intRow, iCol + 1) = strValue
                    sFileContent = CommonXML.AddCell(sFileContent, iCol + 2, IIf(strValue = "0", "", strValue), Trim(dtColumn.Rows(iCol)("FieldType")), "", "BA", 0)
                    sDuplicatePO = drPO(iLoop)("Customer_PO_No")
                Next
                sFileContent = CommonXML.EndRow(sFileContent)
            End If
        Next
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
        Dim iStartColumn As Integer
        iStartColumn = 0

        If intDNAmtColumn >= 0 Then
            iStartColumn = intColCount - intDNAmtColumn
            sFileContent = CommonXML.StartRows(sFileContent, 15)
            strValue = "TOTAL"
            strValue2 = Trim(ds.Tables(0).Rows(0).Item("CurrencyName"))
            If Trim(strValue2) <> "" Then strValue &= " in " & strValue2
            sFileContent = CommonXML.AddCell(sFileContent, 0, strValue, "C", "", "S1R", iStartColumn)

            strValue = Format(dblTDNAmount, "##,##0.00")
            sFileContent = CommonXML.AddCell(sFileContent, 0, strValue, "N", "", "BAB", 0)
            sFileContent = CommonXML.AddCell(sFileContent, 0, "", "C", "", "BAB", intColCount - (iStartColumn + 2))
            sFileContent = CommonXML.EndRow(sFileContent)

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

        sFileContent = CommonXML.StartRows(sFileContent, 15)
        sFileContent = CommonXML.AddCell(sFileContent, 0, strValue, "C", "", "NWH", intColCount)
        sFileContent = CommonXML.EndRow(sFileContent)

    End Sub
    Private Sub PopulateFooter()

        sFileContent = CommonXML.StartRows(sFileContent, 15)
        sFileContent = CommonXML.AddCell(sFileContent, 0, "", "C", "", "NWH", intColCount)
        sFileContent = CommonXML.EndRow(sFileContent)
        ' ------ Populate Payment Details ---------------------------------
        sFileContent = CommonXML.StartRows(sFileContent, 15)
        sFileContent = CommonXML.AddCell(sFileContent, 0, "PAYMENT DETAILS:", "C", "", "NWH", intColCount)
        sFileContent = CommonXML.EndRow(sFileContent)

        strValue = Trim(ds.Tables(0).Rows(0).Item("PaymentDetails"))
        sFileContent = CommonXML.StartRows(sFileContent, 30)
        sFileContent = CommonXML.AddCell(sFileContent, 0, strValue, "C", "", "BAB", intColCount)
        sFileContent = CommonXML.EndRow(sFileContent)
        ' -----------------------------------------------------------------

        ' ------ Populate Signature ---------------------------------------
        sFileContent = CommonXML.StartRows(sFileContent, 15)
        sFileContent = CommonXML.AddCell(sFileContent, intColCount - 2, "SIGNED:", "C", "", "NBP", 0)
        sFileContent = CommonXML.EndRow(sFileContent)
        ' -----------------------------------------------------------------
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
        ds.Tables(0).Rows(0).Item("CompanyAddress") = BuildAddress(ds.Tables(0).Rows(0), "Company", True, True, , True)
        ds.Tables(0).Rows(0).Item("AssoAddress") = BuildAddress(ds.Tables(0).Rows(0), "Asso", False, False, False, False, False)
        ds.Tables(0).Rows(0).Item("BankAddress") = BuildAddress(ds.Tables(0).Rows(0), "Bank", False, False, False, False, False)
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
    Public Function BuildAddress(ByVal drAddr As DataRow, ByVal strFieldPrefix As String, Optional ByVal IncludePhoneFax As Boolean = False, Optional ByVal IncludeEmail As Boolean = False, Optional ByVal IncludeWebURL As Boolean = False, Optional ByVal IncludeLineBreak As Boolean = True, Optional ByVal PhoneInNewLine As Boolean = True) As String
        Dim strValue, strValue2, strLineBreak As String

        strLineBreak = IIf(IncludeLineBreak, " &#10;", ", ")
        ' Address
        strValue = Trim(drAddr.Item(strFieldPrefix & "Address"))

        ' City & Zip
        strValue2 = Trim(drAddr.Item(strFieldPrefix & "City"))
        strValue2 &= IIf(strValue2 <> "" And Trim(drAddr.Item(strFieldPrefix & "Zip")) <> "", " - ", "")
        strValue2 &= Trim(drAddr.Item(strFieldPrefix & "Zip"))
        If strValue <> "" And strValue2 <> "" Then strValue &= strLineBreak
        If strValue2 <> "" Then strValue &= strValue2

        ' State & Country
        strValue2 = Trim(drAddr.Item(strFieldPrefix & "State"))
        strValue2 &= IIf(strValue2 <> "" And Trim(drAddr.Item(strFieldPrefix & "CountryDescr")) <> "", " - ", "")
        strValue2 &= Trim(drAddr.Item(strFieldPrefix & "CountryDescr"))
        If strValue <> "" And strValue2 <> "" Then strValue &= strLineBreak
        If strValue2 <> "" Then strValue &= strValue2

        If Not IncludeLineBreak Then strLineBreak = IIf(PhoneInNewLine, Chr(13), ", ")

        If IncludePhoneFax Then
            ' Phone
            strValue2 = ""
            If Trim(drAddr.Item(strFieldPrefix & "CountryCode")) <> "" Then
                strValue2 &= Trim(drAddr.Item(strFieldPrefix & "CountryCode"))
                If Trim(drAddr.Item(strFieldPrefix & "PhoneNo1")) <> "" Or Trim(drAddr.Item(strFieldPrefix & "PhoneNo2")) <> "" Or Trim(drAddr.Item(strFieldPrefix & "PhoneNo3")) <> "" Or Trim(drAddr.Item(strFieldPrefix & "CityCode")) <> "" Then strValue2 &= "-"
            End If
            If Trim(drAddr.Item(strFieldPrefix & "CityCode")) <> "" Then
                strValue2 &= Trim(drAddr.Item(strFieldPrefix & "CityCode"))
                If Trim(drAddr.Item(strFieldPrefix & "PhoneNo1")) <> "" Or Trim(drAddr.Item(strFieldPrefix & "PhoneNo2")) <> "" Or Trim(drAddr.Item(strFieldPrefix & "PhoneNo3")) <> "" Then strValue2 &= "-"
            End If
            strValue2 &= Trim(drAddr.Item(strFieldPrefix & "PhoneNo1"))
            strValue2 &= IIf(Trim(drAddr.Item(strFieldPrefix & "PhoneNo1")) <> "" And Trim(drAddr.Item(strFieldPrefix & "PhoneNo2")) <> "", " / ", "")
            strValue2 &= Trim(drAddr.Item(strFieldPrefix & "PhoneNo2"))
            strValue2 &= IIf(Trim(drAddr.Item(strFieldPrefix & "PhoneNo2")) <> "" And Trim(drAddr.Item(strFieldPrefix & "PhoneNo3")) <> "", " / ", "")
            strValue2 &= Trim(drAddr.Item(strFieldPrefix & "PhoneNo3"))

            If strValue <> "" And strValue2 <> "" Then strValue &= strLineBreak
            If strValue2 <> "" Then strValue &= "Phone: " & strValue2

            ' Fax
            strValue2 = Trim(drAddr.Item(strFieldPrefix & "Fax"))
            If strValue <> "" And strValue2 <> "" Then strValue &= strLineBreak
            If strValue2 <> "" Then strValue &= "Fax: " & strValue2
        End If

        If IncludeEmail Then     ' Email
            strValue2 = Trim(drAddr.Item(strFieldPrefix & "Email"))
            If strValue <> "" And strValue2 <> "" Then strValue &= strLineBreak
            If strValue2 <> "" Then strValue &= "Email: " & strValue2
        End If

        If IncludeWebURL Then     ' Web URL
            strValue2 = Trim(drAddr.Item(strFieldPrefix & "WebURL"))
            If strValue <> "" And strValue2 <> "" Then strValue &= strLineBreak
            If strValue2 <> "" Then strValue &= "Web: " & strValue2
        End If

        Return strValue
    End Function
End Class
