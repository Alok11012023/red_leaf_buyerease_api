Imports Microsoft.VisualBasic

Public Class DebitNote_PortWiseViaXML
    Private RepPDfView As PDFReportFunction
    Public CommonFxn As CommonLayer.Common
    Public CommonXML As XMLCommon

    Private ds As DataSet
    Dim dtColumn As DataTable
    Dim sFileContent As StringBuilder
    Dim strFilePath, strFileName, strRedirectPath As String

    Dim strDNHdrID, sOrderBy, strValue, strValue2 As String
    Dim intRow, intCol, intColCount, intDNAmtColumn, iSr As Integer
    Dim blnIsPODetails As Boolean
    Public Sub New(ByVal obj As PDFReportFunction, ByVal objCommon As CommonLayer.Common, ByVal DNHdrID As String)
        RepPDfView = obj
        CommonFxn = objCommon
        strDNHdrID = DNHdrID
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
        sFileContent = CommonXML.CreateNewStyle(sFileContent, "NWBR", "NWBR", True, "Calibri", "Swiss", "11", "#000000", False, False, "", "0", False, "Left", "Top", "", "", True, False, False, False)
        sFileContent = CommonXML.CreateNewStyle(sFileContent, "NWBRL", "NWBRL", True, "Calibri", "Swiss", "11", "#000000", False, False, "", "0", False, "Left", "Top", "", "", True, False, True, False)
        sFileContent = CommonXML.CreateNewStyle(sFileContent, "NWBRLT", "NWBRLT", True, "Calibri", "Swiss", "11", "#000000", False, False, "", "0", False, "Left", "Top", "", "", True, False, True, True)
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

        '' ------ Populate Header ------------------------------------------
        PopulateHeader()
        PopulateColumnHeading()
        '' -----------------------------------------------------------------

        '' ------ Populate Data --------------------------------------------
        Dim intLoop, intOuterLoop As Integer
        Dim dblTDNAmount As Double
        Dim strShipTo As String
        Dim drRow As DataRow()
        dblTDNAmount = 0
        While (ds.Tables(1).Rows.Count > intOuterLoop)
            strShipTo = ds.Tables(1).Rows(intOuterLoop).Item("ShipTo")
            drRow = ds.Tables(1).Select("ShipTo ='" + strShipTo + "'")

            For intLoop = 0 To drRow.Length - 1
                dblTDNAmount += Val(drRow(intLoop).Item("DNAmount"))
                PopulateRowData(drRow(intLoop))
                intOuterLoop += 1
            Next
        End While

        '' -----------------------------------------------------------------

        '' ------ Populate Footer ------------------------------------------

        PopulateTotalRow(dblTDNAmount)
        PopulateFooter()
        '' -----------------------------------------------------------------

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
        sFileContent = CommonXML.StartRows(sFileContent, 15)
        strValue = Trim(ds.Tables(0).Rows(0).Item("CompanyName"))
        sFileContent = CommonXML.AddCell(sFileContent, 0, strValue.ToUpper(), "C", "", "L1C", 5)
        sFileContent = CommonXML.EndRow(sFileContent)

        sFileContent = CommonXML.StartRows(sFileContent, 98.25)
        strValue = Trim(ds.Tables(0).Rows(0).Item("CompanyAddress"))
        sFileContent = CommonXML.AddCell(sFileContent, 1, strValue, "C", "", "L1C", 5)
        sFileContent = CommonXML.EndRow(sFileContent)
        ' -----------------------------------------------------------------

        ' ------ Populate Row 1 -------------------------------------------
        sFileContent = CommonXML.StartRows(sFileContent, 15)
        strValue = Trim(ds.Tables(0).Rows(0).Item("AssoName"))
        sFileContent = CommonXML.AddCell(sFileContent, 0, strValue.ToUpper(), "C", "", "S1L", 3)

        strValue = "INV#: " & Trim(ds.Tables(0).Rows(0).Item("DNNo"))
        sFileContent = CommonXML.AddCell(sFileContent, 0, strValue, "C", "", "S1L", 1)
        sFileContent = CommonXML.EndRow(sFileContent)
        ' -----------------------------------------------------------------

        ' ------ Populate Row 2 -------------------------------------------
        sFileContent = CommonXML.StartRows(sFileContent, 15)
        strValue = Trim(ds.Tables(0).Rows(0).Item("AssoAddress"))
        '        wbook.Application.Rows("4:4").RowHeight = 30
        sFileContent = CommonXML.AddCell(sFileContent, 0, strValue, "C", "", "S1L", 3)

        strValue = "Date: " & RepPDfView.CommonFxn.DateCheck.DateToString(ds.Tables(0).Rows(0).Item("DNDt"), 1, True, True)
        sFileContent = CommonXML.AddCell(sFileContent, 0, strValue, "C", "", "S1L", 1)
        sFileContent = CommonXML.EndRow(sFileContent)
        ' -----------------------------------------------------------------

        ' ------ Populate Row 3 & 4 ---------------------------------------
        sFileContent = CommonXML.StartRows(sFileContent, 15)
        sFileContent = CommonXML.AddCell(sFileContent, 0, "ATTN:", "C", "", "S1L", 0)
        sFileContent = CommonXML.AddCell(sFileContent, 0, "", "C", "", "S1L", 4)
        sFileContent = CommonXML.EndRow(sFileContent)

        strValue = Trim(ds.Tables(0).Rows(0).Item("AssoContactName"))
        If Trim(strValue) <> "" Then
            sFileContent = CommonXML.StartRows(sFileContent, 15)
            sFileContent = CommonXML.AddCell(sFileContent, 0, "", "C", "", "S1L", 4)
            sFileContent = CommonXML.AddCell(sFileContent, 0, strValue, "C", "", "S1L", 0)
            sFileContent = CommonXML.EndRow(sFileContent)
            intRow += 1
        End If
        strValue = Trim(ds.Tables(0).Rows(0).Item("DepartmentName"))
        If Trim(strValue) <> "" Then
            sFileContent = CommonXML.StartRows(sFileContent, 15)
            sFileContent = CommonXML.AddCell(sFileContent, 0, "", "C", "", "S1L", 4)
            sFileContent = CommonXML.AddCell(sFileContent, 0, strValue, "C", "", "S1L", 0)
            sFileContent = CommonXML.EndRow(sFileContent)
            intRow += 1
        End If

        If Not (Trim(ds.Tables(1).Rows(0)("ShipTo")) = "") Then
            sFileContent = CommonXML.StartRows(sFileContent, 15)
            sFileContent = CommonXML.AddCell(sFileContent, 0, "", "C", "", "S1L", 0)
            sFileContent = CommonXML.AddCell(sFileContent, 0, "SHIPMENT SEND TO PORT : " + Trim(ds.Tables(1).Rows(0)("ShipToName")).ToUpper(), "C", "", "S1L", 4)
            sFileContent = CommonXML.EndRow(sFileContent)
            intRow += 1
        End If

        ' -----------------------------------------------------------------
    End Sub
    Private Sub PopulateColumnHeading()
        Dim iCol As Integer

        intRow += 1
        intDNAmtColumn = -1

        sFileContent = CommonXML.StartRows(sFileContent, 45)
        sFileContent = CommonXML.AddCell(sFileContent, 1, "Sr. No.", "C", "", "BAB", 0)
        sFileContent = CommonXML.AddCell(sFileContent, 0, "Details", "C", "", "BAB", 1)
        sFileContent = CommonXML.AddCell(sFileContent, 0, "SHIPMENT &#10;‎VALUE " + ds.Tables(0).Rows(0)("CurrencyName"), "C", "", "BAB", 0)
        sFileContent = CommonXML.AddCell(sFileContent, 0, "COMMISSION &#10;‎AMOUNT " + ds.Tables(0).Rows(0)("CurrencyName"), "C", "", "BAB", 0)
        sFileContent = CommonXML.AddCell(sFileContent, 0, "DEPARTMENT‎", "C", "", "BAB", 0)
        sFileContent = CommonXML.EndRow(sFileContent)
    End Sub
    Private Sub PopulateRowData(ByVal drPO As DataRow)

        Dim iLoop, iCol, iStartRow As Integer
        iStartRow = intRow
        iSr += 1

        sFileContent = CommonXML.StartRows(sFileContent, 15)
        If iLoop = 0 Then sFileContent = CommonXML.AddCell(sFileContent, 1, iSr, "C", "", "NWBRLT", 0)
        sFileContent = CommonXML.AddCell(sFileContent, 0, IIf(Val(ds.Tables(0).Rows(0).Item("AssociateTypeID")) > 1, "Customer", "Vendor") & " : " + Trim(drPO.Item("AssoName2")), "C", "", "NWBRLT", 1)
        sFileContent = CommonXML.AddCell(sFileContent, 0, Trim(drPO.Item("vInvoiceValue")), "N", "", "NWBRLT", 0)
        sFileContent = CommonXML.AddCell(sFileContent, 0, Trim(drPO.Item("DNAmount")), "N", "", "NWBRLT", 0)
        sFileContent = CommonXML.AddCell(sFileContent, 0, Trim(drPO.Item("DepartmentName")), "C", "", "NWBRLT", 0)
        sFileContent = CommonXML.EndRow(sFileContent)

        sFileContent = CommonXML.StartRows(sFileContent, 15)
        sFileContent = CommonXML.AddCell(sFileContent, 1, "", "C", "", "NWBRL", 0)
        sFileContent = CommonXML.AddCell(sFileContent, 0, "P. O. # : " + Trim(drPO.Item("PONODetails")), "C", "", "NWBR", 1)
        sFileContent = CommonXML.AddCell(sFileContent, 0, "", "C", "", "NWBRL", 0)
        sFileContent = CommonXML.AddCell(sFileContent, 0, "", "C", "", "NWBRL", 0)
        sFileContent = CommonXML.AddCell(sFileContent, 0, "", "C", "", "NWBRL", 0)
        sFileContent = CommonXML.EndRow(sFileContent)

        sFileContent = CommonXML.StartRows(sFileContent, 15)
        sFileContent = CommonXML.AddCell(sFileContent, 1, "", "C", "", "NWBRL", 0)
        sFileContent = CommonXML.AddCell(sFileContent, 0, "INV. # : " + Trim(drPO.Item("InvNo")), "C", "", "NWBR", 1)
        sFileContent = CommonXML.AddCell(sFileContent, 0, "", "C", "", "NWBRL", 0)
        sFileContent = CommonXML.AddCell(sFileContent, 0, "", "C", "", "NWBRL", 0)
        sFileContent = CommonXML.AddCell(sFileContent, 0, "", "C", "", "NWBRL", 0)
        sFileContent = CommonXML.EndRow(sFileContent)

        sFileContent = CommonXML.StartRows(sFileContent, 15)
        sFileContent = CommonXML.AddCell(sFileContent, 1, "", "C", "", "NWBRL", 0)
        sFileContent = CommonXML.AddCell(sFileContent, 0, "B/L # : " + Trim(drPO.Item("AWBNo")), "C", "", "NWBR", 1)
        sFileContent = CommonXML.AddCell(sFileContent, 0, "", "C", "", "NWBRL", 0)
        sFileContent = CommonXML.AddCell(sFileContent, 0, "", "C", "", "NWBRL", 0)
        sFileContent = CommonXML.AddCell(sFileContent, 0, "", "C", "", "NWBRL", 0)
        sFileContent = CommonXML.EndRow(sFileContent)

        sFileContent = CommonXML.StartRows(sFileContent, 15)
        sFileContent = CommonXML.AddCell(sFileContent, 1, "", "C", "", "NWBRL", 0)
        sFileContent = CommonXML.AddCell(sFileContent, 0, "CON # : " + Trim(drPO.Item("ContainerNo")), "C", "", "NWBR", 1)
        sFileContent = CommonXML.AddCell(sFileContent, 0, "", "C", "", "NWBRL", 0)
        sFileContent = CommonXML.AddCell(sFileContent, 0, "", "C", "", "NWBRL", 0)
        sFileContent = CommonXML.AddCell(sFileContent, 0, "", "C", "", "NWBRL", 0)
        sFileContent = CommonXML.EndRow(sFileContent)
        iLoop += 1
        'Next

    End Sub

    Private Sub PopulateTotalRow(ByVal dblTDNAmount As Double)
        sFileContent = CommonXML.StartRows(sFileContent, 15)
        sFileContent = CommonXML.AddCell(sFileContent, 0, "Total " & ds.Tables(0).Rows(0)("CurrencyName"), "C", "", "BAB", 3)
        sFileContent = CommonXML.AddCell(sFileContent, 0, dblTDNAmount.ToString("##,##0.00"), "C", "", "BA", 0)
        sFileContent = CommonXML.AddCell(sFileContent, 0, "", "N", "", "BA", 0)
        sFileContent = CommonXML.EndRow(sFileContent)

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
        sFileContent = CommonXML.AddCell(sFileContent, 0, strValue, "C", "", "BAB", 5)
        sFileContent = CommonXML.EndRow(sFileContent)
        intRow += 1
    End Sub
    Private Sub PopulateFooter()

        sFileContent = CommonXML.StartRows(sFileContent, 15)
        sFileContent = CommonXML.AddCell(sFileContent, 0, "", "C", "", "NWBRL", 5)
        sFileContent = CommonXML.EndRow(sFileContent)
        ' ------ Populate Payment Details ---------------------------------
        sFileContent = CommonXML.StartRows(sFileContent, 15)
        sFileContent = CommonXML.AddCell(sFileContent, 0, "PAYMENT DETAILS:", "C", "", "NWH", 5)
        sFileContent = CommonXML.EndRow(sFileContent)

        strValue = Trim(ds.Tables(0).Rows(0).Item("PaymentDetails"))
        sFileContent = CommonXML.StartRows(sFileContent, 30)
        sFileContent = CommonXML.AddCell(sFileContent, 0, strValue, "C", "", "BAB", 5)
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

    Public Sub LoadData()
        Dim strQuery As String
        Dim strValue, strValue2 As String

        ' ====== Load Data =================================================================================
        ' ------ Load Commission Note Header ------------------------------
        strQuery = " Select DNHdr.pRowID As HeaderID, DNHdr.DNNo, DNHdr.DNRefNo,DNHdr.DNDt, " & _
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
            " Convert(varchar(max), '') As PaymentDetails " & _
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
        " Select iHdr.InvNo, DNDtl.DNAmount, vAWB.AWBNo, iHdr.vInvoiceValue, " & _
        "       dn.AssociateTypeID, sys.SubDescr As AssociateTypeName, " & _
        "       dn.AssoID2, AssoName2 = (Case ISNULL(gdAsso2.Name,'') When '' Then ISNULL(gdAsso2.DisplayName,'') Else ISNULL(gdAsso2.Name,'') End), " & _
        "       ISNULL(iHdr.CurrencyID,'') As CurrencyID, " & _
        "       CurrencyDescr = (Case ISNULL(gdCurr.Abbrv,'') When '' Then ISNULL(gdCurr.MainDescr,'') Else ISNULL(gdCurr.Abbrv,'') End), " & _
        "       ISNULL(iHdr.ShipTo,'') As ShipTo, " & _
        "       ShipToName = (Case ISNULL(gdShipToAddr.Name,'') When '' Then ISNULL(gdShipToAddr.DisplayName,'') Else ISNULL(gdShipToAddr.Name,'') End), " & _
        "       ISNULL(gdDept.MainDescr,'') As DepartmentName, " & _
        "       dbo.GetContainerStringFromInvoice(dn.InvHdrID) As ContainerNo, " & _
        "       dbo.GetPONoStringFromInvoice(dn.InvHdrID) As PONoDetails " & _
        " From DNDtl " & _
        " Inner Join DNHdr on DNHdr.pRowID = DNDtl.DNHdrID " & _
        " Inner Join DNInvoiceDtl dn on DNHdr.AssociateTypeID = dn.AssociateTypeID " & _
        "       And DNHdr.AssoID = dn.AssoID And DNDtl.InvHdrID = dn.InvHdrID " & _
        " Inner join InvoiceHdr iHdr on iHdr.pRowID = DNDtl.InvHdrID " & _
        " Inner join VesselAWBDtl vAWB on vAWB.pRowID = iHdr.AWBNo " & _
        " Inner Join sysData22 sys on sys.GenID='31' And sys.MainID='10' And sys.SubID = dn.AssociateTypeID  " & _
        " Inner Join AssoHeader gdAsso2 On gdAsso2.pRowID = dn.AssoID2 " & _
        " Left Join AssoAddress gdShipToAddr on gdShipToAddr.pRowID = iHdr.ShipTo " & _
        " Left join AssoDepartment gdAssoDepartment on gdAssoDepartment.pRowID = dbo.getPOIdsFromInvoice(DNDtl.InvHdrID,'Department') " & _
        " Left join GenMst gdDept on gdDept.pGenRowID = gdAssoDepartment.DeptID " & _
        " Left Join GenMst gdCurr on gdCurr.pGenRowID = iHdr.CurrencyID " & _
        " Where DNDtl.DNHdrID = '" & Trim(strDNHdrID) & "'  Order By ShipTO, dbo.GetContainerStringFromInvoice(dn.InvHdrID)"
        ' -----------------------------------------------------------------

        ds = RepPDfView.CommonFxn.GetData(strQuery)
        ' ==================================================================================================

        ' ====== Populate Data ====================================================================================
        ' ------ Build Address --------------------------------------------
        ds.Tables(0).Rows(0).Item("CompanyAddress") = BuildAddress(ds.Tables(0).Rows(0), "Company", True, True, , True)
        ds.Tables(0).Rows(0).Item("AssoAddress") = BuildAddress(ds.Tables(0).Rows(0), "Asso", False, False, False, False, False)
        ds.Tables(0).Rows(0).Item("BankAddress") = BuildAddress(ds.Tables(0).Rows(0), "Bank", False, False, False, False, False)
        ' -----------------------------------------------------------------

        '' ------ Build Commission %age Range ------------------------------
        'Dim dblVal1, dblVal2 As Double
        'dblVal1 = RepPDfView.FrontObject.ComputeDataTable(ds.Tables(1), "Min(Commission_Page)", "Commission_Page > 0")
        'dblVal2 = RepPDfView.FrontObject.ComputeDataTable(ds.Tables(1), "Max(Commission_Page)", "Commission_Page > 0")
        'If dblVal1 <> dblVal2 Then
        '    strValue = "@ " & dblVal1.ToString("0.##") & "% - " & dblVal2.ToString("0.##") & "%"
        'ElseIf dblVal1 = dblVal2 And dblVal2 > 0 Then
        '    strValue = "@ " & dblVal2.ToString("0.##") & "%"
        'Else : strValue = ""
        'End If

        'ds.Tables(0).Rows(0).Item("Commission_Page") = strValue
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
        If Trim(strValue2) = "" Then strValue2 = Replace(Space(30), " ", "_")
        strValue &= strValue2 & " BRANCH, "

        strValue2 = Trim(ds.Tables(0).Rows(0).Item("CompanyName"))
        If Trim(strValue2) = "" Then strValue2 = Replace(Space(30), " ", "_")
        strValue &= "IN FAVOR OF " & Chr(34) & strValue2 & Chr(34) & " "

        strValue2 = Trim(ds.Tables(0).Rows(0).Item("BankSwiftCode"))
        If Trim(strValue2) = "" Then strValue2 = Replace(Space(10), " ", "_")
        strValue &= "SWIFT CODE No. " & Chr(34) & strValue2 & Chr(34) & " "

        strValue2 = Trim(ds.Tables(0).Rows(0).Item("BankTelexNo"))
        If Trim(strValue2) = "" Then strValue2 = Replace(Space(30), " ", "_")
        strValue &= "TELEX No. " & strValue2 & " "

        ds.Tables(0).Rows(0).Item("PaymentDetails") = strValue
    End Sub

#End Region

    Public Function BuildAddress(ByVal drAddr As DataRow, ByVal strFieldPrefix As String, Optional ByVal IncludePhoneFax As Boolean = False, Optional ByVal IncludeEmail As Boolean = False, Optional ByVal IncludeWebURL As Boolean = False, Optional ByVal IncludeLineBreak As Boolean = True, Optional ByVal PhoneInNewLine As Boolean = True) As String
        Dim strValue, strValue2, strLineBreak As String

        strLineBreak = IIf(IncludeLineBreak, " &#10;", ", ") '" &#10;"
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
