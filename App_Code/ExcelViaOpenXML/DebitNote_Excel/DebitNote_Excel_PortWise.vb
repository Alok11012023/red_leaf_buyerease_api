Imports DocumentFormat.OpenXml.Spreadsheet

Partial Public Class DebitNote_Excel

#Region " Load Data "
    Public Sub LoadData_PortWise()
        Dim strQuery As String
        Dim strValue, strValue2 As String

        ' ====== Load Data =================================================================================
        ' ------ Load Commission Note Header ------------------------------
        strQuery = " Select DNHdr.pRowID As HeaderID, DNHdr.DNNo, DNHdr.DNRefNo,DNHdr.DNDt, " & _
            " DNHdr.DNDueDt, DNHdr.DNAmount, DNHdr.DNRemarks, DNHdr.AutoCompute,  " & _
            " DNHdr.AssociateTypeID, sys.SubDescr As AssociateTypeName, DNHdr.NetAmount, " & _
            " " & _
            " ISNULL(DNHdr.AssoID,'') As AssoID, ISNULL(gdAsso.Abbrv,'') As CustCode, " & _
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
            " ISNULL(DNHdr.CompanyID,'') As CompanyID, ISNULL(gdCompany.PAN,'') As Company_PAN, ISNULL(gdCompany.ST,'') As Company_ST, " & _
            " CompanyName = (Case ISNULL(gdCompany.Name,'') When '' Then ISNULL(gdCompany.DisplayName,'') Else ISNULL(gdCompany.Name,'') End), " & _
            " ISNULL(gdCompany.CIN,'') As Company_CIN, ISNULL(gdCompanyAddr.Address,'') As CompanyAddress, ISNULL(gdCompanyAddr.City,'') As CompanyCity, " & _
            " ISNULL(gdCompanyAddr.Zip,'') As CompanyZip, ISNULL(gdCompanyAddr.State,'') As CompanyState, " & _
            " ISNULL(gdCompanyAddr.CountryID,'') As CompanyCountryID, ISNULL(gdCompanyAddrCountry.MainDescr,'') As CompanyCountryDescr, " & _
            " ISNULL(gdCompanyAddr.CountryCode,'') As CompanyCountryCode, ISNULL(gdCompanyAddr.CityCode,'') As CompanyCityCode, " & _
            " ISNULL(gdCompanyAddr.PhoneNo1,'') As CompanyPhoneNo1, ISNULL(gdCompanyAddr.PhoneNo2,'') As CompanyPhoneNo2, ISNULL(gdCompanyAddr.PhoneNo3,'') As CompanyPhoneNo3, " & _
            " ISNULL(gdCompanyAddr.Fax,'') As CompanyFax, ISNULL(gdCompanyAddr.Email,'') As CompanyEmail, ISNULL(gdCompanyAddr.WebURL,'') As CompanyWebURL, " & _
            " " & _
            " " & _
            " ISNULL(gdOfficeAddr.Address,'') As OfficeAddress, ISNULL(gdOfficeAddr.City,'') As OfficeCity, " & _
            " ISNULL(gdOfficeAddr.Zip,'') As OfficeZip, ISNULL(gdOfficeAddr.State,'') As OfficeState, " & _
            " ISNULL(gdOfficeAddr.CountryID,'') As OfficeCountryID, ISNULL(gdOfficeAddrCountry.MainDescr,'') As OfficeCountryDescr, " & _
            " ISNULL(gdOfficeAddr.CountryCode,'') As OfficeCountryCode, ISNULL(gdOfficeAddr.CityCode,'') As OfficeCityCode, " & _
            " ISNULL(gdOfficeAddr.PhoneNo1,'') As OfficePhoneNo1, ISNULL(gdOfficeAddr.PhoneNo2,'') As OfficePhoneNo2, ISNULL(gdOfficeAddr.PhoneNo3,'') As OfficePhoneNo3, " & _
            " ISNULL(gdOfficeAddr.Fax,'') As OfficeFax, ISNULL(gdOfficeAddr.Email,'') As OfficeEmail, ISNULL(gdOfficeAddr.WebURL,'') As OfficeWebURL, " & _
            " " & _
            " ISNULL(DNHdr.BankID,'') As BankID, Convert(varchar(max), '') As BankAddress, " & _
            " BankName = (Case ISNULL(gdBankAddr.Name,'') When '' Then ISNULL(gdBankAddr.DisplayName,'') Else ISNULL(gdBankAddr.Name,'') End), " & _
            " BankDisplayName = (Case ISNULL(gdBankAddr.DisplayName,'') When '' Then ISNULL(gdBankAddr.Name,'') Else ISNULL(gdBankAddr.DisplayName,'') End), " & _
            " ISNULL(gdBankAddr.Address,'') As BankAddress, ISNULL(gdBankAddr.Address,'') As BankAddress1, ISNULL(gdBankAddr.City,'') As BankCity, " & _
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
            " ISNULL(NULLIF(gdCurr.SubDescr,''),'Points') As SubCurrency, " & _
            " " & _
            " DateAdd(ss,1, DNHdr.recAddDt) As recAddDt,  DateAdd(ss,1, DNHdr.recDt) As recDt,  " & _
            " ISNULL(um.UserName,'') As recUserName, DNHdr.Status, " & _
            " Convert(varchar(max), '') As PaymentDetails, ISNULL(DNHdr.DivisionCode,'') As DivisionCode, ISNULL(gdDivision.TIN,'') As GSTIN, ISNULL(gdDivision.ST,'') As STNo,  " & _
            " ISNULL(gdDivision.DisplayName,'') As DivisionName, ISNULL(gdDivision.PAN,'') As DivPAN,0 as IsShipViaAir " & _
            " " & _
            " From DNHdr " & _
            " Inner Join sysData22 sys on sys.GenID='31' And sys.MainID='10' And sys.SubID = DNHdr.AssociateTypeID  " & _
            " Inner Join AssoHeader gdAsso On gdAsso.pRowID = DNHdr.AssoID   " & _
            " Left join AssoAddress gdAssoAddr on gdAssoAddr.AssoID = gdAsso.pRowID and gdAssoAddr.AddrType='01'  " & _
            " Left join GenMst gdAssoAddrCountry on gdAssoAddrCountry.pGenRowID = gdAssoAddr.CountryID " & _
            " Left join AssoAddress gdBilltoAddr on gdBilltoAddr.pRowID = DNHdr.AssoAddressID " & _
            " Left join GenMst gdBilltoCountry on gdBilltoCountry.pGenRowID = gdBilltoAddr.CountryID " & _
            " Left join AssoDepartment gdAssoDepartment on gdAssoDepartment.pRowID = DNHdr.DepartmentID " & _
            " Left join GenMst gdDept on gdDept.pGenRowID = gdAssoDepartment.DeptID " & _
            " Left join AssoContact gdAssoContact on gdAssoContact.pRowID = ISNULL(DNHdr.AssoFinanceID, DNHdr.AssoContactID) " & _
            " " & _
            " Left Join AssoHeader gdDivision on ISNULL(gdDivision.Abbrv,'') = ISNULL(DNHdr.DivisionCode,'') And gdDivision.CategoryID IS NOT NULL " & _
            " " & _
            " Left Join AssoHeader gdCompany on gdCompany.pRowID = DNHdr.CompanyID " & _
            " Left Join AssoAddress gdCompanyAddr on gdCompanyAddr.AddrType = '01' " & _
            "       And gdCompanyAddr.AssoID = Case When ISNULL(DNHdr.DivisionCode,'') <> '' Then gdDivision.pRowID Else gdCompany.pRowID End " & _
            " Left Join GenMst gdCompanyAddrCountry on gdCompanyAddrCountry.pGenRowID = gdCompanyAddr.CountryID  " & _
            " " & _
            " Left Join AssoAddress gdDivisionAddr on gdDivisionAddr.AddrType = '01' And gdDivisionAddr.AssoID = gdDivision.pRowID " & _
            " Left Join GenMst gdDivisionAddrCountry on gdDivisionAddrCountry.pGenRowID = gdDivisionAddr.CountryID " & _
            " " & _
            " Left Join AssoAddress gdBankAddr on gdBankAddr.AddrType = '35' " & _
            "       And gdBankAddr.pRowID = Case When ISNULL(DNHdr.DivisionCode,'') <> '' Then ISNULL((Select Top 1 pRowID From AssoAddress aa Where aa.AddrType = '35' And aa.AssoID = gdDivision.pRowID),'') Else DNHdr.BankID End " & _
            " Left Join GenMst gdBankAddrCountry on gdBankAddrCountry.pGenRowID = gdBankAddr.CountryID  " & _
            " " & _
            " Left Join AssoAddress gdOfficeAddr on gdOfficeAddr.AddrType = '01' And gdOfficeAddr.AssoID = gdCompany.pRowID " & _
            " Left Join GenMst gdOfficeAddrCountry on gdOfficeAddrCountry.pGenRowID = gdOfficeAddr.CountryID " & _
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
        "       ShipToState = ISNULL(gdShipToAddr.State,''), ShipToCountry = ISNULL(gdShiptoCountry.MainDescr,''), " & _
        "       ISNULL(gdDept.MainDescr,'') As DepartmentName, " & _
        "       dbo.GetContainerStringFromInvoice(dn.InvHdrID) As ContainerNo, " & _
        "       dbo.GetPONoStringFromInvoice(dn.InvHdrID) As PONoDetails, " & _
        "       dbo.GetCommDeptWise(dn.InvHdrID) As Commission, " & _
        "       Case ISNULL(DNHdr.DivisionCode,'') When 'PM' Then ISNULL(cust.PMPage,100) When 'DC' Then ISNULL(cust.DCPage,100) Else 100 End As DivisionPage," & _
        "       gShipvia.MainDescr as ShipviaDescr,gPortofDischarge.MainDescr as PortofDischargeDescr" & _
        " From DNDtl " & _
        " Inner Join DNHdr on DNHdr.pRowID = DNDtl.DNHdrID " & _
        " Left Join AssoHeader cust On cust.pRowID = DNHdr.AssoID" & _
        " Inner Join DNInvoiceDtl dn on DNHdr.AssociateTypeID = dn.AssociateTypeID " & _
        "       And DNHdr.AssoID = dn.AssoID And DNDtl.InvHdrID = dn.InvHdrID " & _
        " Inner join InvoiceHdr iHdr on iHdr.pRowID = DNDtl.InvHdrID " & _
        " Inner join VesselAWBDtl vAWB on vAWB.pRowID = iHdr.AWBNo " & _
        " Inner Join sysData22 sys on sys.GenID='31' And sys.MainID='10' And sys.SubID = dn.AssociateTypeID  " & _
        " Inner Join AssoHeader gdAsso2 On gdAsso2.pRowID = dn.AssoID2 " & _
        " Left Join AssoAddress gdShipToAddr on gdShipToAddr.pRowID = iHdr.ShipTo " & _
        " Left join GenMst gdShiptoCountry on gdShiptoCountry.pGenRowID = gdShipToAddr.CountryID " & _
        " Left join AssoDepartment gdAssoDepartment on gdAssoDepartment.pRowID = dbo.getPOIdsFromInvoice(DNDtl.InvHdrID,'Department') " & _
        " Left join GenMst gdDept on gdDept.pGenRowID = gdAssoDepartment.DeptID " & _
        " Left Join GenMst gdCurr on gdCurr.pGenRowID = iHdr.CurrencyID " & _
        " Left Join GenMst gShipvia on gShipvia.pGenRowID = iHdr.ShipVia " & _
        " Left Join GenMst gPortofDischarge on gPortofDischarge.pGenRowID = iHdr.PortofDischarge " & _
        " Where DNDtl.DNHdrID = '" & Trim(strDNHdrID) & "'  Order By ShipTo, PONoDetails, dbo.GetContainerStringFromInvoice(dn.InvHdrID)"
        ' -----------------------------------------------------------------

        ' ------ Load Tax Details -------------------------------------
        strQuery &= "         " & Chr(253) & " "
        strQuery &= " Select VTax.pRowID As Row_ID, Isnull(VTax.InvoiceHdrID,'') As InvoiceHdrID, VTax.TaxHeadID, Isnull(MainDescr,'') As TaxHeadName, "
        strQuery &= " Isnull(VTax.SeqNo,0) As SeqNo, Isnull(VTax.TaxFormulaType,0) As TaxFormulaType, "
        strQuery &= " Isnull(VTax.TaxFormulaValue,0) As TaxFormulaValue, Isnull(TaxCalculateValue,0) As TaxCalculateValue, VTax.recEnable, VTax.recDirty "
        strQuery &= " From CommisionNoteTaxCalculation VTax "
        strQuery &= " Left Join GenMst Gen on Gen.pGenRowID=VTax.TaxHeadID   "
        strQuery &= " Where "
        strQuery &= " Gen.GenID='115' And VTax.recEnable=1 "
        strQuery &= " And Isnull(VTax.InvoiceHdrID,'') = '" & Trim(strDNHdrID) & "' "
        ' -----------------------------------------------------------------

        ds = RepPDfView.CommonFxn.GetData(strQuery)
        ' ==================================================================================================

        ' ====== Populate Data ====================================================================================
        If Trim(ds.Tables(0).Rows(0).Item("Company_CIN")) = "" AndAlso Trim(CommonFxn.Company.Company.Item("Company_CIN")) <> "" Then
            ds.Tables(0).Rows(0).Item("Company_CIN") = Trim(CommonFxn.Company.Company.Item("Company_CIN"))
        End If
        ' ------ Build Address --------------------------------------------
        ds.Tables(0).Rows(0).Item("OfficeAddress") = RepPDfView.FrontObject.BuildAddress(ds.Tables(0).Rows(0), "Office", True, True, , False)
        ds.Tables(0).Rows(0).Item("CompanyAddress") = RepPDfView.FrontObject.BuildAddress(ds.Tables(0).Rows(0), "Company", True, True, , True, True, True, False)
        ds.Tables(0).Rows(0).Item("AssoAddress") = RepPDfView.FrontObject.BuildAddress(ds.Tables(0).Rows(0), "Asso", False, False, False, False, False)
        ds.Tables(0).Rows(0).Item("BankAddress") = RepPDfView.FrontObject.BuildAddress(ds.Tables(0).Rows(0), "Bank", False, False, False, False, False)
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
        'strValue = "KINDLY REMIT THIS AMOUNT TO OUR "
        strValue2 = Trim(ds.Tables(0).Rows(0).Item("BankAccountNo"))
        If Trim(strValue2) = "" Then strValue2 = Replace(Space(15), " ", "_")
        strValue = "ACCOUNT No. " & strValue2 & " "

        strValue2 = Trim(ds.Tables(0).Rows(0).Item("BankName"))
        If Trim(strValue2) = "" Then strValue2 = Replace(Space(40), " ", "_")
        strValue &= "WITH " & strValue2 & ", "

        strValue2 = Trim(ds.Tables(0).Rows(0).Item("BankAddress1")) & ", " & Trim(ds.Tables(0).Rows(0).Item("BankCity"))
        If Trim(strValue2) = "" Then strValue2 = Replace(Space(30), " ", "_")
        strValue &= strValue2 & " BRANCH, "

        If Trim(ds.Tables(0).Rows(0).Item("DivisionCode")) <> "" Then
            strValue2 = Trim(ds.Tables(0).Rows(0).Item("BankDisplayName"))
        Else : strValue2 = Trim(ds.Tables(0).Rows(0).Item("CompanyName"))
        End If

        If Trim(strValue2) = "" Then strValue2 = Replace(Space(30), " ", "_")
        strValue &= "IN FAVOR OF " & Chr(34) & strValue2 & Chr(34) & " "

        strValue2 = Trim(ds.Tables(0).Rows(0).Item("BankSwiftCode"))
        If Trim(strValue2) = "" Then strValue2 = Replace(Space(10), " ", "_")
        strValue &= "SWIFT CODE No. " & Chr(34) & strValue2 & Chr(34) & " "

        strValue2 = Trim(ds.Tables(0).Rows(0).Item("BankTelexNo"))
        If Trim(strValue2) = "" Then strValue2 = Replace(Space(30), " ", "_")
        'strValue &= "TELEX No. " & strValue2 & " "

        ds.Tables(0).Rows(0).Item("PaymentDetails") = strValue.ToUpper()

        ds.Tables(0).Rows(0).Item("IsShipViaAir") = (ds.Tables(1).Select("ShipviaDescr like '%Air%' ")).Length
    End Sub
#End Region

#Region " Generate Report Data "
    Private Sub MakeExcel_PortWise()
        Dim strPath, strFile As String

        strPath = RepPDfView.CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "Temp\"
        strFile = "Commission_Note_" & strDNHdrID & "_" & Microsoft.VisualBasic.Strings.Format(Now, "yyyyMMddhhmmss") & ".xlsx"

        'For Indian Inc - Customer - Cost Plus only
        If CommonFxn.GetValidationValue(109) > 0 Then
            If (ds.Tables(0).Rows(0)("AssociateTypeID") = "01" And ds.Tables(0).Rows(0)("AssoID") = "DEL0000158") Then
                strFile = ""
                Dim arr() As String
                For i = 0 To ds.Tables(1).Rows.Count - 1
                    arr = ds.Tables(1).Rows(i)("ContainerNo").ToString().Split(",")
                    For j = 0 To arr.Length - 1
                        If Trim(arr(j)) <> "" AndAlso Not (strFile & ",").Contains(", " & Trim(arr(j)) & ",") Then
                            strFile &= ", " & Trim(arr(j))
                        End If
                    Next
                Next
                If Trim(strFile) <> "" AndAlso strFile.Length > 2 Then
                    strFile = strFile.Substring(2, strFile.Length - 2)  ' Remove Initial Comma
                End If
                strFile = ds.Tables(0).Rows(0)("DNNo").ToString().Substring(0, 16) & " - " & strFile & ".xlsx"
                strFile = Replace(Replace(Replace(Replace(Replace(Replace(Replace(Replace(strFile, ":", ""), "?", ""), "*", ""), "/", ""), "|", ""), "\", ""), "<", ""), ">", "")
            End If
        End If

        ' The fully qualified file name must be less than 260 characters otherwise system will throw error
        If (strPath & strFile).Length >= 260 Then
            strFile = strFile.Substring(0, 246 - strPath.Length) & " . . . .xlsx"
        End If
        RepPDfView.ReportName = strFile

        openXMLCommon.CreateExcelFile(strPath & strFile, "Sheet1")
        openXMLCommon.ActivateExcelFile()

        xlsDoc = openXMLCommon.SpreadSheet

        If IsNothing(xlsDoc) Then Exit Sub

        BuildContent_PortWise()

        openXMLCommon.CloseExcelFile("Sheet1")

    End Sub

    Private Sub BuildContent_PortWise()

        ' ------ Populate Header ------------------------------------------
        PopulateHeader_PortWise()
        ' -----------------------------------------------------------------

        ' ------ Print First Shipment Send To -----------------------------
        If ds.Tables(1).Rows.Count > 0 Then
            strValue = Trim(ds.Tables(1).Rows(0)("ShipToName"))
            If Trim(strValue) <> "" Then
                strValue = "SHIPMENT SEND TO PORT : " & Trim(strValue).ToUpper()
                rowIndex += 1 : colIndex = 1 : styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Bold, 10, , True)
                styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)
                styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center, HorizontalAlignmentValues.Center)
                ' ------ Populate Row 5 -------------------------------------------
                openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, , , styleIndex)
                openXMLCommon.CreateCell("Sheet1", strValue, colIndex + 1, rowIndex, , , styleIndex)
                openXMLCommon.CreateCell("Sheet1", strValue, colIndex + 2, rowIndex, , , styleIndex)
                openXMLCommon.CreateCell("Sheet1", strValue, colIndex + 3, rowIndex, , , styleIndex)
                openXMLCommon.CreateCell("Sheet1", strValue, colIndex + 4, rowIndex, , , styleIndex)
                'openXMLCommon.CreateCell("Sheet1", strValue, colIndex + 5, rowIndex, , , styleIndex)
                openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, intColCount, rowIndex)
                openXMLCommon.SetRowHeight("Sheet1", rowIndex, 24)
                ' ----------------------------------------------------------------- 
            End If
        End If
        ' -----------------------------------------------------------------

        If Trim(ds.Tables(0).Rows(0).Item("DivisionCode")) <> "" Then
            rowIndex += 1 : colIndex = 1
            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.BoldWrap, 10, , True)
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, _
                                                                    BorderStyleValues.Thin, BorderStyleValues.Thin)
            styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center)
            openXMLCommon.CreateCell("Sheet1", "Place of supply (Location of service " & IIf(Trim(ds.Tables(0).Rows(0).Item("DivisionCode")) = "PM", "provider : ICPL.) : " & Trim(ds.Tables(0).Rows(0)("CompanyState")) & ", " & Trim(ds.Tables(0).Rows(0)("CompanyCountryDescr")), "receiver " & Trim(ds.Tables(0).Rows(0)("CustCode")) & ") :" & Trim(ds.Tables(1).Rows(0)("ShipToState")) & ", " & Trim(ds.Tables(1).Rows(0)("ShipToCountry"))), colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 3, rowIndex)

            openXMLCommon.CreateCell("Sheet1", "Place of service receiver (" & Trim(ds.Tables(0).Rows(0)("CustCode")) & ") : " & Trim(ds.Tables(1).Rows(0)("ShipToState")) & ", " & Trim(ds.Tables(1).Rows(0)("ShipToCountry")), colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 4, rowIndex, 5, rowIndex)
            openXMLCommon.SetRowHeight("Sheet1", rowIndex, 28)


            rowIndex += 1 : colIndex = 1
            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.BoldWrap, 10, , True)
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, _
                                                                    BorderStyleValues.Thin, BorderStyleValues.Thin)
            styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center)
            openXMLCommon.CreateCell("Sheet1", "Description of service : " & IIf(Trim(ds.Tables(0).Rows(0).Item("DivisionCode")) = "PM", "Trade Services - Product Management", "Consulting"), colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 3, rowIndex)

            openXMLCommon.CreateCell("Sheet1", "Service Accounting Code (SAC) : " & Trim(ds.Tables(0).Rows(0).Item("STNo")), colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 4, rowIndex, 5, rowIndex)
            openXMLCommon.SetRowHeight("Sheet1", rowIndex, 28)

        End If

        ' ------ Populate Column Heading ----------------------------------
        PopulateColumnHeading_PortWise()
        ' -----------------------------------------------------------------

        ' ------ Populate Data --------------------------------------------
        Dim intLoop, intOuterLoop As Integer
        Dim dblTDNAmount As Double
        Dim strShipTo As String
        Dim drRow As DataRow()
        dblTDNAmount = 0
        While (ds.Tables(1).Rows.Count > intOuterLoop)
            strShipTo = ds.Tables(1).Rows(intOuterLoop).Item("ShipTo")
            drRow = ds.Tables(1).Select("ShipTo ='" + strShipTo + "'")

            strValue = Trim(ds.Tables(1).Rows(intOuterLoop)("ShipToName"))
            If Trim(strValue) <> "" AndAlso intOuterLoop > 0 Then
                strValue = "SHIPMENT SEND TO PORT : " & Trim(strValue).ToUpper()
                rowIndex += 1 : colIndex = 1 : styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Bold, 10, , True)
                styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)
                styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center, HorizontalAlignmentValues.Center)
                ' ------ Populate Row 5 -------------------------------------------
                openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, , , styleIndex)
                openXMLCommon.CreateCell("Sheet1", strValue, colIndex + 1, rowIndex, , , styleIndex)
                openXMLCommon.CreateCell("Sheet1", strValue, colIndex + 2, rowIndex, , , styleIndex)
                openXMLCommon.CreateCell("Sheet1", strValue, colIndex + 3, rowIndex, , , styleIndex)
                openXMLCommon.CreateCell("Sheet1", strValue, colIndex + 4, rowIndex, , , styleIndex)
                'openXMLCommon.CreateCell("Sheet1", strValue, colIndex + 5, rowIndex, , , styleIndex)
                openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, intColCount, rowIndex)
                openXMLCommon.SetRowHeight("Sheet1", rowIndex, 24)
                ' ----------------------------------------------------------------- 
            End If

            For intLoop = 0 To drRow.Length - 1
                rowIndex += 1
                dblTDNAmount += Val(drRow(intLoop).Item("DNAmount"))
                PopulateRowData_PortWise(drRow(intLoop))
                intOuterLoop += 1
            Next
        End While
        ' -----------------------------------------------------------------

        ' ------ Populate Total Row ---------------------------------------
        PopulateTotalRow_PortWise(ds.Tables(0).Rows(0)("DNAmount"))
        ' -----------------------------------------------------------------

        ' ------ Populate Footer ------------------------------------------
        PopulateFooter_PortWise()
        ' -----------------------------------------------------------------  

        ' ------ Page Setup -----------------------------------------------
        openXMLCommon.SetPageMargins(openXMLCommon.SpreadSheet, "Sheet1", 0.5, 0.5, 0.5, 0.5, 0.2, 0.2)
        openXMLCommon.SetPageSetup(openXMLCommon.SpreadSheet, "Sheet1", OrientationValues.Default, ExcelHelper.PaperSize.A4, , , , 80)
        ' -----------------------------------------------------------------  
    End Sub

    Private Function PopulateHeader_PortWise() As String
        Dim strContent As String = ""

        rowIndex = 1 : colIndex = 1 : styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.BoldAllCenter, 24, , True)

        ' ------ Populate Row Company Name & Address ----------------------
        strValue = Trim(ds.Tables(0).Rows(0).Item("CompanyName"))
        openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, intColCount, rowIndex)
        openXMLCommon.SetRowHeight("Sheet1", rowIndex, 30)

        If Trim(ds.Tables(0).Rows(0).Item("Company_CIN")) <> "" Then
            colIndex = 1 : rowIndex += 1 : styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.NormalWrapCenterAlign, 11)
            strValue = "CIN: " & Trim(ds.Tables(0).Rows(0).Item("Company_CIN"))
            openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, , , styleIndex)
            openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, intColCount, rowIndex)
            openXMLCommon.SetRowHeight("Sheet1", rowIndex, 20)
        End If

        If Trim(ds.Tables(0).Rows(0).Item("DivisionCode")) <> "" Then
            rowIndex += 1 : colIndex = 1
            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.BoldAllCenter, 14, , True)
            openXMLCommon.CreateCell("Sheet1", "(" & Trim(ds.Tables(0).Rows(0).Item("DivisionName")) & ")", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 5, rowIndex)
            openXMLCommon.SetRowHeight("Sheet1", rowIndex, 20)
        End If

        If Trim(ds.Tables(0).Rows(0).Item("DivisionCode")) <> "" Then
            rowIndex += 1 : colIndex = 1
            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.NormalWrapCenterAlign, 11)
            strValue = Trim(ds.Tables(0).Rows(0).Item("CompanyAddress"))
            openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, , , styleIndex)
            openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, intColCount, rowIndex)
            openXMLCommon.SetRowHeight("Sheet1", rowIndex, 90)

            rowIndex += 1 : colIndex = 1
            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.BoldAllCenter, 12, , True)
            openXMLCommon.CreateCell("Sheet1", "TAX INVOICE ", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 5, rowIndex)
            openXMLCommon.SetRowHeight("Sheet1", rowIndex, 20)
        Else
            rowIndex += 1 : colIndex = 2 : styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.NormalWrapCenterAlign, 11)

            strValue = "Registered Office Address - "
            openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, , , openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.BoldWrapRightAlign, 11, , True)) : colIndex += 1

            Dim arr = Split(Trim(ds.Tables(0).Rows(0).Item("CompanyAddress")), Chr(13))
            openXMLCommon.CreateCell("Sheet1", Trim(arr(0)), colIndex, rowIndex, , , openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 11)) : rowIndex += 1 : colIndex = 1

            strValue = Replace(Trim(ds.Tables(0).Rows(0).Item("CompanyAddress")), arr(0), "")
            openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, , , styleIndex)
            openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, intColCount, rowIndex)
            openXMLCommon.SetRowHeight("Sheet1", rowIndex, 90)
        End If

        ' -----------------------------------------------------------------

        rowIndex += 1 : colIndex = 1 : styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.BoldWrap, 12, , True)

        ' ------ Populate Row 1 -------------------------------------------
        strValue = Trim(ds.Tables(0).Rows(0).Item("AssoName"))
        openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, intColCount - 3, rowIndex)

        colIndex += intColCount - 3 : styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.BoldWrapRightAlign, 11, , True)

        strValue = "INV#: " & Trim(ds.Tables(0).Rows(0).Item("DNNo"))
        openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, intColCount, rowIndex)
        openXMLCommon.SetRowHeight("Sheet1", rowIndex, 20)

        ' -----------------------------------------------------------------
        rowIndex += 1 : colIndex = 1 : styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.BoldWrap, 10, , True)
        ' ------ Populate Row 2 -------------------------------------------
        strValue = Trim(ds.Tables(0).Rows(0).Item("AssoAddress"))
        openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, intColCount - 3, rowIndex)
        openXMLCommon.SetRowHeight("Sheet1", rowIndex, 28)

        colIndex += intColCount - 3 : styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.BoldWrapRightAlign, 10, , True)

        strValue = "Date: " & RepPDfView.CommonFxn.DateCheck.DateToString(ds.Tables(0).Rows(0).Item("DNDt"), 1, True, True)
        openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, intColCount, rowIndex)
        ' -----------------------------------------------------------------

        ' ------ Populate Row 3 & 4 --------------------------------------- 
        rowIndex += 1 : colIndex = 1 : styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.BoldWrap, 11, , True)
        openXMLCommon.CreateCell("Sheet1", "ATTN:", colIndex, rowIndex, , , styleIndex)

        strValue = Trim(ds.Tables(0).Rows(0).Item("AssoContactName"))
        If Trim(strValue) <> "" Then
            colIndex += 1
            ' ------ Populate Row 3 -------------------------------------------
            openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, , , styleIndex)
            ' ----------------------------------------------------------------- 
        End If

        strValue = Trim(ds.Tables(0).Rows(0).Item("DepartmentName"))
        If Trim(strValue) <> "" Then
            rowIndex += 1 : colIndex = 2 : styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.BoldWrap, 10, , True)
            ' ------ Populate Row 4 -------------------------------------------
            openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, , , styleIndex)
            ' ----------------------------------------------------------------- 
        End If
        ' -----------------------------------------------------------------

        'strValue = Trim(ds.Tables(1).Rows(0).Item("ShipTo"))
        'If Trim(strValue) <> "" Then
        '    strValue = "SHIPMENT SEND TO PORT : " & Trim(ds.Tables(1).Rows(0)("ShipToName")).ToUpper()
        '    rowIndex += 1 : colIndex = 1 : styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Bold, 10, , True)
        '    styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)
        '    styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center, HorizontalAlignmentValues.Center)
        '    ' ------ Populate Row 5 -------------------------------------------
        '    openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, , , styleIndex)
        '    openXMLCommon.CreateCell("Sheet1", strValue, colIndex + 1, rowIndex, , , styleIndex)
        '    openXMLCommon.CreateCell("Sheet1", strValue, colIndex + 2, rowIndex, , , styleIndex)
        '    openXMLCommon.CreateCell("Sheet1", strValue, colIndex + 3, rowIndex, , , styleIndex)
        '    openXMLCommon.CreateCell("Sheet1", strValue, colIndex + 4, rowIndex, , , styleIndex)
        '    'openXMLCommon.CreateCell("Sheet1", strValue, colIndex + 5, rowIndex, , , styleIndex)
        '    openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, intColCount, rowIndex)
        '    openXMLCommon.SetRowHeight("Sheet1", rowIndex, 24)
        '    ' ----------------------------------------------------------------- 
        'End If
        ' -----------------------------------------------------------------
        Return strContent
    End Function

    Private Sub PopulateColumnHeading_PortWise()
        Dim hasCommissionValue As Boolean
        Dim strContent, strCommission As String

        strContent = ""
        hasCommissionValue = False
        intDNAmtColumn = -1

        strCommission = ds.Tables(1).Rows(0)("Commission")
        If Not String.IsNullOrEmpty(strCommission) Then
            Dim arr() = Split(strCommission, "~")
            If arr.Length > 1 Then
                If arr(1) = "0" Then
                    arr(0) = (Convert.ToDouble(arr(0)) * ds.Tables(1).Rows(0)("DivisionPage") / 100).ToString()
                    strCommission = " @ " & arr(0) & "%"
                End If
            End If
        End If

        rowIndex += 1 : colIndex = 1

        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.BoldAllCenter, 11, , True)
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, _
                                                                 BorderStyleValues.Thin, BorderStyleValues.Thin)

        openXMLCommon.CreateCell("Sheet1", "Sr. No.", colIndex, rowIndex, 8, , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell("Sheet1", "Details", colIndex, rowIndex, 40, , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell("Sheet1", "VENDOR'S SHIPMENT VALUE " & ds.Tables(0).Rows(0)("CurrencyName"), colIndex, rowIndex, 25, , styleIndex) : colIndex += 1
        If Trim(ds.Tables(0).Rows(0).Item("DivisionCode")) <> "" Then
            openXMLCommon.CreateCell("Sheet1", "ICPL'S " & IIf(Trim(ds.Tables(0).Rows(0).Item("DivisionCode")) = "PM", "SERVICE CHARGE", "CONSULTANCY AMOUNT") & " " & ds.Tables(0).Rows(0)("CurrencyName") & strCommission, colIndex, rowIndex, 26, , styleIndex) : colIndex += 1
        Else
            openXMLCommon.CreateCell("Sheet1", "ICPL'S COMMISSION AMOUNT " & ds.Tables(0).Rows(0)("CurrencyName"), colIndex, rowIndex, 26, , styleIndex) : colIndex += 1
        End If
        openXMLCommon.CreateCell("Sheet1", "DEPARTMENT", colIndex, rowIndex, 30, , styleIndex) : colIndex += 1
        'openXMLCommon.CreateCell("Sheet1", "Commission % / Amt. ", colIndex, rowIndex, 14, , styleIndex)

    End Sub

    Private Sub PopulateRowData_PortWise(ByVal drPO As DataRow)
        Dim strContent, strComm(), strCommType As String
        strContent = ""
        iSr += 1

        colIndex = 1 : styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Numeric0, 10)
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, , BorderStyleValues.Hair)
        styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, , HorizontalAlignmentValues.Center)

        openXMLCommon.CreateCell("Sheet1", Microsoft.VisualBasic.Strings.Format(iSr, "0"), colIndex, rowIndex, , "N", styleIndex)

        colIndex += 1 : styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 10)
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, , BorderStyleValues.Hair)
        openXMLCommon.CreateCell("Sheet1", IIf(Val(ds.Tables(0).Rows(0).Item("AssociateTypeID")) > 1, "Customer", "Vendor") & " : " + Trim(drPO.Item("AssoName2")), colIndex, rowIndex, , , styleIndex)

        colIndex += 1 : styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Numeric2, 10)
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, , BorderStyleValues.Hair)
        openXMLCommon.CreateCell("Sheet1", Trim(drPO.Item("vInvoiceValue")), colIndex, rowIndex, , "N", styleIndex)


        colIndex += 1 : styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Numeric2, 10)
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, , BorderStyleValues.Hair)
        openXMLCommon.CreateCell("Sheet1", Trim(drPO.Item("DNAmount")), colIndex, rowIndex, , "N", styleIndex)


        colIndex += 1 : styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 10)
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, , BorderStyleValues.Hair)
        openXMLCommon.CreateCell("Sheet1", Trim(drPO.Item("DepartmentName")), colIndex, rowIndex, , , styleIndex)
        openXMLCommon.SetRowHeight("Sheet1", rowIndex, 15)


        '' Commission % / Amt.
        'strComm = Split(Trim(drPO.Item("Commission")), "~")
        'If strComm.Length > 1 Then
        '    strCommType = IIf(strComm(1) = "0", "%", "Amt.")
        'Else
        '    strCommType = "%"
        'End If
        'colIndex += 1 : styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Numeric2, 10)
        'styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, , BorderStyleValues.Hair)
        'openXMLCommon.CreateCell("Sheet1", strComm(0) & " " & strCommType, colIndex, rowIndex, , , openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, , HorizontalAlignmentValues.Right))
        'openXMLCommon.SetRowHeight("Sheet1", rowIndex, 15)


        rowIndex += 1 : colIndex = 1

        openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell("Sheet1", "P. O. # : " + Trim(drPO.Item("PONODetails")), colIndex, rowIndex, , , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
        'openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex)
        openXMLCommon.SetRowHeight("Sheet1", rowIndex, 15)

        rowIndex += 1 : colIndex = 1

        openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell("Sheet1", "INV. # : " + Trim(drPO.Item("InvNo")), colIndex, rowIndex, , , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
        'openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex)
        openXMLCommon.SetRowHeight("Sheet1", rowIndex, 15)

        rowIndex += 1 : colIndex = 1

        openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell("Sheet1", "B/L # : " + Trim(drPO.Item("AWBNo")), colIndex, rowIndex, , , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
        'openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex)
        openXMLCommon.SetRowHeight("Sheet1", rowIndex, 15)

        rowIndex += 1 : colIndex = 1 : styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 10)
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, , BorderStyleValues.Thin)

        openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell("Sheet1", "CON # : " + Trim(drPO.Item("ContainerNo")), colIndex, rowIndex, , , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
        'openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex)
        openXMLCommon.SetRowHeight("Sheet1", rowIndex, 15)

    End Sub

    Private Sub PopulateTotalRow_PortWise(ByVal dblTDNAmount As Double)
        Dim strContent As String = ""
        Dim dblGrandTotal As Double

        rowIndex += 1 : colIndex = 1

        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Numeric2, 10, , True)
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, _
                                                                BorderStyleValues.Thin, BorderStyleValues.Thin)
        styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center, HorizontalAlignmentValues.Right)

        openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell("Sheet1", "Total " & ds.Tables(0).Rows(0)("CurrencyName"), colIndex, rowIndex, , , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell("Sheet1", "=Sum(C9:C" & rowIndex - 1 & ")", colIndex, rowIndex, , , styleIndex, , , , , True) : colIndex += 1
        openXMLCommon.CreateCell("Sheet1", "=Sum(D9:D" & rowIndex - 1 & ")", colIndex, rowIndex, , "N", styleIndex, , , , , True) : colIndex += 1
        'openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex)
        openXMLCommon.SetRowHeight("Sheet1", rowIndex, 28)


        ' ------ Populate Tax Details -------------------------------------
        dblGrandTotal = dblTDNAmount
        strValue2 = "=Sum(D" & rowIndex

        For i = 0 To ds.Tables(2).Rows.Count - 1
            rowIndex += 1 : colIndex = 1
            styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center)
            strValue = Trim(ds.Tables(2).Rows(i)("TaxHeadName")) & IIf(Val(ds.Tables(2).Rows(i)("TaxFormulaType")) = 0, " @ " & Val(ds.Tables(2).Rows(i)("TaxFormulaValue")) & "%", "")

            openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 3, rowIndex)

            If ds.Tables(2).Rows(i)("TaxFormulaType") = 0 Then
                strValue = "=D" & (rowIndex - (i + 1)) & "*" & Val(ds.Tables(2).Rows(i)("TaxFormulaValue")) & "%"
            Else : strValue = Val(ds.Tables(2).Rows(i)("TaxFormulaValue"))
            End If

            styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center, HorizontalAlignmentValues.Right)
            openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, , , styleIndex, , , , , True) : colIndex += 1
            'openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex)
            openXMLCommon.SetRowHeight("Sheet1", rowIndex, 28)
            dblGrandTotal += IIf(Val(ds.Tables(2).Rows(i)("TaxFormulaType")) = 0, (dblTDNAmount * Val(ds.Tables(2).Rows(i)("TaxFormulaValue"))) / 100, Val(ds.Tables(2).Rows(i)("TaxFormulaValue")))
        Next
        strValue2 &= ":D" & rowIndex & ")"
        ' -----------------------------------------------------------------


        ' ------ Populate Grand Total -------------------------------------
        If ds.Tables(2).Rows.Count > 0 Then
            rowIndex += 1 : colIndex = 1
            styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center)

            openXMLCommon.CreateCell("Sheet1", "Grand Total - " & Trim(ds.Tables(0).Rows(0).Item("CurrencyName")), colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 3, rowIndex)

            styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center, HorizontalAlignmentValues.Right)
            openXMLCommon.CreateCell("Sheet1", strValue2, colIndex, rowIndex, , , styleIndex, , , , , True) : colIndex += 1
            'openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex)
            openXMLCommon.SetRowHeight("Sheet1", rowIndex, 28)

        End If
        ' -----------------------------------------------------------------


        ' Total in Words
        strValue = RepPDfView.FrontObject.AmountToWords(Microsoft.VisualBasic.Strings.Format(dblGrandTotal, "#.##"), ds.Tables(0).Rows(0)("SubCurrency"))
        If Trim(strValue) = "" Then Exit Sub

        strValue2 = Trim(ds.Tables(0).Rows(0).Item("CurrencyName"))
        If Trim(strValue2) <> "" And Trim(strValue) <> "" Then
            strValue = strValue2 & " " & strValue
        End If

        If intDNAmtColumn < 0 Then
            strValue = "=""TOTAL: " & Trim(ds.Tables(0).Rows(0).Item("CurrencyName")) & " ""&" & "Text(D" & rowIndex & ",""0.00"")" _
                & " &"" (i.e., " & UCase(strValue) & " ONLY)"""
        Else : strValue = "(TOTAL " & UCase(strValue) & " ONLY)"
        End If

        rowIndex += 1 : colIndex = 1

        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.BoldWrap, 10, , True)
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, _
                                                                BorderStyleValues.Thin, BorderStyleValues.Thin)

        openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, , , styleIndex, , , , , True) : colIndex += 1
        openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
        'openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 5, rowIndex)
        openXMLCommon.SetRowHeight("Sheet1", rowIndex, 30)
    End Sub

    Private Sub PopulateFooter_PortWise()
        Dim strContent As String = ""

        rowIndex += 1 : colIndex = 1
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.BoldAllCenter, 10, , True)
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, _
                                                                BorderStyleValues.Thin, BorderStyleValues.Thin)
        'styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center, HorizontalAlignmentValues.Center)

        If Trim(ds.Tables(0).Rows(0).Item("DivisionCode")) <> "" Then
            openXMLCommon.CreateCell("Sheet1", "GSTIN (ICPL-" & Trim(ds.Tables(0).Rows(0).Item("DivisionName")) & ") : " & Trim(ds.Tables(0).Rows(0).Item("GSTIN")), colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 2, rowIndex)

            openXMLCommon.CreateCell("Sheet1", "Service receiver (" & Trim(ds.Tables(0).Rows(0)("CustCode")) & ") GSTIN : " & Chr(13) & "Not applicable", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 3, rowIndex, 4, rowIndex)

            openXMLCommon.CreateCell("Sheet1", "PAN (ICPL) : " & Trim(ds.Tables(0).Rows(0).Item("DivPAN")), colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 5, rowIndex, 5, rowIndex)
            openXMLCommon.SetRowHeight("Sheet1", rowIndex, 28)
        Else
            openXMLCommon.CreateCell("Sheet1", "SERVICE TAX NO. - " & Trim(ds.Tables(0).Rows(0).Item("Company_ST")), colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 2, rowIndex)

            openXMLCommon.CreateCell("Sheet1", "REGISTRATION CATEGORY - BUSINESS AUXILIARY", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 3, rowIndex, 4, rowIndex)

            openXMLCommon.CreateCell("Sheet1", "PAN NO. - " & Trim(ds.Tables(0).Rows(0).Item("Company_PAN")), colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 5, rowIndex, 5, rowIndex)
            openXMLCommon.SetRowHeight("Sheet1", rowIndex, 28)
        End If
        If Trim(ds.Tables(0).Rows(0).Item("DivisionCode")) = "DC" Then
            rowIndex += 1 : colIndex = 1
            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.BoldWrap, 10, , True)
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, _
                                                                    BorderStyleValues.Thin, BorderStyleValues.Thin)
            styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center)
            openXMLCommon.CreateCell("Sheet1", "SUPPLY MEANT FOR EXPORT UNDER LETTER OF UNDERTAKING WITHOUT PAYMENT OF INTEGRATED TAX ", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 5, rowIndex)
            openXMLCommon.SetRowHeight("Sheet1", rowIndex, 28)
        End If

        If Trim(ds.Tables(0).Rows(0).Item("DivisionCode")) <> "" Then
            rowIndex += 1 : colIndex = 1
            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.BoldWrap, 10, , True)
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, _
                                                                    BorderStyleValues.Thin, BorderStyleValues.Thin)
            styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center)
            openXMLCommon.CreateCell("Sheet1", "NO TAX IS PAYABLE UNDER REVERSE CHARGE ", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 5, rowIndex)
            openXMLCommon.SetRowHeight("Sheet1", rowIndex, 28)
        End If
        ' ------ Populate Payment Details ---------------------------------
        rowIndex += 1 : colIndex = 1
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , , , )
        styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, )
        openXMLCommon.CreateCell("Sheet1", "PAYMENT DETAILS:", colIndex, rowIndex, , , openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 11, , True)) : colIndex += 1
        openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 5, rowIndex)
        openXMLCommon.SetRowHeight("Sheet1", rowIndex, 21)

        rowIndex += 1 : colIndex = 1
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, , , , )
        strValue = "ACCOUNT DETAILS FOR REMITTANCE: " & Trim(ds.Tables(0).Rows(0).Item("PaymentDetails"))
        openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, , , openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Wrap, 10, , False)) : colIndex += 1
        openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 5, rowIndex)
        openXMLCommon.SetRowHeight("Sheet1", rowIndex, 39)
        ' -----------------------------------------------------------------

        If Trim(ds.Tables(0).Rows(0).Item("DivisionCode")) <> "" Then
            rowIndex += 2 : colIndex = 1
            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.BoldWrap, 10, , True)
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, _
                                                                    BorderStyleValues.Thin, BorderStyleValues.Thin)
            styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center, HorizontalAlignmentValues.Center)
            openXMLCommon.CreateCell("Sheet1", "Registered Office Address : " & ds.Tables(0).Rows(0).Item("OfficeAddress").ToString().Substring(0, ds.Tables(0).Rows(0).Item("OfficeAddress").ToString().IndexOf("Phone")), colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 5, rowIndex)
            openXMLCommon.SetRowHeight("Sheet1", rowIndex, 28)

        End If

        ' ------ Populate Signature ---------------------------------------
        rowIndex += 2 : colIndex = 5
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.DefaultRightAlign, 10, , False)
        openXMLCommon.CreateCell("Sheet1", "SIGNED:", colIndex, rowIndex, , , styleIndex) : colIndex += 1
        ' -----------------------------------------------------------------
    End Sub

#End Region

End Class