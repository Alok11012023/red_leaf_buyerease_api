Partial Public Class ExcelViaHTML

#Region " Load Data "
    Public Sub LoadData_PortWise()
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
        ds.Tables(0).Rows(0).Item("CompanyAddress") = RepPDfView.FrontObject.BuildAddress(ds.Tables(0).Rows(0), "Company", True, True, , True)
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

#Region " Generate Report Data "
    Private Sub MakeExcelViaHTML_PortWise()
        Dim strPath, strFile, strContent As String

        strPath = RepPDfView.CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "Temp\"
        strFile = "Commission_Note_" & strDNHdrID & "_" & Format(Now, "yyyyMMddhhmmss") & ".xls"
        RepPDfView.ReportName = strFile

        strContent = CommonHTML.BuildFileContent(BuildContent_PortWise())

        CommonHTML.CreateHTMLFile(strFile, strPath, strContent)

    End Sub

    Private Function BuildContent_PortWise() As String
        Dim strContent As String = ""

        ' ------ Populate Header ------------------------------------------
        strContent &= PopulateHeader_PortWise()
        ' -----------------------------------------------------------------

        ' ------ Populate Column Heading ----------------------------------
        strContent &= PopulateColumnHeading_PortWise()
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

            For intLoop = 0 To drRow.Length - 1
                strContent &= "               <tr>" & vbNewLine
                dblTDNAmount += Val(drRow(intLoop).Item("DNAmount"))
                strContent &= PopulateRowData_PortWise(drRow(intLoop))
                strContent &= "               </tr>" & vbNewLine
                intOuterLoop += 1
            Next
        End While
        ' -----------------------------------------------------------------

        ' ------ Populate Total Row ---------------------------------------
        strContent &= PopulateTotalRow_PortWise(dblTDNAmount)
        ' -----------------------------------------------------------------

        ' ------ Populate Footer ------------------------------------------
        strContent &= PopulateFooter_PortWise()
        ' -----------------------------------------------------------------       
        Return strContent
    End Function

    Private Function PopulateHeader_PortWise() As String
        Dim strContent As String = ""

        strContent &= "               <tr>" & vbNewLine
        ' ------ Populate Row Company Name & Address ----------------------
        strValue = Trim(ds.Tables(0).Rows(0).Item("CompanyName"))
        strContent &= CommonHTML.BuildCellContent(strValue, "", "", "Arial", "20px", "bold", "top", "center", intColCount)
        strContent &= "               </tr>" & vbNewLine
        strContent &= "               <tr>" & vbNewLine
        strValue = Trim(ds.Tables(0).Rows(0).Item("CompanyAddress"))
        strContent &= Replace(CommonHTML.BuildCellContent(strValue, "", "45px", "Arial", "15px", "normal", "top", "center", intColCount), Chr(13), "<br />")
        ' -----------------------------------------------------------------
        strContent &= "               </tr>" & vbNewLine
        strContent &= "               <tr>" & vbNewLine
        ' ------ Populate Row 1 -------------------------------------------
        strValue = Trim(ds.Tables(0).Rows(0).Item("AssoName"))
        strContent &= CommonHTML.BuildCellContent(strValue, "", "", "Arial", "15px", "bold", "top", "left", intColCount - 3)

        strValue = "INV#: " & Trim(ds.Tables(0).Rows(0).Item("DNNo"))
        strContent &= CommonHTML.BuildCellContent(strValue, "", "", "Arial", "15px", "bold", "top", "right", 3)
        ' -----------------------------------------------------------------
        strContent &= "               </tr>" & vbNewLine
        strContent &= "               <tr>" & vbNewLine
        ' ------ Populate Row 2 -------------------------------------------
        strValue = Trim(ds.Tables(0).Rows(0).Item("AssoAddress"))
        strContent &= CommonHTML.BuildCellContent(strValue, "", "45px", "Arial", "15px", "bold", "top", "left", intColCount - 3)

        strValue = "Date: " & RepPDfView.CommonFxn.DateCheck.DateToString(ds.Tables(0).Rows(0).Item("DNDt"), 1, True, True)
        strContent &= CommonHTML.BuildCellContent(strValue, "", "", "Arial", "15px", "bold", "top", "right", 3)
        ' -----------------------------------------------------------------
        strContent &= "               </tr>" & vbNewLine

        ' ------ Populate Row 3 & 4 --------------------------------------- 
        strContent &= "               <tr>" & vbNewLine
        strContent &= CommonHTML.BuildCellContent("ATTN:", "", "", "Arial", "15px", "bold", "top", "left")
        strValue = Trim(ds.Tables(0).Rows(0).Item("AssoContactName"))
        If Trim(strValue) <> "" Then
            ' ------ Populate Row 3 -------------------------------------------
            strContent &= CommonHTML.BuildCellContent(strValue, "", "", "Arial", "15px", "normal", "top", "left", intColCount - 1)
            ' ----------------------------------------------------------------- 
        End If
        strContent &= "               </tr>" & vbNewLine

        strValue = Trim(ds.Tables(0).Rows(0).Item("DepartmentName"))
        If Trim(strValue) <> "" Then
            strContent &= "               <tr>" & vbNewLine
            ' ------ Populate Row 4 -------------------------------------------
            strContent &= CommonHTML.BuildCellContent("", "", "", "Arial", "15px", "normal", "top", "left", 1)
            strContent &= CommonHTML.BuildCellContent(strValue, "", "", "Arial", "15px", "normal", "top", "left", intColCount - 1)
            ' ----------------------------------------------------------------- 
            strContent &= "               </tr>" & vbNewLine
        End If
        ' -----------------------------------------------------------------

        strValue = Trim(ds.Tables(1).Rows(0).Item("ShipTo"))
        If Trim(strValue) <> "" Then
            strValue = "SHIPMENT SEND TO PORT : " & Trim(ds.Tables(1).Rows(0)("ShipToName")).ToUpper()
            strContent &= "               <tr>" & vbNewLine
            ' ------ Populate Row 5 -------------------------------------------
            strContent &= CommonHTML.BuildCellContent(strValue, "", "", "Arial", "15px", "normal", "top", "left", intColCount)
            ' ----------------------------------------------------------------- 
            strContent &= "               </tr>" & vbNewLine
        End If
        ' -----------------------------------------------------------------
        Return strContent
    End Function

    Private Function PopulateColumnHeading_PortWise() As String
        Dim hasCommissionValue As Boolean
        Dim strContent As String

        strContent = ""
        hasCommissionValue = False
        intDNAmtColumn = -1

        strContent &= "               <tr>" & vbNewLine
        strContent &= CommonHTML.BuildCellContent("Sr. No.", "", "", "Arial", "15px", "bold", "top", "center", 1, 1, "1px solid #000000", "1px solid #000000", "1px solid #000000", "1px solid #000000")
        strContent &= CommonHTML.BuildCellContent("Details", "", "", "Arial", "15px", "bold", "top", "center", 1, 1, "1px solid #000000", "1px solid #000000", "1px solid #000000", "1px solid #000000")
        strContent &= CommonHTML.BuildCellContent("SHIPMENT VALUE " & ds.Tables(0).Rows(0)("CurrencyName"), "", "", "Arial", "15px", "bold", "top", "center", 1, 1, "1px solid #000000", "1px solid #000000", "1px solid #000000", "1px solid #000000")
        strContent &= CommonHTML.BuildCellContent("COMMISSION AMOUNT " & ds.Tables(0).Rows(0)("CurrencyName"), "", "", "Arial", "15px", "bold", "top", "center", 1, 1, "1px solid #000000", "1px solid #000000", "1px solid #000000", "1px solid #000000")
        strContent &= CommonHTML.BuildCellContent("DEPARTMENT", "", "", "Arial", "15px", "bold", "top", "center", 1, 1, "1px solid #000000", "1px solid #000000", "1px solid #000000", "1px solid #000000")
        strContent &= "               </tr>" & vbNewLine

        Return strContent
    End Function

    Private Function PopulateRowData_PortWise(ByVal drPO As DataRow) As String
        Dim strContent As String
        strContent = ""
        iSr += 1

        strContent &= CommonHTML.BuildCellContent(Format(iSr, "0"), "", "", "Arial", "15px", "normal", "top", "center", 1, 5, "1px solid #000000", "1px solid #000000", "1px solid #000000", "1px solid #000000")
        strContent &= CommonHTML.BuildCellContent(IIf(Val(ds.Tables(0).Rows(0).Item("AssociateTypeID")) > 1, "Customer", "Vendor") & " : " + Trim(drPO.Item("AssoName2")), "", "", "Arial", "15px", "normal", "top", "center", 1, 1, "1px solid #000000", "1px solid #000000", "1px solid #000000", "1px solid #000000")

        strContent &= CommonHTML.BuildCellContent(Trim(drPO.Item("vInvoiceValue")), "", "", "Arial", "15px", "normal", "top", "center", 1, 5, "1px solid #000000", "1px solid #000000", "1px solid #000000", "1px solid #000000")
        strContent &= CommonHTML.BuildCellContent(Trim(drPO.Item("DNAmount")), "", "", "Arial", "15px", "normal", "top", "center", 1, 5, "1px solid #000000", "1px solid #000000", "1px solid #000000", "1px solid #000000")
        strContent &= CommonHTML.BuildCellContent(Trim(drPO.Item("DepartmentName")), "", "", "Arial", "15px", "normal", "top", "center", 1, 5, "1px solid #000000", "1px solid #000000", "1px solid #000000", "1px solid #000000")

        strContent &= "               <tr>" & vbNewLine
        strContent &= CommonHTML.BuildCellContent("P. O. # : " + Trim(drPO.Item("PONODetails")), "", "", "Arial", "15px", "normal", "top", "center", 1, 1, "1px solid #000000", "1px solid #000000", "1px solid #000000", "1px solid #000000")
        strContent &= "               </tr>" & vbNewLine
        strContent &= "               <tr>" & vbNewLine
        strContent &= CommonHTML.BuildCellContent("INV. # : " + Trim(drPO.Item("InvNo")), "", "", "Arial", "15px", "normal", "top", "center", 1, 1, "1px solid #000000", "1px solid #000000", "1px solid #000000", "1px solid #000000")
        strContent &= "               </tr>" & vbNewLine
        strContent &= "               <tr>" & vbNewLine
        strContent &= CommonHTML.BuildCellContent("B/L # : " + Trim(drPO.Item("AWBNo")), "", "", "Arial", "15px", "normal", "top", "center", 1, 1, "1px solid #000000", "1px solid #000000", "1px solid #000000", "1px solid #000000")
        strContent &= "               </tr>" & vbNewLine
        strContent &= "               <tr>" & vbNewLine
        strContent &= CommonHTML.BuildCellContent("CON # : " + Trim(drPO.Item("ContainerNo")), "", "", "Arial", "15px", "normal", "top", "center", 1, 1, "1px solid #000000", "1px solid #000000", "1px solid #000000", "1px solid #000000")
        strContent &= "               </tr>" & vbNewLine

        Return strContent
    End Function

    Private Function PopulateTotalRow_PortWise(ByVal dblTDNAmount As Double) As String
        Dim strContent As String = ""

        strContent &= "               <tr>" & vbNewLine
        strContent &= CommonHTML.BuildCellContent("", "", "", "Arial", "15px", "normal", "top", "center", 1, 1, "1px solid #000000", "1px solid #000000", "1px solid #000000", "1px solid #000000")
        strContent &= CommonHTML.BuildCellContent("Total " & ds.Tables(0).Rows(0)("CurrencyName"), "", "", "Arial", "15px", "bold", "top", "left", 1, 1, "1px solid #000000", "1px solid #000000", "1px solid #000000", "1px solid #000000")
        strContent &= CommonHTML.BuildCellContent("", "", "", "Arial", "15px", "normal", "top", "left", 1, 1, "1px solid #000000", "1px solid #000000", "1px solid #000000", "1px solid #000000")
        strContent &= CommonHTML.BuildCellContent("", "", "", "Arial", "15px", "normal", "top", "left", 1, 1, "1px solid #000000", "1px solid #000000", "1px solid #000000", "1px solid #000000")
        strContent &= CommonHTML.BuildCellContent(dblTDNAmount.ToString("##,##0.00"), "", "", "Arial", "15px", "normal", "top", "left", 1, 1, "1px solid #000000", "1px solid #000000", "1px solid #000000", "1px solid #000000")
        strContent &= "               </tr>" & vbNewLine

        strValue = RepPDfView.FrontObject.AmountToWords(dblTDNAmount.ToString())
        If Trim(strValue) = "" Then Return strContent

        strValue2 = Trim(ds.Tables(0).Rows(0).Item("CurrencyName"))
        If Trim(strValue2) <> "" And Trim(strValue) <> "" Then
            strValue = strValue2 & " " & strValue
        End If

        If intDNAmtColumn < 0 Then
            strValue = "TOTAL: " & Trim(ds.Tables(0).Rows(0).Item("CurrencyName")) & Format(dblTDNAmount, "##,##0.00") _
                & " (i.e., " & UCase(strValue) & " ONLY)"
        Else : strValue = "(TOTAL " & UCase(strValue) & " ONLY)"
        End If
        strContent &= "               <tr>" & vbNewLine
        strContent &= CommonHTML.BuildCellContent(strValue, "", "", "Arial", "15px", "bold", "top", "left", intColCount, 1, "1px solid #000000", "1px solid #000000", "1px solid #000000", "1px solid #000000")
        strContent &= "               </tr>" & vbNewLine

        Return strContent
    End Function

    Private Function PopulateFooter_PortWise() As String
        Dim strContent As String = ""
        ' ------ Populate Payment Details ---------------------------------

        strContent &= "               <tr>" & vbNewLine
        strContent &= CommonHTML.BuildCellContent("PAYMENT DETAILS:", "", "", "Arial", "15px", "bold", "top", "left", intColCount - 3)
        strContent &= CommonHTML.BuildCellContent("", "", "", "Arial", "15px", "bold", "top", "left", 3)
        strContent &= "               </tr>" & vbNewLine

        strContent &= "               <tr>" & vbNewLine
        strValue = Trim(ds.Tables(0).Rows(0).Item("PaymentDetails"))
        strContent &= CommonHTML.BuildCellContent(strValue, "", "45px", "Arial", "15px", "normal", "top", "left", intColCount - 3)
        strContent &= CommonHTML.BuildCellContent("", "", "45px", "Arial", "15px", "bold", "top", "left", 3)
        strContent &= "               </tr>" & vbNewLine
        ' -----------------------------------------------------------------

        ' ------ Populate Signature ---------------------------------------

        strContent &= "               <tr>" & vbNewLine
        strContent &= CommonHTML.BuildCellContent("", "", "45px", "Arial", "15px", "normal", "top", "left", intColCount - 3)
        strContent &= CommonHTML.BuildCellContent("SIGNED", "", "", "Arial", "15px", "normal", "top", "left", 3)
        strContent &= "               </tr>" & vbNewLine
        ' -----------------------------------------------------------------

        Return strContent
    End Function

#End Region

End Class
