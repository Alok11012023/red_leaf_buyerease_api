Imports DocumentFormat.OpenXml.Spreadsheet

Partial Public Class DebitNote_Excel
    Dim iShowCommValueFor As Integer
    Public getDigitalSign_ As String = ""
#Region " Load Data "
    Private Sub LoadData_CommissionNote()
        Dim strQuery As String

        ' ====== Load Data =================================================================================
        ' ------ Load Commission Note Header ------------------------------
        strQuery = " Select DNHdr.pRowID As HeaderID, DNHdr.DNNo, DNHdr.DNRefNo, DNHdr.DNDt, " & _
            " DNHdr.DNDueDt, DNHdr.DNAmount, DNHdr.DNRemarks, DNHdr.AutoCompute,  " & _
            " DNHdr.AssociateTypeID, sys.SubDescr As AssociateTypeName, " & _
            " " & _
            " ISNULL(DNHdr.AssoID,'') As AssoID, ISNULL(gdAsso.Abbrv,'') As CustCode," & _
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
            " ISNULL(gdCompanyOfficeAddr.Address,'') As Office2Address, ISNULL(gdCompanyOfficeAddr.City,'') As Office2City, " & _
            " ISNULL(gdCompanyOfficeAddr.Zip,'') As Office2Zip, ISNULL(gdCompanyOfficeAddr.State,'') As Office2State, " & _
            " ISNULL(gdCompanyOfficeAddr.CountryID,'') As Office2CountryID, ISNULL(gdOffice2AddrCountry.MainDescr,'') As Office2CountryDescr, " & _
            " ISNULL(gdCompanyOfficeAddr.CountryCode,'') As Office2CountryCode, ISNULL(gdCompanyOfficeAddr.CityCode,'') As Office2CityCode, " & _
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
            " Convert(varchar(max), '') As Commission_Page, Convert(varchar(max), '') As PaymentDetails, " & _
            " ISNULL(DNHdr.DivisionCode,'') As DivisionCode, ISNULL(gdDivision.TIN,'') As GSTIN, ISNULL(gdDivision.ST,'') As STNo,  " & _
            " ISNULL(gdDivision.DisplayName,'') As DivisionName, ISNULL(gdDivision.PAN,'') As DivPAN " & _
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
            " Left join AssoContact gdAssoContact on gdAssoContact.pRowID = ISNULL(DNHdr.AssoFinanceID, DNHdr.AssoContactID) " & _
            " " & _
            " Left Join AssoHeader gdDivision on ISNULL(gdDivision.Abbrv,'') = ISNULL(DNHdr.DivisionCode,'') And gdDivision.CategoryID IS NOT NULL " & _
            " " & _
            " Left Join AssoHeader gdCompany on gdCompany.pRowID = DNHdr.CompanyID  " & _
            " Left Join AssoAddress gdCompanyAddr on gdCompanyAddr.AddrType = '01' " & _
            "       And gdCompanyAddr.AssoID = Case When ISNULL(DNHdr.DivisionCode,'') <> '' Then gdDivision.pRowID Else gdCompany.pRowID End " & _
            " Left Join AssoAddress gdCompanyOfficeAddr on gdCompanyOfficeAddr.AddrType = '25' And gdCompanyOfficeAddr.AssoID = gdCompany.pRowID " & _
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
            " Left Join GenMst gdOffice2AddrCountry on gdOffice2AddrCountry.pGenRowID = gdOfficeAddr.CountryID    " & _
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
            "       ShipToName = (Case ISNULL(gdShipToAddr.Name,'') When '' Then ISNULL(gdShipToAddr.DisplayName,'') Else ISNULL(gdShipToAddr.Name,'') End), " & _
            "       ShipToState = ISNULL(gdShipToAddr.State,''), ShipToCountry = ISNULL(gdShiptoCountry.MainDescr,''), " & _
            "       ISNULL(gdPortD.MainDescr,'') As Port_of_Discharge, " & _
            "       Convert(varchar(100),'') As Color_, " & _
            "       Convert(varchar(100), '') As Customer_PO_No, Convert(varchar(100), '') As Customer_Department, " & _
            "       Convert(varchar(100), '') As Customer_Item_Ref, Convert(Money,0) As Shipped_Qty, Convert(Money,0) As Price_Per_Unit, " & _
            "       Convert(Money,0) As Commission_Page " & _
            "       " & _
            " From DNDtl " & _
            " Inner Join DNHdr on DNHdr.pRowID = DNDtl.DNHdrID " & _
            " Inner Join DNInvoiceDtl dn on DNHdr.AssociateTypeID = dn.AssociateTypeID " & _
            "       And DNHdr.AssoID = dn.AssoID And DNDtl.InvHdrID = dn.InvHdrID " & _
            " Inner join InvoiceHdr iHdr on iHdr.pRowID = DNDtl.InvHdrID " & _
            " Left join VesselAWBDtl vAWB on vAWB.pRowID = iHdr.AWBNo " & _
            " Left Join VesselHeader vsl On vsl.pRowID = vAWB.VesselHdrID " & _
            " Inner Join sysData22 sys on sys.GenID='31' And sys.MainID='10' And sys.SubID = dn.AssociateTypeID  " & _
            " Inner Join AssoHeader gdAsso2 On gdAsso2.pRowID = dn.AssoID2 " & _
            " Left Join AssoAddress gdShipToAddr on gdShipToAddr.pRowID = iHdr.ShipTo " & _
            " Left join GenMst gdShiptoCountry on gdShiptoCountry.pGenRowID = gdShipToAddr.CountryID " & _
            " Left Join GenMst gdCurr on gdCurr.pGenRowID = iHdr.CurrencyID " & _
            " Left Join GenMst gdPortD On gdPortD.pGenRowID = iHdr.PortofDischarge " & _
            " Where DNDtl.DNHdrID = '" & Trim(strDNHdrID) & "' "
        ' -----------------------------------------------------------------

        ' ------ Load Invoice - PO & Item Details -------------------------
        strQuery &= "         " & Chr(253) & " " & _
            " Select t.*, Commission_Value = t.CurrConv * Case When t.Commission_Type = 0 Then ((t.Shipped_Qty * t.Price_Per_Unit) * t.Commission_Page) / 100 Else t.Commission_Page End " & _
            " From (" & _
            "       Select DNDtl.InvHdrID As _h_InvHdrID, " & _
            "       Customer_PO_No = (Case When ISNULL(POHdr.BuyerPONo,'') <> '' Then ISNULL(POHdr.BuyerPONo,'') " & _
            "                        + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END)  Else ISNULL(POHdr.IIPONo,'') End), " & _
            "       ISNULL(gdDept.MainDescr,'') As Customer_Department, " & _
            "       ISNULL(gdHdrClr.MainDescr,'') As Color_, " & _
            "       Customer_Item_Ref = (Case When ISNULL(POItemHdr.CustomerItemRef,'') <> '' Then ISNULL(POItemHdr.CustomerItemRef,'') Else ISNULL(im.ItemNo,'') End), " & _
            "       Customer_Item_Descr = (Case When ISNULL(POItemHdr.CustomerItemDescr,'') <> '' Then ISNULL(POItemHdr.CustomerItemDescr,'') Else ISNULL(im.Itemdescr,'') End), " & _
            "       iDtl.ShippedQty As Shipped_Qty, iDtl.Price As Price_Per_Unit, " & _
            "       Commission_Page = (Case When Convert(int,DNHdr.AssociateTypeID) > 1 Then ISNULL(POItemHdr.CommissionVendorPage,0) Else ISNULL(POItemHdr.CommissionCustomerPage,0) End) * (Case ISNULL(DNHdr.DivisionCode,'') When 'PM' Then ISNULL(cust.PMPage,100) When 'DC' Then ISNULL(cust.DCPage,100) Else 100 End) / 100, " & _
            "       Commission_Type = (Case When Convert(int,DNHdr.AssociateTypeID) > 1 Then ISNULL(POItemHdr.VendorComAmtType,0) Else ISNULL(POItemHdr.CustomerComAmtType,0) End), " & _
            "       ISNULL(DNDtl.CurrConv,1) As CurrConv, iDtl.ShippedQty * ISNULL(iDtl.AvgPrice,iDtl.Price) As Invoice_Value,  iDtl.ShippedQty * ISNULL(iDtl.AvgPrice,iDtl.Price) As Total_Invoice_Net_Value" & _
            "       " & _
            "       From DNDtl " & _
            "       Inner Join DNHdr on DNHdr.pRowID = DNDtl.DNHdrID " & _
            "       Left Join AssoHeader cust On cust.pRowID = DNHdr.AssoID " & _
            "       Inner join InvoiceHdr iHdr on iHdr.pRowID = DNDtl.InvHdrID " & _
            "       Inner join InvoicePODtl iDtl on iDtl.InvHdrID = iHdr.pRowID " & _
            "       Inner join POItemHdr on POItemHdr.pRowID = iDtl.POItemHdrID " & _
            "       Left join GenMst gdHdrClr On gdHdrClr.pGenRowID = POItemHdr.ColorID And gdHdrClr.GenID = '010' " & _
            "       Inner join POHdr on POHdr.pRowID = POItemHdr.POID " & _
            "       Left Join ItemMst im On im.pRowID = POItemHdr.ItemID " & _
            "       Left Join AssoDepartment AssoDept on AssoDept.AssoID = DNHdr.AssoID and AssoDept.pRowID = POHdr.DeptID " & _
            "       Left Join GenMst gdDept On gdDept.pGenRowID = AssoDept.DeptID  " & _
            "       Where DNDtl.DNHdrID = '" & Trim(strDNHdrID) & "' " & _
            " ) t Order by Customer_PO_No"
        ' -----------------------------------------------------------------

        ' ------ Load Invoice Details -------------------------------------
        strQuery &= "         " & Chr(253) & " "
        strQuery &= " Select VTax.pRowID As Row_ID, Isnull(VTax.InvoiceHdrID,'') As InvoiceHdrID, VTax.TaxHeadID, Isnull(MainDescr,'') As TaxHeadName, " & _
            " Isnull(VTax.SeqNo,0) As SeqNo, Isnull(VTax.TaxFormulaType,0) As TaxFormulaType, " & _
            " Isnull(VTax.TaxFormulaValue,0) As TaxFormulaValue, Isnull(TaxCalculateValue,0) As TaxCalculateValue, VTax.recEnable, VTax.recDirty " & _
            " From CommisionNoteTaxCalculation VTax " & _
            " Left Join GenMst Gen on Gen.pGenRowID=VTax.TaxHeadID   " & _
            " Where " & _
            " Gen.GenID='115' And VTax.recEnable=1 " & _
            " And Isnull(VTax.InvoiceHdrID,'') = '" & Trim(strDNHdrID) & "' "
        ' -----------------------------------------------------------------

        ds = RepPDfView.CommonFxn.GetData(strQuery)
            ' ==================================================================================================

        ' ----- Setting for Commission Value ------------------------------
        iShowCommValueFor = IIf(dtColumn.Select("FieldName = 'Customer_Item_Ref'").Length > 0, 3, IIf(dtColumn.Select("FieldName = 'Customer_PO_No'").Length > 0, 2, 1))
        If iShowCommValueFor = 1 Then   ' 1 = Invoice wise, 2 = PO wise, 3 = Item wise
            Dim dr As DataRow()
            dr = dtColumn.Select("FieldName = 'Commission_Value'")
            If dr.Length > 0 Then dr(0)("IsDefault") = 1

            dr = dtColumn.Select("FieldName = 'Invoice_Value'")
            If dr.Length > 0 Then dr(0)("IsDefault") = 1

            dr = dtColumn.Select("FieldName = 'Total_Invoice_Net_Value'")
            If dr.Length > 0 Then dr(0)("IsDefault") = 1
        End If
        ' -----------------------------------------------------------------

        ' ====== Populate Data ====================================================================================
        If Trim(ds.Tables(0).Rows(0).Item("Company_CIN")) = "" AndAlso Trim(CommonFxn.Company.Company.Item("Company_CIN")) <> "" Then
            ds.Tables(0).Rows(0).Item("Company_CIN") = Trim(CommonFxn.Company.Company.Item("Company_CIN"))
        End If
        ' ------ Build Address --------------------------------------------
        ds.Tables(0).Rows(0).Item("OfficeAddress") = RepPDfView.FrontObject.BuildAddress(ds.Tables(0).Rows(0), "Office", True, True, , False)
        ds.Tables(0).Rows(0).Item("Office2Address") = RepPDfView.FrontObject.BuildAddress(ds.Tables(0).Rows(0), "Office2", False, False, , False)
        ds.Tables(0).Rows(0).Item("CompanyAddress") = RepPDfView.FrontObject.BuildAddress(ds.Tables(0).Rows(0), "Company", True, True, , True, True, True, False)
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
        'strValue = "KINDLY REMIT THIS AMOUNT TO OUR "
        strValue2 = Trim(ds.Tables(0).Rows(0).Item("BankAccountNo"))
        If Trim(strValue2) = "" Then strValue2 = Replace(Space(15), " ", "_")
        strValue = "ACCOUNT No. " & strValue2 & " "

        strValue2 = Trim(ds.Tables(0).Rows(0).Item("BankName"))
        If Trim(strValue2) = "" Then strValue2 = Replace(Space(50), " ", "_")
        strValue &= "WITH " & strValue2 & ", "

        strValue2 = Trim(ds.Tables(0).Rows(0).Item("BankAddress1")) & ", " & Trim(ds.Tables(0).Rows(0).Item("BankCity"))
        If Trim(strValue2) = "" Then strValue2 = Replace(Space(25), " ", "_")
        strValue &= strValue2 & " BRANCH, "

        'strValue2 = Trim(ds.Tables(0).Rows(0).Item("CompanyName"))
        If Trim(ds.Tables(0).Rows(0).Item("DivisionCode")) <> "" Then
            strValue2 = Trim(ds.Tables(0).Rows(0).Item("BankDisplayName"))
        Else : strValue2 = Trim(ds.Tables(0).Rows(0).Item("CompanyName"))
        End If
        If Trim(strValue2) = "" Then strValue2 = Replace(Space(20), " ", "_")
        strValue &= "IN FAVOR OF " & Chr(34) & strValue2 & Chr(34) & " "

        strValue2 = Trim(ds.Tables(0).Rows(0).Item("BankSwiftCode"))
        If Trim(strValue2) = "" Then strValue2 = Replace(Space(20), " ", "_")
        strValue &= "SWIFT CODE No. " & Chr(34) & strValue2 & Chr(34) & " "

        strValue2 = Trim(ds.Tables(0).Rows(0).Item("BankTelexNo"))
        If Trim(strValue2) = "" Then strValue2 = Replace(Space(20), " ", "_")
        'strValue &= "TELEX No. " & strValue2 & " "

        ds.Tables(0).Rows(0).Item("PaymentDetails") = strValue.ToUpper()
        ' -----------------------------------------------------------------
    End Sub
#End Region

#Region " Generate Report Data "
    Private Sub MakeExcel_CommissionNote()
        Dim strPath, strFile, strContent As String

        strPath = RepPDfView.CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "Temp\"
        strFile = "Commission_Note_" & strDNHdrID & "_" & Microsoft.VisualBasic.Strings.Format(Now, "yyyyMMddhhmmss") & ".xls"
        RepPDfView.ReportName = strFile

        '' ------------------ CREATE AND ACTIVATE EXCEL FILE ------------------------------
        openXMLCommon = New OpenXMLCommon(CommonFxn)
        If Not openXMLCommon.CreateExcelFile(strPath & strFile) Then Exit Sub
        openXMLCommon.ActivateExcelFile()
        xlsDoc = openXMLCommon.SpreadSheet
        If IsNothing(xlsDoc) Then Exit Sub
        '' --------------------------------------------------------------------------------

        BuildContent_CommissionNote()
        openXMLCommon.CloseExcelFile("Sheet1")

    End Sub

    Private Sub BuildContent_CommissionNote()
        Dim strContent As String = ""

        ' ------ Populate Header ------------------------------------------
        If CommonFxn.GetValidationValue(112) > 0 Then
            PopulateHeaderForEastEndApparels_CommissionNote()
        Else
            PopulateHeader_CommissionNote()
        End If
        ' -----------------------------------------------------------------
        If CommonFxn.GetValidationValue(112) < 1 Then
            If Trim(ds.Tables(0).Rows(0).Item("DivisionCode")) <> "" Then
                rowIndex += 1 : colIndex = 1
                styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.BoldWrap, 10, , True)
                styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, _
                                                                        BorderStyleValues.Thin, BorderStyleValues.Thin)
                styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center)
                openXMLCommon.CreateCell("Sheet1", "Place of supply (Location of service " & IIf(Trim(ds.Tables(0).Rows(0).Item("DivisionCode")) = "PM", "provider : ICPL.) : " & Trim(ds.Tables(0).Rows(0)("CompanyState")) & ", " & Trim(ds.Tables(0).Rows(0)("CompanyCountryDescr")), "receiver " & Trim(ds.Tables(0).Rows(0)("CustCode")) & ") :" & Trim(ds.Tables(1).Rows(0)("ShipToState")) & ", " & Trim(ds.Tables(1).Rows(0)("ShipToCountry"))), colIndex, rowIndex, , , styleIndex) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
                openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 5, rowIndex)

                openXMLCommon.CreateCell("Sheet1", "Place of service receiver (" & Trim(ds.Tables(0).Rows(0)("CustCode")) & ") : " & Trim(ds.Tables(1).Rows(0)("ShipToState")) & ", " & Trim(ds.Tables(1).Rows(0)("ShipToCountry")), colIndex, rowIndex, , , styleIndex) : colIndex += 1
                For m = 0 To intColCount - colIndex
                    openXMLCommon.CreateCell("Sheet1", "", colIndex + m, rowIndex, , , styleIndex)
                Next
                openXMLCommon.CreateMergedCells("Sheet1", colIndex - 1, rowIndex, intColCount, rowIndex)
                openXMLCommon.SetRowHeight("Sheet1", rowIndex, 28)


                rowIndex += 1 : colIndex = 1
                styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.BoldWrap, 10, , True)
                styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, _
                                                                        BorderStyleValues.Thin, BorderStyleValues.Thin)
                styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center)
                openXMLCommon.CreateCell("Sheet1", "Description of service : " & IIf(Trim(ds.Tables(0).Rows(0).Item("DivisionCode")) = "PM", "Trade Services - Product Management", "Consulting"), colIndex, rowIndex, , , styleIndex) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
                openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, 5, rowIndex)

                openXMLCommon.CreateCell("Sheet1", "Service Accounting Code (SAC) : " & Trim(ds.Tables(0).Rows(0).Item("STNo")), colIndex, rowIndex, , , styleIndex) : colIndex += 1
                For m = 0 To intColCount - colIndex
                    openXMLCommon.CreateCell("Sheet1", "", colIndex + m, rowIndex, , , styleIndex)
                Next
                openXMLCommon.CreateMergedCells("Sheet1", colIndex - 1, rowIndex, intColCount, rowIndex)
                openXMLCommon.SetRowHeight("Sheet1", rowIndex, 28)

            End If
        End If

        ' ------ Populate Column Heading ----------------------------------
        PopulateColumnHeading_CommissionNote()
        ' -----------------------------------------------------------------

        ' ------ Populate Data --------------------------------------------
        Dim intLoop As Integer
        Dim dblTDNAmount, dblInvoiceValue As Double
        dblTDNAmount = 0 : dblInvoiceValue = 0 : styleIndex = ExcelStyle.StyleIndex.Default
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 10, , False)
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)
        rowIndex += 2
        For intLoop = 0 To ds.Tables(1).Rows.Count - 1
            colIndex = 1
            dblTDNAmount += Val(ds.Tables(1).Rows(intLoop).Item("Commission_Value"))
            dblInvoiceValue += Val(ds.Tables(1).Rows(intLoop).Item("Invoice_Value"))
            PopulateRowData_CommissionNote(ds.Tables(1).Rows(intLoop), intLoop + 1)
        Next
        ' -----------------------------------------------------------------

        ' ------ Populate Total Row ---------------------------------------
        colIndex = 1 : styleIndex = ExcelStyle.StyleIndex.DefaultRightAlign
        PopulateTotalRow_CommissionNote(dblTDNAmount, dblInvoiceValue)
        ' -----------------------------------------------------------------

        ' ------ Populate Footer ------------------------------------------
        If CommonFxn.GetValidationValue(112) > 0 Then
            PopulateFooterForEastEndApparels_CommissionNote()
        Else
            PopulateFooter_CommissionNote()
        End If
        ' -----------------------------------------------------------------
        If CommonFxn.GetValidationValue(112) > 0 Then

            ' openXMLCommon.SetPageSetup(openXMLCommon.SpreadSheet, "Sheet1", OrientationValues.Default, ExcelHelper.PaperSize.A4, , , , 40)
        End If
    End Sub

    Private Sub PopulateHeader_CommissionNote()
        Dim strContent As String = ""

        colIndex = 1 : rowIndex = 1 : styleIndex = ExcelStyle.StyleIndex.BoldAllCenter
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 24, , True)

        strValue = Trim(ds.Tables(0).Rows(0).Item("CompanyName"))
        openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, , , styleIndex)
        openXMLCommon.CreateCell("Sheet1", "", colIndex + intColCount - 1, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, colIndex + intColCount - 1, rowIndex)
        openXMLCommon.SetRowHeight("Sheet1", rowIndex, 30)

        If Trim(ds.Tables(0).Rows(0).Item("Company_CIN")) <> "" Then
            colIndex = 1 : rowIndex += 1 : styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 11, , False)
            strValue = "CIN: " & Trim(ds.Tables(0).Rows(0).Item("Company_CIN"))
            openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, , , styleIndex)
            openXMLCommon.CreateCell("Sheet1", "", colIndex + intColCount - 1, rowIndex, , , styleIndex)
            openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, colIndex + intColCount - 1, rowIndex)
            openXMLCommon.SetRowHeight("Sheet1", rowIndex, 20)
        End If

        If Trim(ds.Tables(0).Rows(0).Item("DivisionCode")) <> "" Then
            rowIndex += 1 : colIndex = 1
            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.BoldAllCenter, 14, , True)
            openXMLCommon.CreateCell("Sheet1", "(" & Trim(ds.Tables(0).Rows(0).Item("DivisionName")) & ")", colIndex, rowIndex, , , styleIndex)
            openXMLCommon.CreateCell("Sheet1", "", colIndex + intColCount - 1, rowIndex, , , styleIndex)
            openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, colIndex + intColCount - 1, rowIndex)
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
            openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, intColCount, rowIndex)
            openXMLCommon.SetRowHeight("Sheet1", rowIndex, 20)
        Else
            colIndex = 1 : rowIndex += 1
            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 11, , False)

            strValue = "Registered Office Address - " & Trim(ds.Tables(0).Rows(0).Item("CompanyAddress"))
            openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, , , styleIndex)
            openXMLCommon.CreateCell("Sheet1", "", colIndex + intColCount - 1, rowIndex, , , styleIndex)
            openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, colIndex + intColCount - 1, rowIndex)
            openXMLCommon.SetRowHeight("Sheet1", rowIndex, 85)
        End If

        colIndex = 1 : rowIndex += 1 : styleIndex = ExcelStyle.StyleIndex.Default
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 11, , True)

        strValue = Trim(ds.Tables(0).Rows(0).Item("AssoName"))
        openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, , , styleIndex)
        openXMLCommon.CreateCell("Sheet1", "", colIndex + intColCount - 4, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, colIndex + intColCount - 4, rowIndex) : colIndex = colIndex + intColCount - 3

        styleIndex = ExcelStyle.StyleIndex.BoldWrapRightAlign
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 11, , True)

        strValue = "INV#: " & Trim(ds.Tables(0).Rows(0).Item("DNNo"))
        openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, , , styleIndex)
        openXMLCommon.CreateCell("Sheet1", "", colIndex + 2, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, colIndex + 2, rowIndex)

        colIndex = 1 : rowIndex += 1 : styleIndex = ExcelStyle.StyleIndex.Default
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 10, , True)

        strValue = Trim(ds.Tables(0).Rows(0).Item("AssoAddress"))
        openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, , , styleIndex)
        openXMLCommon.CreateCell("Sheet1", "", colIndex + intColCount - 4, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, colIndex + intColCount - 4, rowIndex) : colIndex = colIndex + intColCount - 3
        openXMLCommon.SetRowHeight("Sheet1", rowIndex, 15)

        styleIndex = ExcelStyle.StyleIndex.BoldWrapRightAlign
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 10, , True)

        strValue = "Date: " & RepPDfView.CommonFxn.DateCheck.DateToString(ds.Tables(0).Rows(0).Item("DNDt"), 1, True, True)
        openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, , , styleIndex)
        openXMLCommon.CreateCell("Sheet1", "", colIndex + 2, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, colIndex + 2, rowIndex)

        ' ------ Populate Row 3 & 4 ---------------------------------------
        strValue = Trim(ds.Tables(0).Rows(0).Item("AssoContactName")) : styleIndex = ExcelStyle.StyleIndex.Default
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 11, , True)

        If Trim(strValue) <> "" Then
            colIndex = 1 : rowIndex += 1
            openXMLCommon.CreateCell("Sheet1", "ATTN: " & strValue, colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex + intColCount - 5, rowIndex, , , styleIndex)
            openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, colIndex + intColCount - 5, rowIndex)
        End If

        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 10, , True)
        strValue = Trim(ds.Tables(0).Rows(0).Item("DepartmentName"))
        If Trim(strValue) <> "" Then
            colIndex = 1 : rowIndex += 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, , , styleIndex)
            openXMLCommon.CreateCell("Sheet1", "", colIndex + intColCount - 4, rowIndex, , , styleIndex)
            openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, colIndex + intColCount - 4, rowIndex)
        End If
        ' -----------------------------------------------------------------
    End Sub

    Private Sub PopulateHeaderForEastEndApparels_CommissionNote()
        Dim strContent As String = ""
        Dim StyleIndex2 As String

        colIndex = 1 : rowIndex = 1 :

        getDigitalSign_ = "EastEndApparelslogo.jpg"
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 10, , False)
        If (System.IO.File.Exists(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "DigitalSign\" & Trim(getDigitalSign_))) Then
            openXMLCommon.InsertImage(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "DigitalSign\" & Trim(getDigitalSign_), "Sheet1", colIndex, rowIndex, 80, 40, 0, 10, " ", False, True)
        End If
        getDigitalSign_ = ""

        styleIndex = ExcelStyle.StyleIndex.BoldAllCenter
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 24, , True)
        strValue = Trim(ds.Tables(0).Rows(0).Item("CompanyName"))
        openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, , , styleIndex)
        openXMLCommon.CreateCell("Sheet1", "", colIndex + intColCount - 1, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, colIndex + intColCount - 1, rowIndex)
        openXMLCommon.SetRowHeight("Sheet1", rowIndex, 30)


        colIndex = 1 : rowIndex += 1 : styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 11, , False)
        strValue = "Reliable Resource for Quality Apparel from Indian subcontinent"
        openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, , , styleIndex)
        openXMLCommon.CreateCell("Sheet1", "", colIndex + intColCount - 1, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, colIndex + intColCount - 1, rowIndex)
        openXMLCommon.SetRowHeight("Sheet1", rowIndex, 20)


        colIndex = 1 : rowIndex += 1 : styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 18, , True)
        strValue = "INVOICE"
        openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, , , styleIndex)
        openXMLCommon.CreateCell("Sheet1", "", colIndex + intColCount - 1, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, colIndex + intColCount - 1, rowIndex)
        openXMLCommon.SetRowHeight("Sheet1", rowIndex, 20)

        colIndex = 1 : rowIndex += 1 : styleIndex = ExcelStyle.StyleIndex.Default
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 11, , False)
        strValue = "No:   " & Trim(ds.Tables(0).Rows(0).Item("DNNo"))
        openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, , , styleIndex)
        openXMLCommon.CreateCell("Sheet1", "", colIndex + intColCount - 4, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, colIndex + intColCount - 4, rowIndex) : colIndex = colIndex + intColCount - 3


        styleIndex = ExcelStyle.StyleIndex.BoldWrapRightAlign
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 11, , False)
        strValue = "Date: " & RepPDfView.CommonFxn.DateCheck.DateToString(ds.Tables(0).Rows(0).Item("DNDt"), 1, True, True)
        openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, , , styleIndex)
        openXMLCommon.CreateCell("Sheet1", "", colIndex + 2, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, colIndex + 2, rowIndex)

        colIndex = 1 : rowIndex += 1 : styleIndex = ExcelStyle.StyleIndex.Default
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 10, , True)

        strValue = "M/S   " & Trim(ds.Tables(0).Rows(0).Item("AssoName")) & ","
        strValue += Trim(ds.Tables(0).Rows(0).Item("AssoAddress"))
        Dim sArr = strValue.Split(",")
        For i = 0 To sArr.Length - 1
            openXMLCommon.CreateCell("Sheet1", sArr(i), colIndex, rowIndex, , , styleIndex)
            openXMLCommon.CreateCell("Sheet1", "", colIndex + intColCount - 1, rowIndex, , , styleIndex)
            openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, colIndex + intColCount - 1, rowIndex)
            'openXMLCommon.SetRowHeight("Sheet1", rowIndex, 45)
            rowIndex += 1
        Next

        styleIndex = ExcelStyle.StyleIndex.BoldWrapRightAlign
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 10, , True)

        ' ------ Populate Row 3 & 4 ---------------------------------------
        strValue = Trim(ds.Tables(0).Rows(0).Item("AssoContactName")) : styleIndex = ExcelStyle.StyleIndex.Default
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 11, , False)

        colIndex = 1 : rowIndex += 1
        openXMLCommon.CreateCell("Sheet1", "ATTN: " & strValue, colIndex, rowIndex, , , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell("Sheet1", "", colIndex + intColCount - 5, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, colIndex + intColCount - 5, rowIndex)


        colIndex = 1 : rowIndex += 1 : styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 10, , False)
        strValue = " BEING COMMISSION ON MERCHANDISE SHIPPED AS DETAILS BELOW:"
        openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
        openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, , , styleIndex)
        openXMLCommon.CreateCell("Sheet1", "", colIndex + intColCount - 4, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, colIndex + intColCount - 4, rowIndex)

        ' -----------------------------------------------------------------
    End Sub

    Private Sub PopulateColumnHeading_CommissionNote()
        Dim iCol, colWidth As Integer
        Dim hasCommissionValue As Boolean
        Dim strContent As String
        colWidth = 14

        strContent = ""
        hasCommissionValue = False
        intDNAmtColumn = -1
        colIndex = 1 : rowIndex += 1 : styleIndex = ExcelStyle.StyleIndex.BoldAllCenter
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 10, , True)
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)

        openXMLCommon.CreateCell("Sheet1", "Sr. No.", colIndex, rowIndex, 7, , styleIndex)
        openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex + 1, , , styleIndex)
        openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, colIndex, rowIndex + 1) : colIndex += 1

        For iCol = 0 To dtColumn.Rows.Count - 1
            If Trim(LCase(dtColumn.Rows(iCol).Item("FieldName"))) = "party_name" Then
                colWidth = 25
            ElseIf Trim(LCase(dtColumn.Rows(iCol).Item("FieldName"))) = "invoice_number" Then
                colWidth = 20
            ElseIf InStr("_invoice_date_bl_or_awb_date_", "_" & Trim(LCase(dtColumn.Rows(iCol).Item("FieldName"))) & "_") > 0 Then
                colWidth = 12
            Else : colWidth = 14
            End If

            If Trim(LCase(dtColumn.Rows(iCol).Item("FieldName"))) = "commission_value" Then
                intDNAmtColumn = iCol + 1
                strValue = "Commission Charge"
                strValue2 = Trim(ds.Tables(0).Rows(0).Item("CurrencyName"))
                If Trim(strValue2) <> "" Then strValue &= " " & strValue2
                openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, 12, , styleIndex)

                strValue = ""

                strValue2 = Trim(ds.Tables(0).Rows(0).Item("Commission_Page"))
                If Trim(strValue2) <> "" Then strValue &= " " & strValue2
                openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex + 1, , , styleIndex)
                hasCommissionValue = True : colIndex += 1
            Else
                strValue = Replace(dtColumn.Rows(iCol).Item("ColumnName"), "_", " ")
                openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, colWidth, , styleIndex)
                openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex + 1, , , styleIndex)
                openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, colIndex, rowIndex + 1) : colIndex += 1
            End If
        Next
    End Sub

    Private Sub PopulateRowData_CommissionNote(ByVal drInv As DataRow, ByVal iSr As Integer)

        Dim drPO() As DataRow
        drPO = ds.Tables(2).Select("_h_InvHdrID = '" & Trim(drInv.Item("_h_InvHdrID")) & "' ")

        Dim iLoop, iCol, iRowCount As Integer
        Dim strRowValue, strContent, strLastRowValue As String
        strContent = ""

        iRowCount = IIf(blnIsPODetails And drPO.Length > 0, drPO.Length, 1)
        For iLoop = 0 To iRowCount - 1
            strRowValue = "" : colIndex = 1
            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Numeric0, 10, , False)
            styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, , HorizontalAlignmentValues.Center)
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Hair)
            If iLoop = 0 Then : openXMLCommon.CreateCell("Sheet1", Microsoft.VisualBasic.Strings.Format(iSr, "0"), colIndex, rowIndex, , "N", styleIndex)
            Else : openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex)
            End If

            colIndex += 1
            For iCol = 0 To dtColumn.Rows.Count - 1
                strValue = ""
                styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Wrap, 10, , False)
                styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Hair)

                If Val(dtColumn.Rows(iCol).Item("IsDefault")) > 0 Then
                    'If iLoop = 0 Then
                    strValue = GetCellValueString_CommissionNote(drInv, dtColumn.Rows(iCol), iLoop)
                    'End If
                ElseIf iLoop < drPO.Length Then
                    strValue = GetCellValueString_CommissionNote(drPO(iLoop), dtColumn.Rows(iCol), iLoop)
                End If
                strRowValue &= IIf(InStr("#Commission_Value#Commission_Page#", "#" & dtColumn.Rows(iCol)("FieldName") & "#") > 0, "", strValue)
                openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, , dtColumn.Rows(iCol).Item("FieldType"), styleIndex) : colIndex += 1
            Next
            If CommonFxn.GetValidationValue(112) > 0 Then
                openXMLCommon.SetRowHeight("Sheet1", rowIndex, 30)
            Else
                openXMLCommon.SetRowHeight("Sheet1", rowIndex, 20)
            End If
            If Trim(strRowValue) <> "" AndAlso strRowValue <> strLastRowValue Then rowIndex += 1
            strLastRowValue = strRowValue
        Next
    End Sub

    Private Sub PopulateTotalRow_CommissionNote(ByVal dblTDNAmount As Double, ByVal dblInvoiceValue As Double)
        Dim strContent As String = ""
        Dim iCol, iMergeCol, iCommCol As Integer
        Dim dblGrandTotal As Double
        iMergeCol = 1000 : iCommCol = 0

        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Default, 10, , True)
        styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center)
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)

        strValue = "TOTAL"
        strValue2 = Trim(ds.Tables(0).Rows(0).Item("CurrencyName"))
        If Trim(strValue2) <> "" Then strValue &= " " & strValue2
        openXMLCommon.CreateCell("Sheet1", strValue, 1, rowIndex, , , styleIndex) : colIndex += 1

        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Numeric2, 10, , True)
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin)

        For iCol = 0 To dtColumn.Rows.Count - 1
            If Trim(LCase(dtColumn.Rows(iCol).Item("FieldName"))) = "commission_value" Then
                strValue = dblTDNAmount
                openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, , "N", styleIndex) : colIndex += 1
                iMergeCol = Math.Min(iCol, iMergeCol)
                iCommCol = iCol + 1
            ElseIf Trim(LCase(dtColumn.Rows(iCol).Item("FieldName"))) = "invoice_value" Then
                strValue = dblInvoiceValue
                openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, , "N", styleIndex) : colIndex += 1
                iMergeCol = Math.Min(iCol, iMergeCol)
            Else
                openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
            End If
        Next
        openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, iMergeCol + 1, rowIndex)
        openXMLCommon.SetRowHeight("Sheet1", rowIndex, 20)


        If iCommCol > 0 Then
            ' ------ Populate Tax Details -------------------------------------
            dblGrandTotal = dblTDNAmount
            strValue2 = "=Sum(" & Microsoft.VisualBasic.ChrW(iCommCol + 65) & "" & rowIndex

            For i = 0 To ds.Tables(3).Rows.Count - 1
                rowIndex += 1 : colIndex = 1
                styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center)
                strValue = Trim(ds.Tables(3).Rows(i)("TaxHeadName")) & IIf(Val(ds.Tables(3).Rows(i)("TaxFormulaType")) = 0, " @ " & Val(ds.Tables(3).Rows(i)("TaxFormulaValue")) & "%", "")

                openXMLCommon.CreateCell("Sheet1", strValue, colIndex, rowIndex, , , styleIndex) : colIndex += 1
                For colIndex = colIndex To iCommCol
                    openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex)
                Next
                openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, iCommCol, rowIndex)

                If ds.Tables(3).Rows(i)("TaxFormulaType") = 0 Then
                    strValue = "=" & Microsoft.VisualBasic.ChrW(iCommCol + 65) & "" & (rowIndex - (i + 1)) & "*" & Val(ds.Tables(3).Rows(i)("TaxFormulaValue")) & "%"
                Else : strValue = Val(ds.Tables(3).Rows(i)("TaxFormulaValue"))
                End If

                styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center, HorizontalAlignmentValues.Right)
                openXMLCommon.CreateCell("Sheet1", strValue, iCommCol + 1, rowIndex, , , styleIndex, , , , , True) : colIndex += 1
                openXMLCommon.SetRowHeight("Sheet1", rowIndex, 20)
                dblGrandTotal += IIf(Val(ds.Tables(3).Rows(i)("TaxFormulaType")) = 0, (dblTDNAmount * Val(ds.Tables(3).Rows(i)("TaxFormulaValue"))) / 100, Val(ds.Tables(3).Rows(i)("TaxFormulaValue")))
            Next
            strValue2 &= ":" & Microsoft.VisualBasic.ChrW(iCommCol + 65) & rowIndex & ")"
            ' -----------------------------------------------------------------


            ' ------ Populate Grand Total -------------------------------------
            If ds.Tables(3).Rows.Count > 0 Then
                rowIndex += 1 : colIndex = 1
                styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center)

                openXMLCommon.CreateCell("Sheet1", "Grand Total - " & Trim(ds.Tables(0).Rows(0).Item("CurrencyName")), colIndex, rowIndex, , , styleIndex) : colIndex += 1
                For colIndex = colIndex To iCommCol
                    openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex)
                Next
                openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, iCommCol, rowIndex)

                styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center, HorizontalAlignmentValues.Right)
                openXMLCommon.CreateCell("Sheet1", strValue2, iCommCol + 1, rowIndex, , , styleIndex, , , , , True) : colIndex += 1
                openXMLCommon.SetRowHeight("Sheet1", rowIndex, 20)

            End If
            ' -----------------------------------------------------------------
        End If


        ' ----- Total In Words ------------------------------------------------
        strValue = RepPDfView.FrontObject.AmountToWords(Microsoft.VisualBasic.Strings.Format(dblGrandTotal, "0.##"), ds.Tables(0).Rows(0)("SubCurrency"))
        If Trim(strValue) = "" Then Exit Sub

        strValue2 = Trim(ds.Tables(0).Rows(0).Item("CurrencyName"))
        If Trim(strValue2) <> "" And Trim(strValue) <> "" Then
            strValue = strValue2 & " " & strValue
        End If
        If CommonFxn.GetValidationValue(112) > 0 Then
            strValue = UCase(strValue) & " ONLY"
        Else
            'If intDNAmtColumn < 0 Then
            strValue = "TOTAL in words : " & Trim(ds.Tables(0).Rows(0).Item("CurrencyName")) & " " & Microsoft.VisualBasic.Strings.Format(dblGrandTotal, "##,##0.00") _
                & " (i.e., " & UCase(strValue) & " ONLY)"
            'Else : strValue = "(TOTAL " & UCase(strValue) & " ONLY)"
            'End If
        End If

        rowIndex += 1 : colIndex = 1 : styleIndex = ExcelStyle.StyleIndex.Default

        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 10, , True)
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, _
                                                                BorderStyleValues.Thin, BorderStyleValues.Thin)

        openXMLCommon.CreateCell("Sheet1", "" & strValue, colIndex, rowIndex, , , styleIndex)
        For m = 1 To intColCount - 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex + m, rowIndex, , , styleIndex)
        Next
        openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, intColCount, rowIndex)
        openXMLCommon.SetRowHeight("Sheet1", rowIndex, 20)
        ' ---------------------------------------------------------------------


        rowIndex += 1 : colIndex = 1
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.BoldAllCenter, 10, , True)
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, _
                                                                BorderStyleValues.Thin, BorderStyleValues.Thin)
        If CommonFxn.GetValidationValue(112) < 1 Then
            If Trim(ds.Tables(0).Rows(0).Item("DivisionCode")) <> "" Then
                openXMLCommon.CreateCell("Sheet1", "GSTIN (ICPL-" & Trim(ds.Tables(0).Rows(0).Item("DivisionName")) & ") : " & Trim(ds.Tables(0).Rows(0).Item("GSTIN")), colIndex, rowIndex, , , styleIndex) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex)
                openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, colIndex, rowIndex) : colIndex += 1


                openXMLCommon.CreateCell("Sheet1", "Service receiver (" & Trim(ds.Tables(0).Rows(0)("CustCode")) & ") GSTIN : " & Chr(13) & "Not applicable", colIndex, rowIndex, , , styleIndex) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex)
                openXMLCommon.CreateMergedCells("Sheet1", 4, rowIndex, colIndex, rowIndex) : colIndex += 1


                openXMLCommon.CreateCell("Sheet1", "PAN (ICPL) : " & Trim(ds.Tables(0).Rows(0).Item("DivPAN")), colIndex, rowIndex, , , styleIndex) : colIndex += 1
                For m = 0 To Math.Max(colIndex, intColCount) - 9
                    openXMLCommon.CreateCell("Sheet1", "", colIndex + m, rowIndex, , , styleIndex)
                Next
                openXMLCommon.CreateMergedCells("Sheet1", 8, rowIndex, Math.Max(colIndex, intColCount), rowIndex)
                openXMLCommon.SetRowHeight("Sheet1", rowIndex, 28)
            Else


                ' ----- Service Tax No. PAN No. ---------------------------------------
                rowIndex += 1 : colIndex = 1
                styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.BoldWrap, 10, , True)
                styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, _
                                                                        BorderStyleValues.Thin, BorderStyleValues.Thin)
                styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center, HorizontalAlignmentValues.Center)

                openXMLCommon.CreateCell("Sheet1", "SERVICE TAX NO. - " & Trim(ds.Tables(0).Rows(0).Item("Company_ST")), colIndex, rowIndex, , , styleIndex) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex)
                openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, colIndex, rowIndex) : colIndex += 1

                openXMLCommon.CreateCell("Sheet1", "REGISTRATION CATEGORY - BUSINESS AUXILIARY", colIndex, rowIndex, , , styleIndex) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex) : colIndex += 1
                openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex)
                openXMLCommon.CreateMergedCells("Sheet1", 4, rowIndex, colIndex, rowIndex) : colIndex += 1

                openXMLCommon.CreateCell("Sheet1", "PAN NO. - " & Trim(ds.Tables(0).Rows(0).Item("Company_PAN")), colIndex, rowIndex, , , styleIndex) : colIndex += 1
                For m = 0 To Math.Max(colIndex, intColCount) - 9
                    openXMLCommon.CreateCell("Sheet1", "", colIndex + m, rowIndex, , , styleIndex)
                Next

                openXMLCommon.CreateMergedCells("Sheet1", 8, rowIndex, Math.Max(colIndex, intColCount), rowIndex)
                openXMLCommon.SetRowHeight("Sheet1", rowIndex, 28)
            End If
            ' ---------------------------------------------------------------------
        End If
    End Sub

    Private Sub PopulateFooter_CommissionNote()
        Dim strContent As String = ""
        If Trim(ds.Tables(0).Rows(0).Item("DivisionCode")) <> "" Then
            rowIndex += 1 : colIndex = 1
            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.BoldWrap, 10, , True)
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, _
                                                                    BorderStyleValues.Thin, BorderStyleValues.Thin)
            styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center)
            openXMLCommon.CreateCell("Sheet1", "NO TAX IS PAYABLE UNDER REVERSE CHARGE ", colIndex, rowIndex, , , styleIndex)
            For m = 1 To intColCount - 1
                openXMLCommon.CreateCell("Sheet1", "", colIndex + m, rowIndex, , , styleIndex)
            Next
            openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, intColCount, rowIndex)
            openXMLCommon.SetRowHeight("Sheet1", rowIndex, 28)
        End If

        ' ------ Populate Payment Details ---------------------------------
        rowIndex += 1 : colIndex = 1 : styleIndex = ExcelStyle.StyleIndex.Wrap
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 11, , True)

        openXMLCommon.CreateCell("Sheet1", "PAYMENT DETAILS:", colIndex, rowIndex, , , styleIndex)
        openXMLCommon.CreateCell("Sheet1", "", intColCount, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, intColCount, rowIndex) : colIndex = colIndex + intColCount - 3

        'openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex)
        'openXMLCommon.CreateCell("Sheet1", "", colIndex + 2, rowIndex, , , styleIndex)
        'openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, colIndex + 2, rowIndex)

        rowIndex += 1 : colIndex = 1
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 10, , False)

        strValue = Trim(ds.Tables(0).Rows(0).Item("PaymentDetails"))
        openXMLCommon.CreateCell("Sheet1", "ACCOUNT DETAILS FOR REMITTANCE: " & strValue, colIndex, rowIndex, , , styleIndex)
        openXMLCommon.CreateCell("Sheet1", "", intColCount, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, intColCount, rowIndex) : colIndex = colIndex + intColCount - 3
        openXMLCommon.SetRowHeight("Sheet1", rowIndex, 30)
        'openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex)
        'openXMLCommon.CreateCell("Sheet1", "", colIndex + 2, rowIndex, , , styleIndex)
        'openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, intColCount, rowIndex)
        ' -----------------------------------------------------------------

        If Trim(ds.Tables(0).Rows(0).Item("DivisionCode")) <> "" Then
            rowIndex += 2 : colIndex = 1
            styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.BoldWrap, 10, , True)
            styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, _
                                                                    BorderStyleValues.Thin, BorderStyleValues.Thin)
            styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center, HorizontalAlignmentValues.Center)
            openXMLCommon.CreateCell("Sheet1", "Registered Office Address : " & ds.Tables(0).Rows(0).Item("OfficeAddress").ToString().Substring(0, ds.Tables(0).Rows(0).Item("OfficeAddress").ToString().IndexOf("Phone")), colIndex, rowIndex, , , styleIndex)
            For m = 1 To intColCount - 1
                openXMLCommon.CreateCell("Sheet1", "", colIndex + m, rowIndex, , , styleIndex)
            Next
            openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, intColCount, rowIndex)
            openXMLCommon.SetRowHeight("Sheet1", rowIndex, 28)

        End If

        ' ------ Populate Signature ---------------------------------------
        rowIndex += 2 : colIndex = 1 : styleIndex = ExcelStyle.StyleIndex.DefaultRightAlign
        openXMLCommon.CreateCell("Sheet1", "SIGNED", colIndex, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, intColCount, rowIndex)

        'openXMLCommon.CreateCell("Sheet1", "", intColCount, rowIndex, , , styleIndex)
        ''openXMLCommon.CreateCell("Sheet1", "", colIndex + 2, rowIndex, , , styleIndex)
        'openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, colIndex + 2, rowIndex)
        ' -----------------------------------------------------------------

    End Sub

    Private Sub PopulateFooterForEastEndApparels_CommissionNote()
        Dim strContent As String = ""
        Dim Rowcount As Integer = 40
        Dim totalrow As Integer
        ' ------ Populate Payment Details ---------------------------------
        rowIndex += 1 : colIndex = 1 : styleIndex = ExcelStyle.StyleIndex.Wrap
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 11, , True)
        openXMLCommon.CreateCell("Sheet1", "", colIndex, rowIndex, , , styleIndex)
        getDigitalSign_ = "EastEndApparels.jpg"
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 10, , False)
        If (System.IO.File.Exists(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "DigitalSign\" & Trim(getDigitalSign_))) Then
            openXMLCommon.InsertImage(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "DigitalSign\" & Trim(getDigitalSign_), "Sheet1", colIndex, rowIndex, 180, 150, 0, 10, " ", False, True)
        End If
        openXMLCommon.CreateCell("Sheet1", "", colIndex + 1, rowIndex, , , styleIndex)
        openXMLCommon.CreateMergedCells("Sheet1", colIndex, rowIndex, colIndex + 2, rowIndex)

        'rowIndex += 40 : colIndex = 1
        ' -----------------------------------------------------------------
        'totalrow = rowIndex / Rowcount

        'For i = 1 To totalrow - 1
        '    Rowcount = Rowcount * i
        rowIndex = Rowcount : colIndex = 1
        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.BoldWrap, 10, , False)
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.None, BorderStyleValues.None, _
                                                                BorderStyleValues.None, BorderStyleValues.Thin)
        styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center, HorizontalAlignmentValues.Center)
        openXMLCommon.CreateCell("Sheet1", "" & ds.Tables(0).Rows(0).Item("Office2Address").ToString(), colIndex, rowIndex, , , styleIndex)
        For m = 1 To intColCount - 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex + m, rowIndex, , , styleIndex)
        Next
        openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, intColCount, rowIndex)
        openXMLCommon.SetRowHeight("Sheet1", rowIndex, 28)

        rowIndex += 1 : colIndex = 1

        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.BoldWrap, 10, , False)
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.None, BorderStyleValues.None, _
                                                                BorderStyleValues.None, BorderStyleValues.None)
        styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center, HorizontalAlignmentValues.Center)
        openXMLCommon.CreateCell("Sheet1", "Works : " & ds.Tables(0).Rows(0).Item("OfficeAddress").ToString().Substring(0, ds.Tables(0).Rows(0).Item("OfficeAddress").ToString().IndexOf("Phone")), colIndex, rowIndex, , , styleIndex)
        For m = 1 To intColCount - 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex + m, rowIndex, , , styleIndex)
        Next
        openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, intColCount, rowIndex)
        openXMLCommon.SetRowHeight("Sheet1", rowIndex, 15)
        rowIndex += 1 : colIndex = 1

        styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.BoldWrap, 10, , False)
        styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.None, BorderStyleValues.None, _
                                                                BorderStyleValues.None, BorderStyleValues.None)
        styleIndex = openXMLCommon.GenerateAlignmentStyleByStyleID(styleIndex, VerticalAlignmentValues.Center, HorizontalAlignmentValues.Center)
        openXMLCommon.CreateCell("Sheet1", "Tel : " & ds.Tables(0).Rows(0).Item("OfficePhoneNo1").ToString() & ", E-mails: " & ds.Tables(0).Rows(0).Item("OfficeEmail").ToString(), colIndex, rowIndex, , , styleIndex)
        For m = 1 To intColCount - 1
            openXMLCommon.CreateCell("Sheet1", "", colIndex + m, rowIndex, , , styleIndex)
        Next
        openXMLCommon.CreateMergedCells("Sheet1", 1, rowIndex, intColCount, rowIndex)
        openXMLCommon.SetRowHeight("Sheet1", rowIndex, 10)
        'Next

        ' -----------------------------------------------------------------

    End Sub

    Private Function GetCellValueString_CommissionNote(ByVal dataRow As DataRow, ByVal configRow As DataRow, Optional ByVal iLoop As Int16 = 0) As String
        Dim intFieldPrecision As Integer
        Dim strNumberFormat, strFieldName, strFieldType, strValue As String

        GetCellValueString_CommissionNote = ""
        'DuplicateLastPONo = 0

        strFieldName = configRow.Item("FieldName")
        strFieldType = configRow.Item("FieldType")
        intFieldPrecision = configRow.Item("FieldPrecision")
        Try

            If IsDBNull(dataRow.Item(strFieldName)) Then
                GetCellValueString_CommissionNote = ""
            Else
                If strFieldType = "D" Then
                    styleIndex = openXMLCommon.GenerateFontStyleByStyleID(ExcelStyle.StyleIndex.Date, 10, , False)
                    styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Hair)

                    strValue = RepPDfView.CommonFxn.DateCheck.DateToString(dataRow.Item(strFieldName), RepPDfView.intDtFormat, True, False)
                    If strValue <> "" Then GetCellValueString_CommissionNote = Convert.ToDateTime(strValue).ToOADate.ToString
                ElseIf strFieldType = "W" Then
                    GetCellValueString_CommissionNote = Microsoft.VisualBasic.Strings.Format(dataRow.Item(strFieldName), "ddd")
                ElseIf strFieldType = "N" Then
                    strValue = dataRow.Item(strFieldName)
                    Select Case intFieldPrecision
                        Case 0
                            styleIndex = ExcelStyle.StyleIndex.Numeric0
                        Case 2
                            styleIndex = ExcelStyle.StyleIndex.Numeric2
                        Case 3
                            styleIndex = ExcelStyle.StyleIndex.Numeric3
                        Case 4
                            styleIndex = ExcelStyle.StyleIndex.Numeric4
                        Case Else
                            styleIndex = ExcelStyle.StyleIndex.Default
                    End Select
                    styleIndex = openXMLCommon.GenerateFontStyleByStyleID(styleIndex, 10, , False)
                    styleIndex = openXMLCommon.GenerateBorderStyleByStyleID(styleIndex, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Thin, BorderStyleValues.Hair)

                    'If (strFieldName <> "Commission_Page") Then
                    'strNumberFormat = "##,##0" & IIf(intFieldPrecision > 0, "." & Replace(Space(intFieldPrecision), " ", "0"), "")

                    If strFieldName = "Commission_Page" Then
                        'strNumberFormat = "##,##0" & IIf(intFieldPrecision > 0, "." & Replace(Space(intFieldPrecision), " ", "0"), "")
                        If DuplicateLastPONo <> DuplicatePONo Then
                            GetCellValueString_CommissionNote = strValue
                            DuplicateComm = GetCellValueString_CommissionNote
                        Else
                            GetCellValueString_CommissionNote = ""
                            DuplicateComm = GetCellValueString_CommissionNote
                        End If

                    ElseIf strFieldName = "Commission_Value" AndAlso iShowCommValueFor = 2 Then

                        If DuplicateLastPONo <> DuplicatePONo Then
                            GetCellValueString_CommissionNote = ds.Tables(2).Compute("Sum(Commission_Value)", "_h_InvHdrID = '" & dataRow("_h_InvHdrID") & "'" & IIf(iShowCommValueFor = 2, "And Customer_PO_No = '" & dataRow("Customer_PO_No") & "'", ""))
                        Else
                            GetCellValueString_CommissionNote = ""
                        End If
                    ElseIf (strFieldName = "Invoice_Value" OrElse strFieldName = "Total_Invoice_Net_Value") AndAlso iShowCommValueFor > 1 Then
                        'If iLoop = 0 Then
                        '    GetCellValueString_CommissionNote = strValue
                        'End If
                        'If DuplicateLastPONo <> DuplicatePONo OrElse iShowCommValueFor = 1 Then
                        GetCellValueString_CommissionNote = ds.Tables(2).Compute("Sum(Invoice_Value)", "_h_InvHdrID = '" & dataRow("_h_InvHdrID") & "' " & IIf(iShowCommValueFor = 2, "And Customer_PO_No = '" & dataRow("Customer_PO_No") & "'", IIf(iShowCommValueFor = 3, "And Customer_Item_Ref = '" & dataRow("Customer_Item_Ref") & "' And Customer_PO_No = '" & dataRow("Customer_PO_No") & "'", "")))
                        'Else
                        '    GetCellValueString_CommissionNote = ""
                        'End If
                    Else
                        GetCellValueString_CommissionNote = strValue
                    End If
                    'ElseIf strFieldType = "I" Then
                    '    If Trim(dataRow.Item(strFieldName)) <> "" Then        ' Export to Excel
                    '        GetCellValueString = RepPDfView.CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & Replace(Trim(dataRow.Item(strFieldName)), "/", "!~|")
                    '    Else
                    '        GetCellValueString = "&nbsp;"
                    '    End If

                ElseIf strFieldType = "Z" And intFieldPrecision > 0 Then
                    GetCellValueString_CommissionNote = RepPDfView.FrontObject.removeZeros(dataRow.Item(strFieldName), intFieldPrecision)
                Else
                    strValue = Trim(dataRow.Item(strFieldName))
                    GetCellValueString_CommissionNote = strValue
                    If (strFieldName = "Customer_PO_No") Then
                        If (DuplicatePONo = GetCellValueString_CommissionNote) Then
                            'GetCellValueString_CommissionNote = ""
                            DuplicateLastPONo = DuplicatePONo
                        Else
                            DuplicatePONo = GetCellValueString_CommissionNote
                        End If
                    End If
                End If
            End If
        Catch ex As Exception
            GetCellValueString_CommissionNote = "Error: " & ex.Message
        End Try
    End Function

#End Region

End Class
