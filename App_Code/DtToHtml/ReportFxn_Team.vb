Partial Public Class ReportFxn

#Region " Generate - Associate Reports "
#Region " Generate - Associate Listing - Customer: 01; Vendor: 02; Liasion Agencies: 21; Yellow Page: 81; Personal Address Book: 82; Company: 91 "
    Public Function AssociateListing(ByVal strAssoType As String) As DataTable
        Dim strSql, strValue As String
        strValue = ""

        If strAssoType = "01" Then
            strReportName = "Customer Listing"
        ElseIf strAssoType = "02" Then
            strReportName = "Vendor Listing"
        ElseIf strAssoType = "03" Then
            strReportName = " Customer Department wise Commisson"
        ElseIf strAssoType = "21" Then
            strReportName = "Liasion Agencies Listing"
        ElseIf strAssoType = "81" Then
            strReportName = "Yellow Pages Listing"
        ElseIf strAssoType = "82" Then
            strReportName = "Personal Address Book Listing"
        ElseIf strAssoType = "91" Then
            strReportName = "Company Listing"
        End If

        ' == If Columns are Picked to VIEW =============================================================
        If dtUserColumnName.Select("FieldName='Comments_'").Length > 0 Then
            strValue &= "Convert(varchar(10), (Select Count(*) from Comment c1 " & _
                    "                   Where ( (c1.ContextType = '" & strAssoType & "' And c1.ContextID = AssH.pRowID) ) " & _
                    "                       And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
                    "                               Where cl1.CommentHdrID = c1.pRowID And cl1.recUser = '" & UserID & "') /* Not Read */ " & _
                    "       )) " & _
                    " + ' of ' + " & _
                    " Convert(varchar(10), (Select Count(*) from Comment c1 " & _
                    "                   Where ( (c1.ContextType = '" & strAssoType & "' And c1.ContextID = AssH.pRowID) ) " & _
                    "       )) + ' Unread' as Comments_, "
        Else
            strValue &= "0 As Comments_, "
        End If

        If dtUserColumnName.Select("FieldName='Mandatory_Enclosures_'").Length > 0 Then
            strValue &= " Convert(varchar(10),(Select Count(*) From Enclosures e1 " & _
            "                           Where (e1.ContextType = AssH.AssociateTypeID And e1.ContextID = AssH.pRowID And e1.IsMandatory=1) " & _
            "                   )) + ' Mandatory Enclosure(s)' as Mandatory_Enclosures_, "
        Else
            strValue &= "0 As Mandatory_Enclosures_, "
        End If

        If dtUserColumnName.Select("FieldName='Enclosures_'").Length > 0 Then
            strValue &= " Convert(varchar(10),(Select Count(*) From Enclosures e2 " & _
            "                           Where (e2.ContextType = AssH.AssociateTypeID And e2.ContextID = AssH.pRowID And e2.IsMandatory=0) " & _
            "                   )) + ' Enclosure(s)' as Enclosures_, "
        Else
            strValue &= "0 As Enclosures_, "
        End If

        strSql = "Select AssH.pRowID as _H_pRowID, AssH.AssociateTypeID as _H_AssoType, " & _
            " AssH.DisplayName, AssH.Name, AssH.Abbrv as _H_Abbrv, " & _
            "" & strValue & "" & _
            " ISNULL(MainAdd.Email,'') as Email, ISNULL(MainAdd.Address,'') as Address, " & _
            " ISNULL(MainAdd.City,'') as City, ISNULL(MainAdd.Zip,'') as Zip, " & _
            " ISNULL(MainAdd.State,'') as State, ISNULL(GdC.Maindescr,'') as Country, " & _
            " ISNULL(MainAdd.CountryID,'') as _H_CountryID, ISNULL(MainAdd.PhoneNo1,'') as PhoneNo1, " & _
            " ISNULL(MainAdd.PhoneNo2,'') as PhoneNo2, ISNULL(MainAdd.PhoneNo3,'') as PhoneNo3, " & _
            " ISNULL(MainAdd.Fax,'') as Fax, ISNULL(MainAdd.WebUrl,'') as WebUrl, " & _
            " AssH.recEnable as _H_recEnable, AssH.pRowID as Count_, "
        If Trim(strAssoType) = "01" Then
            strSql &= "BusinessProjection = ISNULL((Select SUM(DeptProj.BusinessProjection) " & _
            "		            From AssoBusinessProjection DeptProj                            " & _
            "		            Where DeptProj.AssoMainID = AssH.AssociateTypeID " & _
            "		                And DeptProj.AssoID = AssH.pRowID  " & _
            "                       And   DeptProj.FinYrID = '" & CommonFxn.FiscalYear.Item("FiscalYearID") & " ' " & _
            "                                       ),0), " & _
            " convert(varchar,ISNULL(AssH.ShortageAllowed,0)) + '%' As ShortageAllowed,   " & _
            " Ship_Date=ISNULL((case AssH.ShipmentActual when  0 then ' Vessel Sailed-out ' " & _
            "                   when 1 then ' Invoice Loaded (BL/AWB defined) ' " & _
            "                   Else ' Invoice Ready ' end ),''),   " & _
            " ISnull(ShipMode.Maindescr,'[not selected]')  as Ship_Via , " & _
            " ISnull(PayTerm.Maindescr,'[not selected]') as Payment , " & _
            " ISnull(PriceTerm.MainDescr,'[not selected]') as Price_Terms, " & _
            " ISnull(Currency.MainDescr,'[not selected]') as Currency, "
        End If
        If Trim(strAssoType) = "02" Then
            strSql &= " ISNULL(AssH.EstYear,'') as EstYear, ISNULL(AssH.TurnoverYear,'') as TurnoverYear, " & _
                      " ISNULL(AssH.RsTurnover,'') as RsTurnOver, ISNULL(AssH.DollarTurnover,'') as DollarTurnover, "
        End If
        If Trim(strAssoType) = "03" Then
            strSql &= " Gmst.MainDescr as Department, CommissionType = ISNULL((case ADCS.CommType when '0' then ' On Visit' when '1' then 'On Business' else '' end ),''), " & _
                      " ADCS.CommValue, ADCS.BusinessProjection1,ADCS.BusinessProjection2,ADCS.EffectiveDatefrom,ADCS.EffectiveDateto, " & _
                      " AmountType = ISNULL((CASE ADCS.CommFormula when '0' then ' %' when '1' then ' Amount' else '' end ),''), " & _
                      " Date =ISNULL ((CASE ADCS.applydatetype when '0' then 'PO Date' when '1' then 'Shipping Date' when '2' then 'Invoice Date' when '3' then 'Sailed-Out Date' else '' end),''), "
        End If
        If Trim(strAssoType) = "91" Then
            strSql &= " ISNULL(AssH.RBI,'') as RBI_Code, ISNULL(AssH.IEC,'') as IEC_, " & _
                      " ISNULL(AssH.PAN,'') as PAN, ISNULL(AssH.TAN,'') as TAN, "
        End If

        If (Val(strAssoType)) < 10 Then 'Color code is only for asso type 01,02
            strSql &= " Color_Code =(Case AssH.ColorID When 1 Then 'Yellow' When 2 Then 'Green' Else 'Red' End), "
        End If
        strSql &= " ISNULL(MainAdd.CountryCode,'') as Country_Code, " & _
            " ISNULL(MainAdd.CityCode,'') As City_Code, ISNULL(AssH.Remarks,'') As Remarks, " & _
            " AssH.recAddDt As Created_on, ISNULL(u1.UserName,'') As Modified_by, AssH.recDt As Modified_on " & _
            " From " & IIf(Val(strAssoType) < 10, "AssoHeaderEx", "AssoHeader") & " AssH " & _
            " Left join AssoAddress MainAdd on MainAdd.AssoID = AssH.pRowID "
        If Trim(strAssoType) <> "03" Then
            strSql &= "       and MainAdd.AssoMainID = '" & strAssoType & "' " & _
            "       And MainAdd.AddrType='01' "
        End If
        strSql &= " Left Join gdCountry gdC On MainAdd.CountryID = gdC.pGenRowID " & _
            " Left join GenMst Zone on MainAdd.ZoneID = Zone.pGenRowID  and Zone.GenID = '205' " & _
            " Left join GenMst Currency On Currency.GenID='180' and Currency.pGenRowID=AssH.CurrencyId " & _
            " Left join GenMst PriceTerm On PriceTerm.GenID='165' and PriceTerm.pGenRowID=AssH.PriceTermID " & _
            " Left join GenMst PayTerm On PayTerm.GenID='170' and PayTerm.pGenRowID=AssH.PayTermID " & _
            " Left join GenMst ShipMode On ShipMode.GenID='175' and ShipMode.pGenRowID=AssH.ShipViaID " & _
            " Left join GenMst GroupCompany On GroupCompany.GenID='040' and GroupCompany.pGenRowID=AssH.GroupID " & _
            " Left join GenMst AssoCategory On AssoCategory.GenID='305' and AssoCategory.pGenRowID=AssH.CategoryID "
        If Trim(strAssoType) = "03" Then
            strSql &= " Left join AssoDeptCommissionSetting ADCS on ADCS.AssoID = AssH.pRowid  " & _
                " left join AssoDepartment Adpat on Adpat.prowid = ADCS.deptid  " & _
                " left join GenMst Gmst on Gmst.pGenRowID = Adpat.DeptID " & _
                " Left Join UserMaster u1 on u1.pUserID = AssH.recUser " & _
                " Where AssH.AssociateTypeID ='01' And ADCS.CommType in ('0','1') And MainAdd.addrtype ='01' "
        Else
            strSql &= "       and AssoCategory.Mainid = '" & strAssoType & "' " & _
                " Left Join UserMaster u1 on u1.pUserID = AssH.recUser " & _
                " Where AssH.AssociateTypeID = '" & strAssoType & "' "
        End If
            If ContactType > 0 Then
                strSql &= " And AssH.AssociateTypeID = '" & IIf(ContactType = 2, "02", "01") & "' " & _
                    " And AssH.pRowID = '" & ContactID & "' "
            End If

        ' ========== Advance Search =============================================================================
        'Customer Department wise Commisson"
        If Trim(strAssoType) = "03" And Val(arrParamString(24)) > 0 Then
            strSql &= " And ADCS.EffectiveDatefrom > = " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                " And ADCS.EffectiveDateto < = " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & ""

        End If



        ' --- Period -------------------------------
        If Val(arrParamString(21)) > 0 And Val(arrParamString(24)) > 0 Then
            strValue = IIf(Val(arrParamString(21)) = 3, "ApproveDt", IIf(Val(arrParamString(21)) = 2, "recDt", "recAddDt"))
            strSql &= " And AssH." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " "
            If Val(arrParamString(24)) = 2 Then         ' Since
                strSql &= " And DateAdd(d, -1, AssH." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
            End If
        End If
        ' --- End - Period -------------------------

        ' --- Status -------------------------------
        If InStr("__01__02__", "_" & Format(Val(strAssoType), "00") & "_") > 0 And Val(arrParamString(25)) = 9 Then     ' Active (Having PO's or SR)
            strValue = IIf(Val(strAssoType) = 1, "CustomerID", "VendorID")
            strSql &= " And AssH.pRowID in (Select " & strValue & " From POHdr where POHDR." & strValue & " = AssH.pRowID  " & _
                "   UNION Select " & strValue & " From SampleRqstHdr Where SampleRqstHdr." & strValue & " = AssH.pRowID ) "
        ElseIf Val(arrParamString(25)) > 10 Then
            strSql &= " And AssH.ApproveDt is " & IIf(Val(arrParamString(25)) = 12, "null", "not null") & " "
        ElseIf Val(arrParamString(25)) > 0 Then
            strSql &= " And AssH.recEnable " & IIf(Val(arrParamString(25)) = 5, " < 1 ", " > 0 ") & " "
        End If
        ' --- End - Status -------------------------

        ' --- Comments -----------------------------
        If Val(arrParamString(31)) > 0 Then
            strSql &= " And (Select Count(*) from Comment c1 " & _
                "               Where c1.ContextType = '" & strAssoType & "' And c1.ContextID = AssH.pRowID "
            If Val(arrParamString(31)) = 1 Then
                strSql &= "                   And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
                "                                Where cl1.CommentHdrID = c1.pRowID " & _
                "                                       And cl1.recUser = '" & CommonFxn.User.ID & "') "
            End If
            strSql &= " ) > 0 "
        End If
        ' --- End - Comments -----------------------

        ' --- Compliance ---------------------------
        If Val(strAssoType) = 2 And Val(arrParamString(33)) > 0 Then
            strSql &= " And ISNULL((Select Count(*) From ComplianceHeader mComp " & _
                " Where mComp.ComplianceType = 1 " & _
                "       And mComp.pRowID not in (Select vComp.ComplianceID From AssoComplianceHeader vComp " & _
                "               Where vComp.ComplianceID = mComp.pRowID And vComp.VendorID=AssH.pRowID)),0) > 0 "
        End If
        ' --- End - Status -------------------------

        ' --- Color Codes --------------------------
        If Val(arrParamString(32)) > 0 Then
            strSql &= " And AssH.ColorID = " & (Val(arrParamString(32)) - 1) & " "
        End If
        ' --- End - Color Codes --------------------

        ' --- Address Search -----------------------
        If Trim(arrParamString(42)) <> "" Then
            strValue = Replace(arrParamString(42), "'", "''")
            ' Search Address Table
            strSql &= " And AssH.pRowID in (Select AssAdd.AssoID From AssoAddress AssAdd " & _
                " Left join gdCountry AddCountry on AddCountry.pGenRowID = AssAdd.CountryID " & _
                " Left join GenMst AddZone on AddZone.GenID='205' And AddZone.pGenRowID = AssAdd.ZoneID " & _
                " Where AssAdd.AssoID = AssH.pRowID "
            ' Search Specific Address Type
            If Val(arrParamString(26)) > 0 Then
                strSql &= " and Convert(int,AssAdd.AddrType) = " & Trim(arrParamString(26)) & " "
            End If
            ' Search Fields
            strSql &= " And ( ISNULL(AssAdd.DisplayName,'') like '%" & strValue & "%' " & _
               " Or ISNULL(AssAdd.Name,'') like '%" & strValue & "%' " & _
               " Or ISNULL(AssAdd.Address,'') like '%" & strValue & "%' " & _
               " Or ISNULL(AssAdd.City,'') like '%" & strValue & "%' " & _
               " Or ISNULL(AssAdd.Zip,'') like '%" & strValue & "%' " & _
               " Or ISNULL(AssAdd.State,'') like '%" & strValue & "%' " & _
               " Or ISNULL(AddCountry.MainDescr,'') like '%" & strValue & "%' " & _
               " Or ISNULL(AddZone.MainDescr,'') like '%" & strValue & "%' " & _
               " Or ISNULL(AssAdd.CountryCode,'') like '%" & strValue & "%' " & _
               " Or ISNULL(AssAdd.PhoneNo1,'') like '%" & strValue & "%' " & _
               " Or ISNULL(AssAdd.PhoneNo2,'') like '%" & strValue & "%' " & _
               " Or ISNULL(AssAdd.PhoneNo3,'') like '%" & strValue & "%' " & _
               " Or ISNULL(AssAdd.Fax,'') like '%" & strValue & "%' " & _
               " Or ISNULL(AssAdd.Email,'') like '%" & strValue & "%' " & _
               " Or ISNULL(AssAdd.WebURL,'') like '%" & strValue & "%' " & _
               " ) "
            strSql &= " ) "
        End If
        ' --- End - Address Search -----------------

        ' --- Contact Search -----------------------
        If Trim(arrParamString(43)) <> "" Then
            strValue = Replace(arrParamString(43), "'", "''")
            ' Search Address Table
            strSql &= " And AssH.pRowID in (Select AssCon.AssoID From AssoContact AssCon " & _
                " Left join gdCountry ConCountry on ConCountry.pGenRowID = AssCon.CountryID " & _
                " Left Join AssoAddress ConAdd on ConAdd.pRowID = AssCon.StationAtID " & _
                " Left join gdCountry SACountry on SACountry.pGenRowID = ConAdd.CountryID " & _
                " Left join GenMst SAZone on SAZone.GenID = '205' And SAZone.pGenRowID = ConAdd.ZoneID " & _
                " Where AssCon.AssoID = AssH.pRowID "
            ' Search Specific Address Type
            If Val(arrParamString(27)) > 0 Then
                strSql &= " and Convert(int,AssCon.ContType) = " & Trim(arrParamString(27)) & " "
            End If
            ' Search Contact Fields
            strSql &= " And ( ISNULL(AssCon.DisplayName,'') like '%" & strValue & "%' " & _
               " Or ISNULL(AssCon.Name,'') like '%" & strValue & "%' " & _
               " Or ISNULL(AssCon.Designation,'') like '%" & strValue & "%' " & _
               " Or ISNULL(AssCon.DirectNo,'') like '%" & strValue & "%' " & _
               " Or ISNULL(AssCon.DirectNo,'') like '%" & strValue & "%' " & _
               " Or ISNULL(AssCon.Extension,'') like '%" & strValue & "%' " & _
               " Or ISNULL(AssCon.MobileNo,'') like '%" & strValue & "%' " & _
               " Or ISNULL(AssCon.ResiAddress,'') like '%" & strValue & "%' " & _
               " Or ISNULL(AssCon.City,'') like '%" & strValue & "%' " & _
               " Or ISNULL(AssCon.Zip,'') like '%" & strValue & "%' " & _
               " Or ISNULL(AssCon.State,'') like '%" & strValue & "%' " & _
               " Or ISNULL(ConCountry.MainDescr,'') like '%" & strValue & "%' " & _
               " Or ISNULL(AssCon.CountryCode,'') like '%" & strValue & "%' " & _
               " Or ISNULL(AssCon.PhoneNo1,'') like '%" & strValue & "%' " & _
               " Or ISNULL(AssCon.PhoneNo2,'') like '%" & strValue & "%' " & _
               " Or ISNULL(AssCon.PhoneNo3,'') like '%" & strValue & "%' " & _
               " Or ISNULL(AssCon.Fax,'') like '%" & strValue & "%' " & _
               " Or ISNULL(AssCon.Email,'') like '%" & strValue & "%' " & _
               " Or ISNULL(AssCon.WebURL,'') like '%" & strValue & "%' " & _
               " Or ISNULL(AssCon.Remarks,'') like '%" & strValue & "%' "

            ' Search Stationed As Fields
            strSql &= " Or ISNULL(ConAdd.DisplayName,'') like '%" & strValue & "%' " & _
               " Or ISNULL(ConAdd.Name,'') like '%" & strValue & "%' " & _
               " Or ISNULL(ConAdd.Address,'') like '%" & strValue & "%' " & _
               " Or ISNULL(ConAdd.City,'') like '%" & strValue & "%' " & _
               " Or ISNULL(ConAdd.Zip,'') like '%" & strValue & "%' " & _
               " Or ISNULL(ConAdd.State,'') like '%" & strValue & "%' " & _
               " Or ISNULL(SACountry.MainDescr,'') like '%" & strValue & "%' " & _
               " Or ISNULL(SAZone.MainDescr,'') like '%" & strValue & "%' " & _
               " Or ISNULL(ConAdd.CountryCode,'') like '%" & strValue & "%' " & _
               " Or ISNULL(ConAdd.PhoneNo1,'') like '%" & strValue & "%' " & _
               " Or ISNULL(ConAdd.PhoneNo2,'') like '%" & strValue & "%' " & _
               " Or ISNULL(ConAdd.PhoneNo3,'') like '%" & strValue & "%' " & _
               " Or ISNULL(ConAdd.Fax,'') like '%" & strValue & "%' " & _
               " Or ISNULL(ConAdd.Email,'') like '%" & strValue & "%' " & _
               " Or ISNULL(ConAdd.WebURL,'') like '%" & strValue & "%' "
            strSql &= "         ) "
            strSql &= " ) "
        End If
        ' --- End - Contact Search -----------------

        ' --- Assorted Search ----------------------
        strSql &= AssoListAssortedSearch(Trim(arrParamString(44)), Trim(arrParamString(28)))
        strSql &= AssoListAssortedSearch(Trim(arrParamString(45)), Trim(arrParamString(29)))
        strSql &= AssoListAssortedSearch(Trim(arrParamString(46)), Trim(arrParamString(30)))
        ' --- End - Assorted Search ----------------

        ' --- Selection Criteria -------------------
        strSql &= FrontObject.GetMultiSelectionHelp("AssH.pRowID", Trim(arrParamString(81)))
        strSql &= FrontObject.GetMultiSelectionHelp("gdC.pGenRowiD", Trim(arrParamString(82)))
        strSql &= FrontObject.GetMultiSelectionHelp("Zone.pGenRowID", Trim(arrParamString(83)))
        strSql &= FrontObject.GetMultiSelectionHelp("AssoCategory.pGenRowID", Trim(arrParamString(84)))
        strSql &= FrontObject.GetMultiSelectionHelp("td.TeamID", Trim(arrParamString(85)), "AssH.pRowID in (Select td.AssoID From vuwAssoDivision td " & _
            " Where td.AssoID = AssH.pRowID ##WHERE## )")
        ' --- End - Selection Criteria -------------
        ' =======================================================================================================

        'Order By
        strSql &= " Order By AssH.DisplayName"
        ' =====================================================================================================
        ds = CommonFxn.GetData(strSql)
        AssociateListing = ds.Tables(0)
    End Function
    Private Function AssoListAssortedSearch(ByVal strSearchString As String, ByVal strSearchType As String) As String
        If Trim(strSearchString) = "" Then Return ""
        Dim strQryStr As String
        strSearchString = Replace(strSearchString, "'", "''")
        strQryStr = ""
        Select Case strSearchType
            Case "11"          ' Group Company
                strQryStr &= " And ISNULL(GroupCompany.SubDescr,'') like '%" & strSearchString & "%' "
            Case "12"          ' Introduced by
                strQryStr &= " And ISNULL(AssH.IntroBy,'') like '%" & strSearchString & "%' "
            Case "13"          ' Associate Category
                strQryStr &= " And ISNULL(AssoCategory.SubDescr,'') like '%" & strSearchString & "%' "

            Case "31"          ' Product
                strQryStr &= " And AssH.pRowID in (Select fk0.AssoID From AssoProduct fk0 " & _
                    " Left join GenMst fk1 On fk1.GenID='035' and fk1.pGenRowID = fk0.ProductID " & _
                    " where fk0.AssoID = AssH.pRowID " & _
                    " And ISNULL(fk1.MainDescr,'') like '%" & strSearchString & "%' )"
            Case "32"          ' Department
                strQryStr &= " And AssH.pRowID in (Select fk0.AssoID From AssoDepartment fk0 " & _
                    " Left join GenMst fk1 On fk1.GenID='315' and fk1.pGenRowID = fk0.DeptID " & _
                    " where fk0.AssoID = AssH.pRowID " & _
                    " And ISNULL(fk1.MainDescr,'') like '%" & strSearchString & "%' )"

            Case "21"          ' Currency
                strQryStr &= " And ISNULL(Currency.MainDescr,'') like '%" & strSearchString & "%' " & _
                    " Or ISNULL(Currency.Abbrv,'') like '%" & strSearchString & "%' "
            Case "22"          ' Price Terms
                strQryStr &= " And ISNULL(PriceTerm.MainDescr,'') like '%" & strSearchString & "%' " & _
                    " Or ISNULL(PriceTerm.Abbrv,'') like '%" & strSearchString & "%' "
            Case "23"          ' Payment Terms
                strQryStr &= " And ISNULL(PayTerm.MainDescr,'') like '%" & strSearchString & "%' " & _
                    " Or ISNULL(PayTerm.Abbrv,'') like '%" & strSearchString & "%' "
            Case "24"          ' Ship Via
                strQryStr &= " And ISNULL(ShipMode.MainDescr,'') like '%" & strSearchString & "%' " & _
                    " Or ISNULL(ShipMode.Abbrv,'') like '%" & strSearchString & "%' "

            Case "71"          ' Year of Establishment
                strQryStr &= " And ISNULL(AssH.EstYear,'') like '%" & strSearchString & "%' "
            Case "72"          ' Year of Turnover
                strQryStr &= " And ISNULL(AssH.TurnoverYear,'') like '%" & strSearchString & "%' "
            Case "73"          ' Turnover in US $
                strQryStr &= " And ISNULL(AssH.DollarTurnover,'') like '%" & strSearchString & "%' "
            Case "74"          ' Turnover in Rs.
                strQryStr &= " And ISNULL(AssH.RsTurnOver,'') like '%" & strSearchString & "%' "
            Case "75"          ' Main Client(s)
                strQryStr &= " And AssH.pRowID in (Select fk0.AssoID From AssoVendorDetails fk0 " & _
                    " Where fk0.AssoID = AssH.pRowID " & _
                    "       And ISNULL(fk0.ClientName,'') like '%" & strSearchString & "%' )"

            Case Else       ' UDP
                strQryStr &= " And AssH.pRowID in (Select UDP.ContextID From UDPs UDP " & _
                    " where UDP.ContextID = AssH.pRowID " & _
                    "       And UDP.UDPID = '" & strSearchType & "' " & _
                    "       And UDP.UDPValue like '%" & strSearchString & "%' )"
        End Select
        Return strQryStr
    End Function
#End Region

#Region " Generate - Associate Address Listing - Customer: 01; Vendor: 02; Liasion Agencies:21; Yellow Page: 81; Personal Address Book: 82; Company: 91 "
    Public Function AssociateAddressListing(ByVal strAssoType As String) As DataTable
        Dim strSql As String


        If strAssoType = "01" Then
            strReportName = "Customer Address Listing"
        ElseIf strAssoType = "02" Then
            strReportName = "Vendor Address Listing"
        ElseIf strAssoType = "21" Then
            strReportName = "Liasion Agencies Address Listing"
        ElseIf strAssoType = "81" Then
            strReportName = "Yellow Pages Address Listing"
        ElseIf strAssoType = "82" Then
            strReportName = "Personal Address Book Address Listing"
        ElseIf strAssoType = "91" Then
            strReportName = "Company Address Listing"
        End If
        strSql = " Select aAdd.pRowID As _H_AddrRowID, AssH.pRowID as _H_pRowID, AssH.AssociateTypeID as _H_AssoType, aAdd.AddrType As _H_AddrType, " & _
            " AssH.DisplayName As Name_, " & _
            " ISNULL(sys.SubDescr,'') As Address_Type, aAdd.Name As Office_, aAdd.DisplayName As Display_Name, " & _
            " aAdd.Address, aAdd.City, aAdd.Zip, aAdd.State, ISNULL(GdC.Maindescr,'') as Country, " & _
            " aAdd.CountryCode As Country_Code, aAdd.CityCode As City_Code, " & _
            " aAdd.PhoneNo1 As Phone_No_1, aAdd.PhoneNo2 As Phone_No_2, aAdd.PhoneNo3 As Phone_No_3, " & _
            " aAdd.Fax, aAdd.Email, aAdd.WebURL as URL_, ISNULL(Zone.MainDescr,'') As Zone_, " & _
            " ISNULL(GroupCompany.SubDescr,'') As Group_Company, ISNULL(AssoCategory.SubDescr,'') As Category_ " & _
            "  " & _
            " From AssoHeader AssH " & _
            " Inner join AssoAddress aAdd on aAdd.AssoID = AssH.pRowID And aAdd.AssoMainID = AssH.AssociateTypeID " & _
            " Inner Join sysData22 sys on sys.GenID = '33' And sys.MainID = aAdd.AssoMainID And sys.SubID = aAdd.AddrType " & _
            " Left Join gdCountry gdC On aAdd.CountryID = gdC.pGenRowID " & _
            " Left join GenMst Zone on aAdd.ZoneID = Zone.pGenRowID  and Zone.GenID = '205' " & _
            " Left join GenMst GroupCompany On GroupCompany.GenID='040' and GroupCompany.pGenRowID=AssH.GroupID " & _
            " Left join GenMst AssoCategory On AssoCategory.GenID='305' and AssoCategory.pGenRowID=AssH.CategoryID And AssoCategory.MainID = AssH.AssociateTypeID " & _
            " Where AssH.AssociateTypeID = '" & strAssoType & "' "

        ' -- Advance Search ---------------------------------------------------
        If ContactType > 0 Then
            strSql &= " And AssH.AssociateTypeID = '" & IIf(ContactType = 2, "02", "01") & "' " & _
                " And AssH.pRowID = '" & ContactID & "' "
        End If

        ' Search
        If Trim(arrParamString(45)) <> "" Then
            strSql &= " And ( ISNULL(AssH.DisplayName,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(AssH.Name,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(sys.SubDescr,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(gdC.MainDescr,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(Zone.MainDescr,'')  like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(AssoCategory.SubDescr,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(GroupCompany.SubDescr,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(aAdd.Name,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(aAdd.DisplayName,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(aAdd.Address,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(aAdd.City,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(aAdd.Zip,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(aAdd.State,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(aAdd.CountryCode,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(aAdd.CityCode,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(aAdd.PhoneNo1,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(aAdd.PhoneNo2,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(aAdd.PhoneNo3,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(aAdd.Fax,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(aAdd.Email,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(aAdd.WebURL,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               "  )"
        End If

        ' Status
        If Trim(arrParamString(34)) <> "" Then strSql &= " And aAdd.AddrType = '" & Trim(arrParamString(34)) & "' "

        ' Selection Criteria
        strSql &= FrontObject.GetMultiSelectionHelp("aAdd.CountryID", Trim(arrParamString(81)))
        strSql &= FrontObject.GetMultiSelectionHelp("aAdd.ZoneID", Trim(arrParamString(82)))

        ' Order By
        strSql &= " Order By AssH.DisplayName, aAdd.AddrType, aAdd.pRowID "
        ' =====================================================================================================
        ds = CommonFxn.GetData(strSql)
        AssociateAddressListing = ds.Tables(0)
    End Function
#End Region

#Region " Generate - Associate Contact Listing - Customer: 01; Vendor: 02; Liasion Agencies: 21; Yellow Page: 81; Personal Address Book: 82; Company: 91 "
    Public Function AssociateContactListing(ByVal strAssoType As String) As DataTable
        Dim strSql As String

        If strAssoType = "01" Then
            strReportName = "Customer Contact Listing"
        ElseIf strAssoType = "02" Then
            strReportName = "Vendor Contact Listing"
        ElseIf strAssoType = "21" Then
            strReportName = "Liasion Agencies Contact Listing"
        ElseIf strAssoType = "81" Then
            strReportName = "Yellow Pages Contact Listing"
        ElseIf strAssoType = "82" Then
            strReportName = "Personal Address Book Contact Listing"
        ElseIf strAssoType = "91" Then
            strReportName = "Cmpany Contact Listing"
        End If

        strSql = " Select aCont.pRowID As _H_ContactRowID, AssH.pRowID as _H_pRowID, AssH.AssociateTypeID as _H_AssoType, aCont.ContType As _H_ContactType, " & _
            " AssH.DisplayName As Name_, " & _
            " ISNULL(sys.SubDescr,'') As Contact_Type, " & _
            " aCont.Name As Contact_Name, aCont.DisplayName  As Display_Name, aCont.Designation As Title_, " & _
            " Direct_No = aCont.DirectNo + (Case LTRIM(RTRIM(aCont.Extension)) When '' Then '' Else 'x'+aCont.Extension End), " & _
            " aCont.Email As Email_, aCont.WebURL As Personal_Web_Page, aCont.MobileNo As Mobile_No, " & _
            " " & _
            " ISNULL(sysA.SubDescr,'') As Office_Type, ISNULL(aAdd.DisplayName,'') As Stationed_At, " & _
            " ISNULL(aAdd.Address,'') As Office_Address, ISNULL(aAdd.City,'') As Office_City, ISNULL(aAdd.Zip,'') As Office_Zip, " & _
            " ISNULL(aAdd.State,'') As Office_State, ISNULL(GdC.Maindescr,'') as Office_Country, " & _
            " ISNULL(aAdd.CountryCode,'') As Office_Country_Code, ISNULL(aAdd.CityCode,'') As Office_City_Code, " & _
            " ISNULL(aAdd.PhoneNo1,'') As Office_Phone_No_1, ISNULL(aAdd.PhoneNo2,'') As Office_Phone_No_2, " & _
            " ISNULL(aAdd.PhoneNo3,'') As Office_Phone_No_3, ISNULL(aAdd.Fax,'') As Office_Fax, " & _
            " ISNULL(aAdd.Email,'') As Office_Email, ISNULL(aAdd.WebURL,'') as Office_URL_, " & _
            " ISNULL(Zone.MainDescr,'') As Office_Zone, " & _
            " " & _
            " aCont.ResiAddress As Residence_Address, aCont.City As Residence_City, aCont.Zip As Residence_Zip, " & _
            " aCont.State As Residence_State, ISNULL(contC.Maindescr,'') As Residence_Country, " & _
            " aCont.CountryCode As Residence_Country_Code, aCont.CityCode As Residence_City_Code, aCont.PhoneNo1 As Residence_Phone_No_1, " & _
            " aCont.PhoneNo2 As Residence_Phone_No_2, aCont.PhoneNo3 As Residence_Phone_No_3, aCont.Fax As Residence_Fax, " & _
            " aCont.DateOfBirth As Date_of_Birth, aCont.DateOfAnniv As Date_of_Anniversary, " & _
            " aCont.Remarks As Comments,aCont.recenable as _H_recEnable, " & _
            " Status_ = (Case aCont.recEnable When 1 Then 'Active' Else 'Disabled' End), " & _
            " " & _
            " ISNULL(GroupCompany.SubDescr,'') As Group_Company, ISNULL(AssoCategory.SubDescr,'') As Category_ " & _
            " From AssoHeader AssH " & _
            " Inner Join AssoContact aCont On aCont.AssoID = AssH.pRowID And aCont.AssoMainID =  AssH.AssociateTypeID " & _
            " Inner Join sysData22 sys on sys.GenID = '34' And sys.MainID = aCont.AssoMainID And sys.SubID = aCont.ContType " & _
            " Left Join gdCountry contC On aCont.CountryID = contC.pGenRowID " & _
            " Left join AssoAddress aAdd on aAdd.AssoID = AssH.pRowID " & _
            "           And aAdd.AssoMainID = AssH.AssociateTypeID And aAdd.pRowID = aCont.StationAtID " & _
            " Left Join sysData22 sysA on sysA.GenID = '33' And sysA.MainID = AssH.AssociateTypeID  And sysA.SubID = aAdd.AddrType " & _
            " Left Join gdCountry gdC On aAdd.CountryID = gdC.pGenRowID " & _
            " Left join GenMst Zone on aAdd.ZoneID = Zone.pGenRowID And Zone.GenID = '205' " & _
            " Left join GenMst GroupCompany On GroupCompany.GenID='040' And GroupCompany.pGenRowID=AssH.GroupID " & _
            " Left join GenMst AssoCategory On AssoCategory.GenID='305' " & _
            "           And AssoCategory.pGenRowID=AssH.CategoryID And AssoCategory.MainID = AssH.AssociateTypeID " & _
            " Where AssH.AssociateTypeID = '" & strAssoType & "' "
        If ContactType > 0 Then
            strSql &= " And AssH.AssociateTypeID = '" & IIf(ContactType = 2, "02", "01") & "' " & _
                " And AssH.pRowID = '" & ContactID & "' "
            If Trim(AssoContactID) <> "" Then strSql &= " And aCont.pRowID = '" & AssoContactID & "' "
        End If

        ' -- Advance Search ---------------------------------------------------
        ' Search
        If Trim(arrParamString(45)) <> "" Then
            strSql &= " And ( ISNULL(AssH.DisplayName,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(AssH.Name,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(AssoCategory.SubDescr,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(GroupCompany.SubDescr,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " " & _
               " Or ISNULL(sys.SubDescr,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(aCont.Name,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(aCont.DisplayName,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or aCont.DirectNo + (Case LTRIM(RTRIM(aCont.Extension)) When '' Then '' Else 'x'+aCont.Extension End) like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(aCont.Designation,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(aCont.WebURL,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(aCont.MobileNo,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(aCont.WebURL,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(aCont.ResiAddress,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(aCont.City,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(aCont.Zip,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(aCont.State,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(contC.MainDescr,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(aCont.CountryCode,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(aCont.CityCode,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(aCont.PhoneNo1,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(aCont.PhoneNo2,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(aCont.PhoneNo3,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(aCont.Fax,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(aCont.Remarks,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " " & _
               " Or ISNULL(sysA.SubDescr,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(aAdd.Name,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(aAdd.DisplayName,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(aAdd.City,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(aAdd.Address,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(aAdd.Zip,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(aAdd.State,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(gdC.MainDescr,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(Zone.MainDescr,'')  like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(aAdd.CountryCode,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(aAdd.CityCode,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(aAdd.PhoneNo1,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(aAdd.PhoneNo2,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(aAdd.PhoneNo3,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(aAdd.Fax,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(aAdd.Email,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(aAdd.WebURL,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               "  )"
        End If

        ' Status
        If Trim(arrParamString(34)) <> "" Then strSql &= " And aCont.ContType = '" & Trim(arrParamString(34)) & "' "

        ' Contact Enable And Disabled
        If Trim(arrParamString(35)) <> "" Then strSql &= " And aCont.recEnable = " & Val(arrParamString(35)) & " "
        ' Selection Criteria
        strSql &= FrontObject.GetMultiSelectionHelp("aAdd.CountryID", Trim(arrParamString(81)))
        strSql &= FrontObject.GetMultiSelectionHelp("aAdd.ZoneID", Trim(arrParamString(82)))
        strSql &= FrontObject.GetMultiSelectionHelp("aCont.CountryID", Trim(arrParamString(83)))

        ' Order By
        strSql &= " Order By AssH.DisplayName, aCont.ContType, aCont.pRowID "
        ' =====================================================================================================
        ds = CommonFxn.GetData(strSql)
        AssociateContactListing = ds.Tables(0)
    End Function
#End Region

#Region " Generate - Customer Department Listing "
    Public Function CustomerDepartmentListing() As DataTable
        Dim strSql As String

        strReportName = "Customer Department Listing"

        strSql = "Select AssH.pRowID as _H_pRowID, AssH.AssociateTypeID as _H_AssoType, " & _
            " Customer_ = (Case LTRIM(RTRIM(AssH.DisplayName)) When '' Then AssH.Name Else AssH.DisplayName End), " & _
            " ISNULL(Department.MainDescr,'') As Department_, ISNULL(AssoCategory.SubDescr,'') As Category_, " & _
            " ISNULL(GroupCompany.SubDescr,'') As Group_Company, " & _
            " ISNULL(MainAddC.MainDescr,'') As Country_, ISNULL(MainAddZ.MainDescr,'') As Zone_ " & _
            " From AssoHeader AssH " & _
            " Left Join AssoDepartment Dept on Dept.AssoID = AssH.pRowID And Dept.AssoMainID = '01' " & _
            " Left join GenMst Department On Department.GenID='315' And Department.pGenRowID=Dept.DeptID " & _
            " Left join GenMst GroupCompany On GroupCompany.GenID='040' And GroupCompany.pGenRowID=AssH.GroupID " & _
            " Left join GenMst AssoCategory On AssoCategory.GenID='305' And AssoCategory.pGenRowID=AssH.CategoryID And AssoCategory.MainID = AssH.AssociateTypeID " & _
            " Left join AssoAddress MainAdd on MainAdd.AssoID = AssH.pRowID And MainAdd.AssoMainID = AssH.AssociateTypeID And MainAdd.AddrType='01' " & _
            " Left Join GenMst MainAddC On MainAdd.CountryID = MainAddC.pGenRowID " & _
            " Left Join GenMst MainAddZ On MainAdd.ZoneID = MainAddZ.pGenRowID " & _
            " Where AssH.AssociateTypeID = '01' "

        If ContactType > 0 Then
            strSql &= " And AssH.AssociateTypeID = '" & IIf(ContactType = 2, "02", "01") & "' " & _
                " And AssH.pRowID = '" & ContactID & "' "
        End If

        ' -- Advance Search ---------------------------------------------------
        If Trim(arrParamString(45)) <> "" Then
            strSql &= " And ( ISNULL(AssH.DisplayName,'') like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(AssH.Name,'')  like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(Department.MainDescr,'')  like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(AssoCategory.SubDescr,'')  like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(GroupCompany.SubDescr,'')  like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(MainAddC.MainDescr,'')  like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(MainAddZ.MainDescr,'')  like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(MainAdd.Name,'')  like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(MainAdd.City,'')  like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(MainAdd.Zip,'')  like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               " Or ISNULL(MainAdd.State,'')  like '%" & Replace(arrParamString(45), "'", "''") & "%' " & _
               "  )"
        End If

        ' Status
        If Val(arrParamString(35)) > 0 Then
            strSql &= " And AssH.ApproveDt is " & IIf(Val(arrParamString(35)) > 1, "", "not") & " Null "
        End If

        ' Selection Criteria
        strSql &= FrontObject.GetMultiSelectionHelp("AssH.pRowID", Trim(arrParamString(81)))
        strSql &= FrontObject.GetMultiSelectionHelp("MainAdd.CountryID", Trim(arrParamString(82)))
        strSql &= FrontObject.GetMultiSelectionHelp("MainAdd.ZoneID", Trim(arrParamString(83)))
        strSql &= FrontObject.GetMultiSelectionHelp("Dept.DeptID", Trim(arrParamString(84)))
        strSql &= FrontObject.GetMultiSelectionHelp("AssH.GroupID", Trim(arrParamString(85)))
        strSql &= FrontObject.GetMultiSelectionHelp("AssH.CategoryID", Trim(arrParamString(86)))

        ' Order By
        strSql &= " Order By Customer_, Department_"
        ' =====================================================================================================
        ds = CommonFxn.GetData(strSql)
        CustomerDepartmentListing = ds.Tables(0)
    End Function
#End Region
#End Region

#Region " Generate - Team Listing "
    Public Function TeamListing(ByVal strTeamType As String) As DataTable
        Dim strQry, strValue, strValue1 As String
        Dim ds1 As DataSet
        Dim intLoop, intLoop1 As Integer

        If strTeamType = "99" Then
            strReportName = "Team Listing"
        Else
            strQry = " SELECT sys.SubID, ISNULL(ur.SubDescr,sys.SubDescr) As SubDescr " & _
                " FROM Sysdata22 sys " & _
                " LEFT JOIN userData22 ur on ur.GenID = sys.GenID And ur.MainID = sys.MainID  And ur.SubID = sys.SubID " & _
                " WHERE sys.GenID = '35' And sys.MainID = '00' And sys.SubID = '" & strTeamType & "' "

            ds = CommonFxn.GetData(strQry)
            strReportName = ds.Tables(0).Rows(0).Item("SubDescr") & " Listing"
        End If

        If strTeamType = "99" Then 'Team
            strQry = " Select Hdr.pRowID As _H_pRowID, Hdr.TeamDescr As Team, " & _
                " ISNULL(UMst.UserName,'') As Coordinator, Hdr.CoUserID as _H_CoUserID, " & _
                " (Select Count(*) From TeamDtl td1 " & _
                "       Where td1.TeamHdrID = Hdr.pRowID And td1.UserType = '01') As MR, " & _
                " (Select Count(*) From TeamDtl td2 " & _
                "       Where td2.TeamHdrID = Hdr.pRowID And td2.UserType = '02') As LR, " & _
                " (Select Count(*) From TeamDtl td3 " & _
                "       Where td3.TeamHdrID = Hdr.pRowID And td3.UserType = '03') As QR, " & _
                " (Select Count(*) From TeamDtl td4 " & _
                "       Where td4.TeamHdrID = Hdr.pRowID And td4.UserType = '04') As QPA, " & _
                " Hdr.recAddDt As Created_on, ISNULL(u1.UserName,'') As Modified_by, " & _
                " Hdr.recDt As Modified_on " & _
                " From TeamHdr Hdr " & _
                " Left Join UserMaster UMst on UMst.pUserID = Hdr.CoUserID " & _
                " Left Join UserMaster u1 on u1.pUserID = Hdr.recUser " & _
                " Order by Team "
            ds = CommonFxn.GetData(strQry)
        Else 'MR, LR, QR, QPA
            strQry = " Select Hdr.pRowID as _H_pRowID, Hdr.HeadUserID as _H_HeadUserID, " & _
                " Hdr.UserName Team, Space(5000) as Staff, " & _
                " (Select Count(*) from SubTeamDtl Where SubTeamHdrID = Hdr.pRowID) as Count, " & _
                " Space(100) As Created_on, Space(100) As Modified_by, " & _
                " Space(100) As Modified_on " & _
                " From SubTeamHeader Hdr " & _
                " Where Hdr.UserType = '" & strTeamType & "' " & _
                " Order by Team "

            ds = CommonFxn.GetData(strQry)

            For intLoop = 0 To ds.Tables(0).Rows.Count - 1
                strQry = " Select sd.UserID as _H_UserID, ISNULL(um.UserName,'') As UserName, " & _
                    " sd.recAddDt As Created_on, ISNULL(u1.UserName,'') As Modified_by, " & _
                    " sd.recDt As Modified_on " & _
                    " From SubTeamDtl sd " & _
                    " Left Join UserMaster um on um.pUserID = sd.UserID " & _
                    " Left Join UserMaster u1 on u1.pUserID = sd.recUser " & _
                    " Where sd.SubTeamHdrID = '" & ds.Tables(0).Rows(intLoop).Item("_H_pRowID") & "' " & _
                    " Order by UserName "
                ds1 = CommonFxn.GetData(strQry)

                strValue = "" : strValue1 = ""
                For intLoop1 = 0 To ds1.Tables(0).Rows.Count - 1
                    strValue = ds1.Tables(0).Rows(intLoop1).Item("UserName")
                    strValue1 &= IIf(Trim(strValue1) = "", "", ", ") & strValue

                    ds.Tables(0).Rows(intLoop).Item("Created_on") = ds1.Tables(0).Rows(intLoop1).Item("Created_on")
                    ds.Tables(0).Rows(intLoop).Item("Modified_by") = ds1.Tables(0).Rows(intLoop1).Item("Modified_by")
                    ds.Tables(0).Rows(intLoop).Item("Modified_on") = ds1.Tables(0).Rows(intLoop1).Item("Modified_on")
                Next
                ds.Tables(0).Rows(intLoop).Item("Staff") = strValue1

            Next

        End If

        ' =====================================================================================================
        Return ds.Tables(0)
    End Function
#End Region

#Region " Generate - User Master Listing "
    Public Function UserMasterListing() As DataTable
        Dim strQry As String
        Dim intLoop As Integer
        strReportName = "User Listing"

        strQry = " Select um.pUserID as _H_pUserID, um.LoginName as Login_As, um.UserName as User_Name, " & _
            " CASE When um.IsAdmin = 1 then 'ADMIN' Else '' End as Is_Admin, " & _
            " Associate_ = CASE " & _
            "           When ISNULL(Convert(int,ah.AssociateTypeID),0) = 1 Then 'Customer: ' + ISNULL(ah.DisplayName,'') " & _
            "           When ISNULL(Convert(int,ah.AssociateTypeID),0) = 2 Then 'Vendor: ' + ISNULL(ah.DisplayName,'') " & _
            "           Else 'Employees' End, " & _
            " um.Desg, um.Email, um.WebUrl, um.Address, um.City, um.Zip, um.State, " & _
            " ISNULL(GdC.Maindescr,'') as Country, um.PhoneNo1 as Phone_No_1, " & _
            " um.PhoneNo2 as Phone_No_2, um.Fax, um.PageSize, " & _
            " CASE When um.DateFormat = 1 then 'dd/MM/yyyy' When um.DateFormat = 2 Then 'MM/dd/yyyy' " & _
            "         Else '' End as Date_Format, " & _
            " um.JoiningDt as Date_of_Joining, um.LeavingDt as Date_of_Leaving, um.LeaseTill as Lease_Till, " & _
            " um.BirthDt as Date_of_Birth, um.AnniversaryDt as Date_of_Anniversary, " & _
            " um.recAddDt As Created_on, " & _
            " ISNULL(u1.UserName,'') As Modified_by,  um.recDt As Modified_on " & _
            " From UserMaster um " & _
            " Left Join gdCountry gdC On gdC.pGenRowID = um.CountryID " & _
            " Left Join AssoHeader ah on ah.pRowID = um.fContactID " & _
            " Left Join UserMaster u1 on u1.pUserID = um.recUser " & _
            " Where 1=1 " & IIf(ContactType > 0, " And um.pUserID = '" & UserID & "' ", "") & " " & _
            " Order By um.UserName "
        ' =====================================================================================================
        ds = CommonFxn.GetData(strQry)

        For intLoop = 0 To ds.Tables(0).Rows.Count - 1
            ds.Tables(0).Rows(intLoop).Item("Login_As") = Trim(CommonFxn.DecrypStr("", ds.Tables(0).Rows(intLoop).Item("Login_As"), 50))
        Next

        Return ds.Tables(0)
    End Function
#End Region

#Region " Task to-do - Self "
    Private Function UserTaskToDo() As DataTable
        Dim strSql, strValue As String

        strValue = ""
        strSql = " Select 2 As _H_recType, Dtl.pRowID As _H_pRowID, Dtl.DueDate As Day_,  Dtl.DueDate As Date_, " & _
            " ISNULL(us.UserName,'') as QR, ISNULL(us.UserName,'') As Inspector, Space(10) As Zone_, " & _
            " Space(10) as Vendor_Address, Space(10) as Vendor, " & _
            " Space(10) as Customer, Space(10) As Department, " & _
            " Space(10) As Buyer_PO_No, Space(10) As Temporary_PO_No, " & _
            " ISNULL(gActivity.MainDescr,'') As Activity,  Dtl.TaskTitle As Customer_Item_Reference, " & _
            " Space(10) As Vendor_Item_Reference, Space(10) As Item_No, Space(10) As Color_, " & _
            " Activity_Status = (Case When Dtl.recEnable = 0 Then 'Cancelled' " & _
            "                 When Dtl.recEnable = 1 And Dtl.CompleteDt is not Null Then 'Completed' " & _
            "                 When Dtl.recEnable = 1 And Dtl.CompleteDt is Null And DateDiff(day, Dtl.DueDate, getdate()) > 0 Then 'Overdue' " & _
            "                 Else 'Pending' " & _
            "           End), " & _
            " Space(10) As Car_Required, Space(10) As Status, Space(10) As Time_Spent_In_hrs, " & _
            " Dtl.TaskDescr As Remarks, Space(10) As Total_Time_Spent_In_hrs, " & _
            " Space(10) As _H_VendorID, Space(10) As _H_CustomerID, " & _
            " ISNULL(Dtl.UserID,'') As _H_QRID, '' As _H_POID, ISNULL(Dtl.CatgID,'') As _H_ActivityID " & _
            " From UserTaskDtl Dtl " & _
            " Inner Join GenMst gActivity On gActivity.GenID = '048' And gActivity.pGenRowID = Dtl.CatgID " & _
            " Left join UserMaster us On us.pUserID = Dtl.UserID " & _
            " Where Dtl.UserID = '" & UserID & "' And Dtl.TaskID IS NULL "

        ' -- Quick Search ----------------------------------------
        If Trim(arrParamString(47)) <> "" Then
            strValue = Trim(arrParamString(47))
            strSql &= " And ( ISNULL(Sys.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Dtl.TaskTitle,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Dtl.TaskDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%'" & _
                    " Or ISNULL(us.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%'" & _
                    "   ) "
        End If
        ' --------------------------------------------------------

        ' == Advance Search ============================================================================
        ' -- Period ----------------------------------------------
        strSql &= " And Dtl.DueDate >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, Dtl.DueDate) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
        ' -- End - Period ----------------------------------------

        ' -- Activity --------------------------------------------
        If Trim(Mid(arrParamString(25), 5, 10)) <> "" Then strSql &= " And Dtl.CatgID = '" & Trim(Mid(arrParamString(25), 5, 10)) & "' "
        ' -- End - Activity --------------------------------------

        ' -- QR Status -------------------------------------------
        ' All~|Not Planned~10|Planned~20|Inspected~30|Aborted~40
        Select Case Val(arrParamString(26))
            Case 20             ' Planned / Pending
                strSql &= " And Dtl.recEnable = 1 And Dtl.CompleteDt is null "
            Case 30             ' Inspected / Completed
                strSql &= " And Dtl.recEnable = 1 And Dtl.CompleteDt is not null "
            Case 40             ' Aborted / Cancelled
                strSql &= " And Dtl.recEnable = 0 "
            Case Else
                ' DO Nothing
        End Select
        ' -- End - QR Status -------------------------------------

        ' -- Selection Criteria ----------------------------------
        '       NONE
        ' -- End - Selection Criteria ----------------------------
        ' == End - Advance Search ======================================================================

        ' =====================================================================================================
        ds = CommonFxn.GetData(strQry)

        Return ds.Tables(0)
    End Function
#End Region

#Region " Exceptions Reporting "

#Region " Build Task to-do Exceptions Query "
    Public Function BuildTaskToDoExceptionsQuery(Optional ByVal strBTTDEQUserID As String = "", Optional ByVal blnUseConfig As Boolean = True) As String
        Dim strQry As String
        If Trim(strBTTDEQUserID) = "" Or Not CommonFxn.GetOption("401091025") Then strBTTDEQUserID = UserID

        strQry = " Select '048' As ActivityTypeID, 'Task to-do' As ActivityTypeDescr, " & _
            " UST.CatgID As ActivityID, Convert(char(2),'') As SubActivityID, UST.pRowID As _H_RowID, " & _
            " 0 As ExceptionType " & _
            " From UserTaskDtl UST " & _
            " Inner Join GenMst gdActivity on gdActivity.pGenRowID = UST.CatgID "
        If blnUseConfig Then
            strQry &= " Inner Join sysAlertConfig sys on sys.AlertType = '048' And sys.ActivityGenID = UST.CatgID " & _
            " And sys.ExceptionDays0 is not null "
        End If
        strQry &= " Where UST.recEnable = 1 And UST.TaskID IS NULL "

        If blnUseConfig Then
            strQry &= " And UST.CompleteDt is null And DateDiff(day, getdate(), UST.DueDate) <= 0-sys.ExceptionDays0 "
        Else
            If Val(arrParamString(24)) = 1 Then
                strQry &= " And UST.CompleteDt is not null "
            Else
                strQry &= " And UST.CompleteDt is null "
            End If
        End If

        ' ---- Check of Self Or Team ----------------------------------
        strQry &= " And ( " & _
            "               (gdActivity.numVal1 = 0 And UST.UserID = '" & strBTTDEQUserID & "') " & _
            "           Or " & _
            "               (gdActivity.numVal1 = 1 And UST.UserID " & _
            "                       in (" & GetUsersInTeam(strBTTDEQUserID) & ") ) " & _
            " ) "
        ' -------------------------------------------------------------
        strQry &= " Group by UST.CatgID, UST.pRowID "
        Return strQry
    End Function
#End Region

#Region " 012048 - Generate - Task to-do Exception Reporting "
    Public Function ExceptionReportingTaskToDo() As DataTable
        Dim strSql, strValue, strActivityID As String
        Dim intExceptionType As Integer

        strReportName = "Task to-do - Alerts & Exceptions"

        ' -- Set Role --------------------------------------------
        intExceptionType = Val(arrParamString(26))
        strActivityID = ""
        ' -- End - Set Role --------------------------------------

        ' == Base Query ================================================================================
        strSql = BuildTaskToDoExceptionsQuery(Replace(Trim(arrParamString(81)), "'", ""), Trim(arrParamString(2)) = "")
        strSql = " Select gdActivity.MainDescr As Task_Category, Us.UserName As User_Name, " & _
            " UST.DueDate As Due_Date, UST.CompleteDt As Completion_Date, " & _
            " UST.TaskTitle As Task_Title, UST.TaskDescr As Description_, " & _
            " Status_ = (Case When UST.recEnable = 0 Then 'Cancelled' " & _
            "               When UST.recEnable = 1 And UST.CompleteDt is not null Then 'Completed' " & _
            "               When UST.recEnable = 1 And UST.CompleteDt is null And DateDiff(day, UST.DueDate, getdate()) >= 0 Then 'Overdue' " & _
            "               Else 'Pending' " & _
            "           End), " & _
            " tbl._H_RowID " & _
            " From (" & strSql & ") tbl " & _
            " Inner Join GenMst gdActivity on gdActivity.pGenRowID = tbl.ActivityID " & _
            " Inner Join UserTaskDtl UST on UST.pRowID = tbl._H_RowID And UST.TaskID IS NULL " & _
            " Inner join UserMaster us On us.pUserID = UST.UserID " & _
            " Where 1=1 "
        If Trim(strActivityID) <> "" Then strSql &= " And tbl.ActivityID = '" & strActivityID & "' "
        ' ==============================================================================================

        ' == Advance Search ============================================================================
        ' -- Period ----------------------------------------------
        If Trim(arrParamString(2)) = "" Then
            strSql &= " And DateAdd(d, -1, UST.DueDate) < getdate() "
        Else
            strValue = IIf(Val(arrParamString(24)) = 1, "UST.CompleteDt", "UST.DueDate")
            strSql &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                " And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
        End If
        ' -- End - Period ----------------------------------------

        ' -- Activity --------------------------------------------
        ' All~99|All Shared Task(s)~98|All Personal Task(s)~97|
        Select Case Val(arrParamString(25))
            Case 99             ' All
                ' DO Nothing
            Case 98             ' All Shared Task(s)
                strSql &= " And gdActivity.numVal1 = 1 "
            Case 97             ' All Personal Task(s)
                strSql &= " And gdActivity.numVal1 = 0 "
            Case Else
                If Trim(arrParamString(25)) <> "" Then strSql &= " And UST.CatgID = '" & Trim(arrParamString(25)) & "' "
        End Select
        ' -- End - Activity --------------------------------------

        ' -- Status ----------------------------------------------
        ' All~|Pending~10|Overdue~20|Completed~30|Cancelled~40
        Select Case Val(arrParamString(26))
            Case 10             ' Pending
                strSql &= " And UST.recEnable = 1 And UST.CompleteDt is null "
            Case 20             ' Overdue
                strSql &= " And UST.recEnable = 1 And UST.CompleteDt is null And DateDiff(day, UST.DueDate, getdate()) >= 0"
            Case 30             ' Completed
                strSql &= " And UST.recEnable = 1 And UST.CompleteDt is not null "
            Case 40             ' Cancelled
                strSql &= " And UST.recEnable = 0 "
            Case Else
                ' DO Nothing
        End Select
        ' -- End - Status ----------------------------------------

        ' -- Search ----------------------------------------------
        If Trim(arrParamString(43)) <> "" Then
            strValue = Trim(arrParamString(43))
            strSql &= " And ( UST.TaskTitle like '" & Replace(Trim(strValue), "'", "''") & "%' " & _
                "   Or UST.TaskDescr like '" & Replace(Trim(strValue), "'", "''") & "%' " & _
                "   Or Us.UserName like '" & Replace(Trim(strValue), "'", "''") & "%' " & _
                "   Or gdActivity.MainDescr like '" & Replace(Trim(strValue), "'", "''") & "%') "
        End If
        ' -- End - Search ----------------------------------------

        ' -- Selection Criteria ----------------------------------
        '       NONE
        ' -- End - Selection Criteria ----------------------------
        ' == End - Advance Search ======================================================================

        'Order By
        strSql &= "Order By Due_Date Desc, Completion_Date Desc, tbl.ActivityID, UST.pRowID Desc"
        ds = CommonFxn.GetData(strSql)
        ExceptionReportingTaskToDo = ds.Tables(0)
    End Function
#End Region

#End Region
End Class
