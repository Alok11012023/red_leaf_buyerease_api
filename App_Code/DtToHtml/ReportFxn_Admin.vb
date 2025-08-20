Partial Public Class ReportFxn

#Region " Generate - General Master Listing "
    Public Function GeneralMasterListing(ByVal strGenID As String, ByVal strMainID As String) As DataTable
        Dim strGenDescr, strJoin As String

        strQry = "Select GenDescr, SubDescr From GenDefExploded Where GenID = '" & strGenID & "' And MainID  = '" & strMainID & "' "
        ds = CommonFxn.GetData(strQry)
        strGenDescr = Trim(ds.Tables(0).Rows(0).Item("GenDescr")) _
            & IIf(Trim(ds.Tables(0).Rows(0).Item("SubDescr")) = "", "", " - " & Trim(ds.Tables(0).Rows(0).Item("SubDescr")))
        strReportName = strGenDescr & " Listing "
        strGenDescr = Replace(Replace(strGenDescr, " ", "_"), "-", "_")

        ' =====================================================================================================
        strJoin = "" : strQry = " Select gm.pGenRowID As _H_RowID, "
        Select Case strGenID
            Case "020"      ' Product Sub-Category
                strQry &= " gm.MainDescr As " & strGenDescr & ", gm.Abbrv As Short_Name, " & _
                " ISNULL(g1.MainDescr,'') As Product_Category, "
                strJoin &= " Left Join GenMst g1 on g1.pGenRowID = gm.chrVal1 "

            Case "035"      'Product 
                strQry &= " gm.MainDescr As " & strGenDescr & ", gm.Abbrv As Short_Name, " & _
                " ISNULL(g1.MainDescr,'') As Product_Sub_Category, " & _
                " ISNULL(g2.MainDescr,'') As Product_Category, " & _
                " CASE When gm.numVal1 = 1 then 'Yes' Else '' End as Is_a_Set, " & _
                " CASE When gm.numVal2 = 1 then 'Yes' Else '' End as Color_Applicable, " & _
                " CASE When gm.numVal3 = 1 then 'Yes' Else '' End as Size_Group_Applicable, "
                strJoin &= " Left Join GenMst g1 on g1.pGenRowID = gm.chrVal3 " & _
                    " Left Join GenMst g2 on g2.pGenRowID = g1.chrVal1 "

            Case "045"      'Production Activities
                strQry &= " gm.MainDescr As " & strGenDescr & ", gm.Abbrv As ShortName, gm.numVal1 as Days, " & _
                " CASE When gm.numVal2 = 1 then 'Yes' Else '' End as Not_Required_in_Repeat_Order, " & _
                " ISNULL(sys.MainDescr,'') as Responsibility, "
                strJoin &= " Left Join sysData22 sys on sys.MainID = gm.chrVal1 And sys.GenID = '35' "

            Case "047"      'Sampling Activities
                strQry &= " gm.MainDescr As Sampling_Activities, gm.Abbrv As ShortName, gm.numVal1 as Days, " & _
                " CASE When gm.numVal2 = 1 then 'Yes' Else '' End as Set_As_Default, " & _
                " ISNULL(sys.MainDescr,'') as Responsibility, "
                strJoin &= " Left Join sysData22 sys on sys.MainID = gm.chrVal1 And sys.GenID = '35' "

            Case "060"      'Time Zone
                strQry &= " MainDescr As Name, Abbrv As Time_Zone, numVal1 as GMT_Offset_hrs, "

            Case "075"      'File Type
                strQry &= " MainDescr As " & strGenDescr & ", Abbrv As Extension, ImageName as File_Icon, " & _
                " CASE When gm.numVal1 = 2 then 'Document' When gm.numVal1 = 1 Then 'Image' Else 'Others' End as Type, "

            Case "085", "090", "260", "285"      'BuyerEase News, FAQ - Groups, Download - Groups, News
                strQry &= " gm.MainDescr As " & strGenDescr & ", gm.numVal1 as Sequence, "

            Case "095"      'FAQ 
                strQry &= " gm.MainDescr As FAQs, ISNULL(g1.MainDescr,'') as FAQ_Group, gm.numVal1 as Sequence, " & _
                " gm.chrVal1 as Answer, "
                strJoin &= " Left Join GenMst g1 on g1.pGenRowID = gm.chrVal3 "

            Case "135"      'Quota Category
                strQry &= " gm.MainDescr As " & strGenDescr & ", gm.Abbrv As Category, "

            Case "160"      'Shipment Terms
                strQry &= " gm.MainDescr As " & strGenDescr & ", gm.numVal1 As Days, "

            Case "170"      'Payment Term
                strQry &= " gm.MainDescr As " & strGenDescr & ", gm.Abbrv as Short_Name, gm.numVal1 As Days, "

            Case "175"      'Ship Mode
                strQry &= " gm.MainDescr As " & strGenDescr & ", gm.Abbrv as Short_Name, " & _
                " CASE When gm.numVal1 = 1 Then 'By Sea' Else 'By Air' End as Mode,  "

            Case "180"      'Currency
                strQry &= " gm.MainDescr As " & strGenDescr & ", gm.Abbrv as Symbol, "

            Case "185"      'Country
                strQry &= " gm.MainDescr As " & strGenDescr & ", gm.Abbrv as Short_Name, gm.SubDescr As Country_Code , "

            Case "245"      'File Cabinet
                strQry &= " gm.MainDescr As Name, gm.ImageName as File_Name, gm.ImageExtn as Extension, "

            Case "265"      'Downloads
                strQry &= " gm.MainDescr As Name, ISNULL(g1.MainDescr,'') as Group_Name, " & _
                " CASE When gm.numVal2 = 3 then 'Public' When gm.numVal2 = 0 Then 'Employees' Else '' End as Sharing, " & _
                " gm.ImageName as File_Name, gm.ImageExtn as Extension, "
                strJoin &= " Left Join GenMst g1 on g1.pGenRowID = gm.chrVal3  "

            Case "320"      'Sample Size Code
                strQry &= " gm.MainDescr As Name, gm.numVal1 As Sample_Size, "

            Case "325"      'Sample Size Code
                strQry &= " gm.MainDescr As Name, gm.numVal1 As CBM, gm.numVal2 As Weight,"

            Case "025", "130"     ' Size Group, Composition
                strQry &= " gm.MainDescr As " & strGenDescr & " , "
            Case "030", "040", "140", "305", "310" '  030 - Templates; 040 - Group Company; 140 - Material Category; 305 - Associate Category; 310 - User Define Parameters
                If strGenID = "030" Then  'Templates
                    strQry &= " SubDescr As Name, ImageName as Templates, "
                ElseIf strGenID = "140" Then  'Material Category 
                    strQry &= " SubDescr As Category_Name, Abbrv as Short_Name, "
                Else
                    strQry &= " SubDescr As Name, "
                End If


            Case Else
                strQry &= " gm.MainDescr As " & strGenDescr & ", gm.Abbrv As Short_Name, "
        End Select

        strQry &= " ISNULL(um.UserName,'') As Modified_by, " & _
            " gm.recAddDt As Created_on, gm.recDt As Modified_on " & _
            " From GenMst gm " & strJoin & " " & _
            " Left Join UserMaster um on um.pUserID = gm.recUser " & _
            " Where gm.GenID = '" & strGenID & "' "
        If strMainID <> "" Then
            strQry &= " And gm.MainID = '" & strMainID & "' "
        End If
        strQry &= " Order by gm.MainDescr "
        ' =====================================================================================================
        ds = CommonFxn.GetData(strQry)
        Return ds.Tables(0)
    End Function
#End Region

#Region " 301069000 - Generate - EDI Listing "
    Public Function EDIListing301069000(ByVal strEDIType As String, ByVal strProfileID As String, Optional ByVal strOptionID As String = "301069000") As DataTable
        Dim strSql, strValue As String

        strReportName = "EDI (Electronic Data Interchange) Listing"

        ' == Base Query ================================================================================
        strSql = " Select d0.pRowID As _h_EDIpRowID, d0.IsMapped As _h_IsMapped, " & _
            " ISNULL(fl.EDIProfileID,'') As _h_EDIProfileID, " & _
            " fl.pRowID as _h_FileLogID, ISNULL(fl.EDIFileName,'') As EDI_File_Name, " & _
            " " & _
            " ISNULL(d0.BuyerPOID, '') As Linked_Buyer_PO, ISNULL(d0.NewPOID, '') As Saved_to_PO, " & _
            " ISNULL(d0.BuyerPONo,'') As Buyer_PO_No, d0.BuyerPODt As Buyer_PO_Date, " & _
            " " & _
            " Status = (Case When d0.recProcessDt is not null Then 'Processed' " & _
            "                When d0.recSkipDt is not null Then 'Skipped' " & _
            "                When IsMapped = 1 Then 'Mapped' " & _
            "                Else 'Pending' End), " & _
            " Last_Action_Taken = (Case When d0.recProcessDt is not null Then d0.recProcessDt " & _
            "                When d0.recSkipDt is not null Then d0.recSkipDt " & _
            "                Else d0.recDt End), " & _
            " " & _
            " ISNULL(Cust.DisplayName,'') as Customer_, " & _
            " Department_ = (Case When gdDept.MainDescr is null Then ISNULL(d0.DeptName,'') Else gdDept.MainDescr End),  " & _
            " Vendor_ = (Case When Vend.DisplayName is null Then ISNULL(d0.VendorName,'') Else Vend.DisplayName End),  " & _
            " Vendor_Contact = (Case When Mer.DisplayName is null Then ISNULL(d0.VendorContactName,'') Else Mer.DisplayName End),  " & _
            " Buyer_ = (Case When AssoBuy.DisplayName is null Then ISNULL(d0.BuyerName,'') Else AssoBuy.DisplayName End),  " & _
            " Currency_ = (Case When GenC.MainDescr is null Then ISNULL(d0.CurrencyName,'') Else (Case lTrim(rTrim(GenC.Abbrv)) When '' Then GenC.MainDescr  Else GenC.Abbrv End) End), " & _
            " PO_Level = (Case When gdPOLevel.MainDescr is null Then ISNULL(d0.POLevelName,'') Else (Case lTrim(rTrim(gdPOLevel.Abbrv)) When '' Then gdPOLevel.MainDescr  Else gdPOLevel.Abbrv End) End), " & _
            " Shipment_Terms = (Case When GenS.MainDescr is null Then ISNULL(d0.ShipmentTermsName,'') Else (Case lTrim(rTrim(GenS.Abbrv)) When '' Then GenS.MainDescr  Else GenS.Abbrv End) End), " & _
            " Payment_Terms = (Case When GenPay.MainDescr is null Then ISNULL(d0.PayTermName,'') Else (Case lTrim(rTrim(GenPay.Abbrv)) When '' Then GenPay.MainDescr  Else GenPay.Abbrv End) End), " & _
            " Price_Terms = (Case When GenP.MainDescr is null Then ISNULL(d0.PriceTermName,'') Else (Case lTrim(rTrim(GenP.Abbrv)) When '' Then GenP.MainDescr  Else GenP.Abbrv End) End), " & _
            " Season_ = (Case When GenSea.MainDescr is null Then ISNULL(d0.SeasonName,'') Else (Case lTrim(rTrim(GenSea.Abbrv)) When '' Then GenSea.MainDescr  Else GenSea.Abbrv End) End), " & _
            " Team_ = (Case When umMR.UserName is null Then ISNULL(d0.TeamName,'') Else Team.TeamDescr End),  " & _
            " M_R = (Case When umMR.UserName is null Then ISNULL(d0.MRName,'') Else umMR.UserName End),  " & _
            " Q_R = (Case When umQR.UserName is null Then ISNULL(d0.QRName,'') Else umQR.UserName End),  " & _
            " L_R = (Case When umLR.UserName is null Then ISNULL(d0.LRName,'') Else umLR.UserName End),  " & _
            " Q_P_A = (Case When umQPA.UserName is null Then ISNULL(d0.QPAName,'') Else umQPA.UserName End),  " & _
            " " & _
            " (Select Count(*) From EDIImportFileData0 pd0 " & _
            "       Inner Join EDIUploadFileLog pfl on pfl.pRowID = d0.EDIFileID " & _
            "       Where pfl.EDIProfileID = fl.EDIProfileID And pd0.BuyerPONo = d0.BuyerPONo  " & _
            "               And pd0.EDIFileID < d0.EDIFileID) As Earlier_Imported_PO_Count, " & _
            " " & _
            " fl.ImportDt As Date_of_Import, d0.recDt As Modified_Date, ISNULL(um.UserName,'') As Modified_by, " & _
            " d0.recProcessDt As Processed_Date, d0.recSkipDt As Skipped_Date " & _
            " " & _
            " From EDIImportFileData0 d0 " & _
            " Inner Join EDIUploadFileLog fl on fl.pRowID = d0.EDIFileID " & _
            " Inner Join EDIProfileHdr pl on pl.pRowID = fl.EDIProfileID " & _
            " Inner Join AssoHeader Cust On Cust.pRowID = d0.CustomerID " & _
            " Inner Join sysData22 sys On sys.GenID = '61' And sys.MainID = pl.EDIType " & _
            " " & _
            " Left Join AssoHeader Vend On Vend.pRowID = d0.VendorID " & _
            " Left Join AssoContact AssoBuy On AssoBuy.pRowID = d0.BuyerID " & _
            " Left Join AssoContact Mer On Mer.pRowID = d0.VendorContactID " & _
            " Left Join AssoDepartment AssoDept on AssoDept.AssoID = Cust.pRowID and AssoDept.pRowID = d0.DeptID " & _
            " Left Join GenMst gdDept On gdDept.pGenRowID = AssoDept.DeptID " & _
            " Left Join TeamHdr Team On Team.pRowID = d0.TeamID " & _
            " Left Join SubTeamHeader umMR on umMR.pRowID = d0.MRID " & _
            " Left Join SubTeamHeader umQR on umQR.pRowID = d0.QRID " & _
            " Left Join SubTeamHeader umLR on umLR.pRowID = d0.LRID " & _
            " Left Join SubTeamHeader umQPA on umQPA.pRowID = d0.QPAID " & _
            " " & _
            " Left Join GenMst GenC On GenC.pGenRowID = d0.CurrencyID " & _
            " Left Join GenMst GenP On GenP.pGenRowID = d0.PriceTermID " & _
            " Left Join GenMst GenPay On GenPay.pGenRowID = d0.PayTermID " & _
            " Left Join GenMst GenS On GenS.pGenRowID = d0.ShipmentTermsID " & _
            " Left Join GenMst gdPOLevel On gdPOLevel.GenID='350' And gdPOLevel.pGenRowID =  d0.POLevelID " & _
            " Left Join GenMst GenSea On GenSea.pGenRowID = d0.SeasonID " & _
            " Left Join UserMaster um On um.pUserID = d0.recUser " & _
            " " & _
            " Where pl.EDIType = '" & strEDIType & "' And fl.EDIProfileID = '" & strProfileID & "' "
        ' ---------------------------------------------------------------------------
        If ContactType > 0 Then strSql &= "And 1=2"

        ' -- Team wise Rights -------------------------------------------------------
        If Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "002") Then
            ' Check for Team based on Mapped Customer
            strSql &= " And ( d0.CustomerID is null Or d0.CustomerID in " & _
                "                   ( Select ta.AssoID From TeamAssociate ta" & _
                "                       Inner join SubTeamDtl sd on sd.SubTeamHdrID = ta.SubTeamID " & _
                "                       Where ta.AssoID = d0.CustomerID And sd.UserID = '" & UserID & "' " & _
                "                   ) " & _
                "           ) "

            ' Check for Team based on Mapped Department
            strSql &= " And ( d0.DeptID is null Or d0.DeptID in " & _
                "                  ( Select ta.DeptID From TeamAssociate ta" & _
                "                       Inner join SubTeamDtl sd on sd.SubTeamHdrID = ta.SubTeamID " & _
                "                       Where ta.AssoID = d0.CustomerID And ta.DeptID = d0.DeptID " & _
                "                               And sd.UserID = '" & UserID & "' " & _
                "                   ) " & _
                "           ) "

            ' Check for Team based on Mapped MR
            strSql &= " And ( d0.MRID is null Or d0.MRID in " & _
                "                  ( Select sd.SubTeamHdrID From SubTeamDtl sd " & _
                "                       Where sd.SubTeamHdrID = d0.MRID And sd.UserID = '" & UserID & "' " & _
                "                   ) " & _
                "           ) "
        End If
        ' ---------------------------------------------------------------------------

        ' -- Free Search ------------------------------------------------------------
        If Trim(arrParamString(46)) <> "" And Val(arrParamString(30)) = 0 Then
            strValue = Trim(arrParamString(46))
            strSql &= " And (d0.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(d0.FileNumber,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(Cust.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(d0.DeptName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(d0.VendorName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(d0.BuyerName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(d0.CurrencyName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(d0.ShipmentTermsName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(d0.PayTermName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(d0.POLevelName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(d0.StatusName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                "   ) "
        End If
        ' ---------------------------------------------------------------------------

        ' == Advance Search ============================================================================
        ' -- Period ----------------------------------------------
        Select Case Val(arrParamString(24))
            Case 2, 98, 99           ' 2 - Buyer PO Date; 11 - Date of Import; 12 - Date of Process; 15 - Skip Date; 98 - Date of Modified
                strValue = IIf(Val(arrParamString(24)) = 98, "recDt", IIf(Val(arrParamString(24)) = 15, "recSkipDt", IIf(Val(arrParamString(24)) = 12, "recProcessDt", IIf(Val(arrParamString(24)) = 11, "recAddDt", "BuyerPODt"))))
                strSql &= " And D0." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, d0." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Period ----------------------------------------

        ' -- EDI Status ----------------------------------------
        Select Case Val(arrParamString(26))
            Case 0                  ' 1 - Pending 
                strSql &= " And d0.recSkipDt is null And d0.recProcessDt is null "

            Case 2                  ' 2 - Not Mapped
                strSql &= " And d0.recSkipDt is null And d0.recProcessDt is null And IsMapped = 0"

            Case 3                  ' 3 - Mapped but Not Processed
                strSql &= " And d0.recSkipDt is null And d0.recProcessDt is null And IsMapped = 1"

            Case 4                  ' 4 - Processed
                strSql &= " And d0.recProcessDt is not null "

            Case 15                  ' 4 - Skipped
                strSql &= " And d0.recSkipDt is not null "
            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- EDI Status ----------------------------------------

        '' -- PO Status ----------------------------------------
        Select Case Val(arrParamString(27))
            Case 1                  ' 1- New Po's
                strSql &= " And d0.BuyerPOID is null "

            Case 2        ' 2 - Existing Po's
                strSql &= " And d0.BuyerPOID is not null "

            Case 50                     ' 65 - Item Cancelled
                strSql &= " And d0.pRowID " & _
                    "   in (Select d1.EDIData0ID From EDIImportFileData1 d1 " & _
                    "           Where d1.EDIData0ID = d0.pRowID " & _
                    "               And d1.Status = '50' ) "

            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - PO Status ----------------------------------

        ' -- Search ----------------------------------------------
        If Trim(arrParamString(46)) <> "" Then
            strValue = Trim(arrParamString(46))
            Select Case Val(arrParamString(30))
                Case 11             ' 11 - PO
                    strSql &= " And (d0.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "   Or ISNULL(d0.FileNumber,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "   ) "
                Case 12             ' 12 - Customer
                    strSql &= " And (ISNULL(Cust.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(d0.DeptName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "   ) "
                Case 13             ' 13 - Vendor
                    strSql &= " And (ISNULL(d0.VendorName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "   ) "
                Case Else           ' ALL
                    ' DO Nothing
            End Select
        End If
        ' -- End - Search ----------------------------------------

        ' -- Selection Criteria ----------------------------------
        ' Customer; Buyer; Department 
        strSql &= FrontObject.GetMultiSelectionHelp("d0.CustomerID  ", Trim(arrParamString(81)))
        strSql &= FrontObject.GetMultiSelectionHelp("d0.BuyerID  ", Trim(arrParamString(82)))
        strSql &= FrontObject.GetMultiSelectionHelp("d0.DeptID  ", Trim(arrParamString(83)))

        ' Vendor; Vendor Contact 
        strSql &= FrontObject.GetMultiSelectionHelp("d0.VendorID  ", Trim(arrParamString(84)))
        strSql &= FrontObject.GetMultiSelectionHelp("d0.VendorContactID  ", Trim(arrParamString(85)))

        ' Team; MR; QR; LR; QPA
        strSql &= FrontObject.GetMultiSelectionHelp("d0.TeamID  ", Trim(arrParamString(86)))
        strSql &= FrontObject.GetMultiSelectionHelp("d0.MRID  ", Trim(arrParamString(87)))
        strSql &= FrontObject.GetMultiSelectionHelp("d0.QRID  ", Trim(arrParamString(88)))
        strSql &= FrontObject.GetMultiSelectionHelp("d0.LRID  ", Trim(arrParamString(89)))
        strSql &= FrontObject.GetMultiSelectionHelp("d0.QPAID  ", Trim(arrParamString(90)))

        ' Season; Currency; Price Term; Payment Term; Shipment Term
        strSql &= FrontObject.GetMultiSelectionHelp("d0.SeasonID  ", Trim(arrParamString(91)))
        strSql &= FrontObject.GetMultiSelectionHelp("d0.CurrencyID  ", Trim(arrParamString(92)))
        strSql &= FrontObject.GetMultiSelectionHelp("d0.PriceTermID  ", Trim(arrParamString(93)))
        strSql &= FrontObject.GetMultiSelectionHelp("d0.PayTermID  ", Trim(arrParamString(94)))
        strSql &= FrontObject.GetMultiSelectionHelp("d0.ShipmentTermsID  ", Trim(arrParamString(95)))

        strSql &= " Order By _h_FileLogID Desc, _h_EDIpRowID "
        ' --------------------------------------------------------

        ds = CommonFxn.GetData(strSql)
        EDIListing301069000 = ds.Tables(0)
    End Function
#End Region

#Region " 071 - Report Configuration Listing "
    Public Function ReportConfigurationListing()
        Dim strSql, strValue, strTempOnDemand, strTempOnEmail As String
        Dim drDemand(), drEmail() As DataRow
        Dim i, intDemandLoop, intEmailLoop As Integer
        strSql = ""

        strReportName = "Report Configuration Listing"

        strQry = "SELECT USR.RepID as _h_RepID, USR.pRowID as _h_pRowID, USR.RepName , " & _
            " USR.ReportString as _h_ReportString, ISNULL(gm.MainDescr,'') As ReportGroupName, " & _
            " IsNull(USR.ReportText,'') As _h_ReportText, " & _
            " IsNulL(USR.MoreCriteria,'') As _h_MoreCriteria , USR.RecEnable as _h_RecEnable,  " & _
            " '' as onDemand,'' as onEmail,USR.NextDue as _h_NextDueDate, " & _
            " ReportFooter As ReportFooter   " & _
            " From UserReports USR " & _
            " LEFT JOIN GenMst gm on gm.pGenRowID = USR.ReportGroupID " & _
            " Where 1=1 "
        If ContactType > 0 Then strQry &= "And 1=2"

        ' -- Quick Search ------------------------------------------
        If Trim(arrParamString(47)) <> "" Then
            strValue = Trim(arrParamString(47))
            strQry &= " And (USR.RepName Like '%" & Replace(strValue, "'", "''") & "%' " & _
                " Or USR.ReportFooter Like '%" & Replace(strValue, "'", "''") & "%' " & _
                " Or gm.MainDescr Like '%" & Replace(strValue, "'", "''") & "%' " & _
                " Or USR.pRowID in  " & _
                "           (Select URepID From UserReportonDemand URD " & _
                "           Left Join Usermaster UMSt On UMSt.pUserID = URD.UserID " & _
                "           Where  IsNull(UMSt.UserName,'') " & _
                "           Like '%" & Replace(strValue, "'", "''") & "%') " & _
                " Or USR.pRowID in " & _
                "           (Select URepID From UserReportonEmail URE " & _
                "           Left Join EmailAddressBook EmlVew On EmlVew.EmailType= URE.UserType  " & _
                "           And EmlVew.EmailTypeID = URE.UserEmailRef " & _
                "           Where  IsNulL(EmlVew.EmailAddress, Isnull(URE.UserEmail,'')) " & _
                "           Like '%" & Replace(strValue, "'", "''") & "%') )"

        End If
        ' ----------------------------------------------------------

        ' == Advance Search ============================================================================
        ' -- Period ------------------------------------------------
        Select Case Val(arrParamString(24))
            Case 1          ' 1 - Date Of Creation or Modification;
                strQry &= " And USR.RecDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, USR.RecDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
            Case 2          ' 2 - Next Due Date
                strQry &= " And USR.NextDue >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, USR.NextDue) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Period ------------------------------------------

        ' -- Type --------------------------------------------------
        Select Case Val(arrParamString(25))
            Case 1        ' Login User
                strQry &= " And (USR.pRowID in(Select URepID from vwUserReportOnDemand " & _
                          "                      where UserID ='" & CommonFxn.User.ID & "')" & _
                          "       Or  USR.pRowID in (Select uRepID from UserReportonEmail " & _
                          "                     where UserEmailRef='" & CommonFxn.User.ID & "'))"
            Case Else        'All
        End Select
        '-----------------------------------------------------------'

        ' -- Status ------------------------------------------------
        Select Case Val(arrParamString(26))
            Case 1        ' Enable
                strQry &= " And USR.recEnable = 1 "
            Case 2        ' Disable
                strQry &= " And  USR.RecEnable = 0 "
            Case Else        'All
        End Select
        '-----------------------------------------------------------

        ' -- On Demand ---------------------------------------------
        If Trim(arrParamString(45)) <> "" Then
            strValue = ""
            If Val(arrParamString(29)) < 9 Then strValue = " AND vw.ContactType = " & Val(arrParamString(29)) & " " ' 0 - Employee; 1 - Customer; 2 - Vendor
            strQry &= " AND USR.pRowID IN (SELECT vw.URepID " & _
                "                   FROM vwUserReportOnDemand vw " & _
                "                   WHERE vw.URepID = USR.pRowID  " & _
                "                   AND vw.UserName LIKE ('%" & Replace(Trim(arrParamString(45)), "'", "''") & "%') " & _
                "                   " & strValue & " " & _
                "                   ) "
        End If
        '-----------------------------------------------------------

        ' -- On Email  ---------------------------------------------
        If Trim(arrParamString(46)) <> "" Then
            ' Daily~1|Monthly~2|Weekly~3
            If Val(arrParamString(30)) > 0 Then strQry &= " AND USR.ScheduleType = " & Val(arrParamString(30)) & " "

            strQry &= " AND USR.pRowID IN " & _
                "        ( " & _
                "            SELECT URE.URepID From UserReportonEmail URE " & _
                "            LEFT JOIN EmailAddressBook EmlVew On EmlVew.EmailType= URE.UserType AND EmlVew.EmailTypeID = URE.UserEmailRef " & _
                "            WHERE USR.pRowID = URE.URepID  " & _
                "                 AND ISNULL(EmlVew.EmailAddress, ISNULL(URE.UserEmail,'')) LIKE ('%" & Replace(Trim(arrParamString(46)), "'", "''") & "%') " & _
                "        ) "
        End If
        '-----------------------------------------------------------

        ' ------------------ Selection Criteria -----------------
        strQry &= FrontObject.GetMultiSelectionHelp("USR.RepID", Trim(arrParamString(86)))
        strQry &= FrontObject.GetMultiSelectionHelp("USR.ReportGroupID", Trim(arrParamString(87)))
        '--------------------------------------------------------
        strQry &= " ORDER BY ISNULL(gm.numVal1,0), ISNULL(gm.MainDescr,''), USR.RepName "

        strQry &= "         " & Chr(253) & "            " & _
             " Select URD.pRowID, IsNull(URD.URepID,'') As URepID, IsNull(UMSt.UserName,'') As UserName,  " & _
             " IsNull(URD.UserID,'') As UserID, IsNull(URD.ShownType,'') As ShownType,  URD.recDirty,  " & _
             " URD.recEnable, URD.recUser, URD.recDt, 0 As RemoveFlag " & _
             " From UserReportonDemand URD " & _
             " Left Join Usermaster UMSt On UMSt.pUserID = URD.UserID "

        strQry &= "         " & Chr(253) & "            " & _
              " Select URE.pRowID, IsNull(URE.URepID,'') As URepID,  IsNull(URE.UserType,'') As UserType,  " & _
              " IsNulL(EmlVew.EmailAddress, URE.UserEmail) As UserEmail, " & _
              " IsNull(URE.UserEmailRef, '') As UserEmailRef,IsNull(EmlVew.DisplayName,'') As DisplayName," & _
              " URE.recDirty, URE.recEnable, URE.recUser, URE.recDt, 0 As RemoveFlag   " & _
              " From UserReportonEmail URE   " & _
              " Left Join EmailAddressBook EmlVew On EmlVew.EmailType= URE.UserType   " & _
              "     And EmlVew.EmailTypeID = URE.UserEmailRef "

        ds = CommonFxn.GetData(strQry)

        '--------------------------To Build on Demand and on Email String------------------------'

        If ds.Tables(0).Rows.Count > 0 Then
            For i = 0 To ds.Tables(0).Rows.Count - 1
                strTempOnDemand = ""
                strTempOnEmail = ""
                '------------------------To Build OnDemand String----------------------------------'
                drDemand = ds.Tables(1).Select("URepID='" & Trim(ds.Tables(0).Rows(i).Item("_h_pRowID") & "") & "'") 'To get Records For particular Hdr ID
                If drDemand.Length > 0 Then
                    For intDemandLoop = 0 To drDemand.Length - 1
                        If Trim(drDemand(intDemandLoop).Item("UserName")) <> "" Then
                            If InStr(strTempOnDemand, Trim(drDemand(intDemandLoop).Item("UserName"))) < 1 Then
                                strTempOnDemand &= IIf(Trim(strTempOnDemand) = "", "", ", ") & Trim(drDemand(intDemandLoop).Item("UserName"))
                            End If
                        End If
                    Next
                    ds.Tables(0).Rows(i).Item("onDemand") = Trim(strTempOnDemand)
                End If
                '---------------------------------------------------------------------------------

                '---------------------------------To Build On Email String--------------------------
                drEmail = ds.Tables(2).Select("URepID='" & Trim(ds.Tables(0).Rows(i).Item("_h_pRowID") & "") & "'") 'To get Records For particular Hdr ID
                If drEmail.Length > 0 Then
                    For intEmailLoop = 0 To drEmail.Length - 1
                        If Trim(drEmail(intEmailLoop).Item("UserEmail")) <> "" Then
                            If InStr(strTempOnEmail, Trim(drEmail(intEmailLoop).Item("UserEmail"))) < 1 Then
                                strTempOnEmail &= IIf(Trim(strTempOnEmail) = "", "", ", ") & Trim(drEmail(intEmailLoop).Item("UserEmail"))
                            End If
                        End If
                    Next
                    ds.Tables(0).Rows(i).Item("onEmail") = Trim(strTempOnEmail)
                End If
                '-----------------------------------------------------------------------------------
            Next
        End If
        ReportConfigurationListing = ds.Tables(0)
    End Function
#End Region

#Region " Generate - DATA AUDIT REPORT"
    Public Function DataAuditReport() As DataSet
        Dim strQuery, d1, d2, d3, d4, str As String
        'Dim ds1, ds2 As DataSet
        Dim i As Integer
        Dim dtDate2, dtDate3, dtd1, dtd2 As Date
        strQuery = " Select UserId, Username, Count(UserId) As NoOfEntries From DataAudit " & _
                   " Inner Join UserMaster on pUserid=Userid " & _
                   " Where DoneTime >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " And DateAdd( d, -1, DoneTime) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
        If arrParamString(28) <> "" Then strQuery &= " And pUserid " & IIf(InStr(Trim(LCase(arrParamString(28))), "null") > 0, " is null ", "in('" & Trim(arrParamString(28)) & "')")
        strQuery &= " Group by UserId,UserName " & _
                    " Order by UserName "
        strQuery &= "            " & Chr(253) & "            " & _
                    " Select tbl.UserID, Convert(datetime,Convert(varchar(11),tbl.DoneTime)) As DoneTime, " & _
                    " SUM(tbl.NoOfEntries) As NoOfEntries " & _
                    " From (Select Count(UserId) As NoOfEntries,UserId,DoneTime From DataAudit " & _
                    " Group by UserId,DoneTime ) " & _
                    " tbl " & _
                    " Where tbl.DoneTime >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " And DateAdd( d, -1, tbl.DoneTime) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
        If arrParamString(28) <> "" Then strQuery &= " And Userid " & IIf(InStr(Trim(LCase(arrParamString(28))), "null") > 0, " is null ", "in('" & Trim(arrParamString(28)) & "')")
        strQuery &= " Group By tbl.UserID, Convert(datetime,Convert(varchar(11),tbl.DoneTime)) " & _
                    " Order By tbl.UserID, DoneTime "

        ds = CommonFxn.GetData(strQuery)

        dtDate2 = CommonFxn.DateCheck.GetStringToDate(arrParamString(2), intDtFormat)
        dtDate3 = CommonFxn.DateCheck.GetStringToDate(arrParamString(3), intDtFormat)
        dtd1 = dtDate2
        dtd2 = dtDate3
        d4 = Format(dtDate2, "MMM yyyy")
        CommonFxn.ExecuteQuery("DELETE FROM SysRepConfigPO where repid='ADMDA1' and FieldWidth='10'")
        CommonFxn.ExecuteQuery("DELETE FROM UserRepConfigPO where repid='ADMDA1' and Seqno >=3")
        i = 3
        Do While dtd1.Month <= dtd2.Month
            d4 = Format(dtd1, "MMM yyyy")
            CommonFxn.ExecuteQuery(" INSERT INTO SysRepConfigPO(RepID, Columnno, ColumnName, FieldName, FieldType, FieldPrecision, FieldFormula, FieldWidth, FieldWrap) VALUES ('ADMDA1','00" & i & "','" & d4 & "','" & d4 & "','C',0,0,10,1)")
            CommonFxn.ExecuteQuery(" INSERT INTO UserRepConfigPO (UserID, RepID, ColumnNo, SeqNo, OrderBySeq) VALUES ('" & UserID & "','ADMDA1','00" & i & "' ," & i & " ,0 )")
            dtd1 = dtd1.AddMonths(1)
            i += 1
        Loop
        Return (ds)
    End Function
#End Region

End Class
