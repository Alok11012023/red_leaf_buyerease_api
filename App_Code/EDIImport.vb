Imports Microsoft.VisualBasic

Public Class EDIImport

#Region " Variables & Properties "
    Private CommonFxn As CommonLayer.Common
    Private FrontObject As BuyerEaseBH.FrontCommon
    Private ds As DataSet
    Private strEDIType, strProfileID, strQry, strEDIFile0, strEDIFile1 As String
    Private DateFormat As Int16
    Private POFxn As POClass

    'Public Enum MappingStatus
    '    NotMapped = 0
    '    AlreadyMapped = 1
    '    MappedNow = 12
    'End Enum
#End Region

#Region " Class level Funtions "
    Public Sub New(ByVal objCommon As CommonLayer.Common)
        CommonFxn = objCommon
        FrontObject = New BuyerEaseBH.FrontCommon(CommonFxn)
        DateFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
        POFxn = New POClass(CommonFxn)
    End Sub
#End Region

#Region " Map EDI File "
    'Public Function MapEDIFile(ByVal strMapRowID As String) As String
    '    If Trim(strMapRowID) = "" Then Return 0
    '    Dim strSQL As String
    '    Dim intLoop, intError As Integer
    '    Dim ds0 As DataSet

    '    ' ----- Load File Data -----------------------------------------------
    '    strSQL = " Select pl.EDIType, d0.pRowID As EDIpRowID " & _
    '        " From EDIImportFileData0 d0 " & _
    '        " Inner Join EDIUploadFileLog fl on fl.pRowID = d0.EDIFileID " & _
    '        " Inner Join EDIProfileHdr pl on pl.pRowID = fl.EDIProfileID " & _
    '        " Where fl.pRowID = '" & strMapRowID & "' And d0.recProcessDt is null And d0.recSkipDt is null "
    '    ds0 = CommonFxn.GetData(strSQL)
    '    ' --------------------------------------------------------------------

    '    ' -- Map File Data ---------------------------------------------------
    '    intError = 0
    '    For intLoop = 0 To ds0.Tables(0).Rows.Count - 1
    '        If Not MapEDIData(ds0.Tables(0).Rows(intLoop).Item("EDIType"), ds0.Tables(0).Rows(intLoop).Item("EDIpRowID")) Then
    '            intError += 1
    '        End If
    '    Next
    '    ' --------------------------------------------------------------------

    '    ' -- Build Message ---------------------------------------------------
    '    strSQL = ""
    '    If intError > 0 Then strSQL &= Format(ds0.Tables(0).Rows.Count - intError, "##,##0") & " of "
    '    strSQL &= Format(ds0.Tables(0).Rows.Count, "##,##0") & " records mapped successfully."
    '    ' --------------------------------------------------------------------

    '    Return strSQL
    'End Function
#End Region

#Region " Map EDI Record "
    Public Function MapEDIData(ByVal strEDIType As String, ByVal strData0RowID As String, ByVal strProfileID As String) As Boolean
        Dim blnSuccess As Boolean

        blnSuccess = False
        Select Case strEDIType
            Case "PO"
                strEDIFile0 = "EDIImportFileData0" : strEDIFile1 = "EDIImportFileData1"
                blnSuccess = MapPOHdr(strData0RowID)

            Case "SR"
                strEDIFile0 = "EDIImportFileDataSR0" : strEDIFile1 = "EDIImportFileDataSR1"
                blnSuccess = MapSRHdr(strData0RowID) ' IIf(Trim(strProfileID) = "DEL0000015", MapSRHdr_Spiral(strData0RowID), MapSRHdr(strData0RowID))

            Case "VS"
                strEDIFile0 = "EDI_DSR0" : strEDIFile1 = "EDI_DSR1"
                blnSuccess = MapDSRHdr(strData0RowID)
            Case Else
        End Select
        Return blnSuccess
    End Function
#End Region

#Region " Sample Request - Mapping Functions "
    Public Function MapSRHdr(ByVal strData0RowID As String) As Boolean
        Dim dtData0, dtData1 As DataTable
        Dim IsCompositionMaster As Boolean

        IsCompositionMaster = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~51")) < 1
        ' ================== Load SR Data ===================================================
        ' -- Load SR Header Details ------------------------------------------
        strQry = " Select ph.EDIType, fl.EDIProfileID, d0.EDIFileID, d0.pRowID, d0.IsMapped, d0.MapOkayUpto, " & _
            " d0.SampleRequestID, d0.Product, ISNULL(d0.ProductID,'') As ProductID, d0.Description, ISNULL(d0.ProductionRoute,'') As ProductionRoute, " & _
            " d0.CustomerID, d0.ClientName, d0.VendorID, d0.VendorName, " & _
            " d0.ClientItemCode, d0.VendorItemCode, d0.SRItemID, d0.Colours, d0.HasColors, " & _
            " d0.MOQUnitsID, d0.MOQUnits, " & _
            " d0.HasDepartment, d0.DeptID, d0.DeptName, d0.BuyerID, " & _
            " d0.CurrencyID, d0.CurrencyName, d0.SeasonID, d0.Program, d0.FOBPtID, d0.FOBPoint, " & _
            " d0.BaseMaterialID, d0.MaterialComposition, d0.CompositionID, d0.Composition, " & _
            " d0.MRID, d0.MRName, d0.TeamID, d0.TeamName, d0.QRID, d0.QRName,  d0.LRID, d0.LRName, d0.QPAID, d0.QPAName, " & _
            " d0.ProductPicture, d0.ProductPictureAction, d0.ProductPictureID, " & _
            " d0.ProductPicture2, d0.ProductPicture2Action, d0.ProductPicture2ID, " & _
            " d0.ProductPicture3, d0.ProductPicture3Action, d0.ProductPicture3ID, " & _
            " d0.Comments, d0.CommentAction, d0.SRCriticalRowID, " & _
            " ColorCount = (Select Count(*) From EDIImportFileDataSR1 d1 Where d1.SR0RowID = d0.pRowID), " & _
            " d0.MappingString, d0.IsMapped0, d0.IsMapped1 " & _
            " From EDIImportFileDataSR0 d0 Inner Join EDIUploadFileLog fl on fl.pRowID = d0.EDIFileID " & _
            " Inner Join EDIProfileHdr ph on ph.pRowID = fl.EDIProfileID  Where d0.pRowID = '" & strData0RowID & "' " & _
            " And d0.recProcessDt is null And d0.recSkipDt is null   "
        ' --------------------------------------------------------------------
        ds = CommonFxn.GetData(strQry)
        If ds.Tables(0).Rows.Count < 1 Then Return False
        dtData0 = ds.Tables(0)
        strEDIType = dtData0.Rows(0).Item("EDIType")
        strProfileID = dtData0.Rows(0).Item("EDIProfileID")
        ' ===================================================================================

        ' ================== Map SR Header Fields ===========================================
        Dim intIsMapped, intIsMapped1, intMapOkayUpto As Int16
        Dim strUpdateQry, strMappingString, strCustID As String

        intIsMapped = 1 : strUpdateQry = "" : strMappingString = ""

        ' -------------------- Map Step 1 Values -------------------------------------------
        If Not MapFileUserToMR("01", dtData0.Rows(0), "MRID", strUpdateQry, 0) Then intIsMapped = 0
        If Not MapAssoHeader("01", dtData0.Rows(0), "CustomerID", "ClientName", strUpdateQry, 0) Then intIsMapped = 0
        If Not MapAssoHeader("02", dtData0.Rows(0), "VendorID", "VendorName", strUpdateQry, 0) Then intIsMapped = 0
        If Not DoesCustomerHasDept(dtData0.Rows(0), strUpdateQry) Then intIsMapped = 0

        strCustID = ""
        If Not IsDBNull((dtData0.Rows(0).Item("CustomerID"))) Then strCustID = Trim(dtData0.Rows(0).Item("CustomerID"))

        ' -------------------- Map Step 2 Values -------------------------------------------
        If Not MapSRItem(dtData0.Rows(0), "SRItemID", strUpdateQry) Then intIsMapped = 0
        If Not MapGenDef("050", dtData0.Rows(0), "MOQUnitsID", "MOQUnits", strUpdateQry, 0) Then intIsMapped = 0

        ' Verify If SR Exists
        VerifyIfSRExists(dtData0.Rows(0), strUpdateQry)

        ' Check if Color Applicable
        If Not DoesItemHasColors(dtData0.Rows(0), strUpdateQry) Then intIsMapped = 0

        ' Generate Color Records
        GenerateSRColorRows(dtData0.Rows(0), strUpdateQry)

        ' -------------------- Map Step 3 Values -------------------------------------------
        If Not MapGenDef("165", dtData0.Rows(0), "FOBPtID", "FOBpoint", strUpdateQry, 0) Then intIsMapped = 0
        If Not MapGenDef("180", dtData0.Rows(0), "CurrencyID", "CurrencyName", strUpdateQry, 0) Then intIsMapped = 0
        If Not MapGenDef("005", dtData0.Rows(0), "SeasonID", "Program", strUpdateQry, 0, "CustomerID = '" & strCustID & "'") Then intIsMapped = 0
        If IsCompositionMaster Then If Not MapGenDef("130", dtData0.Rows(0), "CompositionID", "Composition", strUpdateQry, 0) Then intIsMapped = 0
        If Not MapMaterialMaster(dtData0.Rows(0), "BaseMaterialID", "MaterialComposition", strUpdateQry, 0) Then intIsMapped = 0

        ' If SR exists in EDI, but pending - MARK that SR as skipped
        SkipPreviousSREDIData(dtData0.Rows(0))

        ' If SR Exists, Load SR Values
        LoadSRValues(dtData0.Rows(0), strUpdateQry)

        ' Load SR Values from ANY SR of the Customer, Vendor, & Department
        LoadSRValues(dtData0.Rows(0), strUpdateQry, True)

        ' Load Customer Defaults
        LoadCustomerValues(dtData0.Rows(0), strUpdateQry)

        ' -------------------- Map Step 6 Values -------------------------------------------
        If Not MapProductPicture(dtData0.Rows(0), "", strUpdateQry) Then intIsMapped = 0
        If Not MapProductPicture(dtData0.Rows(0), "2", strUpdateQry) Then intIsMapped = 0
        If Not MapProductPicture(dtData0.Rows(0), "3", strUpdateQry) Then intIsMapped = 0
        If Not MapSRComments(dtData0.Rows(0), strUpdateQry) Then intIsMapped = 0

        ' -------------- Build string for Fields not Mapped --------------------------------
        AddToMapString(dtData0.Rows(0), "CustomerID", "ClientName", "Customer", strMappingString)
        AddToMapString(dtData0.Rows(0), "VendorID", "VendorName", "Vendor", strMappingString)
        AddToMapString(dtData0.Rows(0), "DeptID", "DeptName", "Customer Department", strMappingString)

        AddToMapString(dtData0.Rows(0), "SRItemID", "pRowID", "Item No.", strMappingString)
        AddToMapString(dtData0.Rows(0), "BaseMaterialID", "MaterialComposition", "Primary Base Material", strMappingString)
        AddToMapString(dtData0.Rows(0), "MOQUnitsID", "MOQUnits", "Item Unit", strMappingString)
        If IsCompositionMaster Then AddToMapString(dtData0.Rows(0), "CompositionID", "Composition", "Composition", strMappingString)

        AddToMapString(dtData0.Rows(0), "CurrencyID", "CurrencyName", "Currency", strMappingString)
        AddToMapString(dtData0.Rows(0), "SeasonID", "Program", "Season", strMappingString)
        AddToMapString(dtData0.Rows(0), "FOBPtID", "FOBpoint", "Price Term", strMappingString)

        AddToMapString(dtData0.Rows(0), "TeamID", "pRowID", "Team", strMappingString)
        AddToMapString(dtData0.Rows(0), "MRID", "pRowID", "MR", strMappingString)
        'AddToMapString(dtData0.Rows(0), "LRID", "LRName", "LR", strMappingString)
        'AddToMapString(dtData0.Rows(0), "QRID", "QRName", "QR", strMappingString)
        'AddToMapString(dtData0.Rows(0), "QPAID", "QPAName", "QPA", strMappingString)

        ' intIsMapped = IIf(Trim(strMappingString) = "", 1, 0)
        ' ----------------------------------------------------------------------------------

        ' -------------------- Check Step upto Mapping is Okay -----------------------------
        intMapOkayUpto = GetSRMappedStep(dtData0.Rows(0))
        ' ----------------------------------------------------------------------------------

        ' -------------------- Update Header Values ----------------------------------------
        If Trim(strUpdateQry) <> "" _
                Or intIsMapped <> dtData0.Rows(0).Item("IsMapped0") _
                Or intMapOkayUpto <> dtData0.Rows(0).Item("MapOkayUpto") _
                Or Trim(strMappingString) <> Trim(dtData0.Rows(0).Item("MappingString")) Then
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then Return False
            strQry = " Update EDIImportFileDataSR0 set IsMapped0 = " & intIsMapped & ", "
            If IsDBNull(dtData0.Rows(0).Item("HasColors")) Then
                strQry &= " IsMapped1=0,IsMapped=0, "
            ElseIf dtData0.Rows(0).Item("HasColors") = 0 Then
                strQry &= " IsMapped1=1, IsMapped = " & IIf(intIsMapped = 1, 1, 0) & ", "
            End If
            strQry &= " MapOkayUpto = " & intMapOkayUpto & ", " & _
                " MappingString = '" & Replace(Trim(strMappingString), "'", "''") & "', " & _
                " recDt=getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                " " & IIf(Trim(strUpdateQry) <> "", ", " & strUpdateQry, "") & " " & _
                " Where pRowID = '" & Trim(dtData0.Rows(0).Item("pRowID")) & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                Return False
            End If
            CommonFxn.ExecuteQuery("Commit Tran")
        End If
        ' ----------------------------------------------------------------------------------
        If IsDBNull(dtData0.Rows(0).Item("HasColors")) Then Return True
        If dtData0.Rows(0).Item("HasColors") = 0 Then Return True
        ' ===================================================================================

        '' ================== Map SR Color Matrix ============================================
        ' -- Load SR Color Matrix --------------------------------------------
        strQry = " Select d1.pRowID, d1.SRColorDtlID, d1.ColorID, d1.ColorDescr, IsMapped, MappingString " & _
            " From EDIImportFileDataSR1 d1 " & _
            " Where d1.SR0RowID = '" & strData0RowID & "' "
        ds = CommonFxn.GetData(strQry)
        dtData1 = ds.Tables(0)
        ' --------------------------------------------------------------------
        Dim intLoop As Integer
        intIsMapped1 = 1 : strUpdateQry = ""
        For intLoop = 0 To dtData1.Rows.Count - 1
            If Not MapSRItemColorDtl(dtData0.Rows(0), dtData1.Rows(intLoop)) Then Return False
            If dtData1.Rows(intLoop).Item("IsMapped") = 0 Then intIsMapped1 = 0
        Next
        '' ===================================================================================

        ' -------------- Build string for Fields not Mapped --------------------------------
        If intIsMapped1 <> 1 Then strMappingString &= IIf(Trim(strMappingString) = "", "", ", ") & "Color Details"
        ' ----------------------------------------------------------------------------------

        ' -------------------- Update Mapping Status ---------------------------------------
        strQry = " Update EDIImportFileDataSR0 set " & _
            " IsMapped = " & IIf(intIsMapped = 1 And intIsMapped1 = 1, 1, 0) & ", " & _
            " IsMapped0 = " & intIsMapped & ", " & _
            " IsMapped1 = " & intIsMapped1 & " ," & _
            " MappingString = '" & Replace(Trim(strMappingString), "'", "''") & "', " & _
            " recDt=getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
            " Where pRowID = '" & Trim(dtData0.Rows(0).Item("pRowID")) & "' "
        CommonFxn.ExecuteQuery(strQry)
        ' ----------------------------------------------------------------------------------
        Return True
    End Function

    'Public Function MapSRHdr_Spiral(ByVal strData0RowID As String) As Boolean '' For Spiral
    '    Dim dtData0, dtData1 As DataTable
    '    Dim IsCompositionMaster As Boolean

    '    IsCompositionMaster = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~51")) < 1
    '    ' ================== Load SR Data ===================================================
    '    ' -- Load SR Header Details ------------------------------------------
    '    strQry = " Select ph.EDIType, fl.EDIProfileID, d0.EDIFileID, d0.pRowID, d0.IsMapped, d0.MapOkayUpto, d0.MappingString, d0.IsMapped0, d0.IsMapped1, " & _
    '        " " & _
    '        " d0.SampleRequestID,  " & _
    '        " d0.RequestDt, d0.CustomerID, d0.ClientName, d0.VendorID, d0.VendorName, d0.MRID, d0.MRName, " & _
    '        " d0.ProductPictureMultipleID, d0.ProductPictureMultiple, d0.ProductPictureMultipleAction, " & _
    '        " d0.ClientItemCode, d0.VendorItemCode, d0.SRItemID, d0.Colours, d0.HasColors, " & _
    '        " d0.HasDepartment, d0.DeptID, d0.DeptName, d0.ProductCategoryID, d0.ProductCategory, " & _
    '        " d0.ProductID, d0.Product, d0.Description, " & _
    '        " d0.CommentAction, ISNULL(d0.MasterComments,'') As Comments, d0.SRCriticalRowID, " & _
    '        " ColorCount = (Select Count(*) From EDIImportFileDataSR1 d1 Where d1.SR0RowID = d0.pRowID), " & _
    '        " d0.MasterPrice, d0.ReceivedDt, d0.VendorDt  " & _
    '        " " & _
    '        " From EDIImportFileDataSR0 d0 " & _
    '        " Inner Join EDIUploadFileLog fl on fl.pRowID = d0.EDIFileID " & _
    '        " Inner Join EDIProfileHdr ph on ph.pRowID = fl.EDIProfileID  Where d0.pRowID = '" & strData0RowID & "' " & _
    '        " And d0.recProcessDt is null And d0.recSkipDt is null   "

    '    ' --------------------------------------------------------------------
    '    ds = CommonFxn.GetData(strQry)
    '    If ds.Tables(0).Rows.Count < 1 Then Return False
    '    dtData0 = ds.Tables(0)
    '    strEDIType = dtData0.Rows(0).Item("EDIType")
    '    strProfileID = dtData0.Rows(0).Item("EDIProfileID")
    '    ' ===================================================================================

    '    ' ================== Map SR Header Fields ===========================================
    '    Dim intIsMapped, intIsMapped1, intMapOkayUpto As Int16
    '    Dim strUpdateQry, strMappingString, strCustID As String

    '    intIsMapped = 1 : strUpdateQry = "" : strMappingString = ""

    '    ' -------------------- Map Step 1 Values -------------------------------------------
    '    If Not MapAssoHeader("01", dtData0.Rows(0), "CustomerID", "ClientName", strUpdateQry, 0) Then intIsMapped = 0
    '    If Not MapAssoHeader("02", dtData0.Rows(0), "VendorID", "VendorName", strUpdateQry, 0) Then intIsMapped = 0
    '    If Not MapFileUserToMR("01", dtData0.Rows(0), "MRID", strUpdateQry, 0) Then intIsMapped = 0
    '    If Not DoesCustomerHasDept(dtData0.Rows(0), strUpdateQry) Then intIsMapped = 0

    '    strCustID = ""
    '    If Not IsDBNull((dtData0.Rows(0).Item("CustomerID"))) Then strCustID = Trim(dtData0.Rows(0).Item("CustomerID"))

    '    ' -------------------- Map Step 2 Values -------------------------------------------
    '    If Not MapSRItem(dtData0.Rows(0), "SRItemID", strUpdateQry) Then intIsMapped = 0
    '    If Not MapGenDef("015", dtData0.Rows(0), "ProductCategoryID", "ProductCategory", strUpdateQry, 0) Then intIsMapped = 0 '' Product Category
    '    If Not MapGenDef("035", dtData0.Rows(0), "ProductID", "Product", strUpdateQry, 0) Then intIsMapped = 0 '' Product

    '    ' Verify If SR Exists
    '    VerifyIfSRExists(dtData0.Rows(0), strUpdateQry)

    '    ' Check if Color Applicable
    '    If Not DoesItemHasColors(dtData0.Rows(0), strUpdateQry) Then intIsMapped = 0

    '    ' Generate Color Records
    '    GenerateSRColorRows(dtData0.Rows(0), strUpdateQry)

    '    ' -------------------- Map Step 3 Values -------------------------------------------
    '    ' If SR exists in EDI, but pending - MARK that SR as skipped
    '    SkipPreviousSREDIData(dtData0.Rows(0))

    '    ' If SR Exists, Load SR Values
    '    LoadSRValues(dtData0.Rows(0), strUpdateQry)

    '    ' Load SR Values from ANY SR of the Customer, Vendor, & Department
    '    LoadSRValues(dtData0.Rows(0), strUpdateQry, True)

    '    ' Load Customer Defaults
    '    LoadCustomerValues(dtData0.Rows(0), strUpdateQry)

    '    ' -------------------- Map Step 6 Values -------------------------------------------
    '    ' If Not MapProductPictureMultiple(dtData0.Rows(0), strUpdateQry) Then intIsMapped = 0
    '    ' If Not MapSRComments(dtData0.Rows(0), strUpdateQry) Then intIsMapped = 0

    '    ' -------------- Build string for Fields not Mapped --------------------------------
    '    AddToMapString(dtData0.Rows(0), "CustomerID", "ClientName", "Customer", strMappingString)
    '    AddToMapString(dtData0.Rows(0), "VendorID", "VendorName", "Vendor", strMappingString)
    '    AddToMapString(dtData0.Rows(0), "DeptID", "DeptName", "Customer Department", strMappingString)
    '    AddToMapString(dtData0.Rows(0), "SRItemID", "pRowID", "Item No.", strMappingString)
    '    AddToMapString(dtData0.Rows(0), "MRID", "pRowID", "MR", strMappingString)
    '    ' ----------------------------------------------------------------------------------

    '    ' -------------------- Check Step upto Mapping is Okay -----------------------------
    '    intMapOkayUpto = GetSRMappedStep(dtData0.Rows(0))
    '    ' ----------------------------------------------------------------------------------

    '    ' -------------------- Update Header Values ----------------------------------------
    '    If Trim(strUpdateQry) <> "" _
    '            Or intIsMapped <> dtData0.Rows(0).Item("IsMapped0") _
    '            Or intMapOkayUpto <> dtData0.Rows(0).Item("MapOkayUpto") _
    '            Or Trim(strMappingString) <> Trim(dtData0.Rows(0).Item("MappingString")) Then
    '        If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then Return False
    '        strQry = " Update EDIImportFileDataSR0 set IsMapped0 = " & intIsMapped & ", "
    '        If IsDBNull(dtData0.Rows(0).Item("HasColors")) Then
    '            strQry &= " IsMapped1=0,IsMapped=0, "
    '        ElseIf dtData0.Rows(0).Item("HasColors") = 0 Then
    '            strQry &= " IsMapped1=1, IsMapped = " & IIf(intIsMapped = 1, 1, 0) & ", "
    '        End If
    '        strQry &= " MapOkayUpto = " & intMapOkayUpto & ", " & _
    '            " MappingString = '" & Replace(Trim(strMappingString), "'", "''") & "', " & _
    '            " recDt=getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
    '            " " & IIf(Trim(strUpdateQry) <> "", ", " & strUpdateQry, "") & " " & _
    '            " Where pRowID = '" & Trim(dtData0.Rows(0).Item("pRowID")) & "' "
    '        If CommonFxn.ExecuteQuery(strQry) < 0 Then
    '            CommonFxn.ExecuteQuery("Rollback Tran")
    '            Return False
    '        End If
    '        CommonFxn.ExecuteQuery("Commit Tran")
    '    End If
    '    ' ----------------------------------------------------------------------------------
    '    If IsDBNull(dtData0.Rows(0).Item("HasColors")) Then Return True
    '    If dtData0.Rows(0).Item("HasColors") = 0 Then Return True
    '    ' ===================================================================================

    '    '' ================== Map SR Color Matrix ============================================
    '    ' -- Load SR Color Matrix --------------------------------------------
    '    strQry = " Select d1.pRowID, d1.SRColorDtlID, d1.ColorID, d1.ColorDescr, IsMapped, MappingString " & _
    '        " From EDIImportFileDataSR1 d1 " & _
    '        " Where d1.SR0RowID = '" & strData0RowID & "' "
    '    ds = CommonFxn.GetData(strQry)
    '    dtData1 = ds.Tables(0)
    '    ' --------------------------------------------------------------------
    '    Dim intLoop As Integer
    '    intIsMapped1 = 1 : strUpdateQry = ""
    '    For intLoop = 0 To dtData1.Rows.Count - 1
    '        If Not MapSRItemColorDtl(dtData0.Rows(0), dtData1.Rows(intLoop)) Then Return False
    '        If dtData1.Rows(intLoop).Item("IsMapped") = 0 Then intIsMapped1 = 0
    '    Next
    '    '' ===================================================================================

    '    ' -------------- Build string for Fields not Mapped --------------------------------
    '    If intIsMapped1 <> 1 Then strMappingString &= IIf(Trim(strMappingString) = "", "", ", ") & "Color Details"
    '    ' ----------------------------------------------------------------------------------

    '    ' -------------------- Update Mapping Status ---------------------------------------
    '    strQry = " Update EDIImportFileDataSR0 set " & _
    '        " IsMapped = " & IIf(intIsMapped = 1 And intIsMapped1 = 1, 1, 0) & ", " & _
    '        " IsMapped0 = " & intIsMapped & ", " & _
    '        " IsMapped1 = " & intIsMapped1 & " ," & _
    '        " MappingString = '" & Replace(Trim(strMappingString), "'", "''") & "', " & _
    '        " recDt=getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
    '        " Where pRowID = '" & Trim(dtData0.Rows(0).Item("pRowID")) & "' "
    '    CommonFxn.ExecuteQuery(strQry)
    '    ' ----------------------------------------------------------------------------------
    '    Return True
    'End Function

    Public Function MapSRItemColorDtl(ByRef drSRHdr As DataRow, ByRef drSRColor As DataRow) As Boolean
        Dim intIsMapped As Int16
        Dim strMapQry, strUpdateQry, strMappingString As String
        Dim dsMap0 As DataSet

        intIsMapped = 1 : strUpdateQry = "" : strMappingString = ""
        'If Trim(strUpdateQry) <> "" Then
        '    strQry = " Update EDIImportFileDataSR1 set " & strUpdateQry & " " & _
        '        " Where pRowID = '" & Trim(dtData1.Rows(intLoop).Item("pRowID")) & "' "
        '    CommonFxn.ExecuteQuery(strQry)
        'End If

        ' ================== Map PO Item Detail Fields ======================================
        If Not MapGenDef("010", drSRColor, "ColorID", "ColorDescr", strUpdateQry, 1) Then intIsMapped = 0

        ' -------------------- Verify If Color Exists in SR --------------------------------
        If Not IsDBNull(drSRHdr.Item("SampleRequestID")) And Not IsDBNull(drSRColor.Item("ColorID")) Then
            strMapQry = " Select fk0.pRowID as MappedID " & _
                " From SampleRqstColor fk0 " & _
                " Where fk0.SRID = '" & Trim(drSRHdr.Item("SampleRequestID")) & "' " & _
                "       And fk0.ColorID = '" & Trim(drSRColor.Item("ColorID")) & "' "
            dsMap0 = CommonFxn.GetData(strMapQry)
            If dsMap0.Tables(0).Rows.Count > 0 Then
                drSRColor.Item("SRColorDtlID") = dsMap0.Tables(0).Rows(0).Item("MappedID")
                strUpdateQry &= IIf(Trim(strUpdateQry) = "", "", ", ") _
                    & " SRColorDtlID = '" & dsMap0.Tables(0).Rows(0).Item("MappedID") & "' "
            End If
        End If
        ' --------------------------------------------------------------------
        ' ===================================================================================

        ' -------------- Build string for Fields not Mapped --------------------------------
        AddToMapString(drSRColor, "ColorID", "ColorDescr", "Color", strMappingString)
        intIsMapped = IIf(Trim(strMappingString) = "", 1, 0)
        drSRColor.Item("IsMapped") = intIsMapped
        ' ----------------------------------------------------------------------------------

        ' -------------------- Update PO Dtl Values ----------------------------------------

        If Trim(strMappingString) <> Trim(drSRColor.Item("MappingString")) Then strUpdateQry &= IIf(Trim(strUpdateQry) = "", "", ", ") _
                & "MappingString = '" & Replace(Trim(strMappingString), "'", "''") & "' "
        If Trim(strUpdateQry) <> "" Then
            strQry = " Update EDIImportFileDataSR1 set IsMapped = " & intIsMapped & ", " & _
                " recDt=getdate(), recUser = '" & CommonFxn.User.ID & "', " & _
                " " & strUpdateQry & " " & _
                " Where pRowID = '" & Trim(drSRColor.Item("pRowID")) & "' "

            CommonFxn.ExecuteQuery(strQry)
        End If
        ' ----------------------------------------------------------------------------------
        ' ===================================================================================

        Return True
    End Function
    Private Function GetSRMappedStep(ByRef drEDI As DataRow) As Int16
        Dim intOkayStep As Int16

        intOkayStep = -1
        ' ----------- Step 0 - Customer Vendor ------------------------------------------
        If IsDBNull(drEDI.Item("CustomerID")) Or IsDBNull(drEDI.Item("VendorID")) Then Return intOkayStep
        intOkayStep += 1
        ' -------------------------------------------------------------------------------

        ' ----------- Step 1 - Item ID --------------------------------------------------
        If IsDBNull(drEDI.Item("SRItemID")) Then Return intOkayStep
        intOkayStep += 1
        ' -------------------------------------------------------------------------------

        ' ----------- Step 2 - Team, Dept -----------------------------------------------
        If IsDBNull(drEDI.Item("TeamID")) Or IsDBNull(drEDI.Item("MRID")) Then Return intOkayStep
        If IsDBNull(drEDI.Item("HasDepartment")) Then Return intOkayStep
        If (drEDI.Item("HasDepartment") <> 0 And IsDBNull(drEDI.Item("DeptID"))) Then Return intOkayStep
        intOkayStep += 1
        ' -------------------------------------------------------------------------------
        Return intOkayStep
    End Function

    Private Function MapFileUserToMR(ByVal strAssoType As String, ByRef drEDI As DataRow, ByVal strEDIIDFld As String, ByRef strUpQry As String, Optional ByVal strEDILevel As Int16 = 0) As Boolean
        Dim strMapQry As String
        Dim dsMap0 As DataSet

        ' -- Verify, if Mapped -----------------------------------------------
        If Not IsDBNull(drEDI.Item(strEDIIDFld)) Then Return True
        ' --------------------------------------------------------------------

        ' -- Load MRs of the user who uploaded the file ----------------------
        strMapQry = " Select DISTINCT sh.pRowID As MRID " & _
            " From EDIUploadFileLog fl " & _
            " Inner Join SubTeamDtl sd on sd.UserID = fl.recUser " & _
            " Inner Join SubTeamHdr sh on sh.pRowID = sd.SubTeamHdrID And Convert(int,sh.UserType) = 1 " & _
            " Where fl.pRowID = '" & Trim(drEDI.Item("EDIFileID")) & "'  "
        dsMap0 = CommonFxn.GetData(strMapQry)
        ' --------------------------------------------------------------------

        If dsMap0.Tables(0).Rows.Count = 1 Then
            drEDI.Item(strEDIIDFld) = dsMap0.Tables(0).Rows(0).Item("MRID")
            strUpQry &= IIf(Trim(strUpQry) = "", "", ", ") _
                & strEDIIDFld & " = '" & dsMap0.Tables(0).Rows(0).Item("MRID") & "' "
        End If
        Return Not IsDBNull(drEDI.Item(strEDIIDFld))
    End Function
    Public Function DoesCustomerHasDept(ByRef drEDI As DataRow, ByRef strUpQry As String) As Boolean
        Dim strMapQry As String
        Dim dsMap0 As DataSet

        ' -- Verify, if Mapped -----------------------------------------------
        If IsDBNull(drEDI.Item("CustomerID")) Then Return False
        If Not IsDBNull(drEDI.Item("HasDepartment")) Then Return True
        ' --------------------------------------------------------------------

        ' -- Verify, if Customer has departments -----------------------------
        strMapQry = "Select Count(DeptID) From AssoDepartment where AssoID = '" & drEDI.Item("CustomerID") & "' "
        dsMap0 = CommonFxn.GetData(strMapQry)
        drEDI.Item("HasDepartment") = IIf(dsMap0.Tables(0).Rows(0).Item(0) > 0, 1, 0)
        strUpQry &= IIf(Trim(strUpQry) = "", "", ", ") & " HasDepartment = " & drEDI.Item("HasDepartment")
        ' --------------------------------------------------------------------

        Return Not IsDBNull(drEDI.Item("HasDepartment"))
    End Function
    Public Function MapSRItem(ByRef drEDI As DataRow, ByVal strEDIIDFld As String, ByRef strUpQry As String) As Boolean
        Dim strMapQry, strMapSubQry As String
        Dim dsMap0 As DataSet

        ' -- Verify, if Mapped -----------------------------------------------
        If Not IsDBNull(drEDI.Item("SRItemID")) _
                Or (Trim(drEDI.Item("ClientItemCode")) = "" And Trim(drEDI.Item("VendorItemCode")) = "") Then
            Return True
        End If
        If IsDBNull(drEDI.Item("CustomerID")) Or IsDBNull(drEDI.Item("VendorID")) Then Return False
        ' --------------------------------------------------------------------

        ' ================== Build Query ====================================================
        strMapQry = ""
        ' -- Load Previously Mapped Values -----------------------------------
        strMapSubQry = ""
        If Trim(drEDI.Item("ClientItemCode")) <> "" Then
            strMapSubQry &= IIf(Trim(strMapSubQry) = "", "", " Or ") & " (md0.ClientItemCode <> '' And md0.ClientItemCode = '" & Replace(Trim(drEDI.Item("ClientItemCode")), "'", "''") & "') "
        End If
        If Trim(drEDI.Item("VendorItemCode")) <> "" Then
            strMapSubQry &= IIf(Trim(strMapSubQry) = "", "", " Or ") & " (md0.VendorItemCode <> '' And md0.VendorItemCode = '" & Replace(Trim(drEDI.Item("VendorItemCode")), "'", "''") & "') "
        End If
        If Trim(strMapSubQry) <> "" Then
            strMapQry &= " Select md0.SRItemID as MappedID, 1 as recType, md0.recDt As Dt " & _
                " From " & strEDIFile0 & " md0 "
            strMapQry &= " Inner Join EDIUploadFileLog mfl on mfl.pRowID = md0.EDIFileID " & _
                " Where mfl.EDIProfileID = '" & strProfileID & "' And md0.SRItemID is not null " & _
                "       And md0.CustomerID = '" & Trim(drEDI.Item("CustomerID")) & "' " & _
                "       And md0.VendorID = '" & Trim(drEDI.Item("VendorID")) & "' " & _
                "       And (" & Trim(strMapSubQry) & ") "
            If Not IsDBNull(drEDI.Item("DeptID")) Then
                strMapQry &= " And md0.DeptID = '" & Trim(drEDI.Item("DeptID")) & "' "
            End If
        End If
        ' --------------------------------------------------------------------

        ' -- Load Sampling Data ----------------------------------------------
        strMapSubQry = ""
        If Trim(drEDI.Item("ClientItemCode")) <> "" Then
            strMapSubQry &= IIf(Trim(strMapSubQry) = "", "", " Or ") & " (md0.CustRefNo <> '' And md0.CustRefNo = '" & Replace(Trim(drEDI.Item("ClientItemCode")), "'", "''") & "') "
        End If
        If Trim(drEDI.Item("VendorItemCode")) <> "" Then
            strMapSubQry &= IIf(Trim(strMapSubQry) = "", "", " Or ") & " (md0.VenRefNo <> '' And md0.VenRefNo = '" & Replace(Trim(drEDI.Item("VendorItemCode")), "'", "''") & "') "
        End If
        If Trim(strMapSubQry) <> "" Then
            strMapQry &= "UNION Select md0.ItemId as MappedID, 2 as recType, md0.recDt As Dt " & _
                " From SampleRqstHdr md0 " & _
                " Inner join ItemMst itm on itm.pRowID = md0.ItemID " & _
                " Where md0.CustomerID = '" & Trim(drEDI.Item("CustomerID")) & "' " & _
                "       And md0.VendorID = '" & Trim(drEDI.Item("VendorID")) & "' " & _
                "       And (" & Trim(strMapSubQry) & ") "
            If Not IsDBNull(drEDI.Item("DeptID")) Then
                strMapQry &= " And md0.CustDeptID = '" & Trim(drEDI.Item("DeptID")) & "' "
            End If
        End If
        ' --------------------------------------------------------------------

        ' -- Load Master Data ------------------------------------------------
        strMapSubQry = ""
        If Trim(drEDI.Item("ClientItemCode")) <> "" Then
            strMapSubQry &= IIf(Trim(strMapSubQry) = "", "", " Or ") & " (md0.IntroBy=1 And md0.IntroCode <> '' And md0.IntroCode = '" & Replace(Trim(drEDI.Item("ClientItemCode")), "'", "''") & "') "
        End If
        If Trim(drEDI.Item("VendorItemCode")) <> "" Then
            strMapSubQry &= IIf(Trim(strMapSubQry) = "", "", " Or ") & " (md0.IntroBy=2 And md0.IntroCode <> '' And md0.IntroCode = '" & Replace(Trim(drEDI.Item("VendorItemCode")), "'", "''") & "') "
        End If
        If Trim(strMapSubQry) <> "" Then
            strMapQry &= "UNION Select md0.pRowID as MappedID, 8 as recType, md0.recDt As Dt " & _
                " From ItemMst md0 " & _
                " Where (" & Trim(strMapSubQry) & ") "
        End If
        ' --------------------------------------------------------------------

        strMapQry = " Select Top 1 t.MappedID, t.recType, t.Dt " & _
            " From (" & strMapQry & ") t Order by recType Asc, Dt Desc "
        dsMap0 = CommonFxn.GetData(strMapQry)
        ' ===================================================================================
        Dim InsertIfNotMap As Boolean
        InsertIfNotMap = True
        Dim strProdRouteID As String
        If dsMap0.Tables(0).Rows.Count > 0 Then
            drEDI.Item("SRItemID") = dsMap0.Tables(0).Rows(0).Item("MappedID")
            strUpQry &= IIf(Trim(strUpQry) = "", "", ", ") _
                & " SRItemID = '" & dsMap0.Tables(0).Rows(0).Item("MappedID") & "' "
        ElseIf InsertIfNotMap Then  ' ElseIf Condition added for Jnitin 30-Nov-2019

            Dim sQry, strItemID, strProdID As String
            sQry = String.Empty : strItemID = String.Empty : strProdID = String.Empty

            If drEDI.Table.Columns.Contains("ProductID") AndAlso Trim(drEDI.Item("ProductID")) <> "" Then
                strProdID = Trim(drEDI.Item("ProductID"))
            Else
                If drEDI.Table.Columns.Contains("Product") AndAlso Trim(drEDI.Item("Product")) <> "" Then
                    sQry = "Select ISNULL(pGenRowID,'') As ProductID,ISNULL(numVal2,0)IsColor From GenMst Where GenID = '035' " & _
                    "           And dbo.GetFuzzyDescr(MainDescr) = dbo.GetFuzzyDescr('" & Trim(drEDI.Item("Product")) & "') And recEnable=1"
                Else
                    sQry = "Select ISNULL(gdDept.chrVal1,'') As ProductID,ISNULL(gdProd.numVal2,0) As IsColor " & _
                        " From GenMst gdDept " & _
                        " Left Join GenMst gdProd On gdProd.pGenRowID = ISNULL(gdDept.chrVal1,'') And gdProd.GenID = '035' And gdProd.recEnable = 1 " & _
                        " Where gdDept.GenID = '315' " & _
                        "   And dbo.GetFuzzyDescr(gdDept.MainDescr) = dbo.GetFuzzyDescr('" & Replace(Trim(drEDI.Item("DeptName")), "'", "''") & "') And gdDept.recEnable=1"
                End If
                If drEDI.Table.Columns.Contains("ProductionRoute") AndAlso Trim(drEDI.Item("ProductionRoute")) <> "" Then
                    sQry = sQry & "select pRowID from TnAMasterRoute where dbo.GetFuzzyDescr(ProdRoute) = dbo.GetFuzzyDescr('" & Trim(drEDI.Item("ProductionRoute")) & "')"
                End If
                dsMap0 = CommonFxn.GetData(sQry)
                If dsMap0.Tables(0).Rows.Count > 0 Then
                    strProdID = Trim(dsMap0.Tables(0).Rows(0).Item("ProductID"))
                    'drEDI.Item("IsColor") = Val(dsMap0.Tables(0).Rows(0).Item("IsColor"))
                    If dsMap0.Tables.Count > 1 Then
                        strProdRouteID = Trim(dsMap0.Tables(1).Rows(0).Item("pRowID"))
                    Else
                        strProdRouteID = ""
                    End If
                End If
            End If

            If strProdID <> "" Then
                If POFxn.SaveItemMaster(strProdID, Trim(drEDI.Item("Description")), Trim(drEDI.Item("ClientItemCode")), "", strItemID, "", strProdRouteID) Then
                    drEDI.Item("SRItemID") = strItemID
                    strUpQry &= IIf(Trim(strUpQry) = "", "", ", ") _
                & " SRItemID = '" & Trim(strItemID) & "' "
                End If
            End If
            ' ------------------------------------------------------------------

        End If
        Return Not IsDBNull(drEDI.Item("SRItemID"))
    End Function
    Public Sub VerifyIfSRExists(ByRef drEDI As DataRow, ByRef strUpQry As String)
        Dim strSampleRequestID As String

        ' -- Verify, if Mapped -----------------------------------------------
        If Not IsDBNull(drEDI.Item("SampleRequestID")) Then Exit Sub
        If IsDBNull(drEDI.Item("CustomerID")) Or IsDBNull(drEDI.Item("VendorID")) Or IsDBNull(drEDI.Item("SRItemID")) Then Exit Sub
        ' --------------------------------------------------------------------

        ' -- Get Sample Request ID -------------------------------------------
        strSampleRequestID = GetSampleRequestID(drEDI.Item("CustomerID"), drEDI.Item("VendorID"), drEDI.Item("SRItemID"))
        ' --------------------------------------------------------------------

        If Trim(strSampleRequestID) <> "" Then
            drEDI.Item("SampleRequestID") = strSampleRequestID
            strUpQry &= IIf(Trim(strUpQry) = "", "", ", ") & " SampleRequestID = '" & strSampleRequestID & "' "
        End If

    End Sub
    Public Function GetSampleRequestID(ByVal strCustomerID As String, ByVal strVendorID As String, ByVal strItemID As String)
        Dim strMapQry As String
        Dim dsMap0 As DataSet

        ' ================== Build Query ====================================================
        strMapQry = "Select Top 1 SR.pRowID As SampleRequestID, SR.Status From SampleRqstHdr SR " & _
            " Where SR.CustomerID = '" & Trim(strCustomerID) & "' " & _
            "       And SR.VendorID = '" & Trim(strVendorID) & "' " & _
            "       And SR.ItemID = '" & Trim(strItemID) & "' "
        'If Trim(strDeptID) <> "" Then strMapQry &= " And SR.DeptID = '" & Trim(strDeptID) & "' "
        strMapQry &= " Order by SR.Status Asc, SR.pRowID Desc "
        dsMap0 = CommonFxn.GetData(strMapQry)
        If dsMap0.Tables(0).Rows.Count < 1 Then Return ""

        Return dsMap0.Tables(0).Rows(0).Item("SampleRequestID")
    End Function
    Public Function DoesItemHasColors(ByRef drEDI As DataRow, ByRef strUpQry As String) As Boolean
        Dim strMapQry As String
        Dim dsMap0 As DataSet

        ' -- Verify, if Mapped -----------------------------------------------
        If IsDBNull(drEDI.Item("SRItemID")) Then Return False
        If Not IsDBNull(drEDI.Item("HasColors")) Then Return True
        ' --------------------------------------------------------------------

        ' -- Verify, if Customer has departments -----------------------------
        strMapQry = "Select numVal2 IsColor From ItemMst itm " & _
            " Inner Join gdProduct on itm.ProdID = gdProduct.pGenRowID " & _
            " Where itm.pRowId = '" & Trim(drEDI.Item("SRItemID")) & "' "
        dsMap0 = CommonFxn.GetData(strMapQry)
        If dsMap0.Tables(0).Rows.Count > 0 Then
            drEDI.Item("HasColors") = dsMap0.Tables(0).Rows(0).Item("IsColor")
            strUpQry &= IIf(Trim(strUpQry) = "", "", ", ") & " HasColors = " & dsMap0.Tables(0).Rows(0).Item("IsColor")
        End If
        ' --------------------------------------------------------------------

        Return Not IsDBNull(drEDI.Item("HasColors"))
    End Function
    Private Sub GenerateSRColorRows(ByRef drEDI As DataRow, ByRef strUpQry As String)
        Dim intColorLoop As Integer
        Dim strExecQry, arrColors(), strNewColorRowID As String

        ' -- Verify, if Color Rows to be generated ---------------------------
        If IsDBNull(drEDI.Item("HasColors")) Then Exit Sub
        If drEDI.Item("HasColors") = 0 Or Trim(drEDI.Item("Colours")) = "" Or drEDI.Item("ColorCount") > 0 Then Exit Sub
        ' --------------------------------------------------------------------

        ' -- Generate Rows ---------------------------------------------------
        arrColors = drEDI.Item("Colours").ToString().Split(",")
        For intColorLoop = 0 To arrColors.Length - 1
            If Trim(arrColors(intColorLoop)) <> "" Then
                strNewColorRowID = CommonFxn.GenerateNewID("EDIImportFileDataSR1")
                strExecQry = "Insert into EDIImportFileDataSR1 ( pRowID, LocID, SR0RowID, SRColorDtlID, ColorID, ColorDescr, recUser) " & _
                    " Values('" & strNewColorRowID & "', 'DEL', '" & drEDI.Item("pRowID") & "', " & _
                    " null, null, '" & Trim(Replace(arrColors(intColorLoop), "'", "''")) & "', '" & CommonFxn.User.ID & "') "
                CommonFxn.ExecuteQuery(strExecQry)
            End If
        Next
        ' --------------------------------------------------------------------
    End Sub
    Public Sub SkipPreviousSREDIData(ByRef drEDI As DataRow)
        ' -- Verify, if Mapped -----------------------------------------------
        If (IsDBNull(drEDI.Item("CustomerID")) And Trim(drEDI.Item("ClientName")) = "") _
                Or (IsDBNull(drEDI.Item("VendorID")) And Trim(drEDI.Item("VendorName")) = "") _
                Or (IsDBNull(drEDI.Item("SRItemID")) And Trim(drEDI.Item("ClientItemCode")) = "") Then Exit Sub
        ' --------------------------------------------------------------------

        ' -- Skip All EDI Data imported earlier for the same SR, but pending ----
        strQry = " Update EDIImportFileDataSR0 set recSkipDt = getdate() " & _
            " From EDIImportFileDataSR0 d0 " & _
            " Inner Join EDIUploadFileLog mfl on mfl.pRowID = d0.EDIFileID " & _
            " Where mfl.EDIProfileID = '" & Trim(drEDI.Item("EDIProfileID")) & "' " & _
            "       And ISNULL(Convert(varchar(500),d0.CustomerID),d0.ClientName) = '" & Trim(IIf(IsDBNull(drEDI.Item("CustomerID")), drEDI.Item("ClientName"), drEDI.Item("CustomerID"))) & "' " & _
            "       And ISNULL(Convert(varchar(500),d0.VendorID),d0.VendorName) = '" & Trim(IIf(IsDBNull(drEDI.Item("VendorID")), drEDI.Item("VendorName"), drEDI.Item("VendorID"))) & "' " & _
            "       And ISNULL(Convert(varchar(500),d0.SRItemID),d0.ClientItemCode) = '" & Trim(IIf(IsDBNull(drEDI.Item("SRItemID")), drEDI.Item("ClientItemCode"), drEDI.Item("SRItemID"))) & "' " & _
            "       And d0.EDIFileID < '" & Trim(drEDI.Item("EDIFileID")) & "' " & _
            "       And d0.recProcessDt is null and d0.recSkipDt is null"
        CommonFxn.ExecuteQuery(strQry)
        ' ------------------------------------------------------------------------
    End Sub
    Public Sub LoadSRValues(ByRef drEDI As DataRow, ByRef strUpQry As String, Optional ByVal AnySR As Boolean = False)
        Dim strMapQry As String
        Dim dsMap0 As DataSet

        ' -- Verify, if Mapped -----------------------------------------------
        If AnySR Then
            If IsDBNull(drEDI.Item("CustomerID")) Or IsDBNull(drEDI.Item("HasDepartment")) Or IsDBNull(drEDI.Item("VendorID")) Then Exit Sub
            If drEDI.Item("HasDepartment") > 0 And Trim(drEDI.Item("DeptName")) <> "" Then Exit Sub
        Else
            If IsDBNull(drEDI.Item("SampleRequestID")) Then Exit Sub
        End If
        ' --------------------------------------------------------------------

        ' ================== Build Query ====================================================
        ' -- Load SR Data ----------------------------------------------------
        strMapQry = " Select Top 1 SR.CustDeptID As DeptID, SR.CustBuyerID As BuyerID, SR.CurrencyID, SR.SeasonID, "
        If Not AnySR Then strMapQry &= " itm.BaseMatID As BaseMaterialID, itm.ComposID As CompositionID, "
        strMapQry &= " SR.PriceTermID As FOBPtID, SR.MRTeam As MRID, SR.TeamID, SR.QRID, SR.LRID, SR.QPAID " & _
            " From SampleRqstHdr SR " & _
            " Inner join ItemMst itm on itm.pRowID = SR.ItemID " & _
            " Where 1=1 "
        If AnySR Then
            strMapQry &= " And SR.CustomerID = '" & Trim(drEDI.Item("CustomerID")) & "' " & _
                "       And SR.VendorID = '" & Trim(drEDI.Item("VendorID")) & "' "
            If Not IsDBNull(drEDI.Item("DeptID")) Then
                strMapQry &= " And SR.CustDeptID = '" & Trim(drEDI.Item("DeptID")) & "' "
            End If
        Else
            strMapQry &= " And SR.pRowID = '" & Trim(drEDI.Item("SampleRequestID")) & "' "
        End If
        ' --------------------------------------------------------------------
        strMapQry &= " Order by SR.recDt Desc "
        dsMap0 = CommonFxn.GetData(strMapQry)
        If dsMap0.Tables(0).Rows.Count < 1 Then Exit Sub
        ' ===================================================================================

        ' ================== Force Data =====================================================
        If Not AnySR Then
            SetFieldValues("MRID", drEDI, dsMap0.Tables(0).Rows(0), True, strUpQry)
            SetFieldValues("TeamID", drEDI, dsMap0.Tables(0).Rows(0), True, strUpQry)
            SetFieldValues("DeptID", drEDI, dsMap0.Tables(0).Rows(0), True, strUpQry)
        End If
        ' ===================================================================================

        ' ================== Set Data =======================================================
        SetValues(drEDI, dsMap0.Tables(0), strUpQry)
        ' ===================================================================================
    End Sub
    Public Sub LoadCustomerValuesInToSR(ByRef drEDI As DataRow, ByRef strUpQry As String)
        Dim strMapQry As String
        Dim dsMap0 As DataSet

        ' -- Verify, if Mapped -----------------------------------------------
        If IsDBNull(drEDI.Item("CustomerID")) Then Exit Sub
        ' --------------------------------------------------------------------

        ' ================== Build Query ====================================================
        ' -- Load Customer Default Values ------------------------------------
        strMapQry = " Select CurrencyID, PriceTermID As FOBPtID " & _
            " From AssoHeader " & _
            " Where pRowID = '" & Trim(drEDI.Item("CustomerID")) & "' "
        dsMap0 = CommonFxn.GetData(strMapQry)
        ' --------------------------------------------------------------------
        ' ===================================================================================

        ' ================== Set Data =======================================================
        SetValues(drEDI, dsMap0.Tables(0), strUpQry)
        ' ===================================================================================
    End Sub

    Public Function MapProductPicture(ByRef drEDI As DataRow, ByVal strPictureNo As String, ByRef strUpQry As String) As Boolean
        ' -- Verify, if Mapped -----------------------------------------------
        If Not IsDBNull(drEDI.Item("ProductPicture" & Trim(strPictureNo) & "Action")) Then Return True
        ' --------------------------------------------------------------------

        ' -- Set Action ------------------------------------------------------
        Dim intAction As Int16 = 0
        If Trim(drEDI.Item("ProductPicture" & Trim(strPictureNo))) = "" Then intAction = -1
        drEDI.Item("ProductPicture" & Trim(strPictureNo) & "Action") = intAction
        strUpQry &= IIf(Trim(strUpQry) = "", "", ", ") _
            & "ProductPicture" & Trim(strPictureNo) & "Action = " & intAction
        ' --------------------------------------------------------------------
        Return True
    End Function

    Public Function MapProductPictureMultiple(ByRef drEDI As DataRow, ByRef strUpQry As String) As Boolean
        ' -- Verify, if Mapped -----------------------------------------------
        If Not IsDBNull(drEDI.Item("ProductPictureMultipleAction")) Then Return True
        ' --------------------------------------------------------------------

        ' -- Set Action ------------------------------------------------------
        Dim intAction As Int16 = 0
        If Trim(drEDI.Item("ProductPictureMultiple")) = "" Then intAction = -1
        drEDI.Item("ProductPictureMultipleAction") = intAction
        strUpQry &= IIf(Trim(strUpQry) = "", "", ", ") _
            & "ProductPictureMultipleAction = " & intAction
        ' --------------------------------------------------------------------
        Return True
    End Function

    Public Function MapSRComments(ByRef drEDI As DataRow, ByRef strUpQry As String) As Boolean
        Dim intAction As Int16
        Dim strMapQry, strSRCriticalRowID As String
        Dim dsMap0 As DataSet

        ' -- Verify, if Mapped -----------------------------------------------
        If Not IsDBNull(drEDI.Item("CommentAction")) Then Return True
        ' --------------------------------------------------------------------

        ' -- If No Comments --------------------------------------------------
        If Trim(drEDI.Item("Comments")) = "" Then
            drEDI.Item("CommentAction") = -1
            drEDI.Item("SRCriticalRowID") = DBNull.Value
            strUpQry &= IIf(Trim(strUpQry) = "", "", ", ") & "CommentAction = -1, SRCriticalRowID=null "
            Return True
        End If
        ' --------------------------------------------------------------------

        ' -- If New SR -------------------------------------------------------
        If IsDBNull(drEDI.Item("SampleRequestID")) Then
            drEDI.Item("CommentAction") = 0
            drEDI.Item("SRCriticalRowID") = DBNull.Value
            strUpQry &= IIf(Trim(strUpQry) = "", "", ", ") & "CommentAction = 0, SRCriticalRowID=null "
            Return True
        End If
        ' --------------------------------------------------------------------

        intAction = 0 : strSRCriticalRowID = ""
        ' -- Check SR Comments -----------------------------------------------
        If Not IsDBNull(drEDI.Item("SampleRequestID")) Then
            strMapQry = " Select Top 1 pRowID As MappedID From SampleRqstCritical " & _
                " Where SRID = '" & Trim(drEDI.Item("SampleRequestID")) & "' " & _
                "   And dbo.GetFuzzyDescr(DefectDescr) " & _
                "                   = dbo.GetFuzzyDescr('" & Replace(Trim(drEDI.Item("Comments")), "'", "''") & "') " & _
                " Order by pRowID "
            dsMap0 = CommonFxn.GetData(strMapQry)
            If dsMap0.Tables(0).Rows.Count > 0 Then
                intAction = 1 : strSRCriticalRowID = dsMap0.Tables(0).Rows(0).Item("MappedID")
            End If
        End If
        ' --------------------------------------------------------------------

        ' -- Set Values ------------------------------------------------------
        drEDI.Item("CommentAction") = intAction
        drEDI.Item("SRCriticalRowID") = IIf(Trim(strSRCriticalRowID) = "", DBNull.Value, strSRCriticalRowID)
        strUpQry &= IIf(Trim(strUpQry) = "", "", ", ") & "CommentAction = " & intAction & ", " _
            & " SRCriticalRowID = " & IIf(Trim(strSRCriticalRowID) = "", "null", "'" & strSRCriticalRowID & "'") & " "
        ' --------------------------------------------------------------------

        Return Not IsDBNull(drEDI.Item("CommentAction"))
    End Function
#End Region

#Region " Purchase Order - Mapping Functions "
    Public Function MapPOHdr(ByVal strData0RowID As String) As Boolean
        Dim dtData0, dtData1 As DataTable
        Dim iWorkType As Integer

        ' ================== Load PO Data ===================================================
        ' -- Load PO Header Details ------------------------------------------
        strQry = " Select ph.EDIType, fl.EDIProfileID, d0.EDIFileID, d0.pRowID, d0.NewPO, " & _
            " d0.IsMapped, d0.BuyerPOID, d0.BuyerPONo, d0.BuyerPODt, " & _
            " d0.CustomerID, d0.CustomerName, d0.DeptID, d0.DeptName, d0.BuyerID, d0.BuyerName, " & _
            " d0.VendorID, d0.VendorName, d0.VendorContactID, d0.VendorContactName, " & _
            " d0.CurrencyID, d0.CurrencyName, d0.ShipmentTermsID, d0.ShipmentTermsName, " & _
            " d0.PayTermID, d0.PayTermName, d0.PriceTermID, d0.PriceTermName, " & _
            " d0.POLevelID, d0.POLevelName, d0.SeasonID, d0.SeasonName, " & _
            " d0.ShipToID, d0.ShipToName, d0.BillToID, d0.BillToName, " & _
            " d0.MRID, d0.MRName, d0.TeamID, d0.TeamName, d0.QRID, d0.QRName, " & _
            " d0.LRID, d0.LRName, d0.QPAID, d0.QPAName, " & _
            " d0.Status, d0.StatusName, d0.MappingString, d0.IsMapped, d0.IsMapped0, d0.IsMapped1, " & _
            " Isnull(d0.CompanyID,'') As CompanyID,Isnull(d0.CompanyName,'') As CompanyName,Isnull(d0.VendorID2,'') As VendorID2,Isnull(d0.VendorID2Name,'') As VendorID2Name,Isnull(d0.AgentID,'') As AgentID,Isnull(d0.AgentName,'') As AgentName,Isnull(d0.ForwarderID,'') As ForwarderID,Isnull(d0.ForwarderName,'') As ForwarderName,Isnull(d0.ContainerID,'') As ContainerID,Isnull(d0.ContainerName,'') As ContainerName,Isnull(d0.NotifyID1,'') As NotifyID1,Isnull(d0.NotifyID1Name,'') As NotifyID1Name,Isnull(d0.NotifyID2,'') As NotifyID2,Isnull(d0.NotifyID2Name,'') As NotifyID2Name,Isnull(d0.POCategoryID,'') As POCategoryID,Isnull(d0.POCategoryName,'') As POCategoryName,Isnull(d0.Warehouse,'') As POCategoryName,Isnull(d0.WarehouseName,'') As POCategoryName,Isnull(d0.PaymentModeName,'') As PaymentModeName,Isnull(d0.PaymentModeID,'') As PaymentModeID, " & _
            " Isnull(ph.WORKTYPE,0) As WORKTYPE,Isnull(d0.POType,0) As POType,  " & _
            " ISNULL(d0.VendorAcceptStatusID,'') As VendorAcceptStatusID, d0.VendorAcceptDate, ISNULL(d0.VendorAcceptStatusDs,'') As VendorAcceptStatusDs, " & _
            " ISNULL(d0.ProductID,'') As ProductID " & _
            " From EDIImportFileData0 d0 " & _
            " Inner Join EDIUploadFileLog fl on fl.pRowID = d0.EDIFileID " & _
            " Inner Join EDIProfileHdr ph on ph.pRowID = fl.EDIProfileID " & _
            " Where d0.pRowID = '" & strData0RowID & "' And d0.recProcessDt is null And d0.recSkipDt is null "
        ' --------------------------------------------------------------------
        ' -- Load PO Item Details --------------------------------------------
        strQry &= "         " & Chr(253) & "            " & _
            " Select d1.pRowID, d1.POItemHdrID, d1.ItemID, ISNULL(gdProd.numVal2,0) As IsColor, " & _
            " d1.CustomerItemRef, d1.CustomerItemDescr, d1.VendorItemRef, " & _
            " d1.ColorID, d1.ColorName, d1.Qty, d1.Price, d1.LDP, d1.IPQty, d1.OPQty, " & _
            " d1.DeliveryDt, d1.ConfirmDelDt, d1.ExFactory, d1.ExtendedDt, d1.InDCDate, d1.InStoreDate, " & _
            " d1.UnitID, d1.UnitName, d1.ShipModeID, d1.ShipModeName, d1.PortofLoadingID, d1.PortofLoadingName, " & _
            " d1.PortofDischargeID, d1.PortofDischargeName, d1.Destination, " & _
            " d1.Status, d1.StatusName, d1.MappingString, d1.IsMapped, " & _
            " Isnull(d1.ConsigneePortID,'') As ConsigneePortID,Isnull(d1.ConsigneePortName,'') As ConsigneePortName,Isnull(d1.SizeGroupID,'') As SizeGroupID,Isnull(d1.SizeGroupName,'') As SizeGroupName,ISNULL(d1.ProductID,'')ProductID,ISNULL(d1.ProductName,'')ProductName,ISNULL(d1.ProductionRoute,'')ProductionRoute  " & _
            " From EDIImportFileData1 d1 " & _
            " Left Join ItemMst it On it.pRowID = d1.ItemID " & _
            " Left Join GenMst gdProd on gdProd.GenID = '035' And gdProd.pGenRowID = it.ProdID " & _
            " Where d1.EDIData0ID = '" & strData0RowID & "' "
        ' --------------------------------------------------------------------
        ds = CommonFxn.GetData(strQry)
        If ds.Tables(0).Rows.Count < 1 Then Return False
        dtData0 = ds.Tables(0)
        dtData1 = ds.Tables(1)
        strEDIType = dtData0.Rows(0).Item("EDIType")
        strProfileID = dtData0.Rows(0).Item("EDIProfileID")
        iWorkType = Val(dtData0.Rows(0).Item("WORKTYPE"))
        ' ===================================================================================
        'Default Worked By Deepak 21OCT15
        If iWorkType > 0 Then Return MapPOHdr_Default(strData0RowID, dtData0, dtData1, strEDIType, strProfileID, iWorkType)
        'Default Worked By Deepak 21OCT15
        ' ================== Map PO Header Fields ===========================================
        Dim intIsMapped, intIsMapped1 As Int16
        Dim strUpdateQry, strMappingString As String

        intIsMapped = 1 : strUpdateQry = "" : strMappingString = ""

        ' -------------------- Map Header Values -------------------------------------------
        If Not MapAssoHeader("01", dtData0.Rows(0), "CustomerID", "CustomerName", strUpdateQry, 0) Then intIsMapped = 0
        If Not MapAssoHeader("02", dtData0.Rows(0), "VendorID", "VendorName", strUpdateQry, 0) Then intIsMapped = 0

        If Not MapCustomerDepartment(dtData0.Rows(0), "DeptID", "DeptName", strUpdateQry, 0) Then intIsMapped = 0
        If Not MapAssoAddress("01", dtData0.Rows(0), "ShipToID", "ShipToName", strUpdateQry, 0) Then intIsMapped = 0
        If Not MapAssoAddress("01", dtData0.Rows(0), "BillToID", "BillToName", strUpdateQry, 0) Then intIsMapped = 0
        If Not MapAssoContact("01", dtData0.Rows(0), "BuyerID", "BuyerName", strUpdateQry, 0) Then intIsMapped = 0
        If Not MapAssoContact("02", dtData0.Rows(0), "VendorContactID", "VendorContactName", strUpdateQry, 0) Then intIsMapped = 0

        If Not MapGenDef("180", dtData0.Rows(0), "CurrencyID", "CurrencyName", strUpdateQry, 0) Then intIsMapped = 0
        If Not MapGenDef("165", dtData0.Rows(0), "PriceTermID", "PriceTermName", strUpdateQry, 0) Then intIsMapped = 0
        If Not MapGenDef("170", dtData0.Rows(0), "PayTermID", "PayTermName", strUpdateQry, 0) Then intIsMapped = 0
        If Not MapGenDef("160", dtData0.Rows(0), "ShipmentTermsID", "ShipmentTermsName", strUpdateQry, 0) Then intIsMapped = 0

        If Not MapGenDef("350", dtData0.Rows(0), "POLevelID", "POLevelName", strUpdateQry, 0) Then intIsMapped = 0
        If Not MapGenDef("005", dtData0.Rows(0), "SeasonID", "SeasonName", strUpdateQry, 0) Then intIsMapped = 0
        If Not MapGenDef("450", dtData0.Rows(0), "POCategoryID", "POCategoryName", strUpdateQry, 0) Then intIsMapped = 0

        If Not MapTeam(dtData0.Rows(0), "TeamID", "TeamName", strUpdateQry, 0) Then intIsMapped = 0
        If Not MapSubTeam("01", dtData0.Rows(0), "MRID", "MRName", strUpdateQry, 0) Then intIsMapped = 0
        If Not MapSubTeam("02", dtData0.Rows(0), "LRID", "LRName", strUpdateQry, 0) Then intIsMapped = 0
        If Not MapSubTeam("03", dtData0.Rows(0), "QRID", "QRName", strUpdateQry, 0) Then intIsMapped = 0
        If Not MapSubTeam("04", dtData0.Rows(0), "QPAID", "QPAName", strUpdateQry, 0) Then intIsMapped = 0

        ' Verify If PO Exists
        VerifyIfPOExists(dtData0.Rows(0), strUpdateQry)

        ' If Buyer PO exist in EDI, but pending - MARK that PO as skipped
        SkipPreviousEDIData(dtData0.Rows(0))

        ' If PO Exists, Load PO Values
        LoadPOValues(dtData0.Rows(0), strUpdateQry)

        ' Load PO Values from ANY PO of the Customer, Vendor, & Department
        LoadPOValues(dtData0.Rows(0), strUpdateQry, True)

        ' Load Customer Defaults
        LoadCustomerValues(dtData0.Rows(0), strUpdateQry)
        ' ----------------------------------------------------------------------------------

        ' -------------------- Update Header Values ----------------------------------------
        If Trim(strUpdateQry) <> "" Then
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then Return False
            strQry = " Update EDIImportFileData0 set IsMapped0 = " & intIsMapped & ", " & _
                " recDt=getdate(), recUser = '" & CommonFxn.User.ID & "', " & _
                " " & strUpdateQry & " " & _
                " Where pRowID = '" & Trim(dtData0.Rows(0).Item("pRowID")) & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                Return False
            End If
            CommonFxn.ExecuteQuery("Commit Tran")
        End If
        ' ----------------------------------------------------------------------------------
        ' ===================================================================================

        ' ================== Map PO Item Detail Fields ======================================
        Dim intLoop As Integer
        intIsMapped1 = 1
        For intLoop = 0 To dtData1.Rows.Count - 1
            If Not MapPOItemDtl(dtData0.Rows(0), dtData1.Rows(intLoop)) Then Return False
            If dtData1.Rows(intLoop).Item("IsMapped") = 0 Then intIsMapped1 = 0
        Next
        ' ===================================================================================

        ' -------------- Build string for Fields not Mapped --------------------------------
        AddToMapString(dtData0.Rows(0), "CustomerID", "CustomerName", "Customer", strMappingString)
        AddToMapString(dtData0.Rows(0), "VendorID", "VendorName", "Vendor", strMappingString)
        AddToMapString(dtData0.Rows(0), "DeptID", "DeptName", "Customer Department", strMappingString)
        AddToMapString(dtData0.Rows(0), "ShipToID", "ShipToName", "Ship To", strMappingString)
        AddToMapString(dtData0.Rows(0), "BillToID", "BillToName", "Bill To", strMappingString)
        AddToMapString(dtData0.Rows(0), "BuyerID", "BuyerName", "Buyer", strMappingString)
        AddToMapString(dtData0.Rows(0), "VendorContactID", "VendorContactName", "Vendor Contact", strMappingString)

        AddToMapString(dtData0.Rows(0), "CurrencyID", "CurrencyName", "Currency", strMappingString)
        AddToMapString(dtData0.Rows(0), "PriceTermID", "PriceTermName", "Price Term", strMappingString)
        AddToMapString(dtData0.Rows(0), "PayTermID", "PayTermName", "Payment Term", strMappingString)
        AddToMapString(dtData0.Rows(0), "ShipmentTermsID", "ShipmentTermsName", "Shipment Terms", strMappingString)

        AddToMapString(dtData0.Rows(0), "POLevelID", "POLevelName", "PO Level", strMappingString)
        AddToMapString(dtData0.Rows(0), "SeasonID", "SeasonName", "Season", strMappingString)

        AddToMapString(dtData0.Rows(0), "TeamID", "TeamName", "Team", strMappingString)
        AddToMapString(dtData0.Rows(0), "MRID", "MRName", "MR", strMappingString)
        AddToMapString(dtData0.Rows(0), "LRID", "LRName", "LR", strMappingString)
        AddToMapString(dtData0.Rows(0), "QRID", "QRName", "QR", strMappingString)
        AddToMapString(dtData0.Rows(0), "QPAID", "QPAName", "QPA", strMappingString)

        intIsMapped = IIf(Trim(strMappingString) = "", 1, 0)
        If intIsMapped1 <> 1 Then strMappingString &= IIf(Trim(strMappingString) = "", "", ", ") & "Item Details"
        ' ----------------------------------------------------------------------------------

        ' -------------------- Update Mapping Status ---------------------------------------
        strQry = " Update EDIImportFileData0 set " & _
            " IsMapped = " & IIf(intIsMapped = 1 And intIsMapped1 = 1, 1, 0) & ", " & _
            " IsMapped0 = " & intIsMapped & ", " & _
            " IsMapped1 = " & intIsMapped1 & " ," & _
            " MappingString = '" & Replace(Trim(strMappingString), "'", "''") & "', " & _
            " recDt=getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
            " Where pRowID = '" & Trim(dtData0.Rows(0).Item("pRowID")) & "' "
        CommonFxn.ExecuteQuery(strQry)
        ' ----------------------------------------------------------------------------------
        Return True
    End Function
    Public Function MapPOItemDtl(ByRef drPOHdr As DataRow, ByRef drPOItem As DataRow) As Boolean
        Dim intIsMapped As Int16
        Dim strUpdateQry, strMappingString As String

        intIsMapped = 1 : strUpdateQry = "" : strMappingString = ""

        ' ================== Map PO Item Detail Fields ======================================
        If Not MapPOSKU(drPOHdr, drPOItem, strUpdateQry, 1) Then intIsMapped = 0
        If drPOItem.Item("IsColor") = 1 Then
            If IsDBNull(drPOItem.Item("ColorID")) And Trim(drPOItem.Item("ColorName")) = "" Then
                intIsMapped = 0
            Else
                If Not MapGenDef("010", drPOItem, "ColorID", "ColorName", strUpdateQry, 1) Then intIsMapped = 0
            End If
        End If

        If Not MapGenDef("050", drPOItem, "UnitID", "UnitName", strUpdateQry, 1) Then intIsMapped = 0
        If Not MapGenDef("175", drPOItem, "ShipModeID", "ShipModeName", strUpdateQry, 1) Then intIsMapped = 0
        If Not MapGenDef("177", drPOItem, "PortofLoadingID", "PortofLoadingName", strUpdateQry, 1) Then intIsMapped = 0
        If Not MapGenDef("177", drPOItem, "PortofDischargeID", "PortofDischargeName", strUpdateQry, 1) Then intIsMapped = 0
        If Not MapGenDef("035", drPOItem, "ProductID", "ProductName", strUpdateQry, 1) Then intIsMapped = 0
        ' Map Item Status
        If LCase(Mid(drPOItem.Item("StatusName"), 1, 3)) = "can" And Val(drPOItem.Item("Status")) <> 50 Then
            drPOItem.Item("Status") = "50"
            strUpdateQry &= IIf(Trim(strUpdateQry) = "", "", ", ") & " Status = '50' "
        End If

        ' Copy Delivery Date
        If IsDBNull(drPOItem.Item("DeliveryDt")) And Not IsDBNull(drPOItem.Item("ConfirmDelDt")) Then
            drPOItem.Item("DeliveryDt") = drPOItem.Item("ConfirmDelDt")
            strUpdateQry &= IIf(Trim(strUpdateQry) = "", "", ", ") _
                & " DeliveryDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(drPOItem.Item("DeliveryDt"), DateFormat), DateFormat) & " "
        End If

        ' Copy Confirmed Delivery Date
        If IsDBNull(drPOItem.Item("ConfirmDelDt")) And Not IsDBNull(drPOItem.Item("DeliveryDt")) Then
            drPOItem.Item("ConfirmDelDt") = drPOItem.Item("DeliveryDt")
            strUpdateQry &= IIf(Trim(strUpdateQry) = "", "", ", ") _
                & " ConfirmDelDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(drPOItem.Item("ConfirmDelDt"), DateFormat), DateFormat) & " "
        End If

        ' Generate Ex-Factory Date
        If IsDBNull(drPOItem.Item("ExFactory")) And Not IsDBNull(drPOItem.Item("ConfirmDelDt")) Then
            drPOItem.Item("ExFactory") = drPOItem.Item("ConfirmDelDt")
            strUpdateQry &= IIf(Trim(strUpdateQry) = "", "", ", ") _
                & " ExFactory = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(drPOItem.Item("ExFactory"), DateFormat), DateFormat) & " "
        End If

        ' Verify If Item Exists in PO
        VerifyIfPOItemExists(drPOHdr, drPOItem, strUpdateQry)
        ' ----------------------------------------------------------------------------------

        ' -------------- Build string for Fields not Mapped --------------------------------
        AddToMapString(drPOItem, "ItemID", "CustomerItemRef", "Item No.", strMappingString)
        ' AddToMapString(drPOItem, "ColorID", "ColorName", "Color", strMappingString)
        If drPOItem.Item("IsColor") = 1 And IsDBNull(drPOItem.Item("ColorID")) Then
            strMappingString &= IIf(Trim(strMappingString) = "", "", ", ") & "Color"
        End If

        AddToMapString(drPOItem, "UnitID", "UnitName", "Unit", strMappingString)
        AddToMapString(drPOItem, "ShipModeID", "ShipModeName", "Ship Via", strMappingString)
        AddToMapString(drPOItem, "PortofLoadingID", "PortofLoadingName", "Port of Loading", strMappingString)
        AddToMapString(drPOItem, "PortofDischargeID", "PortofDischargeName", "Port of Discharge", strMappingString)

        intIsMapped = IIf(Trim(strMappingString) = "", 1, 0)
        drPOItem.Item("IsMapped") = intIsMapped
        ' ----------------------------------------------------------------------------------

        ' -------------------- Update PO Dtl Values ----------------------------------------

        If Trim(strMappingString) <> Trim(drPOItem.Item("MappingString")) Then strUpdateQry &= IIf(Trim(strUpdateQry) = "", "", ", ") _
                & "MappingString = '" & Replace(Trim(strMappingString), "'", "''") & "' "
        If Trim(strUpdateQry) <> "" Then
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                Return False
            End If
            strQry = " Update EDIImportFileData1 set IsMapped = " & intIsMapped & ", " & _
                " recDt=getdate(), recUser = '" & CommonFxn.User.ID & "', " & _
                " " & strUpdateQry & " " & _
                " Where pRowID = '" & Trim(drPOItem.Item("pRowID")) & "' "

            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                Return False
            End If
            CommonFxn.ExecuteQuery("Commit Tran")
        End If
        ' ----------------------------------------------------------------------------------
        ' ===================================================================================

        Return True
    End Function

#Region "DefaultWork"
    Public Function MapPOHdr_Default(ByVal strData0RowID As String, ByVal dthdr As DataTable, ByVal dtdtl As DataTable, ByVal strEDIType As String, ByVal strProfileID As String, ByVal iWorkType As Integer) As Boolean
        Dim intIsMapped, intIsMapped1 As Int16
        Dim strUpdateQry, strMappingString As String
        Dim dr() As DataRow
        Dim dsd As DataSet
        Dim dtchecked As DataTable
        intIsMapped = 1 : strUpdateQry = "" : strMappingString = ""
        strQry = "Select E0.pRowID As EDI0ID,E2.* from EDIImportFileData2 E2 Inner Join EDIImportFileData1 E1 on E1.pRowID=E2.EDIData1ID  " & _
            "Inner Join EDIImportFileData0 E0 on E0.pRowID=E1.EDIData0ID Where E0.pRowID='" & strData0RowID & "' "
        strQry &= "         " & Chr(253) & "            "
        strQry &= "Select E0.pRowID As EDI0ID,E3.* from EDIImportFileData3 E3 Inner Join EDIImportFileData1 E1 on E1.pRowID=E3.EDIData1ID " & _
            "Inner Join EDIImportFileData0 E0 on E0.pRowID=E1.EDIData0ID Where E0.pRowID='" & strData0RowID & "' "
        strQry &= "         " & Chr(253) & "            "

        If iWorkType = 3 Then
            strQry &= "Select E0.pRowID As EDI0ID,E4.* from EDIImportFileData4  E4 Inner Join EDIImportFileData1 E1 on E1.pRowID=E4.EDIData1ID " & _
        "Inner Join EDIImportFileData0 E0 on E0.pRowID=E1.EDIData0ID Where E0.pRowID='" & strData0RowID & "' " & _
        " Union " & _
        "Select E0.pRowID As EDI0ID,E4.* from EDIImportFileData4  E4 Inner Join EDIImportFileData2 E2 on E2.pRowID=E4.EDIData2ID " & _
        "Inner Join EDIImportFileData1 E1 on E1.pRowID=E2.EDIData1ID Inner Join EDIImportFileData0 E0 on E0.pRowID=E1.EDIData0ID " & _
        "Where E0.pRowID='" & strData0RowID & "' " & _
        ""
        Else
            strQry &= "Select E0.pRowID As EDI0ID,E4.* from EDIImportFileData4  E4 Inner Join EDIImportFileData1 E1 on E1.pRowID=E4.EDIData1ID " & _
          "Inner Join EDIImportFileData0 E0 on E0.pRowID=E1.EDIData0ID Where E0.pRowID='" & strData0RowID & "' " & _
          " Union " & _
          "Select E0.pRowID As EDI0ID,E4.* from EDIImportFileData4  E4 Inner Join EDIImportFileData3 E3 on E3.pRowID=E4.EDIData3ID " & _
          "Inner Join EDIImportFileData1 E1 on E1.pRowID=E3.EDIData1ID Inner Join EDIImportFileData0 E0 on E0.pRowID=E1.EDIData0ID " & _
          "Where E0.pRowID='" & strData0RowID & "' " & _
          ""
        End If
        dsd = CommonFxn.GetData(strQry)
        If IsNothing(dsd) Then
            Return False
        End If

        'PO Name Checked Start
        'dtchecked = CommonFxn.LoadPOTypes("900011", CommonFxn.User.ID)
        'If dtchecked.Rows.Count < 1 Then
        '    dtchecked = CommonFxn.LoadPOTypes("900011")
        'End If
        'If dtchecked.Rows.Count > 0 Then
        '    dtchecked = dtchecked.Rows(0).Item("OptionID")
        'End If
        'dr = dtchecked.Select(" OptionID='" & dthdr.Rows(0).Item("POType") & "' ")
        'If dr.Length < 1 Then

        'End If
        'PO Name Checked Start


        ' -------------------- Map Header Values -------------------------------------------
        If Not MapAssoHeader("91", dthdr.Rows(0), "CompanyID", "CompanyName", strUpdateQry, 0, iWType:=iWorkType) Then intIsMapped = 0 'Company

        If Not MapAssoHeader("01", dthdr.Rows(0), "CustomerID", "CustomerName", strUpdateQry, 0, iWType:=iWorkType) Then intIsMapped = 0
        If Not MapAssoHeader("02", dthdr.Rows(0), "VendorID", "VendorName", strUpdateQry, 0, iWType:=iWorkType) Then intIsMapped = 0

        If Not MapAssoHeader("02", dthdr.Rows(0), "VendorID2", "VendorID2Name", strUpdateQry, 0, iWType:=iWorkType) Then intIsMapped = 0 'FactoryName
        If Not MapAssoHeader("21", dthdr.Rows(0), "AgentID", "AgentName", strUpdateQry, 0, iWType:=iWorkType) Then intIsMapped = 0 'Agent

        If Not MapCustomerDepartment(dthdr.Rows(0), "DeptID", "DeptName", strUpdateQry, 0, iWType:=iWorkType) Then intIsMapped = 0
        If Not MapAssoAddress("01", dthdr.Rows(0), "ShipToID", "ShipToName", strUpdateQry, 0, iWType:=iWorkType) Then intIsMapped = 0
        If Not MapAssoAddress("01", dthdr.Rows(0), "BillToID", "BillToName", strUpdateQry, 0, iWType:=iWorkType) Then intIsMapped = 0
        If Not MapAssoContact("01", dthdr.Rows(0), "BuyerID", "BuyerName", strUpdateQry, 0, iWType:=iWorkType) AndAlso iWorkType > 1 Then intIsMapped = 0
        If Not MapAssoContact("02", dthdr.Rows(0), "VendorContactID", "VendorContactName", strUpdateQry, 0, iWType:=iWorkType) Then intIsMapped = 0

        If Not MapAssoAddress("01", dthdr.Rows(0), "ForwarderID", "ForwarderName", strUpdateQry, 0, iWType:=iWorkType) Then intIsMapped = 0
        If Not MapAssoContact("01", dthdr.Rows(0), "NotifyID1", "NotifyID1Name", strUpdateQry, 0, iWType:=iWorkType) Then intIsMapped = 0
        If Not MapAssoContact("01", dthdr.Rows(0), "NotifyID2", "NotifyID2Name", strUpdateQry, 0, iWType:=iWorkType) Then intIsMapped = 0

        If Not MapGenDef("180", dthdr.Rows(0), "CurrencyID", "CurrencyName", strUpdateQry, 0, iWType:=iWorkType) Then intIsMapped = 0
        If Not MapGenDef("165", dthdr.Rows(0), "PriceTermID", "PriceTermName", strUpdateQry, 0, iWType:=iWorkType) Then intIsMapped = 0
        If Not MapGenDef("170", dthdr.Rows(0), "PayTermID", "PayTermName", strUpdateQry, 0, iWType:=iWorkType) Then intIsMapped = 0
        If Not MapGenDef("160", dthdr.Rows(0), "ShipmentTermsID", "ShipmentTermsName", strUpdateQry, 0, iWType:=iWorkType) Then intIsMapped = 0

        If Not MapGenDef("350", dthdr.Rows(0), "POLevelID", "POLevelName", strUpdateQry, 0, iWType:=iWorkType) Then intIsMapped = 0
        If Not MapGenDef("005", dthdr.Rows(0), "SeasonID", "SeasonName", strUpdateQry, 0, iWType:=iWorkType) Then intIsMapped = 0

        If Not MapGenDef("450", dthdr.Rows(0), "POCategoryID", "POCategoryName", strUpdateQry, 0, iWType:=iWorkType) Then intIsMapped = 0
        If Not MapGenDef("325", dthdr.Rows(0), "ContainerID", "ContainerName", strUpdateQry, 0, iWType:=iWorkType) Then intIsMapped = 0
        If Not MapGenDef("110", dthdr.Rows(0), "PaymentModeID", "PaymentModeName", strUpdateQry, 0, iWType:=iWorkType) Then intIsMapped = 0


        If Not MapTeam(dthdr.Rows(0), "TeamID", "TeamName", strUpdateQry, 0, iWType:=iWorkType) Then intIsMapped = 0
        If Not MapSubTeam("01", dthdr.Rows(0), "MRID", "MRName", strUpdateQry, 0, iWType:=iWorkType) Then intIsMapped = 0
        If Not MapSubTeam("02", dthdr.Rows(0), "LRID", "LRName", strUpdateQry, 0, iWType:=iWorkType) Then intIsMapped = 0
        If Not MapSubTeam("03", dthdr.Rows(0), "QRID", "QRName", strUpdateQry, 0, iWType:=iWorkType) Then intIsMapped = 0
        If Not MapSubTeam("04", dthdr.Rows(0), "QPAID", "QPAName", strUpdateQry, 0, iWType:=iWorkType) Then intIsMapped = 0

        If Not MapSysData("97", dthdr.Rows(0), "VendorAcceptStatusID", "VendorAcceptStatusDs", strUpdateQry, 0, iWType:=iWorkType) Then intIsMapped = 0

        ' -------------------- ----------------- -------------------------------------------
        ' Verify If PO Exists
        VerifyIfPOExists(dthdr.Rows(0), strUpdateQry)

        ' Load Team Info from Asso, if not mapped from ANY PO of the Customer
        If iWorkType > 0 Then LoadTeamDetail(dthdr.Rows(0), strUpdateQry)

        ' If Buyer PO exist in EDI, but pending - MARK that PO as skipped
        SkipPreviousEDIData(dthdr.Rows(0))

        ' If PO Exists, Load PO Values
        LoadPOValues(dthdr.Rows(0), strUpdateQry)

        ' Load PO Values from ANY PO of the Customer, Vendor, & Department
        LoadPOValues(dthdr.Rows(0), strUpdateQry, True, iWorkType)

        ' Load Customer Defaults
        LoadCustomerValues(dthdr.Rows(0), strUpdateQry)

        ' Load QR, LR from Team Config, if not map in previous steps
        If iWorkType > 0 Then Map_QR_LR(dthdr.Rows(0), strUpdateQry, iWorkType)
        ' ----------------------------------------------------------------------------------

        ' -------------------- Update Header Values ----------------------------------------
        If Trim(strUpdateQry) <> "" Then
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then Return False
            strQry = " Update EDIImportFileData0 set IsMapped0 = " & intIsMapped & ", " & _
                " recDt=getdate(), recUser = '" & CommonFxn.User.ID & "', " & _
                " " & strUpdateQry & " " & _
                " Where pRowID = '" & Trim(dthdr.Rows(0).Item("pRowID")) & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                Return False
            End If
            CommonFxn.ExecuteQuery("Commit Tran")
        End If
        ' ----------------------------------------------------------------------------------



        ' ================== Map PO Item Detail Fields ======================================
        Dim intLoop As Integer
        intIsMapped1 = 1
        For intLoop = 0 To dtdtl.Rows.Count - 1
            If Not MapPOItemDtl_Default(dsd, dthdr.Rows(0), dtdtl.Rows(intLoop), iWorkType) Then Return False
            If dtdtl.Rows(intLoop).Item("IsMapped") = 0 Then intIsMapped1 = 0
        Next
        ' ===================================================================================

        ' -------------- Build string for Fields not Mapped --------------------------------
        AddToMapString(dthdr.Rows(0), "CustomerID", "CustomerName", "Customer", strMappingString, iWork:=iWorkType)
        AddToMapString(dthdr.Rows(0), "VendorID", "VendorName", "Vendor", strMappingString, iWork:=iWorkType)
        AddToMapString(dthdr.Rows(0), "DeptID", "DeptName", "Customer Department", strMappingString, iWork:=iWorkType)
        AddToMapString(dthdr.Rows(0), "ShipToID", "ShipToName", "Ship To", strMappingString, iWork:=iWorkType)
        AddToMapString(dthdr.Rows(0), "BillToID", "BillToName", "Bill To", strMappingString, iWork:=iWorkType)
        If iWorkType > 1 Then AddToMapString(dthdr.Rows(0), "BuyerID", "BuyerName", "Buyer", strMappingString, iWork:=iWorkType)
        AddToMapString(dthdr.Rows(0), "VendorContactID", "VendorContactName", "Vendor Contact", strMappingString, iWork:=iWorkType)

        AddToMapString(dthdr.Rows(0), "CurrencyID", "CurrencyName", "Currency", strMappingString, iWork:=iWorkType)
        AddToMapString(dthdr.Rows(0), "PriceTermID", "PriceTermName", "Price Term", strMappingString, iWork:=iWorkType)
        AddToMapString(dthdr.Rows(0), "PayTermID", "PayTermName", "Payment Term", strMappingString, iWork:=iWorkType)
        AddToMapString(dthdr.Rows(0), "ShipmentTermsID", "ShipmentTermsName", "Shipment Terms", strMappingString, iWork:=iWorkType)

        AddToMapString(dthdr.Rows(0), "POLevelID", "POLevelName", "PO Level", strMappingString, iWork:=iWorkType)
        AddToMapString(dthdr.Rows(0), "SeasonID", "SeasonName", "Season", strMappingString, iWork:=iWorkType)

        AddToMapString(dthdr.Rows(0), "TeamID", "TeamName", "Team", strMappingString, iWork:=iWorkType)
        AddToMapString(dthdr.Rows(0), "MRID", "MRName", "MR", strMappingString, iWork:=iWorkType)
        AddToMapString(dthdr.Rows(0), "LRID", "LRName", "LR", strMappingString, iWork:=iWorkType)
        AddToMapString(dthdr.Rows(0), "QRID", "QRName", "QR", strMappingString, iWork:=iWorkType)
        AddToMapString(dthdr.Rows(0), "QPAID", "QPAName", "QPA", strMappingString, iWork:=iWorkType)

        AddToMapString(dthdr.Rows(0), "VendorAcceptStatusID", "VendorAcceptStatusDs", "Vendor Acceptance Status", strMappingString, iWork:=iWorkType)

        intIsMapped = IIf(Trim(strMappingString) = "", 1, 0)
        If intIsMapped1 <> 1 Then strMappingString &= IIf(Trim(strMappingString) = "", "", ", ") & "Item Details"
        ' ----------------------------------------------------------------------------------

        ' -------------------- Update Mapping Status ---------------------------------------
        strQry = " Update EDIImportFileData0 set " & _
            " IsMapped = " & IIf(intIsMapped = 1 And intIsMapped1 = 1, 1, 0) & ", " & _
            " IsMapped0 = " & intIsMapped & ", " & _
            " IsMapped1 = " & intIsMapped1 & " ," & _
            " MappingString = '" & Replace(Trim(strMappingString), "'", "''") & "', " & _
            " recDt=getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
            " Where pRowID = '" & Trim(dthdr.Rows(0).Item("pRowID")) & "' "
        CommonFxn.ExecuteQuery(strQry)
        ' ----------------------------------------------------------------------------------


        Return True
    End Function
    Public Function MapPOItemDtl_Default(ByVal dsOtherdata As DataSet, ByRef drPOHdr As DataRow, ByRef drPOItem As DataRow, Optional ByVal iWType As Int16 = 0) As Boolean
        Dim intIsMapped As Int16
        Dim strUpdateQry, strMappingString As String
        Dim blnColorWiseStyle As Boolean
        blnColorWiseStyle = CommonFxn.GetOption("900085000")
        intIsMapped = 1 : strUpdateQry = "" : strMappingString = ""

        ' ================== Map PO Item Detail Fields ======================================
        If Not MapPOSKU(drPOHdr, drPOItem, strUpdateQry, 1, iWType:=iWType, InsertIfNotMap:=IIf(iWType = 1, True, False)) Then intIsMapped = 0
        If drPOItem.Item("IsColor") = 1 Then
            If iWType = 1 Then
                If Trim(drPOItem.Item("ColorName")) <> "" Then ' Color mapping optional for FlatWorld
                    If Not MapGenDef("010", drPOItem, "ColorID", "ColorName", strUpdateQry, 1, iWType:=iWType, InsertIfNotMap:=True) Then intIsMapped = 0
                End If
            Else
                If Trim(drPOItem.Item("ColorID").ToString()) = "" And Trim(drPOItem.Item("ColorName")) = "" Then
                    intIsMapped = 0
                Else
                    If Not MapGenDef("010", drPOItem, "ColorID", "ColorName", strUpdateQry, 1, iWType:=iWType) Then intIsMapped = 0
                End If
            End If
        End If
        If Trim(drPOItem.Item("ColorName")) <> "" Then
            If Not MapGenDef("010", drPOItem, "ColorID", "ColorName", strUpdateQry, 1, iWType:=iWType, InsertIfNotMap:=True) Then intIsMapped = 0
        End If
        If Not MapGenDef("010", drPOItem, "ColorID", "ColorName", strUpdateQry, 1, iWType:=iWType) Then intIsMapped = 0
        If Not MapGenDef("050", drPOItem, "UnitID", "UnitName", strUpdateQry, 1, iWType:=iWType) Then intIsMapped = 0
        If Not MapGenDef("175", drPOItem, "ShipModeID", "ShipModeName", strUpdateQry, 1, iWType:=iWType) Then intIsMapped = 0
        If Not MapGenDef("177", drPOItem, "PortofLoadingID", "PortofLoadingName", strUpdateQry, 1, iWType:=iWType) Then intIsMapped = 0
        If Not MapGenDef("177", drPOItem, "PortofDischargeID", "PortofDischargeName", strUpdateQry, 1, iWType:=iWType) Then intIsMapped = 0
        If Not MapGenDef("025", drPOItem, "SizeGroupID", "SizeGroupName", strUpdateQry, 1, iWType:=iWType) Then intIsMapped = 0
        Dim dr(), dr1(), dr2() As DataRow
        Dim strData3Qry, strData2Qry As String : strData3Qry = "" : strData2Qry = ""
        If Trim(drPOItem.Item("SizeGroupID").ToString()) <> "" Then
            dr2 = dsOtherdata.Tables(2).Select("EDIData1ID='" & drPOItem.Item("pRowID") & "'")
            If dr2.Length > 0 Then
                For I = 0 To dr2.Length - 1
                    If Not MapGenDef_SizeMapping(Trim(drPOItem.Item("SizeGroupID").ToString()), dr2(I), "SizeID", "SizeDS") Then intIsMapped = 0
                Next
            End If
        End If


        If Not MapAssoAddress_DTL("01", drPOHdr.Item("CustomerID"), drPOItem, "ConsigneePortID", "ConsigneePortName", strUpdateQry, 1, iWType:=iWType) Then intIsMapped = 0


        If iWType = 1 Or iWType = 2 Then
            'ConsigneePort Start-------------------------------------------------------------------------


            dr = dsOtherdata.Tables(1).Select("EDIData1ID='" & drPOItem.Item("pRowID") & "'")
            If dr.Length > 0 Then
                For I = 0 To dr.Length - 1
                    If Not MapAssoAddress_DTL("01", drPOHdr.Item("CustomerID"), dr(I), "ConsigneePortID", "ConsigneePortName", strData3Qry, 3, iWType:=iWType) Then intIsMapped = 0
                    If Trim(drPOItem.Item("SizeGroupID").ToString()) <> "" Then
                        dr2 = dsOtherdata.Tables(2).Select("EDIData3ID='" & dr(I).Item("pRowID") & "'")
                        If dr2.Length > 0 Then
                            For II = 0 To dr2.Length - 1
                                If Not MapGenDef_SizeMapping(Trim(drPOItem.Item("SizeGroupID").ToString()), dr2(II), "SizeID", "SizeDS") Then intIsMapped = 0
                            Next
                        End If
                    End If
                Next
            End If
            'ConsigneePort End--------------------------------------------------------------------------
            'Color ID  Start
            dr1 = dsOtherdata.Tables(0).Select("EDIData1ID='" & drPOItem.Item("pRowID") & "'")
            If dr1.Length > 0 And drPOItem.Item("IsColor") = 1 Then

                For I = 0 To dr1.Length - 1
                    If Trim(drPOItem.Item("ColorID").ToString()) = "" And Trim(drPOItem.Item("ColorName")) = "" Then
                        intIsMapped = 0
                    Else
                        If Not MapGenDef_DTL("010", dr1(I), "ColorID", "ColorName", strData2Qry, 1) Then intIsMapped = 0
                    End If
                Next
            End If
            'Color ID End
        ElseIf iWType = 3 Then

            'Color ID  Start
            dr1 = dsOtherdata.Tables(0).Select("EDIData1ID='" & drPOItem.Item("pRowID") & "'")
            If dr1.Length > 0 And drPOItem.Item("IsColor") = 1 Then

                For I = 0 To dr1.Length - 1
                    If Trim(drPOItem.Item("ColorID").ToString()) = "" And Trim(drPOItem.Item("ColorName")) = "" Then
                        intIsMapped = 0
                    Else
                        If Not MapGenDef_DTL("010", dr1(I), "ColorID", "ColorName", strData2Qry, 1) Then intIsMapped = 0
                    End If

                    If Trim(drPOItem.Item("SizeGroupID").ToString()) <> "" Then
                        dr2 = dsOtherdata.Tables(2).Select("EDIData2ID='" & dr1(I).Item("pRowID") & "'")
                        If dr2.Length > 0 Then
                            For II = 0 To dr2.Length - 1
                                If Not MapGenDef_SizeMapping(Trim(drPOItem.Item("SizeGroupID").ToString()), dr2(II), "SizeID", "SizeDS") Then intIsMapped = 0
                            Next
                        End If
                    End If

                Next
            End If
            'Color ID End
        End If


        ' Map Item Status
        If LCase(Mid(drPOItem.Item("StatusName"), 1, 3)) = "can" And Val(drPOItem.Item("Status")) <> 50 Then
            drPOItem.Item("Status") = "50"
            strUpdateQry &= IIf(Trim(strUpdateQry) = "", "", ", ") & " Status = '50' "
        End If

        ' Copy Delivery Date
        If IsDBNull(drPOItem.Item("DeliveryDt")) And Not IsDBNull(drPOItem.Item("ConfirmDelDt")) Then
            drPOItem.Item("DeliveryDt") = drPOItem.Item("ConfirmDelDt")
            strUpdateQry &= IIf(Trim(strUpdateQry) = "", "", ", ") _
                & " DeliveryDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(drPOItem.Item("DeliveryDt"), DateFormat), DateFormat) & " "
        End If

        ' Copy Confirmed Delivery Date
        If IsDBNull(drPOItem.Item("ConfirmDelDt")) And Not IsDBNull(drPOItem.Item("DeliveryDt")) Then
            drPOItem.Item("ConfirmDelDt") = drPOItem.Item("DeliveryDt")
            strUpdateQry &= IIf(Trim(strUpdateQry) = "", "", ", ") _
                & " ConfirmDelDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(drPOItem.Item("ConfirmDelDt"), DateFormat), DateFormat) & " "
        End If

        ' Generate Ex-Factory Date
        If IsDBNull(drPOItem.Item("ExFactory")) And Not IsDBNull(drPOItem.Item("ConfirmDelDt")) Then
            drPOItem.Item("ExFactory") = drPOItem.Item("ConfirmDelDt")
            strUpdateQry &= IIf(Trim(strUpdateQry) = "", "", ", ") _
                & " ExFactory = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(drPOItem.Item("ExFactory"), DateFormat), DateFormat) & " "
        End If

        ' Verify If Item Exists in PO
        VerifyIfPOItemExists(drPOHdr, drPOItem, strUpdateQry)
        ' ----------------------------------------------------------------------------------

        ' -------------- Build string for Fields not Mapped --------------------------------
        AddToMapString(drPOItem, "ItemID", "CustomerItemRef", "Item No.", strMappingString, iWork:=iWType)
        ' AddToMapString(drPOItem, "ColorID", "ColorName", "Color", strMappingString)
        If drPOItem.Item("IsColor") = 1 And IsDBNull(drPOItem.Item("ColorID")) Then
            If iWType = 1 AndAlso Trim(drPOItem.Item("ColorName")) = "" Then
                ' do nothing (for FlatWorld)
            Else
                strMappingString &= IIf(Trim(strMappingString) = "", "", ", ") & "Color"
            End If
        End If

        AddToMapString(drPOItem, "UnitID", "UnitName", "Unit", strMappingString, iWork:=iWType)
        AddToMapString(drPOItem, "ShipModeID", "ShipModeName", "Ship Via", strMappingString, iWork:=iWType)
        AddToMapString(drPOItem, "PortofLoadingID", "PortofLoadingName", "Port of Loading", strMappingString, iWork:=iWType)
        AddToMapString(drPOItem, "PortofDischargeID", "PortofDischargeName", "Port of Discharge", strMappingString, iWork:=iWType)

        intIsMapped = IIf(Trim(strMappingString) = "", 1, 0)
        drPOItem.Item("IsMapped") = intIsMapped
        ' ----------------------------------------------------------------------------------

        ' -------------------- Update PO Dtl Values ----------------------------------------

        If Trim(strMappingString) <> Trim(drPOItem.Item("MappingString")) Then strUpdateQry &= IIf(Trim(strUpdateQry) = "", "", ", ") _
                & "MappingString = '" & Replace(Trim(strMappingString), "'", "''") & "' "
        If Trim(strUpdateQry) <> "" Then
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                Return False
            End If
            strQry = " Update EDIImportFileData1 set IsMapped = " & intIsMapped & ", " & _
                " recDt=getdate(), recUser = '" & CommonFxn.User.ID & "', " & _
                " " & strUpdateQry & " " & _
                " Where pRowID = '" & Trim(drPOItem.Item("pRowID")) & "' "

            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                Return False
            End If
            CommonFxn.ExecuteQuery("Commit Tran")
        End If
        ' ----------------------------------------------------------------------------------
        ' ===================================================================================

        Return True
    End Function

    Private Function SizeMapping(ByRef drEDI() As DataRow) As Boolean
        For R = 0 To drEDI.Length - 1

        Next
        Return True
    End Function
    Private Sub Map_QR_LR(ByRef drEDI As DataRow, ByRef strUpQry As String, Optional ByVal iWorkType As Integer = 0)

        ' IF QR, LR not map then pick from team config - top 1
        If IsDBNull(drEDI("TeamID")) Then Exit Sub

        If iWorkType > 0 Then
            If IsDBNull(drEDI("QRID")) OrElse IsDBNull(drEDI("LRID")) Then
                Dim sql = ""
                '-------- Load Applicable Team of the Business Unit --------------------
                sql = " Select sys.SubID As SubTeamType, ISNULL(MIN(td.SubTeamID),'') As SubTeamID " & _
                    " From SysData22 sys " & _
                    " Inner Join TeamDtl td on td.TeamHdrID = '" & Trim(drEDI("TeamID")) & "' And td.UserType = sys.SubID " & _
                    " Inner Join SubTeamHdr sh on sh.pRowID = td.SubTeamID And sh.recEnable = 1 " & _
                    " Left Join userData22 ur on ur.GenID = sys.GenID And ur.MainID = sys.MainID  And ur.SubID = sys.SubID " & _
                    " Where sys.GenID='35' And sys.MainID='00' And sys.Priviledge = 1 " & _
                    "        And ISNULL(ur.numVal1,sys.numVal1)=1 And ISNULL(ur.numVal2,sys.numVal2)=1 " & _
                    " Group by sys.SubID Order by SubTeamType "
                '----------------------------------------------------------------------
                Dim DataSet = CommonFxn.GetData(sql)
                If IsDBNull(drEDI("QRID")) Then
                    sql = GetSubTeamID("03", DataSet.Tables(0))
                    If Trim(sql) <> "" Then
                        drEDI("QRID") = sql
                        strUpQry &= IIf(Trim(strUpQry) = "", "", ", ") & " QRID = '" & Trim(sql) & "' "
                    End If
                End If
                If IsDBNull(drEDI("LRID")) Then
                    sql = GetSubTeamID("02", DataSet.Tables(0))
                    If Trim(sql) <> "" Then
                        drEDI("LRID") = sql
                        strUpQry &= IIf(Trim(strUpQry) = "", "", ", ") & " LRID = '" & Trim(sql) & "' "
                    End If
                End If
            End If
        End If

    End Sub

#End Region

    Public Sub SkipPreviousEDIData(ByRef drEDI As DataRow)
        ' -- Skip All EDI Data imported earlier for the same PO, but pending -----
        strQry = " Update EDIImportFileData0 set recSkipDt = getdate() " & _
            " From EDIImportFileData0 d0 " & _
            " Inner Join EDIUploadFileLog mfl on mfl.pRowID = d0.EDIFileID " & _
            " Where mfl.EDIProfileID = '" & Trim(drEDI.Item("EDIProfileID")) & "' " & _
            "       And d0.BuyerPONo = '" & Replace(Trim(drEDI.Item("BuyerPONo")), "'", "''") & "' " & _
            "       And d0.EDIFileID < '" & Trim(drEDI.Item("EDIFileID")) & "' " & _
            "       And d0.recProcessDt is null and d0.recSkipDt is null"
        CommonFxn.ExecuteQuery(strQry)
        ' ------------------------------------------------------------------------
    End Sub
    Public Sub VerifyIfPOExists(ByRef drEDI As DataRow, ByRef strUpQry As String)
        Dim strMapQry As String
        Dim dsMap0 As DataSet

        ' -- Verify, if Mapped -----------------------------------------------
        If IsDBNull(drEDI.Item("CustomerID")) Then Exit Sub
        If IsDBNull(drEDI.Item("DeptID")) And Trim(drEDI.Item("DeptName")) <> "" Then Exit Sub
        If Not IsDBNull(drEDI.Item("BuyerPOID")) Or Trim(drEDI.Item("BuyerPONo")) = "" Then Exit Sub
        ' --------------------------------------------------------------------

        ' ================== Build Query ====================================================
        ' -- Load PO Data ----------------------------------------------------
        strMapQry = " Select Top 1 fk0.pRowID as MappedID " & _
            " From POHdr fk0 " & _
            " Where fk0.CustomerID = '" & Trim(drEDI.Item("CustomerID")) & "' " & _
            "       And fk0.BuyerPONo = '" & Replace(Trim(drEDI.Item("BuyerPONo")), "'", "''") & "' "
        If Not IsDBNull(drEDI.Item("DeptID")) Then
            strMapQry &= " And fk0.DeptID = '" & Trim(drEDI.Item("DeptID")) & "' "
        End If
        ' --------------------------------------------------------------------
        strMapQry &= " Order by fk0.recDt Desc "
        dsMap0 = CommonFxn.GetData(strMapQry)
        ' ===================================================================================

        If dsMap0.Tables(0).Rows.Count > 0 Then
            drEDI.Item("BuyerPOID") = dsMap0.Tables(0).Rows(0).Item("MappedID")
            strUpQry &= IIf(Trim(strUpQry) = "", "", ", ") _
                & "BuyerPOID = '" & dsMap0.Tables(0).Rows(0).Item("MappedID") & "' "
        End If
    End Sub
    Public Sub LoadPOValues(ByRef drEDI As DataRow, ByRef strUpQry As String, Optional ByVal AnyPO As Boolean = False, Optional ByVal iWorkType As Integer = 0)
        Dim strMapQry As String
        Dim dsMap0 As DataSet

        ' -- Verify, if Mapped -----------------------------------------------
        If AnyPO Then
            If IsDBNull(drEDI.Item("CustomerID")) Or IsDBNull(drEDI.Item("VendorID")) Then Exit Sub
            If IsDBNull(drEDI.Item("DeptID")) And Trim(drEDI.Item("DeptName")) <> "" Then Exit Sub
        Else
            If IsDBNull(drEDI.Item("BuyerPOID")) Then Exit Sub
        End If
        ' --------------------------------------------------------------------

        ' ================== Build Query ====================================================
        ' -- Load PO Data ----------------------------------------------------
        strMapQry = " Select Top 1 pRowID, VendorID, BuyerID, MerchID As VendorContactID, " & _
            " CurrencyID, ShipmentTerms As ShipmentTermsID, " & _
            " PaymentID As PayTermID, PriceTermID, POLevelID, SeasonID, " & _
            " MRTeam As MRID, TeamID, QRID, LRID, QPAID" & _
            " From POHdr " & _
            " Where 1=1 "
        If AnyPO Then
            strMapQry &= " And CustomerID = '" & Trim(drEDI.Item("CustomerID")) & "' "
            strMapQry &= IIf(iWorkType = 0, " And VendorID = '" & Trim(drEDI.Item("VendorID")) & "' ", "")
            If Not IsDBNull(drEDI.Item("DeptID")) Then
                strMapQry &= " And DeptID = '" & Trim(drEDI.Item("DeptID")) & "' "
            End If
        Else
            strMapQry &= " And pRowID = '" & Trim(drEDI.Item("BuyerPOID")) & "' "
        End If
        ' --------------------------------------------------------------------
        strMapQry &= " Order by recDt Desc "
        dsMap0 = CommonFxn.GetData(strMapQry)
        ' ===================================================================================

        ' ================== Set Data =======================================================
        SetValues(drEDI, dsMap0.Tables(0), strUpQry)
        ' ===================================================================================
    End Sub
    Public Function MapPOSKU(ByRef drPO As DataRow, ByRef drPOItem As DataRow, ByRef strUpQry As String, Optional ByVal strEDILevel As Int16 = 0, Optional ByVal iWType As Int16 = 0, Optional ByVal InsertIfNotMap As Boolean = False) As Boolean
        Dim strMapQry, strMapSubQry, strProdRouteID As String
        Dim dsMap0 As DataSet

        ' -- Verify, if Mapped -----------------------------------------------
        If Trim(drPOItem.Item("ItemID").ToString()) <> "" _
            Or (Trim(drPOItem.Item("CustomerItemRef")) = "" _
                    And Trim(drPOItem.Item("CustomerItemDescr")) = "" _
                    And Trim(drPOItem.Item("VendorItemRef")) = "") _
                Then Return True
        If IsDBNull(drPO.Item("CustomerID")) Then Return False
        ' --------------------------------------------------------------------

        ' ================== Build Query ====================================================
        strMapQry = ""
        strProdRouteID = ""
        ' -- Load Previously Mapped Values -----------------------------------
        strMapSubQry = ""
        If Trim(drPOItem.Item("CustomerItemRef")) <> "" Then
            strMapSubQry &= IIf(Trim(strMapSubQry) = "", "", " Or ") & " md0.CustomerItemRef = '" & Replace(Trim(drPOItem.Item("CustomerItemRef")), "'", "''") & "' "
        End If
        'If Trim(drPOItem.Item("CustomerItemDescr")) <> "" Then
        '    strMapSubQry &= IIf(Trim(strMapSubQry) = "", "", " Or ") & " dbo.GetFuzzyDescr(md0.CustomerItemDescr) = dbo.GetFuzzyDescr('" & Replace(Trim(drPOItem.Item("CustomerItemDescr")), "'", "''") & "') "
        'End If
        If Trim(strMapSubQry) <> "" Then
            strMapQry &= " Select md0.ItemID as MappedID, 9 as recType, md0.recDt As Dt " & _
                " From EDIImportFileData" & strEDILevel & " md0 "
            If strEDILevel > 0 Then strMapQry &= " Inner Join EDIImportFileData0 md1 on md1.pRowID = md0.EDIData0ID "
            strMapQry &= " Inner Join EDIUploadFileLog mfl on mfl.pRowID = md" & strEDILevel & ".EDIFileID " & _
                " Where mfl.EDIProfileID = '" & strProfileID & "' And " & _
                " " & IIf(iWType > 0, " RTRIM(LTrim(IsNull(md0.ItemID,'')))<>'' ", " md0.ItemID is not null ") & "" & _
                "       And md1.CustomerID = '" & Trim(drPO.Item("CustomerID")) & "' " & _
                "       And (" & Trim(strMapSubQry) & ") "
            If Not IsDBNull(drPO.Item("DeptID")) Then
                strMapQry &= " And md1.DeptID = '" & Trim(drPO.Item("DeptID")) & "' "
            End If
        End If
        ' --------------------------------------------------------------------

        ' -- Load PO Data ----------------------------------------------------
        strMapSubQry = ""
        If Trim(drPOItem.Item("CustomerItemRef")) <> "" Then
            strMapSubQry &= IIf(Trim(strMapSubQry) = "", "", " Or ") & " fk1.CustomerItemRef = '" & Replace(Trim(drPOItem.Item("CustomerItemRef")), "'", "''") & "' "
        End If
        If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~99")) = 0 Then
            If Trim(drPOItem.Item("VendorItemRef")) <> "" Then
                strMapSubQry &= IIf(Trim(strMapSubQry) = "", "", " Or ") & " fk1.VendorItemRef = '" & Replace(Trim(drPOItem.Item("VendorItemRef")), "'", "''") & "' "
            End If
        End If
        'If Trim(drPOItem.Item("CustomerItemDescr")) <> "" Then
        '    strMapSubQry &= IIf(Trim(strMapSubQry) = "", "", " Or ") & " dbo.GetFuzzyDescr(fk1.CustomerItemDescr) = dbo.GetFuzzyDescr('" & Replace(Trim(drPOItem.Item("CustomerItemDescr")), "'", "''") & "') "
        'End If
        If Trim(strMapSubQry) <> "" Then
            strMapQry &= IIf(Trim(strMapQry) = "", "", " UNION ")
            strMapQry &= " Select ISNULL(fk1.ItemID, fk0.ItemID) as MappedID, 2 as recType, fk0.recDt As Dt " & _
                " From POItemDtl fk0 " & _
                " Inner Join POItemHdr fk1 on fk1.pRowID = fk0.POItemHdrID " & _
                " Inner Join POHdr fk2 on fk2.pRowID = fk1.POID " & _
                " Where fk2.CustomerID = '" & Trim(drPO.Item("CustomerID")) & "' " & _
                "       And (" & Trim(strMapSubQry) & ") "
            If Not IsDBNull(drPO.Item("DeptID")) Then
                strMapQry &= " And fk2.DeptID = '" & Trim(drPO.Item("DeptID")) & "' "
            End If
        End If
        ' --------------------------------------------------------------------

        ' -- Load This PO Data -----------------------------------------------
        If Not IsDBNull(drPO.Item("BuyerPOID")) Then
            strMapSubQry = ""
            If Trim(drPOItem.Item("CustomerItemRef")) <> "" Then
                strMapSubQry &= IIf(Trim(strMapSubQry) = "", "", " Or ") & " fk1.CustomerItemRef = '" & Replace(Trim(drPOItem.Item("CustomerItemRef")), "'", "''") & "' "
            End If
            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~99")) = 0 Then
                If Trim(drPOItem.Item("VendorItemRef")) <> "" Then
                    strMapSubQry &= IIf(Trim(strMapSubQry) = "", "", " Or ") & " fk1.VendorItemRef = '" & Replace(Trim(drPOItem.Item("VendorItemRef")), "'", "''") & "' "
                End If
            End If
            'If Trim(drPOItem.Item("CustomerItemDescr")) <> "" Then
            '    strMapSubQry &= IIf(Trim(strMapSubQry) = "", "", " Or ") & " dbo.GetFuzzyDescr(fk1.CustomerItemDescr) = dbo.GetFuzzyDescr('" & Replace(Trim(drPOItem.Item("CustomerItemDescr")), "'", "''") & "') "
            'End If
            If Trim(strMapSubQry) <> "" Then
                strMapQry &= IIf(Trim(strMapQry) = "", "", " UNION ")
                strMapQry &= " Select ISNULL(fk1.ItemID, fk0.ItemID) as MappedID, 1 as recType, fk0.recDt As Dt " & _
                    " From POItemDtl fk0 " & _
                    " Inner Join POItemHdr fk1 on fk1.pRowID = fk0.POItemHdrID " & _
                    " Inner Join POHdr fk2 on fk2.pRowID = fk1.POID " & _
                    " Where fk2.CustomerID = '" & Trim(drPO.Item("CustomerID")) & "' " & _
                    "       And fk2.pRowID = '" & Trim(drPO.Item("BuyerPOID")) & "' " & _
                    "       And (" & Trim(strMapSubQry) & ") "
                If Not IsDBNull(drPO.Item("DeptID")) Then
                    strMapQry &= " And fk2.DeptID = '" & Trim(drPO.Item("DeptID")) & "' "
                End If
            End If
        End If
        ' --------------------------------------------------------------------

        ' -- Load Sampling Data ----------------------------------------------
        strMapSubQry = ""
        If Trim(drPOItem.Item("CustomerItemRef")) <> "" Then
            strMapSubQry &= IIf(Trim(strMapSubQry) = "", "", " Or ") & " fk0.CustRefNo = '" & Replace(Trim(drPOItem.Item("CustomerItemRef")), "'", "''") & "' "
        End If
        If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~99")) = 0 Then
            If Trim(drPOItem.Item("VendorItemRef")) <> "" Then
                strMapSubQry &= IIf(Trim(strMapSubQry) = "", "", " Or ") & " fk0.VenRefNo = '" & Replace(Trim(drPOItem.Item("VendorItemRef")), "'", "''") & "' "
            End If
        End If
        'If Trim(drPOItem.Item("CustomerItemDescr")) <> "" Then
        '    strMapSubQry &= IIf(Trim(strMapSubQry) = "", "", " Or ") & " dbo.GetFuzzyDescr(fk0.ItemDescr) = dbo.GetFuzzyDescr('" & Replace(Trim(drPOItem.Item("CustomerItemDescr")), "'", "''") & "') "
        'End If
        If Trim(strMapSubQry) <> "" Then
            strMapQry &= IIf(Trim(strMapQry) = "", "", " UNION ")
            strMapQry &= " Select fk0.ItemID, 3 as recType, fk0.recDt As Dt " & _
                " From SampleRqstHdr fk0 " & _
                " Where fk0.CustomerID = '" & Trim(drPO.Item("CustomerID")) & "' And  " & _
                " " & IIf(iWType > 0, " RTRIM(LTrim(IsNull(fk0.ItemID,'')))<>'' ", " fk0.ItemID is not null ") & "" & _
                "       And (" & Trim(strMapSubQry) & ") "
            If Not IsDBNull(drPO.Item("DeptID")) Then
                strMapQry &= " And fk0.CustDeptID = '" & Trim(drPO.Item("DeptID")) & "' "
            End If

        End If
        ' --------------------------------------------------------------------

        ' -- Load Master Data ------------------------------------------------
        strMapSubQry = ""
        If Trim(drPOItem.Item("CustomerItemRef")) <> "" Then
            strMapSubQry &= IIf(Trim(strMapSubQry) = "", "", " Or ") & " fk0.IntroCode = '" & Replace(Trim(drPOItem.Item("CustomerItemRef")), "'", "''") & "' "
        End If
        ' Rule and Policy added by Mohit on 24 Nov 2015 for Indian Inc.
        If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~99")) = 0 Then
            If Trim(drPOItem.Item("VendorItemRef")) <> "" Then
                strMapSubQry &= IIf(Trim(strMapSubQry) = "", "", " Or ") & " fk0.IntroCode = '" & Replace(Trim(drPOItem.Item("VendorItemRef")), "'", "''") & "' "
            End If
        End If
        'If Trim(drPOItem.Item("CustomerItemDescr")) <> "" Then
        '    strMapSubQry &= IIf(Trim(strMapSubQry) = "", "", " Or ") & " dbo.GetFuzzyDescr(fk0.ItemDescr) = dbo.GetFuzzyDescr('" & Replace(Trim(drPOItem.Item("CustomerItemDescr")), "'", "''") & "') "
        'End If
        If Trim(strMapSubQry) <> "" Then
            strMapQry &= IIf(Trim(strMapQry) = "", "", " UNION ")
            strMapQry &= " Select fk0.pRowID as MappedID, 8 as recType, fk0.recDt As Dt " & _
                " From ItemMst fk0 " & _
                " Where (" & Trim(strMapSubQry) & ") "
        End If
        ' --------------------------------------------------------------------
        strMapQry = " Select Top 1 t.MappedID, t.recType, t.Dt From (" & strMapQry & ") t " & _
            " Order by recType Asc, Dt Desc "
        dsMap0 = CommonFxn.GetData(strMapQry)
        ' ===================================================================================

        If dsMap0.Tables(0).Rows.Count > 0 Then
            drPOItem.Item("ItemID") = dsMap0.Tables(0).Rows(0).Item("MappedID")
            strUpQry &= IIf(Trim(strUpQry) = "", "", ", ") _
                & " ItemID = '" & dsMap0.Tables(0).Rows(0).Item("MappedID") & "' "

        ElseIf InsertIfNotMap Then  ' ElseIf Condition added for FlatWorld on 09 Mar'16

            Dim sQry, strItemID, strProdID As String
            sQry = String.Empty : strItemID = String.Empty : strProdID = String.Empty

            If Trim(drPO.Item("ProductID")) <> "" Then
                strProdID = Trim(drPO.Item("ProductID"))
            Else
                ' ---- Get ProductID on the basis of Department code [FlatWorld] ----------------
                If Trim(drPOItem.Item("ProductName")) <> "" Then
                    sQry = "Select ISNULL(pGenRowID,'') As ProductID,ISNULL(numVal2,0)IsColor From GenMst Where GenID = '035' " & _
                    "           And dbo.GetFuzzyDescr(MainDescr) = dbo.GetFuzzyDescr('" & Trim(drPOItem.Item("ProductName")) & "') And recEnable=1"
                Else
                    sQry = "Select ISNULL(gdDept.chrVal1,'') As ProductID,ISNULL(gdProd.numVal2,0) As IsColor " & _
                        " From GenMst gdDept " & _
                        " Left Join GenMst gdProd On gdProd.pGenRowID = ISNULL(gdDept.chrVal1,'') And gdProd.GenID = '035' And gdProd.recEnable = 1 " & _
                        " Where gdDept.GenID = '315' " & _
                        "   And dbo.GetFuzzyDescr(gdDept.MainDescr) = dbo.GetFuzzyDescr('" & Replace(Trim(drPO.Item("DeptName")), "'", "''") & "') And gdDept.recEnable=1"
                End If
                If Trim(drPOItem.Item("ProductionRoute")) <> "" Then
                    sQry = sQry & "select pRowID from TnAMasterRoute where dbo.GetFuzzyDescr(ProdRoute) = dbo.GetFuzzyDescr('" & Trim(drPOItem.Item("ProductionRoute")) & "')"
                End If
                dsMap0 = CommonFxn.GetData(sQry)
                If dsMap0.Tables(0).Rows.Count > 0 Then
                    strProdID = Trim(dsMap0.Tables(0).Rows(0).Item("ProductID"))
                    drPOItem.Item("IsColor") = Val(dsMap0.Tables(0).Rows(0).Item("IsColor"))
                    If dsMap0.Tables.Count > 1 Then
                        strProdRouteID = Trim(dsMap0.Tables(1).Rows(0).Item("pRowID"))
                    Else
                        strProdRouteID = ""
                    End If
                End If
            End If

            If strProdID <> "" Then
                If POFxn.SaveItemMaster(strProdID, Trim(drPOItem.Item("CustomerItemDescr")), Trim(drPOItem.Item("CustomerItemRef")), Trim(drPOItem.Item("SizeGroupID")), strItemID, "", strProdRouteID) Then
                    drPOItem.Item("ItemID") = strItemID
                    strUpQry &= IIf(Trim(strUpQry) = "", "", ", ") _
                & " ItemID = '" & Trim(strItemID) & "' "
                End If
            End If
            ' ------------------------------------------------------------------

        End If
        Return Not IsDBNull(drPOItem.Item("ItemID"))
    End Function
    Public Sub VerifyIfPOItemExists(ByRef drPO As DataRow, ByRef drPOItem As DataRow, ByRef strUpQry As String)
        Dim strMapQry As String
        Dim dsMap0 As DataSet

        ' -- Verify, if PO Exists --------------------------------------------
        If IsDBNull(drPO.Item("BuyerPOID")) Or Not IsDBNull(drPOItem.Item("POItemHdrID")) Then Exit Sub
        If IsDBNull(drPOItem.Item("ColorID")) And Trim(drPOItem.Item("ColorName")) <> "" Then Exit Sub
        ' --------------------------------------------------------------------

        ' ================== Build Query ====================================================
        ' -- Load PO Data ----------------------------------------------------
        strMapQry = " Select fk0.pRowID as MappedID " & _
            " From POItemHdr fk0 " & _
            " Where fk0.POID = '" & Trim(drPO.Item("BuyerPOID")) & "' " & _
            "       And fk0.CustomerItemRef = '" & Replace(Trim(drPOItem.Item("CustomerItemRef")), "'", "''") & "' "
        If Not IsDBNull(drPOItem.Item("ColorID")) Then
            strMapQry &= " And fk0.ColorID = '" & Trim(drPOItem.Item("ColorID")) & "' "
        End If
        ' --------------------------------------------------------------------
        strMapQry &= " Order by pRowID Desc "
        dsMap0 = CommonFxn.GetData(strMapQry)
        ' ===================================================================================

        If dsMap0.Tables(0).Rows.Count > 0 Then
            drPOItem.Item("POItemHdrID") = dsMap0.Tables(0).Rows(0).Item("MappedID")
            strUpQry &= IIf(Trim(strUpQry) = "", "", ", ") _
                & " POItemHdrID = '" & dsMap0.Tables(0).Rows(0).Item("MappedID") & "' "
        End If

    End Sub
    Private Function GetSubTeamID(ByVal str0TeamType As String, ByVal dt0Team As DataTable) As String
        Dim dr0() As DataRow
        dr0 = dt0Team.Select("SubTeamType = '" & str0TeamType & "'")
        If dr0.Length > 0 Then Return dr0(0).Item("SubTeamID")
        Return ""
    End Function
#End Region

#Region " DSR - Mapping Functions "
    Public Function MapDSRHdr(ByVal strData0RowID As String) As Boolean
        Dim dtData0, dtData1 As DataTable
        Dim skipMapping As Boolean = False

        ' ================== Load DSR Data ===================================================
        ' -- Load Invoice Header Details ------------------------------------------
        strQry = " Select ph.EDIType, fl.EDIProfileID, d0.EDIFileID, d0.pRowID, " & _
            " d0.IsMapped, d0.InvID, d0.InvNo, d0.MBL, d0.Container, d0.VendorName, d0.ETD, d0.ETA, d0.VesselName, d0.AWBNo, d0.AWBDate, " & _
            " d0.MappingString, d0.IsMapped, d0.IsMapped0, d0.IsMapped1, ISNULL(d0.InvValue,0) As InvValue " & _
            " From EDI_DSR0 d0 " & _
            " Inner Join EDIUploadFileLog fl on fl.pRowID = d0.EDIFileID " & _
            " Inner Join EDIProfileHdr ph on ph.pRowID = fl.EDIProfileID " & _
            " Where d0.pRowID = '" & strData0RowID & "' And d0.recProcessDt is null And d0.recSkipDt is null "
        ' --------------------------------------------------------------------
        ' -- Load PO Item Details --------------------------------------------
        strQry &= "         " & Chr(253) & "            " & _
            " Select d1.pRowID, d1.ItemID, d1.ItemNo, d1.POID, d1.BuyerPONo, d1.Qty, d1.Price, " & _
            " d1.MappingString, d1.IsMapped " & _
            " From EDI_DSR1 d1 " & _
            " Left Join ItemMst it On it.pRowID = d1.ItemID " & _
            " Where d1.EDIData0ID = '" & strData0RowID & "' "
        ' --------------------------------------------------------------------
        ds = CommonFxn.GetData(strQry)
        If ds.Tables(0).Rows.Count < 1 Then Return False
        dtData0 = ds.Tables(0)
        dtData1 = ds.Tables(1)
        strEDIType = dtData0.Rows(0).Item("EDIType")
        strProfileID = dtData0.Rows(0).Item("EDIProfileID")
        ' ===================================================================================
       
        ' ================== Map PO Header Fields ===========================================
        Dim intIsMapped, intIsMapped1 As Int16
        Dim strUpdateQry, strMappingString As String

        intIsMapped = 1 : strUpdateQry = "" : strMappingString = ""

        ' -------------------- Map Header Values -------------------------------------------
        If Not MapInvoice(dtData0.Rows(0)("InvNo").ToString(), Convert.ToDouble(dtData0.Rows(0)("InvValue")), strUpdateQry) Then
            strMappingString = "Invoice No"
            skipMapping = True
        End If
        ' ----------------------------------------------------------------------------------

        ' -------------------- Update Header Values ----------------------------------------
        If Not skipMapping AndAlso Trim(strUpdateQry) <> "" Then
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then Return False
            strQry = " Update EDI_DSR0 Set IsMapped0 = " & intIsMapped & ", " & _
                " recDt=getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                " " & strUpdateQry & " " & _
                " Where pRowID = '" & Trim(dtData0.Rows(0).Item("pRowID")) & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                Return False
            End If
            CommonFxn.ExecuteQuery("Commit Tran")
        End If
        ' ----------------------------------------------------------------------------------
        ' ===================================================================================

        ' ================== Map PO Item Detail Fields ======================================
        Dim intLoop As Integer
        intIsMapped1 = 1
        If Not skipMapping And strProfileID = "DEL0000019" Then ' For Cost Plus Only
            For intLoop = 0 To dtData1.Rows.Count - 1
                Dim output As String = ""
                If Not MapInvItem(dtData1.Rows(intLoop)("pRowID").ToString()) Then
                    intIsMapped1 = 0
                End If
            Next
        End If
        ' ===================================================================================

        If Not skipMapping Then
            If Not MapInvPack(strData0RowID, strUpdateQry) Then strMappingString &= IIf(Trim(strMappingString) = "", "", ", ") & "Invoice Pack"
        End If

        'If Not skipMapping Then
        If Not MapContainerType(strData0RowID) Then strMappingString &= IIf(Trim(strMappingString) = "", "", ", ") & "Container Type"
        'End If

        ' -------------- Build string for Fields not Mapped --------------------------------
        intIsMapped = IIf(Trim(strMappingString) = "", 1, 0)
        If intIsMapped1 <> 1 Then strMappingString &= IIf(Trim(strMappingString) = "", "", ", ") & "Item Details"

        ' ----------------------------------------------------------------------------------

        ' -------------------- Update Mapping Status ---------------------------------------
        strQry = " Update EDI_DSR0 set " & _
            " IsMapped = " & IIf(intIsMapped = 1 And intIsMapped1 = 1, 1, 0) & ", " & _
            " IsMapped0 = " & intIsMapped & ", " & _
            " IsMapped1 = " & intIsMapped1 & " ," & _
            " MappingString = '" & Replace(Trim(strMappingString), "'", "''") & "', " & _
            " recDt=getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
            " Where pRowID = '" & Trim(dtData0.Rows(0).Item("pRowID")) & "' "
        CommonFxn.ExecuteQuery(strQry)
        ' ----------------------------------------------------------------------------------
        Return intIsMapped = 1
    End Function

    Private Function MapInvoice(ByVal InvNo As String, ByVal InvValue As Double, ByRef strUpdateQry As String) As Boolean
        Dim strMapQry As String
        Dim dsMap0 As DataSet
        If strProfileID = "DEL0000019" Then ' Cost Plus
            strMapQry = "Select Top 1 pRowID, InvDt From InvoiceHdr Where ISNULL(InvRefNo,'') = '" & Trim(InvNo) & "' Order By InvDt Desc"
        Else
            strMapQry = "Select pRowID, InvDt From InvoiceHdr Where ISNULL(InvNo,'') = '" & Trim(InvNo) & "' And vInvoiceValue = " & InvValue & " Order By InvDt Desc"
        End If
        dsMap0 = CommonFxn.GetData(strMapQry)
        If dsMap0 Is Nothing OrElse dsMap0.Tables.Count < 1 OrElse dsMap0.Tables(0).Rows.Count < 1 Then Return False

        strUpdateQry = ", InvID = '" & dsMap0.Tables(0).Rows(0)("pRowID") & "'"
        Return True
    End Function

    Private Function MapInvItem(ByVal d1_pRowID As String) As Boolean
        Dim strMapQry As String
        Dim dsMap1 As DataSet
        strMapQry = "Select Top 1 iDtl.pRowID, POIH.POID, POIH.ItemID " & _
            " From EDI_DSR1 d1 " & _
            " Inner Join EDI_DSR0 d0 On d0.pRowId = d1.EDIData0ID " & _
            " Inner Join InvoiceHdr iHdr On iHdr.pRowID = d0.InvID " & _
            " Inner Join InvoicePODtl iDtl On iDtl.InvHdrID = iHdr.pRowID " & _
            " Inner Join POItemHdr POIH On POIH.pRowID = iDtl.POItemHdrID " & _
            " Inner Join POHdr On POHdr.pRowID = POIH.POID " & _
            " Where 1 = 1 " & _
            " And d1.pRowID = '" & Trim(d1_pRowID) & "' " & _
            " And ((d1.ItemID IS NOT NULL And POIH.ItemID = d1.ItemID) Or POIH.CustomerItemRef = d1.ItemNo) " & _
            " /*And POIH.Qty = d1.Qty*/ " & _
            " And iDtl.ShippedQty = d1.InvQty " & _
            " /*And POIH.Price = d1.Price*/ " & _
            " And iDtl.NetPrice = d1.Price " & _
            " And POHdr.BuyerPONo = d1.BuyerPONo " & _
            " And iHdr.pRowID = ISNULL(d0.InvID,'')"
        dsMap1 = CommonFxn.GetData(strMapQry)
        If dsMap1 Is Nothing OrElse dsMap1.Tables.Count < 1 OrElse dsMap1.Tables(0).Rows.Count < 1 Then Return False

        strMapQry = "Update EDI_DSR1 Set " & _
            " IsMapped = 1, " & _
            " InvoicePODtlID = '" & dsMap1.Tables(0).Rows(0)("pRowID") & "'," & _
            " ItemID = '" & dsMap1.Tables(0).Rows(0)("ItemID") & "'," & _
            " POID = '" & dsMap1.Tables(0).Rows(0)("POID") & "', " & _
            " recDt = getDate(), recUser = '" & CommonFxn.User.ID & "'" & _
            " Where pRowID = '" & Trim(d1_pRowID) & "'"
        CommonFxn.ExecuteQuery(strMapQry)

        Return True
    End Function

    Private Function MapInvPack(ByVal d0_pRowID As String, ByRef strUpdateQry As String) As Boolean
        Dim strMapQry As String
        Dim dsMap1 As DataSet
        strMapQry = "Select Distinct ISNULL(d1.Container,d0.Container) As Container " & _
            " From EDI_DSR0 d0 " & _
            " Left Join EDI_DSR1 d1 On d1.EDIData0ID = d0.pRowId " & _
            " Where d0.pRowID = '" & Trim(d0_pRowID) & "' "
        strMapQry &= "  " & Chr(253) & "   "
        strMapQry &= "Select iPack.pRowID, iPack.EDI_Container " & _
            " From InvoicePack iPack " & _
            " Inner Join InvoiceHdr iHdr On iHdr.pRowID = iPack.InvHdrID " & _
            " Inner Join EDI_DSR0 d0 On d0.InvID = iHdr.pRowID " & _
            " Where d0.pRowID = '" & Trim(d0_pRowID) & "'"
        dsMap1 = CommonFxn.GetData(strMapQry)

        If dsMap1 Is Nothing OrElse dsMap1.Tables.Count < 1 Then Return False

        ' Return [false] if there are less no. of invoice pack entries than total containers
        If dsMap1.Tables(1).Rows.Count < dsMap1.Tables(0).Rows.Count Then Return False

        ' Return [false] if Invoice Pack entry missing
        If dsMap1.Tables(1).Rows.Count < 1 Then Return False

        ' Return true if Container No. updated in Invoice Pack
        If dsMap1.Tables(1).Rows.Count > 1 AndAlso dsMap1.Tables(0).Rows.Count > 1 Then
            Return Not dsMap1.Tables(1).Select("EDI_Container IS NULL Or EDI_Container = ''").Length > 0
        End If

        strMapQry = "Update InvoicePack Set EDI_Container = '" & Trim(dsMap1.Tables(0).Rows(0)("Container")) & "'" & _
            " From InvoicePack iPack " & _
            " Inner Join InvoiceHdr iHdr On iHdr.pRowID = iPack.InvHdrID " & _
            " Inner Join EDI_DSR0 d0 On d0.InvID = iHdr.pRowID " & _
            " Where d0.pRowID = '" & Trim(d0_pRowID) & "'"
        CommonFxn.ExecuteQuery(strMapQry)
        Return True
    End Function

    Private Function MapContainerType(ByVal d0_pRowID As String) As Boolean
        Dim strMapQry, strUpdateQry, EDI_Table As String
        Dim dsMap1, dsCont As DataSet
        Dim mapped As Boolean = True
        strUpdateQry = ""
        EDI_Table = "EDI_DSR1"

        ' ========== Map Container Type via Previously mapped record ==============
        strMapQry = "Select ISNULL(d1.pRowID,d0.pRowID) As pRowID, ISNULL(d1.ContainerType,d0.ContainerType) As ContainerType, ISNULL(d1.pRowID,'') As EDI_DSR1ID " & _
            " From EDI_DSR0 d0 " & _
            " Left Join EDI_DSR1 d1 On d1.EDIData0ID = d0.pRowId " & _
            " Where d0.pRowID = '" & Trim(d0_pRowID) & "' And ISNULL(d1.ContainerTypeID,'') = '' And ISNULL(d0.ContainerTypeID,'') = ''"
        dsMap1 = CommonFxn.GetData(strMapQry)

        If dsMap1 Is Nothing OrElse dsMap1.Tables.Count < 1 Then Return False
        For i = 0 To dsMap1.Tables(0).Rows.Count - 1
            strMapQry = "Select Top 1 ISNULL(d1.ContainerTypeID, d0.ContainerTypeID) As ContainerTypeID " & _
                " From EDI_DSR0 d0 " & _
                " Left Join EDI_DSR1 d1 On d1.EDIData0ID = d0.pRowId " & _
                " Where rtrim(ltrim(ISNULL(d1.ContainerType, d0.ContainerType))) = '" & Trim(dsMap1.Tables(0).Rows(i)("ContainerType")) & "'" & _
                "   And ISNULL(d1.ContainerTypeID, d0.ContainerTypeID) IS NOT NULL " & _
                " Order By d0.recAddDt desc "
            dsCont = CommonFxn.GetData(strMapQry)
            If dsCont Is Nothing OrElse dsCont.Tables.Count < 1 OrElse dsCont.Tables(0).Rows.Count < 1 Then
                mapped = False
            Else
                If Trim(dsMap1.Tables(0).Rows(i)("EDI_DSR1ID")) = "" Then
                    EDI_Table = "EDI_DSR0"
                End If
                strUpdateQry &= " Update " & EDI_Table & " Set ContainerTypeID = '" & Trim(dsCont.Tables(0).Rows(0)(0)) & "'" & _
                    " Where pRowID = '" & Trim(dsMap1.Tables(0).Rows(i)("pRowID")) & "' "
            End If
        Next
        If Not String.IsNullOrEmpty(strUpdateQry) Then
            If CommonFxn.ExecuteQuery(strUpdateQry) < 0 Then Return False
        End If
        strUpdateQry = ""
        If mapped Then Return True

        ' ========== Map Container Type via Masters ===============================
        strMapQry = "Select ISNULL(d1.pRowID,d0.pRowID) As pRowID, ISNULL(d1.ContainerType,d0.ContainerType) As ContainerType, ISNULL(d1.pRowID,'') As EDI_DSR1ID " & _
            " From EDI_DSR0 d0 " & _
            " Left Join EDI_DSR1 d1 On d1.EDIData0ID = d0.pRowId " & _
            " Where d0.pRowID = '" & Trim(d0_pRowID) & "' And ISNULL(d1.ContainerTypeID,'') = '' And ISNULL(d0.ContainerTypeID,'') = ''"
        dsMap1 = CommonFxn.GetData(strMapQry)

        If dsMap1 Is Nothing OrElse dsMap1.Tables.Count < 1 Then Return False
        For i = 0 To dsMap1.Tables(0).Rows.Count - 1
            strMapQry = "Select cont.pGenRowID From GenMst cont " & _
                " Where rtrim(ltrim(cont.MainDescr)) = '" & Trim(dsMap1.Tables(0).Rows(i)("ContainerType")) & "' And cont.GenID = '325' And cont.recEnable = 1"
            dsCont = CommonFxn.GetData(strMapQry)
            If dsCont Is Nothing OrElse dsCont.Tables.Count < 1 OrElse dsCont.Tables(0).Rows.Count < 1 Then
                mapped = False
            Else
                If Trim(dsMap1.Tables(0).Rows(i)("EDI_DSR1ID")) = "" Then
                    EDI_Table = "EDI_DSR0"
                End If
                strUpdateQry &= " Update " & EDI_Table & " Set ContainerTypeID = '" & Trim(dsCont.Tables(0).Rows(0)(0)) & "'" & _
                    " Where pRowID = '" & Trim(dsMap1.Tables(0).Rows(i)("pRowID")) & "' "
            End If
        Next
        If Not String.IsNullOrEmpty(strUpdateQry) Then
            CommonFxn.ExecuteQuery(strUpdateQry)
        End If
        ' =========================================================================

        Return mapped
    End Function

#End Region

#Region " Common Mapping Functions "
    Public Function MapGenDef(ByVal strGenID As String, ByRef drEDI As DataRow, ByVal strEDIIDFld As String, ByVal strEDIDsFld As String, ByRef strUpQry As String, Optional ByVal strEDILevel As Int16 = 0, Optional ByVal strEDIFilter As String = "", Optional ByVal iWType As Int16 = 0, Optional ByVal InsertIfNotMap As Boolean = False) As Boolean
        Dim strMapQry As String
        Dim dsMap0 As DataSet

        ' -- Verify, if Mapped -----------------------------------------------
        If iWType > 0 Then
            If Trim(drEDI.Item(strEDIIDFld).ToString()) <> "" Or Trim(drEDI.Item(strEDIDsFld)) = "" Then Return True
        Else
            If Not IsDBNull(drEDI.Item(strEDIIDFld)) Or Trim(drEDI.Item(strEDIDsFld)) = "" Then Return True
        End If


        'If (Not IsDBNull(drEDI.Item(strEDIIDFld)) And Trim(drEDI.Item(strEDIIDFld).ToString()) <> "") Or Trim(drEDI.Item(strEDIDsFld)) = "" Then Return True
        ' --------------------------------------------------------------------

        ' ================== Build Query ====================================================
        strMapQry = ""
        ' -- Load Previously Mapped Values -----------------------------------
        If Trim(strEDIIDFld) <> "" And Trim(strEDIDsFld) <> "" Then
            strMapQry &= " Select md0." & Trim(strEDIIDFld) & " as MappedID, 0 as recType, md0.recDt As Dt " & _
                " From " & IIf(strEDILevel = 0, strEDIFile0, strEDIFile1) & " md0 "
            If strEDILevel > 0 Then strMapQry &= " Inner Join " & strEDIFile0 & " md1 on md1.pRowID = md0." & IIf(strEDIType = "SR", "SR0RowID", "EDIData0ID") & " "
            strMapQry &= " Inner Join EDIUploadFileLog mfl on mfl.pRowID = md" & strEDILevel & ".EDIFileID " & _
                " Where mfl.EDIProfileID = '" & strProfileID & "' And  " & _
                " " & IIf(iWType > 0, " RTRIM(LTrim(IsNull(md0." & Trim(strEDIIDFld) & ",'')))<>'' ", " md0." & Trim(strEDIIDFld) & " is not null ") & " " & _
                "       And dbo.GetFuzzyDescr(md0." & Trim(strEDIDsFld) & ") " & _
                "                   = dbo.GetFuzzyDescr('" & Replace(Trim(drEDI.Item(strEDIDsFld)), "'", "''") & "')"
            If Trim(strEDIFilter) <> "" Then strMapQry &= " And " & strEDIFilter
        End If
        ' --------------------------------------------------------------------

        ' -- Load Master Data ------------------------------------------------
        strMapQry &= IIf(Trim(strMapQry) = "", "", " UNION ")
        strMapQry &= " Select fk0.pGenRowID as MappedID, 1 as recType, fk0.recDt As Dt " & _
            " From GenMst fk0 " & _
            " Where fk0.GenID = '" & Trim(strGenID) & "' " & _
            "       And ( dbo.GetFuzzyDescr(fk0.MainDescr) " & _
            "                   = dbo.GetFuzzyDescr('" & Replace(Trim(drEDI.Item(strEDIDsFld)), "'", "''") & "') " & _
            "           Or dbo.GetFuzzyDescr(fk0.Abbrv) " & _
            "                   = dbo.GetFuzzyDescr('" & Replace(Trim(drEDI.Item(strEDIDsFld)), "'", "''") & "') " & _
            "           ) "
        ' --------------------------------------------------------------------
        strMapQry = " Select Top 1 t.MappedID, t.recType, t.Dt From (" & strMapQry & ") t " & _
            " Order by recType Asc, Dt Desc "
        dsMap0 = CommonFxn.GetData(strMapQry)
        ' ===================================================================================

        ' ----- Insert If Not Map -----------------------------------------------
        If dsMap0.Tables(0).Rows.Count < 1 AndAlso InsertIfNotMap Then
            Select Case strGenID
                Case "010"
                    dsMap0 = InsertGenDef("010", Trim(drEDI.Item(strEDIDsFld)), "", 1)
            End Select
        End If
        ' -----------------------------------------------------------------------
        If dsMap0.Tables(0).Rows.Count > 0 Then
            drEDI.Item(strEDIIDFld) = dsMap0.Tables(0).Rows(0).Item("MappedID")
            strUpQry &= IIf(Trim(strUpQry) = "", "", ", ") _
                & strEDIIDFld & " = '" & dsMap0.Tables(0).Rows(0).Item("MappedID") & "' "

            If Trim(strEDIIDFld) <> "" And Trim(strEDIDsFld) <> "" Then
                strMapQry = " Update " & IIf(strEDILevel = 0, strEDIFile0, strEDIFile1) & " " & _
                    " Set " & Trim(strEDIIDFld) & " = '" & drEDI.Item(strEDIIDFld) & "' " & _
                    " From " & IIf(strEDILevel = 0, strEDIFile0, strEDIFile1) & " md0 "
                If strEDILevel > 0 Then strMapQry &= " Inner Join " & strEDIFile0 & " md1 on md1.pRowID = md0." & IIf(strEDIType = "SR", "SR0RowID", "EDIData0ID") & " "
                strMapQry &= " Inner Join EDIUploadFileLog mfl on mfl.pRowID = md" & strEDILevel & ".EDIFileID " & _
                    " Where mfl.EDIProfileID = '" & strProfileID & "' And md0." & Trim(strEDIIDFld) & " is null " & _
                    "       And dbo.GetFuzzyDescr(md0." & Trim(strEDIDsFld) & ") " & _
                    "                   = dbo.GetFuzzyDescr('" & Replace(Trim(drEDI.Item(strEDIDsFld)), "'", "''") & "')"
                If Trim(strEDIFilter) <> "" Then strMapQry &= " And " & strEDIFilter
                strMapQry &= " And " & IIf(strEDILevel > 0, "md1", "md0") & ".recProcessDt is null " & _
                    " And " & IIf(strEDILevel > 0, "md1", "md0") & ".recSkipDt is null "
                CommonFxn.ExecuteQuery(strMapQry)
            End If
        End If
        Return Not IsDBNull(drEDI.Item(strEDIIDFld))
    End Function
    Public Function MapAssoHeader(ByVal strAssoType As String, ByRef drEDI As DataRow, ByVal strEDIIDFld As String, ByVal strEDIDsFld As String, ByRef strUpQry As String, Optional ByVal strEDILevel As Int16 = 0, Optional ByVal iWType As Int16 = 0) As Boolean
        Dim strMapQry As String
        Dim dsMap0 As DataSet

        ' -- Verify, if Mapped -----------------------------------------------
        If iWType > 0 Then
            If Trim(drEDI.Item(strEDIIDFld).ToString()) <> "" Or Trim(drEDI.Item(strEDIDsFld)) = "" Then Return True
        Else
            If Not IsDBNull(drEDI.Item(strEDIIDFld)) Or Trim(drEDI.Item(strEDIDsFld)) = "" Then Return True
        End If
        ' --------------------------------------------------------------------

        ' ================== Build Query ====================================================
        strMapQry = ""
        ' -- Load Previously Mapped Values -----------------------------------
        If Trim(strEDIIDFld) <> "" And Trim(strEDIDsFld) <> "" Then
            strMapQry &= " Select md0." & Trim(strEDIIDFld) & " as MappedID, 0 as recType, md0.recDt As Dt " & _
                " From " & IIf(strEDILevel = 0, strEDIFile0, strEDIFile1) & " md0 "
            If strEDILevel > 0 Then strMapQry &= " Inner Join " & strEDIFile0 & " md1 on md1.pRowID = md0.EDIData0ID "
            strMapQry &= " Inner Join EDIUploadFileLog mfl on mfl.pRowID = md" & strEDILevel & ".EDIFileID " & _
                " Inner Join AssoHeader ah On ah.pRowID = md0." & Trim(strEDIIDFld) & " And ah.recEnable = 1 " & _
                " Where mfl.EDIProfileID = '" & strProfileID & "' And  " & _
                " " & IIf(iWType > 0, "  RTRIM(LTrim(IsNull(md0." & Trim(strEDIIDFld) & ",'')))<>'' ", "  md0." & Trim(strEDIIDFld) & " is not null ") & " " & _
                "       And dbo.GetFuzzyDescr(md0." & Trim(strEDIDsFld) & ") " & _
                "                   = dbo.GetFuzzyDescr('" & Replace(Trim(drEDI.Item(strEDIDsFld)), "'", "''") & "')"
        End If
        ' md0." & Trim(strEDIIDFld) & " is not null ------OlD Query
        ' --------------------------------------------------------------------

        ' -- Load Master Data ------------------------------------------------
        strMapQry &= IIf(Trim(strMapQry) = "", "", " UNION ")
        strMapQry &= " Select fk0.pRowID as MappedID, 1 as recType, fk0.recDt As Dt " & _
            " From AssoHeader fk0 " & _
            " Where fk0.recEnable = 1 And fk0.AssociateTypeID = '" & Trim(strAssoType) & "' " & _
            "       And ( dbo.GetFuzzyDescr(fk0.Name) " & _
            "                   = dbo.GetFuzzyDescr('" & Replace(Trim(drEDI.Item(strEDIDsFld)), "'", "''") & "') " & _
            "           Or dbo.GetFuzzyDescr(fk0.DisplayName) " & _
            "                   = dbo.GetFuzzyDescr('" & Replace(Trim(drEDI.Item(strEDIDsFld)), "'", "''") & "') " & _
            "           ) "
        ' --------------------------------------------------------------------
        strMapQry = " Select Top 1 t.MappedID, t.recType, t.Dt From (" & strMapQry & ") t " & _
            " Order by recType Asc, Dt Desc "
        dsMap0 = CommonFxn.GetData(strMapQry)
        ' ===================================================================================

        If dsMap0.Tables(0).Rows.Count > 0 Then
            drEDI.Item(strEDIIDFld) = dsMap0.Tables(0).Rows(0).Item("MappedID")
            strUpQry &= IIf(Trim(strUpQry) = "", "", ", ") _
                & strEDIIDFld & " = '" & dsMap0.Tables(0).Rows(0).Item("MappedID") & "' "

            If Trim(strEDIIDFld) <> "" And Trim(strEDIDsFld) <> "" Then
                strMapQry = " Update " & IIf(strEDILevel = 0, strEDIFile0, strEDIFile1) & " " & _
                    " Set " & Trim(strEDIIDFld) & " = '" & drEDI.Item(strEDIIDFld) & "' " & _
                    " From " & IIf(strEDILevel = 0, strEDIFile0, strEDIFile1) & " md0 "
                If strEDILevel > 0 Then strMapQry &= " Inner Join " & strEDIFile0 & " md1 on md1.pRowID = md0." & IIf(strEDIType = "SR", "SR0RowID", "EDIData0ID") & " "
                strMapQry &= " Inner Join EDIUploadFileLog mfl on mfl.pRowID = md" & strEDILevel & ".EDIFileID " & _
                    " Where mfl.EDIProfileID = '" & strProfileID & "' And md0." & Trim(strEDIIDFld) & " is null " & _
                    "       And dbo.GetFuzzyDescr(md0." & Trim(strEDIDsFld) & ") " & _
                    "                   = dbo.GetFuzzyDescr('" & Replace(Trim(drEDI.Item(strEDIDsFld)), "'", "''") & "')"
                'If Trim(strEDIFilter) <> "" Then strMapQry &= " And " & strEDIFilter
                strMapQry &= " And " & IIf(strEDILevel > 0, "md1", "md0") & ".recProcessDt is null " & _
                    " And " & IIf(strEDILevel > 0, "md1", "md0") & ".recSkipDt is null "
                CommonFxn.ExecuteQuery(strMapQry)
            End If

        End If
        Return Not IsDBNull(drEDI.Item(strEDIIDFld))
    End Function
    Public Function MapAssoContact(ByVal strAssoType As String, ByRef drEDI As DataRow, ByVal strEDIIDFld As String, ByVal strEDIDsFld As String, ByRef strUpQry As String, Optional ByVal strEDILevel As Int16 = 0, Optional ByVal iWType As Int16 = 0) As Boolean
        Dim strMapQry, strParentIDFld As String
        Dim dsMap0 As DataSet

        ' -- Verify, if Mapped -----------------------------------------------
        If iWType > 0 Then
            If Trim(drEDI.Item(strEDIIDFld).ToString()) <> "" Or Trim(drEDI.Item(strEDIDsFld)) = "" Then Return True
        Else
            If Not IsDBNull(drEDI.Item(strEDIIDFld)) Or Trim(drEDI.Item(strEDIDsFld)) = "" Then Return True
        End If
        ' --------------------------------------------------------------------

        ' -- Parse Asso ID ---------------------------------------------------
        If strAssoType = "02" Then
            strParentIDFld = "VendorID"
        ElseIf strAssoType = "01" Then
            strParentIDFld = "CustomerID"
        Else
            Return False
        End If
        If IsDBNull(drEDI.Item(strParentIDFld)) Then Return False
        ' --------------------------------------------------------------------

        ' ================== Build Query ====================================================
        strMapQry = ""
        ' -- Load Previously Mapped Values -----------------------------------
        If Trim(strEDIIDFld) <> "" And Trim(strEDIDsFld) <> "" Then
            strMapQry &= " Select md0." & Trim(strEDIIDFld) & " as MappedID, 0 as recType, md0.recDt As Dt " & _
                " From EDIImportFileData" & strEDILevel & " md0 "
            If strEDILevel > 0 Then strMapQry &= " Inner Join EDIImportFileData0 md1 on md1.pRowID = md0.EDIData0ID "
            strMapQry &= " Inner Join EDIUploadFileLog mfl on mfl.pRowID = md" & strEDILevel & ".EDIFileID " & _
                " Where mfl.EDIProfileID = '" & strProfileID & "' And  " & _
                " " & IIf(iWType > 0, " RTRIM(LTrim(IsNull(md0." & Trim(strEDIIDFld) & ",'')))<>'' ", " md0." & Trim(strEDIIDFld) & " is not null ") & " " & _
                "       And " & strParentIDFld & " = '" & Trim(drEDI.Item(strParentIDFld)) & "' " & _
                "       And dbo.GetFuzzyDescr(md0." & Trim(strEDIDsFld) & ") " & _
                "                   = dbo.GetFuzzyDescr('" & Replace(Trim(drEDI.Item(strEDIDsFld)), "'", "''") & "')"
        End If
        'Old Before Change md0." & Trim(strEDIIDFld) & " is not null
        ' --------------------------------------------------------------------

        ' -- Load Master Data ------------------------------------------------
        strMapQry &= IIf(Trim(strMapQry) = "", "", " UNION ")
        strMapQry &= " Select fk0.pRowID as MappedID, 1 as recType, fk0.recDt As Dt " & _
            " From AssoContact fk0 " & _
            " Where fk0.AssoMainID = '" & Trim(strAssoType) & "' " & _
            "       And fk0.AssoID = '" & Trim(drEDI.Item(strParentIDFld)) & "' " & _
            "       And ( dbo.GetFuzzyDescr(fk0.Name) " & _
            "                   = dbo.GetFuzzyDescr('" & Replace(Trim(drEDI.Item(strEDIDsFld)), "'", "''") & "') " & _
            "           Or dbo.GetFuzzyDescr(fk0.DisplayName) " & _
            "                   = dbo.GetFuzzyDescr('" & Replace(Trim(drEDI.Item(strEDIDsFld)), "'", "''") & "') " & _
            "           ) "
        ' --------------------------------------------------------------------
        strMapQry = " Select Top 1 t.MappedID, t.recType, t.Dt From (" & strMapQry & ") t " & _
            " Order by recType Asc, Dt Desc "
        dsMap0 = CommonFxn.GetData(strMapQry)
        ' ===================================================================================


        If dsMap0.Tables(0).Rows.Count > 0 Then
            drEDI.Item(strEDIIDFld) = dsMap0.Tables(0).Rows(0).Item("MappedID")
            strUpQry &= IIf(Trim(strUpQry) = "", "", ", ") _
                & strEDIIDFld & " = '" & dsMap0.Tables(0).Rows(0).Item("MappedID") & "' "

            If Trim(strEDIIDFld) <> "" And Trim(strEDIDsFld) <> "" Then
                strMapQry = " Update " & IIf(strEDILevel = 0, strEDIFile0, strEDIFile1) & " " & _
                    " Set " & Trim(strEDIIDFld) & " = '" & drEDI.Item(strEDIIDFld) & "' " & _
                    " From " & IIf(strEDILevel = 0, strEDIFile0, strEDIFile1) & " md0 "
                If strEDILevel > 0 Then strMapQry &= " Inner Join " & strEDIFile0 & " md1 on md1.pRowID = md0." & IIf(strEDIType = "SR", "SR0RowID", "EDIData0ID") & " "
                strMapQry &= " Inner Join EDIUploadFileLog mfl on mfl.pRowID = md" & strEDILevel & ".EDIFileID " & _
                    " Where mfl.EDIProfileID = '" & strProfileID & "' And md0." & Trim(strEDIIDFld) & " is null " & _
                    "       And dbo.GetFuzzyDescr(md0." & Trim(strEDIDsFld) & ") " & _
                    "                   = dbo.GetFuzzyDescr('" & Replace(Trim(drEDI.Item(strEDIDsFld)), "'", "''") & "')"
                ' If Trim(strEDIFilter) <> "" Then strMapQry &= " And " & strEDIFilter
                strMapQry &= " And " & IIf(strEDILevel > 0, "md1", "md0") & ".recProcessDt is null " & _
                    " And " & IIf(strEDILevel > 0, "md1", "md0") & ".recSkipDt is null "
                CommonFxn.ExecuteQuery(strMapQry)
            End If
        End If
        Return Not IsDBNull(drEDI.Item(strEDIIDFld))
    End Function
    Public Function MapAssoAddress(ByVal strAssoType As String, ByRef drEDI As DataRow, ByVal strEDIIDFld As String, ByVal strEDIDsFld As String, ByRef strUpQry As String, Optional ByVal strEDILevel As Int16 = 0, Optional ByVal iWType As Int16 = 0) As Boolean
        Dim strMapQry, strParentIDFld As String
        Dim dsMap0 As DataSet

        ' -- Verify, if Mapped -----------------------------------------------
        If iWType > 0 Then
            If Trim(drEDI.Item(strEDIIDFld).ToString()) <> "" Or Trim(drEDI.Item(strEDIDsFld)) = "" Then Return True
        Else
            If Not IsDBNull(drEDI.Item(strEDIIDFld)) Or Trim(drEDI.Item(strEDIDsFld)) = "" Then Return True
        End If

        ' --------------------------------------------------------------------

        ' -- Parse Asso ID ---------------------------------------------------
        If strAssoType = "02" Then
            strParentIDFld = "VendorID"
        ElseIf strAssoType = "01" Then
            strParentIDFld = "CustomerID"
        Else
            Return False
        End If
        If IsDBNull(drEDI.Item(strParentIDFld)) Then Return False
        ' --------------------------------------------------------------------

        ' ================== Build Query ====================================================
        strMapQry = ""
        ' -- Load Previously Mapped Values -----------------------------------
        If Trim(strEDIIDFld) <> "" And Trim(strEDIDsFld) <> "" Then
            strMapQry &= " Select md0." & Trim(strEDIIDFld) & " as MappedID, 0 as recType, md0.recDt As Dt " & _
                " From EDIImportFileData" & strEDILevel & " md0 "
            If strEDILevel > 0 Then strMapQry &= " Inner Join EDIImportFileData0 md1 on md1.pRowID = md0.EDIData0ID "
            strMapQry &= " Inner Join EDIUploadFileLog mfl on mfl.pRowID = md" & strEDILevel & ".EDIFileID " & _
                " Where mfl.EDIProfileID = '" & strProfileID & "' And  " & _
                " " & IIf(iWType > 0, " RTRIM(LTrim(IsNull(md0." & Trim(strEDIIDFld) & ",'')))<>'' ", " md0." & Trim(strEDIIDFld) & " is not null  ") & " " & _
                "       And " & strParentIDFld & " = '" & Trim(drEDI.Item(strParentIDFld)) & "' " & _
                "       And dbo.GetFuzzyDescr(md0." & Trim(strEDIDsFld) & ") " & _
                "                   = dbo.GetFuzzyDescr('" & Replace(Trim(drEDI.Item(strEDIDsFld)), "'", "''") & "')"
        End If
        ' --------------------------------------------------------------------
        'OLD DATAT md0." & Trim(strEDIIDFld) & " is not null 
        ' -- Load Master Data ------------------------------------------------
        strMapQry &= IIf(Trim(strMapQry) = "", "", " UNION ")
        strMapQry &= " Select fk0.pRowID as MappedID, 1 as recType, fk0.recDt As Dt " & _
            " From AssoAddress fk0 " & _
            " Where fk0.AssoMainID = '" & Trim(strAssoType) & "' " & _
            "       And fk0.AssoID = '" & Trim(drEDI.Item(strParentIDFld)) & "' " & _
            "       And ( dbo.GetFuzzyDescr(fk0.Name) " & _
            "                   = dbo.GetFuzzyDescr('" & Replace(Trim(drEDI.Item(strEDIDsFld)), "'", "''") & "') " & _
            "           Or dbo.GetFuzzyDescr(fk0.DisplayName) " & _
            "                   = dbo.GetFuzzyDescr('" & Replace(Trim(drEDI.Item(strEDIDsFld)), "'", "''") & "') " & _
            "           ) "
        ' --------------------------------------------------------------------
        strMapQry = " Select Top 1 t.MappedID, t.recType, t.Dt From (" & strMapQry & ") t " & _
            " Order by recType Asc, Dt Desc "
        dsMap0 = CommonFxn.GetData(strMapQry)
        ' ===================================================================================


        If dsMap0.Tables(0).Rows.Count > 0 Then
            drEDI.Item(strEDIIDFld) = dsMap0.Tables(0).Rows(0).Item("MappedID")
            strUpQry &= IIf(Trim(strUpQry) = "", "", ", ") _
                & strEDIIDFld & " = '" & dsMap0.Tables(0).Rows(0).Item("MappedID") & "' "

            If Trim(strEDIIDFld) <> "" And Trim(strEDIDsFld) <> "" Then
                strMapQry = " Update " & IIf(strEDILevel = 0, strEDIFile0, strEDIFile1) & " " & _
                    " Set " & Trim(strEDIIDFld) & " = '" & drEDI.Item(strEDIIDFld) & "' " & _
                    " From " & IIf(strEDILevel = 0, strEDIFile0, strEDIFile1) & " md0 "
                If strEDILevel > 0 Then strMapQry &= " Inner Join " & strEDIFile0 & " md1 on md1.pRowID = md0." & IIf(strEDIType = "SR", "SR0RowID", "EDIData0ID") & " "
                strMapQry &= " Inner Join EDIUploadFileLog mfl on mfl.pRowID = md" & strEDILevel & ".EDIFileID " & _
                    " Where mfl.EDIProfileID = '" & strProfileID & "' And md0." & Trim(strEDIIDFld) & " is null " & _
                    "       And dbo.GetFuzzyDescr(md0." & Trim(strEDIDsFld) & ") " & _
                    "                   = dbo.GetFuzzyDescr('" & Replace(Trim(drEDI.Item(strEDIDsFld)), "'", "''") & "')"
                'If Trim(strEDIFilter) <> "" Then strMapQry &= " And " & strEDIFilter
                strMapQry &= " And " & IIf(strEDILevel > 0, "md1", "md0") & ".recProcessDt is null " & _
                    " And " & IIf(strEDILevel > 0, "md1", "md0") & ".recSkipDt is null "
                CommonFxn.ExecuteQuery(strMapQry)
            End If
        End If
        Return Not IsDBNull(drEDI.Item(strEDIIDFld))
    End Function

    Public Function MapAssoAddress_DTL(ByVal strAssoType As String, ByVal sCustomerOrVendorID As String, ByRef drEDI As DataRow, ByVal strEDIIDFld As String, ByVal strEDIDsFld As String, ByRef strUpQry As String, Optional ByVal strEDILevel As Int16 = 1, Optional ByVal iWType As Int16 = 0) As Boolean
        Dim strMapQry, strParentIDFld As String
        Dim dsMap0 As DataSet

        ' -- Verify, if Mapped -----------------------------------------------
        If iWType > 0 Then
            If Trim(drEDI.Item(strEDIIDFld).ToString()) <> "" Or Trim(drEDI.Item(strEDIDsFld)) = "" Then Return True
        Else
            If Not IsDBNull(drEDI.Item(strEDIIDFld)) Or Trim(drEDI.Item(strEDIDsFld)) = "" Then Return True
        End If

        ' --------------------------------------------------------------------

        ' -- Parse Asso ID ---------------------------------------------------
        If strAssoType = "02" Then
            strParentIDFld = "VendorID"
        ElseIf strAssoType = "01" Then
            strParentIDFld = "CustomerID"
        Else
            Return False
        End If
        If IsDBNull(sCustomerOrVendorID) Then Return False
        If Trim(sCustomerOrVendorID) = "" Then Return False
        ' --------------------------------------------------------------------

        ' ================== Build Query ====================================================
        ' -- Load Master Data ------------------------------------------------
        strMapQry = " Select fk0.pRowID as MappedID, 1 as recType, fk0.recDt As Dt " & _
            " From AssoAddress fk0 " & _
            " Where fk0.AssoMainID = '" & Trim(strAssoType) & "' " & _
            "       And fk0.AssoID = '" & Trim(sCustomerOrVendorID) & "' " & _
            "       And ( dbo.GetFuzzyDescr(fk0.Name) " & _
            "                   = dbo.GetFuzzyDescr('" & Replace(Trim(drEDI.Item(strEDIDsFld)), "'", "''") & "') " & _
            "           Or dbo.GetFuzzyDescr(fk0.DisplayName) " & _
            "                   = dbo.GetFuzzyDescr('" & Replace(Trim(drEDI.Item(strEDIDsFld)), "'", "''") & "') " & _
            "           ) "
        ' --------------------------------------------------------------------
        strMapQry = " Select Top 1 t.MappedID, t.recType, t.Dt From (" & strMapQry & ") t " & _
            " Order by recType Asc, Dt Desc "
        dsMap0 = CommonFxn.GetData(strMapQry)
        ' ===================================================================================


        If dsMap0.Tables(0).Rows.Count > 0 Then
            drEDI.Item(strEDIIDFld) = dsMap0.Tables(0).Rows(0).Item("MappedID")
            strUpQry &= IIf(Trim(strUpQry) = "", "", ", ") _
                & strEDIIDFld & " = '" & dsMap0.Tables(0).Rows(0).Item("MappedID") & "' "


            If Trim(strEDIIDFld) <> "" And Trim(strEDIDsFld) <> "" Then
                If strEDILevel > 1 Then
                    strMapQry = "Update EDIImportFileData3 " & _
                       " Set " & Trim(strEDIIDFld) & " = '" & drEDI.Item(strEDIIDFld) & "' " & _
                       " Where  pRowID='" & drEDI.Item("pRowID") & "' "
                Else
                    strMapQry = " Update " & IIf(strEDILevel = 0, strEDIFile0, strEDIFile1) & " " & _
                    " Set " & Trim(strEDIIDFld) & " = '" & drEDI.Item(strEDIIDFld) & "' " & _
                    " From " & IIf(strEDILevel = 0, strEDIFile0, strEDIFile1) & " md0 "
                    If strEDILevel > 0 Then strMapQry &= " Inner Join " & strEDIFile0 & " md1 on md1.pRowID = md0." & IIf(strEDIType = "SR", "SR0RowID", "EDIData0ID") & " "
                    strMapQry &= " Inner Join EDIUploadFileLog mfl on mfl.pRowID = md" & strEDILevel & ".EDIFileID " & _
                        " Where mfl.EDIProfileID = '" & strProfileID & "' And md0." & Trim(strEDIIDFld) & " is null " & _
                        "       And dbo.GetFuzzyDescr(md0." & Trim(strEDIDsFld) & ") " & _
                        "                   = dbo.GetFuzzyDescr('" & Replace(Trim(drEDI.Item(strEDIDsFld)), "'", "''") & "')"
                    strMapQry &= " And " & IIf(strEDILevel > 0, "md1", "md0") & ".recProcessDt is null " & _
                     " And " & IIf(strEDILevel > 0, "md1", "md0") & ".recSkipDt is null "
                End If
               
                CommonFxn.ExecuteQuery(strMapQry)
                
            End If
        End If
        Return Not IsDBNull(drEDI.Item(strEDIIDFld))
    End Function
    Public Function MapGenDef_DTL(ByVal strGenID As String, ByRef drEDI As DataRow, ByVal strEDIIDFld As String, ByVal strEDIDsFld As String, ByRef strUpQry As String, Optional ByVal strEDILevel As Int16 = 0, Optional ByVal strEDIFilter As String = "", Optional ByVal iWType As Int16 = 0) As Boolean
        Dim strMapQry As String
        Dim dsMap0 As DataSet

        ' -- Verify, if Mapped -----------------------------------------------
        If iWType > 0 Then
            If Trim(drEDI.Item(strEDIIDFld).ToString()) <> "" Or Trim(drEDI.Item(strEDIDsFld)) = "" Then Return True
        Else
            If Not IsDBNull(drEDI.Item(strEDIIDFld)) Or Trim(drEDI.Item(strEDIDsFld)) = "" Then Return True
        End If

        ' ================== Build Query ====================================================
        strMapQry = ""
       
        ' --------------------------------------------------------------------

        ' -- Load Master Data ------------------------------------------------
        strMapQry &= " Select fk0.pGenRowID as MappedID, 1 as recType, fk0.recDt As Dt " & _
            " From GenMst fk0 " & _
            " Where fk0.GenID = '" & Trim(strGenID) & "' " & _
            "       And ( dbo.GetFuzzyDescr(fk0.MainDescr) " & _
            "                   = dbo.GetFuzzyDescr('" & Replace(Trim(drEDI.Item(strEDIDsFld)), "'", "''") & "') " & _
            "           Or dbo.GetFuzzyDescr(fk0.Abbrv) " & _
            "                   = dbo.GetFuzzyDescr('" & Replace(Trim(drEDI.Item(strEDIDsFld)), "'", "''") & "') " & _
            "           ) "
        ' --------------------------------------------------------------------
        strMapQry = " Select Top 1 t.MappedID, t.recType, t.Dt From (" & strMapQry & ") t " & _
            " Order by recType Asc, Dt Desc "
        dsMap0 = CommonFxn.GetData(strMapQry)
        ' ===================================================================================


        If dsMap0.Tables(0).Rows.Count > 0 Then
            drEDI.Item(strEDIIDFld) = dsMap0.Tables(0).Rows(0).Item("MappedID")
            strUpQry &= IIf(Trim(strUpQry) = "", "", ", ") _
                & strEDIIDFld & " = '" & dsMap0.Tables(0).Rows(0).Item("MappedID") & "' "

            If Trim(strEDIIDFld) <> "" And Trim(strEDIDsFld) <> "" Then
                strMapQry = "Update EDIImportFileData2 Set ColorID='" & dsMap0.Tables(0).Rows(0).Item("MappedID") & "' Where pRowID='" & drEDI.Item("pRowID") & "' "
                CommonFxn.ExecuteQuery(strMapQry)
            End If
        End If
        Return Not IsDBNull(drEDI.Item(strEDIIDFld))
    End Function
    Public Function MapSysData(ByVal strGenID As String, ByRef drEDI As DataRow, ByVal strEDIIDFld As String, ByVal strEDIDsFld As String, ByRef strUpQry As String, Optional ByVal strEDILevel As Int16 = 0, Optional ByVal strEDIFilter As String = "", Optional ByVal iWType As Int16 = 0) As Boolean
        Dim strMapQry As String
        Dim dsMap0 As DataSet

        ' -- Verify, if Mapped -----------------------------------------------
        If iWType > 0 Then
            If Trim(drEDI.Item(strEDIIDFld).ToString()) <> "" Or Trim(drEDI.Item(strEDIDsFld)) = "" Then Return True
        Else
            If Not IsDBNull(drEDI.Item(strEDIIDFld)) Or Trim(drEDI.Item(strEDIDsFld)) = "" Then Return True
        End If

        ' ================== Build Query ====================================================
        strMapQry = ""

        ' --------------------------------------------------------------------

        ' -- Load Master Data ------------------------------------------------
        strMapQry &= " Select fk0.MainID as MappedID, 1 as recType, getDate() As Dt " & _
            " From SysData22 fk0 " & _
            " Where fk0.GenID = '" & Trim(strGenID) & "' " & _
            "       And ( dbo.GetFuzzyDescr(fk0.MainDescr) " & _
            "                   = dbo.GetFuzzyDescr('" & Replace(Trim(drEDI.Item(strEDIDsFld)), "'", "''") & "') " & _
            "           ) "
        ' --------------------------------------------------------------------
        strMapQry = " Select Top 1 t.MappedID, t.recType, t.Dt From (" & strMapQry & ") t " & _
            " Order by recType Asc, Dt Desc "
        dsMap0 = CommonFxn.GetData(strMapQry)
        ' ===================================================================================


        If dsMap0.Tables(0).Rows.Count > 0 Then
            drEDI.Item(strEDIIDFld) = dsMap0.Tables(0).Rows(0).Item("MappedID")
            strUpQry &= IIf(Trim(strUpQry) = "", "", ", ") _
                & strEDIIDFld & " = '" & dsMap0.Tables(0).Rows(0).Item("MappedID") & "' "

            If Trim(strEDIIDFld) <> "" And Trim(strEDIDsFld) <> "" Then
                strMapQry = "Update EDIImportFileData0 Set " & strEDIIDFld & "='" & dsMap0.Tables(0).Rows(0).Item("MappedID") & "' Where pRowID='" & drEDI.Item("pRowID") & "' "
                CommonFxn.ExecuteQuery(strMapQry)
            End If
        End If
        Return Not IsDBNull(drEDI.Item(strEDIIDFld))
    End Function
    Public Function MapGenDef_SizeMapping(ByVal SizeGroupID As String, ByRef drEDI As DataRow, ByVal strEDIIDFld As String, ByVal strEDIDsFld As String) As Boolean
        Dim strMapQry As String
        Dim dsMap0 As DataSet

        ' -- Verify, if Mapped -----------------------------------------------

        If Trim(drEDI.Item(strEDIIDFld).ToString()) <> "" Or Trim(drEDI.Item(strEDIDsFld)) = "" Then Return True


        ' ================== Build Query ====================================================
        strMapQry = ""

        ' --------------------------------------------------------------------

        ' -- Load Master Data ------------------------------------------------
        strMapQry &= " Select GS.pRowID as MappedID,1 as recType,GS.recDt as Dt  " & _
            " from GenSizeGroupMst GS " & _
            " Where GS.GenRowID = '" & Trim(SizeGroupID) & "' " & _
            "       And ( dbo.GetFuzzyDescr(GS.SizeGroupDescr) " & _
            "                   = dbo.GetFuzzyDescr('" & Replace(Trim(drEDI.Item(strEDIDsFld)), "'", "''") & "') " & _
            "           ) "
        ' --------------------------------------------------------------------
        strMapQry = " Select Top 1 t.MappedID, t.recType, t.Dt From (" & strMapQry & ") t " & _
            " Order by recType Asc, Dt Desc "
        dsMap0 = CommonFxn.GetData(strMapQry)
        ' ===================================================================================


        If dsMap0.Tables(0).Rows.Count > 0 Then
            drEDI.Item(strEDIIDFld) = dsMap0.Tables(0).Rows(0).Item("MappedID")
            If Trim(strEDIIDFld) <> "" And Trim(strEDIDsFld) <> "" Then
                strMapQry = "Update EDIImportFileData4 Set SizeID='" & dsMap0.Tables(0).Rows(0).Item("MappedID") & "',recdt=getdate() Where pRowID='" & drEDI.Item("pRowID") & "' "
                CommonFxn.ExecuteQuery(strMapQry)
            End If
        End If
        Return Not IsDBNull(drEDI.Item(strEDIIDFld))
    End Function

    Public Function MapCustomerDepartment(ByRef drEDI As DataRow, ByVal strEDIIDFld As String, ByVal strEDIDsFld As String, ByRef strUpQry As String, Optional ByVal strEDILevel As Int16 = 0, Optional ByVal iWType As Int16 = 0) As Boolean
        Dim strMapQry As String
        Dim dsMap0 As DataSet

        ' -- Verify, if Mapped -----------------------------------------------
        If IsDBNull(drEDI.Item("CustomerID")) Then Return False

        If iWType > 0 Then
            If Trim(drEDI.Item(strEDIIDFld).ToString()) <> "" Or Trim(drEDI.Item(strEDIDsFld)) = "" Then Return True
        Else
            If Not IsDBNull(drEDI.Item(strEDIIDFld)) Or Trim(drEDI.Item(strEDIDsFld)) = "" Then Return True
        End If
        'If Not IsDBNull(drEDI.Item(strEDIIDFld))  Or Trim(drEDI.Item(strEDIDsFld)) = "" Then Return True
        ' --------------------------------------------------------------------

        ' ================== Build Query ====================================================
        strMapQry = ""
        ' -- Load Previously Mapped Values -----------------------------------
        If Trim(strEDIIDFld) <> "" And Trim(strEDIDsFld) <> "" Then
            strMapQry &= " Select md0." & Trim(strEDIIDFld) & " as MappedID, 0 as recType, md0.recDt As Dt " & _
                " From " & IIf(strEDILevel = 0, strEDIFile0, strEDIFile1) & "  md0 "
            If strEDILevel > 0 Then strMapQry &= " Inner Join " & strEDIFile0 & " md1 on md1.pRowID = md0.EDIData0ID "
            strMapQry &= " Inner Join EDIUploadFileLog mfl on mfl.pRowID = md" & strEDILevel & ".EDIFileID " & _
                " Where mfl.EDIProfileID = '" & strProfileID & "' And  " & _
                " " & IIf(iWType > 0, " RTRIM(LTrim(IsNull(md0." & Trim(strEDIIDFld) & ",'')))<>'' ", " md0." & Trim(strEDIIDFld) & " is not null ") & "" & _
                "       And CustomerID = '" & Trim(drEDI.Item("CustomerID")) & "' " & _
                "       And dbo.GetFuzzyDescr(md0." & Trim(strEDIDsFld) & ") " & _
                "                   = dbo.GetFuzzyDescr('" & Replace(Trim(drEDI.Item(strEDIDsFld)), "'", "''") & "')"
        End If
        ' --------------------------------------------------------------------
        'md0." & Trim(strEDIIDFld) & " is not null  ") & "
        ' -- Load Master Data ------------------------------------------------
        strMapQry &= IIf(Trim(strMapQry) = "", "", " UNION ")
        strMapQry &= " Select fk0.pRowID as MappedID, 1 as recType, fk0.recDt As Dt " & _
            " From AssoDepartment fk0 " & _
            " Inner Join GenMst fk1 On fk1.pGenRowID = fk0.DeptID  " & _
            " Where fk0.AssoID = '" & Trim(drEDI.Item("CustomerID")) & "' " & _
            "       And ( dbo.GetFuzzyDescr(fk1.MainDescr) " & _
            "                   = dbo.GetFuzzyDescr('" & Replace(Trim(drEDI.Item(strEDIDsFld)), "'", "''") & "') " & _
            "           Or dbo.GetFuzzyDescr(fk1.Abbrv) " & _
            "                   = dbo.GetFuzzyDescr('" & Replace(Trim(drEDI.Item(strEDIDsFld)), "'", "''") & "') " & _
            "           ) "
        ' --------------------------------------------------------------------
        strMapQry = " Select Top 1 t.MappedID, t.recType, t.Dt From (" & strMapQry & ") t " & _
            " Order by recType Desc, Dt Desc "
        dsMap0 = CommonFxn.GetData(strMapQry)
        ' ===================================================================================

        If dsMap0.Tables(0).Rows.Count > 0 Then
            drEDI.Item(strEDIIDFld) = dsMap0.Tables(0).Rows(0).Item("MappedID")
            strUpQry &= IIf(Trim(strUpQry) = "", "", ", ") _
                & strEDIIDFld & " = '" & dsMap0.Tables(0).Rows(0).Item("MappedID") & "' "

            If Trim(strEDIIDFld) <> "" And Trim(strEDIDsFld) <> "" Then
                strMapQry = " Update " & IIf(strEDILevel = 0, strEDIFile0, strEDIFile1) & " " & _
                    " Set " & Trim(strEDIIDFld) & " = '" & drEDI.Item(strEDIIDFld) & "' " & _
                    " From " & IIf(strEDILevel = 0, strEDIFile0, strEDIFile1) & " md0 "
                If strEDILevel > 0 Then strMapQry &= " Inner Join " & strEDIFile0 & " md1 on md1.pRowID = md0." & IIf(strEDIType = "SR", "SR0RowID", "EDIData0ID") & " "
                strMapQry &= " Inner Join EDIUploadFileLog mfl on mfl.pRowID = md" & strEDILevel & ".EDIFileID " & _
                    " Where mfl.EDIProfileID = '" & strProfileID & "' And md0." & Trim(strEDIIDFld) & " is null " & _
                    "       And dbo.GetFuzzyDescr(md0." & Trim(strEDIDsFld) & ") " & _
                    "                   = dbo.GetFuzzyDescr('" & Replace(Trim(drEDI.Item(strEDIDsFld)), "'", "''") & "')"
                'If Trim(strEDIFilter) <> "" Then strMapQry &= " And " & strEDIFilter
                strMapQry &= " And " & IIf(strEDILevel > 0, "md1", "md0") & ".recProcessDt is null " & _
                    " And " & IIf(strEDILevel > 0, "md1", "md0") & ".recSkipDt is null "
                strMapQry &= " And md0.CustomerID = '" & drEDI.Item("CustomerID") & "'"
                CommonFxn.ExecuteQuery(strMapQry)
            End If
        End If
        Return Not IsDBNull(drEDI.Item(strEDIIDFld))
    End Function
    Public Function MapTeam(ByRef drEDI As DataRow, ByVal strEDIIDFld As String, ByVal strEDIDsFld As String, ByRef strUpQry As String, Optional ByVal strEDILevel As Int16 = 0, Optional ByVal iWType As Int16 = 0) As Boolean
        Dim strMapQry As String
        Dim dsMap0 As DataSet

        ' -- Verify, if Mapped -----------------------------------------------
        If iWType > 0 Then
            If Trim(drEDI.Item(strEDIIDFld).ToString()) <> "" Or Trim(drEDI.Item(strEDIDsFld)) = "" Then Return True
        Else
            If Not IsDBNull(drEDI.Item(strEDIIDFld)) Or Trim(drEDI.Item(strEDIDsFld)) = "" Then Return True
        End If

        'If (Not IsDBNull(drEDI.Item(strEDIIDFld)) And Trim(drEDI.Item(strEDIIDFld).ToString()) <> "") Or Trim(drEDI.Item(strEDIDsFld)) = "" Then Return True
        ' --------------------------------------------------------------------

        ' ================== Build Query ====================================================
        strMapQry = ""
        ' -- Load Previously Mapped Values -----------------------------------
        If Trim(strEDIIDFld) <> "" And Trim(strEDIDsFld) <> "" Then
            strMapQry &= " Select md0." & Trim(strEDIIDFld) & " as MappedID, 0 as recType, md0.recDt As Dt " & _
                " From " & IIf(strEDILevel = 0, strEDIFile0, strEDIFile1) & " md0 "
            If strEDILevel > 0 Then strMapQry &= " Inner Join " & strEDIFile0 & " md1 on md1.pRowID = md0.EDIData0ID "
            strMapQry &= " Inner Join EDIUploadFileLog mfl on mfl.pRowID = md" & strEDILevel & ".EDIFileID " & _
                " Where mfl.EDIProfileID = '" & strProfileID & "' And " & _
                " " & IIf(iWType > 0, "  RTRIM(LTrim(IsNull(md0." & Trim(strEDIIDFld) & ",'')))<>''  ", " md0." & Trim(strEDIIDFld) & " is not null ") & " " & _
                "       And dbo.GetFuzzyDescr(md0." & Trim(strEDIDsFld) & ") " & _
                "                   = dbo.GetFuzzyDescr('" & Replace(Trim(drEDI.Item(strEDIDsFld)), "'", "''") & "')"
        End If
        ' --------------------------------------------------------------------

        ' -- Load Master Data ------------------------------------------------
        strMapQry &= IIf(Trim(strMapQry) = "", "", " UNION ")
        strMapQry &= " Select fk0.pRowID as MappedID, 1 as recType, fk0.recDt As Dt " & _
            " From TeamHdr fk0 " & _
            " Where dbo.GetFuzzyDescr(fk0.TeamDescr) " & _
            "                   = dbo.GetFuzzyDescr('" & Replace(Trim(drEDI.Item(strEDIDsFld)), "'", "''") & "') "
        ' --------------------------------------------------------------------
        strMapQry = " Select Top 1 t.MappedID, t.recType, t.Dt From (" & strMapQry & ") t " & _
            " Order by recType Asc, Dt Desc "
        dsMap0 = CommonFxn.GetData(strMapQry)
        ' ===================================================================================

        If dsMap0.Tables(0).Rows.Count > 0 Then
            drEDI.Item(strEDIIDFld) = dsMap0.Tables(0).Rows(0).Item("MappedID")
            strUpQry &= IIf(Trim(strUpQry) = "", "", ", ") _
                & strEDIIDFld & " = '" & dsMap0.Tables(0).Rows(0).Item("MappedID") & "' "

            If Trim(strEDIIDFld) <> "" And Trim(strEDIDsFld) <> "" Then
                strMapQry = " Update " & IIf(strEDILevel = 0, strEDIFile0, strEDIFile1) & " " & _
                    " Set " & Trim(strEDIIDFld) & " = '" & drEDI.Item(strEDIIDFld) & "' " & _
                    " From " & IIf(strEDILevel = 0, strEDIFile0, strEDIFile1) & " md0 "
                If strEDILevel > 0 Then strMapQry &= " Inner Join " & strEDIFile0 & " md1 on md1.pRowID = md0." & IIf(strEDIType = "SR", "SR0RowID", "EDIData0ID") & " "
                strMapQry &= " Inner Join EDIUploadFileLog mfl on mfl.pRowID = md" & strEDILevel & ".EDIFileID " & _
                    " Where mfl.EDIProfileID = '" & strProfileID & "' And md0." & Trim(strEDIIDFld) & " is null " & _
                    "       And dbo.GetFuzzyDescr(md0." & Trim(strEDIDsFld) & ") " & _
                    "                   = dbo.GetFuzzyDescr('" & Replace(Trim(drEDI.Item(strEDIDsFld)), "'", "''") & "')"
                'If Trim(strEDIFilter) <> "" Then strMapQry &= " And " & strEDIFilter
                strMapQry &= " And " & IIf(strEDILevel > 0, "md1", "md0") & ".recProcessDt is null " & _
                    " And " & IIf(strEDILevel > 0, "md1", "md0") & ".recSkipDt is null "
                CommonFxn.ExecuteQuery(strMapQry)
            End If
        End If
        Return Not IsDBNull(drEDI.Item(strEDIIDFld))
    End Function
    Public Function MapSubTeam(ByVal strTeamType As String, ByRef drEDI As DataRow, ByVal strEDIIDFld As String, ByVal strEDIDsFld As String, ByRef strUpQry As String, Optional ByVal strEDILevel As Int16 = 0, Optional ByVal iWType As Int16 = 0) As Boolean
        Dim strMapQry As String
        Dim dsMap0 As DataSet

        ' -- Verify, if Mapped -----------------------------------------------
        If iWType > 0 Then
            If Trim(drEDI.Item(strEDIIDFld).ToString()) <> "" Or Trim(drEDI.Item(strEDIDsFld)) = "" Then Return True
        Else
            If Not IsDBNull(drEDI.Item(strEDIIDFld)) Or Trim(drEDI.Item(strEDIDsFld)) = "" Then Return True
        End If
        ' --------------------------------------------------------------------

        ' ================== Build Query ====================================================
        strMapQry = ""
        ' -- Load Previously Mapped Values -----------------------------------
        If Trim(strEDIIDFld) <> "" And Trim(strEDIDsFld) <> "" Then
            strMapQry &= " Select md0." & Trim(strEDIIDFld) & " as MappedID, 0 as recType, md0.recDt As Dt " & _
                " From " & IIf(strEDILevel = 0, strEDIFile0, strEDIFile1) & " md0 "
            If strEDILevel > 0 Then strMapQry &= " Inner Join " & strEDIFile0 & " md1 on md1.pRowID = md0.EDIData0ID "
            strMapQry &= " Inner Join EDIUploadFileLog mfl on mfl.pRowID = md" & strEDILevel & ".EDIFileID " & _
                " Where mfl.EDIProfileID = '" & strProfileID & "' And  " & _
                " " & IIf(iWType > 0, "  RTRIM(LTrim(IsNull(md0." & Trim(strEDIIDFld) & ",'')))<>'' ", " md0." & Trim(strEDIIDFld) & " is not null ") & "" & _
                "       And dbo.GetFuzzyDescr(md0." & Trim(strEDIDsFld) & ") " & _
                "                   = dbo.GetFuzzyDescr('" & Replace(Trim(drEDI.Item(strEDIDsFld)), "'", "''") & "')"
        End If
        ' --------------------------------------------------------------------

        ' -- Load Master Data ------------------------------------------------
        strMapQry &= IIf(Trim(strMapQry) = "", "", " UNION ")
        strMapQry &= " Select fk0.pRowID as MappedID, 1 as recType, fk0.recDt As Dt " & _
            " From SubTeamHeader fk0 " & _
            " Where fk0.UserType = '" & Trim(strTeamType) & "' " & _
            "       And dbo.GetFuzzyDescr(fk0.UserName) " & _
            "                   = dbo.GetFuzzyDescr('" & Replace(Trim(drEDI.Item(strEDIDsFld)), "'", "''") & "') "
        ' --------------------------------------------------------------------
        strMapQry = " Select Top 1 t.MappedID, t.recType, t.Dt From (" & strMapQry & ") t " & _
            " Order by recType Asc, Dt Desc "
        dsMap0 = CommonFxn.GetData(strMapQry)
        ' ===================================================================================

        If dsMap0.Tables(0).Rows.Count > 0 Then
            drEDI.Item(strEDIIDFld) = dsMap0.Tables(0).Rows(0).Item("MappedID")
            strUpQry &= IIf(Trim(strUpQry) = "", "", ", ") _
                & strEDIIDFld & " = '" & dsMap0.Tables(0).Rows(0).Item("MappedID") & "' "

            If Trim(strEDIIDFld) <> "" And Trim(strEDIDsFld) <> "" Then
                strMapQry = " Update " & IIf(strEDILevel = 0, strEDIFile0, strEDIFile1) & " " & _
                    " Set " & Trim(strEDIIDFld) & " = '" & drEDI.Item(strEDIIDFld) & "' " & _
                    " From " & IIf(strEDILevel = 0, strEDIFile0, strEDIFile1) & " md0 "
                If strEDILevel > 0 Then strMapQry &= " Inner Join " & strEDIFile0 & " md1 on md1.pRowID = md0." & IIf(strEDIType = "SR", "SR0RowID", "EDIData0ID") & " "
                strMapQry &= " Inner Join EDIUploadFileLog mfl on mfl.pRowID = md" & strEDILevel & ".EDIFileID " & _
                    " Where mfl.EDIProfileID = '" & strProfileID & "' And  " & _
                    " " & IIf(iWType > 0, " RTRIM(LTrim(IsNull(md0." & Trim(strEDIIDFld) & ",'')))<>'' ", " md0." & Trim(strEDIIDFld) & " is null ") & " " & _
                    "       And dbo.GetFuzzyDescr(md0." & Trim(strEDIDsFld) & ") " & _
                    "                   = dbo.GetFuzzyDescr('" & Replace(Trim(drEDI.Item(strEDIDsFld)), "'", "''") & "')"
                'If Trim(strEDIFilter) <> "" Then strMapQry &= " And " & strEDIFilter
                strMapQry &= " And " & IIf(strEDILevel > 0, "md1", "md0") & ".recProcessDt is null " & _
                    " And " & IIf(strEDILevel > 0, "md1", "md0") & ".recSkipDt is null "
                CommonFxn.ExecuteQuery(strMapQry)
            End If
        End If
        Return Not IsDBNull(drEDI.Item(strEDIIDFld))

    End Function
    Public Function MapMaterialMaster(ByRef drEDI As DataRow, ByVal strEDIIDFld As String, ByVal strEDIDsFld As String, ByRef strUpQry As String, Optional ByVal strEDILevel As Int16 = 0) As Boolean
        Dim strMapQry As String
        Dim dsMap0 As DataSet

        ' -- Verify, if Mapped -----------------------------------------------
        If Not IsDBNull(drEDI.Item(strEDIIDFld)) Or Trim(drEDI.Item(strEDIDsFld)) = "" Then Return True
        ' --------------------------------------------------------------------

        ' ================== Build Query ====================================================
        strMapQry = ""
        ' -- Load Previously Mapped Values -----------------------------------
        If Trim(strEDIIDFld) <> "" And Trim(strEDIDsFld) <> "" Then
            strMapQry &= " Select md0." & Trim(strEDIIDFld) & " as MappedID, 0 as recType, md0.recDt As Dt " & _
                " From " & IIf(strEDILevel = 0, strEDIFile0, strEDIFile1) & " md0 "
            If strEDILevel > 0 Then strMapQry &= " Inner Join " & strEDIFile0 & " md1 on md1.pRowID = md0.EDIData0ID "
            strMapQry &= " Inner Join EDIUploadFileLog mfl on mfl.pRowID = md" & strEDILevel & ".EDIFileID " & _
                " Where mfl.EDIProfileID = '" & strProfileID & "' And md0." & Trim(strEDIIDFld) & " is not null " & _
                "       And dbo.GetFuzzyDescr(md0." & Trim(strEDIDsFld) & ") " & _
                "                   = dbo.GetFuzzyDescr('" & Replace(Trim(drEDI.Item(strEDIDsFld)), "'", "''") & "')"
        End If
        ' --------------------------------------------------------------------

        ' -- Load Master Data ------------------------------------------------
        strMapQry &= IIf(Trim(strMapQry) = "", "", " UNION ")
        strMapQry &= " Select fk0.pRowID as MappedID, 1 as recType, fk0.recDt As Dt " & _
            " From vwMaterialMst fk0 " & _
            " Where dbo.GetFuzzyDescr(fk0.ItemDescr) " & _
            "                   = dbo.GetFuzzyDescr('" & Replace(Trim(drEDI.Item(strEDIDsFld)), "'", "''") & "') "
        ' --------------------------------------------------------------------
        strMapQry = " Select Top 1 t.MappedID, t.recType, t.Dt From (" & strMapQry & ") t " & _
            " Order by recType Asc, Dt Desc "
        dsMap0 = CommonFxn.GetData(strMapQry)
        ' ===================================================================================


        If dsMap0.Tables(0).Rows.Count > 0 Then
            drEDI.Item(strEDIIDFld) = dsMap0.Tables(0).Rows(0).Item("MappedID")
            strUpQry &= IIf(Trim(strUpQry) = "", "", ", ") _
                & strEDIIDFld & " = '" & dsMap0.Tables(0).Rows(0).Item("MappedID") & "' "
        End If
        Return Not IsDBNull(drEDI.Item(strEDIIDFld))
    End Function

    Public Sub LoadCustomerValues(ByRef drEDI As DataRow, ByRef strUpQry As String)
        Dim strMapQry As String
        Dim dsMap0 As DataSet

        ' -- Verify, if Mapped -----------------------------------------------
        If IsDBNull(drEDI.Item("CustomerID")) Then Exit Sub
        ' --------------------------------------------------------------------

        ' ================== Build Query ====================================================
        ' -- Load Customer Default Values ------------------------------------
        strMapQry = " Select CurrencyID, PayTermID, PriceTermID " & _
            " From AssoHeader " & _
            " Where pRowID = '" & Trim(drEDI.Item("CustomerID")) & "' "
        dsMap0 = CommonFxn.GetData(strMapQry)
        ' --------------------------------------------------------------------
        ' ===================================================================================

        ' ================== Set Data =======================================================
        SetValues(drEDI, dsMap0.Tables(0), strUpQry)
        ' ===================================================================================
    End Sub
    Private Sub LoadTeamDetail(ByRef drEDI As DataRow, ByRef strUpQry As String)
        Dim strMapQry As String
        Dim dsMap0 As DataSet

        ' -- Verify, if Mapped [MR,Team]-----------------------------------------------
        If IsDBNull(drEDI.Item("CustomerID")) Then Exit Sub
        If Not IsDBNull(drEDI.Item("MRID")) AndAlso IsDBNull(drEDI.Item("TeamID")) Then Exit Sub
        ' --------------------------------------------------------------------

        ' -- Load Customer Default Values ------------------------------------
        strMapQry = " Select ta.SubTeamID As MRID, " & _
            " TeamID = (Select Top 1 td.TeamHdrID From TeamDtl td Where td.UserType = '01' And td.SubTeamID = ta.SubTeamID And ta.recEnable = 1) " & _
            " From TeamAssociate ta " & _
            " Where ta.AssoID = '" & Trim(drEDI.Item("CustomerID")) & "' And ta.AssoMainID = '01' And ta.recEnable = 1 "
        If Not IsDBNull(drEDI.Item("DeptID")) Then
            strMapQry &= " And ta.DeptID = '" & Trim(drEDI.Item("DeptID")) & "' "
        End If
        dsMap0 = CommonFxn.GetData(strMapQry)

        SetValues(drEDI, dsMap0.Tables(0), strUpQry)
        ' --------------------------------------------------------------------


        ' -- Verify, if Mapped [QR]-----------------------------------------------
        If IsDBNull(drEDI.Item("VendorID")) Then Exit Sub
        If Not IsDBNull(drEDI.Item("QRID")) Then Exit Sub
        ' --------------------------------------------------------------------

        ' -- Load Vendor Default Values ------------------------------------
        strMapQry = " Select ta.SubTeamID As QRID " & _
            " From TeamAssociate ta " & _
            " Where ta.AssoID = '" & Trim(drEDI.Item("VendorID")) & "' And ta.AssoMainID = '02' And ta.recEnable = 1 "
        dsMap0 = CommonFxn.GetData(strMapQry)
        SetValues(drEDI, dsMap0.Tables(0), strUpQry)
        ' --------------------------------------------------------------------
    End Sub

    Public Sub SetValues(ByRef drRow As DataRow, ByVal dtData As DataTable, ByRef strUpQry As String)
        Dim intMapLoop As Integer
        Dim strEDIIDFld As String

        If dtData.Rows.Count < 1 Then Exit Sub
        For intMapLoop = 0 To dtData.Columns.Count - 1
            strEDIIDFld = dtData.Columns(intMapLoop).ColumnName
            SetFieldValues(strEDIIDFld, drRow, dtData.Rows(0), False, strUpQry)
            'Try
            '    If IsDBNull(drRow.Item(strEDIIDFld)) And Not IsDBNull(dtData.Rows(0).Item(intMapLoop)) Then
            '        drRow.Item(strEDIIDFld) = dtData.Rows(0).Item(intMapLoop)

            '        strUpQry &= IIf(Trim(strUpQry) = "", "", ", ") _
            '            & strEDIIDFld & " = '" & dtData.Rows(0).Item(intMapLoop) & "' "
            '    End If
            'Catch ex As Exception
            'End Try
        Next
    End Sub
    Private Sub SetFieldValues(ByVal strEDIIDFld As String, ByRef drRow As DataRow, ByVal drData As DataRow, ByVal ForceIt As Boolean, ByRef strUpQry As String)
        Try
            If Not IsDBNull(drRow.Item(strEDIIDFld)) And Not ForceIt Then Exit Sub
            If IsDBNull(drData.Item(strEDIIDFld)) Then Exit Sub

            drRow.Item(strEDIIDFld) = drData.Item(strEDIIDFld)
            strUpQry &= IIf(Trim(strUpQry) = "", "", ", ") & " " & strEDIIDFld & " = '" & drData.Item(strEDIIDFld) & "' "
        Catch ex As Exception
        End Try
    End Sub
    Private Sub AddToMapString(ByRef drEDI As DataRow, ByVal strEDIIDFld As String, ByVal strEDIDsFld As String, ByVal strNotMapDs As String, ByRef strMapStr As String, Optional ByVal iWork As Int16 = 0)
        If iWork > 0 Then
            If Trim(drEDI.Item(strEDIIDFld).ToString()) = "" And Trim(drEDI.Item(strEDIDsFld)) <> "" Then
                strMapStr &= IIf(Trim(strMapStr) = "", "", ", ") & Trim(strNotMapDs)
            End If
        Else
            If IsDBNull(drEDI.Item(strEDIIDFld)) And Trim(drEDI.Item(strEDIDsFld)) <> "" Then
                strMapStr &= IIf(Trim(strMapStr) = "", "", ", ") & Trim(strNotMapDs)
            End If
        End If
       
    End Sub

#End Region

#Region " Create Master "
    Private Function InsertGenDef(ByVal strGenID As String, ByVal strMainDescr As String, ByVal strSubDescr As String, ByVal intGenLevel As Int16) As DataSet
        Dim dsTemp As DataSet
        Dim strpGenRowID, strMainID, strSubID, strLocID As String
        strMainID = "" : strSubID = ""
        strLocID = CommonFxn.ApplicationValues.Item("Location")

        'Generate the Primary Key
        strQry = "Select ISNULL(Max(pGenrowID),0) as pGenRowID From GenMst where LOCID = '" & strLocID & "'"
        dsTemp = CommonFxn.GetData(strQry)
        strpGenRowID = CommonFxn.ApplicationValues.Item("Location") & Format(Val(Mid(dsTemp.Tables(0).Rows(0).Item("pGenRowID"), 4)) + 1, "0000000")
        ' ------------------------------------------

        'Generate the Candidate Key
        If intGenLevel = 1 Then
            strQry = "Select ISNULL(Max(MainID),0) as MainID from GenMst where GenID = '" & strGenID & "' and LOCID = '" & strLocID & "' "
            dsTemp = CommonFxn.GetData(strQry)
            strMainID = strLocID & Format(Val(Mid(dsTemp.Tables(0).Rows(0).Item("MainID"), 4)) + 1, "0000000")
        ElseIf intGenLevel = 3 Then
            strQry = "Select ISNULL(Max(SubID),0) as SubID from GenMst where GenID = '" & strGenID & "' and MainID = '" & strMainID & "' and LOCID = '" & strLocID & "'"
            dsTemp = CommonFxn.GetData(strQry)
            strSubID = strLocID & Format(Val(Mid(dsTemp.Tables(0).Rows(0).Item("SubID"), 4)) + 1, "0000000")
        End If
        ' ------------------------------------------

        strQry = " Insert into GenMst(pGenRowID, LocID, " & _
            " GenID, MainID, SubID, Abbrv, MainDescr, SubDescr, numVal1, " & _
            " numVal2, numVal3, numVal4, numVal5, numVal6,numVal7,numVal8,numVal9, chrVal1, chrVal2, " & _
            " chrVal3, dtVal1, recEnable, recDirty, recUser, ProuteID, SrouteID,chrVal4 ) " & _
            " Values ( '" & strpGenRowID & "', " & _
            " '" & strLocID & "', '" & strGenID & "', " & _
            " '" & strMainID & "', '" & strSubID & "', " & _
            " '" & Replace(strMainDescr, "'", "''") & "', " & _
            " '" & Replace(strMainDescr, "'", "''") & "', " & _
            " '" & Replace(strSubDescr, "'", "''") & "', " & _
            " " & 0 & ", " & 0 & ", " & _
            " " & 0 & ", " & 0 & ", " & _
            " " & 0 & ", " & 0 & ", " & _
            " " & 0 & ", " & _
            " " & 0 & ", " & _
            " " & 0 & ", " & _
            " '" & Replace("", "'", "''") & "', " & _
            " '" & Replace("", "'", "''") & "', " & _
            " '" & Replace("", "'", "''") & "', " & _
            " " & "NULL" & ", " & _
            " " & 1 & ", 1, '" & CommonFxn.User.ID & "', " & _
            "'" & "" & "', " & _
            "'" & "" & "', " & _
            "'" & "" & "')"
        If CommonFxn.ExecuteQuery(strQry, strGenID & "|" & strpGenRowID, "Insertion", "General Master") < 0 Then
            Return CommonFxn.GetData("Select '' As MappedID Where 1=2") 'Return blank dataset
        End If
        Return CommonFxn.GetData("Select '" & Trim(strpGenRowID) & "' As MappedID ")
    End Function
#End Region

#Region " Delete EDI Record "
    Public Function DeleteEDIData(ByVal strData0RowID As String, ByVal strEDItype As String) As Boolean
        Dim intCanDelete As Int16
        Dim EDIData0 = "", EDIData1 = ""

        intCanDelete = 0

        '----------Written by Ashish to Delete logistic file----------------
        If Trim(strEDItype) = "CO" Then
            intCanDelete = CommonFxn.ExecuteQuery("BEGIN TRAN")
            If intCanDelete >= 0 Then
                strQry = "Delete From EdiUploadFileLog where pRowID = '" & Trim(strData0RowID) & "' "
                intCanDelete = CommonFxn.ExecuteQuery(strQry)
            End If
            If intCanDelete < 0 Then
                CommonFxn.ExecuteQuery("RollBack Tran")
            Else
                CommonFxn.ExecuteQuery("Commit Tran")
            End If
            Return (intCanDelete >= 0)
        End If
        '-------------------------------------------------------------------

        If Trim(strEDItype) = "PO" Then
            EDIData0 = "EDIImportFileData0" : EDIData1 = "EDIImportFileData1"
        ElseIf Trim(strEDItype) = "VS" Then
            EDIData0 = "EDI_DSR0" : EDIData1 = "EDI_DSR1"
        Else
            EDIData0 = "EDIImportFileData0" : EDIData1 = "EDIImportFileData1"
        End If

        intCanDelete = CommonFxn.ExecuteQuery("BEGIN TRAN")

        If Trim(strEDItype) = "PO" Then
            If intCanDelete >= 0 Then
                intCanDelete = IIf(CommonFxn.CheckForeignKey("POHdr", "", strData0RowID), -1, 0)
            End If
        End If

        ' -- Get Current Status ----------------------------------------------
        strQry = " Select recProcessDt, recSkipDt From " & EDIData0 & " " & _
            " Where pRowID = '" & strData0RowID & "'  "
        ds = CommonFxn.GetData(strQry)
        If ds.Tables(0).Rows.Count < 1 Then Return False
        If Not IsDBNull(ds.Tables(0).Rows(0).Item("recProcessDt")) Then Return False
        ' --------------------------------------------------------------------

        ' -- Delete Level 1 --------------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete From " & EDIData1 & " where EDIData0ID = '" & strData0RowID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' --------------------------------------------------------------------

        ' -- Delete Data -----------------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete " & EDIData0 & " where pRowID = '" & strData0RowID & "'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' --------------------------------------------------------------------

        If intCanDelete < 0 Then
            CommonFxn.ExecuteQuery("RollBack Tran")
        Else
            CommonFxn.ExecuteQuery("Commit Tran")
        End If
        Return (intCanDelete >= 0)
    End Function
    Public Function DeleteEDIDataSR(ByVal strData0RowID As String, ByVal blnSpiral As Boolean) As Boolean
        Dim intCanDelete As Int16

        intCanDelete = 0
        intCanDelete = CommonFxn.ExecuteQuery("BEGIN TRAN")
        If intCanDelete >= 0 Then
            intCanDelete = IIf(CommonFxn.CheckForeignKey("SampleRqstHdr", "", strData0RowID), -1, 0)
        End If

        ' -- Get Current Status ----------------------------------------------
        strQry = " Select recProcessDt, recSkipDt From EDIImportFileDataSR0 " & _
            " Where pRowID = '" & strData0RowID & "'  "
        ds = CommonFxn.GetData(strQry)
        If ds.Tables(0).Rows.Count < 1 Then Return False
        If Not IsDBNull(ds.Tables(0).Rows(0).Item("recProcessDt")) Then Return False
        ' --------------------------------------------------------------------

        ' -- Delete Level 1 --------------------------------------------------
        If (Not blnSpiral) AndAlso intCanDelete >= 0 Then
            strQry = "Delete From EDIImportFileDataSR1 where SR0RowID = '" & strData0RowID & "' "
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' --------------------------------------------------------------------

        ' -- Delete Data -----------------------------------------------------
        If intCanDelete >= 0 Then
            strQry = "Delete EDIImportFileDataSR0 where pRowID = '" & strData0RowID & "'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If
        ' --------------------------------------------------------------------

        If intCanDelete < 0 Then
            CommonFxn.ExecuteQuery("RollBack Tran")
        Else
            CommonFxn.ExecuteQuery("Commit Tran")
        End If
        Return (intCanDelete >= 0)
    End Function

    Public Function DeleteEDIMRP(ByVal strDataRowID As String) As Boolean
        Dim intCanDelete As Int16
        strQry = " Select HDr.pRowID as MRPID,Isnull(MCS.pRowID,'') as CSID from EDIPOMRPHdr HDr " & _
                 " Left Join EDIPOMRPCostSheet MCS on MCS.POMRPHdrID=HDr.pRowID where Ltrim(rTrim(Isnull(MRPID,'')))='' and lTrim(rTrim(HDr.pRowID))='" & strDataRowID & "'"
        ds = CommonFxn.GetData(strQry)
        If IsNothing(ds) Then Return False
        If ds.Tables(0).Rows.Count < 1 Then Return False
        intCanDelete = 0
        intCanDelete = CommonFxn.ExecuteQuery("BEGIN TRAN")
        For i = 0 To ds.Tables(0).Rows.Count - 1
            If intCanDelete >= 0 Then
                Dim intC As Integer = 0
                Dim dsCount As DataSet
                Dim strQ As String = "Select Count(pRowID) as FileCount from EDIPoMrpHdr where EDIFileName=(Select (Isnull(EDIFileName,''))  from EDIPoMrpHdr where pRowId='" & Trim(strDataRowID) & "') "
                dsCount = CommonFxn.GetData(strQ)
                If Not IsNothing(dsCount) Then
                    If dsCount.Tables(0).Rows.Count > 0 Then intC = Val(dsCount.Tables(0).Rows(0).Item("FileCount"))
                End If
                If intC < 2 Then
                    strQry = "Delete from EDIUploadFileLog where pRowID=(Select Max(Isnull(EDIFileName,''))  from EDIPoMrpHdr where pRowId='" & Trim(strDataRowID) & "') "
                    intCanDelete = CommonFxn.ExecuteQuery(strQry)
                End If
            End If
            If intCanDelete >= 0 Then
                strQry = " Delete from EDIPOMRPHdr where lTrim(rTrim(pRowID))='" & Trim(strDataRowID) & "'"
                intCanDelete = CommonFxn.ExecuteQuery(strQry)
            End If
            If intCanDelete >= 0 Then
                strQry = " Delete from EDIPOMRPCostSheet where lTrim(rTrim(POMRPHdrID))='" & Trim(ds.Tables(0).Rows(i).Item("MRPID")) & "'"
                intCanDelete = CommonFxn.ExecuteQuery(strQry)
            End If
            If intCanDelete >= 0 Then
                strQry = " Delete from EDIPOMRPInputMaterial where POMRPCostSheetID='" & Trim(ds.Tables(0).Rows(i).Item("CSID")) & "'"
                intCanDelete = CommonFxn.ExecuteQuery(strQry)
            End If
            If intCanDelete >= 0 Then
                strQry = " Delete from EDIPOMRPOutputMaterial where POMRPCostSheetID='" & Trim(ds.Tables(0).Rows(i).Item("CSID")) & "'"
                intCanDelete = CommonFxn.ExecuteQuery(strQry)
            End If
            If intCanDelete >= 0 Then
                strQry = " Delete from EDIPOMRPRawMaterial where POMRPCSID='" & Trim(ds.Tables(0).Rows(i).Item("CSID")) & "'"
                intCanDelete = CommonFxn.ExecuteQuery(strQry)
            End If
            If intCanDelete >= 0 Then
                strQry = " Delete from EDIPOMRPProcActivity where POMRPCSID='" & Trim(ds.Tables(0).Rows(i).Item("CSID")) & "'"
                intCanDelete = CommonFxn.ExecuteQuery(strQry)
            End If
            If intCanDelete < 0 Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                Return False
            Else
                CommonFxn.ExecuteQuery("Commit Tran")
            End If
        Next
        
        Return True
    End Function
#End Region

#Region " Update EDI Data Status "
    Public Function SetEDIStatus(ByVal strData0RowID As String, ByVal int0Status As Integer, ByVal strEDIType As String, ByVal strProfileID As String) As Boolean
        Dim strUpdateField, strTableName As String
        strTableName = "EDIImportFileData0"
        If Trim(strEDIType) = "SR" AndAlso Trim(strProfileID) = "DEL0000015" Then
            strTableName = "EDIImportFileDataSR0"
        ElseIf Trim(strEDIType) = "VS" Then
            strTableName = "EDI_DSR0"
        End If

        ' -- Get Current Status ----------------------------------------------
        strQry = " Select recProcessDt, recSkipDt From " & strTableName & " " & _
            " Where pRowID = '" & strData0RowID & "'  "
        ds = CommonFxn.GetData(strQry)
        If ds.Tables(0).Rows.Count < 1 Then Return False
        ' --------------------------------------------------------------------

        ' -- Set Status ------------------------------------------------------
        Select Case int0Status
            Case 65                 ' Skip
                If Not IsDBNull(ds.Tables(0).Rows(0).Item("recProcessDt")) _
                        Or Not IsDBNull(ds.Tables(0).Rows(0).Item("recSkipDt")) Then
                    Return False
                End If
                strUpdateField = " recSkipDt=getdate(), recProcessDt=null, recUser = '" & CommonFxn.User.ID & "' "
            Case 50                 ' Processed
                If Not IsDBNull(ds.Tables(0).Rows(0).Item("recProcessDt")) _
                        Or Not IsDBNull(ds.Tables(0).Rows(0).Item("recSkipDt")) Then
                    Return False
                End If
                strUpdateField = " recSkipDt=null, recProcessDt=getdate(), recUser = '" & CommonFxn.User.ID & "' "
            Case Else               ' Rework
                If Not IsDBNull(ds.Tables(0).Rows(0).Item("recProcessDt")) _
                        Or IsDBNull(ds.Tables(0).Rows(0).Item("recSkipDt")) Then
                    Return False
                End If
                strUpdateField = " recSkipDt=null, recUser = '" & CommonFxn.User.ID & "' "
        End Select
        strQry = " Update " & strTableName & " Set " & strUpdateField & " " & _
            " Where pRowID = '" & Trim(strData0RowID) & "' "
        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
        ' --------------------------------------------------------------------

        Return True
    End Function
#End Region

End Class

Public Class EDIUpdatePO

#Region " Variables & Properties "
    Private CommonFxn As CommonLayer.Common
    Private FrontObject As BuyerEaseBH.FrontCommon
    Private POFxn As POClass

    Private ds As DataSet
    Private dtEDIHdr, dtEDIDtl, dtPOHdr As DataTable
    Private strOptionID, strEDIType, strProfileID, strQry, strValue, strErrorMessage As String
    Private DateFormat As Int16
    Private blnProcess, blnProcessTeam, blnIsTnA, blnIsInspection, blnIsInvoice As Boolean
    Public Property ErrorMessage() As String
        Get
            ErrorMessage = strErrorMessage
        End Get
        Set(ByVal value As String)
            strErrorMessage = value
        End Set
    End Property
#End Region

#Region " Class level Funtions "
    Public Sub New(ByVal objCommon As CommonLayer.Common, ByVal OptionID As String)
        CommonFxn = objCommon
        FrontObject = New BuyerEaseBH.FrontCommon(CommonFxn)
        POFxn = New POClass(CommonFxn)

        DateFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
        strOptionID = OptionID
    End Sub
#End Region

#Region " Process EDI File "
    Public Function ProcessEDIFile(ByVal strEDIRowID As String, ByVal strProfileID As String, Optional ByVal iWType As Integer = 0) As String
        If Trim(strEDIRowID) = "" Then Return 0
        Dim strSQL As String
        Dim intLoop, intError As Integer
        Dim ds0 As DataSet

        ' ----- Load File Data -----------------------------------------------
        strSQL = " Select pl.EDIType, d0.pRowID As EDIpRowID " & _
            " From EDIImportFileData0 d0 " & _
            " Inner Join EDIUploadFileLog fl on fl.pRowID = d0.EDIFileID " & _
            " Inner Join EDIProfileHdr pl on pl.pRowID = fl.EDIProfileID " & _
            " Where fl.pRowID = '" & strEDIRowID & "' And IsMapped > 0 " & _
            "           And d0.recProcessDt is null And d0.recSkipDt is null "
        ds0 = CommonFxn.GetData(strSQL)
        ' --------------------------------------------------------------------

        ' -- Process File Data -----------------------------------------------
        intError = 0
        For intLoop = 0 To ds0.Tables(0).Rows.Count - 1
            If Not ProcessEDIData(ds0.Tables(0).Rows(intLoop).Item("EDIType"), ds0.Tables(0).Rows(intLoop).Item("EDIpRowID"), strProfileID, iWType) Then
                intError += 1
            End If
        Next
        ' --------------------------------------------------------------------

        ' -- Build Message ---------------------------------------------------
        strSQL = ""
        If intError > 0 Then strSQL &= Format(ds0.Tables(0).Rows.Count - intError, "##,##0") & " of "
        strSQL &= Format(ds0.Tables(0).Rows.Count, "##,##0") & " records processed successfully."
        ' --------------------------------------------------------------------

        Return strSQL
    End Function
#End Region

#Region " Process EDI Record "
    Public Function ProcessEDIData(ByVal strEDIType As String, ByVal strData0RowID As String, ByVal strProfileID As String, Optional ByVal iWType As Integer = 0) As Boolean
        Dim blnSuccess As Boolean

        blnSuccess = False
        Select Case strEDIType
            Case "PO"
                blnSuccess = ProcessPOHdr(strData0RowID, iWType)

            Case "SR"
                If Trim(strProfileID = "DEL0000015") Then
                    blnSuccess = AutoProcessSRHdr_Spiral(strData0RowID)
                Else
                    blnSuccess = ProcessSRHdr(strData0RowID)
                End If
            Case "VS"
                blnSuccess = ProcessDSRHdr(strData0RowID)
            Case Else
        End Select
        Return blnSuccess
    End Function
#End Region

#Region " Process Sample Request Data "
    Private Function ProcessSRHdr(ByVal strEDIRowID As String) As Boolean
        If Trim(strEDIRowID) = "" Then Return False

        '----- Load User Rights ---------------------------------------------------
        blnProcess = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "002")
        blnProcessTeam = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "004")
        ' -------------------------------------------------------------------------

        ' ----- Load EDI Data ------------------------------------------------
        If Not LoadSREDIDetails(strEDIRowID) Then Return False
        ' --------------------------------------------------------------------

        ' ----- Validate EDI Data --------------------------------------------
        ' Varify, if ready to process
        If dtEDIHdr.Rows(0).Item("IsMapped") <> 1 _
                Or Not IsDBNull(dtEDIHdr.Rows(0).Item("recProcessDt")) _
                Or Not IsDBNull(dtEDIHdr.Rows(0).Item("recSkipDt")) Then
            ErrorMessage = "Could not process your request!"
            Return False
        End If

        ' Validate Mandatory Fields
        If Trim(dtEDIHdr.Rows(0).Item("CustomerID")) = "" _
                Or (dtEDIHdr.Rows(0).Item("HasDepartment") > 0 And Trim(dtEDIHdr.Rows(0).Item("DeptID")) = "") _
                Or Trim(dtEDIHdr.Rows(0).Item("VendorID")) = "" _
                Or Trim(dtEDIHdr.Rows(0).Item("MRID")) = "" _
                Or Trim(dtEDIHdr.Rows(0).Item("TeamID")) = "" _
                Or Trim(dtEDIHdr.Rows(0).Item("SRItemID")) = "" _
                Or (dtEDIHdr.Rows(0).Item("HasColors") > 0 And dtEDIHdr.Rows(0).Item("ColorCount") < 1) Then
            strValue = ""
            If Trim(dtEDIHdr.Rows(0).Item("CustomerID")) = "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & "Customer"
            If dtEDIHdr.Rows(0).Item("HasDepartment") > 0 And Trim(dtEDIHdr.Rows(0).Item("DeptID")) = "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & "Department"
            If Trim(dtEDIHdr.Rows(0).Item("VendorID")) = "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & "Vendor"
            If Trim(dtEDIHdr.Rows(0).Item("MRID")) = "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & "M R"
            If Trim(dtEDIHdr.Rows(0).Item("TeamID")) = "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & "Team"
            If Trim(dtEDIHdr.Rows(0).Item("SRItemID")) = "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & "Item"
            If dtEDIHdr.Rows(0).Item("HasColors") > 0 And dtEDIHdr.Rows(0).Item("ColorCount") < 1 Then strValue &= IIf(Trim(strValue) = "", "", ", ") & "Color(s)"
            ErrorMessage = strValue & " are manadatory fields.  Cannot update " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01")) & "!"
            Return False
        End If
        ' --------------------------------------------------------------------

        ' ----- Update SR Table ----------------------------------------------
        If Not UpdateSampleRequest(strEDIRowID) Then Return False
        ' --------------------------------------------------------------------

        Return True
    End Function
    Public Function AutoProcessSRHdr_Spiral(Optional ByVal strEDIRowID As String = "") As Boolean
        Dim strQry As String
        Dim ds As DataSet
        Dim iLoop As Integer

        '----- Load User Rights ---------------------------------------------------
        blnProcess = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "002")
        blnProcessTeam = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "004")
        ' -------------------------------------------------------------------------
        ' -- Load Data -------------------------------------------------------
        strQry = " SELECT ISNULL(pRowID, '') AS pRowID, ISNULL(ProductPictureMultiple,'') AS ProductPictureMultiple, " & _
            " ISNULL(ProductPictureMultipleAction, '') AS ProductPictureMultipleAction, ISNULL(ProductPictureMultipleID, '') AS ProductPictureMultipleID " & _
            " FROM EDIImportFileDataSR0 " & _
            " WHERE IsMapped = 1 AND recProcessDt IS NULL AND recSkipDT IS NULL  "
        If Trim(strEDIRowID) <> "" Then
            strQry &= " AND pRowID = '" & Trim(strEDIRowID) & "' "
        End If
        ds = CommonFxn.GetData(strQry)
        If IsNothing(ds) OrElse ds.Tables.Count < 1 OrElse ds.Tables(0).Rows.Count < 1 Then Return True


        For iLoop = 0 To ds.Tables(0).Rows.Count - 1
            If Not UpdateSampleRequest_Spiral(Trim(ds.Tables(0).Rows(iLoop).Item("pRowID")), Trim(ds.Tables(0).Rows(iLoop).Item("ProductPictureMultiple")), Trim(ds.Tables(0).Rows(iLoop).Item("ProductPictureMultipleAction")), Trim(ds.Tables(0).Rows(iLoop).Item("ProductPictureMultipleId"))) Then
                Return False
            End If
        Next
        ' --------------------------------------------------------------------
        Return True
    End Function
#Region " Load Data "
    Private Function LoadSREDIDetails(ByVal strEDIRowID As String) As Boolean

        ' ======== Load Header ==========================================================================
        strQry = " Select d0.pRowID, d0.EDIFileID, d0.IsMapped, d0.IsMapped0, d0.IsMapped1, d0.MappingString, d0.MapOkayUpto, " & _
            " " & _
            " ISNULL(d0.CustomerID,'') As CustomerID, d0.ClientName As CustomerName, " & _
            " ISNULL(d0.VendorID,'') As VendorID, d0.VendorName, " & _
            " ISNULL(d0.HasDepartment,-1) As HasDepartment, ISNULL(d0.DeptID,'') As DeptID, " & _
            " " & _
            " Convert(char(10),'') As DefaultColorID, Convert(char(10),'') As DefaultSizeID, " & _
            " Convert(int,0) As SamplingTnADays, Convert(int,0) As SamplingPaddingDays, getdate() as TnAEndDt, " & _
            " Convert(money,0) As DefaultCBM, Convert(money,0) As DefaultWeight, Convert(int,0) As DefaultWeightUnit, " & _
            " " & _
            " ISNULL(d0.SRItemID,'') As SRItemID, d0.ClientItemCode, d0.MasterClientItemCode, " & _
            " d0.VendorItemCode, d0.MasterVendorItemCode, d0.HTS, d0.MasterHTS, " & _
            " ISNULL(ItemMst.ItemNo,'') As ItemNo, Convert(varchar(100),'') As ItemRef, d0.Description as ItemDescr, " & _
            " ISNULL(ItemMst.ItemDescr,'') As MasterItemDescr, ISNULL(ItemMst.ProdID,'') As ProdID, " & _
            " ISNULL(gdProd.numVal2,0) As IsColor, ISNULL(d0.HasColors,-1) As HasColors, ISNULL(d0.SampleRequestID,'') As SampleRequestID, " & _
            " ISNULL(SRHdr.Status,0) As SampleRequestStatus, d0.SRStatus, " & _
            " ISNULL(d0.MOQUnitsID, '') as MOQUnitsID, d0.MOQUnits, " & _
            " ISNULL(ItemMst.BaseMatID,'') As ItemMstBaseMatID, ISNULL(ItemMst.UnitID,'') As ItemMstUnitID, " & _
            " ISNULL(ItemMst.ComposID,'') As ItemMstComposID, ISNULL(ItemMst.ComposDescr,'') As ItemMstComposDescr, " & _
            " " & _
            " ISNULL(d0.BaseMaterialID, '') as BaseMaterialID, d0.MaterialComposition as BaseMaterialName, " & _
            " ISNULL(d0.CompositionID, '') as CompositionID, d0.Composition as CompositionName, d0.MasterComposition As MasterCompositionName, " & _
            " " & _
            " ISNULL(d0.TeamID, '') as TeamID, ISNULL(d0.MRID, '') as MRID, Convert(char(10),'') As DefaultDesignerID, " & _
            " ISNULL(d0.SeasonID, '') as SeasonID, d0.Program as SeasonName, " & _
            " ISNULL(d0.BuyerID,'') As BuyerID, ISNULL(d0.QRID, '') as QRID, ISNULL(d0.LRID, '') as LRID, ISNULL(d0.QPAID, '') as QPAID, " & _
            " " & _
            " d0.Price, d0.MasterPrice, d0.MOQ, d0.MasterMOQ, " & _
            " ISNULL(d0.CurrencyID,'') As CurrencyID, d0.CurrencyName, " & _
            " ISNULL(d0.FOBPtID,'') As PriceTermID, d0.FOBPoint As PriceTermName, "

        ' ---- Logistic -----------------------------------------------------------
        strQry &= " ISNULL(d0.MeasurementUnitID,0) As MeasurementUnitID, d0.MeasurementUnit, " & _
            " ISNULL(d0.WeightUnitID,0) As WeightUnitID, d0.WeightUnit, " & _
            " ISNULL(d0.VolumeUnitID,0) As VolumeUnitID, d0.VolumeUnit, " & _
            " " & _
            " d0.ProductPackDescription, d0.MasterProductPackDescription, d0.ProductLength, d0.MasterProductLength, " & _
            " d0.ProductWidth, d0.MasterProductWidth, d0.ProductHeight, d0.MasterProductHeight, " & _
            " d0.ProductBarCodeType, d0.MasterProductBarCodeType, d0.ProductBarCode, d0.MasterProductBarCode, " & _
            " d0.ProductWeight, d0.MasterProductWeight, d0.ProductVolume, d0.MasterProductVolume, " & _
            " " & _
            " d0.UnitsPer20, d0.MasterUnitsPer20, d0.UnitsPer40, d0.MasterUnitsPer40, " & _
            " d0.UnitsPer40HC, d0.MasterUnitsPer40HC, d0.UnitsPer45, d0.MasterUnitsPer45, " & _
            " " & _
            " d0.InnerPackDescription, d0.MasterInnerPackDescription, d0.InnerPackingLength, d0.MasterInnerPackingLength, " & _
            " d0.InnerPackingWidth, d0.MasterInnerPackingWidth, d0.InnerPackingHeight, d0.MasterInnerPackingHeight, " & _
            " d0.InnerPackBarCodeType, d0.MasterInnerPackBarCodeType, d0.InnerPackBarCode, d0.MasterInnerPackBarCode, " & _
            " d0.InnerPackingGrossWeight, d0.MasterInnerPackingGrossWeight, d0.InnerPackingGrossVolume, d0.MasterInnerPackingGrossVolume, " & _
            " d0.InnerPackQuantity, d0.MasterInnerPackQuantity, d0.InnerPackingUnitsperInner, " & _
            " " & _
            " d0.MasterPackDescription, d0.MasterMasterPackDescription, d0.MasterPackingLength, d0.MasterMasterPackingLength, " & _
            " d0.MasterPackingWidth, d0.MasterMasterPackingWidth, d0.MasterPackingHeight, d0.MasterMasterPackingHeight, " & _
            " d0.MasterPackBarCodeType, d0.MasterMasterPackBarCodeType, d0.MasterPackBarCode, d0.MasterMasterPackBarCode, " & _
            " d0.MasterPackingGrossWeight, d0.MasterMasterPackingGrossWeight, d0.MasterPackingGrossVolume, d0.MasterMasterPackingGrossVolume, " & _
            " d0.MasterPackQuantity, d0.MasterMasterPackQuantity, " & _
            " " & _
            " d0.PalletPackDescription, d0.MasterPalletPackDescription, d0.PalletPackingLength, d0.MasterPalletPackingLength, " & _
            " d0.PalletPackingWidth, d0.MasterPalletPackingWidth, d0.PalletPackingHeight, d0.MasterPalletPackingHeight, " & _
            " d0.PalletBarCodeType, d0.MasterPalletBarCodeType, d0.PalletPackBarCode, d0.MasterPalletPackBarCode, " & _
            " d0.PalletPackingGrossWeight, d0.MasterPalletPackingGrossWeight, d0.PalletPackingGrossVolume, d0.MasterPalletPackingGrossVolume, " & _
            " d0.PalletPackQuantity, d0.MasterPalletPackQuantity, "
        ' -------------------------------------------------------------------------

        strQry &= " d0.ProductPicture, ISNULL(d0.ProductPictureAction,-1) As ProductPictureAction, ISNULL(d0.ProductPictureID,'') As ProductPictureID, " & _
            " d0.ProductPicture2, ISNULL(d0.ProductPicture2Action,-1) As ProductPicture2Action, ISNULL(d0.ProductPicture2ID,'') As ProductPicture2ID, " & _
            " d0.ProductPicture3, ISNULL(d0.ProductPicture3Action,-1) As ProductPicture3Action, ISNULL(d0.ProductPicture3ID,'') As ProductPicture3ID, " & _
            " " & _
            " d0.Comments, d0.MasterComments, ISNULL(d0.CommentAction,-1) As CommentAction, ISNULL(d0.SRCriticalRowId,'') As SRCriticalRowID, " & _
            " " & _
            " ColorCount = (Select Count(*) From EDIImportFileDataSR1 d1 Where d1.SR0RowID = d0.pRowID), " & _
            " IsMyTeam = (Select Count(*) From SubTeamDtl sd Where sd.SubTeamHdrID = d0.MRID And sd.UserID = '" & CommonFxn.User.ID & "'), " & _
            " pl.EDIType, sys.MainDescr as EDITypeDs, " & _
            " ISNULL(fl.EDIProfileID,'') As EDIProfileID, pl.ProfileName, " & _
            " fl.pRowID as FileLogID, ISNull(fl.EDIFileName,'') As EDIFileName, " & _
            " fl.ImportDt, fl.EDIFileCreationDate, fl.EDIFileModificationDate, fl.EDIFileSize, fl.EDIFileExtn, " & _
            " ISNULL((Select Top 1 ft.FileIcon From FileTypes ft Where ft.FileExtn = Upper(fl.EDIFileExtn)),'') As FileIcon, " & _
            " d0.recSkipDt, d0.recProcessDt, d0.recAddDt, d0.recUser, d0.recDt, ISNULL(um.UserName,'') As recUserName " & _
            " " & _
            " From EDIImportFileDataSR0 d0 " & _
            " Inner Join EDIUploadFileLog fl on fl.pRowID = d0.EDIFileID " & _
            " Inner Join EDIProfileHdr pl on pl.pRowID = fl.EDIProfileID " & _
            " Inner Join sysData22 sys on sys.GenID = '61' And sys.MainID = pl.EDIType " & _
            " " & _
            " left Join ItemMst ItemMst On ItemMst.pRowID = d0.SRItemID  " & _
            " Left Join GenMst gdProd On gdProd.pGenRowID = ItemMst.ProdID  " & _
            " " & _
            " Left Join SampleRqstHdr srHdr On srHdr.pRowID = d0.SampleRequestID  " & _
            " " & _
            " Left Join UserMaster um on um.pUserID = d0.recUser " & _
            " Where d0.pRowID = '" & strEDIRowID & "' "
        ds = CommonFxn.GetData(strQry)
        dtEDIHdr = ds.Tables(0)
        If dtEDIHdr.Rows.Count < 1 Then
            ErrorMessage = "The EDI Row Data cannot be found!"
            Return False
        End If
        If dtEDIHdr.Rows(0).Item("SampleRequestStatus") > 0 Then
            ErrorMessage = "Mark the " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01")) & " as OPEN before it can be Updated!"
            Return False
        End If
        ' ===============================================================================================

        ' ----- Validate Rights ---------------------------------------------------
        If blnProcess Or (blnProcessTeam And dtEDIHdr.Rows(0).Item("IsMyTeam") > 0) Then
        Else
            ErrorMessage = "DO not have rights to process the " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01"))
            Return False
        End If
        ' -------------------------------------------------------------------------

        ' ======== Load Addiional Data ==================================================================
        ' -- Load Color Details ---------------------------------------------------
        strQry = " Select d1.pRowID, ISNULL(d1.SRColorDtlID,'') As SRColorDtlID, IsMapped, MappingString, " & _
            " ISNULL(d1.ColorID,'') As ColorID, d1.ColorDescr, ISNULL(gdColor.MainDescr,'') As MasterColorDescr, " & _
            " src.ColorID As SRColorID, ISNULL(srColor.MainDescr,'') As SRColorDescr, 0 as recDirty " & _
            " From EDIImportFileDataSR1 d1 " & _
            " Left Join GenMst gdColor On gdColor.pGenRowID = d1.ColorID " & _
            " Left Join SampleRqstColor src On src.pRowID = d1.SRColorDtlID " & _
            " Left Join GenMst srColor On srColor.pGenRowID = src.ColorID " & _
            " Where d1.SR0RowID = '" & Trim(dtEDIHdr.Rows(0).Item("pRowID")) & "' " & _
            " Order by d1.pRowID "
        ' -------------------------------------------------------------------------
        ds = CommonFxn.GetData(strQry)
        dtEDIDtl = ds.Tables(0)
        ' ===============================================================================================

        Return True
    End Function
#End Region

#Region " Update Sample Request - Spiral "
    Public Function UpdateSampleRequest_Spiral(ByVal strEDIRowID As String, ByVal sProductPictureMultiple As String, ByVal sProductPictureMultipleAction As String, ByVal sProductPictureMultipleId As String) As Boolean
        Dim strNewSRID As String
        Dim ds As DataSet

        ' == Save Data ==========================================================================
        If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
            ErrorMessage = "Could not connect to Database, Contact Administrator!!!"
            Return False
        End If

        strNewSRID = ""
        strQry = "EXEC EDIXProcess_S_SM @pRowID = '" & strEDIRowID & "', @LocID ='" & CommonFxn.ApplicationValues.Item("Location") & "', @recUser ='" & CommonFxn.User.ID & "' "
        ds = CommonFxn.GetData(strQry)
        If Not IsNothing(ds) AndAlso ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 AndAlso Trim(ds.Tables(0).Rows(0).Item("SRID")) <> "" Then
            strNewSRID = Trim(ds.Tables(0).Rows(0).Item("SRID"))
        End If



        ' -- Save Product Pictures ------------------------------------------------
        If Not UpdateSRProductPictures_Spiral(strEDIRowID, strNewSRID, sProductPictureMultiple, sProductPictureMultipleAction, sProductPictureMultipleId) Then
            CommonFxn.ExecuteQuery("Rollback Tran")
            Return False
        End If
        ' -------------------------------------------------------------------------
        CommonFxn.ExecuteQuery("Commit Tran")
        ' =======================================================================================

        Return True
    End Function

    Private Function UpdateSRProductPictures_Spiral(ByVal strEDIRowID As String, ByVal strSRID As String, ByVal sProductPictureMultiple As String, ByVal sProductPictureMultipleAction As String, ByVal sProductPictureMultipleId As String) As Boolean
        If Trim(strEDIRowID) = "" OrElse Trim(strSRID) = "" OrElse Trim(sProductPictureMultiple) = "" Then Return True
        Dim strSQL, strNewRowID, xtr(), strFileName, strFileExtn, strFile, strFile1, strFile2, sImgIDs, sImage, sImageID, arrImage(), arrImageAction(), arrImageID() As String
        Dim iImageAction As Integer

        If Trim(sProductPictureMultiple) = "" OrElse Trim(sProductPictureMultipleAction) = "" Then Return True

        arrImage = Split(Trim(sProductPictureMultiple), "|")
        arrImageAction = Split(Trim(sProductPictureMultipleAction), "|")
        arrImageID = Split(Trim(sProductPictureMultipleId), "|")
        If arrImage.Length > arrImageAction.Length Then ReDim Preserve arrImageAction(arrImage.Length - 1)
        If arrImage.Length > arrImageID.Length Then ReDim Preserve arrImageID(arrImage.Length - 1)
        sImgIDs = ""
        For iLoop = 0 To arrImage.Length - 1
            sImage = Trim(arrImage(iLoop))
            iImageAction = Val(arrImageAction(iLoop))
            sImageID = Trim(arrImageID(iLoop))

            If Trim(sImage) = "" OrElse iImageAction <> 0 OrElse Trim(sImageID) <> "" Then
                sImgIDs &= IIf(Trim(sImgIDs) <> "", "|", "") & Trim(sImageID)
                Continue For
            End If

            ' -- Build File Name ------------------------------------------------------
            strNewRowID = CommonFxn.GenerateNewID("SampleRqstImage")
            xtr = Split(Trim(sImage), ".")
            If xtr.Length < 2 Then
                ErrorMessage = "Incorrect Image " & sImage
                Return False
            End If
            strFileExtn = Trim(xtr(UBound(xtr)))
            strFileName = strNewRowID & "." & strFileExtn
            ' -------------------------------------------------------------------------

            ' -- Upload Image ---------------------------------------------------------
            Try
                strFile2 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) _
                    & "SRImage\" & strFileName
                strFile1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) _
                    & "EDIImportImages\" & Trim(sImage)
                strFile = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) _
                    & "Images\" & Trim(strFileName)

                If System.IO.File.Exists(strFile1) Then
                    System.IO.File.Copy(strFile1, strFile2, True)
                    System.IO.File.Copy(strFile1, strFile, True)
                Else
                    ErrorMessage = "Could not locate the Image " & sImage
                    Return False
                End If
            Catch ex As Exception
                ErrorMessage = "Could not Copy the Image " & sImage & " - " & ex.Message
                Return False
            End Try
            ' -------------------------------------------------------------------------

            ' -- Insert Image Record --------------------------------------------------
            strSQL = "INSERT INTO SampleRqstImage (pRowID, LocID, SRID, Title, ImageName, ImageExtn, recAddUser, recUser) " & _
                " Values ('" & Trim(strNewRowID) & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                " '" & strSRID & "', '" & Replace(Trim(xtr(0)), "'", "''") & "', '" & Replace(Trim(strFileName), "'", "''") & "', " & _
                " '" & Replace(Trim(strFileExtn), "'", "''") & "', '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
            If CommonFxn.ExecuteQuery(strSQL) < 0 Then
                ErrorMessage = "Could not Insert Product Picture!"
                Return False
            End If
            ' -------------------------------------------------------------------------

            ' -- Update Sample Request ------------------------------------------------

            strSQL = "UPDATE SampleRqstHdr SET SRImageRowID = '" & Trim(strNewRowID) & "' WHERE pRowID = '" & strSRID & "' AND ISNULL(SRImageRowID,'') = '' "
            If CommonFxn.ExecuteQuery(strSQL) < 0 Then
                ErrorMessage = "Could not Update Sample Request!"
                Return False
            End If
            ' -------------------------------------------------------------------------
            strSQL = "UPDATE ItemMst SET ImageName = '" & Replace(Trim(strFileName), "'", "''") & "', " & _
                    " ImageExtn = '" & Replace(Trim(strFileExtn), "'", "''") & "', ImageRecDate = GETDATE(), ImageRecUser = '" & CommonFxn.User.ID & "' " & _
                    " WHERE pRowID = (SELECT SRItemID FROM EDIImportFileDataSR0 WHERE pRowID = '" & strEDIRowID & "') AND ISNULL(ImageName,'') = '' "
            If CommonFxn.ExecuteQuery(strSQL) < 0 Then
                ErrorMessage = "Could not Update Item Master!"
                Return False
            End If

            ' -------------------------------------------------------------------------

            sImgIDs &= IIf(Trim(sImgIDs) <> "", "|", "") & strNewRowID
        Next

        strSQL = "UPDATE EDIImportFileDataSR0 SET ProductPictureMultipleID = '" & sImgIDs & "' " & _
            " WHERE pRowID = '" & strEDIRowID & "' "
        If CommonFxn.ExecuteQuery(strSQL) < 0 Then
            ErrorMessage = "Could not Update Product Picture Details!"
            Return False
        End If

        Return True
    End Function
#End Region

#Region " Update Sample Request "
    Private Function UpdateSampleRequest(ByVal strEDIRowID As String) As Boolean
        Dim strNewSRID As String

        ' == Save Data ==========================================================================
        If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
            ErrorMessage = "Could not connect to Database, Contact Administrator!!!"
            Return False
        End If

        ' -- Save EDI Header ------------------------------------------------------
        If Trim(dtEDIHdr.Rows(0).Item("SampleRequestID")) = "" Then
            GetNewSRDefault()
            strNewSRID = CommonFxn.GenerateNewID("SampleRqstHdr")
            strQry = " Insert into SampleRqstHdr (pRowID, LocID, ProdID, ItemID, ColorID, SizeID, ItemDescr, " & _
                " CustomerID, CustDeptID, CustBuyerID, VendorID, " & _
                " MRTeam, TeamID, QRID, LRID, QPAID, DesignerID, CurrencyID, PriceTermID, SeasonID, " & _
                " RecvdDt, RqstDt, ReqdDt, VendorTargetDt, PaddingDays, TnADays, TnAEndDt, " & _
                " CustRefNo, VenRefNo, CustRefNo2, ICBM, IWT, SmplWeightUnit, " & _
                " recEnable, recDirty, recUser, recAddUser) " & _
                " values( '" & strNewSRID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("ProdID")) = "", "Null", "'" & Trim(dtEDIHdr.Rows(0).Item("ProdID")) & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("SRItemID")) = "", "Null", "'" & Trim(dtEDIHdr.Rows(0).Item("SRItemID")) & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("DefaultColorID")) = "", "Null", "'" & Trim(dtEDIHdr.Rows(0).Item("DefaultColorID")) & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("DefaultSizeID")) = "", "Null", "'" & Trim(dtEDIHdr.Rows(0).Item("DefaultSizeID")) & "'") & ", " & _
                " '" & Replace(dtEDIHdr.Rows(0).Item("ItemDescr"), "'", "''") & "', " & _
                " " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("CustomerID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("CustomerID") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("DeptID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("DeptID") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("BuyerID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("BuyerID") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("VendorID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("VendorID") & "'") & ", " & _
                " " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("MRID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("MRID") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("TeamID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("TeamID") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("QRID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("QRID") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("LRID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("LRID") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("QPAID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("QPAID") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("DefaultDesignerID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("DefaultDesignerID") & "'") & ", " & _
                " " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("CurrencyID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("CurrencyID") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("PriceTermID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("PriceTermID") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("SeasonID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("SeasonID") & "'") & ", " & _
                " " & _
                " getdate(), getdate(), DateAdd( d, " & (dtEDIHdr.Rows(0).Item("SamplingTnADays")) & ", getdate()), " & _
                " DateAdd( d, " & (dtEDIHdr.Rows(0).Item("SamplingTnADays") - dtEDIHdr.Rows(0).Item("SamplingPaddingDays")) & ", getdate()), " & _
                " " & dtEDIHdr.Rows(0).Item("SamplingPaddingDays") & ", " & dtEDIHdr.Rows(0).Item("SamplingTnADays") & ", " & _
                " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("TnAEndDt"), DateFormat), DateFormat) & ", " & _
                " " & _
                " '" & Replace(dtEDIHdr.Rows(0).Item("MasterClientItemCode"), "'", "''") & "', " & _
                " '" & Replace(dtEDIHdr.Rows(0).Item("MasterVendorItemCode"), "'", "''") & "', " & _
                " '" & Replace(dtEDIHdr.Rows(0).Item("MasterHTS"), "'", "''") & "', " & _
                " " & dtEDIHdr.Rows(0).Item("DefaultCBM") & ", " & _
                " " & dtEDIHdr.Rows(0).Item("DefaultWeight") & ", " & _
                " " & dtEDIHdr.Rows(0).Item("DefaultWeightUnit") & ", " & _
                " " & _
                " 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "') "
            If CommonFxn.ExecuteQuery(strQry, strNewSRID, "Insertion", "SampleRqstHdr") < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorMessage = "Could not Generate Sample Request!!"
                Return False
            End If
        Else
            strNewSRID = Trim(dtEDIHdr.Rows(0).Item("SampleRequestID"))
            strQry = " Update SampleRqstHdr set "

            If Trim(dtEDIHdr.Rows(0).Item("BuyerID")) <> "" Then strQry &= " CustBuyerID = '" & dtEDIHdr.Rows(0).Item("BuyerID") & "', "
            If Trim(dtEDIHdr.Rows(0).Item("QRID")) <> "" Then strQry &= " QRID = '" & dtEDIHdr.Rows(0).Item("QRID") & "', "
            If Trim(dtEDIHdr.Rows(0).Item("LRID")) <> "" Then strQry &= " LRID = '" & dtEDIHdr.Rows(0).Item("LRID") & "', "
            If Trim(dtEDIHdr.Rows(0).Item("QPAID")) <> "" Then strQry &= " QPAID = '" & dtEDIHdr.Rows(0).Item("QPAID") & "', "

            If Trim(dtEDIHdr.Rows(0).Item("CurrencyID")) <> "" Then strQry &= " CurrencyID = '" & dtEDIHdr.Rows(0).Item("CurrencyID") & "', "
            If Trim(dtEDIHdr.Rows(0).Item("PriceTermID")) <> "" Then strQry &= " PriceTermID = '" & dtEDIHdr.Rows(0).Item("PriceTermID") & "', "
            If Trim(dtEDIHdr.Rows(0).Item("SeasonID")) <> "" Then strQry &= " SeasonID = '" & dtEDIHdr.Rows(0).Item("SeasonID") & "', "

            If Trim(dtEDIHdr.Rows(0).Item("ItemDescr")) <> "" Then strQry &= " ItemDescr = '" & Replace(dtEDIHdr.Rows(0).Item("ItemDescr"), "'", "''") & "', "
            If Trim(dtEDIHdr.Rows(0).Item("MasterClientItemCode")) <> "" Then strQry &= " CustRefNo = '" & Replace(dtEDIHdr.Rows(0).Item("MasterClientItemCode"), "'", "''") & "', "
            If Trim(dtEDIHdr.Rows(0).Item("MasterVendorItemCode")) <> "" Then strQry &= " VenRefNo = '" & Replace(dtEDIHdr.Rows(0).Item("MasterVendorItemCode"), "'", "''") & "', "
            If Trim(dtEDIHdr.Rows(0).Item("MasterHTS")) <> "" Then strQry &= " CustRefNo2 = '" & Replace(dtEDIHdr.Rows(0).Item("MasterHTS"), "'", "''") & "', "

            strQry &= "  " & _
                " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                " Where pRowID = '" & strNewSRID & "' "
            If CommonFxn.ExecuteQuery(strQry, strNewSRID, "Updation", "SampleRqstHdr") < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorMessage = "Could not Update Header Information !!"
                Return False
            End If
        End If
        ' -------------------------------------------------------------------------

        ' -- Update Logistic Details ----------------------------------------------
        If Not UpdateSRLogisticDetails(strNewSRID) Then
            CommonFxn.ExecuteQuery("Rollback Tran")
            Return False
        End If
        ' -------------------------------------------------------------------------

        ' -- Save Color Details ---------------------------------------------------
        If Not UpdateSRColorDetails(strNewSRID) Then
            CommonFxn.ExecuteQuery("Rollback Tran")
            Return False
        End If
        ' -------------------------------------------------------------------------

        ' -- Save Price Details ---------------------------------------------------
        If Not UpdateSRPriceDetails(strNewSRID) Then
            CommonFxn.ExecuteQuery("Rollback Tran")
            Return False
        End If
        ' -------------------------------------------------------------------------

        ' -- Save Product Pictures ------------------------------------------------
        If Not UpdateSRProductPictures(strNewSRID) Then
            CommonFxn.ExecuteQuery("Rollback Tran")
            Return False
        End If
        ' -------------------------------------------------------------------------

        ' -- Save SR Comments -----------------------------------------------------
        If Not UpdateSRComments(strNewSRID) Then
            CommonFxn.ExecuteQuery("Rollback Tran")
            Return False
        End If
        ' -------------------------------------------------------------------------

        ' -- Update Item Master Details -------------------------------------------
        If Not UpdateSRItemDetails() Then
            CommonFxn.ExecuteQuery("Rollback Tran")
            Return False
        End If
        ' -------------------------------------------------------------------------

        ' -- Update EDI Data ------------------------------------------------------
        strQry = " Update EDIImportFileDataSR0 set SampleRequestID = '" & strNewSRID & "', " & _
            " recProcessDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
            " Where pRowID = '" & strEDIRowID & "' "
        If CommonFxn.ExecuteQuery(strQry) < 0 Then
            CommonFxn.ExecuteQuery("Rollback Tran")
            ErrorMessage = "Could not Mark EDI Information as processed!"
            Return False
        End If
        ' -------------------------------------------------------------------------

        CommonFxn.ExecuteQuery("Commit Tran")
        ' =======================================================================================

        Return True
    End Function
    Private Function UpdateSRColorDetails(ByVal strSRID As String) As Boolean
        Dim strSQL, strNewRowID As String
        Dim intLoop As Integer

        ' -- Add Color To Sample Request ------------------------------------------
        For intLoop = 0 To dtEDIDtl.Rows.Count - 1
            If Trim(dtEDIDtl.Rows(intLoop).Item("SRColorDtlID")) = "" Then
                strNewRowID = CommonFxn.GenerateNewID("SampleRqstColor")
                strSQL = "Insert into SampleRqstColor (pRowID, LocID, SRID, ColorID, recAddUser, recUser) " & _
                    " Values ('" & Trim(strNewRowID) & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strSRID & "', '" & Trim(dtEDIDtl.Rows(intLoop).Item("ColorID")) & "', " & _
                    " '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
                If CommonFxn.ExecuteQuery(strSQL) < 0 Then
                    ErrorMessage = "Could not Insert Sample Comments!"
                    Return False
                End If
            End If
        Next
        ' -------------------------------------------------------------------------
        Return True
    End Function
    Private Function UpdateSRProductPictures(ByVal strSRID As String) As Boolean
        If Not UpdateSROneProductPicture(strSRID, "ProductPicture") Then Return False
        If Not UpdateSROneProductPicture(strSRID, "ProductPicture2") Then Return False
        If Not UpdateSROneProductPicture(strSRID, "ProductPicture3") Then Return False

        Return True
    End Function
    Private Function UpdateSROneProductPicture(ByVal strSRID As String, ByVal strImage As String) As Boolean
        Dim strSQL, strNewRowID, xtr(), strFileName, strFileExtn, strFile1, strFile2 As String

        If Trim(dtEDIHdr.Rows(0).Item(strImage)) = "" Or dtEDIHdr.Rows(0).Item(strImage & "Action") < 0 Then Return True

        ' -- Build File Name ------------------------------------------------------
        If Trim(dtEDIHdr.Rows(0).Item("SampleRequestID")) = "" Or dtEDIHdr.Rows(0).Item(strImage & "Action") = 0 Or Trim(dtEDIHdr.Rows(0).Item(strImage & "ID")) = "" Then
            strNewRowID = CommonFxn.GenerateNewID("SampleRqstImage")
        Else
            strNewRowID = Trim(dtEDIHdr.Rows(0).Item(strImage & "ID"))
        End If
        xtr = Split(Trim(dtEDIHdr.Rows(0).Item(strImage)), ".")
        If xtr.Length < 2 Then
            ErrorMessage = "Incorrect Image " & strImage
            Return False
        End If
        strFileExtn = Trim(xtr(UBound(xtr)))
        strFileName = strNewRowID & "." & strFileExtn
        ' -------------------------------------------------------------------------

        ' -- Upload Image ---------------------------------------------------------
        Try
            strFile2 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) _
                & "SRImage\" & strFileName
            strFile1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) _
                & "EDIImportImages\" & Trim(dtEDIHdr.Rows(0).Item(strImage))

            If System.IO.File.Exists(strFile1) = True Then
                System.IO.File.Copy(strFile1, strFile2, True)
            Else
                ErrorMessage = "Could not locate the Image " & strImage
                Return False
            End If
        Catch ex As Exception
            ErrorMessage = "Could not Copy the Image " & strImage & " - " & ex.Message
            Return False
        End Try
        ' -------------------------------------------------------------------------

        ' -- Insert Image Record --------------------------------------------------
        If Trim(dtEDIHdr.Rows(0).Item("SampleRequestID")) = "" Or dtEDIHdr.Rows(0).Item(strImage & "Action") = 0 Or Trim(dtEDIHdr.Rows(0).Item(strImage & "ID")) = "" Then
            strSQL = "Insert into SampleRqstImage (pRowID, LocID, SRID, Title, ImageName, ImageExtn, recAddUser, recUser) " & _
                " Values ('" & Trim(strNewRowID) & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                " '" & strSRID & "', " & _
                " '" & Replace(Trim(xtr(0)), "'", "''") & "', " & _
                " '" & Replace(Trim(strFileName), "'", "''") & "', " & _
                " '" & Replace(Trim(strFileExtn), "'", "''") & "', " & _
                " '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
            If CommonFxn.ExecuteQuery(strSQL) < 0 Then
                ErrorMessage = "Could not Insert Product Picture!"
                Return False
            End If
            Return True
        End If
        ' -------------------------------------------------------------------------


        ' -- Update Image Record --------------------------------------------------
        strSQL = "Update SampleRqstImage Set " & _
            " ImageName = '" & Replace(Trim(strFileName), "'", "''") & "', " & _
            " ImageExtn = '" & Replace(Trim(strFileExtn), "'", "''") & "', " & _
            " recDt = getdate(), recUser =  '" & CommonFxn.User.ID & "' " & _
            " Where SRID = '" & strSRID & "' " & _
            "       And pRowID = '" & Trim(dtEDIHdr.Rows(0).Item(strImage & "ID")) & "' "
        If CommonFxn.ExecuteQuery(strSQL) < 0 Then
            ErrorMessage = "Could not Update Product Picture!"
            Return False
        End If
        ' -------------------------------------------------------------------------

        Return True
    End Function
    Private Function UpdateSRPriceDetails(ByVal strSRID As String) As Boolean
        Dim DataSet As DataSet
        Dim dblValue As Double

        ' -- Validate Rate -------------------------------------------------
        dblValue = dtEDIHdr.Rows(0).Item("MasterPrice")
        If dblValue <= 0 Then
            dblValue = Val(dtEDIHdr.Rows(0).Item("Price"))
            dtEDIHdr.Rows(0).Item("MasterPrice") = dblValue
        End If
        ' -------------------------------------------------------------------------

        If dtEDIHdr.Rows(0).Item("MasterPrice") <= 0 Then Return True

        ' -- Load SR Rate Detials -------------------------------------------------
        strQry = "Select pRowID, QtyVolDescr, QtyVolume, QuotedPrice " & _
              " From SampleRqstRate " & _
              " Where SRID = '" & Trim(dtEDIHdr.Rows(0).Item("SampleRequestID")) & "' " & _
              " Order by QtyVolDescr, QtyVolume "
        DataSet = CommonFxn.GetData(strQry)
        ' -------------------------------------------------------------------------

        ' -- Insert Price Slab, if No Slab in Existing SR -------------------------
        If Trim(dtEDIHdr.Rows(0).Item("SampleRequestID")) = "" Or DataSet.Tables(0).Rows.Count < 1 Then
            If dtEDIHdr.Rows(0).Item("MasterMOQ") > 0 Then
                If Not UpdateOneSRPriceDetails(strSRID, "", "<=", dtEDIHdr.Rows(0).Item("MasterMOQ"), 0) Then Return False
                If Not UpdateOneSRPriceDetails(strSRID, "", ">", dtEDIHdr.Rows(0).Item("MasterMOQ"), dtEDIHdr.Rows(0).Item("MasterPrice"), True) Then Return False
            Else
                If Not UpdateOneSRPriceDetails(strSRID, "", ">", 0, dtEDIHdr.Rows(0).Item("MasterPrice"), True) Then Return False
            End If
            Return True
        End If
        ' -------------------------------------------------------------------------

        ' -- Update Price Slab, if One One Slab in Existing SR --------------------
        If DataSet.Tables(0).Rows.Count = 1 Then
            If dtEDIHdr.Rows(0).Item("MasterMOQ") > 0 Then
                ' Update Old Row's Slab to <= MOQ
                If Not UpdateOneSRPriceDetails(strSRID, DataSet.Tables(0).Rows(0).Item("pRowID"), _
                     "<=", dtEDIHdr.Rows(0).Item("MasterMOQ"), DataSet.Tables(0).Rows(0).Item("QuotedPrice")) Then Return False
                ' Insert New Row with > MOQ & the price
                If Not UpdateOneSRPriceDetails(strSRID, "", _
                     ">", dtEDIHdr.Rows(0).Item("MasterMOQ"), dtEDIHdr.Rows(0).Item("MasterPrice")) Then Return False
            Else
                ' Update Old Row's Slab to > 0 & the price
                If Not UpdateOneSRPriceDetails(strSRID, DataSet.Tables(0).Rows(0).Item("pRowID"), _
                     ">", 0, dtEDIHdr.Rows(0).Item("MasterPrice")) Then Return False
            End If
            Return True
        End If
        ' -------------------------------------------------------------------------

        ' -- Update Price Slab, if More than 1 Slab in Existing SR, but NO MOQ ----
        If dtEDIHdr.Rows(0).Item("MasterMOQ") <= 0 Then
            ' Update First Slab with price w/o touching the Slab
            If Not UpdateOneSRPriceDetails(strSRID, DataSet.Tables(0).Rows(0).Item("pRowID"), _
                ">", DataSet.Tables(0).Rows(0).Item("QtyVolume"), _
                dtEDIHdr.Rows(0).Item("MasterPrice")) Then Return False
            Return True
        End If
        ' -------------------------------------------------------------------------

        ' - If More than One Slab in SR, but MOQ is lesser ------------------------
        If DataSet.Tables(0).Rows(0).Item("QtyVolume") > dtEDIHdr.Rows(0).Item("MasterMOQ") Then
            If Not UpdateOneSRPriceDetails(strSRID, DataSet.Tables(0).Rows(0).Item("pRowID"), _
                "<=", dtEDIHdr.Rows(0).Item("MasterMOQ"), _
                DataSet.Tables(0).Rows(0).Item("QuotedPrice")) Then Return False
            If Not UpdateOneSRPriceDetails(strSRID, "", _
                "<=", DataSet.Tables(0).Rows(0).Item("QtyVolume"), _
                dtEDIHdr.Rows(0).Item("MasterPrice")) Then Return False
            Return True
        End If
        ' -------------------------------------------------------------------------

        ' -- If More than One Slab in SR, but MOQ is more than Max Slab -----------
        If DataSet.Tables(0).Rows(DataSet.Tables(0).Rows.Count - 1).Item("QtyVolume") < dtEDIHdr.Rows(0).Item("MasterMOQ") Then
            If Not UpdateOneSRPriceDetails(strSRID, DataSet.Tables(0).Rows(DataSet.Tables(0).Rows.Count - 1).Item("pRowID"), _
                "<=", dtEDIHdr.Rows(0).Item("MasterMOQ"), _
                DataSet.Tables(0).Rows(DataSet.Tables(0).Rows.Count - 1).Item("QuotedPrice")) Then Return False
            If Not UpdateOneSRPriceDetails(strSRID, "", _
                ">", dtEDIHdr.Rows(0).Item("MasterMOQ"), _
                dtEDIHdr.Rows(0).Item("MasterPrice")) Then Return False
            Return True
        End If
        ' -------------------------------------------------------------------------

        ' -- If MOQ is the Max Slab -----------------------------------------------
        If DataSet.Tables(0).Rows(DataSet.Tables(0).Rows.Count - 2).Item("QtyVolume") = dtEDIHdr.Rows(0).Item("MasterMOQ") Then
            If Not UpdateOneSRPriceDetails(strSRID, DataSet.Tables(0).Rows(DataSet.Tables(0).Rows.Count - 2).Item("pRowID"), _
                "<=", dtEDIHdr.Rows(0).Item("MasterMOQ"), _
                DataSet.Tables(0).Rows(DataSet.Tables(0).Rows.Count - 2).Item("QuotedPrice")) Then Return False
            If Not UpdateOneSRPriceDetails(strSRID, DataSet.Tables(0).Rows(DataSet.Tables(0).Rows.Count - 1).Item("pRowID"), _
                ">", dtEDIHdr.Rows(0).Item("MasterMOQ"), _
                dtEDIHdr.Rows(0).Item("MasterPrice")) Then Return False
            Return True
        End If
        ' -------------------------------------------------------------------------

        ' -- Loop through the slabs to find & update ------------------------------
        Dim intLoop As Integer
        For intLoop = 0 To DataSet.Tables(0).Rows.Count - 2
            If DataSet.Tables(0).Rows(intLoop).Item("QtyVolume") = dtEDIHdr.Rows(0).Item("MasterMOQ") Then
                If Not UpdateOneSRPriceDetails(strSRID, DataSet.Tables(0).Rows(intLoop + 1).Item("pRowID"), _
                    "<=", dtEDIHdr.Rows(0).Item("MasterMOQ"), _
                    dtEDIHdr.Rows(0).Item("MasterPrice")) Then Return False
                Return True
            End If
            If DataSet.Tables(0).Rows(intLoop).Item("QtyVolume") > dtEDIHdr.Rows(0).Item("MasterMOQ") Then
                If Not UpdateOneSRPriceDetails(strSRID, "", _
                    "<=", dtEDIHdr.Rows(0).Item("MasterMOQ"), _
                    DataSet.Tables(0).Rows(intLoop).Item("QuotedPrice")) Then Return False
                If Not UpdateOneSRPriceDetails(strSRID, DataSet.Tables(0).Rows(intLoop).Item("pRowID"), _
                    "<=", DataSet.Tables(0).Rows(intLoop).Item("QtyVolume"), _
                    dtEDIHdr.Rows(0).Item("MasterPrice")) Then Return False
                Return True
            End If
        Next
        ' -------------------------------------------------------------------------

        Return True
    End Function
    Private Function UpdateOneSRPriceDetails(ByVal strSRID As String, ByVal strRateRowID As String, ByVal strSlabSymbol As String, ByVal dblMOQ As Double, ByVal dblQuotedPrice As Double, Optional ByVal IsDefault As Boolean = False) As Boolean
        Dim strSQL As String

        If Trim(strRateRowID) = "" Then
            strRateRowID = CommonFxn.GenerateNewID("SampleRqstRate")
            strSQL = "Insert into SampleRqstRate " & _
                " (pRowID, LocID, SRID, QtyVolDescr, QtyVolume, QuotedPrice, recAddUser, recUser) " & _
                " Values ('" & Trim(strRateRowID) & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                "  '" & strSRID & "', '" & Trim(strSlabSymbol) & "', " & _
                " " & Val(dblMOQ) & ", " & Val(dblQuotedPrice) & ", " & _
                " '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
        Else
            strSQL = "Update SampleRqstRate Set " & _
                " QtyVolDescr = '" & Trim(strSlabSymbol) & "', " & _
                " QtyVolume = " & Val(dblMOQ) & ", " & _
                " QuotedPrice =  " & Val(dblQuotedPrice) & ", " & _
                " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                " Where SRID = '" & Trim(strSRID) & "' And pRowID = '" & Trim(strRateRowID) & "' "
        End If
        If CommonFxn.ExecuteQuery(strSQL) < 0 Then
            ErrorMessage = "Could not Update Price Slab!"
            Return False
        End If

        If IsDefault Then
            strSQL = "Update SampleRqstHdr Set SRRateRowID = '" & strRateRowID & "' Where pRowID = '" & strSRID & "'"
            CommonFxn.ExecuteQuery(strSQL)
        End If

        Return True
    End Function
    Private Function UpdateSRLogisticDetails(ByVal strSRID As String) As Boolean
        Dim strSQL, strValue As String

        strSQL = ""

        ' -- Validate Logistic Details --------------------------------------------
        ValidateSRLogisticDetails()
        ' -------------------------------------------------------------------------

        ' -- Update Logistic Units ------------------------------------------------
        If dtEDIHdr.Rows(0).Item("WeightUnitID") >= 0 Then strSQL &= "OpWtDescr = " & Trim(dtEDIHdr.Rows(0).Item("WeightUnitID")) & ", "
        ' -------------------------------------------------------------------------

        ' -- Update Item Details --------------------------------------------------
        If dtEDIHdr.Rows(0).Item("MasterProductLength") > 0 And dtEDIHdr.Rows(0).Item("MasterProductWidth") > 0 And dtEDIHdr.Rows(0).Item("MasterProductHeight") > 0 Then
            strValue = Format(dtEDIHdr.Rows(0).Item("MeasurementUnitID"), "0") _
                & "x" & Format(dtEDIHdr.Rows(0).Item("MasterProductLength"), "0.##") _
                & "x" & Format(dtEDIHdr.Rows(0).Item("MasterProductWidth"), "0.##") _
                & "x" & Format(dtEDIHdr.Rows(0).Item("MasterProductHeight"), "0.##")
            strSQL &= "IDimn = '" & Replace(Trim(strValue), "'", "''") & "', "
        End If
        If Trim(dtEDIHdr.Rows(0).Item("MasterProductPackDescription")) <> "" Then strSQL &= "IDescr = '" & Replace(Trim(dtEDIHdr.Rows(0).Item("MasterProductPackDescription")), "'", "''") & "', "
        If Trim(dtEDIHdr.Rows(0).Item("MasterProductBarCodeType")) <> "" Then strSQL &= "UPC = '" & Replace(Trim(dtEDIHdr.Rows(0).Item("MasterProductBarCodeType")), "'", "''") & "', "
        If Trim(dtEDIHdr.Rows(0).Item("MasterProductBarCode")) <> "" Then strSQL &= "UPCValue = '" & Replace(Trim(dtEDIHdr.Rows(0).Item("MasterProductBarCode")), "'", "''") & "', "
        If dtEDIHdr.Rows(0).Item("MasterProductWeight") > 0 Then strSQL &= "IWt = " & Val(dtEDIHdr.Rows(0).Item("MasterProductWeight")) & ", "
        If dtEDIHdr.Rows(0).Item("MasterProductVolume") > 0 Then strSQL &= "ICBM = " & Val(dtEDIHdr.Rows(0).Item("MasterProductVolume")) & ", "
        ' -------------------------------------------------------------------------

        ' -- Update Inner Pack Details --------------------------------------------
        If dtEDIHdr.Rows(0).Item("MasterInnerPackingLength") > 0 And dtEDIHdr.Rows(0).Item("MasterInnerPackingWidth") > 0 And dtEDIHdr.Rows(0).Item("MasterInnerPackingHeight") > 0 Then
            strValue = Format(dtEDIHdr.Rows(0).Item("MeasurementUnitID"), "0") _
                & "x" & Format(dtEDIHdr.Rows(0).Item("MasterInnerPackingLength"), "0.##") _
                & "x" & Format(dtEDIHdr.Rows(0).Item("MasterInnerPackingWidth"), "0.##") _
                & "x" & Format(dtEDIHdr.Rows(0).Item("MasterInnerPackingHeight"), "0.##")
            strSQL &= "IPDimn = '" & Replace(Trim(strValue), "'", "''") & "', "
        End If
        If Trim(dtEDIHdr.Rows(0).Item("MasterInnerPackDescription")) <> "" Then strSQL &= "IPDescr = '" & Replace(Trim(dtEDIHdr.Rows(0).Item("MasterInnerPackDescription")), "'", "''") & "', "
        If Trim(dtEDIHdr.Rows(0).Item("MasterInnerPackBarCodeType")) <> "" Then strSQL &= "InnerBarCode = '" & Replace(Trim(dtEDIHdr.Rows(0).Item("MasterInnerPackBarCodeType")), "'", "''") & "', "
        If Trim(dtEDIHdr.Rows(0).Item("MasterInnerPackBarCode")) <> "" Then strSQL &= "InnerBarCodeValue = '" & Replace(Trim(dtEDIHdr.Rows(0).Item("MasterInnerPackBarCode")), "'", "''") & "', "
        If dtEDIHdr.Rows(0).Item("MasterInnerPackingGrossWeight") > 0 Then strSQL &= "IPWt = " & Val(dtEDIHdr.Rows(0).Item("MasterInnerPackingGrossWeight")) & ", "
        If dtEDIHdr.Rows(0).Item("MasterInnerPackingGrossVolume") > 0 Then strSQL &= "IPCBM = " & Val(dtEDIHdr.Rows(0).Item("MasterInnerPackingGrossVolume")) & ", "
        If dtEDIHdr.Rows(0).Item("MasterInnerPackQuantity") > 0 Then strSQL &= "IPQty = " & Val(dtEDIHdr.Rows(0).Item("MasterInnerPackQuantity")) & ", "
        ' -------------------------------------------------------------------------

        ' -- Update Master Pack Details -------------------------------------------
        If dtEDIHdr.Rows(0).Item("MasterMasterPackingLength") > 0 And dtEDIHdr.Rows(0).Item("MasterMasterPackingWidth") > 0 And dtEDIHdr.Rows(0).Item("MasterMasterPackingHeight") > 0 Then
            strValue = Format(dtEDIHdr.Rows(0).Item("MeasurementUnitID"), "0") _
                & "x" & Format(dtEDIHdr.Rows(0).Item("MasterMasterPackingLength"), "0.##") _
                & "x" & Format(dtEDIHdr.Rows(0).Item("MasterMasterPackingWidth"), "0.##") _
                & "x" & Format(dtEDIHdr.Rows(0).Item("MasterMasterPackingHeight"), "0.##")
            strSQL &= "OPDescr = '" & Replace(Trim(strValue), "'", "''") & "', "
        End If
        If Trim(dtEDIHdr.Rows(0).Item("MasterMasterPackDescription")) <> "" Then strSQL &= "OPDescr2 = '" & Replace(Trim(dtEDIHdr.Rows(0).Item("MasterMasterPackDescription")), "'", "''") & "', "
        If Trim(dtEDIHdr.Rows(0).Item("MasterMasterPackBarCodeType")) <> "" Then strSQL &= "MstPackBarCode = '" & Replace(Trim(dtEDIHdr.Rows(0).Item("MasterMasterPackBarCodeType")), "'", "''") & "', "
        If Trim(dtEDIHdr.Rows(0).Item("MasterMasterPackBarCode")) <> "" Then strSQL &= "MstPackBarCodeValue = '" & Replace(Trim(dtEDIHdr.Rows(0).Item("MasterMasterPackBarCode")), "'", "''") & "', "
        If dtEDIHdr.Rows(0).Item("MasterMasterPackingGrossWeight") > 0 Then strSQL &= "OPWt = " & Val(dtEDIHdr.Rows(0).Item("MasterMasterPackingGrossWeight")) & ", "
        If dtEDIHdr.Rows(0).Item("MasterMasterPackingGrossVolume") > 0 Then strSQL &= "OPCBM = " & Val(dtEDIHdr.Rows(0).Item("MasterMasterPackingGrossVolume")) & ", "
        If dtEDIHdr.Rows(0).Item("MasterMasterPackQuantity") > 0 Then strSQL &= "OPQty = " & Val(dtEDIHdr.Rows(0).Item("MasterMasterPackQuantity")) & ", "
        ' -------------------------------------------------------------------------

        ' -- Update Pallet Details ------------------------------------------------
        If dtEDIHdr.Rows(0).Item("MasterPalletPackingLength") > 0 And dtEDIHdr.Rows(0).Item("MasterPalletPackingWidth") > 0 And dtEDIHdr.Rows(0).Item("MasterPalletPackingHeight") > 0 Then
            strValue = Format(dtEDIHdr.Rows(0).Item("MeasurementUnitID"), "0") _
                & "x" & Format(dtEDIHdr.Rows(0).Item("MasterPalletPackingLength"), "0.##") _
                & "x" & Format(dtEDIHdr.Rows(0).Item("MasterPalletPackingWidth"), "0.##") _
                & "x" & Format(dtEDIHdr.Rows(0).Item("MasterPalletPackingHeight"), "0.##")
            strSQL &= "PalletDimn = '" & Replace(Trim(strValue), "'", "''") & "', "
        End If
        If Trim(dtEDIHdr.Rows(0).Item("MasterPalletPackDescription")) <> "" Then strSQL &= "PalletDescr = '" & Replace(Trim(dtEDIHdr.Rows(0).Item("MasterPalletPackDescription")), "'", "''") & "', "
        If Trim(dtEDIHdr.Rows(0).Item("MasterPalletBarCodeType")) <> "" Then strSQL &= "PalletBarCode = '" & Replace(Trim(dtEDIHdr.Rows(0).Item("MasterPalletBarCodeType")), "'", "''") & "', "
        If Trim(dtEDIHdr.Rows(0).Item("MasterPalletPackBarCode")) <> "" Then strSQL &= "PalletBarCodeValue = '" & Replace(Trim(dtEDIHdr.Rows(0).Item("MasterPalletPackBarCode")), "'", "''") & "', "
        If dtEDIHdr.Rows(0).Item("MasterPalletPackingGrossWeight") > 0 Then strSQL &= "PalletWt = " & Val(dtEDIHdr.Rows(0).Item("MasterPalletPackingGrossWeight")) & ", "
        If dtEDIHdr.Rows(0).Item("MasterPalletPackingGrossVolume") > 0 Then strSQL &= "PalletCBM = " & Val(dtEDIHdr.Rows(0).Item("MasterPalletPackingGrossVolume")) & ", "
        If dtEDIHdr.Rows(0).Item("MasterPalletPackQuantity") > 0 Then strSQL &= "PalletQty = " & Val(dtEDIHdr.Rows(0).Item("MasterPalletPackQuantity")) & ", "
        ' -------------------------------------------------------------------------

        ' -- Update Container Details ---------------------------------------------
        If dtEDIHdr.Rows(0).Item("MasterUnitsPer20") > 0 Then strSQL &= "ItQtyContainer1 = " & Val(dtEDIHdr.Rows(0).Item("MasterUnitsPer20")) & ", "
        If dtEDIHdr.Rows(0).Item("MasterUnitsPer40") > 0 Then strSQL &= "ItQtyContainer2 = " & Val(dtEDIHdr.Rows(0).Item("MasterUnitsPer40")) & ", "
        If dtEDIHdr.Rows(0).Item("MasterUnitsPer40HC") > 0 Then strSQL &= "ItQtyContainer3 = " & Val(dtEDIHdr.Rows(0).Item("MasterUnitsPer40HC")) & ", "
        If dtEDIHdr.Rows(0).Item("MasterUnitsPer45") > 0 Then strSQL &= "ItQtyContainer4 = " & Val(dtEDIHdr.Rows(0).Item("MasterUnitsPer45")) & ", "
        ' -------------------------------------------------------------------------

        If Trim(strSQL) = "" Then Return True

        ' -- Update Logistic Details ----------------------------------------------
        strSQL = " Update SampleRqstHdr set " & strSQL & " " & _
            " recDt=getdate(), recUser ='" & CommonFxn.User.ID & "' " & _
            " Where pRowID = '" & strSRID & "' "
        If CommonFxn.ExecuteQuery(strSQL) < 0 Then
            ErrorMessage = "Could not update Logistic Details!"
            Return False
        End If
        ' -------------------------------------------------------------------------

        Return True
    End Function
    Private Function UpdateSRComments(ByVal strSRID As String) As Boolean
        Dim strSQL, strNewRowID As String

        If Trim(dtEDIHdr.Rows(0).Item("MasterComments")) = "" Or dtEDIHdr.Rows(0).Item("CommentAction") < 0 Then Return True

        ' -- Insert Critical Comments ---------------------------------------------
        If Trim(dtEDIHdr.Rows(0).Item("SampleRequestID")) = "" Or dtEDIHdr.Rows(0).Item("CommentAction") = 0 Or Trim(dtEDIHdr.Rows(0).Item("SRCriticalRowID")) = "" Then
            strNewRowID = CommonFxn.GenerateNewID("SampleRqstCritical")
            strSQL = "Insert into SampleRqstCritical (pRowID, LocID, SRID, DefectDescr, DefectType, " & _
                " recDirty, recEnable, recAddUser, recUser) " & _
                " Values ('" & Trim(strNewRowID) & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                " '" & strSRID & "', " & _
                " '" & Replace(Trim(dtEDIHdr.Rows(0).Item("MasterComments")), "'", "''") & "', " & _
                " '00', 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
            If CommonFxn.ExecuteQuery(strSQL) < 0 Then
                ErrorMessage = "Could not Insert Sample Comments!"
                Return False
            End If
            Return True
        End If
        ' -------------------------------------------------------------------------

        ' -- Update Critical Comments ---------------------------------------------
        strSQL = "Update SampleRqstCritical Set " & _
            " DefectDescr = '" & Replace(Trim(dtEDIHdr.Rows(0).Item("MasterComments")), "'", "''") & "', " & _
            " recDt = getdate(), recUser =  '" & CommonFxn.User.ID & "' " & _
            " Where SRID = '" & strSRID & "' " & _
            "       And pRowID = '" & Trim(dtEDIHdr.Rows(0).Item("SRCriticalRowID")) & "' "
        If CommonFxn.ExecuteQuery(strSQL) < 0 Then
            ErrorMessage = "Could not Update Sample Comments!"
            Return False
        End If
        ' -------------------------------------------------------------------------

        Return True
    End Function
    Private Function UpdateSRItemDetails() As Boolean
        Dim strSQL As String

        strSQL = ""
        ' -- Update Units ---------------------------------------------------------
        If Trim(dtEDIHdr.Rows(0).Item("ItemMstUnitID")) = "" And Trim(dtEDIHdr.Rows(0).Item("MOQUnitsID")) <> "" Then
            strSQL &= "UnitID = '" & Trim(dtEDIHdr.Rows(0).Item("MOQUnitsID")) & "', "
        End If
        ' -------------------------------------------------------------------------

        ' -- Update Base Material ID ----------------------------------------------
        If Trim(dtEDIHdr.Rows(0).Item("ItemMstBaseMatID")) = "" And Trim(dtEDIHdr.Rows(0).Item("BaseMaterialID")) <> "" Then
            strSQL &= "BaseMatID = '" & Trim(dtEDIHdr.Rows(0).Item("BaseMaterialID")) & "', "
        End If
        ' -------------------------------------------------------------------------

        ' -- Update Composition ---------------------------------------------------
        If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~51")) < 1 Then
            If Trim(dtEDIHdr.Rows(0).Item("ItemMstComposID")) = "" And Trim(dtEDIHdr.Rows(0).Item("CompositionID")) <> "" Then
                strSQL &= "ComposID = '" & Trim(dtEDIHdr.Rows(0).Item("CompositionID")) & "', ComposDescr = '', "
            End If
        Else
            If Trim(dtEDIHdr.Rows(0).Item("ItemMstComposDescr")) = "" And Trim(dtEDIHdr.Rows(0).Item("MasterCompositionName")) <> "" Then
                strSQL &= "ComposID = null, ComposDescr = '" & Replace(Trim(dtEDIHdr.Rows(0).Item("MasterCompositionName")), "'", "''") & "', "
            End If
        End If
        ' -------------------------------------------------------------------------
        If Trim(strSQL) = "" Then Return True

        ' -- Update Item Master ---------------------------------------------------
        strSQL = " Update ItemMst set " & strSQL & " " & _
            " recDt=getdate(), recUser ='" & CommonFxn.User.ID & "' " & _
            " Where pRowID = '" & Trim(dtEDIHdr.Rows(0).Item("SRItemID")) & "' "
        If CommonFxn.ExecuteQuery(strSQL) < 0 Then
            ErrorMessage = "Could not update Item Master Details!"
            Return False
        End If
        ' -------------------------------------------------------------------------

        Return True
    End Function
    Private Sub GetNewSRDefault()
        Dim DataSet As DataSet
        Dim dtDate As Date

        ' -- Set First Color, if Applicable ---------------------------------------
        If dtEDIDtl.Rows.Count > 0 Then dtEDIHdr.Rows(0).Item("DefaultColorID") = dtEDIDtl.Rows(0).Item("ColorID")
        ' -------------------------------------------------------------------------

        ' -------- Get Default Size ID --------------------------------------------
        strQry = " Select ISNULL(gdSz.chrVal3,'') as DefaultSizeID, " & _
            " itm.IntroBy, itm.IntroCode, itm.CBM, itm.Weight, itm.WeightUnit " & _
            " From ItemMst itm " & _
            " Left join GenMst gdSz On gdSz.GenID='025' And gdSz.pGenRowID = itm.SizeGroupID " & _
            " Where itm.pRowID = '" & Trim(dtEDIHdr.Rows(0).Item("SRItemID")) & "' "
        DataSet = CommonFxn.GetData(strQry)
        If DataSet.Tables(0).Rows.Count > 0 Then
            dtEDIHdr.Rows(0).Item("DefaultSizeID") = Trim(DataSet.Tables(0).Rows(0).Item("DefaultSizeID"))
            dtEDIHdr.Rows(0).Item("DefaultCBM") = DataSet.Tables(0).Rows(0).Item("CBM")
            dtEDIHdr.Rows(0).Item("DefaultWeight") = DataSet.Tables(0).Rows(0).Item("Weight")
            dtEDIHdr.Rows(0).Item("DefaultWeightUnit") = DataSet.Tables(0).Rows(0).Item("WeightUnit")
            If Trim(dtEDIHdr.Rows(0).Item("MasterClientItemCode")) = "" And DataSet.Tables(0).Rows(0).Item("IntroBy") = 1 And Trim(DataSet.Tables(0).Rows(0).Item("IntroCode")) <> "" Then
                dtEDIHdr.Rows(0).Item("MasterClientItemCode") = DataSet.Tables(0).Rows(0).Item("IntroCode")
            ElseIf Trim(dtEDIHdr.Rows(0).Item("MasterVendorItemCode")) = "" And DataSet.Tables(0).Rows(0).Item("IntroBy") = 2 And Trim(DataSet.Tables(0).Rows(0).Item("IntroCode")) <> "" Then
                dtEDIHdr.Rows(0).Item("MasterVendorItemCode") = DataSet.Tables(0).Rows(0).Item("IntroCode")
            End If
        End If
        ' -------------------------------------------------------------------------

        ' -------- Get MR Team Head User As the Designer --------------------------
        strQry = " Select sd.pRowID As DefaultDesignerID " & _
            " From SubTeamDtl sd, SubTeamHdr sh " & _
            " Where sh.pRowID = sd.SubTeamHdrID And sh.HeadUserID = sd.UserID " & _
            " And sh.pRowID = '" & Trim(dtEDIHdr.Rows(0).Item("MRID")) & "' "
        DataSet = CommonFxn.GetData(strQry)
        If DataSet.Tables(0).Rows.Count > 0 Then
            dtEDIHdr.Rows(0).Item("DefaultDesignerID") = Trim(DataSet.Tables(0).Rows(0).Item("DefaultDesignerID"))
        End If
        ' -------------------------------------------------------------------------

        ' -------- Calculate Dates ------------------------------------------------
        strQry = " Select SamplingPaddingDays, SamplingTnADays From CompanyMaster "
        DataSet = CommonFxn.GetData(strQry)
        If DataSet.Tables(0).Rows.Count > 0 Then
            dtEDIHdr.Rows(0).Item("SamplingPaddingDays") = DataSet.Tables(0).Rows(0).Item("SamplingPaddingDays")
            dtEDIHdr.Rows(0).Item("SamplingTnADays") = DataSet.Tables(0).Rows(0).Item("SamplingTnADays")
            If dtEDIHdr.Rows(0).Item("SamplingTnADays") < dtEDIHdr.Rows(0).Item("SamplingPaddingDays") Then dtEDIHdr.Rows(0).Item("SamplingTnADays") = dtEDIHdr.Rows(0).Item("SamplingPaddingDays")
        End If

        dtDate = dtEDIHdr.Rows(0).Item("TnAEndDt")
        dtDate = dtDate.AddDays(dtEDIHdr.Rows(0).Item("SamplingTnADays") - dtEDIHdr.Rows(0).Item("SamplingPaddingDays"))
        dtDate = FrontObject.GetWorkingDay(dtDate, -1)
        dtEDIHdr.Rows(0).Item("TnAEndDt") = dtDate
        ' -------------------------------------------------------------------------

    End Sub
    Private Sub ValidateSRLogisticDetails()
        Dim dblValue As Double

        ' ----------- Measurement Unit ---------------------------------------------------
        If IsDBNull(dtEDIHdr.Rows(0).Item("MeasurementUnitID")) Then
            If "_cm_CM_cms_CMS_".Contains("_" & Trim(dtEDIHdr.Rows(0).Item("MeasurementUnit")) & "_") Then
                dtEDIHdr.Rows(0).Item("MeasurementUnitID") = "1"
            Else
                dtEDIHdr.Rows(0).Item("MeasurementUnitID") = "0"
            End If
        End If
        ' --------------------------------------------------------------------------------

        ' ----------- Description --------------------------------------------------------
        strValue = Trim(dtEDIHdr.Rows(0).Item("MasterProductPackDescription"))
        If Trim(strValue) = "" Then
            strValue = Trim(dtEDIHdr.Rows(0).Item("ProductPackDescription"))
            dtEDIHdr.Rows(0).Item("MasterProductPackDescription") = strValue
        End If
        ' --------------------------------------------------------------------------------

        ' ----------- Length -------------------------------------------------------------
        dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterProductLength"))
        If dblValue <= 0 Then
            dblValue = Val(dtEDIHdr.Rows(0).Item("ProductLength"))
            dtEDIHdr.Rows(0).Item("MasterProductLength") = dblValue
        End If
        ' --------------------------------------------------------------------------------

        ' ----------- Width --------------------------------------------------------------
        dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterProductWidth"))
        If dblValue <= 0 Then
            dblValue = Val(dtEDIHdr.Rows(0).Item("ProductWidth"))
            dtEDIHdr.Rows(0).Item("MasterProductWidth") = dblValue
        End If
        ' --------------------------------------------------------------------------------

        ' ----------- Height -------------------------------------------------------------
        dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterProductHeight"))
        If dblValue <= 0 Then
            dblValue = Val(dtEDIHdr.Rows(0).Item("ProductHeight"))
            dtEDIHdr.Rows(0).Item("MasterProductHeight") = dblValue
        End If
        ' --------------------------------------------------------------------------------

        ' ----------- Bar Code Type ------------------------------------------------------
        strValue = Trim(dtEDIHdr.Rows(0).Item("MasterProductBarCodeType"))
        If Trim(strValue) = "" Then strValue = Trim(dtEDIHdr.Rows(0).Item("ProductBarCodeType"))
        'If Trim(strValue) = "" Then strValue = "UPC"
        dtEDIHdr.Rows(0).Item("MasterProductBarCodeType") = strValue
        ' --------------------------------------------------------------------------------

        ' ----------- Bar Code -----------------------------------------------------------
        strValue = Trim(dtEDIHdr.Rows(0).Item("MasterProductBarCode"))
        If Trim(strValue) = "" Then
            strValue = Trim(dtEDIHdr.Rows(0).Item("ProductBarCode"))
            dtEDIHdr.Rows(0).Item("MasterProductBarCode") = strValue
        End If
        ' --------------------------------------------------------------------------------

        ' ----------- Weight -------------------------------------------------------------
        dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterProductWeight"))
        If dblValue <= 0 Then
            dblValue = Val(dtEDIHdr.Rows(0).Item("ProductWeight"))
            dtEDIHdr.Rows(0).Item("MasterProductWeight") = dblValue
        End If
        ' --------------------------------------------------------------------------------

        ' ----------- Volume -------------------------------------------------------------
        dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterProductVolume"))
        If dblValue <= 0 Then
            dblValue = Val(dtEDIHdr.Rows(0).Item("ProductVolume"))
            dtEDIHdr.Rows(0).Item("MasterProductVolume") = dblValue
        End If
        ' --------------------------------------------------------------------------------


        ' ----------- Loadability - 20 feet ----------------------------------------------
        dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterUnitsPer20"))
        If dblValue <= 0 Then
            dblValue = Val(dtEDIHdr.Rows(0).Item("UnitsPer20"))
            dtEDIHdr.Rows(0).Item("MasterUnitsPer20") = dblValue
        End If
        ' --------------------------------------------------------------------------------

        ' ----------- Loadability - 40 feet ----------------------------------------------
        dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterUnitsPer40"))
        If dblValue <= 0 Then
            dblValue = Val(dtEDIHdr.Rows(0).Item("UnitsPer40"))
            dtEDIHdr.Rows(0).Item("MasterUnitsPer40") = dblValue
        End If
        ' --------------------------------------------------------------------------------

        ' ----------- Loadability - 40 feet HQ -------------------------------------------
        dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterUnitsPer40HC"))
        If dblValue <= 0 Then
            dblValue = Val(dtEDIHdr.Rows(0).Item("UnitsPer40HC"))
            dtEDIHdr.Rows(0).Item("MasterUnitsPer40HC") = dblValue
        End If
        ' --------------------------------------------------------------------------------

        ' ----------- Loadability - 45 feet ----------------------------------------------
        dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterUnitsPer45"))
        If dblValue <= 0 Then
            dblValue = Val(dtEDIHdr.Rows(0).Item("UnitsPer45"))
            dtEDIHdr.Rows(0).Item("MasterUnitsPer45") = dblValue
        End If
        ' --------------------------------------------------------------------------------

        ' =================================================================================================================

        ' =========== Inner Pack ==========================================================================================


        ' ----------- Description --------------------------------------------------------
        strValue = Trim(dtEDIHdr.Rows(0).Item("MasterInnerPackDescription"))
        If Trim(strValue) = "" Then
            strValue = Trim(dtEDIHdr.Rows(0).Item("InnerPackDescription"))
            dtEDIHdr.Rows(0).Item("MasterInnerPackDescription") = strValue
        End If
        ' --------------------------------------------------------------------------------

        ' ----------- Length -------------------------------------------------------------
        dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterInnerPackingLength"))
        If dblValue <= 0 Then
            dblValue = Val(dtEDIHdr.Rows(0).Item("InnerPackingLength"))
            dtEDIHdr.Rows(0).Item("MasterInnerPackingLength") = dblValue
        End If
        ' --------------------------------------------------------------------------------

        ' ----------- Width --------------------------------------------------------------
        dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterInnerPackingWidth"))
        If dblValue <= 0 Then
            dblValue = Val(dtEDIHdr.Rows(0).Item("InnerPackingWidth"))
            dtEDIHdr.Rows(0).Item("MasterInnerPackingWidth") = dblValue
        End If
        ' --------------------------------------------------------------------------------

        ' ----------- Height -------------------------------------------------------------
        dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterInnerPackingHeight"))
        If dblValue <= 0 Then
            dblValue = Val(dtEDIHdr.Rows(0).Item("InnerPackingHeight"))
            dtEDIHdr.Rows(0).Item("MasterInnerPackingHeight") = dblValue
        End If
        ' --------------------------------------------------------------------------------

        ' ----------- Bar Code Type ------------------------------------------------------
        strValue = Trim(dtEDIHdr.Rows(0).Item("MasterInnerPackBarCodeType"))
        If Trim(strValue) = "" Then strValue = Trim(dtEDIHdr.Rows(0).Item("InnerPackBarCodeType"))
        'If Trim(strValue) = "" Then strValue = "UPC"
        dtEDIHdr.Rows(0).Item("MasterInnerPackBarCodeType") = strValue
        ' --------------------------------------------------------------------------------

        ' ----------- Bar Code -----------------------------------------------------------
        strValue = Trim(dtEDIHdr.Rows(0).Item("MasterInnerPackBarCode"))
        If Trim(strValue) = "" Then
            strValue = Trim(dtEDIHdr.Rows(0).Item("InnerPackBarCode"))
            dtEDIHdr.Rows(0).Item("MasterInnerPackBarCode") = strValue
        End If
        ' --------------------------------------------------------------------------------

        ' ----------- Weight -------------------------------------------------------------
        dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterInnerPackingGrossWeight"))
        If dblValue <= 0 Then
            dblValue = Val(dtEDIHdr.Rows(0).Item("InnerPackingGrossWeight"))
            dtEDIHdr.Rows(0).Item("MasterInnerPackingGrossWeight") = dblValue
        End If
        ' --------------------------------------------------------------------------------

        ' ----------- Volume -------------------------------------------------------------
        dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterInnerPackingGrossVolume"))
        If dblValue <= 0 Then
            dblValue = Val(dtEDIHdr.Rows(0).Item("InnerPackingGrossVolume"))
            dtEDIHdr.Rows(0).Item("MasterInnerPackingGrossVolume") = dblValue
        End If
        ' --------------------------------------------------------------------------------

        ' ----------- Qty ----------------------------------------------------------------
        dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterInnerPackQuantity"))
        If dblValue <= 0 Then
            dblValue = Val(dtEDIHdr.Rows(0).Item("InnerPackQuantity"))
            dtEDIHdr.Rows(0).Item("MasterInnerPackQuantity") = dblValue
        End If
        ' --------------------------------------------------------------------------------

        ' =================================================================================================================

        ' =========== Master Pack =========================================================================================


        ' ----------- Description --------------------------------------------------------
        strValue = Trim(dtEDIHdr.Rows(0).Item("MasterMasterPackDescription"))
        If Trim(strValue) = "" Then
            strValue = Trim(dtEDIHdr.Rows(0).Item("MasterPackDescription"))
            dtEDIHdr.Rows(0).Item("MasterMasterPackDescription") = strValue
        End If
        ' --------------------------------------------------------------------------------

        ' ----------- Length -------------------------------------------------------------
        dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterMasterPackingLength"))
        If dblValue <= 0 Then
            dblValue = Val(dtEDIHdr.Rows(0).Item("MasterPackingLength"))
            dtEDIHdr.Rows(0).Item("MasterMasterPackingLength") = dblValue
        End If
        ' --------------------------------------------------------------------------------

        ' ----------- Width --------------------------------------------------------------
        dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterMasterPackingWidth"))
        If dblValue <= 0 Then
            dblValue = Val(dtEDIHdr.Rows(0).Item("MasterPackingWidth"))
            dtEDIHdr.Rows(0).Item("MasterMasterPackingWidth") = dblValue
        End If
        ' --------------------------------------------------------------------------------

        ' ----------- Height -------------------------------------------------------------
        dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterMasterPackingHeight"))
        If dblValue <= 0 Then
            dblValue = Val(dtEDIHdr.Rows(0).Item("MasterPackingHeight"))
            dtEDIHdr.Rows(0).Item("MasterMasterPackingHeight") = dblValue
        End If
        ' --------------------------------------------------------------------------------

        ' ----------- Bar Code Type ------------------------------------------------------
        strValue = Trim(dtEDIHdr.Rows(0).Item("MasterMasterPackBarCodeType"))
        If Trim(strValue) = "" Then strValue = Trim(dtEDIHdr.Rows(0).Item("MasterPackBarCodeType"))
        'If Trim(strValue) = "" Then strValue = "UPC"
        dtEDIHdr.Rows(0).Item("MasterMasterPackBarCodeType") = strValue
        ' --------------------------------------------------------------------------------

        ' ----------- Bar Code -----------------------------------------------------------
        strValue = Trim(dtEDIHdr.Rows(0).Item("MasterMasterPackBarCode"))
        If Trim(strValue) = "" Then
            strValue = Trim(dtEDIHdr.Rows(0).Item("MasterPackBarCode"))
            dtEDIHdr.Rows(0).Item("MasterMasterPackBarCode") = strValue
        End If
        ' --------------------------------------------------------------------------------

        ' ----------- Weight -------------------------------------------------------------
        dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterMasterPackingGrossWeight"))
        If dblValue <= 0 Then
            dblValue = Val(dtEDIHdr.Rows(0).Item("MasterPackingGrossWeight"))
            dtEDIHdr.Rows(0).Item("MasterMasterPackingGrossWeight") = dblValue
        End If
        ' --------------------------------------------------------------------------------

        ' ----------- Volume -------------------------------------------------------------
        dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterMasterPackingGrossVolume"))
        If dblValue <= 0 Then
            dblValue = Val(dtEDIHdr.Rows(0).Item("MasterPackingGrossVolume"))
            dtEDIHdr.Rows(0).Item("MasterMasterPackingGrossVolume") = dblValue
        End If
        ' --------------------------------------------------------------------------------

        ' ----------- Qty ----------------------------------------------------------------
        dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterMasterPackQuantity"))
        If dblValue <= 0 Then
            dblValue = Val(dtEDIHdr.Rows(0).Item("MasterPackQuantity"))
            dtEDIHdr.Rows(0).Item("MasterMasterPackQuantity") = dblValue
        End If
        ' --------------------------------------------------------------------------------

        ' =================================================================================================================

        ' =========== Pallet ==============================================================================================


        ' ----------- Description --------------------------------------------------------
        strValue = Trim(dtEDIHdr.Rows(0).Item("MasterPalletPackDescription"))
        If Trim(strValue) = "" Then
            strValue = Trim(dtEDIHdr.Rows(0).Item("PalletPackDescription"))
            dtEDIHdr.Rows(0).Item("MasterPalletPackDescription") = dblValue
        End If
        ' --------------------------------------------------------------------------------

        ' ----------- Length -------------------------------------------------------------
        dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterPalletPackingLength"))
        If dblValue <= 0 Then
            dblValue = Val(dtEDIHdr.Rows(0).Item("PalletPackingLength"))
            dtEDIHdr.Rows(0).Item("MasterPalletPackingLength") = dblValue
        End If
        ' --------------------------------------------------------------------------------

        ' ----------- Width --------------------------------------------------------------
        dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterPalletPackingWidth"))
        If dblValue <= 0 Then
            dblValue = Val(dtEDIHdr.Rows(0).Item("PalletPackingWidth"))
            dtEDIHdr.Rows(0).Item("MasterPalletPackingWidth") = dblValue
        End If
        ' --------------------------------------------------------------------------------

        ' ----------- Height -------------------------------------------------------------
        dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterPalletPackingHeight"))
        If dblValue <= 0 Then
            dblValue = Val(dtEDIHdr.Rows(0).Item("PalletPackingHeight"))
            dtEDIHdr.Rows(0).Item("MasterPalletPackingHeight") = dblValue
        End If
        ' --------------------------------------------------------------------------------

        ' ----------- Bar Code Type ------------------------------------------------------
        strValue = Trim(dtEDIHdr.Rows(0).Item("MasterPalletBarCodeType"))
        If Trim(strValue) = "" Then strValue = Trim(dtEDIHdr.Rows(0).Item("PalletBarCodeType"))
        'If Trim(strValue) = "" Then strValue = "UPC"
        dtEDIHdr.Rows(0).Item("MasterPalletBarCodeType") = strValue
        ' --------------------------------------------------------------------------------

        ' ----------- Bar Code -----------------------------------------------------------
        strValue = Trim(dtEDIHdr.Rows(0).Item("MasterPalletPackBarCode"))
        If Trim(strValue) = "" Then
            strValue = Trim(dtEDIHdr.Rows(0).Item("PalletPackBarCode"))
            dtEDIHdr.Rows(0).Item("MasterPalletPackBarCode") = strValue
        End If
        ' --------------------------------------------------------------------------------

        ' ----------- Weight -------------------------------------------------------------
        dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterPalletPackingGrossWeight"))
        If dblValue <= 0 Then
            dblValue = Val(dtEDIHdr.Rows(0).Item("PalletPackingGrossWeight"))
            dtEDIHdr.Rows(0).Item("MasterPalletPackingGrossWeight") = dblValue
        End If
        ' --------------------------------------------------------------------------------

        ' ----------- Volume -------------------------------------------------------------
        dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterPalletPackingGrossVolume"))
        If dblValue <= 0 Then
            dblValue = Val(dtEDIHdr.Rows(0).Item("PalletPackingGrossVolume"))
            dtEDIHdr.Rows(0).Item("MasterPalletPackingGrossVolume") = dblValue
        End If
        ' --------------------------------------------------------------------------------

        ' ----------- Qty ----------------------------------------------------------------
        dblValue = Trim(dtEDIHdr.Rows(0).Item("MasterPalletPackQuantity"))
        If dblValue <= 0 Then
            dblValue = Val(dtEDIHdr.Rows(0).Item("PalletPackingGrossVolume"))
            dtEDIHdr.Rows(0).Item("MasterPalletPackQuantity") = dblValue
        End If
        ' --------------------------------------------------------------------------------

    End Sub
#End Region

#End Region

#Region " Process Purchase Order Data "
    Private Function ProcessPOHdr(ByVal strEDIRowID As String, Optional ByVal iWType As Integer = 0) As Boolean
        If Trim(strEDIRowID) = "" Then Return False

        '----- Load User Rights ---------------------------------------------------
        blnProcess = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "002")
        blnProcessTeam = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "004")
        ' -------------------------------------------------------------------------

        ' ----- Load EDI Data ------------------------------------------------
        If Not LoadPOEDIDetails(strEDIRowID) Then Return False
        ' --------------------------------------------------------------------

        ' ----- Validate EDI Data --------------------------------------------
        ' Varify, if ready to process
        If dtEDIHdr.Rows(0).Item("IsMapped") <> 1 _
                Or Not IsDBNull(dtEDIHdr.Rows(0).Item("recProcessDt")) _
                Or Not IsDBNull(dtEDIHdr.Rows(0).Item("recSkipDt")) Then
            ErrorMessage = "Could not process your request!"
            Return False
        End If

        ' Validate Mandatory Fields
        If Trim(dtEDIHdr.Rows(0).Item("CustomerID")) = "" _
                Or Trim(dtEDIHdr.Rows(0).Item("VendorID")) = "" _
                Or Trim(dtEDIHdr.Rows(0).Item("MRID")) = "" _
                Or Trim(dtEDIHdr.Rows(0).Item("TeamID")) = "" Then
            strValue = ""
            If Trim(dtEDIHdr.Rows(0).Item("CustomerID")) = "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & "Customer"
            If Trim(dtEDIHdr.Rows(0).Item("VendorID")) = "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & "Vendor"
            If Trim(dtEDIHdr.Rows(0).Item("MRID")) = "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & "M R"
            If Trim(dtEDIHdr.Rows(0).Item("TeamID")) = "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & "Team"
            ErrorMessage = strValue & " are manadatory fields.  Cannot update purchase order!"
            Return False
        End If
        ' --------------------------------------------------------------------

        ' ----- Update PO Table ----------------------------------------------
        If iWType > 0 Then
            If Not UpdatePurchaseOrder_Default(strEDIRowID, iWType) Then Return False
        Else
            If Not UpdatePurchaseOrder(strEDIRowID) Then Return False
        End If
        ' --------------------------------------------------------------------

        Return True
    End Function

#Region " Load Data "
    Private Function LoadPOEDIDetails(ByVal strEDIRowID As String) As Boolean
        Dim intExistingPOClosed As Int16

        ' ======== Load Header ==========================================================================
        strQry = " Select d0.pRowID, d0.EDIFileID, d0.IsMapped, d0.IsMapped0, d0.IsMapped1, d0.NewPO, " & _
            " d0.POType, ISNULL(d0.BuyerPOID,'') As BuyerPOID, ISNULL(d0.NewPOID,'') As NewPOID, " & _
            " d0.BuyerPONo, MasterBuyerPONo = (Case lTrim(rTrim(d0.MasterBuyerPONo)) When '' Then d0.BuyerPONo Else d0.MasterBuyerPONo End), " & _
            " d0.BuyerPODt, MasterBuyerPODt = (Case When d0.MasterBuyerPODt is null Then d0.BuyerPODt Else d0.MasterBuyerPODt End), " & _
            " d0.PORemarks, MasterPORemarks = (Case lTrim(rTrim(d0.MasterPORemarks)) When '' Then d0.PORemarks Else d0.MasterPORemarks End), " & _
            " d0.LCNo, MasterLCNo = (Case lTrim(rTrim(d0.MasterLCNo)) When '' Then d0.LCNo Else d0.MasterLCNo End), " & _
            " " & _
            " ISNULL(d0.CustomerID,'') As CustomerID, d0.CustomerName, ISNULL(cust.DisplayName,'') as MasterCustomerName, " & _
            " ISNULL(d0.DeptID,'') As DeptID, d0.DeptName, " & _
            " ISNULL(d0.BuyerID,'') As BuyerID, d0.BuyerName, " & _
            " ISNULL(d0.ShipToID,'') As ShipToID, d0.ShipToName, " & _
            " ISNULL(d0.BillToID,'') As BillToID, d0.BillToName, " & _
            " ISNULL(d0.VendorID,'') As VendorID, d0.VendorName, " & _
            " ISNULL(d0.VendorID2,'') As VendorID2, d0.VendorID2Name, " & _
            " ISNULL(d0.CompanyID,'') As CompanyID, d0.CompanyName, " & _
            " ISNULL(d0.ForwarderID,'') As ForwarderID, d0.ForwarderName, " & _
            " ISNULL(d0.NotifyID1,'') As NotifyID1, d0.NotifyID1Name, " & _
            " ISNULL(d0.NotifyID2,'') As NotifyID2, d0.NotifyID2Name, " & _
            " ISNULL(d0.WareHouse,'') As WareHouse, d0.WareHouseName, " & _
            " ISNULL(d0.ContainerID,'') As ContainerID, d0.ContainerName, " & _
             " ISNULL(d0.AgentID,'') As AgentID, d0.AgentName, " & _
            " ISNULL(d0.POCategoryID,'') As POCategoryID, d0.POCategoryName, " & _
            " ISNULL(d0.PaymentModeID,'') As PaymentModeID, d0.PaymentModeName, " & _
            " ISNULL(d0.VendorContactID,'') As VendorContactID, d0.VendorContactName, " & _
            " ISNULL(d0.Freight,0) As Freight,ISNULL(d0.FreightType,0) As FreightType, " & _
            " ISNULL(d0.Insurance,0) As Insurance,ISNULL(d0.InsuranceType,0) As InsuranceType, " & _
            " ISNULL(d0.Duty,0) As Duty,ISNULL(d0.DutyType,0) As DutyType, " & _
            " ISNULL(d0.Forwarding,0) As Forwarding,ISNULL(d0.ForwardingType,0) As ForwardingType, " & _
            " ISNULL(d0.Commission,0) As Commission,ISNULL(d0.CommissionType,0) As CommissionType, " & _
             " ISNULL(d0.Discount,0) As Discount,ISNULL(d0.DiscountType,0) As DiscountType, " & _
            " ISNULL(d0.OtherDeductions,0) As OtherDeductions,ISNULL(d0.OtherDeductionsType,0) As OtherDeductionsType, " & _
            " ISNULL(d0.AdvancePayment,0) As AdvancePayment,ISNULL(d0.AdvancePaymentType,0) As AdvancePaymentType, " & _
            " ISNULL(d0.HandlingCharges,0) As HandlingCharges,ISNULL(d0.HandlingChargesType,0) As HandlingChargesType, " & _
            " ISNULL(d0.RefNo,'') As RefNo, ISNULL(d0.RefName,'') As RefName,PaymentDate, " & _
            " ISNULL(d0.RevisionNumber,'') As RevisionNumber, ISNULL(d0.FileNumber,'') As FileNumber,ISNULL(d0.ProjectName,'') As ProjectName,ISNULL(d0.ContainerTEUDs,'') As ContainerTEUDs, " & _
            " ISNULL(d0.ContainerTEU,0) As ContainerTEU,ISNULL(d0.CBM,0) As CBM,ISNULL(d0.Weight,0) As Weight,ISNULL(d0.WeightUnit,0) As WeightUnit, " & _
            " " & _
            " ISNULL(d0.CurrencyID,'') As CurrencyID, d0.CurrencyName, " & _
            " ISNULL(d0.PayTermID,'') As PayTermID, d0.PayTermName, " & _
            " ISNULL(d0.PriceTermID,'') As PriceTermID, d0.PriceTermName, " & _
            " ISNULL(d0.ShipmentTermsID,'') As ShipmentTermsID, d0.ShipmentTermsName, " & _
            " ISNULL(d0.SeasonID,'') As SeasonID, d0.SeasonName, " & _
            " ISNULL(d0.POLevelID,'') As POLevelID, d0.POLevelName, " & _
            " " & _
            " ISNULL(d0.TeamID, '') as TeamID, d0.TeamName, " & _
            " ISNULL(d0.MRID, '') as MRID, d0.MRName, " & _
            " ISNULL(d0.QRID, '') as QRID, d0.QRName, " & _
            " ISNULL(d0.LRID, '') as LRID, d0.LRName, " & _
            " ISNULL(d0.QPAID, '') as QPAID, d0.QPAName, " & _
            " d0.PaddingDays, " & _
            " (Select Count(*) From SubTeamDtl sd Where sd.SubTeamHdrID = d0.MRID And sd.UserID = '" & CommonFxn.User.ID & "') as IsMyTeam, " & _
            " " & _
            " pl.EDIType, sys.MainDescr as EDITypeDs, " & _
            " ISNULL(fl.EDIProfileID,'') As EDIProfileID, pl.ProfileName, " & _
            " fl.pRowID as FileLogID, ISNull(fl.EDIFileName,'') As EDIFileName, " & _
            " fl.ImportDt, fl.EDIFileCreationDate, fl.EDIFileModificationDate, fl.EDIFileSize, fl.EDIFileExtn, " & _
            " ISNULL((Select Top 1 ft.FileIcon From FileTypes ft Where ft.FileExtn = Upper(fl.EDIFileExtn)),'') As FileIcon, " & _
            " d0.recSkipDt, d0.recProcessDt, d0.recAddDt, d0.recUser, d0.recDt, " & _
            " " & _
            " ISNULL(d0.VendorAcceptStatusID,'') As VendorAcceptStatusID, d0.VendorAcceptDate, ISNULL(d0.VendorAcceptStatusDs,'') As VendorAcceptStatusDs " & _
            " " & _
            " From EDIImportFileData0 d0 " & _
            " Inner Join EDIUploadFileLog fl on fl.pRowID = d0.EDIFileID " & _
            " Inner Join EDIProfileHdr pl on pl.pRowID = fl.EDIProfileID " & _
            " Inner Join sysData22 sys on sys.GenID = '61' And sys.MainID = pl.EDIType " & _
            " " & _
            " Left Join AssoHeader Cust On Cust.pRowID = d0.CustomerID " & _
            " Where d0.pRowID = '" & strEDIRowID & "' "
        ds = CommonFxn.GetData(strQry)
        dtEDIHdr = ds.Tables(0)
        If dtEDIHdr.Rows.Count < 1 Then
            ErrorMessage = "The EDI Row Data cannot be found!"
            Return False
        End If
        ' ===============================================================================================

        ' ----- Validate Rights ----------------------------------------------
        If blnProcess Or (blnProcessTeam And dtEDIHdr.Rows(0).Item("IsMyTeam") > 0) Then
        Else
            ErrorMessage = "DO not have rights to process purchase order"
            Return False
        End If
        ' --------------------------------------------------------------------

        ' ======== Load Addiional Data ==================================================================
        ' -- Load Existing PO Details ---------------------------------------------
        strQry = "Select d0.pRowID, d0.BuyerPONo, d0.BuyerPODt, d0.IIPoNo, d0.ReciptDate, " & _
            " d0.Status, d0.OrderType, d0.CustomerCode, d0.PORemarks, " & _
            " " & _
            " ISNULL(d0.CustomerID,'') As CustomerID, " & _
            " ISNULL(d0.DeptID,'') As DeptID, ISNULL(d0.BuyerID,'') As BuyerID, " & _
            " ISNULL(d0.VendorID,'') As VendorID, ISNULL(d0.MerchID,'') As VendorContactID, " & _
            " " & _
            " ISNULL(d0.CurrencyID,'') As CurrencyID, ISNULL(d0.ShipmentTerms,'') As ShipmentTermsID, " & _
            " ISNULL(d0.PaymentID,'') As PayTermID, ISNULL(d0.PriceTermID,'') As PriceTermID, " & _
            " " & _
            " ISNULL(d0.SeasonID,'') As SeasonID, ISNULL(d0.POLevelID,'') As POLevelID, " & _
            " d0.PaddingDays, d0.LCNo, " & _
            " ISNULL(d0.TeamID, '') as TeamID, " & _
            " ISNULL(d0.MRTeam, '') as MRID, ISNULL(d0.QRID, '') as QRID, " & _
            " ISNULL(d0.LRID, '') as LRID, ISNULL(d0.QPAID, '') as QPAID, " & _
            " " & _
            " ISNULL((Select Count(*) From POItemHdr " & _
            "           Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
            "           Inner Join POTnA on POTnA.POItemDtlRowID = POItemDtl.pRowID " & _
            "           Where POItemHdr.POID = d0.pRowID),0) As TnACount, " & _
            " " & _
            " ISNULL((Select Count(*) From POItemHdr " & _
            "           Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
            "           Inner Join QRPOItemdtl qItem on qItem.POItemDtlRowID = POItemDtl.pRowID " & _
            "           Where POItemHdr.POID = d0.pRowID),0) As InspectionCount, " & _
            " " & _
            " ISNULL((Select Count(*) From POItemHdr " & _
            "           Inner Join InvoicePoDtl on InvoicePoDtl.POItemHdrID = POItemHdr.pRowID " & _
            "           Where POItemHdr.POID = d0.pRowID),0) As InvoiceCount, " & _
            " " & _
            " d0.recAddDt, d0.recUser, d0.recDt " & _
            " " & _
            " From POHdr d0 " & _
            " Where d0.pRowID = '" & dtEDIHdr.Rows(0).Item("BuyerPOID") & "' "
        ' -------------------------------------------------------------------------

        ' -- Load EDI PO Item Details ---------------------------------------------
        strQry &= "          " & Chr(253) & "                " & _
            " Select d1.pRowID, ISNULL(d1.POItemHdrID,'') As POItemHdrID, ISNULL(d1.NewPOItemHdrID,'') As NewPOItemHdrID, " & _
            " d1.IsMapped, ISNULL(it.ProdID,'') As ProductID, ISNULL(gdProd.numVal2,0) As IsColor, " & _
            " ISNULL(d1.ItemID,'') As ItemID, ISNULL(it.ItemNo,'') As ItemNo, " & _
            " ISNULL(it.ItemDescr,'') As ItemDescr, ISNULL(it.SizeGroupID,'') As SizeGroupID, " & _
            " ISNULL(d1.ColorID,'') As ColorID, d1.ColorName, " & _
            " d1.CustomerItemRef, d1.CustomerItemDescr, d1.VendorItemRef, d1.Barcode, " & _
            " " & _
            " ISNULL(d1.UnitID,'') As UnitID, d1.UnitName, "
        If Trim(dtEDIHdr.Rows(0)("EDIProfileID")) = "DEL0000001" Then    'For Indian Inc on 29-Apr-2017
            strQry &= " d1.Qty, ISNULL(d1.MasterQty,d1.Qty) As MasterQty /*= (Case When d1.MasterQty = 0 Then d1.Qty Else d1.MasterQty End)*/, "
        Else
            strQry &= " d1.Qty, MasterQty = (Case When ISNULL(d1.MasterQty,0) = 0 Then d1.Qty Else d1.MasterQty End), "
        End If
        strQry &= " d1.Price, MasterPrice = (Case When d1.MasterPrice = 0 Then d1.Price Else d1.MasterPrice End), " & _
            " d1.DeliveryDt, MasterDeliveryDt = (Case When d1.MasterDeliveryDt is null Then d1.DeliveryDt Else d1.MasterDeliveryDt End), " & _
            " d1.ConfirmDelDt, MasterConfirmDelDt = (Case When d1.MasterConfirmDelDt is null Then d1.ConfirmDelDt Else d1.MasterConfirmDelDt End), " & _
            " d1.ExFactory, MasterExFactory = (Case When d1.MasterExFactory is null Then d1.ExFactory Else d1.MasterExFactory End), " & _
            " d1.ExtendedDt, MasterExtendedDt = (Case When d1.MasterExtendedDt is null Then d1.ExtendedDt Else d1.MasterExtendedDt End), " & _
            " d1.InDCDate, MasterInDCDate = (Case When d1.MasterInDCDate is null Then d1.InDCDate Else d1.MasterInDCDate End), " & _
            " d1.InStoreDate, MasterInStoreDate = (Case When d1.MasterInStoreDate is null Then d1.InStoreDate Else d1.MasterInStoreDate End), " & _
            " d1.LDP, MasterLDP = (Case When d1.MasterLDP = 0 Then d1.LDP Else d1.MasterLDP End), " & _
            " d1.IPQty, MasterIPQty = (Case When d1.MasterIPQty = 0 Then d1.IPQty Else d1.MasterIPQty End), " & _
            " d1.OPQty, MasterOPQty = (Case When d1.MasterOPQty = 0 Then d1.OPQty Else d1.MasterOPQty End), " & _
            " d1.Destination, MasterDestination = (Case lTrim(rTrim(d1.MasterDestination)) When '' Then d1.Destination Else d1.MasterDestination End), " & _
            " ISNULL(d1.ShipModeID,'') As ShipModeID, d1.ShipModeName, " & _
            " ISNULL(d1.PortofLoadingID,'') As PortofLoadingID, d1.PortofLoadingName, " & _
            " ISNULL(d1.PortofDischargeID,'') As PortofDischargeID, d1.PortofDischargeName, " & _
            "d1.Status, d1.StatusName, "

        If Trim(dtEDIHdr.Rows(0)("EDIProfileID")) = "DEL0000001" Then    'For Indian Inc on 29-Apr-2017 (If qty is 0 then status = cancel)
            strQry &= "  MasterStatus = Case When ISNULL(d1.MasterQty,d1.Qty) < 1 Then '50' Else (Case lTrim(rTrim(d1.MasterStatus)) When '' Then d1.Status Else d1.MasterStatus End) End, "
        Else
            strQry &= " MasterStatus = (Case lTrim(rTrim(d1.MasterStatus)) When '' Then d1.Status Else d1.MasterStatus End), "
        End If

        strQry &= " d1.UserAction, 0 as recDirty,Isnull(d1.BarCodeCaption,'') As BarCodeCaption,Isnull(d1.CustomerCommission,0) As CustomerCommission,Isnull(d1.VendorCommission,0) As VendorCommission, " & _
            " d1.ShipTargetDt,Isnull(d1.PurchasePrice,0) As PurchasePrice,Isnull(d1.QtyPerSet,0) As QtyPerSet,Isnull(d1.ItemDistribution,0) As ItemDistribution, " & _
            " d1.ETD,Isnull(d1.ItemDistributionvalue,0) As ItemDistributionvalue,Isnull(d1.itemquality,'') As itemquality,Isnull(d1.AgentCommission,0) As AgentCommission, " & _
            " Isnull(d1.AgentCommission,0) As AgentCommission,Isnull(d1.AgentCommission,0) As AgentCommission,Isnull(d1.AgentCommission,0) As AgentCommission, " & _
            " Isnull(d1.ConsigneePortID,'') As ConsigneePortID, ISNULL(d1.Attribute,'') As Attribute " & _
            " From EDIImportFileData1 d1 " & _
            " Left Join ItemMst it On it.pRowID = d1.ItemID " & _
            " Left Join GenMst gdProd on gdProd.GenID = '035' And gdProd.pGenRowID = it.ProdID " & _
            " Where d1.EDIData0ID = '" & dtEDIHdr.Rows(0).Item("pRowID") & "' " & _
            " Order by CustomerItemRef, ColorID "

        ' -------------------------------------------------------------------------
        ds = CommonFxn.GetData(strQry)
        dtPOHdr = ds.Tables(0)
        dtEDIDtl = ds.Tables(1)

        blnIsTnA = False : blnIsInspection = False : blnIsInvoice = False
        If dtEDIHdr.Rows(0).Item("NewPO") = 0 And dtPOHdr.Rows.Count > 0 Then
            blnIsTnA = dtPOHdr.Rows(0).Item("TnACount") > 0
            blnIsInspection = dtPOHdr.Rows(0).Item("InspectionCount") > 0
            blnIsInvoice = dtPOHdr.Rows(0).Item("InvoiceCount") > 0
        End If

        If dtEDIHdr.Rows(0).Item("NewPO") = 0 And dtPOHdr.Rows.Count > 0 Then
            If dtPOHdr.Rows(0).Item("Status") >= 50 Then intExistingPOClosed = 1
        End If
        ' ===============================================================================================

        If intExistingPOClosed > 0 Then
            ErrorMessage = "Mark the PO as OPEN before it can be Updated!"
            Return False
        End If
        Return True
    End Function
#End Region

#Region " Update Purchase Order "
    Private Function UpdatePurchaseOrder(ByVal strEDIRowID As String) As Boolean
        Dim strNewPOID, strValue, strPOTypeID, strCompanyID As String
        Dim colPODef As Collection

        strPOTypeID = "01"
        strCompanyID = CommonFxn.Company.Company.Item("AssoID")
        ' == Save Data ==========================================================================
        If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
            ErrorMessage = "Could not connect to Database, Contact Administrator!!!"
            Return False
        End If

        ' -- Save EDI Header ------------------------------------------------------
        If Trim(dtEDIHdr.Rows(0).Item("BuyerPOID")) = "" _
                Or Val(dtEDIHdr.Rows(0).Item("NewPO")) = 1 _
                Or dtPOHdr.Rows.Count < 1 Then
            strNewPOID = CommonFxn.GenerateNewID("POHdr")
            colPODef = GetNewPODefault(dtEDIHdr.Rows(0))
            strQry = " Insert into POHdr (pRowID, LocID, POType, BuyerPONo, BuyerPODt, IIPoNo, ReciptDate, " & _
                " CompanyID, CustomerID, DeptID, BuyerID, ShipTo, BillTo, VendorID, MerchID, MRTeam, TeamID, QRID, LRID, QPAID, " & _
                " CurrencyID, PaymentID, PriceTermID, ShipmentTerms, SeasonID, POLevelID, " & _
                " OrderType, PaddingDays, PORemarks, LCNo, CustomerCode, ColorID, Status, " & _
                " recAddDt, recEnable, recDirty, recUser, recAddUser) " & _
                " values( '" & strNewPOID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                " '" & strPOTypeID & "', '" & Replace(dtEDIHdr.Rows(0).Item("MasterBuyerPONo"), "'", "''") & "'," & _
                 " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("MasterBuyerPODt"), DateFormat), DateFormat) & ", " & _
                " '" & FrontObject.removeZeros(strNewPOID, 3) & "', " & _
                " getDate(), " & _
                " " & IIf(Trim(strCompanyID) = "", "Null", "'" & Trim(strCompanyID) & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("CustomerID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("CustomerID") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("DeptID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("DeptID") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("BuyerID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("BuyerID") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("ShipToID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("ShipToID") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("BillToID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("BillToID") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("VendorID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("VendorID") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("VendorContactID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("VendorContactID") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("MRID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("MRID") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("TeamID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("TeamID") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("QRID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("QRID") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("LRID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("LRID") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("QPAID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("QPAID") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("CurrencyID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("CurrencyID") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("PayTermID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("PayTermID") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("PriceTermID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("PriceTermID") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("ShipmentTermsID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("ShipmentTermsID") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("SeasonID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("SeasonID") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("POLevelID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("POLevelID") & "'") & ", " & _
                " '" & Trim(dtEDIHdr.Rows(0).Item("POType")) & "', " & _
                " " & Val(dtEDIHdr.Rows(0).Item("PaddingDays")) & ", " & _
                " '" & Replace(dtEDIHdr.Rows(0).Item("MasterPORemarks"), "'", "''") & "', " & _
                " '" & Replace(dtEDIHdr.Rows(0).Item("MasterLCNo"), "'", "''") & "', " & _
                " " & _
                " '" & Replace(colPODef.Item("CustomerCode"), "'", "''") & "', " & colPODef.Item("ColorID") & "," & _
                " " & colPODef.Item("Status") & ",  " & _
                " getDate(), 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "') "
            If CommonFxn.ExecuteQuery(strQry, strNewPOID, "Insertion", "POHdr") < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorMessage = "Could not Generate Purchase Order!!"
                Return False
            End If

            If Not CommonFxn.CodeGenerationLogic.GenerateNumber(IIf(Val(strPOTypeID) < 50, "21", "31"), strNewPOID) Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorMessage = "Could not Generate " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypeID) < 50, "72~21~21", "72~31~31"))) & "!!"
                Return False
            End If

            ' Save Color Code Value 
            strValue = CommonFxn.GenerateNewID("AssoColor")
            strQry = " Insert into AssoColor (pRowID, LocID, AssoID, AssoType, NewColorID, recDirty, recEnable, recUser, recAddDt, recDt ) " & _
                     " Values ('" & strValue & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                     " '" & strNewPOID & "', '21', " & colPODef.Item("ColorID") & ", " & _
                     " 1, 1, '" & CommonFxn.User.ID & "', getDate(), getdate())"
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorMessage = "Could not Insert the Color Code!!"
                Return False
            End If
        Else
            strNewPOID = Trim(dtEDIHdr.Rows(0).Item("BuyerPOID"))
            strQry = " Update POHdr set "
            If Trim(dtEDIHdr.Rows(0).Item("MasterBuyerPONo")) <> "" Then strQry &= " BuyerPONo = '" & Replace(dtEDIHdr.Rows(0).Item("MasterBuyerPONo"), "'", "''") & "', "
            If Not IsDBNull(dtEDIHdr.Rows(0).Item("MasterBuyerPODt")) Then strQry &= " BuyerPODt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("MasterBuyerPODt"), DateFormat), DateFormat) & ", "
            If Trim(dtEDIHdr.Rows(0).Item("MasterPORemarks")) <> "" Then strQry &= " PORemarks = '" & Replace(dtEDIHdr.Rows(0).Item("MasterPORemarks"), "'", "''") & "', "
            If Trim(dtEDIHdr.Rows(0).Item("MasterLCNo")) <> "" Then strQry &= " LCNo = '" & Replace(dtEDIHdr.Rows(0).Item("MasterLCNo"), "'", "''") & "', "

            If Not blnIsInspection And Not blnIsInvoice Then
                If Trim(dtEDIHdr.Rows(0).Item("CustomerID")) <> "" Then strQry &= " CustomerID = '" & dtEDIHdr.Rows(0).Item("CustomerID") & "', "
                If Trim(dtEDIHdr.Rows(0).Item("VendorID")) <> "" Then strQry &= " VendorID = '" & dtEDIHdr.Rows(0).Item("VendorID") & "', "
            End If

            If Not blnIsTnA And Not blnIsInspection And Not blnIsInvoice Then
                If Trim(dtEDIHdr.Rows(0).Item("MRID")) <> "" Then strQry &= " MRTeam = '" & dtEDIHdr.Rows(0).Item("MRID") & "', "
                If Trim(dtEDIHdr.Rows(0).Item("TeamID")) <> "" Then strQry &= " TeamID = '" & dtEDIHdr.Rows(0).Item("TeamID") & "', "
                If Trim(dtEDIHdr.Rows(0).Item("QRID")) <> "" Then strQry &= " QRID = '" & dtEDIHdr.Rows(0).Item("QRID") & "', "
                If Trim(dtEDIHdr.Rows(0).Item("LRID")) <> "" Then strQry &= " LRID = '" & dtEDIHdr.Rows(0).Item("LRID") & "', "
                If Trim(dtEDIHdr.Rows(0).Item("QPAID")) <> "" Then strQry &= " QPAID = '" & dtEDIHdr.Rows(0).Item("QPAID") & "', "
            End If

            If Trim(dtEDIHdr.Rows(0).Item("DeptID")) <> "" Then strQry &= " DeptID = '" & dtEDIHdr.Rows(0).Item("DeptID") & "', "
            If Trim(dtEDIHdr.Rows(0).Item("BuyerID")) <> "" Then strQry &= " BuyerID = '" & dtEDIHdr.Rows(0).Item("BuyerID") & "', "
            If Trim(dtEDIHdr.Rows(0).Item("ShipToID")) <> "" Then strQry &= " ShipTo = '" & dtEDIHdr.Rows(0).Item("ShipToID") & "', "
            If Trim(dtEDIHdr.Rows(0).Item("BillToID")) <> "" Then strQry &= " BillTo = '" & dtEDIHdr.Rows(0).Item("BillToID") & "', "
            If Trim(dtEDIHdr.Rows(0).Item("VendorContactID")) <> "" Then strQry &= " MerchID = '" & dtEDIHdr.Rows(0).Item("VendorContactID") & "', "

            If Trim(dtEDIHdr.Rows(0).Item("CurrencyID")) <> "" Then strQry &= " CurrencyID = '" & dtEDIHdr.Rows(0).Item("CurrencyID") & "', "
            If Trim(dtEDIHdr.Rows(0).Item("PayTermID")) <> "" Then strQry &= " PaymentID = '" & dtEDIHdr.Rows(0).Item("PayTermID") & "', "
            If Trim(dtEDIHdr.Rows(0).Item("PriceTermID")) <> "" Then strQry &= " PriceTermID = '" & dtEDIHdr.Rows(0).Item("PriceTermID") & "', "
            If Trim(dtEDIHdr.Rows(0).Item("ShipmentTermsID")) <> "" Then strQry &= " ShipmentTerms = '" & dtEDIHdr.Rows(0).Item("ShipmentTermsID") & "', "
            If Trim(dtEDIHdr.Rows(0).Item("SeasonID")) <> "" Then strQry &= " SeasonID = '" & dtEDIHdr.Rows(0).Item("SeasonID") & "', "
            If Trim(dtEDIHdr.Rows(0).Item("POLevelID")) <> "" Then strQry &= " POLevelID = '" & dtEDIHdr.Rows(0).Item("POLevelID") & "', "

            strQry &= "  " & _
                " OrderType = '" & Trim(dtEDIHdr.Rows(0).Item("POType")) & "', " & _
                " PaddingDays = " & Val(dtEDIHdr.Rows(0).Item("PaddingDays")) & ", " & _
                " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                " Where pRowID = '" & strNewPOID & "' "
            If CommonFxn.ExecuteQuery(strQry, strNewPOID, "Updation", "POHdr") < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorMessage = "Could not Update Header Information !!"
                Return False
            End If
            POFxn.InsertModLog(dtEDIHdr.Rows(0), dtPOHdr.Rows(0), "MasterBuyerPONo", "BuyerPONo", "021", strNewPOID, "POHdr", "Buyer PO No. changed from #old# to #new#")
            'POFxn.InsertModLog(dtEDIHdr.Rows(0), dtPOHdr.Rows(0), "MasterBuyerPODt", "BuyerPODt", "022", strNewPOID, "POHdr", "Buyer PO date changed from #old# to #new#", "D", DateFormat)
            POFxn.InsertModLog(dtEDIHdr.Rows(0), dtPOHdr.Rows(0), "MasterBuyerPODt", "BuyerPODt", "022", strNewPOID, "POHdr", "Buyer PO date changed from #old# to #new#", "D")
        End If
        ' -------------------------------------------------------------------------

        ' -- Save EDI Details -----------------------------------------------------
        If Not UpdatePOItemDetails(strNewPOID) Then
            CommonFxn.ExecuteQuery("Rollback Tran")
            Return False
        End If
        ' -------------------------------------------------------------------------

        ' -- Update Item Repeat Status --------------------------------------------
        strQry = "UPDATE POItemHdr SET ItemRepeat =  dbo.IsSKURepeat(pRowID) " & _
            " WHERE ItemRepeat is null AND POID = '" & strNewPOID & "' "
        CommonFxn.ExecuteQuery(strQry)
        ' -------------------------------------------------------------------------

        ' -- Update EDI Data ------------------------------------------------------
        strQry = " Update EDIImportFileData0 set NewPOID = '" & strNewPOID & "', " & _
            " recProcessDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
            " Where pRowID = '" & strEDIRowID & "' "
        If CommonFxn.ExecuteQuery(strQry) < 0 Then
            CommonFxn.ExecuteQuery("Rollback Tran")
            ErrorMessage = "Could not Mark EDI Information as processed!"
            Return False
        End If
        ' -------------------------------------------------------------------------

        CommonFxn.ExecuteQuery("Commit Tran")
        ' =======================================================================================

        Return True
    End Function
    Private Function UpdatePOItemDetails(ByVal strPOID As String) As Boolean
        Dim sreNewPOItemHdrID, sreNewPOItemDtlID, strQry As String
        Dim intLoop, intStatus As Integer
        Dim dblCommissionCustomerPage, dblCommissionVendorPage As Double

        For intLoop = 0 To dtEDIDtl.Rows.Count - 1
            If dtEDIDtl.Rows(intLoop).Item("UserAction") >= 0 Then
                intStatus = 0
                ' -- Load Commission %age -------------------------------------------------
                dblCommissionCustomerPage = POFxn.GetCommissionPage("01", dtEDIHdr.Rows(0).Item("CustomerID"), dtEDIHdr.Rows(0).Item("DeptID"), dtEDIDtl.Rows(intLoop).Item("ProductID"))
                dblCommissionVendorPage = POFxn.GetCommissionPage("02", dtEDIHdr.Rows(0).Item("VendorID"), "", dtEDIDtl.Rows(intLoop).Item("ProductID"))
                ' -------------------------------------------------------------------------

                ' -- Load Existing PO Item Details ----------------------------------------
                sreNewPOItemHdrID = Trim(dtEDIDtl.Rows(intLoop).Item("POItemHdrID"))
                strQry = " Select d1.pRowID, d1.POID, ISNULL(gdProd.numVal2,0) As IsColor, " & _
                    " ISNULL(d1.ItemID,'') As ItemID, " & _
                    " ISNULL(d1.ColorID,'') As ColorID, " & _
                    " d1.CustomerItemRef, d1.CustomerItemDescr, d1.VendorItemRef, d1.UPCNo As Barcode, " & _
                    " d1.Qty, ISNULL(d1.ShippedQty,0) As ShippedQty, d1.Price, " & _
                    " d1.DeliveryDt, d1.ConfirmDelDt, d1.ExFactory, d1.ExtendedDt, d1.InDCDate, d1.InStoreDate, " & _
                    " d1.LDP, d1.IPQty, d1.OPQty, d1.Destination, ISNULL(d1.ShipModeID,'') As ShipModeID, " & _
                    " ISNULL(d1.PortofLoadingID,'') As PortofLoadingID, ISNULL(d1.PortofDischargeID,'') As PortofDischargeID, " & _
                    " " & _
                    " (Select Max(POItemDtl.EndDt) From POItemDtl Where POItemDtl.POItemHdrID = d1.pRowID) As MinConfirmDelDt, " & _
                    " (Select Count(*) From POItemHdrDeliveryExtension DlyExtn Where DlyExtn.POItemHdrID = d1.pRowID) As NoOfExtension, " & _
                    " " & _
                    " d1.Status, 0 As IsMapped " & _
                    " From POItemHdr d1 " & _
                    " Left Join ItemMst it On it.pRowID = d1.ItemID " & _
                    " Left Join GenMst gdProd on gdProd.GenID = '035' And gdProd.pGenRowID = it.ProdID " & _
                    " Where d1.POID = '" & strPOID & "' And d1.pRowID = '" & sreNewPOItemHdrID & "' " & _
                    " Order by CustomerItemRef, ColorID "
                ds = CommonFxn.GetData(strQry)
                ' -------------------------------------------------------------------------

                If ds.Tables(0).Rows.Count < 1 Then
                    ' -- Insert PO Item Header Details ----------------------------------------
                    sreNewPOItemHdrID = CommonFxn.GenerateNewID("POItemHdr")
                    strQry = " Insert into POItemHdr(pRowID, LocID, POID, ItemID, ColorID, SizeGroupID, " & _
                        " ItemSet, CustomerItemRef, CustomerItemDescr, VendorItemRef, UPCNo, BarCodeCaption, " & _
                        " CommissionCustomerPage, CommissionVendorPage, Qty, Price, LDP, IPQty, OPQty, " & _
                        " DeliveryDt, ConfirmDelDt, ETD, ExFactory, " & _
                        " UnitID, ShipModeID, PortofLoadingID, PortofDischargeID, Destination, " & _
                        " Status, recDirty, recEnable, recUser) " & _
                        " values ( '" & sreNewPOItemHdrID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & strPOID & "', " & _
                        " " & IIf(Trim(dtEDIDtl.Rows(intLoop).Item("ItemID")) = "", "Null", "'" & dtEDIDtl.Rows(intLoop).Item("ItemID") & "'") & ", " & _
                        " " & IIf(Trim(dtEDIDtl.Rows(intLoop).Item("ColorID")) = "", "Null", "'" & dtEDIDtl.Rows(intLoop).Item("ColorID") & "'") & ", " & _
                        " " & IIf(Trim(dtEDIDtl.Rows(intLoop).Item("SizeGroupID")) = "", "Null", "'" & dtEDIDtl.Rows(intLoop).Item("SizeGroupID") & "'") & ", " & _
                        " '" & Replace(FrontObject.removeZeros(dtEDIDtl.Rows(intLoop).Item("ItemNo")), "'", "''") & "', " & _
                        " '" & Replace(dtEDIDtl.Rows(intLoop).Item("CustomerItemRef"), "'", "''") & "', " & _
                        " '" & Replace(Replace(Replace(dtEDIDtl.Rows(intLoop).Item("CustomerItemDescr"), "'", "''"), "&#", ""), "&@", "") & "', " & _
                        " '" & Replace(dtEDIDtl.Rows(intLoop).Item("VendorItemRef"), "'", "''") & "', " & _
                        " '" & Replace(dtEDIDtl.Rows(intLoop).Item("BarCode"), "'", "''") & "', " & _
                        " 'UPC', " & dblCommissionCustomerPage & ", " & dblCommissionVendorPage & ", " & _
                        " " & dtEDIDtl.Rows(intLoop).Item("MasterQty") & ", " & _
                        " " & dtEDIDtl.Rows(intLoop).Item("MasterPrice") & ", " & _
                        " " & dtEDIDtl.Rows(intLoop).Item("MasterLDP") & ", " & _
                        " " & dtEDIDtl.Rows(intLoop).Item("MasterIPQty") & ", " & _
                        " " & dtEDIDtl.Rows(intLoop).Item("MasterOPQty") & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIDtl.Rows(intLoop).Item("MasterDeliveryDt"), DateFormat), DateFormat) & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIDtl.Rows(intLoop).Item("MasterConfirmDelDt"), DateFormat), DateFormat) & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIDtl.Rows(intLoop).Item("MasterConfirmDelDt"), DateFormat), DateFormat) & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIDtl.Rows(intLoop).Item("MasterExFactory"), DateFormat), DateFormat) & ", " & _
                        " " & IIf(Trim(dtEDIDtl.Rows(intLoop).Item("UnitID")) = "", "Null", "'" & dtEDIDtl.Rows(intLoop).Item("UnitID") & "'") & ", " & _
                        " " & IIf(Trim(dtEDIDtl.Rows(intLoop).Item("ShipModeID")) = "", "Null", "'" & dtEDIDtl.Rows(intLoop).Item("ShipModeID") & "'") & ", " & _
                        " " & IIf(Trim(dtEDIDtl.Rows(intLoop).Item("PortofLoadingID")) = "", "Null", "'" & dtEDIDtl.Rows(intLoop).Item("PortofLoadingID") & "'") & ", " & _
                        " " & IIf(Trim(dtEDIDtl.Rows(intLoop).Item("PortofDischargeID")) = "", "Null", "'" & dtEDIDtl.Rows(intLoop).Item("PortofDischargeID") & "'") & ", " & _
                        " '" & Replace(dtEDIDtl.Rows(intLoop).Item("MasterDestination"), "'", "''") & "', " & _
                        " " & IIf(dtEDIDtl.Rows(intLoop).Item("MasterStatus") < 50, "0", "50") & ", " & _
                        " 1, 1, '" & CommonFxn.User.ID & "')"
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorMessage = "Could not Insert Item / Set details in Item Header Table"
                        Return False
                    End If
                    ' -------------------------------------------------------------------------

                    ' -- Insert PO Item Detail ------------------------------------------------
                    sreNewPOItemDtlID = CommonFxn.GenerateNewID("POItemDtl")
                    strQry = "Insert into POItemDTL (pRowID, LocID, POItemHdrID, ItemID, ColorID, " & _
                        " QtySet, OrderQty, recDirty, recEnable, recUser) " & _
                        " values ( '" & sreNewPOItemDtlID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & sreNewPOItemHdrID & "', " & _
                        " '" & Trim(dtEDIDtl.Rows(intLoop).Item("ItemID")) & "', " & _
                        " " & IIf(Trim(dtEDIDtl.Rows(intLoop).Item("ColorID")) = "", "Null", "'" & dtEDIDtl.Rows(intLoop).Item("ColorID") & "'") & ", " & _
                        " 1, " & dtEDIDtl.Rows(intLoop).Item("MasterQty") & ", " & _
                        " 1, 1, '" & CommonFxn.User.ID & "')"
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorMessage = "Could not Insert Item details in Item Detail Table"
                        Return False
                    End If
                    ' -------------------------------------------------------------------------
                    POFxn.InsertModLogIfSKUAddedAfterTnA(strPOID, sreNewPOItemHdrID, IIf(Trim(dtEDIDtl.Rows(intLoop).Item("CustomerItemRef")) <> "", Trim(dtEDIDtl.Rows(intLoop).Item("CustomerItemRef")), FrontObject.removeZeros(dtEDIDtl.Rows(intLoop).Item("ItemNo"))))
                Else
                    ' -- Update PO Item Header Details ----------------------------------------
                    sreNewPOItemHdrID = Trim(ds.Tables(0).Rows(0).Item("pRowID"))
                    strQry = " Update POItemHdr set "

                    ' Verify PO Item Status
                    If dtEDIDtl.Rows(intLoop).Item("MasterStatus") = 50 Then
                        intStatus = IIf(ds.Tables(0).Rows(0).Item("ShippedQty") > 0, "65", "50")
                    End If

                    If dtEDIDtl.Rows(intLoop).Item("MasterStatus") = 50 And ds.Tables(0).Rows(0).Item("Status") <> 50 Then
                        strQry &= " Status = " & intStatus & ", "
                        POFxn.InsertModLog(IIf(intStatus = 50, "047", "048"), sreNewPOItemHdrID, "POItemHdr", "PO Item Status changed to " & IIf(intStatus = 50, "Cancelled", "Closed"))

                    ElseIf dtEDIDtl.Rows(intLoop).Item("MasterStatus") < 50 And ds.Tables(0).Rows(0).Item("Status") = 50 Then
                        strQry &= " Status = 0, "
                    End If

                    If IsDBNull(ds.Tables(0).Rows(0).Item("MinConfirmDelDt")) And intStatus = 0 Then   ' TnA not Made
                        If Trim(dtEDIDtl.Rows(intLoop).Item("ItemID")) <> "" Then strQry &= " ItemID = '" & dtEDIDtl.Rows(intLoop).Item("ItemID") & "', "
                        If Trim(dtEDIDtl.Rows(intLoop).Item("ItemNo")) <> "" Then strQry &= " ItemSet = '" & Replace(FrontObject.removeZeros(dtEDIDtl.Rows(intLoop).Item("ItemNo")), "'", "''") & "', "
                    End If

                    If intStatus = 0 Then If Not UpdatePOItemExtension(dtEDIDtl.Rows(intLoop), ds.Tables(0).Rows(0), sreNewPOItemHdrID, strQry) Then Return False

                    If Not IsDBNull(dtEDIDtl.Rows(intLoop).Item("MasterDeliveryDt")) And intStatus = 0 Then strQry &= " DeliveryDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIDtl.Rows(intLoop).Item("MasterDeliveryDt"), DateFormat), DateFormat) & ", "
                    If Not IsDBNull(dtEDIDtl.Rows(intLoop).Item("MasterExFactory")) And intStatus = 0 Then strQry &= " ExFactory = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIDtl.Rows(intLoop).Item("MasterExFactory"), DateFormat), DateFormat) & ", "

                    If Trim(dtEDIDtl.Rows(intLoop).Item("ColorID")) <> "" And intStatus = 0 Then strQry &= " ColorID = '" & dtEDIDtl.Rows(intLoop).Item("ColorID") & "', "
                    If Trim(dtEDIDtl.Rows(intLoop).Item("CustomerItemRef")) <> "" And intStatus = 0 Then strQry &= " CustomerItemRef = '" & Replace(Trim(dtEDIDtl.Rows(intLoop).Item("CustomerItemRef")), "'", "''") & "', "
                    If Trim(dtEDIDtl.Rows(intLoop).Item("CustomerItemDescr")) <> "" And intStatus = 0 Then strQry &= " CustomerItemDescr = '" & Replace(dtEDIDtl.Rows(intLoop).Item("CustomerItemDescr"), "'", "''") & "', "
                    If Trim(dtEDIDtl.Rows(intLoop).Item("VendorItemRef")) <> "" And intStatus = 0 Then strQry &= " VendorItemRef = '" & Replace(dtEDIDtl.Rows(intLoop).Item("VendorItemRef"), "'", "''") & "', "
                    If Trim(dtEDIDtl.Rows(intLoop).Item("BarCode")) <> "" And intStatus = 0 Then strQry &= " UPCNo = '" & Replace(dtEDIDtl.Rows(intLoop).Item("BarCode"), "'", "''") & "', "

                    If dtEDIDtl.Rows(intLoop).Item("MasterQty") > 0 And intStatus = 0 Then strQry &= " Qty = " & dtEDIDtl.Rows(intLoop).Item("MasterQty") & ", "
                    If dtEDIDtl.Rows(intLoop).Item("MasterPrice") > 0 And intStatus = 0 Then strQry &= " Price = " & dtEDIDtl.Rows(intLoop).Item("MasterPrice") & ", "
                    If dtEDIDtl.Rows(intLoop).Item("MasterLDP") > 0 And intStatus = 0 Then strQry &= " LDP = " & dtEDIDtl.Rows(intLoop).Item("MasterLDP") & ", "
                    If dtEDIDtl.Rows(intLoop).Item("MasterIPQty") > 0 And intStatus = 0 Then strQry &= " IPQty = " & dtEDIDtl.Rows(intLoop).Item("MasterIPQty") & ", "
                    If dtEDIDtl.Rows(intLoop).Item("MasterOPQty") > 0 And intStatus = 0 Then strQry &= " OPQty = " & dtEDIDtl.Rows(intLoop).Item("MasterOPQty") & ", "

                    If Trim(dtEDIDtl.Rows(intLoop).Item("UnitID")) <> "" And intStatus = 0 Then strQry &= " UnitID = '" & Trim(dtEDIDtl.Rows(intLoop).Item("UnitID")) & "', "
                    If Trim(dtEDIDtl.Rows(intLoop).Item("ShipModeID")) <> "" And intStatus = 0 Then strQry &= " ShipModeID = '" & Trim(dtEDIDtl.Rows(intLoop).Item("ShipModeID")) & "', "
                    If Trim(dtEDIDtl.Rows(intLoop).Item("PortofLoadingID")) <> "" And intStatus = 0 Then strQry &= " PortofLoadingID = '" & Trim(dtEDIDtl.Rows(intLoop).Item("PortofLoadingID")) & "', "
                    If Trim(dtEDIDtl.Rows(intLoop).Item("PortofDischargeID")) <> "" And intStatus = 0 Then strQry &= " PortofDischargeID = '" & Trim(dtEDIDtl.Rows(intLoop).Item("PortofDischargeID")) & "', "
                    If Trim(dtEDIDtl.Rows(intLoop).Item("MasterDestination")) <> "" And intStatus = 0 Then strQry &= " Destination = '" & Replace(dtEDIDtl.Rows(intLoop).Item("MasterDestination"), "'", "''") & "', "

                    strQry &= " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                        " Where pRowID = '" & sreNewPOItemHdrID & "' "
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorMessage = "Could not Update Header Information!"
                        Return False
                    End If
                    '' -------------------------------------------------------------------------

                    ' -- Update PO Item Detail ------------------------------------------------
                    If intStatus = 0 Then
                        strQry = "Update POItemDtl set "
                        If IsDBNull(ds.Tables(0).Rows(0).Item("MinConfirmDelDt")) And intStatus = 0 Then   ' TnA not Made
                            If Trim(dtEDIDtl.Rows(intLoop).Item("ItemID")) <> "" Then strQry &= " ItemID = '" & dtEDIDtl.Rows(intLoop).Item("ItemID") & "', "
                        End If
                        If Trim(dtEDIDtl.Rows(intLoop).Item("ColorID")) <> "" Then strQry &= " ColorID = '" & dtEDIDtl.Rows(intLoop).Item("ColorID") & "', "
                        If dtEDIDtl.Rows(intLoop).Item("MasterQty") > 0 Then strQry &= " OrderQty = " & dtEDIDtl.Rows(intLoop).Item("MasterQty") & ", "
                        strQry &= "  " & _
                            " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " Where POItemHDrID = '" & sreNewPOItemHdrID & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorMessage = "Could not Update Item " & Trim(dtEDIDtl.Rows(intLoop).Item("CustomerItemRef"))
                            Return False
                        End If
                    End If
                    ' -------------------------------------------------------------------------
                    If intStatus = 0 Then
                        POFxn.InsertModLog(dtEDIDtl.Rows(intLoop), ds.Tables(0).Rows(0), "MasterQty", "Qty", "031", sreNewPOItemHdrID, "POItemHdr", "Qty changed from #old# to #new#", "N")
                        POFxn.InsertModLog(dtEDIDtl.Rows(intLoop), ds.Tables(0).Rows(0), "MasterPrice", "Price", "032", sreNewPOItemHdrID, "POItemHdr", "Price changed from #old# to #new#", "N", 4)
                        'POFxn.InsertModLog(dtEDIDtl.Rows(intLoop), ds.Tables(0).Rows(0), "MasterDeliveryDt", "DeliveryDt", "036", sreNewPOItemHdrID, "POItemHdr", "Delivery date changed from #old# to #new#", "D", DateFormat)
                        'POFxn.InsertModLog(dtEDIDtl.Rows(intLoop), ds.Tables(0).Rows(0), "MasterExFactory", "ExFactory", "038", sreNewPOItemHdrID, "POItemHdr", "Ex-factory date changed from #old# to #new#", "D", DateFormat)

                        POFxn.InsertModLog(dtEDIDtl.Rows(intLoop), ds.Tables(0).Rows(0), "MasterDeliveryDt", "DeliveryDt", "036", sreNewPOItemHdrID, "POItemHdr", "Delivery date changed from #old# to #new#", "D")
                        POFxn.InsertModLog(dtEDIDtl.Rows(intLoop), ds.Tables(0).Rows(0), "MasterExFactory", "ExFactory", "038", sreNewPOItemHdrID, "POItemHdr", "Ex-factory date changed from #old# to #new#", "D")

                        ' Update Test Report ActualDt in TnA, Added by Mohit on 03 Sep 2015 for Indian Inc
                        If CommonFxn.GetValidationValue(22) > 0 Then
                            POFxn.ValidateTestReport(sreNewPOItemHdrID)
                        End If
                    End If

                End If
                ' -------------------------------------------------------------------------
            End If
        Next
        Return True
    End Function
    Private Function UpdatePOItemExtension(ByVal drEDIDtl As DataRow, ByVal drPODtl As DataRow, ByVal sreNewPOItemHdrID As String, ByRef strUpQry As String) As Boolean
        Dim intDays As Integer
        Dim blnUpdateConfDelvDt, blnExtendDelv As Boolean
        Dim strDlyExtRowID, strSQL As String

        Try
            blnUpdateConfDelvDt = False : blnExtendDelv = False
            If Not IsDBNull(drEDIDtl.Item("MasterConfirmDelDt")) And Not IsDBNull(drPODtl.Item("MinConfirmDelDt")) Then  ' TnA is Made

                ' Verify if the delivery target is prior to TnA End Date
                If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~53")) < 2 Then
                    intDays = DateDiff(DateInterval.Day, drPODtl.Item("MinConfirmDelDt"), drEDIDtl.Item("MasterConfirmDelDt"))
                    If intDays < 0 Then
                        ErrorMessage = "TnA has been made for " & Trim(drEDIDtl.Item("CustomerItemRef")) & ". Cannot comfirm delivery prior to " & CommonFxn.DateCheck.DateToString(drPODtl.Item("MinConfirmDelDt"), DateFormat, True, True) & "!"
                        Return False
                    End If
                End If

                If Not IsDBNull(drPODtl.Item("ExtendedDt")) Then        ' Already Extended
                    intDays = DateDiff(DateInterval.Day, drPODtl.Item("ExtendedDt"), drEDIDtl.Item("MasterConfirmDelDt"))
                    If intDays < 0 Then     ' If Extended, cannot pre-pone
                        ErrorMessage = (Trim(drEDIDtl.Item("CustomerItemRef")) & " is already extended to " & CommonFxn.DateCheck.DateToString(drPODtl.Item("ExtendedDt"), DateFormat, True, True) & ".  Cannot prepone the Delivery Confirmation!")
                        Return False
                    ElseIf intDays > 0 Then
                        blnExtendDelv = True
                    End If
                Else
                    ' Check if Modified
                    If DateDiff(DateInterval.Day, drPODtl.Item("ConfirmDelDt"), drEDIDtl.Item("MasterConfirmDelDt")) <> 0 Then
                        blnExtendDelv = True
                    End If
                End If
            Else
                ' Check if Modified
                If DateDiff(DateInterval.Day, drPODtl.Item("ConfirmDelDt"), drEDIDtl.Item("MasterConfirmDelDt")) <> 0 Then
                    blnUpdateConfDelvDt = True
                End If
            End If

            If blnUpdateConfDelvDt Then
                strUpQry &= " ConfirmDelDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(drEDIDtl.Item("MasterConfirmDelDt"), DateFormat), DateFormat) & ", "
                'POFxn.InsertModLog(drEDIDtl, drPODtl, "MasterConfirmDelDt", "ConfirmDelDt", "037", sreNewPOItemHdrID, "POItemHdr", "Conf. Delivery date changed from #old# to #new#", "D", DateFormat)
                POFxn.InsertModLog(drEDIDtl, drPODtl, "MasterConfirmDelDt", "ConfirmDelDt", "037", sreNewPOItemHdrID, "POItemHdr", "Conf. Delivery date changed from #old# to #new#", "D")
                Return True
            End If

            If blnExtendDelv Then     ' Extend
                strUpQry &= " ExtendedDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(drEDIDtl.Item("MasterConfirmDelDt"), DateFormat), DateFormat) & ", "
                ' Save Extended Delivery Date
                strDlyExtRowID = CommonFxn.GenerateNewID("POItemHdrDeliveryExtension")
                strSQL = " Insert into POItemHdrDeliveryExtension (pRowID, LocID, POItemHdrID, " & _
                    " ExtendedDt, ExFactory, ExtnRemarks, recDirty, recEnable, recUser) " & _
                    " values( '" & strDlyExtRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & Trim(sreNewPOItemHdrID) & "', " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(drEDIDtl.Item("MasterConfirmDelDt"), DateFormat), DateFormat) & ", " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(drEDIDtl.Item("MasterExFactory"), DateFormat), DateFormat) & ", " & _
                    " '" & Replace("Delivery extended through EDI", "'", "''") & "', " & _
                    " 1, 1, '" & CommonFxn.User.ID & "')"
                If CommonFxn.ExecuteQuery(strSQL) < 0 Then
                    ErrorMessage = "Could not update Delivery Extension Log for " & Trim(drEDIDtl.Item("CustomerItemRef")) & "!"
                    Return False
                End If
                POFxn.InsertModLog("041", sreNewPOItemHdrID, "POItemHdr", "Delivery date is extended to " & CommonFxn.DateCheck.DateToString(drEDIDtl.Item("MasterConfirmDelDt"), DateFormat, True, False) & "")
            End If

        Catch ex As Exception
            ErrorMessage = ex.Message & " Could not Extend Item " & Trim(drEDIDtl.Item("CustomerItemRef")) & "!"
            Return False
        End Try

        Return True
    End Function
    Private Function GetNewPODefault(ByVal drEDI As DataRow) As Collection
        Dim strValue As String
        Dim dCol As New Collection
        Dim DataSet As DataSet

        ' -- Load Default Values --------------------------------------------------
        ' Get Customer's Vendor Code
        strQry = " Select TOP 1 CustomerCode From POHdr " & _
            " Where CustomerID = '" & Trim(drEDI.Item("CustomerID")) & "' " & _
            "       And VendorID = '" & Trim(drEDI.Item("VendorID")) & "' " & _
            "       And CustomerCode <> '' " & _
            " Order by pRowID Desc "
        ' Get Min Color For Customer And Vendor
        strQry &= "          " & Chr(253) & "            " & _
          " Select ISNULL(Min(NewColorID),2) As NewColorID from AssoColor " & _
          " Where AssoID in ('" & Trim(dtEDIHdr.Rows(0).Item("CustomerID")) & "', '" & Trim(dtEDIHdr.Rows(0).Item("VendorID")) & "')"
        DataSet = CommonFxn.GetData(strQry)
        ' -------------------------------------------------------------------------

        '-------- Get Customer's Vendor Code ----------------------------------
        strValue = ""
        If DataSet.Tables(0).Rows.Count > 0 Then strValue = DataSet.Tables(0).Rows(0).Item("CustomerCode")
        dCol.Add(strValue, "CustomerCode")
        ' -------------------------------------------------------------------------

        '-------- Get Color Code --------------------------------------------------
        strValue = ""
        If DataSet.Tables(1).Rows.Count > 0 Then strValue = DataSet.Tables(1).Rows(0).Item("NewColorID")
        dCol.Add(strValue, "ColorID")
        ' -------------------------------------------------------------------------

        '-------- Get Default Status for New PO -----------------------------------
        strValue = "00"
        If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~06")) > 0 Then
            strQry = FrontObject.RetrieveInfo("SubTeamHdr", "pRowID = '" & Trim(drEDI.Item("MRID")) & "'", "AutoApprovePO")
            If Val(strQry) < 1 Then
                strValue = Format(Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~06")), "00")
            End If
        End If
        dCol.Add(strValue, "Status")
        ' -------------------------------------------------------------------------
        Return dCol
    End Function
#Region " Extend PO only if it is extended earlier "
    ''                If Not IsDBNull(dtEDIDtl.Rows(intLoop).Item("MasterConfirmDelDt")) And intStatus = 0 Then
    ''                    If Not IsDBNull(ds.Tables(0).Rows(0).Item("ExtendedDt")) Then        ' Already Extended
    ''                        intDays = DateDiff(DateInterval.Day, ds.Tables(0).Rows(0).Item("ExtendedDt"), dtEDIDtl.Rows(intLoop).Item("MasterConfirmDelDt"))
    ''                        If intDays < 0 Then
    ''                            ErrorMessage = (Trim(dtEDIDtl.Rows(intLoop).Item("CustomerItemRef")) & " is already extended to " & CommonFxn.DateCheck.DateToString(ds.Tables(0).Rows(0).Item("ExtendedDt"), DateFormat, True, True) & ".  Cannot prepone the Delivery Confirmation!")
    ''                            Return False
    ''                        ElseIf intDays > 0 Then
    ''                            strQry &= " ExtendedDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIDtl.Rows(intLoop).Item("MasterConfirmDelDt"), DateFormat), DateFormat) & ", "
    ' '' Save Extended Delivery Date
    ''                            strDlyExtRowID = CommonFxn.GenerateNewID("POItemHdrDeliveryExtension")
    ''                            strSQL = " Insert into POItemHdrDeliveryExtension (pRowID, LocID, POItemHdrID, " & _
    ''                                " ExtendedDt, ExFactory, ExtnRemarks, recDirty, recEnable, recUser) " & _
    ''                                " values( '" & strDlyExtRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
    ''                                " '" & Trim(sreNewPOItemHdrID) & "', " & _
    ''                                " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIDtl.Rows(intLoop).Item("MasterConfirmDelDt"), DateFormat), DateFormat) & ", " & _
    ''                                " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIDtl.Rows(intLoop).Item("MasterExFactory"), DateFormat), DateFormat) & ", " & _
    ''                                " '" & Replace("Delivery extended through EDI", "'", "''") & "', " & _
    ''                                " 1, 1, '" & CommonFxn.User.ID & "')"
    ''                            If CommonFxn.ExecuteQuery(strSQL) < 0 Then
    ''                                ErrorMessage = "Could not update Delivery Extension Log for " & Trim(dtEDIDtl.Rows(intLoop).Item("CustomerItemRef")) & "!"
    ''                                Return False
    ''                            End If
    ''                            POFxn.InsertModLog("041", sreNewPOItemHdrID, "POItemHdr", "Delivery date is extended to " & CommonFxn.DateCheck.DateToString(dtEDIDtl.Rows(intLoop).Item("MasterConfirmDelDt"), DateFormat, True, False) & "")
    ''                        Else
    ' '' Do Nothing
    ''                        End If
    ''                    ElseIf Not IsDBNull(ds.Tables(0).Rows(0).Item("MinConfirmDelDt")) And intStatus = 0 Then    ' TnA is made
    ''                        intDays = DateDiff(DateInterval.Day, ds.Tables(0).Rows(0).Item("MinConfirmDelDt"), dtEDIDtl.Rows(intLoop).Item("MasterConfirmDelDt"))
    ''                        If intDays < 0 Then
    ''                            ErrorMessage = "TnA has been made for " & Trim(dtEDIDtl.Rows(intLoop).Item("CustomerItemRef")) & ". Cannot comfirm delivery prior to " & CommonFxn.DateCheck.DateToString(ds.Tables(0).Rows(0).Item("MinConfirmDelDt"), DateFormat, True, True) & "!"
    ''                            Return False
    ''                        Else
    ''                            blnUpdateConfDelivery = True
    ''                        End If
    ''                    Else
    ''                        blnUpdateConfDelivery = True
    ''                    End If
    ''                End If
    ''                If blnUpdateConfDelivery And intStatus = 0 Then
    ''                    strQry &= " ConfirmDelDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIDtl.Rows(intLoop).Item("MasterConfirmDelDt"), DateFormat), DateFormat) & ", "
    ''                    POFxn.InsertModLog(dtEDIDtl.Rows(intLoop), ds.Tables(0).Rows(0), "MasterConfirmDelDt", "ConfirmDelDt", "037", sreNewPOItemHdrID, "POItemHdr", "Conf. Delivery date changed from #old# to #new#", "D", DateFormat)
    ''                End If
#End Region
#End Region

#Region " Update Purchase Order Default "
    Private Function UpdatePurchaseOrder_Default(ByVal strEDIRowID As String, ByVal iWType As Integer) As Boolean
        Dim strNewPOID, strValue, strPOTypeID, sNewTB As String
        Dim colPODef As Collection

        strPOTypeID = "01"
        'strCompanyID = CommonFxn.Company.Company.Item("AssoID")
        ' == Save Data ==========================================================================
        If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
            ErrorMessage = "Could not connect to Database, Contact Administrator!!!"
            Return False
        End If

        '-------------------------------------------------------------------------
        sNewTB = "Select E0.pRowID As EDI0ID,E2.* from EDIImportFileData2 E2 Inner Join EDIImportFileData1 E1 on E1.pRowID=E2.EDIData1ID  " & _
           "Inner Join EDIImportFileData0 E0 on E0.pRowID=E1.EDIData0ID Where E0.pRowID='" & Trim(dtEDIHdr.Rows(0).Item("pRowID")) & "' "
        sNewTB &= "         " & Chr(253) & "            "
        sNewTB &= "Select E0.pRowID As EDI0ID,E3.* from EDIImportFileData3 E3 Inner Join EDIImportFileData1 E1 on E1.pRowID=E3.EDIData1ID " & _
            "Inner Join EDIImportFileData0 E0 on E0.pRowID=E1.EDIData0ID Where E0.pRowID='" & Trim(dtEDIHdr.Rows(0).Item("pRowID")) & "' "
        sNewTB &= "         " & Chr(253) & "            "

        If iWType = 3 Then
            sNewTB &= "Select E0.pRowID As EDI0ID,E4.* from EDIImportFileData4  E4 Inner Join EDIImportFileData1 E1 on E1.pRowID=E4.EDIData1ID " & _
        "Inner Join EDIImportFileData0 E0 on E0.pRowID=E1.EDIData0ID Where E0.pRowID='" & Trim(dtEDIHdr.Rows(0).Item("pRowID")) & "' " & _
        " Union " & _
        "Select E0.pRowID As EDI0ID,E4.* from EDIImportFileData4  E4 Inner Join EDIImportFileData2 E2 on E2.pRowID=E4.EDIData2ID " & _
        "Inner Join EDIImportFileData1 E1 on E1.pRowID=E2.EDIData1ID Inner Join EDIImportFileData0 E0 on E0.pRowID=E1.EDIData0ID " & _
        "Where E0.pRowID='" & Trim(dtEDIHdr.Rows(0).Item("pRowID")) & "' " & _
        ""
        Else
            sNewTB &= "Select E0.pRowID As EDI0ID,E4.* from EDIImportFileData4  E4 Inner Join EDIImportFileData1 E1 on E1.pRowID=E4.EDIData1ID " & _
          "Inner Join EDIImportFileData0 E0 on E0.pRowID=E1.EDIData0ID Where E0.pRowID='" & Trim(dtEDIHdr.Rows(0).Item("pRowID")) & "' " & _
          " Union " & _
          "Select E0.pRowID As EDI0ID,E4.* from EDIImportFileData4  E4 Inner Join EDIImportFileData3 E3 on E3.pRowID=E4.EDIData3ID " & _
          "Inner Join EDIImportFileData1 E1 on E1.pRowID=E3.EDIData1ID Inner Join EDIImportFileData0 E0 on E0.pRowID=E1.EDIData0ID " & _
          "Where E0.pRowID='" & Trim(dtEDIHdr.Rows(0).Item("pRowID")) & "' " & _
          ""
        End If
        ds = CommonFxn.GetData(sNewTB)
        strPOTypeID = IIf(Trim(dtEDIHdr.Rows(0).Item("POType")) = "0", "01", dtEDIHdr.Rows(0).Item("POType"))
        ' -- Save EDI Header ------------------------------------------------------
        If Trim(dtEDIHdr.Rows(0).Item("BuyerPOID")) = "" _
                Or Val(dtEDIHdr.Rows(0).Item("NewPO")) = 1 _
                Or dtPOHdr.Rows.Count < 1 Then
            strNewPOID = CommonFxn.GenerateNewID("POHdr")
            colPODef = GetNewPODefault(dtEDIHdr.Rows(0))
            strQry = " Insert into POHdr (pRowID, LocID, POType, BuyerPONo, BuyerPODt, IIPoNo, ReciptDate, " & _
                " CompanyID, CustomerID, DeptID, BuyerID, ShipTo, BillTo, VendorID, MerchID, MRTeam, TeamID, QRID, LRID, QPAID, " & _
                " CurrencyID, PaymentID, PriceTermID, ShipmentTerms, SeasonID, POLevelID, " & _
                " OrderType, PaddingDays, PORemarks, LCNo, CustomerCode, ColorID, Status, " & _
                " VendorID2, ContainerID, ContainerTEU, ContainerTEUDs, CBM, Weight, WeightUnit, ProjectName, RevisionNumber, FileNumber, NotifyID1, NotifyID2, WareHouse, " & _
                " AgentID, vFreight, FOBFreight, POFreight,vInsurance, FOBInsurance, POInsurance, vDuty, FOBDuty, PODuty, vForwarding, FOBForwarding, POForwarding, " & _
                " vCommission, FOBCommission, POCommission, vDiscount, FOBDiscount, PODiscount, vOtherDdn, FOBOtherDdn, POOtherDdn, vAdditionalCharges, FOBAdditionalCharges, " & _
                " POAdditionalCharges, vHandlingCharges, FOBHandlingCharges, POHandlingCharges, VendorAcceptStatus, VendorAcceptDate, POCatgID, recAddDt, recEnable, recDirty, " & _
                " recUser, recAddUser ) " & _
                " values( '" & strNewPOID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                " '" & strPOTypeID & "', " & _
                " '" & Replace(dtEDIHdr.Rows(0).Item("MasterBuyerPONo"), "'", "''") & "'," & _
                 " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("MasterBuyerPODt"), DateFormat), DateFormat) & ", " & _
                " '" & FrontObject.removeZeros(strNewPOID, 3) & "', " & _
                " getDate(), " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("CompanyID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("CompanyID") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("CustomerID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("CustomerID") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("DeptID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("DeptID") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("BuyerID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("BuyerID") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("ShipToID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("ShipToID") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("BillToID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("BillToID") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("VendorID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("VendorID") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("VendorContactID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("VendorContactID") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("MRID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("MRID") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("TeamID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("TeamID") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("QRID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("QRID") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("LRID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("LRID") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("QPAID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("QPAID") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("CurrencyID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("CurrencyID") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("PayTermID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("PayTermID") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("PriceTermID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("PriceTermID") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("ShipmentTermsID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("ShipmentTermsID") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("SeasonID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("SeasonID") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("POLevelID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("POLevelID") & "'") & ", " & _
                " '" & Trim(dtEDIHdr.Rows(0).Item("POType")) & "', " & _
                " " & Val(dtEDIHdr.Rows(0).Item("PaddingDays")) & ", " & _
                " '" & Replace(dtEDIHdr.Rows(0).Item("MasterPORemarks"), "'", "''") & "', " & _
                " '" & Replace(dtEDIHdr.Rows(0).Item("MasterLCNo"), "'", "''") & "', " & _
                " " & _
                " '" & Replace(colPODef.Item("CustomerCode"), "'", "''") & "', " & colPODef.Item("ColorID") & "," & _
                " " & colPODef.Item("Status") & ",  " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("VendorID2")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("VendorID2") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("ContainerID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("ContainerID") & "'") & ", " & _
                " '" & Val(dtEDIHdr.Rows(0).Item("ContainerTEU")) & "', " & _
                " '" & Trim(dtEDIHdr.Rows(0).Item("ContainerTEUDs")) & "', " & _
                " '" & Val(dtEDIHdr.Rows(0).Item("CBM")) & "', " & _
                " '" & Val(dtEDIHdr.Rows(0).Item("Weight")) & "', " & _
                " '" & Val(dtEDIHdr.Rows(0).Item("WeightUnit")) & "', " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("ProjectName")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("ProjectName") & "'") & ", " & _
                " '" & Trim(dtEDIHdr.Rows(0).Item("RevisionNumber")) & "', " & _
                " '" & Trim(dtEDIHdr.Rows(0).Item("FileNumber")) & "', " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("NotifyID1")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("NotifyID1") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("NotifyID2")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("NotifyID2") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("WareHouse")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("WareHouse") & "'") & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("AgentID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("AgentID") & "'") & ", " & _
                " '" & Val(dtEDIHdr.Rows(0).Item("Freight")) & "', " & _
                " '" & Val(dtEDIHdr.Rows(0).Item("FreightType")) & "', " & _
                " '" & Val(dtEDIHdr.Rows(0).Item("FreightType")) & "', " & _
                " '" & Val(dtEDIHdr.Rows(0).Item("Insurance")) & "', " & _
                " '" & Val(dtEDIHdr.Rows(0).Item("InsuranceType")) & "', " & _
                " '" & Val(dtEDIHdr.Rows(0).Item("InsuranceType")) & "', " & _
                " '" & Val(dtEDIHdr.Rows(0).Item("Duty")) & "', " & _
                " '" & Val(dtEDIHdr.Rows(0).Item("DutyType")) & "', " & _
                " '" & Val(dtEDIHdr.Rows(0).Item("DutyType")) & "', " & _
                " '" & Val(dtEDIHdr.Rows(0).Item("Forwarding")) & "', " & _
                " '" & Val(dtEDIHdr.Rows(0).Item("ForwardingType")) & "', " & _
                " '" & Val(dtEDIHdr.Rows(0).Item("ForwardingType")) & "', " & _
                " '" & Val(dtEDIHdr.Rows(0).Item("Commission")) & "', " & _
                " '" & Val(dtEDIHdr.Rows(0).Item("CommissionType")) & "', " & _
                " '" & Val(dtEDIHdr.Rows(0).Item("CommissionType")) & "', " & _
                " '" & Val(dtEDIHdr.Rows(0).Item("Discount")) & "', " & _
                " '" & Val(dtEDIHdr.Rows(0).Item("DiscountType")) & "', " & _
                " '" & Val(dtEDIHdr.Rows(0).Item("DiscountType")) & "', " & _
                " '" & Val(dtEDIHdr.Rows(0).Item("OtherDeductions")) & "', " & _
                " '" & Val(dtEDIHdr.Rows(0).Item("OtherDeductionsType")) & "', " & _
                " '" & Val(dtEDIHdr.Rows(0).Item("OtherDeductionsType")) & "', " & _
                " '" & Val(dtEDIHdr.Rows(0).Item("AdvancePayment")) & "', " & _
                " '" & Val(dtEDIHdr.Rows(0).Item("AdvancePaymentType")) & "', " & _
                " '" & Val(dtEDIHdr.Rows(0).Item("AdvancePaymentType")) & "', " & _
                " '" & Val(dtEDIHdr.Rows(0).Item("HandlingCharges")) & "', " & _
                " '" & Val(dtEDIHdr.Rows(0).Item("HandlingChargesType")) & "', " & _
                " '" & Val(dtEDIHdr.Rows(0).Item("HandlingChargesType")) & "', " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("VendorAcceptStatusID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("VendorAcceptStatusID") & "'") & ", " & _
                " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("VendorAcceptDate"), DateFormat), DateFormat) & ", " & _
                " " & IIf(Trim(dtEDIHdr.Rows(0).Item("POCategoryID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("POCategoryID") & "'") & ", " & _
                " getDate(), 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "') "
            If CommonFxn.ExecuteQuery(strQry, strNewPOID, "Insertion", "POHdr") < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorMessage = "Could not Generate Purchase Order!!"
                Return False
            End If
           
            If Not CommonFxn.CodeGenerationLogic.GenerateNumber(IIf(Val(strPOTypeID) < 50, "21", "31"), strNewPOID) Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorMessage = "Could not Generate " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypeID) < 50, "72~21~21", "72~31~31"))) & "!!"
                Return False
            End If

            ' Save Color Code Value 
            strValue = CommonFxn.GenerateNewID("AssoColor")
            strQry = " Insert into AssoColor (pRowID, LocID, AssoID, AssoType, NewColorID, recDirty, recEnable, recUser, recAddDt, recDt ) " & _
                     " Values ('" & strValue & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                     " '" & strNewPOID & "', '21', " & colPODef.Item("ColorID") & ", " & _
                     " 1, 1, '" & CommonFxn.User.ID & "', getDate(), getdate())"
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorMessage = "Could not Insert the Color Code!!"
                Return False
            End If
        Else
            strNewPOID = Trim(dtEDIHdr.Rows(0).Item("BuyerPOID"))
            strQry = " Update POHdr set "
            If Trim(dtEDIHdr.Rows(0).Item("MasterBuyerPONo")) <> "" Then strQry &= " BuyerPONo = '" & Replace(dtEDIHdr.Rows(0).Item("MasterBuyerPONo"), "'", "''") & "', "
            If Not IsDBNull(dtEDIHdr.Rows(0).Item("MasterBuyerPODt")) Then strQry &= " BuyerPODt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("MasterBuyerPODt"), DateFormat), DateFormat) & ", "
            If Trim(dtEDIHdr.Rows(0).Item("MasterPORemarks")) <> "" Then strQry &= " PORemarks = '" & Replace(dtEDIHdr.Rows(0).Item("MasterPORemarks"), "'", "''") & "', "
            If Trim(dtEDIHdr.Rows(0).Item("MasterLCNo")) <> "" Then strQry &= " LCNo = '" & Replace(dtEDIHdr.Rows(0).Item("MasterLCNo"), "'", "''") & "', "

            If Not blnIsInspection And Not blnIsInvoice Then
                If Trim(dtEDIHdr.Rows(0).Item("CustomerID")) <> "" Then strQry &= " CustomerID = '" & dtEDIHdr.Rows(0).Item("CustomerID") & "', "
                If Trim(dtEDIHdr.Rows(0).Item("VendorID")) <> "" Then strQry &= " VendorID = '" & dtEDIHdr.Rows(0).Item("VendorID") & "', "
            End If

            If Not blnIsTnA And Not blnIsInspection And Not blnIsInvoice Then
                If Trim(dtEDIHdr.Rows(0).Item("MRID")) <> "" Then strQry &= " MRTeam = '" & dtEDIHdr.Rows(0).Item("MRID") & "', "
                If Trim(dtEDIHdr.Rows(0).Item("TeamID")) <> "" Then strQry &= " TeamID = '" & dtEDIHdr.Rows(0).Item("TeamID") & "', "
                If Trim(dtEDIHdr.Rows(0).Item("QRID")) <> "" Then strQry &= " QRID = '" & dtEDIHdr.Rows(0).Item("QRID") & "', "
                If Trim(dtEDIHdr.Rows(0).Item("LRID")) <> "" Then strQry &= " LRID = '" & dtEDIHdr.Rows(0).Item("LRID") & "', "
                If Trim(dtEDIHdr.Rows(0).Item("QPAID")) <> "" Then strQry &= " QPAID = '" & dtEDIHdr.Rows(0).Item("QPAID") & "', "
            End If

            If Trim(dtEDIHdr.Rows(0).Item("DeptID")) <> "" Then strQry &= " DeptID = '" & dtEDIHdr.Rows(0).Item("DeptID") & "', "
            If Trim(dtEDIHdr.Rows(0).Item("BuyerID")) <> "" Then strQry &= " BuyerID = '" & dtEDIHdr.Rows(0).Item("BuyerID") & "', "
            If Trim(dtEDIHdr.Rows(0).Item("ShipToID")) <> "" Then strQry &= " ShipTo = '" & dtEDIHdr.Rows(0).Item("ShipToID") & "', "
            If Trim(dtEDIHdr.Rows(0).Item("BillToID")) <> "" Then strQry &= " BillTo = '" & dtEDIHdr.Rows(0).Item("BillToID") & "', "
            If Trim(dtEDIHdr.Rows(0).Item("VendorContactID")) <> "" Then strQry &= " MerchID = '" & dtEDIHdr.Rows(0).Item("VendorContactID") & "', "

            If Trim(dtEDIHdr.Rows(0).Item("CurrencyID")) <> "" Then strQry &= " CurrencyID = '" & dtEDIHdr.Rows(0).Item("CurrencyID") & "', "
            If Trim(dtEDIHdr.Rows(0).Item("PayTermID")) <> "" Then strQry &= " PaymentID = '" & dtEDIHdr.Rows(0).Item("PayTermID") & "', "
            If Trim(dtEDIHdr.Rows(0).Item("PriceTermID")) <> "" Then strQry &= " PriceTermID = '" & dtEDIHdr.Rows(0).Item("PriceTermID") & "', "
            If Trim(dtEDIHdr.Rows(0).Item("ShipmentTermsID")) <> "" Then strQry &= " ShipmentTerms = '" & dtEDIHdr.Rows(0).Item("ShipmentTermsID") & "', "
            If Trim(dtEDIHdr.Rows(0).Item("SeasonID")) <> "" Then strQry &= " SeasonID = '" & dtEDIHdr.Rows(0).Item("SeasonID") & "', "
            If Trim(dtEDIHdr.Rows(0).Item("POLevelID")) <> "" Then strQry &= " POLevelID = '" & dtEDIHdr.Rows(0).Item("POLevelID") & "', "
            If Trim(dtEDIHdr.Rows(0).Item("VendorAcceptStatusID")) <> "" Then strQry &= " VendorAcceptStatus = '" & dtEDIHdr.Rows(0).Item("VendorAcceptStatusID") & "', "
            If Not IsDBNull(dtEDIHdr.Rows(0).Item("VendorAcceptDate")) Then strQry &= " VendorAcceptDate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("VendorAcceptDate"), DateFormat), DateFormat) & ", "
            If Trim(dtEDIHdr.Rows(0).Item("POCategoryID")) <> "" Then strQry &= " POCatgID = '" & dtEDIHdr.Rows(0).Item("POCategoryID") & "', "

            strQry &= "  " & _
                " OrderType = '" & Trim(dtEDIHdr.Rows(0).Item("POType")) & "', " & _
                " PaddingDays = " & Val(dtEDIHdr.Rows(0).Item("PaddingDays")) & ", " & _
                " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                " Where pRowID = '" & strNewPOID & "' "
            If CommonFxn.ExecuteQuery(strQry, strNewPOID, "Updation", "POHdr") < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorMessage = "Could not Update Header Information !!"
                Return False
            End If
            POFxn.InsertModLog(dtEDIHdr.Rows(0), dtPOHdr.Rows(0), "MasterBuyerPONo", "BuyerPONo", "021", strNewPOID, "POHdr", "Buyer PO No. changed from #old# to #new#")
            'POFxn.InsertModLog(dtEDIHdr.Rows(0), dtPOHdr.Rows(0), "MasterBuyerPODt", "BuyerPODt", "022", strNewPOID, "POHdr", "Buyer PO date changed from #old# to #new#", "D", DateFormat)
            POFxn.InsertModLog(dtEDIHdr.Rows(0), dtPOHdr.Rows(0), "MasterBuyerPODt", "BuyerPODt", "022", strNewPOID, "POHdr", "Buyer PO date changed from #old# to #new#", "D")
        End If
        ' -------------------------------------------------------------------------

        ' -- Save EDI Details -----------------------------------------------------
        If Not UpdatePOItemDetails_Default(ds, strNewPOID, iWType) Then
            CommonFxn.ExecuteQuery("Rollback Tran")
            Return False
        End If
        ' -------------------------------------------------------------------------

        ' -- Update Item Repeat Status --------------------------------------------
        strQry = "UPDATE POItemHdr SET ItemRepeat =  dbo.IsSKURepeat(pRowID) " & _
            " WHERE ItemRepeat is null AND POID = '" & strNewPOID & "' "
        CommonFxn.ExecuteQuery(strQry)
        ' -------------------------------------------------------------------------

        ' -- Update EDI Data ------------------------------------------------------
        strQry = " Update EDIImportFileData0 set NewPOID = '" & strNewPOID & "', " & _
            " recProcessDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
            " Where pRowID = '" & strEDIRowID & "' "
        If CommonFxn.ExecuteQuery(strQry) < 0 Then
            CommonFxn.ExecuteQuery("Rollback Tran")
            ErrorMessage = "Could not Mark EDI Information as processed!"
            Return False
        End If
        ' -------------------------------------------------------------------------

        CommonFxn.ExecuteQuery("Commit Tran")
        ' =======================================================================================

        Return True
    End Function
    Private Function UpdatePOItemDetails_Default(ByVal dsOther As DataSet, ByVal strPOID As String, ByVal iWType As Integer) As Boolean
        Dim sreNewPOItemHdrID, sreNewPOItemDtlID, strQry As String
        Dim intLoop, intStatus As Integer
        Dim dblCommissionCustomerPage, dblCommissionVendorPage As Double

        For intLoop = 0 To dtEDIDtl.Rows.Count - 1
            If dtEDIDtl.Rows(intLoop).Item("UserAction") >= 0 Then
                intStatus = 0
                ' -- Load Commission %age -------------------------------------------------
                If Val(dtEDIDtl.Rows(intLoop).Item("CustomerCommission")) > 0 Then
                    dblCommissionCustomerPage = Val(dtEDIDtl.Rows(intLoop).Item("CustomerCommission"))
                Else
                    dblCommissionCustomerPage = POFxn.GetCommissionPage("01", dtEDIHdr.Rows(0).Item("CustomerID"), dtEDIHdr.Rows(0).Item("DeptID"), dtEDIDtl.Rows(intLoop).Item("ProductID"))
                End If
                If Val(dtEDIDtl.Rows(intLoop).Item("VendorCommission")) > 0 Then
                    dblCommissionVendorPage = Val(dtEDIDtl.Rows(intLoop).Item("VendorCommission"))
                Else
                    dblCommissionVendorPage = POFxn.GetCommissionPage("02", dtEDIHdr.Rows(0).Item("VendorID"), "", dtEDIDtl.Rows(intLoop).Item("ProductID"))
                End If

                ' -------------------------------------------------------------------------

                ' -- Load Existing PO Item Details ----------------------------------------
                sreNewPOItemHdrID = Trim(dtEDIDtl.Rows(intLoop).Item("POItemHdrID"))
                strQry = " Select d1.pRowID, d1.POID, ISNULL(gdProd.numVal2,0) As IsColor, " & _
                    " ISNULL(d1.ItemID,'') As ItemID, " & _
                    " ISNULL(d1.ColorID,'') As ColorID, " & _
                    " d1.CustomerItemRef, d1.CustomerItemDescr, d1.VendorItemRef, d1.UPCNo As Barcode, " & _
                    " d1.Qty, ISNULL(d1.ShippedQty,0) As ShippedQty, d1.Price, " & _
                    " d1.DeliveryDt, d1.ConfirmDelDt, d1.ExFactory, d1.ExtendedDt, d1.InDCDate, d1.InStoreDate, " & _
                    " d1.LDP, d1.IPQty, d1.OPQty, d1.Destination, ISNULL(d1.ShipModeID,'') As ShipModeID, " & _
                    " ISNULL(d1.PortofLoadingID,'') As PortofLoadingID, ISNULL(d1.PortofDischargeID,'') As PortofDischargeID, " & _
                    " " & _
                    " (Select Max(POItemDtl.EndDt) From POItemDtl Where POItemDtl.POItemHdrID = d1.pRowID) As MinConfirmDelDt, " & _
                    " (Select Count(*) From POItemHdrDeliveryExtension DlyExtn Where DlyExtn.POItemHdrID = d1.pRowID) As NoOfExtension, " & _
                    " " & _
                    " d1.Status, 0 As IsMapped, ISNULL(d1.Attribute,'') As Attribute " & _
                    " From POItemHdr d1 " & _
                    " Left Join ItemMst it On it.pRowID = d1.ItemID " & _
                    " Left Join GenMst gdProd on gdProd.GenID = '035' And gdProd.pGenRowID = it.ProdID " & _
                    " Where d1.POID = '" & strPOID & "' And d1.pRowID = '" & sreNewPOItemHdrID & "' " & _
                    " Order by CustomerItemRef, ColorID "
                ds = CommonFxn.GetData(strQry)
                ' -------------------------------------------------------------------------

                If ds.Tables(0).Rows.Count < 1 Then
                    ' -- Insert PO Item Header Details ----------------------------------------
                    sreNewPOItemHdrID = CommonFxn.GenerateNewID("POItemHdr")
                    strQry = " Insert into POItemHdr(pRowID, LocID, POID, ItemID, ColorID, SizeGroupID, " & _
                        " ItemSet, CustomerItemRef, CustomerItemDescr, VendorItemRef, UPCNo, BarCodeCaption, " & _
                        " CommissionCustomerPage, CommissionVendorPage, Qty, Price, LDP, IPQty, OPQty, " & _
                        " DeliveryDt, ConfirmDelDt, ETD, ExFactory, " & _
                        " UnitID, ShipModeID, PortofLoadingID, PortofDischargeID, Destination, " & _
                        " Status,ItemDistribution,ItemDistributionvalue,itemquality,CustomerComAmtType,VendorComAmtType,CommissionAgentPage, Attribute, " & _
                        " recDirty, recEnable, recUser) " & _
                        " values ( '" & sreNewPOItemHdrID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & strPOID & "', " & _
                        " " & IIf(Trim(dtEDIDtl.Rows(intLoop).Item("ItemID")) = "", "Null", "'" & dtEDIDtl.Rows(intLoop).Item("ItemID") & "'") & ", " & _
                        " " & IIf(Trim(dtEDIDtl.Rows(intLoop).Item("ColorID")) = "", "Null", "'" & dtEDIDtl.Rows(intLoop).Item("ColorID") & "'") & ", " & _
                        " " & IIf(Trim(dtEDIDtl.Rows(intLoop).Item("SizeGroupID")) = "", "Null", "'" & dtEDIDtl.Rows(intLoop).Item("SizeGroupID") & "'") & ", " & _
                        " '" & Replace(FrontObject.removeZeros(dtEDIDtl.Rows(intLoop).Item("ItemNo")), "'", "''") & "', " & _
                        " '" & Replace(dtEDIDtl.Rows(intLoop).Item("CustomerItemRef"), "'", "''") & "', " & _
                        " '" & Replace(Replace(Replace(dtEDIDtl.Rows(intLoop).Item("CustomerItemDescr"), "'", "''"), "&#", ""), "&@", "") & "', " & _
                        " '" & Replace(dtEDIDtl.Rows(intLoop).Item("VendorItemRef"), "'", "''") & "', " & _
                        " '" & Replace(dtEDIDtl.Rows(intLoop).Item("BarCode"), "'", "''") & "', " & _
                        " 'UPC', " & dblCommissionCustomerPage & ", " & dblCommissionVendorPage & ", " & _
                        " " & dtEDIDtl.Rows(intLoop).Item("MasterQty") & ", " & _
                        " " & dtEDIDtl.Rows(intLoop).Item("MasterPrice") & ", " & _
                        " " & dtEDIDtl.Rows(intLoop).Item("MasterLDP") & ", " & _
                        " " & dtEDIDtl.Rows(intLoop).Item("MasterIPQty") & ", " & _
                        " " & dtEDIDtl.Rows(intLoop).Item("MasterOPQty") & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIDtl.Rows(intLoop).Item("MasterDeliveryDt"), DateFormat), DateFormat) & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIDtl.Rows(intLoop).Item("MasterConfirmDelDt"), DateFormat), DateFormat) & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIDtl.Rows(intLoop).Item("MasterConfirmDelDt"), DateFormat), DateFormat) & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIDtl.Rows(intLoop).Item("MasterExFactory"), DateFormat), DateFormat) & ", " & _
                        " " & IIf(Trim(dtEDIDtl.Rows(intLoop).Item("UnitID")) = "", "Null", "'" & dtEDIDtl.Rows(intLoop).Item("UnitID") & "'") & ", " & _
                        " " & IIf(Trim(dtEDIDtl.Rows(intLoop).Item("ShipModeID")) = "", "Null", "'" & dtEDIDtl.Rows(intLoop).Item("ShipModeID") & "'") & ", " & _
                        " " & IIf(Trim(dtEDIDtl.Rows(intLoop).Item("PortofLoadingID")) = "", "Null", "'" & dtEDIDtl.Rows(intLoop).Item("PortofLoadingID") & "'") & ", " & _
                        " " & IIf(Trim(dtEDIDtl.Rows(intLoop).Item("PortofDischargeID")) = "", "Null", "'" & dtEDIDtl.Rows(intLoop).Item("PortofDischargeID") & "'") & ", " & _
                        " '" & Replace(dtEDIDtl.Rows(intLoop).Item("MasterDestination"), "'", "''") & "', " & _
                        " " & IIf(dtEDIDtl.Rows(intLoop).Item("MasterStatus") < 50, "0", "50") & ", " & _
                        " " & Val(dtEDIDtl.Rows(intLoop).Item("ItemDistribution")) & ", " & _
                        " " & Val(dtEDIDtl.Rows(intLoop).Item("ItemDistributionvalue")) & ", " & _
                        " '" & Trim(dtEDIDtl.Rows(intLoop).Item("itemquality")) & "', " & _
                        " 0, " & _
                        " 0, " & _
                        " " & Val(dtEDIDtl.Rows(intLoop).Item("AgentCommission")) & ", " & _
                        " " & IIf(Trim(dtEDIDtl.Rows(intLoop).Item("Attribute")) = "", "NULL", "'" & Replace(Trim(dtEDIDtl.Rows(intLoop).Item("Attribute")), "'", "''") & "'") & ", " & _
                        " 1, 1, '" & CommonFxn.User.ID & "')"
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorMessage = "Could not Insert Item / Set details in Item Header Table"
                        Return False
                    End If
                    ' -------------------------------------------------------------------------

                    ' -- Insert PO Item Detail ------------------------------------------------
                    sreNewPOItemDtlID = CommonFxn.GenerateNewID("POItemDtl")
                    strQry = "Insert into POItemDTL (pRowID, LocID, POItemHdrID, ItemID, ColorID, " & _
                        " QtySet, OrderQty, recDirty, recEnable, recUser) " & _
                        " values ( '" & sreNewPOItemDtlID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & sreNewPOItemHdrID & "', " & _
                        " '" & Trim(dtEDIDtl.Rows(intLoop).Item("ItemID")) & "', " & _
                        " " & IIf(Trim(dtEDIDtl.Rows(intLoop).Item("ColorID")) = "", "Null", "'" & dtEDIDtl.Rows(intLoop).Item("ColorID") & "'") & ", " & _
                        " 1, " & dtEDIDtl.Rows(intLoop).Item("MasterQty") & ", " & _
                        " 1, 1, '" & CommonFxn.User.ID & "')"
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorMessage = "Could not Insert Item details in Item Detail Table"
                        Return False
                    End If

                    'If POOtherDataColorWise
                    If iWType = 3 Then
                        If Not POOtherDataColorWise(dsOther, dtEDIDtl, intLoop, sreNewPOItemHdrID, iWType) Then
                            Return False
                        End If

                    Else
                        If Not POOtherData(dsOther, dtEDIDtl, intLoop, sreNewPOItemHdrID, iWType) Then
                            Return False
                        End If
                    End If



                    ' -------------------------------------------------------------------------
                    POFxn.InsertModLogIfSKUAddedAfterTnA(strPOID, sreNewPOItemHdrID, IIf(Trim(dtEDIDtl.Rows(intLoop).Item("CustomerItemRef")) <> "", Trim(dtEDIDtl.Rows(intLoop).Item("CustomerItemRef")), FrontObject.removeZeros(dtEDIDtl.Rows(intLoop).Item("ItemNo"))))
                Else
                    ' -- Update PO Item Header Details ----------------------------------------
                    sreNewPOItemHdrID = Trim(ds.Tables(0).Rows(0).Item("pRowID"))
                    strQry = " Update POItemHdr set "

                    ' Verify PO Item Status
                    If dtEDIDtl.Rows(intLoop).Item("MasterStatus") = 50 Then
                        intStatus = IIf(ds.Tables(0).Rows(0).Item("ShippedQty") > 0, "65", "50")
                    End If

                    If dtEDIDtl.Rows(intLoop).Item("MasterStatus") = 50 And ds.Tables(0).Rows(0).Item("Status") <> 50 Then
                        strQry &= " Status = " & intStatus & ", "
                        POFxn.InsertModLog(IIf(intStatus = 50, "047", "048"), sreNewPOItemHdrID, "POItemHdr", "PO Item Status changed to " & IIf(intStatus = 50, "Cancelled", "Closed"))

                    ElseIf dtEDIDtl.Rows(intLoop).Item("MasterStatus") < 50 And ds.Tables(0).Rows(0).Item("Status") = 50 Then
                        strQry &= " Status = 0, "
                    End If

                    If IsDBNull(ds.Tables(0).Rows(0).Item("MinConfirmDelDt")) And intStatus = 0 Then   ' TnA not Made
                        If Trim(dtEDIDtl.Rows(intLoop).Item("ItemID")) <> "" Then strQry &= " ItemID = '" & dtEDIDtl.Rows(intLoop).Item("ItemID") & "', "
                        If Trim(dtEDIDtl.Rows(intLoop).Item("ItemNo")) <> "" Then strQry &= " ItemSet = '" & Replace(FrontObject.removeZeros(dtEDIDtl.Rows(intLoop).Item("ItemNo")), "'", "''") & "', "
                    End If

                    If intStatus = 0 Then If Not UpdatePOItemExtension(dtEDIDtl.Rows(intLoop), ds.Tables(0).Rows(0), sreNewPOItemHdrID, strQry) Then Return False

                    If Not IsDBNull(dtEDIDtl.Rows(intLoop).Item("MasterDeliveryDt")) And intStatus = 0 Then strQry &= " DeliveryDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIDtl.Rows(intLoop).Item("MasterDeliveryDt"), DateFormat), DateFormat) & ", "
                    If Not IsDBNull(dtEDIDtl.Rows(intLoop).Item("MasterExFactory")) And intStatus = 0 Then strQry &= " ExFactory = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIDtl.Rows(intLoop).Item("MasterExFactory"), DateFormat), DateFormat) & ", "

                    If Trim(dtEDIDtl.Rows(intLoop).Item("ColorID")) <> "" And intStatus = 0 Then strQry &= " ColorID = '" & dtEDIDtl.Rows(intLoop).Item("ColorID") & "', "
                    If Trim(dtEDIDtl.Rows(intLoop).Item("CustomerItemRef")) <> "" And intStatus = 0 Then strQry &= " CustomerItemRef = '" & Replace(Trim(dtEDIDtl.Rows(intLoop).Item("CustomerItemRef")), "'", "''") & "', "
                    If Trim(dtEDIDtl.Rows(intLoop).Item("CustomerItemDescr")) <> "" And intStatus = 0 Then strQry &= " CustomerItemDescr = '" & Replace(dtEDIDtl.Rows(intLoop).Item("CustomerItemDescr"), "'", "''") & "', "
                    If Trim(dtEDIDtl.Rows(intLoop).Item("VendorItemRef")) <> "" And intStatus = 0 Then strQry &= " VendorItemRef = '" & Replace(dtEDIDtl.Rows(intLoop).Item("VendorItemRef"), "'", "''") & "', "
                    If Trim(dtEDIDtl.Rows(intLoop).Item("BarCode")) <> "" And intStatus = 0 Then strQry &= " UPCNo = '" & Replace(dtEDIDtl.Rows(intLoop).Item("BarCode"), "'", "''") & "', "

                    If dtEDIDtl.Rows(intLoop).Item("MasterQty") > 0 And intStatus = 0 Then strQry &= " Qty = " & dtEDIDtl.Rows(intLoop).Item("MasterQty") & ", "
                    If dtEDIDtl.Rows(intLoop).Item("MasterPrice") > 0 And intStatus = 0 Then strQry &= " Price = " & dtEDIDtl.Rows(intLoop).Item("MasterPrice") & ", "
                    If dtEDIDtl.Rows(intLoop).Item("MasterLDP") > 0 And intStatus = 0 Then strQry &= " LDP = " & dtEDIDtl.Rows(intLoop).Item("MasterLDP") & ", "
                    If dtEDIDtl.Rows(intLoop).Item("MasterIPQty") > 0 And intStatus = 0 Then strQry &= " IPQty = " & dtEDIDtl.Rows(intLoop).Item("MasterIPQty") & ", "
                    If dtEDIDtl.Rows(intLoop).Item("MasterOPQty") > 0 And intStatus = 0 Then strQry &= " OPQty = " & dtEDIDtl.Rows(intLoop).Item("MasterOPQty") & ", "

                    If Trim(dtEDIDtl.Rows(intLoop).Item("UnitID")) <> "" And intStatus = 0 Then strQry &= " UnitID = '" & Trim(dtEDIDtl.Rows(intLoop).Item("UnitID")) & "', "
                    If Trim(dtEDIDtl.Rows(intLoop).Item("ShipModeID")) <> "" And intStatus = 0 Then strQry &= " ShipModeID = '" & Trim(dtEDIDtl.Rows(intLoop).Item("ShipModeID")) & "', "
                    If Trim(dtEDIDtl.Rows(intLoop).Item("PortofLoadingID")) <> "" And intStatus = 0 Then strQry &= " PortofLoadingID = '" & Trim(dtEDIDtl.Rows(intLoop).Item("PortofLoadingID")) & "', "
                    If Trim(dtEDIDtl.Rows(intLoop).Item("PortofDischargeID")) <> "" And intStatus = 0 Then strQry &= " PortofDischargeID = '" & Trim(dtEDIDtl.Rows(intLoop).Item("PortofDischargeID")) & "', "
                    If Trim(dtEDIDtl.Rows(intLoop).Item("MasterDestination")) <> "" And intStatus = 0 Then strQry &= " Destination = '" & Replace(dtEDIDtl.Rows(intLoop).Item("MasterDestination"), "'", "''") & "', "
                    If Trim(dtEDIDtl.Rows(intLoop).Item("Attribute")) <> "" And intStatus = 0 Then strQry &= " Attribute = '" & Replace(dtEDIDtl.Rows(intLoop).Item("Attribute"), "'", "''") & "', "

                    strQry &= " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                        " Where pRowID = '" & sreNewPOItemHdrID & "' "
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorMessage = "Could not Update Header Information!"
                        Return False
                    End If
                    '' -------------------------------------------------------------------------

                    ' -- Update PO Item Detail ------------------------------------------------
                    If intStatus = 0 Then
                        strQry = "Update POItemDtl set "
                        If IsDBNull(ds.Tables(0).Rows(0).Item("MinConfirmDelDt")) And intStatus = 0 Then   ' TnA not Made
                            If Trim(dtEDIDtl.Rows(intLoop).Item("ItemID")) <> "" Then strQry &= " ItemID = '" & dtEDIDtl.Rows(intLoop).Item("ItemID") & "', "
                        End If
                        If Trim(dtEDIDtl.Rows(intLoop).Item("ColorID")) <> "" Then strQry &= " ColorID = '" & dtEDIDtl.Rows(intLoop).Item("ColorID") & "', "
                        If dtEDIDtl.Rows(intLoop).Item("MasterQty") > 0 Then strQry &= " OrderQty = " & dtEDIDtl.Rows(intLoop).Item("MasterQty") & ", "
                        strQry &= "  " & _
                            " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " Where POItemHDrID = '" & sreNewPOItemHdrID & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorMessage = "Could not Update Item " & Trim(dtEDIDtl.Rows(intLoop).Item("CustomerItemRef"))
                            Return False
                        End If
                    End If
                    ' -------------------------------------------------------------------------
                    If intStatus = 0 Then
                        POFxn.InsertModLog(dtEDIDtl.Rows(intLoop), ds.Tables(0).Rows(0), "MasterQty", "Qty", "031", sreNewPOItemHdrID, "POItemHdr", "Qty changed from #old# to #new#", "N")
                        POFxn.InsertModLog(dtEDIDtl.Rows(intLoop), ds.Tables(0).Rows(0), "MasterPrice", "Price", "032", sreNewPOItemHdrID, "POItemHdr", "Price changed from #old# to #new#", "N", 4)
                        'POFxn.InsertModLog(dtEDIDtl.Rows(intLoop), ds.Tables(0).Rows(0), "MasterDeliveryDt", "DeliveryDt", "036", sreNewPOItemHdrID, "POItemHdr", "Delivery date changed from #old# to #new#", "D", DateFormat)
                        'POFxn.InsertModLog(dtEDIDtl.Rows(intLoop), ds.Tables(0).Rows(0), "MasterExFactory", "ExFactory", "038", sreNewPOItemHdrID, "POItemHdr", "Ex-factory date changed from #old# to #new#", "D", DateFormat)
                        POFxn.InsertModLog(dtEDIDtl.Rows(intLoop), ds.Tables(0).Rows(0), "MasterDeliveryDt", "DeliveryDt", "036", sreNewPOItemHdrID, "POItemHdr", "Delivery date changed from #old# to #new#", "D")
                        POFxn.InsertModLog(dtEDIDtl.Rows(intLoop), ds.Tables(0).Rows(0), "MasterExFactory", "ExFactory", "038", sreNewPOItemHdrID, "POItemHdr", "Ex-factory date changed from #old# to #new#", "D")

                        ' Update Test Report ActualDt in TnA, Added by Mohit on 03 Sep 2015 for Indian Inc
                        If CommonFxn.GetValidationValue(22) > 0 Then
                            POFxn.ValidateTestReport(sreNewPOItemHdrID)
                        End If
                    End If

                End If
                ' -------------------------------------------------------------------------
            End If
        Next
        Return True
    End Function

    Public Function POOtherDataColorWise(ByVal dsOther As DataSet, ByVal dtItm As DataTable, ByVal iLoop As Integer, ByVal sPOItemHdrID As String, ByVal iWType As Integer) As Boolean
        Dim drColor(), drSize() As DataRow
        Dim sNewID, sNewID2, sNewPOItemDtlID As String

            'ColorWise Size Start
        If Trim(dtItm.Rows(iLoop).Item("ColorID")) <> "" And Trim(dtItm.Rows(iLoop).Item("SizeGroupID")) <> "" Then

            sNewID = CommonFxn.GenerateNewID("POItemHdrShipToDtl")
            strQry = "Insert Into POItemHdrShipToDtl(pRowID,LocID,POItemHdrID,OrderQty,ShippedQty,ShippedValue,recDirty,recEnable,recUser,ComponentType,ColorID) " & _
                " values('" & sNewID & "','" & CommonFxn.ApplicationValues.Item("Location") & "','" & sPOItemHdrID & "'," & Val(dtItm.Rows(iLoop).Item("MasterQty")) & ",0,0,1,1, " & _
                " '" & CommonFxn.User.ID & "',1,'" & Trim(dtItm.Rows(iLoop).Item("ColorID")) & "') "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                ErrorMessage = "Could not Insert Item details in Item Detail Table"
                Return False
            End If

            'Size Entry Start
            drSize = dsOther.Tables(2).Select("EDIData1ID='" & Trim(dtEDIDtl.Rows(iLoop).Item("pRowID")) & "'")
            If drSize.Length > 0 Then
                For S = 0 To drSize.Length - 1
                    sNewID2 = CommonFxn.GenerateNewID("POItemHdrShipToSizeDtl")
                    strQry = "Insert Into POItemHdrShipToSizeDtl(pRowID,LocID,POItemHdrID,SizeId,OrderQty,recDirty,recEnable,recUser,ComponentType,ColorID) " & _
           " values('" & sNewID2 & "','" & CommonFxn.ApplicationValues.Item("Location") & "','" & sPOItemHdrID & "','" & Trim(drSize(S).Item("SizeID")) & "'," & Val(drSize(S).Item("Qty").ToString()) & ",1,1, " & _
           " '" & CommonFxn.User.ID & "',1,'" & Trim(dtItm.Rows(iLoop).Item("ColorID")) & "') "
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorMessage = "Could not Insert Item details in Item Detail Table"
                        Return False
                    End If
                Next
            End If
            'Size Entry End



            drColor = dsOther.Tables(0).Select("EDIData1ID='" & dtItm.Rows(iLoop).Item("pRowID") & "'")
            If drColor.Length > 0 Then
                For R = 0 To drColor.Length - 1
                    sNewID = CommonFxn.GenerateNewID("POItemHdrShipToDtl")
                    strQry = "Insert Into POItemHdrShipToDtl(pRowID,LocID,POItemHdrID,OrderQty,ShippedQty,ShippedValue,recDirty,recEnable,recUser,ComponentType,ColorID) " & _
                        " values('" & sNewID & "','" & CommonFxn.ApplicationValues.Item("Location") & "','" & sPOItemHdrID & "'," & Val(drColor(R).Item("Qty").ToString()) & ",0,0,1,1, " & _
                        " '" & CommonFxn.User.ID & "',1,'" & Trim(drColor(R).Item("ColorID")) & "') "
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorMessage = "Could not Insert Item details in Item Detail Table"
                        Return False
                    End If
                    'Size Entry Start
                    If Trim(dtItm.Rows(iLoop).Item("SizeGroupID")) <> "" Then
                        drSize = dsOther.Tables(2).Select("EDIData2ID='" & Trim(drColor(R).Item("pRowID")) & "'")
                        If drSize.Length > 0 Then
                            For S = 0 To drSize.Length - 1
                                sNewID2 = CommonFxn.GenerateNewID("POItemHdrShipToSizeDtl")
                                strQry = "Insert Into POItemHdrShipToSizeDtl(pRowID,LocID,POItemHdrID,SizeId,OrderQty,recDirty,recEnable,recUser,ComponentType,ColorID) " & _
                       " values('" & sNewID2 & "','" & CommonFxn.ApplicationValues.Item("Location") & "','" & sPOItemHdrID & "','" & Trim(drSize(S).Item("SizeID")) & "'," & Val(drSize(S).Item("Qty").ToString()) & ",1,1, " & _
                       " '" & CommonFxn.User.ID & "',1,'" & Trim(drColor(R).Item("ColorID")) & "') "
                                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                    ErrorMessage = "Could not Insert Item details in Item Detail Table"
                                    Return False
                                End If
                            Next
                        End If
                    End If
                    'Size Entry End
                Next
            End If
        ElseIf Trim(dtItm.Rows(iLoop).Item("SizeGroupID")) <> "" And iWType = 3 Then
            'Size Entry Start
            If Trim(dtItm.Rows(iLoop).Item("SizeGroupID")) <> "" Then
                drSize = dsOther.Tables(2).Select("EDIData1ID='" & Trim(dtEDIDtl.Rows(iLoop).Item("pRowID")) & "'")
                If drSize.Length > 0 Then
                    For S = 0 To drSize.Length - 1
                        sNewID2 = CommonFxn.GenerateNewID("POItemHdrSizeDtl")
                        strQry = "Insert Into POItemHdrSizeDtl(pRowID,LocID,POItemHdrID,SizeId,OrderQty,ShippedValue,recDirty,recEnable,recUser) " & _
               " values('" & sNewID2 & "','" & CommonFxn.ApplicationValues.Item("Location") & "','" & sPOItemHdrID & "','" & Trim(drSize(S).Item("SizeID")) & "'," & Val(drSize(S).Item("Qty").ToString()) & ",0,1,1, " & _
               " '" & CommonFxn.User.ID & "') "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorMessage = "Could not Insert Item details in Item Size Detail Table"
                            Return False
                        End If
                    Next
                End If
            End If
            'Size Entry End
        ElseIf Trim(dtItm.Rows(iLoop).Item("ColorID")) <> "" Then
            sNewID = CommonFxn.GenerateNewID("POItemHdrShipToDtl")
            strQry = "Insert Into POItemHdrShipToDtl(pRowID,LocID,POItemHdrID,OrderQty,ShippedQty,ShippedValue,recDirty,recEnable,recUser,ComponentType,ColorID) " & _
                " values('" & sNewID & "','" & CommonFxn.ApplicationValues.Item("Location") & "','" & sPOItemHdrID & "'," & Val(dtItm.Rows(iLoop).Item("MasterQty")) & ",0,0,1,1, " & _
                " '" & CommonFxn.User.ID & "',1,'" & Trim(dtItm.Rows(iLoop).Item("ColorID")) & "') "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                ErrorMessage = "Could not Insert Item details in Item Color Detail Table"
                Return False
            End If
            drColor = dsOther.Tables(0).Select("EDIData1ID='" & dtItm.Rows(iLoop).Item("pRowID") & "'")
            If drColor.Length > 0 Then
                For R = 0 To drColor.Length - 1
                    sNewID = CommonFxn.GenerateNewID("POItemHdrShipToDtl")
                    strQry = "Insert Into POItemHdrShipToDtl(pRowID,LocID,POItemHdrID,OrderQty,ShippedQty,ShippedValue,recDirty,recEnable,recUser,ComponentType,ColorID) " & _
                        " values('" & sNewID & "','" & CommonFxn.ApplicationValues.Item("Location") & "','" & sPOItemHdrID & "'," & Val(drColor(R).Item("Qty").ToString()) & ",0,0,1,1, " & _
                        " '" & CommonFxn.User.ID & "',1,'" & Trim(drColor(R).Item("ColorID")) & "') "
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorMessage = "Could not Insert Item Color Detail Table"
                        Return False
                    End If
                Next
            End If

        End If



        Return True
    End Function

    Public Function POOtherData(ByVal dsOther As DataSet, ByVal dtItm As DataTable, ByVal iLoop As Integer, ByVal sPOItemHdrID As String, ByVal iWType As Integer) As Boolean
        Dim drColor(), drConsignee() As DataRow
        Dim sNewID, sNewID2, sNewPOItemDtlID As String

  
        If Trim(dtItm.Rows(iLoop).Item("ConsigneePortID")) <> "" And Trim(dtItm.Rows(iLoop).Item("SizeGroupID")) <> "" Then

            sNewID = CommonFxn.GenerateNewID("POItemHdrShipToDtl")
            strQry = "Insert Into POItemHdrShipToDtl(pRowID,LocID,POItemHdrID,OrderQty,ShippedQty,recDirty,recEnable,recUser,ComponentType,ShipToID) " & _
                " values('" & sNewID & "','" & CommonFxn.ApplicationValues.Item("Location") & "','" & sPOItemHdrID & "'," & Val(dtItm.Rows(iLoop).Item("MasterQty")) & ",0,1,1, " & _
                " '" & CommonFxn.User.ID & "',0,'" & Trim(dtItm.Rows(iLoop).Item("ConsigneePortID")) & "') "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                ErrorMessage = "Could not Insert Item details in Item Detail Table"
                Return False
            End If
            'Size Entry Start

            drConsignee = dsOther.Tables(2).Select("EDIData1ID='" & Trim(dtEDIDtl.Rows(iLoop).Item("pRowID")) & "'")
            If drConsignee.Length > 0 Then
                For S = 0 To drConsignee.Length - 1
                    sNewID2 = CommonFxn.GenerateNewID("POItemHdrShipToSizeDtl")
                    strQry = "Insert Into POItemHdrShipToSizeDtl(pRowID,LocID,POItemHdrID,SizeId,OrderQty,recDirty,recEnable,recUser,ComponentType,ShipToID) " & _
           " values('" & sNewID2 & "','" & CommonFxn.ApplicationValues.Item("Location") & "','" & sPOItemHdrID & "','" & Trim(drConsignee(S).Item("SizeID")) & "'," & Val(drConsignee(S).Item("Qty").ToString()) & ",1,1, " & _
           " '" & CommonFxn.User.ID & "',0,'" & Trim(dtItm.Rows(iLoop).Item("ConsigneePortID")) & "') "
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorMessage = "Could not Insert Item details in Item Detail Table"
                        Return False
                    End If
                Next
            End If

            'Size Entry End



            drColor = dsOther.Tables(1).Select("EDIData1ID='" & dtItm.Rows(iLoop).Item("pRowID") & "'")
            If drColor.Length > 0 Then
                For R = 0 To drColor.Length - 1
                    sNewID = CommonFxn.GenerateNewID("POItemHdrShipToDtl")
                    strQry = "Insert Into POItemHdrShipToDtl(pRowID,LocID,POItemHdrID,OrderQty,ShippedQty,ShippedValue,recDirty,recEnable,recUser,ComponentType,ShipToID) " & _
                        " values('" & sNewID & "','" & CommonFxn.ApplicationValues.Item("Location") & "','" & sPOItemHdrID & "'," & Val(drColor(R).Item("Qty").ToString()) & ",0,0,1,1, " & _
                        " '" & CommonFxn.User.ID & "',0,'" & Trim(drColor(R).Item("ConsigneePortID")) & "') "
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorMessage = "Could not Insert Item details in Item Detail Table"
                        Return False
                    End If
                    'Size Entry Start
                    If Trim(dtItm.Rows(iLoop).Item("SizeGroupID")) <> "" Then
                        drConsignee = dsOther.Tables(2).Select("EDIData3ID='" & Trim(drColor(R).Item("pRowID")) & "'")
                        If drConsignee.Length > 0 Then
                            For S = 0 To drConsignee.Length - 1
                                sNewID2 = CommonFxn.GenerateNewID("POItemHdrShipToSizeDtl")
                                strQry = "Insert Into POItemHdrShipToSizeDtl(pRowID,LocID,POItemHdrID,SizeId,OrderQty,recDirty,recEnable,recUser,ComponentType,ShipToID) " & _
                       " values('" & sNewID2 & "','" & CommonFxn.ApplicationValues.Item("Location") & "','" & sPOItemHdrID & "','" & Trim(drConsignee(S).Item("SizeID")) & "'," & Val(drConsignee(S).Item("Qty").ToString()) & ",1,1, " & _
                       " '" & CommonFxn.User.ID & "',0,'" & Trim(drColor(R).Item("ConsigneePortID")) & "') "
                                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                    ErrorMessage = "Could not Insert Item details in Item Detail Table"
                                    Return False
                                End If
                            Next
                        End If
                    End If
                    'Size Entry End
                Next
            End If
        ElseIf Trim(dtItm.Rows(iLoop).Item("SizeGroupID")) <> "" Then
            'Size Entry Start
            If Trim(dtItm.Rows(iLoop).Item("SizeGroupID")) <> "" Then
                drConsignee = dsOther.Tables(2).Select("EDIData1ID='" & Trim(dtEDIDtl.Rows(iLoop).Item("pRowID")) & "'")
                If drConsignee.Length > 0 Then
                    For S = 0 To drConsignee.Length - 1
                        sNewID2 = CommonFxn.GenerateNewID("POItemHdrSizeDtl")
                        strQry = "Insert Into POItemHdrSizeDtl(pRowID,LocID,POItemHdrID,SizeId,OrderQty,ShippedValue,recDirty,recEnable,recUser) " & _
               " values('" & sNewID2 & "','" & CommonFxn.ApplicationValues.Item("Location") & "','" & sPOItemHdrID & "','" & Trim(drConsignee(S).Item("SizeID")) & "'," & Val(drConsignee(S).Item("Qty").ToString()) & ",0,1,1, " & _
               " '" & CommonFxn.User.ID & "') "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorMessage = "Could not Insert Item details in Item Size Detail Table"
                            Return False
                        End If
                    Next
                End If
            End If
            'Size Entry End
        ElseIf Trim(dtItm.Rows(iLoop).Item("ConsigneePortID")) <> "" Then
            sNewID = CommonFxn.GenerateNewID("POItemHdrShipToDtl")
            strQry = "Insert Into POItemHdrShipToDtl(pRowID,LocID,POItemHdrID,OrderQty,ShippedQty,ShippedValue,recDirty,recEnable,recUser,ComponentType,ShipToID) " & _
                " values('" & sNewID & "','" & CommonFxn.ApplicationValues.Item("Location") & "','" & sPOItemHdrID & "'," & Val(dtItm.Rows(iLoop).Item("MasterQty")) & ",0,0,1,1, " & _
                " '" & CommonFxn.User.ID & "',0,'" & Trim(dtItm.Rows(iLoop).Item("ConsigneePortID")) & "') "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                ErrorMessage = "Could not Insert Item details in Item Detail Table"
                Return False
            End If
        End If


        Return True
    End Function
#End Region

#End Region

#Region " Process DSR Data "
    Private Function ProcessDSRHdr(ByVal strEDIRowID As String, Optional ByVal iWType As Integer = 0) As Boolean
        If Trim(strEDIRowID) = "" Then Return False

        '----- Load User Rights ---------------------------------------------------
        blnProcess = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "002")
        blnProcessTeam = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "004")
        ' -------------------------------------------------------------------------

        ' ----- Load EDI Data ------------------------------------------------
        If Not LoadDSREDIDetails(strEDIRowID) Then Return False
        ' --------------------------------------------------------------------

        ' ----- Validate EDI Data --------------------------------------------
        ' Varify, if ready to process
        If dtEDIHdr.Rows(0).Item("IsMapped") <> 1 _
                Or Not IsDBNull(dtEDIHdr.Rows(0).Item("recProcessDt")) _
                Or Not IsDBNull(dtEDIHdr.Rows(0).Item("recSkipDt")) Then
            ErrorMessage = "Could not process your request!"
            Return False
        End If

        ' Validate Mandatory Fields
        If Trim(dtEDIHdr.Rows(0).Item("InvID")) = "" _
                Or IsDBNull(dtEDIHdr.Rows(0).Item("ETD")) _
                Or IsDBNull(dtEDIHdr.Rows(0).Item("ETA")) _
                Or Trim(dtEDIHdr.Rows(0).Item("VesselName")) = "" _
                Or Trim(dtEDIHdr.Rows(0).Item("AWBNo")) = "" Then
            strValue = ""
            If Trim(dtEDIHdr.Rows(0).Item("InvID")) = "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & "Invoice No."
            If IsDBNull(dtEDIHdr.Rows(0).Item("ETD")) Then strValue &= IIf(Trim(strValue) = "", "", ", ") & "ETD"
            If IsDBNull(dtEDIHdr.Rows(0).Item("ETA")) Then strValue &= IIf(Trim(strValue) = "", "", ", ") & "ETA"
            If Trim(dtEDIHdr.Rows(0).Item("VesselName")) = "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & "Vessel"
            If Trim(dtEDIHdr.Rows(0).Item("AWBNo")) = "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & "AWB No."
            ErrorMessage = strValue & " are manadatory fields.  Cannot update Vessel Details!"
            Return False
        End If
        ' --------------------------------------------------------------------

        ' ----- Update Vessel Details ----------------------------------------
        Dim ds = CommonFxn.GetData("Exec EDI_Import_DSR " & _
                               " @LocID = '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                               " @EDIData0ID = '" & strEDIRowID & "'," & _
                               " @recUserID = '" & CommonFxn.User.ID & "'")
        If ds Is Nothing OrElse ds.Tables.Count < 1 OrElse ds.Tables(0).Rows.Count < 1 Then
            ErrorMessage = "Unable to Process Data."
            Return False
        End If

        ErrorMessage = ds.Tables(0).Rows(0)(0).ToString()
        Return String.IsNullOrEmpty(ds.Tables(0).Rows(0)(0).ToString())
        ' --------------------------------------------------------------------

        Return True
    End Function

    Private Function LoadDSREDIDetails(ByVal strEDIRowID As String) As Boolean
        Dim IsInvoiceReady As Int16

        ' ======== Load Header ==========================================================================
        strQry = " Select d0.pRowID, d0.EDIFileID, d0.IsMapped, d0.IsMapped0, d0.IsMapped1, " & _
            " ISNULL(d0.InvID,'') As InvID, d0.InvNo, ISNULL(d0.MBL,'') As MBL, ISNULL(d0.VesselName,'') As VesselName, " & _
            " ISNULL(d0.AWBNo,'') As AWBNo, d0.AWBDate, d0.ETD, d0.ETA, " & _
            " /*(Select Count(*) From SubTeamDtl sd Where sd.SubTeamHdrID = d0.MRID And sd.UserID = '" & CommonFxn.User.ID & "') as IsMyTeam,*/ " & _
            " " & _
            " pl.EDIType, sys.MainDescr as EDITypeDs, " & _
            " ISNULL(fl.EDIProfileID,'') As EDIProfileID, pl.ProfileName, " & _
            " fl.pRowID as FileLogID, ISNull(fl.EDIFileName,'') As EDIFileName, " & _
            " fl.ImportDt, fl.EDIFileCreationDate, fl.EDIFileModificationDate, fl.EDIFileSize, fl.EDIFileExtn, " & _
            " ISNULL((Select Top 1 ft.FileIcon From FileTypes ft Where ft.FileExtn = Upper(fl.EDIFileExtn)),'') As FileIcon, " & _
            " d0.recSkipDt, d0.recProcessDt, d0.recAddDt, d0.recUser, d0.recDt " & _
            " " & _
            " From EDI_DSR0 d0 " & _
            " Inner Join EDIUploadFileLog fl on fl.pRowID = d0.EDIFileID " & _
            " Inner Join EDIProfileHdr pl on pl.pRowID = fl.EDIProfileID " & _
            " Inner Join sysData22 sys on sys.GenID = '61' And sys.MainID = pl.EDIType " & _
            " " & _
            " Where d0.pRowID = '" & strEDIRowID & "' "
        ds = CommonFxn.GetData(strQry)
        dtEDIHdr = ds.Tables(0)
        If dtEDIHdr.Rows.Count < 1 Then
            ErrorMessage = "The EDI Row Data cannot be found!"
            Return False
        End If
        ' ===============================================================================================

        '' ----- Validate Rights ----------------------------------------------
        'If blnProcess Or (blnProcessTeam And dtEDIHdr.Rows(0).Item("IsMyTeam") > 0) Then
        'Else
        '    ErrorMessage = "DO not have rights to process purchase order"
        '    Return False
        'End If
        '' --------------------------------------------------------------------

        ' ======== Load Addiional Data ==================================================================
        ' -- Load Existing PO Details ---------------------------------------------
        strQry = "Select d0.pRowID, d0.InvNo, d0.InvDt, d0.recAddDt, d0.recUser, d0.recDt, d0.Status " & _
            " From InvoiceHdr d0 " & _
            " Where d0.pRowID = '" & dtEDIHdr.Rows(0).Item("InvID") & "' "
        ' -------------------------------------------------------------------------

        ' -- Load EDI PO Item Details ---------------------------------------------
        strQry &= "          " & Chr(253) & "                " & _
            " Select d1.pRowID, ISNULL(d1.InvoicePODtlID,'') As InvoicePODtlID, " & _
            " d1.IsMapped, " & _
            " ISNULL(d1.POID,'') As POID, ISNULL(d1.BuyerPONo,'') As BuyerPONo, ISNULL(d1.Container,'') As Container, " & _
            " ISNULL(d1.ItemID,'') As ItemID, ISNULL(it.ItemNo,'') As ItemNo, " & _
            " ISNULL(it.ItemDescr,'') As ItemDescr, " & _
            " 0 as recDirty " & _
            " From EDI_DSR1 d1 " & _
            " Left Join ItemMst it On it.pRowID = d1.ItemID " & _
            " Left Join GenMst gdProd on gdProd.GenID = '035' And gdProd.pGenRowID = it.ProdID " & _
            " Where d1.EDIData0ID = '" & dtEDIHdr.Rows(0).Item("pRowID") & "' "

        ' -------------------------------------------------------------------------
        ds = CommonFxn.GetData(strQry)
        dtPOHdr = ds.Tables(0)
        dtEDIDtl = ds.Tables(1)

        If dtPOHdr.Rows.Count > 0 Then
            If dtPOHdr.Rows(0).Item("Status") = 20 Then IsInvoiceReady = 1
        End If
        ' ===============================================================================================

        If IsInvoiceReady = 0 Then
            ErrorMessage = "Mark the Invoice Ready before it can be Updated!"
            Return False
        End If
        Return True
    End Function
#End Region

End Class
