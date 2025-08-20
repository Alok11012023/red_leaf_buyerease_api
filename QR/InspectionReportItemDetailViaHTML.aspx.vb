Namespace BuyerEaseBH

    Partial Class InspectionReportItemDetailViaHTML
        Inherits System.Web.UI.Page

        Public DataSet As DataSet
        Public CommonFxn As CommonLayer.Common
        Public DicCapFxn As DictionaryCaption
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public QRParamFxn As QRQualiltyParameter
        Public QRFitnessFxn As QRFitnessCheck


        Public dtHdr, dtQRItemHdr, dtQRItemDtl, dtPkgApperance, dtSamplePurpose, dtPOEnclosures, dtTestReports, dtPOSize, dtPOShip, dtInspectionHistory As DataTable
        Public dtDefects, dtOnSiteMeasurement, dtItemMeasurement, dtDigitalImage, dtFormConfig, dtShip, dtSize, dtPOProdSpecs, dtQRProdSpecs, dtQRMoreParam, dtQRMoreParamSpecs, dtFabricCol, dtFabric As DataTable

        Public strOptionID, strQRHdrID, strQRPOItemHdrID, strQry, strRecType, sDefaultSampleSize, sDefaultInspLevel, strValue, strValue2 As String
        Public intMode, intLoop, intExShowNoShow, intInspectionMode, intAQLFormula, intDefectListType, intQuantityEntryMode, intPOTestReportMode, _
               intMoreParamFormat As Integer
        Public IsPOApprovalEnabled, blnSizeBreakUP, blnShipToBreakUP, blnCheckList, blnSync As Boolean
        Public blnPackagingAppearance, blnPackagingMeasurement, blnBarcodes, blnEnclosure, blnLinkDigital, blnSampleSizeCode As Boolean
        Public intOnSiteTest, intWorkmanship, intSamplePurpose, intItemMeasurement, intDigital, intProdSpecs, intQRInspectionHistory, intFabricInspection As Integer

#Region " Web Form Designer Generated Code "

        'This call is required by the Web Form Designer.
        <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()
        End Sub

        Private Sub Page_Init(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Init
            InitializeComponent()
        End Sub
#End Region

        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(InspectionReportItemDetailViaHTML))

            CommonFxn = Session("CommonFxn")
            DicCapFxn = New DictionaryCaption(CommonFxn)
            FrontObject = New FrontCommon(CommonFxn, DicCapFxn)
            POFxn = New POClass(CommonFxn)
            QRParamFxn = New QRQualiltyParameter(CommonFxn, DicCapFxn)
            QRFitnessFxn = New QRFitnessCheck(CommonFxn, DicCapFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strQRHdrID = Trim(Request("QRHdrID"))
            strQRPOItemHdrID = Trim(Request("QRPOItemHdrID"))
            intMode = 0 ''Val(Request("Mode"))

            '-------- Get Rec Type ----------------------------------------------- 
            strRecType = Trim(Request("RecType"))
            '---------------------------------------------------------------------

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
            End If

            If CommonFxn.User.LoggedIn Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))

            ' -- Added by Mohit On 19 sep 2015 to Support Offline Inspection Synchronization
            blnSync = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~68")) > 0

            '---------Check Rules ------------------------------------------------
            IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0
            '---------------------------------------------------------------------
            If Not LoadDataTables() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))

            DicCapFxn.LoadDictionaryCaption("51", intMoreParamFormat > 0)

            strValue = Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~544")) & "( " & FrontObject.removeZeros(strQRHdrID, 3) & " ) " & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~542"))
            strValue2 = Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~544")) & "( " & FrontObject.removeZeros(strQRHdrID, 3) & " ) " & Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~542"))

            Me.Title = strValue & IIf(strValue <> strValue2, " " & strValue2, "")
            tdTopHeader.InnerText = Me.Title
        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("INSPITEMDETAILS")
            BuildClientSideScript()
        End Sub

#Region " Load Data "
        Private Function LoadDataTables() As Boolean
            If Trim(strQRHdrID) = "" OrElse Trim(strQRPOItemHdrID) = "" Then Return False

            ' ======== Load QR Header ======================================================================
            ' -------- Build Query ---------------------------------------------
            strQry = " SELECT QRHdr.POType, QRHdr.InspectionDt, ISNULL(QRHdr.InspectionMode,0) As InspectionMode, QRHdr.DefectListType, ISNULL(QRHdr.AQLFormula,0) As AQLFormula," & _
                " ISNULL(QRHdr.QRParamFormat,0) As QRParamFormat, ISNULL(Cust.DisplayName,'') as Customer, ISNULL(Co.DisplayName,'') as CompanyName, " & _
                " ISNULL(Ven.DisplayName,'') as Vendor, ISNULL(VenAss.DisplayName, '') as VendorAddress, QRHdr.VendorContact, " & _
                " ISNULL(shQR.UserName,'') As QR, ISNULL(sdQR.UserName,'') as Inspector, ISNULL(gPOQAStatus.MainDescr,'') As POQAStatus, " & _
                " ISNULL(QRHdr.ActivityID, '') as ActivityID, ISNULL(gActivity.MainDescr,'') As Activity, " & _
                " ISNULL(QRHdr.ArrivalTime, '') As ArrivalTime, ISNULL(QRHdr.InspStartTime,'') As InspStartTime, ISNULL(QRHdr.CompleteTime,'') As CompleteTime, " & _
                " ISNULL(QRHdr.InspectionLevel, '') as InspectionLevelID, " & _
                " ISNULL(QRHdr.QLMajor,'') as QLMajorID, ISNULL(QRHdr.QLMinor, '') as QLMinorID, " & _
                " InspectionLevelDescr = (Case InsLevel.InspAbbrv When '' Then InsLevel.InspDescr Else InsLevel.InspAbbrv End), " & _
                " ISNULL(QLMaj.QualityLevel,'') As QLMajorDescr, ISNULL(QLMin.QualityLevel,'') As QLMinorDescr, " & _
                " ISNULL(QRHdr.SampleCodeID,'') As WorkmanShip_SampleSizeID, " & _
                " ISNULL(SampleSize.MainDescr,'') + (CASE WHEN SampleSize.numVal1 > 0 Then ' (' + lTrim(Str(SampleSize.numVal1,10)) + ')' Else '' End) As WorkmanShip_SampleSizeDescr, " & _
                " QRHdr.CritialDefectsAllowed, QRHdr.MajorDefectsAllowed, QRHdr.MinorDefectsAllowed, " & _
                " QRHdr.CriticalDefect, QRHdr.MajorDefect,  QRHdr.MinorDefect, " & _
                " ISNULL(QROtherItem.OCriticalDefect,0) As OCriticalDefect, ISNULL(QROtherItem.OMajorDefect,0) As OMajorDefect,  ISNULL(QROtherItem.OMinorDefect,0) As OMinorDefect, "

            If CommonFxn.User.ContactType = 1 Then          ' Customer
                strQry &= " (Case ISNULL(QRHdr.CustomerID,'') When '" & CommonFxn.User.ContactID & "' Then '05' Else '-1' End) As TeamMode, "
            ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
                strQry &= " (Case ISNULL(QRHdr.VendorID,'') When '" & CommonFxn.User.ContactID & "' Then '05' Else '-1' End) As TeamMode, "
            Else
                strQry &= " ISNULL((" & POFxn.GetQRTeamMode("QRHdr", CommonFxn.User.ID) & "),'-1') As TeamMode, "
            End If
            strQry &= " ISNULL(QRHdr.Status, '') as Status, ISNULL(sysStatus.MainDescr,'') As StatusDescr " & _
                " From QRFeedbackhdr QRHdr " & _
                " Left Join (SELECT oOtem.QRHdrID, SUM(oOtem.CriticalDefect) As OCriticalDefect, " & _
                "               SUM(oOtem.MajorDefect) As OMajorDefect, SUM(oOtem.MinorDefect) As OMinorDefect " & _
                "           FROM QRPOItemHdr oOtem " & _
                "           WHERE oOtem.QRHdrID = '" & Trim(strQRHdrID) & "' AND oOtem.pRowID <> '" & Trim(strQRPOItemHdrID) & "' " & _
                "           GROUP BY oOtem.QRHdrID " & _
                "       ) QROtherItem on QROtherItem.QRHdrID = QRHdr.pRowID " & _
                " Left Join AssoHeader Cust On Cust.pRowID = QRHdr.CustomerID " & _
                " Left Join AssoHeader Co On CO.pRowID = QRHdr.CompanyID " & _
                " Left Join AssoHeader Ven On Ven.pRowID = QRHdr.VendorID " & _
                " Left Join AssoAddress VenAss On VenAss.pRowID = QRHdr.VendorAddress And AssoMainID = '02' And AddrType < 30 " & _
                " Left join SubTeamHeader shQR ON shQR.pRowID = QRHdr.QRID " & _
                " LEFT JOIN SubTeamDetail sdQR ON sdQR.pRowID = QRHdr.InspectorID " & _
                " Left Join GenMst gPOQAStatus On gPOQAStatus.pGenRowID = QRHdr.POQAStatusID And gPOQAStatus.GenId = '360' " & _
                " Left Join GenMst gActivity On gActivity.pGenRowID = QRHdr.ActivityId And gActivity.GenId = '045' " & _
                " Left Join InsplvlHdr InsLevel On InsLevel.pRowID = QRHdr.InspectionLevel " & _
                " Left Join QualityLevel QLMaj On QLMaj.pRowID = QRHdr.QLMajor " & _
                " Left Join QualityLevel QLMin On QLMin.pRowID = QRHdr.QLMinor " & _
                " Left Join GenMst SampleSize On SampleSize.pGenRowID = QRHdr.SampleCodeID  " & _
                " Left Join sysdata22 sysStatus On sysStatus.GenID = '36' And convert(int,sysStatus.MainId) = convert(int,QRHdr.status) " & _
                " Where QRHdr.pRowID = '" & Trim(strQRHdrID) & "'"
            If CommonFxn.User.ContactType > 0 Then
                strQry &= " And " & IIf(CommonFxn.User.ContactType = 2, "QRHdr.VendorID", "QRHdr.CustomerID") _
                    & " = '" & CommonFxn.User.ContactID & "' "
                If Trim(CommonFxn.User.AssoContactID) <> "" Then
                    strQry &= " And QRHdr.pRowID in (Select QRPOItemDtl.QRHdrID From QRPOItemDtl " & _
                        "               Inner Join POItemDtl on POItemDtl.pRowID = QRPOItemDtl.POItemDtlRowID " & _
                        "               Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                        "               Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                        "               Where QRPOItemDtl.QRHdrID = QRHdr.pRowID " & _
                        "                   And " & IIf(CommonFxn.User.ContactType = 2, "POHdr.MerchID", "POHdr.BuyerID") & _
                        "                               = '" & Trim(CommonFxn.User.AssoContactID) & "' ) "
                End If
            End If
            ' ------------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            If IsNothing(DataSet) OrElse DataSet.Tables.Count < 1 OrElse DataSet.Tables(0).Rows.Count < 1 Then Return False
            dtHdr = DataSet.Tables(0)
            'If Val(dtHdr.Rows(0).Item("TeamMode")) < 0 Then Return False
            sDefaultSampleSize = Trim(FrontObject.RetrieveInfo("GenMst", "GenID='320' AND numVal2 > 0", "pGenRowId", True, "pGenRowId Desc"))
            sDefaultInspLevel = Trim(FrontObject.RetrieveInfo("InsplvlHdr", "IsDefault > 0", "pRowId", True, "pRowId Desc"))
            ' ==============================================================================================

            ' ---- Load Item & PO Details --------------------------------------
            If Not LoadQRItemHeader() Then Return False
            intInspectionMode = Val(dtHdr.Rows(0).Item("InspectionMode"))
            intAQLFormula = Val(dtHdr.Rows(0).Item("AQLFormula"))

            intMoreParamFormat = 0
            If (Val(strRecType) = 0 OrElse Val(strRecType.Substring(2, 1)) > 0) Then intMoreParamFormat = Val(dtHdr.Rows(0).Item("QRParamFormat"))

            If Not LoadQRItemPODetails() Then Return False
            If Not LoadQRItemHeaderFromPOItemDetails() Then Return False
            ' ------------------------------------------------------------------

            ' ---- Initialize Variables ----------------------------------------
            '' 0~Piece wise|1~Defect List|2~Check List|3~Defect List with Optional Details|4~Check List with Optional Details
            intDefectListType = Val(dtHdr.Rows(0).Item("DefectListType"))
            blnCheckList = intDefectListType > 2
            intDefectListType = IIf(intDefectListType = 2 Or intDefectListType = 4, 2, 1)

            blnPackagingAppearance = False : blnPackagingMeasurement = False : blnBarcodes = False
            blnEnclosure = False : blnLinkDigital = False
            blnSampleSizeCode = False : blnSizeBreakUP = False : blnShipToBreakUP = False

            intPOTestReportMode = 7 : intQuantityEntryMode = 0 : intOnSiteTest = 7 : intWorkmanship = 7 : intSamplePurpose = 7
            intDigital = 7 : intProdSpecs = 7 : intQRInspectionHistory = 7 : intFabricInspection = 7
            '' 0~Show|7~Hide
            If (Val(strRecType) = 0 OrElse Val(strRecType.Substring(0, 1)) > 0) Then blnPackagingAppearance = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.PackagingAppearance, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 7

            '' 0~Show & Always Print|1~Show, but print if specified|7~Hide

            If (Val(strRecType) = 0 OrElse Val(strRecType.Substring(0, 1)) > 0) Then blnPackagingMeasurement = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.PackagingMeasurement, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 7

            '' 0~Show|7~Hide
            ' blnCartonPackDetails = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.CartonPackDetails, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 7

            '' 0~Show|7~Hide
            If (Val(strRecType) = 0 OrElse Val(strRecType.Substring(0, 1)) > 0) Then blnBarcodes = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.BarcodeDetails, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 7

            '' 0~Show & Always Print|1~Show, but print if specified|7~Hide
            If (Val(strRecType) = 0 OrElse Val(strRecType.Substring(0, 1)) > 0) Then intOnSiteTest = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.OnSiteTestsDuringInspection, Trim(dtHdr.Rows(0).Item("ActivityID")))

            '' 0~Show & Always Print|1~Show, but print if specified|7~Hide
            'If (Val(strRecType) = 0 OrElse Val(strRecType.Substring(0, 1)) > 0) Then blnFabricInspection = intInspectionMode > 3 AndAlso Trim(dtQRItemHdr.Rows(0).Item("QRItemBaseMaterialID")) <> "" AndAlso FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.FabricInspection, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 7
            If (Val(strRecType) = 0 OrElse Val(strRecType.Substring(0, 1)) > 0) Then intFabricInspection = IIf(intInspectionMode > 3 AndAlso Trim(dtQRItemHdr.Rows(0).Item("QRItemBaseMaterialID")) <> "", FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.FabricInspection, Trim(dtHdr.Rows(0).Item("ActivityID"))), 7)

            '' 0~Show & Always Print|1~Show, but print if specified|7~Hide
            If (Val(strRecType) = 0 OrElse Val(strRecType.Substring(1, 1)) > 0) Then intWorkmanship = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.WorkmanshipAndDefectChecklist, Trim(dtHdr.Rows(0).Item("ActivityID")))

            '' 0~No|1~Yes
            If intWorkmanship <> 7 Then blnLinkDigital = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.LinkWorkManShipToDigital, Trim(dtHdr.Rows(0).Item("ActivityID"))) > 0

            '' 0~Show & Always Print|1~Show, but print if specified|7~Hide
            If (Val(strRecType) = 0 OrElse Val(strRecType.Substring(0, 1)) > 0) Then intSamplePurpose = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.SampleCollectedDuringInspection, Trim(dtHdr.Rows(0).Item("ActivityID")))

            '' 0~Show & Always Print|1~Show, but print if specified|7~Hide
            If (Val(strRecType) = 0 OrElse Val(strRecType.Substring(0, 1)) > 0) Then intItemMeasurement = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.ItemMeasurement, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 7

            '' 0~Show|7~Hide
            If (Val(strRecType) = 0 OrElse Val(strRecType.Substring(0, 1)) > 0) Then blnEnclosure = False 'FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.EnclosureAsPerPurchaseOrder, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 7

            '' 0~Show Test Activities As Required|3~Show Test Reports as Available|1~Show, but do not print|7~Hide
            If (Val(strRecType) = 0 OrElse Val(strRecType.Substring(0, 1)) > 0) Then intPOTestReportMode = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.TestReportsAsPerTnA, Trim(dtHdr.Rows(0).Item("ActivityID")))

            '' 0~Show & Always Print|1~Show, but print if specified|7~Hide
            If (Val(strRecType) = 0 OrElse Val(strRecType.Substring(3, 1)) > 0) Then intDigital = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.DigitalsPhotosImages, Trim(dtHdr.Rows(0).Item("ActivityID")))

            '' 0~Show & Always Print|1~Show, but print if specified|7~Hide
            If (Val(strRecType) = 0 OrElse Val(strRecType.Substring(0, 1)) > 0) Then intProdSpecs = Trim(dtQRItemHdr.Rows(0).Item("ProdID")) <> "" AndAlso FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.ProductSpecification, Trim(dtHdr.Rows(0).Item("ActivityID")))

            '' 0~Show & Always Print|1~Show, but print if specified|7~Hide
            If (Val(strRecType) = 0 OrElse Val(strRecType.Substring(0, 1)) > 0) Then intQRInspectionHistory = 7 ' FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.InspectionHistory, Trim(dtHdr.Rows(0).Item("ActivityID")))

            '' 0~Show from Master|7~Show from Master + Feed
            blnSampleSizeCode = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.SampleSize, Trim(dtHdr.Rows(0).Item("ActivityID"))) > 5

            '' 0~Not Applicable|1~Applicable
            blnSizeBreakUP = (intInspectionMode < 4) : blnShipToBreakUP = blnSizeBreakUP
            If blnSizeBreakUP AndAlso FrontObject.ActivityGroupID(Trim(dtHdr.Rows(0).Item("ActivityID"))) <> FrontCommon.InspectionActivityGroup.Final Then
                blnSizeBreakUP = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.SizeWiseQuantities, Trim(dtHdr.Rows(0).Item("ActivityID"))) > 0
                blnShipToBreakUP = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.PortWiseQuantities, Trim(dtHdr.Rows(0).Item("ActivityID"))) > 0
            End If
            If blnSizeBreakUP Then blnSizeBreakUP = dtQRItemDtl.Select("IsSize > 0 And ItemSizeGroupID <> ''").Length > 0
            If blnShipToBreakUP Then blnShipToBreakUP = dtQRItemDtl.Select("ShipToCount > 0").Length > 0

            If intInspectionMode < 2 AndAlso intAQLFormula > 1 AndAlso dtQRItemDtl.Rows.Count < 2 AndAlso Not blnShipToBreakUP AndAlso Not blnSizeBreakUP Then intQuantityEntryMode = 1
            ' ------------------------------------------------------------------

            '--------- Load Details ---------------------------------------------
            QRParamFxn.LoadQRParamDetails(intMode, strQRHdrID, strQRPOItemHdrID, FrontObject.ActivityGroupID(Trim(dtHdr.Rows(0).Item("ActivityID"))), 6, True)
            QRFitnessFxn.LoadQRFitnessDetails(intMode, strQRHdrID, strQRPOItemHdrID, FrontObject.ActivityGroupID(Trim(dtHdr.Rows(0).Item("ActivityID"))), 6, True)
            LoadQRItemHeader_PackagingAppearance()
            LoadQRItemDetails_Workmanship()
            LoadQRItemDetails_SamplePurpose()
            LoadQRItemDetails_OnSiteTest()
            LoadQRItemDetails_ItemMeasurement()
            LoadQRItemDetails_DigitalImage()
            LoadQRItemDetails_ProductSpecification()
            LoadQRItemDetails_TestReport()
            LoadQRItemDetails_MoreParameters()
            LoadQRItemDetails_FabricInspection()
            '--------------------------------------------------------------------
            ' ======================================================================================
            Return True
        End Function

        Private Function LoadQRItemHeader() As Boolean
            ' == Load Inspection Details for Item ==================================================
            strQry = " SELECT ISNULL(QRPOItemHdr.Qty_Remark,'') As Qty_Remark, "

            '' -- Multiple Base Material, HologramNo
            strQry &= " isnull(mst.ItemDescr,'') + ISNULL((Stuff(( " & _
                                                        " Select Distinct ', ' + m.Level1 " & _
                                                        " From ItemCostSheet c " & _
                                                        " Inner Join MaterialMst m On m.pRowID = c.MaterialID And m.pRowID <> ItemMst.BaseMatID " & _
                                                        " Where ItemID = QRPOItemHdr.ItemID And c.MaterialID Is NOt NULL " & _
                                                        " For XML Path('') " & _
                                                        " ),1,(Case When isnull(mst.ItemDescr,'') <> '' Then 0 Else 1 End),'')),'') As BaseMaterials, " & _
                        " ISNULL(ItemMst.HologramNo,'') As HologramNo,"

            ' ------ Item, Color, and PO Details ----------------------------------
            strQry &= " CONVERT(VARCHAR(10),'') As ItemID, CONVERT(VARCHAR(10),'') As POItemHdrID, CONVERT(VARCHAR(100),'') As ItemNo, " & _
                " CONVERT(VARCHAR(100),'') As CustomerItemRef, CONVERT(VARCHAR(100),'') As CustomerItemDescr, CONVERT(VARCHAR(100),'') As ProductSize,  " & _
                " CONVERT(VARCHAR(100),'') As ColorDescrDtl, CONVERT(VARCHAR(100),'') As BrandDescr, CONVERT(Datetime, NULL) As EstimatedDt, " & _
                " CONVERT(VARCHAR(10),'') As ProdCatgID, CONVERT(VARCHAR(10),'') As ProdSubCatgID, " & _
                " CONVERT(VARCHAR(10),'') As ProdID, CONVERT(VARCHAR(100),'') As Product, " & _
                " CONVERT(VARCHAR(10),'') As POID, CONVERT(VARCHAR(100),'') As PONo, CONVERT(VARCHAR(max),'') As BuyerPONo, " & _
                " 0 As POStatus, 0 As ItemStatus, 0 as POHdrCount, 0 as POItemHdrCount, 0 as ItemCount, 0 as ItemStatusCount, 0 as ColorCount, " & _
                " ISNULL(QRPOItemHdr.BaseMaterialID, '') As QRItemBaseMaterialID, ISNULL(QRItemMM.ItemDescr, '') As QRItemBaseMaterialDs, "
            ' ---------------------------------------------------------------------

            ' --------------  5.2 Packaging Appearance and Labelling --------------
            strQry &= " PKG_App_InspectionLevelDescr = (CASE WHEN ISNULL(gdPKG_App_InspectionLevel.InspAbbrv,'') <> '' Then ISNULL(gdPKG_App_InspectionLevel.InspAbbrv,'') Else ISNULL(gdPKG_App_InspectionLevel.InspDescr,'') END), " & _
                " ISNULL(gdPKG_App_InspectionResult.MainDescr, '') As PKG_App_InspectionResultDescr , " & _
                " ISNULL(QRPOItemHdr.PKG_App_Remark,'') As PKG_App_Remark, " & _
                " PKG_App_Pallet_SampleSizeDescr = (CASE WHEN ISNULL(gdPKG_App_Pallet_SampleSize.Abbrv,'') <> '' Then ISNULL(gdPKG_App_Pallet_SampleSize.Abbrv,'') Else ISNULL(gdPKG_App_Pallet_SampleSize.MainDescr,'') END), " & _
                " PKG_App_Pallet_SampleSizeNumVal = ISNULL(gdPKG_App_Pallet_SampleSize.NumVal1,0)," & _
                " ISNULL(gdPKG_App_Pallet_InspectionResult.MainDescr,'') As PKG_App_Pallet_InspectionResultDescr , " & _
                " PKG_App_Master_SampleSizeDescr =  (CASE WHEN ISNULL(gdPKG_App_Master_SampleSize.Abbrv,'') <> '' Then ISNULL(gdPKG_App_Master_SampleSize.Abbrv,'') Else ISNULL(gdPKG_App_Master_SampleSize.MainDescr,'') END), " & _
                " PKG_App_Master_SampleSizeNumVal = ISNULL(gdPKG_App_Master_SampleSize.NumVal1,0)," & _
                " ISNULL(gdPKG_App_Master_InspectionResult.MainDescr,'') As PKG_App_Master_InspectionResultDescr , " & _
                " PKG_App_Inner_SampleSizeNumVal = ISNULL(gdPKG_App_Inner_SampleSize.NumVal1,0)," & _
                " PKG_App_Inner_SampleSizeDescr= (CASE WHEN ISNULL(gdPKG_App_Inner_SampleSize.Abbrv,'') <> '' Then ISNULL(gdPKG_App_Inner_SampleSize.Abbrv,'') Else ISNULL(gdPKG_App_Inner_SampleSize.MainDescr,'') END), " & _
                " ISNULL(gdPKG_App_Inner_InspectionResult.MainDescr,'') As PKG_App_Inner_InspectionResultDescr , " & _
                " PKG_App_Unit_SampleSizeDescr = (CASE WHEN ISNULL(gdPKG_App_Unit_SampleSize.Abbrv,'') <> '' Then ISNULL(gdPKG_App_Unit_SampleSize.Abbrv,'') Else ISNULL(gdPKG_App_Unit_SampleSize.MainDescr,'') END), " & _
                " PKG_App_Unit_SampleSizeNumVal = ISNULL(gdPKG_App_Unit_SampleSize.NumVal1,0)," & _
                " ISNULL(gdPKG_App_Unit_InspectionResult.MainDescr,'') As PKG_App_Unit_InspectionResultDescr," & _
                " PKG_App_ShippingMark_SampleSizeDescr= (CASE WHEN ISNULL(gdPKG_App_ShippingMark_SampleSize.Abbrv,'') <> '' Then ISNULL(gdPKG_App_ShippingMark_SampleSize.Abbrv,'') Else ISNULL(gdPKG_App_ShippingMark_SampleSize.MainDescr,'') END), " & _
                " PKG_App_ShippingMark_SampleSizeNumVal = ISNULL(gdPKG_App_ShippingMark_SampleSize.NumVal1,0)," & _
                " ISNULL(gdPKG_App_ShippingMark_InspectionResult.MainDescr,'') As PKG_App_ShippingMark_InspectionResultDescr, "

            ' ---------------------------------------------------------------------

            ' --------------  5.3 Packaging Measurement, Weight And Quantity ------
            strQry &= " PKG_Me_InspectionLevelDescr = (CASE WHEN ISNULL(gdPKG_Me_InspectionLevel.InspAbbrv,'') <> '' Then ISNULL(gdPKG_Me_InspectionLevel.InspAbbrv,'') Else ISNULL(gdPKG_Me_InspectionLevel.InspDescr,'') END), " & _
                " ISNULL(gdPKG_Me_InspectionResult.MainDescr,'') As PKG_Me_InspectionResultDescr, " & _
                " ISNULL(QRPOItemHdr.PKG_Me_Remark,'') As PKG_Me_Remark, "

            '' Pallet Measurements
            strQry &= " PKG_Me_Pallet_SampleSizeDescr = (CASE WHEN ISNULL(gdPKG_Me_Pallet_SampleSize.Abbrv,'') <> '' Then ISNULL(gdPKG_Me_Pallet_SampleSize.Abbrv,'') Else ISNULL(gdPKG_Me_Pallet_SampleSize.MainDescr,'') END), " & _
                " PKG_Me_Pallet_SampleSizeNumVal = ISNULL(gdPKG_Me_Pallet_SampleSize.NumVal1,0)," & _
                " ISNULL(gdPKG_Me_Pallet_InspectionResult.MainDescr,'') As PKG_Me_Pallet_InspectionResultDescr,  " & _
                " CONVERT(money,0) As PKG_Me_Pallet_SpecificationL, CONVERT(money,0) As PKG_Me_Pallet_SpecificationB, " & _
                " CONVERT(money,0) As PKG_Me_Pallet_SpecificationH, CONVERT(money,0) As PKG_Me_Pallet_SpecificationWt," & _
                " CONVERT(money,0) As PKG_Me_Pallet_SpecificationCBM, CONVERT(money,0) As PKG_Me_Pallet_SpecificationQty, " & _
                " ISNULL(QRPOItemHdr.PKG_Me_Pallet_FindingL,0) As PKG_Me_Pallet_FindingL, " & _
                " ISNULL(QRPOItemHdr.PKG_Me_Pallet_FindingB,0) As PKG_Me_Pallet_FindingB, " & _
                " ISNULL(QRPOItemHdr.PKG_Me_Pallet_FindingH,0) As PKG_Me_Pallet_FindingH, " & _
                " ISNULL(QRPOItemHdr.PKG_Me_Pallet_FindingWt,0) As PKG_Me_Pallet_FindingWt, " & _
                " ISNULL(QRPOItemHdr.PKG_Me_Pallet_FindingCBM,0) As PKG_Me_Pallet_FindingCBM, " & _
                " ISNULL(QRPOItemHdr.PKG_Me_Pallet_FindingQty,0) As PKG_Me_Pallet_FindingQty, " & _
                " ISNULL(QRPOItemHdr.PKG_Me_Pallet_Digitals,'') As PKG_Me_Pallet_Digitals, "

            '' Master Measurements
            strQry &= " PKG_Me_Master_SampleSizeDescr = (CASE WHEN ISNULL(gdPKG_Me_Master_SampleSize.Abbrv,'') <> '' Then ISNULL(gdPKG_Me_Master_SampleSize.Abbrv,'') Else ISNULL(gdPKG_Me_Master_SampleSize.MainDescr,'') END), " & _
                " PKG_Me_Master_SampleSizeNumVal = ISNULL(gdPKG_Me_Master_SampleSize.NumVal1,0)," & _
                " ISNULL(QRPOItemHdr.PKG_Me_Master_InspectionResultID,'') As PKG_Me_Master_InspectionResultID, " & _
                " ISNULL(gdPKG_Me_Master_InspectionResult.MainDescr,'') As PKG_Me_Master_InspectionResultDescr, " & _
                " CONVERT(money,0) As PKG_Me_Master_SpecificationL, CONVERT(money,0) As PKG_Me_Master_SpecificationB, " & _
                " CONVERT(money,0) As PKG_Me_Master_SpecificationH, CONVERT(money,0) As PKG_Me_Master_SpecificationWt," & _
                " CONVERT(money,0) As PKG_Me_Master_SpecificationCBM, CONVERT(money,0) As PKG_Me_Master_SpecificationQty, " & _
                " ISNULL(QRPOItemHdr.PKG_Me_Master_FindingL,0) As PKG_Me_Master_FindingL, " & _
                " ISNULL(QRPOItemHdr.PKG_Me_Master_FindingB,0) As PKG_Me_Master_FindingB, " & _
                " ISNULL(QRPOItemHdr.PKG_Me_Master_FindingH,0) As PKG_Me_Master_FindingH, " & _
                " ISNULL(QRPOItemHdr.PKG_Me_Master_FindingWt,0) As PKG_Me_Master_FindingWt, " & _
                " ISNULL(QRPOItemHdr.PKG_Me_Master_FindingCBM,0) As PKG_Me_Master_FindingCBM, " & _
                " ISNULL(QRPOItemHdr.PKG_Me_Master_FindingQty,0) As PKG_Me_Master_FindingQty, " & _
                " ISNULL(QRPOItemHdr.PKG_Me_Master_Digitals,'') As PKG_Me_Master_Digitals, "

            '' Inner Measurements
            strQry &= " PKG_Me_Inner_SampleSizeDescr = (CASE WHEN ISNULL(gdPKG_Me_Inner_SampleSize.Abbrv,'') <> '' Then ISNULL(gdPKG_Me_Inner_SampleSize.Abbrv,'') Else ISNULL(gdPKG_Me_Inner_SampleSize.MainDescr,'') END), " & _
                " PKG_Me_Inner_SampleSizeNumVal = ISNULL(gdPKG_Me_Inner_SampleSize.NumVal1,0)," & _
                " ISNULL(gdPKG_Me_Inner_InspectionResult.MainDescr,'') As PKG_Me_Inner_InspectionResultDescr, " & _
                " CONVERT(money,0) As PKG_Me_Inner_SpecificationL, CONVERT(money,0) As PKG_Me_Inner_SpecificationB, " & _
                " CONVERT(money,0) As PKG_Me_Inner_SpecificationH, CONVERT(money,0) As PKG_Me_Inner_SpecificationWt," & _
                " CONVERT(money,0) As PKG_Me_Inner_SpecificationCBM, CONVERT(money,0) As PKG_Me_Inner_SpecificationQty, " & _
                " ISNULL(QRPOItemHdr.PKG_Me_Inner_FindingL,0) As PKG_Me_Inner_FindingL, " & _
                " ISNULL(QRPOItemHdr.PKG_Me_Inner_FindingB,0) As PKG_Me_Inner_FindingB, " & _
                " ISNULL(QRPOItemHdr.PKG_Me_Inner_FindingH,0) As PKG_Me_Inner_FindingH, " & _
                " ISNULL(QRPOItemHdr.PKG_Me_Inner_FindingWt,0) As PKG_Me_Inner_FindingWt, " & _
                " ISNULL(QRPOItemHdr.PKG_Me_Inner_FindingCBM,0) As PKG_Me_Inner_FindingCBM, " & _
                " ISNULL(QRPOItemHdr.PKG_Me_Inner_FindingQty,0) As PKG_Me_Inner_FindingQty, " & _
                " ISNULL(QRPOItemHdr.PKG_Me_Inner_Digitals,'') As PKG_Me_Inner_Digitals, "

            '' Unit Measurements
            strQry &= " PKG_Me_Unit_SampleSizeDescr = (CASE WHEN ISNULL(gdPKG_Me_Unit_SampleSize.Abbrv,'') <> '' Then ISNULL(gdPKG_Me_Unit_SampleSize.Abbrv,'') Else ISNULL(gdPKG_Me_Unit_SampleSize.MainDescr,'') END),  " & _
                " PKG_Me_Unit_SampleSizeNumVal = ISNULL(gdPKG_Me_Unit_SampleSize.NumVal1,0)," & _
                " ISNULL(gdPKG_Me_Unit_InspectionResult.MainDescr,'') As PKG_Me_Unit_InspectionResultDescr, " & _
                " CONVERT(money,0) As PKG_Me_Unit_SpecificationL, CONVERT(money,0) As PKG_Me_Unit_SpecificationB, " & _
                " CONVERT(money,0) As PKG_Me_Unit_SpecificationH, CONVERT(money,0) As PKG_Me_Unit_SpecificationWt," & _
                " CONVERT(money,0) As PKG_Me_Unit_SpecificationCBM, " & _
                " ISNULL(QRPOItemHdr.PKG_Me_Unit_FindingL,0) As PKG_Me_Unit_FindingL, " & _
                " ISNULL(QRPOItemHdr.PKG_Me_Unit_FindingB,0) As PKG_Me_Unit_FindingB, " & _
                " ISNULL(QRPOItemHdr.PKG_Me_Unit_FindingH,0) As PKG_Me_Unit_FindingH, " & _
                " ISNULL(QRPOItemHdr.PKG_Me_Unit_FindingWt,0) As PKG_Me_Unit_FindingWt, " & _
                " ISNULL(QRPOItemHdr.PKG_Me_Unit_FindingCBM,0) As PKG_Me_Unit_FindingCBM," & _
                " ISNULL(QRPOItemHdr.PKG_Me_Unit_Digitals,'') As PKG_Me_Unit_Digitals, "
            ' ---------------------------------------------------------------------

            ' -------------- 5.4 Barcode ------------------------------------
            strQry &= " Barcode_InspectionLevelDescr = (CASE WHEN ISNULL(gdBarcode_InspectionLevel.InspAbbrv,'') <> '' Then ISNULL(gdBarcode_InspectionLevel.InspAbbrv,'') Else ISNULL(gdBarcode_InspectionLevel.InspDescr,'') END), " & _
                " ISNULL(gdBarcode_InspectionResult.MainDescr,'') As Barcode_InspectionResultDescr, " & _
                " ISNULL(QRPOItemHdr.Barcode_Remark,'') As Barcode_Remark, "

            '' Pallet Barcode
            strQry &= " Barcode_Pallet_SampleSizeDescr = (CASE WHEN ISNULL(gdBarcode_PalletSampleSize.Abbrv,'') <> '' Then ISNULL(gdBarcode_PalletSampleSize.Abbrv,'') ELSE ISNULL(gdBarcode_PalletSampleSize.MainDescr,'') END), " & _
                " Barcode_Pallet_SampleSizeNumVal = ISNULL(gdBarcode_PalletSampleSize.NumVal1,0)," & _
                " ISNULL(gdBarcode_PalletInspectionResult.MainDescr,'') As Barcode_Pallet_InspectionResultDescr , " & _
                " CONVERT(VARCHAR(50),'') As Barcode_Pallet_Specification, " & _
                " ISNULL(QRPOItemHdr.Barcode_Pallet_Visual,'') As Barcode_Pallet_Visual, " & _
                " ISNULL(QRPOItemHdr.Barcode_Pallet_Scan,'') As Barcode_Pallet_Scan, "

            '' Master Barcode
            strQry &= " Barcode_Master_SampleSizeDescr = (CASE WHEN ISNULL(gdBarcode_MasterSampleSize.Abbrv,'')<> '' Then ISNULL(gdBarcode_MasterSampleSize.Abbrv,'') ELSE ISNULL(gdBarcode_MasterSampleSize.MainDescr,'') END),  " & _
                " Barcode_Master_SampleSizeNumVal = ISNULL(gdBarcode_MasterSampleSize.NumVal1,0)," & _
                " Barcode_Master_InspectionResultDescr = (CASE WHEN ISNULL(gdBarcode_MasterInspectionResult.Abbrv,'')<> '' Then ISNULL(gdBarcode_MasterInspectionResult.Abbrv,'') ELSE ISNULL(gdBarcode_MasterInspectionResult.MainDescr,'') END), " & _
                " CONVERT(VARCHAR(50),'') As Barcode_Master_Specification, " & _
                " ISNULL(QRPOItemHdr.Barcode_Master_Visual,'') As Barcode_Master_Visual, " & _
                " ISNULL(QRPOItemHdr.Barcode_Master_Scan,'') As Barcode_Master_Scan, "

            '' Inner Barcode
            strQry &= " Barcode_Inner_SampleSizeDescr = (CASE WHEN ISNULL(gdBarcode_InnerSampleSize.Abbrv,'')<> '' Then ISNULL(gdBarcode_InnerSampleSize.Abbrv,'') ELSE ISNULL(gdBarcode_InnerSampleSize.MainDescr,'') END), " & _
                " Barcode_Inner_SampleSizeNumVal = ISNULL(gdBarcode_InnerSampleSize.NumVal1,0)," & _
                " ISNULL(gdBarcode_InnerInspectionResult.MainDescr,'') As Barcode_Inner_InspectionResultDescr , " & _
                " CONVERT(VARCHAR(50),'') As Barcode_Inner_Specification, " & _
                " ISNULL(QRPOItemHdr.Barcode_Inner_Visual,'') As Barcode_Inner_Visual, " & _
                " ISNULL(QRPOItemHdr.Barcode_Inner_Scan,'') As Barcode_Inner_Scan, "

            '' Unit Barcode
            strQry &= " Barcode_Unit_SampleSizeDescr = (CASE WHEN ISNULL(gdBarcode_UnitSampleSize.Abbrv,'')<> '' Then ISNULL(gdBarcode_UnitSampleSize.Abbrv,'') ELSE ISNULL(gdBarcode_UnitSampleSize.MainDescr,'') END)," & _
                " Barcode_Unit_SampleSizeNumVal = ISNULL(gdBarcode_UnitSampleSize.NumVal1,0)," & _
                " ISNULL(gdBarcode_UnitInspectionResult.MainDescr,'') As Barcode_Unit_InspectionResultDescr , " & _
                " CONVERT(VARCHAR(50),'') As Barcode_Unit_Specification, " & _
                " ISNULL(QRPOItemHdr.Barcode_Unit_Visual,'') As Barcode_Unit_Visual, " & _
                " ISNULL(QRPOItemHdr.Barcode_Unit_Scan,'') As Barcode_Unit_Scan, "
            ' ---------------------------------------------------------------------

            ' --------------  5.5 On-Site Tests -----------------------------------
            strQry &= " QRPOItemHdr.OnSiteTest_IsApplicable, " & _
                " ISNULL(gdOnSiteTest_InspectionResult.MainDescr,'') As OnSiteTest_InspectionResultDescr , " & _
                " ISNULL(QRPOItemHdr.OnSiteTest_Remark,'') As OnSiteTest_Remark, "
            ' ---------------------------------------------------------------------

            ' --------------  5.6 Workman Ship ------------------------------------
            strQry &= " ISNULL(QRPOItemHdr.WorkmanShip_QRInspectionLevel,QRHdr.InspectionLevel) As WorkmanShip_QRInspectionLevel, " & _
                " ISNULL(QRPOItemHdr.WorkmanShip_QLMajor,QRHdr.QLMajor) As WorkmanShip_QLMajor, " & _
                " ISNULL(QRPOItemHdr.WorkmanShip_QLMinor,QRHdr.QLMinor) As WorkmanShip_QLMinor, " & _
                " ISNULL(QRPOItemHdr.WorkmanShip_SampleSizeID,'') As WorkmanShip_SampleSizeID, " & _
                " ISNULL(SampleSize.MainDescr,'') + (CASE WHEN SampleSize.numVal1 > 0 Then ' (' + lTrim(Str(SampleSize.numVal1,10)) + ')' Else '' End) As WorkmanShip_SampleSizeDescr, " & _
                " ISNULL(gdResult_WorkmanShip.MainDescr,'') As WorkmanShip_InspectionResultDescr, " & _
                " QRPOItemHdr.CriticalDefectsAllowed, QRPOItemHdr.MajorDefectsAllowed, QRPOItemHdr.MinorDefectsAllowed, " & _
                " QRPOItemHdr.CriticalDefect, QRPOItemHdr.MajorDefect, QRPOItemHdr.MinorDefect, " & _
                " QRPOItemHdr.CriticalDefectPieces, QRPOItemHdr.MajorDefectPieces, QRPOItemHdr.MinorDefectPieces, " & _
                " ISNULL(QRPOItemHdr.WorkmanShip_Remark,'') As WorkmanShip_Remark, "
            ' ---------------------------------------------------------------------

            ' --------------  5.8 Item Measurement --------------------------------
            strQry &= " ISNULL(gdItemMeasure_InspectionResult.MainDescr,'') As ItemMeasure_InspectionResultDescr , " & _
                " ISNULL(QRPOItemHdr.ItemMeasurement_Remark,'') As ItemMeasurement_Remark, "
            ' ---------------------------------------------------------------------

            ' --------------  5.12 Product Specification --------------------------
            strQry &= " ISNULL(gdProdSpec_InspectionResult.MainDescr,'') As ProdSpec_InspectionResultDescr , " & _
                " ISNULL(QRPOItemHdr.ProductSpecification_Remark,'') As ProductSpecification_Remark, "
            ' ---------------------------------------------------------------------

            ' --------------  5.13 Fabric Inspection ------------------------------
            strQry &= " ISNULL(gdFabric_InspectionResult.MainDescr,'') As FabricInspection_InspectionResultDescr , " & _
                " ISNULL(QRPOItemHdr.FabricInspection_Remark,'') As FabricInspection_Remark, QRPOItemHdr.FabricInspectionDt, "
            ' ---------------------------------------------------------------------

            ' --------------  5.14 Digital Images ---------------------------------
            strQry &= " ISNULL(DtlImage.ImageName,'') As DefaultImageName, ISNULL(QRPOItemHdr.DefaultImageRowID,'') As DefaultImageRowID, "
            ' ---------------------------------------------------------------------

            ' -- Finalize Query ---------------------------------------------------
            strQry &= " ISNULL(QRPOItemHdr.Overall_InspectionResultID,'') As Overall_InspectionResultID, ISNULL(gdResult_Overall.MainDescr,'') As Overall_InspectionResultDescr, " & _
                " QRPOItemHdr.pRowID As pRowID, 0 As recDirty " & _
                " FROM QRPOItemHdr " & _
                " INNER JOIN QRFeedbackhdr QRHdr on QRHdr.pRowID = QRPOItemHdr.QRHdrID  " & _
                " LEFT JOIN vwMaterialMst QRItemMM On QRItemMM.pRowID = QRPOItemHdr.BaseMaterialID " & _
                " LEFT JOIN QRPOItemDtl_Image DtlImage on DtlImage.pRowID = QRPOItemHdr.DefaultImageRowID " & _
                " LEFT JOIN ItemMst On ItemMst.pRowID = QRPOItemHdr.ItemID " & _
                " LEFT JOIN vwMaterialMst mst ON mst.pRowID = ItemMst.BaseMatID " & _
                " LEFT JOIN GenMst SampleSize On SampleSize.pGenRowID = QRPOItemHdr.SampleCodeID " & _
                " LEFT JOIN GenMst gdResult_Overall On gdResult_Overall.GenID = '530' AND gdResult_Overall.pGenRowID = QRPOItemHdr.Overall_InspectionResultID " & _
                " " & _
                " /* --------------  5.2 Packaging Appearance and Labelling -------------- */ " & _
                "       /* 12 JOINS */ " & _
                " LEFT JOIN InsplvlHdr gdPKG_App_InspectionLevel On gdPKG_App_InspectionLevel.pRowID = ISNULL(QRPOItemHdr.PKG_App_InspectionLevelID,'" & Trim(sDefaultInspLevel) & "') " & _
                " LEFT JOIN GenMst gdPKG_App_InspectionResult on gdPKG_App_InspectionResult.pGenRowID = ISNULL(QRPOItemHdr.PKG_App_InspectionResultID,'') " & _
                " LEFT JOIN GenMst gdPKG_App_Pallet_SampleSize on gdPKG_App_Pallet_SampleSize.pGenRowID = ISNULL(QRPOItemHdr.PKG_App_Pallet_SampleSizeID,'" & Trim(sDefaultSampleSize) & "') " & _
                " LEFT JOIN GenMst gdPKG_App_Pallet_InspectionResult on gdPKG_App_Pallet_InspectionResult.pGenRowID = ISNULL(QRPOItemHdr.PKG_App_Pallet_InspectionResultID,'') " & _
                " LEFT JOIN GenMst gdPKG_App_Master_SampleSize on gdPKG_App_Master_SampleSize.pGenRowID = ISNULL(QRPOItemHdr.PKG_App_Master_SampleSizeID,'" & Trim(sDefaultSampleSize) & "') " & _
                " LEFT JOIN GenMst gdPKG_App_Master_InspectionResult on gdPKG_App_Master_InspectionResult.pGenRowID = ISNULL(QRPOItemHdr.PKG_App_Master_InspectionResultID,'') " & _
                " LEFT JOIN GenMst gdPKG_App_Inner_SampleSize on gdPKG_App_Inner_SampleSize.pGenRowID = ISNULL(QRPOItemHdr.PKG_App_Inner_SampleSizeID,'" & Trim(sDefaultSampleSize) & "') " & _
                " LEFT JOIN GenMst gdPKG_App_Inner_InspectionResult on gdPKG_App_Inner_InspectionResult.pGenRowId = ISNULL(QRPOItemHdr.PKG_App_Inner_InspectionResultID,'') " & _
                " LEFT JOIN GenMst gdPKG_App_Unit_SampleSize on gdPKG_App_Unit_SampleSize.pGenRowID = ISNULL(QRPOItemHdr.PKG_App_Unit_SampleSizeID,'" & Trim(sDefaultSampleSize) & "') " & _
                " LEFT JOIN GenMst gdPKG_App_Unit_InspectionResult  on  gdPKG_App_Unit_InspectionResult.pGenRowId = ISNULL(QRPOItemHdr.PKG_App_Unit_InspectionResultID,'')" & _
                " LEFT JOIN GenMst gdPKG_App_ShippingMark_SampleSize on gdPKG_App_ShippingMark_SampleSize.pGenRowId = ISNULL(QRPOItemHdr.PKG_App_ShippingMark_SampleSizeID,'" & Trim(sDefaultSampleSize) & "') " & _
                " LEFT JOIN GenMst gdPKG_App_ShippingMark_InspectionResult on gdPKG_App_ShippingMark_InspectionResult.pGenRowID = ISNULL(QRPOItemHdr.PKG_App_ShippingMark_InspectionResultID,'') " & _
                " " & _
                " /* --------------  5.3 Packaging Measurement, Weight And Quantity ------ */ " & _
                "       /* 10 JOINS */ " & _
                " LEFT JOIN InsplvlHdr gdPKG_Me_InspectionLevel On gdPKG_Me_InspectionLevel.pRowID = ISNULL(QRPOItemHdr.PKG_Me_InspectionLevelID,'" & Trim(sDefaultInspLevel) & "') " & _
                " LEFT JOIN GenMst gdPKG_Me_InspectionResult on  gdPKG_Me_InspectionResult.pGenRowID = ISNULL(QRPOItemHdr.PKG_Me_InspectionResultID,'') " & _
                " LEFT JOIN GenMst gdPKG_Me_Pallet_SampleSize on gdPKG_Me_Pallet_SampleSize.pGenRowID = ISNULL(QRPOItemHdr.PKG_Me_Pallet_SampleSizeID,'" & Trim(sDefaultSampleSize) & "') " & _
                " LEFT JOIN GenMst gdPKG_Me_Pallet_InspectionResult on gdPKG_Me_Pallet_InspectionResult.pGenRowID= ISNULL(QRPOItemHdr.PKG_Me_Pallet_InspectionResultID,'') " & _
                " LEFT JOIN GenMst gdPKG_Me_Master_SampleSize on gdPKG_Me_Master_SampleSize.pGenRowID = ISNULL(QRPOItemHdr.PKG_Me_Master_SampleSizeID,'" & Trim(sDefaultSampleSize) & "') " & _
                " LEFT JOIN GenMst gdPKG_Me_Master_InspectionResult on gdPKG_Me_Master_InspectionResult.pGenRowID = ISNULL(QRPOItemHdr.PKG_Me_Master_InspectionResultID,'') " & _
                " LEFT JOIN GenMst gdPKG_Me_Inner_SampleSize on gdPKG_Me_Inner_SampleSize.pGenRowID = ISNULL(QRPOItemHdr.PKG_Me_Inner_SampleSizeID,'" & Trim(sDefaultSampleSize) & "') " & _
                " LEFT JOIN GenMst gdPKG_Me_Inner_InspectionResult on gdPKG_Me_Inner_InspectionResult.pGenRowID = ISNULL(QRPOItemHdr.PKG_Me_Inner_InspectionResultID,'') " & _
                " LEFT JOIN GenMst gdPKG_Me_Unit_SampleSize on gdPKG_Me_Unit_SampleSize.pGenRowID = ISNULL(QRPOItemHdr.PKG_Me_Unit_SampleSizeID,'" & Trim(sDefaultSampleSize) & "') " & _
                " LEFT JOIN GenMst gdPKG_Me_Unit_InspectionResult on gdPKG_Me_Unit_InspectionResult.pGenRowID = ISNULL(QRPOItemHdr.PKG_Me_Unit_InspectionResultID,'') " & _
                " " & _
                " /* -------------- 5.4 Barcode ------------------------------------ */ " & _
                " LEFT JOIN InsplvlHdr gdBarcode_InspectionLevel On gdBarcode_InspectionLevel.pRowID = ISNULL(QRPOItemHdr.Barcode_InspectionLevelID,'" & Trim(sDefaultInspLevel) & "') " & _
                " LEFT JOIN GenMst gdBarcode_InspectionResult On gdBarcode_InspectionResult.pGenRowID = ISNULL(QRPOItemHdr.Barcode_InspectionResultID,'') " & _
                "       /* 8 MORE JOINS */ " & _
                " " & _
                " LEFT JOIN GenMst gdBarcode_PalletSampleSize on gdBarcode_PalletSampleSize.pGenRowID = ISNULL(QRPOItemHdr.Barcode_Pallet_SampleSizeID,'" & Trim(sDefaultSampleSize) & "') " & _
                " LEFT JOIN GenMst gdBarcode_PalletInspectionResult on  gdBarcode_PalletInspectionResult.pGenRowID = ISNULL(QRPOItemHdr.Barcode_Pallet_InspectionResultID,'') " & _
                " LEFT JOIN GenMst gdBarcode_MasterSampleSize on  gdBarcode_MasterSampleSize.pGenRowID = ISNULL(QRPOItemHdr.Barcode_Master_SampleSizeID,'" & Trim(sDefaultSampleSize) & "') " & _
                " LEFT JOIN GenMst gdBarcode_MasterInspectionResult on  gdBarcode_MasterInspectionResult.pGenRowID = ISNULL(QRPOItemHdr.Barcode_Master_InspectionResultID,'') " & _
                " LEFT JOIN GenMst gdBarcode_InnerSampleSize on  gdBarcode_InnerSampleSize.pGenRowID = ISNULL(QRPOItemHdr.Barcode_Inner_SampleSizeID,'" & Trim(sDefaultSampleSize) & "') " & _
                " LEFT JOIN GenMst gdBarcode_InnerInspectionResult on  gdBarcode_InnerInspectionResult.pGenRowID = ISNULL(QRPOItemHdr.Barcode_Inner_InspectionResultID,'') " & _
                " LEFT JOIN GenMst gdBarcode_UnitSampleSize on  gdBarcode_UnitSampleSize.pGenRowID = ISNULL(QRPOItemHdr.Barcode_Unit_SampleSizeID,'" & Trim(sDefaultSampleSize) & "') " & _
                " LEFT JOIN GenMst gdBarcode_UnitInspectionResult on  gdBarcode_UnitInspectionResult.pGenRowID = ISNULL(QRPOItemHdr.Barcode_Unit_InspectionResultID,'') " & _
                " /* --------------  5.5 On-Site --------------------------------------- */ " & _
                " LEFT Join GenMst gdOnSiteTest_InspectionResult On gdOnSiteTest_InspectionResult.pGenRowID = ISNULL(QRPOItemHdr.OnSiteTest_InspectionResultID,'') " & _
                " /* --------------  5.6 Workman Ship ---------------------------------- */ " & _
                " LEFT JOIN GenMst gdResult_WorkmanShip On gdResult_WorkmanShip.pGenRowID = ISNULL(QRPOItemHdr.WorkmanShip_InspectionResultID,'') " & _
                 " /* --------------  5.8 Item Measurment ------------------------------ */ " & _
                " LEFT JOIN GenMst gdItemMeasure_InspectionResult on gdItemMeasure_InspectionResult.pGenRowID = ISNULL(QRPOItemHdr.ItemMeasurement_InspectionResultID,'') " & _
                " /* --------------  5.10 Product Specification ----------------------- */ " & _
                " LEFT JOIN GenMst gdProdSpec_InspectionResult on gdProdSpec_InspectionResult.pGenRowID = ISNULL(QRPOItemHdr.ProductSpecification_InspectionResultID,'') " & _
                " /* --------------  5.13 Fabric Inspection --------------------------- */ " & _
                " LEFT JOIN GenMst gdFabric_InspectionResult on gdFabric_InspectionResult.pGenRowID = ISNULL(QRPOItemHdr.FabricInspection_InspectionResultID,'') " & _
                " " & _
                " /* ------------------------------------------------------------------ */ " & _
                " WHERE QRPOItemHdr.pRowID = '" & Trim(strQRPOItemHdrID) & "' "
            '
            ' ---------------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            If IsNothing(DataSet) OrElse DataSet.Tables.Count < 1 OrElse DataSet.Tables(0).Rows.Count < 1 Then Return False
            dtQRItemHdr = DataSet.Tables(0)
            ' ======================================================================================  
            Return True
        End Function

        Private Function LoadQRItemPODetails() As Boolean
            ' ======== Load Item Details ===================================================================
            ' -------- Build Query ---------------------------------------------
            strQry = " SELECT ISNULL(QRItem.pRowID,'') as QRPOItemID, ISNULL(POItemDtl.ItemID,'') As ItemID, ISNULL(POItemHdr.CustomerItemRef,'') As CustomerItemRef, " & _
                " ISNULL(POItemHdr.CustomerItemDescr,'') As CustomerItemDescr, " & _
                " ISNULL(POItemHdr.IDescr,'') As ProductSize, QRHdr.ActivityID, ISNULL(DtlItm.ItemNo,'') As ItemNo, ISNULL(genClr.MainDescr,'') As ColorDescrDtl,  " & _
                " ISNULL(gdBrand.MainDescr,'') As BrandDescr, DtlItm.ProdID, ISNULL(gdProduct.MainDescr,'') As Product, " & _
                " IsNULL(gdProduct.chrVal3,'') As ProdSubCatgID, IsNULL(gdSCatg.chrVal1,'') As ProdCatgID, " & _
                " POItemHdr.POID, ISNULL(POHdr.IIPONo,'') As PONo, POHdr.POType, " & _
                " ISNULL(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END)  As BuyerPONo, " & _
                " POItemHdr.pRowID As POHdrRowID, POItemHdr.Status as ItemStatus,  ISNULL(POItemHdr.LDP,0) As RetailPrice, Convert(int,POHdr.Status) As POStatus, " & _
                " POItemDtl.pRowID As POItemDtlID, POItemDtl.POItemHdrID, ISNULL(POTnA.pRowID,'') As POTnARowID, POTnA.EstimatedDt, " & _
                " " & _
                " /* --------------  If Size or Port wise Quantities ----------------- */ " & _
                " ISNULL(POItemHdr.SizeGroupID,'') as POSizeGroupID, ISNULL(POItemHdr.SizeGroupID, ISNULL(DtlItm.SizeGroupID,'')) As ItemSizeGroupID,  ISNULL(gdProduct.numVal3,0) As IsSize, " & _
                "     (Select Count(*) From POItemHdrShipToDtl Where POItemHdrShipToDtl.POItemHdrID =  POItemHdr.pRowID) As ShipToCount, "

            ' --------------  PO Quantity Details -------------------------------- 
            strQry &= " " & IIf(intInspectionMode < 4, "ISNULL(POItemDtl.OrderQty, 0)", " ISNULL(POTnA.ReqdQty, 0) ") & " As OrderQty, " & _
                "     ISNULL(POItemHdr.IPQty,0) As InnerQty, [dbo].[fnCalcPack] (POItemDtl.OrderQty, POItemHdr.IPQty) As InnerOrderQty, " & _
                "     ISNULL(POItemHdr.OPQty,0) As MasterQty, [dbo].[fnCalcPack] (POItemDtl.OrderQty, POItemHdr.OPQty) As MasterOrderQty, " & _
                "     ISNULL(POItemHdr.PalletQty,0) As PalletQty, [dbo].[fnCalcPack] (POItemDtl.OrderQty, POItemHdr.PalletQty) As PalletOrderQty, " & _
                " " & _
                " POItemHdr.IDescr, POItemHdr.IDimn, POItemHdr.BarCodeCaption, POItemHdr.UPCNo, POItemHdr.CBM, POItemHdr.Weight, " & _
                " POItemHdr.IPDescr, POItemHdr.IPDimn,POItemHdr.InnerBarCode, POItemHdr.InnerBarCodeValue, POItemHdr.IPCBM, POItemHdr.IPWt, POItemHdr.IPQty, " & _
                " ISNULL(POItemHdr.MPType,'') as MPType, POItemHdr.OPDescr, POItemHdr.MstPackBarCode, POItemHdr.MstPackBarCodeValue, POItemHdr.OPCBM, POItemHdr.OPWt, POItemHdr.OPQty, " & _
                " POItemHdr.PalletDescr, POItemHdr.PalletDimn, POItemHdr.PalletBarCode, POItemHdr.PalletBarCodeValue, POItemHdr.PalletCBM, POItemHdr.PalletWt, POItemHdr.PalletQty, " & _
                " POItemHdr.WeightUnit, ISNULL(POItemHdr.ExtendedDt, ISNULL(POItemHdr.ShipTargetDt, POItemHdr.ConfirmDelDt)) As LatestDelDt, ISNULL(gdShipVia.MainDescr, '') As ShipVia, "

            ' --------------  Inspection Quantity Details ------------------------
            strQry &= " ISNULL(QRItem.AvailableQty,0) As AvailableQty, ISNULL(QRItem.AcceptedQty,0) As AcceptedQty, " & _
                "   ISNULL(QRItem.PackedQty,0) As PackedQty, ISNULL(QRItem.UnpackedQty,0) As UnpackedQty, " & _
                "   ISNULL(QRItem.UnfinishedQty,0) As UnfinishedQty, QRItem.FurtherInspectionReqd, " & _
                "   " & _
                "   EarlierInspected = ISNULL((SELECT Sum(Case " & _
                "                 When Convert(int, OthQRHdr.Status) in (0, 10, 30) Then " & IIf(intInspectionMode < 4, "ISNULL(OthQRPO.OrderQty, 0)", "ISNULL(OthPOTnA.ReqdQty, 0)") & " " & _
                "                 When Convert(int, OthQRHdr.Status) in (40, 45, 50) Then OthQRItemDtl.AcceptedQty " & _
                "                 Else OthQRItemDtl.AvailableQty " & _
                "           End) " & _
                " 	    FROM QRPOItemDtl OthQRItemDtl " & _
                " 	    INNER JOIN QRPOItemHdr OthQRItemHdr on OthQRItemHdr.pRowID = OthQRItemDtl.QRPOItemHdrID " & _
                " 	    INNER JOIN QRFeedbackHdr OthQRHdr on OthQRHdr.pRowID = OthQRItemHdr.QRHdrID AND OthQRHdr.ActivityID = QRHdr.ActivityID " & _
                "         	    AND Convert(int, OthQRHdr.Status) in (0, 10, 30, 40, 45, 50) " & _
                "       INNER JOIN POItemDtl OthQRPO on OthQRPO.pRowID = OthQRItemDtl.POItemDtlRowID " & _
                " 	    LEFT JOIN POTnA OthPOTnA ON OthPOTnA.POItemDtlRowID = OthQRItemDtl.POItemDtlRowID " & _
                " 	            AND OthPOTnA.ActivityID = OthQRHdr.ActivityID " & _
                " 	            " & IIf(intInspectionMode > 3, " AND OthPOTnA.MaterialID = OthQRItemHdr.BaseMaterialID ", "") & " " & _
                " 	    WHERE OthQRItemDtl.POItemDtlRowID = QRItem.POItemDtlRowID " & _
                " 	        AND OthQRItemDtl.QRHdrID <> QRItem.QRHdrID" & _
                " 	        " & IIf(intInspectionMode > 3, " AND OthPOTnA.MaterialID = POTnA.MaterialID ", "") & " " & _
                " 	        ),0), " & _
                "   ISNULL(QRItem.PalletPackedQty,0) As PalletPackedQty, ISNULL(QRItem.MasterPackedQty,0) As MasterPackedQty, " & _
                "   ISNULL(QRItem.InnerPackedQty,0) As InnerPackedQty, "

            ' --------------  Finalize Query ----------------------------------
            strQry &= " ISNULL(QRItem.SampleRqstHdrlRowID,'') As SampleRqstHdrlRowID, 0 As recDirty " & _
                " FROM QRPOItemDtl QRItem " & _
                " INNER JOIN QRPOItemHdr QRItemHdr on QRItemHdr.pRowID = QRItem.QRPOItemHdrID " & _
                " INNER JOIN QRFeedbackHdr QRHdr on QRHdr.pRowID = QRItemHdr.QRHdrID " & _
                " INNER JOIN POItemDtl on POItemDtl.pRowID = QRItem.POItemDtlRowID " & _
                " INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.PoItemHdrID " & _
                " INNER JOIN POHdr on POHdr.pRowID = POItemHdr.POID " & _
                " INNER JOIN ItemMst DtlItm On DtlItm.pRowID = POItemDtl.ItemID " & _
                " LEFT JOIN POTnA on POTnA.POItemDtlRowID = POItemDtl.pRowID AND POTnA.ActivityID = QRHdr.ActivityID " & _
                "                               " & IIf(intInspectionMode > 3, " AND ISNULL(QRItemHdr.BaseMaterialID, '') = ISNULL(POTnA.MaterialID,'')", "") & "          " & _
                " LEFT JOIN GenMst gdBrand On gdBrand.pGenRowID = DtlItm.BrandID " & _
                " LEFT JOIN gdProduct gdProduct On gdProduct.pGenRowID = DtlItm.ProdID " & _
                " LEFT JOIN GenMst gdSCatg on gdSCatg.pGenRowID = gdProduct.chrVal3 " & _
                " LEFT JOIN GenMst genClr On genClr.pGenRowID = POItemDtl.ColorID And genClr.GenID = '010' " & _
                " LEFT JOIN GenMst gdShipVia On gdShipVia.pGenRowID = POItemHdr.ShipModeID " & _
                " WHERE QRItem.QRPOItemHdrID = '" & Trim(strQRPOItemHdrID) & "' " & _
                " ORDER BY QRItem.QRPOItemHdrID, QRItem.pRowID "
            ' ------------------------------------------------------------------

            DataSet = CommonFxn.GetData(strQry)
            If IsNothing(DataSet) OrElse DataSet.Tables.Count < 1 OrElse DataSet.Tables(0).Rows.Count < 1 Then Return False
            dtQRItemDtl = DataSet.Tables(0)
            ' ======================================================================================  
            Return True
        End Function

        Private Function LoadQRItemHeaderFromPOItemDetails() As Boolean
            Dim iLoop As Integer
            Dim strValue, arrValue() As String
            Dim dL, dB, dH, dWt, dCBM, dQty As Double

            dtQRItemHdr.Rows(0).Item("EstimatedDt") = FrontObject.ComputeDataTableDate(dtQRItemDtl, "MIN(EstimatedDt)", "EstimatedDt is not null", 0)

            dtQRItemHdr.Rows(0).Item("POHdrCount") = dtQRItemDtl.DefaultView.ToTable(True, "POID").Rows.Count
            dtQRItemHdr.Rows(0).Item("ItemCount") = dtQRItemDtl.DefaultView.ToTable(True, "ItemID").Rows.Count
            dtQRItemHdr.Rows(0).Item("POItemHdrCount") = dtQRItemDtl.DefaultView.ToTable(True, "POItemHdrID").Rows.Count
            dtQRItemHdr.Rows(0).Item("ItemStatusCount") = dtQRItemDtl.DefaultView.ToTable(True, "ItemStatus").Rows.Count
            dtQRItemHdr.Rows(0).Item("ColorCount") = dtQRItemDtl.DefaultView.ToTable(True, "ColorDescrDtl").Rows.Count

            For iLoop = 0 To dtQRItemDtl.Rows.Count - 1

                ' -- Item Header ------------------------------------------------------
                If Trim(dtQRItemDtl.Rows(iLoop).Item("ItemID")) <> "" AndAlso Trim(dtQRItemHdr.Rows(0).Item("ItemID")) = "" Then
                    dtQRItemHdr.Rows(0).Item("POItemHdrID") = Trim(dtQRItemDtl.Rows(iLoop).Item("POItemHdrID"))
                    dtQRItemHdr.Rows(0).Item("ItemStatus") = Val(dtQRItemDtl.Rows(iLoop).Item("ItemStatus"))
                    dtQRItemHdr.Rows(0).Item("ItemID") = Trim(dtQRItemDtl.Rows(iLoop).Item("ItemID"))
                    dtQRItemHdr.Rows(0).Item("CustomerItemRef") = Trim(dtQRItemDtl.Rows(iLoop).Item("CustomerItemRef"))
                    dtQRItemHdr.Rows(0).Item("CustomerItemDescr") = Trim(dtQRItemDtl.Rows(iLoop).Item("CustomerItemDescr"))
                    dtQRItemHdr.Rows(0).Item("ProductSize") = Trim(dtQRItemDtl.Rows(iLoop).Item("ProductSize"))
                    dtQRItemHdr.Rows(0).Item("ItemNo") = Trim(dtQRItemDtl.Rows(iLoop).Item("ItemNo"))
                    dtQRItemHdr.Rows(0).Item("ProdID") = Trim(dtQRItemDtl.Rows(iLoop).Item("ProdID"))
                    dtQRItemHdr.Rows(0).Item("Product") = Trim(dtQRItemDtl.Rows(iLoop).Item("Product"))
                    dtQRItemHdr.Rows(0).Item("ProdSubCatgID") = Trim(dtQRItemDtl.Rows(iLoop).Item("ProdSubCatgID"))
                    dtQRItemHdr.Rows(0).Item("ProdCatgID") = Trim(dtQRItemDtl.Rows(iLoop).Item("ProdCatgID"))
                    dtQRItemHdr.Rows(0).Item("BrandDescr") = Trim(dtQRItemDtl.Rows(iLoop).Item("BrandDescr"))
                End If
                ' ---------------------------------------------------------------------

                ' -- Color ------------------------------------------------------------
                If Trim(dtQRItemDtl.Rows(iLoop).Item("ColorDescrDtl")) <> "" AndAlso Trim(dtQRItemHdr.Rows(0).Item("ColorDescrDtl")) = "" Then
                    dtQRItemHdr.Rows(0).Item("ColorDescrDtl") = Trim(dtQRItemDtl.Rows(iLoop).Item("ColorDescrDtl"))
                End If
                ' ---------------------------------------------------------------------

                ' -- PO Header --------------------------------------------------------
                If Trim(dtQRItemDtl.Rows(iLoop).Item("POID")) <> "" AndAlso Trim(dtQRItemHdr.Rows(0).Item("POID")) = "" Then
                    dtQRItemHdr.Rows(0).Item("POID") = Trim(dtQRItemDtl.Rows(iLoop).Item("POID"))
                    dtQRItemHdr.Rows(0).Item("PONo") = Trim(dtQRItemDtl.Rows(iLoop).Item("PONo"))
                    dtQRItemHdr.Rows(0).Item("BuyerPONo") = Trim(dtQRItemDtl.Rows(iLoop).Item("BuyerPONo"))
                    dtQRItemHdr.Rows(0).Item("POStatus") = Val(dtQRItemDtl.Rows(iLoop).Item("POStatus"))
                End If
                ' ---------------------------------------------------------------------

                ' == Measurements And Barcodes =========================================================
                ' -- Pallet Specifications & Findings (Default) -----------------------
                dL = dB = dH = dWt = dCBM = dQty = 0
                arrValue = Trim(dtQRItemDtl.Rows(iLoop).Item("PalletDimn")).Split("x")
                If arrValue.Length < 4 Then ReDim Preserve arrValue(3)
                dL = Val(arrValue(1)) : dB = Val(arrValue(2)) : dH = Val(arrValue(3))
                dWt = Val(dtQRItemDtl.Rows(iLoop).Item("PalletWt"))
                dCBM = Val(dtQRItemDtl.Rows(iLoop).Item("PalletCBM"))
                dQty = Val(dtQRItemDtl.Rows(iLoop).Item("PalletQty"))
                strValue = Trim(dtQRItemDtl.Rows(iLoop).Item("PalletBarCodeValue"))

                If (dL + dB + dH) > 0 AndAlso Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Pallet_SpecificationL")) = 0 _
                        AndAlso Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Pallet_SpecificationB")) = 0 _
                        AndAlso Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Pallet_SpecificationH")) = 0 Then
                    dtQRItemHdr.Rows(0).Item("PKG_Me_Pallet_SpecificationL") = dL
                    dtQRItemHdr.Rows(0).Item("PKG_Me_Pallet_SpecificationB") = dB
                    dtQRItemHdr.Rows(0).Item("PKG_Me_Pallet_SpecificationH") = dH
                End If

                If dWt > 0 AndAlso Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Pallet_SpecificationWt")) = 0 Then
                    dtQRItemHdr.Rows(0).Item("PKG_Me_Pallet_SpecificationWt") = dWt
                End If

                If dCBM > 0 AndAlso Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Pallet_SpecificationCBM")) = 0 Then
                    dtQRItemHdr.Rows(0).Item("PKG_Me_Pallet_SpecificationCBM") = dCBM
                End If

                If dQty > 0 AndAlso Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Pallet_SpecificationQty")) = 0 Then
                    dtQRItemHdr.Rows(0).Item("PKG_Me_Pallet_SpecificationQty") = dQty
                End If
                If Trim(strValue) <> "" AndAlso Trim(dtQRItemHdr.Rows(0).Item("Barcode_Pallet_Specification")) = "" Then
                    dtQRItemHdr.Rows(0).Item("Barcode_Pallet_Specification") = strValue
                End If

                If (dL + dB + dH) > 0 AndAlso Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Pallet_FindingL")) = 0 _
                        AndAlso Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Pallet_FindingB")) = 0 _
                        AndAlso Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Pallet_FindingH")) = 0 Then
                    dtQRItemHdr.Rows(0).Item("PKG_Me_Pallet_FindingL") = dL
                    dtQRItemHdr.Rows(0).Item("PKG_Me_Pallet_FindingB") = dB
                    dtQRItemHdr.Rows(0).Item("PKG_Me_Pallet_FindingH") = dH
                End If

                If dWt > 0 AndAlso Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Pallet_FindingWt")) = 0 Then
                    dtQRItemHdr.Rows(0).Item("PKG_Me_Pallet_FindingWt") = dWt
                End If

                If dCBM > 0 AndAlso Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Pallet_FindingCBM")) = 0 Then
                    dtQRItemHdr.Rows(0).Item("PKG_Me_Pallet_FindingCBM") = dCBM
                End If

                If dQty > 0 AndAlso Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Pallet_FindingQty")) = 0 Then
                    dtQRItemHdr.Rows(0).Item("PKG_Me_Pallet_FindingQty") = dQty
                End If

                If Trim(strValue) <> "" AndAlso Trim(dtQRItemHdr.Rows(0).Item("Barcode_Pallet_Visual")) = "" Then
                    dtQRItemHdr.Rows(0).Item("Barcode_Pallet_Visual") = strValue
                End If

                If Trim(strValue) <> "" AndAlso Trim(dtQRItemHdr.Rows(0).Item("Barcode_Pallet_Scan")) = "" Then
                    dtQRItemHdr.Rows(0).Item("Barcode_Pallet_Scan") = strValue
                End If
                ' ---------------------------------------------------------------------

                ' -- Master Specifications & Findings (Default) -----------------------
                dL = dB = dH = dWt = dCBM = dQty = 0
                arrValue = Trim(dtQRItemDtl.Rows(iLoop).Item("OPDescr")).Split("x")
                If arrValue.Length < 4 Then ReDim Preserve arrValue(3)
                dL = Val(arrValue(1)) : dB = Val(arrValue(2)) : dH = Val(arrValue(3))
                dWt = Val(dtQRItemDtl.Rows(iLoop).Item("OPWt"))
                dCBM = Val(dtQRItemDtl.Rows(iLoop).Item("OPCBM"))
                dQty = Val(dtQRItemDtl.Rows(iLoop).Item("OPQty"))
                strValue = Trim(dtQRItemDtl.Rows(iLoop).Item("MstPackBarCodeValue"))

                If (dL + dB + dH) > 0 AndAlso Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Master_SpecificationL")) = 0 _
                        AndAlso Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Master_SpecificationB")) = 0 _
                        AndAlso Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Master_SpecificationH")) = 0 Then
                    dtQRItemHdr.Rows(0).Item("PKG_Me_Master_SpecificationL") = dL
                    dtQRItemHdr.Rows(0).Item("PKG_Me_Master_SpecificationB") = dB
                    dtQRItemHdr.Rows(0).Item("PKG_Me_Master_SpecificationH") = dH
                End If

                If dWt > 0 AndAlso Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Master_SpecificationWt")) = 0 Then
                    dtQRItemHdr.Rows(0).Item("PKG_Me_Master_SpecificationWt") = dWt
                End If

                If dCBM > 0 AndAlso Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Master_SpecificationCBM")) = 0 Then
                    dtQRItemHdr.Rows(0).Item("PKG_Me_Master_SpecificationCBM") = dCBM
                End If

                If dQty > 0 AndAlso Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Master_SpecificationQty")) = 0 Then
                    dtQRItemHdr.Rows(0).Item("PKG_Me_Master_SpecificationQty") = dQty
                End If

                If Trim(strValue) <> "" AndAlso Trim(dtQRItemHdr.Rows(0).Item("Barcode_Master_Specification")) = "" Then
                    dtQRItemHdr.Rows(0).Item("Barcode_Master_Specification") = strValue
                End If

                If (dL + dB + dH) > 0 AndAlso Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Master_FindingL")) = 0 _
                        AndAlso Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Master_FindingB")) = 0 _
                        AndAlso Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Master_FindingH")) = 0 Then
                    dtQRItemHdr.Rows(0).Item("PKG_Me_Master_FindingL") = dL
                    dtQRItemHdr.Rows(0).Item("PKG_Me_Master_FindingB") = dB
                    dtQRItemHdr.Rows(0).Item("PKG_Me_Master_FindingH") = dH
                End If

                If dWt > 0 AndAlso Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Master_FindingWt")) = 0 Then
                    dtQRItemHdr.Rows(0).Item("PKG_Me_Master_FindingWt") = dWt
                End If

                If dCBM > 0 AndAlso Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Master_FindingCBM")) = 0 Then
                    dtQRItemHdr.Rows(0).Item("PKG_Me_Master_FindingCBM") = dCBM
                End If

                If dQty > 0 AndAlso Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Master_FindingQty")) = 0 Then
                    dtQRItemHdr.Rows(0).Item("PKG_Me_Master_FindingQty") = dQty
                End If

                If Trim(strValue) <> "" AndAlso Trim(dtQRItemHdr.Rows(0).Item("Barcode_Master_Visual")) = "" Then
                    dtQRItemHdr.Rows(0).Item("Barcode_Master_Visual") = strValue
                End If

                If Trim(strValue) <> "" AndAlso Trim(dtQRItemHdr.Rows(0).Item("Barcode_Master_Scan")) = "" Then
                    dtQRItemHdr.Rows(0).Item("Barcode_Master_Scan") = strValue
                End If
                ' ---------------------------------------------------------------------

                ' -- Inner Specifications & Findings (Default) ------------------------
                dL = dB = dH = dWt = dCBM = dQty = 0
                arrValue = Trim(dtQRItemDtl.Rows(iLoop).Item("IPDimn")).Split("x")
                If arrValue.Length < 4 Then ReDim Preserve arrValue(3)
                dL = Val(arrValue(1)) : dB = Val(arrValue(2)) : dH = Val(arrValue(3))
                dWt = Val(dtQRItemDtl.Rows(iLoop).Item("IPWt"))
                dCBM = Val(dtQRItemDtl.Rows(iLoop).Item("IPCBM"))
                dQty = Val(dtQRItemDtl.Rows(iLoop).Item("IPQty"))
                strValue = Trim(dtQRItemDtl.Rows(iLoop).Item("InnerBarCodeValue"))

                If (dL + dB + dH) > 0 AndAlso Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Inner_SpecificationL")) = 0 _
                        AndAlso Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Inner_SpecificationB")) = 0 _
                        AndAlso Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Inner_SpecificationH")) = 0 Then
                    dtQRItemHdr.Rows(0).Item("PKG_Me_Inner_SpecificationL") = dL
                    dtQRItemHdr.Rows(0).Item("PKG_Me_Inner_SpecificationB") = dB
                    dtQRItemHdr.Rows(0).Item("PKG_Me_Inner_SpecificationH") = dH
                End If

                If dWt > 0 AndAlso Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Inner_SpecificationWt")) = 0 Then
                    dtQRItemHdr.Rows(0).Item("PKG_Me_Inner_SpecificationWt") = dWt
                End If

                If dCBM > 0 AndAlso Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Inner_SpecificationCBM")) = 0 Then
                    dtQRItemHdr.Rows(0).Item("PKG_Me_Inner_SpecificationCBM") = dCBM
                End If

                If dQty > 0 AndAlso Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Inner_SpecificationQty")) = 0 Then
                    dtQRItemHdr.Rows(0).Item("PKG_Me_Inner_SpecificationQty") = dQty
                End If

                If Trim(strValue) <> "" AndAlso Trim(dtQRItemHdr.Rows(0).Item("Barcode_Inner_Specification")) = "" Then
                    dtQRItemHdr.Rows(0).Item("Barcode_Inner_Specification") = strValue
                End If

                If (dL + dB + dH) > 0 AndAlso Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Inner_FindingL")) = 0 _
                        AndAlso Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Inner_FindingB")) = 0 _
                        AndAlso Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Inner_FindingH")) = 0 Then
                    dtQRItemHdr.Rows(0).Item("PKG_Me_Inner_FindingL") = dL
                    dtQRItemHdr.Rows(0).Item("PKG_Me_Inner_FindingB") = dB
                    dtQRItemHdr.Rows(0).Item("PKG_Me_Inner_FindingH") = dH
                End If

                If dWt > 0 AndAlso Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Inner_FindingWt")) = 0 Then
                    dtQRItemHdr.Rows(0).Item("PKG_Me_Inner_FindingWt") = dWt
                End If

                If dCBM > 0 AndAlso Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Inner_FindingCBM")) = 0 Then
                    dtQRItemHdr.Rows(0).Item("PKG_Me_Inner_FindingCBM") = dCBM
                End If

                If dQty > 0 AndAlso Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Inner_FindingQty")) = 0 Then
                    dtQRItemHdr.Rows(0).Item("PKG_Me_Inner_FindingQty") = dQty
                End If

                If Trim(strValue) <> "" AndAlso Trim(dtQRItemHdr.Rows(0).Item("Barcode_Inner_Visual")) = "" Then
                    dtQRItemHdr.Rows(0).Item("Barcode_Inner_Visual") = strValue
                End If

                If Trim(strValue) <> "" AndAlso Trim(dtQRItemHdr.Rows(0).Item("Barcode_Inner_Scan")) = "" Then
                    dtQRItemHdr.Rows(0).Item("Barcode_Inner_Scan") = strValue
                End If
                ' ---------------------------------------------------------------------

                ' -- Unit Specifications & Findings (Default) -------------------------
                dL = dB = dH = dWt = dCBM = dQty = 0
                arrValue = Trim(dtQRItemDtl.Rows(iLoop).Item("IDimn")).Split("x")
                If arrValue.Length < 4 Then ReDim Preserve arrValue(3)
                dL = Val(arrValue(1)) : dB = Val(arrValue(2)) : dH = Val(arrValue(3))
                dWt = Val(dtQRItemDtl.Rows(iLoop).Item("Weight"))
                dCBM = Val(dtQRItemDtl.Rows(iLoop).Item("CBM"))
                dQty = 0
                strValue = Trim(dtQRItemDtl.Rows(iLoop).Item("UPCNo"))

                If (dL + dB + dH) > 0 AndAlso Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Unit_SpecificationL")) = 0 _
                        AndAlso Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Unit_SpecificationB")) = 0 _
                        AndAlso Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Unit_SpecificationH")) = 0 Then
                    dtQRItemHdr.Rows(0).Item("PKG_Me_Unit_SpecificationL") = dL
                    dtQRItemHdr.Rows(0).Item("PKG_Me_Unit_SpecificationB") = dB
                    dtQRItemHdr.Rows(0).Item("PKG_Me_Unit_SpecificationH") = dH
                End If

                If dWt > 0 AndAlso Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Unit_SpecificationWt")) = 0 Then
                    dtQRItemHdr.Rows(0).Item("PKG_Me_Unit_SpecificationWt") = dWt
                End If

                If dCBM > 0 AndAlso Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Unit_SpecificationCBM")) = 0 Then
                    dtQRItemHdr.Rows(0).Item("PKG_Me_Unit_SpecificationCBM") = dCBM
                End If

                If Trim(strValue) <> "" AndAlso Trim(dtQRItemHdr.Rows(0).Item("Barcode_Unit_Specification")) = "" Then
                    dtQRItemHdr.Rows(0).Item("Barcode_Unit_Specification") = strValue
                End If

                If (dL + dB + dH) > 0 AndAlso Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Unit_FindingL")) = 0 _
                        AndAlso Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Unit_FindingB")) = 0 _
                        AndAlso Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Unit_FindingH")) = 0 Then
                    dtQRItemHdr.Rows(0).Item("PKG_Me_Unit_FindingL") = dL
                    dtQRItemHdr.Rows(0).Item("PKG_Me_Unit_FindingB") = dB
                    dtQRItemHdr.Rows(0).Item("PKG_Me_Unit_FindingH") = dH
                End If

                If dWt > 0 AndAlso Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Unit_FindingWt")) = 0 Then
                    dtQRItemHdr.Rows(0).Item("PKG_Me_Unit_FindingWt") = dWt
                End If

                If dCBM > 0 AndAlso Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Unit_FindingCBM")) = 0 Then
                    dtQRItemHdr.Rows(0).Item("PKG_Me_Unit_FindingCBM") = dCBM
                End If

                If Trim(strValue) <> "" AndAlso Trim(dtQRItemHdr.Rows(0).Item("Barcode_Unit_Visual")) = "" Then
                    dtQRItemHdr.Rows(0).Item("Barcode_Unit_Visual") = strValue
                End If

                If Trim(strValue) <> "" AndAlso Trim(dtQRItemHdr.Rows(0).Item("Barcode_Unit_Scan")) = "" Then
                    dtQRItemHdr.Rows(0).Item("Barcode_Unit_Scan") = strValue
                End If
                ' ---------------------------------------------------------------------
                ' ======================================================================================
            Next

            Return True
        End Function

#End Region

#Region " Display QR Hdr "
        Public Sub DisplayQRHdr()
            Dim strValue As String

            Response.Write(" <table cellpadding='1' cellspacing='0' width='100%' border='0'>")
            ' ---- -Customer, Inspection date , & inspection level ----------------------
            Response.Write("<tr>")
            Response.Write(" <td width='2%' class='BorderLeft BorderRight BorderBottom' valign='middle' nowrap>&nbsp;")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~" & IIf(Val(dtHdr.Rows(0).Item("POType")) > 50, "31", "30")))

            Response.Write("</td>")
            Response.Write(" <td  width='28%'class='BorderRight BorderBottom'>&nbsp; ")

            If Val(dtHdr.Rows(0).Item("POType")) > 50 Then
                Response.Write(dtHdr.Rows(0).Item("CompanyName"))
            Else
                Response.Write(dtHdr.Rows(0).Item("Customer"))
            End If

            Response.Write("</td> ")
            Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom' valign='middle'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~32") & "&nbsp;</td>")
            Response.Write("<td width='38%' class='BorderRight BorderBottom'>&nbsp;")
            Response.Write(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InspectionDt")))
            Response.Write("</td>")
            Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom' valign='middle'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~33") & "&nbsp;</td>")
            Response.Write("<td width='28%' class='BorderRight BorderBottom' >&nbsp;")
            Response.Write(dtHdr.Rows(0).Item("InspectionLevelDescr"))
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ---------------------------------------------------------------------------

            ' ----- Vendor , Vendor Address, & Status -----------------------------------
            Response.Write("<tr>")
            Response.Write("<td width='2%' class='BorderLeft BorderRight BorderBottom' valign='middle' nowrap>&nbsp;")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~" & IIf(Val(dtHdr.Rows(0).Item("POType")) > 20 And Val(dtHdr.Rows(0).Item("POType")) < 30, "31", "35")))
            Response.Write("</td>")
            Response.Write("<td  width='38%'class='BorderRight BorderBottom'>&nbsp;")
            If Val(dtHdr.Rows(0).Item("POType")) > 20 And Val(dtHdr.Rows(0).Item("POType")) < 30 Then
                Response.Write(dtHdr.Rows(0).Item("CompanyName"))
            Else
                Response.Write(dtHdr.Rows(0).Item("Vendor"))
            End If
            Response.Write("</td> ")
            Response.Write("<td width='2%' class='BorderRight BorderBottom' valign='middle' nowrap>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~34") & "&nbsp;</td>")
            Response.Write("<td  width='38%'class='BorderRight BorderBottom'>&nbsp;")
            Response.Write(dtHdr.Rows(0).Item("VendorAddress"))
            Response.Write("</td>")
            Response.Write(" <td width='2%' class='BorderRight BorderBottom' nowrap valign='middle'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~38") & "&nbsp;</td>")
            Response.Write("<td width='28%' class='BorderRight BorderBottom'>&nbsp;")
            Response.Write(dtHdr.Rows(0).Item("StatusDescr"))
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ---------------------------------------------------------------------------

            ' ----- Inspector, Activity  ------------------------------------------------
            Response.Write(" <tr>")
            Response.Write("<td nowrap width='2%' class='BorderLeft BorderRight BorderBottom' valign='middle'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~533") & "&nbsp;</td> ")
            Response.Write("<td width='38%' class='BorderRight BorderBottom' >&nbsp;")
            Response.Write(dtHdr.Rows(0).Item("Inspector"))
            Response.Write("</td>")
            Response.Write("  <td nowrap width='2%' class='BorderRight BorderBottom' valign='middle'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~37") & "&nbsp;</td>")
            Response.Write("<td width='38%' class='BorderRight BorderBottom' colspan='" & IIf(Trim(dtQRItemHdr.Rows(0)("HologramNo")) <> "", 1, 3) & "' >&nbsp;")
            Response.Write(dtHdr.Rows(0).Item("Activity"))
            Response.Write("</td>")

            ' ---- Hologram No. -------------------------------------------
            If Trim(dtQRItemHdr.Rows(0)("HologramNo")) <> "" Then
                Response.Write("<td class='BorderRight BorderBottom'>&nbsp;Hologram No.")
                Response.Write("</td>")
                Response.Write("<td class='BorderRight BorderBottom'>&nbsp;")
                Response.Write(dtQRItemHdr.Rows(0)("HologramNo"))
                Response.Write("</td>")
            End If
            ' -------------------------------------------------------------

            Response.Write("</tr>")
            ' ---------------------------------------------------------------------------

            ' ----- PO No., Item Ref ----------------------------------------------------
            Response.Write("<tr>")
            ' PO No.
            If Val(dtQRItemHdr.Rows(0).Item("POHdrCount")) < 2 Then
                Response.Write("<td nowrap width='2%' class='BorderLeft BorderRight BorderBottom questext2' valign='middle'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~39") & "&nbsp;</td>")
                Response.Write("<td width='38%' class='BorderRight BorderBottom questext2 Bold' >&nbsp;")
                strValue = dtQRItemHdr.Rows(0).Item("BuyerPONo") : If Trim(strValue) = "" Then strValue = dtQRItemHdr.Rows(0).Item("PONo")
                Response.Write(strValue & "&nbsp;")
                Response.Write("</td>")
            End If

            Response.Write("<td nowrap width='2%' class='" & IIf(Val(dtQRItemHdr.Rows(0).Item("POHdrCount")) < 2, "", "BorderLeft") & " BorderRight BorderBottom questext2' valign='middle'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, IIf(intInspectionMode > 3, "51~110", "21~32")) & "&nbsp;</td>")
            Response.Write("<td width='38%' class=' BorderRight BorderBottom questext2 Bold' colspan='" & IIf(Val(dtQRItemHdr.Rows(0).Item("POHdrCount")) < 2, 1, 3) & "' >&nbsp;")
            If intInspectionMode > 3 Then
                strValue = Trim(dtQRItemHdr.Rows(0).Item("QRItemBaseMaterialDs"))
                If Trim(dtQRItemHdr.Rows(0).Item("ColorDescrDtl")) <> "" Then strValue &= IIf(Trim(strValue) <> "", " - ", "") & Trim(dtQRItemHdr.Rows(0).Item("ColorDescrDtl"))
                Response.Write(strValue & "&nbsp;")
            Else
                strValue = dtQRItemHdr.Rows(0).Item("CustomerItemRef") & " -  " & dtQRItemHdr.Rows(0).Item("CustomerItemDescr")
                If Trim(strValue) = "" Then
                    If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                        strValue = Trim(dtQRItemHdr.Rows(0).Item("ItemNo"))
                    Else
                        strValue = FrontObject.removeZeros(Trim(dtQRItemHdr.Rows(0).Item("ItemNo")), 2)
                    End If
                End If

                If Trim(dtQRItemHdr.Rows(0).Item("ColorDescrDtl")) <> "" Then strValue &= " - " & Trim(dtQRItemHdr.Rows(0).Item("ColorDescrDtl"))
                Response.Write(strValue & "&nbsp;")
            End If
            Response.Write("</td>")

            ' ----- Multiple Base Material ----------------------------------------------
            Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;Base Material(s)&nbsp;</td>")
            Response.Write("<td width='38%' class='BorderRight BorderBottom questext2' >&nbsp;")
            Response.Write(dtQRItemHdr.Rows(0).Item("BaseMaterials") & "&nbsp;")
            Response.Write("</td>")
            ' ---------------------------------------------------------------------------

            Response.Write("</tr>")
            ' ---------------------------------------------------------------------------

            Response.Write("<tr><td colspan='6' class='FourPX'>&nbsp;</td></tr>	")
            Response.Write("<tr><td class='NinePX' colspan='6'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub
#End Region

#Region " Display Quantity Details "
        Public Sub DisplayQRItemDetails_QuantityDetails()
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "QRItemDetails_QtyDetails")

            ' ================= Table Caption =======================================================
            Response.Write("<table name='exHdrQRItemDetails_QtyDetails' id='exHdrQRItemDetails_QtyDetails' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            ' ---- Collapse Icon -----------------------------------------
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "QRItemDetails_QtyDetails" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgQRItemDetails_QtyDetails' id='exImgQRItemDetails_QtyDetails' />")
            Response.Write("</td>")
            ' ------------------------------------------------------------

            ' ---- Caption -----------------------------------------------
            Response.Write("<td nowrap colspan='6' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='anctblQRItemDetails_QtyDetails' name='anctblQRItemDetails_QtyDetails' " _
                        & " href='javascript:ShowTree(" & Chr(34) & "QRItemDetails_QtyDetails" & Chr(34) & ")' " _
                        & " class='questions Bold SmallCaps'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~200"))
            Response.Write("</a>")
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Inspection Results -------------------------------------
            Response.Write("<td nowrap width='1%' id='exQRItemDetails_QtyDetails' name='exQRItemDetails_QtyDetails' align='right' valign='middle' class='BorderTopSilver BorderLeftWhite Bold' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~136") & "&nbsp;</td>")

            Response.Write("<td width='1%' nowrap id='exQRItemDetails_QtyDetails' name='exQRItemDetails_QtyDetails' align='left' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("&nbsp;" & dtQRItemHdr.Rows(0).Item("Overall_InspectionResultDescr"))
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Top ---------------------------------------------------
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderRightSilver BorderTopSilver BorderLeftWhite'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~39") & "</a>&nbsp;")
            Response.Write("</td>")
            ' -------------------------------------------------------------
            Response.Write("</tr>")
            ' =======================================================================================

            ' ***************** Quantity Details ******************************************************************
            Response.Write("<tr height='24' name='exQRItemDetails_QtyDetails' id='exQRItemDetails_QtyDetails' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='" & IIf(intQuantityEntryMode > 0 OrElse Trim(dtQRItemHdr.Rows(0).Item("DefaultImageName")) = "", 10, 9) & "' valign='top' class='BorderLeftSilver BorderRightSilver BorderTopSilver'>")
            If intQuantityEntryMode > 0 Then
                DisplayQRItemDetail_QuantityInDetail()
            Else : DisplayQRItemDetail_QuantityMatrix()
            End If
            Response.Write("</td>")

            If intQuantityEntryMode < 1 AndAlso Trim(dtQRItemHdr.Rows(0).Item("DefaultImageName")) <> "" Then
                strQry = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) & "QRImages\" & Trim(dtQRItemHdr.Rows(0).Item("DefaultImageName"))
                strQry = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/ImageThumb/frmThumbNail.aspx" _
                    & "?ImageName=" & Replace(strQry, "\", "\\")
                strQry &= "&Width=180&Height=100"

                Response.Write("<td nowrap align='center' valign='middle' class='silver BorderLeftWhite questext2 Bold'>")
                Response.Write("<img id='ImgDefaultImageName' name='ImgDefaultImageName' src='" & strQry & "' alt='' style='margin-top: 2px; cursor: pointer'/>")
                Response.Write("</td>")
            End If
            Response.Write("</tr>")
            ' *****************************************************************************************************

            ' ---- Remarks ------------------------------------------------
            If Trim(dtQRItemHdr.Rows(0).Item("Qty_Remark")) <> "" Then
                Response.Write("<tr id = 'exQRItemDetails_QtyDetails' name = 'exQRItemDetails_QtyDetails' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
                Response.Write("<td colspan='10' align='left' class='BorderLeftSilver BorderRightSilver " & IIf(intInspectionMode = 1 AndAlso Not blnShipToBreakUP AndAlso Not blnSizeBreakUP, "BorderTop", "") & " questext2 Bold'>")
                Response.Write("&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~52") & "&nbsp;</td>")
                Response.Write("</tr>")

                Response.Write("<tr id = 'exQRItemDetails_QtyDetails' name = 'exQRItemDetails_QtyDetails' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderLeftSilver'>&nbsp;</td>")
                Response.Write("<td colspan='9' align='left' class='BorderRightSilver questext2'>")
                Response.Write(Trim(dtQRItemHdr.Rows(0).Item("Qty_Remark")))
                Response.Write("</td>")
                Response.Write("</tr>")
            End If

            ' -------------------------------------------------------------

            Response.Write("<td  colspan='10' nowrap align='left' class='BorderTopSilver'>&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("</table>")
        End Sub

        Private Function BuildJScript_QRItemDetails_QuantityDetails() As System.Text.StringBuilder
            Dim scScript As New System.Text.StringBuilder
            ' ------- Form Level Functioning ----------------------------------
            If intQuantityEntryMode < 1 Then scScript.Append(BuildJScript_QRItemDetails_QuantityMatrix().ToString() & vbNewLine)
            '------------------------------------------------------------------
            Return scScript
        End Function

#Region " Quantity Details with Additional Details"
        Private Sub DisplayQRItemDetail_QuantityInDetail()
            Dim strStyle, strPallet, strMaster, strInner As String
            Dim dblVal, dblVal2, dblPage, dblInspTD As Double

            strPallet = "" : strMaster = "" : strInner = ""
            If IsDBNull(dtQRItemHdr.Rows(0).Item("PKG_Me_Pallet_SpecificationQty")) OrElse Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Pallet_SpecificationQty")) <= 0 Then strPallet = "style='display:none'"
            If IsDBNull(dtQRItemHdr.Rows(0).Item("PKG_Me_Master_SpecificationQty")) OrElse Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Master_SpecificationQty")) <= 0 Then strMaster = "style='display:none'"
            If IsDBNull(dtQRItemHdr.Rows(0).Item("PKG_Me_Inner_SpecificationQty")) OrElse Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Inner_SpecificationQty")) <= 0 Then strInner = "style='display:none'"

            Response.Write("<table width='100%' cellspacing='0' cellpadding='0' valign='top' width='100%' border='0' borderColor='silver'>")
            ' ----------- Columns Heading -------------------------------------
            Response.Write("<tr height='24'>")
            Response.Write("<td nowrap width='20%' align='center' valign='middle' class='silver BorderLeftWhite questext2 Bold'>&nbsp;&nbsp;</td>")
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='silver BorderLeftWhite questext2 Bold' " & strPallet & ">&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~201") & "&nbsp;</td>")
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='silver BorderLeftWhite questext2 Bold'" & strMaster & ">&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~202") & "&nbsp;</td>")
            Response.Write("<td nowrap width='6%' align='center' valign='middle' class='silver BorderLeftWhite questext2 Bold'" & strMaster & ">&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~203") & "&nbsp;</td>")
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='silver BorderLeftWhite questext2 Bold'" & strInner & ">&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~204") & "&nbsp;</td>")
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='silver BorderLeftWhite questext2 Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~205") & "&nbsp;</td>")
            Response.Write("<td nowrap width='6%' align='center' valign='middle' class='silver BorderLeftWhite questext2 Bold'>&nbsp" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~203") & "&nbsp;</td>")

            If Trim(dtQRItemHdr.Rows(0).Item("DefaultImageName")) <> "" Then
                strQry = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) & "QRImages\" & Trim(dtQRItemHdr.Rows(0).Item("DefaultImageName"))
                strQry = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/ImageThumb/frmThumbNail.aspx" _
                    & "?ImageName=" & Replace(strQry, "\", "\\")
                strQry &= "&Width=180&Height=100"

                Response.Write("<td nowrap width='28%' rowspan='8' align='center' valign='middle' class='silver BorderLeftWhite questext2 Bold'>")
                Response.Write(" <img id='ImgDefaultImageName' name='ImgDefaultImageName' src='" & strQry & "' alt='' style='margin-top: 2px; cursor: pointer'/>")
                Response.Write("</td>")
            End If

            Response.Write("</tr>")
            ' -----------------------------------------------------------------
            ' ================= Order Quantity ======================================================
            Response.Write("<tr height='24' class='white'>")
            Response.Write("<td nowrap width='20%' align='left' valign='middle' class='BorderTop questext2'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~206") & "&nbsp;</td>")

            ' ---- Pallet -------------------------------------------------------
            dblVal = Val(dtQRItemDtl.Rows(0).Item("PalletOrderQty"))
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strPallet & ">")
            Response.Write(Format(dblVal, "0"))
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Master -------------------------------------------------
            dblVal = Val(dtQRItemDtl.Rows(0).Item("MasterOrderQty"))
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strMaster & ">")
            Response.Write(Format(dblVal, "0"))
            Response.Write("</td>")

            Response.Write("<td nowrap width='6%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strMaster & ">")
            Response.Write("&nbsp;")
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Inner --------------------------------------------------
            dblVal = Val(dtQRItemDtl.Rows(0).Item("InnerOrderQty"))
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strInner & ">")
            Response.Write(Format(dblVal, "0"))
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Units --------------------------------------------------
            dblVal = Val(dtQRItemDtl.Rows(0).Item("OrderQty"))
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2'>&nbsp;")
            Response.Write(Format(dblVal, "0"))
            Response.Write("</td>")

            Response.Write("<td nowrap width='6%' align='center' valign='middle' class='BorderLeft BorderTop questext2'>&nbsp;")
            Response.Write("&nbsp;")
            Response.Write("</td>")
            ' -------------------------------------------------------------
            Response.Write("</tr>")
            ' =======================================================================================

            ' ================= Inspected-Till-Date =================================================
            dblInspTD = Val(dtQRItemDtl.Rows(0).Item("EarlierInspected"))
            If dblInspTD > 0 Then
                Response.Write("<tr height='24' class='white'>")
                Response.Write("<td nowrap width='20%' align='left' valign='middle' class='BorderTop questext2'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~207") & "&nbsp;</td>")

                ' ---- Pallet -------------------------------------------------------
                Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strPallet & ">&nbsp;</td>")
                ' -------------------------------------------------------------

                ' ---- Master -------------------------------------------------
                Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strMaster & ">&nbsp;</td>")

                Response.Write("<td nowrap width='6%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strMaster & ">&nbsp;</td>")
                ' -------------------------------------------------------------

                ' ---- Inner --------------------------------------------------
                Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strInner & ">&nbsp;</td>")
                ' -------------------------------------------------------------

                ' ---- Units --------------------------------------------------
                Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2'>&nbsp;")
                Response.Write(Format(dblInspTD, "0"))
                Response.Write("</td>")

                Response.Write("<td nowrap width='6%' align='center' valign='middle' class='BorderLeft BorderTop questext2'>&nbsp;</td>")
                ' -------------------------------------------------------------
                Response.Write("</tr>")
            End If
            ' =======================================================================================

            ' ================= Packed Quantity =====================================================
            Response.Write("<tr height='24' class='white'>")
            Response.Write("<td nowrap width='20%' align='left' valign='middle' class='BorderTop questext2'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~208") & "&nbsp;</td>")

            ' ---- Pallet -------------------------------------------------------
            dblVal = Val(dtQRItemDtl.Rows(0).Item("PalletPackedQty"))
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strPallet & ">&nbsp;")
            Response.Write(Format(dblVal, "0"))
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Master -------------------------------------------------
            dblVal = Val(dtQRItemDtl.Rows(0).Item("MasterPackedQty"))
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strMaster & ">&nbsp;")
            Response.Write(Format(dblVal, "0"))
            Response.Write("</td>")

            dblVal2 = Val(dtQRItemDtl.Rows(0).Item("MasterOrderQty"))
            dblPage = 0 : If dblVal > 0 And dblVal2 > 0 Then dblPage = (dblVal * 100) / dblVal2
            Response.Write("<td nowrap width='6%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strMaster & ">&nbsp;")
            Response.Write(Format(dblPage, "0.##"))
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Inner --------------------------------------------------
            dblVal = Val(dtQRItemDtl.Rows(0).Item("InnerPackedQty"))
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strInner & ">&nbsp;")
            Response.Write(Format(dblVal, "0"))
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Units --------------------------------------------------
            dblVal = Val(dtQRItemDtl.Rows(0).Item("PackedQty"))
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2'>&nbsp;")
            Response.Write(Format(dblVal, "0"))
            Response.Write("</td>")

            dblVal2 = Val(dtQRItemDtl.Rows(0).Item("OrderQty"))
            dblPage = 0 : If dblVal > 0 And dblVal2 > 0 Then dblPage = (dblVal * 100) / dblVal2
            Response.Write("<td nowrap width='6%' align='center' valign='middle' class='BorderLeft BorderTop questext2'>&nbsp;")
            Response.Write(Format(dblPage, "0.##"))
            Response.Write("</td>")
            ' -------------------------------------------------------------
            Response.Write("</tr>")
            ' =======================================================================================

            ' ================= Finished Unit Yet To Pack ===========================================
            Response.Write("<tr height='24' class='white'>")
            Response.Write("<td nowrap width='20%' align='left' valign='middle' class='BorderTop questext2'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~209") & "&nbsp;</td>")

            ' ---- Pallet -------------------------------------------------------
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strPallet & ">&nbsp;</td>")
            ' -------------------------------------------------------------

            ' ---- Master -------------------------------------------------
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strMaster & ">&nbsp;</td>")

            Response.Write("<td nowrap width='6%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strMaster & ">&nbsp;</td>")
            ' -------------------------------------------------------------

            ' ---- Inner --------------------------------------------------
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strInner & ">&nbsp;</td>")
            ' -------------------------------------------------------------

            ' ---- Units --------------------------------------------------
            dblVal = Val(dtQRItemDtl.Rows(0).Item("UnpackedQty"))
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2'>&nbsp;")
            Response.Write(Format(dblVal, "0"))
            Response.Write("</td>")

            dblVal2 = Val(dtQRItemDtl.Rows(0).Item("OrderQty"))
            dblPage = 0 : If dblVal > 0 And dblVal2 > 0 Then dblPage = (dblVal * 100) / dblVal2
            Response.Write("<td nowrap width='6%' align='center' valign='middle' class='BorderLeft BorderTop questext2'>&nbsp;")
            Response.Write(Format(dblPage, "0.##"))
            Response.Write("</td>")
            ' -------------------------------------------------------------
            Response.Write("</tr>")
            ' =======================================================================================

            ' ================= Unfinished Units ====================================================
            Response.Write("<tr height='24' class='white'>")
            Response.Write("<td nowrap width='20%' align='left' valign='middle' class='BorderTop questext2'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~210") & "&nbsp;</td>")

            ' ---- Pallet -------------------------------------------------------
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strPallet & ">&nbsp;</td>")
            ' -------------------------------------------------------------

            ' ---- Master -------------------------------------------------
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strMaster & ">&nbsp;</td>")

            Response.Write("<td nowrap width='6%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strMaster & ">&nbsp;</td>")
            ' -------------------------------------------------------------

            ' ---- Inner --------------------------------------------------
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strInner & ">&nbsp;</td>")
            ' -------------------------------------------------------------

            ' ---- Units --------------------------------------------------
            dblVal = Val(dtQRItemDtl.Rows(0).Item("UnfinishedQty"))
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2'>&nbsp;")
            Response.Write(Format(dblVal, "0"))
            Response.Write(dblVal)
            Response.Write("</td>")

            dblVal2 = Val(dtQRItemDtl.Rows(0).Item("OrderQty"))
            dblPage = 0 : If dblVal > 0 And dblVal2 > 0 Then dblPage = (dblVal * 100) / dblVal2
            Response.Write("<td nowrap width='6%' align='center' valign='middle' class='BorderLeft BorderTop questext2'>&nbsp;")
            Response.Write(Format(dblPage, "0.##"))
            Response.Write("</td>")
            ' -------------------------------------------------------------
            Response.Write("</tr>")
            ' =======================================================================================

            ' ================= Offered Quantity ====================================================
            Response.Write("<tr height='24' class='white'>")
            Response.Write("<td nowrap width='20%' align='left' valign='middle' class='BorderTop questext2'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~211") & "&nbsp;</td>")

            ' ---- Pallet -------------------------------------------------------
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strPallet & ">&nbsp;</td>")
            ' -------------------------------------------------------------

            ' ---- Master -------------------------------------------------
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strMaster & ">&nbsp;</td>")

            Response.Write("<td nowrap width='6%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strMaster & ">&nbsp;</td>")
            ' -------------------------------------------------------------

            ' ---- Inner --------------------------------------------------
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strInner & ">&nbsp;</td>")
            ' -------------------------------------------------------------

            ' ---- Units --------------------------------------------------
            dblVal = Val(dtQRItemDtl.Rows(0).Item("AvailableQty"))
            dblVal2 = Val(dtQRItemDtl.Rows(0).Item("PackedQty"))
            'If dblVal2 < 1 Then dblVal2 = Val(dtQRItemDtl.Rows(0).Item("OrderQty")) - dblInspTD
            dblVal2 += Val(dtQRItemDtl.Rows(0).Item("UnpackedQty")) + Val(dtQRItemDtl.Rows(0).Item("UnfinishedQty"))
            strStyle = IIf(dblVal <> dblVal2, "style='border:1px solid red'", "style='border:1px solid silver'")
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2'>&nbsp;")
            Response.Write("<div " & strStyle & ">")
            Response.Write(Format(dblVal, "0"))
            Response.Write("</div>")
            Response.Write("</td>")

            dblVal2 = Val(dtQRItemDtl.Rows(0).Item("OrderQty"))
            dblPage = 0 : If dblVal > 0 And dblVal2 > 0 Then dblPage = (dblVal * 100) / dblVal2
            Response.Write("<td nowrap width='6%' align='center' valign='middle' class='BorderLeft BorderTop questext2'>&nbsp;")
            Response.Write(Format(dblPage, "0.##"))
            Response.Write("</td>")
            ' -------------------------------------------------------------
            Response.Write("</tr>")
            ' =======================================================================================

            ' ================= Accepted Quantity ===================================================
            Response.Write("<tr height='24' class='white'>")
            Response.Write("<td nowrap width='20%' align='left' valign='middle' class='BorderTop questext2'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~212") & "&nbsp;</td>")

            ' ---- Pallet -------------------------------------------------------
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strPallet & ">&nbsp;</td>")
            ' -------------------------------------------------------------

            ' ---- Master -------------------------------------------------
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strMaster & ">&nbsp;</td>")

            Response.Write("<td nowrap width='6%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strMaster & ">&nbsp;</td>")
            ' -------------------------------------------------------------

            ' ---- Inner --------------------------------------------------
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strInner & ">&nbsp;</td>")
            ' -------------------------------------------------------------

            ' ---- Units --------------------------------------------------
            dblVal = Val(dtQRItemDtl.Rows(0).Item("AcceptedQty"))
            dblVal2 = Val(dtQRItemDtl.Rows(0).Item("OrderQty")) - Val(dtQRItemDtl.Rows(0).Item("EarlierInspected"))
            strStyle = IIf(dblVal > dblVal2, "style='border:1px solid red'", "style='border:1px solid silver'")
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2'>&nbsp;")
            Response.Write("<div " & strStyle & ">")
            Response.Write(Format(dblVal, "0"))
            Response.Write("</div>")
            Response.Write("</td>")

            dblVal2 = Val(dtQRItemDtl.Rows(0).Item("OrderQty"))
            dblPage = 0 : If dblVal > 0 And dblVal2 > 0 Then dblPage = (dblVal * 100) / dblVal2
            Response.Write("<td nowrap width='6%' align='center' valign='middle' class='BorderLeft BorderTop questext2'>&nbsp;")
            Response.Write(Format(dblPage, "0.##"))
            Response.Write("</td>")
            ' -------------------------------------------------------------
            Response.Write("</tr>")
            ' =======================================================================================

            ' ================= PO Short Quantity ===================================================
            dblVal = Val(dtQRItemDtl.Rows(0).Item("OrderQty")) - Val(dtQRItemDtl.Rows(0).Item("EarlierInspected")) - Val(dtQRItemDtl.Rows(0).Item("AcceptedQty"))
            Response.Write("<tr height='24' class='white' id='trQtyDetail_POShort_Qty' name='trQtyDetail_POShort_Qty' style='display:" & IIf(dblVal > 0, "", "none") & ";'>")
            Response.Write("<td nowrap width='20%' align='left' valign='middle' class='BorderTop questext2'>")
            Response.Write("&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~213") & "&nbsp;")
            Response.Write("<br /><input type='checkbox' id='chkFurtherInspection' name='chkFurtherInspection' value='1' " _
                & "     " & IIf(Val(dtQRItemDtl.Rows(0).Item("FurtherInspectionReqd")) > 0, "checked", "") & " disabled />" _
                & "&nbsp;" & IIf(intMode > 0, "<a class='questext' href='javasript:SetCheckBoxByID(" & Chr(34) & "chkFurtherInspection" & Chr(34) & ")'>", "") & "" _
                & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~214") & "</a>&nbsp;")
            Response.Write("</td>")

            ' ---- Pallet -------------------------------------------------------
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strPallet & ">&nbsp;</td>")
            ' -------------------------------------------------------------

            ' ---- Master -------------------------------------------------
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strMaster & ">&nbsp;</td>")

            Response.Write("<td nowrap width='6%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strMaster & ">&nbsp;</td>")
            ' -------------------------------------------------------------

            ' ---- Inner --------------------------------------------------
            Response.Write("<td nowrap width='26%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strInner & ">&nbsp;")
            Response.Write("&nbsp;</td>")
            ' -------------------------------------------------------------

            ' ---- Units --------------------------------------------------
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2'>&nbsp;")
            Response.Write(Format(dblVal, "0"))
            Response.Write("</td>")

            dblVal2 = Val(dtQRItemDtl.Rows(0).Item("OrderQty"))
            dblPage = 0 : If dblVal > 0 And dblVal2 > 0 Then dblPage = (dblVal * 100) / dblVal2
            Response.Write("<td nowrap width='6%' align='center' valign='middle' class='BorderLeft BorderTop questext2'>&nbsp;")
            Response.Write(Format(dblPage, "0.##"))
            Response.Write("</td>")
            ' -------------------------------------------------------------
            Response.Write("</tr>")
            ' =======================================================================================
            Response.Write("</table>")
        End Sub
#End Region

#Region " Quantity Details in Matrix Form - for PO, Color, Size, and/or Port"
        Private Function DisplayQRItemDetail_QuantityMatrix_SizeWise() As String
            Dim sQry As String

            sQry = " SELECT CONVERT(varchar(10), '') As ShipToID, CONVERT(varchar(100), '') As ShipToDescr, 0 As ShipToSeqNo, " & _
                "       QRSzDtl.SizeID, gdSz.SizeGroupDescr, gdSz.SeqNo As SizeSeqNo, " & _
                "       (POSzHdr.OrderQty * POItemDtl.QtySet) As OrderQty, QRSzDtl.AvailableQty, QRSzDtl.AcceptedQty,  " & _
                "       EarlierInspected = ISNULL((Select SUM(Case " & _
                " 		                                When QRHdr0.Status in ('00','10') Then POHSz0.OrderQty " & _
                " 			                            When QRHdr0.Status in ('40','45','50') Then QRSz0.AcceptedQty  " & _
                "			 		                    Else QRSz0.AvailableQty End) As EarlierInspected  " & _
                "			 		From QRPOItemSizeDtl QRSz0 " & _
                "			 		INNER JOIN QRPOItemDtl QRDtl0 on QRDtl0.pRowID = QRSz0.QRPOItemDtlID " & _
                "			 		INNER JOIN QRFeedbackHdr QRHdr0 on QRHdr0.pRowID = QRDtl0.QRHdrID " & _
                "			 				And QRHdr0.Status in ('00','10','30','40','45','50')" & _
                "			 				And QRHdr0.ActivityID = QRHdr.ActivityID  " & _
                "					INNER JOIN POItemDtl PODtl0 on PODtl0.pRowID = QRDtl0.POItemDtlRowID " & _
                "					INNER JOIN POItemHdrSizeDtl POHSz0 on POHSz0.POItemHdrID = PODtl0.POItemHdrID And POHSz0.SizeID = QRSz0.SizeID  " & _
                "					WHERE QRDtl0.POItemDtlRowID = QRItemDtl.POItemDtlRowID " & _
                "							AND QRDtl0.pRowID <> QRItemDtl.pRowID" & _
                "							AND QRSz0.SizeID = QRSzDtl.SizeID),0), " & _
                "       QRSzDtl.QRPOItemDtlID " & _
                " FROM QRPOItemSizeDtl QRSzDtl " & _
                " INNER JOIN QRPOItemDtl QRItemDtl on QRItemDtl.pRowID = QRSzDtl.QRPOItemDtlID " & _
                " INNER JOIN QRFeedbackHdr QRHdr on QRHdr.pRowID = QRItemDtl.QRHdrID " & _
                " INNER JOIN POItemDtl POItemDtl on POItemDtl.pRowID = QRItemDtl.POItemDtlRowID " & _
                " INNER JOIN POItemHdr POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                " INNER JOIN POItemHdrSizeDtl POSzHdr on POSzHdr.POItemHdrID = POItemDtl.POItemHdrID And POSzHdr.SizeID = QRSzDtl.SizeID " & _
                " INNER JOIN GenSizeGroupMst gdSz On gdSz.pRowID = QRSzDtl.SizeID " & _
                " WHERE QRItemDtl.QRHdrID = '" & Trim(strQRHdrID) & "' AND QRItemDtl.QRPOItemHdrID = '" & Trim(strQRPOItemHdrID) & "'  " & _
                " ORDER BY QRSzDtl.SizeID "

            Return sQry
        End Function

        Private Function DisplayQRItemDetail_QuantityMatrix_ShipToWise() As String
            Dim sQry As String

            sQry = " SELECT QRShpDtl.ShipToID, ShipToDescr = (Case When gdShp.chrVal1 <> '' Then gdShp.chrVal1 Else gdShp.DisplayName End),  gdShp.ShipToSeq As ShipToSeqNo, " & _
                "       CONVERT(varchar(10), '') As SizeID, CONVERT(varchar(100), '') As SizeGroupDescr, 0 As SizeSeqNo, " & _
                "       (POItemHdrShp.OrderQty * POItemDtl.QtySet) As OrderQty, QRShpDtl.AvailableQty, QRShpDtl.AcceptedQty," & _
                "       EarlierInspected = ISNULL((SELECT SUM(Case When QRHdr0.Status in ('00', '10') Then POHShp0.OrderQty " & _
                "				                                    When QRHdr0.Status in ('40','45','50') Then QRShp0.AcceptedQty  " & _
                " 				                                    Else QRShp0.AvailableQty End) As EarlierInspected  " & _
                " 	                FROM QRPOItemShipToDtl QRShp0  " & _
                " 	                INNER JOIN QRPOItemDtl QRDtl0 on QRDtl0.pRowID = QRShp0.QRPOItemDtlID  " & _
                " 	                INNER JOIN QRFeedbackHdr QRHdr0 on QRHdr0.pRowID = QRDtl0.QRHdrID And QRHdr0.ActivityID = QRHdr.ActivityID " & _
                " 				                AND QRHdr0.Status in ('00','10','30','40','45','50')  " & _
                " 	                INNER JOIN POItemDtl PODtl0 on PODtl0.pRowID = QRDtl0.POItemDtlRowID  " & _
                " 	                INNER JOIN POItemHdrShipToDtl POHShp0 on POHShp0.POItemHdrID = PODtl0.POItemHdrID " & _
                "				                AND POHShp0.ShipToID = QRShp0.ShipToID " & _
                " 	                WHERE QRDtl0.POItemDtlRowID = POItemDtl.pRowID And QRDtl0.pRowID <> QRItemDtl.pRowID " & _
                " 				                AND QRShp0.ShipToID = QRShpDtl.ShipToID),0), " & _
                "       QRShpDtl.QRPOItemDtlID " & _
                " FROM QRPOItemShipToDtl QRShpDtl " & _
                " INNER JOIN QRPOItemDtl QRItemDtl on QRItemDtl.pRowID = QRShpDtl.QRPOItemDtlID " & _
                " INNER JOIN QRFeedbackHdr QRHdr on QRHdr.pRowID = QRItemDtl.QRHdrID" & _
                " INNER JOIN POItemDtl POItemDtl on POItemDtl.pRowID = QRItemDtl.POItemDtlRowID " & _
                " INNER JOIN POItemHdr POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID" & _
                " INNER JOIN POItemHdrShipToDtl POItemHdrShp on POItemHdrShp.POItemHdrID = POItemDtl.POItemHdrID " & _
                " 			AND POItemHdrShp.ShipToID = QRShpDtl.ShipToID" & _
                " INNER JOIN AssoAddress gdShp On gdShp.pRowID = QRShpDtl.ShipToID" & _
                " WHERE QRItemDtl.QRPOItemHdrID = '" & Trim(strQRPOItemHdrID) & "' " & _
                " ORDER BY gdShp.ShipToSeq, QRShpDtl.ShipToID "

            Return sQry
        End Function

        Private Function DisplayQRItemDetail_QuantityMatrix_ShipToWiseSizeWise() As String
            Dim sQry As String

            sQry = " SELECT QRShpSzDtl.ShipToID, ShipToDescr = (Case When gdShp.chrVal1 <> '' Then gdShp.chrVal1 Else gdShp.DisplayName End), gdShp.ShipToSeq As ShipToSeqNo, " & _
                "       QRShpSzDtl.SizeID, gdSz.SizeGroupDescr, gdSz.SeqNo As SizeSeqNo, " & _
                "       (POItemHdrShpSz.OrderQty * POItemDtl.QtySet) As OrderQty, QRShpSzDtl.AvailableQty, QRShpSzDtl.AcceptedQty, " & _
                "       EarlierInspected = ISNULL((SELECT SUM(CASE WHEN QRHdr0.Status in ('00','10') Then POHShpSz0.OrderQty " & _
                " 				                                    WHEN QRHdr0.Status in ('40','45','50') Then QRShpSz0.AcceptedQty " & _
                " 				                                    ELSE QRShpSz0.AvailableQty End) As EarlierInspected " & _
                " 		                        FROM QRPOItemShipToSizeDtl QRShpSz0 " & _
                " 		                        INNER JOIN QRPOItemDtl QRDtl0 on QRDtl0.pRowID = QRShpSz0.QRPOItemDtlID " & _
                " 		                        INNER JOIN QRFeedbackHdr QRHdr0 on QRHdr0.pRowID = QRDtl0.QRHdrID " & _
                " 		                        		AND QRHdr0.ActivityID = QRHdr.ActivityID " & _
                " 		                        		AND QRHdr0.Status in ('00','10','30','40','45','50')   " & _
                " 		                        INNER JOIN POItemDtl PODtl0 on PODtl0.pRowID = QRDtl0.POItemDtlRowID " & _
                " 		                        INNER JOIN POItemHdrShipToSizeDtl POHShpSz0 on POHShpSz0.POItemHdrID = PODtl0.POItemHdrID  " & _
                " 		                        		AND POHShpSz0.ShipToID = QRShpSz0.ShipToID AND POHShpSz0.SizeID = QRShpSz0.SizeID   " & _
                " 		                        WHERE QRDtl0.POItemDtlRowID = POItemDtl.pRowID AND QRDtl0.pRowID <> QRItemDtl.pRowID " & _
                " 		                        		AND QRShpSz0.ShipToID = QRShpSzDtl.ShipToID AND QRShpSz0.SizeID = QRShpSzDtl.SizeID),0), " & _
                "       QRShpSzDtl.QRPOItemDtlID " & _
                " FROM QRPOItemShipToSizeDtl QRShpSzDtl " & _
                " INNER JOIN QRPOItemDtl QRItemDtl on QRItemDtl.pRowID = QRShpSzDtl.QRPOItemDtlID   " & _
                " INNER JOIN QRFeedbackHdr QRHdr on QRHdr.pRowID = QRItemDtl.QRHdrID   " & _
                " INNER JOIN POItemDtl POItemDtl on POItemDtl.pRowID = QRItemDtl.POItemDtlRowID " & _
                " INNER JOIN POItemHdr POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                " INNER JOIN POItemHdrShipToSizeDtl POItemHdrShpSz on POItemHdrShpSz.POItemHdrID = POItemDtl.POItemHdrID " & _
                " 			AND POItemHdrShpSz.ShipToID = QRShpSzDtl.ShipToID " & _
                " 			AND POItemHdrShpSz.SizeID = QRShpSzDtl.SizeID " & _
                " INNER JOIN AssoAddress gdShp On gdShp.pRowID = QRShpSzDtl.ShipToID " & _
                " INNER JOIN GenSizeGroupMst gdSz On gdSz.pRowID = QRShpSzDtl.SizeID " & _
                " WHERE QRItemDtl.QRPOItemHdrID = '" & Trim(strQRPOItemHdrID) & "' " & _
                " ORDER BY  gdShp.ShipToSeq, QRShpSzDtl.ShipToID, gdSz.SeqNo, QRShpSzDtl.SizeID "

            Return sQry
        End Function

        Private Sub DisplayQRItemDetail_QuantityMatrix()
            If IsNothing(dtQRItemDtl) OrElse dtQRItemDtl.Rows.Count < 1 Then Exit Sub

            Dim iVal, iPOLoop, iShpLoop, iSzLoop, iShpLength, iSzLength As Integer
            Dim dVal As Double
            Dim sValue, sValue2, sItemAnchor As String
            Dim blnVal, blnShowInspectedTD As Boolean
            Dim dtQty As DataTable : Dim drShipTo(), drSize(), drQty(), drVal As DataRow

            ' ====== Load ShipTo &/| Size wise Quantity Break-up ===================================
            If blnShipToBreakUP AndAlso blnSizeBreakUP Then
                strQry = DisplayQRItemDetail_QuantityMatrix_ShipToWiseSizeWise()
            ElseIf blnShipToBreakUP AndAlso Not blnSizeBreakUP Then
                strQry = DisplayQRItemDetail_QuantityMatrix_ShipToWise()
            ElseIf Not blnShipToBreakUP AndAlso blnSizeBreakUP Then
                strQry = DisplayQRItemDetail_QuantityMatrix_SizeWise()
            Else : strQry = ""
            End If
            dtQty = Nothing : drShipTo = Nothing : drSize = Nothing
            If Trim(strQry) <> "" Then
                DataSet = CommonFxn.GetData(strQry)
                If Not IsNothing(DataSet) AndAlso DataSet.Tables(0).Rows.Count > 0 Then
                    dtQty = DataSet.Tables(0)
                    drShipTo = dtQty.DefaultView.ToTable(True, "ShipToID", "ShipToDescr", "ShipToSeqNo").Select("1=1", "ShipToSeqNo, ShipToID")
                    drSize = dtQty.DefaultView.ToTable(True, "SizeID", "SizeGroupDescr", "SizeSeqNo").Select("1=1", "SizeSeqNo, SizeID")
                End If
            End If
            ' ======================================================================================

            ' ------ Initialize Variables --------------------------------------
            blnShowInspectedTD = dtQRItemDtl.Select("ISNULL(EarlierInspected,0) > 0").Length > 0
            ' ------------------------------------------------------------------

            ' ====== Print Column Heading ==========================================================
            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")

            ' ------ Particular ------------------------------------------------
            iVal = 1 + IIf(Not IsNothing(drShipTo) AndAlso drShipTo.Length > 1, 1, 0) + IIf(Not IsNothing(drSize) AndAlso drSize.Length > 1, 1, 0)
            sValue = "" : blnVal = False

            If Val(dtQRItemHdr.Rows(0).Item("POHdrCount")) > 1 Then sValue &= "<td nowrap width='2%' rowspan='" & iVal & "' align='center' valign='middle' class='silver BorderRightSilver questext2 Bold'>&nbsp;" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "21~16"), " ", "<br />") & "&nbsp;</td>"
            If intInspectionMode > 3 OrElse Val(dtQRItemHdr.Rows(0).Item("POItemHdrCount")) > 1 Then sValue &= "<td nowrap width='2%' rowspan='" & iVal & "' align='center' valign='middle' class='silver BorderRightSilver questext2 Bold'>&nbsp;" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "21~32"), " ", "<br />") & "&nbsp;</td>"
            sValue &= "<td nowrap width='1%' rowspan='" & iVal & "' align='center' valign='middle' class='silver BorderRightSilver questext2 Bold'>&nbsp;&nbsp;" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~112"), " ", "<br />") & "&nbsp;</td>"
            sValue &= "<td nowrap width='1%' rowspan='" & iVal & "' align='center' valign='middle' class='silver BorderRightSilver questext2 Bold'>&nbsp;&nbsp;" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~113"), " ", "<br />") & "&nbsp;&nbsp;</td>"
            ' ------------------------------------------------------------------

            ' ------ Row 1 - Ship To Row ---------------------------------------
            iShpLength = 1 : iSzLength = 1
            If Not IsNothing(drShipTo) AndAlso drShipTo.Length > 1 Then iShpLength = drShipTo.Length
            If Not IsNothing(drSize) AndAlso drSize.Length > 1 Then iSzLength = drSize.Length

            If Not IsNothing(drShipTo) AndAlso drShipTo.Length > 1 Then
                Response.Write("<tr>")
                If Not blnVal And Trim(sValue) <> "" Then Response.Write("" & sValue & "")
                For iShpLoop = 0 To iShpLength - 1
                    iVal = (3 + IIf(blnShowInspectedTD, 1, 0)) * IIf(Not IsNothing(drSize) AndAlso drSize.Length > 1, drSize.Length, 1)
                    Response.Write("<td nowrap width='" & iVal & "%' colspan='" & iVal & "' align='center' valign='middle' class='silver " & IIf(blnVal, "BorderTopSilver", "") & " BorderRightSilver questext2 Bold'>&nbsp;" & Trim(drShipTo(iShpLoop).Item("ShipToDescr")) & "&nbsp;</td>")
                Next
                Response.Write("</tr>")
                blnVal = True
            End If
            ' ------------------------------------------------------------------

            ' ------ Row 2 - Size Row ------------------------------------------
            If Not IsNothing(drSize) AndAlso drSize.Length > 1 Then
                Response.Write("<tr>")
                If Not blnVal And Trim(sValue) <> "" Then Response.Write("" & sValue & "")
                For iShpLoop = 0 To iShpLength - 1
                    For iSzLoop = 0 To iSzLength - 1
                        Response.Write("<td nowrap width='4%' colspan='" & (3 + IIf(blnShowInspectedTD, 1, 0)) & "' align='center' valign='middle' class='silver " & IIf(blnVal, "BorderTopSilver", "") & " BorderRightSilver questext2 Bold'>&nbsp;" & Trim(drSize(iSzLoop).Item("SizeGroupDescr")) & "&nbsp;</td>")
                    Next
                Next
                Response.Write("</tr>")
                blnVal = True
            End If
            ' ------------------------------------------------------------------

            ' ------ Row 3 - Column Heading ------------------------------------
            Response.Write("<tr>")
            If Not blnVal And Trim(sValue) <> "" Then Response.Write("" & sValue & "")
            For iShpLoop = 0 To iShpLength - 1
                For iSzLoop = 0 To iSzLength - 1
                    Response.Write("<td nowrap width='1%' align='center' valign='middle' class='silver " & IIf(blnVal, "BorderTopSilver", "") & " BorderRightSilver NinePX Bold'>&nbsp;" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~" & IIf(intInspectionMode < 4, "206", "539")), " ", "<br />") & "</td>")
                    If blnShowInspectedTD Then Response.Write("<td nowrap width='1%' align='center' valign='middle' class='silver " & IIf(blnVal, "BorderTopSilver", "") & " BorderRightSilver NinePX Bold'>&nbsp;" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~528"), " ", "<br />") & "&nbsp;</td>")
                    Response.Write("<td nowrap width='1%' align='center' valign='middle' class='silver " & IIf(blnVal, "BorderTopSilver", "") & " BorderRightSilver NinePX Bold'>&nbsp;" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~221"), " ", "<br />") & "&nbsp;</td>")
                    Response.Write("<td nowrap width='1%' align='center' valign='middle' class='silver " & IIf(blnVal, "BorderTopSilver", "") & " BorderRightSilver NinePX Bold'>&nbsp;" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~212"), " ", "<br />") & "&nbsp;</td>")
                Next
            Next
            Response.Write("</tr>")
            ' ------------------------------------------------------------------
            ' ======================================================================================

            ' ====== Print Details =================================================================
            For iPOLoop = 0 To dtQRItemDtl.Rows.Count - 1
                Response.Write("<tr>")

                ' ------ PO Ref - If Multiple POs ----------------------------------
                If Val(dtQRItemHdr.Rows(0).Item("POHdrCount")) > 1 Then
                    ' PO No.
                    sValue = Trim(dtQRItemDtl.Rows(iPOLoop).Item("BuyerPONo"))
                    If Trim(sValue) = "" Then sValue = Trim(dtQRItemDtl.Rows(iPOLoop).Item("PONo"))
                    Response.Write("<td width='1%' align='left' valign='middle' class='BorderRight BorderTopSilver questext2' >")
                    Response.Write("" & sValue)
                    Response.Write("&nbsp;</td>")
                End If
                ' ------------------------------------------------------------------

                ' ------ Item Ref - If Multiple PO Item Header ---------------------
                If intInspectionMode > 3 OrElse Val(dtQRItemHdr.Rows(0).Item("POItemHdrCount")) > 1 Then

                    ' Item + Color Ref
                    sValue = Trim(dtQRItemDtl.Rows(iPOLoop).Item("CustomerItemRef"))
                    If Trim(sValue) = "" Then
                        If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                            sValue = Trim(dtQRItemHdr.Rows(0).Item("ItemNo"))
                        Else
                            sValue = FrontObject.removeZeros(Trim(dtQRItemHdr.Rows(0).Item("ItemNo")), 2)
                        End If
                    End If

                    If Trim(dtQRItemDtl.Rows(iPOLoop).Item("ColorDescrDtl")) <> "" Then sValue &= " (" & Trim(dtQRItemDtl.Rows(iPOLoop).Item("ColorDescrDtl")) & ")"
                    Response.Write("<td width='1%' align='left' valign='middle' class='BorderRight BorderTopSilver questext2' >")
                    Response.Write("" & sValue)
                    Response.Write("&nbsp;</td>")
                End If
                ' ------------------------------------------------------------------

                ' ------ Latest Del. Date  -----------------------------------------
                Response.Write("<td nowrap width='1%' align='center' valign='middle' class='BorderRight BorderTopSilver questext2' >")
                Response.Write("" & CommonFxn.DateCheck.DateToString(dtQRItemDtl.Rows(iPOLoop).Item("LatestDelDt")) & "&nbsp;</td>")
                ' ------------------------------------------------------------------

                ' ------ Ship Via --------------------------------------------------
                Response.Write("<td nowrap width='1%' align='center' valign='middle' class='BorderRight BorderTopSilver questext2' >")
                Response.Write("" & Trim(dtQRItemDtl.Rows(iPOLoop).Item("ShipVia")) & "&nbsp;</td>")
                ' ------------------------------------------------------------------

                ' ------ Print Quantity --------------------------------------------
                For iShpLoop = 0 To iShpLength - 1
                    For iSzLoop = 0 To iSzLength - 1
                        drVal = Nothing
                        sItemAnchor = ""
                        If Not IsNothing(dtQty) AndAlso dtQty.Rows.Count > 0 Then
                            sValue2 = " QRPOItemDtlID = '" & Trim(dtQRItemDtl.Rows(iPOLoop).Item("QRPOItemID")) & "' "
                            If Not IsNothing(drShipTo) AndAlso Trim(drShipTo(iShpLoop).Item("ShipToID")) <> "" Then sValue2 &= " And ShipToID = '" & Trim(drShipTo(iShpLoop).Item("ShipToID")) & "' "
                            If Not IsNothing(drSize) AndAlso Trim(drSize(iSzLoop).Item("SizeID")) <> "" Then sValue2 &= " And SizeID = '" & Trim(drSize(iSzLoop).Item("SizeID")) & "' "
                            drQty = dtQty.Select(sValue2)
                            If drQty.Length > 0 Then drVal = drQty(0)
                        Else
                            drVal = dtQRItemDtl.Rows(iPOLoop)
                        End If

                        ' Order Qty
                        dVal = 0 : If Not IsNothing(drVal) Then dVal = Val(drVal.Item("OrderQty"))
                        Response.Write("<td nowrap width='1%' align='center' valign='middle' class='BorderRight BorderTopSilver questext2' >")
                        Response.Write(IIf(dVal > 0, sItemAnchor & Format(dVal, "##,##0") & "", "&nbsp;") & "</td>")

                        ' Inspected-T-D
                        If blnShowInspectedTD Then
                            dVal = 0 : If Not IsNothing(drVal) Then dVal = Val(drVal.Item("EarlierInspected"))
                            Response.Write("<td nowrap width='1%' align='center' valign='middle' class='BorderRight BorderTopSilver questext2' >")
                            Response.Write("" & IIf(dVal > 0, Format(dVal, "##,##0"), "&nbsp;") & "</td>")
                        End If

                        ' Available Qty
                        dVal = 0 : If Not IsNothing(drVal) Then dVal = Val(drVal.Item("AvailableQty"))
                        Response.Write("<td nowrap width='1%' align='center' valign='middle' class='BorderRight BorderTopSilver questext2' >")
                        Response.Write("" & IIf(dVal > 0, Format(dVal, "##,##0"), "&nbsp;") & "</td>")

                        ' Accepted Qty
                        dVal = 0 : If Not IsNothing(drVal) Then dVal = Val(drVal.Item("AcceptedQty"))
                        Response.Write("<td nowrap width='1%' align='center' valign='middle' class='BorderRight BorderTopSilver questext2' >")
                        Response.Write("" & IIf(dVal > 0, Format(dVal, "##,##0"), "&nbsp;") & "</td>")
                    Next
                Next
                ' ------------------------------------------------------------------



                Response.Write("</tr>")
            Next
            ' ======================================================================================
            iVal = (3 + IIf(blnShowInspectedTD, 1, 0)) * iShpLength * iSzLength
            iVal += 2 + IIf(Val(dtQRItemHdr.Rows(0).Item("POHdrCount")) > 1, 1, 0) + IIf(intInspectionMode > 3 OrElse Val(dtQRItemHdr.Rows(0).Item("POItemHdrCount")) > 1, 1, 0)
            Response.Write("<tr><td colspan='" & iVal & "' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub

        Private Function BuildJScript_QRItemDetails_QuantityMatrix() As System.Text.StringBuilder
            Dim scScript As New System.Text.StringBuilder

            ' ------- Calculate Total ----------------------------------------
            scScript.Append("function GetFieldQtyTotal(jFieldName) { " & vbNewLine)
            scScript.Append(" var iTotQty =0, obj; " & vbNewLine)

            For intLoop = 0 To dtQRItemDtl.Rows.Count - 1
                scScript.Append(" obj = GetValueObj('txtQtyDtl_'+jFieldName+'Total_" & Trim(dtQRItemDtl.Rows(intLoop).Item("POID")) & "'); " & vbNewLine)
                scScript.Append(" if(obj !=null) { " & vbNewLine)
                scScript.Append("       checkNumeric(obj, 0); " & vbNewLine)
                scScript.Append("       iTotQty += getNumeric(obj.value); " & vbNewLine)
                scScript.Append("   } " & vbNewLine)
            Next
            scScript.Append(" SetValue('txtQtyDtl_'+jFieldName+'GTotal', ((iTotQty > 0) ? iTotQty : 0)); " & vbNewLine)

            scScript.Append("} " & vbNewLine)
            '------------------------------------------------------------------
            Return scScript
        End Function
#End Region

#End Region

#Region " Packaging - Appearance And Labeling "
        Private Sub LoadQRItemHeader_PackagingAppearance()
            If Not blnPackagingAppearance Then Return
            ' -- Packaging Appearance - Label Description ----------------------
            strQry = " SELECT QRDtl.pRowID, ISNULL(QRDtl.DescrID,'') As DescrID, ISNULL(gd.MainDescr,'') As DescrIDDs, " & _
                " SampleSizeDescr = (CASE WHEN ISNULL(gdSampleSize.Abbrv,'') <> '' Then ISNULL(gdSampleSize.Abbrv,'') Else ISNULL(gdSampleSize.MainDescr,'') END), " & _
                " SampleSizeNumVal = ISNULL(gdSampleSize.NumVal1,0)," & _
                " InspectionResultDescr = (CASE WHEN ISNULL(gdInspectionResult.Abbrv,'') <> '' Then ISNULL(gdInspectionResult.Abbrv,'') Else ISNULL(gdInspectionResult.MainDescr,'') END), " & _
                " 0 As recDirty " & _
                " FROM QRPOItemDtl_PKG_App_Details QRDtl " & _
                " INNER JOIN GenMst gd ON gd.GenID = '550' AND gd.pGenRowID = QRDtl.DescrID  " & _
                " LEFT Join GenMst gdSampleSize On gdSampleSize.pGenRowID = ISNULL(QRDtl.SampleSizeID,'" & Trim(sDefaultSampleSize) & "') " & _
                " LEFT Join GenMst gdInspectionResult On gdInspectionResult.pGenRowID = ISNULL(QRDtl.InspectionResultID,'') " & _
                " WHERE QRDtl.QRPOItemHdrID = '" & Trim(strQRPOItemHdrID) & "' " & _
                " ORDER BY DescrID "
            ' ------------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            If IsNothing(DataSet) OrElse DataSet.Tables.Count < 1 Then Return
            dtPkgApperance = DataSet.Tables(0)
        End Sub

        Public Sub DisplayQRItemDetails_PackagingAppearance()
            If Not blnPackagingAppearance OrElse IsNothing(dtPkgApperance) Then Return
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "QRItemDetails_PackagingAppearanceAndLabeling")

            ' ================= Table Caption =======================================================
            Response.Write("<table name='exHdrQRItemDetails_PackagingAppearanceAndLabeling' id='exHdrQRItemDetails_PackagingAppearanceAndLabeling' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            ' ---- Collapse Icon -----------------------------------------
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "QRItemDetails_PackagingAppearanceAndLabeling" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgQRItemDetails_PackagingAppearanceAndLabeling' id='exImgQRItemDetails_PackagingAppearanceAndLabeling' />")
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Caption -----------------------------------------------
            Response.Write("<td nowrap colspan='4' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='anctblQRItemDetails_PackagingAppearanceAndLabeling' name='anctblQRItemDetails_PackagingAppearanceAndLabeling' " _
                        & " href='javascript:ShowTree(" & Chr(34) & "QRItemDetails_PackagingAppearanceAndLabeling" & Chr(34) & ")' " _
                        & " class='questions Bold SmallCaps'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~150"))
            Response.Write("</a>")
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Inspection Level --------------------------------------
            Response.Write("<td nowrap width='1%' id='exQRItemDetails_PackagingAppearanceAndLabeling' name='exQRItemDetails_PackagingAppearanceAndLabeling' align='right' valign='middle' class='BorderTopSilver BorderLeftWhite Bold' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~230") & "&nbsp;</td>")

            Response.Write("<td width='5%' nowrap id='exQRItemDetails_PackagingAppearanceAndLabeling' name='exQRItemDetails_PackagingAppearanceAndLabeling' align='left' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("&nbsp;" & Trim(dtQRItemHdr.Rows(0).Item("PKG_App_InspectionLevelDescr")))
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Inspection Results -------------------------------------
            Response.Write("<td nowrap width='1%' id='exQRItemDetails_PackagingAppearanceAndLabeling' name='exQRItemDetails_PackagingAppearanceAndLabeling' align='right' valign='middle' class='BorderTopSilver BorderLeftWhite Bold' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~136") & "&nbsp;</td>")

            Response.Write("<td width='1%' nowrap id='exQRItemDetails_PackagingAppearanceAndLabeling' name='exQRItemDetails_PackagingAppearanceAndLabeling' align='left' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("&nbsp;" & Trim(dtQRItemHdr.Rows(0).Item("PKG_App_InspectionResultDescr")))
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Top ---------------------------------------------------
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderRightSilver BorderTopSilver BorderLeftWhite'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~39") & "</a>&nbsp;")
            Response.Write("</td>")
            ' -------------------------------------------------------------
            Response.Write("</tr>")
            ' =======================================================================================

            ' ================= Packaging - Appearance And Labeling Details =========================================================
            Response.Write("<tr height='24'  name='exQRItemDetails_PackagingAppearanceAndLabeling' id='exQRItemDetails_PackagingAppearanceAndLabeling' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            ' ================= Packaging - Appearance ==============================================
            Response.Write("<td colspan='4' valign='top' class='silver BorderTopWhite BorderLeftSilver BorderRightSilver'>")

            Response.Write("<table width='100%' cellspacing='0' cellpadding='2' width='100%' border='0' borderColor='silver'>")
            ' ----------- Columns Heading -------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap width='20%' align='center' valign='middle' class='BorderRightWhite questext2 Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~53") & "&nbsp;</td>")
            Response.Write("<td nowrap width='40%' align='center' valign='middle' class='BorderRightWhite questext2 Bold'>")
            Response.Write(Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~231"), " ", "<br />") & "&nbsp;</td>")

            Response.Write("<td nowrap width='40%' align='center' valign='middle' class='questext2 Bold'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~136") & "&nbsp;</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------

            ' ----------- Table Data ------------------------------------------
            DisplayQRItemDetails_PackagingAppearanceRow("Pallet", DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~234"))
            DisplayQRItemDetails_PackagingAppearanceRow("Master", DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~235"))
            DisplayQRItemDetails_PackagingAppearanceRow("Inner", DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~236"))
            DisplayQRItemDetails_PackagingAppearanceRow("Unit", CommonFxn.CodeGenerationLogic.GetFieldCaption("76~51~87"))

            DisplayQRItemDetails_PackagingAppearanceRow("ShippingMark", DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~238"))
            ' -----------------------------------------------------------------
            Response.Write("</table></td>")
            ' =======================================================================================

            ' ================= Packaging - Labeling Details ========================================
            Response.Write("<td colspan='6' valign='top' class='silver BorderTopWhite BorderRightSilver'>")
            Response.Write("<table width='100%' cellspacing='0' cellpadding='2' width='100%' border='0' borderColor='silver'>")
            ' ----------- Columns Heading -------------------------------------
            Response.Write("<tr height='24'>")
            Response.Write("<td width='1%' nowrap align='right' class='silver BorderRightWhite questext2 Bold' valign='middle'>&nbsp;</td>")
            Response.Write("<td width='39%' nowrap align='center' class='silver BorderRightWhite questext2 Bold' valign='middle'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~53") & "&nbsp;</td>")

            Response.Write("<td nowrap width='30%' align='center' valign='middle' class='BorderRightWhite questext2 Bold'>")
            Response.Write(Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~231"), " ", "<br />") & "&nbsp;</td>")

            Response.Write("<td nowrap width='30%' align='center' valign='middle' class='questext2 Bold'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~136") & "&nbsp;</td>")

            Response.Write("</tr>")
            ' -----------------------------------------------------------------

            ' ----------- Table Data ------------------------------------------
            If Not IsNothing(dtPkgApperance) AndAlso dtPkgApperance.Rows.Count > 0 Then
                For intLoop = 0 To dtPkgApperance.Rows.Count - 1
                    Response.Write("<tr height='24' class='white'>")
                    Response.Write("<td width='1%' nowrap align='right' class='BorderRight BorderTop questext2' valign='middle'>&nbsp;" & (intLoop + 1) & "</td>")
                    Response.Write("<td width = '39%' nowrap align='left' class='BorderRight BorderTop questext2' valign='middle'>")
                    Response.Write("" & Trim(dtPkgApperance.Rows(intLoop).Item("DescrIDDs")) & "")
                    Response.Write("&nbsp;</td>")

                    ' Sample Size
                    Response.Write("<td width = '30%' nowrap align='center' valign='middle' class='BorderTop BorderRight questext2'>")
                    If (Trim(dtPkgApperance.Rows(intLoop).Item("SampleSizeDescr")) <> "") Then
                        Response.Write(Trim(dtPkgApperance.Rows(intLoop).Item("SampleSizeDescr")) & "(" & Val(dtPkgApperance.Rows(intLoop).Item("SampleSizeNumVal")) & ")")
                    Else
                        Response.Write("&nbsp;")
                    End If
                    Response.Write("</td>")

                    ' Inspection Result
                    Response.Write("<td width = '30%' nowrap align='center' valign='middle' class='BorderTop BorderRight questext2'>")
                    Response.Write(Trim(dtPkgApperance.Rows(intLoop).Item("InspectionResultDescr")))
                    Response.Write("</td>")
                    Response.Write("</tr>")
                Next
            Else
                Response.Write("<tr height='24' class='white'>")
                Response.Write("<td colspan='4' align='left' class='BorderTop questext2' valign='middle'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~102") & "&nbsp;</td>")
                Response.Write("</tr>")
            End If
            ' -----------------------------------------------------------------            
            Response.Write("</table></td>")

            ' =======================================================================================
            Response.Write("</tr>")
            ' =======================================================================================================================

            ' ---- Remarks ------------------------------------------------
            If Trim(dtQRItemHdr.Rows(0).Item("PKG_App_Remark")) <> "" Then
                Response.Write("<tr id = 'exQRItemDetails_PackagingAppearanceAndLabeling' name = 'exQRItemDetails_PackagingAppearanceAndLabeling' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
                Response.Write("<td colspan='10' align='left' class='BorderLeftSilver BorderRightSilver BorderTop questext2 Bold'>")
                Response.Write("&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~52") & "&nbsp;</td>")
                Response.Write("</tr>")

                Response.Write("<tr id = 'exQRItemDetails_PackagingAppearanceAndLabeling' name = 'exQRItemDetails_PackagingAppearanceAndLabeling' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderLeftSilver'>&nbsp;</td>")
                Response.Write("<td colspan='9' align='left' class='BorderRightSilver questext2'>&nbsp;")
                Response.Write(Trim(dtQRItemHdr.Rows(0).Item("PKG_App_Remark")))
                Response.Write("</td>")
                Response.Write("</tr>")
            End If

            ' -------------------------------------------------------------

            Response.Write("<td  colspan='10' nowrap align='left' class='BorderTopSilver'>&nbsp;</td>")
            Response.Write("</tr>")
            Response.Write("</table>")
        End Sub

        Private Sub DisplayQRItemDetails_PackagingAppearanceRow(ByVal sField As String, ByVal sCaption As String)
            Dim strStyle As String
            strStyle = ""
            If Not sField.ToLower().StartsWith("unit") AndAlso Not sField.ToLower().StartsWith("ship") Then
                If IsDBNull(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sField & "_SpecificationQty")) OrElse Val(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sField & "_SpecificationQty")) <= 0 Then strStyle = "style='display:none'"
            End If

            Response.Write("<tr height='24' class='white' " & strStyle & ">")
            Response.Write("<td nowrap width='20%' align='left' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;" & sCaption & "&nbsp;</td>")

            Response.Write("<td nowrap width='40%' align='center' valign='middle' class='BorderRight BorderTop questext2'>")
            If Trim(dtQRItemHdr.Rows(0).Item("PKG_App_" & sField & "_SampleSizeDescr")) <> "" Then
                Response.Write(Trim(dtQRItemHdr.Rows(0).Item("PKG_App_" & sField & "_SampleSizeDescr")) & "(" & Val(dtQRItemHdr.Rows(0).Item("PKG_App_" & sField & "_SampleSizeNumVal")) & ")")
            Else
                Response.Write("&nbsp;")
            End If
            Response.Write("</td>")

            Response.Write("<td nowrap width='40%' align='center' valign='middle' class='BorderTop questext2'>")
            Response.Write(Trim(dtQRItemHdr.Rows(0).Item("PKG_App_" & sField & "_InspectionResultDescr")))
            Response.Write("</td>")
            Response.Write("</tr>")
        End Sub
#End Region

#Region " Packing Measurement, Weight And Quantity "
        Public Sub DisplayQRItemDetails_PackagingMeasurement()
            If Not blnPackagingMeasurement Then Return
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "QRItemDetails_PackagingMeasurementWeightQuantity")

            ' ================= Table Caption =======================================================
            Response.Write("<table name='exHdrQRItemDetails_PackagingMeasurementWeightQuantity' id='exHdrQRItemDetails_PackagingMeasurementWeightQuantity' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            ' ---- Collapse Icon -----------------------------------------
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "QRItemDetails_PackagingMeasurementWeightQuantity" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgQRItemDetails_PackagingMeasurementWeightQuantity' id='exImgQRItemDetails_PackagingMeasurementWeightQuantity' />")
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Caption -----------------------------------------------
            Response.Write("<td nowrap colspan='4' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='anctblQRItemDetails_PackagingMeasurementWeightQuantity' name='anctblQRItemDetails_PackagingMeasurementWeightQuantity' " _
                        & " href='javascript:ShowTree(" & Chr(34) & "QRItemDetails_PackagingMeasurementWeightQuantity" & Chr(34) & ")' " _
                        & " class='questions Bold SmallCaps'>")
            Response.Write("&nbsp;" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~51~85") & "&nbsp;")
            'Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~151"))
            Response.Write("</a></td>")
            ' -------------------------------------------------------------

            ' ---- Inspection Level --------------------------------------
            Response.Write("<td nowrap width='1%' id='exQRItemDetails_PackagingMeasurementWeightQuantity' name='exQRItemDetails_PackagingMeasurementWeightQuantity' align='right' valign='middle' class='BorderTopSilver BorderLeftWhite Bold' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~230") & "&nbsp;</td>")

            Response.Write("<td width='5%' nowrap id='exQRItemDetails_PackagingMeasurementWeightQuantity' name='exQRItemDetails_PackagingMeasurementWeightQuantity' align='left' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("&nbsp;" & dtQRItemHdr.Rows(0).Item("PKG_Me_InspectionLevelDescr"))
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Inspection Results -------------------------------------
            Response.Write("<td nowrap width='5%' id='exQRItemDetails_PackagingMeasurementWeightQuantity' name='exQRItemDetails_PackagingMeasurementWeightQuantity' align='right' valign='middle' class='BorderTopSilver BorderLeftWhite Bold' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~136") & "&nbsp;</td>")

            Response.Write("<td width='1%' nowrap id='exQRItemDetails_PackagingMeasurementWeightQuantity' name='exQRItemDetails_PackagingMeasurementWeightQuantity' align='left' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("&nbsp;" & dtQRItemHdr.Rows(0).Item("PKG_Me_InspectionResultDescr"))
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Top ---------------------------------------------------
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderRightSilver BorderTopSilver BorderLeftWhite'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~39") & "</a>&nbsp;")
            Response.Write("</td>")
            ' -------------------------------------------------------------
            Response.Write("</tr>")
            ' =======================================================================================

            ' ================= Barcode Details =====================================================
            Response.Write("<tr height='24'  name='exQRItemDetails_PackagingMeasurementWeightQuantity' id='exQRItemDetails_PackagingMeasurementWeightQuantity' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='10' class='silver'>")

            Response.Write("<table width='100%' cellspacing='0' cellpadding='2' width='100%' border='0' borderColor='silver'>")
            ' ----------- Columns Heading -------------------------------------
            Response.Write("<tr height='24'>")
            'Response.Write("<td nowrap width='6%' rowspan='2' align='center' valign='middle' class='silver BorderLeftSilver BorderRightWhite BorderTopSilver questext2 Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~232") & "&nbsp;</td>")
            Response.Write("<td nowrap width='6%' rowspan='2' align='center' valign='middle' class='silver BorderLeftSilver BorderRightWhite BorderTopSilver questext2 Bold'>&nbsp;" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~51~86") & "&nbsp;</td>")
            Response.Write("<td nowrap width='2%' rowspan='2' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver questext2 Bold'>")
            Response.Write(Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~231"), " ", "<br />") & "&nbsp;</td>")

            Dim mType = ""
            If dtQRItemDtl.Rows(0)("OPDescr").ToString() = "" OrElse dtQRItemDtl.Rows(0)("OPDescr").ToString().Substring(0, 1) = "0" Then
                mType = "inches"
            ElseIf dtQRItemDtl.Rows(0)("OPDescr").ToString().Substring(0, 1) = "1" Then
                mType = "cms"
            Else
                mType = "mm"
            End If

            Response.Write("<td nowrap width='45%' colspan='6' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver questext2 Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~54") & "&nbsp;(" & mType & ")</td>")
            Response.Write("<td nowrap width='45%' colspan='6' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver questext2 Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~233") & "&nbsp;(" & mType & ")</td>")
            Response.Write("<td nowrap width='1%' rowspan='2' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver questext2 Bold'>&nbsp;Digitals&nbsp;</td>")
            Response.Write("<td nowrap width='2%' rowspan='2' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver questext2 Bold'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~136") & "&nbsp;</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------

            ' ----------- Columns Heading -------------------------------------
            Response.Write("<tr height='24'>")

            Response.Write("<td nowrap width='8%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questext2 Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~262") & "&nbsp;</td>")
            Response.Write("<td nowrap width='8%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questext2 Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~263") & "&nbsp;</td>")
            Response.Write("<td nowrap width='8%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questext2 Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~264") & "&nbsp;</td>")
            Response.Write("<td nowrap width='8%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questext2 Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~265") & "&nbsp;</td>")
            Response.Write("<td nowrap width='8%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questext2 Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~266") & "&nbsp;</td>")
            Response.Write("<td nowrap width='8%' align='center' valign='middle' class='silver BorderRightSilver BorderTopWhite questext2 Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~102") & "&nbsp;</td>")

            Response.Write("<td nowrap width='8%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questext2 Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~262") & "&nbsp;</td>")
            Response.Write("<td nowrap width='8%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questext2 Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~263") & "&nbsp;</td>")
            Response.Write("<td nowrap width='8%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questext2 Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~264") & "&nbsp;</td>")
            Response.Write("<td nowrap width='8%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questext2 Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~265") & "&nbsp;</td>")
            Response.Write("<td nowrap width='8%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questext2 Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~266") & "&nbsp;</td>")
            Response.Write("<td nowrap width='8%' align='center' valign='middle' class='silver BorderRightSilver BorderTopWhite questext2 Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~102") & "&nbsp;</td>")

            Response.Write("</tr>")
            ' -----------------------------------------------------------------

            ' ----------- Table Data ------------------------------------------
            DisplayQRItemDetails_PackagingMeasurementRow("Pallet", DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~234"))
            DisplayQRItemDetails_PackagingMeasurementRow("Master", DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~235"))
            DisplayQRItemDetails_PackagingMeasurementRow("Inner", DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~236"))
            DisplayQRItemDetails_PackagingMeasurementRow("Unit", CommonFxn.CodeGenerationLogic.GetFieldCaption("76~51~87"))

            ' -----------------------------------------------------------------
            Response.Write("</table></td></tr>")
            ' =======================================================================================

            ' ---- Remarks ------------------------------------------------
            If Trim(dtQRItemHdr.Rows(0).Item("PKG_Me_Remark")) <> "" Then
                Response.Write("<tr id = 'exQRItemDetails_PackagingMeasurementWeightQuantity' name = 'exQRItemDetails_PackagingMeasurementWeightQuantity' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
                Response.Write("<td colspan='10' align='left' class='BorderLeftSilver BorderRightSilver BorderTop questext2 Bold'>")
                Response.Write("&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~52") & "&nbsp;</td>")
                Response.Write("</tr>")

                Response.Write("<tr id = 'exQRItemDetails_PackagingMeasurementWeightQuantity' name = 'exQRItemDetails_PackagingMeasurementWeightQuantity' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderLeftSilver'>&nbsp;</td>")
                Response.Write("<td colspan='9' align='left' class='BorderRightSilver questext2'>")
                Response.Write(Trim(dtQRItemHdr.Rows(0).Item("PKG_Me_Remark")))
                Response.Write("</td>")
                Response.Write("</tr>")
            End If
            ' -------------------------------------------------------------

            Response.Write("<td  colspan='10' nowrap align='left' class='BorderTopSilver'>&nbsp;</td>")
            Response.Write("</tr>")
            Response.Write("</table>")
        End Sub

        Private Sub DisplayQRItemDetails_PackagingMeasurementRow(ByVal sRow As String, ByVal sCaption As String)
            Dim dVal1, dVal2 As Double
            Dim strStyle As String = ""

            If Not sRow.ToLower().StartsWith("unit") Then
                If IsDBNull(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationQty")) OrElse Val(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationQty")) <= 0 Then strStyle = "style='display:none'"
            Else
                If IsDBNull(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationWt")) OrElse Val(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationWt")) <= 0 Then strStyle = "style='display:none'"
            End If

            Response.Write("<tr height='24' class='white' " & strStyle & ">")
            Response.Write("<td nowrap width='6%' align='left' valign='middle' class='BorderLeftSilver BorderRight BorderTop questext2'>&nbsp;" & sCaption & "&nbsp;</td>")

            Response.Write("<td nowrap width='2%' align='center' valign='middle' class='BorderRightSilver BorderTop questext2'>")
            If Trim(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SampleSizeDescr")) <> "" Then
                Response.Write(Trim(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SampleSizeDescr")) & "(" & Val(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SampleSizeNumVal")) & ")")
            Else
                Response.Write("&nbsp;")
            End If
            Response.Write("</td>")

            ' ==== Specifications ========================================================================================
            Response.Write("<td nowrap width='8%' align='center' valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write(Format(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationL"), "0.##"))
            Response.Write("</td>")

            Response.Write("<td nowrap width='8%' align='center' valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write(Format(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationB"), "0.##"))
            Response.Write("</td>")

            Response.Write("<td nowrap width='8%' align='center' valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write(Format(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationH"), "0.##"))
            Response.Write("</td>")

            Response.Write("<td nowrap width='8%' align='center' valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write(Format(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationWt"), "0.###"))
            Response.Write("</td>")

            Response.Write("<td nowrap width='8%' align='center' valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write(Format(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationCBM"), "0.###"))
            Response.Write("</td>")

            Response.Write("<td nowrap width='8%' align='center' valign='middle' class='BorderRightSilver BorderTop questext2'>")
            If sRow.ToLower().StartsWith("unit") Then
                Response.Write("&nbsp;")
            Else
                Response.Write(Format(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationQty"), "0"))
            End If
            Response.Write("</td>")
            ' ----=--------------------------------------------------------
            ' ============================================================================================================

            ' ==== Findings ==============================================================================================
            ' ---- Dimension Length ---------------------------------------
            dVal1 = dVal2 = 0 : strStyle = ""
            If Not IsDBNull(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationL")) Then dVal1 = Convert.ToDouble(Format(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationL"), "0.##"))
            dVal2 = Convert.ToDouble(Format(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_FindingL"), "0.##"))
            If dVal1 <> 0 And (dVal2 = 0 Or dVal2 <> dVal1) And Not IsDBNull(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationL")) Then strStyle = "style='border:1px solid red'"

            Response.Write("<td nowrap width='8%' align='center' valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write("<div " & strStyle & ">")
            Response.Write(Format(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_FindingL"), "0.##"))
            Response.Write("</div>")
            Response.Write("</td>")
            ' ----=--------------------------------------------------------

            ' ---- Dimension Breadth --------------------------------------
            dVal1 = dVal2 = 0 : strStyle = ""
            If Not IsDBNull(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationB")) Then dVal1 = Convert.ToDouble(Format(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationB"), "0.##"))
            dVal2 = Convert.ToDouble(Format(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_FindingB"), "0.##"))
            If dVal1 <> 0 And (dVal2 = 0 Or dVal2 <> dVal1) And Not IsDBNull(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationB")) Then strStyle = "style='border:1px solid red'"

            Response.Write("<td nowrap width='8%' align='center' valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write("<div " & strStyle & ">")
            Response.Write(Format(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_FindingB"), "0.##"))
            Response.Write("</div>")
            Response.Write("</td>")
            ' ----=--------------------------------------------------------

            ' ---- Dimension Height ---------------------------------------
            dVal1 = dVal2 = 0 : strStyle = ""
            If Not IsDBNull(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationH")) Then dVal1 = Convert.ToDouble(Format(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationH"), "0.##"))
            dVal2 = Convert.ToDouble(Format(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_FindingH"), "0.##"))
            If dVal1 <> 0 And (dVal2 = 0 Or dVal2 <> dVal1) And Not IsDBNull(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationH")) Then strStyle = "style='border:1px solid red'"

            Response.Write("<td nowrap width='8%' align='center' valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write("<div " & strStyle & ">")
            Response.Write(Format(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_FindingH"), "0.##"))
            Response.Write("</div>")
            Response.Write("</td>")
            ' ----=--------------------------------------------------------

            ' ---- Weight -------------------------------------------------
            dVal1 = dVal2 = 0 : strStyle = ""
            If Not IsDBNull(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationWt")) Then dVal1 = Convert.ToDouble(Format(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationWt"), "0.###"))
            dVal2 = Convert.ToDouble(Format(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_FindingWt"), "0.###"))
            If dVal1 <> 0 And (dVal2 = 0 Or dVal2 <> dVal1) And Not IsDBNull(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationWt")) Then strStyle = "style='border:1px solid red'"

            Response.Write("<td nowrap width='8%' align='center' valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write("<div " & strStyle & ">")
            Response.Write(Format(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_FindingWt"), "0.###"))
            Response.Write("</div>")
            Response.Write("</td>")
            ' ----=--------------------------------------------------------

            ' ---- CBM ----------------------------------------------------
            dVal1 = dVal2 = 0 : strStyle = ""
            If Not IsDBNull(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationCBM")) Then dVal1 = Convert.ToDouble(Format(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationCBM"), "0.###"))
            dVal2 = Convert.ToDouble(Format(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_FindingCBM"), "0.###"))
            If dVal1 <> 0 And (dVal2 = 0 Or dVal2 <> dVal1) And Not IsDBNull(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationCBM")) Then strStyle = "style='border:1px solid red'"

            Response.Write("<td nowrap width='8%' align='center' valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write("<div " & strStyle & ">")
            Response.Write(Format(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_FindingCBM"), "0.###"))
            Response.Write("</div>")
            Response.Write("</td>")
            ' ----=--------------------------------------------------------

            ' ---- Quantity -----------------------------------------------
            Response.Write("<td nowrap width='8%' align='center' valign='middle' class='BorderRightSilver BorderTop questext2'>")
            If sRow.ToLower().StartsWith("unit") Then
                Response.Write("&nbsp;")
            Else
                dVal1 = dVal2 = 0 : strStyle = ""
                If Not IsDBNull(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationQty")) Then dVal1 = dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationQty")
                dVal2 = dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_FindingQty")
                If dVal1 <> 0 And (dVal2 = 0 Or dVal2 <> dVal1) And Not IsDBNull(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationQty")) Then strStyle = "style='border:1px solid red'"
                Response.Write("<div " & strStyle & ">")
                Response.Write(Format(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_FindingQty"), "0"))
                Response.Write("</div>")
            End If
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' -- Digitals -------------------------------------------------
            Response.Write("<td nowrap width='2%' align='center' valign='middle' class='BorderRightSilver BorderTop questext2'>")
            If dtQRItemHdr.Rows(0)("PKG_Me_" & sRow & "_Digitals") <> "" Then
                Response.Write("<a title='Show Images' class='AncHomePage' href=javascript:OpenImageBox('PACKINGMEASUREMENT','" + sRow & "_" & strQRPOItemHdrID + "')>" & Split(dtQRItemHdr.Rows(0)("PKG_Me_" & sRow & "_Digitals"), ",").Length & "</a>&nbsp;")
            End If
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ============================================================================================================

            Response.Write("<td nowrap width='2%' align='center' valign='middle' class='BorderRightSilver BorderTop questext2'>")
            Response.Write(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_InspectionResultDescr"))
            Response.Write("</td>")
            Response.Write("</tr>")
        End Sub

#End Region

#Region " Barcodes "
        Public Sub DisplayQRItemDetails_Barcodes()
            If Not blnBarcodes Then Return
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "QRItemDetails_Barcodes")

            ' ================= Table Caption =======================================================
            Response.Write("<table name='exHdrQRItemDetails_Barcodes' id='exHdrQRItemDetails_Barcodes' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            ' ---- Collapse Icon -----------------------------------------
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "QRItemDetails_Barcodes" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgQRItemDetails_Barcodes' id='exImgQRItemDetails_Barcodes' />")
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Caption -----------------------------------------------
            Response.Write("<td nowrap colspan='4' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='anctblQRItemDetails_Barcodes' name='anctblQRItemDetails_Barcodes' " _
                        & " href='javascript:ShowTree(" & Chr(34) & "QRItemDetails_Barcodes" & Chr(34) & ")' " _
                        & " class='questions Bold SmallCaps'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~152"))
            Response.Write("</a></td>")
            ' -------------------------------------------------------------

            ' ---- Inspection Level --------------------------------------
            Response.Write("<td nowrap width='1%' id='exQRItemDetails_Barcodes' name='exQRItemDetails_Barcodes' align='right' valign='middle' class='BorderTopSilver BorderLeftWhite Bold' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~230") & "&nbsp;</td>")

            Response.Write("<td width='5%' nowrap id='exQRItemDetails_Barcodes' name='exQRItemDetails_Barcodes' align='left' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("&nbsp;" & dtQRItemHdr.Rows(0).Item("Barcode_InspectionLevelDescr"))
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Inspection Results -------------------------------------
            Response.Write("<td nowrap width='1%' id='exQRItemDetails_Barcodes' name='exQRItemDetails_Barcodes' align='right' valign='middle' class='BorderTopSilver BorderLeftWhite Bold' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~136") & "&nbsp;</td>")

            Response.Write("<td width='5%' nowrap id='exQRItemDetails_Barcodes' name='exQRItemDetails_Barcodes' align='left' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("&nbsp;" & dtQRItemHdr.Rows(0).Item("Barcode_InspectionResultDescr"))
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Top ---------------------------------------------------
            Response.Write("<td nowrap width='1%' nowrap align='right' valign='middle' class='BorderRightSilver BorderTopSilver BorderLeftWhite'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~39") & "</a>&nbsp;")
            Response.Write("</td>")
            ' -------------------------------------------------------------
            Response.Write("</tr>")
            ' =======================================================================================

            ' ================= Barcode Details =====================================================
            Response.Write("<tr height='24'  name='exQRItemDetails_Barcodes' id='exQRItemDetails_Barcodes' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='10' class='silver'>")

            Response.Write("<table width='100%' cellspacing='0' cellpadding='2' width='100%' border='0' borderColor='silver'>")
            ' ----------- Columns Heading -------------------------------------
            Response.Write("<tr height='24'>")
            ' Response.Write("<td nowrap width='6%' align='center' valign='middle' class='silver BorderLeftSilver BorderRightWhite BorderTopSilver questext2 Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~232") & "&nbsp;</td>")
            Response.Write("<td nowrap width='6%' align='center' valign='middle' class='silver BorderLeftSilver BorderRightWhite BorderTopSilver questext2 Bold'>&nbsp;" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~51~86") & "&nbsp;</td>")
            Response.Write("<td nowrap width='2%' align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver questext2 Bold'>")
            Response.Write(Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~231"), " ", "<br />") & "&nbsp;</td>")

            Response.Write("<td nowrap width='30%' align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver questext2 Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~54") & "&nbsp;</td>")
            Response.Write("<td nowrap width='30%' align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver questext2 Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~239") & "&nbsp;</td>")
            Response.Write("<td nowrap width='30%' align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver questext2 Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~240") & "&nbsp;</td>")

            Response.Write("<td nowrap width='2%' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver questext2 Bold'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~136") & "&nbsp;</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------

            ' ----------- Table Data ------------------------------------------
            DisplayQRItemDetails_BarcodesRow("Pallet", DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~234"))
            DisplayQRItemDetails_BarcodesRow("Master", DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~235"))
            DisplayQRItemDetails_BarcodesRow("Inner", DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~236"))
            ' DisplayQRItemDetails_BarcodesRow("Unit", DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~237"))
            DisplayQRItemDetails_BarcodesRow("Unit", CommonFxn.CodeGenerationLogic.GetFieldCaption("76~51~87"))
            ' -----------------------------------------------------------------
            Response.Write("</table></td></tr>")
            ' =======================================================================================

            ' ---- Remarks ------------------------------------------------
            If (Trim(dtQRItemHdr.Rows(0).Item("Barcode_Remark")) <> "") Then
                Response.Write("<tr id = 'exQRItemDetails_Barcodes' name = 'exQRItemDetails_Barcodes' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
                Response.Write("<td colspan='10' align='left' class='BorderLeftSilver BorderRightSilver BorderTop questext2 Bold'>")
                Response.Write("&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~52") & "&nbsp;</td>")
                Response.Write("</tr>")

                Response.Write("<tr id = 'exQRItemDetails_Barcodes' name = 'exQRItemDetails_Barcodes' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderLeftSilver'>&nbsp;</td>")
                Response.Write("<td colspan='9' align='left' class='BorderRightSilver questext2'>")
                Response.Write(Trim(dtQRItemHdr.Rows(0).Item("Barcode_Remark")))
                Response.Write("</td>")
                Response.Write("</tr>")
            End If

            ' -------------------------------------------------------------

            Response.Write("<td  colspan='10' nowrap align='left' class='BorderTopSilver'>&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("</table>")
        End Sub

        Private Sub DisplayQRItemDetails_BarcodesRow(ByVal sRow As String, ByVal sCaption As String)
            Dim strValue1, strValue2, strStyle As String

            strStyle = "" : strValue1 = ""
            If Not sRow.ToLower().StartsWith("unit") Then
                If IsDBNull(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationQty")) OrElse Val(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationQty")) <= 0 Then strStyle = "style='display:none'"
            End If

            ' ---- Barcode Of --------------------------------------------
            Response.Write("<tr height='24' class='white' " & strStyle & ">")
            Response.Write("<td nowrap width='6%' align='left' valign='middle' class='BorderLeftSilver BorderRight BorderTop questext2'>&nbsp;" & sCaption & "&nbsp;</td>")
            ' -------------------------------------------------------------

            ' ---- Sample Size Code --------------------------------------
            Response.Write("<td nowrap width='2%' align='center' valign='middle' class='BorderRight BorderTop questext2'>")
            If Trim(dtQRItemHdr.Rows(0).Item("Barcode_" & sRow & "_SampleSizeDescr")) <> "" Then
                Response.Write(Trim(dtQRItemHdr.Rows(0).Item("Barcode_" & sRow & "_SampleSizeDescr")) & "(" & Val(dtQRItemHdr.Rows(0).Item("Barcode_" & sRow & "_SampleSizeNumVal")) & ")")
            Else
                Response.Write("&nbsp;")
            End If
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Specificstion as per PO -------------------------------
            Response.Write("<td nowrap width='30%' align='center' valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write(dtQRItemHdr.Rows(0).Item("Barcode_" & sRow & "_Specification"))
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Visual Barcode ----------------------------------------
            strValue1 = "" : strValue2 = "" : strStyle = ""
            strValue1 = dtQRItemHdr.Rows(0).Item("Barcode_" & sRow & "_Specification")
            strValue2 = dtQRItemHdr.Rows(0).Item("Barcode_" & sRow & "_Visual")
            If Trim(strValue1) <> "" And (Trim(strValue2) = "" Or Trim(strValue2) <> Trim(strValue1)) Then strStyle = "style='border:1px solid red'"
            Response.Write("<td nowrap width='30%' align='center' valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write("<div " & strStyle & ">")
            Response.Write(dtQRItemHdr.Rows(0).Item("Barcode_" & sRow & "_Visual"))
            Response.Write("</div>")
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Scanned Barcode ---------------------------------------
            strValue1 = "" : strValue2 = "" : strStyle = ""
            strValue1 = dtQRItemHdr.Rows(0).Item("Barcode_" & sRow & "_Specification")
            strValue2 = dtQRItemHdr.Rows(0).Item("Barcode_" & sRow & "_Scan")
            If Trim(strValue1) <> "" And (Trim(strValue2) = "" Or Trim(strValue2) <> Trim(strValue1)) Then strStyle = "style='border:1px solid red'"
            Response.Write("<td nowrap width='30%' align='center' valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write("<div " & strStyle & ">")
            Response.Write(dtQRItemHdr.Rows(0).Item("Barcode_" & sRow & "_Scan"))
            Response.Write("</div>")
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Inspection Result -------------------------------------
            Response.Write("<td nowrap width='2%' align='center' valign='middle' class='BorderRightSilver BorderTop questext2'>")
            Response.Write(dtQRItemHdr.Rows(0).Item("Barcode_" & sRow & "_InspectionResultDescr"))
            Response.Write("</td>")
            Response.Write("</tr>")
            ' -------------------------------------------------------------
        End Sub
#End Region

#Region " On-Site Test "
        Private Sub LoadQRItemDetails_OnSiteTest()
            If intOnSiteTest = 7 Then Return
            ' -- Build Query ---------------------------------------------------
            strQry = " SELECT QRDtl.pRowID, QRDtl.OnSiteTestID, ISNULL(gTest.MainDescr,'') As OnSiteTestDs, ISNULL(QRDtl.InspectionLevelID,'" & Trim(sDefaultInspLevel) & "') As InspectionLevelID, " & _
                "       ISNULL(QRDtl.SampleSizeID,'" & Trim(sDefaultSampleSize) & "') As SampleSizeID, ISNULL(QRDtl.SampleSizeValue,0) As SampleSizeIDValue, ISNULL(QRDtl.InspectionResultID,'') As InspectionResultID, " & _
                "       1 As recEnable, 0 As recDirty " & _
                " FROM QRPOItemDtl_OnSite_Test QRDtl " & _
                " INNER JOIN QRFeedbackhdr QRHdr on QRHdr.pRowID = QRDtl.QRHdrID " & _
                "   LEFT JOIN GenMst gTest on gTest.pGenRowID = QRDtl.OnSiteTestID " & _
                " WHERE QRDtl.QRPOItemHdrID = '" & Trim(strQRPOItemHdrID) & "' " & _
                " ORDER BY QRDtl.pRowID "
            ' ------------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            If IsNothing(DataSet) OrElse DataSet.Tables.Count < 1 Then intOnSiteTest = 7 : Return
            dtOnSiteMeasurement = DataSet.Tables(0)
            If dtOnSiteMeasurement.Rows.Count < 1 Then intOnSiteTest = 7
            'If intOnSiteTest = 1 AndAlso dtOnSiteMeasurement.Rows.Count < 1 Then intOnSiteTest = 7
        End Sub

        Public Sub DisplayQRItemDetails_OnSiteTest()
            If IsNothing(dtOnSiteMeasurement) OrElse intOnSiteTest = 7 Then Return

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "QRItemDetails_On_Site")

            ' ================= Table Caption =======================================================
            Response.Write("<table name='exHdrQRItemDetails_On_Site' id='exHdrQRItemDetails_On_Site' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "QRItemDetails_On_Site" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgQRItemDetails_On_Site' id='exImgQRItemDetails_On_Site' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='5' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='anctblQRItemDetails_On_Site' name='anctblQRItemDetails_On_Site' " _
                        & " href='javascript:ShowTree(" & Chr(34) & "QRItemDetails_On_Site" & Chr(34) & ")' " _
                        & " class='questions Bold SmallCaps'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~155"))
            If Not IsNothing(dtOnSiteMeasurement) Then If dtOnSiteMeasurement.Rows.Count > 0 Then Response.Write(" [" & Format(dtOnSiteMeasurement.Rows.Count, "##,##0") & "]")
            Response.Write("</a>")
            Response.Write("</td>")

            ' ---- Applicable ---------------------------------------------
            Response.Write("<td nowrap width='1%' id='exQRItemDetails_On_Site' name='exQRItemDetails_On_Site' align='right' valign='middle' class='BorderTopSilver' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("&nbsp;<input type='checkbox' id='chkOnSiteTest_IsApplicable' name='chkOnSiteTest_IsApplicable' value='1' " & IIf(Val(dtQRItemHdr.Rows(0).Item("OnSiteTest_IsApplicable")) > 0, "checked", "") & " style='visibility:hidden;' />")
            Response.Write("&nbsp;</td>")
            ' -------------------------------------------------------------

            ' ---- Inspection Results -------------------------------------
            Response.Write("<td nowrap width='1%' id='exQRItemDetails_On_Site' name='exQRItemDetails_On_Site' align='right' valign='middle' class='BorderTopSilver BorderLeftWhite Bold' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~136") & "&nbsp;</td>")

            Response.Write("<td width='5%' nowrap id='exQRItemDetails_On_Site' name='exQRItemDetails_On_Site' align='left' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("&nbsp;" & Trim(dtQRItemHdr.Rows(0).Item("OnSiteTest_InspectionResultDescr")))
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Top ---------------------------------------------------
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderRightSilver BorderTopSilver BorderLeftWhite'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~39") & "</a>&nbsp;")
            Response.Write("</td>")
            ' -------------------------------------------------------------
            Response.Write("</tr>")
            ' =======================================================================================

            ' ================= On Site Test Tables =================================================
            Response.Write("<tr id = 'exQRItemDetails_On_Site' name = 'exQRItemDetails_On_Site' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td colspan='10' class='silver'>")

            Response.Write("<table  cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<td colspan='6' class='BorderLeftSilver BorderRightSilver'>")
            Response.Write("<table id='InspectionReportEntryOnSite_Table' name='InspectionReportEntryOnSite_Table' width='100%' cellspacing='0' cellpadding='2' width='100%' border='0' borderColor='silver'></table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")

            Response.Write("</td>")
            Response.Write("</tr>")
            '==============End On Site Test Table===================================================

            ' ---- Remarks ------------------------------------------------
            If (Trim(dtQRItemHdr.Rows(0).Item("OnSiteTest_Remark")) <> "") Then
                Response.Write("<tr id = 'exQRItemDetails_On_Site' name = 'exQRItemDetails_On_Site' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
                Response.Write("<td colspan='10' align='left' class='BorderLeftSilver BorderRightSilver questext2 Bold'>")
                Response.Write("&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~52") & "&nbsp;</td>")
                Response.Write("</tr>")

                Response.Write("<tr id = 'exQRItemDetails_On_Site' name = 'exQRItemDetails_On_Site' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderLeftSilver'>&nbsp;</td>")
                Response.Write("<td colspan='9' align='left' class='BorderRightSilver questext2'>")
                Response.Write(Trim(dtQRItemHdr.Rows(0).Item("OnSiteTest_Remark")))
                Response.Write("</td>")
                Response.Write("</tr>")
            End If
            ' -------------------------------------------------------------

            Response.Write("<tr>")
            Response.Write("<td colspan='10' nowrap align='left' class='BorderTopSilver'>&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("</table>")
        End Sub

        Private Function BuildJScript_QRItemDetails_OnSiteTest() As System.Text.StringBuilder
            Dim scScript As New System.Text.StringBuilder
            Dim strSomeScript, strRowText As String

            Page.ClientScript.RegisterClientScriptInclude("InspectionReportEntryOnSiteTest_JS", "Scripts/InspectionReportEntry_OnSiteTest.js")
            strSomeScript = ""

            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~53")
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~33")
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~231")
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~136")
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~33")
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~19")
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~270")

            ' ---------- Set Variables --------------------------------------------------------------------
            strSomeScript &= "InspectionReportEntryOnSite_setVars(" & intMode & ", " & CommonFxn.User.ScreenType & ", '" & Trim(sDefaultSampleSize) & "', " & IIf(blnSampleSizeCode, 1, 0) & ", '" & Trim(sDefaultInspLevel) & "', InspectionLevelArray, SampleSizeIDArray, InspectionResultArray);" & vbNewLine
            ' ---------------------------------------------------------------------------------------------

            ' ---------- Display Rows ---------------------------------------------------------------------
            If intOnSiteTest = 0 AndAlso dtOnSiteMeasurement IsNot Nothing AndAlso dtOnSiteMeasurement.Rows.Count > 0 Then
                For intLoop = 0 To dtOnSiteMeasurement.Rows.Count - 1
                    strRowText = Trim(dtOnSiteMeasurement.Rows(intLoop).Item("OnSiteTestID")) _
                        & "|" & Replace(Trim(dtOnSiteMeasurement.Rows(intLoop).Item("OnSiteTestDs")), "'", "&#39;") _
                        & "|" & Trim(dtOnSiteMeasurement.Rows(intLoop).Item("InspectionLevelID")) _
                        & "|" & Trim(dtOnSiteMeasurement.Rows(intLoop).Item("SampleSizeID")) _
                        & "|" & Val(dtOnSiteMeasurement.Rows(intLoop).Item("SampleSizeIDValue")) _
                        & "|" & Trim(dtOnSiteMeasurement.Rows(intLoop).Item("InspectionResultID")) _
                        & "|0"

                    strSomeScript &= "InspectionReportEntryOnSite_addItem('" & strRowText & "', '" & Trim(dtOnSiteMeasurement.Rows(intLoop).Item("pRowID")) & "');" & vbNewLine
                Next
            End If
            ' ---------------------------------------------------------------------------------------------

            ' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "InspectionReportEntryOnSite_SetIndex(InspectionReportEntryOnSite_Heading_Rows);" & vbNewLine
            ' ---------------------------------------------------------------------------------------------

            ' ---------- Apllicable -----------------------------------------------------------------------
            strSomeScript &= "function OnSiteTestApplicable(IsLabel){ " & vbNewLine
            strSomeScript &= "  var bVal, sVal;" & vbNewLine
            strSomeScript &= "  SetCheckBoxByID('chkOnSiteTest_IsApplicable', '', IsLabel); " & vbNewLine
            strSomeScript &= "  bVal = (!GetValueByID('chkOnSiteTest_IsApplicable','chk')); " & vbNewLine
            strSomeScript &= "  SetAttributeByID('cboOnSiteTest_InspectionResultID', '', 'disabled', bVal); " & vbNewLine
            strSomeScript &= "  SetAttributeByID('InspectionReportEntryOnSite_Table', '', 'disabled', bVal); " & vbNewLine
            strSomeScript &= "  SetAttributeByID('txtOnSiteTest_Remark', '', 'disabled', bVal); " & vbNewLine
            strSomeScript &= "  SetAttributeByID('spn_InspectionReportEntryOnSiteAdd', '', 'visibility', ((bVal)?'hidden':''));" & vbNewLine
            strSomeScript &= "} " & vbNewLine
            strSomeScript &= " OnSiteTestApplicable(false); " & vbNewLine
            ' ---------------------------------------------------------------------------------------------

            scScript.Append(strSomeScript)
            Return scScript
        End Function
#End Region

#Region " Workmanship - Visual Inspection - DCL - Defect Checklist "
        Private Sub LoadQRItemDetails_Workmanship()
            If intWorkmanship = 7 Then Return
            Dim iValue As Integer

            iValue = Val(FrontObject.RetrieveInfo("QRAuditBatchDetails", "QRPOItemHdrID = '" & Trim(strQRPOItemHdrID) & "'", "COUNT(*)"))

            ' *********************** Load All Applicable Defect Points *****************************
            '----- Saved Defect Points ----------------------------------------
            strQry = "   SELECT ISNULL(QRDtl.pRowID,'') As pRowID, " & _
                "       ISNULL(DM.pRowID,'') As DefectID, ISNULL(DM.Code,'') As DefectCode, ISNULL(DM.DefectName,ISNULL(QRDtl.DefectName,'')) As DefectName, " & _
                "       ISNULL(DM.DCLTypeID,ISNULL(QRDtl.DCLTypeID,'')) As DCLTypeID, ISNULL(gdDCLType.MainDescr,'[General]') As DCLTypeDs, " & _
                "       ISNULL(gdDCLType.numVal1,0) As DCLTypeSeq, ISNULL(QRDtl.DefectComments,'') As DefectComments, " & _
                " " & _
                "       ISNULL(QRDtl.CriticalDefect,0) As CriticalDefect, ISNULL(QRDtl.MajorDefect,0) As MajorDefect, ISNULL(QRDtl.MinorDefect,0) As MinorDefect, " & _
                "       (ISNULL(QRDtl.CriticalDefect,0)+ISNULL(QRDtl.MajorDefect,0)+ISNULL(QRDtl.MinorDefect,0)) As TotalDefects, " & _
                " " & _
                "       ISNULL(QRDtl.CriticalType, DM.ChkCritical) As CriticalType, ISNULL(QRDtl.MajorType, DM.ChkMajor) As MajorType, ISNULL(QRDtl.MinorType, DM.ChkMinor) As MinorType, " & _
                "  " & _
                "      ISNULL(QRDtl.SampleRqstCriticalRowID,'') As SampleRqstCriticalRowID, CONVERT(varchar(10), '') As POItemHdrCriticalRowID, " & _
                "       CONVERT(varchar(MAX), '') As DefectMessage, ISNULL(QRDtl.Digitals,'') As Digitals, 0 As recDirty, 0 As RemoveFlag " & _
                "   FROM QRAuditBatchDetails QRDtl " & _
                "   LEFT JOIN DefectMaster DM on DM.pRowID = QRDtl.DefectID " & _
                "   LEFT JOIN GenMst gdDCLType on gdDCLType.pGenRowID = ISNULL(DM.DCLTypeID,QRDtl.DCLTypeID) " & _
                "   WHERE QRDtl.QRPOItemHdrID = '" & Trim(strQRPOItemHdrID) & "' " & _
                "       AND QRDtl.SampleRqstCriticalRowID IS NULL AND QRDtl.POItemHdrCriticalRowID IS NULL "
            '------------------------------------------------------------------

            '----- Load From Defect Master ------------------------------------
            If intDefectListType = 2 Then
                strQry &= "                     UNION                   " & _
                   " Select  CONVERT(varchar(10),'') As pRowID, CONVERT(varchar(10),ISNULL(DM.pRowID,'')) As DefectID, " & _
                   "       ISNULL(DM.Code,'') As DefectCode, ISNULL(DM.DefectName,'') As DefectName, " & _
                   "       ISNULL(DM.DCLTypeID,'') As DCLTypeID, ISNULL(gdDCLType.MainDescr,'[General]') As DCLTypeDs, " & _
                   "       ISNULL(gdDCLType.numVal1,0) As DCLTypeSeq, '' As DefectComments, " & _
                   " " & _
                   "   0 As CriticalDefect, 0 As MajorDefect, 0 As MinorDefect, 0 As TotalDefects, " & _
                   " " & _
                   "   ISNULL(DM.ChkCritical, 0) As CriticalType, ISNULL(DM.ChkMajor, 0) As MajorType, ISNULL(DM.ChkMinor,0) As MinorType, " & _
                   "   " & _
                   "  CONVERT(varchar(10), '') As SampleRqstCriticalRowID, CONVERT(varchar(10), '') As POItemHdrCriticalRowID, " & _
                   "  CONVERT(varchar(MAX), '') As DefectMessage, '' As Digitals, 0 As recDirty, 0 As RemoveFlag " & _
                   " FROM DefectMaster DM " & _
                   " LEFT JOIN GenMst gdDCLType on gdDCLType.pGenRowID = DM.DCLTypeID " & _
                   " WHERE DM.recEnable = 1 "

                '' Applicable for Inspection Stage
                strQry &= " And (CONVERT(BIGINT,Substring(DM.InspectionStage,1,12)) < 1 " & _
                    " OR CONVERT(BIGINT,Substring(DM.InspectionStage," & Val(Mid(Trim(dtHdr.Rows(0).Item("ActivityID")), 5, 6)) & ",1)) > 0) "

                '' Applicable for the Product
                strQry &= " And DM.pRowID in (Select DAM.DefectID From DefectApplicableMatrix DAM " & _
                    "                               Where (DAM.DefectID = DM.pRowID And DAM.recEnable = 1) " & _
                    "                                   And DAM.CategoryID = '" & Trim(dtQRItemHdr.Rows(0).Item("ProdCatgID")) & "'  " & _
                    "	                                And ISNULL(DAM.SubCategoryID,'NULL') in ('NULL', '" & Trim(dtQRItemHdr.Rows(0).Item("ProdSubCatgID")) & "')  " & _
                    "	                                And ISNULL(DAM.ProductID,'NULL') in ('NULL', '" & Trim(dtQRItemHdr.Rows(0).Item("ProdID")) & "') " & _
                    "                       )  "

                '' Not Already in this Report
                strQry &= " And DM.pRowID NOT in (Select QRDtl.DefectID From QRAuditBatchDetails QRDtl " & _
                    "                               WHERE QRDtl.DefectID = DM.pRowID AND ISNULL(QRDtl.DefectID,'') <> '' " & _
                    "                               AND QRDtl.QRPOItemHdrID = '" & Trim(strQRPOItemHdrID) & "' " & _
                    "                       )  "
            End If
            '------------------------------------------------------------------

            ''----- Load Sampling Inspection Instructions ----------------------
            'strQry &= "                     UNION                   " & _
            '    " SELECT ISNULL(QRDtl.pRowID,'') As pRowID, CONVERT(varchar(10), '') As DefectID, 'SR' As DefectCode, " & _
            '    "       ISNULL(QDT.DefectDescr, ISNULL(QRDtl.DefectName,'')) As DefectName, " & _
            '    "       '' As DCLTypeID,  '[" & Replace(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01")), "'", "''") & "]' As DCLTypeDs, " & _
            '    "       -2 As DCLTypeSeq, ISNULL(QRDtl.DefectComments,'') As DefectComments, " & _
            '    " " & _
            '    "   ISNULL(QRDtl.CriticalDefect,0) As CriticalDefect, ISNULL(QRDtl.MajorDefect,0) As MajorDefect, ISNULL(QRDtl.MinorDefect,0) As MinorDefect, " & _
            '    "   (ISNULL(QRDtl.CriticalDefect,0)+ISNULL(QRDtl.MajorDefect,0)+ISNULL(QRDtl.MinorDefect,0)) As TotalDefects, " & _
            '    "   " & _
            '    "   QDT.IsCritical As CriticalType, QDT.IsMajor As MajorType, QDT.IsMinor As MinorType, " & _
            '    "   " & _
            '    "   CONVERT(varchar(10), ISNULL(QDT.pRowID,'')) As SampleRqstCriticalRowID, CONVERT(varchar(10), ISNULL(QRDtl.POItemHdrCriticalRowID,'')) As POItemHdrCriticalRowID, " & _
            '    "   CONVERT(varchar(MAX), '') As DefectMessage, '' As Digitals, 0 As recDirty, 0 As RemoveFlag" & _
            '  " FROM SampleRqstCritical QDT " & _
            '  " " & IIf(intMode > 0, "LEFT", "INNER") & " JOIN QRAuditBatchDetails QRDtl On QRDtl.SampleRqstCriticalRowID = QDT.pRowID " & _
            '  "             AND QRDtl.QRPOItemHdrID = '" & Trim(strQRPOItemHdrID) & "' AND ISNULL(QRDtl.DefectID,'') = '' " & _
            '  " WHERE QDT.SRID = '" & Trim(dtQRItemDtl.Rows(0).Item("SampleRqstHdrlRowID")) & "'"
            'strQry &= " AND ISNULL(QDT.ActivityID,'') = '" & Trim(dtHdr.Rows(0).Item("ActivityID")) & "' "
            ''------------------------------------------------------------------

            ''----- Load Purchase Order Inspection Instructions ----------------
            'strQry &= "                     UNION                   " & _
            '        " SELECT ISNULL(QRDtl.pRowID,'') As pRowID, CONVERT(varchar(10), '') As DefectID, '" & Replace(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~02")), "'", "''") & "' As DefectCode, " & _
            '        "       ISNULL(QDT.DefectDescr, ISNULL(QRDtl.DefectName,'')) As DefectName, " & _
            '        "       '' As DCLTypeID,  '[" & Replace(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~01")), "'", "''") & "]' As DCLTypeDs, " & _
            '        "       -2 As DCLTypeSeq, ISNULL(QRDtl.DefectComments,'') As DefectComments, " & _
            '        " " & _
            '        "   ISNULL(QRDtl.CriticalDefect,0) As CriticalDefect, ISNULL(QRDtl.MajorDefect,0) As MajorDefect, ISNULL(QRDtl.MinorDefect,0) As MinorDefect, " & _
            '        "   (ISNULL(QRDtl.CriticalDefect,0)+ISNULL(QRDtl.MajorDefect,0)+ISNULL(QRDtl.MinorDefect,0)) As TotalDefects, " & _
            '        "   " & _
            '        "   QDT.IsCritical As CriticalType, QDT.IsMajor As MajorType, QDT.IsMinor As MinorType, " & _
            '        "   " & _
            '        "   CONVERT(varchar(10), ISNULL(QRDtl.SampleRqstCriticalRowID,'')) As SampleRqstCriticalRowID, CONVERT(varchar(10), ISNULL(QDT.pRowID,'')) As POItemHdrCriticalRowID, " & _
            '        "   CONVERT(varchar(MAX), '') As DefectMessage, '' As Digitals, 0 As recDirty, 0 As RemoveFlag" & _
            '      " FROM POItemHdrCritical QDT " & _
            '       " " & IIf(intMode > 0, "LEFT", "INNER") & " JOIN QRAuditBatchDetails QRDtl On QRDtl.POItemHdrCriticalRowID = QDT.pRowID " & _
            '      "             AND QRDtl.QRPOItemHdrID = '" & Trim(strQRPOItemHdrID) & "'  " & _
            '      " 	        AND ISNULL(QRDtl.DefectID,'') = '' " & _
            '      " INNER JOIN POItemDtl on POItemDtl.POItemHdrID = QDT.POItemHdrID  " & _
            '      " INNER JOIN QRPOItemDtl QRItemDtl on QRItemDtl.POItemDtlRowID = POItemDtl.pRowID " & _
            '      " WHERE QRItemDtl.QRPOItemHdrID = '" & Trim(strQRPOItemHdrID) & "' "
            'strQry &= " AND ISNULL(QDT.ActivityID,'') = '" & Trim(dtHdr.Rows(0).Item("ActivityID")) & "' "
            ''------------------------------------------------------------------

            '----- Load Purchase Order Inspection Instructions ----------------
            If Not Page.IsPostBack AndAlso iValue < 1 Then
                strQry &= "                     UNION                   " & _
                    " SELECT '' As pRowID, CONVERT(varchar(10), '') As DefectID, '" & Replace(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~02")), "'", "''") & "' As DefectCode, " & _
                    "       ISNULL(QDT.DefectDescr, '') As DefectName, " & _
                    "       '' As DCLTypeID,  '[" & Replace(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~01")), "'", "''") & "]' As DCLTypeDs, " & _
                    "       -2 As DCLTypeSeq, '' As DefectComments, " & _
                    " " & _
                    "   0 As CriticalDefect, 0 As MajorDefect, 0 As MinorDefect, 0 As TotalDefects, " & _
                    "   " & _
                    "   QDT.IsCritical As CriticalType, QDT.IsMajor As MajorType, QDT.IsMinor As MinorType, " & _
                    "   " & _
                    "   CONVERT(varchar(10), '') As SampleRqstCriticalRowID, CONVERT(varchar(10), '') As POItemHdrCriticalRowID, " & _
                    "   CONVERT(varchar(MAX), '') As DefectMessage, '' As Digitals, 0 As recDirty, 0 As RemoveFlag" & _
                  " FROM POItemHdrCritical QDT " & _
                  " INNER JOIN POItemDtl on POItemDtl.POItemHdrID = QDT.POItemHdrID  " & _
                  " INNER JOIN QRPOItemDtl QRItemDtl on QRItemDtl.POItemDtlRowID = POItemDtl.pRowID " & _
                  " WHERE QRItemDtl.QRPOItemHdrID = '" & Trim(strQRPOItemHdrID) & "' "
                strQry &= " AND ISNULL(QDT.ActivityID,'') = '" & Trim(dtHdr.Rows(0).Item("ActivityID")) & "' "
                strQry &= " GROUP BY ISNULL(QDT.DefectDescr, ''), QDT.IsCritical, QDT.IsMajor, QDT.IsMinor "
            End If
            '------------------------------------------------------------------
            strQry &= " Order by DCLTypeSeq, DCLTypeDs, DefectName, DefectCode, pRowID "

            ' ============================================================================================

            DataSet = CommonFxn.GetData(strQry)
            If IsNothing(DataSet) OrElse DataSet.Tables.Count < 1 Then
                intWorkmanship = 7 : Return
            End If
            dtDefects = DataSet.Tables(0)
            If IsNothing(dtDefects) OrElse dtDefects.Rows.Count < 1 Then intWorkmanship = 7
            'If IsNothing(dtDefects) OrElse (intWorkmanship = 1 AndAlso dtDefects.Rows.Count < 1) Then intWorkmanship = 7
        End Sub

        Public Sub DisplayQRItemDetails_Workmanship()
            If intWorkmanship = 7 Then Return
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "QRItemDetails_WorkManShip")

            ' ================= Table Caption =======================================================
            Response.Write("<table name='exHdrQRItemDetails_WorkManShip' id='exHdrQRItemDetails_WorkManShip' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "QRItemDetails_WorkManShip" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgQRItemDetails_WorkManShip' id='exImgQRItemDetails_WorkManShip' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='5' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='anctblQRItemDetails_WorkManShip' name='anctblQRItemDetails_WorkManShip' " _
                        & " href='javascript:ShowTree(" & Chr(34) & "QRItemDetails_WorkManShip" & Chr(34) & ")' " _
                        & " class='questions Bold SmallCaps'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~241"))
            Response.Write("</a>&nbsp;")
            Response.Write("</td>")

            ' ---- Inspection Results -------------------------------------
            Response.Write("<td nowrap width='1%' id='exQRItemDetails_WorkManShip' name='exQRItemDetails_WorkManShip' align='right' valign='middle' class='BorderTopSilver BorderLeftWhite Bold' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~136") & "&nbsp;</td>")

            Response.Write("<td width='2%' colspan='2' nowrap id='exQRItemDetails_WorkManShip' name='exQRItemDetails_WorkManShip' align='left' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("&nbsp;" & Trim(dtQRItemHdr.Rows(0).Item("WorkmanShip_InspectionResultDescr")))
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Top ---------------------------------------------------
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderRightSilver BorderTopSilver BorderLeftWhite'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~39") & "</a>&nbsp;")
            Response.Write("</td>")
            ' -------------------------------------------------------------
            Response.Write("</tr>")
            ' =======================================================================================

            ' ================= Inspection Levels ===================================================
            Response.Write("<tr height='24'  name='exQRItemDetails_WorkManShip' id='exQRItemDetails_WorkManShip' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop BorderLeftSilver'>&nbsp;</td>")
            Response.Write("<td nowrap align='left' colspan='3' valign='middle' class='BorderTop BorderRight questext2 Bold'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~33") & "&nbsp;</td>")
            Response.Write("<td nowrap align='left' width='2%' valign='middle' class='BorderTop BorderRight questext2 Bold'>")
            Response.Write("&nbsp;" & Trim(dtHdr.Rows(0).Item("InspectionLevelDescr")))
            Response.Write("</td>")

            ' ---- Sample Size --------------------------------------------
            Response.Write("<td nowrap width='3%' colspan='3' id='exQRItemDetails_WorkManShip' name='exQRItemDetails_WorkManShip' align='right' valign='middle' class='BorderTop' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~231") & "&nbsp;</td>")

            Response.Write("<td width='2%' colspan='2' nowrap id='exQRItemDetails_WorkManShip' name='exQRItemDetails_WorkManShip' align='left' valign='middle' class='BorderTop BorderRightSilver' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("&nbsp;:&nbsp;" & IIf(intAQLFormula < 1, Trim(dtHdr.Rows(0).Item("WorkmanShip_SampleSizeDescr")), Trim(dtQRItemHdr.Rows(0).Item("WorkmanShip_SampleSizeDescr"))))
            Response.Write("</td>")
            ' -------------------------------------------------------------

            Response.Write("</tr>")
            ' =======================================================================================

            ' ================= AQL Levels ==========================================================
            Response.Write("<tr height='24'  name='exQRItemDetails_WorkManShip' id='exQRItemDetails_WorkManShip' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop BorderLeftSilver'>&nbsp;</td>")
            Response.Write("<td nowrap align='left' colspan='3' valign='middle' class='BorderTop BorderRight questext2 Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~242") & "&nbsp;</td>")
            Response.Write("<td nowrap width='2%' align='left' valign='middle' class='BorderTop BorderRight questext2 Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~133") & "&nbsp;&nbsp;&nbsp;0&nbsp;&nbsp;&nbsp;</td>")

            ' ---- QL Minor -----------------------------------------------
            Response.Write("<td nowrap width='1%' id='exQRItemDetails_WorkManShip' name='exQRItemDetails_WorkManShip' align='right' valign='middle' class='BorderTop' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~134") & "&nbsp;</td>")

            Response.Write("<td width='1%' nowrap id='exQRItemDetails_WorkManShip' name='exQRItemDetails_WorkManShip' align='left' valign='middle' class='BorderTop BorderRight' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")

            Response.Write("&nbsp;:&nbsp;" & Trim(dtHdr.Rows(0).Item("QLMajorDescr")))
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- QL Minor -----------------------------------------------
            Response.Write("<td nowrap width='1%' id='exQRItemDetails_WorkManShip' name='exQRItemDetails_WorkManShip' align='right' valign='middle' class='BorderTop' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~135") & "&nbsp;</td>")

            Response.Write("<td width='2%' colspan='2' nowrap id='exQRItemDetails_WorkManShip' name='exQRItemDetails_WorkManShip' align='left' valign='middle' class='BorderTop BorderRightSilver' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")

            Response.Write("&nbsp;:&nbsp;" & Trim(dtHdr.Rows(0).Item("QLMinorDescr")))
            Response.Write("</td>")
            ' -------------------------------------------------------------
            Response.Write("</tr>")
            ' =======================================================================================

            ' ================= Defect Checklist ====================================================

            Response.Write("<tr id = 'exQRItemDetails_WorkManShip' name = 'exQRItemDetails_WorkManShip' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td colspan='10' class='silver'>")

            Response.Write("<table  cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<td width='100%' class='BorderLeftSilver BorderBottom BorderRightSilver'>")
            Response.Write("<table id='InspectionReportEntryWorkManShipDefectPoints_Table' name='InspectionReportEntryWorkManShipDefectPoints_Table' width='100%' cellspacing='0' cellpadding='2' border='0' borderColor='silver'></table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")

            Response.Write("</td>")
            Response.Write("</tr>")
            '==============End Defect Point Table===================================================

            ' ---- Remarks ------------------------------------------------
            If Trim(dtQRItemHdr.Rows(0).Item("WorkmanShip_Remark")) <> "" Then
                Response.Write("<tr id='exQRItemDetails_WorkManShip' name='exQRItemDetails_WorkManShip' style='display:" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
                Response.Write("<td colspan='10' align='left' class='BorderLeftSilver BorderRightSilver questext2 Bold'>")
                Response.Write("&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~52") & "&nbsp;</td>")
                Response.Write("</tr>")

                Response.Write("<tr id = 'exQRItemDetails_WorkManShip' name = 'exQRItemDetails_WorkManShip' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderLeftSilver'>&nbsp;</td>")
                Response.Write("<td colspan='9' align='left' class='BorderRightSilver questext2'>")
                Response.Write(Trim(dtQRItemHdr.Rows(0).Item("WorkmanShip_Remark")))
                Response.Write("</td>")
                Response.Write("</tr>")
            End If
            ' -------------------------------------------------------------

            Response.Write("<tr>")
            Response.Write("<td colspan='10' nowrap align='left' class='BorderTopSilver'>&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("</table>")
        End Sub

        Protected Function BuildClientSideScript_InspectionReportEntry_WorkManShipDefectPoints() As String
            Dim iLoop As Integer
            Dim strSomeScript, sDefectCount, sIsDefect, sDigitalIDs, sDigitalDs As String

            strSomeScript = ""

            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~275") & vbNewLine
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~53") & vbNewLine
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~01") & vbNewLine
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~276") & vbNewLine
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~33") & vbNewLine
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~277") & vbNewLine
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~278") & vbNewLine
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~133") & vbNewLine
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~134") & vbNewLine
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~135") & vbNewLine
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~137") & vbNewLine
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~261") & vbNewLine
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~11") & vbNewLine

            strSomeScript &= Trim(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~281", "base")) & vbNewLine
            strSomeScript &= Trim(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.SecondLanguage, "51~281", "second")) & vbNewLine

            strSomeScript &= Trim(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~283", "base")) & vbNewLine
            strSomeScript &= Trim(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.SecondLanguage, "51~283", "second")) & vbNewLine

            strSomeScript &= Trim(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~298", "base")) & vbNewLine
            strSomeScript &= Trim(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.SecondLanguage, "51~298", "second")) & vbNewLine

            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~315") & vbNewLine

            strSomeScript &= Trim(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~279", "base")) & vbNewLine
            strSomeScript &= Trim(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.SecondLanguage, "51~279", "second")) & vbNewLine

            strSomeScript &= Trim(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~280", "base")) & vbNewLine
            strSomeScript &= Trim(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.SecondLanguage, "51~280", "second")) & vbNewLine
            ' ---------- Put Heading ----------------------------------------------------------------------
            strSomeScript &= "InspectionReportEntryWorkManShipDefectPoints_setVars(" _
                & " " & intMode & ", '" & Trim(strQRPOItemHdrID) & "', " & intDefectListType & ", " _
                & " " & IIf((blnCheckList OrElse intDefectListType = 2), "1", "0") & ", " & IIf(blnLinkDigital, 1, 0) & ", " _
                & " " & Chr(34) & Trim(dtHdr.Rows(0).Item("ActivityID")) & Chr(34) & ", " _
                & " " & Chr(34) & Trim(dtQRItemHdr.Rows(0).Item("ProdCatgID")) & Chr(34) & ", " _
                & " " & Chr(34) & Trim(dtQRItemHdr.Rows(0).Item("ProdSubCatgID")) & Chr(34) & ", " _
                & " " & Chr(34) & Trim(dtQRItemHdr.Rows(0).Item("ProdID")) & Chr(34) & ", " _
                & " " & Chr(34) & "" & Chr(34) & ", " _
                & " " & CommonFxn.User.ScreenType & ", " & CommonFxn.User.ContactType & ", " _
                & " " & dtDefects.Select("DefectCode <> ''").Length & ", 1, " _
                & " " & Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~51~85")) _
                & " );" & vbNewLine
            ' ---------------------------------------------------------------------------------------------

            '' ---------- Display Rows ---------------------------------------------------------------------
            'Dim blnShowCodeColumn As Boolean
            'blnShowCodeColumn = False
            If intWorkmanship <> 7 AndAlso Not IsNothing(dtDefects) Then
                strSomeScript &= " function InspectionReportEntryWorkManShipDefectPoints_Display() { " & vbNewLine
                For iLoop = 0 To dtDefects.Rows.Count - 1
                    sDefectCount = Val(dtDefects.Rows(iLoop).Item("CriticalDefect")) & "|" & Val(dtDefects.Rows(iLoop).Item("MajorDefect")) & "|" & Val(dtDefects.Rows(iLoop).Item("MinorDefect"))
                    sIsDefect = Val(dtDefects.Rows(iLoop).Item("CriticalType")) & "|" & Val(dtDefects.Rows(iLoop).Item("MajorType")) & "|" & Val(dtDefects.Rows(iLoop).Item("MinorType"))
                    sDigitalIDs = "" : sDigitalDs = ""
                    If blnLinkDigital Then
                        sDigitalIDs = Trim(dtDefects.Rows(iLoop).Item("Digitals"))
                        If Trim(sDigitalIDs) <> "" Then sDigitalDs = GetWorkmanShipDigitals(sDigitalIDs)
                    End If

                    'If (Trim(dtDefects.Rows(iLoop).Item("DefectCode")) <> "") Then blnShowCodeColumn = True

                    strSomeScript &= "InspectionReportEntryWorkManShipDefectPoints_addItem(" _
                        & " '" & Trim(dtDefects.Rows(iLoop).Item("pRowID")) & "', " _
                        & " '" & Trim(dtDefects.Rows(iLoop).Item("DefectID")) & "', " _
                        & " '" & Replace(Trim(dtDefects.Rows(iLoop).Item("DefectCode")), "'", "&#39;") & "', " _
                        & " '" & Replace(Trim(dtDefects.Rows(iLoop).Item("DefectName")), "'", "&#39;") & "', " _
                        & " '" & Replace(Trim(dtDefects.Rows(iLoop).Item("DefectMessage")), "'", "&#39;") & "', " _
                        & " '" & Trim(dtDefects.Rows(iLoop).Item("DCLTypeID")) & "', " _
                        & " '" & Replace(Trim(dtDefects.Rows(iLoop).Item("DCLTypeDs")), "'", "&#39;") & "', " _
                        & " '" & Replace(Trim(dtDefects.Rows(iLoop).Item("DefectComments")), "'", "&#39;") & "', " _
                        & " '" & Trim(dtDefects.Rows(iLoop).Item("SampleRqstCriticalRowID")) & "', " _
                        & " '" & Trim(dtDefects.Rows(iLoop).Item("POItemHdrCriticalRowID")) & "', " _
                        & " " & Val(dtDefects.Rows(iLoop).Item("RemoveFlag")) & ", " _
                        & " '" & sDefectCount & "', '" & sIsDefect & "', " _
                        & " '" & Val(dtDefects.Rows(iLoop).Item("TotalDefects")) & "', " _
                        & "  '" & sDigitalIDs & "', '" & Replace(sDigitalDs, "'", "&#39;") & "');" & vbNewLine
                Next
                strSomeScript &= "}" & vbNewLine
                strSomeScript &= "setTimeout('InspectionReportEntryWorkManShipDefectPoints_Display()', 2000);" & vbNewLine
            End If
            ' ---------------------------------------------------------------------------------------------

            ' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "InspectionReportEntryWorkManShipDefectPoints_SetIndex(InspectionReportEntryWorkManShipDefectPoints_Heading_Rows);" & vbNewLine
            ' ---------------------------------------------------------------------------------------------

            ' ---------- Calculate Totals -----------------------------------------------------------------
            ' Total Defects found in this Item
            iLoop = 0 : sDefectCount = Val(dtQRItemHdr.Rows(0).Item("CriticalDefect")) & "|" & Val(dtQRItemHdr.Rows(0).Item("MajorDefect")) & "|" & Val(dtQRItemHdr.Rows(0).Item("MinorDefect"))
            strSomeScript &= "InspectionReportEntryWorkManShipDefectPoints_Footer(" & Chr(34) & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~647") & Chr(34) & ", " _
                & " " & Chr(34) & "InspectionReportEntryWorkManShipDefectPoints_TDefectCount" & Chr(34) & ", " & Chr(34) & sDefectCount & Chr(34) & ", " & iLoop & ", 0);" & vbNewLine

            ' Total Pieces Found
            iLoop += 1 : sDefectCount = Val(dtQRItemHdr.Rows(0).Item("CriticalDefectPieces")) & "|" & Val(dtQRItemHdr.Rows(0).Item("MajorDefectPieces")) & "|" & Val(dtQRItemHdr.Rows(0).Item("MinorDefectPieces"))
            strSomeScript &= "InspectionReportEntryWorkManShipDefectPoints_Footer(" & Chr(34) & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~648") & Chr(34) & ", " _
                & " " & Chr(34) & "InspectionReportEntryWorkManShipDefectPoints_PieceCount" & Chr(34) & ", " & Chr(34) & sDefectCount & Chr(34) & ", " & iLoop & ", " & IIf(intMode > 0, 1, 0) & ");" & vbNewLine

            ' Total Defects found in OTHER Item
            If intAQLFormula < 1 AndAlso (Val(dtHdr.Rows(0).Item("OCriticalDefect")) + Val(dtHdr.Rows(0).Item("OMajorDefect")) + Val(dtHdr.Rows(0).Item("OMinorDefect")) > 0) Then
                iLoop += 1 : sDefectCount = Val(dtHdr.Rows(0).Item("OCriticalDefect")) & "|" & Val(dtHdr.Rows(0).Item("OMajorDefect")) & "|" & Val(dtHdr.Rows(0).Item("OMinorDefect"))
                strSomeScript &= "InspectionReportEntryWorkManShipDefectPoints_Footer(" & Chr(34) & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~649") & Chr(34) & ", " _
                    & " " & Chr(34) & "InspectionReportEntryWorkManShipDefectPoints_OTHER_TDefectCount" & Chr(34) & ", " & Chr(34) & sDefectCount & Chr(34) & ", " & iLoop & ", 0);" & vbNewLine
            End If

            ' Total Defects Allowed
            'iLoop += 1
            'If intAQLFormula < 1 Then
            '    sDefectCount = Val(dtHdr.Rows(0).Item("CritialDefectsAllowed")) & "|" & Val(dtHdr.Rows(0).Item("MajorDefectsAllowed")) & "|" & Val(dtHdr.Rows(0).Item("MinorDefectsAllowed"))
            'Else
            '    sDefectCount = Val(dtQRItemHdr.Rows(0).Item("CriticalDefectsAllowed")) & "|" & Val(dtQRItemHdr.Rows(0).Item("MajorDefectsAllowed")) & "|" & Val(dtQRItemHdr.Rows(0).Item("MinorDefectsAllowed"))
            'End If
            'strSomeScript &= "InspectionReportEntryWorkManShipDefectPoints_Footer(" & Chr(34) & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~650") & Chr(34) & ", " _
            '        & " " & Chr(34) & "InspectionReportEntryWorkManShipDefectPoints_TPermissibleDefects" & Chr(34) & ", " & Chr(34) & sDefectCount & Chr(34) & ", " & iLoop & ", 0);" & vbNewLine

            'If intAQLFormula > 1 Then
            '    strSomeScript &= "setTimeout('InspectionReportEntryWorkManShipDefectPoints_CalcPermissibleDefectPoints()', " & ((intLoop + 1) * 1000) & ");" & vbNewLine
            'End If
            ' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function

        Private Function BuildJScript_QRItemDetails_Workmanship() As System.Text.StringBuilder
            Dim scScript As New System.Text.StringBuilder
            ' ---- On Workman Ship  -------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("InspectionReportEntryWorkManShipDefectPoints_JS", "Scripts/InspectionReportEntry_WorkManShipDefectPoints.js")
            scScript.Append(BuildClientSideScript_InspectionReportEntry_WorkManShipDefectPoints())
            ' ----------------------------------------------------------------------
            Return scScript
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetPermissibleDefects(ByVal strSampleSizeID As String, ByVal strQLMajorID As String, ByVal strQLMinorID As String) As String
            Dim iMajor, iMinor As Integer
            FrontObject = New FrontCommon(HttpContext.Current.Session("CommonFxn"))

            iMajor = 0 : iMinor = 0
            If Trim(strQLMajorID) <> "" And Trim(strSampleSizeID) <> "" Then
                iMajor = Val(FrontObject.RetrieveInfo("QualityLevelDtl", "QLHdrID = '" & Trim(strQLMajorID) & "' And SampleCode = '" & Trim(strSampleSizeID) & "'", "Accepted"))
            End If
            If Trim(strQLMinorID) <> "" And Trim(strSampleSizeID) <> "" Then
                iMinor = Val(FrontObject.RetrieveInfo("QualityLevelDtl", "QLHdrID = '" & Trim(strQLMinorID) & "' And SampleCode = '" & Trim(strSampleSizeID) & "'", "Accepted"))
            End If

            Return Format(iMajor, "0") & "|" & Format(iMinor, "0")
        End Function

        Private Function GetWorkmanShipDigitals(ByVal sDigitalIds As String) As String
            If Not blnLinkDigital OrElse Trim(sDigitalIds) = "" Then Return ""
            Dim sQry, sRtnVal As String
            Dim iLoop As Integer
            Dim ds As DataSet

            sQry = "SELECT pRowID, ISNULL(Title,'') As ImageTitle, ISNULL(ImageName,'') As ImageName, " & _
                " ImageSymbol = (CASE WHEN ISNULL(ImageSymbol,'') <> '' THEN ISNULL(ImageSymbol,'') ELSE '[' + dbo.GetCharSequence(ISNULL(ImageSqn,0), 0) +']' END), " & _
                " ISNULL(ImagePathID,'') As ImagePathID" & _
                " FROM QRPOItemDtl_Image " & _
                " WHERE pRowID in ('" & Replace(sDigitalIds, ",", "', '") & "') " & _
                " ORDER BY PATINDEX('%'+ pRowID + '%', '" & sDigitalIds & "') "

            ds = CommonFxn.GetData(sQry)
            If IsNothing(ds) OrElse ds.Tables.Count < 1 OrElse ds.Tables(0).Rows.Count < 1 Then Return ""

            sRtnVal = ""
            For iLoop = 0 To ds.Tables(0).Rows.Count - 1
                If Trim(ds.Tables(0).Rows(iLoop).Item("ImageSymbol")) = "" Then Continue For
                sRtnVal &= IIf(Trim(sRtnVal) <> "", ", ", "") & "<abbr onclick=javascript:jsOpenImage(" & Chr(34) & Trim(ds.Tables(0).Rows(iLoop).Item("ImageName")) & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & Trim(ds.Tables(0).Rows(iLoop).Item("ImagePathID")) & Chr(34) & ") title=" & Chr(34) & Trim(ds.Tables(0).Rows(iLoop).Item("ImageTitle")) & Chr(34) & " style=" & Chr(34) & "cursor: pointer;" & Chr(34) & " >" & Trim(ds.Tables(0).Rows(iLoop).Item("ImageSymbol")) & "</abbr>"
            Next
            Return sRtnVal
        End Function
#End Region

#Region " Sample Purpose "
        Private Sub LoadQRItemDetails_SamplePurpose()
            If intSamplePurpose = 7 Then Return
            ' -- Build Query ---------------------------------------------------
            strQry = " SELECT QRDtl.pRowID, ISNULL(QRDtl.SamplePurposeID,'') As SamplePurposeID, ISNULL(gd.MainDescr,'') As SamplePurposeDs, " & _
                "    ISNULL(QRDtl.SampleNumber, 0) As SampleNumber, 1 As recEnable, 0 As recDirty " & _
                " FROM QRPOItemDtl_Sample_Purpose QRDtl " & _
                " INNER JOIN GenMst gd ON gd.GenID = '540' AND gd.pGenRowID = QRDtl.SamplePurposeID  " & _
                " WHERE QRDtl.QRPOItemHdrID = '" & Trim(strQRPOItemHdrID) & "' " & _
                " ORDER BY SamplePurposeDs "
            ' ------------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            If IsNothing(DataSet) OrElse DataSet.Tables.Count < 1 OrElse DataSet.Tables(0).Rows.Count < 1 Then
                intSamplePurpose = 7 : Return
            End If
            dtSamplePurpose = DataSet.Tables(0)
        End Sub

        Public Sub DisplayQRItemDetails_SamplePurpose()
            If intSamplePurpose = 7 Then Return
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "QRItemDetails_SamplePurpose")

            ' ================= Table Caption =======================================================
            Response.Write("<table name='exHdrQRItemDetails_SamplePurpose' id='exHdrQRItemDetails_SamplePurpose' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='400px' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "QRItemDetails_SamplePurpose" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgQRItemDetails_SamplePurpose' id='exImgQRItemDetails_SamplePurpose' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='8' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='anctblQRItemDetails_SamplePurpose' name='anctblQRItemDetails_SamplePurpose' " _
                        & " href='javascript:ShowTree(" & Chr(34) & "QRItemDetails_SamplePurpose" & Chr(34) & ")' " _
                        & " class='questions Bold SmallCaps'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~243"))
            If Not IsNothing(dtSamplePurpose) Then If dtSamplePurpose.Rows.Count > 0 Then Response.Write(" [" & Format(dtSamplePurpose.Rows.Count, "##,##0") & "]")
            Response.Write("</a>")
            Response.Write("</td>")

            ' ---- Top ---------------------------------------------------
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderRightSilver BorderTopSilver BorderLeftWhite'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~39") & "</a>&nbsp;")
            Response.Write("</td>")
            ' -------------------------------------------------------------
            Response.Write("</tr>")
            ' =======================================================================================

            ' ================= Sample Purpose  =====================================================
            Response.Write("<tr height='24'  name='exQRItemDetails_SamplePurpose' id='exQRItemDetails_SamplePurpose' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='10' class='silver'>")

            Response.Write("<table  cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<td colspan='6' class='BorderLeftSilver BorderRightSilver'>")
            Response.Write("<table id='InspectionReportEntrySamplePurpose_Table' name='InspectionReportEntrySamplePurpose_Table' width='100%' cellspacing='0' cellpadding='2' width='100%' border='0' borderColor='silver'></table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")

            Response.Write("</td>")
            Response.Write("</tr>")
            '=======================================================================================
            Response.Write("<tr>")
            Response.Write("<td colspan='10' nowrap align='left' class='BorderTopSilver'>&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("</table>")
        End Sub

        Private Function BuildJScript_QRItemDetails_SamplePurpose() As System.Text.StringBuilder
            Dim scScript As New System.Text.StringBuilder
            Dim strSomeScript, strRowText As String

            Page.ClientScript.RegisterClientScriptInclude("InspectionReportEntrySamplePurpose_JS", "Scripts/InspectionReportEntry_SamplePurpose.js")
            strSomeScript = ""

            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~267")
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~268")
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~33")
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~19")
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~269")

            ' ---------- Set Variables --------------------------------------------------------------------
            strSomeScript &= "InspectionReportEntrySamplePurpose_setVars(" & intMode & ", " & CommonFxn.User.ScreenType & ");" & vbNewLine
            ' ---------------------------------------------------------------------------------------------

            '' ---------- Display Rows ---------------------------------------------------------------------
            If intSamplePurpose <> 7 AndAlso Not IsNothing(dtSamplePurpose) Then
                For intLoop = 0 To dtSamplePurpose.Rows.Count - 1
                    strRowText = Trim(dtSamplePurpose.Rows(intLoop).Item("SamplePurposeID")) _
                           & "|" & Replace(Trim(dtSamplePurpose.Rows(intLoop).Item("SamplePurposeDs")), "'", "&#39;") _
                           & "|" & Format(Val(dtSamplePurpose.Rows(intLoop).Item("SampleNumber")), "0") _
                           & "|0"
                    strSomeScript &= "InspectionReportEntrySamplePurpose_addItem('" & strRowText & "', '" & Trim(dtSamplePurpose.Rows(intLoop).Item("pRowID")) & "');" & vbNewLine
                Next
            End If
            ' ---------------------------------------------------------------------------------------------

            ' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "InspectionReportEntrySamplePurpose_SetIndex(InspectionReportEntrySamplePurpose_Heading_Rows);" & vbNewLine
            ' ---------------------------------------------------------------------------------------------
            scScript.Append(strSomeScript)
            Return scScript
        End Function
#End Region

#Region " Item Measurement "
        Private Sub LoadQRItemDetails_ItemMeasurement()
            If intItemMeasurement = 7 Then Return
            ' -- Build Query ---------------------------------------------------
            strQry = " SELECT QRDtl.pRowID, QRDtl.ItemMeasurementDescr, ISNULL(QRDtl.SampleSizeID,'" & Trim(sDefaultSampleSize) & "') As SampleSizeID, ISNULL(QRDtl.SampleSizeValue, 0) As SampleSizeIDValue, " & _
                "   ISNULL(QRDtl.Finding,'View') As Finding, ISNULL(QRDtl.InspectionResultID,'') As InspectionResultID, " & _
                "       1 As recEnable, 0 As recDirty, ISNULL(Dim_Height,0) AS Dim_Height, ISNULL(Dim_Width,0) AS Dim_Width,ISNULL(Dim_Length,0) AS Dim_Length, " & _
                " ISNULL(Tolerance_Range,'') As Tolerance_Range, ISNULL(QRDtl.Digitals,'') As Digitals " & _
                " FROM QRPOItemDtl_ItemMeasurement QRDtl " & _
                " INNER JOIN QRFeedbackhdr QRHdr on QRHdr.pRowID = QRDtl.QRHdrID " & _
                " WHERE QRDtl.QRPOItemHdrID = '" & Trim(strQRPOItemHdrID) & "' " & _
                " ORDER BY QRDtl.pRowID "
            ' ------------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            If IsNothing(DataSet) OrElse DataSet.Tables.Count < 1 OrElse DataSet.Tables(0).Rows.Count < 1 Then intItemMeasurement = 7 : Return
            dtItemMeasurement = DataSet.Tables(0)

            'If intItemMeasurement = 1 AndAlso dtItemMeasurement.Rows.Count < 1 Then intItemMeasurement = 7
        End Sub

        Public Sub DisplayQRItemDetails_ItemMeasurement()
            If intItemMeasurement = 7 Then Return
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "QRItemDetails_ItemMeasurement")

            ' ================= Table Caption =======================================================
            Response.Write("<table name='exHdrQRItemDetails_ItemMeasurement' id='exHdrQRItemDetails_ItemMeasurement' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "QRItemDetails_ItemMeasurement" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgQRItemDetails_ItemMeasurement' id='exImgQRItemDetails_ItemMeasurement' />")
            Response.Write("</td>")
            Response.Write("<td nowrap align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='anctblQRItemDetails_ItemMeasurement' name='anctblQRItemDetails_ItemMeasurement' " _
                        & " href='javascript:ShowTree(" & Chr(34) & "QRItemDetails_ItemMeasurement" & Chr(34) & ")' " _
                        & " class='questions Bold SmallCaps'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~244"))
            If Not IsNothing(dtItemMeasurement) Then If dtItemMeasurement.Rows.Count > 0 Then Response.Write(" [" & Format(dtItemMeasurement.Rows.Count, "##,##0") & "]")
            Response.Write("</a>")
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ----- Dimensions -------------------------------------------
            Response.Write("<td nowrap colspan='5' id='exQRItemDetails_ItemMeasurement' name='exQRItemDetails_ItemMeasurement' align='left' valign='middle' class='BorderTopSilver ' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            If blnSync Then Response.Write("<span class='questext2 Bold' >X = Length/Dia,&nbsp;&nbsp;Y = Height,&nbsp;&nbsp;Z = Width</span>")
            Response.Write("</td>")

            ' ---- Inspection Results -------------------------------------
            Response.Write("<td nowrap width='1%' id='exQRItemDetails_ItemMeasurement' name='exQRItemDetails_ItemMeasurement' align='right' valign='middle' class='BorderTopSilver BorderLeftWhite Bold' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~136") & "&nbsp;</td>")

            Response.Write("<td width='1%' nowrap id='exQRItemDetails_ItemMeasurement' name='exQRItemDetails_ItemMeasurement' align='left' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("&nbsp;" & Trim(dtQRItemHdr.Rows(0).Item("ItemMeasure_InspectionResultDescr")))
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Top ----------------------------------------------------
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderRightSilver BorderTopSilver BorderLeftWhite'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~39") & "</a>&nbsp;")
            Response.Write("</td>")
            ' -------------------------------------------------------------

            Response.Write("</tr>")
            ' =======================================================================================

            ' ================= Item Measurement Tables =============================================
            Response.Write("<tr id = 'exQRItemDetails_ItemMeasurement' name = 'exQRItemDetails_ItemMeasurement' style='display:" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td colspan='10' class='silver'>")
            Response.Write("<table  cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<td colspan='6' class='BorderLeftSilver BorderRightSilver'>")
            Response.Write("<table id='InspectionReportEntry_ItemMeasurement_Table' name='InspectionReportEntry_ItemMeasurement_Table' width='100%' cellspacing='0' cellpadding='2' width='100%' border='0' borderColor='silver'></table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")

            Response.Write("</td>")
            Response.Write("</tr>")
            '==============End Item Measurement Table=================================================

            ' ---- Remarks ------------------------------------------------
            If Trim(dtQRItemHdr.Rows(0).Item("ItemMeasurement_Remark")) <> "" Then
                Response.Write("<tr id='exQRItemDetails_ItemMeasurement' name='exQRItemDetails_ItemMeasurement' style='display:" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
                Response.Write("<td colspan='10' align='left' class='BorderLeftSilver BorderRightSilver BorderTop questext2 Bold'>")
                Response.Write("&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~52") & "&nbsp;</td>")
                Response.Write("</tr>")

                Response.Write("<tr id='exQRItemDetails_ItemMeasurement' name='exQRItemDetails_ItemMeasurement' style='display:" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderLeftSilver'>&nbsp;</td>")
                Response.Write("<td colspan='9' align='left' class='BorderRightSilver questext2'>")
                Response.Write(Trim(dtQRItemHdr.Rows(0).Item("ItemMeasurement_Remark")))
                Response.Write("</td>")
                Response.Write("</tr>")
            End If
            ' -------------------------------------------------------------

            Response.Write("<tr>")
            Response.Write("<td  colspan='10' nowrap align='left' class='BorderTopSilver'>&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("</table>")
        End Sub

        Private Function BuildJScript_QRItemDetails_ItemMeasurement() As System.Text.StringBuilder
            Dim scScript As New System.Text.StringBuilder
            Dim strSomeScript, strRowText As String

            Page.ClientScript.RegisterClientScriptInclude("InspectionReportEntry_ItemMeasurement_js", "Scripts/InspectionReportEntry_ItemMeasurement.js")
            strSomeScript = ""

            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~53")
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~231")
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~233")
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~136")
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~19")
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~01")
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~258")

            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~281")

            ' ---------- Set Variables --------------------------------------------------------------------
            strSomeScript &= "InspectionReportEntry_ItemMeasurement_setVars(" & intMode & ", " & CommonFxn.User.ScreenType & ", '" & Trim(sDefaultSampleSize) & "', " & IIf(blnSampleSizeCode, 1, 0) & ", SampleSizeIDArray, InspectionResultArray);" & vbNewLine
            ' ---------------------------------------------------------------------------------------------

            ' ---------- Display Rows ---------------------------------------------------------------------
            If intItemMeasurement <> 7 AndAlso dtItemMeasurement IsNot Nothing AndAlso dtItemMeasurement.Rows.Count > 0 Then
                For intLoop = 0 To dtItemMeasurement.Rows.Count - 1
                    strRowText = Replace(Trim(dtItemMeasurement.Rows(intLoop).Item("ItemMeasurementDescr")), "'", "&#39;") _
                        & "|" & Trim(dtItemMeasurement.Rows(intLoop).Item("SampleSizeID")) _
                        & "|" & Trim(dtItemMeasurement.Rows(intLoop).Item("SampleSizeIDValue")) _
                        & "|" & Replace(Trim(dtItemMeasurement.Rows(intLoop).Item("Finding")), "'", "&#39;") _
                        & "|" & Trim(dtItemMeasurement.Rows(intLoop).Item("InspectionResultID")) _
                        & "|0"

                    strSomeScript &= "InspectionReportEntry_ItemMeasurement_addItem('" & Replace(strRowText, "'", "&#39;") & "', '" & Trim(dtItemMeasurement.Rows(intLoop).Item("pRowID")) & "');" & vbNewLine
                    ' ---------------------------------------------------------------
                Next
            End If
            ' ---------------------------------------------------------------------------------------------

            ' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "InspectionReportEntry_ItemMeasurement_SetIndex(InspectionReportEntry_ItemMeasurement_Heading_Rows);" & vbNewLine
            ' ---------------------------------------------------------------------------------------------

            scScript.Append(strSomeScript)
            Return scScript
        End Function

        Private Function BuildJScript_QRItemDetails_ItemMeasurement_Offline() As System.Text.StringBuilder
            Dim scScript As New System.Text.StringBuilder
            Dim strSomeScript, strRowText As String

            Page.ClientScript.RegisterClientScriptInclude("InspectionReportEntry_ItemMeasurement_js", "Scripts/InspectionReportEntry_ItemMeasurement_Offline.js")
            strSomeScript = ""

            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~53")
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~231")
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~233")
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~136")
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~19")
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~01")
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~258")

            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~281")

            ' ---------- Set Variables --------------------------------------------------------------------
            strSomeScript &= "InspectionReportEntry_ItemMeasurement_setVars(" & intMode & ", " & CommonFxn.User.ScreenType & ", '" & Trim(sDefaultSampleSize) & "', " & IIf(blnSampleSizeCode, 1, 0) & ", SampleSizeIDArray, InspectionResultArray," & c1WinControl1.ClientID & ",1);" & vbNewLine

            strSomeScript &= "FillComboFromArray('cboItemMeasurement_InspectionResultID', InspectionResultArray, 'hdItemMeasurement_InspectionResultID'); " & vbNewLine
            ' ---------------------------------------------------------------------------------------------
            'Dim c1win As New C1.Web.UI.Controls.C1Window.C1Window
            'c1win.ContentTemplate
            ' ---------- Display Rows ---------------------------------------------------------------------
            If intItemMeasurement <> 7 AndAlso Not IsNothing(dtItemMeasurement) AndAlso dtItemMeasurement.Rows.Count > 0 Then
                For intLoop = 0 To dtItemMeasurement.Rows.Count - 1
                    strRowText = Replace(Trim(dtItemMeasurement.Rows(intLoop).Item("ItemMeasurementDescr")), "'", "&#39;") _
                        & "|" & Trim(dtItemMeasurement.Rows(intLoop).Item("SampleSizeID")) _
                        & "|" & Trim(dtItemMeasurement.Rows(intLoop).Item("SampleSizeIDValue")) _
                        & "|" & Replace(Trim(dtItemMeasurement.Rows(intLoop).Item("Finding")), "'", "&#39;") _
                        & "|" & Trim(dtItemMeasurement.Rows(intLoop).Item("InspectionResultID")) _
                        & "|0" _
                        & "|" & Format(dtItemMeasurement.Rows(intLoop).Item("Dim_Length"), "0.00") _
                        & "|" & Format(dtItemMeasurement.Rows(intLoop).Item("Dim_Height"), "0.00") _
                    & "|" & Format(dtItemMeasurement.Rows(intLoop).Item("Dim_Width"), "0.00") _
                    & "|" & dtItemMeasurement.Rows(intLoop).Item("Tolerance_Range") _
                    & "|" & IIf(dtItemMeasurement.Rows(intLoop).Item("Digitals") <> "", Split(dtItemMeasurement.Rows(intLoop).Item("Digitals"), ",").Length, "")

                    strSomeScript &= "InspectionReportEntry_ItemMeasurement_addItem('" & Replace(strRowText, "'", "&#39;") & "', '" & Trim(dtItemMeasurement.Rows(intLoop).Item("pRowID")) & "');" & vbNewLine
                    ' ---------------------------------------------------------------
                Next
            Else : strSomeScript &= "InspectionReportEntry_ItemMeasurement_AddNewRow(0);" & vbNewLine
            End If
            ' ---------------------------------------------------------------------------------------------

            ' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "InspectionReportEntry_ItemMeasurement_SetIndex(InspectionReportEntry_ItemMeasurement_Heading_Rows);" & vbNewLine
            ' ---------------------------------------------------------------------------------------------

            scScript.Append(strSomeScript)
            Return scScript
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetFindings(ByVal strSampleSizeID As String, ByVal strSampleSizeValue As String, ByVal strItemMeasureRowID As String, _
                                    ByVal dHeight As Double, ByVal dWidth As Double, ByVal dLength As Double, ByVal ItemMeasurementDescr As String, ByVal iRow As String) As String
            Dim CommonFxn As CommonLayer.Common
            Dim strQry As String
            Dim ds As DataSet
            Dim loadFromDatabase As Boolean = True
            Dim SampleSize As Integer
            SampleSize = Val(strSampleSizeValue)

            If InStr(strItemMeasureRowID, "New") > 0 Then loadFromDatabase = False
            If loadFromDatabase Then
                CommonFxn = Session("CommonFxn")
                FrontObject = New FrontCommon(HttpContext.Current.Session("CommonFxn"))

                strQry = " Select fnd.pRowID, fnd.QRHdrID, fnd.QRPOItemHdrID, ISNULL(fnd.ItemID,'') AS ItemID, ISNULL(fnd.Descr,'') AS Descr, fnd.SampleSizeID, " & _
                    " fnd.ChangeCount, ISNULL(msm.Dim_Height,fnd.Old_Height) As Old_Height, ISNULL(msm.Dim_Width,fnd.Old_Width) As Old_Width, " & _
                    " ISNULL(msm.Dim_Length,fnd.Old_Length) As Old_Length, fnd.New_Height, fnd.New_Width, fnd.New_Length, " & _
                    " ISNULL(fnd.ItemMeasurementRowID,'') AS ItemMeasurementRowID " & _
                    " From QRFindings fnd " & _
                    " Join QRPOItemDtl_ItemMeasurement msm On msm.pRowID = fnd.ItemMeasurementRowID " & _
                    " Where fnd.ItemMeasurementRowID = '" & strItemMeasureRowID & "'"
                ds = CommonFxn.GetData(strQry)

                If ds Is Nothing OrElse ds.Tables.Count < 1 OrElse ds.Tables(0).Rows.Count < 1 Then
                    loadFromDatabase = False
                Else
                    If ds.Tables(0).Rows(0).Item("SampleSizeID") <> Trim(strSampleSizeID) Then loadFromDatabase = False
                End If

            End If

            Dim strSomeScript As String = String.Empty

            ' ---------- Build Table ---------------------------------------------------------------------- 
            strSomeScript &= "<table id='tblFindingsDetails' name = 'tblFindingsDetails' height = '80%' cellpadding='0' cellspacing='0' border='0' " & _
               "style='width:290px; background-color: #FFFFFF;'>"

            '' ---------- Heading Row 1 --------------------------------------------------------------------
            'strSomeScript &= "<tr  style='height:25px'>"
            'strSomeScript &= "<td valign='middle' align='right' colspan='4' class=' Bold'>"

            'strSomeScript &= "<input type='button' id='btnFindingsSave' name='btnFindingsSave' value='Save' class='InputButtonBorder XXSmall' " & _
            '    " style='WIDTH: 60px; HEIGHT: 20px; display:none;' onclick='javascript:InspectionReportEntry_Findings_Save(" & Chr(34) & strSampleSizeID & Chr(34) & "," & Chr(34) & strSampleSizeValue & Chr(34) & "," & Chr(34) & strItemMeasureRowID & Chr(34) & "," & dHeight.ToString() & "," & dWidth & "," & dLength & "," & Chr(34) & Trim(ItemMeasurementDescr) & Chr(34) & "," & iRow & ");' />&nbsp;"
            'strSomeScript &= "<input type='hidden' id='hdInspectionReportEntry_Findings_Save' name='hdInspectionReportEntry_Findings_Save' />"
            'strSomeScript &= "</td>"
            'strSomeScript &= "</td>"
            'strSomeScript &= "</tr>"

            ' ----------- Heading Row 2 -------------------------------------------------------------------
            strSomeScript &= "<tr class='silver questext2' style='height:45px'>"
            strSomeScript &= "<td width='10%' class='BorderLeftSilver BorderTopSilver BorderBottomSilver Bold'>&nbsp;Sr.No.&nbsp;</td>"
            strSomeScript &= "<td width='20%' align='center' class='BorderLeftSilver BorderTopSilver BorderBottomSilver Bold'>&nbsp;Dimension&nbsp;<br>&nbsp;Length/Dia</td>"
            strSomeScript &= "<td width='20%' align='center' class='BorderLeftSilver BorderTopSilver BorderBottomSilver Bold'>&nbsp;Dimension&nbsp;<br>&nbsp;Height</td>"
            strSomeScript &= "<td width='20%' align='center' class='BorderLeftSilver BorderRightSilver BorderBottomSilver BorderTopSilver Bold'>&nbsp;Dimension&nbsp;<br>&nbsp;Width</td>"
            strSomeScript &= "</tr>"

            ' ---------- Add Items ------------------------------------------------------------------------
            If loadFromDatabase Then
                ' From Database
                For i = 0 To ds.Tables(0).Rows.Count - 1
                    strSomeScript &= "<tr>"
                    strSomeScript &= "<td width='10%' align='center' class='BorderLeftSilver BorderBottomSilver'> " & i + 1 & ""
                    strSomeScript &= "<input type='hidden' id='hdFindingsPRowID_" & i & "' " & _
                                "name='hdFindingsPRowID_" & i & "' value='" & ds.Tables(0).Rows(i).Item("pRowID") & "' />"
                    strSomeScript &= "</td>"

                    strSomeScript &= "<td width = '30%' align='center' nowrap class='BorderLeftSilver BorderBottomSilver'>&nbsp;"
                    strSomeScript &= "<input type='text' id='txtFindingsLength_" & i & "' " & _
                        "name='txtFindingsLength_" & i & "' onblur='checkNumeric(this,0)' readonly value='" & Format(ds.Tables(0).Rows(i).Item("New_Length"), "0.00") & "' class='InputNoBorder questext2' style='width:70%; " & IIf(Trim(ds.Tables(0).Rows(i).Item("New_Length")) <> Trim(ds.Tables(0).Rows(i).Item("Old_Length")), "color:red;", "") & " text-align:center;' />"
                    strSomeScript &= "&nbsp;</td>"

                    strSomeScript &= "<td width = '30%' align='center' nowrap class='BorderLeftSilver BorderBottomSilver'>&nbsp;"
                    strSomeScript &= "<input type='text' id='txtFindingsHeight_" & i & "' " & _
                        "name='txtFindingsHeight_" & i & "' onblur='checkNumeric(this,0)' readonly value='" & Format(ds.Tables(0).Rows(i).Item("New_Height"), "0.00") & "' class='InputNoBorder questext2' style='width:70%; " & IIf(Trim(ds.Tables(0).Rows(i).Item("New_Height")) <> Trim(ds.Tables(0).Rows(i).Item("Old_Height")), "color:red;", "") & " text-align:center;' />"
                    strSomeScript &= "&nbsp;</td>"

                    strSomeScript &= "<td width = '30%' align='center' nowrap class='BorderLeftSilver BorderRightSilver BorderBottomSilver'>&nbsp;"
                    strSomeScript &= "<input type='text' id='txtFindingsWidth_" & i & "' " & _
                        "name='txtFindingsWidth_" & i & "' onblur='checkNumeric(this,0)' readonly value='" & Format(ds.Tables(0).Rows(i).Item("New_Width"), "0.00") & "' class='InputNoBorder questext2' style='width:70%;" & IIf(Trim(ds.Tables(0).Rows(i).Item("New_Width")) <> Trim(ds.Tables(0).Rows(i).Item("Old_Width")), "color:red;", "") & " text-align:center;' />"
                    strSomeScript &= "&nbsp;</td>"
                    strSomeScript &= "</tr>"
                Next
            Else
                ' Generate New Records
                For j = 0 To SampleSize - 1
                    strSomeScript &= "<tr>"
                    strSomeScript &= "<td width='10%' align='center' class='BorderLeftSilver BorderBottomSilver'> " & j + 1 & ""
                    strSomeScript &= "<input type='hidden' id='hdFindingsPRowID_" & j & "' " & _
                                "name='hdFindingsPRowID" & j & "' value='New' />"
                    strSomeScript &= "</td>"

                    strSomeScript &= "<td width = '30%' align='center' nowrap class='BorderLeftSilver BorderBottomSilver'>&nbsp;"
                    strSomeScript &= "<input type='text' id='txtFindingsLength_" & j & "' " & _
                        "name='txtFindingsLength_" & j & "' onblur='checkNumeric(this,0)' readonly value='" & Format(dLength, "0.00") & "' class='InputNoBorder questext2' style='width:70%; text-align:center;' />"
                    strSomeScript &= "&nbsp;</td>"

                    strSomeScript &= "<td width = '30%' align='center' nowrap class='BorderLeftSilver BorderBottomSilver'>&nbsp;"
                    strSomeScript &= "<input type='text' id='txtFindingsHeight_" & j & "' " & _
                        "name='txtFindingsHeight_" & j & "' onblur='checkNumeric(this,0)' readonly value='" & Format(dHeight, "0.00") & "' class='InputNoBorder questext2' style='width:70%; text-align:center;' />"
                    strSomeScript &= "&nbsp;</td>"

                    strSomeScript &= "<td width = '30%' align='center' nowrap class='BorderLeftSilver BorderRightSilver BorderBottomSilver'>&nbsp;"
                    strSomeScript &= "<input type='text' id='txtFindingsWidth_" & j & "' " & _
                        "name='txtFindingsWidth_" & j & "' onblur='checkNumeric(this,0)' readonly value='" & Format(dWidth, "0.00") & "' class='InputNoBorder questext2' style='width:70%; text-align:center;' />"
                    strSomeScript &= "&nbsp;</td>"
                    strSomeScript &= "</tr>"
                Next
            End If
            ' ---------------------------------------------------------------------------------------------
            strSomeScript &= "</table>"

            Return strSomeScript
        End Function
#End Region

#Region " Digital Images "
        Private Sub LoadQRItemDetails_DigitalImage()
            If intDigital = 7 Then Return

            ' -- Build Query ---------------------------------------------------
            strQry = " SELECT QRDtl.pRowID, ISNULL(QRDtl.Title,'') As ImgTitle, ISNULL(QRDtl.ImageSymbol,'') As ImageSymbol," & _
                "       ISNULL(QRDtl.ImageName,'') As ImgName, ISNULL(QRDtl.ImageExtn,'') As ImageExtn, " & _
                "       dbo.GetCharSequence(ISNULL(QRDtl.ImageSqn,0), 0) As ImageSqn, 1 As IsSelected, 0 As recDirty, ISNULL(QRDtl.ImagePathID,'') ImagePathID " & _
                " FROM QRPOItemDtl_Image QRDtl " & _
                " INNER JOIN QRFeedbackhdr QRHdr on QRHdr.pRowID = QRDtl.QRHdrID " & _
                " WHERE QRDtl.QRPOItemHdrID = '" & Trim(strQRPOItemHdrID) & "' " & _
                " ORDER BY QRDtl.pRowID "
            ' ------------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            If IsNothing(DataSet) OrElse DataSet.Tables.Count < 1 Then intDigital = 7 : Return
            dtDigitalImage = DataSet.Tables(0)
        End Sub

        Public Sub DisplayQRItemDetails_DigitalImage()
            If intDigital = 7 Then Return
            'intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "QRItemDetails_Digitals")
            Dim iRow, iCol, iNoOfRow, iNoOfCol As Integer
            Dim strRowID, strDefaultImageRowID, strImgPath As String

            ' ----- Identify Defualt Image Row ID -----------------------------
            strDefaultImageRowID = Trim(dtQRItemHdr.Rows(0).Item("DefaultImageRowID"))
            If Trim(strDefaultImageRowID) = "" AndAlso Not IsNothing(dtDigitalImage) AndAlso dtDigitalImage.Rows.Count > 0 Then strDefaultImageRowID = Trim(dtDigitalImage.Rows(0).Item("pRowID"))
            ' -----------------------------------------------------------------
            'intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "QRItemDetails_Digitals")
            intExShowNoShow = 2
            Response.Write("<table name='exHdrQRItemDetails_Digitals' id='exHdrQRItemDetails_Digitals' " & _
                    " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " & _
                    " cellspacing='0' cellpadding='0' width='100%' border='0'>")

            ' ================= Table Caption =======================================================
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' alt='' " & _
                    " onclick='ShowTreeByID(" & Chr(34) & "QRItemDetails_Digitals" & Chr(34) & ")' " & _
                    " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                             "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgQRItemDetails_Digitals' id='exImgQRItemDetails_Digitals' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='7' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='anctblQRItemDetails_Digitals' name='anctblQRItemDetails_Digitals' " & _
                        " href='javascript:ShowTreeByID(" & Chr(34) & "QRItemDetails_Digitals" & Chr(34) & ")' " & _
                        " class='questions Bold SmallCaps'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~261"))
            If Not IsNothing(dtDigitalImage) Then If dtDigitalImage.Rows.Count > 0 Then Response.Write(" [" & Format(dtDigitalImage.Rows.Count, "##,##0") & "]")
            Response.Write("</a>")
            Response.Write("</td>")

            ' ----- Donwload Button --------------------------------------
            Response.Write("<td nowrap align='right' valign='middle' class='BorderTopSilver BorderRightSilver'>")
            If dtDigitalImage.Rows.Count > 0 Then
                Response.Write("<a class='AncHomePage XXSmall' href='javascript:jsDownloadMultipleFileAsZip()'>Download All As Zip</a>&nbsp;")
                'Response.Write("<a class='AncHomePage XXSmall' href='javascript:jsDownloadMultipleFile()'>Download All Images</a>&nbsp;")
            End If
            Response.Write("</td>")
            ' -------------------------------------------------------------
            ' ---- Top ----------------------------------------------------
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderRightSilver BorderTopSilver BorderLeftWhite'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~39") & "</a>&nbsp;")
            Response.Write("</td>")
            ' -------------------------------------------------------------
            Response.Write("</tr>")
            ' =======================================================================================

            ' ================= List of Images ======================================================
            Response.Write("<tr name='exQRItemDetails_Digitals_0' id='exQRItemDetails_Digitals_0' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='10' align='center' class='BorderLeftSilver BorderRightSilver questext2'>")

            iNoOfCol = 4 : intLoop = 0 : iNoOfRow = 0
            If Not IsNothing(dtDigitalImage) Then iNoOfRow = dtDigitalImage.Rows.Count / iNoOfCol
            If iNoOfRow = 0 OrElse (iNoOfRow * iNoOfCol) < dtDigitalImage.Rows.Count Then iNoOfRow += 1
            Response.Write("<table width='100%' cellspacing='0' cellpadding='0' width='100%' border='0' borderColor='silver'>")
            While iRow < iNoOfRow
                iCol = 0 : Response.Write("<tr>")
                Do While iCol < iNoOfCol
                    Response.Write("<td align='center' width='25%' valign='top' class='BorderRightSilver BorderTopSilver'>")
                    If Not IsNothing(dtDigitalImage) AndAlso intLoop < dtDigitalImage.Rows.Count Then
                        strRowID = Trim(dtDigitalImage.Rows(intLoop).Item("pRowID"))
                        Response.Write("<table width='100%' border='0' cellpadding='0' cellspacing='0'>")
                        Response.Write("<tr>")

                        '-- Set Default ---------------------------------------------------
                        Response.Write("<td nowrap width='1%' align='right' valign='top' class='BorderTopSilver'>")
                        If Trim(strRowID) = Trim(strDefaultImageRowID) Then
                            Response.Write("<img id='ImgDigitalImage_Default' name='ImgDigitalImage_Default' alt='' " & _
                                    " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/accept.gif' " & _
                                    " style='margin-top:2px; margin-Left:2px; cursor:pointer' border='0' />")
                        Else : Response.Write("&nbsp;")
                        End If
                        Response.Write("</td>")
                        ' -----------------------------------------------------------------

                        '-- Image Sqn -----------------------------------------------------
                        Response.Write("<td nowrap width='1%' align='center' valign='top' class='BorderTopSilver'>")
                        Response.Write("<span class='questext2 Bold'>[" & FrontObject.FixJSText(dtDigitalImage.Rows(intLoop).Item("ImageSqn")) & "]</span>")
                        Response.Write("</td>")
                        ' -----------------------------------------------------------------

                        '-- Image Symbol --------------------------------------------------
                        Response.Write("<td nowrap width='20%' align='left' valign='top' class='BorderTopSilver'>")
                        Response.Write("<input type='hidden' id='hdDigitalImage_ImgName_" & intLoop & "' name='hdDigitalImage_ImgName_" & intLoop & "' value ='" & FrontObject.FixJSText(dtDigitalImage.Rows(intLoop).Item("ImgName")) & "' /> ")
                        Response.Write(FrontObject.FixJSText(Trim(dtDigitalImage.Rows(intLoop).Item("ImageSymbol"))))
                        strImgPath = CommonFxn.GetAlternateFilePath(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot, dtDigitalImage.Rows(intLoop).Item("ImagePathID")) & "QRImages\##IMGNAME##"
                        strImgPath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/ImageThumb/frmThumbNail.aspx" _
                            & "?ImageName=" & Replace(strImgPath, "\", "\\")
                        strImgPath &= "&Width=300&Height=300"
                        Response.Write("<input type='hidden' id='hdDigitalImage_ImgPath_" & intLoop & "' name='hdDigitalImage_ImgPath_" & intLoop & "' value ='" & FrontObject.FixJSText(strImgPath) & "' /> ")
                        ' ------------------------------------------------------
                        Response.Write("</td>")
                        ' -----------------------------------------------------------------

                        '-- Title Column --------------------------------------------------
                        Response.Write("<td width='78%' align='center' valign='top' class='BorderTopSilver'>")
                        Response.Write(FrontObject.FixJSText(Trim(dtDigitalImage.Rows(intLoop).Item("ImgTitle"))))
                        Response.Write("</td>")
                        ' -----------------------------------------------------------------
                        Response.Write("</tr>")

                        '--- Show Image ---------------------------------------------------
                        Response.Write("<tr>")
                        Response.Write("<td width='100%' colspan='4' align='center' valign='top' class='BorderTopSilver' width='100%'>")
                        'Response.Write("<a href='javascript:jsOpenImage(" & Chr(34) & FrontObject.FixJSText(dtDigitalImage.Rows(intLoop).Item("ImgName")) & Chr(34) & ")' >")
                        Response.Write("<a href='javascript:jsOpenImage(" & Chr(34) & FrontObject.FixJSText(dtDigitalImage.Rows(intLoop).Item("ImgName")) & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & Trim(dtDigitalImage.Rows(intLoop).Item("ImagePathID")) & Chr(34) & ")' >")
                        Response.Write(" <img id='ImgDigitalImage_ImgName_" & intLoop & "' name='ImgDigitalImage_ImgName_" & intLoop & "' alt='' " & _
                                       " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/blank.gif' " & _
                                       " style='margin-top: 2px; cursor: pointer' border='0' />")
                        Response.Write("</a>")
                        Response.Write("</td>")
                        Response.Write("</tr>")
                        ' -----------------------------------------------------------------
                        Response.Write("</table>")
                    Else : Response.Write("&nbsp;")
                    End If

                    Response.Write("</td>")
                    intLoop += 1 : iCol += 1
                Loop
                Response.Write("</tr>") : iRow += 1
            End While
            Response.Write("</table>")
            Response.Write("</td></tr>")

            Response.Write("<tr><td colspan='10' nowrap align='left' class='BorderTopSilver'>")
            Response.Write("<input type='hidden' id='hdImgDigitalImage_Length' name = 'hdImgDigitalImage_Length' value = '" & intLoop & "' />")
            Response.Write("<input type='hidden' id='hdQRItemDetails_Digitals_Length' name='hdQRItemDetails_Digitals_Length' value='1' />")
            Response.Write("</td></tr>")
            Response.Write("</table>")
            ' =======================================================================================

        End Sub

        Private Function BuildJScript_QRItemDetails_DigitalImages() As System.Text.StringBuilder
            If intDigital = 7 Then Return New Text.StringBuilder("")
            Dim scScript As New System.Text.StringBuilder

            Dim strVal1 As String
            strVal1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) & "QRImages\##IMGNAME##"
            strVal1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/ImageThumb/frmThumbNail.aspx" _
                & "?ImageName=" & Replace(strVal1, "\", "\\")
            strVal1 &= "&Width=180&Height=100"

            ' -- Image Load ----------------------------------------------------
            scScript.Append("DigitalImages_Load(0);" & vbNewLine)
            scScript.Append("function DigitalImages_Load(iRow) { " & vbNewLine)
            scScript.Append("  var sVal = '', iLength = 0, sPath = '';" & vbNewLine)
            scScript.Append("   iLength = getInteger(GetValueByID('hdImgDigitalImage_Length')); " & vbNewLine)
            scScript.Append("   if(iRow >= iLength)  return; " & vbNewLine)
            scScript.Append("   sVal = GetValueByID('hdDigitalImage_ImgName_' + iRow);" & vbNewLine)
            scScript.Append("   if(!IsBlank(sVal)) { " & vbNewLine)
            'scScript.Append("      sVal = strTrans('" & strVal1 & "','##IMGNAME##', sVal); " & vbNewLine)
            scScript.Append("      sVal = strTrans(GetValueByID('hdDigitalImage_ImgPath_' + iRow),'##IMGNAME##', sVal); " & vbNewLine)
            scScript.Append("      SetAttributeByID('ImgDigitalImage_ImgName_' + iRow, '', 'src', sVal); " & vbNewLine)
            scScript.Append("      iRow++; " & vbNewLine)
            scScript.Append("      if(iRow < iLength) setTimeout( function() {DigitalImages_Load(iRow);},20); " & vbNewLine)
            scScript.Append("   } " & vbNewLine)
            scScript.Append("}  " & vbNewLine)
            ' -----------------------------------------------------------------
            Return scScript
        End Function
#End Region

#Region " Test Report "
        Private Sub LoadQRItemDetails_TestReport()
            If intPOTestReportMode > 5 Then Exit Sub
            Dim strView As String

            ' ----- Load Applicanle Activities ---------------------------------
            strView = " SELECT POTnA.ActivityID, gd.MainDescr As ActivityDs, POHdr.CustomerID, POItemDtl.ItemID, " & _
                "       " & IIf(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~82") > 0, " ISNULL(POHdr.VendorID,'') As VendorID, ", "") & _
                " MAX(ISNULL(POItemHdr.ExtendedDt, ISNULL(POItemHdr.DeliveryDt,ISNULL(POItemHdr.ConfirmDelDt,POItemDtl.EndDt)))) As DeliveryDt " & _
                " FROM POTnA " & _
                " INNER Join GenMst gd on gd.GenID = '045' And gd.pGenRowID = PoTnA.ActivityID   " & _
                " INNER Join POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID   " & _
                " INNER Join POItemHdr on POItemHdr.pRowID = POItemDtl.PoItemHdrID   " & _
                " INNER Join POHdr on POHdr.pRowID = POItemHdr.POID     " & _
                " INNER JOIN QRPOItemDtl QRItem on QRItem.POItemDtlRowID = POItemDtl.pRowID " & _
                " WHERE ISNULL(gd.numVal3,0) in (1,7) AND QRItem.QRPOItemHdrID = '" & Trim(strQRPOItemHdrID) & "' " & _
                " GROUP BY POTnA.ActivityID, gd.MainDescr, POHdr.CustomerID," & _
                " " & IIf(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~82") > 0, " ISNULL(POHdr.VendorID,''), ", "") & " POItemDtl.ItemID "
            ' ------------------------------------------------------------------

            ' ----- Load Test Reports ------------------------------------------
            strQry = " SELECT d.ActivityID, d.ActivityDs, d.DeliveryDt, " & _
                " ISNULL(TR.pRowID,'') As pRowID, ISNULL(TR.POTnARowID,'') As POTnARowID, TR.TestDt, TR.ValidUpto, " & _
                " ISNULL(TR.TestReportName,'') As TestReportName, ISNULL(TR.FileExtn,'') As FileExtn, ISNULL(TR.TestRemarks,'') As TestRemarks, " & _
                " IsExpired = (CASE WHEN TR.pRowID is not null AND DATEDIFF(dd, d.DeliveryDt, TR.ValidUpto) >= 0 THEN 0 ELSE 1 END), " & _
                " ISNULL((Select Top 1 ft.FileIcon From FileTypes ft Where ft.FileExtn = Upper(TR.FileExtn)),'') As FileIcon " & _
                " FROM (" & strView & ") d " & _
                " " & IIf(intPOTestReportMode > 1, "INNER", "LEFT") & " JOIN POTnATestReportValidEx TR on d.CustomerID = TR.CustomerID " & _
                "           " & IIf(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~82") > 0, " And ISNULL(d.VendorID,'') = ISNULL(TR.VendorID,'') ", "") & _
                "       AND d.ItemID = TR.ItemID AND d.ActivityID = TR.ActivityID " & _
                " ORDER BY ActivityDs, pRowID "
            ' ------------------------------------------------------------------

            DataSet = CommonFxn.GetData(strQry)
            If IsNothing(DataSet) OrElse DataSet.Tables.Count < 1 Then Return
            dtTestReports = DataSet.Tables(0)
        End Sub

        Public Sub DisplayQRItemDetails_TestReport()
            If intPOTestReportMode > 5 OrElse IsNothing(dtTestReports) OrElse dtTestReports.Rows.Count < 1 Then Exit Sub

            Dim strValidDate, strAnchor, strFile, strFile1 As String
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "QRItemDetails_TestReport")

            ' ================= Table Caption =======================================================
            Response.Write("<table name='exHdrQRItemDetails_TestReport' id='exHdrQRItemDetails_TestReport' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='600px' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "QRItemDetails_TestReport" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgQRItemDetails_TestReport' id='exImgQRItemDetails_TestReport' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='8' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='anctblQRItemDetails_TestReport' name='anctblQRItemDetails_TestReport' " _
                        & " href='javascript:ShowTree(" & Chr(34) & "QRItemDetails_TestReport" & Chr(34) & ")' " _
                        & " class='questions Bold SmallCaps'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~154"))
            If Not IsNothing(dtTestReports) Then If dtTestReports.Rows.Count > 0 Then Response.Write(" [" & Format(dtTestReports.Rows.Count, "##,##0") & "]")
            Response.Write("</a></td>")

            ' ---- Top ----------------------------------------------------
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderRightSilver BorderTopSilver BorderLeftWhite'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~39") & "</a>&nbsp;")
            Response.Write("</td>")
            ' -------------------------------------------------------------
            Response.Write("</tr>")
            ' =======================================================================================

            ' ================= Test Report Table ===================================================
            Response.Write("<tr id = 'exQRItemDetails_TestReport' name = 'exQRItemDetails_TestReport' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td colspan='10' class='silver'>")

            ' ----- Header --------------------------------------------------
            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr height='24' class='white'>")
            Response.Write("<td nowrap width='2%' align='center' valign='middle' class='BorderLeftSilver BorderRightWhite BorderTopWhite Silver questext2 Bold'>&nbsp;" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~245"), " ", "<br />") & "&nbsp;</td>")
            Response.Write("<td nowrap width='18%' align='center' valign='middle' class='BorderRightWhite Silver BorderTopWhite questext2 Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~37") & "&nbsp;</td>")
            Response.Write("<td nowrap width='30%' align='center' valign='middle' class='BorderRightWhite Silver BorderTopWhite questext2 Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~250") & "&nbsp;</td>")
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderRightWhite Silver BorderTopWhite questext2 Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~251") & "&nbsp;</td>")
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderRightWhite Silver BorderTopWhite questext2 Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~252") & "&nbsp;</td>")
            Response.Write("<td nowrap width='30%' align='center' valign='middle' class='BorderRightSilver Silver BorderTopWhite questext2 Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~52") & "&nbsp;</td>")
            Response.Write("</tr>")
            ' ---------------------------------------------------------------

            ' ----- Details -------------------------------------------------
            For intLoop = 0 To dtTestReports.Rows.Count - 1

                strValidDate = "" : strAnchor = ""
                If Trim(dtTestReports.Rows(intLoop).Item("pRowID")) <> "" Then
                    strValidDate = CommonFxn.DateCheck.DateToString(dtTestReports.Rows(intLoop).Item("ValidUpto"))
                End If
                Response.Write("<tr height='24' class='white'>")

                '' SR.No
                Response.Write("<td nowrap width='2%' align='right' valign='middle' class='BorderLeftSilver BorderRight BorderTop questext2'>&nbsp;" & (intLoop + 1) & "&nbsp;</td>")

                '' Activity
                Response.Write("<td nowrap width='18%' align='left' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                Response.Write("" & Replace(Trim(dtTestReports.Rows(intLoop).Item("ActivityDs")), "'", "&#39;"))
                Response.Write("&nbsp;</td>")

                '' Test Report Name
                Response.Write("<td nowrap width='30%' align='left' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")

                'File Icon
                strFile = "" : strFile1 = ""
                If Trim(dtTestReports.Rows(0).Item("FileExtn")) <> "" Then
                    If Trim(dtTestReports.Rows(0).Item("FileIcon")) <> "" Then
                        strFile = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) & "images/" & Trim(dtTestReports.Rows(0).Item("FileIcon"))
                    Else : strFile = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/clip.gif"
                    End If
                    'strFile1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Output/TestReport/" & Trim(dtTestReports.Rows(0).Item("pRowID")) & "." & Trim(dtTestReports.Rows(0).Item("FileExtn"))
                    'Response.Write("<img style='CURSOR: pointer' alt='View Test Report' src='" & strFile & "' onclick='window.open(" & Chr(34) & strFile1 & Chr(34) & ")'/>")
                End If
                If Trim(dtTestReports.Rows(intLoop).Item("pRowID")) <> "" Then
                    Response.Write(Replace(Trim(dtTestReports.Rows(intLoop).Item("TestReportName")), "'", "&#39;"))
                Else : Response.Write("&nbsp;<span class='ErrorMessage Bold'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~22") & "</span>")
                End If
                Response.Write("&nbsp;</td>")

                '' Test Date
                Response.Write("<td nowrap width='10%' align='left' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                Response.Write(CommonFxn.DateCheck.DateToString(dtTestReports.Rows(intLoop).Item("TestDt")))
                Response.Write("&nbsp;</td>")


                '' Validity
                Response.Write("<td nowrap width='10%' align='left' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                If Trim(dtTestReports.Rows(intLoop).Item("pRowID")) <> "" Then
                    Response.Write(IIf(strValidDate = "", "None", "<b>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~253") & "</b>&nbsp;" & Replace(strValidDate, "'", "&#39;")))
                End If
                Response.Write("&nbsp;</td>")

                '' Remarks
                Response.Write("<td nowrap width='30%' align='left' valign='middle' class='BorderRightSilver BorderTop questext2'>&nbsp;")
                Response.Write(Trim(dtTestReports.Rows(intLoop).Item("TestRemarks")))
                Response.Write("&nbsp;</td>")
                Response.Write("</tr>")
            Next
            ' ---------------------------------------------------------------
            Response.Write("</table>")

            Response.Write("</td>")
            Response.Write("</tr>")
            '==============End Test Report Table ===================================================

            Response.Write("<tr>")
            Response.Write("<td colspan='10' nowrap align='left' class='BorderTopSilver'>&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("</table>")
        End Sub
#End Region

#Region " QR Param "
        Public Sub DisplayQRParamDetails()
            If Val(strRecType) > 0 AndAlso Val(strRecType.Substring(0, 1)) < 1 Then Exit Sub
            Dim strValue As String

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "QRItemDetails_QRParam")

            ' ================= Table Caption =======================================================
            Response.Write("<table name='exHdrQRItemDetails_QRParam' id='exHdrQRItemDetails_QRParam' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "QRItemDetails_QRParam" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgQRItemDetails_QRParam' id='exImgQRItemDetails_QRParam' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='7' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='anctblQRItemDetails_QRParam' name='anctblQRItemDetails_QRParam' " _
                        & " href='javascript:ShowTree(" & Chr(34) & "QRItemDetails_QRParam" & Chr(34) & ")' " _
                        & " class='questions Bold SmallCaps'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~12"))
            Response.Write("</a></td>")

            Response.Write("<td id = 'exQRItemDetails_QRParam' name = 'exQRItemDetails_QRParam' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' " & _
                " width = '1%' nowrap align='right' valign='middle' class='BorderRightSilver BorderLeftWhite BorderTopSilver'>&nbsp;")
            Response.Write("&nbsp;</td>")

            ' ---- Top ----------------------------------------------------
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderRightSilver BorderTopSilver BorderLeftWhite'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~39") & "</a>&nbsp;")
            Response.Write("</td>")
            ' -------------------------------------------------------------
            Response.Write("</tr>")
            ' =======================================================================================

            strValue = QRParamFxn.DisplayQRParamDetails(True)
            If Trim(strValue) <> "" Then
                Response.Write("<tr id = 'exQRItemDetails_QRParam' name = 'exQRItemDetails_QRParam' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
                Response.Write("<td width = '100%' colspan='10' class='BorderLeftSilver BorderRightSilver BorderTopSilver'>")
                Response.Write(strValue & "</td></tr>")
            End If

            Response.Write("<tr><td colspan='10' nowrap align='left' class='BorderTopSilver'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub
#End Region

#Region " QR Fitness "
        Public Sub DisplayQRFitnessDetails()
            If Val(strRecType) > 0 AndAlso Val(strRecType.Substring(0, 1)) < 1 Then Exit Sub
            If CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~51~95") > 0 Then Exit Sub
            Dim strValue As String

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "QRItemDetails_QRFitness")

            ' ================= Table Caption =======================================================
            Response.Write("<table name='exHdrQRItemDetails_QRFitness' id='exHdrQRItemDetails_QRFitness' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "QRItemDetails_QRFitness" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgQRItemDetails_QRFitness' id='exImgQRItemDetails_QRFitness' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='7' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='anctblQRItemDetails_QRFitness' name='anctblQRItemDetails_QRFitness' " _
                        & " href='javascript:ShowTree(" & Chr(34) & "QRItemDetails_QRFitness" & Chr(34) & ")' " _
                        & " class='questions Bold SmallCaps'>")
            Response.Write("Internal Test (Lighting & Lamp)")
            Response.Write("</a></td>")

            Response.Write("<td id = 'exQRItemDetails_QRFitness' name = 'exQRItemDetails_QRFitness' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' " & _
                " width = '1%' nowrap align='right' valign='middle' class='BorderRightSilver BorderLeftWhite BorderTopSilver'>&nbsp;")
            Response.Write("&nbsp;</td>")

            ' ---- Top ----------------------------------------------------
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderRightSilver BorderTopSilver BorderLeftWhite'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~39") & "</a>&nbsp;")
            Response.Write("</td>")
            ' -------------------------------------------------------------
            Response.Write("</tr>")
            ' =======================================================================================

            strValue = QRFitnessFxn.DisplayQRFitnessDetails(True)
            If Trim(strValue) <> "" Then
                Response.Write("<tr id = 'exQRItemDetails_QRFitness' name = 'exQRItemDetails_QRFitness' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
                Response.Write("<td width = '100%' colspan='10' class='BorderLeftSilver BorderRightSilver BorderTopSilver'>")
                Response.Write(strValue & "</td></tr>")
            End If

            Response.Write("<tr><td colspan='10' nowrap align='left' class='BorderTopSilver'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub
#End Region

#Region " Product Specification "
        Private Sub LoadQRItemDetails_ProductSpecification()
            If intProdSpecs = 7 Then Return
            Dim sSql As String

            '----- Build Query ------------------------------------------------
            sSql = " SELECT QRSpec.ProdSpecsID, QRSpec.pRowID, QRSpec.Descr As ProdSpecsFinding, " & _
                " ISNULL(QRSpec.SampleSizeID,'" & Trim(sDefaultSampleSize) & "') As SampleSizeID, ISNULL(QRSpec.SampleSizeValue, 0) As SampleSizeIDValue, " & _
                " ISNULL(QRSpec.InspectionResultID,'') As InspectionResultID, 0 As recDirty " & _
                " FROM QRPOItemDtl_ProdSpecs QRSpec " & _
                " WHERE QRSpec.QRPOItemHdrID = '" & Trim(strQRPOItemHdrID) & "' " & _
                " ORDER BY ProdSpecsID "

            sSql &= "        " & Chr(253) & "      " & _
               " SELECT POSpecs.ProdSpecsID, gdSpecs.SizeGroupDescr As ProdSpecsDs, gdSpecs.SeqNo, POSpecs.Descr As ProdSpecsValue " & _
               " FROM QRPOItemDtl QRItem " & _
               " INNER JOIN POItemDtl on POItemDtl.pRowID = QRItem.POItemDtlRowID " & _
               " INNER JOIN POItemHdrProdSpecs POSpecs on POSpecs.POItemHdrID = POItemDtl.PoItemHdrID   " & _
               " INNER JOIN GenSizeGroupMst gdSpecs on gdSpecs.pRowID = POSpecs.ProdSpecsID " & _
               " WHERE QRItem.QRPOItemHdrID  = '" & Trim(strQRPOItemHdrID) & "' " & _
               " GROUP BY POSpecs.ProdSpecsID, gdSpecs.SizeGroupDescr, gdSpecs.SeqNo, POSpecs.Descr " & _
               " ORDER BY gdSpecs.SeqNo, POSpecs.ProdSpecsID "
            '------------------------------------------------------------------
            DataSet = CommonFxn.GetData(sSql)
            If IsNothing(DataSet) OrElse DataSet.Tables.Count < 2 Then
                intProdSpecs = 7 : Return
            End If
            dtQRProdSpecs = DataSet.Tables(0)
            dtPOProdSpecs = DataSet.Tables(1)

            If dtPOProdSpecs.Rows.Count < 1 OrElse dtQRProdSpecs.Rows.Count < 1 Then intProdSpecs = 7
            'If dtPOProdSpecs.Rows.Count < 1 OrElse (intProdSpecs = 1 AndAlso dtQRProdSpecs.Rows.Count < 1) Then intProdSpecs = 7
        End Sub

        Public Sub DisplayQRItemDetails_ProductSpecification()
            If intProdSpecs = 7 Then Return
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "QRItemDetails_ProdSpecs")

            ' ================= Table Caption =======================================================
            Response.Write("<table name='exHdrQRItemDetails_ProdSpecs' id='exHdrQRItemDetails_ProdSpecs' " & _
                " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " & _
                " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                " onclick='ShowTreeByID(" & Chr(34) & "QRItemDetails_ProdSpecs" & Chr(34) & ")' " & _
                " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                        & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                " name='exImgQRItemDetails_ProdSpecs' id='exImgQRItemDetails_ProdSpecs' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='6' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='anctblQRItemDetails_ProdSpecs' name='anctblQRItemDetails_ProdSpecs' " & _
                " href='javascript:ShowTreeByID(" & Chr(34) & "QRItemDetails_ProdSpecs" & Chr(34) & ")' " & _
                " class='questions Bold SmallCaps'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~257"))
            If Not IsNothing(dtQRProdSpecs) Then If dtQRProdSpecs.Rows.Count > 0 Then Response.Write(" [" & Format(dtQRProdSpecs.Rows.Count, "##,##0") & "]")
            Response.Write("</a></td>")

            ' ---- Inspection Results -------------------------------------
            Response.Write("<td nowrap width='1%' id='exQRItemDetails_ProdSpecs_0' name='exQRItemDetails_ProdSpecs_0' align='right' valign='middle' class='BorderTopSilver BorderLeftWhite Bold' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~136") & "&nbsp;</td>")

            Response.Write("<td width='5%' nowrap id='exQRItemDetails_ProdSpecs_1' name='exQRItemDetails_ProdSpecs_1' align='left' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("&nbsp;" & Trim(dtQRItemHdr.Rows(0).Item("ProdSpec_InspectionResultDescr")))
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Top ----------------------------------------------------
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderRightSilver BorderTopSilver BorderLeftWhite'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~39") & "</a>&nbsp;")
            Response.Write("</td>")
            ' -------------------------------------------------------------
            Response.Write("</tr>")
            ' =======================================================================================

            ' ================= Product Specification Tables ========================================
            Response.Write("<tr>")
            Response.Write("<td colspan='10' width='100%' valign='top' class='BorderLeftSilver BorderRightSilver'>")
            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr id='exQRItemDetails_ProdSpecs_2' name='exQRItemDetails_ProdSpecs_2' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            ' Sr No.
            Response.Write("<td nowrap width='1%' align='right' valign='top' class='BorderRightSilver BorderTopSilver questext2 silver Bold'>&nbsp;</td>")

            ' Parameter
            Response.Write("<td width='20%' align='left' valign='top' class='BorderRightSilver BorderTopSilver silver questext2 Bold'>&nbsp;")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~314") & "&nbsp;</td>")

            ' Specification
            Response.Write("<td width='28%' align='left' valign='top' class='BorderRightSilver BorderTopSilver silver questext2 Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~54") & "&nbsp;</td>")

            ' Finding
            Response.Write("<td width='30%' align='left' valign='top' class='BorderRightSilver BorderTopSilver questext2 silver Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~233") & "&nbsp;</td>")

            ' Sample Size
            Response.Write("<td width='10%' align='left' valign='top' class='BorderRightSilver BorderTopSilver questext2 silver Bold'>")
            Response.Write("&nbsp;" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~231"), " ", "<br />") & "&nbsp;")
            Response.Write("</td>")

            ' Result
            Response.Write("<td width='10%' align='left' valign='top' class='BorderTopSilver questext2 silver Bold'>")
            Response.Write("&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~136") & "&nbsp;")
            Response.Write("</td>")

            Response.Write("</tr>")
            ' -------------------------------------------------------

            Dim iLoop, iSr As Integer
            Dim sProdSpecID, sValue As String
            Dim blnPrinted As Boolean
            Dim drQRProdSpecs() As DataRow

            ' -- Details --------------------------------------------
            iLoop = 0 : iSr = 0
            While iLoop < dtPOProdSpecs.Rows.Count
                sProdSpecID = Trim(dtPOProdSpecs.Rows(iLoop).Item("ProdSpecsID"))
                blnPrinted = False
                drQRProdSpecs = dtQRProdSpecs.Select("ProdSpecsID = '" & sProdSpecID & "'")
                Do While iLoop < dtPOProdSpecs.Rows.Count AndAlso Trim(dtPOProdSpecs.Rows(iLoop).Item("ProdSpecsID")) = sProdSpecID

                    Response.Write("<tr id='exQRItemDetails_ProdSpecs_" & (iLoop + 3) & "' name='exQRItemDetails_ProdSpecs_" & (iLoop + 3) & "' " _
                        & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
                    ' Sr No.
                    Response.Write("<td nowrap width='1%' align='right'  valign='top' class='BorderRight" & IIf(blnPrinted, "", " BorderTop") & " questext2'>&nbsp;")
                    If Not blnPrinted Then Response.Write("" & (iSr + 1) & ".")
                    Response.Write("</td>")

                    ' Parameter
                    Response.Write("<td width='20%' align='left' valign='top' class='BorderRight" & IIf(blnPrinted, "", " BorderTop") & " questext2'> ")
                    If Not blnPrinted Then Response.Write("" & Trim(dtPOProdSpecs.Rows(iLoop).Item("ProdSpecsDs")) & "")
                    Response.Write("&nbsp;</td>")

                    ' Specification
                    Response.Write("<td width='28%' align='left' valign='top' class='BorderRight BorderTop questext2'>")
                    Response.Write("" & Trim(dtPOProdSpecs.Rows(iLoop).Item("ProdSpecsValue")) & "")
                    Response.Write("&nbsp;</td>")

                    ' Finding
                    Response.Write("<td width='30%' align='left' valign='top' class='BorderRight" & IIf(blnPrinted, "", " BorderTop") & " questext2' >")
                    If Not blnPrinted Then
                        sValue = "" : If drQRProdSpecs.Length > 0 Then sValue = Trim(drQRProdSpecs(0).Item("ProdSpecsFinding"))
                        Response.Write(FrontObject.FixJSText(sValue))
                    Else : Response.Write("&nbsp;")
                    End If
                    Response.Write("</td>")

                    ' Sample Size 
                    Response.Write("<td width='10%' align='left' valign='top' class='BorderRight" & IIf(blnPrinted, "", " BorderTop") & " questext2' >")
                    If Not blnPrinted AndAlso Trim(drQRProdSpecs(0).Item("ProdSpec_SampleSizeDescr")) <> "" Then : Response.Write(Trim(drQRProdSpecs(0).Item("ProdSpec_SampleSizeDescr")) & "(" & Val(drQRProdSpecs(0).Item("ProdSpec_SampleSizeNumVal")) & ")")
                    Else : Response.Write("&nbsp;")
                    End If
                    Response.Write("</td>")

                    ' Result
                    Response.Write("<td width='10%' align='left' valign='top' class='" & IIf(blnPrinted, "", " BorderTop") & " questext2'>&nbsp;")
                    If Not blnPrinted Then Response.Write(Trim(drQRProdSpecs(0).Item("ProdSpec_InspectionResultDescr")))

                    Response.Write("</td>")
                    Response.Write("</tr>")
                    blnPrinted = True : iLoop += 1
                Loop
                iSr += 1
            End While
            ' -------------------------------------------------------
            Response.Write("</table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            '==============End Product Specification Table ===========================================
            Response.Write("<tr>")
            iLoop += 4

            ' ---- Remarks ------------------------------------------------
            If (Trim(dtQRItemHdr.Rows(0).Item("ProductSpecification_Remark")) <> "") Then
                Response.Write("<tr id = 'exQRItemDetails_ProdSpecs_" & iLoop & "' name = 'exQRItemDetails_ProdSpecs_" & iLoop & "' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
                Response.Write("<td colspan='10' align='left' class='BorderLeftSilver BorderRightSilver BorderTop questext2 Bold'>")
                Response.Write("&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~52") & "&nbsp;</td>")
                Response.Write("</tr>")
                iLoop += 1
           
                Response.Write("<tr id = 'exQRItemDetails_ProdSpecs_" & iLoop & "' name = 'exQRItemDetails_ProdSpecs_" & iLoop & "' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderLeftSilver'>&nbsp;</td>")
                Response.Write("<td colspan='9' align='left' class='BorderRightSilver questext2'>")
                Response.Write(Trim(dtQRItemHdr.Rows(0).Item("ProductSpecification_Remark")))
                Response.Write("</td>")
                Response.Write("</tr>")
                iLoop += 1
            End If

            ' -------------------------------------------------------------
            Response.Write("<td colspan='10' nowrap align='left' class='BorderTopSilver FourPX'>")
            Response.Write("<input type='hidden' id='hdQRItemDetails_ProdSpecs_Length' name='hdQRItemDetails_ProdSpecs_Length' value='" & iLoop & "' />")
            Response.Write("<input type='hidden' id='hdQRItemDetails_ProdSpecs_EditableRows' name='hdQRItemDetails_ProdSpecs_EditableRows' value='" & iSr & "' />")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            Response.Write("</table>")
        End Sub
#End Region

#Region " More Parameters "
        Private Sub LoadQRItemDetails_MoreParameters()
            If intMoreParamFormat < 1 Then Return
            Dim sSql As String

            '----- Load Parameter Defination ----------------------------------
            sSql = " SELECT GroupID, GroupDescr, SubGroupID, SubGroupDescr, ObjType, ISNULL(Options,'') As Options, " & _
                " ISNULL(AdditionalSetting,'') AS AdditionalSetting, pRowID As MoreParamHdrRowID, " & _
                " ISNULL((SELECT COUNT(*) FROM QRPOItemMoreParamDtl d Where d.QRPOItemMoreParamHdrID = QRPOItemMoreParamHdr.pRowID),0) As DtlCount " & _
                " FROM QRPOItemMoreParamHdr " & _
                " WHERE Format = " & intMoreParamFormat & " " & _
                "   AND (ISNULL(ActivityType,'') = '' OR PATINDEX('%|" & Trim(dtHdr.Rows(0).Item("ActivityID")) & "|%', ISNULL(ActivityType,'')) > 0) " & _
                " ORDER BY GroupID, SubGroupID "
            DataSet = CommonFxn.GetData(sSql)
            If IsNothing(DataSet) OrElse DataSet.Tables.Count < 1 OrElse DataSet.Tables(0).Rows.Count < 1 Then intMoreParamFormat = 0 : Return
            dtQRMoreParamSpecs = DataSet.Tables(0)
            '------------------------------------------------------------------

            '----- Load More Parameter Specification --------------------------
            sSql = " SELECT v.* FROM (" & _
                "   SELECT Dtl.pRowID, ISNULL(sysDtl.pRowID, '') As MoreParamDtlRowID, sysHdr.pRowID As MoreParamHdrRowID, " & _
                "   ISNULL(sysDtl.ObjectID,'') As ObjectID, ISNULL(sysDtl.ObjectDescr,'') As sysObjectDescr, " & _
                "   ObjectDescr = (CASE WHEN ISNULL(Dtl.ObjectDescr,'') <> '' THEN ISNULL(Dtl.ObjectDescr,'') ELSE ISNULL(sysDtl.ObjectDescr,'') END), " & _
                "   ISNULL(sysDtl.AddOnInfo,'') As AddOnInfo," & _
                "   ISNULL(Dtl.numVal,0) As numVal, ISNULL(Dtl.chrVal1,'') As chrVal1, ISNULL(Dtl.chrVal2,'') As chrVal2," & _
                "   ISNULL(sysDtl.Seq, 999) As Seq, 0 As recDirty" & _
                "   FROM QRPOItemMoreParamDtl_Save Dtl " & _
                "   INNER JOIN QRPOItemMoreParamHdr sysHdr on sysHdr.pRowID = Dtl.QRPOItemMoreParamHdrID " & _
                "   LEFT JOIN QRPOItemMoreParamDtl sysDtl on sysDtl.pRowID = Dtl.QRPOItemMoreParamDtlID " & _
                "   WHERE Dtl.QRPOItemHdrID = '" & Trim(strQRPOItemHdrID) & "' AND sysHdr.Format = " & intMoreParamFormat & " " & _
                "           AND (ISNULL(sysHdr.ActivityType,'') = '' OR PATINDEX('%|" & Trim(dtHdr.Rows(0).Item("ActivityID")) & "|%', ISNULL(sysHdr.ActivityType,'')) > 0) " & _
                " ) v " & _
                " ORDER BY v.MoreParamHdrRowID, v.Seq "
            DataSet = CommonFxn.GetData(sSql)
            If IsNothing(DataSet) OrElse DataSet.Tables.Count < 1 Then
                intMoreParamFormat = 0 : Return
            End If
            dtQRMoreParam = DataSet.Tables(0)
            '------------------------------------------------------------------
        End Sub

        Public Sub DisplayQRItemDetails_MoreParameters()
            If intMoreParamFormat < 1 OrElse IsNothing(dtQRMoreParamSpecs) OrElse dtQRMoreParamSpecs.Rows.Count < 1 OrElse dtQRMoreParam.Rows.Count < 1 Then Return
            Dim strGroupType, strGroupID, strGroupDescr, strSubGroupID, strSubGroupDescr As String
            Dim iCount As Integer

            ' ================= Table Caption =======================================================
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "QRItemDetails_MoreParameters")
            Response.Write("<table name='exHdrQRItemDetails_MoreParameters' id='exHdrQRItemDetails_MoreParameters' " & _
                " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " & _
                " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                " onclick='ShowTreeByID(" & Chr(34) & "QRItemDetails_MoreParameters" & Chr(34) & ")' " & _
                " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                        & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                " name='exImgQRItemDetails_MoreParameters' id='exImgQRItemDetails_MoreParameters' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='8' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='anctblQRItemDetails_MoreParameters' name='anctblQRItemDetails_MoreParameters' " & _
                " href='javascript:ShowTreeByID(" & Chr(34) & "QRItemDetails_MoreParameters" & Chr(34) & ")' " & _
                " class='questions Bold SmallCaps'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~158") & "</td>")

            ' ---- Top ----------------------------------------------------
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderRightSilver BorderTopSilver BorderLeftWhite'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~39") & "</a>&nbsp;")
            Response.Write("</td>")
            ' -------------------------------------------------------------
            Response.Write("</tr>")
            ' =======================================================================================

            ' ================= Product Specification Tables ========================================
            Response.Write("<tr>")
            Response.Write("<td colspan='10' id='exQRItemDetails_MoreParameters_0' name='exQRItemDetails_MoreParameters_0' width='100%' valign='top' " & _
                           " class='BorderLeftSilver BorderRightSilver' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            intLoop = 0 : strGroupType = "" : strGroupID = "" : strSubGroupID = "" : strSubGroupDescr = ""
            While intLoop < dtQRMoreParamSpecs.Rows.Count
                iCount = 0 : strGroupID = Trim(dtQRMoreParamSpecs.Rows(intLoop).Item("GroupID"))
                'strGroupDescr = Trim(dtQRMoreParamSpecs.Rows(intLoop).Item("GroupDescr"))
                strGroupDescr = Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "61~" & Trim(strGroupID) & "00"))
                '============== Heading Group ==========================================================
                Response.Write("<table name='exHdrQRItemDetails_GroupMoreParam" & strGroupID & "' id='exHdrQRItemDetails_GroupMoreParam" & strGroupID & "' " _
                    & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
                ' -- Plus / Minus Icon --------------------------------------------------------
                Response.Write("<tr class='lightsilver' height='24'>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver'>")
                Response.Write("&nbsp;<img style='cursor: pointer' " & _
                        " onclick='ShowTreeByID(" & Chr(34) & "QRItemDetails_GroupMoreParam" & strGroupID & Chr(34) & ")' " & _
                        " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/plus.gif' " & _
                        " name='exImgQRItemDetails_GroupMoreParam" & strGroupID & "' id='exImgQRItemDetails_GroupMoreParam" & strGroupID & "' />")
                Response.Write("</td>")
                ' -----------------------------------------------------------------------------

                ' -- Group Caption ------------------------------------------------------------
                Response.Write("<td nowrap colspan='9' align='left' valign='middle' class='BorderTopSilver'>")
                Response.Write("&nbsp;<a id='anctblQRItemDetails_GroupMoreParam" & strGroupID & "' name='anctblQRItemDetails_GroupMoreParam" & strGroupID & "' " & _
                     " href='javascript:ShowTreeByID(" & Chr(34) & "QRItemDetails_GroupMoreParam" & strGroupID & Chr(34) & ")' " & _
                     " class='questions Bold SmallCaps'>")
                Response.Write(strGroupDescr)
                Response.Write("</a>")
                Response.Write("</td>")
                ' -----------------------------------------------------------------------------

                Response.Write("</tr>")
                '=======================================================================================
                Do While intLoop < dtQRMoreParamSpecs.Rows.Count AndAlso strGroupID = Trim(dtQRMoreParamSpecs.Rows(intLoop).Item("GroupID"))
                    strSubGroupID = Trim(dtQRMoreParamSpecs.Rows(intLoop).Item("SubGroupID"))
                    'strSubGroupDescr = Trim(dtQRMoreParamSpecs.Rows(intLoop).Item("SubGroupDescr"))
                    strSubGroupDescr = Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "62~" & Trim(strGroupID) & Trim(strSubGroupID)))
                    strGroupType = strGroupID & strSubGroupID
                    '============= Sub Group Caption =======================================================
                    If strSubGroupDescr <> "" Then
                        Response.Write("<tr id='exQRItemDetails_GroupMoreParam" & strGroupID & "_" & iCount & "' name='exQRItemDetails_GroupMoreParam" & strGroupID & "_" & iCount & "' style='display:none'>")
                        Response.Write("<td id='tdMoreParam_SubGroupDescr_" & strGroupType & "' name='tdMoreParam_SubGroupDescr_" & strGroupType & "' colspan='10' nowrap class='BorderTopSilver questext2 Bold'>" & strSubGroupDescr & "</td>")
                        Response.Write("</tr>")
                        iCount += 1
                    End If
                    '=======================================================================================

                    '============= Sub Group Table =========================================================
                    Response.Write("<tr id='exQRItemDetails_GroupMoreParam" & strGroupID & "_" & iCount & "' name='exQRItemDetails_GroupMoreParam" & strGroupID & "_" & iCount & "' style='display:none'>")
                    Response.Write("<td id='tdMoreParam_Table_" & strGroupType & "' name='tdMoreParam_Table_" & strGroupType & "' colspan='10' valign='top' class='BorderTop'>")
                    Response.Write("<table id='MoreParam_Table_" & strGroupType & "' name='MoreParam_Table_" & strGroupType & "' cellspacing='0' cellpadding='1' width='100%' border='0'></table>")
                    Response.Write("<input type='hidden' name='hdMoreParam_Records" & strGroupType & "' id='hdMoreParam_Records" & strGroupType & "' />")
                    Response.Write("<input type='hidden' name='hdMoreParam_ListIndex" & strGroupType & "' id='hdMoreParam_ListIndex" & strGroupType & "' />")
                    Response.Write("</td>")
                    Response.Write("</tr>")
                    iCount += 1
                    '============= End Sub Group Table =====================================================
                    intLoop += 1
                    ''Loop
                Loop
                Response.Write("<tr><td colspan='10' class='BorderTopSilver FourPX'>")
                Response.Write("<input type='hidden' id='hdQRItemDetails_GroupMoreParam" & strGroupID & "_Length' name='hdQRItemDetails_GroupMoreParam" & strGroupID & "_Length' value='" & iCount & "' />")
                Response.Write("&nbsp;</td></tr>")
                Response.Write("</table>")
                ' -------------------------------------------------------------------------
            End While
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td colspan='10' nowrap align='left' class='NinePX'>")
            Response.Write("<input type='hidden' id='hdQRItemDetails_MoreParameters_Length' name='hdQRItemDetails_MoreParameters_Length' value='1' />")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            Response.Write("</table>")
        End Sub

        Private Function BuildJScript_QRItemDetails_MoreParameters() As System.Text.StringBuilder
            If intMoreParamFormat < 1 OrElse IsNothing(dtQRMoreParamSpecs) OrElse dtQRMoreParamSpecs.Rows.Count < 1 OrElse IsNothing(dtQRMoreParam) Then Return New Text.StringBuilder("")
            Dim scScript As New System.Text.StringBuilder

            Dim iNumVal, iTestReportStatus, iPackingCarton As Integer
            Dim sChrVal1, sChrVal2, sAddOnInfo, strOptions As String
            Dim drSys() As DataRow
            Page.ClientScript.RegisterClientScriptInclude("InspectionReportEntryMoreParam_JS", "Scripts/InspectionReportEntryMoreParam.js")

            scScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~281") & vbNewLine)

            ' ---------- Put Heading ----------------------------------------------------------------------
            scScript.Append(" MoreParam_setVars(" & intMode & ", " & CommonFxn.User.ScreenType & "); " & vbNewLine)
            ' ---------------------------------------------------------------------------------------------

            ' ---------- Display Rows ---------------------------------------------------------------------
            iPackingCarton = -2
            scScript.Append(" function QRItemDetails_MoreParameters_Display() { " & vbNewLine)
            For intLoop = 0 To dtQRMoreParam.Rows.Count - 1
                drSys = dtQRMoreParamSpecs.Select("MoreParamHdrRowID = '" & Trim(dtQRMoreParam.Rows(intLoop).Item("MoreParamHdrRowID")) & "' ")
                If drSys.Length < 1 Then Continue For

                iNumVal = Val(dtQRMoreParam.Rows(intLoop).Item("numVal"))
                'If Trim(dtQRMoreParam.Rows(intLoop).Item("pRowID")) = "" Then
                '    iNumVal = FrontObject.FindFirstValue(Trim(drSys(0).Item("Options")))
                'End If

                sChrVal1 = Trim(dtQRMoreParam.Rows(intLoop).Item("chrVal1"))
                sChrVal2 = Trim(dtQRMoreParam.Rows(intLoop).Item("chrVal2"))
                sAddOnInfo = Mid(Trim(dtQRMoreParam.Rows(intLoop).Item("AddOnInfo")), 6)

                '' Special Handling
                Select Case Mid(Trim(dtQRMoreParam.Rows(intLoop).Item("AddOnInfo")), 1, 5)
                    Case "$!01|"             '' Brand
                        If Trim(dtQRMoreParam.Rows(intLoop).Item("pRowID")) = "" Then sChrVal1 = Trim(dtQRItemHdr.Rows(0).Item("BrandDescr"))
                    Case "$!02|"             '' Washcare Images
                        '' -- Do Nothing --
                    Case "$!03|"             '' Lab Test
                        '' Load Test Report Applicability, Availability, and Status => Show as Message
                        iTestReportStatus = 0
                        If Trim(sAddOnInfo) <> "" Then
                            iTestReportStatus = FrontObject.RetrieveInfo("", "", "[dbo].[GetQRItemTestReportStatus] ('" & Trim(strQRPOItemHdrID) & "', '" & Trim(sAddOnInfo) & "')")
                        End If
                        If iTestReportStatus = 1 Then
                            sAddOnInfo = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~22") & "|" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.HourglassMinus)
                        ElseIf iTestReportStatus = 2 Then
                            sAddOnInfo = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~31") & "|" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AlertIcon)
                        ElseIf iTestReportStatus = 3 Then
                            sAddOnInfo = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~32") & "|" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptIcon)
                        Else : sAddOnInfo = "|"
                        End If
                        If Trim(dtQRMoreParam.Rows(intLoop).Item("pRowID")) = "" Then
                            iNumVal = IIf(iTestReportStatus < 1, 0, IIf(iTestReportStatus > 2, 1, 9))
                        End If
                End Select

                strOptions = Trim(drSys(0).Item("Options"))
                Select Case Trim(drSys(0).Item("ObjType"))
                    Case "RDL_DSR", "RDL_DSR_HD", "RDL_DSR_ICO", "RDL_DSR_TXT", "RDL_COLOR_CODE"         '' Extract And Set Message
                        strOptions = GetMoreParam_OptionList(strOptions)
                        If Trim(drSys(0).Item("ObjType")) <> "RDL_COLOR_CODE" Then sChrVal2 = FrontObject.FindFromRadioList(strOptions, iNumVal, 2)
                        If Trim(drSys(0).Item("ObjType")) = "RDL_DSR_HD" Then iPackingCarton = iNumVal
                    Case "RDL_TXTIN"        '' Extract Selected Radio Descr
                        If Trim(dtQRMoreParam.Rows(intLoop).Item("pRowID")) = "" Then
                            sChrVal1 = FrontObject.FindFromRadioList(Trim(drSys(0).Item("Options")), iNumVal, 0)
                        End If
                End Select

                strValue = ""
                If Trim(dtQRMoreParam.Rows(intLoop).Item("ObjectDescr")) = Trim(dtQRMoreParam.Rows(intLoop).Item("sysObjectDescr")) Then
                    strValue = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "63~" & Trim(dtQRMoreParam.Rows(intLoop).Item("MoreParamDtlRowID")).Substring(5, 5))
                End If
                If Trim(strValue) = "" Then strValue = dtQRMoreParam.Rows(intLoop).Item("ObjectDescr")

                scScript.Append(" MoreParam_addItem('" & Trim(drSys(0).Item("GroupID")) & Trim(drSys(0).Item("SubGroupID")) & "', " & _
                    " '" & Trim(dtQRMoreParam.Rows(intLoop).Item("ObjectID")) & "', " & _
                    " '" & FrontObject.FixJSText(strValue) & "', " & _
                    " '" & Trim(drSys(0).Item("ObjType")) & "', " & _
                    " '" & FrontObject.FixJSText(Trim(strOptions)) & "', " & _
                    " '" & Trim(drSys(0).Item("AdditionalSetting")) & "', " & _
                    " '" & Replace(Trim(sAddOnInfo), "'", "&#39;") & "', " & _
                    " " & iNumVal & ",  " & _
                    " '" & FrontObject.FixJSText(Trim(sChrVal1)) & "', " & _
                    " '" & FrontObject.FixJSText(Trim(sChrVal2)) & "', " & _
                    " '" & Trim(dtQRMoreParam.Rows(intLoop).Item("MoreParamHdrRowID")) & "', " & _
                    " '" & Trim(dtQRMoreParam.Rows(intLoop).Item("MoreParamDtlRowID")) & "', " & _
                    " '" & Trim(dtQRMoreParam.Rows(intLoop).Item("pRowID")) & "');" & vbNewLine)
            Next
            If iPackingCarton > -2 Then scScript.Append("jsMoreParam_SetPackingCartonRadio_DisplayFields(" & iPackingCarton & ", 2);" & vbNewLine)
            scScript.Append("}" & vbNewLine)
            scScript.Append("setTimeout('QRItemDetails_MoreParameters_Display()', 4000);" & vbNewLine)
            ' ---------------------------------------------------------------------------------------------
            Return scScript
        End Function

        Private Function GetMoreParam_OptionList(ByVal sOptions As String) As String
            Dim arrOpt(), arrOptions(), strTemp As String
            Dim iLoop As Integer
            If Trim(sOptions) = "" Then Return ""

            arrOpt = Split(Trim(sOptions), "|")
            For iLoop = 0 To arrOpt.Length - 1
                arrOptions = Split(arrOpt(iLoop), "~")
                If arrOptions.Length < 3 OrElse Trim(arrOptions(2)) = "" Then Continue For
                strTemp = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, Replace(Trim(arrOptions(2)), "_", "~"))
                If Trim(strTemp) <> "" Then sOptions = Replace(sOptions, Trim(arrOptions(2)), Trim(strTemp))
            Next
            Return sOptions
        End Function
#End Region

#Region " Fabic Inspection "
        Private Sub LoadQRItemDetails_FabricInspection()
            If intFabricInspection = 7 Then Exit Sub
            Dim sSql As String

            '----- Build Query ------------------------------------------------
            sSql = " SELECT CatM.CategoryID, ISNULL(CatM.MoreLevel1,'') As Level1, ISNULL(CatM.MoreLevel2,'') As Level2, ISNULL(CatM.MoreLevel3,'') As Level3, " & _
                " ISNULL(CatM.MoreLevel4,'') As Level4, ISNULL(CatM.MoreLevel5,'') As Level5, ISNULL(CatM.MoreLevel6,'') As Level6, ISNULL(CatM.MoreLevel7,'') As Level7, " & _
                " ISNULL(CatM.MoreLevel8,'') As Level8, ISNULL(CatM.MoreLevel9,'') As Level9, ISNULL(CatM.MoreLevel10,'') As Level10, " & _
                " ISNULL(CatM.FieldType,'') As FieldType, ISNULL(CatM.ShowTotal,'') As ShowTotal " & _
                " FROM CategoryMst CatM " & _
                " INNER JOIN MaterialMst MM ON MM.CategoryID = CatM.CategoryID " & _
                " INNER JOIN QRPOItemHdr ON QRPOItemHdr.BaseMaterialID = MM.pRowID " & _
                " WHERE QRPOItemHdr.pRowID = '" & Trim(strQRPOItemHdrID) & "' "

            sSql &= "        " & Chr(253) & "      " & _
                " SELECT pRowID, ISNULL(DefectType, '') As DefectType, ISNULL(PointObserved, '') As PointObserved, ISNULL(PointPerRoll, 0) As PointPerRoll, " & _
                " ISNULL(chrVal01, '') AS chrVal01, ISNULL(chrVal02, '') AS chrVal02, ISNULL(chrVal03, '') AS chrVal03, ISNULL(chrVal04, '') AS chrVal04, " & _
                " ISNULL(chrVal05, '') AS chrVal05, ISNULL(chrVal06, '') AS chrVal06, ISNULL(chrVal07, '') AS chrVal07, ISNULL(chrVal08, '') AS chrVal08, " & _
                " ISNULL(chrVal09, '') AS chrVal09, ISNULL(chrVal10, '') AS chrVal10,  1 As IsSelected, 0 As recDirty " & _
                " FROM QRPOItemDtl_MaterialInspectionDtl " & _
                " WHERE QRPOItemHdrID = '" & Trim(strQRPOItemHdrID) & "' "
            '------------------------------------------------------------------

            DataSet = CommonFxn.GetData(sSql)
            If IsNothing(DataSet) OrElse DataSet.Tables.Count < 2 Then
                intFabricInspection = 7 : Exit Sub
            End If
            dtFabricCol = DataSet.Tables(0)
            dtFabric = DataSet.Tables(1)

            If dtFabricCol.Rows.Count < 1 OrElse Trim(dtFabricCol.Rows(0).Item("FieldType")) = "" OrElse dtFabric.Rows.Count < 1 Then intFabricInspection = 7
            '------------------------------------------------------------------
        End Sub

        Public Sub DisplayQRItemDetails_FabricInspection()
            If intFabricInspection = 7 OrElse dtFabric.Rows.Count < 1 Then Return
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "QRItemDetails_FabricInspection")

            ' ================= Table Caption =======================================================
            Response.Write("<table name='exHdrQRItemDetails_FabricInspection' id='exHdrQRItemDetails_FabricInspection' " & _
                " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " & _
                " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                " onclick='ShowTreeByID(" & Chr(34) & "QRItemDetails_FabricInspection" & Chr(34) & ")' " & _
                " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                        & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                " name='exImgQRItemDetails_FabricInspection' id='exImgQRItemDetails_FabricInspection' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='4' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='anctblQRItemDetails_FabricInspection' name='anctblQRItemDetails_FabricInspection' " & _
                " href='javascript:ShowTreeByID(" & Chr(34) & "QRItemDetails_FabricInspection" & Chr(34) & ")' " & _
                " class='questions Bold SmallCaps'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~259"))
            If dtFabric.Rows.Count > 0 Then Response.Write(" [" & Format(dtFabric.Rows.Count, "##,##0") & "]")
            Response.Write("</a></td>")

            ' Balance Expected By
            Response.Write("<td nowrap width='1%' id='exQRItemDetails_FabricInspection_0' name='exQRItemDetails_FabricInspection_0' align='left' valign='middle' class='BorderLeftWhite BorderTopSilver BorderRightWhite questext2 Bold' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~260") & "&nbsp;</td>")
            Response.Write("<td align='left' id='exQRItemDetails_FabricInspection_1' name='exQRItemDetails_FabricInspection_1' width ='1%' valign='middle' class='BorderTopSilver BorderRightWhite questext2' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write(CommonFxn.DateCheck.DateToString(dtQRItemHdr.Rows(0).Item("FabricInspectionDt")))
            Response.Write("</td>")

            ' Inspection Results
            Response.Write("<td nowrap width='1%' id='exQRItemDetails_FabricInspection_2' name='exQRItemDetails_FabricInspection_2' align='right' valign='middle' class='BorderTopSilver BorderRightWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~136") & "&nbsp;</td>")

            Response.Write("<td width='1%' nowrap id='exQRItemDetails_FabricInspection_3' name='exQRItemDetails_FabricInspection_3' align='left' valign='middle' class='BorderTopSilver BorderRightWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write(Trim(dtQRItemHdr.Rows(0).Item("FabricInspection_InspectionResultDescr")))
            Response.Write("</td>")

            ' ---- Top ----------------------------------------------------
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver BorderRightSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~39") & "</a>&nbsp;")
            Response.Write("</td>")
            ' -------------------------------------------------------------
            Response.Write("</tr>")
            ' =======================================================================================

            ' ================= Fabric Inspection Table =============================================           
            Response.Write("<tr id = 'exQRItemDetails_FabricInspection_4' name = 'exQRItemDetails_FabricInspection_4' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' >")
            Response.Write("<td colspan='10' width='100%' valign='top' class='BorderLeftSilver BorderRightSilver'>")
            Response.Write("<table id='InspectionReportEntry_FabricInspection_Table' name='InspectionReportEntry_FabricInspection_Table' width='100%' cellspacing='0' cellpadding='2' border='0' borderColor='silver'></table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            '==============End Fabric Inspection Table ==============================================

            ' ---- Remarks ------------------------------------------------
            If (Trim(dtQRItemHdr.Rows(0).Item("FabricInspection_Remark")) <> "") Then
                Response.Write("<tr id = 'exQRItemDetails_FabricInspection_5' name = 'exQRItemDetails_FabricInspection_5' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
                Response.Write("<td colspan='10' align='left' class='BorderLeftSilver BorderRightSilver BorderTop questext2 Bold'>")
                Response.Write("&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~52") & "&nbsp;</td>")
                Response.Write("</tr>")

                Response.Write("<tr id = 'exQRItemDetails_FabricInspection_6' name = 'exQRItemDetails_FabricInspection_6' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderLeftSilver'>&nbsp;</td>")
                Response.Write("<td colspan='9' align='left' class='BorderRightSilver questext2'>")
                Response.Write(Trim(dtQRItemHdr.Rows(0).Item("FabricInspection_Remark")))
                Response.Write("</td>")
                Response.Write("</tr>")
            End If

            ' -------------------------------------------------------------

            Response.Write("<tr>")
            Response.Write("<td colspan='10' nowrap align='left' class='BorderTopSilver FourPX'>&nbsp;")
            Response.Write("<input type='hidden' id='hdQRItemDetails_FabricInspection_Length' name='hdQRItemDetails_FabricInspection_Length' value='" & (5 + IIf(Trim(dtQRItemHdr.Rows(0).Item("FabricInspection_Remark")) <> "", 2, 0)) & "' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")
        End Sub

        Private Function BuildJScript_QRItemDetails_FabricInspection() As System.Text.StringBuilder
            Dim scScript As New System.Text.StringBuilder
            Dim sVal, sVal1, sFieldType As String
            Dim intLoop, iCol As Integer

            Page.ClientScript.RegisterClientScriptInclude("InspectionReportEntry_FabricInspection_JS", "Scripts/InspectionReportEntry_FabricInspection.js")
            If intFabricInspection = 7 Then Return scScript

            ' ------- Set Var -------------------------------------------------
            sVal = "" : sFieldType = ""
            sVal1 = UCase(Trim(dtFabricCol.Rows(0).Item("FieldType")))

            For intLoop = 1 To 10
                If Trim(dtFabricCol.Rows(0).Item("Level" & intLoop)) <> "" Then
                    sVal &= "|&nbsp;" & Trim(dtFabricCol.Rows(0).Item("Level" & intLoop)) & "&nbsp;"
                    sFieldType &= IIf(Trim(sFieldType) <> "", "|", "") & IIf(Mid(sVal1, intLoop, 1) = "N", 1, 0)
                Else
                    sFieldType &= IIf(Trim(sFieldType) <> "", "|", "") & "-1"
                End If
            Next

            scScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~271"))
            scScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~272"))
            scScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~273"))
            scScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~01"))
            scScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~274"))

            scScript.Append(DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~282") & vbNewLine)

            scScript.Append(" InspectionReportEntry_FabricInspection_setVars(" & intInspectionMode & ", " & CommonFxn.User.ScreenType & ", " & _
                  " " & Chr(34) & FrontObject.FixJSText(sVal) & Chr(34) & ",  " & Chr(34) & sFieldType & Chr(34) & ", " & Chr(34) & Trim(dtFabricCol.Rows(0).Item("ShowTotal")) & Chr(34) & ");" & vbNewLine)
            '-----------------------------------------------------------------------

            '' ---------- Display Rows ---------------------------------------------
            If dtFabric.Rows.Count > 0 Then
                For intLoop = 0 To dtFabric.Rows.Count - 1
                    sVal = ""
                    For iCol = 1 To 10
                        sVal &= IIf(Trim(sVal) <> "", "|", "") & Trim(dtFabric.Rows(intLoop).Item("chrVal" & Format(iCol, "00")))
                    Next

                    scScript.Append("InspectionReportEntry_FabricInspection_addItem('" & Trim(dtFabric.Rows(intLoop).Item("pRowID")) & "', " & _
                        "'" & Replace(Replace(Replace(Trim(dtFabric.Rows(intLoop).Item("DefectType")), "'", "&#39;"), Chr(10), ""), Chr(13), "\n") & "', " & _
                        "'" & Replace(Replace(Replace(Trim(dtFabric.Rows(intLoop).Item("PointObserved")), "'", "&#39;"), Chr(10), ""), Chr(13), "\n") & "', " & _
                        "" & Val(dtFabric.Rows(intLoop).Item("PointPerRoll")) & ", " & _
                        "" & Val(dtFabric.Rows(intLoop).Item("IsSelected")) & ", " & _
                        "'" & Replace(Replace(Replace(Trim(sVal), "'", "&#39;"), Chr(10), ""), Chr(13), "\n") & "');" & vbNewLine)
                Next
            End If
            scScript.Append("InspectionReportEntry_FabricInspection_Footer();" & vbNewLine)
            scScript.Append("setTimeout('jsCalcTotalCountAll()', 1000);" & vbNewLine)
            ' -----------------------------------------------------------------------

            ' ---------- Set Index --------------------------------------------------
            scScript.Append("InspectionReportEntry_FabricInspection_SetIndex(InspectionReportEntry_FabricInspection_Heading_Rows);" & vbNewLine)
            ' ------------------------------------------------------------------------
            Return scScript
        End Function
#End Region

#Region " Client Side Script"
        Private Sub BuildClientSideScript()
            Dim sbScript As New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.InspectionReportEntryWorkManShipDefectPoints,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Initiate JS ------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('INSPITEMDETAILS', InspectionReportItemDetailViaHTML, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' -----------------------------------------------------------------

            ' ----- Load Combo Arrays -----------------------------------------
            sbScript.Append(FrontObject.JSComboArrayX(FrontObject.GetGenMstDataTable("530", "", "", "", "pGenRowID"), "InspectionResult"))
            sbScript.Append(FrontObject.JSComboArrayX(FrontObject.GetGenMstDataTable("320", "MainDescr + (CASE WHEN numVal1 > 0 Then ' (' + lTrim(Str(numVal1,10)) + ')' Else '' End)"), "SampleSizeID"))
            If blnPackagingAppearance Or blnPackagingMeasurement Or blnBarcodes Or intOnSiteTest <> 7 Or intWorkmanship <> 7 Then sbScript.Append(FrontObject.JSComboArrayX(FrontObject.GetInspectionLevelDataTable(), "InspectionLevel"))
            If intWorkmanship <> 7 AndAlso intAQLFormula > 1 Then sbScript.Append(FrontObject.JSComboArrayX(FrontObject.GetInspectionLevelDataTable("QL"), "QLHdr"))
            If intWorkmanship <> 7 Then sbScript.Append(FrontObject.JSComboArrayX(FrontObject.GetGenMstDataTable("500", "", "", "", ""), "InspectionReportEntryWorkManShipDefectPoints_DCLType", , "[General]"))
            ' -----------------------------------------------------------------

            ' -- Open Image ---------------------------------------------------  
            sbScript.Append("function jsOpenImage(sImageName, sImageTitle, sImagePathToken) { " & vbNewLine)
            sbScript.Append("   var iLeft, iTop, iWidth, iHeight;" & vbNewLine)
            sbScript.Append("   iWidth = screen.availWidth - 200; " & vbNewLine)
            sbScript.Append("   iHeight = screen.availHeight - 100; " & vbNewLine)
            sbScript.Append("   iLeft = (screen.availWidth - iWidth) / 2; if(iLeft < 10) iLeft = 10;" & vbNewLine)
            sbScript.Append("   iTop = (screen.availHeight - iHeight - 60) / 2; if(iTop < 10) iTop = 10;" & vbNewLine)
            'sbScript.Append("   OpenFormParamEx('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) & "QRImages/' + sImageName," _
            '                          & "'','','toolbar=no, status=no, scrollbars=yes, width=' + iWidth + ', height=' + iHeight + ', top=' + iTop + ', left=' + iLeft)" & vbNewLine)

            sbScript.Append("   OpenFormParamEx('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/" & _
                                       "DownloadFile.aspx?FileName=Community/QRImages/' + sImageName + '&PathToken=' + sImagePathToken," _
                         & "'','','toolbar=no, status=no, scrollbars=yes, width=' + iWidth + ', height=' + iHeight + ', top=' + iTop + ', left=' + iLeft)" & vbNewLine)

            sbScript.Append(" } " & vbNewLine)
            ' -----------------------------------------------------------------


            ' -- Download Multiple File --------------------------------------
            sbScript.Append(" function jsDownloadMultipleFile() { " & vbNewLine)
            If Not IsNothing(dtDigitalImage) Then
                For i = 0 To dtDigitalImage.Rows.Count - 1
                    sbScript.Append(" setTimeout(")
                    sbScript.Append("   window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/" & _
                                              "DownloadFile.aspx?FileName=Community/QRImages/" & Trim(dtDigitalImage.Rows(i).Item("ImgName")) & _
                                              "&DoNotOpen=1" & _
                                              "&PathToken=" & Trim(dtDigitalImage.Rows(i).Item("ImagePathID")) & "')")
                    sbScript.Append(" ,500); " & vbNewLine)
                Next
            End If
            sbScript.Append(" } " & vbNewLine)

            sbScript.Append(" function jsDownloadMultipleFileAsZip() { " & vbNewLine)
            sbScript.Append("   window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/" & _
                                      "DownloadFile.aspx?Module=QRImages&ID=" & strQRPOItemHdrID & "')")
            sbScript.Append(" } " & vbNewLine)
            ' ----------------------------------------------------------------


            ' -- Open Image Box ----------------------------------------------
            sbScript.Append(" function OpenImageBox(Section, SectionID){ " & vbNewLine)
            sbScript.Append("   var sUrl = ''; " & vbNewLine)
            sbScript.Append("   sUrl = '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/QR/ImageBox.aspx?Section=" & "' + Section + '&SectionID=' + SectionID + '&PONo=" & dtQRItemHdr.Rows(0).Item("BuyerPONo") & "'  +  '&ItemDescr=" & Replace(FrontObject.FixJSText(dtQRItemHdr.Rows(0).Item("CustomerItemRef") & " -  " & dtQRItemDtl.Rows(0).Item("CustomerItemDescr")), Chr(10), " ") & "'; " & vbNewLine)
            sbScript.Append("   jsC1Window_Show(sUrl, 'Images', 1, false, false, 980, 615, true);" & vbNewLine)
            sbScript.Append(" } " & vbNewLine)
            ' ----------------------------------------------------------------


            ' -- Build Function Script ----------------------------------------
            sbScript.Append(BuildJScript_QRItemDetails_QuantityDetails())
            If intOnSiteTest <> 7 Then sbScript.Append(BuildJScript_QRItemDetails_OnSiteTest())
            If intWorkmanship <> 7 Then sbScript.Append(BuildJScript_QRItemDetails_Workmanship())
            If intSamplePurpose <> 7 Then sbScript.Append(BuildJScript_QRItemDetails_SamplePurpose())

            If intItemMeasurement <> 7 Then
                If blnSync Then
                    sbScript.Append(BuildJScript_QRItemDetails_ItemMeasurement_Offline())
                Else : sbScript.Append(BuildJScript_QRItemDetails_ItemMeasurement())
                End If
            End If

            If intDigital <> 7 Then sbScript.Append(BuildJScript_QRItemDetails_DigitalImages())
            sbScript.Append(QRParamFxn.jsQRParamScript())
            sbScript.Append(QRFitnessFxn.jsQRFitnessScript())
            If intMoreParamFormat > 0 Then sbScript.Append(BuildJScript_QRItemDetails_MoreParameters())
            If intFabricInspection <> 7 Then sbScript.Append(BuildJScript_QRItemDetails_FabricInspection())
            ' ----------------------------------------------------------------

            ' -- Page Load ---------------------------------------------------
            sbScript.Append(" function jsContentPageLoad() { " & vbNewLine)
            If Not Page.IsPostBack Then sbScript.Append("   jsSetWindowPosition(980, screen.availHeight - 20, true);" & vbNewLine)
            sbScript.Append(" } " & vbNewLine)
            ' ----------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class
End Namespace


