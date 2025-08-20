Imports Ionic.Zip
Namespace BuyerEaseBH

    Partial Class InspectionReportItemDetail
        Inherits System.Web.UI.Page

        Public DataSet As DataSet
        Public CommonFxn As CommonLayer.Common
        Public DicCapFxn As DictionaryCaption
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public QRParamFxn As QRQualiltyParameter
        Public QRFitnessFxn As QRFitnessCheck
        Public dataset123 As DataSet
        Public FinalResult As String = ""
        Public setFinalResult1 As String = ""
        Public dtHdr, dtQRItemHdr, dtQRItemDtl, dtPkgApperance, dtSamplePurpose, dtPOEnclosures, dtTestReports, dtPOSize, dtPOShip, dtInspectionHistory, dtFindings, AuditDetails, DefectDetails As DataTable
        Public dtDefects, dtOnSiteMeasurement, dtItemMeasurement, dtDigitalImage, dtFormConfig, dtShip, dtSize, dtPOProdSpecs, dtQRProdSpecs, dtQRMoreParam, dtQRMoreParamSpecs, dtFabricCol, dtFabric, dtDefectList As DataTable

        Public strOptionID, strQRHdrID, strQRPOItemHdrID, strQry, strRecType, sDefaultInspResult, sDefaultSampleSize, sDefaultInspLevel, strValue, strValue2, sUpdate_Dtl_Save1 As String
        Public intMode, intCloseMe, intLoop, intExShowNoShow, intInspectionMode, intAQLFormula, intDefectListType, intQuantityEntryMode, intPOTestReportMode, _
               intMoreParamFormat, IsTabView As Integer
        Public blnRefresh, IsPOApprovalEnabled, blnSizeBreakUP, blnShipToBreakUP, blnCheckList, blnSaveFlag As Boolean
        Public ActivityID As String = ""
        Public blnPackagingAppearance, blnPackagingMeasurement, blnBarcodes, blnOnSiteTest, blnWorkmanship, blnSamplePurpose, _
              blnItemMeasurement, blnEnclosure, blnDigital, blnLinkDigital, blnSampleSizeCode, blnProdSpecs, blnFabricInspection, blnQRInspectionHistory, blnSync As Boolean
        Public dblGTOrderQty, dblGTInspectedQty, dblGTAvailQty, dblGTAcceptQty As Double
        Dim dsDefectDetails, dtDefectList1 As DataTable
        Dim dsAuditDetails As DataTable
        Dim query As String = ""
        Public InspectionStatus As Boolean = False

#Region " Web Form Designer Generated Code "

        'This call is required by the Web Form Designer.
        <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()

        End Sub
        Protected WithEvents btnUpdate As System.Web.UI.HtmlControls.HtmlInputButton

        Private Sub Page_Init(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Init
            'CODEGEN: This method call is required by the Web Form Designer
            'Do not modify it using the code editor.
            InitializeComponent()
        End Sub

#End Region

        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(InspectionReportItemDetail))
            CommonFxn = Session("CommonFxn")
            Page.ClientScript.RegisterClientScriptInclude("AddHtmlRow", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/QR/Scripts/AddHtmlRow.js")

            DicCapFxn = New DictionaryCaption(CommonFxn)
            FrontObject = New FrontCommon(CommonFxn, DicCapFxn)
            POFxn = New POClass(CommonFxn)

            QRParamFxn = New QRQualiltyParameter(CommonFxn, DicCapFxn)
            QRFitnessFxn = New QRFitnessCheck(CommonFxn, DicCapFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
            Dim qry_p As String = "SELECT 'A' [TEXT],1 [VALUE] UNION SELECT 'B',2 UNION SELECT 'C',3 "
            dataset123 = CommonFxn.GetData(qry_p)
            strOptionID = Trim(Request("OptionID"))
            strQRHdrID = Trim(Request("QRHdrID"))
            strQRPOItemHdrID = Trim(Request("QRPOItemHdrID"))
            intMode = Val(Request("Mode"))

            '-------- Get Rec Type ----------------------------------------------- 
            strRecType = Trim(Request("RecType"))
            '---------------------------------------------------------------------

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            '---------Check Rules -----------------ac-------------------------------
            IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0
            '---------------------------------------------------------------------
            Dim c2 As Integer = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~51~03")) > 0

            If Val(c2) = 0 Then
                InspectionStatus = True
            Else
                InspectionStatus = False
            End If
            ' -- Added by Mohit On 17 Mar 2015 to Support Offline Inspection Synchronization
            blnSync = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "030") AndAlso Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~68")) > 0

            If Not LoadDataTables() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            ErrorCode2Msg()

            DicCapFxn.LoadDictionaryCaption("51", intMoreParamFormat > 0)

            btnSubmit.Attributes.Add("onclick", "return callSubmit('')")
            btnDelete.Attributes.Add("onclick", "return ConfirmMessage('" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~310") & "')")

            strValue = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~544") & "( " & FrontObject.removeZeros(strQRHdrID, 3) & " ) " & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~542")
            strValue2 = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~544") & "( " & FrontObject.removeZeros(strQRHdrID, 3) & " ) " & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~542")

            Me.Title = strValue & IIf(strValue <> strValue2, " " & strValue2, "")
            tdTopHeader.InnerText = Me.Title
            ' btnDelete.Value = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~21")
            btnSubmit.Value = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~11")

          
        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("INSPITEMDETAILS")
            If (CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~56") = 1) Then IsTabView = FrontObject.GetTabConfig("INSPITEMDETAILS ")
            BuildClientSideScript()
        End Sub

#Region " Form Config - Collapsible Pabel "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SaveFormConfig(ByVal str0FormID As String, ByVal str0ContectID As String, ByVal int0ShowNoShow As Int16) As Integer
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            FrontObject.SaveFormConfig(str0FormID, str0ContectID, int0ShowNoShow)
            SaveFormConfig = FrontObject.GetFormConfigHiddenCount(str0FormID)
        End Function
#End Region
#Region " Tab View Config "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Sub SaveTabConfig(ByVal strFormID As String, ByVal intNewSetting As Int16)
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            FrontObject.SaveTabConfig(strFormID, intNewSetting)
        End Sub
#End Region
#Region " Load Data "
        Private Function LoadDataTables() As Boolean
            If Trim(strQRHdrID) = "" OrElse Trim(strQRPOItemHdrID) = "" Then Return False

            ' ======== Load QR Header ======================================================================
            ' -------- Build Query ---------------------------------------------
            strQry = " SELECT QRHdr.POType, QRHdr.InspectionDt, ISNULL(QRHdr.InspectionMode,0) As InspectionMode, QRHdr.DefectListType, ISNULL(QRHdr.AQLFormula,0) As AQLFormula," & _
                " ISNULL(QRHdr.QRParamFormat,0) As QRParamFormat, ISNULL(Cust.DisplayName,'') as Customer, ISNULL(Co.DisplayName,'') as CompanyName, " & _
                " ISNULL(Ven.DisplayName,'') as Vendor, ISNULL(VenAss.DisplayName, '') as VendorAddress, QRHdr.VendorContact, " & _
                " ISNULL(shQR.UserName,'') As QR, ISNULL(gPOQAStatus.MainDescr,'') As POQAStatus, " & _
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
                ' strQry &= " (Case ISNULL(QRHdr.VendorID,'') When '" & CommonFxn.User.ContactID & "' Then '05' Else '-1' End) As TeamMode, "
                strQry &= " (Case ISNULL(QRHdr.VendorID,'') When '" & CommonFxn.User.ContactID & "' Then '0' Else '0' End) As TeamMode, "
            Else
                strQry &= " ISNULL((" & POFxn.GetQRTeamMode("QRHdr", CommonFxn.User.ID) & "),'-1') As TeamMode, "
            End If
            strQry &= " ISNULL(QRHdr.Status, '') as Status, ISNULL(sysStatus.MainDescr,'') As StatusDescr,isnull(InspectionResult,0)InspectionResult " & _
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
            If Request("txtcboFinalResult") Is Nothing Then
                FinalResult = DataSet.Tables(0).Rows(0)("InspectionResult").ToString()
            Else
                FinalResult = Request("txtcboFinalResult")
            End If


            If IsNothing(DataSet) OrElse DataSet.Tables.Count < 1 OrElse DataSet.Tables(0).Rows.Count < 1 Then Return False
            dtHdr = DataSet.Tables(0)
            If Val(dtHdr.Rows(0).Item("TeamMode")) < 0 Then Return False
            sDefaultSampleSize = Trim(FrontObject.RetrieveInfo("GenMst", "GenID='320' AND numVal2 > 0", "pGenRowId", True, "pGenRowId Desc"))
            'sDefaultInspLevel = Trim(FrontObject.RetrieveInfo("InsplvlHdr", "IsDefault > 0", "pRowId", True, "pRowId Desc"))
            sDefaultInspLevel = Trim(dtHdr.Rows(0)("InspectionLevelID"))
            sDefaultInspResult = FrontObject.RetrieveInfo("GenMst", "GenID='530' And numVal2=1", "ISNULL(Min(pGenRowID),'')", True)
            ' ==============================================================================================

            ' ---- Set Mode ----------------------------------------------------
            If InStr("__20__40__45__50__60__62__65__", "_" & Trim(dtHdr.Rows(0).Item("Status")) & "_") > 0 _
                    OrElse Val(dtHdr.Rows(0).Item("TeamMode")) > 0 Then
                intMode = 0
            Else
                intMode = IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011"), 2, 0)
            End If
            btnSubmit.Visible = intMode > 0
            btnDelete.Visible = False
            ' ------------------------------------------------------------------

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

            blnPackagingAppearance = False : blnPackagingMeasurement = False : blnBarcodes = False : blnOnSiteTest = False : blnSaveFlag = True : blnFabricInspection = False
            blnWorkmanship = False : blnSamplePurpose = False : blnItemMeasurement = False : blnEnclosure = False : blnDigital = False : blnLinkDigital = False : blnProdSpecs = False
            blnQRInspectionHistory = False : blnSampleSizeCode = False : blnSizeBreakUP = False : blnShipToBreakUP = False

            intPOTestReportMode = 7 : intQuantityEntryMode = 0
            '' 0~Show|7~Hide
            If (Val(strRecType) = 0 OrElse Val(strRecType.Substring(0, 1)) > 0) Then blnPackagingAppearance = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.PackagingAppearance, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 7
            ActivityID = Trim(dtHdr.Rows(0).Item("ActivityID"))
            '' 0~Show & Always Print|1~Show, but print if specified|7~Hide

            If (Val(strRecType) = 0 OrElse Val(strRecType.Substring(0, 1)) > 0) Then blnPackagingMeasurement = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.PackagingMeasurement, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 7

            '' 0~Show|7~Hide
            ' blnCartonPackDetails = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.CartonPackDetails, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 7

            '' 0~Show|7~Hide
            If (Val(strRecType) = 0 OrElse Val(strRecType.Substring(0, 1)) > 0) Then blnBarcodes = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.BarcodeDetails, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 7

            '' 0~Show & Always Print|1~Show, but print if specified|7~Hide
            If (Val(strRecType) = 0 OrElse Val(strRecType.Substring(0, 1)) > 0) Then blnOnSiteTest = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.OnSiteTestsDuringInspection, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 7

            '' 0~Show & Always Print|1~Show, but print if specified|7~Hide
            If (Val(strRecType) = 0 OrElse Val(strRecType.Substring(0, 1)) > 0) Then blnFabricInspection = intInspectionMode > 3 AndAlso Trim(dtQRItemHdr.Rows(0).Item("QRItemBaseMaterialID")) <> "" AndAlso FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.FabricInspection, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 7

            '' 0~Show & Always Print|1~Show, but print if specified|7~Hide
            If (Val(strRecType) = 0 OrElse Val(strRecType.Substring(1, 1)) > 0) Then blnWorkmanship = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.WorkmanshipAndDefectChecklist, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 7

            '' 0~No|1~Yes
            If blnWorkmanship Then blnLinkDigital = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.LinkWorkManShipToDigital, Trim(dtHdr.Rows(0).Item("ActivityID"))) > 0

            '' 0~Show & Always Print|1~Show, but print if specified|7~Hide
            If (Val(strRecType) = 0 OrElse Val(strRecType.Substring(0, 1)) > 0) Then blnSamplePurpose = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.SampleCollectedDuringInspection, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 7

            '' 0~Show & Always Print|1~Show, but print if specified|7~Hide
            If (Val(strRecType) = 0 OrElse Val(strRecType.Substring(0, 1)) > 0) Then blnItemMeasurement = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.ItemMeasurement, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 7

            '' 0~Show|7~Hide
            If (Val(strRecType) = 0 OrElse Val(strRecType.Substring(0, 1)) > 0) Then blnEnclosure = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.EnclosureAsPerPurchaseOrder, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 7

            '' 0~Show Test Activities As Required|3~Show Test Reports as Available|1~Show, but do not print|7~Hide
            If (Val(strRecType) = 0 OrElse Val(strRecType.Substring(0, 1)) > 0) Then intPOTestReportMode = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.TestReportsAsPerTnA, Trim(dtHdr.Rows(0).Item("ActivityID")))

            '' 0~Show & Always Print|1~Show, but print if specified|7~Hide
            If (Val(strRecType) = 0 OrElse Val(strRecType.Substring(3, 1)) > 0) Then blnDigital = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.DigitalsPhotosImages, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 7

            '' 0~Show & Always Print|1~Show, but print if specified|7~Hide
            If (Val(strRecType) = 0 OrElse Val(strRecType.Substring(0, 1)) > 0) Then blnProdSpecs = Trim(dtQRItemHdr.Rows(0).Item("ProdID")) <> "" AndAlso FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.ProductSpecification, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 7

            '' 0~Show & Always Print|1~Show, but print if specified|7~Hide
            If (Val(strRecType) = 0 OrElse Val(strRecType.Substring(0, 1)) > 0) Then blnQRInspectionHistory = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.InspectionHistory, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 7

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
            QRParamFxn.LoadQRParamDetails(intMode, strQRHdrID, strQRPOItemHdrID, FrontObject.ActivityGroupID(Trim(dtHdr.Rows(0).Item("ActivityID"))), 6, False, Trim(dtQRItemHdr.Rows(0).Item("ItemID")))
            QRFitnessFxn.LoadQRFitnessDetails(intMode, strQRHdrID, strQRPOItemHdrID, FrontObject.ActivityGroupID(Trim(dtHdr.Rows(0).Item("ActivityID"))), 6)
            LoadQRItemHeader_PackagingAppearance()
            LoadQRItemDetails_Workmanship()
            LoadQRItemDetails_SamplePurpose()
            LoadQRItemDetails_OnSiteTest()
            LoadQRItemDetails_ItemMeasurement()
            LoadQRItemDetails_DigitalImage()
            LoadQRItemDetails_ProductSpecification()
            LoadQRItemDetails_Enclosure()
            LoadQRItemDetails_TestReport()
            LoadQRItemDetails_MoreParameters()
            LoadQRItemDetails_FabricInspection()
            LoadQRInspectionHistory()
            ' Added By Amit Tiwari On 05 may 2015
            LoadQRItemDetails_DefectList()
            If (InspectionStatus = True) And ActivityID = "SYS0000011" Then
                Dim sqry As String = "setFinalResult('" + FinalResult + "');"
                ClientScript.RegisterStartupScript(Me.GetType(), "ALERT", sqry, True)
            End If
            '--------------------------------------------------------------------
            ' ======================================================================================
            Return True
        End Function

        Private Function LoadQRItemHeader() As Boolean
            ' == Load Inspection Details for Item ==================================================
            strQry = " SELECT ISNULL(QRPOItemHdr.Qty_Remark,'') As Qty_Remark, "

            ' -- Multiple Base Material, HologramNo
            strQry &= " Isnull(mst.ItemDescr,'') + ISNULL((Stuff(( " & _
                                            " Select Distinct ', ' + m.Level1 " & _
                                            " From ItemCostSheet c " & _
                                            " Inner Join MaterialMst m On m.pRowID = c.MaterialID And m.pRowID <> ItemMst.BaseMatID " & _
                                            " Where ItemID = QRPOItemHdr.ItemID And c.MaterialID Is Not Null " & _
                                            " For XML Path('') " & _
                                            " ),1,(Case When isnull(mst.ItemDescr,'') <> '' Then 0 Else 1 End),'')),'') As BaseMaterials, " & _
                    " ISNULL(ItemMst.HologramNo,'') As HologramNo,"

            ' ------ Item, Color, and PO Details ----------------------------------
            strQry &= " CONVERT(VARCHAR(10),'') As ItemID, CONVERT(VARCHAR(10),'') As POItemHdrID, CONVERT(VARCHAR(100),'') As ItemNo, " & _
                " CONVERT(VARCHAR(100),'') As CustomerItemRef, CONVERT(VARCHAR(100),'') As ProductSize,  " & _
                " CONVERT(VARCHAR(100),'') As ColorDescrDtl, CONVERT(VARCHAR(100),'') As BrandDescr, CONVERT(Datetime, NULL) As EstimatedDt, " & _
                " CONVERT(VARCHAR(10),'') As ProdCatgID, CONVERT(VARCHAR(10),'') As ProdSubCatgID, " & _
                " CONVERT(VARCHAR(10),'') As ProdID, CONVERT(VARCHAR(100),'') As Product, " & _
                " CONVERT(VARCHAR(10),'') As POID, CONVERT(VARCHAR(100),'') As PONo, CONVERT(VARCHAR(max),'') As BuyerPONo, " & _
                " 0 As POStatus, 0 As ItemStatus, 0 as POHdrCount, 0 as POItemHdrCount, 0 as ItemCount, 0 as ItemStatusCount, 0 as ColorCount, " & _
                " ISNULL(QRPOItemHdr.BaseMaterialID, '') As QRItemBaseMaterialID, ISNULL(QRItemMM.ItemDescr, '') As QRItemBaseMaterialDs, "
            ' ---------------------------------------------------------------------

            ' --------------  5.2 Packaging Appearance and Labelling --------------
            strQry &= " ISNULL(QRPOItemHdr.PKG_App_InspectionLevelID,'" & Trim(sDefaultInspLevel) & "') As PKG_App_InspectionLevelID, " & _
                " ISNULL(QRPOItemHdr.PKG_App_InspectionResultID,'') As PKG_App_InspectionResultID, " & _
                " ISNULL(QRPOItemHdr.PKG_App_Remark,'') As PKG_App_Remark, " & _
                " " & _
                " ISNULL(QRPOItemHdr.PKG_App_Pallet_SampleSizeID,'" & Trim(sDefaultSampleSize) & "') As PKG_App_Pallet_SampleSizeID, ISNULL(QRPOItemHdr.PKG_App_Pallet_SampleSizeValue, 0) As PKG_App_Pallet_SampleSizeIDValue, " & _
                " ISNULL(QRPOItemHdr.PKG_App_Pallet_InspectionResultID,'') As PKG_App_Pallet_InspectionResultID, " & _
                " ISNULL(QRPOItemHdr.PKG_App_Master_SampleSizeID,'" & Trim(sDefaultSampleSize) & "') As PKG_App_Master_SampleSizeID, ISNULL(QRPOItemHdr.PKG_App_Master_SampleSizeValue, 0) As PKG_App_Master_SampleSizeIDValue, " & _
                " ISNULL(QRPOItemHdr.PKG_App_Master_InspectionResultID,'') As PKG_App_Master_InspectionResultID, " & _
                " ISNULL(QRPOItemHdr.PKG_App_Inner_SampleSizeID,'" & Trim(sDefaultSampleSize) & "') As PKG_App_Inner_SampleSizeID, ISNULL(QRPOItemHdr.PKG_App_Inner_SampleSizeValue, 0) As PKG_App_Inner_SampleSizeIDValue, " & _
                " ISNULL(QRPOItemHdr.PKG_App_Inner_InspectionResultID,'') As PKG_App_Inner_InspectionResultID, " & _
                " ISNULL(QRPOItemHdr.PKG_App_Unit_SampleSizeID,'" & Trim(sDefaultSampleSize) & "') As PKG_App_Unit_SampleSizeID, ISNULL(QRPOItemHdr.PKG_App_Unit_SampleSizeValue, 0) As PKG_App_Unit_SampleSizeIDValue, " & _
                " ISNULL(QRPOItemHdr.PKG_App_Unit_InspectionResultID,'') As PKG_App_Unit_InspectionResultID, " & _
                " ISNULL(QRPOItemHdr.PKG_App_ShippingMark_SampleSizeID,'" & Trim(sDefaultSampleSize) & "') As PKG_App_ShippingMark_SampleSizeID, ISNULL(QRPOItemHdr.PKG_App_ShippingMark_SampleSizeValue, 0) As PKG_App_ShippingMark_SampleSizeIDValue, " & _
                " ISNULL(QRPOItemHdr.PKG_App_ShippingMark_InspectionResultID,'') As PKG_App_ShippingMark_InspectionResultID, "
            ' ---------------------------------------------------------------------

            ' --------------  5.3 Packaging Measurement, Weight And Quantity ------
            strQry &= " ISNULL(QRPOItemHdr.PKG_Me_InspectionLevelID,'" & Trim(sDefaultInspLevel) & "') As PKG_Me_InspectionLevelID, " & _
                " ISNULL(QRPOItemHdr.PKG_Me_InspectionResultID,'') As PKG_Me_InspectionResultID, " & _
                " ISNULL(QRPOItemHdr.PKG_Me_Remark,'') As PKG_Me_Remark, "

            '' Pallet Measurements
            strQry &= " ISNULL(QRPOItemHdr.PKG_Me_Pallet_SampleSizeID,'" & Trim(sDefaultSampleSize) & "') As PKG_Me_Pallet_SampleSizeID, " & _
                " ISNULL(QRPOItemHdr.PKG_Me_Pallet_SampleSizeValue,0) As PKG_Me_Pallet_SampleSizeIDValue, " & _
                " ISNULL(QRPOItemHdr.PKG_Me_Pallet_InspectionResultID,'') As PKG_Me_Pallet_InspectionResultID, " & _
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
            strQry &= " ISNULL(QRPOItemHdr.PKG_Me_Master_SampleSizeID,'" & Trim(sDefaultSampleSize) & "') As PKG_Me_Master_SampleSizeID, " & _
                " ISNULL(QRPOItemHdr.PKG_Me_Master_SampleSizeValue,0) As PKG_Me_Master_SampleSizeIDValue, " & _
                " ISNULL(QRPOItemHdr.PKG_Me_Master_InspectionResultID,'') As PKG_Me_Master_InspectionResultID, " & _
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
            strQry &= " ISNULL(QRPOItemHdr.PKG_Me_Inner_SampleSizeID,'" & Trim(sDefaultSampleSize) & "') As PKG_Me_Inner_SampleSizeID, " & _
                " ISNULL(QRPOItemHdr.PKG_Me_Inner_SampleSizeValue,0) As PKG_Me_Inner_SampleSizeIDValue, " & _
                " ISNULL(QRPOItemHdr.PKG_Me_Inner_InspectionResultID,'') As PKG_Me_Inner_InspectionResultID, " & _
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

            '' Item Measurements
            strQry &= " ISNULL(QRPOItemHdr.PKG_Me_Unit_SampleSizeID,'" & Trim(sDefaultSampleSize) & "') As PKG_Me_Unit_SampleSizeID, " & _
                " ISNULL(QRPOItemHdr.PKG_Me_Unit_SampleSizeValue,0) As PKG_Me_Unit_SampleSizeIDValue, " & _
                " ISNULL(QRPOItemHdr.PKG_Me_Unit_InspectionResultID,'') As PKG_Me_Unit_InspectionResultID, " & _
                " CONVERT(money,0) As PKG_Me_Unit_SpecificationL, CONVERT(money,0) As PKG_Me_Unit_SpecificationB, " & _
                " CONVERT(money,0) As PKG_Me_Unit_SpecificationH, CONVERT(money,0) As PKG_Me_Unit_SpecificationWt," & _
                " CONVERT(money,0) As PKG_Me_Unit_SpecificationCBM, " & _
                " ISNULL(QRPOItemHdr.PKG_Me_Unit_FindingL,0) As PKG_Me_Unit_FindingL, " & _
                " ISNULL(QRPOItemHdr.PKG_Me_Unit_FindingB,0) As PKG_Me_Unit_FindingB, " & _
                " ISNULL(QRPOItemHdr.PKG_Me_Unit_FindingH,0) As PKG_Me_Unit_FindingH, " & _
                " ISNULL(QRPOItemHdr.PKG_Me_Unit_FindingWt,0) As PKG_Me_Unit_FindingWt, " & _
                " ISNULL(QRPOItemHdr.PKG_Me_Unit_FindingCBM,0) As PKG_Me_Unit_FindingCBM, " & _
                " ISNULL(QRPOItemHdr.PKG_Me_Unit_Digitals,'') As PKG_Me_Unit_Digitals, "
            ' ---------------------------------------------------------------------

            ' -------------- 5.4 Barcode ------------------------------------
            strQry &= " ISNULL(QRPOItemHdr.Barcode_InspectionLevelID,'" & Trim(sDefaultInspLevel) & "') As Barcode_InspectionLevelID, " & _
                " ISNULL(QRPOItemHdr.Barcode_InspectionResultID,'') As Barcode_InspectionResultID, " & _
                " ISNULL(QRPOItemHdr.Barcode_Remark,'') As Barcode_Remark, "

            '' Pallet Barcode
            strQry &= " ISNULL(QRPOItemHdr.Barcode_Pallet_SampleSizeID,'" & Trim(sDefaultSampleSize) & "') As Barcode_Pallet_SampleSizeID, " & _
                " ISNULL(QRPOItemHdr.Barcode_Pallet_SampleSizeValue,0) As Barcode_Pallet_SampleSizeIDValue, " & _
                " ISNULL(QRPOItemHdr.Barcode_Pallet_InspectionResultID,'') As Barcode_Pallet_InspectionResultID, " & _
                " CONVERT(VARCHAR(50),'') As Barcode_Pallet_Specification, " & _
                " ISNULL(QRPOItemHdr.Barcode_Pallet_Visual,'') As Barcode_Pallet_Visual, " & _
                " ISNULL(QRPOItemHdr.Barcode_Pallet_Scan,'') As Barcode_Pallet_Scan, "

            '' Master Barcode
            strQry &= " ISNULL(QRPOItemHdr.Barcode_Master_SampleSizeID,'" & Trim(sDefaultSampleSize) & "') As Barcode_Master_SampleSizeID, " & _
                " ISNULL(QRPOItemHdr.Barcode_Master_SampleSizeValue, 0) As Barcode_Master_SampleSizeIDValue, " & _
                " ISNULL(QRPOItemHdr.Barcode_Master_InspectionResultID,'') As Barcode_Master_InspectionResultID, " & _
                " CONVERT(VARCHAR(50),'') As Barcode_Master_Specification, " & _
                " ISNULL(QRPOItemHdr.Barcode_Master_Visual,'') As Barcode_Master_Visual, " & _
                " ISNULL(QRPOItemHdr.Barcode_Master_Scan,'') As Barcode_Master_Scan, "

            '' Inner Barcode
            strQry &= " ISNULL(QRPOItemHdr.Barcode_Inner_SampleSizeID,'" & Trim(sDefaultSampleSize) & "') As Barcode_Inner_SampleSizeID, " & _
                " ISNULL(QRPOItemHdr.Barcode_Inner_SampleSizeValue,0) As Barcode_Inner_SampleSizeIDValue, " & _
                " ISNULL(QRPOItemHdr.Barcode_Inner_InspectionResultID,'') As Barcode_Inner_InspectionResultID, " & _
                " CONVERT(VARCHAR(50),'') As Barcode_Inner_Specification, " & _
                " ISNULL(QRPOItemHdr.Barcode_Inner_Visual,'') As Barcode_Inner_Visual, " & _
                " ISNULL(QRPOItemHdr.Barcode_Inner_Scan,'') As Barcode_Inner_Scan, "

            '' Item Barcode
            strQry &= " ISNULL(QRPOItemHdr.Barcode_Unit_SampleSizeID,'" & Trim(sDefaultSampleSize) & "') As Barcode_Unit_SampleSizeID, " & _
                " ISNULL(QRPOItemHdr.Barcode_Unit_SampleSizeValue,0) As Barcode_Unit_SampleSizeIDValue, " & _
                " ISNULL(QRPOItemHdr.Barcode_Unit_InspectionResultID,'') As Barcode_Unit_InspectionResultID, " & _
                " CONVERT(VARCHAR(50),'') As Barcode_Unit_Specification, " & _
                " ISNULL(QRPOItemHdr.Barcode_Unit_Visual,'') As Barcode_Unit_Visual, " & _
                " ISNULL(QRPOItemHdr.Barcode_Unit_Scan,'') As Barcode_Unit_Scan, "
            ' ---------------------------------------------------------------------

            ' --------------  5.5 On-Site Tests -----------------------------------
            strQry &= " QRPOItemHdr.OnSiteTest_IsApplicable, ISNULL(QRPOItemHdr.OnSiteTest_InspectionResultID,'') As OnSiteTest_InspectionResultID, " & _
                " ISNULL(QRPOItemHdr.OnSiteTest_Remark,'') As OnSiteTest_Remark, "
            ' ---------------------------------------------------------------------

            ' --------------  5.6 Workman Ship ------------------------------------
            strQry &= " ISNULL(QRPOItemHdr.WorkmanShip_QRInspectionLevel,QRHdr.InspectionLevel) As WorkmanShip_QRInspectionLevel, " & _
                " ISNULL(QRPOItemHdr.WorkmanShip_QLMajor,QRHdr.QLMajor) As WorkmanShip_QLMajor, " & _
                " ISNULL(QRPOItemHdr.WorkmanShip_QLMinor,QRHdr.QLMinor) As WorkmanShip_QLMinor, " & _
                " ISNULL(QRPOItemHdr.WorkmanShip_SampleSizeID,'') As WorkmanShip_SampleSizeID, " & _
                " ISNULL(SampleSize.MainDescr,'') + (CASE WHEN SampleSize.numVal1 > 0 Then ' (' + lTrim(Str(SampleSize.numVal1,10)) + ')' Else '' End) As WorkmanShip_SampleSizeDescr, " & _
                " ISNULL(QRPOItemHdr.WorkmanShip_InspectionResultID,'') As WorkmanShip_InspectionResultID, " & _
                " QRPOItemHdr.CriticalDefectsAllowed, QRPOItemHdr.MajorDefectsAllowed, QRPOItemHdr.MinorDefectsAllowed, " & _
                " QRPOItemHdr.CriticalDefect, QRPOItemHdr.MajorDefect, QRPOItemHdr.MinorDefect, " & _
                " QRPOItemHdr.CriticalDefectPieces, QRPOItemHdr.MajorDefectPieces, QRPOItemHdr.MinorDefectPieces, " & _
                " ISNULL(QRPOItemHdr.WorkmanShip_Remark,'') As WorkmanShip_Remark, "
            ' ---------------------------------------------------------------------

            ' --------------  5.8 Item Measurement --------------------------------
            strQry &= " ISNULL(QRPOItemHdr.ItemMeasurement_InspectionResultID,'') As ItemMeasurement_InspectionResultID, " & _
                " ISNULL(QRPOItemHdr.ItemMeasurement_Remark,'') As ItemMeasurement_Remark, "
            ' ---------------------------------------------------------------------

            ' --------------  5.12 Product Specification --------------------------
            strQry &= " ISNULL(QRPOItemHdr.ProductSpecification_InspectionResultID,'') As ProductSpecification_InspectionResultID, " & _
                " ISNULL(QRPOItemHdr.ProductSpecification_Remark,'') As ProductSpecification_Remark, "
            ' ---------------------------------------------------------------------

            ' --------------  5.13 Fabric Inspection ------------------------------
            strQry &= " ISNULL(QRPOItemHdr.FabricInspection_InspectionResultID,'') As FabricInspection_InspectionResultID, " & _
                " ISNULL(QRPOItemHdr.FabricInspection_Remark,'') As FabricInspection_Remark, QRPOItemHdr.FabricInspectionDt, "
            ' " ISNULL(QRPOItemHdr.FabricInspectionInHouseQty, 0) As FabricInspectionInHouseQty,"
            ' ---------------------------------------------------------------------

            ' --------------  5.14 Digital Images ---------------------------------
            strQry &= " ISNULL(DtlImage.ImageName,'') As DefaultImageName, ISNULL(QRPOItemHdr.DefaultImageRowID,'') As DefaultImageRowID, " & _
                " ISNULL(DtlImage.ImagePathID,'') As DefaultImagePathID, "
            ' ---------------------------------------------------------------------

            ' -- Finalize Query ---------------------------------------------------
            strQry &= " ISNULL(QRPOItemHdr.Overall_InspectionResultID,'') As Overall_InspectionResultID, '' As Overall_InspectionLevelID, QRPOItemHdr.pRowID As pRowID, 0 As recDirty " & _
                " FROM QRPOItemHdr " & _
                " INNER JOIN QRFeedbackhdr QRHdr on QRHdr.pRowID = QRPOItemHdr.QRHdrID  " & _
                " LEFT JOIN vwMaterialMst QRItemMM On QRItemMM.pRowID = QRPOItemHdr.BaseMaterialID " & _
                " LEFT JOIN QRPOItemDtl_Image DtlImage on DtlImage.pRowID = QRPOItemHdr.DefaultImageRowID " & _
                " LEFT JOIN GenMst SampleSize On SampleSize.pGenRowID = QRPOItemHdr.SampleCodeID " & _
                " LEFT JOIN ItemMst On ItemMst.pRowID = QRPOItemHdr.ItemID " & _
                " LEFT JOIN vwMaterialMst mst ON mst.pRowID = ItemMst.BaseMatID " & _
                " WHERE QRPOItemHdr.pRowID = '" & Trim(strQRPOItemHdrID) & "' "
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
            strQry &= " ISNULL(QRItem.SampleRqstHdrlRowID,'') As SampleRqstHdrlRowID, 0 As recDirty, DtlItm.ItemDescr " & _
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
            dblGTAvailQty = 0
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
                    dtQRItemHdr.Rows(0).Item("ProductSize") = Trim(dtQRItemDtl.Rows(iLoop).Item("ProductSize"))
                    dtQRItemHdr.Rows(0).Item("ItemNo") = Trim(dtQRItemDtl.Rows(iLoop).Item("ItemNo"))
                    dtQRItemHdr.Rows(0).Item("ProdID") = Trim(dtQRItemDtl.Rows(iLoop).Item("ProdID"))
                    dtQRItemHdr.Rows(0).Item("Product") = Trim(dtQRItemDtl.Rows(iLoop).Item("Product"))
                    dtQRItemHdr.Rows(0).Item("ProdSubCatgID") = Trim(dtQRItemDtl.Rows(iLoop).Item("ProdSubCatgID"))
                    dtQRItemHdr.Rows(0).Item("ProdCatgID") = Trim(dtQRItemDtl.Rows(iLoop).Item("ProdCatgID"))
                    dtQRItemHdr.Rows(0).Item("BrandDescr") = Trim(dtQRItemDtl.Rows(iLoop).Item("BrandDescr"))
                    dblGTAvailQty += Val(dtQRItemDtl.Rows(iLoop).Item("AvailableQty"))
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

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetQRSampleSize(ByVal InspHdrID As String) As String
            Dim CommonFxn As CommonLayer.Common = Session("CommonFxn")
            Dim str = "Select BatchSize, SampleCode, SignDescr " & _
                " From InspLvlDtl " & _
                " Where InspHdrID = '" & InspHdrID & "' " & _
                " Order by BatchSize"
            Dim ds = CommonFxn.GetData(str)
            str = ""
            If Not IsNothing(ds) Then
                For i = 0 To ds.Tables(0).Rows.Count - 1
                    str &= IIf(Trim(str) <> "", "|", "") & Trim(ds.Tables(0).Rows(i)("BatchSize")) & "~" & Trim(ds.Tables(0).Rows(i)("SampleCode")) & "~" & Trim(ds.Tables(0).Rows(i)("SignDescr"))
                Next
            End If
            Return str
        End Function
#End Region

#Region " Common Functions"
        Private Sub DisplayHTMLCombo(ByVal sObject As String, Optional ByVal sWidth As String = "100%", Optional ByVal sOnChange As String = "", Optional ByVal strFeedObjName As String = "")
            Dim strStyle As String
            If Trim(sOnChange) = "" Then
                sOnChange = "SetComboBoxByID(" & Chr(34) & "cbo" & sObject & "" & Chr(34) & "," & Chr(34) & "hd" & sObject & "" & Chr(34) & "," & Chr(34) & Chr(34) & ")"
            End If
            Response.Write("<input type='hidden' name='hd" & sObject & "' id='hd" & sObject & "' value='" & Trim(dtQRItemHdr.Rows(0).Item(sObject)) & "' />")
            Response.Write("&nbsp;<select id='cbo" & sObject & "' name='cbo" & sObject & "' " _
                & " " & IIf(intMode > 0, " onchange='" & sOnChange & "'  ", " disabled ") & " " _
                & " class='InputBorder questext2' style='width:" & sWidth & ";'></select>&nbsp;")

            strStyle = "display:none;"
            If blnSampleSizeCode AndAlso Trim(strFeedObjName) <> "" AndAlso Trim(dtQRItemHdr.Rows(0).Item(sObject)) = "" AndAlso Val(dtQRItemHdr.Rows(0).Item(strFeedObjName)) > 0 Then strStyle = ""
            DisplayHTMLText(strFeedObjName, 10, "40px", 0, , , strStyle)

        End Sub

        Private Sub DisplayHTMLText(ByVal sObject As String, ByVal iMax As Integer, Optional ByVal sWidth As String = "100%", Optional ByVal iPrecision As Integer = -1, Optional ByVal bReadOnly As Boolean = False, Optional ByVal sOnChange As String = "", Optional ByVal sStyle As String = "")
            Dim sValue, sBlur As String

            If iPrecision >= 0 Then
                sBlur = "onblur='" & IIf(iPrecision > 0, "checkNumeric(this,0)", "checkInteger(this,0)") & "' "
                sValue = "0" & IIf(iPrecision > 0, "." & Replace(Space(iPrecision), " ", "#"), "")
                If Trim(sObject) = "" OrElse IsDBNull(dtQRItemHdr.Rows(0).Item(sObject)) Then
                    sValue = "NA"
                Else : sValue = Format(Val(dtQRItemHdr.Rows(0).Item(sObject)), sValue)
                End If
            Else
                sBlur = ""
                If Trim(sObject) = "" OrElse IsDBNull(dtQRItemHdr.Rows(0).Item(sObject)) Then
                    sValue = "NA"
                Else : sValue = Replace(Trim(dtQRItemHdr.Rows(0).Item(sObject)), "'", "&#39;")
                End If
            End If
            If Trim(sOnChange) = "" Then sOnChange = sBlur
            sStyle &= ";width:" & sWidth & "" : If iPrecision >= 0 Then sStyle &= ";Text-Align:right"
            Response.Write("<input type='text' id='txt" & sObject & "' name='txt" & sObject & "' maxlength='" & iMax & "' " _
                & " value='" & sValue & "' " & IIf(intMode > 0 And Not bReadOnly, " " & sOnChange & " ", " readOnly ") & " " _
                & " class='" & IIf(intMode > 0 And Not bReadOnly, " InputBorder ", " InputNoBorder ") & " questext2' " _
                & " style='" & sStyle & "' />")
        End Sub

        Private Sub DisplayHTMLNumText(ByVal sObject As String, ByVal dValue As Double, ByVal iMax As Integer, Optional ByVal sWidth As String = "100%", Optional ByVal iPrecision As Integer = -1, Optional ByVal bReadOnly As Boolean = False, Optional ByVal sOnChange As String = "", Optional ByVal sStyle As String = "")
            Dim sValue, sBlur As String
            If Trim(sObject) = "" Then Exit Sub

            sBlur = "onblur='" & IIf(iPrecision > 0, "checkNumeric(this,0)", "checkInteger(this,0)") & "' "
            sValue = "0" & IIf(iPrecision > 0, "." & Replace(Space(iPrecision), " ", "#"), "")
            sValue = Format(dValue, sValue)

            If Trim(sOnChange) = "" Then sOnChange = sBlur

            sStyle &= ";width:" & sWidth & "" : If iPrecision >= 0 Then sStyle &= ";Text-Align:right"
            Response.Write("<input type='text' id='txt" & sObject & "' name='txt" & sObject & "' maxlength='" & iMax & "' " _
                & " value='" & sValue & "' " & IIf(intMode > 0 And Not bReadOnly, " " & sOnChange & " ", " readOnly ") & " " _
                & " class='" & IIf(intMode > 0 And Not bReadOnly, " InputBorder ", " InputNoBorder ") & " questext2' " _
                & " style='" & sStyle & "' />")
        End Sub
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

            ' ----- Vendor , Vendor Address, & PO-QA Status -----------------------------
            Response.Write("<tr>")
            Response.Write("<td width='2%' class='BorderLeft BorderRight BorderBottom' valign='middle' nowrap>&nbsp;")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~" & IIf(Val(dtHdr.Rows(0).Item("POType")) > 20 And Val(dtHdr.Rows(0).Item("POType")) < 30, "31", "35")))
            Response.Write("</td>")
            Response.Write("<td width='38%'class='BorderRight BorderBottom'>&nbsp;&nbsp;")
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
            Response.Write("<td width='2%' class='BorderRight BorderBottom' valign='middle' nowrap>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~35") & "&nbsp;</td>")
            Response.Write("<td  width='28%'class='BorderRight BorderBottom'>&nbsp;")
            Response.Write(dtHdr.Rows(0).Item("POQAStatus"))
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ---------------------------------------------------------------------------

            ' ----- QR, Activity & Status -----------------------------------------------
            Response.Write(" <tr>")
            Response.Write("<td nowrap width='2%' class='BorderLeft BorderRight BorderBottom' valign='middle'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "35~03") & "&nbsp;</td> ")
            Response.Write("<td width='38%' class='BorderRight BorderBottom' >&nbsp;")
            Response.Write(dtHdr.Rows(0).Item("QR"))
            Response.Write("</td>")
            Response.Write("  <td nowrap width='2%' class='BorderRight BorderBottom' valign='middle'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~37") & "&nbsp;</td>")
            Response.Write("<td width='38%' class='BorderRight BorderBottom' >&nbsp;")
            Response.Write(dtHdr.Rows(0).Item("Activity"))
            Response.Write("</td>")
            Response.Write(" <td width='2%' class='BorderRight BorderBottom' nowrap valign='middle'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~38") & "&nbsp;</td>")
            Response.Write("<td width='28%' class='BorderRight BorderBottom'>&nbsp;")
            Response.Write(dtHdr.Rows(0).Item("StatusDescr"))
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ---------------------------------------------------------------------------

            ' ----- PO No., Item Ref & Target Date --------------------------------------
            Response.Write("<tr>")
            ' PO No.
            If Val(dtQRItemHdr.Rows(0).Item("POHdrCount")) < 2 Then
                Response.Write("<td nowrap width='2%' class='BorderLeft BorderRight BorderBottom questext2' valign='middle'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~39") & "&nbsp;</td>")
                Response.Write("<td width='38%' class='BorderRight BorderBottom questext2 Bold' >&nbsp;")
                Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "BPO" & Chr(34) & ", " & Chr(34) & Trim(dtQRItemHdr.Rows(0).Item("POID")) & Chr(34) & ", " & Chr(34) & "301015000" & Chr(34) & ")' class='AncHomePage'>")
                strValue = dtQRItemHdr.Rows(0).Item("BuyerPONo") : If Trim(strValue) = "" Then strValue = dtQRItemHdr.Rows(0).Item("PONo")
                Response.Write(strValue & "</a>&nbsp;")
                strValue = FrontObject.PurchaseOrderStatus(Val(dtQRItemHdr.Rows(0).Item("POStatus")), FrontCommon.StatusType.Caption, IsPOApprovalEnabled, DictionaryCaption.LanguageType.BaseAndSecondLanguage)
                Response.Write("&nbsp;<sup>" & strValue & "</sup>&nbsp;")
                Response.Write("</td>")
            End If

            Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, IIf(intInspectionMode > 3, "51~110", "00~51")) & "&nbsp;</td>")
            Response.Write("<td width='38%' class='BorderRight BorderBottom questext2 Bold' colspan='" & IIf(Val(dtQRItemHdr.Rows(0).Item("POHdrCount")) < 2, 1, 3) & "'>&nbsp;")
            If intInspectionMode > 3 Then
                strValue = Trim(dtQRItemHdr.Rows(0).Item("QRItemBaseMaterialDs"))
                ' If Trim(dtQRItemHdr.Rows(0).Item("QRItemBaseMaterial_AddOnInfo")) <> "" Then strValue &= IIf(Trim(strValue) <> "", " - ", "") & Trim(dtQRItemHdr.Rows(0).Item("QRItemBaseMaterial_AddOnInfo"))
                If Trim(dtQRItemHdr.Rows(0).Item("ColorDescrDtl")) <> "" Then strValue &= IIf(Trim(strValue) <> "", " - ", "") & Trim(dtQRItemHdr.Rows(0).Item("ColorDescrDtl"))
                Response.Write(strValue & "&nbsp;")
            Else
                If Val(dtQRItemHdr.Rows(0).Item("POItemHdrCount")) < 2 Then
                    Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "POI" & Chr(34) & ", " & Chr(34) & Trim(dtQRItemHdr.Rows(0).Item("POID")) & Chr(34) & ", " & Chr(34) & Trim(dtQRItemHdr.Rows(0).Item("POItemHdrID")) & Chr(34) & ", " & Chr(34) & "301015000" & Chr(34) & ")' class='AncHomePage'>")
                End If
                strValue = dtQRItemHdr.Rows(0).Item("CustomerItemRef") & " -  " & dtQRItemDtl.Rows(0).Item("ItemDescr")
                If Trim(strValue) = "" Then
                    If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                        strValue = Trim(dtQRItemHdr.Rows(0).Item("ItemNo"))
                    Else
                        strValue = FrontObject.removeZeros(Trim(dtQRItemHdr.Rows(0).Item("ItemNo")), 2)
                    End If
                End If
                'strValue = FrontObject.removeZeros(Trim(dtQRItemHdr.Rows(0).Item("ItemNo")), 2)
                If Trim(dtQRItemHdr.Rows(0).Item("ColorDescrDtl")) <> "" Then strValue &= " - " & Trim(dtQRItemHdr.Rows(0).Item("ColorDescrDtl"))
                Response.Write(strValue & "</a>&nbsp;")
                If Val(dtQRItemHdr.Rows(0).Item("ItemStatusCount")) < 2 Then
                    Response.Write("&nbsp;<sup>" & FrontObject.PurchaseOrderStatus(Val(dtQRItemHdr.Rows(0).Item("ItemStatus")), FrontCommon.StatusType.Caption, , DictionaryCaption.LanguageType.BaseAndSecondLanguage) & "</sup>&nbsp;")
                End If
            End If
            Response.Write("</td>")

            Response.Write("<td width='2%' class='BorderRight BorderBottom questext2' nowrap valign='middle'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~111") & "&nbsp;</td>")
            Response.Write("<td width='28%' class='BorderRight BorderBottom questext2'>&nbsp;")
            If dtQRItemDtl.Rows.Count < 2 And Trim(dtQRItemDtl.Rows(0).Item("POItemDtlID")) <> "" Then
                Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "PTNA" & Chr(34) & ", " & Chr(34) & Trim(dtQRItemDtl.Rows(0).Item("POItemDtlID")) & Chr(34) & ", " & Chr(34) & "301016000" & Chr(34) & ")' class='AncHomePage'>")
            End If
            Response.Write(CommonFxn.DateCheck.DateToString(dtQRItemHdr.Rows(0).Item("EstimatedDt")) & "</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ---------------------------------------------------------------------------

            ' -------- Arrival Time, Inspection Start Time, Complete Time ---------------
            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~72~11")) > 0 Then
                Response.Write("<tr>")
                Response.Write("<td nowrap width='2%' class='BorderLeft BorderRight BorderBottom' valign='middle'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~40") & "&nbsp;</td> ")
                Response.Write("<td width='38%' class='BorderRight BorderBottom' >&nbsp;")
                Response.Write(Replace(Trim(dtHdr.Rows(0).Item("ArrivalTime")), "'", "&#39;"))
                Response.Write("</td>")
                Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom' valign='middle'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~41") & "&nbsp;</td>")
                Response.Write("<td width='38%' class='BorderRight BorderBottom' >&nbsp;")
                Response.Write(Replace(Trim(dtHdr.Rows(0).Item("InspStartTime")), "'", "&#39;"))
                Response.Write("</td>")
                Response.Write("<td width='2%' class='BorderRight BorderBottom'  nowrap valign='middle'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~42") & "&nbsp;</td>")
                Response.Write("<td width='28%' class='BorderRight BorderBottom' >&nbsp;")
                Response.Write(Replace(Trim(dtHdr.Rows(0).Item("CompleteTime")), "'", "&#39;"))
                Response.Write("</td>")
                Response.Write("</tr>")
            End If
            ' ---------------------------------------------------------------------------

            Response.Write("<tr>")
            Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom' valign='middle'>&nbsp;Base Material&nbsp;</td> ")
            Response.Write("<td width='38%' class='BorderRight BorderBottom' >&nbsp;")
            Response.Write(Trim(dtQRItemHdr.Rows(0).Item("BaseMaterials")))
            Response.Write("</td>")
            Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom' valign='middle'>&nbsp;")
            If blnPackagingAppearance OrElse blnPackagingMeasurement OrElse blnBarcodes OrElse blnOnSiteTest Then
                Response.Write("Reset Level&nbsp;")
            End If
            Response.Write("&nbsp;</td>")
            Response.Write("<td width='38%' class='BorderRight BorderBottom' >")
            If blnPackagingAppearance OrElse blnPackagingMeasurement OrElse blnBarcodes OrElse blnOnSiteTest Then
                DisplayHTMLCombo("Overall_InspectionLevelID", "100px", "jsResetOverallInspectionLevel(this.id)")
            End If
            Response.Write("</td>")

            ' ---- Inspection Results -------------------------------------
            Response.Write("<td nowrap width='2%'  align='left' valign='middle' class='BorderRight BorderBottom' >")
            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "GEN025" & Chr(34) & "," & Chr(34) & "530" & Chr(34) & ")' class='questions Bold'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~136") & "</a>&nbsp;</td>")

            Response.Write("<td width='28%' nowrap align='left' valign='middle' class='BorderRight BorderBottom' >")
            DisplayHTMLCombo("Overall_InspectionResultID", "100px")
            Response.Write("</td>")
            ' -------------------------------------------------------------

            Response.Write("</tr>")

            ' ---- Hologram No. -------------------------------------------
            If CommonFxn.GetOption("301061000") Then
                Response.Write("<tr>")
                Response.Write("<td class='BorderRight BorderBottom'>&nbsp;Hologram No.")
                Response.Write("</td>")
                Response.Write("<td colspan='5' class='BorderRight BorderBottom'>&nbsp;")
                Response.Write(dtQRItemHdr.Rows(0)("HologramNo"))
                Response.Write("</td>")
                Response.Write("</tr>")
            End If
            ' -------------------------------------------------------------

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
            Response.Write("<td nowrap colspan='5' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='anctblQRItemDetails_QtyDetails' name='anctblQRItemDetails_QtyDetails' " _
                        & " href='javascript:ShowTree(" & Chr(34) & "QRItemDetails_QtyDetails" & Chr(34) & ")' " _
                        & " class='questions Bold SmallCaps'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~200"))
            Response.Write("</a>")
            Response.Write("</td>")
            ' -------------------------------------------------------------
            ' ----- Save Button -------------------------------------------
            Response.Write("<td nowrap align='right' valign='middle' class='BorderTopSilver BorderRightSilver'>")
            If intMode > 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none; float:right;' type='button' value='Save' onclick='javascript:ClickServerSideButton(" & Chr(34) & btnSubmit.ClientID & Chr(34) & ")'/>")
            Response.Write("</td>")
            ' -------------------------------------------------------------

            'Following section [Inspection Results] is moved in Header section, By Mohit on 07 May 2015 for Indian Inc 

            '' ---- Inspection Results -------------------------------------
            'Response.Write("<td nowrap width='1%' id='exQRItemDetails_QtyDetails' name='exQRItemDetails_QtyDetails' align='right' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            'Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "GEN025" & Chr(34) & "," & Chr(34) & "530" & Chr(34) & ")' class='questions Bold'>")
            'Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~136") & "</a>&nbsp;</td>")

            'Response.Write("<td width='1%' nowrap id='exQRItemDetails_QtyDetails' name='exQRItemDetails_QtyDetails' align='left' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            'DisplayHTMLCombo("Overall_InspectionResultID", "100px")
            'Response.Write("</td>")
            '' -------------------------------------------------------------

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
            Response.Write("<td colspan='10' valign='top' class='BorderLeftSilver BorderRightSilver BorderTopSilver'>")
            If intQuantityEntryMode > 0 Then
                DisplayQRItemDetail_QuantityInDetail()
            Else : DisplayQRItemDetail_QuantityMatrix()
            End If
            Response.Write("</td></tr>")
            ' *****************************************************************************************************

            ' ---- Remarks ------------------------------------------------
            Response.Write("<tr id = 'exQRItemDetails_QtyDetails' name = 'exQRItemDetails_QtyDetails' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td colspan='10' align='left' class='BorderLeftSilver BorderRightSilver " & IIf(intInspectionMode = 1 AndAlso Not blnShipToBreakUP AndAlso Not blnSizeBreakUP, "BorderTop", "") & " questext2 Bold'>")
            Response.Write("&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~52") & "&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr id = 'exQRItemDetails_QtyDetails' name = 'exQRItemDetails_QtyDetails' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderLeftSilver'>&nbsp;</td>")
            Response.Write("<td colspan='9' align='left' class='BorderRightSilver questions'>")
            Response.Write("<textarea id='txtQty_Remark' name='txtQty_Remark' class='InputBorder questext2' style='width:99%' rows='4' cols='150' " & IIf(intMode > 0, "", " readOnly ") & ">" & Trim(dtQRItemHdr.Rows(0).Item("Qty_Remark")) & "</textarea>")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' -------------------------------------------------------------

            Response.Write("<td  colspan='10' nowrap align='left' class='BorderTopSilver'>&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("</table>")
        End Sub

        Private Function BuildJScript_QRItemDetails_QuantityDetails() As System.Text.StringBuilder
            Dim scScript As New System.Text.StringBuilder

            ' ------- Fill Header Combo ---------------------------------------
            scScript.Append(" FillComboFromArray('cboOverall_InspectionResultID', InspectionResultArray, 'hdOverall_InspectionResultID'); " & vbNewLine)
            scScript.Append(" try{FillComboFromArray('cboOverall_InspectionLevelID', InspectionLevelArray, 'hdOverall_InspectionLevelID');} catch(err){} " & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- Prompt if PO has balance --------------------------------
            scScript.Append("function jsOnSave_QuantityDetails_ValidateIfPOHasBalance() { " & vbNewLine)
            scScript.Append("   return true;" & vbNewLine)
            scScript.Append(" }" & vbNewLine)
            '------------------------------------------------------------------

            ' ------- Form Level Functioning ----------------------------------
            If intQuantityEntryMode > 0 Then
                scScript.Append(BuildJScript_QRItemDetails_QuantityInDetail().ToString() & vbNewLine)
            Else : scScript.Append(BuildJScript_QRItemDetails_QuantityMatrix().ToString() & vbNewLine)
            End If
            '------------------------------------------------------------------

            Return scScript
        End Function

        Private Sub GetQRItemDetail_QuantityDetails()

            ' ------- GET Header Details --------------------------------------
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "Overall_InspectionResultID", Trim(Request("hdOverall_InspectionResultID")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "Qty_Remark", Trim(Request("txtQty_Remark")), False)
            ' -----------------------------------------------------------------

            ' ------- Get More Details ----------------------------------------
            If intQuantityEntryMode > 0 Then
                GetQRItemDetail_QuantityInDetail()
            Else : GetQRItemDetail_QuantityMatrix()
            End If
            '------------------------------------------------------------------

        End Sub

        Private Function SaveQRItemDetails_QuantityDetails(ByRef strQryUpdate As String, ByRef strDtlQryUpdate As String) As Boolean
            Dim blnSuccess As String

            ' ------- Query to Save Header Details ----------------------------
            strQryUpdate &= " Overall_InspectionResultID = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("Overall_InspectionResultID")) = "", "NULL", "'" & Trim(dtQRItemHdr.Rows(0).Item("Overall_InspectionResultID")) & "'") & ", " & _
                " Qty_Remark = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("Qty_Remark")) = "", "NULL", "N'" & Replace(Trim(dtQRItemHdr.Rows(0).Item("Qty_Remark")), "'", "''") & "'") & ", "
            ' -----------------------------------------------------------------

            ' ------- Save More Details ---------------------------------------
            If intQuantityEntryMode > 0 Then
                blnSuccess = SaveQRItemDetails_QuantityInDetail(strQryUpdate, strDtlQryUpdate)
            Else : blnSuccess = SaveQRItemDetails_QuantityMatrix(strQryUpdate, strDtlQryUpdate)
            End If
            '------------------------------------------------------------------


            Return blnSuccess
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
            Response.Write("<td nowrap width='6%' align='center' valign='middle' class='silver BorderLeftWhite questext2 Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~203") & "&nbsp;</td>")

            If Trim(dtQRItemHdr.Rows(0).Item("DefaultImageName")) <> "" Then
                'strQry = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) & "QRImages\" & Trim(dtQRItemHdr.Rows(0).Item("DefaultImageName"))

                strQry = CommonFxn.GetAlternateFilePath(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot, Trim(dtQRItemHdr.Rows(0).Item("DefaultImagePathID"))) & "QRImages\" & Trim(dtQRItemHdr.Rows(0).Item("DefaultImageName"))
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
            DisplayHTMLNumText("PalletOrderQty", dblVal, 14, "90px", 0, True)
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Master -------------------------------------------------
            dblVal = Val(dtQRItemDtl.Rows(0).Item("MasterOrderQty"))
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strMaster & ">")
            DisplayHTMLNumText("MasterOrderQty", dblVal, 14, "90px", 0, True)
            Response.Write("</td>")

            Response.Write("<td nowrap width='6%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strMaster & ">")
            Response.Write("&nbsp;")
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Inner --------------------------------------------------
            dblVal = Val(dtQRItemDtl.Rows(0).Item("InnerOrderQty"))
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strInner & ">")
            DisplayHTMLNumText("InnerOrderQty", dblVal, 14, "90px", 0, True)
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Units --------------------------------------------------
            dblVal = Val(dtQRItemDtl.Rows(0).Item("OrderQty"))
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2'>&nbsp;")
            DisplayHTMLNumText("OrderQty", dblVal, 14, "90px", 0, True)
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
                DisplayHTMLNumText("EarlierInspected", dblInspTD, 14, "90px", 0, True)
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
            'If dblVal < 1 Then dblVal = Val(dtQRItemDtl.Rows(0).Item("PalletOrderQty")) - dblInspTD
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strPallet & ">&nbsp;")
            DisplayHTMLNumText("PalletPackedQty", dblVal, 14, "90px", 0)
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Master -------------------------------------------------
            dblVal = Val(dtQRItemDtl.Rows(0).Item("MasterPackedQty"))
            'If dblVal < 1 Then dblVal = Val(dtQRItemDtl.Rows(0).Item("MasterOrderQty")) - dblInspTD
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strMaster & ">&nbsp;")
            DisplayHTMLNumText("MasterPackedQty", dblVal, 14, "90px", 0, False, _
                "onblur='ComputePageByID(" & Chr(34) & "txtMasterOrderQty" & Chr(34) & "," & Chr(34) & "txtMasterPackedQty" & Chr(34) & "," & Chr(34) & "txtMasterPackedPage" & Chr(34) & ")'", "")
            Response.Write("</td>")

            dblVal2 = Val(dtQRItemDtl.Rows(0).Item("MasterOrderQty"))
            dblPage = 0 : If dblVal > 0 And dblVal2 > 0 Then dblPage = (dblVal * 100) / dblVal2
            Response.Write("<td nowrap width='6%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strMaster & ">&nbsp;")
            DisplayHTMLNumText("MasterPackedPage", dblPage, 8, "70px", 2, True)
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Inner --------------------------------------------------
            dblVal = Val(dtQRItemDtl.Rows(0).Item("InnerPackedQty"))
            'If dblVal < 1 Then dblVal = Val(dtQRItemDtl.Rows(0).Item("InnerOrderQty")) - dblInspTD
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2' " & strInner & ">&nbsp;")
            DisplayHTMLNumText("InnerPackedQty", dblVal, 14, "90px", 0)
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Units --------------------------------------------------
            dblVal = Val(dtQRItemDtl.Rows(0).Item("PackedQty"))
            'If dblVal < 1 Then dblVal = Val(dtQRItemDtl.Rows(0).Item("OrderQty")) - dblInspTD
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2'>&nbsp;")
            DisplayHTMLNumText("PackedQty", dblVal, 14, "90px", 0, False, "onchange='OnChange_OfferedQty()'")
            Response.Write("</td>")

            dblVal2 = Val(dtQRItemDtl.Rows(0).Item("OrderQty"))
            dblPage = 0 : If dblVal > 0 And dblVal2 > 0 Then dblPage = (dblVal * 100) / dblVal2
            Response.Write("<td nowrap width='6%' align='center' valign='middle' class='BorderLeft BorderTop questext2'>&nbsp;")
            DisplayHTMLNumText("PackedPage", dblPage, 8, "70px", 2, True)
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
            DisplayHTMLNumText("UnpackedQty", dblVal, 14, "90px", 0, False, "onchange='OnChange_OfferedQty()'")
            Response.Write("</td>")

            dblVal2 = Val(dtQRItemDtl.Rows(0).Item("OrderQty"))
            dblPage = 0 : If dblVal > 0 And dblVal2 > 0 Then dblPage = (dblVal * 100) / dblVal2
            Response.Write("<td nowrap width='6%' align='center' valign='middle' class='BorderLeft BorderTop questext2'>&nbsp;")
            DisplayHTMLNumText("UnpackedPage", dblPage, 8, "70px", 2, True)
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
            DisplayHTMLNumText("UnfinishedQty", dblVal, 14, "90px", 0, False, "onchange='OnChange_OfferedQty()'")
            Response.Write("</td>")

            dblVal2 = Val(dtQRItemDtl.Rows(0).Item("OrderQty"))
            dblPage = 0 : If dblVal > 0 And dblVal2 > 0 Then dblPage = (dblVal * 100) / dblVal2
            Response.Write("<td nowrap width='6%' align='center' valign='middle' class='BorderLeft BorderTop questext2'>&nbsp;")
            DisplayHTMLNumText("UnfinishedPage", dblPage, 8, "70px", 2, True)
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
            strStyle = IIf(dblVal <> dblVal2, "border-Color:red", "borderColor:silver")
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2'>&nbsp;")
            DisplayHTMLNumText("AvailableQty", dblVal, 14, "90px", 0, False, "onchange='OnChange_OfferedQty()'", strStyle)
            Response.Write("</td>")

            dblVal2 = Val(dtQRItemDtl.Rows(0).Item("OrderQty"))
            dblPage = 0 : If dblVal > 0 And dblVal2 > 0 Then dblPage = (dblVal * 100) / dblVal2
            Response.Write("<td nowrap width='6%' align='center' valign='middle' class='BorderLeft BorderTop questext2'>&nbsp;")
            DisplayHTMLNumText("AvailablePage", dblPage, 8, "70px", 2, True)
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
            strStyle = IIf(dblVal > dblVal2, "border-Color:red", "borderColor:silver")
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderLeft BorderTop questext2'>&nbsp;")
            DisplayHTMLNumText("AcceptedQty", dblVal, 14, "90px", 0, False, "onchange='OnChange_AcceptedQty()'", strStyle)
            Response.Write("</td>")

            dblVal2 = Val(dtQRItemDtl.Rows(0).Item("OrderQty"))
            dblPage = 0 : If dblVal > 0 And dblVal2 > 0 Then dblPage = (dblVal * 100) / dblVal2
            Response.Write("<td nowrap width='6%' align='center' valign='middle' class='BorderLeft BorderTop questext2'>&nbsp;")
            DisplayHTMLNumText("AcceptedPage", dblPage, 8, "70px", 2, True)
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
                & "     " & IIf(Val(dtQRItemDtl.Rows(0).Item("FurtherInspectionReqd")) > 0, "checked", "") & " " & IIf(intMode > 0, "", " disabled ") & " />" _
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
            DisplayHTMLNumText("POShortQty", dblVal, 14, "90px", 0, True, "", "")
            Response.Write("</td>")

            dblVal2 = Val(dtQRItemDtl.Rows(0).Item("OrderQty"))
            dblPage = 0 : If dblVal > 0 And dblVal2 > 0 Then dblPage = (dblVal * 100) / dblVal2
            Response.Write("<td nowrap width='6%' align='center' valign='middle' class='BorderLeft BorderTop questext2'>&nbsp;")
            DisplayHTMLNumText("POShortPage", dblPage, 8, "70px", 2, True, "", "")
            Response.Write("</td>")
            ' -------------------------------------------------------------
            Response.Write("</tr>")
            ' =======================================================================================

            Response.Write("</table>")

        End Sub

        Private Function BuildJScript_QRItemDetails_QuantityInDetail() As System.Text.StringBuilder
            Dim scScript As New System.Text.StringBuilder

            ' ------- Prompt if PO has balance --------------------------------
            scScript.Append("function OnChange_OfferedQty() { " & vbNewLine)
            scScript.Append("   var sBalQ, iVal;" & vbNewLine)
            scScript.Append("   // ------------ Validate Numeric & Calc Page ------------------- " & vbNewLine)
            scScript.Append("   // Packed Quantity" & vbNewLine)
            scScript.Append("   SetValueByID('txtPackedQty','',getInteger(GetValueByID('txtPackedQty'))); " & vbNewLine)
            scScript.Append("   ComputePageByID('txtOrderQty','txtPackedQty','txtPackedPage'); " & vbNewLine)

            scScript.Append("   // Unpacked Quantity" & vbNewLine)
            scScript.Append("   SetValueByID('txtUnpackedQty','',getInteger(GetValueByID('txtUnpackedQty'))); " & vbNewLine)
            scScript.Append("   ComputePageByID('txtOrderQty','txtUnpackedQty','txtUnpackedPage'); " & vbNewLine)

            scScript.Append("   // Unfinished Quantity" & vbNewLine)
            scScript.Append("   SetValueByID('txtUnfinishedQty','',getInteger(GetValueByID('txtUnfinishedQty'))); " & vbNewLine)
            scScript.Append("   ComputePageByID('txtOrderQty','txtUnfinishedQty','txtUnfinishedPage'); " & vbNewLine)

            scScript.Append("   // Offered Quantity" & vbNewLine)
            scScript.Append("   SetValueByID('txtAvailableQty','',getInteger(GetValueByID('txtAvailableQty'))); " & vbNewLine)
            scScript.Append("   ComputePageByID('txtOrderQty','txtAvailableQty','txtAvailablePage'); " & vbNewLine)
            scScript.Append("   // ------------------------------------------------------------- " & vbNewLine)

            scScript.Append("   // ------------ Vaidate Available Qty -------------------------- " & vbNewLine)
            scScript.Append("   sBalQ = getNumeric(GetValueByID('txtAvailableQty')); " & vbNewLine)
            scScript.Append("   sBalQ -= getNumeric(GetValueByID('txtPackedQty')); " & vbNewLine)
            scScript.Append("   sBalQ -= getNumeric(GetValueByID('txtUnpackedQty')); " & vbNewLine)
            scScript.Append("   sBalQ -= getNumeric(GetValueByID('txtUnfinishedQty')); " & vbNewLine)
            scScript.Append("   SetAttributeByID('txtAvailableQty', '', 'borderColor', (sBalQ != 0) ? 'red' : 'silver');" & vbNewLine)
            scScript.Append("   // ------------------------------------------------------------- " & vbNewLine)

            scScript.Append("   // ------------ Compute Accepted Qty --------------------------- " & vbNewLine)
            scScript.Append("   sBalQ = getNumeric(GetValueByID('txtOrderQty')); " & vbNewLine)
            scScript.Append("   sBalQ -= getNumeric(GetValueByID('txtEarlierInspected'));" & vbNewLine)
            scScript.Append("   iVal = getNumeric(GetValueByID('txtAvailableQty'));" & vbNewLine)
            scScript.Append("   if(iVal < sBalQ) sBalQ = iVal;" & vbNewLine)
            scScript.Append("   SetValueByID('txtAcceptedQty','',sBalQ); " & vbNewLine)
            scScript.Append("   OnChange_AcceptedQty();" & vbNewLine)
            scScript.Append("   // ------------------------------------------------------------- " & vbNewLine)
            scScript.Append("} " & vbNewLine)
            '------------------------------------------------------------------

            ' ------- Prompt if PO has balance --------------------------------
            scScript.Append("function OnChange_AcceptedQty() { " & vbNewLine)
            scScript.Append("   var iVal, sBalQ, oTxtQ;" & vbNewLine)

            scScript.Append("   // ------------ Validate Numeric & Calc Page ------------------- " & vbNewLine)
            scScript.Append("   iVal = getInteger(GetValueByID('txtAcceptedQty')); " & vbNewLine)
            scScript.Append("   SetValueByID('txtAcceptedQty','',iVal); " & vbNewLine)
            scScript.Append("   ComputePageByID('txtOrderQty','txtAcceptedQty','txtAcceptedPage'); " & vbNewLine)
            scScript.Append("   // ------------------------------------------------------------- " & vbNewLine)

            scScript.Append("   // ------------ Validate Accepted Qty -------------------------- " & vbNewLine)
            scScript.Append("   sBalQ = getNumeric(GetValueByID('txtOrderQty')); " & vbNewLine)
            scScript.Append("   sBalQ -= getNumeric(GetValueByID('txtEarlierInspected'));" & vbNewLine)
            scScript.Append("   sBalQ -= iVal;" & vbNewLine)
            scScript.Append("   SetAttributeByID('txtAcceptedQty', '', 'borderColor', ((sBalQ < 0) ? 'red' : 'silver'));" & vbNewLine)
            scScript.Append("   // ------------------------------------------------------------- " & vbNewLine)

            scScript.Append("   // ------------ Compute Short Qty ------------------------------ " & vbNewLine)
            scScript.Append("   SetValueByID('chkFurtherInspection', 'chk', sBalQ > 0); " & vbNewLine)
            scScript.Append("   SetValueByID('txtPOShortQty', '', ((sBalQ > 0) ? sBalQ : 0)); " & vbNewLine)
            scScript.Append("   SetAttributeByID('trQtyDetail_POShort_Qty', 'html', 'display', ( (sBalQ > 0) ? '' : 'none'));" & vbNewLine)
            scScript.Append("   // ------------------------------------------------------------- " & vbNewLine)

            scScript.Append("} " & vbNewLine)
            '------------------------------------------------------------------
            Return scScript
        End Function

        Private Sub GetQRItemDetail_QuantityInDetail()
            ' ------- Query to Save Packed Quantity ---------------------------
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PalletPackedQty", Val(Request("txtPalletPackedQty")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "MasterPackedQty", Val(Request("txtMasterPackedQty")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "InnerPackedQty", Val(Request("txtInnerPackedQty")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "PackedQty", Val(Request("txtPackedQty")), False)
            ' -----------------------------------------------------------------

            ' ------- Query to Save Unpacked Quantity -------------------------
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "UnpackedQty", Val(Request("txtUnpackedQty")), False)
            ' -----------------------------------------------------------------

            ' ------- Query to Save Unfinished Quantity -----------------------
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "UnfinishedQty", Val(Request("txtUnfinishedQty")), False)
            ' -----------------------------------------------------------------

            ' ------- Query to Save Offered Quantity --------------------------
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "AvailableQty", Val(Request("txtAvailableQty")), False)
            ' -----------------------------------------------------------------

            ' ------- Query to Save Accepted Quantity -------------------------
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "AcceptedQty", Val(Request("txtAcceptedQty")), False)
            FrontObject.SetValueToDataRow(dtQRItemDtl.Rows(0), "FurtherInspectionReqd", Val(Request("chkFurtherInspection")), False)
            ' -----------------------------------------------------------------

        End Sub
        Private Function SaveQRItemDetails_QuantityInDetail(ByRef strQryUpdate As String, ByRef strDtlQryUpdate As String) As Boolean

            ' ------- Query to Save Packed Quantity ---------------------------
            strDtlQryUpdate = " " & _
                " PalletPackedQty = " & IIf(Val(dtQRItemDtl.Rows(0).Item("PalletPackedQty")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("PalletPackedQty"))) & ", " & _
                " MasterPackedQty = " & IIf(Val(dtQRItemDtl.Rows(0).Item("MasterPackedQty")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("MasterPackedQty"))) & ", " & _
                " InnerPackedQty = " & IIf(Val(dtQRItemDtl.Rows(0).Item("InnerPackedQty")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("InnerPackedQty"))) & ", " & _
                " PackedQty = " & IIf(Val(dtQRItemDtl.Rows(0).Item("PackedQty")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("PackedQty"))) & ", "
            ' -----------------------------------------------------------------

            ' ------- Query to Save UnPacked Quantity -------------------------
            strDtlQryUpdate &= " UnpackedQty = " & IIf(Val(dtQRItemDtl.Rows(0).Item("UnpackedQty")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("UnpackedQty"))) & ", "
            ' -----------------------------------------------------------------

            ' ------- Query to Save Unfinished Quantity -----------------------
            strDtlQryUpdate &= " UnfinishedQty = " & IIf(Val(dtQRItemDtl.Rows(0).Item("UnfinishedQty")) <= 0, "NULL", Val(dtQRItemDtl.Rows(0).Item("UnfinishedQty"))) & ", "
            ' -----------------------------------------------------------------

            ' ------- Query to Save Offered Quantity --------------------------
            strDtlQryUpdate &= " AvailableQty = " & Val(dtQRItemDtl.Rows(0).Item("AvailableQty")) & ", "
            ' -----------------------------------------------------------------

            ' ------- Query to Save Accepted Quantity --------------------------
            strDtlQryUpdate &= " AcceptedQty = " & Val(dtQRItemDtl.Rows(0).Item("AcceptedQty")) & ", "
            ' -----------------------------------------------------------------

            ' ------- Query to Save PO Short Quantity -------------------------
            strDtlQryUpdate &= " FurtherInspectionReqd = " & Val(dtQRItemDtl.Rows(0).Item("FurtherInspectionReqd")) & ", "
            ' -----------------------------------------------------------------

            Return True
        End Function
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
            Dim blnVal, blnShowRetailPrice, blnShowInspectedTD As Boolean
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
            blnShowRetailPrice = dtQRItemDtl.Select("ISNULL(RetailPrice,0) > 0").Length > 0
            blnShowInspectedTD = dtQRItemDtl.Select("ISNULL(EarlierInspected,0) > 0").Length > 0
            '' intTotalColumn = IIf(intInspectionMode > 1, 1, 0) + IIf(blnShowRetailPrice, 1, 0) + 4
            ' ------------------------------------------------------------------

            ' ====== Print Column Heading ==========================================================
            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")

            ' ------ Particular ------------------------------------------------
            iVal = 1 + IIf(Not IsNothing(drShipTo) AndAlso drShipTo.Length > 1, 1, 0) + IIf(Not IsNothing(drSize) AndAlso drSize.Length > 1, 1, 0)
            sValue = "" : blnVal = False

            If Val(dtQRItemHdr.Rows(0).Item("POHdrCount")) > 1 Then sValue &= "<td nowrap width='2%' rowspan='" & iVal & "' colspan='2' align='center' valign='middle' class='silver BorderRightSilver questext2 Bold'>&nbsp;" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~39"), " ", "<br />") & "&nbsp;</td>"
            If intInspectionMode > 3 OrElse Val(dtQRItemHdr.Rows(0).Item("POItemHdrCount")) > 1 Then sValue &= "<td nowrap width='2%' rowspan='" & iVal & "' colspan='2' align='center' valign='middle' class='silver BorderRightSilver questext2 Bold'>&nbsp;" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~51"), " ", "<br />") & "&nbsp;</td>"
            If blnShowRetailPrice Then sValue &= "<td nowrap width='1%' rowspan='" & iVal & "' align='center' valign='middle' class='silver BorderRightSilver questext2 Bold'>&nbsp;&nbsp;" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~220"), " ", "<br />") & "</td>"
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
                    ' PO Status
                    Response.Write("<td width='1%' align='left' valign='middle' class='BorderTopSilver questext2' >")
                    sValue = FrontObject.PurchaseOrderStatus(Val(dtQRItemDtl.Rows(iPOLoop).Item("POStatus")), BuyerEaseBH.FrontCommon.StatusType.Icon, IsPOApprovalEnabled)
                    sValue2 = FrontObject.PurchaseOrderStatus(Val(dtQRItemDtl.Rows(iPOLoop).Item("POStatus")), BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled, DictionaryCaption.LanguageType.BaseAndSecondLanguage)
                    Response.Write("<img src='" & sValue & "' title='" & sValue2 & "' alt='" & sValue2 & "' />")
                    Response.Write("</td>")

                    ' PO No.
                    sValue = Trim(dtQRItemDtl.Rows(iPOLoop).Item("BuyerPONo"))
                    If Trim(sValue) = "" Then sValue = Trim(dtQRItemDtl.Rows(iPOLoop).Item("PONo"))
                    Response.Write("<td width='1%' align='left' valign='middle' class='BorderRight BorderTopSilver questext2' >")
                    Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "BPO" & Chr(34) & ", " & Chr(34) & dtQRItemDtl.Rows(iPOLoop).Item("POID") & Chr(34) & ", " & Chr(34) & IIf(Val(dtQRItemDtl.Rows(iPOLoop).Item("POType")) > 50, "302015000", "301015000") & Chr(34) & ")' class='questions'>")
                    Response.Write("" & sValue & "</a>")
                    Response.Write("&nbsp;</td>")
                End If
                ' ------------------------------------------------------------------

                ' ------ Item Ref - If Multiple PO Item Header ---------------------
                If intInspectionMode > 3 OrElse Val(dtQRItemHdr.Rows(0).Item("POItemHdrCount")) > 1 Then
                    ' PO Item Status
                    Response.Write("<td width='1%' align='left' valign='middle' class='BorderTopSilver questext2' >")
                    sValue = FrontObject.PurchaseOrderStatus(Val(dtQRItemDtl.Rows(iPOLoop).Item("ItemStatus")), BuyerEaseBH.FrontCommon.StatusType.Icon, False)
                    sValue2 = FrontObject.PurchaseOrderStatus(Val(dtQRItemDtl.Rows(iPOLoop).Item("ItemStatus")), BuyerEaseBH.FrontCommon.StatusType.Caption, False, DictionaryCaption.LanguageType.BaseAndSecondLanguage)
                    Response.Write("<img src='" & sValue & "' title='" & sValue2 & "' alt='" & sValue2 & "' />")
                    Response.Write("</td>")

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
                    Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "POI" & Chr(34) & ", " & Chr(34) & dtQRItemDtl.Rows(iPOLoop).Item("POID") & Chr(34) & ", " & Chr(34) & dtQRItemDtl.Rows(iPOLoop).Item("POHdrRowID") & Chr(34) & ", " & Chr(34) & IIf(Val(dtQRItemDtl.Rows(iPOLoop).Item("POType")) > 50, "302015000", "301015000") & Chr(34) & ")' class='questions'>")
                    Response.Write("" & sValue & "</a>")
                    Response.Write("&nbsp;</td>")
                End If
                ' ------------------------------------------------------------------

                ' ------ Retail Price - If Available -------------------------------
                If blnShowRetailPrice Then
                    dVal = Val(dtQRItemDtl.Rows(iPOLoop).Item("RetailPrice"))
                    Response.Write("<td nowrap width='1%' align='center' valign='middle' class='BorderRight BorderTopSilver questext2' >")
                    Response.Write("" & IIf(dVal > 0, Format(dVal, "##,##0.##"), "") & "&nbsp;</td>")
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
                            If intInspectionMode > 3 Then sItemAnchor = "<a href='javascript:jsCallMasterForm(" & Chr(34) & "SET" & Chr(34) & ", " & Chr(34) & drVal.Item("ItemID") & Chr(34) & ")' class='questions'>"
                        End If

                        ' Order Qty
                        dVal = 0 : If Not IsNothing(drVal) Then dVal = Val(drVal.Item("OrderQty"))
                        Response.Write("<td nowrap width='1%' align='center' valign='middle' class='BorderRight BorderTopSilver questext2' >")
                        Response.Write(IIf(dVal > 0, sItemAnchor & Format(dVal, "##,##0") & "</a>", "&nbsp;") & "</td>")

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
            iVal += 2 + IIf(Val(dtQRItemHdr.Rows(0).Item("POHdrCount")) > 1, 2, 0) + IIf(intInspectionMode > 3 OrElse Val(dtQRItemHdr.Rows(0).Item("POItemHdrCount")) > 1, 2, 0) + IIf(blnShowRetailPrice, 1, 0)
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
        Private Sub GetQRItemDetail_QuantityMatrix()

        End Sub
        Private Function SaveQRItemDetails_QuantityMatrix(ByRef strQryUpdate As String, ByRef strDtlQryUpdate As String) As Boolean
            Return True
        End Function
#End Region

#End Region

#Region " Packaging - Appearance And Labeling "
        Private Sub LoadQRItemHeader_PackagingAppearance()
            If Not blnPackagingAppearance Then Return
            ' -- Packaging Appearance - Label Description ----------------------
            strQry = " SELECT QRDtl.pRowID, ISNULL(QRDtl.DescrID,'') As DescrID, ISNULL(gd.MainDescr,'') As DescrIDDs, " & _
                " ISNULL(QRDtl.SampleSizeID,'" & Trim(sDefaultSampleSize) & "') As SampleSizeID, " & _
                " ISNULL(QRDtl.SampleSizeValue,0) As SampleSizeIDValue, " & _
                " ISNULL(QRDtl.InspectionResultID,'') As InspectionResultID, 0 As recDirty " & _
                " FROM QRPOItemDtl_PKG_App_Details QRDtl " & _
                " INNER JOIN GenMst gd ON gd.GenID = '550' AND gd.pGenRowID = QRDtl.DescrID  " & _
                " WHERE QRDtl.QRPOItemHdrID = '" & Trim(strQRPOItemHdrID) & "' " & _
                "         UNION            " & _
                " SELECT '' As pRowID, gd.pGenRowID As DescrID, ISNULL(gd.MainDescr,'') As DescrIDDs, " & _
                "      '" & Trim(sDefaultSampleSize) & "' As SampleSizeID, 0 As SampleSizeIDValue, " & _
                "      '" & Trim(sDefaultInspResult) & "' As InspectionResultID, 1 As recDirty " & _
                " FROM GenMst gd " & _
                " WHERE gd.GenID = '550' AND gd.recEnable = 1 " & _
                "       And gd.pGenRowID NOT IN (SELECT QRDtl.DescrID FROM QRPOItemDtl_PKG_App_Details QRDtl " & _
                "                         WHERE QRDtl.QRPOItemHdrID = '" & Trim(strQRPOItemHdrID) & "' " & _
                "                             AND gd.pGenRowID = QRDtl.DescrID " & _
                "                 ) " & _
                " ORDER BY DescrID "
            ' ------------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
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
            Response.Write("<td nowrap colspan='3' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='anctblQRItemDetails_PackagingAppearanceAndLabeling' name='anctblQRItemDetails_PackagingAppearanceAndLabeling' " _
                        & " href='javascript:ShowTree(" & Chr(34) & "QRItemDetails_PackagingAppearanceAndLabeling" & Chr(34) & ")' " _
                        & " class='questions Bold SmallCaps'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~150"))
            Response.Write("</a>")
            Response.Write("<input type='hidden' id='hdSavePackagingApperanceLabelDescription' name='hdSavePackagingApperanceLabelDescription' value = '' />")
            Response.Write("</td>")
            ' -------------------------------------------------------------
            ' ----- Save Button -------------------------------------------
            Response.Write("<td nowrap align='right' valign='middle' class='BorderTopSilver BorderRightSilver'>")
            If intMode > 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none; float:right;' type='button' value='Save' onclick='javascript:ClickServerSideButton(" & Chr(34) & btnSubmit.ClientID & Chr(34) & ")'/>")
            Response.Write("</td>")
            ' -------------------------------------------------------------
            ' ---- Inspection Level --------------------------------------
            Response.Write("<td nowrap width='1%' id='exQRItemDetails_PackagingAppearanceAndLabeling' name='exQRItemDetails_PackagingAppearanceAndLabeling' align='right' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "ILN" & Chr(34) & "," & Chr(34) & "301066000" & Chr(34) & ")' class='questions Bold'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~230") & "</a>&nbsp;</td>")

            Response.Write("<td width='1%' nowrap id='exQRItemDetails_PackagingAppearanceAndLabeling' name='exQRItemDetails_PackagingAppearanceAndLabeling' align='left' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            DisplayHTMLCombo("PKG_App_InspectionLevelID", "100px", "GetQRSampleSizeForPacking(this.id," & Chr(34) & "PKG_App" & Chr(34) & ")")
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Inspection Results -------------------------------------
            Response.Write("<td nowrap width='1%' id='exQRItemDetails_PackagingAppearanceAndLabeling' name='exQRItemDetails_PackagingAppearanceAndLabeling' align='right' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "GEN025" & Chr(34) & "," & Chr(34) & "530" & Chr(34) & ")' class='questions Bold'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~136") & "</a>&nbsp;</td>")

            Response.Write("<td width='1%' nowrap id='exQRItemDetails_PackagingAppearanceAndLabeling' name='exQRItemDetails_PackagingAppearanceAndLabeling' align='left' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            DisplayHTMLCombo("PKG_App_InspectionResultID", "100px", "jsSetOverAllResult(" & Chr(34) & "PKG_App_InspectionResultID" & Chr(34) & ")")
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
            Response.Write("&nbsp;<a class='AncHomePage' href=javascript:jsCallMasterForm(" & Chr(34) & "320" & Chr(34) & "," & Chr(34) & "" & Chr(34) & ")>")
            Response.Write(Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~231"), " ", "<br />") & "</a>&nbsp;</td>")

            Response.Write("<td nowrap width='40%' align='center' valign='middle' class='questext2 Bold'>")
            Response.Write("&nbsp;<a class='AncHomePage' href=javascript:jsCallMasterForm(" & Chr(34) & "GEN025" & Chr(34) & "," & Chr(34) & "530" & Chr(34) & ")>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~136") & "</a>&nbsp;</td>")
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
            Response.Write("<a class='AncHomePage' href=javascript:jsCallMasterForm(" & Chr(34) & "GEN025" & Chr(34) & "," & Chr(34) & "550" & Chr(34) & ")>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~53") & "</a>&nbsp;</td>")

            Response.Write("<td nowrap width='30%' align='center' valign='middle' class='BorderRightWhite questext2 Bold'>")
            Response.Write("&nbsp;<a class='AncHomePage' href=javascript:jsCallMasterForm(" & Chr(34) & "320" & Chr(34) & "," & Chr(34) & "" & Chr(34) & ")>")
            Response.Write(Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~231"), " ", "<br />") & "</a>&nbsp;</td>")

            Response.Write("<td nowrap width='30%' align='center' valign='middle' class='questext2 Bold'>")
            Response.Write("&nbsp;<a class='AncHomePage' href=javascript:jsCallMasterForm(" & Chr(34) & "GEN025" & Chr(34) & "," & Chr(34) & "530" & Chr(34) & ")>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~136") & "</a>&nbsp;</td>")

            Response.Write("</tr>")
            ' -----------------------------------------------------------------

            ' ----------- Table Data ------------------------------------------
            Dim strOnChange As String
            If Not IsNothing(dtPkgApperance) AndAlso dtPkgApperance.Rows.Count > 0 Then
                For intLoop = 0 To dtPkgApperance.Rows.Count - 1
                    strOnChange = ""
                    Response.Write("<tr height='24' class='white'>")
                    Response.Write("<td width='1%' nowrap align='right' class='BorderRight BorderTop questext2' valign='middle'>&nbsp;" & (intLoop + 1) & "</td>")
                    Response.Write("<td width = '39%' nowrap align='left' class='BorderRight BorderTop questext2' valign='middle'>")
                    Response.Write("" & Trim(dtPkgApperance.Rows(intLoop).Item("DescrIDDs")) & "")
                    Response.Write("<input type='hidden' id='hdPkgApperance_pRowID_" & intLoop & "' name='hdPkgApperance_pRowID_" & intLoop & "' value='" & Trim(dtPkgApperance.Rows(intLoop).Item("pRowID")) & "' />")
                    Response.Write("<input type='hidden' id='hdPkgApperance_DescrID_" & intLoop & "' name='hdPkgApperance_DescrID_" & intLoop & "' value='" & Trim(dtPkgApperance.Rows(intLoop).Item("DescrID")) & "' />")
                    Response.Write("&nbsp;</td>")

                    ' Sample Size
                    Response.Write("<td width = '30%' nowrap align='center' valign='middle' class='BorderTop questext2'>")
                    If blnSampleSizeCode Then
                        strOnChange = "jsChangeSampleSizeByID(" & Chr(34) & "PkgApperance_SampleSizeID" & Chr(34) & ", " & intLoop & ")"
                    Else : strOnChange = "SetComboBoxByID(" & Chr(34) & "cboPkgApperance_SampleSizeID_" & intLoop & Chr(34) & ", " & Chr(34) & "hdPkgApperance_SampleSizeID_" & intLoop & Chr(34) & ", " & Chr(34) & Chr(34) & ")"
                    End If
                    Response.Write("<select id='cboPkgApperance_SampleSizeID_" & intLoop & "' name='cboPkgApperance_SampleSizeID_" & intLoop & "' " & _
                         " " & IIf(intMode > 0, " onchange='" & strOnChange & "'  ", " disabled ") & " class='InputBorder questext2' style='width:120px;'></select>")

                    Response.Write("<input type='text' id='txtPkgApperance_SampleSizeIDValue_" & intLoop & "' name='txtPkgApperance_SampleSizeIDValue_" & intLoop & "' maxlength='10' " & _
                            " value='" & Format(Val(dtPkgApperance.Rows(intLoop).Item("SampleSizeIDValue")), 0) & "' " & IIf(intMode > 0, "onblur='checkNumeric(this,0)'", " readOnly ") & "  " & _
                            " class='" & IIf(intMode > 0, " InputBorder ", " InputNoBorder ") & " questext2' " & _
                            " style='width:40px;text-align:right;background-color:transparent;" & IIf(blnSampleSizeCode AndAlso Trim(dtPkgApperance.Rows(intLoop).Item("SampleSizeID")) = "" AndAlso Val(dtPkgApperance.Rows(intLoop).Item("SampleSizeIDValue")) > 0, "", "display:none;") & "' />")
                    Response.Write("<input type='hidden' id='hdPkgApperance_SampleSizeID_" & intLoop & "' name='hdPkgApperance_SampleSizeID_" & intLoop & "' value='" & Trim(dtPkgApperance.Rows(intLoop).Item("SampleSizeID")) & "' />")
                    Response.Write("</td>")

                    ' Inspection Result
                    Response.Write("<td width = '30%' nowrap align='center' valign='middle' class='BorderTop questext2'>")
                    strOnChange = "SetComboBoxByID(" & Chr(34) & "cboPkgApperance_InspectionResultID_" & intLoop & Chr(34) & ", " & Chr(34) & "hdPkgApperance_InspectionResultID_" & intLoop & Chr(34) & ", " & Chr(34) & Chr(34) & ")"
                    Response.Write(" <select id='cboPkgApperance_InspectionResultID_" & intLoop & "' name='cboPkgApperance_InspectionResultID_" & intLoop & "' " & _
                         " " & IIf(intMode > 0, " onchange='" & strOnChange & "'  ", " disabled ") & " class='InputBorder questext2' style='width:120px;'></select>")
                    Response.Write(" <input type='hidden' id='hdPkgApperance_InspectionResultID_" & intLoop & "' name='hdPkgApperance_InspectionResultID_" & intLoop & "' value='" & dtPkgApperance.Rows(intLoop).Item("InspectionResultID") & "' />")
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
            Response.Write("<tr id = 'exQRItemDetails_PackagingAppearanceAndLabeling' name = 'exQRItemDetails_PackagingAppearanceAndLabeling' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td colspan='10' align='left' class='BorderLeftSilver BorderRightSilver BorderTop questext2 Bold'>")
            Response.Write("&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~52") & "&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr id = 'exQRItemDetails_PackagingAppearanceAndLabeling' name = 'exQRItemDetails_PackagingAppearanceAndLabeling' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderLeftSilver'>&nbsp;</td>")
            Response.Write("<td colspan='9' align='left' class='BorderRightSilver questions'>")
            Response.Write("<textarea id='txtPKG_App_Remark' name='txtPKG_App_Remark' class='InputBorder questext2' style='width:100%' rows='4' cols='150' " & IIf(intMode > 0, "", " readOnly ") & ">" & Trim(dtQRItemHdr.Rows(0).Item("PKG_App_Remark")) & "</textarea>")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' -------------------------------------------------------------

            Response.Write("<td  colspan='10' nowrap align='left' class='BorderTopSilver'>&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("</table>")
        End Sub

        Private Sub DisplayQRItemDetails_PackagingAppearanceRow(ByVal sField As String, ByVal sCaption As String)
            Dim strStyle, strOnChange As String
            strStyle = "" : strOnChange = ""
            If Not sField.ToLower().StartsWith("unit") AndAlso Not sField.ToLower().StartsWith("ship") Then
                If IsDBNull(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sField & "_SpecificationQty")) OrElse Val(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sField & "_SpecificationQty")) <= 0 Then strStyle = "style='display:none'"
            End If

            Response.Write("<tr height='24' class='white' " & strStyle & ">")
            Response.Write("<td nowrap width='20%' align='left' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;" & sCaption & "&nbsp;</td>")

            If blnSampleSizeCode Then strOnChange = "jsChangeSampleSizeByID(" & Chr(34) & "PKG_App_" & sField & "_SampleSizeID" & Chr(34) & ", -1)"
            Response.Write("<td nowrap width='40%' align='center' valign='middle' class='BorderRight BorderTop questext2'>")
            DisplayHTMLCombo("PKG_App_" & sField & "_SampleSizeID", "100px", strOnChange, "PKG_App_" & sField & "_SampleSizeIDValue")
            Response.Write("</td>")

            Response.Write("<td nowrap width='40%' align='center' valign='middle' class='BorderTop questext2'>")
            DisplayHTMLCombo("PKG_App_" & sField & "_InspectionResultID", "100px")
            Response.Write("</td>")
            Response.Write("</tr>")

        End Sub

        Private Function BuildJScript_QRItemDetails_PackagingAppearance() As System.Text.StringBuilder
            If Not blnPackagingAppearance OrElse IsNothing(dtPkgApperance) Then Return New Text.StringBuilder("")

            Dim scScript As New System.Text.StringBuilder

            ' ------- Varibles ------------------------------------------------
            scScript.Append(" var iPkgApperance_Length = 0; " & vbNewLine)
            If Not IsNothing(dtPkgApperance) Then scScript.Append(" iPkgApperance_Length = " & dtPkgApperance.Rows.Count & "; " & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- Fill Header Combo ---------------------------------------
            scScript.Append(" FillComboFromArray('cboPKG_App_InspectionLevelID', InspectionLevelArray, 'hdPKG_App_InspectionLevelID'); " & vbNewLine)
            scScript.Append(" FillComboFromArray('cboPKG_App_InspectionResultID', InspectionResultArray, 'hdPKG_App_InspectionResultID'); " & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- Fill Pallet Combo ---------------------------------------
            scScript.Append(" FillComboFromArray('cboPKG_App_Pallet_SampleSizeID', SampleSizeIDArray, 'hdPKG_App_Pallet_SampleSizeID', '', '" & IIf(blnSampleSizeCode, "txtPKG_App_Pallet_SampleSizeIDValue", "") & "'); " & vbNewLine)
            scScript.Append(" FillComboFromArray('cboPKG_App_Pallet_InspectionResultID', InspectionResultArray, 'hdPKG_App_Pallet_InspectionResultID'); " & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- Fill Master Combo ---------------------------------------
            scScript.Append(" FillComboFromArray('cboPKG_App_Master_SampleSizeID', SampleSizeIDArray, 'hdPKG_App_Master_SampleSizeID', '', '" & IIf(blnSampleSizeCode, "txtPKG_App_Master_SampleSizeIDValue", "") & "'); " & vbNewLine)
            scScript.Append(" FillComboFromArray('cboPKG_App_Master_InspectionResultID', InspectionResultArray, 'hdPKG_App_Master_InspectionResultID'); " & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- Fill Inner Combo ---------------------------------------
            scScript.Append(" FillComboFromArray('cboPKG_App_Inner_SampleSizeID', SampleSizeIDArray, 'hdPKG_App_Inner_SampleSizeID', '', '" & IIf(blnSampleSizeCode, "txtPKG_App_Inner_SampleSizeIDValue", "") & "'); " & vbNewLine)
            scScript.Append(" FillComboFromArray('cboPKG_App_Inner_InspectionResultID', InspectionResultArray, 'hdPKG_App_Inner_InspectionResultID'); " & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- Fill Unit Combo -----------------------------------------
            scScript.Append(" FillComboFromArray('cboPKG_App_Unit_SampleSizeID', SampleSizeIDArray, 'hdPKG_App_Unit_SampleSizeID', '', '" & IIf(blnSampleSizeCode, "txtPKG_App_Unit_SampleSizeIDValue", "") & "'); " & vbNewLine)
            scScript.Append(" FillComboFromArray('cboPKG_App_Unit_InspectionResultID', InspectionResultArray, 'hdPKG_App_Unit_InspectionResultID'); " & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- Fill Shipping Mark Combo --------------------------------
            scScript.Append(" FillComboFromArray('cboPKG_App_ShippingMark_SampleSizeID', SampleSizeIDArray, 'hdPKG_App_ShippingMark_SampleSizeID', '', '" & IIf(blnSampleSizeCode, "txtPKG_App_ShippingMark_SampleSizeIDValue", "") & "'); " & vbNewLine)
            scScript.Append(" FillComboFromArray('cboPKG_App_ShippingMark_InspectionResultID', InspectionResultArray, 'hdPKG_App_ShippingMark_InspectionResultID'); " & vbNewLine)
            ' -----------------------------------------------------------------

            '-----------Load Combo for Label Description ----------------------
            scScript.Append(" jsFillPKG_App_LabelDescrCombo(); " & vbNewLine)
            scScript.Append(" function jsFillPKG_App_LabelDescrCombo() { " & vbNewLine)
            scScript.Append("   var i; " & vbNewLine)
            scScript.Append("   for(i=0; i < getNumeric(iPkgApperance_Length); i++) { " & vbNewLine)
            scScript.Append("       FillComboFromArray('cboPkgApperance_SampleSizeID_'+ i, SampleSizeIDArray, 'hdPkgApperance_SampleSizeID_' + i, '', " & IIf(blnSampleSizeCode, "'txtPkgApperance_SampleSizeIDValue_' + i", "''") & "); " & vbNewLine)
            scScript.Append("       FillComboFromArray('cboPkgApperance_InspectionResultID_'+ i, InspectionResultArray, 'hdPkgApperance_InspectionResultID_'+ i); " & vbNewLine)
            scScript.Append("   } // for" & vbNewLine)
            scScript.Append(" }" & vbNewLine)
            '------------------------------------------------------------------

            ' ------- Get Object Values to Save -------------------------------
            scScript.Append(" function jsOnSave_PackagingAppearance_LabelDetails() { " & vbNewLine)
            scScript.Append("   var i, sSaveStr=''; " & vbNewLine)

            scScript.Append("   for(i=0; i < getNumeric(iPkgApperance_Length); i++) {" & vbNewLine)
            scScript.Append("      sSaveStr += ((sSaveStr=='') ? '' : '~') " & vbNewLine)
            scScript.Append("         + GetValueByID('hdPkgApperance_DescrID_' + i) " & vbNewLine)
            scScript.Append("         +'|'+ GetValueByID('hdPkgApperance_SampleSizeID_' + i)" & vbNewLine)
            scScript.Append("         +'|'+ getNumeric(jsGetSampleSizeValue('PkgApperance_SampleSizeID', i)) " & vbNewLine)
            scScript.Append("         +'|'+ GetValueByID('hdPkgApperance_InspectionResultID_' + i);" & vbNewLine)
            scScript.Append("   } // for " & vbNewLine)

            scScript.Append("   SetValue('hdSavePackagingApperanceLabelDescription', sSaveStr); " & vbNewLine)
            scScript.Append("   return true; " & vbNewLine)
            scScript.Append("} " & vbNewLine)
            '------------------------------------------------------------------

            Return scScript
        End Function

        Private Sub GetQRItemDetails_PackagingAppearance()
            If Not blnPackagingAppearance OrElse IsNothing(dtPkgApperance) Then Return
            ' ================= Packaging - Apperance Details =======================================
            ' ------- GET Header Details --------------------------------------
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_App_InspectionLevelID", Trim(Request("hdPKG_App_InspectionLevelID")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_App_InspectionResultID", Trim(Request("hdPKG_App_InspectionResultID")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_App_Remark", Trim(Request("txtPKG_App_Remark")), False)
            ' -----------------------------------------------------------------

            ' ------- GET Pallet Details --------------------------------------
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_App_Pallet_SampleSizeID", Trim(Request("hdPKG_App_Pallet_SampleSizeID")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_App_Pallet_SampleSizeIDValue", Val(Request("txtPKG_App_Pallet_SampleSizeIDValue")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_App_Pallet_InspectionResultID", Trim(Request("hdPKG_App_Pallet_InspectionResultID")), False)
            ' -----------------------------------------------------------------

            ' ------- GET Master Details --------------------------------------
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_App_Master_SampleSizeID", Trim(Request("hdPKG_App_Master_SampleSizeID")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_App_Master_SampleSizeIDValue", Val(Request("txtPKG_App_Master_SampleSizeIDValue")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_App_Master_InspectionResultID", Trim(Request("hdPKG_App_Master_InspectionResultID")), False)
            ' -----------------------------------------------------------------

            ' ------- GET Inner Details --------------------------------------
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_App_Inner_SampleSizeID", Trim(Request("hdPKG_App_Inner_SampleSizeID")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_App_Inner_SampleSizeIDValue", Val(Request("txtPKG_App_Inner_SampleSizeIDValue")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_App_Inner_InspectionResultID", Trim(Request("hdPKG_App_Inner_InspectionResultID")), False)
            ' -----------------------------------------------------------------

            ' ------- GET Unit Details ----------------------------------------
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_App_Unit_SampleSizeID", Trim(Request("hdPKG_App_Unit_SampleSizeID")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_App_Unit_SampleSizeIDValue", Val(Request("txtPKG_App_Unit_SampleSizeIDValue")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_App_Unit_InspectionResultID", Trim(Request("hdPKG_App_Unit_InspectionResultID")), False)
            ' -----------------------------------------------------------------

            ' ------- GET Shipping Mark Details -------------------------------
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_App_ShippingMark_SampleSizeID", Trim(Request("hdPKG_App_ShippingMark_SampleSizeID")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_App_ShippingMark_SampleSizeIDValue", Val(Request("txtPKG_App_ShippingMark_SampleSizeIDValue")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_App_ShippingMark_InspectionResultID", Trim(Request("hdPKG_App_ShippingMark_InspectionResultID")), False)
            ' -----------------------------------------------------------------
            ' =======================================================================================

            ' ================= Packaging - Labeling Details ========================================
            Dim drDetails() As DataRow
            Dim arrDetails(), arrRowDetail() As String
            Dim intCount As Integer

            arrRowDetail = Split(Request("hdSavePackagingApperanceLabelDescription"), "~")
            If IsNothing(arrRowDetail) Then Exit Sub

            For intCount = 0 To arrRowDetail.Length - 1
                arrDetails = Split(arrRowDetail(intCount), "|")
                If arrDetails.Length < 4 Then ReDim Preserve arrDetails(3)
                drDetails = dtPkgApperance.Select("DescrID = '" & Trim(arrDetails(0)) & "'")

                If drDetails.Length > 0 Then
                    If Trim(drDetails(0).Item("SampleSizeID")) <> Trim(arrDetails(1)) _
                            Or Val(drDetails(0).Item("SampleSizeIDValue")) <> Val(arrDetails(2)) _
                            Or Trim(drDetails(0).Item("InspectionResultID")) <> Trim(arrDetails(3)) Then
                        drDetails(0).Item("SampleSizeID") = Trim(arrDetails(1))
                        drDetails(0).Item("SampleSizeIDValue") = Val(arrDetails(2))
                        drDetails(0).Item("InspectionResultID") = Trim(arrDetails(3))
                        drDetails(0).Item("recDirty") = 1
                    End If
                End If
            Next
            ' =======================================================================================
        End Sub

        Private Function SaveQRItemDetails_PackagingAppearance(ByRef strQryUpdate As String) As Boolean
            If Not blnPackagingAppearance OrElse IsNothing(dtPkgApperance) Then Return True
            ' ------- Query to Save Header Details ----------------------------
            strQryUpdate &= " PKG_App_InspectionLevelID = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("PKG_App_InspectionLevelID")) = "", "NULL", "'" & Trim(dtQRItemHdr.Rows(0).Item("PKG_App_InspectionLevelID")) & "'") & ", " & _
                " PKG_App_InspectionResultID = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("PKG_App_InspectionResultID")) = "", "NULL", "'" & Trim(dtQRItemHdr.Rows(0).Item("PKG_App_InspectionResultID")) & "'") & ", " & _
                " PKG_App_Remark = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("PKG_App_Remark")) = "", "NULL", "N'" & Replace(Trim(dtQRItemHdr.Rows(0).Item("PKG_App_Remark")), "'", "''") & "'") & ", "
            ' -----------------------------------------------------------------

            ' ------- Query to Save Pallet Details ----------------------------
            strQryUpdate &= " PKG_App_Pallet_SampleSizeID = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("PKG_App_Pallet_SampleSizeID")) = "", "NULL", "'" & Trim(dtQRItemHdr.Rows(0).Item("PKG_App_Pallet_SampleSizeID")) & "'") & ", " & _
                " PKG_App_Pallet_SampleSizeValue = " & IIf(Val(dtQRItemHdr.Rows(0).Item("PKG_App_Pallet_SampleSizeIDValue")) <= 0, "NULL", Val(dtQRItemHdr.Rows(0).Item("PKG_App_Pallet_SampleSizeIDValue"))) & ", " & _
                " PKG_App_Pallet_InspectionResultID = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("PKG_App_Pallet_InspectionResultID")) = "", "NULL", "'" & Trim(dtQRItemHdr.Rows(0).Item("PKG_App_Pallet_InspectionResultID")) & "'") & ", "
            ' -----------------------------------------------------------------

            ' ------- Query to Save Master Details ----------------------------
            strQryUpdate &= " PKG_App_Master_SampleSizeID = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("PKG_App_Master_SampleSizeID")) = "", "NULL", "'" & Trim(dtQRItemHdr.Rows(0).Item("PKG_App_Master_SampleSizeID")) & "'") & ", " & _
                " PKG_App_Master_SampleSizeValue = " & IIf(Val(dtQRItemHdr.Rows(0).Item("PKG_App_Master_SampleSizeIDValue")) <= 0, "NULL", Val(dtQRItemHdr.Rows(0).Item("PKG_App_Master_SampleSizeIDValue"))) & ", " & _
                " PKG_App_Master_InspectionResultID = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("PKG_App_Master_InspectionResultID")) = "", "NULL", "'" & Trim(dtQRItemHdr.Rows(0).Item("PKG_App_Master_InspectionResultID")) & "'") & ", "
            ' -----------------------------------------------------------------

            ' ------- Query to Save Inner Details ----------------------------
            strQryUpdate &= " PKG_App_Inner_SampleSizeID = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("PKG_App_Inner_SampleSizeID")) = "", "NULL", "'" & Trim(dtQRItemHdr.Rows(0).Item("PKG_App_Inner_SampleSizeID")) & "'") & ", " & _
                " PKG_App_Inner_SampleSizeValue = " & IIf(Val(dtQRItemHdr.Rows(0).Item("PKG_App_Inner_SampleSizeIDValue")) <= 0, "NULL", Val(dtQRItemHdr.Rows(0).Item("PKG_App_Inner_SampleSizeIDValue"))) & ", " & _
                " PKG_App_Inner_InspectionResultID = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("PKG_App_Inner_InspectionResultID")) = "", "NULL", "'" & Trim(dtQRItemHdr.Rows(0).Item("PKG_App_Inner_InspectionResultID")) & "'") & ", "
            ' -----------------------------------------------------------------

            ' ------- Query to Save Unit Details ------------------------------
            strQryUpdate &= " PKG_App_Unit_SampleSizeID = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("PKG_App_Unit_SampleSizeID")) = "", "NULL", "'" & Trim(dtQRItemHdr.Rows(0).Item("PKG_App_Unit_SampleSizeID")) & "'") & ", " & _
                " PKG_App_Unit_SampleSizeValue = " & IIf(Val(dtQRItemHdr.Rows(0).Item("PKG_App_Unit_SampleSizeIDValue")) <= 0, "NULL", Val(dtQRItemHdr.Rows(0).Item("PKG_App_Unit_SampleSizeIDValue"))) & ", " & _
                " PKG_App_Unit_InspectionResultID = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("PKG_App_Unit_InspectionResultID")) = "", "NULL", "'" & Trim(dtQRItemHdr.Rows(0).Item("PKG_App_Unit_InspectionResultID")) & "'") & ", "
            ' -----------------------------------------------------------------

            ' ------- Query to Save Shipping Mark Details ---------------------
            strQryUpdate &= " PKG_App_ShippingMark_SampleSizeID = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("PKG_App_ShippingMark_SampleSizeID")) = "", "NULL", "'" & Trim(dtQRItemHdr.Rows(0).Item("PKG_App_ShippingMark_SampleSizeID")) & "'") & ", " & _
                " PKG_App_ShippingMark_SampleSizeValue = " & IIf(Val(dtQRItemHdr.Rows(0).Item("PKG_App_ShippingMark_SampleSizeIDValue")) <= 0, "NULL", Val(dtQRItemHdr.Rows(0).Item("PKG_App_ShippingMark_SampleSizeIDValue"))) & ", " & _
                " PKG_App_ShippingMark_InspectionResultID = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("PKG_App_ShippingMark_InspectionResultID")) = "", "NULL", "'" & Trim(dtQRItemHdr.Rows(0).Item("PKG_App_ShippingMark_InspectionResultID")) & "'") & ", "
            ' -----------------------------------------------------------------

            Dim strNewID As String
            Dim blnSaveRecord As Boolean
            ' ------- Save Labelling Details ----------------------------------
            For intLoop = 0 To dtPkgApperance.Rows.Count - 1
                strQry = "" : strNewID = ""
                If Val(dtPkgApperance.Rows(intLoop).Item("recDirty")) < 1 Then Continue For
                blnSaveRecord = Trim(dtPkgApperance.Rows(intLoop).Item("SampleSizeID")) <> "" Or Trim(dtPkgApperance.Rows(intLoop).Item("InspectionResultID")) <> ""
                If Not blnSaveRecord AndAlso blnSampleSizeCode Then
                    blnSaveRecord = Val(dtPkgApperance.Rows(intLoop).Item("SampleSizeIDValue")) > 0
                End If

                If Trim(dtPkgApperance.Rows(intLoop).Item("pRowID")) = "" Then
                    If blnSaveRecord Then
                        strNewID = CommonFxn.GenerateNewID("QRPOItemDtl_PKG_App_Details")
                        strQry = " INSERT INTO QRPOItemDtl_PKG_App_Details (pRowID, LocID, QRHdrID, QRPOItemHdrID, " & _
                            "       DescrID, SampleSizeID, SampleSizeValue, InspectionResultID, recEnable, recAddDt, recDt, recUser)  " & _
                            " VALUES('" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "',  " & _
                            " '" & strQRHdrID & "','" & strQRPOItemHdrID & "',  " & _
                            " " & IIf(Trim(dtPkgApperance.Rows(intLoop).Item("DescrID")) = "", "NULL", "'" & Trim(dtPkgApperance.Rows(intLoop).Item("DescrID")) & "'") & ",  " & _
                            " " & IIf(Trim(dtPkgApperance.Rows(intLoop).Item("SampleSizeID")) = "", "NULL", "'" & Trim(dtPkgApperance.Rows(intLoop).Item("SampleSizeID")) & "'") & ",  " & _
                            " " & IIf(Val(dtPkgApperance.Rows(intLoop).Item("SampleSizeIDValue")) <= 0, "NULL", Val(dtPkgApperance.Rows(intLoop).Item("SampleSizeIDValue"))) & ",  " & _
                            " " & IIf(Trim(dtPkgApperance.Rows(intLoop).Item("InspectionResultID")) = "", "NULL", "'" & Trim(dtPkgApperance.Rows(intLoop).Item("InspectionResultID")) & "'") & ",  " & _
                            " 1, getDate(), getdate(),'" & CommonFxn.User.ID & "')"
                    End If
                Else
                    strNewID = Trim(dtPkgApperance.Rows(intLoop).Item("pRowID"))
                    If blnSaveRecord Then
                        strQry = " UPDATE QRPOItemDtl_PKG_App_Details SET " & _
                            "   SampleSizeID = " & IIf(Trim(dtPkgApperance.Rows(intLoop).Item("SampleSizeID")) = "", "NULL", "'" & Trim(dtPkgApperance.Rows(intLoop).Item("SampleSizeID")) & "'") & ",  " & _
                            "   SampleSizeValue = " & IIf(Val(dtPkgApperance.Rows(intLoop).Item("SampleSizeIDValue")) <= 0, "NULL", Val(dtPkgApperance.Rows(intLoop).Item("SampleSizeIDValue"))) & ",  " & _
                            "   InspectionResultID = " & IIf(Trim(dtPkgApperance.Rows(intLoop).Item("InspectionResultID")) = "", "NULL", "'" & Trim(dtPkgApperance.Rows(intLoop).Item("InspectionResultID")) & "'") & ",  " & _
                            "   recDt=getdate(), recUser='" & CommonFxn.User.ID & "'  " & _
                            " WHERE pRowID = '" & strNewID & "' "
                    Else
                        strQry = " DELETE QRPOItemDtl_PKG_App_Details WHERE pRowID = '" & strNewID & "' "
                    End If
                End If
                If Trim(strQry) <> "" Then If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False

            Next
            ' -----------------------------------------------------------------

            Return True
        End Function
#End Region

#Region " Packaging Measurement, Weight and Quantity "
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
            Response.Write("<td nowrap colspan='3' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='anctblQRItemDetails_PackagingMeasurementWeightQuantity' name='anctblQRItemDetails_PackagingMeasurementWeightQuantity' " _
                        & " href='javascript:ShowTree(" & Chr(34) & "QRItemDetails_PackagingMeasurementWeightQuantity" & Chr(34) & ")' " _
                        & " class='questions Bold SmallCaps'>")
            Response.Write("&nbsp;" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~51~85") & "&nbsp;</td>")
            'Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~151"))

            Response.Write("</a></td>")
            ' -------------------------------------------------------------s
            ' ----- Save Button -------------------------------------------
            Response.Write("<td nowrap align='right' valign='middle' class='BorderTopSilver BorderRightSilver'>")
            If intMode > 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none; float:right;' type='button' value='Save' onclick='javascript:ClickServerSideButton(" & Chr(34) & btnSubmit.ClientID & Chr(34) & ")'/>")
            Response.Write("</td>")
            ' -------------------------------------------------------------
            ' ---- Inspection Level --------------------------------------
            Response.Write("<td nowrap width='1%' id='exQRItemDetails_PackagingMeasurementWeightQuantity' name='exQRItemDetails_PackagingMeasurementWeightQuantity' align='right' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "ILN" & Chr(34) & "," & Chr(34) & "301066000" & Chr(34) & ")' class='questions Bold'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~230") & "</a>&nbsp;</td>")

            Response.Write("<td width='1%' nowrap id='exQRItemDetails_PackagingMeasurementWeightQuantity' name='exQRItemDetails_PackagingMeasurementWeightQuantity' align='left' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            DisplayHTMLCombo("PKG_Me_InspectionLevelID", "100px", "GetQRSampleSizeForPacking(this.id," & Chr(34) & "PKG_Me" & Chr(34) & ")")
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Inspection Results -------------------------------------
            Response.Write("<td nowrap width='1%' id='exQRItemDetails_PackagingMeasurementWeightQuantity' name='exQRItemDetails_PackagingMeasurementWeightQuantity' align='right' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "GEN025" & Chr(34) & "," & Chr(34) & "530" & Chr(34) & ")' class='questions Bold'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~136") & "</a>&nbsp;</td>")

            Response.Write("<td width='1%' nowrap id='exQRItemDetails_PackagingMeasurementWeightQuantity' name='exQRItemDetails_PackagingMeasurementWeightQuantity' align='left' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            DisplayHTMLCombo("PKG_Me_InspectionResultID", "100px", "jsSetOverAllResult(" & Chr(34) & "PKG_Me_InspectionResultID" & Chr(34) & ")")
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Top ----------------------------------------------------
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
            Response.Write("<td nowrap width='6%' rowspan='2' align='center' valign='middle' class='silver BorderLeftSilver BorderRightWhite BorderTopSilver questext2 Bold'>&nbsp;" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~51~86") & "&nbsp;</td>")
            Response.Write("<td nowrap width='2%' rowspan='2' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver questext2 Bold'>")
            Response.Write("&nbsp;<a class='AncHomePage' href=javascript:jsCallMasterForm(" & Chr(34) & "320" & Chr(34) & "," & Chr(34) & "" & Chr(34) & ")>")
            Response.Write(Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~231"), " ", "<br />") & "</a>&nbsp;</td>")

            Dim mType = ""
            If dtQRItemDtl.Rows(0)("OPDescr").ToString() = "" OrElse dtQRItemDtl.Rows(0)("OPDescr").ToString().Substring(0, 1) = "0" Then
                mType = "inches"
            ElseIf dtQRItemDtl.Rows(0)("OPDescr").ToString().Substring(0, 1) = "1" Then
                mType = "cms"
            Else : mType = "mm"
            End If

            Response.Write("<td nowrap width='45%' colspan='6' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver questext2 Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~54") & "&nbsp;(" & mType & ")</td>")
            Response.Write("<td nowrap width='45%' colspan='6' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver questext2 Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~233") & "&nbsp;(" & mType & ")</td>")

            Response.Write("<td nowrap width='1%' rowspan='2' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver questext2 Bold'>&nbsp;Digitals&nbsp;</td>")

            Response.Write("<td nowrap width='2%' rowspan='2' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver questext2 Bold'>")
            Response.Write("&nbsp;<a class='AncHomePage' href=javascript:jsCallMasterForm(" & Chr(34) & "GEN025" & Chr(34) & "," & Chr(34) & "530" & Chr(34) & ")>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~136") & "</a>&nbsp;</td>")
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
            Response.Write("<tr id = 'exQRItemDetails_PackagingMeasurementWeightQuantity' name = 'exQRItemDetails_PackagingMeasurementWeightQuantity' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td colspan='10' align='left' class='BorderLeftSilver BorderRightSilver BorderTop questext2 Bold'>")
            Response.Write("&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~52") & "&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr id = 'exQRItemDetails_PackagingMeasurementWeightQuantity' name = 'exQRItemDetails_PackagingMeasurementWeightQuantity' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderLeftSilver'>&nbsp;</td>")
            Response.Write("<td colspan='9' align='left' class='BorderRightSilver questions'>")
            Response.Write("<textarea id='txtPKG_Me_Remark' name='txtPKG_Me_Remark' class='InputBorder questext2' style='width:100%' rows='4' cols='150' " & IIf(intMode > 0, "", " readOnly ") & ">" & Trim(dtQRItemHdr.Rows(0).Item("PKG_Me_Remark")) & "</textarea>")
            Response.Write("</td>")
            Response.Write("</tr>")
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
            End If

            Response.Write("<tr height='24' class='white' " & strStyle & ">")
            Response.Write("<td nowrap width='6%' align='left' valign='middle' class='BorderLeftSilver BorderRight BorderTop questext2'>&nbsp;" & sCaption & "&nbsp;</td>")

            Response.Write("<td nowrap width='2%' align='center' valign='middle' class='BorderRightSilver BorderTop questext2'>")
            DisplayHTMLCombo("PKG_Me_" & sRow & "_SampleSizeID", "100px", _
                             IIf(blnSampleSizeCode, "jsChangeSampleSizeByID(" & Chr(34) & "PKG_Me_" & sRow & "_SampleSizeID" & Chr(34) & ", -1)", ""), "PKG_Me_" & sRow & "_SampleSizeIDValue")
            Response.Write("</td>")

            ' ==== Specifications ========================================================================================
            Response.Write("<td nowrap width='8%' align='center' valign='middle' class='BorderRight BorderTop questext2'>")
            DisplayHTMLText("PKG_Me_" & sRow & "_SpecificationL", 8, "100%", 2, True, "", "")
            Response.Write("</td>")

            Response.Write("<td nowrap width='8%' align='center' valign='middle' class='BorderRight BorderTop questext2'>")
            DisplayHTMLText("PKG_Me_" & sRow & "_SpecificationB", 8, "100%", 2, True, "", "")
            Response.Write("</td>")

            Response.Write("<td nowrap width='8%' align='center' valign='middle' class='BorderRight BorderTop questext2'>")
            DisplayHTMLText("PKG_Me_" & sRow & "_SpecificationH", 8, "100%", 2, True, "", "")
            Response.Write("</td>")

            Response.Write("<td nowrap width='8%' align='center' valign='middle' class='BorderRight BorderTop questext2'>")
            DisplayHTMLText("PKG_Me_" & sRow & "_SpecificationWt", 12, "100%", 3, True, "", "")
            Response.Write("</td>")

            Response.Write("<td nowrap width='8%' align='center' valign='middle' class='BorderRight BorderTop questext2'>")
            DisplayHTMLText("PKG_Me_" & sRow & "_SpecificationCBM", 12, "100%", 3, True, "", "")
            Response.Write("</td>")

            Response.Write("<td nowrap width='8%' align='center' valign='middle' class='BorderRightSilver BorderTop questext2'>")
            If sRow.ToLower().StartsWith("unit") Then
                Response.Write("&nbsp;")
            Else
                DisplayHTMLText("PKG_Me_" & sRow & "_SpecificationQty", 8, "100%", 0, True, "", "")
            End If
            Response.Write("</td>")
            ' ----=--------------------------------------------------------
            ' ============================================================================================================

            ' ==== Findings ==============================================================================================
            ' ---- Dimension Length ---------------------------------------
            dVal1 = dVal2 = 0 : strStyle = "text-align:center;"
            If Not IsDBNull(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationL")) Then dVal1 = Convert.ToDouble(Format(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationL"), "0.##"))
            dVal2 = Convert.ToDouble(Format(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_FindingL"), "0.##"))
            If dVal1 <> 0 And (dVal2 = 0 Or dVal2 <> dVal1) And Not IsDBNull(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationL")) Then strStyle = "border-color:red;"

            Response.Write("<td nowrap width='8%' align='center' valign='middle' class='BorderRight BorderTop questext2'>")
            DisplayHTMLText("PKG_Me_" & sRow & "_FindingL", 8, "100%", 2, False, _
                "onblur='compareNumValues(" & Chr(34) & "txtPKG_Me_" & sRow & "_SpecificationL" & Chr(34) & "," & Chr(34) & "txtPKG_Me_" & sRow & "_FindingL" & Chr(34) & ")'", strStyle)
            Response.Write("</td>")
            ' ----=--------------------------------------------------------

            ' ---- Dimension Breadth --------------------------------------
            dVal1 = dVal2 = 0 : strStyle = ""
            If Not IsDBNull(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationB")) Then dVal1 = Convert.ToDouble(Format(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationB"), "0.##"))
            dVal2 = Convert.ToDouble(Format(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_FindingB"), "0.##"))
            If dVal1 <> 0 And (dVal2 = 0 Or dVal2 <> dVal1) And Not IsDBNull(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationB")) Then strStyle = "border-color:red;"

            Response.Write("<td nowrap width='8%' align='center' valign='middle' class='BorderRight BorderTop questext2'>")
            DisplayHTMLText("PKG_Me_" & sRow & "_FindingB", 8, "100%", 2, False, _
                "onblur='compareNumValues(" & Chr(34) & "txtPKG_Me_" & sRow & "_SpecificationB" & Chr(34) & "," & Chr(34) & "txtPKG_Me_" & sRow & "_FindingB" & Chr(34) & ")'", strStyle)
            Response.Write("</td>")
            ' ----=--------------------------------------------------------

            ' ---- Dimension Height ---------------------------------------
            dVal1 = dVal2 = 0 : strStyle = ""
            If Not IsDBNull(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationH")) Then dVal1 = Convert.ToDouble(Format(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationH"), "0.##"))
            dVal2 = Convert.ToDouble(Format(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_FindingH"), "0.##"))
            If dVal1 <> 0 And (dVal2 = 0 Or dVal2 <> dVal1) And Not IsDBNull(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationH")) Then strStyle = "border-color:red;"

            Response.Write("<td nowrap width='8%' align='center' valign='middle' class='BorderRight BorderTop questext2'>")
            DisplayHTMLText("PKG_Me_" & sRow & "_FindingH", 8, "100%", 2, False, _
                "onblur='compareNumValues(" & Chr(34) & "txtPKG_Me_" & sRow & "_SpecificationH" & Chr(34) & "," & Chr(34) & "txtPKG_Me_" & sRow & "_FindingH" & Chr(34) & ")'", strStyle)
            Response.Write("</td>")
            ' ----=--------------------------------------------------------

            ' ---- Weight -------------------------------------------------
            dVal1 = dVal2 = 0 : strStyle = ""
            If Not IsDBNull(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationWt")) Then dVal1 = Convert.ToDouble(Format(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationWt"), "0.###"))
            dVal2 = Convert.ToDouble(Format(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_FindingWt"), "0.###"))
            If dVal1 <> 0 And (dVal2 = 0 Or dVal2 <> dVal1) And Not IsDBNull(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationWt")) Then strStyle = "border-color:red;"

            Response.Write("<td nowrap width='8%' align='center' valign='middle' class='BorderRight BorderTop questext2'>")
            DisplayHTMLText("PKG_Me_" & sRow & "_FindingWt", 12, "100%", 3, False, _
                "onblur='compareNumValues(" & Chr(34) & "txtPKG_Me_" & sRow & "_SpecificationWt" & Chr(34) & "," & Chr(34) & "txtPKG_Me_" & sRow & "_FindingWt" & Chr(34) & ")'", strStyle)
            Response.Write("</td>")
            ' ----=--------------------------------------------------------

            ' ---- CBM ----------------------------------------------------
            dVal1 = dVal2 = 0 : strStyle = ""
            If Not IsDBNull(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationCBM")) Then dVal1 = Convert.ToDouble(Format(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationCBM"), "0.###"))
            dVal2 = Convert.ToDouble(Format(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_FindingCBM"), "0.###"))
            If dVal1 <> 0 And (dVal2 = 0 Or dVal2 <> dVal1) And Not IsDBNull(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationCBM")) Then strStyle = "border-color:red;"

            Response.Write("<td nowrap width='8%' align='center' valign='middle' class='BorderRight BorderTop questext2'>")
            DisplayHTMLText("PKG_Me_" & sRow & "_FindingCBM", 12, "100%", 3, False, _
                "onblur='compareNumValues(" & Chr(34) & "txtPKG_Me_" & sRow & "_SpecificationCBM" & Chr(34) & "," & Chr(34) & "txtPKG_Me_" & sRow & "_FindingCBM" & Chr(34) & ")'", strStyle)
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
                If dVal1 <> 0 And (dVal2 = 0 Or dVal2 <> dVal1) And Not IsDBNull(dtQRItemHdr.Rows(0).Item("PKG_Me_" & sRow & "_SpecificationQty")) Then strStyle = "border-color:red;"
                DisplayHTMLText("PKG_Me_" & sRow & "_FindingQty", 8, "99%", 0, False, _
                         "onblur='compareNumValues(" & Chr(34) & "txtPKG_Me_" & sRow & "_SpecificationQty" & Chr(34) & "," & Chr(34) & "txtPKG_Me_" & sRow & "_FindingQty" & Chr(34) & ")'", strStyle)
            End If
            Response.Write("</td>")
            ' -------------------------------------------------------------
            ' ============================================================================================================

            ' -- Digitals -------------------------------------------------
            Response.Write("<td nowrap width='2%' align='right' valign='middle' class='BorderRightSilver BorderTop questext2'>")
            If dtQRItemHdr.Rows(0)("PKG_Me_" & sRow & "_Digitals") <> "" Then
                Response.Write("<a title='Show Images' class='AncHomePage' href=javascript:OpenImageBox('PACKINGMEASUREMENT','" + sRow & "_" & strQRPOItemHdrID + "')>" & Split(dtQRItemHdr.Rows(0)("PKG_Me_" & sRow & "_Digitals"), ",").Length & "</a>&nbsp;")
            End If
            Response.Write("<input type=button class='InputButtonBorder XXSmall' name='btnInspectionReportEntry_PKG_ME_" & sRow & "_Digitals' id='btnInspectionReportEntry_" & sRow & "_Digitals' " & _
                                " value='Upload' onclick=javascript:Upload_DigitalImages('PACKINGMEASUREMENT','" & sRow & "_" & strQRPOItemHdrID & "','" & Server.UrlEncode(sCaption) & "') />")
            Response.Write("</td>")
            ' -------------------------------------------------------------

            Response.Write("<td nowrap width='2%' align='center' valign='middle' class='BorderRightSilver BorderTop questext2'>")
            DisplayHTMLCombo("PKG_Me_" & sRow & "_InspectionResultID", "100px")
            Response.Write("</td>")
            Response.Write("</tr>")
        End Sub

        Private Function BuildJScript_QRItemDetails_PackagingMeasurement() As System.Text.StringBuilder
            If Not blnPackagingMeasurement Then Return New Text.StringBuilder("")
            Dim scScript As New System.Text.StringBuilder

            ' ------- Fill Header Combo ---------------------------------------
            scScript.Append(" FillComboFromArray('cboPKG_Me_InspectionLevelID', InspectionLevelArray, 'hdPKG_Me_InspectionLevelID'); " & vbNewLine)
            scScript.Append(" FillComboFromArray('cboPKG_Me_InspectionResultID', InspectionResultArray, 'hdPKG_Me_InspectionResultID'); " & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- Fill Pallet Combo ---------------------------------------
            scScript.Append(" FillComboFromArray('cboPKG_Me_Pallet_SampleSizeID', SampleSizeIDArray, 'hdPKG_Me_Pallet_SampleSizeID', '', '" & IIf(blnSampleSizeCode, "txtPKG_Me_Pallet_SampleSizeIDValue", "") & "'); " & vbNewLine)
            scScript.Append(" FillComboFromArray('cboPKG_Me_Pallet_InspectionResultID', InspectionResultArray, 'hdPKG_Me_Pallet_InspectionResultID'); " & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- Fill Master Combo ---------------------------------------
            scScript.Append(" FillComboFromArray('cboPKG_Me_Master_SampleSizeID', SampleSizeIDArray, 'hdPKG_Me_Master_SampleSizeID', '', '" & IIf(blnSampleSizeCode, "txtPKG_Me_Master_SampleSizeIDValue", "") & "'); " & vbNewLine)
            scScript.Append(" FillComboFromArray('cboPKG_Me_Master_InspectionResultID', InspectionResultArray, 'hdPKG_Me_Master_InspectionResultID'); " & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- Fill Inner Combo ---------------------------------------
            scScript.Append(" FillComboFromArray('cboPKG_Me_Inner_SampleSizeID', SampleSizeIDArray, 'hdPKG_Me_Inner_SampleSizeID', '', '" & IIf(blnSampleSizeCode, "txtPKG_Me_Inner_SampleSizeIDValue", "") & "'); " & vbNewLine)
            scScript.Append(" FillComboFromArray('cboPKG_Me_Inner_InspectionResultID', InspectionResultArray, 'hdPKG_Me_Inner_InspectionResultID'); " & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- Fill Unit Combo -----------------------------------------
            scScript.Append(" FillComboFromArray('cboPKG_Me_Unit_SampleSizeID', SampleSizeIDArray, 'hdPKG_Me_Unit_SampleSizeID', '', '" & IIf(blnSampleSizeCode, "txtPKG_Me_Unit_SampleSizeIDValue", "") & "'); " & vbNewLine)
            scScript.Append(" FillComboFromArray('cboPKG_Me_Unit_InspectionResultID', InspectionResultArray, 'hdPKG_Me_Unit_InspectionResultID'); " & vbNewLine)
            ' -----------------------------------------------------------------

            scScript.Append(" function GetQRSampleSizeForPacking(InspHdrID, Section){ " & vbNewLine)
            scScript.Append("   SetComboBoxByID('cbo' + Section + '_InspectionLevelID','hd' + Section + '_InspectionLevelID'); " & vbNewLine)

            scScript.Append("   var arr1 = []; " & vbNewLine)
            scScript.Append("   var iPallet = false, iMaster = false, iInner = false, iUnit = false; " & vbNewLine)

            scScript.Append("   var sVal = InspectionReportItemDetail.GetQRSampleSize(GetValueByID(InspHdrID,'vcbo')).value;" & vbNewLine)

            scScript.Append("   if(IsBlank(sVal)) return;" & vbNewLine)
            scScript.Append("   var arr = sVal.split('|');" & vbNewLine)
            scScript.Append("   for(var i = 0; i < arr.length && (!iPallet || !iMaster || !iInner || !iUnit); i++){" & vbNewLine)
            scScript.Append("       arr1 = arr[i].split('~');" & vbNewLine)

            scScript.Append("       if(!iPallet) " & vbNewLine)
            scScript.Append("           if((getNumeric(GetValueByID('hdPalletQty')) <= getNumeric(arr1[0]) && arr1[2] == '<=') || (getNumeric(GetValueByID('hdPalletQty')) > getNumeric(arr1[0]) && arr1[2] == '>')){" & vbNewLine)
            scScript.Append("               SetValueByID('cbo' + Section + '_Pallet_SampleSizeID','vcbo', arr1[1]);" & vbNewLine)
            scScript.Append("               SetComboBoxByID('cbo' + Section + '_Pallet_SampleSizeID','hd' + Section + '_Pallet_SampleSizeID'); " & vbNewLine)
            scScript.Append("               iPallet = true; " & vbNewLine)
            scScript.Append("           } " & vbNewLine)

            scScript.Append("       if(!iMaster) " & vbNewLine)
            scScript.Append("           if((getNumeric(GetValueByID('hdMasterQty')) <= getNumeric(arr1[0]) && arr1[2] == '<=') || (getNumeric(GetValueByID('hdMasterQty')) > getNumeric(arr1[0]) && arr1[2] == '>')){" & vbNewLine)
            scScript.Append("               SetValueByID('cbo' + Section + '_Master_SampleSizeID','vcbo', arr1[1]);" & vbNewLine)
            scScript.Append("               SetComboBoxByID('cbo' + Section + '_Master_SampleSizeID','hd' + Section + '_Master_SampleSizeID'); " & vbNewLine)

            scScript.Append("               if(Section == 'PKG_App') {" & vbNewLine)
            scScript.Append("                   SetValueByID('cbo' + Section + '_ShippingMark_SampleSizeID','vcbo', arr1[1]);" & vbNewLine)
            scScript.Append("                   SetComboBoxByID('cbo' + Section + '_ShippingMark_SampleSizeID','hd' + Section + '_ShippingMark_SampleSizeID'); " & vbNewLine)
            scScript.Append("               } " & vbNewLine)
            scScript.Append("               iMaster = true; " & vbNewLine)
            scScript.Append("           } " & vbNewLine)

            scScript.Append("       if(!iInner) " & vbNewLine)
            scScript.Append("           if(getNumeric(GetValueByID('hInnerQty')) > 0){ " & vbNewLine)
            scScript.Append("               if(((" & dblGTAvailQty & "/getNumeric(GetValueByID('hInnerQty'))) <= getNumeric(arr1[0]) && arr1[2] == '<=') || ( (" & dblGTAvailQty & " / getNumeric(GetValueByID('hInnerQty'))) > getNumeric(arr1[0]) && arr1[2] == '>')){" & vbNewLine)
            scScript.Append("                   SetValueByID('cbo' + Section + '_Inner_SampleSizeID','vcbo', arr1[1]);" & vbNewLine)
            scScript.Append("                   SetComboBoxByID('cbo' + Section + '_Inner_SampleSizeID','hd' + Section + '_Inner_SampleSizeID'); " & vbNewLine)
            scScript.Append("                   iInner = true; " & vbNewLine)
            scScript.Append("               } " & vbNewLine)
            scScript.Append("           } " & vbNewLine)

            scScript.Append("       if(!iUnit) " & vbNewLine)
            scScript.Append("           if((" & dblGTAvailQty & " <= getNumeric(arr1[0]) && arr1[2] == '<=') || (" & dblGTAvailQty & " > getNumeric(arr1[0]) && arr1[2] == '>')){" & vbNewLine)
            scScript.Append("               SetValueByID('cbo' + Section + '_Unit_SampleSizeID','vcbo', arr1[1]);" & vbNewLine)
            scScript.Append("               SetComboBoxByID('cbo' + Section + '_Unit_SampleSizeID','hd' + Section + '_Unit_SampleSizeID'); " & vbNewLine)
            scScript.Append("               iUnit = true; " & vbNewLine)
            scScript.Append("           } " & vbNewLine)
            scScript.Append("   } " & vbNewLine)
            scScript.Append(" } " & vbNewLine)

            Return scScript
        End Function

        Private Sub GetQRItemDetails_PackagingMeasurement()
            If Not blnPackagingMeasurement Then Return
            ' ------- GET Header Details --------------------------------------
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_Me_InspectionLevelID", Trim(Request("hdPKG_Me_InspectionLevelID")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_Me_InspectionResultID", Trim(Request("hdPKG_Me_InspectionResultID")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_Me_Remark", Trim(Request("txtPKG_Me_Remark")), False)
            ' -----------------------------------------------------------------

            ' ------- GET Pallet Details --------------------------------------
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_Me_Pallet_SampleSizeID", Trim(Request("hdPKG_Me_Pallet_SampleSizeID")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_Me_Pallet_SampleSizeIDValue", Val(Request("txtPKG_Me_Pallet_SampleSizeIDValue")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_Me_Pallet_InspectionResultID", Trim(Request("hdPKG_Me_Pallet_InspectionResultID")), False)

            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_Me_Pallet_FindingL", Val(Request("txtPKG_Me_Pallet_FindingL")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_Me_Pallet_FindingB", Val(Request("txtPKG_Me_Pallet_FindingB")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_Me_Pallet_FindingH", Val(Request("txtPKG_Me_Pallet_FindingH")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_Me_Pallet_FindingWt", Val(Request("txtPKG_Me_Pallet_FindingWt")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_Me_Pallet_FindingCBM", Val(Request("txtPKG_Me_Pallet_FindingCBM")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_Me_Pallet_FindingQty", Val(Request("txtPKG_Me_Pallet_FindingQty")), False)
            ' -----------------------------------------------------------------

            ' ------- GET Master Details --------------------------------------
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_Me_Master_SampleSizeID", Trim(Request("hdPKG_Me_Master_SampleSizeID")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_Me_Master_SampleSizeIDValue", Val(Request("txtPKG_Me_Master_SampleSizeIDValue")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_Me_Master_InspectionResultID", Trim(Request("hdPKG_Me_Master_InspectionResultID")), False)

            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_Me_Master_FindingL", Val(Request("txtPKG_Me_Master_FindingL")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_Me_Master_FindingB", Val(Request("txtPKG_Me_Master_FindingB")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_Me_Master_FindingH", Val(Request("txtPKG_Me_Master_FindingH")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_Me_Master_FindingWt", Val(Request("txtPKG_Me_Master_FindingWt")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_Me_Master_FindingCBM", Val(Request("txtPKG_Me_Master_FindingCBM")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_Me_Master_FindingQty", Val(Request("txtPKG_Me_Master_FindingQty")), False)
            ' -----------------------------------------------------------------

            ' ------- GET Inner Details --------------------------------------
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_Me_Inner_SampleSizeID", Trim(Request("hdPKG_Me_Inner_SampleSizeID")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_Me_Inner_SampleSizeIDValue", Val(Request("txtPKG_Me_Inner_SampleSizeIDValue")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_Me_Inner_InspectionResultID", Trim(Request("hdPKG_Me_Inner_InspectionResultID")), False)

            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_Me_Inner_FindingL", Val(Request("txtPKG_Me_Inner_FindingL")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_Me_Inner_FindingB", Val(Request("txtPKG_Me_Inner_FindingB")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_Me_Inner_FindingH", Val(Request("txtPKG_Me_Inner_FindingH")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_Me_Inner_FindingWt", Val(Request("txtPKG_Me_Inner_FindingWt")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_Me_Inner_FindingCBM", Val(Request("txtPKG_Me_Inner_FindingCBM")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_Me_Inner_FindingQty", Val(Request("txtPKG_Me_Inner_FindingQty")), False)
            ' -----------------------------------------------------------------

            ' ------- GET Unit Details ----------------------------------------
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_Me_Unit_SampleSizeID", Trim(Request("hdPKG_Me_Unit_SampleSizeID")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_Me_Unit_SampleSizeIDValue", Val(Request("txtPKG_Me_Unit_SampleSizeIDValue")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_Me_Unit_InspectionResultID", Trim(Request("hdPKG_Me_Unit_InspectionResultID")), False)

            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_Me_Unit_FindingL", Val(Request("txtPKG_Me_Unit_FindingL")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_Me_Unit_FindingB", Val(Request("txtPKG_Me_Unit_FindingB")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_Me_Unit_FindingH", Val(Request("txtPKG_Me_Unit_FindingH")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_Me_Unit_FindingWt", Val(Request("txtPKG_Me_Unit_FindingWt")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "PKG_Me_Unit_FindingCBM", Val(Request("txtPKG_Me_Unit_FindingCBM")), False)
            ' -----------------------------------------------------------------
        End Sub

        Private Function SaveQRItemDetails_PackagingMeasurement(ByRef strQryUpdate As String) As Boolean
            If Not blnPackagingMeasurement Then Return True
            ' ------- Query to Save Header Details ----------------------------
            strQryUpdate &= " PKG_Me_InspectionLevelID = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("PKG_Me_InspectionLevelID")) = "", "NULL", "'" & Trim(dtQRItemHdr.Rows(0).Item("PKG_Me_InspectionLevelID")) & "'") & ", " & _
                " PKG_Me_InspectionResultID = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("PKG_Me_InspectionResultID")) = "", "NULL", "'" & Trim(dtQRItemHdr.Rows(0).Item("PKG_Me_InspectionResultID")) & "'") & ", " & _
                " PKG_Me_Remark = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("PKG_Me_Remark")) = "", "NULL", "N'" & Replace(Trim(dtQRItemHdr.Rows(0).Item("PKG_Me_Remark")), "'", "''") & "'") & ", "
            ' -----------------------------------------------------------------

            ' ------- Query to Save Pallet Details ----------------------------
            strQryUpdate &= " PKG_Me_Pallet_SampleSizeID = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("PKG_Me_Pallet_SampleSizeID")) = "", "NULL", "'" & Trim(dtQRItemHdr.Rows(0).Item("PKG_Me_Pallet_SampleSizeID")) & "'") & ", " & _
                " PKG_Me_Pallet_SampleSizeValue = " & IIf(Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Pallet_SampleSizeIDValue")) <= 0, "NULL", Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Pallet_SampleSizeIDValue"))) & ", " & _
                " PKG_Me_Pallet_InspectionResultID = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("PKG_Me_Pallet_InspectionResultID")) = "", "NULL", "'" & Trim(dtQRItemHdr.Rows(0).Item("PKG_Me_Pallet_InspectionResultID")) & "'") & ", " & _
                " PKG_Me_Pallet_FindingL = " & IIf(Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Pallet_FindingL")) <= 0, "NULL", Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Pallet_FindingL"))) & ", " & _
                " PKG_Me_Pallet_FindingB = " & IIf(Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Pallet_FindingB")) <= 0, "NULL", Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Pallet_FindingB"))) & ", " & _
                " PKG_Me_Pallet_FindingH = " & IIf(Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Pallet_FindingH")) <= 0, "NULL", Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Pallet_FindingH"))) & ", " & _
                " PKG_Me_Pallet_FindingWt = " & IIf(Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Pallet_FindingWt")) <= 0, "NULL", Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Pallet_FindingWt"))) & ", " & _
                " PKG_Me_Pallet_FindingCBM = " & IIf(Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Pallet_FindingCBM")) <= 0, "NULL", Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Pallet_FindingCBM"))) & ", " & _
                " PKG_Me_Pallet_FindingQty = " & IIf(Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Pallet_FindingQty")) <= 0, "NULL", Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Pallet_FindingQty"))) & ", "
            ' -----------------------------------------------------------------

            ' ------- Query to Save Master Details ----------------------------
            strQryUpdate &= " PKG_Me_Master_SampleSizeID = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("PKG_Me_Master_SampleSizeID")) = "", "NULL", "'" & Trim(dtQRItemHdr.Rows(0).Item("PKG_Me_Master_SampleSizeID")) & "'") & ", " & _
                " PKG_Me_Master_SampleSizeValue = " & IIf(Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Master_SampleSizeIDValue")) <= 0, "NULL", Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Master_SampleSizeIDValue"))) & ", " & _
                " PKG_Me_Master_InspectionResultID = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("PKG_Me_Master_InspectionResultID")) = "", "NULL", "'" & Trim(dtQRItemHdr.Rows(0).Item("PKG_Me_Master_InspectionResultID")) & "'") & ", " & _
                " PKG_Me_Master_FindingL = " & IIf(Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Master_FindingL")) <= 0, "NULL", Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Master_FindingL"))) & ", " & _
                " PKG_Me_Master_FindingB = " & IIf(Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Master_FindingB")) <= 0, "NULL", Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Master_FindingB"))) & ", " & _
                " PKG_Me_Master_FindingH = " & IIf(Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Master_FindingH")) <= 0, "NULL", Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Master_FindingH"))) & ", " & _
                " PKG_Me_Master_FindingWt = " & IIf(Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Master_FindingWt")) <= 0, "NULL", Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Master_FindingWt"))) & ", " & _
                " PKG_Me_Master_FindingCBM = " & IIf(Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Master_FindingCBM")) <= 0, "NULL", Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Master_FindingCBM"))) & ", " & _
                " PKG_Me_Master_FindingQty = " & IIf(Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Master_FindingQty")) <= 0, "NULL", Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Master_FindingQty"))) & ", "
            ' -----------------------------------------------------------------

            ' ------- Query to Save Inner Details ----------------------------
            strQryUpdate &= " PKG_Me_Inner_SampleSizeID = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("PKG_Me_Inner_SampleSizeID")) = "", "NULL", "'" & Trim(dtQRItemHdr.Rows(0).Item("PKG_Me_Inner_SampleSizeID")) & "'") & ", " & _
                " PKG_Me_Inner_SampleSizeValue = " & IIf(Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Inner_SampleSizeIDValue")) <= 0, "NULL", Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Inner_SampleSizeIDValue"))) & ", " & _
                " PKG_Me_Inner_InspectionResultID = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("PKG_Me_Inner_InspectionResultID")) = "", "NULL", "'" & Trim(dtQRItemHdr.Rows(0).Item("PKG_Me_Inner_InspectionResultID")) & "'") & ", " & _
                " PKG_Me_Inner_FindingL = " & IIf(Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Inner_FindingL")) <= 0, "NULL", Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Inner_FindingL"))) & ", " & _
                " PKG_Me_Inner_FindingB = " & IIf(Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Inner_FindingB")) <= 0, "NULL", Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Inner_FindingB"))) & ", " & _
                " PKG_Me_Inner_FindingH = " & IIf(Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Inner_FindingH")) <= 0, "NULL", Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Inner_FindingH"))) & ", " & _
                " PKG_Me_Inner_FindingWt = " & IIf(Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Inner_FindingWt")) <= 0, "NULL", Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Inner_FindingWt"))) & ", " & _
                " PKG_Me_Inner_FindingCBM = " & IIf(Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Inner_FindingCBM")) <= 0, "NULL", Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Inner_FindingCBM"))) & ", " & _
                " PKG_Me_Inner_FindingQty = " & IIf(Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Inner_FindingQty")) <= 0, "NULL", Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Inner_FindingQty"))) & ", "
            ' -----------------------------------------------------------------

            ' ------- Query to Save Unit Details ------------------------------
            strQryUpdate &= " PKG_Me_Unit_SampleSizeID = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("PKG_Me_Unit_SampleSizeID")) = "", "NULL", "'" & Trim(dtQRItemHdr.Rows(0).Item("PKG_Me_Unit_SampleSizeID")) & "'") & ", " & _
                " PKG_Me_Unit_SampleSizeValue = " & IIf(Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Unit_SampleSizeIDValue")) <= 0, "NULL", Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Unit_SampleSizeIDValue"))) & ", " & _
                " PKG_Me_Unit_InspectionResultID = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("PKG_Me_Unit_InspectionResultID")) = "", "NULL", "'" & Trim(dtQRItemHdr.Rows(0).Item("PKG_Me_Unit_InspectionResultID")) & "'") & ", " & _
                " PKG_Me_Unit_FindingL = " & IIf(Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Unit_FindingL")) <= 0, "NULL", Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Unit_FindingL"))) & ", " & _
                " PKG_Me_Unit_FindingB = " & IIf(Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Unit_FindingB")) <= 0, "NULL", Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Unit_FindingB"))) & ", " & _
                " PKG_Me_Unit_FindingH = " & IIf(Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Unit_FindingH")) <= 0, "NULL", Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Unit_FindingH"))) & ", " & _
                " PKG_Me_Unit_FindingWt = " & IIf(Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Unit_FindingWt")) <= 0, "NULL", Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Unit_FindingWt"))) & ", " & _
                " PKG_Me_Unit_FindingCBM = " & IIf(Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Unit_FindingCBM")) <= 0, "NULL", Val(dtQRItemHdr.Rows(0).Item("PKG_Me_Unit_FindingCBM"))) & ", "
            ' -----------------------------------------------------------------

            Return True

        End Function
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
            Response.Write("<td nowrap colspan='3' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='anctblQRItemDetails_Barcodes' name='anctblQRItemDetails_Barcodes' " _
                        & " href='javascript:ShowTree(" & Chr(34) & "QRItemDetails_Barcodes" & Chr(34) & ")' " _
                        & " class='questions Bold SmallCaps'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~152"))
            Response.Write("</a></td>")
            ' -------------------------------------------------------------
            ' ----- Save Button -------------------------------------------
            Response.Write("<td nowrap align='right' valign='middle' class='BorderTopSilver BorderRightSilver'>")
            If intMode > 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none; float:right;' type='button' value='Save' onclick='javascript:ClickServerSideButton(" & Chr(34) & btnSubmit.ClientID & Chr(34) & ")'/>")
            Response.Write("</td>")
            ' -------------------------------------------------------------
            ' ---- Inspection Level --------------------------------------
            Response.Write("<td nowrap width='1%' id='exQRItemDetails_Barcodes' name='exQRItemDetails_Barcodes' align='right' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "ILN" & Chr(34) & "," & Chr(34) & "301066000" & Chr(34) & ")' class='questions Bold'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~230") & "</a>&nbsp;</td>")

            Response.Write("<td width='1%' nowrap id='exQRItemDetails_Barcodes' name='exQRItemDetails_Barcodes' align='left' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            DisplayHTMLCombo("Barcode_InspectionLevelID", "100px", "GetQRSampleSizeForPacking(this.id," & Chr(34) & "Barcode" & Chr(34) & ")")
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Inspection Results -------------------------------------
            Response.Write("<td nowrap width='1%' id='exQRItemDetails_Barcodes' name='exQRItemDetails_Barcodes' align='right' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "GEN025" & Chr(34) & "," & Chr(34) & "530" & Chr(34) & ")' class='questions Bold'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~136") & "</a>&nbsp;</td>")

            Response.Write("<td width='1%' nowrap id='exQRItemDetails_Barcodes' name='exQRItemDetails_Barcodes' align='left' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            DisplayHTMLCombo("Barcode_InspectionResultID", "100px", "jsSetOverAllResult(" & Chr(34) & "Barcode_InspectionResultID" & Chr(34) & ")")
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Top ---------------------------------------------------
            Response.Write("<td nowrap width='1%' nowUploadrap align='right' valign='middle' class='BorderRightSilver BorderTopSilver BorderLeftWhite'>")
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
            Response.Write("<td nowrap width='6%' align='center' valign='middle' class='silver BorderLeftSilver BorderRightWhite BorderTopSilver questext2 Bold'>&nbsp;" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~51~86") & "&nbsp;</td>")
            Response.Write("<td nowrap width='2%' align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver questext2 Bold'>")
            Response.Write("&nbsp;<a class='AncHomePage' href=javascript:jsCallMasterForm(" & Chr(34) & "320" & Chr(34) & "," & Chr(34) & "" & Chr(34) & ")>")
            Response.Write(Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~231"), " ", "<br />") & "</a>&nbsp;</td>")

            Response.Write("<td nowrap width='30%' align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver questext2 Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~54") & "&nbsp;</td>")
            Response.Write("<td nowrap width='30%' align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver questext2 Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~239") & "&nbsp;</td>")
            Response.Write("<td nowrap width='30%' align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver questext2 Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~240") & "&nbsp;</td>")

            Response.Write("<td nowrap width='2%' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver questext2 Bold'>")
            Response.Write("&nbsp;<a class='AncHomePage' href=javascript:jsCallMasterForm(" & Chr(34) & "GEN025" & Chr(34) & "," & Chr(34) & "530" & Chr(34) & ")>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~136") & "</a>&nbsp;</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------

            ' ----------- Table Data ------------------------------------------
            DisplayQRItemDetails_BarcodesRow("Pallet", DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~234"))
            DisplayQRItemDetails_BarcodesRow("Master", DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~235"))
            DisplayQRItemDetails_BarcodesRow("Inner", DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~236"))
            DisplayQRItemDetails_BarcodesRow("Unit", CommonFxn.CodeGenerationLogic.GetFieldCaption("76~51~87"))

            ' -----------------------------------------------------------------
            Response.Write("</table></td></tr>")
            ' =======================================================================================

            ' ---- Remarks ------------------------------------------------
            Response.Write("<tr id = 'exQRItemDetails_Barcodes' name = 'exQRItemDetails_Barcodes' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td colspan='10' align='left' class='BorderLeftSilver BorderRightSilver BorderTop questext2 Bold'>")
            Response.Write("&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~52") & "&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr id = 'exQRItemDetails_Barcodes' name = 'exQRItemDetails_Barcodes' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderLeftSilver'>&nbsp;</td>")
            Response.Write("<td colspan='9' align='left' class='BorderRightSilver questions'>")
            Response.Write("<textarea id='txtBarcode_Remark' name='txtBarcode_Remark' class='InputBorder questext2' style='width:100%' rows='4' cols='150' " & IIf(intMode > 0, "", " readOnly ") & ">" & Trim(dtQRItemHdr.Rows(0).Item("Barcode_Remark")) & "</textarea>")
            Response.Write("</td>")
            Response.Write("</tr>")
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
            If blnSampleSizeCode Then strValue1 = "jsChangeSampleSizeByID(" & Chr(34) & "Barcode_" & sRow & "_SampleSizeID" & Chr(34) & ", -1)"
            Response.Write("<td nowrap width='2%' align='center' valign='middle' class='BorderRight BorderTop questext2'>")
            DisplayHTMLCombo("Barcode_" & sRow & "_SampleSizeID", "100px", strValue1, "Barcode_" & sRow & "_SampleSizeIDValue")
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Specificstion as per PO -------------------------------
            Response.Write("<td nowrap width='30%' align='center' valign='middle' class='BorderRight BorderTop questext2'>")
            DisplayHTMLText("Barcode_" & sRow & "_Specification", 50, , , True, "", "text-align:center")
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Visual Barcode ----------------------------------------
            strValue1 = "" : strValue2 = "" : strStyle = ""
            strValue1 = dtQRItemHdr.Rows(0).Item("Barcode_" & sRow & "_Specification")
            strValue2 = dtQRItemHdr.Rows(0).Item("Barcode_" & sRow & "_Visual")
            If Trim(strValue1) <> "" And (Trim(strValue2) = "" Or Trim(strValue2) <> Trim(strValue1)) Then strStyle = "border-color:red;"
            Response.Write("<td nowrap width='30%' align='center' valign='middle' class='BorderRight BorderTop questext2'>")
            DisplayHTMLText("Barcode_" & sRow & "_Visual", 50, , , , _
                "onblur='compareValues(" & Chr(34) & "txtBarcode_" & sRow & "_Specification" & Chr(34) & "," & Chr(34) & "txtBarcode_" & sRow & "_Visual" & Chr(34) & ")'", _
                strStyle & "text-align:center")
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Scanned Barcode ---------------------------------------
            strValue1 = "" : strValue2 = "" : strStyle = ""
            strValue1 = dtQRItemHdr.Rows(0).Item("Barcode_" & sRow & "_Specification")
            strValue2 = dtQRItemHdr.Rows(0).Item("Barcode_" & sRow & "_Scan")
            If Trim(strValue1) <> "" And (Trim(strValue2) = "" Or Trim(strValue2) <> Trim(strValue1)) Then strStyle = "border-color:red;"
            Response.Write("<td nowrap width='30%' align='center' valign='middle' class='BorderRight BorderTop questext2'>")
            DisplayHTMLText("Barcode_" & sRow & "_Scan", 50, , , , _
                "onblur='compareValues(" & Chr(34) & "txtBarcode_" & sRow & "_Specification" & Chr(34) & "," & Chr(34) & "txtBarcode_" & sRow & "_Scan" & Chr(34) & ")'", _
                strStyle & "text-align:center")
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Inspection Result -------------------------------------
            Response.Write("<td nowrap width='2%' align='center' valign='middle' class='BorderRightSilver BorderTop questext2'>")
            DisplayHTMLCombo("Barcode_" & sRow & "_InspectionResultID", "100px")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' -------------------------------------------------------------

        End Sub

        Private Function BuildJScript_QRItemDetails_Barcodes() As System.Text.StringBuilder
            If Not blnBarcodes Then Return New Text.StringBuilder("")
            Dim scScript As New System.Text.StringBuilder

            ' ------- Fill Header Combo ---------------------------------------
            scScript.Append("   FillComboFromArray('cboBarcode_InspectionLevelID', InspectionLevelArray, 'hdBarcode_InspectionLevelID'); " & vbNewLine)
            scScript.Append("   FillComboFromArray('cboBarcode_InspectionResultID', InspectionResultArray, 'hdBarcode_InspectionResultID'); " & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- Fill Pallet Combo ---------------------------------------
            scScript.Append("   FillComboFromArray('cboBarcode_Pallet_SampleSizeID', SampleSizeIDArray, 'hdBarcode_Pallet_SampleSizeID', '', '" & IIf(blnSampleSizeCode, "txtBarcode_Pallet_SampleSizeIDValue", "") & "'); " & vbNewLine)
            scScript.Append("   FillComboFromArray('cboBarcode_Pallet_InspectionResultID', InspectionResultArray, 'hdBarcode_Pallet_InspectionResultID'); " & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- Fill Master Combo ---------------------------------------
            scScript.Append("   FillComboFromArray('cboBarcode_Master_SampleSizeID', SampleSizeIDArray, 'hdBarcode_Master_SampleSizeID', '', '" & IIf(blnSampleSizeCode, "txtBarcode_Master_SampleSizeIDValue", "") & "'); " & vbNewLine)
            scScript.Append("   FillComboFromArray('cboBarcode_Master_InspectionResultID', InspectionResultArray, 'hdBarcode_Master_InspectionResultID'); " & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- Fill Inner Combo ---------------------------------------
            scScript.Append("   FillComboFromArray('cboBarcode_Inner_SampleSizeID', SampleSizeIDArray, 'hdBarcode_Inner_SampleSizeID', '', '" & IIf(blnSampleSizeCode, "txtBarcode_Inner_SampleSizeIDValue", "") & "'); " & vbNewLine)
            scScript.Append("   FillComboFromArray('cboBarcode_Inner_InspectionResultID', InspectionResultArray, 'hdBarcode_Inner_InspectionResultID'); " & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------- Fill Unit Combo -----------------------------------------
            scScript.Append("   FillComboFromArray('cboBarcode_Unit_SampleSizeID', SampleSizeIDArray, 'hdBarcode_Unit_SampleSizeID', '', '" & IIf(blnSampleSizeCode, "txtBarcode_Unit_SampleSizeIDValue", "") & "'); " & vbNewLine)
            scScript.Append("   FillComboFromArray('cboBarcode_Unit_InspectionResultID', InspectionResultArray, 'hdBarcode_Unit_InspectionResultID'); " & vbNewLine)
            ' -----------------------------------------------------------------

            Return scScript
        End Function

        Private Sub GetQRItemDetails_Barcodes()
            If Not blnBarcodes Then Return
            ' ------- GET Header Details --------------------------------------
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "Barcode_InspectionLevelID", Trim(Request("hdBarcode_InspectionLevelID")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "Barcode_InspectionResultID", Trim(Request("hdBarcode_InspectionResultID")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "Barcode_Remark", Trim(Request("txtBarcode_Remark")), False)
            ' -----------------------------------------------------------------

            ' ------- GET Pallet Details --------------------------------------
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "Barcode_Pallet_SampleSizeID", Trim(Request("hdBarcode_Pallet_SampleSizeID")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "Barcode_Pallet_SampleSizeIDValue", Val(Request("txtBarcode_Pallet_SampleSizeIDValue")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "Barcode_Pallet_InspectionResultID", Trim(Request("hdBarcode_Pallet_InspectionResultID")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "Barcode_Pallet_Visual", Trim(Request("txtBarcode_Pallet_Visual")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "Barcode_Pallet_Scan", Trim(Request("txtBarcode_Pallet_Scan")), False)
            ' -----------------------------------------------------------------

            ' ------- GET Master Details --------------------------------------
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "Barcode_Master_SampleSizeID", Trim(Request("hdBarcode_Master_SampleSizeID")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "Barcode_Master_SampleSizeIDValue", Val(Request("txtBarcode_Master_SampleSizeIDValue")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "Barcode_Master_InspectionResultID", Trim(Request("hdBarcode_Master_InspectionResultID")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "Barcode_Master_Visual", Trim(Request("txtBarcode_Master_Visual")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "Barcode_Master_Scan", Trim(Request("txtBarcode_Master_Scan")), False)
            ' -----------------------------------------------------------------

            ' ------- GET Inner Details --------------------------------------
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "Barcode_Inner_SampleSizeID", Trim(Request("hdBarcode_Inner_SampleSizeID")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "Barcode_Inner_SampleSizeIDValue", Val(Request("txtBarcode_Inner_SampleSizeIDValue")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "Barcode_Inner_InspectionResultID", Trim(Request("hdBarcode_Inner_InspectionResultID")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "Barcode_Inner_Visual", Trim(Request("txtBarcode_Inner_Visual")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "Barcode_Inner_Scan", Trim(Request("txtBarcode_Inner_Scan")), False)
            ' -----------------------------------------------------------------

            ' ------- GET Unit Details ----------------------------------------
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "Barcode_Unit_SampleSizeID", Trim(Request("hdBarcode_Unit_SampleSizeID")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "Barcode_Unit_SampleSizeIDValue", Val(Request("txtBarcode_Unit_SampleSizeIDValue")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "Barcode_Unit_InspectionResultID", Trim(Request("hdBarcode_Unit_InspectionResultID")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "Barcode_Unit_Visual", Trim(Request("txtBarcode_Unit_Visual")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "Barcode_Unit_Scan", Trim(Request("txtBarcode_Unit_Scan")), False)
            ' -----------------------------------------------------------------
        End Sub

        Private Function SaveQRItemDetails_Barcodes(ByRef strQryUpdate As String) As Boolean
            If Not blnBarcodes Then Return True
            ' ------- Query to Save Header Details ----------------------------
            strQryUpdate &= " Barcode_InspectionLevelID = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("Barcode_InspectionLevelID")) = "", "NULL", "'" & Trim(dtQRItemHdr.Rows(0).Item("Barcode_InspectionLevelID")) & "'") & ", " & _
                " Barcode_InspectionResultID = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("Barcode_InspectionResultID")) = "", "NULL", "'" & Trim(dtQRItemHdr.Rows(0).Item("Barcode_InspectionResultID")) & "'") & ", " & _
                " Barcode_Remark = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("Barcode_Remark")) = "", "NULL", "N'" & Replace(Trim(dtQRItemHdr.Rows(0).Item("Barcode_Remark")), "'", "''") & "'") & ", "
            ' -----------------------------------------------------------------

            ' ------- Query to Save Pallet Details ----------------------------
            strQryUpdate &= " Barcode_Pallet_SampleSizeID = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("Barcode_Pallet_SampleSizeID")) = "", "NULL", "'" & Trim(dtQRItemHdr.Rows(0).Item("Barcode_Pallet_SampleSizeID")) & "'") & ", " & _
                " Barcode_Pallet_SampleSizeValue = " & IIf(Val(dtQRItemHdr.Rows(0).Item("Barcode_Pallet_SampleSizeIDValue")) <= 0, "NULL", Val(dtQRItemHdr.Rows(0).Item("Barcode_Pallet_SampleSizeIDValue"))) & ", " & _
                " Barcode_Pallet_InspectionResultID = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("Barcode_Pallet_InspectionResultID")) = "", "NULL", "'" & Trim(dtQRItemHdr.Rows(0).Item("Barcode_Pallet_InspectionResultID")) & "'") & ", " & _
                " Barcode_Pallet_Visual = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("Barcode_Pallet_Visual")) = "", "NULL", "'" & Replace(Trim(dtQRItemHdr.Rows(0).Item("Barcode_Pallet_Visual")), "'", "''") & "'") & ", " & _
                " Barcode_Pallet_Scan = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("Barcode_Pallet_Scan")) = "", "NULL", "'" & Replace(Trim(dtQRItemHdr.Rows(0).Item("Barcode_Pallet_Scan")), "'", "''") & "'") & ", "
            ' -----------------------------------------------------------------

            ' ------- Query to Save Master Details ----------------------------
            strQryUpdate &= " Barcode_Master_SampleSizeID = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("Barcode_Master_SampleSizeID")) = "", "NULL", "'" & Trim(dtQRItemHdr.Rows(0).Item("Barcode_Master_SampleSizeID")) & "'") & ", " & _
                " Barcode_Master_SampleSizeValue = " & IIf(Val(dtQRItemHdr.Rows(0).Item("Barcode_Master_SampleSizeIDValue")) <= 0, "NULL", Val(dtQRItemHdr.Rows(0).Item("Barcode_Master_SampleSizeIDValue"))) & ", " & _
                " Barcode_Master_InspectionResultID = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("Barcode_Master_InspectionResultID")) = "", "NULL", "'" & Trim(dtQRItemHdr.Rows(0).Item("Barcode_Master_InspectionResultID")) & "'") & ", " & _
                " Barcode_Master_Visual = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("Barcode_Master_Visual")) = "", "NULL", "'" & Replace(Trim(dtQRItemHdr.Rows(0).Item("Barcode_Master_Visual")), "'", "''") & "'") & ", " & _
                " Barcode_Master_Scan = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("Barcode_Master_Scan")) = "", "NULL", "'" & Replace(Trim(dtQRItemHdr.Rows(0).Item("Barcode_Master_Scan")), "'", "''") & "'") & ", "
            ' -----------------------------------------------------------------

            ' ------- Query to Save Inner Details -----------------------------
            strQryUpdate &= " Barcode_Inner_SampleSizeID = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("Barcode_Inner_SampleSizeID")) = "", "NULL", "'" & Trim(dtQRItemHdr.Rows(0).Item("Barcode_Inner_SampleSizeID")) & "'") & ", " & _
                " Barcode_Inner_SampleSizeValue = " & IIf(Val(dtQRItemHdr.Rows(0).Item("Barcode_Inner_SampleSizeIDValue")) <= 0, "NULL", Val(dtQRItemHdr.Rows(0).Item("Barcode_Inner_SampleSizeIDValue"))) & ", " & _
                " Barcode_Inner_InspectionResultID = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("Barcode_Inner_InspectionResultID")) = "", "NULL", "'" & Trim(dtQRItemHdr.Rows(0).Item("Barcode_Inner_InspectionResultID")) & "'") & ", " & _
                " Barcode_Inner_Visual = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("Barcode_Inner_Visual")) = "", "NULL", "'" & Replace(Trim(dtQRItemHdr.Rows(0).Item("Barcode_Inner_Visual")), "'", "''") & "'") & ", " & _
                " Barcode_Inner_Scan = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("Barcode_Inner_Scan")) = "", "NULL", "'" & Replace(Trim(dtQRItemHdr.Rows(0).Item("Barcode_Inner_Scan")), "'", "''") & "'") & ", "
            ' ------------------------------------------------------------------

            ' ------- Query to Save Unit Details -------------------------------
            strQryUpdate &= " Barcode_Unit_SampleSizeID = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("Barcode_Unit_SampleSizeID")) = "", "NULL", "'" & Trim(dtQRItemHdr.Rows(0).Item("Barcode_Unit_SampleSizeID")) & "'") & ", " & _
                " Barcode_Unit_SampleSizeValue = " & IIf(Val(dtQRItemHdr.Rows(0).Item("Barcode_Unit_SampleSizeIDValue")) <= 0, "NULL", Val(dtQRItemHdr.Rows(0).Item("Barcode_Unit_SampleSizeIDValue"))) & ", " & _
                " Barcode_Unit_InspectionResultID = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("Barcode_Unit_InspectionResultID")) = "", "NULL", "'" & Trim(dtQRItemHdr.Rows(0).Item("Barcode_Unit_InspectionResultID")) & "'") & ", " & _
                " Barcode_Unit_Visual = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("Barcode_Unit_Visual")) = "", "NULL", "'" & Replace(Trim(dtQRItemHdr.Rows(0).Item("Barcode_Unit_Visual")), "'", "''") & "'") & ", " & _
                " Barcode_Unit_Scan = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("Barcode_Unit_Scan")) = "", "NULL", "'" & Replace(Trim(dtQRItemHdr.Rows(0).Item("Barcode_Unit_Scan")), "'", "''") & "'") & ", "
            ' ------------------------------------------------------------------

            Return True
        End Function
#End Region

#Region " On-Site Test "
        Private Sub LoadQRItemDetails_OnSiteTest()
            If Not blnOnSiteTest Then Return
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
            dtOnSiteMeasurement = DataSet.Tables(0)
        End Sub

        Public Sub DisplayQRItemDetails_OnSiteTest()
            If Not blnOnSiteTest OrElse IsNothing(dtOnSiteMeasurement) Then Return
            Dim strValue As String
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
            Response.Write("<td nowrap colspan='4' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='anctblQRItemDetails_On_Site' name='anctblQRItemDetails_On_Site' " _
                        & " href='javascript:ShowTree(" & Chr(34) & "QRItemDetails_On_Site" & Chr(34) & ")' " _
                        & " class='questions Bold SmallCaps'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~155"))
            If Not IsNothing(dtOnSiteMeasurement) Then If dtOnSiteMeasurement.Rows.Count > 0 Then Response.Write(" [" & Format(dtOnSiteMeasurement.Rows.Count, "##,##0") & "]")
            Response.Write("</a>")
            Response.Write("<input type='hidden' id='hdInspectionReportEntryOnSite_AddRowID' name='hdInspectionReportEntryOnSite_AddRowID' />")
            Response.Write("<input type='hidden' id='hdInspectionReportEntryOnSite_AddRowDs' name='hdInspectionReportEntryOnSite_AddRowDs' />")
            Response.Write("<input type='hidden' id='hdInspectionReportEntryOnSite_Save' name='hdInspectionReportEntryOnSite_Save' />")
            Response.Write("<input type='button' name='btnInspectionReportEntryOnSite_AddRow' id='btnInspectionReportEntryOnSite_AddRow' onclick='InspectionReportEntryOnSite_HelpSelected()' style='width:0px;height:0px;visibility:hidden' />")
            Response.Write("</td>")
            ' ----- Save Button -------------------------------------------
            Response.Write("<td nowrap align='right' valign='middle' class='BorderTopSilver BorderRightSilver'>")
            If intMode > 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none; float:right;' type='button' value='Save' onclick='javascript:ClickServerSideButton(" & Chr(34) & btnSubmit.ClientID & Chr(34) & ")'/>")
            Response.Write("</td>")
            ' -------------------------------------------------------------
            ' ---- Applicable ---------------------------------------------
            Response.Write("<td nowrap width='1%' id='exQRItemDetails_On_Site' name='exQRItemDetails_On_Site' align='right' valign='middle' class='BorderTopSilver' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("&nbsp;<input type='checkbox' id='chkOnSiteTest_IsApplicable' name='chkOnSiteTest_IsApplicable' value='1' " & IIf(Val(dtQRItemHdr.Rows(0).Item("OnSiteTest_IsApplicable")) > 0, "checked", "") & " onclick='javascript:OnSiteTestApplicable(false);' style='visibility:hidden;' />")
            ' Response.Write("&nbsp;<a href='javascript:OnSiteTestApplicable(true);' class='questext2 Bold'>Applicable</a>")
            Response.Write("&nbsp;</td>")
            ' -------------------------------------------------------------

            ' ---- Inspection Results -------------------------------------
            Response.Write("<td nowrap width='1%' id='exQRItemDetails_On_Site' name='exQRItemDetails_On_Site' align='right' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("&nbsp;<a id='ancQRItemDetails_On_Site_InspectionResult' name='ancQRItemDetails_On_Site_InspectionResult' href='javascript:jsCallMasterForm(" & Chr(34) & "GEN025" & Chr(34) & "," & Chr(34) & "530" & Chr(34) & ");' class='questions Bold'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~136") & "</a>&nbsp;</td>")

            Response.Write("<td width='1%' nowrap id='exQRItemDetails_On_Site' name='exQRItemDetails_On_Site' align='left' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            DisplayHTMLCombo("OnSiteTest_InspectionResultID", "100px", "jsSetOverAllResult(" & Chr(34) & "OnSiteTest_InspectionResultID" & Chr(34) & ")")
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

            strValue = "ShowHelpObject(this, " & Chr(34) & "Always" & Chr(34) & ", " & Chr(34) & "OnMouseOver" & Chr(34) & ", " _
                    & " " & IIf(intMode > 0, "true", "false") & ", " & Chr(34) & "img_InspectionReportEntryOnSite_AddHelpIcon" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", ##SHOW##)"

            Response.Write("<table  cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr onmouseover='" & Replace(strValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strValue, "##SHOW##", "false") & "'>")
            Response.Write("<td colspan='6' class='BorderLeftSilver BorderRightSilver'>")
            Response.Write("<table id='InspectionReportEntryOnSite_Table' name='InspectionReportEntryOnSite_Table' width='100%' cellspacing='0' cellpadding='2' width='100%' border='0' borderColor='silver'></table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")

            Response.Write("</td>")
            Response.Write("</tr>")
            '==============End On Site Test Table===================================================

            ' ---- Remarks ------------------------------------------------
            Response.Write("<tr id = 'exQRItemDetails_On_Site' name = 'exQRItemDetails_On_Site' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td colspan='10' align='left' class='BorderLeftSilver BorderRightSilver questext2 Bold'>")
            Response.Write("&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~52") & "&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr id = 'exQRItemDetails_On_Site' name = 'exQRItemDetails_On_Site' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderLeftSilver'>&nbsp;</td>")
            Response.Write("<td colspan='9' align='left' class='BorderRightSilver questions'>")
            Response.Write("<textarea id='txtOnSiteTest_Remark' name='txtOnSiteTest_Remark' class='InputBorder questext2' style='width:100%' rows='4' cols='150' " & IIf(intMode > 0, "", " readonly ") & ">" & Trim(dtQRItemHdr.Rows(0).Item("OnSiteTest_Remark")) & "</textarea>")
            Response.Write("</td>")
            Response.Write("</tr>")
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
            ' ------- Fill Header Combo ---------------------------------------
            strSomeScript &= " FillComboFromArray('cboOnSiteTest_InspectionResultID', InspectionResultArray, 'hdOnSiteTest_InspectionResultID'); " & vbNewLine
            ' -----------------------------------------------------------------

            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~53")
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~33")
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~231")
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~136")
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~33")
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~19")
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~270")

            ' ---------- Set Variables --------------------------------------------------------------------
            strSomeScript &= "InspectionReportEntryOnSite_setVars(" & intMode & ", " & CommonFxn.User.ScreenType & ", '" & Trim(sDefaultSampleSize) & "', " & IIf(blnSampleSizeCode, 1, 0) & "," & _
                        " '" & Trim(sDefaultInspLevel) & "', InspectionLevelArray, SampleSizeIDArray, InspectionResultArray);" & vbNewLine
            ' ---------------------------------------------------------------------------------------------

            ' ---------- Display Rows ---------------------------------------------------------------------
            If blnOnSiteTest AndAlso dtOnSiteMeasurement IsNot Nothing AndAlso dtOnSiteMeasurement.Rows.Count > 0 Then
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

        Private Sub GetQRItemDetails_OnSiteTest()
            If Not blnOnSiteTest OrElse IsNothing(dtOnSiteMeasurement) Then Exit Sub
            ' ------- GET Header Details --------------------------------------
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "OnSiteTest_IsApplicable", Val(Request("chkOnSiteTest_IsApplicable")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "OnSiteTest_InspectionResultID", Trim(Request("hdOnSiteTest_InspectionResultID")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "OnSiteTest_Remark", Trim(Request("txtOnSiteTest_Remark")), False)
            ' -----------------------------------------------------------------
            If Val(dtQRItemHdr.Rows(0).Item("OnSiteTest_IsApplicable")) < 1 Then Exit Sub

            Dim drDetails(), ndrDetails As DataRow
            Dim arrDetails(), arrRowDetail() As String
            Dim intCount As Integer

            ' ------- GET On Site Test Details --------------------------------
            arrRowDetail = Split(Request("hdInspectionReportEntryOnSite_Save"), "~")
            If IsNothing(arrRowDetail) Then Exit Sub

            For intCount = 0 To arrRowDetail.Length - 1
                arrDetails = Split(arrRowDetail(intCount), "|")
                If arrDetails.Length < 8 Then ReDim Preserve arrDetails(7)
                If Trim(arrDetails(1)) = "" Then Continue For
                drDetails = dtOnSiteMeasurement.Select("OnSiteTestID = '" & Trim(arrDetails(1)) & "'")

                If drDetails.Length < 1 Then
                    ndrDetails = dtOnSiteMeasurement.NewRow()
                    ndrDetails("pRowID") = ""
                    ndrDetails("OnSiteTestID") = Trim(arrDetails(1))
                    ndrDetails("OnSiteTestDs") = Trim(arrDetails(2))
                    ndrDetails("InspectionLevelID") = Trim(arrDetails(3))
                    ndrDetails("SampleSizeID") = Trim(arrDetails(4))
                    ndrDetails("SampleSizeIDValue") = Val(arrDetails(5))
                    ndrDetails("InspectionResultID") = Trim(arrDetails(6))
                    ndrDetails("recEnable") = Val(arrDetails(7))
                    ndrDetails("recDirty") = 1
                    dtOnSiteMeasurement.Rows.Add(ndrDetails)
                Else
                    If Trim(drDetails(0).Item("InspectionLevelID")) <> Trim(arrDetails(3)) _
                            Or Trim(drDetails(0).Item("SampleSizeID")) <> Trim(arrDetails(4)) _
                            Or Val(drDetails(0).Item("SampleSizeIDValue")) <> Val(arrDetails(5)) _
                            Or Trim(drDetails(0).Item("InspectionResultID")) <> Trim(arrDetails(6)) _
                            Or drDetails(0)("recEnable") <> Val(arrDetails(7)) Then
                        drDetails(0)("InspectionLevelID") = Trim(arrDetails(3))
                        drDetails(0)("SampleSizeID") = Trim(arrDetails(4))
                        drDetails(0)("SampleSizeIDValue") = Val(arrDetails(5))
                        drDetails(0)("InspectionResultID") = Trim(arrDetails(6))
                        drDetails(0)("recEnable") = Val(arrDetails(7))
                        drDetails(0)("recDirty") = 1
                    End If
                End If
            Next
            ' -----------------------------------------------------------------
        End Sub

        Private Function SaveQRItemDetails_OnSiteTest(ByRef strQryUpdate As String) As Boolean
            If Not blnOnSiteTest OrElse IsNothing(dtOnSiteMeasurement) Then Return True
            Dim strNewID As String

            ' ------- Query to Save Header Details ----------------------------
            strQryUpdate &= " OnSiteTest_IsApplicable = " & Val(dtQRItemHdr.Rows(0).Item("OnSiteTest_IsApplicable")) & ", " & _
                " OnSiteTest_InspectionResultID = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("OnSiteTest_InspectionResultID")) = "", "NULL", "'" & Trim(dtQRItemHdr.Rows(0).Item("OnSiteTest_InspectionResultID")) & "'") & ", " & _
                " OnSiteTest_Remark = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("OnSiteTest_Remark")) = "", "NULL", "N'" & Replace(Trim(dtQRItemHdr.Rows(0).Item("OnSiteTest_Remark")), "'", "''") & "'") & ", "
            ' -----------------------------------------------------------------
            If Val(dtQRItemHdr.Rows(0).Item("OnSiteTest_IsApplicable")) < 1 Then Return True

            ' ------- Save On-site Test Description ---------------------------
            For intLoop = 0 To dtOnSiteMeasurement.Rows.Count - 1
                strQry = "" : strNewID = ""
                If Val(dtOnSiteMeasurement.Rows(intLoop).Item("recDirty")) > 0 Then
                    If Trim(dtOnSiteMeasurement.Rows(intLoop).Item("pRowID")) = "" Then
                        If Val(dtOnSiteMeasurement.Rows(intLoop).Item("recEnable")) > 0 Then
                            strNewID = CommonFxn.GenerateNewID("QRPOItemDtl_OnSite_Test")
                            strQry = " INSERT INTO QRPOItemDtl_OnSite_Test (pRowID, LocID, QRHdrID, QRPOItemHdrID, " & _
                                "       OnSiteTestID, InspectionLevelID, SampleSizeID, SampleSizeValue, InspectionResultID, recEnable, recAddDt, recDt, recUser)  " & _
                                " VALUES('" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "',  " & _
                                " '" & strQRHdrID & "', '" & strQRPOItemHdrID & "'" & ",  " & _
                                " " & IIf(Trim(dtOnSiteMeasurement.Rows(intLoop).Item("OnSiteTestID")) = "", "NULL", "'" & Trim(dtOnSiteMeasurement.Rows(intLoop).Item("OnSiteTestID")) & "'") & ",  " & _
                                " " & IIf(Trim(dtOnSiteMeasurement.Rows(intLoop).Item("InspectionLevelID")) = "", "NULL", "'" & Trim(dtOnSiteMeasurement.Rows(intLoop).Item("InspectionLevelID")) & "'") & ",  " & _
                                " " & IIf(Trim(dtOnSiteMeasurement.Rows(intLoop).Item("SampleSizeID")) = "", "NULL", "'" & Trim(dtOnSiteMeasurement.Rows(intLoop).Item("SampleSizeID")) & "'") & ",  " & _
                                 " " & IIf(Val(dtOnSiteMeasurement.Rows(intLoop).Item("SampleSizeIDValue")) <= 0, "NULL", Val(dtOnSiteMeasurement.Rows(intLoop).Item("SampleSizeIDValue"))) & ",  " & _
                                " " & IIf(Trim(dtOnSiteMeasurement.Rows(intLoop).Item("InspectionResultID")) = "", "NULL", "'" & Trim(dtOnSiteMeasurement.Rows(intLoop).Item("InspectionResultID")) & "'") & ",  " & _
                                " 1, getDate(), getdate(),'" & CommonFxn.User.ID & "')"
                        End If
                    Else
                        strNewID = Trim(dtOnSiteMeasurement.Rows(intLoop).Item("pRowID"))
                        If Val(dtOnSiteMeasurement.Rows(intLoop).Item("recEnable")) > 0 Then
                            strQry = " UPDATE QRPOItemDtl_OnSite_Test SET " & _
                                "   InspectionLevelID = " & IIf(Trim(dtOnSiteMeasurement.Rows(intLoop).Item("InspectionLevelID")) = "", "NULL", "'" & Trim(dtOnSiteMeasurement.Rows(intLoop).Item("InspectionLevelID")) & "'") & ",  " & _
                                "   SampleSizeID = " & IIf(Trim(dtOnSiteMeasurement.Rows(intLoop).Item("SampleSizeID")) = "", "NULL", "'" & Trim(dtOnSiteMeasurement.Rows(intLoop).Item("SampleSizeID")) & "'") & ",  " & _
                                "   SampleSizeValue = " & IIf(Val(dtOnSiteMeasurement.Rows(intLoop).Item("SampleSizeIDValue")) <= 0, "NULL", Val(dtOnSiteMeasurement.Rows(intLoop).Item("SampleSizeIDValue"))) & ",  " & _
                                "   InspectionResultID = " & IIf(Trim(dtOnSiteMeasurement.Rows(intLoop).Item("InspectionResultID")) = "", "NULL", "'" & Trim(dtOnSiteMeasurement.Rows(intLoop).Item("InspectionResultID")) & "'") & ",  " & _
                                "   recDt=getdate(), recUser='" & CommonFxn.User.ID & "'  " & _
                                " WHERE pRowID = '" & strNewID & "' "
                        Else
                            strQry = " DELETE QRPOItemDtl_OnSite_Test WHERE pRowID = '" & strNewID & "' "
                        End If
                    End If
                    If Trim(strQry) <> "" Then If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                End If
            Next
            ' -----------------------------------------------------------------
            Return True
        End Function
#End Region

#Region " Workmanship - Visual Inspection - DCL - Defect Checklist "
        Private Sub LoadQRItemDetails_Workmanship()
            If Not blnWorkmanship Then Return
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
            If IsNothing(DataSet) OrElse DataSet.Tables.Count < 1 Then Return
            dtDefects = DataSet.Tables(0)
        End Sub

        Public Sub DisplayQRItemDetails_Workmanship()
            If Not blnWorkmanship OrElse IsNothing(dtDefects) Then Return
            Dim strValue As String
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
            Response.Write("<td nowrap colspan='4' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='anctblQRItemDetails_WorkManShip' name='anctblQRItemDetails_WorkManShip' " _
                        & " href='javascript:ShowTree(" & Chr(34) & "QRItemDetails_WorkManShip" & Chr(34) & ")' " _
                        & " class='questions Bold SmallCaps'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~241"))
            Response.Write("</a>&nbsp;")
            Response.Write("<input type='button' name='btnInspectionReportEntryWorkManShipDefectPoints_AddRow' id='btnInspectionReportEntryWorkManShipDefectPoints_AddRow' onclick='InspectionReportEntryWorkManShipDefectPoints_HelpSelected()' style='width:0px;height:0px;visibility:hidden' />")
            Response.Write("<input type='hidden' id='hdInspectionReportEntryWorkManShipDefectPoints_AddRowID' name='hdInspectionReportEntryWorkManShipDefectPoints_AddRowID' />")
            Response.Write("<input type='hidden' id='hdInspectionReportEntryWorkManShipDefectPoints_AddRowDs' name='hdInspectionReportEntryWorkManShipDefectPoints_AddRowDs' />")
            Response.Write("<input type='hidden' id='hdInspectionReportEntryWorkManShipDefectPoints_Save' name='hdInspectionReportEntryWorkManShipDefectPoints_Save' />")
            Response.Write("</td>")
            ' ----- Save Button -------------------------------------------
            Response.Write("<td nowrap align='right' valign='middle' class='BorderTopSilver BorderRightSilver'>")
            If intMode > 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none; float:right;' type='button' value='Save' onclick='javascript:ClickServerSideButton(" & Chr(34) & btnSubmit.ClientID & Chr(34) & ")'/>")
            Response.Write("</td>")
            ' -------------------------------------------------------------
            ' ---- Inspection Results -------------------------------------
            Response.Write("<td nowrap width='1%' id='exQRItemDetails_WorkManShip' name='exQRItemDetails_WorkManShip' align='right' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "GEN025" & Chr(34) & "," & Chr(34) & "530" & Chr(34) & ")' class='questions Bold'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~136") & "</a>&nbsp;</td>")

            Response.Write("<td width='2%' colspan='2' nowrap id='exQRItemDetails_WorkManShip' name='exQRItemDetails_WorkManShip' align='left' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            DisplayHTMLCombo("WorkmanShip_InspectionResultID", "100px", "jsSetOverAllResult(" & Chr(34) & "WorkmanShip_InspectionResultID" & Chr(34) & ")")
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
            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "ILN" & Chr(34) & "," & Chr(34) & "301066000" & Chr(34) & ")' class='questions Bold'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~33") & "</a>&nbsp;</td>")
            Response.Write("<td nowrap align='left' width='2%' valign='middle' class='BorderTop BorderRight questext2 Bold'>")
            If (intAQLFormula > 1) Then
                DisplayHTMLCombo("WorkmanShip_QRInspectionLevel", "100px")
            Else : Response.Write("&nbsp;" & Trim(dtHdr.Rows(0).Item("InspectionLevelDescr")))
            End If
            Response.Write("</td>")

            ' ---- Sample Size --------------------------------------------
            Response.Write("<td nowrap width='3%' colspan='3' id='exQRItemDetails_WorkManShip' name='exQRItemDetails_WorkManShip' align='right' valign='middle' class='BorderTop' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "320" & Chr(34) & "," & Chr(34) & "" & Chr(34) & ")' class='questions Bold'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~231") & "</a>&nbsp;</td>")

            Response.Write("<td width='2%' colspan='2' nowrap id='exQRItemDetails_WorkManShip' name='exQRItemDetails_WorkManShip' align='left' valign='middle' class='BorderTop BorderRightSilver' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            If (intAQLFormula > 1) Then
                DisplayHTMLCombo("WorkmanShip_SampleSizeID", "100px", "InspectionReportEntryWorkManShipDefectPoints_CalcPermissibleDefectPoints()")
            Else
                Response.Write("&nbsp;:&nbsp;" & IIf(intAQLFormula < 1, Trim(dtHdr.Rows(0).Item("WorkmanShip_SampleSizeDescr")), Trim(dtQRItemHdr.Rows(0).Item("WorkmanShip_SampleSizeDescr"))))
                Response.Write("<input type='hidden' id ='hdWorkmanShip_SampleSizeID' name = 'hdWorkmanShip_SampleSizeID' " & _
                    " value='" & IIf(intAQLFormula < 1, Trim(dtHdr.Rows(0).Item("WorkmanShip_SampleSizeID")), Trim(dtQRItemHdr.Rows(0).Item("WorkmanShip_SampleSizeID"))) & "' ")                '  
            End If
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
            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "QLN" & Chr(34) & ")' class='questions Bold'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~134") & "</a>&nbsp;</td>")

            Response.Write("<td width='1%' nowrap id='exQRItemDetails_WorkManShip' name='exQRItemDetails_WorkManShip' align='left' valign='middle' class='BorderTop BorderRight' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            If (intAQLFormula > 1) Then
                DisplayHTMLCombo("WorkmanShip_QLMajor", "100px", "InspectionReportEntryWorkManShipDefectPoints_CalcPermissibleDefectPoints()")
            Else
                Response.Write("&nbsp;:&nbsp;" & Trim(dtHdr.Rows(0).Item("QLMajorDescr")))
                Response.Write("<input type='hidden' id ='hdWorkmanShip_QLMajor' name = 'hdWorkmanShip_QLMajor' value='" & Trim(dtHdr.Rows(0).Item("QLMajorID")) & "'")
            End If
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- QL Minor -----------------------------------------------
            Response.Write("<td nowrap width='1%' id='exQRItemDetails_WorkManShip' name='exQRItemDetails_WorkManShip' align='right' valign='middle' class='BorderTop' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "QLN" & Chr(34) & ")' class='questions Bold'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~135") & "</a>&nbsp;</td>")

            Response.Write("<td width='2%' colspan='2' nowrap id='exQRItemDetails_WorkManShip' name='exQRItemDetails_WorkManShip' align='left' valign='middle' class='BorderTop BorderRightSilver' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            If (intAQLFormula > 1) Then
                DisplayHTMLCombo("WorkmanShip_QLMinor", "100px", "InspectionReportEntryWorkManShipDefectPoints_CalcPermissibleDefectPoints()")
            Else
                Response.Write("&nbsp;:&nbsp;" & Trim(dtHdr.Rows(0).Item("QLMinorDescr")))
                Response.Write("<input type='hidden' id ='hdWorkmanShip_QLMinor' name = 'hdWorkmanShip_QLMinor' value='" & Trim(dtHdr.Rows(0).Item("QLMinorID")) & "'")
            End If
            Response.Write("</td>")
            ' -------------------------------------------------------------
            Response.Write("</tr>")
            ' =======================================================================================

            ' ================= Defect Checklist ====================================================
            strValue = "ShowHelpObject(this, " & Chr(34) & "Always" & Chr(34) & ", " & Chr(34) & "OnMouseOver" & Chr(34) & ", " _
                & " " & IIf(intMode > 0, "true", "false") & ", " & Chr(34) & "img_InspectionReportEntryWorkManShipDefectPoints_AddHelpIcon" & Chr(34) & ", " & Chr(34) & "img_InspectionReportEntryWorkManShipDefectPoints_SelectHelpIcon" & Chr(34) & ", ##SHOW##)"

            Response.Write("<tr id = 'exQRItemDetails_WorkManShip' name = 'exQRItemDetails_WorkManShip' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td colspan='10' class='silver'>")

            Response.Write("<table  cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr onmouseover='" & Replace(strValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strValue, "##SHOW##", "false") & "'>")
            Response.Write("<td width='100%' class='BorderLeftSilver BorderBottom BorderRightSilver'>")
            Response.Write("<table id='InspectionReportEntryWorkManShipDefectPoints_Table' name='InspectionReportEntryWorkManShipDefectPoints_Table' width='100%' cellspacing='0' cellpadding='2' border='0' borderColor='silver'></table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")

            Response.Write("</td>")
            Response.Write("</tr>")
            '==============End Defect Point Table===================================================


            ' ---- Remarks ------------------------------------------------
            Response.Write("<tr id = 'exQRItemDetails_WorkManShip' name = 'exQRItemDetails_WorkManShip' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td colspan='10' align='left' class='BorderLeftSilver BorderRightSilver questext2 Bold'>")
            Response.Write("&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~52") & "&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr id = 'exQRItemDetails_WorkManShip' name = 'exQRItemDetails_WorkManShip' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderLeftSilver'>&nbsp;</td>")
            Response.Write("<td colspan='9' align='left' class='BorderRightSilver questions'>")
            Response.Write("<textarea id='txtWorkmanShip_Remark' name='txtWorkmanShip_Remark' class='InputBorder questext2' style='width:100%' rows='4' cols='150' " & IIf(intMode > 0, "", " readonly ") & ">" & Trim(dtQRItemHdr.Rows(0).Item("WorkmanShip_Remark")) & "</textarea>")
            Response.Write("</td>")
            Response.Write("</tr>")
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

            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~281", "base") & vbNewLine
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.SecondLanguage, "51~281", "second") & vbNewLine

            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~283", "base") & vbNewLine
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.SecondLanguage, "51~283", "second") & vbNewLine

            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~298", "base") & vbNewLine
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.SecondLanguage, "51~298", "second") & vbNewLine

            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~315") & vbNewLine

            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~279", "base") & vbNewLine
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.SecondLanguage, "51~279", "second") & vbNewLine

            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~280", "base") & vbNewLine
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.SecondLanguage, "51~280", "second") & vbNewLine

            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~19") & vbNewLine

            ' ---------- Put Heading ----------------------------------------------------------------------
            strSomeScript &= "InspectionReportEntryWorkManShipDefectPoints_setVars(" _
                & " " & intMode & ", '" & Trim(strQRPOItemHdrID) & "', " & intDefectListType & ", " _
                & " " & IIf((blnCheckList OrElse intDefectListType = 2), "1", "0") & ", " & IIf(blnLinkDigital, 1, 0) & ", " _
                & " " & Chr(34) & Trim(dtHdr.Rows(0).Item("ActivityID")) & Chr(34) & ", " _
                & " " & Chr(34) & Trim(dtQRItemHdr.Rows(0).Item("ProdCatgID")) & Chr(34) & ", " _
                & " " & Chr(34) & Trim(dtQRItemHdr.Rows(0).Item("ProdSubCatgID")) & Chr(34) & ", " _
                & " " & Chr(34) & Trim(dtQRItemHdr.Rows(0).Item("ProdID")) & Chr(34) & ", " _
                & " " & Chr(34) & "" & Chr(34) & ", " _
                & " " & CommonFxn.User.ScreenType & ", " & CommonFxn.User.ContactType & ", 1, 0," & Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~51~85")) & ");" & vbNewLine
            ' ---------------------------------------------------------------------------------------------

            '' ---------- Display Rows ---------------------------------------------------------------------
            If blnWorkmanship AndAlso Not IsNothing(dtDefects) Then
                strSomeScript &= " function InspectionReportEntryWorkManShipDefectPoints_Display() { " & vbNewLine
                For iLoop = 0 To dtDefects.Rows.Count - 1
                    sDefectCount = Val(dtDefects.Rows(iLoop).Item("CriticalDefect")) & "|" & Val(dtDefects.Rows(iLoop).Item("MajorDefect")) & "|" & Val(dtDefects.Rows(iLoop).Item("MinorDefect"))
                    sIsDefect = Val(dtDefects.Rows(iLoop).Item("CriticalType")) & "|" & Val(dtDefects.Rows(iLoop).Item("MajorType")) & "|" & Val(dtDefects.Rows(iLoop).Item("MinorType"))
                    sDigitalIDs = "" : sDigitalDs = ""
                    If blnLinkDigital Then
                        sDigitalIDs = Trim(dtDefects.Rows(iLoop).Item("Digitals"))
                        If Trim(sDigitalIDs) <> "" Then sDigitalDs = GetWorkmanShipDigitals(sDigitalIDs)
                    End If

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
            ' If dtDefects.Rows.Count < 1 Then strSomeScript &= "InspectionReportEntryWorkManShipDefectPoints_AddNewRow();" & vbNewLine
            ' ---------------------------------------------------------------------------------------------

            ' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "InspectionReportEntryWorkManShipDefectPoints_SetIndex(InspectionReportEntryWorkManShipDefectPoints_Heading_Rows);" & vbNewLine
            ' ---------------------------------------------------------------------------------------------

            ' ---------- Calculate Totals -----------------------------------------------------------------
            ' Total Defects found in this Item
            iLoop = 0 : sDefectCount = Val(dtQRItemHdr.Rows(0).Item("CriticalDefect")) & "|" & Val(dtQRItemHdr.Rows(0).Item("MajorDefect")) & "|" & Val(dtQRItemHdr.Rows(0).Item("MinorDefect"))
            strSomeScript &= "InspectionReportEntryWorkManShipDefectPoints_Footer(" & Chr(34) & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~647") & Chr(34) & ", " _
                & " " & Chr(34) & "InspectionReportEntryWorkManShipDefectPoints_TDefectCount" & Chr(34) & ", " & Chr(34) & sDefectCount & Chr(34) & ", " & iLoop & ", 0);" & vbNewLine
            'strSomeScript &= "InspectionReportEntryWorkManShipDefectPoints_CalcDefectCountAll();" & vbNewLine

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
            iLoop += 1
            If intAQLFormula < 1 Then
                sDefectCount = Val(dtHdr.Rows(0).Item("CritialDefectsAllowed")) & "|" & Val(dtHdr.Rows(0).Item("MajorDefectsAllowed")) & "|" & Val(dtHdr.Rows(0).Item("MinorDefectsAllowed"))
            Else
                sDefectCount = Val(dtQRItemHdr.Rows(0).Item("CriticalDefectsAllowed")) & "|" & Val(dtQRItemHdr.Rows(0).Item("MajorDefectsAllowed")) & "|" & Val(dtQRItemHdr.Rows(0).Item("MinorDefectsAllowed"))
            End If
            strSomeScript &= "InspectionReportEntryWorkManShipDefectPoints_Footer(" & Chr(34) & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~650") & Chr(34) & ", " _
                    & " " & Chr(34) & "InspectionReportEntryWorkManShipDefectPoints_TPermissibleDefects" & Chr(34) & ", " & Chr(34) & sDefectCount & Chr(34) & ", " & iLoop & ", 0);" & vbNewLine

            If intAQLFormula > 1 Then
                strSomeScript &= "setTimeout('InspectionReportEntryWorkManShipDefectPoints_CalcPermissibleDefectPoints()', " & ((intLoop + 1) * 1000) & ");" & vbNewLine
            End If
            ' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function

        Private Function BuildJScript_QRItemDetails_Workmanship() As System.Text.StringBuilder
            Dim scScript As New System.Text.StringBuilder

            ' ------- Fill Header Combo ---------------------------------------------
            scScript.Append(" FillComboFromArray('cboWorkmanShip_InspectionResultID', InspectionResultArray, 'hdWorkmanShip_InspectionResultID'); " & vbNewLine)
            scScript.Append(" FillComboFromArray('cboWorkmanShip_QRInspectionLevel', InspectionLevelArray, 'hdWorkmanShip_QRInspectionLevel'); " & vbNewLine)
            scScript.Append(" FillComboFromArray('cboWorkmanShip_SampleSizeID', SampleSizeIDArray, 'hdWorkmanShip_SampleSizeID'); " & vbNewLine)
            If intAQLFormula > 1 Then scScript.Append(" FillComboFromArray('cboWorkmanShip_QLMajor', QLHdrArray, 'hdWorkmanShip_QLMajor'); " & vbNewLine)
            If intAQLFormula > 1 Then scScript.Append(" FillComboFromArray('cboWorkmanShip_QLMinor', QLHdrArray, 'hdWorkmanShip_QLMinor'); " & vbNewLine)
            ' -----------------------------------------------------------------------

            ' ---- On Workman Ship  -------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("InspectionReportEntryWorkManShipDefectPoints_JS", "Scripts/InspectionReportEntry_WorkManShipDefectPoints.js")
            scScript.Append(BuildClientSideScript_InspectionReportEntry_WorkManShipDefectPoints())
            ' ----------------------------------------------------------------------

            'Response.Write("<input type='hidden' id='hdDummyWorkmanshipDefectPoints' name='hdDummyWorkmanshipDefectPoints' />" & vbNewLine)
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

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetDefectMasterDetails(ByVal strDefectCode As String, ByVal strPOItemID As String, ByVal strActivityID As String, ByVal strCatID As String, ByVal strSubCatgID As String, ByVal strProdID As String, Optional ByVal intCodeType As Int16 = 0) As String
            Dim strRtnVal, strQuery As String
            Dim ds As DataSet
            Dim CommonFxn As CommonLayer.Common
            Dim DicCapFxn As DictionaryCaption
            CommonFxn = Session("CommonFxn")
            DicCapFxn = New DictionaryCaption(CommonFxn)
            DicCapFxn.LoadDictionaryCaption("51")

            ' ------- Set Return Value ------------------------------
            ' Defect ID, Defect Code, Defect Name, Defect Message, IsCritical, IsMajor, IsMonor
            strRtnVal = IIf(intCodeType > 0, "", strDefectCode) _
                & "|" & IIf(intCodeType > 0, strDefectCode, "") _
                & "||##ERROR##|0|0|0|||"
            ' -------------------------------------------------------

            ' ------- Check Blank Code ------------------------------
            If Trim(strDefectCode) = "" Then
                strRtnVal = Replace(strRtnVal, "##ERROR##", DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~306"))
                Return strRtnVal
            End If
            ' -------------------------------------------------------

            ' ------- Initialize Variables --------------------------
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            ' -------------------------------------------------------

            ' ------- Load Defect Point Details ---------------------
            strQuery = " Select dm.pRowID, dm.Code, dm.DefectName, dm.InspectionStage, dm.chkCritical, dm.chkMajor, dm.chkMinor, DM.recEnable, " & _
                "     ISNULL(DM.DCLTypeID,'') As DCLTypeID, ISNULL(gdDCLType.MainDescr,'[General]') As DCLTypeDs, " & _
                " ( Select Count(*) From DefectApplicableMatrix DAM " & _
                "           Where(DAM.DefectID = DM.pRowID And DAM.recEnable = 1) " & _
                "		And DAM.CategoryID = '" & Trim(strCatID) & "'  " & _
                "		And ISNULL(DAM.SubCategoryID,'NULL') in ('NULL', '" & Trim(strSubCatgID) & "')  " & _
                "		And ISNULL(DAM.ProductID,'NULL') in ('NULL', '" & Trim(strProdID) & "')  " & _
                " ) As ProdCount " & _
                " From DefectMaster DM " & _
                " LEFT JOIN GenMst gdDCLType on gdDCLType.pGenRowID = DM.DCLTypeID " & _
                " Where 1=1 "
            If intCodeType > 0 Then
                strQuery &= " And dm.Code = '" & Trim(strDefectCode) & "' "
            Else
                strQuery &= " And dm.pRowID = '" & Trim(strDefectCode) & "' "
            End If
            ds = CommonFxn.GetData(strQuery)
            ' -------------------------------------------------------

            ' ------- Invalid Defect Code ---------------------------
            If ds.Tables(0).Rows.Count < 1 Then
                strRtnVal = Replace(strRtnVal, "##ERROR##", DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~307"))
                Return strRtnVal
            End If
            ' -------------------------------------------------------

            ' ------- Build String ----------------------------------
            strRtnVal = "" & Trim(ds.Tables(0).Rows(0).Item("pRowID")) _
                & "|" & Trim(Replace(ds.Tables(0).Rows(0).Item("Code"), "'", "&#39;")) _
                & "|" & Trim(Replace(ds.Tables(0).Rows(0).Item("DefectName"), "'", "&#39;")) _
                & "|" & "##ERROR##" _
                & "|" & Format(ds.Tables(0).Rows(0).Item("chkCritical"), "0") _
                & "|" & Format(ds.Tables(0).Rows(0).Item("chkMajor"), "0") _
                & "|" & Format(ds.Tables(0).Rows(0).Item("chkMinor"), "0") _
                & "|" & Trim(ds.Tables(0).Rows(0).Item("DCLTypeID")) _
                & "|" & Trim(Replace(ds.Tables(0).Rows(0).Item("DCLTypeDs"), "'", "&#39;")) _
                & "|" & ""
            ' -------------------------------------------------------

            ' ------- Defect Code disabled --------------------------
            If ds.Tables(0).Rows(0).Item("recEnable") < 1 Then
                strRtnVal = Replace(strRtnVal, "##ERROR##", DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~308"))
                Return strRtnVal
            End If
            ' -------------------------------------------------------

            ' ------- Defect Code not Applicable --------------------
            If ds.Tables(0).Rows(0).Item("ProdCount") < 1 Then
                strRtnVal = Replace(strRtnVal, "##ERROR##", DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~309"))
                Return strRtnVal
            End If
            ' -------------------------------------------------------

            ' ------- Defect Code not Applicable --------------------
            strQuery = Trim(ds.Tables(0).Rows(0).Item("InspectionStage"))
            If Val(strQuery) > 0 Then
                strQuery = Mid(strQuery, Val(Mid(strActivityID, 5, 6)), 1)
                If Val(strQuery) < 1 Then
                    strRtnVal = Replace(strRtnVal, "##ERROR##", DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~311"))
                    Return strRtnVal
                End If
            End If
            ' -------------------------------------------------------

            strRtnVal = Replace(strRtnVal, "##ERROR##", "")
            Return strRtnVal
        End Function

        Private Sub GetQRItemDetails_Workmanship()
            If Not blnWorkmanship OrElse IsNothing(dtDefects) Then Return
            Dim blnDirty As Boolean
            Dim strTemp, strVal, sDefectID, sSmplRqstCriticalID, sPOItemHdrCriticalID, arrTemp(), arr() As String
            Dim i, intDefect0, intDefect1, intDefect2 As Integer
            Dim dr(), Ndr As DataRow

            ' ------- GET Header Details --------------------------------------
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "WorkmanShip_QRInspectionLevel", Trim(Request("hdWorkmanShip_QRInspectionLevel")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "WorkmanShip_InspectionResultID", Trim(Request("hdWorkmanShip_InspectionResultID")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "WorkmanShip_SampleSizeID", Trim(Request("hdWorkmanShip_SampleSizeID")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "WorkmanShip_QLMajor", Trim(Request("hdWorkmanShip_QLMajor")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "WorkmanShip_QLMinor", Trim(Request("hdWorkmanShip_QLMinor")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "WorkmanShip_Remark", Trim(Request("txtWorkmanShip_Remark")), False)

            blnDirty = False
            blnDirty = FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "CriticalDefectsAllowed", Val(Request("txtInspectionReportEntryWorkManShipDefectPoints_TPermissibleDefects0")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "MajorDefectsAllowed", Val(Request("txtInspectionReportEntryWorkManShipDefectPoints_TPermissibleDefects1")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "MinorDefectsAllowed", Val(Request("txtInspectionReportEntryWorkManShipDefectPoints_TPermissibleDefects2")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "CriticalDefectPieces", Val(Request("txtInspectionReportEntryWorkManShipDefectPoints_PieceCount0")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "MajorDefectPieces", Val(Request("txtInspectionReportEntryWorkManShipDefectPoints_PieceCount1")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "MinorDefectPieces", Val(Request("txtInspectionReportEntryWorkManShipDefectPoints_PieceCount2")), blnDirty)
            ' -----------------------------------------------------------------


            strTemp = Request("hdInspectionReportEntryWorkManShipDefectPoints_Save")

            If Trim(strTemp) = "" Then Return
            arrTemp = Split(strTemp, "|~!")
            intDefect0 = 0 : intDefect1 = 0 : intDefect2 = 0
            For i = 0 To arrTemp.Length - 1
                arr = Split(arrTemp(i), "!~|")
                If arr.Length < 17 Then ReDim Preserve arr(16)
                intDefect0 += Val(arr(8)) : intDefect1 += Val(arr(9)) : intDefect2 += Val(arr(10))

                ' -- Set DefectID & SampleRqstCriticalID & POItemHdrCriticalID ---------
                strVal = Trim(arr(0)) : sDefectID = "" : sSmplRqstCriticalID = "" : sPOItemHdrCriticalID = ""
                If strVal.StartsWith("#") Then
                    sSmplRqstCriticalID = Trim(Replace(strVal, "#", "")) : strVal = "SampleRqstCriticalRowID = '" & Trim(sSmplRqstCriticalID) & "'"
                ElseIf strVal.StartsWith("~") Then
                    sPOItemHdrCriticalID = Trim(Replace(strVal, "~", "")) : strVal = "POItemHdrCriticalRowID = '" & Trim(sPOItemHdrCriticalID) & "' "
                ElseIf LCase(strVal) = "null" Then
                    strVal = "pRowID = '" & Trim(arr(1)) & "' "
                Else : sDefectID = strVal : strVal = "DefectID = '" & Trim(sDefectID) & "' "
                End If
                dr = dtDefects.Select(strVal)
                ' ----------------------------------------------------------------------

                ' -- Set Value to Data Table--------------------------------------------
                If dr.Length < 1 Then
                    Ndr = dtDefects.NewRow
                    Ndr.Item("pRowID") = ""
                    Ndr.Item("DefectID") = Trim(sDefectID)
                    Ndr.Item("DefectCode") = Trim(arr(2))
                    Ndr.Item("DefectName") = Trim(arr(3))
                    Ndr.Item("DefectMessage") = Trim(arr(4))
                    Ndr.Item("CriticalType") = Val(arr(5))
                    Ndr.Item("MajorType") = Val(arr(6))
                    Ndr.Item("MinorType") = Val(arr(7))
                    Ndr.Item("CriticalDefect") = Val(arr(8))
                    Ndr.Item("MajorDefect") = Val(arr(9))
                    Ndr.Item("MinorDefect") = Val(arr(10))
                    Ndr.Item("TotalDefects") = Val(arr(11))
                    Ndr.Item("DCLTypeID") = Trim(arr(12))
                    Ndr.Item("DCLTypeDs") = Trim(arr(13))
                    Ndr.Item("DefectComments") = Trim(arr(14))
                    Ndr.Item("SampleRqstCriticalRowID") = Trim(sSmplRqstCriticalID)
                    Ndr.Item("POItemHdrCriticalRowID") = Trim(sPOItemHdrCriticalID)
                    Ndr.Item("Digitals") = Trim(arr(15))
                    Ndr.Item("RemoveFlag") = Val(arr(16))
                    Ndr.Item("recDirty") = 1
                    dtDefects.Rows.Add(Ndr)
                    blnDirty = True
                Else
                    If dr(0).Item("DefectID") <> Trim(sDefectID) _
                            OrElse dr(0).Item("DefectCode") <> Trim(arr(2)) _
                            OrElse dr(0).Item("DefectName") <> Trim(arr(3)) _
                            OrElse dr(0).Item("DefectMessage") <> Trim(arr(4)) _
                            OrElse dr(0).Item("CriticalType") <> Val(arr(5)) _
                            OrElse dr(0).Item("MajorType") <> Val(arr(6)) _
                            OrElse dr(0).Item("MinorType") <> Val(arr(7)) _
                            OrElse dr(0).Item("CriticalDefect") <> Val(arr(8)) _
                            OrElse dr(0).Item("MajorDefect") <> Val(arr(9)) _
                            OrElse dr(0).Item("MinorDefect") <> Val(arr(10)) _
                            OrElse dr(0).Item("TotalDefects") <> Val(arr(11)) _
                            OrElse dr(0).Item("DCLTypeID") <> Trim(arr(12)) _
                            OrElse dr(0).Item("DCLTypeDs") <> Trim(arr(13)) _
                            OrElse dr(0).Item("DefectComments") <> Trim(arr(14)) _
                            OrElse dr(0).Item("Digitals") <> Trim(arr(15)) _
                            OrElse dr(0).Item("RemoveFlag") <> Val(arr(16)) Then

                        dr(0).Item("DefectID") = Trim(sDefectID)
                        dr(0).Item("DefectCode") = Trim(arr(2))
                        dr(0).Item("DefectName") = Trim(arr(3))
                        dr(0).Item("DefectMessage") = Trim(arr(4))
                        dr(0).Item("CriticalType") = Val(arr(5))
                        dr(0).Item("MajorType") = Val(arr(6))
                        dr(0).Item("MinorType") = Val(arr(7))
                        dr(0).Item("CriticalDefect") = Val(arr(8))
                        dr(0).Item("MajorDefect") = Val(arr(9))
                        dr(0).Item("MinorDefect") = Val(arr(10))
                        dr(0).Item("TotalDefects") = Val(arr(11))
                        dr(0).Item("DCLTypeID") = Trim(arr(12))
                        dr(0).Item("DCLTypeDs") = Trim(arr(13))
                        dr(0).Item("DefectComments") = Trim(arr(14))
                        If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~51~85")) = 0 Then
                            dr(0).Item("Digitals") = Trim(arr(15))
                        End If
                        dr(0).Item("RemoveFlag") = Val(arr(16))
                        dr(0).Item("recDirty") = 1
                        blnDirty = True
                    End If
                End If
            Next

            ' ------- GET QR Item Header Values -------------------------------
            blnDirty = FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "CriticalDefect", Val(intDefect0), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "MajorDefect", Val(intDefect1), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "MinorDefect", Val(intDefect2), blnDirty)

            If blnDirty Then dtQRItemHdr.Rows(0).Item("recDirty") = 1
            ' -----------------------------------------------------------------
        End Sub

        Private Function SaveQRItemDetails_Workmanship(ByRef strQryUpdate As String, ByRef strDtl_QryUpdate As String) As Boolean
            If Not blnWorkmanship OrElse IsNothing(dtDefects) Then Return True
            ' ------- Query to Save Header Details ----------------------------
            strQryUpdate &= " WorkmanShip_QRInspectionLevel = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("WorkmanShip_QRInspectionLevel")) = "" OrElse Trim(dtQRItemHdr.Rows(0).Item("WorkmanShip_QRInspectionLevel")) = Trim(dtHdr.Rows(0).Item("InspectionLevelID")), "NULL", "'" & Trim(dtQRItemHdr.Rows(0).Item("WorkmanShip_QRInspectionLevel")) & "'") & ", " & _
                " WorkmanShip_QLMajor = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("WorkmanShip_QLMajor")) = "" OrElse Trim(dtQRItemHdr.Rows(0).Item("WorkmanShip_QLMajor")) = Trim(dtHdr.Rows(0).Item("QLMajorID")), "NULL", "'" & Trim(dtQRItemHdr.Rows(0).Item("WorkmanShip_QLMajor")) & "'") & ", " & _
                " WorkmanShip_QLMinor = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("WorkmanShip_QLMinor")) = "" OrElse Trim(dtQRItemHdr.Rows(0).Item("WorkmanShip_QLMinor")) = Trim(dtHdr.Rows(0).Item("QLMinorID")), "NULL", "'" & Trim(dtQRItemHdr.Rows(0).Item("WorkmanShip_QLMinor")) & "'") & ", " & _
                " WorkmanShip_SampleSizeID = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("WorkmanShip_SampleSizeID")) = "", "NULL", "'" & Trim(dtQRItemHdr.Rows(0).Item("WorkmanShip_SampleSizeID")) & "'") & ", " & _
                " WorkmanShip_InspectionResultID = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("WorkmanShip_InspectionResultID")) = "", "NULL", "'" & Trim(dtQRItemHdr.Rows(0).Item("WorkmanShip_InspectionResultID")) & "'") & ", " & _
                " WorkmanShip_Remark = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("WorkmanShip_Remark")) = "", "NULL", "N'" & Replace(Trim(dtQRItemHdr.Rows(0).Item("WorkmanShip_Remark")), "'", "''") & "'") & ", " & _
                " CriticalDefectPieces = " & Val(dtQRItemHdr.Rows(0).Item("CriticalDefectPieces")) & ", " & _
                " MajorDefectPieces = " & Val(dtQRItemHdr.Rows(0).Item("MajorDefectPieces")) & ", " & _
                " MinorDefectPieces = " & Val(dtQRItemHdr.Rows(0).Item("MinorDefectPieces")) & ", "

            strQry = " CriticalDefect = " & Val(dtQRItemHdr.Rows(0).Item("CriticalDefect")) & ", " & _
                "   MajorDefect = " & Val(dtQRItemHdr.Rows(0).Item("MajorDefect")) & ", " & _
                "   MinorDefect = " & Val(dtQRItemHdr.Rows(0).Item("MinorDefect")) & ", "
            If intAQLFormula > 1 Then
                strQry &= " SampleCodeID = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("WorkmanShip_SampleSizeID")) = "", "NULL", "'" & Trim(dtQRItemHdr.Rows(0).Item("WorkmanShip_SampleSizeID")) & "'") & ", " & _
                    " CriticalDefectsAllowed = " & Val(dtQRItemHdr.Rows(0).Item("CriticalDefectsAllowed")) & ", " & _
                    " MajorDefectsAllowed = " & Val(dtQRItemHdr.Rows(0).Item("MajorDefectsAllowed")) & ", " & _
                    " MinorDefectsAllowed = " & Val(dtQRItemHdr.Rows(0).Item("MinorDefectsAllowed")) & ", "
            End If

            strQryUpdate &= strQry : strDtl_QryUpdate &= strQry

            ' ------- Save Defect Points --------------------------------------
            Dim strNewID As String

            For intLoop = 0 To dtDefects.Rows.Count - 1
                strNewID = Trim(dtDefects.Rows(intLoop).Item("pRowID"))
                If strNewID = "" Then     ' Insert 
                    If Trim(dtDefects.Rows(intLoop).Item("DefectName")) <> "" AndAlso dtDefects.Rows(intLoop).Item("RemoveFlag") < 1 _
                            AndAlso (blnCheckList OrElse Trim(dtDefects.Rows(intLoop).Item("DefectComments")) <> "" _
                                    OrElse (Val(dtDefects.Rows(intLoop).Item("CriticalDefect")) + Val(dtDefects.Rows(intLoop).Item("MajorDefect")) + Val(dtDefects.Rows(intLoop).Item("MinorDefect"))) > 0) Then
                        strNewID = CommonFxn.GenerateNewID("QRAuditBatchDetails")
                        strQry = " INSERT INTO QRAuditBatchDetails ( pRowID, LocID, QRHdrID, QRPOItemHdrID, " & _
                            "   DefectID, DefectName, DCLTypeID, DefectComments, " & _
                            "   CriticalDefect, MajorDefect, MinorDefect, CriticalType, MajorType, MinorType, " & _
                            "   SampleRqstCriticalRowID, POItemHdrCriticalRowID, Digitals, recAddDt, recDt, recAddUser, recUser) " & _
                            " VALUES('" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & strQRHdrID & "', '" & strQRPOItemHdrID & "',  " & _
                            " " & IIf(Trim(dtDefects.Rows(intLoop).Item("DefectID")) = "", "null", "'" & Trim(dtDefects.Rows(intLoop).Item("DefectID")) & "'") & ", " & _
                            " " & IIf(Trim(dtDefects.Rows(intLoop).Item("DefectID")) <> "", "null", "'" & Replace(Trim(dtDefects.Rows(intLoop).Item("DefectName")), "'", "''") & "'") & ", " & _
                            " " & IIf(Trim(dtDefects.Rows(intLoop).Item("DefectID")) <> "" Or Trim(dtDefects.Rows(intLoop).Item("DCLTypeID")) = "", "null", "'" & Trim(dtDefects.Rows(intLoop).Item("DCLTypeID")) & "'") & ", " & _
                            " '" & Replace(Trim(dtDefects.Rows(intLoop).Item("DefectComments")), "'", "''") & "', " & _
                            " " & Val(Trim(dtDefects.Rows(intLoop).Item("CriticalDefect"))) & "," & _
                            " " & Val(Trim(dtDefects.Rows(intLoop).Item("MajorDefect"))) & "," & _
                            " " & Val(Trim(dtDefects.Rows(intLoop).Item("MinorDefect"))) & "," & _
                            " " & Val(Trim(dtDefects.Rows(intLoop).Item("CriticalType"))) & "," & _
                            " " & Val(Trim(dtDefects.Rows(intLoop).Item("MajorType"))) & "," & _
                            " " & Val(Trim(dtDefects.Rows(intLoop).Item("MinorType"))) & "," & _
                            " " & IIf(Trim(dtDefects.Rows(intLoop).Item("SampleRqstCriticalRowID")) = "", "null", "'" & Replace(Trim(dtDefects.Rows(intLoop).Item("SampleRqstCriticalRowID")), "'", "''") & "'") & ", " & _
                            " " & IIf(Trim(dtDefects.Rows(intLoop).Item("POItemHdrCriticalRowID")) = "", "null", "'" & Replace(Trim(dtDefects.Rows(intLoop).Item("POItemHdrCriticalRowID")), "'", "''") & "'") & ", " & _
                            " " & IIf(Trim(dtDefects.Rows(intLoop).Item("Digitals")) = "", "null", "'" & Replace(Trim(dtDefects.Rows(intLoop).Item("Digitals")), "'", "''") & "'") & ", " & _
                            " getdate(), getdate(),'" & Trim(CommonFxn.User.ID) & "','" & Trim(CommonFxn.User.ID) & "') "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    End If
                Else
                    If Trim(dtDefects.Rows(intLoop).Item("DefectName")) <> "" AndAlso dtDefects.Rows(intLoop).Item("RemoveFlag") < 1 _
                            AndAlso (blnCheckList OrElse Trim(dtDefects.Rows(intLoop).Item("DefectComments")) <> "" _
                                    OrElse (Val(dtDefects.Rows(intLoop).Item("CriticalDefect")) + Val(dtDefects.Rows(intLoop).Item("MajorDefect")) + Val(dtDefects.Rows(intLoop).Item("MinorDefect"))) > 0) Then
                        strQry = " UPDATE QRAuditBatchDetails SET " & _
                            " DefectID = " & IIf(Trim(dtDefects.Rows(intLoop).Item("DefectID")) = "", "null", "'" & Trim(dtDefects.Rows(intLoop).Item("DefectID")) & "'") & ", " & _
                            " DefectName = " & IIf(Trim(dtDefects.Rows(intLoop).Item("DefectID")) <> "", "null", "'" & Replace(Trim(dtDefects.Rows(intLoop).Item("DefectName")), "'", "''") & "'") & ", " & _
                            " DCLTypeID = " & IIf(Trim(dtDefects.Rows(intLoop).Item("DefectID")) <> "" Or Trim(dtDefects.Rows(intLoop).Item("DCLTypeID")) = "", "null", "'" & Trim(dtDefects.Rows(intLoop).Item("DCLTypeID")) & "'") & ", " & _
                            " DefectComments = '" & Replace(Trim(dtDefects.Rows(intLoop).Item("DefectComments")), "'", "''") & "', " & _
                            " CriticalDefect = " & Val(Trim(dtDefects.Rows(intLoop).Item("CriticalDefect"))) & "," & _
                            " MajorDefect = " & Val(Trim(dtDefects.Rows(intLoop).Item("MajorDefect"))) & "," & _
                            " MinorDefect = " & Val(Trim(dtDefects.Rows(intLoop).Item("MinorDefect"))) & "," & _
                            " CriticalType = " & Val(Trim(dtDefects.Rows(intLoop).Item("CriticalType"))) & "," & _
                            " MajorType = " & Val(Trim(dtDefects.Rows(intLoop).Item("MajorType"))) & "," & _
                            " MinorType = " & Val(Trim(dtDefects.Rows(intLoop).Item("MinorType"))) & "," & _
                            " Digitals = " & IIf(Trim(dtDefects.Rows(intLoop).Item("Digitals")) = "", "null", "'" & Replace(Trim(dtDefects.Rows(intLoop).Item("Digitals")), "'", "''") & "'") & "," & _
                            " recDt = getdate(), recUser = '" & Trim(CommonFxn.User.ID) & "' " & _
                            " WHERE pRowID = '" & strNewID & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    Else
                        strQry = " Delete QRAuditBatchDetails Where pRowID = '" & strNewID & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    End If
                End If
            Next
            ' -----------------------------------------------------------------
            Return True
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
            If Not blnSamplePurpose Then Return
            ' -- Build Query ---------------------------------------------------
            strQry = " SELECT QRDtl.pRowID, ISNULL(QRDtl.SamplePurposeID,'') As SamplePurposeID, ISNULL(gd.MainDescr,'') As SamplePurposeDs, " & _
                "    ISNULL(QRDtl.SampleNumber, 0) As SampleNumber, 1 As recEnable, 0 As recDirty " & _
                " FROM QRPOItemDtl_Sample_Purpose QRDtl " & _
                " INNER JOIN GenMst gd ON gd.GenID = '540' AND gd.pGenRowID = QRDtl.SamplePurposeID  " & _
                " WHERE QRDtl.QRPOItemHdrID = '" & Trim(strQRPOItemHdrID) & "' " & _
                " ORDER BY SamplePurposeDs "
            ' ------------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            dtSamplePurpose = DataSet.Tables(0)
        End Sub

        Public Sub DisplayQRItemDetails_SamplePurpose()
            If Not blnSamplePurpose OrElse IsNothing(dtSamplePurpose) Then Return

            Dim strValue As String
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
            If Not IsNothing(dtSamplePurpose) AndAlso dtSamplePurpose.Rows.Count > 0 Then Response.Write(" [" & Format(dtSamplePurpose.Rows.Count, "##,##0") & "]")
            Response.Write("</a>")
            Response.Write("<input type='button' name='btnInspectionReportEntrySamplePurpose_AddRow' id='btnInspectionReportEntrySamplePurpose_AddRow' onclick='InspectionReportEntrySamplePurpose_HelpSelected()' style='width:0px;height:0px;visibility:hidden' />")
            Response.Write("<input type='hidden' id='hdInspectionReportEntrySamplePurpose_AddRowID' name='hdInspectionReportEntrySamplePurpose_AddRowID' />")
            Response.Write("<input type='hidden' id='hdInspectionReportEntrySamplePurpose_AddRowDs' name='hdInspectionReportEntrySamplePurpose_AddRowDs' />")
            Response.Write("<input type='hidden' id='hdInspectionReportEntrySamplePurpose_Save' name='hdInspectionReportEntrySamplePurpose_Save' />")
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

            strValue = "ShowHelpObject(this, " & Chr(34) & "Always" & Chr(34) & ", " & Chr(34) & "OnMouseOver" & Chr(34) & ", " _
                    & " " & IIf(intMode > 0, "true", "false") & ", " & Chr(34) & "img_InspectionReportEntrySamplePurpose_AddHelpIcon" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", ##SHOW##)"

            Response.Write("<table  cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr onmouseover='" & Replace(strValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strValue, "##SHOW##", "false") & "'>")
            Response.Write("<td colspan='6' class='BorderLeftSilver BorderRightSilver'>")
            Response.Write("<table id='InspectionReportEntrySamplePurpose_Table' name='InspectionReportEntrySamplePurpose_Table' width='100%' cellspacing='0' cellpadding='2' width='100%' border='0' borderColor='silver'></table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")

            Response.Write("</td>")
            Response.Write("</tr>")
            '=======================================================================================
            Response.Write("<tr>")
            Response.Write("<td  colspan='10' nowrap align='left' class='BorderTopSilver'>&nbsp;</td>")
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
            If blnSamplePurpose AndAlso Not IsNothing(dtSamplePurpose) Then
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

        Private Sub GetQRItemDetails_SamplePurpose()
            If Not blnSamplePurpose OrElse IsNothing(dtSamplePurpose) Then Return

            Dim drDetails(), ndrDetails As DataRow
            Dim arrDetails(), arrRowDetail() As String
            Dim intCount As Integer

            ' ------- GET Measurement Chart -----------------------------------
            arrRowDetail = Split(Request("hdInspectionReportEntrySamplePurpose_Save"), "~")
            If IsNothing(arrRowDetail) Then Exit Sub

            For intCount = 0 To arrRowDetail.Length - 1
                arrDetails = Split(arrRowDetail(intCount), "|")
                If arrDetails.Length < 5 Then ReDim Preserve arrDetails(4)
                drDetails = dtSamplePurpose.Select("SamplePurposeID = '" & Trim(arrDetails(1)) & "'")

                If drDetails.Length < 1 Then
                    ndrDetails = dtSamplePurpose.NewRow()
                    ndrDetails("pRowID") = ""
                    ndrDetails("SamplePurposeID") = Trim(arrDetails(1))
                    ndrDetails("SamplePurposeDs") = Trim(arrDetails(2))
                    ndrDetails("SampleNumber") = Val(arrDetails(3))
                    ndrDetails("recEnable") = Val(arrDetails(4))
                    ndrDetails("recDirty") = 1
                    dtSamplePurpose.Rows.Add(ndrDetails)
                Else
                    If Val(drDetails(0).Item("SampleNumber")) <> Val(arrDetails(3)) _
                            Or drDetails(0)("recEnable") <> Val(arrDetails(4)) Then
                        drDetails(0)("SampleNumber") = Val(arrDetails(3))
                        drDetails(0)("recEnable") = Val(arrDetails(4))
                        drDetails(0)("recDirty") = 1
                    End If
                End If
            Next
            ' -----------------------------------------------------------------
        End Sub

        Private Function SaveQRItemDetails_SamplePurpose(ByRef strQryUpdate As String) As Boolean
            If Not blnSamplePurpose OrElse IsNothing(dtSamplePurpose) Then Return True

            Dim strNewID As String
            ' ------- Query to Save Header Details ----------------------------
            ' strQryUpdate &= ""
            ' -----------------------------------------------------------------
            ' ------- Save Sample Purpose Details -----------------------------
            For intLoop = 0 To dtSamplePurpose.Rows.Count - 1
                strQry = "" : strNewID = ""
                If Val(dtSamplePurpose.Rows(intLoop).Item("recDirty")) > 0 Then
                    If Trim(dtSamplePurpose.Rows(intLoop).Item("pRowID")) = "" Then
                        If Val(dtSamplePurpose.Rows(intLoop).Item("recEnable")) > 0 And Val(dtSamplePurpose.Rows(intLoop).Item("SampleNumber")) > 0 Then
                            strNewID = CommonFxn.GenerateNewID("QRPOItemDtl_Sample_Purpose")
                            strQry = " INSERT INTO QRPOItemDtl_Sample_Purpose (pRowID, LocID, QRHdrID, QRPOItemHdrID, " & _
                                "       SamplePurposeID, SampleNumber, recEnable, recAddDt, recDt, recUser)  " & _
                                " VALUES('" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                                " '" & strQRHdrID & "', '" & strQRPOItemHdrID & "', " & _
                                " " & IIf(Trim(dtSamplePurpose.Rows(intLoop).Item("SamplePurposeID")) = "", "NULL", "'" & Trim(dtSamplePurpose.Rows(intLoop).Item("SamplePurposeID")) & "'") & ",  " & _
                                " " & Val(dtSamplePurpose.Rows(intLoop).Item("SampleNumber")) & ", " & _
                                " 1, getDate(), getdate(),'" & CommonFxn.User.ID & "')"
                        End If
                    Else
                        strNewID = Trim(dtSamplePurpose.Rows(intLoop).Item("pRowID"))
                        If Val(dtSamplePurpose.Rows(intLoop).Item("recEnable")) > 0 And Val(dtSamplePurpose.Rows(intLoop).Item("SampleNumber")) > 0 Then
                            strQry = " UPDATE QRPOItemDtl_Sample_Purpose SET " & _
                                "   SampleNumber = " & Val(dtSamplePurpose.Rows(intLoop).Item("SampleNumber")) & ", " & _
                                "   recDt=getdate(), recUser='" & CommonFxn.User.ID & "'  " & _
                                " WHERE pRowID = '" & strNewID & "' "
                        Else
                            strQry = " DELETE QRPOItemDtl_Sample_Purpose WHERE pRowID = '" & strNewID & "' "
                        End If
                    End If
                    If Trim(strQry) <> "" Then If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                End If
            Next
            ' -----------------------------------------------------------------
            Return True
        End Function
#End Region

#Region " Item Measurement "
        Private Sub LoadQRItemDetails_ItemMeasurement()
            If Not blnItemMeasurement Then Return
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
            dtItemMeasurement = DataSet.Tables(0)
        End Sub

        Public Sub DisplayQRItemDetails_ItemMeasurement()
            If Not blnItemMeasurement OrElse IsNothing(dtItemMeasurement) Then Return
            Dim strValue As String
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
            Response.Write("<input type='hidden' id='hdInspectionReportEntry_ItemMeasurement_Save' name='hdInspectionReportEntry_ItemMeasurement_Save' />")
            Response.Write("<input type='hidden' id='hdInspectionReportEntry_QRPOItemHdrID' name='hdInspectionReportEntry_QRPOItemHdrID' value='" & strQRPOItemHdrID & "' />")
            Response.Write("<input type='hidden' id='hdInspectionReportEntry_QRHdrID' name='hdInspectionReportEntry_QRHdrID' value='" & strQRHdrID & "' />")

            Response.Write("</td>")

            ' ----- Dimensions -------------------------------------------
            Response.Write("<td nowrap colspan='4' id='exQRItemDetails_ItemMeasurement' name='exQRItemDetails_ItemMeasurement' align='left' valign='middle' class='BorderTopSilver ' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            If blnSync Then Response.Write("<span class='questext2 Bold' >X = Length/Dia,&nbsp;&nbsp;Y = Height,&nbsp;&nbsp;Z = Width</span>")
            Response.Write("</td>")

            ' ----- Save Button -------------------------------------------
            Response.Write("<td nowrap align='right' valign='middle' class='BorderTopSilver BorderRightSilver'>")
            If intMode > 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none; float:right;' type='button' value='Save' onclick='javascript:ClickServerSideButton(" & Chr(34) & btnSubmit.ClientID & Chr(34) & ")'/>")
            Response.Write("</td>")

            ' ---- Inspection Results -------------------------------------
            Response.Write("<td nowrap width='1%' id='exQRItemDetails_ItemMeasurement' name='exQRItemDetails_ItemMeasurement' align='right' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "GEN025" & Chr(34) & "," & Chr(34) & "530" & Chr(34) & ")' class='questions Bold'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~136") & "</a>&nbsp;</td>")

            Response.Write("<td width='1%' nowrap id='exQRItemDetails_ItemMeasurement' name='exQRItemDetails_ItemMeasurement' align='left' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            DisplayHTMLCombo("ItemMeasurement_InspectionResultID", "100px", "jsSetOverAllResult(" & Chr(34) & "ItemMeasurement_InspectionResultID" & Chr(34) & ")")
            Response.Write("</td>")

            ' ---- Top ----------------------------------------------------
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderRightSilver BorderTopSilver BorderLeftWhite'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~39") & "</a>&nbsp;")
            Response.Write("</td>")
            ' -------------------------------------------------------------

            Response.Write("</tr>")
            ' =======================================================================================

            ' ================= Item Measurement Tables =============================================
            Response.Write("<tr id = 'exQRItemDetails_ItemMeasurement' name = 'exQRItemDetails_ItemMeasurement' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td colspan='10' class='silver'>")

            strValue = "ShowHelpObject(this, " & Chr(34) & "Always" & Chr(34) & ", " & Chr(34) & "OnMouseOver" & Chr(34) & ", " _
                    & " " & IIf(intMode > 0, "true", "false") & ", " & Chr(34) & "img_InspectionReportEntry_ItemMeasurement_AddHelpIcon" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", ##SHOW##)"

            Response.Write("<table  cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr onmouseover='" & Replace(strValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strValue, "##SHOW##", "false") & "'>")
            Response.Write("<td colspan='6' class='BorderLeftSilver BorderRightSilver'>")
            Response.Write("<table id='InspectionReportEntry_ItemMeasurement_Table' name='InspectionReportEntry_ItemMeasurement_Table' width='100%' cellspacing='0' cellpadding='2' width='100%' border='0' borderColor='silver'></table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")

            Response.Write("</td>")
            Response.Write("</tr>")
            '==============End Item Measurement Table=================================================

            ' ---- Remarks ------------------------------------------------
            Response.Write("<tr id = 'exQRItemDetails_ItemMeasurement' name = 'exQRItemDetails_ItemMeasurement' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td colspan='10' align='left' class='BorderLeftSilver BorderRightSilver BorderTop questext2 Bold'>")
            Response.Write("&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~52") & "&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr id = 'exQRItemDetails_ItemMeasurement' name = 'exQRItemDetails_ItemMeasurement' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderLeftSilver'>&nbsp;</td>")
            Response.Write("<td colspan='9' align='left' class='BorderRightSilver questions'>")
            Response.Write("<textarea id='txtItemMeasurement_Remark' name='txtItemMeasurement_Remark' class='InputBorder questext2' style='width:100%' rows='4' cols='150' " & IIf(intMode > 0, "", " readOnly ") & ">" & Trim(dtQRItemHdr.Rows(0).Item("ItemMeasurement_Remark")) & "</textarea>")
            Response.Write("</td>")
            Response.Write("</tr>")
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

            strSomeScript &= "FillComboFromArray('cboItemMeasurement_InspectionResultID', InspectionResultArray, 'hdItemMeasurement_InspectionResultID'); " & vbNewLine
            ' ---------------------------------------------------------------------------------------------

            ' ---------- Display Rows ---------------------------------------------------------------------
            If blnItemMeasurement AndAlso Not IsNothing(dtItemMeasurement) AndAlso dtItemMeasurement.Rows.Count > 0 Then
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
            Else : strSomeScript &= "InspectionReportEntry_ItemMeasurement_AddNewRow(0);" & vbNewLine
            End If
            ' ---------------------------------------------------------------------------------------------

            ' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "InspectionReportEntry_ItemMeasurement_SetIndex(InspectionReportEntry_ItemMeasurement_Heading_Rows);" & vbNewLine
            ' ---------------------------------------------------------------------------------------------

            scScript.Append(strSomeScript)
            Return scScript
        End Function

        Private Sub GetQRItemDetails_ItemMeasurement()
            If Not blnItemMeasurement OrElse IsNothing(dtItemMeasurement) Then Return

            Dim drDetails(), ndrDetails As DataRow
            Dim arrDetails(), arrRowDetail() As String
            Dim intCount As Integer

            ' ------- GET Header Details --------------------------------------
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "ItemMeasurement_InspectionResultID", Trim(Request("hdItemMeasurement_InspectionResultID")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "ItemMeasurement_Remark", Trim(Request("txtItemMeasurement_Remark")), False)
            ' -----------------------------------------------------------------

            ' ------- GET Measurement Chart -----------------------------------
            arrRowDetail = Split(Request("hdInspectionReportEntry_ItemMeasurement_Save"), "~")
            If IsNothing(arrRowDetail) Then Exit Sub

            For intCount = 0 To arrRowDetail.Length - 1
                arrDetails = Split(arrRowDetail(intCount), "|")
                If arrDetails.Length < 7 Then ReDim Preserve arrDetails(6)
                drDetails = dtItemMeasurement.Select("pRowId = '" & Trim(arrDetails(0)) & "'")

                If drDetails.Length < 1 Then
                    ndrDetails = dtItemMeasurement.NewRow()
                    ndrDetails("pRowID") = ""
                    ndrDetails("ItemMeasurementDescr") = Trim(arrDetails(1))
                    ndrDetails("SampleSizeID") = Trim(arrDetails(2))
                    ndrDetails("SampleSizeIDValue") = Val(arrDetails(3))
                    ndrDetails("Finding") = Trim(arrDetails(4))
                    ndrDetails("InspectionResultID") = Trim(arrDetails(5))
                    ndrDetails("recEnable") = Val(arrDetails(6))
                    ndrDetails("recDirty") = 1
                    dtItemMeasurement.Rows.Add(ndrDetails)
                Else
                    If Trim(drDetails(0).Item("ItemMeasurementDescr")) <> Trim(arrDetails(1)) _
                            Or Trim(drDetails(0).Item("SampleSizeID")) <> Trim(arrDetails(2)) _
                            Or Val(drDetails(0).Item("SampleSizeIDValue")) <> Val(arrDetails(3)) _
                            Or Trim(drDetails(0).Item("Finding")) <> Trim(arrDetails(4)) _
                            Or Trim(drDetails(0).Item("InspectionResultID")) <> Trim(arrDetails(5)) _
                            Or drDetails(0)("recEnable") <> Val(arrDetails(6)) Then
                        drDetails(0)("ItemMeasurementDescr") = Trim(arrDetails(1))
                        drDetails(0)("SampleSizeID") = Trim(arrDetails(2))
                        drDetails(0)("SampleSizeIDValue") = Val(arrDetails(3))
                        drDetails(0)("Finding") = Trim(arrDetails(4))
                        drDetails(0)("InspectionResultID") = Trim(arrDetails(5))
                        drDetails(0)("recEnable") = Val(arrDetails(6))
                        drDetails(0)("recDirty") = 1
                    End If
                End If
            Next
            ' -----------------------------------------------------------------
        End Sub

        Private Function SaveQRItemDetails_ItemMeasurement(ByRef strQryUpdate As String) As Boolean
            If Not blnItemMeasurement OrElse IsNothing(dtItemMeasurement) Then Return True

            Dim strNewID As String
            ' ------- Query to Save Header Details ----------------------------
            strQryUpdate &= " ItemMeasurement_InspectionResultID = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("ItemMeasurement_InspectionResultID")) = "", "NULL", "'" & Trim(dtQRItemHdr.Rows(0).Item("ItemMeasurement_InspectionResultID")) & "'") & ", " & _
                " ItemMeasurement_Remark = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("ItemMeasurement_Remark")) = "", "NULL", "N'" & Replace(Trim(dtQRItemHdr.Rows(0).Item("ItemMeasurement_Remark")), "'", "''") & "'") & ", "
            ' -----------------------------------------------------------------

            ' ------- Save Item Measurements -------------------------------------
            For intLoop = 0 To dtItemMeasurement.Rows.Count - 1
                strQry = "" : strNewID = ""
                If Val(dtItemMeasurement.Rows(intLoop).Item("recDirty")) > 0 AndAlso Trim(dtItemMeasurement.Rows(intLoop).Item("ItemMeasurementDescr")) <> "" Then
                    If Trim(dtItemMeasurement.Rows(intLoop).Item("pRowID")) = "" Then
                        If Val(dtItemMeasurement.Rows(intLoop).Item("recEnable")) > 0 Then
                            strNewID = CommonFxn.GenerateNewID("QRPOItemDtl_ItemMeasurement")
                            strQry = " INSERT INTO QRPOItemDtl_ItemMeasurement (pRowID, LocID, QRHdrID, QRPOItemHdrID, " & _
                                "       ItemMeasurementDescr, SampleSizeID, SampleSizeValue, Finding, InspectionResultID, recEnable, recAddDt, recDt, recUser)  " & _
                                " VALUES('" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                                " '" & strQRHdrID & "', '" & strQRPOItemHdrID & "',  " & _
                                " " & IIf(Trim(dtItemMeasurement.Rows(intLoop).Item("ItemMeasurementDescr")) = "", "NULL", "'" & Replace(Trim(dtItemMeasurement.Rows(intLoop).Item("ItemMeasurementDescr")), "'", "''") & "'") & ",  " & _
                                " " & IIf(Trim(dtItemMeasurement.Rows(intLoop).Item("SampleSizeID")) = "", "NULL", "'" & Trim(dtItemMeasurement.Rows(intLoop).Item("SampleSizeID")) & "'") & ",  " & _
                                " " & IIf(Val(dtItemMeasurement.Rows(intLoop).Item("SampleSizeIDValue")) <= 0, "NULL", Val(dtItemMeasurement.Rows(intLoop).Item("SampleSizeIDValue"))) & ",  " & _
                                " " & IIf(Trim(dtItemMeasurement.Rows(intLoop).Item("Finding")) = "", "NULL", "'" & Replace(Trim(dtItemMeasurement.Rows(intLoop).Item("Finding")), "'", "''") & "'") & ",  " & _
                                " " & IIf(Trim(dtItemMeasurement.Rows(intLoop).Item("InspectionResultID")) = "", "NULL", "'" & Trim(dtItemMeasurement.Rows(intLoop).Item("InspectionResultID")) & "'") & ",  " & _
                                " 1, getDate(), getdate(),'" & CommonFxn.User.ID & "')"
                        End If
                    Else
                        strNewID = Trim(dtItemMeasurement.Rows(intLoop).Item("pRowID"))
                        If Val(dtItemMeasurement.Rows(intLoop).Item("recEnable")) > 0 Then
                            strQry = " UPDATE QRPOItemDtl_ItemMeasurement SET " & _
                                "   ItemMeasurementDescr = " & IIf(Trim(dtItemMeasurement.Rows(intLoop).Item("ItemMeasurementDescr")) = "", "NULL", "'" & Replace(Trim(dtItemMeasurement.Rows(intLoop).Item("ItemMeasurementDescr")), "'", "''") & "'") & ",  " & _
                                "   SampleSizeID = " & IIf(Trim(dtItemMeasurement.Rows(intLoop).Item("SampleSizeID")) = "", "NULL", "'" & Trim(dtItemMeasurement.Rows(intLoop).Item("SampleSizeID")) & "'") & ",  " & _
                                "   SampleSizeValue = " & IIf(Val(dtItemMeasurement.Rows(intLoop).Item("SampleSizeIDValue")) <= 0, "NULL", Val(dtItemMeasurement.Rows(intLoop).Item("SampleSizeIDValue"))) & ",  " & _
                                "   Finding = " & IIf(Trim(dtItemMeasurement.Rows(intLoop).Item("Finding")) = "", "NULL", "'" & Replace(Trim(dtItemMeasurement.Rows(intLoop).Item("Finding")), "'", "''") & "'") & ",  " & _
                                "   InspectionResultID = " & IIf(Trim(dtItemMeasurement.Rows(intLoop).Item("InspectionResultID")) = "", "NULL", "'" & Trim(dtItemMeasurement.Rows(intLoop).Item("InspectionResultID")) & "'") & ",  " & _
                                "   recDt=getdate(), recUser='" & CommonFxn.User.ID & "'  " & _
                                " WHERE pRowID = '" & strNewID & "' "
                        Else
                            strQry = " DELETE QRPOItemDtl_ItemMeasurement WHERE pRowID = '" & strNewID & "' "
                        End If
                    End If
                    If Trim(strQry) <> "" Then If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                End If
            Next
            ' -----------------------------------------------------------------
            Return True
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
            strSomeScript &= "InspectionReportEntry_ItemMeasurement_setVars(" & intMode & ", " & CommonFxn.User.ScreenType & ", '" & Trim(sDefaultSampleSize) & "', " & IIf(blnSampleSizeCode, 1, 0) & ", SampleSizeIDArray, InspectionResultArray," & c1WinControl1.ClientID & ",0);" & vbNewLine

            strSomeScript &= "FillComboFromArray('cboItemMeasurement_InspectionResultID', InspectionResultArray, 'hdItemMeasurement_InspectionResultID'); " & vbNewLine
            ' ---------------------------------------------------------------------------------------------
            'Dim c1win As New C1.Web.UI.Controls.C1Window.C1Window
            'c1win.ContentTemplate
            ' ---------- Display Rows ---------------------------------------------------------------------
            If blnItemMeasurement AndAlso Not IsNothing(dtItemMeasurement) AndAlso dtItemMeasurement.Rows.Count > 0 Then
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

        Private Sub GetQRItemDetails_ItemMeasurement_Offline()
            If Not blnItemMeasurement OrElse IsNothing(dtItemMeasurement) Then Return

            Dim drDetails(), ndrDetails As DataRow
            Dim arrDetails(), arrRowDetail() As String
            Dim intCount As Integer

            ' ------- GET Header Details --------------------------------------
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "ItemMeasurement_InspectionResultID", Trim(Request("hdItemMeasurement_InspectionResultID")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "ItemMeasurement_Remark", Trim(Request("txtItemMeasurement_Remark")), False)
            ' -----------------------------------------------------------------

            ' ------- GET Measurement Chart -----------------------------------
            arrRowDetail = Split(Request("hdInspectionReportEntry_ItemMeasurement_Save"), "~")
            If IsNothing(arrRowDetail) Then Exit Sub
            Try


                For intCount = 0 To arrRowDetail.Length - 1
                    arrDetails = Split(arrRowDetail(intCount), "|")
                    If arrDetails.Length < 7 Then ReDim Preserve arrDetails(6)
                    drDetails = dtItemMeasurement.Select("pRowId = '" & Trim(arrDetails(0)) & "'")

                    If drDetails.Length < 1 Then
                        ndrDetails = dtItemMeasurement.NewRow()
                        ndrDetails("pRowID") = ""
                        ndrDetails("ItemMeasurementDescr") = Trim(arrDetails(1))
                        ndrDetails("SampleSizeID") = Trim(arrDetails(2))
                        ndrDetails("SampleSizeIDValue") = Val(arrDetails(3))
                        ndrDetails("Finding") = Trim(arrDetails(4))
                        ndrDetails("InspectionResultID") = Trim(arrDetails(5))
                        ndrDetails("recEnable") = Val(arrDetails(6))
                        ndrDetails("Dim_Height") = Val(arrDetails(7))
                        ndrDetails("Dim_Width") = Val(arrDetails(8))
                        ndrDetails("Dim_Length") = Val(arrDetails(9))
                        ndrDetails("Tolerance_Range") = Trim(arrDetails(10))
                        ndrDetails("recDirty") = 1
                        dtItemMeasurement.Rows.Add(ndrDetails)
                    Else
                        If Trim(drDetails(0).Item("ItemMeasurementDescr")) <> Trim(arrDetails(1)) _
                                Or Trim(drDetails(0).Item("SampleSizeID")) <> Trim(arrDetails(2)) _
                                Or Val(drDetails(0).Item("SampleSizeIDValue")) <> Val(arrDetails(3)) _
                                Or Trim(drDetails(0).Item("Finding")) <> Trim(arrDetails(4)) _
                                Or Trim(drDetails(0).Item("InspectionResultID")) <> Trim(arrDetails(5)) _
                                Or Val(drDetails(0).Item("Dim_Height")) <> Val(arrDetails(7)) _
                                Or Val(drDetails(0).Item("Dim_Width")) <> Val(arrDetails(8)) _
                                Or Val(drDetails(0).Item("Dim_Length")) <> Val(arrDetails(9)) _
                                Or Trim(drDetails(0).Item("Tolerance_Range")) <> Trim(arrDetails(10)) _
                                Or drDetails(0)("recEnable") <> Val(arrDetails(6)) Then
                            drDetails(0)("ItemMeasurementDescr") = Trim(arrDetails(1))
                            drDetails(0)("SampleSizeID") = Trim(arrDetails(2))
                            drDetails(0)("SampleSizeIDValue") = Val(arrDetails(3))
                            drDetails(0)("Finding") = Trim(arrDetails(4))
                            drDetails(0)("InspectionResultID") = Trim(arrDetails(5))
                            drDetails(0)("recEnable") = Val(arrDetails(6))
                            drDetails(0)("Dim_Height") = Val(arrDetails(7))
                            drDetails(0)("Dim_Width") = Val(arrDetails(8))
                            drDetails(0)("Dim_Length") = Val(arrDetails(9))
                            drDetails(0)("Tolerance_Range") = Trim(arrDetails(10))
                            drDetails(0)("recDirty") = 1
                        End If
                    End If
                Next
            Catch ex As Exception

            End Try
            ' -----------------------------------------------------------------
        End Sub

        Private Function SaveQRItemDetails_ItemMeasurement_Offline(ByRef strQryUpdate As String) As Boolean
            If Not blnItemMeasurement OrElse IsNothing(dtItemMeasurement) Then Return True

            Dim strNewID As String
            ' ------- Query to Save Header Details ----------------------------
            strQryUpdate &= " ItemMeasurement_InspectionResultID = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("ItemMeasurement_InspectionResultID")) = "", "NULL", "'" & Trim(dtQRItemHdr.Rows(0).Item("ItemMeasurement_InspectionResultID")) & "'") & ", " & _
                " ItemMeasurement_Remark = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("ItemMeasurement_Remark")) = "", "NULL", "N'" & Replace(Trim(dtQRItemHdr.Rows(0).Item("ItemMeasurement_Remark")), "'", "''") & "'") & ", "
            ' -----------------------------------------------------------------

            ' ------- Save Item Measurements -------------------------------------
            For intLoop = 0 To dtItemMeasurement.Rows.Count - 1
                strQry = "" : strNewID = ""
                If Val(dtItemMeasurement.Rows(intLoop).Item("recDirty")) > 0 AndAlso Trim(dtItemMeasurement.Rows(intLoop).Item("ItemMeasurementDescr")) <> "" Then
                    If Trim(dtItemMeasurement.Rows(intLoop).Item("pRowID")) = "" Then
                        If Val(dtItemMeasurement.Rows(intLoop).Item("recEnable")) > 0 Then
                            strNewID = CommonFxn.GenerateNewID("QRPOItemDtl_ItemMeasurement")
                            strQry = " INSERT INTO QRPOItemDtl_ItemMeasurement (pRowID, LocID, QRHdrID, QRPOItemHdrID, " & _
                                "       ItemMeasurementDescr, SampleSizeID, SampleSizeValue, Finding, InspectionResultID, recEnable, recAddDt, recDt, recUser, " & _
                                " Dim_Height,Dim_Width,Dim_Length,Tolerance_Range )  " & _
                                " VALUES('" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                                " '" & strQRHdrID & "', '" & strQRPOItemHdrID & "',  " & _
                                " " & IIf(Trim(dtItemMeasurement.Rows(intLoop).Item("ItemMeasurementDescr")) = "", "NULL", "'" & Replace(Trim(dtItemMeasurement.Rows(intLoop).Item("ItemMeasurementDescr")), "'", "''") & "'") & ",  " & _
                                " " & IIf(Trim(dtItemMeasurement.Rows(intLoop).Item("SampleSizeID")) = "", "NULL", "'" & Trim(dtItemMeasurement.Rows(intLoop).Item("SampleSizeID")) & "'") & ",  " & _
                                " " & IIf(Val(dtItemMeasurement.Rows(intLoop).Item("SampleSizeIDValue")) <= 0, "NULL", Val(dtItemMeasurement.Rows(intLoop).Item("SampleSizeIDValue"))) & ",  " & _
                                " " & IIf(Trim(dtItemMeasurement.Rows(intLoop).Item("Finding")) = "", "NULL", "'" & Replace(Trim(dtItemMeasurement.Rows(intLoop).Item("Finding")), "'", "''") & "'") & ",  " & _
                                " " & IIf(Trim(dtItemMeasurement.Rows(intLoop).Item("InspectionResultID")) = "", "NULL", "'" & Trim(dtItemMeasurement.Rows(intLoop).Item("InspectionResultID")) & "'") & ",  " & _
                                " 1, getDate(), getdate(),'" & CommonFxn.User.ID & "'," & _
                                " " & IIf(Val(dtItemMeasurement.Rows(intLoop).Item("Dim_Height")) <= 0, "NULL", Val(dtItemMeasurement.Rows(intLoop).Item("Dim_Height"))) & ",  " & _
                                " " & IIf(Val(dtItemMeasurement.Rows(intLoop).Item("Dim_Width")) <= 0, "NULL", Val(dtItemMeasurement.Rows(intLoop).Item("Dim_Width"))) & ",  " & _
                                " " & IIf(Val(dtItemMeasurement.Rows(intLoop).Item("Dim_Length")) <= 0, "NULL", Val(dtItemMeasurement.Rows(intLoop).Item("Dim_Length"))) & ",  " & _
                                " " & IIf(Trim(dtItemMeasurement.Rows(intLoop).Item("Tolerance_Range")) = "", "NULL", "'" & Replace(Trim(dtItemMeasurement.Rows(intLoop).Item("Tolerance_Range")), "'", "''") & "'") & _
                                " )"
                        End If
                    Else
                        strNewID = Trim(dtItemMeasurement.Rows(intLoop).Item("pRowID"))
                        If Val(dtItemMeasurement.Rows(intLoop).Item("recEnable")) > 0 Then
                            strQry = " UPDATE QRPOItemDtl_ItemMeasurement SET " & _
                                "   ItemMeasurementDescr = " & IIf(Trim(dtItemMeasurement.Rows(intLoop).Item("ItemMeasurementDescr")) = "", "NULL", "'" & Replace(Trim(dtItemMeasurement.Rows(intLoop).Item("ItemMeasurementDescr")), "'", "''") & "'") & ",  " & _
                                "   SampleSizeID = " & IIf(Trim(dtItemMeasurement.Rows(intLoop).Item("SampleSizeID")) = "", "NULL", "'" & Trim(dtItemMeasurement.Rows(intLoop).Item("SampleSizeID")) & "'") & ",  " & _
                                "   SampleSizeValue = " & IIf(Val(dtItemMeasurement.Rows(intLoop).Item("SampleSizeIDValue")) <= 0, "NULL", Val(dtItemMeasurement.Rows(intLoop).Item("SampleSizeIDValue"))) & ",  " & _
                                "   Finding = " & IIf(Trim(dtItemMeasurement.Rows(intLoop).Item("Finding")) = "", "NULL", "'" & Replace(Trim(dtItemMeasurement.Rows(intLoop).Item("Finding")), "'", "''") & "'") & ",  " & _
                                "   InspectionResultID = " & IIf(Trim(dtItemMeasurement.Rows(intLoop).Item("InspectionResultID")) = "", "NULL", "'" & Trim(dtItemMeasurement.Rows(intLoop).Item("InspectionResultID")) & "'") & ",  " & _
                                "   recDt=getdate(), recUser='" & CommonFxn.User.ID & "',  " & _
                                "   Dim_Height = " & IIf(Val(dtItemMeasurement.Rows(intLoop).Item("Dim_Height")) <= 0, "NULL", Val(dtItemMeasurement.Rows(intLoop).Item("Dim_Height"))) & ",  " & _
                                "   Dim_Width = " & IIf(Val(dtItemMeasurement.Rows(intLoop).Item("Dim_Width")) <= 0, "NULL", Val(dtItemMeasurement.Rows(intLoop).Item("Dim_Width"))) & ",  " & _
                                "   Dim_Length= " & IIf(Val(dtItemMeasurement.Rows(intLoop).Item("Dim_Length")) <= 0, "NULL", Val(dtItemMeasurement.Rows(intLoop).Item("Dim_Length"))) & ",  " & _
                                "   Tolerance_Range = " & IIf(Trim(dtItemMeasurement.Rows(intLoop).Item("Tolerance_Range")) = "", "NULL", "'" & Replace(Trim(dtItemMeasurement.Rows(intLoop).Item("Tolerance_Range")), "'", "''") & "'") & _
                                " WHERE pRowID = '" & strNewID & "' "
                        Else
                            strQry = " DELETE QRPOItemDtl_ItemMeasurement WHERE pRowID = '" & strNewID & "' " & _
                                " Delete QRFindings Where ItemMeasurementRowID = '" & strNewID & "' "
                        End If
                    End If
                    If Trim(strQry) <> "" Then If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                End If
            Next
            ' -----------------------------------------------------------------
            Return True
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

            ' ---------- Heading Row 1 --------------------------------------------------------------------
            strSomeScript &= "<tr  style='height:25px'>"
            strSomeScript &= "<td valign='middle' align='right' colspan='4' class=' Bold'>"

            strSomeScript &= "<input type='button' id='btnFindingsSave' name='btnFindingsSave' value='Save' class='InputButtonBorder XXSmall' " & _
                " style='WIDTH: 60px; HEIGHT: 20px' onclick='javascript:InspectionReportEntry_Findings_Save(" & Chr(34) & strSampleSizeID & Chr(34) & "," & Chr(34) & strSampleSizeValue & Chr(34) & "," & Chr(34) & strItemMeasureRowID & Chr(34) & "," & dHeight.ToString() & "," & dWidth & "," & dLength & "," & Chr(34) & Trim(ItemMeasurementDescr) & Chr(34) & "," & iRow & ");' />&nbsp;"
            strSomeScript &= "<input type='hidden' id='hdInspectionReportEntry_Findings_Save' name='hdInspectionReportEntry_Findings_Save' />"
            strSomeScript &= "</td>"
            strSomeScript &= "</td>"
            strSomeScript &= "</tr>"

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
                        "name='txtFindingsLength_" & i & "' onblur='checkNumeric(this,0)' value='" & Format(ds.Tables(0).Rows(i).Item("New_Length"), "0.00") & "' class='InputNoBorder questext2' style='width:70%; " & IIf(Trim(ds.Tables(0).Rows(i).Item("New_Length")) <> Trim(ds.Tables(0).Rows(i).Item("Old_Length")), "color:red;", "") & " text-align:center;' />"
                    strSomeScript &= "&nbsp;</td>"

                    strSomeScript &= "<td width = '30%' align='center' nowrap class='BorderLeftSilver BorderBottomSilver'>&nbsp;"
                    strSomeScript &= "<input type='text' id='txtFindingsHeight_" & i & "' " & _
                        "name='txtFindingsHeight_" & i & "' onblur='checkNumeric(this,0)' value='" & Format(ds.Tables(0).Rows(i).Item("New_Height"), "0.00") & "' class='InputNoBorder questext2' style='width:70%; " & IIf(Trim(ds.Tables(0).Rows(i).Item("New_Height")) <> Trim(ds.Tables(0).Rows(i).Item("Old_Height")), "color:red;", "") & " text-align:center;' />"
                    strSomeScript &= "&nbsp;</td>"

                    strSomeScript &= "<td width = '30%' align='center' nowrap class='BorderLeftSilver BorderRightSilver BorderBottomSilver'>&nbsp;"
                    strSomeScript &= "<input type='text' id='txtFindingsWidth_" & i & "' " & _
                        "name='txtFindingsWidth_" & i & "' onblur='checkNumeric(this,0)' value='" & Format(ds.Tables(0).Rows(i).Item("New_Width"), "0.00") & "' class='InputNoBorder questext2' style='width:70%; " & IIf(Trim(ds.Tables(0).Rows(i).Item("New_Width")) <> Trim(ds.Tables(0).Rows(i).Item("Old_Width")), "color:red;", "") & " text-align:center;' />"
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
                        "name='txtFindingsLength_" & j & "' onblur='checkNumeric(this,0)' value='" & Format(dLength, "0.00") & "' class='InputNoBorder questext2' style='width:70%; text-align:center;' />"
                    strSomeScript &= "&nbsp;</td>"

                    strSomeScript &= "<td width = '30%' align='center' nowrap class='BorderLeftSilver BorderBottomSilver'>&nbsp;"
                    strSomeScript &= "<input type='text' id='txtFindingsHeight_" & j & "' " & _
                        "name='txtFindingsHeight_" & j & "' onblur='checkNumeric(this,0)' value='" & Format(dHeight, "0.00") & "' class='InputNoBorder questext2' style='width:70%; text-align:center;' />"
                    strSomeScript &= "&nbsp;</td>"

                    strSomeScript &= "<td width = '30%' align='center' nowrap class='BorderLeftSilver BorderRightSilver BorderBottomSilver'>&nbsp;"
                    strSomeScript &= "<input type='text' id='txtFindingsWidth_" & j & "' " & _
                        "name='txtFindingsWidth_" & j & "' onblur='checkNumeric(this,0)' value='" & Format(dWidth, "0.00") & "' class='InputNoBorder questext2' style='width:70%; text-align:center;' />"
                    strSomeScript &= "&nbsp;</td>"
                    strSomeScript &= "</tr>"
                Next
            End If
            ' ---------------------------------------------------------------------------------------------
            strSomeScript &= "</table>"

            Return strSomeScript
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SaveFindings(ByVal sText As String, ByVal strSampleSizeID As String, ByVal strSampleSizeValue As String, ByVal strItemMeasureRowID As String, ByVal sVal As String, ByVal iRow As String) As String
            Dim CommonFxn As CommonLayer.Common
            Dim ds As DataSet
            Dim strQry, strNewID, sVal1(), sVal2(), sValDetail() As String
            sVal1 = sVal.Split("~")
            sVal2 = sText.Split("~")

            CommonFxn = Session("CommonFxn")

            strQry = " Select fnd.pRowID, fnd.QRHdrID, fnd.QRPOItemHdrID, ISNULL(msm.ItemID,'') AS ItemID, ISNULL(msm.ItemMeasurementDescr,'') AS Descr, msm.SampleSizeID, " & _
                   " fnd.ChangeCount, fnd.Old_Height, fnd.Old_Width, fnd.Old_Length, fnd.New_Height, fnd.New_Width, fnd.New_Length, " & _
                   " ISNULL(fnd.ItemMeasurementRowID,'') AS ItemMeasurementRowID " & _
                   " From QRFindings fnd " & _
                   " Right Join QRPOItemDtl_ItemMeasurement msm On msm.pRowID = fnd.ItemMeasurementRowID " & _
                   " Where msm.pRowID = '" & strItemMeasureRowID & "'"
            ds = CommonFxn.GetData(strQry)
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then Return "Error! DB Connectivity failed."

            Try

                If ds.Tables(0).Rows(0).Item("SampleSizeID") <> Trim(strSampleSizeID) Then ' Delete all garbage QRFindings
                    strQry = "Delete From QRFindings WHERE ItemMeasurementRowID = '" & strItemMeasureRowID & "'"
                    CommonFxn.ExecuteQuery(strQry)

                    For i = 0 To sVal2.Length - 1
                        sValDetail = sVal2(i).Split("|")
                        strNewID = CommonFxn.GenerateNewID("QRFindings")
                        strQry = " Insert Into QRFindings (pRowID, LocID, QRHdrID,QRPOItemHdrID,SampleSizeID,New_Height,New_Width,New_Length,ItemMeasurementRowID)" & _
                            " VALUES('" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & sVal1(0) & "','" & sVal1(1) & "'," & _
                            " '" & strSampleSizeID & "', " & _
                            " " & sValDetail(1) & "," & _
                            " " & sValDetail(2) & "," & _
                            " " & sValDetail(3) & "," & _
                            " '" & strItemMeasureRowID & "'" & _
                            " ) "
                        CommonFxn.ExecuteQuery(strQry)
                    Next

                Else
                    If InStr(sVal2(0), "New") Then
                        For i = 0 To sVal2.Length - 1
                            sValDetail = sVal2(i).Split("|")
                            strNewID = CommonFxn.GenerateNewID("QRFindings")
                            strQry = " Insert Into QRFindings (pRowID, LocID, QRHdrID,QRPOItemHdrID,SampleSizeID,New_Height,New_Width,New_Length,ItemMeasurementRowID)" & _
                                " VALUES('" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                                " '" & sVal1(0) & "','" & sVal1(1) & "'," & _
                                " '" & strSampleSizeID & "', " & _
                                " " & sValDetail(1) & "," & _
                                " " & sValDetail(2) & "," & _
                                " " & sValDetail(3) & "," & _
                                " '" & strItemMeasureRowID & "'" & _
                                " ) "
                            CommonFxn.ExecuteQuery(strQry)
                        Next
                    Else
                        For j = 0 To sVal2.Length - 1
                            sValDetail = sVal2(j).Split("|")
                            strQry = " Update QRFindings Set " & _
                                                  " New_Height = " & Val(sValDetail(1)) & ", " & _
                                                  " New_Width = " & Val(sValDetail(2)) & ", " & _
                                                  " New_Length = " & Val(sValDetail(3)) & " " & _
                                                  " Where pRowID = '" & sValDetail(0) & "' "
                            CommonFxn.ExecuteQuery(strQry)
                        Next

                    End If
                End If

                strQry = "Update QRPOItemDtl_ItemMeasurement Set " & _
                    " Tolerance_Range = '" & sVal1(3) & "'," & _
                    " Finding = '" & sVal1(2) & "', " & _
                    " SampleSizeID = '" & strSampleSizeID & "', " & _
                    " Dim_Height = " & sVal1(4) & ", " & _
                    " Dim_Width = " & sVal1(5) & ", " & _
                    " Dim_Length = " & sVal1(6) & " " & _
                    " Where pRowID = '" & strItemMeasureRowID & "'"
                CommonFxn.ExecuteQuery(strQry)

                CommonFxn.ExecuteQuery("Commit Tran")
            Catch ex As Exception
                CommonFxn.ExecuteQuery("Rollback Tran")
                Return "Error! could'n update Findings."
            End Try
            Return "Findings successfully saved."
        End Function

#End Region

#Region " Digital Images "
        Private Sub LoadQRItemDetails_DigitalImage()
            If Not blnDigital Then Return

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
            dtDigitalImage = DataSet.Tables(0)
        End Sub

        Public Sub DisplayQRItemDetails_DigitalImage()
            If Not blnDigital OrElse IsNothing(dtDigitalImage) Then Return
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "QRItemDetails_Digitals")
            Dim iRow, iCol, iNoOfRow, iNoOfCol As Integer
            Dim strRowID, strDefaultImageRowID, strImgPath As String

            ' ----- Identify Defualt Image Row ID -----------------------------
            strDefaultImageRowID = Trim(dtQRItemHdr.Rows(0).Item("DefaultImageRowID"))
            If Trim(strDefaultImageRowID) = "" AndAlso Not IsNothing(dtDigitalImage) AndAlso dtDigitalImage.Rows.Count > 0 Then strDefaultImageRowID = Trim(dtDigitalImage.Rows(0).Item("pRowID"))
            ' -----------------------------------------------------------------
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "QRItemDetails_Digitals")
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
            Response.Write("<td nowrap colspan='6' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='anctblQRItemDetails_Digitals' name='anctblQRItemDetails_Digitals' " & _
                        " href='javascript:ShowTreeByID(" & Chr(34) & "QRItemDetails_Digitals" & Chr(34) & ")' " & _
                        " class='questions Bold SmallCaps'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~261"))
            Response.Write("<input type='hidden' id='hdDigitalImage_Default' name='hdDigitalImage_Default' value='" & strDefaultImageRowID & "' />")
            If Not IsNothing(dtDigitalImage) Then If dtDigitalImage.Rows.Count > 0 Then Response.Write(" [" & Format(dtDigitalImage.Rows.Count, "##,##0") & "]")
            Response.Write("</a>")
            Response.Write("<input type='hidden' id='hdSaveDigitalImage' name='hdSaveDigitalImage' value = '' />")
            Response.Write("</td>")

            ' ----- Save Button -------------------------------------------
            Response.Write("<td nowrap align='right' valign='middle' class='BorderTopSilver BorderRightSilver'>")
            If dtDigitalImage.Rows.Count > 0 Then
                Response.Write("<a class='AncHomePage XXSmall' href='javascript:jsDownloadMultipleFileAsZip()'>Download All As Zip</a>&nbsp;")
                'Response.Write("<a class='AncHomePage XXSmall' href='javascript:jsDownloadMultipleFile()'>Download All Images</a>&nbsp;")
            End If

            If intMode > 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none; float:right;' type='button' value='Save' onclick='javascript:ClickServerSideButton(" & Chr(34) & btnSubmit.ClientID & Chr(34) & ")'/>")
            Response.Write("</td>")
            ' -------------------------------------------------------------
            ' -- Add ------------------------------------------------------
            Response.Write("<td nowrap width='1%' name='exQRItemDetails_Digitals_0' id='exQRItemDetails_Digitals_0' " & _
                        " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' " & _
                        " align='right' valign='middle' class='BorderTopSilver BorderLeftWhite'>&nbsp;")
            If intMode > 0 Then
                Response.Write("<a class='AncHomePage XXSmall' href='javascript:Upload_DigitalImages()'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~01") & "</a>&nbsp;")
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
            Response.Write("<tr name='exQRItemDetails_Digitals_1' id='exQRItemDetails_Digitals_1' " & _
                        " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='10' align='center' class='BorderLeftSilver BorderRightSilver questext2'>")

            iNoOfCol = 4 : intLoop = 0 : iNoOfRow = 0
            If Not IsNothing(dtDigitalImage) Then iNoOfRow = dtDigitalImage.Rows.Count / iNoOfCol
            If iNoOfRow = 0 OrElse (iNoOfRow * iNoOfCol) < dtDigitalImage.Rows.Count Then iNoOfRow += 1
            Response.Write("<table width='100%' cellspacing='0' cellpadding='0' width='100%' border='0' borderColor='silver'>")
            While iRow < iNoOfRow
                iCol = 0 : Response.Write("<tr>")
                Do While iCol < iNoOfCol
                    Response.Write("<td nowrap align='center' valign='top' class='BorderRightSilver BorderTopSilver'>")
                    If Not IsNothing(dtDigitalImage) AndAlso intLoop < dtDigitalImage.Rows.Count Then
                        strRowID = Trim(dtDigitalImage.Rows(intLoop).Item("pRowID"))
                        Response.Write("<table width='100%' border='0' cellpadding='0' cellspacing='0'>")
                        Response.Write("<tr>")

                        '-- Set Default ---------------------------------------------------
                        Response.Write("<td nowrap width='1%' align='right' valign='top' class='BorderTopSilver'>")
                        Response.Write("<Input type='radio' id='rbDigitalImage_Default_" & strRowID & "' name='rbDigitalImage_Default' value = '" & Trim(strRowID) & "' " & _
                            " onclick='javascript:SetRadioLabelByID(" & Chr(34) & "rbDigitalImage_Default" & Chr(34) & "," & Chr(34) & "hdDigitalImage_Default" & Chr(34) & "," & Chr(34) & Trim(strRowID) & Chr(34) & ")' " & _
                            " " & IIf(Trim(strRowID) = Trim(strDefaultImageRowID), " checked ", "") & "  " & _
                            " " & IIf(intMode > 0, " ", " disabled ") & " />")
                        Response.Write("</td>")
                        ' -----------------------------------------------------------------

                        '-- Image Sqn -----------------------------------------------------
                        Response.Write("<td nowrap width='1%' align='center' valign='top' class='BorderTopSilver'>")
                        Response.Write("<span class='questext2 Bold'>[" & FrontObject.FixJSText(dtDigitalImage.Rows(intLoop).Item("ImageSqn")) & "]</span>")
                        Response.Write("</td>")
                        ' -----------------------------------------------------------------

                        '-- Image Symbol --------------------------------------------------
                        Response.Write("<td nowrap width='20%' align='center' valign='top' class='BorderTopSilver'>")
                        Response.Write("<input type='text' id='txtDigitalImage_ImageSymbol_" & intLoop & "' name='txtDigitalImage_ImageSymbol_" & intLoop & "' " & _
                            " value ='" & FrontObject.FixJSText(Trim(dtDigitalImage.Rows(intLoop).Item("ImageSymbol"))) & "' " & _
                            " " & IIf(intMode > 0, "", " readOnly ") & " class='InputBorder questext2 Bold' style='width:98%;text-align:center' />")
                        Response.Write("<input type='hidden' id='hdDigitalImage_RowID_" & intLoop & "' name='hdDigitalImage_RowID_" & intLoop & "' value ='" & Trim(strRowID) & "' /> ")
                        Response.Write("<input type='hidden' id='hdDigitalImage_ImgName_" & intLoop & "' name='hdDigitalImage_ImgName_" & intLoop & "' value ='" & FrontObject.FixJSText(dtDigitalImage.Rows(intLoop).Item("ImgName")) & "' /> ")

                        ' Code to support alternate path of Output and community folder, 
                        ' Added by Mohit on 24 Jun 2015 for Indian Inc -------------------
                        strImgPath = CommonFxn.GetAlternateFilePath(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot, dtDigitalImage.Rows(intLoop).Item("ImagePathID")) & "QRImages\##IMGNAME##"
                        strImgPath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/ImageThumb/frmThumbNail.aspx" _
                            & "?ImageName=" & Replace(strImgPath, "\", "\\")
                        strImgPath &= "&Width=300&Height=300"
                        Response.Write("<input type='hidden' id='hdDigitalImage_ImgPath_" & intLoop & "' name='hdDigitalImage_ImgPath_" & intLoop & "' value ='" & FrontObject.FixJSText(strImgPath) & "' /> ")
                        ' ------------------------------------------------------

                        Response.Write("</td>")
                        ' -----------------------------------------------------------------

                        '-- Title Column --------------------------------------------------
                        Dim strCaption As String = FrontObject.FixJSText(Trim(dtDigitalImage.Rows(intLoop).Item("ImgTitle")))
                        If strCaption = "" Then
                            Select Case intLoop
                                Case "0"
                                    strCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~51~78"))
                                Case "1"
                                    strCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~51~79"))
                                Case "2"
                                    strCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~51~80"))
                                Case "3"
                                    strCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~51~81"))
                                Case "4"
                                    strCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~51~82"))
                                Case "5"
                                    strCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~51~83"))
                                Case Else
                                    strCaption = ""
                            End Select

                        End If
                        Response.Write("<td nowrap width='77%' align='center' valign='top' class='BorderTopSilver'>")
                        'Response.Write("<input type='text' id='txtDigitalImage_ImgTitle_" & intLoop & "' name='txtDigitalImage_ImgTitle_" & intLoop & "' " & _
                        '    " value ='" & strCaption & "' " & _
                        '    " " & IIf(intMode > 0, "", " readOnly ") & " class='InputBorder questext2 Bold' style='width:98%;text-align:center' />")
                        Response.Write("<textarea  id='txtDigitalImage_ImgTitle_" & intLoop & "' name='txtDigitalImage_ImgTitle_" & intLoop & "' " & _
                            " " & IIf(intMode > 0, "", " readOnly ") & " class='InputBorder questext2 Bold' style='width:98%;' cols='150' > " & (Trim(dtDigitalImage.Rows(intLoop).Item("ImgTitle"))) & "</textarea>")
                        Response.Write("</td>")
                        ' -----------------------------------------------------------------

                        ' -- Include CheckBox ---------------------------------------------
                        Response.Write("<td nowrap align='left' valign='top' class='BorderTopSilver'>")
                        If intMode <> 0 Then
                            Response.Write("<input type='checkbox' id='chkDigitalImage_Include_" & intLoop & "' id='chkDigitalImage_Include_" & intLoop & "' " & _
                                " " & IIf(dtDigitalImage.Rows(intLoop).Item("IsSelected") > 0, " checked ", "") & " value='" & Trim(strRowID) & "' />")
                        Else : Response.Write("&nbsp;")
                        End If
                        Response.Write("</td>")
                        ' -----------------------------------------------------------------
                        Response.Write("</tr>")

                        '--- Show Image ---------------------------------------------------
                        Response.Write("<tr>")
                        Response.Write("<td width='100%' colspan='5' align='center' valign='top' class='BorderTopSilver' width='100%'>")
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
            Response.Write("<input type='hidden' id='hdQRItemDetails_Digitals_Length' name='hdQRItemDetails_Digitals_Length' value='2' />")
            Response.Write("</td></tr>")
            Response.Write("</table>")
            ' =======================================================================================

        End Sub

        Private Function BuildJScript_QRItemDetails_DigitalImages() As System.Text.StringBuilder
            If Not blnDigital OrElse IsNothing(dtDigitalImage) Then Return New Text.StringBuilder("")
            Dim scScript As New System.Text.StringBuilder

            Dim strVal1, strVal2 As String
            'strVal1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) & "QRImages\##IMGNAME##"
            'strVal1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/ImageThumb/frmThumbNail.aspx" _
            '    & "?ImageName=" & Replace(strVal1, "\", "\\")
            'strVal1 &= "&Width=180&Height=100"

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

            ' -- Get Object Values to Save ------------------------------------
            scScript.Append("function jsOnSave_DigitalImages() { " & vbNewLine)
            scScript.Append("   var i, iLength = 0, sSaveStr='', jFldSep = '!~|';" & vbNewLine)
            scScript.Append("   iLength = getInteger(GetValueByID('hdImgDigitalImage_Length')); " & vbNewLine)

            scScript.Append("   for(i=0; i < iLength; i++) {" & vbNewLine)
            scScript.Append("       sSaveStr += (IsBlank(sSaveStr) ? '' : '|~!') " & vbNewLine)
            scScript.Append("          + GetValueByID('hdDigitalImage_RowID_' + i) " & vbNewLine)
            scScript.Append("          + jFldSep + GetValueByID('txtDigitalImage_ImgTitle_' + i)" & vbNewLine)
            scScript.Append("          + jFldSep + GetValueByID('txtDigitalImage_ImageSymbol_' + i)" & vbNewLine)
            scScript.Append("          + jFldSep + GetValueByID('chkDigitalImage_Include_' + i , 'nchk');" & vbNewLine)
            scScript.Append("   } // for " & vbNewLine)

            scScript.Append("   SetValueByID('hdSaveDigitalImage', '', sSaveStr); " & vbNewLine)
            scScript.Append("   return true; 	 " & vbNewLine)
            scScript.Append("} " & vbNewLine)
            ' -----------------------------------------------------------------

            ' -- Upload A Image -----------------------------------------------
            scScript.Append("function Upload_DigitalImages(Section, SectionRecordID, Caption) { " & vbNewLine)
            scScript.Append("   if(Section == undefined) Section = '';" & vbNewLine)
            scScript.Append("   if(SectionRecordID == undefined) SectionRecordID = '';" & vbNewLine)
            scScript.Append("   if(Caption == undefined) Caption = '';" & vbNewLine)
            If Not IsNothing(dtQRItemHdr) AndAlso dtQRItemHdr.Rows.Count > 0 Then
                strVal1 = strQRHdrID & "|" & strQRPOItemHdrID & "|" & Trim(dtQRItemHdr.Rows(0).Item("DefaultImageRowID")) & _
                    "' + '|' + Section + '|' + SectionRecordID + '|' + Caption + ' "
                strVal2 = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~544") & "~" & FrontObject.removeZeros(strQRHdrID, 3)
                If Val(dtQRItemHdr.Rows(0).Item("POHdrCount")) < 2 Then
                    strVal2 &= "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~39") & "~" & IIf(Trim(dtQRItemHdr.Rows(0).Item("BuyerPONo")) <> "", Trim(dtQRItemHdr.Rows(0).Item("BuyerPONo")), Trim(dtQRItemHdr.Rows(0).Item("PONo")))
                End If
                If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                    strVal2 &= "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~51") & "~" & IIf(Trim(dtQRItemHdr.Rows(0).Item("CustomerItemRef")) <> "", Trim(dtQRItemHdr.Rows(0).Item("CustomerItemRef")), Trim(dtQRItemHdr.Rows(0).Item("ItemNo")))
                Else
                    strVal2 &= "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~51") & "~" & IIf(Trim(dtQRItemHdr.Rows(0).Item("CustomerItemRef")) <> "", Trim(dtQRItemHdr.Rows(0).Item("CustomerItemRef")), FrontObject.removeZeros(Trim(dtQRItemHdr.Rows(0).Item("ItemNo")), 2))
                End If
                If Trim(dtQRItemHdr.Rows(0).Item("ColorDescrDtl")) <> "" Then strVal2 &= "|" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~645") & "~" & Trim(dtQRItemHdr.Rows(0).Item("ColorDescrDtl"))
                scScript.Append(" jsShowUploadExpress('74', '" & Trim(strVal1) & "', '" & FrontObject.FixURL(strVal2, False) & "','" & strOptionID & "','" & btnSubmit.ClientID & "','left~bottom');" & vbNewLine)
            End If
            ' -----------------------------------------------------------------
            scScript.Append("}" & vbNewLine)
            Return scScript
        End Function

        Private Sub GetQRItemDetails_DigitalImage()
            If Not blnDigital OrElse IsNothing(dtDigitalImage) Then Return
            ' ------- GET Header Details --------------------------------------
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "DefaultImageRowID", Trim(Request("hdDigitalImage_Default")), False)
            ' -----------------------------------------------------------------

            Dim drDetails() As DataRow
            Dim arrDetails(), arrRowDetail() As String
            Dim intCount As Integer

            ' ------- GET Digital Images --------------------------------------
            arrRowDetail = Split(Request("hdSaveDigitalImage"), "|~!")
            If IsNothing(arrRowDetail) Then Exit Sub

            For intCount = 0 To arrRowDetail.Length - 1
                arrDetails = Split(arrRowDetail(intCount), "!~|")
                If arrDetails.Length < 4 Then ReDim Preserve arrDetails(3)
                drDetails = dtDigitalImage.Select("pRowID = '" & Trim(arrDetails(0)) & "'")

                If drDetails.Length > 0 Then
                    If Trim(drDetails(0).Item("ImgTitle")) <> Trim(arrDetails(1)) _
                            Or Trim(drDetails(0).Item("ImageSymbol")) <> Trim(arrDetails(2)) _
                            Or Val(drDetails(0).Item("IsSelected")) <> Val(arrDetails(3)) Then
                        drDetails(0)("ImgTitle") = Trim(arrDetails(1))
                        drDetails(0)("ImageSymbol") = Trim(arrDetails(2))
                        drDetails(0)("IsSelected") = Val(arrDetails(3))
                        drDetails(0)("recDirty") = 1
                    End If
                End If
            Next
            ' -----------------------------------------------------------------
        End Sub

        Private Function SaveQRItemDetails_DigitalImage(ByRef strQryUpdate As String) As Boolean
            If Not blnDigital OrElse IsNothing(dtDigitalImage) Then Return True

            Dim drRow As DataRow()
            ' ------- Query to Save Header Details ----------------------------
            drRow = dtDigitalImage.Select("recDirty > 0 And IsSelected < 1 And pRowID = '" & Trim(dtQRItemHdr.Rows(0).Item("DefaultImageRowID")) & "' ")
            If drRow.Length < 1 Then
                strQryUpdate &= " DefaultImageRowID = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("DefaultImageRowID")) = "", "NULL", "'" & Trim(dtQRItemHdr.Rows(0).Item("DefaultImageRowID")) & "'") & ", "
            End If
            ' -----------------------------------------------------------------

            ' ------- Save On-site Test Description ---------------------------
            For intLoop = 0 To dtDigitalImage.Rows.Count - 1
                strQry = ""
                If Val(dtDigitalImage.Rows(intLoop).Item("recDirty")) > 0 And Trim(dtDigitalImage.Rows(intLoop).Item("pRowID")) <> "" Then
                    If Val(dtDigitalImage.Rows(intLoop).Item("IsSelected")) > 0 Then
                        strQry = " UPDATE QRPOItemDtl_Image SET " & _
                            "   Title = " & IIf(Trim(dtDigitalImage.Rows(intLoop).Item("ImgTitle")) = "", "NULL", "'" & Replace(Trim(dtDigitalImage.Rows(intLoop).Item("ImgTitle")), "'", "''") & "'") & ",  " & _
                            "   ImageSymbol = " & IIf(Trim(dtDigitalImage.Rows(intLoop).Item("ImageSymbol")) = "", "NULL", "'" & Replace(Trim(dtDigitalImage.Rows(intLoop).Item("ImageSymbol")), "'", "''") & "'") & ",  " & _
                            "   recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " WHERE pRowID = '" & Trim(dtDigitalImage.Rows(intLoop).Item("pRowID")) & "' "
                    Else
                        If (Trim(dtQRItemHdr.Rows(0).Item("DefaultImageRowID")) = Trim(dtDigitalImage.Rows(intLoop).Item("pRowID"))) Then
                            strQry = " UPDATE QRPOItemHdr SET DefaultImageRowID = NULL WHERE pRowID = '" & Trim(strQRPOItemHdrID) & "' "
                        End If
                        strQry &= " DELETE QRPOItemDtl_Image WHERE pRowID = '" & Trim(dtDigitalImage.Rows(intLoop).Item("pRowID")) & "'; "

                        If Not IsNothing(QRFitnessFxn.dtQRFitness) AndAlso QRFitnessFxn.dtQRFitness.Rows.Count > 0 Then
                            strQry &= "Update QRPOItemFitnessCheck " & _
                                " Set Digitals = (Select Stuff((Select ',' + Data From (" & _
                                "                                   Select Data From dbo.Split(Digitals,',')" & _
                                "                               )t " & _
                                "                               Where t.Data <> '" & Trim(dtDigitalImage.Rows(intLoop).Item("pRowID")) & "' " & _
                                "                               For XML Path('')),1,1,''))" & _
                                " From QRPOItemFitnessCheck " & _
                                " Where QRPOItemHdrID = '" & strQRPOItemHdrID & "'; "
                        End If

                        If blnWorkmanship Then
                            strQry &= "Update QRAuditBatchDetails " & _
                                " Set Digitals = (Select Stuff((Select ',' + Data From (" & _
                                "                                   Select Data From dbo.Split(Digitals,',')" & _
                                "                               )t " & _
                                "                               Where t.Data <> '" & Trim(dtDigitalImage.Rows(intLoop).Item("pRowID")) & "' " & _
                                "                               For XML Path('')),1,1,''))" & _
                                " From QRAuditBatchDetails " & _
                                " Where QRPOItemHdrID = '" & strQRPOItemHdrID & "'; "
                        End If

                        If blnItemMeasurement Then
                            strQry &= "Update QRPOItemDtl_ItemMeasurement " & _
                                " Set Digitals = (Select Stuff((Select ',' + Data From (" & _
                                "                                   Select Data From dbo.Split(Digitals,',')" & _
                                "                               )t " & _
                                "                               Where t.Data <> '" & Trim(dtDigitalImage.Rows(intLoop).Item("pRowID")) & "' " & _
                                "                               For XML Path('')),1,1,''))" & _
                                " From QRPOItemDtl_ItemMeasurement " & _
                                " Where QRPOItemHdrID = '" & strQRPOItemHdrID & "'; "
                        End If

                        If Not IsNothing(QRParamFxn.dtQRParam) AndAlso QRParamFxn.dtQRParam.Rows.Count > 0 Then
                            strQry &= "Update QRQualiltyParameterFields " & _
                                " Set Digitals = (Select Stuff((Select ',' + Data From (" & _
                                "                                   Select Data From dbo.Split(Digitals,',')" & _
                                "                               )t " & _
                                "                               Where t.Data <> '" & Trim(dtDigitalImage.Rows(intLoop).Item("pRowID")) & "' " & _
                                "                               For XML Path('')),1,1,''))" & _
                                " From QRQualiltyParameterFields " & _
                                " Where QRPOItemHdrID = '" & strQRPOItemHdrID & "'; "
                        End If
                    End If
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                End If
            Next
            ' -----------------------------------------------------------------
            Return True
        End Function
#End Region

#Region " Enclosure "
        Private Sub LoadQRItemDetails_Enclosure()
            If Not blnEnclosure Then Exit Sub
            Dim strView As String

            ' ===== Enclosures ============================================================================

            ' ----- PO Item ----------------------------------------------------
            strView = " SELECT e1.ContextType, 5 As SeqNo, e1.ContextID, 'Item' As ContextDs, " & _
                "   '' As ContextDs1, " & _
                "   ContextDs2 = (CASE WHEN ISNULL(ItemMst.IntroCode,'') <> '' Then ISNULL(ItemMst.IntroCode,'') Else ISNULL(ItemMst.ItemNo,'') END), ContextDs2a = ISNULL(genClr.MainDescr,''), '' As ContextDs3, " & _
                "   ISNULL(e1.EnclType,'') as EnclType, ISNULL(sys.SubDescr,'') as EnclFileType, " & _
                "   e1.pRowID As EnclRowID, ISNULL(e1.Title,'') As Title, ISNULL(e1.ImageName,'') As ImageName, " & _
                "   ISNULL((Select Top 1 ft.FileIcon From FileTypes ft Where ft.FileExtn = Upper(e1.ImageExtn)),'') As FileIcon, " & _
                "   ISNULL(e1.ImagePathID,'') As ImagePathID, ISNULL(e1.IsRead,0) As IsRead " & _
                " FROM QRPOItemDtl QRItem " & _
                " INNER JOIN POItemDtl on POItemDtl.pRowID = QRItem.POItemDtlRowID " & _
                " INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.PoItemHdrID   " & _
                " INNER JOIN POHdr on POHdr.pRowID = POItemHdr.POID " & _
                " INNER JOIN ItemMst on ItemMst.pRowID = POItemDtl.ItemID " & _
                " INNER JOIN Enclosures e1 on e1.ContextType='11' AND e1.ContextID = ItemMst.pRowID And numVal1 > 0 " & _
                " LEFT JOIN sysData22 sys on sys.GenID ='11' and sys.MainID = e1.ContextType And sys.SubID = e1.EnclType " & _
                " LEFT JOIN GenMst genClr On genClr.pGenRowID = POItemDtl.ColorID And genClr.GenID = '010' " & _
                " WHERE QRItem.QRPOItemHdrID = '" & Trim(strQRPOItemHdrID) & "' "
            ' ------------------------------------------------------------------

            ' ----- PO TnA -----------------------------------------------------
            strView &= "        UNION       " & _
                " SELECT e1.ContextType, 3 As SeqNo, e1.ContextID, 'T n A' As ContextDs, " & _
                "   ContextDs1 = (CASE WHEN ISNULL(POHdr.BuyerPONo,'') <> '' Then ISNULL(POHdr.BuyerPONo,'') Else ISNULL(POHdr.IIPONo,'') END), " & _
                "   ContextDs2 = (CASE WHEN ISNULL(POItemHdr.CustomerItemRef,'') <> '' Then ISNULL(POItemHdr.CustomerItemRef,'') Else ISNULL(POItemHdr.ItemSet,'') END), " & _
                "   ContextDs2a = ISNULL(genClr.MainDescr,''), " & _
                "   ContextDs3 = ISNULL(gd.MainDescr,'['+ISNULL(sysAct.MainDescr,'')+']'), " & _
                "   ISNULL(e1.EnclType,'') as EnclType, ISNULL(sys.SubDescr,'') as EnclFileType, " & _
                "   e1.pRowID As EnclRowID, ISNULL(e1.Title,'') As Title, ISNULL(e1.ImageName,'') As ImageName, " & _
                "   ISNULL((Select Top 1 ft.FileIcon From FileTypes ft Where ft.FileExtn = Upper(e1.ImageExtn)),'') As FileIcon, " & _
                "   ISNULL(e1.ImagePathID,'') As ImagePathID, ISNULL(e1.IsRead,0) As IsRead " & _
                " FROM QRPOItemDtl QRItem " & _
                " INNER JOIN POItemDtl on POItemDtl.pRowID = QRItem.POItemDtlRowID " & _
                " INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.PoItemHdrID   " & _
                " INNER JOIN POHdr on POHdr.pRowID = POItemHdr.POID    " & _
                " INNER JOIN POTnA on POTnA.POItemDtlRowID = QRItem.POItemDtlRowID " & _
                " INNER JOIN Enclosures e1 on e1.ContextType='41' AND e1.ContextID = POTnA.pRowID " & _
                " INNER JOIN GenMst gd on gd.GenID = '045' And gd.pGenRowID = POTnA.ActivityID  " & _
                " LEFT JOIN sysData22 sysAct on sysAct.GenID = '03' And sysAct.MainID = POTnA.ItemType  " & _
                " LEFT JOIN sysData22 sys on sys.GenID ='11' and sys.MainID = e1.ContextType And sys.SubID = e1.EnclType " & _
                " LEFT JOIN GenMst genClr On genClr.pGenRowID = POItemDtl.ColorID And genClr.GenID = '010' " & _
                " WHERE QRItem.QRPOItemHdrID  = '" & Trim(strQRPOItemHdrID) & "' "
            ' ------------------------------------------------------------------

            ' ----- PO Item ----------------------------------------------------
            strView &= "        UNION       " & _
                " SELECT e1.ContextType, 2 As SeqNo, e1.ContextID, 'PO Item' As ContextDs, " & _
                "   ContextDs1 = (CASE WHEN ISNULL(POHdr.BuyerPONo,'') <> '' Then ISNULL(POHdr.BuyerPONo,'') Else ISNULL(POHdr.IIPONo,'') END), " & _
                "   ContextDs2 = (CASE WHEN ISNULL(POItemHdr.CustomerItemRef,'') <> '' Then ISNULL(POItemHdr.CustomerItemRef,'') Else ISNULL(POItemHdr.ItemSet,'') END), " & _
                "   ContextDs2a = ISNULL(genClr.MainDescr,''), " & _
                "   '' As ContextDs3, " & _
                "   ISNULL(e1.EnclType,'') as EnclType, ISNULL(sys.SubDescr,'') as EnclFileType, " & _
                "   e1.pRowID As EnclRowID, ISNULL(e1.Title,'') As Title, ISNULL(e1.ImageName,'') As ImageName, " & _
                "   ISNULL((Select Top 1 ft.FileIcon From FileTypes ft Where ft.FileExtn = Upper(e1.ImageExtn)),'') As FileIcon, " & _
                "   ISNULL(e1.ImagePathID,'') As ImagePathID, ISNULL(e1.IsRead,0) As IsRead " & _
                " FROM QRPOItemDtl QRItem " & _
                " INNER JOIN POItemDtl on POItemDtl.pRowID = QRItem.POItemDtlRowID " & _
                " INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.PoItemHdrID   " & _
                " INNER JOIN POHdr on POHdr.pRowID = POItemHdr.POID    " & _
                " INNER JOIN Enclosures e1 on e1.ContextType='52' AND e1.ContextID = POItemHdr.pRowID " & _
                " LEFT JOIN sysData22 sys on sys.GenID ='11' and sys.MainID = e1.ContextType And sys.SubID = e1.EnclType " & _
                " LEFT JOIN GenMst genClr On genClr.pGenRowID = POItemDtl.ColorID And genClr.GenID = '010' " & _
                " WHERE QRItem.QRPOItemHdrID = '" & Trim(strQRPOItemHdrID) & "' "
            ' ------------------------------------------------------------------

            ' ----- PO Header --------------------------------------------------
            strView &= "        UNION       " & _
                " SELECT e1.ContextType, 1 As SeqNo, e1.ContextID, 'PO' As ContextDs, " & _
                "   ContextDs1 = (CASE WHEN ISNULL(POHdr.BuyerPONo,'') <> '' Then ISNULL(POHdr.BuyerPONo,'') Else ISNULL(POHdr.IIPONo,'') END), " & _
                "   '' As ContextDs2, '' As ContextDs2a, '' As ContextDs3, " & _
                "   ISNULL(e1.EnclType,'') as EnclType, ISNULL(sys.SubDescr,'') as EnclFileType, " & _
                "   e1.pRowID As EnclRowID, ISNULL(e1.Title,'') As Title, ISNULL(e1.ImageName,'') As ImageName, " & _
                "   ISNULL((Select Top 1 ft.FileIcon From FileTypes ft Where ft.FileExtn = Upper(e1.ImageExtn)),'') As FileIcon, " & _
                "   ISNULL(e1.ImagePathID,'') As ImagePathID, ISNULL(e1.IsRead,0) As IsRead " & _
                " FROM QRPOItemDtl QRItem " & _
                " INNER JOIN POItemDtl on POItemDtl.pRowID = QRItem.POItemDtlRowID " & _
                " INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.PoItemHdrID   " & _
                " INNER JOIN POHdr on POHdr.pRowID = POItemHdr.POID    " & _
                " INNER JOIN Enclosures e1 on e1.ContextType='51' AND e1.ContextID = POHdr.pRowID " & _
                " LEFT JOIN sysData22 sys on sys.GenID ='11' and sys.MainID = e1.ContextType And sys.SubID = e1.EnclType " & _
                " WHERE QRItem.QRPOItemHdrID = '" & Trim(strQRPOItemHdrID) & "' "
            ' ------------------------------------------------------------------

            If CommonFxn.GetOption("301025000") Then
                ' ----- PO Customer --------------------------------------------------
                strView &= "        UNION       " & _
                    " SELECT e1.ContextType, 0 As SeqNo, e1.ContextID, 'Customer' As ContextDs, " & _
                    "   '' As ContextDs1, '' As ContextDs2, '' As ContextDs2a, '' As ContextDs3, " & _
                    "   ISNULL(e1.EnclType,'') as EnclType, ISNULL(sys.SubDescr,'') as EnclFileType, " & _
                    "   e1.pRowID As EnclRowID, ISNULL(e1.Title,'') As Title, ISNULL(e1.ImageName,'') As ImageName, " & _
                    "   ISNULL((Select Top 1 ft.FileIcon From FileTypes ft Where ft.FileExtn = Upper(e1.ImageExtn)),'') As FileIcon, " & _
                    "   ISNULL(e1.ImagePathID,'') As ImagePathID, ISNULL(e1.IsRead,0) As IsRead " & _
                    " FROM QRFeedBackHdr QRHdr " & _
                    " INNER JOIN AssoHeader cust On cust.pRowID = QRHdr.CustomerID " & _
                    " INNER JOIN Enclosures e1 on e1.ContextType='01' AND e1.ContextID = cust.pRowID And ISNULL(e1.IsPrivate,0) = 0 " & _
                    " LEFT JOIN sysData22 sys on sys.GenID ='11' and sys.MainID = e1.ContextType And sys.SubID = e1.EnclType " & _
                    " WHERE QRHdr.pRowID = '" & Trim(strQRHdrID) & "' "
                ' ------------------------------------------------------------------

                ' ----- PO TnA (Initial) -------------------------------------------
                strView &= "        UNION       " & _
                    " SELECT Distinct e1.ContextType, 4 As SeqNo, e1.ContextID, 'T n A - (Initial)' As ContextDs, " & _
                    "   ContextDs1 = (CASE WHEN ISNULL(POHdr1.BuyerPONo,'') <> '' Then ISNULL(POHdr1.BuyerPONo,'') Else ISNULL(POHdr1.IIPONo,'') END), " & _
                    "   ContextDs2 = (CASE WHEN ISNULL(POItemHdr1.CustomerItemRef,'') <> '' Then ISNULL(POItemHdr1.CustomerItemRef,'') Else ISNULL(POItemHdr1.ItemSet,'') END), " & _
                    "   ContextDs2a = ISNULL(genClr.MainDescr,''), " & _
                    "   ContextDs3 = ISNULL(gd.MainDescr,'['+ISNULL(sysAct.MainDescr,'')+']'), " & _
                    "   ISNULL(e1.EnclType,'') as EnclType, ISNULL(sys.SubDescr,'') as EnclFileType, " & _
                    "   e1.pRowID As EnclRowID, ISNULL(e1.Title,'') As Title, ISNULL(e1.ImageName,'') As ImageName, " & _
                    "   ISNULL((Select Top 1 ft.FileIcon From FileTypes ft Where ft.FileExtn = Upper(e1.ImageExtn)),'') As FileIcon, " & _
                    "   ISNULL(e1.ImagePathID,'') As ImagePathID, ISNULL(e1.IsRead,0) As IsRead " & _
                    " FROM QRPOItemDtl QRItem " & _
                    " INNER JOIN POItemDtl on POItemDtl.pRowID = QRItem.POItemDtlRowID " & _
                    " INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.PoItemHdrID   " & _
                    " INNER JOIN POHdr on POHdr.pRowID = POItemHdr.POID    " & _
                    " INNER JOIN POHdr POHdr1 On POHdr1.CustomerID = POHdr.CustomerID And POHdr1.VendorID = POHdr.VendorID And POHdr1.OrderType = 0 " & _
                    " INNER JOIN POItemHdr POItemHdr1 on POItemHdr1.POID = POHDr1.pRowID And POItemHdr1.ItemID = POItemHdr.ItemID " & _
                    " INNER JOIN POItemDtl dtl1 On dtl1.POItemHDrID = POItemHdr1.pRowID " & _
                    " INNER JOIN POTnA on POTnA.POItemDtlRowID = dtl1.pRowID " & _
                    " INNER JOIN Enclosures e1 on e1.ContextType='41' AND e1.ContextID = POTnA.pRowID " & _
                    " INNER JOIN GenMst gd on gd.GenID = '045' And gd.pGenRowID = POTnA.ActivityID  " & _
                    " LEFT JOIN sysData22 sysAct on sysAct.GenID = '03' And sysAct.MainID = POTnA.ItemType  " & _
                    " LEFT JOIN sysData22 sys on sys.GenID ='11' and sys.MainID = e1.ContextType And sys.SubID = e1.EnclType " & _
                    " LEFT JOIN GenMst genClr On genClr.pGenRowID = POItemDtl.ColorID And genClr.GenID = '010' " & _
                    " WHERE QRItem.QRPOItemHdrID  = '" & Trim(strQRPOItemHdrID) & "' "
                ' ------------------------------------------------------------------
            End If

            ' ----- Finalize Query ---------------------------------------------
            strQry = " SELECT DISTINCT e.ContextType, e.SeqNo, e.ContextID, e.ContextDs, e.ContextDs1, e.ContextDs2, e.ContextDs2a, e.ContextDs3, " & _
                " e.EnclType, e.EnclFileType, e.EnclRowID, e.Title, e.ImageName, e.FileIcon, e.ImagePathID, e.IsRead " & _
                " FROM (" & strView & ") e " & _
                " WHERE 1=1 ORDER BY SeqNo, ContextID, EnclRowID "
            ' ------------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            dtPOEnclosures = DataSet.Tables(0)
            ' =============================================================================================
        End Sub

        Public Sub DisplayQRItemDetails_Enclosure()
            If Not blnEnclosure OrElse IsNothing(dtPOEnclosures) OrElse dtPOEnclosures.Rows.Count < 1 Then Exit Sub
            Dim strValue, strValue1 As String

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "QRItemDetails_Enclosure")

            ' ================= Table Caption =======================================================
            Response.Write("<table name='exHdrQRItemDetails_Enclosure' id='exHdrQRItemDetails_Enclosure' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='600px' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "QRItemDetails_Enclosure" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgQRItemDetails_Enclosure' id='exImgQRItemDetails_Enclosure' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='8' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='anctblQRItemDetails_Enclosure' name='anctblQRItemDetails_Enclosure' " _
                        & " href='javascript:ShowTree(" & Chr(34) & "QRItemDetails_Enclosure" & Chr(34) & ")' " _
                        & " class='questions Bold SmallCaps'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~17") & "</a></td>")

            ' ---- Top ----------------------------------------------------
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderRightSilver BorderTopSilver BorderLeftWhite'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~39") & "</a>&nbsp;")
            Response.Write("</td>")
            ' -------------------------------------------------------------
            Response.Write("</tr>")
            ' =======================================================================================

            ' ================= Enclosure Tables ====================================================
            Response.Write("<tr id='exQRItemDetails_Enclosure' name='exQRItemDetails_Enclosure' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td colspan='10' class='silver'>")
            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")

            ' ------------------ PO Enclosure -----------------------------------------------
            Response.Write("<tr height='24' class='white'>")
            Response.Write("<td nowrap width='2%' align='center' valign='middle' class='BorderLeftSilver BorderTopWhite BorderRightWhite questext2 Silver bold'>&nbsp;" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~245"), " ", "<br />") & "&nbsp;</td>")
            Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderTopWhite BorderRightWhite questext2 Silver bold'>&nbsp;" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~246"), " ", "<br />") & "&nbsp;</td>")
            If Val(dtQRItemHdr.Rows(0).Item("POHdrCount")) > 1 Then
                Response.Write("<td nowrap width='15%' align='center' valign='middle' class='BorderTopWhite BorderRightWhite questext2 Silver bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "21~16") & "&nbsp;</td>")
            End If
            If Val(dtQRItemHdr.Rows(0).Item("POItemHdrCount")) + Val(dtQRItemHdr.Rows(0).Item("ColorCount")) > 1 Then
                Response.Write("<td nowrap width='15%' align='center' valign='middle' class='BorderTopWhite BorderRightWhite questext2 Silver bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "21~32") & "&nbsp;</td>")
            End If
            Response.Write("<td nowrap width='15%' align='center' valign='middle' class='BorderTopWhite BorderRightWhite questext2 Silver bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~247") & "&nbsp;</td>")
            Response.Write("<td nowrap width='15%' align='center' valign='middle' class='BorderTopWhite BorderRightWhite questext2 Silver bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~248") & "&nbsp;</td>")
            Response.Write("<td nowrap width='30%' align='center' valign='middle' class='BorderTopWhite BorderRightSilver questext2 Silver bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~249") & "&nbsp;</td>")
            Response.Write("</tr>")


            For intLoop = 0 To dtPOEnclosures.Rows.Count - 1
                Response.Write("<tr height='24' class='white'>")

                '-- SR. NO. -------------------------------------------
                Response.Write("<td nowrap width='2%' align='right' valign='middle' class='BorderLeftSilver BorderRight BorderTop questext2'>&nbsp;" & (intLoop + 1) & "&nbsp;</td>")
                '------------------------------------------------------

                '-- Enclosures Type -----------------------------------
                Response.Write("<td width='8%' align='left' valign=middle class='BorderTop BorderRight questext2'>&nbsp;")
                Response.Write(dtPOEnclosures.Rows(intLoop).Item("ContextDs"))
                Response.Write("</td>")
                '------------------------------------------------------

                '-- Context Ds 1 --------------------------------------
                If Val(dtQRItemHdr.Rows(0).Item("POHdrCount")) > 1 Then
                    Response.Write("<td width='15%' align='left' valign=middle class='BorderTop BorderRight questext2'>&nbsp;")
                    Response.Write(dtPOEnclosures.Rows(intLoop).Item("ContextDs1"))
                    Response.Write("</td>")
                End If
                '------------------------------------------------------

                '-- Context Ds 2 --------------------------------------
                If Val(dtQRItemHdr.Rows(0).Item("POItemHdrCount")) + Val(dtQRItemHdr.Rows(0).Item("ColorCount")) > 1 Then
                    Response.Write("<td width='15%' align='left' valign=middle class='BorderTop BorderRight questext2'>&nbsp;")
                    Response.Write(dtPOEnclosures.Rows(intLoop).Item("ContextDs2"))
                    If Trim(dtPOEnclosures.Rows(intLoop).Item("ContextDs2a")) <> "" Then Response.Write(" (" & dtPOEnclosures.Rows(intLoop).Item("ContextDs2a") & ")")
                    Response.Write("</td>")
                End If
                '------------------------------------------------------

                '-- Context Ds 3 --------------------------------------
                Response.Write("<td width='15%' align='left' valign=middle class='BorderTop BorderRight questext2'>&nbsp;")
                Response.Write(dtPOEnclosures.Rows(intLoop).Item("ContextDs3"))
                Response.Write("</td>")
                '------------------------------------------------------

                '-- File Type--------------------------------------
                Response.Write("<td width='15%' align='left' nowrap valign=middle class='BorderTop BorderRight questext2'>&nbsp;")
                Dim strContextType As String = dtPOEnclosures.Rows(intLoop).Item("ContextType")
                If InStr("_51_41_11_", strContextType) > 0 Then 'PO, Item, POTnA Enclosures
                    Dim capString As String = ""
                    capString = "76~" & IIf(Trim(strContextType) = "11", "65", IIf(Trim(strContextType) = "51", "66", "67"))
                    Response.Write(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(capString & "~" & dtPOEnclosures.Rows(intLoop).Item("EnclType"))))
                Else
                    Response.Write(dtPOEnclosures.Rows(intLoop).Item("EnclFileType"))
                End If
                Response.Write("</td>")
                '------------------------------------------------------

                '-- Title Column ---------------------------------------
                Response.Write("<td width='30%' align='left' valign=middle style='" & IIf(dtPOEnclosures.Rows(intLoop)("IsRead"), "color:Green;", "") & "' class='BorderTop BorderRightSilver questext2'>&nbsp;")
                If Trim(dtPOEnclosures.Rows(intLoop).Item("ImageName")) <> "" Then
                    If Trim(dtPOEnclosures.Rows(intLoop).Item("FileIcon")) <> "" Then
                        strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) & "images/" & Trim(dtPOEnclosures.Rows(intLoop).Item("FileIcon"))
                    Else
                        strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/clip.gif"
                    End If
                    'strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Output/Enclousers/" & Trim(dtPOEnclosures.Rows(intLoop).Item("ImageName"))
                    strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/" & _
                       "DownloadFile.aspx?FileName=Output/Enclousers/" & Trim(dtPOEnclosures.Rows(intLoop).Item("ImageName")) & "&PathToken=" & _
                       Trim(dtPOEnclosures.Rows(intLoop).Item("ImagePathID"))
                    Response.Write("<img style='cursor: pointer' alt='" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~312") & "' src='" & strValue & "' onclick='window.open(" & Chr(34) & strValue1 & Chr(34) & ")'>")
                End If
                Response.Write("&nbsp;" & Replace(dtPOEnclosures.Rows(intLoop).Item("Title"), "'", "&#39;"))
                Response.Write("&nbsp;</td>")
                '-------------------------------------------------
                Response.Write("</tr>")
            Next
            Response.Write("</table>")
            ' -------------------------------------------------------------------------------

            '==============End Enclosure Table=======================================================
            Response.Write("<tr>")
            Response.Write("<td colspan='10' nowrap align='left' class='BorderTopSilver'>&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("</table>")
        End Sub
#End Region

#Region " Test Report "
        Private Sub LoadQRItemDetails_TestReport()
            If intPOTestReportMode > 5 Then Exit Sub
            Dim strView As String

            ' ----- Load Applicanle Activities ---------------------------------
            strView = " SELECT POTnA.ActivityID, gd.MainDescr As ActivityDs, POHdr.CustomerID, POItemDtl.ItemID, " & _
                "       " & IIf(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~82") > 0, " ISNULL(POHdr.VendorID,'') As VendorID, ", "") & _
                " MAX(ISNULL(POItemHdr.ExtendedDt, ISNULL(POItemHdr.DeliveryDt,ISNULL(POItemHdr.ConfirmDelDt,POItemDtl.EndDt)))) As DeliveryDt " & _
                " " & _
                " FROM POTnA " & _
                " INNER Join GenMst gd on gd.GenID = '045' And gd.pGenRowID = PoTnA.ActivityID   " & _
                " INNER Join POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID   " & _
                " INNER Join POItemHdr on POItemHdr.pRowID = POItemDtl.PoItemHdrID   " & _
                " INNER Join POHdr on POHdr.pRowID = POItemHdr.POID     " & _
                " INNER JOIN QRPOItemDtl QRItem on QRItem.POItemDtlRowID = POItemDtl.pRowID " & _
                " WHERE ISNULL(gd.numVal3,0) in (1,7) AND QRItem.QRPOItemHdrID = '" & Trim(strQRPOItemHdrID) & "' " & _
                " GROUP BY POTnA.ActivityID, gd.MainDescr, POHdr.CustomerID, " & _
                " " & IIf(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~82") > 0, " ISNULL(POHdr.VendorID,''), ", "") & " POItemDtl.ItemID "
            ' ------------------------------------------------------------------

            ' ----- Load Test Reports ------------------------------------------
            strQry = " SELECT d.ActivityID, d.ActivityDs, d.DeliveryDt, " & _
                "   ISNULL(TR.pRowID,'') As pRowID, ISNULL(TR.POTnARowID,'') As POTnARowID, TR.TestDt, TR.ValidUpto, " & _
                "   ISNULL(TR.TestReportName,'') As TestReportName, ISNULL(TR.FileExtn,'') As FileExtn, ISNULL(TR.TestRemarks,'') As TestRemarks, " & _
                "   IsExpired = (CASE WHEN TR.pRowID is not null AND DATEDIFF(dd, d.DeliveryDt, TR.ValidUpto) >= 0 THEN 0 ELSE 1 END), " & _
                "   ISNULL((Select Top 1 ft.FileIcon From FileTypes ft Where ft.FileExtn = Upper(TR.FileExtn)),'') As FileIcon, " & _
                "   ISNULL(TR.FilePathID,'') As ImagePathID " & _
                " From (" & strView & ") d " & _
                " " & IIf(intPOTestReportMode > 1, "INNER", "LEFT") & " Join POTnATestReportValidEx TR on d.CustomerID = TR.CustomerID " & _
                "           " & IIf(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~82") > 0, " And ISNULL(d.VendorID,'') = ISNULL(TR.VendorID,'') ", "") & _
                "       AND d.ItemID = TR.ItemID AND d.ActivityID = TR.ActivityID " & _
                " Order by ActivityDs, pRowID "
            ' ------------------------------------------------------------------

            DataSet = CommonFxn.GetData(strQry)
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
            If intMode > 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none; float:right;' type='button' value='Save' onclick='javascript:ClickServerSideButton(" & Chr(34) & btnSubmit.ClientID & Chr(34) & ")'/>")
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
            ' Response.Write("<td nowrap width='10%' align='center' valign='middle' class='BorderRightWhite Silver BorderTopWhite questext2 Bold'>&nbsp;Delivery Date&nbsp;</td>")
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
                    strAnchor = "javascript:jsCallMasterForm(" & Chr(34) & "TESTRE" & Chr(34) & ", " & Chr(34) & Trim(dtTestReports.Rows(intLoop).Item("pRowID")) & Chr(34) & ", " & _
                            " " & Chr(34) & Trim(dtTestReports.Rows(intLoop).Item("POTnARowID")) & Chr(34) & ", " & Chr(34) & strOptionID & Chr(34) & ")"
                End If
                Response.Write("<tr height='24' class='white'>")

                '' SR.No
                Response.Write("<td nowrap width='2%' align='right' valign='middle' class='BorderLeftSilver BorderRight BorderTop questext2'>&nbsp;" & (intLoop + 1) & "&nbsp;</td>")

                '' Activity
                Response.Write("<td nowrap width='18%' align='left' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                If Trim(dtTestReports.Rows(intLoop).Item("pRowID")) <> "" Then Response.Write("<a class='questions' href='" & strAnchor & "'>")
                Response.Write("" & Replace(Trim(dtTestReports.Rows(intLoop).Item("ActivityDs")), "'", "&#39;"))
                Response.Write("</a>&nbsp;</td>")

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
                    strFile1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/" & _
                        "DownloadFile.aspx?FileName=Output/TestReport/" & Trim(dtTestReports.Rows(0).Item("pRowID")) & "." & Trim(dtTestReports.Rows(0).Item("FileExtn")) & "&PathToken=" & _
                        Trim(dtTestReports.Rows(0).Item("ImagePathID"))

                    Response.Write("<img style='CURSOR: pointer' alt='" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~313") & "' src='" & strFile & "' onclick='window.open(" & Chr(34) & strFile1 & Chr(34) & ")'/>")
                End If
                If Trim(dtTestReports.Rows(intLoop).Item("pRowID")) <> "" Then
                    Response.Write("&nbsp;<a class='questions' href='" & strAnchor & "'>" & Replace(Trim(dtTestReports.Rows(intLoop).Item("TestReportName")), "'", "&#39;") & "</a>")
                Else : Response.Write("&nbsp;<span class='ErrorMessage Bold'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~22") & "</span>")
                End If
                Response.Write("&nbsp;</td>")

                ' '' Delivery Date
                'Response.Write("<td nowrap width='10%' align='left' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                'Response.Write("<a class='questions' href='" & strAnchor & "'>" & CommonFxn.DateCheck.DateToString(dtTestReports.Rows(intLoop).Item("DeliveryDt")))
                'Response.Write("</a>&nbsp;</td>")

                '' Test Date
                Response.Write("<td nowrap width='10%' align='left' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                Response.Write("<a class='questions' href='" & strAnchor & "'>" & CommonFxn.DateCheck.DateToString(dtTestReports.Rows(intLoop).Item("TestDt")))
                Response.Write("</a>&nbsp;</td>")


                '' Validity
                Response.Write("<td nowrap width='10%' align='left' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                If Trim(dtTestReports.Rows(intLoop).Item("pRowID")) <> "" Then
                    Response.Write("<a class='" & IIf((Val(dtTestReports.Rows(intLoop).Item("IsExpired")) > 0 AndAlso strValidDate <> ""), "ErrorMessage Bold", "questions") & "' href='" & strAnchor & "'>")
                    Response.Write(IIf(strValidDate = "", "None", "<b>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~253") & "</b>&nbsp;" & Replace(strValidDate, "'", "&#39;")))
                    Response.Write("</a>")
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

#Region " Inspection History "
        Private Sub LoadQRInspectionHistory()
            If Not blnQRInspectionHistory Then Exit Sub
            Dim strWhere As String

            strWhere = ""
            If intInspectionMode < 4 Then
                strWhere &= " AND QRH.ItemID IN ( " & _
                    " 	        SELECT QRH1.ItemID " & _
                    " 	        FROM QRPOItemHdr QRH1 " & _
                    " 	        INNER JOIN QRFeedBackHdr QRHdr1 on QRHdr1.pRowID = QRH1.QRHdrID " & _
                    " 	        WHERE QRH1.pRowID = '" & Trim(strQRPOItemHdrID) & "' " & _
                    " 	            AND QRHdr.CustomerID = QRHdr1.CustomerID " & _
                    " 	            AND QRHdr.VendorID = QRHdr1.VendorID " & _
                    " 	            AND QRH1.ItemID = QRH.ItemID " & _
                    " 	            " & IIf(intInspectionMode = 2, " AND ISNULL(QRH1.ColorID,'') = ISNULL(QRH.ColorID,'') ", "") & " " & _
                    "       )  "
            Else
                strWhere &= " AND QRH.BaseMaterialID +'|'+ QRHdr.ActivityID IN ( " & _
                    " 	        SELECT QRH1.BaseMaterialID +'|'+ QRHdr1.ActivityID " & _
                    " 	        FROM QRPOItemHdr QRH1 " & _
                    " 	        INNER JOIN QRFeedBackHdr QRHdr1 ON QRHdr1.pRowID = QRH1.QRHdrID " & _
                    " 	        WHERE QRH1.pRowID = '" & Trim(strQRPOItemHdrID) & "' " & _
                    " 	            AND QRHdr.CustomerID = QRHdr1.CustomerID " & _
                    " 	            AND QRHdr.VendorID = QRHdr1.VendorID " & _
                    " 	            AND QRH1.BaseMaterialID = QRH.BaseMaterialID AND QRHdr1.ActivityID = QRHdr.ActivityID " & _
                    " 	            " & IIf(intInspectionMode = 4, " AND ISNULL(QRH1.ColorID,'') = ISNULL(QRH.ColorID,'') ", "") & " " & _
                    "       )  "
            End If

            ' ----- Load Inspection History ------------------------------------
            strQry = " SELECT DISTINCT QRHdr.pRowID, QRHdr.InspectionDt, QRHdr.[Status] As Status, ISNULL(sysStatus.MainDescr,'') As StatusDs, " & _
                " genActivity.MainDescr As ActivityDs, ISNULL(shQR.UserName,'') As QR, ISNULL(sdQR.UserName,'') as Inspector " & _
                " FROM QRFeedBackHdr QRHdr " & _
                " INNER JOIN QRPOItemHdr QRH on QRH.QRHdrID = QRHdr.pRowID  " & _
                " INNER JOIN GenMst genActivity on genActivity.pGenRowID = QRHdr.ActivityID " & _
                " LEFT JOIN SubTeamHeader shQR ON shQR.pRowID = QRHdr.QRID " & _
                " LEFT JOIN SubTeamDetail sdQR ON sdQR.pRowID = QRHdr.InspectorID " & _
                " LEFT JOIN sysdata22 sysStatus On sysStatus.GenID = '36' And convert(int,sysStatus.MainId) = convert(int,QRHdr.status) " & _
                " WHERE QRHdr.pRowID <> '" & Trim(strQRHdrID) & "' " & _
                " " & strWhere & _
                " ORDER BY QRHdr.InspectionDt desc "
            ' ------------------------------------------------------------------

            DataSet = CommonFxn.GetData(strQry)
            dtInspectionHistory = DataSet.Tables(0)
        End Sub

        Public Sub DisplayQRInspectionHistory()
            If Not blnQRInspectionHistory OrElse IsNothing(dtInspectionHistory) OrElse dtInspectionHistory.Rows.Count < 1 Then Exit Sub

            Dim strAnchor, strInspID, strValue, strValue1 As String
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "QRInspectionHistory")

            ' ================= Table Caption =======================================================
            Response.Write("<table name='exHdrQRInspectionHistory' id='exHdrQRInspectionHistory' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='600px' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTreeByID(" & Chr(34) & "QRInspectionHistory" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgQRInspectionHistory' id='exImgQRInspectionHistory' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='8' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='anctblQRInspectionHistory' name='anctblQRInspectionHistory' " _
                        & " href='javascript:ShowTreeByID(" & Chr(34) & "QRInspectionHistory" & Chr(34) & ")' " _
                        & " class='questions Bold SmallCaps'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~254"))
            If Not IsNothing(dtInspectionHistory) Then If dtInspectionHistory.Rows.Count > 0 Then Response.Write(" [" & Format(dtInspectionHistory.Rows.Count, "##,##0") & "]")
            Response.Write("</a></td>")

            ' ---- Top ----------------------------------------------------
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderRightSilver BorderTopSilver BorderLeftWhite'>")
            If intMode > 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none; float:right;' type='button' value='Save' onclick='javascript:ClickServerSideButton(" & Chr(34) & btnSubmit.ClientID & Chr(34) & ")'/>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~39") & "</a>&nbsp;")
            Response.Write("</td>")
            ' -------------------------------------------------------------
            Response.Write("</tr>")
            ' =======================================================================================

            ' ================= Inspection History Table ============================================
            Response.Write("<tr id = 'exQRInspectionHistory_0' name = 'exQRInspectionHistory_0' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td colspan='10' class='silver'>")

            ' ----- Header --------------------------------------------------
            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr height='24' class='silver'>")
            Response.Write("<td nowrap width='1%' align='center' valign='middle' class='BorderLeftSilver BorderRightWhite BorderTopWhite Silver questext2 Bold'>&nbsp;" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~245"), " ", "<br />") & "&nbsp;</td>")
            Response.Write("<td nowrap width='19%' colspan='2' align='center' valign='middle' class='BorderRightWhite BorderTopWhite questext2 Bold'>&nbsp;" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~255"), " ", "<br />") & "&nbsp;</td>")
            Response.Write("<td nowrap width='20%' align='center' valign='middle' class='BorderRightWhite BorderTopWhite questext2 Bold'>&nbsp;" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~256"), " ", "<br />") & "&nbsp;</td>")
            Response.Write("<td nowrap width='20%' align='center' valign='middle' class='BorderRightWhite BorderTopWhite questext2 Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~37") & "&nbsp;</td>")
            Response.Write("<td nowrap width='20%' align='center' valign='middle' class='BorderRightWhite BorderTopWhite questext2 Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "35~03") & "&nbsp;</td>")
            Response.Write("<td nowrap width='20%' align='center' valign='middle' class='BorderRightSilver BorderTopWhite questext2 Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~533") & "&nbsp;</td>")
            Response.Write("</tr>")
            ' ---------------------------------------------------------------

            ' ----- Details -------------------------------------------------
            For intLoop = 0 To dtInspectionHistory.Rows.Count - 1
                strInspID = Trim(dtInspectionHistory.Rows(intLoop).Item("pRowID"))
                strAnchor = "javascript:jsCallMasterForm(" & Chr(34) & "QRE" & Chr(34) & ", " & Chr(34) & strInspID & Chr(34) & "," & Chr(34) & 1 & Chr(34) & ")"

                Response.Write("<tr height='24' class='white'>")

                '' SR.No
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderLeftSilver BorderRight BorderTop questext2'>&nbsp;" & (intLoop + 1) & "&nbsp;</td>")

                ' Status
                Response.Write("<td width='1%' align='center' valign='top' class='BorderRight BorderTop questext2'>")
                If Val(dtInspectionHistory.Rows(intLoop).Item("Status")) >= 60 And Val(dtInspectionHistory.Rows(intLoop).Item("Status")) < 70 Then          '' Rejected
                    strValue = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CrossRed)
                ElseIf Val(dtInspectionHistory.Rows(intLoop).Item("Status")) = 40 Then                                                  '' Accepted
                    strValue = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptIcon)
                ElseIf Val(dtInspectionHistory.Rows(intLoop).Item("Status")) > 40 And Val(dtInspectionHistory.Rows(intLoop).Item("Status")) <= 50 Then      '' Accepted with deviations
                    strValue = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptRed)
                ElseIf Val(dtInspectionHistory.Rows(intLoop).Item("Status")) = 30 Then                                                  '' Feedback Inprogress
                    strValue = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.EditIcon)
                ElseIf Val(dtInspectionHistory.Rows(intLoop).Item("Status")) = 20 Then                                                  '' Plan Aborted
                    strValue = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CrossBlue)
                ElseIf Val(dtInspectionHistory.Rows(intLoop).Item("Status")) = 10 Then                                                  '' Plan Ready
                    strValue = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.OpenBlue)
                Else                                                                                                '' Making A Plan
                    strValue = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.Hourglass)
                End If

                strValue1 = Replace(Trim(dtInspectionHistory.Rows(intLoop).Item("StatusDs")), "'", "''")
                Response.Write("&nbsp;<img src='" & strValue & "' title='" & strValue1 & "' alt='" & strValue1 & "' />&nbsp;")
                Response.Write("</td>")

                '' Inspection No
                Response.Write("<td nowrap width='18%' align='left' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                Response.Write("<a class='questions' href='" & strAnchor & "'>")
                Response.Write(FrontObject.removeZeros(strInspID, 3))
                Response.Write("</a>&nbsp;</td>")

                '' Inspection Date
                Response.Write("<td nowrap width='20%' align='left' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                Response.Write("<a class='questions' href='" & strAnchor & "'>")
                Response.Write(CommonFxn.DateCheck.DateToString(dtInspectionHistory.Rows(intLoop).Item("InspectionDt")))
                Response.Write("</a>&nbsp;</td>")

                '' Activity
                Response.Write("<td nowrap width='20%' align='left' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                Response.Write("<a class='questions' href='" & strAnchor & "'>")
                Response.Write("" & Replace(Trim(dtInspectionHistory.Rows(intLoop).Item("ActivityDs")), "'", "&#39;"))
                Response.Write("</a>&nbsp;</td>")

                '' QR
                Response.Write("<td nowrap width='20%' align='left' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                Response.Write("<a class='questions' href='" & strAnchor & "'>")
                Response.Write(Trim(dtInspectionHistory.Rows(intLoop).Item("QR")))
                Response.Write("</a>&nbsp;</td>")

                '' Inspector
                Response.Write("<td nowrap width='20%' align='left' valign='middle' class='BorderRightSilver BorderTop questext2'>&nbsp;")
                Response.Write("<a class='questions' href='" & strAnchor & "'>")
                Response.Write(Trim(dtInspectionHistory.Rows(intLoop).Item("Inspector")))
                Response.Write("</a>&nbsp;</td>")

                Response.Write("</tr>")
            Next
            ' ---------------------------------------------------------------
            Response.Write("</table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            '=======================================================================================

            Response.Write("<tr><td colspan='10' nowrap align='left' class='BorderTopSilver'>")
            Response.Write("<input type='hidden' id='hdQRInspectionHistory_Length' name='hdQRInspectionHistory_Length' value='1' />")
            Response.Write("&nbsp;</td></tr>")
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
            Response.Write("<td nowrap colspan='6' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='anctblQRItemDetails_QRParam' name='anctblQRItemDetails_QRParam' " _
                        & " href='javascript:ShowTree(" & Chr(34) & "QRItemDetails_QRParam" & Chr(34) & ")' " _
                        & " class='questions Bold SmallCaps'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~12"))
            Response.Write("</a></td>")

            ' ----- Save Button -------------------------------------------
            Response.Write("<td nowrap align='right' valign='middle' class='BorderTopSilver BorderRightSilver'>")
            If intMode > 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none; float:right;' type='button' value='Save' onclick='javascript:ClickServerSideButton(" & Chr(34) & btnSubmit.ClientID & Chr(34) & ")'/>")
            Response.Write("</td>")
            ' -------------------------------------------------------------
            Response.Write("<td id = 'exQRItemDetails_QRParam' name = 'exQRItemDetails_QRParam' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' " & _
                " width = '1%' nowrap align='right' valign='middle' class='BorderRightSilver BorderLeftWhite BorderTopSilver'>&nbsp;")
            Response.Write("<a href ='javascript:jsCallMasterForm(" & Chr(34) & "GEN_NAV" & Chr(34) & "," & Chr(34) & "555" & Chr(34) & "," & Chr(34) & "25" & Chr(34) & "," & Chr(34) & "301082000" & Chr(34) & "," & Chr(34) & "" & Chr(34) & ")' class ='AncHomePage'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~40") & "</a>&nbsp;</td>")

            ' ---- Top ----------------------------------------------------
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderRightSilver BorderTopSilver BorderLeftWhite'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~39") & "</a>&nbsp;")
            Response.Write("</td>")
            ' -------------------------------------------------------------
            Response.Write("</tr>")

            ' =======================================================================================

            strValue = QRParamFxn.DisplayQRParamDetails()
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
            If CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~51~95") = 7 Then Exit Sub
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
            Response.Write("<td nowrap colspan='6' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='anctblQRItemDetails_QRFitness' name='anctblQRItemDetails_QRFitness' " _
                        & " href='javascript:ShowTree(" & Chr(34) & "QRItemDetails_QRFitness" & Chr(34) & ")' " _
                        & " class='questions Bold SmallCaps'>")
            Response.Write("Internal Test (Lighting & Lamp)")

            Response.Write("</a></td>")

            ' ----- Save Button -------------------------------------------
            Response.Write("<td nowrap align='right' valign='middle' class='BorderTopSilver BorderRightSilver'>")
            If intMode > 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none; float:right;' type='button' value='Save' onclick='javascript:ClickServerSideButton(" & Chr(34) & btnSubmit.ClientID & Chr(34) & ")'/>")
            Response.Write("</td>")
            ' -------------------------------------------------------------
            Response.Write("<td id = 'exQRItemDetails_QRFitness' name = 'exQRItemDetails_QRFitness' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' " & _
                " width = '1%' nowrap align='right' valign='middle' class='BorderRightSilver BorderLeftWhite BorderTopSilver'>&nbsp;")
            Response.Write("<a href ='javascript:jsCallMasterForm(" & Chr(34) & "GEN_NAV" & Chr(34) & "," & Chr(34) & "595" & Chr(34) & "," & Chr(34) & "25" & Chr(34) & "," & Chr(34) & "301082000" & Chr(34) & "," & Chr(34) & "" & Chr(34) & ")' class ='AncHomePage'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~40") & "</a>&nbsp;</td>")

            ' ---- Top ----------------------------------------------------
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderRightSilver BorderTopSilver BorderLeftWhite'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~39") & "</a>&nbsp;")
            Response.Write("</td>")
            ' -------------------------------------------------------------
            Response.Write("</tr>")

            ' =======================================================================================

            strValue = QRFitnessFxn.DisplayQRFitnessDetails()
            If Trim(strValue) <> "" Then
                Response.Write("<tr id = 'exQRItemDetails_QRFitness' name = 'exQRItemDetails_QRFitness' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
                Response.Write("<td width = '100%' colspan='10' class='BorderLeftSilver BorderRightSilver BorderTopSilver'>")
                Response.Write(strValue & "</td></tr>")
            End If



            Response.Write("<tr><td colspan='10' nowrap align='left' class='BorderTopSilver'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub
#End Region

#Region " QR FABRIC Audit List " ' --------by vijay
        Public Sub DisplayQRFabricStatus()
            If Val(strRecType) > 0 AndAlso Val(strRecType.Substring(0, 1)) < 1 Then Exit Sub
            Dim strValue As String

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "FabricStatus_QRParam")

            ' ================= Table Caption =======================================================
            Response.Write("<table name='tbl1' id='tbl1' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "FabricStatus_QRParam" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgFabricStatus_QRParam' id='exImgFabricStatus_QRParam' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='6' align='left' valign='left' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='anctblFabricStatus_QRParam' name='anctblFabricStatus_QRParam' " _
                        & " href='javascript:ShowTree(" & Chr(34) & "FabricStatus_QRParam" & Chr(34) & ")' " _
                        & " class='questions Bold SmallCaps'>")
            Response.Write("AUDIT DETAILS")
            Response.Write("</a></td>")

            ' ----- Save Button -------------------------------------------
            Response.Write("<td nowrap align='right' valign='middle' class='BorderTopSilver BorderRightSilver'>")
            If intMode > 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none; float:right;' type='button' value='Save' onclick='javascript:ClickServerSideButton(" & Chr(34) & btnSubmit.ClientID & Chr(34) & ")'/>")
            Response.Write("</td>")

            ' ---- Top ----------------------------------------------------
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderRightSilver BorderTopSilver BorderLeftWhite'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~39") & "</a>&nbsp;")
            Response.Write("</td>")
            ' -------------------------------------------------------------
            Response.Write("</tr>")
            ' =======================================================================================

            strValue = QRParamFxn.DisplayQRFabricStatus()
            If Trim(strValue) <> "" Then
                Response.Write("<tr id = 'exFabricStatus_QRParam' name = 'exFabricStatus_QRParam' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
                Response.Write("<td width = '100%' colspan='10' class='BorderLeftSilver BorderRightSilver BorderTopSilver' align='left'>")

                Response.Write(strValue)
                Response.Write("</td></tr>")
            End If

            Response.Write("<tr><td colspan='10' nowrap align='left' class='BorderTopSilver'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub
#End Region

#Region "Get Audit Details to DataTable" '--------------By Vijay
        Private Sub GetQRItemDetails_AuditDetails()
            Dim str As String = Request("hdInspectionReportEntry_ShadeInspection_SaveDtl1")

            dsAuditDetails = New DataTable("dsAuditDetails")
            Dim column1 As DataColumn = New DataColumn("LocID")
            column1.DataType = System.Type.GetType("System.String")

            Dim column2 As DataColumn = New DataColumn("QRPOItemHdrID")
            column2.DataType = System.Type.GetType("System.String")

            Dim column3 As DataColumn = New DataColumn("ContentShell")
            column3.DataType = System.Type.GetType("System.String")

            Dim column4 As DataColumn = New DataColumn("ContentLining")
            column4.DataType = System.Type.GetType("System.String")

            Dim column5 As DataColumn = New DataColumn("ContentOther")
            column5.DataType = System.Type.GetType("System.String")

            Dim column6 As DataColumn = New DataColumn("ContentRemark")
            column6.DataType = System.Type.GetType("System.String")

            Dim column7 As DataColumn = New DataColumn("CountShell")
            column7.DataType = System.Type.GetType("System.String")

            Dim column8 As DataColumn = New DataColumn("CountLining")
            column8.DataType = System.Type.GetType("System.String")

            Dim column9 As DataColumn = New DataColumn("CountOther")
            column9.DataType = System.Type.GetType("System.String")

            Dim column10 As DataColumn = New DataColumn("CountRemark")
            column10.DataType = System.Type.GetType("System.String")

            Dim column11 As DataColumn = New DataColumn("GSMShell")
            column11.DataType = System.Type.GetType("System.String")

            Dim column12 As DataColumn = New DataColumn("GSMLining")
            column12.DataType = System.Type.GetType("System.String")

            Dim column13 As DataColumn = New DataColumn("GSMOther")
            column13.DataType = System.Type.GetType("System.String")

            Dim column14 As DataColumn = New DataColumn("GSMRemark")
            column14.DataType = System.Type.GetType("System.String")

            Dim column15 As DataColumn = New DataColumn("FabricShell")
            column15.DataType = System.Type.GetType("System.String")

            Dim column16 As DataColumn = New DataColumn("FabricLining")
            column16.DataType = System.Type.GetType("System.String")

            Dim column17 As DataColumn = New DataColumn("FabricOther")
            column17.DataType = System.Type.GetType("System.String")

            Dim column18 As DataColumn = New DataColumn("FabricRemark")
            column18.DataType = System.Type.GetType("System.String")

            Dim column19 As DataColumn = New DataColumn("LotsShell")
            column19.DataType = System.Type.GetType("System.String")

            Dim column20 As DataColumn = New DataColumn("LotsLining")
            column20.DataType = System.Type.GetType("System.String")

            Dim column21 As DataColumn = New DataColumn("LotsOther")
            column21.DataType = System.Type.GetType("System.String")

            Dim column22 As DataColumn = New DataColumn("LotsRemark")
            column22.DataType = System.Type.GetType("System.String")

            Dim column23 As DataColumn = New DataColumn("RQtyShell")
            column23.DataType = System.Type.GetType("System.String")

            Dim column24 As DataColumn = New DataColumn("RQtyLining")
            column24.DataType = System.Type.GetType("System.String")

            Dim column25 As DataColumn = New DataColumn("RQtyOther")
            column25.DataType = System.Type.GetType("System.String")

            Dim column26 As DataColumn = New DataColumn("RQtyRemark")
            column26.DataType = System.Type.GetType("System.String")

            Dim column27 As DataColumn = New DataColumn("IQtyShell")
            column27.DataType = System.Type.GetType("System.String")

            Dim column28 As DataColumn = New DataColumn("IQtyLining")
            column28.DataType = System.Type.GetType("System.String")

            Dim column29 As DataColumn = New DataColumn("IQtyOther")
            column29.DataType = System.Type.GetType("System.String")

            Dim column30 As DataColumn = New DataColumn("IQtyRemark")
            column30.DataType = System.Type.GetType("System.String")

            Dim column31 As DataColumn = New DataColumn("ColorShell")
            column31.DataType = System.Type.GetType("System.String")

            Dim column32 As DataColumn = New DataColumn("ColorLining")
            column32.DataType = System.Type.GetType("System.String")

            Dim column33 As DataColumn = New DataColumn("ColorOther")
            column33.DataType = System.Type.GetType("System.String")

            Dim column34 As DataColumn = New DataColumn("ColorRemark")
            column34.DataType = System.Type.GetType("System.String")

            Dim column35 As DataColumn = New DataColumn("GPTShell")
            column35.DataType = System.Type.GetType("System.String")

            Dim column36 As DataColumn = New DataColumn("GPTLining")
            column36.DataType = System.Type.GetType("System.String")

            Dim column37 As DataColumn = New DataColumn("GPTOther")
            column37.DataType = System.Type.GetType("System.String")

            Dim column38 As DataColumn = New DataColumn("GPTRemark")
            column38.DataType = System.Type.GetType("System.String")

            Dim column39 As DataColumn = New DataColumn("FPTShell")
            column39.DataType = System.Type.GetType("System.String")

            Dim column40 As DataColumn = New DataColumn("FPTLining")
            column40.DataType = System.Type.GetType("System.String")

            Dim column41 As DataColumn = New DataColumn("FPTOther")
            column41.DataType = System.Type.GetType("System.String")

            Dim column42 As DataColumn = New DataColumn("FPTRemark")
            column42.DataType = System.Type.GetType("System.String")

            Dim column43 As DataColumn = New DataColumn("recAddUser")
            column43.DataType = System.Type.GetType("System.String")

            Dim column44 As DataColumn = New DataColumn("recAddDt")
            column44.DataType = System.Type.GetType("System.String")

            Dim column45 As DataColumn = New DataColumn("recEnable")
            column45.DataType = System.Type.GetType("System.String")

            Dim column46 As DataColumn = New DataColumn("recDirty")
            column46.DataType = System.Type.GetType("System.String")

            Dim column47 As DataColumn = New DataColumn("recUser")
            column47.DataType = System.Type.GetType("System.String")

            Dim column48 As DataColumn = New DataColumn("recDt")
            column48.DataType = System.Type.GetType("System.String")

            Dim column49 As DataColumn = New DataColumn("QRHdrID")
            column49.DataType = System.Type.GetType("System.String")


            dsAuditDetails.Columns.Add(column1)
            dsAuditDetails.Columns.Add(column2)
            dsAuditDetails.Columns.Add(column3)
            dsAuditDetails.Columns.Add(column4)
            dsAuditDetails.Columns.Add(column5)
            dsAuditDetails.Columns.Add(column6)
            dsAuditDetails.Columns.Add(column7)
            dsAuditDetails.Columns.Add(column8)
            dsAuditDetails.Columns.Add(column9)
            dsAuditDetails.Columns.Add(column10)
            dsAuditDetails.Columns.Add(column11)
            dsAuditDetails.Columns.Add(column12)
            dsAuditDetails.Columns.Add(column13)
            dsAuditDetails.Columns.Add(column14)
            dsAuditDetails.Columns.Add(column15)
            dsAuditDetails.Columns.Add(column16)
            dsAuditDetails.Columns.Add(column17)
            dsAuditDetails.Columns.Add(column18)
            dsAuditDetails.Columns.Add(column19)
            dsAuditDetails.Columns.Add(column20)
            dsAuditDetails.Columns.Add(column21)
            dsAuditDetails.Columns.Add(column22)
            dsAuditDetails.Columns.Add(column23)
            dsAuditDetails.Columns.Add(column24)
            dsAuditDetails.Columns.Add(column25)
            dsAuditDetails.Columns.Add(column26)
            dsAuditDetails.Columns.Add(column27)
            dsAuditDetails.Columns.Add(column28)
            dsAuditDetails.Columns.Add(column29)
            dsAuditDetails.Columns.Add(column30)
            dsAuditDetails.Columns.Add(column31)
            dsAuditDetails.Columns.Add(column32)
            dsAuditDetails.Columns.Add(column33)
            dsAuditDetails.Columns.Add(column34)
            dsAuditDetails.Columns.Add(column35)
            dsAuditDetails.Columns.Add(column36)
            dsAuditDetails.Columns.Add(column37)
            dsAuditDetails.Columns.Add(column38)
            dsAuditDetails.Columns.Add(column39)
            dsAuditDetails.Columns.Add(column40)
            dsAuditDetails.Columns.Add(column41)
            dsAuditDetails.Columns.Add(column42)
            dsAuditDetails.Columns.Add(column43)
            dsAuditDetails.Columns.Add(column44)
            dsAuditDetails.Columns.Add(column45)
            dsAuditDetails.Columns.Add(column46)
            dsAuditDetails.Columns.Add(column47)
            dsAuditDetails.Columns.Add(column48)
            dsAuditDetails.Columns.Add(column49)


            Dim str1() As String = str.Split("~")


            '   " Values ('" & Trim(strNewID) & "', '" & & "', " & _
            '              " '" & Trim(strQRHdrID) & "', '" & Trim(strQRPOItemHdrID) & "'," & _
            '             " '" & Replace(Trim(dtFabric.Rows(intLoop).Item("DefectType")), "'", "''") & "', " & _
            '            " '" & Replace(Trim(dtFabric.Rows(intLoop).Item("PointObserved")), "'", "''") & "', " & _
            '           " " & Val(dtFabric.Rows(intLoop).Item("PointPerRoll")) & ", "
            'For iCol = 1 To 10
            '    strQry &= " N'" & Replace(Trim(dtFabric.Rows(intLoop).Item("chrVal" & Format(iCol, "00"))), "'", "''") & "', "
            'Next
            'strQry &= " getdate(), getDate(), 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
            Dim Row1 As DataRow
            Row1 = dsAuditDetails.NewRow()
            Dim s() As String = str1(0).Split("|")

            Row1 = dsAuditDetails.NewRow()
            Row1.Item("LocID") = CommonFxn.ApplicationValues.Item("Location").ToString()
            Row1.Item("QRHdrID") = Trim(strQRHdrID)
            Row1.Item("QRPOItemHdrID") = Trim(strQRPOItemHdrID)
            Row1.Item("ContentShell") = s(0)
            Row1.Item("ContentLining") = s(1)
            Row1.Item("ContentOther") = s(2)
            Row1.Item("ContentRemark") = s(3)
            Row1.Item("CountShell") = s(4)
            Row1.Item("CountLining") = s(5)
            Row1.Item("CountOther") = s(6)
            Row1.Item("CountRemark") = s(7)
            Row1.Item("GSMShell") = s(8)
            Row1.Item("GSMLining") = s(9)
            Row1.Item("GSMOther") = s(10)
            Row1.Item("GSMRemark") = s(11)
            Row1.Item("FabricShell") = s(12)
            Row1.Item("FabricLining") = s(13)
            Row1.Item("FabricOther") = s(14)
            Row1.Item("FabricRemark") = s(15)
            Row1.Item("LotsShell") = s(16)
            Row1.Item("LotsLining") = s(17)
            Row1.Item("LotsOther") = s(18)
            Row1.Item("LotsRemark") = s(19)
            Row1.Item("RQtyShell") = s(20)
            Row1.Item("RQtyLining") = s(21)
            Row1.Item("RQtyOther") = s(22)
            Row1.Item("RQtyRemark") = s(23)
            Row1.Item("IQtyShell") = s(24)
            Row1.Item("IQtyLining") = s(25)
            Row1.Item("IQtyOther") = s(26)
            Row1.Item("IQtyRemark") = s(27)
            Row1.Item("ColorShell") = s(28)
            Row1.Item("ColorLining") = s(29)
            Row1.Item("ColorOther") = s(30)
            Row1.Item("ColorRemark") = s(31)
            Row1.Item("GPTShell") = s(32)
            Row1.Item("GPTLining") = s(33)
            Row1.Item("GPTOther") = s(34)
            Row1.Item("GPTRemark") = s(35)
            Row1.Item("FPTShell") = s(36)
            Row1.Item("FPTLining") = s(37)
            Row1.Item("FPTOther") = s(38)
            Row1.Item("FPTRemark") = s(39)
            Row1.Item("recAddUser") = CommonFxn.User.ID
            Row1.Item("recAddDt") = DateTime.Now
            Row1.Item("recEnable") = 1
            Row1.Item("recDirty") = 1
            Row1.Item("recUser") = CommonFxn.User.ID
            Row1.Item("recDt") = DateTime.Now

            dsAuditDetails.Rows.Add(Row1)

        End Sub
#End Region

#Region "Get Defect Details to DataTable" '--------------By Vijay
        Private Sub GetQRItemDetails_DefectDetails()

            dsDefectDetails = New DataTable("dsDefectDetails")

            Dim column1 As DataColumn = New DataColumn("LocID")
            column1.DataType = System.Type.GetType("System.String")

            Dim column2 As DataColumn = New DataColumn("QRHdrID")
            column2.DataType = System.Type.GetType("System.String")

            Dim column3 As DataColumn = New DataColumn("QRPOItemHdrID")
            column3.DataType = System.Type.GetType("System.String")

            Dim column4 As DataColumn = New DataColumn("Shell")
            column1.DataType = System.Type.GetType("System.String")

            Dim column5 As DataColumn = New DataColumn("Lining")
            column2.DataType = System.Type.GetType("System.String")

            Dim column6 As DataColumn = New DataColumn("Other")
            column3.DataType = System.Type.GetType("System.String")

            Dim column7 As DataColumn = New DataColumn("Remark")
            column1.DataType = System.Type.GetType("System.String")

            Dim column8 As DataColumn = New DataColumn("DefectHdrID")
            column2.DataType = System.Type.GetType("System.String")

            Dim column9 As DataColumn = New DataColumn("recAddUser")
            column3.DataType = System.Type.GetType("System.String")

            Dim column10 As DataColumn = New DataColumn("recAddDt")
            column2.DataType = System.Type.GetType("System.String")

            Dim column11 As DataColumn = New DataColumn("recEnable")
            column3.DataType = System.Type.GetType("System.String")

            Dim column12 As DataColumn = New DataColumn("recDirty")
            column1.DataType = System.Type.GetType("System.String")

            Dim column13 As DataColumn = New DataColumn("recUser")
            column2.DataType = System.Type.GetType("System.String")

            Dim column14 As DataColumn = New DataColumn("recDt")
            column3.DataType = System.Type.GetType("System.String")

            Dim column15 As DataColumn = New DataColumn("isSelect")
            column3.DataType = System.Type.GetType("System.String")


            dsDefectDetails.Columns.Add(column1)
            dsDefectDetails.Columns.Add(column2)
            dsDefectDetails.Columns.Add(column3)
            dsDefectDetails.Columns.Add(column4)
            dsDefectDetails.Columns.Add(column5)
            dsDefectDetails.Columns.Add(column6)
            dsDefectDetails.Columns.Add(column7)
            dsDefectDetails.Columns.Add(column8)
            dsDefectDetails.Columns.Add(column9)
            dsDefectDetails.Columns.Add(column10)
            dsDefectDetails.Columns.Add(column11)
            dsDefectDetails.Columns.Add(column12)
            dsDefectDetails.Columns.Add(column13)
            dsDefectDetails.Columns.Add(column14)
            dsDefectDetails.Columns.Add(column15)

            Dim str As String = Request("hdInspectionReportEntry_ShadeInspection_SaveDtl")
            Dim str1() As String = str.Split("~")

            '   " Values ('" & Trim(strNewID) & "', '" & & "', " & _
            '              " '" & Trim(strQRHdrID) & "', '" & Trim(strQRPOItemHdrID) & "'," & _
            '             " '" & Replace(Trim(dtFabric.Rows(intLoop).Item("DefectType")), "'", "''") & "', " & _
            '            " '" & Replace(Trim(dtFabric.Rows(intLoop).Item("PointObserved")), "'", "''") & "', " & _
            '           " " & Val(dtFabric.Rows(intLoop).Item("PointPerRoll")) & ", "
            'For iCol = 1 To 10
            '    strQry &= " N'" & Replace(Trim(dtFabric.Rows(intLoop).Item("chrVal" & Format(iCol, "00"))), "'", "''") & "', "
            'Next
            'strQry &= " getdate(), getDate(), 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
            Dim Row1 As DataRow
            Row1 = dsDefectDetails.NewRow()
            Dim i As Integer = 0
            For i = 0 To str1.Length - 1
                Dim s() As String = str1(i).Split("|")

                If s.Length > 1 Then
                    Row1 = dsDefectDetails.NewRow()
                    Row1.Item("LocID") = CommonFxn.ApplicationValues.Item("Location").ToString()
                    Row1.Item("QRHdrID") = Trim(strQRHdrID).ToString()
                    Row1.Item("QRPOItemHdrID") = Trim(strQRPOItemHdrID).ToString()
                    Row1.Item("Shell") = s(2)
                    Row1.Item("Lining") = s(3)
                    Row1.Item("Other") = s(4)
                    Row1.Item("Remark") = s(5)
                    Row1.Item("DefectHdrID") = s(6)
                    Row1.Item("recAddUser") = CommonFxn.User.ID
                    Row1.Item("recAddDt") = DateTime.Now
                    Row1.Item("recEnable") = 1
                    Row1.Item("recDirty") = 1
                    Row1.Item("recUser") = CommonFxn.User.ID
                    Row1.Item("recDt") = DateTime.Now
                    Row1.Item("isSelect") = s(7)

                    dsDefectDetails.Rows.Add(Row1)
                End If
            Next
        End Sub
#End Region

        ' Added By Amit Tiwari on 05 May 2015
#Region " QR Fabric Defect List "
        Private Sub LoadQRItemDetails_DefectList()
            If Trim(strQRHdrID) = "" Then Return

            ' --------- Load Team details ---------------------------------------
            strQry = " Select DL.pRowID, ISNULL(DL.Shell,0) As Shell, ISNULL(DL.Lining,0) As Lining, ISNULL(DL.Other,0) As Other, ISNULL(DL.Remark,'') As Remark, ISNULL(GM.MainDescr,'') As Defects, DL.DefectHdrID, 1 as IsSelected, 0 as recDirty " & _
                     " From QRPOItemDtl_DefectList DL " & _
                     " Inner Join GenMst GM On GM.pGenRowID = DL.DefectHdrID And GM.GenID = '571' " & _
                     " WHERE DL.QRPOItemHdrID = '" & Trim(strQRPOItemHdrID) & "' " & _
                     "  "
            strQry += " union Select distinct 'New_' as pRowID, ISNULL('','') As Shell, ISNULL('','') As Lining, ISNULL('','') As Other, ISNULL('','') As Remark, gm.MainDescr As Defects,gm.pgenrowid as DefectHdrID, 1 as IsSelected, 0 as recDirty "
            strQry += "        From GenMst GM  where GM.GenID = '571' and gm.numval2>0  and pgenrowid NOT IN (Select DL.DefectHdrID " & _
                     " From QRPOItemDtl_DefectList DL " & _
                     " Inner Join GenMst GM On GM.pGenRowID = DL.DefectHdrID And GM.GenID = '571' " & _
                     " WHERE DL.QRPOItemHdrID = '" & Trim(strQRPOItemHdrID) & "' ) ORDER BY pRowID "
            '' ------------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            dtDefectList = DataSet.Tables(0)

            strQry = " Select *  From QRPOItemDtl_AuditList DL   WHERE DL.QRPOItemHdrID = '" + Trim(strQRPOItemHdrID) + "' AND qrhdrid ='" + strQRHdrID + "'  "
            '' ------------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            dtDefectList1 = DataSet.Tables(0)
            If DataSet.Tables(0).Rows.Count > 0 Then
                sUpdate_Dtl_Save1 = "TRUE"
            Else
                sUpdate_Dtl_Save1 = ""
            End If
        End Sub ' 06-05-2015 by vijay

        Public Sub DisplayQRItemDetails_DefectList()
            If Val(strRecType) > 0 AndAlso Val(strRecType.Substring(0, 1)) < 1 Then Exit Sub
            Dim strValue As String

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "FabricStatus1_QRParam")

            ' ================= Table Caption =======================================================
            Response.Write("<table name='tbl2' id='tbl2' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "FabricStatus1_QRParam" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgFabricStatus1_QRParam' id='exImgFabricStatus1_QRParam' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='6' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("<a id='anctblFabricStatus1_QRParam' name='anctblFabricStatus1_QRParam' " _
                        & " href='javascript:ShowTree(" & Chr(34) & "FabricStatus1_QRParam" & Chr(34) & ")' " _
                        & " class='questions Bold SmallCaps'>")
            Response.Write("DEFECT DETAILS")
            Response.Write("</a></td>")

            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver BorderLeftSilver questext2 Bold' id='exQRItemDetails_DefectList' name='exQRItemDetails_DefectList' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "none", "") & "'>")

            Response.Write("&nbsp;</td>")
            Response.Write("<input type='hidden' id='hdInspectionReportEntry_DefectList_AddRowID' name='hdInspectionReportEntry_DefectList_AddRowID' />")
            Response.Write("<input type='hidden' id='hdInspectionReportEntry_DefectList_AddRowDs' name='hdInspectionReportEntry_DefectList_AddRowDs' />")
            Response.Write("<input type='hidden' id='hdInspectionReportEntry_DefectList_SaveDtl' name='hdInspectionReportEntry_DefectList_SaveDtl' value = '' />")
            Response.Write("<input type='hidden' id='hdInspectionReportEntry_ShadeInspection_SaveDtl' name='hdInspectionReportEntry_ShadeInspection_SaveDtl' value = '' />")
            Response.Write("<input type='hidden' id='hdInspectionReportEntry_ShadeInspection_SaveDtl1' name='hdInspectionReportEntry_ShadeInspection_SaveDtl1' value = '' />")
            Response.Write("<input type='button' id='btnInspectionReportEntry_DefectList_AddRow' name='btnInspectionReportEntry_DefectList_AddRow' onclick='InspectionReportEntry_DefectList_HelpSelected()' style='width: 0px; height: 0px;display: none' />")
            Response.Write("</td>")

            ' ----- Save Button -------------------------------------------
            Response.Write("<td nowrap align='right' valign='middle' class='BorderTopSilver BorderRightSilver'>")
            If intMode > 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none; float:right;' type='button' value='Save' onclick='javascript:ClickServerSideButton(" & Chr(34) & btnSubmit.ClientID & Chr(34) & ")'/>")
            Response.Write("</td>")
            ' -------------------------------------------------------------
            ' --------------------- Added By Amit Tiwari On 05-May-2015 -------------------
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver' id='exQRItemDetails_DefectList' name='exQRItemDetails_DefectList' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")

            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='javascript:InspectionReportEntry_DefectList_OpenHelp()'>Add</a>")
            Response.Write("&nbsp;</td>")

            Response.Write("<td id = 'exQRItemDetails_DefectList' name = 'exQRItemDetails_DefectList' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' " & _
                " width = '1%' nowrap align='right' valign='middle' class='BorderRightSilver BorderLeftWhite BorderTopSilver'>&nbsp;")
            Response.Write("<a href ='javascript:jsCallMasterForm(" & Chr(34) & "GEN_NAV" & Chr(34) & "," & Chr(34) & "571" & Chr(34) & "," & Chr(34) & "25" & Chr(34) & "," & Chr(34) & "301082000" & Chr(34) & "," & Chr(34) & "" & Chr(34) & ")' class ='AncHomePage'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~40") & "</a>&nbsp;</td>")
            ' --------------------- Added By Amit Tiwari On 05-May-2015 -------------------


            ' ---- Top ----------------------------------------------------
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver BorderRightSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~39") & "</a>&nbsp;")
            Response.Write("</td>")
            ' -------------------------------------------------------------

            Response.Write("</tr>")

            Response.Write("<tr  id = 'exFabricStatus1_QRParam' name = 'exFabricStatus1_QRParam' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td colspan='11' align='center' width='100%' nowrap align='left' valign='top' class=''>")
            Response.Write("<table id='InspectionReportEntry_DefectList1_Table' name='InspectionReportEntry_DefectList1_Table' cellspacing='0' cellpadding='2' width='100%' border='0'><tr style='color: black; background-color: rgb(255, 255, 224);'>")
            Response.Write("<td  colspan='7' align='center' width='1%'  valign='middle' class='silver BorderRightWhite BorderTopSilver questext2 Bold'>")
            Response.Write("DEFECTS")
            Response.Write("</td>")
            Response.Write("<td align='Right' class='silver BorderRightWhite BorderTopSilver questext2 Bold'>")
            Response.Write("Inspection Result")
            Response.Write("</td>")
            Response.Write("<td  align='left' width='1%'  valign='middle' class='silver BorderRightWhite BorderTopSilver questext2 Bold'>")
            Response.Write(" ")
            Response.Write("<select id='cboFinalResult' onchange='javascript:getFinalResult();' class='InputBorder questext2' style='width:120px;'><option value='0'>--SELECT--</option><option value='1'>Accepted</option><option value='2'>Not Accepted</option><option value='3'>Hold</option></select><input type='hidden' id='txtcboFinalResult' name='txtcboFinalResult' value = '' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr>")
            Response.Write("<td   align='center' colspan='2' width='1%'  valign='middle' class='silver BorderRightWhite BorderTopSilver questext2 Bold'>")
            Response.Write("&nbsp;&nbsp;&nbsp;&nbsp;")
            Response.Write("</td>")
            Response.Write("<td colspan='3' align='center' width='22%'  valign='middle' class='silver BorderRightWhite BorderTopSilver questext2 Bold'>")
            Response.Write(" DEFECTS ")
            Response.Write("</td>")
            Response.Write("<td align='center'  width='19.7%' valign='middle' class='silver BorderRightWhite BorderTopSilver questext2 Bold'>")
            Response.Write("SHELL")
            Response.Write("</td>")
            Response.Write("<td align='center' width='19.8%' valign='middle' class='silver BorderRightWhite BorderTopSilver questext2 Bold'>")
            Response.Write("LINING")
            Response.Write("</td>")
            Response.Write("<td align='center' width='19.7%' valign='middle' class='silver BorderRightWhite BorderTopSilver questext2 Bold'>")
            Response.Write("OTHER")
            Response.Write("</td>")
            Response.Write("<td align='center' width='20%' valign='middle' class='silver BorderRightWhite BorderTopSilver questext2 Bold'>")
            Response.Write("REMARKS")
            Response.Write("</td>")
            Response.Write("")
            Response.Write("</tr></table>")
            Response.Write("<table id='InspectionReportEntry_DefectList_Table' name='InspectionReportEntry_DefectList_Table' cellspacing='0' cellpadding='2' width='100%' border='0'></table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='11' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '================= End - Team Details ====================================================



            'Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderRightSilver BorderTopSilver BorderLeftWhite'>")
            'Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~39") & "</a>&nbsp;")
            'Response.Write("</td>")
            '' -------------------------------------------------------------
            'Response.Write("</tr>")
            '' =======================================================================================

            'strValue = QRParamFxn.DisplayQRFabricStatus1()
            'If Trim(strValue) <> "" Then
            '    Response.Write("<tr id = 'exFabricStatus1_QRParam' name = 'exFabricStatus1_QRParam' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            '    Response.Write("<td width = '100%' colspan='10' class='BorderLeftSilver BorderRightSilver BorderTopSilver' align='center'>")

            '    Response.Write(strValue)
            '    Response.Write("</td></tr>")
            'End If

            'Response.Write("<tr><td colspan='10' nowrap align='left' class='BorderTopSilver'>&nbsp;</td></tr>")
            'Response.Write("</table>")
        End Sub '06-05-2015 by vijay

        Protected Function BuildJScript_QRItemDetails_DefectLists() As String
            Dim scScript As New System.Text.StringBuilder
            Dim strSomeScript As String
            Dim iLoop As Integer
            strSomeScript = ""

            'If dtDefectList Is Nothing Or dtDefectList.tables(0).rows.count > 0 Then
            '    dtDefectList = LoadQRParamDetails()
            'End If

            ' dtDefectList = LoadQRParamDetails()
            ' ---------- Initiate JS ----------------------------------------------------------------------
            'Page.ClientScript.RegisterClientScriptInclude("InspectionReportEntry_DefectList_JS", "Scripts/InspectionReportEntry_DefectListDivine.js")
            Page.ClientScript.RegisterClientScriptInclude("InspectionReportEntry_DefectList_JS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/QR/Scripts/InspectionReportEntry_DefectListDivine.js")

            ' ------- Fill Header Combo ---------------------------------------
            'scScript.Append(" FillComboFromArray('cboShade_InspectionResultID', InspectionResultArray, 'hdShade_InspectionResultID'); " & vbNewLine)
            ' -----------------------------------------------------------------
            strSomeScript &= "InspectionReportEntry_DefectList_setVars(" & intMode & ", " & CommonFxn.User.ScreenType & ");" & vbNewLine
            ' ------------------------------ ---------------------------------------------------------------

            ' --- Put Data ---------------------------------------------------------------------------------
            If Trim(strQRHdrID) <> "" AndAlso Not IsNothing(dtDefectList) Then
                For iLoop = 0 To dtDefectList.Rows.Count - 1
                    ' -- Put Row Data -----------------------------------------------
                    strSomeScript &= "InspectionReportEntry_DefectList_addItem( '" & Trim(dtDefectList.Rows(iLoop).Item("pRowID")) & "', " & _
                        " '" & Replace(Trim(dtDefectList.Rows(iLoop).Item("Defects")), "'", "&#39;") & "', " & _
                        " " & Val(dtDefectList.Rows(iLoop).Item("Shell")) & "," & _
                        " " & Val(dtDefectList.Rows(iLoop).Item("Lining")) & "," & _
                        " " & Val(dtDefectList.Rows(iLoop).Item("Other")) & "," & _
                        " '" & Replace(Trim(dtDefectList.Rows(iLoop).Item("Remark")), "'", "&#39;") & "', " & _
                        " '" & Replace(Trim(dtDefectList.Rows(iLoop).Item("DefectHdrID")), "'", "&#39;") & "', " & _
                        " " & Val(dtDefectList.Rows(iLoop).Item("IsSelected")) & ");" & vbNewLine
                    ' ---------------------------------------------------------------
                Next
            End If
            ' ----------------------------------------------------------------------------------------------

            ' ------- Set Index ---------------------------------------------------------------------------
            strSomeScript &= "InspectionReportEntry_DefectList_SetIndex(InspectionReportEntry_DefectList_Heading_Rows);" & vbNewLine
            strSomeScript &= "" & vbNewLine

            ' ----------------------------------------------------------------------------------------------
            Return strSomeScript
        End Function
#End Region



#Region " Product Specification "
        Private Sub LoadQRItemDetails_ProductSpecification()
            If Not blnProdSpecs Then Return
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
            If IsNothing(DataSet) OrElse DataSet.Tables.Count < 2 Then Return
            dtQRProdSpecs = DataSet.Tables(0)
            dtPOProdSpecs = DataSet.Tables(1)
        End Sub

        Public Sub DisplayQRItemDetails_ProductSpecification()
            If Not blnProdSpecs OrElse IsNothing(dtQRProdSpecs) OrElse IsNothing(dtPOProdSpecs) OrElse dtPOProdSpecs.Rows.Count < 1 Then Return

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
            Response.Write("<td nowrap colspan='5' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='anctblQRItemDetails_ProdSpecs' name='anctblQRItemDetails_ProdSpecs' " & _
                " href='javascript:ShowTreeByID(" & Chr(34) & "QRItemDetails_ProdSpecs" & Chr(34) & ")' " & _
                " class='questions Bold SmallCaps'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~257"))
            If Not IsNothing(dtQRProdSpecs) Then If dtQRProdSpecs.Rows.Count > 0 Then Response.Write(" [" & Format(dtQRProdSpecs.Rows.Count, "##,##0") & "]")
            Response.Write("</a></td>")

            ' ----- Save Button -------------------------------------------
            Response.Write("<td nowrap align='right' valign='middle' class='BorderTopSilver BorderRightSilver'>")
            If intMode > 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none; float:right;' type='button' value='Save' onclick='javascript:ClickServerSideButton(" & Chr(34) & btnSubmit.ClientID & Chr(34) & ")'/>")
            Response.Write("</td>")
            ' -------------------------------------------------------------
            ' ---- Inspection Results -------------------------------------
            Response.Write("<td nowrap width='1%' id='exQRItemDetails_ProdSpecs_0' name='exQRItemDetails_ProdSpecs_0' align='right' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "GEN025" & Chr(34) & "," & Chr(34) & "530" & Chr(34) & ")' class='questions Bold'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~136") & "</a>&nbsp;</td>")

            Response.Write("<td width='1%' nowrap id='exQRItemDetails_ProdSpecs_1' name='exQRItemDetails_ProdSpecs_1' align='left' valign='middle' class='BorderTopSilver BorderLeftWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            DisplayHTMLCombo("ProductSpecification_InspectionResultID", "100px")
            Response.Write("</td>")
            ' -------------------------------------------------------------

            ' ---- Top ----------------------------------------------------
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderRightSilver BorderTopSilver BorderLeftWhite'>")
            If intMode > 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none; float:right;' type='button' value='Save' onclick='javascript:ClickServerSideButton(" & Chr(34) & btnSubmit.ClientID & Chr(34) & ")'/>")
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
            Response.Write("<a class='AncHomePage' href='javascript:jsCallMasterForm(" & Chr(34) & "GEN_ENTRY" & Chr(34) & ", " & Chr(34) & "035" & Chr(34) & ", " & Chr(34) & "05" & Chr(34) & ", " & Chr(34) & "301085000" & Chr(34) & ", " & Chr(34) & Trim(dtQRItemHdr.Rows(0).Item("ProdID")) & Chr(34) & ")' >")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~314") & "</a>&nbsp;</td>")

            ' Specification
            Response.Write("<td width='28%' align='left' valign='top' class='BorderRightSilver BorderTopSilver silver questext2 Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~54") & "&nbsp;</td>")

            ' Finding
            Response.Write("<td width='30%' align='left' valign='top' class='BorderRightSilver BorderTopSilver questext2 silver Bold'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~233") & "&nbsp;</td>")

            ' Sample Size
            Response.Write("<td width='10%' align='left' valign='top' class='BorderRightSilver BorderTopSilver questext2 silver Bold'>")
            Response.Write("<a class='AncHomePage' href='javascript:jsCallMasterForm(" & Chr(34) & "320" & Chr(34) & ", " & Chr(34) & Chr(34) & ")' >&nbsp;" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~231"), " ", "<br />") & "&nbsp;</a>")
            Response.Write("</td>")

            ' Result
            Response.Write("<td width='10%' align='left' valign='top' class='BorderTopSilver questext2 silver Bold'>")
            Response.Write("<a class='AncHomePage' href='javascript:jsCallMasterForm(" & Chr(34) & "GEN025" & Chr(34) & ", " & Chr(34) & "530" & Chr(34) & ")' >&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~136") & "&nbsp;</a>")
            Response.Write("</td>")

            Response.Write("</tr>")
            ' -------------------------------------------------------

            Dim iLoop, iSr, iValue As Integer
            Dim sProdSpecID, sValue, strOnChange As String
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
                    Response.Write("<td nowrap width='1%' align='right'  valign='top' class='BorderRight" & IIf(blnPrinted, "", " BorderTop") & " questext2'>")
                    If Not blnPrinted Then
                        Response.Write("" & (iSr + 1) & ".")
                        sValue = "" : If drQRProdSpecs.Length > 0 Then sValue = Trim(drQRProdSpecs(0).Item("pRowID"))
                        Response.Write("<input type='hidden' id='hdInspectionReportEntry_ProdSpecs_RowID_" & iSr & "' name='hdInspectionReportEntry_ProdSpecs_RowID_" & iSr & "' value='" & Trim(sValue) & "' /> ")
                        Response.Write("<input type='hidden' id='hdInspectionReportEntry_ProdSpecs_ProdSpecsID_" & iSr & "' name='hdInspectionReportEntry_ProdSpecs_ProdSpecsID_" & iSr & "' value='" & Trim(sProdSpecID) & "' /> ")
                    End If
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
                        Response.Write("<input type='text' id='txtInspectionReportEntry_ProdSpecs_Finding_" & iSr & "' name='txtInspectionReportEntry_ProdSpecs_Finding_" & iSr & "' " & _
                            " value ='" & FrontObject.FixJSText(sValue) & "' " & IIf(intMode > 0, "", " readOnly ") & " " & _
                            " class='InputNoBorder questext2 Bold' style='width:96%;text-align:left;background-color:transparent;' />")
                    Else : Response.Write("&nbsp;")
                    End If
                    Response.Write("</td>")

                    ' Sample Size 
                    Response.Write("<td width='10%' align='left' valign='top' class='BorderRight" & IIf(blnPrinted, "", " BorderTop") & " questext2' >")
                    If Not blnPrinted Then
                        sValue = "" : iValue = 0
                        If drQRProdSpecs.Length > 0 Then
                            sValue = Trim(drQRProdSpecs(0).Item("SampleSizeID"))
                            iValue = Val(drQRProdSpecs(0).Item("SampleSizeIDValue"))
                        Else : sValue = sDefaultSampleSize
                        End If

                        If blnSampleSizeCode Then
                            strOnChange = "jsChangeSampleSizeByID(" & Chr(34) & "InspectionReportEntry_ProdSpecs_SampleSizeID" & Chr(34) & ", " & iSr & ")"
                        Else : strOnChange = "SetComboBoxByID(" & Chr(34) & "cboInspectionReportEntry_ProdSpecs_SampleSizeID_" & iSr & Chr(34) & "," & Chr(34) & "hdInspectionReportEntry_ProdSpecs_SampleSizeID_" & iSr & Chr(34) & ", " & Chr(34) & Chr(34) & ")"
                        End If
                        Response.Write("<select id='cboInspectionReportEntry_ProdSpecs_SampleSizeID_" & iSr & "' name='cboInspectionReportEntry_ProdSpecs_SampleSizeID_" & iSr & "' " & _
                             " " & IIf(intMode > 0, " onchange='" & strOnChange & "'  ", " disabled ") & " class='InputBorder questext2' style='width:120px;'></select>")

                        Response.Write("<input type='text' id='txtInspectionReportEntry_ProdSpecs_SampleSizeIDValue_" & iSr & "' name='txtInspectionReportEntry_ProdSpecs_SampleSizeIDValue_" & iSr & "' maxlength='10' " & _
                                " value='" & Format(iValue, 0) & "' " & IIf(intMode > 0, "onblur='checkNumeric(this,0)'", " readOnly ") & "  " & _
                                " class='" & IIf(intMode > 0, " InputBorder ", " InputNoBorder ") & " questext2' " & _
                                " style='width:40px;text-align:right;background-color:transparent;" & IIf(blnSampleSizeCode AndAlso Trim(sValue) = "" AndAlso Val(iValue) > 0, "", "display:none;") & "' />")
                        Response.Write("<input type='hidden' id='hdInspectionReportEntry_ProdSpecs_SampleSizeID_" & iSr & "' name='hdInspectionReportEntry_ProdSpecs_SampleSizeID_" & iSr & "' value='" & Trim(sValue) & "' />")

                    Else : Response.Write("&nbsp;")
                    End If

                    Response.Write("</td>")

                    ' Result
                    Response.Write("<td width='10%' align='left' valign='top' class='" & IIf(blnPrinted, "", " BorderTop") & " questext2'>")
                    If Not blnPrinted Then
                        sValue = ""
                        If drQRProdSpecs.Length > 0 Then
                            sValue = Trim(drQRProdSpecs(0).Item("InspectionResultID"))
                        Else : sValue = sDefaultInspResult
                        End If

                        strOnChange = "SetComboBoxByID(" & Chr(34) & "cboInspectionReportEntry_ProdSpecs_Result_" & iSr & Chr(34) & "," & Chr(34) & "hdInspectionReportEntry_ProdSpecs_Result_" & iSr & Chr(34) & ", " & Chr(34) & Chr(34) & ")"
                        Response.Write("<select id='cboInspectionReportEntry_ProdSpecs_Result_" & iSr & "' name='cboInspectionReportEntry_ProdSpecs_Result_" & iSr & "' " & _
                             " " & IIf(intMode > 0, " onchange='" & strOnChange & "'  ", " disabled ") & " class='InputBorder questext2' style='width:120px;'></select>")
                        Response.Write("<input type='hidden' id='hdInspectionReportEntry_ProdSpecs_Result_" & iSr & "' name='hdInspectionReportEntry_ProdSpecs_Result_" & iSr & "' value='" & Trim(sValue) & "' />")

                    Else : Response.Write("&nbsp;")
                    End If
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


            ' ---- Remarks ------------------------------------------------
            iLoop += 4
            Response.Write("<tr id = 'exQRItemDetails_ProdSpecs_" & iLoop & "' name = 'exQRItemDetails_ProdSpecs_" & iLoop & "' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td colspan='10' align='left' class='BorderLeftSilver BorderRightSilver BorderTop questext2 Bold'>")
            Response.Write("&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~52") & "&nbsp;</td>")
            Response.Write("</tr>")

            iLoop += 1
            Response.Write("<tr id = 'exQRItemDetails_ProdSpecs_" & iLoop & "' name = 'exQRItemDetails_ProdSpecs_" & iLoop & "' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderLeftSilver'>&nbsp;</td>")
            Response.Write("<td colspan='9' align='left' class='BorderRightSilver questions'>")
            Response.Write("<textarea id='txtProductSpecification_Remark' name='txtProductSpecification_Remark' class='InputBorder questext2' style='width:100%' rows='4' cols='150' " & IIf(intMode > 0, "", " readOnly ") & ">" & Trim(dtQRItemHdr.Rows(0).Item("ProductSpecification_Remark")) & "</textarea>")
            Response.Write("</td>")
            Response.Write("</tr>")
            iLoop += 1
            ' -------------------------------------------------------------
            Response.Write("<td colspan='10' nowrap align='left' class='BorderTopSilver FourPX'>")
            Response.Write("<input type='hidden' id='hdQRItemDetails_ProdSpecs_Length' name='hdQRItemDetails_ProdSpecs_Length' value='" & iLoop & "' />")
            Response.Write("<input type='hidden' id='hdQRItemDetails_ProdSpecs_EditableRows' name='hdQRItemDetails_ProdSpecs_EditableRows' value='" & iSr & "' />")
            Response.Write("<input type='hidden' id='hdQRItemDetails_ProdSpecs_Save' name='hdQRItemDetails_ProdSpecs_Save' value='' />")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            Response.Write("</table>")
        End Sub

        Private Function BuildJScript_QRItemDetails_ProductSpecification() As System.Text.StringBuilder
            If Not blnProdSpecs OrElse IsNothing(dtQRProdSpecs) Then Return New Text.StringBuilder("")

            Dim scScript As New System.Text.StringBuilder

            '-----------Load Combo -----------------------------------------------
            scScript.Append(" FillComboFromArray('cboProductSpecification_InspectionResultID', InspectionResultArray, 'hdProductSpecification_InspectionResultID'); " & vbNewLine)

            scScript.Append("FillComboStringByID('drpGptReport_Shell','Pass~0|Fail~1|Not Required~2','','');" & vbNewLine)
            scScript.Append("FillComboStringByID('drpGptReport_Lining','Pass~0|Fail~1|Not Required~2','','');" & vbNewLine)
            scScript.Append("FillComboStringByID('drpGptReport_Other','Pass~0|Fail~1|Not Required~2','','');" & vbNewLine)
            scScript.Append("FillComboStringByID('drpFptReport_Shell','Pass~0|Fail~1|Not Required~2','','');" & vbNewLine)
            scScript.Append("FillComboStringByID('drpFptReport_Lining','Pass~0|Fail~1|Not Required~2','','');" & vbNewLine)
            scScript.Append("FillComboStringByID('drpFptReport_Other','Pass~0|Fail~1|Not Required~2','','');" & vbNewLine)

            'scScript.Append("FillComboStringByID('drpShrinkage_Shell','Acceptable~0|Not Acceptable~1','','');" & vbNewLine)
            'scScript.Append("FillComboStringByID('drpShrinkage_Lining','Acceptable~0|Not Acceptable~1','','');" & vbNewLine)
            'scScript.Append("FillComboStringByID('drpShrinkage_Other','Acceptable~0|Not Acceptable~1','','');" & vbNewLine)
            'scScript.Append("FillComboStringByID('drpBowing_Shell','Acceptable~0|Not Acceptable~1','','');" & vbNewLine)
            'scScript.Append("FillComboStringByID('drpBowing_Lining','Acceptable~0|Not Acceptable~1','','');" & vbNewLine)
            'scScript.Append("FillComboStringByID('drpBowing_Other','Acceptable~0|Not Acceptable~1','','');" & vbNewLine)
            'scScript.Append("FillComboStringByID('drpCenterSalwage_Shell','Acceptable~0|Not Acceptable~1','','');" & vbNewLine)
            'scScript.Append("FillComboStringByID('drpCenterSalwage_Lining','Acceptable~0|Not Acceptable~1','','');" & vbNewLine)
            'scScript.Append("FillComboStringByID('drpCenterSalwage_Other','Acceptable~0|Not Acceptable~1','','');" & vbNewLine)
            'scScript.Append("FillComboStringByID('drpFabricHowls_Shell','Acceptable~0|Not Acceptable~1','','');" & vbNewLine)
            'scScript.Append("FillComboStringByID('drpFabricHowls_Lining','Acceptable~0|Not Acceptable~1','','');" & vbNewLine)
            'scScript.Append("FillComboStringByID('drpFabricHowls_Other','Acceptable~0|Not Acceptable~1','','');" & vbNewLine)
            'scScript.Append("FillComboStringByID('drpSlubs_Shell','Acceptable~0|Not Acceptable~1','','');" & vbNewLine)
            'scScript.Append("FillComboStringByID('drpSlubs_Lining','Acceptable~0|Not Acceptable~1','','');" & vbNewLine)
            'scScript.Append("FillComboStringByID('drpSlubs_Other','Acceptable~0|Not Acceptable~1','','');" & vbNewLine)
            'scScript.Append("FillComboStringByID('drpShadeVariation_Shell','Acceptable~0|Not Acceptable~1','','');" & vbNewLine)
            'scScript.Append("FillComboStringByID('drpShadeVariation_Lining','Acceptable~0|Not Acceptable~1','','');" & vbNewLine)
            'scScript.Append("FillComboStringByID('drpShadeVariation_Other','Acceptable~0|Not Acceptable~1','','');" & vbNewLine)
            'scScript.Append("FillComboStringByID('drpColorFastness_Shell','Acceptable~0|Not Acceptable~1','','');" & vbNewLine)
            'scScript.Append("FillComboStringByID('drpColorFastness_Lining','Acceptable~0|Not Acceptable~1','','');" & vbNewLine)
            'scScript.Append("FillComboStringByID('drpColorFastness_Other','Acceptable~0|Not Acceptable~1','','');" & vbNewLine)
            'scScript.Append("FillComboStringByID('drpMisprint_Shell','Acceptable~0|Not Acceptable~1','','');" & vbNewLine)
            'scScript.Append("FillComboStringByID('drpMisprint_Lining','Acceptable~0|Not Acceptable~1','','');" & vbNewLine)
            'scScript.Append("FillComboStringByID('drpMisprint_Other','Acceptable~0|Not Acceptable~1','','');" & vbNewLine)
            'scScript.Append("FillComboStringByID('drpPilling_Shell','Acceptable~0|Not Acceptable~1','','');" & vbNewLine)
            'scScript.Append("FillComboStringByID('drpPilling_Lining','Acceptable~0|Not Acceptable~1','','');" & vbNewLine)
            'scScript.Append("FillComboStringByID('drpPilling_Other','Acceptable~0|Not Acceptable~1','','');" & vbNewLine)


            scScript.Append(" jsFillQRItemDetails_ProductSpecificationCombo(); " & vbNewLine)
            scScript.Append("function jsFillQRItemDetails_ProductSpecificationCombo() { " & vbNewLine)
            scScript.Append("   var i, ilength; " & vbNewLine)
            scScript.Append("   ilength = getInteger(GetValueByID('hdQRItemDetails_ProdSpecs_EditableRows', '')); " & vbNewLine)
            scScript.Append("   for(i=0; i < ilength; i++) { " & vbNewLine)
            scScript.Append("       FillComboFromArray('cboInspectionReportEntry_ProdSpecs_SampleSizeID_' + i, SampleSizeIDArray,'hdInspectionReportEntry_ProdSpecs_SampleSizeID_' + i, '', " & IIf(blnSampleSizeCode, "'txtInspectionReportEntry_ProdSpecs_SampleSizeIDValue_' + i", "''") & "); " & vbNewLine)
            scScript.Append("       FillComboFromArray('cboInspectionReportEntry_ProdSpecs_Result_' + i, InspectionResultArray,'hdInspectionReportEntry_ProdSpecs_Result_' + i); " & vbNewLine)
            scScript.Append("   } // for" & vbNewLine)
            scScript.Append(" }" & vbNewLine)
            '-----------------------------------------------------------------------

            ' ------- Get Object Values to Save -------------------------------------
            scScript.Append(" function InspectionReportEntry_ProductSpecification_Save() { " & vbNewLine)
            scScript.Append("    var i, ilength, sSaveStr='', jFldSep = '!~|'; " & vbNewLine)
            scScript.Append("   ilength = getInteger(GetValueByID('hdQRItemDetails_ProdSpecs_EditableRows', '')); " & vbNewLine)
            scScript.Append("   for (i = 0; i < ilength; i++) { " & vbNewLine)
            scScript.Append("      sSaveStr += (IsBlank(sSaveStr) ? '' : '|~!') " & vbNewLine)
            scScript.Append("            + GetValueByID('hdInspectionReportEntry_ProdSpecs_RowID_' + i, '') " & vbNewLine)
            scScript.Append("            + jFldSep + GetValueByID('hdInspectionReportEntry_ProdSpecs_ProdSpecsID_' + i, '')" & vbNewLine)
            scScript.Append("            + jFldSep + GetValueByID('txtInspectionReportEntry_ProdSpecs_Finding_' + i, '')" & vbNewLine)
            scScript.Append("            + jFldSep + GetValueByID('hdInspectionReportEntry_ProdSpecs_SampleSizeID_' + i, '')" & vbNewLine)
            scScript.Append("            + jFldSep + getNumeric(jsGetSampleSizeValue('InspectionReportEntry_ProdSpecs_SampleSizeID', i)) " & vbNewLine)
            scScript.Append("            + jFldSep + GetValueByID('hdInspectionReportEntry_ProdSpecs_Result_' + i, '');" & vbNewLine)
            scScript.Append("    } // for " & vbNewLine)
            scScript.Append("    SetValueByID('hdQRItemDetails_ProdSpecs_Save','',sSaveStr); " & vbNewLine)
            scScript.Append("    return true; 	 " & vbNewLine)
            scScript.Append(" } " & vbNewLine)
            '------------------------------------------------------------------------

            Return scScript
        End Function

        Private Sub GetQRItemDetails_ProductSpecification()
            If Not blnProdSpecs OrElse IsNothing(dtQRProdSpecs) Then Return

            Dim ndrDetails, drDetails() As DataRow
            Dim arrDetails(), arrRowDetail() As String
            Dim intCount As Integer

            ' ------- GET Header Details --------------------------------------
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "ProductSpecification_InspectionResultID", Trim(Request("hdProductSpecification_InspectionResultID")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "ProductSpecification_Remark", Trim(Request("txtProductSpecification_Remark")), False)
            ' -----------------------------------------------------------------

            ' ------- GET Product Specification -------------------------------
            arrRowDetail = Split(Request("hdQRItemDetails_ProdSpecs_Save"), "|~!")
            If IsNothing(arrRowDetail) Then Exit Sub

            For intCount = 0 To arrRowDetail.Length - 1
                arrDetails = Split(arrRowDetail(intCount), "!~|")
                If arrDetails.Length < 6 Then ReDim Preserve arrDetails(5)
                drDetails = dtQRProdSpecs.Select("ProdSpecsID = '" & Trim(arrDetails(1)) & "'")

                If drDetails.Length < 1 Then
                    ndrDetails = dtQRProdSpecs.NewRow()
                    ndrDetails("pRowID") = ""
                    ndrDetails("ProdSpecsID") = Trim(arrDetails(1))
                    ndrDetails("ProdSpecsFinding") = Trim(arrDetails(2))
                    ndrDetails("SampleSizeID") = Trim(arrDetails(3))
                    ndrDetails("SampleSizeIDValue") = Val(arrDetails(4))
                    ndrDetails("InspectionResultID") = Trim(arrDetails(5))
                    ndrDetails("recDirty") = 1
                    dtQRProdSpecs.Rows.Add(ndrDetails)
                Else
                    If Trim(drDetails(0).Item("ProdSpecsFinding")) <> Trim(arrDetails(2)) _
                            Or Trim(drDetails(0).Item("SampleSizeID")) <> Trim(arrDetails(3)) _
                            Or Val(drDetails(0).Item("SampleSizeIDValue")) <> Val(arrDetails(4)) _
                            Or Trim(drDetails(0).Item("InspectionResultID")) <> Trim(arrDetails(5)) Then
                        drDetails(0)("ProdSpecsFinding") = Trim(arrDetails(2))
                        drDetails(0)("SampleSizeID") = Trim(arrDetails(3))
                        drDetails(0)("SampleSizeIDValue") = Val(arrDetails(4))
                        drDetails(0)("InspectionResultID") = Trim(arrDetails(5))
                        drDetails(0)("recDirty") = 1
                    End If
                End If
            Next
            ' -----------------------------------------------------------------
        End Sub

        Private Function SaveQRItemDetails_ProductSpecification(ByRef strQryUpdate As String) As Boolean
            If Not blnProdSpecs OrElse IsNothing(dtQRProdSpecs) Then Return True
            Dim strNewID As String

            ' ------- Query to Save Header Details ----------------------------
            strQryUpdate &= " ProductSpecification_InspectionResultID = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("ProductSpecification_InspectionResultID")) = "", "NULL", "'" & Trim(dtQRItemHdr.Rows(0).Item("ProductSpecification_InspectionResultID")) & "'") & ", " & _
                " ProductSpecification_Remark = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("ProductSpecification_Remark")) = "", "NULL", "N'" & Replace(Trim(dtQRItemHdr.Rows(0).Item("ProductSpecification_Remark")), "'", "''") & "'") & ", "
            ' -----------------------------------------------------------------

            ' ------- Save Product Specification ---------------------------------
            strNewID = ""
            For intLoop = 0 To dtQRProdSpecs.Rows.Count - 1
                If Val(dtQRProdSpecs.Rows(intLoop).Item("recDirty")) < 1 Then Continue For

                strNewID = Trim(dtQRProdSpecs.Rows(intLoop).Item("pRowID"))
                If strNewID = "" Then
                    If Trim(dtQRProdSpecs.Rows(intLoop).Item("ProdSpecsFinding")) <> "" Then       ' Insert
                        strNewID = CommonFxn.GenerateNewID("QRPOItemDtl_ProdSpecs")
                        strQry = "INSERT INTO QRPOItemDtl_ProdSpecs " & _
                            " (pRowID, LocID, QRHdrID, QRPOItemHdrID, ProdSpecsID, " & _
                            " SampleSizeID, SampleSizeValue, InspectionResultID, Descr, " & _
                            " recAddDt, recDt, recEnable, recDirty, recAddUser, recUser) " & _
                            " Values ('" & Trim(strNewID) & "', " & _
                            " '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & Trim(strQRHdrID) & "', '" & Trim(strQRPOItemHdrID) & "'," & _
                            " '" & Trim(dtQRProdSpecs.Rows(intLoop).Item("ProdSpecsID")) & "', " & _
                            " " & IIf(Trim(dtQRProdSpecs.Rows(intLoop).Item("SampleSizeID")) = "", "NULL", "'" & Trim(dtQRProdSpecs.Rows(intLoop).Item("SampleSizeID")) & "'") & ",  " & _
                            " " & IIf(Val(dtQRProdSpecs.Rows(intLoop).Item("SampleSizeIDValue")) <= 0, "NULL", Val(dtQRProdSpecs.Rows(intLoop).Item("SampleSizeIDValue"))) & ",  " & _
                            " " & IIf(Trim(dtQRProdSpecs.Rows(intLoop).Item("InspectionResultID")) = "", "NULL", "'" & Trim(dtQRProdSpecs.Rows(intLoop).Item("InspectionResultID")) & "'") & ",  " & _
                            " N'" & Replace(Trim(dtQRProdSpecs.Rows(intLoop).Item("ProdSpecsFinding")), "'", "''") & "', " & _
                            " getdate(), getDate(), 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    End If
                Else
                    If Trim(dtQRProdSpecs.Rows(intLoop).Item("ProdSpecsFinding")) <> "" Then       ' Update
                        strQry = "UPDATE QRPOItemDtl_ProdSpecs SET " & _
                            " SampleSizeID = " & IIf(Trim(dtQRProdSpecs.Rows(intLoop).Item("SampleSizeID")) = "", "NULL", "'" & Trim(dtQRProdSpecs.Rows(intLoop).Item("SampleSizeID")) & "'") & ",  " & _
                            " SampleSizeValue = " & IIf(Val(dtQRProdSpecs.Rows(intLoop).Item("SampleSizeIDValue")) <= 0, "NULL", Val(dtQRProdSpecs.Rows(intLoop).Item("SampleSizeIDValue"))) & ",  " & _
                            " InspectionResultID = " & IIf(Trim(dtQRProdSpecs.Rows(intLoop).Item("InspectionResultID")) = "", "NULL", "'" & Trim(dtQRProdSpecs.Rows(intLoop).Item("InspectionResultID")) & "'") & ",  " & _
                            " Descr = N'" & Replace(Trim(dtQRProdSpecs.Rows(intLoop).Item("ProdSpecsFinding")), "'", "''") & "', " & _
                            " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                            " WHERE pRowID = '" & dtQRProdSpecs.Rows(intLoop).Item("pRowID") & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    Else                                                                ' Delete
                        strQry = " Delete QRPOItemDtl_ProdSpecs Where pRowID = '" & dtQRProdSpecs.Rows(intLoop).Item("pRowID") & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    End If
                End If
            Next
            ' --------------------------------------------------------------------

            Return True
        End Function
#End Region

#Region " More Parameters "
        Private Sub LoadQRItemDetails_MoreParameters()
            If intMoreParamFormat < 1 Then Return
            Dim sSql As String

            '----- Load Parameter Defination ----------------------------------
            sSql = " SELECT GroupID, GroupDescr, SubGroupID, SubGroupDescr, ObjType, ISNULL(Options,'') As Options, " & _
                " ISNULL(AdditionalSetting,'') AS AdditionalSetting, pRowID As MoreParamHdrRowID, " & _
                "   ISNULL((SELECT COUNT(*) FROM QRPOItemMoreParamDtl d Where d.QRPOItemMoreParamHdrID = QRPOItemMoreParamHdr.pRowID),0) As DtlCount " & _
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
                "			UNION			" & _
                "   SELECT '' As pRowID, sysDtl.pRowID As MoreParamDtlRowID, sysHdr.pRowID As MoreParamHdrRowID, " & _
                "   sysDtl.ObjectID As ObjectID, ISNULL(sysDtl.ObjectDescr,'') As sysObjectDescr, " & _
                "   ISNULL(sysDtl.ObjectDescr,'') As ObjectDescr, ISNULL(sysDtl.AddOnInfo,'') As AddOnInfo, " & _
                "   CONVERT(INT, ISNULL(sysDtl.DefaultValue, 0)) As numVal, '' As chrVal1, '' As chrVal2, " & _
                "   sysDtl.Seq, 0 As recDirty" & _
                "   FROM QRPOItemMoreParamDtl sysDtl" & _
                "   INNER JOIN QRPOItemMoreParamHdr sysHdr on sysHdr.pRowID = sysDtl.QRPOItemMoreParamHdrID " & _
                "   WHERE sysDtl.recEnable > 0 " & _
                "      AND sysDtl.pRowID NOT IN (SELECT Dtl.QRPOItemMoreParamDtlID " & _
                "							    FROM QRPOItemMoreParamDtl_Save Dtl " & _
                "							    INNER JOIN QRPOItemMoreParamHdr sysHdr1 on sysHdr1.pRowID = Dtl.QRPOItemMoreParamHdrID " & _
                "							    WHERE Dtl.QRPOItemHdrID = '" & Trim(strQRPOItemHdrID) & "' AND Dtl.QRPOItemMoreParamDtlID = sysDtl.pRowID " & _
                "			)" & _
                "       AND sysHdr.Format = " & intMoreParamFormat & " " & _
                "       AND (ISNULL(sysHdr.ActivityType,'') = '' OR PATINDEX('%|" & Trim(dtHdr.Rows(0).Item("ActivityID")) & "|%', ISNULL(sysHdr.ActivityType,'')) > 0) " & _
                " ) v " & _
                " ORDER BY v.MoreParamHdrRowID, v.Seq "
            DataSet = CommonFxn.GetData(sSql)
            dtQRMoreParam = DataSet.Tables(0)


            '------------------------------------------------------------------
        End Sub

        Public Sub DisplayQRItemDetails_MoreParameters()
            If intMoreParamFormat < 1 OrElse IsNothing(dtQRMoreParamSpecs) OrElse dtQRMoreParamSpecs.Rows.Count < 1 OrElse IsNothing(dtQRMoreParam) Then Return
            Dim strGroupType, strGroupID, strGroupDescr, strSubGroupID, strSubGroupDescr, strURL, strValue, strValue2 As String
            Dim iCount As Integer

            ' ================= Table Caption =======================================================
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "QRItemDetails_MoreParameters")
            Response.Write("<table name='exHdrQRItemDetails_MoreParameters' id='exHdrQRItemDetails_MoreParameters' " & _
                " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " & _
                " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='Left' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                " onclick='ShowTreeByID(" & Chr(34) & "QRItemDetails_MoreParameters" & Chr(34) & ")' " & _
                " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                        & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                " name='exImgQRItemDetails_MoreParameters' id='exImgQRItemDetails_MoreParameters' />")
            Response.Write("&nbsp;<a id='anctblQRItemDetails_MoreParameters' name='anctblQRItemDetails_MoreParameters' " & _
                 " href='javascript:ShowTreeByID(" & Chr(34) & "QRItemDetails_MoreParameters" & Chr(34) & ")' " & _
                 " class='questions Bold SmallCaps'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~158"))
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='8' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("</td>")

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
                           " class='BorderLeftSilver BorderRightSilver BorderBottomSilver' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            intLoop = 0 : strGroupType = "" : strGroupID = "" : strSubGroupID = "" : strSubGroupDescr = ""

            ' ----- Tabs --------------------------------------------------
            Response.Write("<!--===== TabList Div =====================================================================================-->")
            Response.Write("<div style='padding:0 4px 0 4px;'>")
            Response.Write(" <table border='0' cellpadding='0' cellspacing='0' width='100%'> ")
            Response.Write("  <tr>")
            Response.Write("   <td style='width:980px;'>")
            Response.Write("    <div class='tablist' style='" & IIf(IsTabView = 0, "display:none;", "") & "width:980px;'>")
            Response.Write("     <ul id='tabUL2'>")

            While intLoop < dtQRMoreParamSpecs.Rows.Count
                strGroupID = Trim(dtQRMoreParamSpecs.Rows(intLoop).Item("GroupID"))
                strGroupDescr = Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "61~" & Trim(strGroupID) & "00"))
                Response.Write("      <li><a id ='exHdrQRItemDetails_GroupMoreParam" & strGroupID & "_a' onclick='MakeMeSelected(this.id," & Chr(34) & "exHdrQRItemDetails_GroupMoreParam" & strGroupID & Chr(34) & ");'>")
                Response.Write("        <strong>" & strGroupDescr & "</strong></a></li>")
                Do While intLoop < dtQRMoreParamSpecs.Rows.Count AndAlso strGroupID = Trim(dtQRMoreParamSpecs.Rows(intLoop).Item("GroupID"))
                    intLoop += 1
                Loop
            End While

            Response.Write("     </ul>")
            Response.Write("    </div>")
            Response.Write("   </td>")
            Response.Write("   <td class='scrollBtnContainer' align='left' style='display:none;' valign='bottom'>")
            Response.Write("    <span class='exHdrbtnScrollLeft' style='display:none;' onmousedown='javascript:scrollTab(" & Chr(34) & "tabUL2" & Chr(34) & "," & Chr(34) & "left" & Chr(34) & ")'></span>")
            Response.Write("    <span class='exHdrbtnScrollRight' style='display:none;' onmousedown='javascript:scrollTab(" & Chr(34) & "tabUL2" & Chr(34) & "," & Chr(34) & "Right" & Chr(34) & ")'></span>")
            Response.Write("   </td>")
            Response.Write("  </tr>")
            Response.Write(" </table>")
            Response.Write("</div>")
            Response.Write("<!--===== TabList Container Div Start =====================================================================-->")
            Response.Write("<div class='tablistContainer' style='" & IIf(IsTabView = 0, "border:0; margin:0; padding:0;", "") & "'>")

            intLoop = 0 : strGroupID = "" : strSubGroupDescr = ""
            While intLoop < dtQRMoreParamSpecs.Rows.Count
                iCount = 0 : strGroupID = Trim(dtQRMoreParamSpecs.Rows(intLoop).Item("GroupID"))
                'strGroupDescr = Trim(dtQRMoreParamSpecs.Rows(intLoop).Item("GroupDescr"))
                strGroupDescr = Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "61~" & Trim(strGroupID) & "00"))

                '============== Heading Group ==========================================================
                Response.Write("<table name='exHdrQRItemDetails_GroupMoreParam" & strGroupID & "' id='exHdrQRItemDetails_GroupMoreParam" & strGroupID & "' " _
                    & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
                ' -- Plus / Minus Icon --------------------------------------------------------
                Response.Write("<tr class='lightsilver' height='24'>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
                Response.Write("&nbsp;<img style='cursor: pointer' " & _
                        " onclick='ShowTreeByID(" & Chr(34) & "QRItemDetails_GroupMoreParam" & strGroupID & Chr(34) & ")' " & _
                        " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/plus.gif' " & _
                        " name='exImgQRItemDetails_GroupMoreParam" & strGroupID & "' id='exImgQRItemDetails_GroupMoreParam" & strGroupID & "' />")
                Response.Write("</td>")
                ' -----------------------------------------------------------------------------

                ' -- Group Caption ------------------------------------------------------------
                Response.Write("<td nowrap colspan='8' align='left' valign='middle' class='BorderTopSilver '>")
                Response.Write("&nbsp;<a id='anctblQRItemDetails_GroupMoreParam" & strGroupID & "' name='anctblQRItemDetails_GroupMoreParam" & strGroupID & "' " & _
                     " href='javascript:ShowTreeByID(" & Chr(34) & "QRItemDetails_GroupMoreParam" & strGroupID & Chr(34) & ")' " & _
                     " class='questions Bold SmallCaps'>")
                Response.Write(strGroupDescr)
                Response.Write("</a>")
                Response.Write("</td>")
                Response.Write("<td nowrap align='right' valign='middle' class='BorderTopSilver BorderRightSilver'>")
                If intMode > 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none; float:right;' type='button' value='Save' onclick='javascript:ClickServerSideButton(" & Chr(34) & btnSubmit.ClientID & Chr(34) & ")'/>")
                Response.Write("</td>")
                ' -----------------------------------------------------------------------------

                Response.Write("</tr>")
                '=======================================================================================
                Do While intLoop < dtQRMoreParamSpecs.Rows.Count AndAlso strGroupID = Trim(dtQRMoreParamSpecs.Rows(intLoop).Item("GroupID"))
                    strSubGroupID = Trim(dtQRMoreParamSpecs.Rows(intLoop).Item("SubGroupID"))
                    ' strSubGroupDescr = Trim(dtQRMoreParamSpecs.Rows(intLoop).Item("SubGroupDescr"))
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

                    strValue = Trim(dtQRMoreParamSpecs.Rows(intLoop).Item("Options"))
                    If InStr("____RDL_DSR___RDL_DSR_HD____RDL_DSR_ICO____RDL_DSR_TXT____RDL_COLOR_CODE____", "__" & Trim(dtQRMoreParamSpecs.Rows(intLoop).Item("ObjType")) & "__") > 0 Then
                        strValue = GetMoreParam_OptionList(strValue)
                    End If

                    '============= Add Button ==============================================================
                    If intMode > 0 AndAlso Val(dtQRMoreParamSpecs.Rows(intLoop).Item("AdditionalSetting")) > 0 Then
                        strURL = "MoreParam_AddNewRow(" & Chr(34) & strGroupType & Chr(34) & ", " & _
                            " " & Chr(34) & Trim(dtQRMoreParamSpecs.Rows(intLoop).Item("ObjType")) & Chr(34) & ", " & _
                            " " & Chr(34) & strValue & Chr(34) & ", " & _
                            " " & Chr(34) & Trim(dtQRMoreParamSpecs.Rows(intLoop).Item("AdditionalSetting")) & Chr(34) & ",  " & _
                            " " & Chr(34) & Trim(dtQRMoreParamSpecs.Rows(intLoop).Item("MoreParamHdrRowID")) & Chr(34) & ")"

                        Response.Write("<tr id='exQRItemDetails_GroupMoreParam" & strGroupID & "_" & iCount & "' name='exQRItemDetails_GroupMoreParam" & strGroupID & "_" & iCount & "' style='display:none'>")
                        Response.Write("<td id='tdMoreParam_TableButton_" & strGroupType & "' name='tdMoreParam_TableButton_" & strGroupType & "' width='1%' colspan='1' nowrap align='right' valign='middle' class='BorderTopSilver questext2'>&nbsp;</td>")
                        Response.Write("<td id='tdMoreParam_TableButton1_" & strGroupType & "' name='tdMoreParam_TableButton1_" & strGroupType & "' colspan='9' nowrap align='left' valign='middle' class='BorderTopSilver questext2'>")

                        strValue = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~258") & " " & IIf(Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "61~" & Trim(strGroupID) & Trim(strSubGroupID))) <> "", Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "61~" & Trim(strGroupID) & Trim(strSubGroupID))), Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "61~" & Trim(strGroupID) & "00")))
                        strValue2 = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~258") & " " & IIf(Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "61~" & Trim(strGroupID) & Trim(strSubGroupID))) <> "", Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "61~" & Trim(strGroupID) & Trim(strSubGroupID))), Trim(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "61~" & Trim(strGroupID) & "00")))

                        Response.Write("<a class='questions Italic' href='javascript:" & strURL & "'>" & strValue & IIf(strValue <> strValue2, " " & strValue2, "") & "</a>")
                        Response.Write("</td>")
                        Response.Write("</tr>")
                        iCount += 1
                    End If
                    '=======================================================================================

                    ' ---- Skip Records -------------------------------------------------------
                    'Do While intLoop < dtQRMoreParamSpecs.Rows.Count AndAlso Trim(dtQRMoreParamSpecs.Rows(intLoop).Item("GroupID")) = Trim(strGroupID) AndAlso Trim(dtQRMoreParamSpecs.Rows(intLoop).Item("SubGroupID")) = Trim(strSubGroupID)
                    intLoop += 1
                    'Loop
                Loop
                Response.Write("<tr><td colspan='10' class='BorderTopSilver FourPX'>")
                Response.Write("<input type='hidden' id='hdQRItemDetails_GroupMoreParam" & strGroupID & "_Length' name='hdQRItemDetails_GroupMoreParam" & strGroupID & "_Length' value='" & iCount & "' />")
                Response.Write("&nbsp;</td></tr>")
                Response.Write("</table>")
                ' -------------------------------------------------------------------------
            End While

            ' ----- Tab Container End -------------------------------------
            Response.Write("</div>")
            ' -------------------------------------------------------------

            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td colspan='10' nowrap align='left' class='NinePX'>")
            Response.Write("<input type='hidden' id='hdQRItemDetails_MoreParameters_Length' name='hdQRItemDetails_MoreParameters_Length' value='1' />")
            Response.Write("<input type='hidden' id='hdQRItemDetails_MoreParameters_Save' name='hdQRItemDetails_MoreParameters_Save' value='' />")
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
            If iPackingCarton > -2 Then scScript.Append("jsMoreParam_SetPackingCartonRadio_DisplayFields(" & iPackingCarton & ", 1);" & vbNewLine)
            scScript.Append("}" & vbNewLine)
            scScript.Append("setTimeout('QRItemDetails_MoreParameters_Display()', 4000);" & vbNewLine)
            ' ---------------------------------------------------------------------------------------------


            ' ---------- Display Rows ---------------------------------------------------------------------
            scScript.Append(" function QRItemDetails_MoreParameters_Save() { " & vbNewLine)
            For intLoop = 0 To dtQRMoreParamSpecs.Rows.Count - 1
                scScript.Append(" if(!MoreParam_Save('" & Trim(dtQRMoreParamSpecs.Rows(intLoop).Item("GroupID")) & Trim(dtQRMoreParamSpecs.Rows(intLoop).Item("SubGroupID")) & "', '" & Trim(dtQRMoreParamSpecs.Rows(intLoop).Item("ObjType")) & "')) return false;" & vbNewLine)
            Next
            scScript.Append(" return true;" & vbNewLine)
            scScript.Append("}" & vbNewLine)
            ' ---------------------------------------------------------------------------------------------

            Return scScript
        End Function

        Private Sub GetQRItemDetails_MoreParameters()
            If intMoreParamFormat < 1 OrElse IsNothing(dtQRMoreParamSpecs) OrElse dtQRMoreParamSpecs.Rows.Count < 1 OrElse IsNothing(dtQRMoreParam) Then Return

            Dim ndrDetails, drDetails() As DataRow
            Dim arrDetails(), arrRowDetail() As String
            Dim intCount As Integer

            ' ------- GET Product Specification -------------------------------
            arrRowDetail = Split(Request("hdQRItemDetails_MoreParameters_Save"), "|~!")
            If IsNothing(arrRowDetail) Then Exit Sub

            For intCount = 0 To arrRowDetail.Length - 1
                arrDetails = Split(arrRowDetail(intCount), "!~|")
                If arrDetails.Length < 10 Then ReDim Preserve arrDetails(9)
                If Trim(arrDetails(3)) <> "" Then
                    drDetails = dtQRMoreParam.Select("MoreParamDtlRowID = '" & Trim(arrDetails(3)) & "'")
                Else
                    drDetails = dtQRMoreParam.Select("pRowID = '" & Trim(arrDetails(1)) & "'")
                End If

                If drDetails.Length < 1 Then
                    ndrDetails = dtQRMoreParam.NewRow()
                    ndrDetails("pRowID") = ""
                    ndrDetails("MoreParamHdrRowID") = Trim(arrDetails(2))
                    ndrDetails("MoreParamDtlRowID") = Trim(arrDetails(3))
                    ndrDetails("ObjectID") = Trim(arrDetails(5))
                    ndrDetails("sysObjectDescr") = ""
                    ndrDetails("ObjectDescr") = Trim(arrDetails(6))
                    ndrDetails("numVal") = Val(arrDetails(7))
                    ndrDetails("chrVal1") = Trim(arrDetails(8))
                    ndrDetails("chrVal2") = Trim(arrDetails(9))
                    ndrDetails("recDirty") = 1
                    ndrDetails("AddOnInfo") = ""
                    ndrDetails("Seq") = 999

                    dtQRMoreParam.Rows.Add(ndrDetails)
                Else
                    If Trim(drDetails(0).Item("ObjectDescr")) <> Trim(arrDetails(6)) _
                            OrElse Val(drDetails(0).Item("numVal")) <> Val(arrDetails(7)) _
                            OrElse Trim(drDetails(0).Item("chrVal1")) <> Trim(arrDetails(8)) _
                            OrElse Trim(drDetails(0).Item("chrVal2")) <> Trim(arrDetails(9)) Then
                        drDetails(0)("ObjectDescr") = Trim(arrDetails(6))
                        drDetails(0)("numVal") = Val(arrDetails(7))
                        drDetails(0)("chrVal1") = Trim(arrDetails(8))
                        drDetails(0)("chrVal2") = Trim(arrDetails(9))
                        drDetails(0)("recDirty") = 1
                    End If
                End If
            Next
            ' -----------------------------------------------------------------
        End Sub

        Private Function SaveQRItemDetails_MoreParameters(ByRef strQryUpdate As String) As Boolean
            If intMoreParamFormat < 1 OrElse IsNothing(dtQRMoreParamSpecs) OrElse dtQRMoreParamSpecs.Rows.Count < 1 OrElse IsNothing(dtQRMoreParam) Then Return True

            Dim strNewID As String
            Dim drSys() As DataRow
            ' ------- Save More Parameters Details ------------------------------------
            strNewID = ""
            For intLoop = 0 To dtQRMoreParam.Rows.Count - 1
                strNewID = Trim(dtQRMoreParam.Rows(intLoop).Item("pRowID"))
                If Val(dtQRMoreParam.Rows(intLoop).Item("recDirty")) < 1 AndAlso Trim(strNewID) <> "" Then Continue For
                drSys = dtQRMoreParamSpecs.Select("MoreParamHdrRowID = '" & Trim(dtQRMoreParam.Rows(intLoop).Item("MoreParamHdrRowID")) & "' ")
                If drSys.Length < 1 Then Continue For

                If strNewID = "" Then
                    If drSys(0).Item("AdditionalSetting") < 1 OrElse Trim(dtQRMoreParam.Rows(intLoop).Item("ObjectDescr")) <> "" Then       ' Insert
                        strNewID = CommonFxn.GenerateNewID("QRPOItemMoreParamDtl_Save")
                        strQry = " INSERT INTO QRPOItemMoreParamDtl_Save " & _
                            " (pRowID, LocID, QRHdrID, QRPOItemHdrID, QRPOItemMoreParamHdrID, QRPOItemMoreParamDtlID, " & _
                            " ObjectDescr, chrVal1, chrVal2, numVal, recAddDt, recDt, recDirty, recEnable, recUser, recAddUser) " & _
                            " Values ('" & Trim(strNewID) & "', " & _
                            " '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & Trim(strQRHdrID) & "', '" & Trim(strQRPOItemHdrID) & "'," & _
                            " '" & Trim(dtQRMoreParam.Rows(intLoop).Item("MoreParamHdrRowID")) & "', " & _
                            " " & IIf(Trim(dtQRMoreParam.Rows(intLoop).Item("MoreParamDtlRowID")) = "", "NULL", "'" & Trim(dtQRMoreParam.Rows(intLoop).Item("MoreParamDtlRowID")) & "'") & ", " & _
                            " " & IIf(Trim(dtQRMoreParam.Rows(intLoop).Item("ObjectDescr")) = "" OrElse Trim(dtQRMoreParam.Rows(intLoop).Item("ObjectDescr")) = Trim(dtQRMoreParam.Rows(intLoop).Item("sysObjectDescr")), "NULL", "N'" & Replace(Trim(dtQRMoreParam.Rows(intLoop).Item("ObjectDescr")), "'", "''") & "'") & ", " & _
                            " N'" & Replace(Trim(dtQRMoreParam.Rows(intLoop).Item("chrVal1")), "'", "''") & "', " & _
                            " N'" & Replace(Trim(dtQRMoreParam.Rows(intLoop).Item("chrVal2")), "'", "''") & "', " & _
                            " " & Val(dtQRMoreParam.Rows(intLoop).Item("numVal")) & ", " & _
                            " getdate(), getDate(), 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    End If
                Else
                    If drSys(0).Item("AdditionalSetting") < 1 OrElse Trim(dtQRMoreParam.Rows(intLoop).Item("ObjectDescr")) <> "" Then       ' Update
                        strQry = " UPDATE QRPOItemMoreParamDtl_Save SET " & _
                            " ObjectDescr = " & IIf(Trim(dtQRMoreParam.Rows(intLoop).Item("ObjectDescr")) = "" OrElse Trim(dtQRMoreParam.Rows(intLoop).Item("ObjectDescr")) = Trim(dtQRMoreParam.Rows(intLoop).Item("sysObjectDescr")), "NULL", "N'" & Replace(Trim(dtQRMoreParam.Rows(intLoop).Item("ObjectDescr")), "'", "''") & "'") & ", " & _
                            " chrVal1 = '" & Replace(Trim(dtQRMoreParam.Rows(intLoop).Item("chrVal1")), "'", "''") & "',  " & _
                            " chrVal2 = '" & Replace(Trim(dtQRMoreParam.Rows(intLoop).Item("chrVal2")), "'", "''") & "', " & _
                            " numVal =  " & Val(dtQRMoreParam.Rows(intLoop).Item("numVal")) & ", " & _
                            " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                            " WHERE pRowID = '" & dtQRMoreParam.Rows(intLoop).Item("pRowID") & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    Else                                                                ' Delete
                        strQry = " DELETE QRPOItemMoreParamDtl_Save Where pRowID = '" & dtQRMoreParam.Rows(intLoop).Item("pRowID") & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    End If
                End If
            Next
            ' --------------------------------------------------------------------

            Return True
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
            If Not blnFabricInspection Then Exit Sub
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
            If IsNothing(DataSet) OrElse DataSet.Tables.Count < 2 Then Return
            dtFabricCol = DataSet.Tables(0)
            dtFabric = DataSet.Tables(1)
        End Sub

        Public Sub DisplayQRItemDetails_FabricInspection()
            If Not blnFabricInspection OrElse IsNothing(dtFabricCol) OrElse IsNothing(dtFabric) OrElse dtFabricCol.Rows.Count < 1 OrElse Trim(dtFabricCol.Rows(0).Item("FieldType")) = "" Then Return
            Dim strValue As String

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
            Response.Write("<td nowrap colspan='3' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='anctblQRItemDetails_FabricInspection' name='anctblQRItemDetails_FabricInspection' " & _
                " href='javascript:ShowTreeByID(" & Chr(34) & "QRItemDetails_FabricInspection" & Chr(34) & ")' " & _
                " class='questions Bold SmallCaps'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~259"))
            If dtFabric.Rows.Count > 0 Then Response.Write(" [" & Format(dtFabric.Rows.Count, "##,##0") & "]")
            Response.Write("</a></td>")

            '' In-house Qty
            'Response.Write("<td nowrap width='1%' id='exQRItemDetails_FabricInspection_0' name='exQRItemDetails_FabricInspection_0' align='left' valign='middle' class='BorderLeftWhite BorderTopSilver BorderRightWhite questext2 Bold' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>&nbsp;In-house Qty&nbsp;</td>")
            'Response.Write("<td width ='1%' id='exQRItemDetails_FabricInspection_1' name='exQRItemDetails_FabricInspection_1' align='right' valign='middle' class='BorderTopSilver BorderRightWhite questext2' style='min-width:60px;display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            'DisplayHTMLText("FabricInspectionInHouseQty", 10, "94%", 0)
            'Response.Write("</td>")

            ' ----- Save Button -------------------------------------------
            Response.Write("<td nowrap align='right' valign='middle' class='BorderTopSilver BorderRightSilver'>")
            If intMode > 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none; float:right;' type='button' value='Save' onclick='javascript:ClickServerSideButton(" & Chr(34) & btnSubmit.ClientID & Chr(34) & ")'/>")
            Response.Write("</td>")
            ' -------------------------------------------------------------
            ' Balance Expected By
            Response.Write("<td nowrap width='1%' id='exQRItemDetails_FabricInspection_0' name='exQRItemDetails_FabricInspection_0' align='left' valign='middle' class='BorderLeftWhite BorderTopSilver BorderRightWhite questext2 Bold' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~260") & "&nbsp;</td>")
            Response.Write("<td align='left' id='exQRItemDetails_FabricInspection_1' name='exQRItemDetails_FabricInspection_1' width ='1%' valign='middle' class='BorderTopSilver BorderRightWhite questext2' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write(FrontObject.GetC1DateTextHTML("txtFabricInspectionDate", "hdFabricInspectionDate", CommonFxn.DateCheck.DateToString(dtQRItemHdr.Rows(0).Item("FabricInspectionDt")), , intMode > 0, True, , , , BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver))
            Response.Write("</td>")

            ' Inspection Results
            Response.Write("<td nowrap width='1%' id='exQRItemDetails_FabricInspection_2' name='exQRItemDetails_FabricInspection_2' align='right' valign='middle' class='BorderTopSilver BorderRightWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "GEN025" & Chr(34) & "," & Chr(34) & "530" & Chr(34) & ")' class='questions Bold'>")
            Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~136") & "</a>&nbsp;</td>")

            Response.Write("<td width='1%' nowrap id='exQRItemDetails_FabricInspection_3' name='exQRItemDetails_FabricInspection_3' align='left' valign='middle' class='BorderTopSilver BorderRightWhite' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            DisplayHTMLCombo("FabricInspection_InspectionResultID", "100px")
            Response.Write("</td>")

            ' ---- Top ----------------------------------------------------
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver BorderRightSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~39") & "</a>&nbsp;")
            Response.Write("</td>")
            ' -------------------------------------------------------------
            Response.Write("</tr>")
            ' =======================================================================================

            ' ================= Fabric Inspection Table =============================================
            strValue = "ShowHelpObject(this, " & Chr(34) & "Always" & Chr(34) & ", " & Chr(34) & "OnMouseOver" & Chr(34) & ", " _
                   & " " & IIf(intMode > 0, "true", "false") & ", " & Chr(34) & "img_InspectionReportEntry_FabricInspection_AddHelpIcon" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", ##SHOW##)"
            Response.Write("<tr id = 'exQRItemDetails_FabricInspection_4' name = 'exQRItemDetails_FabricInspection_4' onmouseover='" & Replace(strValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strValue, "##SHOW##", "false") & "' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' >")
            Response.Write("<td colspan='10' width='100%' valign='top' class='BorderLeftSilver BorderRightSilver'>")
            Response.Write("<table id='InspectionReportEntry_FabricInspection_Table' name='InspectionReportEntry_FabricInspection_Table' width='100%' cellspacing='0' cellpadding='2' border='0' borderColor='silver'></table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            '==============End Fabric Inspection Table ==============================================
            Response.Write("<tr>")

            ' ---- Remarks ------------------------------------------------
            Response.Write("<tr id = 'exQRItemDetails_FabricInspection_5' name = 'exQRItemDetails_FabricInspection_5' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td colspan='10' align='left' class='BorderLeftSilver BorderRightSilver BorderTop questext2 Bold'>")
            Response.Write("&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~52") & "&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr id = 'exQRItemDetails_FabricInspection_6' name = 'exQRItemDetails_FabricInspection_6' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderLeftSilver'>&nbsp;</td>")
            Response.Write("<td colspan='9' align='left' class='BorderRightSilver questions'>")
            Response.Write("<textarea id='txtFabricInspection_Remark' name='txtFabricInspection_Remark' class='InputBorder questext2' style='width:100%' rows='4' cols='150' " & IIf(intMode > 0, "", " readOnly ") & ">" & Trim(dtQRItemHdr.Rows(0).Item("FabricInspection_Remark")) & "</textarea>")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' -------------------------------------------------------------

            Response.Write("<tr>")
            Response.Write("<td colspan='10' nowrap align='left' class='BorderTopSilver FourPX'>&nbsp;")
            Response.Write("<input type='hidden' id='hdQRItemDetails_FabricInspection_Length' name='hdQRItemDetails_FabricInspection_Length' value='7' />")
            Response.Write("<input type='hidden' id='hdQRItemDetails_FabricInspection_Save' name='hdQRItemDetails_FabricInspection_Save' value='' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")
        End Sub

        Private Function BuildJScript_QRItemDetails_FabricInspection() As System.Text.StringBuilder
            Dim scScript As New System.Text.StringBuilder
            Dim sVal, sVal1, sFieldType As String
            Dim intLoop, iCol As Integer

            Page.ClientScript.RegisterClientScriptInclude("InspectionReportEntry_FabricInspection_JS", "Scripts/InspectionReportEntry_FabricInspection.js")
            If Not blnFabricInspection OrElse IsNothing(dtFabricCol) OrElse IsNothing(dtFabric) OrElse dtFabricCol.Rows.Count < 1 OrElse Trim(dtFabricCol.Rows(0).Item("FieldType")) = "" Then Return scScript

            ' ------- Fill Header Combo ---------------------------------------
            scScript.Append(" FillComboFromArray('cboFabricInspection_InspectionResultID', InspectionResultArray, 'hdFabricInspection_InspectionResultID'); " & vbNewLine)
            ' -----------------------------------------------------------------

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
                  " " & Chr(34) & FrontObject.FixJSText(sVal) & Chr(34) & ",  " & Chr(34) & sFieldType & Chr(34) & ", " & Chr(34) & Trim(dtFabricCol.Rows(0).Item("ShowTotal")) & Chr(34) & " );" & vbNewLine)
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
            Else
                scScript.Append("jsFabricInspectionAdd(2);" & vbNewLine)
            End If
            scScript.Append("InspectionReportEntry_FabricInspection_Footer();" & vbNewLine)
            scScript.Append("setTimeout('jsCalcTotalCountAll()', 1000);" & vbNewLine)
            ' -----------------------------------------------------------------------

            ' ---------- Set Index --------------------------------------------------
            scScript.Append("InspectionReportEntry_FabricInspection_SetIndex(InspectionReportEntry_FabricInspection_Heading_Rows);" & vbNewLine)
            ' ------------------------------------------------------------------------
            Return scScript
        End Function

        Private Sub GetQRItemDetails_FabricInspection()
            If Not blnFabricInspection OrElse IsNothing(dtFabricCol) OrElse IsNothing(dtFabric) OrElse dtFabricCol.Rows.Count < 1 OrElse Trim(dtFabricCol.Rows(0).Item("FieldType")) = "" Then Return
            Dim ndrDetails, drDetails() As DataRow
            Dim arrDetails(), arrRowDetail() As String
            Dim intCount, iCol As Integer

            ' ------- GET Header Details --------------------------------------
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "FabricInspection_InspectionResultID", Trim(Request("hdFabricInspection_InspectionResultID")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "FabricInspection_Remark", Trim(Request("txtFabricInspection_Remark")), False)
            FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "FabricInspectionDt", Request("hdFabricInspectionDate"), False, "D")
            ' FrontObject.SetValueToDataRow(dtQRItemHdr.Rows(0), "FabricInspectionInHouseQty", Request("txtFabricInspectionInHouseQty"), False)
            ' -----------------------------------------------------------------

            ' ------- GET Product Specification -------------------------------
            If Trim(Request("hdQRItemDetails_FabricInspection_Save")) = "" Then Exit Sub
            arrRowDetail = Split(Request("hdQRItemDetails_FabricInspection_Save"), "|~!")
            If IsNothing(arrRowDetail) Then Exit Sub

            For intCount = 0 To arrRowDetail.Length - 1
                arrDetails = Split(arrRowDetail(intCount), "!~|")
                If arrDetails.Length < 15 Then ReDim Preserve arrDetails(14)
                drDetails = dtFabric.Select("pRowID = '" & Trim(arrDetails(0)) & "'")

                If drDetails.Length < 1 Then
                    ndrDetails = dtFabric.NewRow()
                    ndrDetails("pRowID") = ""
                    ndrDetails("DefectType") = Trim(arrDetails(1))
                    ndrDetails("PointObserved") = Trim(arrDetails(2))
                    ndrDetails("PointPerRoll") = Val(arrDetails(3))
                    ndrDetails("IsSelected") = Val(arrDetails(4))
                    For iCol = 1 To 10
                        ndrDetails("chrVal" & Format(iCol, "00")) = Trim(arrDetails(4 + iCol))
                    Next
                    ndrDetails("recDirty") = 1

                    dtFabric.Rows.Add(ndrDetails)
                Else
                    If Trim(drDetails(0).Item("DefectType")) <> Trim(arrDetails(1)) _
                            OrElse Trim(drDetails(0).Item("PointObserved")) <> Trim(arrDetails(2)) _
                            OrElse Val(drDetails(0).Item("PointPerRoll")) <> Val(arrDetails(3)) _
                            OrElse Val(drDetails(0).Item("IsSelected")) <> Val(arrDetails(4)) Then
                        drDetails(0)("DefectType") = Trim(arrDetails(1))
                        drDetails(0)("PointObserved") = Trim(arrDetails(2))
                        drDetails(0)("PointPerRoll") = Val(arrDetails(3))
                        drDetails(0)("IsSelected") = Val(arrDetails(4))
                        drDetails(0)("recDirty") = 1
                    End If
                    For iCol = 1 To 10
                        If Trim(drDetails(0).Item("chrVal" & Format(iCol, "00"))) <> Trim(arrDetails(4 + iCol)) Then
                            drDetails(0)("chrVal" & Format(iCol, "00")) = Trim(arrDetails(4 + iCol))
                            drDetails(0)("recDirty") = 1
                        End If
                    Next
                End If
            Next
            ' -----------------------------------------------------------------
        End Sub

        Private Function SaveQRItemDetails_FabricInspection(ByRef strQryUpdate As String) As Boolean
            If Not blnFabricInspection OrElse IsNothing(dtFabricCol) OrElse IsNothing(dtFabric) OrElse dtFabricCol.Rows.Count < 1 OrElse Trim(dtFabricCol.Rows(0).Item("FieldType")) = "" Then Return True
            Dim strNewID As String
            Dim iCol As Integer

            ' ------- Query to Save Header Details ----------------------------
            strQryUpdate &= " FabricInspection_InspectionResultID = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("FabricInspection_InspectionResultID")) = "", "NULL", "'" & Trim(dtQRItemHdr.Rows(0).Item("FabricInspection_InspectionResultID")) & "'") & ", " & _
                " FabricInspection_Remark = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("FabricInspection_Remark")) = "", "NULL", "N'" & Replace(Trim(dtQRItemHdr.Rows(0).Item("FabricInspection_Remark")), "'", "''") & "'") & ", " & _
                " FabricInspectionDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtQRItemHdr.Rows(0).Item("FabricInspectionDt"))) & ", "
            '" FabricInspectionInHouseQty = " & Val(dtQRItemHdr.Rows(0).Item("FabricInspectionInHouseQty")) & ", "
            ' -----------------------------------------------------------------

            ' ------- Save Fabric Inspection Details -----------------------------
            strNewID = ""
            For intLoop = 0 To dtFabric.Rows.Count - 1
                If Val(dtFabric.Rows(intLoop).Item("recDirty")) < 1 Then Continue For
                strNewID = Trim(dtFabric.Rows(intLoop).Item("pRowID"))
                If strNewID = "" Then
                    If Val(dtFabric.Rows(intLoop).Item("IsSelected")) > 0 Then       ' Insert
                        strNewID = CommonFxn.GenerateNewID("QRPOItemDtl_MaterialInspectionDtl")
                        strQry = "INSERT INTO QRPOItemDtl_MaterialInspectionDtl " & _
                            " (pRowId, LocID, QRHdrID, QRPOItemHdrID, DefectType, PointObserved, PointPerRoll, " & _
                            " chrVal01, chrVal02, chrVal03, chrVal04, chrVal05, chrVal06, chrVal07, chrVal08, chrVal09, chrVal10, " & _
                            " recAddDt, recDt, recEnable, recDirty, recAddUser, recUser) " & _
                            " Values ('" & Trim(strNewID) & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & Trim(strQRHdrID) & "', '" & Trim(strQRPOItemHdrID) & "'," & _
                            " '" & Replace(Trim(dtFabric.Rows(intLoop).Item("DefectType")), "'", "''") & "', " & _
                            " '" & Replace(Trim(dtFabric.Rows(intLoop).Item("PointObserved")), "'", "''") & "', " & _
                            " " & Val(dtFabric.Rows(intLoop).Item("PointPerRoll")) & ", "
                        For iCol = 1 To 10
                            strQry &= " N'" & Replace(Trim(dtFabric.Rows(intLoop).Item("chrVal" & Format(iCol, "00"))), "'", "''") & "', "
                        Next
                        strQry &= " getdate(), getDate(), 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    End If
                Else
                    If Val(dtFabric.Rows(intLoop).Item("IsSelected")) > 0 Then       ' Update
                        strQry = "UPDATE QRPOItemDtl_MaterialInspectionDtl SET " & _
                            " DefectType = '" & Replace(Trim(dtFabric.Rows(intLoop).Item("DefectType")), "'", "''") & "', " & _
                            " PointObserved = '" & Replace(Trim(dtFabric.Rows(intLoop).Item("PointObserved")), "'", "''") & "', " & _
                            " PointPerRoll = " & Val(dtFabric.Rows(intLoop).Item("PointPerRoll")) & ", "
                        For iCol = 1 To 10
                            strQry &= " chrVal" & Format(iCol, "00") & " = '" & Replace(Trim(dtFabric.Rows(intLoop).Item("chrVal" & Format(iCol, "00"))), "'", "''") & "', "
                        Next
                        strQry &= " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                            " WHERE pRowID = '" & dtFabric.Rows(intLoop).Item("pRowID") & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    Else                                                                ' Delete
                        strQry = " DELETE QRPOItemDtl_MaterialInspectionDtl Where pRowID = '" & dtFabric.Rows(intLoop).Item("pRowID") & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    End If
                End If
            Next
            ' --------------------------------------------------------------------

            Return True
        End Function
#End Region

#Region " Save Data "
        Private Sub btnSubmit_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSubmit.ServerClick
            If intMode < 1 Then
                ErrorCode2Msg(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~100"))
                Exit Sub
            End If
            Dim sUpdate_SQL, sUpdate_Dtl_Save As String

            Dim s As String = Request("Select_Fabric_Roll")
            Dim s1 As String = Request("Total_No_Roll")
            If s = "0" Then
                Dim scrpt As String = "alert('Must Select Roll To Be Inspect');"
                Page.ClientScript.RegisterStartupScript(Me.GetType(), "ALERT", scrpt, True)
                Exit Sub
            End If

            ' -- Get Form Values into Datatable -----------------------------------
            GetQRItemDetail_QuantityDetails()
            GetQRItemDetails_PackagingAppearance()
            GetQRItemDetails_PackagingMeasurement()
            If (InspectionStatus = True) And ActivityID = "SYS0000011" Then
                GetQRItemDetails_AuditDetails()
                GetQRItemDetails_DefectDetails()
            End If
            GetQRItemDetails_Barcodes()
            GetQRItemDetails_OnSiteTest()
            GetQRItemDetails_Workmanship()
            GetQRItemDetails_SamplePurpose()
            'GetQRItemDetails_AuditDetails()


            ' If condition added by mohit on 17 mar 2015 to support offline inspection
            If blnSync Then
                GetQRItemDetails_ItemMeasurement_Offline()
            Else
                GetQRItemDetails_ItemMeasurement()
            End If
            ' -----------------------------------------------------------------------
            GetQRItemDetails_DigitalImage()
            GetQRItemDetails_ProductSpecification()
            QRParamFxn.GetQRParamDetails()
            QRFitnessFxn.GetQRFitnessDetails()
            GetQRItemDetails_MoreParameters()
            GetQRItemDetails_FabricInspection()

            ' ---------------------------------------------------------------------

            ' == Save Datatables to Database ================================================================
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then

                ErrorCode2Msg(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~608"))
                Exit Sub
            End If

            sUpdate_SQL = "" : sUpdate_Dtl_Save = ""
            ' ------- Save Packaging Appearance Details ------------------------------------
            If Not SaveQRItemDetails_QuantityDetails(sUpdate_SQL, sUpdate_Dtl_Save) Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~285"))
                Exit Sub
            End If
            ' -------------------------------------------------------------------------------

            ' ------- Save Packaging Appearance Details ------------------------------------
            If Not SaveQRItemDetails_PackagingAppearance(sUpdate_SQL) Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~285"))
                Exit Sub
            End If
            ' -------------------------------------------------------------------------------

            ' ------- Save Packaging Measurement Details ------------------------------------
            If Not SaveQRItemDetails_PackagingMeasurement(sUpdate_SQL) Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~286"))
                Exit Sub
            End If
            ' -------------------------------------------------------------------------------

            ' ------- Save Barcodes Details -------------------------------------------------
            If Not SaveQRItemDetails_Barcodes(sUpdate_SQL) Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~287"))
                Exit Sub
            End If
            ' -------------------------------------------------------------------------------

            '------- Save Fabric Inspection Header -------------------------BY VIJAY------------------------
            If (InspectionStatus = True) And ActivityID = "SYS0000011" Then
                If Not SaveQRItemDetails_InspectionDetails(sUpdate_Dtl_Save) Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    'ErrorCode2Msg(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~287"))
                    Exit Sub
                End If
            End If
            '------- Save Fabric Inspection Header -------------------------BY VIJAY------------------------


            ' ------- Save On-site Test Details ---------------------------------------------
            If Not SaveQRItemDetails_OnSiteTest(sUpdate_SQL) Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~288"))
                Exit Sub
            End If
            ' -------------------------------------------------------------------------------

            ' ------- Save  Workmanship - Visual Inspection Details -------------------------
            If Not SaveQRItemDetails_Workmanship(sUpdate_SQL, sUpdate_Dtl_Save) Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~289"))
                Exit Sub
            End If
            ' -------------------------------------------------------------------------------

            ' ------- Save Sample Purpose ---------------------------------------------------
            If Not SaveQRItemDetails_SamplePurpose(sUpdate_SQL) Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~290"))
                Exit Sub
            End If
            ' -------------------------------------------------------------------------------

            ' ------- Save Item Measurement -------------------------------------------------
            If blnSync Then
                If Not SaveQRItemDetails_ItemMeasurement_Offline(sUpdate_SQL) Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~291"))
                    Exit Sub
                End If
            Else
                If Not SaveQRItemDetails_ItemMeasurement(sUpdate_SQL) Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~291"))
                    Exit Sub
                End If
            End If

            ' -------------------------------------------------------------------------------

            ' ------- Save Digital Images ---------------------------------------------------
            If Not SaveQRItemDetails_DigitalImage(sUpdate_SQL) Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~292"))
                Exit Sub
            End If
            ' -------------------------------------------------------------------------------

            ' ------- Save Product Specification --------------------------------------------
            If Not SaveQRItemDetails_ProductSpecification(sUpdate_SQL) Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~293"))
                Exit Sub
            End If
            ' ------------------------------------------------------------------------------- 

            ' ------- Save More Parameter Information ---------------------------------------
            If Not SaveQRItemDetails_MoreParameters(sUpdate_SQL) Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~294"))
                Exit Sub
            End If
            ' -------------------------------------------------------------------------------

            ' ------- Save Fabric Inspection Information ------------------------------------
            If Not SaveQRItemDetails_FabricInspection(sUpdate_SQL) Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~295"))
                Exit Sub
            End If
            ' -------------------------------------------------------------------------------

            ' ------- Save UDP --------------------------------------------------------------
            If Not QRParamFxn.SaveQRParamDetails() Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~296"))
                Exit Sub
            End If
            ' -------------------------------------------------------------------------------

            ' ------- Save Fitness Check Details --------------------------------------------
            If Not QRFitnessFxn.SaveQRFitnessDetails() Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not save Fitness Check")
                Exit Sub
            End If
            ' -------------------------------------------------------------------------------

            ' ------- Save QRPOItemHdr Details ----------------------------------------------
            strQry = "UPDATE QRPOItemHdr SET " & sUpdate_SQL & " " & _
                "       recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                "   WHERE pRowID = '" & Trim(strQRPOItemHdrID) & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                ErrorCode2Msg(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~101"))
                CommonFxn.ExecuteQuery("Rollback Tran")
                Exit Sub
            End If
            ' -------------------------------------------------------------------------------

            ' ------- Save QRPOItemDtl Details ----------------------------------------------
            If Trim(sUpdate_Dtl_Save) <> "" Then
                strQry = "UPDATE QRPOItemDtl SET " & sUpdate_Dtl_Save & " " & _
                  "   recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                  "   WHERE pRowID = '" & Trim(dtQRItemDtl.Rows(0).Item("QRPOItemID")) & "' " & _
                  "     AND QRPOItemHdrID = '" & Trim(strQRPOItemHdrID) & "' "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    ErrorCode2Msg(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~101"))
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Exit Sub
                End If
            End If
            ' -------------------------------------------------------------------------------

            ' -- Update Total Defect Count -----------------------------------------
            strQry = " UPDATE QRFeedBackHdr SET CriticalDefect = v.CriticalDefect, MajorDefect= v.MajorDefect, MinorDefect = v.MinorDefect "
            If (InspectionStatus = True) And ActivityID = "SYS0000011" Then
                strQry += ",InspectionResult='" + Request("txtcboFinalResult").ToString() + "' "
            End If
            strQry += " FROM( " & _
            "       SELECT ISNULL(Sum(CriticalDefect),0) As CriticalDefect, " & _
            "           ISNULL(Sum(MajorDefect),0) As MajorDefect, " & _
            "           ISNULL(Sum(MinorDefect),0) As MinorDefect " & _
            "       FROM QRPOItemHdr WHERE QRHdrID = '" & Trim(strQRHdrID) & "'" & _
            " ) v " & _
            " WHERE pRowID = '" & Trim(strQRHdrID) & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                ErrorCode2Msg(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~297"))
                CommonFxn.ExecuteQuery("Rollback Tran")
                Exit Sub
            End If
            If (InspectionStatus = True) And ActivityID = "SYS0000011" Then
                FinalResult = Request("txtcboFinalResult").ToString()
            End If

            ' ----------------------------------------------------------------------
            ' ===============================================================================================
            CommonFxn.ExecuteQuery("Commit Tran")
            ErrorCode2Msg("")
            blnRefresh = True
            LoadDataTables()
        End Sub

        Private Function SaveQRItemDetails_InspectionDetails(ByVal sUpdate_Dtl_Save As String) As Boolean

            If Trim(sUpdate_Dtl_Save1) <> "" Then
                For Each row As DataRow In dsDefectDetails.Rows
                    Dim check As Boolean = Count_DefectHeader(Trim(row("QRPOItemHdrID")), Trim(row("DefectHdrID")))
                    If check = True Then
                        query = " UPDATE QRPOItemDtl_DefectList SET   "
                        query += " LocID='" + Trim(row("LocID")) + "',"
                        query += " Shell='" + Trim(row("Shell")) + "',"
                        query += " Lining='" + Trim(row("Lining")) + "',"
                        query += " Other='" + Trim(row("Other")) + "',"
                        query += " Remark='" + Trim(row("Remark")) + "',"
                        query += " recAddUser='" + Trim(row("recAddUser")) + "',"
                        query += " recDt='" + Trim(row("recDt")) + "',"
                        query += " recEnable='" + Trim(row("recEnable")) + "',"
                        query += " recDirty='" + Trim(row("recDirty")) + "',"
                        query += " recUser='" + Trim(row("recUser")) + "',"
                        query += " isSelect='" + Trim(row("isSelect")) + "'"

                        query += " WHERE QRHdrID='" + Trim(row("QRHdrID")) + "' AND QRPOItemHdrID='" + Trim(row("QRPOItemHdrID")) + "' AND DefectHdrID='" + Trim(row("DefectHdrID")) + "'"
                    Else
                        Dim strNewID As String = CommonFxn.GenerateNewID("QRPOItemDtl_DefectList")
                        query = "INSERT INTO QRPOItemDtl_DefectList(pRowID,LocID,QRHdrID,QRPOItemHdrID,Shell,Lining,Other,Remark,DefectHdrID,recAddUser,recAddDt,recEnable,recDirty,recUser,recDt,isSelect)"
                        query &= "SELECT '" + strNewID + "','" + Trim(row("LocID")) + "','" + Trim(row("QRHdrID"))
                        query &= "','" + Trim(row("QRPOItemHdrID")) + "','" + Trim(row("Shell")) + "','" + Trim(row("Lining")) + "','" + Trim(row("Other")) + "','" + Trim(row("Remark")) + "','" + Trim(row("DefectHdrID")) + "','" + Trim(row("recAddUser")) + "','" + Trim(row("recAddDt")) + "','" + Trim(row("recEnable")) + "','" + Trim(row("recDirty")) + "','" + Trim(row("recUser")) + "','" + Trim(row("recDt")) + "','" + Trim(row("isSelect")) + "'"
                    End If
                    ' -----------------------------------------------------------------
                    If Trim(query) <> "" Then If CommonFxn.ExecuteQuery(query) < 0 Then Return False
                Next
            Else
                For Each row As DataRow In dsDefectDetails.Rows
                    Dim strNewID As String = CommonFxn.GenerateNewID("QRPOItemDtl_DefectList")
                    query = "INSERT INTO QRPOItemDtl_DefectList(pRowID,LocID,QRHdrID,QRPOItemHdrID,Shell,Lining,Other,Remark,DefectHdrID,recAddUser,recAddDt,recEnable,recDirty,recUser,recDt,isSelect)"
                    query &= " SELECT '" + strNewID + "','" + Trim(row("LocID")) + "','" + Trim(row("QRHdrID"))
                    query &= "','" + Trim(row("QRPOItemHdrID")) + "','" + Trim(row("Shell")) + "','" + Trim(row("Lining")) + "','" + Trim(row("Other")) + "','" + Trim(row("Remark")) + "','" + Trim(row("DefectHdrID")) + "','" + Trim(row("recAddUser")) + "','" + Trim(row("recAddDt")) + "','" + Trim(row("recEnable")) + "','" + Trim(row("recDirty")) + "','" + Trim(row("recUser")) + "','" + Trim(row("recDt")) + "','" + Trim(row("isSelect")) + "'"
                    ' -----------------------------------------------------------------
                    If Trim(query) <> "" Then If CommonFxn.ExecuteQuery(query) < 0 Then Return False
                Next
            End If


            If Trim(sUpdate_Dtl_Save1) <> "" Then
                For Each row As DataRow In dsAuditDetails.Rows
                    ' Dim strNewID As String = CommonFxn.GenerateNewID("QRPOItemDtl_DefectList")
                    ' query = "INSERT INTO QRPOItemDtl_DefectList(pRowID,LocID,QRHdrID,QRPOItemHdrID,Shell,Lining,Other,Remark,DefectHdrID,recAddUser,recAddDt,recEnable,recDirty,recUser,recDt,isSelect)"
                    '  query &= "SELECT '" + +"','" + Trim(row("LocID")) + "','" + Trim(row("QRHdrID"))
                    '  query &= "','" + Trim(row("QRPOItemHdrID")) + "','" + Trim(row("Shell")) + "','" + Trim(row("Lining")) + "','" + Trim(row("Other")) + "','" + Trim(row("Remark")) + "','" + Trim(row("DefectHdrID")) + "','" + Trim(row("recAddUser")) + "','" + Trim(row("recAddDt")) + "','" + Trim(row("recEnable")) + "','" + Trim(row("recDirty")) + "','" + Trim(row("recUser")) + "','" + Trim(row("recDt")) + "','" + Trim(row("isSelect")) + "'"

                    query = " UPDATE QRPOItemDtl_AuditList SET   "
                    query += " LocID='" + Trim(row("LocID")) + "',"
                    query += " ContentShell='" + Trim(row("ContentShell")) + "',"
                    query += " ContentLining='" + Trim(row("ContentLining")) + "',"
                    query += " ContentOther='" + Trim(row("ContentOther")) + "',"
                    query += " ContentRemark='" + Trim(row("ContentRemark")) + "',"

                    query += " CountShell='" + Trim(row("CountShell")) + "',"
                    query += " CountLining='" + Trim(row("CountLining")) + "',"
                    query += " CountOther='" + Trim(row("CountOther")) + "',"
                    query += " CountRemark='" + Trim(row("CountRemark")) + "',"

                    query += " GSMShell='" + Trim(row("GSMShell")) + "',"
                    query += " GSMLining='" + Trim(row("GSMLining")) + "',"
                    query += " GSMOther='" + Trim(row("GSMOther")) + "',"
                    query += " GSMRemark='" + Trim(row("GSMRemark")) + "',"

                    query += " FabricShell='" + Trim(row("FabricShell")) + "',"
                    query += " FabricLining='" + Trim(row("FabricLining")) + "',"
                    query += " FabricOther='" + Trim(row("FabricOther")) + "',"
                    query += " FabricRemark='" + Trim(row("FabricRemark")) + "',"

                    query += " LotsShell='" + Trim(row("LotsShell")) + "',"
                    query += " LotsLining='" + Trim(row("LotsLining")) + "',"
                    query += " LotsOther='" + Trim(row("LotsOther")) + "',"
                    query += " LotsRemark='" + Trim(row("LotsRemark")) + "',"

                    query += " RQtyShell='" + Trim(row("RQtyShell")) + "',"
                    query += " RQtyLining='" + Trim(row("RQtyLining")) + "',"
                    query += " RQtyOther='" + Trim(row("RQtyOther")) + "',"
                    query += " RQtyRemark='" + Trim(row("RQtyRemark")) + "',"

                    query += " IQtyShell='" + Trim(row("IQtyShell")) + "',"
                    query += " IQtyLining='" + Trim(row("IQtyLining")) + "',"
                    query += " IQtyOther='" + Trim(row("IQtyOther")) + "',"
                    query += " IQtyRemark='" + Trim(row("IQtyRemark")) + "',"

                    query += " ColorShell='" + Trim(row("ColorShell")) + "',"
                    query += " ColorLining='" + Trim(row("ColorLining")) + "',"
                    query += " ColorOther='" + Trim(row("ColorOther")) + "',"
                    query += " ColorRemark='" + Trim(row("ColorRemark")) + "',"

                    query += " GPTShell='" + Trim(row("GPTShell")) + "',"
                    query += " GPTLining='" + Trim(row("GPTLining")) + "',"
                    query += " GPTOther='" + Trim(row("GPTOther")) + "',"
                    query += " GPTRemark='" + Trim(row("GPTRemark")) + "',"


                    query += " FPTShell='" + Trim(row("FPTShell")) + "',"
                    query += " FPTLining='" + Trim(row("FPTLining")) + "',"
                    query += " FPTOther='" + Trim(row("FPTOther")) + "',"
                    query += " FPTRemark='" + Trim(row("FPTRemark")) + "',"

                    query += " recAddUser='" + Trim(row("recAddUser")) + "',"
                    query += " recAddDt='" + Trim(row("recAddDt")) + "',"
                    query += " recDirty='" + Trim(row("recDirty")) + "',"
                    query += " recUser='" + Trim(row("recUser")) + "'"


                    query += " WHERE QRHdrID='" + Trim(row("QRHdrID")) + "' AND QRPOItemHdrID='" + Trim(row("QRPOItemHdrID")) + "'"

                    ' -----------------------------------------------------------------
                    If Trim(query) <> "" Then If CommonFxn.ExecuteQuery(query) < 0 Then Return False
                Next
            Else
                For Each row As DataRow In dsAuditDetails.Rows
                    Dim strNewID As String = CommonFxn.GenerateNewID("QRPOItemDtl_AuditList")
                    query = "INSERT INTO QRPOItemDtl_AuditList(pRowID,LocID,QRHdrID,QRPOItemHdrID,ContentShell,ContentLining,ContentOther,ContentRemark,CountShell,CountLining,CountOther,CountRemark,GSMShell,GSMLining,GSMOther,GSMRemark,FabricShell,FabricLining,FabricOther,FabricRemark,LotsShell,LotsLining,LotsOther,LotsRemark,RQtyShell,RQtyLining,RQtyOther,RQtyRemark,IQtyShell,IQtyLining,IQtyOther,IQtyRemark,ColorShell,ColorLining,ColorOther,ColorRemark,GPTShell,GPTLining,GPTOther,GPTRemark,FPTShell,FPTLining,FPTOther,FPTRemark,recAddUser,recAddDt,recEnable,recDirty,recUser,recDt)"
                    query &= " SELECT '" + strNewID + "','" + Trim(row("LocID")) + "','" + Trim(row("QRHdrID"))
                    query &= "','" + Trim(row("QRPOItemHdrID")) + "','" + Trim(row("ContentShell")) + "','" + Trim(row("ContentLining")) + "','" + Trim(row("ContentOther")) + "','" + Trim(row("ContentRemark")) + "',"

                    query += "'" + Trim(row("CountShell")) + "','" + Trim(row("CountLining")) + "','" + Trim(row("CountOther")) + "','" + Trim(row("CountRemark")) + "',"
                    query += "'" + Trim(row("GSMShell")) + "','" + Trim(row("GSMLining")) + "','" + Trim(row("GSMOther")) + "','" + Trim(row("GSMRemark")) + "',"
                    query += "'" + Trim(row("FabricShell")) + "','" + Trim(row("FabricLining")) + "','" + Trim(row("FabricOther")) + "','" + Trim(row("FabricRemark")) + "',"
                    query += "'" + Trim(row("LotsShell")) + "','" + Trim(row("LotsLining")) + "','" + Trim(row("LotsOther")) + "','" + Trim(row("LotsRemark")) + "',"
                    query += "'" + Trim(row("RQtyShell")) + "','" + Trim(row("RQtyLining")) + "','" + Trim(row("RQtyOther")) + "','" + Trim(row("RQtyRemark")) + "',"
                    query += "'" + Trim(row("IQtyShell")) + "','" + Trim(row("IQtyLining")) + "','" + Trim(row("IQtyOther")) + "','" + Trim(row("IQtyRemark")) + "',"
                    query += "'" + Trim(row("ColorShell")) + "','" + Trim(row("ColorLining")) + "','" + Trim(row("ColorOther")) + "','" + Trim(row("ColorRemark")) + "',"
                    query += "'" + Trim(row("GPTShell")) + "','" + Trim(row("GPTLining")) + "','" + Trim(row("GPTOther")) + "','" + Trim(row("GPTRemark")) + "',"
                    query += "'" + Trim(row("FPTShell")) + "','" + Trim(row("FPTLining")) + "','" + Trim(row("FPTOther")) + "','" + Trim(row("FPTRemark")) + "',"
                    query += "'" + Trim(row("recAddUser")) + "','" + Trim(row("recAddDt")) + "','" + Trim(row("recEnable")) + "','" + Trim(row("recDirty")) + "',"
                    query += "'" + Trim(row("recUser")) + "','" + Trim(row("recDt")) + "'"
                    ' -----------------------------------------------------------------
                    If Trim(query) <> "" Then If CommonFxn.ExecuteQuery(query) < 0 Then Return False
                Next
            End If


            Return True
        End Function
        Function Count_DefectHeader(ByVal POItemHdeID As String, ByVal Defect As String) As Boolean
            query = "Select count(dl.pRowID)  From QRPOItemDtl_DefectList DL  Inner Join GenMst GM On GM.pGenRowID = DL.DefectHdrID And GM.GenID = '571'  WHERE DL.QRPOItemHdrID = '" + POItemHdeID + "' AND defecthdrid='" + Defect + "'"
            Dim dss As DataSet = New DataSet()
            dss = CommonFxn.GetData(query)
            If Val(dss.Tables(0).Rows(0)(0).ToString()) <= 0 Then
                Return False
            Else
                Return True
            End If
        End Function

        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

#Region " Delete Inspection "
        Protected Sub btnDelete_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnDelete.ServerClick
            'If Not POFxn.RemoveQualityReportItemDtl( Then
            '    ErrorCode2Msg("Could not delete Item Details")
            '    intCloseMe = 0
            '    Exit Sub
            'End If
            'ErrorCode2Msg()
            'intCloseMe = 1
            'blnRefresh = True
        End Sub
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
            sbScript.Append(" InitJS('INSPITEMDETAILS', InspectionReportItemDetail, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            sbScript.Append(" var sInspectionReportEntry_DefaultInspResultID = '" & Trim(sDefaultInspResult) & "'; ")
            ' -----------------------------------------------------------------

            '--------- Tab View Related Functions ----------------------------------            
            sbScript.Append("var isTabView = " & IIf(IsTabView = 1, "true", "false") & ";" & vbNewLine)

            sbScript.Append("SaveClassicViewSetting();  " & vbNewLine)

            sbScript.Append(" HideAllTabs(); " & vbNewLine)
            If IsTabView Then sbScript.Append(" ResetTabs(GetValueByID('hdSelectedTab'));" & vbNewLine)
            '-----------------------------------------------------------------------

            ' ----- Load Combo Arrays -----------------------------------------
            sbScript.Append(FrontObject.JSComboArrayX(FrontObject.GetGenMstDataTable("530", "", "", "", "pGenRowID"), "InspectionResult"))
            sbScript.Append(FrontObject.JSComboArrayX(FrontObject.GetGenMstDataTable("320", "MainDescr + (CASE WHEN numVal1 > 0 Then ' (' + lTrim(Str(numVal1,10)) + ')' Else '' End)"), "SampleSizeID"))
            '' sbScript.Append(FrontObject.JSComboArrayX(FrontObject.GetGenMstDataTable("545"), "SamplePurpose"))
            If blnPackagingAppearance Or blnPackagingMeasurement Or blnBarcodes Or blnOnSiteTest Or blnWorkmanship Then sbScript.Append(FrontObject.JSComboArrayX(FrontObject.GetInspectionLevelDataTable(), "InspectionLevel"))
            If blnWorkmanship AndAlso intAQLFormula > 1 Then sbScript.Append(FrontObject.JSComboArrayX(FrontObject.GetInspectionLevelDataTable("QL"), "QLHdr"))
            If blnWorkmanship Then sbScript.Append(FrontObject.JSComboArrayX(FrontObject.GetGenMstDataTable("500", "", "", "", ""), "InspectionReportEntryWorkManShipDefectPoints_DCLType", , "[General]"))
            ' -----------------------------------------------------------------

            ' ------------------- Call Submit ---------------------------------
            sbScript.Append(" function callSubmit(jMsg){ " & vbNewLine)
            If blnPackagingAppearance Then sbScript.Append("   if(!jsOnSave_PackagingAppearance_LabelDetails()) return false;" & vbNewLine)
            If blnOnSiteTest Then sbScript.Append("   if(!InspectionReportEntryOnSite_Save()) return false;" & vbNewLine)
            If blnSaveFlag Then sbScript.Append("   if(!InspectionReportEntry_DefectList_Save()) return false;" & vbNewLine)
            If blnWorkmanship Then sbScript.Append("   if(!InspectionReportEntryWorkManShipDefectPoints_Save()) return false;" & vbNewLine)
            If blnSamplePurpose Then sbScript.Append("   if(!InspectionReportEntrySamplePurpose_Save()) return false;" & vbNewLine)
            If blnItemMeasurement Then sbScript.Append("   if(!InspectionReportEntry_ItemMeasurement_Save()) return false;" & vbNewLine)
            If blnDigital Then sbScript.Append("   if(!jsOnSave_DigitalImages()) return false;" & vbNewLine)
            sbScript.Append("   if(!IsBlank(QRParam_SaveData(0))) return false;" & vbNewLine)
            sbScript.Append("   if(!IsBlank(QRFitness_SaveData(0))) return false;" & vbNewLine)
            If blnProdSpecs Then sbScript.Append("   if(!InspectionReportEntry_ProductSpecification_Save()) return false;" & vbNewLine)
            If intMoreParamFormat > 0 Then sbScript.Append("   if(!QRItemDetails_MoreParameters_Save()) return false;" & vbNewLine)
            'If blnFabricInspection Then sbScript.Append("   if(!InspectionReportEntry_FabricInspection_Save()) return false;" & vbNewLine)
            sbScript.Append("   if(!btnSubmit_onclick1()) return false;" & vbNewLine)
            sbScript.Append("   if(!IsBlank(jMsg)) return confirm(jMsg);" & vbNewLine)
            sbScript.Append("     else return true;" & vbNewLine)
            sbScript.Append(" } " & vbNewLine)
            '------------------------------------------------------------------

            ' -- Change Sample Size Value -------------------------------------
            sbScript.Append(" function jsChangeSampleSizeByID(sSampleSize, jIdx) { " & vbNewLine)
            sbScript.Append("   var sSuffix = '', sStyle = '';" & vbNewLine)
            sbScript.Append("   if(jIdx >= 0) sSuffix =  '_' + jIdx;" & vbNewLine)
            sbScript.Append("   sStyle = ((GetValueByID('cbo'+ sSampleSize + sSuffix, 'cbo') == 'Other') ? '' : 'none'); " & vbNewLine)
            sbScript.Append("   SetAttributeByID('txt'+ sSampleSize+ 'Value' + sSuffix, '', 'display', sStyle); " & vbNewLine)
            sbScript.Append("   SetComboBoxByID('cbo'+ sSampleSize + sSuffix, 'hd'+ sSampleSize + sSuffix, ''); " & vbNewLine)
            sbScript.Append("} " & vbNewLine)
            ' -----------------------------------------------------------------

            ' -- Get Sample Size Value ----------------------------------------
            sbScript.Append("function jsGetSampleSizeValue(sSampleSize, jIdx) { " & vbNewLine)
            sbScript.Append("  var sSuffix = '', iSizeValue = 0; " & vbNewLine)
            sbScript.Append("  if(jIdx >= 0) sSuffix =  '_' + jIdx;" & vbNewLine)
            sbScript.Append("  if(getInteger(GetValueByID('cbo' + sSampleSize + sSuffix, 'cboidx')) > 0 && IsBlank(GetValueByID('hd' + sSampleSize + sSuffix, ''))){ " & vbNewLine)
            sbScript.Append("      iSizeValue = getNumeric(GetValueByID('txt' + sSampleSize + 'Value' + sSuffix, '')); " & vbNewLine)
            sbScript.Append("  }" & vbNewLine)
            sbScript.Append("  return iSizeValue;  " & vbNewLine)
            sbScript.Append("} " & vbNewLine)
            ' -----------------------------------------------------------------

            ' -- Page Load ----------------------------------------------------
            sbScript.Append(" function jsContentPageLoad() { " & vbNewLine)

            If blnRefresh Then
                sbScript.Append(" SetParentValueByID('hdQRPOItemHdrIDNotToUpdate','','" & IIf(intQuantityEntryMode > 0, Trim(strQRPOItemHdrID), "") & "'); " & vbNewLine)
                sbScript.Append(" SetParentAttributeByID('btnRefreshFromChild','','click',''); " & vbNewLine)
            End If

            If intCloseMe = 1 Then sbScript.Append(" CloseME(); " & vbNewLine)

            If Not Page.IsPostBack Then
                sbScript.Append("   jsSetWindowPosition(980, screen.availHeight - 20, true);" & vbNewLine)
            End If
            sbScript.Append(" } " & vbNewLine)
            ' ----------------------------------------------------------------

            ' -- Reset Overall Inspection Level  -----------------------------
            sbScript.Append(" function jsResetOverallInspectionLevel(selectedID) { " & vbNewLine)
            If blnPackagingAppearance Then
                sbScript.Append("   SetValueByID('cboPKG_App_InspectionLevelID','vcbo', GetValueByID(selectedID,'vcbo')); " & vbNewLine)
                sbScript.Append("   GetQRSampleSizeForPacking('cboPKG_App_InspectionLevelID','PKG_App');" & vbNewLine)
            End If
            If blnPackagingMeasurement Then
                sbScript.Append("   SetValueByID('cboPKG_Me_InspectionLevelID','vcbo', GetValueByID(selectedID,'vcbo')); " & vbNewLine)
                sbScript.Append("   GetQRSampleSizeForPacking('cboPKG_Me_InspectionLevelID','PKG_Me');" & vbNewLine)
            End If
            If blnBarcodes Then
                sbScript.Append("   SetValueByID('cboBarcode_InspectionLevelID','vcbo', GetValueByID(selectedID,'vcbo')); " & vbNewLine)
                sbScript.Append("   GetQRSampleSizeForPacking('cboBarcode_InspectionLevelID','Barcode');" & vbNewLine)
            End If
            If blnOnSiteTest Then
                sbScript.Append("   for(var i = 1; i < InspectionReportEntryOnSite_Table.rows.length; i++){ " & vbNewLine)
                sbScript.Append("   SetValueByID('cboInspectionReportEntryOnSite_InspectionLevel_' + i,'vcbo', GetValueByID(selectedID,'vcbo')); " & vbNewLine)
                sbScript.Append("   } " & vbNewLine)
            End If
            If blnWorkmanship Then
                sbScript.Append("   SetValueByID('cboWorkmanShip_QRInspectionLevel','vcbo', GetValueByID(selectedID,'vcbo')); " & vbNewLine)
                sbScript.Append("   SetComboBoxByID('cboWorkmanShip_QRInspectionLevel','hdWorkmanShip_QRInspectionLevel','') " & vbNewLine)
            End If
            sbScript.Append("} " & vbNewLine)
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

            ' following function added by mohit on 07 may 2015, to support automatic change of [Overall Result] on the basis 
            ' of [Workmanship Result] and [Item Measurement Result] and Other Sections...
            ' -- Set OverAll Result --------------------------------------------
            sbScript.Append("function jsSetOverAllResult(cboID) { " & vbNewLine)
            sbScript.Append("   SetComboBoxByID('cbo' + cboID, 'hd' + cboID,'');" & vbNewLine)
            sbScript.Append("   if (GetValueByID('cboWorkmanShip_InspectionResultID','cbo') == 'Fail') {" & vbNewLine)
            sbScript.Append("       SetValueByID('cboOverall_InspectionResultID','cboidx', GetValueByID('cboWorkmanShip_InspectionResultID','cboidx')); " & vbNewLine)
            sbScript.Append("       SetValueByID('hdOverall_InspectionResultID','', GetValueByID('cboWorkmanShip_InspectionResultID','vcbo')); " & vbNewLine)
            sbScript.Append("   } " & vbNewLine)
            sbScript.Append("   else if (GetValueByID('cboItemMeasurement_InspectionResultID','cbo') == 'Fail') {" & vbNewLine)
            sbScript.Append("       SetValueByID('cboOverall_InspectionResultID','cboidx', GetValueByID('cboItemMeasurement_InspectionResultID','cboidx')); " & vbNewLine)
            sbScript.Append("       SetValueByID('hdOverall_InspectionResultID','', GetValueByID('cboItemMeasurement_InspectionResultID','vcbo')); " & vbNewLine)
            sbScript.Append("   } " & vbNewLine)
            sbScript.Append("   else if (GetValueByID('cboOnSiteTest_InspectionResultID','cbo') == 'Fail') {" & vbNewLine)
            sbScript.Append("       SetValueByID('cboOverall_InspectionResultID','cboidx', GetValueByID('cboOnSiteTest_InspectionResultID','cboidx')); " & vbNewLine)
            sbScript.Append("       SetValueByID('hdOverall_InspectionResultID','', GetValueByID('cboOnSiteTest_InspectionResultID','vcbo')); " & vbNewLine)
            sbScript.Append("   } " & vbNewLine)
            sbScript.Append("   else if (GetValueByID('cboPKG_Me_InspectionResultID','cbo') == 'Fail') {" & vbNewLine)
            sbScript.Append("       SetValueByID('cboOverall_InspectionResultID','cboidx', GetValueByID('cboPKG_Me_InspectionResultID','cboidx')); " & vbNewLine)
            sbScript.Append("       SetValueByID('hdOverall_InspectionResultID','', GetValueByID('cboPKG_Me_InspectionResultID','vcbo')); " & vbNewLine)
            sbScript.Append("   } " & vbNewLine)
            sbScript.Append("   else if (GetValueByID('cboPKG_App_InspectionResultID','cbo') == 'Fail') {" & vbNewLine)
            sbScript.Append("       SetValueByID('cboOverall_InspectionResultID','cboidx', GetValueByID('cboPKG_App_InspectionResultID','cboidx')); " & vbNewLine)
            sbScript.Append("       SetValueByID('hdOverall_InspectionResultID','', GetValueByID('cboPKG_App_InspectionResultID','vcbo')); " & vbNewLine)
            sbScript.Append("   } " & vbNewLine)
            sbScript.Append("   else if (GetValueByID('cboBarcode_InspectionResultID','cbo') == 'Fail') {" & vbNewLine)
            sbScript.Append("       SetValueByID('cboOverall_InspectionResultID','cboidx', GetValueByID('cboBarcode_InspectionResultID','cboidx')); " & vbNewLine)
            sbScript.Append("       SetValueByID('hdOverall_InspectionResultID','', GetValueByID('cboBarcode_InspectionResultID','vcbo')); " & vbNewLine)
            sbScript.Append("   } " & vbNewLine)

            sbScript.Append("   else if (GetValueByID('cboItemMeasurement_InspectionResultID','cbo') == 'Hold') {" & vbNewLine)
            sbScript.Append("       SetValueByID('cboOverall_InspectionResultID','cboidx', GetValueByID('cboItemMeasurement_InspectionResultID','cboidx')); " & vbNewLine)
            sbScript.Append("       SetValueByID('hdOverall_InspectionResultID','', GetValueByID('cboItemMeasurement_InspectionResultID','vcbo')); " & vbNewLine)
            sbScript.Append("   } " & vbNewLine)
            sbScript.Append("   if (GetValueByID('cboWorkmanShip_InspectionResultID','cbo') == 'Hold') {" & vbNewLine)
            sbScript.Append("       SetValueByID('cboOverall_InspectionResultID','cboidx', GetValueByID('cboWorkmanShip_InspectionResultID','cboidx')); " & vbNewLine)
            sbScript.Append("       SetValueByID('hdOverall_InspectionResultID','', GetValueByID('cboWorkmanShip_InspectionResultID','vcbo')); " & vbNewLine)
            sbScript.Append("   } " & vbNewLine)
            sbScript.Append("   else if (GetValueByID('cboOnSiteTest_InspectionResultID','cbo') == 'Hold') {" & vbNewLine)
            sbScript.Append("       SetValueByID('cboOverall_InspectionResultID','cboidx', GetValueByID('cboOnSiteTest_InspectionResultID','cboidx')); " & vbNewLine)
            sbScript.Append("       SetValueByID('hdOverall_InspectionResultID','', GetValueByID('cboOnSiteTest_InspectionResultID','vcbo')); " & vbNewLine)
            sbScript.Append("   } " & vbNewLine)
            sbScript.Append("   else if (GetValueByID('cboPKG_Me_InspectionResultID','cbo') == 'Hold') {" & vbNewLine)
            sbScript.Append("       SetValueByID('cboOverall_InspectionResultID','cboidx', GetValueByID('cboPKG_Me_InspectionResultID','cboidx')); " & vbNewLine)
            sbScript.Append("       SetValueByID('hdOverall_InspectionResultID','', GetValueByID('cboPKG_Me_InspectionResultID','vcbo')); " & vbNewLine)
            sbScript.Append("   } " & vbNewLine)
            sbScript.Append("   else if (GetValueByID('cboPKG_App_InspectionResultID','cbo') == 'Hold') {" & vbNewLine)
            sbScript.Append("       SetValueByID('cboOverall_InspectionResultID','cboidx', GetValueByID('cboPKG_App_InspectionResultID','cboidx')); " & vbNewLine)
            sbScript.Append("       SetValueByID('hdOverall_InspectionResultID','', GetValueByID('cboPKG_App_InspectionResultID','vcbo')); " & vbNewLine)
            sbScript.Append("   } " & vbNewLine)
            sbScript.Append("   else if (GetValueByID('cboBarcode_InspectionResultID','cbo') == 'Hold') {" & vbNewLine)
            sbScript.Append("       SetValueByID('cboOverall_InspectionResultID','cboidx', GetValueByID('cboBarcode_InspectionResultID','cboidx')); " & vbNewLine)
            sbScript.Append("       SetValueByID('hdOverall_InspectionResultID','', GetValueByID('cboBarcode_InspectionResultID','vcbo')); " & vbNewLine)
            sbScript.Append("   } " & vbNewLine)

            sbScript.Append("   else if (GetValueByID('cboItemMeasurement_InspectionResultID','cbo') == 'Pass' && GetValueByID('cboWorkmanShip_InspectionResultID','cbo') == 'Pass' && GetValueByID('cboBarcode_InspectionResultID','cbo') == 'Pass' && GetValueByID('cboPKG_App_InspectionResultID','cbo') == 'Pass' && GetValueByID('cboPKG_Me_InspectionResultID','cbo') == 'Pass' && GetValueByID('cboOnSiteTest_InspectionResultID','cbo') == 'Pass') {" & vbNewLine)
            sbScript.Append("       SetValueByID('cboOverall_InspectionResultID','cboidx', GetValueByID('cboItemMeasurement_InspectionResultID','cboidx')); " & vbNewLine)
            sbScript.Append("       SetValueByID('hdOverall_InspectionResultID','', GetValueByID('cboItemMeasurement_InspectionResultID','vcbo')); " & vbNewLine)
            sbScript.Append("   } " & vbNewLine)
            sbScript.Append(" } " & vbNewLine)

            ' ----------------------------------------------------------------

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
            sbScript.Append("   sUrl = '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/QR/ImageBox.aspx?Section=" & "' + Section + '&SectionID=' + SectionID + '&PONo=" & dtQRItemHdr.Rows(0).Item("BuyerPONo") & "'  +  '&ItemDescr=" & Replace(FrontObject.FixJSText(dtQRItemHdr.Rows(0).Item("CustomerItemRef") & " -  " & dtQRItemDtl.Rows(0).Item("ItemDescr")), Chr(10), " ") & "'; " & vbNewLine)
            sbScript.Append("   jsC1Window_Show(sUrl, 'Images', 1, false, false, 980, 615, true);" & vbNewLine)
            sbScript.Append(" } " & vbNewLine)
            ' ----------------------------------------------------------------

            sbScript.Append(BuildJScript_QRItemDetails_QuantityDetails())
            If blnPackagingAppearance Then sbScript.Append(BuildJScript_QRItemDetails_PackagingAppearance())
            If blnPackagingMeasurement Then sbScript.Append(BuildJScript_QRItemDetails_PackagingMeasurement())
            If blnBarcodes Then sbScript.Append(BuildJScript_QRItemDetails_Barcodes())
            If blnOnSiteTest Then sbScript.Append(BuildJScript_QRItemDetails_OnSiteTest())
            If blnWorkmanship Then sbScript.Append(BuildJScript_QRItemDetails_Workmanship())
            If blnSamplePurpose Then sbScript.Append(BuildJScript_QRItemDetails_SamplePurpose())
            If blnItemMeasurement Then
                'if condition added by mohit on 17 mar 2015 to support offline inspection
                If blnSync Then
                    sbScript.Append(BuildJScript_QRItemDetails_ItemMeasurement_Offline())
                Else
                    sbScript.Append(BuildJScript_QRItemDetails_ItemMeasurement())
                End If
            End If

            If blnDigital Then sbScript.Append(BuildJScript_QRItemDetails_DigitalImages())
            sbScript.Append(QRParamFxn.jsQRParamScript())
            sbScript.Append(QRFitnessFxn.jsQRFitnessScript())
            If blnProdSpecs Then sbScript.Append(BuildJScript_QRItemDetails_ProductSpecification())
            If intMoreParamFormat > 0 Then sbScript.Append(BuildJScript_QRItemDetails_MoreParameters())
            If blnFabricInspection Then sbScript.Append(BuildJScript_QRItemDetails_FabricInspection())
            ' Added By Amit Tiwari
            sbScript.Append(BuildJScript_QRItemDetails_DefectLists())
            sbScript.Append(Set_Detail_AuditInformation((dtDefectList1)))

            ' ----------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region

        'Private Function SaveQRItemDetails_InspectionHeader() As Boolean
        '    If Not blnOnSiteTest OrElse IsNothing(dtOnSiteMeasurement) Then Return True
        '    Dim strNewID As String = CommonFxn.GenerateNewID("FabricInspectionHdr")
        '    Dim query As String
        '    ' ------- Query to Save Header Details ----------------------------
        '    query = " OnSiteTest_IsApplicable = " & Val(dtQRItemHdr.Rows(0).Item("OnSiteTest_IsApplicable")) & ", " & _
        '        " OnSiteTest_InspectionResultID = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("OnSiteTest_InspectionResultID")) = "", "NULL", "'" & Trim(dtQRItemHdr.Rows(0).Item("OnSiteTest_InspectionResultID")) & "'") & ", " & _
        '        " OnSiteTest_Remark = " & IIf(Trim(dtQRItemHdr.Rows(0).Item("OnSiteTest_Remark")) = "", "NULL", "N'" & Replace(Trim(dtQRItemHdr.Rows(0).Item("OnSiteTest_Remark")), "'", "''") & "'") & ", "

        '    query = "INSERT INTO FabricInspectionHdr(pRowID,InspectionNo,POID,QuantityRequiredShell,QuantityInhouseShell,ShrinkageShell,QuantityRequiredLining,QuantityInhouseLining,ShrinkageLining,QuantityRequiredOther,QuantityInhouseOther,ShrinkageOther,Construction,FabricCount,FabricWidth,Spirality,NoOfLot,TotalRollsInspected)"

        '    query &= "SELECT '" + strNewID + "','" + Trim(strQRHdrID) + "','" + dtQRItemHdr.Rows(0).Item("POID").ToString
        '    query &= "','" + (Val(Request("txtQuantityRequired_Shell"))).ToString + "','" + (Val(Request("txtQuantityInHouls_Shell"))).ToString + "','" + (Val(Request("txtShrinkage_Shell"))).ToString + "','" + (Val(Request("txtQuantityRequired_Lining"))).ToString + "','" + (Val(Request("txtQuantityInHouls_Lining"))).ToString + "','" + (Val(Request("txtShrinkage_Lining"))).ToString + "','" + (Val(Request("txtQuantityRequired_Other"))).ToString + "','" + (Val(Request("txtQuantityInHouls_Other"))).ToString + "','" + (Val(Request("txtShrinkage_Other"))).ToString + "','" + (Val(Request("txtConstruction"))).ToString + "','" + (Val(Request("txtFabricCount"))).ToString + "','" + (Val(Request("txtFabricWidth"))).ToString + "','" + (Val(Request("txtSpirality"))).ToString + "','" + (Val(Request("txtLotNo"))).ToString + "','" + (Val(Request("txtRollInspected"))).ToString + "'"

        '    ' -----------------------------------------------------------------
        '    If Trim(strQry) <> "" Then If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False

        '    Return True
        'End Function

        Private Function Set_Detail_AuditInformation(ByVal dtDefectList1 As DataTable) As String
            If dtDefectList1.Rows.Count > 0 Then
                query = "InspectionReportEntry_SetDefectList("
                query += "'" + dtDefectList1.Rows(0)("ContentShell").ToString() + "',"
                query += "'" + dtDefectList1.Rows(0)("ContentLining").ToString() + "',"
                query += "'" + dtDefectList1.Rows(0)("ContentOther").ToString() + "',"
                query += "'" + dtDefectList1.Rows(0)("ContentRemark").ToString() + "',"
                query += "'" + dtDefectList1.Rows(0)("CountShell").ToString() + "',"
                query += "'" + dtDefectList1.Rows(0)("CountLining").ToString() + "',"
                query += "'" + dtDefectList1.Rows(0)("CountOther").ToString() + "',"
                query += "'" + dtDefectList1.Rows(0)("CountRemark").ToString() + "',"
                query += "'" + dtDefectList1.Rows(0)("GSMShell").ToString() + "',"
                query += "'" + dtDefectList1.Rows(0)("GSMLining").ToString() + "',"
                query += "'" + dtDefectList1.Rows(0)("GSMOther").ToString() + "',"
                query += "'" + dtDefectList1.Rows(0)("GSMRemark").ToString() + "',"
                query += "'" + dtDefectList1.Rows(0)("FabricShell").ToString() + "',"
                query += "'" + dtDefectList1.Rows(0)("FabricLining").ToString() + "',"
                query += "'" + dtDefectList1.Rows(0)("FabricOther").ToString() + "',"
                query += "'" + dtDefectList1.Rows(0)("FabricRemark").ToString() + "',"
                query += "'" + dtDefectList1.Rows(0)("LotsShell").ToString() + "',"
                query += "'" + dtDefectList1.Rows(0)("LotsLining").ToString() + "',"
                query += "'" + dtDefectList1.Rows(0)("LotsOther").ToString() + "',"
                query += "'" + dtDefectList1.Rows(0)("LotsRemark").ToString() + "',"
                query += "'" + dtDefectList1.Rows(0)("RQtyShell").ToString() + "',"
                query += "'" + dtDefectList1.Rows(0)("RQtyLining").ToString() + "',"
                query += "'" + dtDefectList1.Rows(0)("RQtyOther").ToString() + "',"
                query += "'" + dtDefectList1.Rows(0)("RQtyRemark").ToString() + "',"
                query += "'" + dtDefectList1.Rows(0)("IQtyShell").ToString() + "',"
                query += "'" + dtDefectList1.Rows(0)("IQtyLining").ToString() + "',"
                query += "'" + dtDefectList1.Rows(0)("IQtyOther").ToString() + "',"
                query += "'" + dtDefectList1.Rows(0)("IQtyRemark").ToString() + "',"
                query += "'" + dtDefectList1.Rows(0)("ColorShell").ToString() + "',"
                query += "'" + dtDefectList1.Rows(0)("ColorLining").ToString() + "',"
                query += "'" + dtDefectList1.Rows(0)("ColorOther").ToString() + "',"
                query += "'" + dtDefectList1.Rows(0)("ColorRemark").ToString() + "',"
                query += "'" + dtDefectList1.Rows(0)("GPTShell").ToString() + "',"
                query += "'" + dtDefectList1.Rows(0)("GPTLining").ToString() + "',"
                query += "'" + dtDefectList1.Rows(0)("GPTOther").ToString() + "',"
                query += "'" + dtDefectList1.Rows(0)("GPTRemark").ToString() + "',"
                query += "'" + dtDefectList1.Rows(0)("FPTShell").ToString() + "',"
                query += "'" + dtDefectList1.Rows(0)("FPTLining").ToString() + "',"
                query += "'" + dtDefectList1.Rows(0)("FPTOther").ToString() + "',"
                query += "'" + dtDefectList1.Rows(0)("FPTRemark").ToString() + "'"
                query += ");"
                Return query
            Else
                Return ""
            End If
        End Function

    End Class
End Namespace