Namespace BuyerEaseBH

    Partial Class InspectionReportEntryViaHTML
        Inherits System.Web.UI.Page

        Public DataSet As DataSet
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public QRParamFxn As QRQualiltyParameter
        Public QRProductinStatusFxn As QRProductionStatus
        Public DicCapFxn As DictionaryCaption

        Public dtHdr, dtItemHdr, dtQRComment, dtSize, dtShipTo, dtShipToSize, dtDigitals As DataTable

        Public strOptionID, scScript, sVal, strpRowID, strVendorEmailID, strQry, strQRStatus, strBtnCaption, strPOTypeID, strPOItemNO, arrConfig() As String
        Public intDtFormat, intMode, intInspectionMode, intLoop, iRule_POTnATargetDate, int2InspectCartons, intAQLFormula, intPOTestReportMode, intVendorAcceptance, iIntimationExpireDuration, intMoreParamFormat As Integer
        Public blnShowAllPorts, blnShowSizeQty, blnShowShipToQty, blnWorkmanship, IsPOApprovalEnabled, _
               blnOverAllInspection, blnPackagingAppearance, blnPackagingMeasurement, blnBarcodes, blnOnSiteTest, blnSamplePurpose, blnItemMeasurement, blnDigital As Boolean

#Region " Web Form Designer Generated Code "
        'This call is required by the Web Form Designer.
        <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()

        End Sub

        Private Sub Page_Init(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Init
            'CODEGEN: This method call is required by the Web Form Designer
            'Do not modify it using the code editor.
            InitializeComponent()
        End Sub

#End Region

        Private Sub FetchParam()
            Dim aVal() As String
            sVal = ""
            aVal = Split(Request.RawUrl, "Session=")
            If aVal.Length > 1 Then sVal = aVal(1)

            sVal = CommonFxn.DecrypStr(sVal)
            aVal = Split(sVal, "|")
            strpRowID = Trim(aVal(0))
            If aVal.Length > 1 Then strVendorEmailID = aVal(1)
        End Sub

        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(InspectionReportEntryViaHTML))
            blnShowAllPorts = True
            'Put user code to initialize the page here
            CommonFxn = Session("CommonFxn")
            DicCapFxn = New DictionaryCaption(CommonFxn)
            FrontObject = New FrontCommon(CommonFxn, DicCapFxn)
            POFxn = New POClass(CommonFxn)
            QRParamFxn = New QRQualiltyParameter(CommonFxn)
            QRProductinStatusFxn = New QRProductionStatus(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
            Dim str1 As String
            strOptionID = "301021000"
            'strpRowID = "DEL0010282"
            If Not CommonFxn.User.LoggedIn Then
                strpRowID = Trim(Request("hdRowID"))
                strVendorEmailID = Trim(Request("hdVendorEmailID"))
                If strpRowID = "" Then FetchParam()
                'Else
                '    Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            End If

            If Trim(strpRowID) = "" OrElse Val(FrontObject.RetrieveInfo("QRFeedbackhdr", "pRowID = '" & Trim(strpRowID) & "'", "ISNULL(InspectionVersion,0)")) < 1 Then
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/QR/QRPOItemListHelp.aspx?OptionID=" & strOptionID)
                Exit Sub
            End If

            scScript = ""
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)
            IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0
            iRule_POTnATargetDate = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~53"))

            If Not LoadDataTables() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            DicCapFxn.LoadDictionaryCaption("51")

            Me.Title = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~544") & " - " & FrontObject.removeZeros(Trim(strpRowID), 3)
        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub

#Region " Load Data "
        Private Function LoadDataTables() As Boolean
            Dim iVal As Integer = 0

            ' ======== Load Query ==========================================================================
            ' -------- Load Header ---------------------------------------------
            strQry = " SELECT QRHdr.pRowID, QRHdr.POType, QRHdr.DefectListType, QRHdr.InspectionDt, QRHdr.RecApproveDt, QRHdr.RecApproveUser, " & _
                " QRHdr.AQLFormula, QRHdr.AutoFillQty, QRHdr.AutoFillAcceptedQty, QRHdr.AutoFillCarton, ISNULL(QRHdr.QRParamFormat,0) As QRParamFormat, " & _
                " ISNULL(QRHdr.CustomerID,'') as CustomerID, ISNULL(Cust.DisplayName,'') as Customer, " & _
                " CustomerAbbrv = (CASE WHEN ISNULL(Cust.Abbrv,'') <> '' Then ISNULL(Cust.Abbrv,'') ELSE ISNULL(Cust.DisplayName,'') END), " & _
                " ISNULL(QRHdr.CompanyID,'') as CompanyID, ISNULL(Co.DisplayName,'') as CompanyName, " & _
                " ISNULL(QRHdr.VendorID, '') as VendorID, ISNULL(Ven.DisplayName,'') as Vendor, " & _
                " VendorAbbrv = (CASE WHEN ISNULL(Ven.Abbrv,'') <> '' Then ISNULL(Ven.Abbrv,'') ELSE ISNULL(Ven.DisplayName,'') END), " & _
                " ISNULL(QRHdr.VendorAddress, '') as VendorAddressID, ISNULL(VenAdd.DisplayName, '') as VendorAddress, QRHdr.VendorContact, " & _
                " ISNULL(QRHdr.QRID,'') as QRID, ISNULL(shQR.UserName,'') As QR, ISNULL(shQR.Email,'') As QREmail, " & _
                " ISNULL(QRHdr.InspectorID, '') as InspectorID, ISNULL(sdQR.UserName,'') as Inspector, ISNULL(sdQR.Email,'') As InspectorEmail, " & _
                " ISNULL(QRHdr.ActivityID, '') as ActivityID, ISNULL(gActivity.MainDescr,'') As Activity, " & _
                " ActivityAbbrv = (CASE WHEN ISNULL(gActivity.Abbrv,'') <> '' Then ISNULL(gActivity.Abbrv,'') ELSE ISNULL(gActivity.MainDescr,'') END), " & _
                " ISNULL(QRHdr.SampleCodeID, '') as SampleCodeID, ISNULL(SampleSize.MainDescr,'') as SampleSizeDescr, " & _
                " ISNULL(QRHdr.InspectionLevel, '') as InspectionLevelID, " & _
                " InspectionLvlDescr = (Case ISNULL(InsLvl.InspAbbrv,'') When '' Then ISNULL(InsLvl.InspDescr,'') Else ISNULL(InsLvl.InspAbbrv,'') End), " & _
                " ISNULL(QRHdr.QLMajor,'') as QLMajorID, ISNULL(QLMajor.QualityLevel,'') As QualityMajorDescr, " & _
                " ISNULL(QRHdr.QLMinor, '') as QLMinorID, ISNULL(QLMinor.QualityLevel,'') As QualityMinorDescr, " & _
                " QRHdr.AvailableQty, QRHdr.AllowedInspectionQty, QRHdr.InspectedQty, QRHdr.AcceptedQty, QRHdr.ShortStockQty, " & _
                " QRHdr.CartonsPacked, QRHdr.AllowedCartonInspection, QRHdr.CartonsInspected, " & _
                " QRHdr.CritialDefectsAllowed, QRHdr.MajorDefectsAllowed, QRHdr.MinorDefectsAllowed, " & _
                " QRHdr.CriticalDefect, QRHdr.MajorDefect, QRHdr.MinorDefect, " & _
                " ISNULL(QRHdr.Status, '') as Status, ISNULL(sysStatus.MainDescr,'') As StatusDescr, " & _
                " ISNULL(QRHdr.ArrivalTime, '') as ArrivalTime, ISNULL(QRHdr.InspStartTime,'') As InspStartTime, " & _
                " ISNULL(QRHdr.CompleteTime,'') As CompleteTime, "

            If CommonFxn.User.ContactType = 1 Then          ' Customer
                strQry &= " (Case ISNULL(QRHdr.CustomerID,'') When '" & CommonFxn.User.ContactID & "' Then '05' Else '-1' End) As TeamMode, "
            ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
                strQry &= " (Case ISNULL(QRHdr.VendorID,'') When '" & CommonFxn.User.ContactID & "' Then '05' Else '-1' End) As TeamMode, "
            Else
                strQry &= " [dbo].[GetQRTeamModeX] (QRHdr.QRID,QRHdr.pRowID,'" & CommonFxn.User.ID & "') As TeamMode, "
            End If

            strQry &= " DateAdd(ss," & CommonFxn.User.TimeDiff & ",QRHdr.recAddDt) recAddDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",QRHdr.recDt) recDt, " & _
                " ISNULL(um.UserName,'') As recUserName, ISNULL(Addum.UserName,'') As recAddUserName, " & _
                " ISNULL(QRHdr.POQAStatusID,'') as POQAStatusID, ISNULL(gdPOQAStatus.MainDescr,'') as POQAStatusDs, 0 as POStatusDirty, " & _
                " ISNULL(QRHdr.POQAStatusChangeID,'') as POQAStatusChangeID, ISNULL(gdPOQAChange.MainDescr,'') as POQAStatusChangeDs, QRHdr.POQAStatusChangeDescr, " & _
                " POQAStatusReason = (Case When QRHdr.POQAStatusChangeID is null Then QRHdr.POQAStatusChangeDescr Else ISNULL(gdPOQAChange.MainDescr,'') End), " & _
                " " & _
                " (Select Count(*) from Enclosures e1 Where e1.ContextType = '71' And e1.ContextID = QRHdr.pRowID) As EnclCount, " & _
                " Count=(Select Count(*) From POQAStatusHistory where POQAStatusHistory.InspectionID = QRHdr.pRowID and POQAStatusHistory.Type='21'), " & _
                " ISNULL(QRHdr.TypeofInspection, '') as TypeofInspection, ISNULL(gmstTOI.MainDescr,'') as TypeofInspectionDescr, " & _
                " ISNULL(QRHdr.InspectionPlan, '') as InspectionPlan, ISNULL(gmstIP.MainDescr,'') as InspectionPlanDescr, " & _
                " ISNULL(QRHdr.SamplingPlan, '') as SamplingPlan, ISNULL(gmstSP.MainDescr,'') as SamplingPlanDescr, " & _
                " CONVERT(VARCHAR(100),'') As PONo, CONVERT(VARCHAR(MAX),'') As BuyerPONo, CONVERT(VARCHAR(10),'') As POID, CONVERT(int,0) As POStatus, " & _
                " " & _
                " QRHdr.VendorAcceptanceIntimation, ISNULL(VendorAcceptancePrintFormate,0) As VendorAcceptancePrintFormate, " & _
                " VendorAcceptanceIntimationHours = ISNULL(DATEDIFF(hh,QRHdr.VendorAcceptanceIntimation, (CASE WHEN QRHdr.VendorAcceptanceOn is null THEN getdate() ELSE QRHdr.VendorAcceptanceOn END)),0), " & _
                " QRHdr.VendorAcceptanceOn, ISNULL(QRHdr.VendorAcceptanceComment,'') As VendorAcceptanceComment, " & _
                " ISNULL(QRHdr.VendorAcceptanceHostAddress,'') As VendorAcceptanceHostAddress, " & _
                " ISNULL(VAum.UserName,'') As VendorAppectanceByUser, ISNULL(VendorAppectanceByName,'') As VendorAppectanceByName, " & _
                " ISNULL(VendorAppectanceByEmail,'') as VendorAppectanceByEmail, " & _
                " " & _
                " ISNULL(QRHdr.InspectionMode,0) As InspectionMode, QRHdr.ProductionCompletionDt, ISNULL(QRHdr.ProductionStatusRemark,'') As ProductionStatusRemark " & _
                " FROM QRFeedbackhdr QRHdr " & _
                " LEFT JOIN AssoHeader Cust On Cust.pRowID = QRHdr.CustomerID " & _
                " LEFT JOIN AssoHeader Co On CO.pRowID = QRHdr.CompanyID " & _
                " LEFT JOIN AssoHeader Ven On Ven.pRowID = QRHdr.VendorID " & _
                " LEFT JOIN AssoAddress VenAdd On VenAdd.pRowID = QRHdr.VendorAddress And VenAdd.AssoMainID = '02' " & _
                " LEFT JOIN SubTeamHeader shQR ON shQR.pRowID = QRHdr.QRID " & _
                " LEFT JOIN SubTeamDetail sdQR ON sdQR.pRowID = QRHdr.InspectorID " & _
                " LEFT JOIN GenMst gActivity On gActivity.pGenRowID = QRHdr.ActivityId  " & _
                " LEFT JOIN GenMst SampleSize On SampleSize.pGenRowID = QRHdr.SampleCodeID  " & _
                " LEFT JOIN GenMst gdPOQAStatus On gdPOQAStatus.pGenRowID = QRHdr.POQAStatusID " & _
                " LEFT JOIN GenMst gdPOQAChange On gdPOQAChange.pGenRowID = QRHdr.POQAStatusChangeID " & _
                " LEFT JOIN sysdata22 sysStatus On sysStatus.GenID = '36' And CONVERT(INT, sysStatus.MainID) = CONVERT(INT, QRHdr.Status) " & _
                " Left Join InsplvlHdr InsLvl On InsLvl.pRowId = QRHdr.InspectionLevel " & _
                " Left Join QualityLevel QLMajor On QLMajor.pRowId = QRHdr.QLMajor " & _
                " Left Join QualityLevel QLMinor On QLMinor.pRowId = QRHdr.QLMInor " & _
                " LEFT JOIN UserMaster um On um.pUserID = QRHdr.recUser " & _
                " LEFT JOIN UserMaster Addum On Addum.pUserID = QRHdr.recAddUser " & _
                " LEFT JOIN UserMaster VAum On VAum.pUserID = QRHdr.VendorAppectanceByID " & _
                " Left Join genmst gmstTOI On gmstTOI.pgenrowid = QRHdr.TypeofInspection " & _
                " Left Join genmst gmstIP On gmstIP.pgenrowid = QRHdr.InspectionPlan " & _
                " Left Join genmst gmstSP On gmstSP.pgenrowid = QRHdr.SamplingPlan " & _
                " Where QRHdr.pRowID = '" & Trim(strpRowID) & "'"
            If CommonFxn.User.ContactType > 0 Then
                strQry &= " And " & IIf(CommonFxn.User.ContactType = 2, "QRHdr.VendorID", "QRHdr.CustomerID") _
                    & " = '" & CommonFxn.User.ContactID & "' "
                If Trim(CommonFxn.User.AssoContactID) <> "" Then
                    strQry &= " And QRHdr.pRowID in (Select QRPOItemDtl.QRHdrID From QRPOItemDtl " & _
                        "               INNER JOIN POItemDtl on POItemDtl.pRowID = QRPOItemDtl.POItemDtlRowID " & _
                        "               INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                        "               INNER JOIN POHdr on POHdr.pRowID = POItemHdr.POID " & _
                        "               Where QRPOItemDtl.QRHdrID = QRHdr.pRowID " & _
                        "                   And " & IIf(CommonFxn.User.ContactType = 2, "POHdr.MerchID", "POHdr.BuyerID") & _
                        "                               = '" & Trim(CommonFxn.User.AssoContactID) & "' ) "
                End If
            End If
            ' ------------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            If IsNothing(DataSet) OrElse DataSet.Tables.Count < 1 OrElse DataSet.Tables(0).Rows.Count < 1 Then Return False
            dtHdr = DataSet.Tables(0)
            ' ==============================================================================================

            ' ---- Set Mode ----------------------------------------------------
            intMode = 0
            '-------------------------------------------------------------------

            ' ---- Set Variables -----------------------------------------------
            strpRowID = Trim(dtHdr.Rows(0).Item("pRowID"))
            strPOTypeID = dtHdr.Rows(0).Item("POType")
            strQRStatus = Trim(dtHdr.Rows(0).Item("Status"))
            intInspectionMode = Val(dtHdr.Rows(0).Item("InspectionMode"))
            intMoreParamFormat = Val(dtHdr.Rows(0).Item("QRParamFormat"))
            intAQLFormula = Val(dtHdr.Rows(0).Item("AQLFormula")) : blnOverAllInspection = True '' intAQLFormula > 1

            '' 0~Square root of To-Inspect-Qty|1~Square Root of Available-Cartons|3~Double of Square Root of Available-Cartons|2~(To-Inspect Qty) * (Cartons Packed) / (Available QTY)|9~Hide
            int2InspectCartons = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.NoOfToInspectCartonCalculation, Trim(dtHdr.Rows(0).Item("ActivityID")))

            ' 0~Not Required|2~Intimation Only|6~Acceptance Required, Intimate with link only|7~Acceptance Required, Intimate with report only|9~Acceptance Required, Intimate with link and report
            intVendorAcceptance = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.VendorAcceptance, Trim(dtHdr.Rows(0).Item("ActivityID")))

            ' 0~Not Applicable|1~Applicable
            blnShowSizeQty = (intInspectionMode < 4) : blnShowShipToQty = blnShowSizeQty
            If blnShowSizeQty AndAlso FrontObject.ActivityGroupID(Trim(dtHdr.Rows(0).Item("ActivityID"))) <> FrontCommon.InspectionActivityGroup.Final Then
                blnShowSizeQty = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.SizeWiseQuantities, Trim(dtHdr.Rows(0).Item("ActivityID"))) > 0
                blnShowShipToQty = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.PortWiseQuantities, Trim(dtHdr.Rows(0).Item("ActivityID"))) > 0
            End If

            ' 0~Show|7~Hide
            blnPackagingAppearance = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.PackagingAppearance, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 7

            '' 0~Show & Always Print|1~Show, but print if specified|7~Hide
            blnPackagingMeasurement = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.PackagingMeasurement, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 7

            
            '' 0~Show|7~Hide
            blnBarcodes = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.BarcodeDetails, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 7

            '' 0~Show & Always Print|1~Show, but print if specified|2~Show, Do not print|7~Hide
            blnWorkmanship = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.WorkmanshipAndDefectChecklist, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 5

            '' 0~Show & Always Print|1~Show, but print if specified|7~Hide
            blnOnSiteTest = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.OnSiteTestsDuringInspection, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 7

            '' 0~Show & Always Print|1~Show, but print if specified|7~Hide
            blnSamplePurpose = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.SampleCollectedDuringInspection, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 7

            '' 0~Show & Always Print|1~Show, but print if specified|7~Hide
            blnItemMeasurement = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.ItemMeasurement, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 7

            '' 0~Show Test Activities As Required|3~Show Test Reports as Available|1~Show, but do not print|7~Hide
            intPOTestReportMode = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.TestReportsAsPerTnA, Trim(dtHdr.Rows(0).Item("ActivityID")))

            '' 0~Show & Always Print|1~Show, but print if specified|7~Hide
            blnDigital = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.DigitalsPhotosImages, Trim(dtHdr.Rows(0).Item("ActivityID"))) < 7
            ' ------------------------------------------------------------------

            ' ======== Load Details ========================================================================
            ' -- Load PO Item Details ------------------------------------------
            LoadItemDetails()
            ' ------------------------------------------------------------------

            ' ---- Load Quality Parameters -------------------------------------
            QRParamFxn.LoadQRParamDetails(intMode, Trim(dtHdr.Rows(0).Item("pRowID")), , FrontObject.ActivityGroupID(Trim(dtHdr.Rows(0).Item("ActivityID"))), , True)
            ' ------------------------------------------------------------------

            ' ---- Load Productin Status -------------------------------------
            QRProductinStatusFxn.LoadQRProductionStatusDetails(intMode, Trim(dtHdr.Rows(0).Item("pRowID")), FrontObject.ActivityGroupID(Trim(dtHdr.Rows(0).Item("ActivityID"))))
            ' ------------------------------------------------------------------
            ' ==============================================================================================
            Return True
        End Function

        Private Sub LoadItemDetails()
            Dim strOrderBy As String
            strOrderBy = ""

            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~28")) > 0 AndAlso intInspectionMode < 4 Then
                If intInspectionMode < 1 Then strOrderBy &= " (CASE WHEN ISNULL(PO.BuyerPONo,'') <> '' THEN ISNULL(PO.BuyerPONo,'') ELSE ISNULL(PO.IIPONo,'') END), "
                strOrderBy &= "(CASE WHEN PO.POType < 50 AND ISNULL(Hdr.CustomerItemRef,'') <> '' THEN ISNULL(Hdr.CustomerItemRef,'') WHEN PO.POType >= 50 AND ISNULL(Hdr.VendorItemRef,'') <> '' THEN ISNULL(Hdr.VendorItemRef,'') ELSE '' END)+ '' +  ISNULL(DtlItm.ItemNo,'') + '' + ISNULL(GenMst.MainDescr,'') "
            Else
                strOrderBy &= IIf(intInspectionMode > 3, "ISNULL(QRItemHdr.BaseMaterialID,''),", "") & " QRItem.QRPOItemHdrID, QRItem.pRowID "
            End If
            ' ======== Load Item Details ===================================================================
            ' -- Load Inspection Report PO Item Details ------------------------
            strQry = " Select QRItem.pRowID, QRItem.POItemDtlRowID, QRItem.QRHdrID, QRItem.QRPOItemHdrID, ISNULL(POTnA.pRowID,'') As POTnARowID, /*QRItem.POTnARowID, */ " & _
                " " & _
                " QRItem.AvailableQty, QRItem.AcceptedQty, QRItem.FurtherInspectionReqd, QRItem.ShortStockQty, " & _
                " " & _
                " ISNULL(QRItemHdr.SampleCodeID, '') as SampleCodeID, ISNULL(SampleSize.MainDescr,'') as SampleSizeDescr, " & _
                " QRItemHdr.AllowedInspectionQty, QRItemHdr.InspectedQty, " & _
                " QRItem.CartonsPacked2, QRItemHdr.CartonsPacked, QRItemHdr.AllowedCartonInspection, QRItemHdr.CartonsInspected, " & _
                " QRItemHdr.CriticalDefectsAllowed, QRItemHdr.MajorDefectsAllowed, QRItemHdr.MinorDefectsAllowed, " & _
                " QRItemHdr.CriticalDefect, QRItemHdr.MajorDefect, QRItemHdr.MinorDefect, " & _
                " " & _
                " ISNULL(QRItem.BaseMaterialID, '') As QRItemBaseMaterialID, ISNULL(QRItemMM.ItemDescr, '') As QRItemBaseMaterialDs, " & _
                " ISNULL(QRItem.BaseMaterial_AddOnInfo, '') As QRItemBaseMaterial_AddOnInfo, " & _
                " " & _
                " ISNULL(gdResult_PKG_App.MainDescr,'') As PKG_App_InspectionResult, " & _
                " ISNULL(gdResult_PKG_Me.MainDescr,'') As PKG_Me_InspectionResult, " & _
                " ISNULL(gdResult_Barcode.MainDescr,'') As Barcode_InspectionResult, " & _
                " ISNULL(gdResult_OnSiteTest.MainDescr,'') As OnSiteTest_InspectionResult, " & _
                " ISNULL(gdResult_ItemMeasurement.MainDescr,'') As ItemMeasurement_InspectionResult, " & _
                " ISNULL(gdResult_WorkmanShip.MainDescr,'') As WorkmanShip_InspectionResult, " & _
                " ISNULL(gdResult_Overall.MainDescr,'') As Overall_InspectionResult, " & _
                " TestReportStatus = [dbo].[GetQRItemTestReportStatus] (QRItem.QRPOItemHdrID, null), " & _
                " SamplePurpose_Count = (SELECT COUNT(*) FROM QRPOItemDtl_Sample_Purpose qd0 Where qd0.QRPOItemHdrID = QRItem.QRPOItemHdrID), " & _
                " Digital_Count = (SELECT COUNT(*) FROM QRPOItemDtl_Image qd0 Where qd0.QRPOItemHdrID = QRItem.QRPOItemHdrID), " & _
                " " & _
                " ISNULL(PO.BuyerPONo,'') + (CASE ISNULL(PO.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(PO.RevisionNumber,'') END) As PONO, " & _
                " ISNULL(PO.IIPONo,'') As IIPONo, ISNULL(PO.pRowID,'') As POID, PO.POType, " & _
                " PO.OrderType, ISNULL(genPOLvl.MainDescr,'') As POLevelDescr, ISNULL(GenPrjName.MainDescr,'') as ProjectNameDescr, ISNULL(GenPOCatg.MainDescr,'') as POCategoryDescr, " & _
                " ISNULL(PO.MRTeam,'') As MRTeam, ISNULL(shMR.UserName,'') As MRName, " & _
                " PO.ReciptDate, PO.BuyerPODt, Hdr.DeliveryDt, Hdr.ConfirmDelDt, ISNULL(Hdr.ShipTargetDt,Hdr.ConfirmDelDt) As ShipTargetDt, " & _
                " Hdr.ExFactory, Hdr.ExtendedDt, Hdr.HotStatus, ISNULL(gdShipVia.MainDescr, '') As ShipVia, " & _
                " ISNULL((Select Count(*) From POItemHdrDeliveryExtension DlyExtn " & _
                "                   Where DlyExtn.POItemHdrID = Hdr.pRowID),0) As NoOfExtension, " & _
                " ISNULL(Hdr.ExtendedDt,ISNULL(Hdr.ShipTargetDt,Hdr.ConfirmDelDt)) As LatestDelDt, " & _
                " ISNULL(Hdr.ETD,ISNULL(Hdr.ExtendedDt,ISNULL(Hdr.ShipTargetDt,Hdr.ConfirmDelDt))) As ETD, POTnA.EstimatedDt, " & _
                " ISNULL(Hdr.pRowID,'') As POHdrRowID, ISNULL(Hdr.ItemID,'') As SetItemID, ISNULL(DtlItm.ItemDescr,'') As ItemDescr, " & _
                " ISNULL(Hdr.SizeGroupID,'') as POSizeGroupID, Hdr.IDescr As ProductSize," & _
                " ISNULL(Hdr.CustomerItemRef,'') As CustomerItemRef, ISNULL(Hdr.CustomerItemDescr,'') As CustomerItemDescr, " & _
                " ISNULL(Hdr.VendorItemRef,'') As VendorItemRef, ISNULL(Hdr.OPQty, 0) As POMstPackQty, " & _
                " ISNULL(Dtl.pRowID,'') as PODtlRowID, ISNULL(Dtl.ItemID,'') as ItemID, " & _
                " " & IIf(intInspectionMode < 4, "ISNULL(Dtl.OrderQty, 0)", " ISNULL(POTnA.ReqdQty, 0) ") & " As OrderQty, " & _
                " ISNULL(GenMst.MainDescr,'') As ColorDescr, " & _
                " ISNULL(Dtl.ColorID,'') As ColorID, ISNULL(genClr.MainDescr,'') As ColorDescrDtl, " & _
                " ISNULL(Hdr.SizeGroupID, ISNULL(DtlItm.SizeGroupID,'')) As ItemSizeGroupID, ISNULL(gdProduct.numVal3,0) As IsSize, " & _
                " ISNULL(DtlItm.BaseMatID,'') As BaseMatID, ISNULL(mm.ItemDescr,'') As BaseMatDescr, " & _
                " ISNULL((Select Top 1 gdSz.SizeGroupDescr From POItemDtlSizeDtl poSz " & _
                "           INNER JOIN GenSizeGroupMst gdSz on gdSz.pRowID = poSz.ItemSizeID " & _
                "           Where poSz.POItemDtlID = Dtl.pRowID And poSz.SetSizeID is null),'') As SizeDescr, " & _
                " ISNULL(DtlItm.ItemNo,'') As ItemNo, ISNULL(gdProduct.MainDescr,'') As Product, Dtl.EndDt, " & _
                " ISNULL((Select Count(*) From POTnA a Where a.POItemDtlRowID = QRItem.POItemDtlRowID " & _
                "       And a.ActualDt is null And a.EstimatedDt is not null " & _
                "       And DateDiff(dd, a.EstimatedDt, POTnA.EstimatedDt) > 0 " & _
                "       And a.SubTeamID = POTnA.SubTeamID),0) As TnANotDoneCount, " & _
                " ISNULL((Select Count(*) From QRPOItemDtl AnyQRItem " & _
                "       INNER JOIN QRFeedbackhdr AnyQRHdr on AnyQRHdr.pRowID = AnyQRItem.QRHdrID " & _
                "                   And AnyQRHdr.ActivityID = QRHdr.ActivityID " & _
                "       Where AnyQRItem.POItemDtlRowID = QRItem.POItemDtlRowID " & _
                "       And AnyQRItem.QRHdrID <> QRItem.QRHdrID),0) as OtherQualityReportCount, " & _
                " ISNULL((SELECT Sum(Case " & _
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
                " 	        ),0) As EarlierInspected, " & _
                " ISNULL(QRItem.SampleRqstHdrlRowID, '') As SampleRqstHdrlRowID, ISNULL(SmplRqstHdr.OPQty,0) as MstPackQty, " & _
                " (Select Count(*) From POItemHdrShipToDtl Where POItemHdrShipToDtl.POItemHdrID =  Hdr.pRowID) As ShipToCount, " & _
                " 0 As recDirty, 1 As IsSelected, 0 As SizeBreakUP, 0 As ShipToBreakUP, " & _
                " POItemStatus = dbo.fnPOItemStatus(PO.Status, Hdr.Status, " & IIf(IsPOApprovalEnabled, 1, 0) & "), " & _
                " PO.Status as POStatus, Hdr.Status as ItemStatus " & _
                " FROM QRPOItemDtl QRItem " & _
                " INNER JOIN QRPOItemHdr QRItemHdr On QRItemHdr.pRowID = QRItem.QRPOItemHdrID " & _
                " INNER JOIN QRFeedbackHdr QRHdr on QRHdr.pRowID = QRItemHdr.QRHdrID " & _
                " INNER JOIN POItemDtl Dtl on Dtl.pRowID = QRItem.POItemDtlRowID " & _
                " INNER JOIN POItemHdr Hdr on Hdr.pRowID = Dtl.POItemHdrID  " & _
                " INNER JOIN POHdr PO on PO.pRowID = Hdr.POID " & _
                " LEFT JOIN vwMaterialMst QRItemMM On QRItemMM.pRowID = QRItemHdr.BaseMaterialID " & _
                " LEFT JOIN GenMst gdResult_Overall On gdResult_Overall.GenID = '530' AND gdResult_Overall.pGenRowID = QRItemHdr.Overall_InspectionResultID " & _
                " LEFT JOIN GenMst gdResult_PKG_App On gdResult_PKG_App.GenID = '530' AND gdResult_PKG_App.pGenRowID = QRItemHdr.PKG_App_InspectionResultID " & _
                " LEFT JOIN GenMst gdResult_PKG_Me On gdResult_PKG_Me.GenID = '530' AND gdResult_PKG_Me.pGenRowID = QRItemHdr.PKG_Me_InspectionResultID " & _
                " LEFT JOIN GenMst gdResult_Barcode On gdResult_Barcode.GenID = '530' AND gdResult_Barcode.pGenRowID = QRItemHdr.Barcode_InspectionResultID " & _
                " LEFT JOIN GenMst gdResult_OnSiteTest On gdResult_OnSiteTest.GenID = '530' AND gdResult_OnSiteTest.pGenRowID = QRItemHdr.OnSiteTest_InspectionResultID " & _
                " LEFT JOIN GenMst gdResult_ItemMeasurement On gdResult_ItemMeasurement.GenID = '530' AND gdResult_ItemMeasurement.pGenRowID = QRItemHdr.ItemMeasurement_InspectionResultID " & _
                " LEFT JOIN GenMst gdResult_WorkmanShip On gdResult_WorkmanShip.GenID = '530' AND gdResult_WorkmanShip.pGenRowID = QRItemHdr.WorkmanShip_InspectionResultID " & _
                " LEFT JOIN POTnA on POTnA.POItemDtlRowID = Dtl.pRowID And POTnA.ActivityID = QRHdr.ActivityID " & _
                "                               " & IIf(intInspectionMode > 3, "AND ISNULL(QRItemHdr.BaseMaterialID, '') = ISNULL(POTnA.MaterialID,'')", "") & "          " & _
                " LEFT JOIN ItemMst DtlItm On DtlItm.pRowID = Dtl.ItemID " & _
                " LEFT JOIN vwMaterialMst mm On mm.pRowID = DtlItm.BaseMatID " & _
                " LEFT JOIN gdProduct gdProduct On gdProduct.pGenRowID = DtlItm.ProdID " & _
                " LEFT JOIN GenMst On GenMst.pGenRowID = Hdr.ColorID And GenMst.GenID = '010' " & _
                " LEFT JOIN GenMst genClr On genClr.pGenRowID = Dtl.ColorID And genClr.GenID = '010' " & _
                " LEFT JOIN GenMst SampleSize On SampleSize.pGenRowID = QRItemHdr.SampleCodeID  " & _
                " LEFT JOIN GenMst genPOLvl On genPOLvl.pGenRowID = PO.POLevelID " & _
                " LEFT JOIN GenMst GenPrjName On GenPrjName.pGenRowID = PO.ProjectName " & _
                " LEFT JOIN GenMst GenPOCatg On GenPOCatg.pGenRowID = PO.POCatgID " & _
                " LEFT JOIN SampleRqstHdr SmplRqstHdr On SmplRqstHdr.pRowID = QRItem.SampleRqstHdrlRowID " & _
                " LEFT JOIN GenMst gdShipVia On gdShipVia.pGenRowID = Hdr.ShipModeID " & _
                " LEFT JOIN SubTeamHeader shMR ON shMR.pRowID = PO.MRTeam " & _
                " WHERE QRItem.QRHdrID = '" & Trim(strpRowID) & "' "
            If Trim(strOrderBy) <> "" Then strQry &= " ORDER BY " & Trim(strOrderBy)
            ' ------------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            dtItemHdr = DataSet.Tables(0)
            ' ==============================================================================================

            ' -- Load 1st PO Details -------------------------------------------
            If intInspectionMode = 1 AndAlso dtItemHdr.Rows.Count > 0 Then
                dtHdr.Rows(0).Item("POID") = Trim(dtItemHdr.Rows(0).Item("POID"))
                dtHdr.Rows(0).Item("PONo") = Trim(dtItemHdr.Rows(0).Item("IIPONo"))
                dtHdr.Rows(0).Item("BuyerPONo") = Trim(dtItemHdr.Rows(0).Item("PONO"))
                dtHdr.Rows(0).Item("POStatus") = Val(dtItemHdr.Rows(0).Item("POStatus"))
            End If
            ' ------------------------------------------------------------------

            ' ======== Load Inspection Report Comments =====================================================
            ' -- Build Query ---------------------------------------------------
            strQry = " Select pRowID, Comments, 0 As RemoveFlag " & _
                " From QRFeedbackComments " & _
                " Where QRHdrID = '" & Trim(strpRowID) & "' Order by pRowID "
            ' ------------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            dtQRComment = DataSet.Tables(0)
            ' ==============================================================================================

            ' ======== Load Ship-To And Size Details =======================================================
            ' -- Load Inspection Report PO Item Size Break-up ------------------
            strQry = " Select QRSz.QRPOItemDtlID, QRSz.SizeID, QRSz.AvailableQty, QRSz.AcceptedQty, QRSz.ShortStockQty " & _
                " From QRPOItemDtl QRItem " & _
                " INNER JOIN QRPOItemSizeDtl QRSz on QRSz.QRPOItemDtlID = QRItem.pRowID " & _
                " Where QRItem.QRHdrID = '" & Trim(strpRowID) & "' "
            ' ------------------------------------------------------------------

            ' -- Load Inspection Report PO Item Ship To Break-up ---------------
            strQry &= "               " & Chr(253) & "                " & _
                " Select QRShp.QRPOItemDtlID, QRShp.ShipToID, QRShp.AvailableQty, QRShp.AcceptedQty, QRShp.ShortStockQty " & _
                " From QRPOItemDtl QRItem " & _
                " INNER JOIN QRPOItemShipToDtl QRShp on QRShp.QRPOItemDtlID = QRItem.pRowID " & _
                " Where QRItem.QRHdrID = '" & Trim(strpRowID) & "' "
            ' ------------------------------------------------------------------

            ' -- Load Inspection Report PO Item Ship To & Size Break-up --------
            strQry &= "               " & Chr(253) & "                " & _
                " Select QRShpSz.QRPOItemDtlID, QRShpSz.ShipToID, QRShpSz.SizeID, QRShpSz.AvailableQty, QRShpSz.AcceptedQty, QRShpSz.ShortStockQty " & _
                " From QRPOItemDtl QRItem " & _
                " INNER JOIN QRPOItemShipToSizeDtl QRShpSz on QRShpSz.QRPOItemDtlID = QRItem.pRowID " & _
                " Where QRItem.QRHdrID = '" & Trim(strpRowID) & "' "
            ' ------------------------------------------------------------------

            ' -- Digitals Info -------------------------------------------------
            strQry &= "               " & Chr(253) & "                " & _
                " Select QRHdrID + '~' + ISNULL(QRPOItemHdrID,'') + '~' + ISNULL(img.Title,'') As Val, img.ImageName , " & _
                " ISNULL(img.ImagePathID,'') as PathToken " & _
                " From QRPOItemDtl_Image img " & _
                " Where img.QRHdrID = '" & Trim(strpRowID) & "' " & _
                " Order by img.QRPOItemHdrID, img.ImageSqn, img.pRowID "
            ' ------------------------------------------------------------------

            DataSet = CommonFxn.GetData(strQry)
            dtSize = DataSet.Tables(0)
            dtShipTo = DataSet.Tables(1)
            dtShipToSize = DataSet.Tables(2)
            dtDigitals = DataSet.Tables(3)
            ' ==============================================================================================
        End Sub
#End Region

#Region " Display Data "
#Region " PO Item Details "
        Public Sub DisplayPOItemDetails()
            If Trim(dtHdr.Rows(0).Item("pRowId")) = "" Then Exit Sub
            Dim intTotalColumn, intInspStatusColumn As Integer

            blnOverAllInspection = blnOverAllInspection AndAlso dtItemHdr.Select("Overall_InspectionResult <> ''").Length > 0
            blnPackagingAppearance = blnPackagingAppearance AndAlso dtItemHdr.Select("PKG_App_InspectionResult <> ''").Length > 0
            blnPackagingMeasurement = blnPackagingMeasurement AndAlso dtItemHdr.Select("PKG_Me_InspectionResult <> ''").Length > 0
            blnBarcodes = blnBarcodes AndAlso dtItemHdr.Select("Barcode_InspectionResult <> ''").Length > 0
            blnDigital = blnDigital AndAlso dtItemHdr.Select("Digital_Count > 0").Length > 0
            blnOnSiteTest = blnOnSiteTest AndAlso dtItemHdr.Select("OnSiteTest_InspectionResult <> ''").Length > 0
            blnSamplePurpose = blnSamplePurpose AndAlso dtItemHdr.Select("SamplePurpose_Count > 0").Length > 0
            blnItemMeasurement = blnItemMeasurement AndAlso dtItemHdr.Select("ItemMeasurement_InspectionResult <> ''").Length > 0
            If intPOTestReportMode < 5 Then
                intPOTestReportMode = IIf(dtItemHdr.Select("TestReportStatus > 0").Length > 0, intPOTestReportMode, 7)
            End If

            intInspStatusColumn = IIf(blnOverAllInspection, 1, 0) + IIf(blnPackagingAppearance, 1, 0) _
                + IIf(blnPackagingMeasurement, 1, 0) + IIf(blnBarcodes, 1, 0) + IIf(blnDigital, 1, 0) _
                + IIf(intPOTestReportMode < 5, 1, 0) + IIf(blnOnSiteTest, 1, 0) + IIf(blnSamplePurpose, 1, 0) _
                + IIf(blnItemMeasurement, 1, 0) + IIf(intMoreParamFormat > 0, 1, 0)

            intTotalColumn = 11 + IIf(intInspectionMode > 3, 1, 0) + IIf(intInspectionMode <> 1, 1, 0) _
                + IIf(blnWorkmanship, 4 + IIf(intInspectionMode < 4, 1, 0), 0) + intInspStatusColumn

            ' ========= PO Item Details ======================================================================
            Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")

            ' ---- Title --------------------------------------------------
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap align='left' class='BorderLeftSilver BorderTopSilver BorderRightSilver BorderBottomWhite questext2 Bold SmallCaps' colspan='" & (intTotalColumn - 1) & "'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~100") & "&nbsp;</td>") ' PO Details
            Response.Write("</tr>")
            ' -------------------------------------------------------------

            ' ---- Column Heading -----------------------------------------
            ' Row 1
            Response.Write("<tr height='22'>")
            Response.Write("<td nowrap width='1%' rowspan='3' align='center' valign='middle' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall'>&nbsp;</td>")
            Response.Write("<td nowrap colspan='" & IIf(intInspectionMode > 3, 1, 0) + IIf(intInspectionMode = 1, 5, 6) & "' align='center' valign='middle' class='silver BorderRightWhite BorderBottomWhite Bold XXSmall'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~101") & "</td>") 'Purchase Order Details
            Response.Write("<td nowrap colspan='4' align='center' valign='middle' class='silver BorderRightSilver BorderBottomWhite Bold XXSmall'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~102") & "</td>") 'Quantity
            If blnWorkmanship Then Response.Write("<td nowrap colspan='" & IIf(intInspectionMode < 4, 5, 4) & "' align='center' valign='middle' class='silver BorderRightSilver BorderBottomWhite Bold XXSmall'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~103") & "</td>") ' Workmanship

            If intInspStatusColumn > 0 Then
                Response.Write("<td nowrap colspan='" & intInspStatusColumn & "' align='center' valign='middle' class='silver BorderRightSilver BorderBottomWhite Bold XXSmall'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~105") & "</td>") 'More Details
            End If
            Response.Write("</tr>")

            ' Row 2
            Response.Write("<tr height='22'>")
            If intInspectionMode > 3 Then
                Response.Write("<td align='center' valign='middle' nowrap rowspan='2' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~110"), " ", "<br/>") & "</td>") 'Material
            End If
            If intInspectionMode < 1 Then
                Response.Write("<td align='center' valign='middle' nowrap rowspan='2' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~525"), " ", "<br/>") & "</td>") 'PO No.
            End If
            Response.Write("<td align='center' valign='middle' nowrap rowspan='2' colspan='3' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~51"), " ", "<br/>") & "</td>") 'Item Reference

            If intInspectionMode > 1 Then
                Response.Write("<td align='center' valign='middle' nowrap rowspan='2' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~525"), " ", "<br/>") & "</td>") 'PO No.
            End If
            Response.Write("<td align='center' valign='middle' nowrap rowspan='2' class='silver BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~112"), " ", "<br/>") & "</td>") 'Latest Delivery Date
            Response.Write("<td align='center' valign='middle' nowrap rowspan='2' class='silver BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~113"), " ", "<br/>") & "</td>") 'Ship via

            Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightSilver Bold XXSmall'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~" & IIf(intInspectionMode < 4, "120", "121")) & "</td>") ' Order (51~120) Required (51~121)
            Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~122"), " ", "<br/>") & "</td>") 'Available
            Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~123"), " ", "<br/>") & "</td>") 'Accepted
            Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~124"), " ", "<br/>") & "</td>") 'Short
            
            If blnWorkmanship Then
                If intInspectionMode < 4 Then
                    Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~131"), " ", "<br/>") & "</td>") 'Inspected
                End If

                Response.Write("<td nowrap colspan='3' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~132") & "</td>") 'Defects
                Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightSilver Bold XXSmall'>&nbsp;" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~136"), " ", "<br/>") & "&nbsp;</td>") 'Result
            End If

            If intInspStatusColumn > 0 Then
                If blnPackagingAppearance Then Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~150"), " ", "<br/>") & "</td>") 'Packaging-Appearance And Labeling
                If blnPackagingMeasurement Then Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~151"), " ", "<br/>") & "</td>") 'Packaging-Measurement, Weight and Quantity
                If blnBarcodes Then Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~152"), " ", "<br/>") & "</td>") 'Barcode
                If blnDigital Then Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~153"), " ", "<br/>") & "</td>") 'Digitals Uploaded

                If intPOTestReportMode < 5 Then Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~154"), " ", "<br/>") & "</td>") 'Test Reports
                If blnOnSiteTest Then Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~155"), " ", "<br/>") & "</td>") 'On-Site Tests
                If blnSamplePurpose Then Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~156"), " ", "<br/>") & "</td>") 'Sample Purpose

                If blnItemMeasurement Then Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~157"), " ", "<br/>") & "</td>") 'Measurements
                If intMoreParamFormat > 0 Then Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~158"), " ", "<br/>") & "</td>") 'More Parameter
                If blnOverAllInspection Then Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightSilver Bold XXSmall'>" & Replace(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~159"), " ", "<br/>") & "</td>") 'Overall Inspection Result
            End If
            Response.Write("</tr>")

            ' Row 3
            Response.Write("<tr height='22'>")
            If blnWorkmanship Then
                ' Critical Defects
                Response.Write("<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~133") & "<br />") 'Critical
                If intAQLFormula < 1 Then Response.Write(dtHdr.Rows(0).Item("CritialDefectsAllowed"))
                Response.Write("</td>")

                ' Major Defects
                Response.Write("<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~134") & "<br />") 'Major
                If intAQLFormula < 1 Then Response.Write(dtHdr.Rows(0).Item("MajorDefectsAllowed"))
                Response.Write("</td>")

                ' Minor Defects
                Response.Write("<td nowrap align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~135") & "<br />") 'Minor
                If intAQLFormula < 1 Then Response.Write(dtHdr.Rows(0).Item("MinorDefectsAllowed"))
                Response.Write("</td>")
            End If

            Response.Write("</tr>")
            ' -------------------------------------------------------------

            ' ==== Details Band =================================================================================
            Dim blnSizeBreakUP, blnShipToBreakUP, blnShowCommercialInfo As Boolean
            Dim strQRPOItemHdrID, strPODtlRowID, strPONo, strLastPONo, strItemRef, strItem, strLastItem, strItemDs, strLastItemDs, strColor, strLastColor, strBaseMatID, strLastBaseMatID, _
                    strValue, strValue2, strCaptionConfigPrefix, strUserSelectionAnchor, sPOStatus, sItemStatus, strToolTip, strItemBody As String
            Dim intLoop0, intLoop1, intTargetFail, intVal1, intVal2 As Integer
            Dim dblVal As Double

            strPONo = "" : strLastPONo = "" : strItemRef = "" : strValue = "" : sPOStatus = "" : sItemStatus = "" : strToolTip = "" : strUserSelectionAnchor = ""

            intTargetFail = 0 : intLoop = 0 : intLoop0 = 0 : intLoop1 = 0
            While intLoop < dtItemHdr.Rows.Count
                strQRPOItemHdrID = Trim(dtItemHdr.Rows(intLoop).Item("QRPOItemHdrID"))
                intLoop1 = 0
                strItem = "" : strLastItem = "" : strItemDs = "" : strLastItemDs = "" : strColor = "" : strLastColor = "" : strBaseMatID = "" : strLastBaseMatID = ""

                Do While intLoop < dtItemHdr.Rows.Count AndAlso Trim(dtItemHdr.Rows(intLoop).Item("QRPOItemHdrID")) = Trim(strQRPOItemHdrID)

                    strPODtlRowID = Trim(dtItemHdr.Rows(intLoop).Item("PODtlRowID"))
                    strUserSelectionAnchor = "javascript:OpenQRItemDtlViaHTML(" & intLoop & ", " & Chr(34) & "####" & Chr(34) & ", " & Chr(34) & "@@@@" & Chr(34) & ")"

                    ' -- Compute Size Break-up string -----------
                    blnSizeBreakUP = blnShowSizeQty AndAlso Val(dtItemHdr.Rows(intLoop).Item("IsSize")) > 0 AndAlso Trim(dtItemHdr.Rows(intLoop).Item("ItemSizeGroupID")) <> ""
                    blnShipToBreakUP = blnShowShipToQty AndAlso dtItemHdr.Rows(intLoop).Item("ShipToCount") > 0
                    strCaptionConfigPrefix = "76~" & IIf(Val(dtItemHdr.Rows(intLoop).Item("POType")) < 50, "21", "31") & "~"
                    blnShowCommercialInfo = CommonFxn.GetOption(IIf(Val(dtItemHdr.Rows(intLoop).Item("POType")) > 50, "302015", "301015") & "011") _
                        Or Not CommonFxn.GetOption(IIf(Val(dtItemHdr.Rows(intLoop).Item("POType")) > 50, "302015", "301015") & "044")
                    ' -------------------------------------------
                    ' PO No.
                    sPOStatus = FrontObject.PurchaseOrderStatus(Val(dtItemHdr.Rows(intLoop).Item("POStatus")), BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled, DictionaryCaption.LanguageType.BaseAndSecondLanguage)
                    sItemStatus = FrontObject.PurchaseOrderStatus(Val(dtItemHdr.Rows(intLoop).Item("ItemStatus")), BuyerEaseBH.FrontCommon.StatusType.Caption, False, DictionaryCaption.LanguageType.BaseAndSecondLanguage)

                    If Trim(dtItemHdr.Rows(intLoop).Item("PONO")) = "" Then
                        strPONo = Trim(dtItemHdr.Rows(intLoop).Item("IIPONo"))
                    Else
                        strPONo = Mid(Trim(dtItemHdr.Rows(intLoop).Item("PONO")), 1, 30)
                        If Len(Trim(dtItemHdr.Rows(intLoop).Item("PONO"))) > 30 Then strPONo &= "..."
                    End If

                    strItemRef = IIf(Val(dtItemHdr.Rows(intLoop).Item("POType")) > 50, Trim(dtItemHdr.Rows(intLoop).Item("VendorItemRef")), Trim(dtItemHdr.Rows(intLoop).Item("CustomerItemRef")))
                    If Trim(strItemRef) = "" Then
                        If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                            strItemRef = Trim(dtItemHdr.Rows(intLoop).Item("ItemNo"))
                        Else
                            strItemRef = FrontObject.removeZeros(Trim(dtItemHdr.Rows(intLoop).Item("ItemNo")), 2)
                        End If
                    End If

                    strItem = strItemRef
                    If Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl")) <> "" Then strItemRef &= " - " & Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl"))

                    ' ------ Build Tooltip Text --------------------------------------------------
                    strItemBody = ""
                    If Trim(dtItemHdr.Rows(intLoop).Item("PONO")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " No.:</b> " & Replace(Trim(dtItemHdr.Rows(intLoop).Item("PONO")), "'", "&#039;") & "<br />"
                    strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(dtItemHdr.Rows(intLoop).Item("POType")) > 50, "72~31~31", "72~21~21"))) & ":</b> " & Trim(dtItemHdr.Rows(intLoop).Item("IIPONO")) & "<br />"
                    strItemBody &= "<b>PO ID:</b> " & FrontObject.removeZeros(Trim(dtItemHdr.Rows(intLoop).Item("POID")), 3) & "<br />"
                    If Val(dtItemHdr.Rows(intLoop).Item("POType")) < 50 And Trim(dtItemHdr.Rows(intLoop).Item("CustomerItemRef")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "32")) & ":</b> " & Replace(Trim(dtItemHdr.Rows(intLoop).Item("CustomerItemRef")), "'", "&#039;") & "<br />"
                    If Trim(dtItemHdr.Rows(intLoop).Item("ProductSize")) <> "" Then strItemBody &= "<b>Product Size:</b> " & Replace(Trim(dtItemHdr.Rows(intLoop).Item("ProductSize")), "'", "&#039;") & "<br />"
                    If (Val(dtItemHdr.Rows(intLoop).Item("POType")) < 20 Or Val(dtItemHdr.Rows(intLoop).Item("POType")) > 30) And Trim(dtItemHdr.Rows(intLoop).Item("VendorItemRef")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "33")) & ":</b> " & Replace(Trim(dtItemHdr.Rows(intLoop).Item("VendorItemRef")), "'", "&#039;") & "<br />"
                    If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                        strItemBody &= "<b>Item No:</b> " & Replace(Trim(dtItemHdr.Rows(intLoop).Item("ItemNo")), "'", "&#039;")
                    Else
                        strItemBody &= "<b>Item No:</b> " & Replace(Trim(FrontObject.removeZeros(Trim(dtItemHdr.Rows(intLoop).Item("ItemNo")), 2)), "'", "&#039;")
                    End If
                    If Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl")) <> "" Then strItemBody &= " (" & Replace(Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl")), "'", "&#039;") & ")"
                    strItemBody &= "<br /><br />"

                    If dtItemHdr.Rows(intLoop).Item("OrderType") > 0 Then strItemBody &= "<b>Type:</b> " & IIf(dtItemHdr.Rows(intLoop).Item("OrderType") = 2, "Promotional", "Repeat") & "<br />"
                    If Trim(dtItemHdr.Rows(intLoop).Item("ProjectNameDescr")) <> "" Then strItemBody &= "<b>Project:</b> " & Replace(Trim(dtItemHdr.Rows(intLoop).Item("ProjectNameDescr")), "'", "&#039;") & "<br />"
                    If Trim(dtItemHdr.Rows(intLoop).Item("POLevelDescr")) <> "" Then strItemBody &= "<b>Level:</b> " & Replace(Trim(dtItemHdr.Rows(intLoop).Item("POLevelDescr")), "'", "&#039;") & "<br />"
                    If Trim(dtItemHdr.Rows(intLoop).Item("POCategoryDescr")) <> "" Then strItemBody &= "<b>Category:</b> " & Replace(Trim(dtItemHdr.Rows(intLoop).Item("POCategoryDescr")), "'", "&#039;") & "<br />"
                    If dtItemHdr.Rows(intLoop).Item("POStatus") > 0 Then
                        strItemBody &= "<span class=ErrorMessage>" _
                        & "<b>PO is " & IIf(dtItemHdr.Rows(intLoop).Item("POStatus") = "65", "Closed", IIf(dtItemHdr.Rows(intLoop).Item("POStatus") = "50", "Cancelled", IIf(dtItemHdr.Rows(intLoop).Item("POStatus") = "70", "Approved", IIf(dtItemHdr.Rows(intLoop).Item("POStatus") = "20", "On Hold", IIf(IsPOApprovalEnabled, "Pending", "In-progress"))))) & "</b></span><br />"
                    End If
                    If dtItemHdr.Rows(intLoop).Item("ItemStatus") > 0 Then
                        strItemBody &= "<span class=ErrorMessage>" _
                        & "<b>Item is " & IIf(dtItemHdr.Rows(intLoop).Item("ItemStatus") = "65", "Closed", IIf(dtItemHdr.Rows(intLoop).Item("ItemStatus") = "50", "Cancelled", IIf(dtItemHdr.Rows(intLoop).Item("ItemStatus") = "20", "On Hold", "In-progress"))) & "</b></span><br />"
                    End If
                    strItemBody &= "<br />"

                    If Not IsDBNull(dtItemHdr.Rows(intLoop).Item("EndDt")) Then strItemBody &= "<b>TnA End Date:</b> " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("EndDt"), intDtFormat, True, False) & "<br />"
                    If Not IsDBNull(dtItemHdr.Rows(intLoop).Item("ExtendedDt")) Then
                        strItemBody &= "<span class=ErrorMessage>" _
                            & "<b>" & FrontObject.ConvertInt2String(dtItemHdr.Rows(intLoop).Item("NoOfExtension")) & " Extention:</b> " _
                            & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("ExtendedDt"), intDtFormat, True, False) _
                            & "</span><br />"
                    End If
                    If Not IsDBNull(dtItemHdr.Rows(intLoop).Item("ETD")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("ETD"), intDtFormat, True, False) & "<br />"
                    If Not IsDBNull(dtItemHdr.Rows(intLoop).Item("ShipTargetDt")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("ShipTargetDt"), intDtFormat, True, False) & "<br />"
                    If blnShowCommercialInfo And Not IsDBNull(dtItemHdr.Rows(intLoop).Item("ConfirmDelDt")) Then
                        strItemBody &= "<span " & IIf(IsDBNull(dtItemHdr.Rows(intLoop).Item("ExtendedDt")), "class=ErrorMessage", "") & "><b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("ConfirmDelDt"), intDtFormat, True, False) & "</span><br />"
                    End If
                    If Not IsDBNull(dtItemHdr.Rows(intLoop).Item("ExFactory")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("ExFactory"), intDtFormat, True, False) & "<br />"

                    strToolTip = ""
                    If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                        strToolTip = "title='header=[" & Replace(strPONo, "'", "&#039;") & "&nbsp;-&nbsp;" & Replace(Trim(strItemRef), "'", "&#039;") & "&nbsp;" & "] " _
                            & "body=[<span>" & strItemBody & "</span>]'"
                    End If
                    ' ----------------------------------------------------------------------------
                    Response.Write("<tr>")
                    Response.Write("<td " & strToolTip & " width='1%' align='right' valign='middle' class='BorderLeftSilver BorderRight BorderTop yellow' >" & (intLoop + 1) & ".")
                    Response.Write("<input type='hidden' name='hdQRPOItemHdrID_" & intLoop & "' id='hdQRPOItemHdrID_" & intLoop & "' value='" & strQRPOItemHdrID & "' />")
                    Response.Write("<input type='hidden' name='hdItemPONo_" & intLoop & "' id='hdItemPONo_" & intLoop & "' value='" & strPONo & "' />")
                    Response.Write("<input type='hidden' name='hdItemRefNo_" & intLoop & "' id='hdItemRefNo_" & intLoop & "' value='" & strItemRef & "' />")
                    Response.Write("</td>")

                    strColor = Trim(dtItemHdr.Rows(intLoop).Item("ColorID"))
                    If intInspectionMode > 3 Then
                        strValue = ""
                        strBaseMatID = Trim(dtItemHdr.Rows(intLoop).Item("QRItemBaseMaterialID"))
                        If strLastBaseMatID <> strBaseMatID Then
                            strValue = Trim(dtItemHdr.Rows(intLoop).Item("QRItemBaseMaterialDs"))
                            If Trim(dtItemHdr.Rows(intLoop).Item("QRItemBaseMaterial_AddOnInfo")) <> "" Then strValue &= IIf(Trim(strValue) <> "", " - ", "") & Trim(dtItemHdr.Rows(intLoop).Item("QRItemBaseMaterial_AddOnInfo"))
                            If Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl")) <> "" Then strValue &= IIf(Trim(strValue) <> "", " - ", "") & Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl"))
                        ElseIf intInspectionMode = 5 AndAlso strLastColor <> strColor AndAlso Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl")) <> "" Then
                            If Trim(dtItemHdr.Rows(intLoop).Item("QRItemBaseMaterial_AddOnInfo")) <> "" AndAlso Trim(strLastItem) <> Trim(strItem) Then strValue = Trim(dtItemHdr.Rows(intLoop).Item("QRItemBaseMaterial_AddOnInfo"))
                            strValue &= IIf(Trim(strValue) <> "", " - ", "") & Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl"))
                        ElseIf Trim(dtItemHdr.Rows(intLoop).Item("QRItemBaseMaterial_AddOnInfo")) <> "" AndAlso Trim(strLastItem) <> Trim(strItem) Then
                            strValue = Trim(dtItemHdr.Rows(intLoop).Item("QRItemBaseMaterial_AddOnInfo"))
                        End If
                        Response.Write("<td " & strToolTip & " width='1%' align='left' valign='middle' class='BorderRight " & IIf(strLastBaseMatID <> strBaseMatID, "BorderTop", "") & " yellow questext2'>")
                        If Trim(strValue) <> "" Then
                            Response.Write(Trim(strValue))
                        Else : Response.Write("&nbsp;")
                        End If
                        Response.Write("</td>")
                    End If

                    If intInspectionMode < 1 Then
                        Response.Write("<td " & strToolTip & " align='left' valign='middle' class='BorderRight " & IIf(strLastPONo <> strPONo, "BorderTop", "") & " yellow' >")
                        If strLastPONo <> strPONo Then
                            Response.Write(strPONo)
                        Else : Response.Write("&nbsp;")
                        End If
                        Response.Write("</td>")
                    End If

                    ' Item Reference
                    strValue = ""
                    If strLastItem <> strItem Then
                        strValue = IIf(Val(dtItemHdr.Rows(intLoop).Item("POType")) > 50, Trim(dtItemHdr.Rows(intLoop).Item("VendorItemRef")), Trim(dtItemHdr.Rows(intLoop).Item("CustomerItemRef")))
                        If Trim(strValue) = "" Then
                            If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                                strValue = Trim(dtItemHdr.Rows(intLoop).Item("ItemNo"))
                            Else
                                strValue = FrontObject.removeZeros(Trim(dtItemHdr.Rows(intLoop).Item("ItemNo")), 2)
                            End If
                        End If


                        'If intInspectionMode < 4 AndAlso Trim(dtItemHdr.Rows(intLoop).Item("BaseMatDescr")) <> "" Then strValue &= " - " & Trim(dtItemHdr.Rows(intLoop).Item("BaseMatDescr"))
                        If Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl")) <> "" Then strValue &= " - " & Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl"))
                        'If Trim(dtItemHdr.Rows(intLoop).Item("ItemSizeGroupID")) = "" AndAlso Trim(dtItemHdr.Rows(intLoop).Item("SizeDescr")) <> "" Then
                        '    strValue &= ", " & Trim(dtItemHdr.Rows(intLoop).Item("SizeDescr"))
                        'End If
                    ElseIf intInspectionMode = 3 AndAlso strLastColor <> strColor AndAlso Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl")) <> "" Then
                        strValue = Trim(dtItemHdr.Rows(intLoop).Item("ColorDescrDtl"))
                    End If
                    Response.Write("<td " & strToolTip & " colspan='2' align='left' valign='middle' class='BorderRight  " & IIf(strLastItem <> strItem, "BorderTop", "") & " yellow'>")
                    If Trim(strValue) <> "" Then
                        Response.Write(strValue)
                    Else : Response.Write("&nbsp;")
                    End If
                    Response.Write("</td>")

                    ' Item Description
                    strItemDs = Trim(dtItemHdr.Rows(intLoop).Item("CustomerItemDescr"))
                    If Trim(strItemDs) = "" Then strItemDs = Trim(dtItemHdr.Rows(intLoop).Item("ItemDescr"))

                    Response.Write("<td " & strToolTip & " align='left' valign='middle' class='BorderRight " & IIf(strLastItemDs <> strItemDs, "BorderTop", "") & " yellow'>")
                    If strLastItemDs <> strItemDs Then
                        Response.Write("<a href='" & strUserSelectionAnchor & "' class='AncHomePage'>" & strItemDs & "</a>")
                    Else : Response.Write("&nbsp;")
                    End If
                    Response.Write("<input type='hidden' name='hdItemDescr_" & intLoop & "' id='hdItemDescr_" & intLoop & "' value='" & strItemDs & "' />")
                    Response.Write("</td>")

                    If intInspectionMode > 1 Then
                        Response.Write("<td " & strToolTip & " align='left' valign='middle' class='BorderRight " & IIf(intLoop1 < 1 OrElse strLastPONo <> strPONo, "BorderTop", "") & " yellow'>")
                        If intLoop1 < 1 OrElse strLastPONo <> strPONo Then
                            Response.Write(strPONo)
                        Else : Response.Write("&nbsp;")
                        End If
                        Response.Write("</td>")
                    End If

                    ''  Latest Delivery Date
                    Response.Write("<td " & strToolTip & " nowrap align='center' valign='middle' class='BorderRight BorderTop questext2 yellow'>")
                    Response.Write(CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoop).Item("LatestDelDt"), intDtFormat, True, False))
                    Response.Write("</td>")

                    '' Ship via
                    Response.Write("<td " & strToolTip & " nowrap align='center' valign='middle' class='BorderRight BorderTop questext2 yellow'>")
                    Response.Write(Trim(dtItemHdr.Rows(intLoop).Item("ShipVia")))
                    Response.Write("</td>")

                    ' Order Qty
                    Response.Write("<td " & strToolTip & " align='right' valign='middle' class='BorderRight BorderTop yellow'>")
                    Response.Write(Format(dtItemHdr.Rows(intLoop).Item("OrderQty"), "##,##0.####"))
                    Response.Write("</td>")

                    ' Available Qty
                    Response.Write("<td align='right' valign='middle' class='BorderRight BorderTop' id='tdSzHd_" & Trim(strPODtlRowID) & "_" & intLoop & "' " & IIf(blnSizeBreakUP Or blnShipToBreakUP, " onclick='javascript:ShowShipToSizeBreakup(" & Chr(34) & Trim(strPODtlRowID) & Chr(34) & ", " & intLoop & ", -1)' ", "") & ">")
                    Response.Write("<span class='SmallCaps " & IIf(dtItemHdr.Rows(intLoop).Item("AvailableQty") > (dtItemHdr.Rows(intLoop).Item("OrderQty") - dtItemHdr.Rows(intLoop).Item("EarlierInspected")), "red", "") & "'>" & Format(dtItemHdr.Rows(intLoop).Item("AvailableQty"), "0.####") & "</span>")
                    Response.Write("</td>")

                    ' Accepted Qty
                    Response.Write("<td align='right' valign='middle' class='BorderRight BorderTop questext2' " & IIf(blnSizeBreakUP Or blnShipToBreakUP, " onclick='javascript:ShowShipToSizeBreakup(" & Chr(34) & Trim(strPODtlRowID) & Chr(34) & ", " & intLoop & ", -1)' ", "") & " >")
                    Response.Write("<span class='SmallCaps " & IIf(dtItemHdr.Rows(intLoop).Item("AcceptedQty") > (dtItemHdr.Rows(intLoop).Item("AvailableQty")), "red", "") & "'>" & Format(dtItemHdr.Rows(intLoop).Item("AcceptedQty"), "0.####") & "</span>")
                    Response.Write("</td>")

                    ' Short Qty
                    dblVal = dtItemHdr.Rows(intLoop).Item("OrderQty") - dtItemHdr.Rows(intLoop).Item("EarlierInspected") - dtItemHdr.Rows(intLoop).Item("AcceptedQty")
                    Response.Write("<td width='1%' align='right' valign='middle' class='BorderRight BorderTop yellow'>")
                    Response.Write("<span class='SmallCaps " & IIf(dblVal > 0 And dtItemHdr.Rows(intLoop).Item("FurtherInspectionReqd") < 1, "red", "") & "'>" & IIf(dblVal < 0, 0, Format(dblVal, "0.####")) & "</span>")
                    Response.Write("</td>")

                    If blnWorkmanship Then
                        If intInspectionMode < 4 Then
                            ' To Inspect Qty
                            intVal1 = 0 : intVal2 = 0
                            If intLoop1 < 1 Then
                                intVal1 = Val(dtItemHdr.Rows(intLoop).Item("AllowedInspectionQty"))
                                intVal2 = Val(dtItemHdr.Rows(intLoop).Item("InspectedQty"))
                            End If

                            ' Inspected Qty
                            Response.Write("<td align='right' valign='middle' class='BorderRight " & IIf(intLoop1 < 1, "BorderTop", "") & "'> &nbsp; ")
                            If intLoop1 < 1 Then Response.Write("<span class='SmallCaps " & IIf(intVal1 > intVal2, "red", "") & "'>" & Format(intVal2, "0.####") & "</span>")
                            Response.Write("</td>")
                        End If
                        ' -------------------------------------------------------------

                        ' ------------- Defects ---------------------------------------
                        ' Critical Defects
                        Response.Write("<td align='right' valign='middle' class='BorderRight  " & IIf(intLoop1 < 1, "BorderTop", "") & " yellow'>&nbsp;")
                        If intLoop1 < 1 Then
                            intVal1 = Val(dtItemHdr.Rows(intLoop).Item("CriticalDefect"))
                            intVal2 = Val(dtItemHdr.Rows(intLoop).Item("CriticalDefectsAllowed"))
                            Response.Write("<a class='AncHomePage' href='" & strUserSelectionAnchor & "' ><span class= '" & IIf(intAQLFormula > 0 AndAlso intVal1 > intVal2, "red", "") & "'>" & Format(intVal1, "0") & IIf(intAQLFormula > 0, "/" & Format(intVal2, "0"), "") & "</span></a>")
                        End If
                        Response.Write("</td>")

                        ' Major Defects
                        Response.Write("<td align='right' valign='middle' class='BorderRight  " & IIf(intLoop1 < 1, "BorderTop", "") & " yellow' >&nbsp;")
                        If intLoop1 < 1 Then
                            intVal1 = Val(dtItemHdr.Rows(intLoop).Item("MajorDefect"))
                            intVal2 = Val(dtItemHdr.Rows(intLoop).Item("MajorDefectsAllowed"))
                            Response.Write("<a class='AncHomePage' href='" & strUserSelectionAnchor & "' ><span class='SmallCaps " & IIf(intAQLFormula > 0 AndAlso intVal1 > intVal2, "red", "") & "'>" & Format(intVal1, "0") & IIf(intAQLFormula > 0, "/" & Format(intVal2, "0"), "") & "</span></a>")
                        End If
                        Response.Write("</td>")

                        ' Minor Defects
                        Response.Write("<td align='right' valign='middle' class='BorderRight " & IIf(intLoop1 < 1, "BorderTop", "") & " yellow' >")
                        If intLoop1 < 1 Then
                            intVal1 = Val(dtItemHdr.Rows(intLoop).Item("MinorDefect"))
                            intVal2 = Val(dtItemHdr.Rows(intLoop).Item("MinorDefectsAllowed"))
                            Response.Write("<a class='AncHomePage' href='" & strUserSelectionAnchor & "' ><span class='SmallCaps " & IIf(intAQLFormula > 0 AndAlso intVal1 > intVal2, "red", "") & "'>" & Format(intVal1, "0") & IIf(intAQLFormula > 0, "/" & Format(intVal2, "0"), "") & "</span></a>")
                        End If
                        Response.Write("</td>")
                        ' -------------------------------------------------------------

                        ' ------------- Result ----------------------------------------
                        Response.Write("<td align='center' valign='middle' class='BorderRightSilver " & IIf(intLoop1 < 1, "BorderTop", "") & " yellow questext'>")
                        If intLoop1 < 1 Then
                            strValue = Trim(dtItemHdr.Rows(intLoop).Item("WorkmanShip_InspectionResult")) : If Trim(strValue) = "" Then strValue = "-none-"
                            strValue2 = Replace(Replace(strUserSelectionAnchor, "####", "#anctblQRItemDetails_WorkManShip"), "@@@@", "0100")
                            Response.Write("<a href='" & strValue2 & "' class='questions'>" & strValue & "</a>")
                        Else : Response.Write("&nbsp;")
                        End If
                        Response.Write("</td>")
                        ' -------------------------------------------------------------
                    End If

                    ' ---------------Inspection Status ----------------------------
                    If intInspStatusColumn > 0 Then
                        ' PKG Appearance And Labeling
                        If blnPackagingAppearance Then
                            Response.Write("<td align='center' valign='middle' class='BorderRight " & IIf(intLoop1 < 1, "BorderTop", "") & " yellow questext'>")
                            If intLoop1 < 1 Then
                                strValue = Trim(dtItemHdr.Rows(intLoop).Item("PKG_App_InspectionResult")) : If Trim(strValue) = "" Then strValue = "-none-"
                                strValue2 = Replace(Replace(strUserSelectionAnchor, "####", "#anctblQRItemDetails_PackagingAppearanceAndLabeling"), "@@@@", "1000")
                                Response.Write("<a href='" & strValue2 & "' class='questions'>" & strValue & "</a>")
                            Else : Response.Write("&nbsp;")
                            End If
                            Response.Write("</td>")
                        End If

                        ' PKG Measurement
                        If blnPackagingMeasurement Then
                            Response.Write("<td align='center' valign='middle' class='BorderRight " & IIf(intLoop1 < 1, "BorderTop", "") & " yellow questext'>")
                            If intLoop1 < 1 Then
                                strValue = Trim(dtItemHdr.Rows(intLoop).Item("PKG_Me_InspectionResult")) : If Trim(strValue) = "" Then strValue = "-none-"
                                strValue2 = Replace(Replace(strUserSelectionAnchor, "####", "#anctblQRItemDetails_PackagingMeasurementWeightQuantity"), "@@@@", "1000")
                                Response.Write("<a href='" & strValue2 & "' class='questions'>" & strValue & "</a>")
                            Else : Response.Write("&nbsp;")
                            End If
                            Response.Write("</td>")
                        End If

                        ' Barcode
                        If blnBarcodes Then
                            Response.Write("<td align='center' valign='middle' class='BorderRight " & IIf(intLoop1 < 1, "BorderTop", "") & " yellow questext'>")
                            If intLoop1 < 1 Then
                                strValue = Trim(dtItemHdr.Rows(intLoop).Item("Barcode_InspectionResult")) : If Trim(strValue) = "" Then strValue = "-none-"
                                strValue2 = Replace(Replace(strUserSelectionAnchor, "####", "#anctblQRItemDetails_Barcodes"), "@@@@", "1000")
                                Response.Write("<a href='" & strValue2 & "' class='questions'>" & strValue & "</a>")
                            Else : Response.Write("&nbsp;")
                            End If
                            Response.Write("</td>")
                        End If

                        ' Digital
                        If blnDigital Then
                            Response.Write("<td align='center' valign='middle' class='BorderRight " & IIf(intLoop1 < 1, "BorderTop", "") & " yellow questext'>")
                            If intLoop1 < 1 Then
                                intVal1 = Val(dtItemHdr.Rows(intLoop).Item("Digital_Count")) : strValue = IIf(intVal1 > 0, Format(intVal1, "##0"), "-nil-")

                                If intVal1 > 0 Then
                                    strValue2 = "javascript:ShowImages(" & Chr(34) & dtItemHdr.Rows(intLoop).Item("QRPOItemHdrID") & "" & Chr(34) & ")"
                                    strValue = "<a href='" & strValue2 & "' class='questions'>" & strValue & " <img height='16' width='16' src='../sysImages/Digitals.gif'/> </a>"
                                End If

                                Response.Write(strValue)
                            Else : Response.Write("&nbsp;")
                            End If
                            Response.Write("</td>")
                        End If

                        ' POTnA Test Reports
                        If intPOTestReportMode < 5 Then
                            Response.Write("<td nowrap align='center' valign='middle' class='BorderRight " & IIf(intLoop1 < 1, "BorderTop", "") & " yellow questext'>")
                            If intLoop1 < 1 Then
                                If Val(dtItemHdr.Rows(intLoop).Item("TestReportStatus")) = 1 Then
                                    strValue = "Pending" : strValue2 = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.HourglassMinus)
                                ElseIf Val(dtItemHdr.Rows(intLoop).Item("TestReportStatus")) = 2 Then
                                    strValue = "Expired" : strValue2 = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AlertIcon)
                                ElseIf Val(dtItemHdr.Rows(intLoop).Item("TestReportStatus")) = 3 Then
                                    strValue = "Valid" : strValue2 = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptIcon)
                                Else : strValue = "" : strValue2 = ""
                                End If
                                If Trim(strValue) <> "" Then
                                    Response.Write("<img alt='" & Trim(strValue) & "' src='" & Trim(strValue2) & "' />")
                                    strValue2 = Replace(Replace(strUserSelectionAnchor, "####", "#anctblQRItemDetails_TestReport"), "@@@@", "1000")
                                    Response.Write("&nbsp;<a href='" & strValue2 & "' class='questions'>")
                                End If
                                Response.Write("" & strValue & "</a>")
                            Else : Response.Write("&nbsp;")
                            End If
                            Response.Write("</td>")
                        End If

                        ' On-Site Test
                        If blnOnSiteTest Then
                            Response.Write("<td align='center' valign='middle' class='BorderRight " & IIf(intLoop1 < 1, "BorderTop", "") & " yellow questext'>")
                            If intLoop1 < 1 Then
                                strValue = Trim(dtItemHdr.Rows(intLoop).Item("OnSiteTest_InspectionResult")) : If Trim(strValue) = "" Then strValue = "-none-"
                                strValue2 = Replace(Replace(strUserSelectionAnchor, "####", "#anctblQRItemDetails_On_Site"), "@@@@", "1000")
                                Response.Write("<a href='" & strValue2 & "' class='questions'>" & strValue & "</a>")
                            Else : Response.Write("&nbsp;")
                            End If
                            Response.Write("</td>")
                        End If

                        ' Sample Purpose
                        If blnSamplePurpose Then
                            Response.Write("<td align='center' valign='middle' class='BorderRight " & IIf(intLoop1 < 1, "BorderTop", "") & " yellow questext'>")
                            If intLoop1 < 1 Then
                                intVal1 = Val(dtItemHdr.Rows(intLoop).Item("SamplePurpose_Count")) : strValue = IIf(intVal1 > 0, Format(intVal1, "##0"), "-nil-")
                                strValue2 = Replace(Replace(strUserSelectionAnchor, "####", "#anctblQRItemDetails_SamplePurpose"), "@@@@", "1000")
                                Response.Write("<a href='" & strValue2 & "' class='questions'>" & strValue & "</a>")
                            Else : Response.Write("&nbsp;")
                            End If
                            Response.Write("</td>")
                        End If

                        ' Item Measurement
                        If blnItemMeasurement Then
                            Response.Write("<td align='center' valign='middle' class='BorderRight " & IIf(intLoop1 < 1, "BorderTop", "") & " yellow questext'>")
                            If intLoop1 < 1 Then
                                strValue = Trim(dtItemHdr.Rows(intLoop).Item("ItemMeasurement_InspectionResult")) : If Trim(strValue) = "" Then strValue = "-none-"
                                strValue2 = Replace(Replace(strUserSelectionAnchor, "####", "#anctblQRItemDetails_ItemMeasurement"), "@@@@", "1000")
                                Response.Write("<a href='" & strValue2 & "' class='questions'>" & strValue & "</a>")
                            Else : Response.Write("&nbsp;")
                            End If
                            Response.Write("</td>")
                        End If

                        ' More Parameter
                        If intMoreParamFormat > 0 Then
                            Response.Write("<td align='center' valign='middle' class='BorderRight " & IIf(intLoop1 < 1, "BorderTop", "") & " yellow questext'>")
                            If intLoop1 < 1 Then
                                strValue = FrontObject.GetIcon(FrontCommon.IconInfoTypeEnum.EditIcon)
                                strValue2 = Replace(Replace(strUserSelectionAnchor, "####", "#anctblQRItemDetails_MoreParameters"), "@@@@", "0010")
                                Response.Write("<img src='" & strValue & "' title='" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~158") & "' alt='" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~158") & "' " & _
                                   " style='cursor: pointer' onclick='" & strValue2 & "' />")
                            Else : Response.Write("&nbsp;")
                            End If
                            Response.Write("</td>")
                        End If

                        ' Overall
                        If blnOverAllInspection Then
                            Response.Write("<td align='center' valign='middle' class='BorderRightSilver " & IIf(intLoop1 < 1, "BorderTop", "") & " yellow questext'>")
                            If intLoop1 < 1 Then
                                strValue = Trim(dtItemHdr.Rows(intLoop).Item("Overall_InspectionResult")) : If Trim(strValue) = "" Then strValue = "-none-"
                                strValue2 = Replace(strUserSelectionAnchor, "@@@@", "1000")
                                Response.Write("<a href='" & strValue2 & "' class='questions'>" & strValue & "</a>")
                            Else : Response.Write("&nbsp;")
                            End If
                            Response.Write("</td>")
                        End If
                    End If
                    ' -------------------------------------------------------------
                    Response.Write("</tr>")

                    If blnSizeBreakUP OrElse blnShipToBreakUP Then
                        Response.Write("<tr id='trSzRow_" & Trim(strPODtlRowID) & "_" & intLoop & "' style='display:none' >")
                        Response.Write("<td width='1%' align='left' valign='top' class='BorderLeftSilver BorderRight lightsilver'>&nbsp;</td>")
                        Response.Write("<td colspan='" & (5 + IIf(intInspectionMode > 3, 1, 0) + IIf(intInspectionMode = 1, 0, 1)) & "' align='left' valign='top' class='BorderTop BorderRight lightsilver'>&nbsp;</td>")

                        Response.Write("<td nowrap colspan='" & (5 + IIf(blnWorkmanship, 4 + IIf(intInspectionMode < 4, 1, 0), 0)) & "' align='right' valign='top' class='BorderTop'>")
                        If blnSizeBreakUP AndAlso blnShipToBreakUP Then
                            DisplayPOItemShipToSizeDetails(Trim(dtHdr.Rows(0).Item("ActivityID")), Trim(dtItemHdr.Rows(intLoop).Item("POHdrRowID")), Trim(strPODtlRowID), Trim(dtItemHdr.Rows(intLoop).Item("pRowID")), Trim(dtItemHdr.Rows(intLoop).Item("ItemSizeGroupID")), dtHdr.Rows(0).Item("AutoFillAcceptedQty"), intLoop)
                        ElseIf blnSizeBreakUP AndAlso Not blnShipToBreakUP Then
                            DisplayPOItemSizeDetails(Trim(dtHdr.Rows(0).Item("ActivityID")), Trim(dtItemHdr.Rows(intLoop).Item("POHdrRowID")), Trim(strPODtlRowID), Trim(dtItemHdr.Rows(intLoop).Item("pRowID")), dtHdr.Rows(0).Item("AutoFillAcceptedQty"), intLoop)
                        ElseIf Not blnSizeBreakUP AndAlso blnShipToBreakUP Then
                            DisplayPOItemShipToDetails(Trim(dtHdr.Rows(0).Item("ActivityID")), Trim(dtItemHdr.Rows(intLoop).Item("POHdrRowID")), Trim(strPODtlRowID), Trim(dtItemHdr.Rows(intLoop).Item("pRowID")), dtHdr.Rows(0).Item("AutoFillAcceptedQty"), intLoop)
                        End If
                        Response.Write("</td>")
                        If intInspStatusColumn > 0 Then
                            Response.Write("<td colspan='" & intInspStatusColumn & "' align='left' valign='top' class='BorderTop BorderRightSilver lightsilver'>&nbsp;</td>")
                        End If
                        Response.Write("</tr>")
                    End If
                    strLastPONo = strPONo : strLastItem = strItem : strLastItemDs = strItemDs : strLastColor = strColor : strLastBaseMatID = strBaseMatID
                    intLoop += 1 : intLoop1 += 1
                Loop
                intLoop0 += 1
            End While
            ' ===================================================================================================

            Response.Write(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            Response.Write(" var iQRItemDtlCount = " & intLoop & ", iQRItemHdrCount = " & intLoop0 & "; " & vbNewLine)
            Response.Write(" </script>" & vbNewLine)

            ' ---- Footer -------------------------------------------------
            If dtItemHdr.Rows.Count > 0 Then
                Response.Write("<tr>")
                Response.Write("<td colspan='" & (7 + IIf(intInspectionMode > 3, 1, 0) + IIf(intInspectionMode = 1, 0, 1)) & "' align='center' valign='middle' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~106") & ":&nbsp;&nbsp;&nbsp;</td>") 'Summary
                Response.Write("<td nowrap class='silver BorderRightWhite Bold XXSmall' align='right' valign='middle' >")
                Response.Write(Format(dtHdr.Rows(0).Item("AvailableQty"), "0.####"))
                Response.Write("</td>")

                Response.Write("<td nowrap class='silver BorderRightWhite Bold XXSmall' align='right' valign='middle' >")
                Response.Write(Format(dtHdr.Rows(0).Item("AcceptedQty"), "0.####"))
                Response.Write("</td>")
                Response.Write("<td class='silver BorderRightSilver Bold XXSmall' align='center' valign='middle' >&nbsp;</td>")
                If blnWorkmanship Then
                    If intInspectionMode < 4 Then
                        Response.Write("<td nowrap class='silver BorderRightWhite Bold XXSmall' align='right' valign='middle' >")
                        Response.Write(Format(dtHdr.Rows(0).Item("InspectedQty"), "0.####"))
                        Response.Write("</td>")
                    End If
                    ' -------------------------------------------------------------

                    ' ------------- Defects ---------------------------------------
                    Response.Write("<td class='silver BorderRightWhite Bold XXSmall' align='right' valign='middle' >")
                    Response.Write("<span class='SmallCaps " & IIf(dtHdr.Rows(0).Item("CriticalDefect") > dtHdr.Rows(0).Item("CritialDefectsAllowed"), "red", "") & "'>" & Format(dtHdr.Rows(0).Item("CriticalDefect"), "0") & "</span>")
                    Response.Write("</td>")

                    Response.Write("<td class='silver BorderRightWhite Bold XXSmall' align='right' valign='middle' >")
                    Response.Write("<span class='SmallCaps " & IIf(dtHdr.Rows(0).Item("MajorDefect") > dtHdr.Rows(0).Item("MajorDefectsAllowed"), "red", "") & "'>" & Format(dtHdr.Rows(0).Item("MajorDefect"), "0") & "</span>")
                    Response.Write("</td>")

                    Response.Write("<td class='silver BorderRightWhite Bold XXSmall' align='right' valign='middle' >")
                    Response.Write("<span class='SmallCaps " & IIf(dtHdr.Rows(0).Item("MinorDefect") > dtHdr.Rows(0).Item("MinorDefectsAllowed"), "red", "") & "'>" & Format(dtHdr.Rows(0).Item("MinorDefect"), "0") & "</span>")
                    Response.Write("</td>")
                    ' -------------------------------------------------------------

                    ' --------------- Result --------------------------------------
                    Response.Write("<td class='silver BorderRightSilver Bold XXSmall' align='center' valign='middle' >&nbsp;</td>")
                    ' -------------------------------------------------------------
                End If
                'If intInspStatusColumn > 0 Then
                '    Response.Write("<td colspan = '" & intInspStatusColumn & "' class='silver BorderRightSilver Bold XXSmall' align='center' valign='middle' >&nbsp;</td>")
              'End If

                If blnPackagingAppearance OrElse blnBarcodes OrElse blnPackagingMeasurement Then
                    Response.Write("<td colspan = '" & IIf(blnPackagingAppearance, 1, 0) _
                 + IIf(blnBarcodes, 1, 0) + IIf(blnPackagingMeasurement, 1, 0) & "' class='silver BorderRightSilver Bold XXSmall' align='center' valign='middle' >&nbsp;</td>")
                End If

                If blnDigital Then
                    Response.Write("<td class='silver BorderRightSilver Bold XXSmall' align='center' valign='middle' >&nbsp;<a title='Show Images' class='AncHomePage' href='javascript:ShowImages()'>" & dtDigitals.Rows.Count & " <img height='16' width='16' src='../sysImages/Digitals.gif' /> " & "</a></td>")
                End If

                If intInspStatusColumn > 0 Then
                    Response.Write("<td colspan = '" & IIf(intPOTestReportMode < 5, 1, 0) + IIf(blnOnSiteTest, 1, 0) + IIf(blnSamplePurpose, 1, 0) _
                + IIf(blnItemMeasurement, 1, 0) + IIf(intMoreParamFormat > 0, 1, 0) + IIf(blnOverAllInspection, 1, 0) & "' class='silver BorderRightSilver Bold XXSmall' align='center' valign='middle' >&nbsp;</td>")
                End If
                Response.Write("</tr>")
            End If
            ' -------------------------------------------------------------

            Response.Write("<tr><td colspan='" & intTotalColumn & "' nowrap align='left' class='BorderTopSilver questext2'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub

        Private Sub DisplayPOItemSizeDetails(ByVal strActID As String, ByVal strPOItemHdrRowID As String, ByVal strPOItemDtlRowID As String, ByVal strQRPODtlRowID As String, ByVal intAutoFillAcceptedQty As Integer, ByVal intRow As Integer)
            Dim intSzLoop As Integer
            Dim strSql, strPODtlRowID As String
            Dim dtPOSzDtl As DataTable
            Dim dblAvailQty, dblAcceptQty, dblShortStockQty As Double
            strPODtlRowID = Trim(dtItemHdr.Rows(intRow).Item("PODtlRowID"))
            ' -- Load Data -----------------------------------------------------
            strSql = " Select POSz.ItemSizeID as SizeID, gdSz.SizeGroupDescr, " & _
                " Sum(gdHdrSz.OrderQty * POItemDtl.QtySet) As OrderQty, " & _
                " ISNULL((Select SUM(Case " & _
                " 			When QRHdr.Status in ('00','10') Then POHSz.OrderQty " & _
                " 			When QRHdr.Status in ('40','45','50') Then QRSz.AcceptedQty " & _
                " 		Else QRSz.AvailableQty End) As EarlierInspected " & _
                " 	From QRPOItemSizeDtl QRSz " & _
                " 	INNER JOIN QRPOItemDtl QRDtl on QRDtl.pRowID = QRSz.QRPOItemDtlID " & _
                " 	INNER JOIN QRFeedbackHdr QRHdr on QRHdr.pRowID = QRDtl.QRHdrID " & _
                " 	        And QRHdr.ActivityID = '" & strActID & "' " & _
                "           And QRHdr.Status in ('00','10','30','40','45','50') " & _
                " 	INNER JOIN POItemDtl PODtl on PODtl.pRowID = QRDtl.POItemDtlRowID " & _
                " 	INNER JOIN POItemHdrSizeDtl POHSz on POHSz.POItemHdrID = PODtl.POItemHdrID And POHSz.SizeID = QRSz.SizeID " & _
                " 	Where QRDtl.POItemDtlRowID = '" & strPOItemDtlRowID & "' " & _
                " 	        And QRDtl.pRowID <> '" & strQRPODtlRowID & "' " & _
                " 	        And QRSz.SizeID = POSz.ItemSizeID),0) As EarlierInspected, " & _
                " 0 As AvailableQty, 0 as AcceptedQty, 0 as ShortStockQty " & _
                " From POItemDtlSizeDtl POSz " & _
                " INNER JOIN POItemDtl POItemDtl On POItemDtl.pRowID = POSz.POItemDtlID " & _
                " INNER JOIN GenSizeGroupMst gdSz On gdSz.pRowID = POSz.ItemSizeID " & _
                " INNER JOIN POItemHdrSizeDtl gdHdrSz On gdHdrSz.POItemHdrID = POSz.POItemHdrID " & _
                " 		And gdHdrSz.SizeID = POSz.SetSizeID " & _
                " Where POSz.POItemHdrID = '" & strPOItemHdrRowID & "' " & _
                "           And POSz.POItemDtlID = '" & strPOItemDtlRowID & "' " & _
                " Group by POSz.ItemSizeID, gdSz.SizeGroupDescr "
            DataSet = CommonFxn.GetData(strSql)
            dtPOSzDtl = DataSet.Tables(0)
            ' ------------------------------------------------------------------

            ' -- Putting Heading -----------------------------------------------
            dblAvailQty = FrontObject.ComputeDataTable(dtSize, "Sum(AvailableQty)", "QRPOItemDtlID = '" & Trim(strQRPODtlRowID) & "' ")
            dblAcceptQty = FrontObject.ComputeDataTable(dtSize, "Sum(AcceptedQty)", "QRPOItemDtlID = '" & Trim(strQRPODtlRowID) & "' ")

            Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")
            Response.Write("<tr>")
            Response.Write("<td width='1%'nowrap valign='middle' align='center' class='silver bold BorderLeftSilver BorderTopSilver BorderRightWhite'>")
            Response.Write("<a class='questions' href='javascript:ShowShipToSizeBreakup(" & Chr(34) & Trim(strPODtlRowID) & Chr(34) & ", " & intRow & ", 0)'>x</a>")
            Response.Write("</td>")
            Response.Write("<td width='1%' nowrap valign='middle' align='center' class='silver XXSmall Bold BorderTopSilver BorderRightWhite'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~127") & "&nbsp;</td>") 'Size
            Response.Write("<td width='1%' nowrap valign='middle' align='center' class='silver XXSmall Bold BorderTopSilver BorderRightWhite'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~120") & "&nbsp;</td>") 'Order
            Response.Write("<td width='1%' nowrap valign='middle' align='center' class='silver XXSmall Bold BorderTopSilver BorderRightWhite'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~528") & "&nbsp;</td>") 'Inspected-TD
            Response.Write("<td width='1%' nowrap valign='middle' align='center' class='silver XXSmall Bold BorderTopSilver BorderRightWhite'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~122") & "&nbsp;") 'Available
            Response.Write("</td>")
            Response.Write("<td width='1%' nowrap valign='middle' align='center' class='silver XXSmall Bold BorderTopSilver BorderRightWhite'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~123") & "&nbsp;") 'Accepted
            Response.Write("</td>")
            Response.Write("<td width='1%' nowrap valign='middle' align='center' class='silver XXSmall Bold BorderTopSilver BorderRightSilver'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~125") & "&nbsp;</td>") 'Short Stock Qty
            Response.Write("<td width='93%' valign='middle' align='left' class='lightsilver XXSmall Bold'>&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------

            ' -- Putting Data --------------------------------------------------
            For intSzLoop = 0 To dtPOSzDtl.Rows.Count - 1

                dblAvailQty = FrontObject.ComputeDataTable(dtSize, "Sum(AvailableQty)", "QRPOItemDtlID = '" & Trim(strQRPODtlRowID) & "' " & _
                    " And SizeID = '" & Trim(dtPOSzDtl.Rows(intSzLoop).Item("SizeID")) & "' ")
                dblAcceptQty = FrontObject.ComputeDataTable(dtSize, "Sum(AcceptedQty)", "QRPOItemDtlID = '" & Trim(strQRPODtlRowID) & "' " & _
                    " And SizeID = '" & Trim(dtPOSzDtl.Rows(intSzLoop).Item("SizeID")) & "' ")
                dblShortStockQty = FrontObject.ComputeDataTable(dtSize, "Sum(ShortStockQty)", "QRPOItemDtlID = '" & Trim(strQRPODtlRowID) & "' " & _
                                    " And SizeID = '" & Trim(dtPOSzDtl.Rows(intSzLoop).Item("SizeID")) & "' ")

                Response.Write("<tr>")
                ' Sr. No.
                Response.Write("<td width='1%' align='right' valign='top' nowrap class='BorderLeftSilver BorderRight BorderBottom questext2 XXSmall yellow'>")
                Response.Write("&nbsp;" & (intSzLoop + 1) & ".&nbsp;")
                Response.Write("&nbsp;</td>")

                ' Size Descr
                Response.Write("<td width='1%' align='left' valign='top' nowrap class='BorderRight BorderBottom questext2 XXSmall yellow'>" & Trim(dtPOSzDtl.Rows(intSzLoop).Item("SizeGroupDescr")) & "</td>")

                ' Order Qty
                Response.Write("<td width='1%' align='right' valign='top' nowrap class='BorderRight BorderBottom questext2 XXSmall yellow'>")
                Response.Write(Format(dtPOSzDtl.Rows(intSzLoop).Item("OrderQty"), "##0"))
                Response.Write("</td>")

                ' Inspected Earlier
                Response.Write("<td width='1%' align='right' valign='top' nowrap class='BorderRight BorderBottom questext2 XXSmall yellow'>")
                Response.Write(Format(dtPOSzDtl.Rows(intSzLoop).Item("EarlierInspected"), "##0"))
                Response.Write("</td>")

                ' Available  Qty
                Response.Write("<td width='1%' align='right' valign='top' nowrap class='BorderRight BorderBottom questext2 XXSmall'>")
                Response.Write(Format(dblAvailQty, "##0"))
                Response.Write("</td>")

                ' Accepted  Qty
                Response.Write("<td width='1%' align='right' valign='top' nowrap class='BorderRight BorderBottom questext2 XXSmall'>")
                Response.Write(Format(IIf(intAutoFillAcceptedQty = 0, dblAcceptQty, dblAvailQty), "##0"))
                Response.Write("</td>")

                ' Short Stock Qty
                Response.Write("<td width='1%' align='right' valign='top' nowrap class='BorderRightSilver BorderBottom questext2 XXSmall'>")
                Response.Write(Format(dblShortStockQty, "##0"))
                Response.Write("</td>")
                Response.Write("<td width='93%' valign='top' align='left' class='lightsilver questext2'>&nbsp;</td>")
                Response.Write("</tr>")
            Next
            ' ------------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td width='7%' colspan='7' class='lightsilver BorderTopSilver FourPX'>&nbsp;</td>")
            Response.Write("<td width='93%' colspan='1' class='lightsilver FourPX'>&nbsp;</td>")
            Response.Write("</tr>")
            Response.Write("</table>")
        End Sub

        Private Sub DisplayPOItemShipToDetails(ByVal strActID As String, ByVal strPOItemHdrRowID As String, ByVal strPOItemDtlRowID As String, ByVal strQRPODtlRowID As String, ByVal intAutoFillAcceptedQty As Integer, ByVal intRow As Integer)
            Dim intShpLoop As Integer
            Dim strSql, strPODtlRowID As String
            Dim dtPOSzDtl As DataTable
            Dim dblAvailQty, dblAcceptQty, dblShortStockQty As Double
            strPODtlRowID = Trim(dtItemHdr.Rows(intRow).Item("PODtlRowID"))
            ' -- Load Data -----------------------------------------------------
            strSql = " Select POShp.ShipToID, gdShp.ShipToSeq, ShipToDescr = (Case When gdShp.chrVal1 <> '' Then gdShp.chrVal1 Else gdShp.DisplayName End), " & _
                " (POShp.OrderQty * POItemDtl.QtySet) As OrderQty, " & _
                " ISNULL((Select SUM(Case When QRHdr.Status in ('00', '10') Then POHShp.OrderQty " & _
                " 			When QRHdr.Status in ('40','45','50') Then QRShp.AcceptedQty " & _
                " 			Else QRShp.AvailableQty End) As EarlierInspected " & _
                " 	From QRPOItemShipToDtl QRShp " & _
                " 	INNER JOIN QRPOItemDtl QRDtl on QRDtl.pRowID = QRShp.QRPOItemDtlID " & _
                " 	INNER JOIN QRFeedbackHdr QRHdr on QRHdr.pRowID = QRDtl.QRHdrID And QRHdr.ActivityID = '" & strActID & "' " & _
                "                   And QRHdr.Status in ('00','10','30','40','45','50') " & _
                " 	INNER JOIN POItemDtl PODtl on PODtl.pRowID = QRDtl.POItemDtlRowID " & _
                " 	INNER JOIN POItemHdrShipToDtl POHShp on POHShp.POItemHdrID = PODtl.POItemHdrID And POHShp.ShipToID = QRShp.ShipToID " & _
                " 	Where QRDtl.POItemDtlRowID = POItemDtl.pRowID And QRDtl.pRowID <> '" & strQRPODtlRowID & "' " & _
                " 		And QRShp.ShipToID = POShp.ShipToID),0) As EarlierInspected, " & _
                " 0 As AvailableQty, 0 as AcceptedQty, 0 as ShortStockQty " & _
                " From POItemHdrShipToDtl POShp " & _
                " INNER JOIN POItemDtl POItemDtl On POItemDtl.pRowID = '" & strPOItemDtlRowID & "' And POItemDtl.POItemHdrID = POShp.POItemHdrID " & _
                " INNER JOIN AssoAddress gdShp On gdShp.pRowID = POShp.ShipToID " & _
                " Where POShp.POItemHdrID = '" & strPOItemHdrRowID & "' "
            If Not blnShowAllPorts Then
                strSql = " Select t.ShipToID, t.ShipToSeq, t.ShipToDescr, t.OrderQty, t.EarlierInspected, t.AvailableQty, t.AcceptedQty " & _
                    " From (" & strSql & ") t " & _
                    " Where ((t.EarlierInspected < t.OrderQty) Or (t.AvailableQty+t.AcceptedQty > 0)) "
            End If
            strSql &= " Order by ShipToSeq, ShipToID "
            DataSet = CommonFxn.GetData(strSql)
            dtPOSzDtl = DataSet.Tables(0)
            ' ------------------------------------------------------------------

            ' -- Putting Heading -----------------------------------------------
            Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")
            Response.Write("<tr>")
            Response.Write("<td width='1%' nowrap valign='middle' align='center' class='silver XXSmall Bold XXSmall BorderLeftSilver BorderTopSilver BorderRightWhite'>")
            Response.Write("<a class='questions' href='javascript:ShowShipToSizeBreakup(" & Chr(34) & Trim(strPODtlRowID) & Chr(34) & ", " & intRow & ", 0)'>x</a>")
            Response.Write("</td>")
            Response.Write("<td width='1%' nowrap valign='middle' align='center' class='silver XXSmall Bold BorderTopSilver BorderRightWhite'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~128") & "&nbsp;</td>") 'Ship To
            Response.Write("<td width='1%' nowrap valign='middle' align='center' class='silver XXSmall Bold BorderTopSilver BorderRightWhite'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~120") & "&nbsp;</td>") 'Order
            Response.Write("<td width='1%' nowrap valign='middle' align='center' class='silver XXSmall Bold BorderTopSilver BorderRightWhite'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~528") & "&nbsp;</td>") 'Inspected-TD
            Response.Write("<td width='1%' nowrap valign='middle' align='center' class='silver XXSmall Bold BorderTopSilver BorderRightWhite'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~122") & "&nbsp;</td>") 'Available
            Response.Write("<td width='1%' nowrap valign='middle' align='center' class='silver XXSmall Bold BorderTopSilver BorderRightWhite'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~123") & "&nbsp;</td>") 'Accepted
            Response.Write("<td width='1%' nowrap valign='middle' align='center' class='silver XXSmall Bold BorderTopSilver BorderRightSilver'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~125") & "&nbsp;</td>") 'Short Stock Qty
            Response.Write("<td width='93%' valign='middle' align='left' class='lightsilver XXSmall Bold'>&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------

            ' -- Putting Data --------------------------------------------------
            For intShpLoop = 0 To dtPOSzDtl.Rows.Count - 1

                dblAvailQty = FrontObject.ComputeDataTable(dtShipTo, "Sum(AvailableQty)", "QRPOItemDtlID = '" & Trim(strQRPODtlRowID) & "' " & _
                    " And ShipToID = '" & Trim(dtPOSzDtl.Rows(intShpLoop).Item("ShipToID")) & "' ")
                dblAcceptQty = FrontObject.ComputeDataTable(dtShipTo, "Sum(AcceptedQty)", "QRPOItemDtlID = '" & Trim(strQRPODtlRowID) & "' " & _
                    " And ShipToID = '" & Trim(dtPOSzDtl.Rows(intShpLoop).Item("ShipToID")) & "' ")
                dblShortStockQty = FrontObject.ComputeDataTable(dtShipTo, "Sum(ShortStockQty)", "QRPOItemDtlID = '" & Trim(strQRPODtlRowID) & "' " & _
                    " And ShipToID = '" & Trim(dtPOSzDtl.Rows(intShpLoop).Item("ShipToID")) & "' ")
                Response.Write("<tr>")
                ' Sr. No.
                Response.Write("<td width='1%' align='right' valign='top' nowrap class='BorderLeftSilver BorderRight BorderBottom questext2 XXSmall yellow'>")
                Response.Write("&nbsp;" & (intShpLoop + 1) & ".&nbsp;")
                Response.Write("&nbsp;</td>")

                ' Ship To Descr
                Response.Write("<td width='1%' align='left' valign='top' nowrap class='BorderRight BorderBottom questext2 XXSmall yellow'>" & Trim(dtPOSzDtl.Rows(intShpLoop).Item("ShipToDescr")) & "</td>")

                ' Order Qty
                Response.Write("<td width='1%' align='right' valign='top' nowrap class='BorderRight BorderBottom questext2 XXSmall yellow'>")
                Response.Write(Format(dtPOSzDtl.Rows(intShpLoop).Item("OrderQty"), "##0"))
                Response.Write("</td>")

                ' Inspected Earlier
                Response.Write("<td width='1%' align='right' valign='top' nowrap class='BorderRight BorderBottom questext2 XXSmall yellow'>")
                Response.Write(Format(dtPOSzDtl.Rows(intShpLoop).Item("EarlierInspected"), "##0"))
                Response.Write("</td>")

                ' Available  Qty
                Response.Write("<td width='1%' align='right' valign='top' nowrap class='BorderRight BorderBottom questext2 XXSmall'>")
                Response.Write(Format(dblAvailQty, "##0"))
                Response.Write("</td>")

                ' Accepted  Qty
                Response.Write("<td width='1%' align='right' valign='top' nowrap class='BorderRight BorderBottom questext2 XXSmall'>")
                Response.Write(Format(IIf(intAutoFillAcceptedQty = 0, dblAcceptQty, dblAvailQty), "##0"))
                Response.Write("</td>")

                ' Short Stock Qty
                Response.Write("<td width='1%' align='right' valign='top' nowrap class='BorderRightSilver BorderBottom questext2 XXSmall'>")
                Response.Write(Format(dblShortStockQty, "##0"))
                Response.Write("</td>")

                Response.Write("<td width='93%' valign='top' align='left' class='lightsilver questext2'>&nbsp;</td>")
                Response.Write("</tr>")
            Next
            ' ------------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td width='7%' colspan='7' class='lightsilver BorderTopSilver FourPX'>&nbsp;</td>")
            Response.Write("<td width='93%' colspan='1' class='lightsilver FourPX'>&nbsp;</td>")
            Response.Write("</tr>")
            Response.Write("</table>")
        End Sub

        Private Sub DisplayPOItemShipToSizeDetails(ByVal strActID As String, ByVal strPOItemHdrRowID As String, ByVal strPOItemDtlRowID As String, ByVal strQRPODtlRowID As String, ByVal strSzGrpID As String, ByVal intAutoFillAcceptedQty As Integer, ByVal intRow As Integer)
            Dim intShpLoop, intSzLoop, intSr As Integer
            Dim strSql, strShipToID, strPODtlRowID As String
            Dim dtPOSzDtl, dtSz As DataTable
            Dim dblOrderQty, dblInspectedQty, dblAvailQty, dblAcceptQty, dblRowAvailQty, dblShortStockQty As Double
            strPODtlRowID = Trim(dtItemHdr.Rows(intRow).Item("PODtlRowID"))
            ' -- Load Data -----------------------------------------------------
            strSql = " Select POShpSz.ShipToID, gdShp.ShipToSeq, ShipToDescr = (Case When gdShp.chrVal1 <> '' Then gdShp.chrVal1 Else gdShp.DisplayName End), " & _
                " POSz.ItemSizeID as SizeID, gdSz.SizeGroupDescr,  POShpSz.OrderQty * POItemDtl.QtySet As OrderQty, " & _
                " ISNULL((Select SUM(Case When QRHdr.Status in ('00','10') Then POHShpSz.OrderQty " & _
                " 			When QRHdr.Status in ('40','45','50') Then QRShpSz.AcceptedQty " & _
                " 			Else QRShpSz.AvailableQty End) As EarlierInspected " & _
                " 	From QRPOItemShipToSizeDtl QRShpSz " & _
                " 	INNER JOIN QRPOItemDtl QRDtl on QRDtl.pRowID = QRShpSz.QRPOItemDtlID " & _
                " 	INNER JOIN QRFeedbackHdr QRHdr on QRHdr.pRowID = QRDtl.QRHdrID And QRHdr.ActivityID = '" & strActID & "' " & _
                "                   And QRHdr.Status in ('00','10','30','40','45','50') " & _
                " 	INNER JOIN POItemDtl PODtl on PODtl.pRowID = QRDtl.POItemDtlRowID " & _
                " 	INNER JOIN POItemHdrShipToSizeDtl POHShpSz on POHShpSz.POItemHdrID = PODtl.POItemHdrID And POHShpSz.ShipToID = QRShpSz.ShipToID And POHShpSz.SizeID = QRShpSz.SizeID " & _
                " 	Where QRDtl.POItemDtlRowID = POItemDtl.pRowID And QRDtl.pRowID <> '" & strQRPODtlRowID & "' " & _
                " 		And QRShpSz.ShipToID = POShpSz.ShipToID And QRShpSz.SizeID = POShpSz.SizeID),0) As EarlierInspected, " & _
                " 0 As AvailableQty, 0 as AcceptedQty, 0 as ShortStockQty " & _
                " From POItemHdrShipToSizeDtl POShpSz " & _
                " INNER JOIN POItemDtl POItemDtl On POItemDtl.pRowID = '" & strPOItemDtlRowID & "' And POItemDtl.POItemHdrID = POShpSz.POItemHdrID " & _
                " INNER JOIN POItemDtlSizeDtl POSz On POSz.POItemHdrID = POShpSz.POItemHdrID And POSz.POItemDtlID = POItemDtl.pRowID And POSz.SetSizeID = POShpSz.SizeID " & _
                " INNER JOIN AssoAddress gdShp On gdShp.pRowID = POShpSz.ShipToID " & _
                " INNER JOIN GenSizeGroupMst gdSz On gdSz.pRowID = POSz.ItemSizeID " & _
                " Where POShpSz.POItemHdrID = '" & strPOItemHdrRowID & "' "
            If Not blnShowAllPorts Then
                strSql = " Select t.ShipToID, t.ShipToSeq, t.ShipToDescr, t.SizeID, t.SizeGroupDescr, " & _
                    " t.OrderQty, t.EarlierInspected, t.AvailableQty, 0 as AcceptedQty " & _
                    " From (" & strSql & ") t " & _
                    " Where ((t.EarlierInspected < t.OrderQty) Or (t.AvailableQty+t.AcceptedQty > 0)) "
            End If
            strSql &= " Order by ShipToSeq, ShipToID, SizeID "
            strSql &= "     " & Chr(253) & "        " & _
                " Select pRowID As SizeID, SizeGroupDescr From GenSizeGroupMst Where GenRowID = '" & strSzGrpID & "' Order by SeqNo "
            DataSet = CommonFxn.GetData(strSql)
            dtPOSzDtl = DataSet.Tables(0)
            dtSz = DataSet.Tables(1)
            ' ------------------------------------------------------------------

            ' -- Putting Heading -----------------------------------------------
            Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")
            Response.Write("<tr>")
            Response.Write("<td width='1%' rowspan='2' nowrap valign='middle' align='center' class='silver XXSmall Bold XXSmall BorderLeftSilver BorderTopSilver BorderRightWhite'>")
            Response.Write("<a class='questions' href='javascript:ShowShipToSizeBreakup(" & Chr(34) & Trim(strPODtlRowID) & Chr(34) & ", " & intRow & ", 0)'>x</a>")
            Response.Write("</td>")
            Response.Write("<td width='1%' rowspan='2' nowrap valign='middle' align='center' class='silver XXSmall Bold BorderTopSilver BorderRightWhite'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~128") & "</td>") 'Ship To
            For intSzLoop = 0 To dtSz.Rows.Count - 1
                Response.Write("<td width='5%' colspan='5' nowrap valign='middle' align='center' class='silver XXSmall Bold BorderTopSilver " & IIf(intSzLoop < dtSz.Rows.Count - 1, "BorderRightWhite", "BorderRightSilver") & "'>")
                Response.Write("" & Trim(dtSz.Rows(intSzLoop).Item("SizeGroupDescr")) & "</td>")
            Next
            Response.Write("<td rowspan='2' nowrap valign='middle' align='center' class='lightsilver XXSmall Bold'>&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr>")
            For intSzLoop = 0 To dtSz.Rows.Count - 1
                Response.Write("<td width='1%' nowrap valign='middle' align='center' class='silver Bold XXSmall BorderTopWhite BorderRightWhite'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~120") & "&nbsp;</td>") 'Order
                Response.Write("<td width='1%' nowrap valign='middle' align='center' class='silver Bold XXSmall BorderTopWhite BorderRightWhite'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~528") & "&nbsp;</td>") 'Inspected-TD
                Response.Write("<td width='1%' nowrap valign='middle' align='center' class='silver Bold XXSmall BorderTopWhite BorderRightWhite'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~122") & "&nbsp;</td>") 'Available
                Response.Write("<td width='1%' nowrap valign='middle' align='center' class='silver Bold XXSmall BorderTopWhite BorderRightWhite'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~123") & "&nbsp;</td>") 'Accepted
                Response.Write("<td width='1%' nowrap valign='middle' align='center' class='silver Bold XXSmall BorderTopWhite " & IIf(intSzLoop < dtSz.Rows.Count - 1, "BorderRightWhite", "BorderRightSilver") & "'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~125") & "&nbsp;</td>") 'Short Stock Qty
            Next
            Response.Write("</tr>")
            '' ------------------------------------------------------------------

            ' -- Putting Data --------------------------------------------------
            intShpLoop = 0 : intSr = 0
            While intShpLoop < dtPOSzDtl.Rows.Count
                strShipToID = Trim(dtPOSzDtl.Rows(intShpLoop).Item("ShipToID"))
                intSr += 1

                Response.Write("<tr>")
                ' Sr. No.
                Response.Write("<td width='1%' align='right' valign='top' nowrap class='BorderLeftSilver BorderRight BorderBottom questext2 XXSmall yellow'>")
                Response.Write("&nbsp;" & intSr & ".&nbsp;")
                Response.Write("&nbsp;</td>")

                ' Ship To Descr
                Response.Write("<td width='1%' align='left' valign='top' nowrap class='BorderRight BorderBottom questext2 XXSmall yellow'>" & Trim(dtPOSzDtl.Rows(intShpLoop).Item("ShipToDescr")) & "</td>")

                dblRowAvailQty = 0
                For intSzLoop = 0 To dtSz.Rows.Count - 1
                    dblOrderQty = FrontObject.ComputeDataTable(dtPOSzDtl, "Sum(OrderQty)", _
                        " ShipToID = '" & Trim(strShipToID) & "' And SizeID = '" & Trim(dtSz.Rows(intSzLoop).Item("SizeID")) & "' ")
                    dblInspectedQty = FrontObject.ComputeDataTable(dtPOSzDtl, "Sum(EarlierInspected)", _
                        " ShipToID = '" & Trim(strShipToID) & "' And SizeID = '" & Trim(dtSz.Rows(intSzLoop).Item("SizeID")) & "' ")
                    dblAvailQty = FrontObject.ComputeDataTable(dtShipToSize, "Sum(AvailableQty)", "QRPOItemDtlID = '" & Trim(strQRPODtlRowID) & "' " & _
                        " And ShipToID = '" & Trim(strShipToID) & "' And SizeID = '" & Trim(dtSz.Rows(intSzLoop).Item("SizeID")) & "' ")
                    dblAcceptQty = FrontObject.ComputeDataTable(dtShipToSize, "Sum(AcceptedQty)", "QRPOItemDtlID = '" & Trim(strQRPODtlRowID) & "' " & _
                        " And ShipToID = '" & Trim(strShipToID) & "' And SizeID = '" & Trim(dtSz.Rows(intSzLoop).Item("SizeID")) & "' ")
                    dblShortStockQty = FrontObject.ComputeDataTable(dtShipToSize, "Sum(ShortStockQty)", "QRPOItemDtlID = '" & Trim(strQRPODtlRowID) & "' " & _
                                          " And ShipToID = '" & Trim(strShipToID) & "' And SizeID = '" & Trim(dtSz.Rows(intSzLoop).Item("SizeID")) & "' ")
                    dblRowAvailQty += dblAvailQty

                    ' Order Qty
                    Response.Write("<td width='1%' align='right' valign='top' nowrap class='BorderRight BorderBottom questext2 XXSmall yellow'>")
                    Response.Write(Format(dblOrderQty, "##0"))
                    Response.Write("</td>")

                    ' Inspected Earlier
                    Response.Write("<td width='1%' align='right' valign='top' nowrap class='BorderRight BorderBottom questext2 XXSmall yellow'>")
                    Response.Write(Format(dblInspectedQty, "##0"))
                    Response.Write("</td>")

                    ' Available  Qty
                    Response.Write("<td width='1%' align='right' valign='top' nowrap class='BorderRight BorderBottom questext2 XXSmall'>")
                    Response.Write(Format(dblAvailQty, "##0"))
                    Response.Write("</td>")

                    ' Accepted  Qty
                    Response.Write("<td width='1%' align='right' valign='top' nowrap class='BorderRight BorderBottom questext2 XXSmall'>")
                    Response.Write(Format(IIf(intAutoFillAcceptedQty = 0, dblAcceptQty, dblAvailQty), "##0"))
                    Response.Write("</td>")

                    ' Short Stock Qty
                    Response.Write("<td width='1%' align='right' valign='top' nowrap class='" & IIf(intSzLoop < dtSz.Rows.Count - 1, "BorderRight", "BorderRightSilver") & " BorderBottom questext2 XXSmall'>")
                    Response.Write(Format(dblShortStockQty, "##0"))
                    Response.Write("</td>")
                Next
                Response.Write("<td nowrap valign='middle' align='center' class='lightsilver XXSmall Bold'>&nbsp;</td>")
                Response.Write("</tr>")

                Do While intShpLoop < dtPOSzDtl.Rows.Count
                    If strShipToID <> Trim(dtPOSzDtl.Rows(intShpLoop).Item("ShipToID")) Then Exit Do
                    intShpLoop += 1
                Loop
            End While
            ' ------------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td colspan='" & (2 + (5 * dtSz.Rows.Count)) & "' class='lightsilver BorderTopSilver FourPX'>&nbsp;</td>")
            Response.Write("<td class='lightsilver FourPX'>&nbsp;</td>")
            Response.Write("</tr>")
            Response.Write("</table>")
        End Sub
#End Region

#Region " Inspection Report Comments "
        Public Sub DisplayInspectionReportComments()
            If Trim(dtHdr.Rows(0).Item("pRowId")) = "" OrElse dtQRComment.Rows.Count < 1 Then Exit Sub

            ' ========= Inspection Report Comments ===========================================================
            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")

            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap align='left' colspan='4' class='BorderLeftSilver BorderTopSilver'>")
            Response.Write("<a id='QRComments' class='questext2 Bold SmallCaps' href='#Top'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~11") & "</a>&nbsp;</td>") 'Comments
            Response.Write("<td nowrap align='right' valign='middle' class='BorderTopSilver'>&nbsp;")
            Response.Write("</td>")

            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderRightSilver BorderTopSilver'>&nbsp;<a class='AncHomePage XXSmall' href='#Top'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~39") & "</a>&nbsp;</td>") 'Top
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td valign='top' class='BorderLeftSilver BorderRightSilver BorderBottomSilver silver' colspan='6'>")
            Response.Write("<table id='InspectionReportEntryComments_Table' name='InspectionReportEntryComments_Table' cellspacing='0' cellpadding='2' width='100%' border='0' borderColor='silver'>")
            Response.Write("</table>")
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("</table>")
            ' ========= End - Inspection Report Comments =====================================================        
        End Sub
#End Region

#Region " Quality Parameters "
        Public Sub DisplayQualityParameters()
            Dim strValue As String

            Response.Write("<br/>")
            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td width = '98%' nowrap align='left' colspan='4' class='BorderLeftSilver BorderTopSilver'>")
            Response.Write("<a id='QRParameters' class='questions Bold SmallCaps'>&nbsp;" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~12") & "</a>") 'Quality Parameters
            Response.Write("&nbsp;</td>")
            Response.Write("<td width = '1%' nowrap align='right' valign='middle' class='BorderRightSilver BorderLeftWhite BorderTopSilver'>&nbsp;")
            Response.Write("<a class='AncHomePage XXSmall' href='#Top'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~39") & "</a>") ' Top
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")

            strValue = QRParamFxn.DisplayQRParamDetails()
            If Trim(strValue) <> "" Then
                Response.Write("<tr height='24'>")
                Response.Write("<td colspan='6' class='BorderLeftSilver BorderRightSilver BorderTopSilver BorderBottomSilver'>")
                Response.Write(strValue & "</td></tr>")
            End If
            Response.Write("</table>")
        End Sub
#End Region

#Region " Production Status "
        Public Sub DisplayProductionStatus()
            If CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~51~94") > 0 Then Exit Sub
            Dim strValue As String

            Response.Write("<br/>")
            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td width = '98%' nowrap align='left' colspan='4' class='BorderLeftSilver BorderTopSilver'>")
            Response.Write("<a id='anchProductionStatus' class='questions Bold SmallCaps'>&nbsp;Productoin Status</a>") ' Production Status
            Response.Write("&nbsp;</td>")
            Response.Write("<td width = '1%' nowrap align='right' colspan='2' valign='middle' class='BorderRightSilver BorderLeftWhite BorderTopSilver'>&nbsp;") 'Definition
            Response.Write("<a class='AncHomePage XXSmall' href='#Top'>" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~39") & "</a>")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")

            ' Completion Date
            Response.Write("<tr height='22'>")
            Response.Write("<td nowrap align='left' width='1%' valign='middle' class='BorderLeftSilver BorderTopSilver questext2'>&nbsp;Est. Completion Date&nbsp;</td>")
            Response.Write("<td colspan='3' width='49%' align='left' class='BorderLeftSilver BorderTopSilver questext2'>")
            Response.Write(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ProductionCompletionDt")))
            Response.Write("</td>")
            Response.Write("<td nowrap align='right' width='50%' colspan='2' valign='middle' class='BorderRightSilver BorderTopSilver'>&nbsp;</td>")
            Response.Write("</tr>")

            strValue = QRProductinStatusFxn.DisplayQRProductionStatusDetails()
            If Trim(strValue) <> "" Then

                Response.Write("<tr height='24'>")
                Response.Write("<td colspan='6' class='BorderLeftSilver BorderRightSilver BorderTopSilver BorderBottomSilver'>")
                Response.Write(strValue & "</td></tr>")

                ' ---- Remarks ------------------------------------------------
                Response.Write("<tr height='22'>")
                Response.Write("<td colspan='6' align='left' class='BorderLeftSilver BorderRightSilver questext2 Bold'>")
                Response.Write("&nbsp;Remarks&nbsp;</td>")
                Response.Write("</tr>")

                Response.Write("<tr height='22'>")
                Response.Write("<td colspan='6' align='left' class='BorderRightSilver BorderBottomSilver questext2'>&nbsp;&nbsp;")
                Response.Write("<textarea id='txtPStatus_Remark' name='txtPStatus_Remark' class='InputBorder questext2' style='width:96%' rows='4' cols='150' " & IIf(intMode > 0, "", " readOnly ") & ">" & Trim(dtHdr.Rows(0).Item("ProductionStatusRemark")) & "</textarea>")
                Response.Write("</td>")
                Response.Write("</tr>")
                ' -------------------------------------------------------------
            End If
            Response.Write("</table>")
        End Sub
#End Region

#Region " Vendor Acceptance "
        Public Function DisplayVendorAcceptance() As String
            If Trim(dtHdr.Rows(0).Item("pRowID")) = "" OrElse intVendorAcceptance < 5 OrElse (Val(strQRStatus) <> 20 AndAlso Val(strQRStatus) < 40) OrElse IsDBNull(dtHdr.Rows(0).Item("VendorAcceptanceOn")) Then Return ""
            Dim sValue, str1, str2 As String
            sValue = ""
            iIntimationExpireDuration = Val(CommonFxn.Company.Company.Item("MaxIntimationExpireDuration"))

            sValue = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~27") & "&nbsp;:"
            sValue &= "<span class='questext2 Bold'>" & Format(dtHdr.Rows(0).Item("VendorAcceptanceOn"), "dd-MMM-yyyy h:mm tt") & "</span>"
            If Trim(dtHdr.Rows(0).Item("VendorAcceptanceHostAddress")) <> "" Then sValue &= "@&nbsp;" & Trim(dtHdr.Rows(0).Item("VendorAcceptanceHostAddress"))
            sValue &= "<br/>"

            str1 = Trim(dtHdr.Rows(0).Item("VendorAppectanceByUser"))
            If Trim(str1) <> "" Then
                sValue &= "<span class='ErrorMessage Bold'>" & str1 & "</span>"
            Else
                str1 = Trim(dtHdr.Rows(0).Item("VendorAppectanceByName"))
                If Trim(str1) = "" Then str1 = Trim(dtHdr.Rows(0).Item("VendorAppectanceByEmail"))
                sValue &= "<span class=' questext2 Bold'>" & str1 & "</span>"
            End If

            str1 = "" : str2 = ""
            str1 = "<span class='questext2'> " & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~568") & " <b>" & Format(Val(dtHdr.Rows(0).Item("VendorAcceptanceIntimationHours")), "##0") & " (hrs.)</b> " & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~569") & ".</span>"
            str2 = "<span class='questext2'> " & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~568") & " <b>" & Format(Val(dtHdr.Rows(0).Item("VendorAcceptanceIntimationHours")), "##0") & " (hrs.)</b> " & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.SecondLanguage, "51~569") & ".</span>"
            sValue &= str1 & IIf(Trim(str1) <> Trim(str2), " " & str2, "")


            Return sValue
        End Function

#End Region

#End Region

#Region " Client Script "
        Protected Function BuildClientSideScript_InspectionReportEntryComments() As String
            Dim iLoop As Integer
            Dim strSomeScript, strValueID, strValueDescr As String

            strSomeScript = ""
            '' ---------- Initialize Grid ------------------------------------------------------------------
            strSomeScript &= "InspectionReportEntryComments_setVars(" & intMode & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Display Rows ---------------------------------------------------------------------
            For iLoop = 0 To dtQRComment.Rows.Count - 1
                strValueID = IIf(Trim(dtQRComment.Rows(iLoop).Item("pRowID")) = "", "New" & iLoop, Trim(dtQRComment.Rows(iLoop).Item("pRowID")))
                strValueDescr = Replace(Replace(Replace(Trim(dtQRComment.Rows(iLoop).Item("Comments")), "'", "&#39;"), Chr(10), ""), Chr(13), "\n") _
                    & "|" & Val(dtQRComment.Rows(iLoop).Item("RemoveFlag"))
                strSomeScript &= "InspectionReportEntryComments_addItem('" & strValueDescr & "', '" & strValueID & "');" & vbNewLine
            Next
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Add a Default Row ----------------------------------------------------------------
            If dtQRComment.Rows.Count < 1 Then strSomeScript &= "InspectionReportEntryComments_AddComments(0);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "InspectionReportEntryComments_SetIndex(InspectionReportEntryComments_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function

        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder
            Dim iTnAMinDays, iTnAMaxDays As Integer
            'sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.InspectionReportEntryViaHTML,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('INSPECTIONENTRY', InspectionReportEntryViaHTML, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            ' ----------------------------------------------------------------------

            ' ---- QR Inspection Entry ---------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("InspectionReportEntry_JS", "Scripts/InspectionReportEntry.js")

            iTnAMinDays = IIf(Val(CommonFxn.User.UserPreferences.Item("TnAMinDays")) < 0, Val(CommonFxn.Company.Company.Item("TnAMinDays")), Val(CommonFxn.User.UserPreferences.Item("TnAMinDays")))
            iTnAMaxDays = IIf(Val(CommonFxn.User.UserPreferences.Item("TnAMaxDays")) < 0, Val(CommonFxn.Company.Company.Item("TnAMaxDays")), Val(CommonFxn.User.UserPreferences.Item("TnAMaxDays")))

            sbScript.Append("InspectionReportEntry_setVars(" & intMode & ", " & CommonFxn.User.ScreenType & ", " _
                & " '" & Trim(strOptionID) & "', '" & Trim(strpRowID) & "', '" & strQRStatus & "', " & intInspectionMode & ", " & intAQLFormula & ", " _
                & " " & int2InspectCartons & ", " & iTnAMinDays & ", " & iTnAMaxDays & ");" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- QR Inspection Comments ------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("QRInspectionReportCommentsHTC_JS", "Scripts/InspectionReportEntryComments.js")
            sbScript.Append(BuildClientSideScript_InspectionReportEntryComments())
            ' ----------------------------------------------------------------------

            ' ---- QR Param JavaScript ---------------------------------------------
            sbScript.Append(QRParamFxn.jsQRParamScript())
            ' ----------------------------------------------------------------------
            sbScript.Append(scScript & vbNewLine)

            ' ----- Digitals -------------------------------------------------------
            If blnDigital AndAlso Not dtDigitals Is Nothing Then
                'sbScript.Append(" var " & vbNewLine)
                Dim sVal As String = ""
                For i = 0 To dtDigitals.Rows.Count - 1
                    sVal &= IIf(Trim(sVal) <> "", "|!", "") & i & "~" & FrontObject.FixJSText(Trim(dtDigitals.Rows(i).Item("Val"))) & "~"
                    sVal &= Replace(CommonFxn.GetAlternateFilePath(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot, Trim(dtDigitals.Rows(i).Item("PathToken"))) & "QRImages\" & _
                        Trim(dtDigitals.Rows(i).Item("ImageName")), "\", "\\") & "~" & Trim(dtDigitals.Rows(i).Item("PathToken")) & "~" & Trim(dtDigitals.Rows(i).Item("ImageName"))

                Next
                sbScript.Append("var Selected_QRPOItemHdrID = '';" & vbNewLine)
                sbScript.Append("var Selected_QRPOItemHdrID_ImageCount = 0;" & vbNewLine)
                sbScript.Append("var Show_ImageCount = 0;" & vbNewLine)
                sbScript.Append("InspectionReportEntry_ImgArray = '" & sVal & "'" & vbNewLine)
                sbScript.Append("InspectionReportEntry_ImgArray = InspectionReportEntry_ImgArray.split('|!');" & vbNewLine)
            End If
            ' ----------------------------------------------------------------------

            ' ---- Page Load -------------------------------------------------------
            sbScript.Append("	_gsC1Win = '" & c1WinControl.ClientID & "'; " & vbNewLine)
            sbScript.Append("function pLoad() { " & vbNewLine)
            If Not Page.IsPostBack Then
                sbScript.Append("   jsSetWindowPosition(980, screen.availHeight - 20, true);" & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class
End Namespace
