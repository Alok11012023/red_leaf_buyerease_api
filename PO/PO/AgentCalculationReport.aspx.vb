
Imports C1.Web.UI.Controls.C1Menu
Namespace BuyerEaseBH

    Partial Class AgentCalculationReport
        Inherits System.Web.UI.Page

        Public DataSet, Dstemp, dsNorAlliance As DataSet
        Public DataSetAgent, DatasetBindItem, DatasetTotalAmount, DatasetCommission As New DataSet()
        Public DatasetSaleCommissionType, ds As New DataSet()
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public DicCapFxn As DictionaryCaption
        Public dtHdr, dtDtl, dtSize, dtItemDtl, dtTnAMst, dtPOTnA, dtEnclosure, dtItemHdr, dtItemDt, dtTeamType, dtModLog, dtFormConfig, dtFormConfig1 As DataTable
        Public dr(), drSz(), drSzVal(), Ndr As DataRow
        Public drTemp() As DataRow
        Public arrMRP() As String

        Public dt_PaymentMode, dtShipToQty, dtShipToSzQty, dtNominatedAlliances, dtOnSiteMeasurement, dtQRItemHdr As DataTable
        Public blnSourceOne As Boolean = False
        Public strOptionID, strpRowID, strRemoveStatus, strQry, strQry1, strCommunityID, strCaptionConfigPrefix, strValue, strToolTip, strCurrencyTxt, strCustID, strAssociateTypeID, strVenID As String
        Public strCommDescr, strPOTypeID, strPOTypeDescr, strPOEncl, strAuditLog, strSRID, strsql, strsql1, strMRPActivity, strMRPHdrID, strExistingItem, strAllianceRoleString, strduplicate As String
        Public intDtFormat, intMode, intButton, intCloseMe, intShipToCount, IsTabView, IautoGenCode, intAdvField, intFlag As Integer
        Public blnCanGenerate, blnRefresh, blnItemDirty, blnPadding, blnColorChange, blnEditpaymentTerms, blnCanPlanOnHoliday, IsPrintEnable, blnPrePack, blnAgentCommission As Boolean
        Public blnShowCommercialInfo, blnShowCustomer, blnPrintPI1, blnPrintPI2, blnShowVendor, IsPOApprovalEnabled, IsCurrencyForex, IsPOCalculationEnabled, IsPOClaimEnabled, IsMRPEnabled, IsPINOEnabled, IsSetCodeEnable, IsQtPerSetEnable, ISShipConD, blnAdvancedMode, blnModificationLog As Boolean
        Public intExShowNoShow, intExShowAdvfield As FrontCommon.FormContentShow
        Public blnAdvance, blnVendorAcceptance, HasSORef, blnCommissionSetting, blnNominatedAlliancesApplicable, dsAssoInfo, blnAddressApplicable, blnItemHelp, blnOnSiteTest, blnSampleSizeCode As Boolean
        Public dblM_CBM As Double
        'By Deepak-1AUG2015
        Public iAdavanceMode_GMAX As Integer = 0 'Maintain Advance Mode and GMAX Customization '0 Adavance Mode Disabled,1 Means Advance Mode Enable But Color Wise Style Disable,2 Means Both Enable
        Public AgentDetails, DatasetTotalAmountDT As DataTable 'Agent Commission

        Public DatasetProwId, DatasetAgentCommissionTypeId As New DataSet() 'Agent Commission
        Public prowId, DatasetCommissionDT As DataTable 'Agent Commission
        Public prowIdDet As DataTable 'Agent Commission
        Public strQRPOItemHdrID, sDefaultSampleSize, sDefaultInspLevel As String
        'Agent Report
        Public blnFilterApplicable, blnColumnPicker, blnHeaderFreeze As Boolean
        Public MISReportFxn As MISReports
        Public intViewType As Integer
        Public intReportMode, intReportAction, intSkipSelSetting, iRptType, iDownloadGraph As Integer
        Public strRepoID, strTitle As String
        Public strReportName, strUReportName, strSelectionCriteria, strSetText, strFullSetText, strSearchID, strSearchText, strSearchGo As String
        Public strOrderByString, strMoreCriteria, arrMoreCriteria, strURepID As String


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

#Region "Page Load"
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load

            Ajax.Utility.RegisterTypeForAjax(GetType(AgentCalculationReport))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            'strpRowID = "TRI0000015"

            strOptionID = Trim(Request("OptionID"))
            strpRowID = Trim(Request("pRowID"))
            strCommunityID = Trim(Request("CommunityID"))
            strPOTypeID = Trim(Request("POType"))
            strAssociateTypeID = Trim(Request("AssociateTypeID"))
            strQRPOItemHdrID = Trim(Request("QRPOItemHdrID"))


            If Not CommonFxn.CheckUserState(Request.RawUrl, Trim(strOptionID)) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            'By Deepak-1AUG2015
            iAdavanceMode_GMAX = IIf(Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~71")) > 0 And CommonFxn.GetOption("900085000"), 2, IIf(Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~71")) > 0, 1, 0))
            intFlag = 0 '' 0 For Save and 1 for Update and send 
            IsMRPEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~46")) > 0
            blnAdvancedMode = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~71")) > 0
            IsSetCodeEnable = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~09")) > 0 ''Adedd By Niraj for Set Code 09-march-2015
            IsQtPerSetEnable = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~10")) > 0 ''Adedd By Niraj for Quantity Perset 09-march-2015
            IautoGenCode = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~36")) ''Added By Niraj for AutoGenerated Code 11-march-2015
            intAdvField = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~35")) ''Added By Niraj for Advance Field 11-march-2015
            ISShipConD = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~30")) > 0 ''Added By Niraj for shipment and Confirm Delivery Date 01-Apr-2015
            blnCanPlanOnHoliday = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~22")) > 0 '' Added By Niraj for Check Holiday 07-May-2015
            blnAgentCommission = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~95")) > 0 '========Added By Vinay Rai for Agent Commission==============
            blnAdvance = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~96")) > 0 '========Added By vijay for Advance Payment=============
            '--------------------------- Check PI No Is Applicable or Not By Amit Tiwari On 02-Dec-2014 ---------------------------------------
            IsPINOEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~90")) > 0
            IsPrintEnable = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~20")) > 0 ''Added By Niraj for Print button after Approval for Source one - 20-Aprl-2015
            blnItemHelp = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~93")) > 0 ''ItemHelp = 0~Load All Items, 1=Based On Customer and Vendor

            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("DateFormat")) = 2, 2, 1)
            blnShowCommercialInfo = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011") _
                Or Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "044")

            ' blnPrePack added by mohit on 23 Apr 2015 for (Montrose Customization)
            blnPrintPI1 = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "017")
            blnPrintPI2 = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "019")
            blnModificationLog = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "109")
            hdnModification.Value = IIf(blnModificationLog, 1, 0)
            blnPrePack = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "060")
            blnVendorAcceptance = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "062")
            blnSourceOne = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "072")
            blnCommissionSetting = CommonFxn.GetValidationValue(108) > 0

            If Not LoadDataTables() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))


            ErrorCode2Msg()



            '' btnCancel.Attributes.Add("onclick", "return CancelPO('" & btnCancel.ClientID & "')")
            '' btnSetCancel.Attributes.Add("onclick", "return CancelPO('" & btnSetCancel.ClientID & "')")

            btnDelete.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to DELETE the PO and PO item(s) ') ")
            btnHold.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to HOLD the work for PO and PO item(s) ') ")
            btnClose.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to CLOSE the PO and PO item(s) ') ")

            If IsPrintEnable Then '' For Call the Print Message Added By Niraj 20-Aprl-2015
                btnApprove.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to APPROVE & LOCK the PO and PO item(s) ') ")
            Else
                btnApprove.Attributes.Add("onclick", "return ConfirmMessage('Have you filled all the details - Are you sure to APPROVE & LOCK the PO and PO item(s) ') ")
            End If

            btnSetUpdate.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to Change the item Status') ")
            btnSetHold.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to HOLD the selected item(s) ') ")
            btnSetRework.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to REWORK the selected item(s) ') ")
            btnSetClose.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to CLOSE the selected item(s) ') ")
            btnSetDelete.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to DELETE the selected item(s) ') ")
            If blnAdvancedMode Then
                AdvcboCurrency.Attributes.Add("onChange", " return OnChangeAdvCurrency();")
                strCurrencyTxt = AdvcboCurrency.SelectedItem.Text
            Else
                cboCurrency.Attributes.Add("onChange", " return OnChangeCurrency();")
                strCurrencyTxt = cboCurrency.SelectedItem.Text

            End If

            Me.Title = strPOTypeDescr

            If Not Page.IsPostBack Then
                FillAgentCommissionDetails()
            End If
            LoadAgent()
            LoadAgentCommissionType()
            BindItemCode()


        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("CalculationCommissionSetup")
            If (CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~56") = 1) Then IsTabView = FrontObject.GetTabConfig("CalculationCommissionSetup")

            ' ----- Load Documents Menu ----------------------------------------
            'BuildDocMenu()

            ' ------------------------------------------------------------------

            ' ----- Build Client Side Script -----------------------------------
            BuildClientSideScript()
            ' ------------------------------------------------------------------
        End Sub

#End Region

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
            Dim strOrderBy As String
            '======== Load Query ==========================================================================
            '-------- Load Header ---------------------------------------------
            strQry = " Select POHdr.pRowID, POHdr.POSrNo, POHdr.PISrNo, POHdr.POType, POHdr.IIPONo, POHdr.ReciptDate, ISNULL(POHdr.ReciptDate, POHdr.recAddDt) As recReciptDate, " & _
                " POHdr.BuyerPONo, POHdr.BuyerPODt, POHdr.VendorIssueDt, ISNULL(VendorAcceptStatus,'') As VendorAcceptStatus , POHdr.VendorAcceptDate, POHdr.Status, " & _
                " ISNULL(POHdr.RevisionNumber,'') AS RevisionNumber, ISNULL(POHdr.FileNumber,'') AS FileNumber, " & _
                " " & _
                " POHdr.CustomerID, ISNULL(POHdr.DeptID,'') As DeptID, ISNULL(POHdr.BuyerID,'') as BuyerID, " & _
                " ISNULL(Cust.DisplayName,'') as Customer, ISNULL(Dept.MainDescr,'') as Department, " & _
                " POHdr.VendorID, ISNULL(Ven.DisplayName,'') as Vendor,ISNULL(VAddr.Email,'') As VendorEmail, ISNULL(POHdr.MerchID,'') as MerchID, " & _
                " ISNULL(POHdr.VendorID2,'') As VendorID2, ISNULL(Ven2.DisplayName,'') as Vendor2, " & _
                " ISNULL(POHdr.CompanyID,'') As CompanyID, " & _
                " " & _
                " ISNULL(POHdr.TeamID,'') As TeamID, ISNULL(Team.TeamDescr,'') as Team, ISNULL(COUM.UserName,'') As TeamCoOrdinator, " & _
                " ISNULL(POHdr.MRTeam,'') As MRTeam, ISNULL(umMR.UserName,'') as MR, " & _
                " ISNULL(POHdr.LRID, '') as LRID, ISNULL(POHdr.QRID, '') as QRID, ISNULL(POHdr.QPAID,'') as QPAID, " & _
                " ISNULL(POHdr.ProcTeamID, '') as ProcTeamID, ISNULL(POHdr.ProdTeamID,'') as ProdTeamID, " & _
                " ISNULL(POHdr.MSDID, '') as MSDID, ISNULL(POHdr.TestTeamID, '') as TestTeamID, " & _
                " ISNULL(POHdr.LabelTeamID, '') as LabelTeamID, ISNULL(POHdr.PkgTeamID,'') as PkgTeamID, " & _
                " ISNULL(POHdr.LRID, '') as TeamID02, ISNULL(POHdr.QRID, '') as TeamID03, ISNULL(POHdr.QPAID,'') as TeamID04, " & _
                " ISNULL(POHdr.MSDID, '') as TeamID12, ISNULL(POHdr.ProcTeamID, '') as TeamID16, ISNULL(POHdr.ProdTeamID,'') as TeamID17, " & _
                " ISNULL(POHdr.TestTeamID, '') as TeamID21, ISNULL(POHdr.LabelTeamID, '') as TeamID22, ISNULL(POHdr.PkgTeamID,'') as TeamID23, " & _
                " " & _
                " ISNULL(POHdr.POLevelID,'') as POLevelID,ISNULL(POHdr.POCatgID,'') As POCatgID, " & _
                " ISNULL(POHdr.ProjectName,'') as ProjectName, " & _
                " ISNULL(POHdr.CurrencyID,'') as CurrencyID, " & _
                " ISNULL(POHdr.PriceTermID,'') as PriceTermID, " & _
                " ISNULL(POHdr.PaymentID, '') as PaymentID, ISNULL(POHdr.PurPaymentID, '') as PurPaymentID, " & _
                " ISNULL(POHdr.ShipModeID,'') as ShipModeID, " & _
                " " & _
                " ISNULL(POHdr.ShipTo,'') as ShipTo, ISNULL(POHdr.BillTo,'') as BillTo, " & _
                " ISNULL(POHdr.VendorBankID,'') as VendorBankID, ISNULL(POHdr.ForwarderID,'') as ForwarderID, " & _
                " ISNULL(CorporateAdd ,'') as CorporateAdd, POHdr.PaddingDays, " & _
                " ISNULL(POHdr.SeasonID,'') as SeasonID, ISNULL(ShipmentTerms,'') as ShipmentTerms, " & _
                " ISNULL(POHdr.ContainerID,'') as ContainerID, POHdr.ContainerSr, " & _
                " ISNULL(gdContainer.numVal3, POHdr.ContainerTEU) As ContainerTEU, POHdr.ContainerTEUDs, " & _
                " OrderType, CustomerCode, POHdr.PORemarks, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",POHdr.recAddDt) recAddDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",POHdr.recDt) recDt, " & _
                " ISNULL(um.UserName,'') As recUserName, ISNULL(Addum.UserName,'') As recAddUserName, " & _
                " " & _
                " ClaimAdjusted = ISNULL((Select SUM(CommitNow) FROM ClaimPOCommitmentDtl WHERE ClaimPOCommitmentDtl.POID = POHdr.pRowID AND recEnable = 1 ),0), " & _
                " " & _
                " POHdr.POVerifiedON, ISNULL(POHdr.PIHdrID,'') AS PIHdrID, ISNULL(POHdr.PINO,'') AS PINO, ISNULL(POHdr.PINO,'') AS OldPINO, POHdr.PIDate, " & _
                " POHdr.PIReceivedON, POHdr.PIModifiedON, POHdr.PISentON, " & _
                " " & _
                " ISNULL(POHdr.LCNotRequired,0) As LCNotRequired, POHdr.LCExpectedON, POHdr.LCReceivedON, " & _
                " ISNULL(POHdr.LCNo,'') As LCNo, POHdr.LCDate, POHdr.LCExpiryON, ISNULL(POHdr.CustomerBankID,'') As CustomerBankID, " & _
                " " & _
                " ISNULL(POHdr.CBM,0) As POHdrCBM, " & _
                " ISNULL(POHdr.Weight,0) As POHdrWeight, ISNULL(POHdr.WeightUnit,0) As POHdrWeightUnit, " & _
                " ISNULL(POHdr.POCancelReasonID, '') as POCancelReasonID, " & _
                " ISNULL(gdCancelReason.MainDescr, POHdr.POCancelReasonDescr) as POCancelReasonDescr, "

            strQry &= " " & POFxn.GetUserInPOTeamCount("0,1,5,12") & " As TeamMode, "
            strQry &= " " & POFxn.GetUserInPOTeamCount("0," & Val(CommonFxn.Company.Company.Item("POTnAOwner"))) & " As IsTnAOwner, "

            strQry &= " ISNULL((Select Count(*) From POItemHdr " & _
                "           Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                "           Inner Join POTnA on POTnA.POItemDtlRowID = POItemDtl.pRowID " & _
                "           Where POItemHdr.POID = POHdr.pRowID),0) As TnACount, " & _
                " " & _
                " (Select Count(*) from Enclosures e1 Where e1.ContextType = '51' And e1.ContextID = POHdr.pRowID And e1.IsMandatory = 1) As MandatoryEnclCount, " & _
                " (Select Count(*) from Enclosures e2 Where e2.ContextType = '51' And e2.ContextID = POHdr.pRowID And e2.IsMandatory = 0) As EnclCount, " & _
                " " & _
                " ISNULL((Select Count(*) From POItemHdr " & _
                "           Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                "           Inner Join QRPOItemDtl on QRPOItemDtl.POItemDtlRowID = POItemDtl.pRowID " & _
                "           Where POItemHdr.POID = POHdr.pRowID),0) As IsInspected, " & _
                " " & _
                " ISNULL((Select Count(*) From POItemHdr " & _
                "           Inner Join InvoicePODtl on InvoicePODtl.POItemHdrID = POItemHdr.pRowID " & _
                "           Where POItemHdr.POID = POHdr.pRowID),0) As IsShipped, " & _
                " " & _
                " ISNULL((Select SUM(POItemHdr.ShippedQty) From POItemHdr " & _
                "               Where POItemHdr.POID = POHdr.pRowID),0) As ShippedQty, " & _
                " " & _
                " ISNULL((Select Count(*) From POItemHdr " & _
                "           Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                "           Inner Join POTnA on POTnA.POItemDtlRowID = POItemDtl.pRowID And POTnA.ActualDt is null " & _
                "           Where POItemHdr.POID = POHdr.pRowID And POItemHdr.Status < 50),0) As TnAIncompleteCount, " & _
                " " & _
                " POHdr.ColorID, (Select Count(*) from AssoColor where AssoID='" & strpRowID & "' And AssoType='21' ) as Count, " & _
                "" & _
                " Case genCurrency.Abbrv When '' Then genCurrency.MainDescr Else genCurrency.Abbrv End As Currency, " & _
                " POHdr.POValueForCommissionNote, POHdr.POValueForMIS, " & _
                " POHdr.vFreight, POHdr.vInsurance, POHdr.vDuty, POHdr.vForwarding, " & _
                " POHdr.vCommission, POHdr.vDiscount, POHdr.vOtherDdn, POHdr.vAdditionalCharges, vHandlingCharges, " & _
                " POHdr.vGoodsValue, POHdr.vPOValue, POHdr.vFOBValue,   POHdr.vFreightINR, POHdr.vInsuranceINR, " & _
                " POHdr.vDutyINR, POHdr.vForwardingINR, POHdr.vCommissionINR, POHdr.vDiscountINR, POHdr.vOtherDdnINR, " & _
                " POHdr.vAdditionalChargesINR, POHdr.vHandlingChargesINR, POHdr.vGoodsValueINR, POHdr.vPOValueINR, POHdr.vFOBValueINR, " & _
                " POHdr.DBKApplicable, POHdr.DBKAmount, 0 As IsDBKCorrect, " & _
                " POHdr.POFreight, POHdr.POInsurance, POHdr.PODuty, POHdr.POForwarding, POHdr.POCommission, " & _
                " POHdr.PODiscount, POHdr.POOtherDdn, POHdr.POAdditionalCharges, POHdr.POHandlingCharges, " & _
                " POHdr.FOBFreight, POHdr.FOBInsurance, POHdr.FOBDuty, POHdr.FOBForwarding, POHdr.FOBCommission, " & _
                " POHdr.FOBDiscount, POHdr.FOBOtherDdn, POHdr.FOBAdditionalCharges, POHdr.FOBHandlingCharges, " & _
                " IsNull(POHdr.NotifyID1,'') As NotifyID1, IsNull(Notify1.DisplayName,'') As NotifyDesc1, " & _
                " IsNull(POHdr.NotifyID2,'') As NotifyID2,IsNull(Notify2.DisplayName,'') As NotifyDesc2, " & _
                " IsNull(POHdr.WareHouse,'') As WareHouseID,IsNull(WareHouse.DisplayName,'') As WareHouseDesc,Isnull(AgentID,'') as AgentID, " & _
                " isnull(Pohdr.advPayment_ID,'') advPayment_ID,isnull(Pohdr.advPayment_No,'') advPayment_No,Pohdr.advPayment_Date," & _
                " Case ISNULL(POHdr.advPayment_Status,0) When 1 Then 'Not Adjusted' When 2 Then 'Adjusted' When 3 Then 'Returned' When 4 Then 'Adjusted' Else '' End  As advPayment_Status, " & _
                " isnull(Pohdr.advPayment_Name,'') advPayment_Name, ISNULL(PoHdr.ReviseRemark,'') As ReviseRemark, PoHdr.RevDate,ISNULL(genShipTerm.MainDescr,'') As ShipmentTermDescr, " & _
                " HasSORef = ISNULL((Select Count(*) From POItemHdr Where POItemHdr.POID = POHdr.pRowID And SOItemDtlID Is Not NULL),0)" & _
                " From POHdr " & _
                " Left Join AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
                " Left Join AssoHeader Ven On Ven.pRowID = POHdr.VendorID " & _
                " Left Join AssoHeader Ven2 On Ven2.pRowID = POHdr.VendorID2 " & _
                " Left Join AssoAddress VAddr On Ven.pRowID = VAddr.AssoID " & _
                " Left Join AssoContact Notify1 On Notify1.pRowID = POHdr.NotifyID1 " & _
                " Left Join AssoContact Notify2 On Notify2.pRowID = POHdr.NotifyID2 " & _
                " Left Join AssoContact WareHouse On WareHouse.pRowID = POHdr.WareHouse " & _
                " Left Join TeamHdr Team On Team.pRowID = POHdr.TeamID " & _
                " Left Join UserMaster COUM On COUM.pUserID= Team.CoUserID " & _
                " Left Join SubTeamHeader umMR on umMR.pRowID = POHdr.MRTeam " & _
                " Left Join AssoDepartment BuyDept On BuyDept.AssoMainID = Cust.AssociateTypeID And BuyDept.AssoID = Cust.pRowID And BuyDept.pRowID = POHdr.DeptID " & _
                " Left Join GenMst Dept On Dept.pGenRowID = BuyDept.DeptID " & _
                " Left Join UserMaster um On um.pUserID = POHdr.recUser " & _
                " Left Join UserMaster Addum On Addum.pUserID = POHdr.recAddUser " & _
                " Left join GenMst gdContainer On gdContainer.pGenRowID = POHdr.ContainerID " & _
                " Left Join GenMst gdCancelReason On gdCancelReason.GenID = '345' And gdCancelReason.pGenRowID = POHdr.POCancelReasonID " & _
                " Left Join GenMst genCurrency On genCurrency.pGenRowID = POHdr.CurrencyID And genCurrency.GenID = '180' " & _
                " Left Join GenMst genShipTerm On genShipTerm.pGenRowID = POHdr.ShipmentTerms And genShipTerm.GenID = '160' " & _
                " Where POHdr.pRowID = '" & strpRowID & "'"

            ''Fill Nominated Alliances data

            strsql1 &= "            " & Chr(253) & "            " & _
              " Select aa.AllianceID, al.DisplayName As AllianceName, al.Roles,1 As IsSelected" & _
              " From AssoAlliances aa " & _
              " Inner Join AssoHeader al on al.pRowID = aa.AllianceID " & _
              " Where aa.AssoID = 'DEL0000005' " & _
              " Order by AllianceName "
            dsNorAlliance = CommonFxn.GetData(strsql1)

            ''Fill Nominated Alliances data
            strQry &= " And " & POFxn.GetUserInPOTeamCount() & " > 0 "
            DataSet = CommonFxn.GetData(strQry)
            dtHdr = DataSet.Tables(0)
            If dtHdr.Rows.Count < 1 Then Return False
            HdShippchanged.Value = Trim(dtHdr.Rows(0).Item("ShipmentTerms")).ToString.Length
            HasSORef = Val(dtHdr.Rows(0)("HasSORef")) > 0
            If blnItemHelp Then
                strCustID = Trim(dtHdr.Rows(0).Item("CustomerID"))
                strVenID = Trim(dtHdr.Rows(0).Item("VendorID"))
            Else
                strCustID = ""
                strVenID = ""
            End If

            '----- Parse PO Type ----------------------------------------------
            strPOTypeID = dtHdr.Rows(0).Item("POType")
            strPOTypeDescr = POFxn.GetPOTypeDescr("", strPOTypeID)
            blnShowCustomer = Val(strPOTypeID) < 50
            blnShowVendor = Val(strPOTypeID) < 10 Or Val(strPOTypeID) > 40
            strCaptionConfigPrefix = "76~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~"
            IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~08")) > 0
            IsPOCalculationEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~62")) > 0
            IsPOClaimEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~61")) > 0
            IsMRPEnabled = IIf(IsMRPEnabled AndAlso Trim(strPOTypeID) <> "" AndAlso InStr("_21_26_", strPOTypeID) > 0, True, False)
            '------------------------------------------------------------------
            LoadPaymentMode()
            '-------- Load Item Header ----------------------------------------
            strOrderBy = ""
            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~28")) > 0 Then
                If blnShowCustomer Then
                    strOrderBy = "ISNULL(Hdr.CustomerItemRef,'')"
                Else
                    strOrderBy = "ISNULL(Hdr.VendorItemRef,'')"
                End If
                strOrderBy = "(CASE WHEN " & strOrderBy & " <> '' THEN " & strOrderBy & " WHEN ISNULL(Hdr.ItemID,'') = '' THEN ISNULL(Hdr.ItemSet,'') ELSE (CASE WHEN Hdr.SRID is Null then ISNULL(Itm.ItemNo, '') Else ISNULL(ItemM.ItemNo,'') END) END)+ '' + ISNULL(GenMst.MainDescr,''), "
            End If

            strQry = " Select Hdr.pRowID, Hdr.POID, ISNULL(Hdr.ItemID, '') as ItemID, " & _
                " Hdr.CustomerItemRef, Hdr.CustomerItemRef2, Hdr.CustomerItemDescr, Hdr.ItemSet, Hdr.Qty, Hdr.OverPage, Hdr.Price, Hdr.PurPrice, " & _
                " ISNULL(Hdr.AvgPrice,0) As AvgPrice, (Hdr.Qty * ISNULL(Hdr.AvgPrice,Hdr.Price)) As ItemAmount, " & _
                " Hdr.LDP, ISNULL(gdUnitID.MainDescr, '') as Unit, Hdr.VendorItemRef, " & _
                " Hdr.UnitID, Hdr.DeliveryDt, Hdr.ConfirmDelDt, Hdr.ShipTargetDt, " & _
                " Hdr.ExFactory,Hdr.ExFactory As OldExFactory, Hdr.ExFactory, Hdr.ExtendedDt, Hdr.InStoreDate, Hdr.InDCDate, "
            If Not blnShowCommercialInfo Then
                strQry &= " ISNULL(Hdr.ExtendedDt, ISNULL(Hdr.ShipTargetDt, Hdr.ConfirmDelDt)) As LatestDeliveryDt, " & _
                    " ISNULL(Hdr.ETD, ISNULL(Hdr.ExtendedDt, ISNULL(Hdr.ShipTargetDt, Hdr.ConfirmDelDt))) As ETD,"
            Else
                strQry &= " ISNULL(Hdr.ExtendedDt, Hdr.ConfirmDelDt) As LatestDeliveryDt, " & _
                    " ISNULL(Hdr.ETD, ISNULL(Hdr.ExtendedDt, Hdr.ConfirmDelDt)) As ETD,"
            End If
            strQry &= " (Select Count(*) From POItemHdrDeliveryExtension DlyExtn Where DlyExtn.POItemHdrID = Hdr.pRowID) As NoOfExtension, " & _
                " Hdr.ShipModeID, Hdr.Status, ISNULL(gd.MainDescr, '') ShipVia, ISNULL(shp.MainDescr,'') As ShipmentTerm, " & _
                " ISNULL(gdLoading.MainDescr, '') as PortofLoading, ISNULL(gdDischarge.MainDescr, '') as PortofDischarge, Hdr.Destination, " & _
                " Hdr.UPCNo, Hdr.HotStatus, 0 as recDirty, 0 as RemoveFlag, Hdr.QCQty as SetQCQty, " & _
                " ISNULL(Itm.ItemNo, '') As SetItemNo,ISNULL(DtlItm.introCode, '') As introCode,  " & _
                " ISNULL(Itm.FabType, '') as FabType, ISNULL(Itm.ProdID, '') as ProdID, " & _
                " ISNULL(Itm.TnAID, '') as SetTnaID, ISNULL(Dtl.pRowID,'') as DtlRowID, " & _
                " ISNULL(Dtl.ItemID,'') as SubItemID, ISNULL(Dtl.QtySet,0) as QtySet, " & _
                " ISNULL(DtlItm.ItemNo,'') As ItemNo, ISNULL(Itm.ProdID, '') as ProdID, " & _
                " ISNULL(DtlItm.TnAID,ISNULL(cust.WorkFlowID,ISNULL(gdProd.ChrVal2,''))) as TnAID, " & _
                " ISNULL(Dtl.QCQty, 0) as QCQty, Dtl.StartDt, Dtl.EndDt, " & _
                " ISNULL(DtlItm.ItemDescr,'') As Particulars, " & _
                " ISNULL(DtlItm.introby,'') As introby, " & _
                " ISNULL(DtlItm.ImageName,'') As ItemImageName, " & _
                " ISNULL(Hdr.ColorID,'') As ColorID, ISNULL(GenMst.MainDescr,'') As ColorDescr, " & _
                " ISNULL(Dtl.ColorID,''), ISNULL(genClr.MainDescr,'') As ColorDescrDtl, " & _
                " ISNULL(Hdr.POItemCancelReasonID, '') as POItemCancelReasonID, " & _
                " ISNULL(gdCancelReason.MainDescr, Hdr.POItemCancelReasonDescr) as POItemCancelReasonDescr, " & _
                " " & _
                " ItemRepeat = (Case When Hdr.ItemRepeat is not null Then Hdr.ItemRepeat Else dbo.IsSKURepeat(Hdr.pRowID) End), " & _
                " ISNULL(Hdr.ShippedQty,0) As ShippedQty, " & _
                " " & _
                " ISNULL((Select Count(*) From POItemDtl " & _
                "               Inner Join POTnA on POTnA.POItemDtlRowID = POItemDtl.pRowID And POTnA.ActualDt is null " & _
                "               Where POItemDtl.POItemHdrID = Hdr.pRowID And POTnA.recEnable = 1),0) As TnAIncompleteCount, " & _
                " " & _
                " (Select Count(*) from Enclosures e1 Where e1.ContextType = '52' And e1.ContextID = Hdr.pRowID) As EnclCount, " & _
                " Hdr.CBM, Hdr.Weight, Hdr.WeightUnit As WeightUnit, " & _
                " ISNULL(DtlItm.BaseMatID,'') As BaseMatID, ISNULL(mm.ItemDescr,'') As BaseMatDescr, " & _
                " ISNULL(Itm.ItemBriefDescr,'') As ItemBriefDescr, ISNULL(genTheme.MainDescr,'') As Theme, " & _
                " ISNULL(dbo.GetPOTnAMessage(Dtl.pRowID, 0),'') As POTnAMessage,ISNULL(dbo.GetPOMRPMessage(Dtl.pRowID),'') As POMRPMessage,  " & _
                " ISNULL(Hdr.PPKQty,0) As PPKQty, ISNULL(Hdr.PPKPrice,0) As PPKPrice, ISNULL(Hdr.PPKTotal,0) As PPKTotal, ISNULL(Hdr.MaterialNo,'') As PPKMaterialNo, " & _
                " ISNULL(Hdr.ItemNo,'') As PPKItemNo,Isnull(Hdr.SizeGroupID,'') AS SizeGroupID,'' As sColorData,0 As IsSetFlag, " & _
                " InspectedQty = ISNULL((Select Sum(QRPOItemDtl.AcceptedQty) From QRPOItemDtl " & _
                "                   Inner Join QRFeedBackHdr QRHdr On QRHdr.pRowID = QRPOItemDtl.QRHdrID And QRHdr.Status in ('40','45','50') And UPPER(QRHdr.ActivityID) = 'SYS0000003' " & _
                "                   Where QRPOItemDtl.POItemDtlRowID = Dtl.pRowID),0), " & _
                " QRHdrID = ISNULL((Select Top 1 QRHdr.pRowID From QRPOItemDtl " & _
                "                   Inner Join QRFeedBackHdr QRHdr On QRHdr.pRowID = QRPOItemDtl.QRHdrID And QRHdr.Status in ('40','45','50') And UPPER(QRHdr.ActivityID) = 'SYS0000003' " & _
                "                   Where QRPOItemDtl.POItemDtlRowID = Dtl.pRowID " & _
                "                   Order by QRHdr.pRowID Desc),'')," & _
                " ISNULL(SOHdr.BuyerPONo,'') As SONo, ISNULL(SOHdr.pRowID,'') As SOID, ISNULL(Hdr.OPCBM,0) As OPCBM, ISNULL(Hdr.OPQty,0) As OPQty " & _
                " From POItemHdr Hdr " & _
                " Inner Join POHdr On POHdr.pRowID = Hdr.POID " & _
                "       Inner Join AssoHeader cust on cust.pRowID = POHdr.CustomerID " & _
                " Left Join ItemMst Itm On Itm.pRowID = Hdr.ItemID " & _
                " Left Join POItemDtl Dtl On Dtl.POItemHdrID = Hdr.pRowID " & _
                " Left Join ItemMst DtlItm On DtlItm.pRowID = Dtl.ItemID  " & _
                " Left join gdProduct gdProd On gdProd.pGenRowID = DtlItm.ProdID " & _
                " Left join vwMaterialMst mm On mm.pRowID = DtlItm.BaseMatID " & _
                " Left join gdProduct gdProduct On gdProduct.pGenRowID = Itm.ProdID " & _
                " Left Join SampleRqstHdr SmplR on SmplR.pRowID = Hdr.SRID " & _
                " Left Join ItemMst ItemM on ItemM.pRowID = SmplR.ItemID " & _
                " Left join GenMst gd On gd.pGenRowID = Hdr.ShipModeID " & _
                " Left join GenMst gdUnitID On gdUnitID.pGenRowID = Hdr.UnitID " & _
                " Left join GenMst On GenMst.pGenRowID = Hdr.ColorID And GenMst.GenID = '010' " & _
                " Left join GenMst genClr On genClr.pGenRowID = Dtl.ColorID And genClr.GenID = '010' " & _
                " Left Join GenMst shp On shp.pGenRowID = POHdr.ShipmentTerms " & _
                " Left Join GenMst gdLoading On gdLoading.pGenRowID = Hdr.PortofLoadingID " & _
                " Left Join GenMst gdDischarge On gdDischarge.pGenRowID = Hdr.PortofDischargeID " & _
                " Left Join GenMst gdCancelReason On gdCancelReason.GenID = '345' And gdCancelReason.pGenRowID = Hdr.POItemCancelReasonID " & _
                " Left join GenMst genTheme On genTheme.pGenRowID = Itm.ThemeID And genTheme.GenID = '007' " & _
                " Left Join POItemDtl SOItemDtl On SOItemDtl.pRowID = Hdr.SOItemDtlID " & _
                " Left Join POItemHdr SOItemHdr On SOItemHdr.pRowID = SOItemDtl.POItemHdrID " & _
                " Left Join POHdr SOHdr On SOHdr.pRowID = SOItemHdr.POID " & _
                " Where Hdr.POID = '" & strpRowID & "' " & _
                " Order By " & strOrderBy & " Hdr.pRowID "
            '------------------------------------------------------------------

            '-------- Load Item Details ---------------------------------------
            strQry &= "             " & Chr(253) & "                " & _
                " Select Max(DeliveryDt) AS DeliveryDt, Max(ConfirmDelDt) As ConfirmDelDt, Max(ShipTargetDt) As ShipTargetDt, Min(ConfirmDelDt) As MinConfirmDelDt, " & _
                " MAX(ETD) AS ETD, Max(ExFactory) As ExFactory, Max(ExtendedDt) As ExtendedDt, " & _
                " Max(InStoreDate) As InStoreDate, Max(InDCDate) As InDCDate " & _
                " From POItemHdr  " & _
                " Where POID = '" & Trim(strpRowID) & "' "
            '------------------------------------------------------------------

            '-- Load Team Type ------------------------------------------------
            strQry &= "            " & Chr(253) & "            " & _
                " Select sys.SubID As MainID, ISNULL(ur.SubDescr,sys.SubDescr) As MainDescr, " & _
                " ISNULL(ur.numVal1,sys.numVal1) As IsApplicable " & _
                " From SysData22 sys " & _
                " Left Join userData22 ur on ur.GenID = sys.GenID And ur.MainID = sys.MainID  And ur.SubID = sys.SubID " & _
                " Where sys.GenID='35' And sys.MainID='00' And sys.Priviledge = 1 And sys.SubID > 1 " & _
                "       /*And ISNULL(ur.numVal1,sys.numVal1)=1 And ISNULL(ur.numVal2,sys.numVal2)=1 */ " & _
                " Order by sys.AddOnInfo, sys.SubID "
            '------------------------------------------------------------------

            strQry &= "              " & Chr(253) & "                " & _
            " SELECT * FROM POitemDtl where Poitemhdrid in (select prowid from poitemhdr Where POID = '" & Trim(strpRowID) & "') "  '' Query Added By Niraj 11 Mar 2015

            DataSet = CommonFxn.GetData(strQry)
            dtItemHdr = DataSet.Tables(0)
            dtItemDt = DataSet.Tables(1)
            dtTeamType = DataSet.Tables(2)
            dtItemDtl = DataSet.Tables(3)
            dtNominatedAlliances = dsNorAlliance.Tables(0)
            '==============================================================================================
            dtModLog = POFxn.CreateModLog

            'dtHdr.Rows(0).Item("IsDBKCorrect") = CheckIfDBKInfoIsComplete(strpRowID)

            '----- Audit Log --------------------------------------------------
            strAuditLog = "Created on " & Format(dtHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
            strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recAddUserName"))
            If dtHdr.Rows(0).Item("recAddDt") < dtHdr.Rows(0).Item("recDt") Then
                strAuditLog &= ", last modified on " & Format(dtHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recUserName"))
            End If
            '------------------------------------------------------------------

            intShipToCount = 0
            If Trim(dtHdr.Rows(0).Item("ShipTo")) = "" Then
                intShipToCount = Val(FrontObject.RetrieveInfo("AssoAddress", "AssoID = '" & Trim(dtHdr.Rows(0).Item("CustomerID")) & "' And AddrType < 30 And DefaultShipTo > 0", "Count(*)", True))
            End If

            If Not IsPostBack Then
                '----- Load Combo -------------------------------------------------
                If blnAdvancedMode Then
                    FrontObject.FillCompanyAsAssociated(AdvcboCompany, Trim(dtHdr.Rows(0).Item("MRTeam")), Trim(dtHdr.Rows(0).Item("CompanyID")))
                Else
                    FrontObject.FillCompanyAsAssociated(cboCompany, Trim(dtHdr.Rows(0).Item("MRTeam")), Trim(dtHdr.Rows(0).Item("CompanyID")))
                End If


                '' FrontObject.FillCompany(cboCompany)
                If blnShowCustomer Then
                    strQry = ""
                    If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~14")) = 1 Then
                        strQry = "ac.pRowID in (Select acr.AssoContactID From AssoContactRoles acr " & _
                            " Where acr.AssoID = ac.AssoID And acr.AssoContactID = ac.pRowID  And acr.RoleID = '01' " & _
                            " And acr.AssoDeptID " & IIf(Trim(dtHdr.Rows(0).Item("DeptID")) = "", " is null ", " = '" & dtHdr.Rows(0).Item("DeptID") & "'") & " ) "
                    End If
                    FrontObject.FillAssociateContact(IIf(blnAdvancedMode, AdvcboBuyer, cboBuyer), "01", dtHdr.Rows(0).Item("CustomerID"), "[Not Selected]", dtHdr.Rows(0).Item("BuyerID"), strQry)
                    If blnAgentCommission Then FrontObject.FillAssociateAlliances(cboAgent, "01", dtHdr.Rows(0).Item("CustomerID"), "[Not Selected]")
                    If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~17")) > 0 Then
                        FrontObject.FillCustomerDepartment(IIf(blnAdvancedMode, AdvcboDepartment, cboDepartment), dtHdr.Rows(0).Item("CustomerID"), "[Not Selected]", "", Not CommonFxn.User.IsAdmin)
                    Else
                        FrontObject.FillCustomerDepartment(IIf(blnAdvancedMode, AdvcboDepartment, cboDepartment), dtHdr.Rows(0).Item("CustomerID"), "[Not Selected]")
                    End If
                End If
                If blnShowVendor Then FrontObject.FillAssociateContact(IIf(blnAdvancedMode, AdvcboMerch, cboMerch), "02", dtHdr.Rows(0).Item("VendorID"), "[Not Selected]", dtHdr.Rows(0).Item("MerchID"))

                '' Season
                strQry = "" : If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~05")) < 1 Then strQry = "[Not Selected]"
                FrontObject.FillGenDef(IIf(blnAdvancedMode, AdvcboSeason, cboSeason), "005", "", "", strQry)

                FrontObject.FillGenDef(IIf(blnAdvancedMode, AdvcboPOLevel, cboPOLevel), "350", "", "", "[Not Selected]", "pGenRowID")
                FrontObject.FillGenDef(IIf(blnAdvancedMode, AdvcboProjectName, cboProjectName), "485", "", "", "[Not Selected]", "pGenRowID")
                FrontObject.FillGenDef(IIf(blnAdvancedMode, AdvcboPOCategory, cboPOCategory), "450", "", "", "[Not Selected]")
                FrontObject.FillGenDef(IIf(blnAdvancedMode, AdvcboCurrency, cboCurrency), "180", "MainDescr + Case Abbrv When '' Then '' Else ' ('+ Abbrv +')' End", "", "[Not Selected]")
                FrontObject.FillGenDef(cboPriceTerm, "165", "", "", "[Not Selected]")
                FrontObject.FillGenDef(cboPayTerm, "170", "", "", "[Not Selected]")
                FrontObject.FillGenDef(cboPurPayTerm, "170", "", "", "[Not Selected]")
                FrontObject.FillGenDef(cboContainer, "325", "", "", "[Custom]")
                FrontObject.FillGenDef(cboShipmentTerm, "160", "", "", "[Not Selected]")

                IsCurrencyForex = False
                If Val(strPOTypeID) <> 26 And Val(strPOTypeID) <> 76 Then
                    IsCurrencyForex = dtHdr.Rows(0).Item("CurrencyID") <> CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.ID)
                End If

                ' --- Load Ship To Combo -------------------------
                strQry = "AddrType < 30"
                If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~71")) > 0 Then strQry &= " And chrVal1 <> '' "
                If blnShowCustomer Then
                    FrontObject.FillAssociateAddress(cboShipAddress, "01", dtHdr.Rows(0).Item("CustomerID"), strQry, "[Not Selected]")
                Else
                    FrontObject.FillAssociateAddress(cboShipAddress, "91", dtHdr.Rows(0).Item("CompanyID"), strQry, "[Not Selected]")
                End If
                ' ------------------------------------------------

                ' --- Load Bill To Combo -------------------------
                strQry = "AddrType < 30"
                If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~72")) > 0 Then strQry &= " And chrVal1 = '' "
                If blnShowCustomer Then
                    FrontObject.FillAssociateAddress(cboBillAddress, "01", dtHdr.Rows(0).Item("CustomerID"), strQry, "[Not Selected]")
                Else
                    FrontObject.FillAssociateAddress(cboBillAddress, "91", dtHdr.Rows(0).Item("CompanyID"), strQry, "[Not Selected]")

                End If
                strQry = "AddrType = 23"
                FrontObject.FillAssociateAddress(cboWareHause, "01", dtHdr.Rows(0).Item("CustomerID"), strQry, "[Not Selected]")
                strQry = "ContType <= '30'"
                FrontObject.FillAssociateContact(cboNotify1, "01", dtHdr.Rows(0).Item("CustomerID"), "[Not Selected]", "", strQry)
                FrontObject.FillAssociateContact(cboNotify2, "01", dtHdr.Rows(0).Item("CustomerID"), "[Not Selected]", "", strQry)
                ' ------------------------------------------------

                'If blnShowCustomer Then
                '    FrontObject.FillAssociateAddress(cboShipAddress, "01", dtHdr.Rows(0).Item("CustomerID"), "AddrType < 30", "[Not Selected]")
                '    FrontObject.FillAssociateAddress(cboBillAddress, "01", dtHdr.Rows(0).Item("CustomerID"), "AddrType < 30", "[Not Selected]")
                'Else
                '    FrontObject.FillAssociateAddress(cboShipAddress, "91", dtHdr.Rows(0).Item("CompanyID"), "AddrType < 30", "[Not Selected]")
                '    FrontObject.FillAssociateAddress(cboBillAddress, "91", dtHdr.Rows(0).Item("CompanyID"), "AddrType < 30", "[Not Selected]")
                'End If

                If Val(strPOTypeID) > 50 Or (Val(strPOTypeID) < 20 And CommonFxn.GetValidationValue(79) < 1) Then
                    FrontObject.FillAssociateAddress(cboVendorBank, "02", dtHdr.Rows(0).Item("VendorID"), "AddrType = 35", "[Not Selected]")
                Else
                    FrontObject.FillAssociateAddress(cboVendorBank, "91", dtHdr.Rows(0).Item("CompanyID"), "AddrType = 35", "[Not Selected]")
                End If
                If Val(strPOTypeID) < 50 Then
                    FrontObject.FillAssociateAddress(cboForwarder, "01", dtHdr.Rows(0).Item("CustomerID"), "AddrType in ('39', '42')", "[Not Selected]")
                    FrontObject.FillAssociateAddress(cboCustomerBank, "01", dtHdr.Rows(0).Item("CustomerID"), "AddrType = 35", "[Not Selected]")
                Else
                    FrontObject.FillAssociateAddress(cboForwarder, "91", dtHdr.Rows(0).Item("CompanyID"), "AddrType in ('39', '42')", "[Not Selected]")
                    FrontObject.FillAssociateAddress(cboCustomerBank, "91", dtHdr.Rows(0).Item("CompanyID"), "AddrType = 35", "[Not Selected]")
                End If
                If blnAdvancedMode Then
                    FrontObject.FillDropDown(AdvcboOrderType, "Initial~0|Repeat~1|Promotional~2")
                Else
                    FrontObject.FillDropDown(cboOrderType, "Initial~0|Repeat~1|Promotional~2")
                End If

                FrontObject.FillDropDown(cboColorCode, "Red~0|Yellow~1|Green~2")
                '------------------------------------------------------------------
                '------------- Set Vendor Accept Status ---------------Added By Vivek----------------------------
                If blnVendorAcceptance Then
                    FrontObject.FillSysData(cboVendorAcceptStatus, "97", "", "MainDescr", "", "[Not Selected]")
                    FrontObject.FindDropDown(cboVendorAcceptStatus, dtHdr.Rows(0).Item("VendorAcceptStatus"))
                End If
                '------------- End Vendor Accept Status -------------------------------------------

                '----- Set Combo --------------------------------------------------

                FrontObject.FindDropDown(IIf(blnAdvancedMode, AdvcboCompany, cboCompany), dtHdr.Rows(0).Item("CompanyID"))
                If blnAgentCommission Then FrontObject.FindDropDown(cboAgent, dtHdr.Rows(0).Item("AgentID"))
                FrontObject.FindDropDown(IIf(blnAdvancedMode, AdvcboBuyer, cboBuyer), dtHdr.Rows(0).Item("BuyerID"))
                FrontObject.FindDropDown(IIf(blnAdvancedMode, AdvcboDepartment, cboDepartment), dtHdr.Rows(0).Item("DeptID"))
                FrontObject.FindDropDown(IIf(blnAdvancedMode, AdvcboMerch, cboMerch), dtHdr.Rows(0).Item("MerchID"))
                FrontObject.FindDropDown(IIf(blnAdvancedMode, AdvcboSeason, cboSeason), dtHdr.Rows(0).Item("SeasonID"))
                FrontObject.FindDropDown(cboContainer, dtHdr.Rows(0).Item("ContainerID"))
                FrontObject.FindDropDown(IIf(blnAdvancedMode, AdvcboPOLevel, cboPOLevel), dtHdr.Rows(0).Item("POLevelID"))
                FrontObject.FindDropDown(IIf(blnAdvancedMode, AdvcboProjectName, cboProjectName), dtHdr.Rows(0).Item("ProjectName"))
                FrontObject.FindDropDown(IIf(blnAdvancedMode, AdvcboPOCategory, cboPOCategory), dtHdr.Rows(0).Item("POCatgID"))
                FrontObject.FindDropDown(IIf(blnAdvancedMode, AdvcboCurrency, cboCurrency), dtHdr.Rows(0).Item("CurrencyID"))
                FrontObject.FindDropDown(cboPriceTerm, dtHdr.Rows(0).Item("PriceTermID"))
                FrontObject.FindDropDown(cboPayTerm, dtHdr.Rows(0).Item("PaymentID"))
                FrontObject.FindDropDown(cboPurPayTerm, dtHdr.Rows(0).Item("PurPaymentID"))
                FrontObject.FindDropDown(cboShipmentTerm, dtHdr.Rows(0).Item("ShipmentTerms"))
                HdShippchanged.Value = Trim(dtHdr.Rows(0).Item("ShipmentTerms")).ToString.Length
                FrontObject.FindDropDown(cboShipAddress, dtHdr.Rows(0).Item("ShipTo"))
                FrontObject.FindDropDown(cboBillAddress, dtHdr.Rows(0).Item("BillTo"))
                FrontObject.FindDropDown(cboVendorBank, dtHdr.Rows(0).Item("VendorBankID"))
                FrontObject.FindDropDown(cboCustomerBank, dtHdr.Rows(0).Item("CustomerBankID"))
                FrontObject.FindDropDown(cboForwarder, dtHdr.Rows(0).Item("ForwarderID"))
                If blnAdvancedMode Then
                    FrontObject.FindDropDown(AdvcboOrderType, dtHdr.Rows(0).Item("OrderType"))
                Else
                    FrontObject.FindDropDown(cboOrderType, dtHdr.Rows(0).Item("OrderType"))
                End If

                FrontObject.FindDropDown(cboColorCode, dtHdr.Rows(0).Item("ColorID"))
                FrontObject.FindDropDown(cboNotify1, dtHdr.Rows(0).Item("NotifyID1"))
                FrontObject.FindDropDown(cboNotify2, dtHdr.Rows(0).Item("NotifyID2"))
                FrontObject.FindDropDown(cboWareHause, dtHdr.Rows(0).Item("WareHouseID"))
            End If

            '----- Check Mode -------------------------------------------------
            CheckMode()
            '------------------------------------------------------------------
            If blnAdvancedMode Then
                AdvcboCompany.Visible = intMode > 0 And AdvcboCompany.Items.Count > 1 And (dtHdr.Rows(0).Item("IsShipped") + dtHdr.Rows(0).Item("IsInspected")) < 1
                AdvcboBuyer.Visible = intMode > 0 And AdvcboBuyer.Items.Count > 1
                AdvcboDepartment.Visible = blnShowCustomer And intMode > 0 And AdvcboDepartment.Items.Count > 1
                AdvcboMerch.Visible = intMode > 0 And AdvcboMerch.Items.Count > 1
                AdvcboSeason.Visible = intMode > 0 And AdvcboSeason.Items.Count > 1
                AdvcboCurrency.Visible = intMode > 0 And AdvcboCurrency.Items.Count > 1
            Else
                cboCompany.Visible = intMode > 0 And cboCompany.Items.Count > 1 And (dtHdr.Rows(0).Item("IsShipped") + dtHdr.Rows(0).Item("IsInspected")) < 1
                cboBuyer.Visible = intMode > 0 And cboBuyer.Items.Count > 1
                cboDepartment.Visible = blnShowCustomer And intMode > 0 And cboDepartment.Items.Count > 1
                cboMerch.Visible = intMode > 0 And cboMerch.Items.Count > 1
                cboSeason.Visible = intMode > 0 And cboSeason.Items.Count > 1
                cboCurrency.Visible = intMode > 0 And cboCurrency.Items.Count > 1
            End If



            cboPriceTerm.Visible = intMode > 0 And cboPriceTerm.Items.Count > 1
            cboPayTerm.Visible = intMode > 0 And cboPayTerm.Items.Count > 1 And blnEditpaymentTerms
            cboPurPayTerm.Visible = intMode > 0 And Val(strPOTypeID) = 41 And cboPurPayTerm.Items.Count > 1
            cboContainer.Visible = intMode > 0 And cboContainer.Items.Count > 1

            cboShipAddress.Visible = intMode > 0 And intShipToCount < 2 And cboShipAddress.Items.Count > 1
            cboBillAddress.Visible = intMode > 0 And cboBillAddress.Items.Count > 1
            cboVendorBank.Visible = intMode > 0 And cboVendorBank.Items.Count > 1
            cboCustomerBank.Visible = intMode > 0 And cboCustomerBank.Items.Count > 1
            cboForwarder.Visible = intMode > 0 And cboForwarder.Items.Count > 1
            cboShipmentTerm.Visible = intMode > 0 And cboShipmentTerm.Items.Count > 1
            If blnAdvancedMode Then
                AdvcboOrderType.Visible = intMode > 0 And AdvcboOrderType.Items.Count > 1
                AdvcboPOLevel.Visible = intMode > 0 And AdvcboPOLevel.Items.Count > 1
                AdvcboProjectName.Visible = intMode > 0 And AdvcboProjectName.Items.Count > 1
                AdvcboPOCategory.Visible = intMode > 0 And AdvcboPOCategory.Items.Count > 1
            Else
                cboOrderType.Visible = intMode > 0 And cboOrderType.Items.Count > 1
                cboPOLevel.Visible = intMode > 0 And cboPOLevel.Items.Count > 1
                cboProjectName.Visible = intMode > 0 And cboProjectName.Items.Count > 1
                cboPOCategory.Visible = intMode > 0 And cboPOCategory.Items.Count > 1
            End If

            cboNotify1.Visible = intMode > 0 And cboNotify1.Items.Count > 1
            cboNotify2.Visible = intMode > 0 And cboNotify2.Items.Count > 1
            cboColorCode.Visible = intMode > 0 And CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "012")
            '-----------------------------------------
            Return True
        End Function

        Private Sub CheckMode()
            Dim blnHold, blnApprove, blnClose, blnDelete, blnUpdate As Boolean
            Dim dr0() As DataRow

            ' --------------------------------------------------------------------------------
            blnApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020")
            blnHold = blnApprove : If Not blnHold Then blnHold = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "018")
            blnClose = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "024")
            blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")
            blnUpdate = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")
            blnPadding = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "033")
            blnEditpaymentTerms = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "046")
            ' --------------------------------------------------------------------------------

            If Val(dtHdr.Rows(0).Item("Status")) >= 50 Or dtHdr.Rows(0).Item("TeamMode") < 1 Then       ' 50 - Cancelled, 65 - Closed, 70 - Approved
                intMode = 0
            Else
                intMode = IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011"), 2, 0)
            End If

            ' ---- Set Header Level Buttons --------------------------------------------------
            btnSubmit.Visible = intMode > 0
            btnCopy.Visible = intMode > 0 '' And dtItemHdr.Rows.Count > 0

            btnDelete.Visible = blnDelete And dtHdr.Rows(0).Item("ShippedQty") = 0 And Val(dtHdr.Rows(0).Item("Status")) < 40
            btnCancel.Visible = blnApprove And dtHdr.Rows(0).Item("ShippedQty") = 0 _
                And (Val(dtHdr.Rows(0).Item("Status")) < 40 Or Val(dtHdr.Rows(0).Item("Status")) >= 70)

            btnClose.Visible = blnApprove _
                And (Val(dtHdr.Rows(0).Item("Status")) < 40 Or Val(dtHdr.Rows(0).Item("Status")) >= 70) _
                And (blnClose Or (dtHdr.Rows(0).Item("ShippedQty") > 0 And dtHdr.Rows(0).Item("TnAIncompleteCount") = 0))

            btnHold.Visible = blnHold And (Val(dtHdr.Rows(0).Item("Status")) < 20 Or Val(dtHdr.Rows(0).Item("Status")) >= 70)

            btnApprove.Visible = IsPOApprovalEnabled And blnApprove And Val(dtHdr.Rows(0).Item("Status")) <= 20 _
                And FrontObject.ComputeDataTable(dtItemHdr, "Sum(Qty)", "1=1") > 0

            btnRework.Visible = (blnHold And Val(dtHdr.Rows(0).Item("Status")) = 20) _
                Or (blnApprove And Val(dtHdr.Rows(0).Item("Status")) > 20)
            ' -------------------------------------------------------added by vijay----2015-06-02---------------------
            Dim intSaveEnd As Boolean = False
            intSaveEnd = (CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "071")) And blnAdvancedMode
            btnSavesend.Visible = intSaveEnd
            ' -------------------------------------------------------added by vijay----2015-06-02---------------------

            ' ---- Set Item Level Buttons ----------------------------------------------------

            ' Set Delete Button, if at least one item has 0 Shipped Qty
            dr0 = dtItemHdr.Select("ShippedQty = 0 AND Status < 40")
            btnSetDelete.Visible = intMode > 0 And blnDelete And dr0.Length > 0 And Val(dtHdr.Rows(0).Item("Status")) < 40

            ' Set Update Button, if at least one item has 0 Shipped Qty
            dr0 = dtItemHdr.Select("ShippedQty = 0 AND Status < 40")
            btnSetUpdate.Visible = intMode > 0 And blnUpdate And dr0.Length > 0 And Val(dtHdr.Rows(0).Item("Status")) < 40

            ' Set Cancel Button, if at least one item has 0 Shipped Qty
            dr0 = dtItemHdr.Select("ShippedQty = 0 And Status < 40")
            btnSetCancel.Visible = blnApprove And dr0.Length > 0 And (Val(dtHdr.Rows(0).Item("Status")) < 40 Or Val(dtHdr.Rows(0).Item("Status")) >= 70)

            ' Set Close Button, if at least one item has some qty shipped and all TnA done
            strQry = "Qty > 0 And Status < 40 "
            If Not blnClose Then strQry &= " And ShippedQty > 0 And TnAIncompleteCount = 0"
            dr0 = dtItemHdr.Select(strQry)
            btnSetClose.Visible = blnApprove And dr0.Length > 0 And (Val(dtHdr.Rows(0).Item("Status")) < 40 Or Val(dtHdr.Rows(0).Item("Status")) >= 70)

            ' Set Hold Button, if at least one item has its status as Open
            dr0 = dtItemHdr.Select("Status < 20")
            btnSetHold.Visible = blnHold And dr0.Length > 0 And (Val(dtHdr.Rows(0).Item("Status")) < 20 Or Val(dtHdr.Rows(0).Item("Status")) >= 70)

            ' Set Rework Button, if at least one item has its status as hold, cancel, or close
            dr0 = dtItemHdr.Select("Status >= 20")
            btnSetRework.Visible = blnApprove And dr0.Length > 0 And (Val(dtHdr.Rows(0).Item("Status")) < 20 Or Val(dtHdr.Rows(0).Item("Status")) >= 70)

            btnSetRework.Visible = (Val(dtHdr.Rows(0).Item("Status")) < 20 Or Val(dtHdr.Rows(0).Item("Status")) >= 70) _
                    And ( _
                            (blnHold And dtItemHdr.Select("Status = 20").Length > 0) _
                            Or (blnApprove And dtItemHdr.Select("Status > 20").Length > 0) _
                        )
            ' --------------------------------------------------------------------------------

        End Sub

        'Private Sub BuildDocMenu()
        '    Dim strValue As String
        '    Dim c1MenuItem As New C1MenuItem


        '    mnuPOOptions.Items.Clear()

        '    ' --- Save PO --------------------------------------
        '    If btnSubmit.Visible Then
        '        c1MenuItem = FrontObject.CreateC1MenuItem(0, "Update", "javascript:ClickServerSizeButton(" & Chr(34) & btnSubmit.ClientID & Chr(34) & ")", "..\sysImages\icon_Save.gif")
        '        mnuPOOptions.Items.Add(c1MenuItem)
        '    End If
        '    ' --------------------------------------------------
        '    ' --- Save and Generate POTNA --------------------------------------
        '    If btnSavesend.Visible Then
        '        c1MenuItem = FrontObject.CreateC1MenuItem(0, "Update & Send", "javascript:ClickServerSizeButton(" & Chr(34) & btnSavesend.ClientID & Chr(34) & ")", "..\sysImages\icon_Save.gif")
        '        mnuPOOptions.Items.Add(c1MenuItem)
        '    End If
        '    '------------------------------------------------------------------------
        '    ' --- Save PO As -----------------------------------
        '    If btnCopy.Visible Then
        '        c1MenuItem = FrontObject.CreateC1MenuItem(0, "Save As", "javascript:ClickServerSizeButton(" & Chr(34) & btnCopy.ClientID & Chr(34) & ")", "..\sysImages\icon_SaveAll.gif")
        '        mnuPOOptions.Items.Add(c1MenuItem)

        '    End If
        '    ' --------------------------------------------------

        '    ' --- Hold PO --------------------------------------
        '    If btnHold.Visible Then
        '        c1MenuItem = FrontObject.CreateC1MenuItem(0, "Hold", "javascript:ClickServerSizeButton(" & Chr(34) & btnHold.ClientID & Chr(34) & ")", FrontObject.PurchaseOrderStatus(20))
        '        mnuPOOptions.Items.Add(c1MenuItem)
        '    End If
        '    ' --------------------------------------------------

        '    ' --- Cancel PO ------------------------------------
        '    If btnCancel.Visible Then
        '        c1MenuItem = FrontObject.CreateC1MenuItem(0, " Cancel", "javascript:CancelPO(" & Chr(34) & btnCancel.ClientID & Chr(34) & ")", FrontObject.PurchaseOrderStatus(50))
        '        mnuPOOptions.Items.Add(c1MenuItem)
        '    End If
        '    ' --------------------------------------------------

        '    ' --- Close PO -------------------------------------
        '    If btnClose.Visible Then
        '        c1MenuItem = FrontObject.CreateC1MenuItem(0, " Close", "javascript:ClickServerSizeButton(" & Chr(34) & btnClose.ClientID & Chr(34) & ")", FrontObject.PurchaseOrderStatus(65))
        '        mnuPOOptions.Items.Add(c1MenuItem)
        '    End If
        '    ' --------------------------------------------------

        '    ' --- Delete PO ------------------------------------
        '    If btnDelete.Visible Then
        '        c1MenuItem = FrontObject.CreateC1MenuItem(0, " Delete", "javascript:ClickServerSizeButton(" & Chr(34) & btnDelete.ClientID & Chr(34) & ")", FrontObject.GetIcon(FrontCommon.IconInfoTypeEnum.CrossRed))
        '        mnuPOOptions.Items.Add(c1MenuItem)
        '    End If
        '    ' --------------------------------------------------

        '    ' --- Rework PO ------------------------------------
        '    If btnRework.Visible Then
        '        c1MenuItem = FrontObject.CreateC1MenuItem(0, " Rework", "javascript:ClickServerSizeButton(" & Chr(34) & btnRework.ClientID & Chr(34) & ")", FrontObject.GetIcon(FrontCommon.IconInfoTypeEnum.UndoIcon))
        '        mnuPOOptions.Items.Add(c1MenuItem)
        '    End If
        '    ' --------------------------------------------------

        '    ' --- Approve PO -----------------------------------
        '    If btnApprove.Visible Then
        '        c1MenuItem = FrontObject.CreateC1MenuItem(0, " Approve", "javascript:ClickServerSizeButton(" & Chr(34) & btnApprove.ClientID & Chr(34) & ")", FrontObject.PurchaseOrderStatus(70, , True))
        '        mnuPOOptions.Items.Add(c1MenuItem)
        '    End If
        '    ' --------------------------------------------------

        '    ' --- Tab View / Classic View ---------------------------
        '    If (CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~56") = 1) Then
        '        c1MenuItem = FrontObject.CreateC1MenuItem(0, IIf(IsTabView = 0, "Tab View", "Classic View"), "javascript:SetTabViewConfig(" & Chr(34) & "CalculationCommissionSetup" & Chr(34) & ",this,true);")
        '        mnuPOOptions.Items.Add(c1MenuItem)
        '    End If
        '    ' --------------------------------------------------

        '    ' === Print Sub Menu ================================================================
        '    'Condition for Print Enable or Not if not enable than it will be enable after Approved PO
        '    If IsPrintEnable OrElse Val(dtHdr.Rows(0).Item("Status")) >= 70 Then

        '        c1MenuItem = FrontObject.CreateC1MenuItem(0, " Print", "", "..\sysImages\Print.jpg")
        '        mnuPOOptions.Items.Add(c1MenuItem)
        '        mnuPOOptions.Items(mnuPOOptions.Items.Count - 1).DisplayVisible = Trim(strpRowID) <> "" And Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~14")) < 1
        '        ' --- Build Menu -----------------------------------
        '        strValue = CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "01")

        '        FrontObject.CreateChildC1MenuItem(c1MenuItem, Val(strPOTypeID) + 101, strValue, "javascript:PrintDocs('POSHEET','" & Trim(strpRowID) & IIf(Val(strPOTypeID) = 41, "|1", "") & "','" & IIf(Val(strPOTypeID) = 41, "", "PO") & "'," & IIf(Val(strPOTypeID) = 41, 0, 1) & ")")
        '        If blnSourceOne Then
        '            FrontObject.CreateChildC1MenuItem(c1MenuItem, Val(strPOTypeID) + 102, strValue & " (Detail)", "javascript:PrintDocs('POSHEETDTL_SONE','" & Trim(strpRowID) & "','PO',1)")
        '        Else
        '            FrontObject.CreateChildC1MenuItem(c1MenuItem, Val(strPOTypeID) + 102, strValue & " (Detail)", "javascript:PrintDocs('POSHEETDTL','" & Trim(strpRowID) & "','PO',1)")
        '        End If

        '        '---------------- Add a link for Print PO Sheet Detail - AC Brother on 11-Nov-2014 By Amit Tiwari Start -------------------------------
        '        If CommonFxn.GetOption("301015103") Then
        '            FrontObject.CreateChildC1MenuItem(c1MenuItem, Val(strPOTypeID) + 103, strValue & " - ACB", "javascript:PrintDocs('POSHEETDTL-ACB','" & Trim(strpRowID) & "','PO',1)")
        '        End If
        '        '---------------- End ------------------------------
        '        '---------------- Add a link for Print PO Sheet Detail - ACUBE on 07-May-2016 By Anoop Rai Start -------------------------------
        '        'If CommonFxn.GetOption("301015120") Then
        '        '    FrontObject.CreateChildC1MenuItem(c1MenuItem, Val(strPOTypeID) + 103, strValue & " - Acub", "javascript:PrintDocs('POSHEETDTLACUB-ACUB','" & Trim(strpRowID) & "','PO',1)")
        '        'End If
        '        '---------------- Add a link for Print PO Detail - SBMS on 11-Nov-2014 By Mohit -------------------------------
        '        If CommonFxn.GetOption("301015105") Then
        '            FrontObject.CreateChildC1MenuItem(c1MenuItem, Val(strPOTypeID) + 105, strValue & " Tracking Detail", "javascript:PrintDocs('POSHEETDTL_SBMS','" & Trim(strpRowID) & "','PO',1)")
        '        End If
        '        '---------------- End ------------------------------
        '        If Val(strPOTypeID) = 41 Then
        '            FrontObject.CreateChildC1MenuItem(c1MenuItem, Val(strPOTypeID) + 106, "Back Purchase Order", "javascript:PrintDocs('POSHEET','" & Trim(strpRowID) & "|2')")
        '        End If
        '        If Val(strPOTypeID) < 50 Then
        '            If blnPrintPI1 = False And blnPrintPI2 = False Then
        '                FrontObject.CreateChildC1MenuItem(c1MenuItem, Val(strPOTypeID) + 200, "Proforma Invoice", "javascript:PrintDocs('PISheet','" & Trim(strpRowID) & "','PO',1)")
        '            Else
        '                'FrontObject.CreateChildC1MenuItem(c1MenuItem, Val(strPOTypeID) + 200, "Proforma Invoice", "javascript:PrintDocs('PISheet_Buyer','" & Trim(strpRowID) & "','PO',1)")
        '                If blnPrintPI1 Then
        '                    FrontObject.CreateChildC1MenuItem(c1MenuItem, Val(strPOTypeID) + 200, "Proforma Invoice (Buyer)", "javascript:PrintDocs('PISheet_Buyer','" & Trim(strpRowID) & "','PO',1)")
        '                End If
        '                If blnPrintPI2 Then
        '                    FrontObject.CreateChildC1MenuItem(c1MenuItem, Val(strPOTypeID) + 200, "Proforma Invoice (Vendor)", "javascript:PrintDocs('PISheet_Vendor','" & Trim(strpRowID) & "','PO',1)")
        '                End If
        '            End If
        '            FrontObject.CreateChildC1MenuItem(c1MenuItem, Val(strPOTypeID) + 205, "Proforma Invoice (Detailed)", "javascript:PrintDocs('PISheetDtl','" & Trim(strpRowID) & "','PO',1)")
        '        ElseIf Val(strPOTypeID) > 50 Then
        '            FrontObject.CreateChildC1MenuItem(c1MenuItem, Val(strPOTypeID) + 205, "Purchase Contract", "javascript:PrintDocs('PurchaseContract','" & Trim(strpRowID) & "','PO',1)")
        '        End If

        '        '---------------- Add a link for Print Floor Plan - Acube Kraft on 07-May-2016 By Mohit -------------------------------
        '        If CommonFxn.GetOption("301015115") Then
        '            FrontObject.CreateChildC1MenuItem(c1MenuItem, Val(strPOTypeID) + 115, "Floor Plan", "javascript:PrintDocs('FloorPlan','" & Trim(strpRowID) & "','PO',1)")
        '        End If
        '        '---------------- End ------------------------------

        '        '---------------- Add a link for Customer PO Detail - Devgiri By anoop -------------------------------

        '        If CommonFxn.GetOption("301015130") Then
        '            FrontObject.CreateChildC1MenuItem(c1MenuItem, Val(strPOTypeID) + 103, strValue & " - Devgiri", "javascript:PrintDocs('POSHEETDEVGIRI','" & Trim(strpRowID) & "','PO',1)")
        '        End If

        '        '---------------- End ------------------------------
        '        'FrontObject.CreateChildC1MenuItem(c1MenuItem, Val(strPOTypeID) + 210, "Order Sheet", "javascript:PrintDocs('ORDERSHEET','" & Trim(strpRowID) & "','PO',1)")

        '        'Else

        '        '    If Val(dtHdr.Rows(0).Item("Status")) >= 70 Then
        '        '        c1MenuItem = FrontObject.CreateC1MenuItem(0, " Print", "", "..\sysImages\Print.jpg")
        '        '        mnuPOOptions.Items.Add(c1MenuItem)
        '        '        mnuPOOptions.Items(mnuPOOptions.Items.Count - 1).DisplayVisible = Trim(strpRowID) <> "" And Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~14")) < 1

        '        '        ' --- Build Menu -----------------------------------
        '        '        strValue = CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "01")

        '        '        FrontObject.CreateChildC1MenuItem(c1MenuItem, Val(strPOTypeID) + 101, strValue, "javascript:PrintDocs('POSHEET','" & Trim(strpRowID) & IIf(Val(strPOTypeID) = 41, "|1", "") & "','" & IIf(Val(strPOTypeID) = 41, "", "PO") & "'," & IIf(Val(strPOTypeID) = 41, 0, 1) & ")")
        '        '        If blnSourceOne Then
        '        '            FrontObject.CreateChildC1MenuItem(c1MenuItem, Val(strPOTypeID) + 102, strValue & " (Detail)", "javascript:PrintDocs('POSHEETDTL_SONE','" & Trim(strpRowID) & "','PO',1)")
        '        '        Else
        '        '            FrontObject.CreateChildC1MenuItem(c1MenuItem, Val(strPOTypeID) + 102, strValue & " (Detail)", "javascript:PrintDocs('POSHEETDTL','" & Trim(strpRowID) & "','PO',1)")
        '        '        End If
        '        '        '---------------- Add a link for Print PO Sheet Detail - AC Brother on 11-Nov-2014 By Amit Tiwari Start -------------------------------
        '        '        If CommonFxn.GetOption("301015103") Then
        '        '            FrontObject.CreateChildC1MenuItem(c1MenuItem, Val(strPOTypeID) + 103, strValue & " - ACB", "javascript:PrintDocs('POSHEETDTL-ACB','" & Trim(strpRowID) & "','PO',1)")
        '        '        End If
        '        '        '---------------- End ------------------------------
        '        '        If Val(strPOTypeID) = 41 Then
        '        '            FrontObject.CreateChildC1MenuItem(c1MenuItem, Val(strPOTypeID) + 106, "Back Purchase Order", "javascript:PrintDocs('POSHEET','" & Trim(strpRowID) & "|2')")
        '        '        End If
        '        '        If Val(strPOTypeID) < 50 Then
        '        '            FrontObject.CreateChildC1MenuItem(c1MenuItem, Val(strPOTypeID) + 200, "Proforma Invoice", "javascript:PrintDocs('PISheet','" & Trim(strpRowID) & "','PO',1)")
        '        '            FrontObject.CreateChildC1MenuItem(c1MenuItem, Val(strPOTypeID) + 205, "Proforma Invoice (Detailed)", "javascript:PrintDocs('PISheetDtl','" & Trim(strpRowID) & "','PO',1)")
        '        '        End If
        '        '        'FrontObject.CreateChildC1MenuItem(c1MenuItem, Val(strPOTypeID) + 210, "Order Sheet", "javascript:PrintDocs('ORDERSHEET','" & Trim(strpRowID) & "','PO',1)")

        '        '    End If

        '    End If
        '    ' --------------------------------------------------
        '    ' ===================================================================================            

        '    mnuPOOptions.ClickToOpen = CBool(CommonFxn.User.ScreenType)
        'End Sub
#End Region

#Region " Display Data "
        Public Sub DisplayTeamList()
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "POTeamList")
            '================= PO Team - Roles & Responsibilities =====================================================
            Response.Write("<table name='exHdrPOTeamList' id='exHdrPOTeamList' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='left' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "POTeamList" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgPOTeamList' id='exImgPOTeamList' />")
            Response.Write("&nbsp;<a id='Items' name='Items' class='questext Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "POTeamList" & Chr(34) & ")'>")
            Response.Write("Team - Roles & Responsibilities</a>")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='2' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("</td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver BorderLeftWhite'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "POTeamList" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr id='exPOTeamList' name='exPOTeamList' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderRightSilver'>")
            Response.Write("<table cellpadding='2' cellspacing='0' width='100%' border='0'>")
            DisplayTeam()
            Response.Write("</table>")
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr><td colspan='6' class='BorderTopSilver NinePX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '================= End - PO Team - Roles & Responsibilities ===============================================
        End Sub
        Private Sub DisplayTeam()
            Dim intLoop, intCell, intTeamCount As Integer
            Dim strValue, strValueID, strValueDs As String


            ' ---------------------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap width='1%' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "&nbsp;</td>")
            Response.Write("<td nowrap width='39%' align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
            Response.Write("<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "TEM" & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("TeamID")) & Chr(34) & ")'>")
            Response.Write("" & Trim(dtHdr.Rows(0).Item("Team")) & "</a>&nbsp;</td>")
            Response.Write("<td nowrap width='1%' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;M R&nbsp;</td>")
            Response.Write("<td nowrap width='29%' align='left' valign='middle' class='BorderRight BorderBottom questext2 Bold'>")
            Response.Write("" & Trim(dtHdr.Rows(0).Item("MR")) & "&nbsp;</td>")
            Response.Write("<td nowrap width='1%' align='left' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")) & "&nbsp;</td>")
            Response.Write("<td nowrap width='29%' align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
            Response.Write("" & Trim(dtHdr.Rows(0).Item("TeamCoOrdinator")) & "&nbsp;</td>")
            Response.Write("</tr>")
            ' ---------------------------------------------------------------------------

            intCell = 0 ' Priviledge
            For intLoop = 0 To dtTeamType.Rows.Count - 1

                strValueDs = "" : strValue = Trim(dtTeamType.Rows(intLoop).Item("MainID"))
                Try
                    strValueID = Trim(dtHdr.Rows(0).Item("TeamID" & strValue))
                Catch ex As Exception
                    strValueID = ""
                End Try

                If dtHdr.Rows(0).Item("TnACount") < 1 Then
                    If dtTeamType.Rows(intLoop).Item("IsApplicable") > 0 Then
                        strValueDs = FrontObject.FillHTMLComboSubTeam("cboTeam" & strValue, "'" & strValue & "'", intTeamCount, Trim(strValueID), intMode > 0, "", dtHdr.Rows(0).Item("TeamID"), "", "", "[Not Selected]", "sh.recEnable=1", "100%")
                        If intTeamCount < 2 Then strValueDs = ""
                    End If
                ElseIf Trim(strValueID) <> "" Then
                    strValueDs = "&nbsp;" & FrontObject.RetrieveInfo("SubTeamHeader", "pRowID = '" & Trim(strValueID) & "'", "UserName") & "&nbsp;"
                End If

                If Trim(strValueDs) <> "" Then
                    If intCell Mod 3 = 0 Then Response.Write("<tr>")
                    Response.Write("<td nowrap width='1%' align='left' valign='middle' class='BorderRight BorderBottom questext2'>")
                    Response.Write("&nbsp;" & Trim(dtTeamType.Rows(intLoop).Item("MainDescr")) & "&nbsp;")
                    Response.Write("</td>")
                    Response.Write("<td nowrap width='29%' align='left' valign='middle' class='BorderRight BorderBottom questext2'>")

                    Response.Write("" & Trim(strValueDs) & "")
                    Response.Write("</td>")
                    If intCell Mod 3 = 2 Then Response.Write("</tr>")
                    intCell += 1
                End If
            Next
        End Sub

        Public Sub DisplayRemarks()
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "PORemarks")
            Response.Write("<table name='exHdrPORemarks' id='exHdrPORemarks' " _
                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "PORemarks" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgPORemarks' id='exImgPORemarks' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='4' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='Items' name='Items' class='questext Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "PORemarks" & Chr(34) & ")'>")
            Response.Write("Remarks</a></td>")




            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver BorderLeftWhite BorderRightSilver'>")
            If intMode <> 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='javascript:ClickServerSizeButton(" & Chr(34) & btnSubmit.ClientID & Chr(34) & ")'/>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr id='exPORemarks' name='exPORemarks' " _
                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' style='padding-right:6px;' class='BorderLeftSilver BorderRightSilver silver'>")
            Response.Write("<textarea id='txtPORemarks' name='txtPORemarks' TabIndex='189' rows='5' class='inputNoBorder questext2' style='width:100%' onblur='javascript:CheckTextAreaLength(this,2000)' " & IIf(intMode > 0, "", " readOnly ") & ">" & Replace(dtHdr.Rows(0).Item("PORemarks"), "'", "&#039;") & "</textarea>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SetPOItemVisibility(ByVal strPOItemHdrID As String, ByVal intHotStatus As Int16) As Int16
            POFxn = New POClass(HttpContext.Current.Session("CommonFxn"))
            Return POFxn.SetPOItemVisibility(strPOItemHdrID, intHotStatus)
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetContainerTEU(ByVal str0ContainerID As String) As String
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            GetContainerTEU = Format(Val(FrontObject.RetrieveInfo("GenMst", "GenID = '325' And pGenRowID = '" & str0ContainerID & "'", "numVal3")), "##,##0.##")
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function ComputeCBMnWeight(ByVal strPOID As String, ByVal intPullFromItem As Int16) As String
            Dim strQuery As String
            Dim dsTemp As DataSet

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            POFxn = New POClass(CommonFxn)

            ' --- Update CBM & Weight ---------------------------------------------
            If intPullFromItem > 0 Then
                POFxn.ComputePO_CBM_Weight(strPOID, True, False)
                'strQuery = " Update POItemHdr SET " & _
                '    "   CBM = (CASE WHEN im.CBM > 0 Then im.CBM ELSE POItem.CBM END), " & _
                '    "   Weight = (CASE WHEN im.Weight > 0 Then im.Weight ELSE POItem.Weight END) " & _
                '    " FROM POItemHdr POItem " & _
                '    " INNER JOIN ItemMst im on im.pRowID = POItem.ItemID " & _
                '    " Where POID = '" & Trim(strPOID) & "' "
                'CommonFxn.ExecuteQuery(strQuery)
            End If
            ' ---------------------------------------------------------------------

            ' --- Get Carton Dimensions -------------------------------------------
            strQuery = " Select ISNULL(SUM(itemHdr.CBM*itemHdr.Qty),0) As CBM, " & _
                " ISNULL(SUM(itemHdr.Weight*itemHdr.Qty),0) as Weight, " & _
                " (Select Top 1 ISNULL(WeightUnit,0) " & _
                "   From POItemHdr Where POID = itemHdr.POID " & _
                "   Order by pRowID Desc) as WeightUnit " & _
                " From POItemHdr itemHdr " & _
                " Where POID = '" & Trim(strPOID) & "'  and itemHdr.Status !='50' " & _
                " Group by itemHdr.POID "
            ' ---------------------------------------------------------------------

            dsTemp = CommonFxn.GetData(strQuery)
            If dsTemp.Tables(0).Rows.Count < 1 Then
                Return "0|0|0"
            Else
                Return Format(dsTemp.Tables(0).Rows(0).Item("CBM"), "0.###") & "|" & Format(dsTemp.Tables(0).Rows(0).Item("Weight"), "0.###") & "|" & Format(dsTemp.Tables(0).Rows(0).Item("WeightUnit"), "0")
            End If

            ' ---------------------------------------------------------------------
        End Function

        Public Sub DisplayPOCalculation()

            If Not IsPOCalculationEnabled Then Exit Sub

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "POValues")
            ' == Put Table Title ======================================================================================
            Response.Write("<table name='exHdrPOValues' id='exHdrPOValues' " _
                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")

            Response.Write("<tr class='silver' height='20'>")
            Response.Write("<td nowrap width='1%' align='left' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "POValues" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgPOValues' id='exImgPOValues' />")
            Response.Write("</td>")
            Response.Write("<td nowrap width='15%' colspan='2' align='left' valign='middle' class='BorderTopSilver questext2 Bold SmallCap'>")
            Response.Write("&nbsp;<a id='POValues' class='questext Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "POValues" & Chr(34) & ")'>")
            Response.Write("PO Calculations&nbsp;</td>")
            Response.Write("<td id='exPOValuesInfo' name='exPOValuesInfo' " _
                & " nowrap width='80%' align='center' valign='middle' class='BorderTopSilver ErrorMessage Bold'>")
            Response.Write("&nbsp;</td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            If intMode <> 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='javascript:ClickServerSizeButton(" & Chr(34) & btnSubmit.ClientID & Chr(34) & ")'/>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "POValues" & Chr(34) & ")' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")
            ' =========================================================================================================

            Response.Write("<tr id='exPOValues' name='exPOValues' " _
                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' nowrap width=1%' valign='top' class='BorderLeftSilver BorderTopSilver BorderRightSilver'>")

            Response.Write("<table cellspacing='0' cellpadding='2' width='" & (150 + 120 + IIf(Val(strPOTypeID) > 20, 150, 0) + 170 + IIf(IsCurrencyForex, 170, 0)) & "px' border='0' align='center'>	")
            ' -- Currency & Conversion Rate -----------------------------
            Response.Write("<tr>")
            Response.Write("<td rowspan='2' colspan='3' width='150px' valign='middle' align='center' nowrap class='silver BorderLeftSilver BorderBottom'>")
            Response.Write("<a id='POValues' class='questext Bold SmallCaps' href='#Top'>PO Calculations</a>")

            Response.Write("</td>")
            Response.Write("<td width='120px' valign='middle' align='center' nowrap class='silver BorderLeftSilver BorderBottom questext2 Bold'>Value in</td>")
            'If IsInvoiceCurrencyForex Then
            '    Response.Write("<td width='150px' valign='middle' align='center' nowrap class='silver BorderLeftSilver BorderBottom questext2 Bold'>Value in " & CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.Name) & "</td>")
            'End If
            If Val(strPOTypeID) = 26 Or Val(strPOTypeID) = 76 Then
                Response.Write("<td colspan='6' valign='middle' align='right' nowrap class='silver questext2 Bold'>")
                Response.Write("<a class='AncHomePage XXSmall' href='#Top'>Top</a>")
                Response.Write("&nbsp;</td>")
            Else
                Response.Write("<td colspan='3' width='170px' valign='middle' align='center' nowrap class='silver BorderLeftSilver BorderRightSilver BorderBottomWhite questext2 Bold'>PO Calculations</td>")
                If Val(strPOTypeID) > 20 Then Response.Write("<td colspan='3' width='170px' valign='middle' align='center' nowrap class='silver BorderRightSilver BorderBottomWhite questext2 Bold'>FOB Calculations</td>")
                Response.Write("<td colspan='2' valign='middle' align='center' nowrap class='silver BorderRightSilver BorderBottomWhite questext2 Bold'>Use For</td>")
            End If
            Response.Write("</tr>")

            ' -- Column Heading -----------------------------------------
            Response.Write("<tr>")
            Response.Write("<td id='tdCurrencyDs' name='tdCurrencyDs' width='120px' valign='middle' align='center' nowrap class='silver BorderLeftSilver BorderBottom questext2'>")
            Response.Write(dtHdr.Rows(0)("Currency"))

            Response.Write("</td>")
            'If IsInvoiceCurrencyForex Then
            '    Response.Write("<td nowrap width='150px' valign='middle' align='center' class='silver BorderLeftSilver BorderBottom questext2'>")
            '    Response.Write("Conv. Rate:&nbsp;<input type='text' id='txtConRateINR' name='txtConRateINR' value='" & Format(dtHdr.Rows(0).Item("ConRateINR"), "0.00##") & "' " & IIf(intMode > 0, " onchange='CalcValue()' ", "readonly") & " class='InputBorder questext2 silver' style='width:60px;text-align:right' />")
            '    Response.Write("</td>")
            'End If
            If Val(strPOTypeID) = 26 Or Val(strPOTypeID) = 76 Then
                Response.Write("<td colspan='6' valign='middle' align='right' nowrap class='silver BorderRightSilver questext2 Bold'>")
                'Response.Write("<input type='button' name='btnInvoiceTaxDetails_AddRow' id='btnInvoiceTaxDetails_AddRow' onclick='InvoiceTaxDetails_HelpSelected()' style='width:0px;height:0px;visibility:hidden' />")
                'Response.Write("<input type='hidden' name='hdInvoiceTaxDetails_AddRowDs' id='hdInvoiceTaxDetails_AddRowDs' />")
                'Response.Write("<input type='hidden' name='hdInvoiceTaxDetails_AddRowID' id='hdInvoiceTaxDetails_AddRowID' />")
                'Response.Write("<input type='hidden' name='hdInvoiceTaxDetails_Save' id='hdInvoiceTaxDetails_Save' />")
                'If intMode > 0 Then Response.Write("<input type='button' id='btnAddComponent' name='btnAddComponent' value='Add Charge Components' onclick='javascript:InvoiceTaxDetails_OpenTaxComponentHelp()' class='InputButtonBorder XXSmall' style='WIDTH: 160px; HEIGHT: 20px' />")
                Response.Write("&nbsp;</td>")
            Else
                Response.Write("<td width='70px' valign='middle' align='center' nowrap class='silver BorderLeftSilver BorderBottom questext2 Bold'>No Effect</td>")
                Response.Write("<td width='50px' valign='middle' align='center' nowrap class='silver BorderLeftWhite BorderBottom questext2 Bold'>Add</td>")
                Response.Write("<td width='50px' valign='middle' align='center' nowrap class='silver BorderLeftWhite BorderRightSilver BorderBottom questext2 Bold'>Less</td>")
                If Val(strPOTypeID) > 20 Then
                    Response.Write("<td width='70px' valign='middle' align='center' nowrap class='silver BorderBottom questext2 Bold'>No Effect</td>")
                    Response.Write("<td width='50px' valign='middle' align='center' nowrap class='silver BorderLeftWhite BorderBottom questext2 Bold'>Add</td>")
                    Response.Write("<td width='50px' valign='middle' align='center' nowrap class='silver BorderLeftWhite BorderRightSilver BorderBottom questext2 Bold'>Less</td>")
                End If
                Response.Write("<td valign='middle' align='center' nowrap class='silver BorderBottom questext2 Bold'>")
                Response.Write("<input type='hidden' id='hdPOValueForMIS' name='hdPOValueForMIS' value='" & dtHdr.Rows(0).Item("POValueForMIS") & "' >")
                Response.Write("<input type='hidden' id='ProductionCapacity' name='ProductionCapacity' value='' >")
                Response.Write("MIS</td>")
                Response.Write("<td valign='middle' align='center' nowrap class='silver BorderLeftWhite BorderRightSilver BorderBottom questext2 Bold'>")
                Response.Write("<input type='hidden' id='hdPOValueForCommissionNote' name='hdPOValueForCommissionNote' value='" & dtHdr.Rows(0).Item("POValueForCommissionNote") & "' >")
                Response.Write("Commission</td>")
            End If
            Response.Write("</tr>")

            ' -- Values -------------------------------------------------
            If Val(strPOTypeID) = 26 Or Val(strPOTypeID) = 76 Then
                Response.Write("<tr>")
                Response.Write("<td valign='top' colspan='10' style='width: 99%' valign='top' class='BorderLeftSilver BorderRightSilver BorderBottom'>")
                'Response.Write("<table id='InvoiceTaxDetails_Table' name='InvoiceTaxDetails_Table' borderColor='silver' cellspacing='0' cellpadding='2' width='100%' border='0' ></table>")
                Response.Write("</td>")
                Response.Write("</tr>")
            Else
                DisplayPOCalculationValueRow("Goods Value", "GoodsValue", True, 1)
                DisplayPOCalculationValueRow("Freight", "Freight", False, 0)
                DisplayPOCalculationValueRow("Insurance", "Insurance", False, 0)
                DisplayPOCalculationValueRow("Duty", "Duty", False, 0)
                DisplayPOCalculationValueRow("Forwarding", "Forwarding", False, 0)
                DisplayPOCalculationValueRow("Commission", "Commission", False, 0)
                DisplayPOCalculationValueRow("Discount", "Discount", False, 0)
                DisplayPOCalculationValueRow("Other Deductions", "OtherDdn", False, 0)
                DisplayPOCalculationValueRow("Handling Charges", "HandlingCharges", False, 0)
                DisplayPOCalculationValueRow("Advance Payment", "AdditionalCharges", False, 0)
                DisplayPOCalculationValueRow("PO Value", "POValue", True, 1)
                If Val(strPOTypeID) > 20 Then DisplayPOCalculationValueRow("FOB Value", "FOBValue", True, 11)
            End If

            ' -------------------------------------------------------------------
            Response.Write("</table>")
            If blnAdvance Then
                Response.Write("<br />")
                DisplayAdvancePayment("AdvancePayment", "Advance Payment")
            End If
            Response.Write("</td></tr>")
            Response.Write("<tr><td colspan='6' class='FourPX BorderTopSilver'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub


#End Region

#Region " Display PO Calculations "

        Public Sub DisplayPOCalculationValueRow(ByVal strCaption As String, ByVal strField As String, ByVal blnReadOnly As Boolean, ByVal intLevel As Int16)

            Response.Write("<tr " & IIf(intLevel > 0, "class='yellow'", "") & ">")
            ' -- Caption ------------------------------------------------
            If intLevel < 1 Then
                Response.Write("<td width='2%' valign='bottom' nowrap class='BorderLeftSilver BorderBottom '>&nbsp;</td>")
                Response.Write("<td nowrap colspan='2' width='140px' valign='middle' nowrap class='BorderBottom '>")
            Else
                Response.Write("<td nowrap colspan='3' width='150px' valign='middle' nowrap class='BorderLeftSilver BorderBottom questext2 Bold'>")
            End If
            Response.Write("&nbsp;" & strCaption & "&nbsp;</td>")
            ' -----------------------------------------------------------

            ' -- Value in Forex Currency --------------------------------
            Response.Write("<td width='120px' nowrap valign='bottom' class='BorderLeftSilver BorderBottom '>")
            Response.Write("<input type='text' id='txtv" & strField & "' name='txtv" & strField & "' " _
                & " value='" & Format(dtHdr.Rows(0).Item("v" & strField & ""), "#0.00") & "' " _
                & " " & IIf(blnReadOnly Or intMode < 1, "readonly", " onchange='CalcDiffValues(0, " & Chr(34) & strField & Chr(34) & ")' ") & " " _
                & " class='InputNoBorder questext2" & IIf(intLevel > 0, " yellow Bold", "") & "' " _
                & " style='width:100%;text-align:right' />")
            Response.Write("</td>")
            ' -----------------------------------------------------------

            '' -- Value in Local Currency --------------------------------
            'If IsInvoiceCurrencyForex Then
            '    Response.Write("<td width='150px' nowrap valign='bottom' class='BorderLeftSilver BorderBottom '>")
            '    Response.Write("<input type='text' id='txtv" & strField & "INR' name='txtv" & strField & "INR' " _
            '        & " value='" & Format(dtHdr.Rows(0).Item("v" & strField & "INR"), "#0.00") & "' " _
            '        & " " & IIf(blnReadOnly Or intMode < 1, "readonly", " onchange='CalcDiffValues(1, " & Chr(34) & strField & Chr(34) & ")' ") & " " _
            '        & " class='InputNoBorder questext2" & IIf(intLevel > 0, " yellow Bold", "") & "' " _
            '        & " style='width:100%;text-align:right' />")
            '    Response.Write("</td>")
            'End If
            '' -----------------------------------------------------------

            ' -- PO Calculations -----------------------------------
            If intLevel > 10 Then       ' FOB
                Response.Write("<td width='70px' nowrap valign='bottom' align='center' class='BorderLeftSilver BorderTopSilver BorderBottom '>")
                'Response.Write("&nbsp;<a class='questext bold' " & IIf(intMode > 0, " href='javascript:SetDBKFields(!document.Form1.chkDBKApplicable.checked)' ", "") & ">DBK</a>&nbsp;")
                'Response.Write("<input type='checkbox' id='chkDBKApplicable' name='chkDBKApplicable' value='1' " & IIf(dtHdr.Rows(0).Item("DBKApplicable") > 0, " checked ", "") & " " & IIf(intMode > 0, " onclick='SetDBKFields(document.Form1.chkDBKApplicable.checked)' ", " disabled ") & " />")
                Response.Write("</td>")

                Response.Write("<td colspan='2' width='100px' nowrap valign='bottom' align='center' class='BorderLeft BorderRight BorderTopSilver BorderBottom '>")
                'Response.Write("<input type='text' id='txtDBKAmount' name='txtDBKAmount' " _
                '    & " value='" & Format(dtHdr.Rows(0).Item("DBKAmount"), "##,##0.00") & "' " _
                '    & " readonly class='InputNoBorder questions yellow Bold' " _
                '    & " style='width:100%;text-align:right;" & IIf(dtHdr.Rows(0).Item("IsDBKCorrect") > 0, "", "color:red;") & "" & IIf(dtHdr.Rows(0).Item("DBKApplicable") > 0, "", "visibility:hidden;") & "' />")
                Response.Write("</td>")
            Else
                Response.Write("<td width='70px' nowrap valign='bottom' align='center' class='BorderLeftSilver BorderBottom '>")
                If intLevel < 1 Then
                    Response.Write("<input type=radio id='rdPO" & strField & "' name='rdPO" & strField & "' value='0' " & IIf(dtHdr.Rows(0).Item("PO" & strField & "") = 0, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & "  onclick='javascript:POCalculations_SetRadioValue(this.value, document.Form1.hdPO" & strField & ", 1)' />")
                    Response.Write("<input type='hidden' id='hdPO" & strField & "' name='hdPO" & strField & "' value='" & dtHdr.Rows(0).Item("PO" & strField & "") & "' >")
                Else : Response.Write("&nbsp;")
                End If
                Response.Write("</td>")

                Response.Write("<td width='50px' nowrap valign='bottom' align='center' class='BorderLeft BorderBottom '>")
                If intLevel < 1 Then
                    Response.Write("<input type=radio id='rdPO" & strField & "' name='rdPO" & strField & "' value='1' " & IIf(dtHdr.Rows(0).Item("PO" & strField & "") = 1, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & "  onclick='javascript:POCalculations_SetRadioValue(this.value, document.Form1.hdPO" & strField & ", 1)' />")
                Else : Response.Write("&nbsp;")
                End If
                Response.Write("</td>")

                Response.Write("<td width='50px' nowrap valign='bottom' align='center' class='BorderLeft BorderRightSilver BorderBottom '>")
                If intLevel < 1 Then
                    Response.Write("<input type=radio id='rdPO" & strField & "' name='rdPO" & strField & "' value='2' " & IIf(dtHdr.Rows(0).Item("PO" & strField & "") = 2, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & "  onclick='javascript:POCalculations_SetRadioValue(this.value, document.Form1.hdPO" & strField & ", 1)' />")
                Else : Response.Write("&nbsp;")
                End If
                Response.Write("</td>")
            End If
            ' -----------------------------------------------------------

            ' -- FOB Calculations ---------------------------------------
            If Val(strPOTypeID) > 20 Then
                If intLevel > 10 Then       ' FOB
                    Response.Write("<td colspan='3' width='170px' nowrap valign='bottom' align='left' class='BorderTopSilver BorderRightSilver BorderBottom '>")
                    'Response.Write("&nbsp;<a class='AncHomePage' id='ancCalcDBK' href='javascript:CalcDBK()' " & IIf(dtHdr.Rows(0).Item("DBKApplicable") > 0, "", "style='visibility:hidden'") & ">")
                    'Response.Write("DBK Computation...</a>&nbsp;")
                    Response.Write("&nbsp;</td>")
                Else
                    Response.Write("<td width='70px' nowrap valign='bottom' align='center' class='BorderBottom '>")
                    If intLevel < 1 Then
                        Response.Write("<input type=radio id='rdFOB" & strField & "' name='rdFOB" & strField & "' value='0' " & IIf(dtHdr.Rows(0).Item("FOB" & strField & "") = 0, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & "  onclick='javascript:POCalculations_SetRadioValue(this.value, document.Form1.hdFOB" & strField & ", 2)' />")
                        Response.Write("<input type='hidden' id='hdFOB" & strField & "' name='hdFOB" & strField & "' value='" & dtHdr.Rows(0).Item("FOB" & strField & "") & "' >")
                    Else : Response.Write("&nbsp;")
                    End If
                    Response.Write("</td>")

                    Response.Write("<td width='50px' nowrap valign='bottom' align='center' class='BorderLeft BorderBottom '>")
                    If intLevel < 1 Then
                        Response.Write("<input type=radio id='rdFOB" & strField & "' name='rdFOB" & strField & "' value='1' " & IIf(dtHdr.Rows(0).Item("FOB" & strField & "") = 1, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & "  onclick='javascript:POCalculations_SetRadioValue(this.value, document.Form1.hdFOB" & strField & ", 2)' />")
                    Else : Response.Write("&nbsp;")
                    End If
                    Response.Write("</td>")

                    Response.Write("<td width='50px' nowrap valign='bottom' align='center' class='BorderLeft BorderRightSilver BorderBottom '>")
                    If intLevel < 1 Then
                        Response.Write("<input type=radio id='rdFOB" & strField & "' name='rdFOB" & strField & "' value='2' " & IIf(dtHdr.Rows(0).Item("FOB" & strField & "") = 2, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & "  onclick='javascript:POCalculations_SetRadioValue(this.value, document.Form1.hdFOB" & strField & ", 2)' />")
                    Else : Response.Write("&nbsp;")
                    End If
                    Response.Write("</td>")
                End If
            End If
            ' -----------------------------------------------------------
            '' sField = "GoodsValue"
            ' -- Value to USE -------------------------------------------
            Dim intValue2Use As Int16
            intValue2Use = IIf(Mid(LCase(strField), 1, 2) = "po", 1, 0)

            Response.Write("<td nowrap valign='bottom' align='center' class='BorderBottom '>")
            If intLevel > 0 And InStr("__goo__pov__", "_" & Mid(LCase(strField), 1, 3) & "_") > 0 Then
                Response.Write("<input type=radio id='rdPOValueForMIS' name='rdPOValueForMIS' value='" & intValue2Use & "' " & _
                    " " & IIf(dtHdr.Rows(0).Item("POValueForMIS") = intValue2Use, " checked ", "") & " " & _
                    " " & IIf(intMode > 0, "", " disabled ") & " " & _
                    " onclick='javascript:POCalculations_SetRadioValue(this.value, document.Form1.hdPOValueForMIS, " & intValue2Use & ")' />")
            Else : Response.Write("&nbsp;")
            End If
            Response.Write("</td>")

            Response.Write("<td nowrap valign='bottom' align='center' class='BorderLeft BorderRightSilver BorderBottom '>")
            If intLevel > 0 And InStr("__goo__pov__", "_" & Mid(LCase(strField), 1, 3) & "_") > 0 Then
                Response.Write("<input type=radio id='rdPOValueForCommissionNote' name='rdPOValueForCommissionNote' value='" & intValue2Use & "' " & _
                    " " & IIf(dtHdr.Rows(0).Item("POValueForCommissionNote") = intValue2Use, " checked ", "") & " " & _
                    " " & IIf(intMode > 0, "", " disabled ") & " " & _
                    " onclick='javascript:POCalculations_SetRadioValue(this.value, document.Form1.hdPOValueForCommissionNote, " & intValue2Use & ")' />")
            Else : Response.Write("&nbsp;")
            End If
            Response.Write("</td>")
            ' -----------------------------------------------------------
            Response.Write(" </tr>")
        End Sub

        Public Sub DisplayPOClaimValueRow()
            If Not IsPOClaimEnabled Then Exit Sub
            Dim strAnchorString As String

            ' == Put Table Title ======================================================================================
            Response.Write("<table id='exHdrClaim' name='exHdrClaim' cellspacing='0' cellpadding='0' width='100%' border='0'>")

            Response.Write("<tr class='silver' height='20'>")
            Response.Write("<td nowrap  width='1%'  valign='middle' nowrap class='BorderLeftSilver questext2 Bold'>")
            Response.Write("&nbsp;Claim Committed : &nbsp;</td>")
            Response.Write("<td nowrap  width='1%' valign='middle' align='left' nowrap class='BorderLeftSilver BorderRightSilver questext2 Bold'>")

            strAnchorString = "onclick='javascript:CallForm(" & Chr(34) & "CLMNAV" & Chr(34) & ", " & Chr(34) & Trim(strpRowID) & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ")'"
            Response.Write("<input type='text' id='txtDtlClaimSettledAmount' name='txtDtlClaimSettledAmount' " _
               & " value='" & IIf(dtHdr.Rows(0).Item("ClaimAdjusted") > 0, Format(dtHdr.Rows(0).Item("ClaimAdjusted"), "##,###"), "") & "' " _
               & " readOnly class='InputNoBorder questext2' " _
               & " style='width:100px;text-align:right;background-color: transparent;" & IIf(dtHdr.Rows(0).Item("ClaimAdjusted") > 0, "cursor:pointer", "") & "' " _
               & " " & IIf(dtHdr.Rows(0).Item("ClaimAdjusted") > 0 AndAlso (Not btnRework.Visible), strAnchorString, "") & " />")
            Response.Write("&nbsp;</td>")

            Response.Write("<td nowrap width='98%' align='left' valign='top'  class='BorderRight questext2'>")
            If Not btnRework.Visible Then Response.Write("<img style='cursor: pointer; alt='Commit Claims' " _
                & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/add.gif' " _
                & " name='imgClaimSettleAdd' id='imgClaimSettleAdd' onclick='javascript:SelectClaimSettle_Help(" & Chr(34) & Trim(strpRowID) & Chr(34) & ")' />")

            Response.Write("&nbsp;&nbsp;</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='9' class='FourPX BorderTopSilver'>&nbsp;</td></tr>")
        End Sub


        <Ajax.AjaxMethod()> _
        Public Function FormatPOAmount(ByVal dblAmount As Double, ByVal intDecimal As Int16) As String
            Return Format(dblAmount, "##,##0" & IIf(intDecimal > 0, "." & Replace(Space(intDecimal), " ", "0"), ""))
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetCurrencyConversionRate(ByVal strCurrencyID As String) As String
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            Return CommonFxn.GetCurrencyConversionRate(strCurrencyID)
        End Function
#End Region

#Region " Save Data "
        Private Sub btnSubmit_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSubmit.ServerClick

            SaveAgentCommissionMaster()
        End Sub

        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
        Private Function ServerSideValidation(ByVal strPOID As String) As Boolean

            If Not blnAdvancedMode Then
                If CommonFxn.CodeGenerationLogic.IsFeedable(IIf(Val(strPOTypeID) < 50, "21", "31")) And Trim(strPOID) <> "" Then
                    strQry = " Select pRowID From POHdr " & _
                        " Where CustomerID = '" & dtHdr.Rows(0).Item("CustomerID") & "' " & _
                        "       And DeptID " & IIf(Trim(dtHdr.Rows(0).Item("DeptID")) = "", "is null", "='" & dtHdr.Rows(0).Item("DeptID") & "'") & " " & _
                        "       And CompanyID " & IIf(Trim(dtHdr.Rows(0).Item("CompanyID")) = "", "is null", "='" & dtHdr.Rows(0).Item("CompanyID") & "'") & " " & _
                        "       And IIPONo = '" & Replace(dtHdr.Rows(0).Item("IIPONo"), "'", "''") & "' " & _
                        "       And pRowID <> '" & strPOID & "' "
                    DataSet = CommonFxn.GetData(strQry)
                    If DataSet.Tables(0).Rows.Count > 0 Then
                        ErrorCode2Msg("" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypeID) < 50, "72~21~21", "72~31~31"))) & " already exists for the " & IIf(Val(strPOTypeID) < 50, "Customer & Department", "Company") & "!!!")
                        Return False
                    End If
                End If

                ' Allow Duplicate BuyerPONo:- 0~No, 1~Yes
                If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~11")) < 1 AndAlso Trim(dtHdr.Rows(0).Item("BuyerPONo")) <> "" Then
                    strQry = " Select pRowID From POHdr " & _
                        " Where CustomerID = '" & dtHdr.Rows(0).Item("CustomerID") & "' " & _
                        "       And DeptID " & IIf(Trim(dtHdr.Rows(0).Item("DeptID")) = "", "is null", "='" & dtHdr.Rows(0).Item("DeptID") & "'") & " " & _
                        "       And CompanyID " & IIf(Trim(dtHdr.Rows(0).Item("CompanyID")) = "", "is null", "='" & dtHdr.Rows(0).Item("CompanyID") & "'") & " " & _
                        "       And BuyerPONo = '" & Replace(dtHdr.Rows(0).Item("BuyerPONo"), "'", "''") & "' " & _
                        "       And pRowID <> '" & strPOID & "' "
                    DataSet = CommonFxn.GetData(strQry)
                    If DataSet.Tables(0).Rows.Count > 0 Then
                        ErrorCode2Msg("" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " No. already exists for the " & IIf(Val(strPOTypeID) < 50, "Customer & Department", "Company") & "!!!")
                        Return False
                        '  If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~11")) = -1 Then Return True : Return False
                        ' btnSubmit.Attributes.Add("onclick", "return ConfirmMessage('Are you sure you wqant to create duplicate PO ?');")
                    End If
                End If

                Return True
            Else
                If CommonFxn.CodeGenerationLogic.IsFeedable(IIf(Val(strPOTypeID) < 50, "21", "31")) And Trim(strPOID) <> "" Then
                    strQry = " Select pRowID From POHdr " & _
                        " Where CustomerID = '" & dtHdr.Rows(0).Item("CustomerID") & "' " & _
                        "       And DeptID " & IIf(Trim(dtHdr.Rows(0).Item("DeptID")) = "", "is null", "='" & dtHdr.Rows(0).Item("DeptID") & "'") & " " & _
                        "       And CompanyID " & IIf(Trim(dtHdr.Rows(0).Item("CompanyID")) = "", "is null", "='" & dtHdr.Rows(0).Item("CompanyID") & "'") & " " & _
                        "       And IIPONo = '" & Replace(dtHdr.Rows(0).Item("IIPONo"), "'", "''") & "' " & _
                        "       And pRowID <> '" & strPOID & "' "
                    DataSet = CommonFxn.GetData(strQry)
                    If DataSet.Tables(0).Rows.Count > 0 Then
                        ErrorCode2Msg("" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypeID) < 50, "72~21~21", "72~31~31"))) & " already exists for the " & IIf(Val(strPOTypeID) < 50, "Customer & Department", "Company") & "!!!")
                        Return False
                    End If
                End If

                ' Allow Duplicate BuyerPONo:- 0~No, 1~Yes
                If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~11")) < 1 AndAlso Trim(dtHdr.Rows(0).Item("BuyerPONo")) <> "" Then
                    'strQry = " Select pRowID From POHdr " & _
                    '    " Where CustomerID = '" & dtHdr.Rows(0).Item("CustomerID") & "' " & _
                    '    "       And DeptID " & IIf(Trim(dtHdr.Rows(0).Item("DeptID")) = "", "is null", "='" & dtHdr.Rows(0).Item("DeptID") & "'") & " " & _
                    '    "       And CompanyID " & IIf(Trim(dtHdr.Rows(0).Item("CompanyID")) = "", "is null", "='" & dtHdr.Rows(0).Item("CompanyID") & "'") & " " & _
                    '    "       And BuyerPONo = '" & Replace(dtHdr.Rows(0).Item("BuyerPONo"), "'", "''") & "' " & _
                    '    "       And pRowID <> '" & strPOID & "' "

                    strQry = " Select pRowID From POHdr " & _
                        " Where BuyerPONo = '" & Replace(dtHdr.Rows(0).Item("BuyerPONo"), "'", "''") & "' " & _
                        "       And pRowID <> '" & strPOID & "' "

                    DataSet = CommonFxn.GetData(strQry)
                    If DataSet.Tables(0).Rows.Count > 0 Then
                        '' ErrorCode2Msg("" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " No. already exists for the " & IIf(Val(strPOTypeID) < 50, "Customer & Department", "Company") & "!!!")
                        ErrorCode2Msg("" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " No. already exists " & IIf(Val(strPOTypeID) < 50, "", "") & "!!!")
                        Return False
                    End If
                End If

                Return True
            End If
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function JsSideValidation(ByVal strPOID As String, ByVal strBuyerpoNo As String, ByVal strDepartment As String, ByVal strCompany As String, ByVal strCustomer As String, ByVal strpotype As String) As String
            CommonFxn = Session("CommonFxn")
            Dim dsItem As DataSet
            Dim strFCap, strError As String
            strFCap = "76~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~"

            '' FrontObject = New FrontCommon(CommonFxn)
            If CommonFxn.CodeGenerationLogic.IsFeedable(IIf(Val(strpotype) < 50, "21", "31")) And Trim(strPOID) <> "" Then
                strQry = " Select pRowID From POHdr " & _
                    " Where CustomerID = '" & Trim(strCustomer) & "' " & _
                    "       And DeptID " & IIf(strDepartment = "", "is null", "='" & strDepartment & "'") & " " & _
                    "       And CompanyID " & IIf(strCompany = "", "is null", "='" & strCompany & "'") & " " & _
                    "       And IIPONo = '" & Replace(Trim(strBuyerpoNo), "'", "''") & "' " & _
                    "       And pRowID <> '" & strPOID & "' "
                dsItem = CommonFxn.GetData(strQry)
                If dsItem.Tables(0).Rows.Count > 0 Then
                    ErrorCode2Msg("" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strpotype) < 50, "72~21~21", "72~31~31"))) & " already exists for the " & IIf(Val(strpotype) < 50, "Customer & Department", "Company") & "!!!")
                    Return ""
                End If
            End If

            ' Allow Duplicate BuyerPONo:- 0~No, 1~Yes
            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strpotype) < 50, "21", "31") & "~11")) < 1 AndAlso Trim(strBuyerpoNo) <> "" Then

                'strQry = " Select pRowID From POHdr " & _
                '    " Where CustomerID = '" & dtHdr.Rows(0).Item("CustomerID") & "' " & _
                '    "       And DeptID " & IIf(Trim(dtHdr.Rows(0).Item("DeptID")) = "", "is null", "='" & dtHdr.Rows(0).Item("DeptID") & "'") & " " & _
                '    "       And CompanyID " & IIf(Trim(dtHdr.Rows(0).Item("CompanyID")) = "", "is null", "='" & dtHdr.Rows(0).Item("CompanyID") & "'") & " " & _
                '    "       And BuyerPONo = '" & Replace(dtHdr.Rows(0).Item("BuyerPONo"), "'", "''") & "' " & _
                '    "       And pRowID <> '" & strPOID & "' "

                strQry = " Select pRowID From POHdr " & _
                    " Where BuyerPONo = '" & Replace(Trim(strBuyerpoNo), "'", "''") & "' " & _
                    "       And pRowID <> '" & strPOID & "' "

                dsItem = CommonFxn.GetData(strQry)
                If dsItem.Tables(0).Rows.Count > 0 Then
                    '' ErrorCode2Msg("" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " No. already exists for the " & IIf(Val(strPOTypeID) < 50, "Customer & Department", "Company") & "!!!")
                    strError = "" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strFCap & "16")) & " No. already exists " & IIf(Val(strpotype) < 50, "", "") & "!!!"
                    Return strError
                End If
            End If

            Return ""
        End Function

#End Region

#Region " Save and Generate POTNA " '' Added By Niraj for Generate PO TNA. 07-MAY-2015
        Private Sub btnSavesend_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSavesend.ServerClick
            Dim intError, intDaysDifference, IntRevision As Integer
            Dim dtStartDt, dtEndDt As Object
            Dim strStartDate, strEndDate, strPOItemDtlID, strErrorMsg, iError, sErrorMsg, strQry, strBuyerPODate, strOldExFactory As String
            Dim dtTNA As DataTable
            strStartDate = ""
            strEndDate = ""
            strPOItemDtlID = ""
            strQry = ""
            strErrorMsg = ""
            strBuyerPODate = ""
            strOldExFactory = ""
            intFlag = 1

            btnSubmit_ServerClick(sender, e)

            If IsNothing(dtItemHdr) Then Exit Sub
            strRemoveStatus = ""

            ''Find Revision Number

            If dtHdr.Rows(0).Item("RevisionNumber") = "" Then
                IntRevision = 0
            Else
                IntRevision = dtHdr.Rows(0).Item("RevisionNumber")
            End If
            ''End

            For intLoopData = 0 To dtItemHdr.Rows.Count - 1

                iError = 0 : sErrorMsg = ""
                intError = 0 : dtStartDt = DBNull.Value : dtEndDt = DBNull.Value
                strPOItemDtlID = Trim(dtItemHdr.Rows(intLoopData).Item("prowID"))

                If DBNull.Value.Equals(dtHdr.Rows(0).Item("BuyerPODt")) Then
                    strBuyerPODate = ""
                Else
                    strBuyerPODate = Trim(dtHdr.Rows(0).Item("BuyerPODt"))
                End If

                strStartDate = Trim(dtHdr.Rows(0).Item("ReciptDate")) ''Trim(Request("txtBuyerPODt"))

                If DBNull.Value.Equals(dtItemHdr.Rows(intLoopData).Item("ExFactory")) Then
                    strEndDate = ""
                Else
                    strEndDate = Trim(dtItemHdr.Rows(intLoopData).Item("ExFactory"))
                End If

                If IntRevision = 0 Then

                    If strStartDate = "" Or strEndDate = "" Then Continue For

                    If CommonFxn.DateCheck.GetStringToDate(strStartDate, 0) >= CommonFxn.DateCheck.GetStringToDate(strEndDate, 0) Then
                        strStartDate = strBuyerPODate
                    End If

                    If iError >= 0 Then
                        ' ---- Validate Dates ------------------------------------------------
                        Try
                            dtStartDt = CommonFxn.DateCheck.GetStringToDate(strStartDate, 0)
                            dtEndDt = CommonFxn.DateCheck.GetStringToDate(strEndDate, 0)
                        Catch ex As Exception
                            intError = 1
                        End Try

                        If intError < 1 Then If IsDBNull(dtStartDt) Or IsDBNull(dtEndDt) Then intError = 1
                        If intError < 1 Then If CommonFxn.DateCheck.GetDatesDifference(dtStartDt, dtEndDt) < 1 Then intError = 1
                        If intError > 0 Then
                            sErrorMsg = "The TnA Start / End Date is invalid.  Could not generate TnA."
                            iError = -1
                        End If

                        If iError >= 0 Then

                            ' ---- Generate TnA --------------------------------------------------
                            If Not POFxn.GeneratePOTnA(strPOItemDtlID, dtStartDt, dtEndDt) Then
                                sErrorMsg = "Could not generate TnA for some of the Items"
                                iError = -1
                            End If
                        End If
                        strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") & IIf(iError < 0, 0, 1) & "`" & Trim(strPOItemDtlID) & IIf(Trim(sErrorMsg) <> "", " - ", "") & sErrorMsg
                        If iError < 0 Then intError += 1
                    End If
                Else
                    strOldExFactory = Request("hdOldEx_" & intLoopData + 1)

                    If strStartDate = "" Or strEndDate = "" Or strOldExFactory = "" Or strPOItemDtlID = "" Then Continue For

                    If CommonFxn.DateCheck.GetStringToDate(strEndDate, 0) <> CommonFxn.DateCheck.GetStringToDate(strOldExFactory, 0) Then
                        If iError >= 0 Then
                            ' ---- Validate Dates ------------------------------------------------
                            Try
                                dtStartDt = CommonFxn.DateCheck.GetStringToDate(strStartDate, 0)
                                dtEndDt = CommonFxn.DateCheck.GetStringToDate(strEndDate, 0)
                            Catch ex As Exception
                                intError = 1
                            End Try
                            If intError < 1 Then If IsDBNull(dtStartDt) Or IsDBNull(dtEndDt) Then intError = 1
                            If intError < 1 Then If CommonFxn.DateCheck.GetDatesDifference(dtStartDt, dtEndDt) < 1 Then intError = 1
                            If intError > 0 Then
                                sErrorMsg = "The TnA Start / End Date is invalid.  Could not generate TnA."
                                iError = -1
                            End If
                            ' --------------------------------------------------------------------
                            If iError >= 0 Then
                                strQry = "select count(pRowid) as pRowid from poTNA where POItemDtlRowID ='" & Trim(strPOItemDtlID) & "' and actualdt is not null"
                                DataSet = CommonFxn.GetData(strQry)
                                dtTNA = DataSet.Tables(0)

                                If dtTNA.Rows(0)("pRowid") > 0 Then
                                    '--Revised TnA
                                    If Not POFxn.RevisePOTnA(strPOItemDtlID, dtEndDt) Then
                                        sErrorMsg = "Could not generate TnA for some of the Items"
                                        iError = -1
                                    End If
                                Else
                                    ' ---- Generate TnA --------------------------------------------------
                                    If Not POFxn.GeneratePOTnA(strPOItemDtlID, dtStartDt, dtEndDt) Then
                                        sErrorMsg = "Could not generate TnA for some of the Items"
                                        iError = -1
                                    End If
                                End If
                            End If
                            strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") & IIf(iError < 0, 0, 1) & "`" & Trim(strPOItemDtlID) & IIf(Trim(sErrorMsg) <> "", " - ", "") & sErrorMsg
                            If iError < 0 Then intError += 1
                        End If
                    End If
                End If
            Next
            'Load Table
            LoadDataTables()
            'Send Mail
            ' SendRevisionMail(IntRevision)


        End Sub
        ''Function Added By Niraj for Send Mail 0-Initial|1 and greater than 0-Revision 07-May-2015
        Public Function SendRevisionMail(ByVal Itype As Integer) As Boolean
            Dim MailObj As New BuyerEaseBH.SendingMails(CommonFxn)
            Dim sSubject, sBody, sVendorEmail, sVendorName, sMerchant, strBuyerPoNo As String

            sVendorEmail = dtHdr.Rows(0).Item("VendorEmail")
            sVendorName = dtHdr.Rows(0).Item("Vendor")
            sMerchant = dtHdr.Rows(0).Item("MR")
            strBuyerPoNo = dtHdr.Rows(0).Item("BuyerPONo")

            If Itype = 0 Then

                sSubject = "NEW ORDER FOR PO NO : " & strBuyerPoNo
                sBody = "Dear " & sVendorName & "," & vbNewLine & _
                    " " & vbNewLine & _
                    " New Order Copy Buyer Po <" & strBuyerPoNo & ">" & vbNewLine & _
                    " " & vbNewLine & _
                    " Attached Find the New Order Copy for PO " & strBuyerPoNo & ".Please details mentioned on order copy, i.e. ship date," & _
                    " quantities and price etc. are correct and accepted to you." & vbNewLine & _
                    " " & vbNewLine & _
                    " Please update master carton size in cm (lengthxwidthx height) and weight of the master, which we need to commit and" & _
                    " update in EDIPX for Buyer." & vbNewLine & _
                    " " & vbNewLine & _
                    " Just to inform - A Pre Production Meeting (PPM) will be held at the Spiral office within next  7-10 days. This will take place" & vbNewLine & _
                    " on a Monday........" & vbNewLine & _
                    " " & vbNewLine & _
                    " Please let us know the date you would like to visit and do the PPM for this order ( attached)." & vbNewLine & _
                    " A relevant person must visit for the PPM and make sure to bring signed counter and inform QC's well in advance. Thanks."

                If Not MailObj.SendMail("", sMerchant, sVendorEmail, sSubject, sBody, "", True, True) Then
                    Return False
                End If

            ElseIf Itype > 0 Then

                sSubject = "REVISED ORDER FOR PO NO : " & strBuyerPoNo
                sBody = "Dear " & sVendorName & "," & vbNewLine & _
                    " " & vbNewLine & _
                   " New Order Copy Buyer Po <" & strBuyerPoNo & ">" & vbNewLine & _
                   " Please re-confirm details mentioned on revised order copy.. i.e. ship date , quantities and price etc. are correct and accepted to you."

                If Not MailObj.SendMail("", sMerchant, sVendorEmail, sSubject, sBody, "", True, True) Then
                    Return False
                End If
            End If
            Return True
        End Function

#End Region

#Region " Get Data "
        Private Sub GetItemDetails()
            If Not blnAdvancedMode Then

                Dim strTemp, strTempPROWID, arrTemp(), arr() As String
                Dim i As Integer
                Dim dr(), NDR As DataRow

                strTemp = Request("hdSaveItemDtl")
                arrTemp = Split(strTemp, "!~|")
                If IsNothing(arrTemp) Or Trim(strTemp) = "" Then Exit Sub

                For i = 0 To arrTemp.Length - 1
                    If Trim(arrTemp(i)) <> "" Then
                        arr = Split(arrTemp(i), "|")
                        If arr.Length < 14 Then ReDim Preserve arr(13)
                        dr = dtItemHdr.Select("pRowID='" & Trim(arr(0)) & "'")
                        If dr.Length = 0 Then
                            strTempPROWID = "UI" & Format(i, "00000000")
                            strTemp = GetItemInformation(strTempPROWID, arr(2), Val(arr(3)), Val(arr(13)))
                            NDR = dtItemHdr.NewRow()
                            NDR.Item("pRowId") = strTempPROWID
                            NDR.Item("ItemNo") = IIf(Trim(strTemp) = "", Trim(arr(1)), "")
                            NDR.Item("ItemSet") = strTemp
                            NDR.Item("FabType") = Val(arr(13))
                            NDR.Item("Qty") = Val(arr(3))
                            NDR.Item("Price") = Val(arr(4))
                            NDR.Item("OverPage") = Val(arr(5))
                            NDR.Item("LDP") = Val(arr(6))
                            NDR.Item("UPCNo") = Trim(arr(7))
                            NDR.Item("ItemRef") = Trim(arr(8))
                            NDR.Item("ItemID") = IIf(Trim(strTemp) = "", Trim(arr(12)), "")
                            NDR.Item("recDirty") = 1
                            NDR.Item("RemoveFlag") = 0
                            dtItemHdr.Rows.Add(NDR)
                            blnItemDirty = True
                        Else
                            strTempPROWID = Trim(arr(0))
                            strTemp = GetItemInformation(strTempPROWID, arr(2), Val(arr(3)), Val(arr(13)))

                            If dr(0).Item("ItemNo") <> IIf(Trim(strTemp) = "", FrontObject.removeZeros(Trim(arr(1))), "") _
                                    Or dr(0).Item("ItemSet") <> strTemp _
                                    Or dr(0).Item("Qty") <> Val(arr(3)) _
                                    Or dr(0).Item("Price") <> Val(arr(4)) _
                                    Or dr(0).Item("OverPage") <> Val(arr(5)) _
                                    Or dr(0).Item("LDP") <> Val(arr(6)) _
                                    Or dr(0).Item("UPCNo") <> Trim(arr(7)) _
                                    Or dr(0).Item("ItemRef") <> Trim(arr(8)) _
                                    Or dr(0).Item("ItemID") <> IIf(Trim(strTemp) = "", Trim(arr(12)), "") Then

                                dr(0).Item("ItemNo") = IIf(Trim(strTemp) = "", FrontObject.removeZeros(Trim(arr(1))), "")
                                dr(0).Item("ItemSet") = strTemp
                                dr(0).Item("FabType") = Val(arr(13))
                                dr(0).Item("Qty") = Val(arr(3))
                                dr(0).Item("Price") = Val(arr(4))
                                dr(0).Item("OverPage") = Val(arr(5))
                                dr(0).Item("LDP") = Val(arr(6))
                                dr(0).Item("UPCNo") = Trim(arr(7))
                                dr(0).Item("ItemRef") = Trim(arr(8))
                                dr(0).Item("ItemID") = IIf(Trim(strTemp) = "", Trim(arr(12)), "")
                                dr(0).Item("recDirty") = 1
                                dr(0).Item("RemoveFlag") = 0
                                blnItemDirty = True
                            End If
                        End If
                    End If
                Next
            Else
                Dim arrItemDtl(), arrOneItemDtl() As String
                Dim dr(), drnew As DataRow
                Dim i As Integer
                Dim strDate As String
                Dim strTempPROWID As String

                If Trim(Request("hdSaveItemDtl")) = "" Then Exit Sub
                arrItemDtl = Split(Trim(Request("hdSaveItemDtl")), "|~!")
                If IsNothing(arrItemDtl) Then Exit Sub
                Dim strValID As String = "$%&*"
                For i = 0 To arrItemDtl.Length - 1
                    If arrItemDtl(i) = "" Then Continue For
                    arrOneItemDtl = Split(arrItemDtl(i), "!~|")
                    '' If arrOneItemDtl.Length < 19 Then ReDim Preserve arrOneItemDtl(18)
                    If strValID = arrOneItemDtl(0) Then Continue For
                    dr = dtItemHdr.Select("prowID='" & Trim(arrOneItemDtl(0)) & "'")
                    If dr.Length > 0 Then
                        dr(0)("poID") = strpRowID
                        dr(0)("prowID") = arrOneItemDtl(0)
                        dr(0)("ItemID") = arrOneItemDtl(1)
                        dr(0)("ItemSet") = arrOneItemDtl(2)
                        dr(0)("Particulars") = arrOneItemDtl(3)
                        dr(0)("QtySet") = arrOneItemDtl(4)
                        dr(0)("Price") = arrOneItemDtl(5)
                        dr(0)("Qty") = arrOneItemDtl(6)
                        dr(0)("PurPrice") = arrOneItemDtl(7)
                        dr(0)("ShippedQty") = arrOneItemDtl(8)
                        ''dr(0)("CBM") = arrOneItemDtl(9)
                        ''dr(0)("Weight") = arrOneItemDtl(10)
                        dr(0)("deliverydt") = IIf(Trim(arrOneItemDtl(11)) = "", DBNull.Value, CommonFxn.DateCheck.GetNearestDate(arrOneItemDtl(11), 0))
                        dr(0)("ExFactory") = IIf(Trim(arrOneItemDtl(13)) = "", DBNull.Value, CommonFxn.DateCheck.GetNearestDate(arrOneItemDtl(13), 0))
                        dr(0)("ConfirmDelDt") = IIf(Trim(arrOneItemDtl(14)) = "", DBNull.Value, CommonFxn.DateCheck.GetNearestDate(arrOneItemDtl(14), 0))
                        dr(0)("ShipTargetDt") = IIf(Trim(arrOneItemDtl(15)) = "", DBNull.Value, CommonFxn.DateCheck.GetNearestDate(arrOneItemDtl(15), 0))
                        dr(0)("introby") = arrOneItemDtl(16)
                        dr(0)("introcode") = arrOneItemDtl(17)
                        dr(0)("recDirty") = 1
                        dtItemHdr.AcceptChanges()
                        blnItemDirty = True
                    Else

                        If arrOneItemDtl.Length < 20 Then Continue For

                        drnew = dtItemHdr.NewRow()
                        drnew.Item("poID") = strpRowID
                        drnew.Item("prowID") = "NEW" & i
                        drnew.Item("ItemID") = arrOneItemDtl(1)
                        drnew.Item("ItemSet") = Trim(arrOneItemDtl(2))
                        drnew.Item("Particulars") = arrOneItemDtl(3)
                        drnew.Item("QtySet") = arrOneItemDtl(4)
                        drnew.Item("Price") = Val(arrOneItemDtl(5))
                        drnew.Item("Qty") = Val(arrOneItemDtl(6))
                        drnew.Item("PurPrice") = Val(arrOneItemDtl(7))
                        drnew.Item("ShippedQty") = Val(arrOneItemDtl(8))
                        ''drnew.Item("CBM") = arrOneItemDtl(9)
                        ''drnew.Item("Weight") = arrOneItemDtl(10)
                        drnew.Item("deliverydt") = IIf(Trim(arrOneItemDtl(11)) = "", DBNull.Value, CommonFxn.DateCheck.GetNearestDate(arrOneItemDtl(11), 0))
                        drnew.Item("ExFactory") = IIf(Trim(arrOneItemDtl(13)) = "", DBNull.Value, CommonFxn.DateCheck.GetNearestDate(arrOneItemDtl(13), 0))
                        drnew.Item("ConfirmDelDt") = IIf(Trim(arrOneItemDtl(14)) = "", DBNull.Value, CommonFxn.DateCheck.GetNearestDate(arrOneItemDtl(14), 0))
                        drnew.Item("ShipTargetDt") = IIf(Trim(arrOneItemDtl(15)) = "", DBNull.Value, CommonFxn.DateCheck.GetNearestDate(arrOneItemDtl(15), 0))

                        If (arrOneItemDtl(12) = "") Then
                            drnew.Item("unitID") = ""
                        Else
                            drnew.Item("unitID") = arrOneItemDtl(12)
                        End If

                        drnew.Item("introby") = arrOneItemDtl(16)
                        drnew.Item("introcode") = arrOneItemDtl(17)
                        If iAdavanceMode_GMAX = 1 Then
                            drnew.Item("SizeGroupID") = arrOneItemDtl(18)
                            drnew.Item("ColorID") = arrOneItemDtl(19)
                        ElseIf iAdavanceMode_GMAX > 1 Then
                            drnew.Item("SizeGroupID") = arrOneItemDtl(18)
                            drnew.Item("sColorData") = arrOneItemDtl(19)
                        End If

                        drnew.Item("ItemImageName") = ""
                        drnew.Item("hotstatus") = 0
                        drnew.Item("status") = 0
                        drnew.Item("OverPage") = 0
                        drnew.Item("lDP") = 0
                        drnew.Item("recDirty") = 1
                        drnew.Item("IsSetFlag") = arrOneItemDtl(20)
                        dtItemHdr.Rows.Add(drnew)
                        dtItemHdr.AcceptChanges()

                        blnItemDirty = True
                    End If
                    strValID = arrOneItemDtl(0)
                    If Trim(strValID) = "" Then strValID = "$%&*"
                Next
            End If
        End Sub
        Private Function GetItemInformation(ByVal strItemHdrPRowID As String, ByVal strItemBreakup As String, ByVal dblSetQty As Double, ByVal intIsSet As Int16) As String
            Dim i As Integer
            Dim strItemSetDescr, arrItemBreakup(), arrTemp() As String
            Dim dblSetPieces As Double
            Dim Drow(), Ndr As DataRow

            strItemSetDescr = ""

            arrItemBreakup = Split(strItemBreakup, "@#$%^")
            If arrItemBreakup Is Nothing Then Return strItemSetDescr

            For i = 0 To arrItemBreakup.Length - 1
                arrTemp = Split(arrItemBreakup(i), "~")
                If arrTemp.Length < 5 Then ReDim Preserve arrTemp(4)
                'arrItemBreakup.Length

                dblSetPieces += Val(arrTemp(2))
                If Val(arrTemp(2)) > 0 Then
                    strItemSetDescr &= IIf(Trim(strItemSetDescr) <> "", " + ", "") _
                        & Val(arrTemp(2)) & " " & Trim(arrTemp(0))
                End If

                Drow = dtItemDtl.Select("ItemID='" & arrTemp(3) & "'")
                If Drow.Length = 0 Then
                    Ndr = dtItemDtl.NewRow
                    Ndr.Item("pRowId") = ""
                    Ndr.Item("POItemHdrID") = strItemHdrPRowID
                    Ndr.Item("ItemNo") = arrTemp(0)
                    Ndr.Item("Particulars") = arrTemp(1)
                    Ndr.Item("QtySet") = Val(arrTemp(2))
                    Ndr.Item("ItemID") = Trim(arrTemp(3))
                    Ndr.Item("OrderQty") = Val(arrTemp(2)) * dblSetQty
                    Ndr.Item("recDirty") = 1
                    dtItemDtl.Rows.Add(Ndr)
                Else
                    'Drow(0).Item("RemoveFlag") = 0
                    If Drow(0).Item("QtySet") <> Val(arrTemp(2)) _
                        Or Drow(0).Item("OrderQty") <> Val(arrTemp(2)) * dblSetQty Then

                        Drow(0).Item("QtySet") = Val(arrTemp(2))
                        Drow(0).Item("OrderQty") = Val(arrTemp(2)) * dblSetQty
                        Drow(0).Item("recDirty") = 1
                    End If
                End If
            Next
            If dblSetPieces > 1 And intIsSet <> 8 Then
                Return "Set of " & strItemSetDescr
            Else
                Return ""
            End If
        End Function
        Private Function GetPOHeader() As Boolean
            Dim blnDirty, blnADirty() As Boolean
            ReDim blnADirty(3)

            If Trim(strpRowID) = "" Then
                blnDirty = True
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "BuyerPONo", Trim(Request("txtBuyerPO")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "BuyerPODt", Trim(Request("txtBuyerPODt")), blnDirty, "D")
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "RevisionNumber", Trim(Request("txtRevisionNumber")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "RevDate", Trim(Request("txtRevDate")), blnDirty, "D")

            Else
                blnADirty(0) = POFxn.SetValueToDataRowX(dtHdr.Rows(0), "BuyerPONo", Trim(Request("txtBuyerPO")), dtModLog, "021", strpRowID, "POHdr", "Buyer PO No. changed from #old# to #new#")
                blnADirty(1) = POFxn.SetValueToDataRowX(dtHdr.Rows(0), "BuyerPODt", Trim(Request("txtBuyerPODt")), dtModLog, "022", strpRowID, "POHdr", "Buyer PO date changed from #old# to #new#", "D")
                blnADirty(2) = POFxn.SetValueToDataRowX(dtHdr.Rows(0), "RevisionNumber", Trim(Request("txtRevisionNumber")), dtModLog, "024", strpRowID, "POHdr", "Buyer PO has been revised from #old# to #new#")
                blnADirty(3) = POFxn.SetValueToDataRowX(dtHdr.Rows(0), "RevDate", Trim(Request("txtRevDate")), dtModLog, "026", strpRowID, "POHdr", "Revise Date changed from #old# to #new#", "D")
            End If

            If blnAdvance Then
                blnDirty = True
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AdvPayment_ID", Trim(Request("hdPaymentModeID")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AdvPayment_No", Trim(Request("txtAPaymentNo")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AdvPayment_Date", Trim(Request("hdAPaymentDate")), blnDirty, "D")
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AdvPayment_Name", Trim(Request("txtAPaymentName")), blnDirty)

            End If

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "FileNumber", Trim(Request("txtFileNumber")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "IIPONo", Trim(Request("txtIIPONo")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ReciptDate", Request("txtReciptDate"), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ReviseRemark", Trim(Request("txtRevisedRemark")), blnDirty)




            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "VendorID2", Trim(Request("hdVendorID2")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Vendor2", Trim(Request("hdVendor2")), blnDirty)
            If blnAdvancedMode Then
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CompanyID", AdvcboCompany.SelectedValue, blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "BuyerID", AdvcboBuyer.SelectedValue, blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "DeptID", AdvcboDepartment.SelectedValue, blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SeasonID", AdvcboSeason.SelectedValue, blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CurrencyID", AdvcboCurrency.SelectedValue, blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "POLevelID", AdvcboPOLevel.SelectedValue, blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "POCatgID", AdvcboPOCategory.SelectedValue, blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ProjectName", AdvcboProjectName.SelectedValue, blnDirty)
            Else
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CompanyID", cboCompany.SelectedValue, blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "BuyerID", cboBuyer.SelectedValue, blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "DeptID", cboDepartment.SelectedValue, blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SeasonID", cboSeason.SelectedValue, blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CurrencyID", cboCurrency.SelectedValue, blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "POLevelID", cboPOLevel.SelectedValue, blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "POCatgID", cboPOCategory.SelectedValue, blnDirty)
                If blnVendorAcceptance Then
                    blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "VendorIssueDt", Request("txtVendorIssueDt"), blnDirty, "D")
                    blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "VendorAcceptStatus", cboVendorAcceptStatus.SelectedValue, blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "VendorAcceptDate", Request("txtVendorAcceptDate"), blnDirty, "D")
                End If
                If blnAgentCommission Then blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AgentID", cboAgent.SelectedValue, blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ProjectName", cboProjectName.SelectedValue, blnDirty)
            End If
            ' blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "VendorID", CboVendor.SelectedValue, blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PriceTermID", cboPriceTerm.SelectedValue, blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PaymentID", cboPayTerm.SelectedValue, blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PurPaymentID", cboPurPayTerm.SelectedValue, blnDirty)

            'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ShipModeID", cboShipVia.SelectedValue, blnDirty)

            If dtHdr.Rows(0).Item("TnACount") < 1 Then
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "TeamID02", GetTeamComboValues("02"), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "TeamID03", GetTeamComboValues("03"), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "TeamID04", GetTeamComboValues("04"), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "TeamID12", GetTeamComboValues("12"), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "TeamID16", GetTeamComboValues("16"), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "TeamID17", GetTeamComboValues("17"), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "TeamID21", GetTeamComboValues("21"), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "TeamID22", GetTeamComboValues("22"), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "TeamID23", GetTeamComboValues("23"), blnDirty)

                'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "TeamID02", IIf(Trim(dtHdr.Rows(0).Item("TeamID02")) <> "", Trim(dtHdr.Rows(0).Item("TeamID02")), Trim(Request("cboTeam02"))), blnDirty)
                'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "TeamID03", IIf(Trim(dtHdr.Rows(0).Item("TeamID03")) <> "", Trim(dtHdr.Rows(0).Item("TeamID03")), Trim(Request("cboTeam03"))), blnDirty)
                'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "TeamID04", IIf(Trim(dtHdr.Rows(0).Item("TeamID04")) <> "", Trim(dtHdr.Rows(0).Item("TeamID04")), Trim(Request("cboTeam04"))), blnDirty)
                'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "TeamID12", IIf(Trim(dtHdr.Rows(0).Item("TeamID12")) <> "", Trim(dtHdr.Rows(0).Item("TeamID12")), Trim(Request("cboTeam12"))), blnDirty)
                'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "TeamID16", IIf(Trim(dtHdr.Rows(0).Item("TeamID16")) <> "", Trim(dtHdr.Rows(0).Item("TeamID16")), Trim(Request("cboTeam16"))), blnDirty)
                'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "TeamID17", IIf(Trim(dtHdr.Rows(0).Item("TeamID17")) <> "", Trim(dtHdr.Rows(0).Item("TeamID17")), Trim(Request("cboTeam17"))), blnDirty)
                'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "TeamID21", IIf(Trim(dtHdr.Rows(0).Item("TeamID21")) <> "", Trim(dtHdr.Rows(0).Item("TeamID21")), Trim(Request("cboTeam21"))), blnDirty)
                'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "TeamID22", IIf(Trim(dtHdr.Rows(0).Item("TeamID22")) <> "", Trim(dtHdr.Rows(0).Item("TeamID22")), Trim(Request("cboTeam22"))), blnDirty)
                'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "TeamID23", IIf(Trim(dtHdr.Rows(0).Item("TeamID23")) <> "", Trim(dtHdr.Rows(0).Item("TeamID23")), Trim(Request("cboTeam23"))), blnDirty)

                'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "TeamID02", Trim(Request("cboTeam02")), blnDirty)
                'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "TeamID03", Trim(Request("cboTeam03")), blnDirty)
                'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "TeamID04", Trim(Request("cboTeam04")), blnDirty)
                'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "TeamID12", Trim(Request("cboTeam12")), blnDirty)
                'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "TeamID16", Trim(Request("cboTeam16")), blnDirty)
                'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "TeamID17", Trim(Request("cboTeam17")), blnDirty)
                'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "TeamID21", Trim(Request("cboTeam21")), blnDirty)
                'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "TeamID22", Trim(Request("cboTeam22")), blnDirty)
                'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "TeamID23", Trim(Request("cboTeam23")), blnDirty)
            End If
            If blnAdvancedMode Then
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "MerchID", AdvcboMerch.SelectedValue, blnDirty)
            Else
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "MerchID", cboMerch.SelectedValue, blnDirty)
            End If


            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ShipTo", cboShipAddress.SelectedValue, blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "BillTo", cboBillAddress.SelectedValue, blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ForwarderID", cboForwarder.SelectedValue, blnDirty)
            'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CorporateAdd", cboCorporateAddress.SelectedValue, blnDirty)
            If blnModificationLog And Trim(dtHdr.Rows(0).Item("ShipmentTerms")) <> "" AndAlso Trim(Request("hdShipTermChangeReason")) <> "" Then
                blnADirty(3) = POFxn.SetValueToDataRowX(dtHdr.Rows(0), "ShipmentTermDescr", Trim(Split(Request("hdShipTermChangeReason"), "~")(1)) & ".", dtModLog, "023", strpRowID, "POHdr", "Shipment Term changed from #old# to #new# Reason: " & Trim(Split(Request("hdShipTermChangeReason"), "~")(0)), "T")
            End If
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ShipmentTerms", cboShipmentTerm.SelectedValue, blnDirty)


            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "OrderType", IIf(blnAdvancedMode, AdvcboOrderType.SelectedValue, cboOrderType.SelectedValue), blnDirty)

            If blnPadding Then blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PaddingDays", Val(Request("txtPaddingDays")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CustomerCode", Request("txtCustomerCode"), blnDirty)

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PORemarks", Request("txtPORemarks"), blnDirty)

            ''NotifyParty1 and NotifyPart2 Added By Niraj 21-Apr-2015
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "NotifyID1", cboNotify1.SelectedValue, blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "NotifyID2", cboNotify2.SelectedValue, blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "WareHouseID", cboWareHause.SelectedValue, blnDirty)
            ''=============================''

            '' PI
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "POVerifiedON", Trim(Request("txtPOVerifiedON")), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PINO", Trim(Request("txtPINO")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PIDate", Trim(Request("txtPIDate")), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PIReceivedON", Trim(Request("txtPIReceivedON")), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PIModifiedON", Trim(Request("txtPIModifiedON")), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PISentON", Trim(Request("txtPISentON")), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "VendorBankID", cboVendorBank.SelectedValue, blnDirty)

            '' LC
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "LCNotRequired", Val(Request("chkLCNotRequired")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "LCExpectedON", Trim(Request("txtLCExpectedON")), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "LCReceivedON", Trim(Request("txtLCReceivedON")), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "LCNo", Trim(Request("txtLCNo")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "LCDate", Trim(Request("txtLCDate")), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "LCExpiryON", Trim(Request("txtLCExpiryON")), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CustomerBankID", cboCustomerBank.SelectedValue, blnDirty)

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "POHdrCBM", Request("txtTotalCBM"), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "POHdrWeight", Request("txtTotalWeight"), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "POHdrWeightUnit", Request("hdWeightUnit"), blnDirty)
            blnColorChange = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ColorID", cboColorCode.SelectedValue, blnColorChange)
            If blnColorChange Then blnDirty = True
            'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "DelvTgtDt", Request("txtDelvTgtDt"), blnDirty, "D")
            'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CancelDt", Request("txtCancelDt"), blnDirty, "D")
            'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ExFactory", Request("txtExFactoryDt"), blnDirty, "D")

            If FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ContainerID", cboContainer.SelectedValue, False) Then
                dtHdr.Rows(0).Item("ContainerSr") = POFxn.ParseContainer(dtHdr.Rows(0).Item("ContainerID"))
                blnDirty = True
            End If
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ContainerTEU", Val(Request("txtContainerTEU")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ContainerTEUDs", Trim(Request("txtContainerTEUDs")), blnDirty)

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "vGoodsValue", Val(Request("txtvGoodsValue")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "vFreight", Val(Request("txtvFreight")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "vInsurance", Val(Request("txtvInsurance")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "vDuty", Val(Request("txtvDuty")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "vForwarding", Val(Request("txtvForwarding")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "vCommission", Val(Request("txtvCommission")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "vDiscount", Val(Request("txtvDiscount")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "vOtherDdn", Val(Request("txtvOtherDdn")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "vAdditionalCharges", Val(Request("txtvAdditionalCharges")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "vHandlingCharges", Val(Request("txtvHandlingCharges")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "vPOValue", Val(Request("txtvPOValue")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "vFOBValue", Val(Request("txtvFOBValue")), blnDirty)

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "vGoodsValueINR", Val(Request("txtvGoodsValueINR")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "vFreightINR", Val(Request("txtvFreightINR")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "vInsuranceINR", Val(Request("txtvInsuranceINR")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "vDutyINR", Val(Request("txtvDutyINR")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "vForwardingINR", Val(Request("txtvForwardingINR")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "vCommissionINR", Val(Request("txtvCommissionINR")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "vDiscountINR", Val(Request("txtvDiscountINR")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "vOtherDdnINR", Val(Request("txtvOtherDdnINR")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "vAdditionalChargesINR", Val(Request("txtvAdditionalChargesINR")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "vHandlingChargesINR", Val(Request("txtvHandlingChargesINR")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "vPOValueINR", Val(Request("txtvPOValueINR")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "vFOBValueINR", Val(Request("txtvFOBValueINR")), blnDirty)

            'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "DBKApplicable", Val(Request("chkDBKApplicable")), blnDirty)
            'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "TaxType", Val(Request("cboTaxType")), blnDirty)
            'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "WithForm", Val(Request("chkForm")), blnDirty)
            'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "FormTypeID", Trim(Request("cboForm")), blnDirty)

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "POValueForMIS", Val(Request("hdPOValueForMIS")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "POValueForCommissionNote", Val(Request("hdPOValueForCommissionNote")), blnDirty)

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "POFreight", Val(Request("hdPOFreight")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "POInsurance", Val(Request("hdPOInsurance")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PODuty", Val(Request("hdPODuty")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "POForwarding", Val(Request("hdPOForwarding")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "POCommission", Val(Request("hdPOCommission")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PODiscount", Val(Request("hdPODiscount")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "POOtherDdn", Val(Request("hdPOOtherDdn")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "POAdditionalCharges", Val(Request("hdPOAdditionalCharges")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "POHandlingCharges", Val(Request("hdPOHandlingCharges")), blnDirty)
            If Val(strPOTypeID) < 20 Then
                dtHdr.Rows(0).Item("FOBFreight") = dtHdr.Rows(0).Item("POFreight")
                dtHdr.Rows(0).Item("FOBInsurance") = dtHdr.Rows(0).Item("POInsurance")
                dtHdr.Rows(0).Item("FOBDuty") = dtHdr.Rows(0).Item("PODuty")
                dtHdr.Rows(0).Item("FOBForwarding") = dtHdr.Rows(0).Item("POForwarding")
                dtHdr.Rows(0).Item("FOBCommission") = dtHdr.Rows(0).Item("POCommission")
                dtHdr.Rows(0).Item("FOBDiscount") = dtHdr.Rows(0).Item("PODiscount")
                dtHdr.Rows(0).Item("FOBOtherDdn") = dtHdr.Rows(0).Item("POOtherDdn")
                dtHdr.Rows(0).Item("FOBAdditionalCharges") = dtHdr.Rows(0).Item("POAdditionalCharges")
                dtHdr.Rows(0).Item("FOBHandlingCharges") = dtHdr.Rows(0).Item("POHandlingCharges")
            Else
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "FOBFreight", Val(Request("hdFOBFreight")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "FOBInsurance", Val(Request("hdFOBInsurance")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "FOBDuty", Val(Request("hdFOBDuty")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "FOBForwarding", Val(Request("hdFOBForwarding")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "FOBCommission", Val(Request("hdFOBCommission")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "FOBDiscount", Val(Request("hdFOBDiscount")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "FOBOtherDdn", Val(Request("hdFOBOtherDdn")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "FOBAdditionalCharges", Val(Request("hdFOBAdditionalCharges")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "FOBHandlingCharges", Val(Request("hdFOBHandlingCharges")), blnDirty)
            End If

            ' ---- Return, if Dirty ---------------------------------
            If blnDirty Then Return True
            Dim i As Int16
            For i = 0 To blnADirty.Length - 1
                If blnADirty(i) Then Return True
            Next
            Return False
        End Function
        Private Function GetTeamComboValues(ByVal strTeamType As String) As String
            Dim strValue As String
            strValue = Trim(Request("cboTeam" & strTeamType))
            If Trim(strValue) <> "" Then Return strValue

            Try
                strValue = Trim(dtHdr.Rows(0).Item("TeamID" & strTeamType))
            Catch ex As Exception
                strValue = ""
            End Try

            Return strValue
        End Function
        'Private Function GetOneValuesToOneField(ByVal strFieldName As String, ByVal strObjectValue As Object, ByVal blnDirty As Boolean, Optional ByVal strDataType As String = "") As Boolean
        '    If strDataType = "D" Then
        'Dim strObjVal As String
        '        strObjVal = CommonFxn.DateCheck.GetNearestDate(strObjectValue)
        '        If Not IsDBNull(dtHdr.Rows(0).Item(strFieldName)) And strObjVal = "Null" Then
        '            dtHdr.Rows(0).Item(strFieldName) = DBNull.Value
        '            Return True
        '        ElseIf IsDBNull(dtHdr.Rows(0).Item(strFieldName)) And strObjVal <> "Null" Then
        '            dtHdr.Rows(0).Item(strFieldName) = strObjVal
        '            Return True
        '        ElseIf Not IsDBNull(dtHdr.Rows(0).Item(strFieldName)) And strObjVal <> "Null" Then
        '            If dtHdr.Rows(0).Item(strFieldName) <> strObjVal Then
        '                dtHdr.Rows(0).Item(strFieldName) = strObjVal
        '                Return True
        '            End If
        '        End If
        '    Else
        '        If dtHdr.Rows(0).Item(strFieldName) <> strObjectValue Then
        '            dtHdr.Rows(0).Item(strFieldName) = strObjectValue
        '            Return True
        '        End If
        '    End If
        '    Return blnDirty
        'End Function
#End Region

#Region "    Status "
        Private Sub SaveStatus_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnClose.ServerClick, btnCancel.ServerClick, btnHold.ServerClick, btnRework.ServerClick, btnApprove.ServerClick
            Dim strErrMsg As String
            strErrMsg = POFxn.SavePOStatus(strpRowID, IIf(UCase(sender.id) = "BTNCANCEL", "50", IIf(UCase(sender.id) = "BTNCLOSE", "65", IIf(UCase(sender.id) = "BTNHOLD", "20", IIf(UCase(sender.id) = "BTNAPPROVE", "70", "00")))), Trim(Request("hdCancelReason")))

            If Trim(strErrMsg) <> "" Then
                ErrorCode2Msg(strErrMsg)
                Exit Sub
            End If

            intCloseMe = IIf(InStr("--BTNCANCEL--BTNCLOSE--", UCase(sender.id)) > 0, 1, 0)
            If intCloseMe = 0 Then LoadDataTables()
            blnRefresh = True
        End Sub
        Protected Sub btnSetCancel_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSetCancel.ServerClick, btnSetClose.ServerClick, btnSetHold.ServerClick, btnSetRework.ServerClick
            Dim strTemp, arrCheck(), arrchk() As String
            Dim i As Integer
            Dim blnErr As Boolean

            strTemp = Request("chkRemove")
            If Trim(strTemp) = "" Then Exit Sub
            arrCheck = Split(strTemp, ",")
            For i = 0 To arrCheck.Length - 1
                arrchk = Split(arrCheck(i), "|")
                strTemp = POFxn.SavePOItemStatus(arrchk(0), IIf(UCase(sender.id) = "BTNSETCANCEL", 50, IIf(UCase(sender.id) = "BTNSETCLOSE", 65, IIf(UCase(sender.id) = "BTNSETHOLD", 20, 0))), Trim(Request("hdCancelReason")))
                If Not blnErr And Trim(strTemp) <> "" Then blnErr = True
            Next
            If blnErr Then ErrorCode2Msg("Could not set status for a few items")
            If (UCase(sender.id) = "BTNSETCANCEL" Or UCase(sender.id) = "BTNSETREWORK") Then
                POFxn.ComputePO_CBM_Weight(strpRowID, True, True)
            End If

            LoadDataTables()
            blnRefresh = True
        End Sub
#End Region
#Region "Update item Status"
        Protected Sub btnSetUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSetUpdate.ServerClick

            Dim strTemp As String
            strTemp = Request("hdItemRepeat")
            If Trim(strTemp) = "" Then Exit Sub

            strQry = "Update POItemHdr set ItemRepeat =" & Trim(strTemp) & ", recDt=getdate() where POID ='" & Trim(strpRowID) & "'"

            DataSet = CommonFxn.GetData(strQry)
            LoadDataTables()
            blnRefresh = True
        End Sub

#End Region

#Region " Delete PO "
        Private Sub btnDelete_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnDelete.ServerClick
            Dim strTemp As String
            strTemp = POFxn.RemovePO(strpRowID)
            ErrorCode2Msg(strTemp)
            intCloseMe = IIf(Trim(strTemp) <> "", 0, 1)
        End Sub
        Protected Sub btnSetDelete_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSetDelete.ServerClick
            Dim strTemp, arrCheck(), arrchk() As String
            Dim i As Integer
            Dim blnError As Boolean
            strTemp = Request("chkRemove")
            If Trim(strTemp) = "" Then Exit Sub
            arrCheck = Split(strTemp, ",")
            For i = 0 To arrCheck.Length - 1
                arrchk = Split(arrCheck(i), "|")
                strTemp = POFxn.RemoveSetItem(arrchk(0))
                If Not blnError Then blnError = Trim(strTemp) <> ""
                strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") _
                    & IIf(Trim(strTemp) <> "", 0, 1) & "`" & arrchk(1)
            Next
            If blnError Then ErrorCode2Msg("Some of the item(s) could not be removed")
            LoadDataTables()
        End Sub
#End Region

#Region " Copy PO "
        Private Sub btnCopy_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnCopy.ServerClick
            Dim intLoop As Integer
            Dim strNewPOID, strNewSetRowID As String
            Dim dtPOItemHdr As DataTable

            ' -- Get Data from Forms to DataTables ------------------------------------
            GetPOHeader()

            ' -------------------------------------------------------------------------

            ' -- Server Size Validation -----------------------------------------------
            If Not ServerSideValidation("") Then Exit Sub
            ' -------------------------------------------------------------------------

            ' ----------------------------------------------------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If

            ' === Insert PO Hdr =====================================================================
            ' --- Create a new PO --------------------------------------------------------------
            strNewPOID = CommonFxn.GenerateNewID("POHdr")

            SaveAgentCommissionMaster()

        End Sub
        Private Function InsertSetInspectionInstrunctions(ByVal strPOItemHdrID As String, ByVal strNewItemHdrID As String) As Boolean
            Dim intLoop As Integer
            Dim strQry, strNewSzHdrRowID As String
            Dim dtCritical As DataTable

            ' -------- Load Inspection Instrunctions --------------------------
            strQry = " Select pRowID, DefectDescr, ISNULL(ActivityID,'') As ActivityID, IsCritical, IsMajor, IsMinor " & _
                " FROM POItemHdrCritical " & _
                " Where POItemHdrID = '" & strPOItemHdrID & "' Order by pRowID "
            DataSet = CommonFxn.GetData(strQry)
            dtCritical = DataSet.Tables(0)
            '------------------------------------------------------------------

            ' -------- Insert Inspection Instrunctions ------------------------
            For intLoop = 0 To dtCritical.Rows.Count - 1
                strNewSzHdrRowID = CommonFxn.GenerateNewID("POItemHdrCritical")
                strQry = "Insert into POItemHdrCritical ( pRowID, LocID, POItemHdrID, DefectDescr, ActivityID, " & _
                    " IsCritical, IsMajor, IsMinor, recDirty, recEnable, recAddUser, recUser) " & _
                    " Values ( '" & strNewSzHdrRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strNewItemHdrID & "', " & _
                    " '" & Replace(Trim(dtCritical.Rows(intLoop).Item("DefectDescr")), "'", "''") & "', " & _
                    " " & IIf(Trim(dtCritical.Rows(intLoop).Item("ActivityID")) = "", "NULL", "'" & Trim(dtCritical.Rows(intLoop).Item("ActivityID")) & "'") & ", " & _
                    " " & Val(dtCritical.Rows(intLoop).Item("IsCritical")) & ", " & _
                    " " & Val(dtCritical.Rows(intLoop).Item("IsMajor")) & ", " & _
                    " " & Val(dtCritical.Rows(intLoop).Item("IsMinor")) & ", " & _
                    " 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    Return False
                End If
            Next
            '------------------------------------------------------------------
            Return True
        End Function
        Private Function InsertSetProductSpecification(ByVal strPOItemHdrID As String, ByVal strNewItemHdrID As String) As Boolean
            Dim intLoop As Integer
            Dim strQry, strNewSzHdrRowID As String
            Dim dtCritical As DataTable

            ' -------- Load Product Specification ----------------------------
            strQry = " Select pRowID, ProdSpecsID, Descr " & _
                " FROM POItemHdrProdSpecs " & _
                " Where POItemHdrID = '" & strPOItemHdrID & "' AND ProdSpecsID is not null Order by pRowID "
            DataSet = CommonFxn.GetData(strQry)
            dtCritical = DataSet.Tables(0)
            '------------------------------------------------------------------

            ' -------- Insert Product Specification ---------------------------
            For intLoop = 0 To dtCritical.Rows.Count - 1
                strNewSzHdrRowID = CommonFxn.GenerateNewID("POItemHdrProdSpecs")
                strQry = "Insert into POItemHdrProdSpecs ( pRowID, LocID, POItemHdrID, ProdSpecsID, Descr, " & _
                    " recDirty, recEnable, recAddUser, recUser) " & _
                    " Values ( '" & strNewSzHdrRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strNewItemHdrID & "', " & _
                    " " & IIf(Trim(dtCritical.Rows(intLoop).Item("ProdSpecsID")) = "", "NULL", "'" & Trim(dtCritical.Rows(intLoop).Item("ProdSpecsID")) & "'") & ", " & _
                    " '" & Replace(Trim(dtCritical.Rows(intLoop).Item("Descr")), "'", "''") & "', " & _
                    " 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    Return False
                End If
            Next
            '------------------------------------------------------------------
            Return True
        End Function
        Private Function InsertSetSizeBreakUp(ByVal strPOItemHdrID As String, ByVal strNewItemHdrID As String) As Boolean
            Dim intLoop As Integer
            Dim strQry, strNewSzHdrRowID As String
            Dim dtPOItemSzDtl As DataTable

            ' -------- Load Size Mapping --------------------------------------
            strQry = " Select pRowID, ISNULL(SizeID,'') As SizeID, OrderQty, " & _
                " ISNULL(Price,0) As Price, ISNULL(PurPrice,0) As PurPrice, ISNULL(dstFactor,0) As dstFactor " & _
                " From POItemHdrSizeDtl Where POItemHdrID = '" & strPOItemHdrID & "' "
            DataSet = CommonFxn.GetData(strQry)
            dtPOItemSzDtl = DataSet.Tables(0)
            '------------------------------------------------------------------

            ' -------- Insert Size Mapping ------------------------------------
            For intLoop = 0 To dtPOItemSzDtl.Rows.Count - 1
                strNewSzHdrRowID = CommonFxn.GenerateNewID("POItemHdrSizeDtl")
                strQry = "Insert into POItemHdrSizeDtl (pRowID, LocID, POItemHdrID, SizeID, OrderQty, Price, PurPrice, recUser, dstFactor) " & _
                    " Values ( '" & strNewSzHdrRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strNewItemHdrID & "', " & _
                    " " & IIf(Trim(dtPOItemSzDtl.Rows(intLoop).Item("SizeID")) = "", "null", "'" & Trim(dtPOItemSzDtl.Rows(intLoop).Item("SizeID")) & "'") & ", " & _
                    " " & dtPOItemSzDtl.Rows(intLoop).Item("OrderQty") & ", " & _
                    " " & IIf(dtPOItemSzDtl.Rows(intLoop).Item("Price") > 0, dtPOItemSzDtl.Rows(intLoop).Item("Price"), "null") & ", " & _
                    " " & IIf(dtPOItemSzDtl.Rows(intLoop).Item("PurPrice") > 0, dtPOItemSzDtl.Rows(intLoop).Item("PurPrice"), "null") & ", " & _
                    " '" & CommonFxn.User.ID & "'," & _
                    " " & IIf(dtPOItemSzDtl.Rows(intLoop).Item("dstFactor") > 0, dtPOItemSzDtl.Rows(intLoop).Item("dstFactor"), "null") & _
                    " )"
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    ErrorCode2Msg("Could not Insert Size Break-up")
                    Return False
                End If
            Next
            '------------------------------------------------------------------
            Return True
        End Function
        Private Function InsertShipToQtyBreakUp(ByVal strPOItemHdrID As String, ByVal strNewItemHdrID As String) As Boolean
            Dim intLoop As Integer
            Dim strQry, strNewSzHdrRowID As String
            Dim dtPOItemSzDtl As DataTable

            ' -------- Load Size Mapping --------------------------------------
            strQry = " Select pRowID, ISNULL(ShipToID,'') As ShipToID, OrderQty  " & _
                " From POItemHdrShipToDtl Where POItemHdrID = '" & strPOItemHdrID & "' "
            DataSet = CommonFxn.GetData(strQry)
            dtPOItemSzDtl = DataSet.Tables(0)
            '------------------------------------------------------------------

            ' -------- Insert Size Mapping ------------------------------------
            For intLoop = 0 To dtPOItemSzDtl.Rows.Count - 1
                strNewSzHdrRowID = CommonFxn.GenerateNewID("POItemHdrShipToDtl")
                strQry = "Insert into POItemHdrShipToDtl (pRowID, LocID, POItemHdrID, ShipToID, OrderQty, recUser) " & _
                    " Values ( '" & strNewSzHdrRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strNewItemHdrID & "', " & _
                    " " & IIf(Trim(dtPOItemSzDtl.Rows(intLoop).Item("ShipToID")) = "", "null", "'" & Trim(dtPOItemSzDtl.Rows(intLoop).Item("ShipToID")) & "'") & ", " & _
                    " " & dtPOItemSzDtl.Rows(intLoop).Item("OrderQty") & ", " & _
                    " '" & CommonFxn.User.ID & "')"
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    ErrorCode2Msg("Could not Insert Ship To Quantity Break-up")
                    Return False
                End If
            Next
            '------------------------------------------------------------------
            Return True
        End Function
        Private Function InsertShipToSizeQtyBreakUp(ByVal strPOItemHdrID As String, ByVal strNewItemHdrID As String) As Boolean
            Dim intLoop As Integer
            Dim strQry, strNewSzHdrRowID As String
            Dim dtPOItemSzDtl As DataTable

            ' -------- Load Size Mapping --------------------------------------
            strQry = " Select pRowID, ISNULL(ShipToID,'') As ShipToID, ISNULL(SizeID,'') As SizeID, OrderQty " & _
                " From POItemHdrShipToSizeDtl Where POItemHdrID = '" & strPOItemHdrID & "' "
            DataSet = CommonFxn.GetData(strQry)
            dtPOItemSzDtl = DataSet.Tables(0)
            '------------------------------------------------------------------

            ' -------- Insert Size Mapping ------------------------------------
            For intLoop = 0 To dtPOItemSzDtl.Rows.Count - 1
                strNewSzHdrRowID = CommonFxn.GenerateNewID("POItemHdrShipToSizeDtl")
                strQry = "Insert into POItemHdrShipToSizeDtl (pRowID, LocID, POItemHdrID, ShipToID, SizeID, OrderQty, recUser) " & _
                    " Values ( '" & strNewSzHdrRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strNewItemHdrID & "', " & _
                    " " & IIf(Trim(dtPOItemSzDtl.Rows(intLoop).Item("ShipToID")) = "", "null", "'" & Trim(dtPOItemSzDtl.Rows(intLoop).Item("ShipToID")) & "'") & ", " & _
                    " " & IIf(Trim(dtPOItemSzDtl.Rows(intLoop).Item("SizeID")) = "", "null", "'" & Trim(dtPOItemSzDtl.Rows(intLoop).Item("SizeID")) & "'") & ", " & _
                    " " & dtPOItemSzDtl.Rows(intLoop).Item("OrderQty") & ", " & _
                    " '" & CommonFxn.User.ID & "')"
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    ErrorCode2Msg("Could not Insert Ship To & Size wise Quantity Break-up")
                    Return False
                End If
            Next
            '------------------------------------------------------------------
            Return True
        End Function
        Private Function InsertItemMatrix(ByVal strPOItemHdrID As String, ByVal strNewItemHdrID As String) As Boolean
            Dim intLoop As Integer
            Dim strQry, strNewItemRowID As String
            Dim dtPOItemDtl As DataTable

            ' === Insert POItemDtl ==================================================================
            ' -------- Load Item Details ---------------------------------------
            strQry = " Select pRowID, ItemID, ISNULL(ColorID,'') As ColorID, QtySet, " & _
                " OrderQty, QCQty, StartDt, EndDt, TnARemarks " & _
                " From POItemDtl " & _
                " Where POItemHdrID = '" & strPOItemHdrID & "' "
            DataSet = CommonFxn.GetData(strQry)
            dtPOItemDtl = DataSet.Tables(0)
            '------------------------------------------------------------------
            ' -------- Insert Item Details ------------------------------------
            For intLoop = 0 To dtPOItemDtl.Rows.Count - 1
                strNewItemRowID = CommonFxn.GenerateNewID("POItemDTL")
                strQry = "Insert into POItemDtl (pRowID, LocID, POItemHdrID, ItemID, ColorID, " & _
                    " QtySet, OrderQty, QCQty, StartDt, EndDt, TnARemarks, recUser) " & _
                    " Values ( '" & strNewItemRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strNewItemHdrID & "', " & _
                    " '" & dtPOItemDtl.Rows(intLoop).Item("ItemID") & "', " & _
                    " " & IIf(Trim(dtPOItemDtl.Rows(intLoop).Item("ColorID")) = "", "null", "'" & Trim(dtPOItemDtl.Rows(intLoop).Item("ColorID")) & "'") & ", " & _
                    " " & dtPOItemDtl.Rows(intLoop).Item("QtySet") & ", " & _
                    " " & dtPOItemDtl.Rows(intLoop).Item("OrderQty") & ", " & _
                    " 0, Null, Null, '', '" & CommonFxn.User.ID & "')"
                If CommonFxn.ExecuteQuery(strQry, strNewItemHdrID & "|" & strNewItemRowID, "PO Item Insertion", "POItemDTL") < 0 Then
                    ErrorCode2Msg("Could not Insert Item Break-up in PO Item Detail Table")
                    Return False
                End If
                If Not InsertSizeMapping(dtPOItemDtl.Rows(intLoop).Item("pRowID"), strNewItemRowID, strNewItemHdrID) Then
                    Return False
                End If
            Next
            '------------------------------------------------------------------
            ' =======================================================================================
            Return True
        End Function
        Private Function InsertSizeMapping(ByVal strPOItemDtID As String, ByVal strNewItemDtID As String, ByVal strNewItemHdrID As String) As Boolean
            Dim intLoop As Integer
            Dim strQry, strNewSzDtlRowID As String
            Dim dtPOItemSzDtl As DataTable

            ' -------- Load Size Mapping --------------------------------------
            strQry = " Select ISNULL(SetSizeID,'') As SetSizeID, ISNULL(ItemSizeID,'') As ItemSizeID " & _
                " From POItemDtlSizeDtl " & _
                " Where POItemDtlID = '" & strPOItemDtID & "' "
            DataSet = CommonFxn.GetData(strQry)
            dtPOItemSzDtl = DataSet.Tables(0)
            '------------------------------------------------------------------

            ' -------- Insert Size Mapping ------------------------------------
            For intLoop = 0 To dtPOItemSzDtl.Rows.Count - 1
                strNewSzDtlRowID = CommonFxn.GenerateNewID("POItemDtlSizeDtl")
                strQry = "Insert into POItemDtlSizeDtl (pRowID, LocID, POItemHdrID, POItemDtlID, " & _
                    " SetSizeID, ItemSizeID, recDirty, recEnable, recUser) " & _
                    " Values ( '" & strNewSzDtlRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strNewItemHdrID & "', '" & strNewItemDtID & "', " & _
                    " " & IIf(Trim(dtPOItemSzDtl.Rows(intLoop).Item("SetSizeID")) = "", "null", "'" & Trim(dtPOItemSzDtl.Rows(intLoop).Item("SetSizeID")) & "'") & ", " & _
                    " '" & Trim(dtPOItemSzDtl.Rows(intLoop).Item("ItemSizeID")) & "', " & _
                    " 1, 1, '" & CommonFxn.User.ID & "')"
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    ErrorCode2Msg("Could not Insert Size Mapping")
                    Return False
                End If
            Next
            '------------------------------------------------------------------
            Return True
        End Function
        Private Function InsertEnclosres(ByVal strPOHdrID As String, ByVal strNewPOHdrID As String) As Boolean
            Dim intLoop As Integer
            Dim strQry, strNewID As String
            Dim dtEnclosures As DataTable

            ' -------- Load Enclosures ----------------------------------------
            strQry = " Select * From Enclosures Where ContextID = '" & strPOHdrID & "' And ContextType = '51' "
            DataSet = CommonFxn.GetData(strQry)
            dtEnclosures = DataSet.Tables(0)
            '------------------------------------------------------------------

            ' -------- Insert Enclosures --------------------------------------
            For intLoop = 0 To dtEnclosures.Rows.Count - 1
                strNewID = CommonFxn.GenerateNewID("Enclosures")
                strQry = " Insert Into Enclosures ( pRowID, LocID, ContextID, ContextType, " & _
                    " EnclType, Title, IsMandatory, ImageName, ImageExtn, FileName, numVal1, recUser, ImagePathID ) " & _
                    " Values ( '" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strNewPOHdrID & "', '51', " & _
                    " '" & dtEnclosures.Rows(intLoop).Item("EnclType") & " ', '" & Replace(dtEnclosures.Rows(intLoop).Item("Title"), "'", "''") & "', " & _
                    " " & dtEnclosures.Rows(intLoop).Item("IsMandatory") & ", " & _
                    " '" & Replace(Trim(dtEnclosures.Rows(intLoop).Item("ImageName")), "'", "''") & "', " & _
                    " '" & Replace(Trim(dtEnclosures.Rows(intLoop).Item("ImageExtn")), "'", "''") & "', " & _
                    " '" & Replace(dtEnclosures.Rows(intLoop).Item("FileName"), "'", "''") & "', " & _
                    " " & dtEnclosures.Rows(intLoop).Item("numVal1") & "," & _
                    " '" & CommonFxn.User.ID & "'," & IIf(Trim(CommonFxn.AlternateFilePathToken) = "", "NULL", "'" & Trim(CommonFxn.AlternateFilePathToken) & "'") & ")"
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    ErrorCode2Msg("Could not Insert Enclosure")
                    Return False
                End If
            Next
            '------------------------------------------------------------------
            Return True
        End Function

#End Region


#Region " Client Side Script "

        Protected Function BuildClientSideScript_ProductPOAddItem() As String
            ''----Variables Sections-----''


            Dim intLoopData As Integer
            Dim strValImg, strValHotStatus, strValIconImg, strValicon, strValueiconCaption, strValComment As String
            Dim intLoop, intSrNo, intAllCommentCount, intUnreadCommentCount As Integer
            Dim dblItAmount, dblOrderQty, dblShippedQty, dblAmount, dblWeight, dblCBM As Double
            Dim strValID, strTemp, strAnchor, strVal, strValue, strValue1, strValue2, strItemRef, strItemBody, strToolTip, strToolTipDiv, StrValField, strMrp, strTna, strImgTna, strImgPoTna As String
            Dim strQtyPerSet, strPrice, strAmount, strShippedQty, strCaptionConfigPrefix, strDelDateCap, strCDelDateCap, strShipmentTargetCap, strExFacDateCap As String
            strExistingItem = "''"
            strduplicate = "__"

            ''----Variables Sections-----''
            Dim strSomeScript As String
            strSomeScript = ""
            strValID = ""
            'StrValField = ""
            'strMrp = ""
            'strTna = ""
            'strImgTna = ""
            'strImgPoTna = ""
            'strPrice = ""
            'strAmount = ""
            'strShippedQty = ""
            strToolTipDiv = ""
            strCaptionConfigPrefix = ""
            strDelDateCap = ""
            strCDelDateCap = ""
            strShipmentTargetCap = ""
            strExFacDateCap = ""
            'strValue2 = ""




            strCaptionConfigPrefix = "76~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~"
            strDelDateCap = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) ''Delivery Date Caption
            strCDelDateCap = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) ''Confirm Delivery Date
            strShipmentTargetCap = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) ''Shipment Target Date
            strExFacDateCap = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) ''ExFactory date

            '' ---------- Put Heading ----------------------------------------------------------------------
            strSomeScript &= "ProductPOAddItem_setVars( " & intMode & ", " & CommonFxn.User.ScreenType & ",'" & intMode & "','" & _
                   Trim(dtHdr.Rows(0).Item("POType")) & "','" & intMode & "', '" & IsMRPEnabled & "', '" & blnShowCommercialInfo & "'," & _
            "'" & IsSetCodeEnable & "','" & IsQtPerSetEnable & "','" & strDelDateCap & "','" & strCDelDateCap & "','" & strShipmentTargetCap & "', '" & strExFacDateCap & "','" & ISShipConD & "'," & iAdavanceMode_GMAX & ");" & vbNewLine
            '' --------------------------------------------------------------------------------------------

            '' ---------- Add Items ------------------------------------------------------------------------
            If IsNothing(dtItemHdr) Then Return ""
            For intLoopData = 0 To dtItemHdr.Rows.Count - 1

                StrValField = ""
                strMrp = ""
                strTna = ""
                strImgTna = ""
                strImgPoTna = ""
                strPrice = ""
                strAmount = ""
                strShippedQty = ""
                strValue2 = ""

                If dtItemHdr.Rows(intLoopData).Item("prowID").ToString.Substring(0, 3) = "NEW" Then Continue For '' For Validating Data

                '' For Image Path
                If Trim(dtItemHdr.Rows(intLoopData).Item("ItemImageName")) = "" Or IsDBNull(dtItemHdr.Rows(intLoopData).Item("ItemImageName")) Then
                    strVal = ""
                Else
                    strVal = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) _
                    & "Images\" & Trim(dtItemHdr.Rows(intLoopData).Item("ItemImageName"))
                    strVal = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                      "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(strVal, "\", "/") & _
                     IIf(Trim(dtItemHdr.Rows(intLoopData).Item("ItemImageName")) = "", "&Width=10&Height=10", "&Width=120&Height=120")
                    ''--------------------------------------------------
                End If

                ''Call Function using jS and Execute on Page Load----------------------

                ' Hot Status
                strValHotStatus = POFxn.GetPOItemVisibilityIcon(Val(dtItemHdr.Rows(intLoopData).Item("HotStatus")))
                strValHotStatus = strValHotStatus & "~" & IIf(intMode > 0, "TogglePOItemVisibility(this," & Chr(34) & Trim(dtItemHdr.Rows(intLoopData).Item("pRowID")) & Chr(34) & ", " & Val(CommonFxn.GetValidationValue(10)) & ") ", "")
                ''-------------------------------''

                ' Icon
                strValicon = FrontObject.PurchaseOrderStatus(Val(dtItemHdr.Rows(intLoopData).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Icon)
                strValueiconCaption = FrontObject.PurchaseOrderStatus(Val(dtItemHdr.Rows(intLoopData).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Caption)
                strValIconImg = strValueiconCaption & "~" & strValicon
                ''-------------------------------''

                ' Comment 
                strValue = "javascript:CallForm(" & Chr(34) & "COM" & Chr(34) & "," _
                    & Chr(34) & Trim(dtItemHdr.Rows(intLoopData).Item("pRowID")) & Chr(34) & "," _
                    & Chr(34) & "52" & Chr(34) & "," _
                    & Chr(34) & Trim(dtHdr.Rows(0).Item("IIPONo")) _
                            & " - " & FrontObject.removeZeros(dtItemHdr.Rows(intLoopData).Item("SetItemNo"), 2) _
                            & Chr(34) & "," _
                    & Chr(34) & "" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " No. - " & Replace(Trim(dtHdr.Rows(0).Item("BuyerPONo")), "'", "&#39;") & "; " _
                            & "" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypeID) < 50, "72~21~21", "72~31~31"))) & " - " & Trim(dtHdr.Rows(0).Item("IIPONo")) & "; " _
                            & IIf(blnShowCustomer, "Customer - " & Replace(Trim(dtHdr.Rows(0).Item("Customer")), "'", "&#39;") & "; ", "") _
                            & IIf(blnShowVendor, "Vendor - " & Replace(Trim(dtHdr.Rows(0).Item("Vendor")), "'", "&#39;") & "; ", "") _
                            & "SKU - " & FrontObject.removeZeros(dtItemHdr.Rows(intLoopData).Item("SetItemNo"), 2) & "; " _
                            & IIf(blnShowCustomer, "Customer", "Vendor") & " Item Description - " & Trim(Replace(Replace(Replace(Replace(dtItemHdr.Rows(intLoopData).Item("CustomerItemDescr"), Chr(34), ""), "'", "&#039;"), Chr(10), ""), Chr(13), "")) & "; " _
                            & IIf(blnShowCustomer, "" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "32")) & " - " & Replace(Replace(Replace(Trim(dtItemHdr.Rows(intLoopData).Item("CustomerItemRef")), Chr(34), ""), "'", "&#039;"), "\", "") & "; ", "") _
                            & "" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "31")) & " - " & Replace(Replace(Replace(Trim(dtItemHdr.Rows(intLoopData).Item("CustomerItemRef2")), Chr(34), ""), "'", "&#039;"), "\", "") & "; " _
                            & IIf(blnShowVendor, "" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "33")) & " - " & Replace(Replace(Replace(Trim(dtItemHdr.Rows(intLoopData).Item("VendorItemRef")), "'", "&#039;"), "\", ""), Chr(34), ""), "") _
                            & Chr(34) & ")"

                intAllCommentCount = 0 : intUnreadCommentCount = 0
                strValue1 = POFxn.GetCommentIcon("52", Trim(dtItemHdr.Rows(intLoopData).Item("pRowID")), intAllCommentCount, intUnreadCommentCount, CommonFxn.User.ID)
                strValue2 = IIf(intAllCommentCount < 1, "", IIf(intUnreadCommentCount < 1, "", Format(intUnreadCommentCount, "#") & " of ") & Format(intAllCommentCount, "#") & " ") & "Comments"
                strValComment = strValue2 & "~" & strValue1 & "~" & strValue
                ''-------------------------------''

                '============================For Item Set====================================''

                ' ------ Build Tooltip Text --------------------------------------------------
                If Trim(strValID) <> dtItemHdr.Rows(intLoopData).Item("pRowID") Then
                    'Sr No.
                    intSrNo += 1
                    '------------------
                    strItemRef = ""
                    strValue = IIf(Val(strPOTypeID) > 50, Trim(dtItemHdr.Rows(intLoopData).Item("VendorItemRef")), Trim(dtItemHdr.Rows(intLoopData).Item("CustomerItemRef")))

                    If Trim(strValue) <> "" Then
                        strItemRef &= Trim(strValue)
                        If Trim(dtItemHdr.Rows(intLoopData).Item("ColorDescr")) <> "" Then strItemRef &= " (" & Trim(dtItemHdr.Rows(intLoopData).Item("ColorDescr")) & ")"
                    ElseIf Trim(dtItemHdr.Rows(intLoopData).Item("ItemID")) = "" Then
                        strItemRef &= Trim(dtItemHdr.Rows(intLoopData).Item("ItemSet"))
                    Else
                        strItemRef &= FrontObject.removeZeros(dtItemHdr.Rows(intLoopData).Item("SetItemNo"), 2)
                        If Trim(dtItemHdr.Rows(intLoopData).Item("ColorDescr")) <> "" Then strItemRef &= " (" & Trim(dtItemHdr.Rows(intLoopData).Item("ColorDescr")) & ")"
                    End If
                    '---------------------------------------------------------------------------

                    ''ToolTip For Item'''''
                    strItemBody = ""
                    If blnShowCustomer And Trim(dtItemHdr.Rows(intLoopData).Item("CustomerItemRef")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "32")) & ":</b> " & Replace(Trim(dtItemHdr.Rows(intLoopData).Item("CustomerItemRef")), "'", "&#039;") & "<br />"
                    If blnShowVendor And Trim(dtItemHdr.Rows(intLoopData).Item("VendorItemRef")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "33")) & ":</b> " & Replace(Trim(dtItemHdr.Rows(intLoopData).Item("VendorItemRef")), "'", "&#039;") & "<br />"
                    If Trim(dtItemHdr.Rows(intLoopData).Item("CustomerItemRef2")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "31")) & ":</b> " & Replace(Trim(dtItemHdr.Rows(intLoopData).Item("CustomerItemRef2")), "'", "&#039;") & "<br />"
                    If Trim(dtItemHdr.Rows(intLoopData).Item("CustomerItemDescr")) <> "" Then strItemBody &= "<b>Description:</b> " & Replace(Replace(Replace(dtItemHdr.Rows(intLoopData).Item("CustomerItemDescr"), "'", "&#039;"), Chr(10), ""), Chr(13), "<br />") & "<br />"

                    strToolTip = ""
                    If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                        strToolTip = "title='header=[" & Format(intSrNo, "0") & ".&nbsp;" & Replace(Trim(strItemRef), "'", "&#039;") & "&nbsp;" _
                            & "<sup class=ErrorMessage>" & IIf(dtItemHdr.Rows(intLoopData).Item("Status") = "65", "Closed", IIf(dtItemHdr.Rows(intLoopData).Item("Status") = "50", "Cancel", IIf(dtItemHdr.Rows(intLoopData).Item("Status") = "20", "On Hold", ""))) & "</sup>" _
                            & "] " _
                            & "body=[<span>" & strItemBody & "</span>]'"
                    End If
                    ''-------------------------------------------ToolTip Item-----------------------------------------------''


                    '--------------------------------ToolTip For Delivery Date and ship Via----''
                    strItemBody = ""
                    If Not IsDBNull(dtItemHdr.Rows(intLoopData).Item("ExtendedDt")) Then
                        strItemBody &= "<span class=ErrorMessage>" _
                        & "<b>" & FrontObject.ConvertInt2String(dtItemHdr.Rows(intLoopData).Item("NoOfExtension")) & " " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "28")) & ":</b> " _
                        & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoopData).Item("ExtendedDt")) _
                        & "</span><br />"
                    End If
                    If Not IsDBNull(dtItemHdr.Rows(intLoopData).Item("ETD")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoopData).Item("ETD")) & "<br />"
                    If Not IsDBNull(dtItemHdr.Rows(intLoopData).Item("ShipTargetDt")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoopData).Item("ShipTargetDt")) & "<br />"
                    If blnShowCommercialInfo And Not IsDBNull(dtItemHdr.Rows(intLoopData).Item("ConfirmDelDt")) Then
                        strItemBody &= "<span " & IIf(IsDBNull(dtItemHdr.Rows(intLoopData).Item("ExtendedDt")), "class=ErrorMessage", "") & "><b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoopData).Item("ConfirmDelDt")) & "</span><br />"
                    End If
                    If Not IsDBNull(dtItemHdr.Rows(intLoopData).Item("ExFactory")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoopData).Item("ExFactory")) & "<br />"
                    If blnShowCommercialInfo And Not IsDBNull(dtItemHdr.Rows(intLoopData).Item("DeliveryDt")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoopData).Item("DeliveryDt")) & "<br />"
                    If blnShowCommercialInfo And Not IsDBNull(dtItemHdr.Rows(intLoopData).Item("InDCDate")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "26")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoopData).Item("InDCDate")) & "<br />"
                    If blnShowCommercialInfo And Not IsDBNull(dtItemHdr.Rows(intLoopData).Item("InStoreDate")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "27")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoopData).Item("InStoreDate")) & "<br />"
                    If Trim(strItemBody) <> "" Then strItemBody &= "<br />"
                    If Trim(dtItemHdr.Rows(intLoopData).Item("ShipVia")) <> "" Then strItemBody &= "<b>Ship Via:</b> " & Replace(Trim(dtItemHdr.Rows(intLoopData).Item("ShipVia")), "'", "&#039;") & "<br />"
                    If Trim(dtItemHdr.Rows(intLoopData).Item("ShipmentTerm")) <> "" Then strItemBody &= "<b>Ship Term:</b> " & Replace(Trim(dtItemHdr.Rows(intLoopData).Item("ShipmentTerm")), "'", "&#039;") & "<br />"
                    If Trim(dtItemHdr.Rows(intLoopData).Item("PortofLoading")) <> "" Then strItemBody &= "<b>Port of Loading:</b> " & Replace(Trim(dtItemHdr.Rows(intLoopData).Item("PortofLoading")), "'", "&#039;") & "<br />"
                    If Trim(dtItemHdr.Rows(intLoopData).Item("PortofDischarge")) <> "" Then strItemBody &= "<b>Port of Discharge:</b> " & Replace(Trim(dtItemHdr.Rows(intLoopData).Item("PortofDischarge")), "'", "&#039;") & "<br />"
                    If Trim(dtItemHdr.Rows(intLoopData).Item("Destination")) <> "" Then strItemBody &= "<b>Final Desitinition:</b> " & Replace(Trim(dtItemHdr.Rows(intLoopData).Item("Destination")), "'", "&#039;") & "<br />"

                    strToolTipDiv = ""
                    If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                        strToolTipDiv = "title='header=[" & Format(intSrNo, "0") & ".&nbsp;" & Replace(Trim(strItemRef), "'", "&#039;") & "&nbsp;" _
                            & "<sup class=ErrorMessage>" & IIf(dtItemHdr.Rows(intLoopData).Item("Status") = "65", "Closed", IIf(dtItemHdr.Rows(intLoopData).Item("Status") = "50", "Cancel", IIf(dtItemHdr.Rows(intLoopData).Item("Status") = "20", "On Hold", ""))) & "</sup>" _
                            & "] " _
                            & "body=[<span>" & strItemBody & "</span>]'"
                    End If
                    '--------------------------------ToolTip For Delivery Date and ship Via----''


                    ''-------------------------------Bind Item Set Value for Js---------------------------------''

                    If Trim(strValID) <> dtItemHdr.Rows(intLoopData).Item("pRowID") Then
                        If Trim(dtItemHdr.Rows(intLoopData).Item("SubItemID")) <> "" Then
                            '' StrValField = strItemRef & "|" & dtItemHdr.Rows(intLoopData).Item("ItemID")
                            StrValField = strItemRef & "|" & dtItemHdr.Rows(intLoopData).Item("SubItemID")
                        Else
                            StrValField = ""
                        End If

                    End If
                Else
                    StrValField = strItemRef & "|" & dtItemHdr.Rows(intLoopData).Item("SubItemID")
                End If
                ''------------------------------------For Mrp----------------------------------------------''
                arrMRP = dtItemHdr.Rows(intLoopData).Item("POMRPMessage").ToString().Split("|")
                strMRPActivity = arrMRP(0)
                If IsMRPEnabled Then
                    If Trim(strMRPActivity) <> "" Then
                        strMrp = dtItemHdr.Rows(intLoopData).Item("DtlRowID") & "|" & IIf(Val(strPOTypeID) > 50, "302031000", "302031000") & "|" & "0" & "|" & Trim(strMRPActivity)
                    Else
                        If arrMRP.Length > 1 Then
                            strMRPActivity &= arrMRP(1)
                        End If
                        If arrMRP.Length > 2 Then
                            strMRPHdrID = arrMRP(2)
                        End If
                        strMrp = dtItemHdr.Rows(intLoopData).Item("DtlRowID") & "|" & IIf(Val(strPOTypeID) > 50, "302031000", "302031000") & "|" & "1" & "|" & Trim(strMRPActivity) & "|" & strMRPHdrID
                    End If
                End If
                ''--------------------------------------------------------------------------------------------''

                ''------ Validate TnA Generation ---------------------------------------------
                strValue2 = Trim(dtItemHdr.Rows(intLoopData).Item("POTnAMessage"))
                ' ----------------------------------------------------------------------------

                '-------------- TnA Activity ------------------------------
                If Trim(strValue2) <> "" Then
                    strTna = "3" & "|" & strValue2
                ElseIf Trim(dtItemHdr.Rows(intLoopData).Item("TnAID")) = "" Then
                    ''strTna = "<a href='javascript:CallForm(" & Chr(34) & "SET" & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoopData).Item("SubItemID") & Chr(34) & ")' class='ErrorMessage XXSmall'>Production Route missing</a>"
                    strTna = "0" & "|" & "SET" & "|" & dtItemHdr.Rows(intLoopData).Item("SubItemID") & "|" & "Production Route missing"
                ElseIf IsDBNull(dtItemHdr.Rows(intLoopData).Item("EndDt")) Then
                    ' If intMode > 0 And Val(dtHdr.Rows(0).Item("Status")) = 0 And dtItemHdr.Rows(intLoop).Item("Status") = 0 Then
                    If dtHdr.Rows(0).Item("IsTnAOwner") > 0 _
                            And Val(dtHdr.Rows(0).Item("Status")) = IIf(IsPOApprovalEnabled, 70, 0) _
                            And dtItemHdr.Rows(intLoopData).Item("Status") = 0 Then
                        ''strTna = "<a href='javascript:CallForm(" & Chr(34) & "TNA" & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoopData).Item("DtlRowID") & Chr(34) & ", " & Chr(34) & IIf(Val(strPOTypeID) > 50, "302016000", "301016000") & Chr(34) & ")' class='AncHomePage XXSmall'>Generate</a>"

                        strTna = "1" & "|" & "TNA" & "|" & dtItemHdr.Rows(intLoopData).Item("DtlRowID") & "|" & IIf(Val(strPOTypeID) > 50, "302016000", "301016000") & "|" & "Generate"
                        ''strImgTna = ""

                    End If
                Else
                    ''strTna = "<a href='javascript:CallForm(" & Chr(34) & "CAL" & Chr(34) & ", " & Chr(34) & dtItemHdr.Rows(intLoopData).Item("DtlRowID") & Chr(34) & ", " & Chr(34) & IIf(Val(strPOTypeID) > 50, "302016000", "301016000") & Chr(34) & ")' class='AncHomePage XXSmall'>" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoopData).Item("EndDt")) & "</a>"

                    strTna = "2" & "|" & "CAL" & "|" & dtItemHdr.Rows(intLoopData).Item("DtlRowID") & "|" & IIf(Val(strPOTypeID) > 50, "302016000", "301016000") & "|" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoopData).Item("EndDt"))
                    ' Comment 
                    intAllCommentCount = 0 : intUnreadCommentCount = 0 : strValue2 = ""
                    intAllCommentCount = POFxn.POTnAHasComments(Trim(dtItemHdr.Rows(intLoopData).Item("DtlRowID")), CommonFxn.User.ID, POClass.CommentUnreadEnum.All, POClass.CommentForEnum.Anybody)
                    If intAllCommentCount < 1 Then
                        strValue1 = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.ClipEmpty)
                    Else
                        intUnreadCommentCount = POFxn.POTnAHasComments(Trim(dtItemHdr.Rows(intLoopData).Item("DtlRowID")), CommonFxn.User.ID, POClass.CommentUnreadEnum.UnreadOnly, POClass.CommentForEnum.ForMeOnly)
                        If intUnreadCommentCount > 0 Then
                            strValue1 = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.ClipRed)
                            strValue2 &= Format(intUnreadCommentCount, "#") & " of "
                        Else
                            strValue1 = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.ClipIcon)
                        End If
                        strValue2 &= Format(intAllCommentCount, "#") & " "
                    End If

                    strValue2 &= "Comments"

                    strImgTna = "<img alt='" & strValue2 & "' title='" & strValue2 & "' src='" & strValue1 & "' border='0' /><img border='0' src='" & IIf(dtItemHdr.Rows(intLoopData).Item("TnAIncompleteCount") = 0, FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptIcon), FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.Hourglass)) & "'/> " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoopData).Item("EndDt")) & ""

                    If CommonFxn.User.ContactType < 1 Then
                        strValue = "javascript:CallForm(" & Chr(34) & "POTnAWIZ" & Chr(34) & "," & Chr(34) & Trim(dtItemHdr.Rows(intLoopData).Item("DtlRowID")) & Chr(34) & ")"
                        strValue1 = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.Wizard)
                        ''-- strTna = strTna + "&nbsp;<img alt='PO TnA Wizard...' title='PO TnA Wizard...' src='" & strValue1 & "' onclick='" & Trim(strValue) & "' />"
                        strImgPoTna = strValue1 & "|" & strValue
                    End If
                End If

                ' Qty per set
                strQtyPerSet = strAnchor & Format(dtItemHdr.Rows(intLoopData).Item("QtySet"), "#,##0.##") & "</a> "
                If Trim(strValID) <> dtItemHdr.Rows(intLoopData).Item("pRowID") Then

                    If dtItemHdr.Rows(intLoopData).Item("Status") <> "50" Then
                        If blnShowCommercialInfo Then
                            dblItAmount = dtItemHdr.Rows(intLoopData).Item("ItemAmount")
                        Else
                            dblItAmount = dtItemHdr.Rows(intLoopData).Item("Qty") * dtItemHdr.Rows(intLoopData).Item("PurPrice")
                        End If
                        dblOrderQty += dtItemHdr.Rows(intLoopData).Item("Qty")
                        dblShippedQty += dtItemHdr.Rows(intLoopData).Item("ShippedQty")
                        dblAmount += dblItAmount
                    Else
                        dblItAmount = dtItemHdr.Rows(intLoopData).Item("ItemAmount")
                    End If
                End If

                If blnShowCommercialInfo Or Val(strPOTypeID) = 41 Then

                    ' Price

                    strPrice = Format(dtItemHdr.Rows(intLoopData).Item(IIf(blnShowCommercialInfo, "Price", "PurPrice")), "#,##0.####")

                    ' Amount

                    strAmount = Format(dblItAmount, "#,##0.##")
                End If

                dblCBM += Val(Val(dtItemHdr.Rows(intLoopData).Item("CBM")) * Val(dtItemHdr.Rows(intLoopData).Item("Qty")))

                ' Weight
                Dim ItemWeight As Double
                Dim strWeightUnit As String
                If Trim(strValID) <> dtItemHdr.Rows(intLoopData).Item("pRowID") Then

                    ItemWeight = Val(Val(dtItemHdr.Rows(intLoopData).Item("Qty")) * Val(dtItemHdr.Rows(intLoopData).Item("Weight")))
                    strWeightUnit = IIf(Val(ItemWeight) > 0, IIf(dtItemHdr.Rows(intLoopData).Item("WeightUnit") = 0, "Kgs", "Lbs"), "")
                    dblWeight += ItemWeight
                End If
                Dim drRowSpan() As DataRow
                drRowSpan = dtItemHdr.Select("pRowID = '" & dtItemHdr.Rows(intLoopData).Item("pRowID") & "'")
                Dim intRowSpam As Integer = drRowSpan.Length
                ''------------------------------------PoTna End------------------------------------------------------------------''
                Dim SrNOShow As Integer = IIf(Trim(strValID) = dtItemHdr.Rows(intLoopData).Item("pRowID"), 0, 1)
                strSomeScript &= "ProductPOAddItem_addItem('" & Trim(dtItemHdr.Rows(intLoopData).Item("prowID")) & "'," & _
                    "'" & StrValField & "'," & _
                    "'" & FrontObject.FixJSText(Trim(dtItemHdr.Rows(intLoopData).Item("itemset"))) & "'," & _
                    "'" & FrontObject.FixJSText(Trim(dtItemHdr.Rows(intLoopData).Item("Particulars"))) & "'," & _
                    "'" & strVal & "'," & _
                    "'" & Format(dtItemHdr.Rows(intLoopData).Item("QtySet"), "#,##0.##") & "'," & _
                    "'" & Format(dtItemHdr.Rows(intLoopData).Item("Qty"), "#,##0.##") & "'," & _
                    "'" & strPrice & "'," & _
                    "'" & strAmount & "'," & _
                    "'" & Format(dtItemHdr.Rows(intLoopData).Item("ShippedQty"), "#,##0.##") & "', " & _
                    "'" & Trim(dtItemHdr.Rows(intLoopData).Item("shipVia")) & "', " & _
                    "'" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoopData).Item("DeliveryDt")) & "'," & _
                    "'" & Format(Val(dtItemHdr.Rows(intLoopData).Item("CBM")) * Val(dtItemHdr.Rows(intLoopData).Item("Qty")), "##0.###") & "'," & _
                    "'" & Format(Val(ItemWeight), "##0.###") & " " & strWeightUnit & "'," & _
                    "'" & strMrp & "'," & _
                    "'" & Replace(strTna, "'", """") & "'," & _
                    "'" & strValHotStatus & "'," & _
                    "'" & strValIconImg & "'," & _
                    "'" & strValComment & "'," & _
                    "'" & Replace(strImgTna, "'", """") & "'," & _
                    "'" & strImgPoTna & "'," & _
                    "'" & dtItemHdr.Rows(intLoopData).Item("pRowID") & "|" & dtItemHdr.Rows(intLoopData).Item("ItemSet") & "'," & _
                    "'" & dtItemHdr.Rows(intLoopData).Item("Unit") & "'," & _
                    "'" & Replace(strToolTip, "'", """") & "'," & _
                    "'" & Replace(strToolTipDiv, "'", """") & "'," & _
                    "'" & dtItemHdr.Rows(intLoopData).Item("unitID") & "'," & _
                    "'" & dtItemHdr.Rows(intLoopData).Item("introcode") & "'," & _
                    "'" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoopData).Item("ExFactory")) & "'," & _
                    "'" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoopData).Item("ConfirmDelDt")) & "'," & _
                    "'" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(intLoopData).Item("ShipTargetDt")) & "'," & _
                    "'" & dtItemHdr.Rows(intLoopData).Item("introby") & "'," & intRowSpam & "," & SrNOShow & ",'','" & IIf(iAdavanceMode_GMAX = 1, Trim(dtItemHdr.Rows(intLoopData).Item("ColorID")), "") & "',0);"
                ''-----------------------------------------------------------------------------------------------------------------------------------------------

                ''-------- For bind existing item ------------------''

                '' strExistingItem = strExistingItem + "," + "'" + dtItemHdr.Rows(intLoopData).Item("ItemID") + "'" ''Added By niraj for bind existing item
                '' strduplicate = strduplicate + dtItemHdr.Rows(intLoopData).Item("ItemID") + "__"

                strValID = dtItemHdr.Rows(intLoopData).Item("pRowID") '' For Storing the Data for Tool Tip
                ''---------------------------------------------------''
            Next
            ''  ---------------------------------------------------------------------------------------------
            ''hdDuplicate.Value = strduplicate

            Return strSomeScript

        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetSetItemMaterix(ByVal strPoHdrID As String) As String
            Dim strQry, strValue As String
            Dim dsItemMaterix As DataSet
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            strQry = ""
            If Trim(strPoHdrID) = "" Then Return ""

            strQry = "Select SetItm.pRowID As SetItemID,  SetItm.ItemNo As SetNo, SetItm.ItemDescr As SetItemDescr, SetItm.ImageName as SetImageName, " & _
                "SetItm.Introby, SetItm.IntroCode,  gdSetProd.numVal1 As IsSet, gdSetProd.numVal2 As IsSetColor, gdSetProd.numVal3 As IsSetSize," & _
                "ISNULL(SetItm.SizeGroupID,'') As SizeGroupID, ISNULL(SetItm.UnitID,'') As ItemUnitID,  ISNULL(itm.pRowID,'') As SubItemID, " & _
                "ISNULL(itm.ItemNo,'') As SubItemNo,  ISNULL(itm.ItemDescr,'') As SubItemDescr, ISNULL(itm.ImageName,'') as ItemImageName, " & _
                "ISNULL(ItmMat.pRowID,'') As ItemMatRowID, ISNULL(ItmMat.Qty,1) As SetQty,  ISNULL(SetItm.ProdID,'') As ProductID,  " & _
                "ISNULL(gdProd.chrVal1,'') As ProductUnitID,  ISNULL(gdProd.numVal2,0) As IsItemColor, ISNULL(gdProd.numVal3,0) As IsItemSize, " & _
                "ISNULL(Itm.TnAID,gdProd.ChrVal2) As TnAID,  '' As IDescr, '' As IDimn, SetItm.CBM, SetItm.Weight, SetItm.WeightUnit As WeightUnit, " & _
                "0 As ItQtyContainer,  'UPC' As UPC, '' As UPCValue,  '' As IPDescr, '' As IPDimn, 0 As IPWt, 0 As IPCBM, 0 As IPQty, " & _
                "'BarCode' As InnerBarCode, '' As InnerBarCodeValue,  ISNULL('','') As MPType, '' As OPDescr, 0 As OPWt, 0 As OPCBM, 0 As OPQty, " & _
                "'BarCode' As MstPackBarCode, '' As MstPackBarCodeValue,  '' As PalletDescr, '' As PalletDimn, 0 As PalletQty, 0 As PalletCBM, 0 As PalletWt,  " & _
                "'BarCode' As PalletBarCode, '' As PalletBarCodeValue,  '' As IPMargin, '' As IPNo, '' As OPMargin  " & _
                "From ItemMst SetItm  " & _
                "Inner Join GenMst gdSetProd on gdSetProd.pGenRowID = SetItm.ProdID  left join ItemSetMatrix ItmMat on ItmMat.ItemMstID = SetItm.pRowID   " & _
                "left join ItemMst itm on itm.pRowID = ItmMat.ItemID  left join GenMst gdProd on gdProd.pGenRowID = itm.ProdID  Where SetItm.pRowID ='" & strPoHdrID & "' And gdSetProd.numVal1 > 0     "

            strQry &= " UNION "

            strQry &= "Select SetItm.pRowID As SetItemID,  SetItm.ItemNo As SetNo, SetItm.ItemDescr As SetItemDescr, " & _
                "ISNULL(SetItm.ImageName,'') as SetImageName,  SetItm.Introby, SetItm.IntroCode,  gdSetProd.numVal1 As IsSet,  " & _
                "gdSetProd.numVal2 As IsSetColor, gdSetProd.numVal3 As IsSetSize,  ISNULL(SetItm.SizeGroupID,'') As SizeGroupID, " & _
                "ISNULL(SetItm.UnitID,'') As ItemUnitID,  ISNULL(SetItm.pRowID,'') As SubItemID, ISNULL(SetItm.ItemNo,'') As SubItemNo,  " & _
                "ISNULL(SetItm.ItemDescr,'') As SubItemDescr, ISNULL(SetItm.ImageName,'') as ItemImageName,  '' As ItemMatRowID, 1 As SetQty,  " & _
                "ISNULL(SetItm.ProdID,'') As ProductID, ISNULL(gdSetProd.chrVal1,'') As ProductUnitID,  ISNULL(gdSetProd.numVal2,0) As IsItemColor," & _
                " ISNULL(gdSetProd.numVal3,0) As IsItemSize,  ISNULL(SetItm.TnAID, gdSetProd.chrVal2) as TnAID,  '' As IDescr, '' As IDimn, SetItm.CBM, SetItm.Weight," & _
                "SetItm.WeightUnit As WeightUnit, 0 As ItQtyContainer,  'UPC' As UPC, '' As UPCValue,  '' As IPDescr, '' As IPDimn, 0 As IPWt, 0 As IPCBM, 0 As IPQty," & _
                "'BarCode' As InnerBarCode, '' As InnerBarCodeValue,  ISNULL('','') As MPType, '' As OPDescr, 0 As OPWt, 0 As OPCBM, 0 As OPQty,   " & _
                "'BarCode' As MstPackBarCode, '' As MstPackBarCodeValue,  '' As PalletDescr, '' As PalletDimn, 0 As PalletQty, 0 As PalletCBM, 0 As PalletWt,  " & _
                "'BarCode' As PalletBarCode, '' As PalletBarCodeValue,  '' As IPMargin, '' As IPNo, '' As OPMargin   From ItemMst SetItm  " & _
                " Inner Join GenMst gdSetProd on gdSetProd.pGenRowID = SetItm.ProdID  " & _
                " Where SetItm.pRowID = '" & strPoHdrID & "' And gdSetProd.numVal1 = 0  Order by ItemMatRowID "
            dsItemMaterix = CommonFxn.GetData(strQry)
            If dsItemMaterix.Tables(0).Rows.Count < 1 Then Return ""
            ' -------------------------------------------------------------------------  By Deepak
            strValue = ""
            For I = 0 To dsItemMaterix.Tables(0).Rows.Count - 1
                If strValue <> "" Then strValue &= "~"
                strValue &= Trim(dsItemMaterix.Tables(0).Rows(I).Item("SetItemID")) 'Item ID---0
                strValue &= "|" & Trim(dsItemMaterix.Tables(0).Rows(I).Item("SetNo")) 'Item No---1
                strValue &= "|" & Trim(dsItemMaterix.Tables(0).Rows(I).Item("SetItemDescr")) 'Item Descr---2
                strValue &= "|" & Val(dsItemMaterix.Tables(0).Rows(I).Item("Introby")) 'Item Intro By---3
                strValue &= "|" & Trim(dsItemMaterix.Tables(0).Rows(I).Item("IntroCode")) 'Item Intro Code---4
                strValue &= "|" & Trim(dsItemMaterix.Tables(0).Rows(I).Item("SubItemID")) 'Sub Item ID---5
                strValue &= "|" & Trim(dsItemMaterix.Tables(0).Rows(I).Item("SubItemNo")) 'Sub Item No---6
                strValue &= "|" & Trim(dsItemMaterix.Tables(0).Rows(I).Item("SubItemDescr")) 'Sub Item Descr---7
                strValue &= "|" & Trim(dsItemMaterix.Tables(0).Rows(I).Item("ItemUnitID")) 'Set Item UnitID---8
            Next

            ' -------------------------------------------------------------------------  By Deepak
            Return strValue
        End Function

        Protected Function BuildClientSideScript_NominatedAlliances() As String

            Dim iLoop, iTurnOverYear, iSelected As Integer
            Dim strSomeScript, strAllianceID, strAllianceName, strRoles As String

            strSomeScript = "" : strAllianceID = "" : strAllianceName = "" : strRoles = ""
            iTurnOverYear = 0 : iSelected = 0
            '' ---------- Initialize Grid ------------------------------------------------------------------
            'Page.ClientScript.RegisterClientScriptInclude("NominatedAlliancesJS", "Scripts/NominatedAlliances.js")
            'strSomeScript &= "NominatedAlliances_setVars(" & intMode & "," & CommonFxn.User.ScreenType & ",'" & Replace(Trim(strAllianceRoleString), "'", "&#39;") & "');" & vbNewLine


            Page.ClientScript.RegisterClientScriptInclude("POAgentCommissionJS", "Scripts/POAgentCommission.js")
            strSomeScript &= "AGENTNominatedAlliances_setVars(" & intMode & "," & CommonFxn.User.ScreenType & ",'" & Replace(Trim(strAllianceRoleString), "'", "&#39;") & "');" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Display Rows ---------------------------------------------------------------------
            For iLoop = 0 To dtNominatedAlliances.Rows.Count - 1
                strAllianceID = Trim(dtNominatedAlliances.Rows(iLoop).Item("AllianceID"))
                strAllianceName = Replace(Trim(dtNominatedAlliances.Rows(iLoop).Item("AllianceName")), "'", "&#39;")
                strRoles = Trim(dtNominatedAlliances.Rows(iLoop).Item("Roles"))
                iSelected = Val(dtNominatedAlliances.Rows(iLoop).Item("IsSelected"))
                strSomeScript &= "NominatedAlliances_addItem('" & strAllianceID & "', '" & strAllianceName & "', '" & strRoles & "'," & iSelected & ");" & vbNewLine
            Next
            '' ---------------------------------------------------------------------------------------------   
            'If iLoop = 0 Then strSomeScript &= "NominatedAlliances_addItem('', '0', '0', 1);" & vbNewLine
            'strSomeScript &= "NominatedAlliances_CheckNominatedAlliances();" & vbNewLine

            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "NominatedAlliances_SetIndex(NominatedAlliances_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.CalculationCommissionSetup,BuyerEaseBH.ashx'></script>" & vbNewLine)


            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOver_JS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            Page.ClientScript.RegisterClientScriptInclude("DateFunctions", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/DateFunctions.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------

            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            'sbScript.Append("InitJS('AGENTPOENTRY', AgentpoEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            sbScript.Append("InitJS('CalculationCommissionSetup" & Trim(strAssociateTypeID) & "', CalculationCommissionSetup, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)

            '' ----------------------------------------------------------------------
            '' ------Product Offer Add Item  ''Added By Niraj 02-mar-2015 -----------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("PoProductAddItemJS", "Scripts/PoProductAddItem.js")
            sbScript.Append(BuildClientSideScript_ProductPOAddItem())
            '' ----------------------------------------------------------------------
            sbScript.Append("CalcTotalPO();" & vbNewLine)
            'sbScript.Append("ShowPOValuesInfo();" & vbNewLine)

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------
            '' ---- Nominated Alliances ---------------------------------------------
            sbScript.Append(BuildClientSideScript_NominatedAlliances())
            '' ----------------------------------------------------------------------
            '--------- Tab View Related Functions ----------------------------------            
            sbScript.Append("var isTabView = " & IIf(IsTabView = 1, "true", "false") & ";" & vbNewLine)

            sbScript.Append("SaveClassicViewSetting();" & vbNewLine)

            sbScript.Append(" HideAllTabs(); " & vbNewLine)
            If IsTabView Then sbScript.Append(" ResetTabs(GetValueByID('hdSelectedTab'));" & vbNewLine)
            '-----------------------------------------------------------------------
            '---------------------FOR PAYMENT MODE IN ADVANCE PAYMENT------------------
            Dim sPaymentModeArray, sPaymentModeValidation, JSScript As String
            sPaymentModeArray = "" : sPaymentModeValidation = "" : JSScript = ""
            If Not IsNothing(dt_PaymentMode) Then
                For i = 0 To dt_PaymentMode.Rows.Count - 1
                    If sPaymentModeArray <> "" Then sPaymentModeArray &= "|"
                    If sPaymentModeValidation <> "" Then sPaymentModeValidation &= "|"
                    sPaymentModeArray &= FrontObject.FixJSText(Trim(dt_PaymentMode.Rows(i).Item("Descr"))) & "~"
                    sPaymentModeArray &= Trim(dt_PaymentMode.Rows(i).Item("ID"))
                    sPaymentModeValidation &= FrontObject.FixJSText(Trim(dt_PaymentMode.Rows(i).Item("Descr"))) & "~"
                    sPaymentModeValidation &= Trim(dt_PaymentMode.Rows(i).Item("ID")) & "~"
                    sPaymentModeValidation &= Val(dt_PaymentMode.Rows(i).Item("Numval1")) & "~"
                    sPaymentModeValidation &= Val(dt_PaymentMode.Rows(i).Item("Numval2")) & "~"
                    sPaymentModeValidation &= Val(dt_PaymentMode.Rows(i).Item("Numval3")) & "~"
                Next
            End If
            sbScript.Append(" var PaymentModeList,PaymentModeValidation;  " & vbNewLine)
            sbScript.Append(" PaymentModeList='" & sPaymentModeArray & "'; " & vbNewLine)
            sbScript.Append(" PaymentModeValidation='" & sPaymentModeValidation & "'; " & vbNewLine)
            sbScript.Append("  FillComboStringByID('cboPaymentMode', PaymentModeList, 'hdPaymentModeID', '--SELECT--'); " & vbNewLine)
            '---------------------FOR PAYMENT MODE IN ADVANCE PAYMENT------------------

            ' -------------------- Claim Settle -------------------------------------------  
            sbScript.Append(" function SelectClaimSettle_Help(jPOID) {" & vbNewLine)
            sbScript.Append("   var strsearch =" & Chr(34) & "CustomerID='" & dtHdr.Rows(0).Item("CustomerID") & "'" & Chr(34) & ";" & vbNewLine)
            sbScript.Append("   strsearch += " & Chr(34) & " AND ClaimHdr.pRowID not in (" & _
                                "Select ClaimPOCommitmentDtl.ClaimHdrID From ClaimPOCommitmentDtl Where ClaimPOCommitmentDtl.ClaimHdrID = ClaimHdr.pRowID And ClaimPOCommitmentDtl.POID='" & Chr(34) & "+jPOID +" & Chr(34) & "'" & _
                                ")" & Chr(34) & "; " & vbNewLine)
            sbScript.Append("   SetValueByID('txtSelectClaimSettlePOID','',jPOID);" & vbNewLine)
            sbScript.Append("   jsOpenHelp('280', 'txtSelectClaimSettleText', 'txtSelectClaimSettleID', 'btnClaimSettle_OnSelected', strsearch, -1, 1);" & vbNewLine)
            sbScript.Append(" } " & vbNewLine)

            sbScript.Append("function SelectClaimSettle_Add() { " & vbNewLine)
            sbScript.Append("  if(IsBlank(GetValueByID('txtSelectClaimSettlePOID')) || IsBlank(GetValueByID('txtSelectClaimSettleText'))) return;" & vbNewLine)
            sbScript.Append("  var sPOID, sClaimHdrID, sClaimHdrNo;" & vbNewLine)
            sbScript.Append("  sClaimHdrNo = strTrans(GetValueByID('txtSelectClaimSettleText'),'//','/');" & vbNewLine)
            If Not blnAdvancedMode Then
                sbScript.Append("  sClaimHdrID = strTrans(GetValueByID('txtSelectClaimSettleID'),'//','/');" & vbNewLine)
            Else
                sbScript.Append("  sClaimHdrID = strTrans(GetValuetxtSelectClaimSettleIDByID(''),'//','/');" & vbNewLine)
            End If
            sbScript.Append("  sPOID = strTrans(GetValueByID('txtSelectClaimSettlePOID'),'//','/');" & vbNewLine)
            sbScript.Append("  SetValueByID('txtSelectClaimSettleText','','');" & vbNewLine)
            sbScript.Append("  SetValueByID('txtSelectClaimSettleID','','');" & vbNewLine)
            sbScript.Append("  SetValueByID('txtSelectClaimSettlePOID','','');" & vbNewLine)
            sbScript.Append("  CallForm('CLM',sClaimHdrID,sPOID);" & vbNewLine)
            'sbScript.Append("  jsCallMasterForm('CLAIM', sClaimHdrID);" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            ' -----------------------------------------------------------------------------
            sbScript.Append("function AdvanceChecked()" & vbNewLine)
            sbScript.Append("{" & vbNewLine)
            sbScript.Append(" alert('working');" & vbNewLine)
            sbScript.Append(" var chk=document.getElementById('ChkAPayment');" & vbNewLine)
            sbScript.Append(" var txtchk=document.getElementById('hdPaymentSelect'); " & vbNewLine)
            sbScript.Append(" if (chk.checked == true ) " & vbNewLine)
            sbScript.Append(" { " & vbNewLine)
            sbScript.Append(" txtchk.value=1; " & vbNewLine)
            sbScript.Append(" } " & vbNewLine)
            sbScript.Append(" else " & vbNewLine)
            sbScript.Append(" { " & vbNewLine)
            sbScript.Append(" txtchk.value=0; " & vbNewLine)
            sbScript.Append(" } " & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))

            '' ----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
        Protected Sub DisplayAdvancePayment(ByVal sSectionName As String, ByVal sSectionHeading As String)
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'> ")

            Response.Write("<tr height='24x'>")
            Response.Write("<td class='questext2 BorderRight BorderTop BorderLeft'>")
            Response.Write("&nbsp;Payment Mode")
            Response.Write("</td>")
            Response.Write("<td class='BorderRight BorderTop'>")
            Response.Write("<select id='cboPaymentMode' name='cboPaymentMode' class='InputBorder questext2' style='width: 53%; font-size: x-small; height: 22px; visibility: visible;' onchange=javascript:SetComboBoxByID('" & "cboPaymentMode" & "','" & "hdPaymentModeID" & "');>")
            Response.Write("</select>")
            Response.Write("<input type='hidden' name='hdPaymentModeID' id='hdPaymentModeID' value='" & Trim(dtHdr.Rows(0).Item("AdvPayment_ID")) & "' />")
            Response.Write("</td>")
            ' Response.Write("</tr>")

            ' Response.Write("<tr height='24'>")
            Response.Write("<td class='questext2 BorderRight BorderTop BorderLeft'>")
            Response.Write("&nbsp;Ref No:")
            Response.Write("</td>")
            Response.Write("<td class='BorderRight BorderTop'>")

            Response.Write("<input type='text' name='txtAPaymentNo' id='txtAPaymentNo' value='" & Trim(dtHdr.Rows(0).Item("AdvPayment_No")) & "' class='InputBorder questext2' style='width: 50%;' " + IIf(intMode > 0, "", "Readonly") + " maxlength='20' />")

            Response.Write("</td>")
            ' Response.Write("</tr>")

            ' Response.Write("<tr height='24'>")
            Response.Write("<td class='questext2 BorderRight BorderTop BorderLeft'>")
            Response.Write("&nbsp;Ref Name:")
            Response.Write("</td>")
            Response.Write("<td class='BorderRight BorderTop'>")

            Response.Write("<input type='text' name='txtAPaymentName' id='txtAPaymentName' value='" & Trim(dtHdr.Rows(0).Item("AdvPayment_Name")) & "' class='InputBorder questext2' " + IIf(intMode > 0, "", "Readonly") + " style='width: 50%;' maxlength='20' />")

            Response.Write("</td>")
            ' Response.Write("</tr>")

            'Response.Write("<tr height='24'>")
            Response.Write("<td class='questext2 BorderRight BorderTop BorderLeft'>")
            Response.Write("&nbsp;Payment Date:")
            Response.Write("</td>")
            Response.Write("<td class='BorderRight BorderTop'>")

            Response.Write(FrontObject.GetC1DateTextHTML("txtAPaymentDate", "hdAPaymentDate", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("AdvPayment_Date")), True, intMode > 0, ImgTitle:="Payment Date", TxtTitle:="Payment Date"))
            Response.Write("</td>")
            If blnAdvance Then
                Response.Write("<td class='questext2 BorderRight BorderTop BorderLeft'>")
                Response.Write("&nbsp;Status:")
                Response.Write("</td>")
                Response.Write("<td class='BorderRight BorderTop'>")

                Response.Write("<input type='text' name='txtPaymentStatus' id='txtPaymentStatus' value='" & Trim(dtHdr.Rows(0).Item("advPayment_Status")) & "' class='InputBorder questext2' Readonly style='width: 50%;' maxlength='20' />")
                Response.Write("</td>")
            End If
            Response.Write("</tr>")
            Response.Write("</table>")
        End Sub
        Private Sub LoadPaymentMode()
            strQry = "Select Isnull(MainDescr,'') As Descr,pGenRowID As ID,Numval1,Numval2,Numval3 from GenMSt Where GenID='110' Order By Isnull(MainDescr,'') "
            DataSet = CommonFxn.GetData(strQry)
            If IsNothing(DataSet) Then Exit Sub
            dt_PaymentMode = DataSet.Tables(0)
        End Sub

#End Region


        'Agent Select Banding Start
        Public Sub DisplayAgentCommission()
            ' If Not blnOnSiteTest OrElse IsNothing(dtNominatedAlliances) Then Return
            Dim strValue As String
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "NominatedAlliances")

            ' ================= Table Caption =======================================================
            Response.Write("<table name='exHdrNominatedAlliances' id='exHdrNominatedAlliances' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "NominatedAlliances" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgNominatedAlliances' id='exImgNominatedAlliances' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='4' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='NominatedAlliance' name='NominatedAlliance' " _
                        & " href='javascript:ShowTree(" & Chr(34) & "NominatedAlliances" & Chr(34) & ")' " _
                        & " class='questions Bold SmallCaps'>")
            'Response.Write(DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "51~155"))
            If Not IsNothing(dtNominatedAlliances) Then If dtNominatedAlliances.Rows.Count > 0 Then Response.Write(" [" & Format(dtNominatedAlliances.Rows.Count, "##,##0") & "]")
            Response.Write("</a>")

            Response.Write("<input type='button' name='btnNominatedAlliances_AddRow' id='btnNominatedAlliances_AddRow' onclick='NominatedAlliances_HelpSelected()' style='width:0px;height:0px;visibility:hidden' />")
            Response.Write("<input type='hidden' name='hdNominatedAlliances_AddRowDs' id='hdNominatedAlliances_AddRowDs' />")
            Response.Write("<input type='hidden' name='hdNominatedAlliances_AddRowID' id='hdNominatedAlliances_AddRowID' />")
            Response.Write("<input type='hidden' name='hdNominatedAlliances_Save' id='hdNominatedAlliances_Save' />")

            Response.Write("</td>")
            ' ----- Save Button -------------------------------------------
            Response.Write("<td nowrap align='right' valign='middle' class='BorderTopSilver BorderRightSilver'>")
            If intMode > 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none; float:right;' type='button' value='Save' onclick='javascript:ClickServerSideButton(" & Chr(34) & btnSubmit.ClientID & Chr(34) & ")'/>")

            Response.Write("</td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            'Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Select</a>&nbsp;")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "NominatedAlliances" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")


            Response.Write("</tr>")

            Response.Write("<tr name='exNominatedAlliances' id='exNominatedAlliances' style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "' height='25'>")

            Response.Write("<td colspan='10' class='BorderLeftSilver BorderRightSilver'>")
            Response.Write("<table id='NominatedAlliances_Table' name='NominatedAlliances_Table' cellspacing='0' cellpadding='0' width='100%' border='0' borderColor='silver'></table>")
            Response.Write("</td></tr>")
            Response.Write("<tr><td colspan='10' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub

        'Agent Select Banding End
#Region "FillAgentCommissionDetails"
        Private Sub FillAgentCommissionDetails()
            Dim Qrys As String
            Dim Drow As DataRow
            'Qrys = "SELECT distinct SO.pRowID as ID,LiasionAgency,LTRIM(RTRIM(AgentCommissionTypeId)) AS SubID,AgentSalesCommission,AHE.pRowID,SO.recEnable From SetAgentandCommissionForPO SO  LEFT JOIN AssoHeaderEx AHE ON AHE.pRowID=So.LiasionAgency where SO.POID = '" & Trim(strpRowID) & "' "
            Qrys = "SELECT distinct CCS.pRowID as ID,CCS.Item,LiasionAgency, LTRIM(RTRIM(AgentCommissionTypeId)) AS SubID,AgentSalesCommission,CCS.Total, AHE.pRowID,CCS.recEnable From CalculationCommissionSetup CCS LEFT JOIN AssoHeaderEx AHE ON AHE.pRowID=CCS.LiasionAgency where CCS.POID = '" & Trim(strpRowID) & "' "
            DataSet = CommonFxn.GetData(Qrys)
            AgentDetails = DataSet.Tables(0)

            If AgentDetails.Rows.Count = 0 Then
                strpRowID = ""
                intMode = 1
                Drow = AgentDetails.NewRow()
                Drow.Item("recEnable") = 1
                AgentDetails.Rows.Add(Drow)
                ViewState("Curtbl") = AgentDetails
            Else
                'strEmpType = EmployeeTable.Rows(0).Item("ContactType")
            End If
            LoadAgentCommissionType()
            LoadAgent()
            BindItemCode()
            BindGridview(AgentDetails)
        End Sub
#End Region

        Protected Sub BindGridview(AgentDetails As DataTable)
            If AgentDetails.Rows.Count = 0 Then
                Dim dt As New DataTable()
                dt.Columns.Add("pRowid", GetType(Integer))
                dt.Columns.Add("LiasionAgency", GetType(String))
                dt.Columns.Add("AgentType", GetType(String))
                dt.Columns.Add("SalesCommission", GetType(String))
                Dim dr As DataRow = dt.NewRow()
                dr("PRowid") = 1
                dr("LiasionAgency") = String.Empty
                dr("AgentType") = String.Empty
                dr("SalesCommission") = String.Empty
                dt.Rows.Add(dr)
                ViewState("Curtbl") = dt
                gvDetails.DataSource = dt
                gvDetails.DataBind()
            Else
                gvDetails.DataSource = AgentDetails
                ViewState("Curtbl") = AgentDetails
                gvDetails.DataBind()
            End If
        End Sub

        Private Sub AddNewRow()
            Dim rowIndex As Integer = 0
            strpRowID = Request("pRowId")

            Dim dt As DataTable = DirectCast(ViewState("Curtbl"), DataTable)
            Dim drCurrentRow As DataRow = Nothing
            If dt IsNot Nothing Then
                If dt.Rows.Count > 0 Then
                    For i As Integer = 1 To gvDetails.Rows.Count
                        Dim ddlAgency As DropDownList = DirectCast(gvDetails.Rows(rowIndex).Cells(1).FindControl("ddlAgency"), DropDownList)
                        Dim ddlSaleCommissiontype As DropDownList = DirectCast(gvDetails.Rows(rowIndex).Cells(1).FindControl("ddlSaleCommissiontype"), DropDownList)
                        Dim ddlItem As DropDownList = DirectCast(gvDetails.Rows(rowIndex).Cells(1).FindControl("ddlItem"), DropDownList)
                        Dim txtCommission As TextBox = DirectCast(gvDetails.Rows(rowIndex).Cells(2).FindControl("txtCommission"), TextBox)
                        Dim txtAmount As TextBox = DirectCast(gvDetails.Rows(rowIndex).Cells(2).FindControl("txtAmount"), TextBox)

                        dt.AcceptChanges()
                        If ddlAgency.SelectedValue.ToString().ToUpper() <> "PLEASE SELECT AGENT/BUYER" Then
                            drCurrentRow = dt.NewRow()
                            drCurrentRow("pRowid") = i + 1
                            dt.Rows(i - 1)("pRowID") = ddlAgency.SelectedValue.ToString()
                            dt.Rows(i - 1)("SubId") = ddlSaleCommissiontype.SelectedValue.ToString()
                            dt.Rows(i - 1)("Item") = ddlItem.SelectedValue.ToString()

                            If txtCommission.Text > " " Then
                                dt.Rows(i - 1)("AgentSalesCommission") = txtCommission.Text
                                dt.Rows(i - 1)("Total") = txtAmount.Text
                            End If

                            rowIndex += 1
                            dt.Rows.Add(drCurrentRow)
                        End If

                        'Exit For
                    Next
                    ViewState("Curtbl") = dt
                    gvDetails.DataSource = dt
                    gvDetails.DataBind()
                End If
            End If


            SetOldData()
        End Sub
        Private Sub SetOldData()
            Dim rowIndex As Integer = 0
            If ViewState("Curtbl") IsNot Nothing Then
                Dim dt As DataTable = DirectCast(ViewState("Curtbl"), DataTable)
                If dt.Rows.Count > 0 Then
                    For i As Integer = 0 To dt.Rows.Count - 1

                        Dim ddlAgency As DropDownList = DirectCast(gvDetails.Rows(rowIndex).Cells(1).FindControl("ddlAgency"), DropDownList)
                        Dim ddlSaleCommissiontype As DropDownList = DirectCast(gvDetails.Rows(rowIndex).Cells(1).FindControl("ddlSaleCommissiontype"), DropDownList)
                        Dim ddlItem As DropDownList = DirectCast(gvDetails.Rows(rowIndex).Cells(1).FindControl("ddlItem"), DropDownList)

                        ddlItem.SelectedValue = dt.Rows(i)("Item").ToString()
                        ddlAgency.SelectedValue = dt.Rows(i)("pRowID").ToString()
                        ddlSaleCommissiontype.SelectedValue = dt.Rows(i)("SubID").ToString()

                        If ddlAgency.SelectedValue.ToString().ToUpper() <> "PLEASE SELECT AGENT/BUYER" Then
                            Dim txtCommission As TextBox = DirectCast(gvDetails.Rows(rowIndex).Cells(1).FindControl("txtCommission"), TextBox)
                            txtCommission.Text = dt.Rows(i)("AgentSalesCommission").ToString()

                            Dim txtAmount As TextBox = DirectCast(gvDetails.Rows(rowIndex).Cells(1).FindControl("txtAmount"), TextBox)
                            txtAmount.Text = dt.Rows(i)("Total").ToString()
                        End If



                        rowIndex += 1
                    Next
                End If
            End If
        End Sub

        Protected Sub btnAdd_Click(ByVal sender As Object, ByVal e As EventArgs)
            AddNewRow()
        End Sub


#Region "LoadAgent"
        Public Sub LoadAgent()
            Dim strQry As String
            strpRowID = Trim(Request("pRowID"))
            'strQry = "Select pRowID,Name from AssoHeaderEx where AssociateTypeID='21'"
            strQry = "Select AHE.pRowID as pRowID, AHE.Name as Name From SetAgentandCommissionForPO SAC LEFT JOIN AssoHeaderEx AHE ON AHE.pRowID=SAC.LiasionAgency where POID = '" & Trim(strpRowID) & "' "
            DataSetAgent = CommonFxn.GetData(strQry)
        End Sub
#End Region

#Region "LoadAgentCommissionType"
        Public Sub LoadAgentCommissionType()
            Dim strQry As String
            strQry = "Select SubID, SubDescr FROM Sysdata22 where GENID=103 Order By SubId"
            DatasetSaleCommissionType = CommonFxn.GetData(strQry)
        End Sub
#End Region
        Protected Sub OnRowDataBound(ByVal sender As Object, ByVal e As GridViewRowEventArgs)
            If (e.Row.RowType = DataControlRowType.DataRow) Then
                Dim Index As Integer = e.Row.RowIndex
                'Find the DropDownList in the Row

                Dim ddlAgency As DropDownList = CType(e.Row.FindControl("ddlAgency"), DropDownList)
                ddlAgency.DataSource = DataSetAgent
                ddlAgency.DataTextField = "Name"
                ddlAgency.DataValueField = "pRowID"
                ddlAgency.DataBind()

                Dim txtCommission As TextBox = CType(e.Row.FindControl("txtCommission"), TextBox)
                Dim txtAmount As TextBox = CType(e.Row.FindControl("txtAmount"), TextBox)

                Dim ddlSaleCommissiontype As DropDownList = CType(e.Row.FindControl("ddlSaleCommissiontype"), DropDownList)
                ddlSaleCommissiontype.DataSource = DatasetSaleCommissionType
                ddlSaleCommissiontype.DataTextField = "SubDescr"
                ddlSaleCommissiontype.DataValueField = "SubID"
                ddlSaleCommissiontype.DataBind()

                Dim ddlItem As DropDownList = CType(e.Row.FindControl("ddlItem"), DropDownList)
                ddlItem.DataSource = DatasetBindItem
                ddlItem.DataTextField = "ItemSet"
                ddlItem.DataValueField = "ItemID"
                ddlItem.DataBind()
                ddlItem.Items.Insert(0, New ListItem("Please select Sale Item"))

                If AgentDetails IsNot Nothing Then
                    If AgentDetails.Rows.Count > 0 Then
                        If AgentDetails.Rows(Index)("pRowID").ToString() <> "" Then

                            'ddlAgency.Items.FindByValue(AgentDetails.Rows(Index)("pRowID")).Selected = True
                            ddlSaleCommissiontype.Items.FindByValue(AgentDetails.Rows(Index)("SubID")).Selected = True
                            ddlItem.Items.FindByValue(AgentDetails.Rows(Index)("Item")).Selected = True
                            txtCommission.Text = AgentDetails.Rows(Index)("AgentSalesCommission")
                            txtAmount.Text = AgentDetails.Rows(Index)("Total")

                        Else
                            ddlAgency.Items.Insert(0, New ListItem("Please select Agent/Buyer"))
                            ddlSaleCommissiontype.Items.Insert(0, New ListItem("Please select Sale Commission"))
                        End If
                    Else
                        ddlAgency.Items.Insert(0, New ListItem("Please select Agent/Buyer"))
                        ddlSaleCommissiontype.Items.Insert(0, New ListItem("Please select Sale Commission"))
                    End If
                Else
                    ddlAgency.Items.Insert(0, New ListItem("Please select Agent/Buyer"))
                    ddlSaleCommissiontype.Items.Insert(0, New ListItem("Please select Sale Commission"))

                End If

            End If
        End Sub

        Protected Sub gvDetails_RowDeleting(ByVal sender As Object, ByVal e As GridViewDeleteEventArgs)
            If ViewState("Curtbl") IsNot Nothing Then
                Dim dt As DataTable = DirectCast(ViewState("Curtbl"), DataTable)
                Dim drCurrentRow As DataRow = Nothing
                Dim rowIndex As Integer = Convert.ToInt32(e.RowIndex)
                If dt.Rows.Count > 1 Then
                    dt.Rows.Remove(dt.Rows(rowIndex))
                    drCurrentRow = dt.NewRow()
                    ViewState("Curtbl") = dt
                    gvDetails.DataSource = dt
                    gvDetails.DataBind()
                    For i As Integer = 0 To gvDetails.Rows.Count - 2
                        gvDetails.Rows(i).Cells(0).Text = Convert.ToString(i + 1)
                    Next
                    SetOldData()
                End If
            End If
        End Sub

#Region "btnSaveAgentDeatils"
        Private Sub SaveAgentCommissionMaster()
            Dim strAgentDeatilsQry As String
            Dim strNewID As String
            For Each row As GridViewRow In gvDetails.Rows
                Dim ddlAgency As DropDownList = (TryCast(row.FindControl("ddlAgency"), DropDownList))
                Dim ddlSaleCommissiontype As DropDownList = (TryCast(row.FindControl("ddlSaleCommissiontype"), DropDownList))
                Dim ddlItem As DropDownList = (TryCast(row.FindControl("ddlItem"), DropDownList))
                Dim txtCommission As TextBox = CType(row.FindControl("txtCommission"), TextBox)
                Dim txtAmount As TextBox = CType(row.FindControl("txtAmount"), TextBox)
                strNewID = CommonFxn.GenerateNewID("SetAgentandCommissionForPO")
                strAgentDeatilsQry = " EXEC Insert_CalculationCommissionSetup @pRowID='" & strNewID & "', @LocID='" & CommonFxn.ApplicationValues.Item("Location") & "',@POID='" & strpRowID & "',@Item='" & ddlItem.SelectedValue & "' , @LiasionAgency='" & ddlAgency.SelectedValue & "' , @AgentCommissionTypeId= '" & ddlSaleCommissiontype.SelectedValue & "',@AgentSalesCommission= '" & txtCommission.Text & "',@Total= '" & txtAmount.Text & "',  @recEnable=1, @recUser='" & CommonFxn.User.ID & "', @recDt= ''"
                If CommonFxn.ExecuteQuery(strAgentDeatilsQry, strpRowID, "Insertion", "pRowID") < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not Agent Commission Details!!")
                    Exit Sub
                End If
            Next

        End Sub
#End Region

#Region "FillAgentCommissionDetailsWithProwid"
        Private Sub FillAgentCommissionDetailsWithProwid()
            Dim Qrys As String
            Qrys = "SELECT distinct SO.pRowID as ID,LiasionAgency,AgentCommissionTypeId SubID,AgentSalesCommission,AHE.pRowID,SO.recEnable From SetAgentandCommissionForPO SO  LEFT JOIN AssoHeaderEx AHE ON AHE.pRowID=So.LiasionAgency where SO.pRowID = '" & Trim(strpRowID) & "' "
            DataSet = CommonFxn.GetData(Qrys)
            AgentDetails = DataSet.Tables(0)
            If AgentDetails.Rows.Count > 0 Then
                AgentDetails.AcceptChanges()
                gvDetails.DataSource = AgentDetails
                gvDetails.DataBind()

            Else
            End If
        End Sub
#End Region

#Region "BindItemCode"
        Public Sub BindItemCode()
            strpRowID = Trim(Request("pRowID"))
            Dim strQry As String
            strQry = "Select hdr.pRowID,PoHdr.pRowID as ItemID,pohdr.ItemSet From POHdr hdr inner JOIN POItemHdr pohdr on pohdr.POID = hdr.pRowID where hdr.pRowID = '" & Trim(strpRowID) & "' "
            DatasetBindItem = CommonFxn.GetData(strQry)
        End Sub

#End Region

        Protected Sub ddlAgency_SelectedIndexChanged(sender As Object, e As System.EventArgs) Handles gvDetails.SelectedIndexChanged
            Dim StrddlAgency As String
            Dim StrddlItem As String
            Dim StrtxtCommission As String
            Dim TotalAmount As String
            Dim strQry As String
            Dim dTotal As Double, NetAmount As Double
            For Each row As GridViewRow In gvDetails.Rows
                Dim ddlAgency As DropDownList = (TryCast(row.FindControl("ddlAgency"), DropDownList))
                Dim ddlItem As DropDownList = (TryCast(row.FindControl("ddlItem"), DropDownList))
                Dim ddlSaleCommissiontype As DropDownList = (TryCast(row.FindControl("ddlSaleCommissiontype"), DropDownList))

                Dim txtCommission As TextBox = CType(row.FindControl("txtCommission"), TextBox)
                Dim txtAmount As TextBox = CType(row.FindControl("txtAmount"), TextBox)

                Dim strQryCommission As String
                Dim strQryAgentCommissionTypeId As String

                StrddlAgency = ddlAgency.SelectedValue
                StrddlItem = ddlItem.SelectedValue
                If ddlAgency.SelectedValue.ToString().ToUpper() <> "PLEASE SELECT AGENT/BUYER" Then
                    strQryCommission = "Select AgentCommissionTypeId, AgentSalesCommission,0 as Total From SetAgentandCommissionForPO where POID = '" & Trim(strpRowID) & "' and LiasionAgency= '" & ddlAgency.SelectedValue.ToString() & "' "
                    DatasetCommission = CommonFxn.GetData(strQryCommission)
                    DatasetCommissionDT = DatasetCommission.Tables(0)
                    StrtxtCommission = Trim(DatasetCommissionDT.Rows(0).Item("AgentSalesCommission"))

                    If DatasetCommissionDT.Rows.Count > 0 Then
                        strQryAgentCommissionTypeId = "Select sd.SubDescr From SetAgentandCommissionForPO SACF left join  Sysdata22 sd on sd.SubID= SACF.AgentCommissionTypeId where SACF.POID = '" & Trim(strpRowID) & "' and SACF.LiasionAgency= '" & ddlAgency.SelectedValue.ToString() & "' and sd.GenID=103 "
                        DatasetAgentCommissionTypeId = CommonFxn.GetData(strQryAgentCommissionTypeId)
                        ddlSaleCommissiontype.DataSource = DatasetAgentCommissionTypeId
                        ddlSaleCommissiontype.DataTextField = "SubDescr"
                        ddlSaleCommissiontype.DataValueField = "SubDescr"
                        ddlSaleCommissiontype.DataBind()
                    End If
                   
                    strQry = "Select (Hdr.Qty * ISNULL(Hdr.AvgPrice,Hdr.Price)) As ItemAmount From POItemHdr Hdr where pRowID = '" & Trim(StrddlItem) & "' "
                    DatasetTotalAmount = CommonFxn.GetData(strQry)
                    DatasetTotalAmountDT = DatasetTotalAmount.Tables(0)

                    If DatasetTotalAmountDT.Rows.Count > 0 Then

                        Dim OneItemAmount As String = Trim(DatasetTotalAmountDT.Rows(0).Item("ItemAmount"))
                        TotalAmount = (StrtxtCommission / 100) * OneItemAmount
                        txtAmount.Text = TotalAmount
                        txtCommission.Text = StrtxtCommission
                        For index = 0 To DatasetTotalAmountDT.Rows.Count - 1
                            dTotal += TotalAmount
                            txtTtotalAmount.Text = dTotal
                        Next


                        'Select Case strAgentCommissionTypeId
                        '    Case "01"
                        '        ' Case 01.

                        '    Case "02"

                        '        Dim OneItemAmount As String = Trim(DatasetTotalAmountDT.Rows(0).Item("ItemAmount"))
                        '        TotalAmount = (StrtxtCommission / 100) * OneItemAmount
                        '        txtAmount.Text = TotalAmount / 2
                        '        txtCommission.Text = StrtxtCommission

                        '    Case "03"
                        '        ' Case 01.

                        '    Case "04"
                        '        ' Case 01.

                        'End Select

                    End If
                End If

            Next
        End Sub

    End Class

End Namespace


