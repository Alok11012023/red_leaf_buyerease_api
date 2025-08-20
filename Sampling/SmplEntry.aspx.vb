Namespace BuyerEaseBH


    Partial Class SmplEntry
        Inherits System.Web.UI.Page

        Public ds As DataSet
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass

        Public dtHdr, dtDtl, dtSpecs, dtProdSpecs, dtImage, dtColor, dtComponentList, dtCritical, dtSize, dtMPack, dtCancelReason, dtFormConfig, dtPriceComp, dtCostsheet, dtSampleSellingPrice, dtCmb20, dtCmb40, dtCmb40HQ, dtComponentSource As DataTable

        Public strOptionID, strpRowID, strQry, strAuditLog, strHelpAnchor, strValue, strMaterialIDs, strSizeCombo As String

        Public intDtFormat, intMode, intCloseMe, intSamplingPriceValidity, IsColor, IsSize, IsBOMColorSizeApplicability, intPackCalculation, intAdvField, intPallet, IsTabView, intThemeHelp, IntDesigner, IsVerify As Integer

        Public blnCanPlanOnHoliday, blnRefresh, IsStillAdding, blnEdit, blnEditVendor, blnEditCritical, blnApprove, blnPaymentType, _
            blnDelete, blnEditPriceQuote, blnEditImage, blnEditTechnicalSpecs, blnLogistics, blnVendorPriceQuote, _
            blnEditCostsheet, blnViewCostsheet, blnShowCustomer, blnShowVendor, IsAbbrv, blnContainerCapacity, blnDisplayBlncQty, blnVerify As Boolean
        Public blnRoolandplicy, blnLogisticFromItem, blnAdvanceMode As Boolean
        Public intExShowNoShow, intExShowSampleHeader, intExShowAdvfield As FrontCommon.FormContentShow
        Dim blnVendorsOverhead, blnCourierDtl As Boolean
        Public strCourierDtl As String = "CourierSection"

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

#Region " Form Load "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here
            Ajax.Utility.RegisterTypeForAjax(GetType(SmplEntry))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)

            intAdvField = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~35")) ''Added By Niraj For Advance Field
            intPallet = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~13")) ''Added By Niraj For Pallet in Logistic
            intThemeHelp = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~13~10")) ''Added By Niraj For Vendor AutoComplete
            IntDesigner = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~13~11")) ''Added By Niraj For Designer/Mr Designer AutoComplete 14 Mar 2015

            IsBOMColorSizeApplicability = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~43"))
            blnContainerCapacity = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~61")) > 0
            blnDisplayBlncQty = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~13~56")) > 0
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strpRowID = Trim(Request("pRowID"))

            If Trim(Request("hdSRRowID")) <> "" Then strpRowID = Trim(Request("hdSRRowID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)
            blnCanPlanOnHoliday = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~22"))
            intPackCalculation = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~48"))
            IsAbbrv = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~55")) > 0
            blnLogisticFromItem = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~71")) > 0
            intThemeHelp = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~13~10")) ''Added By Niraj For Vendor AutoComplete  27 May 2015
            blnAdvanceMode = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~71")) > 0
            'blnPaymentType = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~13~58")) > 0
            blnPaymentType = False
            If Not LoadDataTables() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            ErrorCode2Msg()

            btnDelete.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to DELETE the SR No. " & Chr(34) & FrontObject.removeZeros(dtHdr.Rows(0).Item("pRowID"), 3) & Chr(34) & "',20)")
            Me.Title = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01")
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("SAMPLEENTRY")
            If (CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~56") = 1) Then IsTabView = FrontObject.GetTabConfig("SAMPLEENTRY")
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
#End Region

#Region " Load Data "
        Private Function LoadDataTables() As Boolean
            Dim drow, d20row, d40row, d40HQrow As DataRow

            intSamplingPriceValidity = Val(FrontObject.RetrieveInfo("CompanyMaster", "1=1", "SamplingPriceValidity"))
            If blnLogisticFromItem Then


                ' ======= Load Sample Request Header Record =======================================================
                strQry = " Select SmplR.pRowID, SmplR.Status, SmplR.Remarks, " & _
                    " ISNULL(SmplR.MRTeam,'') as MRTeam, ISNULL(umMR.UserName,'') as MR, " & _
                    " ISNULL(SmplR.TeamID,'') as TeamID, ISNULL(Team.TeamDescr,'') as Team, " & _
                    " ISNULL(SmplR.QRID, '') as QRID, ISNULL(SmplR.QPAID,'') as QPAID, " & _
                    " ISNULL(SmplR.LRID, '') as LRID, " & _
                    " ISNULL(SmplR.DesignerTeamID,'') As DesignerTeamID, ISNULL(SmplR.DesignerID,'') As DesignerID, ISNULL(SmplR.DesignerDescr,'') As DesignerDescr,  " & _
                    " ISNULL(SmplR.VendorID1,'') As VendorID1, ISNULL(SmplR.VendorID, '') As VendorID, ISNULL(SmplR.VenMerchID,'') as VenMerchID, " & _
                    " ISNULL(Ven.DisplayName,'') as Vendor, ISNULL(Ven.Abbrv,'') as VendorAbbrv, " & _
                    " ISNULL(SmplR.SeasonID,'') as SeasonID, ISNULL(GenSeason.MainDescr,'') as SeasonDescr, ISNULL(SmplR.POSeasonID,'') as POSeasonID, " & _
                    " IsNulL(SmplR.VendorID2,'') As VendorID2, ISNULL(Ven2.DisplayName,'') as Vendor2, " & _
                    " SmplR.ItemID, ItemMst.ItemNo, ItemMst.IntroBy, ItemMst.IntroCode, 0 as itemDirty, " & _
                    " ISNULL(SmplR.ColorID,'') As ColorID, ISNULL(GenColor.MainDescr,'') As ColorDescr, " & _
                    " ISNULL(ItemMst.SizeGroupID, '') As SizeGroupID, ISNULL(GenSizeGroup.MainDescr, '')  As SizeGroupDescr, ISNULL(SmplR.SizeID, '') As SizeID, " & _
                    " ISNULL(ItemMst.ProdID,'') As ProductID, ISNULL(gdProd.numVal2, 0) As ColorApplicable, ISNULL(gdProd.numVal3, 0) As SizeApplicable, " & _
                    " SmplR.ItemDescr, SmplR.CustomerID, ISNULL(SmplR.CustDeptID,'') As CustDeptID, " & _
                    " ISNULL(SmplR.CustBuyerID,'') as CustBuyerID, ISNULL(SmplR.SampleTypeID,'') as SampleTypeID, " & _
                    " ISNULL(SmplR.IsPriceOkay,0) As IsPriceOkay, " & _
                    " ISNULL(SmplR.CurrencyID,'') as CurrencyID, ISNULL(SmplR.INRAmount,'0') As INRAmount, ISNULL(SmplR.PriceTermID,'') as PriceTermID,  ISNULL(SmplR.PaymentTermID,'') as PaymentTermID, " & _
                    " ISNULL(SmplR.PLT,'0') As PLT, ISNULL(SmplR.MOQ,'0') As MOQ," & _
                    " ISNULL(SmplR.ExpOrderQty,0) as ExpOrderQty , ISNULL(SmplR.ExpOrderValue,0) As ExpOrderValue , " & _
                    " SmplR.ExpOrderDt, SmplR.ExpOrderShipDt, " & _
                    " ISNULL(Cust.DisplayName,'') as Customer, ISNULL(Cust.Abbrv,'') as CustomerAbbrv, " & _
                    " ISNULL(SmplR.CustDeptID,'') As DepartmentID, ISNULL(Dept.MainDescr,'') as Department, " & _
                    " ISNULL(SmplR.ThemeID,'') As ThemeID, ISNULL(GenTheme.MainDescr,'') As ThemeDescr, " & _
                    " " & _
                    " ISNULL(SmplR.CustRefNo,'') As CustRefNo, ISNULL(SmplR.VenRefNo,'') As VenRefNo, ISNULL(SmplR.CustRefNo2,'') As CustRefNo2, " & _
                    " ISNULL(SmplR.SampleSubRefID,'') As SampleSubRefID, ISNULL(SmplR.SampleRefOrderNo,'') As SampleRefOrderNo, " & _
                    " SmplR.RecvdDt, SmplR.RqstDT, SmplR.ReqdDt, SmplR.VendorTargetDt, SmplR.PaddingDays, SmplR.TnADays, SmplR.TnAEndDt, " & _
                    " ISNULL(SmplR.SRRateRowID,'') As SRRateRowID, ISNULL(SmplR.SRImageRowID,'') As SRImageRowID, " & _
                    " ISNULL(ItemMst.TnAID,'') As TnAID, ISNULL(TnA.ProdRoute,'') As ProdRoute, " & _
                    " ISNULL(SmplR.PBaseMaterial, ISNULL(ItemMst.BaseMatID,'')) As PBaseMaterial, ISNULL(mmPB.CategoryID,'') As PBaseMaterialCatgID, " & _
                    " ISNULL(ItemMst.ItemBriefDescr,'') As ItemBriefDescr,ISNULL(ItemMst.ItemDescr,'') As ItemDescrItm, " & _
                    " ISNULL(Convert(int,mmPB.ItemTypeID),0) As ItemTypeID, ISNULL(mmPB.ItemDescr,'') As PBaseMaterialDescr, " & _
                    " ISNULL(SmplR.SBaseMaterial,'') As SBaseMaterial, ISNULL(mmSB.ItemDescr,'') As SBaseMaterialDescr, " & _
                    " " & _
                    " SmplR.SampleStatusDescr, SmplR.SmplDescr, SmplR.SmplDimn, SmplR.SmplUPCValue, SmplR.SmplUPC, " & _
                    " ISNULL(SmplR.SmplCBM,0) As SmplCBM, ISNULL(SmplR.SmplWeight,0) As SmplWeight, SmplR.SQty, SmplR.DispatchedQty,Isnull(SmplR.RequestQty,0) as RequestQty, " & _
                    " ISNULL(SmplR.SmplWeightUnit,0) as SmplWeightUnit, " & _
                    " " & _
                    " Case when Isnull(SmplR.ICBM,0)=0 Then Isnull(ItemMst.LCBM,0) ELse Isnull(SmplR.ICBM,0) End As ICBM, Case when Isnull(SmplR.IWt,0)=0 Then Isnull(ItemMst.LWeight,0) ELse Isnull(SmplR.ICBM,0) End As IWt, SmplR.IDimension,CAse When Isnull(SmplR.IDimn,'')='' Then Isnull(ItemMst.IDimn,'') Else Isnull(SmplR.IDimn,'') End As IDimn , " & _
                    " SmplR.ItQtyContainer1, SmplR.ItQtyContainer2, SmplR.ItQtyContainer3, SmplR.ItQtyContainer4, " & _
                    " Case When IsnUll(SmplR.IPQty,0)=0 Then Isnull(ItemMst.IPQty,0) Else IsnUll(SmplR.IPQty,0) End As IPQty,Case When Isnull(SmplR.IPCBM,0)=0 Then Isnull(ItemMst.IPCBM,0) Else SmplR.IPCBM end As IPCBM, Case When Isnull(SmplR.IPWt,0)=0 Then Isnull(ItemMst.IPWt,0) Else Isnull(SmplR.IPWt,0) End As IPWt, Case When Isnull(SmplR.IPDescr,'')='' Then Isnull(ItemMst.IPDescr,'') Else Isnull(SmplR.IPDescr,'') End As IPDescr,CAse When Isnull(SmplR.IPDimn,'')='' Then Isnull(ItemMst.IPDimn,'') Else ISnull(SmplR.IPDimn,'') End As IPDimn ,Case When IsNull(SmplR.IPMargin,'')='' Then ISnull(ItemMst.IPMargin,'') Else IsNull(SmplR.IPMargin,'') End As IPMargin , Case When Isnull(SmplR.IPNo,'')='' Then Isnull(ItemMst.IPNo,'') Else Isnull(SmplR.IPNo,'') End As IPNo,Case When Isnull(SmplR.InnerBarCode,'')='' Then Isnull(ItemMst.InnerBarCode,'') Else Isnull(SmplR.InnerBarCode,'') End As InnerBarCode ,Case When IsNull(SmplR.InnerBarCodeValue,'')='' Then IsNull(ItemMst.InnerBarCodeValue,'') Else IsNull(SmplR.InnerBarCodeValue,'') End As InnerBarCodeValue, ISNULL(SmplR.InnerPly,0) As InnerPly, " & _
                    " CAse When IsNull(SmplR.OPQty,0)=0 Then Isnull(ItemMst.OPQty,0) Else IsNull(SmplR.OPQty,0) End As OPQty ,Case When IsNull(SmplR.OPCBM,0)=0 Then Isnull(ItemMst.OPCBM,0) Else IsNull(SmplR.OPCBM,0) End As OPCBM,Case When Isnull(SmplR.OPWt,0)=0 Then Isnull(ItemMst.OPWt,0) Else Isnull(SmplR.OPWt,0) End As OPWt,Case When Isnull(SmplR.OPDescr,'')='' Then Isnull(ItemMst.OPDescr,'') Else Isnull(SmplR.OPDescr,'') End As OPDescr ,Case When Isnull(SmplR.OPMargin,'')='' Then Isnull(ItemMst.OPMargin,'') Else Isnull(SmplR.OPMargin,'') End As OPMargin,Case When IsNull(SmplR.MstPackBarCode,'')='' Then Isnull(ItemMst.MstPackBarCode,'') Else IsNull(SmplR.MstPackBarCode,'') End As MstPackBarCode,Case When IsNull(SmplR.MstPackBarCodeValue,'')='' Then Isnull(ItemMst.MstPackBarCodeValue,'') Else IsNull(SmplR.MstPackBarCodeValue,'') End As MstPackBarCodeValue , IsNull(SmplR.MasterPly,0) As MasterPly, " & _
                    " Case When ISNULL(SmplR.IDescr,'')='' Then Isnull(ItemMst.IDescr,'') Else ISNULL(SmplR.IDescr,'') End  As IDescr,Case When IsNull(SmplR.MPType,'')='' Then Isnull(ItemMst.MPType,'') Else IsNull(SmplR.MPType,'') End As MPType, " & _
                    " CAse when Isnull(SmplR.PalletQty,'') ='' Then Isnull(ItemMst.PalletQty,'') Else Isnull(SmplR.PalletQty,'') End As PalletQty,Case When IsNull(SmplR.PalletCBM,'')='' Then IsNull(ItemMst.PalletCBM,'') Else IsNull(SmplR.PalletCBM,'') End As PalletCBM,Case When IsnUll(SmplR.PalletWt,'')='' Then Isnull(ItemMst.PalletWt,'') Else IsnUll(SmplR.PalletWt,'') End As PalletWt,Case When IsNull(SmplR.PalletDescr,'')='' THen Isnull(ItemMst.PalletDescr,'') Else IsNull(SmplR.PalletDescr,'') End As PalletDescr,Case When Isnull(SmplR.PalletDimn,'')='' Then Isnull(ItemMst.PalletDimn,'') Else Isnull(SmplR.PalletDimn,'') End As PalletDimn ,Case When Isnull(SmplR.PalletBarCode,'')='' Then Isnull(ItemMst.PalletBarCode,'') Else Isnull(SmplR.PalletBarCode,'') End As PalletBarCode,Case When Isnull(SmplR.PalletBarCodeValue,'0')='0' Then IsNull(ItemMst.PalletBarCode,'0') Else Isnull(SmplR.PalletBarCodeValue,'0') End As PalletBarCodeValue, " & _
                    " Case When Isnull(SmplR.Min_20Ft,'')='' Then Isnull(ItemMst.Min_20Ft,'') else Isnull(SmplR.Min_20Ft,'') End As Min_20Ft," & _
                    " Case When Isnull(SmplR.Max_20Ft,'')='' Then Isnull(ItemMst.Max_20Ft,'') else Isnull(SmplR.Max_20Ft,'') End As Max_20Ft," & _
                    " Case When Isnull(SmplR.Min_40Ft,'')='' Then Isnull(ItemMst.Min_40Ft,'') else Isnull(SmplR.Min_40Ft,'') End As Min_40Ft," & _
                    " Case When Isnull(SmplR.Max_40Ft,'')='' Then Isnull(ItemMst.Max_40Ft,'') else Isnull(SmplR.Max_40Ft,'') End As Max_40Ft," & _
                    " Case When Isnull(SmplR.Min_40Ft_HC,'')='' Then Isnull(ItemMst.Min_40Ft_HC,'') else Isnull(SmplR.Min_40Ft_HC,'') End As Min_40Ft_HC," & _
                    " Case When Isnull(SmplR.Max_40Ft_HC,'')='' Then Isnull(ItemMst.Max_40Ft_HC,'') else Isnull(SmplR.Max_40Ft_HC,'') End As Max_40Ft_HC," & _
                    " Case When Isnull(SmplR.CbmBlnc_20,'')='' Then Isnull(ItemMst.CbmBlnc_20,'') else Isnull(SmplR.CbmBlnc_20,'') End As CbmBlnc_20," & _
                    " Case When Isnull(SmplR.CbmBlnc_40,'')='' Then Isnull(ItemMst.CbmBlnc_40,'') else Isnull(SmplR.CbmBlnc_40,'') End As CbmBlnc_40, Isnull(SmplR.PORef,'') as PORef ," & _
                    " DateAdd(ss," & CommonFxn.User.TimeDiff & ", SmplR.recAddDt) recAddDt, " & _
                    " DateAdd(ss," & CommonFxn.User.TimeDiff & ", SmplR.recDt) recDt, " & _
                    " ISNULL(um.UserName,'') As recUserName, " & _
                    " ISNULL(Addum.UserName,'') As recAddUserName, " & _
                    " ISNULL(COUM.UserName,'') As TeamCoOrdinator, ISNULL(SmplR.OpWtDescr,'') As OpWtDescr, " & _
                    " " & _
                    " SmplR.UPC, SmplR.UPCValue, " & _
                    " ISNULL(ItemMst.Weight,0) ItmWeight, ISNULL(ItemMst.CBM,0) As ItmCBM, " & _
                    " ISNULL(ItemMst.WeightUnit,0) As ItmWeightUnit, " & _
                    " " & _
                    " SmplR.recStatusDt, ISNULL(SmplR.SRCancelReasonID,'') As SRCancelReasonID, " & _
                    " ISNULL(GenCancel.MainDescr,SmplR.SRCancelReasonDescr) As SRCancelReasonDescr,  " & _
                    " ItemMst.recEnable as ItemStatus, SmplR.SmplCost, ISNULL(SmplR.PaymentType,0) As PaymentType, "
            Else
                strQry = " Select SmplR.pRowID, SmplR.Status, SmplR.Remarks, " & _
                " ISNULL(SmplR.MRTeam,'') as MRTeam, ISNULL(umMR.UserName,'') as MR, " & _
                " ISNULL(SmplR.TeamID,'') as TeamID, ISNULL(Team.TeamDescr,'') as Team, " & _
                " ISNULL(SmplR.QRID, '') as QRID, ISNULL(SmplR.QPAID,'') as QPAID, " & _
                " ISNULL(SmplR.LRID, '') as LRID, " & _
                " ISNULL(SmplR.DesignerTeamID,'') As DesignerTeamID, ISNULL(SmplR.DesignerID,'') As DesignerID, " & _
                " ISNULL(SmplR.VendorID1,'') As VendorID1, ISNULL(SmplR.VendorID, '') As VendorID, ISNULL(SmplR.VenMerchID,'') as VenMerchID, " & _
                " ISNULL(Ven.DisplayName,'') as Vendor, ISNULL(Ven.Abbrv,'') as VendorAbbrv, " & _
                " ISNULL(SmplR.SeasonID,'') as SeasonID, ISNULL(GenSeason.MainDescr,'') as SeasonDescr, ISNULL(SmplR.POSeasonID,'') as POSeasonID, " & _
                " IsNulL(SmplR.VendorID2,'') As VendorID2, ISNULL(Ven2.DisplayName,'') as Vendor2, " & _
                " SmplR.ItemID, ItemMst.ItemNo, ItemMst.IntroBy, ItemMst.IntroCode, 0 as itemDirty, " & _
                " ISNULL(SmplR.ColorID,'') As ColorID, ISNULL(GenColor.MainDescr,'') As ColorDescr, " & _
                " ISNULL(ItemMst.SizeGroupID, '') As SizeGroupID, ISNULL(GenSizeGroup.MainDescr, '')  As SizeGroupDescr, ISNULL(SmplR.SizeID, '') As SizeID, " & _
                " ISNULL(ItemMst.ProdID,'') As ProductID, ISNULL(gdProd.numVal2, 0) As ColorApplicable, ISNULL(gdProd.numVal3, 0) As SizeApplicable, " & _
                " SmplR.ItemDescr, SmplR.CustomerID, ISNULL(SmplR.CustDeptID,'') As CustDeptID, " & _
                " ISNULL(SmplR.CustBuyerID,'') as CustBuyerID, ISNULL(SmplR.SampleTypeID,'') as SampleTypeID, " & _
                " ISNULL(SmplR.IsPriceOkay,0) As IsPriceOkay, " & _
                " ISNULL(SmplR.CurrencyID,'') as CurrencyID, ISNULL(Smplr.INRAmount,'0') As INRAmount, ISNULL(SmplR.PriceTermID,'') as PriceTermID,  ISNULL(SmplR.PaymentTermID,'') as PaymentTermID, " & _
                " ISNULL(SmplR.PLT,'0') As PLT, ISNULL(SmplR.MOQ,'0') As MOQ," & _
                " ISNULL(SmplR.ExpOrderQty,0) as ExpOrderQty , ISNULL(SmplR.ExpOrderValue,0) As ExpOrderValue , " & _
                " SmplR.ExpOrderDt, SmplR.ExpOrderShipDt, " & _
                " ISNULL(Cust.DisplayName,'') as Customer, ISNULL(Cust.Abbrv,'') as CustomerAbbrv, " & _
                " ISNULL(SmplR.CustDeptID,'') As DepartmentID, ISNULL(Dept.MainDescr,'') as Department, " & _
                " ISNULL(SmplR.ThemeID,'') As ThemeID, ISNULL(GenTheme.MainDescr,'') As ThemeDescr, " & _
                " " & _
                " ISNULL(SmplR.CustRefNo,'') As CustRefNo, ISNULL(SmplR.VenRefNo,'') As VenRefNo, ISNULL(SmplR.CustRefNo2,'') As CustRefNo2, " & _
                " ISNULL(SmplR.SampleSubRefID,'') As SampleSubRefID, ISNULL(SmplR.SampleRefOrderNo,'') As SampleRefOrderNo, " & _
                " SmplR.RecvdDt, SmplR.RqstDT, SmplR.ReqdDt, SmplR.VendorTargetDt, SmplR.PaddingDays, SmplR.TnADays, SmplR.TnAEndDt, " & _
                " ISNULL(SmplR.SRRateRowID,'') As SRRateRowID, ISNULL(SmplR.SRImageRowID,'') As SRImageRowID, " & _
                " ISNULL(ItemMst.TnAID,'') As TnAID, ISNULL(TnA.ProdRoute,'') As ProdRoute, " & _
                " ISNULL(SmplR.PBaseMaterial, ISNULL(ItemMst.BaseMatID,'')) As PBaseMaterial, ISNULL(mmPB.CategoryID,'') As PBaseMaterialCatgID, " & _
                " ISNULL(ItemMst.ItemBriefDescr,'') As ItemBriefDescr,ISNULL(ItemMst.ItemDescr,'') As ItemDescrItm, " & _
                " ISNULL(Convert(int,mmPB.ItemTypeID),0) As ItemTypeID, ISNULL(mmPB.ItemDescr,'') As PBaseMaterialDescr, " & _
                " ISNULL(SmplR.SBaseMaterial,'') As SBaseMaterial, ISNULL(mmSB.ItemDescr,'') As SBaseMaterialDescr, " & _
                " " & _
                " SmplR.SampleStatusDescr, SmplR.SmplDescr, SmplR.SmplDimn, SmplR.SmplUPCValue, SmplR.SmplUPC, " & _
                " ISNULL(SmplR.SmplCBM,0) As SmplCBM, ISNULL(SmplR.SmplWeight,0) As SmplWeight, SmplR.SQty, SmplR.DispatchedQty,Isnull(SmplR.RequestQty,0) as RequestQty, " & _
                " ISNULL(SmplR.SmplWeightUnit,0) as SmplWeightUnit, " & _
                " " & _
                " SmplR.ICBM, SmplR.IWt, SmplR.IDimension, SmplR.IDimn, " & _
                " SmplR.ItQtyContainer1, SmplR.ItQtyContainer2, SmplR.ItQtyContainer3, SmplR.ItQtyContainer4, " & _
                " SmplR.IPQty, SmplR.IPCBM, SmplR.IPWt, SmplR.IPDescr, SmplR.IPDimn, SmplR.IPMargin, SmplR.IPNo, SmplR.InnerBarCode, SmplR.InnerBarCodeValue, ISNULL(SmplR.InnerPly,0) As InnerPly, " & _
                " SmplR.OPQty, SmplR.OPCBM, SmplR.OPWt, SmplR.OPDescr, SmplR.OPMargin, SmplR.MstPackBarCode, SmplR.MstPackBarCodeValue, IsNull(SmplR.MasterPly,0) As MasterPly, " & _
                " ISNULL(SmplR.IDescr,'') As IDescr, IsNull(SmplR.MPType,'') As MPType, " & _
                " SmplR.PalletQty, SmplR.PalletCBM, SmplR.PalletWt, SmplR.PalletDescr, SmplR.PalletDimn, SmplR.PalletBarCode, SmplR.PalletBarCodeValue, " & _
                " Isnull(SmplR.Min_20Ft,0) as Min_20Ft,isnull(SmplR.Max_20Ft,0)as Max_20Ft,isnull(SmplR.Min_40Ft,0) as Min_40Ft," & _
                " isnull(SmplR.Max_40Ft,0) as Max_40Ft,isnull(SmplR.Min_40Ft_HC,0) as Min_40Ft_HC,isnull(SmplR.Max_40Ft_HC,0) as Max_40Ft_HC, " & _
                " isnull(SmplR.CbmBlnc_20,0) as CbmBlnc_20, isnull(SmplR.CbmBlnc_40,0) as CbmBlnc_40, Isnull(SmplR.PORef,'') as PORef ," & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ", SmplR.recAddDt) recAddDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ", SmplR.recDt) recDt, " & _
                " ISNULL(um.UserName,'') As recUserName, " & _
                " ISNULL(Addum.UserName,'') As recAddUserName, " & _
                " ISNULL(COUM.UserName,'') As TeamCoOrdinator, ISNULL(SmplR.OpWtDescr,'') As OpWtDescr, " & _
                " " & _
                " SmplR.UPC, SmplR.UPCValue, " & _
                " ISNULL(ItemMst.Weight,0) ItmWeight, ISNULL(ItemMst.CBM,0) As ItmCBM, " & _
                " ISNULL(ItemMst.WeightUnit,0) As ItmWeightUnit, " & _
                " " & _
                " SmplR.recStatusDt, ISNULL(SmplR.SRCancelReasonID,'') As SRCancelReasonID, " & _
                " ISNULL(GenCancel.MainDescr,SmplR.SRCancelReasonDescr) As SRCancelReasonDescr,  " & _
                " ItemMst.recEnable as ItemStatus, SmplR.SmplCost, ISNULL(SmplR.PaymentType,0) As PaymentType, "
            End If
            If CommonFxn.User.ContactType = 1 Then          ' Customer
                strQry &= " (Case ISNULL(SmplR.CustomerID,'') When '" & CommonFxn.User.ContactID & "' Then '05' Else '-1' End) As TeamMode, "
            ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
                strQry &= " (Case ISNULL(SmplR.VendorID,'') When '" & CommonFxn.User.ContactID & "' Then '05' Else '-1' End) As TeamMode, "
            Else
                strQry &= " ISNULL((Select Min(Case UserTeams.UserType When '05' Then '00' Else UserTeams.UserType End) From UserTeams " & _
                    "           Where (UserTeams.UserType = '05' " & _
                    "               Or UserTeams.SubTeamID in (SmplR.TeamID, SmplR.MRTeam, ISNULL(SmplR.QRID, ''), ISNULL(SmplR.QPAID,''), ISNULL(SmplR.LRID, '')) ) " & _
                    "           And UserTeams.UserID = '" & CommonFxn.User.ID & "'),'-1') As TeamMode, "
            End If

            strQry &= " (Select Count(*) from Enclosures e1 Where e1.ContextType = '61' And e1.ContextID = SmplR.pRowID) As EnclCount, " & _
                " SmplR.recDt, SmplR.Cost1, SmplR.Cost2, SmplR.Cost8, SmplR.Cost9, " & _
                " isnull(SmplR.CompanyID,'') as CompanyID, isnull(SmplR.BuyerID,'') as BuyerID, Isnull(SmplR.OPDescr2,'') OPDescr2, Convert(int, SmplR.POType) As POType, Case when ISnull(SmplR.FreightAmt,0)<1 then ISNULL(BuyDept.freights,0) else ISnull(SmplR.FreightAmt,0) end As FreightAmt,ISnull(SmplR.Cost10,0) As Cost10, " & _
                " Isnull(SmplR.CR_AirWayNo,'') As CR_AirWayNo,SmplR.CR_DispatchDt,SmplR.CR_ReceivedDt,Isnull(SmplR.CR_From,'') As CR_From,Isnull(SmplR.CR_To,'') As CR_To,Isnull(SmplR.CR_Desc,'') As CR_Desc, " & _
                " Isnull((Select Top 1 EMail from AssoAddress Where  AssoID=ISNULL(SmplR.VendorID, '') And AddrType='01'),'') As VenMail,ISNULL(BuyDS.DisplayName,'') as BuyerDS,Isnull(BuyDS.Email,'') As BuyerMail,Isnull(QRDS.UserName,'') As QRDSName,Isnull(LRDS.UserName,'') As LRDSName,Isnull(STypeDS.MainDescr,'') AS STypeDS,Isnull(SmplR.VerifyStatus,0) As VerifyStatus,Isnull(VendorMail,0) As VendorMailCount,Isnull(BuyerMail,0) As BuyerMailCount,Isnull(ContactPer.DisplayName,'') AS ContactPerDS " & _
                " From SampleRqstHdr SmplR " & _
                " INNER JOIN ItemMst ItemMst On ItemMst.pRowID = SmplR.ItemID " & _
                " LEFT JOIN SubTeamHeader umMR on umMR.pRowID = SmplR.MRTeam " & _
                " LEFT JOIN AssoHeader Cust On Cust.pRowID = SmplR.CustomerID " & _
                " LEFT JOIN AssoHeader Ven On Ven.pRowID = SmplR.VendorID " & _
                " LEFT JOIN AssoHeader Ven2 On Ven2.pRowID = SmplR.VendorID2 " & _
                " LEFT JOIN TeamHdr Team On Team.pRowID = SmplR.TeamID " & _
                " LEFT JOIN UserMaster COUM On COUM.pUserID= Team.CoUserID " & _
                " LEFT JOIN AssoDepartment BuyDept On BuyDept.AssoMainID = Cust.AssociateTypeID " & _
                "            And BuyDept.AssoID = Cust.pRowID And BuyDept.pRowID = SmplR.CustDeptID " & _
                " LEFT JOIN GenMst Dept On Dept.pGenRowID = BuyDept.DeptID " & _
                " LEFT JOIN GenMst gdProd On gdProd.pGenRowID = ItemMst.ProdID " & _
                " LEFT JOIN GenMst GenSeason On GenSeason.pGenRowID = SmplR.SeasonID " & _
                " LEFT JOIN GenMst GenColor On GenColor.pGenRowID = SmplR.ColorID " & _
                " LEFT JOIN GenMst GenCancel On GenCancel.pGenRowID = SmplR.SRCancelReasonID " & _
                " LEFT JOIN vwMaterialMst mmPB on mmPB.pRowID = ISNULL(SmplR.PBaseMaterial, ItemMst.BaseMatID) " & _
                " LEFT JOIN vwMaterialMst mmSB on mmSB.pRowID = SmplR.SBaseMaterial " & _
                " LEFT JOIN UserMaster um On um.pUserID = SmplR.recUser " & _
                " LEFT JOIN UserMaster Addum On Addum.pUserID = SmplR.recAddUser " & _
                " LEFT OUTER JOIN TnAMasterRoute TnA On TnA.pRowID = ItemMst.TnAID " & _
                " LEFT OUTER JOIN GenMst GenTheme On GenTheme.pGenRowID = SmplR.ThemeID " & _
                " LEFT OUTER JOIN GenMst GenSizeGroup on GenSizeGroup.pGenRowID = ItemMst.SizeGroupID AND GenSizeGroup.GenID = '025' " & _
                " LEFT JOIN AssoContact BuyDS On BuyDS.pRowID = ISNULL(SmplR.CustBuyerID,'') " & _
                " LEFT JOIN SubTeamHeader QRDS On QRDS.pRowID = ISNULL(SmplR.QRID,'') And QRDS.UserType='03' " & _
                " LEFT JOIN SubTeamHeader LRDS On LRDS.pRowID = ISNULL(SmplR.LRID,'') And LRDS.UserType='02' " & _
                " LEFT JOIN GenMst STypeDS On STypeDS.pGenRowID = ISNULL(SmplR.SampleTypeID,'') And STypeDS.GenID='338' " & _
                " LEFT JOIN AssoContact ContactPer On ContactPer.pRowID = ISNULL(SmplR.VenMerchID,'') " & _
                " Where SmplR.pRowID = '" & strpRowID & "'"

            If CommonFxn.User.ContactType = 1 Then          ' Customer
                strQry &= " And SmplR.CustomerID = '" & CommonFxn.User.ContactID & "' "
                '' If Trim(CommonFxn.User.AssoContactID) <> "" Then strQry &= " And SmplR.CustBuyerID = '" & Trim(CommonFxn.User.AssoContactID) & "' "
            ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
                strQry &= " And SmplR.VendorID = '" & CommonFxn.User.ContactID & "' "
                ''If Trim(CommonFxn.User.AssoContactID) <> "" Then strQry &= " And SmplR.VenMerchID = '" & Trim(CommonFxn.User.AssoContactID) & "' "
            End If
            ' -------------------------------------------------------------------------
            ds = CommonFxn.GetData(strQry)
            dtHdr = ds.Tables(0)
            If dtHdr.Rows.Count < 1 Then Return False
            If Val(dtHdr.Rows(0).Item("TeamMode")) < 0 Then Return False

            ' ----- Audit Log ---------------------------------------------------------
            strAuditLog = "Created on " & Format(dtHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
            If dtHdr.Rows(0).Item("recAddDt") < dtHdr.Rows(0).Item("recDt") Then
                strAuditLog &= ", last modified on " & Format(dtHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
            End If
            strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recUserName"))
            ' -------------------------------------------------------------------------

            IsStillAdding = dtHdr.Rows(0).Item("recDt").Subtract(dtHdr.Rows(0).Item("recAddDt")).Minutes < 100
            dtHdr.Rows(0).Item("TnADays") = Val(FrontObject.RetrieveInfo("CompanyMaster", "1=1", "SamplingTnADays"))
            ' =================================================================================================

            ' -- Load Sample Rate------------------------------------------------------
            strQry = "Select pRowID, QtyVolDescr, QtyVolume, TargetCost, QuotedPrice, ISNULL(Remarks,'') As Remarks  , " & _
                  " DeafultID = (Case When pRowID = '" & dtHdr.Rows(0).Item("SRRateRowID") & "' Then 1 Else 0 End), " & _
                  " 0 As RemoveFlag " & _
                  " From SampleRqstRate " & _
                  " Where SRID = '" & strpRowID & "' " & _
                  " Order by QtyVolDescr, QtyVolume "
            ' -------------------------------------------------------------------------
            ' -- Load Technical Specs -------------------------------------------------
            strQry &= "          " & Chr(253) & "            " & _
                " Select sys.MainDescr, Sys.MainID As TemplateTypeID, ISNULL(SRT.Title,'') As Title,  " & _
                " ISNULL(SRT.pRowID,'') As pRowID, ISNULL(SRT.ExtractDescr,'') As ExtractDescr,  SRT.recApproveDt, " & _
                " ISNULL(SRT.FileName,'') As FileName,  ISNULL(SRT.FileExt,'') As FileExt, " & _
                " ISNULL((Select Top 1 ft.FileIcon From FileTypes ft Where ft.FileExtn = Upper(SRT.FileExt)),'') As FileIcon " & _
                " From SysData22 Sys " & _
                " LEFT JOIN SampleRqstTechSpecs SRT on SRT.SRID = '" & strpRowID & "' And SRT.TemplateTypeID = Sys.MainID " & _
                " Where Sys.GenID = '12' " & _
                " Order By Sys.MainID "
            ' -------------------------------------------------------------------------
            ' -- Load Sample Images ---------------------------------------------------
            strQry &= "          " & Chr(253) & "            " & _
                " Select pRowID, Title, ImageName, ImageExtn, 1 as IncludeFlag, 0 As recDirty " & _
                " From SampleRqstImage " & _
                " Where SRID = '" & strpRowID & "' Order by pRowID "
            ' -------------------------------------------------------------------------
            ' -- Load Critical Detials ------------------------------------------------
            strQry &= "          " & Chr(253) & "            " & _
                " Select sd.pRowID, sd.DefectDescr, ISNULL(sd.ActivityID,'') As ActivityID, " & _
                "       sd.DefectType, sd.IsCritical, sd.IsMajor, sd.IsMinor, 1 as IsSelected, 0 As recDirty " & _
                " FROM SampleRqstCritical sd " & _
                " Where SRID = '" & strpRowID & "' Order by pRowID "
            ' -------------------------------------------------------------------------
            ' -- Load Size ------------------------------------------------------------
            strQry &= "          " & Chr(253) & "            " & _
               "Select pRowID, SizeGroupDescr From GenSizeGroupMst " & _
               " Where GenRowID = '" & Trim(dtHdr.Rows(0).Item("SizeGroupID")) & "' " & _
               " Order by SeqNo "
            ' -------------------------------------------------------------------------

            ' -- Load Mater Pack ------------------------------------------------------
            strQry &= "          " & Chr(253) & "            " & _
               "Select MainID, MainDescr From SysData22 " & _
               " Where GenID = '40' " & _
               "             UNION           " & _
               " Select '' As MainID, '[Not Selected]' As MainDescr " & _
               " Order By MainDescr "
            ' -------------------------------------------------------------------------
            ' -- Load Color Matrix ----------------------------------------------------
            strQry &= "          " & Chr(253) & "            " & _
                  " Select SRC.pRowID, 0 as RemoveFlag, 0 As recDirty, " & _
                  " DefaultColor = (Case SRC.ColorID When '" & Trim(dtHdr.Rows(0).Item("ColorID")) & "' Then 1 Else 0 End), " & _
                  " ISNULL(SRC.ColorID,'') as ColorID, ISNULL(gdColor.MainDescr,'') as ColorDescr  " & _
                  " From SampleRqstColor SRC " & _
                  " Inner Join GenMst gdColor on gdColor.pGenRowID = SRC.ColorID " & _
                  " Where SRC.SRID = '" & Trim(strpRowID) & "' " & _
                  " Order by DefaultColor Desc, ColorDescr "
            ' -------------------------------------------------------------------------

            ' -- Load Component Matrix ------------------------------------------------
            strQry &= "          " & Chr(253) & "            " & _
              " Select SRComp.pRowID, SRComp.CompDescr As ComponentDescription, SRComp.SourceDescr, IsNull(SRComp.SourceDescrID,'') As SourceDescrID , " & _
              "     (Select Count(*) From SmplTnA sTnA Where sTnA.SRID = SRComp.SRID AND sTnA.SRComponentRowID = SRComp.pRowID) As InUseCount, " & _
              "     0 As recDirty " & _
              " From SampleComponent SRComp " & _
              " Where SRComp.SRID = '" & strpRowID & "' " & _
              " Order by SRComp.pRowID "
            ' -------------------------------------------------------------------------

            ' -- Load Price Quotations ------------------------------------------------
            strQry &= "          " & Chr(253) & "            " & _
                " Select SR.pRowID, SR.Status, SR.VendorID, ISNULL(Ven.DisplayName,'') as VendorDs, " & _
                "   ISNULL(SR.CurrencyID,'') as CurrencyID, ISNULL(SR.INRAmount,'0') As INRAmount, " & _
                "   CurrencyDescr = (Case LTRIM(RTRIM(ISNULL(curr.Abbrv,''))) When '' Then LTRIM(RTRIM(ISNULL(curr.MainDescr,''))) Else LTRIM(RTRIM(ISNULL(curr.Abbrv,''))) End), " & _
                "   ISNULL(SR.PriceTermID,'') as PriceTermID, ISNULL(SR.PaymentTermID,'') as PaymentTermID, " & _
                "   PriceTermDescr = (Case LTRIM(RTRIM(ISNULL(priceT.Abbrv,''))) When '' Then LTRIM(RTRIM(ISNULL(priceT.MainDescr,''))) Else LTRIM(RTRIM(ISNULL(priceT.Abbrv,''))) End), " & _
                "   ISNULL(SrRate.QuotedPrice,0) As QuotedPrice " & _
                " From SampleRqstHdr SR " & _
                " Inner Join SampleRqstRate SrRate on SR.SRRateRowID = SrRate.pRowID" & _
                " LEFT JOIN AssoHeader Ven On Ven.pRowID = SR.VendorID " & _
                " LEFT JOIN GenMst curr On curr.pGenRowID = SR.CurrencyID " & _
                " LEFT JOIN GenMst priceT On priceT.pGenRowID = SR.PriceTermID " & _
                " LEFT JOIN GenMst PayT On PayT.pGenRowID = SR.PaymentTermID " & _
                " Where SR.ItemID = '" & Trim(dtHdr.Rows(0).Item("ItemID")) & "' " & _
                " And SR.CustomerID = '" & Trim(dtHdr.Rows(0).Item("CustomerID")) & "' " & _
                "   And SR.VendorID <> '" & Trim(dtHdr.Rows(0).Item("VendorID")) & "'  " & _
                "   And SR.pRowID in (Select Top 1 s1.pRowID " & _
                "               From SampleRqstHdr s1 " & _
                "               Where s1.CustomerID = SR.CustomerID And s1.VendorID = SR.VendorID " & _
                "               And s1.ItemID = SR.ItemID And ISNULL(s1.ColorID,'') = ISNULL(SR.ColorID,'') " & _
                "               Order by s1.Status Asc, s1.pRowID Desc ) " & _
                " AND ISNULL(SrRate.QuotedPrice,0) > 0 " & _
                " Order by SR.pRowID "
            ' -------------------------------------------------------------------------

            ' -- Load Product Specification -------------------------------------------
            strQry &= "          " & Chr(253) & "            " & _
               " SELECT gdProdDtl.pRowID As ProdSpecsID, gdProdDtl.SizeGroupDescr As ProdSpecsDs, " & _
               "    SR_Prod.pRowID, SR_Prod.Descr As ProdSpecsValue, gdProdDtl.SeqNo, 0 As recType, 0 As recDirty " & _
               " FROM GenSizeGroupMst gdProdDtl " & _
               " INNER JOIN SampleRqstProdSpecs SR_Prod on SR_Prod.ProdSpecsID = gdProdDtl.pRowID AND SR_Prod.SRID = '" & Trim(strpRowID) & "' " & _
               " WHERE gdProdDtl.GenRowID = '" & Trim(dtHdr.Rows(0).Item("ProductID")) & "' " & _
               "        UNION       " & _
               " SELECT gdProdDtl.pRowID As ProdSpecsID, gdProdDtl.SizeGroupDescr As ProdSpecsDs, " & _
               "    '' As pRowID, '' As ProdSpecsValue, gdProdDtl.SeqNo, 1 As recType, 0 As recDirty " & _
               " FROM GenSizeGroupMst gdProdDtl " & _
               " WHERE gdProdDtl.GenRowID = '" & Trim(dtHdr.Rows(0).Item("ProductID")) & "' " & _
               "    AND gdProdDtl.recEnable = 1  " & _
               "    AND gdProdDtl.pRowID NOT IN ( SELECT SR_Prod.ProdSpecsID  " & _
               " 		    FROM SampleRqstProdSpecs SR_Prod  " & _
               " 		    WHERE SR_Prod.ProdSpecsID = gdProdDtl.pRowID AND SR_Prod.SRID = '" & Trim(strpRowID) & "' " & _
               "        ) " & _
               " ORDER BY SeqNo, ProdSpecsID "

            ' -- Load 20FT CBM -------------------------------------------
            strQry &= "          " & Chr(253) & "            " & _
               "  Select Isnull(Max(Isnull(numval1,0)),0) CBM20 from genmst Where GenID= '325' and numVal4=20 "


            ' -- Load 40FT CBM -------------------------------------------
            strQry &= "          " & Chr(253) & "            " & _
               " Select Isnull(Max(Isnull(numval1,0)),0) CBM40 from genmst Where GenID= '325' and numVal4=40 "

            ' -- Load 40 HQ CBM -------------------------------------------
            strQry &= "          " & Chr(253) & "            " & _
               " Select Isnull(Max(Isnull(numval1,0)),0) CBM40HQ from genmst Where GenID= '325' and numVal4=42 "
            ' -------------------------------------------------------------------------

            ' -- Load Source Component -------------------------------------------
            strQry &= "          " & Chr(253) & "            " & _
               " select PgenRowID,MainDescr from GenMst where genid='339' and recEnable=1  "
            ' -------------------------------------------------------------------------

            ds = CommonFxn.GetData(strQry)
            dtDtl = ds.Tables(0)
            dtSpecs = ds.Tables(1)
            dtImage = ds.Tables(2)
            dtCritical = ds.Tables(3)
            dtSize = ds.Tables(4)
            dtMPack = ds.Tables(5)
            dtColor = ds.Tables(6)
            dtComponentList = ds.Tables(7)
            dtPriceComp = ds.Tables(8)
            dtProdSpecs = ds.Tables(9)
            dtCmb20 = ds.Tables(10)
            dtCmb40 = ds.Tables(11)
            dtCmb40HQ = ds.Tables(12)
            dtComponentSource = ds.Tables(13)

            '----- Set Default CBM ------------------------------------------
            If dtCmb20.Rows.Count < 1 Then
                d20row = dtCmb20.NewRow()
                d20row.Item("CBM20") = 0
                dtCmb20.Rows.Add(d20row)
            End If
            If dtCmb40.Rows.Count < 1 Then
                d40row = dtCmb40.NewRow()
                d40row.Item("CBM40") = 0
                dtCmb40.Rows.Add(d40row)
            End If
            If dtCmb40HQ.Rows.Count < 1 Then
                d40HQrow = dtCmb40HQ.NewRow()
                d40HQrow.Item("CBM40HQ") = 0
                dtCmb40HQ.Rows.Add(d40HQrow)
            End If

            '----- Set Default Color ------------------------------------------
            If dtColor.Rows.Count < 1 And dtHdr.Rows(0).Item("ColorID") <> "" Then
                drow = dtColor.NewRow()
                drow.Item("pRowID") = ""
                drow.Item("ColorID") = dtHdr.Rows(0).Item("ColorID")
                drow.Item("ColorDescr") = dtHdr.Rows(0).Item("ColorDescr")
                drow.Item("DefaultColor") = 1
                drow.Item("RemoveFlag") = 0
                drow.Item("recDirty") = 1
                dtColor.Rows.Add(drow)
            End If

            IsColor = Val(dtHdr.Rows(0).Item("ColorApplicable"))
            IsSize = Val(dtHdr.Rows(0).Item("SizeApplicable"))
            IsVerify = Val(dtHdr.Rows(0).Item("VerifyStatus"))
            ' -- Build Size String --------------------------------------------
            strSizeCombo = ""
            If IsSize > 0 Then
                For intLoop = 0 To dtSize.Rows.Count - 1
                    strSizeCombo &= IIf(Trim(strSizeCombo) = "", "", "|") _
                        & Trim(dtSize.Rows(intLoop).Item("SizeGroupDescr")) & "~" _
                        & Trim(dtSize.Rows(intLoop).Item("pRowID"))
                Next
                hdSampleSizeList.Value = strSizeCombo
            End If
            ' ------------------------------------------------------------------

            '------------------------------------------------------------------
            If Not IsNothing(dtPriceComp) Then If dtPriceComp.Rows.Count > 0 Then blnVendorPriceQuote = True
            '==============================================================================================

            If Not IsPostBack Then
                '----- Load Combo -------------------------------------------------
                strQry = ""
                If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~14")) = 1 Then
                    strQry = "ac.pRowID in (Select acr.AssoContactID From AssoContactRoles acr " & _
                        " Where acr.AssoID = ac.AssoID And acr.AssoContactID = ac.pRowID  And acr.RoleID = '01' " & _
                        " And acr.AssoDeptID " & IIf(Trim(dtHdr.Rows(0).Item("CustDeptID")) = "", " is null ", " = '" & dtHdr.Rows(0).Item("CustDeptID") & "'") & " ) "
                End If
                FrontObject.FillAssociateContact(IIf(blnAdvanceMode, AdvcboBuyer, cboBuyer), "01", dtHdr.Rows(0).Item("CustomerID"), "[Not Selected]", dtHdr.Rows(0).Item("CustBuyerID"), strQry)
                FrontObject.FillAssociateContact(IIf(blnAdvanceMode, AdvcboMerch, cboMerch), "02", dtHdr.Rows(0).Item("VendorID"), "[Not Selected]", dtHdr.Rows(0).Item("VenMerchID"))
                FrontObject.FillCustomerDepartment(IIf(blnAdvanceMode, AdvcboDepartment, cboDepartment), dtHdr.Rows(0).Item("CustomerID"), "[Not Selected]")

                FrontObject.FillGenDef(IIf(blnAdvanceMode, AdvcboSeason, cboSeason), "005", "", "", "[Not Selected]")
                FrontObject.FillGenDef(IIf(blnAdvanceMode, AdvcboPOSeason, cboPOSeason), "005", "", "", "[Same As " & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & "]")

                If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~13~11")) = 2 Then
                    FrontObject.FillSubTeam(IIf(blnAdvanceMode, AdvcboDesigner, cboDesigner), "'11'", dtHdr.Rows(0).Item("TeamID"), "", "", "[Not Selected]")
                Else        ' If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~13~11")) = 1 Then
                    FrontObject.FillSubTeamMembers(IIf(blnAdvanceMode, AdvcboDesigner, cboDesigner), Trim(dtHdr.Rows(0).Item("MRTeam")), , "[Not Selected]")
                End If
                FrontObject.FillSubTeam(IIf(blnAdvanceMode, AdvcboQR, cboQR), "'03'", dtHdr.Rows(0).Item("TeamID"), "", "", "[Not Selected]")
                FrontObject.FillSubTeam(IIf(blnAdvanceMode, AdvcboLR, cboLR), "'02'", dtHdr.Rows(0).Item("TeamID"), "", "", "[Not Selected]")
                FrontObject.FillSubTeam(IIf(blnAdvanceMode, AdvcboQPA, cboQPA), "'04'", dtHdr.Rows(0).Item("TeamID"), "", "", "[Not Selected]")

                FrontObject.FillGenDef(IIf(blnAdvanceMode, AdvcboSampleType, cboSampleType), "338", "", "", "[not selected]")
                FrontObject.FillGenDef(cboCurrency, "180", "MainDescr + Case Abbrv When '' Then '' Else ' ('+ Abbrv +')' End", "", "[not selected]")
                FrontObject.FillGenDef(cboPriceTerm, "165", "", "", "[not selected]")
                FrontObject.FillGenDef(cboPaymentTerm, "170", "", "", "[not selected]")
                FrontObject.FillDropDown(cboMPType, dtMPack)
                If dtHdr.Rows(0).Item("SizeApplicable") = 1 Then
                    FrontObject.FillItemSizes(IIf(blnAdvanceMode, AdvcboSize, cboSize), Trim(dtHdr.Rows(0).Item("ItemID")), "", Trim(dtHdr.Rows(0).Item("SizeID")))
                    FrontObject.FindDropDown(IIf(blnAdvanceMode, AdvcboSize, cboSize), Trim(dtHdr.Rows(0).Item("SizeID")))
                End If

                ' ----- Set Combo --------------------------------------------------
                FrontObject.FindDropDown(IIf(blnAdvanceMode, AdvcboBuyer, cboBuyer), dtHdr.Rows(0).Item("CustBuyerID"))
                FrontObject.FindDropDown(IIf(blnAdvanceMode, AdvcboDepartment, cboDepartment), dtHdr.Rows(0).Item("CustDeptID"))
                FrontObject.FindDropDown(IIf(blnAdvanceMode, AdvcboMerch, cboMerch), dtHdr.Rows(0).Item("VenMerchID"))
                FrontObject.FindDropDown(IIf(blnAdvanceMode, AdvcboSeason, cboSeason), dtHdr.Rows(0).Item("SeasonID"))
                FrontObject.FindDropDown(IIf(blnAdvanceMode, AdvcboPOSeason, cboPOSeason), dtHdr.Rows(0).Item("POSeasonID"))
                If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~13~11")) = 2 Then
                    FrontObject.FindDropDown(IIf(blnAdvanceMode, AdvcboDesigner, cboDesigner), dtHdr.Rows(0).Item("DesignerTeamID"))
                Else
                    FrontObject.FindDropDown(IIf(blnAdvanceMode, AdvcboDesigner, cboDesigner), dtHdr.Rows(0).Item("DesignerID"))
                End If
                FrontObject.FindDropDown(IIf(blnAdvanceMode, AdvcboQR, cboQR), dtHdr.Rows(0).Item("QRID"))
                FrontObject.FindDropDown(IIf(blnAdvanceMode, AdvcboLR, cboLR), dtHdr.Rows(0).Item("LRID"))
                FrontObject.FindDropDown(IIf(blnAdvanceMode, AdvcboQPA, cboQPA), dtHdr.Rows(0).Item("QPAID"))
                FrontObject.FindDropDown(cboMPType, dtHdr.Rows(0).Item("MPType"))

                FrontObject.FindDropDown(IIf(blnAdvanceMode, AdvcboSampleType, cboSampleType), dtHdr.Rows(0).Item("SampleTypeID"))
                FrontObject.FindDropDown(cboCurrency, dtHdr.Rows(0).Item("CurrencyID"))
                ' FrontObject.FindDropDown(cboCurrency, dtHdr.Rows(0).Item("INRAmount"))
                FrontObject.FindDropDown(cboPriceTerm, dtHdr.Rows(0).Item("PriceTermID"))
                FrontObject.FindDropDown(cboPaymentTerm, dtHdr.Rows(0).Item("PaymentTermID"))
                If blnPaymentType Then
                    If blnAdvanceMode Then
                        AdvcboPaymentType.SelectedValue = dtHdr.Rows(0).Item("PaymentType")
                    Else
                        cboPaymentType.SelectedValue = dtHdr.Rows(0).Item("PaymentType")
                    End If
                    'FrontObject.FindDropDown(IIf(blnAdvanceMode, AdvcboPaymentType, cboPaymentType), dtHdr.Rows(0).Item("PaymentType"))
                End If
            End If

            ' ----- Check Mode -------------------------------------------------
            CheckMode()
            ' ------------------------------------------------------------------



            ' ===== Load Sample Costsheet Componenets ===================================================================
            LoadSampleCostsheet()

            LoadSampleSellingPrice()
            ' ===========================================================================================================

            ' ----- Set Objects ------------------------------------------------
            If blnAdvanceMode Then
                AdvcboBuyer.Enabled = intMode > 0 And AdvcboBuyer.Items.Count > 1
                AdvcboDepartment.Visible = intMode > 0 AndAlso blnEditVendor AndAlso AdvcboDepartment.Items.Count > 1
                AdvcboMerch.Enabled = intMode > 0 And AdvcboMerch.Items.Count > 1
                AdvcboSeason.Visible = intMode > 0 And AdvcboSeason.Items.Count > 1
                AdvcboPOSeason.Visible = intMode > 0 And AdvcboPOSeason.Items.Count > 1
                AdvcboDesigner.Enabled = intMode > 0 And AdvcboDesigner.Items.Count > 1
                AdvcboDesigner.Visible = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~13~11")) > 0
                AdvcboQR.Enabled = intMode > 0 And AdvcboQR.Items.Count > 1
                AdvcboLR.Enabled = intMode > 0 And AdvcboLR.Items.Count > 1
                AdvcboQPA.Enabled = intMode > 0 And AdvcboQPA.Items.Count > 1
                AdvcboQPA.Enabled = intMode > 0 And AdvcboQPA.Items.Count > 1
                AdvcboSize.Visible = dtHdr.Rows(0).Item("SizeApplicable") = 1
                AdvcboSize.Enabled = intMode > 0 And AdvcboSize.Items.Count > 1
                AdvcboSampleType.Enabled = intMode > 0 And AdvcboSampleType.Items.Count > 1
            Else
                cboBuyer.Enabled = intMode > 0 And cboBuyer.Items.Count > 1
                cboDepartment.Visible = intMode > 0 AndAlso blnEditVendor AndAlso cboDepartment.Items.Count > 1
                cboMerch.Enabled = intMode > 0 And cboMerch.Items.Count > 1
                cboSeason.Visible = intMode > 0 And cboSeason.Items.Count > 1
                cboPOSeason.Visible = intMode > 0 And cboPOSeason.Items.Count > 1
                cboDesigner.Enabled = intMode > 0 And cboDesigner.Items.Count > 1
                cboDesigner.Visible = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~13~11")) > 0
                cboQR.Enabled = intMode > 0 And cboQR.Items.Count > 1
                cboLR.Enabled = intMode > 0 And cboLR.Items.Count > 1
                cboQPA.Enabled = intMode > 0 And cboQPA.Items.Count > 1
                cboQPA.Enabled = intMode > 0 And cboQPA.Items.Count > 1
                cboSize.Visible = dtHdr.Rows(0).Item("SizeApplicable") = 1
                cboSize.Enabled = intMode > 0 And cboSize.Items.Count > 1
                cboSampleType.Enabled = intMode > 0 And cboSampleType.Items.Count > 1
            End If

            cboMPType.Enabled = intMode > 0 Or blnLogistics And cboMPType.Items.Count > 1


            cboCurrency.Enabled = intMode > 0 And cboCurrency.Items.Count > 1
            cboPriceTerm.Enabled = intMode > 0 And cboPriceTerm.Items.Count > 1
            cboPaymentTerm.Enabled = intMode > 0 And cboPaymentTerm.Items.Count > 1


            ' ------------------------------------------------------------------

            If cboCurrency.Enabled Then cboCurrency.Attributes.Add("onchange", "SetValueByID(" & Chr(34) & "cboCurrency_Sample" & Chr(34) & ", " & Chr(34) & "cboidx" & Chr(34) & ", " & "GetValueByID(" & Chr(34) & cboCurrency.ClientID & Chr(34) & "," & Chr(34) & "cboidx" & Chr(34) & ")" & ")")
            If cboPriceTerm.Enabled Then cboPriceTerm.Attributes.Add("onchange", "SetValueByID(" & Chr(34) & "cboPriceTerm_Sample" & Chr(34) & ", " & Chr(34) & "cboidx" & Chr(34) & ", " & "GetValueByID(" & Chr(34) & cboPriceTerm.ClientID & Chr(34) & "," & Chr(34) & "cboidx" & Chr(34) & ")" & ")")
            If cboPaymentTerm.Enabled Then cboPaymentTerm.Attributes.Add("onchange", "SetValueByID(" & Chr(34) & "cboPaymentTerm_Sample" & Chr(34) & ", " & Chr(34) & "cboidx" & Chr(34) & ", " & "GetValueByID(" & Chr(34) & cboPaymentTerm.ClientID & Chr(34) & "," & Chr(34) & "cboidx" & Chr(34) & ")" & ")")

            blnShowCustomer = Val(dtHdr.Rows(0).Item("POType")) < 50
            blnShowVendor = Val(dtHdr.Rows(0).Item("POType")) < 10 Or Val(dtHdr.Rows(0).Item("POType")) > 40

            Return True
        End Function
        Private Sub CheckMode()
            blnRoolandplicy = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~91")) > 0
            blnEdit = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")
            blnEditVendor = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "012")
            blnApprove = (CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020")) Or CommonFxn.User.ContactType = 1
            blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")
            blnEditCritical = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "061")
            blnCourierDtl = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "073")
            blnEditPriceQuote = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "038")
            blnEditImage = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "039")
            blnEditTechnicalSpecs = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "040")
            blnLogistics = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "041")

            btnDelete.Visible = blnDelete And Val(dtHdr.Rows(0).Item("Status")) = 0
            intMode = IIf(blnEdit And Val(dtHdr.Rows(0).Item("Status")) = 0, 2, 0)

            blnEditCostsheet = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "015")
            blnViewCostsheet = blnEditCostsheet Or CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "019")
            blnVerify = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "022") And IsVerify > 0 And (Val(dtHdr.Rows(0).Item("Status")) <> 65 And Val(dtHdr.Rows(0).Item("Status")) <> 50)
            '-----------------------------------------
        End Sub
#End Region

#Region " Display Data "
        Public Sub DisplayColorMatrix()

            If dtHdr.Rows(0).Item("ColorApplicable") = 0 Then Exit Sub
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "ColorMatrix")

            strHelpAnchor = "javascript:jsOpenHelp(" & Chr(34) & "781" & Chr(34) & "," & Chr(34) & "hdColor_AddRowDs" & Chr(34) & "," & Chr(34) & "hdColor_AddRowID" & Chr(34) & "," & Chr(34) & "btnColor_AddRow" & Chr(34) & "," & Chr(34) & Chr(34) & ",-1,6)"

            strValue = "ShowHelpObject(this, " & Chr(34) & "Always" & Chr(34) & ", " & Chr(34) & "OnMouseOver" & Chr(34) & ", " _
              & " " & IIf(intMode > 0, "true", "false") & ", " & Chr(34) & "img_Color_AddHelpIcon" & Chr(34) & ", " & Chr(34) & "img_Color_AddUndoIcon" & Chr(34) & ", ##SHOW##)"

            '================= Color Matrix Header =================================================
            Response.Write("<table name='exHdrColorMatrix' id='exHdrColorMatrix' " _
                & " style='display: " & IIf(intExShowNoShow = FrontObject.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "ColorMatrix" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgColorMatrix' id='exImgColorMatrix' />")
            Response.Write("</td>")

            Response.Write("<td nowrap colspan='2' width='97%' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='ColorMatrix' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "ColorMatrix" & Chr(34) & ")'>")
            Response.Write("Color Matrix")
            If dtColor.Rows.Count > 0 Then Response.Write(" [" & Format(dtColor.Rows.Count, "##,##0") & "]")
            Response.Write("</a>")
            Response.Write("<input type='button' name='btnColor_AddRow' id='btnColor_AddRow' onclick='Color_HelpSelected()' style='width:0px;height:0px;visibility:hidden' />")
            Response.Write("<input type='hidden' name='hdColor_AddRowDs' id='hdColor_AddRowDs' />")
            Response.Write("<input type='hidden' name='hdColor_AddRowID' id='hdColor_AddRowID' />")
            Response.Write("<input type='hidden' name='hdColor_Save' id='hdColor_Save' />")
            Response.Write("</td>")

            Response.Write("<td nowrap width='1%' id='exColorMatrix' name='exColorMatrix' align='right' valign='middle' class='BorderTopSilver' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' " _
                & " onmouseover='" & Replace(strValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strValue, "##SHOW##", "false") & "'>")
            If intMode <> 0 Then
                Response.Write("<input name='btnColor_Add' id='btnColor_Add' class='InputButton AncHomePage XXSmall' type='button' value='Add' onclick='" & strHelpAnchor & "' >")
                Response.Write("<img id='img_Color_AddHelpIcon' name='img_Color_AddHelpIcon'" & _
                               "style='cursor: pointer; visibility:" & IIf(CommonFxn.User.ScreenType > 0, "visible", "hidden") + ";' " & _
                               " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' alt='Select Color' onclick='" & strHelpAnchor + "' />")
            End If
            Response.Write("&nbsp;</td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "ColorMatrix" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")
            '============== End - Color Matrix Header ==============================================

            '============== Color Matrix Table =====================================================
            Response.Write("<tr id='exColorMatrix' name='exColorMatrix' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderRightSilver silver'>")
            Response.Write("<table id='Color_Table' name='Color_Table' cellspacing='0' cellpadding='2' width='100%' border='0' borderColor='silver'></table>")
            Response.Write("</td></tr>")
            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '============== End - Color Matrix Table ===============================================
        End Sub
        Public Sub DisplayComponentMatrix()

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "ComponentMatrix")
            '================= Component Matrix Header =================================================
            Response.Write("<table name='exHdrComponentMatrix' id='exHdrComponentMatrix' " _
                & " style='display: " & IIf(intExShowNoShow = FrontObject.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "ComponentMatrix" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgComponentMatrix' id='exImgComponentMatrix' />")
            Response.Write("</td>")

            Response.Write("<td nowrap colspan='2' width='97%' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='ComponentMatrix' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "ComponentMatrix" & Chr(34) & ")'>")
            Response.Write("Components")
            If dtComponentList.Rows.Count > 0 Then Response.Write(" [" & Format(dtComponentList.Rows.Count, "##,##0") & "]")
            Response.Write("</a>")
            Response.Write("<input type='hidden' id='hdComponent_Save' name='hdComponent_Save' />")
            Response.Write("</td>")
            Response.Write("<td nowrap width='1%' id='exComponentMatrix' name='exComponentMatrix' align='right' valign='middle' class='BorderTopSilver' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            If (blnEdit And Val(dtHdr.Rows(0).Item("Status"))) = 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='callSubmit(0)'/>")
            If intMode <> 0 Then
                Response.Write("<input name='btnAddComponent' id='btnAddComponent' class='InputButton AncHomePage XXSmall' type='button' value='Add' onclick='javascript:Component_Add(" & iSourceCount & "," & Chr(34) & strSourceDescr & Chr(34) & " )' >")
            End If
            Response.Write("&nbsp;</td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "ComponentMatrix" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")
            '============== End - Component Matrix Header ==============================================

            '============== Component Matrix Table =====================================================
            Response.Write("<tr id='exComponentMatrix' name='exComponentMatrix' " _
                    & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderRightSilver silver'>")
            Response.Write("<table id='Component_Table' name='Component_Table' cellspacing='0' cellpadding='1' width='100%' border='0' borderColor='silver'></table>")
            Response.Write("</td></tr>")
            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")

            '============== End - Component Matrix Table ===============================================
        End Sub
        Public Sub DisplayComponentMatrixV1()
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "Component")

            '================== Component Header ================================================
            Response.Write("<table name='exHdrComponent' id='exHdrComponent' " _
                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "Component" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgComponent' id='exImgComponent' />")
            Response.Write("</td>")

            Response.Write("<td nowrap colspan='2' width='97%' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='Component' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "Component" & Chr(34) & ")'>")
            Response.Write("Component")
            Response.Write("</a>")
            Response.Write("</td>")
            Response.Write("<td nowrap width='1%' id='exComponent' name='exComponent' align='right' valign='middle' " _
                & " class='BorderTopSilver' style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("&nbsp;</td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "Component" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")
            '============== End - Component Header ==============================================

            '============== Component Table =====================================================
            Response.Write("<tr id='exComponent' name='exComponent' " _
                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' width='100%' valign='top' class='yellow BorderLeftSilver BorderRightSilver'>")
            Response.Write("<table class='MultiListComponent' id='tblComponent' name='tblComponent' onload='LoadComponent()' cellspacing='0' cellpadding='1' width='100%' border='1' borderColor='silver'></table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            '============== End - Component Table ===============================================            
        End Sub
        Public Sub DisplayImageMatrix()
            Dim strRowID, strDefaultImgRowID, strVal1 As String
            Dim iRow, iCol, iNoOfRow, iNoOfCol, intLoop As Integer

            ' ----- Identify Defualt Image Row ID -----------------------------
            strDefaultImgRowID = Trim(dtHdr.Rows(0).Item("SRImageRowID"))
            If Trim(strDefaultImgRowID) = "" AndAlso Not IsNothing(dtImage) AndAlso dtImage.Rows.Count > 0 Then strDefaultImgRowID = Trim(dtImage.Rows(0).Item("pRowID"))
            ' -----------------------------------------------------------------

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "ImageMatrix")
            '================== Image Matrix Header ================================================
            Response.Write("<table name='exHdrImageMatrix' id='exHdrImageMatrix' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "ImageMatrix" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgImageMatrix' id='exImgImageMatrix' />")
            Response.Write("</td>")

            Response.Write("<td nowrap colspan='2' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='ImageMatrix' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "ImageMatrix" & Chr(34) & ")'>")
            Response.Write("Images")
            If Not IsNothing(dtImage) AndAlso dtImage.Rows.Count > 0 Then Response.Write(" [" & Format(dtImage.Rows.Count, "##,##0") & "]")
            Response.Write("</a>")
            Response.Write("</td>")
            Response.Write("<td nowrap width='1%' id='exImageMatrix' name='exImageMatrix' align='right' valign='middle' class='BorderTopSilver' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            If intMode <> 0 Or blnEditImage Then
                If (Val(dtHdr.Rows(0).Item("Status"))) = 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='callSubmit(0)'/>")
                Response.Write("<input name='btnAddImage' id='btnAddImage' class='InputButton AncHomePage' type='button' value='Add' onclick='javascript:Upload_SRImageEntry(" & Chr(34) & Chr(34) & ")' >")
            End If
            Response.Write("&nbsp;</td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "ImageMatrix" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")
            '============== End - Image Matrix Header ==============================================

            '============== Image Matrix Table =====================================================
            If IsNothing(dtImage) OrElse dtImage.Rows.Count < 1 Then
                Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
                Response.Write("</table>")
                Return
            End If

            Response.Write("<tr id='exImageMatrix' name='exImageMatrix' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderRightSilver'>")
            Response.Write("<input type='hidden' id='hdImage_DefaultID' name='hdImage_DefaultID' value ='" & strDefaultImgRowID & "' /> ")
            Response.Write("<table cellspacing='0' cellpadding='0' border='0' width='100%'>")

            iNoOfCol = 4 : intLoop = 0 : iRow = 0 : iNoOfRow = 0
            iNoOfRow = dtImage.Rows.Count / iNoOfCol
            If iNoOfRow = 0 OrElse (iNoOfRow * iNoOfCol) < dtImage.Rows.Count Then iNoOfRow += 1

            While iRow < iNoOfRow
                iCol = 0 : Response.Write("<tr>")
                Do While iCol < iNoOfCol
                    Response.Write("<td align='right' nowrap valign='top' class='BorderTopSilver BorderRightSilver' width='25%'>")
                    If Not IsNothing(dtImage) AndAlso intLoop < dtImage.Rows.Count Then
                        strRowID = Trim(dtImage.Rows(intLoop).Item("pRowID"))
                        Response.Write("<table cellspacing='0' cellpadding='0' border='0' width='100%'>")
                        Response.Write("<tr>")

                        '-- Set Default ---------------------------------------------------
                        Response.Write("<td align='right' nowrap valign='top' class='BorderTopSilver' width='10%'>")
                        Response.Write("<Input type='radio' id='rdImage_Deafult_" & strRowID & "' name='rdImage_Deafult' value = '" & Trim(strRowID) & "' " & _
                            " onclick='javascript:SetRadioLabelByID(" & Chr(34) & "rdImage_Deafult" & Chr(34) & "," & Chr(34) & "hdImage_DefaultID" & Chr(34) & "," & Chr(34) & Trim(strRowID) & Chr(34) & ")' " & _
                            " " & IIf(Trim(strRowID) = Trim(strDefaultImgRowID), " checked ", "") & "  " & _
                            " " & IIf(intMode > 0, " ", " disabled ") & " />")
                        Response.Write("</td>")
                        ' -----------------------------------------------------------------

                        '-- Title Column --------------------------------------------------
                        Response.Write("<td align='center' nowrap valign='top' class='BorderTopSilver' width='80%'>")
                        Response.Write("  <input type='text' id='txtImage_Title_" & intLoop & "' name='txtImage_Title_" & intLoop & "' " & _
                            " value ='" & FrontObject.FixJSText(Trim(dtImage.Rows(intLoop).Item("Title"))) & "' " & _
                            " " & IIf(intMode > 0, "", " readOnly ") & " " & _
                            " class='InputNoBorder questext2 Bold' style='width:100%;;text-align:center' />")
                        Response.Write("  <input type='hidden' id='hdImage_RowID_" & intLoop & "' name='hdImage_RowID_" & intLoop & "' value ='" & Trim(strRowID) & "' /> ")
                        Response.Write("</td>")
                        ' -----------------------------------------------------------------

                        ' -- Remove CheckBox ----------------------------------------------
                        Response.Write("<td align='left' nowrap valign='top' class='BorderTopSilver' width='10%'>")
                        If intMode <> 0 Then
                            Response.Write("<input type='checkbox' name='chkImage_Include_" & intLoop & "' id='chkImage_Include_" & intLoop & "' " & _
                            " " & IIf(dtImage.Rows(intLoop).Item("IncludeFlag") > 0, " checked ", "") & " value='" & Trim(strRowID) & "' />")
                        Else
                            Response.Write("&nbsp;")
                        End If
                        ' -----------------------------------------------------------------
                        Response.Write("</td>")
                        Response.Write("</tr>")

                        '--- Show Image ---------------------------------------------------
                        Response.Write("<tr>")
                        Response.Write("<td align='center' colspan='3' nowrap valign='top' class='BorderTopSilver' width='100%'>")
                        If Trim(dtImage.Rows(intLoop).Item("ImageName")) <> "" Then
                            strVal1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) _
                                        & "SRImage\" & Trim(dtImage.Rows(intLoop).Item("ImageName"))
                            strVal1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                                       "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(strVal1, "/", "!~|") & _
                                       "&Width=140&Height=140"
                            Response.Write("<img style='cursor: pointer' alt='View Image' src='" & strVal1 & "' />")
                        Else : Response.Write("&nbsp;")
                        End If
                        Response.Write("</td>")
                        Response.Write("</tr>")
                        Response.Write("</table>")
                    Else : Response.Write("&nbsp;")
                    End If
                    ' -----------------------------------------------------------------
                    Response.Write("</td>")

                    intLoop += 1 : iCol += 1
                Loop
                Response.Write("</tr>") : iRow += 1
            End While

            Response.Write("</table></td></tr>")
            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '==============End - Image Matrix Table ================================================
        End Sub
        Public Sub DisplayVendorsPriceQuote()
            If IsNothing(dtPriceComp) Then Exit Sub
            If dtPriceComp.Rows.Count < 1 Then Exit Sub

            Dim i, iCount As Integer
            Dim strEnclSmplRqst As String

            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr bgcolor='yellow'>")
            Response.Write("<td nowrap colspan='5' align='left' valign='middle' class='questext2 Bold SmallCaps'>&nbsp;Price Comparison&nbsp;</td>")
            Response.Write("</tr>")

            iCount = dtPriceComp.Rows.Count

            For i = 0 To dtPriceComp.Rows.Count - 1
                strEnclSmplRqst = "href='javascript:SRqstHdr(" & Chr(34) & Trim(dtPriceComp.Rows(i).Item("pRowID")) & Chr(34) & ")'"

                Response.Write("<tr>")
                Response.Write("<td nowrap width='1%' align='left' valign='top' class='BorderRightSilver BorderTopSilver " & IIf(iCount = 1, "BorderBottomSilver", "") & "'>")
                Response.Write("&nbsp;<img src=' " & IIf(dtPriceComp.Rows(i).Item("Status") = "65", FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CrossBlue), IIf(dtPriceComp.Rows(i).Item("Status") = "50", FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CloseBlue), IIf(dtPriceComp.Rows(i).Item("Status") = "20", FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.Ready), FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.OpenBlue)))) & "' />")
                Response.Write("</td>")
                Response.Write("<td width='96%' align='left' valign='top' class='BorderRightSilver BorderTopSilver " & IIf(iCount = 1, "BorderBottomSilver", "") & "'>")
                Response.Write("<a " & strEnclSmplRqst & " class='questions XXSmall'>" & Trim(dtPriceComp.Rows(i).Item("VendorDs")) & "&nbsp;</a>")
                Response.Write("</td>")
                Response.Write("<td width='1%' align='left' valign='top' class='BorderRightSilver BorderTopSilver " & IIf(iCount = 1, "BorderBottomSilver", "") & "'>")
                Response.Write("<a " & strEnclSmplRqst & " class='questions XXSmall'>" & Trim(dtPriceComp.Rows(i).Item("CurrencyDescr")) & "&nbsp;</a>")
                Response.Write("</td>")
                Response.Write("<td nowrap width='1%' align='right' valign='top' class='BorderRightSilver BorderTopSilver " & IIf(iCount = 1, "BorderBottomSilver", "") & "'>")
                Response.Write("<a " & strEnclSmplRqst & " class='questions XXSmall'>" & Format(dtPriceComp.Rows(i).Item("QuotedPrice"), "##,##0.000") & "&nbsp;</a>")
                Response.Write("</td>")
                Response.Write("<td width='1%' align='left' valign='top' class='BorderTopSilver " & IIf(iCount = 1, "BorderBottomSilver", "") & "'>")
                Response.Write("<a " & strEnclSmplRqst & " class='questions XXSmall'>" & Trim(dtPriceComp.Rows(i).Item("PriceTermDescr")) & "&nbsp;</a>")
                Response.Write("</td>")
                Response.Write("</tr>")
                iCount -= 1
            Next
            Response.Write("</table>")

        End Sub

        Public Sub DisplayProductSpecification()
            If Trim(dtHdr.Rows(0).Item("ProductID")) = "" Then Exit Sub

            Dim intLoop As Integer

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "ProductSpecification")
            '================== Product Spec Header ================================================
            Response.Write("<table name='exHdrProductSpecification' id='exHdrProductSpecification' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img id='exImgProductSpecification' name='exImgProductSpecification' style='cursor: pointer' " & _
                    " onclick='ShowTreeByID(" & Chr(34) & "ProductSpecification" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' />")
            Response.Write("</td>")

            Response.Write("<td nowrap colspan='2' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='ancProductSpecification' class='questions Bold SmallCaps' href='javascript:ShowTreeByID(" & Chr(34) & "ProductSpecification" & Chr(34) & ")'>")
            Response.Write("Product Specifications")
            If dtProdSpecs.Rows.Count > 0 Then Response.Write(" [" & Format(dtProdSpecs.Rows.Count, "##,##0") & "]")
            Response.Write("</a>")
            Response.Write("</td>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;</td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            If (blnEdit And Val(dtHdr.Rows(0).Item("Status"))) = 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='callSubmit(0)'/>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "ProductSpecification" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")
            '============== End - Product Spec Header ==============================================

            '============== Product Spec Table =====================================================
            ' -- Header ---------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td colspan='6' width='100%' valign='top' class='BorderLeftSilver BorderRightSilver'>")
            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr id='exProductSpecification' name='exProductSpecification' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            ' Sr No.
            Response.Write("<td width='1%' align='right' nowrap valign='top' class='BorderRightSilver BorderTopSilver silver questext2 Bold'>&nbsp;</td>")

            ' Parameter
            Response.Write("<td width='40%' colspan='2' align='left' valign='top' class='BorderRightSilver BorderTopSilver silver questext2 Bold'>&nbsp;")
            Response.Write("<a class='AncHomePage' href='" & "javascript:jsCallMasterForm(" & Chr(34) & "GEN_ENTRY" & Chr(34) & ", " & Chr(34) & "035" & Chr(34) & ", " & Chr(34) & "05" & Chr(34) & ", " & Chr(34) & "301085000" & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("ProductID")) & Chr(34) & ")" & "' >")
            Response.Write("Parameter</a>&nbsp;</td>")

            ' Specification
            Response.Write("<td width='59%' colspan='3' align='left' valign='top' class='BorderTopSilver silver questext2 Bold'>&nbsp;Specification&nbsp;</td>")
            Response.Write("</tr>")
            ' -------------------------------------------------------

            ' -- Details --------------------------------------------
            For intLoop = 0 To dtProdSpecs.Rows.Count - 1

                Response.Write("<tr id='exProductSpecification_" & intLoop & "' name='exProductSpecification_" & intLoop & "' " _
                    & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")

                ' Sr No.
                Response.Write("<td nowrap width='1%' align='right' nowrap valign='top' class='BorderRight BorderTopSilver'>" & (intLoop + 1) & ".")
                Response.Write("<input type='hidden' id='hdProdSpec_RowID_" & intLoop & "' name='hdProdSpec_RowID_" & intLoop & "' value='" & Trim(dtProdSpecs.Rows(intLoop).Item("pRowID")) & "' /> ")
                Response.Write("<input type='hidden' id='hdProdSpec_ProdSpecsID_" & intLoop & "' name='hdProdSpec_ProdSpecsID_" & intLoop & "'value='" & Trim(dtProdSpecs.Rows(intLoop).Item("ProdSpecsID")) & "' /> ")
                Response.Write("</td>")

                ' Parameter
                Response.Write("<td width='40%' colspan='2' align='left' valign='top' class='BorderRight BorderTopSilver questext2'>")
                Response.Write("&nbsp;" & Trim(dtProdSpecs.Rows(intLoop).Item("ProdSpecsDs")) & "&nbsp;")
                Response.Write("</td>")

                ' Specification
                Response.Write("<td width='59%' colspan='3' align='left' valign='top' class='BorderTopSilver'>")
                Response.Write("<input type='text' id='txtProdSpec_SRProdDescr_" & intLoop & "' name='txtProdSpec_SRProdDescr_" & intLoop & "' " & _
                    " value ='" & FrontObject.FixJSText(Trim(dtProdSpecs.Rows(intLoop).Item("ProdSpecsValue"))) & "' " & _
                    " " & IIf(intMode > 0, "", " readOnly ") & " " & _
                    " class='InputNoBorder questext2' style='width:100%;background-color:transparent' />")
                Response.Write("</td>")
                Response.Write("</tr>")
            Next
            ' -------------------------------------------------------
            Response.Write("</table></td></tr>")
            Response.Write("<tr>")
            Response.Write("<td colspan='6' class='BorderTopSilver FourPX'>&nbsp;")
            Response.Write("<input type='hidden' id='hdProductSpecification_Length' name='hdProductSpecification_Length' value='" & Val(dtProdSpecs.Rows.Count) & "' />")
            Response.Write("<input type='hidden' id='hdProductSpecification_Save' name='hdProductSpecification_Save' value='' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")
            '============== End - Product Spec Table ===============================================
        End Sub

        Public Sub DisplayCriticalAnalysisAndAeshteticCallOuts()
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "CriticalAnalysisAndCallOuts")
            '================= Critical Analysis & Call-outs Header ================================
            Response.Write("<table name='exHdrCriticalAnalysisAndCallOuts' id='exHdrCriticalAnalysisAndCallOuts' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "CriticalAnalysisAndCallOuts" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgCriticalAnalysisAndCallOuts' id='exImgCriticalAnalysisAndCallOuts' />")
            Response.Write("</td>")

            Response.Write("<td nowrap colspan='2' width='97%' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='CriticalAnalysisAndCallOuts' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "CriticalAnalysisAndCallOuts" & Chr(34) & ")'>")
            Response.Write("Critical Analysis & Aeshtetic Call-outs")
            If dtCritical.Rows.Count > 0 Then Response.Write(" [" & Format(dtCritical.Rows.Count, "##,##0") & "]")
            Response.Write("</a>")
            Response.Write("<input type='hidden' id='hdCritical_Save' name='hdCritical_Save' />")
            Response.Write("</td>")
            Response.Write("<td nowrap width='1%' id='exCriticalAnalysisAndCallOuts' name='exCriticalAnalysisAndCallOuts' align='right' valign='middle' class='BorderTopSilver' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            If intMode <> 0 Or blnEditCritical Then
                If (Val(dtHdr.Rows(0).Item("Status"))) = 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='callSubmit(0)'/>")
                Response.Write("<input name='btnAddCritical' id='btnAddCritical' class='InputButton AncHomePage XXSmall' type='button' value='Add' onclick='javascript:Critical_AddDetails()' />")
            End If
            Response.Write("&nbsp;</td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "CriticalAnalysisAndCallOuts" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")
            '============== End - Critical Analysis & Call-outs Header =============================

            '============== Critical Analysis & Call-outs Table ====================================
            Response.Write("<tr id='exCriticalAnalysisAndCallOuts' name='exCriticalAnalysisAndCallOuts' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderRightSilver silver'>")
            Response.Write("<table id='Critical_Table' name='Critical_Table' cellspacing='0' cellpadding='2' width='100%' border='0' borderColor='silver'></table>")
            Response.Write("</td></tr>")
            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '============== End - Critical Analysis & Call-outs Table ==============================
        End Sub

        Public Sub DisplayTechSpec()
            Dim i, j As Integer
            Dim strTemplateTypeID, strEnclDtlAnchor, strFile, strFile1 As String

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "TechncalSpecification")
            '================== Tech Spec Header ===================================================
            Response.Write("<table name='exHdrTechncalSpecification' id='exHdrTechncalSpecification' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "TechncalSpecification" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgTechncalSpecification' id='exImgTechncalSpecification' />")
            Response.Write("</td>")

            Response.Write("<td nowrap colspan='2' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='TechncalSpecification' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "TechncalSpecification" & Chr(34) & ")'>")
            Response.Write("Technical Specifications")
            If dtSpecs.Rows.Count > 0 Then Response.Write(" [" & Format(dtSpecs.Rows.Count, "##,##0") & "]")
            Response.Write("</a>")
            Response.Write("</td>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;</td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "TechncalSpecification" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")
            '============== End - Tech Spec Header =================================================

            '============== Tech Spec Table ========================================================
            Response.Write("<tr id='exTechncalSpecification' name='exTechncalSpecification' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderRightSilver'>")
            Response.Write("<table cellspacing='0' cellpadding='0' border='0'>")
            i = 0 : j = 0
            Do While i < dtSpecs.Rows.Count
                j += 1
                strTemplateTypeID = Trim(dtSpecs.Rows(i).Item("TemplateTypeID"))
                strEnclDtlAnchor = "javascript:SRTechSpecEntry(" & Chr(34) & Trim(dtSpecs.Rows(i).Item("TemplateTypeID")) & Chr(34) & ", " & Chr(34) & Trim(dtSpecs.Rows(i).Item("pRowID")) & Chr(34) & ")"

                '-- Tech Spec Name -------------------------------------
                Response.Write("<tr>")
                ' Sr No.
                Response.Write("<td align='right' nowrap valign='top' class='BorderRight BorderTopSilver' width='1%'>")
                Response.Write("" & (j) & ".&nbsp;</td>")

                ' Tech Spec Name
                Response.Write("<td align='left' valign='top' colspan='3' class='BorderTopSilver' width='99%'>")
                Response.Write("<a class='AncHomePage' " & IIf(Trim(strEnclDtlAnchor) = "", "", " href='" & strEnclDtlAnchor & "'") & ">" & Replace(dtSpecs.Rows(i).Item("MainDescr"), "'", "&#39;") & "</a>&nbsp;")
                Response.Write("</td>")
                Response.Write("</tr>")
                ' -------------------------------------------------------

                While i < dtSpecs.Rows.Count
                    If strTemplateTypeID <> Trim(dtSpecs.Rows(i).Item("TemplateTypeID")) Then Exit While

                    If Trim(dtSpecs.Rows(i).Item("pRowID")) <> "" Then
                        ' -- Title ----------------------------------------------
                        Response.Write("<tr>")
                        ' Sr No.
                        Response.Write("<td rowspan='2' align='right' nowrap valign='top' class='BorderRight' width='1%'>&nbsp;</td>")

                        ' Status
                        Response.Write("<td rowspan='2' align='left' nowrap valign='top' class='BorderLeft BorderTop' width='1#'>")
                        Response.Write("<img src='" & IIf(IsDBNull(dtSpecs.Rows(i).Item("recApproveDt")), FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.Hourglass), FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptIcon)) & "' />")
                        Response.Write("</td>")

                        ' Title
                        Response.Write("<td align='left' valign='top' class='BorderTop' width='97%'>")
                        Response.Write("<a class='questions Bold' " & IIf(Trim(strEnclDtlAnchor) = "", "", " href='" & strEnclDtlAnchor & "'") & ">" & Replace(dtSpecs.Rows(i).Item("Title"), "'", "&#39;") & "</a>&nbsp;")
                        Response.Write("</td>")

                        ' Attachment
                        Response.Write("<td rowspan='2' align='left' valign='top' class='BorderTop' width='1%'>&nbsp;")
                        If Trim(dtSpecs.Rows(i).Item("FileName")) <> "" Then
                            If Trim(dtSpecs.Rows(i).Item("FileIcon")) <> "" Then
                                strFile = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) & "images/" & Trim(dtSpecs.Rows(i).Item("FileIcon"))
                            Else
                                strFile = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/clip.gif"
                            End If
                            strFile1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Output/TechSpecs/" & Trim(dtSpecs.Rows(i).Item("FileName"))
                            Response.Write("<IMG style='CURSOR: pointer' alt='View Attachment' src='" & strFile & "' onclick='window.open(" & Chr(34) & strFile1 & Chr(34) & ")'>")
                        End If
                        Response.Write("&nbsp;</td>")
                        Response.Write("</tr>")
                        ' -------------------------------------------------------

                        ' -- Summary --------------------------------------------
                        Response.Write("<tr>")
                        Response.Write("<td align='left' valign='top' width='97%'>")
                        Response.Write("<a class='questions' " & IIf(Trim(strEnclDtlAnchor) = "", "", " href='" & strEnclDtlAnchor & "'") & ">" & Replace(Replace(Replace(dtSpecs.Rows(i).Item("ExtractDescr"), "'", "&#39;"), Chr(10), ""), Chr(13), "<br />") & "&nbsp;</a>")
                        Response.Write("</td>")
                        Response.Write("</tr>")
                        ' -------------------------------------------------------
                    End If

                    i += 1
                End While
            Loop
            Response.Write("</table></td></tr>")
            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '============== End - Tech Spec Table ==================================================
        End Sub

        Public Sub DisplayRemarks()
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "SRRemarks")
            Response.Write("<table name='exHdrSRRemarks' id='exHdrSRRemarks' " _
                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "SRRemarks" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgSRRemarks' id='exImgSRRemarks' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='4' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='Items' name='Items' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "SRRemarks" & Chr(34) & ")'>")
            Response.Write("Remarks</a></td>")

            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver BorderLeftWhite BorderRightSilver'>")
            If (blnEdit And Val(dtHdr.Rows(0).Item("Status"))) = 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='callSubmit(0)'/>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr id='exSRRemarks' name='exSRRemarks' " _
                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderRightSilver silver'>")
            Response.Write("<textarea id='txtSRRemarks' name='txtSRRemarks' TabIndex='189' rows='5' class='inputNoBorder questions' style='width:99%' " & IIf(intMode > 0, "", " readOnly ") & ">" & Replace(dtHdr.Rows(0).Item("Remarks"), "'", "&#039;") & "</textarea>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub

        Public Sub DisplayCourierSection(ByVal strSectionName As String)
            If Not blnCourierDtl Then Exit Sub
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, strSectionName)
            Response.Write("<br/>")
            Response.Write("<table name='exHdr" & strSectionName & "' id='exHdr" & strSectionName & "' " _
           & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
           & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")

            Response.Write("<td colspan='2' nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img id='exImg" & strSectionName & "' name='exImg" & strSectionName & "' style='cursor: pointer' " & _
                    " onclick='ShowTreeByID(" & Chr(34) & strSectionName & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' />")
            Response.Write("<a id='anc" & strSectionName & "' class='questions Bold SmallCaps' href='javascript:ShowTreeByID(" & Chr(34) & strSectionName & Chr(34) & ")'>")
            Response.Write("Courier Detail")
            Response.Write("</a>")
            Response.Write("</td>")


            Response.Write("<td colspan='2' align='right' valign='middle' class='BorderTopSilver'></td>")

            Response.Write("<td width='1%' colspan='' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")

            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & strSectionName & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")

            Response.Write("</tr>")

            Response.Write("<tr id='ex" & strSectionName & "' name='ex" & strSectionName & "' " _
              & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")

            Response.Write("<td colspan='6' width='100%' valign='top' class='BorderLeftSilver BorderRightSilver'>")


            Response.Write("<table id='TBL_" & strSectionName & "' name='TBL_" & strSectionName & "' cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr style='height:24px;'>")
            Response.Write("<td width='2%' nowrap colspan='1' align='left' valign='middle' class='BorderTop BorderLeft BorderRight questext2'>AirWay Bill No:</td>")
            Response.Write("<td nowrap colspan='3' align='left' valign='middle' class='BorderTop BorderRight'>")
            Response.Write("<input type='text' id='TxtAirWayNo' name='TxtAirWayNo' maxLength='50' class='InputBorder questext2' value='" & Trim(dtHdr.Rows(0).Item("CR_AirWayNo")) & "' style='width:36%' TabIndex='51' />&nbsp;&nbsp;")
            Response.Write("</td>")
            Response.Write("<td  width='2%' width='2%' nowrap colspan='1' rowspan='3' align='left' valign='top' class='BorderTop BorderRight questext2'>Description:</td>")
            Response.Write("<td  nowrap colspan='1' rowspan='3' align='left' valign='top' class='BorderTop BorderRight'>")
            Response.Write("<textarea id='txtCSRemarks' name='txtCSRemarks' MaxLength='100' rows='5' class='inputNoBorder questions' style='width:95%' " & IIf(intMode > 0, "", " readOnly ") & ">" & Replace(dtHdr.Rows(0).Item("CR_Desc"), "'", "&#039;") & "</textarea>")
            Response.Write("</td>")
            Response.Write("</tr>")


            Response.Write("<tr style='height:24px;'>")
            Response.Write("<td width='2%' nowrap colspan='1' align='left' valign='middle' class='BorderTop BorderLeft BorderRight questext2'>Dispatch Date:</td>")
            Response.Write("<td width='28%' nowrap colspan='1' align='left' valign='middle' class='BorderTop BorderRight'>")
            Response.Write(FrontObject.GetC1DateTextHTML("txtCSDispatchDt", "hdCSDispatchDt", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("CR_DispatchDt")), , intMode > 0))
            Response.Write("</td>")
            Response.Write("<td width='2%' nowrap colspan='1' align='left' valign='middle' class='BorderTop BorderRight questext2'>Received Date:</td>")
            Response.Write("<td  width='28%' nowrap colspan='1' align='left' valign='middle' class='BorderTop BorderRight'>")
            Response.Write(FrontObject.GetC1DateTextHTML("txtCSReceivedDt", "hdCSReceivedDt", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("CR_ReceivedDt")), , intMode > 0))
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr style='height:24px;'>")
            Response.Write("<td width='2%' nowrap colspan='1' align='left' valign='middle' class='BorderTop BorderLeft BorderRight questext2'>From:</td>")
            Response.Write("<td width='28%' nowrap colspan='1' align='left' valign='middle' class='BorderTop BorderRight'>")
            Response.Write("<input type='text' id='TxtSource' name='TxtSource' maxLength='50' class='InputBorder questext2' value='" & Trim(dtHdr.Rows(0).Item("CR_From")) & "' style='width:80%' TabIndex='51' />&nbsp;&nbsp;")
            Response.Write("</td>")
            Response.Write("<td  width='2%' nowrap colspan='1' align='left' valign='middle' class='BorderTop BorderRight questext2'>To:</td>")
            Response.Write("<td nowrap colspan='1' align='left' valign='middle' class='BorderTop BorderRight'>")
            Response.Write("<input type='text' id='TxtDestination' name='TxtDestination' maxLength='50' class='InputBorder questext2' value='" & Trim(dtHdr.Rows(0).Item("CR_To")) & "' style='width:80%' TabIndex='51' />&nbsp;&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")


            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td colspan='6' class='BorderTopSilver FourPX'>&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("</table>")
            Response.Write("<br/>")
        End Sub

#Region " Get Container CBM & Weight "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetContainterDetails(ByVal strContainterID As String) As String
            FrontObject = New FrontCommon(HttpContext.Current.Session("CommonFxn"))
            GetContainterDetails = FrontObject.RetrieveInfo("GenMst", "pGenRowID = '" & strContainterID & "'", "Str(numVal1,12,3) +'|'+ Str(numVal2,12,3)")
        End Function
#End Region
#End Region

#Region " Save Data "
        Private Sub btnSubmit_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSubmit.ServerClick
            If Not blnAdvanceMode Then

                Dim strSubQry, strActiveSRID, aBulkUpdateID() As String
                Dim blnHdrDirty, blnPQDirty, blnProdSpecsDirty, blnColorDirty, blnCADirty, blnImgDirty, _
                    blnComponentDirty, blnCostsheetDirty, blnSellingPriceDirty As Boolean
                Dim dtTnAEndDate As Date
                Dim iBulkUpdateID, intAdjustPaddingDays, intEnable As Integer

                iBulkUpdateID = Val(Request("hdBulkUpdateID"))
                aBulkUpdateID = Trim(Request("hdBulkUpdateAddParam")).Split("|")
                If aBulkUpdateID.Length < 4 Then ReDim Preserve aBulkUpdateID(3)

                strSubQry = "" : intCloseMe = -1 : blnHdrDirty = False : blnPQDirty = False : blnProdSpecsDirty = False : blnCADirty = False : blnImgDirty = False : blnRefresh = False
                ' -- Get Data from Forms to DataTables ------------------------------------
                If intMode > 0 Or blnEditPriceQuote Or blnEditImage Or blnEditTechnicalSpecs Or blnLogistics Then
                    blnHdrDirty = GetSampleRequestHeader()
                    blnPQDirty = GetPriceQuote()
                    blnProdSpecsDirty = GetProductSpecs()
                    blnImgDirty = GetImageDetails()
                    blnColorDirty = GetColorDetails()
                    blnComponentDirty = GetComponent()
                    If Not blnHdrDirty Then blnHdrDirty = blnColorDirty
                    If blnEditCostsheet Then
                        blnCostsheetDirty = GetSampleCostsheet()
                        blnSellingPriceDirty = GetSellingPrice()
                    End If

                End If
                If intMode > 0 Or blnEditCritical Then blnCADirty = GetCriticalAnalysis()

                intEnable = -1
                If iBulkUpdateID = 20 Or iBulkUpdateID = 50 Then      '' 20 - Approve; 50 - Close / Change Request
                    strSubQry = " Status = '" & iBulkUpdateID & "', recStatusDt = getdate(), "

                ElseIf iBulkUpdateID = 342 Then  '' 342 - Rework Clpsed or Approved SR
                    strSubQry = " Status = '00', recStatusDt = getdate(), "

                ElseIf iBulkUpdateID = 340 Or iBulkUpdateID = 343 Then  '' 340 - Cancel; 343 - Rework Cancelled SR
                    If iBulkUpdateID = 343 Then
                        strActiveSRID = CheckIfAnyActiveSR(Trim(dtHdr.Rows(0).Item("CustomerID")), Trim(dtHdr.Rows(0).Item("VendorID")), Trim(dtHdr.Rows(0).Item("ItemID")), Trim(dtHdr.Rows(0).Item("ColorID")))
                        If Trim(strActiveSRID) <> "" Then
                            strpRowID = Trim(strActiveSRID)
                            LoadDataTables()
                            Exit Sub
                        End If
                    End If
                    strSubQry = " Status = '" & IIf(iBulkUpdateID = 340, "65", "00") & "', " & _
                        " recStatusDt = " & IIf(Trim(aBulkUpdateID(2)) = "", "getDate()", CommonFxn.DateCheck.GetStr2DateToSave(Trim(aBulkUpdateID(2)))) & ", " & _
                        " SRCancelReasonID = " & IIf(Trim(aBulkUpdateID(0)) = "", "null", "'" & Trim(aBulkUpdateID(0)) & "'") & ", " & _
                        " SRCancelReasonDescr = '" & Replace(Trim(aBulkUpdateID(1)), "'", "''") & "', "
                End If
                ' -------------------------------------------------------------------------

                ' --- Update Item Status(Disable/Enable) ----------------------------------
                If Val(aBulkUpdateID(3)) > 0 Then
                    '' If Reworked Cancel SR and Disable Item
                    If iBulkUpdateID = 340 And Val(dtHdr.Rows(0).Item("ItemStatus")) = 1 Then
                        intEnable = 0
                    ElseIf iBulkUpdateID = 343 And Val(dtHdr.Rows(0).Item("ItemStatus")) = 0 Then
                        intEnable = 1
                    Else : intEnable = -1
                    End If
                    If intEnable >= 0 Then
                        strSubQry = ""
                        strSubQry &= Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01")) & " No. " & FrontObject.removeZeros(dtHdr.Rows(0).Item("pRowID"), 3)
                        strQry = Trim(Request("hdCancelReasonID")) & "|" & Trim(Request("hdCancelReasonDs")) _
                            & "|" & CommonFxn.DateCheck.GetStr2DateToSave(Trim(Request("hdCancelDate")))
                        If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                            POFxn.SaveItemStatus(Trim(dtHdr.Rows(0).Item("ItemID")), intEnable, strQry, Trim(dtHdr.Rows(0).Item("ItemNo")), strSubQry)
                        Else
                            POFxn.SaveItemStatus(Trim(dtHdr.Rows(0).Item("ItemID")), intEnable, strQry, FrontObject.removeZeros(dtHdr.Rows(0).Item("ItemNo")), strSubQry)
                        End If
                    End If
                End If
                ' -------------------------------------------------------------------------

                ' -- Server Size Validation -----------------------------------------------
                '' Validate Sample Request Date
                'strQry = FrontObject.IsHoliday(dtHdr.Rows(0).Item("RqstDT"))
                'If Trim(strQry) Then
                '    dtHdr.Rows(0).Item("RqstDT") = FrontObject.GetWorkingDay(dtHdr.Rows(0).Item("TnAEndDt"), 1)
                '    ErrorCode2Msg("Cannot Sample Request date, " & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("RqstDT"), intDtFormat, True) & ", is " & Trim(strQry) & ". The date has been revised.  Please Review & Update.")
                '    Exit Sub
                'End If

                ' Validate TnA End Date
                If Not IsDBNull(dtHdr.Rows(0).Item("TnAEndDt")) Then
                    dtTnAEndDate = dtHdr.Rows(0).Item("TnAEndDt")
                    If Not blnCanPlanOnHoliday Then dtTnAEndDate = FrontObject.GetWorkingDay(dtTnAEndDate, -1)
                    intAdjustPaddingDays = DateDiff(DateInterval.Day, dtTnAEndDate, dtHdr.Rows(0).Item("TnAEndDt"))
                    If intAdjustPaddingDays <> 0 Then
                        dtHdr.Rows(0).Item("PaddingDays") += intAdjustPaddingDays
                        dtHdr.Rows(0).Item("TnAEndDt") = dtTnAEndDate
                        ErrorCode2Msg("Cannot set T & A End Date on a holiday, Padding days have been adjusted.  Please Review & Update.")
                        Exit Sub
                    End If
                End If
                ' -------------------------------------------------------------------------

                ' -- Save Data ------------------------------------------------------------
                If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                    ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                    Exit Sub
                End If

                If blnHdrDirty Then
                    strSubQry &= " CustBuyerID = " & IIf(Trim(dtHdr.Rows(0).Item("CustBuyerID")) = "", "Null", "'" & dtHdr.Rows(0).Item("CustBuyerID") & "'") & ", " & _
                        " CustDeptID = " & IIf(Trim(dtHdr.Rows(0).Item("CustDeptID")) = "", "Null", "'" & dtHdr.Rows(0).Item("CustDeptID") & "'") & ", " & _
                        " VendorID = " & IIf(Trim(dtHdr.Rows(0).Item("VendorID")) = "", "'" & Trim(CommonFxn.Company.Company.Item("AssoID")) & "'", "'" & dtHdr.Rows(0).Item("VendorID") & "'") & ", " & _
                        " VendorID1 = " & IIf(Trim(dtHdr.Rows(0).Item("VendorID1")) = "", "NULL", "'" & dtHdr.Rows(0).Item("VendorID1") & "'") & ", " & _
                        " VendorID2 = " & IIf(Trim(dtHdr.Rows(0).Item("VendorID2")) = "", "Null", "'" & dtHdr.Rows(0).Item("VendorID2") & "'") & ", " & _
                        " Remarks = '" & Replace(Trim(dtHdr.Rows(0).Item("Remarks")), "'", "''") & "', " & _
                        " ThemeID = " & IIf(Trim(dtHdr.Rows(0).Item("ThemeID")) = "", "Null", "'" & dtHdr.Rows(0).Item("ThemeID") & "'") & ", " & _
                        " SampleSubRefID = '" & Replace(Trim(dtHdr.Rows(0).Item("SampleSubRefID")), "'", "''") & "', " & _
                        " SampleRefOrderNo = '" & Replace(Trim(dtHdr.Rows(0).Item("SampleRefOrderNo")), "'", "''") & "', " & _
                        " VenMerchID = " & IIf(Trim(dtHdr.Rows(0).Item("VenMerchID")) = "", "Null", "'" & dtHdr.Rows(0).Item("VenMerchID") & "'") & ", " & _
                        " SeasonID = " & IIf(Trim(dtHdr.Rows(0).Item("SeasonID")) = "", "Null", "'" & dtHdr.Rows(0).Item("SeasonID") & "'") & ", " & _
                        " POSeasonID = " & IIf(Trim(dtHdr.Rows(0).Item("POSeasonID")) = "" Or Trim(dtHdr.Rows(0).Item("POSeasonID")) = Trim(dtHdr.Rows(0).Item("SeasonID")), "Null", "'" & dtHdr.Rows(0).Item("POSeasonID") & "'") & ", " & _
                        " DesignerID = " & IIf(Trim(dtHdr.Rows(0).Item("DesignerID")) = "", "Null", "'" & dtHdr.Rows(0).Item("DesignerID") & "'") & ", " & _
                        " DesignerTeamID = " & IIf(Trim(dtHdr.Rows(0).Item("DesignerTeamID")) = "", "Null", "'" & dtHdr.Rows(0).Item("DesignerTeamID") & "'") & ", " & _
                        " QRID = " & IIf(Trim(dtHdr.Rows(0).Item("QRID")) = "", "Null", "'" & dtHdr.Rows(0).Item("QRID") & "'") & ", " & _
                        " QPAID = " & IIf(Trim(dtHdr.Rows(0).Item("QPAID")) = "", "Null", "'" & dtHdr.Rows(0).Item("QPAID") & "'") & ", " & _
                        " LRID = " & IIf(Trim(dtHdr.Rows(0).Item("LRID")) = "", "Null", "'" & dtHdr.Rows(0).Item("LRID") & "'") & ", " & _
                        " SampleTypeID = " & IIf(Trim(dtHdr.Rows(0).Item("SampleTypeID")) = "", "Null", "'" & dtHdr.Rows(0).Item("SampleTypeID") & "'") & ", " & _
                        " IsPriceOkay = " & Val(dtHdr.Rows(0).Item("IsPriceOkay")) & ", " & _
                        " CurrencyID = " & IIf(Trim(dtHdr.Rows(0).Item("CurrencyID")) = "", "Null", "'" & dtHdr.Rows(0).Item("CurrencyID") & "'") & ", " & _
                        " INRAmount = " & IIf(Trim(dtHdr.Rows(0).Item("INRAmount")) = "", "Null", "'" & dtHdr.Rows(0).Item("INRAmount") & "'") & ", " & _
                        " PLT = " & IIf(Trim(dtHdr.Rows(0).Item("PLT")) = "", "Null", "'" & dtHdr.Rows(0).Item("PLT") & "'") & ", " & _
                        " MOQ = " & IIf(Trim(dtHdr.Rows(0).Item("MOQ")) = "", "Null", "'" & dtHdr.Rows(0).Item("MOQ") & "'") & ", " & _
                        " PriceTermID = " & IIf(Trim(dtHdr.Rows(0).Item("PriceTermID")) = "", "Null", "'" & dtHdr.Rows(0).Item("PriceTermID") & "'") & ", " & _
                        " PaymentTermID = " & IIf(Trim(dtHdr.Rows(0).Item("PaymentTermID")) = "", "Null", "'" & dtHdr.Rows(0).Item("PaymentTermID") & "'") & ", " & _
                        " CustRefNo = '" & Replace(Trim(dtHdr.Rows(0).Item("CustRefNo")), "'", "''") & "', " & _
                        " CustRefNo2 = '" & Replace(Trim(dtHdr.Rows(0).Item("CustRefNo2")), "'", "''") & "', " & _
                        " VenRefNo = '" & Replace(Trim(dtHdr.Rows(0).Item("VenRefNo")), "'", "''") & "', " & _
                        " ItemDescr = '" & Replace(Trim(dtHdr.Rows(0).Item("ItemDescr")), "'", "''") & "', " & _
                        " RecvdDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("RecvdDt"))) & ", " & _
                        " RqstDT = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("RqstDT"))) & ", " & _
                        " ReqdDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ReqdDt"))) & ", " & _
                        " VendorTargetDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("VendorTargetDt"))) & ", " & _
                        " PaddingDays = " & dtHdr.Rows(0).Item("PaddingDays") & ", " & _
                        " TnAEndDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("TnAEndDt"))) & ", " & _
                        " SBaseMaterial = " & IIf(Trim(dtHdr.Rows(0).Item("SBaseMaterial")) = "", "NULL", "'" & dtHdr.Rows(0).Item("SBaseMaterial") & "'") & ", " & _
                        " SRImageRowID = " & IIf(Trim(dtHdr.Rows(0).Item("SRImageRowID")) = "", "Null", "'" & dtHdr.Rows(0).Item("SRImageRowID") & "'") & ", " & _
                        " ExpOrderQty = " & dtHdr.Rows(0).Item("ExpOrderQty") & ", " & _
                        " ExpOrderValue = " & dtHdr.Rows(0).Item("ExpOrderValue") & ", " & _
                        " ExpOrderDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ExpOrderDt"))) & ", " & _
                        " ExpOrderShipDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ExpOrderShipDt"))) & ", " & _
                        " IDescr = '" & Replace(Trim(dtHdr.Rows(0).Item("IDescr")), "'", "''") & "', " & _
                        " ICBM = " & dtHdr.Rows(0).Item("ICBM") & ", " & _
                        " IWt = " & dtHdr.Rows(0).Item("IWt") & ", " & _
                        " ItQtyContainer1 = " & dtHdr.Rows(0).Item("ItQtyContainer1") & ", " & _
                        " ItQtyContainer2 = " & dtHdr.Rows(0).Item("ItQtyContainer2") & ", " & _
                        " ItQtyContainer3 = " & dtHdr.Rows(0).Item("ItQtyContainer3") & ", " & _
                        " ItQtyContainer4 = " & dtHdr.Rows(0).Item("ItQtyContainer4") & ", " & _
                        " IDimension = '" & Replace(Trim(dtHdr.Rows(0).Item("IDimension")), "'", "''") & "', " & _
                        " InnerPly = " & Val(dtHdr.Rows(0).Item("InnerPly")) & ", " & _
                        " IDimn = '" & Replace(Trim(dtHdr.Rows(0).Item("IDimn")), "'", "''") & "', " & _
                        " IPQty = " & dtHdr.Rows(0).Item("IPQty") & ", " & _
                        " IPCBM = " & dtHdr.Rows(0).Item("IPCBM") & ", " & _
                        " IPWt = " & dtHdr.Rows(0).Item("IPWt") & ", " & _
                        " IPDescr = '" & Replace(Trim(dtHdr.Rows(0).Item("IPDescr")), "'", "''") & "', " & _
                        " IPDimn = '" & Replace(Trim(dtHdr.Rows(0).Item("IPDimn")), "'", "''") & "', " & _
                        " IPMargin = '" & Replace(Trim(dtHdr.Rows(0).Item("IPMargin")), "'", "''") & "', " & _
                        " IPNo = '" & Replace(Trim(dtHdr.Rows(0).Item("IPNo")), "'", "''") & "', " & _
                        " InnerBarcode = '" & Replace(Trim(dtHdr.Rows(0).Item("InnerBarcode")), "'", "''") & "', " & _
                        " InnerBarcodeValue = '" & Replace(Trim(dtHdr.Rows(0).Item("InnerBarcodeValue")), "'", "''") & "', " & _
                        " OPQty = " & dtHdr.Rows(0).Item("OPQty") & ", " & _
                        " OPCBM = " & dtHdr.Rows(0).Item("OPCBM") & ", " & _
                        " OPWt = " & dtHdr.Rows(0).Item("OPWt") & ", " & _
                        " OpWtDescr = " & dtHdr.Rows(0).Item("OpWtDescr") & ", " & _
                        " OPDescr = '" & Replace(Trim(dtHdr.Rows(0).Item("OPDescr")), "'", "''") & "', " & _
                        " OPMargin = '" & Replace(Trim(dtHdr.Rows(0).Item("OPMargin")), "'", "''") & "', " & _
                        " MasterPly = " & Val(dtHdr.Rows(0).Item("MasterPly")) & ", " & _
                        " MstPackBarcode = '" & Replace(Trim(dtHdr.Rows(0).Item("MstPackBarcode")), "'", "''") & "', " & _
                        " MstPackBarcodeValue = '" & Replace(Trim(dtHdr.Rows(0).Item("MstPackBarcodeValue")), "'", "''") & "', " & _
                        " MPType = " & IIf(Trim(dtHdr.Rows(0).Item("MPType")) = "", "Null", "'" & dtHdr.Rows(0).Item("MPType") & "'") & ", " & _
                        " PalletQty = " & dtHdr.Rows(0).Item("PalletQty") & ", " & _
                        " PalletCBM = " & dtHdr.Rows(0).Item("PalletCBM") & ", " & _
                        " PalletWt = " & dtHdr.Rows(0).Item("PalletWt") & ", " & _
                        " PalletDescr = '" & Replace(Trim(dtHdr.Rows(0).Item("PalletDescr")), "'", "''") & "', " & _
                        " PalletDimn = '" & Replace(Trim(dtHdr.Rows(0).Item("PalletDimn")), "'", "''") & "', " & _
                        " PalletBarcode = '" & Replace(Trim(dtHdr.Rows(0).Item("PalletBarcode")), "'", "''") & "', " & _
                        " PalletBarcodeValue = '" & Replace(Trim(dtHdr.Rows(0).Item("PalletBarcodeValue")), "'", "''") & "', " & _
                        " UPCValue = '" & Replace(Trim(dtHdr.Rows(0).Item("UPCValue")), "'", "''") & "', " & _
                        " UPC = '" & Replace(Trim(dtHdr.Rows(0).Item("UPC")), "'", "''") & "', " & _
                        " SizeID = " & IIf(Trim(dtHdr.Rows(0).Item("SizeID")) = "", "Null", "'" & dtHdr.Rows(0).Item("SizeID") & "'") & ", " & _
                        " SQty = " & dtHdr.Rows(0).Item("SQty") & ", DispatchedQty = " & dtHdr.Rows(0).Item("DispatchedQty") & ",RequestQty = " & dtHdr.Rows(0).Item("RequestQty") & ",  " & _
                        " SampleStatusDescr = '" & Replace(Trim(dtHdr.Rows(0).Item("SampleStatusDescr")), "'", "''") & "', " & _
                        " SmplDescr = '" & Replace(Trim(dtHdr.Rows(0).Item("SmplDescr")), "'", "''") & "', " & _
                        " SmplDimn = '" & Replace(Trim(dtHdr.Rows(0).Item("SmplDimn")), "'", "''") & "', " & _
                        " SmplUPCValue = '" & Replace(Trim(dtHdr.Rows(0).Item("SmplUPCValue")), "'", "''") & "', " & _
                        " SmplUPC = '" & Replace(Trim(dtHdr.Rows(0).Item("SmplUPC")), "'", "''") & "', " & _
                        " SmplWeight = " & Val(dtHdr.Rows(0).Item("SmplWeight")) & ", " & _
                        " SmplWeightUnit = " & Val(dtHdr.Rows(0).Item("SmplWeightUnit")) & ", " & _
                        " SmplCBM = " & Val(dtHdr.Rows(0).Item("SmplCBM")) & ", " & _
                        " ColorID = '" & Trim(dtHdr.Rows(0).Item("ColorID")) & "', " & _
                        " SmplCost = '" & Val(dtHdr.Rows(0).Item("SmplCost")) & "', " & _
                        " PBaseMaterial = '" & dtHdr.Rows(0).Item("PBaseMaterial") & "', " & _
                        " Min_20Ft= " & IIf(Trim(dtHdr.Rows(0).Item("Min_20Ft")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("Min_20Ft")) & "'") & ",  " & _
                        " Max_20Ft= " & IIf(Trim(dtHdr.Rows(0).Item("Max_20Ft")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("Max_20Ft")) & "'") & ",  " & _
                        " Min_40Ft= " & IIf(Trim(dtHdr.Rows(0).Item("Min_40Ft")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("Min_40Ft")) & "'") & ",  " & _
                        " Max_40Ft= " & IIf(Trim(dtHdr.Rows(0).Item("Max_40Ft")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("Max_40Ft")) & "'") & ",  " & _
                        " Min_40Ft_HC= " & IIf(Trim(dtHdr.Rows(0).Item("Min_40Ft_HC")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("Min_40Ft_HC")) & "'") & ",  " & _
                        " Max_40Ft_HC= " & IIf(Trim(dtHdr.Rows(0).Item("Max_40Ft_HC")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("Max_40Ft_HC")) & "'") & ",  " & _
                        " CbmBlnc_20= " & IIf(Trim(dtHdr.Rows(0).Item("CbmBlnc_20")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("CbmBlnc_20")) & "'") & ",  " & _
                        " CbmBlnc_40= " & IIf(Trim(dtHdr.Rows(0).Item("CbmBlnc_40")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("CbmBlnc_40")) & "'") & ",  " & _
                        " PORef= " & IIf(Trim(dtHdr.Rows(0).Item("PORef")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("PORef")) & "'") & ",  " & _
                        " CR_AirWayNo = '" & Replace(Trim(dtHdr.Rows(0).Item("CR_AirWayNo")), "'", "''") & "', " & _
                        " CR_DispatchDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("CR_DispatchDt"))) & ", " & _
                        " CR_ReceivedDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("CR_ReceivedDt"))) & ", " & _
                        " CR_From = '" & Replace(Trim(dtHdr.Rows(0).Item("CR_From")), "'", "''") & "', " & _
                        " CR_To = '" & Replace(Trim(dtHdr.Rows(0).Item("CR_To")), "'", "''") & "', " & _
                        " CR_Desc = '" & Replace(Trim(dtHdr.Rows(0).Item("CR_Desc")), "'", "''") & "', " & _
                        " VerifyStatus = 1, " & _
                        " PaymentType = " & Val(dtHdr.Rows(0).Item("PaymentType")) & ",  "

                    '----------------------------------------------------------------------------------------
                End If

                If Trim(strSubQry) <> "" Then
                    strQry = " Update SampleRqstHdr set " & strSubQry & " " & _
                        " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                        " Where pRowID =  '" & strpRowID & "'"
                    If CommonFxn.ExecuteQuery(strQry, strpRowID, "Updation", "SampleRqstHdr") < 0 Then
                        ErrorCode2Msg("Could not Update Sample Header Information !!")
                        CommonFxn.ExecuteQuery("Rollback Tran")
                        Exit Sub
                    End If
                End If
                ' -------------------------------------------------------------------------

                ' --- Save Color-----------------------------------------------------------
                ' If blnColorDirty Then
                If Not SaveColorDetails(strpRowID) Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    Exit Sub
                End If
                ' End If
                ' -------------------------------------------------------------------------

                ' -- Save Component -------------------------------------------------------
                If blnComponentDirty Then
                    If Not SaveComponent(strpRowID) Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        Exit Sub
                    End If
                End If
                ' -------------------------------------------------------------------------

                ' --- Save Sample Costsheet -----------------------------------------------
                If blnCostsheetDirty And strpRowID <> "" Then
                    If Not SaveSampleCostsheet() Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not update Sample Costsheet.")
                        Exit Sub
                    End If
                End If
                ' -------------------------------------------------------------------------

                ' --- Update Item Costsheet -----------------------------------------------
                If blnCostsheetDirty AndAlso strpRowID <> "" AndAlso Trim(Request("chkUpdateItem")) = "1" Then
                    If Not SaveStyleCostsheet() Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not update Sample Costsheet.")
                        Exit Sub
                    End If
                End If
                ' -------------------------------------------------------------------------

                ' --- Save Selling Price Sheet --------------------------------------------
                If blnSellingPriceDirty And strpRowID <> "" Then
                    If Not SaveSellingPrice() Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not update Sample Costsheet.")
                        Exit Sub
                    End If
                End If
                ' -------------------------------------------------------------------------

                ' -- Save Price Quote -----------------------------------------------------
                If blnPQDirty Then
                    If Not SavePriceQuote(strpRowID) Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        Exit Sub
                    End If
                End If
                ' -------------------------------------------------------------------------

                ' -- Save Product Specification -------------------------------------------
                If blnProdSpecsDirty Then
                    If Not SaveProductSpecs(strpRowID) Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        Exit Sub
                    End If
                End If
                ' -------------------------------------------------------------------------

                ' -- Save Critical Analysis -----------------------------------------------
                If blnCADirty Then
                    If Not SaveCriticalAnalysis(strpRowID) Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        Exit Sub
                    End If
                End If
                ' -------------------------------------------------------------------------

                ' -- Save Images ----------------------------------------------------------
                If blnImgDirty Then
                    If Not SaveImageDetails() Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        Exit Sub
                    End If
                End If
                ' -------------------------------------------------------------------------

                ' --- Update Item Master --------------------------------------------------
                If dtHdr.Rows(0).Item("ItemDirty") = 1 Then
                    If Not UpdateItemMaster() Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        Exit Sub
                    End If
                End If
                ' -------------------------------------------------------------------------
                ' ===========================================================================================================
                CommonFxn.ExecuteQuery("Commit Tran")

                ' ------ Create New SR, if Change Request --------------------------------------------------
                If iBulkUpdateID = 50 Then
                    CreateNewSR_OnChangeRequest()
                End If
                ' -------------------------------------------------------------------------------------------

                blnRefresh = True
                intCloseMe = IIf(InStr("__20__", "_" & Val(iBulkUpdateID) & "_") > 0 Or Trim(aBulkUpdateID(0)) & Trim(aBulkUpdateID(1)) <> "", 1, 0)
                If intCloseMe = 0 Then LoadDataTables()
                ErrorCode2Msg("")
            Else
                Dim strSubQry, strActiveSRID, aBulkUpdateID(), strTheameID, strthemeDescr, strdesignerDescr, strdesignerID As String
                Dim blnHdrDirty, blnPQDirty, blnProdSpecsDirty, blnColorDirty, blnCADirty, blnImgDirty, _
                    blnComponentDirty, blnCostsheetDirty, blnSellingPriceDirty As Boolean
                Dim dtTnAEndDate As Date
                Dim iBulkUpdateID, intAdjustPaddingDays, intEnable As Integer
                strTheameID = ""
                If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                    ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                    Exit Sub
                End If

                ''****For Theme Master Check and Execute Added BY Niraj 13 Mar 2015*****""

                If Trim(Request("hdThemeID")) = "NEW" Then
                    strthemeDescr = Trim(Request("hdTheme"))
                    If Trim(Request("hdTheme")) <> "" Then
                        strTheameID = CreateThemeMaster(strthemeDescr)
                    End If
                Else
                    strTheameID = Trim(Request("hdThemeID"))
                End If

                ''****For Theme Master Check and Execute*****""

                ''****For Designer Master Check and Execute Added BY Niraj 14 Mar 2015*****""

                'If Trim(Request("hdDesignerID")) = "NEW" And Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~13~11")) = 2 Then
                '    strdesignerDescr = Trim(Request("hdDesigner"))
                '    If Trim(Request("hdDesigner")) <> "" Then
                '        ''strdesignerID = CreateThemeMaster(strthemeDescr)
                '    End If
                'Else
                '    strdesignerID = Trim(Request("hdDesignerID"))
                'End If

                ''****For Designer Master Check and Execute Added BY Niraj 14 Mar 2015*****""





                iBulkUpdateID = Val(Request("hdBulkUpdateID"))
                aBulkUpdateID = Trim(Request("hdBulkUpdateAddParam")).Split("|")
                If aBulkUpdateID.Length < 4 Then ReDim Preserve aBulkUpdateID(3)

                strSubQry = "" : intCloseMe = -1 : blnHdrDirty = False : blnPQDirty = False : blnProdSpecsDirty = False : blnCADirty = False : blnImgDirty = False : blnRefresh = False
                ' -- Get Data from Forms to DataTables ------------------------------------
                If intMode > 0 Or blnEditPriceQuote Or blnEditImage Or blnEditTechnicalSpecs Or blnLogistics Then

                    blnHdrDirty = GetSampleRequestHeader(strTheameID)
                    blnPQDirty = GetPriceQuote()
                    blnProdSpecsDirty = GetProductSpecs()
                    blnImgDirty = GetImageDetails()
                    blnColorDirty = GetColorDetails()
                    blnComponentDirty = GetComponent()
                    If Not blnHdrDirty Then blnHdrDirty = blnColorDirty
                    If blnEditCostsheet Then
                        blnCostsheetDirty = GetSampleCostsheet()
                        blnSellingPriceDirty = GetSellingPrice()
                    End If

                End If
                If intMode > 0 Or blnEditCritical Then blnCADirty = GetCriticalAnalysis()

                intEnable = -1
                If iBulkUpdateID = 20 Or iBulkUpdateID = 50 Then      '' 20 - Approve; 50 - Close / Change Request
                    strSubQry = " Status = '" & iBulkUpdateID & "', recStatusDt = getdate(), "

                ElseIf iBulkUpdateID = 342 Then  '' 342 - Rework Clpsed or Approved SR
                    strSubQry = " Status = '00', recStatusDt = getdate(), "

                ElseIf iBulkUpdateID = 340 Or iBulkUpdateID = 343 Then  '' 340 - Cancel; 343 - Rework Cancelled SR
                    If iBulkUpdateID = 343 Then
                        strActiveSRID = CheckIfAnyActiveSR(Trim(dtHdr.Rows(0).Item("CustomerID")), Trim(dtHdr.Rows(0).Item("VendorID")), Trim(dtHdr.Rows(0).Item("ItemID")), Trim(dtHdr.Rows(0).Item("ColorID")))
                        If Trim(strActiveSRID) <> "" Then
                            strpRowID = Trim(strActiveSRID)
                            LoadDataTables()
                            Exit Sub
                        End If
                    End If
                    strSubQry = " Status = '" & IIf(iBulkUpdateID = 340, "65", "00") & "', " & _
                        " recStatusDt = " & IIf(Trim(aBulkUpdateID(2)) = "", "getDate()", CommonFxn.DateCheck.GetStr2DateToSave(Trim(aBulkUpdateID(2)))) & ", " & _
                        " SRCancelReasonID = " & IIf(Trim(aBulkUpdateID(0)) = "", "null", "'" & Trim(aBulkUpdateID(0)) & "'") & ", " & _
                        " SRCancelReasonDescr = '" & Replace(Trim(aBulkUpdateID(1)), "'", "''") & "', "
                End If
                ' -------------------------------------------------------------------------

                ' --- Update Item Status(Disable/Enable) ----------------------------------
                If Val(aBulkUpdateID(3)) > 0 Then
                    '' If Reworked Cancel SR and Disable Item
                    If iBulkUpdateID = 340 And Val(dtHdr.Rows(0).Item("ItemStatus")) = 1 Then
                        intEnable = 0
                    ElseIf iBulkUpdateID = 343 And Val(dtHdr.Rows(0).Item("ItemStatus")) = 0 Then
                        intEnable = 1
                    Else : intEnable = -1
                    End If
                    If intEnable >= 0 Then
                        strSubQry = ""
                        strSubQry &= Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01")) & " No. " & FrontObject.removeZeros(dtHdr.Rows(0).Item("pRowID"), 3)
                        strQry = Trim(Request("hdCancelReasonID")) & "|" & Trim(Request("hdCancelReasonDs")) _
                            & "|" & CommonFxn.DateCheck.GetStr2DateToSave(Trim(Request("hdCancelDate")))
                        If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                            POFxn.SaveItemStatus(Trim(dtHdr.Rows(0).Item("ItemID")), intEnable, strQry, Trim(dtHdr.Rows(0).Item("ItemNo")), strSubQry)
                        Else
                            POFxn.SaveItemStatus(Trim(dtHdr.Rows(0).Item("ItemID")), intEnable, strQry, FrontObject.removeZeros(dtHdr.Rows(0).Item("ItemNo")), strSubQry)
                        End If
                    End If
                End If
                ' -------------------------------------------------------------------------

                ' -- Server Size Validation -----------------------------------------------
                '' Validate Sample Request Date
                'strQry = FrontObject.IsHoliday(dtHdr.Rows(0).Item("RqstDT"))
                'If Trim(strQry) Then
                '    dtHdr.Rows(0).Item("RqstDT") = FrontObject.GetWorkingDay(dtHdr.Rows(0).Item("TnAEndDt"), 1)
                '    ErrorCode2Msg("Cannot Sample Request date, " & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("RqstDT"), intDtFormat, True) & ", is " & Trim(strQry) & ". The date has been revised.  Please Review & Update.")
                '    Exit Sub
                'End If

                ' Validate TnA End Date
                If Not IsDBNull(dtHdr.Rows(0).Item("TnAEndDt")) Then
                    dtTnAEndDate = dtHdr.Rows(0).Item("TnAEndDt")
                    If Not blnCanPlanOnHoliday Then dtTnAEndDate = FrontObject.GetWorkingDay(dtTnAEndDate, -1)
                    intAdjustPaddingDays = DateDiff(DateInterval.Day, dtTnAEndDate, dtHdr.Rows(0).Item("TnAEndDt"))
                    If intAdjustPaddingDays <> 0 Then
                        dtHdr.Rows(0).Item("PaddingDays") += intAdjustPaddingDays
                        dtHdr.Rows(0).Item("TnAEndDt") = dtTnAEndDate
                        ErrorCode2Msg("Cannot set T & A End Date on a holiday, Padding days have been adjusted.  Please Review & Update.")
                        Exit Sub
                    End If
                End If
                ' -------------------------------------------------------------------------

                ' -- Save Data ------------------------------------------------------------
                'If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                '    ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                '    Exit Sub
                'End If

                If blnHdrDirty Then
                    strSubQry &= " CustBuyerID = " & IIf(Trim(dtHdr.Rows(0).Item("CustBuyerID")) = "", "Null", "'" & dtHdr.Rows(0).Item("CustBuyerID") & "'") & ", " & _
                        " CustDeptID = " & IIf(Trim(dtHdr.Rows(0).Item("CustDeptID")) = "", "Null", "'" & dtHdr.Rows(0).Item("CustDeptID") & "'") & ", " & _
                        " VendorID = " & IIf(Trim(dtHdr.Rows(0).Item("VendorID")) = "", "'" & Trim(CommonFxn.Company.Company.Item("AssoID")) & "'", "'" & dtHdr.Rows(0).Item("VendorID") & "'") & ", " & _
                        " VendorID1 = " & IIf(Trim(dtHdr.Rows(0).Item("VendorID1")) = "", "NULL", "'" & dtHdr.Rows(0).Item("VendorID1") & "'") & ", " & _
                        " VendorID2 = " & IIf(Trim(dtHdr.Rows(0).Item("VendorID2")) = "", "Null", "'" & dtHdr.Rows(0).Item("VendorID2") & "'") & ", " & _
                        " Remarks = '" & Replace(Trim(dtHdr.Rows(0).Item("Remarks")), "'", "''") & "', " & _
                        " ThemeID = " & IIf(Trim(dtHdr.Rows(0).Item("ThemeID")) = "", "Null", "'" & dtHdr.Rows(0).Item("ThemeID") & "'") & ", " & _
                        " SampleSubRefID = '" & Replace(Trim(dtHdr.Rows(0).Item("SampleSubRefID")), "'", "''") & "', " & _
                        " SampleRefOrderNo = '" & Replace(Trim(dtHdr.Rows(0).Item("SampleRefOrderNo")), "'", "''") & "', " & _
                        " VenMerchID = " & IIf(Trim(dtHdr.Rows(0).Item("VenMerchID")) = "", "Null", "'" & dtHdr.Rows(0).Item("VenMerchID") & "'") & ", " & _
                        " SeasonID = " & IIf(Trim(dtHdr.Rows(0).Item("SeasonID")) = "", "Null", "'" & dtHdr.Rows(0).Item("SeasonID") & "'") & ", " & _
                        " POSeasonID = " & IIf(Trim(dtHdr.Rows(0).Item("POSeasonID")) = "" Or Trim(dtHdr.Rows(0).Item("POSeasonID")) = Trim(dtHdr.Rows(0).Item("SeasonID")), "Null", "'" & dtHdr.Rows(0).Item("POSeasonID") & "'") & ", " & _
                        " DesignerID = " & IIf(Trim(dtHdr.Rows(0).Item("DesignerID")) = "", "Null", "'" & dtHdr.Rows(0).Item("DesignerID") & "'") & ", " & _
                        " DesignerTeamID = " & IIf(Trim(dtHdr.Rows(0).Item("DesignerTeamID")) = "", "Null", "'" & dtHdr.Rows(0).Item("DesignerTeamID") & "'") & ", " & _
                        " DesignerDescr = " & IIf(Trim(dtHdr.Rows(0).Item("DesignerDescr")) = "", "Null", "'" & dtHdr.Rows(0).Item("DesignerDescr") & "'") & ", " & _
                        " QRID = " & IIf(Trim(dtHdr.Rows(0).Item("QRID")) = "", "Null", "'" & dtHdr.Rows(0).Item("QRID") & "'") & ", " & _
                        " QPAID = " & IIf(Trim(dtHdr.Rows(0).Item("QPAID")) = "", "Null", "'" & dtHdr.Rows(0).Item("QPAID") & "'") & ", " & _
                        " LRID = " & IIf(Trim(dtHdr.Rows(0).Item("LRID")) = "", "Null", "'" & dtHdr.Rows(0).Item("LRID") & "'") & ", " & _
                        " SampleTypeID = " & IIf(Trim(dtHdr.Rows(0).Item("SampleTypeID")) = "", "Null", "'" & dtHdr.Rows(0).Item("SampleTypeID") & "'") & ", " & _
                        " IsPriceOkay = " & Val(dtHdr.Rows(0).Item("IsPriceOkay")) & ", " & _
                        " CurrencyID = " & IIf(Trim(dtHdr.Rows(0).Item("CurrencyID")) = "", "Null", "'" & dtHdr.Rows(0).Item("CurrencyID") & "'") & ", " & _
                        " INRAmount = " & IIf(Trim(dtHdr.Rows(0).Item("INRAmount")) = "", "Null", "'" & dtHdr.Rows(0).Item("INRAmount") & "'") & ", " & _
                        " PLT = " & IIf(Trim(dtHdr.Rows(0).Item("PLT")) = "", "Null", "'" & dtHdr.Rows(0).Item("PLT") & "'") & ", " & _
                        " MOQ = " & IIf(Trim(dtHdr.Rows(0).Item("MOQ")) = "", "Null", "'" & dtHdr.Rows(0).Item("MOQ") & "'") & ", " & _
                        " PriceTermID = " & IIf(Trim(dtHdr.Rows(0).Item("PriceTermID")) = "", "Null", "'" & dtHdr.Rows(0).Item("PriceTermID") & "'") & ", " & _
                        " PaymentTermID = " & IIf(Trim(dtHdr.Rows(0).Item("PaymentTermID")) = "", "Null", "'" & dtHdr.Rows(0).Item("PaymentTermID") & "'") & ", " & _
                        " CustRefNo = '" & Replace(Trim(dtHdr.Rows(0).Item("CustRefNo")), "'", "''") & "', " & _
                        " CustRefNo2 = '" & Replace(Trim(dtHdr.Rows(0).Item("CustRefNo2")), "'", "''") & "', " & _
                        " VenRefNo = '" & Replace(Trim(dtHdr.Rows(0).Item("VenRefNo")), "'", "''") & "', " & _
                        " ItemDescr = '" & Replace(Trim(dtHdr.Rows(0).Item("ItemDescr")), "'", "''") & "', " & _
                        " RecvdDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("RecvdDt"))) & ", " & _
                        " RqstDT = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("RqstDT"))) & ", " & _
                        " ReqdDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ReqdDt"))) & ", " & _
                        " VendorTargetDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("VendorTargetDt"))) & ", " & _
                        " PaddingDays = " & dtHdr.Rows(0).Item("PaddingDays") & ", " & _
                        " TnAEndDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("TnAEndDt"))) & ", " & _
                        " SBaseMaterial = " & IIf(Trim(dtHdr.Rows(0).Item("SBaseMaterial")) = "", "NULL", "'" & dtHdr.Rows(0).Item("SBaseMaterial") & "'") & ", " & _
                        " SRImageRowID = " & IIf(Trim(dtHdr.Rows(0).Item("SRImageRowID")) = "", "Null", "'" & dtHdr.Rows(0).Item("SRImageRowID") & "'") & ", " & _
                        " ExpOrderQty = " & dtHdr.Rows(0).Item("ExpOrderQty") & ", " & _
                        " ExpOrderValue = " & dtHdr.Rows(0).Item("ExpOrderValue") & ", " & _
                        " ExpOrderDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ExpOrderDt"))) & ", " & _
                        " ExpOrderShipDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ExpOrderShipDt"))) & ", " & _
                        " IDescr = '" & Replace(Trim(dtHdr.Rows(0).Item("IDescr")), "'", "''") & "', " & _
                        " ICBM = " & dtHdr.Rows(0).Item("ICBM") & ", " & _
                        " IWt = " & dtHdr.Rows(0).Item("IWt") & ", " & _
                        " ItQtyContainer1 = " & dtHdr.Rows(0).Item("ItQtyContainer1") & ", " & _
                        " ItQtyContainer2 = " & dtHdr.Rows(0).Item("ItQtyContainer2") & ", " & _
                        " ItQtyContainer3 = " & dtHdr.Rows(0).Item("ItQtyContainer3") & ", " & _
                        " ItQtyContainer4 = " & dtHdr.Rows(0).Item("ItQtyContainer4") & ", " & _
                        " IDimension = '" & Replace(Trim(dtHdr.Rows(0).Item("IDimension")), "'", "''") & "', " & _
                        " InnerPly = " & Val(dtHdr.Rows(0).Item("InnerPly")) & ", " & _
                        " IDimn = '" & Replace(Trim(dtHdr.Rows(0).Item("IDimn")), "'", "''") & "', " & _
                        " IPQty = " & dtHdr.Rows(0).Item("IPQty") & ", " & _
                        " IPCBM = " & dtHdr.Rows(0).Item("IPCBM") & ", " & _
                        " IPWt = " & dtHdr.Rows(0).Item("IPWt") & ", " & _
                        " IPDescr = '" & Replace(Trim(dtHdr.Rows(0).Item("IPDescr")), "'", "''") & "', " & _
                        " IPDimn = '" & Replace(Trim(dtHdr.Rows(0).Item("IPDimn")), "'", "''") & "', " & _
                        " IPMargin = '" & Replace(Trim(dtHdr.Rows(0).Item("IPMargin")), "'", "''") & "', " & _
                        " IPNo = '" & Replace(Trim(dtHdr.Rows(0).Item("IPNo")), "'", "''") & "', " & _
                        " InnerBarcode = '" & Replace(Trim(dtHdr.Rows(0).Item("InnerBarcode")), "'", "''") & "', " & _
                        " InnerBarcodeValue = '" & Replace(Trim(dtHdr.Rows(0).Item("InnerBarcodeValue")), "'", "''") & "', " & _
                        " OPQty = " & dtHdr.Rows(0).Item("OPQty") & ", " & _
                        " OPCBM = " & dtHdr.Rows(0).Item("OPCBM") & ", " & _
                        " OPWt = " & dtHdr.Rows(0).Item("OPWt") & ", " & _
                        " OpWtDescr = " & dtHdr.Rows(0).Item("OpWtDescr") & ", " & _
                        " OPDescr = '" & Replace(Trim(dtHdr.Rows(0).Item("OPDescr")), "'", "''") & "', " & _
                        " OPMargin = '" & Replace(Trim(dtHdr.Rows(0).Item("OPMargin")), "'", "''") & "', " & _
                        " MasterPly = " & Val(dtHdr.Rows(0).Item("MasterPly")) & ", " & _
                        " MstPackBarcode = '" & Replace(Trim(dtHdr.Rows(0).Item("MstPackBarcode")), "'", "''") & "', " & _
                        " MstPackBarcodeValue = '" & Replace(Trim(dtHdr.Rows(0).Item("MstPackBarcodeValue")), "'", "''") & "', " & _
                        " MPType = " & IIf(Trim(dtHdr.Rows(0).Item("MPType")) = "", "Null", "'" & dtHdr.Rows(0).Item("MPType") & "'") & ", " & _
                        " PalletQty = " & dtHdr.Rows(0).Item("PalletQty") & ", " & _
                        " PalletCBM = " & dtHdr.Rows(0).Item("PalletCBM") & ", " & _
                        " PalletWt = " & dtHdr.Rows(0).Item("PalletWt") & ", " & _
                        " PalletDescr = '" & Replace(Trim(dtHdr.Rows(0).Item("PalletDescr")), "'", "''") & "', " & _
                        " PalletDimn = '" & Replace(Trim(dtHdr.Rows(0).Item("PalletDimn")), "'", "''") & "', " & _
                        " PalletBarcode = '" & Replace(Trim(dtHdr.Rows(0).Item("PalletBarcode")), "'", "''") & "', " & _
                        " PalletBarcodeValue = '" & Replace(Trim(dtHdr.Rows(0).Item("PalletBarcodeValue")), "'", "''") & "', " & _
                        " UPCValue = '" & Replace(Trim(dtHdr.Rows(0).Item("UPCValue")), "'", "''") & "', " & _
                        " UPC = '" & Replace(Trim(dtHdr.Rows(0).Item("UPC")), "'", "''") & "', " & _
                        " SizeID = " & IIf(Trim(dtHdr.Rows(0).Item("SizeID")) = "", "Null", "'" & dtHdr.Rows(0).Item("SizeID") & "'") & ", " & _
                        " SQty = " & dtHdr.Rows(0).Item("SQty") & ", DispatchedQty = " & dtHdr.Rows(0).Item("DispatchedQty") & ", " & _
                        " SampleStatusDescr = '" & Replace(Trim(dtHdr.Rows(0).Item("SampleStatusDescr")), "'", "''") & "', " & _
                        " SmplDescr = '" & Replace(Trim(dtHdr.Rows(0).Item("SmplDescr")), "'", "''") & "', " & _
                        " SmplDimn = '" & Replace(Trim(dtHdr.Rows(0).Item("SmplDimn")), "'", "''") & "', " & _
                        " SmplUPCValue = '" & Replace(Trim(dtHdr.Rows(0).Item("SmplUPCValue")), "'", "''") & "', " & _
                        " SmplUPC = '" & Replace(Trim(dtHdr.Rows(0).Item("SmplUPC")), "'", "''") & "', " & _
                        " SmplWeight = " & Val(dtHdr.Rows(0).Item("SmplWeight")) & ", " & _
                        " SmplWeightUnit = " & Val(dtHdr.Rows(0).Item("SmplWeightUnit")) & ", " & _
                        " SmplCBM = " & Val(dtHdr.Rows(0).Item("SmplCBM")) & ", " & _
                        " ColorID = '" & Trim(dtHdr.Rows(0).Item("ColorID")) & "', " & _
                        " SmplCost = '" & Val(dtHdr.Rows(0).Item("SmplCost")) & "', " & _
                        " PBaseMaterial = '" & dtHdr.Rows(0).Item("PBaseMaterial") & "', " & _
                        " Min_20Ft= " & IIf(Trim(dtHdr.Rows(0).Item("Min_20Ft")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("Min_20Ft")) & "'") & ",  " & _
                        " Max_20Ft= " & IIf(Trim(dtHdr.Rows(0).Item("Max_20Ft")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("Max_20Ft")) & "'") & ",  " & _
                        " Min_40Ft= " & IIf(Trim(dtHdr.Rows(0).Item("Min_40Ft")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("Min_40Ft")) & "'") & ",  " & _
                        " Max_40Ft= " & IIf(Trim(dtHdr.Rows(0).Item("Max_40Ft")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("Max_40Ft")) & "'") & ",  " & _
                        " Min_40Ft_HC= " & IIf(Trim(dtHdr.Rows(0).Item("Min_40Ft_HC")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("Min_40Ft_HC")) & "'") & ",  " & _
                        " Max_40Ft_HC= " & IIf(Trim(dtHdr.Rows(0).Item("Max_40Ft_HC")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("Max_40Ft_HC")) & "'") & ",  " & _
                        " CbmBlnc_20= " & IIf(Trim(dtHdr.Rows(0).Item("CbmBlnc_20")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("CbmBlnc_20")) & "'") & ",  " & _
                        " CbmBlnc_40= " & IIf(Trim(dtHdr.Rows(0).Item("CbmBlnc_40")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("CbmBlnc_40")) & "'") & ",  " & _
                        " PORef= " & IIf(Trim(dtHdr.Rows(0).Item("PORef")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("PORef")) & "'") & ",  " & _
                        " PaymentType = " & Val(dtHdr.Rows(0).Item("PaymentType")) & ",  "
                    '----------------------------------------------------------------------------------------
                End If

                If Trim(strSubQry) <> "" Then
                    strQry = " Update SampleRqstHdr set " & strSubQry & " " & _
                        " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                        " Where pRowID =  '" & strpRowID & "'"
                    If CommonFxn.ExecuteQuery(strQry, strpRowID, "Updation", "SampleRqstHdr") < 0 Then
                        ErrorCode2Msg("Could not Update Sample Header Information !!")
                        CommonFxn.ExecuteQuery("Rollback Tran")
                        Exit Sub
                    End If
                End If
                ' -------------------------------------------------------------------------

                ' --- Save Color-----------------------------------------------------------
                ' If blnColorDirty Then
                If Not SaveColorDetails(strpRowID) Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    Exit Sub
                End If
                ' End If
                ' -------------------------------------------------------------------------

                ' -- Save Component -------------------------------------------------------
                If blnComponentDirty Then
                    If Not SaveComponent(strpRowID) Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        Exit Sub
                    End If
                End If
                ' -------------------------------------------------------------------------

                ' --- Save Sample Costsheet -----------------------------------------------
                If blnCostsheetDirty And strpRowID <> "" Then
                    If Not SaveSampleCostsheet() Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not update Sample Costsheet.")
                        Exit Sub
                    End If
                End If
                ' -------------------------------------------------------------------------

                ' --- Update Item Costsheet -----------------------------------------------
                If blnCostsheetDirty AndAlso strpRowID <> "" AndAlso Trim(Request("chkUpdateItem")) = "1" Then
                    If Not SaveStyleCostsheet() Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not update Sample Costsheet.")
                        Exit Sub
                    End If
                End If
                ' -------------------------------------------------------------------------

                ' --- Save Selling Price Sheet --------------------------------------------
                If blnSellingPriceDirty And strpRowID <> "" Then
                    If Not SaveSellingPrice() Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not update Sample Costsheet.")
                        Exit Sub
                    End If
                End If
                ' -------------------------------------------------------------------------

                ' -- Save Price Quote -----------------------------------------------------
                If blnPQDirty Then
                    If Not SavePriceQuote(strpRowID) Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        Exit Sub
                    End If
                End If
                ' -------------------------------------------------------------------------

                ' -- Save Product Specification -------------------------------------------
                If blnProdSpecsDirty Then
                    If Not SaveProductSpecs(strpRowID) Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        Exit Sub
                    End If
                End If
                ' -------------------------------------------------------------------------

                ' -- Save Critical Analysis -----------------------------------------------
                If blnCADirty Then
                    If Not SaveCriticalAnalysis(strpRowID) Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        Exit Sub
                    End If
                End If
                ' -------------------------------------------------------------------------

                ' -- Save Images ----------------------------------------------------------
                If blnImgDirty Then
                    If Not SaveImageDetails() Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        Exit Sub
                    End If
                End If
                ' -------------------------------------------------------------------------

                ' --- Update Item Master --------------------------------------------------
                If dtHdr.Rows(0).Item("ItemDirty") = 1 Then
                    If Not UpdateItemMaster() Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        Exit Sub
                    End If
                End If
                ' -------------------------------------------------------------------------
                ' ===========================================================================================================
                CommonFxn.ExecuteQuery("Commit Tran")

                ' ------ Create New SR, if Change Request --------------------------------------------------
                If iBulkUpdateID = 50 Then
                    CreateNewSR_OnChangeRequest()
                End If
                ' -------------------------------------------------------------------------------------------

                blnRefresh = True
                intCloseMe = IIf(InStr("__20__", "_" & Val(iBulkUpdateID) & "_") > 0 Or Trim(aBulkUpdateID(0)) & Trim(aBulkUpdateID(1)) <> "", 1, 0)
                If intCloseMe = 0 Then LoadDataTables()
                ErrorCode2Msg("")
            End If
        End Sub
        Private Function UpdateItemMaster() As Boolean

            If Not CommonFxn.GetOption("301061001") Then Return True

            strQry = ""

            'Update the TnA in Item Master
            If Trim(dtHdr.Rows(0).Item("PBaseMaterial")) <> "" Then strQry &= " BaseMatID = (CASE ISNULL(BaseMatID,'') WHEN '' THEN '" & dtHdr.Rows(0).Item("PBaseMaterial") & "' ELSE BaseMatID END), "
            If Trim(dtHdr.Rows(0).Item("TnaID")) <> "" Then strQry &= " TnaID = (CASE ISNULL(TnaID,'') WHEN '' THEN '" & dtHdr.Rows(0).Item("TnAID") & "' ELSE TnaID END), "
            If Trim(dtHdr.Rows(0).Item("ThemeID")) <> "" Then strQry &= " ThemeID = (CASE ISNULL(ThemeID,'') WHEN '' THEN '" & dtHdr.Rows(0).Item("ThemeID") & "' ELSE ThemeID END), "
            If Trim(dtHdr.Rows(0).Item("SeasonID")) <> "" Then strQry &= " SeasonID = (CASE ISNULL(SeasonID,'') WHEN '' THEN '" & dtHdr.Rows(0).Item("SeasonID") & "' ELSE SeasonID END), "

            If Trim(dtHdr.Rows(0).Item("CustomerID")) <> "" Then strQry &= " CustomerID = (CASE ISNULL(CustomerID,'') WHEN '' THEN '" & dtHdr.Rows(0).Item("CustomerID") & "' ELSE CustomerID END), "
            If Trim(dtHdr.Rows(0).Item("CustDeptID")) <> "" Then strQry &= " CustDeptID = (CASE ISNULL(CustDeptID,'') WHEN '' THEN '" & dtHdr.Rows(0).Item("CustDeptID") & "' ELSE CustDeptID END), "
            If Trim(dtHdr.Rows(0).Item("CustBuyerID")) <> "" Then strQry &= " BuyerID = (CASE ISNULL(BuyerID,'') WHEN '' THEN '" & dtHdr.Rows(0).Item("CustBuyerID") & "' ELSE BuyerID END), "
            If Trim(dtHdr.Rows(0).Item("CustBuyerID")) <> "" Then strQry &= " ProductManagerID = (CASE ISNULL(ProductManagerID,'') WHEN '' THEN '" & dtHdr.Rows(0).Item("CustBuyerID") & "' ELSE ProductManagerID END), "
            If Trim(dtHdr.Rows(0).Item("VendorID")) <> "" Then strQry &= " VendorID = (CASE ISNULL(VendorID,'') WHEN '' THEN '" & dtHdr.Rows(0).Item("VendorID") & "' ELSE VendorID END), "

            If Trim(dtHdr.Rows(0).Item("CustRefNo")) <> "" Then
                strQry &= " IntroBy=1, " _
                    & " IntroCode = CASE WHEN ISNULL(IntroCode,'') <> '' Then IntroCode ELSE '" & Replace(Trim(dtHdr.Rows(0).Item("CustRefNo")), "'", "''") & "' END, " _
                    & " ItemBriefDescr = CASE WHEN ISNULL(ItemBriefDescr,'') <> '' Then ItemBriefDescr ELSE '" & Replace(Trim(dtHdr.Rows(0).Item("CustRefNo")), "'", "''") & "' END, "
            ElseIf Trim(dtHdr.Rows(0).Item("VenRefNo")) <> "" Then
                strQry &= " IntroCode = '" & Replace(Trim(dtHdr.Rows(0).Item("VenRefNo")), "'", "''") & "', IntroBy=2, "
            End If


            If Trim(strQry) <> "" Then
                strQry = "Update ItemMst set " & strQry & " " & _
                    " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                    " Where pRowID = '" & Trim(dtHdr.Rows(0).Item("ItemID")) & "' "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    ErrorCode2Msg("Could not update Item Master record!")
                    Return False
                End If
            End If

            Return True
        End Function
        Private Function CheckIfAnyActiveSR(ByVal str0CustID As String, ByVal str0VendID As String, ByVal str0ItemID As String, ByVal str0ColorID As String) As String

            ' ---------------------- Server Side Validation ---------------------------------------------
            ' ------ Check if there is any Active Sample Request for the Business Primary Key -----------
            strQry = " Select ISNULL(Max(pRowID),'') as pRowID From SampleRqstHdr " & _
                 " Where CustomerID = '" & Trim(dtHdr.Rows(0).Item("CustomerID")) & "' " & _
                 "      And VendorID = '" & Trim(dtHdr.Rows(0).Item("VendorID")) & "' " & _
                 "      And ItemID = '" & Trim(dtHdr.Rows(0).Item("ItemID")) & "' " & _
                 "      And ColorID " & IIf(Trim(dtHdr.Rows(0).Item("ColorID")) = "", " is null ", " = '" & Trim(dtHdr.Rows(0).Item("ColorID")) & "' ") & " " & _
                 "      And Status = '00' "
            ds = CommonFxn.GetData(strQry)

            If ds.Tables(0).Rows.Count > 0 Then
                If Trim(ds.Tables(0).Rows(0).Item("pRowID")) <> "" Then
                    Return Trim(ds.Tables(0).Rows(0).Item("pRowID"))
                End If
            End If
            ' -------------------------------------------------------------------------------------------
            Return ""
        End Function
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#Region " Get Data "

#Region " Get Sample Request Header "
        Private Function GetSampleRequestHeader(Optional ByVal strThemeId As String = "") As Boolean
            Dim blnDirty, blnItemDirty As Boolean

            ' --- Get SR Header ----------------------------------------------------------

            If blnAdvanceMode Then
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CustBuyerID", AdvcboBuyer.SelectedValue, blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CustDeptID", AdvcboDepartment.SelectedValue, blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "VenMerchID", AdvcboMerch.SelectedValue, blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SampleTypeID", AdvcboSampleType.SelectedValue, blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SeasonID", AdvcboSeason.SelectedValue, blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "POSeasonID", AdvcboPOSeason.SelectedValue, blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "QRID", AdvcboQR.SelectedValue, blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "QPAID", AdvcboQPA.SelectedValue, blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "LRID", AdvcboLR.SelectedValue, blnDirty)
                If blnPaymentType Then
                    blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PaymentType", AdvcboPaymentType.SelectedValue, blnDirty)
                End If
            Else
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CustBuyerID", cboBuyer.SelectedValue, blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CustDeptID", cboDepartment.SelectedValue, blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "VenMerchID", cboMerch.SelectedValue, blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SampleTypeID", cboSampleType.SelectedValue, blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SeasonID", cboSeason.SelectedValue, blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "POSeasonID", cboPOSeason.SelectedValue, blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "QRID", cboQR.SelectedValue, blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "QPAID", cboQPA.SelectedValue, blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "LRID", cboLR.SelectedValue, blnDirty)
                If blnPaymentType Then
                    blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PaymentType", cboPaymentType.SelectedValue, blnDirty)
                End If
                End If


                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Remarks", Trim(Request("txtSRRemarks")), blnDirty)

                If blnEditVendor Then
                    If Trim(dtHdr.Rows(0).Item("VendorID")) <> Trim(Request("hdVendorID")) AndAlso Trim(dtHdr.Rows(0).Item("VendorID1")) = "" Then
                        dtHdr.Rows(0).Item("VendorID1") = dtHdr.Rows(0).Item("VendorID")
                    End If
                    blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Vendor", Trim(Request("hdVendor")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "VendorID", Trim(Request("hdVendorID")), blnDirty)
                End If

                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Vendor2", Trim(Request("hdVendor2")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "VendorID2", Trim(Request("hdVendorID2")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ThemeDescr", Trim(Request("hdTheme")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ThemeID", Trim(Request("hdThemeID")), blnDirty)

                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SampleSubRefID", Trim(Request("txtSampleRef")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SampleRefOrderNo", Trim(Request("txtOrderRef")), blnDirty)


                If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~13~11")) = 2 Then

                    If blnAdvanceMode Then
                        blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "DesignerDescr", Trim(Request("txtDesigner")), blnDirty)
                        blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "DesignerTeamID", AdvcboDesigner.SelectedValue, blnDirty)
                    Else
                        blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "DesignerTeamID", cboDesigner.SelectedValue, blnDirty)
                    End If

                Else
                    If blnAdvanceMode Then
                        blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "DesignerID", AdvcboDesigner.SelectedValue, blnDirty)
                    Else
                        blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "DesignerID", cboDesigner.SelectedValue, blnDirty)
                    End If

                End If

                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "MPType", cboMPType.SelectedValue, blnDirty) 'pooja [20-Oct-2007]


                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "IsPriceOkay", Val(Request("chkIsPriceOkay")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CurrencyID", cboCurrency.SelectedValue, blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "INRAmount", Trim(Request("txtINRAmount")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PLT", Trim(Request("txtPLT")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "MOQ", Trim(Request("txtMOQ")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PriceTermID", cboPriceTerm.SelectedValue, blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PaymentTermID", cboPaymentTerm.SelectedValue, blnDirty)

                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "RecvdDt", Trim(Request("txtOCRecvd")), blnDirty, "D")
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "RqstDt", Trim(Request("txtReciptDate")), blnDirty, "D")
                ' blnDirty =  FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ReqdDt", IIf(Val(CommonFxn.User.ContactType) = 2, Trim(Request("hdReqDt")), Trim(Request("txtReqDt"))), blnDirty, "D")
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ReqdDt", Trim(Request("txtReqDt")), blnDirty, "D")
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "VendorTargetDt", Trim(Request("txtVendorTargetDt")), blnDirty, "D")
                'blnDirty =  FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PaddingDays", IIf(CommonFxn.User.ContactType = 2, dtHdr.Rows(0).Item("PaddingDays"), Val(Request("txtPaddingDays"))), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PaddingDays", Val(Request("txtPaddingDays")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "TnAEndDt", Trim(Request("txtTnAEndDt")), blnDirty, "D")

                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CustRefNo", Trim(Request("txtCustRefNo")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CustRefNo2", Trim(Request("txtCustRefNo2")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "VenRefNO", Trim(Request("txtVenRefNo")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ItemDescr", Trim(Request("txtStyleDescr")), blnDirty)

                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SBaseMaterial", Trim(Request("hdSBMatID")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SBaseMaterialDescr", Trim(Request("hdSBMat")), blnDirty)

                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ICBM", Val(Request("txtCBM")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "IWt", Val(Request("txtWt")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "IDimension", Trim(Request("txtDimension")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "IDimn", Trim(Request("txtIDimn")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ItQtyContainer1", Val(Request("txtItQtyContainer1")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ItQtyContainer2", Val(Request("txtItQtyContainer2")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ItQtyContainer3", Val(Request("txtItQtyContainer3")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ItQtyContainer4", Val(Request("txtItQtyContainer4")), blnDirty)

                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "IPQTY", Val(Request("txtIQty")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "IPCBM", Val(Request("txtICBM")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "IPWt", Val(Request("txtIWt")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "IPDescr", Trim(Request("txtIPDescr")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "IPDimn", Trim(Request("txtIPDimn")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "IPMargin", Trim(Request("txtIPMargin")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "IPNo", Trim(Request("txtIPNo")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "InnerBarcode", Trim(Request("txtInnerBarCode")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "InnerBarcodeValue", Trim(Request("txtInnerBarCodeValue")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "InnerPly", Val(Request("txtInnerply")), blnDirty)

                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "OPQTY", Val(Request("txtOQty")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "OPCBM", Val(Request("txtOCBM")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "OPWt", Val(Request("txtOWt")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "OPDescr", Trim(Request("txtODescr")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "OPMargin", Trim(Request("txtOPMargin")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "MstPackBarcode", Trim(Request("txtBarCode")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "MstPackBarcodeValue", Trim(Request("txtBarCodeValue")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "OpWtDescr", Val(Request("hdOpWtDescr")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "MasterPly", Val(Request("txtMasterPly")), blnDirty)

                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PalletQTY", Val(Request("txtPalletQty")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PalletCBM", Val(Request("txtPalletCBM")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PalletWt", Val(Request("txtPalletWt")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PalletDescr", Trim(Request("txtPalletDescr")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PalletDimn", Trim(Request("txtPalletDimn")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PalletBarcode", Trim(Request("txtPalletBarCode")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PalletBarcodeValue", Trim(Request("txtPalletBarCodeValue")), blnDirty)
                'Container Cubic Capcity-----------------------------------------------
                If blnContainerCapacity Then

                    blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Min_20Ft", Val(Request("txt20min")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Max_20Ft", Val(Request("txt20max")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Min_40Ft", Val(Request("txt40min")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Max_40Ft", Val(Request("txt40max")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Min_40Ft_HC", Val(Request("txt40hcmin")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Max_40Ft_HC", Val(Request("txt40hcmax")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CbmBlnc_20", Val(Request("txt20BlncCBM")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CbmBlnc_40", Val(Request("txt40BlncCBM")), blnDirty)
                    '-------------------------------------------------------------------------------------------------
                    blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "IDescr", Trim(Request("txtItemDescr")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "UPC", Trim(Request("txtUPC")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "UPCValue", Trim(Request("txtUPCValue")), blnDirty)
                    If blnAdvanceMode Then
                        blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SizeID", AdvcboSize.SelectedValue, blnDirty)
                    Else
                        blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SizeID", cboSize.SelectedValue, blnDirty)
                    End If

                    blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SmplCost", Val(Request("txtSampleCost")), blnDirty)
                End If
                'Weight, Unit, CBM
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SampleStatusDescr", Trim(Request("txtSampleStatusDescr")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SmplDescr", Trim(Request("txtSmplIDescr")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SmplDimn", Trim(Request("txtSmplDimn")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SmplUPC", Trim(Request("txtSmplUPC")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SmplUPCValue", Trim(Request("txtSmplUPCValue")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SmplWeight", Val(Request("txtSmplWeight")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SmplWeightUnit", Val(Request("hdWeightUnit")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SmplCBM", Val(Request("txtSmplCBM")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SQty", Val(Request("txtQty")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "DispatchedQty", Val(Request("txtDispatchedQty")), blnDirty)
                If blnDisplayBlncQty Then
                    blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "RequestQty", Val(Request("txtRequestQty")), blnDirty)
                End If

                ' Expected Order Values
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ExpOrderQty", Val(Request("txtExpOrderQty")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ExpOrderValue", Val(Request("txtExpOrderValue")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ExpOrderDt", Trim(Request("txtExpOrderDt")), blnDirty, "D")
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ExpOrderShipDt", Trim(Request("txtExpOrderShipDt")), blnDirty, "D")
                ' ----------------------------------------------------------------------------

                ' --- Item Master Fields -----------------------------------------------------
                blnItemDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ThemeID", Trim(Request("hdThemeID")), blnItemDirty)
                If blnAdvanceMode Then
                    blnItemDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SeasonID", AdvcboSeason.SelectedValue, blnItemDirty)
                Else
                    blnItemDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SeasonID", cboSeason.SelectedValue, blnItemDirty)
                End If


                blnItemDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PBaseMaterial", Trim(Request("hdPBMatID")), blnItemDirty)
                blnItemDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PBaseMaterialDescr", Trim(Request("hdPBMat")), blnItemDirty)

                blnItemDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "TnAID", Trim(Request("hdTnaID")), blnItemDirty)
                blnItemDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ProdRoute", Trim(Request("hdTna")), blnItemDirty)
                blnItemDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PORef", Trim(Request("txtPoRef")), blnItemDirty)
                If Trim(dtHdr.Rows(0).Item("IntroCode")) = "" Then
                    If Trim(dtHdr.Rows(0).Item("CustRefNo")) <> "" Then
                        dtHdr.Rows(0).Item("IntroCode") = dtHdr.Rows(0).Item("CustRefNo")
                        dtHdr.Rows(0).Item("IntroBy") = 1 : blnItemDirty = True
                    ElseIf Trim(dtHdr.Rows(0).Item("VenRefNO")) <> "" Then
                        dtHdr.Rows(0).Item("IntroCode") = dtHdr.Rows(0).Item("VenRefNO")
                        dtHdr.Rows(0).Item("IntroBy") = 2 : blnItemDirty = True
                    End If
                Else
                    If dtHdr.Rows(0).Item("IntroBy") = 1 And dtHdr.Rows(0).Item("IntroCode") <> dtHdr.Rows(0).Item("CustRefNo") Then
                        dtHdr.Rows(0).Item("IntroCode") = dtHdr.Rows(0).Item("CustRefNo")
                        blnItemDirty = True
                    ElseIf dtHdr.Rows(0).Item("IntroBy") = 2 And dtHdr.Rows(0).Item("IntroCode") <> dtHdr.Rows(0).Item("VenRefNO") Then
                        dtHdr.Rows(0).Item("IntroCode") = dtHdr.Rows(0).Item("VenRefNO")
                        blnItemDirty = True
                    End If
                End If
                If blnItemDirty Then dtHdr.Rows(0).Item("itemDirty") = 1
                ' ----------------------------------------------------------------------------          
                'Courier Detail By Deepak 27June2015
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CR_AirWayNo", Trim(Request("TxtAirWayNo")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CR_DispatchDt", Trim(Request("txtCSDispatchDt")), blnDirty, "D")
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CR_ReceivedDt", Trim(Request("txtCSReceivedDt")), blnDirty, "D")
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CR_From", Trim(Request("TxtSource")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CR_To", Trim(Request("TxtDestination")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CR_Desc", Trim(Request("txtCSRemarks")), blnDirty)

                Return blnDirty
        End Function
#End Region

#Region " Get, Save, and Copy Critical Analysis "
        Private Function SaveCriticalAnalysis(ByVal strSRID As String, Optional ByVal blnCopy As Boolean = False) As Boolean
            Dim i As Integer
            Dim strNewRowID As String

            For i = 0 To dtCritical.Rows.Count - 1
                If blnCopy Or Trim(dtCritical.Rows(i).Item("pRowID")) = "" Then
                    If Trim(dtCritical.Rows(i).Item("DefectDescr")) <> "" And Val(dtCritical.Rows(i).Item("IsSelected")) > 0 Then  ' Insert
                        strNewRowID = CommonFxn.GenerateNewID("SampleRqstCritical")
                        strQry = "Insert into SampleRqstCritical ( pRowID, LocID, SRID, " & _
                            " DefectDescr, ActivityID, IsCritical, IsMajor, IsMinor, " & _
                            " recDirty, recEnable, recAddUser, recUser) " & _
                            " Values ('" & Trim(strNewRowID) & "', " & _
                            " '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & strSRID & "', " & _
                            " '" & Replace(Trim(dtCritical.Rows(i).Item("DefectDescr")), "'", "''") & "', " & _
                            " " & IIf(Trim(dtCritical.Rows(i).Item("ActivityID")) = "", "NULL", "'" & Trim(dtCritical.Rows(i).Item("ActivityID")) & "'") & ", " & _
                            " " & Val(dtCritical.Rows(i).Item("IsCritical")) & ", " & _
                            " " & Val(dtCritical.Rows(i).Item("IsMajor")) & ", " & _
                            " " & Val(dtCritical.Rows(i).Item("IsMinor")) & ", " & _
                            " 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not insert the Sample Critical Analysis Details!")
                            Return False
                        End If
                    End If
                Else
                    If Trim(dtCritical.Rows(i).Item("DefectDescr")) <> "" And Val(dtCritical.Rows(i).Item("IsSelected")) > 0 Then  ' Update
                        strQry = "Update SampleRqstCritical Set " & _
                            " DefectDescr = '" & Replace(Trim(dtCritical.Rows(i).Item("DefectDescr")), "'", "''") & "', " & _
                            " ActivityID = " & IIf(Trim(dtCritical.Rows(i).Item("ActivityID")) = "", "NULL", "'" & Trim(dtCritical.Rows(i).Item("ActivityID")) & "'") & ", " & _
                            " IsCritical = " & Val(dtCritical.Rows(i).Item("IsCritical")) & ", " & _
                            " IsMajor = " & Val(dtCritical.Rows(i).Item("IsMajor")) & ", " & _
                            " IsMinor = " & Val(dtCritical.Rows(i).Item("IsMinor")) & ", " & _
                            " recDt = getdate(), recUser =  '" & CommonFxn.User.ID & "' " & _
                            " Where pRowID = '" & dtCritical.Rows(i).Item("pRowID") & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not Update the Sample Critical Analysis Details!")
                            Return False
                        End If
                    Else                                                    ' Delete
                        strQry = "Delete SampleRqstCritical " & _
                            " Where pRowID = '" & dtCritical.Rows(i).Item("pRowID") & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not Delete the Sample Critical Analysis Details!")
                            Return False
                        End If
                    End If
                End If
            Next
            Return True
        End Function
        Private Function GetCriticalAnalysis() As Boolean
            Dim intCounter2 As Integer
            Dim arrCAVal(), arrCARowVal() As String
            Dim drCADtl(), drCANewRow As DataRow
            Dim blnDirty As Boolean

            arrCARowVal = Split(Trim(Request("hdCritical_Save")), "|~!")
            If IsNothing(arrCARowVal) Then Return False

            For intCounter2 = 0 To arrCARowVal.Length - 1
                arrCAVal = Split(arrCARowVal(intCounter2), "!~|")
                If arrCAVal.Length < 7 Then ReDim Preserve arrCAVal(6)
                If Trim(arrCAVal(0)) = "" Then Continue For

                drCADtl = dtCritical.Select("pRowID='" & Trim(arrCAVal(0)) & "' ")

                If drCADtl.Length = 0 Then
                    drCANewRow = dtCritical.NewRow()
                    drCANewRow.Item("pRowID") = ""
                    drCANewRow.Item("DefectDescr") = Trim(arrCAVal(1))
                    drCANewRow.Item("ActivityID") = Trim(arrCAVal(2))
                    drCANewRow.Item("IsCritical") = Val(arrCAVal(3))
                    drCANewRow.Item("IsMajor") = Val(arrCAVal(4))
                    drCANewRow.Item("IsMinor") = Val(arrCAVal(5))
                    drCANewRow.Item("IsSelected") = Val(arrCAVal(6))
                    drCANewRow.Item("recDirty") = 1
                    dtCritical.Rows.Add(drCANewRow)
                    blnDirty = True
                Else
                    If Trim(drCADtl(0).Item("DefectDescr")) <> Trim(arrCAVal(1)) _
                            Or Trim(drCADtl(0).Item("ActivityID")) <> Trim(arrCAVal(2)) _
                            Or Val(drCADtl(0).Item("IsCritical")) <> Val(arrCAVal(3)) _
                            Or Val(drCADtl(0).Item("IsMajor")) <> Val(arrCAVal(4)) _
                            Or Val(drCADtl(0).Item("IsMinor")) <> Val(arrCAVal(5)) _
                            Or Val(drCADtl(0).Item("IsSelected")) <> Val(arrCAVal(6)) Then
                        drCADtl(0).Item("DefectDescr") = Trim(arrCAVal(1))
                        drCADtl(0).Item("ActivityID") = Trim(arrCAVal(2))
                        drCADtl(0).Item("IsCritical") = Val(arrCAVal(3))
                        drCADtl(0).Item("IsMajor") = Val(arrCAVal(4))
                        drCADtl(0).Item("IsMinor") = Val(arrCAVal(5))
                        drCADtl(0).Item("IsSelected") = Val(arrCAVal(6))
                        drCADtl(0).Item("recDirty") = 1
                        blnDirty = True
                    End If
                End If
            Next
            Return blnDirty
        End Function
#End Region

#Region " Get, Save, and Copy Price Quote "
        Private Function SavePriceQuote(ByVal strSRID As String, Optional ByVal blnCopy As Boolean = False) As Boolean
            Dim i As Integer
            Dim strNewRowID, strDefaultRateID As String

            strNewRowID = "" : strDefaultRateID = ""
            For i = 0 To dtDtl.Rows.Count - 1
                If blnCopy Or Trim(dtDtl.Rows(i).Item("pRowID")) = "" Then
                    If Val(dtDtl.Rows(i).Item("RemoveFlag")) = 0 Then       ' Insert
                        strNewRowID = CommonFxn.GenerateNewID("sampleRqstRate")
                        strQry = "Insert into sampleRqstRate " & _
                            " (pRowID, LocID, SRID, QtyVolDescr, QtyVolume, TargetCost, QuotedPrice, Remarks," & _
                            " recEnable, recDirty, recAddUser, recUser) " & _
                            " Values ('" & Trim(strNewRowID) & "', " & _
                            " '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & strSRID & "', " & _
                            " '" & Trim(dtDtl.Rows(i).Item("QtyVolDescr")) & "', " & _
                            " " & Val(dtDtl.Rows(i).Item("QtyVolume")) & ", " & _
                            " " & Val(dtDtl.Rows(i).Item("TargetCost")) & ", " & _
                            " " & Val(dtDtl.Rows(i).Item("QuotedPrice")) & ", " & _
                            " '" & Replace(Trim(dtDtl.Rows(i).Item("Remarks")), "'", "''") & "', " & _
                            " 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
                        If CommonFxn.ExecuteQuery(strQry, strNewRowID, "Insertion", "SampleRqstRate") < 0 Then
                            ErrorCode2Msg("Could not insert the Sample Rate Details!")
                            Return False
                        End If
                        dtDtl.Rows(i).Item("pRowID") = strNewRowID
                    End If
                Else
                    strNewRowID = dtDtl.Rows(i).Item("pRowID")
                    If Val(dtDtl.Rows(i).Item("RemoveFlag")) = 0 Then       ' Update
                        strQry = "Update sampleRqstRate Set " & _
                            " QtyVolDescr = '" & Trim(dtDtl.Rows(i).Item("QtyVolDescr")) & "', " & _
                            " QtyVolume = " & Val(dtDtl.Rows(i).Item("QtyVolume")) & ", " & _
                            " TargetCost =  " & Val(dtDtl.Rows(i).Item("TargetCost")) & ", " & _
                            " QuotedPrice =  " & Val(dtDtl.Rows(i).Item("QuotedPrice")) & ", " & _
                            " Remarks = '" & Replace(Trim(dtDtl.Rows(i).Item("Remarks")), "'", "''") & "', " & _
                            " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                            " Where pRowID = '" & dtDtl.Rows(i).Item("pRowID") & "' "
                        If CommonFxn.ExecuteQuery(strQry, dtDtl.Rows(i).Item("pRowID"), "Updation of sampleRqstRate", "sampleRqstRate") < 0 Then
                            ErrorCode2Msg("Could not Update the sample Rate Details!")
                            Return False
                        End If
                    Else                                                    ' Delete
                        strQry = "Delete sampleRqstRate " & _
                            " Where pRowID = '" & dtDtl.Rows(i).Item("pRowID") & "' "
                        If CommonFxn.ExecuteQuery(strQry, dtDtl.Rows(i).Item("pRowID"), "Deletion of sampleRqstRate", "sampleRqstRate") < 0 Then
                            ErrorCode2Msg("Could not Delete the sample Rate Details!")
                            Return False
                        End If
                    End If
                End If
                If Val(dtDtl.Rows(i).Item("RemoveFlag")) = 0 Then
                    If Val(dtDtl.Rows(i).Item("DeafultID")) = 1 Or Trim(strDefaultRateID) = "" Then   'Mark Deafult Rate In the SRHdr Table In Case of Edit
                        strDefaultRateID = strNewRowID
                    End If
                End If
            Next

            If Trim(strDefaultRateID) <> "" Then   'Mark Deafult Rate In the SRHdr Table In Case of Edit
                strQry = " Update SampleRqstHdr set SRRateRowID = '" & strDefaultRateID & "' " & _
                    " Where pRowID = '" & strSRID & "'"
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    ErrorCode2Msg("Could not Set Sample Rate as Default!")
                    Return False
                End If
            End If
            Return True
        End Function
        Private Function GetPriceQuote() As Boolean
            Dim drDtl(), drNewRow As DataRow
            Dim arrVal(), arrRowVal() As String
            Dim intCounter1 As Integer
            If Trim(Request("hdPriceQuote_Save")) = "" Then Return False

            arrRowVal = Split(Trim(Request("hdPriceQuote_Save")), "|~!")
            If IsNothing(arrRowVal) Then Return False

            For intCounter1 = 0 To arrRowVal.Length - 1
                arrVal = Split(arrRowVal(intCounter1), "!~|")
                If arrVal.Length < 4 Then ReDim Preserve arrRowVal(5)
                drDtl = dtDtl.Select("pRowID='" & Trim(arrVal(0)) & "' ")

                If drDtl.Length = 0 Then
                    drNewRow = dtDtl.NewRow()
                    drNewRow.Item("pRowID") = ""
                    drNewRow.Item("QtyVolDescr") = Trim(arrVal(2))
                    drNewRow.Item("QtyVolume") = Val(arrVal(3))
                    drNewRow.Item("TargetCost") = Val(arrVal(4))
                    drNewRow.Item("QuotedPrice") = Val(arrVal(5))
                    drNewRow.Item("DeafultID") = Trim(arrVal(1))
                    drNewRow.Item("Remarks") = Trim(arrVal(6)) 'Pooja [20-Oct-2007] Added Remarks
                    drNewRow.Item("RemoveFlag") = Val(arrVal(7))
                    dtDtl.Rows.Add(drNewRow)
                    GetPriceQuote = True
                Else
                    If drDtl(0).Item("QtyVolDescr") <> Trim(arrVal(2)) _
                            Or drDtl(0).Item("QtyVolume") <> Val(arrVal(3)) _
                            Or drDtl(0).Item("TargetCost") <> Val(arrVal(4)) _
                            Or drDtl(0).Item("QuotedPrice") <> Val(arrVal(5)) _
                            Or drDtl(0).Item("DeafultID") <> Val(arrVal(1)) _
                            Or drDtl(0).Item("Remarks") <> Trim(arrVal(6)) _
                            Or drDtl(0).Item("RemoveFlag") <> Val(arrVal(7)) Then
                        drDtl(0).Item("QtyVolDescr") = Trim(arrVal(2))
                        drDtl(0).Item("QtyVolume") = Val(arrVal(3))
                        drDtl(0).Item("TargetCost") = Val(arrVal(4))
                        drDtl(0).Item("QuotedPrice") = Val(arrVal(5))
                        drDtl(0).Item("DeafultID") = Val(arrVal(1))
                        drDtl(0).Item("Remarks") = Trim(arrVal(6))
                        drDtl(0).Item("RemoveFlag") = Val(arrVal(7))
                        GetPriceQuote = True
                    End If
                End If
            Next
        End Function
#End Region

#Region " Get, Save, and Copy Product Specification "
        Private Function SaveProductSpecs(ByVal strSRID As String, Optional ByVal blnCopy As Boolean = False) As Boolean
            Dim i As Integer
            Dim strNewRowID As String

            strNewRowID = ""
            For i = 0 To dtProdSpecs.Rows.Count - 1
                strNewRowID = Trim(dtProdSpecs.Rows(i).Item("pRowID"))
                If blnCopy OrElse strNewRowID = "" Then
                    If Trim(dtProdSpecs.Rows(i).Item("ProdSpecsValue")) <> "" Then       ' Insert
                        strNewRowID = CommonFxn.GenerateNewID("SampleRqstProdSpecs")
                        strQry = "INSERT INTO SampleRqstProdSpecs " & _
                            " (pRowID, LocID, SRID, ProdSpecsID, Descr, " & _
                            " recAddDt, recDt, recEnable, recDirty, recAddUser, recUser) " & _
                            " Values ('" & Trim(strNewRowID) & "', " & _
                            " '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & strSRID & "', " & _
                            " '" & Trim(dtProdSpecs.Rows(i).Item("ProdSpecsID")) & "', " & _
                            " '" & Replace(Trim(dtProdSpecs.Rows(i).Item("ProdSpecsValue")), "'", "''") & "', " & _
                            " getdate(), getDate(), 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not insert the Sample Product Specification!")
                            Return False
                        End If
                    End If
                ElseIf Val(dtProdSpecs.Rows(i).Item("recDirty")) > 1 Then       ' Update
                    If Trim(dtProdSpecs.Rows(i).Item("ProdSpecsValue")) <> "" Then       ' Update
                        strQry = "UPDATE SampleRqstProdSpecs Set " & _
                            " Descr = '" & Replace(Trim(dtProdSpecs.Rows(i).Item("ProdSpecsValue")), "'", "''") & "', " & _
                            " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                            " WHERE pRowID = '" & dtProdSpecs.Rows(i).Item("pRowID") & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not Update the Sample Product Specification!")
                            Return False
                        End If
                    Else                                                                ' Delete
                        strQry = " Delete SampleRqstProdSpecs Where pRowID = '" & dtProdSpecs.Rows(i).Item("pRowID") & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not Delete the Sample Product Specification!")
                            Return False
                        End If
                    End If
                End If
            Next

            Return True
        End Function
        Private Function GetProductSpecs() As Boolean
            Dim drDtl() As DataRow
            Dim arrVal(), arrRowVal() As String
            Dim intLoop As Integer
            Dim blnDirty As Boolean

            If Trim(Request("hdProductSpecification_Save")) = "" Then Return False

            arrRowVal = Split(Trim(Request("hdProductSpecification_Save")), "|~!")
            If IsNothing(arrRowVal) Then Return False

            blnDirty = False
            For intLoop = 0 To arrRowVal.Length - 1
                arrVal = Split(arrRowVal(intLoop), "!~|")
                If arrVal.Length < 3 Then ReDim Preserve arrRowVal(2)
                drDtl = dtProdSpecs.Select("ProdSpecsID='" & Trim(arrVal(1)) & "' ")

                If drDtl.Length > 0 AndAlso Trim(drDtl(0).Item("ProdSpecsValue")) <> Trim(arrVal(2)) Then
                    drDtl(0).Item("ProdSpecsValue") = Trim(arrVal(2))
                    drDtl(0).Item("recDirty") = 1
                    blnDirty = True
                End If
            Next
            Return blnDirty
        End Function
#End Region

#Region " Get,Save Color Details "
        Private Function SaveColorDetails(ByVal strSRID As String) As Boolean
            Dim i As Integer
            Dim Qry, strNewID As String

            For i = 0 To dtColor.Rows.Count - 1
                If Val(dtColor.Rows(i).Item("recDirty")) = 1 Then
                    If Trim(dtColor.Rows(i).Item("pRowID")) = "" Then
                        If Val(dtColor.Rows(i).Item("RemoveFlag")) = 0 Then    'Insert
                            strNewID = CommonFxn.GenerateNewID("SampleRqstColor")
                            Qry = "Insert into SampleRqstColor " & _
                                " (pRowID, LocID, SRID,ColorID,recDirty, recEnable, recUser) " & _
                                " Values ('" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                                " '" & Trim(strSRID) & "', " & _
                                " '" & Trim(dtColor.Rows(i).Item("ColorID")) & "', " & _
                                " 1, 1, '" & CommonFxn.User.ID & "')"
                            If CommonFxn.ExecuteQuery(Qry, strNewID, "Insertion", "Color Matrix") < 0 Then
                                ErrorCode2Msg("Could not insert the Color Record!")
                                Return False
                            End If
                        End If
                    Else
                        If Val(dtColor.Rows(i).Item("RemoveFlag")) = 0 Then    'Update

                            Qry = "Update SampleRqstColor Set " & _
                                " ColorID='" & Trim(dtColor.Rows(i).Item("ColorID")) & "', " & _
                                " recEnable = 1, recDirty = 1, recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                                " Where pRowID='" & dtColor.Rows(i).Item("pRowID") & "'"
                            If CommonFxn.ExecuteQuery(Qry) < 0 Then
                                ErrorCode2Msg("Could not Update the Color record!")
                                Return False
                            End If
                        Else                                                   'Delete
                            Qry = "Delete SampleRqstColor Where pRowID='" & dtColor.Rows(i).Item("pRowID") & "'"
                            If CommonFxn.ExecuteQuery(Qry) < 0 Then
                                ErrorCode2Msg("Could not Delete the Color record!")
                                Return False
                            End If
                        End If
                    End If
                End If
            Next
            Return True
        End Function
        Private Function GetColorDetails() As Boolean
            Dim drColorDetail(), drColorNew As DataRow
            Dim arrColor(), arrRowColor(), strDefaultColorID, strDefaultColorDs As String
            Dim intCount As Integer
            Dim blnDirty As Boolean

            If dtHdr.Rows(0).Item("ColorApplicable") < 1 Or Trim(Request("hdColor_Save")) = "" Then Return False

            arrRowColor = Split(Request("hdColor_Save"), "~")
            If IsNothing(arrRowColor) Then Return False

            blnDirty = False : strDefaultColorID = "" : strDefaultColorDs = ""
            For intCount = 0 To arrRowColor.Length - 1
                arrColor = Split(arrRowColor(intCount), "|")
                If arrColor.Length < 5 Then ReDim Preserve arrRowColor(4)

                ' Set Default Color
                If Val(arrColor(4)) < 1 Then
                    If Val(arrColor(3)) > 0 Or Trim(strDefaultColorID) = "" Then
                        strDefaultColorID = Trim(arrColor(1))
                        strDefaultColorDs = Trim(arrColor(2))
                    End If
                End If

                drColorDetail = dtColor.Select("ColorID = '" & Trim(arrColor(1)) & "'")
                If drColorDetail.Length < 1 Then
                    drColorNew = dtColor.NewRow()
                    drColorNew.Item("pRowID") = ""
                    drColorNew.Item("ColorID") = Trim(arrColor(1))
                    drColorNew.Item("ColorDescr") = Trim(arrColor(2))
                    drColorNew.Item("DefaultColor") = Val(arrColor(3))
                    drColorNew.Item("RemoveFlag") = Val(arrColor(4))
                    drColorNew.Item("recDirty") = 1
                    dtColor.Rows.Add(drColorNew)
                    blnDirty = True
                Else
                    If drColorDetail(0).Item("ColorID") <> Trim(arrColor(1)) _
                            Or drColorDetail(0).Item("DefaultColor") <> Val(arrColor(3)) _
                            Or drColorDetail(0).Item("RemoveFlag") <> Val(arrColor(4)) Then
                        drColorDetail(0).Item("ColorID") = Trim(arrColor(1))
                        drColorDetail(0).Item("DefaultColor") = Val(arrColor(3))
                        drColorDetail(0).Item("RemoveFlag") = Val(arrColor(4))
                        drColorDetail(0).Item("recDirty") = 1
                        blnDirty = True
                    End If
                End If
            Next
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ColorID", strDefaultColorID, blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ColorDescr", strDefaultColorDs, blnDirty)
            Return blnDirty
        End Function
#End Region

#Region " Get & Save Images Details "
        Private Function SaveImageDetails() As Boolean
            Dim i As Integer
            For i = 0 To dtImage.Rows.Count - 1
                If Trim(dtImage.Rows(i).Item("pRowID")) = "" OrElse Val(dtImage.Rows(i).Item("recDirty")) < 1 Then Continue For
                If dtImage.Rows(i).Item("IncludeFlag") > 0 Then
                    strQry = "UPDATE SampleRqstImage SET " & _
                            "   Title = '" & IIf(Trim(dtImage.Rows(i).Item("Title")) = "", "Image " & i, Replace(Trim(dtImage.Rows(i).Item("Title")), "'", "''")) & "',  " & _
                            "   recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " WHERE pRowID = '" & Trim(dtImage.Rows(i).Item("pRowID")) & "' AND SRID = '" & Trim(strpRowID) & "' "
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorCode2Msg("Could not Update Sample Image Details!")
                        Return False
                    End If
                Else
                    If (intMode = 2) Then
                        strQry = " DELETE FROM SampleRqstImage " & _
                           "   WHERE pRowID = '" & Trim(dtImage.Rows(i).Item("pRowID")) & "' AND SRID = '" & Trim(strpRowID) & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not Delete sample Image!")
                            Return False
                        End If
                    End If
                   
                End If
            Next
            Return True
        End Function
        Private Function GetImageDetails() As Boolean
            Dim intCount As Integer
            Dim arrRowDetail(), arrDetails(), strDefaultImage As String
            Dim drDetails() As DataRow

            ' ------- GET Image Details ---------------------------------------
            arrRowDetail = Split(Request("hdSaveImages"), "|~!")
            If IsNothing(arrRowDetail) Then Return True

            For intCount = 0 To arrRowDetail.Length - 1
                arrDetails = Split(arrRowDetail(intCount), "!~|")
                If arrDetails.Length < 3 Then ReDim Preserve arrDetails(2)
                drDetails = dtImage.Select("pRowID = '" & Trim(arrDetails(0)) & "'")

                If drDetails.Length > 0 Then
                    If Trim(drDetails(0).Item("Title")) <> Trim(arrDetails(1)) _
                            Or Val(drDetails(0).Item("IncludeFlag")) <> Val(arrDetails(2)) Then
                        drDetails(0)("Title") = Trim(arrDetails(1))
                        drDetails(0)("IncludeFlag") = Val(arrDetails(2))
                        drDetails(0)("recDirty") = 1
                        GetImageDetails = True
                    End If
                End If
            Next
            ' -----------------------------------------------------------------

            ' --- Get Default Image -------------------------------------------
            strDefaultImage = ""
            drDetails = dtImage.Select("pRowID = '" & Trim(Request("hdImage_DefaultID")) & "' And IncludeFlag > 0")
            strDefaultImage = IIf(drDetails.Length > 0, Trim(Request("hdImage_DefaultID")), "")
            If Trim(strDefaultImage) = "" Then
                drDetails = dtImage.Select("IncludeFlag > 0")
                If drDetails.Length > 0 Then strDefaultImage = drDetails(0)("pRowID")
            End If
            FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SRImageRowID", strDefaultImage, False)
            ' -----------------------------------------------------------------
        End Function
#End Region

#Region " Get, Save, and Copy Component "
        Private Function SaveComponent(ByVal strSRID As String, Optional ByVal blnCopy As Boolean = False) As Boolean
            Dim i As Integer
            Dim strNewRowID, strDefaultRateID As String

            strNewRowID = "" : strDefaultRateID = ""
            For i = 0 To dtComponentList.Rows.Count - 1
                If blnCopy Or Trim(dtComponentList.Rows(i).Item("pRowID")) = "" Then
                    If Trim(dtComponentList.Rows(i).Item("ComponentDescription")) <> "" Then       ' Insert
                        strNewRowID = CommonFxn.GenerateNewID("SampleComponent")
                        strQry = "Insert into SampleComponent " & _
                            " (pRowID, LocID, SRID, CompDescr, SourceDescr, SourceDescrID , " & _
                            " recEnable, recDirty, recAddUser, recUser) " & _
                            " Values ('" & Trim(strNewRowID) & "', " & _
                            " '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & strSRID & "', " & _
                            " '" & Replace(Trim(dtComponentList.Rows(i).Item("ComponentDescription")), "'", "''") & "', " & _
                            " '" & Replace(Trim(dtComponentList.Rows(i).Item("SourceDescr")), "'", "''") & "', " & _
                            " '" & Replace(Trim(dtComponentList.Rows(i).Item("SourceDescrID")), "'", "''") & "', " & _
                            " 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not insert the Sample Component Details!")
                            Return False
                        End If
                        dtComponentList.Rows(i).Item("pRowID") = strNewRowID
                    End If
                Else
                    strNewRowID = dtComponentList.Rows(i).Item("pRowID")
                    If Trim(dtComponentList.Rows(i).Item("ComponentDescription")) <> "" Then       ' Update
                        strQry = "Update SampleComponent Set " & _
                            " CompDescr = '" & Replace(Trim(dtComponentList.Rows(i).Item("ComponentDescription")), "'", "''") & "', " & _
                            " SourceDescr = '" & Replace(Trim(dtComponentList.Rows(i).Item("SourceDescr")), "'", "''") & "', " & _
                            " SourceDescrID = '" & Replace(Trim(dtComponentList.Rows(i).Item("SourceDescrID")), "'", "''") & "', " & _
                            " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                            " Where pRowID = '" & dtComponentList.Rows(i).Item("pRowID") & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not Update the Sample Component Details!")
                            Return False
                        End If
                    Else                                                    ' Delete
                        strQry = "Delete SampleComponent " & _
                            " Where pRowID = '" & dtComponentList.Rows(i).Item("pRowID") & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not Delete the Sample Component Details!")
                            Return False
                        End If
                    End If
                End If
            Next
            Return True
        End Function
        Private Function GetComponent() As Boolean
            Dim drDtl(), drNewRow As DataRow
            Dim arrVal(), arrRowVal() As String
            Dim intCounter1 As Integer
            If Trim(Request("hdComponent_Save")) = "" Then Return False

            arrRowVal = Split(Trim(Request("hdComponent_Save")), "~")
            If IsNothing(arrRowVal) Then Return False

            For intCounter1 = 0 To arrRowVal.Length - 1
                arrVal = Split(arrRowVal(intCounter1), "|")
                If arrVal.Length < 2 Then ReDim Preserve arrRowVal(3)
                drDtl = dtComponentList.Select("pRowID='" & Trim(arrVal(0)) & "' ")

                If drDtl.Length = 0 Then
                    drNewRow = dtComponentList.NewRow()
                    drNewRow.Item("pRowID") = ""
                    drNewRow.Item("ComponentDescription") = Trim(arrVal(1))
                    drNewRow.Item("SourceDescr") = Trim(arrVal(2))
                    drNewRow.Item("SourceDescrID") = Trim(arrVal(3))
                    drNewRow.Item("InUseCount") = 0
                    drNewRow.Item("recDirty") = 1
                    dtComponentList.Rows.Add(drNewRow)
                    GetComponent = True
                Else
                    If drDtl(0).Item("ComponentDescription") <> Trim(arrVal(1)) _
                            Or drDtl(0).Item("SourceDescr") <> Trim(arrVal(2)) Or drDtl(0).Item("SourceDescrID") <> Trim(arrVal(3)) Then
                        drDtl(0).Item("ComponentDescription") = Trim(arrVal(1))
                        drDtl(0).Item("SourceDescr") = Trim(arrVal(2))
                        drDtl(0).Item("SourceDescrID") = Trim(arrVal(3))
                        drDtl(0).Item("recDirty") = 1
                        GetComponent = True
                    End If
                End If
            Next
        End Function
#End Region
#End Region

#End Region

#Region " Change Request "
        Private Sub CreateNewSR_OnChangeRequest()
            Dim strActiveSRID As String

            ' ------ Check if there is any Active Sample Request for the Business Primary Key -----------
            strActiveSRID = CheckIfAnyActiveSR(Trim(dtHdr.Rows(0).Item("CustomerID")), Trim(dtHdr.Rows(0).Item("VendorID")), Trim(dtHdr.Rows(0).Item("ItemID")), Trim(dtHdr.Rows(0).Item("ColorID")))
            If Trim(strActiveSRID) <> "" Then strpRowID = Trim(strActiveSRID) : Exit Sub
            ' -------------------------------------------------------------------------------------------

            ' ====== Generate A new Sample Request,pulling the data from the current request ============
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If

            ' -- Copy / Insert Sample Request Header Record ---------------------------------------------
            strActiveSRID = CommonFxn.GenerateNewID("SampleRqstHdr")
            strQry = " Insert into SampleRqstHdr (pRowID, LocID, SelfRefID, ColorID, SizeID, CompanyID, " & _
                " CustomerID, CustDeptID, BuyerID, CustBuyerID, SeasonID, POSeasonID, VendorID, VendorID2, ThemeID, VenMerchID, " & _
                " MRTeam, TeamID, QRID, QPAID, LRID, SampleTypeID, IsPriceOkay, CurrencyID, INRAmount, PLT, MOQ, PriceTermID, PaymentTermID, " & _
                " RecvdDt, RqstDt, ReqdDt, VendorTargetDt, PaddingDays, TnAEndDt, " & _
                " ItemID, ItemDescr, CustRefNo, CustRefNo2, SampleSubRefID, SampleRefOrderNo, VenRefNo, PBaseMaterial, SBaseMaterial, TnaID, " & _
                " SmplDescr, SmplDimn, SmplUPCValue, SmplUPC, SmplWeight, SmplWeightUnit, SmplCBM, SQty, DispatchedQty,SampleStatusDescr,RequestQty,  " & _
                " IDimension, IDimn, ICBM, IWt, UPCValue, UPC, " & _
                " ItQtyContainer1, ItQtyContainer2, ItQtyContainer3, ItQtyContainer4, " & _
                " IPQty, IPCBM, IPWt, IPDescr, InnerPly, IPDimn, IPMargin, IPNo, InnerBarcode, InnerBarcodeValue, " & _
                " OPQty, OPCBM, OPWt, OpWtDescr, OPDescr, OPDescr2, OPMargin, MPType, MasterPly, MstPackBarcode, MstPackBarcodeValue, " & _
                " PalletQty, PalletCBM, PalletWt, PalletDescr, PalletDimn, " & _
                " " & _
                " PalletBarcode, PalletBarcodeValue, SRImageRowID, SRRateRowID, Status, " & _
                " recAddDt, recEnable, recDirty, recAddUser, recUser, Cost1, Cost2, Cost8, Cost9, POType) " & _
                " Values('" & strActiveSRID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', '" & strpRowID & "', " & _
                " " & IIf(Trim(dtHdr.Rows(0).Item("ColorID")) = "", "Null", "'" & dtHdr.Rows(0).Item("ColorID") & "'") & ", " & _
                " " & IIf(Trim(dtHdr.Rows(0).Item("SizeID")) = "", "Null", "'" & dtHdr.Rows(0).Item("SizeID") & "'") & ", " & _
                " " & IIf(Trim(dtHdr.Rows(0).Item("CompanyID")) = "", "Null", "'" & dtHdr.Rows(0).Item("CompanyID") & "'") & ", " & _
                " " & IIf(Trim(dtHdr.Rows(0).Item("CustomerID")) = "", "Null", "'" & dtHdr.Rows(0).Item("CustomerID") & "'") & ", " & _
                " " & IIf(Trim(dtHdr.Rows(0).Item("CustDeptID")) = "", "Null", "'" & dtHdr.Rows(0).Item("CustDeptID") & "'") & ", " & _
                " " & IIf(Trim(dtHdr.Rows(0).Item("BuyerID")) = "", "Null", "'" & dtHdr.Rows(0).Item("BuyerID") & "'") & ", " & _
                " " & IIf(Trim(dtHdr.Rows(0).Item("CustBuyerID")) = "", "Null", "'" & dtHdr.Rows(0).Item("CustBuyerID") & "'") & ", " & _
                " " & IIf(Trim(dtHdr.Rows(0).Item("SeasonID")) = "", "Null", "'" & dtHdr.Rows(0).Item("SeasonID") & "'") & ", " & _
                " " & IIf(Trim(dtHdr.Rows(0).Item("POSeasonID")) = "" Or Trim(dtHdr.Rows(0).Item("POSeasonID")) = Trim(dtHdr.Rows(0).Item("SeasonID")), "Null", "'" & dtHdr.Rows(0).Item("POSeasonID") & "'") & ", " & _
                " " & IIf(Trim(dtHdr.Rows(0).Item("VendorID")) = "", "'" & Trim(CommonFxn.Company.Company.Item("AssoID")) & "'", "'" & dtHdr.Rows(0).Item("VendorID") & "'") & ", " & _
                " " & IIf(Trim(dtHdr.Rows(0).Item("VendorID2")) = "", "Null", "'" & dtHdr.Rows(0).Item("VendorID2") & "'") & ", " & _
                " " & IIf(Trim(dtHdr.Rows(0).Item("ThemeID")) = "", "Null", "'" & dtHdr.Rows(0).Item("ThemeID") & "'") & ", " & _
                " " & IIf(Trim(dtHdr.Rows(0).Item("VenMerchID")) = "", "Null", "'" & dtHdr.Rows(0).Item("VenMerchID") & "'") & ", " & _
                " " & IIf(Trim(dtHdr.Rows(0).Item("MRTeam")) = "", "Null", "'" & dtHdr.Rows(0).Item("MRTeam") & "'") & ", " & _
                " " & IIf(Trim(dtHdr.Rows(0).Item("TeamID")) = "", "Null", "'" & dtHdr.Rows(0).Item("TeamID") & "'") & ", " & _
                " " & IIf(Trim(dtHdr.Rows(0).Item("QRID")) = "", "Null", "'" & dtHdr.Rows(0).Item("QRID") & "'") & ", " & _
                " " & IIf(Trim(dtHdr.Rows(0).Item("QPAID")) = "", "Null", "'" & dtHdr.Rows(0).Item("QPAID") & "'") & ", " & _
                " " & IIf(Trim(dtHdr.Rows(0).Item("LRID")) = "", "Null", "'" & dtHdr.Rows(0).Item("LRID") & "'") & ", " & _
                " " & IIf(Trim(dtHdr.Rows(0).Item("SampleTypeID")) = "", "Null", "'" & dtHdr.Rows(0).Item("SampleTypeID") & "'") & ", " & _
                " " & Val(dtHdr.Rows(0).Item("IsPriceOkay")) & ", " & _
                " " & IIf(Trim(dtHdr.Rows(0).Item("CurrencyID")) = "", "Null", "'" & dtHdr.Rows(0).Item("CurrencyID") & "'") & ", " & _
                " " & IIf(Trim(dtHdr.Rows(0).Item("INRAmount")) = "", "Null", "'" & dtHdr.Rows(0).Item("INRAmount") & "'") & ", " & _
                " " & IIf(Trim(dtHdr.Rows(0).Item("PLT")) = "", "Null", "'" & dtHdr.Rows(0).Item("PLT") & "'") & ", " & _
                " " & IIf(Trim(dtHdr.Rows(0).Item("MOQ")) = "", "Null", "'" & dtHdr.Rows(0).Item("MOQ") & "'") & ", " & _
                " " & IIf(Trim(dtHdr.Rows(0).Item("PriceTermID")) = "", "Null", "'" & dtHdr.Rows(0).Item("PriceTermID") & "'") & ", " & _
                " " & IIf(Trim(dtHdr.Rows(0).Item("PaymentTermID")) = "", "Null", "'" & dtHdr.Rows(0).Item("PaymentTermID") & "'") & ", " & _
                " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("RecvdDt"))) & ", " & _
                " getDate(), " & _
                " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ReqdDt"))) & ", " & _
                " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("VendorTargetDt"))) & ", " & _
                " " & dtHdr.Rows(0).Item("PaddingDays") & ", " & _
                " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("TnAEndDt"))) & ", " & _
                " '" & Trim(dtHdr.Rows(0).Item("ItemID")) & "', " & _
                " '" & Replace(Trim(dtHdr.Rows(0).Item("ItemDescr")), "'", "''") & "', " & _
                " '" & Replace(Trim(dtHdr.Rows(0).Item("CustRefNo")), "'", "''") & "', " & _
                " '" & Replace(Trim(dtHdr.Rows(0).Item("CustRefNo2")), "'", "''") & "', " & _
                " '" & Replace(Trim(dtHdr.Rows(0).Item("SampleSubRefID")), "'", "''") & "', " & _
                " '" & Replace(Trim(dtHdr.Rows(0).Item("SampleRefOrderNo")), "'", "''") & "', " & _
                " '" & Replace(Trim(dtHdr.Rows(0).Item("VenRefNo")), "'", "''") & "', " & _
                "" & IIf(Trim(dtHdr.Rows(0).Item("PBaseMaterial")) = "", "NULL", "'" & dtHdr.Rows(0).Item("PBaseMaterial") & "'") & ", " & _
                "" & IIf(Trim(dtHdr.Rows(0).Item("SBaseMaterial")) = "", "NULL", "'" & dtHdr.Rows(0).Item("SBaseMaterial") & "'") & ", " & _
                "" & IIf(Trim(dtHdr.Rows(0).Item("TnAID")) = "", "NULL", "'" & dtHdr.Rows(0).Item("TnAID") & "'") & ", " & _
                " " & _
                " '" & Replace(Trim(dtHdr.Rows(0).Item("SmplDescr")), "'", "''") & "', " & _
                " '" & Replace(Trim(dtHdr.Rows(0).Item("SmplDimn")), "'", "''") & "', " & _
                " '" & Replace(Trim(dtHdr.Rows(0).Item("SmplUPCValue")), "'", "''") & "', " & _
                " '" & Replace(Trim(dtHdr.Rows(0).Item("SmplUPC")), "'", "''") & "', " & _
                " " & Val(dtHdr.Rows(0).Item("SmplWeight")) & ", " & _
                " " & Val(dtHdr.Rows(0).Item("SmplWeightUnit")) & ", " & _
                " " & Val(dtHdr.Rows(0).Item("SmplCBM")) & ", " & _
                " " & dtHdr.Rows(0).Item("SQty") & ", 0, '', " & _
                " " & _
                "" & IIf(Trim(dtHdr.Rows(0).Item("RequestQty")) = "", "NULL", "'" & dtHdr.Rows(0).Item("RequestQty") & "'") & ", " & _
                " '" & Replace(Trim(dtHdr.Rows(0).Item("IDimension")), "'", "''") & "', " & _
                " '" & Replace(Trim(dtHdr.Rows(0).Item("IDimn")), "'", "''") & "', " & _
                " " & dtHdr.Rows(0).Item("ICBM") & ", " & dtHdr.Rows(0).Item("IWt") & ", " & _
                " '" & Replace(Trim(dtHdr.Rows(0).Item("UPCValue")), "'", "''") & "', " & _
                " '" & Replace(Trim(dtHdr.Rows(0).Item("UPC")), "'", "''") & "', " & _
                " " & dtHdr.Rows(0).Item("ItQtyContainer1") & ", " & dtHdr.Rows(0).Item("ItQtyContainer2") & ", " & _
                " " & dtHdr.Rows(0).Item("ItQtyContainer3") & ", " & dtHdr.Rows(0).Item("ItQtyContainer4") & ", " & _
                " " & dtHdr.Rows(0).Item("IPQty") & ", " & dtHdr.Rows(0).Item("IPCBM") & ", " & dtHdr.Rows(0).Item("IPWt") & ", " & _
                " '" & Replace(Trim(dtHdr.Rows(0).Item("IPDescr")), "'", "''") & "', " & _
                " " & Val(dtHdr.Rows(0).Item("InnerPly")) & ", " & _
                " '" & Replace(Trim(dtHdr.Rows(0).Item("IPDimn")), "'", "''") & "', " & _
                " '" & Replace(Trim(dtHdr.Rows(0).Item("IPMargin")), "'", "''") & "', " & _
                " '" & Replace(Trim(dtHdr.Rows(0).Item("IPNo")), "'", "''") & "', " & _
                " '" & Replace(Trim(dtHdr.Rows(0).Item("InnerBarcode")), "'", "''") & "', " & _
                " '" & Replace(Trim(dtHdr.Rows(0).Item("InnerBarcodeValue")), "'", "''") & "', " & _
                " " & dtHdr.Rows(0).Item("OPQty") & ", " & dtHdr.Rows(0).Item("OPCBM") & ", " & dtHdr.Rows(0).Item("OPWt") & ", " & _
                " '" & Trim(dtHdr.Rows(0).Item("OpWtDescr")) & "', " & _
                " '" & Replace(Trim(dtHdr.Rows(0).Item("OPDescr")), "'", "''") & "', " & _
                " '" & Replace(Trim(dtHdr.Rows(0).Item("OPDescr2")), "'", "''") & "', " & _
                " '" & Replace(Trim(dtHdr.Rows(0).Item("OPMargin")), "'", "''") & "', " & _
                " " & IIf(Trim(dtHdr.Rows(0).Item("MPType")) = "", "Null", "'" & dtHdr.Rows(0).Item("MPType") & "'") & ", " & _
                " " & Val(dtHdr.Rows(0).Item("MasterPly")) & ", " & _
                " '" & Replace(Trim(dtHdr.Rows(0).Item("MstPackBarcode")), "'", "''") & "', " & _
                " '" & Replace(Trim(dtHdr.Rows(0).Item("MstPackBarcodeValue")), "'", "''") & "', " & _
                " " & dtHdr.Rows(0).Item("PalletQty") & ", " & dtHdr.Rows(0).Item("PalletCBM") & ", " & dtHdr.Rows(0).Item("PalletWt") & ", " & _
                " '" & Replace(Trim(dtHdr.Rows(0).Item("PalletDescr")), "'", "''") & "', " & _
                " '" & Replace(Trim(dtHdr.Rows(0).Item("PalletDimn")), "'", "''") & "', " & _
                " '" & Replace(Trim(dtHdr.Rows(0).Item("PalletBarcode")), "'", "''") & "', " & _
                " '" & Replace(Trim(dtHdr.Rows(0).Item("PalletBarcodeValue")), "'", "''") & "', " & _
                " " & IIf(Trim(dtHdr.Rows(0).Item("SRImageRowID")) = "", "Null", "'" & dtHdr.Rows(0).Item("SRImageRowID") & "'") & ", " & _
                " null, '00', getDate(), 1,1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "', " & _
                " '" & dtHdr.Rows(0).Item("Cost1") & "', '" & dtHdr.Rows(0).Item("Cost2") & "', '" & dtHdr.Rows(0).Item("Cost8") & "', '" & dtHdr.Rows(0).Item("Cost9") & "', " & _
                " '" & dtHdr.Rows(0).Item("POType") & "')"

            If CommonFxn.ExecuteQuery(strQry, strActiveSRID, "ReInsertion", "SampleRqstHdr") < 0 Then
                ErrorCode2Msg("Could not Generate Sample Request Order!!")
                CommonFxn.ExecuteQuery("Rollback Tran")
                Exit Sub
            End If
            ' -------------------------------------------------------------------------------------------

            ' -- Copy Component -----------------------------------------------------
            If Not SaveComponent(strActiveSRID, True) Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                Exit Sub
            End If
            ' -------------------------------------------------------------------------

            ' -- Copy Price Quote -----------------------------------------------------
            If Not SavePriceQuote(strActiveSRID, True) Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                Exit Sub
            End If
            ' -------------------------------------------------------------------------

            ' -- Copy Product Specification -------------------------------------------
            If Not SaveProductSpecs(strActiveSRID, True) Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                Exit Sub
            End If
            ' -------------------------------------------------------------------------

            ' -- Copy Critical Analysis -----------------------------------------------
            If Not SaveCriticalAnalysis(strActiveSRID, True) Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                Exit Sub
            End If
            ' -------------------------------------------------------------------------

            ' -- Copy Technical Specifications ----------------------------------------
            If Not CopyTechnicalSpecification(strpRowID, strActiveSRID) Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                Exit Sub
            End If
            ' -------------------------------------------------------------------------

            ' -- Copy Sample Images ---------------------------------------------------
            If Not CopySampleImages(strpRowID, strActiveSRID) Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                Exit Sub
            End If
            ' -------------------------------------------------------------------------

            ' -- Save Time & Activity Calendars ---------------------------------------
            If Not CopyTnA(strpRowID, strActiveSRID) Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                Exit Sub
            End If
            ' -------------------------------------------------------------------------

            ' -- Copy Enclosures ------------------------------------------------------
            If Not POFxn.CopyEnclosures("61", strpRowID, strActiveSRID) Then
                ErrorCode2Msg("Could not copy Sample Request Enclosures")
                CommonFxn.ExecuteQuery("RollBack Tran")
                Exit Sub
            End If
            ' -------------------------------------------------------------------------

            ' -- Copy Comment & its Log -----------------------------------------------
            If Not POFxn.CopyComments("61", strpRowID, strActiveSRID) Then
                ErrorCode2Msg("Could not copy Sample Request Comments")
                CommonFxn.ExecuteQuery("RollBack Tran")
                Exit Sub
            End If
            ' -------------------------------------------------------------------------

            ' -- Save Sample Costsheet ------------------------------------------------
            If Not CopySRCostSheet(strpRowID, strActiveSRID) Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                Exit Sub
            End If
            ' -------------------------------------------------------------------------

            ' -- Save Sample Selling Price Dtl ----------------------------------------
            If Not CopySellingPrice(strpRowID, strActiveSRID) Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                Exit Sub
            End If
            ' -------------------------------------------------------------------------

            CommonFxn.ExecuteQuery("Commit Tran")
            ' ===========================================================================================
            strpRowID = strActiveSRID
        End Sub

#Region " Copy Data "
        Private Function CopyTechnicalSpecification(ByVal strSRID As String, ByVal strNewSRID As String) As Boolean
            Dim i As Integer
            Dim strNewRowID As String

            strQry = "  Select Title, ExtractDescr, TemplateTypeID, ISNULL(TemplateID,'') As TemplateID, " & _
                " FileName, FileExt, ISNULL(recApproveUser,'') As recApproveUser, recApproveDt, recAddUser, recUser " & _
                " From SampleRqstTechSpecs where SRID = '" & strSRID & "' "
            ds = CommonFxn.GetData(strQry)
            For i = 0 To ds.Tables(0).Rows.Count - 1
                strNewRowID = CommonFxn.GenerateNewID("SampleRqstTechSpecs")
                strQry = " Insert Into SampleRqstTechSpecs ( pRowID, LocID, SRID, " & _
                    " TemplateTypeID, TemplateID, Title, ExtractDescr, FileName, FileExt, " & _
                    " recApproveUser, recApproveDt, recAddUser, recUser ) " & _
                    " Values ( '" & strNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strNewSRID & "', '" & ds.Tables(0).Rows(i).Item("TemplateTypeID") & "', " & _
                    " " & IIf(Trim(ds.Tables(0).Rows(i).Item("TemplateID")) = "", "Null", "'" & Trim(ds.Tables(0).Rows(i).Item("TemplateID")) & "'") & ", " & _
                    " '" & Replace(Trim(ds.Tables(0).Rows(i).Item("Title")), "'", "''") & "', " & _
                    " '" & Replace(Trim(ds.Tables(0).Rows(i).Item("ExtractDescr")), "'", "''") & "', " & _
                    " '" & Replace(Trim(ds.Tables(0).Rows(i).Item("FileName")), "'", "''") & "', " & _
                    " '" & Replace(Trim(ds.Tables(0).Rows(i).Item("FileExt")), "'", "''") & "', " & _
                    " " & IIf(Trim(ds.Tables(0).Rows(i).Item("recApproveUser")) = "", "Null", "'" & Trim(ds.Tables(0).Rows(i).Item("recApproveUser")) & "'") & ", " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(ds.Tables(0).Rows(i).Item("recApproveDt"))) & ", " & _
                    " '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "' ) "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    ErrorCode2Msg("Could not Copy Technical Specifications!")
                    Return False
                End If
            Next
            Return True
        End Function
        Private Function CopySampleImages(ByVal strSRID As String, ByVal strNewSRID As String) As Boolean
            Dim i As Integer
            Dim strNewRowID As String

            For i = 0 To dtImage.Rows.Count - 1
                strNewRowID = CommonFxn.GenerateNewID("SampleRqstImage")
                strQry = " Insert Into SampleRqstImage ( pRowID, LocID, SRID, " & _
                    " Title, ImageName, ImageExtn, recAddUser, recUser ) " & _
                    " Values ( '" & strNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strNewSRID & "', '" & Replace(Trim(dtImage.Rows(i).Item("Title")), "'", "''") & "', " & _
                    " '" & Replace(Trim(dtImage.Rows(i).Item("ImageName")), "'", "''") & "', " & _
                    " '" & Replace(Trim(dtImage.Rows(i).Item("ImageExtn")), "'", "''") & "', " & _
                    " '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "' ) "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    ErrorCode2Msg("Could not Copy Sample Images!")
                    Return False
                End If
            Next
            Return True
        End Function
        Private Function CopyTnA(ByVal strSRID As String, ByVal strNewSRID As String) As Boolean
            Dim i As Integer
            Dim strNewRowID As String

            strQry = " Select ActivityID, NotRqd, EstimatedDt, ActualDt, SubTeamType, SubTeamID " & _
                " From SmplTnA where SRID = '" & strSRID & "'"
            ds = CommonFxn.GetData(strQry)

            For i = 0 To ds.Tables(0).Rows.Count - 1
                strNewRowID = CommonFxn.GenerateNewID("SmplTnA")
                strQry = " Insert Into SmplTnA ( pRowID, LocID, SRID, " & _
                    " ActivityID, SubTeamType, SubTeamID, EstimatedDt, ActualDt, NotRqd, recUser ) " & _
                    " Values ( '" & strNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strNewSRID & "', " & _
                    " " & IIf(Trim(ds.Tables(0).Rows(i).Item("ActivityID")) = "", "Null", "'" & Trim(ds.Tables(0).Rows(i).Item("ActivityID")) & "'") & ", " & _
                    " '" & Replace(Trim(ds.Tables(0).Rows(i).Item("SubTeamType")), "'", "''") & "', " & _
                    " " & IIf(Trim(ds.Tables(0).Rows(i).Item("SubTeamID")) = "", "Null", "'" & Trim(ds.Tables(0).Rows(i).Item("SubTeamID")) & "'") & ", " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(ds.Tables(0).Rows(i).Item("EstimatedDt"))) & ", " & _
                    " null, 0, '" & CommonFxn.User.ID & "' ) "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    ErrorCode2Msg("Could not Copy Time & Activity Calendar!")
                    Return False
                End If
            Next
            Return True
        End Function
        Private Function CopySRCostSheet(ByVal strSRID As String, ByVal strNewSRID As String) As Boolean
            Dim intLoop As Integer
            Dim strQry, strNewSRDtlID, strNewSRTempID As String
            Dim dtSRDtl, dtSRTemp As DataTable

            ' -------- Load Costsheet ------------------------------------------
            strQry = " Select pRowID, ComponentType, SeqNo, ISNULL(MaterialID, '') As MaterialID, ISNULL(ComponentID, '') As ComponentID, " & _
                " ISNULL(ColorID, '') As ColorID, MaterialWidth, ISNULL(AddOnInfo, '') As AddOnInfo, numVal2, ComponentFormula, " & _
                " ComponentValueModified, Rate, BaseConsumption, WastePage, Consumption, ComponentValue, numVal1, " & _
                " ISNULL(PackType, -1) As PackType, ISNULL(CalFormulaID, '') As CalFormulaID, CalFormulaL, CalFormulaW, CalFormulaH, CalFormulaNo, numVal3 " & _
                " From SampleCostSheet " & _
                " Where SRID = '" & strSRID & "' "
            ds = CommonFxn.GetData(strQry)
            dtSRDtl = ds.Tables(0)
            '------------------------------------------------------------------

            ' -------- Insert SR Costsheet ------------------------------------
            For intLoop = 0 To dtSRDtl.Rows.Count - 1
                strNewSRDtlID = CommonFxn.GenerateNewID("SampleCostSheet")

                strQry = " INSERT INTO SampleCostSheet (pRowID, LocID, SRID, ComponentType, SeqNo, MaterialID, ComponentID, ColorID, MaterialWidth, AddOnInfo, " & _
                    "   numVal2, ComponentFormula, ComponentValueModified, Rate, BaseConsumption, WastePage, Consumption, ComponentValue, " & _
                    "   numVal1, PackType, CalFormulaID, CalFormulaL, CalFormulaW, CalFormulaH, CalFormulaNo, recAddUser, recUser, numVal3 )" & _
                    "   Values ( '" & strNewSRDtlID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strNewSRID & "', " & _
                    " '" & dtSRDtl.Rows(intLoop).Item("ComponentType") & "', " & _
                    " '" & dtSRDtl.Rows(intLoop).Item("SeqNo") & "', " & _
                    " " & IIf(Trim(dtSRDtl.Rows(intLoop).Item("MaterialID")) = "", "null", "'" & Trim(dtSRDtl.Rows(intLoop).Item("MaterialID")) & "'") & ", " & _
                    " " & IIf(Trim(dtSRDtl.Rows(intLoop).Item("ComponentID")) = "", "null", "'" & Trim(dtSRDtl.Rows(intLoop).Item("ComponentID")) & "'") & ", " & _
                    " " & IIf(Trim(dtSRDtl.Rows(intLoop).Item("ColorID")) = "", "null", "'" & Trim(dtSRDtl.Rows(intLoop).Item("ColorID")) & "'") & ", " & _
                    " '" & dtSRDtl.Rows(intLoop).Item("MaterialWidth") & "', " & _
                    " '" & Replace(Trim(dtSRDtl.Rows(intLoop).Item("AddOnInfo")), "'", "''") & "', " & _
                    " " & Val(dtSRDtl.Rows(intLoop).Item("numVal2")) & ", " & _
                    " '" & dtSRDtl.Rows(intLoop).Item("ComponentFormula") & "', " & _
                    " '" & dtSRDtl.Rows(intLoop).Item("ComponentValueModified") & "', " & _
                    " '" & dtSRDtl.Rows(intLoop).Item("Rate") & "', " & _
                    " '" & dtSRDtl.Rows(intLoop).Item("BaseConsumption") & "', " & _
                    " '" & dtSRDtl.Rows(intLoop).Item("WastePage") & "', " & _
                    " '" & dtSRDtl.Rows(intLoop).Item("Consumption") & "', " & _
                    " '" & dtSRDtl.Rows(intLoop).Item("ComponentValue") & "', " & _
                    " " & Val(dtSRDtl.Rows(intLoop).Item("numVal1")) & ", " & _
                    " " & Val(dtSRDtl.Rows(intLoop).Item("PackType")) & ", " & _
                    " " & IIf(Trim(dtSRDtl.Rows(intLoop).Item("CalFormulaID")) = "", "null", "'" & Trim(dtSRDtl.Rows(intLoop).Item("CalFormulaID")) & "'") & ", " & _
                    " '" & dtSRDtl.Rows(intLoop).Item("CalFormulaL") & "', " & _
                    " '" & dtSRDtl.Rows(intLoop).Item("CalFormulaW") & "', " & _
                    " '" & dtSRDtl.Rows(intLoop).Item("CalFormulaH") & "', " & _
                    " '" & dtSRDtl.Rows(intLoop).Item("CalFormulaNo") & "', " & _
                    " '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "', " & _
                    " " & Val(dtSRDtl.Rows(intLoop).Item("numVal3")) & ") "

                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    ErrorCode2Msg("Could not Copy Sampling Costsheet!")
                    Return False
                End If

                strQry = " Select pRowID, SRID, SRCSRowID, ISNULL(SampleColorID, '') As SampleColorID, ISNULL(SampleSizeID, '') As SampleSizeID,  ISNULL(MaterialColorID, '') As MaterialColorID, recDirty, recEnable, recAddUser, recAddDt, recUser, recDt, ediDt " & _
                " From SampleCostsheetColorSizeDetails " & _
                " Where SRID = '" & strSRID & "' AND SRCSRowID = '" & dtSRDtl.Rows(intLoop).Item("pRowID") & "' "
                ds = CommonFxn.GetData(strQry)
                dtSRTemp = ds.Tables(0)

                For i As Integer = 0 To dtSRTemp.Rows.Count - 1
                    strNewSRTempID = CommonFxn.GenerateNewID("SampleCostsheetColorSizeDetails")

                    strQry = " INSERT INTO SampleCostsheetColorSizeDetails (pRowID, LocID, SRID, SRCSRowID, SampleColorID, SampleSizeID, MaterialColorID, recDirty, recEnable, recAddUser, recAddDt, recUser, recDt ) " & _
                        "   Values ( '" & strNewSRTempID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & strNewSRID & "', " & _
                        " '" & strNewSRDtlID & "', " & _
                        " " & IIf(Trim(dtSRTemp.Rows(i).Item("SampleColorID")) = "", "null", "'" & Trim(dtSRTemp.Rows(i).Item("SampleColorID")) & "'") & ", " & _
                        " " & IIf(Trim(dtSRTemp.Rows(i).Item("SampleSizeID")) = "", "null", "'" & Trim(dtSRTemp.Rows(i).Item("SampleSizeID")) & "'") & ", " & _
                        " " & IIf(Trim(dtSRTemp.Rows(i).Item("MaterialColorID")) = "", "null", "'" & Trim(dtSRTemp.Rows(i).Item("MaterialColorID")) & "'") & ", " & _
                        " 1, 1,'" & CommonFxn.User.ID & "', getdate(), '" & CommonFxn.User.ID & "', getdate() ) "

                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorCode2Msg("Could not Copy Sampling Costsheet!")
                        Return False
                    End If
                Next

            Next
            '------------------------------------------------------------------
            Return True
        End Function
        Private Function CopySellingPrice(ByVal strSRID As String, ByVal strNewSRID As String) As Boolean
            Dim strQry, strNewSRDtlID As String
            Dim dtSRDtl As DataTable

            ' -------- Load SR Pricing Dtl ------------------------------------
            strQry = "SELECT pRowID, LocID, SRID, PaymentTermID, PriceTermID, CurrencyID,ConvertionRate, MinOrderQty, Price, ComputedPrice, " & _
                " Remarks, ComponentValueModified, Computable, 1 As IsIncluded , recDirty, recEnable " & _
                " FROM SampleSellingPrice " & _
                " WHERE SRID = '" & Trim(strSRID) & "'"
            ds = CommonFxn.GetData(strQry)
            dtSRDtl = ds.Tables(0)
            '------------------------------------------------------------------

            ' -------- Insert SR Pricing Dtl ----------------------------------
            For i = 0 To dtSRDtl.Rows.Count - 1
                strNewSRDtlID = CommonFxn.GenerateNewID("SampleSellingPrice")
                strQry = " Insert into SampleSellingPrice (pRowID, LocID, SRID, PaymentTermID, PriceTermID, " & _
                        " CurrencyID, ConvertionRate, MinOrderQty, Price, ComputedPrice, Remarks, ComponentValueModified, " & _
                        " Computable, recDirty, recEnable, recAddUser, recAddDt, recUser, recDt) " & _
                        " Values ( '" & strNewSRDtlID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & strNewSRID & "', " & _
                        " '" & Trim(dtSRDtl.Rows(i).Item("PaymentTermID")) & "', " & _
                        " '" & Trim(dtSRDtl.Rows(i).Item("PriceTermID")) & "', " & _
                        " '" & Trim(dtSRDtl.Rows(i).Item("CurrencyID")) & "', " & _
                        " '" & Val(dtSRDtl.Rows(i).Item("ConvertionRate")) & "', " & _
                        " '" & Val(dtSRDtl.Rows(i).Item("MinOrderQty")) & "', " & _
                        " " & Val(dtSRDtl.Rows(i).Item("Price")) & ", " & _
                        " " & Val(dtSRDtl.Rows(i).Item("ComputedPrice")) & ", " & _
                        " '" & Replace(Trim(dtSRDtl.Rows(i).Item("Remarks")), "'", "''") & "', " & _
                        " '" & Val(dtSRDtl.Rows(i).Item("ComponentValueModified")) & "', " & _
                        " '" & Val(dtSRDtl.Rows(i).Item("Computable")) & "', " & _
                        " 1, 1,'" & CommonFxn.User.ID & "', getdate(), '" & CommonFxn.User.ID & "', getdate() ) "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    ErrorCode2Msg("Could not Copy Sample Selling Price Dtl!")
                    Return False
                End If
            Next
            '------------------------------------------------------------------
            Return True
        End Function
#End Region

#End Region

#Region " Delete SR "
        Private Sub btnDelete_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnDelete.ServerClick
            If Not POFxn.RemoveSR(strpRowID) Then
                ErrorCode2Msg("Could not delete Sample Request")
                intCloseMe = 0
                Exit Sub
            End If
            ErrorCode2Msg()
            blnRefresh = True
            intCloseMe = 1
        End Sub
#End Region
#Region "Update Sapmle In Style "
        Private Sub btnStyleUpdate_serverClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnStyleUpdate.ServerClick
            Dim strSubQry As String
            ' -- Save Data ------------------------------------------------------------
            btnSubmit_ServerClick(sender, e)
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If
            strSubQry &= " VendorName = " & IIf(Trim(dtHdr.Rows(0).Item("VendorID")) = "", "'" & Trim(CommonFxn.Company.Company.Item("AssoID")) & "'", "'" & dtHdr.Rows(0).Item("VendorID") & "'") & ", " & _
                    " ThemeID = " & IIf(Trim(dtHdr.Rows(0).Item("ThemeID")) = "", "Null", "'" & dtHdr.Rows(0).Item("ThemeID") & "'") & ", " & _
                    " INRAmountMst = " & IIf(Trim(dtHdr.Rows(0).Item("INRAmount")) = "", "Null", "'" & dtHdr.Rows(0).Item("INRAmount") & "'") & ", " & _
                    " MOQMst = " & IIf(Trim(dtHdr.Rows(0).Item("MOQ")) = "", "Null", "'" & dtHdr.Rows(0).Item("MOQ") & "'") & ", " & _
                    " PLTMst = " & IIf(Trim(dtHdr.Rows(0).Item("PLT")) = "", "Null", "'" & dtHdr.Rows(0).Item("PLT") & "'") & ", " & _
                    " SeasonID = " & IIf(Trim(dtHdr.Rows(0).Item("SeasonID")) = "", "Null", "'" & dtHdr.Rows(0).Item("SeasonID") & "'") & ", " & _
                    " CurrencyID = " & IIf(Trim(dtHdr.Rows(0).Item("CurrencyID")) = "", "Null", "'" & dtHdr.Rows(0).Item("CurrencyID") & "'") & ", " & _
                    " VendorCode = '" & Replace(Trim(dtHdr.Rows(0).Item("VenRefNo")), "'", "''") & "', " & _
                    " IDimn = '" & Replace(Trim(dtHdr.Rows(0).Item("IDimn")), "'", "''") & "', " & _
                    " IPQty = " & dtHdr.Rows(0).Item("IPQty") & ", " & _
                    " IPCBM = " & dtHdr.Rows(0).Item("IPCBM") & ", " & _
                    " IPWt = " & dtHdr.Rows(0).Item("IPWt") & ", " & _
                    " IDescr = '" & Replace(Trim(dtHdr.Rows(0).Item("IDescr")), "'", "''") & "', " & _
                    " IPDescr = '" & Replace(Trim(dtHdr.Rows(0).Item("IPDescr")), "'", "''") & "', " & _
                    " IPDimn = '" & Replace(Trim(dtHdr.Rows(0).Item("IPDimn")), "'", "''") & "', " & _
                    " IPMargin = '" & Replace(Trim(dtHdr.Rows(0).Item("IPMargin")), "'", "''") & "', " & _
                    " IPNo = '" & Replace(Trim(dtHdr.Rows(0).Item("IPNo")), "'", "''") & "', " & _
                    " InnerBarcode = '" & Replace(Trim(dtHdr.Rows(0).Item("InnerBarcode")), "'", "''") & "', " & _
                    " InnerBarcodeValue = '" & Replace(Trim(dtHdr.Rows(0).Item("InnerBarcodeValue")), "'", "''") & "', " & _
                    " OPQty = " & dtHdr.Rows(0).Item("OPQty") & ", " & _
                    " OPCBM = " & dtHdr.Rows(0).Item("OPCBM") & ", " & _
                    " OPWt = " & dtHdr.Rows(0).Item("OPWt") & ", " & _
                    " OPDescr = '" & Replace(Trim(dtHdr.Rows(0).Item("OPDescr")), "'", "''") & "', " & _
                    " OPMargin = '" & Replace(Trim(dtHdr.Rows(0).Item("OPMargin")), "'", "''") & "', " & _
                    " MstPackBarcode = '" & Replace(Trim(dtHdr.Rows(0).Item("MstPackBarcode")), "'", "''") & "', " & _
                    " MstPackBarcodeValue = '" & Replace(Trim(dtHdr.Rows(0).Item("MstPackBarcodeValue")), "'", "''") & "', " & _
                    " MPType = " & IIf(Trim(dtHdr.Rows(0).Item("MPType")) = "", "Null", "'" & dtHdr.Rows(0).Item("MPType") & "'") & ", " & _
                    " PalletQty = " & dtHdr.Rows(0).Item("PalletQty") & ", " & _
                    " PalletCBM = " & dtHdr.Rows(0).Item("PalletCBM") & ", " & _
                    " PalletWt = " & dtHdr.Rows(0).Item("PalletWt") & ", " & _
                    " PalletDescr = '" & Replace(Trim(dtHdr.Rows(0).Item("PalletDescr")), "'", "''") & "', " & _
                    " PalletDimn = '" & Replace(Trim(dtHdr.Rows(0).Item("PalletDimn")), "'", "''") & "', " & _
                    " PalletBarcode = '" & Replace(Trim(dtHdr.Rows(0).Item("PalletBarcode")), "'", "''") & "', " & _
                    " PalletBarcodeValue = '" & Replace(Trim(dtHdr.Rows(0).Item("PalletBarcodeValue")), "'", "''") & "', " & _
                    " Min_20Ft= " & IIf(Trim(dtHdr.Rows(0).Item("Min_20Ft")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("Min_20Ft")) & "'") & ",  " & _
                    " Max_20Ft= " & IIf(Trim(dtHdr.Rows(0).Item("Max_20Ft")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("Max_20Ft")) & "'") & ",  " & _
                    " Min_40Ft= " & IIf(Trim(dtHdr.Rows(0).Item("Min_40Ft")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("Min_40Ft")) & "'") & ",  " & _
                    " Max_40Ft= " & IIf(Trim(dtHdr.Rows(0).Item("Max_40Ft")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("Max_40Ft")) & "'") & ",  " & _
                    " Min_40Ft_HC= " & IIf(Trim(dtHdr.Rows(0).Item("Min_40Ft_HC")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("Min_40Ft_HC")) & "'") & ",  " & _
                    " Max_40Ft_HC= " & IIf(Trim(dtHdr.Rows(0).Item("Max_40Ft_HC")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("Max_40Ft_HC")) & "'") & ",  " & _
                    " CbmBlnc_20= " & IIf(Trim(dtHdr.Rows(0).Item("CbmBlnc_20")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("CbmBlnc_20")) & "'") & ",  " & _
                    " CbmBlnc_40= " & IIf(Trim(dtHdr.Rows(0).Item("CbmBlnc_40")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("CbmBlnc_40")) & "'") & ",  "

            '----------------------------------------------------------------------------------------
            If Trim(strSubQry) <> "" Then
                strQry = " Update Itemmst set " & strSubQry & " " & _
                    " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                    " Where pRowID =  '" & Trim(dtHdr.Rows(0).Item("ItemID")) & "'"
                If CommonFxn.ExecuteQuery(strQry, Trim(dtHdr.Rows(0).Item("ItemID")), "Updation", "Itemmst") < 0 Then
                    ErrorCode2Msg("Could not Update Item Header Information !!")
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Exit Sub
                End If
            End If
            CommonFxn.ExecuteQuery("Commit Tran")
        End Sub
#End Region


#Region " Costsheet "

#Region " Load "
        Private Sub LoadSampleCostsheet()
            If Trim(strpRowID) = "" Then Exit Sub

            Dim strSQL As String

            ' ---- Check if vendor's Overhead defined --------------
            blnVendorsOverhead = Val(FrontObject.RetrieveInfo("GenMst", "GenID = '125' and recEnable=1", "Count(*)")) > 0
            ' ------------------------------------------------------

            ' == Build Query ============================================================================================
            ' ---- Load Costsheet of Material -----------------------------------------------------
            strSQL = " Select cs.pRowID As CSRowID, cs.ComponentType, cs.SeqNo, cs.Rate, cs.BaseConsumption, " & _
                " cs.WastePage, cs.Consumption, cs.numVal1, cs.numVal2, cs.numVal3, " & _
                " cs.ComponentValue, cs.ComponentValueModified, cs.ComponentFormula, cs.AddOnInfo, " & _
                " ISNULL(cs.MaterialID,'') As ComponentID, ISNULL(mm.ItemDescr,'') as ComponentDescr, " & _
                " ISNULL(Convert(int,mm.ItemTypeID),0) As ItemTypeID, ISNULL(mm.ItemNo,'') as ItemNo, " & _
                " ISNULL(mm.CategoryID,'') As CategoryID, ISNULL(catg.CategoryName,'') as CategoryDs, " & _
                " ISNULL(gdCatg.numVal1,0) As IsColor, ISNULL(gdCatg.numVal2,0) as IsSize, " & _
                " " & _
                " Convert(varchar(max),dbo.GetSampleCostsheetColorSizeDetailsString(cs.pRowID)) As ColorSizeDetails, " & _
                " " & _
                " ISNULL(cs.ColorID,'') As ColorID, ISNULL(gdColor.MainDescr,'') as ColorDs, cs.MaterialWidth, " & _
                " ISNULL(cs.PackType, -1) As PackType, ISNULL(mm.PurchUnitID,'') As UnitID, " & _
                " UnitDs = (Case When lTrim(rTrim(ISNULL(gdUnit.Abbrv,''))) <> '' Then lTrim(rTrim(ISNULL(gdUnit.Abbrv,''))) Else lTrim(rTrim(ISNULL(gdUnit.MainDescr,''))) End), " & _
                " ISNULL(cs.CalFormulaID, ISNULL(mm.CalFormulaID,'')) As CalFormulaID," & _
                " CalFormulaDs = (CASE WHEN LTRIM(RTRIM(ISNULL(sysCal.SubDescr,''))) <> '' Then LTRIM(RTRIM(ISNULL(sysCal.SubDescr,''))) ELSE LTRIM(RTRIM(ISNULL(sysCal.MainDescr,''))) End), " & _
                " ISNULL(cs.CalFormulaL, 0) As CalFormulaL, ISNULL(cs.CalFormulaW, 0) As CalFormulaW, ISNULL(cs.CalFormulaH, 0) As CalFormulaH, ISNULL(cs.CalFormulaNo, 0) As CalFormulaNo, " & _
                " cs.Weight, 0 as recDirty, 1 As IsIncluded " & _
                " From SampleCostSheet cs " & _
                " Inner Join vwMaterialMst mm On mm.pRowID = cs.MaterialID " & _
                " Inner Join CategoryMst catg On catg.CategoryID = mm.CategoryID " & _
                " LEFT JOIN sysData22 sysCal On sysCal.GenID = '04' AND sysCal.MainID = '00'  " & _
                "              AND sysCal.SubID = ISNULL(cs.CalFormulaID, mm.CalFormulaID) " & _
                " LEFT JOIN GenMst gdCatg On gdCatg.pGenRowID = catg.CategoryID " & _
                " LEFT JOIN GenMst gdColor On gdColor.pGenRowID = cs.ColorID " & _
                " LEFT JOIN GenMst gdUnit On gdUnit.pGenRowID = mm.PurchUnitID " & _
                " Where cs.SRID = '" & Trim(strpRowID) & "' And cs.ComponentType = 1 "
            ' -------------------------------------------------------------------------------------

            ' ---- Production Activity and Overheads (Vendor's & Export's) ------------------------
            strSQL &= " UNION " & _
                " Select cs.pRowID As CSRowID, cs.ComponentType, cs.SeqNo, cs.Rate, cs.BaseConsumption, " & _
                " cs.WastePage, cs.Consumption, cs.numVal1, cs.numVal2, cs.numVal3, " & _
                " cs.ComponentValue, cs.ComponentValueModified, cs.ComponentFormula, cs.AddOnInfo, " & _
                " ISNULL(cs.ComponentID,'') As ComponentID, ISNULL(gdParam.MainDescr,'') as ComponentDescr, " & _
                " 0 As ItemTypeID, '' as ItemNo, '' As CategoryID, '' as CategoryDs, 0 As IsColor, 0 as IsSize, " & _
                " " & _
                " Convert(varchar(max),'') As ColorSizeDetails, " & _
                " " & _
                " ISNULL(cs.ColorID,'') As ColorID, '' as ColorDs, cs.MaterialWidth, -1 As PackType, '' As UnitID, '' As UnitDs, " & _
                " '' As CalFormulaID, '' As CalFormulaDs, 0 As CalFormulaL, 0 As CalFormulaW, 0 As CalFormulaH, 0 As CalFormulaNo, " & _
                " 0 As Weight, 0 as recDirty, 1 As IsIncluded " & _
                " From SampleCostSheet cs " & _
                " Inner Join GenMst gdParam On gdParam.pGenRowID = cs.ComponentID " & _
                " Where cs.SRID = '" & Trim(strpRowID) & "' And cs.ComponentType in (2, 8, 9) "
            ' -------------------------------------------------------------------------------------

            ' ---- Production Activity as per Selected Production Route ---------------------------
            If blnEditCostsheet And Trim(dtHdr.Rows(0).Item("TnAID")) <> "" Then
                strSQL &= " UNION " & _
                    " Select '' As CSRowID, 2 As ComponentType, TnI.SeqNo As SeqNo, " & _
                    " 0 As Rate, 0 As BaseConsumption, 0 As WastePage, 0 As Consumption, 0 As numVal1, 0 As numVal2, 0 As numVal3, " & _
                    " 0 As ComponentValue, 0 As ComponentValueModified, 0 As ComponentFormula, '' As AddOnInfo, " & _
                    " gdParam.pGenRowID As ComponentID, gdParam.MainDescr As ComponentDescr, " & _
                    " 0 As ItemTypeID, '' as ItemNo, '' As CategoryID, '' As CategoryDs, 0 As IsColor, 0 as IsSize, " & _
                    " " & _
                    " Convert(varchar(max),'') As ColorSizeDetails, " & _
                    " " & _
                    " '' As ColorID, '' as ColorDs, 0 As MaterialWidth, -1 As PackType, '' As UnitID, '' As UnitDs, " & _
                    " '' As CalFormulaID, '' As CalFormulaDs, 0 As CalFormulaL, 0 As CalFormulaW, 0 As CalFormulaH, 0 As CalFormulaNo, " & _
                    " 0 As Weight, 0 as recDirty, 0 As IsIncluded " & _
                    " From TnAInspecRoute TnI " & _
                    " Inner Join GenMst gdParam on gdParam.GenID = '045' And gdParam.pGenRowID = TnI.ActivityID And gdParam.numVal3 = 3 " & _
                    " Where TnI.TnAHdrID = '" & Trim(dtHdr.Rows(0).Item("TnaID")) & "' " & _
                    "       And TnI.ActivityID not in (Select cs.ComponentID From SampleCostSheet cs " & _
                    "                                       Where cs.SRID = '" & Trim(strpRowID) & "' And cs.ComponentType = 2 " & _
                    "                                           And cs.ComponentID = TnI.ActivityID ) "
            End If
            ' -------------------------------------------------------------------------------------

            ' ---- default overheads - yet not selected -------------------------------------------
            If blnEditCostsheet Then
                strSQL &= " union " & _
                    " select '' as csrowid, componenttype = (case when gdparam.genid = '125' then 8 else 9 end), " & _
                    " gdparam.numval4 as seqno, gdparam.numval2 as rate, 0 as baseconsumption, " & _
                    " 0 as wastepage, 0 as consumption, 0 as numval1, 0 as numval2, 0 as numval3, " & _
                    " gdparam.numval2 as componentvalue, 0 as componentvaluemodified, " & _
                    " gdparam.numval1 as componentformula, '' as addoninfo, " & _
                    " gdparam.pgenrowid as componentid, gdparam.maindescr as componentdescr, " & _
                    " 0 as itemtypeid, '' as itemno, '' as categoryid, '' as categoryds, 0 as iscolor, 0 as issize, " & _
                    " " & _
                    " convert(varchar(max),'') as colorsizedetails, " & _
                    " " & _
                    " '' as colorid, '' as colords, 0 as materialwidth,  -1 As PackType, '' as unitid, '' as unitds, " & _
                    " '' as calformulaid, '' as calformulads, 0 as calformulal, 0 as calformulaw, 0 as calformulah, 0 as calformulano, " & _
                    " 0 As Weight, 0 as recdirty, 0 as isincluded " & _
                    " from genmst gdparam " & _
                    " where gdparam.genid in ('120', '125') and gdparam.numval3 = 1 " & _
                    "       and gdparam.pgenrowid not in (select cs.componentid from samplecostsheet cs " & _
                    "                                       where cs.srid = '" & Trim(strpRowID) & "' " & _
                    "                                           and cs.componenttype = (case when gdparam.genid = '125' then 8 else 9 end) " & _
                    "                                           and cs.componentid = gdparam.pgenrowid ) "
            End If

            ' -------------------------------------------------------------------------------------
            strSQL &= " Order by ComponentType, ItemTypeID, SeqNo, CSRowID "

            ds = CommonFxn.GetData(strSQL)
            dtCostsheet = ds.Tables(0)
            ' ===========================================================================================================

        End Sub

        Private Sub LoadSampleSellingPrice()
            If Trim(strpRowID) = "" Then Exit Sub

            Dim strSQL As String
            strSQL = "SELECT pRowID, LocID, SRID, PaymentTermID, PriceTermID, CurrencyID, ConvertionRate, MinOrderQty, Price, ComputedPrice, " & _
                " Remarks, ComponentValueModified, Computable, 1 As IsIncluded , recDirty, recEnable " & _
                " FROM SampleSellingPrice " & _
                " WHERE SRID = '" & Trim(strpRowID) & "'"

            ds = CommonFxn.GetData(strSQL)
            dtSampleSellingPrice = ds.Tables(0)
        End Sub
#End Region

#Region " Display "
        Public Sub DisplaySampleCostSheet()
            If Trim(strpRowID) = "" Or Not blnViewCostsheet Then Exit Sub
            ' Exit Sub
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "SampleCostsheet")
            '================= Sample Costsheet Table ===================================================
            Response.Write("<table name='exHdrSampleCostsheet' id='exHdrSampleCostsheet' " _
                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")

            Response.Write("<tr class='silver' height='24'>")

            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "SampleCostsheet" & Chr(34) & ", true)' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgSampleCostsheet' id='exImgSampleCostsheet' />")
            Response.Write("</td>")

            Response.Write("<td nowrap align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='SampleCostsheet' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "SampleCostsheet" & Chr(34) & ", true)'>")
            Response.Write("Sample Costsheet")
            Response.Write("</a></td>")

            Response.Write("<td name='exSampleCostsheetNot' id='exSampleCostsheetNot' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "", "none") & "' " _
                & " nowrap width='1%' align='center' valign='middle' class='BorderTopSilver'>")
            Response.Write("<input type='text' name='txtCSPricePerUnit2' id='txtCSPricePerUnit2' readonly " _
                & " value='" & Format(dtHdr.Rows(0).Item("Cost1") + dtHdr.Rows(0).Item("Cost2") + dtHdr.Rows(0).Item("Cost8") + dtHdr.Rows(0).Item("Cost9"), "0.00") & "' class='InputBorder questext2 Bold' " _
                & " style='width:80px; background-Color: transparent; Text-Align:Right; Color:Red' />")
            Response.Write("</td>")

            Response.Write("<td name='exSampleCostsheet' id='exSampleCostsheet' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " nowrap width='1%' align='right' valign='middle' class='BorderTopSilver'>&nbsp;")
            If (blnEdit And Val(dtHdr.Rows(0).Item("Status"))) = 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='callSubmit(0)'/>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='javascript:CopySheet(0);'>From Same Item</a>&nbsp;")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='javascript:CopySheet(1);'>From Any Item</a>&nbsp;")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='javascript:CopySheet(2);'>From Any Sample</a>&nbsp;")

            'Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='javascript:AddFromItem(" & Chr(34) & Trim(dtHdr.Rows(0).Item("ItemID")) & "|" & Chr(34) & ")'>From Same Item</a>&nbsp;")
            'Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='javascript:jsCallMasterForm(" & Chr(34) & "POADDENTRY" & Chr(34) & "," & Chr(34) & Trim(strpRowID) & Chr(34) & "," & _
            '               Chr(34) & Trim(dtHdr.Rows(0).Item("CustomerID")) & Chr(34) & "," & Chr(34) & Trim(dtHdr.Rows(0).Item("VendorID")) & Chr(34) & "," & Chr(34) & intMode & Chr(34) & "," & _
            '               Chr(34) & Trim(strOptionID) & Chr(34) & "," & Chr(34) & Chr(34) & ")'>From Any Item</a>&nbsp;")
            'Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='javascript:jsCallMasterForm(" & Chr(34) & "SRADDENTRY" & Chr(34) & "," & Chr(34) & Trim(strpRowID) & Chr(34) & "," & _
            '               Chr(34) & Trim(dtHdr.Rows(0).Item("CustomerID")) & Chr(34) & "," & Chr(34) & Trim(dtHdr.Rows(0).Item("VendorID")) & Chr(34) & "," & Chr(34) & intMode & Chr(34) & "," & _
            '               Chr(34) & Trim(strOptionID) & Chr(34) & "," & Chr(34) & "ItemID=" & dtHdr.Rows(0)("ItemID") & "&IdField=hdSetSampleIDs&TextField=hdSetSample&TextAlso=T&FieldIndex=-1" & _
            '               Chr(34) & ")'>From Any Sample</a>&nbsp;")

            Response.Write("</td>")

            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver BorderLeftWhite BorderRightSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")

            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "SampleCostsheet" & Chr(34) & ",true)' " & _
                " nowrap align='right' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;")

            Response.Write("<input type='hidden' name='hdSampleCostSheet_Save' id='hdSampleCostSheet_Save' />")
            Response.Write("<input type='hidden' name='hdSampleCostSheet_AddRowID' id='hdSampleCostSheet_AddRowID' />")
            Response.Write("<input type='hidden' name='hdSampleCostSheet_AddRowDs' id='hdSampleCostSheet_AddRowDs' />")
            Response.Write("<input type='text' name='hdSampleCostSheet_AddRowDs_0' id='hdSampleCostSheet_AddRowDs_0' " _
                & " style='width: 0px; height: 0px' onfocus='SampleCostsheetMaterial_HelpSelected()' />")
            Response.Write("<input id='hdSetSample' style='width: 0px; height: 0px' onfocus='CallSampleDtlForm()' type='text' name='hdSetSample' />")
            Response.Write("<input type='hidden' name='hdSetSampleIDs' id='hdSetSampleIDs'/> ")

            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td colspan='6' width='100%' class='BorderLeftSilver '>")
            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")

            DisplaySampleCSGroupHeader("SampleCostsheetMaterial", "Materials", 1, CommonFxn.GetOption("301068000"))
            DisplaySampleCSGroupHeader("SampleCostsheetProduction", "Labour", 2, CommonFxn.GetOption("301085000", "045|"))
            DisplaySampleCSGroupFooter("Direct_Cost_Per_Unit", dtHdr.Rows(0).Item("Cost1") + dtHdr.Rows(0).Item("Cost2"))

            If blnVendorsOverhead Or CommonFxn.GetOption("301085000", "125|") Then
                DisplaySampleCSGroupHeader("SampleCostsheetVendorsOverhead", "Vendor's Overheads", 8, CommonFxn.GetOption("301085000", "125|"))
                DisplaySampleCSGroupFooter("Cost_Per_Unit", dtHdr.Rows(0).Item("Cost1") + dtHdr.Rows(0).Item("Cost2") + dtHdr.Rows(0).Item("Cost8"))
            End If

            DisplaySampleCSGroupHeader("SampleCostsheetExportsOverhead", "Exports' Overheads", 9, CommonFxn.GetOption("301085000", "120|"))

            '===========================Added By Vinay Kumar Rai=======================================
            DisplaySampleFreight("Freight_Total", dtHdr.Rows(0).Item("FreightAmt"), dtHdr.Rows(0).Item("OPWt"), dtHdr.Rows(0).Item("OPQty"))
            '==========================================================================================

            DisplaySampleCSGroupFooter("Price_Per_Unit", dtHdr.Rows(0).Item("Cost1") + dtHdr.Rows(0).Item("Cost2") + dtHdr.Rows(0).Item("Cost8") + dtHdr.Rows(0).Item("Cost9"))

            DisplaySampleCostsheetPriceQuotes()
            DisplayCostsheetSellingPrice("SellingPrice", "Selling Price")

            Response.Write("</table>")
            Response.Write("</td>")

            Response.Write("<tr name='exSampleCostsheet' id='exSampleCostsheet' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " nowrap width='1%' align='right' valign='middle' class='BorderTopSilver'>")

            Response.Write("<td colspan='6'noWrap width='2%' colspan='2' align='left' valign='middle' class='BorderRightSilver BorderLeftSilver BorderTop questext2'>")
            Response.Write("&nbsp;<input type='checkbox' name='chkUpdateItem' id='chkUpdateItem' value='1' " _
                & IIf(intMode <> 0, " ", " disabled ") & " />")
            Response.Write("&nbsp;<a class='questext' " & IIf(intMode <> 0, " href=javascript:SetCheckBoxByID(" & Chr(34) & "chkUpdateItem" & Chr(34) & "," & Chr(34) & "" & Chr(34) & "," & Chr(34) & "true" & Chr(34) & ") ", " disabled ") & ">Update Item Master Costsheet</a>&nbsp;")
            Response.Write("</td>")


            Response.Write("</tr>")

            Response.Write("</tr>")

            Response.Write("<tr><td colspan='7' class='FourPX BorderTopSilver'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '================= End - Sample Costsheet Table =============================================

        End Sub
        Public Sub DisplaySampleFreight(ByVal strTotalFieldName As String, ByVal dblFieldValue As Double, ByVal dblcbmValue As Double, ByVal dblQnty As Double)
            strTotalFieldName = Replace(strTotalFieldName, "_", " ")
            Response.Write("<tr class='lightsilver' id='exSampleCostsheet' name='exSampleCostsheet' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, IIf(blnRoolandplicy, "", "none"), "none") & "'>")
            Response.Write("<td width='2%' colspan='2' align='right' valign='top' class='BorderBottom'>&nbsp;</td>")
            Response.Write("<td colspan = '1' nowrap align='left' valign='middle' class='BorderBottom questext2 Bold'>")
            Response.Write("&nbsp;" & strTotalFieldName & "&nbsp;</td>")

            Response.Write("<td width='1%' align='right' valign='top' class='BorderBottom'>")
            Response.Write("<input type='text' name='txtCSAmt" & Trim(Replace(strTotalFieldName, " ", "")) & "' id='txtCSAmt" & Trim(Replace(strTotalFieldName, " ", "")) & "' " _
                & " readonly value='" & Format(dblFieldValue, "0.00") & "' class='InputNoBorder questext2' " _
                & " style='width:60px; background-color: transparent; text-align:right' />")
            Response.Write("<input type='hidden' id='hdCSAmt" & Trim(Replace(strTotalFieldName, " ", "")) & "' name='hdCSAmt" & Trim(Replace(strTotalFieldName, " ", "")) & "' value='" & Format(dblFieldValue, "0.00") & "' /> ")
            Response.Write("</td>")

            Dim totalFreight As Double = 0
            If dblQnty > 0 Then
                totalFreight = (dblcbmValue * dblFieldValue) / dblQnty
            End If


            Response.Write("<td width='1%' align='right' valign='top' class='BorderBottom'>")
            Response.Write("<input type='text' name='txtCS" & Trim(Replace(strTotalFieldName, " ", "")) & "' id='txtCS" & Trim(Replace(strTotalFieldName, " ", "")) & "' " _
                & " readonly value='" & Format(totalFreight, "0.00") & "' class='InputBorder questext2 Bold' " _
                & " style='width:60px; background-color: transparent; text-align:right' />")
            Response.Write("</td>")
            Response.Write("<td width='1%' colspan='2' class='BorderRightSilver BorderBottom'>&nbsp;</td>")
            Response.Write("</tr>")
        End Sub
        Public Sub DisplaySampleCSGroupFooter(ByVal strTotalFieldName As String, ByVal dblFieldValue As Double)
            strTotalFieldName = Replace(strTotalFieldName, "_", " ")
            Response.Write("<tr class='lightsilver' id='exSampleCostsheet' name='exSampleCostsheet' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td width='2%' colspan='2' align='right' valign='top' class='BorderBottom'>&nbsp;</td>")
            Response.Write("<td colspan = '2' nowrap align='left' valign='middle' class='BorderBottom questext2 Bold'>")
            Response.Write("&nbsp;" & strTotalFieldName & "&nbsp;</td>")

            Response.Write("<td width='1%' align='right' valign='top' class='BorderBottom'>")
            Response.Write("<input type='text' name='txtCS" & Trim(Replace(strTotalFieldName, " ", "")) & "' id='txtCS" & Trim(Replace(strTotalFieldName, " ", "")) & "' " _
                & " readonly value='" & Format(dblFieldValue, "0.00") & "' class='InputBorder questext2 Bold' " _
                & " style='width:60px; background-color: transparent; text-align:right' />")
            Response.Write("</td>")
            Response.Write("<td width='1%' colspan='2' class='BorderRightSilver BorderBottom'>&nbsp;</td>")
            Response.Write("</tr>")
        End Sub

        Public Sub DisplaySampleCSGroupHeader(ByVal strCSContentID As String, ByVal strCSContentDs As String, ByVal intCSComponentType As Int16, ByVal blnCanConfig As Boolean)
            Dim intCSShowNoShow As FrontCommon.FormContentShow
            Dim strFilterString, strValue, strValue2 As String
            Dim hasBreakup As Boolean
            Dim dblCSValue, dblTotalCSValue, dblCSPer As Double

            If intCSComponentType = 8 And Not blnVendorsOverhead And Not blnCanConfig Then Exit Sub
            ' ---- Initialize Variables -----------------------------------------------------------
            strFilterString = "ComponentType = " & intCSComponentType & ""
            Try
                dblCSValue = dtHdr.Rows(0).Item("Cost" & intCSComponentType)
                dblTotalCSValue = FrontObject.ComputeDataTable(dtCostsheet, "Sum(ComponentValue)", "")
                dblCSPer = dblCSValue * 100 / dblTotalCSValue
            Catch ex As Exception
                dblCSValue = FrontObject.ComputeDataTable(dtCostsheet, "Sum(ComponentValue)", strFilterString)
            End Try
            hasBreakup = intCSComponentType > 5 Or FrontObject.ComputeDataTable(dtCostsheet, "Sum(ComponentValue)", strFilterString) > 0 _
                 Or FrontObject.ComputeDataTable(dtCostsheet, "Sum(IsIncluded)", strFilterString) > 0 _
                Or dtCostsheet.Select(strFilterString & " And ComponentDescr <> ''").Length > 0

            If hasBreakup Then
                intCSShowNoShow = FrontObject.GetFormConfig(dtFormConfig, strCSContentID)
            Else : intCSShowNoShow = FrontCommon.FormContentShow.Collapse
            End If
            ' -------------------------------------------------------------------------------------

            '================= Content =================================================================
            Response.Write("<tr id='exSampleCostsheet' name='exSampleCostsheet' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td width='1%' align='right' valign='top' class='BorderTop'>&nbsp;</td>")

            Response.Write("<td nowrap width='1%' align='right' valign='top' class='BorderTop'>")
            Response.Write("<img style='cursor: pointer' " & _
                    " onclick='ShowCSTree(" & Chr(34) & strCSContentID & Chr(34) & ", " & intCSComponentType & ", true)' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intCSShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImg" & strCSContentID & "' id='exImg" & strCSContentID & "' />&nbsp;")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan = '2' align='left' valign='top' class='BorderTop'>")
            Response.Write("<a id='ancCaption" & strCSContentID & "' class='questions' " _
                & " style='Font-Weight:" & IIf(intCSShowNoShow = FrontCommon.FormContentShow.Expand, "Bold", "normal") & ";' " _
                & " href='javascript:ShowCSTree(" & Chr(34) & strCSContentID & Chr(34) & ", " & intCSComponentType & ", true)'>")
            Response.Write("" & strCSContentDs & "</a>")
            ' ---- Display Nested HTC ------------------------------
            Response.Write("<div id='ex" & strCSContentID & "' name='ex" & strCSContentID & "' " _
                & " style='display: " & IIf(intCSShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<br class='FourPX' />")
            Response.Write("<table id='" & strCSContentID & "_Table' name='" & strCSContentID & "_Table' " _
               & " cellspacing='0' cellpadding='2' width='100%' border='0' borderColor='silver'></table>")
            ' ------------------------------------------------------
            Response.Write("</div></td>")

            Response.Write("<td width='1%' align='right' valign='top' class='BorderTop'>")
            Response.Write("<input type='text' name='txtCSCost" & intCSComponentType & "' id='txtCSCost" & intCSComponentType & "' " _
                & " " & IIf(blnEditCostsheet And Not hasBreakup, " ", " readonly ") & " " _
                & " value='" & Format(dblCSValue, "0.00") & "' " _
                & " onblur='CalcSampleCSCost(" & intCSComponentType & ")' class='InputBorder questext2' " _
                & " style='width:60px; Text-Align:Right; " _
                & " Font-Weight:" & IIf(intCSShowNoShow = FrontCommon.FormContentShow.Expand, "Bold", "normal") & ";" _
                & " Color:" & IIf(hasBreakup, "", "") & ";' />")
            Response.Write("<input type='text' name='txtCSCostPer" & intCSComponentType & "' id='txtCSCostPer" & intCSComponentType & "' " _
               & " readonly value='" & Format(dblCSPer, "0.00") & "' " _
               & " style='width:40px; Text-Align:Right; " _
               & " Font-Weight:" & IIf(intCSShowNoShow = FrontCommon.FormContentShow.Expand, "normal", "normal") & ";" _
               & " Color:" & IIf(hasBreakup, "", "") & ";' />%")
            Response.Write("</td>")

            Response.Write("<td id='ex" & strCSContentID & "' name='" & strCSContentID & "' " _
                & " style='display: " & IIf(intCSShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' " _
                & " nowrap width='1%' align='right' valign='top' class='BorderTop'>")

            Response.Write("<input type='button' name='btn" & strCSContentID & "_AddRow' id='btn" & strCSContentID & "_AddRow' " _
                & "onclick=" & strCSContentID & "_HelpSelected() style='width:0px;height:0px;visibility:hidden' />")

            If blnEditCostsheet Then
                If intCSComponentType > 1 Then
                    strValue2 = IIf(intCSComponentType = 2, "numVal3=3", "")
                    strValue = IIf(intCSComponentType = 9, "861", IIf(intCSComponentType = 8, "862", IIf(intCSComponentType = 2, "228", "")))
                    strValue = "jsOpenHelp('" & strValue & "','hdSampleCostSheet_AddRowDs','hdSampleCostSheet_AddRowID','btn" & strCSContentID & "_AddRow','" & strValue2 & "',-1,1)"
                Else
                    strValue = "OpenMaterialHelp1('hdSampleCostSheet_AddRowID','hdSampleCostSheet_AddRowDs_0')"
                End If

                Response.Write("<img style='cursor: pointer' onclick=javascript:" & strValue & " " _
                    & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' " _
                    & " alt='Select " & Replace(strCSContentDs, "'", "&#39;") & "' name='imgHelp' />&nbsp;")

            Else : Response.Write("&nbsp;")
            End If
            If blnCanConfig And blnEditCostsheet Then
                strValue = IIf(intCSComponentType = 9, "120", IIf(intCSComponentType = 8, "125", IIf(intCSComponentType = 2, "045", "MATERIALNAV")))
                Response.Write("<img style='cursor: pointer' onclick='jsCallMasterForm(" & Chr(34) & strValue & Chr(34) & ", " & Chr(34) & Chr(34) & ")' " _
                    & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/icon_toolbox.gif' " _
                    & " alt='Configure " & Replace(strCSContentDs, "'", "&#39;") & "' name='imgHelp' />")
            Else : Response.Write("&nbsp;")
            End If
            Response.Write("</td>")

            Response.Write("<td id='ex" & strCSContentID & "Not' name='" & strCSContentID & "Not' " _
                & " style='display: " & IIf(intCSShowNoShow = FrontCommon.FormContentShow.Expand, "none", "") & "' " _
                & " nowrap width='1%' align='right' valign='top' class='BorderTop'>")
            Response.Write("&nbsp;</td>")

            Response.Write("<td width='1%' align='right' valign='top' class='BorderRightSilver BorderTop'>&nbsp;</td>")
            Response.Write("</tr>")
            '================= End - Material ==========================================================
        End Sub

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetSelectedMaterialString(ByVal str0MaterialID As String) As String
            Dim strSelStr, strMatQry As String
            Dim dsMat As DataSet

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            ' == Build Query ============================================================================================
            ' ---- Material Details --------------------------------
            strMatQry = " Select Rate = ISNULL((Select Top 1 rt.Rate From RateList rt Where rt.MaterialID = mm.pRowID Order by rt.EffectiveDate Desc),0), " & _
                " mm.ItemTypeID, mm.ItemNo, mm.ItemDescr, " & _
                " ISNULL(mm.CategoryID,'') As CategoryID, ISNULL(catg.CategoryName,'') as CategoryDs, " & _
                " ISNULL(gdCatg.numVal1,0) As IsColor, ISNULL(gdCatg.numVal2,0) as IsSize, " & _
                " ISNULL(mm.PurchUnitID,'') As UnitID, " & _
                " UnitDs = (Case When lTrim(rTrim(ISNULL(gdUnit.Abbrv,''))) <> '' Then lTrim(rTrim(ISNULL(gdUnit.Abbrv,''))) Else lTrim(rTrim(ISNULL(gdUnit.MainDescr,''))) End), " & _
                " ISNULL(mm.CalFormulaID,'') As CalFormulaID," & _
                " CalFormulaDs = (CASE WHEN LTRIM(RTRIM(ISNULL(sysCal.SubDescr,''))) <> '' Then LTRIM(RTRIM(ISNULL(sysCal.SubDescr,''))) ELSE LTRIM(RTRIM(ISNULL(sysCal.MainDescr,''))) End), " & _
                " 0 as recDirty " & _
                " From vwMaterialMst mm " & _
                " Inner Join CategoryMst catg On catg.CategoryID = mm.CategoryID " & _
                " Inner Join GenMst gdCatg On gdCatg.pGenRowID = catg.CategoryID " & _
                " LEFT JOIN sysData22 sysCal On sysCal.GenID = '04' AND sysCal.MainID = '00'  " & _
                "               AND sysCal.SubID = mm.CalFormulaID " & _
                " LEFT JOIN GenMst gdUnit On gdUnit.pGenRowID = mm.PurchUnitID " & _
                " Where mm.pRowID = '" & Trim(str0MaterialID) & "' "
            ' ------------------------------------------------------
            ' ---- Load Material Rate ------------------------------
            ' ------------------------------------------------------
            dsMat = CommonFxn.GetData(strMatQry)
            If dsMat.Tables(0).Rows.Count < 1 Then Return ""
            ' ===========================================================================================================

            strSelStr = ""
            strSelStr &= "|" & Format(dsMat.Tables(0).Rows(0).Item("Rate"), "0.00")                         ' Rate 1
            strSelStr &= "|1"                                                                               ' Consumption 2
            strSelStr &= "|" & Format(dsMat.Tables(0).Rows(0).Item("Rate"), "0.00")                         ' ComponentValue 3
            strSelStr &= "|0"                                                                               ' ComponentValueModified 4
            strSelStr &= "|0"                                                                               ' ComponentFormula 5
            strSelStr &= "|" & str0MaterialID                                                               ' ComponentID 6
            strSelStr &= "|" & Replace(Trim(dsMat.Tables(0).Rows(0).Item("ItemDescr")), "'", "&#39;")       ' ComponentDescr 7
            strSelStr &= "|" & dsMat.Tables(0).Rows(0).Item("ItemTypeID")                                   ' ItemTypeID 8
            strSelStr &= "|" & FrontObject.removeZeros(dsMat.Tables(0).Rows(0).Item("ItemNo"))              ' ItemNo 9
            strSelStr &= "|" & Trim(dsMat.Tables(0).Rows(0).Item("CategoryID"))                             ' CategoryID 10
            strSelStr &= "|" & Replace(Trim(dsMat.Tables(0).Rows(0).Item("CategoryDs")), "'", "&#39;")      ' CategoryDs 11
            strSelStr &= "|" & dsMat.Tables(0).Rows(0).Item("IsColor")                                      ' IsColor 12
            strSelStr &= "|" & dsMat.Tables(0).Rows(0).Item("IsSize")                                       ' IsSize 13
            strSelStr &= "|"                                                                                ' ColorID 14
            strSelStr &= "|"                                                                                ' ColorDs 15
            strSelStr &= "|0"                                                                               ' MaterialWidth 16
            strSelStr &= "|" & Trim(dsMat.Tables(0).Rows(0).Item("UnitID"))                                 ' UnitID 17
            strSelStr &= "|" & Replace(Trim(dsMat.Tables(0).Rows(0).Item("UnitDs")), "'", "&#39;")          ' UnitDs 18
            strSelStr &= "|" & Trim(dsMat.Tables(0).Rows(0).Item("CalFormulaID"))                           ' CalFormulaID 19
            strSelStr &= "|" & Replace(Trim(dsMat.Tables(0).Rows(0).Item("CalFormulaDs")), "'", "&#39;")    ' CalFormulaDs 20
            strSelStr &= "|0"                                                                               ' CalFormulaL 21
            strSelStr &= "|0"                                                                               ' CalFormulaW 22
            strSelStr &= "|0"                                                                               ' CalFormulaH 23
            strSelStr &= "|0"                                                                               ' CalFormulaNo 24
            strSelStr &= "|1"                                                                               ' IsIncluded 25
            Return strSelStr

        End Function

        Public Sub DisplaySampleCostsheetPriceQuotes()
            Response.Write("<tr id='exSampleCostsheet' name='exSampleCostsheet' " _
               & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")

            Response.Write("<td colspan='2' width='1%' align='right' valign='top'>&nbsp;</td>")
            Response.Write("<td nowrap align='left' valign='top'>")

            ' ------------------------------------------------------
            Response.Write("<div>")
            Response.Write("<table id='Sample_Terms_Table' name='Sample_Terms_Table' " _
               & " cellspacing='0' cellpadding='2' width='100%' border='0' borderColor='silver'>")

            Response.Write("<tr height='24px' id='exSampleCostsheet'>")
            Response.Write("<td nowrap align='left' valign='middle'>")
            Response.Write("&nbsp;<a href='javascript:CallForm(" & Chr(34) & "180" & Chr(34) & ", " & Chr(34) & Chr(34) & ")' class='AncHomePage'>Currency</a>:")
            Response.Write("</td>")

            Response.Write("<td align='left' valign='top'>")
            Response.Write(FrontObject.FillHTMLComboGenDef("cboCurrency_Sample", "180", dtHdr.Rows(0).Item("CurrencyID"), blnEditCostsheet, _
                                                           "SetValueByID(" & Chr(34) & cboCurrency.ClientID & Chr(34) & ", " & Chr(34) & "cboidx" & Chr(34) & ", " & _
                                                           "GetValueByID(" & Chr(34) & "cboCurrency_Sample" & Chr(34) & "," & Chr(34) & "cboidx" & Chr(34) & ")" & ")", "MainDescr + Case Abbrv When '' Then '' Else ' ('+ Abbrv +')' End", , _
                                                           "[not selected]", , "180px", "FONT-SIZE:x-small;", "questext2", "22px"))
            Response.Write("</td>")

            Response.Write("<td align='left' valign='middle'>")
            Response.Write("&nbsp;&nbsp;<a href='javascript:CallForm(" & Chr(34) & "165" & Chr(34) & ", " & Chr(34) & Chr(34) & ")' class='AncHomePage'>Price Term</a>:")
            Response.Write("</td>")

            Response.Write("<td align='left' valign='top'>")
            Response.Write(FrontObject.FillHTMLComboGenDef("cboPriceTerm_Sample", "165", dtHdr.Rows(0).Item("PriceTermID"), blnEditCostsheet, _
                                                           "SetValueByID(" & Chr(34) & cboPriceTerm.ClientID & Chr(34) & ", " & Chr(34) & "cboidx" & Chr(34) & ", " & _
                                                           "GetValueByID(" & Chr(34) & "cboPriceTerm_Sample" & Chr(34) & "," & Chr(34) & "cboidx" & Chr(34) & ")" & ")", "", , _
                                                           "[not selected]", , "180px", "FONT-SIZE:x-small;", "questext2", "22px"))
            Response.Write("</td>")

            Response.Write("<td align='left' valign='middle'>")
            Response.Write("&nbsp;&nbsp;<a href='javascript:CallForm(" & Chr(34) & "170" & Chr(34) & ", " & Chr(34) & Chr(34) & ")' class='AncHomePage'>Payment Term</a>:")
            Response.Write("</td>")

            Response.Write("<td align='left' valign='top'>")
            Response.Write(FrontObject.FillHTMLComboGenDef("cboPaymentTerm_Sample", "170", dtHdr.Rows(0).Item("PaymentTermID"), blnEditCostsheet, _
                                                           "SetValueByID(" & Chr(34) & cboPaymentTerm.ClientID & Chr(34) & ", " & Chr(34) & "cboidx" & Chr(34) & ", " & _
                                                           "GetValueByID(" & Chr(34) & "cboPaymentTerm_Sample" & Chr(34) & "," & Chr(34) & "cboidx" & Chr(34) & ")" & ")", "", , _
                                                           "[not selected]", , "180px", "FONT-SIZE:x-small;", "questext2", "22px"))
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")
            ' ------------------------------------------------------
            Response.Write("</div></td>")
            Response.Write("<td nowrap colspan='4' class='BorderRightSilver'></td>")

            Response.Write("</tr>")
            '================= End - Material ==========================================================
        End Sub

        Public Sub DisplayCostsheetSellingPrice(ByVal strCSContentID As String, ByVal strCSContentDs As String)
            Dim intCSShowNoShow As FrontCommon.FormContentShow
            intCSShowNoShow = FrontObject.GetFormConfig(dtFormConfig, strCSContentID)

            '================= Content =================================================================
            Response.Write("<tr id='exSampleCostsheet' name='exSampleCostsheet' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td width='1%' align='right' valign='top' class='BorderTop'>&nbsp;</td>")

            Response.Write("<td nowrap width='1%' align='right' valign='top' class='BorderTop'>")
            Response.Write("<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & strCSContentID & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intCSShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImg" & strCSContentID & "' id='exImg" & strCSContentID & "' />&nbsp;")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='4' align='left' valign='top' class='BorderTop'>")
            Response.Write("<a id='exancCaption" & strCSContentID & "' class='questions' " _
                & " style='Font-Weight:" & IIf(intCSShowNoShow = FrontCommon.FormContentShow.Expand, "Bold", "normal") & ";' " _
                & " href='javascript:ShowTree(" & Chr(34) & strCSContentID & Chr(34) & ")'>")
            Response.Write("" & strCSContentDs & "</a>")

            ' ---- Display Nested HTC ------------------------------
            Response.Write("<div id='ex" & strCSContentID & "' name='ex" & strCSContentID & "' " _
                & " style='display: " & IIf(intCSShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<br class='FourPX' />")
            Response.Write("<table id='" & strCSContentID & "_Table' name='" & strCSContentID & "_Table' " _
               & " cellspacing='0' cellpadding='2' width='100%' border='0' borderColor='silver'></table>")
            ' ------------------------------------------------------
            Response.Write("</div></td>")

            Response.Write("<td id='ex" & strCSContentID & "' name='" & strCSContentID & "' " _
                & " style='display: " & IIf(intCSShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' " _
                & " nowrap width='1%' align='right' valign='top' class='BorderTop BorderRightSilver'>")
            If blnEditCostsheet Then Response.Write("<a class='AncHomePage XXSmall' style='Font-Weight:Bold' href='javascript:SampleCostsheetSellingPrice_AddNewRow(" & Chr(34) & strpRowID & Chr(34) & ")'>ADD</a>")
            Response.Write("<input type='hidden' name='hdSellingPrice_Save' id='hdSellingPrice_Save' />")
            Response.Write("</td>")

            Response.Write("</tr>")
            '================= End - Material ==========================================================
        End Sub
#End Region

#Region " Script "
        Protected Function BuildClientSideScript_SampleCostSheet() As String
            If Trim(strpRowID) = "" Or Not blnViewCostsheet Then Return ""
            Dim strSomeScript As String

            strSomeScript = ""
            '' ---- Display Component List ------------------------------------------
            strSomeScript &= BuildClientSideScript_SampleCostSheet_Component("SampleCostsheetMaterial", 1) & vbNewLine
            strSomeScript &= BuildClientSideScript_SampleCostSheet_Component("SampleCostsheetProduction", 2) & vbNewLine
            strSomeScript &= BuildClientSideScript_SampleCostSheet_Component("SampleCostsheetVendorsOverhead", 8) & vbNewLine
            strSomeScript &= BuildClientSideScript_SampleCostSheet_Component("SampleCostsheetExportsOverhead", 9) & vbNewLine
            strSomeScript &= BuildClientSideScript_SampleCostsheetSellingPrice_Component("SampleCostsheetSellingPrice") & vbNewLine
            '' ----------------------------------------------------------------------

            '' ---- Save Sample Cost -------------------------------------------------
            strSomeScript &= "function SampleCostsheet_Save() {" & vbNewLine
            strSomeScript &= "   var strCS = '';" & vbNewLine
            strSomeScript &= "   _gsSomeError = 0;" & vbNewLine
            strSomeScript &= "   strCS1 = SampleCostsheetMaterial_Save();" & vbNewLine
            strSomeScript &= "   if(!IsBlank(strCS1)) strCS += ((strCS=='') ? '' : '~') + strCS1; " & vbNewLine & vbNewLine

            strSomeScript &= "   strCS1 = SampleCostsheetProduction_Save();" & vbNewLine
            strSomeScript &= "   if(!IsBlank(strCS1)) strCS += ((strCS=='') ? '' : '~') + strCS1; " & vbNewLine & vbNewLine

            strSomeScript &= "   strCS1 = SampleCostsheetVendorsOverhead_Save();" & vbNewLine
            strSomeScript &= "   if(!IsBlank(strCS1)) strCS += ((strCS=='') ? '' : '~') + strCS1; " & vbNewLine & vbNewLine

            strSomeScript &= "   strCS1 = SampleCostsheetExportsOverhead_Save();" & vbNewLine
            strSomeScript &= "   if(!IsBlank(strCS1)) strCS += ((strCS=='') ? '' : '~') + strCS1; " & vbNewLine & vbNewLine

            strSomeScript &= "   SetValueByID('hdSampleCostSheet_Save','',strCS); " & vbNewLine

            strSomeScript &= "  strCS = SampleCostsheetSellingPrice_Save(); " & vbNewLine

            strSomeScript &= "   if(_gsSomeError > 0) return false;" & vbNewLine & vbNewLine

            strSomeScript &= "   SetValueByID('hdSellingPrice_Save', '',strCS); " & vbNewLine

            strSomeScript &= "   return true;" & vbNewLine
            strSomeScript &= "}" & vbNewLine

            '' -----------------------------------------------------------------------

            strSomeScript &= "function CopySheet(jGenID) {" & vbNewLine
            strSomeScript &= "if(!ConfirmMessage('Are you sure to copy style costsheet ? ')) return;" & vbNewLine

            strSomeScript &= "switch (jGenID) { " & vbNewLine
            strSomeScript &= "case 0 : " & vbNewLine   '' Material Master
            strSomeScript &= "   javascript:AddFromItem(" & Chr(34) & Trim(dtHdr.Rows(0).Item("ItemID")) & "|" & Chr(34) & "); " & vbNewLine
            strSomeScript &= "   break;" & vbNewLine

            strSomeScript &= "case 1 : " & vbNewLine   '' Material Master
            strSomeScript &= "   javascript:jsCallMasterForm(" & Chr(34) & "POADDENTRY" & Chr(34) & "," & Chr(34) & Trim(strpRowID) & Chr(34) & "," & _
                           Chr(34) & Trim(dtHdr.Rows(0).Item("CustomerID")) & Chr(34) & "," & Chr(34) & Trim(dtHdr.Rows(0).Item("VendorID")) & Chr(34) & "," & Chr(34) & intMode & Chr(34) & "," & _
                           Chr(34) & Trim(strOptionID) & Chr(34) & "," & Chr(34) & Chr(34) & "); " & vbNewLine
            strSomeScript &= "   break;" & vbNewLine

            strSomeScript &= "case 2 : " & vbNewLine   '' Material Master
            strSomeScript &= "   javascript:jsCallMasterForm(" & Chr(34) & "SRADDENTRY" & Chr(34) & "," & Chr(34) & Trim(strpRowID) & Chr(34) & "," & _
                           Chr(34) & Trim(dtHdr.Rows(0).Item("CustomerID")) & Chr(34) & "," & Chr(34) & Trim(dtHdr.Rows(0).Item("VendorID")) & Chr(34) & "," & Chr(34) & intMode & Chr(34) & "," & _
                           Chr(34) & Trim(strOptionID) & Chr(34) & "," & Chr(34) & "ItemID=" & dtHdr.Rows(0)("ItemID") & "&IdField=hdSetSampleIDs&TextField=hdSetSample&TextAlso=T&FieldIndex=-1" & _
                           Chr(34) & ") " & vbNewLine
            strSomeScript &= "   break;" & vbNewLine

            '    default :
            '	            window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID="+jMainID+"&pRowID=&GenTypeID=05&OptionID=301085000","listCountry","toolbars=no, scrollbars, status=no, width=560, height=400");
            strSomeScript &= "   }" & vbNewLine
            strSomeScript &= "	return; " & vbNewLine
            strSomeScript &= "} " & vbNewLine


            '' ---- Calculate Sample Cost --------------------------------------------
            strSomeScript &= "function CalcSampleCSCost(sCSType) {" & vbNewLine
            strSomeScript &= "   var dblT=0;" & vbNewLine
            strSomeScript &= "   SetValueByID('txtCSCost'+ sCSType,'',getNumeric(GetValueByID('txtCSCost'+ sCSType)));" & vbNewLine
            strSomeScript &= "   dblT += getNumeric(GetValueByID('txtCSCost1'));" & vbNewLine
            strSomeScript &= "   dblT += getNumeric(GetValueByID('txtCSCost2'));" & vbNewLine
            strSomeScript &= "   SetValueByID('txtCSDirectCostPerUnit','',dblT);" & vbNewLine
            strSomeScript &= "   SampleCostsheetVendorsOverhead_CalcOverheadsComponentValue(0, 8, -1);" & vbNewLine
            strSomeScript &= "   SampleCostsheetSellingPrice_CalcPriceComponentValue(0, -1);" & vbNewLine

            strSomeScript &= "   SampleCostsheetSellingPrice_CalcComputedPrice();" & vbNewLine
            strSomeScript &= "  CalcFreight();" & vbNewLine
            strSomeScript &= "} " & vbNewLine
            '' ----------------------------------------------------------------------

            '==============Added by Vinay Rai To calculate freight
            strSomeScript &= "function CalcFreight() {" & vbNewLine
            If blnRoolandplicy Then
                strSomeScript &= "    var Amount=0,TotalAmt=0,Cbm =0,Qnty=0, CS1=0, CS2=0 ; " & vbNewLine
                strSomeScript &= "   Amount = GetValueByID('hdCSAmtFreightTotal'); " & vbNewLine
                strSomeScript &= "   Cbm = GetValueByID('txtOCBM'); " & vbNewLine
                strSomeScript &= "   Qnty=GetValueByID('txtOQty'); " & vbNewLine
                strSomeScript &= "    if (Qnty > 0){ TotalAmt = (Amount*Cbm)/Qnty; } " & vbNewLine
                strSomeScript &= "  SetValueByID('txtCSFreightTotal', '', TotalAmt); " & vbNewLine
                strSomeScript &= "   CS1 =parseFloat(GetValueByID('txtCSCost9'));  " & vbNewLine

                strSomeScript &= "   CS2 =parseFloat(GetValueByID('txtCSCostPerUnit'));  " & vbNewLine
                strSomeScript &= "  TotalAmt = parseFloat(TotalAmt) + CS1 + CS2 ; " & vbNewLine
                strSomeScript &= "  SetValueByID('txtCSPricePerUnit', '', TotalAmt); " & vbNewLine
            End If

            strSomeScript &= "} " & vbNewLine



            '' ---- Calculate Sample Cost --------------------------------------------
            strSomeScript &= "CalcSampleCSCost(1);" & vbNewLine
            strSomeScript &= "CalcSampleCSCost(2);" & vbNewLine



            Return strSomeScript
        End Function
        Protected Function BuildClientSideScript_SampleCostSheet_Component(ByVal strCSID As String, ByVal intCSType As Int16) As String
            If Trim(strpRowID) = "" Or Not blnViewCostsheet Then Return ""
            Dim intCSLoop As Integer
            Dim sScript_CS As String
            Dim drCS() As DataRow
            Dim dblTotalCSValue, dblCSPer As Double

            dblTotalCSValue = FrontObject.ComputeDataTable(dtCostsheet, "Sum(ComponentValue)", "ComponentType = " & intCSType)
            sScript_CS = "// -------- " & strCSID & " --------------------------------" & vbNewLine
            '' ---------- Initialize Grid ------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude(strCSID & "JS", "Scripts/" & strCSID & ".js")
            sScript_CS &= strCSID & "_setVars(" & IIf(blnEditCostsheet, 2, 0) & "," & CommonFxn.User.ScreenType & "," _
                & "" & Format(intCSType, "0") & "," & Format(IsBOMColorSizeApplicability, "0") & "," & Chr(34) & Trim(strOptionID) & Chr(34) & ", " & intPackCalculation & IIf(Format(intCSType, "0") = 1, "," & Chr(34) & Trim(dtHdr.Rows(0).Item("PBaseMaterial")) & Chr(34), "") & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Display Rows ---------------------------------------------------------------------
            drCS = dtCostsheet.Select("ComponentType = " & intCSType & "", "ItemTypeID, SeqNo")
            For intCSLoop = 0 To drCS.Length - 1
                dblCSPer = Convert.ToDouble(drCS(intCSLoop).Item("ComponentValue")) * 100 / dblTotalCSValue
                sScript_CS &= strCSID & "_addItem( '" & Trim(drCS(intCSLoop).Item("CSRowID")) & "'," _
                    & "" & Format(drCS(intCSLoop).Item("SeqNo"), "0") & "," _
                    & "'" & Format(drCS(intCSLoop).Item("Rate"), "0.00") & "'," _
                    & "'" & Format(drCS(intCSLoop).Item("BaseConsumption"), "0.0000") & "'," _
                    & "'" & Format(drCS(intCSLoop).Item("WastePage"), "0.00") & "'," _
                    & "'" & Format(drCS(intCSLoop).Item("Consumption"), "0.0000") & "'," _
                    & "'" & Format(drCS(intCSLoop).Item("ComponentValue"), "0.00") & "'," _
                    & "" & Format(drCS(intCSLoop).Item("ComponentValueModified"), "0") & "," _
                    & "" & Format(drCS(intCSLoop).Item("ComponentFormula"), "0") & "," _
                    & "'" & Trim(drCS(intCSLoop).Item("ComponentID")) & "'," _
                    & "'" & Replace(Trim(drCS(intCSLoop).Item("ComponentDescr")), "'", "&#39;") & "'," _
                    & "'" & Format(drCS(intCSLoop).Item("ItemTypeID"), "00") & "'," _
                    & "'" & FrontObject.removeZeros(drCS(intCSLoop).Item("ItemNo")) & "'," _
                    & "'" & Trim(drCS(intCSLoop).Item("CategoryID")) & "'," _
                    & "'" & Replace(Trim(drCS(intCSLoop).Item("CategoryDs")), "'", "&#39;") & "'," _
                    & "" & Format(drCS(intCSLoop).Item("IsColor"), "0") & "," _
                    & "" & Format(drCS(intCSLoop).Item("IsSize"), "0") & "," _
                    & "'" & Trim(drCS(intCSLoop).Item("ColorID")) & "'," _
                    & "'" & Replace(Trim(drCS(intCSLoop).Item("ColorDs")), "'", "&#39;") & "'," _
                    & "'" & Format(drCS(intCSLoop).Item("MaterialWidth"), "0.00") & "'," _
                    & "'" & Trim(drCS(intCSLoop).Item("UnitID")) & "'," _
                    & "'" & Replace(Trim(drCS(intCSLoop).Item("UnitDs")), "'", "&#39;") & "'," _
                    & "" & Format(drCS(intCSLoop).Item("PackType"), "0") & "," _
                    & "'" & Trim(drCS(intCSLoop).Item("CalFormulaID")) & "'," _
                    & "'" & Replace(Trim(drCS(intCSLoop).Item("CalFormulaDs")), "'", "&#39;") & "'," _
                    & "" & Format(drCS(intCSLoop).Item("CalFormulaL"), "0.0000") & "," _
                    & "" & Format(drCS(intCSLoop).Item("CalFormulaW"), "0.0000") & "," _
                    & "" & Format(drCS(intCSLoop).Item("CalFormulaH"), "0.0000") & "," _
                    & "" & Format(drCS(intCSLoop).Item("CalFormulaNo"), "0.0000") & "," _
                    & "" & Format(drCS(intCSLoop).Item("IsIncluded"), "0") & "," _
                    & "'" & Replace(Trim(drCS(intCSLoop).Item("AddOnInfo")), "'", "&#39;") & "'," _
                    & "" & Format(drCS(intCSLoop).Item("numVal1"), "0") & "," _
                    & "" & Format(drCS(intCSLoop).Item("numVal2"), "0") & "," _
                    & "" & Format(drCS(intCSLoop).Item("numVal3"), "0") & "," _
                    & "'" & Replace(Trim(drCS(intCSLoop).Item("ColorSizeDetails")), "'", "&#39;") & "'," _
                    & "'" & Format(drCS(intCSLoop).Item("Weight"), "0.000") & "'," _
                    & "'" & Format(dblCSPer, "0.00") & "'" _
                    & ");" & vbNewLine
            Next
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Add / Update Base Material -------------------------------------------------------
            If intCSType < 2 Then sScript_CS &= "SampleCostsheetMaterial_UpdateSampleCostsheetMaterial();" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Set Index ------------------------------------------------------------------------
            sScript_CS &= strCSID & "_SetIndex(" & strCSID & "_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------
            sScript_CS &= "// ---------------------------------------------------------" & vbNewLine

            Return sScript_CS
        End Function

        Private Function BuildComboString(ByVal strGenID As String, Optional ByVal strSelect As String = "", Optional ByVal strWhere As String = "", Optional ByVal strNoneItem As String = "", Optional ByVal strOrderBy As String = "") As String
            Dim strQry, strCombo As String
            Dim ds As DataSet

            strQry = " Select " & IIf(Trim(strSelect) = "", "MainDescr", strSelect) & " As MainDescr, pGenRowID, 1 as recType " & _
                 " From GenMst Where GenID = '" & strGenID & "' And recEnable = 1 "
            If Trim(strWhere) <> "" Then strQry &= " And " & strWhere & " "

            If Trim(strNoneItem) <> "" Then
                strQry &= "             UNION           " & _
                    " Select '" & Trim(strNoneItem) & "' As MainDescr, '' As pGenRowID, 0 as recType "
            End If

            strQry &= " Order By recType, " & IIf(Trim(strOrderBy) = "", "MainDescr", Trim(strOrderBy)) & " "

            ds = CommonFxn.GetData(strQry)
            strCombo = ""

            For intLoop As Integer = 0 To ds.Tables(0).Rows.Count - 1
                strCombo &= IIf(strCombo <> "", "|", "") & ds.Tables(0).Rows(intLoop)("MainDescr") & "~" & ds.Tables(0).Rows(intLoop)("pGenRowID")
            Next

            Return strCombo
        End Function

        Protected Function BuildClientSideScript_SampleCostsheetSellingPrice_Component(ByVal strCSID As String) As String
            If Trim(strpRowID) = "" Or Not blnViewCostsheet Then Return ""
            Dim intCSLoop As Integer
            Dim sScript_CS, sSampleCurrency, sSamplePriceTerm, sSamplePaymentTerm As String
            Dim drCS() As DataRow

            sScript_CS = "// -------- " & strCSID & " --------------------------------" & vbNewLine

            ''Response.Write(FrontObject.BuildHTMLCombo(strValue, "cboPrintFormat", IIf(Trim(dtHdr.Rows(0).Item("VendorAcceptancePrintFormate")) = "", intInspectionPrintFormat, Trim(dtHdr.Rows(0).Item("VendorAcceptancePrintFormate"))), "", 0, True, , , , 0))

            sSampleCurrency = BuildComboString("180", "MainDescr + Case Abbrv When '' Then '' Else ' ('+ Abbrv +')' End", "", "[not selected]", "")
            sSamplePriceTerm = BuildComboString("165", "", "", "[not selected]", "")
            sSamplePaymentTerm = BuildComboString("170", "", "", "[not selected]", "")

            '' ---------- Initialize Grid ------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude(strCSID & "JS", "Scripts/" & strCSID & ".js")
            sScript_CS &= "SampleCostsheetSellingPrice_setVars(" & IIf(blnEditCostsheet, 2, 0) & "," & CommonFxn.User.ScreenType & "," _
                & Chr(34) & Trim(strOptionID) & Chr(34) & ", " _
                & Chr(34) & Trim(FrontObject.FixJSText(sSampleCurrency)) & Chr(34) & ", " & Chr(34) & Trim(FrontObject.FixJSText(sSamplePriceTerm)) & Chr(34) & "," _
                & Chr(34) & Trim(FrontObject.FixJSText(sSamplePaymentTerm)) & Chr(34) & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Display Rows ---------------------------------------------------------------------
            For intCSLoop = 0 To dtSampleSellingPrice.Rows.Count - 1
                sScript_CS &= "SampleCostsheetSellingPrice_addItem( '" & Trim(dtSampleSellingPrice.Rows(intCSLoop).Item("pRowID")) & "'," _
                    & "'" & Trim(dtSampleSellingPrice.Rows(intCSLoop).Item("SRID")) & "'," _
                    & "'" & Trim(dtSampleSellingPrice.Rows(intCSLoop).Item("PaymentTermID")) & "'," _
                    & "'" & Trim(dtSampleSellingPrice.Rows(intCSLoop).Item("PriceTermID")) & "'," _
                    & "'" & Trim(dtSampleSellingPrice.Rows(intCSLoop).Item("CurrencyID")) & "'," _
                    & "'" & Format(dtSampleSellingPrice.Rows(intCSLoop).Item("ConvertionRate"), "0.000") & "'," _
                    & "'" & Format(dtSampleSellingPrice.Rows(intCSLoop).Item("MinOrderQty"), "0.000") & "'," _
                    & "'" & Format(dtSampleSellingPrice.Rows(intCSLoop).Item("Price"), "0.00") & "'," _
                    & "" & Format(dtSampleSellingPrice.Rows(intCSLoop).Item("ComputedPrice"), "0.00") & "," _
                    & "'" & Trim(FrontObject.FixJSText(dtSampleSellingPrice.Rows(intCSLoop).Item("Remarks"))) & "'," _
                    & "'" & Trim(dtSampleSellingPrice.Rows(intCSLoop).Item("IsIncluded")) & "', " _
                    & "'" & Val(dtSampleSellingPrice.Rows(intCSLoop).Item("ComponentValueModified")) & "'," _
                    & "'" & Val(dtSampleSellingPrice.Rows(intCSLoop).Item("Computable")) & "'" _
                    & ");" & vbNewLine
            Next
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Set Index ------------------------------------------------------------------------
            sScript_CS &= "SampleCostsheetSellingPrice_SetIndex(SampleCostsheetSellingPrice_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            sScript_CS &= "// ---------------------------------------------------------" & vbNewLine

            Return sScript_CS
        End Function
#End Region

#Region " Save "
        Private Function SaveSampleCostsheet() As Boolean
            Dim i As Integer
            Dim strQry, strItemCSRowID, strNewColorID As String

            strItemCSRowID = ""
            ' --- Save Sample Costsheet -----------------------------------
            If dtCostsheet Is Nothing Then Return True
            For i = 0 To dtCostsheet.Rows.Count - 1
                If Val(dtCostsheet.Rows(i).Item("ComponentType")) = 1 And Val(dtCostsheet.Rows(i).Item("IsColor")) > 0 _
                        And Trim(dtCostsheet.Rows(i).Item("ColorID")) = "" And Trim(dtCostsheet.Rows(i).Item("ColorDs")) <> "" Then
                    strNewColorID = ""
                    If Not FrontObject.SaveGenDef("010", "Color", Trim(dtCostsheet.Rows(i).Item("ColorDs")), strNewColorID) Then Return False
                    dtCostsheet.Rows(i).Item("ColorID") = strNewColorID
                End If

                If Trim(dtCostsheet.Rows(i).Item("CSRowID")) = "" Or intMode = 1 Then
                    If Val(dtCostsheet.Rows(i).Item("IsIncluded")) > 0 Then
                        strItemCSRowID = CommonFxn.GenerateNewID("SampleCostSheet")
                        strQry = "Insert into SampleCostSheet (pRowID, LocID, SRID, ComponentType, SeqNo, " & _
                            " MaterialID, ComponentID, ColorID, MaterialWidth, AddOnInfo, ComponentFormula, " & _
                            " ComponentValueModified, Rate, BaseConsumption, WastePage, Consumption, ComponentValue, numVal1, numVal2, numVal3, " & _
                            " PackType, CalFormulaID, CalFormulaL, CalFormulaW, CalFormulaH, CalFormulaNo, Weight, " & _
                            " recDirty, recEnable, recAddUser, recAddDt, recUser, recDt) " & _
                            " Values ( '" & strItemCSRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & strpRowID & "', " & _
                            " " & Val(dtCostsheet.Rows(i).Item("ComponentType")) & ", " & _
                            " " & Val(dtCostsheet.Rows(i).Item("SeqNo")) & ", " & _
                            " " & IIf(Val(dtCostsheet.Rows(i).Item("ComponentType")) = 1 And Trim(dtCostsheet.Rows(i).Item("ComponentID")) <> "", "'" & Trim(dtCostsheet.Rows(i).Item("ComponentID")) & "'", "null") & ", " & _
                            " " & IIf(Val(dtCostsheet.Rows(i).Item("ComponentType")) > 1 And Trim(dtCostsheet.Rows(i).Item("ComponentID")) <> "", "'" & Trim(dtCostsheet.Rows(i).Item("ComponentID")) & "'", "null") & ", " & _
                            " " & IIf(Val(dtCostsheet.Rows(i).Item("IsColor")) > 0 And Trim(dtCostsheet.Rows(i).Item("ColorID")) <> "", "'" & Trim(dtCostsheet.Rows(i).Item("ColorID")) & "'", "null") & ", " & _
                            " " & IIf(Val(dtCostsheet.Rows(i).Item("IsSize")) > 0 And Val(dtCostsheet.Rows(i).Item("MaterialWidth")) > 0, Val(dtCostsheet.Rows(i).Item("MaterialWidth")), "0") & ", " & _
                            " '" & Replace(Trim(dtCostsheet.Rows(i).Item("AddOnInfo")), "'", "''") & "', " & _
                            " " & Val(dtCostsheet.Rows(i).Item("ComponentFormula")) & ", " & _
                            " " & Val(dtCostsheet.Rows(i).Item("ComponentValueModified")) & ", " & _
                            " " & Val(dtCostsheet.Rows(i).Item("Rate")) & ", " & _
                            " " & Val(dtCostsheet.Rows(i).Item("BaseConsumption")) & ", " & _
                            " " & Val(dtCostsheet.Rows(i).Item("WastePage")) & ", " & _
                            " " & Val(dtCostsheet.Rows(i).Item("Consumption")) & ", " & _
                            " " & Val(dtCostsheet.Rows(i).Item("ComponentValue")) & ", " & _
                            " " & Val(dtCostsheet.Rows(i).Item("numVal1")) & ", " & _
                            " " & Val(dtCostsheet.Rows(i).Item("numVal2")) & ", " & _
                            " " & Val(dtCostsheet.Rows(i).Item("numVal3")) & ", " & _
                            " " & Val(dtCostsheet.Rows(i).Item("PackType")) & ", " & _
                            " " & IIf(Val(dtCostsheet.Rows(i).Item("ComponentType")) = 1 AndAlso Trim(dtCostsheet.Rows(i).Item("CalFormulaID")) <> "", "'" & Trim(dtCostsheet.Rows(i).Item("CalFormulaID")) & "'", "null") & ", " & _
                            " " & Val(dtCostsheet.Rows(i).Item("CalFormulaL")) & ", " & _
                            " " & Val(dtCostsheet.Rows(i).Item("CalFormulaW")) & ", " & _
                            " " & Val(dtCostsheet.Rows(i).Item("CalFormulaH")) & ", " & _
                            " " & Val(dtCostsheet.Rows(i).Item("CalFormulaNo")) & ", " & _
                            " " & Val(dtCostsheet.Rows(i).Item("Weight")) & ", " & _
                            " 1, 1,'" & CommonFxn.User.ID & "', getdate(), '" & CommonFxn.User.ID & "', getdate() ) "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                        If Val(dtCostsheet.Rows(i).Item("ComponentType")) = 1 Then If Not SaveSampleCostsheetColorSizeDetails(strpRowID, strItemCSRowID, dtCostsheet.Rows(i)) Then Return False
                    End If
                Else
                    strItemCSRowID = Trim(dtCostsheet.Rows(i).Item("CSRowID"))
                    If Val(dtCostsheet.Rows(i).Item("IsIncluded")) > 0 Then
                        strQry = "Update SampleCostSheet set" & _
                            " SeqNo = " & Val(dtCostsheet.Rows(i).Item("SeqNo")) & ", " & _
                            " MaterialID = " & IIf(Val(dtCostsheet.Rows(i).Item("ComponentType")) = 1 And Trim(dtCostsheet.Rows(i).Item("ComponentID")) <> "", "'" & Trim(dtCostsheet.Rows(i).Item("ComponentID")) & "'", "null") & ", " & _
                            " ComponentID = " & IIf(Val(dtCostsheet.Rows(i).Item("ComponentType")) > 1 And Trim(dtCostsheet.Rows(i).Item("ComponentID")) <> "", "'" & Trim(dtCostsheet.Rows(i).Item("ComponentID")) & "'", "null") & ", " & _
                            " ColorID = " & IIf(Val(dtCostsheet.Rows(i).Item("IsColor")) > 0 And Trim(dtCostsheet.Rows(i).Item("ColorID")) <> "", "'" & Trim(dtCostsheet.Rows(i).Item("ColorID")) & "'", "null") & ", " & _
                            " MaterialWidth = " & IIf(Val(dtCostsheet.Rows(i).Item("IsSize")) > 0 And Val(dtCostsheet.Rows(i).Item("MaterialWidth")) > 0, Val(dtCostsheet.Rows(i).Item("MaterialWidth")), "0") & ", " & _
                            " AddOnInfo = '" & Replace(Trim(dtCostsheet.Rows(i).Item("AddOnInfo")), "'", "''") & "', " & _
                            " ComponentFormula = " & Val(dtCostsheet.Rows(i).Item("ComponentFormula")) & ", " & _
                            " ComponentValueModified = " & Val(dtCostsheet.Rows(i).Item("ComponentValueModified")) & ", " & _
                            " Rate = " & Val(dtCostsheet.Rows(i).Item("Rate")) & ", " & _
                            " BaseConsumption = " & Val(dtCostsheet.Rows(i).Item("BaseConsumption")) & ", " & _
                            " WastePage = " & Val(dtCostsheet.Rows(i).Item("WastePage")) & ", " & _
                            " Consumption = " & Val(dtCostsheet.Rows(i).Item("Consumption")) & ", " & _
                            " ComponentValue = " & Val(dtCostsheet.Rows(i).Item("ComponentValue")) & ", " & _
                            " numVal1 = " & Val(dtCostsheet.Rows(i).Item("numVal1")) & ", " & _
                            " numVal2 = " & Val(dtCostsheet.Rows(i).Item("numVal2")) & ", " & _
                            " numVal3 = " & Val(dtCostsheet.Rows(i).Item("numVal3")) & ", " & _
                            " PackType = " & Val(dtCostsheet.Rows(i).Item("PackType")) & ", " & _
                            " CalFormulaID = " & IIf(Val(dtCostsheet.Rows(i).Item("ComponentType")) = 1 And Trim(dtCostsheet.Rows(i).Item("CalFormulaID")) <> "", "'" & Trim(dtCostsheet.Rows(i).Item("CalFormulaID")) & "'", "null") & ", " & _
                            " CalFormulaL = " & Val(dtCostsheet.Rows(i).Item("CalFormulaL")) & ", " & _
                            " CalFormulaW = " & Val(dtCostsheet.Rows(i).Item("CalFormulaW")) & ", " & _
                            " CalFormulaH = " & Val(dtCostsheet.Rows(i).Item("CalFormulaH")) & ", " & _
                            " CalFormulaNo = " & Val(dtCostsheet.Rows(i).Item("CalFormulaNo")) & ", " & _
                            " Weight = " & Val(dtCostsheet.Rows(i).Item("Weight")) & ", " & _
                            " recDirty=1, recEnable=1, recUser='" & CommonFxn.User.ID & "', recDt=getdate() " & _
                            " Where SRID = '" & Trim(strpRowID) & "' " & _
                            "       And ComponentType = " & Val(dtCostsheet.Rows(i).Item("ComponentType")) & " " & _
                            "       And pRowID = '" & Trim(strItemCSRowID) & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                        If Val(dtCostsheet.Rows(i).Item("ComponentType")) = 1 Then If Not SaveSampleCostsheetColorSizeDetails(strpRowID, strItemCSRowID, dtCostsheet.Rows(i)) Then Return False
                    Else
                        If Val(dtCostsheet.Rows(i).Item("ComponentType")) = 1 Then If Not SaveSampleCostsheetColorSizeDetails(strpRowID, strItemCSRowID, dtCostsheet.Rows(i), False) Then Return False
                        strQry = "Delete SampleCostSheet " & _
                            " Where SRID = '" & Trim(strpRowID) & "' " & _
                            "       And ComponentType = " & Val(dtCostsheet.Rows(i).Item("ComponentType")) & " " & _
                            "       And pRowID = '" & Trim(strItemCSRowID) & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    End If
                End If
            Next
            ' -------------------------------------------------------------

            ' --- Update Sample Info --------------------------------------
            strQry = " Update SampleRqstHdr set " & _
                " Cost1 = " & dtHdr.Rows(0).Item("Cost1") & ", " & _
                " Cost2 = " & dtHdr.Rows(0).Item("Cost2") & ", " & _
                " Cost8 = " & dtHdr.Rows(0).Item("Cost8") & ", " & _
                " Cost9 = " & dtHdr.Rows(0).Item("Cost9") & ", " & _
                 " Cost10 = " & dtHdr.Rows(0).Item("Cost10") & " " & _
                " Where pRowID = '" & strpRowID & "'"
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            ' -------------------------------------------------------------
            Return True
        End Function
        Private Function SaveSampleCostsheetColorSizeDetails(ByVal sSRID As String, ByVal sItemCSRowID As String, ByVal drCostsheet As DataRow, Optional ByVal bMaintainDetails As Boolean = True) As Boolean
            Dim iRow, iCol As Integer
            Dim sSql, aRow(), aCol(), aSz() As String

            If Val(drCostsheet.Item("ComponentType")) <> 1 Then Return True

            ' --- Delete Existing Data -----------------------------------
            sSql = "Delete SampleCostsheetColorSizeDetails " & _
                " Where SRID = '" & Trim(sSRID) & "' " & _
                "       And SRCSRowID = '" & Trim(sItemCSRowID) & "' "
            If CommonFxn.ExecuteQuery(sSql) < 0 Then Return False
            ' ------------------------------------------------------------

            ' --- Validate -----------------------------------------------
            If Not bMaintainDetails Or IsBOMColorSizeApplicability < 0 Then Return True

            aRow = Split(Trim(drCostsheet.Item("ColorSizeDetails")), ")FLD(")
            aRow = Split(Trim(aRow(0)), ")MAT(")
            If aRow.Length < 1 OrElse Trim(aRow(0)) = "" Then Return True
            ' ------------------------------------------------------------

            ' --- Insert Mapping -----------------------------------------
            For iRow = 0 To aRow.Length - 1
                aCol = Split(aRow(iRow), ")COL(")
                If aCol.Length < 4 Then ReDim Preserve aCol(3)

                aSz = Split(aCol(3), ")SZ(")

                For iCol = 0 To aSz.Length - 1
                    If Trim(aCol(0)) = "" AndAlso Trim(aCol(1)) = "" AndAlso Trim(aSz(iCol)) = "" Then Continue For

                    If Not SaveSampleCostsheetColorSizeInsertDetails(sSRID, sItemCSRowID, Trim(aCol(0)), Trim(aSz(iCol)), Trim(aCol(1))) Then Return False
                Next
            Next
            ' ------------------------------------------------------------

            Return True
        End Function
        Private Function SaveSampleCostsheetColorSizeInsertDetails(ByVal sSRID As String, ByVal sItemCSRowID As String, ByVal sSampleColorID As String, ByVal sSampleSizeID As String, ByVal sMaterialColorID As String) As Boolean
            Dim sNewRowID, sNewQry As String

            sNewRowID = CommonFxn.GenerateNewID("SampleCostsheetColorSizeDetails")
            sNewQry = "Insert into SampleCostsheetColorSizeDetails (pRowID, LocID, SRID, SRCSRowID, SampleColorID, SampleSizeID, MaterialColorID, " & _
                " recDirty, recEnable, recAddUser, recAddDt, recUser, recDt) " & _
                " Values ( '" & sNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                " '" & sSRID & "', '" & sItemCSRowID & "', " & _
                " " & IIf(Trim(sSampleColorID) <> "", "'" & Trim(sSampleColorID) & "'", "null") & ", " & _
                " " & IIf(Trim(sSampleSizeID) <> "", "'" & Trim(sSampleSizeID) & "'", "null") & ", " & _
                " " & IIf(Trim(sMaterialColorID) <> "", "'" & Trim(sMaterialColorID) & "'", "null") & ", " & _
                " 1, 1,'" & CommonFxn.User.ID & "', getdate(), '" & CommonFxn.User.ID & "', getdate() ) "
            If CommonFxn.ExecuteQuery(sNewQry) < 0 Then Return False
            Return True
        End Function

        Private Function SaveStyleCostsheet() As Boolean
            Dim i As Integer
            Dim strQry, strItemCSRowID, strNewColorID, strItemID As String

            strItemCSRowID = ""
            ' --- Save Style Costsheet -----------------------------------
            If dtCostsheet Is Nothing Then Return True

            strItemID = dtHdr.Rows(0).Item("ItemID")

            strQry = "Delete ItemCostsheetColorSizeDetails " & _
              " Where ItemID = '" & Trim(strItemID) & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False

            strQry = "Delete ItemCostsheet " & _
                            " Where ItemID = '" & Trim(strItemID) & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False

            For i = 0 To dtCostsheet.Rows.Count - 1
                If Val(dtCostsheet.Rows(i).Item("ComponentType")) = 1 And Val(dtCostsheet.Rows(i).Item("IsColor")) > 0 _
                        And Trim(dtCostsheet.Rows(i).Item("ColorID")) = "" And Trim(dtCostsheet.Rows(i).Item("ColorDs")) <> "" Then
                    strNewColorID = ""
                    If Not FrontObject.SaveGenDef("010", "Color", Trim(dtCostsheet.Rows(i).Item("ColorDs")), strNewColorID) Then Return False
                    dtCostsheet.Rows(i).Item("ColorID") = strNewColorID
                End If

                If Val(dtCostsheet.Rows(i).Item("IsIncluded")) > 0 Then
                    strItemCSRowID = CommonFxn.GenerateNewID("ItemCostsheet")
                    strQry = "INSERT INTO ItemCostsheet (pRowID, LocID, ItemID, ComponentType, SeqNo, " & _
                        " MaterialID, ComponentID, ColorID, MaterialWidth, AddOnInfo, ComponentFormula, " & _
                        " ComponentValueModified, Rate, BaseConsumption, WastePage, Consumption, ComponentValue, numVal1, numVal2, numVal3, " & _
                        " PackType, CalFormulaID, CalFormulaL, CalFormulaW, CalFormulaH, CalFormulaNo, Weight, " & _
                        " recDirty, recEnable, recAddUser, recAddDt, recUser, recDt) " & _
                        " VALUES ( '" & strItemCSRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & strItemID & "', " & _
                        " " & Val(dtCostsheet.Rows(i).Item("ComponentType")) & ", " & _
                        " " & Val(dtCostsheet.Rows(i).Item("SeqNo")) & ", " & _
                        " " & IIf(Val(dtCostsheet.Rows(i).Item("ComponentType")) = 1 And Trim(dtCostsheet.Rows(i).Item("ComponentID")) <> "", "'" & Trim(dtCostsheet.Rows(i).Item("ComponentID")) & "'", "null") & ", " & _
                        " " & IIf(Val(dtCostsheet.Rows(i).Item("ComponentType")) > 1 And Trim(dtCostsheet.Rows(i).Item("ComponentID")) <> "", "'" & Trim(dtCostsheet.Rows(i).Item("ComponentID")) & "'", "null") & ", " & _
                        " " & IIf(Val(dtCostsheet.Rows(i).Item("IsColor")) > 0 And Trim(dtCostsheet.Rows(i).Item("ColorID")) <> "", "'" & Trim(dtCostsheet.Rows(i).Item("ColorID")) & "'", "null") & ", " & _
                        " " & IIf(Val(dtCostsheet.Rows(i).Item("IsSize")) > 0 And Val(dtCostsheet.Rows(i).Item("MaterialWidth")) > 0, Val(dtCostsheet.Rows(i).Item("MaterialWidth")), "0") & ", " & _
                        " '" & Replace(Trim(dtCostsheet.Rows(i).Item("AddOnInfo")), "'", "''") & "', " & _
                        " " & Val(dtCostsheet.Rows(i).Item("ComponentFormula")) & ", " & _
                        " " & Val(dtCostsheet.Rows(i).Item("ComponentValueModified")) & ", " & _
                        " " & Val(dtCostsheet.Rows(i).Item("Rate")) & ", " & _
                        " " & Val(dtCostsheet.Rows(i).Item("BaseConsumption")) & ", " & _
                        " " & Val(dtCostsheet.Rows(i).Item("WastePage")) & ", " & _
                        " " & Val(dtCostsheet.Rows(i).Item("Consumption")) & ", " & _
                        " " & Val(dtCostsheet.Rows(i).Item("ComponentValue")) & ", " & _
                        " " & Val(dtCostsheet.Rows(i).Item("numVal1")) & ", " & _
                        " " & Val(dtCostsheet.Rows(i).Item("numVal2")) & ", " & _
                        " " & Val(dtCostsheet.Rows(i).Item("numVal3")) & ", " & _
                        " " & Val(dtCostsheet.Rows(i).Item("PackType")) & ", " & _
                        " " & IIf(Val(dtCostsheet.Rows(i).Item("ComponentType")) = 1 AndAlso Trim(dtCostsheet.Rows(i).Item("CalFormulaID")) <> "", "'" & Trim(dtCostsheet.Rows(i).Item("CalFormulaID")) & "'", "null") & ", " & _
                        " " & Val(dtCostsheet.Rows(i).Item("CalFormulaL")) & ", " & _
                        " " & Val(dtCostsheet.Rows(i).Item("CalFormulaW")) & ", " & _
                        " " & Val(dtCostsheet.Rows(i).Item("CalFormulaH")) & ", " & _
                        " " & Val(dtCostsheet.Rows(i).Item("CalFormulaNo")) & ", " & _
                        " " & Val(dtCostsheet.Rows(i).Item("Weight")) & ", " & _
                        " 1, 1,'" & CommonFxn.User.ID & "', getdate(), '" & CommonFxn.User.ID & "', getdate() ) "
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    If Val(dtCostsheet.Rows(i).Item("ComponentType")) = 1 Then If Not SaveStyleCostsheetColorSizeDetails(strItemID, strItemCSRowID, dtCostsheet.Rows(i)) Then Return False
                End If

            Next
            ' ------------------------------------------------------------

            ' --- Update Style Info --------------------------------------
            strQry = " Update ItemMst set " & _
                " Cost1 = " & dtHdr.Rows(0).Item("Cost1") & ", " & _
                " Cost2 = " & dtHdr.Rows(0).Item("Cost2") & ", " & _
                " Cost8 = " & dtHdr.Rows(0).Item("Cost8") & ", " & _
                " Cost9 = " & dtHdr.Rows(0).Item("Cost9") & " " & _
                " Where pRowID = '" & strItemID & "'"
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            ' ------------------------------------------------------------

            ' --- Update POTnA -------------------------------------------
            If Trim(strMaterialIDs) <> "" Then
                strQry = Trim(strItemID) & "~" & Trim(strMaterialIDs) & "~" & CommonFxn.User.ID
                If CommonFxn.ExecuteSP("POTna_ProcessConsumption", "@ItemID~@MaterialIDs~@recUser", strQry) < 0 Then Return False
            End If
            ' ------------------------------------------------------------

            Return True
        End Function

        Private Function SaveStyleCostsheetColorSizeDetails(ByVal sItemID As String, ByVal sItemCSRowID As String, ByVal drCostsheet As DataRow, Optional ByVal bMaintainDetails As Boolean = True) As Boolean
            Dim iRow, iCol As Integer
            Dim sSql, aRow(), aCol(), aSz() As String

            If Val(drCostsheet.Item("ComponentType")) <> 1 Then Return True

            '' --- Delete Existing Data -----------------------------------
            'sSql = "Delete ItemCostsheetColorSizeDetails " & _
            '    " Where ItemID = '" & Trim(sItemID) & "' " & _
            '    "       And ItemCSRowID = '" & Trim(sItemCSRowID) & "' "
            'If CommonFxn.ExecuteQuery(sSql) < 0 Then Return False
            '' ------------------------------------------------------------

            ' --- Validate -----------------------------------------------
            If Not bMaintainDetails Or IsBOMColorSizeApplicability < 0 Then Return True

            aRow = Split(Trim(drCostsheet.Item("ColorSizeDetails")), ")FLD(")
            aRow = Split(Trim(aRow(0)), ")MAT(")
            If aRow.Length < 1 OrElse Trim(aRow(0)) = "" Then Return True
            ' ------------------------------------------------------------

            ' --- Insert Mapping -----------------------------------------
            For iRow = 0 To aRow.Length - 1
                aCol = Split(aRow(iRow), ")COL(")
                If aCol.Length < 4 Then ReDim Preserve aCol(3)

                aSz = Split(aCol(3), ")SZ(")

                For iCol = 0 To aSz.Length - 1
                    If Trim(aCol(0)) = "" AndAlso Trim(aCol(1)) = "" AndAlso Trim(aSz(iCol)) = "" Then Continue For

                    If Not SaveStyleCostsheetColorSizeInsertDetails(sItemID, sItemCSRowID, Trim(aCol(0)), Trim(aSz(iCol)), Trim(aCol(1))) Then Return False
                Next
            Next
            ' ------------------------------------------------------------

            Return True
        End Function
        Private Function SaveStyleCostsheetColorSizeInsertDetails(ByVal sItemID As String, ByVal sItemCSRowID As String, ByVal sStyleColorID As String, ByVal sStyleSizeID As String, ByVal sMaterialColorID As String) As Boolean
            Dim sNewRowID, sNewQry As String

            sNewRowID = CommonFxn.GenerateNewID("ItemCostsheetColorSizeDetails")
            sNewQry = "Insert into ItemCostsheetColorSizeDetails (pRowID, LocID, ItemID, ItemCSRowID, StyleColorID, StyleSizeID, MaterialColorID, " & _
                " recDirty, recEnable, recAddUser, recAddDt, recUser, recDt) " & _
                " Values ( '" & sNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                " '" & sItemID & "', '" & sItemCSRowID & "', " & _
                " " & IIf(Trim(sStyleColorID) <> "", "'" & Trim(sStyleColorID) & "'", "null") & ", " & _
                " " & IIf(Trim(sStyleSizeID) <> "", "'" & Trim(sStyleSizeID) & "'", "null") & ", " & _
                " " & IIf(Trim(sMaterialColorID) <> "", "'" & Trim(sMaterialColorID) & "'", "null") & ", " & _
                " 1, 1,'" & CommonFxn.User.ID & "', getdate(), '" & CommonFxn.User.ID & "', getdate() ) "
            If CommonFxn.ExecuteQuery(sNewQry) < 0 Then Return False
            Return True
        End Function

        Private Function SaveSellingPrice() As Boolean
            Dim i As Integer
            Dim strQry, strItemSPRowID As String

            strItemSPRowID = ""
            ' --- Save Sample Costsheet -----------------------------------
            If dtSampleSellingPrice Is Nothing Then Return True
            For i = 0 To dtSampleSellingPrice.Rows.Count - 1
                If Trim(dtSampleSellingPrice.Rows(i).Item("pRowID")) = "" Or intMode = 1 Then
                    If Val(dtSampleSellingPrice.Rows(i).Item("IsIncluded")) > 0 Then
                        strItemSPRowID = CommonFxn.GenerateNewID("SampleSellingPrice")
                        strQry = "INSERT INTO SampleSellingPrice (pRowID, LocID, SRID, PaymentTermID, PriceTermID, " & _
                            " CurrencyID, ConvertionRate, MinOrderQty, Price, ComputedPrice, Remarks, ComponentValueModified, " & _
                            " Computable, recDirty, recEnable, recAddUser, recAddDt, recUser, recDt) " & _
                            " VALUES ( '" & strItemSPRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & strpRowID & "', " & _
                            " '" & Trim(dtSampleSellingPrice.Rows(i).Item("PaymentTermID")) & "', " & _
                            " '" & Trim(dtSampleSellingPrice.Rows(i).Item("PriceTermID")) & "', " & _
                            " '" & Trim(dtSampleSellingPrice.Rows(i).Item("CurrencyID")) & "', " & _
                            " '" & Val(dtSampleSellingPrice.Rows(i).Item("ConvertionRate")) & "', " & _
                            " '" & Val(dtSampleSellingPrice.Rows(i).Item("MinOrderQty")) & "', " & _
                            " " & Val(dtSampleSellingPrice.Rows(i).Item("Price")) & ", " & _
                            " " & Val(dtSampleSellingPrice.Rows(i).Item("ComputedPrice")) & ", " & _
                            " '" & Replace(Trim(dtSampleSellingPrice.Rows(i).Item("Remarks")), "'", "''") & "', " & _
                            " '" & Val(dtSampleSellingPrice.Rows(i).Item("ComponentValueModified")) & "', " & _
                            " '" & Val(dtSampleSellingPrice.Rows(i).Item("Computable")) & "', " & _
                            " 1, 1,'" & CommonFxn.User.ID & "', getdate(), '" & CommonFxn.User.ID & "', getdate() ) "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    End If
                Else
                    strItemSPRowID = Trim(dtSampleSellingPrice.Rows(i).Item("pRowID"))
                    If Val(dtSampleSellingPrice.Rows(i).Item("IsIncluded")) > 0 Then
                        strQry = "UPDATE SampleSellingPrice set" & _
                            " PaymentTermID = '" & Trim(dtSampleSellingPrice.Rows(i).Item("PaymentTermID")) & "', " & _
                            " PriceTermID = '" & Trim(dtSampleSellingPrice.Rows(i).Item("PriceTermID")) & "', " & _
                            " CurrencyID = '" & Trim(dtSampleSellingPrice.Rows(i).Item("CurrencyID")) & "', " & _
                            " ConvertionRate = '" & Val(dtSampleSellingPrice.Rows(i).Item("ConvertionRate")) & "', " & _
                            " MinOrderQty = " & Val(dtSampleSellingPrice.Rows(i).Item("MinOrderQty")) & ", " & _
                            " Price = " & Val(dtSampleSellingPrice.Rows(i).Item("Price")) & ", " & _
                            " ComputedPrice = " & Val(dtSampleSellingPrice.Rows(i).Item("ComputedPrice")) & ", " & _
                            " Remarks = '" & Replace(Trim(dtSampleSellingPrice.Rows(i).Item("Remarks")), "'", "''") & "', " & _
                            " ComponentValueModified = '" & Val(dtSampleSellingPrice.Rows(i).Item("ComponentValueModified")) & "', " & _
                            " Computable = '" & Val(dtSampleSellingPrice.Rows(i).Item("Computable")) & "', " & _
                            " recDirty=1, recEnable=1, recUser='" & CommonFxn.User.ID & "', recDt=getdate() " & _
                            " WHERE SRID = '" & Trim(strpRowID) & "' " & _
                            "       AND pRowID = '" & Trim(strItemSPRowID) & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    Else
                        strQry = "DELETE SampleSellingPrice " & _
                            " WHERE SRID = '" & Trim(strpRowID) & "' " & _
                            "       AND pRowID = '" & Trim(strItemSPRowID) & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    End If
                End If
            Next
            ' -------------------------------------------------------------

            Return True
        End Function
#End Region

#Region " Get Sample Costsheet"
        Private Function GetSampleCostsheet() As Boolean
            Dim drDtl(), drNewRow As DataRow
            Dim arrVal(), arrRowVal() As String
            Dim intCounter1 As Integer
            Dim blnCSDirty As Boolean

            strMaterialIDs = ""

            If Trim(Request("hdSampleCostSheet_Save")) = "" Then Return False

            arrRowVal = Split(Trim(Request("hdSampleCostSheet_Save")), "~")
            If IsNothing(arrRowVal) Then Return False

            For intCounter1 = 0 To arrRowVal.Length - 1
                arrVal = Split(arrRowVal(intCounter1), "|")
                If arrVal.Length < 37 Then ReDim Preserve arrVal(36)

                drDtl = dtCostsheet.Select("ComponentType='" & Val(arrVal(1)) & "' And CSRowID='" & Trim(arrVal(0)) & "' ")
                If drDtl.Length < 1 Then
                    drNewRow = dtCostsheet.NewRow()
                    drNewRow.Item("CSRowID") = ""
                    drNewRow.Item("ComponentType") = Val(arrVal(1))
                    drNewRow.Item("SeqNo") = Val(arrVal(2))
                    drNewRow.Item("Rate") = Val(arrVal(3))
                    drNewRow.Item("Consumption") = Val(arrVal(4))
                    drNewRow.Item("ComponentValue") = Val(arrVal(5))
                    drNewRow.Item("ComponentValueModified") = Val(arrVal(6))
                    drNewRow.Item("ComponentFormula") = Val(arrVal(7))
                    drNewRow.Item("ComponentID") = Trim(arrVal(8))
                    drNewRow.Item("ComponentDescr") = Trim(arrVal(9))
                    drNewRow.Item("ItemTypeID") = Val(arrVal(10))
                    drNewRow.Item("ItemNo") = Trim(arrVal(11))
                    drNewRow.Item("CategoryID") = Trim(arrVal(12))
                    drNewRow.Item("CategoryDs") = Trim(arrVal(13))
                    drNewRow.Item("IsColor") = Val(arrVal(14))
                    drNewRow.Item("IsSize") = Val(arrVal(15))
                    drNewRow.Item("ColorID") = Trim(arrVal(16))
                    drNewRow.Item("ColorDs") = Trim(arrVal(17))
                    drNewRow.Item("MaterialWidth") = Val(arrVal(18))
                    drNewRow.Item("UnitID") = Trim(arrVal(19))
                    drNewRow.Item("UnitDs") = Trim(arrVal(20))
                    drNewRow.Item("IsIncluded") = Val(arrVal(21))
                    drNewRow.Item("AddOnInfo") = Trim(arrVal(22))
                    drNewRow.Item("NumVal1") = Val(arrVal(23))
                    drNewRow.Item("BaseConsumption") = Val(arrVal(24))
                    drNewRow.Item("WastePage") = Val(arrVal(25))
                    drNewRow.Item("CalFormulaID") = Trim(arrVal(26))
                    drNewRow.Item("CalFormulaDs") = Trim(arrVal(27))
                    drNewRow.Item("CalFormulaL") = Val(arrVal(28))
                    drNewRow.Item("CalFormulaW") = Val(arrVal(29))
                    drNewRow.Item("CalFormulaH") = Val(arrVal(30))
                    drNewRow.Item("CalFormulaNo") = Val(arrVal(31))
                    drNewRow.Item("NumVal2") = Val(arrVal(32))
                    drNewRow.Item("NumVal3") = Val(arrVal(33))
                    drNewRow.Item("ColorSizeDetails") = Trim(arrVal(34))
                    drNewRow.Item("Weight") = Trim(arrVal(35))
                    drNewRow.Item("PackType") = Val(arrVal(36))
                    drNewRow.Item("recDirty") = 1
                    dtCostsheet.Rows.Add(drNewRow)
                    blnCSDirty = True
                Else
                    drNewRow = drDtl(0)

                    If Val(arrVal(1)) = 1 AndAlso Trim(arrVal(8)) <> "" _
                            AndAlso (drNewRow.Item("Consumption") <> Val(arrVal(4)) _
                                     OrElse drNewRow.Item("AddOnInfo") <> Trim(arrVal(22)) _
                                     OrElse drNewRow.Item("CalFormulaID") <> Trim(arrVal(26)) _
                                     OrElse drNewRow.Item("ComponentDescr") <> Trim(arrVal(9)) _
                                     OrElse Val(drNewRow.Item("PackType")) <> Val(arrVal(36))) Then
                        strMaterialIDs &= IIf(Trim(strMaterialIDs) <> "", "|", "") & Trim(arrVal(8))
                    End If

                    drNewRow.Item("CSRowID") = Trim(arrVal(0))
                    drNewRow.Item("ComponentType") = Val(arrVal(1))
                    drNewRow.Item("SeqNo") = Val(arrVal(2))
                    drNewRow.Item("Rate") = Val(arrVal(3))
                    drNewRow.Item("Consumption") = Val(arrVal(4))
                    drNewRow.Item("ComponentValue") = Val(arrVal(5))
                    drNewRow.Item("ComponentValueModified") = Val(arrVal(6))
                    drNewRow.Item("ComponentFormula") = Val(arrVal(7))
                    drNewRow.Item("ComponentID") = Trim(arrVal(8))
                    drNewRow.Item("ComponentDescr") = Trim(arrVal(9))
                    drNewRow.Item("ItemTypeID") = Val(arrVal(10))
                    drNewRow.Item("ItemNo") = Trim(arrVal(11))
                    drNewRow.Item("CategoryID") = Trim(arrVal(12))
                    drNewRow.Item("CategoryDs") = Trim(arrVal(13))
                    drNewRow.Item("IsColor") = Val(arrVal(14))
                    drNewRow.Item("IsSize") = Val(arrVal(15))
                    drNewRow.Item("ColorID") = Trim(arrVal(16))
                    drNewRow.Item("ColorDs") = Trim(arrVal(17))
                    drNewRow.Item("MaterialWidth") = Val(arrVal(18))
                    drNewRow.Item("UnitID") = Trim(arrVal(19))
                    drNewRow.Item("UnitDs") = Trim(arrVal(20))
                    drNewRow.Item("IsIncluded") = Val(arrVal(21))
                    drNewRow.Item("AddOnInfo") = Trim(arrVal(22))
                    drNewRow.Item("NumVal1") = Val(arrVal(23))
                    drNewRow.Item("BaseConsumption") = Val(arrVal(24))
                    drNewRow.Item("WastePage") = Val(arrVal(25))
                    drNewRow.Item("CalFormulaID") = Trim(arrVal(26))
                    drNewRow.Item("CalFormulaDs") = Trim(arrVal(27))
                    drNewRow.Item("CalFormulaL") = Val(arrVal(28))
                    drNewRow.Item("CalFormulaW") = Val(arrVal(29))
                    drNewRow.Item("CalFormulaH") = Val(arrVal(30))
                    drNewRow.Item("CalFormulaNo") = Val(arrVal(31))
                    drNewRow.Item("NumVal2") = Val(arrVal(32))
                    drNewRow.Item("numVal3") = Val(arrVal(33))
                    drNewRow.Item("ColorSizeDetails") = Trim(arrVal(34))
                    drNewRow.Item("Weight") = Trim(arrVal(35))
                    drNewRow.Item("PackType") = Val(arrVal(36))
                    drNewRow.Item("recDirty") = 1
                    blnCSDirty = True
                End If
            Next

            blnCSDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Cost1", Val(Request("txtCSCost1")), blnCSDirty)
            blnCSDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Cost2", Val(Request("txtCSCost2")), blnCSDirty)
            blnCSDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Cost8", Val(Request("txtCSCost8")), blnCSDirty)
            blnCSDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Cost9", Val(Request("txtCSCost9")), blnCSDirty)
            blnCSDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Cost10", Val(Request("txtCSFreightTotal")), blnCSDirty)
            Return blnCSDirty
        End Function
#End Region

#Region "Get Selling Price"
        Private Function GetSellingPrice() As Boolean
            Dim drDtl(), drNewRow As DataRow
            Dim arrVal(), arrRowVal() As String
            Dim intCounter1 As Integer
            Dim blnSPDirty As Boolean

            If Trim(Request("hdSellingPrice_Save")) = "" Then Return False

            arrRowVal = Split(Trim(Request("hdSellingPrice_Save")), "~")
            If IsNothing(arrRowVal) Then Return False

            For intCounter1 = 0 To arrRowVal.Length - 1
                arrVal = Split(arrRowVal(intCounter1), "|")
                If arrVal.Length < 10 Then ReDim Preserve arrVal(9)

                drDtl = dtSampleSellingPrice.Select("pRowID='" & Trim(arrVal(0)) & "' ")

                If drDtl.Length = 0 Then
                    drNewRow = dtSampleSellingPrice.NewRow()
                    drNewRow.Item("pRowID") = ""
                    drNewRow.Item("PaymentTermID") = Trim(arrVal(1))
                    drNewRow.Item("PriceTermID") = Trim(arrVal(2))
                    drNewRow.Item("CurrencyID") = Trim(arrVal(3))
                    drNewRow.Item("ConvertionRate") = Val(arrVal(9))
                    drNewRow.Item("MinOrderQty") = Val(arrVal(4))
                    drNewRow.Item("Price") = Val(arrVal(5))
                    drNewRow.Item("ComputedPrice") = Val(arrVal(6))
                    drNewRow.Item("Remarks") = Trim(arrVal(7))
                    drNewRow.Item("IsIncluded") = Val(arrVal(8))
                    drNewRow.Item("recDirty") = 1
                    drNewRow.Item("ComponentValueModified") = Trim(arrVal(10))
                    drNewRow.Item("Computable") = Trim(arrVal(11))
                    dtSampleSellingPrice.Rows.Add(drNewRow)
                    blnSPDirty = True
                Else
                    drNewRow = drDtl(0)

                    drNewRow.Item("pRowID") = Trim(arrVal(0))
                    drNewRow.Item("PaymentTermID") = Trim(arrVal(1))
                    drNewRow.Item("PriceTermID") = Trim(arrVal(2))
                    drNewRow.Item("CurrencyID") = Trim(arrVal(3))
                    drNewRow.Item("ConvertionRate") = Val(arrVal(9))
                    drNewRow.Item("MinOrderQty") = Val(arrVal(4))
                    drNewRow.Item("Price") = Val(arrVal(5))
                    drNewRow.Item("ComputedPrice") = Val(arrVal(6))
                    drNewRow.Item("Remarks") = Trim(arrVal(7))
                    drNewRow.Item("IsIncluded") = Val(arrVal(8))
                    drNewRow.Item("recDirty") = 1
                    drNewRow.Item("ComponentValueModified") = Trim(arrVal(10))
                    drNewRow.Item("Computable") = Trim(arrVal(11))
                    blnSPDirty = True
                End If
            Next

            Return blnSPDirty
        End Function
#End Region

#Region " Get Selected Sample /Item Costsheet"
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function AddSelectedItem(ByVal strpRowID As String, ByVal intOption As Integer) As String
            Dim strAddString, strQry, strCSID As String
            Dim dsItem As DataSet
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            strAddString = ""

            If intOption = 1 Then '' From Item
                ' ---- Load Costsheet of Material -----------------------------------------------------
                strQry = " Select '' As CSRowID, cs.ComponentType, cs.SeqNo, cs.Rate, cs.BaseConsumption, " & _
                        " cs.WastePage, cs.Consumption, cs.numVal1, cs.numVal2, cs.numVal3, " & _
                        " cs.ComponentValue, cs.ComponentValueModified, cs.ComponentFormula, cs.AddOnInfo, " & _
                        " ISNULL(cs.MaterialID,'') As ComponentID, ISNULL(mm.ItemDescr,'') as ComponentDescr, " & _
                        " ISNULL(Convert(int,mm.ItemTypeID),0) As ItemTypeID, ISNULL(mm.ItemNo,'') as ItemNo, " & _
                        " ISNULL(mm.CategoryID,'') As CategoryID, ISNULL(catg.CategoryName,'') as CategoryDs, " & _
                        " ISNULL(gdCatg.numVal1,0) As IsColor, ISNULL(gdCatg.numVal2,0) as IsSize, " & _
                        " " & _
                        " Convert(varchar(max),dbo.GetItemCostsheetColorSizeDetailsString(cs.pRowID)) As ColorSizeDetails, " & _
                        " " & _
                        " ISNULL(cs.ColorID,'') As ColorID, ISNULL(gdColor.MainDescr,'') as ColorDs, cs.MaterialWidth, " & _
                        " ISNULL(mm.PurchUnitID,'') As UnitID, " & _
                        " UnitDs = (Case When lTrim(rTrim(ISNULL(gdUnit.Abbrv,''))) <> '' Then lTrim(rTrim(ISNULL(gdUnit.Abbrv,''))) Else lTrim(rTrim(ISNULL(gdUnit.MainDescr,''))) End), " & _
                        " ISNULL(cs.CalFormulaID, ISNULL(mm.CalFormulaID,'')) As CalFormulaID," & _
                        " CalFormulaDs = (CASE WHEN LTRIM(RTRIM(ISNULL(sysCal.SubDescr,''))) <> '' Then LTRIM(RTRIM(ISNULL(sysCal.SubDescr,''))) ELSE LTRIM(RTRIM(ISNULL(sysCal.MainDescr,''))) End), " & _
                        " ISNULL(cs.CalFormulaL, 0) As CalFormulaL, ISNULL(cs.CalFormulaW, 0) As CalFormulaW, ISNULL(cs.CalFormulaH, 0) As CalFormulaH, ISNULL(cs.CalFormulaNo, 0) As CalFormulaNo, " & _
                        " cs.Weight, 0 as recDirty, 1 As IsIncluded, ISNULL(cs.PackType, -1) As PackType " & _
                        " From ItemCostsheet cs " & _
                        " Inner Join vwMaterialMst mm On mm.pRowID = cs.MaterialID " & _
                        " Inner Join CategoryMst catg On catg.CategoryID = mm.CategoryID " & _
                        " Left Join sysData22 sysCal On sysCal.GenID = '04' AND sysCal.MainID = '00'  " & _
                        "              AND sysCal.SubID = ISNULL(cs.CalFormulaID, mm.CalFormulaID) " & _
                        " Left Join GenMst gdCatg On gdCatg.pGenRowID = catg.CategoryID " & _
                        " Left Join GenMst gdColor On gdColor.pGenRowID = cs.ColorID " & _
                        " Left Join GenMst gdUnit On gdUnit.pGenRowID = mm.PurchUnitID " & _
                        " Where cs.ItemID = '" & Trim(strpRowID) & "' And cs.ComponentType = 1 "
                ' -------------------------------------------------------------------------------------

                ' ---- Production Activity and Overheads (Vendor's & Export's) ------------------------
                strQry &= " UNION " & _
                        " Select '' As CSRowID, cs.ComponentType, cs.SeqNo, cs.Rate, cs.BaseConsumption, " & _
                        " cs.WastePage, cs.Consumption, cs.numVal1, cs.numVal2, cs.numVal3, " & _
                        " cs.ComponentValue, cs.ComponentValueModified, cs.ComponentFormula, cs.AddOnInfo, " & _
                        " ISNULL(cs.ComponentID,'') As ComponentID, ISNULL(gdParam.MainDescr,'') as ComponentDescr, " & _
                        " 0 As ItemTypeID, '' as ItemNo, '' As CategoryID, '' as CategoryDs, 0 As IsColor, 0 as IsSize, " & _
                        " " & _
                        " Convert(varchar(max),'') As ColorSizeDetails, " & _
                        " " & _
                        " ISNULL(cs.ColorID,'') As ColorID, '' as ColorDs, cs.MaterialWidth, '' As UnitID, '' As UnitDs, " & _
                        " '' As CalFormulaID, '' As CalFormulaDs, 0 As CalFormulaL, 0 As CalFormulaW, 0 As CalFormulaH, 0 As CalFormulaNo, " & _
                        " 0 As Weight, 0 as recDirty, 1 As IsIncluded, -1 As PackType " & _
                        " From ItemCostsheet cs " & _
                        " Inner Join GenMst gdParam On gdParam.pGenRowID = cs.ComponentID " & _
                        " Where cs.ItemID = '" & Trim(strpRowID) & "' And cs.ComponentType in (2, 8, 9) "
                ' -------------------------------------------------------------------------------------

            Else '' From SR
                ' ---- Load Costsheet of Material -----------------------------------------------------
                strQry = " Select '' As CSRowID, cs.ComponentType, cs.SeqNo, cs.Rate, cs.BaseConsumption, " & _
                    " cs.WastePage, cs.Consumption, cs.numVal1, cs.numVal2, cs.numVal3, " & _
                    " cs.ComponentValue, cs.ComponentValueModified, cs.ComponentFormula, cs.AddOnInfo, " & _
                    " ISNULL(cs.MaterialID,'') As ComponentID, ISNULL(mm.ItemDescr,'') as ComponentDescr, " & _
                    " ISNULL(Convert(int,mm.ItemTypeID),0) As ItemTypeID, ISNULL(mm.ItemNo,'') as ItemNo, " & _
                    " ISNULL(mm.CategoryID,'') As CategoryID, ISNULL(catg.CategoryName,'') as CategoryDs, " & _
                    " ISNULL(gdCatg.numVal1,0) As IsColor, ISNULL(gdCatg.numVal2,0) as IsSize, " & _
                    " " & _
                    " Convert(varchar(max),dbo.GetSampleCostsheetColorSizeDetailsString(cs.pRowID)) As ColorSizeDetails, " & _
                    " " & _
                    " ISNULL(cs.ColorID,'') As ColorID, ISNULL(gdColor.MainDescr,'') as ColorDs, cs.MaterialWidth, " & _
                    " ISNULL(mm.PurchUnitID,'') As UnitID, " & _
                    " UnitDs = (Case When lTrim(rTrim(ISNULL(gdUnit.Abbrv,''))) <> '' Then lTrim(rTrim(ISNULL(gdUnit.Abbrv,''))) Else lTrim(rTrim(ISNULL(gdUnit.MainDescr,''))) End), " & _
                    " ISNULL(cs.CalFormulaID, ISNULL(mm.CalFormulaID,'')) As CalFormulaID," & _
                    " CalFormulaDs = (CASE WHEN LTRIM(RTRIM(ISNULL(sysCal.SubDescr,''))) <> '' Then LTRIM(RTRIM(ISNULL(sysCal.SubDescr,''))) ELSE LTRIM(RTRIM(ISNULL(sysCal.MainDescr,''))) End), " & _
                    " ISNULL(cs.CalFormulaL, 0) As CalFormulaL, ISNULL(cs.CalFormulaW, 0) As CalFormulaW, ISNULL(cs.CalFormulaH, 0) As CalFormulaH, ISNULL(cs.CalFormulaNo, 0) As CalFormulaNo, " & _
                    " cs.Weight, 0 as recDirty, 1 As IsIncluded, ISNULL(cs.PackType, -1) As PackType " & _
                    " From SampleCostSheet cs " & _
                    " Inner Join vwMaterialMst mm On mm.pRowID = cs.MaterialID " & _
                    " Inner Join CategoryMst catg On catg.CategoryID = mm.CategoryID " & _
                    " LEFT JOIN sysData22 sysCal On sysCal.GenID = '04' AND sysCal.MainID = '00'  " & _
                    "              AND sysCal.SubID = ISNULL(cs.CalFormulaID, mm.CalFormulaID) " & _
                    " LEFT JOIN GenMst gdCatg On gdCatg.pGenRowID = catg.CategoryID " & _
                    " LEFT JOIN GenMst gdColor On gdColor.pGenRowID = cs.ColorID " & _
                    " LEFT JOIN GenMst gdUnit On gdUnit.pGenRowID = mm.PurchUnitID " & _
                    " Where cs.SRID = '" & Trim(strpRowID) & "' And cs.ComponentType = 1 "
                ' -------------------------------------------------------------------------------------

                ' ---- Production Activity and Overheads (Vendor's & Export's) ------------------------
                strQry &= " UNION " & _
                    " Select '' As CSRowID, cs.ComponentType, cs.SeqNo, cs.Rate, cs.BaseConsumption, " & _
                    " cs.WastePage, cs.Consumption, cs.numVal1, cs.numVal2, cs.numVal3, " & _
                    " cs.ComponentValue, cs.ComponentValueModified, cs.ComponentFormula, cs.AddOnInfo, " & _
                    " ISNULL(cs.ComponentID,'') As ComponentID, ISNULL(gdParam.MainDescr,'') as ComponentDescr, " & _
                    " 0 As ItemTypeID, '' as ItemNo, '' As CategoryID, '' as CategoryDs, 0 As IsColor, 0 as IsSize, " & _
                    " " & _
                    " Convert(varchar(max),'') As ColorSizeDetails, " & _
                    " " & _
                    " ISNULL(cs.ColorID,'') As ColorID, '' as ColorDs, cs.MaterialWidth, '' As UnitID, '' As UnitDs, " & _
                    " '' As CalFormulaID, '' As CalFormulaDs, 0 As CalFormulaL, 0 As CalFormulaW, 0 As CalFormulaH, 0 As CalFormulaNo, " & _
                    " 0 As Weight, 0 as recDirty, 1 As IsIncluded, -1 As PackType " & _
                    " From SampleCostSheet cs " & _
                    " Inner Join GenMst gdParam On gdParam.pGenRowID = cs.ComponentID " & _
                    " Where cs.SRID = '" & Trim(strpRowID) & "' And cs.ComponentType in (2, 8, 9) "
                ' -------------------------------------------------------------------------------------

                '' -------------------------------------------------------------------------------------

            End If
            strQry &= " Order by ComponentType, ItemTypeID, SeqNo, CSRowID "
            dsItem = CommonFxn.GetData(strQry)

            For intCSLoop As Integer = 0 To dsItem.Tables(0).Rows.Count - 1

                Select Case dsItem.Tables(0).Rows(intCSLoop).Item("ComponentType")
                    Case "1"
                        strCSID = "SampleCostsheetMaterial"
                    Case "2"
                        strCSID = "SampleCostsheetProduction"
                    Case "8"
                        strCSID = "SampleCostsheetVendorsOverhead"
                    Case "9"
                        strCSID = "SampleCostsheetExportsOverhead"
                    Case Else
                        Return ""
                End Select

                strAddString &= IIf(Trim(strAddString) = "", "", ")ROW(")
                strAddString &= strCSID & "_addItem( '" & Trim(dsItem.Tables(0).Rows(intCSLoop).Item("CSRowID")) & "'," _
                  & "" & Format(dsItem.Tables(0).Rows(intCSLoop).Item("SeqNo"), "0") & "," _
                  & "'" & Format(dsItem.Tables(0).Rows(intCSLoop).Item("Rate"), "0.00") & "'," _
                  & "'" & Format(dsItem.Tables(0).Rows(intCSLoop).Item("BaseConsumption"), "0.0000") & "'," _
                  & "'" & Format(dsItem.Tables(0).Rows(intCSLoop).Item("WastePage"), "0.00") & "'," _
                  & "'" & Format(dsItem.Tables(0).Rows(intCSLoop).Item("Consumption"), "0.0000") & "'," _
                  & "'" & Format(dsItem.Tables(0).Rows(intCSLoop).Item("ComponentValue"), "0.00") & "'," _
                  & "" & Format(dsItem.Tables(0).Rows(intCSLoop).Item("ComponentValueModified"), "0") & "," _
                  & "" & Format(dsItem.Tables(0).Rows(intCSLoop).Item("ComponentFormula"), "0") & "," _
                  & "'" & Trim(dsItem.Tables(0).Rows(intCSLoop).Item("ComponentID")) & "'," _
                  & "'" & Replace(Trim(dsItem.Tables(0).Rows(intCSLoop).Item("ComponentDescr")), "'", "&#39;") & "'," _
                  & "'" & Format(dsItem.Tables(0).Rows(intCSLoop).Item("ItemTypeID"), "00") & "'," _
                  & "'" & FrontObject.removeZeros(dsItem.Tables(0).Rows(intCSLoop).Item("ItemNo")) & "'," _
                  & "'" & Trim(dsItem.Tables(0).Rows(intCSLoop).Item("CategoryID")) & "'," _
                  & "'" & Replace(Trim(dsItem.Tables(0).Rows(intCSLoop).Item("CategoryDs")), "'", "&#39;") & "'," _
                  & "" & Format(dsItem.Tables(0).Rows(intCSLoop).Item("IsColor"), "0") & "," _
                  & "" & Format(dsItem.Tables(0).Rows(intCSLoop).Item("IsSize"), "0") & "," _
                  & "'" & Trim(dsItem.Tables(0).Rows(intCSLoop).Item("ColorID")) & "'," _
                  & "'" & Replace(Trim(dsItem.Tables(0).Rows(intCSLoop).Item("ColorDs")), "'", "&#39;") & "'," _
                  & "'" & Format(dsItem.Tables(0).Rows(intCSLoop).Item("MaterialWidth"), "0.00") & "'," _
                  & "'" & Trim(dsItem.Tables(0).Rows(intCSLoop).Item("UnitID")) & "'," _
                  & "'" & Replace(Trim(dsItem.Tables(0).Rows(intCSLoop).Item("UnitDs")), "'", "&#39;") & "'," _
                  & " " & Val(dsItem.Tables(0).Rows(intCSLoop).Item("PackType")) & "," _
                  & "'" & Trim(dsItem.Tables(0).Rows(intCSLoop).Item("CalFormulaID")) & "'," _
                  & "'" & Replace(Trim(dsItem.Tables(0).Rows(intCSLoop).Item("CalFormulaDs")), "'", "&#39;") & "'," _
                  & "" & Format(dsItem.Tables(0).Rows(intCSLoop).Item("CalFormulaL"), "0.0000") & "," _
                  & "" & Format(dsItem.Tables(0).Rows(intCSLoop).Item("CalFormulaW"), "0.0000") & "," _
                  & "" & Format(dsItem.Tables(0).Rows(intCSLoop).Item("CalFormulaH"), "0.0000") & "," _
                  & "" & Format(dsItem.Tables(0).Rows(intCSLoop).Item("CalFormulaNo"), "0.0000") & "," _
                  & "" & Format(dsItem.Tables(0).Rows(intCSLoop).Item("IsIncluded"), "0") & "," _
                  & "'" & Replace(Trim(dsItem.Tables(0).Rows(intCSLoop).Item("AddOnInfo")), "'", "&#39;") & "'," _
                  & "" & Format(dsItem.Tables(0).Rows(intCSLoop).Item("numVal1"), "0") & "," _
                  & "" & Format(dsItem.Tables(0).Rows(intCSLoop).Item("numVal2"), "0") & "," _
                  & "" & Format(dsItem.Tables(0).Rows(intCSLoop).Item("numVal3"), "0") & "," _
                  & "'" & Replace(Trim(dsItem.Tables(0).Rows(intCSLoop).Item("ColorSizeDetails")), "'", "&#39;") & "'," _
                  & "'" & Format(dsItem.Tables(0).Rows(intCSLoop).Item("Weight"), "0.000") & "'" _
                  & ");" & vbNewLine
            Next

            Return strAddString
        End Function
#End Region

#Region "Get Currency Conv Rate"
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetCurrencyConversionRate(ByVal strCurrID As String) As String
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            GetCurrencyConversionRate = CommonFxn.GetCurrencyConversionRate(strCurrID, CommonLayer.Common.CurrencyType.Local)
        End Function
#End Region
        Public Function CreateThemeMaster(ByVal strThemeDescr As String) As String

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            Dim strTheme, strThemeID, strpGenRowID, strLocID As String
            Dim Dataset As New DataSet
            strTheme = ""
            strThemeID = ""
            strLocID = ""

            'Generate the Primary Key
            strLocID = CommonFxn.ApplicationValues.Item("Location")
            'CommonFxn.ExecuteQuery("Begin Tran")

            ''****** For Exist Value Or not******''
            strQry = "Select pGenRowID As pRowID, ISnull(MainDescr,'') as displayname from GenMst  where GenID='007' and MainDescr = '" & strThemeDescr & "'"
            Dataset = CommonFxn.GetData(strQry)

            If Dataset.Tables(0).Rows.Count < 1 Then

                strQry = "Select ISNULL(Max(pGenrowID),0) as pGenRowID From GenMst where LOCID = '" & strLocID & "'"
                Dataset = CommonFxn.GetData(strQry)
                strpGenRowID = strLocID & Format(Val(Mid(Dataset.Tables(0).Rows(0).Item("pGenRowID"), 4)) + 1, "0000000")

                strQry = " Insert into GenMst(pGenRowID, LocID, " & _
                    " GenID, MainID, SubID, Abbrv, MainDescr, SubDescr, numVal1, " & _
                    " numVal2, numVal3, numVal4, numVal5, numVal6,numVal7, chrVal1, chrVal2, " & _
                    " chrVal3, dtVal1, recEnable, recDirty, recUser, ProuteID, SrouteID ) " & _
                    " Values ( '" & strpGenRowID & "', " & _
                    " '" & strLocID & "', '007', " & _
                    " '', '', " & _
                    " '', " & _
                    " '" & Replace(strThemeDescr, "'", "''") & "', " & _
                    " '', " & _
                    " '0', '0', " & _
                    " '0', '0', " & _
                    " '0', '0', " & _
                    " '0', " & _
                    " '0', " & _
                    " '0', " & _
                    " '0', " & _
                    " Null, " & _
                    " '1', '1', '" & CommonFxn.User.ID & "', " & _
                    "'Null', " & _
                    "'Null')"
                If CommonFxn.ExecuteQuery(strQry, "007|" & strpGenRowID, "Insertion", "General Master") < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Return ""
                End If
                Return Trim(strpGenRowID)
            Else
                Return Trim(Dataset.Tables(0).Rows(0).Item("pRowID"))
            End If
        End Function
#End Region

#Region "Client Side Script"
        Public Function BuildClientSideScript_Critical() As String
            Dim iLoop As Integer
            Dim strSomeScript, sIsDefect As String

            strSomeScript = ""
            '' --- Put Heading & Initiate JS --------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("CriticalJS", "AddOns/Critical.js")
            strSomeScript &= FrontObject.JSComboArrayX(FrontObject.GetGenMstDataTable("045", "", "LocID='SYS'", "", "pGenRowID"), "InspectionStage")
            strSomeScript &= "Critical_setVars( " & IIf(blnEditCritical, 2, intMode) & ", " & CommonFxn.User.ScreenType & ");" & vbNewLine
            '' --------------------------------------------------------------------------------------------

            '' --- Add Item -------------------------------------------------------------------------------
            For iLoop = 0 To dtCritical.Rows.Count - 1
                sIsDefect = Val(dtCritical.Rows(iLoop).Item("IsCritical")) & "|" & Val(dtCritical.Rows(iLoop).Item("IsMajor")) & "|" & Val(dtCritical.Rows(iLoop).Item("IsMinor"))
                strSomeScript &= "Critical_addItem('" & Trim(dtCritical.Rows(iLoop).Item("pRowID")) & "', " _
                    & " '" & Replace(Replace(Replace(Trim(dtCritical.Rows(iLoop).Item("DefectDescr")), "'", "&#39;"), Chr(10), ""), Chr(13), "\n") & "', " _
                    & " '" & Trim(dtCritical.Rows(iLoop).Item("ActivityID")) & "', '" & Trim(sIsDefect) & "', " _
                    & " " & Val(dtCritical.Rows(iLoop).Item("IsSelected")) & ");" & vbNewLine
            Next
            '' --------------------------------------------------------------------------------------------

            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "Critical_SetIndex(Critical_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function
        Dim iSourceCount As Integer
        Dim strSourceDescr As String
        Public Function BuildClientSideScript_Component() As String
            Dim intCount, iInUseCount, iloop As Integer
            Dim strSomeScript, strPRowID, strCompDescr, strSourceDescrID As String

            strSomeScript = "" : strPRowID = "" : strCompDescr = "" : strSourceDescr = "" : strSourceDescrID = ""
            iInUseCount = 0

            '' --- Put Heading & Initiate JS --------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ComponentJS", "AddOns/Component.js")
            strSomeScript &= "Component_setVars( 2, " & CommonFxn.User.ScreenType & ");" & vbNewLine
            '' --------------------------------------------------------------------------------------------

            '' --- Add Item -------------------------------------------------------------------------------
            'If IsNothing(dtComponentList) OrElse dtComponentList.Rows.Count < 1 Then Return
            iSourceCount = dtComponentSource.Rows.Count()
            Dim cboSourcestring = ""
            For iloop = 0 To iSourceCount - 1
                If Trim(dtComponentSource.Rows(iloop).Item("MainDescr")) <> "" Then cboSourcestring &= IIf(Trim(cboSourcestring) = "", "", "|") & Trim(dtComponentSource.Rows(iloop).Item("MainDescr")) & "~" & Trim(dtComponentSource.Rows(iloop).Item("pGenRowID"))
            Next
            For intCount = 0 To dtComponentList.Rows.Count - 1
                strPRowID = Trim(dtComponentList.Rows(intCount).Item("pRowID"))
                strCompDescr = Replace(Trim(dtComponentList.Rows(intCount).Item("ComponentDescription")), "'", "&#39;")
                strSourceDescrID = Trim(dtComponentList.Rows(intCount).Item("SourceDescrID"))
                If (iSourceCount < 1) Then
                    strSourceDescr = Replace(Trim(dtComponentList.Rows(intCount).Item("SourceDescr")), "'", "&#39;")
                Else
                    strSourceDescr = cboSourcestring
                End If
                iInUseCount = Val(dtComponentList.Rows(intCount).Item("InUseCount"))
                strSomeScript &= "Component_addItem('" & strPRowID & "', '" & strCompDescr & "', '" & strSourceDescr & "'," & iInUseCount & " , " & iSourceCount & " , '" & strSourceDescrID & "');" & vbNewLine
            Next
            If dtComponentList.Rows.Count = 1 And iSourceCount > 1 Then
                strSomeScript &= "Component_addItem('','','" & cboSourcestring & "',0,1,'');" & vbNewLine
            Else
                If (iSourceCount < 1) Then
                    strSomeScript &= "Component_addItem('','', '', 0,0,'');" & vbNewLine
                Else
                    strSomeScript &= "Component_addItem('','','" & cboSourcestring & "',0,1,'');" & vbNewLine
                End If

            End If

            '' --------------------------------------------------------------------------------------------

            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "Component_SetIndex(Component_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function

        Public Function BuildClientSideScript_Color() As String
            Dim k, iRemoveFlag, iColorApplicable As Integer
            Dim strSomeScript, strPRowID, strColorID, strColorDescr, strDefaultColorID As String

            strSomeScript = "" : strPRowID = "" : strColorID = "" : strColorDescr = "" : strDefaultColorID = ""
            iRemoveFlag = 0 : iColorApplicable = 0

            strDefaultColorID = Trim(dtHdr.Rows(0).Item("ColorID"))
            iColorApplicable = Val(dtHdr.Rows(0).Item("ColorApplicable"))

            '' --- Put Heading & Initiate JS --------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ColorJS", "AddOns/Color.js")
            strSomeScript &= "Color_setVars(2," & CommonFxn.User.ScreenType & ",'" & strDefaultColorID & "'," & iColorApplicable & ");" & vbNewLine
            '' --------------------------------------------------------------------------------------------

            '' --- Add Item -------------------------------------------------------------------------------
            For k = 0 To dtColor.Rows.Count - 1
                strPRowID = Trim(dtColor.Rows(k).Item("pRowID"))
                strColorID = Trim(dtColor.Rows(k).Item("ColorID"))
                strColorDescr = Replace(Trim(dtColor.Rows(k).Item("ColorDescr")), "'", "&#39;")
                iRemoveFlag = Val(dtColor.Rows(k).Item("RemoveFlag"))
                strSomeScript &= "Color_addItem('" & strPRowID & "','" & strColorID & "','" & strColorDescr & "'," & iRemoveFlag & ");" & vbNewLine
            Next

            '' --------------------------------------------------------------------------------------------

            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "Color_SetIndex(Color_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function

        Public Function BuildClientSideScript_PriceQuote() As String
            Dim intCount, iRemoveFlag, iDefaultID As Integer
            Dim strSomeScript, strPRowID, strQtyVolume, strTargetCost, strQuotedPrice, strRemarks As String

            strSomeScript = "" : strPRowID = ""
            iRemoveFlag = 0 : iDefaultID = 0

            '' --- Put Heading & Initiate JS --------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("SRRateJS", "AddOns/SRRate.js")
            strSomeScript &= "PriceQuote_setVars(" & intMode & "," & CommonFxn.User.ScreenType & ",'" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~33") & "'," & IIf(blnEditPriceQuote, 1, 0) & ");" & vbNewLine
            '' --------------------------------------------------------------------------------------------

            '' --- Add Item -------------------------------------------------------------------------------
            For intCount = 0 To dtDtl.Rows.Count - 1
                strPRowID = Trim(dtDtl.Rows(intCount).Item("pRowID"))
                iDefaultID = Trim(dtDtl.Rows(intCount).Item("DeafultID"))
                strQtyVolume = Format(dtDtl.Rows(intCount).Item("QtyVolume"), "##0")
                strTargetCost = Format(dtDtl.Rows(intCount).Item("TargetCost"), "##0.###")
                strQuotedPrice = Format(dtDtl.Rows(intCount).Item("QuotedPrice"), "##0.###")
                strRemarks = Replace(Replace(Replace(Trim(dtDtl.Rows(intCount).Item("Remarks")), "'", "&#39;"), Chr(10), ""), Chr(13), "<br>")
                iRemoveFlag = Val(dtDtl.Rows(intCount).Item("RemoveFlag"))

                strSomeScript &= "PriceQuote_addItem('" & strPRowID & "'," & _
                                                    "" & iDefaultID & "," & _
                                                    "'" & strQtyVolume & "'," & _
                                                    "'" & strTargetCost & "'," & _
                                                    "'" & strQuotedPrice & "'," & _
                                                    "'" & strRemarks & "'," & _
                                                    "" & iRemoveFlag & ");" & vbNewLine
            Next
            If intCount = 0 Then strSomeScript &= "PriceQuote_addItem('', 1, '', '', '', '', 0);" & vbNewLine
            strSomeScript &= "PriceQuote_CheckPriceQuote();" & vbNewLine
            '' --------------------------------------------------------------------------------------------

            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "PriceQuote_SetIndex(PriceQuote_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function

        Public Function BuildClientSideScript_ProductSpecification() As String
            Dim strSomeScript As String

            strSomeScript = ""
            ' ------- Get Object Values to Save -------------------------------------
            strSomeScript &= " function jsOnSave_ProductSpecification() { " & vbNewLine
            strSomeScript &= "    var i, sSaveStr='', jFldSep = '!~|'; " & vbNewLine
            If (Not IsNothing(dtProdSpecs) AndAlso dtProdSpecs.Rows.Count > 0) Then
                strSomeScript &= "   for (i = 0; i < " & dtProdSpecs.Rows.Count & "; i++) { " & vbNewLine
                strSomeScript &= "     sSaveStr += (IsBlank(sSaveStr) ? '' : '|~!') " & vbNewLine
                strSomeScript &= "            + GetValueByID('hdProdSpec_RowID_' + i, '') " & vbNewLine
                strSomeScript &= "            + jFldSep + GetValueByID('hdProdSpec_ProdSpecsID_' + i, '')" & vbNewLine
                strSomeScript &= "            + jFldSep + GetValueByID('txtProdSpec_SRProdDescr_' + i, '');" & vbNewLine
                strSomeScript &= "    } // for " & vbNewLine
            End If
            strSomeScript &= "    SetValueByID('hdProductSpecification_Save','',sSaveStr); " & vbNewLine
            strSomeScript &= "    return true; 	 " & vbNewLine
            strSomeScript &= " } " & vbNewLine
            '------------------------------------------------------------------------
            Return strSomeScript
        End Function

        Public Function BuildClientSideScript_Image() As String
            Dim strSomeScript, strVal As String

            strSomeScript = ""
            ' ------- Get Object Values to Save -------------------------------------
            strSomeScript &= " function jsOnSave_Images() { " & vbNewLine
            strSomeScript &= "    var i, sSaveStr='', jFldSep = '!~|', oHdRowID, oTxtDescr, oChkEnable; " & vbNewLine
            If (Not IsNothing(dtImage) AndAlso dtImage.Rows.Count > 0) Then
                strSomeScript &= "   for (i = 0; i < " & dtImage.Rows.Count & "; i++) { " & vbNewLine
                strSomeScript &= "     sSaveStr += (IsBlank(sSaveStr) ? '' : '|~!') " & vbNewLine
                strSomeScript &= "            + GetValueByID('hdImage_RowID_' + i, '') " & vbNewLine
                strSomeScript &= "            + jFldSep + GetValueByID('txtImage_Title_' + i, '')" & vbNewLine
                strSomeScript &= "            + jFldSep + GetValueByID('chkImage_Include_' + i, 'nchk');" & vbNewLine
                strSomeScript &= "    } // for " & vbNewLine
            End If
            strSomeScript &= "    SetValueByID('hdSaveImages','',sSaveStr); " & vbNewLine
            strSomeScript &= "    return true; 	 " & vbNewLine
            strSomeScript &= " } " & vbNewLine
            '------------------------------------------------------------------------

            '------ Upload Multiple Image(s) ----------------------------------------
            strSomeScript &= " function Upload_SRImageEntry() { " & vbNewLine
            ' ----- Build Param Text ----------------------
            strVal = "SR No.~" & FrontObject.removeZeros(strpRowID, 3)
            strVal &= "|Season~" & Trim(dtHdr.Rows(0).Item("SeasonDescr"))
            strVal &= "|Customer~" & IIf(IsAbbrv AndAlso Trim(dtHdr.Rows(0).Item("CustomerAbbrv")) <> "", Trim(dtHdr.Rows(0).Item("CustomerAbbrv")), Trim(dtHdr.Rows(0).Item("Customer")))
            strVal &= "|Theme~" & Trim(dtHdr.Rows(0).Item("ThemeDescr"))
            strVal &= "|Vendor~" & IIf(IsAbbrv AndAlso Trim(dtHdr.Rows(0).Item("VendorAbbrv")) <> "", Trim(dtHdr.Rows(0).Item("VendorAbbrv")), Trim(dtHdr.Rows(0).Item("Vendor")))
            If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                strVal &= "|Style No.~" & Trim(dtHdr.Rows(0).Item("ItemNo"))
            Else
                strVal &= "|Style No.~" & FrontObject.removeZeros(dtHdr.Rows(0).Item("ItemNo"), 2)
            End If
            If dtHdr.Rows(0).Item("ColorApplicable") = 1 And Trim(dtHdr.Rows(0).Item("ColorDescr")) <> "" Then strVal &= " - " & Trim(dtHdr.Rows(0).Item("ColorDescr"))
            strVal &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~" & Trim(dtHdr.Rows(0).Item("Team"))
            If InStr(Trim(dtHdr.Rows(0).Item("Team")), Trim(dtHdr.Rows(0).Item("TeamCoOrdinator"))) < 1 Then strVal &= " - " & Trim(dtHdr.Rows(0).Item("TeamCoOrdinator"))

            strVal &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~22")) & "~" & Trim(dtHdr.Rows(0).Item("ItemBriefDescr"))
            ' ---------------------------------------------

            strSomeScript &= "    jsShowUploadExpress('64', '" & Trim(strpRowID) & "|" & Trim(dtHdr.Rows(0).Item("SRImageRowID")) & "|" & Trim(dtHdr.Rows(0).Item("ItemID")) & "', '" & FrontObject.FixURL(strVal, False) & "','" & strOptionID & "', '" & btnSubmit.ClientID & "', 'center~center');" & vbNewLine
            strSomeScript &= " }" & vbNewLine
            '------------------------------------------------------------------------

            Return strSomeScript
        End Function

        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.SmplEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------
            '------------------------Js For Auto Complete Added By Niraj 13 Mar 2015-----'
            sbScript.Append("<script src='../Scripts/jquery-1.10.2.js' type='text/javascript'></script>" & vbNewLine)
            sbScript.Append("<script src='../Scripts/jquery-ui.js' type='text/javascript'></script>" & vbNewLine)
            '--------------------------------------------------------------------------------------------------------'


            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOver_JS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            Page.ClientScript.RegisterClientScriptInclude("DateFunctions_JS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/DateFunctions.js")
            Page.ClientScript.RegisterClientScriptInclude("CalculateCBMJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/CalculateCBM.js")
            Page.ClientScript.RegisterClientScriptInclude("VerifyMailIntimation", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Sampling/Scripts/VerifyMailIntimation.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('SAMPLEENTRY', SmplEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ----------------------------------------------------------------------

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            sbScript.Append("   SetValueByID('hdHasColor',''," & IsColor & ");" & vbNewLine)
            sbScript.Append("   SetValueByID('hdHasSize',''," & IsSize & ");" & vbNewLine)

            '--------- Tab View Related Functions ----------------------------------            
            sbScript.Append("var isTabView = " & IIf(IsTabView = 1, "true", "false") & ";" & vbNewLine)

            sbScript.Append("SaveClassicViewSetting();" & vbNewLine)

            sbScript.Append(" HideAllTabs(); " & vbNewLine)
            If IsTabView Then sbScript.Append(" ResetTabs(GetValueByID('hdSelectedTab'));" & vbNewLine)
            '-----------------------------------------------------------------------

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------

            '' ---- Critical --------------------------------------------------------
            sbScript.Append(BuildClientSideScript_Critical())
            '' ----------------------------------------------------------------------

            '' ---- Component -------------------------------------------------------
            sbScript.Append(BuildClientSideScript_Component())
            '' ----------------------------------------------------------------------

            '' ---- Color -----------------------------------------------------------
            sbScript.Append(BuildClientSideScript_Color())
            '' ----------------------------------------------------------------------

            '' ---- Price Quote -----------------------------------------------------
            sbScript.Append(BuildClientSideScript_PriceQuote())
            '' ----------------------------------------------------------------------

            '' ---- Product Specification -------------------------------------------
            sbScript.Append(BuildClientSideScript_ProductSpecification())
            '' ----------------------------------------------------------------------

            '' ---- Image -----------------------------------------------------------
            sbScript.Append(BuildClientSideScript_Image())
            '' ----------------------------------------------------------------------

            '' ---- Sample Costsheet ------------------------------------------------
            sbScript.Append(BuildClientSideScript_SampleCostSheet())
            '' ----------------------------------------------------------------------

            ' ---- On Page Load -----------------------------------------------------
            sbScript.Append("function pLoad() {" & vbNewLine)
            If blnRefresh Then
                sbScript.Append("   SetParentValueByID('hdStyleID', '', '" & strpRowID & "');" & vbNewLine)
                sbScript.Append("   SetParentAttributeByID('btnRefresh', '', 'click', '');" & vbNewLine)
            End If

            If intCloseMe = 1 Then sbScript.Append("   CloseME();" & vbNewLine)

            sbScript.Append("   SetAttributeByID('txtInspLevel', '', 'focus', '');" & vbNewLine)
            If Not Page.IsPostBack Then
                sbScript.Append("   jsSetWindowPosition(900, screen.availHeight - 20, true);" & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            ''------------------Script for Auto Complete Theme Added By Niraj 27 May 2015-----------------------------''

            sbScript.Append("   $(document).ready(function () { " & vbNewLine)
            sbScript.Append("   SearchTheme();" & vbNewLine)
            sbScript.Append("   });   function SearchTheme() {" & vbNewLine)
            sbScript.Append("   $('#hdTheme').autocomplete({" & vbNewLine)
            sbScript.Append("   source: function (request, response) {" & vbNewLine)
            sbScript.Append("  $.ajax({" & vbNewLine)
            sbScript.Append("    url: 'WebService.asmx/GetTheme'," & vbNewLine)
            sbScript.Append("    data: ""{'prefix':'"" + document.getElementById('hdTheme').value + ""'}"", " & vbNewLine)
            sbScript.Append("    dataType: 'json', " & vbNewLine)
            sbScript.Append("    type: 'POST'," & vbNewLine)
            sbScript.Append("    contentType: 'application/json; charset=utf-8'," & vbNewLine)
            sbScript.Append("    success: function (data) { " & vbNewLine)
            sbScript.Append("    response($.map(data.d, function (item) {" & vbNewLine)
            sbScript.Append("    return {" & vbNewLine)
            sbScript.Append("    label: item.split('|')[0]," & vbNewLine)
            sbScript.Append("    val: item.split('|')[1]" & vbNewLine)
            sbScript.Append("    }" & vbNewLine)
            sbScript.Append("      }))" & vbNewLine)
            sbScript.Append("    }," & vbNewLine)
            sbScript.Append("    error: function (response) {" & vbNewLine)
            sbScript.Append("    alert(response.responseText);" & vbNewLine)
            sbScript.Append("    }," & vbNewLine)
            sbScript.Append("   failure: function (response) {" & vbNewLine)
            sbScript.Append("   alert(response.responseText); " & vbNewLine)
            sbScript.Append("        } " & vbNewLine)
            sbScript.Append("     }); " & vbNewLine)
            sbScript.Append("   }," & vbNewLine)
            sbScript.Append("    select: function (e, i) {" & vbNewLine)
            sbScript.Append("   $('#hdThemeID').val(i.item.val);" & vbNewLine)
            sbScript.Append("  }, " & vbNewLine)
            sbScript.Append("  minLength: 1" & vbNewLine)
            sbScript.Append("  }) " & vbNewLine)
            sbScript.Append("  }; " & vbNewLine)

            ''-------------------------------------------------------------------------------------------------------------------------''
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub

#End Region

#Region "Mail Intimation"
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Function SendMail(ByVal sEmailData As String, ByVal sHDRPROWID As String) As String
            Dim sSubject, sMailBody, sMArray(), sSArray(), sEmailID, sAttachmentImg, sHTMLData As String
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            sSubject = "{" & Trim(CommonFxn.SystemValues.Item("ProductName")) & "} RE: " & " " & _
            "" & FrontObject.removeZeros(sHDRPROWID, 3) & " Sample Request successfully submitted."
            sMArray = sEmailData.Split("~")
            sHTMLData = ""
            ' ----- Send Mail's ------------------------------------------------
            Dim MailObj As New BuyerEaseBH.SendingMails(CommonFxn)

            For M = 0 To sMArray.Length - 1
                sAttachmentImg = ""
                sSArray = sMArray(M).Split("|")
                If sSArray.Length < 3 Then Continue For
                sMailBody = "Dear " & sSArray(2) & ","
                sEmailID = sSArray(3)
                sMailBody &= "<br/><br/>"
                sMailBody &= "Your sample has been entered in the System."
                sMailBody &= "<br/><br/>"
                sMailBody &= SmplMailData(Val(sSArray(0)), sAttachmentImg)
                If Not MailObj.SendMail_WithImg("", CommonFxn.User.Name, sEmailID, sSubject, sMailBody, sAttachmentImg, True, False) Then
                    FrontObject.EmailSendingLog(0, "SMPLVER", "Sample Verify Mail", sEmailID, sSubject, "", "", "", "", sHDRPROWID, "", 0, "", "")
                    Return "Mail could not send.!0"
                End If
                FrontObject.EmailSendingLog(1, "SMPLVER", "Sample Verify Mail", sEmailID, sSubject, "", "", "", "", sHDRPROWID, "", 0, "", "")


                ' ----- Update Mail Status -----------------------------------------
                If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                    Return "Mail successfully sent but Mail send status could not save in database.!0"
                End If
                If CommonFxn.ExecuteQuery("Update SampleRqstHdr Set " & IIf(Val(sSArray(0)) = 0, "VendorMail=Isnull(VendorMail,0)+1", "BuyerMail=Isnull(BuyerMail,0)+1") & "  Where pRowID='" & sHDRPROWID & "' ", sHDRPROWID, "Updation", "SampleRqstHdr") < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Return "Mail successfully sent but Mail send status could not save in database.!0"
                End If
                CommonFxn.ExecuteQuery("Commit Tran")

            Next

            Return "Mail successfully sent.!1"
        End Function
        Public Sub DisplaySmplMail()
            Dim strHTMLData As String = ""

            Session("HDRData") = dtHdr : Session("ImgData") = dtImage
            Response.Write("<table width='95%' cellspacing='0' cellpadding='0' border='0'>")
            Response.Write("<tr height='24px' class='silver'>")
            Response.Write("<td class='BorderLeft BorderBottom BorderTop questext2' nowrap='nowrap' valign='middle' width='2%'></td>")
            Response.Write("<td class='BorderLeft BorderBottom BorderTop questext2' nowrap='nowrap' valign='middle' >Name</td>")
            Response.Write("<td class='BorderLeft BorderBottom BorderTop questext2' nowrap='nowrap' valign='middle'  align='center'>Type</td>")
            Response.Write("<td class='BorderLeft BorderBottom BorderTop questext2' nowrap='nowrap' valign='middle' >EmailID</td>")
            Response.Write("<td class='BorderLeft BorderBottom BorderTop questext2' nowrap='nowrap' valign='middle'  align='center'>Mail Count</td>")

            If blnShowVendor Then
                Response.Write("<tr height='24px'>")
                Response.Write("<td class='BorderLeft BorderBottom BorderTop questext2' nowrap='nowrap' valign='middle' width='2%'>")
                Response.Write("<input type='checkbox' id='chk_VenMailID' name='chk_VenMailID' value='1' checked  />")
                Response.Write("<input type='hidden' id='hdHDRID' name='hdHDRID' value='" & Trim(dtHdr.Rows(0).Item("pRowID")) & "'  />")
                Response.Write("<input type='hidden' id='hdVenID' name='hdVenID' value='" & Trim(dtHdr.Rows(0).Item("VendorID")) & "'  />")
                Response.Write("<input type='hidden' id='hdVenDS' name='hdVenDS' value='" & Replace(IIf(IsAbbrv AndAlso Trim(dtHdr.Rows(0).Item("VendorAbbrv")) <> "", Trim(dtHdr.Rows(0).Item("VendorAbbrv")), Trim(dtHdr.Rows(0).Item("Vendor"))), "'", "&#39;") & "'  />")
                Response.Write("</td>")

                Response.Write("<td class='BorderLeft BorderBottom BorderTop questext2' nowrap='nowrap' valign='middle'>")
                Response.Write(Replace(IIf(IsAbbrv AndAlso Trim(dtHdr.Rows(0).Item("VendorAbbrv")) <> "", Trim(dtHdr.Rows(0).Item("VendorAbbrv")), Trim(dtHdr.Rows(0).Item("Vendor"))), "'", "&#39;"))
                Response.Write("</td>")

                Response.Write("<td class='BorderLeft BorderBottom BorderTop questext2' nowrap='nowrap' valign='middle'>")
                Response.Write("Vendor")
                Response.Write("</td>")

                Response.Write("<td class='BorderLeft BorderBottom BorderTop questext2 BorderRight' nowrap='nowrap' valign='middle'>")
                Response.Write("<input type=text name='Txt_VenMail' id='Txt_VenMail' value='" & Trim(dtHdr.Rows(0).Item("VenMail")) & "' readonly class='InputNoBorder questext2' style='BACKGROUND-COLOR: transparent; Width:98%;' />")
                Response.Write("</td>")

                Response.Write("<td class='BorderLeft BorderBottom BorderTop questext2 BorderRight' nowrap='nowrap' valign='middle'  align='center'>")
                Response.Write(Val(dtHdr.Rows(0).Item("VendorMailCount")))
                Response.Write("</td>")

                Response.Write("</tr>")
            End If
            Response.Write("<tr height='24px'>")
            Response.Write("<td class='BorderLeft BorderBottom BorderTop questext2' nowrap='nowrap' valign='middle' width='2%'>")
            Response.Write("<input type='checkbox' id='chk_BuyerMailID' name='chk_BuyerMailID' value='1'  " & IIf(Trim(dtHdr.Rows(0).Item("CustBuyerID")) = "", "disabled", " checked ") & "/>")
            Response.Write("<input type='hidden' id='hdBuyerID' name='hdBuyerID' value='" & Trim(dtHdr.Rows(0).Item("CustBuyerID")) & "'   />")
            Response.Write("<input type='hidden' id='hdBuyerDS' name='hdBuyerDS' value='" & Trim(dtHdr.Rows(0).Item("BuyerDS")) & "'   />")
            Response.Write("</td>")
            Response.Write("<td class='BorderLeft BorderBottom questext2' nowrap='nowrap' valign='middle'>")
            Response.Write(IIf(Trim(dtHdr.Rows(0).Item("CustBuyerID")) <> "", Trim(dtHdr.Rows(0).Item("BuyerDS")), "Buyer Not Select"))
            Response.Write("</td>")

            Response.Write("<td class='BorderLeft BorderBottom questext2' nowrap='nowrap' valign='middle'>")
            Response.Write("Buyer")
            Response.Write("</td>")

            Response.Write("<td class='BorderLeft BorderBottom questext2 BorderRight' nowrap='nowrap' valign='middle'>")
            Response.Write("<input type=text name='Txt_BuyerMail' id='Txt_BuyerMail' value='" & Trim(dtHdr.Rows(0).Item("BuyerMail")) & "' readonly class='InputNoBorder questext2' style='BACKGROUND-COLOR: transparent; Width:98%;' />")
            Response.Write("</td>")

            Response.Write("<td class='BorderLeft BorderBottom questext2 BorderRight' nowrap='nowrap' valign='middle' align='center'>")
            Response.Write(Val(dtHdr.Rows(0).Item("BuyerMailCount")))
            Response.Write("</td>")

            Response.Write("</tr>")





            Response.Write("</table>")
            Response.Write("<br>")
            Response.Write("<input type='submit' id='btnSendMail' name='btnSendMail' onclick=javascript:SendSampleVerifyMail() value='Send Mail' style='width:100px; height: 24px; margin-left: 4px;' class='InputButtonBorder XXSmall' />&nbsp;&nbsp;&nbsp;")



            'Response.Write(SmplMailData(1))
        End Sub
        Public Function SmplMailData(ByVal IType As Integer, Optional ByRef ImgList As String = "") As String
            Dim strHTMLData As String = ""
            Dim strDefaultImgRowID, strVal1, sTestURL, sTURLFORAttach As String
            Dim dr() As DataRow
            dtHdr = Session("HDRData")
            dtImage = Session("ImgData")
            If IsNothing(dtHdr) Then Return ""
            If dtHdr.Rows.Count < 1 Then Return ""
            strHTMLData &= "<table width='100%' cellspacing='0' cellpadding='0' border='0'>"
            strHTMLData &= "<tr height='24px'>"
            strHTMLData &= "<td colspan='6' style='FONT-VARIANT: small-caps;font-weight:bold;background-color: silver;border-Top: silver thin solid;color:#333333;text-decoration:none;font-size:11px;border-right:silver thin solid;' nowrap='nowrap' valign='middle' >"
            strHTMLData &= "Sample Detail&nbsp;"
            strHTMLData &= "</td>"
            strHTMLData &= "</tr>"

            strHTMLData &= "<tr height='24px'>"
            strHTMLData &= "<td style='border-left: silver thin solid;border-Top: silver thin solid;color:#333333;text-decoration:none;font-size:11px;' nowrap='nowrap' valign='middle' width='2%'>Customer&nbsp;</td> "
            strHTMLData &= "<td style='border-left: #e2e2e2 1px solid;border-Top: silver thin solid;color:#333333;text-decoration:none;font-size:11px;width: 28%;'>"
            strHTMLData &= Replace(IIf(IsAbbrv AndAlso Trim(dtHdr.Rows(0).Item("CustomerAbbrv")) <> "", Trim(dtHdr.Rows(0).Item("CustomerAbbrv")), Trim(dtHdr.Rows(0).Item("Customer"))), "'", "&#39;")
            strHTMLData &= "</td>"
            strHTMLData &= "<td style='border-left: #e2e2e2 1px solid;border-Top: silver thin solid;color:#333333;text-decoration:none;font-size:11px;' nowrap='nowrap' valign='middle' width='2%'>Department&nbsp;</td>"
            strHTMLData &= "<td style='border-left: #e2e2e2 1px solid;border-Top: silver thin solid;color:#333333;text-decoration:none;font-size:11px;width: 28%;'>"
            strHTMLData &= Replace(dtHdr.Rows(0).Item("Department"), "'", "&#39;")
            strHTMLData &= "</td>"
            strHTMLData &= "<td style='border-left: silver thin solid;border-Top: silver thin solid;color:#333333;text-decoration:none;font-size:11px;' nowrap='nowrap' valign='middle' width='2%'>SO Ref.&nbsp;</td> "
            strHTMLData &= "<td style='border-left: #e2e2e2 1px solid;border-Top: silver thin solid;color:#333333;text-decoration:none;font-size:11px;width: 28%;border-right:silver thin solid;'>"
            strHTMLData &= Replace(Trim(dtHdr.Rows(0).Item("SampleSubRefID")), "'", "&#39;") & ",&nbsp;" & Replace(Trim(dtHdr.Rows(0).Item("SampleRefOrderNo")), "'", "&#39;")
            strHTMLData &= "</td>"
            strHTMLData &= "</tr>"

            strHTMLData &= "<tr height='24px'>"
            strHTMLData &= "<td style='border-left: silver thin solid;border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;' nowrap='nowrap' valign='middle' width='2%'>" & IIf(blnShowVendor, "Vendor", "Company") & "&nbsp;</td>"
            strHTMLData &= "<td style='border-left: #e2e2e2 1px solid;border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;width: 28%;' >"
            strHTMLData &= Replace(IIf(IsAbbrv AndAlso Trim(dtHdr.Rows(0).Item("VendorAbbrv")) <> "", Trim(dtHdr.Rows(0).Item("VendorAbbrv")), Trim(dtHdr.Rows(0).Item("Vendor"))), "'", "&#39;")
            strHTMLData &= "</td>"
            strHTMLData &= "<td style='border-left: #e2e2e2 1px solid;border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;' nowrap='nowrap' valign='middle' width='2%'>" & IIf(IType = 0, "", "Buyer") & "&nbsp;</td>"
            strHTMLData &= "<td style='border-left: #e2e2e2 1px solid;border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;width: 28%;'>"
            strHTMLData &= IIf(IType = 0, "", Replace(dtHdr.Rows(0).Item("BuyerDS"), "'", "&#39;"))
            strHTMLData &= "</td>"
            strHTMLData &= "<td style='border-left: #e2e2e2 1px solid;border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;' nowrap='nowrap' valign='middle' width='2%'>Sample Type&nbsp;</td>"
            strHTMLData &= "<td style='border-left: #e2e2e2 1px solid;border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;width: 28%;border-right:silver thin solid;'>"
            strHTMLData &= Replace(dtHdr.Rows(0).Item("STypeDS"), "'", "&#39;")
            strHTMLData &= "</td>"
            strHTMLData &= "</tr>"
            'ContactPerDS
            strHTMLData &= "<tr height='24px'>"
            strHTMLData &= "<td style='border-left: silver thin solid;border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;' nowrap='nowrap' valign='middle' width='2%'>Contact Person&nbsp;</td> "
            strHTMLData &= "<td style='border-left: #e2e2e2 1px solid;border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;width: 28%;'>"
            strHTMLData &= Replace(dtHdr.Rows(0).Item("ContactPerDS"), "'", "&#39;")
            strHTMLData &= "</td>"
            strHTMLData &= "<td style='border-left: #e2e2e2 1px solid;border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;' valign='middle' width='2%'>Season&nbsp;</td>"
            strHTMLData &= "<td style='border-left: #e2e2e2 1px solid;border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;width: 28%;'>"
            strHTMLData &= Replace(dtHdr.Rows(0).Item("SeasonDescr"), "'", "&#39;")
            strHTMLData &= "</td>"
            strHTMLData &= "<td style='border-left: #e2e2e2 1px solid;border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;' nowrap='nowrap' valign='middle' width='2%'>" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~21") & "&nbsp;</td> "
            strHTMLData &= "<td style='border-left: #e2e2e2 1px solid;border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;width: 28%;border-right:silver thin solid;'>"
            strHTMLData &= CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("RqstDT"))
            strHTMLData &= "</td>"
            strHTMLData &= "</tr>"


            strHTMLData &= "<tr height='24px'>"
            strHTMLData &= "<td style='border-left: silver thin solid;border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;' valign='middle' width='2%'>Factory&nbsp;</td> "
            strHTMLData &= "<td style='border-left: #e2e2e2 1px solid;border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;width: 28%;'>"
            strHTMLData &= Replace(dtHdr.Rows(0).Item("Vendor2"), "'", "&#39;")
            strHTMLData &= "</td>"
            strHTMLData &= "<td style='border-left: #e2e2e2 1px solid;border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;' nowrap='nowrap' valign='middle' width='2%'>" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25") & "&nbsp;</td> "
            strHTMLData &= "<td style='border-left: #e2e2e2 1px solid;border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;width: 28%;'>"
            strHTMLData &= Trim(dtHdr.Rows(0).Item("ThemeDescr"))
            strHTMLData &= "</td>"
            strHTMLData &= "<td style='border-left: #e2e2e2 1px solid;border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;' nowrap='nowrap' valign='middle' width='2%'>" & IIf(CommonFxn.User.ContactType = 2, "", CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~22")) & "&nbsp;</td> "
            strHTMLData &= "<td style='border-left: #e2e2e2 1px solid;border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;width: 28%;border-right:silver thin solid;'>"
            strHTMLData &= CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ReqdDt"))
            strHTMLData &= "</td>"
            strHTMLData &= "</tr>"

            strHTMLData &= "<tr height='24px'>"
            strHTMLData &= "<td style='border-left: silver thin solid;border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;' nowrap='nowrap' valign='middle' width='2%'>Po Ref.&nbsp;</td> "
            strHTMLData &= "<td style='border-left: #e2e2e2 1px solid;border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;width: 28%;' >"
            strHTMLData &= Replace(Trim(dtHdr.Rows(0).Item("PORef")), "'", "&#39;")
            strHTMLData &= "</td>"
            strHTMLData &= "<td style='border-left: #e2e2e2 1px solid;border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;' nowrap='nowrap' valign='middle' width='2%'>Qty Dispatched&nbsp;</td> "
            strHTMLData &= "<td style='border-left: #e2e2e2 1px solid;border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;width: 28%;' >"
            strHTMLData &= Format(dtHdr.Rows(0).Item("DispatchedQty"), "##0")
            strHTMLData &= "</td>"
            strHTMLData &= "<td style='border-left: #e2e2e2 1px solid;border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;' nowrap='nowrap' valign='middle' width='2%'>&nbsp;</td> "
            strHTMLData &= "<td style='border-left: #e2e2e2 1px solid;border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;width: 28%;border-right:silver thin solid;' >"
            strHTMLData &= ""
            strHTMLData &= "</td>"
            strHTMLData &= "</tr>"

            'Style Detail Start
            strHTMLData &= "<tr height='24px'>"
            strHTMLData &= "<td colspan='6' style='FONT-VARIANT: small-caps;font-weight:bold;background-color: silver;border-left:silver thin solid;border-Top: silver thin solid;color:#333333;text-decoration:none;font-size:11px;border-right:silver thin solid;' nowrap='nowrap' valign='middle' >"
            strHTMLData &= "Style Detail&nbsp;"
            strHTMLData &= "</td>"
            strHTMLData &= "</tr>"

            strHTMLData &= "<tr height='24px'>"
            strHTMLData &= "<td style='border-left:silver thin solid;border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;' nowrap='nowrap' valign='middle' width='2%'>Style No.&nbsp;</td> "
            strHTMLData &= "<td colspan='2' style='border-left: #e2e2e2 1px solid;border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;width: 28%;' >"
            If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                strHTMLData &= Replace(Trim(dtHdr.Rows(0).Item("ItemNo")), "'", "&#39;")
            Else
                strHTMLData &= Replace(FrontObject.removeZeros(dtHdr.Rows(0).Item("ItemNo"), 2), "'", "&#39;")
            End If
            strHTMLData &= "</td>"
            strHTMLData &= "<td colspan='3' rowspan='3' style='border-left: #e2e2e2 1px solid;border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;width: 28%;border-right:silver thin solid;' valign='top' align='center'>"
            strVal1 = "" : ImgList = "" : sTURLFORAttach = ""
            If Not IsNothing(dtImage) Then
                If dtImage.Rows.Count > 0 Then
                    strDefaultImgRowID = Trim(dtHdr.Rows(0).Item("SRImageRowID"))
                    If Trim(strDefaultImgRowID) = "" AndAlso Not IsNothing(dtImage) AndAlso dtImage.Rows.Count > 0 Then strDefaultImgRowID = Trim(dtImage.Rows(0).Item("pRowID"))
                    dr = dtImage.Select("pRowID='" & strDefaultImgRowID & "'")
                    If dr.Length > 0 Then
                        If Trim(dr(0).Item("ImageName")) <> "" Then
                            'strVal1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) _
                            '            & "SRImage\" & Trim(dr(0).Item("ImageName"))
                            'strVal1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                            '           "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(strVal1, "/", "!~|") & _
                            '           "&Width=140&Height=140"
                            sTestURL = "cid:Img" & Trim(IType) & ""
                            sTURLFORAttach = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Output/SRImage/" & Trim(dr(0).Item("ImageName"))
                            strHTMLData &= "<img style='cursor: pointer' alt='View Image' src='" & sTestURL & "' height='140px'  Width='140px' />"
                            ImgList &= IIf(ImgList <> "", Chr(7) & Server.MapPath(sTURLFORAttach) & "|Img" & IType, Server.MapPath(sTURLFORAttach) & "|Img" & IType)
                        Else : strHTMLData &= "&nbsp;"
                        End If
                    End If

                End If
            End If
            strHTMLData &= "</td>"
            strHTMLData &= "</tr>"

            strHTMLData &= "<tr height='24px'>"
            strHTMLData &= "<td style='border-left:silver thin solid;border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;' nowrap='nowrap' valign='middle' width='2%'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~17")) & "&nbsp;</td> "
            strHTMLData &= "<td colspan='2' style='border-left: #e2e2e2 1px solid;border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;width: 28%;' >"
            strHTMLData &= Replace(dtHdr.Rows(0).Item("CustRefNo"), "'", "&#39;")
            strHTMLData &= "</td>"
            strHTMLData &= "</tr>"
            strHTMLData &= "<tr height='24px'>"
            strHTMLData &= "<td style='border-left: silver thin solid;border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;' nowrap='nowrap' valign='middle' width='2%'>" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~22") & "&nbsp;</td> "
            strHTMLData &= "<td colspan='2' style='border-left: #e2e2e2 1px solid;border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;width: 28%;' >"
            strHTMLData &= Replace(dtHdr.Rows(0).Item("ItemBriefDescr"), "'", "&#039;")
            strHTMLData &= "</td>"
            strHTMLData &= "</tr>"


            strHTMLData &= "<tr height='24px'>"
            strHTMLData &= "<td colspan='6' style='FONT-VARIANT: small-caps;font-weight:	bold;background-color: silver;border-left: silver thin solid;border-Top:silver thin solid;color:#333333;text-decoration:none;font-size:11px;' nowrap='nowrap' valign='middle' >"
            strHTMLData &= "Order Projections&nbsp;"
            strHTMLData &= "</td>"
            strHTMLData &= "</tr>"

            strHTMLData &= "<tr height='24px'>"
            strHTMLData &= "<td style='border-left: silver thin solid;border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;' nowrap='nowrap' valign='middle' width='2%'>Qty&nbsp;</td> "
            strHTMLData &= "<td style='border-left: #e2e2e2 1px solid;border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;width: 28%;' >"
            strHTMLData &= Format(dtHdr.Rows(0).Item("ExpOrderQty"), "##0.####")
            strHTMLData &= "</td>"

            strHTMLData &= "<td style='border-left: #e2e2e2 1px solid;border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;' nowrap='nowrap' valign='middle' width='2%'>Value&nbsp;</td> "
            strHTMLData &= "<td style='border-left: #e2e2e2 1px solid;border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;width: 28%;' >"
            strHTMLData &= Format(dtHdr.Rows(0).Item("ExpOrderValue"), "##0.####")
            strHTMLData &= "</td>"

            strHTMLData &= "<td style='border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;' nowrap='nowrap' valign='middle' width='2%'>&nbsp;</td> "
            strHTMLData &= "<td style='border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;width: 28%;border-right:silver thin solid;' >"
            strHTMLData &= "</td>"
            strHTMLData &= "</tr>"

            strHTMLData &= "<tr height='24px'>"
            strHTMLData &= "<td style='border-left: silver thin solid;border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;' nowrap='nowrap' valign='middle' width='2%'>Order By&nbsp;</td> "
            strHTMLData &= "<td style='border-left: #e2e2e2 1px solid;border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;width: 28%;' >"
            strHTMLData &= CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ExpOrderShipDt"))
            strHTMLData &= "</td>"

            strHTMLData &= "<td style='border-left: #e2e2e2 1px solid;border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;' nowrap='nowrap' valign='middle' width='2%'>Ship By&nbsp;</td> "
            strHTMLData &= "<td style='border-left: #e2e2e2 1px solid;border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;width: 28%;' >"
            strHTMLData &= CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ExpOrderDt"))
            strHTMLData &= "</td>"

            strHTMLData &= "<td style='border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;' nowrap='nowrap' valign='middle' width='2%'>&nbsp;</td> "
            strHTMLData &= "<td style='border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;width: 28%;border-right:silver thin solid;' >"
            strHTMLData &= ""
            strHTMLData &= "</td>"
            strHTMLData &= "</tr>"


            'Team Detail Start
            strHTMLData &= "<tr height='24px'>"
            strHTMLData &= "<td colspan='6' style='FONT-VARIANT: small-caps;font-weight:bold;background-color: silver;border-Top: silver thin solid;color:#333333;text-decoration:none;font-size:11px;border-right:silver thin solid;' nowrap='nowrap' valign='middle' >"
            strHTMLData &= "Team Detail&nbsp;"
            strHTMLData &= "</td>"
            strHTMLData &= "</tr>"
            strHTMLData &= "<tr height='24px'>"
            strHTMLData &= "<td style='border-left: #e2e2e2 1px solid;border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;' nowrap='nowrap' valign='middle' width='2%'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "&nbsp;</td> "
            strHTMLData &= "<td colspan='5' style='border-left: #e2e2e2 1px solid;border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;width: 28%;border-right:silver thin solid;' >"
            strQry = Trim(dtHdr.Rows(0).Item("Team"))
            If InStr(strQry, Trim(dtHdr.Rows(0).Item("TeamCoOrdinator"))) < 1 Then strQry &= " - " & Trim(dtHdr.Rows(0).Item("TeamCoOrdinator"))
            strHTMLData &= Replace(strQry, " '", "&#39;")
            strHTMLData &= "</td>"
            strHTMLData &= "</tr>"

            strHTMLData &= "<tr height='24px'>"
            strHTMLData &= "<td style='border-left: silver thin solid;border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;' nowrap='nowrap' valign='middle' width='2%'>" & Replace(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01"), "'", "&#39;") & "&nbsp;</td> "
            strHTMLData &= "<td style='border-left: #e2e2e2 1px solid;border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;width: 28%;' >"
            strHTMLData &= Replace(dtHdr.Rows(0).Item("MR"), "'", "&#39;")
            strHTMLData &= "</td>"
            strHTMLData &= "<td style='border-left: #e2e2e2 1px solid;border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;' nowrap='nowrap' valign='middle' width='2%'>" & Replace(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03"), "'", "&#39;") & "&nbsp;</td> "
            strHTMLData &= "<td style='border-left: #e2e2e2 1px solid;border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;width: 28%;' >"
            strHTMLData &= Replace(dtHdr.Rows(0).Item("QRDSName"), "'", "&#39;")
            strHTMLData &= "</td>"

            strHTMLData &= "<td style='border-left: #e2e2e2 1px solid;border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;' nowrap='nowrap' valign='middle' width='2%'>" & Replace(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02"), "'", "&#39;") & "&nbsp;</td> "
            strHTMLData &= "<td style='border-left: #e2e2e2 1px solid;border-Top: #e2e2e2 1px solid;color:#333333;text-decoration:none;font-size:11px;width: 28%;border-right:silver thin solid;' >"
            strHTMLData &= Replace(dtHdr.Rows(0).Item("LRDSName"), "'", "&#39;")
            strHTMLData &= "</td>"
            strHTMLData &= "</tr>"
            'Team Detail End
            strHTMLData &= "<tr>"
            strHTMLData &= "<td style='border-top:silver thin solid;border-right:silver thin solid;' colspan='6'></td>"
            strHTMLData &= "</tr>"
            strHTMLData &= "</table>"

            Return strHTMLData
        End Function
#End Region
    End Class
End Namespace
