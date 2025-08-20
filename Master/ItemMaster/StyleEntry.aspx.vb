Namespace BuyerEaseBH

    Partial Class StyleEntry
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public ds, dsAsso As DataSet
        Public dtHdr, dtFormConfig, dtMatrix, dtSetSizes, dtItemSizes, dtStockLevel, dtRateList, dtCostsheet, dtCollection, dtKeyword, dtColorMatrix, dtSizePackMatrix, _
            dtColorSizeDetails, dtCmb20, dtCmb40, dtCmb40HQ, dtImage, dtQRParam As DataTable
        Public strProdID, strItemNo, strpRowID, strSrcRowID, strOptionID, strImageFileName, strSizeID, strParam, strReturnField, arr(), strAuditLog, strSizeCombo, strMaterialIDs As String
        Public intDtFormat, intMode, intSaveSuccess, IsSet, IsColor, IsSize, IsBOMColorSizeApplicability, IsTabView, intPackCalculation As Integer
        Public blnEditItem, blnEditStockLevel, blnViewStockLevel, blnEditSizeGroup, blnEditRateList, blnViewRateList, blnEditCostsheet, blnViewCostsheet, blnAlertColorLevel, blnShowVendor As Boolean
        Dim blnCanApprove, blnColorChanged, blnVendorsOverhead, blnFreight, blnContainerCapacity, blnSoneModification, blnAdvancedMode As Boolean
        Public blnLogisticFromItem, blnHologram, blnEditImage, blnImgDirty, blnQualityParam As Boolean
        Public intExShowNoShow As FrontCommon.FormContentShow
        '--------------------------------------------------------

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

#Region " Page Load "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here
            Ajax.Utility.RegisterTypeForAjax(GetType(StyleEntry))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            POFxn = New POClass(CommonFxn)
            blnShowVendor = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~18")) > 0
            IsBOMColorSizeApplicability = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~43"))
            intPackCalculation = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~48"))
            blnContainerCapacity = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~61")) > 0
            blnSoneModification = Val(CommonFxn.GetValidationValue(24)) > 0
            blnQualityParam = CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~51~88") > 0
            '--------------------------------------------------------

            strOptionID = Trim(Request("OptionID"))
            strpRowID = Trim(Request("pRowID"))
            intMode = Val(Request("intMode"))
            strProdID = Trim(Request("ProdID"))
            strParam = Trim(Request("Param"))
            strReturnField = Trim(Request("ReturnField"))

            'isSet = Val(Request("SetID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            blnAlertColorLevel = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~33")) > 0
            blnLogisticFromItem = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~71")) > 0
            blnAdvancedMode = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~71")) > 0
            If Trim(Request("hdStyleRowID")) <> "" Then strpRowID = Trim(Request("hdStyleRowID"))

            If Not LoadData() Then Response.Redirect(CommonFxn.GErrorPage)
            Me.Title = Trim(dtHdr.Rows(0).Item("ProdDescr")) & " Details"

        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("STYLEENTRY")
            If (CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~56") = 1) Then IsTabView = FrontObject.GetTabConfig("STYLEENTRY")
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
        Private Function LoadData() As Boolean
            Dim strQry As String
            Dim drStyle, d20row, d40row, d40HQrow As DataRow
            Dim bVal As Boolean

            ' -- Load Style Header ------------------------------------------- 
            strQry = "Select Itm.pRowID, ISNULL(Itm.ItemNo,'') As ItemNo, ISNULL(Itm.StyleRemarks,'') As StyleRemarks , Itm.FabType, " & _
                " ISNULL(Itm.ProdID, '') As ProdID, ISNULL(GenP.MainDescr,'') As ProdDescr, ISNULL(GenP.Abbrv,'__') As ProdAbbrv,  " & _
                " ISNULL(GenP.ChrVal3, '') As SubCatgID, ISNULL(GenSC.MainDescr,'') As SubCatgDescr, " & _
                " ISNULL(GenSC.ChrVal1,'') As CatgID, ISNULL(GenC.MainDescr,'') As CatgDescr, " & _
                " ISNULL(GenP.NumVal2,0) As IsColor, ISNULL(GenP.NumVal3,0) As IsSize, " & _
                " " & _
                " ISNULL(Itm.Introby,0) As Introby, ISNULL(Itm.IntroCode, '') As IntroCode, " & _
                " ISNULL(Itm.ItemDescr, '') As ItemDescr, ISNULL(Itm.Qty, 0) As Qty, " & _
                " ISNULL(Itm.BaseMatID,'') As BaseMatID, ISNULL(mm.CategoryID,'') As BaseMat, ISNULL(mm.ItemDescr,'') As BaseMatDescr, " & _
                " ISNULL(Itm.TnAID,'') As TnAID, ISNULL(Tna.ProdRoute,'') As ProdRoute, " & _
                " ISNULL(Itm.STTnAID,'') As STTnAID, ISNULL(STTnA.ProdRoute,'') As STProdRoute, " & _
                " ISNULL(Itm.ComposID,'') As ComposID, ISNULL(GenComp.MainDescr,'') As CompDescr, Itm.ComposDescr,Isnull(Itm.ComposDescr2,'') as ComposDescr2, " & _
                " ISNULL(Itm.QCatgID,'') As QCatgID, ISNULL(GenQuot.MainDescr,'') As QuotaDescr, " & _
                " ISNULL(Itm.SizeGroupID, '') As SizeGroupID, ISNULL(gdSzGrp.MainDescr,'') As SizeDescr, " & _
                " " & _
                " ISNULL(Itm.WashcareID, '') As WashcareID, ISNULL(gdWC.MainDescr,'') As WashcareDescr, " & _
                " ISNULL(gdWC.ImageName,'') as WCImageName, " & _
                " " & _
                " Itm.Weight, Itm.cbm, Itm.weightunit, " & _
                " (Select Count(*) from Enclosures e1 Where e1.ContextType = '11' And e1.ContextID = Itm.pRowID And e1.IsMandatory = 1) As MandatoryEnclCount, " & _
                " (Select Count(*) from Enclosures e2 Where e2.ContextType = '11' And e2.ContextID = Itm.pRowID And e2.IsMandatory = 0) As EnclCount, " & _
                " ISNULL(Itm.ImageName,'') as ImageName, " & _
                " ISNULL(Itm.ImageExtn,'') as ImageExtn, ISNULL((Select Top 1 ft.FileIcon From FileTypes ft Where ft.FileExtn = Upper(Itm.ImageExtn)),'') As FileIcon, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Itm.recDt) recDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Itm.recAddDt) recAddDt, " & _
                " ISNULL(um.UserName,'') As recUserName, Itm.recDirty,ISNULL(Itm.Status,0) As Status, " & _
                " ISNULL(Itm.UnitID,'') As UnitID, " & _
                " CountSKU.ColorID, ISNULL(CountSKU.SKUCountSR, 0) As SKUCountSR, ISNULL(CountSKU.SKUCountPO, 0) As SKUCountPO, " & _
                " ISNULL(CountSKU.SKUCountInsp,0) As SKUCountInsp, ISNULL(CountSKU.SKUCountShip,0) As SKUCountShip, " & _
                " " & _
                " ISNULL((Select Count(*) From POTnATesting TR " & _
                "           Inner Join  POTnA on POTnA.pRowID = TR.POTnARowID " & _
                "           Inner Join POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
                "           Where POItemDtl.ItemID = Itm.pRowID),0) As SKUCountTestReport, " & _
                " " & _
                " ISNULL((Select count(*) from AssoColor where AssoID='" & strpRowID & "' And AssoType='11'),0) as AlertColorCodeCount, " & _
                " " & _
                " Convert(char(10), '') As MinStockRowID, Convert(money, 0) As MinStock, " & _
                " Itm.Cost1, Itm.Cost2, Itm.Cost8, Itm.Cost9, " & _
                " " & _
                " Itm.recEnable, Itm.StatusDate, ISNULL(Itm.StatusCancelID, '') as StatusCancelID, " & _
                " ISNULL(gdStatusReason.MainDescr, Itm.StatusCancelDescr) as StatusCancelDescr, ISNULL(Itm.ItemShow,0) As ItemShow, " & _
                " ISNULL(Itm.VendorID,'') as VendorID, ISNULL(ven.DisplayName,'') as Vendor, " & _
                " ISNULL(Itm.Sampleavlble,'') as Sampleavlble, ISNULL(Itm.Artworkavlble,'') as Artworkavlble, " & _
                " ISNULL(Itm.VendorID2,'') As VendorID2, ISNULL(ven2.DisplayName,'') as Vendor2, " & _
                " ISNULL(Itm.CustomerID,'') As CustomerID, ISNULL(Cust.DisplayName,'') as Customer, " & _
                " CustomerHasDept = (CASE ISNULL(Itm.CustomerID,'') WHEN '' THEN 0 ELSE (SELECT COUNT(*) FROM AssoDepartment ad0 WHERE ad0.AssoID = Itm.CustomerID) END), " & _
                " ISNULL(Itm.CustDeptID,'') As CustDeptID, ISNULL(gmDept.MainDescr,'') as CustDept, " & _
                " " & _
                " ISNULL(Itm.DesignerID,'') As DesignerID, ISNULL(CustDesigner.DisplayName,'') as Designer, " & _
                " ISNULL(Itm.ProductManagerID,'') As ProductManagerID, ISNULL(CustProductManager.DisplayName,'') as ProductManager, " & _
                " ISNULL(Itm.BuyerID,'') As BuyerID, ISNULL(CustBuyer.DisplayName,'') as Buyer, " & _
                " ISNULL(Itm.StylistID,'') As StylistID, ISNULL(CustStylist.DisplayName,'') as Stylist, " & _
                "  " & _
                " ISNULL(Itm.ItemBriefDescr,'') as ItemBriefDescr, ISNULL(Itm.HSCode,'') as HSCode," & _
                " ISNULL(Itm.ThemeID,'') As ThemeID, ISNULL(GenTheme.MainDescr,'') As ThemeDescr, " & _
                " ISNULL(Itm.ClassificationID,'') As ClassificationID, ISNULL(GenClass.MainDescr,'') As ClassificationDescr, " & _
                " ISNULL(Itm.FabricationProcedureID,'') As FabricationProcedureID, ISNULL(GenFab.MainDescr,'') As FabricationProcedureDescr, " & _
                " ISNULL(Itm.BrandID,'') As BrandID, ISNULL(GenBrand.MainDescr,'') As BrandDescr, " & _
                " ISNULL (Itm.CurrencyID,'')As CurrencyID, ISNULL (GenCurrency.Abbrv,'') As CurrencyDescr, " & _
                " ISNULL(Itm.FunctionID,'') As FunctionID, ISNULL(GenFunction.MainDescr,'') As FunctionDescr, " & _
                " ISNULL(Itm.OriginCountryID,'') As OriginCountryID, ISNULL(GenCountry.MainDescr,'') As OriginCountryDescr, " & _
                " ISNULL(Itm.WashcareDryingID,'') As WashcareDryingID, ISNULL(GenWCareD.MainDescr,'') As WashcareDryingDescr, " & _
                " ISNULL(Itm.WashcareWashingID,'') As WashcareWashingID, ISNULL(GenWCareW.MainDescr,'') As WashcareWashingDescr, " & _
                " ISNULL(Itm.WashcareColorfastnessID,'') As WashcareColorfastnessID, ISNULL(GenWCareC.MainDescr,'') As WashcareColorfastnessDescr, " & _
                " ISNULL(Itm.WashcareCleaningID,'') As WashcareCleaningID, ISNULL(GenWCareCl.MainDescr,'') As WashcareCleaningDescr, " & _
                " ISNULL(Itm.WashcareIroningID,'') As WashcareIroningID, ISNULL(GenWCareI.MainDescr,'') As WashcareIroningDescr,  " & _
                " ISNULL(Itm.IntroCode2, '') As IntroCode2, " & _
                " ISNULL(Itm.SeasonID,'') As SeasonID, ISNULL(GenSeason.MainDescr,'') As SeasonDescr, " & _
                " IsNull(Itm.IPDimn,'') as IPDimn,IsNull(Itm.IDimn,'') as IDimn,IsNull(Itm.IPMargin,'') as IPMargin, " & _
                " IsNull(Itm.IPNo,'') as IPNo,IsNull(Itm.OPDescr,'') as OPDescr,IsNull(Itm.OPMargin,'') as OPMargin, " & _
                " IsNull(Itm.PalletDimn,'') as PalletDimn,IsNull(Itm.SRID,'') as SRID,IsNull(Itm.IDescr,'') as IDescr, " & _
                " IsNull(Itm.BarCodeCaption,'') as BarCodeCaption,IsNull(Itm.UPCNo,'') as UPCNo,IsNull(Itm.ItQtyContainer,'') as ItQtyContainer, " & _
                " IsNull(Itm.ShipModeID,'') as ShipModeID,IsNull(Itm.IPDescr,'') as IPDescr,IsNull(Itm.InnerBarCode,'') as InnerBarCode, " & _
                " IsNull(Itm.InnerBarCodeValue,'') as InnerBarCodeValue,IsNull(Itm.IPWt,'') as IPWt, IsNull(Itm.IPCBM,'') as IPCBM, " & _
                " IsNull(Itm.IPQty,'') as IPQty,IsNull(Itm.PortofLoadingID,'') as PortofLoadingID,IsNull(Itm.MPType,'') as MPType, " & _
                " IsNull(Itm.MstPackBarCode,'') as MstPackBarCode,IsNull(Itm.MstPackBarCodeValue,'') as MstPackBarCodeValue,IsNull(Itm.OPWt,'') as OPWt, " & _
                " IsNull(Itm.OPCBM,'') as OPCBM,IsNull(Itm.OPQty,'') as OPQty, IsNull(Itm.PortofDischargeID,'') as PortofDischargeID, " & _
                " IsNull(Itm.PalletDescr,'') as PalletDescr,IsNull(Itm.PalletBarCode,'') as PalletBarCode,IsNull(Itm.PalletBarCodeValue,'') as PalletBarCodeValue, " & _
                " IsNull(Itm.PalletWt,'') as PalletWt,IsNull(Itm.PalletCBM,'') as PalletCBM,IsNull(Itm.PalletQty,'') as PalletQty,IsNull(Itm.Destination,'') as Destination , " & _
                "  ISNULL(gdLoading.MainDescr, '') as PortofLoading , ISNULL(gdDischarge.MainDescr, '') as PortofDischarge, " & _
                "  ISNULL(Itm.LCBM, '') as LCBM , ISNULL(Itm.LWeight, '') as LWeight, " & _
                "  ISNULL(Itm.LWeightUnit, '') as LWeightUnit,Isnull(FreightAmt,0) As FreightAmt,Isnull(Cost10,0) As Cost10, " & _
                " Isnull(Itm.Min_20Ft,0) as Min_20Ft,isnull(Itm.Max_20Ft,0)as Max_20Ft,isnull(Itm.Min_40Ft,0) as Min_40Ft, " & _
                " isnull(Itm.Max_40Ft,0) as Max_40Ft,isnull(Itm.Min_40Ft_HC,0) as Min_40Ft_HC,isnull(Itm.Max_40Ft_HC,0) as Max_40Ft_HC, " & _
                " isnull(Itm.CbmBlnc_20,0) as CbmBlnc_20, isnull(Itm.CbmBlnc_40,0) as CbmBlnc_40,Isnull(Itm.DesignNO,'') as DesignNO, " & _
                " Isnull(Itm.HologramNo,'') as HologramNo,Isnull(Itm.Holoram_User,'') as Holoram_User,Itm.Hologram_ExpiryDt, Itm.Hologram_EstablishDt, ISNULL(Itm.VendorCode,'') as VendorCode, ISNULL(Itm.VendorCap,'') as VendorCap, " & _
                " ISNULL(Itm.INRAmountMst,'') AS INRAmountMst, ISNULL(Itm.MOQMst,'') AS MOQMst, ISNULL(Itm.PLTMst,'') AS PLTMst," & _
                " ISNULL(Itm.VendorName,'') as VendorName, ISNULL(VenName.DisplayName,'') As VendorDesp " & _
                " From ItemMst Itm " & _
                " Inner Join CountSKU on CountSKU.pRowID = Itm.pRowID " & _
                " Left outer join GenMst GenP On Genp.pGenRowID = Itm.ProdID And GenP.GenID ='035' " & _
                " Left outer join GenMst GenSC On GenSC.pGenRowID = GenP.ChrVal3 And GenSC.GenID ='020' " & _
                " Left outer join GenMst GenC On GenC.pGenRowID = GenSC.ChrVal1 And GenC.GenID ='015' " & _
                " Left outer join GenMst GenComp On GenComp.pGenRowID = Itm.ComposID " & _
                " Left outer join GenMst GenQuot On GenQuot.pGenRowID = Itm.QCatgID " & _
                " Left outer join GenMst gdSzGrp On gdSzGrp.pGenRowID = Itm.SizeGroupID " & _
                " Left outer join GenMst gdWC On gdWC.pGenRowID = Itm.WashcareID " & _
                " Left outer join vwMaterialMst mm On mm.pRowID = Itm.BaseMatID " & _
                " Left outer join TnAMasterRoute Tna On Tna.pRowID = Itm.TnaID " & _
                " Left outer join TnAMasterRoute STTnA On STTnA.pRowID = Itm.STTnAID " & _
                " Left outer join UserMaster um On um.pUserID = Itm.recUser " & _
                " Left Join Genmst gdStatusReason on gdStatusReason.pGenRowID = itm.StatusCancelID " & _
                " Left Join AssoHeader ven on ven.pRowID = itm.VendorID " & _
                " Left Join AssoHeader VenName on venName.pRowID = itm.VendorName" & _
                " Left Join AssoHeader ven2 on ven2.pRowID = itm.VendorID2 " & _
                " Left outer join GenMst GenTheme On GenTheme.pGenRowID = Itm.ThemeID " & _
                " Left outer join GenMst GenClass On GenClass.pGenRowID = Itm.ClassificationID " & _
                " Left outer join GenMst GenBrand On GenBrand.pGenRowID = Itm.BrandID " & _
                " Left outer join GenMst GenCurrency On GenCurrency.pGenRowID = Itm.CurrencyID " & _
                " Left outer join GenMst GenFunction On GenFunction.pGenRowID = Itm.FunctionID " & _
                " Left outer join GenMst GenFab On GenFab.pGenRowID = Itm.FabricationProcedureID " & _
                " Left outer join GenMst GenCountry On GenCountry.pGenRowID = Itm.OriginCountryID " & _
                " Left outer join GenMst GenWCareD On GenWCareD.pGenRowID = Itm.WashcareDryingID" & _
                " Left Join GenMst gdLoading On gdLoading.pGenRowID = Itm.PortofLoadingID " & _
                " Left Join GenMst gdDischarge On gdDischarge.pGenRowID = Itm.PortofDischargeID " & _
                " Left outer join GenMst GenWCareW On GenWCareW.pGenRowID = Itm.WashcareWashingID " & _
                " Left outer join GenMst GenWCareC On GenWCareC.pGenRowID = Itm.WashcareColorfastnessID " & _
                " Left outer join GenMst GenWCareCl On GenWCareCl.pGenRowID = Itm.WashcareCleaningID " & _
                " Left outer join GenMst GenWCareI On GenWCareI.pGenRowID = Itm.WashcareIroningID " & _
                " Left outer join GenMst GenSeason On GenSeason.pGenRowID = Itm.SeasonID " & _
                " Left Join AssoHeader Cust On Cust.pRowID = Itm.CustomerID " & _
                " Left Join AssoDepartment CustDept On CustDept.AssoID = Itm.CustomerID AND CustDept.pRowID = Itm.CustDeptID " & _
                " Left Join GenMst gmDept On gmDept.pGenRowID = CustDept.DeptID " & _
                " Left Join AssoContact CustDesigner On CustDesigner.AssoID = Itm.CustomerID AND CustDesigner.pRowID = Itm.DesignerID " & _
                " Left Join AssoContact CustProductManager On CustProductManager.AssoID = Itm.CustomerID AND CustProductManager.pRowID = Itm.ProductManagerID " & _
                " Left Join AssoContact CustBuyer On CustBuyer.AssoID = Itm.CustomerID AND CustBuyer.pRowID = Itm.BuyerID " & _
                " Left Join AssoContact CustStylist On CustStylist.AssoID = Itm.CustomerID AND CustStylist.pRowID = Itm.StylistID" & _
                " Where Itm.pRowID = '" & strpRowID & "'"

            ' -- Load 20FT CBM -------------------------------------------
            strQry &= "          " & Chr(253) & "            " & _
               "  Select Isnull(numval1,0) CBM20 from genmst Where GenID= '325' and numVal4=20 "


            ' -- Load 40FT CBM -------------------------------------------
            strQry &= "          " & Chr(253) & "            " & _
               " Select Isnull(numval1,0) CBM40 from genmst Where GenID= '325' and numVal4=40 "

            ' -- Load 40 HQ CBM -------------------------------------------
            strQry &= "          " & Chr(253) & "            " & _
               " Select Isnull(numval1,0) CBM40HQ from genmst Where GenID= '325' and numVal4=42 "
            ' -------------------------------------------------------------------------

            ds = CommonFxn.GetData(strQry)
            dtHdr = ds.Tables(0)
            dtCmb20 = ds.Tables(1)
            dtCmb40 = ds.Tables(2)
            dtCmb40HQ = ds.Tables(3)
            If dtHdr.Rows.Count > 0 Then
                intMode = 0
                ' Audit Trail
                strAuditLog = "Created on " & Format(dtHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
                If dtHdr.Rows(0).Item("recAddDt") < dtHdr.Rows(0).Item("recDt") Then
                    strAuditLog &= ", last modified on " & Format(dtHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                End If
                strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recUserName"))

            Else
                ' -- Get Catg & SubCatg --------------------------------
                strQry = "Select ISNULL(gdC.pGenRowID,'') As CategoryID, ISNULL(gdC.MainDescr,'') As CategoryDescr, " & _
                    " ISNULL(gdS.pGenRowID,'') As SubCategoryID, ISNULL(gdS.MainDescr,'') As SubCategoryDescr, " & _
                    " gdP.pGenRowID As ProductID, gdP.MainDescr As ProductDescr, gdP.NumVal1 As SetNo, ISNULL(gdP.Abbrv,'__') As ProdAbbrv, " & _
                    " gdP.NumVal2 As IsColor, gdP.NumVal3 As IsSize, ISNULL(gdP.chrVal1,'') As UnitID, " & _
                    "ISNULL(gdC.ProuteID,'') As TnAID, ISNULL(TNA.ProdRoute,'') As ProdRoute, ISNULL(gdC.srouteID,'') As STTnAID, ISNULL(STTNA.ProdRoute,'') As STProdRoute" & _
                    " From GenMst gdP " & _
                    " Left Join GenMst gdS on gdS.GenID ='020' and gdS.pGenRowID = gdP.chrVal3 " & _
                    " Left Join GenMst gdC on gdC.GenID ='015' and gdC.pGenRowID = gdS.chrVal1 " & _
                    " LEFT Join TnAMasterRoute TNA on TNA.pRowID = gdC.ProuteID LEFT Join TnAMasterRoute STTnA on STTnA.pRowID = gdC.SrouteID " & _
                    " Where gdP.GenID ='035' and gdP.pGenRowID = '" & strProdID & "' "
                ds = CommonFxn.GetData(strQry)

                If ds.Tables(0).Rows.Count < 1 Then Return False
                ' ------------------------------------------------------


                intMode = 1
                strpRowID = ""
                drStyle = dtHdr.NewRow()
                drStyle("pRowID") = ""
                drStyle("ItemNo") = ""

                drStyle("FabType") = ds.Tables(0).Rows(0).Item("SetNo")
                drStyle("ProdID") = strProdID
                drStyle("ProdDescr") = ds.Tables(0).Rows(0).Item("ProductDescr")
                drStyle("ProdAbbrv") = ds.Tables(0).Rows(0).Item("ProdAbbrv")
                drStyle("SubCatgID") = ds.Tables(0).Rows(0).Item("SubCategoryID")
                drStyle("SubCatgDescr") = ds.Tables(0).Rows(0).Item("SubCategoryDescr")
                drStyle("CatgID") = ds.Tables(0).Rows(0).Item("CategoryID")
                drStyle("CatgDescr") = ds.Tables(0).Rows(0).Item("CategoryDescr")
                drStyle("IsColor") = ds.Tables(0).Rows(0).Item("IsColor")
                drStyle("IsSize") = ds.Tables(0).Rows(0).Item("IsSize")
                drStyle("UnitID") = ds.Tables(0).Rows(0).Item("UnitID")


                drStyle("Introby") = 0
                drStyle("ItemDescr") = ""
                drStyle("Qty") = 0

                drStyle("IntroCode") = ""
                drStyle("IntroCode2") = ""

                drStyle("BaseMatID") = ""
                drStyle("BaseMat") = ""
                drStyle("BaseMatDescr") = ""
                If blnAdvancedMode Then
                    drStyle("TnAID") = ds.Tables(0).Rows(0).Item("TnAID")
                    drStyle("ProdRoute") = ds.Tables(0).Rows(0).Item("ProdRoute")
                    drStyle("STTnAID") = ds.Tables(0).Rows(0).Item("STTnAID")
                    drStyle("STProdRoute") = ds.Tables(0).Rows(0).Item("STProdRoute")
                    ''Define By NIRAJ
                Else
                    drStyle("TnAID") = ""
                    drStyle("ProdRoute") = ""
                    drStyle("STTnAID") = ""
                    drStyle("STProdRoute") = ""
                End If

                drStyle("ComposID") = ""
                drStyle("CompDescr") = ""
                drStyle("ComposDescr") = ""
                drStyle("ComposDescr2") = ""
                drStyle("QCatgID") = ""
                drStyle("QuotaDescr") = ""
                drStyle("SizeGroupID") = ""
                drStyle("SizeDescr") = ""

                drStyle("WashcareID") = ""
                drStyle("WashcareDescr") = ""
                drStyle("WCImageName") = ""

                drStyle("CBM") = 0 : drStyle("Weight") = 0
                drStyle("WeightUnit") = 0
                drStyle("MinStock") = 0
                drStyle("MinStockRowID") = ""

                drStyle("MandatoryEnclCount") = 0 : drStyle("EnclCount") = 0

                drStyle("ColorID") = 0 : drStyle("SKUCountSR") = 0 : drStyle("SKUCountPO") = 0
                drStyle("SKUCountInsp") = 0 : drStyle("SKUCountShip") = 0 : drStyle("SKUCountTestReport") = 0

                drStyle("AlertColorCodeCount") = 0
                drStyle("Cost1") = 0 : drStyle("Cost2") = 0
                drStyle("Cost8") = 0 : drStyle("Cost9") = 0 : drStyle("Cost10") = 0

                drStyle("ImageName") = ""
                drStyle("ImageExtn") = ""
                drStyle("FileIcon") = ""

                drStyle("recEnable") = 1
                drStyle("StatusCancelID") = ""
                drStyle("StatusCancelDescr") = ""

                drStyle("ItemShow") = 0
                drStyle("Status") = 0
                drStyle("recDt") = Now.Date
                drStyle("recAddDt") = Now.Date


                drStyle("recUserName") = CommonFxn.User.Name

                drStyle("ItemBriefDescr") = ""
                drStyle("HSCode") = ""
                drStyle("Sampleavlble") = "" : drStyle("Artworkavlble") = ""

                drStyle("CustomerID") = "" : drStyle("Customer") = "" : drStyle("CustomerHasDept") = 0
                drStyle("CustDeptID") = "" : drStyle("CustDept") = ""
                drStyle("VendorID2") = "" : drStyle("Vendor2") = ""
                drStyle("VendorID") = "" : drStyle("Vendor") = ""
                drStyle("DesignerID") = "" : drStyle("Designer") = ""
                drStyle("ProductManagerID") = "" : drStyle("ProductManager") = ""
                drStyle("BuyerID") = "" : drStyle("Buyer") = ""
                drStyle("StylistID") = "" : drStyle("Stylist") = ""

                drStyle("SeasonID") = "" : drStyle("SeasonDescr") = ""

                drStyle("IPDimn") = "" : drStyle("IDimn") = ""
                drStyle("IPMargin") = "" : drStyle("IPNo") = ""
                drStyle("OPDescr") = "" : drStyle("OPMargin") = ""
                drStyle("PalletDimn") = "" : drStyle("SRID") = ""
                drStyle("IDescr") = "" : drStyle("BarCodeCaption") = ""
                drStyle("UPCNo") = "" : drStyle("ItQtyContainer") = 0
                drStyle("ShipModeID") = "" : drStyle("IPDescr") = ""
                drStyle("InnerBarCode") = "" : drStyle("InnerBarCodeValue") = ""
                drStyle("IPWt") = 0 : drStyle("IPCBM") = 0
                drStyle("IPQty") = 0 : drStyle("PortofLoadingID") = ""
                drStyle("MPType") = "" : drStyle("MstPackBarCode") = ""
                drStyle("MstPackBarCodeValue") = "" : drStyle("OPWt") = 0
                drStyle("OPCBM") = 0 : drStyle("OPQty") = 0
                drStyle("PortofDischargeID") = "" : drStyle("PalletDescr") = ""
                drStyle("PalletBarCode") = "" : drStyle("PalletBarCodeValue") = ""
                drStyle("PalletWt") = 0 : drStyle("PalletCBM") = 0
                drStyle("PalletQty") = 0 : drStyle("Destination") = ""
                drStyle("PortofLoading") = "" : drStyle("PortofDischarge") = ""
                drStyle("LCBM") = 0 : drStyle("LWeight") = 0
                drStyle("LWeightUnit") = 0
                drStyle("FreightAmt") = 0 'Freight Amount------------------------------By DK 17Dec 2014

                drStyle("ThemeID") = "" : drStyle("ThemeDescr") = ""
                drStyle("ClassificationID") = "" : drStyle("ClassificationDescr") = ""
                drStyle("BrandID") = "" : drStyle("BrandDescr") = ""
                drStyle("CurrencyID") = "" : drStyle("CurrencyDescr") = ""
                drStyle("FunctionID") = "" : drStyle("FunctionDescr") = ""
                drStyle("OriginCountryID") = "" : drStyle("OriginCountryDescr") = ""
                drStyle("WashcareDryingID") = "" : drStyle("WashcareDryingDescr") = ""
                drStyle("WashcareWashingID") = "" : drStyle("WashcareWashingDescr") = ""
                drStyle("WashcareColorfastnessID") = "" : drStyle("WashcareColorfastnessDescr") = ""
                drStyle("WashcareCleaningID") = "" : drStyle("WashcareCleaningDescr") = ""
                drStyle("WashcareIroningID") = "" : drStyle("WashcareIroningDescr") = ""
                drStyle("FabricationProcedureID") = "" : drStyle("FabricationProcedureDescr") = ""

                drStyle("Min_20Ft") = 0 : drStyle("Max_20Ft") = 0
                drStyle("Min_40Ft") = 0 : drStyle("Max_40Ft") = 0
                drStyle("Min_40Ft_HC") = 0 : drStyle("Max_40Ft_HC") = 0
                drStyle("CbmBlnc_20") = 0 : drStyle("CbmBlnc_40") = 0
                drStyle("DesignNO") = ""
                drStyle("HologramNo") = ""
                drStyle("VendorCode") = ""
                drStyle("VendorCap") = 0
                drStyle("INRAmountMst") = 0
                drStyle("MOQMst") = 0
                drStyle("PLTMst") = 0
                drStyle("VendorName") = "" : drStyle("VendorDesp") = ""
                drStyle("Holoram_User") = ""
                drStyle("StyleRemarks") = ""


                ' ---- Populate Descr ----------------------------------
                Dim arrParam() As String
                arrParam = Split(strParam, "!~|")
                ' If Trim(arrParam(0)) <> "" Then drStyle("Introby") = 1
                drStyle("IntroCode") = arrParam(0)
                If arrParam.Length > 1 Then drStyle("ItemDescr") = Replace(Replace(Replace(Replace(arrParam(1), "_", " "), Chr(251), Chr(34)), "$!", "&"), "~$", "?")
                If arrParam.Length > 2 AndAlso Trim(arrParam(2)) <> "" Then
                    drStyle("Customer") = FrontObject.RetrieveInfo("AssoHeader", "AssociateTypeID = '01' AND pRowID = '" & Trim(arrParam(2)) & "'", "DisplayName")
                    drStyle("CustomerID") = Trim(arrParam(2))
                End If
                If arrParam.Length > 3 AndAlso Trim(arrParam(3)) <> "" Then
                    drStyle("Vendor") = FrontObject.RetrieveInfo("AssoHeader", "AssociateTypeID = '02' AND pRowID = '" & Trim(arrParam(3)) & "'", "DisplayName")
                    drStyle("VendorID") = Trim(arrParam(3))
                End If

                ' ------------------------------------------------------

                dtHdr.Rows.Add(drStyle)
            End If

            '========================EmptyValue in Cbm ==============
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
            ' ===========================================================================================================

            IsSet = Val(dtHdr.Rows(0).Item("FabType"))
            IsColor = Val(dtHdr.Rows(0).Item("IsColor"))
            IsSize = Val(dtHdr.Rows(0).Item("IsSize"))
            If strProdID = "" Then strProdID = dtHdr.Rows(0).Item("ProdID")


            If Not Page.IsPostBack Then
                FrontObject.FillGenDef(cboSizeGroup, "025", "", "", "")
                FrontObject.FillGenDef(cboUnit, "050", "", "")

                FrontObject.FindDropDown(cboSizeGroup, dtHdr.Rows(0).Item("SizeGroupID"))
                FrontObject.FindDropDown(cboUnit, dtHdr.Rows(0).Item("UnitID"))
            End If
            ' ===========================================================================================================

            Dim strFileName, strFilePath As String
            strFileName = Trim(dtHdr.Rows(0).Item("ImageName"))
            strFilePath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) _
             & "Images\" & strFileName
            If Trim(strFileName) <> "" And UCase(Dir(strFilePath)) = UCase(strFileName) Then
                strImageFileName = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) _
                 & "Images/" & strFileName
            End If

            ' ===== If Color Item Details =======================================================================
            LoadColorMatrix()
            ' ===========================================================================================================

            ' ===== If Size Item Details =======================================================================
            LoadSizePackMatrix()
            ' ===========================================================================================================

            ' ===== If Set, Load Sub Item Details =======================================================================
            LoadItemMatrix()
            ' ===========================================================================================================

            ' ===== Load Stock Level Details ==================================================================
            LoadStockLevel()
            ' ===========================================================================================================

            ' ===== Load Rate List ======================================================================================
            LoadRateList()
            ' ===========================================================================================================

            ' ===== Load Rate List ======================================================================================
            LoadKeywords()
            ' ===========================================================================================================

            ' ===== Load Rate List ======================================================================================
            LoadCollections()
            ' ===========================================================================================================

            ' ===== Load Quality Parameters =============================================================================
            LoadQRParamDetails()
            ' ===========================================================================================================

            ' ===== Load Hologram Images ================================================================================
            blnHologram = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "031")
            If blnHologram Then LoadHologramImages()
            ' ===========================================================================================================

            ' == Check User Rights ======================================================================================
            blnCanApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020")
            blnEditItem = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")
            blnEditSizeGroup = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "030")


            blnEditRateList = False : blnEditStockLevel = False : blnEditCostsheet = False
            blnViewRateList = False : blnViewStockLevel = False : blnViewCostsheet = False

            If intMode = 1 Then
                If Not CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "001") Then Return False
                blnEditItem = True
            Else
                intMode = IIf(blnEditItem And dtHdr.Rows(0).Item("Status") <> 3, 2, 0)
                If dtHdr.Rows(0).Item("Status") <> 3 Then
                    blnEditRateList = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "013")
                    blnEditStockLevel = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "014")
                    blnEditCostsheet = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "015")
                End If

                blnViewRateList = blnEditRateList Or CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "017")
                blnViewStockLevel = blnEditStockLevel Or CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "018")
                blnViewCostsheet = blnEditCostsheet Or CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "019")
            End If
            ' ===========================================================================================================
            'Freight Applicable------------------------------------Deepak 18 Dec 2014
            blnFreight = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~91")) > 0
            ' ===== Load Style Costsheet Componenets ====================================================================
            LoadStyleCostsheet()
            ' ===========================================================================================================

            btnUpdate.Visible = intMode > 0 Or blnEditRateList Or blnEditStockLevel Or blnEditCostsheet
            btnCopy.Visible = intMode > 0 And Trim(strpRowID) <> ""
            btnApprove.Visible = dtHdr.Rows(0).Item("Status") <> 3 And blnCanApprove
            btnRework.Visible = dtHdr.Rows(0).Item("Status") = 3 And blnCanApprove
            btnRemImage.Visible = intMode > 0 And Trim(strpRowID) <> "" And Trim(strImageFileName) <> ""

            cboUnit.Visible = intMode > 0 And cboUnit.Items.Count > 1

            bVal = intMode > 0 And cboSizeGroup.Items.Count > 1 And IsSize <> 0 And Val(dtHdr.Rows(0).Item("SKUCountPO")) < 1
            If bVal And Not blnEditSizeGroup Then bVal = Trim(strpRowID) = ""
            cboSizeGroup.Visible = bVal
            ' ===========================================================================================================

            Return True
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function CustomerHasDepartment_ViaAJAX(ByVal sCustomerID As String, ByVal sCustDeptID As String) As String
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            Dim iVal As Integer
            Dim sDeptID As String

            If Trim(sCustomerID) = "" Then Return ""

            ' ---- Check If Customer has Department ------------------------------
            iVal = Val(FrontObject.RetrieveInfo("AssoDepartment", "AssoID = '" & Trim(sCustomerID) & "'", "COUNT(*)"))
            ' --------------------------------------------------------------------

            ' ---- Get AssoDeptID for Selected Customer --------------------------
            sDeptID = ""
            If iVal > 0 AndAlso Trim(sCustDeptID) <> "" Then
                sDeptID = Trim(FrontObject.RetrieveInfo("AssoDepartment od, AssoDepartment nd, GenMst gd", _
                                                       "nd.DeptID = od.DeptID AND gd.pGenRowID = nd.DeptID  AND od.pRowID = '" & Trim(sCustDeptID) & "' AND nd.AssoID = '" & Trim(sCustomerID) & "'", _
                                                       "nd.pRowID +'|'+ gd.MainDescr"))
            End If
            ' --------------------------------------------------------------------

            Return iVal & "|" & sDeptID
        End Function
#End Region

#Region " Save Data "
        Private Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim strQry As String
            Dim blnUniqueItemDs, blnHdrDirty, blnDtlDirty, blnStockLevelDirty, blnRateListDirty, blnCostsheetDirty As Boolean
            Dim blnCollectionDirty, blnKeywordDirty, blnColorMatrix As Boolean

            ' -- Get Form Values to Datatables ---------------------------
            blnHdrDirty = False : blnDtlDirty = False : blnColorMatrix = False : blnCollectionDirty = False : blnKeywordDirty = False : blnStockLevelDirty = False : blnRateListDirty = False
            If blnEditItem Or Trim(strpRowID) = "" Then
                blnHdrDirty = GetStyleHeader()
                If IsSet <> 0 Then blnDtlDirty = GetItemMatix()
            End If
            blnColorMatrix = GetColorMatrix()
            blnCollectionDirty = GetCatalogueCollection()
            blnKeywordDirty = GetCatalogueKeyword()
            If blnEditStockLevel Then blnStockLevelDirty = GetStockLevel()
            If blnEditRateList Then blnRateListDirty = GetRateList()
            If blnHologram Then blnImgDirty = GetHologramImageDetails()
            If blnQualityParam Then GetQRParamDetails()

            If intMode = 1 Or Trim(strpRowID) = "" Then
                blnHdrDirty = True : blnDtlDirty = True : blnColorMatrix = True : blnCollectionDirty = True : blnKeywordDirty = True : blnStockLevelDirty = True : blnRateListDirty = True : blnCostsheetDirty = True
            End If
            ' ------------------------------------------------------------
            If blnEditCostsheet And intMode > 1 Then
                blnCostsheetDirty = GetStyleCostsheet()
            Else
                'Cutomer Department Wise Overhead And Freight------------------------By Deepak 2 Jan 2015
                blnCostsheetDirty = True
                blnCostsheetDirty = GetStyleCostsheetCustomer(Trim(dtHdr.Rows(0).Item("CustomerID")), Trim(dtHdr.Rows(0).Item("CustDeptID")))
            End If
            '' -- Item Code Validation --------------------------------- By Anoop
            '  blnItemCode = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("72~92~92")) > 0
            If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                If Trim(dtHdr.Rows(0).Item("ItemNo")) = "" Then
                    ErrorCode2Msg("Item Code Can Not Be Blank!")
                    Exit Sub
                End If
            End If
            If Trim(dtHdr.Rows(0).Item("ItemNo")) <> "" Then
                strQry = "Select pRowID,ItemNo From ItemMst " & _
                          "Where ItemNo ='" & Val(dtHdr.Rows(0).Item("ItemNo")) & "' " & _
                          "And pRowID <> '" & strpRowID & "' "
                ds = CommonFxn.GetData(strQry)
                If ds.Tables(0).Rows.Count > 0 Then
                    ErrorCode2Msg("Item Code already Exists!")
                    Exit Sub
                End If
            End If
            '-------------------------------------------------------------------

            ' -- Server side validations ---------------------------------
            blnUniqueItemDs = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~16")) > 0
            If blnEditItem And Trim(dtHdr.Rows(0).Item("IntroCode")) <> "" Then
                strQry = " Select pRowID From ItemMst " & _
                    " Where pRowID <> '" & strpRowID & "' " & _
                    " And IntroBy = " & Val(dtHdr.Rows(0).Item("IntroBy")) & " " & _
                    " And IntroCode = '" & Replace(dtHdr.Rows(0).Item("IntroCode"), "'", "''") & "' "
                If blnUniqueItemDs Then
                    strQry &= " And ItemDescr = '" & Replace(dtHdr.Rows(0).Item("ItemDescr"), "'", "''") & "' "
                End If
                ds = CommonFxn.GetData(strQry)

                If ds.Tables(0).Rows.Count > 0 Then
                    If blnUniqueItemDs Then
                        ErrorCode2Msg("Duplicate Item Description!")
                    Else
                        ErrorCode2Msg("Item Code already Exists!")
                    End If
                    Exit Sub
                End If
            End If
            ' ------------------------------------------------------------

            ' == Save DataTable to Database ===========================================================================
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If

            ' --- Save Style Header --------------------------------------
            If Not SaveStyleHeader(blnHdrDirty) Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                Exit Sub
            End If

            ' ------------------------------------------------------------

            ' --- Save Color List------------------------------------------
            If Val(Request("hdUpdateRefToPO")) > 0 Then
                strQry = "Update POItemHdr SET " & _
                    " " & IIf(Val(dtHdr.Rows(0).Item("Introby")) = 2, "VendorItemRef", "CustomerItemRef") & " = '" & Replace(dtHdr.Rows(0).Item("IntroCode"), "'", "''") & "' " & _
                    " From POItemHdr POIH " & _
                    " INNER JOIN POHdr ON POIH.POID = POHdr.pRowID " & _
                    " WHERE CONVERT(int,POHdr.Status) in (0,20,70) AND POIH.Status in (0,20) " & _
                    "   AND POIH.ItemID = '" & Trim(strpRowID) & "' "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then ErrorCode2Msg("Could not Update Item Code to PO!")
            End If
            ' ------------------------------------------------------------

            ' --- Save Color List------------------------------------------
            If blnColorMatrix And strpRowID <> "" Then
                If Not SaveColorMatrix() Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not update Style Color List.")
                    Exit Sub
                End If
            End If
            ' ------------------------------------------------------------

            ' --- Copy Size Pack Details ----------------------------------
            If Trim(strSrcRowID) <> "" And Trim(strpRowID) <> "" And intMode = 1 Then
                If Not CopySizePackDetails() Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not Copy Size Pack Details.")
                    Exit Sub
                End If
            End If
            ' ------------------------------------------------------------

            ' --- Save Enable/Disable ----------------------------------
            If dtHdr.Rows(0).Item("recEnable") <> Val(Request("hdrecEnable")) Then
                If Not POFxn.SaveItemStatus(strpRowID, dtHdr.Rows(0).Item("recEnable"), Trim(Request("hdReason")), FrontObject.removeZeros(dtHdr.Rows(0).Item("ItemNo"))) Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Unable to Change Item Status.")
                    Exit Sub
                End If
            End If
            ' ------------------------------------------------------------

            ' --- Save Stock Level ---------------------------------------
            If blnStockLevelDirty And strpRowID <> "" Then
                If Not SaveStockLevel() Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not update Stock Levels.")
                    Exit Sub
                End If
            End If
            ' ------------------------------------------------------------

            ' --- Save Rate List------------------------------------------
            If blnRateListDirty And strpRowID <> "" Then
                If Not SaveRateList() Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not update Style Rate List.")
                    Exit Sub
                End If
            End If
            ' ------------------------------------------------------------

            ' --- Save Collection List -----------------------------------
            If blnCollectionDirty And strpRowID <> "" Then
                If Not SaveCatalogueCollection() Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not update Catalogue Collection List.")
                    Exit Sub
                End If
            End If
            ' ------------------------------------------------------------

            ' --- Save Keyword List --------------------------------------
            If blnKeywordDirty And strpRowID <> "" Then
                If Not SaveCatalogueKeyword() Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not update Catalogue Keyword List.")
                    Exit Sub
                End If
            End If
            ' ------------------------------------------------------------


            ' --- Save Style Costsheet -----------------------------------
            If blnCostsheetDirty And strpRowID <> "" Then
                If Not SaveStyleCostsheet() Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not update Style Costsheet.")
                    Exit Sub
                End If
            End If
            ' ------------------------------------------------------------

            ' --- Save Set Details ---------------------------------------
            If blnEditItem And IsSet > 0 And (blnDtlDirty Or intMode = 1) Then
                If Not SaveItemMatix() Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not update Item Matrix.")
                    Exit Sub
                End If
            End If
            ' ------------------------------------------------------------

            ' ------- Save UDP --------------------------------------------------------------
            If blnQualityParam Then
                If Not SaveQRParamDetails() Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not Save Quality Parameters!!")
                    Exit Sub
                End If
            End If
            ' -------------------------------------------------------------------------------

            ' --- Update Hologram Images Details -------------------------
            If blnHologram And blnImgDirty And strpRowID <> "" Then
                If Not SaveHologramImageDetails() Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not update Hologram Images Details.")
                    Exit Sub
                End If
            End If
            ' ------------------------------------------------------------

            CommonFxn.ExecuteQuery("COMMIT TRAN")

            ' --- Save Alert Color Code ----------------------------------
            'Save Color Information 
            If blnColorChanged Or blnHdrDirty Then
                If Not SaveColorInformation() Then Exit Sub
            End If
            ' ------------------------------------------------------------

            ' --- Upload Image -------------------------------------------
            If blnEditItem Then
                If Not UpLoadImage() Then
                    ErrorCode2Msg("Could not upload the Image")
                    Exit Sub
                End If
            End If
            ' ------------------------------------------------------------
            ' ===========================================================================================================

            If Not LoadData() Then
                intSaveSuccess = 7
            Else
                intSaveSuccess = 1
            End If
            ErrorCode2Msg("")
        End Sub
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub

        Private Sub btnUpdateLogistic_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdateLogistic.ServerClick
            Dim strQry As String
            strQry = "Update POItemHdr Set" & _
                    " IDimn = Case When ISNULL(h.IDimn,'') = '' And ISNULL(itm.IDimn,'') <> '' Then itm.IDimn Else h.IDimn End," & _
                    " IPDimn = Case When ISNULL(h.IPDimn,'') = '' And ISNULL(itm.IPDimn,'') <> '' Then itm.IPDimn Else h.IPDimn End," & _
                    " OPDescr = Case When ISNULL(h.OPDescr,'') = '' And ISNULL(itm.OPDescr,'') <> '' Then itm.OPDescr Else h.OPDescr End," & _
                    " PalletDimn = Case When ISNULL(h.PalletDimn,'') = '' And ISNULL(itm.PalletDimn,'') <> '' Then itm.PalletDimn Else h.PalletDimn End," & _
                    " " & _
                    " [Weight] = Case When ISNULL(h.[Weight],0) < 1 And ISNULL(itm.LWeight,0) > 0 Then itm.LWeight Else h.[Weight] End," & _
                    " IPWt = Case When ISNULL(h.IPWt,0) < 1 And ISNULL(itm.IPWt,0) > 0 Then itm.IPWt Else h.IPWt End," & _
                    " OPWt = Case When ISNULL(h.OPWt,0) < 1 And ISNULL(itm.OPWt,0) > 0 Then itm.OPWt Else h.OPWt End," & _
                    " PalletWt = Case When ISNULL(h.PalletWt,0) < 1 And ISNULL(itm.PalletWt,0) > 0 Then itm.PalletWt Else h.PalletWt End," & _
                    " " & _
                    " CBM = Case When ISNULL(h.CBM,0) < 1 And ISNULL(itm.LCBM,0) > 0 Then itm.LCBM Else h.CBM End," & _
                    " IPCBM = Case When ISNULL(h.IPCBM,0) < 1 And ISNULL(itm.IPCBM,0) > 0 Then itm.IPCBM Else h.IPCBM End," & _
                    " OPCBM = Case When ISNULL(h.OPCBM,0) < 1 And ISNULL(itm.OPCBM,0) > 0 Then itm.OPCBM Else h.OPCBM End," & _
                    " PalletCBM = Case When ISNULL(h.PalletCBM,0) < 1 And ISNULL(itm.PalletCBM,0) > 0 Then itm.PalletCBM Else h.PalletCBM End," & _
                    " " & _
                    " IPQty = Case When ISNULL(h.IPQty,0) < 1 And ISNULL(itm.IPQty,0) > 0 Then itm.IPQty Else h.IPQty End," & _
                    " OPQty = Case When ISNULL(h.OPQty,0) < 1 And ISNULL(itm.OPQty,0) > 0 Then itm.OPQty Else h.OPQty End," & _
                    " PalletQty = Case When ISNULL(h.PalletQty,0) < 1 And ISNULL(itm.PalletQty,0) > 0 Then itm.PalletQty Else h.PalletQty End," & _
                    " " & _
                    " IPDescr = Case When ISNULL(h.IPDescr,'') = '' And ISNULL(itm.IPDescr,'') <> '' Then itm.IPDescr Else h.IPDescr End," & _
                    " PalletDescr = Case When ISNULL(h.PalletDescr,'') = '' And ISNULL(itm.PalletDescr,'') <> '' Then itm.PalletDescr Else h.PalletDescr End," & _
                    " MPType = Case When ISNULL(h.MPType,'') = '' And ISNULL(itm.MPType,'') <> '' Then itm.MPType Else h.MPType End" & _
                    " " & _
                    " From POItemHdr h" & _
                    " Inner Join POHDr On POHdr.pRowID = h.POID" & _
                    " Inner Join ItemMst itm On itm.pRowID = h.ItemID" & _
                    " Where 1 = 1" & _
                    " And itm.pRowID = '" & strpRowID & "'" & _
                    " And Convert(int,h.Status) = 0 " & _
                    " And Convert(int,POHdr.Status) = 0 " & _
                    " And (ISNULL(h.IDimn,'') = '' Or ISNULL(h.IPDimn,'') = '' Or ISNULL(h.OPDescr,'') = '' Or ISNULL(h.PalletDimn,'') = '')" & _
                    " And (ISNULL(itm.IDimn,'') <> '' Or ISNULL(itm.IPDimn,'') <> '' Or ISNULL(itm.OPDescr,'') <> '' Or ISNULL(itm.PalletDimn,'') <> '')"

            If CommonFxn.ExecuteQuery(strQry) < 0 Then ErrorCode2Msg("Could not Update Logistic Details to PO!")
        End Sub

#Region " Get Data "
#End Region

#End Region

#Region " Set Item Status - Copy, Approve, Rework "
        Private Sub btnCopy_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnCopy.ServerClick
            Dim strOrginalMode As Int16
            strSrcRowID = strpRowID : strOrginalMode = intMode
            strpRowID = "" : intMode = 1
            btnUpdate_ServerClick(sender, e)
            If lblErrorMsg.Visible Then strpRowID = strSrcRowID : intMode = strOrginalMode
        End Sub
        Private Sub BtnApprove_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnApprove.ServerClick
            Dim strQry As String

            ' ---------------- Update Approve Status Requisition ---------------------------------
            If btnApprove.Visible = True Then
                If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                    ErrorCode2Msg("DB connectivity failed!")
                    Exit Sub
                End If
                strQry = "UPDate ItemMst " & _
                        " Set Status = 3 Where pRowID = '" & Trim(dtHdr.Rows(0).Item("pRowID")) & "'"
                If CommonFxn.ExecuteQuery(strQry, Trim(dtHdr.Rows(0).Item("pRowID")), "ItemMst Status Updation", "Requisition Header") < 0 Then
                    CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                    ErrorCode2Msg("Could not update Item Master Status!")
                    Exit Sub
                End If
            End If
            CommonFxn.ExecuteQuery("COMMIT TRAN")
            intSaveSuccess = 1
            LoadData()
        End Sub
        Private Sub BtnRework_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnRework.ServerClick
            Dim strQry As String

            If btnRework.Visible = True Then
                If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                    ErrorCode2Msg("DB connectivity failed!")
                    Exit Sub
                End If
                strQry = "UPDate ItemMst" & _
                    " Set Status = 2 Where pRowID = '" & Trim(dtHdr.Rows(0).Item("pRowID")) & "'"
                If CommonFxn.ExecuteQuery(strQry, Trim(dtHdr.Rows(0).Item("pRowID")), "ItemMst Status Updation", "Requisition Header") < 0 Then
                    CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                    ErrorCode2Msg("Could not update Item Master Status!")
                    Exit Sub
                End If
            End If
            CommonFxn.ExecuteQuery("COMMIT TRAN")
            intSaveSuccess = 1
            LoadData()
        End Sub
#End Region

#Region " Save Item Alert Color Code Information "
        Private Function SaveColorInformation() As Boolean
            Dim Qry, strColorID As String
            Dim intOLdColorID As Integer


            Qry = "Select NewcolorID, OldcolorID From AssoColor  " & _
                  " Where pRowID = (select Max(pRowiD) From AssoColor " & _
                  " Where AssoID = '" & Trim(strpRowID) & "') "

            ds = CommonFxn.GetData(Qry)

            If ds.Tables(0).Rows.Count <> 0 Then
                intOLdColorID = ds.Tables(0).Rows(0).Item("NewcolorID")
            Else
                blnColorChanged = True
            End If

            If blnColorChanged Then
                Dim Remarks As String = ""
                Remarks = Trim(Request("hdColorRemarks"))
                'Generate strpRowID
                strColorID = CommonFxn.GenerateNewID("AssoColor")
                Qry = " Insert into AssoColor(pRowID, LocID, AssoID, AssoType, NewColorID, OldColorID, " & _
                     " recDirty, recEnable, recUser, recAddDt, recDt,Remarks) " & _
                     " Values ('" & strColorID & "','" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                     " '" & strpRowID & "', '11'," & dtHdr.Rows(0).Item("ColorID") & ", " & _
                     " " & IIf(ds.Tables(0).Rows.Count <> 0, intOLdColorID, "Null") & "," & _
                     " 1, 1, '" & CommonFxn.User.ID & "', getDate(), GetDate(),'" & Trim(Remarks) & "')"
                If CommonFxn.ExecuteQuery(Qry, strColorID, "Insertion", "ItemColor") < 0 Then
                    strColorID = ""
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not insert the Color record!")
                    Return False
                End If
            End If

            Return True
        End Function
#End Region

#Region " Upload & Remove Style Image "
        Private Function UpLoadImage() As Boolean
            Dim strFile, strFileName, xtr(), strQry, strFileExtn As String

            ' -- Get File Name -----------------------------------
            strFile = inpfileup.PostedFile.FileName
            xtr = Split(strFile, "\")
            strFileName = Trim(xtr(UBound(xtr)))

            If Trim(strFileName) = "" Then Return True

            xtr = Split(strFileName, ".")
            strFileExtn = Trim(xtr(UBound(xtr)))
            ' ----------------------------------------------------

            ' -- Upload File -------------------------------------
            strFileName = strpRowID & "." & strFileExtn
            strFile = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) & "Images\" & Trim(strFileName)
            On Error GoTo errFlg
            inpfileup.PostedFile.SaveAs(strFile)
            On Error GoTo 0
            ' ----------------------------------------------------

            ' -- Save File Name ----------------------------------
            strQry = " Update ItemMst Set ImageName = '" & Replace(Trim(strFileName), "'", "''") & "', " & _
                " ImageExtn = '" & Replace(Trim(strFileExtn), "'", "''") & "',  " & _
                " ImageRecDate = getdate(), ImageRecUser='" & CommonFxn.User.ID & "',  " & _
                " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                " Where pRowID = '" & strpRowID & "' "
            CommonFxn.ExecuteQuery(strQry)
            ' ----------------------------------------------------

            Return True
            Exit Function
errFlg:
            Return False
        End Function
        Protected Sub btnRemImage_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnRemImage.ServerClick
            Dim strQry As String

            strQry = " Update ItemMst Set " & _
                      " ImageName = '', ImageExtn = '',  " & _
                      " ImageRecDate = Null, ImageRecUser = Null,  " & _
                      " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                      " Where pRowID = '" & strpRowID & "' "

            If CommonFxn.ExecuteQuery(strQry, strpRowID, "Updation of Item Master", "ItemMaster") < 0 Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                ErrorCode2Msg("Could not Remove the Image!")
                Exit Sub
            End If

            intSaveSuccess = 1
            LoadData()
        End Sub
#End Region

#Region " Style Header "

#Region " Load "
#End Region

#Region " Display "
#End Region

#Region " Save "
        Private Function SaveStyleHeader(ByVal blnDirty As Boolean) As Boolean
            Dim strQry, strTnAID As String

            strTnAID = POFxn.GetDefaultTnAID()

            ' -- Save Header Information -----------------------------------------
            If Trim(strpRowID) = "" Then
                strpRowID = CommonFxn.GenerateNewID("ItemMst")

                ' ------------------------ Added By Amit Tiwari on 19-Dec-2014 for generating autogenerated style code Start

                If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                    strItemNo = Trim(dtHdr.Rows(0).Item("ItemNo"))
                Else
                    strItemNo = CommonFxn.GenerateNewCode("ItemMst", "ItemNo", Mid(UCase(Trim(dtHdr.Rows(0).Item("ProdAbbrv"))), 1, 2)) ''''Genrate ItemNo
                End If

                ' ------------------------ Added By Amit Tiwari on 19-Dec-2014 for generating autogenerated style code End

                'Inserting the Data
                strQry = "INSERT INTO ItemMst (pRowID, LocID, FabType, ItemNo, ProdID, " & _
                    " ItemDescr, ItemBriefDescr, Introby, IntroCode, IntroCode2, ItemShow, " & _
                    " " & _
                    " SeasonID, ThemeID, ClassificationID, BrandID, CurrencyID, CustomerID, CustDeptID, DesignerID, ProductManagerID, BuyerID, StylistID, " & _
                    " Sampleavlble, Artworkavlble, UnitID, SizeGroupID, cbm, weight, weightunit, " & _
                    " " & _
                    " VendorID, VendorID2, BaseMatID, TnAID, STTnAID, ComposID, ComposDescr,ComposDescr2, QCatgID, " & _
                    " OriginCountryID, FunctionID, FabricationProcedureID, HSCode, " & _
                    " WashcareDryingID, WashcareWashingID, WashcareColorfastnessID, WashcareCleaningID, WashcareIroningID, " & _
                    " IPDimn, IDimn, IPMargin,IPNo,OPDescr,OPMargin,PalletDimn,SRID,IDescr, " & _
                    " BarCodeCaption, UPCNo,ItQtyContainer,ShipModeID,IPDescr,InnerBarCode,InnerBarCodeValue,IPWt, " & _
                    " IPCBM,IPQty,PortofLoadingID,MPType,MstPackBarCode,MstPackBarCodeValue,OPWt,OPCBM, OPQty,PortofDischargeID, " & _
                    " PalletDescr,PalletBarCode,PalletBarCodeValue,PalletWt,PalletCBM,PalletQty, Destination ," & _
                    " LCBM,LWeight,LWeightUnit,FreightAmt, Min_20Ft,Max_20Ft,Min_40Ft,Max_40Ft,Min_40Ft_HC,Max_40Ft_HC,CbmBlnc_20,CbmBlnc_40, " & _
                    " DesignNO, HologramNo, VendorCode,VendorCap, INRAmountMst, MOQMst, PLTMst,VendorName, Holoram_User, Hologram_ExpiryDt, Hologram_EstablishDt, recEnable, Status, recDirty, recUser,StyleRemarks) " & _
                    " Values ( '" & strpRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & IIf(IsSet <> 0, 8, 0) & " , " & _
                    " '" & strItemNo & "',  '" & Trim(strProdID) & "', " & _
                    " " & _
                    " '" & Replace(Trim(dtHdr.Rows(0).Item("ItemDescr")), "'", "''") & "', " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("ItemBriefDescr")) = "", "NULL", "'" & Replace(Trim(dtHdr.Rows(0).Item("ItemBriefDescr")), "'", "''") & "'") & ", " & _
                    " " & dtHdr.Rows(0).Item("Introby") & ", " & _
                    " '" & Replace(Trim(dtHdr.Rows(0).Item("IntroCode")), "'", "''") & "', " & _
                    " '" & Replace(Trim(dtHdr.Rows(0).Item("IntroCode2")), "'", "''") & "', " & _
                    " " & Val(dtHdr.Rows(0).Item("ItemShow")) & ",  " & _
                    " " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("SeasonID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("SeasonID")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("ThemeID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("ThemeID")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("ClassificationID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("ClassificationID")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("BrandID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("BrandID")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("CurrencyID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("CurrencyID")) & "'") & ",  " & _
                    " " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("CustomerID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("CustomerID")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("CustDeptID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("CustDeptID")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("DesignerID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("DesignerID")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("ProductManagerID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("ProductManagerID")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("BuyerID")) = "", "NULL", "'" & dtHdr.Rows(0).Item("BuyerID") & "'") & ", " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("StylistID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("StylistID")) & "'") & ", " & _
                    " " & _
                    " '" & Replace(Trim(dtHdr.Rows(0).Item("Sampleavlble")), "'", "''") & "', " & _
                    " '" & Replace(Trim(dtHdr.Rows(0).Item("Artworkavlble")), "'", "''") & "', " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("UnitID")) = "", "null", "'" & dtHdr.Rows(0).Item("UnitID") & "'") & ", " & _
                    " " & IIf(IsSize = 0 Or Trim(dtHdr.Rows(0).Item("SizeGroupID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("SizeGroupID")) & "'") & ",  " & _
                    " " & Val(dtHdr.Rows(0).Item("CBM")) & ",  " & _
                    " " & Val(dtHdr.Rows(0).Item("Weight")) & ",  " & _
                    " " & Val(dtHdr.Rows(0).Item("WeightUnit")) & ",  " & _
                    " " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("VendorID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("VendorID")) & "'") & ", " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("VendorID2")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("VendorID2")) & "'") & ", " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("BaseMatID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("BaseMatID")) & "'") & ", " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("TnAID")) = "", IIf(Trim(strTnAID) = "", "null", "'" & Trim(strTnAID) & "'"), "'" & Trim(dtHdr.Rows(0).Item("TnAID")) & "'") & ", " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("STTnAID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("STTnAID")) & "'") & ", " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("ComposID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("ComposID")) & "'") & ", " & _
                    " '" & Replace(Trim(dtHdr.Rows(0).Item("ComposDescr")), "'", "''") & "', " & _
                    " '" & Replace(Trim(dtHdr.Rows(0).Item("ComposDescr2")), "'", "''") & "', " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("QCatgID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("QCatgID")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("OriginCountryID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("OriginCountryID")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("FunctionID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("FunctionID")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("FabricationProcedureID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("FabricationProcedureID")) & "'") & ",  " & _
                    " '" & Replace(Trim(dtHdr.Rows(0).Item("HSCode")), "'", "''") & "', " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("WashcareDryingID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("WashcareDryingID")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("WashcareWashingID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("WashcareWashingID")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("WashcareColorfastnessID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("WashcareColorfastnessID")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("WashcareCleaningID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("WashcareCleaningID")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("WashcareIroningID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("WashcareIroningID")) & "'") & ",  " & _
                    " " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("IPDimn")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("IPDimn")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("IDimn")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("IDimn")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("IPMargin")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("IPMargin")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("IPNo")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("IPNo")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("OPDescr")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("OPDescr")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("OPMargin")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("OPMargin")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("PalletDimn")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("PalletDimn")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("SRID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("SRID")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("IDescr")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("IDescr")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("BarCodeCaption")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("BarCodeCaption")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("UPCNo")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("UPCNo")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("ItQtyContainer")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("ItQtyContainer")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("ShipModeID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("ShipModeID")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("IPDescr")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("IPDescr")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("InnerBarCode")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("InnerBarCode")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("InnerBarCodeValue")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("InnerBarCodeValue")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("IPWt")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("IPWt")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("IPCBM")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("IPCBM")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("IPQty")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("IPQty")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("PortofLoadingID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("PortofLoadingID")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("MPType")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("MPType")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("MstPackBarCode")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("MstPackBarCode")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("MstPackBarCodeValue")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("MstPackBarCodeValue")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("OPWt")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("OPWt")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("OPCBM")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("OPCBM")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("OPQty")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("OPQty")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("PortofDischargeID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("PortofDischargeID")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("PalletDescr")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("PalletDescr")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("PalletBarCode")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("PalletBarCode")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("PalletBarCodeValue")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("PalletBarCodeValue")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("PalletWt")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("PalletWt")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("PalletCBM")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("PalletCBM")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("PalletQty")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("PalletQty")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("Destination")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("Destination")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("LCBM")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("LCBM")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("LWeight")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("LWeight")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("LWeightUnit")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("LWeightUnit")) & "'") & ",  " & _
                    " " & Val(dtHdr.Rows(0).Item("FreightAmt")) & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("Min_20Ft")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("Min_20Ft")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("Max_20Ft")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("Max_20Ft")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("Min_40Ft")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("Min_40Ft")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("Max_40Ft")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("Max_40Ft")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("Min_40Ft_HC")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("Min_40Ft_HC")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("Max_40Ft_HC")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("Max_40Ft_HC")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("CbmBlnc_20")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("CbmBlnc_20")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("CbmBlnc_40")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("CbmBlnc_40")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("DesignNO")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("DesignNO")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("HologramNo")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("HologramNo")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("VendorCode")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("VendorCode")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("VendorCap")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("VendorCap")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("INRAmountMst")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("INRAmountMst")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("MOQMst")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("MOQMSt")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("PLTMst")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("PLTMst")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("VendorName")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("VendorName")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("Holoram_User")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("Holoram_User")) & "'") & ",  " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("Hologram_ExpiryDt"))) & ", " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("Hologram_EstablishDt"))) & ", " & _
                    " " & Val(dtHdr.Rows(0).Item("recEnable")) & ", 1, 1, '" & CommonFxn.User.ID & "'," & _
                    " '" & Replace(Trim(dtHdr.Rows(0).Item("StyleRemarks")), "'", "''") & "'" & _
                    ")"
                If CommonFxn.ExecuteQuery(strQry, strpRowID, "Insertion of Item Master", "ItemMSt") < 0 Then
                    strpRowID = ""
                    ErrorCode2Msg("Could not insert Item Master record!")
                    Return False
                End If

                '-------- AutoIncrement Item Code Strat By Amit Tiwari On 17-Dec-2014

                'If Not CommonFxn.CodeGenerationLogic.GenerateNumber("92", strpRowID) Then
                '    CommonFxn.ExecuteQuery("Rollback Tran")
                '    ErrorCode2Msg("Could not Generate " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~92~92")) & "!!")
                '    Return False
                'End If

                '-------- AutoIncrement Item Code End By Amit Tiwari On 17-Dec-2014

            ElseIf blnDirty Then
                strQry = "Update ItemMst set ItemNo = '" & Replace(Trim(dtHdr.Rows(0).Item("ItemNo")), "'", "''") & "',  " & _
                    " ItemDescr = '" & Replace(Trim(dtHdr.Rows(0).Item("ItemDescr")), "'", "''") & "', " & _
                    " ItemBriefDescr = " & IIf(Trim(dtHdr.Rows(0).Item("ItemBriefDescr")) = "", "NULL", "'" & Replace(Trim(dtHdr.Rows(0).Item("ItemBriefDescr")), "'", "''") & "'") & ", " & _
                    " Introby = " & dtHdr.Rows(0).Item("Introby") & ", " & _
                    " IntroCode = '" & Replace(Trim(dtHdr.Rows(0).Item("IntroCode")), "'", "''") & "', " & _
                    " IntroCode2 = '" & Replace(Trim(dtHdr.Rows(0).Item("IntroCode2")), "'", "''") & "', " & _
                    " /* recEnable = " & Val(dtHdr.Rows(0).Item("recEnable")) & ", */ " & _
                    " ItemShow = " & Val(dtHdr.Rows(0).Item("ItemShow")) & ",  " & _
                    " " & _
                    " SeasonID = " & IIf(Trim(dtHdr.Rows(0).Item("SeasonID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("SeasonID")) & "'") & ",  " & _
                    " ThemeID = " & IIf(Trim(dtHdr.Rows(0).Item("ThemeID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("ThemeID")) & "'") & ",  " & _
                    " ClassificationID = " & IIf(Trim(dtHdr.Rows(0).Item("ClassificationID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("ClassificationID")) & "'") & ",  " & _
                    " BrandID = " & IIf(Trim(dtHdr.Rows(0).Item("BrandID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("BrandID")) & "'") & ",  " & _
                    " CurrencyID = " & IIf(Trim(dtHdr.Rows(0).Item("CurrencyID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("CurrencyID")) & "'") & ",  " & _
                    " " & _
                    " CustomerID = " & IIf(Trim(dtHdr.Rows(0).Item("CustomerID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("CustomerID")) & "'") & ",  " & _
                    " CustDeptID = " & IIf(Trim(dtHdr.Rows(0).Item("CustDeptID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("CustDeptID")) & "'") & ",  " & _
                    " DesignerID = " & IIf(Trim(dtHdr.Rows(0).Item("DesignerID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("DesignerID")) & "'") & ",  " & _
                    " ProductManagerID = " & IIf(Trim(dtHdr.Rows(0).Item("ProductManagerID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("ProductManagerID")) & "'") & ",  " & _
                    " BuyerID = " & IIf(Trim(dtHdr.Rows(0).Item("BuyerID")) = "", "NULL", "'" & dtHdr.Rows(0).Item("BuyerID") & "'") & ", " & _
                    " StylistID = " & IIf(Trim(dtHdr.Rows(0).Item("StylistID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("StylistID") & "'")) & ", " & _
                    " " & _
                    " Sampleavlble = '" & Replace(Trim(dtHdr.Rows(0).Item("Sampleavlble")), "'", "''") & "', " & _
                    " Artworkavlble = '" & Replace(Trim(dtHdr.Rows(0).Item("Artworkavlble")), "'", "''") & "', " & _
                    " UnitID = " & IIf(Trim(dtHdr.Rows(0).Item("UnitID")) = "", "null", "'" & dtHdr.Rows(0).Item("UnitID") & "'") & ", " & _
                    " SizeGroupID = " & IIf(IsSize = 0 Or Trim(dtHdr.Rows(0).Item("SizeGroupID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("SizeGroupID")) & "'") & ",  " & _
                    " cbm = " & Val(dtHdr.Rows(0).Item("CBM")) & ",  " & _
                    " weight = " & Val(dtHdr.Rows(0).Item("Weight")) & ",  " & _
                    " weightunit = " & Val(dtHdr.Rows(0).Item("WeightUnit")) & ",  " & _
                    " " & _
                    " VendorID = " & IIf(Trim(dtHdr.Rows(0).Item("VendorID")) = "", "NULL", "'" & dtHdr.Rows(0).Item("VendorID") & "'") & ", " & _
                    " VendorID2 = " & IIf(Trim(dtHdr.Rows(0).Item("VendorID2")) = "", "NULL", "'" & dtHdr.Rows(0).Item("VendorID2") & "'") & ", " & _
                    " BaseMatID= " & IIf(Trim(dtHdr.Rows(0).Item("BaseMatID")) = "", "NULL", "'" & dtHdr.Rows(0).Item("BaseMatID") & "'") & ", " & _
                    " TnAID= " & IIf(Trim(dtHdr.Rows(0).Item("TnAID")) = "", "NULL", "'" & dtHdr.Rows(0).Item("TnAID") & "'") & ", " & _
                    " STTnAID= " & IIf(Trim(dtHdr.Rows(0).Item("STTnAID")) = "", "NULL", "'" & dtHdr.Rows(0).Item("STTnAID") & "'") & ", " & _
                    " ComposID = " & IIf(Trim(dtHdr.Rows(0).Item("ComposID")) = "", "NULL", "'" & dtHdr.Rows(0).Item("ComposID") & "'") & ", " & _
                    " ComposDescr = '" & Replace(Trim(dtHdr.Rows(0).Item("ComposDescr")), "'", "''") & "', " & _
                    " ComposDescr2 = '" & Replace(Trim(dtHdr.Rows(0).Item("ComposDescr2")), "'", "''") & "', " & _
                    " QCatgID = " & IIf(Trim(dtHdr.Rows(0).Item("QCatgID")) = "", "NULL", "'" & dtHdr.Rows(0).Item("QCatgID") & "'") & ", " & _
                    " " & _
                    " OriginCountryID  = " & IIf(Trim(dtHdr.Rows(0).Item("OriginCountryID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("OriginCountryID")) & "'") & ",  " & _
                    " FunctionID  = " & IIf(Trim(dtHdr.Rows(0).Item("FunctionID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("FunctionID")) & "'") & ",  " & _
                    " FabricationProcedureID = " & IIf(Trim(dtHdr.Rows(0).Item("FabricationProcedureID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("FabricationProcedureID")) & "'") & ",  " & _
                    " HSCode = '" & Replace(Trim(dtHdr.Rows(0).Item("HSCode")), "'", "''") & "', " & _
                    " " & _
                    " WashcareDryingID = " & IIf(Trim(dtHdr.Rows(0).Item("WashcareDryingID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("WashcareDryingID")) & "'") & ",  " & _
                    " WashcareWashingID = " & IIf(Trim(dtHdr.Rows(0).Item("WashcareWashingID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("WashcareWashingID")) & "'") & ",  " & _
                    " WashcareColorfastnessID = " & IIf(Trim(dtHdr.Rows(0).Item("WashcareColorfastnessID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("WashcareColorfastnessID")) & "'") & ",  " & _
                    " WashcareCleaningID  = " & IIf(Trim(dtHdr.Rows(0).Item("WashcareCleaningID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("WashcareCleaningID")) & "'") & ",  " & _
                    " WashcareIroningID  = " & IIf(Trim(dtHdr.Rows(0).Item("WashcareIroningID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("WashcareIroningID")) & "'") & ",  " & _
                    " " & _
                     " IPDimn = " & IIf(Trim(dtHdr.Rows(0).Item("IPDimn")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("IPDimn")) & "'") & ",  " & _
                    " IDimn = " & IIf(Trim(dtHdr.Rows(0).Item("IDimn")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("IDimn")) & "'") & ",  " & _
                    " IPMargin = " & IIf(Trim(dtHdr.Rows(0).Item("IPMargin")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("IPMargin")) & "'") & ",  " & _
                    " IPNo = " & IIf(Trim(dtHdr.Rows(0).Item("IPNo")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("IPNo")) & "'") & ",  " & _
                    " OPDescr = " & IIf(Trim(dtHdr.Rows(0).Item("OPDescr")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("OPDescr")) & "'") & ",  " & _
                    " OPMargin = " & IIf(Trim(dtHdr.Rows(0).Item("OPMargin")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("OPMargin")) & "'") & ",  " & _
                    " PalletDimn = " & IIf(Trim(dtHdr.Rows(0).Item("PalletDimn")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("PalletDimn")) & "'") & ",  " & _
                    " SRID = " & IIf(Trim(dtHdr.Rows(0).Item("SRID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("SRID")) & "'") & ",  " & _
                    " IDescr = " & IIf(Trim(dtHdr.Rows(0).Item("IDescr")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("IDescr")) & "'") & ",  " & _
                    " BarCodeCaption =" & IIf(Trim(dtHdr.Rows(0).Item("BarCodeCaption")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("BarCodeCaption")) & "'") & ",  " & _
                    " UPCNo = " & IIf(Trim(dtHdr.Rows(0).Item("UPCNo")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("UPCNo")) & "'") & ",  " & _
                    " ItQtyContainer = " & IIf(Trim(dtHdr.Rows(0).Item("ItQtyContainer")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("ItQtyContainer")) & "'") & ",  " & _
                    " ShipModeID = " & IIf(Trim(dtHdr.Rows(0).Item("ShipModeID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("ShipModeID")) & "'") & ",  " & _
                    " IPDescr = " & IIf(Trim(dtHdr.Rows(0).Item("IPDescr")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("IPDescr")) & "'") & ",  " & _
                    " InnerBarCode = " & IIf(Trim(dtHdr.Rows(0).Item("InnerBarCode")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("InnerBarCode")) & "'") & ",  " & _
                    " InnerBarCodeValue = " & IIf(Trim(dtHdr.Rows(0).Item("InnerBarCodeValue")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("InnerBarCodeValue")) & "'") & ",  " & _
                    " IPWt = " & IIf(Trim(dtHdr.Rows(0).Item("IPWt")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("IPWt")) & "'") & ",  " & _
                    " IPCBM = " & IIf(Trim(dtHdr.Rows(0).Item("IPCBM")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("IPCBM")) & "'") & ",  " & _
                    " IPQty = " & IIf(Trim(dtHdr.Rows(0).Item("IPQty")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("IPQty")) & "'") & ",  " & _
                    " PortofLoadingID = " & IIf(Trim(dtHdr.Rows(0).Item("PortofLoadingID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("PortofLoadingID")) & "'") & ",  " & _
                    " MPType = " & IIf(Trim(dtHdr.Rows(0).Item("MPType")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("MPType")) & "'") & ",  " & _
                    " MstPackBarCode = " & IIf(Trim(dtHdr.Rows(0).Item("MstPackBarCode")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("MstPackBarCode")) & "'") & ",  " & _
                    " MstPackBarCodeValue = " & IIf(Trim(dtHdr.Rows(0).Item("MstPackBarCodeValue")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("MstPackBarCodeValue")) & "'") & ",  " & _
                    " OPWt = " & IIf(Trim(dtHdr.Rows(0).Item("OPWt")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("OPWt")) & "'") & ",  " & _
                    " OPCBM = " & IIf(Trim(dtHdr.Rows(0).Item("OPCBM")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("OPCBM")) & "'") & ",  " & _
                    " OPQty = " & IIf(Trim(dtHdr.Rows(0).Item("OPQty")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("OPQty")) & "'") & ",  " & _
                    " PortofDischargeID = " & IIf(Trim(dtHdr.Rows(0).Item("PortofDischargeID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("PortofDischargeID")) & "'") & ",  " & _
                    " PalletDescr = " & IIf(Trim(dtHdr.Rows(0).Item("PalletDescr")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("PalletDescr")) & "'") & ",  " & _
                    " PalletBarCode = " & IIf(Trim(dtHdr.Rows(0).Item("PalletBarCode")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("PalletBarCode")) & "'") & ",  " & _
                    " PalletBarCodeValue = " & IIf(Trim(dtHdr.Rows(0).Item("PalletBarCodeValue")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("PalletBarCodeValue")) & "'") & ",  " & _
                    " PalletWt = " & IIf(Trim(dtHdr.Rows(0).Item("PalletWt")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("PalletWt")) & "'") & ",  " & _
                    " PalletCBM =  " & IIf(Trim(dtHdr.Rows(0).Item("PalletCBM")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("PalletCBM")) & "'") & ",  " & _
                    " PalletQty = " & IIf(Trim(dtHdr.Rows(0).Item("PalletQty")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("PalletQty")) & "'") & ",  " & _
                    " Destination = " & IIf(Trim(dtHdr.Rows(0).Item("Destination")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("Destination")) & "'") & ",  " & _
                    " LCBM = " & IIf(Trim(dtHdr.Rows(0).Item("LCBM")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("LCBM")) & "'") & ",  " & _
                    " LWeight = " & IIf(Trim(dtHdr.Rows(0).Item("LWeight")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("LWeight")) & "'") & ",  " & _
                    " LWeightUnit = " & IIf(Trim(dtHdr.Rows(0).Item("LWeightUnit")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("LWeightUnit")) & "'") & ",  " & _
                    " FreightAmt = " & IIf(Trim(dtHdr.Rows(0).Item("FreightAmt")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("FreightAmt")) & "'") & ",  " & _
                    " Min_20Ft = " & IIf(Trim(dtHdr.Rows(0).Item("Min_20Ft")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("Min_20Ft")) & "'") & ",  " & _
                    " Max_20Ft =" & IIf(Trim(dtHdr.Rows(0).Item("Max_20Ft")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("Max_20Ft")) & "'") & ",  " & _
                    " Min_40Ft = " & IIf(Trim(dtHdr.Rows(0).Item("Min_40Ft")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("Min_40Ft")) & "'") & ",  " & _
                    " Max_40Ft = " & IIf(Trim(dtHdr.Rows(0).Item("Max_40Ft")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("Max_40Ft")) & "'") & ",  " & _
                    " Min_40Ft_HC = " & IIf(Trim(dtHdr.Rows(0).Item("Min_40Ft_HC")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("Min_40Ft_HC")) & "'") & ",  " & _
                    " Max_40Ft_HC = " & IIf(Trim(dtHdr.Rows(0).Item("Max_40Ft_HC")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("Max_40Ft_HC")) & "'") & ",  " & _
                    " CbmBlnc_20 = " & IIf(Trim(dtHdr.Rows(0).Item("CbmBlnc_20")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("CbmBlnc_20")) & "'") & ",  " & _
                    " CbmBlnc_40 = " & IIf(Trim(dtHdr.Rows(0).Item("CbmBlnc_40")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("CbmBlnc_40")) & "'") & ",  " & _
                    " DesignNO = " & IIf(Trim(dtHdr.Rows(0).Item("DesignNO")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("DesignNO")) & "'") & ",  " & _
                    " VendorCode = '" & Trim(dtHdr.Rows(0).Item("VendorCode")) & "', " & _
                    " VendorCap = '" & Trim(dtHdr.Rows(0).Item("VendorCap")) & "', " & _
                    " INRAmountMst = '" & Trim(dtHdr.Rows(0).Item("INRAmountMst")) & "', " & _
                    " MOQMst = '" & Trim(dtHdr.Rows(0).Item("MOQMst")) & "', " & _
                    " PLTMst = '" & Trim(dtHdr.Rows(0).Item("PLTMst")) & "', " & _
                    " StyleRemarks = '" & Replace(Trim(dtHdr.Rows(0).Item("StyleRemarks")), "'", "''") & "', " & _
                    " VendorName = '" & Trim(dtHdr.Rows(0).Item("VendorName")) & "', "
                If blnHologram Then
                    strQry &= " HologramNo = '" & Trim(dtHdr.Rows(0).Item("HologramNo")) & "', " & _
                    " Holoram_User = '" & Trim(dtHdr.Rows(0).Item("Holoram_User")) & "', " & _
                    " Hologram_ExpiryDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("Hologram_ExpiryDt"))) & ", " & _
                    " Hologram_EstablishDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("Hologram_EstablishDt"))) & ", "
                End If

                strQry &= " Status= " & IIf(Val(dtHdr.Rows(0).Item("Status")) = 2, 1, Val(dtHdr.Rows(0).Item("Status"))) & ", " & _
                " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                " Where pRowID = '" & strpRowID & "'"
                If CommonFxn.ExecuteQuery(strQry, strpRowID, "Updation of Item Master", "ItemMaster") < 0 Then
                    ErrorCode2Msg("Could not update Item Master record!")
                    Return False
                End If
                End If
                ' --------------------------------------------------------------------
                Return True
        End Function
#End Region

#Region " Get "
        Private Function GetStyleHeader() As Boolean
            Dim blnDirty As Boolean

            ' -- Get Header Information ------------------------------------------
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ItemNo", Trim(Request("txtItemNo")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "IntroCode", Trim(Request("txtIntroCode")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Introby", Val(Request("hdIntro")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "IntroCode2", Trim(Request("txtIntroCode2")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ItemDescr", Trim(Request("txtStyleDescr")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ItemBriefDescr", Trim(Request("txtBStyleDescr")), blnDirty)

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "recEnable", Val(Request("chkEnable")), blnDirty)
            blnColorChanged = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ColorID", Val(Request("hdAlertColorCode")), blnColorChanged)

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SeasonID", Trim(Request("hdSeasonID")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SeasonDescr", Trim(Request("hdSeason")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ThemeID", Trim(Request("hdThemeID")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ThemeDescr", Trim(Request("hdTheme")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ClassificationID", Trim(Request("hdClassificationID")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ClassificationDescr", Trim(Request("hdClassification")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "BrandID", Trim(Request("hdBrandID")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CurrencyID", Trim(Request("hdCurrencyID")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "BrandDescr", Trim(Request("hdBrand")), blnDirty)

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CustomerID", Trim(Request("hdCustomerID")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Customer", Trim(Request("hdCustomer")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CustDeptID", Trim(Request("hdCustDeptID")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CustDept", Trim(Request("hdCustDept")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "DesignerID", Trim(Request("hdDesignerID")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Designer", Trim(Request("hdDesigner")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ProductManagerID", Trim(Request("hdProductManagerID")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ProductManager", Trim(Request("hdProductManager")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "BuyerID", Trim(Request("hdBuyerID")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Buyer", Trim(Request("hdBuyer")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "StylistID", Trim(Request("hdStylistID")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Stylist", Trim(Request("hdStylist")), blnDirty)


            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Sampleavlble", Trim(Request("txtSampleavlble")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Artworkavlble", Trim(Request("txtArtworkavlble")), blnDirty)

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "UnitID", cboUnit.SelectedItem.Value, blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SizeGroupID", IIf(IsSize = 0, "", cboSizeGroup.SelectedValue), blnDirty)

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "cbm", Val(Request("txtCBM")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "weightunit", Val(Request("weightunit")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "weight", Val(Request("txtweight")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "MinStock", Val(Request("txtItemMinStock")), blnDirty)

            ' Collection
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ItemShow", Val(Request("hdItemShow")), blnDirty)
            ' --------------------------------------------------------------------

            ' -- Get Sourcing Details --------------------------------------------
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "VendorID", Trim(Request("hdVendorID")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Vendor", Trim(Request("hdVendor")), blnDirty)

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "VendorID2", Trim(Request("hdVendorID2")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Vendor2", Trim(Request("hdVendor2")), blnDirty)

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "BaseMatID", Trim(Request("hdBMatID")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "BaseMat", Trim(Request("hdTnaTemp")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "BaseMatDescr", Trim(Request("hdBMat")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "TnaID", Trim(Request("hdTnaID")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ProdRoute", Trim(Request("hdTna")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "STTnaID", Trim(Request("hdSTTnaID")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "STProdRoute", Trim(Request("hdSTTna")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ComposID", Trim(Request("hdComposID")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ComposDescr", Trim(Request("txtComposDescr")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ComposDescr2", Trim(Request("txtComposDescr2")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CompDescr", Trim(Request("hdCompos")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "QuotaDescr", Trim(Request("hdQCatg")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "QCatgID", Trim(Request("hdQCatgID")), blnDirty)

            'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "WashcareID", Trim(Request("hdWashcareID")), blnDirty)
            'blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "WashcareDescr", Trim(Request("hdWashcareDs")), blnDirty)

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "FunctionID", Trim(Request("hdFunctionID")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "FunctionDescr", Trim(Request("hdFunction")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "FabricationProcedureID", Trim(Request("hdFabricationProcedureID")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "FabricationProcedureDescr", Trim(Request("hdFabricationProcedure")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "OriginCountryID", Trim(Request("hdCountryID")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "OriginCountryDescr", Trim(Request("hdCountry")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "HSCode", Trim(Request("txtHSCodeDescr")), blnDirty)

            ' Washcare
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "WashcareDryingID", Trim(Request("hdWashcareDryingID")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "WashcareDryingDescr", Trim(Request("hdWashcareDrying")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "WashcareWashingID", Trim(Request("hdWashcareWashingID")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "WashcareWashingDescr", Trim(Request("hdWashcareWashing")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "WashcareColorfastnessID", Trim(Request("hdWashcareColorfastnessID")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "WashcareColorfastnessDescr", Trim(Request("hdWashcareColorfastness")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "WashcareCleaningID", Trim(Request("hdWashcareCleaningID")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "WashcareCleaningDescr", Trim(Request("hdWashcareCleaningI")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "WashcareIroningID", Trim(Request("hdWashcareIroningID")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "WashcareIroningDescr", Trim(Request("hdWashcareIroning")), blnDirty)

            'Logistic Details
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "IPDimn", Trim(Request("txtIPDimn")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "IDimn", Trim(Request("txtIDimn")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "IPMargin", Trim(Request("txtIPMargin")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "IPNo", Trim(Request("txtIPNo")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "OPDescr", Trim(Request("txtODescr")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "OPMargin", Trim(Request("txtOPMargin")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PalletDimn", Trim(Request("txtPalletDimn")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SOID", Trim(Request("hdSOID")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "IDescr", Trim(Request("txtIDescr")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "BarCodeCaption", Trim(Request("txtBarCodeCaption")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "UPCNo", Trim(Request("txtUPC")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ItQtyContainer", Val(Request("txtItQtyContainer")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ShipModeID", Trim(Request("cboShipVia")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "IPDescr", Trim(Request("txtIPDescr")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "InnerBarCode", Trim(Request("txtInnerBarCode")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "InnerBarCodeValue", Trim(Request("txtInnerBarCodeValue")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "IPWt", Val(Request("txtIWt")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "IPCBM", Val(Request("txtICBM")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "IPQty", Val(Request("txtIQty")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PortofLoading", Trim(Request("txtPortofLoading")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PortofLoadingID", Trim(Request("hdPortofLoadingID")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "MPType", Trim(Request("cboMPType")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "MstPackBarCode", Trim(Request("txtBarCode")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "MstPackBarCodeValue", Trim(Request("txtBarCodeValue")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "OPWt", Val(Request("txtOWt")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "OPCBM", Val(Request("txtOCBM")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "OPQty", Val(Request("txtOQty")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PortofDischarge", Trim(Request("txtPortofDischarge")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PortofDischargeID", Trim(Request("hdPortofDischargeID")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PalletDescr", Trim(Request("txtPalletDescr")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PalletBarCode", Trim(Request("txtPalletBarCode")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PalletBarCodeValue", Trim(Request("txtPalletBarCodeValue")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PalletWt", Val(Request("txtPalletWt")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PalletCBM", Val(Request("txtPalletCBM")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PalletQty", Val(Request("txtPalletQty")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Destination", Trim(Request("txtDestination")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "LCBM", Val(Request("txtLCBM")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "LWeight", Val(Request("txtLWeight")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "LWeightUnit", Val(Request("hdLWeightUnit")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "DesignNO", Trim(Request("txtDesignNO")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "HologramNo", Trim(Request("txthologramNo")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "VendorCode", Trim(Request("txtVendorCode")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "VendorCap", Trim(Request("hdVendorCap")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "INRAmountMst", Trim(Request("txtINRAmount")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "MOQMst", Trim(Request("txtMOQMst")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PLTMst", Trim(Request("txtPLTMst")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "VendorName", Trim(Request("hdVendorName")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "VendorDesp", Trim(Request("hdVendorDesp")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Holoram_User", Trim(Request("hdUser")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "hologram_ExpiryDt", Trim(Request("txthologram_ExpiryDt")), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Hologram_EstablishDt", Trim(Request("txtHologram_EstablishDt")), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "VendorName", Trim(Request("hdVendorName")), blnDirty)

            ' --------------------------------------------------------------------
            If blnContainerCapacity Then
                'Container Cubic Capcity-----------------------------------------------
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Min_20Ft", Val(Request("txt20min")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Max_20Ft", Val(Request("txt20max")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Min_40Ft", Val(Request("txt40min")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Max_40Ft", Val(Request("txt40max")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Min_40Ft_HC", Val(Request("txt40hcmin")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Max_40Ft_HC", Val(Request("txt40hcmax")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CbmBlnc_20", Val(Request("txt20BlncCBM")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CbmBlnc_40", Val(Request("txt40BlncCBM")), blnDirty)
                '-----------------------
            End If
            'Freight Amount
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "FreightAmt", Val(Request("txtFreight")), blnDirty)
            ' --------------------------------------------------------------------
            'Style Remark
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "StyleRemarks", Trim(Request("txtStyleRemarks")), blnDirty)
            ' --------------------------------------------------------------------
            Return blnDirty
        End Function
#End Region

#End Region

#Region " Color Matrix "
        Private Sub LoadColorMatrix()
            If IsColor < 1 Or dtHdr.Rows(0).Item("pRowID") = "" Then Exit Sub
            Dim strSQL As String

            strSQL = "Select ItmCol.pRowID, ItmCol.ItemID, ISNULL(ItmCol.ColorID,'') as ColorID, " & _
                "   ISNULL(gdColor.MainDescr,'') as ColorDescr, ISNULL(ItmCol.ColorDisplayName,'') As ColorDisplayName, " & _
                " ISNULL(ItmCol.IntroCode,'') As IntroCode, ISNULL(ItmCol.SizePack,0) As SizePack, 0 As recDirty, 0 as RemoveFlag, 1 As IsSelected " & _
                " From ItemMstColor ItmCol " & _
                " Inner Join GenMst gdColor on gdColor.pGenRowID = ItmCol.ColorID " & _
                " Where ItmCol.ItemID = '" & strpRowID & "' " & _
                " Order by ColorDisplayName, ColorDescr, pRowID "
            ds = CommonFxn.GetData(strSQL)
            dtColorMatrix = ds.Tables(0)
        End Sub
        Public Sub DisplayColorMatrix()
            If IsColor < 1 Or dtHdr.Rows(0).Item("pRowID") = "" Or IsNothing(dtColorMatrix) Then Exit Sub
            Dim intExShowNoShow As FrontCommon.FormContentShow

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "ItemColorMatrix")
            '================= Color Table ============================================
            Response.Write("<table name='exHdrItemColorMatrix' id='exHdrItemColorMatrix' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='720' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "ItemColorMatrix" & Chr(34) & ", true)' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgItemColorMatrix' id='exImgItemColorMatrix' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='2' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id ='ColorMatrix' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "ItemColorMatrix" & Chr(34) & ", true)'>Color Matrix")
            If dtColorMatrix.Rows.Count > 0 Then Response.Write(" [" & Format(dtColorMatrix.Rows.Count, "##,##0") & "]")
            Response.Write("</a></td>")
            Response.Write("<td nowrap align='right' valign='middle' class='BorderTopSilver'>")
            Response.Write("<div name='exItemColorMatrix' id='exItemColorMatrix' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            If intMode <> 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='CallSubmit()'/>")
            Response.Write("<input type='button' name='btnColorMatrix_AddRow' id='btnColorMatrix_AddRow' onclick='ColorMatrix_HelpSelected()' style='width:0px;height:0px;visibility:hidden' />")
            Response.Write("<input type='hidden' name='hdColorMatrix_AddRowDs' id='hdColorMatrix_AddRowDs' />")
            Response.Write("<input type='hidden' name='hdColorMatrix_AddRowID' id='hdColorMatrix_AddRowID' />")
            Response.Write("<input type='hidden' name='hdColorMatrix_Save' id='hdColorMatrix_Save' />")
            If intMode <> 0 Then
                Response.Write("<input type='button'  id='btnAddColorToMatrix' name='btnAddColorToMatrix' value='Add' onclick='ColorMatrix_AddColorMatrix()' class='InputButton AncHomePage' />")
            End If
            Response.Write("</div><div name='exItemColorMatrixNot' id='exItemColorMatrixNot' style='display: " & IIf(Not intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("&nbsp;</div></td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "ItemColorMatrix" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr name='exItemColorMatrix' id='exItemColorMatrix' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver  silver'>")
            Response.Write("<table name='ColorMatrix_Table' ID='ColorMatrix_Table' width='100%' cellpadding='2' cellspacing='0' border='0' bordercolor='silver'></table>")
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '================= End - Color Matrix Table ======================================
        End Sub
        Protected Function BuildClientSideScript_ColorMatrix() As String
            If IsColor < 1 Or dtHdr.Rows(0).Item("pRowID") = "" Or IsNothing(dtColorMatrix) Then Return ""

            Dim iLoop, iSizePack, iSelected As Integer
            Dim strSomeScript, strPRowID, strColorDisplayDescr, strColorID, strColorDescr, strIntroCode As String

            strSomeScript = ""
            '' ---------- Initialize Grid ------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ColorMatrixJS", "Scripts/ColorMatrix.js")
            strSomeScript &= "ColorMatrix_setVars(" & intMode & "," & CommonFxn.User.ScreenType & ", " & IsColor & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            For iLoop = 0 To dtColorMatrix.Rows.Count - 1
                strPRowID = Trim(dtColorMatrix.Rows(iLoop).Item("pRowID"))

                strColorDisplayDescr = Trim(dtColorMatrix.Rows(iLoop).Item("ColorDisplayName"))
                If Trim(strColorDisplayDescr) = "" Then strColorDisplayDescr = Trim(dtColorMatrix.Rows(iLoop).Item("ColorDescr"))

                strColorID = Trim(dtColorMatrix.Rows(iLoop).Item("ColorID"))
                strColorDescr = Replace(Trim(dtColorMatrix.Rows(iLoop).Item("ColorDescr")), "'", "&#39;")
                strColorDisplayDescr = Replace(strColorDisplayDescr, "'", "&#39;")
                strIntroCode = FrontObject.FixJSText(Trim(dtColorMatrix.Rows(iLoop).Item("IntroCode")))
                iSizePack = Format(Val(dtColorMatrix.Rows(iLoop).Item("SizePack")), "0")
                iSelected = Format(Val(dtColorMatrix.Rows(iLoop).Item("IsSelected")), "0")

                strSomeScript &= "ColorMatrix_addItem('" & strPRowID & "','" & strColorID & "','" & strColorDescr & "','" & strColorDisplayDescr & "','" & strIntroCode & "'," & iSizePack & "," & iSelected & ");" & vbNewLine
                'hdStyleColorList.Value &= IIf(Trim(hdStyleColorList.Value) = "", "", "|") & strColorID & "~" & strColorDescr
            Next
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "ColorMatrix_SetIndex(ColorMatrix_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function
        Private Function SaveColorMatrix() As Boolean
            If IsColor < 1 Or dtHdr.Rows(0).Item("pRowID") = "" Or IsNothing(dtColorMatrix) Then Return True

            Dim i As Integer
            Dim strQry, strNewID As String

            For i = 0 To dtColorMatrix.Rows.Count - 1
                If dtColorMatrix.Rows(i).Item("recDirty") = 1 Or intMode = 1 Then
                    If dtColorMatrix.Rows(i).Item("pRowID") = "" Or intMode = 1 Then
                        If Trim(dtColorMatrix.Rows(i).Item("ColorID")) <> "" Then
                            strNewID = CommonFxn.GenerateNewID("ItemMstColor")
                            strQry = "Insert into ItemMstColor (pRowID, LocID, ItemID, ColorID, ColorDisplayName, " & _
                                " IntroCode, SizePack, recEnable, recDirty, recUser ) " & _
                                " Values( '" & Trim(strNewID) & "', '" & Trim(CommonFxn.ApplicationValues.Item("Location")) & "', " & _
                                " '" & Trim(strpRowID) & "', '" & Trim(dtColorMatrix.Rows(i).Item("ColorID")) & "', " & _
                                " " & IIf(Trim(dtColorMatrix.Rows(i).Item("ColorDisplayName")) = "" Or Trim(dtColorMatrix.Rows(i).Item("ColorDisplayName")) = Trim(dtColorMatrix.Rows(i).Item("ColorDescr")), "Null", "'" & Replace(Trim(dtColorMatrix.Rows(i).Item("ColorDisplayName")), "'", "''") & "'") & ", " & _
                                " '" & Replace(dtColorMatrix.Rows(i).Item("IntroCode"), "'", "''") & "', " & _
                                " " & Val(dtColorMatrix.Rows(i).Item("SizePack")) & ", " & _
                                " 1, 1, '" & CommonFxn.User.ID & "') "
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                CommonFxn.ExecuteQuery("Rollback Tran")
                                ErrorCode2Msg("Could not insert the Item Color")
                                Return False
                            End If
                        End If
                    Else
                        If dtColorMatrix.Rows(i).Item("IsSelected") = 1 And Trim(dtColorMatrix.Rows(i).Item("ColorID")) <> "" Then
                            strQry = " Update ItemMstColor Set" & _
                                " ColorDisplayName = " & IIf(Trim(dtColorMatrix.Rows(i).Item("ColorDisplayName")) = "" Or Trim(dtColorMatrix.Rows(i).Item("ColorDisplayName")) = Trim(dtColorMatrix.Rows(i).Item("ColorDescr")), "Null", "'" & Replace(Trim(dtColorMatrix.Rows(i).Item("ColorDisplayName")), "'", "''") & "'") & ", " & _
                                " IntroCode = '" & Replace(dtColorMatrix.Rows(i).Item("IntroCode"), "'", "''") & "', " & _
                                " SizePack = " & Val(dtColorMatrix.Rows(i).Item("SizePack")) & ", " & _
                                " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                                " Where ItemID = '" & Trim(strpRowID) & "' AND ColorID = '" & Trim(dtColorMatrix.Rows(i).Item("ColorID")) & "' "
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                CommonFxn.ExecuteQuery("Rollback Tran")
                                ErrorCode2Msg("Could not Update the Item Color")
                                Return False
                            End If
                        Else
                            strQry = " DELETE ItemMstColor " & _
                                " Where ItemID = '" & Trim(strpRowID) & "' AND ColorID = '" & Trim(dtColorMatrix.Rows(i).Item("ColorID")) & "' "
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                CommonFxn.ExecuteQuery("Rollback Tran")
                                ErrorCode2Msg("Could not Delete the Item Color")
                                Return False
                            End If
                        End If
                    End If
                End If
            Next
            Return True
        End Function
        Private Function GetColorMatrix() As Boolean
            If IsColor < 1 Or dtHdr.Rows(0).Item("pRowID") = "" Or IsNothing(dtColorMatrix) Then Return False

            Dim strTemp, arrTemp(), arrval() As String
            Dim dr(), Ndr As DataRow
            Dim i As Integer

            'Updating the DataTable
            strTemp = Trim(Request("hdColorMatrix_Save"))
            If Trim(strTemp) = "" Then Return False

            arrTemp = Split(strTemp, "~")

            For i = 0 To arrTemp.Length - 1
                arrval = Split(arrTemp(i), "|")
                If arrval.Length < 7 Then ReDim Preserve arrval(6)
                If Trim(arrval(1)) <> "" Then
                    dr = dtColorMatrix.Select("ColorID = '" & Trim(arrval(1)) & "'")
                    If dr.Length = 0 Then
                        Ndr = dtColorMatrix.NewRow()
                        Ndr("pRowID") = ""
                        Ndr("ColorID") = Trim(arrval(1))
                        Ndr("ColorDescr") = Trim(arrval(2))
                        Ndr("ColorDisplayName") = Trim(arrval(3))
                        Ndr("IntroCode") = Trim(arrval(4))
                        Ndr("SizePack") = Val(arrval(5))
                        Ndr("IsSelected") = Val(arrval(6))
                        Ndr("recDirty") = 1
                        dtColorMatrix.Rows.Add(Ndr)
                        GetColorMatrix = True
                    Else
                        If Trim(dr(0).Item("ColorDisplayName")) <> Trim(arrval(3)) _
                                Or Trim(dr(0).Item("IntroCode")) <> Trim(arrval(4)) _
                                Or Val(dr(0).Item("SizePack")) <> Val(arrval(5)) _
                                Or Val(dr(0).Item("IsSelected")) <> Val(arrval(6)) Then

                            dr(0)("ColorDisplayName") = Trim(arrval(3))
                            dr(0)("IntroCode") = Trim(arrval(4))
                            dr(0)("SizePack") = Val(arrval(5))
                            dr(0)("IsSelected") = Val(arrval(6))
                            dr(0)("recDirty") = 1
                            GetColorMatrix = True
                        End If
                    End If
                End If
            Next
        End Function
#End Region

#Region " Size Pack Matrix "
        Private Sub LoadSizePackMatrix()
            If IsSize < 1 Or IsColor < 1 Or dtHdr.Rows(0).Item("pRowID") = "" Then Exit Sub
            Dim strSQL As String

            strSQL = " Select SzPk.pRowID, SzPk.ItemID, SzPk.IntroCode, SzPk.MasterBarCode, " & _
                "   SzPk.IsStandard, SzPk.GrossWeight, SzPk.NetWeight, SzPk.Width, SzPk.Length, SzPk.Height, " & _
                "   Quantity = ISNULL((SELECT SUM(ISNULL(Quantity,0)) FROM ItemMstSizePackDetails SzPkDtl WHERE SzPkDtl.ItemSizePackID = SzPk.pRowID),0), " & _
                "   0 As recDirty, 0 as RemoveFlag  " & _
                " FROM ItemMstSizePack SzPk " & _
                " Where ItemID = '" & strpRowID & "' " & _
                " Order by IntroCode, pRowID "
            ds = CommonFxn.GetData(strSQL)
            dtSizePackMatrix = ds.Tables(0)
        End Sub
        Public Sub DisplaySizePackMatrix()
            If IsSize < 1 Or IsColor < 1 Or dtHdr.Rows(0).Item("pRowID") = "" Or IsNothing(dtSizePackMatrix) Then Exit Sub

            Dim intExShowNoShow As FrontCommon.FormContentShow

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "ItemSizeMatrix")
            '================= Size Pack Outer Table Table ============================================
            Response.Write("<table name='exHdrItemSizeMatrix' id='exHdrItemSizeMatrix' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='780' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "ItemSizeMatrix" & Chr(34) & ", true)' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgItemSizeMatrix' id='exImgItemSizeMatrix' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='2' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id ='SizeMatrix' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "ItemSizeMatrix" & Chr(34) & ", true)'>Size Pack Matrix")
            If dtSizePackMatrix.Rows.Count > 0 Then Response.Write(" [" & Format(dtSizePackMatrix.Rows.Count, "##,##0") & "]")
            Response.Write("</a></td>")
            Response.Write("<td nowrap align='right' valign='middle' class='BorderTopSilver'>")
            Response.Write("<div name='exItemSizeMatrix' id='exItemSizeMatrix' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            If intMode <> 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='CallSubmit()'/>")
            If intMode <> 0 Then
                Response.Write("<input type='button' id='btnSizePackMatrixAdd' name='btnSizePackMatrixAdd' value='Add' onclick='OpenSizePackEntry(" & Chr(34) & Chr(34) & ")' class='InputButton AncHomePage' />")
            End If
            Response.Write("</div><div name='exItemSizeMatrixNot' id='exItemSizeMatrixNot' style='display: " & IIf(Not intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("&nbsp;</div></td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "ItemSizeMatrix" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")
            '================================================================================

            '================= Size Pack Detail Table =======================================
            Response.Write("<tr name='exItemSizeMatrix' id='exItemSizeMatrix' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderTopSilver BorderRightSilver silver'>")
            Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")
            DisplaySizePackMatrixDetails()
            Response.Write("</table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            '================================================================================

            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub
        Public Sub DisplaySizePackMatrixDetails()
            Dim intLoop As Integer
            Dim strValue, strAnchorString As String

            '================= Print Column Heading =========================================
            Response.Write("<tr height='24'>")
            Response.Write("<td width='20%' colspan='2' nowrap align='center' valign='middle' class='silver BorderRightWhite BorderTop Bold XXSmall'>Size Pack<br />Code</td>")
            Response.Write("<td width='30%' align='center' valign='middle' class='silver BorderRightWhite BorderTop Bold XXSmall'>Master<br />Bar Code</td>")
            Response.Write("<td width='10%' align='center' valign='middle' class='silver BorderRightWhite BorderTop Bold XXSmall'>Is Standard</td>")
            Response.Write("<td width='10%' align='center' valign='middle' class='silver BorderRightWhite BorderTop Bold XXSmall'>Gross<br />Weight</td>")
            Response.Write("<td width='10%' align='center' valign='middle' class='silver BorderRightWhite BorderTop Bold XXSmall'>Net<br />Weight</td>")
            Response.Write("<td width='10%' align='center' valign='middle' class='silver BorderRightWhite BorderTop Bold XXSmall'>Dimension</td>")
            Response.Write("<td width='10%' align='center' valign='middle' class='silver BorderTop Bold XXSmall'>Master<br />Total<br />Quantity</td>")
            Response.Write("</tr>")
            '================================================================================

            '================= Size Pack Detail Table =======================================
            For intLoop = 0 To dtSizePackMatrix.Rows.Count - 1
                strAnchorString = "javascript:OpenSizePackEntry(" & Chr(34) & dtSizePackMatrix.Rows(intLoop).Item("pRowID") & Chr(34) & ")"

                Response.Write("<tr height='24' class='white'>")

                ' Sr No.
                Response.Write("<td class='BorderRight BorderTop' align='right' valign='top'>")
                Response.Write("<a class='AncHomePage' href='" & strAnchorString & "'>")
                Response.Write(Format(intLoop + 1, "0"))
                Response.Write("</a>&nbsp;</td>")

                ' Size Pack Ref
                strValue = Trim(dtSizePackMatrix.Rows(intLoop).Item("IntroCode"))
                If Trim(strValue) = "" Then strValue = "Size Pack " & (intLoop + 1)
                Response.Write("<td class='BorderRight BorderTop' align='left' valign='top'>")
                Response.Write("<a class='AncHomePage' href='" & strAnchorString & "'>")
                Response.Write(strValue)
                Response.Write("</a>&nbsp;</td>")

                ' Master Bar Code
                Response.Write("<td class='BorderRight BorderTop' align='left' valign='top'>")
                Response.Write("<a class='AncHomePage' href='" & strAnchorString & "'>")
                Response.Write(Trim(dtSizePackMatrix.Rows(intLoop).Item("MasterBarCode")))
                Response.Write("</a>&nbsp;</td>")

                ' Is Standard
                Response.Write("<td class='BorderRight BorderTop' align='center' valign='top'>")
                If Val(dtSizePackMatrix.Rows(intLoop).Item("IsStandard")) > 0 Then
                    Response.Write("<img alt='Standard' src='" & FrontObject.GetIcon(FrontCommon.IconInfoTypeEnum.AcceptIcon) & "' />")
                Else : Response.Write("&nbsp;")
                End If
                Response.Write("</td>")

                ' Gross Weight
                strValue = ""
                If Val(dtSizePackMatrix.Rows(intLoop).Item("GrossWeight")) > 0 Then strValue = Format(Val(dtSizePackMatrix.Rows(intLoop).Item("GrossWeight")), "##,##0.####")
                Response.Write("<td class='BorderRight BorderTop' align='right' valign='top'>")
                Response.Write("<a class='AncHomePage' href='" & strAnchorString & "'>")
                Response.Write(strValue & "</a>&nbsp;</td>")

                ' Net Weight
                strValue = ""
                If Val(dtSizePackMatrix.Rows(intLoop).Item("NetWeight")) > 0 Then strValue = Format(Val(dtSizePackMatrix.Rows(intLoop).Item("NetWeight")), "##,##0.####")
                Response.Write("<td class='BorderRight BorderTop' align='right' valign='top'>")
                Response.Write("<a class='AncHomePage' href='" & strAnchorString & "'>")
                Response.Write(strValue & "</a>&nbsp;</td>")

                ' Dimension
                strValue = ""
                If Val(dtSizePackMatrix.Rows(intLoop).Item("Width")) > 0 Then strValue &= IIf(Trim(strValue) = "", "", "x") & Format(Val(dtSizePackMatrix.Rows(intLoop).Item("Width")), "0.##")
                If Val(dtSizePackMatrix.Rows(intLoop).Item("Length")) > 0 Then strValue &= IIf(Trim(strValue) = "", "", "x") & Format(Val(dtSizePackMatrix.Rows(intLoop).Item("Length")), "0.##")
                If Val(dtSizePackMatrix.Rows(intLoop).Item("Height")) > 0 Then strValue &= IIf(Trim(strValue) = "", "", "x") & Format(Val(dtSizePackMatrix.Rows(intLoop).Item("Height")), "0.##")
                Response.Write("<td class='BorderRight BorderTop' align='center' valign='top'>")
                Response.Write("<a class='AncHomePage' href='" & strAnchorString & "'>")
                Response.Write(strValue & "</a>&nbsp;</td>")

                ' Quantity
                strValue = ""
                If Val(dtSizePackMatrix.Rows(intLoop).Item("Quantity")) > 0 Then strValue = Format(Val(dtSizePackMatrix.Rows(intLoop).Item("Quantity")), "##,##0")
                Response.Write("<td class='BorderRight BorderTop' align='right' valign='top'>")
                Response.Write("<a class='AncHomePage' href='" & strAnchorString & "'>")
                Response.Write(strValue & "</a>&nbsp;</td>")

                Response.Write("</tr>")

            Next
            '================================================================================
        End Sub
        Public Function CopySizePackDetails() As Boolean
            Dim iLoop, jLoop As Integer
            Dim strQry, strNewSzPckHdrID, strNewSzPckDtlID As String
            Dim dtSizePackHdr, dtSizePackDtl As DataTable

            ' -------- Load Size Pack Header -----------------------------------
            strQry = " Select pRowID, IntroCode, MasterBarCode, IsStandard, GrossWeight, NetWeight, Width, Length, Height " & _
                " From ItemMstSizePack " & _
                " Where ItemID = '" & Trim(strSrcRowID) & "' "
            ds = CommonFxn.GetData(strQry)
            dtSizePackHdr = ds.Tables(0)
            '------------------------------------------------------------------

            '========= Insert Size Pack Header ====================================================
            For iLoop = 0 To dtSizePackHdr.Rows.Count - 1
                ' -------- Insert Size Pack Header --------------------------------
                strNewSzPckHdrID = CommonFxn.GenerateNewID("ItemMstSizePack")
                strQry = "Insert Into ItemMstSizePack ( pRowID, LocID, ItemID, IntroCode, MasterBarCode, " & _
                    " IsStandard, GrossWeight, NetWeight, Width, Length, Height, recAddUser, recUser) " & _
                    " values ( '" & strNewSzPckHdrID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', '" & Trim(strpRowID) & "', " & _
                    " '" & Replace(Trim(dtSizePackHdr.Rows(iLoop).Item("IntroCode")), "'", "''") & "', " & _
                    " '" & Replace(Trim(dtSizePackHdr.Rows(iLoop).Item("MasterBarCode")), "'", "''") & "', " & _
                    " " & Val(dtSizePackHdr.Rows(iLoop).Item("IsStandard")) & ",  " & _
                    " " & Val(dtSizePackHdr.Rows(iLoop).Item("GrossWeight")) & ",  " & _
                    " " & Val(dtSizePackHdr.Rows(iLoop).Item("NetWeight")) & ",  " & _
                    " " & Val(dtSizePackHdr.Rows(iLoop).Item("Width")) & ",  " & _
                    " " & Val(dtSizePackHdr.Rows(iLoop).Item("Length")) & ",  " & _
                    " " & Val(dtSizePackHdr.Rows(iLoop).Item("Height")) & ",  " & _
                    " '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
                If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                '------------------------------------------------------------------

                ' -------- Load Size Pack Detail ----------------------------------
                strQry = " Select ISNULL(ColorID,'') As ColorID, ISNULL(SizeID,'') As SizeID, IntroCode, SKUBarCode, Quantity " & _
                    " From ItemMstSizePackDetails " & _
                    " Where ItemID = '" & Trim(strSrcRowID) & "' AND ItemSizePackID = '" & Trim(dtSizePackHdr.Rows(iLoop).Item("pRowID")) & "' "
                ds = CommonFxn.GetData(strQry)
                dtSizePackDtl = ds.Tables(0)
                '------------------------------------------------------------------

                ' -------- Insert Size Pack Detail --------------------------------
                For jLoop = 0 To dtSizePackDtl.Rows.Count - 1
                    strNewSzPckDtlID = CommonFxn.GenerateNewID("ItemMstSizePackDetails")
                    strQry = "Insert into ItemMstSizePackDetails (pRowID, LocID, ItemID, ItemSizePackID, ColorID, SizeID, " & _
                        " IntroCode, SKUBarCode, Quantity, recEnable, recDirty, recAddUser, recUser ) " & _
                        " Values( '" & Trim(strNewSzPckDtlID) & "', '" & Trim(CommonFxn.ApplicationValues.Item("Location")) & "', " & _
                        " '" & Trim(strpRowID) & "', '" & Trim(strNewSzPckHdrID) & "', " & _
                        " " & IIf(Trim(dtSizePackDtl.Rows(jLoop).Item("ColorID")) = "", "Null", "'" & Trim(dtSizePackDtl.Rows(jLoop).Item("ColorID")) & "'") & ", " & _
                        " " & IIf(Trim(dtSizePackDtl.Rows(jLoop).Item("SizeID")) = "", "Null", "'" & Trim(dtSizePackDtl.Rows(jLoop).Item("SizeID")) & "'") & ", " & _
                        " '" & Replace(dtSizePackDtl.Rows(jLoop).Item("IntroCode"), "'", "''") & "', " & _
                        " '" & Replace(dtSizePackDtl.Rows(jLoop).Item("SKUBarCode"), "'", "''") & "', " & _
                        " " & Val(dtSizePackDtl.Rows(jLoop).Item("Quantity")) & ", " & _
                        " 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "') "
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                Next
                '------------------------------------------------------------------
            Next
            '======================================================================================
            Return True
        End Function
#End Region

#Region " Item Matrix "

#Region " Load "
        Private Sub LoadItemMatrix()
            If IsSet = 0 Then Exit Sub

            Dim strSQL As String

            ' -------- Get Item Matrix for Set -------------------------
            strSQL = "Select ItmMat.pRowID, It.ItemNo, ItmMat.ItemID, ItmMat.Qty, " & _
               " ISNULL(Gcatg.MainDescr,'') as CatgDescr, ISNULL(GScatg.MainDescr,'') As SubCategory, " & _
               " ISNULL(GProd.MainDescr,'') As Product, ISNULL(gdSz.chrVal3,'') as DefaultSizeID, " & _
               " It.recDirty, 0 as RemoveFlag, 1 as IsSelected " & _
               " From ItemSetMatrix ItmMat " & _
               " Left Join Itemmst it on It.pRowID = ItmMat.ItemID " & _
               " Left join GenMst GProd On GProd.pGenRowID = It.ProdID And GProd.GenID='035' " & _
               " Left join GenMst GScatg On GScatg.pGenRowID = GProd.ChrVal3 And GScatg.GenID='020' " & _
               " Left join GenMst Gcatg On Gcatg.pGenRowID = GScatg.ChrVal1 And Gcatg.GenID='015' " & _
               " Left join GenMst gdSz On gdSz.pGenRowID = It.SizeGroupID And gdSz.GenID='025' " & _
               " Where ItmMat.ItemMstID = '" & strpRowID & "' "
            ' -------- Get Size for the Item(s) ------------------------
            strSQL &= "         " & Chr(253) & "            " & _
                " Select ItemMatrixRowID, ISNULL(SetSizeID,'') As SetSizeID, ItemSizeID " & _
                " From ItemSetSizeMatrix " & _
                " Where SetID = '" & Trim(strpRowID) & "' "
            ' -------- Get Size for the Set ----------------------------
            strSQL &= "         " & Chr(253) & "            " & _
                " Select gdSz.pRowID As SizeID, gdSz.SizeGroupDescr As SizeDescr " & _
                " From ItemMst itm " & _
                " Inner Join GenSizeGroupMst gdSz on gdSz.GenRowID = itm.SizeGroupID " & _
                " Where itm.pRowID = '" & Trim(strpRowID) & "' " & _
                " Order by gdSz.SeqNo "
            ' -------- Get OS Size for the Set -------------------------
            strSQL &= "         " & Chr(253) & "            " & _
                " Select '' As SizeID, 'Size' As SizeDescr "
            ds = CommonFxn.GetData(strSQL)
            dtMatrix = ds.Tables(0)
            dtItemSizes = ds.Tables(1)
            If ds.Tables(2).Rows.Count > 0 Then
                dtSetSizes = ds.Tables(2)
            Else
                dtSetSizes = ds.Tables(3)
            End If

        End Sub
#End Region

#Region " Display "
        Public Sub DisplayItemMatrix()
            If IsSet = 0 Or Trim(strpRowID) = "" Then Exit Sub

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "ItemMatrix")
            '================= ItemMatrix Table ====================================================
            Response.Write("<table name='exHdrItemMatrix' id='exHdrItemMatrix' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "ItemMatrix" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgItemMatrix' id='exImgItemMatrix' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='2' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='ItemMatrix' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "ItemMatrix" & Chr(34) & ")'>")
            Response.Write("Item Matrix")
            If dtMatrix.Rows.Count > 0 Then Response.Write(" [" & Format(dtMatrix.Rows.Count, "##,##0") & "]")
            Response.Write("</a></td>")
            Response.Write("<td nowrap id='exItemMatrix' name='exItemMatrix' align='right' valign='middle' class='BorderTopSilver' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            If intMode <> 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='CallSubmit()'/>")
            Response.Write("<input type='hidden' name='hdItemSetMatrix_Save' id='hdItemSetMatrix_Save' />")

            Response.Write("<input type='text' id='hdItemMarixItemDs' name='hdItemMarixItemDs' style='width: 0px; height: 0px' onfocus='ItemSetMatrix_HelpSelected()' />")
            Response.Write("<input type='hidden' id='hdItemMarixItemID' name='hdItemMarixItemID' />")
            If intMode <> 0 Then
                Response.Write("<input type='button' value='Add' class='InputTopButton AncHomePage' style='width: 60px;height: 20px' name='btnItemSetMatrix_AddMatrix' id='btnItemSetMatrix_AddMatrix' onclick='ItemSetMatrix_OpenHelp()' />")
            End If
            Response.Write("&nbsp;</td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "ItemMatrix" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr id='exItemMatrix' name='exItemMatrix' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderRightSilver silver'>")
            Response.Write("<table name='ItemSetMatrix_Table' id='ItemSetMatrix_Table' width='100%'  font='Arial' cellpadding='2' cellspacing='0' border='0' bordercolor='silver'></table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '================= End - ItemMatrix Table ==============================================
        End Sub
        Protected Function BuildClientSideScript_ItemSetMatrix() As String
            If IsSet = 0 Or Trim(strpRowID) = "" Then Return ""

            Dim intRowLoop, intColLoop As Integer
            Dim strSomeScript, strSizeString, strSizeComboString As String
            Dim drSz() As DataRow

            strSomeScript = ""

            intRowLoop = 0 : intColLoop = 0
            '' ---------- Initialize Grid And Put Heading --------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ItemSetMatrixJS", "Scripts/ItemSetMatrix.js")
            strSomeScript &= FrontObject.JSComboArrayX(dtSetSizes, "SetSizes", False, "")
            strSomeScript &= "ItemSetMatrix_setVars(" & intMode & ", " & CommonFxn.User.ScreenType & ", " _
                & " '" & Trim(strOptionID) & "', '" & Trim(strpRowID) & "', " _
                & " " & dtSetSizes.Rows.Count & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            For intRowLoop = 0 To dtMatrix.Rows.Count - 1

                strSizeComboString = FrontObject.GetSizesForAnItem(dtMatrix.Rows(intRowLoop).Item("ItemID"))

                strSizeString = ""
                For intColLoop = 0 To dtSetSizes.Rows.Count - 1
                    drSz = dtItemSizes.Select("ItemMatrixRowID = '" & Trim(dtMatrix.Rows(intRowLoop).Item("pRowID")) & "' " & _
                        " And SetSizeID = '" & Trim(dtSetSizes.Rows(intColLoop).Item("SizeID")) & "'")
                    If drSz.Length > 0 Then
                        strSizeString &= "|" & Trim(drSz(0).Item("ItemSizeID"))
                    ElseIf InStr(strSizeComboString, "~" & Trim(dtSetSizes.Rows(intColLoop).Item("SizeID"))) > 0 Then
                        strSizeString &= "|" & Trim(dtSetSizes.Rows(intColLoop).Item("SizeID"))
                    ElseIf InStr(strSizeComboString, "~" & Trim(dtMatrix.Rows(intRowLoop).Item("DefaultSizeID"))) > 0 Then
                        strSizeString &= "|" & Trim(dtMatrix.Rows(intRowLoop).Item("DefaultSizeID"))
                    Else
                        strSizeString &= "|"
                    End If
                Next

                strSomeScript &= "ItemSetMatrix_addItem('" & Trim(dtMatrix.Rows(intRowLoop).Item("pRowID")) & "'," _
                    & "'" & FrontObject.removeZeros(dtMatrix.Rows(intRowLoop).Item("ItemNo"), 2) & "'," _
                    & "'" & Replace(dtMatrix.Rows(intRowLoop).Item("CatgDescr"), "'", "&#39;") & "'," _
                    & "'" & Replace(dtMatrix.Rows(intRowLoop).Item("SubCategory"), "'", "&#39;") & "'," _
                    & "'" & Replace(dtMatrix.Rows(intRowLoop).Item("Product"), "'", "&#39;") & "'," _
                    & "" & Format(dtMatrix.Rows(intRowLoop).Item("Qty"), "0") & "," _
                    & "'" & Trim(strSizeString) & "', " & dtMatrix.Rows(intRowLoop).Item("IsSelected") & "," _
                    & "'" & dtMatrix.Rows(intRowLoop).Item("ItemID") & "'," _
                    & "'" & Replace(strSizeComboString, "'", "&#39;") & "');" & vbNewLine

            Next
            ' ===== End - Put Details =================================================================================

            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "ItemSetMatrix_SetIndex(ItemSetMatrix_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function
        Public Sub DisplayItemMatrixHTC()
            Dim intRowLoop, intColLoop As Integer
            Dim strValueID, strValueDescr, strSizeString, strSizeComboString, strRowString As String
            Dim drSz() As DataRow

            If IsSet = 0 Or Trim(strpRowID) = "" Then Exit Sub

            ' ===== Put Heading =======================================================================================
            strValueDescr = "&nbsp;|Item No.|Category|Sub Category|Product|Quantity"
            For intColLoop = 0 To dtSetSizes.Rows.Count - 1
                strValueDescr &= "|" & Trim(dtSetSizes.Rows(intColLoop).Item("SizeDescr")) _
                    & "<input type=hidden name=hdSetSizeID" & intColLoop & " id=hdSetSizeID" & intColLoop & " value=" & Trim(dtSetSizes.Rows(intColLoop).Item("SizeID")) & ">"
            Next
            strValueDescr &= "|Remove"
            Response.Write("tblItemMatrix.heading = '" & strValueDescr & "';" & vbNewLine)
            ' ===== End - Put Heading =================================================================================

            ' ===== Put Details =======================================================================================
            For intRowLoop = 0 To dtMatrix.Rows.Count - 1

                strSizeComboString = FrontObject.GetSizesForAnItem(dtMatrix.Rows(intRowLoop).Item("ItemID"))

                strSizeString = ""
                For intColLoop = 0 To dtSetSizes.Rows.Count - 1
                    drSz = dtItemSizes.Select("ItemMatrixRowID = '" & Trim(dtMatrix.Rows(intRowLoop).Item("pRowID")) & "' " & _
                        " And SetSizeID = '" & Trim(dtSetSizes.Rows(intColLoop).Item("SizeID")) & "'")
                    If drSz.Length > 0 Then
                        strSizeString &= "|" & Trim(drSz(0).Item("ItemSizeID"))
                    ElseIf InStr(strSizeComboString, "~" & Trim(dtSetSizes.Rows(intColLoop).Item("SizeID"))) > 0 Then
                        strSizeString &= "|" & Trim(dtSetSizes.Rows(intColLoop).Item("SizeID"))
                    ElseIf InStr(strSizeComboString, "~" & Trim(dtMatrix.Rows(intRowLoop).Item("DefaultSizeID"))) > 0 Then
                        strSizeString &= "|" & Trim(dtMatrix.Rows(intRowLoop).Item("DefaultSizeID"))
                    Else
                        strSizeString &= "|"
                    End If
                Next

                strValueDescr = "|" & FrontObject.removeZeros(dtMatrix.Rows(intRowLoop).Item("ItemNo"), 2) _
                    & "|" & Replace(dtMatrix.Rows(intRowLoop).Item("CatgDescr"), "'", "&#39;") _
                    & "|" & Replace(dtMatrix.Rows(intRowLoop).Item("SubCategory"), "'", "&#39;") _
                    & "|" & Replace(dtMatrix.Rows(intRowLoop).Item("Product"), "'", "&#39;") _
                    & "|" & Format(dtMatrix.Rows(intRowLoop).Item("Qty"), 0) _
                    & strSizeString _
                    & "|" & dtMatrix.Rows(intRowLoop).Item("RemoveFlag")
                strValueID = IIf(Trim(dtMatrix.Rows(intRowLoop).Item("pRowID")) = "", "New " & intRowLoop, Trim(dtMatrix.Rows(intRowLoop).Item("pRowID")))

                strRowString = "'" & strValueDescr & "', " _
                    & "'" & dtMatrix.Rows(intRowLoop).Item("ItemID") & "',  " _
                    & "'" & strValueID & "',  " _
                    & "" & intMode & ",  " _
                    & "" & dtSetSizes.Rows.Count & ",  " _
                    & "'" & Replace(Replace(strSizeComboString, "|", "#%$"), "'", "&#39;") & "'"
                Response.Write("tblItemMatrix.addItem(" & strRowString & ");" & vbNewLine)
            Next
            ' ===== End - Put Details =================================================================================

            Response.Write("if(tblItemMatrix.records>0) tblItemMatrix.listIndex = 1;" & vbNewLine)
        End Sub
#End Region

#Region " Save "
        Private Function SaveItemMatix() As Boolean
            Dim i As Integer
            Dim Qry, strNewDtlRowID, strOldDtlRowID As String

            For i = 0 To dtMatrix.Rows.Count - 1
                Qry = "Select pRowID From ItemSetMatrix " & _
                    " Where pRowID = '" & Trim(dtMatrix.Rows(i).Item("pRowID")) & "' " & _
                    "       And ItemMstID = '" & Trim(strpRowID) & "' "
                ds = CommonFxn.GetData(Qry)

                If ds.Tables(0).Rows.Count < 1 Then      ' Insert
                    If dtMatrix.Rows(i).Item("Qty") > 0 And dtMatrix.Rows(i).Item("IsSelected") > 0 Then
                        strNewDtlRowID = CommonFxn.GenerateNewID("ItemSetMatrix")
                        Qry = " Insert into ItemSetMatrix (pRowID, LocID, ItemMstID, " & _
                            " ItemID, Qty, recDirty, recEnable, recUser) " & _
                            " Values ('" & strNewDtlRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & strpRowID & "', '" & Trim(dtMatrix.Rows(i).Item("ItemID")) & "', " & _
                            " " & dtMatrix.Rows(i).Item("Qty") & ", " & _
                            " 1, 1, '" & CommonFxn.User.ID & "')"
                        If CommonFxn.ExecuteQuery(Qry) < 0 Then Return False
                        If Not SaveItemMatixSizes(Trim(dtMatrix.Rows(i).Item("pRowID")), strNewDtlRowID) Then Return False
                    End If
                Else
                    strOldDtlRowID = ds.Tables(0).Rows(0).Item(0)
                    If dtMatrix.Rows(i).Item("Qty") > 0 And dtMatrix.Rows(i).Item("IsSelected") > 0 Then    ' Update
                        Qry = " Update ItemSetMatrix Set Qty = " & dtMatrix.Rows(i).Item("Qty") & ", " & _
                            " recDirty=1, recDate=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " Where pRowID = '" & strOldDtlRowID & "' And ItemMstID = '" & strpRowID & "' "
                        If CommonFxn.ExecuteQuery(Qry) < 0 Then Return False
                        If Not SaveItemMatixSizes(strOldDtlRowID, strOldDtlRowID) Then Return False
                    Else                                                                                    ' Delete
                        Qry = " Delete ItemSetSizeMatrix " & _
                            " Where ItemMatrixRowID = '" & strOldDtlRowID & "' and SetID = '" & strpRowID & "' "
                        If CommonFxn.ExecuteQuery(Qry) < 0 Then Return False
                        Qry = " Delete ItemSetMatrix " & _
                            " Where pRowID = '" & strOldDtlRowID & "' and ItemMstID = '" & strpRowID & "' "
                        If CommonFxn.ExecuteQuery(Qry, ) < 0 Then Return False
                    End If
                End If
            Next
            Return True
        End Function
        Private Function SaveItemMatixSizes(ByVal strItemMatrixRowID As String, ByVal strNewItemMatrixRowID As String) As Boolean
            Dim intColLoop As Integer
            Dim Qry, strNewSzRowID, strOldSzRowID, strItemSizeID As String
            Dim drSize() As DataRow

            If Trim(strItemMatrixRowID) = "" Then Return False
            For intColLoop = 0 To dtSetSizes.Rows.Count - 1
                drSize = dtItemSizes.Select("ItemMatrixRowID = '" & Trim(strItemMatrixRowID) & "' " & _
                    " And SetSizeID = '" & Trim(dtSetSizes.Rows(intColLoop).Item("SizeID")) & "'")
                If drSize.Length > 0 Then
                    strItemSizeID = drSize(0).Item("ItemSizeID")
                Else
                    strItemSizeID = ""
                End If

                Qry = "Select pRowID From ItemSetSizeMatrix " & _
                    " Where SetID = '" & Trim(strpRowID) & "' " & _
                    "       And ItemMatrixRowID = '" & Trim(strNewItemMatrixRowID) & "' " & _
                    "       And SetSizeID " & IIf(Trim(dtSetSizes.Rows(intColLoop).Item("SizeID")) = "", "is null", " = '" & Trim(dtSetSizes.Rows(intColLoop).Item("SizeID")) & "'") & " "
                ds = CommonFxn.GetData(Qry)

                If ds.Tables(0).Rows.Count < 1 Then
                    If Trim(strItemSizeID) <> "" Then
                        strNewSzRowID = CommonFxn.GenerateNewID("ItemSetSizeMatrix")
                        Qry = " Insert into ItemSetSizeMatrix (pRowID, LocID, SetID, " & _
                            " ItemMatrixRowID, SetSizeID, ItemSizeID, recDirty, recEnable, recUser) " & _
                            " Values ('" & strNewSzRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & strpRowID & "', '" & Trim(strNewItemMatrixRowID) & "', " & _
                            " " & IIf(Trim(dtSetSizes.Rows(intColLoop).Item("SizeID")) = "", "Null", "'" & Trim(dtSetSizes.Rows(intColLoop).Item("SizeID")) & "'") & ", " & _
                            " '" & Trim(strItemSizeID) & "', " & _
                            " 1, 1, '" & CommonFxn.User.ID & "')"
                        If CommonFxn.ExecuteQuery(Qry) < 0 Then Return False
                    End If
                Else
                    strOldSzRowID = ds.Tables(0).Rows(0).Item(0)
                    If Trim(strItemSizeID) <> "" Then
                        Qry = " Update ItemSetSizeMatrix set ItemSizeID = '" & Trim(strItemSizeID) & "', " & _
                            " recDirty=1, recDate=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " Where pRowID = '" & strOldSzRowID & "' "
                        If CommonFxn.ExecuteQuery(Qry) < 0 Then Return False
                    Else
                        Qry = " Delete ItemSetSizeMatrix Where pRowID = '" & strOldSzRowID & "' "
                        If CommonFxn.ExecuteQuery(Qry) < 0 Then Return False
                    End If
                End If
            Next
            Return True
        End Function
#End Region

#Region " Get "
        Private Function GetItemMatix() As Boolean
            Dim i As Integer
            Dim dr(), Ndr As DataRow
            Dim strTemp, arrTemp(), arrVal() As String
            Dim blnMatrixDirty As Boolean

            strTemp = Trim(Request("hdItemSetMatrix_Save"))
            If Trim(strTemp) = "" Then Exit Function

            arrTemp = Split(strTemp, "|~!")

            For i = 0 To arrTemp.Length - 1
                arrVal = Split(arrTemp(i), "!~|")
                If arrVal.Length < 8 Then ReDim Preserve arrVal(7)
                If Trim(arrVal(1)) <> "" Then
                    dr = dtMatrix.Select("pRowID = '" & Trim(arrVal(1)) & "'")
                    If dr.Length < 1 Then
                        Ndr = dtMatrix.NewRow()
                        Ndr("ItemID") = Trim(arrVal(0))
                        Ndr("pRowID") = Trim(arrVal(1))
                        Ndr("ItemNo") = Trim(arrVal(2))
                        Ndr("CatgDescr") = Trim(arrVal(3))
                        Ndr("SubCategory") = Trim(arrVal(4))
                        Ndr("Product") = Trim(arrVal(5))
                        Ndr("Qty") = Val(arrVal(6))
                        Ndr("IsSelected") = Val(arrVal(7))
                        Ndr("DefaultSizeID") = ""
                        Ndr("recDirty") = 1
                        dtMatrix.Rows.Add(Ndr)
                        blnMatrixDirty = True
                    Else
                        If dr(0).Item("Qty") <> Val(arrVal(6)) _
                                Or Trim(dr(0).Item("IsSelected")) <> Val(arrVal(7)) Then
                            dr(0).Item("Qty") = Val(arrVal(6))
                            dr(0).Item("IsSelected") = Val(arrVal(7))
                            dr(0).Item("recDirty") = 1
                            blnMatrixDirty = True
                        End If
                    End If
                    If GetItemMatixSizes(Trim(arrVal(1)), i) Then blnMatrixDirty = True
                End If
            Next
            Return blnMatrixDirty
        End Function
        Private Function GetItemMatixSizes(ByVal strItemMatrixRowID As String, ByVal intRow As Integer) As Boolean
            Dim intColLoop As Integer
            Dim strItemSizeID As String
            Dim drSz(), NdrSz As DataRow

            If Trim(strItemMatrixRowID) = "" Then Return False
            For intColLoop = 0 To dtSetSizes.Rows.Count - 1
                strItemSizeID = Trim(Request("hdItemSetMatrix_ItemSizeID_" & intColLoop & "_" & intRow))
                drSz = dtItemSizes.Select("ItemMatrixRowID = '" & Trim(strItemMatrixRowID) & "' " & _
                    " And SetSizeID = '" & Trim(dtSetSizes.Rows(intColLoop).Item("SizeID")) & "'")
                If drSz.Length < 1 Then
                    NdrSz = dtItemSizes.NewRow()
                    NdrSz("ItemMatrixRowID") = Trim(strItemMatrixRowID)
                    NdrSz("SetSizeID") = Trim(dtSetSizes.Rows(intColLoop).Item("SizeID"))
                    NdrSz("ItemSizeID") = strItemSizeID
                    dtItemSizes.Rows.Add(NdrSz)
                    GetItemMatixSizes = True
                Else
                    drSz(0).Item("ItemSizeID") = strItemSizeID
                    GetItemMatixSizes = True
                End If
            Next
        End Function
#End Region

#End Region

#Region " Sourcing Details "
        Public Sub DisplaySourcingDetails()
            Dim strValue As String
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "SourcingDetails")
            '================= Caption Row =========================================================
            Response.Write("<table name='exHdrSourcingDetails' id='exHdrSourcingDetails' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='760px' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='left' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "SourcingDetails" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgSourcingDetails' id='exImgSourcingDetails' />")
            Response.Write("&nbsp;<a id='SourcingDetails' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "SourcingDetails" & Chr(34) & ")'>")
            Response.Write("Sourcing & Manufacturing Details</a>")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='2' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("</td>")
            Response.Write("<td nowrap id='exSourcingDetails' name='exSourcingDetails' align='right' valign='middle' class='BorderTopSilver' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("&nbsp;</td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            If intMode <> 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='CallSubmit()'/>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "SourcingDetails" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")
            '================= END - Caption Row ===================================================

            Response.Write("<tr id='exSourcingDetails' name='exSourcingDetails' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderRightSilver'>")
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%'>")

            '================= Details Row 1 - Vendor, Factory, Washcare ===========================
            Response.Write("<tr>")
            ' ----- Vendor ----------------------------------------------------------
            Response.Write("<td nowrap width='2%' align='left' class='BorderRight BorderTop questext2' valign='middle'>")
            Response.Write("&nbsp;<a class='questions' href='javascript:CallAsso(" & Chr(34) & "ASSONAV" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " & Chr(34) & "02" & Chr(34) & ")'>")
            Response.Write("Supplier</a>&nbsp;")
            Response.Write("<input type='hidden' name='hdVendorID' id='hdVendorID' value='" & dtHdr.Rows(0).Item("VendorID") & "' />")
            Response.Write("</td>")

            Response.Write("<td noWrap width='37%' align='left' valign='middle' class='BorderTop questext2'>")
            Response.Write("<input id='hdVendor' name='hdVendor' type='text' value='" & Replace(dtHdr.Rows(0).Item("Vendor"), "'", "&#39;") & "' " _
                & " onclick='javascript:CallAsso(" & Chr(34) & "ASSOENTRY" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " & Chr(34) & "02" & Chr(34) & ", hdVendorID)' " _
                & " readonly class='InputNoBorder questions' style='width:160px' TabIndex='68' />")
            Response.Write("</td>")
            Response.Write("<td noWrap width='1%' align='left' valign='middle' class='BorderRight BorderTop'>")
            If intMode > 0 Then
                Response.Write("<img style='CURSOR: pointer' onclick='OpenHelp(" & Chr(34) & "960" & Chr(34) & ", " & Chr(34) & "hdVendor" & Chr(34) & ", " & Chr(34) & "hdVendorID" & Chr(34) & ")' alt='Select Vendor' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='78' />")
                Response.Write("<img style='cursor: pointer' onclick=javascript:ResetSelection('hdVendorID','hdVendor') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/undo.gif' name='imgHelp' />")

            Else : Response.Write("&nbsp;")
            End If
            Response.Write("</td>")
            ' -----------------------------------------------------------------------

            ' ----- Factory ---------------------------------------------------------
            Response.Write("<td nowrap width='2%' align='left' class='BorderRight BorderTop questext2' valign='middle'>")
            Response.Write("&nbsp;<a class='questions' href='javascript:CallAsso(" & Chr(34) & "ASSONAV" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " & Chr(34) & "02" & Chr(34) & ")'>")
            Response.Write(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~61") & "</a>&nbsp;")
            Response.Write("<input type='hidden' name='hdVendorID2' id='hdVendorID2' value='" & dtHdr.Rows(0).Item("VendorID2") & "' />")
            Response.Write("</td>")

            Response.Write("<td noWrap width='37%' align='left' valign='middle' class='BorderTop questext2'>")
            Response.Write("<input id='hdVendor2' name='hdVendor2' type='text' value='" & Replace(dtHdr.Rows(0).Item("Vendor2"), "'", "&#39;") & "' " _
                & " onclick='javascript:CallAsso(" & Chr(34) & "ASSOENTRY" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " & Chr(34) & "02" & Chr(34) & ", hdVendorID2)' " _
                & " readonly class='InputNoBorder questions' style='width:160px' TabIndex='68' />")
            Response.Write("</td>")
            Response.Write("<td noWrap width='1%' align='left' valign='middle' class='BorderRight BorderTop'>")
            If intMode > 0 Then
                Response.Write("<img style='CURSOR: pointer' onclick='OpenHelp(" & Chr(34) & "960" & Chr(34) & ", " & Chr(34) & "hdVendor2" & Chr(34) & ", " & Chr(34) & "hdVendorID2" & Chr(34) & ")' alt='Select Vendor Factory' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='78' />")
                Response.Write("<img style='cursor: pointer' onclick=javascript:ResetSelection('hdVendorID2','hdVendor2') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/undo.gif' name='imgHelp' />")

            Else : Response.Write("&nbsp;")
            End If
            Response.Write("</td>")
            ' -----------------------------------------------------------------------

            ' ----- Washcare Instruction Caption ------------------------------------
            Response.Write("<td nowrap width='20%' colspan='4' align='left' valign='middle' class='BorderRight BorderTop questext2 SmallCaps Bold'>&nbsp;Washcare Instructions&nbsp;</td>")
            ' -----------------------------------------------------------------------

            Response.Write("</tr>")
            '================= END - Details Row 1 =================================================

            '================= Details Row 2 - Material, Country, Drying =============================
            Response.Write("<tr>")
            ' ----- Base Material ---------------------------------------------------
            Response.Write("<td nowrap width='2%' align='left' class='BorderRight BorderTop questext2' valign='middle'>")
            Response.Write("&nbsp;<a class='questions' " & IIf(IsSet = 0, "", "style='visibility: hidden'") & " " _
                & " href='javascript:jsCallMasterForm(" & Chr(34) & "MATERIALNAV" & Chr(34) & "," & Chr(34) & "02" & Chr(34) & ")'>")
            Response.Write("Base Material</a>")
            Response.Write("<input type='hidden' name='hdBMatID' id='hdBMatID' value='" & dtHdr.Rows(0).Item("BaseMatID") & "' />")
            Response.Write("<input type='hidden' name='hdTnaTemp' id='hdTnaTemp' value='" & dtHdr.Rows(0).Item("BaseMat") & "' />")
            Response.Write("<input type='hidden' name='hdBMatID2' id='hdBMatID2' value='' />")
            Response.Write("<input type='text' id='hdBMat2' name='hdBMat2' value='' style='width:0px; height: 0px; " & IIf(IsSet = 0, "", "display: none;") & "' onfocus='BaseMaterial_OnHelpSelected()' />")
            Response.Write("</td>")

            Response.Write("<td noWrap width='37%' align='left' valign='middle' class='BorderTop questext2'>")
            Response.Write("<input type='text' id='hdBMat' name='hdBMat' value='" & Replace(dtHdr.Rows(0).Item("BaseMatDescr"), "'", "&#39;") & "' " _
                & " readonly class='InputNoBorder questext2' style='width:160px; " & IIf(IsSet = 0, "", "visibility: hidden;") & "' />")
            Response.Write("</td>")
            Response.Write("<td noWrap width='1%' align='left' valign='middle' class='BorderRight BorderTop'>")
            If intMode <> 0 And IsSet = 0 Then
                strValue = "OpenMaterialHelp('hdBMat2','hdBMatID2','02',GetValueByID('hdTnaTemp'))"
                Response.Write("<img style='CURSOR: pointer' onclick=javascript:" & strValue & " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='125' />")
                Response.Write("<img style='cursor: pointer' onclick=javascript:ResetSelection('hdBMatID','hdBMat') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/undo.gif' name='imgHelp' />")

            Else : Response.Write("&nbsp;")

            End If
            Response.Write("</td>")
            ' -----------------------------------------------------------------------

            ' ----- Country ---------------------------------------------------------
            Response.Write("<td nowrap width='2%' align='left' class='BorderRight BorderTop questext2' valign='middle'>")
            Response.Write("<input type='hidden' id='hdCountryID' name='hdCountryID' value='" & dtHdr.Rows(0).Item("OriginCountryID") & "' />")
            Response.Write("&nbsp;<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "185" & Chr(34) & ")'>")
            Response.Write("Country</a>&nbsp;</td>")

            Response.Write("<td noWrap width='37%' align='left' valign='middle' class='BorderTop questext2'>")
            Response.Write("<input id='hdCountry' name='hdCountry' type='text' maxLength='100' value='" & Replace(dtHdr.Rows(0).Item("OriginCountryDescr"), "'", "&#39;") & "' readonly class='InputNoBorder questext2' style='width:160px' >")
            Response.Write("</td>")
            Response.Write("<td noWrap width='1%' align='left' valign='middle' class='BorderRight BorderTop'>")
            If intMode <> 0 Then
                strValue = "jsOpenHelp('005','hdCountry','hdCountryID','','GenID=\'185\'',-1,1)"
                Response.Write("<img style='cursor: pointer' onclick=javascript:" & strValue & " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='125' />")
                Response.Write("<img style='cursor: pointer' onclick=javascript:ResetSelection('hdCountryID','hdCountry') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/undo.gif' name='imgHelp' />")

            Else : Response.Write("&nbsp;")
            End If
            Response.Write("</td>")
            ' -----------------------------------------------------------------------

            ' ----- Washcare - Drying -----------------------------------------------
            Response.Write("<td noWrap width='1%' align='left' valign='middle' class='BorderTop'>&nbsp;&nbsp;</td>")
            Response.Write("<td noWrap width='1%' align='left' valign='middle' class='BorderRight BorderTop'>")
            Response.Write("<input type='hidden' id='hdWashcareDryingID' name='hdWashcareDryingID' value='" & dtHdr.Rows(0).Item("WashcareDryingID") & "' />")
            Response.Write("&nbsp;<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "083" & Chr(34) & ")'>")
            Response.Write("Drying</a>&nbsp;</td>")
            Response.Write("<td noWrap width='17%' align='left' valign='middle' class='BorderTop questext2'>")
            Response.Write("<input id='hdWashcareDrying' name='hdWashcareDrying' type='text' maxLength='100' value='" & Replace(dtHdr.Rows(0).Item("WashcareDryingDescr"), "'", "&#39;") & "' readonly class='InputNoBorder questext2' style='width:160px' >")
            Response.Write("</td>")
            Response.Write("<td noWrap width='1%' align='left' valign='middle' class='BorderRight BorderTop'>")
            If intMode <> 0 Then
                strValue = "jsOpenHelp('978','hdWashcareDrying','hdWashcareDryingID','','GenID=\'083\'',-1,1)"
                Response.Write("<img style='cursor: pointer' onclick=javascript:" & strValue & " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='125' />")
                Response.Write("<img style='cursor: pointer' onclick=javascript:ResetSelection('hdWashcareDryingID','hdWashcareDrying') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/undo.gif' name='imgHelp' />")

            Else : Response.Write("&nbsp;")
            End If
            Response.Write("</td>")
            ' -----------------------------------------------------------------------

            Response.Write("</tr>")
            '================= END - Details Row 2 =================================================

            '================= Details Row 3 - Production Route, Function, Washing ====================
            Response.Write("<tr>")
            ' ----- Production Route ------------------------------------------------
            Response.Write("<td nowrap width='2%' align='left' class='BorderRight BorderTop questext2' valign='middle'>")
            Response.Write("<input type='hidden' id='hdTnaID' name='hdTnaID' value='" & dtHdr.Rows(0).Item("TnaID") & "' />")
            Response.Write("&nbsp;<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "TNA_NAV" & Chr(34) & "," & Chr(34) & "00" & Chr(34) & ")'>")
            Response.Write("Production Route</a>&nbsp;</td>")

            Response.Write("<td noWrap width='37%' align='left' valign='middle' class='BorderTop questext2'>")
            Response.Write("<input id='hdTna' name='hdTna' type='text' maxLength='100' value='" & Replace(dtHdr.Rows(0).Item("ProdRoute"), "'", "&#39;") & "' readonly class='InputNoBorder questions' style='width:160px; cursor :pointer' onclick='javascript:jsCallMasterForm(" & Chr(34) & "TNA" & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("TnaID")) & Chr(34) & ")' />")
            Response.Write("</td>")
            Response.Write("<td noWrap width='1%' align='left' valign='middle' class='BorderRight BorderTop'>")
            If intMode <> 0 Then
                Response.Write("<img style='CURSOR: pointer' onclick='OpenActivityTemplateHelp(0)' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='125' />")
                Response.Write("<img style='cursor: pointer' onclick=javascript:ResetSelection('hdTnaID','hdTna') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/undo.gif' name='imgHelp' />")

            Else : Response.Write("&nbsp;")
            End If
            Response.Write("</td>")
            ' -----------------------------------------------------------------------

            ' ----- Function --------------------------------------------------------
            Response.Write("<td nowrap width='2%' align='left' class='BorderRight BorderTop questext2' valign='middle'>")
            Response.Write("<input type='hidden' id='hdFunctionID' name='hdFunctionID' value='" & dtHdr.Rows(0).Item("FunctionID") & "' />")
            Response.Write("&nbsp;<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "026" & Chr(34) & ")'>")
            Response.Write(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~23") & "</a>&nbsp;</td>")
            'Response.Write("Function</a>&nbsp;</td>")

            Response.Write("<td noWrap width='37%' align='left' valign='middle' class='BorderTop questext2'>")
            Response.Write("<input id='hdFunction' name='hdFunction' type='text' maxLength='100' value='" & Replace(dtHdr.Rows(0).Item("FunctionDescr"), "'", "&#39;") & "' readonly class='InputNoBorder questext2' style='width:160px' >")
            Response.Write("</td>")
            Response.Write("<td noWrap width='1%' align='left' valign='middle' class='BorderRight BorderTop'>")
            If intMode <> 0 Then
                strValue = "jsOpenHelp('976','hdFunction','hdFunctionID','','GenID=\'026\'',-1,1)"
                Response.Write("<img style='cursor: pointer' onclick=javascript:" & strValue & " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='125' />")
                Response.Write("<img style='cursor: pointer' onclick=javascript:ResetSelection('hdFunctionID','hdFunction') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/undo.gif' name='imgHelp' />")

            Else : Response.Write("&nbsp;")
            End If
            Response.Write("</td>")
            ' -----------------------------------------------------------------------

            ' ----- Washcare - Washing ----------------------------------------------
            Response.Write("<td noWrap width='1%' align='left' valign='middle' class='BorderTop'>&nbsp;&nbsp;</td>")
            Response.Write("<td noWrap width='1%' align='left' valign='middle' class='BorderRight BorderTop'>")
            Response.Write("<input type='hidden' id='hdWashcareWashingID' name='hdWashcareWashingID' value='" & dtHdr.Rows(0).Item("WashcareWashingID") & "' />")
            Response.Write("&nbsp;<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "084" & Chr(34) & ")'>")
            Response.Write("Washing</a>&nbsp;</td>")
            Response.Write("<td noWrap width='17%' align='left' valign='middle' class='BorderTop questext2'>")
            Response.Write("<input id='hdWashcareWashing' name='hdWashcareWashing' type='text' maxLength='100' value='" & Replace(dtHdr.Rows(0).Item("WashcareWashingDescr"), "'", "&#39;") & "' readonly class='InputNoBorder questext2' style='width:160px' >")
            Response.Write("</td>")
            Response.Write("<td noWrap width='1%' align='left' valign='middle' class='BorderRight BorderTop'>")
            If intMode <> 0 Then
                strValue = "jsOpenHelp('978','hdWashcareWashing','hdWashcareWashingID','','GenID=\'084\'',-1,1)"
                Response.Write("<img style='cursor: pointer' onclick=javascript:" & strValue & " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='125' />")
                Response.Write("<img style='cursor: pointer' onclick=javascript:ResetSelection('hdWashcareWashingID','hdWashcareWashing') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/undo.gif' name='imgHelp' />")

            Else : Response.Write("&nbsp;")
            End If
            Response.Write("</td>")
            ' -----------------------------------------------------------------------

            Response.Write("</tr>")
            '================= END - Details Row 3 =================================================

            '================= Details Row 4 - Sampling TnA, Fabrication Process, Color Fastness ===
            Response.Write("<tr>")
            ' ----- Sampling TnA ----------------------------------------------------
            Response.Write("<td nowrap width='2%' align='left' class='BorderRight BorderTop questext2' valign='middle'>")
            Response.Write("<input type='hidden' id='hdSTTnaID' name='hdSTTnaID' value='" & dtHdr.Rows(0).Item("STTnAID") & "' />")
            Response.Write("&nbsp;<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "TNA_NAV" & Chr(34) & "," & Chr(34) & "10" & Chr(34) & ")'>")
            Response.Write("Sample Track</a>&nbsp;</td>")

            Response.Write("<td noWrap width='37%' align='left' valign='middle' class='BorderTop questext2'>")
            Response.Write("<input id='hdSTTna' name='hdSTTna' type='text' maxLength='100' value='" & Replace(dtHdr.Rows(0).Item("STProdRoute"), "'", "&#39;") & "' readonly class='InputNoBorder questions' style='width:160px; cursor :pointer' onclick='OpenActivityTemplate(10)' />")
            Response.Write("</td>")
            Response.Write("<td noWrap width='1%' align='left' valign='middle' class='BorderRight BorderTop'>")
            If intMode <> 0 Then
                Response.Write("<img style='CURSOR: pointer' onclick='OpenActivityTemplateHelp(10)' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='125' />")
                Response.Write("<img style='cursor: pointer' onclick=javascript:ResetSelection('hdSTTnaID','hdSTTna') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/undo.gif' name='imgHelp' />")

            Else : Response.Write("&nbsp;")
            End If
            Response.Write("</td>")
            ' -----------------------------------------------------------------------

            ' ----- Fabrication Process ---------------------------------------------
            Response.Write("<td nowrap width='2%' align='left' class='BorderRight BorderTop questext2' valign='middle'>")
            Response.Write("<input type='hidden' id='hdFabricationProcedureID' name='hdFabricationProcedureID' value='" & dtHdr.Rows(0).Item("FabricationProcedureID") & "' />")
            Response.Write("&nbsp;<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "027" & Chr(34) & ")'>")
            Response.Write(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~24") & "</a>&nbsp;</td>")
            '' Response.Write("Fabrication Process</a>&nbsp;</td>")

            Response.Write("<td noWrap width='37%' align='left' valign='middle' class='BorderTop questext2'>")
            Response.Write("<input id='hdFabricationProcedure' name='hdFabricationProcedure' type='text' maxLength='100' value='" & Replace(dtHdr.Rows(0).Item("FabricationProcedureDescr"), "'", "&#39;") & "' readonly class='InputNoBorder questext2' style='width:160px' >")
            Response.Write("</td>")
            Response.Write("<td noWrap width='1%' align='left' valign='middle' class='BorderRight BorderTop'>")
            If intMode <> 0 Then
                strValue = "jsOpenHelp('977','hdFabricationProcedure','hdFabricationProcedureID','','GenID=\'027\'',-1,1)"
                Response.Write("<img style='cursor: ' onclick=javascript:" & strValue & " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='125' />")
                Response.Write("<img style='cursor: poipointernter' onclick=javascript:ResetSelection('hdFabricationProcedureID','hdFabricationProcedure') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/undo.gif' name='imgHelp' />")

            Else : Response.Write("&nbsp;")
            End If
            Response.Write("</td>")
            ' -----------------------------------------------------------------------

            ' ----- Washcare - Color Fastness ---------------------------------------
            Response.Write("<td noWrap width='1%' align='left' valign='middle' class='BorderTop'>&nbsp;&nbsp;</td>")
            Response.Write("<td noWrap width='1%' align='left' valign='middle' class='BorderRight BorderTop'>")
            Response.Write("<input type='hidden' id='hdWashcareColorFastnessID' name='hdWashcareColorFastnessID' value='" & dtHdr.Rows(0).Item("WashcareColorFastnessID") & "' />")
            Response.Write("&nbsp;<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "086" & Chr(34) & ")'>")
            Response.Write("Color Fastness</a>&nbsp;</td>")
            Response.Write("<td noWrap width='17%' align='left' valign='middle' class='BorderTop questext2'>")
            Response.Write("<input id='hdWashcareColorFastness' name='hdWashcareColorFastness' type='text' maxLength='100' value='" & Replace(dtHdr.Rows(0).Item("WashcareColorFastnessDescr"), "'", "&#39;") & "' readonly class='InputNoBorder questext2' style='width:160px' >")
            Response.Write("</td>")
            Response.Write("<td noWrap width='1%' align='left' valign='middle' class='BorderRight BorderTop'>")
            If intMode <> 0 Then
                strValue = "jsOpenHelp('978','hdWashcareColorFastness','hdWashcareColorFastnessID','','GenID=\'086\'',-1,1)"
                Response.Write("<img style='cursor: pointer' onclick=javascript:" & strValue & " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='125' />")
                Response.Write("<img style='cursor: pointer' onclick=javascript:ResetSelection('hdWashcareColorFastnessID','hdWashcareColorFastness') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/undo.gif' name='imgHelp' />")

            Else : Response.Write("&nbsp;")
            End If
            Response.Write("</td>")
            ' -----------------------------------------------------------------------

            Response.Write("</tr>")
            '================= END - Details Row 4 =================================================

            '================= Details Row 5 - Composition, ______, Cleaning =======================
            Response.Write("<tr>")
            ' ----- Composition -----------------------------------------------------
            Response.Write("<td nowrap width='2%' align='left' class='BorderRight BorderTop questext2' valign='middle'>&nbsp;")
            Response.Write("<input type='hidden' id='hdComposID' name='hdComposID' value='" & dtHdr.Rows(0).Item("ComposID") & "' />")
            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~51")) < 1 Then Response.Write("<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "130" & Chr(34) & ")'>")
            Response.Write("Composition</a>&nbsp;</td>")

            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~51")) > 0 Then
                Response.Write("<td noWrap width='38%' colspan='2' align='left' valign='middle' class='BorderTop BorderRight questext2'>")
                Response.Write("<input id='txtComposDescr' name='txtComposDescr' type='text' maxLength='255' value='" & Replace(dtHdr.Rows(0).Item("ComposDescr"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2' style='width:100%' />")
                Response.Write("</td>")
            Else
                Response.Write("<td noWrap width='37%' align='left' valign='middle' class='BorderTop questext2'>")
                Response.Write("<input id='hdCompos' name='hdCompos' type='text' maxLength='100' value='" & Replace(dtHdr.Rows(0).Item("CompDescr"), "'", "&#39;") & "' readonly class='InputNoBorder questext2' style='width:160px' >")
                Response.Write("</td>")
                Response.Write("<td noWrap width='1%' align='left' valign='middle' class='BorderRight BorderTop'>")
                If intMode <> 0 Then
                    strValue = "jsOpenHelp('237','hdCompos','hdComposID','','GenID=\'130\'',-1,1)"
                    Response.Write("<img style='cursor: pointer' onclick=javascript:" & strValue & " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='125' />")
                    Response.Write("<img style='cursor: pointer' onclick=javascript:ResetSelection('hdComposID','hdCompos') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/undo.gif' name='imgHelp' />")


                Else : Response.Write("&nbsp;")
                End If
                Response.Write("</td>")
            End If
            ' -----------------------------------------------------------------------
            If blnSoneModification Then
                ' ----- EMPTY -----------------------------------------------------------
                Response.Write("<td nowrap width='2%' align='left' class='BorderRight BorderTop questext2' valign='middle'>")
                Response.Write("Composition2&nbsp;")
                Response.Write("</td>")

                Response.Write("<td noWrap width='38%' colspan='2' align='left' valign='middle' class='BorderTop BorderRight questext2'>")
                Response.Write("<input id='txtComposDescr2' name='txtComposDescr2' type='text' maxLength='255' value='" & Replace(dtHdr.Rows(0).Item("ComposDescr2"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2' style='width:100%' />")
                Response.Write("</td>")
                'Response.Write("<td noWrap width='1%' align='left' valign='middle' class='BorderRight BorderTop'>")
                'Response.Write("&nbsp;")
                'Response.Write("</td>")
                ' -----------------------------------------------------------------------
            Else
                ' ----- EMPTY -----------------------------------------------------------
                Response.Write("<td nowrap width='2%' align='left' class='BorderRight BorderTop questext2' valign='middle'>")
                Response.Write("&nbsp;")
                Response.Write("</td>")

                Response.Write("<td noWrap width='37%' align='left' valign='middle' class='BorderTop questext2'>")
                Response.Write("&nbsp;")
                Response.Write("</td>")
                Response.Write("<td noWrap width='1%' align='left' valign='middle' class='BorderRight BorderTop'>")
                Response.Write("&nbsp;")
                Response.Write("</td>")
                ' -----------------------------------------------------------------------
            End If
           

            ' ----- Washcare - Cleaning ---------------------------------------------
            Response.Write("<td noWrap width='1%' align='left' valign='middle' class='BorderTop'>&nbsp;&nbsp;</td>")
            Response.Write("<td noWrap width='1%' align='left' valign='middle' class='BorderRight BorderTop'>")
            Response.Write("<input type='hidden' id='hdWashcareCleaningID' name='hdWashcareCleaningID' value='" & dtHdr.Rows(0).Item("WashcareCleaningID") & "' />")
            Response.Write("&nbsp;<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "087" & Chr(34) & ")'>")
            Response.Write("Cleaning</a>&nbsp;</td>")
            Response.Write("<td noWrap width='17%' align='left' valign='middle' class='BorderTop questext2'>")
            Response.Write("<input id='hdWashcareCleaning' name='hdWashcareCleaning' type='text' maxLength='100' value='" & Replace(dtHdr.Rows(0).Item("WashcareCleaningDescr"), "'", "&#39;") & "' readonly class='InputNoBorder questext2' style='width:160px' >")
            Response.Write("</td>")
            Response.Write("<td noWrap width='1%' align='left' valign='middle' class='BorderRight BorderTop'>")
            If intMode <> 0 Then
                strValue = "jsOpenHelp('978','hdWashcareCleaning','hdWashcareCleaningID','','GenID=\'087\'',-1,1)"
                Response.Write("<img style='cursor: pointer' onclick=javascript:" & strValue & " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='125' />")
                Response.Write("<img style='cursor: pointer' onclick=javascript:ResetSelection('hdWashcareCleaningID','hdWashcareCleaning') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/undo.gif' name='imgHelp' />")

            Else : Response.Write("&nbsp;")
            End If
            Response.Write("</td>")
            ' -----------------------------------------------------------------------

            Response.Write("</tr>")
            '================= END - Details Row 5 =================================================

            '================= Details Row 6 - Custom Category, HS Code, Ironing ===================
            Response.Write("<tr>")
            ' ----- Custom Category -------------------------------------------------
            Response.Write("<td nowrap width='2%' align='left' class='BorderRight BorderTop questext2' valign='middle'>")
            Response.Write("<input type='hidden' id='hdQCatgID' name='hdQCatgID' value='" & dtHdr.Rows(0).Item("QCatgID") & "' />")
            Response.Write("&nbsp;<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "135" & Chr(34) & ")'>")
            Response.Write(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51") & "</a>&nbsp;</td>")

            Response.Write("<td noWrap width='37%' align='left' valign='middle' class='BorderTop questext2'>")
            Response.Write("<input id='hdQCatg' name='hdQCatg' type='text' maxLength='100' value='" & Replace(dtHdr.Rows(0).Item("QuotaDescr"), "'", "&#39;") & "' readonly class='InputNoBorder questext2' style='width:160px' />")
            Response.Write("</td>")
            Response.Write("<td noWrap width='1%' align='left' valign='middle' class='BorderRight BorderTop'>")
            If intMode <> 0 Then
                strValue = "jsOpenHelp('238','hdQCatg','hdQCatgID','','GenID=\'135\'',-1,1)"
                Response.Write("<img style='cursor: pointer' onclick=javascript:" & strValue & " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='125' />")
                Response.Write("<img style='cursor: pointer' onclick=javascript:ResetSelection('hdQCatgID','hdQCatg') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/undo.gif' name='imgHelp' />")

            Else : Response.Write("&nbsp;")
            End If
            Response.Write("</td>")
            ' -----------------------------------------------------------------------

            ' ----- HS Code ---------------------------------------------------------
            Response.Write("<td nowrap width='2%' align='left' class='BorderRight BorderTop questext2' valign='middle'>")
            Response.Write("&nbsp;HS Code&nbsp;</td>")

            Response.Write("<td noWrap width='38%' colspan='2' align='left' valign='middle' class='BorderRight BorderTop'>")
            Response.Write("<input id='txtHSCodeDescr' name='txtHSCodeDescr' type='text' maxLength='255' value='" & Replace(dtHdr.Rows(0).Item("HSCode"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder questext2' style='width:100%' />")
            Response.Write("</td>")
            ' -----------------------------------------------------------------------

            ' ----- Washcare - Ironing ----------------------------------------------
            Response.Write("<td noWrap width='1%' align='left' valign='middle' class='BorderTop'>&nbsp;&nbsp;</td>")
            Response.Write("<td noWrap width='1%' align='left' valign='middle' class='BorderRight BorderTop'>")
            Response.Write("<input type='hidden' id='hdWashcareIroningID' name='hdWashcareIroningID' value='" & dtHdr.Rows(0).Item("WashcareIroningID") & "' />")
            Response.Write("&nbsp;<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "088" & Chr(34) & ")'>")
            Response.Write("Ironing</a>&nbsp;</td>")
            Response.Write("<td noWrap width='17%' align='left' valign='middle' class='BorderTop questext2'>")
            Response.Write("<input id='hdWashcareIroning' name='hdWashcareIroning' type='text' maxLength='100' value='" & Replace(dtHdr.Rows(0).Item("WashcareIroningDescr"), "'", "&#39;") & "' readonly class='InputNoBorder questext2' style='width:160px' >")
            Response.Write("</td>")
            Response.Write("<td noWrap width='1%' align='left' valign='middle' class='BorderRight BorderTop'>")
            If intMode <> 0 Then
                strValue = "jsOpenHelp('978','hdWashcareIroning','hdWashcareIroningID','','GenID=\'088\'',-1,1)"
                Response.Write("<img style='cursor: pointer' onclick=javascript:" & strValue & " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='125' />")
                Response.Write("<img style='cursor: pointer' onclick=javascript:ResetSelection('hdWashcareIroningID','hdWashcareIroning') alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/undo.gif' name='imgHelp' />")

            Else : Response.Write("&nbsp;")
            End If
            Response.Write("</td>")
            ' -----------------------------------------------------------------------

            Response.Write("</tr>")
            '================= END - Details Row 5 =================================================

            Response.Write("</table>")


            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub
#End Region

#Region " Collection and Keywords "

#Region " Load "
        Public Sub LoadCollections()
            Dim strSQL As String

            '-------- Load Collection -------------------------------------
            strSQL = " Select ItCol.CollectionID, gdCol.MainDescr As CollectionName, 1 As IsSelected " & _
              " From ItemCollection ItCol " & _
              " Inner Join GenMst gdCol On gdCol.GenID ='475' AND gdCol.pGenRowID = ItCol.CollectionID " & _
              " Where ItCol.ItemID = '" & strpRowID & "' " & _
              " UNION   " & _
              " Select gdCol.pGenRowID As CollectionID, gdCol.MainDescr As CollectionName, 0 As IsSelected " & _
              " From GenMst gdCol " & _
              " Where gdCol.GenID = '475' and recEnable = 1 " & _
              "     AND gdCol.pGenRowID not in (SELECT ItCol.CollectionID From ItemCollection ItCol " & _
              "                                 Where ItCol.CollectionID = gdCol.pGenRowID AND ItCol.ItemID = '" & strpRowID & "') " & _
              " Order by CollectionName  "
            ' ---------------------------------------------------------------
            ds = CommonFxn.GetData(strSQL)

            dtCollection = ds.Tables(0)

        End Sub
        Public Sub LoadKeywords()
            Dim strSQL As String

            '-------- Load Collection -------------------------------------
            strSQL = " Select ItmKword.pRowID, ItmKword.Keyword, 0 As recDirty " & _
                " From ItemKeywords ItmKword " & _
                " Where ItmKword.ItemID = '" & Trim(strpRowID) & "' "
            ' ---------------------------------------------------------------
            ds = CommonFxn.GetData(strSQL)

            dtKeyword = ds.Tables(0)

        End Sub
#End Region

#Region " Display "
        Public Sub DisplayCatalogueSetting()
            If Trim(strpRowID) = "" Then Exit Sub

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "CatalogueDetails")
            '================= Catalog Caption Row =================================================
            Response.Write("<table name='exHdrCatalogueDetails' id='exHdrCatalogueDetails' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='500px' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "CatalogueDetails" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgCatalogueDetails' id='exImgCatalogueDetails' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='2' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='CatalogueDetails' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "CatalogueDetails" & Chr(34) & ")'>")
            Response.Write("Catalogue Details</a></td>")
            Response.Write("<td nowrap id='exCatalogueDetails' name='exCatalogueDetails' align='right' valign='middle' class='BorderTopSilver' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            If intMode <> 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='CallSubmit()'/>")
            Response.Write("&nbsp;</td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "CatalogueDetails" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")
            '================= END - Catalog Caption Row ===========================================

            '================= Catalogue Visibility ================================================
            Response.Write("<tr id='exCatalogueDetails' name='exCatalogueDetails' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderRightSilver'>")
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%'>")
            Response.Write("<tr>")
            Response.Write("<td nowrap width='1%' valign='middle' class='questext2 BorderRight'>&nbsp;Visibility&nbsp;</td>")
            Response.Write("<td nowrap width='99%' colspan='5' valign='middle' class='questext2'>")
            Response.Write("&nbsp;&nbsp;<input type=radio id='rdItemShow_0' style='width:10px' value='0' name='rdItemShow' " & IIf(dtHdr.Rows(0).Item("ItemShow") = 0, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & " onclick='javascript:SetRadioLabelByID(" & Chr(34) & "rdItemShow" & Chr(34) & "," & Chr(34) & "hdItemShow" & Chr(34) & ", 0)' TabIndex='53' />")
            Response.Write("&nbsp;<a class='questext' href='javascript:SetRadioLabelByID(" & Chr(34) & "rdItemShow" & Chr(34) & "," & Chr(34) & "hdItemShow" & Chr(34) & ", 0)'>Hide</a>")
            Response.Write("&nbsp;&nbsp;&nbsp;&nbsp;<input type=radio id='rdItemShow_1' style='width:10px' value='1' name='rdItemShow' " & IIf(dtHdr.Rows(0).Item("ItemShow") = 1, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & " onclick='javascript:SetRadioLabelByID(" & Chr(34) & "rdItemShow" & Chr(34) & "," & Chr(34) & "hdItemShow" & Chr(34) & ", 1)' TabIndex='54' />")
            Response.Write("&nbsp;<a class='questext' href='javascript:SetRadioLabelByID(" & Chr(34) & "rdItemShow" & Chr(34) & "," & Chr(34) & "hdItemShow" & Chr(34) & ", 1)'>B2B - Private</a>")
            Response.Write("&nbsp;&nbsp;&nbsp;&nbsp;<input type=radio id='rdItemShow_2' style='width:10px' value='2' name='rdItemShow' " & IIf(dtHdr.Rows(0).Item("ItemShow") = 2, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & " onclick='javascript:SetRadioLabelByID(" & Chr(34) & "rdItemShow" & Chr(34) & "," & Chr(34) & "hdItemShow" & Chr(34) & ", 2)' TabIndex='54' />")
            Response.Write("&nbsp;<a class='questext' href='javascript:SetRadioLabelByID(" & Chr(34) & "rdItemShow" & Chr(34) & "," & Chr(34) & "hdItemShow" & Chr(34) & ", 2)'>B2C - Public</a>")
            Response.Write("<input type='hidden' id='hdItemShow' name='hdItemShow' value='" & Val(dtHdr.Rows(0).Item("ItemShow")) & "' >")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            '================= END - Catalog Visibility ============================================

            '================= Catalogue Details ===================================================
            Response.Write("<tr id='exCatalogueDetails' name='exCatalogueDetails' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderRightSilver'>")
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%'>")
            Response.Write("<tr>")

            ' ----- Collection ------------------------------------------------------
            Response.Write("<td nowrap width='50%' colspan='3' align='center' valign='top' class='questext2 BorderTop BorderRightSilver'>")
            Response.Write("<input type='hidden' name='hdStyleCollection_Save' id='hdStyleCollection_Save' />")
            DisplayStyleCollection()
            Response.Write("</td>")
            ' -----------------------------------------------------------------------

            ' ----- Keyword ---------------------------------------------------------
            Response.Write("<td nowrap width='50%' colspan='3' align='center' valign='top' class='BorderTop questext2'>")
            Response.Write("<input type='hidden' id='hdStyleKeyword_Save' name='hdStyleKeyword_Save' /> ")
            Response.Write("<table id='StyleKeyword_Table' name='StyleKeyword_Table' cellspacing='0' cellpadding='2' width='100%' border='0' borderColor='silver'></table>")
            Response.Write("</td>")
            ' -----------------------------------------------------------------------

            Response.Write("</tr>")

            Response.Write("</table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            '================= END - Catalogue Details =============================================


            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '================= End - Stock Level Table =============================================
        End Sub
        Public Sub DisplayStyleCollection()
            Dim intColl, intCollCount As Integer

            ' ----- Column Heading ----------------------------------------------
            Response.Write("<table cellpadding='1' cellspacing='0' border='0' width='100%'>")

            Response.Write("<tr>")
            Response.Write("<td nowrap colspan='6' align='Left' valign='middle' class='silver BorderBottom questext2 Bold'>&nbsp;Collections&nbsp;</td>")
            Response.Write("</tr>")
            ' -------------------------------------------------------------------

            ' ----- Collection List ---------------------------------------------
            intCollCount = 0
            For intColl = 0 To dtCollection.Rows.Count - 1
                If intMode > 0 Or Val(dtCollection.Rows(intColl).Item("IsSelected")) > 0 Then
                    Response.Write("<tr>")
                    Response.Write("<td nowrap width='1%' align='center' valign='middle' class='BorderBottom questext2'>")
                    Response.Write("&nbsp;<input type='checkbox' name='chkCatalogueCollection_" & intColl & "' id='chkCatalogueCollection_" & intColl & "' " _
                        & " value='" & Trim(dtCollection.Rows(intColl).Item("CollectionID")) & "' " _
                        & " " & IIf(intMode > 0, "", " disabled ") & " " & IIf(Val(dtCollection.Rows(intColl).Item("IsSelected")) > 0, " checked ", " ") & " />")
                    Response.Write("<input type='hidden' name='hdCollectionID_" & intColl & "' id='hdCollectionID_" & intColl & "' " _
                       & " value='" & Trim(dtCollection.Rows(intColl).Item("CollectionID")) & "' />")
                    Response.Write("&nbsp;</td>")
                    Response.Write("<td nowrap width='99%' colspan='5' align='left' valign='middle' class='BorderBottom questext2'>")
                    If intMode > 0 Then Response.Write("<a class='questext2' href='javascript:SetCheckBoxByID(" & Chr(34) & "chkCatalogueCollection_" & intColl & "" & Chr(34) & ")'>")
                    Response.Write("" & Trim(dtCollection.Rows(intColl).Item("CollectionName")) & "</a></td>")
                    Response.Write("</tr>")
                    intCollCount += 1
                End If
            Next
            ' -------------------------------------------------------------------
            If intCollCount < 0 Then
                Response.Write("<td nowrap colspan='6' align='center' valign='middle' class='questext2'>-&nbsp;None&nbsp;-</td>")
            End If

            'Response.Write("<tr><td colspan='6' class='BorderTop FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")

        End Sub

        Protected Function BuildClientSideScript_StyleCollection() As String
            Dim strSomeScript As String

            strSomeScript = ""
            '' ---- Collection ------------------------------------------------------
            strSomeScript &= "var StyleCollection_Records = 0;" & vbNewLine
            strSomeScript &= "StyleCollection_Records = " & dtCollection.Rows.Count & ";" & vbNewLine
            strSomeScript &= "function StyleCollection_Save() {" & vbNewLine
            strSomeScript &= "   var i;" & vbNewLine
            strSomeScript &= "   var strTeamDetail='';" & vbNewLine
            strSomeScript &= "   for(i=0;i<StyleCollection_Records;i++) {" & vbNewLine
            strSomeScript &= "       if(GetValueByID('chkCatalogueCollection_'+ i,'chk')) { " & vbNewLine
            strSomeScript &= "           strTeamDetail += ((strTeamDetail=='') ? '': '|')" & vbNewLine
            strSomeScript &= "                     + GetValueByID('hdCollectionID_'+ i );" & vbNewLine
            strSomeScript &= "       }" & vbNewLine
            strSomeScript &= "   }" & vbNewLine
            strSomeScript &= "   SetValueByID('hdStyleCollection_Save','',strTeamDetail);" & vbNewLine
            strSomeScript &= "   return true; 	" & vbNewLine
            strSomeScript &= "}" & vbNewLine
            '' ----------------------------------------------------------------------

            Return strSomeScript
        End Function
        Protected Function BuildClientSideScript_StyleKeyword() As String
            Dim iLoop As Integer
            Dim strSomeScript As String

            strSomeScript = ""
            '' ---------- Initialize Grid ------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("StyleKeywordJS", "Scripts/StyleKeyword.js")
            strSomeScript &= "StyleKeyword_setVars(" & intMode & "," & CommonFxn.User.ScreenType & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Display Rows ---------------------------------------------------------------------
            For iLoop = 0 To dtKeyword.Rows.Count - 1
                strSomeScript &= "StyleKeyword_addItem('" & Trim(dtKeyword.Rows(iLoop).Item("pRowID")) & "','" & dtKeyword.Rows(iLoop).Item("Keyword") & "');" & vbNewLine
            Next
            If iLoop < 1 Then strSomeScript &= "StyleKeyword_Add();" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "StyleKeyword_SetIndex(StyleKeyword_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function
#End Region

#Region " Save "
        Private Function SaveCatalogueCollection() As Boolean
            Dim i As Integer
            Dim strQry, strNewRowID As String

            strNewRowID = ""
            For i = 0 To dtCollection.Rows.Count - 1
                strQry = " Select ItCol.CollectionID, 1 As IsSelected " & _
                        " From ItemCollection ItCol " & _
                        " Where ItCol.ItemID = '" & strpRowID & "' AND ItCol.CollectionID = '" & Trim(dtCollection.Rows(i).Item("CollectionID")) & "' "
                ' ---------------------------------------------------------------
                ds = CommonFxn.GetData(strQry)

                If ds.Tables(0).Rows.Count > 0 Then
                    strQry = "Delete ItemCollection  " & _
                          " Where ItemID = '" & strpRowID & "' And CollectionID = '" & dtCollection.Rows(i).Item("CollectionID") & "' "
                End If
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    ErrorCode2Msg("Could not Link Collection!")
                    Return False
                End If

                If Val(dtCollection.Rows(i).Item("IsSelected")) > 0 Then
                    strQry = "Insert into ItemCollection (LocID, ItemID, CollectionID, recEnable, recDirty, recUser) " & _
                        " Values ( '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & strpRowID & "', '" & Trim(dtCollection.Rows(i).Item("CollectionID")) & "', " & _
                        " 1, 1,'" & CommonFxn.User.ID & "') "
                Else

                    strQry = "Delete ItemCollection  " & _
                       " Where ItemID = '" & strpRowID & "' And CollectionID = '" & dtCollection.Rows(i).Item("CollectionID") & "' "
                End If
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    ErrorCode2Msg("Could not Link Collection!")
                    Return False
                End If
            Next
            Return True
        End Function
        Private Function SaveCatalogueKeyword() As Boolean
            Dim i As Integer
            Dim strQry, strNewRowID As String

            strNewRowID = ""
            For i = 0 To dtKeyword.Rows.Count - 1
                If Trim(dtKeyword.Rows(i).Item("pRowID")) = "" Or intMode = 1 Then
                    If Trim(dtKeyword.Rows(i).Item("Keyword")) <> "" Then
                        strNewRowID = CommonFxn.GenerateNewID("ItemKeywords")
                        strQry = "Insert into ItemKeywords (pRowID, LocID, ItemID, Keyword, recEnable, recDirty, recUser) " & _
                            " Values ( '" & strNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & strpRowID & "', '" & Replace(Trim(dtKeyword.Rows(i).Item("Keyword")), "'", "''") & "', " & _
                            " 1, 1,'" & CommonFxn.User.ID & "') "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not insert the Rate List record!")
                            Return False
                        End If
                    End If
                Else
                    strNewRowID = dtKeyword.Rows(i).Item("pRowID")
                    If Trim(dtKeyword.Rows(i).Item("Keyword")) <> "" Then    ' Update
                        strQry = "Update ItemKeywords set " & _
                            " Keyword =  '" & Replace(Trim(dtKeyword.Rows(i).Item("Keyword")), "'", "''") & "',  " & _
                            " recDirty=1, recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " Where pRowID = '" & dtKeyword.Rows(i).Item("pRowID") & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not update the Keyword  List record!")
                            Return False
                        End If
                    Else
                        If dtKeyword.Rows(i).Item("pRowID") <> "" Then ' Delete
                            strQry = "Delete ItemKeywords  " & _
                               " Where pRowID = '" & dtKeyword.Rows(i).Item("pRowID") & "' "
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                ErrorCode2Msg("Could not delete the Keyword record!")
                                Return False
                            End If
                        End If
                    End If
                End If
            Next
            Return True
        End Function
#End Region

#Region " Get "
        Private Function GetCatalogueCollection() As Boolean
            Dim i As Integer
            Dim sCheckedString As String
            Dim blnCollectionDirty As Boolean

            sCheckedString = Trim(Request("hdStyleCollection_Save"))
            blnCollectionDirty = False
            For i = 0 To dtCollection.Rows.Count - 1
                If InStr(sCheckedString, dtCollection.Rows(i).Item("CollectionID")) > 0 Then
                    If Val(dtCollection.Rows(i).Item("IsSelected")) < 1 Then
                        dtCollection.Rows(i).Item("IsSelected") = 1
                        blnCollectionDirty = True
                    End If
                ElseIf Val(dtCollection.Rows(i).Item("IsSelected")) > 0 Then
                    dtCollection.Rows(i).Item("IsSelected") = 0
                    blnCollectionDirty = True
                End If
            Next

            Return blnCollectionDirty
        End Function
        Private Function GetCatalogueKeyword() As Boolean
            Dim drDtl(), drNewRow As DataRow
            Dim arrVal(), arrRowVal() As String
            Dim intCounter1 As Integer

            If Trim(Request("hdStyleKeyword_Save")) = "" Then Return False

            arrRowVal = Split(Trim(Request("hdStyleKeyword_Save")), "~")
            If IsNothing(arrRowVal) Then Return False

            For intCounter1 = 0 To arrRowVal.Length - 1
                arrVal = Split(arrRowVal(intCounter1), "|")
                If arrVal.Length < 4 Then ReDim Preserve arrVal(3)

                drDtl = dtKeyword.Select("pRowID='" & Trim(arrVal(0)) & "' ")
                If drDtl.Length < 1 Then
                    drNewRow = dtKeyword.NewRow()
                    drNewRow.Item("pRowID") = ""
                    drNewRow.Item("keyword") = Trim(arrVal(1))
                    drNewRow.Item("recDirty") = 1
                    dtKeyword.Rows.Add(drNewRow)
                    GetCatalogueKeyword = True
                Else
                    drDtl(0).Item("Keyword") = Trim(arrVal(1))
                    drDtl(0).Item("recDirty") = 1
                    GetCatalogueKeyword = True
                End If
            Next
        End Function
#End Region

#End Region

#Region " Costsheet "

#Region " Load "
        Private Sub LoadStyleCostsheet()
            If Trim(strpRowID) = "" Or IsSet <> 0 Then Exit Sub

            Dim strSQL As String

            ' ---- Check if vendor's Overhead defined --------------
            blnVendorsOverhead = Val(FrontObject.RetrieveInfo("GenMst", "GenID = '125' and recEnable=1", "Count(*)")) > 0
            ' ------------------------------------------------------

            ' == Build Query ============================================================================================
            ' ---- Load Bill of Material ----------------------------------------------------------
            strSQL = " Select cs.pRowID As CSRowID, cs.ComponentType, cs.SeqNo, cs.Rate, cs.BaseConsumption, " & _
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
                " ISNULL(cs.PackType, -1) As PackType, ISNULL(mm.PurchUnitID,'') As UnitID, " & _
                " UnitDs = (Case When lTrim(rTrim(ISNULL(gdUnit.Abbrv,''))) <> '' Then lTrim(rTrim(ISNULL(gdUnit.Abbrv,''))) Else lTrim(rTrim(ISNULL(gdUnit.MainDescr,''))) End), " & _
                " ISNULL(cs.CalFormulaID, ISNULL(mm.CalFormulaID,'')) As CalFormulaID," & _
                " CalFormulaDs = (CASE WHEN LTRIM(RTRIM(ISNULL(sysCal.SubDescr,''))) <> '' Then LTRIM(RTRIM(ISNULL(sysCal.SubDescr,''))) ELSE LTRIM(RTRIM(ISNULL(sysCal.MainDescr,''))) End), " & _
                " ISNULL(cs.CalFormulaL, 0) As CalFormulaL, ISNULL(cs.CalFormulaW, 0) As CalFormulaW, ISNULL(cs.CalFormulaH, 0) As CalFormulaH, ISNULL(cs.CalFormulaNo, 0) As CalFormulaNo, " & _
                " cs.Weight, 0 as recDirty, 1 As IsIncluded " & _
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
                " From ItemCostsheet cs " & _
                " Inner Join GenMst gdParam On gdParam.pGenRowID = cs.ComponentID " & _
                " Where cs.ItemID = '" & Trim(strpRowID) & "' And cs.ComponentType in (2, 8, 9) "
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
                    "       And TnI.ActivityID not in (Select cs.ComponentID From ItemCostsheet cs " & _
                    "                                       Where cs.ItemID = '" & Trim(strpRowID) & "' And cs.ComponentType = 2 " & _
                    "                                           And cs.ComponentID = TnI.ActivityID ) "
            End If
            ' -------------------------------------------------------------------------------------

            ' ---- Default Overheads - yet not Selected -------------------------------------------
            If blnEditCostsheet Then
                If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~81")) < 1 Then
                    strSQL &= " UNION " & _
                       " Select '' As CSRowID, ComponentType = (Case When gdParam.GenID = '125' Then 8 Else 9 End), " & _
                       " gdParam.numVal4 As SeqNo, gdParam.numVal2 As Rate, 0 As BaseConsumption, " & _
                       " 0 As WastePage, 0 As Consumption, 0 As numVal1, 0 As numVal2, 0 As numVal3, " & _
                       " gdParam.numVal2 As ComponentValue, 0 As ComponentValueModified, " & _
                       " gdParam.numVal1 As ComponentFormula, '' As AddOnInfo, " & _
                       " gdParam.pGenRowID As ComponentID, gdParam.MainDescr As ComponentDescr, " & _
                       " 0 As ItemTypeID, '' as ItemNo, '' As CategoryID, '' As CategoryDs, 0 As IsColor, 0 as IsSize, " & _
                       " " & _
                       " Convert(varchar(max),'') As ColorSizeDetails, " & _
                       " " & _
                       " '' As ColorID, '' as ColorDs, 0 As MaterialWidth, -1 As PackType, '' As UnitID, '' As UnitDs, " & _
                       " '' As CalFormulaID, '' As CalFormulaDs, 0 As CalFormulaL, 0 As CalFormulaW, 0 As CalFormulaH, 0 As CalFormulaNo, " & _
                       " 0 As Weight, 0 as recDirty, 0 As IsIncluded " & _
                       " From GenMst gdParam " & _
                       " Where gdParam.GenID in ('120', '125') And gdParam.numVal3 = 1 " & _
                       "       And gdParam.pGenRowID not in (Select cs.ComponentID From ItemCostsheet cs " & _
                       "                                       Where cs.ItemID = '" & Trim(strpRowID) & "' " & _
                       "                                           And cs.ComponentType = (Case When gdParam.GenID = '125' Then 8 Else 9 End) " & _
                       "                                           And cs.ComponentID = gdParam.pGenRowID ) "

                End If
            End If
            ' -------------------------------------------------------------------------------------
            strSQL &= " Order by ComponentType, ItemTypeID, SeqNo, CSRowID "

            ds = CommonFxn.GetData(strSQL)
            dtCostsheet = ds.Tables(0)
            ' ===========================================================================================================

        End Sub
#End Region

#Region " Display "
        Public Sub DisplayStyleCostSheet()
            If Trim(strpRowID) = "" Or Not blnViewCostsheet Or IsSet <> 0 Then Exit Sub
            ' Exit Sub
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "StyleCostsheet")
            '================= Style Costsheet Table ===================================================
            Response.Write("<table name='exHdrStyleCostsheet' id='exHdrStyleCostsheet' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='1' width='1020px' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "StyleCostsheet" & Chr(34) & ", true)' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgStyleCostsheet' id='exImgStyleCostsheet' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='2' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='StyleCostsheet' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "StyleCostsheet" & Chr(34) & ", true)'>")
            Response.Write("Style Costsheet")
            Response.Write("</a></td>")

            Response.Write("<td name='exStyleCostsheetNot' id='exStyleCostsheetNot' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "", "none") & "' " _
                & " nowrap width='1%' align='center' valign='middle' class='BorderTopSilver'>")
            If intMode <> 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='CallSubmit()'/>")
            Response.Write("<input type='text' name='txtCSPricePerUnit2' id='txtCSPricePerUnit2' readonly " _
                & " value='" & Format(dtHdr.Rows(0).Item("Cost1") + dtHdr.Rows(0).Item("Cost2") + dtHdr.Rows(0).Item("Cost8") + dtHdr.Rows(0).Item("Cost9"), "0.00") & "' class='InputBorder questext2 Bold' " _
                & " style='width:80px; background-Color: transparent; Text-Align:Right; Color:Red' />")
            Response.Write("</td>")

            Response.Write("<td name='exStyleCostsheet' id='exStyleCostsheet' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " nowrap width='1%' align='center' valign='middle' class='BorderTopSilver'>&nbsp;</td>")

            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "StyleCostsheet" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;")
            Response.Write("<input type='hidden' name='hdStyleCostSheet_Save' id='hdStyleCostSheet_Save' />")
            Response.Write("<input type='hidden' name='hdStyleCostSheet_AddRowID' id='hdStyleCostSheet_AddRowID' />")
            Response.Write("<input type='hidden' name='hdStyleCostSheet_AddRowDs' id='hdStyleCostSheet_AddRowDs' />")
            Response.Write("<input type='text' name='hdStyleCostSheet_AddRowDs_0' id='hdStyleCostSheet_AddRowDs_0' " _
                & " style='width: 0px; height: 0px' onfocus='StyleCostsheetMaterial_HelpSelected()' />")
            Response.Write("</td>")
            Response.Write("</tr>")

            DisplayStyleCSGroupHeader("StyleCostsheetMaterial", "Materials", 1, CommonFxn.GetOption("301068000"))
            DisplayStyleCSGroupHeader("StyleCostsheetProduction", "Labour", 2, CommonFxn.GetOption("301085000", "045|"))

            DisplayStyleCSGroupFooter("Direct_Cost_Per_Unit", dtHdr.Rows(0).Item("Cost1") + dtHdr.Rows(0).Item("Cost2"))

            If blnVendorsOverhead Or CommonFxn.GetOption("301085000", "125|") Then
                DisplayStyleCSGroupHeader("StyleCostsheetVendorsOverhead", "Vendor's Overheads", 8, CommonFxn.GetOption("301085000", "125|"))
                DisplayStyleCSGroupFooter("Cost_Per_Unit", dtHdr.Rows(0).Item("Cost1") + dtHdr.Rows(0).Item("Cost2") + dtHdr.Rows(0).Item("Cost8"))
            End If

            DisplayStyleCSGroupHeader("StyleCostsheetExportsOverhead", "Exports' Overheads", 9, CommonFxn.GetOption("301085000", "120|"))

            If blnFreight Then
                DisplayStyleCSGroupFooter("Freight", 0)
            End If


            DisplayStyleCSGroupFooter("Price_Per_Unit", dtHdr.Rows(0).Item("Cost1") + dtHdr.Rows(0).Item("Cost2") + dtHdr.Rows(0).Item("Cost8") + dtHdr.Rows(0).Item("Cost9"))

            Response.Write("<tr><td colspan='6' class='FourPX BorderTopSilver'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '================= End - Style Costsheet Table =============================================

        End Sub
        Public Sub DisplayStyleCSGroupFooter(ByVal strTotalFieldName As String, ByVal dblFieldValue As Double)
            strTotalFieldName = Replace(strTotalFieldName, "_", " ")
            Response.Write("<tr class='lightsilver' id='exStyleCostsheet' name='exStyleCostsheet' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td width='2%' colspan='2' align='right' valign='top' class='BorderLeftSilver BorderBottom'>&nbsp;</td>")
            Response.Write("<td nowrap align='left' valign='middle' class='BorderBottom questext2 Bold'>")
            Response.Write("&nbsp;" & strTotalFieldName & "&nbsp;</td>")

            Response.Write("<td width='1%' align='right' valign='top' class='BorderBottom'>")
            Response.Write("<input type='text' name='txtCS" & Trim(Replace(strTotalFieldName, " ", "")) & "' id='txtCS" & Trim(Replace(strTotalFieldName, " ", "")) & "' " _
                & " readonly value='" & Format(dblFieldValue, "0.00") & "' class='InputBorder questext2 Bold' " _
                & " style='width:60px; background-color: transparent; text-align:right' />")
            Response.Write("</td>")
            Response.Write("<td width='1%' colspan='2' class='BorderRightSilver BorderBottom'>&nbsp;</td>")
            Response.Write("</tr>")
        End Sub
        Public Sub DisplayStyleCSGroupHeader(ByVal strCSContentID As String, ByVal strCSContentDs As String, ByVal intCSComponentType As Int16, ByVal blnCanConfig As Boolean)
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
            Response.Write("<tr id='exStyleCostsheet' name='exStyleCostsheet' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td width='1%' align='right' valign='top' class='BorderLeftSilver BorderTop'>&nbsp;</td>")

            Response.Write("<td nowrap width='1%' align='right' valign='top' class='BorderTop'>")
            Response.Write("<img style='cursor: pointer' " & _
                    " onclick='ShowCSTree(" & Chr(34) & strCSContentID & Chr(34) & ", " & intCSComponentType & ", true)' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intCSShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImg" & strCSContentID & "' id='exImg" & strCSContentID & "' />&nbsp;")
            Response.Write("</td>")
            Response.Write("<td nowrap align='left' valign='top' class='BorderTop'>")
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
                & " onblur='CalcStyleCSCost(" & intCSComponentType & ")' class='InputBorder questext2' " _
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
                    strValue = "jsOpenHelp('" & strValue & "','hdStyleCostSheet_AddRowDs','hdStyleCostSheet_AddRowID','btn" & strCSContentID & "_AddRow','" & strValue2 & "',-1,1)"
                Else
                    strValue = "OpenMaterialHelp('hdStyleCostSheet_AddRowDs_0','hdStyleCostSheet_AddRowID','','')"
                End If

                Response.Write("<img style='cursor: pointer' onclick=javascript:" & strValue & " " _
                    & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' " _
                    & " alt='Select " & Replace(strCSContentDs, "'", "&#39;") & "' name='imgHelp' TabIndex='125' />&nbsp;")

            Else : Response.Write("&nbsp;")
            End If
            If blnCanConfig And blnEditCostsheet Then
                strValue = IIf(intCSComponentType = 9, "120", IIf(intCSComponentType = 8, "125", IIf(intCSComponentType = 2, "045", "MATERIALNAV")))
                Response.Write("<img style='cursor: pointer' onclick='jsCallMasterForm(" & Chr(34) & strValue & Chr(34) & ", " & Chr(34) & Chr(34) & ")' " _
                    & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/icon_toolbox.gif' " _
                    & " alt='Configure " & Replace(strCSContentDs, "'", "&#39;") & "' name='imgHelp' TabIndex='125' />")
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
        'Added By Vinay Kumar Rai -------------15/Dec/2014---------------------------
        '----------------------------------Logistic Details--------------------------

        Public Sub DisplayPOItemLogisticDetails()

            Dim strValue, arrOPVal(), arrItemVal(), arrIPVal(), arrPalletVal(), arrIPMargin(), arrIPNo(), arrOPMargin() As String
            arrOPVal = Split(dtHdr.Rows(0).Item("OPDescr"), "x")
            If arrOPVal.Length < 4 Then ReDim Preserve arrOPVal(3)

            arrItemVal = Split(dtHdr.Rows(0).Item("IDimn"), "x")
            If arrItemVal.Length < 4 Then ReDim Preserve arrItemVal(3)

            arrIPVal = Split(dtHdr.Rows(0).Item("IPDimn"), "x")
            If arrIPVal.Length < 4 Then ReDim Preserve arrIPVal(3)

            arrPalletVal = Split(dtHdr.Rows(0).Item("PalletDimn"), "x")
            If arrPalletVal.Length < 4 Then ReDim Preserve arrPalletVal(3)

            arrIPMargin = Split(dtHdr.Rows(0).Item("IPMargin"), "x")
            If arrIPMargin.Length < 4 Then ReDim Preserve arrIPMargin(3)

            arrIPNo = Split(dtHdr.Rows(0).Item("IPNo"), "x")
            If arrIPNo.Length < 4 Then ReDim Preserve arrIPNo(3)

            arrOPMargin = Split(dtHdr.Rows(0).Item("OPMargin"), "x")
            If arrOPMargin.Length < 4 Then ReDim Preserve arrOPMargin(3)

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "LogisticVoyage")
            ' ================= Outer Table ===========================================================================
            Response.Write("<table name='exHdrLogisticVoyage' id='exHdrLogisticVoyage' " _
                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                " onclick='ShowTree(" & Chr(34) & "LogisticVoyage" & Chr(34) & ")' " & _
                " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                        & "/sysImages/" & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                " name='exImgLogisticVoyage' id='exImgLogisticVoyage' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='2' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='Logistic' name='Logistic' class='questext2 Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "LogisticVoyage" & Chr(34) & ")'>")
            Response.Write("Logistic Details")
            Response.Write("</a></td>")

            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>&nbsp;")

            If Not String.IsNullOrEmpty(strpRowID) Then
                Response.Write("<a class='AncHomePage XXSmall' href='javascript:UpdatePOLogistic()'>Update PO Logistic</a>&nbsp;")
            End If

            '------cHANGE---vinay----------
            If intMode > 0 And Trim(strpRowID) <> "" And Trim(dtHdr.Rows(0).Item("SRID")) <> "" Then
                Response.Write("<a class='AncHomePage XXSmall' href='javascript:jsRefreshLogisticDetails(" & Chr(34) & Trim(dtHdr.Rows(0).Item("SRID")) & Chr(34) & ")'>Refresh</a>")
            End If
            Response.Write("&nbsp;</td>")

            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver BorderLeftWhite'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "LogisticVoyage" & Chr(34) & ")' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr id='exLogisticVoyage' name='exLogisticVoyage' " _
                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderRightSilver silver'>")
            ' ================= Inner Table ===========================================================================
            Response.Write("<table cellpadding='1' cellspacing='0' border='0' width='100%' class='silver'>")


            Dim blnLoadability As Boolean = False '---------Check point-vinay

            ' ===== Heading ============================================================
            ' --- Row 1 --------------------------------------------
            Response.Write("<tr class='' height='26'>")
            Response.Write("<td nowrap align='center' valign='middle' rowspan='3' width='10%' class='BorderTopSilver Bold XXSmall'>")
            Response.Write("<a id='Logistics' class='questext2 Bold SmallCaps' href='#Top'>Logistics</a>")
            Response.Write("</td>")
            Response.Write("<td nowrap align='center' valign='middle' rowspan='3' width='15%' class='BorderLeftSilver BorderTopSilver Bold XXSmall'>&nbsp;Description&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' colspan='5' width='30%' class='BorderLeftSilver BorderTopSilver Bold XXSmall'>&nbsp;Dimensions</td>")
            Response.Write("<td nowrap align='center' valign='middle' rowspan='3' colspan='2' width='2%' class='BorderLeftSilver BorderTopSilver Bold XXSmall'>&nbsp;Barcode&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver Bold XXSmall'>&nbsp;Weight&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' rowspan='3' width='1%' class='BorderLeftSilver BorderTopSilver Bold XXSmall'>&nbsp;CFM/CBM&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' rowspan='3' width='1%' class='BorderLeftSilver BorderTopSilver Bold XXSmall'>&nbsp;Qty&nbsp;</td>")
            'Vinay  If blnLoadability Then  Response.Write("<td nowrap align='center' valign='middle' rowspan='3' width='1%' class='BorderLeftSilver BorderTopSilver Bold XXSmall'>&nbsp;Loadability&nbsp;<br />&nbsp;" & Trim(dtHdr.Rows(0).Item("Container")) & "&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' colspan='2' rowspan='3' width='40%' class='BorderLeftSilver BorderTopSilver Bold XXSmall'>&nbsp;Voyage&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------

            ' --- Row 2 --------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap align='center' valign='middle' colspan='5' width='30%' class='BorderLeftSilver BorderTopSilver questext2 XXSmall'>")
            Response.Write("<input type=radio id='rdOPDimn' name='rdOPDimn' value='0' " & IIf(Val(arrOPVal(0)) = 0, " checked ", "") & " " & IIf(intMode > 0, " onclick='SetDimnRadio(document.Form1.rdOPDimn[0])' ", " disabled ") & " TabIndex='151' />")
            Response.Write("<a class='questext' " & IIf(intMode > 0, "href='javascript:SetDimnRadio(document.Form1.rdOPDimn[0])'", "") & " />inches</a>")
            Response.Write("&nbsp;")
            Response.Write("<input type=radio id='rdOPDimn' name='rdOPDimn' value='0' " & IIf(Val(arrOPVal(0)) = 1, " checked ", "") & " " & IIf(intMode > 0, " onclick='SetDimnRadio(document.Form1.rdOPDimn[1])' ", " disabled ") & " TabIndex='152' />")
            Response.Write("<a class='questext' " & IIf(intMode > 0, "href='javascript:SetDimnRadio(document.Form1.rdOPDimn[1])'", "") & " />cms</a>")
            Response.Write("&nbsp;")
            'Response.Write("<input type=radio id='rdOPDimn' name='rdOPDimn' value='0' " & IIf(Val(arrOPVal(0)) = 2, " checked ", "") & " " & IIf(intMode > 0, " onclick='SetDimnRadio(document.Form1.rdOPDimn[2])' ", " disabled ") & " TabIndex='152' />")
            'Response.Write("<a class='questext' " & IIf(intMode > 0, "href='javascript:SetDimnRadio(document.Form1.rdOPDimn[2])'", "") & " />mm</a>")
            Response.Write("&nbsp;</td>")

            Response.Write("<td nowrap rowspan='2' align='center' valign='middle' width='10%' class='BorderLeftSilver BorderTopSilver questext2 XXSmall'>")
            Response.Write("<input type=radio id='rdOLPWt' name='rdOLPWt' value='0' " & IIf(dtHdr.Rows(0).Item("LWeightUnit") = 0, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & "  onclick='javascript:SetRadioLabel(document.Form1.rdOLPWt[0], document.Form1.hdLWeightUnit)'' TabIndex='153' />")
            Response.Write("<a class='questext' " & IIf(intMode > 0, "href='javascript:SetRadioLabel(document.Form1.rdOPWt[0], document.Form1.hdLWeightUnit)'", "") & " />Kgs</a>")
            Response.Write("&nbsp;")
            Response.Write("<input type=radio id='rdOLPWt' name='rdOLPWt' value='1' " & IIf(dtHdr.Rows(0).Item("LWeightUnit") = 1, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & "  onclick='javascript:SetRadioLabel(document.Form1.rdOLPWt[1], document.Form1.hdLWeightUnit)'' TabIndex='154' />")
            Response.Write("<a class='questext' " & IIf(intMode > 0, "href='javascript:SetRadioLabel(document.Form1.rdOPWt[1], document.Form1.hdLWeightUnit)'", "") & " />Lbs</a>")
            Response.Write("<input type='hidden' id='hdLWeightUnit' name='hdLWeightUnit' value='" & dtHdr.Rows(0).Item("LWeightUnit") & "' >")
            Response.Write("&nbsp;</td>")

            Response.Write("</tr>")
            ' ------------------------------------------------------

            ' --- Row 3 --------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap align='center' valign='middle' width='9%' class='BorderLeftSilver Bold XXSmall'>&nbsp;L&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='Bold XXSmall'>x</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='9%' class='Bold XXSmall'>&nbsp;W&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='Bold XXSmall'>x</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='9%' class='Bold XXSmall'>&nbsp;H&nbsp;</td>")

            ' Response.Write("<td nowrap align='center' valign='middle' width='2%' class='BorderLeftSilver XXSmall'>&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------
            ' ==========================================================================

            ' ===== Item ===============================================================
            Response.Write("<tr>")
            Response.Write("<td nowrap align='left' valign='middle' width='10%' class='BorderTopSilver XXSmall Bold'>Item</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='20%' class='BorderLeftSilver BorderTopSilver XXSmall'>")
            Response.Write("<input type='text' id='txtIDescr' name='txtIDescr' value='" & Replace(dtHdr.Rows(0).Item("IDescr"), "'", "&#39;") & "' " & IIf(intMode > 0, "", "readonly") & " class='InputBorder XXSmall' style='width:100%' TabIndex='162' />")
            Response.Write("</td>")

            Response.Write("<td nowrap align='center' valign='middle' width='9%' class='BorderLeftSilver BorderTopSilver questext2 XXSmall'>")
            Response.Write("<input type='text' id='txtIDimn0' name='txtIDimn0' value='" & Format(Val(arrItemVal(1)), "##0.##") & "' " & IIf(intMode > 0, " onchange='CalcItemCBM()' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='163' />")
            Response.Write("</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderTopSilver questext2 XXSmall'>x</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='9%' class='BorderTopSilver questext2 XXSmall'>")
            Response.Write("<input type='text' id='txtIDimn1' name='txtIDimn1' value='" & Format(Val(arrItemVal(2)), "##0.##") & "' " & IIf(intMode > 0, " onchange='CalcItemCBM()' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='164' />")
            Response.Write("</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderTopSilver XXSmall'>x</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='9%' class='BorderTopSilver questext2 XXSmall'>")
            Response.Write("<input type='text' id='txtIDimn2' name='txtIDimn2' value='" & Format(Val(arrItemVal(3)), "##0.##") & "' " & IIf(intMode > 0, " onchange='CalcItemCBM()' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='165' />")
            Response.Write("<input type='hidden' id='txtIDimn' name='txtIDimn' value='" & dtHdr.Rows(0).Item("IDimn") & "' />")
            Response.Write("</td>")

            Response.Write("<td nowrap align='right' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver'>")

            Response.Write("<input type='text' id='txtItemBarCode' name='txtItemBarCode' value='" & Replace(dtHdr.Rows(0).Item("BarCodeCaption"), "'", "&#039;") & "' " & IIf(intMode > 0, " onchange='CopyFieldValue(document.Form1.txtItemBarCode, document.Form1.txtBarCodeCaption)' ", "readonly") & " class='InputBorder XXSmall' maxlength='10' style='width:40px;text-align:right' TabIndex='167' />")
            Response.Write("</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeft BorderTopSilver questext2'>")
            Response.Write("<input type='text' id='txtItemBarCodeValue' name='txtItemBarCodeValue' value='" & Replace(Trim(dtHdr.Rows(0).Item("UPCNo")), "'", "&#39;") & "' " & IIf(intMode > 0, " onchange='CopyFieldValue(document.Form1.txtItemBarCodeValue, document.Form1.txtUPC)' ", "readonly") & " class='InputBorder XXSmall' maxlength='50' style='width:90px;text-align:left' TabIndex='168' />")
            Response.Write("</td>")

            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver questext2'>")
            Response.Write("<input type='text' id='txtLWeight' name='txtLWeight' value='" & Format(dtHdr.Rows(0).Item("LWeight"), "##0.###") & "' " & IIf(intMode > 0, " onblur='checkNumeric(this,0)' ", "readonly") & " class='InputBorder XXSmall' style='width:90px;text-align:right' TabIndex='169' />")
            Response.Write("</td>")

            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver questext2'>")
            Response.Write("<input type='text' id='txtLCBM' name='txtLCBM' value='" & Format(dtHdr.Rows(0).Item("LCBM"), "##0.####") & "' " & IIf(intMode > 0, " onchange='OnChangeItemCBM()' ", "readonly") & " class='InputBorder XXSmall' style='width:70px;text-align:right' TabIndex='170' />")
            Response.Write("</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver questext2'>&nbsp;</td>")

            If blnLoadability Then
                Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver questext2'>") ' 
                Response.Write("<input type='text' id='txtItQtyContainer' name='txtItQtyContainer' value='" & Format(dtHdr.Rows(0).Item("ItQtyContainer"), "##0.##") & "' " & IIf(intMode > 0, " onchange='OnLoadabilityItemQtyChange()' ", "readonly") & " class='InputBorder XXSmall' style='width:60px;text-align:right' TabIndex='171' />")
                Response.Write("</td>")
            End If

            Response.Write("<td nowrap align='left' valign='middle' width='2%' class='BorderLeftSilver BorderTopSilver questext2 XXSmall'>")
            Response.Write("&nbsp;<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "175" & Chr(34) & ")'>Ship Via</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='38%' class='BorderLeft BorderTopSilver BorderRightSilver questext2 XXSmall'>")
            Response.Write(FrontObject.FillHTMLComboGenDef("cboShipVia", "175", Trim(dtHdr.Rows(0).Item("ShipModeID")), intMode > 0, "", "", "", "[not selected]", ""))
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ==========================================================================

            ' -- IP Margin ---------------------------------------------
            'vinay
            If intPackCalculation > 0 Then

                Response.Write("<tr>")
                Response.Write("<td nowrap align='right' valign='middle' width='10%' class='BorderLeftSilver XXSmall'>Margin&nbsp;</td>")
                Response.Write("<td nowrap align='center' valign='middle' width='20%' class='BorderLeftSilver XXSmall'>&nbsp;</td>")

                Response.Write("<td nowrap align='center' valign='middle' width='9%' class='BorderLeftSilver questext2 XXSmall'>")
                Response.Write("<input type='text' id='txtIPMargin0' name='txtIPMargin0' value='" & Format(Val(arrIPMargin(1)), "##0.##") & "' " & IIf(intMode > 0, " onchange='OnChangeItemMargin()' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='129' />")
                Response.Write("</td>")
                Response.Write("<td nowrap align='center' valign='middle' width='1%' class='questext2 XXSmall'>x</td>")
                Response.Write("<td nowrap align='left' valign='middle' width='9%' class='questext2 XXSmall'>")
                Response.Write("<input type='text' id='txtIPMargin1' name='txtIPMargin1' value='" & Format(Val(arrIPMargin(2)), "##0.##") & "' " & IIf(intMode > 0, " onchange='OnChangeItemMargin()' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='129' />")
                Response.Write("</td>")
                Response.Write("<td nowrap align='center' valign='middle' width='1%' class='XXSmall'>x</td>")
                Response.Write("<td nowrap align='left' valign='middle' width='9%' class='questext2 XXSmall'>")
                Response.Write("<input type='text' id='txtIPMargin2' name='txtIPMargin2' value='" & Format(Val(arrIPMargin(3)), "##0.##") & "' " & IIf(intMode > 0, " onchange='OnChangeItemMargin()' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='129' />")
                Response.Write("<input type='hidden' id='txtIPMargin' name='txtIPMargin' value='" & Trim(dtHdr.Rows(0).Item("IPMargin")) & "' />")
                Response.Write("</td>")

                Response.Write("<td nowrap align='right' valign='middle' width='1%' class='BorderLeftSilver'>&nbsp;</td>")
                Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeft questext2'>&nbsp;</td>")
                Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver questext2'>&nbsp;</td>")
                Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver questext2'>&nbsp;</td>")
                Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver questext2'>&nbsp;</td>")

                If blnLoadability Then
                    Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver questext2'>&nbsp;</td>") ' 
                End If

                Response.Write("<td nowrap align='left' valign='middle' width='2%' class='BorderLeftSilver questext2 XXSmall'>&nbsp;</td>")
                Response.Write("<td nowrap align='left' valign='middle' width='38%' class='BorderLeft BorderRightSilver questext2 XXSmall'>&nbsp;</td>")

                Response.Write("</tr>")
            End If
            ' -- End - IP Margin ---------------------------------------


            ' ===== Inner Pack =========================================================
            Response.Write("<tr>")
            Response.Write("<td nowrap align='left' valign='middle' width='10%' class='BorderLeftSilver BorderTopSilver XXSmall Bold'>Inner Pack</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='20%' class='BorderLeftSilver BorderTopSilver XXSmall'>")
            Response.Write("<input type='text' id='txtIPDescr' name='txtIPDescr' value='" & Replace(dtHdr.Rows(0).Item("IPDescr"), "'", "&#39;") & "' " & IIf(intMode > 0, "", "readonly") & " class='InputBorder XXSmall' style='width:100%' TabIndex='172' />")
            Response.Write("</td>")

            Response.Write("<td nowrap align='center' valign='middle' width='9%' class='BorderLeftSilver BorderTopSilver questext2 XXSmall'>")
            Response.Write("<input type='text' id='txtIPDimn0' name='txtIPDimn0' value='" & Format(Val(arrIPVal(1)), "##0.##") & "' " & IIf(intMode > 0 AndAlso intPackCalculation < 1, " onchange='CalcInnerPackCBM()' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='173' />")
            Response.Write("</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderTopSilver questext2 XXSmall'>x</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='9%' class='BorderTopSilver questext2 XXSmall'>")
            Response.Write("<input type='text' id='txtIPDimn1' name='txtIPDimn1' value='" & Format(Val(arrIPVal(2)), "##0.##") & "' " & IIf(intMode > 0 AndAlso intPackCalculation < 1, " onchange='CalcInnerPackCBM()' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='174' />")
            Response.Write("</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderTopSilver XXSmall'>x</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='9%' class='BorderTopSilver questext2 XXSmall'>")
            Response.Write("<input type='text' id='txtIPDimn2' name='txtIPDimn2' value='" & Format(Val(arrIPVal(3)), "##0.##") & "' " & IIf(intMode > 0 AndAlso intPackCalculation < 1, " onchange='CalcInnerPackCBM()' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='175' />")
            Response.Write("<input type='hidden' id='txtIPDimn' name='txtIPDimn' value='" & dtHdr.Rows(0).Item("IPDimn") & "' />")
            Response.Write("</td>")

            Response.Write("<td nowrap align='right' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver'>")
            Response.Write("<input type='text' id='txtInnerBarCode' name='txtInnerBarCode' value='" & IIf(Trim(dtHdr.Rows(0).Item("InnerBarCode")) = "", "BarCode", Replace(Trim(dtHdr.Rows(0).Item("InnerBarCode")), "'", "&#39;")) & "' " & IIf(intMode > 0, "", "readonly") & " class='InputBorder XXSmall' maxlength='10' style='width:40px;text-align:right' TabIndex='176' />")
            Response.Write("</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeft BorderTopSilver questext2'>")
            Response.Write("<input type='text' id='txtInnerBarCodeValue' name='txtInnerBarCodeValue' value='" & Replace(Trim(dtHdr.Rows(0).Item("InnerBarCodeValue")), "'", "&#39;") & "' " & IIf(intMode > 0, "", "readonly") & " class='InputBorder XXSmall' maxlength='50' style='width:90px;text-align:left' TabIndex='177' />")
            Response.Write("</td>")

            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver questext2'>")
            Response.Write("<input type='text' id='txtIWt' name='txtIWt' value='" & Format(dtHdr.Rows(0).Item("IPWt"), "##0.###") & "' " & IIf(intMode > 0, " onblur='checkNumeric(this,0)' ", "readonly") & " class='InputBorder XXSmall' style='width:90px;text-align:right' TabIndex='178' />")
            Response.Write("</td>")

            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver questext2'>")
            Response.Write("<input type='text' id='txtICBM' name='txtICBM' value='" & Format(dtHdr.Rows(0).Item("IPCBM"), "##0.####") & "' " & IIf(intMode > 0, " onchange='OnChangeInnerPackCBM()' ", "readonly") & " class='InputBorder XXSmall' style='width:70px;text-align:right' TabIndex='179' />")
            Response.Write("</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver questext2'>")

            'Changes Done By AMIT TIWARI On 18-Mar-2015 Added a parameter in function OnLoadabilityRowQtyChange for Calculating Total Master Pack Quantity For AC Brothers
            Response.Write("<input type='text' id='txtIQty' name='txtIQty' value='" & Format(dtHdr.Rows(0).Item("IPQty"), "##0") & "' " & IIf(intMode > 0, " onchange='CalcLoadability(this, document.Form1.txtIPQtyContainer, " & intPackCalculation & ")' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:right' TabIndex='180' />")
            Response.Write("</td>")

            If blnLoadability Then
                Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver questext2'>")
                Response.Write("<input type='text' id='txtIPQtyContainer' name='txtIPQtyContainer' value='" & Format(IIf(dtHdr.Rows(0).Item("IPQty") > 0, dtHdr.Rows(0).Item("ItQtyContainer") / dtHdr.Rows(0).Item("IPQty"), 0), "##0.##") & "' readonly class='InputBorder XXSmall Bold silver' style='width:60px;text-align:right' TabIndex='499' />")
                Response.Write("</td>")
            End If

            Response.Write("<td nowrap align='left' valign='middle' width='2%' class='BorderLeftSilver BorderTop XXSmall questext2'>")
            Response.Write("&nbsp;<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "177" & Chr(34) & ")'>Port of Loading</a>&nbsp;")
            Response.Write("<input type='button' id='btnPortofLoadingSelected' name='btnPortofLoadingSelected' value='' style='width:0px; Height:0px; display:none' onclick='PortofLoadingSelected()' />")
            Response.Write("<input type='hidden' id='txtPortofLoading2' name='txtPortofLoading2' value='' />")
            Response.Write("<input type='hidden' id='hdPortofLoadingID' name='hdPortofLoadingID' value='" & dtHdr.Rows(0).Item("PortofLoadingID") & "' />")
            Response.Write("</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='38%' class='BorderLeft BorderTop BorderRightSilver questext2'>")
            Response.Write("<input type='text' id='txtPortofLoading' name='txtPortofLoading' value='" & dtHdr.Rows(0).Item("PortofLoading") & "' readonly class='InputNoBorder questext2 silver' style='width:86%' TabIndex='355' />")
            If intMode <> 0 Then
                strValue = "jsOpenHelp('240','txtPortofLoading2','hdPortofLoadingID','btnPortofLoadingSelected')"
                Response.Write("<img style='cursor: pointer' onclick=javascript:" & strValue & " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' name='imgHelp' TabIndex='356'>")
            End If
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ==========================================================================

            ' -- Inner Nos. And OP Margin ------------------------------
            If intPackCalculation > 0 Then
                Response.Write("<tr>")
                Response.Write("<td nowrap align='right' valign='middle' width='10%' class='BorderLeftSilver XXSmall'>No.&nbsp;</td>")
                Response.Write("<td nowrap align='center' valign='middle' width='20%' class='BorderLeftSilver XXSmall'>&nbsp;</td>")

                Response.Write("<td nowrap align='center' valign='middle' width='9%' class='BorderLeftSilver questext2 XXSmall'>")
                Response.Write("<input type='text' id='txtIPNo0' name='txtIPNo0' value='" & Format(Val(arrIPNo(1)), "##0.##") & "' " & IIf(intMode > 0, " onchange='OnChangeInnerPackMargin()' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='179' />")
                Response.Write("</td>")
                Response.Write("<td nowrap align='center' valign='middle' width='1%' class='questext2 XXSmall'>x</td>")
                Response.Write("<td nowrap align='left' valign='middle' width='9%' class='questext2 XXSmall'>")
                Response.Write("<input type='text' id='txtIPNo1' name='txtIPNo1' value='" & Format(Val(arrIPNo(2)), "##0.##") & "' " & IIf(intMode > 0, " onchange='OnChangeInnerPackMargin()' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='179' />")
                Response.Write("</td>")
                Response.Write("<td nowrap align='center' valign='middle' width='1%' class='XXSmall'>x</td>")
                Response.Write("<td nowrap align='left' valign='middle' width='9%' class='questext2 XXSmall'>")
                Response.Write("<input type='text' id='txtIPNo2' name='txtIPNo2' value='" & Format(Val(arrIPNo(3)), "##0.##") & "' " & IIf(intMode > 0, " onchange='OnChangeInnerPackMargin()' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='179' />")
                Response.Write("<input type='hidden' id='txtIPNo' name='txtIPNo' value='" & Trim(dtHdr.Rows(0).Item("IPNo")) & "' />")
                Response.Write("</td>")

                Response.Write("<td nowrap align='right' valign='middle' width='1%' class='BorderLeftSilver'>&nbsp;</td>")
                Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeft questext2'>&nbsp;</td>")
                Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver questext2'>&nbsp;</td>")
                Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver questext2'>&nbsp;</td>")
                Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver questext2'>&nbsp;</td>")

                If blnLoadability Then
                    Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver questext2'>&nbsp;</td>") ' 
                End If

                Response.Write("<td nowrap align='left' valign='middle' width='2%' class='BorderLeftSilver questext2 XXSmall'>&nbsp;</td>")
                Response.Write("<td nowrap align='left' valign='middle' width='38%' class='BorderLeft BorderRightSilver questext2 XXSmall'>&nbsp;</td>")

                Response.Write("</tr>")

                Response.Write("<tr>")
                Response.Write("<td nowrap align='right' valign='middle' width='10%' class='BorderLeftSilver XXSmall'>Margin&nbsp;</td>")
                Response.Write("<td nowrap align='center' valign='middle' width='20%' class='BorderLeftSilver XXSmall'>&nbsp;</td>")

                Response.Write("<td nowrap align='center' valign='middle' width='9%' class='BorderLeftSilver questext2 XXSmall'>")
                Response.Write("<input type='text' id='txtOPMargin0' name='txtOPMargin0' value='" & Format(Val(arrOPMargin(1)), "##0.##") & "' " & IIf(intMode > 0, " onchange='OnChangeInnerPackMargin()' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='179' />")
                Response.Write("</td>")
                Response.Write("<td nowrap align='center' valign='middle' width='1%' class='questext2 XXSmall'>x</td>")
                Response.Write("<td nowrap align='left' valign='middle' width='9%' class='questext2 XXSmall'>")
                Response.Write("<input type='text' id='txtOPMargin1' name='txtOPMargin1' value='" & Format(Val(arrOPMargin(2)), "##0.##") & "' " & IIf(intMode > 0, " onchange='OnChangeInnerPackMargin()' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='179' />")
                Response.Write("</td>")
                Response.Write("<td nowrap align='center' valign='middle' width='1%' class='XXSmall'>x</td>")
                Response.Write("<td nowrap align='left' valign='middle' width='9%' class='questext2 XXSmall'>")
                Response.Write("<input type='text' id='txtOPMargin2' name='txtOPMargin2' value='" & Format(Val(arrOPMargin(3)), "##0.##") & "' " & IIf(intMode > 0, " onchange='OnChangeInnerPackMargin()' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='179' />")
                Response.Write("<input type='hidden' id='txtOPMargin' name='txtOPMargin' value='" & Trim(dtHdr.Rows(0).Item("OPMargin")) & "' />")
                Response.Write("</td>")

                Response.Write("<td nowrap align='right' valign='middle' width='1%' class='BorderLeftSilver'>&nbsp;</td>")
                Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeft questext2'>&nbsp;</td>")
                Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver questext2'>&nbsp;</td>")
                Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver questext2'>&nbsp;</td>")
                Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver questext2'>&nbsp;</td>")

                If blnLoadability Then
                    Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver questext2'>&nbsp;</td>") ' 
                End If

                Response.Write("<td nowrap align='left' valign='middle' width='2%' class='BorderLeftSilver questext2 XXSmall'>&nbsp;</td>")
                Response.Write("<td nowrap align='left' valign='middle' width='38%' class='BorderLeft BorderRightSilver questext2 XXSmall'>&nbsp;</td>")

                Response.Write("</tr>")
            End If
            ' -- End - Inner Nos. And OP Margin ------------------------

            ' ===== Master Pack ========================================================
            Response.Write("<tr>")
            Response.Write("<td nowrap align='left' valign='middle' width='10%' class='BorderLeftSilver BorderTopSilver XXSmall Bold'>Master Pack</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='20%' class='BorderLeftSilver BorderTopSilver XXSmall'>")
            Response.Write(FrontObject.FillHTMLComboSysData("cboMPType", "40", "", Trim(dtHdr.Rows(0).Item("MPType")), intMode > 0, "", "", "", "[not selected]"))
            Response.Write("</td>")

            Response.Write("<td nowrap align='center' valign='middle' width='9%' class='BorderLeftSilver BorderTopSilver questext2 XXSmall'>")
            Response.Write("<input type='text' id='txtOPDimn0' name='txtOPDimn0' value='" & Format(Val(arrOPVal(1)), "##0.##") & "' " & IIf(intMode > 0 AndAlso intPackCalculation < 1, " onchange='CalcMasterPackCBM();calculateCBM();' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='182' />")
            Response.Write("</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderTopSilver questext2 XXSmall'>x</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='9%' class='BorderTopSilver questext2 XXSmall'>")
            Response.Write("<input type='text' id='txtOPDimn1' name='txtOPDimn1' value='" & Format(Val(arrOPVal(2)), "##0.##") & "' " & IIf(intMode > 0 AndAlso intPackCalculation < 1, " onchange='CalcMasterPackCBM();calculateCBM();' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='183' />")
            Response.Write("</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderTopSilver XXSmall'>x</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='9%' class='BorderTopSilver questext2 XXSmall'>")
            Response.Write("<input type='text' id='txtOPDimn2' name='txtOPDimn2' value='" & Format(Val(arrOPVal(3)), "##0.##") & "' " & IIf(intMode > 0 AndAlso intPackCalculation < 1, " onchange='CalcMasterPackCBM();calculateCBM();' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='184' />")
            Response.Write("<input type='hidden' id='txtODescr' name='txtODescr' value='" & dtHdr.Rows(0).Item("OPDescr") & "' />")
            Response.Write("</td>")

            Response.Write("<td nowrap align='right' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver'>")
            Response.Write("<input type='text' id='txtBarCode' name='txtBarCode' value='" & IIf(Trim(dtHdr.Rows(0).Item("MstPackBarCode")) = "", "BarCode", Replace(Trim(dtHdr.Rows(0).Item("MstPackBarCode")), "'", "&#39;")) & "' " & IIf(intMode > 0, "", "readonly") & " class='InputBorder XXSmall' maxlength='10' style='width:40px;text-align:right' TabIndex='185' />")
            Response.Write("</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeft BorderTopSilver questext2'>")
            Response.Write("<input type='text' id='txtBarCodeValue' name='txtBarCodeValue' value='" & Replace(Trim(dtHdr.Rows(0).Item("MstPackBarCodeValue")), "'", "&#39;") & "' " & IIf(intMode > 0, "", "readonly") & " class='InputBorder XXSmall' maxlength='50' style='width:90px;text-align:left' TabIndex='186' />")
            Response.Write("</td>")

            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver questext2'>")
            Response.Write("<input type='text' id='txtOWt' name='txtOWt' value='" & Format(dtHdr.Rows(0).Item("OPWt"), "##0.###") & "' " & IIf(intMode > 0, " onblur='checkNumeric(this,0);calculateCBM();' ", "readonly") & " class='InputBorder XXSmall' style='width:90px;text-align:right' TabIndex='187' />")
            Response.Write("</td>")

            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver questext2'>")
            Response.Write("<input type='text' id='txtOCBM' name='txtOCBM' value='" & Format(dtHdr.Rows(0).Item("OPCBM"), "##0.####") & "' " & IIf(intMode > 0, " onchange='CalcItemCBMFromOPQty(1); CalcStyleCSCost_Freight(3);' ", "readonly") & " onblur='CalcStyleCSCost_Freight(3);' class='InputBorder XXSmall' style='width:70px;text-align:right' TabIndex='188' />")
            Response.Write("</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver questext2'>")
            Response.Write("<input type='text' id='txtOQty' name='txtOQty' value='" & Format(dtHdr.Rows(0).Item("OPQty"), "##0") & "' " & IIf(intMode > 0, " onchange='CalcItemCBMFromOPQty(2); CalcStyleCSCost_Freight(4);calculateCBM();' ", "readonly") & " onblur='CalcStyleCSCost_Freight(4);' class='InputBorder XXSmall' style='width:40px;text-align:right' TabIndex='189' />")
            Response.Write("</td>")

            If blnLoadability Then
                Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver questext2'>")
                Response.Write("<input type='text' id='txtOPQtyContainer' name='txtOPQtyContainer' value='" & Format(IIf(dtHdr.Rows(0).Item("OPQty") > 0, dtHdr.Rows(0).Item("ItQtyContainer") / dtHdr.Rows(0).Item("OPQty"), 0), "##0.##") & "' readonly class='InputBorder XXSmall Bold silver' style='width:60px;text-align:right' TabIndex='499' />")
                Response.Write("</td>")
            End If

            Response.Write("<td nowrap align='left' valign='middle' width='2%' class='BorderLeftSilver BorderTop questext2 XXSmall'>")
            'vinay 'If dtShipTo.Rows.Count < 1 Then
            Response.Write("&nbsp;<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "177" & Chr(34) & ")'>Port of Discharge</a>&nbsp;")
            'Else : Response.Write("&nbsp;")
            'End If
            Response.Write("<input type='button' id='btnPortofDischargeSelected' name='btnPortofDischargeSelected' value='' style='width:0px; Height:0px; display:none' onclick='PortofDischargeSelected()' />")
            Response.Write("<input type='hidden' id='hdPortofDischargeID' name='hdPortofDischargeID' value='" & dtHdr.Rows(0).Item("PortofDischargeID") & "' />")
            Response.Write("</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='38%' class='BorderLeft BorderTop BorderRightSilver questext2 XXSmall'>")
            Response.Write("<input type='text' id='txtPortofDischarge' name='txtPortofDischarge' value='" & dtHdr.Rows(0).Item("PortofDischarge") & "' readonly class='InputNoBorder questext2 silver' style='width:86%; ' TabIndex='361' />")
            'vinay If intMode <> 0 And dtShipTo.Rows.Count < 1 Then
            strValue = "jsOpenHelp('240','txtPortofDischarge','hdPortofDischargeID','btnPortofDischargeSelected')"
            Response.Write("<img style='cursor: pointer' onclick=javascript:" & strValue & " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' name='imgHelp' TabIndex='356'>")
            'vinay End If
            Response.Write("</tr>")
            ' ==========================================================================

            ' ===== Pallet =============================================================
            Response.Write("<tr>")
            Response.Write("<td nowrap align='left' valign='middle' width='10%' class='BorderLeftSilver BorderTopSilver XXSmall Bold'>Pallet</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='20%' class='BorderLeftSilver BorderTopSilver XXSmall'>")
            Response.Write("<input type='text' id='txtPalletDescr' name='txtPalletDescr' value='" & Replace(dtHdr.Rows(0).Item("PalletDescr"), "'", "&#39;") & "' " & IIf(intMode > 0, "", "readonly") & " class='InputBorder XXSmall' style='width:100%' TabIndex='191' />")
            Response.Write("</td>")

            Response.Write("<td nowrap align='center' valign='middle' width='9%' class='BorderLeftSilver BorderTopSilver questext2 XXSmall'>")
            Response.Write("<input type='text' id='txtPalletDimn0' name='txtPalletDimn0' value='" & Format(Val(arrPalletVal(1)), "##0.##") & "' " & IIf(intMode > 0, " onchange='CalcPalletCBM()' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='192' />")
            Response.Write("</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderTopSilver questext2 XXSmall'>x</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='9%' class='BorderTopSilver questext2 XXSmall'>")
            Response.Write("<input type='text' id='txtPalletDimn1' name='txtPalletDimn1' value='" & Format(Val(arrPalletVal(2)), "##0.##") & "' " & IIf(intMode > 0, " onchange='CalcPalletCBM()' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='193' />")
            Response.Write("</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderTopSilver XXSmall'>x</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='9%' class='BorderTopSilver questext2 XXSmall'>")
            Response.Write("<input type='text' id='txtPalletDimn2' name='txtPalletDimn2' value='" & Format(Val(arrPalletVal(3)), "##0.##") & "' " & IIf(intMode > 0, " onchange='CalcPalletCBM()' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:center' TabIndex='194' />")
            Response.Write("<input type='hidden' id='txtPalletDimn' name='txtPalletDimn' value='" & dtHdr.Rows(0).Item("PalletDimn") & "' />")
            Response.Write("</td>")

            Response.Write("<td nowrap align='right' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver'>")
            Response.Write("<input type='text' id='txtPalletBarCode' name='txtPalletBarCode' value='" & IIf(Trim(dtHdr.Rows(0).Item("PalletBarCode")) = "", "BarCode", Replace(Trim(dtHdr.Rows(0).Item("PalletBarCode")), "'", "&#39;")) & "' " & IIf(intMode > 0, "", "readonly") & " class='InputBorder XXSmall' maxlength='10' style='width:40px;text-align:right' TabIndex='195' />")
            Response.Write("</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeft BorderTopSilver questext2'>")
            Response.Write("<input type='text' id='txtPalletBarCodeValue' name='txtPalletBarCodeValue' value='" & Replace(Trim(dtHdr.Rows(0).Item("PalletBarCodeValue")), "'", "&#39;") & "' " & IIf(intMode > 0, "", "readonly") & " class='InputBorder XXSmall' maxlength='50' style='width:90px;text-align:left' TabIndex='196' />")
            Response.Write("</td>")

            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver questext2'>")
            Response.Write("<input type='text' id='txtPalletWt' name='txtPalletWt' value='" & Format(dtHdr.Rows(0).Item("PalletWt"), "##0.###") & "' " & IIf(intMode > 0, " onblur='checkNumeric(this,0)' ", "readonly") & " class='InputBorder XXSmall' style='width:90px;text-align:right' TabIndex='197' />")
            Response.Write("</td>")

            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver questext2'>")
            Response.Write("<input type='text' id='txtPalletCBM' name='txtPalletCBM' value='" & Format(dtHdr.Rows(0).Item("PalletCBM"), "##0.####") & "' " & IIf(intMode > 0, " onchange='OnChangePalletCBM()' ", "readonly") & " class='InputBorder XXSmall' style='width:70px;text-align:right' TabIndex='198' />")
            Response.Write("</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver questext2'>")
            Response.Write("<input type='text' id='txtPalletQty' name='txtPalletQty' value='" & Format(dtHdr.Rows(0).Item("PalletQty"), "##0") & "' " & IIf(intMode > 0, " onchange='CalcLoadability(this, document.Form1.txtPalletQtyContainer)' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:right' TabIndex='199' />")
            Response.Write("</td>")

            If blnLoadability Then
                Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver questext2'>")
                Response.Write("<input type='text' id='txtPalletQtyContainer' name='txtPalletQtyContainer' value='" & Format(IIf(dtHdr.Rows(0).Item("PalletQty") > 0, dtHdr.Rows(0).Item("ItQtyContainer") / dtHdr.Rows(0).Item("PalletQty"), 0), "##0.##") & "' readonly class='InputBorder XXSmall Bold silver' style='width:60px;text-align:right' TabIndex='499' />")
                Response.Write("</td>")
            End If

            Response.Write("<td nowrap align='left' valign='middle' width='2%' class='BorderLeftSilver BorderSilver questext2 XXSmall'>")
            'vinay  If dtShipTo.Rows.Count < 1 Then
            Response.Write("&nbsp;Destination&nbsp;")
            'vinay Else : Response.Write("&nbsp;")
            'vinay  End If
            Response.Write("</td>")

            Response.Write("<td nowrap align='left' valign='middle' width='38%' class='BorderLeft BorderSilver BorderRightSilver questext2 XXSmall'>")
            Response.Write("<input id='txtDestination' name='txtDestination' type='text' maxLength='100' value='" & dtHdr.Rows(0).Item("Destination") & "' " & IIf(intMode > 0, " ", " readonly ") & " class='InputBorder questext2' style='width:98%; ' TabIndex='365' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            If blnContainerCapacity Then

                '--------------------Container Loadabily by Vinay Kumar Rai--------------------------
                Response.Write("<tr>")
                Response.Write("<td colspan='17'><Div><table>")
                Response.Write("<tr>")
                Response.Write("<td nowrap align='left' valign='middle' width='7%' class='BorderTopSilver BorderLeftSilver XXSmall Bold'>20 FT Min</td>")
                Response.Write("<td nowrap align='left' valign='middle' width='9%' class='BorderLeft BorderSilver BorderRightSilver questext2 XXSmall'>")
                Response.Write("<input id='txt20min' name='txt20min' type='text' maxLength='100' readonly value='" & Format(dtHdr.Rows(0).Item("Min_20Ft"), "##0") & "' class='InputBorder questext2' style='width:98%; ' TabIndex='366' />")
                Response.Write("</td>")
                Response.Write("<td nowrap align='left' valign='middle' width='7%' class='BorderTopSilver BorderLeftSilver XXSmall Bold'>20 FT Max</td>")
                Response.Write("<td nowrap align='left' valign='middle' width='9%' class='BorderLeft BorderSilver BorderRightSilver questext2 XXSmall'>")
                Response.Write("<input id='txt20max' name='txt20max' type='text' maxLength='100' readonly value='" & Format(dtHdr.Rows(0).Item("Max_20Ft"), "##0") & "' class='InputBorder questext2' style='width:98%; ' TabIndex='367' />")
                Response.Write("</td>")
                Response.Write("<td nowrap align='left' valign='middle' width='7%' class='BorderTopSilver BorderLeftSilver XXSmall Bold'>40 FT Min</td>")
                Response.Write("<td nowrap align='left' valign='middle' width='9%' class='BorderLeft BorderSilver BorderRightSilver questext2 XXSmall'>")
                Response.Write("<input id='txt40min' name='txt40min' type='text' maxLength='100' readonly value='" & Format(dtHdr.Rows(0).Item("Min_40Ft"), "##0") & "'  class='InputBorder questext2' style='width:98%; ' TabIndex='368' />")
                Response.Write("</td>")
                Response.Write("<td nowrap align='left' valign='middle' width='7%' class='BorderTopSilver BorderLeftSilver XXSmall Bold'>40 FT Max</td>")
                Response.Write("<td nowrap align='left' valign='middle' width='9%' class='BorderLeft BorderSilver BorderRightSilver questext2 XXSmall'>")
                Response.Write("<input id='txt40max' name='txt40max' type='text' maxLength='100' readonly value='" & Format(dtHdr.Rows(0).Item("Max_40Ft"), "##0") & "'  class='InputBorder questext2' style='width:98%; ' TabIndex='369' />")
                Response.Write("</td>")
                Response.Write("<td nowrap align='left' valign='middle' width='7%' class='BorderTopSilver BorderLeftSilver XXSmall Bold'>40 FT HQ Min</td>")
                Response.Write("<td nowrap align='left' valign='middle' width='9%' class='BorderLeft BorderSilver BorderRightSilver questext2 XXSmall'>")
                Response.Write("<input id='txt40hcmin' name='txt40hcmin' type='text' maxLength='100' readonly value='" & Format(dtHdr.Rows(0).Item("Min_40Ft_HC"), "##0") & "'  class='InputBorder questext2' style='width:98%; ' TabIndex='370' />")
                Response.Write("</td>")
                Response.Write("<td nowrap align='left' valign='middle' width='7%' class='BorderTopSilver BorderLeftSilver XXSmall Bold'>40 FT HQ Max</td>")
                Response.Write("<td nowrap align='left' valign='middle' width='9%' class='BorderLeft BorderSilver BorderRightSilver questext2 XXSmall'>")
                Response.Write("<input id='txt40hcmax' name='txt40hcmax' type='text' maxLength='100' readonly value='" & Format(dtHdr.Rows(0).Item("Max_40Ft_HC"), "##0") & "'  class='InputBorder questext2' style='width:98%; ' TabIndex='371' />")
                Response.Write("</td>")
                Response.Write("</tr>")
                Response.Write("</table></Div></td>")
                Response.Write("</tr>")

                '=============================CBM Blance Added by Vinay Rai====================================
                Response.Write("<tr>")
                Response.Write("<td colspan='17'><Div><table>")
                Response.Write("<tr>")
                Response.Write("<td nowrap align='left' valign='middle' width='7%' class='BorderTopSilver BorderLeftSilver XXSmall Bold'>BALANCE CBM (20 FT)</td>")
                Response.Write("<td nowrap align='left' valign='middle' width='9%' class='BorderLeft BorderSilver BorderRightSilver questext2 XXSmall'>")
                Response.Write("<input id='txt20BlncCBM' name='txt20BlncCBM' type='text' maxLength='100' readonly value='" & dtHdr.Rows(0).Item("CbmBlnc_20") & "' class='InputBorder questext2' style='width:98%; ' TabIndex='366' />")
                Response.Write("</td>")
                Response.Write("<td nowrap align='left' valign='middle' width='7%' class='BorderTopSilver BorderLeftSilver XXSmall Bold'>BALANCE CBM (40 FT)</td>")
                Response.Write("<td nowrap align='left' valign='middle' width='9%' class='BorderLeft BorderSilver BorderRightSilver questext2 XXSmall'>")
                Response.Write("<input id='txt40BlncCBM' name='txt40BlncCBM' type='text' maxLength='100' readonly value='" & dtHdr.Rows(0).Item("CbmBlnc_40") & "' class='InputBorder questext2' style='width:98%; ' TabIndex='367' />")
                Response.Write("</td>")
                Response.Write("</tr>")
                Response.Write("</table></Div></td>")
                Response.Write("</tr>")

            End If
            ' ==========================================================================
            Response.Write("</table>")
            ' ======== End - Inner Table ==============================================================================

            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            ' ======== End - Logistics ================================================================================

        End Sub

        '----------------------------------Logistic Details--------------------------
        '----------------------------------------------------------------------------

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
                " Left Join sysData22 sysCal On sysCal.GenID = '04' AND sysCal.MainID = '00'  " & _
                "               AND sysCal.SubID = mm.CalFormulaID " & _
                " Left Join GenMst gdUnit On gdUnit.pGenRowID = mm.PurchUnitID " & _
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
#End Region

#Region " Script "
        Protected Function BuildClientSideScript_StyleCostSheet() As String
            If Trim(strpRowID) = "" Or Not blnViewCostsheet Or IsSet <> 0 Then Return ""
            Dim strSomeScript As String

            strSomeScript = ""
            '' ---- Display Component List ------------------------------------------
            strSomeScript &= BuildClientSideScript_StyleCostSheet_Component("StyleCostsheetMaterial", 1) & vbNewLine
            strSomeScript &= BuildClientSideScript_StyleCostSheet_Component("StyleCostsheetProduction", 2) & vbNewLine
            strSomeScript &= BuildClientSideScript_StyleCostSheet_Component("StyleCostsheetVendorsOverhead", 8) & vbNewLine
            strSomeScript &= BuildClientSideScript_StyleCostSheet_Component("StyleCostsheetExportsOverhead", 9) & vbNewLine
            '' ----------------------------------------------------------------------

            '' ---- Save Style Cost -------------------------------------------------
            strSomeScript &= "function StyleCostsheet_Save() {" & vbNewLine
            strSomeScript &= "   var strCS = '';" & vbNewLine
            strSomeScript &= "   _gsSomeError = 0;" & vbNewLine
            strSomeScript &= "   strCS1 = StyleCostsheetMaterial_Save();" & vbNewLine
            strSomeScript &= "   if(!IsBlank(strCS1)) strCS += ((strCS=='') ? '' : '~') + strCS1; " & vbNewLine & vbNewLine

            strSomeScript &= "   strCS1 = StyleCostsheetProduction_Save();" & vbNewLine
            strSomeScript &= "   if(!IsBlank(strCS1)) strCS += ((strCS=='') ? '' : '~') + strCS1; " & vbNewLine & vbNewLine

            strSomeScript &= "   strCS1 = StyleCostsheetVendorsOverhead_Save();" & vbNewLine
            strSomeScript &= "   if(!IsBlank(strCS1)) strCS += ((strCS=='') ? '' : '~') + strCS1; " & vbNewLine & vbNewLine

            strSomeScript &= "   strCS1 = StyleCostsheetExportsOverhead_Save();" & vbNewLine
            strSomeScript &= "   if(!IsBlank(strCS1)) strCS += ((strCS=='') ? '' : '~') + strCS1; " & vbNewLine & vbNewLine

            strSomeScript &= "   if(_gsSomeError > 0) return false;" & vbNewLine & vbNewLine

            strSomeScript &= "   SetValueByID('hdStyleCostSheet_Save','',strCS); " & vbNewLine
            strSomeScript &= "   return true;" & vbNewLine
            strSomeScript &= "}" & vbNewLine
            '' ----------------------------------------------------------------------

            '' ---- Calculate Style Cost --------------------------------------------
            strSomeScript &= "function CalcStyleCSCost(sCSType) {" & vbNewLine
            strSomeScript &= "   var dblT=0;" & vbNewLine
            strSomeScript &= "   SetValueByID('txtCSCost'+ sCSType,'',getNumeric(GetValueByID('txtCSCost'+ sCSType)));" & vbNewLine
            strSomeScript &= "   dblT += getNumeric(GetValueByID('txtCSCost1'));" & vbNewLine
            strSomeScript &= "   dblT += getNumeric(GetValueByID('txtCSCost2'));" & vbNewLine
            strSomeScript &= "   SetValueByID('txtCSDirectCostPerUnit','',dblT);" & vbNewLine
            strSomeScript &= "   StyleCostsheetVendorsOverhead_CalcOverheadsComponentValue(0, 8, -1);" & vbNewLine
            strSomeScript &= "   CalcStyleCSCost_Freight(0); " & vbNewLine
            strSomeScript &= "}" & vbNewLine

            strSomeScript &= "function CalcStyleCSCost_Freight(sCSType) {"

            If blnFreight Then
                strSomeScript &= "   var TAmount=0,Amt=0; " & vbNewLine
                strSomeScript &= "   var CSCostPerUnit=getNumeric(GetValueByID('txtCSCostPerUnit')) ;" & vbNewLine
                strSomeScript &= "   var CSCost9=getNumeric(GetValueByID('txtCSCost9')) ;" & vbNewLine
                strSomeScript &= "   var OCBM=getNumeric(GetValueByID('txtOCBM')) ;" & vbNewLine
                strSomeScript &= "   var OQty=getNumeric(GetValueByID('txtOQty')) ;" & vbNewLine
                strSomeScript &= "   var FreightAmt=getNumeric(GetValueByID('txtFreight')) ;" & vbNewLine
                strSomeScript &= "   var CSPricePerUnit=getNumeric(GetValueByID('txtCSPricePerUnit')) ;" & vbNewLine
                strSomeScript &= "   if(getNumeric(OQty)>0) {  TAmount=((getNumeric(OCBM)*getNumeric(FreightAmt))/OQty); }" & vbNewLine
                strSomeScript &= "   SetValueByID('txtCSFreight','',TAmount);" & vbNewLine
                strSomeScript &= "   SetValueByID('txtCSPricePerUnit','',getNumeric(CSCostPerUnit)+getNumeric(CSCost9)+getNumeric(TAmount));" & vbNewLine
            End If

            strSomeScript &= "}" & vbNewLine
            '' ----------------------------------------------------------------------

            strSomeScript &= "CalcStyleCSCost(1);" & vbNewLine
            strSomeScript &= "CalcStyleCSCost(2);" & vbNewLine
            strSomeScript &= "CalcStyleCSCost_Freight(1);" & vbNewLine
            Return strSomeScript
        End Function
        Protected Function BuildClientSideScript_StyleCostSheet_Component(ByVal strCSID As String, ByVal intCSType As Int16) As String
            If Trim(strpRowID) = "" Or Not blnViewCostsheet Or IsSet <> 0 Then Return ""
            Dim intCSLoop As Integer
            Dim sScript_CS, strFilterString As String
            Dim drCS() As DataRow
            Dim dblTotalCSValue, dblCSPer As Double

            strFilterString = "ComponentType = " & intCSType & ""
            dblTotalCSValue = FrontObject.ComputeDataTable(dtCostsheet, "Sum(ComponentValue)", strFilterString)
            sScript_CS = "// -------- " & strCSID & " --------------------------------" & vbNewLine
            '' ---------- Initialize Grid ------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude(strCSID & "JS", "Scripts/" & strCSID & ".js")
            sScript_CS &= strCSID & "_setVars(" & IIf(blnEditCostsheet, 2, 0) & "," & CommonFxn.User.ScreenType & "," _
                & "" & Format(intCSType, "0") & "," & Format(IsBOMColorSizeApplicability, "0") & "," & Chr(34) & Trim(strOptionID) & Chr(34) & IIf(Format(intCSType, "0") = 1, "," & Chr(34) & Trim(dtHdr.Rows(0).Item("BaseMatID")) & Chr(34), "") & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            ' '' ---------- Display Rows ---------------------------------------------------------------------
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
            If intCSType < 2 Then sScript_CS &= "StyleCostsheetMaterial_UpdateStyleCostsheetMaterial();" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Set Index ------------------------------------------------------------------------
            sScript_CS &= strCSID & "_SetIndex(" & strCSID & "_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------
            sScript_CS &= "// ---------------------------------------------------------" & vbNewLine

            Return sScript_CS
        End Function
        'Public Function GetStyleCostSheet(ByVal strCSID As String, ByVal intCSType As Int16) As String
        '    If Trim(strpRowID) = "" Or Not blnViewCostsheet Or IsSet <> 0 Then Return ""
        '    Dim dr0CS() As DataRow
        '    Dim strSQL, strSomeScript As String
        '    strSomeScript = ""
        '    ' ---- Check If Base Material exists --------------------------------------------------
        '    If intCSType = 1 And blnEditCostsheet And Trim(dtHdr.Rows(0).Item("BaseMatID")) <> "" Then
        '        dr0CS = dtCostsheet.Select("ComponentType = " & intCSType & " And ComponentID = '" & Trim(dtHdr.Rows(0).Item("BaseMatID")) & "' ")
        '        If dr0CS.Length < 1 Then
        '            strSQL = " Select '' As CSRowID, 1 As ComponentType, 0 As SeqNo," & _
        '                " Rate = ISNULL((Select Top 1 rt.Rate From RateList rt Where rt.MaterialID = mm.pRowID Order by rt.EffectiveDate Desc),0)," & _
        '                " 1 As Consumption, 0 As numVal1, 0 As ComponentValue, 0 As ComponentValueModified, 0 As ComponentFormula, '' As AddOnInfo, " & _
        '                " mm.pRowID As ComponentID, ISNULL(mm.ItemDescr,'') as ComponentDescr," & _
        '                " ISNULL(Convert(int,mm.ItemTypeID),0) As ItemTypeID, ISNULL(mm.ItemNo,'') as ItemNo," & _
        '                " ISNULL(mm.CategoryID,'') As CategoryID, ISNULL(catg.CategoryName,'') as CategoryDs," & _
        '                " ISNULL(gdCatg.numVal1,0) As IsColor, ISNULL(gdCatg.numVal2,0) as IsSize," & _
        '                " " & _
        '                " '' As ColorID, '' As ColorDs, 0 As MaterialWidth," & _
        '                " ISNULL(mm.PurchUnitID,'') As UnitID," & _
        '                " UnitDs = (Case When lTrim(rTrim(ISNULL(gdUnit.Abbrv,''))) <> '' Then lTrim(rTrim(ISNULL(gdUnit.Abbrv,''))) Else lTrim(rTrim(ISNULL(gdUnit.MainDescr,''))) End)," & _
        '                " 0 as recDirty, 0 As IsIncluded" & _
        '                " From vwMaterialMst mm" & _
        '                " Inner Join CategoryMst catg On catg.CategoryID = mm.CategoryID" & _
        '                " Inner Join GenMst gdCatg On gdCatg.pGenRowID = catg.CategoryID" & _
        '                " Left Join GenMst gdUnit On gdUnit.pGenRowID = mm.PurchUnitID" & _
        '                " Where mm.pRowID = '" & Trim(dtHdr.Rows(0).Item("BaseMatID")) & "' "
        '            dr0CS = CommonFxn.GetData(strSQL).Tables(0).Select("1=1")
        '            If dr0CS.Length > 0 Then dr0CS(0).Item("ComponentValue") = dr0CS(0).Item("Rate")
        '            strSomeScript &= StyleCostSheet_AddItem(strCSID, intCSType, dr0CS)
        '        End If
        '    End If
        '    ' -------------------------------------------------------------------------------------

        '    dr0CS = dtCostsheet.Select("ComponentType = " & intCSType & "", "ItemTypeID, SeqNo")
        '    strSomeScript &= StyleCostSheet_AddItem(strCSID, intCSType, dr0CS)
        '    Return strSomeScript
        'End Function
#End Region

#Region " Save "
        Private Function SaveStyleCostsheet() As Boolean
            Dim i As Integer
            Dim strQry, strItemCSRowID, strNewColorID As String

            strItemCSRowID = ""
            ' --- Save Style Costsheet -----------------------------------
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
                        strItemCSRowID = CommonFxn.GenerateNewID("ItemCostsheet")
                        strQry = "INSERT INTO ItemCostsheet (pRowID, LocID, ItemID, ComponentType, SeqNo, " & _
                            " MaterialID, ComponentID, ColorID, MaterialWidth, AddOnInfo, ComponentFormula, " & _
                            " ComponentValueModified, Rate, BaseConsumption, WastePage, Consumption, ComponentValue, numVal1, numVal2, numVal3, " & _
                            " PackType, CalFormulaID, CalFormulaL, CalFormulaW, CalFormulaH, CalFormulaNo, Weight, " & _
                            " recDirty, recEnable, recAddUser, recAddDt, recUser, recDt) " & _
                            " VALUES ( '" & strItemCSRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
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
                        If Val(dtCostsheet.Rows(i).Item("ComponentType")) = 1 Then If Not SaveStyleCostsheetColorSizeDetails(strpRowID, strItemCSRowID, dtCostsheet.Rows(i)) Then Return False
                    End If
                Else
                    strItemCSRowID = Trim(dtCostsheet.Rows(i).Item("CSRowID"))
                    If Val(dtCostsheet.Rows(i).Item("IsIncluded")) > 0 Then
                        strQry = "UPDATE ItemCostsheet SET" & _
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
                            " Where ItemID = '" & Trim(strpRowID) & "' " & _
                            "       And ComponentType = " & Val(dtCostsheet.Rows(i).Item("ComponentType")) & " " & _
                            "       And pRowID = '" & Trim(strItemCSRowID) & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                        If Val(dtCostsheet.Rows(i).Item("ComponentType")) = 1 Then If Not SaveStyleCostsheetColorSizeDetails(strpRowID, strItemCSRowID, dtCostsheet.Rows(i)) Then Return False
                    Else
                        If Val(dtCostsheet.Rows(i).Item("ComponentType")) = 1 Then If Not SaveStyleCostsheetColorSizeDetails(strpRowID, strItemCSRowID, dtCostsheet.Rows(i), False) Then Return False
                        strQry = "Delete ItemCostsheet " & _
                            " Where ItemID = '" & Trim(strpRowID) & "' " & _
                            "       And ComponentType = " & Val(dtCostsheet.Rows(i).Item("ComponentType")) & " " & _
                            "       And pRowID = '" & Trim(strItemCSRowID) & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    End If
                End If
            Next
            ' ------------------------------------------------------------

            ' --- Update Style Info --------------------------------------
            strQry = " Update ItemMst set " & _
                " Cost1 = " & dtHdr.Rows(0).Item("Cost1") & ", " & _
                " Cost2 = " & dtHdr.Rows(0).Item("Cost2") & ", " & _
                " Cost8 = " & dtHdr.Rows(0).Item("Cost8") & ", " & _
                " Cost9 = " & dtHdr.Rows(0).Item("Cost9") & ", " & _
                " Cost10 = " & dtHdr.Rows(0).Item("Cost10") & " " & _
                " Where pRowID = '" & strpRowID & "'"
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            ' ------------------------------------------------------------

            ' --- Update POTnA -------------------------------------------
            If Trim(strMaterialIDs) <> "" Then
                strQry = Trim(strpRowID) & "~" & Trim(strMaterialIDs) & "~" & CommonFxn.User.ID
                If CommonFxn.ExecuteSP("POTna_ProcessConsumption", "@ItemID~@MaterialIDs~@recUser", strQry) < 0 Then Return False
            End If
            ' ------------------------------------------------------------

            Return True
        End Function
        Private Function SaveStyleCostsheetColorSizeDetails(ByVal sItemID As String, ByVal sItemCSRowID As String, ByVal drCostsheet As DataRow, Optional ByVal bMaintainDetails As Boolean = True) As Boolean
            Dim iRow, iCol As Integer
            Dim sSql, aRow(), aCol(), aSz() As String

            If Val(drCostsheet.Item("ComponentType")) <> 1 Then Return True

            ' --- Delete Existing Data -----------------------------------
            sSql = "Delete ItemCostsheetColorSizeDetails " & _
                " Where ItemID = '" & Trim(sItemID) & "' " & _
                "       And ItemCSRowID = '" & Trim(sItemCSRowID) & "' "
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
#End Region

#Region " Get "
        'Get Customer Department Wise Freight and OVerheads----------------------By Deepak(2 Jan 2015)
        Private Function GetStyleCostsheetCustomer(ByVal AssoHeader_ID As String, ByVal AssoDepartment_ID As String) As Boolean
            Dim SQuery As String
            If AssoHeader_ID = "" Or AssoDepartment_ID = "" Then Return False
            SQuery = "Select '' As CSRowID,ComponentType,SeqNo,ComponentValue As Rate,"
            SQuery &= "0 As BaseConsumption,0 As WastePage, 0 As Consumption,0 As numVal1,0 As numVal2,0 As numVal3,"
            SQuery &= "(Case When ComponentFormula=1 Then ComponentValue Else 0 End) ComponentValue,0 As ComponentValueModified,ComponentFormula,'' As AddOnInfo,"
            SQuery &= "ISNULL(ComponentID, '') As ComponentID,Isnull(Gen.MainDescr,'') As ComponentDescr,"
            SQuery &= "0 As ItemTypeID, '' as ItemNo, '' As CategoryID, '' As CategoryDs, 0 As IsColor, 0 as IsSize,Convert(varchar(max),'') As ColorSizeDetails, "
            SQuery &= " '' As ColorID, '' as ColorDs,0 As MaterialWidth, -1 As PackType, '' As UnitID, '' As UnitDs,  '' As CalFormulaID, '' As CalFormulaDs, "
            SQuery &= " 0 As CalFormulaL, 0 As CalFormulaW, 0 As CalFormulaH, 0 As CalFormulaNo,  0 As Weight, 0 as recDirty, 1 As IsIncluded  "
            SQuery &= " From  AssoOverHead "
            SQuery &= " Left Join GenMst Gen on Gen.pGenRowID=ISNULL(AssoOverHead.ComponentID, '') And Gen.GenID in ('120', '125') "
            SQuery &= " Where AssoHeader_ID='" & AssoHeader_ID & "' And AssoDepartment_ID='" & AssoDepartment_ID & "' And AssoOverHead.ComponentType in (8,9)"
            SQuery &= "          " & Chr(253) & "            "

            SQuery &= "Select Isnull(Freights,0) As FreightAmt from AssoDepartment   Where pRowID='" & AssoDepartment_ID & "' "
            ds = CommonFxn.GetData(SQuery)

            If IsNothing(ds) Then Return False

            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~91")) > 0 And ds.Tables.Count > 1 Then
                FrontObject.SetValueToDataRow(dtHdr.Rows(0), "FreightAmt", Val(ds.Tables(1).Rows(0).Item("FreightAmt")), True)
            End If

            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~81")) < 1 Then Return False

            dtCostsheet = ds.Tables(0)
            If dtCostsheet.Rows.Count < 1 Then Return False
            Return True
        End Function
        Private Function GetStyleCostsheet() As Boolean
            Dim drDtl(), drNewRow As DataRow
            Dim arrVal(), arrRowVal() As String
            Dim intCounter1 As Integer
            Dim blnCSDirty As Boolean

            strMaterialIDs = ""

            If Trim(Request("hdStyleCostSheet_Save")) = "" Then Return False

            arrRowVal = Split(Trim(Request("hdStyleCostSheet_Save")), "~")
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
            blnCSDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Cost10", Val(Request("txtCSFreight")), blnCSDirty)
            Return blnCSDirty
        End Function
#End Region

#End Region

#Region " Stock Level "

#Region " Load "
        Public Sub LoadStockLevel()
            Dim intLoop As Integer
            Dim strSQL As String

            '-------- Load Stock Level -------------------------------------
            strSQL = " Select stkLvl.pRowID, stkLvl.MinStock, " & _
              " ISNULL(stkLvl.ColorID,'') As ColorID, ISNULL(gdColor.MainDescr,'') As ColorName, " & _
              " ISNULL(stkLvl.SizeID,'') As SizeID, 0 As recDirty " & _
              " From MaterialStockTable stkLvl " & _
              " Left Join GenMst gdColor On gdColor.pGenRowID = stkLvl.ColorID " & _
              " Where stkLvl.StyleID = '" & Trim(strpRowID) & "' " & _
                " Order by ColorName, SizeID "
            ' ---------------------------------------------------------------

            ' -- Load Sizes if Size Group is Applicable ---------------------
            If IsSize > 0 Then
                strSQL &= "         " & Chr(253) & "            " & _
                    " Select pRowID, SizeGroupDescr As SizeDescr from GenSizeGroupMst " & _
                    " Where GenRowID = '" & dtHdr.Rows(0).Item("SizeGroupID") & "' " & _
                    " Order by SeqNo "
            End If
            ' ---------------------------------------------------------------
            ds = CommonFxn.GetData(strSQL)
            dtStockLevel = ds.Tables(0)

            ' -- Set Min Stock, if Color and Size is Not Applicable ---------
            If IsColor < 1 And IsSize < 1 And dtStockLevel.Rows.Count > 0 Then
                dtHdr.Rows(0).Item("MinStock") = dtStockLevel.Rows(0).Item("MinStock")
                dtHdr.Rows(0).Item("MinStockRowID") = dtStockLevel.Rows(0).Item("pRowID")
            End If
            ' ---------------------------------------------------------------

            ' -- Build Size(s) Combo String ---------------------------------
            strSizeCombo = ""
            If IsSize > 0 And ds.Tables.Count > 1 Then
                For intLoop = 0 To ds.Tables(1).Rows.Count - 1
                    strSizeCombo &= IIf(Trim(strSizeCombo) = "", "", "|") _
                        & Trim(ds.Tables(1).Rows(intLoop).Item("SizeDescr")) & "~" _
                        & Trim(ds.Tables(1).Rows(intLoop).Item("pRowID"))
                Next
                hdStyleSizeList.Value = strSizeCombo
                strSizeCombo = "[Assorted]~" & IIf(Trim(strSizeCombo) = "", "", "|") & strSizeCombo
            End If
            ' ---------------------------------------------------------------
        End Sub
#End Region

#Region " Display "
        Public Sub DisplayStockLevel()
            If IsSet <> 0 Or IsColor + IsSize < 1 Or Trim(strpRowID) = "" Or Not blnViewStockLevel Then Exit Sub

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "StockLevel")
            '================= Stock Level Table ===================================================
            Response.Write("<table name='exHdrStockLevel' id='exHdrStockLevel' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='500px' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "StockLevel" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgStockLevel' id='exImgStockLevel' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='2' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='StockLevel' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "StockLevel" & Chr(34) & ")'>")
            Response.Write("Stock Level")
            If dtStockLevel.Rows.Count > 0 Then Response.Write(" [" & Format(dtStockLevel.Rows.Count, "##,##0") & "]")
            Response.Write("</a></td>")
            Response.Write("<td nowrap id='exStockLevel' name='exStockLevel' align='right' valign='middle' class='BorderTopSilver' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            If intMode <> 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='CallSubmit()'/>")
            Response.Write("<input type='hidden' name='hdStockLevel_AddRowDs' id='hdStockLevel_AddRowDs' />")
            Response.Write("<input type='hidden' name='hdStockLevel_AddRowID' id='hdStockLevel_AddRowID' />")
            'Response.Write("<input type='hidden' name='hdStockLevel_Save' id='hdStockLevel_Save' />")

            If intMode <> 0 Then
                Response.Write("<input type='button' value='Add' class='InputTopButton AncHomePage' name='btnAddRate' id='btnAddRate' onclick='StockLevel_Add()' />")
            End If
            Response.Write("&nbsp;</td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "StockLevel" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr id='exStockLevel' name='exStockLevel' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderRightSilver silver'>")
            Response.Write("<table id='StockLevel_Table' name='StockLevel_Table' cellspacing='0' cellpadding='2' width='100%' border='0' borderColor='silver'></table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '================= End - Stock Level Table =============================================
        End Sub
        Protected Function BuildClientSideScript_StockLevel() As String
            'If IsSet <> 0 Or IsColor + IsSize < 1 Or Trim(strpRowID) = "" Or Not blnViewStockLevel Or IsNothing(dtStockLevel) Then Return ""
            If IsSet <> 0 Or Trim(strpRowID) = "" Or Not blnViewStockLevel Or IsNothing(dtStockLevel) Then Return ""

            Dim strSomeScript, strRowID, strColorID, strColorName, strSizeID, strMinStock As String
            Dim intCount As Integer
            strSomeScript = "" : strRowID = "" : strColorID = "" : strColorName = "" : strSizeID = "" : strMinStock = ""

            '' ---------- Initialize JS --------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("StockLevelJS", "Scripts/StockLevel.js")
            strSomeScript &= "StockLevel_setVars(" & IIf(blnEditStockLevel, 2, 0) & ", " & CommonFxn.User.ScreenType & ", " & _
                            "" & IsColor & "," & IsSize & ",'" & Replace(strSizeCombo, "'", "&#39;") & "');" & vbNewLine
            '' --------------------------------------------------------------------------------------------- 

            '' ---------- Add Items ------------------------------------------------------------------------
            For intCount = 0 To dtStockLevel.Rows.Count - 1
                strRowID = Trim(dtStockLevel.Rows(intCount).Item("pRowID"))
                strColorID = Trim(dtStockLevel.Rows(intCount).Item("ColorID"))
                strColorName = Replace(Trim(dtStockLevel.Rows(intCount).Item("ColorName")), "'", "&#39;")
                strSizeID = Trim(dtStockLevel.Rows(intCount).Item("SizeID"))
                strMinStock = Format(dtStockLevel.Rows(intCount).Item("MinStock"), "####0.####")
                strSomeScript &= "StockLevel_addItem('" & strRowID & "','" & strColorID & "','" & strColorName & "','" & strSizeID & "','" & strMinStock & "');" & vbNewLine
            Next
            If intCount < 1 Then strSomeScript &= "StockLevel_Add();" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "StockLevel_SetIndex(StockLevel_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetColorID(ByVal strColorDescr As String) As String
            FrontObject = New FrontCommon(HttpContext.Current.Session("CommonFxn"))
            GetColorID = FrontObject.MapGenDef("010", strColorDescr)
        End Function
#End Region

#Region " Save "
        Private Function SaveStockLevel() As Boolean
            Dim i As Integer
            Dim strQry, strNewRowID, strNewColorID As String

            strNewRowID = ""
            For i = 0 To dtStockLevel.Rows.Count - 1
                If IsColor > 0 And Trim(dtStockLevel.Rows(i).Item("ColorID")) = "" And Trim(dtStockLevel.Rows(i).Item("ColorName")) <> "" Then
                    strNewColorID = ""
                    If Not FrontObject.SaveGenDef("010", "Color", Trim(dtStockLevel.Rows(i).Item("ColorName")), strNewColorID) Then Return False
                    dtStockLevel.Rows(i).Item("ColorID") = strNewColorID
                End If

                If Trim(dtStockLevel.Rows(i).Item("pRowID")) = "" Or intMode = 1 Then
                    If Val(dtStockLevel.Rows(i).Item("MinStock")) > 0 Then      ' Insert
                        strNewRowID = CommonFxn.GenerateNewID("MaterialStockTable")
                        strQry = "Insert into MaterialStockTable (pRowID, LocID,StyleID, ColorID, SizeID, MinStock, " & _
                            " recEnable, recDirty, recUser) " & _
                            " Values ( '" & strNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & strpRowID & "', " & _
                            " " & IIf(IsColor > 0 And Trim(dtStockLevel.Rows(i).Item("ColorID")) <> "", "'" & Trim(dtStockLevel.Rows(i).Item("ColorID")) & "'", "null") & ", " & _
                            " " & IIf(IsSize > 0 And Trim(dtStockLevel.Rows(i).Item("SizeID")) <> "", "'" & Trim(dtStockLevel.Rows(i).Item("SizeID")) & "'", "null") & ", " & _
                            " " & Val(dtStockLevel.Rows(i).Item("MinStock")) & ", " & _
                            " 1, 1,'" & CommonFxn.User.ID & "') "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    End If
                Else
                    If Val(dtStockLevel.Rows(i).Item("MinStock")) > 0 Then      ' Update
                        strQry = "Update MaterialStockTable set " & _
                            " ColorID = " & IIf(IsColor > 0 And Trim(dtStockLevel.Rows(i).Item("ColorID")) <> "", "'" & Trim(dtStockLevel.Rows(i).Item("ColorID")) & "'", "null") & ", " & _
                            " SizeID = " & IIf(IsSize > 0 And Trim(dtStockLevel.Rows(i).Item("SizeID")) <> "", "'" & Trim(dtStockLevel.Rows(i).Item("SizeID")) & "'", "null") & ", " & _
                            " MinStock = " & Val(dtStockLevel.Rows(i).Item("MinStock")) & ", " & _
                            " recDirty=1, recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " Where pRowID = '" & dtStockLevel.Rows(i).Item("pRowID") & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    Else                                                        ' Delete
                        strQry = "Delete MaterialStockTable " & _
                           " Where pRowID = '" & dtStockLevel.Rows(i).Item("pRowID") & "' And StyleID = '" & strpRowID & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    End If
                End If
            Next
            Return True
        End Function
#End Region

#Region " Get "
        Private Function GetStockLevel() As Boolean
            Dim drDtl(), drNewRow As DataRow
            Dim arrVal(), arrRowVal() As String
            Dim intCounter1 As Integer

            If Trim(Request("hdStockLevel_Save")) = "" Then Return False

            arrRowVal = Split(Trim(Request("hdStockLevel_Save")), "~")
            If IsNothing(arrRowVal) Then Return False

            For intCounter1 = 0 To arrRowVal.Length - 1
                arrVal = Split(arrRowVal(intCounter1), "|")
                If arrVal.Length < 5 Then ReDim Preserve arrVal(4)

                ' drDtl = dtStockLevel.Select("ColorID='" & Trim(arrVal(2)) & "' And SizeID='" & Trim(arrVal(3)) & "' ")
                drDtl = dtStockLevel.Select("pRowID='" & Trim(arrVal(0)) & "' ")
                If drDtl.Length < 1 Then
                    drNewRow = dtStockLevel.NewRow()
                    drNewRow.Item("pRowID") = ""
                    drNewRow.Item("ColorName") = Trim(arrVal(1))
                    drNewRow.Item("ColorID") = Trim(arrVal(2))
                    drNewRow.Item("SizeID") = Trim(arrVal(3))
                    drNewRow.Item("MinStock") = Val(arrVal(4))
                    drNewRow.Item("recDirty") = 1
                    dtStockLevel.Rows.Add(drNewRow)
                    GetStockLevel = True
                Else
                    If drDtl(0).Item("ColorID") <> Trim(arrVal(2)) _
                            Or drDtl(0).Item("SizeID") <> Trim(arrVal(3)) _
                            Or drDtl(0).Item("MinStock") <> Val(arrVal(4)) Then
                        drDtl(0).Item("ColorName") = Trim(arrVal(1))
                        drDtl(0).Item("ColorID") = Trim(arrVal(2))
                        drDtl(0).Item("SizeID") = Trim(arrVal(3))
                        drDtl(0).Item("MinStock") = Val(arrVal(4))
                        drDtl(0).Item("recDirty") = 1
                        GetStockLevel = True
                    End If
                End If
            Next
        End Function
#End Region

#End Region

#Region " Rate List "

#Region " Load "
        Private Sub LoadRateList()
            Dim strSQL As String

            '------- Style - Load Rate List --------------------------------
            strSQL = " Select rt.pRowID, rt.EffectiveDate, rt.Rate, 0 As recDirty " & _
                " From RateList rt " & _
                " Where rt.ItemID = '" & Trim(strpRowID) & "' " & _
                " Order by rt.EffectiveDate Desc "
            '---------------------------------------------------------------
            ds = CommonFxn.GetData(strSQL)
            dtRateList = ds.Tables(0)
        End Sub
#End Region

#Region " Display "
        Public Sub DisplayRateList()
            If Trim(strpRowID) = "" Or Not blnViewRateList Then Exit Sub

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "RateList")
            '================= Rate List Table ===================================================
            Response.Write("<table name='exHdrRateList' id='exHdrRateList' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='400px' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "RateList" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgRateList' id='exImgRateList' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='2' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='RateList' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "RateList" & Chr(34) & ")'>")
            Response.Write("Rate List")
            If dtRateList.Rows.Count > 0 Then Response.Write(" [" & Format(dtRateList.Rows.Count, "##,##0") & "]")
            Response.Write("</a></td>")
            Response.Write("<td nowrap id='exRateList' name='exRateList' align='right' valign='middle' class='BorderTopSilver' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            If intMode <> 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='CallSubmit()'/>")
            Response.Write("<input type='hidden' id='hdRateList_Save' name='hdRateList_Save' />")
            If intMode <> 0 Then
                Response.Write("<input type='button' value='Add' class='InputTopButton AncHomePage' name='btnAddRate' id='btnAddRate' onclick='RateList_Add()' />")
            End If
            Response.Write("&nbsp;</td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "RateList" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr id='exRateList' name='exRateList' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderRightSilver silver'>")
            Response.Write("<table name='RateList_Table' id='RateList_Table' cellspacing='0' cellpadding='2' width='100%' border='0' borderColor='silver'></table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '================= End - Rate List Table =============================================
        End Sub
        Protected Function BuildClientSideScript_RateList() As String
            If Trim(strpRowID) = "" Or Not blnViewRateList Or IsNothing(dtRateList) Then Return ""

            Dim strSomeScript, strRowID, strEffectiveDate, strRate As String
            Dim intCount As Integer
            strSomeScript = "" : strRowID = "" : strEffectiveDate = "" : strRate = ""

            '' ---------- Initialize JS --------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("RateListJS", "Scripts/RateList.js")
            strSomeScript &= "RateList_setVars(" & IIf(blnEditRateList, 2, 0) & ", " & CommonFxn.User.ScreenType & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Add Items ------------------------------------------------------------------------
            For intCount = 0 To dtRateList.Rows.Count - 1
                strRowID = Trim(dtRateList.Rows(intCount).Item("pRowID"))
                strEffectiveDate = CommonFxn.DateCheck.DateToString(dtRateList.Rows(intCount).Item("EffectiveDate"), 0)
                strRate = Format(dtRateList.Rows(intCount).Item("Rate"), "###0.00")
                strSomeScript &= "RateList_addItem('" & strRowID & "', '" & strEffectiveDate & "', '" & strRate & "');" & vbNewLine
            Next

            If intCount < 1 Then strSomeScript &= "RateList_Add();" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "RateList_SetIndex(RateList_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function
#End Region

#Region " Save "
        Private Function SaveRateList() As Boolean
            Dim i As Integer
            Dim strQry, strNewRowID As String

            strNewRowID = ""
            For i = 0 To dtRateList.Rows.Count - 1
                If Trim(dtRateList.Rows(i).Item("pRowID")) = "" Or intMode = 1 Then
                    If Not IsDBNull(dtRateList.Rows(i).Item("EffectiveDate")) And Val(dtRateList.Rows(i).Item("Rate")) > 0 Then    ' Insert
                        strNewRowID = CommonFxn.GenerateNewID("RateList")
                        strQry = "Insert into RateList (pRowID, LocID, ItemID, MaterialID, OperationID, " & _
                            " EffectiveDate, Rate, recEnable, recDirty, recUser) " & _
                            " Values ( '" & strNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & strpRowID & "', null, null, " & _
                            " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtRateList.Rows(i).Item("EffectiveDate"), intDtFormat), intDtFormat) & ", " & _
                            " " & Trim(dtRateList.Rows(i).Item("Rate")) & ", " & _
                            " 1, 1,'" & CommonFxn.User.ID & "') "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                        dtRateList.Rows(i).Item("pRowID") = strNewRowID
                    End If
                Else
                    strNewRowID = dtRateList.Rows(i).Item("pRowID")
                    If Not IsDBNull(dtRateList.Rows(i).Item("EffectiveDate")) And Val(dtRateList.Rows(i).Item("Rate")) > 0 Then  ' Update
                        strQry = "Update RateList set " & _
                            " EffectiveDate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtRateList.Rows(i).Item("EffectiveDate"), intDtFormat), intDtFormat) & ", " & _
                            " Rate = " & Val(dtRateList.Rows(i).Item("Rate")) & ", " & _
                            " recDirty=1, recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " Where pRowID = '" & dtRateList.Rows(i).Item("pRowID") & "' And ItemID = '" & strpRowID & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    Else
                        If dtRateList.Rows(i).Item("pRowID") <> "" Then ' Delete
                            strQry = "Delete RateList " & _
                               " Where pRowID = '" & dtRateList.Rows(i).Item("pRowID") & "' And ItemID = '" & strpRowID & "' "
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                        End If
                    End If
                End If
            Next
            Return True
        End Function
#End Region

#Region " Get "
        Private Function GetRateList() As Boolean
            Dim drDtl(), drNewRow As DataRow
            Dim arrVal(), arrRowVal() As String
            Dim intCounter1 As Integer

            If Trim(Request("hdRateList_Save")) = "" Then Return False

            arrRowVal = Split(Trim(Request("hdRateList_Save")), "~")
            If IsNothing(arrRowVal) Then Return False

            For intCounter1 = 0 To arrRowVal.Length - 1
                arrVal = Split(arrRowVal(intCounter1), "|")
                If arrVal.Length < 4 Then ReDim Preserve arrVal(3)

                drDtl = dtRateList.Select("pRowID='" & Trim(arrVal(0)) & "' ")
                If drDtl.Length = 0 Then
                    drNewRow = dtRateList.NewRow()
                    drNewRow.Item("pRowID") = ""
                    drNewRow.Item("EffectiveDate") = CommonFxn.DateCheck.GetStringToDate(arrVal(1), 0)
                    drNewRow.Item("Rate") = Trim(arrVal(2))
                    drNewRow.Item("recDirty") = 1
                    dtRateList.Rows.Add(drNewRow)
                    GetRateList = True
                Else

                    drDtl(0).Item("EffectiveDate") = CommonFxn.DateCheck.GetStringToDate(arrVal(1), 0)
                    drDtl(0).Item("Rate") = Trim(arrVal(2))
                    drDtl(0).Item("recDirty") = 1
                    GetRateList = True
                End If
            Next
        End Function
#End Region

#End Region

#Region " Hologram Images"
        Private Sub LoadHologramImages()
            Dim strSQL As String
            strSQL = " Select pRowID, Title, ImageName, ImageExtn, 1 as IncludeFlag, 0 As recDirty " & _
                " From ItemMst_HologramImages " & _
                " Where ItemID = '" & strpRowID & "' Order by pRowID "
            ds = CommonFxn.GetData(strSQL)
            dtImage = ds.Tables(0)
        End Sub

        Public Sub DisplayHologramImages()
            Dim strRowID, strDefaultImgRowID, strVal1 As String
            Dim iRow, iCol, iNoOfRow, iNoOfCol, intLoop As Integer

            '' ----- Identify Defualt Image Row ID -----------------------------
            'strDefaultImgRowID = Trim(dtHdr.Rows(0).Item("SRImageRowID"))
            'If Trim(strDefaultImgRowID) = "" AndAlso Not IsNothing(dtImage) AndAlso dtImage.Rows.Count > 0 Then strDefaultImgRowID = Trim(dtImage.Rows(0).Item("pRowID"))
            '' -----------------------------------------------------------------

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
            Response.Write("Hologram Images")
            If Not IsNothing(dtImage) AndAlso dtImage.Rows.Count > 0 Then Response.Write(" [" & Format(dtImage.Rows.Count, "##,##0") & "]")
            Response.Write("</a>")
            Response.Write("</td>")
            Response.Write("<td nowrap width='1%' id='exImageMatrix' name='exImageMatrix' align='right' valign='middle' class='BorderTopSilver' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            If intMode <> 0 And Trim(strpRowID) <> "" Then
                If (Val(dtHdr.Rows(0).Item("Status"))) = 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='callSubmit(0)'/>")
                Response.Write("<input name='btnAddImage' id='btnAddImage' class='InputButton AncHomePage' type='button' value='Add' onclick='javascript:Upload_HologramImageEntry(" & Chr(34) & Chr(34) & ")' >")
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

                        ''-- Set Default ---------------------------------------------------
                        'Response.Write("<td align='right' nowrap valign='top' class='BorderTopSilver' width='10%'>")
                        'Response.Write("<Input type='radio' id='rdImage_Deafult_" & strRowID & "' name='rdImage_Deafult' value = '" & Trim(strRowID) & "' " & _
                        '    " onclick='javascript:SetRadioLabelByID(" & Chr(34) & "rdImage_Deafult" & Chr(34) & "," & Chr(34) & "hdImage_DefaultID" & Chr(34) & "," & Chr(34) & Trim(strRowID) & Chr(34) & ")' " & _
                        '    " " & IIf(Trim(strRowID) = Trim(strDefaultImgRowID), " checked ", "") & "  " & _
                        '    " " & IIf(intMode > 0, " ", " disabled ") & " />")
                        'Response.Write("</td>")
                        '' -----------------------------------------------------------------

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
                                        & "HologramImages\" & Trim(dtImage.Rows(intLoop).Item("ImageName"))
                            strVal1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                                                               "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(strVal1, "/", "!~|") & _
                                                               "&Width=140&Height=140"
                            Response.Write("<img style='cursor: pointer' alt='View Image' onclick='window.open(" & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                                        & "/Output/HologramImages/" & Trim(dtImage.Rows(intLoop).Item("ImageName")) & Chr(34) & ")' src='" & strVal1 & "' />")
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

        Private Function SaveHologramImageDetails() As Boolean
            Dim i As Integer
            Dim strQry As String
            For i = 0 To dtImage.Rows.Count - 1
                If Trim(dtImage.Rows(i).Item("pRowID")) = "" OrElse Val(dtImage.Rows(i).Item("recDirty")) < 1 Then Continue For
                If dtImage.Rows(i).Item("IncludeFlag") > 0 Then
                    strQry = "UPDATE ItemMst_HologramImages SET " & _
                            "   Title = '" & IIf(Trim(dtImage.Rows(i).Item("Title")) = "", "Image " & i + 1, Replace(Trim(dtImage.Rows(i).Item("Title")), "'", "''")) & "',  " & _
                            "   recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " WHERE pRowID = '" & Trim(dtImage.Rows(i).Item("pRowID")) & "' AND ItemID = '" & Trim(strpRowID) & "' "
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorCode2Msg("Could not Update Sample Image Details!")
                        Return False
                    End If
                Else
                    strQry = " DELETE FROM ItemMst_HologramImages " & _
                            "   WHERE pRowID = '" & Trim(dtImage.Rows(i).Item("pRowID")) & "' AND ItemID = '" & Trim(strpRowID) & "' "
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorCode2Msg("Could not Delete Hologram Image!")
                        Return False
                    End If
                End If
            Next
            Return True
        End Function

        Private Function GetHologramImageDetails() As Boolean
            Dim intCount As Integer
            Dim arrRowDetail(), arrDetails(), strDefaultImage As String
            Dim drDetails() As DataRow

            ' ------- GET Image Details ---------------------------------------
            arrRowDetail = Split(Request("hdSaveHologramImages"), "|~!")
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
                        GetHologramImageDetails = True
                    End If
                End If
            Next
            ' -----------------------------------------------------------------

            '' --- Get Default Image -------------------------------------------
            'strDefaultImage = ""
            'drDetails = dtImage.Select("pRowID = '" & Trim(Request("hdImage_DefaultID")) & "' And IncludeFlag > 0")
            'strDefaultImage = IIf(drDetails.Length > 0, Trim(Request("hdImage_DefaultID")), "")
            'If Trim(strDefaultImage) = "" Then
            '    drDetails = dtImage.Select("IncludeFlag > 0")
            '    If drDetails.Length > 0 Then strDefaultImage = drDetails(0)("pRowID")
            'End If
            'FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SRImageRowID", strDefaultImage, False)
            '' -----------------------------------------------------------------
        End Function

        Public Function BuildClientSideScript_HologramImage() As String
            Dim strSomeScript, strVal As String

            strSomeScript = ""
            ' ------- Get Object Values to Save -------------------------------------
            strSomeScript &= " function jsOnSave_HologramImages() { " & vbNewLine
            strSomeScript &= "    var i, sSaveStr='', jFldSep = '!~|', oHdRowID, oTxtDescr, oChkEnable; " & vbNewLine
            If (Not IsNothing(dtImage) AndAlso dtImage.Rows.Count > 0) Then
                strSomeScript &= "   for (i = 0; i < " & dtImage.Rows.Count & "; i++) { " & vbNewLine
                strSomeScript &= "     sSaveStr += (IsBlank(sSaveStr) ? '' : '|~!') " & vbNewLine
                strSomeScript &= "            + GetValueByID('hdImage_RowID_' + i, '') " & vbNewLine
                strSomeScript &= "            + jFldSep + GetValueByID('txtImage_Title_' + i, '')" & vbNewLine
                strSomeScript &= "            + jFldSep + GetValueByID('chkImage_Include_' + i, 'nchk');" & vbNewLine
                strSomeScript &= "    } // for " & vbNewLine
            End If
            strSomeScript &= "    SetValueByID('hdSaveHologramImages','',sSaveStr); " & vbNewLine
            strSomeScript &= "    return true; 	 " & vbNewLine
            strSomeScript &= " } " & vbNewLine
            '------------------------------------------------------------------------

            '------ Upload Multiple Image(s) ----------------------------------------
            strSomeScript &= " function Upload_HologramImageEntry() { " & vbNewLine
            '' ----- Build Param Text ----------------------
            'strVal = "SR No.~" & FrontObject.removeZeros(strpRowID, 3)
            'strVal &= "|Season~" & Trim(dtHdr.Rows(0).Item("SeasonDescr"))
            'strVal &= "|Customer~" & IIf(IsAbbrv AndAlso Trim(dtHdr.Rows(0).Item("CustomerAbbrv")) <> "", Trim(dtHdr.Rows(0).Item("CustomerAbbrv")), Trim(dtHdr.Rows(0).Item("Customer")))
            'strVal &= "|Theme~" & Trim(dtHdr.Rows(0).Item("ThemeDescr"))
            'strVal &= "|Vendor~" & IIf(IsAbbrv AndAlso Trim(dtHdr.Rows(0).Item("VendorAbbrv")) <> "", Trim(dtHdr.Rows(0).Item("VendorAbbrv")), Trim(dtHdr.Rows(0).Item("Vendor")))
            'strVal &= "|Style No.~" & FrontObject.removeZeros(dtHdr.Rows(0).Item("ItemNo"), 2)
            'If dtHdr.Rows(0).Item("ColorApplicable") = 1 And Trim(dtHdr.Rows(0).Item("ColorDescr")) <> "" Then strVal &= " - " & Trim(dtHdr.Rows(0).Item("ColorDescr"))
            'strVal &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~" & Trim(dtHdr.Rows(0).Item("Team"))
            'If InStr(Trim(dtHdr.Rows(0).Item("Team")), Trim(dtHdr.Rows(0).Item("TeamCoOrdinator"))) < 1 Then strVal &= " - " & Trim(dtHdr.Rows(0).Item("TeamCoOrdinator"))

            'strVal &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~22")) & "~" & Trim(dtHdr.Rows(0).Item("ItemBriefDescr"))
            '' ---------------------------------------------

            strSomeScript &= "    jsShowUploadExpress('79', '" & Trim(strpRowID) & "', '" & FrontObject.FixURL(strVal, False) & "','" & strOptionID & "', 'btnUpdateNow', 'center~center');" & vbNewLine
            strSomeScript &= " }" & vbNewLine
            '------------------------------------------------------------------------

            Return strSomeScript
        End Function
#End Region

#Region " QR Param "
        Public Sub DisplayQRParam()
            If Not blnQualityParam Then Exit Sub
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
            Response.Write("Quality Parameters")
            Response.Write("</a></td>")

            ' ----- Save Button -------------------------------------------
            Response.Write("<td nowrap align='right' valign='middle' class='BorderTopSilver BorderRightSilver'>")
            If intMode > 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none; float:right;' type='button' value='Save' onclick='javascript:ClickServerSideButton(" & Chr(34) & btnUpdate.ClientID & Chr(34) & ")'/>")
            Response.Write("</td>")
            ' -------------------------------------------------------------
            Response.Write("<td id = 'exQRItemDetails_QRParam' name = 'exQRItemDetails_QRParam' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' " & _
                " width = '1%' nowrap align='right' valign='middle' class='BorderRightSilver BorderLeftWhite BorderTopSilver'>&nbsp;")
            If intMode > 0 AndAlso Trim(strpRowID) <> "" Then Response.Write("<a href =javascript:jsOpenHelp(" & Chr(34) & "1061" & Chr(34) & "," & Chr(34) & "hdQRParamText" & Chr(34) & "," & Chr(34) & "hdQRParamID" & Chr(34) & "," & Chr(34) & "btnQRParamSelect" & Chr(34) & "," & Chr(34) & "QRParam.ItemID='" & strpRowID & "')" & Chr(34) & "+getQRParamIDs()) class ='AncHomePage'>Add</a>&nbsp;")
            Response.Write("</td>")

            Response.Write("<td id = 'exQRItemDetails_QRParam' name = 'exQRItemDetails_QRParam' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' " & _
                " width = '1%' nowrap align='right' valign='middle' class='BorderRightSilver BorderLeftWhite BorderTopSilver'>&nbsp;")
            Response.Write("<a href ='javascript:jsCallMasterForm(" & Chr(34) & "GEN_NAV" & Chr(34) & "," & Chr(34) & "555" & Chr(34) & "," & Chr(34) & "25" & Chr(34) & "," & Chr(34) & "301082000" & Chr(34) & "," & Chr(34) & "" & Chr(34) & ")' class ='AncHomePage'>")
            Response.Write("Definition</a>&nbsp;</td>")

            ' ---- Top ----------------------------------------------------
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderRightSilver BorderTopSilver BorderLeftWhite'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            ' -------------------------------------------------------------
            Response.Write("</tr>")

            ' =======================================================================================

            strValue = DisplayQRParamDetails()
            If Trim(strValue) <> "" Then
                Response.Write("<tr id = 'exQRItemDetails_QRParam' name = 'exQRItemDetails_QRParam' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' height='22'>")
                Response.Write("<td width = '100%' colspan='11' class='BorderLeftSilver BorderRightSilver BorderTopSilver'>")
                Response.Write(strValue & "</td></tr>")
            End If



            Response.Write("<tr><td colspan='11' nowrap align='left' class='BorderTopSilver'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub
#Region "Style Remarks "
        Public Sub DisplayStyleRemarks()
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "StyleRemarks")
            Response.Write("<table name='exHdrStyleRemarks' id='exHdrStyleRemarks' " _
                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "StyleRemarks" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgStyleRemarks' id='exImgStyleRemarks' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='3' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='ancStyleRemarks' name='ancStyleRemarks' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "StyleRemarks" & Chr(34) & ")'>")
            Response.Write("Remarks</a></td>")

            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver BorderLeftWhite'>")
            If intMode <> 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='CallSubmit()'/>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "StyleRemarks" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr id='exStyleRemarks' name='exStyleRemarks' " _
                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderRightSilver silver'>")
            Response.Write("<textarea id='txtStyleRemarks' name='txtStyleRemarks' TabIndex='189' rows='5' class='inputNoBorder questext2' style='width:100%' onblur='javascript:CheckTextAreaLength(this,2000)' " & IIf(intMode > 0, "", " readOnly ") & ">" & Replace(dtHdr.Rows(0).Item("StyleRemarks"), "'", "&#039;") & "</textarea>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub
#End Region

        Public Sub LoadQRParamDetails(Optional ByVal iMode As Integer = 1, Optional ByVal iOpenMode As Integer = 6, Optional ByVal bCheckPrint As Boolean = False)
            If Not blnQualityParam Then Exit Sub

            If Trim(strpRowID) = "" Then Exit Sub
            Dim dsQRParam As DataSet
            Dim strQry As String

            ' ------------ Load Saved Values ----------------------------------
            strQry = " SELECT ISNULL(QRParam.pRowID,'') As pRowID, " & _
                " QRParam.QualityParameterID As QRParamID, ISNULL(gm.MainDescr,'') As Name, " & _
                " ISNULL(QRParam.IsApplicable,0) As IsApplicable, 0 As recDirty " & _
                "  " & _
                " FROM GenMst gm " & _
                " INNER JOIN ItemQualiltyParameterFields QRParam on QRParam.QualityParameterID = gm.pGenRowID " & _
                " " & _
                " WHERE gm.GenId = '555' And QRParam.ItemID = '" & Trim(strpRowID) & "' "

            strQry &= " ORDER BY QRParamID "

            dsQRParam = CommonFxn.GetData(strQry)
            If IsNothing(dsQRParam) OrElse dsQRParam.Tables.Count < 1 Then Exit Sub
            dtQRParam = dsQRParam.Tables(0)
        End Sub

        Public Function DisplayQRParamDetails(Optional ByVal bCheckPrint As Boolean = False) As String
            Dim sHTML, strAnchor As String
            Dim intLoop, iSr As Integer

            'If IsNothing(dtQRParam) OrElse dtQRParam.Rows.Count < 1 Then Return ""

            sHTML = "<input type='hidden' id='hdQRParam_SaveData' name='hdQRParam_SaveData' value = '' /> "
            sHTML &= "<table id='tblQRParam' cellspacing='0' cellpadding='0' width='100%' border='0'>"

            intLoop = 0 : iSr = 0
            If Not dtQRParam Is Nothing Then
                While intLoop < dtQRParam.Rows.Count

                    strAnchor = "" : If intMode > 0 Then strAnchor = "<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "GEN_ENTRY" & Chr(34) & "," & Chr(34) & "555" & Chr(34) & "," & Chr(34) & "25" & Chr(34) & "," & Chr(34) & "301082000" & Chr(34) & "," & Chr(34) & dtQRParam.Rows(intLoop).Item("QRParamID") & Chr(34) & ");'>"

                    sHTML &= "<tr>" : iSr += 1
                    sHTML &= "<td nowrap width='1%' align='right' valign='middle' class='BorderRight BorderBottom'>&nbsp;" & iSr & ".&nbsp;</td>"

                    ' CheckBox
                    sHTML &= "<td nowrap width='1%' align='right' valign='middle' class='BorderRight BorderBottom'>"
                    sHTML &= "<input type='checkbox' id='chkQRParam_IsApplicable_" & intLoop & "' name='chkQRParam_IsApplicable_" & intLoop & "' value='1' "
                    sHTML &= " checked " & IIf(intMode > 0, "", " disabled ") & " "
                    sHTML &= "</td>"

                    ' Name
                    sHTML &= "<td nowrap width='1%' align='left' valign='middle' class='BorderRight BorderBottom'>&nbsp;"
                    sHTML &= "" & strAnchor & " " & Trim(dtQRParam.Rows(intLoop).Item("Name")) & "</a>&nbsp;"
                    sHTML &= "<input type='hidden' id='hdQRParam_ID_" & intLoop & "' name='hdQRParam_ID_" & intLoop & "' value = '" & Trim(dtQRParam.Rows(intLoop).Item("pRowID")) & "' /> "
                    sHTML &= "<input type='hidden' id='hdQRParam_QRParamID_" & intLoop & "' name='hdQRParam_QRParamID_" & intLoop & "' value = '" & Trim(dtQRParam.Rows(intLoop).Item("QRParamID")) & "' /> "
                    sHTML &= "<input type='hidden' id='hdQRParam_QRParamName_" & intLoop & "' name='hdQRParam_QRParamName_" & intLoop & "' value = '" & FrontObject.FixJSText(Trim(dtQRParam.Rows(intLoop).Item("Name"))) & "' /> "
                    sHTML &= "</td>"

                    sHTML &= "<td nowrap align='left' valign='middle' class='BorderBottom'>&nbsp;"
                    sHTML &= "</td>"

                    sHTML &= "</tr>"

                    intLoop += 1
                End While
            End If
            sHTML &= "</table>"
            Return sHTML
        End Function

        Public Function SaveQRParamDetails() As Boolean
            If IsNothing(dtQRParam) OrElse dtQRParam.Rows.Count < 1 Then Return True

            Dim intLoop As Integer
            Dim strQry, strNewID As String
            For intLoop = 0 To dtQRParam.Rows.Count - 1
                strQry = ""
                If Trim(dtQRParam.Rows(intLoop).Item("pRowID")) = "" AndAlso Val(dtQRParam.Rows(intLoop).Item("IsApplicable")) > 0 Then
                    strNewID = CommonFxn.GenerateNewID("ItemQualiltyParameterFields")
                    strQry = " INSERT INTO ItemQualiltyParameterFields (pRowID, LocID, ItemID, " & _
                        "        QualityParameterID, IsApplicable, recEnable, recDirty, recAddDt, recDt, recAddUser, recUser)  " & _
                        " VALUES('" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', '" & strpRowID & "', " & _
                        " '" & Trim(dtQRParam.Rows(intLoop).Item("QRParamID")) & "', " & _
                        " " & IIf(Val(dtQRParam.Rows(intLoop).Item("IsApplicable")) <= 0, "NULL", Val(dtQRParam.Rows(intLoop).Item("IsApplicable"))) & ",  " & _
                        " 1, 1, getDate(), getdate(),'" & CommonFxn.User.ID & "','" & CommonFxn.User.ID & "')"
                ElseIf Val(dtQRParam.Rows(intLoop).Item("IsApplicable")) < 1 Then
                    strNewID = Trim(dtQRParam.Rows(intLoop).Item("pRowID"))
                    strQry = " Delete From ItemQualiltyParameterFields " & _
                        " WHERE pRowID = '" & strNewID & "' "
                End If
                If Trim(strQry) <> "" Then If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            Next
            Return True
        End Function

        Public Function GetQRParamDetails() As Boolean
            If IsNothing(dtQRParam) Then Return False

            Dim arrRow(), arrType(), sVal As String
            Dim intType As Integer
            Dim dr0() As DataRow
            Dim blnDirty As Boolean

            sVal = Trim(Request("hdQRParam_SaveData"))
            If Trim(sVal) = "" Then Return True

            arrType = Split(sVal, "|~!")
            If IsNothing(arrType) Then Return True
            blnDirty = False
            For intType = 0 To arrType.Length - 1
                arrRow = Split(arrType(intType), "!~|")
                If arrRow.Length < 4 Then ReDim Preserve arrRow(3)

                dr0 = dtQRParam.Select("QRParamID = '" & Trim(arrRow(1)) & "'")
                If dr0.Length > 0 Then
                    If Val(dr0(0).Item("IsApplicable")) <> Val(arrRow(2)) Then
                        dr0(0).Item("IsApplicable") = Val(arrRow(2))
                        dr0(0).Item("recDirty") = 1
                        blnDirty = True
                    End If
                Else
                    dtQRParam.Rows.Add("", Trim(arrRow(1)), "", Val(arrRow(2)), 1)
                End If
            Next
            Return blnDirty
        End Function

        Public Function jsQRParamScript() As System.Text.StringBuilder
            Dim sScript As New System.Text.StringBuilder

            ' ------------ On Applicable --------------------------------------
            sScript.Append("function QRParam_OnApplicableChecked(iRow, bIsLabel) {" & vbNewLine)
            sScript.Append("    SetCheckBoxByID('chkQRParam_IsApplicable_' + iRow +'','hdQRParam_IsApplicable_' + iRow +'',bIsLabel);" & vbNewLine)
            sScript.Append("    /*QRParam_IfApplicable(iRow);*/" & vbNewLine)
            sScript.Append("}" & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------------ On Applicable --------------------------------------
            sScript.Append("function QRParam_OnApplicableRadio(iRow, iSelected) {" & vbNewLine)
            sScript.Append("    SetRadioLabelByID('rdQRParam_IsApplicable_' + iRow +'','hdQRParam_IsApplicable_' + iRow +'',iSelected);" & vbNewLine)
            sScript.Append("    /*QRParam_IfApplicable(iRow);*/" & vbNewLine)
            sScript.Append("}" & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------------ Show Objects ---------------------------------------
            sScript.Append("function QRParam_IfApplicable(iRow) {" & vbNewLine)
            sScript.Append("    var IsAppliable = getNumeric(GetValueByID('hdQRParam_IsApplicable_' + iRow +'')) > 0;" & vbNewLine)
            sScript.Append("    SetAttributeByID('spnQRParam_Caption_' + iRow +'', '', 'display', (IsAppliable ? '' : 'none'));" & vbNewLine)
            sScript.Append("    SetAttributeByID('cboQRParam_Option_' + iRow +'', '', 'display', (IsAppliable ? '' : 'none'));" & vbNewLine)
            ' sScript.Append("    SetAttributeByID('txtQRParam_Remarks_' + iRow +'', '', 'display', (IsAppliable ? '' : 'none'));" & vbNewLine)
            sScript.Append("}" & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------------ Show Objects ---------------------------------------
            sScript.Append("function OnQRParamSelect() {" & vbNewLine)
            sScript.Append("    AddQRParamRow(GetValueByID('hdQRParamText'),'',GetValueByID('hdQRParamID'))" & vbNewLine)
            sScript.Append("}" & vbNewLine)
            ' -----------------------------------------------------------------

            ' ------------ Save Values  ---------------------------------------
            sScript.Append("function QRParam_SaveData(iStatus) { // 1 - Accept; 7 - Reject" & vbNewLine)
            sScript.Append("    var i, rows, str = '', sRtn = '', strFldSep = '!~|', iApplicable = 0, iValidation, aValidation;" & vbNewLine)
            sScript.Append("    rows = GetObjectByID('tblQRParam').rows;" & vbNewLine)
            If Not IsNothing(dtQRParam) Then
                sScript.Append("    for(i = 0; i < rows.length; i++) {" & vbNewLine)
                sScript.Append("        iApplicable = getNumeric(GetValueByID('chkQRParam_IsApplicable_' + i, 'nchk'));" & vbNewLine)

                sScript.Append("        str += ((str == '') ? '' : '|~!')" & vbNewLine)
                sScript.Append("            + GetValueByID('hdQRParam_ID_' + i)" & vbNewLine)
                sScript.Append("            + strFldSep + GetValueByID('hdQRParam_QRParamID_' + i)" & vbNewLine)
                sScript.Append("            + strFldSep + iApplicable;" & vbNewLine)
                sScript.Append("    }   //for" & vbNewLine)
            End If

            sScript.Append("    SetValueByID('hdQRParam_SaveData', '', str);" & vbNewLine)
            sScript.Append("    return sRtn;" & vbNewLine)

            sScript.Append("}" & vbNewLine)
            ' -----------------------------------------------------------------

            Return sScript

        End Function
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.StyleEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("CalculateCBMJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/CalculateCBM.js")
            Page.ClientScript.RegisterClientScriptInclude("QRParamJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/ItemMaster/Scripts/Style_QRParam.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('STYLEENTRY', StyleEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ----------------------------------------------------------------------

            '----------Global Variable Intialization for C1 Window Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            sbScript.Append(" _gsSomeError = 0;" & vbNewLine)

            sbScript.Append("   SetValueByID('hdHasColor',''," & IsColor & ");" & vbNewLine)
            sbScript.Append("   SetValueByID('hdHasSize',''," & IsSize & ");" & vbNewLine)
            '-----------------------------------------------------------------------


            '--------- Tab View Related Functions ----------------------------------            
            sbScript.Append("var isTabView = " & IIf(IsTabView = 1, "true", "false") & ";" & vbNewLine)

            sbScript.Append("SaveClassicViewSetting();" & vbNewLine)

            sbScript.Append(" HideAllTabs(); " & vbNewLine)
            If IsTabView Then sbScript.Append(" ResetTabs(GetValueByID('hdSelectedTab'));" & vbNewLine)
            '-----------------------------------------------------------------------

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------

            '' ---- Item Set Matrix -------------------------------------------------
            sbScript.Append(BuildClientSideScript_ItemSetMatrix())
            '' ----------------------------------------------------------------------

            '' ---- Style Keyword --------------------------------------------------           
            sbScript.Append(BuildClientSideScript_StyleCollection())
            sbScript.Append(BuildClientSideScript_StyleKeyword())
            '' ----------------------------------------------------------------------

            '' ---- Color Matrix ----------------------------------------------------           
            sbScript.Append(BuildClientSideScript_ColorMatrix())
            '' ----------------------------------------------------------------------

            '' ---- Rate List -------------------------------------------------------           
            sbScript.Append(BuildClientSideScript_RateList())
            '' ----------------------------------------------------------------------

            '' ---- Stock Level -----------------------------------------------------
            sbScript.Append(BuildClientSideScript_StockLevel())
            '' ----------------------------------------------------------------------

            '' ---- Style Cost Sheet ------------------------------------------------
            sbScript.Append(BuildClientSideScript_StyleCostSheet())
            '' ----------------------------------------------------------------------

            '' ---- Quality Parameters ----------------------------------------------
            If blnQualityParam Then sbScript.Append(jsQRParamScript())
            '' ----------------------------------------------------------------------

            '' ---- Hologram Images -------------------------------------------------
            If blnHologram Then sbScript.Append(BuildClientSideScript_HologramImage())
            '' ----------------------------------------------------------------------

            '' ---- Save Data -------------------------------------------------------
            sbScript.Append("function CallSubmit() { " & vbNewLine)
            sbScript.Append("   if(IsBlank(GetValueByID('txtStyleDescr'))) {" & vbNewLine)
            sbScript.Append("       alert('Please specify Description');" & vbNewLine)
            sbScript.Append("       SetAttributeByID('txtStyleDescr','','focus','');" & vbNewLine)
            sbScript.Append("       return;" & vbNewLine)
            sbScript.Append("   }" & vbNewLine & vbNewLine)

            sbScript.Append("   if(GetValueByID('chkSample','chk') && (IsBlank(GetValueByID('txtSampleavlble')))) {" & vbNewLine)
            sbScript.Append("       alert('Please specify Sample Availability');" & vbNewLine)
            sbScript.Append("       SetAttributeByID('txtSampleavlble','','focus','');" & vbNewLine)
            sbScript.Append("       return;" & vbNewLine & vbNewLine)
            sbScript.Append("   }" & vbNewLine)

            sbScript.Append("   if( GetValueByID('chkArtWork','chk') && (IsBlank(GetValueByID('txtArtworkavlble')))) {" & vbNewLine)
            sbScript.Append("       alert('Please specify ArtWork Availability');" & vbNewLine)
            sbScript.Append("       SetAttributeByID('txtArtworkavlble','','focus','');" & vbNewLine)
            sbScript.Append("       return;" & vbNewLine)
            sbScript.Append("   }" & vbNewLine & vbNewLine)

            sbScript.Append("   if (GetValueByID('hdAlertColorCode') != GetValueByID('hdAlertColorCodeOld')) {" & vbNewLine)
            sbScript.Append("       var x = (window.prompt('Please enter the Remarks for Alert Level change', ''));" & vbNewLine)
            sbScript.Append("       if (x==null || IsBlank(x))return false;" & vbNewLine)
            sbScript.Append("       else if (x.length > 100) {" & vbNewLine)
            sbScript.Append("           alert('Maximum Length is 100 charecters');" & vbNewLine)
            sbScript.Append("           return false;" & vbNewLine)
            sbScript.Append("       }" & vbNewLine)
            sbScript.Append("   else SetValueByID('hdColorRemarks','',x);" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)

            sbScript.Append("   // Check Enable or Disable" & vbNewLine)
            sbScript.Append("   if (GetObjectByID('chkEnable') != null) {" & vbNewLine)
            sbScript.Append("       var IsEnable = GetValueByID('chkEnable','nchk'); " & vbNewLine)
            sbScript.Append("       if (!IsBlank('" & Trim(strpRowID) & "') && getInteger(GetValueByID('hdrecEnable')) != IsEnable) {" & vbNewLine)
            sbScript.Append("           jsC1Window_Show(jRootPath + '/Helps/CancellationReason.aspx?GenId='+(IsEnable > 0 ? 343 : 340)+'&OptionID=" & strOptionID & _
                                            "&ReturnField=hdReason&PostActionButton=btnUpdateFinally', 'Specify Reason...', 1, false, false, 360, 250);" & vbNewLine)
            sbScript.Append("           return;" & vbNewLine)
            'sbScript.Append("           var jReason = ''; " & vbNewLine)
            'sbScript.Append("           jReason = window.showModalDialog('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
            '                                        & "/Helps/CancellationReason.aspx?GenId='+(IsEnable > 0 ? 343 : 340)+'&OptionID=" & strOptionID & "'," _
            '                                        & "'windFCR','dialogWidth:30; dialogHeight:18;resizable: yes');" & vbNewLine)
            'sbScript.Append("           if(jReason == null) return false;    " & vbNewLine)
            'sbScript.Append("           SetValueByID('hdReason','',jReason);" & vbNewLine)
            sbScript.Append("       }" & vbNewLine)
            sbScript.Append("       else SetValueByID('hdrecEnable','',IsEnable);" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)

            sbScript.Append("   CallSubmitFinally();" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            sbScript.Append("function CallSubmitFinally() { " & vbNewLine)
            If dtHdr.Rows(0).Item("pRowID") <> "" Then
                If IsColor > 0 AndAlso Not IsNothing(dtColorMatrix) Then sbScript.Append("   if(ColorMatrix_Save) if(!ColorMatrix_Save()) return;" & vbNewLine)
                If blnViewRateList AndAlso Not IsNothing(dtRateList) Then sbScript.Append("   if(RateList_SaveCurrency) if(!RateList_SaveCurrency()) return;" & vbNewLine)
                If blnHologram AndAlso Not IsNothing(dtImage) Then sbScript.Append(" if(jsOnSave_HologramImages) if(!jsOnSave_HologramImages()) return;" & vbNewLine)
                If blnQualityParam AndAlso Not IsNothing(dtQRParam) Then sbScript.Append("   if(!IsBlank(QRParam_SaveData(0))) return;" & vbNewLine)

                If IsSet > 0 Then
                    sbScript.Append("   if(ItemSetMatrix_Save) if(!ItemSetMatrix_Save()) return;" & vbNewLine)
                Else
                    'If IsColor + IsSize > 0 AndAlso blnViewStockLevel And Not IsNothing(dtStockLevel) Then sbScript.Append("   if(StockLevel_Save) if(!StockLevel_Save()) return;" & vbNewLine)
                    If blnViewStockLevel And Not IsNothing(dtStockLevel) Then sbScript.Append("   if(StockLevel_Save) if(!StockLevel_Save()) return;" & vbNewLine)
                    If blnViewCostsheet Then sbScript.Append("   if(StyleCostsheet_Save) if(!StyleCostsheet_Save()) return;" & vbNewLine)
                End If

                sbScript.Append("   if(StyleKeyword_Save) if(!StyleKeyword_Save()) return;" & vbNewLine)
                sbScript.Append("   if(StyleCollection_Save) if(!StyleCollection_Save()) return;" & vbNewLine)
            End If

            sbScript.Append("   var objFrame, objBtn;" & vbNewLine)
            sbScript.Append("   objFrame =  GetObjectByID('idEnclfram');" & vbNewLine)
            sbScript.Append("   if(objFrame != null) objBtn = objFrame.contentWindow.document.getElementById('btnUpdate');" & vbNewLine)
            sbScript.Append("   if(objBtn != null)  objBtn.click(); " & vbNewLine)

            sbScript.Append("   objFrame =  GetObjectByID('idudpframe');" & vbNewLine)
            sbScript.Append("   if(objFrame != null) objBtn = objFrame.contentWindow.document.getElementById('btnUpdate');" & vbNewLine)
            sbScript.Append("   if(objBtn != null) objBtn.click(); " & vbNewLine)

            sbScript.Append("   objFrame =  GetObjectByID('idMandatoryEnclfram');" & vbNewLine)
            sbScript.Append("   if(objFrame != null) objBtn = objFrame.contentWindow.document.getElementById('btnUpdate');" & vbNewLine)
            sbScript.Append("   if(objBtn != null) objBtn.click();" & vbNewLine)

            '' Prompt to Update Intro Code to PO
            If Val(dtHdr.Rows(0).Item("SKUCountPO")) > 0 Then
                sbScript.Append("   var sOld, sNew;" & vbNewLine)
                sbScript.Append("   sOld = '" & Replace(dtHdr.Rows(0).Item("IntroCode"), "'", "&#39;") & "';" & vbNewLine)
                sbScript.Append("   sNew = GetValueByID('txtIntroCode');" & vbNewLine)
                sbScript.Append("   if(!IsBlank(sNew) && sNew != sOld) {" & vbNewLine)
                sbScript.Append("       if(confirm('Do you want to update Item Ref to Purchase Order?')) " & vbNewLine)
                sbScript.Append("           SetValueByID('hdUpdateRefToPO', '', '1'); " & vbNewLine)
                sbScript.Append("   }" & vbNewLine)
            End If

            sbScript.Append("   SetAttributeByID('btnUpdate','','click','');" & vbNewLine)
            sbScript.Append("   return;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            '' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)

            If intSaveSuccess = 1 Then

                Dim arrReturnField(), strReturnValue As String
                arrReturnField = Split(strReturnField, "!~|")
                If arrReturnField.Length < 2 Then ReDim Preserve arrReturnField(1)
                If Trim(arrReturnField(0)) <> "" Then
                    sbScript.Append("   SetParentValueByID('" & arrReturnField(0) & "','','" & strpRowID & "|0');" & vbNewLine)
                End If
                If Trim(arrReturnField(1)) <> "" Then
                    strReturnValue = Replace(Replace(Replace(FrontObject.removeZeros(dtHdr.Rows(0).Item("ItemNo")), """", "" & Chr(251) & ""), " ", "_"), "'", "&#39;") _
                        & "|" & Replace(Replace(Replace(FrontObject.removeZeros(dtHdr.Rows(0).Item("ItemNo")), """", "" & Chr(251) & ""), " ", "_"), "'", "&#39;") _
                        & "~" & Replace(Replace(Replace(Replace(Replace(dtHdr.Rows(0).Item("ItemDescr"), """", "" & Chr(251) & ""), " ", "_"), "'", "&#39;"), Chr(10), ""), Chr(13), "\n") _
                        & "~1~" & dtHdr.Rows(0).Item("pRowID") _
                        & "~" & dtHdr.Rows(0).Item("IsColor")
                    sbScript.Append("   SetParentValueByID('" & arrReturnField(1) & "','','" & strReturnValue & "');" & vbNewLine)
                    sbScript.Append("   SetParentAttributeByID('" & arrReturnField(1) & "', '', 'focus', '');" & vbNewLine)
                End If

                sbScript.Append("   SetValueByID('hdLoadStyleID','','" & strpRowID & "');" & vbNewLine)
                sbScript.Append("   SetParentAttributeByID('btnSearchGo', '', 'click', '');" & vbNewLine)
            End If


            If intSaveSuccess = 7 Then
                sbScript.Append("      SetParentAttributeByID('btnPageGo', '', 'click', '');" & vbNewLine)
                sbScript.Append("      CloseME();" & vbNewLine & vbNewLine)
            End If

            If Not Page.IsPostBack Then
                sbScript.Append("   jsSetWindowPosition(960, screen.availHeight-20, true);" & vbNewLine)
            End If

            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region

    End Class
End Namespace
