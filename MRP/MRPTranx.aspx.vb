#Region " Created By "
' Virendra Singh
' Added for Manufacturing Module
#End Region

Imports C1.Web.UI.Controls.C1Menu
Namespace BuyerEaseBH

    Partial Class MRPTranx
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass

        Public Dataset, ds As New DataSet
        Public dtContextInfo, dtStartDate, dtProcessList, dtInputMaterial, dtOutputMaterial, dt_MaterialType, dt_ProcessList, dt_RawMaterial, dt_RawMatProcess As New DataTable
        Public dtHdr, dtDtl, dtSpecs, dtProdSpecs, dtImage, dtColor, dtComponentList, dtCritical, dtSize, dtMPack, dtCancelReason, dtFormConfig, dtPriceComp, dtCostsheet, dtMaterialProcess As DataTable

        Public strOptionID, strpRowID, strQry, strAuditLog, strHelpAnchor, strValue, strMaterialIDs, strSizeCombo, strMaterialsID, strMaterialsDsc As String
        Public intDtFormat, intMode, intCloseMe, IsSet, intSamplingPriceValidity, IsColor, IsSize, IsBOMColorSizeApplicability, intPackCalculation, IsTabView As Integer
        Public blnCanPlanOnHoliday, blnRefresh, IsStillAdding, blnEdit, blnEditVendor, blnEditCritical, blnApprove, _
            blnDelete, blnEditPriceQuote, blnEditImage, blnEditTechnicalSpecs, blnLogistics, blnVendorPriceQuote, _
            blnEditCostsheet, blnViewCostsheet, blnShowCustomer, blnShowVendor, IsAbbrv, blnVendorsOverhead, blnHold, blnClose, bln_VPOEnable, blnPrint, blnRework, blnSendMail, blnVerify, blnReadOnly, blnAfterDelete, _
            blnGeneralOrderTracking As Boolean

        Public strPOItemRowID, strPOTypeID, strPOTypeDescr, strCaptionConfigPrefix, strContextString, strStartDate, strEndDate, strImageFileName, strMaterialValue, strProductionValue, strPoMRPHdrID As String
        Public intTnAStatus, intParentID As Integer
        Public blnShowCompany, IsPOApprovalEnabled, blnShowImage, blnIsRefAdd, ProfitabiltyHide, blnAddMRPMode As Boolean
        Public intExShowNoShow, intExShowSampleHeader As FrontCommon.FormContentShow
        Dim sMaterialTypeString, sItem_ID As String
        'New Work Param Start
        Public iMRPStatus As Integer
        'New Work Param End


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

#Region "Page Load"
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(MRPTranx))

            'Put user code to initialize the page here
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            intMode = Val(Request("Mode"))

            strOptionID = Request("OptionID")
            strPOItemRowID = Trim(Request("POItemRowID"))
            strpRowID = Trim(Request("POItemRowID"))
            intParentID = Val(Request("ParentID"))
            strPoMRPHdrID = Trim(Request("POMRPHdrID"))

            If Trim(Request("hdPOMRPHdrID")) <> "" Then strPoMRPHdrID = Trim(Request("hdPOMRPHdrID"))

            'strPoMRPHdrID = Val(FrontObject.RetrieveInfo("POMRPHdr", "POItemDtlID = '" & strPOItemRowID & "' and recEnable=1", "pRowID")) > 0
            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            blnCanPlanOnHoliday = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~22")) > 0
            '------Vivek--added for Toram
            ProfitabiltyHide = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "044")

            'btnSave.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to Save MRP'")
            'btnUpdate.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to Update MRP'")
            btnCancel.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to Cancel MRP')")
            btnDelete.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to Delete MRP')")
            btnHold.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to HOLD MRP')")
            btnClose.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to CLOSE MRP')")
            btnRework.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to Rework MRP') ")
            If strPoMRPHdrID = "" Then
                If Not VerifyMRP() Then Response.Redirect(CommonFxn.GErrorPage)
                intMode = 0
            Else
                If Not LoadMRPHdr() Then Response.Redirect(CommonFxn.GErrorPage)
            End If

            FillItemType()
            Me.Title = "Material Resource Planning" & IIf(Trim(strContextString) = "", "", " - " & Trim(strContextString))
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("MRPTRANX")
            If (CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~56") = 1) Then IsTabView = FrontObject.GetTabConfig("MRPTRANX")
            '--------- Load Menu ---------------
            BuildDocMenu()

            BuildClientSideScript()
        End Sub
#End Region

#Region " Tab View Config "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Sub SaveTabConfig(ByVal strFormID As String, ByVal intNewSetting As Int16)
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            FrontObject.SaveTabConfig(strFormID, intNewSetting)
        End Sub
#End Region

#Region "Load Other Object"
        Private Sub FillItemType()
            Dim strSql As String

            strSql = " Select DISTINCT sDt.MainID, sDt.MainDescr " & _
                        " From SysData22 sDt  " & _
                        " Inner Join UserRight ur on ur.UserID = '" & CommonFxn.User.ID & "' " & _
                        "       And OptionID = '301068000' " & _
                        "       And ur.ExtraParam = sDt.MainID " & _
                        " Where sDt.GenID='03' " & _
                        " Order by sDt.MainID "
            Dataset = CommonFxn.GetData(strSql)
            dt_MaterialType = Dataset.Tables(0)
            sMaterialTypeString = ""
            If dt_MaterialType.Rows.Count > 0 Then
                For Mat = 0 To dt_MaterialType.Rows.Count - 1
                    If sMaterialTypeString <> "" Then sMaterialTypeString &= "~"
                    sMaterialTypeString &= Trim(dt_MaterialType.Rows(Mat).Item("MainID"))
                Next
            End If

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

#Region "Verify MRP For New MRP Generate"
        Private Function VerifyMRP() As Boolean
            Dim strSql As String
            If CommonFxn.User.ContactType > 0 Then Return False

            strSql = "Select 0 As DateType, Space(40) as DateName, Space(10) as DateValue, " & _
                " Space(50) as IsHoliday, Space(10) as WorkingDate Where 1=2"

            ' Get Product Type & Buyer ID
            strSql &= "         " & Chr(253) & "            " & _
                " Select POHdr.POType, POHdr.pRowID As POID,  " & _
                " POHdr.BuyerPONo + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS BuyerPONo,  " & _
                " POHdr.BuyerPODt, POHdr.IIPONo, " & _
                " POHdr.ReciptDate, POHdr.recAddDt, getdate() as SysDt, " & _
                " Convert(int,POHdr.Status) As POStatus, POItemHdr.Status As POItemStatus, " & _
                " Status = dbo.fnPOItemStatus(POHdr.Status, POItemHdr.Status, " & IIf(IsPOApprovalEnabled, 1, 0) & "), " & _
                " POHdr.OrderType, POHdr.CustomerID, cust.DisplayName As CustomerName, " & _
                " POHdr.VendorID, vend.DisplayName As VendorName, " & _
                " ISNULL(POHdr.CompanyID,'') As CompanyID, ISNULL(co.DisplayName,'') As CompanyName, " & _
                " ISNULL(POHdr.MRTeam,'') As MRTeam, ISNULL(POHdr.QRID,'') As QRID, " & _
                " ISNULL(POHdr.QPAID,'') As QPAID, ISNULL(POHdr.LRID,'') As LRID, " & _
                " POItemHdr.pRowID As ItemHdrRowID, ISNULL(POItemHdr.ItemID,'') As SetItemID, POItemHdr.Qty As SetQty, " & _
                " ISNULL(POItemHdr.ItemSet,'') As ItemSet, ISNULL(itmSet.ItemNo,'') As SetItemNo, " & _
                " POItemHdr.CustomerItemRef, POItemHdr.VendorItemRef,POItemHdr.BarCodeCaption+' '+ POItemHdr.UPCNo as UPCNo," & _
                " POItemHdr.CustomerItemDescr, POItemHdr.HotStatus, " & _
                " POItemHdr.DeliveryDt, POItemHdr.ConfirmDelDt, POItemHdr.ShipTargetDt, POItemHdr.ExFactory, POItemHdr.ExtendedDt, " & _
                " Itm.ItemNo, Itm.ItemDescr, ISNULL(Itm.ImageName,'') as ImageName, POItemDtl.ItemID, POItemDtl.QtySet, " & _
                " ISNULL(POItemHdr.ColorID,''), ISNULL(gdHdrClr.MainDescr,'') As SetColorDescr, " & _
                " ISNULL(POItemDtl.ColorID,''), ISNULL(gdDtlClr.MainDescr,'') As ItemColorDescr, " & _
                " ISNULL(itm.TnAID,ISNULL(cust.WorkFlowID,ISNULL(gdProd.ChrVal2,''))) As TnAID, " & _
                "   ISNULL(TnAMst.ProdRoute,'') As TnADescr, ISNULL(TnAMst.CalenderDays,0) As TnADays, " & _
                " " & _
                " ISNULL(POItemHdr.SOItemDtlID,'') As SOItemDtlID, ISNULL(SOHdr.pRowID,'') As SOID, " & _
                " ISNULL(SOHdr.BuyerPONo,'') + (CASE ISNULL(SOHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(SOHdr.RevisionNumber,'') END) As SOBuyerPONo, " & _
                " 1 As SORef, SOHdr.ReciptDate As SOReciptDate, SOHdr.BuyerPODt As SOBuyerPODt, " & _
                " ISNULL(SOItemHdr.pRowID,'') As SOItemHdrID, ISNULL(SOItemHdr.ExtendedDt, ISNULL(SOItemHdr.DeliveryDt, SOItemHdr.ConfirmDelDt)) As SODeliveryDate,'' As MRPDate,0 As MRPStatus, " & _
                " " & _
                " ISNULL((Select Count(pRowID) From POTnA Where POTnA.POItemDtlRowID = POItemDtl.pRowID),0) As POTnACount, " & _
                " " & POFxn.GetUserInPOTeamCount("0," & Val(CommonFxn.Company.Company.Item("POTnAOwner"))) & " As IsTnAOwner, " & _
                " " & POFxn.GetUserInPOTeamCount("0,1,5,12") & " As TeamMode,0 as OveragePer,0 as OverageQty,Isnull(POItemHdr.UnitID,'') As ItemUnit,Isnull(POItemHdr.UnitID,'') As POItemUnit,Isnull(CUnit.MainDescr,'') As POItemUnitDS,Isnull(POItemHdr.Qty,0)*Isnull(POItemDtl.QtySet,0) As POItemQty,Isnull(POItemHdr.Qty,0)*Isnull(POItemDtl.QtySet,0) As ItemQty,0 As UnitConversionExit " & _
                " From POItemDtl " & _
                " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                " Inner Join AssoHeader cust on cust.pRowID = POHdr.CustomerID " & _
                " Inner Join AssoHeader vend on vend.pRowID = POHdr.VendorID " & _
                " Left Join AssoHeader co on co.pRowID = POHdr.CompanyID " & _
                " Left Join ItemMst itmSet on itmSet.pRowID = POItemHdr.ItemID " & _
                " Left join GenMst gdHdrClr On gdHdrClr.pGenRowID = POItemHdr.ColorID And gdHdrClr.GenID = '010' " & _
                " Left join GenMst gdDtlClr On gdDtlClr.pGenRowID = POItemDtl.ColorID And gdDtlClr.GenID = '010' " & _
                " Left Join GenMst gdProd On gdProd.pGenRowID = itm.ProdID And gdProd.GenID ='035' " & _
                " Left Join TnAMasterRoute TnAMst on TnAMst.pRowID = ISNULL(itm.TnAID,ISNULL(cust.WorkFlowID,gdProd.ChrVal2)) " & _
                " Left Join POItemDtl SOItemDtl On SOItemDtl.pRowID = POItemHdr.SOItemDtlID " & _
                " Left Join POItemHdr SOItemHdr On SOItemHdr.pRowID = SOItemDtl.POItemHdrID " & _
                " Left Join POHdr SOHdr On SOHdr.pRowID = SOItemHdr.POID " & _
                " Left Join GenMst CUnit On CUnit.pGenRowID=Isnull(POItemHdr.UnitID,'') And CUnit.GenID='050' " & _
                " Where POItemDtl.pRowID = '" & strPOItemRowID & "' "
            strSql &= " And " & POFxn.GetUserInPOTeamCount() & " > 0 "
            Dataset = CommonFxn.GetData(strSql)
            dtStartDate = Dataset.Tables(0)
            dtContextInfo = Dataset.Tables(1)
            If dtContextInfo.Rows.Count < 1 Then Return False
            If dtContextInfo.Rows(0).Item("TeamMode") + dtContextInfo.Rows(0).Item("IsTnAOwner") < 1 Then Return False
            '------------------------------------------------------------------

            '----- Parse PO Type ----------------------------------------------
            strPOTypeID = dtContextInfo.Rows(0).Item("POType")
            strPOTypeDescr = POFxn.GetPOTypeDescr("", strPOTypeID)
            blnShowCompany = Val(strPOTypeID) > 10
            blnShowCustomer = Val(strPOTypeID) < 50
            blnShowVendor = Val(strPOTypeID) < 10 Or Val(strPOTypeID) > 40
            strCaptionConfigPrefix = "76~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~"
            IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~08")) > 0
            '------------------------------------------------------------------

            ' ----- Check Mode -------------------------------------------------
            CheckMode()
            '--------- Load Menu ---------------
            'BuildDocMenu()

            ' ===== Load Sample Costsheet Componenets ===================================================================
            LoadItemCostsheet()

            Return True
        End Function

        Private Sub LoadItemCostsheet()
            If Trim(strpRowID) = "" Then Exit Sub

            Dim strSQL As String

            ' ---- Check if vendor's Overhead defined --------------
            blnVendorsOverhead = Val(FrontObject.RetrieveInfo("GenMst", "GenID = '125' and recEnable=1", "Count(*)")) > 0
            ' ------------------------------------------------------

            ' == Build Query ============================================================================================
            ' ---- Load Costsheet of Material -----------------------------------------------------
            strSQL = " Select mm.ItemTypeID As CSTYPE,'' As CSRowID, cs.ComponentType, cs.SeqNo, cs.Rate, cs.BaseConsumption, " & _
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
                        " cs.Weight, 0 as recDirty, 1 As IsIncluded, ISNULL(cs.PackType, -1) As PackType,isnull(mm.RMaterialID,'')RMaterialID,isnull(rm.ItemDescr,'') as RMaterialDescr ,(case when mm.RMaterialID is null then 0 else 1 end)Buy ,'a' as CSID,' ' as VendorID,' ' as VendorName,0 As PackingMatCalType,0 As PackingMatCalValue,0 As TotalConsumptionQty,0 As TotalRMaterialQty,0 As ItemOQty,0 As IsVPO  " & _
                        " From ItemCostsheet cs " & _
                        " Inner Join vwMaterialMst mm On mm.pRowID = cs.MaterialID Left Join  vwMaterialMst rm on mm.RMaterialID = rm.pRowID" & _
                        " Inner Join CategoryMst catg On catg.CategoryID = mm.CategoryID " & _
                        " Left Join sysData22 sysCal On sysCal.GenID = '04' AND sysCal.MainID = '00'  " & _
                        "              AND sysCal.SubID = ISNULL(cs.CalFormulaID, mm.CalFormulaID) " & _
                        " Left Join GenMst gdCatg On gdCatg.pGenRowID = catg.CategoryID " & _
                        " Left Join GenMst gdColor On gdColor.pGenRowID = cs.ColorID " & _
                        " Left Join GenMst gdUnit On gdUnit.pGenRowID = mm.PurchUnitID " & _
                        " Where cs.ItemID =(select ItemID from POItemDtl where pRowID= '" & Trim(strpRowID) & "') And cs.ComponentType = 1 "
            ' -------------------------------------------------------------------------------------

            ' ---- Production Activity and Overheads (Vendor's & Export's) ------------------------
            strSQL &= " UNION " & _
                " Select '999' As CSTYPE,'' As CSRowID, cs.ComponentType, cs.SeqNo, cs.Rate, cs.BaseConsumption, " & _
                " cs.WastePage, cs.Consumption, cs.numVal1, cs.numVal2, cs.numVal3, " & _
                " cs.ComponentValue, cs.ComponentValueModified, cs.ComponentFormula, cs.AddOnInfo, " & _
                " ISNULL(cs.ComponentID,'') As ComponentID, ISNULL(gdParam.MainDescr,'') as ComponentDescr, " & _
                " 0 As ItemTypeID, '' as ItemNo, '' As CategoryID, '' as CategoryDs, 0 As IsColor, 0 as IsSize, " & _
                " " & _
                " Convert(varchar(max),'') As ColorSizeDetails, " & _
                " " & _
                " ISNULL(cs.ColorID,'') As ColorID, '' as ColorDs, cs.MaterialWidth, '' As UnitID, '' As UnitDs, " & _
                " '' As CalFormulaID, '' As CalFormulaDs, 0 As CalFormulaL, 0 As CalFormulaW, 0 As CalFormulaH, 0 As CalFormulaNo, " & _
                " 0 As Weight, 0 as recDirty, 1 As IsIncluded, -1 As PackType,'' as RMaterialID,'' as RMaterialDescr,0 as Buy ,'a' as CSID,' ' as VendorID,' ' as VendorName,0 As PackingMatCalType,0 As PackingMatCalValue,0 As TotalConsumptionQty,0 As TotalRMaterialQty,0 As ItemOQty,0 As IsVPO " & _
                " From ItemCostsheet cs " & _
                " Inner Join GenMst gdParam On gdParam.pGenRowID = cs.ComponentID " & _
                " Where cs.ItemID = (select ItemID from POItemDtl where pRowID= '" & Trim(strpRowID) & "') And cs.ComponentType=2 "
            ' -------------------------------------------------------------------------------------

            strSQL &= " Order by ComponentType, ItemTypeID, SeqNo, CSRowID "

            ds = CommonFxn.GetData(strSQL)
            dtCostsheet = ds.Tables(0)
            If dtCostsheet.Rows.Count > 0 Then
                Dim i As Integer = 0
                For i = 0 To dtCostsheet.Rows.Count - 1
                    If dtCostsheet.Rows(i).Item("CSRowID") = "" Then
                        'strMaterialsID = strMaterialsID + "~" + dtCostsheet.Rows(i).Item("ComponentID").ToString() + "|" + "0"
                        'strMaterialsDsc = strMaterialsDsc + "~" + Replace(dtCostsheet.Rows(i).Item("ComponentDescr").ToString(), "'", "")
                    End If
                Next
            End If
            ' ===========================================================================================================

            ' ----- Check Mode -------------------------------------------------
            CheckMode()
            ' ----- Check Mode -------------------------------------------------

            '-----------------------------Load Raw Material & Process----------------------------------------------------------
            LoadRawMaterial()
            '------------------------------------------------------------------------------------------------------------

            '-----------------------------load InputMaterial-------------------------------------------------------------
            LoadInputMaterial()
            '------------------------------------------------------------------------------------------------------------
            '-----------------------------load OutputMaterial-------------------------------------------------------------
            LoadOutputMaterial()
            '------------------------------------------------------------------------------------------------------------
        End Sub
#End Region

#Region "Load MRP Header & CostSheet"
        Private Function LoadMRPHdr() As Boolean
            Dim strSql As String
            If CommonFxn.User.ContactType > 0 Then Return False

            strSql = "         " & Chr(253) & "            " & _
                " Select POHdr.POType, POHdr.pRowID As POID,  " & _
                " POHdr.BuyerPONo + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS BuyerPONo,  " & _
                " POHdr.BuyerPODt, POHdr.IIPONo, " & _
                " POHdr.ReciptDate, POHdr.recAddDt, getdate() as SysDt, " & _
                " Convert(int,POHdr.Status) As POStatus, POItemHdr.Status As POItemStatus, " & _
                " Status = dbo.fnPOItemStatus(POHdr.Status, POItemHdr.Status, " & IIf(IsPOApprovalEnabled, 1, 0) & "), " & _
                " POHdr.OrderType, POHdr.CustomerID, cust.DisplayName As CustomerName, " & _
                " POHdr.VendorID, vend.DisplayName As VendorName, " & _
                " ISNULL(POHdr.CompanyID,'') As CompanyID, ISNULL(co.DisplayName,'') As CompanyName, " & _
                " ISNULL(POHdr.MRTeam,'') As MRTeam, ISNULL(POHdr.QRID,'') As QRID, " & _
                " ISNULL(POHdr.QPAID,'') As QPAID, ISNULL(POHdr.LRID,'') As LRID, " & _
                " POItemHdr.pRowID As ItemHdrRowID, ISNULL(POItemHdr.ItemID,'') As SetItemID, POItemHdr.Qty As SetQty, " & _
                " ISNULL(POItemHdr.ItemSet,'') As ItemSet, ISNULL(itmSet.ItemNo,'') As SetItemNo, " & _
                " POItemHdr.CustomerItemRef, POItemHdr.VendorItemRef,POItemHdr.BarCodeCaption+' '+ POItemHdr.UPCNo as UPCNo," & _
                " POItemHdr.CustomerItemDescr, POItemHdr.HotStatus, " & _
                " POItemHdr.DeliveryDt, POItemHdr.ConfirmDelDt, POItemHdr.ShipTargetDt, POItemHdr.ExFactory, POItemHdr.ExtendedDt, " & _
                " Itm.ItemNo, Itm.ItemDescr, ISNULL(Itm.ImageName,'') as ImageName, POItemDtl.ItemID, POItemDtl.QtySet, " & _
                " ISNULL(POItemHdr.ColorID,''), ISNULL(gdHdrClr.MainDescr,'') As SetColorDescr, " & _
                " ISNULL(POItemDtl.ColorID,''), ISNULL(gdDtlClr.MainDescr,'') As ItemColorDescr, " & _
                " ISNULL(itm.TnAID,ISNULL(cust.WorkFlowID,ISNULL(gdProd.ChrVal2,''))) As TnAID, " & _
                "   ISNULL(TnAMst.ProdRoute,'') As TnADescr, ISNULL(TnAMst.CalenderDays,0) As TnADays, " & _
                " " & _
                " ISNULL(POItemHdr.SOItemDtlID,'') As SOItemDtlID, ISNULL(SOHdr.pRowID,'') As SOID, " & _
                " ISNULL(SOHdr.BuyerPONo,'') + (CASE ISNULL(SOHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(SOHdr.RevisionNumber,'') END) As SOBuyerPONo, " & _
                " 1 As SORef, SOHdr.ReciptDate As SOReciptDate, SOHdr.BuyerPODt As SOBuyerPODt, " & _
                " ISNULL(SOItemHdr.pRowID,'') As SOItemHdrID, ISNULL(SOItemHdr.ExtendedDt, ISNULL(SOItemHdr.DeliveryDt, SOItemHdr.ConfirmDelDt)) As SODeliveryDate, " & _
                " " & _
                " ISNULL((Select Count(pRowID) From POTnA Where POTnA.POItemDtlRowID = POItemDtl.pRowID),0) As POTnACount, " & _
                " " & POFxn.GetUserInPOTeamCount("0," & Val(CommonFxn.Company.Company.Item("POTnAOwner"))) & " As IsTnAOwner, " & _
                " " & POFxn.GetUserInPOTeamCount("0,1,5,12") & " As TeamMode,POMRPHdr.OveragePer,POMRPHdr.OverageQty,POMRPHdr.Status As MRPStatus,POMRPHdr.recAddDt As MRPDate,Isnull(POMRPHdr.ItemQty,0) As ItemQty,Isnull(POMRPHdr.ItemUnit,Isnull(POItemHdr.UnitID,'')) As ItemUnit,Isnull(POMRPHdr.POItemUnit,Isnull(POItemHdr.UnitID,'')) As POItemUnit,Isnull(POItemHdr.Qty,0)*Isnull(POItemDtl.QtySet,0) As POItemQty,Isnull(CUnit.MainDescr,'') As POItemUnitDS,Isnull(POMRPHdr.UnitConversionExit,0) As UnitConversionExit, " & _
                " POMRPHdr.IntimationDt, " & _
                " Isnull((Select Count(*) As IsRef from VPOMRPRef Ref Where recEnable=1 And MRPCostSheetID In (Select pRowID from POMRPCostsheet Where POMRPHdrID=POMRPHdr.pRowID)),0) As IsRefAdd " & _
                " From POItemDtl " & _
                " inner join POMRPHdr on POItemDtl.pRowID=POMRPHdr.POItemDtlID " & _
                " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                " Inner Join AssoHeader cust on cust.pRowID = POHdr.CustomerID " & _
                " Inner Join AssoHeader vend on vend.pRowID = POHdr.VendorID " & _
                " Left Join AssoHeader co on co.pRowID = POHdr.CompanyID " & _
                " Left Join ItemMst itmSet on itmSet.pRowID = POItemHdr.ItemID " & _
                " Left join GenMst gdHdrClr On gdHdrClr.pGenRowID = POItemHdr.ColorID And gdHdrClr.GenID = '010' " & _
                " Left join GenMst gdDtlClr On gdDtlClr.pGenRowID = POItemDtl.ColorID And gdDtlClr.GenID = '010' " & _
                " Left Join GenMst gdProd On gdProd.pGenRowID = itm.ProdID And gdProd.GenID ='035' " & _
                " Left Join TnAMasterRoute TnAMst on TnAMst.pRowID = ISNULL(itm.TnAID,ISNULL(cust.WorkFlowID,gdProd.ChrVal2)) " & _
                " Left Join POItemDtl SOItemDtl On SOItemDtl.pRowID = POItemHdr.SOItemDtlID " & _
                " Left Join POItemHdr SOItemHdr On SOItemHdr.pRowID = SOItemDtl.POItemHdrID " & _
                " Left Join POHdr SOHdr On SOHdr.pRowID = SOItemHdr.POID " & _
                " Left Join GenMst CUnit On CUnit.pGenRowID=Isnull(POMRPHdr.POItemUnit,Isnull(POItemHdr.UnitID,'')) And CUnit.GenID='050' " & _
                " Where POItemDtl.pRowID = '" & strPOItemRowID & "' "

            strSql &= " And POMRPHdr.pRowID='" & strPoMRPHdrID & "' "

            strSql &= " And " & POFxn.GetUserInPOTeamCount() & " > 0 "
            Dataset = CommonFxn.GetData(strSql)
            dtContextInfo = Dataset.Tables(0)
            If dtContextInfo.Rows.Count < 1 Then Return False
            If dtContextInfo.Rows(0).Item("TeamMode") + dtContextInfo.Rows(0).Item("IsTnAOwner") < 1 Then Return False
            '------------------------------------------------------------------
            'MRPStatus--------------------------------------By Deepak 01 Dec 2014
            bln_VPOEnable = Val(dtContextInfo.Rows(0).Item("MRPStatus")) = 70
            'MRPStatus--------------------------------------By Deepak 01 Dec 2014

            'Toram Customization------------------------------By DK 21-FEB-15
            iMRPStatus = Val(dtContextInfo.Rows(0).Item("MRPStatus"))
            'Toram Customization------------------------------By DK 21-FEB-15
            'MRP Ref Use or Not In VPO
            blnIsRefAdd = Val(dtContextInfo.Rows(0).Item("IsRefAdd")) > 0
            '----- Parse PO Type ----------------------------------------------
            strPOTypeID = dtContextInfo.Rows(0).Item("POType")
            strPOTypeDescr = POFxn.GetPOTypeDescr("", strPOTypeID)
            blnShowCompany = Val(strPOTypeID) > 10
            blnShowCustomer = Val(strPOTypeID) < 50
            blnShowVendor = Val(strPOTypeID) < 10 Or Val(strPOTypeID) > 40
            strCaptionConfigPrefix = "76~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~"
            IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~08")) > 0

            ' ===== Load Sample Costsheet Componenets ===================================================================
            LoadMRPCostsheet()

            ' ----- Check Mode -------------------------------------------------
            CheckMode()
            ' ----- Check Mode -------------------------------------------------

            Return True
        End Function

        Private Sub LoadMRPCostsheet(Optional ByVal LoadViaAjax As Boolean = False)
            If Trim(strpRowID) = "" Then Exit Sub

            Dim strSQL As String

            ' ---- Check if vendor's Overhead defined --------------
            blnVendorsOverhead = Val(FrontObject.RetrieveInfo("GenMst", "GenID = '125' and recEnable=1", "Count(*)")) > 0
            ' ------------------------------------------------------

            ' == Build Query ============================================================================================
            ' ---- Load Costsheet of Material -----------------------------------------------------
            strSQL = " Select mm.ItemTypeID As CSTYPE,cs.pRowID As CSRowID, cs.ComponentType, cs.SeqNo, cs.Rate, cs.BaseConsumption, " & _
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
                        " ISNULL(cs.CUnitID,'') As UnitID, " & _
                        " UnitDs = (Case When lTrim(rTrim(ISNULL(gdUnit.Abbrv,''))) <> '' Then lTrim(rTrim(ISNULL(gdUnit.Abbrv,''))) Else lTrim(rTrim(ISNULL(gdUnit.MainDescr,''))) End), " & _
                        " ISNULL(cs.CalFormulaID, ISNULL(mm.CalFormulaID,'')) As CalFormulaID," & _
                        " CalFormulaDs = (CASE WHEN LTRIM(RTRIM(ISNULL(sysCal.SubDescr,''))) <> '' Then LTRIM(RTRIM(ISNULL(sysCal.SubDescr,''))) ELSE LTRIM(RTRIM(ISNULL(sysCal.MainDescr,''))) End), " & _
                        " ISNULL(cs.CalFormulaL, 0) As CalFormulaL, ISNULL(cs.CalFormulaW, 0) As CalFormulaW, ISNULL(cs.CalFormulaH, 0) As CalFormulaH, ISNULL(cs.CalFormulaNo, 0) As CalFormulaNo, " & _
                        " cs.Weight, 0 as recDirty, 1 As IsIncluded, ISNULL(cs.PackType, -1) As PackType,isnull(rm.pRowID,'') As RMaterialID,isnull(rm.ItemDescr,'') as RMaterialDescr ,Isnull(cs.Buy,0) Buy,cs.pRowID as CSID,isnull(cs.VendorID,'') as VendorID,isnull(Asso.DisplayName,'') as VendorName,Isnull(PackingMatCalType,0) As PackingMatCalType,Isnull(PackingMatCalValue,0) As PackingMatCalValue,IsNull(cs.TotalConsumptionQty,0) As TotalConsumptionQty,IsNull(cs.TotalRMaterialQty,0) As TotalRMaterialQty,Isnull(cs.ItemOQty,0) As ItemOQty,  " & _
                        " Isnull((Select Sum(Isnull(Ref.ActualRefQty,0)) from VPOMRPRef Ref Inner Join VPOItemDtl VDtl on  VDtl.pRowID=Ref.VPOItemDtlID Where Ref.recEnable=1 And Isnull(Ref.MRPRefType,0)=0  And VDtl.recEnable=1 And Ref.MRPCostSheetID=cs.pRowID),0) As IsVPO, " & _
                        " poh.pRowID As POMRPHdrID " & _
                        " From POMRPCostsheet cs inner join POMRPHdr poh on poh.pRowID=cs.POMRPHdrID " & _
                        " Inner Join vwMaterialMst mm On mm.pRowID = cs.MaterialID Left Join  vwMaterialMst rm on Isnull(cs.RMaterialID,mm.RMaterialID) = rm.pRowID " & _
                        " Inner Join CategoryMst catg On catg.CategoryID = mm.CategoryID " & _
                        " Left Join sysData22 sysCal On sysCal.GenID = '04' AND sysCal.MainID = '00'  " & _
                        "              AND sysCal.SubID = ISNULL(cs.CalFormulaID, mm.CalFormulaID) " & _
                        " Left Join GenMst gdCatg On gdCatg.pGenRowID = catg.CategoryID " & _
                        " Left Join GenMst gdColor On gdColor.pGenRowID = cs.ColorID " & _
                        " Left Join GenMst gdUnit On gdUnit.pGenRowID = Isnull(cs.CUnitID,'') " & _
                        " Left Join AssoHeader Asso On Asso.pRowID = cs.VendorID " & _
                        " Where poh.POItemDtlID=  '" & Trim(strpRowID) & "' " & IIf(Not LoadViaAjax, "And poh.pRowID='" & strPoMRPHdrID & "'", "") & " And cs.ComponentType = 1  and cs.recEnable=1 "
            ' -------------------------------------------------------------------------------------

            ' ---- Production Activity and Overheads (Vendor's & Export's) ------------------------
            strSQL &= " UNION " & _
                " Select '999' As CSTYPE,cs.pRowID As CSRowID, cs.ComponentType, cs.SeqNo, cs.Rate, cs.BaseConsumption, " & _
                " cs.WastePage, cs.Consumption, cs.numVal1, cs.numVal2, cs.numVal3, " & _
                " cs.ComponentValue, cs.ComponentValueModified, cs.ComponentFormula, cs.AddOnInfo, " & _
                " ISNULL(cs.ComponentID,'') As ComponentID, ISNULL(gdParam.MainDescr,'') as ComponentDescr, " & _
                " 0 As ItemTypeID, '' as ItemNo, '' As CategoryID, '' as CategoryDs, 0 As IsColor, 0 as IsSize, " & _
                " " & _
                " Convert(varchar(max),'') As ColorSizeDetails, " & _
                " " & _
                " ISNULL(cs.ColorID,'') As ColorID, '' as ColorDs, cs.MaterialWidth, '' As UnitID, '' As UnitDs, " & _
                " '' As CalFormulaID, '' As CalFormulaDs, 0 As CalFormulaL, 0 As CalFormulaW, 0 As CalFormulaH, 0 As CalFormulaNo, " & _
                " 0 As Weight, 0 as recDirty, 1 As IsIncluded, -1 As PackType,'' as RMaterialID,'' as RMaterialDescr,0 as Buy,cs.pRowID as CSID,isnull(cs.VendorID,'') as VendorID,isnull(Asso.DisplayName,'') as VendorName,Isnull(PackingMatCalType,0) As PackingMatCalType,Isnull(PackingMatCalValue,0) As PackingMatCalValue,IsNull(cs.TotalConsumptionQty,0) As TotalConsumptionQty,IsNull(cs.TotalRMaterialQty,0) As TotalRMaterialQty,Isnull(cs.ItemOQty,0) As ItemOQty,0 As IsVPO, " & _
                " poh.pRowID As POMRPHdrID " & _
                " From POMRPCostSheet cs inner join POMRPHdr poh on poh.pRowID=cs.POMRPHdrID  " & _
                " Inner Join GenMst gdParam On gdParam.pGenRowID = cs.ComponentID " & _
                " Left Join AssoHeader Asso On Asso.pRowID = cs.VendorID " & _
               " Where poh.POItemDtlID=  '" & Trim(strpRowID) & "' " & IIf(Not LoadViaAjax, "And poh.pRowID='" & strPoMRPHdrID & "'", "") & " And cs.ComponentType=2 and cs.recEnable=1 "
            ' -------------------------------------------------------------------------------------
            strSQL &= " UNION " & _
                "Select '888' As CSTYPE, MRPcs.pRowID As CSRowID, MRPcs.ComponentType, MRPcs.SeqNo, MRPcs.Rate, " & _
                " MRPcs.BaseConsumption,MRPcs.WastePage, MRPcs.Consumption, MRPcs.numVal1, MRPcs.numVal2, MRPcs.numVal3," & _
                " MRPcs.ComponentValue, MRPcs.ComponentValueModified, MRPcs.ComponentFormula, MRPcs.AddOnInfo, " & _
                " ISNULL(MRPcs.ComponentID,'') As ComponentID, ISNULL(gdParam.MainDescr,'') as ComponentDescr,  0 As ItemTypeID," & _
                " '' as ItemNo, '' As CategoryID, '' as CategoryDs, 0 As IsColor, 0 as IsSize, Convert(varchar(max),'') As " & _
                " ColorSizeDetails, ISNULL(MRPcs.ColorID,'') As ColorID, '' as ColorDs, MRPcs.MaterialWidth, '' As UnitID, '' " & _
                " As UnitDs, '' As CalFormulaID, '' As CalFormulaDs, 0 As CalFormulaL, 0 As CalFormulaW, 0 As CalFormulaH, 0 As " & _
                " CalFormulaNo, 0 As Weight, 0 as recDirty, 1 As IsIncluded, -1 As PackType,'' as RMaterialID,'' as RMaterialDescr,0 as " & _
                " Buy,MRPcs.pRowID as CSID,isnull(MRPcs.VendorID,'') as VendorID,isnull(Asso.DisplayName,'') as VendorName, " & _
                " Isnull(PackingMatCalType,0) As PackingMatCalType,Isnull(PackingMatCalValue,0) As PackingMatCalValue,  " & _
                " IsNull(MRPcs.TotalConsumptionQty,0) As TotalConsumptionQty,IsNull(MRPcs.TotalRMaterialQty,0) As TotalRMaterialQty,Isnull(MRPcs.ItemOQty,0) As ItemOQty,0 As IsVPO, " & _
                " poh.pRowID As POMRPHdrID " & _
                " From POMrpCostsheet MRPcs inner join POMRPHdr poh on poh.pRowID=MRPcs.POMRPHdrID " & _
                " Inner Join GenMst gdParam On gdParam.pGenRowID = MRPcs.ComponentID " & _
                " Left Join AssoHeader Asso On Asso.pRowID = MRPcs.VendorID " & _
                " Where poh.POItemDtlID=  '" & Trim(strpRowID) & "' " & IIf(Not LoadViaAjax, "And poh.pRowID='" & strPoMRPHdrID & "'", "") & " And MRPcs.ComponentType in ( 8, 9) and MRPcs.recEnable=1 "

            strSQL &= " Order by ComponentType, ItemTypeID, SeqNo, CSRowID "

            ds = CommonFxn.GetData(strSQL)
            If dtCostsheet Is Nothing Then
                dtCostsheet = ds.Tables(0)
            Else
                dtCostsheet.Clear()
                dtCostsheet = ds.Tables(0)
            End If

            If dtCostsheet.Rows.Count > 0 Then
                Dim i As Integer = 0

                If LoadViaAjax Then
                    Me.strPoMRPHdrID = Trim(dtCostsheet.Rows(i).Item("POMRPHdrID"))
                End If

                For i = 0 To dtCostsheet.Rows.Count - 1
                    If Trim(dtCostsheet.Rows(i).Item("CSRowID")) <> "" AndAlso Val(dtCostsheet.Rows(i).Item("ComponentType")) = 1 Then
                        ' strMaterialsID = strMaterialsID + "~" + dtCostsheet.Rows(i).Item("ComponentID").ToString() + "|" + "0"
                        'strMaterialsDsc = strMaterialsDsc + "~" + Replace(dtCostsheet.Rows(i).Item("ComponentDescr").ToString(), "'", "")
                    End If
                Next
            End If
            ' ===========================================================================================================

            '-----------------------------Load Raw Material & Process----------------------------------------------------------
            LoadRawMaterial()
            '------------------------------------------------------------------------------------------------------------

            '-----------------------------load InputMaterial-------------------------------------------------------------
            LoadInputMaterial()
            '------------------------------------------------------------------------------------------------------------
            '-----------------------------load OutputMaterial-------------------------------------------------------------
            LoadOutputMaterial()
            '------------------------------------------------------------------------------------------------------------

        End Sub

        Private Sub LoadRawMaterial()
            ' If Trim(strPoMRPHdrID) = "" Then Exit Sub
            Dim sQuery As String
            sQuery = " Select Mat.ItemTypeID As CSTYPE, " & _
                   " RMat.ItemNo As RMat_No,Isnull(RMat.ItemDescr,'') As RMat_Descr,Isnull(Color.MainDescr,'') As ColorDS,Isnull(RMat.CategoryID,'') As RMat_CatID,Isnull(RM.CUnitID,'') As CUnitID,Isnull(CUnit.MainDescr,'') As CUnitDs,Isnull(RM.PUnitID,'') As PUnitID,Isnull(PUnit.MainDescr,'') As PUnitDs," & _
                   " Isnull(RM.ColorID,'') As ColorID,RMat.Numval1 As IsColor,RMat.Numval1 As IsSize, " & _
                   " RM.pRowID,RM.POMRPCSID,RM.RMaterialID,Isnull(RM.ColorID,'') As ColorID,Isnull(RM.Width,'') As Width,Isnull(RM.QtyCalType,0) As QtyCalType,Isnull(RM.QtyCal,0) As QtyCal,Isnull(RM.Qty,0) As Qty,Isnull(RM.ReqTotalQty,0) As ReqTotalQty," & _
                   " Isnull(RM.Rate,0) As Rate,Isnull(RM.TotalAmount,0) As TotalAmount,RM.recDirty,RM.recEnable," & _
                   " Isnull((Select Sum(Isnull(Ref.ActualRefQty,0)) from VPOMRPRef Ref Inner Join VPOItemDtl VDtl on  VDtl.pRowID=Ref.VPOItemDtlID Where Ref.recEnable=1 And VDtl.recEnable=1 And Isnull(Ref.MRPRefType,0)=1 And Ref.MRPCostSheetID=RM.POMRPCSID And Ref.MRPRawMaterialID=RM.pRowID),0) IsVPO " & _
                   " from POMRPRawMaterial RM " & _
                   " Inner Join POMRPCostSheet CS on CS.pRowID=RM.POMRPCSID " & _
                   " Left Join vwMaterialMst Mat on Mat.pRowID=CS.MaterialID " & _
                   " Left Join vwMaterialMst RMat on RMat.pRowID=RM.RMaterialID " & _
                   " Left Join GenMst Color On Color.pGenRowID=RM.ColorID And Color.GenID='010'" & _
                   " LEFT JOIN GenMst CUnit On CUnit.pGenRowID =Isnull(RM.CUnitID,'') " & _
                   " LEFT JOIN GenMst PUnit On PUnit.pGenRowID = Isnull(RM.PUnitID,'') " & _
                   " Where CS.ComponentType=1 And CS.recEnable=1 And CS.POMRPHdrID='" & Trim(strPoMRPHdrID) & "'  "

            sQuery &= "         " & Chr(253) & "            "
            sQuery &= " Select Mat.ItemTypeID As CSTYPE,MProc.POMRPRMID As POMRPRMID,MProc.pRowID As Row_ID,MProc.RMaterialID,MProc.MaterialID,MProc.POMRPCSID As MRPCS_ID,MProc.MaterialID, MProc.SeqNo, MProc.ProcessID, ISNULL(gmProc.MainDescr,'') As ProcessDescr, MProc.AddOnInfo, MProc.Rate, MProc.WastePage, 1 As IsSelected, 0 As recDirty,isnull(MProc.Processor,'') As Processor,isnull(Asso.DisplayName,'') As ProcessorName,Isnull(TotalQty,0) As TotalQty,Isnull(TotalOutQty,0) As TotalOutQty,Isnull(TotalValue,0) As TotalValue " & _
                     " From POMRPProcActivity MProc " & _
                     " Join GenMst gmProc On gmProc.pGenRowID = MProc.ProcessID And GenID = '045' And numVal3 = 8 " & _
                     " left join AssoHeader Asso On Asso.pRowID = MProc.Processor " & _
                     " left join POMRPCostSheet CS On CS.pRowID = MProc.POMRPCSID  " & _
                     " left join vwMaterialMst Mat On Mat.pRowID = CS.MaterialID  " & _
                     " Where  POMRPCSID in ( Select pRowID from POMRPCostSheet Where POMRPHDRID='" & strPoMRPHdrID & "') Order By MProc.SeqNo"

            ds = CommonFxn.GetData(sQuery)
            dt_RawMaterial = ds.Tables(0)
            dt_RawMatProcess = ds.Tables(1)
        End Sub

        Private Sub LoadOutputMaterial()
            If Trim(strpRowID) = "" Then Exit Sub

            Dim strSQL As String

            ' == Build Query ============================================================================================
            ' ---- Load Costsheet of Material -----------------------------------------------------
            strSQL = " select POMOM.pRowID,POMOM.POMRPHdrID,POMOM.POMRPCostSheetID,POMOM.POMRPProcID,POMOM.MaterialID,replace(Isnull(LTRIM(RTRIM(iMst.ItemDescr)),''),'''','') MaterialDescr,Isnull(Left(ItemNo,2) + Convert(varchar,Convert(int,Substring(ItemNo,3,8))),'') as Item_Code " & _
                   " ,POMOM.Quantity, POMOM.AddOnInfo , POMOM.recEnable from POMRPOutputmaterial POMOM " & _
                   " INNER Join POMRPCostsheet PoMCS on PoMCS.pRoWID=POMOM.PoMRPCostSheetID " & _
                   " INNER Join ItemMst iMst on iMst.pRowID=POMOM.MaterialID  " & _
                   " Left Join GenMst on GenMst.pGenRowID = iMst.ProdID And GenID = '035'  " & _
                   " where POMOM.PoMRPHdrID= '" & Trim(strPoMRPHdrID) & "' and POMOM.recEnable=1 and PoMCS.recEnable=1 "
            ' -------------------------------------------------------------------------------------
            ds = CommonFxn.GetData(strSQL)
            dtOutputMaterial = ds.Tables(0)

            ' ===========================================================================================================

        End Sub

        Private Sub LoadInputMaterial()
            If Trim(strpRowID) = "" Then Exit Sub

            Dim strSQL As String

            ' == Build Query ============================================================================================
            ' ---- Load Costsheet of Material -----------------------------------------------------
            strSQL = " select POMIM.pRowID,POMIM.POMRPHdrID,POMIM.POMRPCostSheetID,POMIM.POMRPProcID,POMIM.MaterialID,mMst.ItemDescr MaterialDescr,mMst.ItemNo as Item_Code " & _
                   " ,POMIM.Quantity, POMIM.numVal1, POMIM.recEnable from POMRPInputmaterial POMIM " & _
                   " INNER Join POMRPCostsheet PoMCS on PoMCS.pRoWID=POMIM.PoMRPCostSheetID " & _
                   " INNER Join vwMaterialMst mMst on mMst.pRowID=POMIM.MaterialID and POMIM.numVal1=0 " & _
                   " where POMIM.PoMRPHdrID= '" & Trim(strPoMRPHdrID) & "' and POMIM.recEnable=1 and PoMCS.recEnable=1 "
            strSQL &= " UNION " & _
                   " select POMIM.pRowID,POMIM.POMRPHdrID,POMIM.POMRPCostSheetID,POMIM.POMRPProcID,POMIM.MaterialID,replace(Isnull(LTRIM(RTRIM(ItemDescr)),''),'''','') MaterialDescr,Isnull(Left(ItemNo,2) + Convert(varchar,Convert(int,Substring(ItemNo,3,8))),'') as Item_Code," & _
                   " POMIM.Quantity, POMIM.numVal1, POMIM.recEnable from POMRPInputmaterial POMIM " & _
                   " INNER Join POMRPCostsheet PoMCS on PoMCS.pRoWID=POMIM.PoMRPCostSheetID " & _
                   " INNER Join ItemMst iMst on iMst.pRowID=POMIM.MaterialID and POMIM.numVal1=1 " & _
                   " Left Join GenMst on GenMst.pGenRowID = iMst.ProdID And GenID = '035'  " & _
                   " where POMIM.PoMRPHdrID= '" & Trim(strPoMRPHdrID) & "' and POMIM.recEnable=1 and PoMCS.recEnable=1  "
            ' ------------------------------------------------------------------------------------
            strSQL &= " Order by POMIM.POMRPCostSheetID "

            ds = CommonFxn.GetData(strSQL)
            dtInputMaterial = ds.Tables(0)

            ' ===========================================================================================================

        End Sub

#End Region

#Region " Bind C1 Window "
        Private Sub BuildDocMenu()
            Dim c1MenuItem As New C1MenuItem
            mnuPOOptions.Items.Clear()
            'New MRP Generate Mode
            If intMode = 0 Then
                ' --- Save MRP ------------------------------------
                If btnSave.Visible Then
                    c1MenuItem = FrontObject.CreateC1MenuItem(0, "Save ", "javascript:ClickServerSizeButton(" & Chr(34) & btnSave.ClientID & Chr(34) & ")")
                    mnuPOOptions.Items.Add(c1MenuItem)
                End If
                ' ------------------------------------------------
            Else

            End If

            'Edit MRP Mode
            If intMode = 1 Then
                ' --- Update MRP ------------------------------------
                If btnUpdate.Visible Then
                    c1MenuItem = FrontObject.CreateC1MenuItem(0, "Update", "javascript:ClickServerSizeButton(" & Chr(34) & btnUpdate.ClientID & Chr(34) & ")", "..\sysImages\icon_Save.gif")
                    mnuPOOptions.Items.Add(c1MenuItem)
                End If
                ' ------------------------------------------------

                ' --- Delete MRP -----------------------------------
                If btnDelete.Visible Then
                    c1MenuItem = FrontObject.CreateC1MenuItem(0, " Delete", "javascript:ClickServerSizeButton(" & Chr(34) & btnDelete.ClientID & Chr(34) & ")", FrontObject.GetIcon(FrontCommon.IconInfoTypeEnum.CrossRed))
                    mnuPOOptions.Items.Add(c1MenuItem)
                End If
                ' ------------------------------------------------

                ' --- Hold MRP ------------------------------------
                If btnHold.Visible Then
                    c1MenuItem = FrontObject.CreateC1MenuItem(0, "Hold", "javascript:ClickServerSizeButton(" & Chr(34) & btnHold.ClientID & Chr(34) & ")", FrontObject.PurchaseOrderStatus(20))
                    mnuPOOptions.Items.Add(c1MenuItem)
                End If
                ' ------------------------------------------------               
                ' --- Close MRP -----------------------------------
                If btnClose.Visible Then
                    c1MenuItem = FrontObject.CreateC1MenuItem(0, " Close", "javascript:ClickServerSizeButton(" & Chr(34) & btnClose.ClientID & Chr(34) & ")", FrontObject.PurchaseOrderStatus(65))
                    mnuPOOptions.Items.Add(c1MenuItem)
                End If
                ' ------------------------------------------------

                ' --- Delete MRP -----------------------------------
                'If btnDelete.Visible Then
                '    c1MenuItem = FrontObject.CreateC1MenuItem(0, " Delete", "javascript:ClickServerSizeButton(" & Chr(34) & btnDelete.ClientID & Chr(34) & ")", FrontObject.GetIcon(FrontCommon.IconInfoTypeEnum.CrossRed))
                '    mnuMRP.Items.Add(c1MenuItem)
                'End If
                ' ------------------------------------------------
                '--- Rework MRP -----------------------------------
                If btnRework.Visible Then
                    c1MenuItem = FrontObject.CreateC1MenuItem(0, " Rework", "javascript:ClickServerSizeButton(" & Chr(34) & btnRework.ClientID & Chr(34) & ")", FrontObject.GetIcon(FrontCommon.IconInfoTypeEnum.UndoIcon))
                    mnuPOOptions.Items.Add(c1MenuItem)
                End If
                ' ------------------------------------------------

                '--- Verify MRP -----------------------------------
                If btnVerify.Visible Then
                    c1MenuItem = FrontObject.CreateC1MenuItem(0, " Verify", "javascript:ClickServerSizeButton(" & Chr(34) & btnVerify.ClientID & Chr(34) & ")", FrontObject.GetIcon(FrontCommon.IconInfoTypeEnum.ReadyStar))
                    mnuPOOptions.Items.Add(c1MenuItem)
                End If
                ' ------------------------------------------------

                ' --- Approve MRP ----------------------------------
                If btnApprove.Visible Then
                    c1MenuItem = FrontObject.CreateC1MenuItem(0, " Approve", "javascript:ClickServerSizeButton(" & Chr(34) & btnApprove.ClientID & Chr(34) & ")", FrontObject.MRPStatus(70, , True))
                    mnuPOOptions.Items.Add(c1MenuItem)
                End If
                ' ------------------------------------------------

                ' --- General Order Tracking ---------------------
                If btnOrderTracking.Visible Then
                    c1MenuItem = FrontObject.CreateC1MenuItem(0, " General Order Tracking", "javascript:jsCallMasterForm(" & Chr(34) & "GOT" & Chr(34) & "," & Chr(34) & strPoMRPHdrID & Chr(34) & ")")
                    mnuPOOptions.Items.Add(c1MenuItem)
                End If
                ' ------------------------------------------------

                ' === Print Sub Menu ================================================================
                'c1MenuItem = FrontObject.CreateC1MenuItem(0, " Print", "javascript:PrintDocs('MRPPRINT','" & Trim(strpRowID) & "','POMRP',1)", "..\sysImages\Print.jpg")
                'mnuMRP.Items.Add(c1MenuItem)


                'c1MenuItem = FrontObject.CreateC1MenuItem(0, " General Order Tracking", "javascript:PrintDocs('GeneralOrderTracking','" & Trim(strPoMRPHdrID) & "','POMRP',1)", "..\sysImages\Print.jpg")
                'mnuMRP.Items.Add(c1MenuItem)
                c1MenuItem = FrontObject.CreateC1MenuItem(0, " Print", "", "..\sysImages\Print.jpg")
                mnuPOOptions.Items.Add(c1MenuItem)
                FrontObject.CreateChildC1MenuItem(c1MenuItem, 101, "MRP Print", "javascript:PrintDocs('MRPPRINT','" & Trim(strpRowID) & "','POMRP',1)")
                FrontObject.CreateChildC1MenuItem(c1MenuItem, 102, "General Order Tracking", "javascript:PrintDocs('GeneralOrderTracking','" & Trim(strPoMRPHdrID) & "','POMRP',1)")
                ' --- Tab View / Classic View ---------------------------
                If (CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~56") = 1) Then
                    c1MenuItem = FrontObject.CreateC1MenuItem(0, IIf(IsTabView = 0, "Tab View", "Classic View"), "javascript:SetTabViewConfig(" & Chr(34) & "MRPTRANX" & Chr(34) & ",this,true);")
                    mnuPOOptions.Items.Add(c1MenuItem)
                End If
                ' --------------------------------------------------
                'Added by Amit Tiwari On 20-Nov-2014 For link of Print MRP
                'mnuMRP.Items(mnuMRP.Items.Count - 1).DisplayVisible = Trim(strpRowID) <> "" And Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~14")) < 1

                'strValue = CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "01")

                'FrontObject.CreateChildC1MenuItem(c1MenuItem, Val(strPOTypeID) + 102, "MRP Print ", "javascript:PrintDocs('MRPPRINT','" & Trim(strpRowID) & "','POMRP',1)")
                'FrontObject.CreateChildC1MenuItem(c1MenuItem, 199, "General Order Tracking", "javascript:PrintDocs('GeneralOrderTracking','" & Trim(strpRowID) & "','POMRP',1)")

            End If
            mnuPOOptions.ClickToOpen = CBool(CommonFxn.User.ScreenType)
        End Sub
#End Region

#Region "Validation & Other"
        Private Sub CheckMode()
            ' blnEdit = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")
            ' blnEditVendor = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "012")
            'blnApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020")
            'blnHold = blnApprove : If Not blnHold Then blnHold = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "018")
            'blnClose = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "024")
            'blnEditCritical = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "061")

            'blnEditPriceQuote = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "038")
            'blnEditImage = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "039")
            'blnEditTechnicalSpecs = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "040")
            'blnLogistics = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "041")

            'btnDelete.Visible = blnDelete And Val(dtHdr.Rows(0).Item("Status")) = 0
            'intMode = IIf(blnEdit And Val(dtHdr.Rows(0).Item("Status")) = 0, 2, 0)

            'blnEditCostsheet = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")
            'blnViewCostsheet = blnEditCostsheet Or CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "019")

            '-----------------------------------------
            'Torem Customization---By DK(21Feb 15)

            If intMode = 1 Then
                blnEdit = False : blnClose = False : blnApprove = False : blnVerify = False : blnHold = False : blnRework = False
                blnEdit = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")
                blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")
                blnClose = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "024")
                blnApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020")
                blnVerify = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "022")
                blnSendMail = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "026")
                blnHold = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "018")
                blnGeneralOrderTracking = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "046")
                blnViewCostsheet = True
                If iMRPStatus = 0 Then blnClose = False : blnApprove = False : blnRework = False : blnReadOnly = blnEdit : blnEditCostsheet = blnEdit

                If iMRPStatus = 20 Then blnEdit = False : blnDelete = False : blnClose = False : blnVerify = False : blnApprove = False : blnRework = blnHold : blnHold = False

                If iMRPStatus = 75 Then blnEdit = False : blnDelete = False : blnClose = False : blnRework = blnVerify : blnVerify = False

                If iMRPStatus = 70 Then blnEdit = False : blnDelete = False : blnVerify = False : blnRework = blnApprove : blnApprove = False : blnHold = False

                If iMRPStatus = 65 Or iMRPStatus = 50 Then blnApprove = False : blnHold = False : blnEdit = False : blnDelete = False : blnClose = False : blnVerify = False : blnRework = False

                btnClose.Visible = blnClose : btnApprove.Visible = blnApprove : btnUpdate.Visible = blnEdit : btnDelete.Visible = blnDelete : btnHold.Visible = blnHold : btnRework.Visible = blnRework : btnVerify.Visible = blnVerify : btnOrderTracking.Visible = blnGeneralOrderTracking

            Else
                blnEdit = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")
                blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")
                blnViewCostsheet = blnEdit : blnEditCostsheet = blnEdit : blnReadOnly = blnEdit
            End If

            '-----------------------------------------
        End Sub
#End Region

#Region "Ajax Method"
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Protected Function LoadMaterialProcessList1(ByVal MaterialID As String, ByVal iRow As Int16, ByRef TotalProcess As Int16, ByVal MRPCostSheetID As String) As String
            Dim strQry, strProcess As String
            strProcess = ""
            ' -- Load Process List --------------------------------------------- 
            If strPoMRPHdrID = "" Then
                strQry = " Select MaterialID, SeqNo, ProcessID, ISNULL(gmProc.MainDescr,'') As ProcessDescr, AddOnInfo, Rate, WastePage, 1 As IsSelected, 0 As recDirty,'' as Processor,'' as ProcessorName " & _
                         " From MaterialMstProcessDetail MProc " & _
                         " Join GenMst gmProc On gmProc.pGenRowID = MProc.ProcessID And GenID = '045' And numVal3 = 8 " & _
                         " Where MaterialID = '" & MaterialID & "' Order By SeqNo"
            Else
                strQry = " Select MaterialID, SeqNo, ProcessID, ISNULL(gmProc.MainDescr,'') As ProcessDescr, AddOnInfo, Rate, WastePage, 1 As IsSelected, 0 As recDirty,isnull(MProc.Processor,'')Processor,isnull(Asso.DisplayName,'')ProcessorName " & _
                        " From POMRPProcActivity MProc " & _
                        " Join GenMst gmProc On gmProc.pGenRowID = MProc.ProcessID And GenID = '045' And numVal3 = 8 " & _
                        " left join AssoHeader Asso On Asso.pRowID = MProc.Processor " & _
                        " Where MaterialID = '" & MaterialID & "' and POMRPCSID='" & MRPCostSheetID & "' Order By SeqNo"
            End If

            ' ----------------------------------------------------------------
            ds = CommonFxn.GetData(strQry)
            dtProcessList = ds.Tables(0)
            TotalProcess = dtProcessList.Rows.Count
            For intLoop = 0 To dtProcessList.Rows.Count - 1
                If intLoop > 0 Then strProcess &= "|"
                strProcess &= Trim(dtProcessList.Rows(intLoop).Item("ProcessID")) + "~"  'ProcessID Index--0
                strProcess &= Trim(dtProcessList.Rows(intLoop).Item("ProcessDescr")) & "~" 'ProcessDescr Index--1
                strProcess &= Trim(dtProcessList.Rows(intLoop).Item("AddOnInfo")) + "~" 'Addon Index--2
                strProcess &= Format(dtProcessList.Rows(intLoop).Item("Rate"), "0.000") + "~" 'Rate Index--3
                strProcess &= Format(dtProcessList.Rows(intLoop).Item("WastePage"), "0.000") + "~" 'WastePage Index--4
                strProcess &= Format(dtProcessList.Rows(intLoop).Item("IsSelected"), "0") + "~" 'IsSelected Index--5
                strProcess &= Trim(dtProcessList.Rows(intLoop).Item("Processor")) + "~" 'Processor Index--6
                strProcess &= Trim(dtProcessList.Rows(intLoop).Item("ProcessorName")) + "" 'ProcessorName Index--7

            Next
            Return strProcess
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Protected Function LoadMaterialProcessList(ByVal MaterialID As String, ByVal iRow As Int16, ByRef TotalProcess As Int16, ByVal MRPCostSheetID As String) As String
            Dim strQry, strProcess As String
            strProcess = ""
            ' -- Load Process List --------------------------------------------- 
            If strPoMRPHdrID = "" Then
                strQry = " Select MaterialID, SeqNo, ProcessID, ISNULL(gmProc.MainDescr,'') As ProcessDescr, AddOnInfo, Rate, WastePage, 1 As IsSelected, 0 As recDirty,'' as Processor,'' as ProcessorName " & _
                         " From MaterialMstProcessDetail MProc " & _
                         " Join GenMst gmProc On gmProc.pGenRowID = MProc.ProcessID And GenID = '045' And numVal3 = 8 " & _
                         " Where MaterialID = '" & MaterialID & "' Order By SeqNo"
            Else
                strQry = " Select MaterialID, SeqNo, ProcessID, ISNULL(gmProc.MainDescr,'') As ProcessDescr, AddOnInfo, Rate, WastePage, 1 As IsSelected, 0 As recDirty,isnull(MProc.Processor,'')Processor,isnull(Asso.DisplayName,'')ProcessorName " & _
                        " From POMRPProcActivity MProc " & _
                        " Join GenMst gmProc On gmProc.pGenRowID = MProc.ProcessID And GenID = '045' And numVal3 = 8 " & _
                        " left join AssoHeader Asso On Asso.pRowID = MProc.Processor " & _
                        " Where MaterialID = '" & MaterialID & "' and POMRPCSID='" & MRPCostSheetID & "' Order By SeqNo"
            End If

            ' ----------------------------------------------------------------
            ds = CommonFxn.GetData(strQry)
            dtProcessList = ds.Tables(0)
            TotalProcess = dtProcessList.Rows.Count
            For intLoop = 0 To dtProcessList.Rows.Count - 1
                strProcess &= "MaterialProcess_addItem('" & dtProcessList.Rows(intLoop).Item("ProcessID") & "',"
                strProcess &= "'" & dtProcessList.Rows(intLoop).Item("ProcessDescr") & "',"
                strProcess &= "'" & dtProcessList.Rows(intLoop).Item("AddOnInfo") & "',"
                strProcess &= Format(dtProcessList.Rows(intLoop).Item("Rate"), "0.000") & ","
                strProcess &= Format(dtProcessList.Rows(intLoop).Item("WastePage"), "0.000") & ","
                strProcess &= Format(dtProcessList.Rows(intLoop).Item("IsSelected"), "0") & ","
                strProcess &= "'" & dtProcessList.Rows(intLoop).Item("Processor") & "',"
                strProcess &= "'" & dtProcessList.Rows(intLoop).Item("ProcessorName") & "',"
                strProcess &= Format(iRow, "0") & ");" & vbNewLine
            Next
            Return strProcess
        End Function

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

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetRawMaterial(ByVal sMaterialID As String, ByVal iMatType As Integer) As String
            Dim str, sProcess, strMatQry As String
            str = ""
            Dim dr() As DataRow
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)


            If iMatType = 0 Then
                strMatQry = "Select 1 As IsSelected,'' As RowID,'' As POMRPCSID,RMat.pRowID As RMaterialID ,Isnull(RMat.ItemNo,'') As ItemNo,"
                strMatQry &= "'' As ColorID,'' As ColorDS,'' As Width,0 As TQTY,0 As ReqQty,0 As TAmt,"
                strMatQry &= "Isnull(RMat.ItemDescr,'') As ItemDescr,Isnull(RMat.CategoryID,'') As CategoryID,0 As IsPerCent,"
                strMatQry &= "Isnull(0,0) As Rate,Isnull(0,0) As WastePage,"
                strMatQry &= "Isnull(RMat.PurchUnitID,'') As CUnit,Isnull(CUnit.MainDescr,'') As CUnitDs,"
                strMatQry &= "Isnull(RMat.PurchUnitID2,'') As PUnit,Isnull(PUnit.MainDescr,'') As PUnitDs,"
                strMatQry &= "Isnull(RMat.numval1,0) As IsColor,Isnull(RMat.numval2,0) As IsWidth "
                strMatQry &= "from vwMaterialMst RMat "
                strMatQry &= "LEFT JOIN GenMst CUnit On CUnit.pGenRowID = RMat.PurchUnitID "
                strMatQry &= "LEFT JOIN GenMst PUnit On PUnit.pGenRowID = RMat.PurchUnitID2 "
                strMatQry &= "Where RMat.pRowID='" & sMaterialID & "' And RMat.RecEnable=1 "
                strMatQry &= "         " & Chr(253) & "            "
                strMatQry &= " Select '' As Row_ID,MaterialID, SeqNo, ProcessID, ISNULL(gmProc.MainDescr,'') As ProcessDescr, AddOnInfo, Rate, WastePage, 1 As IsSelected,0 As TotalValue, 0 As recDirty,'' as Processor,'' as ProcessorName " & _
                         " From MaterialMstProcessDetail MProc " & _
                         " Join GenMst gmProc On gmProc.pGenRowID = MProc.ProcessID And GenID = '045' And numVal3 = 8 " & _
                         " Where MaterialID = '" & sMaterialID & "' Order By SeqNo"
            Else
                strMatQry = "Select 1 As IsSelected,'' As RowID,'' As POMRPCSID,RMat.RMaterialID ,Isnull(Mst.ItemNo,'') As ItemNo,'' As ColorID,'' As ColorDS,'' As Width,0 As TQTY,0 As ReqQty,0 As TAmt,"
                strMatQry &= "Isnull(Mst.ItemDescr,'') As ItemDescr,Isnull(Mst.CategoryID,'') As CategoryID,"
                strMatQry &= "IsPerCent,Isnull(Rate,0) As Rate,Isnull(WastePage,0) As WastePage,"
                strMatQry &= "Isnull(Mst.PurchUnitID,'') As CUnit,Isnull(CUnit.MainDescr,'') As CUnitDs,Isnull(Mst.PurchUnitID2,'') As PUnit,Isnull(PUnit.MainDescr,'') As PUnitDs,"
                strMatQry &= "Isnull(Mst.numval1,0) As IsColor,Isnull(Mst.numval2,0) As IsWidth "
                strMatQry &= "from Material_RawMaterial RMat "
                strMatQry &= "Inner Join vwMaterialMst Mst on Mst.pRowID=RMat.RMaterialID "
                strMatQry &= "LEFT JOIN GenMst CUnit On CUnit.pGenRowID = Mst.PurchUnitID "
                strMatQry &= "LEFT JOIN GenMst PUnit On PUnit.pGenRowID = Mst.PurchUnitID2 "
                strMatQry &= "Where RMat.MaterialID='" & sMaterialID & "' And RMat.RecEnable=1 "
                strMatQry &= "         " & Chr(253) & "            "
                strMatQry &= " Select '' As Row_ID,MaterialID, SeqNo, ProcessID, ISNULL(gmProc.MainDescr,'') As ProcessDescr, AddOnInfo,Rate, WastePage, 1 As IsSelected,0 As TotalValue, 0 As recDirty,'' as Processor,'' as ProcessorName " & _
                       " From MaterialMstProcessDetail MProc " & _
                       " Join GenMst gmProc On gmProc.pGenRowID = MProc.ProcessID And GenID = '045' And numVal3 = 8 " & _
                       " Where MaterialID In (Select RMaterialID from Material_RawMaterial Where MaterialID='" & sMaterialID & "') Order By SeqNo"


            End If
            Dataset = CommonFxn.GetData(strMatQry)
            If Dataset.Tables(0).Rows.Count < 1 Then Return ""

            For R = 0 To Dataset.Tables(0).Rows.Count - 1
                sProcess = ""
                dr = Dataset.Tables(1).Select("MaterialID='" & Trim(Dataset.Tables(0).Rows(R).Item("RMaterialID")) & "'")
                If dr.Length > 0 Then
                    For intLoop = 0 To dr.Length - 1
                        If intLoop > 0 Then sProcess &= "!"
                        sProcess &= Trim(dr(intLoop).Item("ProcessID")) & "^"  'ProcessID Index--0
                        sProcess &= Trim(dr(intLoop).Item("ProcessDescr")) & "^" 'ProcessDescr Index--1
                        sProcess &= Trim(dr(intLoop).Item("AddOnInfo")) & "^" 'Addon Index--2
                        sProcess &= Format(dr(intLoop).Item("Rate"), "0.000") & "^" 'Rate Index--3
                        sProcess &= Format(dr(intLoop).Item("WastePage"), "0.000") & "^" 'WastePage Index--4
                        sProcess &= Format(dr(intLoop).Item("IsSelected"), "0") & "^" 'IsSelected Index--5
                        sProcess &= Trim(dr(intLoop).Item("Processor")) & "^" 'Processor Index--6
                        sProcess &= Trim(dr(intLoop).Item("ProcessorName")) & "^" 'ProcessorName Index--7
                        sProcess &= Val(dr(intLoop).Item("TotalValue")) & "^" 'Processor Index--8
                        sProcess &= Trim(dr(intLoop).Item("Row_ID")) 'pRowID Table--9
                    Next

                End If

                If str <> "" Then str &= "|"
                str &= Val(Dataset.Tables(0).Rows(R).Item("IsSelected")) '0 Is Selected
                str &= "~" & Trim(Dataset.Tables(0).Rows(R).Item("RowID"))  '1 Row ID
                str &= "~" & Trim(Dataset.Tables(0).Rows(R).Item("POMRPCSID")) 'Cost Sheet ID 2
                str &= "~" & Trim(Dataset.Tables(0).Rows(R).Item("RMaterialID")) 'Raw Material ID 3
                str &= "~" & Trim(Dataset.Tables(0).Rows(R).Item("ItemNo")) 'Item No 4
                str &= "~" & Trim(Dataset.Tables(0).Rows(R).Item("ItemDescr")) 'Item Descr 5

                str &= "~" & Trim(Dataset.Tables(0).Rows(R).Item("CategoryID")) 'Cat_ID 6

                str &= "~" & Trim(Dataset.Tables(0).Rows(R).Item("CUnit")) '7
                str &= "~" & Trim(Dataset.Tables(0).Rows(R).Item("CUnitDs")) '8

                str &= "~" & Trim(Dataset.Tables(0).Rows(R).Item("PUnit")) '9
                str &= "~" & Trim(Dataset.Tables(0).Rows(R).Item("PUnitDs")) '10

                str &= "~" & Val(Dataset.Tables(0).Rows(R).Item("IsColor")) '11
                str &= "~" & Val(Dataset.Tables(0).Rows(R).Item("IsWidth")) '12

                str &= "~" & Trim(Dataset.Tables(0).Rows(R).Item("ColorID")) '13
                str &= "~" & Trim(Dataset.Tables(0).Rows(R).Item("ColorDS")) '14
                str &= "~" & Trim(Dataset.Tables(0).Rows(R).Item("Width")) '15

                str &= "~" & Val(Dataset.Tables(0).Rows(R).Item("IsPerCent")) '16
                str &= "~" & Val(Dataset.Tables(0).Rows(R).Item("WastePage")) '17
                str &= "~" & Val(Dataset.Tables(0).Rows(R).Item("TQTY")) '18
                str &= "~" & Val(Dataset.Tables(0).Rows(R).Item("ReqQty")) '19

                str &= "~" & Val(Dataset.Tables(0).Rows(R).Item("Rate")) '20
                str &= "~" & Val(Dataset.Tables(0).Rows(R).Item("TAmt")) '21
                str &= "~0" '22 IsVPO
                str &= "~" & sProcess '23 Process List

            Next

            Return str
        End Function


        'Get Currency Conv Rate
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetCurrencyConversionRate(ByVal strCurrID As String) As String
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            GetCurrencyConversionRate = CommonFxn.GetCurrencyConversionRate(strCurrID, CommonLayer.Common.CurrencyType.Local)
        End Function

        'Get Selected Sample /Item Costsheet
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function AddSelectedItem(ByVal strpRowID As String, ByVal intOption As Integer) As String
            Dim strAddString, strQry As String
            Dim dsItem As DataSet
            strQry = "" : strAddString = ""

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            If intOption = 1 Then '' From Item
                ' ---- Load Costsheet of Material -----------------------------------------------------
                strQry = " Select mm.ItemTypeID As CSTYPE, '' As CSRowID, cs.ComponentType, cs.SeqNo, cs.Rate, cs.BaseConsumption, " & _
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
                        " cs.Weight, 0 as recDirty, 1 As IsIncluded, ISNULL(cs.PackType, -1) As PackType,isnull(mm.RMaterialID,'')RMaterialID,isnull(rm.ItemDescr,'') as RMaterialDescr ,(case when mm.RMaterialID is null then 0 else 1 end)Buy,'a' as CSID,'' as VendorID,'' as VendorName, 0 As PackingMatCalType, 0 As PackingMatCalValue, 0 As TotalConsumptionQty, 0 As TotalRMaterialQty, 0 As ItemOQty," & _
                        " 0  As IsVPO " & _
                        " From ItemCostsheet cs " & _
                        " Inner Join vwMaterialMst mm On mm.pRowID = cs.MaterialID Left Join  vwMaterialMst rm on mm.RMaterialID = rm.pRowID" & _
                        " Inner Join CategoryMst catg On catg.CategoryID = mm.CategoryID " & _
                        " Left Join sysData22 sysCal On sysCal.GenID = '04' AND sysCal.MainID = '00'  " & _
                        "              AND sysCal.SubID = ISNULL(cs.CalFormulaID, mm.CalFormulaID) " & _
                        " Left Join GenMst gdCatg On gdCatg.pGenRowID = catg.CategoryID " & _
                        " Left Join GenMst gdColor On gdColor.pGenRowID = cs.ColorID " & _
                        " Left Join GenMst gdUnit On gdUnit.pGenRowID = mm.PurchUnitID " & _
                        " Where cs.ItemID = '" & Trim(strpRowID) & "' And cs.ComponentType = 1 "

                ' ---- Production Activity  ------------------------
                strQry &= " UNION " & _
                        " Select (Case cs.ComponentType When 2 Then '999' Else '888' End) As CSTYPE, '' As CSRowID, cs.ComponentType, cs.SeqNo, cs.Rate, cs.BaseConsumption, " & _
                        " cs.WastePage, cs.Consumption, cs.numVal1, cs.numVal2, cs.numVal3, " & _
                        " cs.ComponentValue, cs.ComponentValueModified, cs.ComponentFormula, cs.AddOnInfo, " & _
                        " ISNULL(cs.ComponentID,'') As ComponentID, ISNULL(gdParam.MainDescr,'') as ComponentDescr, " & _
                        " 0 As ItemTypeID, '' as ItemNo, '' As CategoryID, '' as CategoryDs, 0 As IsColor, 0 as IsSize, " & _
                        " " & _
                        " Convert(varchar(max),'') As ColorSizeDetails, " & _
                        " " & _
                        " ISNULL(cs.ColorID,'') As ColorID, '' as ColorDs, cs.MaterialWidth, '' As UnitID, '' As UnitDs, " & _
                        " '' As CalFormulaID, '' As CalFormulaDs, 0 As CalFormulaL, 0 As CalFormulaW, 0 As CalFormulaH, 0 As CalFormulaNo, " & _
                        " 0 As Weight, 0 as recDirty, 1 As IsIncluded, -1 As PackType,'' as RMaterialID,'' as RMaterialDescr,0 as Buy,'a' as CSID,'' as VendorID, '' as VendorName,  " & _
                        " 0 As PackingMatCalType, 0 As PackingMatCalValue, 0 As TotalConsumptionQty, 0 As TotalRMaterialQty, 0 As ItemOQty, " & _
                        " 0  As IsVPO " & _
                        " From ItemCostsheet cs " & _
                        " Inner Join GenMst gdParam On gdParam.pGenRowID = cs.ComponentID  " & _
                        " Where cs.ItemID = '" & Trim(strpRowID) & "' And cs.ComponentType in (2,8,9)"
                '-----------------------------------------------------------------------------------------

            ElseIf intOption = 2 Then                '' From SR
                ' ---- Load Costsheet of Material -----------------------------------------------------
                strQry = " Select mm.ItemTypeID As CSTYPE, '' As CSRowID, cs.ComponentType, cs.SeqNo, cs.Rate, cs.BaseConsumption, " & _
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
                    " cs.Weight, 0 as recDirty, 1 As IsIncluded, ISNULL(cs.PackType, -1) As PackType,isnull(mm.RMaterialID,'')RMaterialID,isnull(rm.ItemDescr,'') as RMaterialDescr ,(case when mm.RMaterialID is null then 0 else 1 end)Buy,'a' as CSID,' ' as VendorID,'' as VendorName, " & _
                    " 0 As PackingMatCalType, 0 As PackingMatCalValue, 0 As TotalConsumptionQty, 0 As TotalRMaterialQty, 0 As ItemOQty," & _
                    " 0  As IsVPO " & _
                    " From SampleCostSheet cs " & _
                    " Inner Join vwMaterialMst mm On mm.pRowID = cs.MaterialID Left Join  vwMaterialMst rm on mm.RMaterialID = rm.pRowID" & _
                    " Inner Join CategoryMst catg On catg.CategoryID = mm.CategoryID " & _
                    " LEFT JOIN sysData22 sysCal On sysCal.GenID = '04' AND sysCal.MainID = '00'  " & _
                    "              AND sysCal.SubID = ISNULL(cs.CalFormulaID, mm.CalFormulaID) " & _
                    " LEFT JOIN GenMst gdCatg On gdCatg.pGenRowID = catg.CategoryID " & _
                    " LEFT JOIN GenMst gdColor On gdColor.pGenRowID = cs.ColorID " & _
                    " LEFT JOIN GenMst gdUnit On gdUnit.pGenRowID = mm.PurchUnitID " & _
                    " Where cs.SRID = '" & Trim(strpRowID) & "' And cs.ComponentType = 1 "
                ' -------------------------------------------------------------------------------------

                ' ---- Production Activity ------------------------
                strQry &= " UNION " & _
                    " Select (Case cs.ComponentType When 2 Then '999' Else '888' End) As CSTYPE, '' As CSRowID, cs.ComponentType, cs.SeqNo, cs.Rate, cs.BaseConsumption, " & _
                    " cs.WastePage, cs.Consumption, cs.numVal1, cs.numVal2, cs.numVal3, " & _
                    " cs.ComponentValue, cs.ComponentValueModified, cs.ComponentFormula, cs.AddOnInfo, " & _
                    " ISNULL(cs.ComponentID,'') As ComponentID, ISNULL(gdParam.MainDescr,'') as ComponentDescr, " & _
                    " 0 As ItemTypeID, '' as ItemNo, '' As CategoryID, '' as CategoryDs, 0 As IsColor, 0 as IsSize, " & _
                    " " & _
                    " Convert(varchar(max),'') As ColorSizeDetails, " & _
                    " " & _
                    " ISNULL(cs.ColorID,'') As ColorID, '' as ColorDs, cs.MaterialWidth, '' As UnitID, '' As UnitDs, " & _
                    " '' As CalFormulaID, '' As CalFormulaDs, 0 As CalFormulaL, 0 As CalFormulaW, 0 As CalFormulaH, 0 As CalFormulaNo, " & _
                    " 0 As Weight, 0 as recDirty, 1 As IsIncluded, -1 As PackType,'' as RMaterialID,'' as RMaterialDescr,0 as Buy ,'a' as CSID,' ' as VendorID,'' as VendorName, " & _
                    " 0 As PackingMatCalType, 0 As PackingMatCalValue, 0 As TotalConsumptionQty, 0 As TotalRMaterialQty, 0 As ItemOQty," & _
                    " 0  As IsVPO " & _
                    " From SampleCostSheet cs " & _
                    " Inner Join GenMst gdParam On gdParam.pGenRowID = cs.ComponentID " & _
                    " Where cs.SRID = '" & Trim(strpRowID) & "' And cs.ComponentType in (2,8,9) "
                ' -------------------------------------------------------------------------------------

                '' -------------------------------------------------------------------------------------
            Else              '' From PO
                ' ---- Load Costsheet of Material -----------------------------------------------------
                Me.strpRowID = strpRowID
                LoadMRPCostsheet(True)
            End If

            If dtCostsheet Is Nothing AndAlso Trim(strQry) <> "" Then
                strQry &= " Order by ComponentType, ItemTypeID, SeqNo, CSRowID "
                dsItem = CommonFxn.GetData(strQry)
                dtCostsheet = dsItem.Tables(0)
            End If

            ' ---- Bind Data with Javascript Function ----------------------------
            strAddString &= BuildClientSideScript_MRPCostSheet_Component("MRPCostsheetMaterial", 1, "", True)
            strAddString &= BuildClientSideScript_MRPCostSheet_Component("MRPCostsheetProduction", 2, True)
            strAddString &= BuildClientSideScript_MRPCostSheet_Component("VendorsOverhead", 8, True)
            strAddString &= BuildClientSideScript_MRPCostSheet_Component("ExportsOverhead", 9, True)
            ' --------------------------------------------------------------------

            ' ---- Load Input/Output Materials Against Production Activity -------
            If intOption = 3 Then
                strAddString &= BuildClientSideScript_InputMaterial(True)
                strAddString &= BuildClientSideScript_OutputMaterial(True)
            End If
            '---------------------------------------------------------------------

            ' ---- Calculate MRP Cost --------------------------------------------
            strAddString &= "CalcMRPCSCost(1);" & vbNewLine
            strAddString &= "CalcMRPCSCost(2);" & vbNewLine
            strAddString &= "CalcMRPCSCost(8);" & vbNewLine
            strAddString &= "CalcMRPCSCost(9);" & vbNewLine
            ' --------------------------------------------------------------------

            Return strAddString
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SetPOItemVisibility(ByVal strPOItemHdrID As String, ByVal intHotStatus As Int16) As Int16
            POFxn = New POClass(HttpContext.Current.Session("CommonFxn"))
            Return POFxn.SetPOItemVisibility(strPOItemHdrID, intHotStatus)
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetUnitConversion(ByVal sUnit1 As String, ByVal sUnit12 As String) As String
            Dim strQry, strValue As String
            Dim dsUnit As DataSet
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            strQry = ""
            strValue = ""

            If Trim(sUnit1) = "" And Trim(sUnit12) = "" Then Return ""

            strQry = "Select numval1 from GenDetailUnitConversion Where UnitID1='" & sUnit1 & "' And UnitID2='" & sUnit12 & "' "
            strQry &= "          " & Chr(253) & "            "
            strQry &= "Select numval1 from GenDetailUnitConversion Where UnitID1='" & sUnit12 & "' And UnitID2='" & sUnit1 & "' "

            dsUnit = CommonFxn.GetData(strQry)


            If dsUnit.Tables(0).Rows.Count > 0 Then
                strValue = "F"
                strValue &= "|" & Val(dsUnit.Tables(0).Rows(0).Item("numval1"))
                Return strValue
            End If

            If dsUnit.Tables(1).Rows.Count > 0 Then
                strValue = "L"
                strValue &= "|" & Val(dsUnit.Tables(1).Rows(0).Item("numval1"))
                Return strValue
            End If






            Return strValue
        End Function


#End Region

#Region "ErrorHandling"
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

#Region "Display HTML"
        Public Sub DisplayMRPCostSheet_MultipleMaterial()
            'FrontObject.Add2DropDown(cboItemType, Dataset.Tables(0).Rows(intloop).Item("MainDescr"), Dataset.Tables(0).Rows(intloop).Item("MainID"))

            If dt_MaterialType.Rows.Count > 0 Then
                For intloop = 0 To dt_MaterialType.Rows.Count - 1
                    Response.Write("<table name='exHdrMaterial' id='exHdrMaterial' cellspacing='0' cellpadding='0' width='100%' border='0'> ")
                    Response.Write("<tr class='silver' height='24'>")
                    Response.Write("<td align='left' valign='middle' class='BorderTopSilver BorderLeftSilver Bold SmallCaps'>")
                    Response.Write(dt_MaterialType.Rows(intloop).Item("MainDescr"))
                    Response.Write("</td>")
                    Response.Write("<td align='right' class='BorderTopSilver'>")
                    'Response.Write("&nbsp;<input type='text' name='txtCSCost_" & intloop & "' id='txtCSCost_" & intloop & "' style='width:60px;Text-Align:Right;Font-Weight:normal;Color:black;' />&nbsp; ")

                    strValue = "javascript:OpenMaterialHelp1('hdMatType_AddRowID_" & intloop & "','txtMatDS_" & intloop & "'," & Chr(34) & dt_MaterialType.Rows(intloop).Item("MainID") & Chr(34) & ")"


                    Response.Write("<input type='hidden' name='hdMatType_AddRowID_" & intloop & "' id='hdMatType_AddRowID_" & intloop & "' value='' />")
                    Response.Write("<input type='hidden' name='hdMatType_AddRowDS_" & intloop & "' id='hdMatType_AddRowDS_" & intloop & "'  value='' />")

                    Response.Write("<input type='text' name='txtMatDS_" & intloop & "' id='txtMatDS_" & intloop & "' " _
                                   & " style='width:0px;height:0px;' value='' onfocus='javascript:Mat_HelpSelected(" & Chr(34) & intloop & Chr(34) & ")' ></input>")

                    Response.Write("<input type='hidden' name='hdMatTypeID_" & intloop & "' id='hdMatTypeID_" & intloop & "' value='" & Trim(dt_MaterialType.Rows(intloop).Item("MainID")) & "' />")

                    Response.Write("&nbsp;<img title='Add New' style='cursor: pointer' onclick=" & strValue & " " _
                   & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' " _
                   & " alt='Select' name='imgHelp' />&nbsp;")

                    strValue = "MATERIALNAV"
                    Response.Write("<img title='Configuration' style='cursor: pointer' onclick='jsCallMasterForm(" & Chr(34) & strValue & Chr(34) & ", " & Chr(34) & Chr(34) & ")' " _
                        & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/icon_toolbox.gif' " _
                        & " alt='Configure' name='imgHelp' />")

                    Response.Write("</td>")
                    Response.Write("</tr>")

                    'Table Start
                    Response.Write("<tr>")
                    Response.Write("<td colspan='2'>")

                    Response.Write("<table name='tblMaterialType_" & intloop & "' id='tblMaterialType_" & intloop & "' cellspacing='0' cellpadding='0' width='100%' border='0'> ")
                    Response.Write("</table>")
                    Response.Write("<br>")
                    Response.Write("</td>")
                    Response.Write("</tr>")
                    'Table Start
                    Response.Write("</table>")
                Next
            End If

        End Sub

        Public Sub DisplayMRPCostSheet()
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "Material")


            Response.Write("<table id='exHdrMaterial' name='exHdrMaterial' cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")

            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "Material" & Chr(34) & ", true)' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgMaterial' id='exImgMaterial' />")
            Response.Write("</td>")

            Response.Write("<td nowrap align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='Material' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "Material" & Chr(34) & ", true)'>")
            Response.Write("Material")
            Response.Write("</a></td>")

            Response.Write("<td name='exMaterialNot' id='exMaterialNot' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "", "none") & "' " _
                & " nowrap width='1%' align='center' valign='middle' class='BorderTopSilver'>")
            'Response.Write("<input type='text' name='txtCSPricePerUnit2' id='txtCSPricePerUnit2' readonly " _
            '    & " value='" & Format(dtHdr.Rows(0).Item("Cost1") + dtHdr.Rows(0).Item("Cost2") + dtHdr.Rows(0).Item("Cost8") + dtHdr.Rows(0).Item("Cost9"), "0.00") & "' class='InputBorder questext2 Bold' " _
            '    & " style='width:80px; background-Color: transparent; Text-Align:Right; Color:Red' />")
            Response.Write("</td>")

            Response.Write("<td name='exMaterial' id='exMaterial' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " nowrap width='1%' align='right' valign='middle' class='BorderTopSilver'>&nbsp;")

            'Generate Supplier PO--------------------------------------------> By Deepak 29 Nov 2014
            If (CommonFxn.GetOption(Trim(Mid("302041000", 1, 6)) & "001") And bln_VPOEnable) Then
                Response.Write("&nbsp;<a class='AncHomePage XXSmall' title='Generate Supplier PO' href=javascript:GenerateVPO('" & sMaterialTypeString & "'); >Generate Supplier PO</a>&nbsp;")
                Response.Write("&nbsp;&nbsp;<span class='AncHomePage XXSmall'>|</span>&nbsp;&nbsp;")
            End If
            'Generate Supplier PO--------------------------------------------> By Deepak 29 Nov 2014

            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='javascript:CopySheet(0);'>From Same Item</a>&nbsp;")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='javascript:CopySheet(1);'>From Any Item</a>&nbsp;")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='javascript:CopySheet(2);'>From Any Sample</a>&nbsp;")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='javascript:CopySheet(3);'>From Any PO</a>&nbsp;")

            Response.Write("</td>")

            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver BorderLeftWhite BorderRightSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")

            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "tblMaterial" & Chr(34) & ")' " & _
                " nowrap align='right' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;")

            Response.Write("<input type='hidden' name='hdMRP_Save' id='hdMRP_Save' />")
            Response.Write("<input type='hidden' name='hdMRP_AddRowID' id='hdMRP_AddRowID' />")
            Response.Write("<input type='hidden' name='hdMRP_AddRowDs' id='hdMRP_AddRowDs' />")
            Response.Write("<input type='text' name='hdMRP_AddRowDs_0' id='hdMRP_AddRowDs_0' " _
                & " style='width: 0px; height: 0px' onfocus='MRP_HelpSelected()' />")
            Response.Write("<input id='hdSetSample' style='width: 0px; height: 0px' onfocus='CallSampleDtlForm()' type='text' name='hdSetSample' />")
            Response.Write("<input type='hidden' name='hdSetSampleIDs' id='hdSetSampleIDs'/> ")

            Response.Write("</td>")
            Response.Write("</tr>")

            If dt_MaterialType.Rows.Count > 0 Then
                For T = 0 To dt_MaterialType.Rows.Count - 1
                    Dim MatTypeID, MatTypeName As String
                    MatTypeID = Trim(dt_MaterialType.Rows(T)("MainID"))
                    MatTypeName = Trim(dt_MaterialType.Rows(T)("MainDescr"))
                    Response.Write("<tr  id='exMaterial' name='exMaterial' style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
                    Response.Write("<td colspan='8' align='center' class='" & IIf(T > 0, "BorderTopSilver ", "") & " BorderLeftSilver BorderBottomSilver BorderRightSilver'>")
                    Response.Write("<table Id='Material_" & T & "' name='Material_" & T & "' width='97%'>")

                    DisplayMRPCSGroupHeader_Mat("Mat_" + MatTypeID, "Mat_" + MatTypeID, 1, MatTypeID, MatTypeName, CommonFxn.GetOption("301068000"), T)

                    Response.Write("</table>")

                    Response.Write("</td>")
                    Response.Write("</tr>")
                Next

            End If

            Response.Write("</table>")

            '================= MRP Costsheet Table ===================================================
            '================= MRP Material Table ===================================================


            '================= MRP Production Table ===================================================
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "Production")
            Response.Write("<br>")
            Response.Write("<table name='exHdrProduction' id='exHdrProduction' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")

            Response.Write("<tr class='silver' height='24'>")

            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "tblProduction" & Chr(34) & ", true)' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgtblProduction' id='exImgtblProduction' />")
            Response.Write("</td>")

            Response.Write("<td nowrap align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='Production' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "tblProduction" & Chr(34) & ", true)'>")
            Response.Write("Production")
            Response.Write("</a></td>")

            Response.Write("<td name='extblProductionNot' id='extblProductionNot' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "", "none") & "' " _
                & " nowrap width='1%' align='center' valign='middle' class='BorderTopSilver'>")
            'Response.Write("<input type='text' name='txtCSPricePerUnit2' id='txtCSPricePerUnit2' readonly " _
            '    & " value='" & Format(dtHdr.Rows(0).Item("Cost1") + dtHdr.Rows(0).Item("Cost2") + dtHdr.Rows(0).Item("Cost8") + dtHdr.Rows(0).Item("Cost9"), "0.00") & "' class='InputBorder questext2 Bold' " _
            '    & " style='width:80px; background-Color: transparent; Text-Align:Right; Color:Red' />")
            Response.Write("</td>")

            Response.Write("<td>")
            Response.Write("<input type='hidden' name='hdMRPProduction_Save' id='hdMRPProduction_Save' value='' />")
            Response.Write("</td>")

            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver BorderLeftWhite BorderRightSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")

            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "tblProduction" & Chr(34) & ")' " & _
                " nowrap align='right' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr>")
            Response.Write("<td colspan='6' width='100%' class='BorderLeftSilver'>")
            Response.Write("<table id='extblProduction' cellspacing='0' cellpadding='0' width='100%' border='0'>")

            DisplayMRPCSGroupHeader("Production", "Productions", 2, CommonFxn.GetOption("301085000", "045|"))

            Response.Write("</table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr>")
            Response.Write("<td colspan='6'noWrap width='2%' colspan='2' align='left' valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write("&nbsp;<input type='checkbox' name='chkUpdateItem' id='chkUpdateItem' value='0' onclick=javascript:SetCheckBoxByID(" & Chr(34) & "chkUpdateItem" & Chr(34) & "," & Chr(34) & "hdUpdateItem" & Chr(34) & ",false) />")
            Response.Write("&nbsp;<a class='questext' href=javascript:SetCheckBoxByID(" & Chr(34) & "chkUpdateItem" & Chr(34) & "," & Chr(34) & "hdUpdateItem" & Chr(34) & ",true) >Update Item Master Costsheet</a>&nbsp;")
            Response.Write("<input type='hidden' id='hdUpdateItem' name='hdUpdateItem' value='0'/> ")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='7' class='NinePX BorderTopSilver'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '================= End - Production Table =============================================
            '================= End - MRP Costsheet Table =============================================


            '======================Over head=====Added By Vinay Rai=======================================================

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "OverHead")
            '================= Style Costsheet Table ===================================================
            Response.Write("<table name='exHdrOverHead' id='exHdrOverHead' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='1' width='1020px' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "OverHead" & Chr(34) & ", true)' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgOverHead' id='exImgOverHead' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='2' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='OverHead' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "OverHead" & Chr(34) & ", true)'>")
            Response.Write("Over Head")
            Response.Write("</a></td>")

            Response.Write("<td name='exOverHeadNot' id='exOverHeadNot' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "", "none") & "' " _
                & " nowrap width='1%' align='center' valign='middle' class='BorderTopSilver'>")
            If intMode <> 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='CallSubmit()'/>")
            Response.Write("<input type='text' name='txtCSPricePerUnit2' id='txtCSPricePerUnit2' readonly " _
                & " value='' class='InputBorder questext2 Bold' " _
                & " style='width:80px; background-Color: transparent; Text-Align:Right; Color:Red' />")
            Response.Write("</td>")

            Response.Write("<td name='exOverHead' id='exOverHead' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " nowrap width='1%' align='center' valign='middle' class='BorderTopSilver'>&nbsp;</td>")

            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "OverHead" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;")
            Response.Write("<input type='hidden' name='hdOverHead_Save' id='hdOverHead_Save' />")
            Response.Write("<input type='hidden' name='hdOverHead_AddRowID' id='hdOverHead_AddRowID' />")
            Response.Write("<input type='hidden' name='hdOverHead_AddRowDs' id='hdOverHead_AddRowDs' />")
            Response.Write("<input type='text' name='hdStyleCostSheet_AddRowDs_0' id='hdStyleCostSheet_AddRowDs_0' " _
                & " style='width: 0px; height: 0px' onfocus='StyleCostsheetMaterial_HelpSelected()' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' Response.Write("<tr  name='exOverHead' id='exOverHead'style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "'>")
            ' Response.Write("<td colspan='6'>")
            'Response.Write("<table>")
            If blnVendorsOverhead Or CommonFxn.GetOption("301085000", "125|") Then
                DisplayOverHeadGroupHeader("VendorsOverhead", "Vendor's Overheads", 8, CommonFxn.GetOption("301085000", "125|"))
                DisplaySampleCSGroupFooter("Cost_Per_Unit", 0)
            End If
            DisplayOverHeadGroupHeader("ExportsOverhead", "Exports' Overheads", 9, CommonFxn.GetOption("301085000", "120|"))
            DisplaySampleCSGroupFooter("Price_Per_Unit", 0)
            'Response.Write("</table>")
            'Response.Write("</td></tr>")
            Response.Write("<tr><td colspan='6' class='FourPX BorderTopSilver'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '===============================================================================================================

        End Sub

        Public Sub DisplaySampleCSGroupFooter(ByVal strTotalFieldName As String, ByVal dblFieldValue As Double)
            strTotalFieldName = Replace(strTotalFieldName, "_", " ")
            Response.Write("<tr class='lightsilver' id='exOverHead' name='exOverHead' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td width='2%' colspan='2' align='right' valign='top' class='BorderBottom BorderLeftSilver'>&nbsp;</td>")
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

        Public Sub DisplayMRPCSGroupHeader_Mat(ByVal strCSContentID As String, ByVal strCSContentDs As String, ByVal intCSComponentType As Int16, ByVal CSTableType As String, ByVal sHeading As String, ByVal blnCanConfig As Boolean, ByVal iIntShow As Integer)
            Dim intCSShowNoShow As FrontCommon.FormContentShow
            Dim strFilterString, strValue, sHideShow As String
            Dim hasBreakup As Boolean
            Dim dblCSValue As Double
            sHideShow = "Material_" & iIntShow & ""
            intCSShowNoShow = FrontObject.GetFormConfig(dtFormConfig, sHideShow)
            ' ---- Initialize Variables -----------------------------------------------------------
            strFilterString = " ComponentType = " & intCSComponentType & " And CSTYPE='" & CSTableType & "' "

            dblCSValue = FrontObject.ComputeDataTable(dtCostsheet, "Sum(ComponentValue)", strFilterString)

            hasBreakup = intCSComponentType > 5 Or FrontObject.ComputeDataTable(dtCostsheet, "Sum(ComponentValue)", strFilterString) > 0 _
                 Or FrontObject.ComputeDataTable(dtCostsheet, "Sum(IsIncluded)", strFilterString) > 0 _
                Or dtCostsheet.Select(strFilterString & " And ComponentDescr <> ''").Length > 0

            'If hasBreakup Then
            '    intCSShowNoShow = FrontObject.GetFormConfig(dtFormConfig, strCSContentID)
            'Else : intCSShowNoShow = FrontCommon.FormContentShow.Collapse
            'End If
            ' -------------------------------------------------------------------------------------

            '================= Content =================================================================
            Response.Write("<tr height='22'>")

            Response.Write("<td nowrap width='1%' align='right' valign='middle'>")
            Response.Write("<img style='cursor: pointer' " & _
                    " onclick='ShowCSTree(" & Chr(34) & sHideShow & Chr(34) & ", true)' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intCSShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImg" & sHideShow & "' id='exImg" & sHideShow & "' />&nbsp;")
            Response.Write("</td>")

            Response.Write("<td colspan='2' class=''>")
            Response.Write("<a id='ancCaption" & strCSContentID & "' class='questions' " _
             & " style='Font-Weight:" & IIf(intCSShowNoShow = FrontCommon.FormContentShow.Expand, "Bold", "normal") & ";' " _
             & " href='javascript:ShowCSTree(" & Chr(34) & sHideShow & Chr(34) & ", true)'>")
            Response.Write("" & sHeading & "</a>")
            Response.Write("</td>")

            Response.Write("<td clospan='4' align='right' valign='middle' class=''><b>Total Value : </b>")
            Response.Write("<input type='text' name='txtCSCost_" & CSTableType & "' id='txtCSCost_" & CSTableType & "' " _
                & " " & IIf(blnEditCostsheet And Not hasBreakup, " ", " readonly ") & " " _
                & " value='" & Format(dblCSValue, "0.00") & "' " _
                & " onblur='CalcSampleCSCost(" & intCSComponentType & ")' class='InputBorder questext2' " _
                & " style='width:80px; Text-Align:Right; " _
                & " Font-Weight:" & IIf(intCSShowNoShow = FrontCommon.FormContentShow.Expand, "Bold", "normal") & ";" _
                & " Color:" & IIf(hasBreakup, "", "") & ";' readonly />")
            Response.Write("</td>")

            Response.Write("<td id='ex" & strCSContentID & "' name='" & strCSContentID & "' " _
                & " style='display: ' " _
                & " nowrap width='1%' align='right' valign='middle' class=''>")

            Response.Write("<input type='hidden' name='hdMatTypeID_" & CSTableType & "' id='hdMatTypeID_" & CSTableType & "' />")
            Response.Write("<input type='hidden' name='hdMatTypeSave_" & CSTableType & "' id='hdMatTypeSave_" & CSTableType & "' />")

            Response.Write("<input type='text' name='txtMatTypeDS_" & CSTableType & "' id='txtMatTypeDS_" & CSTableType & "' " _
                               & " onfocus='MatType_HelpSelected(" & Chr(34) & CSTableType & Chr(34) & ")' style='width:0px;height:0px;' />")

            If blnEditCostsheet Then
                strValue = "OpenMaterialHelp1('hdMatTypeID_" & CSTableType & "','txtMatTypeDS_" & CSTableType & "','" & CSTableType & "')"
                Response.Write("<img title='Add New' style='cursor: pointer' onclick=javascript:" & strValue & " " _
                    & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' " _
                    & " alt='Select " & Replace(strCSContentDs, "'", "&#39;") & "' name='imgHelp' />&nbsp;")

            Else : Response.Write("&nbsp;")
            End If
            If blnCanConfig And blnEditCostsheet Then
                strValue = "MATERIALNAV"
                Response.Write("<img title='Configuration' style='cursor: pointer' onclick='jsCallMasterForm(" & Chr(34) & strValue & Chr(34) & ", " & Chr(34) & CSTableType & Chr(34) & ")' " _
                    & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/icon_toolbox.gif' " _
                    & " alt='Configure " & Replace(strCSContentDs, "'", "&#39;") & "' name='imgHelp' />")
            Else : Response.Write("&nbsp;")
            End If
            Response.Write("</td>")




            Response.Write("</tr>")

            Response.Write("<tr id='ex" + sHideShow + "' name='ex" + sHideShow + "' " _
                & " style='display: " & IIf(intCSShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")

            Response.Write("<td nowrap colspan = '8' align='left' valign='top'>")
            ' ---- Display Nested HTC ------------------------------
            Response.Write("<div id='ex" & strCSContentID & "' name='ex" & strCSContentID & "' " _
                & " style='display: '>")
            ' Response.Write("<br class='FourPX' />")
            Response.Write("<table id='Tbl_" & strCSContentID & "' name='Tbl_" & strCSContentID & "' " _
               & " cellspacing='0' cellpadding='0' width='100%' border='0' ></table>")
            ' ------------------------------------------------------
            Response.Write("</div><br><br></td>")


            Response.Write("</tr>")
            '================= End - Material ==========================================================
        End Sub

        Public Sub DisplayMRPCSGroupHeader(ByVal strCSContentID As String, ByVal strCSContentDs As String, ByVal intCSComponentType As Int16, ByVal blnCanConfig As Boolean)
            Dim intCSShowNoShow As FrontCommon.FormContentShow
            Dim strFilterString, strValue, strValue2 As String
            Dim hasBreakup As Boolean
            Dim dblCSValue As Double

            ' ---- Initialize Variables -----------------------------------------------------------
            strFilterString = "ComponentType = " & intCSComponentType & ""
            Try
                dblCSValue = dtContextInfo.Rows(0).Item("Cost" & intCSComponentType)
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
            Response.Write("<tr>")
            Response.Write("<td colspan='3'>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' align='right' valign='top' class='BorderTop'><b>Total Value : </b>")
            Response.Write("<input type='text' name='txtCSCost" & intCSComponentType & "' id='txtCSCost" & intCSComponentType & "' " _
                & " " & IIf(blnEditCostsheet And Not hasBreakup, " ", " readonly ") & " " _
                & " value='" & Format(dblCSValue, "0.00") & "' " _
                & " onblur='CalcSampleCSCost(" & intCSComponentType & ")' class='InputBorder questext2' " _
                & " style='width:60px; Text-Align:Right; " _
                & " Font-Weight:" & IIf(intCSShowNoShow = FrontCommon.FormContentShow.Expand, "Bold", "normal") & ";" _
                & " Color:" & IIf(hasBreakup, "", "") & ";' />")
            Response.Write("</td>")

            Response.Write("<td id='ex" & strCSContentID & "' name='" & strCSContentID & "' " _
                & " style='display: ' " _
                & " nowrap width='1%' align='right' valign='top' class='BorderTop'>")
            If intCSComponentType > 1 Then
                Response.Write("<input type='button' name='btn" & strCSContentID & "_AddRow' id='btn" & strCSContentID & "_AddRow' " _
                    & "onclick='" & strCSContentID & "_HelpSelected()' style='width:0px;height:0px;visibility:hidden' />")
            Else
                Response.Write("<input type='text' name='txt" & strCSContentID & "_AddRow' id='txt" & strCSContentID & "_AddRow' " _
                                    & "onfocus='" & strCSContentID & "_HelpSelected()' style='width:0px;height:0px;visibility:hidden' />")
            End If

            If blnEditCostsheet Then
                If intCSComponentType > 1 Then
                    strValue2 = IIf(intCSComponentType = 2, "numVal3=3", "")
                    strValue = IIf(intCSComponentType = 9, "861", IIf(intCSComponentType = 8, "862", IIf(intCSComponentType = 2, "228", "")))
                    strValue = "jsOpenHelp('" & strValue & "','hdMRPCostSheet_AddRowDs','hdMRPCostSheet_AddRowID','btn" & strCSContentID & "_AddRow','" & strValue2 & "',-1,1)"
                Else
                    strValue = "OpenMaterialHelp1('hdMRPCostSheet_AddRowID','hdMRPCostSheet_AddRowDs')"
                End If

                Response.Write("<img title='Add New' style='cursor: pointer' onclick=javascript:" & strValue & " " _
                    & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' " _
                    & " alt='Select " & Replace(strCSContentDs, "'", "&#39;") & "' name='imgHelp' />&nbsp;")

            Else : Response.Write("&nbsp;")
            End If
            If blnCanConfig And blnEditCostsheet Then
                strValue = IIf(intCSComponentType = 9, "120", IIf(intCSComponentType = 8, "125", IIf(intCSComponentType = 2, "045", "MATERIALNAV")))
                Response.Write("<img title='Configuration' style='cursor: pointer' onclick='jsCallMasterForm(" & Chr(34) & strValue & Chr(34) & ", " & Chr(34) & Chr(34) & ")' " _
                    & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/icon_toolbox.gif' " _
                    & " alt='Configure " & Replace(strCSContentDs, "'", "&#39;") & "' name='imgHelp' />")
            Else : Response.Write("&nbsp;")
            End If
            Response.Write("</td>")

            Response.Write("<td id='ex" & strCSContentID & "Not' name='" & strCSContentID & "Not' " _
                & " style='display: ' " _
                & " nowrap width='1%' align='right' valign='top' class='BorderTop'>")
            Response.Write("&nbsp;</td>")

            Response.Write("<td width='1%' align='right' valign='top' class='BorderRightSilver BorderTop'>&nbsp;</td>")
            Response.Write("</tr>")
            Response.Write("<tr id='ex" + strCSContentID + "' name='ex" + strCSContentID + "' " _
                & " style='display: '>")
            'Response.Write("<td width='1%' align='right' valign='top' class='BorderTop'>&nbsp;</td>")

            ' Response.Write("<td nowrap width='1%' align='right' valign='top' class='BorderTop'>")
            'Response.Write("</td>")
            Response.Write("<td nowrap colspan = '8' align='left' valign='top' class='BorderTop'>")
            ' ---- Display Nested HTC ------------------------------
            Response.Write("<div id='ex" & strCSContentID & "' name='ex" & strCSContentID & "' " _
                & " style='display: '>")
            ' Response.Write("<br class='FourPX' />")
            Response.Write("<table id='" & strCSContentID & "_Table' name='" & strCSContentID & "_Table' " _
               & " cellspacing='0' cellpadding='2' width='100%' border='0' borderColor='silver'></table>")
            ' ------------------------------------------------------
            Response.Write("</div></td>")


            Response.Write("</tr>")
            '================= End - Material ==========================================================
        End Sub

        '===============For Over Head===============Added By Vinay Kumar Rai=================================================
#Region "OverHead"
        Public Sub DisplayOverHeadGroupFooter(ByVal strTotalFieldName As String, ByVal dblFieldValue As Double)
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

        Public Sub DisplayOverHeadGroupHeader(ByVal strCSContentID As String, ByVal strCSContentDs As String, ByVal intCSComponentType As Int16, ByVal blnCanConfig As Boolean)
            Dim intCSShowNoShow As FrontCommon.FormContentShow
            Dim strFilterString, strValue, strValue2 As String
            Dim hasBreakup As Boolean
            Dim dblCSValue As Double

            If intCSComponentType = 8 And Not blnVendorsOverhead And Not blnCanConfig Then Exit Sub
            ' ---- Initialize Variables -----------------------------------------------------------
            strFilterString = "ComponentType = " & intCSComponentType & ""
            Try
                dblCSValue = dtHdr.Rows(0).Item("Cost" & intCSComponentType)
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
            Response.Write("<tr id='exOverHead' name='exOverHead' " _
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
                    strValue = "jsOpenHelp('" & strValue & "','hdOverHead_AddRowDs','hdOverHead_AddRowID','btn" & strCSContentID & "_AddRow','" & strValue2 & "',-1,1)"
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
#End Region
        '====================================================================================================================

        Public Sub PutDateSelection(ByVal intDateType As Int16)
            Dim intLoop As Integer
            Dim strAnchor As String
            Dim dr() As DataRow

            dr = dtStartDate.Select("DateType=" & intDateType)
            If dr.Length < 1 Then Response.Write("&nbsp;") : Exit Sub

            Response.Write("<TABLE cellSpacing='0' cellPadding='2' width='100%' border='0'>")
            For intLoop = 0 To dr.Length - 1
                strAnchor = "selectDate(" & intDateType & ", " & Chr(34) & dr(intLoop).Item("WorkingDate") & Chr(34) & ", " & intLoop & ")"
                Response.Write("<tr>")
                Response.Write("<td width='40%' nowrap align=Left valign=middle class='questext2'>" & dr(intLoop).Item("DateName") & "")
                Response.Write("<td nowrap width='20%' align='left' valign=middle class='questext2'>")
                Response.Write("<input type=radio name='rdDt" & intDateType & "' id='rdDt" & intDateType & "' value=" & intLoop & " " _
                    & " " & IIf(intLoop = 0, " checked ", "") & " onclick='" & strAnchor & "' " _
                    & " " & IIf(intMode > 0, "", " disabled ") & " />")
                Response.Write("&nbsp;&nbsp;<a class='questions' href='javascript:" & strAnchor & "'>" & dr(intLoop).Item("DateValue") & "</a>&nbsp;")
                Response.Write("</td>")
                Response.Write("<td width='40%' nowrap align=Left valign=middle class='questext2'>&nbsp;")
                If Trim(dr(intLoop).Item("IsHoliday")) <> "" Then
                    Response.Write("<span class='ErrorMessage XXSmall Italics'>" & dr(intLoop).Item("IsHoliday") & "</small>&nbsp;")
                End If
                Response.Write("</td>")
                Response.Write("</tr>")
            Next
            Response.Write("</TABLE>")

        End Sub
#End Region

#Region "SERVER-EVENT"
        Private Sub btnSave_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSave.ServerClick
            Dim blnInputMaterial, blnOutputMaterial As Boolean

            If CommonFxn.ExecuteQuery("begin tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If

            'Get MRP Material CostSheet Start
            If Not GetMRPCostsheet_New() Then
                Exit Sub
            End If
            'Get MRP Material CostSheet Start

            'Get Input Material & Output Material
            blnInputMaterial = GetInputMaterialDetail()
            blnOutputMaterial = GetOutputMaterialDetail()
            'Get Input Material & Output Material

            'Insert MRP Header
            If strPoMRPHdrID = "" Then
                strPoMRPHdrID = CommonFxn.GenerateNewID("POMRPHdr")
                strQry = "Insert into POMRPHdr (pRowID, LocID, POItemDtlID,ItemQty,OveragePer,OverageQty,Remarks,Status, " & _
                          " recDirty, recEnable, recUser, recDt,recAddUser,recAddDt,ItemUnit,POItemQty,POItemUnit,UnitConversionExit) " & _
                          " Values ( '" & strPoMRPHdrID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "','" & strPOItemRowID & "'," & Val(Request("txtQty")) & "," & Val(Request("hdOveragePer")) & "," & Val(Request("hdOverageValue")) & ", '','00',1, 1,'" & CommonFxn.User.ID & "',getdate(),'" & CommonFxn.User.ID & "',getdate(),'" & Trim(Request("hdItemUnit")) & "'," & Trim(Request("txtPOItemQty")) & ",'" & Trim(Request("hdPOItemUnit")) & "'," & Val(Request("hdUnitConversionExit")) & " )"

                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    CommonFxn.ExecuteQuery("MRP Detail could not Insert!")
                    Exit Sub
                End If
            End If
            'Insert MRP Header

            ''MRP Cost Sheet Insert Update
            If Not SaveMRPCostsheet(strPoMRPHdrID) Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                CommonFxn.ExecuteQuery("MRP CostSheet Detail could not Insert!")
                Exit Sub
            End If
            ''MRP Cost Sheet Insert Update


            ' --- Update POMRPHdr Cost -------------------------------------
            strQry = " Update POMRPHdr set " & _
                " Cost1 = " & strMaterialValue & ", " & _
                " Cost2 = " & strProductionValue & ", " & _
                " Cost8 = " & Request("txtCSCost8") & ", " & _
                " Cost9 = " & Request("txtCSCost9") & ", " & _
                " ProfitabilityConvRate = " & Val(Trim(Request("txtCurrConv"))) & " " & _
                " Where pRowID = '" & strPoMRPHdrID & "'"
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                Exit Sub
            End If
            If strPoMRPHdrID <> "" AndAlso Trim(Request("hdUpdateItem")) = "1" Then
                If Not SaveStyleCostsheet() Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not update Sample Costsheet.")
                    Exit Sub
                End If
            End If
            ' --- Update POMRPHdr Cost -------------------------------------

            CommonFxn.ExecuteQuery("commit tran")
            blnRefresh = True
            blnAddMRPMode = True
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "script", " AfterMRPGenrate('" & strOptionID & "','" & strpRowID & "','" & strPoMRPHdrID & "');", True)

        End Sub

        Private Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim blnInputMaterial, blnOutputMaterial As Boolean


            If CommonFxn.ExecuteQuery("begin tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If

            'Get MRP Material CostSheet Start
            If Not GetMRPCostsheet_New() Then
                Exit Sub
            End If
            'Get MRP Material CostSheet Start

            ''Get Input Material & Output Material
            blnInputMaterial = GetInputMaterialDetail()
            blnOutputMaterial = GetOutputMaterialDetail()
            ''Get Input Material & Output Material



            'Update MRP Header
            If strPoMRPHdrID <> "" Then
                strQry = "update POMRPHdr set ItemQty=" & Val(Request("txtQty")) & ", OveragePer=" & Val(Request("hdOveragePer")) & ", OverageQty=" & Val(Request("hdOverageValue")) & ",ItemUnit='" & Trim(Request("hdItemUnit")) & "',POItemQty=" & Val(Request("txtPOItemQty")) & ",POItemUnit='" & Trim(Request("hdPOItemUnit")) & "',UnitConversionExit=" & Val(Request("hdUnitConversionExit")) & " " & _
                       "where pRowID='" & strPoMRPHdrID & "'"
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("MRP Header Detail could not Update!")
                    Exit Sub
                End If
            End If
            'Update MRP Header


            ''MRP Cost Sheet Insert Update
            If Not SaveMRPCostsheet(strPoMRPHdrID) Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                Exit Sub
            End If
            ''MRP Cost Sheet Insert Update

            '' --- Update POMRPHdr Cost -------------------------------------
            strQry = " Update POMRPHdr set " & _
               " Cost1 = " & strMaterialValue & ", " & _
               " Cost2 = " & strProductionValue & ", " & _
               " Cost8 = " & Request("txtCSCost8") & ", " & _
               " Cost9 = " & Request("txtCSCost9") & ", " & _
               " ProfitabilityConvRate = " & Val(Trim(Request("txtCurrConv"))) & " " & _
               " Where pRowID = '" & strPoMRPHdrID & "'"
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                ErrorCode2Msg("Could not update Material CostSheet.")
                Exit Sub
            End If
            If strPoMRPHdrID <> "" AndAlso Trim(Request("hdUpdateItem")) = "1" Then
                If Not SaveStyleCostsheet() Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not update Sample Costsheet.")
                    Exit Sub
                End If
            End If
            '' --- Update POMRPHdr Cost -------------------------------------

            CommonFxn.ExecuteQuery("commit tran")

            LoadMRPHdr()

            blnRefresh = True
        End Sub
        '' Delete MRP Data
        Private Sub btnDelete_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnDelete.ServerClick
            blnAfterDelete = False
            If CommonFxn.ExecuteSP("sp_DeleteMRP", "@MRPHdrID", strPoMRPHdrID) < 0 Then
                ErrorCode2Msg("Could not Delete MRP, Contact Administrator!!!")
                Exit Sub
            End If
            blnAfterDelete = True
            blnRefresh = True

        End Sub

        'Update MRP Status
        Private Sub SaveStatus_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnClose.ServerClick, btnHold.ServerClick, btnRework.ServerClick, btnApprove.ServerClick, btnVerify.ServerClick
            Dim strValue, strQuery As String

            strValue = IIf(UCase(sender.id) = "BTNCANCEL", "50", IIf(UCase(sender.id) = "BTNCLOSE", "65", IIf(UCase(sender.id) = "BTNHOLD", "20", IIf(UCase(sender.id) = "BTNAPPROVE", "70", IIf(UCase(sender.id) = "BTNVERIFY", "75", "00")))))

            strQuery = "Update POMRPHdr set Status='" & strValue & "' where pRowID='" & strPoMRPHdrID & "'"

            If CommonFxn.ExecuteQuery(strQuery) < 0 Then
                ErrorCode2Msg(CommonFxn.GErrorMessage)
                Exit Sub
            End If

            intCloseMe = IIf(InStr("--BTNCANCEL--BTNCLOSE--", UCase(sender.id)) > 0, 1, 0)
            If intCloseMe = 0 Then LoadMRPHdr()
            blnRefresh = True
        End Sub
#End Region

#Region "Save Item CostSheet"
        Private Function SaveStyleCostsheet() As Boolean
            Dim i As Integer
            Dim strQry, strItemCSRowID, strNewColorID, strItemID As String

            strItemCSRowID = ""
            ' --- Save Style Costsheet -----------------------------------
            If dtCostsheet Is Nothing Then Return True

            strItemID = dtContextInfo.Rows(0).Item("ItemID")

            strQry = "Delete from ItemCostsheetColorSizeDetails " & _
              " Where ItemID = '" & Trim(strItemID) & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False

            strQry = "Delete from ItemCostsheet " & _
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
                        " " & Val(0) & ", " & _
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
            'strQry = " Update ItemMst set " & _
            '    " Cost1 = " & dtHdr.Rows(0).Item("Cost1") & ", " & _
            '    " Cost2 = " & dtHdr.Rows(0).Item("Cost2") & ", " & _
            '    " Where pRowID = '" & strItemID & "'"
            'If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            ' ------------------------------------------------------------

            Return True
        End Function
        Private Function SaveSampleCostsheetColorSizeDetails(ByVal sSRID As String, ByVal sItemCSRowID As String, ByVal drCostsheet As DataRow, Optional ByVal bMaintainDetails As Boolean = True) As Boolean
            'Dim iRow, iCol As Integer
            'Dim sSql, aRow(), aCol(), aSz() As String

            'If Val(drCostsheet.Item("ComponentType")) <> 1 Then Return True

            '' --- Delete Existing Data -----------------------------------
            'sSql = "Delete SampleCostsheetColorSizeDetails " & _
            '    " Where SRID = '" & Trim(sSRID) & "' " & _
            '    "       And SRCSRowID = '" & Trim(sItemCSRowID) & "' "
            'If CommonFxn.ExecuteQuery(sSql) < 0 Then Return False
            '' ------------------------------------------------------------

            '' --- Validate -----------------------------------------------
            'If Not bMaintainDetails Or IsBOMColorSizeApplicability < 0 Then Return True

            'aRow = Split(Trim(drCostsheet.Item("ColorSizeDetails")), ")FLD(")
            'aRow = Split(Trim(aRow(0)), ")MAT(")
            'If aRow.Length < 1 OrElse Trim(aRow(0)) = "" Then Return True
            '' ------------------------------------------------------------

            '' --- Insert Mapping -----------------------------------------
            'For iRow = 0 To aRow.Length - 1
            '    aCol = Split(aRow(iRow), ")COL(")
            '    If aCol.Length < 4 Then ReDim Preserve aCol(3)

            '    aSz = Split(aCol(3), ")SZ(")

            '    For iCol = 0 To aSz.Length - 1
            '        If Trim(aCol(0)) = "" AndAlso Trim(aCol(1)) = "" AndAlso Trim(aSz(iCol)) = "" Then Continue For

            '        If Not SaveSampleCostsheetColorSizeInsertDetails(sSRID, sItemCSRowID, Trim(aCol(0)), Trim(aSz(iCol)), Trim(aCol(1))) Then Return False
            '    Next
            'Next
            '' ------------------------------------------------------------

            Return True
        End Function
        Private Function SaveSampleCostsheetColorSizeInsertDetails(ByVal sSRID As String, ByVal sItemCSRowID As String, ByVal sSampleColorID As String, ByVal sSampleSizeID As String, ByVal sMaterialColorID As String) As Boolean
            'Dim sNewRowID, sNewQry As String

            'sNewRowID = CommonFxn.GenerateNewID("SampleCostsheetColorSizeDetails")
            'sNewQry = "Insert into SampleCostsheetColorSizeDetails (pRowID, LocID, SRID, SRCSRowID, SampleColorID, SampleSizeID, MaterialColorID, " & _
            '    " recDirty, recEnable, recAddUser, recAddDt, recUser, recDt) " & _
            '    " Values ( '" & sNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
            '    " '" & sSRID & "', '" & sItemCSRowID & "', " & _
            '    " " & IIf(Trim(sSampleColorID) <> "", "'" & Trim(sSampleColorID) & "'", "null") & ", " & _
            '    " " & IIf(Trim(sSampleSizeID) <> "", "'" & Trim(sSampleSizeID) & "'", "null") & ", " & _
            '    " " & IIf(Trim(sMaterialColorID) <> "", "'" & Trim(sMaterialColorID) & "'", "null") & ", " & _
            '    " 1, 1,'" & CommonFxn.User.ID & "', getdate(), '" & CommonFxn.User.ID & "', getdate() ) "
            'If CommonFxn.ExecuteQuery(sNewQry) < 0 Then Return False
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
#End Region

#Region "Insert Update CostSheet"
        Private Function CostSheetInsertVerification(ByVal iComponentType As Integer, ByVal sMRPHDR As String, ByVal sComponentID As String, ByVal iIsColor As Integer, ByVal iIsWidth As Integer, ByVal sColorID As String, ByVal iWidth As String) As Boolean
            Dim sQLQuery As String = ""
            If iComponentType = 1 Then
                sQLQuery = "Select * From POMRPCostSheet Where ComponentType=1 And POMRPHDRID='" & sMRPHDR & "' And recEnable=1 "
                sQLQuery &= " And MaterialID='" & sComponentID & "' "
                If iIsColor Then sQLQuery &= " And Isnull(ColorID,'')='" & sColorID & "' "
                If iIsWidth Then sQLQuery &= " And Isnull(MaterialWidth,0)=" & Val(iWidth) & " "
            Else
                sQLQuery = "Select * From POMRPCostSheet Where ComponentType=" & iComponentType & " And POMRPHDRID='" & sMRPHDR & "' And recEnable=1 "
                sQLQuery &= " And ComponentID='" & sComponentID & "' "
            End If
            Dataset = CommonFxn.GetData(sQLQuery)
            If IsNothing(Dataset) Then Return False
            If Dataset.Tables(0).Rows.Count > 0 Then Return False
            Return True
        End Function

        Private Function SaveMRPCostsheet(ByVal strMRPRowID As String) As Boolean
            Dim i As Integer
            Dim blnInputMaerial, blnOutputmaterial As Boolean
            Dim strQry, strItemCSRowID, strNewColorID, sCSRowID As String

            strItemCSRowID = ""
            ' --- Save MRP Costsheet -----------------------------------
            If dtCostsheet Is Nothing Then Return True
            For i = 0 To dtCostsheet.Rows.Count - 1
                If Val(dtCostsheet.Rows(i).Item("ComponentType")) = 1 And Val(dtCostsheet.Rows(i).Item("IsColor")) > 0 _
                        And Trim(dtCostsheet.Rows(i).Item("ColorID")) = "" And Trim(dtCostsheet.Rows(i).Item("ColorDs")) <> "" Then
                    strNewColorID = ""
                    If Not FrontObject.SaveGenDef("010", "Color", Trim(dtCostsheet.Rows(i).Item("ColorDs")), strNewColorID) Then Return False
                    dtCostsheet.Rows(i).Item("ColorID") = strNewColorID
                End If
                sCSRowID = "" : sCSRowID = Trim(dtCostsheet.Rows(i).Item("CSRowID"))
                sCSRowID = IIf(sCSRowID.Length > 2, sCSRowID, "New")
                If sCSRowID.Substring(0, 3) = "New" Then
                    If Val(dtCostsheet.Rows(i).Item("IsIncluded")) > 0 Then
                        If Not CostSheetInsertVerification(Val(dtCostsheet.Rows(i).Item("ComponentType")), strMRPRowID, Trim(dtCostsheet.Rows(i).Item("ComponentID")), Val(dtCostsheet.Rows(i).Item("IsColor")), Val(dtCostsheet.Rows(i).Item("IsSize")), Trim(dtCostsheet.Rows(i).Item("ColorID")), Trim(dtCostsheet.Rows(i).Item("MaterialWidth"))) Then Continue For

                        strItemCSRowID = CommonFxn.GenerateNewID("POMRPCostSheet")
                        strQry = "Insert into POMRPCostSheet (pRowID, LocID, POMRPHdrID, ComponentType, SeqNo, " & _
                            " MaterialID,RMaterialID, ComponentID, ColorID, MaterialWidth, AddOnInfo, ComponentFormula, " & _
                            " ComponentValueModified, Rate, BaseConsumption, WastePage, Consumption, ComponentValue, numVal1, numVal2, numVal3, " & _
                            " PackType, CalFormulaID, CalFormulaL, CalFormulaW, CalFormulaH, CalFormulaNo, Weight,Buy,PackingMatCalType,PackingMatCalValue,TotalConsumptionQty,TotalRMaterialQty,ItemOQty,VendorID,CUnitID, " & _
                            " recDirty, recEnable, recAddUser, recAddDt, recUser, recDt) " & _
                            " Values ( '" & strItemCSRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & strMRPRowID & "', " & _
                            " " & Val(dtCostsheet.Rows(i).Item("ComponentType")) & ", " & _
                            " " & Val(dtCostsheet.Rows(i).Item("SeqNo")) & ", " & _
                            " " & IIf(Val(dtCostsheet.Rows(i).Item("ComponentType")) = 1 And Trim(dtCostsheet.Rows(i).Item("ComponentID")) <> "", "'" & Trim(dtCostsheet.Rows(i).Item("ComponentID")) & "'", "null") & ", " & _
                            " " & IIf(Val(dtCostsheet.Rows(i).Item("ComponentType")) = 1 And Trim(dtCostsheet.Rows(i).Item("RMaterialID")) <> "", "'" & Trim(dtCostsheet.Rows(i).Item("RMaterialID")) & "'", "null") & ", " & _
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
                            " " & Val(dtCostsheet.Rows(i).Item("Buy")) & ", " & _
                            " " & Val(dtCostsheet.Rows(i).Item("PackingMatCalType")) & ", " & _
                            " " & Val(dtCostsheet.Rows(i).Item("PackingMatCalValue")) & ", " & _
                            " " & Val(dtCostsheet.Rows(i).Item("TotalConsumptionQty")) & ", " & _
                            " " & Val(dtCostsheet.Rows(i).Item("TotalRMaterialQty")) & ", " & _
                            " " & Val(dtCostsheet.Rows(i).Item("ItemOQty")) & ", " & _
                            " '" & Trim(dtCostsheet.Rows(i).Item("VendorID")) & "', " & _
                            " '" & Trim(dtCostsheet.Rows(i).Item("UnitID")) & "', " & _
                            " 1, 1,'" & CommonFxn.User.ID & "', getdate(), '" & CommonFxn.User.ID & "', getdate() ) "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("MRP Material Detail could not Insert!")
                            Return False
                        End If




                        'Raw Material Insert Update
                        If Val(dtCostsheet.Rows(i).Item("ComponentType")) = 1 Then
                            If Not InsertUpateRawMaterial(Trim(dtCostsheet.Rows(i).Item("CSTYPE")), strItemCSRowID, Trim(dtCostsheet.Rows(i).Item("CSID"))) Then
                                Return False
                            End If
                        End If
                        'Raw Material Insert Update

                        If Val(dtCostsheet.Rows(i).Item("ComponentType")) > 1 Then
                            Dim ProctActivityID As String = Trim(dtCostsheet.Rows(i).Item("ComponentID"))
                            blnInputMaerial = SaveInputMaterial(strItemCSRowID, ProctActivityID)
                            blnOutputmaterial = SaveOutputMaterial(strItemCSRowID, ProctActivityID)
                        End If

                    End If
                Else
                    strItemCSRowID = Trim(dtCostsheet.Rows(i).Item("CSRowID"))
                    If Val(dtCostsheet.Rows(i).Item("IsIncluded")) > 0 Then
                        strQry = "Update POMRPCostSheet set" & _
                            " SeqNo = " & Val(dtCostsheet.Rows(i).Item("SeqNo")) & ", " & _
                            " MaterialID = " & IIf(Val(dtCostsheet.Rows(i).Item("ComponentType")) = 1 And Trim(dtCostsheet.Rows(i).Item("ComponentID")) <> "", "'" & Trim(dtCostsheet.Rows(i).Item("ComponentID")) & "'", "null") & ", " & _
                            " RMaterialID = " & IIf(Val(dtCostsheet.Rows(i).Item("ComponentType")) = 1 And Trim(dtCostsheet.Rows(i).Item("RMaterialID")) <> "", "'" & Trim(dtCostsheet.Rows(i).Item("RMaterialID")) & "'", "null") & ", " & _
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
                            " Buy = " & Val(dtCostsheet.Rows(i).Item("Buy")) & ", " & _
                            " PackingMatCalType = " & Val(dtCostsheet.Rows(i).Item("PackingMatCalType")) & ", " & _
                            " PackingMatCalValue = " & Val(dtCostsheet.Rows(i).Item("PackingMatCalValue")) & ", " & _
                            " TotalConsumptionQty = " & Val(dtCostsheet.Rows(i).Item("TotalConsumptionQty")) & ", " & _
                            " TotalRMaterialQty = " & Val(dtCostsheet.Rows(i).Item("TotalRMaterialQty")) & ", " & _
                            " ItemOQty = " & Val(dtCostsheet.Rows(i).Item("ItemOQty")) & ", " & _
                            " VendorID = '" & Trim(dtCostsheet.Rows(i).Item("VendorID")) & "', " & _
                            " CUnitID = '" & Trim(dtCostsheet.Rows(i).Item("UnitID")) & "', " & _
                            " recDirty=1, recEnable=1, recUser='" & CommonFxn.User.ID & "', recDt=getdate() " & _
                            " Where POMRPHdrID = '" & Trim(strMRPRowID) & "' " & _
                            "       And ComponentType = " & Val(dtCostsheet.Rows(i).Item("ComponentType")) & " " & _
                            "       And pRowID = '" & Trim(strItemCSRowID) & "' "

                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False


                        'Raw Material Insert Update
                        If Val(dtCostsheet.Rows(i).Item("ComponentType")) = 1 Then
                            If Not InsertUpateRawMaterial(Trim(dtCostsheet.Rows(i).Item("CSTYPE")), strItemCSRowID, Trim(dtCostsheet.Rows(i).Item("CSID"))) Then
                                Return False
                            End If
                        End If
                        'Raw Material Insert Update


                        If Val(dtCostsheet.Rows(i).Item("ComponentType")) > 1 Then
                            Dim ProctActivityID As String = Trim(dtCostsheet.Rows(i).Item("ComponentID"))
                            blnInputMaerial = SaveInputMaterial(strItemCSRowID, ProctActivityID)
                            blnOutputmaterial = SaveOutputMaterial(strItemCSRowID, ProctActivityID)
                        End If
                    Else
                        strQry = "Update POMRPCostSheet set recDirty=0, recEnable=0, recUser='" & CommonFxn.User.ID & "', ediDt=getdate() " & _
                         " Where POMRPHdrID = '" & Trim(strMRPRowID) & "' " & _
                            "       And ComponentType = " & Val(dtCostsheet.Rows(i).Item("ComponentType")) & " " & _
                            "       And pRowID = '" & Trim(strItemCSRowID) & "' "

                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("CostSheet Detail could not Update!")
                            Return False
                        End If


                        If Val(dtCostsheet.Rows(i).Item("ComponentType")) > 1 Then
                            Dim ProctActivityID As String = Trim(dtCostsheet.Rows(i).Item("ComponentID"))
                            blnInputMaerial = SaveInputMaterial(strItemCSRowID, ProctActivityID, 1)
                            blnOutputmaterial = SaveOutputMaterial(strItemCSRowID, ProctActivityID, 1)
                        End If


                        If Val(dtCostsheet.Rows(i).Item("ComponentType")) = 1 Then
                            strQry = "Delete From POMRPProcActivity Where POMRPRMID In (Select pRowID from POMRPRawMaterial  Where POMRPCSID='" & Trim(strItemCSRowID) & "')"
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                ErrorCode2Msg("Could not Delete Process Detail!")
                                Return False
                            End If

                            strQry = " Delete From  POMRPRawMaterial Where POMRPCSID='" & Trim(strItemCSRowID) & "' "
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                ErrorCode2Msg("Could not Delete Raw Material Detail!")
                                Return False
                            End If
                        End If


                    End If
                End If

            Next
            ' -------------------------------------------------------------

            Return True
        End Function

        Public Function SaveInputMaterial(ByVal poMrpCostSheetID As String, ByVal ProcActivityID As String, Optional ByVal intType As Integer = 0) As Boolean
            Dim i As Integer
            Dim strNewRowID As String
            Dim temdtInput, dtExistData, temUpdatedata As DataTable
            '------------------Get ExistingData-----------------------------------------------
            strQry = " select POMRPHdrID,POMRPCostSheetID,MaterialID,POMRPPROCID, recEnable from pomrpInputmaterial " & _
                 " where POMRPHdrId='" & strPoMRPHdrID & "' and POMRPCostSheetID='" & poMrpCostSheetID & "' and POMRPPROCID='" & ProcActivityID & "' "
            ds = CommonFxn.GetData(strQry)
            dtExistData = ds.Tables(0)

            'Delete All Activity Detail
            If intType > 0 Then
                If dtExistData.Rows.Count < 1 Then Return True
                strQry = "Delete From pomrpInputmaterial  WHERE  POMRPHdrId='" & strPoMRPHdrID & "' and POMRPCostSheetID='" & poMrpCostSheetID & "' and POMRPPROCID='" & ProcActivityID & "' "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                Return True
            End If
            'Delete All Activity Detail

            Dim dv As DataView = dtInputMaterial.DefaultView
            dv.RowFilter = "POMRPProcID='" + ProcActivityID + "'"
            temdtInput = dv.ToTable
            If temdtInput.Rows.Count > 0 Then
                For i = 0 To temdtInput.Rows.Count - 1
                    Dim dvchk As DataView = dtExistData.DefaultView
                    dvchk.RowFilter = "MaterialID='" & temdtInput.Rows(i).Item("MaterialID") & "'"
                    temUpdatedata = dvchk.ToTable
                    If temUpdatedata.Rows.Count > 0 Then
                        If Val(temdtInput.Rows(i).Item("recEnable")) > 0 Then
                            strQry = " UPDATE  POMRPInputMaterial SET recEnable='" & temdtInput.Rows(i).Item("recEnable") & "',Quantity=" & Trim(temdtInput.Rows(i).Item("Quantity")) & ", " & _
                                " ediDt=getdate() WHERE POMRPHdrId='" & strPoMRPHdrID & "' and POMRPCostSheetID='" & poMrpCostSheetID & "' and POMRPPROCID='" & ProcActivityID & "' and MaterialID='" & temdtInput.Rows(i).Item("MaterialID") & "'"
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                        Else
                            strQry = "Delete From POMRPInputMaterial  WHERE  POMRPHdrId='" & strPoMRPHdrID & "' and POMRPCostSheetID='" & poMrpCostSheetID & "' and POMRPPROCID='" & ProcActivityID & "' and MaterialID='" & temdtInput.Rows(i).Item("MaterialID") & "'  "
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                ErrorCode2Msg("Input Material Detail could not Delete!")
                                Return False
                            End If
                        End If
                    Else
                        strNewRowID = CommonFxn.GenerateNewID("POMRPInputMaterial")
                        strQry = " INSERT INTO POMRPInputMaterial (pRowID,LocID,POMRPHdrID,POMRPCostSheetID,MaterialID, " & _
                                 " POMRPProcID,Quantity,recDirty,recEnable,recUser,recDt,recAddUser,recAddDt, numVal1) " & _
                                  " VALUES('" & strNewRowID & "','" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                                  " '" & strPoMRPHdrID & "' ,'" & poMrpCostSheetID & "'," & _
                                  "'" & temdtInput.Rows(i).Item("MaterialID") & "', " & _
                                  " '" & Trim(temdtInput.Rows(i).Item("POMRPProcID")) & "', " & _
                                  " " & Trim(temdtInput.Rows(i).Item("Quantity")) & ",  " & _
                                  " 1,1,'" & CommonFxn.User.ID & "', getdate(), '" & CommonFxn.User.ID & "', getdate() , " & _
                                  " '" & Trim(temdtInput.Rows(i).Item("numVal1")) & "') "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    End If
                Next
            End If
            Return True
        End Function

        Public Function SaveOutputMaterial(ByVal poMrpCostSheetID As String, ByVal ProcActivityID As String, Optional ByVal intType As Integer = 0) As Boolean
            Dim i As Integer
            Dim strNewRowID As String
            Dim temdtOutput, dtExistData, temUpdatedata As DataTable
            '-----------------------gET Existingdata-----------------------------
            strQry = " Select pRowID,POMRPHdrID,POMRPCostSheetID,MaterialID,POMRPPROCID,recEnable from pomrpOutputmaterial " & _
                 " where POMRPHdrId='" & strPoMRPHdrID & "' and POMRPCostSheetID='" & poMrpCostSheetID & "' and POMRPPROCID='" & ProcActivityID & "' "
            ds = CommonFxn.GetData(strQry)

            dtExistData = ds.Tables(0)

            'Delete All Activity Detail
            If intType > 0 Then
                If dtExistData.Rows.Count < 1 Then Return True
                strQry = "Delete From pomrpOutputmaterial  WHERE  POMRPHdrId='" & strPoMRPHdrID & "' and POMRPCostSheetID='" & poMrpCostSheetID & "' and POMRPPROCID='" & ProcActivityID & "' "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                Return True
            End If
            'Delete All Activity Detail

            Dim dv As DataView = dtOutputMaterial.DefaultView
            dv.RowFilter = "POMRPProcID='" + ProcActivityID + "'"
            temdtOutput = dv.ToTable
            If temdtOutput.Rows.Count > 0 Then
                For i = 0 To temdtOutput.Rows.Count - 1
                    Dim dvchk As DataView = dtExistData.DefaultView
                    dvchk.RowFilter = "MaterialID='" & temdtOutput.Rows(i).Item("MaterialID") & "'"
                    temUpdatedata = dvchk.ToTable

                    If temUpdatedata.Rows.Count > 0 Then
                        If Val(temdtOutput.Rows(i).Item("recEnable")) > 0 Then
                            strQry = " UPDATE  pomrpOutputmaterial SET recEnable='" & temdtOutput.Rows(i).Item("recEnable") & "', Quantity=" & Trim(temdtOutput.Rows(i).Item("Quantity")) & " , AddOnInfo='" & temdtOutput.Rows(i).Item("AddOnInfo") & "' , " & _
                                " ediDt=getdate() WHERE POMRPHdrId='" & strPoMRPHdrID & "' and POMRPCostSheetID='" & poMrpCostSheetID & "' and POMRPPROCID='" & ProcActivityID & "' and MaterialID='" & temdtOutput.Rows(i).Item("MaterialID") & "'"
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                        Else
                            strQry = "Delete From pomrpOutputmaterial  WHERE  POMRPHdrId='" & strPoMRPHdrID & "' and POMRPCostSheetID='" & poMrpCostSheetID & "' and POMRPPROCID='" & ProcActivityID & "' and MaterialID='" & temdtOutput.Rows(i).Item("MaterialID") & "' "
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                ErrorCode2Msg("Output Material Detail could not Delete!")
                                Return False
                            End If

                        End If
                    Else
                        strNewRowID = CommonFxn.GenerateNewID("POMRPOutputMaterial")
                        strQry = " INSERT INTO POMRPOutputMaterial(pRowID,LocID,POMRPHdrID,POMRPCostSheetID,MaterialID,POMRPProcID, " & _
                                 " Quantity,recDirty,recEnable,recUser,recDt,recAddUser,recAddDt ,AddOnInfo) " & _
                                 " VALUES ('" & strNewRowID & "','" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                                 " '" & Trim(strPoMRPHdrID) & "', '" & poMrpCostSheetID & "'," & _
                                 " '" & Trim(temdtOutput.Rows(i).Item("MaterialID")) & "', " & _
                                 " '" & Trim(temdtOutput.Rows(i).Item("POMRPProcID")) & "', " & _
                                  " " & Trim(temdtOutput.Rows(i).Item("Quantity")) & ", " & _
                                   " 1,1,'" & CommonFxn.User.ID & "', getdate(), '" & CommonFxn.User.ID & "', getdate() , " & _
                                    " '" & Trim(temdtOutput.Rows(i).Item("AddOnInfo")) & "') "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    End If


                Next

            End If
            Return True
        End Function

        Private Function InsertUpateRawMaterial(ByVal sMatTypeID As String, ByVal sCS_RowID As String, ByVal sCS_RowID_TempID As String) As Boolean
            Dim sNewRowID, sNewQry, sRow_ID, RMaterial, ComponentID, sNewRow As String
            Dim iRow, IsSelected As Integer
            Dim drRMat() As DataRow
            If dt_RawMaterial Is Nothing Then Return True

            drRMat = dt_RawMaterial.Select(" CSTYPE='" & Trim(sMatTypeID) & "' And POMRPCSID='" & Trim(sCS_RowID_TempID) & "' ")

            RMaterial = "" : ComponentID = ""

            For iRow = 0 To drRMat.Length - 1
                sRow_ID = Trim(drRMat(iRow).Item("pRowID"))
                IsSelected = Val(drRMat(iRow).Item("recEnable"))
                sNewRow = sRow_ID.Substring(0, 3)
                If sNewRow = "NRM" And IsSelected = 1 Then
                    sNewRowID = CommonFxn.GenerateNewID("POMRPRawMaterial")
                    sNewQry = "Insert into POMRPRawMaterial(pRowID,LocID,POMRPCSID,RMaterialID,ColorID,Width,QtyCalType,QtyCal,Qty,ReqTotalQty,Rate,TotalAmount,CUnitID,recDirty,recEnable,recUser,recDt,recAddUser,recAddDt) "
                    sNewQry &= " Values('" & sNewRowID & "','" & CommonFxn.ApplicationValues.Item("Location") & "','" & sCS_RowID & "',"
                    sNewQry &= "'" & Trim(drRMat(iRow).Item("RMaterialID")) & "','" & Trim(drRMat(iRow).Item("ColorID")) & "','" & Trim(drRMat(iRow).Item("Width")) & "',"
                    sNewQry &= "" & Val(drRMat(iRow).Item("QtyCalType")) & "," & Val(drRMat(iRow).Item("QtyCal")) & "," & Val(drRMat(iRow).Item("Qty")) & "," & Val(drRMat(iRow).Item("ReqTotalQty")) & "," & Val(drRMat(iRow).Item("Rate")) & ","
                    sNewQry &= "" & Val(drRMat(iRow).Item("TotalAmount")) & ","
                    sNewQry &= "'" & Trim(drRMat(iRow).Item("CUnitID")) & "',"
                    sNewQry &= "1,1,'" & CommonFxn.User.ID & "', getdate(),'" & CommonFxn.User.ID & "', getdate())"
                    If CommonFxn.ExecuteQuery(sNewQry) < 0 Then
                        ErrorCode2Msg("Could not Insert Raw Material Detail!")
                        Return False
                    End If


                    If Not InsertUpateRMatProcess(sMatTypeID, sCS_RowID, sCS_RowID_TempID, sNewRowID, sRow_ID) Then
                        ErrorCode2Msg("Could not Insert Process Detail!")
                        Return False
                    End If

                Else

                    If IsSelected = 1 Then
                        sNewQry = " Update POMRPRawMaterial Set " & _
                            " ColorID = '" & Trim(drRMat(iRow).Item("ColorID")) & "', " & _
                            " Width = '" & Replace(Trim(drRMat(iRow).Item("Width")), "'", "''") & "', " & _
                            " QtyCalType = " & Val(drRMat(iRow).Item("QtyCalType")) & ", " & _
                            " QtyCal = " & Val(drRMat(iRow).Item("QtyCal")) & ", " & _
                            " Qty = " & Val(drRMat(iRow).Item("Qty")) & ", " & _
                            " ReqTotalQty = " & Val(drRMat(iRow).Item("ReqTotalQty")) & ", " & _
                            " Rate = " & Val(drRMat(iRow).Item("Rate")) & ", " & _
                            " TotalAmount = " & Val(drRMat(iRow).Item("TotalAmount")) & ", " & _
                            " CUnitID = '" & Trim(drRMat(iRow).Item("CUnitID")) & "', " & _
                            " recUser = '" & CommonFxn.User.ID & "', " & _
                            " recDT = getdate(),recEnable=1,recDirty=1 Where pRowID='" & sRow_ID & "' "
                        If CommonFxn.ExecuteQuery(sNewQry) < 0 Then
                            ErrorCode2Msg("Could not Update Raw Material Detail!")
                            Return False
                        End If


                        If Not InsertUpateRMatProcess(sMatTypeID, sCS_RowID, sCS_RowID_TempID, sRow_ID, sRow_ID) Then
                            ErrorCode2Msg("Could not Insert Update Process Detail!")
                            Return False
                        End If

                    Else

                        sNewQry = "Delete From POMRPProcActivity Where POMRPRMID In (Select pRowID from POMRPRawMaterial  Where pRowID='" & sRow_ID & "')"
                        If CommonFxn.ExecuteQuery(sNewQry) < 0 Then
                            ErrorCode2Msg("Could not Delete Process Detail!")
                            Return False
                        End If

                        sNewQry = " Delete From  POMRPRawMaterial Where pRowID='" & sRow_ID & "' "
                        If CommonFxn.ExecuteQuery(sNewQry) < 0 Then
                            ErrorCode2Msg("Could not Delete Raw Material Detail!")
                            Return False
                        End If




                    End If

                End If

            Next


            Return True
        End Function

        Private Function InsertUpateRMatProcess(ByVal sMatTypeID As String, ByVal sCS_RowID As String, ByVal sCS_RowID_TempID As String, ByVal sCS_MRP_RMID As String, ByVal sCS_MRP_RMTempID As String) As Boolean
            Dim sNewRowID, sNewQry, sRow_ID, RMaterial, ComponentID As String
            Dim iRow, IsSelected As Integer
            Dim drProcess() As DataRow
            If dt_RawMatProcess Is Nothing Then Return True

            drProcess = dt_RawMatProcess.Select(" CSTYPE='" & Trim(sMatTypeID) & "' And MRPCS_ID='" & Trim(sCS_RowID_TempID) & "'  And POMRPRMID='" & Trim(sCS_MRP_RMTempID) & "' ")
            RMaterial = "" : ComponentID = ""

            For iRow = 0 To drProcess.Length - 1
                sRow_ID = Trim(drProcess(iRow).Item("Row_ID"))
                IsSelected = Val(drProcess(iRow).Item("IsSelected"))

                If sRow_ID = "N" And IsSelected = 1 Then
                    sNewRowID = CommonFxn.GenerateNewID("POMRPProcActivity")

                    sNewQry = "Insert into POMRPProcActivity(pRowID,LocID,POMRPCSID,POMRPRMID,MaterialID,RMaterialID,ProcessID,SeqNo,WastePage,Rate,TotalQty,TotalOutQty,TotalValue,AddOnInfo,Processor, " & _
                  " recDirty, recEnable, recAddUser, recAddDt, recUser, recDt) " & _
                  " Values ( '" & sNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                  " '" & sCS_RowID & "','" & sCS_MRP_RMID & "', '', " & _
                  " '" & Trim(drProcess(iRow).Item("RMaterialID")) & "', '" & Trim(drProcess(iRow).Item("ProcessID")) & "', '" & Val(drProcess(iRow).Item("SeqNo")) & "', " & _
                  " " & Val(drProcess(iRow).Item("WastePage")) & "," & Val(drProcess(iRow).Item("Rate")) & "," & Val(drProcess(iRow).Item("TotalQty")) & "," & Val(drProcess(iRow).Item("TotalOutQty")) & "," & Val(drProcess(iRow).Item("TotalValue")) & ",'" & Trim(drProcess(iRow).Item("AddonInfo")) & "','" & Trim(drProcess(iRow).Item("Processor")) & "', " & _
                  " 1, 1,'" & CommonFxn.User.ID & "', getdate(), '" & CommonFxn.User.ID & "', getdate() ) "
                    If CommonFxn.ExecuteQuery(sNewQry) < 0 Then Return False

                Else

                    If IsSelected = 1 Then
                        sNewQry = " Update POMRPProcActivity Set " & _
                            " SeqNo = " & Val(drProcess(iRow).Item("SeqNo")) & ", " & _
                            " AddOnInfo = '" & Replace(Trim(drProcess(iRow).Item("AddonInfo")), "'", "''") & "', " & _
                            " WastePage = " & Val(drProcess(iRow).Item("WastePage")) & ", " & _
                            " Rate = " & Val(drProcess(iRow).Item("Rate")) & ", " & _
                            " TotalValue = " & Val(drProcess(iRow).Item("TotalValue")) & ", " & _
                            " TotalQty = " & Val(drProcess(iRow).Item("TotalQty")) & ", " & _
                            " TotalOutQty = " & Val(drProcess(iRow).Item("TotalOutQty")) & ", " & _
                            " Processor = '" & Trim(drProcess(iRow).Item("Processor")) & "', " & _
                            " RMaterialID = '" & Trim(drProcess(iRow).Item("RMaterialID")) & "', " & _
                            " recUser = '" & CommonFxn.User.ID & "', " & _
                            " recDT = getdate(),recEnable=1,recDirty=1 Where pRowID='" & sRow_ID & "' "
                        If CommonFxn.ExecuteQuery(sNewQry) < 0 Then Return False
                    Else
                        sNewQry = " Delete From  POMRPProcActivity Where pRowID='" & sRow_ID & "' "
                        If CommonFxn.ExecuteQuery(sNewQry) < 0 Then Return False
                    End If


                End If

            Next


            Return True
        End Function

        Private Function InsertUpdateItemMasterCostsheet() As Boolean
            Dim I_Comp_Type As Integer
            Dim I_Comp_ID, I_Item_ID, I_RowID As String
            I_Item_ID = Trim(dtContextInfo.Rows(0).Item("ItemID"))
            If I_Item_ID = "" Then Return False
            strQry = "Delete ItemCostsheetColorSizeDetails " & _
              " Where ItemID = '" & Trim(I_Item_ID) & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False

            strQry = "Delete ItemCostsheet " & _
                            " Where ItemID = '" & Trim(I_Item_ID) & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False

            If dtCostsheet Is Nothing Then Return True

            For I_CS = 0 To dtCostsheet.Rows.Count - 1
                I_Comp_Type = Val(dtCostsheet.Rows(I_CS).Item(""))
                I_Comp_ID = Trim(dtCostsheet.Rows(I_CS).Item(""))
                I_Item_ID = Trim(dtCostsheet.Rows(I_CS).Item(""))
                I_RowID = CommonFxn.GenerateNewID("ItemCostsheet")
            Next

            Return True
        End Function
#End Region

#Region "Get Material CostSheet"
        Private Function GetMRPCostsheet_New() As Boolean
            Dim sMatRowData As String
            Dim iMatValue As Decimal = 0
            sMatRowData = ""
            If dt_MaterialType.Rows.Count > 0 Then
                For T = 0 To dt_MaterialType.Rows.Count - 1
                    Dim MatTypeID, MatTypeName As String
                    MatTypeID = Trim(dt_MaterialType.Rows(T)("MainID"))
                    MatTypeName = Trim(dt_MaterialType.Rows(T)("MainDescr"))
                    sMatRowData = Trim(Request("hdMatTypeSave_" & MatTypeID))

                    iMatValue += Val(Request("txtCSCost_" & MatTypeID))

                    If sMatRowData = "" Then Continue For
                    If Not GetMRPCostsheet_New1(sMatRowData, MatTypeID) Then Return False
                Next
            End If

            'Production Activity Get Data
            sMatRowData = Trim(Request("hdMRPProduction_Save"))
            If sMatRowData <> "" Then If Not GetMRPCostsheet_New1(sMatRowData, "999") Then Return False
            'Production Activity Get Data

            'Production Activity Get Data
            sMatRowData = Trim(Request("hdOverHead_Save"))
            If sMatRowData <> "" Then If Not GetMRPCostsheet_New1(sMatRowData, "888") Then Return False

            strMaterialValue = iMatValue
            strProductionValue = Val(Request("txtCSCost2"))

            Return True
        End Function
        Private Function GetMRPCostsheet_New1(ByVal sMaterialDtl As String, ByVal sMatTypeID As String) As Boolean
            Dim drDtl(), drNewRow As DataRow
            Dim arrVal(), arrRowVal() As String
            Dim intCounter1 As Integer
            Dim blnCSDirty As Boolean

            strMaterialIDs = ""

            arrRowVal = Split(Trim(sMaterialDtl), "~")

            If IsNothing(arrRowVal) Then Return False

            For intCounter1 = 0 To arrRowVal.Length - 1
                arrVal = Split(arrRowVal(intCounter1), "|")
                If arrVal.Length < 42 Then ReDim Preserve arrVal(41)

                If strPoMRPHdrID <> "" Then
                    drDtl = dtCostsheet.Select(" ComponentType='" & Val(arrVal(1)) & "' And CSRowID='" & Trim(arrVal(0)) & "' And CSTYPE='" & Trim(sMatTypeID) & "' ")
                Else
                    drDtl = dtCostsheet.Select(" ComponentType='" & Val(arrVal(1)) & "' And CSRowID='' And ComponentID='" & Trim(arrVal(8)) & "'  And CSTYPE='" & Trim(sMatTypeID) & "' ")
                End If

                If drDtl.Length < 1 Then
                    drNewRow = dtCostsheet.NewRow()
                    drNewRow.Item("CSTYPE") = sMatTypeID
                    drNewRow.Item("CSRowID") = ""
                    drNewRow.Item("CSID") = "NEW" & intCounter1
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
                    drNewRow.Item("RMaterialID") = Trim(arrVal(38))
                    drNewRow.Item("RMaterialDescr") = Trim(arrVal(39))
                    drNewRow.Item("Buy") = Val(arrVal(37))
                    drNewRow.Item("VendorID") = Trim(arrVal(40))
                    drNewRow.Item("VendorName") = Trim(arrVal(41))
                    drNewRow.Item("recDirty") = 1

                    If (Val(arrVal(1)) = 1) Then
                        drNewRow.Item("TotalConsumptionQty") = Val(arrVal(42))
                        drNewRow.Item("TotalRMaterialQty") = Val(arrVal(43))
                        drNewRow.Item("PackingMatCalType") = Val(arrVal(44))
                        drNewRow.Item("PackingMatCalValue") = Val(arrVal(45))
                        drNewRow.Item("ItemOQty") = Val(arrVal(49))
                        GetRawMaterial(sMatTypeID, Trim(arrVal(48)), "NEW" & intCounter1)
                        'GetMaterialProcessList(sMatTypeID, Trim(arrVal(47)), "NEW" & intCounter1, Trim(arrVal(8)), Trim(arrVal(38)), Val(arrVal(42)))
                    Else
                        drNewRow.Item("TotalConsumptionQty") = 0
                        drNewRow.Item("TotalRMaterialQty") = 0
                        drNewRow.Item("PackingMatCalType") = 0
                        drNewRow.Item("PackingMatCalValue") = 0
                        drNewRow.Item("ItemOQty") = 0
                    End If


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

                    If strPoMRPHdrID = "" Then drNewRow.Item("CSID") = "NEW" & intCounter1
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
                    drNewRow.Item("RMaterialID") = Trim(arrVal(38))
                    drNewRow.Item("RMaterialDescr") = Trim(arrVal(39))
                    drNewRow.Item("VendorID") = Trim(arrVal(40))
                    drNewRow.Item("VendorName") = Trim(arrVal(41))
                    drNewRow.Item("Buy") = Val(arrVal(37))
                    drNewRow.Item("recDirty") = 1
                    If (Val(arrVal(1)) = 1) Then
                        drNewRow.Item("TotalConsumptionQty") = Val(arrVal(42))
                        drNewRow.Item("TotalRMaterialQty") = Val(arrVal(43))
                        drNewRow.Item("PackingMatCalType") = Val(arrVal(44))
                        drNewRow.Item("PackingMatCalValue") = Val(arrVal(45))
                        drNewRow.Item("ItemOQty") = Val(arrVal(49))
                        GetRawMaterial(sMatTypeID, Trim(arrVal(48)), IIf(strPoMRPHdrID = "", "NEW" & intCounter1, Trim(arrVal(0))))
                        ' GetMaterialProcessList(sMatTypeID, Trim(arrVal(47)), IIf(strPoMRPHdrID = "", "NEW" & intCounter1, Trim(arrVal(0))), Trim(arrVal(8)), Trim(arrVal(38)), Val(arrVal(42)))
                    Else
                        drNewRow.Item("TotalConsumptionQty") = 0
                        drNewRow.Item("TotalRMaterialQty") = 0
                        drNewRow.Item("PackingMatCalType") = 0
                        drNewRow.Item("PackingMatCalValue") = 0
                        drNewRow.Item("ItemOQty") = 0
                    End If

                    blnCSDirty = True
                End If

            Next

            strMaterialValue = Val(Request("txtCSCost1"))
            strProductionValue = Val(Request("txtCSCost2"))
            Return blnCSDirty
        End Function

        Private Function GetRawMaterial(ByVal sMatTypeID As String, ByVal iRowID As Integer, ByVal sCS_RowID As String) As Boolean
            If sMatTypeID <> "02" Then Return True
            Dim drRM(), dr_RM As DataRow
            Dim sRMString, sMainArr(), sSubArr(), sRowID, sMatID, sColorID, sWidth, sProcessString, sRM_RowID As String
            Dim IsSelected, IsColor, IsSize, IsQtyCalType As Integer
            sRMString = Trim(Request("hdRMatSave_" & sMatTypeID & "_" & iRowID))

            If sRMString = "" Then Return True

            sMainArr = sRMString.Split("|")


            For M = 0 To sMainArr.Length - 1 'Main Loop Start
                sProcessString = ""
                If sMainArr(M) = "" Then Continue For
                sSubArr = sMainArr(M).Split("~")
                If sSubArr.Length < 12 Then Continue For
                IsSelected = Val(sSubArr(0))
                sRowID = Trim(sSubArr(1))
                sMatID = Trim(sSubArr(2))
                IsColor = Trim(sSubArr(4))
                IsSize = Trim(sSubArr(5))
                sColorID = Trim(sSubArr(6))
                sWidth = Trim(sSubArr(7))
                IsQtyCalType = Val(sSubArr(8))
                sProcessString = Trim(sSubArr(14))
                drRM = dt_RawMaterial.Select("pRowID='" & sRowID & "'")
                If drRM.Length < 1 Then
                    dr_RM = dt_RawMaterial.NewRow()
                    sRM_RowID = "NRM" & M
                    dr_RM.Item("CSTYPE") = sMatTypeID
                    dr_RM.Item("POMRPCSID") = sCS_RowID
                    dr_RM.Item("pRowID") = "NRM" & M
                    dr_RM.Item("RMaterialID") = sMatID

                    dr_RM.Item("CUnitID") = Trim(sSubArr(3))

                    dr_RM.Item("IsColor") = IsColor
                    dr_RM.Item("IsSize") = IsSize
                    dr_RM.Item("ColorID") = sColorID
                    dr_RM.Item("Width") = sWidth

                    dr_RM.Item("QtyCalType") = IsQtyCalType
                    dr_RM.Item("QtyCal") = Val(sSubArr(9))
                    dr_RM.Item("Qty") = Val(sSubArr(10))
                    dr_RM.Item("ReqTotalQty") = Val(sSubArr(13))

                    dr_RM.Item("Rate") = Val(sSubArr(11))
                    dr_RM.Item("TotalAmount") = Val(sSubArr(12))

                    dr_RM.Item("recEnable") = IsSelected
                    dt_RawMaterial.Rows.Add(dr_RM)
                Else
                    dr_RM = drRM(0)
                    sRM_RowID = dr_RM.Item("pRowID")
                    dr_RM.Item("CSTYPE") = sMatTypeID
                    dr_RM.Item("POMRPCSID") = sCS_RowID

                    dr_RM.Item("IsColor") = IsColor
                    dr_RM.Item("IsSize") = IsSize
                    dr_RM.Item("ColorID") = sColorID
                    dr_RM.Item("Width") = sWidth

                    dr_RM.Item("CUnitID") = Trim(sSubArr(3))

                    dr_RM.Item("QtyCalType") = IsQtyCalType
                    dr_RM.Item("QtyCal") = Val(sSubArr(9))
                    dr_RM.Item("Qty") = Val(sSubArr(10))
                    dr_RM.Item("ReqTotalQty") = Val(sSubArr(13))

                    dr_RM.Item("Rate") = Val(sSubArr(11))
                    dr_RM.Item("TotalAmount") = Val(sSubArr(12))

                    dr_RM.Item("recEnable") = IsSelected
                End If

                GetRawMatProcess(sMatTypeID, sProcessString, sCS_RowID, sRM_RowID, sMatID)
            Next 'Main Loop End

            Return True
        End Function
        Private Function GetRawMatProcess(ByVal sMatTypeID As String, ByVal sProcessString As String, ByVal sCS_RowID As String, ByVal sMRP_RMID As String, ByVal sMRPRawMatID As String) As Boolean
            Dim drDtl1(), drNewRow1 As DataRow
            Dim arrRowMainStr(), arrSubStr() As String

            If sProcessString = "" Then Return True

            arrRowMainStr = Split(Trim(sProcessString), "!")


            For iLoop = 0 To arrRowMainStr.Length - 1
                arrSubStr = Split(arrRowMainStr(iLoop), "^")
                drDtl1 = dt_RawMatProcess.Select(" CSTYPE='" & Trim(sMatTypeID) & "' And MRPCS_ID='" & Trim(sCS_RowID) & "' And ProcessID='" & Trim(arrSubStr(0)) & "' And POMRPRMID='" & sMRP_RMID & "' ")
                If drDtl1.Length < 1 Then
                    drNewRow1 = dt_RawMatProcess.NewRow()
                    drNewRow1.Item("POMRPRMID") = sMRP_RMID
                    drNewRow1.Item("CSTYPE") = sMatTypeID
                    drNewRow1.Item("MRPCS_ID") = Trim(sCS_RowID)
                    drNewRow1.Item("ProcessID") = Trim(arrSubStr(0))
                    drNewRow1.Item("ProcessDescr") = Trim(arrSubStr(1))
                    drNewRow1.Item("AddonInfo") = Trim(arrSubStr(2))
                    drNewRow1.Item("Rate") = Val(arrSubStr(3))
                    drNewRow1.Item("WastePage") = Val(arrSubStr(4))
                    drNewRow1.Item("SeqNo") = iLoop + 1
                    drNewRow1.Item("Processor") = Trim(arrSubStr(6))
                    drNewRow1.Item("ProcessorName") = Trim(arrSubStr(7))

                    drNewRow1.Item("TotalValue") = Val(arrSubStr(8))

                    drNewRow1.Item("Row_ID") = "N"
                    'drNewRow1.Item("MaterialID") = sMaterial_ID
                    drNewRow1.Item("RMaterialID") = sMRPRawMatID

                    drNewRow1.Item("TotalQty") = 0
                    drNewRow1.Item("TotalOutQty") = 0

                    'drNewRow1.Item("TotalQty") = Math.Round(IIf(Val(arrSubStr(4)) > 0, Val(Val(arrSubStr(4)) * Val(sMaterialQty) / 100) + Val(sMaterialQty), Val(sMaterialQty)))
                    ' drNewRow1.Item("TotalOutQty") = Val(sMaterialQty)
                    drNewRow1.Item("IsSelected") = 1
                    drNewRow1.Item("recDirty") = 1
                    dt_RawMatProcess.Rows.Add(drNewRow1)
                Else
                    drNewRow1 = drDtl1(0)
                    drNewRow1.Item("POMRPRMID") = sMRP_RMID
                    drNewRow1.Item("MRPCS_ID") = Trim(sCS_RowID)
                    drNewRow1.Item("ProcessID") = Trim(arrSubStr(0))
                    drNewRow1.Item("ProcessDescr") = Trim(arrSubStr(1))
                    drNewRow1.Item("AddonInfo") = Trim(arrSubStr(2))
                    drNewRow1.Item("Rate") = Val(arrSubStr(3))
                    drNewRow1.Item("WastePage") = Val(arrSubStr(4))
                    drNewRow1.Item("SeqNo") = iLoop + 1
                    drNewRow1.Item("Processor") = Trim(arrSubStr(6))
                    drNewRow1.Item("ProcessorName") = Trim(arrSubStr(7))
                    drNewRow1.Item("RMaterialID") = sMRPRawMatID
                    drNewRow1.Item("IsSelected") = Trim(arrSubStr(5))
                    drNewRow1.Item("TotalValue") = Val(arrSubStr(8))

                    ' drNewRow1.Item("TotalQty") = Math.Round(IIf(Val(arrSubStr(4)) > 0, Val(Val(arrSubStr(4)) * Val(sMaterialQty) / 100) + Val(sMaterialQty), Val(sMaterialQty)))
                    ' drNewRow1.Item("TotalOutQty") = Val(sMaterialQty)

                    drNewRow1.Item("TotalQty") = 0
                    drNewRow1.Item("TotalOutQty") = 0

                    If strPoMRPHdrID = "" Then drNewRow1.Item("Row_ID") = "N"
                End If
            Next

            Return True
        End Function
#End Region

#Region "Get Production CostSheet"
        'Get InputMaterial Detail
        Private Function GetInputMaterialDetail() As Boolean
            Dim intItSzLoop As Integer
            Dim strTemp, strProductionActivityID, strInputMaterialID, strMaterialDesc, strInputMsterialType, arrTemp(), arrItRow() As String
            Dim dr(), Ndr As DataRow
            Dim dblQty As Double

            strTemp = Request("hdInputMaterial_Save")        ' jRowSep='|~!', jFldSep='!~|'

            If Trim(strTemp) = "" Then Return False
            arrTemp = Split(strTemp, "|~!")
            dtInputMaterial.Rows.Clear()
            For intItSzLoop = 0 To arrTemp.Length - 1
                arrItRow = Split(arrTemp(intItSzLoop), "!~|")
                strProductionActivityID = arrItRow(0)
                strMaterialDesc = arrItRow(1)
                strInputMaterialID = arrItRow(2)
                dblQty = Val(arrItRow(3))
                strInputMsterialType = arrItRow(4)
                Ndr = dtInputMaterial.NewRow()
                Ndr.Item("MaterialDescr") = strMaterialDesc
                Ndr.Item("MaterialID") = strInputMaterialID
                Ndr.Item("POMRPProcID") = strProductionActivityID
                Ndr.Item("Quantity") = dblQty
                Ndr.Item("numVal1") = strInputMsterialType
                Ndr.Item("recEnable") = Val(arrItRow(5))
                dtInputMaterial.Rows.Add(Ndr)
                GetInputMaterialDetail = True

            Next

        End Function

        ' Get OutPutMaterial Detail
        Private Function GetOutputMaterialDetail() As Boolean
            Dim intItSzLoop As Integer
            Dim strTemp, strProductionActivityID, strOutputMaterialID, strOutMaterialDesc, strAddOnInfo, arrTemp(), arrItRow() As String
            Dim dr(), Ndr As DataRow
            Dim dblQty As Double

            strTemp = Request("hdOutPutMaterial_Save")        ' jRowSep='|~!', jFldSep='!~|'

            If Trim(strTemp) = "" Then Return False
            dtOutputMaterial.Rows.Clear()
            arrTemp = Split(strTemp, "|~!")
            For intItSzLoop = 0 To arrTemp.Length - 1
                arrItRow = Split(arrTemp(intItSzLoop), "!~|")
                strProductionActivityID = arrItRow(0)
                strOutMaterialDesc = arrItRow(1)
                strOutputMaterialID = arrItRow(2)
                dblQty = Val(arrItRow(3))
                strAddOnInfo = arrItRow(4)
                Ndr = dtOutputMaterial.NewRow()

                Ndr.Item("MaterialDescr") = strOutMaterialDesc
                Ndr.Item("MaterialID") = strOutputMaterialID
                Ndr.Item("POMRPProcID") = strProductionActivityID
                Ndr.Item("Quantity") = dblQty
                Ndr.Item("AddOnInfo") = strAddOnInfo
                Ndr.Item("recEnable") = Val(arrItRow(5))
                dtOutputMaterial.Rows.Add(Ndr)
                GetOutputMaterialDetail = True



            Next
            Return True
        End Function
#End Region

#Region "Add Row In DataTable"
        Private Sub AddToDateTable(ByVal strDateName As String, ByVal strDateValue As String, Optional ByVal intDateType As Int16 = 0)
            If Trim(strDateValue) = "" Then Exit Sub

            Dim strHoliday, strWorkingDate As String

            strHoliday = "" : strWorkingDate = strDateValue
            strHoliday = FrontObject.IsHoliday(strDateValue, 0)
            If Trim(strHoliday) <> "" And Not blnCanPlanOnHoliday Then
                strWorkingDate = FrontObject.GetWorkingDay(strDateValue, , IIf(intDateType = 1, -1, 1))
            End If

            Dim Ndr As DataRow
            Ndr = dtStartDate.NewRow()
            Ndr("DateType") = intDateType
            Ndr("DateName") = strDateName
            Ndr("DateValue") = strDateValue
            Ndr("IsHoliday") = strHoliday
            Ndr("WorkingDate") = strWorkingDate
            dtStartDate.Rows.Add(Ndr)
        End Sub
#End Region

#Region " Verification Intimation "
        Public Sub DisplayIntimationDtl()
            If Not blnSendMail OrElse iMRPStatus <> 75 Then Exit Sub

            Dim sValue As String
            Dim bIntimation As Boolean

            bIntimation = Not IsDBNull(dtContextInfo.Rows(0).Item("IntimationDt"))

            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")

            ' -- Heading -------------------------------------------------------
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap align='left' colspan='5' class='BorderLeftSilver BorderTopSilver'>")
            Response.Write("<a id='QRComments' class='questext2 Bold SmallCaps' href='#Top'>&nbsp;Verification Intimation</a>&nbsp;</td>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderRightSilver BorderTopSilver'>&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------

            ' -- Intimation ----------------------------------------------------
            If bIntimation Then
                sValue = Format(dtContextInfo.Rows(0).Item("IntimationDt"), "dd-MMM-yyyy h:mm tt")
            Else : sValue = "Pending"
            End If
            Response.Write("<tr height='24px'>")
            Response.Write("<td nowrap width='1%' align='left' valign='middle' class='BorderLeftSilver BorderRight BorderTopSilver questext2 Bold'>&nbsp;Intimation&nbsp;</td>")
            Response.Write("<td nowrap width='1%' align='left' valign='middle' class='BorderRight BorderTopSilver questext2'>&nbsp;&nbsp;&nbsp;&nbsp;Sent On&nbsp;</td>")
            Response.Write("<td nowrap width='28%' align='left' valign='middle' class='BorderRight BorderTopSilver " & IIf(bIntimation, "questext2", "ErrorMessage") & " Bold'>")
            Response.Write("&nbsp;" & sValue & "&nbsp;</td>")

            Response.Write("<td nowrap colspan='2' width='69%' align='left' valign='middle' class='BorderTopSilver questext2'>&nbsp;&nbsp;</td>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderRightSilver BorderTopSilver questext2'>&nbsp;")

            Response.Write("<input type='button' name='blnVerificationIntimation' id='blnVerificationIntimation' " _
                           & " value='" & IIf(IsDBNull(dtContextInfo.Rows(0).Item("IntimationDt")), "", "Re-") & "Send Intimation ... ' onclick='javascript:ShowMRPVerificationEmailBox()' " _
                           & " class='InputButtonBorder XXSmall' style='width: 160px; height: 20px; margin: 2px;' />")

            Response.Write("&nbsp;&nbsp;&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------

            ' -- Bottom Gap ----------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td colspan='6' valign='top' class='BorderTopSilver NinePX'>&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------

            Response.Write("</table>")
        End Sub

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Function MRPVerificationIntimation_SendScript(ByVal POMRPHdrID As String) As String
            Dim iLoop As Integer
            Dim strSomeScript As String
            Dim dt_Email As DataTable
            strSomeScript = ""
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            strSomeScript &= "MRPVerification_Email_setVars(" & CommonFxn.User.ScreenType & ",'" & POMRPHdrID & "'); " & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Add Email IDs --------------------------------------------------------------------
            dt_Email = LoadDefaultEmailList(POMRPHdrID)
            If Not IsNothing(dt_Email) AndAlso dt_Email.Rows.Count > 0 Then
                For iLoop = 0 To dt_Email.Rows.Count - 1
                    If Trim(dt_Email.Rows(iLoop).Item("EmailID")) = "" Then Continue For
                    strSomeScript &= "MRPVerification_Email_addItem(" & _
                        " '','" & Replace(Trim(dt_Email.Rows(iLoop).Item("Name")), "'", "&#39;") & "', " & _
                        " '" & Replace(Trim(dt_Email.Rows(iLoop).Item("EmailID")), "'", "&#39;") & "',1);" & vbNewLine
                Next
            Else
                strSomeScript &= "MRPVerification_Email_AddNewRow(0);" & vbNewLine
            End If
            strSomeScript &= "MRPVerification_Email_SetIndex(MRPVerification_Email_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function

        Function LoadDefaultEmailList(ByVal POMRPHdrID As String) As DataTable
            Dim sQry As String
            Dim ds As DataSet
            sQry = " Select Name, EmailID From POMRPIntimationDetail Where POMRPHdrID = '" & POMRPHdrID & "'" & _
                " UNION " & _
                " Select ISNULL(mr.UserName,'') As Name, ISNULL(mr.Email,'') As EmailID " & _
                " From POMRPHdr " & _
                " Join POItemDtl dtl On dtl.pRowID = POMRPHdr.POItemDtlID " & _
                " Join POItemHdr hdr On hdr.pRowID = dtl.POItemHdrID " & _
                " Join POHdr On POHdr.pRowID = hdr.POID " & _
                " Join SubTeamHeader mr On mr.pRowID = POHdr.MRTeam " & _
                " Where POMRPHdr.pRowID = '" & POMRPHdrID & "' "

            ds = CommonFxn.GetData(sQry)
            If ds Is Nothing OrElse ds.Tables.Count < 1 Then Return Nothing
            Return ds.Tables(0)
        End Function

        Private Function GetMRPIntimationAttachment(ByVal POMRPID As String) As String
            Dim strPath As String = String.Empty
            Dim RepPDfView As PDFReportFunction

            ' -- Generate Report ------------------------------------------------
            Try
                RepPDfView = New PDFReportFunction(CommonFxn, "MRPPRINT", POMRPID, "", 1, "")
                If Trim(RepPDfView.ReportName) <> "" Then
                    strPath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "/Temp/" & RepPDfView.ReportName _
                        & Chr(7) & RepPDfView.ReportName
                End If
            Catch ex As Exception
                strPath = ""
            End Try

            Return strPath
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Function SendMRPVerificationIntimation_ViaMail(ByVal POMRPHdrID As String, ByVal EmailList As String) As String
            Dim dtMailList, dtItemList As DataTable
            Dim sSubject, sMailBody, sEmailID, sQry, sNewID, sVal As String
            CommonFxn = HttpContext.Current.Session("CommonFxn")

            dtMailList = GetIntimationDetails(EmailList)
            dtItemList = GetMRPIntimationContent(POMRPHdrID)

            sSubject = "{" & Trim(CommonFxn.SystemValues.Item("ProductName")) & "} RE: " & " "
            sVal = " MRP verified for PO No. - " & Trim(dtItemList.Rows(0).Item("BuyerPONo")) & " (" & Trim(dtItemList.Rows(0).Item("IIPONo")) & ")" & _
                " Item Descr - " & Trim(dtItemList.Rows(0).Item("CustomerItemDescr"))
            sSubject = sSubject & sVal


            ' ----- Build Mail Body --------------------------------------------
            sMailBody = "Dear Sir/Madam <br><br>"
            sMailBody = sMailBody & sVal & " [MRP Ref No. - " & Trim(dtItemList.Rows(0).Item("MRPID")) & "]"

            ' ----- Send Mail's ------------------------------------------------
            Dim MailObj As New BuyerEaseBH.SendingMails(CommonFxn)

            For i = 0 To dtMailList.Rows.Count - 1
                If Val(dtMailList.Rows(i).Item("IsSelected")) < 1 Then Continue For
                sEmailID = dtMailList.Rows(i).Item("EmailID")
                If Not MailObj.SendMail("", CommonFxn.User.Name, sEmailID, sSubject, sMailBody, GetMRPIntimationAttachment(dtItemList.Rows(0).Item("POMRPDtlID")), True, False) Then
                    FrontObject.EmailSendingLog(0, "MRPINT", "MRP Mail Intimation", sEmailID, sSubject, "", "", "", "", POMRPHdrID, "", 0, "", "")
                    Return "Mail could not send.!0"
                End If
                FrontObject.EmailSendingLog(0, "MRPINT", "MRP Mail Intimation", sEmailID, sSubject, "", "", "", "", POMRPHdrID, "", 0, "", "")
            Next

            ' ----- Update Mail Status -----------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                Return "Mail successfully sent but Mail send status could not save in database.!0"
            End If

            For j = 0 To dtMailList.Rows.Count - 1
                If Val(dtMailList.Rows(j).Item("IsSelected")) < 1 Then Continue For
                sNewID = CommonFxn.GenerateNewID("POMRPIntimationDetail")
                sQry = " Insert Into POMRPIntimationDetail " & _
                    " (pRowID, LocID, POMRPHdrID, EmailID, Name, recUser, recDt) " & _
                    " Values (" & _
                    " '" & sNewID & "'," & _
                    " '" & CommonFxn.ApplicationValues.Item("Location") & "'," & _
                    " '" & Trim(POMRPHdrID) & "'," & _
                    " '" & Trim(dtMailList.Rows(j).Item("EmailID")) & "'," & _
                    " '" & Trim(dtMailList.Rows(j).Item("Name")) & "'," & _
                    " '" & CommonFxn.User.ID & "'," & _
                    " getDate() " & _
                    " ) "

                If CommonFxn.ExecuteQuery(sQry) < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Return "Mail successfully sent but Mail send status could not save in database.!0"
                End If
            Next
            sQry = "Update POMRPHdr Set IntimationDt = getDate() Where pRowID = '" & Trim(POMRPHdrID) & "' "

            If CommonFxn.ExecuteQuery(sQry) < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                Return "Mail successfully sent but Mail send status could not save in database.!0"
            End If

            CommonFxn.ExecuteQuery("Commit Tran")

            Return "Mail successfully sent.!1"
        End Function

        Function GetMRPIntimationContent(ByVal POMRPHdrID As String) As DataTable
            Dim strSql As String
            Dim ds As DataSet
            strSql = " Select mrp.pRowID As MRPID, dtl.pRowID As POMRPDtlID, ISNULL(POHdr.BuyerPONo,'') As BuyerPONo, ISNULL(IIPONo,'') As IIPONo, " & _
                " ISNULL(hdr.CustomerItemDescr,'') As CustomerItemDescr " & _
                " From POMRPHdr mrp" & _
                " Join POItemDtl dtl On dtl.pRowID =  mrp.POItemDtlID" & _
                " Join POItemHdr hdr On hdr.pRowID = dtl.POItemHdrID" & _
                " Join POHdr On POHdr.pROwiD = hdr.POID" & _
                " Where mrp.pRowid = '" & POMRPHdrID & "'"

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            Try
                ds = CommonFxn.GetData(strSql)
            Catch ex As Exception
                Return Nothing
            End Try

            If ds Is Nothing OrElse ds.Tables.Count < 1 Then Return Nothing
            Return ds.Tables(0)
        End Function

        Private Function GetIntimationDetails(ByVal emailList As String) As DataTable
            Dim ndrDetails As DataRow
            Dim arrRowDetail(), arrDetails() As String
            Dim intLoop As Integer
            Dim dt_Email As New DataTable

            ' ------- GET Email Details ---------------------------------------
            If Trim(emailList) = "" Then Return dt_Email
            arrRowDetail = Split(emailList, "|~!")
            If IsNothing(arrRowDetail) Then Return dt_Email

            dt_Email.Columns.Add("Name")
            dt_Email.Columns.Add("EmailID")
            dt_Email.Columns.Add("IsSelected")

            For intLoop = 0 To arrRowDetail.Length - 1
                arrDetails = Split(arrRowDetail(intLoop), "!~|")

                ndrDetails = dt_Email.NewRow()

                ndrDetails("Name") = Trim(arrDetails(0))
                ndrDetails("EmailID") = Trim(arrDetails(1))
                ndrDetails("IsSelected") = Val(arrDetails(2))

                dt_Email.Rows.Add(ndrDetails)

            Next
            Return dt_Email
            ' -----------------------------------------------------------------
        End Function

#End Region

#Region " Profitability "
        Sub DisplayProfitability()

            Dim blnProfit As Boolean
            Dim dDiff, dItemVal, dProfitLossPer, dProfitLoss As Double
            strQry = " Select MRPCost = ( Cost1 + Cost2 + ISNULL(Cost8,0) + ISNULL(Cost9,0) ), POItemHdr.Price As ItemPrice, POItemDtl.OrderQty, ItemValue = (POItemHdr.Price * POItemHdr.Qty), " & _
                " Case genCurrency.Abbrv When '' Then genCurrency.MainDescr Else genCurrency.Abbrv End As POCurrency, ISNULL(POHdr.CurrencyID,'') As POCurrencyID, " & _
                " ISNULL(co.LCurrencyID,'') As LCurrencyID, " & _
                " Case genLCurrency.Abbrv When '' Then genLCurrency.MainDescr Else genLCurrency.Abbrv End As LocalCurrency, POMRPHdr.ProfitabilityConvRate " & _
                " From POMRPHdr " & _
                " Inner Join POItemDtl On POItemDtl.pRowID = POMRPHdr.POItemDtlID " & _
                " Inner Join POItemHdr On POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                " Inner Join POHdr On POHdr.pRowID = POItemHdr.POID " & _
                " Left Join GenMst genCurrency On genCurrency.pGenRowID = POHdr.CurrencyID And genCurrency.GenID = '180' " & _
                " Left Join CompanyMaster co On co.AssoID = POHdr.CompanyID " & _
                " Left Join GenMst genLCurrency On genLCurrency.pGenRowID = co.LCurrencyID And genLCurrency.GenID = '180' " & _
                " Where POMRPHdr.pRowID = '" & strPoMRPHdrID & "' "

            ds = CommonFxn.GetData(strQry)
            If ds Is Nothing OrElse ds.Tables.Count < 1 OrElse ds.Tables(0).Rows.Count < 1 Then Return

            dItemVal = Val(ds.Tables(0).Rows(0).Item("ItemValue")) * Val(ds.Tables(0).Rows(0).Item("ProfitabilityConvRate"))

            blnProfit = dItemVal > Val(ds.Tables(0).Rows(0).Item("MRPCost"))
            dDiff = dItemVal - Val(ds.Tables(0).Rows(0).Item("MRPCost"))

            Response.Write("<table id='exHdrProfitability' name='exHdrProfitability' width='100%' cellspacing='0' cellpadding='0' border='0'>")

            Response.Write("<tr class='silver' height='24'>")

            Response.Write("<td colspan='4' width='99%' style='padding-left:10px;' class='questions BorderLeftSilver BorderRightSilver BorderTopSilver Bold SmallCaps'>Profitability")
            Response.Write("</td>")

            Response.Write("</tr>")

            ' Item Value
            Response.Write("<tr  height='24' >")
            Response.Write("<td width='35%' class='BorderLeftSilver BorderTopSilver'>")
            Response.Write("</td>")
            Response.Write("<td width='15%' class='questext BorderTopSilver silver Bold BorderLeftSilver'>&nbsp;Item Value&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='15%' nowrap align='right' class='questext BorderTopSilver BorderLeftSilver BorderRightSilver'>")
            Response.Write("&nbsp;" & ds.Tables(0).Rows(0).Item("POCurrency") & "&nbsp; <input type='text' id='txtItemVal' name='txtItemVal' readonly class='questext InputNoBorder' style='width:80%; text-align:right;' ")
            Response.Write(" value='" & Format(ds.Tables(0).Rows(0).Item("ItemValue"), "0.00") & "' >")
            Response.Write("</input> &nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='35%' class='BorderRightSilver BorderTopSilver' >")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' Conversion
            Response.Write("<tr  height='24' >")
            Response.Write("<td width='35%' class='BorderLeftSilver '>")
            Response.Write("</td>")
            Response.Write("<td width='15%' class='questext BorderTopSilver silver Bold BorderLeftSilver'>&nbsp;Conversion Rate&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='15%' align='right' class='questext BorderTop BorderLeftSilver BorderRightSilver'>")
            Response.Write("&nbsp; <input type='text' id='txtCurrConv' name='txtCurrConv' onchange='CalculateProfitability();' class='questext InputNoBorder' style='width:80%; text-align:right;' ")
            Response.Write(" value='" & Format(ds.Tables(0).Rows(0).Item("ProfitabilityConvRate"), "0.00") & "' >")
            Response.Write("</input> &nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='35%' class='BorderRightSilver ' >")
            Response.Write("</td>")
            Response.Write("</tr>")


            ' Item Value after Convesion
            Response.Write("<tr  height='24'>")
            Response.Write("<td width='35%' class='BorderLeftSilver '>")
            Response.Write("</td>")
            Response.Write("<td width='15%' class='questext BorderTopSilver silver Bold BorderLeftSilver'>&nbsp;Item Value&nbsp;")
            Response.Write("</td>")
            Response.Write("<td nowrap width='15%' align='right' class='questext BorderTop BorderLeftSilver BorderRightSilver'>")
            Response.Write("&nbsp;" & ds.Tables(0).Rows(0).Item("LocalCurrency") & "&nbsp; <input type='text' id='txtItemValChanged' name='txtItemValChanged' readonly class='questext InputNoBorder' style='width:80%; text-align:right;' ")
            Response.Write(" value='" & Format(dItemVal, "0.00") & "' >")
            Response.Write("</input> &nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='35%' class='BorderRightSilver ' >")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' MRP Cost
            Response.Write("<tr  height='24'>")
            Response.Write("<td width='35%' class='BorderLeftSilver '>")
            Response.Write("</td>")
            Response.Write("<td width='15%' class='questext BorderTopSilver silver Bold BorderLeftSilver'>&nbsp;MRP Cost&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='15%' align='right' class='questext BorderTop BorderLeftSilver BorderRightSilver'>")
            Response.Write("&nbsp; <input type='text' id='txtMRPVal' name='txtMRPVal' readonly class='questext InputNoBorder' style='width:80%; text-align:right;' ")
            Response.Write(" value='" & Format(ds.Tables(0).Rows(0).Item("MRPCost"), "0.00") & "' >")
            Response.Write("</input> &nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='35%' class='BorderRightSilver ' >")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' Profit / Loss
            Response.Write("<tr  height='24'>")
            Response.Write("<td width='35%' class='BorderLeftSilver '>")
            Response.Write("</td>")
            Response.Write("<td id='tdProfitLoss' width='15%' class='questext BorderTopSilver silver Bold BorderLeftSilver'>&nbsp;" & IIf(blnProfit, "Profit", "Loss") & "&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='15%' align='right' class='questext BorderTopSilver BorderLeftSilver Bold BorderRightSilver' style='" & IIf(blnProfit, "", "color:red;") & "'>")
            Response.Write("&nbsp; <input type='text' id='txtProfitLoss' name='txtProfitLoss' readonly class='questext InputNoBorder' style='width:80%; " & IIf(blnProfit, "", "color:red;") & " text-align:right;' ")
            Response.Write(" value='" & Format(IIf(dDiff < 0, dDiff * -1, dDiff), "0.00") & "' >")
            Response.Write("</input> &nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='35%' class='BorderRightSilver ' >")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' Profit Loss Percentage
            dProfitLoss = IIf(dDiff < 0, dDiff * -1, dDiff)
            dProfitLossPer = IIf(dItemVal > 0 And dProfitLoss > 0, (Val(dProfitLoss) / Val(dItemVal)), 0) * 100
            Response.Write("<tr  height='24'>")
            Response.Write("<td width='35%' class='BorderLeftSilver '>")
            Response.Write("</td>")
            Response.Write("<td id='tdProfitLossPercentage' width='15%' class='questext BorderTopSilver silver Bold BorderLeftSilver'>&nbsp;" & IIf(blnProfit, "Profit %", "Loss %") & "&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='15%' align='right' class='questext BorderTopSilver BorderLeftSilver Bold BorderRightSilver' style='" & IIf(blnProfit, "", "color:red;") & "'>")
            Response.Write("&nbsp; <input type='text' id='txtProfitLossPercentage' name='txtProfitLossPercentage' readonly class='questext InputNoBorder' style='width:80%; " & IIf(blnProfit, "", "color:red;") & " text-align:right;' ")
            Response.Write(" value='" & Format(dProfitLossPer, "0.00") & "' >")
            Response.Write("</input> &nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='35%' class='BorderRightSilver ' >")
            Response.Write("</td>")
            Response.Write("</tr>")

            'Profit/Loss per Unit
            Response.Write("<tr  height='24'>")
            Response.Write("<td width='35%' class='BorderLeftSilver '>")
            Response.Write("</td>")
            Response.Write("<td id='tdProfitLossPU' width='15%' class='questext BorderTopSilver silver Bold BorderLeftSilver'>&nbsp;" & IIf(blnProfit, "Profit", "Loss") & " per unit&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='15%' align='right' class='questext BorderTop BorderLeftSilver Bold BorderRightSilver' style='" & IIf(blnProfit, "", "color:red;") & "'>")
            Response.Write("&nbsp; <input type='text' id='txtProfitLossPerUnit' name='txtProfitLossPerUnit' readonly class='questext InputNoBorder' style='width:80%; " & IIf(blnProfit, "", "color:red;") & " text-align:right;' ")
            Response.Write(" value='" & Format((IIf(dDiff < 0, dDiff * -1, dDiff)) / Val(ds.Tables(0).Rows(0).Item("OrderQty")), "0.00") & "'>")
            Response.Write("</input> &nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='35%' class='BorderRightSilver ' >")
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr><td colspan='4' class='FourPX BorderTopSilver'>&nbsp;</td></tr>")
            Response.Write("</table>")

        End Sub
#End Region

#Region "Build MRP Script"
        Protected Function GetRMString(ByVal CSTYPE As String, ByVal CS_CostSheetID As String, ByVal CS_MatID As String) As String
            Dim str As String : str = ""
            Dim sRow_ID As String
            Dim sProcess As String
            Dim dr() As DataRow
            If IsNothing(dt_RawMaterial) Then Return str
            If dt_RawMaterial.Rows.Count < 1 Then Return str
            dr = dt_RawMaterial.Select(" CSTYPE='" & CSTYPE & "' And POMRPCSID='" & CS_CostSheetID & "' ")
            If dr.Length < 1 Then Return str


            For intLoop = 0 To dr.Length - 1
                sRow_ID = Trim(dr(intLoop).Item("pRowID"))
                If sRow_ID = "" Or sRow_ID = "NEW" Or sRow_ID.Length <> 10 Then Continue For
                sProcess = GetRMProcessString(CSTYPE, Trim(dr(intLoop).Item("pRowID")), Trim(dr(intLoop).Item("RMaterialID")))
                If intLoop > 0 Then str &= "|"
                str &= Val(dr(intLoop).Item("recEnable")) & "~"  'IsSelected Index--0
                str &= Trim(dr(intLoop).Item("pRowID")) & "~" 'pRowID ID--1
                str &= Trim(dr(intLoop).Item("POMRPCSID")) & "~" 'POMRPCSID Index--2
                str &= Trim(dr(intLoop).Item("RMaterialID")) & "~" 'RMaterialID Index--3
                str &= FrontObject.FixJSText(Trim(dr(intLoop).Item("RMat_No"))) & "~" 'RMat_No Index--4
                str &= FrontObject.FixJSText(Trim(dr(intLoop).Item("RMat_Descr"))) & "~" 'RMat_Descr Index--5
                str &= Trim(dr(intLoop).Item("RMat_CatID")) & "~" 'RMat_CatID Index--6

                str &= Trim(dr(intLoop).Item("CUnitID")) & "~" 'RMat_CatID Index--7
                str &= Trim(dr(intLoop).Item("CUnitDs")) & "~" 'RMat_CatID Index--8
                str &= Trim(dr(intLoop).Item("PUnitID")) & "~" 'RMat_CatID Index--9
                str &= Trim(dr(intLoop).Item("PUnitDs")) & "~" 'RMat_CatID Index--10

                str &= Val(dr(intLoop).Item("IsColor")) & "~" 'IsColor Index--11
                str &= Val(dr(intLoop).Item("IsSize")) & "~" 'IsSize Index--12

                str &= Trim(dr(intLoop).Item("ColorID")) & "~" 'ColorID Index--13
                str &= FrontObject.FixJSText(Trim(dr(intLoop).Item("ColorDS"))) & "~" 'ColorDS Index--14
                str &= Trim(dr(intLoop).Item("Width")) & "~" 'Width Index--15

                str &= Val(dr(intLoop).Item("QtyCalType")) & "~" 'QtyCalType Index--16
                str &= Val(dr(intLoop).Item("QtyCal")) & "~" 'QtyCal Index--17
                str &= Val(dr(intLoop).Item("Qty")) & "~" 'TQty Index--18
                str &= Val(dr(intLoop).Item("ReqTotalQty")) & "~" 'TQty Index--19
                str &= Val(dr(intLoop).Item("Rate")) & "~" 'Rate Index--20
                str &= Val(dr(intLoop).Item("TotalAmount")) & "~" 'TotalAmount Index--21
                str &= Val(dr(intLoop).Item("IsVPO")) & "~" 'IsVPO--22
                str &= Trim(sProcess) 'TPRocess List Index--23
            Next

            Return str
        End Function

        Protected Function GetRMProcessString(ByVal CSTYPE As String, ByVal POMRPCSID As String, ByVal CS_MatID As String) As String
            Dim str As String : str = ""
            Dim dr() As DataRow
            Dim sRow_ID As String
            If IsNothing(dt_RawMatProcess) Then Return str
            If dt_RawMatProcess.Rows.Count < 1 Then Return str

            If strPoMRPHdrID <> "" Then
                dr = dt_RawMatProcess.Select(" CSTYPE ='" & CSTYPE & "' And POMRPRMID='" & POMRPCSID & "' ")
            Else
                dr = dt_RawMatProcess.Select(" CSTYPE ='" & CSTYPE & "' And POMRPCSID='" & POMRPCSID & "' ")
                'dr = dt_RawMatProcess.Select(" CSTYPE ='" & CSTYPE & "' And MRPCS_ID='N' And MaterialID='" & CS_MatID & "' ")
            End If


            If dr.Length < 1 Then Return str
            For intLoop = 0 To dr.Length - 1
                sRow_ID = Trim(dr(intLoop).Item("Row_ID"))
                If sRow_ID = "" Or sRow_ID.Length < 10 Then Continue For
                If intLoop > 0 Then str &= "!"
                str &= Trim(dr(intLoop).Item("ProcessID")) & "^"  'ProcessID Index--0
                str &= FrontObject.FixJSText(Trim(dr(intLoop).Item("ProcessDescr"))) & "^" 'ProcessDescr Index--1
                str &= FrontObject.FixJSText(Trim(dr(intLoop).Item("AddOnInfo"))) & "^" 'Addon Index--2
                str &= Format(dr(intLoop).Item("Rate"), "0.000") & "^" 'Rate Index--3
                str &= Format(dr(intLoop).Item("WastePage"), "0.000") & "^" 'WastePage Index--4
                str &= Format(dr(intLoop).Item("IsSelected"), "0") & "^" 'IsSelected Index--5
                str &= Trim(dr(intLoop).Item("Processor")) & "^" 'Processor Index--6
                str &= FrontObject.FixJSText(Trim(dr(intLoop).Item("ProcessorName"))) & "^" 'ProcessorName Index--7
                str &= Val(dr(intLoop).Item("TotalValue")) & "^" 'Processor Index--8
                str &= Trim(dr(intLoop).Item("Row_ID")) 'pRowID Table--9
            Next
            Return str
        End Function

        Protected Function BuildClientSideScript_MRPCostSheet() As String
            If Trim(strpRowID) = "" Then Return ""
            Dim strSomeScript, strSearchon As String

            strSomeScript = "  "

            '' ---- Bind Material Type Listing------------------------------------
            If dt_MaterialType.Rows.Count > 0 Then
                For T = 0 To dt_MaterialType.Rows.Count - 1
                    Dim MatTypeID, MatTypeName As String
                    MatTypeID = Trim(dt_MaterialType.Rows(T)("MainID"))
                    MatTypeName = Trim(dt_MaterialType.Rows(T)("MainDescr"))
                    strSomeScript &= BuildClientSideScript_MRPCostSheet_Component("MRPCostsheetMaterial", 1, MatTypeID) & vbNewLine
                Next
            End If
            '' ---- Bind Material Type Listing------------------------------------

            'Bind Production Part
            strSomeScript &= BuildClientSideScript_MRPCostSheet_Component("MRPCostsheetProduction", 2) & vbNewLine
            'Bind Production Part
            '' ----------------------------------------------------------------------

            'MRP CostSheet Save
            strSomeScript &= "function MRPCostSheet_Save() {" & vbNewLine
            If dt_MaterialType.Rows.Count > 0 Then
                For T = 0 To dt_MaterialType.Rows.Count - 1
                    Dim MatTypeID, MatTypeName As String
                    MatTypeID = Trim(dt_MaterialType.Rows(T)("MainID"))
                    MatTypeName = Trim(dt_MaterialType.Rows(T)("MainDescr"))
                    strSomeScript &= "   if(!MRPCSMaterial_Save('" & MatTypeID & "')) return false; " & vbNewLine
                    'strSomeScript &= "   if(_gsSomeError > 0) return false;" & vbNewLine & vbNewLine
                Next
            End If
            strSomeScript &= "   if(!MRPCostsheetProduction_Save()) return false; " & vbNewLine
            strSomeScript &= "   if(!InputMaterail_Save()) return false;" & vbNewLine
            strSomeScript &= "   if(!OutPutMaterial_Save()) return false;" & vbNewLine
            strSomeScript &= "   if(!OverHead_Save()) return false;" & vbNewLine
            strSomeScript &= "   return true;" & vbNewLine
            strSomeScript &= "}" & vbNewLine
            'MRP CostSheet Save



            '' -----------------------------------------------------------------------
            strSearchon = "'" & dtContextInfo.Rows(0)("ItemID") & "' And ReturnValues <> '" & strPOItemRowID & "'"
            strSomeScript &= "function CopySheet(jGenID) {" & vbNewLine
            strSomeScript &= "if(!ConfirmMessage('Are you sure to copy style costsheet ? ')) return;" & vbNewLine

            strSomeScript &= "switch (jGenID) { " & vbNewLine
            strSomeScript &= "case 0 : " & vbNewLine   '' Material Master
            strSomeScript &= "   javascript:SetValueByID(" & Chr(34) & "hdCopyMRPFrom" & "" & Chr(34) & "," & Chr(34) & Chr(34) & ",1); " & vbNewLine
            strSomeScript &= "   javascript:AddFromItem(" & Chr(34) & Trim(dtContextInfo.Rows(0).Item("ItemID")) & "|" & Chr(34) & "); " & vbNewLine
            strSomeScript &= "   break;" & vbNewLine

            strSomeScript &= "case 1 : " & vbNewLine   '' Material Master
            strSomeScript &= "   javascript:SetValueByID(" & Chr(34) & "hdCopyMRPFrom" & "" & Chr(34) & "," & Chr(34) & Chr(34) & ",1); " & vbNewLine
            strSomeScript &= "   javascript:jsCallMasterForm(" & Chr(34) & "POADDENTRY" & Chr(34) & "," & Chr(34) & Trim(strpRowID) & Chr(34) & "," & _
                           Chr(34) & Trim(dtContextInfo.Rows(0).Item("CustomerID")) & Chr(34) & "," & Chr(34) & Trim(dtContextInfo.Rows(0).Item("VendorID")) & Chr(34) & "," & Chr(34) & intMode + 1 & Chr(34) & "," & _
                           Chr(34) & Trim(strOptionID) & Chr(34) & "," & Chr(34) & Chr(34) & "); " & vbNewLine
            strSomeScript &= "   break;" & vbNewLine

            strSomeScript &= "case 2 : " & vbNewLine   '' From Sample Item
            strSomeScript &= "   javascript:SetValueByID(" & Chr(34) & "hdCopyMRPFrom" & Chr(34) & "," & Chr(34) & Chr(34) & ",2); " & vbNewLine
            strSomeScript &= "   javascript:jsCallMasterForm(" & Chr(34) & "SRADDENTRY" & Chr(34) & "," & Chr(34) & Trim(strpRowID) & Chr(34) & "," & _
                           Chr(34) & Trim(dtContextInfo.Rows(0).Item("CustomerID")) & Chr(34) & "," & Chr(34) & Trim(dtContextInfo.Rows(0).Item("VendorID")) & Chr(34) & "," & Chr(34) & intMode & Chr(34) & "," & _
                           Chr(34) & Trim(strOptionID) & Chr(34) & "," & Chr(34) & "ItemID=" & dtContextInfo.Rows(0)("ItemID") & "&IdField=hdSetSampleIDs&TextField=hdSetSample&TextAlso=T&FieldIndex=-1" & _
                           Chr(34) & ") " & vbNewLine
            strSomeScript &= "   break;" & vbNewLine
            strSomeScript &= "case 3 : " & vbNewLine   '' From PO Item
            strSomeScript &= "   javascript:SetValueByID(" & Chr(34) & "hdCopyMRPFrom" & "" & Chr(34) & "," & Chr(34) & Chr(34) & ",3); " & vbNewLine
            strSomeScript &= "   javascript:jsOpenHelp(" & Chr(34) & "1004" & Chr(34) & ",'hdSetSample','hdSetSampleIDs','btnPOHelp'," & Chr(34) & "ItemID=" & strSearchon & Chr(34) & ") " & vbNewLine
            strSomeScript &= "   break;" & vbNewLine

            '    default :
            '	            window.open('<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx"%>?GenID='+jGenID+"&MainID="+jMainID+"&pRowID=&GenTypeID=05&OptionID=301085000","listCountry","toolbars=no, scrollbars, status=no, width=560, height=400");
            strSomeScript &= "   }" & vbNewLine
            strSomeScript &= "	return; " & vbNewLine
            strSomeScript &= "} " & vbNewLine

            '' ---- Calculate Sample Cost --------------------------------------------
            strSomeScript &= " function CalcMRPCSCost(sCSType) {" & vbNewLine
            strSomeScript &= "   var dblT=0,Cost1=0,Cost2=0;" & vbNewLine


            strSomeScript &= "   SetValueByID('txtCSCost'+ sCSType,'',getNumeric(GetValueByID('txtCSCost'+ sCSType)));" & vbNewLine
            strSomeScript &= "   Cost2 = getNumeric(GetValueByID('txtCSCost2'));" & vbNewLine


            If dt_MaterialType.Rows.Count > 0 Then
                For T = 0 To dt_MaterialType.Rows.Count - 1
                    Dim MatTypeID As String
                    MatTypeID = Trim(dt_MaterialType.Rows(T)("MainID"))
                    strSomeScript &= "  Cost1 += getNumeric(GetValueByID('txtCSCost_'+ '" & MatTypeID & "')); " & vbNewLine
                Next
            End If
            ' strSomeScript &= "  }  " & vbNewLine




            strSomeScript &= "  dblT=getNumeric(Cost1)+getNumeric(Cost2); " & vbNewLine

            strSomeScript &= "  if(GetObjectByID('txtTotalMRPCost')!= null){SetValueByID('txtTotalMRPCost','',dblT);" & vbNewLine
            strSomeScript &= " CalcStyleCSCost(8); " & vbNewLine
            strSomeScript &= " CalcStyleCSCost(9); " & vbNewLine
            strSomeScript &= " CalculateProfitability();" & vbNewLine
            strSomeScript &= " } " & vbNewLine
            strSomeScript &= "} " & vbNewLine
            '' ----------------------------------------------------------------------

            '' ---- Calculate MRP Cost --------------------------------------------
            'strSomeScript &= "CalcMRPCSCost(1);" & vbNewLine
            'strSomeScript &= "CalcMRPCSCost(2);" & vbNewLine
            Return strSomeScript
        End Function

        Protected Function BuildClientSideScript_MRPCostSheet_Component(ByVal strCSID As String, ByVal intCSType As Int16, Optional ByVal ViaAjax As Boolean = False) As String
            Dim intCSLoop, iTotalProcess As Integer
            Dim sScript_CS, sProcess As String
            Dim drCS() As DataRow
            sScript_CS = ""

            If Not ViaAjax Then
                If Trim(strpRowID) = "" Then Return ""
                sScript_CS = " // -------- " & strCSID & " --------------------------------" & vbNewLine
                '' ---------- Initialize Grid ------------------------------------------------------------------
                Page.ClientScript.RegisterClientScriptInclude(strCSID & "JS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/MRP/Scripts/" & strCSID & ".js")


                sScript_CS &= strCSID & "_setVars(" & IIf(blnReadOnly, 2, 0) & "," & CommonFxn.User.ScreenType & "," _
                    & "" & Format(intCSType, "0") & "," & Format(IsBOMColorSizeApplicability, "0") & "," & Chr(34) & Trim(strOptionID) & Chr(34) & ", " & intPackCalculation & ");" & vbNewLine
                '' ---------------------------------------------------------------------------------------------
            End If

            '' ---------- Display Rows ---------------------------------------------------------------------
            drCS = dtCostsheet.Select("ComponentType = " & intCSType & " ", "ItemTypeID, SeqNo")
            For intCSLoop = 0 To drCS.Length - 1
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
                    & "'" & Trim(drCS(intCSLoop).Item("VendorID")) & "'," _
                    & "'" & Trim(drCS(intCSLoop).Item("VendorName")) & "'," _
                    & IIf(ViaAjax, "1", "0") & "" _
                    & "); " & vbNewLine

                If (intCSType = 1) Then
                    sProcess = LoadMaterialProcessList(Trim(drCS(intCSLoop).Item("ComponentID")), intCSLoop + 1, iTotalProcess, Trim(drCS(intCSLoop).Item("CSID")))
                    sScript_CS &= "MaterialProcess_setVars(" & intCSLoop + 1 & "," & iTotalProcess & ");" & vbNewLine
                    sScript_CS &= sProcess & vbNewLine
                End If

            Next
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Add / Update Base Material -------------------------------------------------------
            If intCSType < 2 Then sScript_CS &= "MRPCostsheetMaterial_UpdateMRPCostsheetMaterial();" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Set Index ------------------------------------------------------------------------
            sScript_CS &= strCSID & "_SetIndex(" & strCSID & "_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------
            sScript_CS &= "// ---------------------------------------------------------" & vbNewLine

            Return sScript_CS
        End Function

        Protected Function BuildClientSideScript_MRPCostSheet_Component(ByVal strCSID As String, ByVal intCSType As Int16, ByVal sMatTypeID As String, Optional ByVal ViaAjax As Boolean = False) As String
            Dim intCSLoop As Integer
            Dim sScript_CS, sRawMaterial As String
            Dim drCS() As DataRow
            sScript_CS = ""

            If Not ViaAjax Then
                If Trim(strpRowID) = "" Then Return ""
                sScript_CS = "// -------- " & strCSID & " --------------------------------" & vbNewLine
                '' ---------- Initialize Grid ------------------------------------------------------------------
                'Page.ClientScript.RegisterClientScriptInclude(strCSID & "JS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/MRP/Scripts/" & strCSID & ".js")


                sScript_CS &= "MRPCSMAT_setVars('" & sMatTypeID & "'," & IIf(blnReadOnly, 2, 0) & "," & CommonFxn.User.ScreenType & "," _
                    & "" & Format(intCSType, "0") & "," & Format(IsBOMColorSizeApplicability, "0") & "," & Chr(34) & Trim(strOptionID) & Chr(34) & ", " & intPackCalculation & ");" & vbNewLine
                '' ---------------------------------------------------------------------------------------------

                If blnAddMRPMode Then Return ""
            End If

            '' ---------- Display Rows ---------------------------------------------------------------------
            drCS = dtCostsheet.Select("ComponentType = " & intCSType & IIf(Not ViaAjax, " And CSTYPE='" & sMatTypeID & "' ", " "), "ItemTypeID, SeqNo")
            For intCSLoop = 0 To drCS.Length - 1
                sRawMaterial = ""
                If intMode > 0 Then If Trim(drCS(intCSLoop).Item("CSRowID")).Length < 10 Then Continue For

                If (intCSType = 1) Then
                    sRawMaterial = GetRMString(Trim(drCS(intCSLoop).Item("CSTYPE")), Trim(drCS(intCSLoop).Item("CSID")), Trim(drCS(intCSLoop).Item("ComponentID")))
                End If


                sScript_CS &= "MRPCSMaterial_addItem('" & Trim(drCS(intCSLoop).Item("CSTYPE")) & "','" & Trim(drCS(intCSLoop).Item("CSRowID")) & "'," _
                    & "" & Format(drCS(intCSLoop).Item("SeqNo"), "0") & "," _
                    & "'" & Format(drCS(intCSLoop).Item("Rate"), "0.00") & "'," _
                    & "'" & Format(drCS(intCSLoop).Item("BaseConsumption"), "0.0000") & "'," _
                    & "'" & Format(drCS(intCSLoop).Item("WastePage"), "0.00") & "'," _
                    & "'" & Format(drCS(intCSLoop).Item("Consumption"), "0.0000") & "'," _
                    & "'" & Format(drCS(intCSLoop).Item("ComponentValue"), "0.00") & "'," _
                    & "" & Format(drCS(intCSLoop).Item("ComponentValueModified"), "0") & "," _
                    & "" & Format(drCS(intCSLoop).Item("ComponentFormula"), "0") & "," _
                    & "'" & Trim(drCS(intCSLoop).Item("ComponentID")) & "'," _
                    & "'" & FrontObject.FixJSText((Trim(drCS(intCSLoop).Item("ComponentDescr")))) & "'," _
                    & "'" & Format(drCS(intCSLoop).Item("ItemTypeID"), "00") & "'," _
                    & "'" & FrontObject.removeZeros(drCS(intCSLoop).Item("ItemNo")) & "'," _
                    & "'" & Trim(drCS(intCSLoop).Item("CategoryID")) & "'," _
                    & "'" & FrontObject.FixJSText((Trim(drCS(intCSLoop).Item("CategoryDs")))) & "'," _
                    & "" & Format(drCS(intCSLoop).Item("IsColor"), "0") & "," _
                    & "" & Format(drCS(intCSLoop).Item("IsSize"), "0") & "," _
                    & "'" & Trim(drCS(intCSLoop).Item("ColorID")) & "'," _
                    & "'" & FrontObject.FixJSText((Trim(drCS(intCSLoop).Item("ColorDs")))) & "'," _
                    & "'" & Val(drCS(intCSLoop).Item("MaterialWidth")) & "'," _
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
                    & "'" & Trim(drCS(intCSLoop).Item("VendorID")) & "'," _
                    & "'" & Trim(drCS(intCSLoop).Item("VendorName")) & "'," _
                    & "'" & Trim(drCS(intCSLoop).Item("RMaterialID")) & "'," _
                    & "'" & Trim(drCS(intCSLoop).Item("RMaterialDescr")) & "'," _
                    & "" & Val(Format(drCS(intCSLoop).Item("Buy"), "0")) & "," _
                    & "" & Val(Format(drCS(intCSLoop).Item("PackingMatCalType"), "0")) & "," _
                    & "" & Val(Format(drCS(intCSLoop).Item("PackingMatCalValue"), "0")) & "," _
                    & "" & Val(Format(drCS(intCSLoop).Item("TotalRMaterialQty"), "0")) & "," _
                    & "" & Val(Format(drCS(intCSLoop).Item("ItemOQty"), "0")) & "," _
                    & "" & Val(drCS(intCSLoop).Item("TotalConsumptionQty")) & "," _
                    & "" & Val(drCS(intCSLoop).Item("IsVPO")) & "," _
                    & "'" & sRawMaterial & "'" & IIf(ViaAjax, ",1", "") _
                    & ");" & vbNewLine

                'TotalConsumptionQty

            Next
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

        Protected Function BuildClientSideScript_OverHead() As String
            If Trim(strpRowID) = "" Or Not blnViewCostsheet Or IsSet <> 0 Then Return ""
            Dim strSomeScript As String
            strSomeScript = ""

            '' ---- Display Component List ------------------------------------------

            strSomeScript &= BuildClientSideScript_MRPCostSheet_Component("VendorsOverhead", 8) & vbNewLine
            strSomeScript &= BuildClientSideScript_MRPCostSheet_Component("ExportsOverhead", 9) & vbNewLine
            '' ----------------------------------------------------------------------

            '' ---- Save Style Cost -------------------------------------------------
            strSomeScript &= "   function OverHead_Save() {" & vbNewLine
            strSomeScript &= "   var strCS = '';" & vbNewLine


            strSomeScript &= "   strCS1 = VendorsOverhead_Save();" & vbNewLine
            strSomeScript &= "   if(!IsBlank(strCS1)) strCS += ((strCS=='') ? '' : '~') + strCS1; " & vbNewLine & vbNewLine
            strSomeScript &= "   strCS1 = ExportsOverhead_Save();" & vbNewLine
            strSomeScript &= "   if(!IsBlank(strCS1)) strCS += ((strCS=='') ? '' : '~') + strCS1; " & vbNewLine & vbNewLine
            strSomeScript &= "   SetValueByID('hdOverHead_Save','',strCS); " & vbNewLine
            strSomeScript &= "   return true;" & vbNewLine
            strSomeScript &= "}" & vbNewLine
            '' ----------------------------------------------------------------------

            ' ---- Calculate Style Cost --------------------------------------------
            strSomeScript &= "function CalcStyleCSCost(sCSType) {" & vbNewLine
            strSomeScript &= "   var dblT=0;" & vbNewLine
            strSomeScript &= "   SetValueByID('txtCSCost'+ sCSType,'',getNumeric(GetValueByID('txtCSCost'+ sCSType)));" & vbNewLine
            strSomeScript &= "   dblT += getNumeric(GetValueByID('txtCSCost_11'));" & vbNewLine
            strSomeScript &= "   dblT += getNumeric(GetValueByID('txtCSCost_71'));" & vbNewLine
            strSomeScript &= "   dblT += getNumeric(GetValueByID('txtCSCost_02'));" & vbNewLine
            strSomeScript &= "   dblT += getNumeric(GetValueByID('txtCSCost_12'));" & vbNewLine
            strSomeScript &= "   dblT += getNumeric(GetValueByID('txtCSCost2'));" & vbNewLine
            strSomeScript &= "   SetValueByID('txtCSDirectCostPerUnit','',dblT);" & vbNewLine
            strSomeScript &= "   VendorsOverhead_CalcOverheadsComponentValue(0, 8, -1);" & vbNewLine
            strSomeScript &= "}" & vbNewLine

            ''strSomeScript &= "function CalcStyleCSCost_Freight(sCSType) {"

            ''If blnFreight Then
            ''    strSomeScript &= "   var TAmount=0,Amt=0; " & vbNewLine
            ''    strSomeScript &= "   var CSCostPerUnit=getNumeric(GetValueByID('txtCSCostPerUnit')) ;" & vbNewLine
            ''    strSomeScript &= "   var CSCost9=getNumeric(GetValueByID('txtCSCost9')) ;" & vbNewLine
            ''    strSomeScript &= "   var OCBM=getNumeric(GetValueByID('txtOCBM')) ;" & vbNewLine
            ''    strSomeScript &= "   var OQty=getNumeric(GetValueByID('txtOQty')) ;" & vbNewLine
            ''    strSomeScript &= "   var FreightAmt=getNumeric(GetValueByID('txtFreight')) ;" & vbNewLine
            ''    strSomeScript &= "   var CSPricePerUnit=getNumeric(GetValueByID('txtCSPricePerUnit')) ;" & vbNewLine
            ''    strSomeScript &= "   if(getNumeric(OQty)>0) {  TAmount=((getNumeric(OCBM)*getNumeric(FreightAmt))/OQty); }" & vbNewLine
            ''    strSomeScript &= "   SetValueByID('txtCSFreight','',TAmount);" & vbNewLine
            ''    strSomeScript &= "   SetValueByID('txtCSPricePerUnit','',getNumeric(CSCostPerUnit)+getNumeric(CSCost9)+getNumeric(TAmount));" & vbNewLine
            ''End If

            'strSomeScript &= "}" & vbNewLine
            ' '' ----------------------------------------------------------------------

            'strSomeScript &= "CalcStyleCSCost(8);" & vbNewLine
            'strSomeScript &= "CalcStyleCSCost(9);" & vbNewLine

            Return strSomeScript
        End Function

        Protected Function BuildClientSideScript_StyleCostSheet_OverHead(ByVal strCSID As String, ByVal intCSType As Int16) As String
            If Trim(strpRowID) = "" Or Not blnViewCostsheet Or IsSet <> 0 Then Return ""
            Dim intCSLoop As Integer
            Dim sScript_CS As String
            Dim drCS() As DataRow

            sScript_CS = "// -------- " & strCSID & " --------------------------------" & vbNewLine
            '' ---------- Initialize Grid ------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude(strCSID & "JS", "Scripts/" & strCSID & ".js")
            sScript_CS &= strCSID & "_setVars(" & IIf(blnEditCostsheet, 2, 0) & "," & CommonFxn.User.ScreenType & "," _
                & "" & Format(intCSType, "0") & "," & Format(IsBOMColorSizeApplicability, "0") & "," & Chr(34) & Trim(strOptionID) & Chr(34) & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            ' '' ---------- Display Rows ---------------------------------------------------------------------
            drCS = dtCostsheet.Select("ComponentType = " & intCSType & "", "ItemTypeID, SeqNo")
            For intCSLoop = 0 To drCS.Length - 1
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
                    & "'" & Format(drCS(intCSLoop).Item("Weight"), "0.000") & "'" _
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
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.MRPTranx,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")

            Page.ClientScript.RegisterClientScriptInclude("BoxOver_JS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            Page.ClientScript.RegisterClientScriptInclude("MaterialProcess_JS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/MRP/Scripts/MRPMaterialProcess.js")


            Page.ClientScript.RegisterClientScriptInclude("MRPCostsheetMaterialJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/MRP/Scripts/MRPCostsheetMaterial.js")


            Page.ClientScript.RegisterClientScriptInclude("MRPExportsOverheadjs", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/MRP/Scripts/MRPExportsOverhead.js")


            Page.ClientScript.RegisterClientScriptInclude("MRPVendorsOverheadjs", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/MRP/Scripts/MRPVendorsOverhead.js")

            'Generate Supplier PO-----------------------> By Deepak 29Nov 2014
            Page.ClientScript.RegisterClientScriptInclude("GenerateVPO", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/MRP/Scripts/GenerateVPO.js")

            ' Send MRP Verifiction mail --------- By Mohit on 24 Mar 2015
            If blnSendMail AndAlso iMRPStatus = 75 Then
                Page.ClientScript.RegisterClientScriptInclude("MRPVerificationIntimation", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/MRP/Scripts/MRPVerificationIntimation.js")
            End If

            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('MRPTranx', MRPTranx, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------

            '----------Global Variable Intialization for C1 Wondow Object -----------By Deepak 01Dec 2014
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '----------Global Variable Intialization for C1 Wondow Object -----------By Deepak 01Dec 2014

            sbScript.Append(FrontObject.JSComboArrayX(FrontObject.GetGenMstDataTable("050"), "Unit", False) & vbNewLine)

            '--------- Tab View Related Functions ----------------------------------            
            sbScript.Append("var isTabView = " & IIf(IsTabView = 1, "true", "false") & ";" & vbNewLine)

            sbScript.Append("SaveClassicViewSetting();" & vbNewLine)

            sbScript.Append(" HideAllTabs(); " & vbNewLine)
            If IsTabView Then sbScript.Append(" ResetTabs(GetValueByID('hdSelectedTab'));" & vbNewLine)
            '-----------------------------------------------------------------------


            '--------------------------------------MaterialHelp--------------------
            sbScript.Append(" //====== Selected Material Help ===========================================" & vbNewLine)
            sbScript.Append(" function OpenMaterialSelectedHelp(MaterialDsc,MaterialID) {" & vbNewLine)
            sbScript.Append("   var jSearchOn='', jCompanyID='', jVendorID='';" & vbNewLine)
            sbScript.Append("   jSearchOn = " & Chr(34) & " pRowId IN (" & strMaterialsID & ")" & Chr(34) & ";" & vbNewLine)
            sbScript.Append("   jsOpenHelp('1003', 'MaterialDsc', 'MaterialID','', jSearchOn)" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)
            sbScript.Append("//========================================================================" & vbNewLine)
            sbScript.Append("SetValueByID('hdOldInputMaterialIDs', '', '" + strMaterialsID + "');" & vbNewLine)
            sbScript.Append(" SetValueByID('hdOldInputMaterialDsc', '', '" + strMaterialsDsc + "');" & vbNewLine)

            sbScript.Append("//====== Save Details ====================================================" & vbNewLine & vbNewLine)
            sbScript.Append("function CallSubmit() {" & vbNewLine)
            sbScript.Append("   if(!InputMaterail_Save()) return false;" & vbNewLine)
            sbScript.Append("   if(!OutPutMaterial_Save()) return false;" & vbNewLine)
            sbScript.Append("   if(!OverHead_Save()) return false;" & vbNewLine)
            sbScript.Append("   return true;" & vbNewLine)
            sbScript.Append("} " & vbNewLine)




            ''---- Sample Costsheet ------------------------------------------------
            sbScript.Append(" Common_SetVar('" & sMaterialTypeString & "');" & vbNewLine)
            sbScript.Append(BuildClientSideScript_MRPCostSheet())

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))

            sbScript.Append(BuildClientSideScript_InputMaterial())
            sbScript.Append(BuildClientSideScript_OutputMaterial())

            sbScript.Append(BuildClientSideScript_Profitability)

            '=====================================Added By Vinay ===============================
            sbScript.Append(BuildClientSideScript_OverHead())
            '===================================================================================

            sbScript.Append(" function pload()" & vbNewLine)
            sbScript.Append("{" & vbNewLine)
            sbScript.Append("InitJS('MRPTranx', MRPTranx, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            If blnRefresh Then
                sbScript.Append("var oObj, oForm = GetParentObjectByID('Form1');" & vbNewLine)
                sbScript.Append("if(oForm != null) {" & vbNewLine)
                sbScript.Append("   oObj = GetParentObjectByID('btnSubmit');" & vbNewLine)
                sbScript.Append("   if(oObj != null) { oObj.click(); }" & vbNewLine)
                sbScript.Append("   oObj = GetParentObjectByID('btnRefresh');" & vbNewLine)
                sbScript.Append("   if(oObj != null) { oObj.click(); }" & vbNewLine)
                sbScript.Append("}" & vbNewLine)
            End If
            If blnAfterDelete Then
                sbScript.Append(" window.close(); " & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------


            sbScript.Append(" CalcStyleCSCost(8); " & vbNewLine)
            sbScript.Append(" CalcStyleCSCost(9); " & vbNewLine)
            sbScript.Append(" CalcMRPCSCost(2); " & vbNewLine)
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
        Protected Function BuildClientSideScript_InputMaterial(Optional ByVal ViaAjax As Boolean = False) As String
            Dim iLoop, i As Integer
            Dim strSomeScript As String
            Dim temdtInputMaterial As DataTable

            strSomeScript = ""
            If Not ViaAjax Then
                '' ---------- Initiate JS ----------------------------------------------------------------------
                Page.ClientScript.RegisterClientScriptInclude("InputMaterial", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/MRP/scripts/InputMaterialHelpSelected.js")
                strSomeScript &= "InputMaterial_setVars(1, " & CommonFxn.User.ScreenType & "," & Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) & ");" & vbNewLine
                '' ---------------------------------------------------------------------------------------------
            End If
            Dim costsheet As DataTable

            Dim dvcost As DataView = dtCostsheet.DefaultView
            dvcost.RowFilter = "ComponentType='2'"
            costsheet = dvcost.ToTable
            For i = 0 To costsheet.Rows.Count - 1
                ' --- Put Data --------------------------------------------------------------------------------- 
                If IsNothing(dtInputMaterial) Then Return ""
                Dim dv As DataView = dtInputMaterial.DefaultView
                dv.RowFilter = "POMRPProcID='" & Trim(costsheet.Rows(i).Item("ComponentID")) & "'"
                temdtInputMaterial = dv.ToTable
                For iLoop = 0 To temdtInputMaterial.Rows.Count - 1
                    If temdtInputMaterial.Rows.Count > 0 Then
                        Dim materialid As String = Trim(temdtInputMaterial.Rows(iLoop).Item("MaterialID")) + "|" + Trim(temdtInputMaterial.Rows(iLoop).Item("numVal1"))
                        strSomeScript &= "InputMaterial_addItem( " _
                        & " '" & materialid & "', " _
                        & " '" & Replace(FrontObject.FixJSText(temdtInputMaterial.Rows(iLoop).Item("MaterialDescr")), "'", "&#39;") & "', " _
                        & " 1,'" & i + 1 & "','" & iLoop + 1 & "', " _
                         & " " & Replace(Trim(temdtInputMaterial.Rows(iLoop).Item("Quantity")), "'", "&#39;") & _
                         IIf(ViaAjax, ",'" & Trim(costsheet.Rows(i).Item("ComponentID")) & "'", "") & _
                         ");" & vbNewLine
                    Else
                        strSomeScript &= "InputMaterial_addItem( " _
                                & " '', " _
                                & " '', " _
                                & " 1,'','',0);" & vbNewLine
                    End If

                Next
            Next

            ' ----------------------------------------------------------------------------------------------

            '' ------- Set Index ---------------------------------------------------------------------------
            strSomeScript &= "InputMaterial_SetIndex(InputMaterial_Heading_Rows);" & vbNewLine
            ' ----------------------------------------------------------------------------------------------
            Return strSomeScript
        End Function
        Protected Function BuildClientSideScript_OutputMaterial(Optional ByVal ViaAjax As Boolean = False) As String
            Dim iLoop, i As Integer
            Dim strSomeScript As String
            Dim temdtOutputMaterial As DataTable
            strSomeScript = ""
            If Not ViaAjax Then
                '' ---------- Initiate JS ----------------------------------------------------------------------
                Page.ClientScript.RegisterClientScriptInclude("OutPutMaterial", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/MRP/scripts/OutPutMaterialHelpSelected.js")
                strSomeScript &= "OutPutMaterial_setVars(1, " & CommonFxn.User.ScreenType & "," & Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) & ");" & vbNewLine
                '' ---------------------------------------------------------------------------------------------
            End If
            Dim costsheet As DataTable

            Dim dvcost As DataView = dtCostsheet.DefaultView
            dvcost.RowFilter = "ComponentType='2'"
            costsheet = dvcost.ToTable
            For i = 0 To costsheet.Rows.Count - 1
                ' --- Put Data --------------------------------------------------------------------------------- 
                If IsNothing(dtOutputMaterial) Then Return ""
                Dim dv As DataView = dtOutputMaterial.DefaultView
                dv.RowFilter = "POMRPProcID='" & Trim(costsheet.Rows(i).Item("ComponentID")) & "'"
                temdtOutputMaterial = dv.ToTable
                For iLoop = 0 To temdtOutputMaterial.Rows.Count - 1
                    If temdtOutputMaterial.Rows.Count > 0 Then
                        strSomeScript &= "OutPutMaterial_addItem( " _
                        & " '" & Trim(temdtOutputMaterial.Rows(iLoop).Item("MaterialID")) & "', " _
                        & " '" & Replace(FrontObject.FixJSText(temdtOutputMaterial.Rows(iLoop).Item("MaterialDescr")), "'", "&#39;") & "', " _
                        & " 1,'" & i + 1 & "'," _
                        & " '" & Replace(Trim(temdtOutputMaterial.Rows(iLoop).Item("Quantity")), "'", "&#39;") & "'," _
                        & " '" & Replace(Trim(temdtOutputMaterial.Rows(iLoop).Item("AddOnInfo")), "'", "&#39;") & "'" _
                        & "" & IIf(ViaAjax, ",'" & Trim(costsheet.Rows(i).Item("ComponentID")) & "'", "") & _
                        ");" & vbNewLine
                    Else
                        strSomeScript &= "OutPutMaterial_addItem( " _
                     & " '', " _
                     & " '', " _
                     & " ,'',0,'');" & vbNewLine
                    End If

                Next
            Next
            ' ----------------------------------------------------------------------------------------------

            '' ------- Set Index ---------------------------------------------------------------------------
            strSomeScript &= "OutPutMaterial_SetIndex(OutPutMaterial_Heading_Rows);" & vbNewLine
            ' ----------------------------------------------------------------------------------------------
            Return strSomeScript
        End Function
        Protected Function BuildClientSideScript_Profitability() As String
            Dim strSomeScript As String

            strSomeScript = " function CalculateProfitability(){" & vbNewLine & _
                            "   checkNumeric(GetObjectByID('txtCurrConv'),1);" & vbNewLine & _
                            "   var itemVal, itemValChanged, MRPVal, profit, profitPU, val1, qty, isLoss,iOverHead=0,iProfitLossPer=0 ; " & vbNewLine & _
                            "   isLoss = false; " & vbNewLine & _
                            "   itemVal = GetValueByID('txtItemVal');" & vbNewLine & _
                            "   MRPVal = GetValueByID('txtCSPricePerUnit');" & vbNewLine & _
                            "   SetValueByID('txtMRPVal','', MRPVal);" & vbNewLine & _
                            "   SetValueByID('txtItemValChanged','', getNumeric(itemVal * getNumeric(GetValueByID('txtCurrConv'))));" & vbNewLine & _
                            "   itemValChanged = GetValueByID('txtItemValChanged');" & vbNewLine & _
                            "   val1 = getNumeric(itemValChanged - MRPVal);" & vbNewLine & _
                            "   if (val1 < 0){" & vbNewLine & _
                            "       isLoss = true;" & vbNewLine & _
                            "       val1 = (val1 * (-1));" & vbNewLine & _
                            "   }" & vbNewLine & _
                            "   SetValueByID('txtProfitLoss','', roundfloat(val1,2)); " & vbNewLine & _
                            " " & vbNewLine & _
                            " if(getNumeric(val1)>0 && getNumeric(itemValChanged)>0) { " & vbNewLine & _
                            " iProfitLossPer=roundfloat(getNumeric(getNumeric(roundfloat(val1,2))/getNumeric(itemValChanged))*100,2); " & vbNewLine & _
                            " } " & vbNewLine & _
                            "  SetValueByID('txtProfitLossPercentage','',iProfitLossPer); " & vbNewLine & _
                            " " & vbNewLine & _
                            "   qty = getNumeric(GetValueByID('txtQty')); " & vbNewLine & _
                            "   val1 = getNumeric(GetValueByID('txtProfitLoss')); " & vbNewLine & _
                            "   SetValueByID('txtProfitLossPerUnit','', roundfloat((val1 / qty),2) );" & vbNewLine & _
                            "   if (isLoss == true){" & vbNewLine & _
                            "       SetAttributeByID('txtProfitLossPerUnit','','color','red');" & vbNewLine & _
                            "       SetAttributeByID('txtProfitLoss','','color','red');" & vbNewLine & _
                            "       SetAttributeByID('txtProfitLossPercentage','','color','red');" & vbNewLine & _
                            "       SetValueByID('tdProfitLossPU','html','&nbsp;Loss per unit');" & vbNewLine & _
                            "       SetValueByID('tdProfitLoss','html','&nbsp;Loss');" & vbNewLine & _
                            "       SetValueByID('tdProfitLossPercentage','html','&nbsp;Loss %');" & vbNewLine & _
                            "   }" & vbNewLine & _
                            "   else{" & vbNewLine & _
                            "       SetAttributeByID('txtProfitLossPerUnit','','color','black');" & vbNewLine & _
                            "       SetAttributeByID('txtProfitLoss','','color','black');" & vbNewLine & _
                            "       SetAttributeByID('txtProfitLossPercentage','','color','black');" & vbNewLine & _
                            "       SetValueByID('tdProfitLossPU','html','&nbsp;Profit per unit');" & vbNewLine & _
                            "       SetValueByID('tdProfitLoss','html','&nbsp;Profit');" & vbNewLine & _
                            "       SetValueByID('tdProfitLossPercentage','html','&nbsp;Profit %');" & vbNewLine & _
                            "   }" & vbNewLine & _
                            "   " & vbNewLine & _
                            "   }" & vbNewLine

            If Not ProfitabiltyHide Then strSomeScript = " function CalculateProfitability(){}"
            Return strSomeScript
        End Function
#End Region

#Region "Old Method"

#Region "Extra Function & Old Function"
        Protected Sub LoadMatProcessList(ByVal POMRPHdrID As String)
            Dim strQry, strProcess As String
            strProcess = ""
            ' -- Load Process List --------------------------------------------- 

            If POMRPHdrID <> "" Then
                strQry = " Select Mat.ItemTypeID As CSTYPE,MProc.pRowID As Row_ID,MProc.RMaterialID,MProc.MaterialID,MProc.POMRPCSID As MRPCS_ID,MProc.MaterialID, MProc.SeqNo, MProc.ProcessID, ISNULL(gmProc.MainDescr,'') As ProcessDescr, MProc.AddOnInfo, MProc.Rate, MProc.WastePage, 1 As IsSelected, 0 As recDirty,isnull(MProc.Processor,'') As Processor,isnull(Asso.DisplayName,'') As ProcessorName,Isnull(TotalQty,0) As TotalQty,Isnull(TotalOutQty,0) As TotalOutQty " & _
                        " From POMRPProcActivity MProc " & _
                        " Join GenMst gmProc On gmProc.pGenRowID = MProc.ProcessID And GenID = '045' And numVal3 = 8 " & _
                        " left join AssoHeader Asso On Asso.pRowID = MProc.Processor " & _
                        "  left join POMRPCostSheet CS On CS.pRowID = MProc.POMRPCSID  " & _
                        " left join vwMaterialMst Mat On Mat.pRowID = CS.MaterialID  " & _
                        " Where  POMRPCSID in ( Select pRowID from POMRPCostSheet Where POMRPHDRID='" & POMRPHdrID & "') Order By MProc.SeqNo"

            Else
                strQry = " Select  Mat.ItemTypeID As CSTYPE,'N' As MRPCS_ID,'' As Row_ID,'' As RMaterialID,MaterialID, SeqNo, ProcessID, ISNULL(gmProc.MainDescr,'') As ProcessDescr,  " & _
                    " Isnull(AddOnInfo,'') As AddOnInfo, Isnull(Rate,0) As Rate, Isnull(WastePage,0) As WastePage,  " & _
                    " 1 As IsSelected, 0 As recDirty,'' as Processor,'' as ProcessorName,0 As TotalQty,0 As TotalOutQty " & _
                    "  From MaterialMstProcessDetail MProc " & _
                    "  Join GenMst gmProc On gmProc.pGenRowID = MProc.ProcessID And GenID = '045' And numVal3 = 8 " & _
                    "  left join vwMaterialMst Mat On Mat.pRowID = MProc.MaterialID " & _
                    "  Where MaterialID IN  " & _
                    "  (Select MaterialID from ItemCostSheet Cs Where ItemID In (select ItemID from POItemDtl where pRowID= '" & strpRowID & "') And cs.ComponentType = 1)  " & _
                    "  Order By SeqNo "
            End If

            ds = CommonFxn.GetData(strQry)
            dt_ProcessList = ds.Tables(0)
        End Sub

        'Get MRP Costsheet
        Private Function GetMRPCostsheet() As Boolean
            Dim drDtl(), drNewRow As DataRow
            Dim arrVal(), arrRowVal() As String
            Dim intCounter1 As Integer
            Dim blnCSDirty As Boolean

            strMaterialIDs = ""

            If Trim(Request("hdMRP_Save")) = "" Then Return False

            arrRowVal = Split(Trim(Request("hdMRP_Save")), "~")
            If IsNothing(arrRowVal) Then Return False

            For intCounter1 = 0 To arrRowVal.Length - 1
                arrVal = Split(arrRowVal(intCounter1), "|")
                If arrVal.Length < 42 Then ReDim Preserve arrVal(41)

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
                    drNewRow.Item("RMaterialID") = Trim(arrVal(38))
                    drNewRow.Item("RMaterialDescr") = Trim(arrVal(39))
                    drNewRow.Item("Buy") = Val(arrVal(37))
                    drNewRow.Item("VendorID") = Trim(arrVal(40))
                    drNewRow.Item("VendorName") = Trim(arrVal(41))
                    drNewRow.Item("recDirty") = 1
                    drNewRow.Item("CSID") = "a"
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
                    drNewRow.Item("RMaterialID") = Trim(arrVal(38))
                    drNewRow.Item("RMaterialDescr") = Trim(arrVal(39))
                    drNewRow.Item("VendorID") = Trim(arrVal(40))
                    drNewRow.Item("VendorName") = Trim(arrVal(41))
                    drNewRow.Item("Buy") = Val(arrVal(37))
                    drNewRow.Item("recDirty") = 1
                    blnCSDirty = True
                End If
                If (Val(arrVal(1)) = 1) Then
                    GetMRPProcessActivity(intCounter1 + 1, Trim(arrVal(8)))
                End If
            Next

            strMaterialValue = Val(Request("txtCSCost1"))
            strProductionValue = Val(Request("txtCSCost2"))
            ' blnCSDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Cost2", Val(Request("txtCSCost2")), blnCSDirty)
            ' blnCSDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Cost8", Val(Request("txtCSCost8")), blnCSDirty)
            ' blnCSDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Cost9", Val(Request("txtCSCost9")), blnCSDirty)

            Return blnCSDirty
        End Function
        ' Get MRP Process Activity
        Private Function GetMRPProcessActivity(ByVal iRow As Integer, ByVal ComponentID As String) As Boolean
            Dim drDtl(), drNewRow As DataRow
            Dim arrVal(), arrRowVal(), hdProcess As String
            Dim intCounter1 As Integer
            Dim blnCSDirty As Boolean
            hdProcess = "hdMaterialProcess_Save_" + Trim(iRow)
            If Trim(Request(hdProcess)) = "" Then Return False

            arrRowVal = Split(Trim(Request(hdProcess)), "~")
            If IsNothing(arrRowVal) Then Return False
            If dtMaterialProcess Is Nothing Then
                dtMaterialProcess = New DataTable()
                dtMaterialProcess.Columns.Add("ComponentID")
                dtMaterialProcess.Columns.Add("ProcessID")
                dtMaterialProcess.Columns.Add("ProcessDescr")
                dtMaterialProcess.Columns.Add("AddonInfo")
                dtMaterialProcess.Columns.Add("Wastage")
                dtMaterialProcess.Columns.Add("SeqNo")
                dtMaterialProcess.Columns.Add("Processor")
                dtMaterialProcess.Columns.Add("ProcessorName")
            End If
            For intCounter1 = 0 To arrRowVal.Length - 1
                arrVal = Split(arrRowVal(intCounter1), "|")
                If arrVal.Length < 8 Then ReDim Preserve arrVal(7)
                If Val(arrVal(5)) > 0 Then
                    dtMaterialProcess.Rows.Add(ComponentID, Trim(arrVal(0)), Trim(arrVal(1)), Trim(arrVal(2)), Trim(arrVal(4)), intCounter1 + 1, Trim(arrVal(6)), Trim(arrVal(7)))
                End If

            Next
            Return True
        End Function
#End Region

#Region "Extra Save Method"
        Private Function SaveMRPHdr(ByVal strMRPRowID As String)
            Dim strQry As String
            Dim blnInputMaterial, blnOutputMaterial As Boolean
            LoadMRPCostsheet()
            If CommonFxn.ExecuteQuery("begin tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Function
            End If
            If Not GetMRPCostsheet() Then Return False
            blnInputMaterial = GetInputMaterialDetail()
            blnOutputMaterial = GetOutputMaterialDetail()
            If (strMRPRowID = "") Then
                strMRPRowID = CommonFxn.GenerateNewID("POMRPHdr")
                strPoMRPHdrID = strMRPRowID
                strQry = "Insert into POMRPHdr (pRowID, LocID, POItemDtlID,ItemQty,OveragePer,OverageQty,Remarks,Status, " & _
                            " recDirty, recEnable, recUser, recDt,recAddUser,recAddDt) " & _
                            " Values ( '" & strMRPRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "','" & strPOItemRowID & "'," & Trim(Request("txtQty")) & "," & Trim(Request("hdOveragePer")) & "," & Trim(Request("hdOverageValue")) & ", '','00',1, 1,'" & CommonFxn.User.ID & "',getdate(),'" & CommonFxn.User.ID & "',getdate() )"
            Else
                strQry = "update POMRPHdr set ItemQty=" & Trim(Request("txtQty")) & ", OveragePer=" & Trim(Request("hdOveragePer")) & ", OverageQty=" & Trim(Request("hdOverageValue")) & " " & _
                           "where pRowID='" & strMRPRowID & "'"
            End If
            dtContextInfo.Rows(0).Item("OveragePer") = Val(Request("hdOveragePer"))
            dtContextInfo.Rows(0).Item("OverageQty") = Val(Request("hdOverageValue"))
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                Exit Function
            End If

            If Not SaveMRPCostsheet(strMRPRowID) Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                Exit Function
            End If

            ' --- Update Sample Info --------------------------------------
            strQry = " Update POMRPHdr set " & _
                " Cost1 = " & strMaterialValue & ", " & _
                " Cost2 = " & strProductionValue & " " & _
                " Cost8 = " & Request("txtCSCost8") & ", " & _
                " Cost9 = " & Request("txtCSCost9") & " " & _
                " Where pRowID = '" & strMRPRowID & "'"
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                Exit Function
            End If
            If strMRPRowID <> "" AndAlso Trim(Request("hdUpdateItem")) = "1" Then
                If Not SaveStyleCostsheet() Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not update Sample Costsheet.")
                    Exit Function
                End If
            End If
            If (intMode = 0) Then
                LoadMRPCostsheet()
            End If
            intMode = 1
            btnSave.Visible = False
            BuildDocMenu()
            blnRefresh = True
            CommonFxn.ExecuteQuery("commit tran")


        End Function
        Private Function SaveMRPProcessDetails(ByVal ComponentID As String, ByVal POMRPCSID As String, ByVal RMaterial As String) As Boolean
            Dim sNewRowID, sNewQry As String
            Dim iRow As Integer
            Dim drProcess() As DataRow
            If dtMaterialProcess Is Nothing Then Return True
            drProcess = dtMaterialProcess.Select("ComponentID='" & Trim(ComponentID) & "'")
            sNewQry = "Delete from POMRPProcActivity where POMRPCSID='" & POMRPCSID & "'"
            CommonFxn.ExecuteQuery(sNewQry)
            For iRow = 0 To drProcess.Length - 1
                sNewRowID = CommonFxn.GenerateNewID("POMRPProcActivity")
                sNewQry = "Insert into POMRPProcActivity(pRowID,LocID,POMRPCSID,MaterialID,RMaterialID,ProcessID,SeqNo,WastePage,Rate,AddOnInfo,Processor, " & _
                    " recDirty, recEnable, recAddUser, recAddDt, recUser, recDt) " & _
                    " Values ( '" & sNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & POMRPCSID & "', '" & ComponentID & "', " & _
                    " '" & Trim(RMaterial) & "', '" & Trim(drProcess(iRow).Item("ProcessID")) & "', '" & Val(drProcess(iRow).Item("SeqNo")) & "', " & _
                    " '" & Trim(drProcess(iRow).Item("Wastage")) & "',0,'" & Trim(drProcess(iRow).Item("AddonInfo")) & "','" & Trim(drProcess(iRow).Item("Processor")) & "', " & _
                    " 1, 1,'" & CommonFxn.User.ID & "', getdate(), '" & CommonFxn.User.ID & "', getdate() ) "
                If CommonFxn.ExecuteQuery(sNewQry) < 0 Then Return False
            Next
            Return True
        End Function
#End Region

#End Region

        Protected Sub btnCancel_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnCancel.Load

        End Sub
    End Class

End Namespace
