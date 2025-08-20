Imports C1.Web.UI.Controls.C1Menu
Namespace BuyerEaseBH

    Partial Class InvoiceEntry
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass

        Public DataSet, ds, dsInvoiceHdrid, dsPOIDWithInvoiceHdrID, dsAgentID, dsAgentCommissiondeducte As DataSet
        Public dtHdr, dtItemDtl, dtPack, dtSize, dtFormType, dtTax, dtFormConfig, dtCommitNow, dtPackPOItemDtl, dtPackAsso, dtInvoiceHdrCount, dtInvoiceHdrWithPO, dtAgentID, dtAgentCommissiondeducte As DataTable
        Public strOptionID, strpRowID, strQry, strInvoiceNoCaption, strAuditLog, strCaptionConfigPrefix, strAnchorString, strPOIDs, strAssiInvID, strProfileFileExtn, strProfileFileType, strInvoiceHdrId, strPOIDWithItemID, strAgentCommissionQry, strAgentFinalCommission As String
        Public intDtFormat, intMode, intPOTypeID, intCloseMe, IsTabView As Integer
        Public remarks As String = ""
        Public blnRefresh, blnShowPackDetails, IsPackingApplicable, IsPackingAgainstStock, blnPackingPending, _
            IsInvoiceCurrencyForex, IsShipTo, IsPOApprovalEnabled, IsPOCommodity, blnSoneModification, blnInspectedQty, blnItemRelation, blnUploadBL, _
            blnGMaxModification, blnPODelayRemarks, blnPOAdvanceApplicable, blnMakeFieldOptional, blnUpdateShippedQty, blnAgentCommission, blnUpdateinvoiceNoTMerch As Boolean

        Public intExShowNoShow As BuyerEaseBH.FrontCommon.FormContentShow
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
            Ajax.Utility.RegisterTypeForAjax(GetType(InvoiceEntry))

            'Put user code to initialize the page here
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
            blnGMaxModification = CommonFxn.GetValidationValue(97) > 0 'Added By Deepak For GMax Qty Wise Price Hide
            strOptionID = Trim(Request("OptionID"))
            strpRowID = Trim(Request("pRowID"))
            strAssiInvID = Trim(Request("AssoInvID"))
            If Trim(Request("hdInvRowID")) <> "" Then strpRowID = Trim(Request("hdInvRowID"))
            If blnRefresh Then strAssiInvID = ""
            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)
            hdnQtyConfirmation.Value = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~71~67"))
            strInvoiceNoCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~71~71"))
            blnSoneModification = Val(CommonFxn.GetValidationValue(24)) > 0
            blnPOAdvanceApplicable = CommonFxn.GetOption("301023000")
            blnPODelayRemarks = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~71~69")) > 0 'Added by Mohit on 8 Sep 2015 for Divine
            blnMakeFieldOptional = CommonFxn.GetValidationValue(102) > 0    'Make Port of loading and Port of discharge, No Of Carton optional for Divine
            blnUpdateShippedQty = CommonFxn.GetValidationValue(110) > 0      'Update PO Shipped Qty For the on Invoide Ready for Divine 
            blnAgentCommission = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~95")) > 0

            If Not LoadDataTables() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            ErrorCode2Msg()

            btnCancel.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to CANCEL the " & strInvoiceNoCaption & " " & Chr(34) & FrontObject.removeZeros(dtHdr.Rows(0).Item("pRowID"), 3) & Chr(34) & "')")
            btnDelete.Attributes.Add("onclick", "return ConfirmInvDelete()")
            cboCurrency.Attributes.Add("onChange", " return setCurrencyID(this);")
            cboShipvia.Attributes.Add("onChange", " return SetShipViaID(this);")
            btnUpdateInvoice.Visible = False
            blnUpdateinvoiceNoTMerch = False
            Me.Title = "Invoice (No. " & Trim(dtHdr.Rows(0).Item("InvNo")) & ") Details"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("INVOICEENTRY")
            If (CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~56") = 1) Then IsTabView = FrontObject.GetTabConfig("INVOICEENTRY")
            BuildDocMenu()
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
            If Trim(strAssiInvID) = "" Then

                Dim strValue As String

                ' ======== Load Header ===============================================================
                strQry = " Select Inv.pRowID, Inv.POType, Inv.InvNo, Inv.InvDt, ISNULL(Inv.FinYearID,'') As FinYearID, " & _
                    " Inv.ChallanSrNo, Inv.ChallanNo, Inv.ChallanDt,inv.ShipmentTerms , ISNULL (inv.ShippingMark,'')As ShippingMark , " & _
                    " Inv.Status, Right(Datepart(yy,Inv.InvDt),2) As InvoiceYear, ISNULL(Zone.Abbrv,'') As Zone, " & _
                    " ISNULL(Inv.LRID, '') as LRID, Inv.GoodRecDt, Inv.DcoumentRecDt, Inv.ETD, Inv.ExFactoryDt, " & _
                    " Inv.CustomerID, ISNULL(Cust.DisplayName,'') as Customer, ISNULL(Cust.ContainerInfo,1) as ContainerInfo, " & _
                    " ISNULL(Cust.ShipmentActual,0) As ShipmentActual, ISNULL(Cust.ICFormat,0) As ICFormat, ISNULL(Cust.ICNumber,0) As ICNumber, " & _
                    " ISNULL(Cust.ICSign1,'') As CustICSign1, ISNULL(Cust.ICSign2,'') As CustICSign2, " & _
                    " ISNULL(Cust.ICDateCaption,'') As CustICDateCaption, ISNULL(Cust.ICInspDateCaption,'') As CustICInspDateCaption, " & _
                    " Inv.VendorID, ISNULL(Ven.DisplayName,'') as Vendor, " & _
                    " ISNULL(Inv.CompanyID,'') As CompanyID, ISNULL(Co.DisplayName,'') as CompanyName, " & _
                    " /* ------ Shipping -------------------------*/ " & _
                    " Inv.IsShipTo, ISNULL(Inv.ShipTo,'') As ShipTo, ISNULL(Inv.BillTo,'') As BillTo, ISNULL(Inv.NotifyPartyID,'') As NotifyPartyID, " & _
                    " ISNULL(Inv.CustomerBankID,'') As CustomerBankID, ISNULL(Inv.VendorBankID,'') As VendorBankID, " & _
                    " ISNULL(Inv.ShipVia,ISNULL(Cust.ShipViaID,'')) As ShipVia, ISNULL(Inv.ShippingBill, 0) As ShippingBill, " & _
                    " ISNULL(Inv.PreCarrigeBy,'') As PreCarrigeBy, ISNULL(Inv.PlaceReceipt,'') As PlaceReceipt, " & _
                    " ISNULL(Inv.PortofLoading,'') As PortofLoading, ISNULL(GenL.MainDescr,'') As PortofLoadingDescr, " & _
                    " ISNULL(Inv.PortofDischarge,'') As PortofDischarge, ISNULL(GenD.MainDescr,'') As PortofDischargeDescr, " & _
                    " ISNULL(Inv.FinalDestinaton,'') As FinalDestinaton, Inv.CommissionDt, ISNULL(Inv.FCRNo,'') as FCRNo, Inv.FCRDate, Inv.EWDate, Inv.ETAD, " & _
                    " ISNULL(Inv.AWBNO, '') As AWBNO, ISNULL(awb.AWBNo,'') As AwbBlNo, awb.AWBDate As AwbBlDate, ISNULL(awb.HAWBNo,'') As hAwbNo, " & _
                    " ISNULL(Vessel.pRowID,'') As VesselID, ISNULL(Vessel.VesselDescr,'') As VesselDescr, " & _
                    " Vessel.ETD As VesselETD, Vessel.ActETD As VesselActETD, " & _
                    " ISNULL(Vessel.ActETD,ISNULL(Vessel.ETD,ISNULL(awb.AWBDate,Inv.ETD))) As ActualShipDate, " & _
                    " ISNULL(Inv.InvVesselDescr, '') As InvVesselDescr, ISNULL(Inv.InvAWBNo,'') As InvAWBNo, Inv.InvAWBDate As InvAWBDate, ISNULL(Inv.InvContainerNo,'') As InvContainerNo, " & _
                    " ISNULL(Inv.NotifyPartyIDs,'') As NotifyPartyIDs, " & _
                    " OtherNotifyPartyDescr = ISNULL(Stuff((Select ', ' + ISNULL(np.DisplayName,'') From AssoAddress np Where np.pRowID in (Select Data From dbo.Split(Inv.NotifyPartyIDs,',')) For XML Path('')),1,1,''),''), " & _
                    " /* ------ Packaging ------------------------*/ " & _
                    " Inv.BoxDimnUnit, Inv.TotalCBM, Inv.TotalNoCarton, Inv.TotalGrossWt, Inv.TotaNetWt, " & _
                    " Inv.CartonSeries, Inv.CartonSeriesPrefix, Inv.CartonSeriesSuffix, " & _
                    " /* ------ Values ---------------------------*/ " & _
                    " ISNULL(Inv.CurrencyID, ISNULL(Cust.CurrencyID,'')) As CurrencyID, Inv.ConRateINR, ISNULL(Inv.PaymentID, '') As PaymentID, " & _
                    " Inv.vFreight, Inv.vInsurance, Inv.vDuty, Inv.vForwarding, Inv.vCommission, Inv.vDiscount, Inv.vOtherDdn, Inv.vHandlingCharges, Inv.vAdditionalCharges, " & _
                    " Inv.vGoodsValue, Inv.vInvoiceValue, Inv.vFOBValue, " & _
                    " " & _
                    " Inv.vFreightINR, Inv.vInsuranceINR, Inv.vDutyINR, Inv.vForwardingINR, Inv.vCommissionINR, Inv.vDiscountINR, Inv.vOtherDdnINR, Inv.vHandlingChargesINR, Inv.vAdditionalChargesINR, " & _
                    " Inv.vGoodsValueINR, Inv.vInvoiceValueINR, Inv.vFOBValueINR, Inv.DBKApplicable, Inv.DBKAmount, 0 As IsDBKCorrect, " & _
                    " " & _
                    " Inv.InvValueForMIS, Inv.InvValueForCommissionNote, " & _
                    " Inv.InvFreight, Inv.InvInsurance, Inv.InvDuty, Inv.InvForwarding, Inv.InvCommission, Inv.InvDiscount, Inv.InvOtherDdn, Inv.InvHandlingCharges, Inv.InvAdditionalCharges, " & _
                    " " & _
                    " Inv.FOBFreight, Inv.FOBInsurance, Inv.FOBDuty, Inv.FOBForwarding, Inv.FOBCommission, Inv.FOBDiscount, Inv.FOBOtherDdn, Inv.FOBHandlingCharges,  Inv.FOBAdditionalCharges, " & _
                    " Inv.TaxType, Inv.WithForm, ISNULL(Inv.FormTypeID,'') As FormTypeID, Inv.TaxAmount, Inv.IsTaxCorrect, " & _
                    " " & _
                    " /* -----------------------------------------*/ " & _
                    " ISNULL(Inv.LCNo,'') As LCNo,Inv.ICInspectionDate, Inv.ICGLDate, Inv.ICSeqNo, Inv.ICSeqNo1, ISNULL(Inv.ICNo,'') As ICNo, ISNULL(Inv.ICText,'') As ICText, " & _
                    " ISNULL(Inv.ICSign1,'') As ICSign1, ISNULL(Inv.ICSign2,'') As ICSign2, " & _
                    " ISNULL(Inv.ICDateCaption,'') As ICDateCaption, ISNULL(Inv.ICInspDateCaption,'') As ICInspDateCaption, " & _
                    " Case GenCurr.Abbrv  When '' Then GenCurr.MainDescr Else GenCurr.Abbrv End As Currency, "

                If CommonFxn.User.ContactType = 1 Then      ' Customer
                    strQry &= " (Case ISNULL(Inv.CustomerID,'') When '" & CommonFxn.User.ContactID & "' Then '05' Else '-1' End) As TeamMode, "
                ElseIf CommonFxn.User.ContactType = 2 Then  ' Vendor
                    strQry &= " (Case ISNULL(Inv.VendorID,'') When '" & CommonFxn.User.ContactID & "' Then '00' Else '-1' End) As TeamMode, "
                Else
                    strQry &= " ISNULL((" & POFxn.GetLRTeamMode("Inv", CommonFxn.User.ID) & "),'-1') As TeamMode, "
                End If

                strQry &= " /* ------ Misc -----------------------------*/ " & _
                    " (Select Count(*) from Enclosures e1 Where e1.ContextType = '66' And e1.ContextID = Inv.pRowID) As EnclCount, " & _
                    " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Inv.recAddDt) recAddDt, " & _
                    " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Inv.recDt) recDt, " & _
                    " ISNULL(um.UserName,'') As recUserName, ISNULL(Addum.UserName,'') As recAddUserName ,0.000 as CBM,0.000 As Weight," & _
                    " ISNULL(Inv.POLogID,'') as POLogStatusID, ISNULL(gdPOLogStatus.MainDescr,'') as POLogStatusDs, 0 as POStatusDirty, " & _
                    " ISNULL(Inv.POLogStatusChangeID,'') as POLogStatusChangeID, ISNULL(gdPOLogChange.MainDescr,'') as POLogStatusChangeDs, Inv.POLogStatusChangeDescr, " & _
                    " POLogStatusReason = (Case When Inv.POLogStatusChangeID is null Then inv.POLogStatusChangeDescr Else ISNULL(gdPOLogChange.MainDescr,'') End), " & _
                    " ClaimAdjusted = Isnull((Select Sum(AdjustNow) From ClaimAdjustDtl Where ClaimAdjustDtl.InvID = Inv.pRowID), 0), " & _
                    " Count=(Select Count(*) From POQAStatusHistory where InspectionID='" & Trim(strpRowID) & "'and Type='22')," & _
                    " isnull(Inv.Remarks,'') Remarks,Isnull(Inv.BLFile,'') as BLFile,'' as AssoInvID, Inv.vPOAdvances, ISNULL(Inv.vPOAdvancesINR,0) As vPOAdvancesINR, " & _
                    " Inv.InvPOAdvances, Inv.FOBPOAdvances, ISNULL(Inv.InvRefNo,'') As InvRefNo " & _
                    " From InvoiceHdr Inv " & _
                    " Left Join AssoHeader Cust On Cust.pRowID = Inv.CustomerID " & _
                    "       Left join AssoAddress CustZ on CustZ.assoid=Cust.pRowID And CustZ.AddrType='01' " & _
                    "       Left join GenMst Zone on CustZ.ZoneID = Zone.pGenRowID " & _
                    " Left Join AssoHeader Ven On Ven.pRowID = Inv.VendorID " & _
                    " Left Join AssoHeader Co On Co.pRowID = Inv.CompanyID " & _
                    " Left Join GenMst GenL On GenL.pGenRowID = Inv.PortofLoading " & _
                    " Left Join GenMst GenD On GenD.pGenRowID = Inv.PortofDischarge " & _
                    " Left Join VesselAWBDtl awb On awb.pRowID = Inv.AWBNo " & _
                    " Left Join VesselHeader vessel On vessel.pRowID = awb.VesselHdrID " & _
                    " Left Join UserMaster um On um.pUserID = Inv.recUser " & _
                    " Left Join UserMaster Addum On Addum.pUserID = Inv.recAddUser " & _
                    " Left Join GenMst gdPOLogStatus On gdPOLogStatus.pGenRowID = Inv.POLogID " & _
                    " Left Join GenMst gdPOLogChange On gdPOLogChange.pGenRowID = Inv.POLogStatusChangeID " & _
                    " Left Join GenMst GenCurr on GenCurr.pGenRowID=ISNULL(Inv.CurrencyID, ISNULL(Cust.CurrencyID,'')) and GenCurr.GenID = '180' And GenCurr.recEnable = 1  " & _
                    " Where Inv.pRowID = '" & strpRowID & "'"

                If CommonFxn.User.ContactType > 0 Then
                    strQry &= " And " & IIf(CommonFxn.User.ContactType = 2, "Inv.VendorID", "Inv.CustomerID") _
                        & " = '" & CommonFxn.User.ContactID & "' "
                    If CommonFxn.User.ContactType = 2 Then strQry &= " And Convert(int, Inv.POType) <> 41 "
                    'If Trim(CommonFxn.User.AssoContactID) <> "" Then
                    '    strQry &= " And INV.pRowID in (Select InvDtl.InvHdrID From InvoicePODtl InvDtl " & _
                    '        "               Inner Join POItemHdr On POItemHdr.pRowID = InvDtl.POItemHdrID  " & _
                    '        "               Inner Join POHdr On POHdr.pRowID = POItemHdr.POID " & _
                    '        "               Where InvDtl.InvHdrID = INV.pRowID " & _
                    '        "                   And " & IIf(CommonFxn.User.ContactType = 2, "POHdr.MerchID", "POHdr.BuyerID") & _
                    '        "                               = '" & Trim(CommonFxn.User.AssoContactID) & "' ) "
                    'End If
                End If
                '------------------------------------------------------------------

                DataSet = CommonFxn.GetData(strQry)
                dtHdr = DataSet.Tables(0)
                If dtHdr.Rows.Count < 1 Then Return False
                If Val(dtHdr.Rows(0).Item("TeamMode")) < 0 Then Return False
                '------------------------------------------------------------------


                intMode = 0
                '----- Audit Log --------------------------------------------------
                strpRowID = Trim(dtHdr.Rows(0).Item("pRowID"))
                strAuditLog = "Created on " & Format(dtHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
                If dtHdr.Rows(0).Item("recAddDt") < dtHdr.Rows(0).Item("recDt") Then
                    strAuditLog &= ", last modified on " & Format(dtHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                End If
                strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recUserName"))
                '------------------------------------------------------------------

                '----- Parse PO Type & Packing Mode -------------------------------
                ' Shipper Mode = 1 - Vendor; 2 - Company; 3 - Vendor UNION Company
                Dim intIndex As Integer
                remarks = dtHdr.Rows(0).Item("Remarks")
                intPOTypeID = Val(dtHdr.Rows(0).Item("POType"))
                strCaptionConfigPrefix = "76~" & IIf(intPOTypeID > 50, "31", "21") & "~"
                IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(intPOTypeID > 50, "31", "21") & "~08")) > 0
                intIndex = IIf(intPOTypeID > 75, 96, IIf(intPOTypeID > 70, 95, IIf(intPOTypeID > 40, 78, IIf(intPOTypeID > 25, 77, IIf(intPOTypeID > 20, 76, 75)))))
                IsPackingApplicable = Val(CommonFxn.GetValidationValue(intIndex)) > 0
                IsPackingAgainstStock = Val(CommonFxn.GetValidationValue(intIndex)) > 1
                blnPackingPending = False : If IsPackingApplicable Then blnPackingPending = POFxn.IsPackingDone(strpRowID)
                IsShipTo = dtHdr.Rows(0).Item("IsShipTo") > 0 And Trim(dtHdr.Rows(0).Item("ShipTo")) <> ""

                blnShowPackDetails = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~71~51")) < 1
                IsPOCommodity = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~71~63")) > 0
                '------------------------------------------------------------------
                ' ====================================================================================

                ' ======== Load Details ==============================================================
                strValue = ""
                If IsShipTo Then
                    strValue = " Inner Join QRPOItemShipToDtl QRShp on QRShp.QRPOItemDtlID = QRP.pRowID "
                End If
                '----- Item Details -----------------------------------------------
                strQry = " Select InvItem.pRowID as pRowID, InvItem.PoItemHdrID, InvItem.ShippedQty, " & _
                    " Price = (Case ISNULL(InvItem.Price,0) When 0 Then InvItem.NetPrice Else ISNULL(InvItem.Price,0) End), " & _
                    " InvItem.DiscountPer, InvItem.DiscountAmt, InvItem.NetPrice, InvItem.NetValue, ISNULL(InvItem.AvgPrice,0) As AvgPrice, " & _
                    " ISNULL(BOHdr.pRowID,'') as POID,  " & _
                    " ISNULL(BOHdr.BuyerPONo,'') + (CASE ISNULL(BOHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(BOHdr.RevisionNumber,'') END) AS BuyerPONo, " & _
                    " ISNULL(BOHdr.IIPoNo,'') AS IIPoNo, " & _
                    " InvItem.MRApproval, ISNULL(BOHdr.MRTeam,'') As MRTeam, ISNULL(shMR.UserName,'') as MR, " & _
                    " ISNULL(BOSet.pRowID,'') As POItemHdrRowID, ISNULL(BOSet.ItemID,'') As ItemID, " & _
                    " ISNULL(SetItem.ItemNo,'') As ItemNo, ISNULL(SetItem.ItemDescr,'') As ItemDescr, ISNULL(BOSet.ItemSet,'') As ItemSet, " & _
                    " ISNULL(InvItem.ItemDescr,'') As InvItemDescr, " & _
                    " ISNULL(gdQuota.MainDescr,'')AS QCatgDescr, ISNULL(gdComposition.MainDescr,'')AS ComposDescr, " & _
                    " ISNULL(BOSet.CustomerItemRef,'') As CustomerItemRef,  ISNULL(BOSet.VendorItemRef,'') As VendorItemRef,  ISNULL(BOSet.UPCNo,'') As UPCNo, " & _
                    " ISNULL(BOSet.CustomerItemDescr,'') As CustomerItemDescr, ISNULL(ISNULL(BOSet.SizeGroupID , SetItem.SizeGroupID),'') as SizeGroupID, " & _
                    " ISNULL(BOSet.ColorID,'') as ColorID, ISNULL(GenColor.MainDescr,'') as Color, " & _
                    " ISNULL(" & IIf(IsShipTo, "BOSet2.OrderQty", "BOSet.Qty") & ",0) As OrderQty, " & _
                    " ISNULL(BOSet.Price,0) As PricePerUnit, " & _
                    " BOSet.DeliveryDt, BOSet.ConfirmDelDt, ISNULL(BOSet.ShipTargetDt,BOSet.ConfirmDelDt) As ShipTargetDt, " & _
                    " BOSet.ExFactory, BOSet.ExtendedDt, BOSet.InDCDate, BOSet.InStoreDate, " & _
                    " ISNULL((Select Count(*) From POItemHdrDeliveryExtension DlyExtn " & _
                    "                   Where DlyExtn.POItemHdrID = BOSet.pRowID),0) As NoOfExtension, " & _
                    " ISNULL(BOSet.ExtendedDt,BOSet.ConfirmDelDt) As LatestDelDt, " & _
                    " ISNULL(BOSet.ETD,ISNULL(BOSet.ExtendedDt,BOSet.ConfirmDelDt)) As ETD, " & _
                    " BOHdr.status as POStatus, BOSet.Status as ItemStatus, BOHdr.OrderType, " & _
                    " POItemStatus = dbo.fnPOItemStatus(BOHdr.Status, BOSet.Status, " & IIf(IsPOApprovalEnabled, 1, 0) & "), " & _
                    " ISNULL(gdPOLevel.MainDescr,'') As POLevelDescr, ISNULL(GenPrjName.MainDescr,'') as ProjectNameDescr, ISNULL(GenPOCatg.MainDescr,'') as POCategoryDescr, " & _
                    " ISNULL(BOSet.ShipModeID,'') As ShipViaID, ISNULL(gdShipVia.MainDescr, '') ShipVia, ISNULL(shp.MainDescr,'') As ShipmentTerm, " & _
                    " ISNULL(BOSet.PortofLoadingID,'') As PortofLoadingID, ISNULL(gdPortLoad.MainDescr, '') PortofLoading, " & _
                    " ISNULL(BOSet.PortofDischargeID,'') As PortofDischargeID, ISNULL(gdPortDischarge.MainDescr, '') PortofDischarge, " & _
                    " ISNULL(BOSet.Destination,'') As FinalDestinaton, " & _
                    " ISNULL(BOHdr.ShipTo,'') As ShipTo, ISNULL(AssoAddShip.DisplayName,'') as ShipToDescr, " & _
                    " ISNULL(BOHdr.BillTo,'') As BillTo, ISNULL(AssoAddBill.DisplayName,'') as BillToDescr, " & _
                    " " & _
                    " ISNULL(Cust.DisplayName,'') As Customer, ISNULL(AssoBuy.DisplayName,'') As BuyerName, ISNULL(Dept.MainDescr,'') as Department, " & _
                    " ISNULL(Ven.DisplayName,'') As Vendor, ISNULL(Mer.DisplayName,'') As VendorContact, " & _
                    " ISNULL(Team.TeamDescr,'') as Team, ISNULL(teamCo.UserName,'') As TeamCoOrdinator, " & _
                    " ISNULL(umLR.UserName,'') as LR, " & _
                    " ISNULL(umQR.UserName,'') as QR,isnull(Bohdr.ShipmentTerms,'')ShipmentTerms, " & _
                    " ISNULL(umQPA.UserName,'') as QPA, " & _
                    " CurrDescr = (Case When ISNULL(GenC.Abbrv,'') = '' Then ISNULL(GenC.MainDescr,'') Else ISNULL(GenC.Abbrv,'') End), " & _
                    " ISNULL(GenPay.MainDescr,'') As PayTermDescr, ISNULL(GenP.MainDescr,'') As PriceTermDescr, ISNULL(GenSea.MainDescr,'') As SeasonDescr, " & _
                    " " & _
                    " ISNULL((Select SUM(IPD.ShippedQty) As ShippedTD " & _
                    "       From InvoicePODtl IPD " & _
                    "       Inner Join InvoiceHdr IPH on IPH.pRowID = IPD.InvHdrID And IPH.Status in ('00', '20') " & _
                    "         	    " & IIf(IsShipTo, "And IPH.ShipTo = InvoiceHdr.ShipTo", "") & " " & _
                    "       Where IPD.PoItemHdrID = InvItem.PoItemHdrID And IPD.InvHdrID <> InvItem.InvHdrID),0) as ShippedTD, " & _
                    " (Select Max(TBL.InspectionDt) As InsptDt From POItemDtl QRPO " & _
                    "           Left Join (Select QRP.POItemDtlRowID, QRH.InspectionDt " & _
                    "	                    From QRPOItemDtl QRP " & _
                    "	                    Inner Join QRFeedbackhdr QRH on QRH.pRowID = QRP.QRHdrID " & _
                    "		                And QRH.ActivityID = 'SYS0000003' And QRH.Status in ('40','45','50')) TBL " & _
                    "		        On TBL.POItemDtlRowID = QRPO.pRowID " & _
                    "	        Where QRPO.POItemHdrID = BOSet.pRowID) As GoodInspectedOn, " & _
                    " ISNULL((Select MIN(ISNULL(tbl.AcceptedQty,0) / (Case When QRPO.QtySet <= 0 Then 1 Else QRPO.QtySet End)) As AcceptedSetQty " & _
                    " 	    From POItemDtl QRPO " & _
                    " 	    Left Join (Select QRP.POItemDtlRowID, Sum(" & IIf(IsShipTo, "QRShp", "QRP") & ".AcceptedQty) As AcceptedQty " & _
                    "                   From QRPOItemDtl QRP " & _
                    " 		            Inner Join QRFeedbackhdr QRH on QRH.pRowID = QRP.QRHdrID " & _
                    "                           And QRH.ActivityID = 'SYS0000003' And QRH.Status in ('40','45','50') " & _
                    " 		            " & IIf(IsShipTo, "Inner Join QRPOItemShipToDtl QRShp on QRShp.QRPOItemDtlID = QRP.pRowID And QRShp.ShipToID = '" & Trim(dtHdr.Rows(0).Item("ShipTo")) & "' ", "") & " " & _
                    "               Group by QRP.POItemDtlRowID) tbl On tbl.POItemDtlRowID = QRPO.pRowID " & _
                    " 	    Where QRPO.POItemHdrID = BOSet.pRowID),0) As InspectedTD, " & _
                    " ISNULL((" & POFxn.GetLRTeamMode("InvoiceHdr", CommonFxn.User.ID, "InvItem") & "),'-1') As TeamMode, " & _
                    " 0 As RemoveFlag,'' as InspectionDate, shMR.AutoApprove, BOSet.CBM, BOSet.Weight, BOSet.WeightUnit, " & _
                    " dbo.GetInvoicePOCommodities(InvItem.pRowID) As CommodityDtl, " & _
                    " (Select ISNULL(Sum(Weight),0.000) From InvoicePOCommodities Where InvPODtlID = InvItem.pRowID ) As CommWeight, " & _
                    " (Select ISNULL(Sum(Price),0.00) From InvoicePOCommodities Where InvPODtlID = InvItem.pRowID ) As CommPrice, " & _
                    " ISNULL(InvItem.DelayRemarks,'') As DelayRemarks, ISNULL(BOHdr.CurrencyID,'') As POCurrencyID " & _
                    " From InvoicePODtl InvItem " & _
                    " Inner Join InvoiceHdr On InvoiceHdr.pRowID = InvItem.InvHdrID " & _
                    " Inner Join POItemHdr BOSet On BOSet.pRowID = InvItem.PoItemHdrID " & _
                    " Inner Join POHdr BOHdr On BOHdr.pRowID = BOSet.POID "    ' by vijay added BOHdr.shipmentTerm 22-05-2015
                If IsShipTo Then
                    strQry &= " Inner Join POItemHdrShipToDtl BOSet2 on BOSet2.POItemHdrID = BOSet.pRowID " & _
                        " And BOSet2.ShipToID = '" & Trim(dtHdr.Rows(0).Item("ShipTo")) & "' "
                End If
                strQry &= " Inner Join AssoHeader Cust On Cust.pRowID = BOHdr.CustomerID " & _
                    " Inner Join AssoHeader Ven On Ven.pRowID = BOHdr.VendorID " & _
                    " Left Join AssoContact AssoBuy On AssoBuy.pRowID = BOHdr.BuyerID " & _
                    " Left Join AssoDepartment BuyDept On BuyDept.AssoMainID = Cust.AssociateTypeID And BuyDept.AssoID = Cust.pRowID And BuyDept.pRowID = BOHdr.DeptID " & _
                    " Left Join GenMst Dept On Dept.pGenRowID = BuyDept.DeptID " & _
                    " Left Join AssoContact Mer On Mer.pRowID = BOHdr.MerchID " & _
                    " Left Join AssoAddress AssoAddShip On AssoAddShip.pRowID = BOHdr.ShipTo " & _
                    " Left Join AssoAddress AssoAddBill On AssoAddBill.pRowID = BOHdr.BillTo " & _
                    " " & _
                    " Left Join TeamHdr Team On Team.pRowID = BOHdr.TeamID " & _
                    " Left Join UserMaster teamCo On teamCo.pUserID = team.COUserID " & _
                    " Left Join SubTeamHeader shMR On shMR.pRowID = BOHdr.MRTeam " & _
                    " Left Join SubTeamHeader umQR on umQR.pRowID = BOHdr.QRID " & _
                    " Left Join SubTeamHeader umQPA on umQPA.pRowID = BOHdr.QPAID " & _
                    " Left Join SubTeamHeader umLR on umLR.pRowID = BOHdr.LRID " & _
                    " " & _
                    " Left Join ItemMst SetItem On SetItem.pRowID = BOSet.ItemID " & _
                    " Left join GenMst GenColor On GenColor.pGenRowID = BOSet.ColorID and GenColor.GenID = '010'" & _
                    " Left Join GenMst gdQuota On gdQuota.pGenRowID = SetItem.QCatgID " & _
                    " Left Join GenMst gdComposition On gdComposition.pGenRowID = SetItem.ComposID " & _
                    " " & _
                    " Left Join GenMst GenSea On GenSea.pGenRowID = BOHdr.SeasonID " & _
                    " Left Join GenMst GenC On GenC.pGenRowID = BOHdr.CurrencyID " & _
                    " Left Join GenMst GenP On GenP.pGenRowID = BOHdr.PriceTermID " & _
                    " Left Join GenMst GenPay On GenPay.pGenRowID = BOHdr.PaymentID " & _
                    " Left Join GenMst shp On shp.pGenRowID = BOHdr.ShipmentTerms " & _
                    " Left join GenMst gdShipVia On gdShipVia.pGenRowID = BOSet.ShipModeID " & _
                    " Left join GenMst gdPortLoad On gdPortLoad.pGenRowID = BOSet.PortofLoadingID " & _
                    " Left join GenMst gdPortDischarge On gdPortDischarge.pGenRowID = BOSet.PortofDischargeID " & _
                    " Left Join GenMst gdPOLevel On gdPOLevel.GenID='350' And gdPOLevel.pGenRowID = BOHdr.POLevelID " & _
                    " Left Join GenMst GenPrjName On GenPrjName.pGenRowID = BOHdr.ProjectName " & _
                    " Left Join GenMst GenPOCatg On GenPOCatg.pGenRowID = BOHdr.POCatgID " & _
                    " Where InvHdrID = '" & Trim(strpRowID) & "' "
                If ((CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~71~73")) = 1) Then 'To Exclude the Cancle item from the PO for East End by Anoop on 12-0-2018
                    strQry &= " And ISNULL(BOSet.Status,0) <> '50' "
                End If
                strQry &= " Order By ISNULL(InvItem.pRowID,'') "
                '----- Packaging Details ------------------------------------------
                strQry &= "          " & Chr(253) & "            " & _
                    " Select pRowID,isnull(POItemDtlID,'')POItemDtlID,dbo.GetProductStyleDescr(poitemdtlid)POItemDtlIDDesc,isnull(ItemSizeID,'')ItemSizeID,dbo.GetSizeDescr(itemsizeid)ItemSizeIDDesc, SeqNo, CarDemLength, CarDemWidth, CarDemheight, " & _
                    " NoOfCarton, CBMPerCarton, GrossWtPerCarton, NetWtPerCarton, " & _
                    " (convert(money,NoOfCarton) * convert(money,CBMPerCarton)) As TotalCBM, " & _
                    " (convert(money,NoOfCarton) * convert(money,GrossWtPerCarton)) As TotalGrossWt, " & _
                    " (convert(money,NoOfCarton) * convert(money,NetWtPerCarton)) As TotalNetWt,  " & _
                    " PerCartonSeries, PerCartonSeries1, PerCartonSeries2, " & _
                    " 0 as RemoveFlag, 0 as recDirty " & _
                    " From InvoicePack InvP" & _
                    " Where InvHdrID = '" & strpRowID & "' " & _
                    " Order By SeqNo, pRowID "
                '------------------------------------------------------------------
                '----- Size Break-up ----------------------------------------------
                strQry &= "          " & Chr(253) & "            " & _
                    " Select invDtl.pRowID As InvPODtlID, InvSzDtl.SizeID, InvSzDtl.ShippedQty, ISNULL(InvSzDtl.Price,0) As Price " & _
                    " From InvoicePODtl invDtl " & _
                    " Inner Join InvoicePOSizeDtl InvSzDtl on InvSzDtl.InvPODtlID = invDtl.pRowID " & _
                    " Where invDtl.InvHdrID = '" & strpRowID & "' "
                '------------------------------------------------------------------

                ' -- Load Tax Details ---------------------------------------------
                strQry &= " " & Chr(253) & " " & _
                    " Select InvTax.pRowID, InvTax.ComponentID, ISNULL(gdTax.MainDescr,'') as ComponentDescr, " & _
                    " InvTax.ComponentValueModified, InvTax.ComponentFormula, InvTax.ComponentPage, " & _
                    " InvTax.ComponentValue, InvTax.InvoiceValue " & _
                    " From InvoiceTaxDtl InvTax " & _
                    " Left Join GenMst gdTax On gdTax.pGenRowID = InvTax.ComponentID " & _
                    " Where InvTax.InvHdrID ='" & Trim(strpRowID) & "' "
                '------------------------------------------------------------------
                ' -- Load Form Types ----------------------------------------------
                strQry &= "     " & Chr(253) & "            " & _
                    " Select pGenRowID, MainDescr From GenMst " & _
                    " Where GenID = '465' Order By MainDescr "
                '------------------------------------------------------------------
                ' -- Load Commodity Details ---------------------------------------
                'strQry &= "     " & Chr(253) & "            " & _
                '    " Select pGenRowID, MainDescr From GenMst " & _
                '    " Where GenID = '465' Order By MainDescr "
                '------------------------------------------------------------------
                ' -- Load PO Commitment -------------------------------------------
                strQry &= "     " & Chr(253) & "            " & _
                    " Select DISTINCT BOSet.POID, ISNULL(CommitNow ,0) As CommitNow " & _
                    " FROM InvoicePODtl InvItem " & _
                    " Inner Join POItemHdr BOSet On BOSet.pRowID = InvItem.PoItemHdrID " & _
                    " Inner Join POHdr BOHdr On BOHdr.pRowID = BOSet.POID " & _
                    " Left Join ClaimPOCommitmentDtl ClaimCommit On ClaimCommit.POID = BOHdr.pRowID " & _
                    " Where InvItem.InvHdrID = '" & Trim(strpRowID) & "'"
                '------------------------------------------------------------------

                DataSet = CommonFxn.GetData(strQry)
                dtItemDtl = DataSet.Tables(0)
                dtPack = DataSet.Tables(1)
                dtSize = DataSet.Tables(2)
                dtTax = DataSet.Tables(3)
                dtFormType = DataSet.Tables(4)
                dtCommitNow = DataSet.Tables(5)
                ' ====================================================================================


                '----- Get LC No. -------------------------------------------------
                If dtItemDtl.Rows.Count > 0 And dtHdr.Rows(0).Item("LCNo") = "" Then
                    dtHdr.Rows(0).Item("LCNo") = GetLCNo(strpRowID)
                End If
                '------------------------------------------------------------------



                dtHdr.Rows(0).Item("IsDBKCorrect") = CheckIfDBKInfoIsComplete(strpRowID)

                ' ---- Set Mode ----------------------------------------------------
                Dim blnApprove, blnDelete As Boolean

                blnApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020")
                blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")
                blnItemRelation = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "085")
                blnInspectedQty = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "017")
                blnUploadBL = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "026")
                If InStr("--20--50--", "-" & Format(Val(dtHdr.Rows(0).Item("Status")), "00") & "-") > 0 _
                        Or Val(dtHdr.Rows(0).Item("TeamMode")) > 0 _
                        Or Trim(dtHdr.Rows(0).Item("AWBNo")) <> "" Then
                    intMode = 0
                Else
                    intMode = IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011"), 2, 0)
                End If
                ' ------------------------------------------------------------------


                '----- Load Combo -------------------------------------------------
                If Not Page.IsPostBack Then
                    FrontObject.FillSubTeam(cboLR, "'02'", "", "", IIf(Trim(strpRowID) = "", CommonFxn.User.ID, ""))
                    FrontObject.FillGenDef(cboShipvia, "175", "", "", "")
                    FrontObject.FillGenDef(cboCurrency, "180", "Case Abbrv When '' Then MainDescr Else Abbrv End", "", "")
                    FrontObject.FillGenDef(cboPayment, "170", "", "", "")
                    FrontObject.FillGenDef(cboPOLogStatus, "370", "", "", "[not selected]", "pGenRowID")
                    FrontObject.FillDropDown(cboShipping, "N.A~0|Free~1|DBK~2|Duitable~3|DEPB~4")
                    FrontObject.FillGenDef(cboShipmentTerm, "160", "", "", "[Not Selected]") ' by vijay 22-05-2015
                    FrontObject.FillGenDef(cboShippingMark, "065", "", "", "[Not Selected]") ' by Anoop 21-Nov-2016
                    If intPOTypeID > 50 Then
                        FrontObject.FillAssociateAddress(cboShipTo, "91", dtHdr.Rows(0).Item("CompanyID"), "AddrType < 30", "[Not Selected]")
                        FrontObject.FillAssociateAddress(cboBillTo, "91", dtHdr.Rows(0).Item("CompanyID"), "AddrType < 30", "[Not Selected]")
                        FrontObject.FillAssociateAddress(cboNotifyParty, "91", dtHdr.Rows(0).Item("CompanyID"), "", "[Not Selected]")
                        FrontObject.FillAssociateAddress(cboCustomerBank, "91", dtHdr.Rows(0).Item("CompanyID"), "AddrType = 35", "[Not Selected]")
                    Else
                        FrontObject.FillAssociateAddress(cboShipTo, "01", dtHdr.Rows(0).Item("CustomerID"), "AddrType < 30", "[Not Selected]")
                        FrontObject.FillAssociateAddress(cboBillTo, "01", dtHdr.Rows(0).Item("CustomerID"), "AddrType < 30", "[Not Selected]")
                        FrontObject.FillAssociateAddress(cboNotifyParty, "01", dtHdr.Rows(0).Item("CustomerID"), "", "[Not Selected]")
                        FrontObject.FillAssociateAddress(cboCustomerBank, "01", dtHdr.Rows(0).Item("CustomerID"), "AddrType = 35", "[Not Selected]")
                    End If

                    If intPOTypeID < 20 Or intPOTypeID > 50 Then
                        FrontObject.FillAssociateAddress(cboVendorBank, "02", dtHdr.Rows(0).Item("VendorID"), "AddrType = 35", "[Not Selected]")
                    Else
                        FrontObject.FillAssociateAddress(cboVendorBank, "91", dtHdr.Rows(0).Item("CompanyID"), "AddrType = 35", "[Not Selected]")
                    End If
                End If
                ' ------------------------------------------------------------------

                ' ----- Set Combo --------------------------------------------------
                If Not Page.IsPostBack Then
                    FrontObject.FindDropDown(cboLR, dtHdr.Rows(0).Item("LRID"))
                    FrontObject.FindDropDown(cboPOLogStatus, dtHdr.Rows(0).Item("POLogStatusID"))
                    FrontObject.FindDropDown(cboShipping, dtHdr.Rows(0).Item("ShippingBill"))

                    FrontObject.FindDropDown(cboShipvia, dtHdr.Rows(0).Item("ShipVia"))
                    FrontObject.FindDropDown(cboCurrency, dtHdr.Rows(0).Item("CurrencyID"))
                    FrontObject.FindDropDown(cboPayment, dtHdr.Rows(0).Item("PaymentID"))
                    FrontObject.FindDropDown(cboShipTo, dtHdr.Rows(0).Item("ShipTo"))
                    FrontObject.FindDropDown(cboBillTo, dtHdr.Rows(0).Item("BillTo"))
                    FrontObject.FindDropDown(cboShippingMark, dtHdr.Rows(0).Item("ShippingMark"))

                    FrontObject.FindDropDown(cboNotifyParty, dtHdr.Rows(0).Item("NotifyPartyID")) 'dtItemDtl.Rows(0).Item("ShipmentTerms")
                    FrontObject.FindDropDown(cboCustomerBank, dtHdr.Rows(0).Item("CustomerBankID"))
                    If dtItemDtl.Rows.Count > 0 Then
                        FrontObject.FindDropDown(cboShipmentTerm, (IIf(DBNull.Value.Equals(dtHdr.Rows(0).Item("ShipmentTerms")), dtItemDtl.Rows(0).Item("ShipmentTerms"), IIf(dtHdr.Rows(0).Item("ShipmentTerms").ToString.Length > 0, dtHdr.Rows(0).Item("ShipmentTerms").ToString, "0"))))
                    Else
                        FrontObject.FindDropDown(cboShipmentTerm, "0")
                    End If
                    FrontObject.FindDropDown(cboVendorBank, dtHdr.Rows(0).Item("VendorBankID"))
                End If
                ' ------------------------------------------------------------------

                IsInvoiceCurrencyForex = False
                If intPOTypeID <> 26 And intPOTypeID <> 76 Then
                    IsInvoiceCurrencyForex = dtHdr.Rows(0).Item("CurrencyID") <> CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.ID)
                End If

                'cboLR.Enabled = intMode > 0 And cboLR.Items.Count > 1
                cboLR.Visible = Trim(strpRowID) = "" And intMode > 0 And cboLR.Items.Count > 1

                cboShipvia.Visible = intMode > 0 And cboShipvia.Items.Count > 1
                cboShipTo.Visible = intMode > 0 And cboShipTo.Items.Count > 1 And Not IsShipTo
                cboBillTo.Visible = intMode > 0 And cboBillTo.Items.Count > 1
                cboNotifyParty.Visible = intMode > 0 And cboNotifyParty.Items.Count > 1
                cboCustomerBank.Visible = intMode > 0 And cboCustomerBank.Items.Count > 1
                cboVendorBank.Visible = intMode > 0 And cboVendorBank.Items.Count > 1
                cboShipping.Visible = intMode > 0 And cboShipping.Items.Count > 1
                cboPOLogStatus.Visible = intMode > 0 And cboPOLogStatus.Items.Count > 1

                cboCurrency.Enabled = intMode > 0 And cboCurrency.Items.Count > 1
                cboPayment.Visible = intMode > 0 And cboPayment.Items.Count > 1
                cboShipmentTerm.Visible = intMode > 0 And cboShipmentTerm.Items.Count > 1 ' by vijay 22-05-2015

                '-----------------------------------------
                btnSubmit.Visible = intMode > 0 And cboLR.Items.Count > 0
                btnDelete.Visible = intMode > 0 And cboLR.Items.Count > 0 And blnDelete
                btnCancel.Visible = Trim(strpRowID) <> "" And intMode > 0 And blnApprove

                btnRework.Visible = (Trim(strpRowID) <> "" And blnApprove And Val(dtHdr.Rows(0).Item("Status")) > 0 _
                    And (Trim(dtHdr.Rows(0).Item("AWBNO")) = "" Or Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~71~52")) = 1) _
                    And IsDBNull(dtHdr.Rows(0).Item("CommissionDt")))

                btnMRApproval.Visible = False
                '-----------------------------------------

                Dim blnCanReady As Boolean
                blnCanReady = Trim(strpRowID) <> "" And intMode > 0 And blnApprove _
                    And dtItemDtl.Rows.Count > 0 _
                    And dtItemDtl.Select("MRApproval is null").Length < 1 _
                    And dtHdr.Rows(0).Item("vInvoiceValue") > 0 _
                    And ((dtHdr.Rows(0).Item("TotalNoCarton") > 0 OrElse blnMakeFieldOptional) Or Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~71~52")) = 1)

                If blnCanReady Then
                    If blnShowPackDetails And dtHdr.Rows(0).Item("ContainerInfo") > 0 Then
                        blnCanReady = dtPack.Rows.Count > 0 And Not blnPackingPending
                    End If
                End If
                btnReady.Visible = blnCanReady


                '-----------------------------------------
                Return True
            Else
                If LoadDataAssoInv() Then Return True
            End If
        End Function
        Private Function LoadDataAssoInv() As Boolean
            Dim strValue As String

            ' ======== Load Header ===============================================================
            strQry = " Select Inv.pRowID, Inv.POType, Inv.InvNo, Inv.InvDt, ISNULL(Inv.FinYearID,'') As FinYearID, " & _
                " Inv.ChallanSrNo, Inv.ChallanNo, Inv.ChallanDt,inv.ShipmentTerms , ISNULL (inv.ShippingMark,'')As ShippingMark , " & _
                " Inv.Status, Right(Datepart(yy,Inv.InvDt),2) As InvoiceYear, ISNULL(Zone.Abbrv,'') As Zone, " & _
                " ISNULL(Inv.LRID, '') as LRID, Inv.GoodRecDt, Inv.DcoumentRecDt, Inv.ETD, Inv.ExFactoryDt, " & _
                " Inv.CustomerID, ISNULL(Cust.DisplayName,'') as Customer, ISNULL(Cust.ContainerInfo,1) as ContainerInfo, " & _
                " ISNULL(Cust.ShipmentActual,0) As ShipmentActual, ISNULL(Cust.ICFormat,0) As ICFormat, ISNULL(Cust.ICNumber,0) As ICNumber, " & _
                " ISNULL(Cust.ICSign1,'') As CustICSign1, ISNULL(Cust.ICSign2,'') As CustICSign2, " & _
                " ISNULL(Cust.ICDateCaption,'') As CustICDateCaption, ISNULL(Cust.ICInspDateCaption,'') As CustICInspDateCaption, " & _
                " Inv.VendorID, ISNULL(Ven.DisplayName,'') as Vendor, " & _
                " ISNULL(Inv.CompanyID,'') As CompanyID, ISNULL(Co.DisplayName,'') as CompanyName, " & _
                " /* ------ Shipping -------------------------*/ " & _
                " Inv.IsShipTo, ISNULL(Inv.ShipTo,'') As ShipTo, ISNULL(Inv.BillTo,'') As BillTo, ISNULL(Inv.NotifyPartyID,'') As NotifyPartyID, " & _
                " ISNULL(Inv.CustomerBankID,'') As CustomerBankID, ISNULL(Inv.VendorBankID,'') As VendorBankID, " & _
                " ISNULL(Inv.ShipVia,ISNULL(Cust.ShipViaID,'')) As ShipVia, ISNULL(Inv.ShippingBill, 0) As ShippingBill, " & _
                " ISNULL(Inv.PreCarrigeBy,'') As PreCarrigeBy, ISNULL(Inv.PlaceReceipt,'') As PlaceReceipt, " & _
                " ISNULL(Inv.PortofLoading,'') As PortofLoading, ISNULL(GenL.MainDescr,'') As PortofLoadingDescr, " & _
                " ISNULL(Inv.PortofDischarge,'') As PortofDischarge, ISNULL(GenD.MainDescr,'') As PortofDischargeDescr, " & _
                " ISNULL(Inv.FinalDestinaton,'') As FinalDestinaton, Inv.CommissionDt, ISNULL(Inv.FCRNo,'') as FCRNo, Inv.FCRDate, Inv.EWDate, Inv.ETAD, " & _
                " ISNULL(Inv.AWBNO, '') As AWBNO, ISNULL(awb.AWBNo,'') As AwbBlNo, awb.AWBDate As AwbBlDate, ISNULL(awb.HAWBNo,'') As hAwbNo, " & _
                " ISNULL(Vessel.pRowID,'') As VesselID, ISNULL(Vessel.VesselDescr,'') As VesselDescr, " & _
                " Vessel.ETD As VesselETD, Vessel.ActETD As VesselActETD, " & _
                " ISNULL(Vessel.ActETD,ISNULL(Vessel.ETD,ISNULL(awb.AWBDate,Inv.ETD))) As ActualShipDate, " & _
                " ISNULL(Inv.InvVesselDescr, '') As InvVesselDescr, ISNULL(Inv.InvAWBNo,'') As InvAWBNo, Inv.InvAWBDate As InvAWBDate, ISNULL(Inv.InvContainerNo,'') As InvContainerNo, " & _
                " /* ------ Packaging ------------------------*/ " & _
                " Inv.BoxDimnUnit, Inv.TotalCBM, Inv.TotalNoCarton, Inv.TotalGrossWt, Inv.TotaNetWt, " & _
                " Inv.CartonSeries, Inv.CartonSeriesPrefix, Inv.CartonSeriesSuffix, " & _
                " /* ------ Values ---------------------------*/ " & _
                " ISNULL(Inv.CurrencyID, ISNULL(Cust.CurrencyID,'')) As CurrencyID, Inv.ConRateINR, ISNULL(Inv.PaymentID, '') As PaymentID, " & _
                " Inv.vFreight, Inv.vInsurance, Inv.vDuty, Inv.vForwarding, Inv.vCommission, Inv.vDiscount, Inv.vOtherDdn, Inv.vHandlingCharges, Inv.vAdditionalCharges, " & _
                " 0 as vGoodsValue, 0 as vInvoiceValue, Inv.vFOBValue, " & _
                " " & _
                " Inv.vFreightINR, Inv.vInsuranceINR, Inv.vDutyINR, Inv.vForwardingINR, Inv.vCommissionINR, Inv.vDiscountINR, Inv.vOtherDdnINR, Inv.vHandlingChargesINR, Inv.vAdditionalChargesINR, " & _
                " Inv.vGoodsValueINR, Inv.vInvoiceValueINR, Inv.vFOBValueINR, Inv.DBKApplicable, Inv.DBKAmount, 0 As IsDBKCorrect, " & _
                " " & _
                " Inv.InvValueForMIS, Inv.InvValueForCommissionNote, " & _
                " Inv.InvFreight, Inv.InvInsurance, Inv.InvDuty, Inv.InvForwarding, Inv.InvCommission, Inv.InvDiscount, Inv.InvOtherDdn, Inv.InvHandlingCharges, Inv.InvAdditionalCharges, " & _
                " " & _
                " Inv.FOBFreight, Inv.FOBInsurance, Inv.FOBDuty, Inv.FOBForwarding, Inv.FOBCommission, Inv.FOBDiscount, Inv.FOBOtherDdn, Inv.FOBHandlingCharges,  Inv.FOBAdditionalCharges, " & _
                " Inv.TaxType, Inv.WithForm, ISNULL(Inv.FormTypeID,'') As FormTypeID, Inv.TaxAmount, Inv.IsTaxCorrect, " & _
                " " & _
                " /* -----------------------------------------*/ " & _
                " ISNULL(Inv.LCNo,'') As LCNo,Inv.ICInspectionDate, Inv.ICGLDate, Inv.ICSeqNo, Inv.ICSeqNo1, ISNULL(Inv.ICNo,'') As ICNo, ISNULL(Inv.ICText,'') As ICText, " & _
                " ISNULL(Inv.ICSign1,'') As ICSign1, ISNULL(Inv.ICSign2,'') As ICSign2, " & _
                " ISNULL(Inv.ICDateCaption,'') As ICDateCaption, ISNULL(Inv.ICInspDateCaption,'') As ICInspDateCaption, " & _
                " Case GenCurr.Abbrv  When '' Then GenCurr.MainDescr Else GenCurr.Abbrv End As Currency, "

            If CommonFxn.User.ContactType = 1 Then      ' Customer
                strQry &= " (Case ISNULL(Inv.CustomerID,'') When '" & CommonFxn.User.ContactID & "' Then '05' Else '-1' End) As TeamMode, "
            ElseIf CommonFxn.User.ContactType = 2 Then  ' Vendor
                strQry &= " (Case ISNULL(Inv.VendorID,'') When '" & CommonFxn.User.ContactID & "' Then '00' Else '-1' End) As TeamMode, "
            Else
                strQry &= " ISNULL((" & POFxn.GetLRTeamMode("Inv", CommonFxn.User.ID) & "),'-1') As TeamMode, "
            End If

            strQry &= " /* ------ Misc -----------------------------*/ " & _
                " (Select Count(*) from Enclosures e1 Where e1.ContextType = '66' And e1.ContextID = Inv.pRowID) As EnclCount, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Inv.recAddDt) recAddDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Inv.recDt) recDt, " & _
                " ISNULL(um.UserName,'') As recUserName, ISNULL(Addum.UserName,'') As recAddUserName ,0.000 as CBM,0.000 As Weight," & _
                " ISNULL(Inv.POLogID,'') as POLogStatusID, ISNULL(gdPOLogStatus.MainDescr,'') as POLogStatusDs, 0 as POStatusDirty, " & _
                " ISNULL(Inv.POLogStatusChangeID,'') as POLogStatusChangeID, ISNULL(gdPOLogChange.MainDescr,'') as POLogStatusChangeDs, Inv.POLogStatusChangeDescr, " & _
                " POLogStatusReason = (Case When Inv.POLogStatusChangeID is null Then inv.POLogStatusChangeDescr Else ISNULL(gdPOLogChange.MainDescr,'') End), " & _
                " ClaimAdjusted = Isnull((Select Sum(AdjustNow) From ClaimAdjustDtl Where ClaimAdjustDtl.InvID = Inv.pRowID), 0), " & _
                " Count=(Select Count(*) From POQAStatusHistory where InspectionID='" & Trim(strAssiInvID) & "'and Type='22')," & _
                " isnull(Inv.Remarks,'') Remarks,'' as BLFile,Inv.pRowID  as AssoInvID, Inv.vPOAdvances, ISNULL(Inv.vPOAdvancesINR,0) As vPOAdvancesINR, " & _
                    " Inv.InvPOAdvances, Inv.FOBPOAdvances, '' As InvRefNo " & _
                " From VendorInvHdr Inv " & _
                " Left Join AssoHeader Cust On Cust.pRowID = Inv.CustomerID " & _
                "       Left join AssoAddress CustZ on CustZ.assoid=Cust.pRowID And CustZ.AddrType='01' " & _
                "       Left join GenMst Zone on CustZ.ZoneID = Zone.pGenRowID " & _
                " Left Join AssoHeader Ven On Ven.pRowID = Inv.VendorID " & _
                " Left Join AssoHeader Co On Co.pRowID = Inv.CompanyID " & _
                " Left Join GenMst GenL On GenL.pGenRowID = Inv.PortofLoading " & _
                " Left Join GenMst GenD On GenD.pGenRowID = Inv.PortofDischarge " & _
                " Left Join VesselAWBDtl awb On awb.pRowID = Inv.AWBNo " & _
                " Left Join VesselHeader vessel On vessel.pRowID = awb.VesselHdrID " & _
                " Left Join UserMaster um On um.pUserID = Inv.recUser " & _
                " Left Join UserMaster Addum On Addum.pUserID = Inv.recAddUser " & _
                " Left Join GenMst gdPOLogStatus On gdPOLogStatus.pGenRowID = Inv.POLogID " & _
                " Left Join GenMst gdPOLogChange On gdPOLogChange.pGenRowID = Inv.POLogStatusChangeID " & _
                " Left Join GenMst GenCurr on GenCurr.pGenRowID=ISNULL(Inv.CurrencyID, ISNULL(Cust.CurrencyID,'')) and GenCurr.GenID = '180' And GenCurr.recEnable = 1  " & _
                " Where Inv.pRowID = '" & strAssiInvID & "'"

            If CommonFxn.User.ContactType > 0 Then
                strQry &= " And " & IIf(CommonFxn.User.ContactType = 2, "Inv.VendorID", "Inv.CustomerID") _
                    & " = '" & CommonFxn.User.ContactID & "' "
                If CommonFxn.User.ContactType = 2 Then strQry &= " And Convert(int, Inv.POType) <> 41 "
                'If Trim(CommonFxn.User.AssoContactID) <> "" Then
                '    strQry &= " And INV.pRowID in (Select InvDtl.InvHdrID From VendorInvPODtl InvDtl " & _
                '        "               Inner Join POItemHdr On POItemHdr.pRowID = InvDtl.POItemHdrID  " & _
                '        "               Inner Join POHdr On POHdr.pRowID = POItemHdr.POID " & _
                '        "               Where InvDtl.InvHdrID = INV.pRowID " & _
                '        "                   And " & IIf(CommonFxn.User.ContactType = 2, "POHdr.MerchID", "POHdr.BuyerID") & _
                '        "                               = '" & Trim(CommonFxn.User.AssoContactID) & "' ) "
                'End If
            End If
            '------------------------------------------------------------------

            DataSet = CommonFxn.GetData(strQry)
            dtHdr = DataSet.Tables(0)
            If dtHdr.Rows.Count < 1 Then Return False
            If Val(dtHdr.Rows(0).Item("TeamMode")) < 0 Then Return False
            '------------------------------------------------------------------


            intMode = 0
            '----- Audit Log --------------------------------------------------
            strpRowID = Trim(dtHdr.Rows(0).Item("pRowID"))
            strAuditLog = "Created on " & Format(dtHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
            If dtHdr.Rows(0).Item("recAddDt") < dtHdr.Rows(0).Item("recDt") Then
                strAuditLog &= ", last modified on " & Format(dtHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
            End If
            strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recUserName"))
            '------------------------------------------------------------------

            '----- Parse PO Type & Packing Mode -------------------------------
            ' Shipper Mode = 1 - Vendor; 2 - Company; 3 - Vendor UNION Company
            Dim intIndex As Integer
            remarks = dtHdr.Rows(0).Item("Remarks")
            intPOTypeID = Val(dtHdr.Rows(0).Item("POType"))
            strCaptionConfigPrefix = "76~" & IIf(intPOTypeID > 50, "31", "21") & "~"
            IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(intPOTypeID > 50, "31", "21") & "~08")) > 0
            intIndex = IIf(intPOTypeID > 75, 96, IIf(intPOTypeID > 70, 95, IIf(intPOTypeID > 40, 78, IIf(intPOTypeID > 25, 77, IIf(intPOTypeID > 20, 76, 75)))))
            IsPackingApplicable = Val(CommonFxn.GetValidationValue(intIndex)) > 0
            IsPackingAgainstStock = Val(CommonFxn.GetValidationValue(intIndex)) > 1
            blnPackingPending = False : If IsPackingApplicable Then blnPackingPending = POFxn.IsPackingDone(strpRowID)
            IsShipTo = dtHdr.Rows(0).Item("IsShipTo") > 0 And Trim(dtHdr.Rows(0).Item("ShipTo")) <> ""

            blnShowPackDetails = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~71~51")) < 1
            IsPOCommodity = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~71~63")) > 0
            '------------------------------------------------------------------
            ' ====================================================================================

            ' ======== Load Details ==============================================================
            strValue = ""
            If IsShipTo Then
                strValue = " Inner Join QRPOItemShipToDtl QRShp on QRShp.QRPOItemDtlID = QRP.pRowID "
            End If
            '----- Item Details -----------------------------------------------
            strQry = " Select Distinct ISNULL(InvItem.pRowID,'') as pRowID, InvItem.PoItemHdrID, InvItem.ShippedQty, " & _
                " /* Price = (Case ISNULL(InvItem.Price,0) When 0 Then InvItem.NetPrice Else ISNULL(InvItem.Price,0) End) , */ ISNULL(BoSet.Price,0) As Price, " & _
                " InvItem.DiscountPer, InvItem.DiscountAmt, BoSet.Price As NetPrice, (InvItem.ShippedQty*BoSet.Price) as NetValue, ISNULL(BoSet.Price,0) As AvgPrice, " & _
                " ISNULL(BOHdr.pRowID,'') as POID,  " & _
                " ISNULL(BOHdr.BuyerPONo,'') + (CASE ISNULL(BOHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(BOHdr.RevisionNumber,'') END) AS BuyerPONo, " & _
                " ISNULL(BOHdr.IIPoNo,'') AS IIPoNo, " & _
                " InvItem.MRApproval, ISNULL(BOHdr.MRTeam,'') As MRTeam, ISNULL(shMR.UserName,'') as MR, " & _
                " ISNULL(BOSet.pRowID,'') As POItemHdrRowID, ISNULL(BOSet.ItemID,'') As ItemID, " & _
                " ISNULL(SetItem.ItemNo,'') As ItemNo, ISNULL(SetItem.ItemDescr,'') As ItemDescr, ISNULL(BOSet.ItemSet,'') As ItemSet, " & _
                " ISNULL(InvItem.ItemDescr,'') As InvItemDescr, " & _
                " ISNULL(gdQuota.MainDescr,'')AS QCatgDescr, ISNULL(gdComposition.MainDescr,'')AS ComposDescr, " & _
                " ISNULL(BOSet.CustomerItemRef,'') As CustomerItemRef,  ISNULL(BOSet.VendorItemRef,'') As VendorItemRef,  ISNULL(BOSet.UPCNo,'') As UPCNo, " & _
                " ISNULL(BOSet.CustomerItemDescr,'') As CustomerItemDescr, ISNULL(ISNULL(BOSet.SizeGroupID , SetItem.SizeGroupID),'') as SizeGroupID, " & _
                " ISNULL(BOSet.ColorID,'') as ColorID, ISNULL(GenColor.MainDescr,'') as Color, " & _
                " ISNULL(" & IIf(IsShipTo, "BOSet2.OrderQty", "BOSet.Qty") & ",0) As OrderQty, " & _
                " ISNULL(BOSet.Price,0) As PricePerUnit, " & _
                " BOSet.DeliveryDt, BOSet.ConfirmDelDt, ISNULL(BOSet.ShipTargetDt,BOSet.ConfirmDelDt) As ShipTargetDt, " & _
                " BOSet.ExFactory, BOSet.ExtendedDt, BOSet.InDCDate, BOSet.InStoreDate, " & _
                " ISNULL((Select Count(*) From POItemHdrDeliveryExtension DlyExtn " & _
                "                   Where DlyExtn.POItemHdrID = BOSet.pRowID),0) As NoOfExtension, " & _
                " ISNULL(BOSet.ExtendedDt,BOSet.ConfirmDelDt) As LatestDelDt, " & _
                " ISNULL(BOSet.ETD,ISNULL(BOSet.ExtendedDt,BOSet.ConfirmDelDt)) As ETD, " & _
                " BOHdr.status as POStatus, BOSet.Status as ItemStatus, BOHdr.OrderType, " & _
                " POItemStatus = dbo.fnPOItemStatus(BOHdr.Status, BOSet.Status, " & IIf(IsPOApprovalEnabled, 1, 0) & "), " & _
                " ISNULL(gdPOLevel.MainDescr,'') As POLevelDescr, ISNULL(GenPrjName.MainDescr,'') as ProjectNameDescr, ISNULL(GenPOCatg.MainDescr,'') as POCategoryDescr, " & _
                " ISNULL(BOSet.ShipModeID,'') As ShipViaID, ISNULL(gdShipVia.MainDescr, '') ShipVia, ISNULL(shp.MainDescr,'') As ShipmentTerm, " & _
                " ISNULL(BOSet.PortofLoadingID,'') As PortofLoadingID, ISNULL(gdPortLoad.MainDescr, '') PortofLoading, " & _
                " ISNULL(BOSet.PortofDischargeID,'') As PortofDischargeID, ISNULL(gdPortDischarge.MainDescr, '') PortofDischarge, " & _
                " ISNULL(BOSet.Destination,'') As FinalDestinaton, " & _
                " ISNULL(BOHdr.ShipTo,'') As ShipTo, ISNULL(AssoAddShip.DisplayName,'') as ShipToDescr, " & _
                " ISNULL(BOHdr.BillTo,'') As BillTo, ISNULL(AssoAddBill.DisplayName,'') as BillToDescr, " & _
                " " & _
                " ISNULL(Cust.DisplayName,'') As Customer, ISNULL(AssoBuy.DisplayName,'') As BuyerName, ISNULL(Dept.MainDescr,'') as Department, " & _
                " ISNULL(Ven.DisplayName,'') As Vendor, ISNULL(Mer.DisplayName,'') As VendorContact, " & _
                " ISNULL(Team.TeamDescr,'') as Team, ISNULL(teamCo.UserName,'') As TeamCoOrdinator, " & _
                " ISNULL(umLR.UserName,'') as LR, " & _
                " ISNULL(umQR.UserName,'') as QR,isnull(Bohdr.ShipmentTerms,'')ShipmentTerms, " & _
                " ISNULL(umQPA.UserName,'') as QPA, " & _
                " CurrDescr = (Case When ISNULL(GenC.Abbrv,'') = '' Then ISNULL(GenC.MainDescr,'') Else ISNULL(GenC.Abbrv,'') End), " & _
                " ISNULL(GenPay.MainDescr,'') As PayTermDescr, ISNULL(GenP.MainDescr,'') As PriceTermDescr, ISNULL(GenSea.MainDescr,'') As SeasonDescr, " & _
                " " & _
                " ISNULL((Select SUM(IPD.ShippedQty) As ShippedTD " & _
                "       From VendorInvPODtl IPD " & _
                "       Inner Join VendorInvHdr IPH on IPH.pRowID = IPD.InvHdrID And IPH.Status in ('00', '20') " & _
                "         	    " & IIf(IsShipTo, "And IPH.ShipTo = VendorInvHdr.ShipTo", "") & " " & _
                "       Where IPD.PoItemHdrID = InvItem.PoItemHdrID And IPD.InvHdrID <> InvItem.InvHdrID),0) as ShippedTD, " & _
                " (Select Max(TBL.InspectionDt) As InsptDt From POItemDtl QRPO " & _
                "           Left Join (Select QRP.POItemDtlRowID, QRH.InspectionDt " & _
                "	                    From QRPOItemDtl QRP " & _
                "	                    Inner Join QRFeedbackhdr QRH on QRH.pRowID = QRP.QRHdrID " & _
                "		                And QRH.ActivityID = 'SYS0000003' And QRH.Status in ('40','45','50')) TBL " & _
                "		        On TBL.POItemDtlRowID = QRPO.pRowID " & _
                "	        Where QRPO.POItemHdrID = BOSet.pRowID) As GoodInspectedOn, " & _
                " ISNULL((Select MIN(ISNULL(tbl.AcceptedQty,0) / (Case When QRPO.QtySet <= 0 Then 1 Else QRPO.QtySet End)) As AcceptedSetQty " & _
                " 	    From POItemDtl QRPO " & _
                " 	    Left Join (Select QRP.POItemDtlRowID, Sum(" & IIf(IsShipTo, "QRShp", "QRP") & ".AcceptedQty) As AcceptedQty " & _
                "                   From QRPOItemDtl QRP " & _
                " 		            Inner Join QRFeedbackhdr QRH on QRH.pRowID = QRP.QRHdrID " & _
                "                           And QRH.ActivityID = 'SYS0000003' And QRH.Status in ('40','45','50') " & _
                " 		            " & IIf(IsShipTo, "Inner Join QRPOItemShipToDtl QRShp on QRShp.QRPOItemDtlID = QRP.pRowID And QRShp.ShipToID = '" & Trim(dtHdr.Rows(0).Item("ShipTo")) & "' ", "") & " " & _
                "               Group by QRP.POItemDtlRowID) tbl On tbl.POItemDtlRowID = QRPO.pRowID " & _
                " 	    Where QRPO.POItemHdrID = BOSet.pRowID),0) As InspectedTD, " & _
                " ISNULL((" & POFxn.GetAssoLRTeamMode("VendorInvHdr", CommonFxn.User.ID, "InvItem") & "),'-1') As TeamMode, " & _
                " 0 As RemoveFlag,'' as InspectionDate, shMR.AutoApprove, BOSet.CBM, BOSet.Weight, BOSet.WeightUnit, " & _
                " dbo.GetInvoicePOCommodities(InvItem.pRowID) As CommodityDtl, " & _
                " (Select ISNULL(Sum(Weight),0.000) From VendorInvPOCommodities Where InvPODtlID = InvItem.pRowID ) As CommWeight, " & _
                " (Select ISNULL(Sum(Price),0.00) From VendorInvPOCommodities Where InvPODtlID = InvItem.pRowID ) As CommPrice, " & _
                " '' As DelayRemarks " & _
                " From VendorInvPODtl InvItem " & _
                " Inner Join VendorInvHdr On VendorInvHdr.pRowID = InvItem.InvHdrID " & _
                " Inner Join POItemHdr BOSet On BOSet.pRowID = InvItem.PoItemHdrID " & _
                " Inner Join POHdr BOHdr On BOHdr.pRowID = BOSet.POID "    ' by vijay added BOHdr.shipmentTerm 22-05-2015
            If IsShipTo Then
                strQry &= " Inner Join POItemHdrShipToDtl BOSet2 on BOSet2.POItemHdrID = BOSet.pRowID " & _
                    " And BOSet2.ShipToID = '" & Trim(dtHdr.Rows(0).Item("ShipTo")) & "' "
            End If
            strQry &= " Inner Join AssoHeader Cust On Cust.pRowID = BOHdr.CustomerID " & _
                " Inner Join AssoHeader Ven On Ven.pRowID = BOHdr.VendorID " & _
                " Left Join AssoContact AssoBuy On AssoBuy.pRowID = BOHdr.BuyerID " & _
                " Left Join AssoDepartment BuyDept On BuyDept.AssoMainID = Cust.AssociateTypeID And BuyDept.AssoID = Cust.pRowID And BuyDept.pRowID = BOHdr.DeptID " & _
                " Left Join GenMst Dept On Dept.pGenRowID = BuyDept.DeptID " & _
                " Left Join AssoContact Mer On Mer.pRowID = BOHdr.MerchID " & _
                " Left Join AssoAddress AssoAddShip On AssoAddShip.pRowID = BOHdr.ShipTo " & _
                " Left Join AssoAddress AssoAddBill On AssoAddBill.pRowID = BOHdr.BillTo " & _
                " " & _
                " Left Join TeamHdr Team On Team.pRowID = BOHdr.TeamID " & _
                " Left Join UserMaster teamCo On teamCo.pUserID = team.COUserID " & _
                " Left Join SubTeamHeader shMR On shMR.pRowID = BOHdr.MRTeam " & _
                " Left Join SubTeamHeader umQR on umQR.pRowID = BOHdr.QRID " & _
                " Left Join SubTeamHeader umQPA on umQPA.pRowID = BOHdr.QPAID " & _
                " Left Join SubTeamHeader umLR on umLR.pRowID = BOHdr.LRID " & _
                " " & _
                " Left Join ItemMst SetItem On SetItem.pRowID = BOSet.ItemID " & _
                " Left join GenMst GenColor On GenColor.pGenRowID = BOSet.ColorID and GenColor.GenID = '010'" & _
                " Left Join GenMst gdQuota On gdQuota.pGenRowID = SetItem.QCatgID " & _
                " Left Join GenMst gdComposition On gdComposition.pGenRowID = SetItem.ComposID " & _
                " " & _
                " Left Join GenMst GenSea On GenSea.pGenRowID = BOHdr.SeasonID " & _
                " Left Join GenMst GenC On GenC.pGenRowID = BOHdr.CurrencyID " & _
                " Left Join GenMst GenP On GenP.pGenRowID = BOHdr.PriceTermID " & _
                " Left Join GenMst GenPay On GenPay.pGenRowID = BOHdr.PaymentID " & _
                " Left Join GenMst shp On shp.pGenRowID = BOHdr.ShipmentTerms " & _
                " Left join GenMst gdShipVia On gdShipVia.pGenRowID = BOSet.ShipModeID " & _
                " Left join GenMst gdPortLoad On gdPortLoad.pGenRowID = BOSet.PortofLoadingID " & _
                " Left join GenMst gdPortDischarge On gdPortDischarge.pGenRowID = BOSet.PortofDischargeID " & _
                " Left Join GenMst gdPOLevel On gdPOLevel.GenID='350' And gdPOLevel.pGenRowID = BOHdr.POLevelID " & _
                " Left Join GenMst GenPrjName On GenPrjName.pGenRowID = BOHdr.ProjectName " & _
                " Left Join GenMst GenPOCatg On GenPOCatg.pGenRowID = BOHdr.POCatgID " & _
                " Where InvHdrID = '" & Trim(strAssiInvID) & "' " & _
                " Order By ISNULL(InvItem.pRowID,'') "
            '----- Packaging Details ------------------------------------------
            strQry &= "          " & Chr(253) & "            " & _
                " Select pRowID,'' as POItemDtlID,''as POItemDtlIDDesc,'' as ItemSizeID,'' as ItemSizeIDDesc, SeqNo, CarDemLength, CarDemWidth, CarDemheight, " & _
                " NoOfCarton, CBMPerCarton, GrossWtPerCarton, NetWtPerCarton, " & _
                " (convert(money,NoOfCarton) * convert(money,CBMPerCarton)) As TotalCBM, " & _
                " (convert(money,NoOfCarton) * convert(money,GrossWtPerCarton)) As TotalGrossWt, " & _
                " (convert(money,NoOfCarton) * convert(money,NetWtPerCarton)) As TotalNetWt,  " & _
                " PerCartonSeries, PerCartonSeries1, PerCartonSeries2, " & _
                " 0 as RemoveFlag, 0 as recDirty, pRowID As AssoPackID " & _
                " From VendorInvPack InvP" & _
                " Where InvHdrID = '" & Trim(strAssiInvID) & "' " & _
                " Order By SeqNo, pRowID "
            '------------------------------------------------------------------
            '----- Size Break-up ----------------------------------------------
            strQry &= "          " & Chr(253) & "            " & _
                " Select invDtl.pRowID As InvPODtlID, InvSzDtl.SizeID, InvSzDtl.ShippedQty, ISNULL(iHdr.Price,0) As Price " & _
                " From VendorInvPODtl invDtl " & _
                " Inner Join poItemHdr iHdr on iHdr.pRowId=InvDtl.PoItemHdrID " & _
                " Inner Join VendorInvPOSizeDtl InvSzDtl on InvSzDtl.InvPODtlID = invDtl.pRowID " & _
                " Where invDtl.InvHdrID = '" & Trim(strAssiInvID) & "' "
            '------------------------------------------------------------------

            ' -- Load Tax Details ---------------------------------------------
            strQry &= " " & Chr(253) & " " & _
                " Select InvTax.pRowID, InvTax.ComponentID, ISNULL(gdTax.MainDescr,'') as ComponentDescr, " & _
                " InvTax.ComponentValueModified, InvTax.ComponentFormula, InvTax.ComponentPage, " & _
                " InvTax.ComponentValue, InvTax.InvoiceValue " & _
                " From VendorInvTaxDtl InvTax " & _
                " Left Join GenMst gdTax On gdTax.pGenRowID = InvTax.ComponentID " & _
                " Where InvTax.InvHdrID ='" & Trim(strAssiInvID) & "' "
            '------------------------------------------------------------------
            ' -- Load Form Types ----------------------------------------------
            strQry &= "     " & Chr(253) & "            " & _
                " Select pGenRowID, MainDescr From GenMst " & _
                " Where GenID = '465' Order By MainDescr "
            '------------------------------------------------------------------
            ' -- Load Commodity Details ---------------------------------------
            'strQry &= "     " & Chr(253) & "            " & _
            '    " Select pGenRowID, MainDescr From GenMst " & _
            '    " Where GenID = '465' Order By MainDescr "
            '------------------------------------------------------------------
            ' -- Load PO Commitment -------------------------------------------
            strQry &= "     " & Chr(253) & "            " & _
                " Select DISTINCT BOSet.POID, ISNULL(CommitNow ,0) As CommitNow " & _
                " FROM VendorInvPODtl InvItem " & _
                " Inner Join POItemHdr BOSet On BOSet.pRowID = InvItem.PoItemHdrID " & _
                " Inner Join POHdr BOHdr On BOHdr.pRowID = BOSet.POID " & _
                " Left Join ClaimPOCommitmentDtl ClaimCommit On ClaimCommit.POID = BOHdr.pRowID " & _
                " Where InvItem.InvHdrID = '" & Trim(strpRowID) & "'"

            strQry &= "     " & Chr(253) & "            "
            '" select VIPIDtl.pRowID, VIPIDtl.LocID, VIPIDtl.InvPackHdrID, VIPIDtl.InvPOItemDtlID, VIPIDtl.InvPOSizeDtlID, " & _
            '" VIPIDtl.QtyPerCarton, VIPIDtl.NetWeight, VIPIDtl.recDirty, VIPIDtl.recEnable, VIPIDtl.recAdduser, VIPIDtl.recAddDt, " & _
            '" VIPIDtl.recUser, VIPIDtl.recDt, VIPIDtl.EDIDt, VIPIDtl.ColorID from  VendorInvPackPOItemDtl VIPIDtl " & _
            '" Left join VendorInvPOSizeDtl VIPSDtl on VIPIDtl.InvPOSizeDtlID=VIPSDtl.ProwId " & _
            '" Left join VendorInvPoDtl VInPoDtl on  VInPoDtl.ProwId=VIPSDtl.InvPoDtlId " & _
            '" Left join VendorInvHdr VInvHdr on VInvHdr.PRowID=VInPoDtl.InvHdrID " & _
            '" Left join VendorInvPack VInvPack on VInvPack.InvHdrID=VInvHdr.PRowID " & _
            '" where VInvHdr.ProwID='" & Trim(dtHdr.Rows(0).Item("AssoInvID")) & "'"

            strQry &= " Select v.pRowID As PackID, itmDtl.pRowID As InvPODtlID, v.InvHdrID, ISNULL(thisPack.QtyPerCarton,0) As QtyPerCarton, " & _
                " Isnull(thisPack.ColorID,'') ColorID, ISNULL(thisPack.NetWeight,0) As NetWeight, sz.SizeID, itmDtl.POItemHdrID, thisPack.recEnable " & _
                " From VendorInvPackPOItemDtl thisPack " & _
                " Inner Join VendorInvPoDtl itmDtl On itmDtl.pRowID = thisPack.InvPOItemDtlID " & _
                " Left Join VendorInvPOSizeDtl sz On sz.pRowID = thisPack.InvPOSizeDtlID And sz.InvPODtlID = itmDtl.pRowID " & _
                " Left Join VendorInvPack v On v.pRowID = thisPack.InvPackHdrID " & _
                " Where v.InvHdrID = '" & Trim(dtHdr.Rows(0).Item("AssoInvID")) & "' "

            strQry &= " Select * " & _
                " From VendorInvPack InvP " & _
                " Where InvHdrID = '" & Trim(strAssiInvID) & "' " & _
                " Order By SeqNo, pRowID "
            '------------------------------------------------------------------

            DataSet = CommonFxn.GetData(strQry)
            dtItemDtl = DataSet.Tables(0)
            dtPack = DataSet.Tables(1)
            dtSize = DataSet.Tables(2)
            dtTax = DataSet.Tables(3)
            dtFormType = DataSet.Tables(4)
            dtCommitNow = DataSet.Tables(5)
            dtPackPOItemDtl = DataSet.Tables(6)
            dtPackAsso = DataSet.Tables(7)
            ' ====================================================================================


            '----- Get LC No. -------------------------------------------------
            If dtItemDtl.Rows.Count > 0 And dtHdr.Rows(0).Item("LCNo") = "" Then
                dtHdr.Rows(0).Item("LCNo") = GetLCNo(strpRowID)
            End If
            '------------------------------------------------------------------

            dtHdr.Rows(0).Item("IsDBKCorrect") = CheckIfDBKInfoIsComplete(strpRowID)

            ' ---- Set Mode ----------------------------------------------------
            Dim blnApprove, blnDelete As Boolean

            ''blnApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020")
            'blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")
            'blnItemRelation = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "085")
            ' blnInspectedQty = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "017")
            blnUploadBL = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "026")
            'If InStr("--20--50--", "-" & Format(Val(dtHdr.Rows(0).Item("Status")), "00") & "-") > 0 _
            '        Or Val(dtHdr.Rows(0).Item("TeamMode")) > 0 _
            '        Or Trim(dtHdr.Rows(0).Item("AWBNo")) <> "" Then
            '    intMode = 0
            'Else
            intMode = IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011"), 2, 0)
            'End If
            ' ------------------------------------------------------------------


            '----- Load Combo -------------------------------------------------
            If Not Page.IsPostBack Then
                FrontObject.FillSubTeam(cboLR, "'02'", "", "", IIf(Trim(strpRowID) = "", CommonFxn.User.ID, ""))
                FrontObject.FillGenDef(cboShipvia, "175", "", "", "")
                FrontObject.FillGenDef(cboCurrency, "180", "Case Abbrv When '' Then MainDescr Else Abbrv End", "", "")
                FrontObject.FillGenDef(cboPayment, "170", "", "", "")
                FrontObject.FillGenDef(cboPOLogStatus, "370", "", "", "[not selected]", "pGenRowID")
                FrontObject.FillDropDown(cboShipping, "N.A~0|Free~1|DBK~2|Duitable~3|DEPB~4")
                FrontObject.FillGenDef(cboShipmentTerm, "160", "", "", "[Not Selected]") ' by vijay 22-05-2015
                If intPOTypeID > 50 Then
                    FrontObject.FillAssociateAddress(cboShipTo, "91", dtHdr.Rows(0).Item("CompanyID"), "AddrType < 30", "[Not Selected]")
                    FrontObject.FillAssociateAddress(cboBillTo, "91", dtHdr.Rows(0).Item("CompanyID"), "AddrType < 30", "[Not Selected]")
                    FrontObject.FillAssociateAddress(cboNotifyParty, "91", dtHdr.Rows(0).Item("CompanyID"), "", "[Not Selected]")
                    FrontObject.FillAssociateAddress(cboCustomerBank, "91", dtHdr.Rows(0).Item("CompanyID"), "AddrType = 35", "[Not Selected]")
                Else
                    FrontObject.FillAssociateAddress(cboShipTo, "01", dtHdr.Rows(0).Item("CustomerID"), "AddrType < 30", "[Not Selected]")
                    FrontObject.FillAssociateAddress(cboBillTo, "01", dtHdr.Rows(0).Item("CustomerID"), "AddrType < 30", "[Not Selected]")
                    FrontObject.FillAssociateAddress(cboNotifyParty, "01", dtHdr.Rows(0).Item("CustomerID"), "", "[Not Selected]")
                    FrontObject.FillAssociateAddress(cboCustomerBank, "01", dtHdr.Rows(0).Item("CustomerID"), "AddrType = 35", "[Not Selected]")
                End If

                If intPOTypeID < 20 Or intPOTypeID > 50 Then
                    FrontObject.FillAssociateAddress(cboVendorBank, "02", dtHdr.Rows(0).Item("VendorID"), "AddrType = 35", "[Not Selected]")
                Else
                    FrontObject.FillAssociateAddress(cboVendorBank, "91", dtHdr.Rows(0).Item("CompanyID"), "AddrType = 35", "[Not Selected]")
                End If
            End If
            ' ------------------------------------------------------------------

            ' ----- Set Combo --------------------------------------------------
            If Not Page.IsPostBack Then
                FrontObject.FindDropDown(cboLR, dtHdr.Rows(0).Item("LRID"))
                FrontObject.FindDropDown(cboPOLogStatus, dtHdr.Rows(0).Item("POLogStatusID"))
                FrontObject.FindDropDown(cboShipping, dtHdr.Rows(0).Item("ShippingBill"))

                FrontObject.FindDropDown(cboShipvia, dtHdr.Rows(0).Item("ShipVia"))
                FrontObject.FindDropDown(cboCurrency, dtHdr.Rows(0).Item("CurrencyID"))
                FrontObject.FindDropDown(cboPayment, dtHdr.Rows(0).Item("PaymentID"))
                FrontObject.FindDropDown(cboShipTo, dtHdr.Rows(0).Item("ShipTo"))
                FrontObject.FindDropDown(cboBillTo, dtHdr.Rows(0).Item("BillTo"))

                FrontObject.FindDropDown(cboNotifyParty, dtHdr.Rows(0).Item("NotifyPartyID")) 'dtItemDtl.Rows(0).Item("ShipmentTerms")
                FrontObject.FindDropDown(cboCustomerBank, dtHdr.Rows(0).Item("CustomerBankID"))
                If dtItemDtl.Rows.Count > 0 Then
                    FrontObject.FindDropDown(cboShipmentTerm, (IIf(DBNull.Value.Equals(dtHdr.Rows(0).Item("ShipmentTerms")), dtItemDtl.Rows(0).Item("ShipmentTerms"), IIf(dtHdr.Rows(0).Item("ShipmentTerms").ToString.Length > 0, dtHdr.Rows(0).Item("ShipmentTerms").ToString, "0"))))
                Else
                    FrontObject.FindDropDown(cboShipmentTerm, "0")
                End If
                FrontObject.FindDropDown(cboVendorBank, dtHdr.Rows(0).Item("VendorBankID"))
            End If
            ' ------------------------------------------------------------------

            IsInvoiceCurrencyForex = False
            If intPOTypeID <> 26 And intPOTypeID <> 76 Then
                IsInvoiceCurrencyForex = dtHdr.Rows(0).Item("CurrencyID") <> CommonFxn.GetDefaultCurrency(CommonLayer.Common.CurrencyType.Local, CommonLayer.Common.ValueType.ID)
            End If

            'cboLR.Enabled = intMode > 0 And cboLR.Items.Count > 1
            cboLR.Visible = Trim(strpRowID) = "" And intMode > 0 And cboLR.Items.Count > 1

            cboShipvia.Visible = intMode > 0 And cboShipvia.Items.Count > 1
            cboShipTo.Visible = intMode > 0 And cboShipTo.Items.Count > 1 And Not IsShipTo
            cboBillTo.Visible = intMode > 0 And cboBillTo.Items.Count > 1
            cboNotifyParty.Visible = intMode > 0 And cboNotifyParty.Items.Count > 1
            cboCustomerBank.Visible = intMode > 0 And cboCustomerBank.Items.Count > 1
            cboVendorBank.Visible = intMode > 0 And cboVendorBank.Items.Count > 1
            cboShipping.Visible = intMode > 0 And cboShipping.Items.Count > 1
            cboPOLogStatus.Visible = intMode > 0 And cboPOLogStatus.Items.Count > 1

            cboCurrency.Enabled = intMode > 0 And cboCurrency.Items.Count > 1
            cboPayment.Visible = intMode > 0 And cboPayment.Items.Count > 1
            cboShipmentTerm.Visible = intMode > 0 And cboShipmentTerm.Items.Count > 1 ' by vijay 22-05-2015

            '-----------------------------------------
            btnSubmit.Visible = intMode > 0 And cboLR.Items.Count > 0
            'btnDelete.Visible = intMode > 0 And cboLR.Items.Count > 0 And blnDelete
            'btnCancel.Visible = Trim(strpRowID) <> "" And intMode > 0 And blnApprove

            btnRework.Visible = (Trim(strpRowID) <> "" And blnApprove And Val(dtHdr.Rows(0).Item("Status")) > 0 _
                And (Trim(dtHdr.Rows(0).Item("AWBNO")) = "" Or Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~71~52")) = 1) _
                And IsDBNull(dtHdr.Rows(0).Item("CommissionDt")))

            btnMRApproval.Visible = False
            '-----------------------------------------

            Dim blnCanReady As Boolean
            ' blnCanReady = Trim(strpRowID) <> "" And intMode > 0 And blnApprove _
            ' And dtItemDtl.Rows.Count > 0 _
            ' And dtItemDtl.Select("MRApproval is null").Length < 1 _
            ' And dtHdr.Rows(0).Item("vInvoiceValue") > 0 _
            ' And (dtHdr.Rows(0).Item("TotalNoCarton") > 0 Or Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~71~52")) = 1)

            If blnCanReady Then
                If blnShowPackDetails And dtHdr.Rows(0).Item("ContainerInfo") > 0 Then
                    blnCanReady = dtPack.Rows.Count > 0 And Not blnPackingPending
                End If
            End If
            btnReady.Visible = False
            Return True
        End Function
        Private Function GetLCNo(ByVal strInvoiceID As String) As String
            strQry = "Select InvPO.pRowID, BOHdr.LCNo  " & _
                 " From  InvoicePODtl InvPO " & _
                 " Inner Join POItemHdr BOSet On BOSet.pRowID = InvPO.PoItemHdrID " & _
                 " Inner Join POHdr BOHdr On BOHdr.pRowID = BOSet.POID " & _
                 " Where InvPO.InvHdrID = '" & Trim(strpRowID) & "' " & _
                 "          And InvPO.pRowID=(select min(pRowid)   From  InvoicePODtl   " & _
                 "                      Where InvHdrID = '" & Trim(strpRowID) & "' ) "
            DataSet = CommonFxn.GetData(strQry)
            If DataSet.Tables(0).Rows.Count > 0 Then Return DataSet.Tables(0).Rows(0).Item("LCNo")
            Return ""
        End Function
        Private Function CheckIfDBKInfoIsComplete(ByVal strInvoiceID As String) As Int16
            strQry = "Select Count(*) " & _
                 " From  InvoicePODtl InvPO " & _
                 " Inner Join POItemHdr On POItemHdr.pRowID = InvPO.POItemHdrID " & _
                 " Inner Join POItemDtl On POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                 " Where InvPO.InvHdrID = '" & Trim(strpRowID) & "' " & _
                 "          And POItemDtl.DBKCommodityID is null "
            DataSet = CommonFxn.GetData(strQry)
            Return IIf(DataSet.Tables(0).Rows(0).Item(0) > 0, 0, 1)
        End Function
        Private Sub BuildDocMenu()
            mnuDocPrint.DisplayVisible = Trim(strpRowID) <> "" And Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~14")) < 1
            If Not mnuDocPrint.DisplayVisible Then Exit Sub

            Dim strSql, strWhere As String

            ' --- Build Where Clause ------------------------
            strWhere = ""
            If dtHdr.Rows(0).Item("Status") <> 20 Then
                strWhere = " And (Case When ISNUMERIC(opt.ApplicationCode) > 0 Then Convert(int, opt.ApplicationCode) Else 9 End) < 1 "
            ElseIf Trim(dtHdr.Rows(0).Item("AWBNO")) = "" Then
                strWhere = " And (Case When ISNUMERIC(opt.ApplicationCode) > 0 Then Convert(int, opt.ApplicationCode) Else 9 End) < 4 "
            ElseIf IsDBNull(dtHdr.Rows(0).Item("VesselActETD")) Then
                strWhere = " And (Case When ISNUMERIC(opt.ApplicationCode) > 0 Then Convert(int, opt.ApplicationCode) Else 9 End) < 5 "
            End If
            If dtHdr.Rows(0).Item("ICFormat") < 1 Then
                strWhere &= " And  Not (opt.Param like 'INSPCERT%') "
            ElseIf dtHdr.Rows(0).Item("ICFormat") < 2 Then
                strWhere &= " And  Not (opt.Param like 'INSPCERT1%') "
                strWhere &= " And  Not (opt.Param like 'INSPCERT2%') "
            ElseIf dtHdr.Rows(0).Item("ICFormat") < 3 Then
                strWhere &= " And  Not (opt.Param like 'INSPCERT0') "
            End If
            If Not IsPackingApplicable Then
                strWhere &= " And  Not (opt.Param like 'PACKLIST%') "
                ' strWhere &= " And opt.Param <> 'PACKLISTCARTON' And opt.Param <> 'PACKLISTCONS' "
            End If
            ' -----------------------------------------------

            ' --- Load Doc List -----------------------------
            strSql = "Select 1 As id, Convert(int, null) As Parent_ID, " & _
                " Convert(varchar(255), 'Print') As Title, Convert(varchar(255), '') As URL, Convert(varchar(255), '') As Image, 0 As Sequence " & _
                " Where 1=1 " & _
                "           UNION               " & _
                " Select Convert(int, Substring(opt.OptionID,7,3)) As id, 1 As Parent_ID, " & _
                " Title = (Case lTrim(rTrim(opt.MoreDetails)) When '' Then lTrim(rTrim(opt.OptionName)) Else lTrim(rTrim(opt.MoreDetails)) End), " & _
                " 'javascript:PrintDOC('''+opt.Param+''','+Str(opt.OpenMode,1)+',''INV'')' As URL, " & _
                " Convert(varchar(255), '') As Image, Convert(int, Substring(opt.OptionID,7,3)) As Sequence " & _
                " From OptionTable opt " & _
                " Inner Join UserRight ur on ur.UserID = '" & CommonFxn.User.ID & "' And ur.OptionID = opt.OptionID " & _
                " Where opt.ParentID Like '900081000' And opt.Applicability = 'F' " & strWhere & " " & _
                " Order by ID "
            DataSet = CommonFxn.GetData(strSql)
            ' -----------------------------------------------

            ' --- Reload If Single Option -------------------
            If DataSet.Tables(0).Rows.Count = 2 Then
                strSql = "Select Convert(int, Substring(opt.OptionID,7,3)) As id, Convert(int, null) As Parent_ID, " & _
                    " Title = (Case lTrim(rTrim(opt.MoreDetails)) When '' Then lTrim(rTrim(opt.OptionName)) Else lTrim(rTrim(opt.MoreDetails)) End), " & _
                    " 'javascript:PrintDOC('''+opt.Param+''','+Str(opt.OpenMode,1)+',''INV'')' As URL, " & _
                    " Convert(varchar(255), '') As Image, 0 As Sequence " & _
                    " From OptionTable opt " & _
                    " Inner Join UserRight ur on ur.UserID = '" & CommonFxn.User.ID & "' And ur.OptionID = opt.OptionID " & _
                    " Where opt.ParentID Like '900081000' And opt.Applicability = 'F' " & strWhere & " " & _
                    " Order by ID "
                DataSet = CommonFxn.GetData(strSql)
            End If
            ' -----------------------------------------------

            ' --- Clear Menu --------------------------------
            mnuDocPrint.Items.Clear()
            ' -----------------------------------------------
            Dim c1MenuItem As New C1MenuItem
            ' -----------------------------------------------
            ' -----Submit------------------------------------
            'If btnSubmit.Visible Then
            '    c1MenuItem = FrontObject.CreateC1MenuItem(0, "Update", "javascript:callSubmit(" & Chr(34) & btnSubmit.ClientID & Chr(34) & ",0)")
            '    mnuDocPrint.Items.Add(c1MenuItem)
            'End If

            If btnSubmit.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, "Update", "javascript:callSubmit(" & Chr(34) & btnSubmit.ClientID & Chr(34) & ",0)")
                mnuDocPrint.Items.Add(c1MenuItem)
            Else
                If CommonFxn.CodeGenerationLogic.IsFeedable("71") Then
                    btnUpdateInvoice.Visible = True
                    blnUpdateinvoiceNoTMerch = True
                End If

            End If
            ' -----------------------------------------------
            ' ------Delete-----------------------------------
            If btnDelete.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, "Delete", "javascript:ClickServerSizeButton(" & Chr(34) & btnDelete.ClientID & Chr(34) & ")")
                mnuDocPrint.Items.Add(c1MenuItem)
            End If
            ' -----------------------------------------------
            ' ------Cancel-----------------------------------
            If btnCancel.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, "Cancel", "javascript:ClickServerSizeButton(" & Chr(34) & btnCancel.ClientID & Chr(34) & ")")
                mnuDocPrint.Items.Add(c1MenuItem)
            End If
            ' -----------------------------------------------
            ' ------Ready---------------------------------
            If btnReady.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, "Ready", "javascript:callSubmit(" & Chr(34) & btnReady.ClientID & Chr(34) & ",1)")
                mnuDocPrint.Items.Add(c1MenuItem)
            End If
            ' -----------------------------------------------
            ' ------Rework--------------------------------
            If btnRework.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, "Rework", "javascript:ClickServerSizeButton(" & Chr(34) & btnRework.ClientID & Chr(34) & ")")
                mnuDocPrint.Items.Add(c1MenuItem)
            End If
            ' -----------------------------------------------
            ' --- Tab / Classic View ---------------------------
            If (CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~56") = 1) Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, IIf(IsTabView = 0, "Tab View", "Classic View"), "javascript:SetTabViewConfig(" & Chr(34) & "INVOICEENTRY" & Chr(34) & ",this,true);")
                mnuDocPrint.Items.Add(c1MenuItem)
            End If
            ' --------------------------------------------------
            'If btnMRApproval.Visible Then
            '    c1MenuItem = FrontObject.CreateC1MenuItem(0, "Approve", "javascript:ClickServerSizeButton(" & Chr(34) & btnMRApproval.ClientID & Chr(34) & ")")
            '    mnuDocPrint.Items.Add(c1MenuItem)
            'End If

            ' --- Fill Menu with Document List ---------------
            FrontObject.CreateC1Menu(mnuDocPrint, DataSet.Tables(0).DefaultView(), False)

            ' -----------------------------------------------
            mnuDocPrint.DisplayVisible = DataSet.Tables(0).Rows.Count > 0

            mnuDocPrint.ClickToOpen = CBool(CommonFxn.User.ScreenType)

        End Sub
#End Region

#Region " Display Item Details "
        Public Sub DisplayItemDetails()
            If dtHdr.Rows(0).Item("pRowID") = "" Or IsNothing(dtItemDtl) Then Exit Sub

            Dim j, intTotalMRApprovalApplicable, intDelayInDays As Integer
            Dim TotalCbm, TotalWeight As Double
            Dim blnMRApprovalApplicable, blnApprove, blnPrice, blnInspectedTD, blnSizeBreakUP, blnSizeWisePrices, blnIsPODelayed As Boolean
            Dim strPOID, strValue, strValue2, strSizeAnchor, strPORef, strItemRef, strTooltip, strItemBody, strBuyerPONo, strPONo As String
            Dim dr() As DataRow

            blnApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020")
            blnPrice = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "031")
            blnInspectedTD = Val(dtHdr.Rows(0).Item("POType")) < 20 And CommonFxn.GetValidationValue(38) = 0

            Dim intExShowNoShow As FrontCommon.FormContentShow

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "ItemDetails")
            ' == Put Table Title ======================================================================================
            Response.Write("<table name='exHdrItemDetails' id='exHdrItemDetails' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")

            Response.Write("<tr class='silver' height='20'>")
            Response.Write("<td nowrap width='1%' align='left' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "ItemDetails" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgItemDetails' id='exImgItemDetails' />")
            Response.Write("&nbsp;<a id='ItemDetails' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "ItemDetails" & Chr(34) & ")'>")
            Response.Write("Item Details")
            If dtItemDtl.Rows.Count > 0 Then Response.Write(" [" & Format(dtItemDtl.Rows.Count, "##,##0") & "]")
            Response.Write("&nbsp;")
            Response.Write("</td>")
            Response.Write("<td nowrap width='96%' colspan='1' align='left' valign='middle' class='BorderTopSilver Bold SmallCap'></td>")
            Response.Write("<td id='exItemDetails' name='exItemDetails' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' " _
                & " nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderRightWhite questions'>")
            If intMode <> 0 And cboLR.Items.Count > 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='javascript:callSubmit(" & Chr(34) & btnSubmit.ClientID & Chr(34) & ",0)'/>")
            If intMode <> 0 Then
                Response.Write("<input id='btnAddDtl' name='btnAddDtl' class='InputTopButton AncHomePage XXSmall' type='button' value='Add' onclick='javascript:OpenDtlHelp()' style='40px; height: 20px' />")
            End If
            Response.Write("&nbsp;</td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "ItemDetails" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")
            ' =========================================================================================================

            Response.Write("<tr id='exItemDetails' name='exItemDetails' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderTopWhite BorderRightSilver'>")
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            ' -- Column Heading ---------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td valign=middle align=center class='silver Bold XXSmall BorderRightWhite'>Sr.<br />No.</td>")
            Response.Write("<td valign=middle align=center class='silver Bold XXSmall BorderRightWhite'>PO No.</td>")
            Response.Write("<td colspan='2' valign=middle align=center class='silver Bold XXSmall BorderRightWhite'>")
            Response.Write("<input type='text' id='txtParam' name='txtParam' onfocus='javascript:ShowQty()' style='height:0px; width:0px' />")
            Response.Write("Item<br />Reference</td>")

            If IsPOCommodity Then Response.Write("<td valign=middle align=center class='silver Bold XXSmall BorderRightWhite'>&nbsp;</td>")

            Response.Write("<td valign=middle align=center class='silver Bold XXSmall BorderRightWhite'>Order<br />Quantity</td>")
            Response.Write("<td " & IIf(blnInspectedTD, "", "colspan='2'") & " valign=middle align=center class='silver Bold XXSmall BorderRightWhite'>Shipped<br />Till Date</td>")
            If blnInspectedTD Then Response.Write("<td valign=middle align=center class='silver Bold XXSmall BorderRightWhite'>Inspected<br />Till Date</td>")
            Response.Write("<td valign=middle align=center class='silver Bold XXSmall BorderRightWhite'>Ship Now</td>")
            Response.Write("<td valign=middle align=center class='silver Bold XXSmall BorderRightWhite'>Price</td>")
            Response.Write("<td valign=middle align=center class='silver Bold XXSmall BorderRightWhite'>Discount<br />%age</td>")
            Response.Write("<td valign=middle align=center class='silver Bold XXSmall BorderRightWhite'>Discount<br />Amount</td>")
            Response.Write("<td valign=middle align=center class='silver Bold XXSmall BorderRightWhite'>Net<br />Price</td>")
            Response.Write("<td valign=middle align=center class='silver Bold XXSmall BorderRightWhite'>Value</td>")
            If blnInspectedTD Then Response.Write("<td valign=middle align=center class='silver Bold XXSmall BorderRightWhite'>Goods <br/>Inspected On</td>")
            Response.Write("<td " & IIf(blnInspectedTD, "", "colspan='2'") & " valign=middle align=center class='silver Bold XXSmall BorderRightWhite'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "</td>")
            Response.Write("<td valign=middle align=center class='silver Bold XXSmall BorderRightWhite'>Delay</td>")
            If blnPODelayRemarks Then Response.Write("<td valign=middle align=center class='silver Bold XXSmall BorderRightWhite'>Delay Reason</td>")
            Response.Write("<td valign=middle align=center class='silver Bold XXSmall BorderRightWhite'>Voyage</td>")
            Response.Write("<td colspan='2' valign=middle align=center class='silver Bold XXSmall BorderRightWhite'>M R</td>")
            Response.Write("<td valign=middle align=center class='silver Bold XXSmall'>Remove")
            'Response.Write("<td align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver Bold XXSmall'>Select")
            Response.Write("<br /><input type='checkbox' name='chkAll' id='chkAll' value='1' onclick=CheckedId('chkRemove','chk',this.checked,true) />")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' -- Details ----------------------------------------------------------
            intTotalMRApprovalApplicable = 0 : strBuyerPONo = "" : blnIsPODelayed = False
            For j = 0 To dtItemDtl.Rows.Count - 1
                ' -- Compute Size Break-up string -----------
                blnSizeBreakUP = Trim(dtItemDtl.Rows(j).Item("SizeGroupID")) <> ""
                dr = dtSize.Select("InvPODtlID = '" & Trim(dtItemDtl.Rows(j).Item("pRowID")) & "'")
                blnSizeWisePrices = blnSizeBreakUP And dtItemDtl.Rows(j).Item("AvgPrice") <> 0 _
                    And dtItemDtl.Rows(j).Item("Price") <> dtItemDtl.Rows(j).Item("AvgPrice")
                ' -------------------------------------------
                strPONo = Trim(dtItemDtl.Rows(j).Item("BuyerPONo"))
                strPONo = Mid(strPONo, 1, 30) & IIf(Len(Trim(strPONo)) > 30, "...", "")

                ' ------ Build PO Ref -----------------------
                strPORef = IIf(Trim(strPONo) = "", Trim(dtItemDtl.Rows(j).Item("IIPONo")), Trim(strPONo))
                ' -------------------------------------------

                ' ------ Build BuyerPONo String For Inspection Certificate--------------------
                If InStr(strBuyerPONo, IIf(Trim(strPONo) = "", Trim(dtItemDtl.Rows(j).Item("IIPONo")), Trim(strPONo))) > 0 Then
                    strBuyerPONo &= IIf(Trim(strBuyerPONo) = "", "", ", ") & IIf(Trim(strPONo) = "", Trim(dtItemDtl.Rows(j).Item("IIPONo")), Trim(strPONo))
                End If
                ' ----------------------------------------------------------------------------

                ' ------ Build Item Ref ---------------------
                strItemRef = ""
                If Trim(dtItemDtl.Rows(j).Item("CustomerItemRef")) <> "" Then
                    strItemRef &= Trim(dtItemDtl.Rows(j).Item("CustomerItemRef"))
                ElseIf Trim(dtItemDtl.Rows(j).Item("ItemID")) = "" Then
                    strItemRef &= Trim(dtItemDtl.Rows(j).Item("ItemSet"))
                Else
                    If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                        strItemRef &= Trim(dtItemDtl.Rows(j).Item("ItemNo"))
                    Else
                        strItemRef &= FrontObject.removeZeros(dtItemDtl.Rows(j).Item("ItemNo"), 2)
                    End If
                End If
                If Trim(dtItemDtl.Rows(j).Item("Color")) <> "" Then strItemRef &= " (" & Trim(dtItemDtl.Rows(j).Item("Color")) & ")"
                ' -------------------------------------------

                ' ------ Build Tooltip Text --------------------------------------------------
                strItemBody = ""
                If Trim(strPONo) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " No.:</b> " & Replace(Trim(strPONo), "'", "&#39;") & "<br />"
                strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(intPOTypeID > 50, "72~31~31", "72~21~21"))) & ":</b> " & FrontObject.removeZeros(Trim(dtItemDtl.Rows(j).Item("IIPONO")), 3) & "<br />"
                strItemBody &= "<b>PO ID:</b> " & FrontObject.removeZeros(Trim(dtItemDtl.Rows(j).Item("POID")), 3) & "<br />"
                If Trim(dtItemDtl.Rows(j).Item("CustomerItemRef")) <> "" Then strItemBody &= "<b>Customer Ref:</b> " & Replace(Trim(dtItemDtl.Rows(j).Item("CustomerItemRef")), "'", "&#39;") & "<br />"
                If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                    strItemBody &= "<b>Item No:</b> " & Replace(Trim(dtItemDtl.Rows(j).Item("ItemNo")), "'", "&#39;")
                Else
                    strItemBody &= "<b>Item No:</b> " & Replace(Trim(FrontObject.removeZeros(Trim(dtItemDtl.Rows(j).Item("ItemNo")), 2)), "'", "&#39;")
                End If
                If Trim(dtItemDtl.Rows(j).Item("Color")) <> "" Then strItemBody &= " (" & Replace(Trim(dtItemDtl.Rows(j).Item("Color")), "'", "&#39;") & ")"
                strItemBody &= "<br />"
                If Trim(dtItemDtl.Rows(j).Item("CustomerItemDescr")) <> "" Then strItemBody &= "<b>Customer Item Description:</b> " & Replace(Replace(Replace(Trim(dtItemDtl.Rows(j).Item("CustomerItemDescr")), "'", "&#39;"), Chr(13), "<br />"), Chr(10), "") & "<br />"
                strItemBody &= "<br />"

                If dtItemDtl.Rows(j).Item("OrderType") > 0 Then strItemBody &= "<b>Type:</b> " & IIf(dtItemDtl.Rows(j).Item("OrderType") = 2, "Promotional", "Repeat") & "<br />"
                If Trim(dtItemDtl.Rows(j).Item("ProjectNameDescr")) <> "" Then strItemBody &= "<b>Project:</b> " & Replace(Trim(dtItemDtl.Rows(j).Item("ProjectNameDescr")), "'", "&#39;") & "<br />"
                If Trim(dtItemDtl.Rows(j).Item("POLevelDescr")) <> "" Then strItemBody &= "<b>Level:</b> " & Replace(Trim(dtItemDtl.Rows(j).Item("POLevelDescr")), "'", "&#39;") & "<br />"
                If Trim(dtItemDtl.Rows(j).Item("POCategoryDescr")) <> "" Then strItemBody &= "<b>Category:</b> " & Replace(Trim(dtItemDtl.Rows(j).Item("POCategoryDescr")), "'", "&#39;") & "<br />"
                If dtItemDtl.Rows(j).Item("POStatus") > 0 Then
                    strItemBody &= "<span class=ErrorMessage>" _
                    & "<b>PO is " & IIf(dtItemDtl.Rows(j).Item("POStatus") = "65", "Closed", IIf(dtItemDtl.Rows(j).Item("POStatus") = "50", "Cancelled", IIf(dtItemDtl.Rows(j).Item("POStatus") = "70", "Approved", IIf(dtItemDtl.Rows(j).Item("POStatus") = "20", "On Hold", "In-progress")))) & "</b></span><br />"
                End If
                If dtItemDtl.Rows(j).Item("ItemStatus") > 0 Then
                    strItemBody &= "<span class=ErrorMessage>" _
                    & "<b>Item is " & IIf(dtItemDtl.Rows(j).Item("ItemStatus") = "65", "Closed", IIf(dtItemDtl.Rows(j).Item("ItemStatus") = "50", "Cancelled", IIf(dtItemDtl.Rows(j).Item("ItemStatus") = "20", "On Hold", "In-progress"))) & "</b></span><br />"
                End If
                strItemBody &= "<br />"

                strTooltip = ""
                If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                    strTooltip = "title='header=[&nbsp;" & Replace(Trim(strPORef), "'", "&#39;") & " - " & Replace(Trim(strItemRef), "'", "&#39;") & "&nbsp;" _
                        & "<sup class=ErrorMessage>" & IIf(dtItemDtl.Rows(j).Item("POItemStatus") = 65, "Closed", IIf(dtItemDtl.Rows(j).Item("POItemStatus") = 50, "Cancel", IIf(dtItemDtl.Rows(j).Item("POItemStatus") = 20, "On Hold", IIf(dtItemDtl.Rows(j).Item("POItemStatus") = 10, "Not Ready", "")))) & "</sup>" _
                        & "] " _
                        & "body=[<span>" & strItemBody & "</span>]'"
                End If
                ' ----------------------------------------------------------------------------

                Response.Write("<tr>")

                ' Sr. No.
                Response.Write("<td align='right' valign='top' nowrap class='BorderRight BorderTop yellow'>")
                Response.Write("&nbsp;" & (j + 1) & ".&nbsp;")
                Response.Write("<input id='hdpRowID' name='hdpRowID' type='hidden' value='" & Trim(dtItemDtl.Rows(j).Item("pRowID")) & "' />")
                Response.Write("<input id='hdPOItemStatus' name='hdPOItemStatus' type='hidden' value='" & dtItemDtl.Rows(j).Item("POItemStatus") & "' />")
                Response.Write("<input id='hdInvItemDescr' name='hdInvItemDescr' type='hidden' value='" & Replace(Trim(dtItemDtl.Rows(j).Item("InvItemDescr")), "'", "&#39;") & "' />")
                Response.Write("<input id='hdPOItemDescr' name='hdPOItemDescr' type='hidden' value='" & Replace(IIf(Trim(dtItemDtl.Rows(j).Item("CustomerItemDescr")) <> "", Trim(dtItemDtl.Rows(j).Item("CustomerItemDescr")), Trim(dtItemDtl.Rows(j).Item("ItemDescr"))), "'", "&#39;") & "' />")
                Response.Write("<input type='hidden' id='hdInvCommodities_" & j & "' name='hdInvCommodities_" & j & "' value='" & Replace(Trim(dtItemDtl.Rows(j).Item("CommodityDtl")), "'", "&#39;") & "' />")
                Response.Write("<input type='hidden' id='hdNetWeight_" & j & "' name='hdNetWeight_" & j & "' value='" & Val(dtItemDtl.Rows(j).Item("CommWeight")) & "' />")
                Response.Write("<input type='hidden' id='hdTotalPrice_" & j & "' name='hdTotalPrice_" & j & "' value='" & Val(dtItemDtl.Rows(j).Item("CommPrice")) & "' />")
                Response.Write("<input type='hidden' id='hdOrderQty_" & j & "' name='hdOrderQty_" & j & "' value='" & Format(dtItemDtl.Rows(j).Item("OrderQty"), "##0.####") & "' />")

                Response.Write("&nbsp;</td>")

                ' PO No.
                Response.Write("<td " & strTooltip & " align='left' valign='top' nowrap class='BorderRight BorderTop yellow' >")
                strValue = IIf(Val(dtItemDtl.Rows(j).Item("POStatus")) = 20 Or Val(dtItemDtl.Rows(j).Item("POStatus")) = 50 Or (IsPOApprovalEnabled And Val(dtItemDtl.Rows(j).Item("POStatus")) = 0), "ErrorMessage", "questions")
                Response.Write("<a id='ancPONo_" & j & "' href=javascript:CallForm('BPO','" & dtItemDtl.Rows(j).Item("POID") & "') class='" & strValue & "'>")
                Response.Write(strPORef)
                Response.Write("</a>&nbsp;</td>")

                ' Customer Ref. No.
                Response.Write("<td " & strTooltip & " align='left' valign='top' class='BorderTop  yellow'>")
                strValue = IIf(Val(dtItemDtl.Rows(j).Item("ItemStatus")) = 20 Or Val(dtItemDtl.Rows(j).Item("ItemStatus")) = 50, "ErrorMessage", "questions")
                Response.Write("<a  id='ancCustRef_" & j & "' href=javascript:CallForm('POI','" & dtItemDtl.Rows(j).Item("POID") & "','" & dtItemDtl.Rows(j).Item("POItemHdrRowID") & "') class='" & strValue & "'>")
                Response.Write(strItemRef & "</a>&nbsp;</td>")

                ' Invoice Item Description
                Response.Write("<td " & strTooltip & " width='1%' align='left' valign='top' class='BorderRight BorderTop questext2 yellow'>")
                Response.Write("<img style='cursor: pointer' onclick='ChangeInvItemDescr(" & j & ")' alt='Edit Item Description' title='Edit Item Description' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/wizard.gif' name='imgInvItemDescr' />")
                Response.Write("</td>")

                ' Commodities
                If IsPOCommodity Then
                    Response.Write("<td " & strTooltip & " width='1%' align='left' valign='top' class='BorderRight BorderTop questext2 yellow'>")
                    Response.Write("<img style='cursor: pointer' onclick='InvoiceMaterialCatgCommodity_OpenCommodity(" & j & "," & Chr(34) & dtItemDtl.Rows(j).Item("PoItemHdrID") & Chr(34) & "," & Chr(34) & Trim(dtItemDtl.Rows(j).Item("pRowID")) & Chr(34) & " )' alt='Commodities' title='Commodities' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/icon_toolbox.gif' name='imgCommodities' />")
                    Response.Write("</td>")
                End If

                ' Order Qty - Set
                Response.Write("<td align='right' valign='top' nowrap class='BorderRight BorderTop  yellow'>")
                Response.Write("<input id='txtOrderQty' name='txtOrderQty' type='text' value='" & Format(dtItemDtl.Rows(j).Item("OrderQty"), "##0.####") & "' readonly class='InputNoBorder questext2 XXSmall' style='width:100%; text-align:Right; background-color: transparent;' />")
                Response.Write("</td>")

                ' Shipped Qty
                Response.Write("<td " & IIf(blnInspectedTD, "", "colspan='2'") & " align='right' valign='top' nowrap class='BorderRight BorderTop  yellow'>")
                Response.Write("<input id='txtShippedTD' name='txtShippedTD' type='text' value='" & Format(dtItemDtl.Rows(j).Item("ShippedTD"), "##0.####") & "' readonly class='InputNoBorder questext2 XXSmall' style='width:100%; text-align:Right; background-color: transparent;' />")
                Response.Write("</td>")

                ' Inspected Qty
                If blnInspectedTD Then
                    Response.Write("<td align='right' valign='top' nowrap class='BorderRight BorderTop yellow'>")
                    Response.Write("<input id='txtInspectedTD' name='txtInspectedTD' type='text' value='" & Format(dtItemDtl.Rows(j).Item("InspectedTD"), "##0.####") & "' readonly class='InputNoBorder questext2 XXSmall' style='width:100%; text-align:Right; background-color: transparent;' />")
                    Response.Write("</td>")
                End If

                ' Shipping In this Invoice
                strValue = "" : strSizeAnchor = ""
                If blnSizeBreakUP Then
                    strSizeAnchor = "onclick='javascript:ShowSizeBreakup(" & Chr(34) & Trim(dtItemDtl.Rows(j).Item("POItemHdrRowID")) & Chr(34) & ", -1)'"
                End If
                If (dtItemDtl.Rows(j).Item("ShippedQty") > dtItemDtl.Rows(j).Item("OrderQty") - dtItemDtl.Rows(j).Item("ShippedTD")) _
                        Or (blnInspectedTD And dtItemDtl.Rows(j).Item("ShippedQty") > dtItemDtl.Rows(j).Item("InspectedTD") - dtItemDtl.Rows(j).Item("ShippedTD")) Then
                    strValue = "color:#ef5518;"
                End If

                Response.Write("<td align='right' valign='top' class='BorderRight BorderTop XXSmall' id='tdSzHd" & Trim(dtItemDtl.Rows(j).Item("POItemHdrRowID")) & "'>")
                Response.Write("<input id='txtShippedQty' name='txtShippedQty' type='text' " _
                    & " value='" & Format(dtItemDtl.Rows(j).Item("ShippedQty"), "##0.####") & "' " _
                    & " " & IIf(intMode > 0 And Not blnSizeBreakUP, " onchange='CalcItemAmount(" & j & ")' ", " readonly ") & " " _
                    & " " & strSizeAnchor & " class='InputNoBorder questions' " _
                    & " style='width:100%; text-align:Right; background-color: transparent; " & strValue & "' />")
                Response.Write("<input type='hidden' id='hdSizeWiseQty' name='hdSizeWiseQty' value='' />")
                If Not blnInspectedTD Then
                    Response.Write("<input id='txtInspectedTD' name='txtInspectedTD' type='hidden' value='" & Format(dtItemDtl.Rows(j).Item("OrderQty"), "##0.####") & "' />")
                End If
                Response.Write("</td>")

                ' Price Per Unit
                strValue = ""
                If dtItemDtl.Rows(j).Item("Price") <> dtItemDtl.Rows(j).Item("PricePerUnit") Then strValue = "color:#ef5518;"
                Response.Write("<td align='right' valign='top' class='BorderRight BorderTop " & IIf(blnPrice, "", "yellow") & "' " _
                    & " " & IIf(blnSizeWisePrices, strSizeAnchor & " id='tdSzHd" & Trim(dtItemDtl.Rows(j).Item("POItemHdrRowID")) & "'", "") & ">")
                Response.Write("<input type='text' id='txtPricePerUnit' name='txtPricePerUnit' " _
                    & " value='" & Format(dtItemDtl.Rows(j).Item("Price"), "##0.00##") & "' " _
                    & " " & IIf(intMode > 0 And blnPrice And Not blnSizeWisePrices, " onchange='CalcPriceChange(" & j & ")' ", " readonly ") & " " _
                    & " class='InputNoBorder questext2' " _
                    & " style='width:100%; text-align:Right; background-color: transparent; " & strValue & " " & IIf(blnSizeWisePrices, "visibility:hidden", "") & "' />")
                Response.Write("<input type='hidden' id='hdtxtPricePerUnit_" & j & "' name='hdtxtPricePerUnit_" & j & "' value='" & Format(dtItemDtl.Rows(j).Item("PricePerUnit"), "##0.00##") & "' />")
                Response.Write("<input type='hidden' id='hdNetPrice_" & j & "' name='hdNetPrice_" & j & "' value='" & Format(dtItemDtl.Rows(j).Item("NetPrice"), "##0.00##") & "' />")
                Response.Write("<input type='hidden' id='txtOrderPricePerUnit' name='txtOrderPricePerUnit' value='" & Format(dtItemDtl.Rows(j).Item("PricePerUnit"), "##0.00##") & "' />")
                Response.Write("<input type='hidden' id='txtAvgPricePerUnit' name='txtAvgPricePerUnit' value='" & Format(dtItemDtl.Rows(j).Item("AvgPrice"), "##0.00##") & "' />")
                Response.Write("</td>")

                ' strSizeAnchor = "onclick='javascript:OpenSizeBreakup(" & Chr(34) & dtItemDtl.Rows(j).Item("pRowID") & Chr(34) & "," & Chr(34) & dtItemDtl.Rows(j).Item("POItemHdrRowID") & Chr(34) & ", " & Chr(34) & j & Chr(34) & ")'"

                ' Discount %age
                Response.Write("<td align='right' valign='top' class='BorderRight BorderTop XXSmall' " _
                    & " " & IIf(blnSizeWisePrices, strSizeAnchor & " id='tdSzHd" & Trim(dtItemDtl.Rows(j).Item("POItemHdrRowID")) & "'", "") & ">")
                Response.Write("<input id='txtDiscountPer' name='txtDiscountPer' type='text' " _
                    & " value='" & IIf(dtItemDtl.Rows(j).Item("DiscountPer") > 0, Format(dtItemDtl.Rows(j).Item("DiscountPer"), "0.##"), "") & "' " _
                    & " " & IIf(intMode > 0 And (Not blnSizeWisePrices Or blnGMaxModification), " onchange='CalcDiscAmount(" & j & ")' ", " readonly ") & " " _
                    & " class='InputNoBorder questext2' " _
                    & " style='width:100%; text-align:Right; background-color: transparent; " & IIf(blnSizeWisePrices And Not blnGMaxModification, "visibility:hidden", "") & "'  />")
                Response.Write("</td>")

                ' Discount Amount
                Response.Write("<td align='right' valign='top' class='BorderRight BorderTop XXSmall' " _
                    & " " & IIf(blnSizeWisePrices, strSizeAnchor & " id='tdSzHd" & Trim(dtItemDtl.Rows(j).Item("POItemHdrRowID")) & "'", "") & ">")
                Response.Write("<input id='txtDiscountAmt' name='txtDiscountAmt' type='text' " _
                    & " value='" & IIf(dtItemDtl.Rows(j).Item("DiscountAmt") > 0, Format(dtItemDtl.Rows(j).Item("DiscountAmt"), "0.00"), "") & "' " _
                    & " " & IIf(intMode > 0 And (Not blnSizeWisePrices Or blnGMaxModification), " onchange='CalcItemAmount(" & j & ")' ", " readonly ") & " " _
                    & " class='InputNoBorder questext2' " _
                    & " style='width:100%; text-align:Right; background-color: transparent; " & IIf(blnSizeWisePrices And Not blnGMaxModification, "visibility:hidden", "") & "'  />")
                Response.Write("</td>")

                ' Net Price
                Response.Write("<td align='right' valign='top' class='BorderRight BorderTop yellow' " _
                    & " " & IIf(blnSizeWisePrices, strSizeAnchor, "") & ">")
                Response.Write("<input id='txtNetPrice' name='txtNetPrice' type='text' " _
                    & " value='" & Format(dtItemDtl.Rows(j).Item("NetPrice"), "##0.00##") & "' " _
                    & " readonly class='InputNoBorder questext2 XXSmall' " _
                    & " style='width:100%; text-align:Right; background-color: transparent; " & IIf(blnSizeWisePrices, "visibility:hidden", "") & "' />")
                Response.Write("</td>")

                ' Value
                Response.Write("<td align='right' valign='top' class='BorderRight BorderTop yellow'>")
                Response.Write("<input id='txtNetValue' name='txtNetValue' type='text' value='" & Format(dtItemDtl.Rows(j).Item("NetValue"), "##0.00##") & "' readonly class='InputNoBorder questext2 XXSmall' style='width:100%; text-align:Right; background-color: transparent;' />")
                Response.Write("</td>")

                ' ------ Build Tooltip Text --------------------------------------------------
                strItemBody = ""
                If Not IsDBNull(dtItemDtl.Rows(j).Item("ExtendedDt")) Then
                    strItemBody &= "<span class=ErrorMessage>" _
                    & "<b>" & FrontObject.ConvertInt2String(dtItemDtl.Rows(j).Item("NoOfExtension")) & " Extention:</b> " _
                    & CommonFxn.DateCheck.DateToString(dtItemDtl.Rows(j).Item("ExtendedDt"), , True, False) _
                    & "</span><br />"
                End If
                If Not IsDBNull(dtItemDtl.Rows(j).Item("ETD")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItemDtl.Rows(j).Item("ETD"), , True, False) & "<br />"
                If Not IsDBNull(dtItemDtl.Rows(j).Item("ShipTargetDt")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItemDtl.Rows(j).Item("ShipTargetDt"), , True, False) & "<br />"
                If Not IsDBNull(dtItemDtl.Rows(j).Item("ConfirmDelDt")) Then
                    strItemBody &= "<span " & IIf(IsDBNull(dtItemDtl.Rows(j).Item("ExtendedDt")), "class=ErrorMessage", "") & "><b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItemDtl.Rows(j).Item("ConfirmDelDt"), , True, False) & "</span><br />"
                End If
                If Not IsDBNull(dtItemDtl.Rows(j).Item("ExFactory")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItemDtl.Rows(j).Item("ExFactory"), , True, False) & "<br />"
                If Not IsDBNull(dtItemDtl.Rows(j).Item("DeliveryDt")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItemDtl.Rows(j).Item("DeliveryDt"), , True, False) & "<br />"
                If Not IsDBNull(dtItemDtl.Rows(j).Item("InDCDate")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "26")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItemDtl.Rows(j).Item("InDCDate"), , True, False) & "<br />"
                If Not IsDBNull(dtItemDtl.Rows(j).Item("InStoreDate")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "27")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItemDtl.Rows(j).Item("InStoreDate"), , True, False) & "<br />"
                If Trim(strItemBody) <> "" Then strItemBody &= "<br />"
                If Trim(dtItemDtl.Rows(j).Item("ShipVia")) <> "" Then strItemBody &= "<b>Ship Via:</b> " & Replace(Trim(dtItemDtl.Rows(j).Item("ShipVia")), "'", "&#39;") & "<br />"
                If Trim(dtItemDtl.Rows(j).Item("ShipmentTerm")) <> "" Then strItemBody &= "<b>Ship Term:</b> " & Replace(Trim(dtItemDtl.Rows(j).Item("ShipmentTerm")), "'", "&#39;") & "<br />"
                If Trim(dtItemDtl.Rows(j).Item("PortofLoading")) <> "" Then strItemBody &= "<b>Port of Loading:</b> " & Replace(Trim(dtItemDtl.Rows(j).Item("PortofLoading")), "'", "&#39;") & "<br />"
                If Trim(dtItemDtl.Rows(j).Item("PortofDischarge")) <> "" Then strItemBody &= "<b>Port of Discharge:</b> " & Replace(Trim(dtItemDtl.Rows(j).Item("PortofDischarge")), "'", "&#39;") & "<br />"
                If Trim(dtItemDtl.Rows(j).Item("FinalDestinaton")) <> "" Then strItemBody &= "<b>Final Desitinition:</b> " & Replace(Trim(dtItemDtl.Rows(j).Item("FinalDestinaton")), "'", "&#39;") & "<br />"
                If Trim(strItemBody) <> "" Then strItemBody &= "<br />"
                If Trim(dtItemDtl.Rows(j).Item("ShipToDescr")) <> "" Then strItemBody &= "<b>Ship To:</b> " & Replace(Trim(dtItemDtl.Rows(j).Item("ShipToDescr")), "'", "&#39;") & "<br />"
                If Trim(dtItemDtl.Rows(j).Item("BillToDescr")) <> "" Then strItemBody &= "<b>Bill To:</b> " & Replace(Trim(dtItemDtl.Rows(j).Item("BillToDescr")), "'", "&#39;") & "<br />"

                If Trim(dtItemDtl.Rows(j).Item("SeasonDescr")) <> "" Then strItemBody &= "<b>Season:</b> " & Replace(Trim(dtItemDtl.Rows(j).Item("SeasonDescr")), "'", "&#39;") & "<br />"
                If Trim(dtItemDtl.Rows(j).Item("PayTermDescr")) <> "" Then strItemBody &= "<b>Payment Terms:</b> " & Replace(Trim(dtItemDtl.Rows(j).Item("PayTermDescr")), "'", "&#39;") & "<br />"
                If Trim(dtItemDtl.Rows(j).Item("PriceTermDescr")) <> "" Then strItemBody &= "<b>Price Terms:</b> " & Replace(Trim(dtItemDtl.Rows(j).Item("PriceTermDescr")), "'", "&#39;") & "<br />"
                If Trim(dtItemDtl.Rows(j).Item("CurrDescr")) <> "" Then strItemBody &= "<b>Currency:</b> " & Replace(Trim(dtItemDtl.Rows(j).Item("CurrDescr")), "'", "&#39;") & "<br />"

                strTooltip = ""
                If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                    strTooltip = "title='header=[&nbsp;" & Replace(Trim(strPORef), "'", "&#39;") & " - " & Replace(Trim(strItemRef), "'", "&#39;") & "&nbsp;" _
                        & "<sup class=ErrorMessage>" & IIf(dtItemDtl.Rows(j).Item("POItemStatus") = 65, "Closed", IIf(dtItemDtl.Rows(j).Item("POItemStatus") = 50, "Cancel", IIf(dtItemDtl.Rows(j).Item("POItemStatus") = 20, "On Hold", IIf(dtItemDtl.Rows(j).Item("POItemStatus") = 10, "Not Ready", "")))) & "</sup>" _
                        & "] " _
                        & "body=[<span>" & strItemBody & "</span>]'"
                End If
                ' ----------------------------------------------------------------------------

                If Trim(dtItemDtl.Rows(j).Item("ShipTo")) <> Trim(dtHdr.Rows(0).Item("ShipTo")) _
                        Or Trim(dtItemDtl.Rows(j).Item("BillTo")) <> Trim(dtHdr.Rows(0).Item("BillTo")) _
                        Or Trim(dtItemDtl.Rows(j).Item("ShipViaID")) <> Trim(dtHdr.Rows(0).Item("ShipVia")) _
                        Or Trim(dtItemDtl.Rows(j).Item("PortofLoadingID")) <> Trim(dtHdr.Rows(0).Item("PortofLoading")) _
                        Or Trim(dtItemDtl.Rows(j).Item("PortofDischargeID")) <> Trim(dtHdr.Rows(0).Item("PortofDischarge")) _
                        Or Trim(dtItemDtl.Rows(j).Item("FinalDestinaton")) <> Trim(dtHdr.Rows(0).Item("FinalDestinaton")) Then
                    strValue = "ErrorMessage"
                Else
                    strValue = "questext2"
                End If

                If blnInspectedTD Then                    ' Goods Inspected On
                    Response.Write("<td " & strTooltip & " nowrap align='center' valign='top' class='BorderRight BorderTop yellow " & strValue & "'>")
                    Response.Write("&nbsp;" & CommonFxn.DateCheck.DateToString(dtItemDtl.Rows(j).Item("GoodInspectedOn")) & "&nbsp;</td>")
                End If

                ' Ex- Factory Date
                Response.Write("<td " & strTooltip & " " & IIf(blnInspectedTD, "", "colspan='2'") & " nowrap align='left' valign='top' class='BorderRight BorderTop yellow " & strValue & "'>")
                Response.Write("&nbsp;" & CommonFxn.DateCheck.DateToString(dtItemDtl.Rows(j).Item("ExFactory")) & "&nbsp;</td>")
                Response.Write("</td>")

                ' Delay In Days
                If Not IsDBNull(dtHdr.Rows(0).Item("ActualShipDate")) And Not IsDBNull(dtItemDtl.Rows(j).Item("LatestDelDt")) Then
                    intDelayInDays = DateDiff(DateInterval.Day, dtItemDtl.Rows(j).Item("LatestDelDt"), dtHdr.Rows(0).Item("ActualShipDate"))
                Else : intDelayInDays = 0
                End If
                If intDelayInDays > 0 Then blnIsPODelayed = True
                Response.Write("<td id='tdDelayDays_" & j & "' name='tdDelayDays_" & j & "' " & strTooltip & " align='right' valign='top' nowrap class='BorderRight BorderTop questext2 yellow'>")
                Response.Write("" & IIf(intDelayInDays > 0, Format(intDelayInDays, "##0"), "&nbsp;") & "")
                Response.Write(" <input type='hidden' id='hdLatestDelDt_" & j & "' name='hdLatestDelDt_" & j & "' value='" & CommonFxn.DateCheck.DateToString(dtItemDtl.Rows(j).Item("LatestDelDt")) & "'>")
                Response.Write("</td>")

                ' Delay Remarks
                If blnPODelayRemarks Then
                    Response.Write("<td align='left' valign='top' class='BorderRight BorderTop questext2 yellow'>")
                    Response.Write("<textarea id='txtDelayRemarks_" & j & "' name='txtDelayRemarks_" & j & "' class='InputNoBorder questext2 XXSmall' " & IIf(blnIsPODelayed, "", "") & " style='width:200px; background-color: transparent;'>" & Replace(Trim(dtItemDtl.Rows(j).Item("DelayRemarks")), "'", "&#39;") & "</textarea>")
                    Response.Write("</td>")
                End If

                ' ------ Build Tooltip Text --------------------------------------------------
                strItemBody = ""
                If Trim(dtItemDtl.Rows(j).Item("MR")) <> "" Then strItemBody &= "<b>M R:</b> " & Replace(Trim(dtItemDtl.Rows(j).Item("MR")), "'", "&#39;") & "<br />"
                If Trim(dtItemDtl.Rows(j).Item("BuyerName")) <> "" Then strItemBody &= "<b>Buyer:</b> " & Replace(Trim(dtItemDtl.Rows(j).Item("BuyerName")), "'", "&#39;") & "<br />"
                If Trim(dtItemDtl.Rows(j).Item("VendorContact")) <> "" Then strItemBody &= "<b>Vendor Contact:</b> " & Replace(Trim(dtItemDtl.Rows(j).Item("VendorContact")), "'", "&#39;") & "<br />"
                strItemBody &= "<br />"

                If Trim(dtItemDtl.Rows(j).Item("Team")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & ":</b> " & Replace(Trim(dtItemDtl.Rows(j).Item("Team")), "'", "&#39;") & "<br />"
                If Trim(dtItemDtl.Rows(j).Item("TeamCoOrdinator")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")) & ":</b> " & Replace(Trim(dtItemDtl.Rows(j).Item("TeamCoOrdinator")), "'", "&#39;") & "<br />"
                If Trim(dtItemDtl.Rows(j).Item("LR")) <> "" Then strItemBody &= "<b>L R:</b> " & Replace(Trim(dtItemDtl.Rows(j).Item("LR")), "'", "&#39;") & "<br />"
                If Trim(dtItemDtl.Rows(j).Item("QR")) <> "" Then strItemBody &= "<b>Q R:</b> " & Replace(Trim(dtItemDtl.Rows(j).Item("QR")), "'", "&#39;") & "<br />"
                If Trim(dtItemDtl.Rows(j).Item("QPA")) <> "" Then strItemBody &= "<b>Q P A:</b> " & Replace(Trim(dtItemDtl.Rows(j).Item("QPA")), "'", "&#39;") & "<br />"

                If dtItemDtl.Rows(j).Item("OrderType") > 0 Then strItemBody &= "<b>Type:</b> " & IIf(dtItemDtl.Rows(j).Item("OrderType") = 2, "Promotional", "Repeat") & "<br />"
                If Trim(dtItemDtl.Rows(j).Item("ProjectNameDescr")) <> "" Then strItemBody &= "<b>Project:</b> " & Replace(Trim(dtItemDtl.Rows(j).Item("ProjectNameDescr")), "'", "&#39;") & "<br />"
                If Trim(dtItemDtl.Rows(j).Item("POLevelDescr")) <> "" Then strItemBody &= "<b>Level:</b> " & Replace(Trim(dtItemDtl.Rows(j).Item("POLevelDescr")), "'", "&#39;") & "<br />"
                If Trim(dtItemDtl.Rows(j).Item("POCategoryDescr")) <> "" Then strItemBody &= "<b>Category:</b> " & Replace(Trim(dtItemDtl.Rows(j).Item("POCategoryDescr")), "'", "&#39;") & "<br />"
                If dtItemDtl.Rows(j).Item("POStatus") > 0 Then
                    strItemBody &= "<span class=ErrorMessage>" _
                    & "<b>PO is " & FrontObject.PurchaseOrderStatus(dtItemDtl.Rows(j).Item("POStatus"), BuyerEaseBH.FrontCommon.StatusType.Caption) & "</b></span><br />"
                End If
                If dtItemDtl.Rows(j).Item("ItemStatus") > 0 Then
                    strItemBody &= "<span class=ErrorMessage>" _
                    & "<b>Item is " & FrontObject.PurchaseOrderStatus(dtItemDtl.Rows(j).Item("ItemStatus"), BuyerEaseBH.FrontCommon.StatusType.Caption) & "</b></span><br />"
                End If
                strItemBody &= "<br />"

                strTooltip = ""
                If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                    strTooltip = "title='header=[&nbsp;" & Replace(Trim(strPORef), "'", "&#39;") & " - " & Replace(Trim(strItemRef), "'", "&#39;") & "&nbsp;" _
                        & "<sup class=ErrorMessage>" & IIf(dtItemDtl.Rows(j).Item("POItemStatus") = 65, "Closed", IIf(dtItemDtl.Rows(j).Item("POItemStatus") = 50, "Cancel", IIf(dtItemDtl.Rows(j).Item("POItemStatus") = 20, "On Hold", IIf(dtItemDtl.Rows(j).Item("POItemStatus") = 10, "Not Ready", "")))) & "</sup>" _
                        & "] " _
                        & "body=[<span>" & strItemBody & "</span>]'"
                End If
                ' ----------------------------------------------------------------------------

                ' ---- Voyage ----------------------------------------------------------------
                strValue = ""
                ' Ship Via
                strValue2 = Trim(dtItemDtl.Rows(j).Item("ShipVia"))
                If Trim(strValue2) <> "" Then strValue &= IIf(Trim(strValue) = "", "", "<br />") _
                    & "By <span class='" & IIf(Trim(dtItemDtl.Rows(j).Item("ShipViaID")) = Trim(dtHdr.Rows(0).Item("ShipVia")), "questext2", "ErrorMessage") & "'>" _
                    & "" & strValue2 & "</span>"

                ' Port of Loading
                strValue2 = Trim(dtItemDtl.Rows(j).Item("PortofLoading"))
                If Trim(strValue2) <> "" Then strValue &= IIf(Trim(strValue) = "", "", "<br />") _
                    & "From <span class='" & IIf(Trim(dtItemDtl.Rows(j).Item("PortofLoadingID")) = Trim(dtHdr.Rows(0).Item("PortofLoading")), "questext2", "ErrorMessage") & "'>" _
                    & "" & strValue2 & "</span>"

                ' Port of Discharge
                strValue2 = Trim(dtItemDtl.Rows(j).Item("PortofDischarge"))
                If Trim(dtItemDtl.Rows(j).Item("FinalDestinaton")) <> "" AndAlso Trim(dtItemDtl.Rows(j).Item("FinalDestinaton")) <> Trim(strValue2) Then strValue2 &= "(" & Trim(dtItemDtl.Rows(j).Item("FinalDestinaton")) & ")"
                If Trim(strValue2) <> "" Then strValue &= IIf(Trim(strValue) = "", "", "<br />") _
                    & "To <span class='" & IIf(Trim(dtItemDtl.Rows(j).Item("PortofDischargeID")) = Trim(dtHdr.Rows(0).Item("PortofDischarge")), "questext2", "ErrorMessage") & "'>" _
                    & "" & strValue2 & "</span>"

                Response.Write("<td " & strTooltip & " align='left' valign='top' class='BorderTop yellow'>")
                Response.Write("" & strValue & "&nbsp;</td>")
                ' ----------------------------------------------------------------------------

                ' MR's Approval
                blnMRApprovalApplicable = InStr("__0__1__", Val(dtItemDtl.Rows(j).Item("TeamMode"))) > 0 _
                        And blnApprove And Val(dtHdr.Rows(0).Item("Status")) = 0 _
                        And Trim(dtHdr.Rows(0).Item("AWBNo")) = "" _
                        And IsDBNull(dtItemDtl.Rows(j).Item("MRApproval"))
                intTotalMRApprovalApplicable += IIf(blnMRApprovalApplicable, 1, 0)

                Response.Write("<td " & strTooltip & " align='right' valign='top' class='BorderTop'>")
                Response.Write("<input type='checkbox' id='chkMRApproval' name='chkMRApproval' " & IIf(IsDBNull(dtItemDtl.Rows(j).Item("MRApproval")), "", " checked ") & " " & IIf(blnMRApprovalApplicable, "", " disabled ") & " value='" & Trim(dtItemDtl.Rows(j).Item("pRowID")) & "' />")
                Response.Write("&nbsp;</td>")

                ' MR
                Response.Write("<td " & strTooltip & " align='left' valign='top' class='BorderRight BorderTop XXSmall'>")
                Response.Write("<a href='javascript:CallForm(" & Chr(34) & "SUBT" & Chr(34) & ", " & Chr(34) & "01" & Chr(34) & ", " & Chr(34) & dtItemDtl.Rows(j).Item("MRTeam") & Chr(34) & ")' class='questions XXSmall'>")
                Response.Write("" & Trim(dtItemDtl.Rows(j).Item("MR")) & "")
                Response.Write("</a>&nbsp;</td>")

                ' Remove
                Response.Write("<td align='center' valign='top' class='BorderTop XXSmall'>")
                Response.Write("<input type='checkbox' id='chkRemove' name='chkRemove' value='" & Trim(dtItemDtl.Rows(j).Item("pRowID")) & "|" & Trim(strPONo) & "' " & IIf(intMode = 0, " disabled ", "") & ">")
                Response.Write("</td>")
                Response.Write("</tr>")

                If blnSizeBreakUP Then
                    Response.Write("<tr id='trSzRow" & Trim(dtItemDtl.Rows(j).Item("POItemHdrRowID")) & "' style='display: none'>")
                    Response.Write("<td align='left' valign='top' class='BorderRight yellow'>&nbsp;</td>")
                    Response.Write("<td align='left' valign='top' class='BorderRight yellow'>&nbsp;</td>")
                    Response.Write("<td colspan='2' align='left' valign='top' class='BorderRight yellow'>&nbsp;</td>")
                    Response.Write("<td nowrap colspan='" & (7 + IIf(blnInspectedTD, 1, 0)) & "' align='right' valign='top' class='BorderLeftSilver BorderRightSilver BorderTopSilver BorderBottomSilver'>")
                    DisplayPOItemSizeDetails(Trim(dtItemDtl.Rows(j).Item("POItemHdrRowID")), Trim(dtItemDtl.Rows(j).Item("pRowID")), j, blnSizeWisePrices)
                    Response.Write("</td>")
                    Response.Write("<td align='left' valign='top' class='BorderRight yellow'>&nbsp;</td>")
                    Response.Write("<td align='left' valign='top' class='BorderRight yellow'>&nbsp;</td>")
                    Response.Write("<td align='left' valign='top' class='BorderRight yellow'>&nbsp;</td>")
                    Response.Write("<td align='left' valign='top' class='BorderRight yellow'>&nbsp;</td>")
                    Response.Write("<td align='left' valign='top' class='BorderRight yellow'>&nbsp;</td>")
                    Response.Write("<td align='left' valign='top' class='BorderRight yellow'>&nbsp;</td>")
                    Response.Write("<td align='left' valign='top' class='BorderRight yellow'>&nbsp;</td>")
                    Response.Write("<td colspan='2' align='left' valign='top' class='BorderRight'>&nbsp;</td>")
                    Response.Write("<td align='left' valign='top' class=''>&nbsp;</td>")
                    Response.Write("</tr>")
                End If

                'To calculate total weight and total cbm
                TotalCbm = Val(dtItemDtl.Rows(j).Item("CBM")) * Val(dtItemDtl.Rows(j).Item("OrderQty"))
                TotalWeight = Val(dtItemDtl.Rows(j).Item("Weight")) * Val(dtItemDtl.Rows(j).Item("OrderQty"))

                dtHdr.Rows(0).Item("CBM") = dtHdr.Rows(0).Item("CBM") + Val(TotalCbm)
                dtHdr.Rows(0).Item("Weight") = dtHdr.Rows(0).Item("Weight") + Val(TotalWeight)
                strPOID = Trim(dtItemDtl.Rows(j).Item("POID"))
            Next

            ' =========================================================================================================


            ' -- Put MR Approval Row --------------------------------------------
            btnMRApproval.Visible = intTotalMRApprovalApplicable > 0
            If btnMRApproval.Visible Then
                Response.Write("<tr height='24px'>")
                Response.Write("<td colspan='18' class='BorderTop'>&nbsp;</td>")
                Response.Write("<td colspan='2' class='BorderTop' align='center'>")
                Response.Write("<input type='button' id='btnMRApprovalJS' name='btnMRApprovalJS' value='Approve' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' onclick='MRApprovalJS()' />")
                Response.Write("</td>")
                Response.Write("<td class='BorderTop'>&nbsp;</td>")
                Response.Write("</tr>")
            End If
            ' -------------------------------------------------------------------
            Response.Write("</table>")
            Response.Write("<input type='button' id='btnNetWeight' name='btnNetWeight' onclick='CalcNetWeight(" & dtItemDtl.Rows.Count - 1 & ")' style='width:0px;height:0px;visibility:hidden' />")
            Response.Write("<input type='hidden' id='hdNetWeight' name='hdNetWeight' value='" & dtItemDtl.Compute("SUM(CommWeight)", "1=1") & "' />")
            Response.Write("<input type='hidden' id='hdTotalPrice' name='hdTotalPrice' value='" & dtItemDtl.Compute("SUM(CommPrice)", "1=1") & "' />")
            If dtItemDtl.Rows.Count > 0 Then
                Response.Write("<input type='hidden' id='hdTotalOrderQty' name='hdTotalOrderQty' value='" & Format(dtItemDtl.Compute("SUM(ShippedQty)", "1=1"), "##0##") & "' />")
            Else
                Response.Write("<input type='hidden' id='hdTotalOrderQty' name='hdTotalOrderQty' value='0' />")
            End If
            Response.Write("</td></tr>")

            ' ----- Get PO Logistic Delay ID ------------------------------------
            If blnIsPODelayed Then
                strValue = Trim(FrontObject.RetrieveInfo("GenMst", "GenID='370' and numVal2=1", "pGenRowID", True, "recDt Desc"))
            Else : strValue = ""
            End If
            ' --------------------------------------------------------------------

            Response.Write("<tr><td colspan='6' class='FourPX BorderTopSilver'>&nbsp;")
            Response.Write("<input id='hdPOLogisticDelayID' name='hdPOLogisticDelayID' type='hidden' value='" & Replace(strValue, "'", "&#39;") & "' />")

            ' ----- Display Commodity Values -------------------------------------
            If IsPOCommodity Then DisplayItemCommodities()
            ' --------------------------------------------------------------------

            Response.Write("</td></tr>")
            Response.Write("</table>")

        End Sub
        Public Sub DisplayItemCommodities()
            If Not IsPOCommodity Then Exit Sub

            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='20'>")
            Response.Write("<td colspan='6' id='tdCommoditySummary' class='Bold questext'>&nbsp;</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='6' class='FourPX BorderTopSilver'>&nbsp;")

            Response.Write("</table>")
        End Sub
        Public Sub DisplayClaim()
            If dtHdr.Rows(0).Item("pRowID") <> "" Then
                Response.Write("<table id='exHdrClaim' name='exHdrClaim' cellspacing='0' cellpadding='0' width='100%' border='0'>")
                Response.Write("<tr class='silver' height='20'>")
                Response.Write("<td nowrap width='1%' align='left' valign='middle' class='BorderTopSilver BorderLeftSilver'>&nbsp;</td>")
                Response.Write("<td nowrap width='15%' colspan='2' align='left' valign='middle' class='BorderTopSilver questext2 Bold SmallCap'>")
                Response.Write("Claims : &nbsp;")
                If Not btnRework.Visible Then
                    strAnchorString = "href='javascript:CallForm(" & Chr(34) & "CLMNAV" & Chr(34) & ", " & Chr(34) & Trim(strpRowID) & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ")'"
                    Response.Write("<a id='ClaimValue' class='questext Bold SmallCaps' " & IIf(dtHdr.Rows(0).Item("ClaimAdjusted") > 0, strAnchorString, "") & " >")
                End If
                Response.Write(IIf(dtHdr.Rows(0).Item("ClaimAdjusted") > 0, Format(dtHdr.Rows(0).Item("ClaimAdjusted"), "##,###"), ""))
                If Not btnRework.Visible Then
                    Response.Write("&nbsp;</a>")
                    Response.Write("<img style='cursor: pointer; alt='Adjust Claims' " _
                                       & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/add.gif' " _
                                       & " name='imgClaimSettleAdd' id='imgClaimSettleAdd' onclick='javascript:SelectClaimSettle_Help(" & Chr(34) & Trim(strpRowID) & Chr(34) & ")' />")
                End If

                Response.Write("</td>")

                Response.Write("<td nowrap width='80%' align='left' valign='middle' class='BorderTopSilver ErrorMessage Bold'>" & BuildPOCommitment() & "</td>")
                Response.Write("<td nowrap width='1%' align='left' valign='top'  class='BorderRight BorderTopSilver questext2'>")
                Response.Write("&nbsp;</td>")
                Response.Write("<td width='1%' nowrap align='center' valign='middle' style='cursor: pointer' class='BorderTopSilver BorderRightSilver'>&nbsp;&nbsp;</td>")
                Response.Write("</tr>")
                Response.Write("<tr><td colspan='6' class='FourPX BorderTopSilver'>&nbsp;</td></tr>")
                Response.Write("</table>")
            End If
        End Sub
        Private Sub DisplayPOItemSizeDetails(ByVal strPOItemHdrRowID As String, ByVal strInvPODtlRowID As String, ByVal intRow As Integer, ByVal blnShowPrice As Boolean)
            Dim intSzLoop As Integer
            Dim strSql, strValue As String
            Dim dtHdrSzDtl As DataTable
            Dim dblShippedQty, dblPrice As Double
            Dim blnPrice As Boolean

            blnPrice = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "031")
            ' -- Load Data -----------------------------------------------------
            If Trim(strAssiInvID) = "" Then
                strSql = " Select POSz.SizeID, gdSz.SizeGroupDescr, " & _
                    " ISNULL(" & IIf(IsShipTo, "POSz2.OrderQty", "POSz.OrderQty") & ",0) As OrderQty, " & _
                    " ISNULL(POSz.Price,POItemHdr.Price) As PriceAsPerPO, Convert(smallmoney,0) As Price, " & _
                    " ISNULL((Select SUM(InvSz.ShippedQty) " & _
                    "       From InvoicePODtl InvPO  " & _
                    "       Inner join InvoicePOSizeDtl InvSz On InvSz.InvPODtlID = InvPO.pRowID And InvSz.SizeID = POSz.SizeID " & _
                    "       Inner Join InvoiceHdr InvHdr on InvHdr.pRowID = InvPO.InvHdrID And InvHdr.Status in ('00', '20') " & _
                    "         	    " & IIf(IsShipTo, "And InvHdr.ShipTo = POSz2.ShipToID", "") & " " & _
                    "       Where InvPO.POItemHdrID = POSz.POItemHdrID " & _
                    "               And InvPO.pRowID <> '" & strInvPODtlRowID & "'),0) As ShippedTD "
                If blnInspectedQty Then
                    strSql &= " ,InspectedQty=isnull((select top 1 isnull(QRSzdtl.AcceptedQty,0) from  POItemHdr inner join POItemDtl PODtl ON poitemhdr.pRowID = podtl.POItemHdrID " & _
                                " LEFT JOIN QRPOItemdtl QRdtl ON QRdtl.POItemDtlRowID = podtl.pRowID " & _
                                 " LEFT JOIN QRPOItemSizeDtl QRSzdtl ON QRSzdtl.QRPOItemDtlID = QRdtl.pRowID And POSz.SizeID=QRSzdtl.SizeID" & _
                                "  LEFT JOIN POTna ON POTna.POItemDtlRowID = PODtl.pRowID  " & _
                                "where POTna.ActivityID='SYS0000003' And POSz.SizeID=QRSzdtl.SizeID and PODtl.POItemHdrID='" & strPOItemHdrRowID & "' order by QRSzdtl.pRowID desc),0) "
                End If

                strSql &= " From POItemHdrSizeDtl POSz " & _
                    " Inner Join POItemHdr on POItemHdr.pRowID = POSz.POItemHdrID "
                'If blnInspectedQty Then
                '    strSql &= "INNER JOIN POItemDtl PODtl ON poitemhdr.pRowID = podtl.POItemHdrID " & _
                '                " LEFT JOIN QRPOItemdtl QRdtl ON QRdtl.POItemDtlRowID = podtl.pRowID " & _
                '                 " LEFT JOIN QRPOItemSizeDtl QRSzdtl ON QRSzdtl.QRPOItemDtlID = QRdtl.pRowID And POSz.SizeID=QRSzdtl.SizeID" & _
                '                "  LEFT JOIN POTna ON POTna.pRowID = QRdtl.POTnaRowID "
                'End If
                strSql &= " Inner Join GenSizeGroupMst gdSz on gdSz.pRowID = POSz.SizeID "
                If IsShipTo Then
                    strSql &= " Inner Join POItemHdrShipToSizeDtl POSz2 on POSz2.POItemHdrID = POItemHdr.pRowID " & _
                        " And POSz2.ShipToID = '" & Trim(dtHdr.Rows(0).Item("ShipTo")) & "'" & _
                        " And POSz2.SizeID = POSz.SizeID "
                End If
                strSql &= " Where POSz.POItemHdrID = '" & strPOItemHdrRowID & "' " & _
                    " Order by gdSz.SeqNo, POSz.SizeID, gdSz.SizeGroupDescr "
            Else
                strSql = " Select POSz.SizeID, gdSz.SizeGroupDescr, " & _
                " ISNULL(" & IIf(IsShipTo, "POSz2.OrderQty", "POSz.OrderQty") & ",0) As OrderQty, " & _
                " ISNULL(POSz.Price,POItemHdr.Price) As PriceAsPerPO, Convert(smallmoney,0) As Price, " & _
                " ISNULL((Select SUM(InvSz.ShippedQty) " & _
                "       From VendorInvPODtl InvPO  " & _
                "       Inner join VendorInvPOSizeDtl InvSz On InvSz.InvPODtlID = InvPO.pRowID And InvSz.SizeID = POSz.SizeID " & _
                "       Inner Join VendorInvHdr InvHdr on InvHdr.pRowID = InvPO.InvHdrID And InvHdr.Status in ('00', '20') " & _
                "         	    " & IIf(IsShipTo, "And InvHdr.ShipTo = POSz2.ShipToID", "") & " " & _
                "       Where InvPO.POItemHdrID = POSz.POItemHdrID " & _
                "               And InvPO.pRowID <> '" & strInvPODtlRowID & "'),0) As ShippedTD "
                If blnInspectedQty Then
                    strSql &= " ,InspectedQty=isnull((select top 1 isnull(QRSzdtl.AcceptedQty,0) from  POItemHdr inner join POItemDtl PODtl ON poitemhdr.pRowID = podtl.POItemHdrID " & _
                                " LEFT JOIN QRPOItemdtl QRdtl ON QRdtl.POItemDtlRowID = podtl.pRowID " & _
                                 " LEFT JOIN QRPOItemSizeDtl QRSzdtl ON QRSzdtl.QRPOItemDtlID = QRdtl.pRowID And POSz.SizeID=QRSzdtl.SizeID" & _
                                "  LEFT JOIN POTna ON POTna.pRowID = QRdtl.POTnaRowID  " & _
                                "where POTna.ActivityID='SYS0000003' And POSz.SizeID=QRSzdtl.SizeID and PODtl.POItemHdrID='" & strPOItemHdrRowID & "' order by QRSzdtl.pRowID desc),0) "
                End If

                strSql &= " From POItemHdrSizeDtl POSz " & _
                    " Inner Join POItemHdr on POItemHdr.pRowID = POSz.POItemHdrID "
                'If blnInspectedQty Then
                '    strSql &= "INNER JOIN POItemDtl PODtl ON poitemhdr.pRowID = podtl.POItemHdrID " & _
                '                " LEFT JOIN QRPOItemdtl QRdtl ON QRdtl.POItemDtlRowID = podtl.pRowID " & _
                '                " LEFT JOIN QRPOItemSizeDtl QRSzdtl ON QRSzdtl.QRPOItemDtlID = QRdtl.pRowID And POSz.SizeID=QRSzdtl.SizeID" & _
                '                "  LEFT JOIN POTna ON POTna.pRowID = QRdtl.POTnaRowID "
                'End If
                strSql &= " Inner Join GenSizeGroupMst gdSz on gdSz.pRowID = POSz.SizeID "
                If IsShipTo Then
                    strSql &= " Inner Join POItemHdrShipToSizeDtl POSz2 on POSz2.POItemHdrID = POItemHdr.pRowID " & _
                        " And POSz2.ShipToID = '" & Trim(dtHdr.Rows(0).Item("ShipTo")) & "'" & _
                        " And POSz2.SizeID = POSz.SizeID "
                End If
                strSql &= " Where POSz.POItemHdrID = '" & strPOItemHdrRowID & "' " & _
                    " Order by gdSz.SeqNo, POSz.SizeID, gdSz.SizeGroupDescr "

            End If
            DataSet = CommonFxn.GetData(strSql)
            dtHdrSzDtl = DataSet.Tables(0)
            ' ------------------------------------------------------------------

            ' -- Putting Heading -----------------------------------------------
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            Response.Write("<tr>")
            Response.Write("<td width='1%' nowrap valign='middle' align='center' class='silver bold XXSmall BorderRightWhite'>")
            Response.Write("<a class='questions' href='javascript:ShowSizeBreakup(" & Chr(34) & Trim(strPOItemHdrRowID) & Chr(34) & ", 0)'>x</a>")
            Response.Write("</td>")
            Response.Write("<td width='19%' nowrap valign='middle' align='center' class='silver bold XXSmall BorderRightWhite'>Size</td>")
            Response.Write("<td width='20%' nowrap valign='middle' align='center' class='silver bold XXSmall BorderRightWhite'>Order<br />Quantity</td>")
            If blnInspectedQty Then
                Response.Write("<td width='20%' nowrap valign='middle' align='center' class='silver bold XXSmall BorderRightWhite'>Inspected<br />Quantity</td>")
            End If
            Response.Write("<td width='20%' nowrap valign='middle' align='center' class='silver bold XXSmall BorderRightWhite'>Shipped<br />Till Date</td>")
            Response.Write("<td width='20%' nowrap valign='middle' align='center' class='silver bold XXSmall BorderRightWhite'>Ship<br />Now</td>")
            If blnShowPrice Then Response.Write("<td width='20%' nowrap valign='middle' align='center' class='silver bold XXSmall BorderRightWhite'>Price</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------

            ' -- Putting Data --------------------------------------------------
            For intSzLoop = 0 To dtHdrSzDtl.Rows.Count - 1

                dblShippedQty = FrontObject.ComputeDataTable(dtSize, "Sum(ShippedQty)", "InvPODtlID = '" & Trim(strInvPODtlRowID) & "' " & _
                    " And SizeID = '" & Trim(dtHdrSzDtl.Rows(intSzLoop).Item("SizeID")) & "' ")
                dblPrice = FrontObject.ComputeDataTable(dtSize, "Max(Price)", "InvPODtlID = '" & Trim(strInvPODtlRowID) & "' And ISNULL(Price,0) <> 0 " & _
                    " And SizeID = '" & Trim(dtHdrSzDtl.Rows(intSzLoop).Item("SizeID")) & "' ")

                Response.Write("<tr>")
                ' Sr. No.
                Response.Write("<td align='right' valign='top' nowrap class='BorderLeft BorderRight BorderBottom questext2 XXSmall yellow'>")
                Response.Write("&nbsp;" & (intSzLoop + 1) & ".&nbsp;")
                Response.Write("<input id='hdSzSizeID" & strPOItemHdrRowID & "' name='hdSzSizeID" & strPOItemHdrRowID & "' type='hidden' value='" & Trim(dtHdrSzDtl.Rows(intSzLoop).Item("SizeID")) & "' />")
                Response.Write("&nbsp;</td>")

                ' Size Descr
                Response.Write("<td align='left' valign='top' nowrap class='BorderRight BorderBottom questext2 XXSmall yellow'>" & Trim(dtHdrSzDtl.Rows(intSzLoop).Item("SizeGroupDescr")) & "</td>")

                ' Order Qty
                Response.Write("<td align='right' valign='top' nowrap class='BorderRight BorderBottom XXSmall yellow'>")
                Response.Write("<input id='txtSzOrderQty" & strPOItemHdrRowID & "' name='txtSzOrderQty" & strPOItemHdrRowID & "' type='text' value='" & Format(dtHdrSzDtl.Rows(intSzLoop).Item("OrderQty"), "##0") & "' readonly class='InputNoBorder questext2 XXSmall' style='width:100%; text-align:Right; background-color: transparent' />")
                Response.Write("</td>")

                If blnInspectedQty Then
                    ' Inspected Qty
                    Response.Write("<td align='right' valign='top' nowrap class='BorderRight BorderBottom XXSmall yellow'>")
                    Response.Write("<input id='txtInspectedQty" & strPOItemHdrRowID & "' name='txtInspectedQty" & strPOItemHdrRowID & "' type='text' value='" & Format(dtHdrSzDtl.Rows(intSzLoop).Item("InspectedQty"), "##0") & "' readonly class='InputNoBorder questext2 XXSmall' style='width:100%; text-align:Right; background-color: transparent' />")
                    Response.Write("</td>")
                End If

                ' Shipped-T-D
                Response.Write("<td align='right' valign='top' nowrap class='BorderRight BorderBottom XXSmall yellow'>")
                Response.Write("<input id='txtSzShippedTD" & strPOItemHdrRowID & "' name='txtSzShippedTD" & strPOItemHdrRowID & "' type='text' value='" & Format(dtHdrSzDtl.Rows(intSzLoop).Item("ShippedTD"), "##0") & "' readonly class='InputNoBorder questext2 XXSmall' style='width:100%; text-align:Right; background-color: transparent' />")
                Response.Write("</td>")

                ' Ship Now
                strValue = ""
                If dblShippedQty > dtHdrSzDtl.Rows(intSzLoop).Item("OrderQty") - dtHdrSzDtl.Rows(intSzLoop).Item("ShippedTD") Then
                    strValue = "color:#ef5518;"
                End If
                Response.Write("<td align='right' valign='top' nowrap class='BorderRight BorderBottom XXSmall'>")
                Response.Write("<input id='txtSzShippedQty" & strPOItemHdrRowID & "' name='txtSzShippedQty" & strPOItemHdrRowID & "' " _
                    & " type='text' value='" & Format(dblShippedQty, "##0") & "' " _
                    & " " & IIf(intMode > 0, " onchange='CheckSizeShipQty(" & Chr(34) & strPOItemHdrRowID & Chr(34) & ", " & intSzLoop & ", " & intRow & ", 0)' ", " readonly ") & " " _
                    & " class='InputNoBorder XXSmall questext2' style='width:100%; text-align:Right;" & strValue & "' />")
                Response.Write("</td>")

                ' Price
                If blnShowPrice Then
                    strValue = ""
                    If dblPrice <> dtHdrSzDtl.Rows(intSzLoop).Item("PriceAsPerPO") Then strValue = "color:#ef5518;"
                    Response.Write("<td align='right' valign='top' nowrap class='BorderRight BorderBottom questions XXSmall'>")
                    Response.Write("<input id='txtSzPricePerUnit" & strPOItemHdrRowID & "' name='txtSzPricePerUnit" & strPOItemHdrRowID & "' " _
                        & " type='text' value='" & Format(dblPrice, "##0.00##") & "' " _
                    & " " & IIf(intMode > 0, " onchange='CheckSizeShipQty(" & Chr(34) & strPOItemHdrRowID & Chr(34) & ", " & intSzLoop & ", " & intRow & ", 1)' ", " readonly ") & " " _
                        & " class='InputNoBorder XXSmall questions' style='width:80px; text-align:Right;" & strValue & "' />")
                    Response.Write("<input id='txtSzOrderPricePerUnit" & strPOItemHdrRowID & "' name='txtSzOrderPricePerUnit" & strPOItemHdrRowID & "' " _
                        & " type='hidden' value='" & Format(dtHdrSzDtl.Rows(intSzLoop).Item("PriceAsPerPO"), "##0.00##") & "' />")
                    Response.Write("</td>")
                End If

                Response.Write("</tr>")
            Next
            ' ------------------------------------------------------------------
            Response.Write("</table>")
        End Sub
#End Region

#Region " Display Pack Details "
        Public Sub DisplayPackDetails()
            If dtHdr.Rows(0).Item("pRowID") = "" Then Exit Sub

            Dim intExShowNoShow As FrontCommon.FormContentShow

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "PackagingDetails")
            ' == Put Table Title ======================================================================================
            Response.Write("<table name='exHdrPackagingDetails' id='exHdrPackagingDetails' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")

            Response.Write("<tr class='silver' height='20'>")
            Response.Write("<td nowrap width='1%' align='left' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "PackagingDetails" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgPackagingDetails' id='exImgPackagingDetails' />")
            Response.Write("&nbsp;<a id='PackagingDetails' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "PackagingDetails" & Chr(34) & ")'>")
            Response.Write("Packing Details")
            If dtPack.Rows.Count > 0 Then Response.Write(" [" & Format(dtPack.Rows.Count, "##,##0") & "]")
            Response.Write("&nbsp;")
            Response.Write("</td>")
            Response.Write("<td nowrap width='96%' colspan='1' align='left' valign='middle' class='BorderTopSilver Bold SmallCap'></td>")
            Response.Write("<td id='exPackagingDetails' name='exPackagingDetails' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' " _
                & " nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderRightWhite questions'>")
            If intMode <> 0 And cboLR.Items.Count > 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='javascript:callSubmit(" & Chr(34) & btnSubmit.ClientID & Chr(34) & ",0)'/>")
            If intMode <> 0 And blnShowPackDetails Then
                Response.Write("<input name='btnAddPack' id='btnAddPack' class='InputButton AncHomePage XXSmall' type='button' value='Add' onclick='javascript:InvoicePackDetails_AddRow(" & Chr(34) & blnItemRelation.ToString() & Chr(34) & ", 2)' style='width: 40px; height:20px' />")
            End If
            Response.Write("&nbsp;</td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "PackagingDetails" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")
            ' =========================================================================================================
            Response.Write("<tr id='exPackagingDetails' name='exPackagingDetails' " _
                    & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderRightSilver'>")
            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
            If blnShowPackDetails Then
                ' -- HTC ----------------------------------------------------
                Response.Write("<tr>")
                Response.Write("<td " & IIf(IsPackingApplicable And intMode > 0, "width='98%' colspan='8'", "width='100%' colspan='9'") & "' valign='top' class='BorderLeftSilver BorderRightSilver silver '>")
                Response.Write("<table id='InvoicePackDetails_Table' name='InvoicePackDetails_Table' cellspacing='0' cellpadding='1' width='100%' border='0' borderColor='silver'></table>")
                Response.Write("</td>")
                If IsPackingApplicable And intMode > 0 Then
                    Response.Write("<td width='2%' valign='top' align='center' class='BorderTopSilver'>")
                    Response.Write("<input type='button' disabled id='btnInvoicePackDetails_Shuffle_Top' name='btnInvoicePackDetails_Shuffle_Top' onclick='InvoicePackDetails_ShuffleRow('" + blnItemRelation.ToString + "',-100)' value='Top' class='InputButtonBorder XXSmall' style='width:60px;margin-left:2px;margin-right:2px' />")
                    Response.Write("<span class='FourPX'><br /><br /></span>")
                    Response.Write("<input type='button' disabled id='btnInvoicePackDetails_Shuffle_Up' name='btnInvoicePackDetails_Shuffle_Up' onclick='InvoicePackDetails_ShuffleRow('" + blnItemRelation.ToString + "',-1)' value='Up' class='InputButtonBorder XXSmall' style='width:60px;margin-left:2px;margin-right:2px' />")
                    Response.Write("<span class='FourPX'><br /><br /></span>")
                    Response.Write("<input type='button' disabled id='btnInvoicePackDetails_Shuffle_Dn' name='btnInvoicePackDetails_Shuffle_Dn' onclick='InvoicePackDetails_ShuffleRow('" + blnItemRelation.ToString + "',1)' value='Down' class='InputButtonBorder XXSmall' style='width:60px;margin-left:2px;margin-right:2px' />")
                    Response.Write("<span class='FourPX'><br /><br /></span>")
                    Response.Write("<input type='button' disabled id='btnInvoicePackDetails_Shuffle_Last' name='btnInvoicePackDetails_Shuffle_Last' onclick='InvoicePackDetails_ShuffleRow('" + blnItemRelation.ToString + "',100)' value='Last' class='InputButtonBorder XXSmall' style='width:60px;margin-left:2px;margin-right:2px' />")
                    Response.Write("<span class='FourPX'><br /><br /></span>")
                    Response.Write("<input type='button' disabled id='btnInvoicePackDetails_Shuffle_MoveTo' name='btnInvoicePackDetails_Shuffle_MoveTo' onclick='InvoicePackDetails_ShuffleRow('" + blnItemRelation.ToString + "',0)' value='Move To...' class='InputButtonBorder XXSmall' style='width:60px;margin-left:2px;margin-right:2px' />")

                    Response.Write("</td>")
                End If
                Response.Write("</tr>")
            End If

            Dim dblTCBM, dblTGrossWt, dblTNetWt, dblValue As Double
            Dim intDirty, dblTCarton As Integer

            dblTCarton = FrontObject.ComputeDataTable(dtPack, "SUM(NoOfCarton)", "1=1")
            dblTCBM = FrontObject.ComputeDataTable(dtPack, "SUM(TotalCBM)", "1=1")
            dblTGrossWt = FrontObject.ComputeDataTable(dtPack, "SUM(TotalGrossWt)", "1=1")
            dblTNetWt = FrontObject.ComputeDataTable(dtPack, "SUM(TotalNetWt)", "1=1")

            ' -- Carton Dimension & Carton Series ------------------------------------------------------
            Response.Write("<tr>")
            If blnShowPackDetails Then
                Response.Write("<td nowrap align='left'  valign='middle' width='1%' nowrap class='BorderLeftSilver BorderTop BorderRight '>")
                Response.Write("&nbsp;Carton Dimensions† are in&nbsp;&nbsp;</td>")
                Response.Write("<td nowrap align='left' colspan='3' valign='middle' width='47%' nowrap class='BorderTop BorderRight '>")
                Response.Write(FrontObject.BuildHTMLRadioList("cms~0|inches~1", "BoxDimnUnit", Val(dtHdr.Rows(0).Item("BoxDimnUnit")), intMode > 0, "", "javascript:InvoicePackDetails_OnDimensionUnitChanged(##VALUE##)", True))
                Response.Write("</td>")

                Response.Write("<td nowrap align='left' valign='middle' width='1%' nowrap class='BorderRight BorderTop '>&nbsp;Carton Series&nbsp;</td>")
                If IsPackingApplicable Then
                    Response.Write("<td nowrap align='left' colspan='2' valign='middle' width='47%' class='BorderTop'>")
                    Response.Write("<span class='NinePX'>&nbsp;Prefix&nbsp;</span>")
                    Response.Write("<input type='text' id='txtCartonSeriesPrefix' name='txtCartonSeriesPrefix' value='" & Trim(dtHdr.Rows(0).Item("CartonSeriesPrefix")) & "' " & IIf(intMode > 0, "", "readonly") & " class='InputBorder NinePX' style='width:60px;' />")
                    Response.Write("<span class='NinePX'>&nbsp;&nbsp;&nbsp;Suffix&nbsp;</span>")
                    Response.Write("<input type='text' id='txtCartonSeriesSuffix' name='txtCartonSeriesSuffix' value='" & Trim(dtHdr.Rows(0).Item("CartonSeriesSuffix")) & "' " & IIf(intMode > 0, "", "readonly") & " class='InputBorder NinePX' style='width:60px;' />")
                    Response.Write("</td>")
                    Response.Write("<td width='2%' valign='top' align='right' class='BorderRightSilver BorderTop'>")
                    If IsPackingApplicable And intMode > 0 Then
                        Response.Write("<input type='button' id='btnGenerateCartonSeries' name='btnGenerateCartonSeries' onclick='javascript:InvoicePackDetails_GenerateCartonSeries()' value='Generate' class='InputButtonBorder XXSmall' style='width:60px; margin: 2px 2px 2px 2px' />")
                    End If
                    Response.Write("</td>")
                Else
                    Response.Write("<td nowrap align='left' colspan='4' valign='middle' width='51%' class='BorderRightSilver BorderTop'>")
                    Response.Write("<input type='text' id='txtCartonSeries' name='txtCartonSeries' value='" & Trim(dtHdr.Rows(0).Item("CartonSeries")) & "' " & IIf(intMode > 0, "", "readonly") & " class='InputNoBorder ' style='width:100%;' />")
                    Response.Write("</td>")
                End If
                If IsPackingApplicable And intMode > 0 Then
                    Response.Write("<td width='2%' valign='top' align='center' class=''>&nbsp;</td>")
                End If
            Else
                Response.Write("<td nowrap align='left' valign='middle' width='1%' nowrap class='BorderLeftSilver BorderRight BorderTop '>&nbsp;Carton Series&nbsp;</td>")
                Response.Write("<td nowrap align='left' colspan='7' valign='middle' width='51%' class='BorderRightSilver BorderTop'>")
                Response.Write("<input type='text' id='txtCartonSeries' name='txtCartonSeries' value='" & Trim(dtHdr.Rows(0).Item("CartonSeries")) & "' " & IIf(intMode > 0, "", "readonly") & " class='InputNoBorder questext2' style='width:100%;' />")
                Response.Write("</td>")
            End If
            Response.Write("</tr>")

            ' -- No. of Cartons, CBM, Gross Weight, & Net Weight ---------------------------------------
            Response.Write("<tr>")
            dblValue = IIf(dtHdr.Rows(0).Item("TotalNoCarton") > 0, dtHdr.Rows(0).Item("TotalNoCarton"), dblTCarton)
            intDirty = IIf(dtHdr.Rows(0).Item("TotalNoCarton") > 0 And dblTCarton > 0 And dtHdr.Rows(0).Item("TotalNoCarton") <> dblTCarton, 1, 0)
            Response.Write("<td nowrap align='left' valign='middle' width='1%' nowrap class='BorderLeftSilver BorderTop BorderRight '>&nbsp;Total No. of Cartons&nbsp;</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='23%' class='BorderRight BorderTop'>")
            Response.Write("<input type='text' id='txtTotCarton' name='txtTotCarton' value='" & Format(dblValue, "0") & "' " & _
                " " & IIf(intMode > 0, "onblur='javascript:InvoicePackDetails_OnTotalValueFed(" & Chr(34) & "txtTotCarton" & Chr(34) & ")'", "readonly") & " " & _
                " class='InputNoBorder questext2' style='width:80px;text-align:right; " & IIf(intDirty > 0, "Font-Weight:Bold;", "") & "' />")
            Response.Write("<input type='hidden' id='txtTotCartonOld' name='txtTotCartonOld' value='" & Format(dblTCarton, "0") & "' />")
            Response.Write("<input type='hidden' id='txtTotCartonDirty' name='txtTotCartonDirty' value='" & Format(intDirty, "0") & "' />")
            Response.Write("</td>")

            dblValue = IIf(dtHdr.Rows(0).Item("TotalCBM") > 0, dtHdr.Rows(0).Item("TotalCBM"), dblTCBM)
            intDirty = IIf(dtHdr.Rows(0).Item("TotalCBM") > 0 And dblTCBM > 0 And dtHdr.Rows(0).Item("TotalCBM") <> dblTCBM, 1, 0)
            Response.Write("<td nowrap align='left' valign='middle' width='1%' nowrap class='BorderRight BorderTop '>&nbsp;CBM&nbsp;</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='23%' class='BorderRight BorderTop'>")
            Response.Write("<input type='text' id='txtTotCBM' name='txtTotCBM' value='" & Format(dblValue, "0.###") & "' " & _
                " " & IIf(intMode > 0, "onblur='javascript:InvoicePackDetails_OnTotalValueFed(" & Chr(34) & "txtTotCBM" & Chr(34) & ")'", "readonly") & " " & _
                " class='InputNoBorder questext2' style='width:80px;text-align:right; " & IIf(intDirty > 0, "Font-Weight:Bold;", "") & "' />")
            Response.Write("<input type='hidden' id='txtTotCBMOld' name='txtTotCBMOld' value='" & Format(dblTCBM, "0.###") & "' />")
            Response.Write("<input type='hidden' id='txtTotCBMDirty' name='txtTotCBMDirty' value='" & Format(intDirty, "0") & "' />")
            Response.Write("</td>")

            dblValue = IIf(dtHdr.Rows(0).Item("TotalGrossWt") > 0, dtHdr.Rows(0).Item("TotalGrossWt"), dblTGrossWt)
            intDirty = IIf(dtHdr.Rows(0).Item("TotalGrossWt") > 0 And dblTGrossWt > 0 And dtHdr.Rows(0).Item("TotalGrossWt") <> dblTGrossWt, 1, 0)
            Response.Write("<td nowrap align='left' valign='middle' width='1%' nowrap class='BorderRight BorderTop '>&nbsp;Gross Weight&nbsp;</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='24%' class='BorderRight BorderTop'>")
            Response.Write("<input type='text' id='txtTotGWt' name='txtTotGWt' value='" & Format(dblValue, "0.###") & "' " & _
                " " & IIf(intMode > 0, "onblur='javascript:InvoicePackDetails_OnTotalValueFed(" & Chr(34) & "txtTotGWt" & Chr(34) & ")'", "readonly") & " " & _
                " class='InputNoBorder questext2' style='width:80px;text-align:right; " & IIf(intDirty > 0, "Font-Weight:Bold;", "") & "' />")
            Response.Write("<input type='hidden' id='txtTotGWtOld' name='txtTotGWtOld' value='" & Format(dblTGrossWt, "0.###") & "' />")
            Response.Write("<input type='hidden' id='txtTotGWtDirty' name='txtTotGWtDirty' value='" & Format(intDirty, "0") & "' />")
            Response.Write("</td>")

            dblValue = IIf(dtHdr.Rows(0).Item("TotaNetWt") > 0, dtHdr.Rows(0).Item("TotaNetWt"), dblTNetWt)
            intDirty = IIf(dtHdr.Rows(0).Item("TotaNetWt") > 0 And dblTNetWt > 0 And dtHdr.Rows(0).Item("TotaNetWt") <> dblTNetWt, 1, 0)
            Response.Write("<td nowrap align='left' valign='middle' width='1%' nowrap class='BorderRight BorderTop '>&nbsp;Net Weight&nbsp;</td>")
            Response.Write("<td nowrap " & IIf(IsPackingApplicable And intMode > 0, "width='24%' colspan='1'", "width='26%' colspan='2'") & "' align='left' valign='middle' class='BorderRightSilver BorderTop'>")
            Response.Write("<input type='text' id='txtTotNWt' name='txtTotNWt' value='" & Format(dblValue, "0.###") & "' " & _
                " " & IIf(intMode > 0, "onblur='javascript:InvoicePackDetails_OnTotalValueFed(" & Chr(34) & "txtTotNWt" & Chr(34) & ")'", "readonly") & " " & _
                " class='InputNoBorder questext2' style='width:80px;text-align:right; " & IIf(intDirty > 0, "Font-Weight:Bold;", "") & "' />")
            Response.Write("<input type='hidden' id='txtTotNWtOld' name='txtTotNWtOld' value='" & Format(dblTNetWt, "0.###") & "' />")
            Response.Write("<input type='hidden' id='txtTotNWtDirty' name='txtTotNWtDirty' value='" & Format(intDirty, "0") & "' />")
            Response.Write("</td>")
            If blnShowPackDetails And IsPackingApplicable And intMode > 0 Then
                Response.Write("<td width='2%' valign='top' align='center' class=''>&nbsp;</td>")
            End If
            Response.Write("</tr>")

            ' -- Purchase Order CBM & Weight -----------------------------------------------------------
            If dtItemDtl.Rows.Count > 0 Then
                Response.Write("<tr>")
                Response.Write("<td nowrap align='left' valign='middle' width='1%' nowrap class='BorderLeftSilver BorderTop BorderRight '>&nbsp;Purchase Order CBM&nbsp;</td>")
                Response.Write("<td nowrap align='left' valign='middle' colspan='3' width='47%' class='BorderRight BorderTop'>")
                Response.Write("<input type='text' id='txtPOCBM' name='txtPOCBM' value='" & Format(Val(dtHdr.Rows(0).Item("CBM")), "##,##0.####") & "' readonly class='InputNoBorder questext2' style='width:80px;text-align:right' />")
                Response.Write("</td>")

                Response.Write("<td nowrap align='left' valign='middle' width='1%' nowrap class='BorderRight BorderTop '>&nbsp;Weight&nbsp;</td>")
                Response.Write("<td nowrap align='left' valign='middle' " & IIf(IsPackingApplicable And intMode > 0, "width='49%' colspan='3'", "width='51%' colspan='4'") & "' class='BorderRightSilver BorderTop'>")
                Response.Write("<input type='text' id='txtPOCBM' name='txtPOWt' value='" & Format(Val(dtHdr.Rows(0).Item("Weight")), "##,##0.####") & "' readonly class='InputNoBorder questext2' style='width:80px;text-align:right' />")
                Response.Write("</td>")

                If blnShowPackDetails And IsPackingApplicable And intMode > 0 Then
                    Response.Write("<td width='2%' valign='top' align='center' class=''>&nbsp;</td>")
                End If
                Response.Write("</tr>")
            End If
            ' -------------------------------------------------------------------
            Response.Write("</table></td></tr>")
            Response.Write("<tr><td colspan='6' class='FourPX BorderTopSilver'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub
        Protected Function BuildClientSideScript_InvoicePackDetails() As String
            If Not blnShowPackDetails Then Return ""

            Dim iLoop As Integer
            Dim strSomeScript As String

            strSomeScript = ""

            '' ---------- Initiate JS ----------------------------------------------------------------------
            strSomeScript &= "InvoicePackDetails_setVars('" + blnItemRelation.ToString + "',2, " & CommonFxn.User.ScreenType & "," & IIf(IsPackingApplicable, 1, 0) & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            ' --- Put Data ---------------------------------------------------------------------------------
            For iLoop = 0 To dtPack.Rows.Count - 1
                strSomeScript &= "InvoicePackDetails_addItem( " _
                    & " '" & blnItemRelation.ToString & "', " _
                    & " '" & Trim(dtPack.Rows(iLoop).Item("pRowID")) & "', " _
                    & " '" & Trim(dtPack.Rows(iLoop).Item("POItemDtlID")) & "', " _
                    & "'" & Trim(dtPack.Rows(iLoop).Item("POItemDtlIDDesc")) & "', " _
                    & " '" & Trim(dtPack.Rows(iLoop).Item("ItemSizeID")) & "', " _
                    & " '" & Trim(dtPack.Rows(iLoop).Item("ItemSizeIDDesc")) & "', " _
                    & " " & Format(Val(dtPack.Rows(iLoop).Item("CarDemLength")), "0.##") & ", " _
                    & " " & Format(Val(dtPack.Rows(iLoop).Item("CarDemWidth")), "0.##") & ", " _
                    & " " & Format(Val(dtPack.Rows(iLoop).Item("CarDemHeight")), "0.##") & ", " _
                    & " " & Format(Val(dtPack.Rows(iLoop).Item("NoofCarton")), "0") & ", " _
                    & " '" & Replace(Trim(dtPack.Rows(iLoop).Item("PerCartonSeries")), "'", "&#39;") & "', " _
                    & " '" & Replace(Trim(dtPack.Rows(iLoop).Item("PerCartonSeries1")), "'", "&#39;") & "', " _
                    & " '" & Replace(Trim(dtPack.Rows(iLoop).Item("PerCartonSeries2")), "'", "&#39;") & "', " _
                    & " " & Format(Val(dtPack.Rows(iLoop).Item("CBMPerCarton")), "0.###") & ", " _
                    & " " & Format(Val(dtPack.Rows(iLoop).Item("GrossWtPerCarton")), "0.###") & ", " _
                    & " " & Format(Val(dtPack.Rows(iLoop).Item("NetWtPerCarton")), "0.###") & ", " _
                    & " " & Val(dtPack.Rows(iLoop).Item("RemoveFlag")) & ");" & vbNewLine
            Next
            ' ----------------------------------------------------------------------------------------------

            '' ------- Set Index ---------------------------------------------------------------------------
            If dtPack.Rows.Count < 1 And intMode > 0 Then strSomeScript &= "InvoicePackDetails_AddRow('" + blnItemRelation.ToString + "',0);" & vbNewLine
            strSomeScript &= "InvoicePackDetails_SetIndex(InvoicePackDetails_Heading_Rows);" & vbNewLine
            ' ----------------------------------------------------------------------------------------------
            Return strSomeScript
        End Function
#End Region

#Region " Display Invoice Calculations "
        Public Sub DisplayInvoiceValueRow(ByVal strCaption As String, ByVal strField As String, ByVal blnReadOnly As Boolean, ByVal intLevel As Int16)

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

            ' -- Value in Local Currency --------------------------------
            If IsInvoiceCurrencyForex Then
                Response.Write("<td width='150px' nowrap valign='bottom' class='BorderLeftSilver BorderBottom '>")
                Response.Write("<input type='text' id='txtv" & strField & "INR' name='txtv" & strField & "INR' " _
                    & " value='" & Format(dtHdr.Rows(0).Item("v" & strField & "INR"), "#0.00") & "' " _
                    & " " & IIf(blnReadOnly Or intMode < 1, "readonly", " onchange='CalcDiffValues(1, " & Chr(34) & strField & Chr(34) & ")' ") & " " _
                    & " class='InputNoBorder questext2" & IIf(intLevel > 0, " yellow Bold", "") & "' " _
                    & " style='width:100%;text-align:right' />")
                Response.Write("</td>")
            End If
            ' -----------------------------------------------------------

            ' -- Invoice Calculations -----------------------------------
            If intLevel > 10 Then       ' FOB
                Response.Write("<td width='70px' nowrap valign='bottom' align='center' class='BorderLeftSilver BorderTopSilver BorderBottom '>")
                Response.Write("&nbsp;<a class='questext bold' " & IIf(intMode > 0, " href='javascript:SetDBKFields(!document.Form1.chkDBKApplicable.checked)' ", "") & ">DBK</a>&nbsp;")
                Response.Write("<input type='checkbox' id='chkDBKApplicable' name='chkDBKApplicable' value='1' " & IIf(dtHdr.Rows(0).Item("DBKApplicable") > 0, " checked ", "") & " " & IIf(intMode > 0, " onclick='SetDBKFields(document.Form1.chkDBKApplicable.checked)' ", " disabled ") & " />")
                Response.Write("</td>")

                Response.Write("<td colspan='2' width='100px' nowrap valign='bottom' align='center' class='BorderLeft BorderRight BorderTopSilver BorderBottom '>")
                Response.Write("<input type='text' id='txtDBKAmount' name='txtDBKAmount' " _
                    & " value='" & Format(dtHdr.Rows(0).Item("DBKAmount"), "##,##0.00") & "' " _
                    & " readonly class='InputNoBorder questions yellow Bold' " _
                    & " style='width:100%;text-align:right;" & IIf(dtHdr.Rows(0).Item("IsDBKCorrect") > 0, "", "color:red;") & "" & IIf(dtHdr.Rows(0).Item("DBKApplicable") > 0, "", "visibility:hidden;") & "' />")
                Response.Write("</td>")
            Else
                Response.Write("<td width='70px' nowrap valign='bottom' align='center' class='BorderLeftSilver BorderBottom '>")
                If intLevel < 1 Then
                    Response.Write("<input type=radio id='rdInv" & strField & "' name='rdInv" & strField & "' value='0' " & IIf(dtHdr.Rows(0).Item("Inv" & strField & "") = 0, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & "  onclick='javascript:InvoiceCalculations_SetRadioValue(this.value, document.Form1.hdInv" & strField & ", 1)' />")
                    Response.Write("<input type='hidden' id='hdInv" & strField & "' name='hdInv" & strField & "' value='" & dtHdr.Rows(0).Item("Inv" & strField & "") & "' >")
                Else : Response.Write("&nbsp;")
                End If
                Response.Write("</td>")

                Response.Write("<td width='50px' nowrap valign='bottom' align='center' class='BorderLeft BorderBottom '>")
                If intLevel < 1 Then
                    Response.Write("<input type=radio id='rdInv" & strField & "' name='rdInv" & strField & "' value='1' " & IIf(dtHdr.Rows(0).Item("Inv" & strField & "") = 1, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & "  onclick='javascript:InvoiceCalculations_SetRadioValue(this.value, document.Form1.hdInv" & strField & ", 1)' />")
                Else : Response.Write("&nbsp;")
                End If
                Response.Write("</td>")

                Response.Write("<td width='50px' nowrap valign='bottom' align='center' class='BorderLeft BorderRightSilver BorderBottom '>")
                If intLevel < 1 Then
                    Response.Write("<input type=radio id='rdInv" & strField & "' name='rdInv" & strField & "' value='2' " & IIf(dtHdr.Rows(0).Item("Inv" & strField & "") = 2, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & "  onclick='javascript:InvoiceCalculations_SetRadioValue(this.value, document.Form1.hdInv" & strField & ", 1)' />")
                Else : Response.Write("&nbsp;")
                End If
                Response.Write("</td>")
            End If
            ' -----------------------------------------------------------

            ' -- FOB Calculations ---------------------------------------
            If intPOTypeID > 20 Then
                If intLevel > 10 Then       ' FOB
                    Response.Write("<td colspan='3' width='170px' nowrap valign='bottom' align='left' class='BorderTopSilver BorderRightSilver BorderBottom '>")
                    Response.Write("&nbsp;<a class='AncHomePage' id='ancCalcDBK' href='javascript:CalcDBK()' " & IIf(dtHdr.Rows(0).Item("DBKApplicable") > 0, "", "style='visibility:hidden'") & ">")
                    Response.Write("DBK Computation...</a>&nbsp;")
                    Response.Write("&nbsp;</td>")
                Else
                    Response.Write("<td width='70px' nowrap valign='bottom' align='center' class='BorderBottom '>")
                    If intLevel < 1 Then
                        Response.Write("<input type=radio id='rdFOB" & strField & "' name='rdFOB" & strField & "' value='0' " & IIf(dtHdr.Rows(0).Item("FOB" & strField & "") = 0, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & "  onclick='javascript:InvoiceCalculations_SetRadioValue(this.value, document.Form1.hdFOB" & strField & ", 2)' />")
                        Response.Write("<input type='hidden' id='hdFOB" & strField & "' name='hdFOB" & strField & "' value='" & dtHdr.Rows(0).Item("FOB" & strField & "") & "' >")
                    Else : Response.Write("&nbsp;")
                    End If
                    Response.Write("</td>")

                    Response.Write("<td width='50px' nowrap valign='bottom' align='center' class='BorderLeft BorderBottom '>")
                    If intLevel < 1 Then
                        Response.Write("<input type=radio id='rdFOB" & strField & "' name='rdFOB" & strField & "' value='1' " & IIf(dtHdr.Rows(0).Item("FOB" & strField & "") = 1, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & "  onclick='javascript:InvoiceCalculations_SetRadioValue(this.value, document.Form1.hdFOB" & strField & ", 2)' />")
                    Else : Response.Write("&nbsp;")
                    End If
                    Response.Write("</td>")

                    Response.Write("<td width='50px' nowrap valign='bottom' align='center' class='BorderLeft BorderRightSilver BorderBottom '>")
                    If intLevel < 1 Then
                        Response.Write("<input type=radio id='rdFOB" & strField & "' name='rdFOB" & strField & "' value='2' " & IIf(dtHdr.Rows(0).Item("FOB" & strField & "") = 2, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & "  onclick='javascript:InvoiceCalculations_SetRadioValue(this.value, document.Form1.hdFOB" & strField & ", 2)' />")
                    Else : Response.Write("&nbsp;")
                    End If
                    Response.Write("</td>")
                End If
            End If
            ' -----------------------------------------------------------
            '' sField = "GoodsValue"
            ' -- Value to USE -------------------------------------------
            Dim intValue2Use As Int16
            intValue2Use = IIf(Mid(LCase(strField), 1, 3) = "inv", 1, 0)

            Response.Write("<td nowrap valign='bottom' align='center' class='BorderBottom '>")
            If intLevel > 0 And InStr("__goo__inv__", "_" & Mid(LCase(strField), 1, 3) & "_") > 0 Then
                Response.Write("<input type=radio id='rdInvValueForMIS' name='rdInvValueForMIS' value='" & intValue2Use & "' " & _
                    " " & IIf(dtHdr.Rows(0).Item("InvValueForMIS") = intValue2Use, " checked ", "") & " " & _
                    " " & IIf(intMode > 0, "", " disabled ") & " " & _
                    " onclick='javascript:InvoiceCalculations_SetRadioValue(this.value, document.Form1.hdInvValueForMIS, " & intValue2Use & ")' />")
            Else : Response.Write("&nbsp;")
            End If
            Response.Write("</td>")

            Response.Write("<td nowrap valign='bottom' align='center' class='BorderLeft BorderRightSilver BorderBottom '>")
            If intLevel > 0 And InStr("__goo__inv__", "_" & Mid(LCase(strField), 1, 3) & "_") > 0 Then
                Response.Write("<input type=radio id='rdInvValueForCommissionNote' name='rdInvValueForCommissionNote' value='" & intValue2Use & "' " & _
                    " " & IIf(dtHdr.Rows(0).Item("InvValueForCommissionNote") = intValue2Use, " checked ", "") & " " & _
                    " " & IIf(intMode > 0, "", " disabled ") & " " & _
                    " onclick='javascript:InvoiceCalculations_SetRadioValue(this.value, document.Form1.hdInvValueForCommissionNote, " & intValue2Use & ")' />")
            Else : Response.Write("&nbsp;")
            End If
            Response.Write("</td>")
            ' -----------------------------------------------------------
            Response.Write(" </tr>")
        End Sub
        <Ajax.AjaxMethod()> _
        Public Function FormatInvoiceAmount(ByVal dblAmount As Double, ByVal intDecimal As Int16) As String
            Return Format(dblAmount, "##,##0" & IIf(intDecimal > 0, "." & Replace(Space(intDecimal), " ", "0"), ""))
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetCurrencyConversionRate(ByVal strCurrencyID As String) As String
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            Return CommonFxn.GetCurrencyConversionRate(strCurrencyID)
        End Function
#End Region

#Region " Tax Details "
        Protected Function BuildClientSideScript_InvoiceTaxDetails() As String
            If intPOTypeID <> 26 And intPOTypeID <> 76 Then Return ""

            Dim iLoop As Integer
            Dim strSomeScript, strValue As String
            Dim dblInvoiceValue As Double

            strSomeScript = ""

            '' ---------- Initiate JS ----------------------------------------------------------------------
            strSomeScript &= "InvoiceTaxDetails_setVars(2, " & CommonFxn.User.ScreenType & ");" & vbNewLine
            strSomeScript &= FrontObject.JSComboArrayX(dtFormType, "FormType", False, "") & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            ' --- Put Goods Value --------------------------------------------------------------------------
            dblInvoiceValue = dtHdr.Rows(0).Item("vGoodsValue")
            strValue = Val(dtHdr.Rows(0).Item("TaxType")) _
                & "|" & Val(dtHdr.Rows(0).Item("WithForm")) _
                & "|" & Trim(dtHdr.Rows(0).Item("FormTypeID"))
            strSomeScript &= "InvoiceTaxDetails_addItem( 0, " _
                & " 'GOODS_', 'GOODS_', 'Goods Value', 0, 0, 0.00, " _
                & " " & Format(dblInvoiceValue, "0.00") & ", " _
                & " " & Format(dblInvoiceValue, "0.00") & ", " _
                & " '" & strValue & "');" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            ' --- Put Tax Row ------------------------------------------------------------------------------
            dblInvoiceValue += Val(dtHdr.Rows(0).Item("TaxAmount"))
            strValue = Val(dtHdr.Rows(0).Item("IsTaxCorrect"))
            strSomeScript &= "InvoiceTaxDetails_addItem( 1, " _
                & " 'VAT_CST', 'VAT_CST', " _
                & " '" & Replace(IIf(dtHdr.Rows(0).Item("TaxType") = 1, "CST", "VAT"), "'", "&#39;") & "', " _
                & " 0, 0, 0.00, " _
                & " " & Format(Val(dtHdr.Rows(0).Item("TaxAmount")), "0.00") & ", " _
                & " " & Format(dblInvoiceValue, "0.00") & ", " _
                & " '" & strValue & "');" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            ' --- Put Data ---------------------------------------------------------------------------------
            For iLoop = 0 To dtTax.Rows.Count - 1
                dblInvoiceValue += Val(dtTax.Rows(iLoop).Item("ComponentValue"))
                strSomeScript &= "InvoiceTaxDetails_addItem( 2, " _
                    & " '" & Trim(dtTax.Rows(iLoop).Item("pRowID")) & "', " _
                    & " '" & Trim(dtTax.Rows(iLoop).Item("ComponentID")) & "', " _
                    & " '" & Replace(Trim(dtTax.Rows(iLoop).Item("ComponentDescr")), "'", "&#39;") & "', " _
                    & " " & Format(Val(dtTax.Rows(iLoop).Item("ComponentFormula")), "0") & ", " _
                    & " " & Format(Val(dtTax.Rows(iLoop).Item("ComponentValueModified")), "0") & ", " _
                    & " '" & Format(Val(dtTax.Rows(iLoop).Item("ComponentPage")), "0.00") & "', " _
                    & " '" & Format(Val(dtTax.Rows(iLoop).Item("ComponentValue")), "0.00") & "', " _
                    & " '" & Format(dblInvoiceValue, "0.00") & "', '');" & vbNewLine
            Next
            ' ----------------------------------------------------------------------------------------------

            '' ------- Set Index ---------------------------------------------------------------------------
            strSomeScript &= "ShowInvoiceValuesInfo();" & vbNewLine
            strSomeScript &= "InvoiceTaxDetails_SetIndex(InvoiceTaxDetails_Heading_Rows);" & vbNewLine
            ' ----------------------------------------------------------------------------------------------
            Return strSomeScript
        End Function
#End Region

#Region " Save Data "
        Private Sub btnSubmit_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSubmit.ServerClick, btnReady.ServerClick, btnCancel.ServerClick
            Dim strStatusCode As String
            Dim blnHdrDirty, blnDtlDirty, blnPackDirty, blnTaxDirty, blnCommodityDirty As Boolean
            Dim strShipmentTerm As String = ""
            ' ============== Get Values ============================================================================
            ' -- Get Form Values to Datatables ----------------------------------------------
            blnHdrDirty = GetInvoiceHeader()
            blnDtlDirty = GetItemDetails()
            blnPackDirty = GetPackDetails()
            blnCommodityDirty = True ''GetCommodityDetails()
            blnPackingPending = POFxn.IsPackingDone(strpRowID)
            If UCase(sender.id) = "BTNREADY" Then
                If blnShowPackDetails And IsPackingApplicable And blnPackingPending Then
                    ErrorCode2Msg("Some of the items, though invoiced, but still pending to pack!!")
                    Exit Sub
                End If
            Else
                ErrorCode2Msg()
            End If
            If intPOTypeID = 26 Or intPOTypeID = 76 Then blnTaxDirty = GetTaxDetails()
            ' -------------------------------------------------------------------------------


            ' -- Set Status Code ------------------------------------------------------------
            strStatusCode = "00"
            If UCase(sender.id) = "BTNCANCEL" Then
                strStatusCode = "50" : blnHdrDirty = True
            ElseIf UCase(sender.id) = "BTNREADY" Then
                strStatusCode = "20" : blnHdrDirty = True
            End If
            ' -------------------------------------------------------------------------------

            ' -- Server side Validation -----------------------------------------------------
            If CommonFxn.CodeGenerationLogic.IsFeedable("71") Then
                strQry = " Select pRowID From InvoiceHdr " & _
                    " Where pRowID <> '" & strpRowID & "' " & _
                    "       And VendorID " & IIf(Trim(dtHdr.Rows(0).Item("VendorID")) = "", " is null", " = '" & Trim(dtHdr.Rows(0).Item("VendorID")) & "'") & " " & _
                    "       And FinYearID " & IIf(Trim(dtHdr.Rows(0).Item("FinYearID")) = "", " is null", " = '" & dtHdr.Rows(0).Item("FinYearID") & "'") & " " & _
                    "       And InvNo = '" & Replace(dtHdr.Rows(0).Item("InvNo"), "'", "''") & "' "
                DataSet = CommonFxn.GetData(strQry)
                If DataSet.Tables(0).Rows.Count > 0 Then
                    ErrorCode2Msg("Duplicate " & strInvoiceNoCaption & "!")
                    Exit Sub
                End If
            End If

            ' Unique field used by Indian Inc for "Cost Plus" (Customer)
            If Trim(dtHdr.Rows(0)("InvRefNo")) <> "" Then
                strQry = " Select pRowID From InvoiceHdr " & _
                                    " Where pRowID <> '" & strpRowID & "' " & _
                                    "       And InvRefNo = '" & Replace(dtHdr.Rows(0).Item("InvRefNo"), "'", "''") & "' "
                DataSet = CommonFxn.GetData(strQry)
                If DataSet.Tables(0).Rows.Count > 0 Then
                    ErrorCode2Msg("Duplicate Invoice Ref. No.!")
                    Exit Sub
                End If
            End If
            ' -------------------------------------------------------------------------------

            ' -- Generate Inspection Certificate - No. & Contants ---------------------------
            If (UCase(sender.id) = "BTNREADY") Then
                GenerateInvoiceChallanDetails()
                GenerateInspectionCertificate()
            End If
            ' -------------------------------------------------------------------------------
            ' ======================================================================================================

            ' ============== Save Values ===========================================================================
            ' -- Save Invoice ---------------------------------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If

            If cboShipmentTerm.SelectedIndex <= 0 Then
            Else
            End If
            strShipmentTerm = IIf(cboShipmentTerm.SelectedIndex <= 0, "''", "'" + cboShipmentTerm.SelectedValue.ToString + "'")
            If blnHdrDirty Or blnDtlDirty Then
                If Trim(dtHdr.Rows(0).Item("AssoInvID")) = "" Then

                    strQry = " Update InvoiceHdr set " & _
                        " InvNo = '" & Replace(Trim(dtHdr.Rows(0).Item("InvNo")), "'", "''") & "', " & _
                        " InvRefNo = '" & Replace(Trim(dtHdr.Rows(0).Item("InvRefNo")), "'", "''") & "', " & _
                        " InvDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InvDt"), intDtFormat), intDtFormat) & ", " & _
                        " FinYearID = " & IIf(Trim(dtHdr.Rows(0).Item("FinYearID")) = "", "Null", "'" & dtHdr.Rows(0).Item("FinYearID") & "'") & ", " & _
                        " GoodRecDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("GoodRecDt"), intDtFormat), intDtFormat) & ", " & _
                        " DcoumentRecDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("DcoumentRecDt"), intDtFormat), intDtFormat) & ", " & _
                        " FCRNo = '" & Replace(Trim(dtHdr.Rows(0).Item("FCRNo")), "'", "''") & "', " & _
                        " FCRDate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("FCRDate"), intDtFormat), intDtFormat) & ", " & _
                        " ETD = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ETD"), intDtFormat), intDtFormat) & ", " & _
                        " ExFactoryDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ExFactoryDt"), intDtFormat), intDtFormat) & ", " & _
                        " EWDate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("EWDate"), intDtFormat), intDtFormat) & ", " & _
                        " ETAD = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ETAD"), intDtFormat), intDtFormat) & ", " & _
                        " CustomerID = " & IIf(Trim(dtHdr.Rows(0).Item("CustomerID")) = "", "Null", "'" & dtHdr.Rows(0).Item("CustomerID") & "'") & ", " & _
                        " VendorID = " & IIf(Trim(dtHdr.Rows(0).Item("VendorID")) = "", "Null", "'" & dtHdr.Rows(0).Item("VendorID") & "'") & ", " & _
                        " LRID = " & IIf(Trim(dtHdr.Rows(0).Item("LRID")) = "", "Null", "'" & dtHdr.Rows(0).Item("LRID") & "'") & ", " & _
                        " ShipTo = " & IIf(Trim(dtHdr.Rows(0).Item("ShipTo")) = "", "Null", "'" & dtHdr.Rows(0).Item("ShipTo") & "'") & ", " & _
                        " BillTo = " & IIf(Trim(dtHdr.Rows(0).Item("BillTo")) = "", "Null", "'" & dtHdr.Rows(0).Item("BillTo") & "'") & ", " & _
                        " NotifyPartyID = " & IIf(Trim(dtHdr.Rows(0).Item("NotifyPartyID")) = "", "Null", "'" & dtHdr.Rows(0).Item("NotifyPartyID") & "'") & ", " & _
                        " NotifyPartyIDs = " & IIf(Trim(dtHdr.Rows(0).Item("NotifyPartyIDs")) = "", "Null", "'" & dtHdr.Rows(0).Item("NotifyPartyIDs") & "'") & ", " & _
                        " CustomerBankID = " & IIf(Trim(dtHdr.Rows(0).Item("CustomerBankID")) = "", "Null", "'" & dtHdr.Rows(0).Item("CustomerBankID") & "'") & ", " & _
                        " VendorBankID = " & IIf(Trim(dtHdr.Rows(0).Item("VendorBankID")) = "", "Null", "'" & dtHdr.Rows(0).Item("VendorBankID") & "'") & ", " & _
                        " ShippingBill = " & dtHdr.Rows(0).Item("ShippingBill") & ", " & _
                        " PreCarrigeBy = '" & Replace(Trim(dtHdr.Rows(0).Item("PreCarrigeBy")), "'", "''") & "', " & _
                        " PlaceReceipt = '" & Replace(Trim(dtHdr.Rows(0).Item("PlaceReceipt")), "'", "''") & "', " & _
                        " ShipVia = " & IIf(Trim(dtHdr.Rows(0).Item("ShipVia")) = "", "Null", "'" & dtHdr.Rows(0).Item("ShipVia") & "'") & ", " & _
                        " ShippingMark = " & IIf(Trim(dtHdr.Rows(0).Item("ShippingMark")) = "", "Null", "'" & dtHdr.Rows(0).Item("ShippingMark") & "'") & ", " & _
                        " PortofLoading = " & IIf(Trim(dtHdr.Rows(0).Item("PortofLoading")) = "", "Null", "'" & dtHdr.Rows(0).Item("PortofLoading") & "'") & ", " & _
                        " PortofDischarge = " & IIf(Trim(dtHdr.Rows(0).Item("PortofDischarge")) = "", "Null", "'" & dtHdr.Rows(0).Item("PortofDischarge") & "'") & ", " & _
                        " FinalDestinaton = '" & Replace(Trim(dtHdr.Rows(0).Item("FinalDestinaton")), "'", "''") & "', " & _
                        " BoxDimnUnit = " & Val(dtHdr.Rows(0).Item("BoxDimnUnit")) & ", " & _
                        " TotalNoCarton = " & dtHdr.Rows(0).Item("TotalNoCarton") & ", " & _
                        " TotalCBM = " & dtHdr.Rows(0).Item("TotalCBM") & ", " & _
                        " TotalGrossWt = " & dtHdr.Rows(0).Item("TotalGrossWt") & ", " & _
                        " TotaNetWt = " & dtHdr.Rows(0).Item("TotaNetWt") & ", " & _
                        " CartonSeries = '" & Replace(Trim(dtHdr.Rows(0).Item("CartonSeries")), "'", "''") & "', " & _
                        " CartonSeriesPrefix = '" & Replace(Trim(dtHdr.Rows(0).Item("CartonSeriesPrefix")), "'", "''") & "', " & _
                        " CartonSeriesSuffix = '" & Replace(Trim(dtHdr.Rows(0).Item("CartonSeriesSuffix")), "'", "''") & "', " & _
                        " " & _
                        " ChallanDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ChallanDt"), intDtFormat), intDtFormat) & ", " & _
                        " " & _
                        " ICSeqNo = " & Val(dtHdr.Rows(0).Item("ICSeqNo")) & ", " & _
                        " ICSeqNo1 = " & Val(dtHdr.Rows(0).Item("ICSeqNo1")) & ", " & _
                        " ICNo =" & IIf(Trim(dtHdr.Rows(0).Item("ICNo")) = "", "Null", "'" & Replace(Trim(dtHdr.Rows(0).Item("ICNo")), "'", "''") & "'") & " ," & _
                        " ICText =" & IIf(Trim(dtHdr.Rows(0).Item("ICText")) = "", "Null", "'" & Replace(Trim(dtHdr.Rows(0).Item("ICText")), "'", "''") & "'") & " ," & _
                        " ICInspectionDate=" & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ICInspectionDate"), intDtFormat), intDtFormat) & ", " & _
                        " ICGLDate=" & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ICGLDate"), intDtFormat), intDtFormat) & ", " & _
                        " ICSign1 = " & IIf(Trim(dtHdr.Rows(0).Item("ICSign1")) = "", "Null", "'" & dtHdr.Rows(0).Item("ICSign1") & "'") & ", " & _
                        " ICSign2 = " & IIf(Trim(dtHdr.Rows(0).Item("ICSign2")) = "", "Null", "'" & dtHdr.Rows(0).Item("ICSign2") & "'") & ", " & _
                        " ICDateCaption = " & IIf(Trim(dtHdr.Rows(0).Item("ICDateCaption")) = "", "Null", "'" & dtHdr.Rows(0).Item("ICDateCaption") & "'") & ", " & _
                        " ICInspDateCaption = " & IIf(Trim(dtHdr.Rows(0).Item("ICInspDateCaption")) = "", "Null", "'" & dtHdr.Rows(0).Item("ICInspDateCaption") & "'") & ", " & _
                        " " & _
                        " LCNo = '" & dtHdr.Rows(0).Item("LCNo") & "', " & _
                        " PaymentID = " & IIf(Trim(dtHdr.Rows(0).Item("PaymentID")) = "", "Null", "'" & dtHdr.Rows(0).Item("PaymentID") & "'") & ", " & _
                        " CurrencyID = " & IIf(Trim(dtHdr.Rows(0).Item("CurrencyID")) = "", "Null", "'" & dtHdr.Rows(0).Item("CurrencyID") & "'") & ", " & _
                        " ConRateINR = " & dtHdr.Rows(0).Item("ConRateINR") & ", " & _
                        " " & _
                        " vGoodsValue = " & dtHdr.Rows(0).Item("vGoodsValue") & ", " & _
                        " Remarks = " & "'" & dtHdr.Rows(0).Item("Remarks") & "'" & ", " & _
                        " vFreight = " & dtHdr.Rows(0).Item("vFreight") & ", " & _
                        " vInsurance = " & dtHdr.Rows(0).Item("vInsurance") & ", " & _
                        " vDuty = " & dtHdr.Rows(0).Item("vDuty") & ", " & _
                        " vForwarding = " & dtHdr.Rows(0).Item("vForwarding") & ", " & _
                        " vCommission = " & dtHdr.Rows(0).Item("vCommission") & ", " & _
                        " vDiscount = " & dtHdr.Rows(0).Item("vDiscount") & ", " & _
                        " vOtherDdn = " & dtHdr.Rows(0).Item("vOtherDdn") & ", " & _
                        " vHandlingCharges = " & dtHdr.Rows(0).Item("vHandlingCharges") & ", " & _
                        " vAdditionalCharges = " & dtHdr.Rows(0).Item("vAdditionalCharges") & ", " & _
                        " vInvoiceValue = " & dtHdr.Rows(0).Item("vInvoiceValue") & ", " & _
                        " vFOBValue = " & dtHdr.Rows(0).Item("vFOBValue") & ", " & _
                        " vPOAdvances = " & dtHdr.Rows(0).Item("vPOAdvances") & ", " & _
                        " " & _
                        " vGoodsValueINR = " & dtHdr.Rows(0).Item("vGoodsValueINR") & ", " & _
                        " vFreightINR = " & dtHdr.Rows(0).Item("vFreightINR") & ", " & _
                        " vInsuranceINR = " & dtHdr.Rows(0).Item("vInsuranceINR") & ", " & _
                        " vDutyINR = " & dtHdr.Rows(0).Item("vDutyINR") & ", " & _
                        " vForwardingINR = " & dtHdr.Rows(0).Item("vForwardingINR") & ", " & _
                        " vCommissionINR = " & dtHdr.Rows(0).Item("vCommissionINR") & ", " & _
                        " vDiscountINR = " & dtHdr.Rows(0).Item("vDiscountINR") & ", " & _
                        " vOtherDdnINR = " & dtHdr.Rows(0).Item("vOtherDdnINR") & ", " & _
                        " vHandlingChargesINR = " & dtHdr.Rows(0).Item("vHandlingChargesINR") & ", " & _
                        " vAdditionalChargesINR = " & dtHdr.Rows(0).Item("vAdditionalChargesINR") & ", " & _
                        " vInvoiceValueINR = " & dtHdr.Rows(0).Item("vInvoiceValueINR") & ", " & _
                        " vFOBValueINR = " & dtHdr.Rows(0).Item("vFOBValueINR") & ", " & _
                        " vPOAdvancesINR = " & dtHdr.Rows(0).Item("vPOAdvancesINR") & ", " & _
                        " DBKApplicable = " & dtHdr.Rows(0).Item("DBKApplicable") & ", " & _
                        " " & _
                        " TaxType = " & dtHdr.Rows(0).Item("TaxType") & ", " & _
                        " WithForm = " & dtHdr.Rows(0).Item("WithForm") & ", " & _
                        " FormTypeID = " & IIf(Trim(dtHdr.Rows(0).Item("FormTypeID")) = "", "Null", "'" & dtHdr.Rows(0).Item("FormTypeID") & "'") & ", " & _
                        " ShipmentTerms = " & strShipmentTerm & ", " & _
                        " InvValueForMIS = " & dtHdr.Rows(0).Item("InvValueForMIS") & ", " & _
                        " InvValueForCommissionNote = " & dtHdr.Rows(0).Item("InvValueForCommissionNote") & ", " & _
                        " " & _
                        " InvFreight = " & dtHdr.Rows(0).Item("InvFreight") & ", " & _
                        " InvInsurance = " & dtHdr.Rows(0).Item("InvInsurance") & ", " & _
                        " InvDuty = " & dtHdr.Rows(0).Item("InvDuty") & ", " & _
                        " InvForwarding = " & dtHdr.Rows(0).Item("InvForwarding") & ", " & _
                        " InvCommission = " & dtHdr.Rows(0).Item("InvCommission") & ", " & _
                        " InvDiscount = " & dtHdr.Rows(0).Item("InvDiscount") & ", " & _
                        " InvOtherDdn = " & dtHdr.Rows(0).Item("InvOtherDdn") & ", " & _
                        " InvHandlingCharges = " & dtHdr.Rows(0).Item("InvHandlingCharges") & ", " & _
                        " InvAdditionalCharges = " & dtHdr.Rows(0).Item("InvAdditionalCharges") & ", " & _
                        " InvPOAdvances = " & dtHdr.Rows(0).Item("InvPOAdvances") & ", " & _
                        " " & _
                        " FOBFreight = " & dtHdr.Rows(0).Item("FOBFreight") & ", " & _
                        " FOBInsurance = " & dtHdr.Rows(0).Item("FOBInsurance") & ", " & _
                        " FOBDuty = " & dtHdr.Rows(0).Item("FOBDuty") & ", " & _
                        " FOBForwarding = " & dtHdr.Rows(0).Item("FOBForwarding") & ", " & _
                        " FOBCommission = " & dtHdr.Rows(0).Item("FOBCommission") & ", " & _
                        " FOBDiscount = " & dtHdr.Rows(0).Item("FOBDiscount") & ", " & _
                        " FOBOtherDdn = " & dtHdr.Rows(0).Item("FOBOtherDdn") & ", " & _
                        " FOBHandlingCharges = " & dtHdr.Rows(0).Item("FOBHandlingCharges") & ", " & _
                        " FOBAdditionalCharges = " & dtHdr.Rows(0).Item("FOBAdditionalCharges") & ", " & _
                        " FOBPOAdvances = " & dtHdr.Rows(0).Item("FOBPOAdvances") & ", "

                    If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~71~52")) = 1 And Trim(Request("txtInvVesselDescr")) <> "" Then
                        strQry &= " InvVesselDescr = '" & Replace(Trim(dtHdr.Rows(0).Item("InvVesselDescr")), "'", "''") & "', " & _
                            " InvContainerNo = '" & Replace(Trim(dtHdr.Rows(0).Item("InvContainerNo")), "'", "''") & "', " & _
                            " InvAWBNo = '" & Replace(Trim(dtHdr.Rows(0).Item("InvAWBNo")), "'", "''") & "', " & _
                            " InvAWBDate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InvAWBDate"), intDtFormat), intDtFormat) & ", "
                    End If

                    strQry &= " POLogID = " & IIf(dtHdr.Rows(0).Item("POLogStatusID") = "", "Null", "'" & dtHdr.Rows(0).Item("POLogStatusID") & "'") & ", " & _
                        " POLogStatusChangeID= " & IIf(dtHdr.Rows(0).Item("POLogStatusChangeID") = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("POLogStatusChangeID")) & "'") & ", " & _
                        " POLogStatusChangeDescr= " & IIf(dtHdr.Rows(0).Item("POLogStatusChangeDescr") = "", "''", "'" & Replace(Trim(dtHdr.Rows(0).Item("POLogStatusChangeDescr")), "'", "''") & "'") & ", " & _
                        " Status = '" & strStatusCode & "', recEnable=1, recDirty=1, recDt=getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                        " Where pRowID =  '" & strpRowID & "' "
                    If CommonFxn.ExecuteQuery(strQry, strpRowID, "Updation", "InvoiceHdr") < 0 Then
                        CommonFxn.ExecuteQuery("Rollback Tran")
                        ErrorCode2Msg("Could not Update Invoice Header Information !!")
                        Exit Sub
                    End If
                Else
                    strpRowID = CommonFxn.GenerateNewID("InvoiceHdr")
                    Dim strInvNo As String = ""
                    If Trim(strpRowID) = "" Then strInvNo = FrontObject.removeZeros(strpRowID, 3)
                    If Trim(dtHdr.Rows(0).Item("AssoInvID")) = "" Then
                        strQry = " Insert into InvoiceHdr ( pRowID, LocID, POType, InvNo, InvDt, /* ETD, ExFactoryDt, */ " & _
                        " CustomerID, VendorID, CompanyID, FinYearID, LRID, IsShipTo, ShipTo, BillTo, " & _
                        "  CustomerBankID, VendorBankID, " & _
                        " PreCarrigeBy, PlaceReceipt, ShipVia, PortofLoading, PortofDischarge, FinalDestinaton, " & _
                        " LCNo, PaymentID, CurrencyID, ConRateINR, POLogID, " & _
                        " Status, recEnable, recDirty, recAddUser, recUser,AssoInvHdrID, InvRefNo) " & _
                        " Values ('" & strpRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & Format(intPOTypeID, "00") & "', " & _
                        " '" & Replace(Trim(strInvNo), "'", "''") & "', " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InvDt"), intDtFormat), intDtFormat) & ", " & _
                        " /* " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ETD"), intDtFormat), intDtFormat) & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ExFactoryDt"), intDtFormat), intDtFormat) & ", " & _
                        " */ " & IIf(Trim(dtHdr.Rows(0).Item("CustomerID")) = "", "Null", "'" & dtHdr.Rows(0).Item("CustomerID") & "'") & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("VendorID")) = "", "Null", "'" & dtHdr.Rows(0).Item("VendorID") & "'") & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("CompanyID")) = "", "Null", "'" & dtHdr.Rows(0).Item("CompanyID") & "'") & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("FinYearID")) = "", "Null", "'" & dtHdr.Rows(0).Item("FinYearID") & "'") & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("LRID")) = "", "Null", "'" & dtHdr.Rows(0).Item("LRID") & "'") & ",0, " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("ShipTo")) = "", "Null", "'" & dtHdr.Rows(0).Item("ShipTo") & "'") & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("BillTo")) = "", "Null", "'" & dtHdr.Rows(0).Item("BillTo") & "'") & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("CustomerBankID")) = "", "Null", "'" & dtHdr.Rows(0).Item("CustomerBankID") & "'") & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("VendorBankID")) = "", "Null", "'" & dtHdr.Rows(0).Item("VendorBankID") & "'") & ", " & _
                        " " & _
                        " '" & Replace(Trim(dtHdr.Rows(0).Item("PreCarrigeBy")), "'", "''") & "', " & _
                        " '" & Replace(Trim(dtHdr.Rows(0).Item("PlaceReceipt")), "'", "''") & "', " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("ShipVia")) = "", "Null", "'" & dtHdr.Rows(0).Item("ShipVia") & "'") & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("ShippingMark")) = "", "Null", "'" & dtHdr.Rows(0).Item("ShippingMark") & "'") & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("PortofLoading")) = "", "Null", "'" & dtHdr.Rows(0).Item("PortofLoading") & "'") & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("PortofDischarge")) = "", "Null", "'" & dtHdr.Rows(0).Item("PortofDischarge") & "'") & ", " & _
                        " '" & Replace(Trim(dtHdr.Rows(0).Item("FinalDestinaton")), "'", "''") & "', " & _
                        " " & _
                        " '" & Replace(Trim(dtHdr.Rows(0).Item("LCNo")), "'", "''") & "', " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("PaymentID")) = "", "Null", "'" & dtHdr.Rows(0).Item("PaymentID") & "'") & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("CurrencyID")) = "", "Null", "'" & dtHdr.Rows(0).Item("CurrencyID") & "'") & ", " & _
                        " " & dtHdr.Rows(0).Item("ConRateINR") & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("POLogStatusID")) = "", "Null", "'" & dtHdr.Rows(0).Item("POLogStatusID") & "'") & ", " & _
                        " " & _
                        " '00', 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "','" & Trim(strAssiInvID) & "'," & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("InvRefNo")) = "", "Null", "'" & dtHdr.Rows(0).Item("InvRefNo") & "'") & _
                        " ) "
                    Else
                        strQry = " Insert into InvoiceHdr ( pRowID, LocID, POType, InvNo, InvDt, ETD,/*  ExFactoryDt, */ " & _
                        " CustomerID, VendorID, CompanyID, FinYearID, LRID, IsShipTo, ShipTo, BillTo, " & _
                        "  CustomerBankID, VendorBankID, " & _
                        " PreCarrigeBy, PlaceReceipt, ShipVia, PortofLoading, PortofDischarge, FinalDestinaton, " & _
                        " LCNo, PaymentID, CurrencyID, ConRateINR, POLogID, " & _
                        " Status, recEnable, recDirty, recAddUser, recUser,AssoInvHdrID ,InvVesselDescr, InvRefNo ) " & _
                        " Values ('" & strpRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & Format(intPOTypeID, "00") & "', " & _
                        " '" & Trim(dtHdr.Rows(0).Item("InvNo")) & "', " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InvDt"), intDtFormat), intDtFormat) & ", " & _
                        "  " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ETD"), intDtFormat), intDtFormat) & ", " & _
                        " /* " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ExFactoryDt"), intDtFormat), intDtFormat) & ", " & _
                        " */ " & IIf(Trim(dtHdr.Rows(0).Item("CustomerID")) = "", "Null", "'" & dtHdr.Rows(0).Item("CustomerID") & "'") & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("VendorID")) = "", "Null", "'" & dtHdr.Rows(0).Item("VendorID") & "'") & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("CompanyID")) = "", "Null", "'" & dtHdr.Rows(0).Item("CompanyID") & "'") & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("FinYearID")) = "", "Null", "'" & dtHdr.Rows(0).Item("FinYearID") & "'") & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("LRID")) = "", "Null", "'" & dtHdr.Rows(0).Item("LRID") & "'") & ",0, " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("ShipTo")) = "", "Null", "'" & dtHdr.Rows(0).Item("ShipTo") & "'") & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("BillTo")) = "", "Null", "'" & dtHdr.Rows(0).Item("BillTo") & "'") & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("CustomerBankID")) = "", "Null", "'" & dtHdr.Rows(0).Item("CustomerBankID") & "'") & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("VendorBankID")) = "", "Null", "'" & dtHdr.Rows(0).Item("VendorBankID") & "'") & ", " & _
                        " " & _
                        " '" & Replace(Trim(dtHdr.Rows(0).Item("PreCarrigeBy")), "'", "''") & "', " & _
                        " '" & Replace(Trim(dtHdr.Rows(0).Item("PlaceReceipt")), "'", "''") & "', " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("ShipVia")) = "", "Null", "'" & dtHdr.Rows(0).Item("ShipVia") & "'") & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("ShippingMark")) = "", "Null", "'" & dtHdr.Rows(0).Item("ShippingMark") & "'") & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("PortofLoading")) = "", "Null", "'" & dtHdr.Rows(0).Item("PortofLoading") & "'") & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("PortofDischarge")) = "", "Null", "'" & dtHdr.Rows(0).Item("PortofDischarge") & "'") & ", " & _
                        " '" & Replace(Trim(dtHdr.Rows(0).Item("FinalDestinaton")), "'", "''") & "', " & _
                        " " & _
                        " '" & Replace(Trim(dtHdr.Rows(0).Item("LCNo")), "'", "''") & "', " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("PaymentID")) = "", "Null", "'" & dtHdr.Rows(0).Item("PaymentID") & "'") & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("CurrencyID")) = "", "Null", "'" & dtHdr.Rows(0).Item("CurrencyID") & "'") & ", " & _
                        " " & dtHdr.Rows(0).Item("ConRateINR") & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("POLogStatusID")) = "", "Null", "'" & dtHdr.Rows(0).Item("POLogStatusID") & "'") & ", " & _
                        " " & _
                        " '00', 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "','" & Trim(strAssiInvID) & "' , '" & Trim(dtHdr.Rows(0).Item("InvVesselDescr")) & "'," & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("InvRefNo")) = "", "Null", "'" & dtHdr.Rows(0).Item("InvRefNo") & "'") & _
                        " ) "
                    End If



                    If CommonFxn.ExecuteQuery(strQry, strpRowID, "Insertion", "InvoiceHdr") < 0 Then
                        CommonFxn.ExecuteQuery("Rollback Tran")
                        ErrorCode2Msg("Could not Generate Invoice Header!!")
                        strpRowID = ""
                        Exit Sub
                    End If
                    ' -- Genrate Invoice No. --------------------------------------------------------
                    If Not CommonFxn.CodeGenerationLogic.GenerateNumber("71", strpRowID) Then
                        CommonFxn.ExecuteQuery("Rollback Tran")
                        ErrorCode2Msg("Could not Generate " & Trim(strInvoiceNoCaption) & "!")
                        strpRowID = ""
                        Exit Sub
                    End If
                End If

            End If

            'To maintain Status Log-----------------------------------
            If dtHdr.Rows(0).Item("POStatusDirty") = 1 Then
                If Not SaveStatusChange() Then Exit Sub
            End If

            ' -- Save Item Details ----------------------------------------------------------
            If blnDtlDirty Then
                If Not SaveItemDetails() Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Exit Sub
                End If
            End If

            If Not GetAndInsertPOItems() Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                Exit Sub
            End If
            ' -------------------------------------------------------------------------------
            ' To update shipped qty on invoice ready for Divine by Anoop 
            'If blnUpdateShippedQty Then
            '    If (UCase(sender.id) = "BTNREADY") Then
            '        POFxn.UpdateShipValue(strpRowID, 1)
            '    End If
            'End If

            '-----------------------------------------------------------------------------------

            ' -- Save Packing Details -------------------------------------------------------
            If blnShowPackDetails Then
                If blnPackDirty Then
                    If Not SavePackDetails() Then
                        CommonFxn.ExecuteQuery("Rollback Tran")
                        Exit Sub
                    End If
                End If
            ElseIf UCase(sender.id) = "BTNREADY" Then
                If Not AutoSavePackDetails() Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Exit Sub
                End If
            End If

            ' -------------------------------------------------------------------------------

            ' --- Save Tax Details -----------------------------------------------
            If blnTaxDirty And (intPOTypeID = 26 Or intPOTypeID = 76) Then
                If Not SaveTaxDetails() Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    Exit Sub
                End If
            End If
            ' --------------------------------------------------------------------

            ' UpdateInvoiceValues()
            If intPOTypeID = 26 Or intPOTypeID = 76 Then
                POFxn.RecalculateInvoiceValuesDomestic(strpRowID)
            Else
                POFxn.RecalculateInvoiceValues(strpRowID)
            End If

            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~71~52")) = 1 Then
                POFxn.UpdateShipValue(strpRowID, 1)
            End If

            CommonFxn.ExecuteQuery("Commit Tran")
            Dim strOldInc = strAssiInvID
            strAssiInvID = ""
            ' ======================================================================================================




            ' ============== Post Save, if Ready ===================================================================
            If UCase(sender.id) = "BTNREADY" Then
                ' -- Verify If Packing is complete ----------------------------------------------
                If IsPackingApplicable And blnShowPackDetails Then
                    blnPackingPending = POFxn.IsPackingDone(strpRowID)
                    If blnPackingPending Then
                        CommonFxn.ExecuteQuery("Update InvoiceHdr set Status='20', " & _
                            " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " Where pRowID = '" & strpRowID & "' ")
                    End If
                End If
                ' -------------------------------------------------------------------------------

                If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~71~52")) = 1 Then
                    ' -- To Update Vessel / AWB Details ---------------------------------------------
                    If Not AutoVesselDetails() Then
                        CommonFxn.ExecuteQuery("Update InvoiceHdr set Status='00', " & _
                            " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " Where pRowID = '" & strpRowID & "' ")
                        Exit Sub
                    End If
                    ' -------------------------------------------------------------------------------                    
                    UpdatePOStatus(dtHdr.Rows(0).Item("VesselID"))
                Else
                    ' -- Linking Invoice - Move to AWB ----------------------------------------------
                    If Val(Request("hdLinkInvoiceToVessel")) = 1 And (Not blnShowPackDetails Or Not IsPackingApplicable Or Not blnPackingPending) Then
                        Response.Redirect("" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Shipping/InvoiceToVessel.aspx?OptionID=301034000&InvoiceHdrID=" & Trim(strpRowID) & "")
                        Exit Sub
                    End If
                    ' -------------------------------------------------------------------------------
                    ''Changes don by NT on 22 Feb'2011 for Closed the PO
                    'If Not IsDBNull(dtHdr.Rows(0).Item("ETD")) Then
                    'End If
                End If
            End If
            ' ======================================================================================================
            ' ============== Deducte Agent Commission===========================================================================
            'If UCase(sender.id) = "BTNREADY" Then
            '    If blnAgentCommission Then

            '        Dim strSaveAgentWiseCommissionDelete As String

            '        strSaveAgentWiseCommissionDelete = "Delete From Calculate_AgentCommissionSetup where InvoiceHdrId= '" & strpRowID & "'"
            '        CommonFxn.ExecuteQuery(strSaveAgentWiseCommissionDelete)
            '        strInvoiceHdrId = "Exec Search_AgentCommissionIem @InvoicepRowID='" & strpRowID & "'"
            '        dsInvoiceHdrid = CommonFxn.GetData(strInvoiceHdrId)
            '        dtInvoiceHdrCount = dsInvoiceHdrid.Tables(0)
            '        If dtInvoiceHdrCount.Rows.Count > 0 Then

            '            For introw = 0 To dtInvoiceHdrCount.Rows.Count - 1

            '                Dim strinvoiceHdrID As String = dtInvoiceHdrCount.Rows(introw)("INVOICEPROWID").ToString()
            '                Dim strItemId As String = dtInvoiceHdrCount.Rows(introw)("POItemHdrID").ToString()
            '                Dim dblInvoiceNetValue As Decimal = dtInvoiceHdrCount.Rows(introw)("NetValue")
            '                strPOIDWithItemID = "Exec Search_AgentCommissionItemWisePOID @ItemID='" & strItemId & "'"
            '                dsPOIDWithInvoiceHdrID = CommonFxn.GetData(strPOIDWithItemID)
            '                dtInvoiceHdrWithPO = dsPOIDWithInvoiceHdrID.Tables(0)
            '                If dtInvoiceHdrWithPO.Rows.Count > 0 Then
            '                    For InvoiceHdrWithPO = 0 To dtInvoiceHdrWithPO.Rows.Count - 1
            '                        Dim strCommissionPOID As String = dtInvoiceHdrWithPO.Rows(InvoiceHdrWithPO)("POID").ToString()
            '                        Dim strPrice As Decimal = dtInvoiceHdrWithPO.Rows(InvoiceHdrWithPO)("Price").ToString()
            '                        Dim strFactoryPrice As Decimal = dtInvoiceHdrWithPO.Rows(InvoiceHdrWithPO)("LDP").ToString()
            '                        Dim dblQTYCommission As Decimal = dtInvoiceHdrWithPO.Rows(InvoiceHdrWithPO)("Qty").ToString()
            '                        strAgentCommissionQry = "Exec Search_AgentWITHPOID @POID='" & strCommissionPOID & "', @ItemId='" & strItemId & "'"
            '                        dsAgentID = CommonFxn.GetData(strAgentCommissionQry)
            '                        dtAgentID = dsAgentID.Tables(0)
            '                        For intAgentCount = 0 To dtAgentID.Rows.Count - 1
            '                            Dim AgentId As String = dtAgentID.Rows(intAgentCount)("AgentID").ToString()

            '                            Dim SaleCommissionTypeID As String = dtAgentID.Rows(intAgentCount)("AgentCommissionTypeId").ToString()
            '                            Dim AgentCommissionPer As String = dtAgentID.Rows(intAgentCount)("AgentSalesCommission").ToString()
            '                            Dim strAgentLocId As String = CommonFxn.ApplicationValues.Item("Location")
            '                            strAgentFinalCommission = "Exec Calculate_MultipleAgentCommission @LOCID='" & strAgentLocId & "', @POHdrID='" & strCommissionPOID & "',@POItemID='" & strItemId & "',@InvoiceHdrId='" & strinvoiceHdrID & "',@InvoiceNetValue='" & dblInvoiceNetValue & "',@AgentID='" & AgentId & "',@SaleCommissionTypeID='" & Trim(SaleCommissionTypeID) & "',@AgentCommission='" & AgentCommissionPer & "',@Price='" & strPrice & "',@FactoryPrice='" & strFactoryPrice & "',@Quantity='" & dblQTYCommission & "'"
            '                            dsAgentCommissiondeducte = CommonFxn.GetData(strAgentFinalCommission)
            '                            dtAgentCommissiondeducte = dsAgentCommissiondeducte.Tables(0)
            '                            If dtAgentCommissiondeducte.Rows.Count > 0 Then
            '                                Dim DeductedCommissionAmount As Decimal = dtAgentCommissiondeducte.Rows(0)("deductedCommissionValue")
            '                                Dim strNewPOROWID, strAgentDeducteCommission As String
            '                                strNewPOROWID = CommonFxn.GenerateNewID("Calculate_AgentCommissionSetup")
            '                                strAgentDeducteCommission = " EXEC Insert_MultipleAgentCommissionWithSaleCommissionType @pRowID='" & strNewPOROWID & "', @LocID='" & CommonFxn.ApplicationValues.Item("Location") & "',@POHdrID='" & strCommissionPOID & "',@POItemID='" & strItemId & "',@InvoiceHdrId='" & strinvoiceHdrID & "', @LiasionAgency='" & AgentId & "' , @AgentCommissionTypeId= '" & SaleCommissionTypeID & "',@AgentSalesCommission= '" & AgentCommissionPer & "', @AgentdeducteCommisisonValue='" & DeductedCommissionAmount & "' ,@recEnable=1, @recUser='" & CommonFxn.User.ID & "', @recDt= ''"
            '                                If CommonFxn.ExecuteQuery(strAgentDeducteCommission, strpRowID, "Insertion", "pRowID") < 0 Then
            '                                    CommonFxn.ExecuteQuery("Rollback Tran")
            '                                    ErrorCode2Msg("Could not Agent Commission Details!!")
            '                                    Exit Sub
            '                                End If
            '                            End If

            '                        Next
            '                    Next


            '                End If

            '            Next

            '        End If
            '    End If
            'End If

            ' ======================================================================================================

            ' ============== Save Values ===========================================================================
            LoadDataTables()
            If UCase(sender.id) = "BTNREADY" And blnShowPackDetails And IsPackingApplicable And blnPackingPending Then
                ErrorCode2Msg("Some of the items, though invoiced, but still pending to pack!!")
            Else
                ErrorCode2Msg()
            End If
            intCloseMe = IIf(UCase(sender.id) = "BTNCANCEL", 1, 0)
            blnRefresh = True
            If Trim(strOldInc) <> "" Then Response.Redirect("~/Shipping/InvoiceEntry.aspx?OptionId=301031000&pRowID=" & strpRowID & "&Mode=1&Param=&AssoInvID=")
            strOldInc = ""
        End Sub

#Region " Update PO Status "
        Private Function UpdatePOStatus(ByVal strVesselID As String) As Boolean
            Dim strQry, strSelect, strJoin As String
            Dim intLoop As Integer
            strSelect = ""
            strJoin = ""

            ' If condition added by Mohit on 24 Nov 2014 to support coditional closing of PO
            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~71~53")) = 1 Then
                strJoin = " Inner Join POItemDtl On POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                  " Inner Join POTnA On POTnA.POItemDtlRowID = POItemDtl.pRowID And POTnA.recEnable = 1"
                strSelect = ", POTnA.ActualDt"
            End If

            ' ----------- Fetch PO Item that can be closed ---------------------------
            strQry = "Select POItemHdr.pRowID " & strSelect & _
                  " From POItemHdr " & _
                  " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID And (Convert(int,POHdr.Status) < 50 Or Convert(int,POHdr.Status) >= 70) " & _
                  " Inner Join AssoHeader cust on cust.pRowID = POHdr.CustomerID " & _
                  " " & strJoin & _
                  " Where POItemHdr.Status < 50 " & _
                  "       And POItemHdr.pRowID in (Select iItem.POItemHdrID " & _
                  "           From VesselAWBDtl AWB " & _
                  "           Inner join InvoiceHdr iHdr On iHdr.AWBNo = AWB.pRowID " & _
                  "           Inner join InvoicePODtl iItem On iItem.InvHdrID = iHdr.pRowID " & _
                  "           Where AWB.VesselHdrID = '" & strVesselID & "') " & _
                  "       And (POItemHdr.Qty * (Convert(smallmoney,100-cust.ShortageAllowed)/100)) " & _
                  "               <= ISNULL((Select Sum(invItem.ShippedQty) From InvoicePODtl invItem " & _
                  "                           Inner Join InvoiceHdr invHdr on invHdr.pRowID = invItem.InvHdrID " & _
                  "                           Inner Join VesselAWBDtl invAWB on invAWB.pRowID = invHdr.AWBNo " & _
                  "                           Inner Join VesselHeader vslHdr on vslHdr.pRowID = invAWB.VesselHdrID And vslHdr.ActETD is not null " & _
                  "                           Where invItem.PoItemHdrID = PoItemHdr.pRowID),0) "
            DataSet = CommonFxn.GetData(strQry)

            ' If condition added by Mohit on 24 Nov 2014 to support coditional closing of PO
            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~71~53")) = 1 Then
                If Not IsNothing(DataSet.Tables(0)) AndAlso DataSet.Tables(0).Select("ActualDt is null").Length > 0 Then Return False
            End If
            ' ------------------------------------------------------------------------

            ' ----------- Mark PO Item(s) as Closed ---------------------------------
            strQry = "Update POItemHdr Set Status = 65 " & _
                " From POItemHdr " & _
                " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID And (Convert(int,POHdr.Status) < 50 Or Convert(int,POHdr.Status) >= 70) " & _
                " Inner Join AssoHeader cust on cust.pRowID = POHdr.CustomerID " & _
                " Where POItemHdr.Status < 50 " & _
                "       And POItemHdr.pRowID in (Select iItem.POItemHdrID " & _
                "           From VesselAWBDtl AWB " & _
                "           Inner join InvoiceHdr iHdr On iHdr.AWBNo = AWB.pRowID " & _
                "           Inner join InvoicePODtl iItem On iItem.InvHdrID = iHdr.pRowID " & _
                "           Where AWB.VesselHdrID = '" & strVesselID & "') " & _
                "       And (POItemHdr.Qty * (Convert(smallmoney,100-cust.ShortageAllowed)/100)) " & _
                "               <= ISNULL((Select Sum(invItem.ShippedQty) From InvoicePODtl invItem " & _
                "                           Inner Join InvoiceHdr invHdr on invHdr.pRowID = invItem.InvHdrID " & _
                "                           Inner Join VesselAWBDtl invAWB on invAWB.pRowID = invHdr.AWBNo " & _
                "                           Inner Join VesselHeader vslHdr on vslHdr.pRowID = invAWB.VesselHdrID And vslHdr.ActETD is not null " & _
                "                           Where invItem.PoItemHdrID = PoItemHdr.pRowID),0) "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            ' ------------------------------------------------------------------------

            ' ----------- Update PO Item(s) Mod Log ----------------------------------
            If Not IsNothing(DataSet.Tables(0)) Then
                For intLoop = 0 To DataSet.Tables(0).Rows.Count - 1
                    If (POFxn.InsertModLog("048", DataSet.Tables(0).Rows(intLoop).Item("pRowID"), "POItemHdr", "PO Item Status changed to Closed")) < 0 Then Return False
                Next
            End If
            ' ------------------------------------------------------------------------

            ' ----------- Fetch POs That has all its Items Closed --------------------
            strQry &= " Select POHdr.pRowID  " & _
                " From POHdr  " & _
                " Where (Convert(int,POHdr.Status) < 50 Or Convert(int,POHdr.Status) >= 70) " & _
                "       And POHdr.pRowID in (Select POItemHdr.POID " & _
                "           From VesselAWBDtl AWB " & _
                "           Inner join InvoiceHdr iHdr On iHdr.AWBNo = AWB.pRowID " & _
                "           Inner join InvoicePODtl iItem On iItem.InvHdrID = iHdr.pRowID " & _
                "           Inner join POItemHdr On POItemHdr.pRowID = iItem.POItemHdrID " & _
                "           Where POItemHdr.POID = POHdr.pRowID And AWB.VesselHdrID = '" & strVesselID & "') " & _
                "       And ISNULL((Select Count(*) From POItemHdr POItem " & _
                "           Where POItem.POID = POHdr.pRowID And POItem.Status < 50),0) <= 0 "
            DataSet = CommonFxn.GetData(strQry)
            ' ------------------------------------------------------------------------

            ' ----------- Mark PO(s) as Closed ---------------------------------------
            strQry = "Update POHdr set Status = '65' " & _
                " From POHdr  " & _
                " Where (Convert(int,POHdr.Status) < 50 Or Convert(int,POHdr.Status) >= 70) " & _
                "       And POHdr.pRowID in (Select POItemHdr.POID " & _
                "           From VesselAWBDtl AWB " & _
                "           Inner join InvoiceHdr iHdr On iHdr.AWBNo = AWB.pRowID " & _
                "           Inner join InvoicePODtl iItem On iItem.InvHdrID = iHdr.pRowID " & _
                "           Inner join POItemHdr On POItemHdr.pRowID = iItem.POItemHdrID " & _
                "           Where POItemHdr.POID = POHdr.pRowID And AWB.VesselHdrID = '" & strVesselID & "') " & _
                "       And ISNULL((Select Count(*) From POItemHdr POItem " & _
                "           Where POItem.POID = POHdr.pRowID And POItem.Status < 50),0) <= 0 "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            ' ------------------------------------------------------------------------

            ' ----------- Update PO(s) Mod Log ---------------------------------------
            If Not IsNothing(DataSet.Tables(0)) Then
                For intLoop = 0 To DataSet.Tables(0).Rows.Count - 1
                    If (POFxn.InsertModLog("028", DataSet.Tables(0).Rows(intLoop).Item("pRowID"), "POHdr", "PO Status changed to Closed")) < 0 Then Return False
                Next
            End If
            ' ------------------------------------------------------------------------

            Return True
        End Function
#End Region
        Protected Sub btnMRApproval_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnMRApproval.ServerClick
            Dim intLoop As Integer
            Dim arrRow() As String
            Dim drDetail() As DataRow
            Dim blnError As Boolean

            arrRow = Request.Form.GetValues("chkMRApproval")
            If IsNothing(arrRow) Then Exit Sub
            blnError = False
            For intLoop = 0 To arrRow.Length - 1
                drDetail = dtItemDtl.Select("pRowID='" & Trim(arrRow(intLoop)) & "' And MRApproval is null ")
                If drDetail.Length > 0 Then
                    strQry = "Update InvoicePODtl set " & _
                    " MRApproval=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                    " Where pRowID = '" & Trim(arrRow(intLoop)) & "' "
                    If CommonFxn.ExecuteQuery(strQry, dtItemDtl.Rows(intLoop).Item("pRowID"), "Updation", "InvoicePoDtl") < 0 Then
                        blnError = True
                    End If
                End If
            Next

            LoadDataTables()
            ErrorCode2Msg(IIf(blnError, "Could not Approve some of the Item(s)!", ""))

        End Sub

        Protected Sub btnUpdateInvoice_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdateInvoice.ServerClick
            Dim intLoop As Integer
            Dim arrRow() As String
            Dim drDetail() As DataRow
            Dim blnError As Boolean

            If strpRowID <> "" Then
                strQry = "Update InvoiceHdr set " & _
                   " InvNo='" & Request("txtInvNo") & "', InvDt='" & Request("txtInvDate") & "' " & _
                   " Where pRowID =  '" & strpRowID & "' "
                If CommonFxn.ExecuteQuery(strQry, dtItemDtl.Rows(intLoop).Item("pRowID"), "Updation", "InvoicePoDtl") < 0 Then
                    blnError = True
                End If
            End If


            LoadDataTables()
            ErrorCode2Msg(IIf(blnError, "Could not Approve some of the Item(s)!", ""))

        End Sub
        Private Sub SaveStatus_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnRework.ServerClick
            ' -- Set Status -----------------------------------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If

            ' ------ Unload Invoice ---------------------------------------------------------
            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~71~52")) = 1 And Trim(dtHdr.Rows(0).Item("AWBNo")) <> "" Then
                If Not DeleteVesselDetails() Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not Unload Invoice!!")
                    Exit Sub
                End If
            End If
            ' -------------------------------------------------------------------------------

            ' ------ Rework Invoice ---------------------------------------------------------
            strQry = " Update InvoiceHdr Set Status = '00', " & _
                " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                " Where pRowID = '" & strpRowID & "' "

            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Update Invoice Header Status!!")
                Exit Sub
            End If
            ' -------------------------------------------------------------------------------
            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~71~52")) < 1 Then
                POFxn.UpdateShipValue(strpRowID, 1)
            Else
                POFxn.UpdateShipValue(dtHdr.Rows(0).Item("VesselID"), 3)
            End If
            CommonFxn.ExecuteQuery("Commit Tran")

            intCloseMe = 0
            ErrorCode2Msg()
            LoadDataTables()
            blnRefresh = True
        End Sub
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub

#Region " Generate Inspection Certificate "
        Private Function GetLastInspectionDate(ByVal strInvHdrID As String)

        End Function
#End Region

#Region " Get Header "
        Private Function GetInvoiceHeader() As Boolean
            Dim blnDirty, blnInvDtDirty, blnPOStatusDirty As Boolean
            Dim strCurrencyID, strShipViaID, strPOLogStatusID As String
            Dim TempArr(2) As String

            If Trim(Request("txtCurencyID")) = "" Then
                strCurrencyID = Trim(dtHdr.Rows(0).Item("CurrencyID"))
            Else
                strCurrencyID = Trim(Request("txtCurencyID"))
            End If


            If Trim(Request("txtShipViaID")) <> "" Then
                strShipViaID = Trim(Request("txtShipViaID"))
            ElseIf cboShipvia.Items.Count > 0 Then ' And Trim(cboShipvia.SelectedValue) <> "" Then
                strShipViaID = Trim(cboShipvia.SelectedValue)
            Else : strShipViaID = Trim(Request("txtShipViaID"))
            End If

            ' ---- Invoice Date -----------------------------------------------
            blnInvDtDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "InvDt", Request("txtInvDate"), blnInvDtDirty, "D")
            If blnInvDtDirty Then blnDirty = blnInvDtDirty
            If blnInvDtDirty Or Trim(dtHdr.Rows(0).Item("FinYearID")) = "" Then
                dtHdr.Rows(0).Item("FinYearID") = CommonFxn.GetFiscalYear(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InvDt"), intDtFormat)).Item("FiscalYearID")
            End If
            '------------------------------------------------------------------

            blnDirty = GetOneValuesToOneField("PaymentID", cboPayment.SelectedValue, blnDirty)
            blnDirty = GetOneValuesToOneField("InvNo", Request("txtInvNo"), blnDirty)
            blnDirty = GetOneValuesToOneField("InvRefNo", Request("txtInvRefNo"), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ExFactoryDt", Request("txtExFactoryDt"), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "GoodRecDt", Request("txtGRDate"), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "DcoumentRecDt", Request("txtDRDate"), blnDirty, "D")
            blnDirty = GetOneValuesToOneField("FCRNo", Request("txtFCRNo"), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "FCRDate", Request("txtFCRDate"), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ETD", Request("txtETD"), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "EWDate", Request("txtEWDate"), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ETAD", Request("txtETAD"), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Remarks", Request("txtRemarks"), blnDirty, "C")
            blnDirty = GetOneValuesToOneField("LCNo", Request("txtLCNo"), blnDirty)

            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~71~52")) = 1 Then
                blnDirty = GetOneValuesToOneField("InvVesselDescr", Trim(Request("txtInvVesselDescr")), blnDirty)
                blnDirty = GetOneValuesToOneField("InvContainerNo", Trim(Request("txtInvContainerNo")), blnDirty)
                blnDirty = GetOneValuesToOneField("InvAWBNo", Trim(Request("txtInvAWBNo")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "InvAWBDate", Trim(Request("txtInvAWBDate")), blnDirty, "D")
            End If
            If Val(dtHdr.Rows(0).Item("ICNumber")) = 7 Then
                blnDirty = GetOneValuesToOneField("ICNo", Trim(Request("txtICNo")), blnDirty)
            End If
            ' ------ PO Log Status --------------------
            blnPOStatusDirty = GetOneValuesToOneField("POLogStatusID", cboPOLogStatus.SelectedValue, blnPOStatusDirty)
            If blnPOStatusDirty And Trim(Request("hdChangeReason")) <> "" Then
                TempArr = Split(Trim(Request("hdChangeReason")), "|")
                If TempArr.Length < 2 Then ReDim Preserve TempArr(1)
                dtHdr.Rows(0).Item("POLogStatusChangeID") = TempArr(0)
                dtHdr.Rows(0).Item("POLogStatusChangeDs") = TempArr(1)
                dtHdr.Rows(0).Item("POLogStatusChangeDescr") = TempArr(1)
                dtHdr.Rows(0).Item("POStatusDirty") = 1 : blnDirty = True
            End If

            ' ------ Shipping -------------------------
            blnDirty = GetOneValuesToOneField("ShipTo", cboShipTo.SelectedValue, blnDirty)
            blnDirty = GetOneValuesToOneField("BillTo", cboBillTo.SelectedValue, blnDirty)
            blnDirty = GetOneValuesToOneField("NotifyPartyID", cboNotifyParty.SelectedValue, blnDirty)
            blnDirty = GetOneValuesToOneField("NotifyPartyIDs", IIf(IsNothing(Request("hdNotifyPartyIDs")), "", Request("hdNotifyPartyIDs")), blnDirty)
            blnDirty = GetOneValuesToOneField("CustomerBankID", cboCustomerBank.SelectedValue, blnDirty)
            blnDirty = GetOneValuesToOneField("VendorBankID", cboVendorBank.SelectedValue, blnDirty)
            blnDirty = GetOneValuesToOneField("ShipVia", Trim(strShipViaID), blnDirty)
            blnDirty = GetOneValuesToOneField("ShippingBill", cboShipping.SelectedValue, blnDirty)
            blnDirty = GetOneValuesToOneField("ShippingMark", cboShippingMark.SelectedValue, blnDirty)

            blnDirty = GetOneValuesToOneField("PreCarrigeBy", Request("txtPCby"), blnDirty)
            blnDirty = GetOneValuesToOneField("PlaceReceipt", Request("txtPRecv"), blnDirty)
            blnDirty = GetOneValuesToOneField("PortofLoadingDescr", Request("txtPortofLoading"), blnDirty)
            blnDirty = GetOneValuesToOneField("PortofLoading", Request("hdPortofLoadingID"), blnDirty)
            blnDirty = GetOneValuesToOneField("PortofDischargeDescr", Request("txtPortofDischrge"), blnDirty)
            blnDirty = GetOneValuesToOneField("PortofDischarge", Request("hdPortofDischrgeID"), blnDirty)
            blnDirty = GetOneValuesToOneField("FinalDestinaton", Request("txtFDestination"), blnDirty)

            ' ------ Packaging ------------------------
            blnDirty = GetOneValuesToOneField("BoxDimnUnit", Val(Request("hdBoxDimnUnit")), blnDirty)
            blnDirty = GetOneValuesToOneField("TotalNoCarton", Val(Request("txtTotCarton")), blnDirty)
            blnDirty = GetOneValuesToOneField("TotalCBM", Val(Request("txtTotCBM")), blnDirty)
            blnDirty = GetOneValuesToOneField("TotalGrossWt", Val(Request("txtTotGWt")), blnDirty)
            blnDirty = GetOneValuesToOneField("TotaNetWt", Val(Request("txtTotNWt")), blnDirty)
            blnDirty = GetOneValuesToOneField("CartonSeries", Trim(Request("txtCartonSeries")), blnDirty)
            blnDirty = GetOneValuesToOneField("CartonSeriesPrefix", Trim(Request("txtCartonSeriesPrefix")), blnDirty)
            blnDirty = GetOneValuesToOneField("CartonSeriesSuffix", Trim(Request("txtCartonSeriesSuffix")), blnDirty)

            ' ------ Values ---------------------------
            blnDirty = GetOneValuesToOneField("CurrencyID", Trim(strCurrencyID), blnDirty)
            blnDirty = GetOneValuesToOneField("ConRateINR", Val(Request("txtConRateINR")), blnDirty)
            If dtHdr.Rows(0).Item("ConRateINR") <= 0 Then dtHdr.Rows(0).Item("ConRateINR") = CommonFxn.GetCurrencyConversionRate(dtHdr.Rows(0).Item("CurrencyID"))

            blnDirty = GetOneValuesToOneField("vGoodsValue", Val(Request("txtvGoodsValue")), blnDirty)
            blnDirty = GetOneValuesToOneField("vFreight", Val(Request("txtvFreight")), blnDirty)
            blnDirty = GetOneValuesToOneField("vInsurance", Val(Request("txtvInsurance")), blnDirty)
            blnDirty = GetOneValuesToOneField("vDuty", Val(Request("txtvDuty")), blnDirty)
            blnDirty = GetOneValuesToOneField("vForwarding", Val(Request("txtvForwarding")), blnDirty)
            blnDirty = GetOneValuesToOneField("vCommission", Val(Request("txtvCommission")), blnDirty)
            blnDirty = GetOneValuesToOneField("vDiscount", Val(Request("txtvDiscount")), blnDirty)
            blnDirty = GetOneValuesToOneField("vOtherDdn", Val(Request("txtvOtherDdn")), blnDirty)
            blnDirty = GetOneValuesToOneField("vHandlingCharges", Val(Request("txtvHandlingCharges")), blnDirty)
            blnDirty = GetOneValuesToOneField("vAdditionalCharges", Val(Request("txtvAdditionalCharges")), blnDirty)
            blnDirty = GetOneValuesToOneField("vInvoiceValue", Val(Request("txtvInvoiceValue")), blnDirty)
            blnDirty = GetOneValuesToOneField("vFOBValue", Val(Request("txtvFOBValue")), blnDirty)
            blnDirty = GetOneValuesToOneField("vPOAdvances", Val(Request("txtvPOAdvances")), blnDirty)

            blnDirty = GetOneValuesToOneField("vGoodsValueINR", Val(Request("txtvGoodsValueINR")), blnDirty)
            blnDirty = GetOneValuesToOneField("vFreightINR", Val(Request("txtvFreightINR")), blnDirty)
            blnDirty = GetOneValuesToOneField("vInsuranceINR", Val(Request("txtvInsuranceINR")), blnDirty)
            blnDirty = GetOneValuesToOneField("vDutyINR", Val(Request("txtvDutyINR")), blnDirty)
            blnDirty = GetOneValuesToOneField("vForwardingINR", Val(Request("txtvForwardingINR")), blnDirty)
            blnDirty = GetOneValuesToOneField("vCommissionINR", Val(Request("txtvCommissionINR")), blnDirty)
            blnDirty = GetOneValuesToOneField("vDiscountINR", Val(Request("txtvDiscountINR")), blnDirty)
            blnDirty = GetOneValuesToOneField("vOtherDdnINR", Val(Request("txtvOtherDdnINR")), blnDirty)
            blnDirty = GetOneValuesToOneField("vHandlingChargesINR", Val(Request("txtvHandlingChargesINR")), blnDirty)
            blnDirty = GetOneValuesToOneField("vAdditionalChargesINR", Val(Request("txtvAdditionalChargesINR")), blnDirty)
            blnDirty = GetOneValuesToOneField("vInvoiceValueINR", Val(Request("txtvInvoiceValueINR")), blnDirty)
            blnDirty = GetOneValuesToOneField("vFOBValueINR", Val(Request("txtvFOBValueINR")), blnDirty)
            blnDirty = GetOneValuesToOneField("vPOAdvancesINR", Val(Request("txtvPOAdvancesINR")), blnDirty)

            blnDirty = GetOneValuesToOneField("DBKApplicable", Val(Request("chkDBKApplicable")), blnDirty)
            blnDirty = GetOneValuesToOneField("TaxType", Val(Request("cboTaxType")), blnDirty)
            blnDirty = GetOneValuesToOneField("WithForm", Val(Request("chkForm")), blnDirty)
            blnDirty = GetOneValuesToOneField("FormTypeID", Trim(Request("cboForm")), blnDirty)

            blnDirty = GetOneValuesToOneField("InvValueForMIS", Val(Request("hdInvValueForMIS")), blnDirty)
            blnDirty = GetOneValuesToOneField("InvValueForCommissionNote", Val(Request("hdInvValueForCommissionNote")), blnDirty)

            blnDirty = GetOneValuesToOneField("InvFreight", Val(Request("hdInvFreight")), blnDirty)
            blnDirty = GetOneValuesToOneField("InvInsurance", Val(Request("hdInvInsurance")), blnDirty)
            blnDirty = GetOneValuesToOneField("InvDuty", Val(Request("hdInvDuty")), blnDirty)
            blnDirty = GetOneValuesToOneField("InvForwarding", Val(Request("hdInvForwarding")), blnDirty)
            blnDirty = GetOneValuesToOneField("InvCommission", Val(Request("hdInvCommission")), blnDirty)
            blnDirty = GetOneValuesToOneField("InvDiscount", Val(Request("hdInvDiscount")), blnDirty)
            blnDirty = GetOneValuesToOneField("InvOtherDdn", Val(Request("hdInvOtherDdn")), blnDirty)
            blnDirty = GetOneValuesToOneField("InvHandlingCharges", Val(Request("hdInvHandlingCharges")), blnDirty)
            blnDirty = GetOneValuesToOneField("InvAdditionalCharges", Val(Request("hdInvAdditionalCharges")), blnDirty)
            blnDirty = GetOneValuesToOneField("InvPOAdvances", Val(Request("hdInvPOAdvances")), blnDirty)
            If intPOTypeID < 20 Then
                dtHdr.Rows(0).Item("FOBFreight") = dtHdr.Rows(0).Item("InvFreight")
                dtHdr.Rows(0).Item("FOBInsurance") = dtHdr.Rows(0).Item("InvInsurance")
                dtHdr.Rows(0).Item("FOBDuty") = dtHdr.Rows(0).Item("InvDuty")
                dtHdr.Rows(0).Item("FOBForwarding") = dtHdr.Rows(0).Item("InvForwarding")
                dtHdr.Rows(0).Item("FOBCommission") = dtHdr.Rows(0).Item("InvCommission")
                dtHdr.Rows(0).Item("FOBDiscount") = dtHdr.Rows(0).Item("InvDiscount")
                dtHdr.Rows(0).Item("FOBOtherDdn") = dtHdr.Rows(0).Item("InvOtherDdn")
                dtHdr.Rows(0).Item("FOBHandlingCharges") = dtHdr.Rows(0).Item("InvHandlingCharges")
                dtHdr.Rows(0).Item("FOBAdditionalCharges") = dtHdr.Rows(0).Item("InvAdditionalCharges")
                dtHdr.Rows(0).Item("FOBPOAdvances") = dtHdr.Rows(0).Item("InvPOAdvances")
            Else
                blnDirty = GetOneValuesToOneField("FOBFreight", Val(Request("hdFOBFreight")), blnDirty)
                blnDirty = GetOneValuesToOneField("FOBInsurance", Val(Request("hdFOBInsurance")), blnDirty)
                blnDirty = GetOneValuesToOneField("FOBDuty", Val(Request("hdFOBDuty")), blnDirty)
                blnDirty = GetOneValuesToOneField("FOBForwarding", Val(Request("hdFOBForwarding")), blnDirty)
                blnDirty = GetOneValuesToOneField("FOBCommission", Val(Request("hdFOBCommission")), blnDirty)
                blnDirty = GetOneValuesToOneField("FOBDiscount", Val(Request("hdFOBDiscount")), blnDirty)
                blnDirty = GetOneValuesToOneField("FOBOtherDdn", Val(Request("hdFOBOtherDdn")), blnDirty)
                blnDirty = GetOneValuesToOneField("FOBHandlingCharges", Val(Request("hdFOBHandlingCharges")), blnDirty)
                blnDirty = GetOneValuesToOneField("FOBAdditionalCharges", Val(Request("hdFOBAdditionalCharges")), blnDirty)
                blnDirty = GetOneValuesToOneField("FOBPOAdvances", Val(Request("hdFOBPOAdvances")), blnDirty)
            End If

            GetInvoiceHeader = blnDirty
        End Function
        Private Function SaveStatusChange() As Boolean
            Dim strPOLogStatusChangeDs, strLogRowID As String

            If Trim(dtHdr.Rows(0).Item("POLogStatusChangeID")) = "" Then
                strPOLogStatusChangeDs = Trim(dtHdr.Rows(0).Item("POLogStatusChangeDescr"))
            Else
                strPOLogStatusChangeDs = FrontObject.RetrieveInfo("GenMst", "pGenRowID = '" & Trim(dtHdr.Rows(0).Item("POLogStatusChangeID")) & "'", "MainDescr")
            End If

            strLogRowID = CommonFxn.GenerateNewID("POQAStatusHistory")
            strQry = " Insert into POQAStatusHistory (pRowID, LocID, InspectionID, StatusDs, ReasonDs, " & _
                " Type, recDirty, recEnable, recUser, recAddDt, recDt ) " & _
                " values ('" & strLogRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                " '" & strpRowID & "', " & _
                " '" & Replace(Trim(cboPOLogStatus.SelectedItem.Text), "'", "''") & "', " & _
                " '" & Replace(Trim(strPOLogStatusChangeDs), "'", "''") & "', " & _
                " '22', 1, 1, '" & CommonFxn.User.ID & "', getDate(), getdate())"
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            Return True
        End Function
        Private Function GetOneValuesToOneField(ByVal strFieldName As String, ByVal strObjectValue As Object, ByVal blnDirty As Boolean, Optional ByVal strDataType As String = "") As Boolean
            If strDataType = "D" Then
                Dim strObjVal As String
                strObjVal = CommonFxn.DateCheck.GetNearestDate(strObjectValue, intDtFormat)
                If Not IsDBNull(dtHdr.Rows(0).Item(strFieldName)) And strObjVal = "Null" Then
                    dtHdr.Rows(0).Item(strFieldName) = DBNull.Value
                    Return True
                ElseIf IsDBNull(dtHdr.Rows(0).Item(strFieldName)) And strObjVal <> "Null" Then
                    dtHdr.Rows(0).Item(strFieldName) = strObjVal
                    Return True
                ElseIf Not IsDBNull(dtHdr.Rows(0).Item(strFieldName)) And strObjVal <> "Null" Then
                    If dtHdr.Rows(0).Item(strFieldName) <> strObjVal Then
                        dtHdr.Rows(0).Item(strFieldName) = strObjVal
                        Return True
                    End If
                End If
            Else
                If dtHdr.Rows(0).Item(strFieldName) <> strObjectValue Then
                    dtHdr.Rows(0).Item(strFieldName) = strObjectValue
                    Return True
                End If
            End If
            Return blnDirty
        End Function
        Private Sub GenerateInvoiceChallanDetails()
            If CommonFxn.CodeGenerationLogic.IsFeedable("72") Then Exit Sub
            If Val(dtHdr.Rows(0).Item("ChallanSrNo")) > 0 OrElse Trim(dtHdr.Rows(0).Item("ChallanNo")) <> "" Then Exit Sub

            ' -- Generate Challan No. -------------------------------------------------------
            If Not CommonFxn.CodeGenerationLogic.GenerateNumber("72", Trim(strpRowID)) Then
                ErrorCode2Msg("Could not Generate Challan No.")
                Exit Sub
            End If
            ' -------------------------------------------------------------------------------

            ' -- Auto Populate Fields -------------------------------------------------------
            dtHdr.Rows(0).Item("ChallanDt") = DateTime.Now ''dtHdr.Rows(0).Item("InvDt")
            ' -------------------------------------------------------------------------------
        End Sub
        Private Sub GenerateInspectionCertificate()
            If dtHdr.Rows(0).Item("ICFormat") < 1 Or dtHdr.Rows(0).Item("ICNumber") < 1 Then Exit Sub

            Dim strQuery, strICText, strICSeqField, strWord, strBuyerPONo, strValue As String
            Dim dsSeqnNo As DataSet
            Dim rowcount, intLoop, iRule As Integer
            Dim dr As DataRow
            dr = Nothing
            rowcount = 1

            ' -- Generate Inspection Certificate - IC Number --------------------------------
            If Val(dtHdr.Rows(0).Item("ICNumber")) <> 7 Then '' Free Format
                strICSeqField = IIf(dtHdr.Rows(0).Item("ICNumber") = 2, "ICSeqNo1", "ICSeqNo")

                ''  Generate Serial No.
                If Val(dtHdr.Rows(0).Item(strICSeqField)) = 0 Then
                    strQuery = "Select ISNULL(Max(" & strICSeqField & "),0) As ICSeqNo From InvoiceHdr Where 1=1 "
                    If dtHdr.Rows(0).Item("ICNumber") = 2 Then strQuery &= " And CustomerID = '" & dtHdr.Rows(0).Item("CustomerID") & "' "
                    If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~71~62")) > 0 Then
                        strQuery &= " And dbo.GetFiscalYear(InvDt) = dbo.GetFiscalYear(" & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InvDt"), intDtFormat), intDtFormat) & ")  "
                    End If
                    dsSeqnNo = CommonFxn.GetData(strQuery)
                    dtHdr.Rows(0).Item(strICSeqField) = dsSeqnNo.Tables(0).Rows(0).Item("ICSeqNo") + 1
                End If

                '' Build IC No. -- 0~Company|1~Company + Zone|2~Company + Invoice Year|4~Company + Zone + Invoice Year
                iRule = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~71~64"))
                strValue = IIf(Trim(CommonFxn.Company.Company.Item("CompanyAbbrv")) = "", "_ _ ", Trim(CommonFxn.Company.Company.Item("CompanyAbbrv")))
                If Trim(dtHdr.Rows(0).Item("Zone")) <> "" And (iRule = 1 Or iRule = 4) Then strValue &= "/" & Trim(dtHdr.Rows(0).Item("Zone"))
                If (iRule = 2 Or iRule = 4) Then strValue &= "/" & Trim(dtHdr.Rows(0).Item("InvoiceYear"))

                intLoop = System.Math.Max(4, Trim(Format(dtHdr.Rows(0).Item(strICSeqField), "0")).Length)
                strValue &= "/" & Format(dtHdr.Rows(0).Item(strICSeqField), Replace(Space(intLoop), " ", "0"))
                dtHdr.Rows(0).Item("ICNo") = strValue

            End If
            ' -------------------------------------------------------------------------------

            ' -- Get Last Inspection Date ---------------------------------------------------
            strQuery = " Select Max(QRHdr.InspectionDt) As InsptDt From InvoicePODtl InvPO " & _
                " Inner Join POItemHdr on POItemHdr.pRowID = InvPO.POItemHdrID " & _
                " Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID" & _
                " Inner Join QRPOItemDtl QRDtl on QRDtl.POItemDtlRowID = POItemDtl.pRowID  " & _
                " Inner Join QRFeedbackHdr QRHdr on QRHdr.pRowID = QRDtl.QRHdrID " & _
                " Where InvPO.InvHdrID = '" & Trim(strpRowID) & "' " & _
                "       And QRHdr.ActivityID = 'SYS0000003' And QRHdr.Status in ('40','45','50') "
            dsSeqnNo = CommonFxn.GetData(strQuery)
            If dsSeqnNo.Tables(0).Rows.Count > 0 And Not IsDBNull(dsSeqnNo.Tables(0).Rows(0).Item("InsptDt")) Then
                dtHdr.Rows(0).Item("ICInspectionDate") = dsSeqnNo.Tables(0).Rows(0).Item("InsptDt")
            Else
                strQuery = " Select ISNULL(Max(POTnA.ActualDt),getdate()) As InsptDt From InvoicePODtl InvPO " & _
                    " Inner Join POItemHdr on POItemHdr.pRowID = InvPO.POItemHdrID " & _
                    " Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID" & _
                    " Inner Join POTnA on POTnA.POItemDtlRowID = POItemDtl.pRowID  " & _
                    " Where InvPO.InvHdrID = '" & Trim(strpRowID) & "' " & _
                    "       And POTnA.ActivityID = 'SYS0000003' And POTnA.ActualDt is not null "
                dsSeqnNo = CommonFxn.GetData(strQuery)
                dtHdr.Rows(0).Item("ICInspectionDate") = dsSeqnNo.Tables(0).Rows(0).Item("InsptDt")
            End If
            ' -------------------------------------------------------------------------------

            ' -- Set Signatory #1------------------------------------------------------------ 
            If Trim(dtHdr.Rows(0).Item("ICSign1")) = "" AndAlso Trim(dtHdr.Rows(0).Item("CustICSign1")) <> "" Then
                dtHdr.Rows(0).Item("ICSign1") = dtHdr.Rows(0).Item("CustICSign1")
            End If
            ' -------------------------------------------------------------------------------

            ' -- Set Caption ---------------------------------------------------------------- 
            If Trim(dtHdr.Rows(0).Item("ICDateCaption")) = "" AndAlso Trim(dtHdr.Rows(0).Item("CustICDateCaption")) <> "" Then
                dtHdr.Rows(0).Item("ICDateCaption") = dtHdr.Rows(0).Item("CustICDateCaption")
            End If
            If Trim(dtHdr.Rows(0).Item("ICInspDateCaption")) = "" AndAlso Trim(dtHdr.Rows(0).Item("CustICInspDateCaption")) <> "" Then
                dtHdr.Rows(0).Item("ICInspDateCaption") = dtHdr.Rows(0).Item("CustICInspDateCaption")
            End If
            ' -------------------------------------------------------------------------------

            ' -- Generate Inspection Contents -----------------------------------------------
            strICText = ""
            If Val(dtHdr.Rows(0).Item("ICFormat")) = 2 Then         ' IC - JnJ Lowes
                strICText = "We confirm to L G Sourcing, Inc., a wholly owned subsidary of" & _
                    " " & Replace("Lowe's", "'", "&#039;") & " Companies, Inc. a United States Corporation," & _
                    " that we have conducted an inspection of the above merchandise to " & _
                    " ensure compliance with exacting criteria and that this is not intended to be the final inspection." & _
                    "" & Chr(13) & " " & Chr(13) & "" & _
                    "If the merchandise covered by this Inspection Certificate proves to be defective when received at" & _
                    " its destination, we shall negotiate the claim with the manufacturer but no settlement of this claim" & _
                    " shall be made unless approved by L G Sourcing, Inc.   "
            ElseIf Val(dtHdr.Rows(0).Item("ICFormat")) = 3 Then     ' IC - VogueServ
                strICText = "The Merchadise has been randomly examined and the goods examined conform to " & _
                "the order terms,conditions and instructions of : " & _
                "" & Chr(13) & " " & Chr(13) & "" & _
                "#$" & Trim(FrontObject.FixJSText(dtHdr.Rows(0).Item("Customer"))) & "$#" & _
                "" & Chr(13) & " " & Chr(13) & "" & _
                "This inspection certificate does not free the manufacture from his responsibilities in rescpect of the ordered merchandise as per " & _
                "above given purchase orders ; which continue until ultimate acceptance of the goods by : " & _
                "#$" & Trim(FrontObject.FixJSText(dtHdr.Rows(0).Item("Customer"))) & "$#"
            Else                                                    ' Generic
                '-- Build the Purchase Order No String --------------------------------------
                strBuyerPONo = ""
                For intLoop = 0 To dtItemDtl.Rows.Count - 1
                    If InStr(Trim(strBuyerPONo), IIf(Trim(dtItemDtl.Rows(intLoop).Item("BuyerPONo")) = "", Trim(dtItemDtl.Rows(intLoop).Item("IIPONo")), Trim(dtItemDtl.Rows(intLoop).Item("BuyerPONo")))) = 0 Then
                        strBuyerPONo &= IIf(Trim(strBuyerPONo) = "", "", ", ") _
                             & IIf(Trim(dtItemDtl.Rows(intLoop).Item("BuyerPONo")) = "", Trim(dtItemDtl.Rows(intLoop).Item("IIPONo")), Trim(dtItemDtl.Rows(intLoop).Item("BuyerPONo")))
                    End If
                Next

                ' -- Set Signatory #2------------------------------------------------------------ 
                If Trim(dtHdr.Rows(0).Item("ICSign2")) = "" AndAlso Trim(dtHdr.Rows(0).Item("CustICSign2")) <> "" Then
                    dtHdr.Rows(0).Item("ICSign2") = dtHdr.Rows(0).Item("CustICSign2")
                End If
                ' -------------------------------------------------------------------------------

                '-- To calculate row count --------------------------------------------------
                strQuery = "Select Distinct InvoiceHdr.pRowID " & _
                   " From invoicepodtl InvItem " & _
                   " Inner Join InvoiceHdr On InvoiceHdr.pRowID = InvItem.InvHdrID  " & _
                   " Inner Join POItemHdr BOSet On BOSet.pRowID = InvItem.PoItemHdrID " & _
                   " Inner Join POHdr BOHdr On BOHdr.pRowID = BOSet.POID " & _
                   " Where BOHdr.BuyerPONo in ('" & Replace(strBuyerPONo, ",", "','") & "') " & _
                   "        And InvoiceHdr.Status = 20 "
                dsSeqnNo = CommonFxn.GetData(strQuery)
                rowcount = dsSeqnNo.Tables(0).Rows.Count + 1

                strWord = FrontObject.ConvertInt2String(rowcount)
                strICText = "This Certificate of inspection is being issued for the " & _
                   "" & strWord & " lot against " & _
                   "" & Trim(FrontObject.FixJSText(dtHdr.Rows(0).Item("Customer"))) & ", " & _
                   "Purchase Order # " & Trim(strBuyerPONo) & " and the quantity shipped " & _
                   "is as per attested Inv. No. " & Trim(FrontObject.FixJSText(dtHdr.Rows(0).Item("InvNo"))) & " " & _
                   "for " & _
                   "" & Trim(dtHdr.Rows(0).Item("Currency")) & "" & _
                   "" & Format(dtHdr.Rows(0).Item("vInvoiceValue"), "##,##,###.00") & "" & _
                   "" & Chr(13) & " " & Chr(13) & "" & _
                   "This is to certify that goods covered by the said invoice to " & _
                   "" & Trim(FrontObject.FixJSText(dtHdr.Rows(0).Item("Customer"))) & " have" & _
                   " been randomly inspected and conditionaly approved prior to shipment." & _
                   "" & Chr(13) & " " & Chr(13) & "" & _
                   "The inspection of goods by us before shipment has been executed on the basis " & _
                   "of the specification(s) provided by " & Trim(FrontObject.FixJSText(dtHdr.Rows(0).Item("Customer"))) & "" & _
                   " and also on the basis of reference samples provided by the vendor which have been duly approved by " & _
                   "" & Trim(FrontObject.FixJSText(dtHdr.Rows(0).Item("Customer"))) & "" & _
                   ". However, this does not, in any way, absolve the seller from any responsibility which they " & _
                   "may be liable to, if the merchandise covered by this Inspection Certificate proves to be defective " & _
                   "when received at the destination."
            End If
            dtHdr.Rows(0).Item("ICText") = Replace(Trim(strICText), "'", "&#039;")
            ' -------------------------------------------------------------------------------
        End Sub
#End Region

#Region " Get & Save Item Details "
        Private Function SaveItemDetails() As Boolean
            Dim intloop As Integer
            For intloop = 0 To dtItemDtl.Rows.Count - 1
                If Trim(dtItemDtl.Rows(intloop).Item("pRowID")) <> "" And Trim(strAssiInvID) = "" Then    ' Insert
                    If dtItemDtl.Rows(intloop).Item("RemoveFlag") = 0 Then   ' Update
                        strQry = "Update InvoicePODtl set " & _
                           " ItemDescr = " & IIf(Trim(dtItemDtl.Rows(intloop).Item("InvItemDescr")) = "" Or Trim(dtItemDtl.Rows(intloop).Item("InvItemDescr")) = Trim(dtItemDtl.Rows(intloop).Item("CustomerItemDescr")), "null", "'" & Replace(Trim(dtItemDtl.Rows(intloop).Item("InvItemDescr")), "'", "''") & "'") & ", " & _
                           " ShippedQty = " & Val(dtItemDtl.Rows(intloop).Item("ShippedQty")) & ", " & _
                           " DiscountPer = " & Val(dtItemDtl.Rows(intloop).Item("DiscountPer")) & ", " & _
                           " DiscountAmt = " & Val(dtItemDtl.Rows(intloop).Item("DiscountAmt")) & ", " & _
                           " NetPrice = " & Val(dtItemDtl.Rows(intloop).Item("NetPrice")) & ", " & _
                           " NetValue = " & Val(dtItemDtl.Rows(intloop).Item("NetValue")) & ", " & _
                           " Price = " & Val(dtItemDtl.Rows(intloop).Item("Price")) & ", " & _
                           " AvgPrice = " & IIf(dtItemDtl.Rows(intloop).Item("AvgPrice") > 0 And dtItemDtl.Rows(intloop).Item("AvgPrice") <> dtItemDtl.Rows(intloop).Item("Price"), dtItemDtl.Rows(intloop).Item("AvgPrice"), "null") & ", " & _
                           " recDirty=1, recDt=getdate(), recUser='" & CommonFxn.User.ID & "' "

                        If (IsDBNull(dtItemDtl.Rows(intloop).Item("MrApproval")) And dtItemDtl.Rows(intloop).Item("AutoApprove") = 0) Then
                            strQry &= " ,MRApproval = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtItemDtl.Rows(intloop).Item("MRApproval"), intDtFormat), intDtFormat) & " "
                        End If

                        If blnPODelayRemarks Then
                            strQry &= " ,DelayRemarks = " & IIf(Trim(dtItemDtl.Rows(intloop).Item("DelayRemarks")) = "", "Null", "'" & Replace(Trim(dtItemDtl.Rows(intloop).Item("DelayRemarks")), "'", "''") & "'")
                        End If

                        strQry &= " Where pRowID = '" & dtItemDtl.Rows(intloop).Item("pRowID") & "' "

                        If CommonFxn.ExecuteQuery(strQry, dtItemDtl.Rows(intloop).Item("pRowID"), "Updation", "InvoicePoDtl") < 0 Then
                            ErrorCode2Msg("Could not Update the Detail record(s)!")
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            Exit Function
                        End If

                        If Not SaveSizeDetails(dtItemDtl.Rows(intloop).Item("pRowID")) Then
                            ErrorCode2Msg("Could not Update Invoice Size Break-up!!")
                            Return False
                        End If

                        If Not SaveInvoiceCommodityDetails(dtItemDtl.Rows(intloop).Item("pRowID"), dtItemDtl.Rows(intloop)) Then Return False

                    Else                                            ' Delete
                        '--Delete Size Group----------------
                        strQry = "Delete InvoicePOSizeDtl " & _
                             " Where InvPODtlID = '" & Trim(dtItemDtl.Rows(intloop).Item("pRowID")) & "'"
                        If CommonFxn.ExecuteQuery(strQry, dtItemDtl.Rows(intloop).Item("pRowID"), "Deletion of InvoicePoDtl", "InvoicePoDtl") < 0 Then
                            ErrorCode2Msg("Could not Delete the Detail record(s)!")
                            Return False
                        End If

                        '--Delete Commodity ----------------
                        If Not SaveInvoiceCommodityDetails(dtItemDtl.Rows(intloop).Item("pRowID"), dtItemDtl.Rows(intloop), False) Then Return False

                        '--End Size Group-------------------


                        Dim dsTemp As DataSet
                        strQry = "Select POItemHdr.POID " & _
                            " From POItemHdr " & _
                            " Inner Join InvoicePoDtl Inv On Inv.POItemHdrID = POItemHdr.pRowID " & _
                            " Where Inv.pRowID = '" & Trim(dtItemDtl.Rows(intloop).Item("pRowID")) & "'"
                        dsTemp = CommonFxn.GetData(strQry)


                        strQry = "Delete InvoicePoDtl " & _
                            " Where pRowID='" & Trim(dtItemDtl.Rows(intloop).Item("pRowID")) & "'"
                        If CommonFxn.ExecuteQuery(strQry, dtItemDtl.Rows(intloop).Item("pRowID"), "Deletion of InvoicePoDtl", "InvoicePoDtl") < 0 Then
                            ErrorCode2Msg("Could not Delete the Detail record(s)!")
                            Return False
                        End If


                        ' Added by Mohit on 5 Oct 2015 for Ablaze --------------------------------------------------
                        ' If there is not PO reference in Invoice then update POAdvance Amt in InvoiceHdr and change PO Advance status in POHdr
                        If blnPOAdvanceApplicable Then

                            If Not IsPOExistsInInvoice(dsTemp.Tables(0).Rows(0).Item("POID"), strpRowID, True) Then
                                strQry = "Select POHdr.vAdditionalCharges, POHdr.advPayment_Status, POHdr.CurrencyID, POHdr.pRowID, Convert(float, 0) As ConRateINR, pRowID " & _
                                    " From POHdr " & _
                                    " Where POHdr.pRowID =  '" & Trim(dsTemp.Tables(0).Rows(0).Item("POID")) & "'"
                                dsTemp = CommonFxn.GetData(strQry)

                                dsTemp.Tables(0).Rows(0).Item("ConRateINR") = CommonFxn.GetCurrencyConversionRate(dsTemp.Tables(0).Rows(0).Item("CurrencyID"))

                                ' -- Subtract PO Advance From Invoice --------------
                                strQry = "Update InvoiceHdr Set " & _
                                    " vPOAdvances = vPOAdvances - " & Val(dsTemp.Tables(0).Rows(0).Item("vAdditionalCharges")) & ", " & _
                                    " vPOAdvancesINR = vPOAdvancesINR - " & Val(dsTemp.Tables(0).Rows(0).Item("vAdditionalCharges")) * Val(dsTemp.Tables(0).Rows(0).Item("ConRateINR")) & _
                                    " Where pRowID = '" & strpRowID & "'"
                                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                    ErrorCode2Msg("Could not Delete the Detail record(s)!")
                                    Return False
                                End If
                                ' ---------------------------------------------------

                                ' -- Update Advance Payment Status ------------------
                                strQry = "Update POHdr Set " & _
                                    " advPayment_Status = 1 " & _
                                    " From POHdr " & _
                                    " Where pRowID = '" & Trim(dsTemp.Tables(0).Rows(0).Item("pRowID")) & "'"
                                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                    ErrorCode2Msg("Could not Delete the Detail record(s)!")
                                    Return False
                                End If
                                ' ---------------------------------------------------

                                ' -- Delete PO Invoice Reference --------------------
                                strQry = "Delete InvoicePOAdvanceDtl Where InvoiceHdrID = '" & Trim(strpRowID) & "' And POID = '" & Trim(dsTemp.Tables(0).Rows(0).Item("pRowID")) & "'"
                                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                    ErrorCode2Msg("Could not Delete the Detail record(s)!")
                                    Return False
                                End If
                                ' ---------------------------------------------------
                            End If
                        End If
                        ' ------------------------------------------------------------------------------------------------


                    End If
                Else
                    Dim strpNewRowID As String = CommonFxn.GenerateNewID("InvoicePODtl")
                    Dim dblOrderQty As Double = dtItemDtl.Rows(intloop).Item("OrderQty")
                    strQry = " Insert into InvoicePODtl ( pRowID, LocID, InvHdrID, POItemHdrID, " & _
                        " ShippedQty, DiscountPer, DiscountAmt, Price, NetPrice, NetValue, recAddUser, recUser, MRApproval, DelayRemarks ) " & _
                        " Values ( '" & strpNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & strpRowID & "', '" & Trim(dtItemDtl.Rows(intloop).Item("POItemHdrID")) & "', " & _
                        " " & dblOrderQty & ", 0, 0, " & dtItemDtl.Rows(intloop).Item("Price") & ", " & _
                        " " & dtItemDtl.Rows(intloop).Item("Price") & ", " & (dblOrderQty * dtItemDtl.Rows(intloop).Item("Price")) & ", " & _
                        " '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "', " & _
                        " " & IIf(dtItemDtl.Rows(intloop).Item("AutoApprove") = 1, "getDate()", "null") & ", " & _
                        " " & IIf(Trim(dtItemDtl.Rows(intloop).Item("DelayRemarks")) = "", "Null", "'" & Replace(Trim(dtItemDtl.Rows(intloop).Item("DelayRemarks")), "'", "''") & "'") & _
                        " )"

                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorCode2Msg("Could not update Item details")
                        Return False
                    End If
                    If Not GetAndInsertSizeGroup(Trim(strpNewRowID), dtItemDtl.Rows(intloop).Item("POItemHdrID"), dtItemDtl.Rows(intloop).Item("Price")) Then
                        ErrorCode2Msg("Could not Update Invoice Size Break-up!!")
                        Return False
                    End If
                End If


            Next
            Return True
        End Function
        Private Function GetItemDetails() As Boolean
            Dim intCounter As Integer
            Dim arrRow(), arr() As String
            Dim drDetail() As DataRow
            Dim dblTotalGoodsValue As Double

            If Trim(Request("hdDtlValues")) = "" Then Return False
            arrRow = Split(Trim(Request("hdDtlValues")), "|~!")
            If IsNothing(arrRow) Then Return False

            dblTotalGoodsValue = 0
            For intCounter = 0 To arrRow.Length - 1
                arr = Split(arrRow(intCounter), "!~|")
                If arr.Length < 11 Then ReDim Preserve arr(10)
                drDetail = dtItemDtl.Select("pRowID='" & Trim(arr(0)) & "' ")

                If drDetail.Length > 0 Then
                    If drDetail(0).Item("ShippedQty") <> Val(arr(1)) _
                            Or drDetail(0).Item("Price") <> Val(arr(2)) _
                            Or drDetail(0).Item("DiscountPer") <> Val(arr(3)) _
                            Or drDetail(0).Item("DiscountAmt") <> Val(arr(4)) _
                            Or drDetail(0).Item("NetPrice") <> Val(arr(5)) _
                            Or drDetail(0).Item("NetValue") <> Val(arr(6)) _
                            Or drDetail(0).Item("RemoveFlag") <> Val(arr(8)) _
                            Or drDetail(0).Item("AvgPrice") <> Val(arr(9)) _
                            Or drDetail(0).Item("InvItemDescr") <> Trim(arr(10)) _
                            Or drDetail(0).Item("CommodityDtl") <> Trim(arr(11)) _
                            Or (blnPODelayRemarks AndAlso drDetail(0).Item("DelayRemarks") <> Trim(arr(12))) _
                            Or Trim(strAssiInvID) <> "" Then

                        drDetail(0).Item("ShippedQty") = Val(arr(1))
                        drDetail(0).Item("Price") = Val(arr(2))
                        drDetail(0).Item("DiscountPer") = Val(arr(3))
                        drDetail(0).Item("DiscountAmt") = Val(arr(4))
                        drDetail(0).Item("NetPrice") = Val(arr(5))
                        drDetail(0).Item("NetValue") = Val(arr(1)) * IIf(Val(arr(9)) > 0, Val(arr(9)), Val(arr(5)))
                        If (IsDBNull(drDetail(0).Item("MRApproval")) And drDetail(0).Item("AutoApprove") = 0) Then
                            drDetail(0).Item("MRApproval") = DBNull.Value
                        End If
                        drDetail(0).Item("RemoveFlag") = Val(arr(8))
                        drDetail(0).Item("AvgPrice") = Val(arr(9))
                        drDetail(0).Item("InvItemDescr") = Trim(arr(10))
                        drDetail(0).Item("CommodityDtl") = Trim(arr(11))
                        If blnPODelayRemarks Then
                            drDetail(0).Item("DelayRemarks") = Trim(arr(12))
                        End If
                        GetItemDetails = True
                    End If
                    If GetSizeDetails(drDetail(0)) Then GetItemDetails = True
                    If Val(arr(8)) < 1 Then dblTotalGoodsValue += (drDetail(0).Item("ShippedQty") * IIf(drDetail(0).Item("AvgPrice") > 0, drDetail(0).Item("AvgPrice"), drDetail(0).Item("NetPrice")))
                End If
            Next
        End Function
        Private Function GetAndInsertPOItems() As Boolean
            Dim intLoop As Integer
            Dim strQry, strpNewRowID, strPOItem, intNewPOItemHdrID, arrPOItemIds(), arr() As String
            strpNewRowID = ""
            strPOItem = Trim(Request("hdAddPOItemID"))
            If Trim(strPOItem) = "" Then Return True

            arrPOItemIds = strPOItem.Split("|")
            If IsNothing(arrPOItemIds) Then Return True

            intNewPOItemHdrID = ""
            For intLoop = 0 To arrPOItemIds.Length - 1
                arr = Split(Trim(arrPOItemIds(intLoop)), "~")
                If arr.Length < 3 Then ReDim Preserve arr(2)
                If Trim(arr(0)) <> "" Then
                    If Trim(intNewPOItemHdrID) = "" Then intNewPOItemHdrID = Trim(arr(0))
                    strpNewRowID = CommonFxn.GenerateNewID("InvoicePODtl")
                    strQry = " Insert into InvoicePODtl ( pRowID, LocID,  InvHdrID, POItemHdrID, " & _
                        " ShippedQty, DiscountPer, DiscountAmt, Price, NetPrice, NetValue, recAddUser, recUser, MRApproval ) " & _
                        " Values ( '" & strpNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & strpRowID & "', '" & Trim(arr(0)) & "', " & _
                        " " & Val(arr(1)) & ", 0, 0, " & Val(arr(2)) & ", " & Val(arr(2)) & ", " & (Val(arr(1)) * Val(arr(2))) & ", " & _
                        " '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "', " & _
                        " " & IIf(Val(arr(3)) = 1, "getDate()", "null") & " ) "
                    If CommonFxn.ExecuteQuery(strQry, strpNewRowID, "Insertion", "InvoicePODtl") < 0 Then
                        ErrorCode2Msg("Could not update Item details")
                        Return False
                    End If
                End If

                If Not GetAndInsertSizeGroup(Trim(strpNewRowID), Trim(arr(0)), Val(arr(2))) Then
                    ErrorCode2Msg("Could not Update Invoice Size Break-up!!")
                    Return False
                End If
            Next

            ' -- Update PO Type into Invoice Header From PO Header ------------------------------
            If Val(dtHdr.Rows(0).Item("POType")) < 1 And dtItemDtl.Rows.Count < 1 And Trim(intNewPOItemHdrID) <> "" Then
                strQry = " Select Convert(int, POHdr.POType) As POTypeID " & _
                    " From POHdr " & _
                    " Inner Join POItemHdr on POItemHdr.POID = POHdr.pRowID " & _
                    " Where POItemHdr.pRowID = '" & intNewPOItemHdrID & "' "
                DataSet = CommonFxn.GetData(strQry)
                If DataSet.Tables(0).Rows.Count > 0 Then
                    strQry = " Update InvoiceHdr set POType = '" & Format(Val(DataSet.Tables(0).Rows(0).Item("POTypeID")), "00") & "' " & _
                        " Where pRowID =  '" & strpRowID & "' "
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorCode2Msg("Could not Update Invoice Header Information !!")
                        Return False
                    End If
                End If
            End If
            ' -----------------------------------------------------------------------------------

            ' -- Update POAdvances in Invoice Header --------------------------------------------
            If blnPOAdvanceApplicable Then
                If Trim(intNewPOItemHdrID) <> "" Then
                    strQry = " Select " & _
                        " vAdditinalCharges = Case When POHdr.vAdditionalCharges > 0 And ISNULL(POHdr.advPayment_Status,0) = 1 Then POHdr.vAdditionalCharges Else 0 End, " & _
                        " Convert(float, 0) As ConRateINR, ISNULL(POHdr.CurrencyID,'') As CurrencyID, POHdr.pRowID, ISNULL(POHdr.advPayment_Status,0) As advPayment_Status" & _
                        " From POHdr " & _
                        " Inner Join POItemHdr on POItemHdr.POID = POHdr.pRowID " & _
                        " Where POItemHdr.pRowID = '" & intNewPOItemHdrID & "' "
                    DataSet = CommonFxn.GetData(strQry)

                    ' If PO is new in this Invoice
                    If Val(DataSet.Tables(0).Rows(0).Item("advPayment_Status")) = 1 AndAlso Not IsPOExistsInInvoice(DataSet.Tables(0).Rows(0).Item("pRowID"), strpRowID) Then

                        DataSet.Tables(0).Rows(0).Item("ConRateINR") = CommonFxn.GetCurrencyConversionRate(DataSet.Tables(0).Rows(0).Item("CurrencyID"))
                        strQry = " Update InvoiceHdr Set " & _
                            " vPOAdvances = vPOAdvances + " & Val(DataSet.Tables(0).Rows(0).Item("vAdditinalCharges")) & "," & _
                            " vPOAdvancesINR = vPOAdvancesINR + " & Val(DataSet.Tables(0).Rows(0).Item("vAdditinalCharges")) * DataSet.Tables(0).Rows(0).Item("ConRateINR") & _
                            " Where pRowID =  '" & strpRowID & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not Update Invoice Header Information !!")
                            Return False
                        End If

                        Dim strTempProwID As String
                        strTempProwID = CommonFxn.GenerateNewID("InvoicePOAdvanceDtl")
                        strQry = "Insert Into InvoicePOAdvanceDtl (pRowID, LocID, POID, InvoiceHdrID, POAdvanceAdjustedAmt, recAdduser, recUser)" & _
                            " Values ( " & _
                            " '" & strTempProwID & "'," & _
                            " '" & CommonFxn.ApplicationValues.Item("Location") & "'," & _
                            " '" & Trim(DataSet.Tables(0).Rows(0).Item("pRowID")) & "', " & _
                            " '" & strpRowID & "', " & _
                            " " & Val(DataSet.Tables(0).Rows(0).Item("vAdditinalCharges")) & ", " & _
                            " '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "' " & _
                            ")"
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False

                        strQry = "Update POHdr Set " & _
                            " advPayment_Status = 2, " & _
                            " recDt = getDate(), " & _
                            " recUser = '" & CommonFxn.User.ID & "'" & _
                            " From POHdr " & _
                            " Inner Join POItemHdr On POItemHdr.POID = POHdr.pRowID " & _
                            " Inner Join InvoicePODtl InvPO On InvPO.POItemHdrID = POItemHdr.pRowID" & _
                            " Inner Join InvoiceHdr Inv On Inv.pRowID = InvPO.InvHdrID " & _
                            " Where Inv.pRowID = '" & Trim(strpRowID) & "' And ISNULL(advPayment_Status,0) = 1 And POHdr.vAdditionalCharges > 0"
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    End If
                End If
            End If
            ' -----------------------------------------------------------------------------------
            Return True
        End Function
        Private Function SaveInvoiceCommodityDetails(ByVal sSRID As String, ByVal drCommodity As DataRow, Optional ByVal bMaintainDetails As Boolean = True) As Boolean
            Dim iRow As Integer
            Dim sSql, sNewRowID, aRow(), aCol() As String

            ' --- Delete Existing Data -----------------------------------
            sSql = "Delete InvoicePOCommodities " & _
                " Where InvPODtlID = '" & Trim(sSRID) & "' "
            If CommonFxn.ExecuteQuery(sSql) < 0 Then Return False
            ' ------------------------------------------------------------

            ' --- Validate -----------------------------------------------
            If Not bMaintainDetails Then Return True

            aRow = Split(Trim(drCommodity.Item("CommodityDtl")), ")ROW(")
            If aRow.Length < 1 OrElse Trim(aRow(0)) = "" Then Return True
            ' ------------------------------------------------------------

            ' --- Insert Mapping -----------------------------------------
            For iRow = 0 To aRow.Length - 1
                aCol = Split(aRow(iRow), ")COL(")
                If aCol.Length < 4 Then ReDim Preserve aCol(3)
                If Trim(aCol(0)) = "" Then Continue For
                sNewRowID = CommonFxn.GenerateNewID("InvoicePOCommodities")
                sSql = "Insert into InvoicePOCommodities (pRowID, LocID, InvPODtlID, CategoryID, Weight, Price, " & _
                    " recDirty, recEnable, recAddUser, recAddDt, recUser, recDt) " & _
                    " Values ( '" & sNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & sSRID & "', '" & Trim(aCol(0)) & "', " & _
                    " " & Trim(aCol(2)) & ", " & _
                    " " & Trim(aCol(3)) & ", " & _
                    " 1, 1,'" & CommonFxn.User.ID & "', getdate(), '" & CommonFxn.User.ID & "', getdate() ) "
                If CommonFxn.ExecuteQuery(sSql) < 0 Then Return False
            Next
            ' ------------------------------------------------------------

            Return True
        End Function
#Region " Get & Save Size Group "
        Private Function SaveSizeDetails(ByVal strInvPODtlID As String) As Boolean
            Dim i As Integer
            Dim Qry, strNewID As String
            Dim drSize() As DataRow
            drSize = dtSize.Select("InvPODtlID = '" & Trim(strInvPODtlID) & "'")

            For i = 0 To drSize.Length - 1
                Qry = "Select pRowID From InvoicePOSizeDtl " & _
                    " Where InvPODtlID  = '" & Trim(strInvPODtlID) & "' " & _
                    "       And SizeID  = '" & Trim(drSize(i).Item("SizeID")) & "' "
                DataSet = CommonFxn.GetData(Qry)

                If DataSet.Tables(0).Rows.Count < 1 Then
                    If drSize(i).Item("ShippedQty") > 0 Then
                        strNewID = CommonFxn.GenerateNewID("InvoicePOSizeDtl")
                        Qry = "Insert into InvoicePOSizeDtl " & _
                            " ( pRowID, LocID, InvPODtlID, SizeID, ShippedQty, Price, " & _
                            " recDirty, recEnable, recAddUser, recUser ) " & _
                            " Values ('" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & Trim(drSize(i).Item("InvPODtlID")) & "', " & _
                            " '" & Trim(drSize(i).Item("SizeID")) & "', " & _
                            " " & drSize(i).Item("ShippedQty") & ", " & _
                            " " & IIf(drSize(i).Item("Price") > 0, drSize(i).Item("Price"), "null") & ", " & _
                            " 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
                        If CommonFxn.ExecuteQuery(Qry) < 0 Then Return False
                    End If
                Else
                    If drSize(i).Item("ShippedQty") > 0 Then
                        Qry = "Update InvoicePOSizeDtl Set " & _
                            " ShippedQty = " & Val(drSize(i).Item("ShippedQty")) & ", " & _
                            " Price = " & IIf(drSize(i).Item("Price") > 0, drSize(i).Item("Price"), "null") & ", " & _
                            " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " Where pRowID='" & DataSet.Tables(0).Rows(0).Item("pRowID") & "'"
                        If CommonFxn.ExecuteQuery(Qry) < 0 Then Return False
                    Else
                        Qry = "Delete InvoicePOSizeDtl " & _
                            " Where pRowID='" & DataSet.Tables(0).Rows(0).Item("pRowID") & "'"
                        If CommonFxn.ExecuteQuery(Qry) < 0 Then Return False
                    End If
                End If
            Next
            Return True
        End Function
        Private Function GetSizeDetails(ByRef drInvItem As DataRow) As Boolean
            Dim intSzLoop As Integer
            Dim strPOItemHdrRowID As String
            Dim arrSizeID(), arrSzShipQty(), arrSzPrice() As String
            Dim drNew, drSz() As DataRow
            Dim dblPrice, dblTShipQty, dblShipValue As Double

            strPOItemHdrRowID = drInvItem.Item("POItemHdrRowID")
            arrSizeID = Request.Form.GetValues("hdSzSizeID" & strPOItemHdrRowID)
            arrSzShipQty = Request.Form.GetValues("txtSzShippedQty" & strPOItemHdrRowID)
            arrSzPrice = Request.Form.GetValues("txtSzPricePerUnit" & strPOItemHdrRowID)

            If IsNothing(arrSizeID) Then Return False

            dblTShipQty = 0 : dblShipValue = 0
            For intSzLoop = 0 To arrSizeID.Length - 1
                drSz = dtSize.Select("InvPODtlID = '" & Trim(drInvItem.Item("pRowID")) & "' " & _
                    " And SizeID = '" & Trim(arrSizeID(intSzLoop)) & "'")

                dblPrice = drInvItem.Item("NetPrice")
                If Not IsNothing(arrSzPrice) Then
                    If arrSzPrice.Length > intSzLoop Then
                        dblPrice = arrSzPrice(intSzLoop)
                    End If
                End If

                If drSz.Length < 1 Then
                    drNew = dtSize.NewRow()
                    drNew.Item("InvPODtlID") = Trim(drInvItem.Item("pRowID"))
                    drNew.Item("SizeID") = Trim(arrSizeID(intSzLoop))
                    drNew.Item("ShippedQty") = Val(arrSzShipQty(intSzLoop))
                    drNew.Item("Price") = dblPrice
                    dtSize.Rows.Add(drNew)
                    GetSizeDetails = True
                Else
                    drNew = drSz(0)
                    If drNew.Item("ShippedQty") <> Val(arrSzShipQty(intSzLoop)) _
                            Or drNew.Item("Price") <> dblPrice Then
                        drNew.Item("ShippedQty") = Val(arrSzShipQty(intSzLoop))
                        drNew.Item("Price") = dblPrice
                        GetSizeDetails = True
                    End If
                End If

                dblTShipQty += drNew.Item("ShippedQty")
                dblShipValue += (drNew.Item("ShippedQty") * dblPrice)
            Next

            dblPrice = 0
            drInvItem.Item("ShippedQty") = dblTShipQty
            drInvItem.Item("NetValue") = dblShipValue
            If dblTShipQty > 0 Then drInvItem.Item("AvgPrice") = System.Math.Round(dblShipValue / dblTShipQty, 4)
        End Function
        Private Function GetSizeDetailsV1(ByVal strInvPODtlID As String, ByVal ItemPrice As Double, ByVal strSizeString As String) As Boolean
            Dim intCount As Integer
            Dim arrParamString(), arrRow() As String
            Dim drDetail(), drNew As DataRow

            arrParamString = Split(strSizeString, "|")
            If IsNothing(arrParamString) Then Exit Function

            For intCount = 0 To arrParamString.Length - 1
                arrRow = Split(arrParamString(intCount), "~")
                If arrRow.Length < 3 Then ReDim Preserve arrRow(2)

                drDetail = dtSize.Select("InvPODtlID = '" & Trim(strInvPODtlID) & "' And SizeID = '" & Trim(arrRow(0)) & "'")
                If drDetail.Length < 1 Then
                    drNew = dtSize.NewRow()
                    drNew.Item("InvPODtlID") = Trim(strInvPODtlID)
                    drNew.Item("SizeID") = Trim(arrRow(0))
                    drNew.Item("ShippedQty") = Val(arrRow(1))
                    drNew.Item("Price") = Val(arrRow(2))
                    dtSize.Rows.Add(drNew)
                    GetSizeDetailsV1 = True
                Else
                    If drDetail(0).Item("ShippedQty") <> Val(arrRow(1)) Or drDetail(0).Item("Price") <> Val(arrRow(2)) Then
                        drDetail(0).Item("ShippedQty") = Val(arrRow(1))
                        drDetail(0).Item("Price") = Val(arrRow(2))
                        GetSizeDetailsV1 = True
                    End If
                End If
            Next
            'If dblTQty > 0 Then dtItemHdr.Rows(0).Item("AvgPrice") = System.Math.Round(dblTValue / dblTQty, 4)
        End Function
        Private Function GetAndInsertSizeGroup(ByVal strInvPODtlRowID As String, ByVal strPOItemHdrRowID As String, ByVal dblItemPrice As Double) As Boolean
            Dim Qry, strNewID As String
            Dim intLoop, intShippedQty As Integer
            Dim dblItemValue, dblAvgPrice As Double
            intShippedQty = 0 : dblItemValue = 0 : dblAvgPrice = 0
            If Trim(strAssiInvID) = "" Then

                Qry = " Select POSz.SizeID, ISNULL(POSz.Price,POItemHdr.Price) As Price, " & _
                    " " & IIf(IsShipTo, "Hdr2.OrderQty", "POSz.OrderQty") & " " & _
                    "   - ISNULL((Select SUM(InvSz.ShippedQty) " & _
                    "       From InvoicePODtl InvPO  " & _
                    "       Inner join InvoicePOSizeDtl InvSz On InvSz.InvPODtlID = InvPO.pRowID And InvSz.SizeID = POSz.SizeID " & _
                    " 	    Inner Join InvoiceHdr InvHdr on InvHdr.pRowID = InvPO.InvHdrID " & _
                    "         	    And InvHdr.Status in ('00', '20') " & _
                    "         	    " & IIf(IsShipTo, "And InvHdr.ShipTo = Hdr2.ShipToID", "") & " " & _
                    "       Where InvPO.POItemHdrID = POSz.POItemHdrID " & _
                    "               And InvPO.pRowID <> '" & strInvPODtlRowID & "'),0) As ShippedQty " & _
                    " From POItemHdrSizeDtl POSz " & _
                    " Inner Join POItemHdr on POItemHdr.pRowID = POSz.POItemHdrID "
                If IsShipTo Then
                    Qry &= " Inner Join POItemHdrShipToSizeDtl Hdr2 on Hdr2.POItemHdrID = POItemHdr.pRowID " & _
                        " And Hdr2.ShipToID = '" & Trim(dtHdr.Rows(0).Item("ShipTo")) & "' And Hdr2.SizeID = POSz.SizeID "
                End If
                Qry &= " Where POSz.POItemHdrID = '" & strPOItemHdrRowID & "' "
            Else

                Qry = " Select POSz.SizeID, ISNULL(POSz.Price,POItemHdr.Price) As Price, " & _
                    " " & IIf(IsShipTo, "Hdr2.OrderQty as ShippedQty", "POSz.OrderQty as ShippedQty") & " " & _
                    " From POItemHdrSizeDtl POSz " & _
                    " Inner Join POItemHdr on POItemHdr.pRowID = POSz.POItemHdrID "
                If IsShipTo Then
                    Qry &= " Inner Join POItemHdrShipToSizeDtl Hdr2 on Hdr2.POItemHdrID = POItemHdr.pRowID " & _
                        " And Hdr2.ShipToID = '" & Trim(dtHdr.Rows(0).Item("ShipTo")) & "' And Hdr2.SizeID = POSz.SizeID "
                End If
                Qry &= " Where POSz.POItemHdrID = '" & strPOItemHdrRowID & "' "

            End If
            DataSet = CommonFxn.GetData(Qry)

            If DataSet.Tables(0).Rows.Count < 1 Then Return True

            For intLoop = 0 To DataSet.Tables(0).Rows.Count - 1
                If DataSet.Tables(0).Rows(intLoop).Item("ShippedQty") > 0 Then
                    strNewID = CommonFxn.GenerateNewID("InvoicePOSizeDtl")
                    Qry = "Insert into InvoicePOSizeDtl " & _
                            " ( pRowID, LocID, InvPODtlID, SizeID, ShippedQty, Price, " & _
                            " recDirty, recEnable, recAddUser, recUser ) " & _
                            " Values ('" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & Trim(strInvPODtlRowID) & "', " & _
                            " '" & Trim(DataSet.Tables(0).Rows(intLoop).Item("SizeID")) & "', " & _
                            " " & DataSet.Tables(0).Rows(intLoop).Item("ShippedQty") & ", " & _
                            " " & IIf(DataSet.Tables(0).Rows(intLoop).Item("Price") > 0, DataSet.Tables(0).Rows(intLoop).Item("Price"), "null") & ", " & _
                            " 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
                    If CommonFxn.ExecuteQuery(Qry) < 0 Then Return False
                    intShippedQty += DataSet.Tables(0).Rows(intLoop).Item("ShippedQty")
                    dblItemValue += (DataSet.Tables(0).Rows(intLoop).Item("ShippedQty") * IIf(DataSet.Tables(0).Rows(intLoop).Item("Price") > 0, DataSet.Tables(0).Rows(intLoop).Item("Price"), dblItemPrice))
                End If
            Next
            If intShippedQty > 0 Then
                dblAvgPrice = dblItemValue / intShippedQty
            End If
            Qry = " Update InvoicePODtl set ShippedQty = " & intShippedQty & ", " & _
                " AvgPrice = " & IIf(dblAvgPrice > 0 And dblAvgPrice <> dblItemPrice, dblAvgPrice, "null") & ", " & _
                " NetValue = " & dblItemValue & " " & _
                " Where pRowID =  '" & Trim(strInvPODtlRowID) & "' "
            If CommonFxn.ExecuteQuery(Qry) < 0 Then Return False
            Return True
        End Function
#End Region
        Function IsPOExistsInInvoice(ByVal POID As String, ByVal InvoiceHdrID As String, Optional ByVal SearchInActualPO As Boolean = False) As Boolean
            Dim dsTemp As DataSet
            If Not SearchInActualPO Then
                strQry = "IF Exists (Select Inv.pRowID From InvoicePOAdvanceDtl Inv " & _
                    "               Where Inv.POID = '" & Trim(POID) & "'" & _
                    "               And Inv.InvoiceHdrID = '" & Trim(InvoiceHdrID) & "'"
            Else
                strQry = "IF Exists (Select Inv.pRowID From InvoicePODtl Inv " & _
                    "               Inner Join POItemHdr On POItemHdr.pRowID = Inv.POItemHdrID" & _
                    "               Where POItemHdr.POID = '" & Trim(POID) & "'" & _
                    "               And Inv.InvHdrID = '" & Trim(InvoiceHdrID) & "'"
            End If
            strQry &= "               )" & _
                    "           Select 1 As Result " & _
                    "       Else                    " & _
                    "           Select 0 As Result "
            dsTemp = CommonFxn.GetData(strQry)
            Return dsTemp.Tables(0).Rows(0).Item("Result") > 0
        End Function
#End Region

#Region " Get & Save Packing Details "
        Private Function SavePackDetails() As Boolean
            Dim i As Integer
            Dim Qry, strNewID, strNewID1 As String

            For i = 0 To dtPack.Rows.Count - 1
                If Trim(dtPack.Rows(i).Item("pRowID")) = "" Or Trim(strAssiInvID) <> "" Then
                    If Val(dtPack.Rows(i).Item("RemoveFlag")) = 0 Then
                        strNewID = CommonFxn.GenerateNewID("InvoicePack")
                        Qry = "Insert into InvoicePack (pRowID, LocID, InvHdrID, " & _
                            " SeqNo, CarDemLength, CarDemWidth, CarDemheight, NoofCarton, " & _
                            " PerCartonSeries, PerCartonSeries1, PerCartonSeries2, " & _
                            " CBMPerCarton, GrossWtPerCarton, NetWtPerCarton, " & _
                            " recDirty, recEnable, recUser, recAddUser,POItemDtlID,ItemSizeID) " & _
                            " Values ('" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', '" & strpRowID & "', " & _
                            " " & dtPack.Rows(i).Item("SeqNo") & ", " & _
                            " " & dtPack.Rows(i).Item("CarDemLength") & ", " & _
                            " " & dtPack.Rows(i).Item("CarDemWidth") & ", " & _
                            " " & dtPack.Rows(i).Item("CarDemheight") & ", " & _
                            " " & dtPack.Rows(i).Item("NoofCarton") & ", " & _
                            " '" & Replace(Trim(dtPack.Rows(i).Item("PerCartonSeries")), "'", "''") & "', " & _
                            " '" & Replace(Trim(dtPack.Rows(i).Item("PerCartonSeries1")), "'", "''") & "', " & _
                            " '" & Replace(Trim(dtPack.Rows(i).Item("PerCartonSeries2")), "'", "''") & "', " & _
                            " " & dtPack.Rows(i).Item("CBMPerCarton") & ", " & _
                            " " & dtPack.Rows(i).Item("GrossWtPerCarton") & ", " & _
                            " " & dtPack.Rows(i).Item("NetWtPerCarton") & ", " & _
                            " 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "','" + dtPack.Rows(i).Item("POItemDtlID") + "','" + dtPack.Rows(i).Item("ItemSizeID") + "')"

                        If CommonFxn.ExecuteQuery(Qry, strNewID, "Insertion", "Invoice Pack") < 0 Then
                            ErrorCode2Msg("Could not Insert Packing Record!")
                            Return False
                        End If

                        ' ===== Copy InvoicePackPOItemDtl From Asso Invoice ===================
                        If Trim(strAssiInvID) <> "" Then
                            Dim dsTemp1 As DataSet
                            Dim dr(), dr1() As DataRow

                            ' ----- Check if there is any data that needs to be copied -------                           
                            If dtPackPOItemDtl Is Nothing OrElse dtPackPOItemDtl.Rows.Count < 1 Then Continue For
                            ' ----------------------------------------------------------------

                            Qry = " Select dtl.pRowID As InvdtlID, dtl.InvHdrID, dtl.POItemHdrID, ISNULL(sz.pRowID,'') As SizeDtlID, ISNULL(sz.SizeID,'') As SizeID " & _
                                " From InvoicePoDtl dtl" & _
                                " Left Join InvoicePOSizeDtl sz On sz.InvPODtlID = dtl.pRowID " & _
                                " Where dtl.InvHdrID = '" & strpRowID & "' "
                            dsTemp1 = CommonFxn.GetData(Qry)
                            If dsTemp1 Is Nothing OrElse dsTemp1.Tables.Count < 1 OrElse dsTemp1.Tables(0).Rows.Count < 1 Then Continue For

                            dr = dtPackPOItemDtl.Select("PackID = '" & Trim(dtPackAsso.Rows(i).Item("pRowID")) & "'")
                            If dr Is Nothing OrElse dr.Length < 1 Then Continue For

                            For j = 0 To dr.Length - 1

                                dr1 = dsTemp1.Tables(0).Select("POItemHdrID = '" & Trim(dr(j).Item("POItemHdrID")) & "' And SizeID = '" & Trim(dr(j).Item("SizeID")) & "'")
                                If dr1 Is Nothing OrElse dr1.Length < 1 Then Continue For

                                strNewID1 = CommonFxn.GenerateNewID("InvoicePackPOItemDtl")
                                strQry = " Insert into InvoicePackPOItemDtl ( pRowID, LocID, InvPackHdrID, InvPOItemDtlID, InvPOSizeDtlID, QtyPerCarton, NetWeight, " & _
                                    " recAdduser, recUser, ColorID, recEnable) " & _
                                    " Values ( '" & strNewID1 & "', " & _
                                    " '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                                    " '" & strNewID & "', " & _
                                    " '" & Trim(dr1(0).Item("InvdtlID")) & "', " & _
                                    " " & IIf(Trim(dr1(0).Item("SizeDtlID")) = "", "null", "'" & Trim(dr1(0).Item("SizeDtlID")) & "'") & ", " & _
                                    " " & Val(dr(j).Item("QtyPerCarton")) & ", " & _
                                    " " & Val(dr(j).Item("NetWeight")) & " , " & _
                                    " '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "', " & _
                                    " '" & Trim(dr(j).Item("ColorId")) & "'," & _
                                    " " & Val(dr(j).Item("recEnable")) & _
                                    " ) "

                                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                    ErrorCode2Msg("Could not insert the Packing record ")
                                    Return False
                                End If
                            Next
                        End If
                        ' =====================================================================

                    End If
                Else
                    If Val(dtPack.Rows(i).Item("RemoveFlag")) = 0 Then
                        Qry = "Update InvoicePack Set SeqNo = " & dtPack.Rows(i).Item("SeqNo") & ", " & _
                            " POItemDtlID = '" & dtPack.Rows(i).Item("POItemDtlID") & "', " & _
                            " ItemSizeID = '" & dtPack.Rows(i).Item("ItemSizeID") & "', " & _
                            " CarDemLength = " & dtPack.Rows(i).Item("CarDemLength") & ", " & _
                            " CarDemWidth = " & dtPack.Rows(i).Item("CarDemWidth") & ", " & _
                            " CarDemheight = " & dtPack.Rows(i).Item("CarDemheight") & ", " & _
                            " NoofCarton = " & dtPack.Rows(i).Item("NoofCarton") & ", " & _
                            " PerCartonSeries = '" & Replace(Trim(dtPack.Rows(i).Item("PerCartonSeries")), "'", "''") & "', " & _
                            " PerCartonSeries1 = '" & Replace(Trim(dtPack.Rows(i).Item("PerCartonSeries1")), "'", "''") & "', " & _
                            " PerCartonSeries2 = '" & Replace(Trim(dtPack.Rows(i).Item("PerCartonSeries2")), "'", "''") & "', " & _
                            " CBMPerCarton = " & dtPack.Rows(i).Item("CBMPerCarton") & ", " & _
                            " GrossWtPerCarton = " & dtPack.Rows(i).Item("GrossWtPerCarton") & ", " & _
                            " NetWtPerCarton = " & dtPack.Rows(i).Item("NetWtPerCarton") & ", " & _
                            " recEnable = 1, recDirty = 1, recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                            " Where pRowID='" & dtPack.Rows(i).Item("pRowID") & "'"
                        If CommonFxn.ExecuteQuery(Qry, dtPack.Rows(i).Item("pRowID"), "Updation of Packing", "Invoice Pack") < 0 Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not Update Packing record!")
                            Return False
                        End If
                    Else
                        Qry = "Delete InvoicePack " & _
                            " Where pRowID='" & dtPack.Rows(i).Item("pRowID") & "'"
                        If CommonFxn.ExecuteQuery(Qry, dtPack.Rows(i).Item("pRowID"), "Deletion of Packing", "Invoice Pack") < 0 Then
                            ErrorCode2Msg("Could not Delete Packing record!")
                            Return False
                        End If
                    End If
                End If
            Next
            Return True
        End Function

        Private Function GetPackDetails() As Boolean
            Dim drPackDetail(), drPackNew As DataRow
            Dim arrPack(), arrRowPack() As String
            Dim intCount As Integer
            Dim blnDirty As Boolean

            If Trim(Request("hdInvoicePackDetails_Save")) = "" Then Return False
            arrRowPack = Split(Trim(Request("hdInvoicePackDetails_Save")), "|~!")
            If IsNothing(arrRowPack) Then Return False
            If blnGMaxModification And Trim(strAssiInvID) <> "" Then dtPack.Rows.Clear()
            For intCount = 0 To arrRowPack.Length - 1
                arrPack = Split(arrRowPack(intCount), "!~|")
                If arrPack.Length < 13 Then ReDim Preserve arrRowPack(12)

                drPackDetail = dtPack.Select("pRowID='" & Trim(arrPack(0)) & "'")
                If blnItemRelation Then
                    If drPackDetail.Length = 0 Then
                        drPackNew = dtPack.NewRow()
                        drPackNew.Item("pRowID") = ""
                        drPackNew.Item("POItemDtlID") = Trim(arrPack(1))
                        drPackNew.Item("ItemSizeID") = Trim(arrPack(2))
                        drPackNew.Item("CarDemLength") = Val(arrPack(3))
                        drPackNew.Item("CarDemWidth") = Val(arrPack(4))
                        drPackNew.Item("CarDemheight") = Val(arrPack(5))
                        drPackNew.Item("NoofCarton") = Val(arrPack(6))
                        drPackNew.Item("PerCartonSeries") = Trim(arrPack(7))
                        drPackNew.Item("PerCartonSeries1") = Trim(arrPack(8))
                        drPackNew.Item("PerCartonSeries2") = Trim(arrPack(9))
                        drPackNew.Item("CBMPerCarton") = Val(arrPack(10))
                        drPackNew.Item("GrossWtPerCarton") = Val(arrPack(11))
                        drPackNew.Item("NetWtPerCarton") = Val(arrPack(12))
                        drPackNew.Item("SeqNo") = Val(arrPack(13))
                        drPackNew.Item("RemoveFlag") = Val(arrPack(14))

                        dtPack.Rows.Add(drPackNew)
                        blnDirty = True
                    Else
                        If drPackDetail(0).Item("POItemDtlID") <> Trim(arrPack(1)) _
                                Or drPackDetail(0).Item("ItemSizeID") <> Trim(arrPack(2)) _
                                Or drPackDetail(0).Item("CarDemLength") <> Val(arrPack(3)) _
                               Or drPackDetail(0).Item("CarDemWidth") <> Val(arrPack(4)) _
                                Or drPackDetail(0).Item("CarDemheight") <> Val(arrPack(5)) _
                                Or drPackDetail(0).Item("NoofCarton") <> Val(arrPack(6)) _
                                Or drPackDetail(0).Item("PerCartonSeries") <> Trim(arrPack(7)) _
                                Or drPackDetail(0).Item("PerCartonSeries1") <> Trim(arrPack(8)) _
                                Or drPackDetail(0).Item("PerCartonSeries2") <> Trim(arrPack(9)) _
                                Or drPackDetail(0).Item("CBMPerCarton") <> Val(arrPack(10)) _
                                Or drPackDetail(0).Item("GrossWtPerCarton") <> Val(arrPack(11)) _
                                Or drPackDetail(0).Item("NetWtPerCarton") <> Val(arrPack(12)) _
                                Or drPackDetail(0).Item("SeqNo") <> Val(arrPack(13)) _
                                Or drPackDetail(0).Item("RemoveFlag") <> Val(arrPack(14)) Then
                            drPackDetail(0).Item("POItemDtlID") = Trim(arrPack(1))
                            drPackDetail(0).Item("ItemSizeID") = Trim(arrPack(2))
                            drPackDetail(0).Item("CarDemLength") = Val(arrPack(3))
                            drPackDetail(0).Item("CarDemWidth") = Val(arrPack(4))
                            drPackDetail(0).Item("CarDemheight") = Val(arrPack(5))
                            drPackDetail(0).Item("NoofCarton") = Val(arrPack(6))
                            drPackDetail(0).Item("PerCartonSeries") = Trim(arrPack(7))
                            drPackDetail(0).Item("PerCartonSeries1") = Trim(arrPack(8))
                            drPackDetail(0).Item("PerCartonSeries2") = Trim(arrPack(9))
                            drPackDetail(0).Item("CBMPerCarton") = Val(arrPack(10))
                            drPackDetail(0).Item("GrossWtPerCarton") = Val(arrPack(11))
                            drPackDetail(0).Item("NetWtPerCarton") = Val(arrPack(12))
                            drPackDetail(0).Item("SeqNo") = Val(arrPack(13))
                            drPackDetail(0).Item("RemoveFlag") = Val(arrPack(14))
                            blnDirty = True
                        End If
                    End If
                Else
                    If drPackDetail.Length = 0 Then
                        drPackNew = dtPack.NewRow()
                        drPackNew.Item("pRowID") = ""
                        drPackNew.Item("CarDemLength") = Val(arrPack(1))
                        drPackNew.Item("CarDemWidth") = Val(arrPack(2))
                        drPackNew.Item("CarDemheight") = Val(arrPack(3))
                        drPackNew.Item("NoofCarton") = Val(arrPack(4))
                        drPackNew.Item("PerCartonSeries") = Trim(arrPack(5))
                        drPackNew.Item("PerCartonSeries1") = Trim(arrPack(6))
                        drPackNew.Item("PerCartonSeries2") = Trim(arrPack(7))
                        drPackNew.Item("CBMPerCarton") = Val(arrPack(8))
                        drPackNew.Item("GrossWtPerCarton") = Val(arrPack(9))
                        drPackNew.Item("NetWtPerCarton") = Val(arrPack(10))
                        drPackNew.Item("SeqNo") = Val(arrPack(11))
                        drPackNew.Item("RemoveFlag") = Val(arrPack(12))
                        dtPack.Rows.Add(drPackNew)
                        blnDirty = True
                    Else
                        If drPackDetail(0).Item("CarDemLength") <> Val(arrPack(1)) _
                                Or drPackDetail(0).Item("CarDemWidth") <> Val(arrPack(2)) _
                                Or drPackDetail(0).Item("CarDemheight") <> Val(arrPack(3)) _
                                Or drPackDetail(0).Item("NoofCarton") <> Val(arrPack(4)) _
                                Or drPackDetail(0).Item("PerCartonSeries") <> Trim(arrPack(5)) _
                                Or drPackDetail(0).Item("PerCartonSeries1") <> Trim(arrPack(6)) _
                                Or drPackDetail(0).Item("PerCartonSeries2") <> Trim(arrPack(7)) _
                                Or drPackDetail(0).Item("CBMPerCarton") <> Val(arrPack(8)) _
                                Or drPackDetail(0).Item("GrossWtPerCarton") <> Val(arrPack(9)) _
                                Or drPackDetail(0).Item("NetWtPerCarton") <> Val(arrPack(10)) _
                                Or drPackDetail(0).Item("SeqNo") <> Val(arrPack(11)) _
                                Or drPackDetail(0).Item("RemoveFlag") <> Val(arrPack(12)) Then
                            drPackDetail(0).Item("CarDemLength") = Val(arrPack(1))
                            drPackDetail(0).Item("CarDemWidth") = Val(arrPack(2))
                            drPackDetail(0).Item("CarDemheight") = Trim(arrPack(3))
                            drPackDetail(0).Item("NoofCarton") = Val(arrPack(4))
                            drPackDetail(0).Item("PerCartonSeries") = Trim(arrPack(5))
                            drPackDetail(0).Item("PerCartonSeries1") = Trim(arrPack(6))
                            drPackDetail(0).Item("PerCartonSeries2") = Trim(arrPack(7))
                            drPackDetail(0).Item("CBMPerCarton") = Val(arrPack(8))
                            drPackDetail(0).Item("GrossWtPerCarton") = Val(arrPack(9))
                            drPackDetail(0).Item("NetWtPerCarton") = Val(arrPack(10))
                            drPackDetail(0).Item("SeqNo") = Val(arrPack(11))
                            drPackDetail(0).Item("RemoveFlag") = Val(arrPack(12))
                            blnDirty = True
                        End If
                    End If
                End If
            Next
            Return blnDirty
        End Function

        Private Function AutoSavePackDetails() As Boolean
            Dim i, iVal As Integer
            Dim Qry, strNewID As String

            If Request("txtTotCarton") = 0 And Request("txtTotCBM") = 0 And Request("txtTotGWt") = 0 And Request("txtTotNWt") = 0 Then Return True

            ' -- Clear Packing Details ------------------------------------------------------
            Qry = "Delete InvoicePackPOItemDtl " & _
                " Where InvPackHdrID in (Select InvoicePack.pRowID From InvoicePack " & _
                "                               Where InvoicePack.pRowID = InvoicePackPOItemDtl.InvPackHdrID " & _
                "                                   And InvoicePack.InvHdrID ='" & strpRowID & "' )"
            If CommonFxn.ExecuteQuery(Qry) < 0 Then
                ErrorCode2Msg("Could not Clear Packing details!")
                Return False
            End If
            Qry = "Delete VesselContainerCartonsDtl " & _
                " Where InvoicePackRowID in (Select InvoicePack.pRowID From InvoicePack " & _
                "                               Where InvoicePack.pRowID = VesselContainerCartonsDtl.InvoicePackRowID " & _
                "                                   And InvoicePack.InvHdrID ='" & strpRowID & "' )"
            If CommonFxn.ExecuteQuery(Qry) < 0 Then
                ErrorCode2Msg("Could not Clear Packing details!")
                Return False
            End If
            Qry = "Delete InvoicePack " & _
                " Where InvHdrID='" & strpRowID & "'"
            If CommonFxn.ExecuteQuery(Qry) < 0 Then
                ErrorCode2Msg("Could not Clear Packing details!")
                Return False
            End If
            ' -------------------------------------------------------------------------------

            ' -- Generate Packing Details ---------------------------------------------------
            strNewID = CommonFxn.GenerateNewID("InvoicePack")
            iVal = Val(dtHdr.Rows(0).Item("TotalNoCarton"))
            Qry = "Insert into InvoicePack (pRowID, LocID, InvHdrID, " & _
                " SeqNo, CarDemLength, CarDemWidth, CarDemheight, NoofCarton, " & _
                " PerCartonSeries, PerCartonSeries1, PerCartonSeries2, " & _
                " CBMPerCarton, GrossWtPerCarton, NetWtPerCarton, " & _
                " recDirty, recEnable, recUser, recAddUser) " & _
                " Values ('" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', '" & strpRowID & "', " & _
                " 1, 0, 0, 0, " & _
                " " & dtHdr.Rows(0).Item("TotalNoCarton") & ", " & _
                " '" & Replace(Trim(dtHdr.Rows(0).Item("CartonSeries")), "'", "''") & "', " & _
                " '" & Replace(Trim(dtHdr.Rows(0).Item("CartonSeriesPrefix")), "'", "''") & "', " & _
                " '" & Replace(Trim(dtHdr.Rows(0).Item("CartonSeriesSuffix")), "'", "''") & "', " & _
                " " & IIf(iVal > 0, dtHdr.Rows(0).Item("TotalCBM") / IIf(iVal > 0, iVal, 1), 0) & ", " & _
                " " & IIf(iVal > 0, dtHdr.Rows(0).Item("TotalGrossWt") / IIf(iVal > 0, iVal, 1), 0) & ", " & _
                " " & IIf(iVal > 0, dtHdr.Rows(0).Item("TotaNetWt") / IIf(iVal > 0, iVal, 1), 0) & ", " & _
                " 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
            If CommonFxn.ExecuteQuery(Qry) < 0 Then
                ErrorCode2Msg("Could not Generate Packing Record!")
                Return False
            End If
            ' -------------------------------------------------------------------------------

            Return True
        End Function
#End Region

#Region " Auto Generate Vessel Details "
        Private Function AutoVesselDetails() As Boolean
            Dim i As Integer
            Dim Qry, strValue, strValue2, strNewVesselID, strNewAWBID, strNewContainerID As String

            ' -- Generate Vessel Record -----------------------------------------------------
            strNewVesselID = CommonFxn.GenerateNewID("VesselHeader")
            Qry = "Insert into VesselHeader ( pRowID, LocID, " & _
                " VesselDescr, LRTeamID, ShipViaID, PortLoadingID, PortDischargeID, " & _
                " ETD, ActETD, recEnable, recDirty, recAddUser, recUser ) " & _
                " Values ( '" & Trim(strNewVesselID) & "', " & _
                " '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                " '" & Replace(Trim(dtHdr.Rows(0).Item("InvVesselDescr")), "'", "''") & "', " & _
                " " & IIf(Trim(dtHdr.Rows(0).Item("LRID")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("LRID")) & "'") & ", " & _
                " " & IIf(Trim(dtHdr.Rows(0).Item("ShipVia")) = "", "Null", "'" & dtHdr.Rows(0).Item("ShipVia") & "'") & ", " & _
                " " & IIf(Trim(dtHdr.Rows(0).Item("PortofLoading")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("PortofLoading")) & "'") & ", " & _
                " " & IIf(Trim(dtHdr.Rows(0).Item("PortofDischarge")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("PortofDischarge")) & "'") & ", " & _
                " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ETD"), intDtFormat), intDtFormat) & ", " & _
                " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ETD"), intDtFormat), intDtFormat) & ", " & _
                " 1, 1, '" & Trim(CommonFxn.User.ID) & "', '" & Trim(CommonFxn.User.ID) & "')"
            If CommonFxn.ExecuteQuery(Qry) < 0 Then Return False
            ' -------------------------------------------------------------------------------

            ' -- Generate AWB / BL Record ---------------------------------------------------
            strValue = Trim(dtHdr.Rows(0).Item("InvAWBNo"))
            If Trim(strValue) = "" Then strValue = Trim(dtHdr.Rows(0).Item("InvNo"))

            strValue2 = CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("InvAWBDate"))
            If Trim(strValue2) = "" Then strValue2 = CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ETD"))
            strNewAWBID = CommonFxn.GenerateNewID("VesselAWBDtl")
            Qry = "Insert into VesselAWBDtl ( pRowID, LocID, VesselHdrID, " & _
                " AWBNo, AWBDate, HAWBNo, CustomerID, VendorID, " & _
                " recEnable, recDirty, recAddUser, recUser ) " & _
                " Values ( '" & Trim(strNewAWBID) & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                " '" & Trim(strNewVesselID) & "', " & _
                " '" & Replace(strValue, "'", "''") & "', " & _
                " " & CommonFxn.DateCheck.GetStr2DateToSave(strValue2) & ", " & _
                " '" & Replace(Trim(dtHdr.Rows(0).Item("HAWBNo")), "'", "''") & "', " & _
                " '" & Trim(dtHdr.Rows(0).Item("CustomerID")) & "', " & _
                " '" & Trim(dtHdr.Rows(0).Item("VendorID")) & "', " & _
                " 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
            If CommonFxn.ExecuteQuery(Qry) < 0 Then Return False
            ' -------------------------------------------------------------------------------

            ' -- Generate Container Record --------------------------------------------------
            strValue = Trim(dtHdr.Rows(0).Item("InvContainerNo"))
            If Trim(strValue) = "" Then strValue = Trim(dtHdr.Rows(0).Item("InvVesselDescr"))
            strValue2 = ""

            strNewContainerID = CommonFxn.GenerateNewID("VesselContainerDtl")
            Qry = "Insert into VesselContainerDtl ( pRowID, LocID, VesselHdrID, ContainerNo, ContainerTypeID, " & _
                " recEnable, recDirty, recAddUser, recUser ) " & _
                " Values ( '" & Trim(strNewContainerID) & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                " '" & Trim(strNewVesselID) & "', " & _
                " '" & Replace(strValue, "'", "''") & "', " & _
                " " & IIf(Trim(strValue2) = "", "Null", "'" & Trim(strValue2) & "'") & ", " & _
                " 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
            If CommonFxn.ExecuteQuery(Qry) < 0 Then Return False
            ' -------------------------------------------------------------------------------

            ' -- Load Invoice to BL / AWB ---------------------------------------------------
            Qry = " Update InvoiceHdr set AWBNo = '" & Trim(strNewAWBID) & "' " & _
                  " Where pRowID =  '" & strpRowID & "' "
            If CommonFxn.ExecuteQuery(Qry) < 0 Then Return False
            ' -------------------------------------------------------------------------------

            dtHdr.Rows(0).Item("VesselID") = strNewVesselID
            dtHdr.Rows(0).Item("AWBNo") = strNewAWBID
            POFxn.UpdateShipValue(strNewVesselID, 3)

            Return True
        End Function
        Private Function DeleteVesselDetails() As Boolean
            Dim i As Integer
            Dim Qry As String

            ' -- Update Invoice Header to UNLOAD ----------------------------
            Qry = " Update InvoiceHdr set AWBNo = null " & _
                  " Where pRowID =  '" & strpRowID & "' "
            If CommonFxn.ExecuteQuery(Qry) < 0 Then Return False
            ' ---------------------------------------------------------------

            ' -- DELETE Vessel AWB Detail -----------------------------------
            Qry = " Delete From VesselAWBDtl " & _
                  " Where pRowID =  '" & Trim(dtHdr.Rows(0).Item("AWBNo")) & "' "
            CommonFxn.ExecuteQuery(Qry)
            ' If CommonFxn.ExecuteQuery(Qry) < 0 Then Return False
            ' ---------------------------------------------------------------

            ' -- DELETE Vessel Container Details ----------------------------
            Qry = " Delete From VesselContainerDtl " & _
                  " Where VesselHdrID =  '" & Trim(dtHdr.Rows(0).Item("VesselID")) & "' "
            CommonFxn.ExecuteQuery(Qry)
            ' If CommonFxn.ExecuteQuery(Qry) < 0 Then Return False
            ' ---------------------------------------------------------------

            ' -- DELETE Vessel Detail ---------------------------------------
            Qry = " Delete From VesselHeader " & _
                  " Where pRowID =  '" & Trim(dtHdr.Rows(0).Item("VesselID")) & "' "
            CommonFxn.ExecuteQuery(Qry)
            ' If CommonFxn.ExecuteQuery(Qry) < 0 Then Return False
            ' ---------------------------------------------------------------

            Return True
        End Function
#End Region

#Region " Delete Invoices "
        Private Sub btnDelete_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnDelete.ServerClick
            Dim strTemp As String
            strTemp = POFxn.RemoveInvoice(strpRowID)
            ErrorCode2Msg(strTemp)
            intCloseMe = IIf(Trim(strTemp) <> "", 0, 1)
            blnRefresh = Trim(strTemp) = ""
        End Sub

#End Region

#Region " Get & Save Tax Detail "
        Private Function SaveTaxDetails() As Boolean
            Dim i As Integer
            Dim strTaxRowID As String

            For i = 0 To dtTax.Rows.Count - 1
                If Trim(dtTax.Rows(i).Item("pRowID")) = "" Then  ' Insert
                    If dtTax.Rows(i).Item("ComponentValue") <> 0 Then
                        strTaxRowID = CommonFxn.GenerateNewID("InvoiceTaxDtl")
                        strQry = " Insert into InvoiceTaxDtl( pRowID, LocID, InvHdrID, " & _
                            " ComponentID, ComponentFormula, ComponentValueModified, " & _
                            " ComponentPage, ComponentValue, InvoiceValue, recEnable, recDirty, recUser ) " & _
                            " Values( '" & strTaxRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & strpRowID & "', " & _
                            " '" & Trim(dtTax.Rows(i).Item("ComponentID")) & "', " & _
                            " " & dtTax.Rows(i).Item("ComponentFormula") & ", " & _
                            " " & dtTax.Rows(i).Item("ComponentValueModified") & ", " & _
                            " " & dtTax.Rows(i).Item("ComponentPage") & ", " & _
                            " " & dtTax.Rows(i).Item("ComponentValue") & ", " & _
                            " " & Val(dtTax.Rows(i).Item("InvoiceValue")) & ", " & _
                            " 1, 1, '" & CommonFxn.User.ID & "') "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not Insert Tax Details!")
                            Return False
                        End If
                    End If
                Else
                    If dtTax.Rows(i).Item("ComponentValue") <> 0 Then
                        strQry = " Update InvoiceTaxDtl set " & _
                            " ComponentID = '" & Trim(dtTax.Rows(i).Item("ComponentID")) & "', " & _
                            " ComponentFormula = " & dtTax.Rows(i).Item("ComponentFormula") & ", " & _
                            " ComponentValueModified = " & dtTax.Rows(i).Item("ComponentValueModified") & ", " & _
                            " ComponentPage = " & dtTax.Rows(i).Item("ComponentPage") & ", " & _
                            " ComponentValue = " & dtTax.Rows(i).Item("ComponentValue") & ", " & _
                            " InvoiceValue = " & Val(dtTax.Rows(i).Item("InvoiceValue")) & ", " & _
                            " recEnable=1, recDirty=1, recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " Where pRowID = '" & Trim(dtTax.Rows(i).Item("pRowID")) & "' "
                    Else
                        strQry = " Delete InvoiceTaxDtl " & _
                            " Where pRowID = '" & Trim(dtTax.Rows(i).Item("pRowID")) & "' "
                    End If
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorCode2Msg("Could not Update Tax Details!")
                        Return False
                    End If
                End If
            Next
            Return True
        End Function
        Private Function GetTaxDetails() As Boolean
            Dim intCounter As Integer
            Dim arrTaxVal(), arrTaxRowVal() As String
            Dim drTaxDtl(), drNew As DataRow

            If Trim(Request("hdInvoiceTaxDetails_Save")) = "" Then Return False

            arrTaxRowVal = Split(Trim(Request("hdInvoiceTaxDetails_Save")), "|~!")
            If IsNothing(arrTaxRowVal) Then Return False

            For intCounter = 0 To arrTaxRowVal.Length - 1
                If Trim(arrTaxRowVal(intCounter)) <> "" Then
                    arrTaxVal = Split(arrTaxRowVal(intCounter), "!~|")
                    If arrTaxVal.Length < 8 Then ReDim Preserve arrTaxVal(7)

                    drTaxDtl = dtTax.Select("pRowID = '" & Trim(arrTaxVal(0)) & "' ")
                    If drTaxDtl.Length = 0 Then
                        drNew = dtTax.NewRow()
                        drNew.Item("pRowID") = ""
                        drNew.Item("ComponentID") = Trim(arrTaxVal(1))
                        drNew.Item("ComponentDescr") = Trim(arrTaxVal(2))
                        drNew.Item("ComponentFormula") = Val(arrTaxVal(3))
                        drNew.Item("ComponentValueModified") = Val(arrTaxVal(4))
                        drNew.Item("ComponentPage") = Val(arrTaxVal(5))
                        drNew.Item("ComponentValue") = Val(arrTaxVal(6))
                        drNew.Item("InvoiceValue") = Val(arrTaxVal(7))
                        dtTax.Rows.Add(drNew)

                        GetTaxDetails = True
                    Else
                        If drTaxDtl(0).Item("ComponentValueModified") <> Val(arrTaxVal(4)) _
                                Or drTaxDtl(0).Item("ComponentPage") <> Val(arrTaxVal(5)) _
                                Or drTaxDtl(0).Item("ComponentValue") <> Val(arrTaxVal(6)) _
                                Or drTaxDtl(0).Item("InvoiceValue") <> Val(arrTaxVal(7)) Or Trim(strAssiInvID) <> "" Then


                            drTaxDtl(0).Item("ComponentValueModified") = Val(arrTaxVal(4))
                            drTaxDtl(0).Item("ComponentPage") = Val(arrTaxVal(5))
                            drTaxDtl(0).Item("ComponentValue") = Val(arrTaxVal(6))
                            drTaxDtl(0).Item("InvoiceValue") = Val(arrTaxVal(7))
                        End If
                        GetTaxDetails = True
                    End If
                End If
            Next
        End Function
#End Region

        'Added update remark button for JNitin on 09-Dec-2015 By amit
        Private Sub btnUpdateRemarks_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdateRemarks.ServerClick
            strQry = ""
            strQry = " Update InvoiceHdr set " & _
                    " Remarks = " & "'" & Request("txtRemarks") & "'" & " " & _
                    " Where pRowID =  '" & strpRowID & "' "
            If CommonFxn.ExecuteQuery(strQry, strpRowID, "Updation", "InvoiceHdr") < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Update Remarks !!")
            End If
            LoadDataTables()
        End Sub

#End Region

#Region " Build PO Commitment "
        Public Function BuildPOCommitment() As String
            Dim strReturn, strQry, strVal As String
            Dim dt As DataTable
            strReturn = "" : strQry = "" : strVal = ""

            '----- Get PO Ids -------------------------------------------------
            strPOIDs = ""
            For i = 0 To dtCommitNow.Rows.Count - 1
                If InStr(strPOIDs, Trim(dtCommitNow.Rows(i).Item("POID"))) < 1 Then strPOIDs &= IIf(Trim(strPOIDs) = "", "", ",") & "'" & Trim(dtCommitNow.Rows(i).Item("POID")) & "'"
            Next
            '------------------------------------------------------------------
            If Trim(strPOIDs) = "" Then Return ""

            strQry = "Select DISTINCT Hdr.pRowID , ISNULL(Hdr.OwnNo,Hdr.ClaimNo) As ClaimNo " & _
                    " " & _
                    " FROM ClaimHdr Hdr " & _
                    " INNER JOIN ClaimPOCommitmentDtl ClaimCommit ON ClaimCommit.ClaimHdrID = Hdr.pRowID " & _
                    " WHERE ClaimCommit.POID IN (" & Trim(strPOIDs) & ") And Hdr.pRowID Not IN " & _
                    " (Select ClaimAdjustDtl.ClaimHdrID from ClaimAdjustDtl  Where ClaimAdjustDtl.ClaimHdrID = Hdr.pRowID And  ClaimAdjustDtl.InvID ='" & Trim(strpRowID) & "' )"

            DataSet = CommonFxn.GetData(strQry)
            If IsNothing(DataSet) OrElse DataSet.Tables.Count < 1 OrElse DataSet.Tables(0).Rows.Count < 1 Then Return ""

            strReturn &= "Committed : "

            For i = 0 To DataSet.Tables(0).Rows.Count - 1
                strVal &= IIf(Trim(strVal) = "", "", ", ")
                If Not btnRework.Visible Then strVal &= "<a class='ErrorMessage Bold' href='javascript:CallForm(" & Chr(34) & "CLM" & Chr(34) & ", " & Chr(34) & "" & Trim(DataSet.Tables(0).Rows(i).Item("pRowID")) & "" & Chr(34) & ", " & Chr(34) & "" & Trim(strpRowID) & "" & Chr(34) & ")'>"
                strVal &= Trim(DataSet.Tables(0).Rows(i).Item("ClaimNo"))
                If Not btnRework.Visible Then strVal &= "</a>"
            Next
            strReturn &= strVal

            Return strReturn
        End Function
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.InvoiceEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOver_JS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('INVOICEENTRY', InvoiceEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ---------------------------------------------------------------------- 

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            '--------- Tab View Related Functions ----------------------------------            
            sbScript.Append("var isTabView = " & IIf(IsTabView = 1, "true", "false") & ";" & vbNewLine)

            sbScript.Append("SaveClassicViewSetting();" & vbNewLine)

            sbScript.Append(" HideAllTabs(); " & vbNewLine)
            If IsTabView Then sbScript.Append(" ResetTabs(GetValueByID('hdSelectedTab'));" & vbNewLine)
            '-----------------------------------------------------------------------

            '' ---- Packing Details ------------------------------------------------
            If blnGMaxModification Then
                Page.ClientScript.RegisterClientScriptInclude("GmxInvoicePackDetailsJS", "AddOns/GmxInvoicePackDetails.js")
            Else
                Page.ClientScript.RegisterClientScriptInclude("InvoicePackDetailsJS", "AddOns/InvoicePackDetails.js")
            End If

            sbScript.Append(BuildClientSideScript_InvoicePackDetails())
            '' ---------------------------------------------------------------------- 

            '' ---- Tax Details -----------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("InvoiceTaxDetailsJS", "AddOns/InvoiceTaxDetails.js")
            sbScript.Append(BuildClientSideScript_InvoiceTaxDetails())
            '' ---------------------------------------------------------------------- 

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------

            '' ---- Page Load -------------------------------------------------------
            sbScript.Append("function pLoad() { " & vbNewLine)
            If blnRefresh Then
                sbScript.Append("   SetParentAttributeByID('btnSearchGo', '', 'click', '');" & vbNewLine)
            End If
            If intCloseMe = 1 Then
                sbScript.Append("   CloseME();" & vbNewLine)
                sbScript.Append("   return;" & vbNewLine)
            End If

            sbScript.Append("   ShowInvoiceValuesInfo();" & vbNewLine)
            sbScript.Append("   ShowPOLogisticDelayReason();" & vbNewLine)
            ' sbScript.Append("   SetRemarks('" + dtHdr.Rows(0).Item("Remarks") + "');" & vbNewLine)

            If IsPOCommodity Then
                'sbScript.Append("   ShowCommoditySummary();" & vbNewLine)
                sbScript.Append("   CalcNetWeight(" & dtItemDtl.Rows.Count - 1 & ");" & vbNewLine)
            End If


            If Not Page.IsPostBack Then
                sbScript.Append("   jsSetWindowPosition(900, screen.availHeight - 20, true);" & vbNewLine)
            End If

            If blnPOAdvanceApplicable Then
                ' By the use of following code - POAdvance automatically set to 'Less' and Total Invoice Value will be automatically calculated.
                sbScript.Append(" document.Form1.rdInvPOAdvances[2].click();")
            End If
            sbScript.Append("}	 " & vbNewLine)
            '' ----------------------------------------------------------------------

            ' -------------------- Claim Settle -------------------------------------------  
            sbScript.Append(" function SelectClaimSettle_Help(jInvID) {" & vbNewLine)
            sbScript.Append("   var strsearch =" & Chr(34) & "CustomerID='" & dtHdr.Rows(0).Item("CustomerID") & "'" & Chr(34) & ";" & vbNewLine)
            sbScript.Append("   strsearch += " & Chr(34) & " AND ClaimHdr.pRowID not in (" & _
                                "Select ClaimAdjustDtl.ClaimHdrID From ClaimAdjustDtl Where ClaimAdjustDtl.ClaimHdrID = ClaimHdr.pRowID And ClaimAdjustDtl.InvID='" & Chr(34) & "+jInvID +" & Chr(34) & "'" & _
                                ")" & Chr(34) & "; " & vbNewLine)
            sbScript.Append("   SetValueByID('txtSelectClaimSettleInvID','',jInvID);" & vbNewLine)
            sbScript.Append("   jsOpenHelp('280', 'txtSelectClaimSettleText', 'txtSelectClaimSettleID', 'btnClaimSettle_OnSelected', strsearch, -1, 1);" & vbNewLine)
            sbScript.Append(" } " & vbNewLine)

            sbScript.Append("function SelectClaimSettle_Add() { " & vbNewLine)
            sbScript.Append("  if(IsBlank(GetValueByID('txtSelectClaimSettleInvID')) || IsBlank(GetValueByID('txtSelectClaimSettleText'))) return;" & vbNewLine)
            sbScript.Append("  var sInvID, sClaimHdrID, sClaimHdrNo;" & vbNewLine)
            sbScript.Append("  sClaimHdrNo = strTrans(GetValueByID('txtSelectClaimSettleText'),'//','/');" & vbNewLine)
            sbScript.Append("  sClaimHdrID = strTrans(GetValueByID('txtSelectClaimSettleID'),'//','/');" & vbNewLine)
            sbScript.Append("  sInvID = strTrans(GetValueByID('txtSelectClaimSettleInvID'),'//','/');" & vbNewLine)
            sbScript.Append("  SetValueByID('txtSelectClaimSettleText','','');" & vbNewLine)
            sbScript.Append("  SetValueByID('txtSelectClaimSettleID','','');" & vbNewLine)
            sbScript.Append("  SetValueByID('txtSelectClaimSettleInvID','','');" & vbNewLine)
            sbScript.Append("   CallForm('CLM', sClaimHdrID, sInvID);" & vbNewLine)
            sbScript.Append("}" & vbNewLine)


            ' -----------------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

            ' ----- Handle any special character for Customer Item Descr field -----
            sbScript.Remove(0, sbScript.Length)

            sbScript.Append(vbNewLine)
            sbScript.Append("if(document.Form1.hdpRowID.length == null)" & vbNewLine)
            sbScript.Append("   document.Form1.hdPOItemDescr.value = escape(document.Form1.hdPOItemDescr.value);" & vbNewLine)
            sbScript.Append("else" & vbNewLine)
            sbScript.Append("   for(var i=0; i < document.Form1.hdpRowID.length; i++)" & vbNewLine)
            sbScript.Append("       document.Form1.hdPOItemDescr[i].value = escape(document.Form1.hdPOItemDescr[i].value);" & vbNewLine)

            ScriptManager.RegisterOnSubmitStatement(Me, Me.GetType(), "SubmitScript", sbScript.ToString())
            ' ----------------------------------------------------------------------
        End Sub
#End Region

    End Class


End Namespace
