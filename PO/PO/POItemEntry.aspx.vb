Namespace BuyerEaseBH

    Partial Class POItemEntry
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass

        Public DataSet, Dstemp, DsRemark, DataSetAgent, DatasetSaleCommissionType As DataSet
        Public dtHdr, dtItemHdr, dtItemDtl, dtCritical, dtProdSpecs, dtItemSizes, dtItemSizeMatrix, dtSetSizes, dtShipTo, dtShipToQty, dtShipToSzQty, dtCustomerStore, dtModLog, dtFormConfig, dtCmb20, dtCmb40, dtCmb40HQ, AgentDetails As DataTable

        Public strOptionID, strHdrID, strPOTypeID, strPOTypeDescr, strpRowID, strCaptionConfigPrefix, strRemoveStatus, strQry, strItemID, strColorID, strCustID, strVRID, strpRowIDItemHdr As String
        Public strAuditLog, strItemCode, strSampleID, strSalesOrderItemDtlID, strhdPOOrderType, strSizeGroupID, strRemark, strVendorPoWithCustomerFileNo As String
        Public intTotalLicensesUsed, intTotalLicensesBought, IsTabView As Integer
        Public intDtFormat, intMode, intCloseMe As Integer
        Public blnRefresh, blnCommission, blnItemDirty, blnHdrDirty, blnLoadability, blnIsTnAOwner, blnEditPrice, blnModifyCommission, blnCommissionSetting As Boolean
        Public blnShowCommercialInfo, blnShowCompany, blnShowCustomer, blnShowVendor, IsPOApprovalEnabled, IsPaddingFromConfirmDeliveryDate, blnPrePack, blnContainerCapacity, blnVendorPrice, blnAgentCommission, blnOriginalPrice As Boolean
        Public intExShowNoShow As FrontCommon.FormContentShow
        Public intSzCol, intPackCalculation, intLogisticFromItem, intGmax, intPOWithBarcode As Integer
        Public blnLogisticFromItem, blnSoneModification, blnGMaxModification, blnModificationLog, bln_Divine_ItemDistribution, blnAttribute As Boolean
        Public strSzID, strSzID2, strFld, strHangerAttached, StrQtyID As String
        Public strCourierDtl As String = "CourierSection"
        Public blnColorWiseStyle, blnMultiColor, blnCourierDtl As Boolean 'For Use GMaxCutomization By DK(25-JUL-15)
        Public strID_Color1, strID_Color2, strID_Color3, strID_Color4 As String

#Region " Web Form Designer Generated Code  "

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

        Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(POItemEntry))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strHdrID = Trim(Request("POID"))
            strpRowID = IIf(Trim(Request("hdItemHeaderRowID")) = "", Trim(Request("DtlID")), Trim(Request("hdItemHeaderRowID")))
            strItemID = Trim(Request("ItemID"))
            strColorID = Trim(Request("ColorID"))
            strCustID = Trim(Request("CustID"))
            strVRID = Trim(Request("VRID"))
            strSampleID = Trim(Request("SampleID"))
            strSalesOrderItemDtlID = Trim(Request("SalesOrderItemDtlID"))
            strHangerAttached = Request.QueryString("HangerAttached")
            blnModificationLog = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "109") '--------------------Added by Vinay Rai
            hdnModification.Value = IIf(blnModificationLog, 1, 0)
            If Val(Request("hdRefresh")) > 0 Then blnRefresh = True : If Val(Request("hdRefresh")) > 1 Then intCloseMe = 1
            strhdPOOrderType = Trim(Request("hdPOOrderType"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, Trim(strOptionID)) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)
            intPackCalculation = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~48"))
            blnLogisticFromItem = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~71")) > 0
            intPOWithBarcode = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~91"))
            blnContainerCapacity = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~61")) > 0
            blnSoneModification = Val(CommonFxn.GetValidationValue(24)) > 0  'Added By Vinay Rai To Display Design Charge Field 
            blnGMaxModification = CommonFxn.GetValidationValue(97) > 0 'Added By Deepak For GMax Qty Wise Price Hide
            intGmax = CommonFxn.GetValidationValue(97)
            blnCommissionSetting = CommonFxn.GetValidationValue(108) > 0

            'blnGMaxModification = False
            'intGmax = 0

            bln_Divine_ItemDistribution = CommonFxn.GetValidationValue(93) > 0 ' Added by Mohit on 02 Nov. 2015 For Divine
            blnAttribute = CommonFxn.GetValidationValue(101) > 0 ' For FlatWorld on 10 Mar'16
            blnAgentCommission = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~95")) > 0 '========Added By Vinay Rai for Agent Commission==============
            blnVendorPrice = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "061")
            blnOriginalPrice = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "061")
            'Color Wise Style Cutomization For GMAX by DK(25-JUL-15)
            blnColorWiseStyle = CommonFxn.GetOption("900085000") And strOptionID = "301015000"

            ' blnPrePack added by VivekSingh on 24 Apr 2015 for (Montrose Customization)
            blnPrePack = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "060")
            strVendorPoWithCustomerFileNo = Trim(Request("VendorPoWithCustomerFileNo"))
            If Not LoadDataTables() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            'If strOptionID.ToString() = "302015000" Then
            '    If intPOWithBarcode <> 0 Then
            '        If Trim(Request("Mode")).ToString() = "2" Then
            '            If strVendorPoWithCustomerFileNo = 1 Then

            '                If Not LoadDataTablesCustomerPoFileNo() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            '                strpRowID = ""
            '            Else

            '                If Not LoadDataTables() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            '            End If


            '        Else
            '            If Not LoadDataTables() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            '        End If

            '    Else
            '        If Not LoadDataTables() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            '    End If

            'Else

            '    If Not LoadDataTables() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            'End If

            btnSubmit.Attributes.Add("onclick", "return SavePOItemDetails()")

            '' btnCancel.Attributes.Add("onclick", "return CancelPOItem()")
            btnHold.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to HOLD the item " & Chr(34) & FrontObject.removeZeros(Trim(dtItemHdr.Rows(0).Item("ItemNo")), 2) & Chr(34) & " of PO No. " & Chr(34) & Trim(dtHdr.Rows(0).Item("IIPONo")) & Chr(34) & "')")
            btnClose.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to CLOSE the item " & Chr(34) & FrontObject.removeZeros(Trim(dtItemHdr.Rows(0).Item("ItemNo")), 2) & Chr(34) & " of PO No. " & Chr(34) & Trim(dtHdr.Rows(0).Item("IIPONo")) & Chr(34) & "')")
            btnRemove.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to DELETE the item " & Chr(34) & FrontObject.removeZeros(Trim(dtItemHdr.Rows(0).Item("ItemNo")), 2) & Chr(34) & " of PO No. " & Chr(34) & Trim(dtHdr.Rows(0).Item("IIPONo")) & Chr(34) & "')")

            Me.Title = strPOTypeDescr & " - Item Details"
            SetMultipleAgentCommissionWithItem.Visible = False
            ' 'AGENT COMMISSION NOTE

            'If blnAgentCommission Then
            '    'SetMultipleAgentCommissionWithItem.Visible = True
            '    SetMultipleAgentCommissionWithItem.Visible = True
            '    Dim confirmValue As String = Request.Form("confirm_value")
            '    If confirmValue Is Nothing Then
            '        FillAgentCommissionDetails()
            '    End If


            'End If

            'END
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("POITEMENTRY")
            If (CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~56") = 1) Then IsTabView = FrontObject.GetTabConfig("POITEMENTRY ")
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
            Dim d20row, d40row, d40HQrow As DataRow
            ' ============== Load Data =====================================================================
            '-------- Load Header --------------------------------------------
            strQry = " SELECT POHdr.pRowID, POHdr.IIPoNo, POHdr.ReciptDate, POHdr.POType, " & _
                " POHdr.BuyerPONo + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) As BuyerPONo, " & _
                " POHdr.BuyerPODt, POHdr.Status, POHdr.OrderType, " & _
                " ISNULL(POHdr.CustomerID,'') As CustomerID, ISNULL(Cust.DisplayName,'') as Customer, ISNULL(POHdr.DeptID,'') As DeptID, " & _
                " ISNULL(POHdr.ShipTo,'') as ShipToID, ISNULL(aShipTo.DisplayName,'') as ShipToName, " & _
                " ISNULL(POHdr.VendorID,'') As VendorID, ISNULL(Ven.DisplayName,'') as Vendor, ISNULL(VenAdd.TrasportDays, 0) as VendorShipTermDays, " & _
                " ISNULL(POHdr.CompanyID,'') As CompanyID, ISNULL(co.DisplayName,'') as CompanyName, " & _
                " POHdr.MRTeam, ISNULL(POHdr.ShipModeID,'') as ShipModeID, POHdr.PaddingDays, " & _
                " ISNULL(ShipmentTerms,'') as ShipmentTerms, ISNULL(shp.NumVal1, 0) as ShipTermDays, " & _
                " ISNULL(POHdr.CurrencyID,'') As CurrencyID, ISNULL(gdCurr.Abbrv,'') As CurrencyName, " & _
                " ISNULL(POHdr.PurCurrencyID,'') As PurCurrencyID, ISNULL(gdPurCurr.Abbrv,'') As PurCurrencyName, 0 As PurCurrencyDirty, " & _
                " ISNULL(umMR.UserName,'') as MR, ISNULL(Team.TeamDescr,'') as Team, ISNULL(COUM.UserName,'') As TeamCoOrdinator, " & _
                " ISNULL(umQR.UserName,'') as QR, ISNULL(umLR.UserName,'') as LR, ISNULL(umQPA.UserName,'') as QPA, " & _
                " ISNULL(POHdr.QRID, '') as QRID, ISNULL(POHdr.QPAID,'') as QPAID, ISNULL(POHdr.LRID, '') as LRID, " & _
                " ISNULL(POHdr.ContainerID,'') as ContainerID, ISNULL(gdContainer.MainDescr,'') As Container, " & _
                " POHdr.ContainerSr, " & _
                " ISNULL(gdContainer.numVal1,0) As ContainerCBM, ISNULL(gdContainer.numVal2,0) As ContainerWt, " & _
                " ISNULL(POHdr.POCancelReasonID, '') as POCancelReasonID, " & _
                " ISNULL(gdCancelReason.MainDescr, POHdr.POCancelReasonDescr) as POCancelReasonDescr, " & _
                " Isnull(Agent.DisplayName,'') as Agent , "

            strQry &= " " & POFxn.GetUserInPOTeamCount("0,1,5,12") & " As TeamMode, "
            strQry &= " " & POFxn.GetUserInPOTeamCount("0," & Val(CommonFxn.Company.Company.Item("POTnAOwner"))) & " As IsTnAOwner, "


            strQry &= " POHdr.recUser " & _
                " From POHdr " & _
                " Left Join AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
                " Left Join AssoAddress aShipTo On aShipTo.pRowID = POHdr.ShipTo " & _
                " Left Join AssoHeader Ven On Ven.pRowID = POHdr.VendorID " & _
                " Left Join AssoAddress VenAdd ON CONVERT(int,VenAdd.AddrType) = 1 AND VenAdd.AssoID = POHdr.VendorID " & _
                " Left Join AssoHeader Co On Co.pRowID = POHdr.CompanyID " & _
                " Left Join TeamHdr Team On Team.pRowID = POHdr.TeamID " & _
                " Left Join UserMaster COUM On COUM.pUserID= Team.CoUserID " & _
                " Left Join SubTeamHeader umMR on umMR.pRowID = POHdr.MRTeam " & _
                " Left Join SubTeamHeader umQR on umQR.pRowID = POHdr.QRID " & _
                " Left Join SubTeamHeader umLR on umLR.pRowID = POHdr.LRID " & _
                " Left Join SubTeamHeader umQPA on umQPA.pRowID = POHdr.QPAID " & _
                " Left Join GenMst gdCurr on gdCurr.pGenRowID = POHdr.CurrencyID " & _
                " Left Join GenMst gdPurCurr on gdPurCurr.pGenRowID = POHdr.PurCurrencyID " & _
                " Left Join GenMst shp On shp.pGenRowID = POHdr.ShipmentTerms " & _
                " Left Join GenMst gdContainer On gdContainer.pGenRowID = POHdr.ContainerID " & _
                " Left Join AssoHeader Agent on Agent.pRowID=POHdr.AgentID " & _
                " Left Join GenMst gdCancelReason On gdCancelReason.GenID = '345' And gdCancelReason.pGenRowID = POHdr.POCancelReasonID " & _
                " Where POHdr.pRowID = '" & strHdrID & "' "
            strQry &= " And " & POFxn.GetUserInPOTeamCount() & " > 0 "
            '-----------------------------------------------------------------

            '-----------------Load Item Header - Sets ------------------------
            If blnLogisticFromItem Then


                strQry &= "             " & Chr(253) & "            " & _
                    " Select Hdr.pRowID, Hdr.POID, " & _
                    " " & _
                    " Case When Isnull(Hdr.SRID,'')='' Then Isnull(Itm.SRID,'') Else Isnull(Hdr.SRID,'') End  As SRID, Convert(datetime,null) As SRRqstDt, Convert(datetime,null) As SRReqdDt, " & _
                    " Convert(int,0) As SRstatus, Convert(datetime,null) As SRPriceValidity, Convert(money,0) As SRPrice, " & _
                    " Convert(char(10),'') As SRCurrencyID, Convert(varchar(100),'') As SRCurrencyDs, " & _
                    " Convert(char(10),'') As SRPriceTermID, Convert(varchar(100),'') As SRPriceTermDs, " & _
                    " " & _
                    " Hdr.CustomerItemRef, Hdr.CustomerItemRef2, Hdr.CustomerItemDescr, Hdr.VendorItemRef As VendorItemRef,ISNULL(Hdr.ItemNo,'') as POitemhdr_Itemno,ISNULL(Hdr.MaterialNo,'') As MaterialNo ,ISNULL(Hdr.PPKQty,0) AS PPKQty,ISNULL(Hdr.PPKTotal,0) AS PPKTotal,ISNULL(hdr.PPKPrice,0) As PPKPrice,Case When IsnUll(Hdr.BarCodeCaption,'')='' then Isnull(Itm.BarCodeCaption,'') Else IsnUll(Hdr.BarCodeCaption,'') End  As BarCodeCaption,Case When Isnull(Hdr.UPCNo,'')='' Then IsNull(Itm.UPCNo,'') Else Isnull(Hdr.UPCNo,'') End   As UPCNo, " & _
                    " Hdr.Qty, Hdr.QCQty, Hdr.OverPage, Hdr.Price, ISNULL(Hdr.AvgPrice,0) As AvgPrice, Hdr.PurPrice, ISNULL(Hdr.AvgPurPrice,0) As AvgPurPrice, Hdr.LDP, " & _
                    " ISNULL(Hdr.UnitID,'') as UnitID, UnitDs = (Case When rTrim(ISNULL(gdUnit.Abbrv,'')) <> '' Then rTrim(ISNULL(gdUnit.Abbrv,'')) Else rTrim(ISNULL(gdUnit.MainDescr,'')) End), " & _
                    " Hdr.CommissionCustomerPage, Hdr.CommissionVendorPage, IsNull(Hdr.CustomerComAmtType,0) As CustomerComAmtType, IsNull(Hdr.VendorComAmtType,0) As VendorComAmtType," & _
                    " Hdr.DeliveryDt, Hdr.ConfirmDelDt, ISNULL(Hdr.ShipTargetDt,Hdr.ConfirmDelDt) As ShipTargetDt, " & _
                    " ISNULL(Hdr.ItemLevelID,'') as ItemLevelID, " & _
                    " Hdr.ETD, Hdr.ExFactory, Hdr.ExtendedDt, Hdr.ShipDt, " & _
                    " (Select Max(POItemDtl.EndDt) From POItemDtl Where POItemDtl.POItemHdrID = Hdr.pRowID) As MinConfirmDelDt, " & _
                    " (Select Count(*) From POItemHdrDeliveryExtension DlyExtn Where DlyExtn.POItemHdrID = Hdr.pRowID) As NoOfExtension, " & _
                    " Case When IsNull(Hdr.ShipModeID,'')='' Then IsnUll(Itm.ShipModeID,'') Else IsNull(Hdr.ShipModeID,'') End  as ShipModeID, " & _
                    " ISNULL(Hdr.ItemID, '') as ItemID, Hdr.ItemSet, ISNULL(Hdr.ItemSetIDs, '') as ItemSetIDs, " & _
                    " ISNULL(Itm.ItemNo, '') as ItemNo, ISNULL(Itm.ItemDescr, '') as ItemDescr, " & _
                    " Case When IsNull(Hdr.IDescr,'')='' Then IsNull(Itm.IDescr,'') Else IsNull(Hdr.IDescr,'') End  As IDescr,Case When IsNull(Hdr.IDimn,'')='' Then IsNull(Itm.IDimn,'') Else IsNull(Hdr.IDimn,'') End  As IDimn,Case When  IsNull(Hdr.CBM,0)=0 Then Isnull(Itm.LCBM,0) Else IsNull(Hdr.CBM,0) End As CBM, Case When Isnull(Hdr.Weight,0)=0 Then Isnull(Itm.LWeight,0) Else Isnull(Hdr.Weight,0) End As Weight,Case When Isnull(Hdr.ItQtyContainer,0)=0 Then IsNull(Itm.ItQtyContainer,0) Else Isnull(Hdr.ItQtyContainer,0) End As ItQtyContainer, " & _
                    " Case When IsNull(Hdr.IPDescr,'')='' Then IsNull(Itm.IPDescr,'') Else IsNull(Hdr.IPDescr,'') End  As IPDescr,Case When Isnull(Hdr.IPDimn,'')='' Then IsNull(Itm.IPDimn,'') Else Isnull(Hdr.IPDimn,'') End As IPDimn,Case When Isnull(Hdr.IPMargin,'') = '' Then IsNull(Itm.IPMargin,'') Else Isnull(Hdr.IPMargin,'') End  As IPMargin,Case When Isnull(Hdr.IPNo,'')='' Then Isnull(Itm.IPNo,'') else Isnull(Hdr.IPNo,'') End  as IPNo,Case When Isnull(Hdr.IPCBM,0)=0 Then Isnull(Itm.IPCBM,0) Else Isnull(Hdr.IPCBM,0) end  as IPCBM, case When Hdr.IPWt=0 Then isNull(Itm.IPWt,0) else Hdr.IPWt End  As IPWt,Case When Hdr.IPQty=0 then Isnull(Itm.IPQty,0) else Hdr.IPQty End As IPQty, CAse When ISnull(Hdr.InnerBarCode,'')='' Then IsNull(Itm.InnerBarCode,'') Else ISnull(Hdr.InnerBarCode,'') End  As InnerBarCode, Case When Isnull(Hdr.InnerBarCodeValue,'0') = '0' Then Isnull(Itm.InnerBarCodeValue,'0') Else Isnull(Hdr.InnerBarCodeValue,'0') End As InnerBarCodeValue, " & _
                    " CAse When Isnull(Hdr.MPType,'')='' Then IsNull(Itm.MPType,'') Else Isnull(Hdr.MPType,'') End as MPType,Case When Isnull(Hdr.OPDescr,'')='' Then Isnull(Itm.OPDescr,'') Else Isnull(Hdr.OPDescr,'') end  As OPDescr,Case When Isnull(Hdr.OPMargin,'')='' Then Isnull(Itm.OPMargin,'') Else Isnull(Hdr.OPMargin,'') End  As OPMargin,Case When Isnull(Hdr.OPWt,0)=0 Then IsNull(Itm.OPWt,0) Else Isnull(Hdr.OPWt,0) End  As OPWt,Case When Isnull(Hdr.OPCBM,0)=0 Then IsNull(Itm.OPCBM,0) Else Isnull(Hdr.OPCBM,0) End  As OPCBM, Case When IsNull(Hdr.OPQty,0)=0 Then Isnull(Itm.OPQty,0) Else IsNull(Hdr.OPQty,0) End  As OPQty,CAse When Isnull(Hdr.WeightUnit,0)=0 Then IsNull(Itm.LWeightUnit,0) Else Isnull(Hdr.WeightUnit,0) End  As WeightUnit, Case When  IsNUll(Hdr.MstPackBarCode,'')='' Then IsNull(Itm.MstPackBarCode,'') Else IsNUll(Hdr.MstPackBarCode,'') End  As MstPackBarCode,Case When Hdr.MstPackBarCodeValue='0' Then IsNUll(Itm.MstPackBarCodeValue,0) Else Hdr.MstPackBarCodeValue End  As MstPackBarCodeValue, " & _
                    " Case When Isnull(Hdr.PalletDescr,'')='' Then Isnull(Itm.PalletDescr,'') else Isnull(Hdr.PalletDescr,'') End As PalletDescr,Case when Isnull(rTrim(lTrim(Hdr.PalletDimn)),'')='' Then RTrim(Isnull(Itm.PalletDimn,'')) else RTrim(Isnull(Hdr.PalletDimn,'')) End  As PalletDimn ,Case When Isnull(Hdr.PalletCBM,0)=0 Then Isnull(Itm.PalletCBM,0) else Isnull(Hdr.PalletCBM,0) End  As PalletCBM,Case When Hdr.PalletWt=0 Then Isnull(Itm.PalletWt,0) else Isnull(Hdr.PalletWt,0) End As PalletWt,Case When Isnull(Hdr.PalletQty,0)=0 Then Isnull(Itm.PalletQty,0) Else Isnull(Hdr.PalletQty,0) End  As PalletQty, Case When Isnull(Hdr.PalletBarCode,'')='' Then Isnull(Itm.PalletBarCode,'') Else Isnull(Hdr.PalletBarCode,'') End  As PalletBarCode, Case When Isnull(Hdr.PalletBarCodeValue,'0')='0' Then Isnull(Itm.PalletBarCodeValue,'0') Else Isnull(Hdr.PalletBarCodeValue,0) End  As PalletBarCodeValue, " & _
                    " Case When Isnull(Hdr.Min_20Ft,'')='' Then Isnull(Itm.Min_20Ft,'') else Isnull(Hdr.Min_20Ft,'') End As Min_20Ft," & _
                    " Case When Isnull(Hdr.Max_20Ft,'')='' Then Isnull(Itm.Max_20Ft,'') else Isnull(Hdr.Max_20Ft,'') End As Max_20Ft," & _
                    " Case When Isnull(Hdr.Min_40Ft,'')='' Then Isnull(Itm.Min_40Ft,'') else Isnull(Hdr.Min_40Ft,'') End As Min_40Ft," & _
                    " Case When Isnull(Hdr.Max_40Ft,'')='' Then Isnull(Itm.Max_40Ft,'') else Isnull(Hdr.Max_40Ft,'') End As Max_40Ft," & _
                    " Case When Isnull(Hdr.Min_40Ft_HC,'')='' Then Isnull(Itm.Min_40Ft_HC,'') else Isnull(Hdr.Min_40Ft_HC,'') End As Min_40Ft_HC," & _
                    " Case When Isnull(Hdr.Max_40Ft_HC,'')='' Then Isnull(Itm.Max_40Ft_HC,'') else Isnull(Hdr.Max_40Ft_HC,'') End As Max_40Ft_HC," & _
                    " Case When Isnull(Hdr.CbmBlnc_20,'')='' Then Isnull(Itm.CbmBlnc_20,'') else Isnull(Hdr.CbmBlnc_20,'') End As CbmBlnc_20," & _
                    " Case When Isnull(Hdr.CbmBlnc_40,'')='' Then Isnull(Itm.CbmBlnc_40,'') else Isnull(Hdr.CbmBlnc_40,'') End As CbmBlnc_40," & _
                    " ISNULL(Itm.ProdID, '') As ProductID, ISNULL(gdProd.numVal1, 0) As IsSet, " & _
                    " ISNULL(gdProd.numVal2, 0) As IsColor, ISNULL(gdProd.numVal3, 0) As IsSize, " & _
                    " ISNULL(Hdr.ColorID,'') As ColorID, ISNULL(gdHdrColor.MainDescr,'') As ColorDescr, " & _
                    " ISNULL(Hdr.SizeGroupID,ISNULL(Itm.SizeGroupID,'')) As SizeGroupID, ISNULL(Hdr.CustomerStoreID,'') As CustomerStoreID, " & _
                    " ISNULL(gdLoading.MainDescr, '') as PortofLoading,Case When IsNull(Hdr.PortofLoadingID,'') ='' Then Isnull(Itm.PortofLoadingID,'') Else IsNull(Hdr.PortofLoadingID,'') End as PortofLoadingID, " & _
                    " ISNULL(gdLoading.numVal1,0) As VesselSailOutDayOfWeek, ISNULL(gdLoading.numVal2,0) As CutOffDays, " & _
                    " ISNULL(gdDischarge.MainDescr, '') as PortofDischarge, CAse When IsNull(Hdr.PortofDischargeID,'')='' Then Isnull(Itm.PortofDischargeID,'') else IsNull(Hdr.PortofDischargeID,'') End as PortofDischargeID, IsNull(Hdr.Destination,Itm.Destination) As Destination, " & _
                    " " & _
                    " ISNULL(Hdr.POItemCancelReasonID, '') as POItemCancelReasonID, " & _
                    " ISNULL(gdCancelReason.MainDescr, Hdr.POItemCancelReasonDescr) as POItemCancelReasonDescr, " & _
                    " " & _
                    " ItemRepeat = (Case When Hdr.ItemRepeat is not null Then Hdr.ItemRepeat Else dbo.IsSKURepeat(Hdr.pRowID) End), " & _
                    " ISNULL(Hdr.ShippedQty,0) As ShippedQty, " & _
                    " " & _
                    " ISNULL((Select Count(*) From POItemDtl " & _
                    "               Inner Join POTnA on POTnA.POItemDtlRowID = POItemDtl.pRowID And POTnA.ActualDt is null " & _
                    "               Where POItemDtl.POItemHdrID = Hdr.pRowID),0) As TnAIncompleteCount, " & _
                    " " & _
                    " (Select Count(*) from Enclosures e1 Where e1.ContextType = '52' And e1.ContextID = Hdr.pRowID And e1.IsMandatory = 1) As MandatoryEnclCount, " & _
                    " (Select Count(*) from Enclosures e2 Where e2.ContextType = '52' And e2.ContextID = Hdr.pRowID And e2.IsMandatory = 0) As EnclCount, " & _
                    " " & _
                    " ISNULL(Hdr.SOItemDtlID,'') As SOItemDtlID, ISNULL(SOHdr.pRowID,'') As SOID," & _
                    " ISNULL(SOHdr.BuyerPONo,'') + (CASE ISNULL(SOHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(SOHdr.RevisionNumber,'') END) As SOBuyerPONo, " & _
                    " 1 As SORef, SOHdr.ReciptDate As SOReciptDate, SOHdr.BuyerPODt As SOBuyerPODt, " & _
                    " ISNULL(SOItemHdr.pRowID,'') As SOItemHdrID, ISNULL(SOItemHdr.ExtendedDt, ISNULL(SOItemHdr.DeliveryDt, SOItemHdr.ConfirmDelDt)) As SODeliveryDate, " & _
                    " " & _
                    " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Hdr.recAddDt) recAddDt, " & _
                    " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Hdr.recDt) recDt, " & _
                    " Hdr.InDCDate As InDCDate, Hdr.InStoreDate As InStoreDate, " & _
                    " ISNULL(um.UserName,'') As recUserName, " & _
                    " Hdr.Remarks, Hdr.HotStatus, Hdr.Status, 0 as recDirty, 0 as RemoveFlag, " & _
                    " ISNULL(Itm.ItemBriefDescr,'') As ItemBriefDescr, ISNULL(genTheme.MainDescr,'') As ThemeDescr,Isnull(Hdr.DesignCharge,0) as DesignCharge,Isnull(Hdr.DesignAmtType,0) as DesignAmtType, " & _
                    " Isnull(Hdr.DesignChargeVen,0) as DesignChargeVen,Isnull(Hdr.DesignAmtTypeVen,0) as DesignAmtTypeVen,isnull(hdr.HangerAttached,0) As HangerAttached, " & _
                    " isnull(hdr.BillToDc,0) As BillToDc,isnull(hdr.Miscellaneous,0) As Miscellaneous, Isnull(Hdr.CommissionAgentPage,0) as CommissionAgentPage, " & _
                    " Isnull(Hdr.CR_AirWayNo,'') As CR_AirWayNo,Hdr.CR_DispatchDt,Hdr.CR_ReceivedDt,Isnull(Hdr.CR_From,'') As CR_From,Isnull(Hdr.CR_To,'') As CR_To,Isnull(Hdr.CR_Desc,'') As CR_Desc, " & _
                    " isnull(Hdr.ItemDistribution,'0') ItemDistribution,isnull(Hdr.ItemDistributionValue,'100')ItemDistributionValue,isnull(Hdr.ItemQuality,'') ItemQuality, " & _
                    " ISNULL(genShipMode.MainDescr,'') As ShipMode, ISNULL(Hdr.Attribute,'') As Attribute, ISNULL(Hdr.AgentCommType,0) As AgentCommType, Hdr.CommSettingType, " & _
                    " ISNULL(Hdr.DCPage,0) As DCPage, ISNULL(Hdr.PMPage,0) As PMPage, Hdr.OriginalPrice " & _
                    " From POItemHdr Hdr " & _
                    " Left Join ItemMst Itm On Itm.pRowID = Hdr.ItemID " & _
                    " Left Join GenMst gdProd On gdProd.pGenRowID = Itm.ProdID " & _
                    " Left Join GenMst gdCancelReason On gdCancelReason.GenID = '345' And gdCancelReason.pGenRowID = Hdr.POItemCancelReasonID " & _
                    " Left Join UserMaster um On um.pUserID = Hdr.recUser " & _
                    " Left Join GenMst gdUnit On gdUnit.pGenRowID = Hdr.UnitID " & _
                    " Left Join GenMst gdLoading On gdLoading.pGenRowID = Case When IsNull(Hdr.PortofLoadingID,'') ='' Then Isnull(Itm.PortofLoadingID,'') Else IsNull(Hdr.PortofLoadingID,'') End  " & _
                    " Left Join GenMst gdDischarge On gdDischarge.pGenRowID =CAse When IsNull(Hdr.PortofDischargeID,'')='' Then Isnull(Itm.PortofDischargeID,'') else IsNull(Hdr.PortofDischargeID,'') End  " & _
                    " Left join GenMst gdHdrColor On gdHdrColor.pGenRowID = Hdr.ColorID And gdHdrColor.GenID = '010' " & _
                    " Left Join POItemDtl SOItemDtl On SOItemDtl.pRowID = Hdr.SOItemDtlID " & _
                    " Left Join POItemHdr SOItemHdr On SOItemHdr.pRowID = SOItemDtl.POItemHdrID " & _
                    " Left Join POHdr SOHdr On SOHdr.pRowID = SOItemHdr.POID " & _
                    " Left join GenMst genTheme On genTheme.pGenRowID = Itm.ThemeID And genTheme.GenID = '007' " & _
                    " Left join GenMst genShipMode On genShipMode.pGenRowID = Case When IsNull(Hdr.ShipModeID,'')='' Then IsnUll(Itm.ShipModeID,'') Else IsNull(Hdr.ShipModeID,'') End And genShipMode.GenID = '175' " & _
                    " Where Hdr.pRowID = '" & strpRowID & "' " & _
                    " Order By Hdr.pRowID "
                '-----------------------------------------------------------------
            Else
                '-----------------Load Item Header - Sets ------------------------
                strQry &= "             " & Chr(253) & "            " & _
                    " Select Hdr.pRowID, Hdr.POID, " & _
                    " " & _
                    " ISNULL(Hdr.SRID,'') As SRID, Convert(datetime,null) As SRRqstDt, Convert(datetime,null) As SRReqdDt, " & _
                    " Convert(int,0) As SRstatus, Convert(datetime,null) As SRPriceValidity, Convert(money,0) As SRPrice, " & _
                    " Convert(char(10),'') As SRCurrencyID, Convert(varchar(100),'') As SRCurrencyDs, " & _
                    " Convert(char(10),'') As SRPriceTermID, Convert(varchar(100),'') As SRPriceTermDs, " & _
                    " " & _
                    " Hdr.CustomerItemRef, Hdr.CustomerItemRef2, Hdr.CustomerItemDescr, Hdr.VendorItemRef As VendorItemRef,ISNULL(Hdr.ItemNo,'') as POitemhdr_Itemno, ISNULL( Hdr.MaterialNo,'') As MaterialNo,ISNULL(Hdr.PPKQty,0) As PPKQty,ISNULL(Hdr.PPKTotal,0) As PPKTotal,ISNULL(hdr.PPKPrice,0) As PPKPrice,Hdr.BarCodeCaption,Hdr.UPCNo, " & _
                    " Hdr.Qty, Hdr.QCQty, Hdr.OverPage, Hdr.Price, ISNULL(Hdr.AvgPrice,0) As AvgPrice, Hdr.PurPrice, ISNULL(Hdr.AvgPurPrice,0) As AvgPurPrice, Hdr.LDP, " & _
                    " ISNULL(Hdr.UnitID,'') as UnitID, UnitDs = (Case When rTrim(ISNULL(gdUnit.Abbrv,'')) <> '' Then rTrim(ISNULL(gdUnit.Abbrv,'')) Else rTrim(ISNULL(gdUnit.MainDescr,'')) End), " & _
                    " Hdr.CommissionCustomerPage, Hdr.CommissionVendorPage, IsNull(Hdr.CustomerComAmtType,0) As CustomerComAmtType, IsNull(Hdr.VendorComAmtType,0) As VendorComAmtType, " & _
                    " Hdr.DeliveryDt, Hdr.ConfirmDelDt, ISNULL(Hdr.ShipTargetDt,Hdr.ConfirmDelDt) As ShipTargetDt, " & _
                    " Hdr.ETD, Hdr.ExFactory, Hdr.ExtendedDt, Hdr.ShipDt, " & _
                    " ISNULL(Hdr.ItemLevelID,'') as ItemLevelID, " & _
                    " (Select Max(POItemDtl.EndDt) From POItemDtl Where POItemDtl.POItemHdrID = Hdr.pRowID) As MinConfirmDelDt, " & _
                    " (Select Count(*) From POItemHdrDeliveryExtension DlyExtn Where DlyExtn.POItemHdrID = Hdr.pRowID) As NoOfExtension, " & _
                    " ISNULL(Hdr.ShipModeID,'') as ShipModeID, " & _
                    " ISNULL(Hdr.ItemID, '') as ItemID, Hdr.ItemSet, ISNULL(Hdr.ItemSetIDs, '') as ItemSetIDs, " & _
                    " ISNULL(Itm.ItemNo, '') as ItemNo, ISNULL(Itm.ItemDescr, '') as ItemDescr, " & _
                    " Hdr.IDescr, Hdr.IDimn, Hdr.CBM, Hdr.Weight, Hdr.ItQtyContainer, " & _
                    " Hdr.IPDescr, Hdr.IPDimn, Hdr.IPMargin, Hdr.IPNo, Hdr.IPCBM, Hdr.IPWt, Hdr.IPQty, Hdr.InnerBarCode, Hdr.InnerBarCodeValue, " & _
                    " ISNULL(Hdr.MPType,'') as MPType, Hdr.OPDescr, Hdr.OPMargin, Hdr.OPWt, Hdr.OPCBM, Hdr.OPQty, Hdr.WeightUnit, Hdr.MstPackBarCode, Hdr.MstPackBarCodeValue, " & _
                    " Hdr.PalletDescr, Hdr.PalletDimn, Hdr.PalletCBM, Hdr.PalletWt, Hdr.PalletQty, Hdr.PalletBarCode, Hdr.PalletBarCodeValue, " & _
                    " Isnull(Hdr.Min_20Ft,0) as Min_20Ft,isnull(Hdr.Max_20Ft,0)as Max_20Ft,isnull(Hdr.Min_40Ft,0) as Min_40Ft," & _
                    " isnull(Hdr.Max_40Ft,0) as Max_40Ft,isnull(Hdr.Min_40Ft_HC,0) as Min_40Ft_HC,isnull(Hdr.Max_40Ft_HC,0) as Max_40Ft_HC, " & _
                    " isnull(Hdr.CbmBlnc_20,0) as CbmBlnc_20, isnull(Hdr.CbmBlnc_40,0) as CbmBlnc_40, " & _
                    " ISNULL(Itm.ProdID, '') As ProductID, ISNULL(gdProd.numVal1, 0) As IsSet, " & _
                    " ISNULL(gdProd.numVal2, 0) As IsColor, ISNULL(gdProd.numVal3, 0) As IsSize, " & _
                    " ISNULL(Hdr.ColorID,'') As ColorID, ISNULL(gdHdrColor.MainDescr,'') As ColorDescr, " & _
                    " ISNULL(Hdr.SizeGroupID,ISNULL(Itm.SizeGroupID,'')) As SizeGroupID, ISNULL(Hdr.CustomerStoreID,'') As CustomerStoreID, " & _
                    " ISNULL(gdLoading.MainDescr, '') as PortofLoading, ISNULL(Hdr.PortofLoadingID, '') as PortofLoadingID, " & _
                    " ISNULL(gdLoading.numVal1,0) As VesselSailOutDayOfWeek, ISNULL(gdLoading.numVal2,0) As CutOffDays, " & _
                    " ISNULL(gdDischarge.MainDescr, '') as PortofDischarge, ISNULL(Hdr.PortofDischargeID, '') as PortofDischargeID, Hdr.Destination, " & _
                    " " & _
                    " ISNULL(Hdr.POItemCancelReasonID, '') as POItemCancelReasonID, " & _
                    " ISNULL(gdCancelReason.MainDescr, Hdr.POItemCancelReasonDescr) as POItemCancelReasonDescr, " & _
                    " " & _
                    " ItemRepeat = (Case When Hdr.ItemRepeat is not null Then Hdr.ItemRepeat Else dbo.IsSKURepeat(Hdr.pRowID) End), " & _
                    " ISNULL(Hdr.ShippedQty,0) As ShippedQty, " & _
                    " " & _
                    " ISNULL((Select Count(*) From POItemDtl " & _
                    "               Inner Join POTnA on POTnA.POItemDtlRowID = POItemDtl.pRowID And POTnA.ActualDt is null " & _
                    "               Where POItemDtl.POItemHdrID = Hdr.pRowID),0) As TnAIncompleteCount, " & _
                    " " & _
                    " (Select Count(*) from Enclosures e1 Where e1.ContextType = '52' And e1.ContextID = Hdr.pRowID And e1.IsMandatory = 1) As MandatoryEnclCount, " & _
                    " (Select Count(*) from Enclosures e2 Where e2.ContextType = '52' And e2.ContextID = Hdr.pRowID And e2.IsMandatory = 0) As EnclCount, " & _
                    " " & _
                    " ISNULL(Hdr.SOItemDtlID,'') As SOItemDtlID, ISNULL(SOHdr.pRowID,'') As SOID," & _
                    " ISNULL(SOHdr.BuyerPONo,'') + (CASE ISNULL(SOHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(SOHdr.RevisionNumber,'') END) As SOBuyerPONo, " & _
                    " 1 As SORef, SOHdr.ReciptDate As SOReciptDate, SOHdr.BuyerPODt As SOBuyerPODt, " & _
                    " ISNULL(SOItemHdr.pRowID,'') As SOItemHdrID, ISNULL(SOItemHdr.ExtendedDt, ISNULL(SOItemHdr.DeliveryDt, SOItemHdr.ConfirmDelDt)) As SODeliveryDate, " & _
                    " " & _
                    " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Hdr.recAddDt) recAddDt, " & _
                    " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Hdr.recDt) recDt, " & _
                    " Hdr.InDCDate As InDCDate, Hdr.InStoreDate As InStoreDate, " & _
                    " ISNULL(um.UserName,'') As recUserName, " & _
                    " Hdr.Remarks, Hdr.HotStatus, Hdr.Status, 0 as recDirty, 0 as RemoveFlag, " & _
                    " ISNULL(Itm.ItemBriefDescr,'') As ItemBriefDescr, ISNULL(genTheme.MainDescr,'') As ThemeDescr,Isnull(Hdr.DesignCharge,0) as DesignCharge,Isnull(Hdr.DesignAmtType,0) as DesignAmtType, " & _
                    " Isnull(Hdr.DesignChargeVen,0) as DesignChargeVen,Isnull(Hdr.DesignAmtTypeVen,0) as DesignAmtTypeVen,isnull(hdr.HangerAttached,0) As HangerAttached, " & _
                    " isnull(hdr.BillToDc,0) As BillToDc,isnull(hdr.Miscellaneous,0) As Miscellaneous, Isnull(Hdr.CommissionAgentPage,0) as CommissionAgentPage," & _
                    " Isnull(Hdr.CR_AirWayNo,'') As CR_AirWayNo,Hdr.CR_DispatchDt,Hdr.CR_ReceivedDt,Isnull(Hdr.CR_From,'') As CR_From,Isnull(Hdr.CR_To,'') As CR_To,Isnull(Hdr.CR_Desc,'') As CR_Desc ," & _
                    " isnull(Hdr.ItemDistribution,'0') ItemDistribution,isnull(Hdr.ItemDistributionValue,'100')ItemDistributionValue,isnull(Hdr.ItemQuality,'') ItemQuality, " & _
                    " ISNULL(genShipMode.MainDescr,'') As ShipMode, ISNULL(Hdr.Attribute,'') As Attribute, ISNULL(Hdr.AgentCommType,0) As AgentCommType, Hdr.CommSettingType, " & _
                    " ISNULL(Hdr.DCPage,0) As DCPage, ISNULL(Hdr.PMPage,0) As PMPage,Hdr.OriginalPrice " & _
                    " From POItemHdr Hdr " & _
                    " Left Join ItemMst Itm On Itm.pRowID = Hdr.ItemID " & _
                    " Left Join GenMst gdProd On gdProd.pGenRowID = Itm.ProdID " & _
                    " Left Join GenMst gdCancelReason On gdCancelReason.GenID = '345' And gdCancelReason.pGenRowID = Hdr.POItemCancelReasonID " & _
                    " Left Join UserMaster um On um.pUserID = Hdr.recUser " & _
                    " Left Join GenMst gdUnit On gdUnit.pGenRowID = Hdr.UnitID " & _
                    " Left Join GenMst gdLoading On gdLoading.pGenRowID = Hdr.PortofLoadingID " & _
                    " Left Join GenMst gdDischarge On gdDischarge.pGenRowID = Hdr.PortofDischargeID " & _
                    " Left join GenMst gdHdrColor On gdHdrColor.pGenRowID = Hdr.ColorID And gdHdrColor.GenID = '010' " & _
                    " Left Join POItemDtl SOItemDtl On SOItemDtl.pRowID = Hdr.SOItemDtlID " & _
                    " Left Join POItemHdr SOItemHdr On SOItemHdr.pRowID = SOItemDtl.POItemHdrID " & _
                    " Left Join POHdr SOHdr On SOHdr.pRowID = SOItemHdr.POID " & _
                    " Left join GenMst genTheme On genTheme.pGenRowID = Itm.ThemeID And genTheme.GenID = '007' " & _
                    " Left join GenMst genShipMode On genShipMode.pGenRowID = Case When IsNull(Hdr.ShipModeID,'')='' Then IsnUll(Itm.ShipModeID,'') Else IsNull(Hdr.ShipModeID,'') End And genShipMode.GenID = '175' " & _
                    " Where Hdr.pRowID = '" & strpRowID & "' " & _
                    " Order By Hdr.pRowID "
                '-----------------------------------------------------------------
            End If
            '-------- Load Item Details --------------------------------------
            strQry &= "             " & Chr(253) & "                " & _
                " Select Dtl.pRowID, Dtl.QtySet as QtySet, Dtl.ItemPrice, Dtl.OrderQty, " & _
                " ISNULL(Dtl.ItemID,'') As ItemID, ISNULL(Itm.ItemNo,'') As ItemNo, ISNULL(Itm.ItemDescr,'') As ItemDescr, " & _
                " ISNULL(Itm.TnAID,ISNULL(cust.WorkFlowID,ISNULL(gdProduct.ChrVal2,''))) as TnAID, " & _
                " ISNULL(Itm.ImageName,'') As ItemImageName, " & _
                " ISNULL(Itm.ProdID, '') As ProductID, ISNULL(gdProduct.NumVal2, 0) As IsColor, ISNULL(gdProduct.NumVal3, 0) As IsSize, " & _
                " ISNULL(Dtl.ColorID,'') As ColorID, ISNULL(hdDtlColor.MainDescr,'') As ColorDescr, " & _
                " ISNULL(gdSz.chrVal3,'') as DefaultSizeID, " & _
                " ISNULL(dbo.GetPOTnAMessage(Dtl.pRowID, 0),'') As POTnAMessage,ISNULL(dbo.GetPOMRPMessage(Dtl.pRowID),'') As POMRPMessage, " & _
                " Dtl.QCQty, Dtl.StartDt, Dtl.EndDt, 0 as recDirty ,isnull(hdr.hangerattached,0) As hangerattached" & _
                " From POItemDtl Dtl " & _
                " Inner Join POItemHdr Hdr On Hdr.pRowID = Dtl.POItemHdrID " & _
                " Inner Join POHdr PO On PO.pRowID = Hdr.POID " & _
                "       Inner Join AssoHeader cust on cust.pRowID = PO.CustomerID " & _
                " Inner Join ItemMst Itm On Itm.pRowID = Dtl.ItemID " & _
                " Inner Join gdProduct gdProduct On gdProduct.pGenRowID = Itm.ProdID " & _
                " Left join GenMst hdDtlColor On hdDtlColor.pGenRowID = Dtl.ColorID And hdDtlColor.GenID = '010' " & _
                " Left join GenMst gdSz On gdSz.pGenRowID = ISNULL(Hdr.SizeGroupID,Itm.SizeGroupID) And gdSz.GenID='025' " & _
                " Where Dtl.POItemHdrID = '" & strpRowID & "' "
            '------------------------------------------------------------------

            '-------- Load Item Header Size Details --------------------------
            If intPOWithBarcode <> 0 Then
                strQry &= "             " & Chr(253) & "                " & _
               " Select Dtl.pRowID, ISNULL(Dtl.SizeID,0) As SizeID, " & _
               " Dtl.OrderQty, ISNULL(Dtl.Price,0) As Price, ISNULL(Dtl.PurPrice,0) As PurPrice, Dtl.ShippedQty,ISNULL(Dtl.EANNo,'') EANNo ,ISNULL(Dtl.ItemCode,'') ItemCode, 0 as recDirty,Isnull(DstFactor,0) as DstFactor, ISNULL(Dtl.OriginalPrice,0) As OriginalPrice " & _
               " From POItemHdrSizeDtl Dtl "
            Else
                strQry &= "             " & Chr(253) & "                " & _
                " Select Dtl.pRowID, ISNULL(Dtl.SizeID,0) As SizeID, " & _
               " Dtl.OrderQty, ISNULL(Dtl.Price,0) As Price, ISNULL(Dtl.PurPrice,0) As PurPrice, Dtl.ShippedQty, 0 as recDirty,Isnull(DstFactor,0) as DstFactor, ISNULL(Dtl.OriginalPrice,0) As OriginalPrice " & _
               " From POItemHdrSizeDtl Dtl "
            End If
           
            If strSalesOrderItemDtlID <> "" And strpRowID = "" Then
                Dim arrSalesOrderItemDtlID() As String
                arrSalesOrderItemDtlID = strSalesOrderItemDtlID.Split("~")
                If arrSalesOrderItemDtlID.Length < 2 Then ReDim Preserve arrSalesOrderItemDtlID(1)
                strQry &= " Where Dtl.POItemHdrID = '" & Trim(arrSalesOrderItemDtlID(0)) & "' "
            Else
                strQry &= " Where Dtl.POItemHdrID = '" & strpRowID & "' "
            End If



            '-------- Load Item Detail Size Matrix ----------------------------
            strQry &= "             " & Chr(253) & "                " & _
                " Select POItemDtlID, ISNULL(SetSizeID,'') As SetSizeID, ItemSizeID " & _
                " From POItemDtlSizeDtl " & _
                " Where POItemHdrID = '" & strpRowID & "' "
            '------------------------------------------------------------------

            '-------- Load Item Header Ship To Details ------------------------
            strQry &= "             " & Chr(253) & "                " & _
                " Select Dtl.pRowID," & IIf(blnColorWiseStyle, "ISNULL(Dtl.ColorID,0)", "ISNULL(Dtl.ShipToID,0)") & " As ShipToID, Dtl.OrderQty, Dtl.ShippedQty, 0 as recDirty,Isnull(Dtl.ComponentType,0) As ComponentType,Isnull(Dtl.ColorID,'') As ColorID " & _
                " From POItemHdrShipToDtl Dtl " & _
                " Where Dtl.POItemHdrID = '" & strpRowID & "' "
            '------------------------------------------------------------------

            '-------- Load Item Header Ship To & Size Details -----------------
            strQry &= "             " & Chr(253) & "                " & _
                " Select Dtl.pRowID, " & IIf(blnColorWiseStyle, "ISNULL(Dtl.ColorID,0)", "ISNULL(Dtl.ShipToID,0)") & " As ShipToID, ISNULL(Dtl.SizeID,0) As SizeID, Dtl.OrderQty, Dtl.ShippedQty, 0 as recDirty,Isnull(Dtl.ComponentType,0) As ComponentType,Isnull(Dtl.ColorID,'') As ColorID " & _
                " From POItemHdrShipToSizeDtl Dtl " & _
                " Where Dtl.POItemHdrID = '" & strpRowID & "' "

            '============================================================================================
            strQry &= "          " & Chr(253) & "            " & _
              "  Select Isnull(numval1,0) CBM20 from genmst Where GenID= '325' and numVal4=20 "


            ' -- Load 40FT CBM -------------------------------------------
            strQry &= "          " & Chr(253) & "            " & _
               " Select Isnull(numval1,0) CBM40 from genmst Where GenID= '325' and numVal4=40 "

            ' -- Load 40 HQ CBM -------------------------------------------
            strQry &= "          " & Chr(253) & "            " & _
               " Select Isnull(numval1,0) CBM40HQ from genmst Where GenID= '325' and numVal4=42 "
            '------------------------------------------------------------------
            '------------------------------------------------------------------

            DataSet = CommonFxn.GetData(strQry)
            dtHdr = DataSet.Tables(0)
            dtItemHdr = DataSet.Tables(1)
            dtItemDtl = DataSet.Tables(2)
            dtItemSizes = DataSet.Tables(3)
            dtItemSizeMatrix = DataSet.Tables(4)
            dtShipToQty = DataSet.Tables(5)
            dtShipToSzQty = DataSet.Tables(6)
            dtCmb20 = DataSet.Tables(7)
            dtCmb40 = DataSet.Tables(8)
            dtCmb40HQ = DataSet.Tables(9)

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
            If dtHdr.Rows.Count < 1 Then Return False
            ' ==============================================================================================

            '----- Parse PO Type ----------------------------------------------
            strPOTypeID = dtHdr.Rows(0).Item("POType")
            strPOTypeDescr = POFxn.GetPOTypeDescr("", strPOTypeID)
            blnShowCompany = Val(strPOTypeID) > 10
            blnShowCustomer = Val(strPOTypeID) < 50
            blnShowVendor = Val(strPOTypeID) < 10 Or Val(strPOTypeID) > 40
            strCaptionConfigPrefix = "76~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~"
            IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~08")) > 0
            IsPaddingFromConfirmDeliveryDate = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~16")) > 0
            '------------------------------------------------------------------

            ' -- Verify TnA Owner -------------------------------------------------------------
            blnIsTnAOwner = dtHdr.Rows(0).Item("IsTnAOwner") > 0 And Val(dtHdr.Rows(0).Item("Status")) = IIf(IsPOApprovalEnabled, 70, 0)
            If blnIsTnAOwner And Not IsNothing(dtItemHdr) And dtItemHdr.Rows.Count > 0 Then
                blnIsTnAOwner = dtItemHdr.Rows(0).Item("Status") = 0
            End If
            ' ---------------------------------------------------------------------------------

            dtModLog = POFxn.CreateModLog
            blnLoadability = Val(dtHdr.Rows(0).Item("ContainerSr")) > 0

            If dtItemHdr.Rows.Count < 1 Then
                intMode = 1
                LoadItemDefaults()
            Else
                intMode = 0
                '----- Audit Log --------------------------------------------------
                strAuditLog = "Created on " & Format(dtItemHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
                If dtItemHdr.Rows(0).Item("recAddDt") < dtItemHdr.Rows(0).Item("recDt") Then
                    strAuditLog &= ", last modified on " & Format(dtItemHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                End If
                strAuditLog &= " by " & Trim(dtItemHdr.Rows(0).Item("recUserName"))
                '------------------------------------------------------------------
            End If

            '----- Check Mode -------------------------------------------------
            CheckMode()
            '------------------------------------------------------------------

            '----- Load Size Grid ---------------------------------------------
            dtCustomerStore = FrontObject.FillAssociateAddress("01", Trim(dtHdr.Rows(0).Item("CustomerID")), "AddrType = 22", "[None]", "DisplayName + (CASE WHEN ISNULL(chrVal1,'') <> '' THEN ' (' + ISNULL(chrVal1,'') + ')' ELSE '' END)")
            '------------------------------------------------------------------

            '----- Load Size Grid ---------------------------------------------
            strQry = " Select pRowID As SizeID, SizeGroupDescr As SizeDescr " & _
                " From GenSizeGroupMst " & _
                " Where GenRowID = '" & Trim(dtItemHdr.Rows(0).Item("SizeGroupID")) & "' " & _
                " Order by SeqNo "
            '------------------------------------------------------------------

            ' -------- Get OS Size for the Set --------------------------------
            strQry &= "         " & Chr(253) & "            " & _
                " Select '' As SizeID, 'Size' As SizeDescr "
            '------------------------------------------------------------------

            '-------- Load Ship To Addresses ----------------------------------
            'Color Wise Style Cutomization For GMAX by DK(24-JUL-15)
            If blnColorWiseStyle Then
                blnMultiColor = dtShipToSzQty.Rows.Count > 0 Or dtShipToQty.Rows.Count > 0
                strQry &= "         " & Chr(253) & "            " & _
                  " Select Dtl.ColorID As ShipToID, ShipToName  = Isnull(GCLR.MainDescr,''),0 As SeqNo " & _
                  " From POItemHdrShipToDtl Dtl " & _
                  " Inner Join GenMst GCLR on GCLR.pGenRowID = Dtl.ColorID " & _
                  " Where Dtl.POItemHdrID = '" & strpRowID & "' " & _
                  " Group by Dtl.ColorID,Isnull(GCLR.MainDescr,'') "
                If intMode > 0 Then
                    Dim sColorString(), scolorIDdt As String
                    sColorString = Split(strColorID, ",") : scolorIDdt = ""
                    If sColorString.Length > 0 Then
                        For C = 0 To sColorString.Length - 1
                            scolorIDdt &= IIf(scolorIDdt <> "", ",", "") & "'" & sColorString(C) & "'"
                            If C > 0 Then blnMultiColor = True
                        Next
                    End If
                    strQry &= " UNION " & _
                        " Select GCLR.pGenRowID as ShipToID,ShipToName=Isnull(GCLR.MainDescr,''),0 As SeqNo From GenMst GCLR " & _
                        " Where GCLR.GENID='010' "

                    If scolorIDdt <> "" Then strQry &= "And GCLR.pGenRowID in ( " & scolorIDdt & " )"

                    strQry &= " And GCLR.pGenRowID Not In   " & _
                     "  (Select Dtl.ColorID From POItemHdrShipToDtl Dtl " & _
                     "  Where Dtl.ShipToID = GCLR.pGenRowID And Dtl.POItemHdrID = '" & strpRowID & "') "
                End If

            Else
                strQry &= "         " & Chr(253) & "            " & _
                    " Select Dtl.ShipToID, ShipToName  = (Case When aShipTo.chrVal1 <> '' Then aShipTo.chrVal1 Else aShipTo.DisplayName End), aShipTo.ShipToSeq As SeqNo " & _
                    " From POItemHdrShipToDtl Dtl " & _
                    " Inner Join AssoAddress aShipTo on aShipTo.pRowID = Dtl.ShipToID " & _
                    " Where Dtl.POItemHdrID = '" & strpRowID & "' " & _
                    " Group by Dtl.ShipToID, (Case When aShipTo.chrVal1 <> '' Then aShipTo.chrVal1 Else aShipTo.DisplayName End), aShipTo.ShipToSeq "
                If intMode > 0 Then
                    strQry &= " UNION Select aShipTo.pRowID as ShipToID, ShipToName  = (Case When aShipTo.chrVal1 <> '' Then aShipTo.chrVal1 Else aShipTo.DisplayName End), aShipTo.ShipToSeq As SeqNo " & _
                        " From AssoAddress aShipTo " & _
                        " Where aShipTo.AssoID = '" & Trim(dtHdr.Rows(0).Item("CustomerID")) & "' " & _
                        "       And aShipTo.AddrType < 30 And aShipTo.DefaultShipTo > 0 " & _
                        "       And aShipTo.pRowID not in " & _
                        "                   (Select Dtl.ShipToID From POItemHdrShipToDtl Dtl " & _
                        "                           Where Dtl.ShipToID = aShipTo.pRowID And Dtl.POItemHdrID = '" & strpRowID & "') "
                End If
                strQry &= " Order by SeqNo, ShipToName "
            End If
            '------------------------------------------------------------------

            DataSet = CommonFxn.GetData(strQry)
            If DataSet.Tables(0).Rows.Count > 0 Then
                dtSetSizes = DataSet.Tables(0)
            Else
                dtSetSizes = DataSet.Tables(1)
            End If
            dtShipTo = DataSet.Tables(2)
            '' ==============================================================================================

            LoadSRDetails()
            LoadProductSpecification()
            LoadInspectionInstructions()

            'Item Level Added by amit on 08-Dec-2015
            If Not IsPostBack Then
                FrontObject.FillGenDef(cboItemLevel, "592", "", "", "[Not Selected]", "pGenRowID")
                FrontObject.FindDropDown(cboItemLevel, dtItemHdr.Rows(0).Item("ItemLevelID"))
            End If

            Return True
        End Function

        Private Function LoadDataTablesCustomerPoFileNo() As Boolean
            Dim d20row, d40row, d40HQrow As DataRow
            ' ============== Load Data =====================================================================


            '-------- Load Header --------------------------------------------
            strQry = " SELECT POHdr.pRowID, POHdr.IIPoNo, POHdr.ReciptDate, POHdr.POType, " & _
                " POHdr.BuyerPONo + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) As BuyerPONo, " & _
                " POHdr.BuyerPODt, POHdr.Status, POHdr.OrderType, " & _
                " ISNULL(POHdr.CustomerID,'') As CustomerID, ISNULL(Cust.DisplayName,'') as Customer, ISNULL(POHdr.DeptID,'') As DeptID, " & _
                " ISNULL(POHdr.ShipTo,'') as ShipToID, ISNULL(aShipTo.DisplayName,'') as ShipToName, " & _
                " ISNULL(POHdr.VendorID,'') As VendorID, ISNULL(Ven.DisplayName,'') as Vendor, ISNULL(VenAdd.TrasportDays, 0) as VendorShipTermDays, " & _
                " ISNULL(POHdr.CompanyID,'') As CompanyID, ISNULL(co.DisplayName,'') as CompanyName, " & _
                " POHdr.MRTeam, ISNULL(POHdr.ShipModeID,'') as ShipModeID, POHdr.PaddingDays, " & _
                " ISNULL(ShipmentTerms,'') as ShipmentTerms, ISNULL(shp.NumVal1, 0) as ShipTermDays, " & _
                " ISNULL(POHdr.CurrencyID,'') As CurrencyID, ISNULL(gdCurr.Abbrv,'') As CurrencyName, " & _
                " ISNULL(POHdr.PurCurrencyID,'') As PurCurrencyID, ISNULL(gdPurCurr.Abbrv,'') As PurCurrencyName, 0 As PurCurrencyDirty, " & _
                " ISNULL(umMR.UserName,'') as MR, ISNULL(Team.TeamDescr,'') as Team, ISNULL(COUM.UserName,'') As TeamCoOrdinator, " & _
                " ISNULL(umQR.UserName,'') as QR, ISNULL(umLR.UserName,'') as LR, ISNULL(umQPA.UserName,'') as QPA, " & _
                " ISNULL(POHdr.QRID, '') as QRID, ISNULL(POHdr.QPAID,'') as QPAID, ISNULL(POHdr.LRID, '') as LRID, " & _
                " ISNULL(POHdr.ContainerID,'') as ContainerID, ISNULL(gdContainer.MainDescr,'') As Container, " & _
                " POHdr.ContainerSr, " & _
                " ISNULL(gdContainer.numVal1,0) As ContainerCBM, ISNULL(gdContainer.numVal2,0) As ContainerWt, " & _
                " ISNULL(POHdr.POCancelReasonID, '') as POCancelReasonID, " & _
                " ISNULL(gdCancelReason.MainDescr, POHdr.POCancelReasonDescr) as POCancelReasonDescr, " & _
                " Isnull(Agent.DisplayName,'') as Agent , "

            strQry &= " " & POFxn.GetUserInPOTeamCount("0,1,5,12") & " As TeamMode, "
            strQry &= " " & POFxn.GetUserInPOTeamCount("0," & Val(CommonFxn.Company.Company.Item("POTnAOwner"))) & " As IsTnAOwner, "


            strQry &= " POHdr.recUser " & _
                " From POHdr " & _
                " Left Join AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
                " Left Join AssoAddress aShipTo On aShipTo.pRowID = POHdr.ShipTo " & _
                " Left Join AssoHeader Ven On Ven.pRowID = POHdr.VendorID " & _
                " Left Join AssoAddress VenAdd ON CONVERT(int,VenAdd.AddrType) = 1 AND VenAdd.AssoID = POHdr.VendorID " & _
                " Left Join AssoHeader Co On Co.pRowID = POHdr.CompanyID " & _
                " Left Join TeamHdr Team On Team.pRowID = POHdr.TeamID " & _
                " Left Join UserMaster COUM On COUM.pUserID= Team.CoUserID " & _
                " Left Join SubTeamHeader umMR on umMR.pRowID = POHdr.MRTeam " & _
                " Left Join SubTeamHeader umQR on umQR.pRowID = POHdr.QRID " & _
                " Left Join SubTeamHeader umLR on umLR.pRowID = POHdr.LRID " & _
                " Left Join SubTeamHeader umQPA on umQPA.pRowID = POHdr.QPAID " & _
                " Left Join GenMst gdCurr on gdCurr.pGenRowID = POHdr.CurrencyID " & _
                " Left Join GenMst gdPurCurr on gdPurCurr.pGenRowID = POHdr.PurCurrencyID " & _
                " Left Join GenMst shp On shp.pGenRowID = POHdr.ShipmentTerms " & _
                " Left Join GenMst gdContainer On gdContainer.pGenRowID = POHdr.ContainerID " & _
                " Left Join AssoHeader Agent on Agent.pRowID=POHdr.AgentID " & _
                " Left Join GenMst gdCancelReason On gdCancelReason.GenID = '345' And gdCancelReason.pGenRowID = POHdr.POCancelReasonID " & _
                " Where POHdr.pRowID = '" & strHdrID & "' "
            strQry &= " And " & POFxn.GetUserInPOTeamCount() & " > 0 "
            '-----------------------------------------------------------------

            '-----------------Load Item Header - Sets ------------------------
            If blnLogisticFromItem Then


                strQry &= "             " & Chr(253) & "            " & _
                    " Select Hdr.pRowID, Hdr.POID, " & _
                    " " & _
                    " Case When Isnull(Hdr.SRID,'')='' Then Isnull(Itm.SRID,'') Else Isnull(Hdr.SRID,'') End  As SRID, Convert(datetime,null) As SRRqstDt, Convert(datetime,null) As SRReqdDt, " & _
                    " Convert(int,0) As SRstatus, Convert(datetime,null) As SRPriceValidity, Convert(money,0) As SRPrice, " & _
                    " Convert(char(10),'') As SRCurrencyID, Convert(varchar(100),'') As SRCurrencyDs, " & _
                    " Convert(char(10),'') As SRPriceTermID, Convert(varchar(100),'') As SRPriceTermDs, " & _
                    " " & _
                    " Hdr.CustomerItemRef, Hdr.CustomerItemRef2, Hdr.CustomerItemDescr, Hdr.VendorItemRef As VendorItemRef,ISNULL(Hdr.ItemNo,'') as POitemhdr_Itemno,ISNULL(Hdr.MaterialNo,'') As MaterialNo ,ISNULL(Hdr.PPKQty,0) AS PPKQty,ISNULL(Hdr.PPKTotal,0) AS PPKTotal,ISNULL(hdr.PPKPrice,0) As PPKPrice,Case When IsnUll(Hdr.BarCodeCaption,'')='' then Isnull(Itm.BarCodeCaption,'') Else IsnUll(Hdr.BarCodeCaption,'') End  As BarCodeCaption,Case When Isnull(Hdr.UPCNo,'')='' Then IsNull(Itm.UPCNo,'') Else Isnull(Hdr.UPCNo,'') End   As UPCNo, " & _
                    " Hdr.Qty, Hdr.QCQty, Hdr.OverPage, Hdr.LDP Price, ISNULL(Hdr.AvgPrice,0) As AvgPrice, Hdr.PurPrice, ISNULL(Hdr.AvgPurPrice,0) As AvgPurPrice, Hdr.LDP, " & _
                    " ISNULL(Hdr.UnitID,'') as UnitID, UnitDs = (Case When rTrim(ISNULL(gdUnit.Abbrv,'')) <> '' Then rTrim(ISNULL(gdUnit.Abbrv,'')) Else rTrim(ISNULL(gdUnit.MainDescr,'')) End), " & _
                    " Hdr.CommissionCustomerPage, Hdr.CommissionVendorPage, IsNull(Hdr.CustomerComAmtType,0) As CustomerComAmtType, IsNull(Hdr.VendorComAmtType,0) As VendorComAmtType," & _
                    " Hdr.DeliveryDt, Hdr.ConfirmDelDt, ISNULL(Hdr.ShipTargetDt,Hdr.ConfirmDelDt) As ShipTargetDt, " & _
                    " ISNULL(Hdr.ItemLevelID,'') as ItemLevelID, " & _
                    " Hdr.ETD, Hdr.ExFactory, Hdr.ExtendedDt, Hdr.ShipDt, " & _
                    " (Select Max(POItemDtl.EndDt) From POItemDtl Where POItemDtl.POItemHdrID = Hdr.pRowID) As MinConfirmDelDt, " & _
                    " (Select Count(*) From POItemHdrDeliveryExtension DlyExtn Where DlyExtn.POItemHdrID = Hdr.pRowID) As NoOfExtension, " & _
                    " Case When IsNull(Hdr.ShipModeID,'')='' Then IsnUll(Itm.ShipModeID,'') Else IsNull(Hdr.ShipModeID,'') End  as ShipModeID, " & _
                    " ISNULL(Hdr.ItemID, '') as ItemID, Hdr.ItemSet, ISNULL(Hdr.ItemSetIDs, '') as ItemSetIDs, " & _
                    " ISNULL(Itm.ItemNo, '') as ItemNo, ISNULL(Itm.ItemDescr, '') as ItemDescr, " & _
                    " Case When IsNull(Hdr.IDescr,'')='' Then IsNull(Itm.IDescr,'') Else IsNull(Hdr.IDescr,'') End  As IDescr,Case When IsNull(Hdr.IDimn,'')='' Then IsNull(Itm.IDimn,'') Else IsNull(Hdr.IDimn,'') End  As IDimn,Case When  IsNull(Hdr.CBM,0)=0 Then Isnull(Itm.LCBM,0) Else IsNull(Hdr.CBM,0) End As CBM, Case When Isnull(Hdr.Weight,0)=0 Then Isnull(Itm.LWeight,0) Else Isnull(Hdr.Weight,0) End As Weight,Case When Isnull(Hdr.ItQtyContainer,0)=0 Then IsNull(Itm.ItQtyContainer,0) Else Isnull(Hdr.ItQtyContainer,0) End As ItQtyContainer, " & _
                    " Case When IsNull(Hdr.IPDescr,'')='' Then IsNull(Itm.IPDescr,'') Else IsNull(Hdr.IPDescr,'') End  As IPDescr,Case When Isnull(Hdr.IPDimn,'')='' Then IsNull(Itm.IPDimn,'') Else Isnull(Hdr.IPDimn,'') End As IPDimn,Case When Isnull(Hdr.IPMargin,'') = '' Then IsNull(Itm.IPMargin,'') Else Isnull(Hdr.IPMargin,'') End  As IPMargin,Case When Isnull(Hdr.IPNo,'')='' Then Isnull(Itm.IPNo,'') else Isnull(Hdr.IPNo,'') End  as IPNo,Case When Isnull(Hdr.IPCBM,0)=0 Then Isnull(Itm.IPCBM,0) Else Isnull(Hdr.IPCBM,0) end  as IPCBM, case When Hdr.IPWt=0 Then isNull(Itm.IPWt,0) else Hdr.IPWt End  As IPWt,Case When Hdr.IPQty=0 then Isnull(Itm.IPQty,0) else Hdr.IPQty End As IPQty, CAse When ISnull(Hdr.InnerBarCode,'')='' Then IsNull(Itm.InnerBarCode,'') Else ISnull(Hdr.InnerBarCode,'') End  As InnerBarCode, Case When Isnull(Hdr.InnerBarCodeValue,'0') = '0' Then Isnull(Itm.InnerBarCodeValue,'0') Else Isnull(Hdr.InnerBarCodeValue,'0') End As InnerBarCodeValue, " & _
                    " CAse When Isnull(Hdr.MPType,'')='' Then IsNull(Itm.MPType,'') Else Isnull(Hdr.MPType,'') End as MPType,Case When Isnull(Hdr.OPDescr,'')='' Then Isnull(Itm.OPDescr,'') Else Isnull(Hdr.OPDescr,'') end  As OPDescr,Case When Isnull(Hdr.OPMargin,'')='' Then Isnull(Itm.OPMargin,'') Else Isnull(Hdr.OPMargin,'') End  As OPMargin,Case When Isnull(Hdr.OPWt,0)=0 Then IsNull(Itm.OPWt,0) Else Isnull(Hdr.OPWt,0) End  As OPWt,Case When Isnull(Hdr.OPCBM,0)=0 Then IsNull(Itm.OPCBM,0) Else Isnull(Hdr.OPCBM,0) End  As OPCBM, Case When IsNull(Hdr.OPQty,0)=0 Then Isnull(Itm.OPQty,0) Else IsNull(Hdr.OPQty,0) End  As OPQty,CAse When Isnull(Hdr.WeightUnit,0)=0 Then IsNull(Itm.LWeightUnit,0) Else Isnull(Hdr.WeightUnit,0) End  As WeightUnit, Case When  IsNUll(Hdr.MstPackBarCode,'')='' Then IsNull(Itm.MstPackBarCode,'') Else IsNUll(Hdr.MstPackBarCode,'') End  As MstPackBarCode,Case When Hdr.MstPackBarCodeValue='0' Then IsNUll(Itm.MstPackBarCodeValue,0) Else Hdr.MstPackBarCodeValue End  As MstPackBarCodeValue, " & _
                    " Case When Isnull(Hdr.PalletDescr,'')='' Then Isnull(Itm.PalletDescr,'') else Isnull(Hdr.PalletDescr,'') End As PalletDescr,Case when Isnull(rTrim(lTrim(Hdr.PalletDimn)),'')='' Then RTrim(Isnull(Itm.PalletDimn,'')) else RTrim(Isnull(Hdr.PalletDimn,'')) End  As PalletDimn ,Case When Isnull(Hdr.PalletCBM,0)=0 Then Isnull(Itm.PalletCBM,0) else Isnull(Hdr.PalletCBM,0) End  As PalletCBM,Case When Hdr.PalletWt=0 Then Isnull(Itm.PalletWt,0) else Isnull(Hdr.PalletWt,0) End As PalletWt,Case When Isnull(Hdr.PalletQty,0)=0 Then Isnull(Itm.PalletQty,0) Else Isnull(Hdr.PalletQty,0) End  As PalletQty, Case When Isnull(Hdr.PalletBarCode,'')='' Then Isnull(Itm.PalletBarCode,'') Else Isnull(Hdr.PalletBarCode,'') End  As PalletBarCode, Case When Isnull(Hdr.PalletBarCodeValue,'0')='0' Then Isnull(Itm.PalletBarCodeValue,'0') Else Isnull(Hdr.PalletBarCodeValue,0) End  As PalletBarCodeValue, " & _
                    " Case When Isnull(Hdr.Min_20Ft,'')='' Then Isnull(Itm.Min_20Ft,'') else Isnull(Hdr.Min_20Ft,'') End As Min_20Ft," & _
                    " Case When Isnull(Hdr.Max_20Ft,'')='' Then Isnull(Itm.Max_20Ft,'') else Isnull(Hdr.Max_20Ft,'') End As Max_20Ft," & _
                    " Case When Isnull(Hdr.Min_40Ft,'')='' Then Isnull(Itm.Min_40Ft,'') else Isnull(Hdr.Min_40Ft,'') End As Min_40Ft," & _
                    " Case When Isnull(Hdr.Max_40Ft,'')='' Then Isnull(Itm.Max_40Ft,'') else Isnull(Hdr.Max_40Ft,'') End As Max_40Ft," & _
                    " Case When Isnull(Hdr.Min_40Ft_HC,'')='' Then Isnull(Itm.Min_40Ft_HC,'') else Isnull(Hdr.Min_40Ft_HC,'') End As Min_40Ft_HC," & _
                    " Case When Isnull(Hdr.Max_40Ft_HC,'')='' Then Isnull(Itm.Max_40Ft_HC,'') else Isnull(Hdr.Max_40Ft_HC,'') End As Max_40Ft_HC," & _
                    " Case When Isnull(Hdr.CbmBlnc_20,'')='' Then Isnull(Itm.CbmBlnc_20,'') else Isnull(Hdr.CbmBlnc_20,'') End As CbmBlnc_20," & _
                    " Case When Isnull(Hdr.CbmBlnc_40,'')='' Then Isnull(Itm.CbmBlnc_40,'') else Isnull(Hdr.CbmBlnc_40,'') End As CbmBlnc_40," & _
                    " ISNULL(Itm.ProdID, '') As ProductID, ISNULL(gdProd.numVal1, 0) As IsSet, " & _
                    " ISNULL(gdProd.numVal2, 0) As IsColor, ISNULL(gdProd.numVal3, 0) As IsSize, " & _
                    " ISNULL(Hdr.ColorID,'') As ColorID, ISNULL(gdHdrColor.MainDescr,'') As ColorDescr, " & _
                    " ISNULL(Hdr.SizeGroupID,ISNULL(Itm.SizeGroupID,'')) As SizeGroupID, ISNULL(Hdr.CustomerStoreID,'') As CustomerStoreID, " & _
                    " ISNULL(gdLoading.MainDescr, '') as PortofLoading,Case When IsNull(Hdr.PortofLoadingID,'') ='' Then Isnull(Itm.PortofLoadingID,'') Else IsNull(Hdr.PortofLoadingID,'') End as PortofLoadingID, " & _
                    " ISNULL(gdLoading.numVal1,0) As VesselSailOutDayOfWeek, ISNULL(gdLoading.numVal2,0) As CutOffDays, " & _
                    " ISNULL(gdDischarge.MainDescr, '') as PortofDischarge, CAse When IsNull(Hdr.PortofDischargeID,'')='' Then Isnull(Itm.PortofDischargeID,'') else IsNull(Hdr.PortofDischargeID,'') End as PortofDischargeID, IsNull(Hdr.Destination,Itm.Destination) As Destination, " & _
                    " " & _
                    " ISNULL(Hdr.POItemCancelReasonID, '') as POItemCancelReasonID, " & _
                    " ISNULL(gdCancelReason.MainDescr, Hdr.POItemCancelReasonDescr) as POItemCancelReasonDescr, " & _
                    " " & _
                    " ItemRepeat = (Case When Hdr.ItemRepeat is not null Then Hdr.ItemRepeat Else dbo.IsSKURepeat(Hdr.pRowID) End), " & _
                    " ISNULL(Hdr.ShippedQty,0) As ShippedQty, " & _
                    " " & _
                    " ISNULL((Select Count(*) From POItemDtl " & _
                    "               Inner Join POTnA on POTnA.POItemDtlRowID = POItemDtl.pRowID And POTnA.ActualDt is null " & _
                    "               Where POItemDtl.POItemHdrID = Hdr.pRowID),0) As TnAIncompleteCount, " & _
                    " " & _
                    " (Select Count(*) from Enclosures e1 Where e1.ContextType = '52' And e1.ContextID = Hdr.pRowID And e1.IsMandatory = 1) As MandatoryEnclCount, " & _
                    " (Select Count(*) from Enclosures e2 Where e2.ContextType = '52' And e2.ContextID = Hdr.pRowID And e2.IsMandatory = 0) As EnclCount, " & _
                    " " & _
                    " ISNULL(Hdr.SOItemDtlID,'') As SOItemDtlID, ISNULL(SOHdr.pRowID,'') As SOID," & _
                    " ISNULL(SOHdr.BuyerPONo,'') + (CASE ISNULL(SOHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(SOHdr.RevisionNumber,'') END) As SOBuyerPONo, " & _
                    " 1 As SORef, SOHdr.ReciptDate As SOReciptDate, SOHdr.BuyerPODt As SOBuyerPODt, " & _
                    " ISNULL(SOItemHdr.pRowID,'') As SOItemHdrID, ISNULL(SOItemHdr.ExtendedDt, ISNULL(SOItemHdr.DeliveryDt, SOItemHdr.ConfirmDelDt)) As SODeliveryDate, " & _
                    " " & _
                    " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Hdr.recAddDt) recAddDt, " & _
                    " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Hdr.recDt) recDt, " & _
                    " Hdr.InDCDate As InDCDate, Hdr.InStoreDate As InStoreDate, " & _
                    " ISNULL(um.UserName,'') As recUserName, " & _
                    " Hdr.Remarks, Hdr.HotStatus, Hdr.Status, 0 as recDirty, 0 as RemoveFlag, " & _
                    " ISNULL(Itm.ItemBriefDescr,'') As ItemBriefDescr, ISNULL(genTheme.MainDescr,'') As ThemeDescr,Isnull(Hdr.DesignCharge,0) as DesignCharge,Isnull(Hdr.DesignAmtType,0) as DesignAmtType, " & _
                    " Isnull(Hdr.DesignChargeVen,0) as DesignChargeVen,Isnull(Hdr.DesignAmtTypeVen,0) as DesignAmtTypeVen,isnull(hdr.HangerAttached,0) As HangerAttached, " & _
                    " isnull(hdr.BillToDc,0) As BillToDc,isnull(hdr.Miscellaneous,0) As Miscellaneous, Isnull(Hdr.CommissionAgentPage,0) as CommissionAgentPage, " & _
                    " Isnull(Hdr.CR_AirWayNo,'') As CR_AirWayNo,Hdr.CR_DispatchDt,Hdr.CR_ReceivedDt,Isnull(Hdr.CR_From,'') As CR_From,Isnull(Hdr.CR_To,'') As CR_To,Isnull(Hdr.CR_Desc,'') As CR_Desc, " & _
                    " isnull(Hdr.ItemDistribution,'0') ItemDistribution,isnull(Hdr.ItemDistributionValue,'100')ItemDistributionValue,isnull(Hdr.ItemQuality,'') ItemQuality, " & _
                    " ISNULL(genShipMode.MainDescr,'') As ShipMode, ISNULL(Hdr.Attribute,'') As Attribute, ISNULL(Hdr.AgentCommType,0) As AgentCommType, Hdr.CommSettingType, " & _
                    " ISNULL(Hdr.DCPage,0) As DCPage, ISNULL(Hdr.PMPage,0) As PMPage " & _
                    " From POItemHdr Hdr " & _
                    " Left Join ItemMst Itm On Itm.pRowID = Hdr.ItemID " & _
                    " Left Join GenMst gdProd On gdProd.pGenRowID = Itm.ProdID " & _
                    " Left Join GenMst gdCancelReason On gdCancelReason.GenID = '345' And gdCancelReason.pGenRowID = Hdr.POItemCancelReasonID " & _
                    " Left Join UserMaster um On um.pUserID = Hdr.recUser " & _
                    " Left Join GenMst gdUnit On gdUnit.pGenRowID = Hdr.UnitID " & _
                    " Left Join GenMst gdLoading On gdLoading.pGenRowID = Case When IsNull(Hdr.PortofLoadingID,'') ='' Then Isnull(Itm.PortofLoadingID,'') Else IsNull(Hdr.PortofLoadingID,'') End  " & _
                    " Left Join GenMst gdDischarge On gdDischarge.pGenRowID =CAse When IsNull(Hdr.PortofDischargeID,'')='' Then Isnull(Itm.PortofDischargeID,'') else IsNull(Hdr.PortofDischargeID,'') End  " & _
                    " Left join GenMst gdHdrColor On gdHdrColor.pGenRowID = Hdr.ColorID And gdHdrColor.GenID = '010' " & _
                    " Left Join POItemDtl SOItemDtl On SOItemDtl.pRowID = Hdr.SOItemDtlID " & _
                    " Left Join POItemHdr SOItemHdr On SOItemHdr.pRowID = SOItemDtl.POItemHdrID " & _
                    " Left Join POHdr SOHdr On SOHdr.pRowID = SOItemHdr.POID " & _
                    " Left join GenMst genTheme On genTheme.pGenRowID = Itm.ThemeID And genTheme.GenID = '007' " & _
                    " Left join GenMst genShipMode On genShipMode.pGenRowID = Case When IsNull(Hdr.ShipModeID,'')='' Then IsnUll(Itm.ShipModeID,'') Else IsNull(Hdr.ShipModeID,'') End And genShipMode.GenID = '175' " & _
                    " Where Hdr.pRowID = '" & strpRowID & "' " & _
                    " Order By Hdr.pRowID "
                '-----------------------------------------------------------------
            Else
                '-----------------Load Item Header - Sets ------------------------
                strQry &= "             " & Chr(253) & "            " & _
                    " Select Hdr.pRowID, Hdr.POID, " & _
                    " " & _
                    " ISNULL(Hdr.SRID,'') As SRID, Convert(datetime,null) As SRRqstDt, Convert(datetime,null) As SRReqdDt, " & _
                    " Convert(int,0) As SRstatus, Convert(datetime,null) As SRPriceValidity, Convert(money,0) As SRPrice, " & _
                    " Convert(char(10),'') As SRCurrencyID, Convert(varchar(100),'') As SRCurrencyDs, " & _
                    " Convert(char(10),'') As SRPriceTermID, Convert(varchar(100),'') As SRPriceTermDs, " & _
                    " " & _
                    " Hdr.CustomerItemRef, Hdr.CustomerItemRef2, Hdr.CustomerItemDescr, Hdr.VendorItemRef As VendorItemRef,ISNULL(Hdr.ItemNo,'') as POitemhdr_Itemno, ISNULL( Hdr.MaterialNo,'') As MaterialNo,ISNULL(Hdr.PPKQty,0) As PPKQty,ISNULL(Hdr.PPKTotal,0) As PPKTotal,ISNULL(hdr.PPKPrice,0) As PPKPrice,Hdr.BarCodeCaption,Hdr.UPCNo, " & _
                    " Hdr.Qty, Hdr.QCQty, Hdr.OverPage, Hdr.Price, ISNULL(Hdr.AvgPrice,0) As AvgPrice, Hdr.PurPrice, ISNULL(Hdr.AvgPurPrice,0) As AvgPurPrice, Hdr.LDP, " & _
                    " ISNULL(Hdr.UnitID,'') as UnitID, UnitDs = (Case When rTrim(ISNULL(gdUnit.Abbrv,'')) <> '' Then rTrim(ISNULL(gdUnit.Abbrv,'')) Else rTrim(ISNULL(gdUnit.MainDescr,'')) End), " & _
                    " Hdr.CommissionCustomerPage, Hdr.CommissionVendorPage, IsNull(Hdr.CustomerComAmtType,0) As CustomerComAmtType, IsNull(Hdr.VendorComAmtType,0) As VendorComAmtType, " & _
                    " Hdr.DeliveryDt, Hdr.ConfirmDelDt, ISNULL(Hdr.ShipTargetDt,Hdr.ConfirmDelDt) As ShipTargetDt, " & _
                    " Hdr.ETD, Hdr.ExFactory, Hdr.ExtendedDt, Hdr.ShipDt, " & _
                    " ISNULL(Hdr.ItemLevelID,'') as ItemLevelID, " & _
                    " (Select Max(POItemDtl.EndDt) From POItemDtl Where POItemDtl.POItemHdrID = Hdr.pRowID) As MinConfirmDelDt, " & _
                    " (Select Count(*) From POItemHdrDeliveryExtension DlyExtn Where DlyExtn.POItemHdrID = Hdr.pRowID) As NoOfExtension, " & _
                    " ISNULL(Hdr.ShipModeID,'') as ShipModeID, " & _
                    " ISNULL(Hdr.ItemID, '') as ItemID, Hdr.ItemSet, ISNULL(Hdr.ItemSetIDs, '') as ItemSetIDs, " & _
                    " ISNULL(Itm.ItemNo, '') as ItemNo, ISNULL(Itm.ItemDescr, '') as ItemDescr, " & _
                    " Hdr.IDescr, Hdr.IDimn, Hdr.CBM, Hdr.Weight, Hdr.ItQtyContainer, " & _
                    " Hdr.IPDescr, Hdr.IPDimn, Hdr.IPMargin, Hdr.IPNo, Hdr.IPCBM, Hdr.IPWt, Hdr.IPQty, Hdr.InnerBarCode, Hdr.InnerBarCodeValue, " & _
                    " ISNULL(Hdr.MPType,'') as MPType, Hdr.OPDescr, Hdr.OPMargin, Hdr.OPWt, Hdr.OPCBM, Hdr.OPQty, Hdr.WeightUnit, Hdr.MstPackBarCode, Hdr.MstPackBarCodeValue, " & _
                    " Hdr.PalletDescr, Hdr.PalletDimn, Hdr.PalletCBM, Hdr.PalletWt, Hdr.PalletQty, Hdr.PalletBarCode, Hdr.PalletBarCodeValue, " & _
                    " Isnull(Hdr.Min_20Ft,0) as Min_20Ft,isnull(Hdr.Max_20Ft,0)as Max_20Ft,isnull(Hdr.Min_40Ft,0) as Min_40Ft," & _
                    " isnull(Hdr.Max_40Ft,0) as Max_40Ft,isnull(Hdr.Min_40Ft_HC,0) as Min_40Ft_HC,isnull(Hdr.Max_40Ft_HC,0) as Max_40Ft_HC, " & _
                    " isnull(Hdr.CbmBlnc_20,0) as CbmBlnc_20, isnull(Hdr.CbmBlnc_40,0) as CbmBlnc_40, " & _
                    " ISNULL(Itm.ProdID, '') As ProductID, ISNULL(gdProd.numVal1, 0) As IsSet, " & _
                    " ISNULL(gdProd.numVal2, 0) As IsColor, ISNULL(gdProd.numVal3, 0) As IsSize, " & _
                    " ISNULL(Hdr.ColorID,'') As ColorID, ISNULL(gdHdrColor.MainDescr,'') As ColorDescr, " & _
                    " ISNULL(Hdr.SizeGroupID,ISNULL(Itm.SizeGroupID,'')) As SizeGroupID, ISNULL(Hdr.CustomerStoreID,'') As CustomerStoreID, " & _
                    " ISNULL(gdLoading.MainDescr, '') as PortofLoading, ISNULL(Hdr.PortofLoadingID, '') as PortofLoadingID, " & _
                    " ISNULL(gdLoading.numVal1,0) As VesselSailOutDayOfWeek, ISNULL(gdLoading.numVal2,0) As CutOffDays, " & _
                    " ISNULL(gdDischarge.MainDescr, '') as PortofDischarge, ISNULL(Hdr.PortofDischargeID, '') as PortofDischargeID, Hdr.Destination, " & _
                    " " & _
                    " ISNULL(Hdr.POItemCancelReasonID, '') as POItemCancelReasonID, " & _
                    " ISNULL(gdCancelReason.MainDescr, Hdr.POItemCancelReasonDescr) as POItemCancelReasonDescr, " & _
                    " " & _
                    " ItemRepeat = (Case When Hdr.ItemRepeat is not null Then Hdr.ItemRepeat Else dbo.IsSKURepeat(Hdr.pRowID) End), " & _
                    " ISNULL(Hdr.ShippedQty,0) As ShippedQty, " & _
                    " " & _
                    " ISNULL((Select Count(*) From POItemDtl " & _
                    "               Inner Join POTnA on POTnA.POItemDtlRowID = POItemDtl.pRowID And POTnA.ActualDt is null " & _
                    "               Where POItemDtl.POItemHdrID = Hdr.pRowID),0) As TnAIncompleteCount, " & _
                    " " & _
                    " (Select Count(*) from Enclosures e1 Where e1.ContextType = '52' And e1.ContextID = Hdr.pRowID And e1.IsMandatory = 1) As MandatoryEnclCount, " & _
                    " (Select Count(*) from Enclosures e2 Where e2.ContextType = '52' And e2.ContextID = Hdr.pRowID And e2.IsMandatory = 0) As EnclCount, " & _
                    " " & _
                    " ISNULL(Hdr.SOItemDtlID,'') As SOItemDtlID, ISNULL(SOHdr.pRowID,'') As SOID," & _
                    " ISNULL(SOHdr.BuyerPONo,'') + (CASE ISNULL(SOHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(SOHdr.RevisionNumber,'') END) As SOBuyerPONo, " & _
                    " 1 As SORef, SOHdr.ReciptDate As SOReciptDate, SOHdr.BuyerPODt As SOBuyerPODt, " & _
                    " ISNULL(SOItemHdr.pRowID,'') As SOItemHdrID, ISNULL(SOItemHdr.ExtendedDt, ISNULL(SOItemHdr.DeliveryDt, SOItemHdr.ConfirmDelDt)) As SODeliveryDate, " & _
                    " " & _
                    " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Hdr.recAddDt) recAddDt, " & _
                    " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Hdr.recDt) recDt, " & _
                    " Hdr.InDCDate As InDCDate, Hdr.InStoreDate As InStoreDate, " & _
                    " ISNULL(um.UserName,'') As recUserName, " & _
                    " Hdr.Remarks, Hdr.HotStatus, Hdr.Status, 0 as recDirty, 0 as RemoveFlag, " & _
                    " ISNULL(Itm.ItemBriefDescr,'') As ItemBriefDescr, ISNULL(genTheme.MainDescr,'') As ThemeDescr,Isnull(Hdr.DesignCharge,0) as DesignCharge,Isnull(Hdr.DesignAmtType,0) as DesignAmtType, " & _
                    " Isnull(Hdr.DesignChargeVen,0) as DesignChargeVen,Isnull(Hdr.DesignAmtTypeVen,0) as DesignAmtTypeVen,isnull(hdr.HangerAttached,0) As HangerAttached, " & _
                    " isnull(hdr.BillToDc,0) As BillToDc,isnull(hdr.Miscellaneous,0) As Miscellaneous, Isnull(Hdr.CommissionAgentPage,0) as CommissionAgentPage," & _
                    " Isnull(Hdr.CR_AirWayNo,'') As CR_AirWayNo,Hdr.CR_DispatchDt,Hdr.CR_ReceivedDt,Isnull(Hdr.CR_From,'') As CR_From,Isnull(Hdr.CR_To,'') As CR_To,Isnull(Hdr.CR_Desc,'') As CR_Desc ," & _
                    " isnull(Hdr.ItemDistribution,'0') ItemDistribution,isnull(Hdr.ItemDistributionValue,'100')ItemDistributionValue,isnull(Hdr.ItemQuality,'') ItemQuality, " & _
                    " ISNULL(genShipMode.MainDescr,'') As ShipMode, ISNULL(Hdr.Attribute,'') As Attribute, ISNULL(Hdr.AgentCommType,0) As AgentCommType, Hdr.CommSettingType, " & _
                    " ISNULL(Hdr.DCPage,0) As DCPage, ISNULL(Hdr.PMPage,0) As PMPage " & _
                    " From POItemHdr Hdr " & _
                    " Left Join ItemMst Itm On Itm.pRowID = Hdr.ItemID " & _
                    " Left Join GenMst gdProd On gdProd.pGenRowID = Itm.ProdID " & _
                    " Left Join GenMst gdCancelReason On gdCancelReason.GenID = '345' And gdCancelReason.pGenRowID = Hdr.POItemCancelReasonID " & _
                    " Left Join UserMaster um On um.pUserID = Hdr.recUser " & _
                    " Left Join GenMst gdUnit On gdUnit.pGenRowID = Hdr.UnitID " & _
                    " Left Join GenMst gdLoading On gdLoading.pGenRowID = Hdr.PortofLoadingID " & _
                    " Left Join GenMst gdDischarge On gdDischarge.pGenRowID = Hdr.PortofDischargeID " & _
                    " Left join GenMst gdHdrColor On gdHdrColor.pGenRowID = Hdr.ColorID And gdHdrColor.GenID = '010' " & _
                    " Left Join POItemDtl SOItemDtl On SOItemDtl.pRowID = Hdr.SOItemDtlID " & _
                    " Left Join POItemHdr SOItemHdr On SOItemHdr.pRowID = SOItemDtl.POItemHdrID " & _
                    " Left Join POHdr SOHdr On SOHdr.pRowID = SOItemHdr.POID " & _
                    " Left join GenMst genTheme On genTheme.pGenRowID = Itm.ThemeID And genTheme.GenID = '007' " & _
                    " Left join GenMst genShipMode On genShipMode.pGenRowID = Case When IsNull(Hdr.ShipModeID,'')='' Then IsnUll(Itm.ShipModeID,'') Else IsNull(Hdr.ShipModeID,'') End And genShipMode.GenID = '175' " & _
                    " Where Hdr.pRowID = '" & strpRowID & "' " & _
                    " Order By Hdr.pRowID "
                '-----------------------------------------------------------------
            End If
            '-------- Load Item Details --------------------------------------
            strQry &= "             " & Chr(253) & "                " & _
                " Select Dtl.pRowID, Dtl.QtySet as QtySet, Dtl.ItemPrice, Dtl.OrderQty, " & _
                " ISNULL(Dtl.ItemID,'') As ItemID, ISNULL(Itm.ItemNo,'') As ItemNo, ISNULL(Itm.ItemDescr,'') As ItemDescr, " & _
                " ISNULL(Itm.TnAID,ISNULL(cust.WorkFlowID,ISNULL(gdProduct.ChrVal2,''))) as TnAID, " & _
                " ISNULL(Itm.ImageName,'') As ItemImageName, " & _
                " ISNULL(Itm.ProdID, '') As ProductID, ISNULL(gdProduct.NumVal2, 0) As IsColor, ISNULL(gdProduct.NumVal3, 0) As IsSize, " & _
                " ISNULL(Dtl.ColorID,'') As ColorID, ISNULL(hdDtlColor.MainDescr,'') As ColorDescr, " & _
                " ISNULL(gdSz.chrVal3,'') as DefaultSizeID, " & _
                " ISNULL(dbo.GetPOTnAMessage(Dtl.pRowID, 0),'') As POTnAMessage,ISNULL(dbo.GetPOMRPMessage(Dtl.pRowID),'') As POMRPMessage, " & _
                " Dtl.QCQty, Dtl.StartDt, Dtl.EndDt, 0 as recDirty ,isnull(hdr.hangerattached,0) As hangerattached" & _
                " From POItemDtl Dtl " & _
                " Inner Join POItemHdr Hdr On Hdr.pRowID = Dtl.POItemHdrID " & _
                " Inner Join POHdr PO On PO.pRowID = Hdr.POID " & _
                "       Inner Join AssoHeader cust on cust.pRowID = PO.CustomerID " & _
                " Inner Join ItemMst Itm On Itm.pRowID = Dtl.ItemID " & _
                " Inner Join gdProduct gdProduct On gdProduct.pGenRowID = Itm.ProdID " & _
                " Left join GenMst hdDtlColor On hdDtlColor.pGenRowID = Dtl.ColorID And hdDtlColor.GenID = '010' " & _
                " Left join GenMst gdSz On gdSz.pGenRowID = ISNULL(Hdr.SizeGroupID,Itm.SizeGroupID) And gdSz.GenID='025' " & _
                " Where Dtl.POItemHdrID = '" & strpRowID & "' "
            '------------------------------------------------------------------

            '-------- Load Item Header Size Details --------------------------
            strQry &= "             " & Chr(253) & "                " & _
                " Select Dtl.pRowID, ISNULL(Dtl.SizeID,0) As SizeID, " & _
                " Dtl.OrderQty, ISNULL(Dtl.Price,0) As Price, ISNULL(Dtl.PurPrice,0) As PurPrice, Dtl.ShippedQty,ISNULL(Dtl.EANNo,'') EANNo ,ISNULL(Dtl.ItemCode,'') ItemCode, 0 as recDirty,Isnull(DstFactor,0) as DstFactor " & _
                " From POItemHdrSizeDtl Dtl "
            If strSalesOrderItemDtlID <> "" And strpRowID = "" Then
                Dim arrSalesOrderItemDtlID() As String
                arrSalesOrderItemDtlID = strSalesOrderItemDtlID.Split("~")
                If arrSalesOrderItemDtlID.Length < 2 Then ReDim Preserve arrSalesOrderItemDtlID(1)
                strQry &= " Where Dtl.POItemHdrID = '" & Trim(arrSalesOrderItemDtlID(0)) & "' "
            Else
                strQry &= " Where Dtl.POItemHdrID = '" & strpRowID & "' "
            End If



            '-------- Load Item Detail Size Matrix ----------------------------
            strQry &= "             " & Chr(253) & "                " & _
                " Select POItemDtlID, ISNULL(SetSizeID,'') As SetSizeID, ItemSizeID " & _
                " From POItemDtlSizeDtl " & _
                " Where POItemHdrID = '" & strpRowID & "' "
            '------------------------------------------------------------------

            '-------- Load Item Header Ship To Details ------------------------
            strQry &= "             " & Chr(253) & "                " & _
                " Select Dtl.pRowID," & IIf(blnColorWiseStyle, "ISNULL(Dtl.ColorID,0)", "ISNULL(Dtl.ShipToID,0)") & " As ShipToID, Dtl.OrderQty, Dtl.ShippedQty, 0 as recDirty,Isnull(Dtl.ComponentType,0) As ComponentType,Isnull(Dtl.ColorID,'') As ColorID " & _
                " From POItemHdrShipToDtl Dtl " & _
                " Where Dtl.POItemHdrID = '" & strpRowID & "' "
            '------------------------------------------------------------------

            '-------- Load Item Header Ship To & Size Details -----------------
            strQry &= "             " & Chr(253) & "                " & _
                " Select Dtl.pRowID, " & IIf(blnColorWiseStyle, "ISNULL(Dtl.ColorID,0)", "ISNULL(Dtl.ShipToID,0)") & " As ShipToID, ISNULL(Dtl.SizeID,0) As SizeID, Dtl.OrderQty, Dtl.ShippedQty, 0 as recDirty,Isnull(Dtl.ComponentType,0) As ComponentType,Isnull(Dtl.ColorID,'') As ColorID " & _
                " From POItemHdrShipToSizeDtl Dtl " & _
                " Where Dtl.POItemHdrID = '" & strpRowID & "' "

            '============================================================================================
            strQry &= "          " & Chr(253) & "            " & _
              "  Select Isnull(numval1,0) CBM20 from genmst Where GenID= '325' and numVal4=20 "


            ' -- Load 40FT CBM -------------------------------------------
            strQry &= "          " & Chr(253) & "            " & _
               " Select Isnull(numval1,0) CBM40 from genmst Where GenID= '325' and numVal4=40 "

            ' -- Load 40 HQ CBM -------------------------------------------
            strQry &= "          " & Chr(253) & "            " & _
               " Select Isnull(numval1,0) CBM40HQ from genmst Where GenID= '325' and numVal4=42 "
            '------------------------------------------------------------------
            '------------------------------------------------------------------

            DataSet = CommonFxn.GetData(strQry)
            dtHdr = DataSet.Tables(0)
            dtItemHdr = DataSet.Tables(1)
            dtItemDtl = DataSet.Tables(2)
            dtItemSizes = DataSet.Tables(3)
            dtItemSizeMatrix = DataSet.Tables(4)
            dtShipToQty = DataSet.Tables(5)
            dtShipToSzQty = DataSet.Tables(6)
            dtCmb20 = DataSet.Tables(7)
            dtCmb40 = DataSet.Tables(8)
            dtCmb40HQ = DataSet.Tables(9)
            If dtItemHdr.Rows.Count > 0 Then

                For intLoop = 0 To dtItemSizes.Rows.Count - 1
                    dtItemSizes.Rows(intLoop)("Price") = Format(dtItemHdr.Rows(0).Item("LDP"), "##0.00###")
                Next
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
            If dtHdr.Rows.Count < 1 Then Return False
            ' ==============================================================================================

            '----- Parse PO Type ----------------------------------------------
            strPOTypeID = dtHdr.Rows(0).Item("POType")
            strPOTypeDescr = POFxn.GetPOTypeDescr("", strPOTypeID)
            blnShowCompany = Val(strPOTypeID) > 10
            blnShowCustomer = Val(strPOTypeID) < 50
            blnShowVendor = Val(strPOTypeID) < 10 Or Val(strPOTypeID) > 40
            strCaptionConfigPrefix = "76~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~"
            IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~08")) > 0
            IsPaddingFromConfirmDeliveryDate = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~16")) > 0
            '------------------------------------------------------------------

            ' -- Verify TnA Owner -------------------------------------------------------------
            blnIsTnAOwner = dtHdr.Rows(0).Item("IsTnAOwner") > 0 And Val(dtHdr.Rows(0).Item("Status")) = IIf(IsPOApprovalEnabled, 70, 0)
            If blnIsTnAOwner And Not IsNothing(dtItemHdr) And dtItemHdr.Rows.Count > 0 Then
                blnIsTnAOwner = dtItemHdr.Rows(0).Item("Status") = 0
            End If
            ' ---------------------------------------------------------------------------------

            dtModLog = POFxn.CreateModLog
            blnLoadability = Val(dtHdr.Rows(0).Item("ContainerSr")) > 0

            If dtItemHdr.Rows.Count < 1 Then
                intMode = 1
                LoadItemDefaults()
            Else
                intMode = 0
                '----- Audit Log --------------------------------------------------
                strAuditLog = "Created on " & Format(dtItemHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
                If dtItemHdr.Rows(0).Item("recAddDt") < dtItemHdr.Rows(0).Item("recDt") Then
                    strAuditLog &= ", last modified on " & Format(dtItemHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                End If
                strAuditLog &= " by " & Trim(dtItemHdr.Rows(0).Item("recUserName"))
                '------------------------------------------------------------------
            End If

            '----- Check Mode -------------------------------------------------
            CheckMode()
            '------------------------------------------------------------------

            '----- Load Size Grid ---------------------------------------------
            dtCustomerStore = FrontObject.FillAssociateAddress("01", Trim(dtHdr.Rows(0).Item("CustomerID")), "AddrType = 22", "[None]", "DisplayName + (CASE WHEN ISNULL(chrVal1,'') <> '' THEN ' (' + ISNULL(chrVal1,'') + ')' ELSE '' END)")
            '------------------------------------------------------------------

            '----- Load Size Grid ---------------------------------------------
            strQry = " Select pRowID As SizeID, SizeGroupDescr As SizeDescr " & _
                " From GenSizeGroupMst " & _
                " Where GenRowID = '" & Trim(dtItemHdr.Rows(0).Item("SizeGroupID")) & "' " & _
                " Order by SeqNo "
            '------------------------------------------------------------------

            ' -------- Get OS Size for the Set --------------------------------
            strQry &= "         " & Chr(253) & "            " & _
                " Select '' As SizeID, 'Size' As SizeDescr "
            '------------------------------------------------------------------

            '-------- Load Ship To Addresses ----------------------------------
            'Color Wise Style Cutomization For GMAX by DK(24-JUL-15)
            If blnColorWiseStyle Then
                blnMultiColor = dtShipToSzQty.Rows.Count > 0 Or dtShipToQty.Rows.Count > 0
                strQry &= "         " & Chr(253) & "            " & _
                  " Select Dtl.ColorID As ShipToID, ShipToName  = Isnull(GCLR.MainDescr,''),0 As SeqNo " & _
                  " From POItemHdrShipToDtl Dtl " & _
                  " Inner Join GenMst GCLR on GCLR.pGenRowID = Dtl.ColorID " & _
                  " Where Dtl.POItemHdrID = '" & strpRowID & "' " & _
                  " Group by Dtl.ColorID,Isnull(GCLR.MainDescr,'') "
                If intMode > 0 Then
                    Dim sColorString(), scolorIDdt As String
                    sColorString = Split(strColorID, ",") : scolorIDdt = ""
                    If sColorString.Length > 0 Then
                        For C = 0 To sColorString.Length - 1
                            scolorIDdt &= IIf(scolorIDdt <> "", ",", "") & "'" & sColorString(C) & "'"
                            If C > 0 Then blnMultiColor = True
                        Next
                    End If
                    strQry &= " UNION " & _
                        " Select GCLR.pGenRowID as ShipToID,ShipToName=Isnull(GCLR.MainDescr,''),0 As SeqNo From GenMst GCLR " & _
                        " Where GCLR.GENID='010' "

                    If scolorIDdt <> "" Then strQry &= "And GCLR.pGenRowID in ( " & scolorIDdt & " )"

                    strQry &= " And GCLR.pGenRowID Not In   " & _
                     "  (Select Dtl.ColorID From POItemHdrShipToDtl Dtl " & _
                     "  Where Dtl.ShipToID = GCLR.pGenRowID And Dtl.POItemHdrID = '" & strpRowID & "') "
                End If

            Else
                strQry &= "         " & Chr(253) & "            " & _
                    " Select Dtl.ShipToID, ShipToName  = (Case When aShipTo.chrVal1 <> '' Then aShipTo.chrVal1 Else aShipTo.DisplayName End), aShipTo.ShipToSeq As SeqNo " & _
                    " From POItemHdrShipToDtl Dtl " & _
                    " Inner Join AssoAddress aShipTo on aShipTo.pRowID = Dtl.ShipToID " & _
                    " Where Dtl.POItemHdrID = '" & strpRowID & "' " & _
                    " Group by Dtl.ShipToID, (Case When aShipTo.chrVal1 <> '' Then aShipTo.chrVal1 Else aShipTo.DisplayName End), aShipTo.ShipToSeq "
                If intMode > 0 Then
                    strQry &= " UNION Select aShipTo.pRowID as ShipToID, ShipToName  = (Case When aShipTo.chrVal1 <> '' Then aShipTo.chrVal1 Else aShipTo.DisplayName End), aShipTo.ShipToSeq As SeqNo " & _
                        " From AssoAddress aShipTo " & _
                        " Where aShipTo.AssoID = '" & Trim(dtHdr.Rows(0).Item("CustomerID")) & "' " & _
                        "       And aShipTo.AddrType < 30 And aShipTo.DefaultShipTo > 0 " & _
                        "       And aShipTo.pRowID not in " & _
                        "                   (Select Dtl.ShipToID From POItemHdrShipToDtl Dtl " & _
                        "                           Where Dtl.ShipToID = aShipTo.pRowID And Dtl.POItemHdrID = '" & strpRowID & "') "
                End If
                strQry &= " Order by SeqNo, ShipToName "
            End If
            '------------------------------------------------------------------

            DataSet = CommonFxn.GetData(strQry)
            If DataSet.Tables(0).Rows.Count > 0 Then
                dtSetSizes = DataSet.Tables(0)
            Else
                dtSetSizes = DataSet.Tables(1)
            End If
            dtShipTo = DataSet.Tables(2)
            '' ==============================================================================================

            LoadSRDetails()
            LoadProductSpecification()
            LoadInspectionInstructions()

            'Item Level Added by amit on 08-Dec-2015
            If Not IsPostBack Then
                FrontObject.FillGenDef(cboItemLevel, "592", "", "", "[Not Selected]", "pGenRowID")
                FrontObject.FindDropDown(cboItemLevel, dtItemHdr.Rows(0).Item("ItemLevelID"))
            End If

            Return True
        End Function
        Private Sub CheckMode()
            Dim blnHold, blnApprove, blnClose, blnDelete As Boolean
            blnApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020")
            blnHold = blnApprove : If Not blnHold Then blnHold = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "018")
            blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")
            blnClose = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "024")
            blnCourierDtl = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "073")
            ' Check For PO Status
            If Val(dtHdr.Rows(0).Item("Status")) >= 50 Or Val(dtItemHdr.Rows(0).Item("Status")) >= 50 Or dtHdr.Rows(0).Item("TeamMode") < 1 Then          ' Cancelled, Closed
                intMode = 0
            Else
                intMode = IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011"), 2, 0)
            End If

            blnShowCommercialInfo = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011") _
                Or Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "044")

            blnEditPrice = False : blnCommission = False
            If blnShowCommercialInfo And dtHdr.Rows(0).Item("TeamMode") > 0 Then
                blnCommission = IIf(CommonFxn.GetValidationValue("106") > 0, Val(strPOTypeID) < 22, Val(strPOTypeID) < 20) And CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "036")
                'blnCommission = True
                blnEditPrice = Val(strPOTypeID) > 20 Or CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "045")
            End If

            btnSubmit.Visible = intMode > 0 ' Or blnEditPrice
            btnRemove.Visible = intMode > 0 And blnDelete And Trim(dtItemHdr.Rows(0).Item("pRowID")) <> "" _
                And dtItemHdr.Rows(0).Item("ShippedQty") = 0
            btnHold.Visible = blnHold And Trim(dtItemHdr.Rows(0).Item("pRowID")) <> "" _
                And dtItemHdr.Rows(0).Item("Status") < 20 _
                And (Val(dtHdr.Rows(0).Item("Status")) < 20 Or Val(dtHdr.Rows(0).Item("Status")) >= 70)
            btnCancel.Visible = blnApprove And Trim(dtItemHdr.Rows(0).Item("pRowID")) <> "" _
                And dtItemHdr.Rows(0).Item("ShippedQty") = 0 _
                And dtItemHdr.Rows(0).Item("Status") <= 20 _
                And (Val(dtHdr.Rows(0).Item("Status")) <= 20 Or Val(dtHdr.Rows(0).Item("Status")) >= 70)
            btnClose.Visible = blnApprove And Trim(dtItemHdr.Rows(0).Item("pRowID")) <> "" _
                And (blnClose Or (dtItemHdr.Rows(0).Item("Qty") > 0 And dtItemHdr.Rows(0).Item("ShippedQty") > 0 And dtItemHdr.Rows(0).Item("TnAIncompleteCount") = 0)) _
                And dtItemHdr.Rows(0).Item("Status") <= 20 _
                And (Val(dtHdr.Rows(0).Item("Status")) <= 20 Or Val(dtHdr.Rows(0).Item("Status")) >= 70)

            btnRework.Visible = Trim(dtItemHdr.Rows(0).Item("pRowID")) <> "" _
                    And ( _
                            (blnHold And Val(dtItemHdr.Rows(0).Item("Status")) = 20) _
                            Or (Val(dtItemHdr.Rows(0).Item("Status")) = 50) _
                            Or (Val(dtItemHdr.Rows(0).Item("Status")) = 65) _
                            Or (blnApprove And Val(dtItemHdr.Rows(0).Item("Status")) > 20) _
                        )
            '-----------------------------------------
        End Sub
        Private Sub LoadInspectionInstructions()

            Dim strPOItemHdrID, sSql As String

            dtCritical = Nothing
            ' -- Identify POItemHdrID -----------------------------------------
            strPOItemHdrID = strpRowID
            If Not Page.IsPostBack And Trim(strPOItemHdrID) = "" Then
                sSql = " Select Top 1 Hdr.pRowID From POItemHdr Hdr " & _
                    " Inner Join POHdr On POHdr.pRowID = Hdr.POID " & _
                    " Where Hdr.ItemID = '" & Trim(strItemID) & "' And Hdr.ItemID is not Null " & _
                    "       And POHdr.CustomerID = '" & Trim(dtHdr.Rows(0).Item("CustomerID")) & "' " & _
                    "       And POHdr.VendorID = '" & Trim(dtHdr.Rows(0).Item("VendorID")) & "' " & _
                    "       AND Hdr.pRowID IN (SELECT POItemHdrCritical.POItemHdrID " & _
                    "                           FROM POItemHdrCritical WHERE POItemHdrCritical.POItemHdrID = Hdr.pRowID) " & _
                    " Order by ISNULL(POHdr.BuyerPODt, POHdr.ReciptDate) Desc, Hdr.pRowID Desc, Hdr.RecDt Desc "
                DataSet = CommonFxn.GetData(sSql)
                If DataSet.Tables(0).Rows.Count > 0 Then strPOItemHdrID = DataSet.Tables(0).Rows(0).Item("pRowID")
            End If
            ' -----------------------------------------------------------------

            ' -- Load Inspection Instructions ---------------------------------
            If Trim(strPOItemHdrID) <> "" Then
                sSql = " SELECT " & IIf(Trim(strPOItemHdrID) = Trim(strpRowID), "sd.pRowID", "''") & " pRowID, " & _
                "       sd.DefectDescr, ISNULL(sd.ActivityID,'') As ActivityID,  " & _
                "       sd.IsCritical, sd.IsMajor, sd.IsMinor, 1 as IsSelected, 0 As recDirty " & _
                " FROM POItemHdrCritical sd " & _
                " Where POItemHdrID = '" & Trim(strPOItemHdrID) & "' Order by pRowID "
                DataSet = CommonFxn.GetData(sSql)
                dtCritical = DataSet.Tables(0)
            End If
            If Trim(strpRowID) <> "" Then Exit Sub
            If Not IsNothing(dtCritical) AndAlso dtCritical.Rows.Count > 0 Then Exit Sub
            ' -----------------------------------------------------------------

            ' -- Load from SR -------------------------------------------------
            strPOItemHdrID = "" : If Not Page.IsPostBack Then strPOItemHdrID = Trim(dtItemHdr.Rows(0).Item("SRID"))
            sSql = " SELECT  '' As pRowID, sd.DefectDescr, ISNULL(sd.ActivityID,'') As ActivityID, " & _
                "       sd.DefectType, sd.IsCritical, sd.IsMajor, sd.IsMinor, 1 as IsSelected, 0 As recDirty " & _
                " FROM SampleRqstCritical sd " & _
                " Where SRID = '" & Trim(strPOItemHdrID) & "' Order by pRowID "
            DataSet = CommonFxn.GetData(sSql)
            dtCritical = DataSet.Tables(0)
            ' -----------------------------------------------------------------

        End Sub
        Private Sub LoadProductSpecification()

            Dim strPOItemHdrID, sSql As String

            dtProdSpecs = Nothing
            ' -- Identify POItemHdrID -----------------------------------------
            strPOItemHdrID = strpRowID
            If Trim(strPOItemHdrID) = "" Then
                sSql = " Select Top 1 Hdr.pRowID From POItemHdr Hdr " & _
                    " Inner Join POHdr On POHdr.pRowID = Hdr.POID " & _
                    " Where Hdr.ItemID = '" & Trim(strItemID) & "' And Hdr.ItemID is not Null " & _
                    "       And POHdr.CustomerID = '" & Trim(dtHdr.Rows(0).Item("CustomerID")) & "' " & _
                    "       And POHdr.VendorID = '" & Trim(dtHdr.Rows(0).Item("VendorID")) & "' " & _
                    "       AND Hdr.pRowID IN (SELECT POItemHdrProdSpecs.POItemHdrID " & _
                    "                           FROM POItemHdrProdSpecs WHERE POItemHdrProdSpecs.POItemHdrID = Hdr.pRowID) " & _
                    " Order by ISNULL(POHdr.BuyerPODt, POHdr.ReciptDate) Desc, Hdr.pRowID Desc, Hdr.RecDt Desc "
                DataSet = CommonFxn.GetData(sSql)
                If DataSet.Tables(0).Rows.Count > 0 Then strPOItemHdrID = DataSet.Tables(0).Rows(0).Item("pRowID")
            End If
            ' -----------------------------------------------------------------

            ' -- Load Product Specification -----------------------------------
            If Trim(strPOItemHdrID) <> "" Then
                sSql = " SELECT gdProdDtl.pRowID As ProdSpecsID, gdProdDtl.SizeGroupDescr As ProdSpecsDs, " & _
                    "    " & IIf(Trim(strPOItemHdrID) = Trim(strpRowID), "POItemHdr_Prod.pRowID", "''") & " pRowID, " & _
                    "     POItemHdr_Prod.Descr As ProdSpecsValue, gdProdDtl.SeqNo, 0 As recType, 0 As recDirty " & _
                    " FROM GenSizeGroupMst gdProdDtl " & _
                    " INNER JOIN POItemHdrProdSpecs POItemHdr_Prod on POItemHdr_Prod.ProdSpecsID = gdProdDtl.pRowID AND POItemHdr_Prod.POItemHdrID = '" & Trim(strPOItemHdrID) & "' " & _
                    " WHERE gdProdDtl.GenRowID = '" & Trim(dtItemHdr.Rows(0).Item("ProductID")) & "' " & _
                    "        UNION       " & _
                    " SELECT gdProdDtl.pRowID As ProdSpecsID, gdProdDtl.SizeGroupDescr As ProdSpecsDs, " & _
                    "     '' As pRowID, '' As ProdSpecsValue, gdProdDtl.SeqNo, 1 As recType, 0 As recDirty " & _
                    " FROM GenSizeGroupMst gdProdDtl " & _
                    " WHERE gdProdDtl.GenRowID = '" & Trim(dtItemHdr.Rows(0).Item("ProductID")) & "'  " & _
                    "    AND gdProdDtl.recEnable = 1  " & _
                    "    AND gdProdDtl.pRowID NOT IN ( SELECT POItemHdr_Prod.ProdSpecsID  " & _
                    " 		    FROM POItemHdrProdSpecs POItemHdr_Prod  " & _
                    " 		    WHERE POItemHdr_Prod.ProdSpecsID = gdProdDtl.pRowID AND POItemHdr_Prod.POItemHdrID = '" & Trim(strPOItemHdrID) & "' " & _
                    "        ) " & _
                    " ORDER BY SeqNo, ProdSpecsID "
                DataSet = CommonFxn.GetData(sSql)
                dtProdSpecs = DataSet.Tables(0)
            End If
            If Trim(strpRowID) <> "" Then Exit Sub
            If Not IsNothing(dtProdSpecs) AndAlso dtProdSpecs.Rows.Count > 0 Then Exit Sub
            ' -----------------------------------------------------------------

            ' -- Load from SR -------------------------------------------------
            strPOItemHdrID = Trim(dtItemHdr.Rows(0).Item("SRID"))
            sSql = " SELECT gdProdDtl.pRowID As ProdSpecsID, gdProdDtl.SizeGroupDescr As ProdSpecsDs, " & _
               "    '' As pRowID, SR_Prod.Descr As ProdSpecsValue, gdProdDtl.SeqNo, 0 As recType, 0 As recDirty " & _
               " FROM GenSizeGroupMst gdProdDtl " & _
               " INNER JOIN SampleRqstProdSpecs SR_Prod on SR_Prod.ProdSpecsID = gdProdDtl.pRowID AND SR_Prod.SRID = '" & Trim(strPOItemHdrID) & "' " & _
               " WHERE gdProdDtl.GenRowID = '" & Trim(dtItemHdr.Rows(0).Item("ProductID")) & "' " & _
               "        UNION       " & _
               " SELECT gdProdDtl.pRowID As ProdSpecsID, gdProdDtl.SizeGroupDescr As ProdSpecsDs, " & _
               "    '' As pRowID, '' As ProdSpecsValue, gdProdDtl.SeqNo, 1 As recType, 0 As recDirty " & _
               " FROM GenSizeGroupMst gdProdDtl " & _
               " WHERE gdProdDtl.GenRowID = '" & Trim(dtItemHdr.Rows(0).Item("ProductID")) & "' " & _
               "    AND gdProdDtl.recEnable = 1  " & _
               "    AND gdProdDtl.pRowID NOT IN ( SELECT SR_Prod.ProdSpecsID  " & _
               " 		    FROM SampleRqstProdSpecs SR_Prod  " & _
               " 		    WHERE SR_Prod.ProdSpecsID = gdProdDtl.pRowID AND SR_Prod.SRID = '" & Trim(strPOItemHdrID) & "' " & _
               "        ) " & _
               " ORDER BY SeqNo, ProdSpecsID "
            DataSet = CommonFxn.GetData(sSql)
            dtProdSpecs = DataSet.Tables(0)
            ' -----------------------------------------------------------------

        End Sub
        Private Sub LoadSRDetails()
            If Trim(dtItemHdr.Rows(0).Item("SRID")) = "" Then Exit Sub

            Dim dsSRDtl As DataSet

            ' ============== Load Sample Data ===============================================================
            '----- Load Sample Details ----------------------------------------
            strQry = " Select SR.RqstDT, SR.ReqdDt, SR.Status, " & _
                " DateAdd( mm, ISNULL((Select Top 1 SamplingPriceValidity From CompanyMaster),6), SR.RqstDT) As PriceValidity, " & _
                " ISNULL(SR.CurrencyID,'') As CurrencyID, CurrencyDs = (Case ISNULL(gdCurrency.Abbrv,'') When '' Then ISNULL(gdCurrency.MainDescr,'') Else ISNULL(gdCurrency.Abbrv,'') End), " & _
                " ISNULL(SR.PriceTermID,'') As PriceTermID, PriceTermDs = (Case ISNULL(gdPriceTerm.Abbrv,'') When '' Then ISNULL(gdPriceTerm.MainDescr,'') Else ISNULL(gdPriceTerm.Abbrv,'') End), ISNULL(SR.ColorID,'')ColorID,gdHdrColor.MainDescr as ColorDescr " & _
                " From SampleRqstHdr SR " & _
                " Left Join GenMst gdCurrency on gdCurrency.pGenRowID = SR.CurrencyID " & _
                " Left Join GenMst gdPriceTerm on gdPriceTerm.pGenRowID = SR.PriceTermID " & _
                " Left join GenMst gdHdrColor On gdHdrColor.pGenRowID = SR.ColorID And gdHdrColor.GenID = '010' " & _
                " Where SR.pRowID = '" & Trim(dtItemHdr.Rows(0).Item("SRID")) & "' "
            '------------------------------------------------------------------

            '----- Load Sample Rates ------------------------------------------
            strQry &= "             " & Chr(253) & "            " & _
                " Select QtyVolDescr, QtyVolume, QuotedPrice, DeafultID = (Case When ISNULL(sRate.pRowID,'') = sHdr.SRRateRowID Then 1 Else 0 End) " & _
                " From SampleRqstRate sRate " & _
                " Inner Join SampleRqstHdr sHdr on sHdr.pRowID = sRate.SRID " & _
                " Where sRate.SRID = '" & Trim(dtItemHdr.Rows(0).Item("SRID")) & "' " & _
                "       And sRate.QtyVolume >= " & Val(dtItemHdr.Rows(0).Item("Qty")) & " " & _
                " UNION Select QtyVolDescr, QtyVolume, QuotedPrice, DeafultID = (Case When ISNULL(sRate.pRowID,'') = sHdr.SRRateRowID Then 1 Else 0 End) " & _
                " From SampleRqstRate sRate " & _
                " Inner Join SampleRqstHdr sHdr on sHdr.pRowID = sRate.SRID " & _
                " Where sRate.SRID = '" & Trim(dtItemHdr.Rows(0).Item("SRID")) & "' And sRate.QtyVolDescr = '>' " & _
                " Order by DeafultID Desc, QtyVolDescr, QtyVolume "
            '------------------------------------------------------------------
            dsSRDtl = CommonFxn.GetData(strQry)
            '' ==============================================================================================

            ' ============== Populate Sample Data ===========================================================
            If dsSRDtl.Tables(0).Rows.Count > 0 Then
                dtItemHdr.Rows(0).Item("SRRqstDt") = dsSRDtl.Tables(0).Rows(0).Item("RqstDT")
                dtItemHdr.Rows(0).Item("SRReqdDt") = dsSRDtl.Tables(0).Rows(0).Item("ReqdDt")
                dtItemHdr.Rows(0).Item("SRPriceValidity") = dsSRDtl.Tables(0).Rows(0).Item("PriceValidity")
                dtItemHdr.Rows(0).Item("SRstatus") = Val(dsSRDtl.Tables(0).Rows(0).Item("Status"))
                dtItemHdr.Rows(0).Item("SRCurrencyID") = dsSRDtl.Tables(0).Rows(0).Item("CurrencyID")
                dtItemHdr.Rows(0).Item("SRCurrencyDs") = dsSRDtl.Tables(0).Rows(0).Item("CurrencyDs")
                dtItemHdr.Rows(0).Item("SRPriceTermID") = dsSRDtl.Tables(0).Rows(0).Item("PriceTermID")
                dtItemHdr.Rows(0).Item("SRPriceTermDs") = dsSRDtl.Tables(0).Rows(0).Item("PriceTermDs")
                'dtItemHdr.Rows(0).Item("ColorID") = dsSRDtl.Tables(0).Rows(0).Item("ColorID")
                'dtItemHdr.Rows(0).Item("ColorDescr") = dsSRDtl.Tables(0).Rows(0).Item("ColorDescr")
            End If
            If dsSRDtl.Tables(1).Rows.Count > 0 Then
                dtItemHdr.Rows(0).Item("SRPrice") = dsSRDtl.Tables(1).Rows(0).Item("QuotedPrice")
                If dtItemHdr.Rows(0).Item("Price") <= 0 And Trim(dtItemHdr.Rows(0).Item("SRCurrencyID")) = Trim(dtHdr.Rows(0).Item("CurrencyID")) Then
                    dtItemHdr.Rows(0).Item("Price") = dtItemHdr.Rows(0).Item("SRPrice")
                End If
            End If
            '' ==============================================================================================

        End Sub
        Private Sub LoadItemDefaults()
            Dim dtItem, dtDelDate, dtLastPO, dtLastSR As DataTable
            Dim intLoop As Integer
            Dim Ndr As DataRow

            ' ====== Initialize Recordset ===============================================================
            Ndr = dtItemHdr.NewRow()
            Ndr.Item("pRowID") = ""
            Ndr.Item("POID") = Trim(strHdrID)
            Ndr.Item("SRID") = Trim(strSampleID)
            Ndr.Item("Remarks") = ""
            Ndr.Item("ItemBriefDescr") = ""
            Ndr.Item("ThemeDescr") = ""

            Ndr.Item("SOItemDtlID") = ""
            Ndr.Item("SORef") = 1
            Ndr.Item("SOID") = ""
            Ndr.Item("SOItemHdrID") = ""
            Ndr.Item("SOBuyerPONo") = ""

            Ndr.Item("ItemID") = ""
            Ndr.Item("ItemSet") = ""
            Ndr.Item("ItemNo") = ""
            Ndr.Item("ItemDescr") = ""
            Ndr.Item("IsSet") = 0
            Ndr.Item("NoOfExtension") = 0
            Ndr.Item("IsColor") = 0
            Ndr.Item("IsSize") = 0
            Ndr.Item("SizeGroupID") = ""
            Ndr.Item("ItemSetIDs") = ""
            Ndr.Item("ColorID") = Trim(strColorID)
            Ndr.Item("ColorDescr") = ""
            Ndr.Item("CustomerStoreID") = ""
            '---------------------------------------------
            Ndr.Item("CustomerItemRef") = ""
            Ndr.Item("CustomerItemRef2") = ""
            Ndr.Item("CustomerItemDescr") = ""
            Ndr.Item("VendorItemRef") = ""
            Ndr.Item("BarCodeCaption") = "UPC"
            Ndr.Item("UPCNo") = ""
            '---------------------------------------------

            Ndr.Item("IDescr") = ""
            Ndr.Item("IDimn") = ""
            Ndr.Item("CBM") = 0
            Ndr.Item("Weight") = 0
            Ndr.Item("WeightUnit") = 0
            Ndr.Item("ItQtyContainer") = 0

            Ndr.Item("IPDescr") = ""
            Ndr.Item("IPDimn") = ""
            Ndr.Item("IPWt") = 0
            Ndr.Item("IPCBM") = 0
            Ndr.Item("IPQty") = 0
            Ndr.Item("InnerBarCode") = "BarCode"
            Ndr.Item("InnerBarCodeValue") = ""

            Ndr.Item("MPType") = ""
            Ndr.Item("OPDescr") = ""
            Ndr.Item("OPWt") = 0
            Ndr.Item("OPCBM") = 0
            Ndr.Item("OPQty") = 0
            Ndr.Item("MstPackBarCode") = "BarCode"
            Ndr.Item("MstPackBarCodeValue") = ""

            Ndr.Item("PalletDescr") = ""
            Ndr.Item("PalletDimn") = ""
            Ndr.Item("PalletWt") = 0
            Ndr.Item("PalletCBM") = 0
            Ndr.Item("PalletQty") = 0
            Ndr.Item("PalletBarCode") = "BarCode"
            Ndr.Item("PalletBarCodeValue") = ""
            '---------------------------------------------
            Ndr.Item("Min_20Ft") = 0
            Ndr.Item("Max_20Ft") = 0
            Ndr.Item("Max_20Ft") = 0
            Ndr.Item("Min_40Ft") = 0
            Ndr.Item("Max_40Ft") = 0
            Ndr.Item("Min_40Ft_HC") = 0
            Ndr.Item("Max_40Ft_HC") = 0
            Ndr.Item("CbmBlnc_20") = 0
            Ndr.Item("CbmBlnc_40") = 0


            Ndr.Item("ProductID") = ""
            Ndr.Item("Qty") = 0
            Ndr.Item("QCQty") = 0
            Ndr.Item("OverPage") = 0
            Ndr.Item("Price") = 0
            Ndr.Item("SRPrice") = 0
            Ndr.Item("AvgPrice") = 0
            Ndr.Item("PurPrice") = 0
            Ndr.Item("AvgPurPrice") = 0
            Ndr.Item("LDP") = 0
            Ndr.Item("CommissionCustomerPage") = 0
            Ndr.Item("CustomerComAmtType") = 0
            Ndr.Item("CommSettingType") = DBNull.Value

            Ndr.Item("CommissionVendorPage") = 0
            Ndr.Item("VendorComAmtType") = 0
            Ndr.Item("UnitID") = CommonFxn.Company.Company.Item("UnitID")

            Ndr.Item("ItemRepeat") = 0
            Ndr.Item("ShippedQty") = 0
            Ndr.Item("TnAIncompleteCount") = 0
            '---------------------------------------------
            Ndr.Item("ShipModeID") = dtHdr.Rows(0).Item("ShipModeID")
            Ndr.Item("PortofLoadingID") = ""
            Ndr.Item("PortofLoading") = ""
            Ndr.Item("VesselSailOutDayOfWeek") = 0
            Ndr.Item("CutOffDays") = 0

            Ndr.Item("PortofDischarge") = ""
            Ndr.Item("PortofDischargeID") = ""
            Ndr.Item("Destination") = ""
            '---------------------------------------------
            Ndr.Item("HotStatus") = 0
            Ndr.Item("Status") = 0
            Ndr.Item("recDirty") = 1
            Ndr.Item("RemoveFlag") = 0

            '---------------------------------------------
            Ndr.Item("IPMargin") = ""
            Ndr.Item("IPNo") = ""
            Ndr.Item("OPMargin") = ""
            '----------------------------------vivek
            Ndr.Item("POitemhdr_Itemno") = ""
            Ndr.Item("MaterialNo") = ""
            Ndr.Item("PPKQty") = 0
            Ndr.Item("PPKPrice") = 0
            Ndr.Item("PPKTotal") = 0
            Ndr.Item("HangerAttached") = 0
            ' ===========================================================================================

            Ndr.Item("DesignAmtType") = 0
            Ndr.Item("DesignCharge") = 0
            Ndr.Item("DesignAmtTypeVen") = 0
            Ndr.Item("DesignChargeVen") = 0
            Ndr.Item("BillTODc") = 0
            Ndr.Item("Miscellaneous") = 0
            Ndr.Item("CommissionAgentPage") = 0
            Ndr.Item("AgentCommType") = 0
            'Courier 29 June15(By Deepak)
            Ndr.Item("CR_AirWayNo") = ""
            Ndr.Item("CR_From") = ""
            Ndr.Item("CR_To") = ""
            Ndr.Item("CR_Desc") = ""

            Ndr.Item("ItemDistributionValue") = 100
            Ndr.Item("ItemDistribution") = 0
            Ndr.Item("ItemQuality") = ""
            'Item Level Added by amit on 08-Dec-2015
            Ndr.Item("ItemLevelID") = ""
            Ndr.Item("Attribute") = ""
            Ndr.Item("DCPage") = 0
            Ndr.Item("PMPage") = 0
            dtItemHdr.Rows.Add(Ndr)


            '  if the item is selected from Style Help then loading the SampleID from the Last Sample Request of that Customer, Vendor and Item.--------------------------------------------------------------------------------------------------------
            If strItemID <> "" Then
                strQry = " Select Top 1 pRowID From SampleRqstHdr " & _
                    " Where CustomerID = '" & Trim(strCustID) & "' " & _
                    "   And VendorID = '" & Trim(strVRID) & "' " & _
                    "   And ItemID = '" & Trim(strItemID) & "' " & _
                    " Order by pRowID Desc "
                Dstemp = CommonFxn.GetData(strQry)

                If Dstemp.Tables(0).Rows.Count > 0 Then
                    strSampleID = Dstemp.Tables(0).Rows(0).Item(0)
                    dtItemHdr.Rows(0).Item("SRID") = strSampleID
                End If
            End If
            '---------------------------------------------------------------------------------------------------------------------------

            ' ======= If Purchase Order is raised against Sales Order ===================================
            Dim arrSalesOrderItemDtlID() As String
            arrSalesOrderItemDtlID = strSalesOrderItemDtlID.Split("~")
            If arrSalesOrderItemDtlID.Length < 2 Then ReDim Preserve arrSalesOrderItemDtlID(1)
            If Val(strPOTypeID) > 50 And Trim(arrSalesOrderItemDtlID(0)) <> "" Then
                strQry = " Select POItemDtl.ItemID, ISNULL(POItemDtl.ColorID,'') As ColorID, " & _
                    " ISNULL(POHdr.pRowID,'') As SOID,  " & _
                    " ISNULL(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) As SOBuyerPONo, " & _
                    " POHdr.ReciptDate As SOReciptDate, POHdr.BuyerPODt As SOBuyerPODt, " & _
                    " ISNULL(POItemHdr.pRowID,'') As SOItemHdrID, ISNULL(POItemHdr.ExtendedDt, ISNULL(POItemHdr.DeliveryDt, POItemHdr.ConfirmDelDt)) As SODeliveryDate,ISNULL(POItemHdr.LDP,0) as SOLDP " & _
                    " From POItemDtl " & _
                    " Inner Join POItemHdr On POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                    " Inner Join POHdr On POHdr.pRowID = POItemHdr.POID " & _
                    " Where POItemDtl.pRowID = '" & Trim(arrSalesOrderItemDtlID(0)) & "' " & _
                    " Order by POItemDtl.pRowID Desc "
                Dstemp = CommonFxn.GetData(strQry)

                If Dstemp.Tables(0).Rows.Count > 0 Then
                    strItemID = Dstemp.Tables(0).Rows(0).Item("ItemID")
                    strColorID = Dstemp.Tables(0).Rows(0).Item("ColorID")

                    dtItemHdr.Rows(0).Item("SOItemDtlID") = Trim(arrSalesOrderItemDtlID(0))
                    If Val(arrSalesOrderItemDtlID(1)) > 0 Then dtItemHdr.Rows(0).Item("Qty") = Val(arrSalesOrderItemDtlID(1))
                    dtItemHdr.Rows(0).Item("SOID") = Dstemp.Tables(0).Rows(0).Item("SOID")
                    dtItemHdr.Rows(0).Item("SOItemHdrID") = Dstemp.Tables(0).Rows(0).Item("SOItemHdrID")
                    dtItemHdr.Rows(0).Item("SOBuyerPONo") = Dstemp.Tables(0).Rows(0).Item("SOBuyerPONo")
                    dtItemHdr.Rows(0).Item("SOReciptDate") = Dstemp.Tables(0).Rows(0).Item("SOReciptDate")
                    dtItemHdr.Rows(0).Item("SODeliveryDate") = Dstemp.Tables(0).Rows(0).Item("SODeliveryDate")
                    dtItemHdr.Rows(0).Item("Price") = Dstemp.Tables(0).Rows(0).Item("SOLDP")
                End If
            End If
            ' ===========================================================================================

            ' ====== Load Master Data ===================================================================
            If Trim(strSampleID) = "" Then
                ' -- Get Item Details from Item Master ------------------------------------------------------
                strQry = " Select SetItm.pRowID As SetItemID, " & _
                    " SetItm.ItemNo As SetNo, SetItm.ItemDescr As SetItemDescr, SetItm.ImageName as SetImageName, " & _
                    " SetItm.Introby, SetItm.IntroCode, " & _
                    " gdSetProd.numVal1 As IsSet, gdSetProd.numVal2 As IsSetColor, gdSetProd.numVal3 As IsSetSize, " & _
                    " ISNULL(SetItm.SizeGroupID,'') As SizeGroupID, ISNULL(SetItm.UnitID,'') As ItemUnitID, " & _
                    " ISNULL(itm.pRowID,'') As SubItemID, ISNULL(itm.ItemNo,'') As SubItemNo, " & _
                    " ISNULL(itm.ItemDescr,'') As SubItemDescr, ISNULL(itm.ImageName,'') as ItemImageName, " & _
                    " ISNULL(ItmMat.pRowID,'') As ItemMatRowID, ISNULL(ItmMat.Qty,1) As SetQty, " & _
                    " ISNULL(SetItm.ProdID,'') As ProductID, ISNULL(gdProd.chrVal1,'') As ProductUnitID, " & _
                    " ISNULL(gdProd.numVal2,0) As IsItemColor, ISNULL(gdProd.numVal3,0) As IsItemSize, " & _
                    " ISNULL(Itm.TnAID,gdProd.ChrVal2) As TnAID, " & _
                    " '' As IDescr, '' As IDimn, SetItm.CBM, SetItm.Weight, SetItm.WeightUnit As WeightUnit, 0 As ItQtyContainer, " & _
                    " 'UPC' As UPC, '' As UPCValue, " & _
                    " '' As IPDescr, '' As IPDimn, 0 As IPWt, 0 As IPCBM, 0 As IPQty, 'BarCode' As InnerBarCode, '' As InnerBarCodeValue, " & _
                    " ISNULL('','') As MPType, '' As OPDescr, 0 As OPWt, 0 As OPCBM, 0 As OPQty, " & _
                    " 'BarCode' As MstPackBarCode, '' As MstPackBarCodeValue, " & _
                    " '' As PalletDescr, '' As PalletDimn, 0 As PalletQty, 0 As PalletCBM, 0 As PalletWt, 'BarCode' As PalletBarCode, '' As PalletBarCodeValue, " & _
                    " '' As IPMargin, '' As IPNo, '' As OPMargin " & _
                    " From ItemMst SetItm " & _
                    " Inner Join GenMst gdSetProd on gdSetProd.pGenRowID = SetItm.ProdID " & _
                    " left join ItemSetMatrix ItmMat on ItmMat.ItemMstID = SetItm.pRowID " & _
                    " left join ItemMst itm on itm.pRowID = ItmMat.ItemID " & _
                    " left join GenMst gdProd on gdProd.pGenRowID = itm.ProdID " & _
                    " Where SetItm.pRowID = '" & Trim(strItemID) & "' " & _
                    "   And gdSetProd.numVal1 > 0 " & _
                    "                          UNION                        " & _
                    " Select SetItm.pRowID As SetItemID, " & _
                    " SetItm.ItemNo As SetNo, SetItm.ItemDescr As SetItemDescr, ISNULL(SetItm.ImageName,'') as SetImageName, " & _
                    " SetItm.Introby, SetItm.IntroCode, " & _
                    " gdSetProd.numVal1 As IsSet, gdSetProd.numVal2 As IsSetColor, gdSetProd.numVal3 As IsSetSize, " & _
                    " ISNULL(SetItm.SizeGroupID,'') As SizeGroupID, ISNULL(SetItm.UnitID,'') As ItemUnitID, " & _
                    " ISNULL(SetItm.pRowID,'') As SubItemID, ISNULL(SetItm.ItemNo,'') As SubItemNo, " & _
                    " ISNULL(SetItm.ItemDescr,'') As SubItemDescr, ISNULL(SetItm.ImageName,'') as ItemImageName, " & _
                    " '' As ItemMatRowID, 1 As SetQty, " & _
                    " ISNULL(SetItm.ProdID,'') As ProductID, ISNULL(gdSetProd.chrVal1,'') As ProductUnitID, " & _
                    " ISNULL(gdSetProd.numVal2,0) As IsItemColor, ISNULL(gdSetProd.numVal3,0) As IsItemSize, " & _
                    " ISNULL(SetItm.TnAID, gdSetProd.chrVal2) as TnAID, " & _
                    " '' As IDescr, '' As IDimn, SetItm.CBM, SetItm.Weight, SetItm.WeightUnit As WeightUnit, 0 As ItQtyContainer, " & _
                    " 'UPC' As UPC, '' As UPCValue, " & _
                    " '' As IPDescr, '' As IPDimn, 0 As IPWt, 0 As IPCBM, 0 As IPQty, 'BarCode' As InnerBarCode, '' As InnerBarCodeValue, " & _
                    " ISNULL('','') As MPType, '' As OPDescr, 0 As OPWt, 0 As OPCBM, 0 As OPQty, " & _
                    " 'BarCode' As MstPackBarCode, '' As MstPackBarCodeValue, " & _
                    " '' As PalletDescr, '' As PalletDimn, 0 As PalletQty, 0 As PalletCBM, 0 As PalletWt, 'BarCode' As PalletBarCode, '' As PalletBarCodeValue, " & _
                    " '' As IPMargin, '' As IPNo, '' As OPMargin " & _
                    " " & _
                    " From ItemMst SetItm " & _
                    " Inner Join GenMst gdSetProd on gdSetProd.pGenRowID = SetItm.ProdID " & _
                    " Where SetItm.pRowID = '" & Trim(strItemID) & "' And gdSetProd.numVal1 = 0 " & _
                    " Order by ItemMatRowID "
            Else
                ' -- Get Item Details from Sample Request Master ------------------------------------------------------
                strQry = " Select SmplR.pRowID As SetItemID, " & _
                    " ItemMst.ItemNo As SetNo, SmplR.ItemDescr As SetItemDescr, ISNULL(ItemMst.ImageName,'') as SetImageName, " & _
                    " ItemMst.Introby, ItemMst.IntroCode, " & _
                    " gdSetProd.numVal1 As IsSet, gdSetProd.numVal2 As IsSetColor, gdSetProd.numVal3 As IsSetSize, " & _
                    " ISNULL(ItemMst.SizeGroupID,'') As SizeGroupID, ISNULL(ItemMst.UnitID,'') As ItemUnitID, " & _
                    " ISNULL(itm.pRowID,'') As SubItemID, ISNULL(itm.ItemNo,'') As SubItemNo, " & _
                    " ISNULL(itm.ItemDescr,'') As SubItemDescr, ISNULL(itm.ImageName,'') as ItemImageName, " & _
                    " ISNULL(ItmMat.pRowID,'') As ItemMatRowID, ISNULL(ItmMat.Qty,1) As SetQty, " & _
                    " ISNULL(ItemMst.ProdID,'') As ProductID, ISNULL(gdProd.chrVal1,'') As ProductUnitID, " & _
                    " ISNULL(gdProd.numVal2,0) As IsItemColor, ISNULL(gdProd.numVal3,0) As IsItemSize, ISNULL(itm.TnAID, gdProd.chrVal2) as TnAID, " & _
                    " SmplR.IDescr, SmplR.IDimn, SmplR.ICBM As CBM, SmplR.IWt As Weight, SmplR.OpWtDescr As WeightUnit, " & _
                    " " & IIf(Val(dtHdr.Rows(0).Item("ContainerSr")) > 0, "SmplR.ItQtyContainer" & Val(dtHdr.Rows(0).Item("ContainerSr")), "0") & " As ItQtyContainer, " & _
                    " SmplR.UPC, SmplR.UPCValue, " & _
                    " SmplR.IPDescr, SmplR.IPDimn, SmplR.IPWt, SmplR.IPCBM, SmplR.IPQty, SmplR.InnerBarCode, SmplR.InnerBarCodeValue, " & _
                    " ISNULL(SmplR.MPType,'') as MPType,  SmplR.OPDescr, SmplR.OPWt, SmplR.OPCBM, SmplR.OPQty, " & _
                    " SmplR.MstPackBarCode, SmplR.MstPackBarCodeValue, " & _
                    " SmplR.PalletDescr, SmplR.PalletDimn, SmplR.PalletQty, SmplR.PalletCBM, SmplR.PalletWt, SmplR.PalletBarCode, SmplR.PalletBarCodeValue, " & _
                    " SmplR.IPMargin, SmplR.IPNo, SmplR.OPMargin, ISNULL(SmplR.ColorID,'')ColorID " & _
                    " " & _
                    " From SampleRqstHdr SmplR " & _
                    " Left Join ItemMst ItemMst On ItemMst.pRowID = SmplR.ItemID " & _
                    " Left Join GenMst gdSetProd on gdSetProd.pGenRowID = ItemMst.ProdID " & _
                    " left join ItemSetMatrix ItmMat on ItmMat.ItemMstID = ItemMst.pRowID " & _
                    " left join ItemMst itm on itm.pRowID = ItmMat.ItemID " & _
                    " left join GenMst gdProd on gdProd.pGenRowID = ItemMst.ProdID " & _
                    " Where SmplR.pRowID = '" & Trim(strSampleID) & "' And gdSetProd.numVal1 > 0 " & _
                    "                          UNION                      " & _
                    " Select SmplR.pRowID As SetItemID, ItemMst.ItemNo As SetNo, " & _
                    " SmplR.ItemDescr As SetItemDescr, ISNULL(ItemMst.ImageName,'') as SetImageName, " & _
                    " ItemMst.Introby, ItemMst.IntroCode, " & _
                    " gdSetProd.numVal1 As IsSet, gdSetProd.numVal2 As IsSetColor, gdSetProd.numVal3 As IsSetSize, " & _
                    " ISNULL(ItemMst.SizeGroupID,'') As SizeGroupID, ISNULL(ItemMst.UnitID,'') As ItemUnitID, " & _
                    " ISNULL(ItemMst.pRowID,'') As SubItemID, ISNULL(ItemMst.ItemNo,'') As SubItemNo, " & _
                    " ISNULL(SmplR.ItemDescr,'') As SubItemDescr, ISNULL(ItemMst.ImageName,'') as ItemImageName, " & _
                    " '' As ItemMatRowID, 1 As SetQty, " & _
                    " ISNULL(ItemMst.ProdID,'') As ProductID, ISNULL(gdSetProd.chrVal1,'') As ProductUnitID, " & _
                    " ISNULL(gdSetProd.numVal2,0) As IsItemColor, ISNULL(gdSetProd.numVal3,0) As IsItemSize, ISNULL(ItemMst.TnAID, gdSetProd.chrVal2) as TnAID, " & _
                    " SmplR.IDescr, SmplR.IDimn, SmplR.ICBM As CBM, SmplR.IWt As Weight, SmplR.OpWtDescr As WeightUnit, " & _
                    " " & IIf(Val(dtHdr.Rows(0).Item("ContainerSr")) > 0, "SmplR.ItQtyContainer" & Val(dtHdr.Rows(0).Item("ContainerSr")), "0") & " As ItQtyContainer, " & _
                    " SmplR.UPC, SmplR.UPCValue, " & _
                    " SmplR.IPDescr, SmplR.IPDimn, SmplR.IPWt, SmplR.IPCBM, SmplR.IPQty, SmplR.InnerBarCode, SmplR.InnerBarCodeValue, " & _
                    " ISNULL(SmplR.MPType,'') as MPType, SmplR.OPDescr, SmplR.OPWt, SmplR.OPCBM, SmplR.OPQty, " & _
                    " SmplR.MstPackBarCode, SmplR.MstPackBarCodeValue, " & _
                    " SmplR.PalletDescr, SmplR.PalletDimn, SmplR.PalletQty, SmplR.PalletCBM, SmplR.PalletWt, SmplR.PalletBarCode, SmplR.PalletBarCodeValue, " & _
                    " SmplR.IPMargin, SmplR.IPNo, SmplR.OPMargin, ISNULL(SmplR.ColorID,'')ColorID " & _
                    " " & _
                    " From SampleRqstHdr SmplR " & _
                    " Left Join ItemMst ItemMst On ItemMst.pRowID = SmplR.ItemID " & _
                    " Left Join GenMst gdSetProd on gdSetProd.pGenRowID = ItemMst.ProdID " & _
                    " Where SmplR.pRowID = '" & Trim(strSampleID) & "' And gdSetProd.numVal1 = 0 " & _
                    " Order by ItemMatRowID "
            End If
            ' -------------------------------------------------------------------------------------------

            ' -- Get Delivery Dates from the Previous Item of the same PO -------------------------------
            strQry &= "             " & Chr(253) & "            " & _
                " Select DeliveryDt, ExtendedDt, ConfirmDelDt, ISNULL(ShipTargetDt,ConfirmDelDt) As ShipTargetDt, ETD, ExFactory, " & _
                " ISNULL(Hdr.CustomerStoreID,'') as CustomerStoreID, ISNULL(ShipModeID,'') as ShipModeID, " & _
                " ISNULL(gdLoading.MainDescr, '') as PortofLoading, ISNULL(PortofLoadingID, '') as PortofLoadingID,  " & _
                " ISNULL(gdLoading.numVal1,0) As VesselSailOutDayOfWeek, ISNULL(gdLoading.numVal2,0) As CutOffDays, " & _
                " ISNULL(gdDischarge.MainDescr, '') as PortofDischarge, ISNULL(PortofDischargeID, '') as PortofDischargeID, Destination, " & _
                " ISNULL(Hdr.ColorID,'') As ColorID, ISNULL(GenMst.MainDescr,'') As ColorDescr, " & _
                " Hdr.InDCDate, Hdr.InStoreDate " & _
                " From POItemHdr Hdr " & _
                " Left Join GenMst gdLoading On gdLoading.pGenRowID = Hdr.PortofLoadingID " & _
                " Left Join GenMst gdDischarge On gdDischarge.pGenRowID = Hdr.PortofDischargeID " & _
                " Left join GenMst On GenMst.pGenRowID = Hdr.ColorID And GenMst.GenID = '010' " & _
                " Where Hdr.POID = '" & Trim(strHdrID) & "' " & _
                "   And Hdr.pRowID = (Select Max(Sub.pRowID) From POItemHdr Sub Where Sub.POID = Hdr.POID) "
            ' -------------------------------------------------------------------------------------------

            ' -- Get Customer Item Reference from any Previous PO ---------------------------------------
            strQry &= "             " & Chr(253) & "            " & _
                " Select Hdr.CustomerItemRef, Hdr.CustomerItemRef2, Hdr.VendorItemRef, Hdr.CustomerItemDescr, " & _
                " " & _
                " Hdr.IDescr, Hdr.IDimn, Hdr.CBM, Hdr.Weight, Hdr.WeightUnit, Hdr.ItQtyContainer, Hdr.BarCodeCaption, Hdr.UPCNo, " & _
                " Hdr.IPDescr, Hdr.IPDimn, Hdr.IPCBM, Hdr.IPWt, Hdr.IPQty, Hdr.InnerBarCode, Hdr.InnerBarCodeValue, " & _
                " ISNULL(Hdr.MPType,'') as MPType, Hdr.OPDescr, Hdr.OPCBM, Hdr.OPWt, Hdr.OPQty, Hdr.MstPackBarCode, Hdr.MstPackBarCodeValue, " & _
                " Hdr.PalletDescr, Hdr.PalletDimn, Hdr.PalletCBM, Hdr.PalletWt, Hdr.PalletQty, Hdr.PalletBarCode, Hdr.PalletBarCodeValue, " & _
                " " & _
                " Hdr.Price, Hdr.PurPrice, Hdr.LDP, Hdr.CommissionCustomerPage, Hdr.CommissionVendorPage, " & _
                " ISNULL(POHdr.CurrencyID,'') As CurrencyID, ISNULL(POHdr.PurCurrencyID,'') As PurCurrencyID " & _
                " From POItemHdr Hdr " & _
                " Inner Join POHdr On POHdr.pRowID = Hdr.POID " & _
                " Where Hdr.ItemID = '" & Trim(strItemID) & "' " & _
                "   And Hdr.ItemID is not Null " & _
                "   And POHdr.CustomerID = '" & Trim(dtHdr.Rows(0).Item("CustomerID")) & "' " & _
                "   And POHdr.VendorID = '" & Trim(dtHdr.Rows(0).Item("VendorID")) & "' " & _
                " Order by ISNULL(POHdr.BuyerPODt, POHdr.ReciptDate) Desc, Hdr.pRowID Desc, Hdr.RecDt Desc "
            ' -------------------------------------------------------------------------------------------

            If Trim(strSampleID) = "" Then
                ' --Get Customer Item Reference from Last Approved Sample Request --------------------------
                strQry &= "             " & Chr(253) & "            " & _
                    " Select ISNULL(SR.CustRefNo,'') As CustRefNo, ISNULL(SR.CustRefNo2,'') As CustRefNo2, ISNULL(SR.VenRefNo,'') As VenRefNo, " & _
                    " SR.ItemDescr, " & _
                    " ISNULL(sRate.QuotedPrice, 0) as RQuotedPrice, ISNULL(SR.CurrencyID,'') as CurrencyID, " & _
                    " SR.UPCValue As UPCNo, SR.UPC As BarCodeCaption " & _
                    " From SampleRqstHdr SR " & _
                    " Left Join SampleRqstRate sRate on sRate.pRowID = SR.SRRateRowID " & _
                    " Where SR.Status = '20' " & _
                    " And SR.ItemID = '" & Trim(strItemID) & "' " & _
                    "   And SR.CustomerID = '" & Trim(dtHdr.Rows(0).Item("CustomerID")) & "' " & _
                    "   And SR.VendorID = '" & Trim(dtHdr.Rows(0).Item("VendorID")) & "' " & _
                    " Order by SR.RqstDt Desc "
                ' -------------------------------------------------------------------------------------------
            Else
                ' --  Get Customer Item Reference from Sample Request --------------------------
                strQry &= "             " & Chr(253) & "            " & _
                    " Select ISNULL(SR.CustRefNo,'') As CustRefNo, ISNULL(SR.CustRefNo2,'') As CustRefNo2, ISNULL(SR.VenRefNo,'') As VenRefNo, " & _
                    " Sr.ItemDescr, SR.UPCValue As UPCNo, SR.UPC As BarCodeCaption " & _
                    " From SampleRqstHdr SR " & _
                    " Where SR.pRowID = '" & Trim(strSampleID) & "' " & _
                    "   And SR.CustomerID = '" & Trim(dtHdr.Rows(0).Item("CustomerID")) & "' " & _
                    "   And SR.VendorID = '" & Trim(dtHdr.Rows(0).Item("VendorID")) & "' " & _
                    " Order by SR.RqstDt Desc "
                ' -------------------------------------------------------------------------------------------
            End If
            DataSet = CommonFxn.GetData(strQry)
            dtItem = DataSet.Tables(0)
            dtDelDate = DataSet.Tables(1)
            dtLastPO = DataSet.Tables(2)
            dtLastSR = DataSet.Tables(3)
            ' ===========================================================================================

            ' ======= Set PO Item Header ================================================================
            If dtItem.Rows.Count > 0 Then
                dtItemHdr.Rows(0).Item("ItemID") = Trim(dtItem.Rows(0).Item("SetItemID"))
                dtItemHdr.Rows(0).Item("ItemSet") = FrontObject.removeZeros(dtItem.Rows(0).Item("SetNo"), 2)
                dtItemHdr.Rows(0).Item("ItemNo") = Trim(dtItem.Rows(0).Item("SetNo"))
                dtItemHdr.Rows(0).Item("ItemDescr") = Trim(dtItem.Rows(0).Item("SetItemDescr"))
                dtItemHdr.Rows(0).Item("CustomerItemDescr") = Trim(dtItem.Rows(0).Item("SetItemDescr"))

                If Trim(dtItem.Rows(0).Item("IntroCode")) <> "" Then
                    If dtItem.Rows(0).Item("Introby") = 2 Then       ' Vendor
                        dtItemHdr.Rows(0).Item("VendorItemRef") = Trim(dtItem.Rows(0).Item("IntroCode"))
                    Else ''If dtItem.Rows(0).Item("Introby") = 1 Then
                        dtItemHdr.Rows(0).Item("CustomerItemRef") = Trim(dtItem.Rows(0).Item("IntroCode"))
                    End If
                End If

                dtItemHdr.Rows(0).Item("ProductID") = dtItem.Rows(0).Item("ProductID")
                If Trim(dtItem.Rows(0).Item("ProductUnitID")) <> "" Then dtItemHdr.Rows(0).Item("UnitID") = dtItem.Rows(0).Item("ProductUnitID")
                If Trim(dtItem.Rows(0).Item("ItemUnitID")) <> "" Then dtItemHdr.Rows(0).Item("UnitID") = dtItem.Rows(0).Item("ItemUnitID")
                dtItemHdr.Rows(0).Item("IsSet") = dtItem.Rows(0).Item("IsSet")
                dtItemHdr.Rows(0).Item("IsColor") = dtItem.Rows(0).Item("IsSetColor")
                dtItemHdr.Rows(0).Item("IsSize") = dtItem.Rows(0).Item("IsSetSize")
                dtItemHdr.Rows(0).Item("SizeGroupID") = Trim(dtItem.Rows(0).Item("SizeGroupID"))

                dtItemHdr.Rows(0).Item("IDescr") = Trim(dtItem.Rows(0).Item("IDescr"))
                dtItemHdr.Rows(0).Item("IDimn") = Trim(dtItem.Rows(0).Item("IDimn"))
                dtItemHdr.Rows(0).Item("CBM") = Val(dtItem.Rows(0).Item("CBM"))
                dtItemHdr.Rows(0).Item("Weight") = Val(dtItem.Rows(0).Item("Weight"))
                dtItemHdr.Rows(0).Item("WeightUnit") = Val(dtItem.Rows(0).Item("WeightUnit"))
                dtItemHdr.Rows(0).Item("ItQtyContainer") = Val(dtItem.Rows(0).Item("ItQtyContainer"))
                dtItemHdr.Rows(0).Item("BarCodeCaption") = Trim(dtItem.Rows(0).Item("UPC"))
                dtItemHdr.Rows(0).Item("UPCNo") = Trim(dtItem.Rows(0).Item("UPCValue"))

                dtItemHdr.Rows(0).Item("IPDescr") = Trim(dtItem.Rows(0).Item("IPDescr"))
                dtItemHdr.Rows(0).Item("IPDimn") = Trim(dtItem.Rows(0).Item("IPDimn"))
                dtItemHdr.Rows(0).Item("IPWt") = Val(dtItem.Rows(0).Item("IPWt"))
                dtItemHdr.Rows(0).Item("IPCBM") = Val(dtItem.Rows(0).Item("IPCBM"))
                dtItemHdr.Rows(0).Item("IPQty") = Val(dtItem.Rows(0).Item("IPQty"))
                dtItemHdr.Rows(0).Item("InnerBarCode") = Trim(dtItem.Rows(0).Item("InnerBarCode"))
                dtItemHdr.Rows(0).Item("InnerBarCodeValue") = Trim(dtItem.Rows(0).Item("InnerBarCodeValue"))

                dtItemHdr.Rows(0).Item("OPDescr") = Trim(dtItem.Rows(0).Item("OPDescr"))
                dtItemHdr.Rows(0).Item("OPWt") = Val(dtItem.Rows(0).Item("OPWt"))
                dtItemHdr.Rows(0).Item("OPCBM") = Val(dtItem.Rows(0).Item("OPCBM"))
                dtItemHdr.Rows(0).Item("OPQty") = Val(dtItem.Rows(0).Item("OPQty"))
                dtItemHdr.Rows(0).Item("MPType") = Trim(dtItem.Rows(0).Item("MPType"))
                dtItemHdr.Rows(0).Item("MstPackBarCode") = Trim(dtItem.Rows(0).Item("MstPackBarCode"))
                dtItemHdr.Rows(0).Item("MstPackBarCodeValue") = Trim(dtItem.Rows(0).Item("MstPackBarCodeValue"))

                dtItemHdr.Rows(0).Item("PalletDescr") = Trim(dtItem.Rows(0).Item("PalletDescr"))
                dtItemHdr.Rows(0).Item("PalletDimn") = Trim(dtItem.Rows(0).Item("PalletDimn"))
                dtItemHdr.Rows(0).Item("PalletWt") = Val(dtItem.Rows(0).Item("PalletWt"))
                dtItemHdr.Rows(0).Item("PalletCBM") = Val(dtItem.Rows(0).Item("PalletCBM"))
                dtItemHdr.Rows(0).Item("PalletQty") = Val(dtItem.Rows(0).Item("PalletQty"))
                dtItemHdr.Rows(0).Item("PalletBarCode") = Trim(dtItem.Rows(0).Item("PalletBarCode"))
                dtItemHdr.Rows(0).Item("PalletBarCodeValue") = Trim(dtItem.Rows(0).Item("PalletBarCodeValue"))

                ' Get Commission %age
                If blnCommissionSetting Then    ' For Indian Inc
                    Dim CommSetting = GetCommissionSetting(strHdrID, 0)
                    Dim arr = Split(CommSetting, "|")
                    If arr.Length > 2 Then
                        dtItemHdr.Rows(0).Item("CommissionCustomerPage") = arr(0)
                        dtItemHdr.Rows(0).Item("CustomerComAmtType") = arr(1)
                        dtItemHdr.Rows(0).Item("CommSettingType") = arr(2)
                        If arr.Length > 4 Then
                            dtItemHdr.Rows(0).Item("DCPage") = arr(3)
                            dtItemHdr.Rows(0).Item("PMPage") = arr(4)
                        End If
                    Else
                        dtItemHdr.Rows(0).Item("CommissionCustomerPage") = POFxn.GetCommissionPage("01", dtHdr.Rows(0).Item("CustomerID"), dtHdr.Rows(0).Item("DeptID"), dtItem.Rows(intLoop).Item("ProductID"))
                    End If
                Else
                    dtItemHdr.Rows(0).Item("CommissionCustomerPage") = POFxn.GetCommissionPage("01", dtHdr.Rows(0).Item("CustomerID"), dtHdr.Rows(0).Item("DeptID"), dtItem.Rows(intLoop).Item("ProductID"))
                End If

                dtItemHdr.Rows(0).Item("CommissionVendorPage") = POFxn.GetCommissionPage("02", dtHdr.Rows(0).Item("VendorID"), "", dtItem.Rows(intLoop).Item("ProductID"))

                dtItemHdr.Rows(0).Item("IPMargin") = Trim(dtItem.Rows(0).Item("IPMargin"))
                dtItemHdr.Rows(0).Item("IPNo") = Trim(dtItem.Rows(0).Item("IPNo"))
                dtItemHdr.Rows(0).Item("OPMargin") = Trim(dtItem.Rows(0).Item("OPMargin"))
            End If

            ' Pull From Same PO, Previous Item
            If dtDelDate.Rows.Count > 0 Then
                dtItemHdr.Rows(0).Item("CustomerStoreID") = dtDelDate.Rows(0).Item("CustomerStoreID")
                dtItemHdr.Rows(0).Item("ShipModeID") = dtDelDate.Rows(0).Item("ShipModeID")
                dtItemHdr.Rows(0).Item("ExFactory") = dtDelDate.Rows(0).Item("ExFactory")
                dtItemHdr.Rows(0).Item("DeliveryDt") = dtDelDate.Rows(0).Item("DeliveryDt")
                dtItemHdr.Rows(0).Item("ConfirmDelDt") = dtDelDate.Rows(0).Item("ConfirmDelDt")
                dtItemHdr.Rows(0).Item("ShipTargetDt") = dtDelDate.Rows(0).Item("ShipTargetDt")
                dtItemHdr.Rows(0).Item("ETD") = dtDelDate.Rows(0).Item("ETD")
                dtItemHdr.Rows(0).Item("ExtendedDt") = dtDelDate.Rows(0).Item("ExtendedDt")
                dtItemHdr.Rows(0).Item("InDCDate") = dtDelDate.Rows(0).Item("InDCDate")
                dtItemHdr.Rows(0).Item("InStoreDate") = dtDelDate.Rows(0).Item("InStoreDate")
                dtItemHdr.Rows(0).Item("PortofLoading") = Trim(dtDelDate.Rows(0).Item("PortofLoading"))
                dtItemHdr.Rows(0).Item("PortofLoadingID") = Trim(dtDelDate.Rows(0).Item("PortofLoadingID"))
                dtItemHdr.Rows(0).Item("VesselSailOutDayOfWeek") = Val(dtDelDate.Rows(0).Item("VesselSailOutDayOfWeek"))
                dtItemHdr.Rows(0).Item("CutOffDays") = Val(dtDelDate.Rows(0).Item("CutOffDays"))
                dtItemHdr.Rows(0).Item("PortofDischargeID") = Trim(dtDelDate.Rows(0).Item("PortofDischargeID"))
                dtItemHdr.Rows(0).Item("PortofDischarge") = Trim(dtDelDate.Rows(0).Item("PortofDischarge"))
                dtItemHdr.Rows(0).Item("Destination") = Trim(dtDelDate.Rows(0).Item("Destination"))
            End If

            ' Pull From Any PO
            If dtLastPO.Rows.Count > 0 Then
                If Trim(dtLastPO.Rows(0).Item("CustomerItemRef")) <> "" Then dtItemHdr.Rows(0).Item("CustomerItemRef") = Trim(dtLastPO.Rows(0).Item("CustomerItemRef"))
                If Trim(dtLastPO.Rows(0).Item("CustomerItemRef2")) <> "" Then dtItemHdr.Rows(0).Item("CustomerItemRef2") = Trim(dtLastPO.Rows(0).Item("CustomerItemRef2"))
                If Trim(dtLastPO.Rows(0).Item("CustomerItemDescr")) <> "" Then dtItemHdr.Rows(0).Item("CustomerItemDescr") = Trim(dtLastPO.Rows(0).Item("CustomerItemDescr"))
                If Trim(dtLastPO.Rows(0).Item("VendorItemRef")) <> "" Then dtItemHdr.Rows(0).Item("VendorItemRef") = Trim(dtLastPO.Rows(0).Item("VendorItemRef"))
                If Trim(dtItemHdr.Rows(0).Item("UPCNo")) = "" Then
                    dtItemHdr.Rows(0).Item("BarCodeCaption") = Trim(dtLastPO.Rows(0).Item("BarCodeCaption"))
                    dtItemHdr.Rows(0).Item("UPCNo") = Trim(dtLastPO.Rows(0).Item("UPCNo"))
                End If

                If Trim(dtLastPO.Rows(0).Item("CurrencyID")) = Trim(dtHdr.Rows(0).Item("CurrencyID")) Then
                    dtItemHdr.Rows(0).Item("LDP") = dtLastPO.Rows(0).Item("LDP")
                    dtItemHdr.Rows(0).Item("Price") = dtLastPO.Rows(0).Item("Price")
                End If
                If Trim(dtLastPO.Rows(0).Item("PurCurrencyID")) = Trim(dtHdr.Rows(0).Item("PurCurrencyID")) Then
                    dtItemHdr.Rows(0).Item("PurPrice") = dtLastPO.Rows(0).Item("PurPrice")
                End If


                '' '' NT do it on 19 Dec 2011 for if commission is 0 in last po
                ' ''If Val(dtLastPO.Rows(0).Item("CommissionCustomerPage")) <> 0 Then
                ' ''    dtItemHdr.Rows(0).Item("CommissionCustomerPage") = dtLastPO.Rows(0).Item("CommissionCustomerPage")
                ' ''End If

                ' ''If Val(dtLastPO.Rows(0).Item("CommissionVendorPage")) <> 0 Then
                ' ''    dtItemHdr.Rows(0).Item("CommissionVendorPage") = dtLastPO.Rows(0).Item("CommissionVendorPage")
                ' ''End If

                '' ''dtItemHdr.Rows(0).Item("CommissionCustomerPage") = dtLastPO.Rows(0).Item("CommissionCustomerPage")
                '' ''dtItemHdr.Rows(0).Item("CommissionVendorPage") = dtLastPO.Rows(0).Item("CommissionVendorPage")

                '' ''End  NT do it on 19 Dec 2011 for if commission is 0 in last po

                ' --  Load Lostic Details from Last PO -----------------------------------------
                If Trim(strSampleID) = "" Then
                    dtItemHdr.Rows(0).Item("IDescr") = Trim(dtLastPO.Rows(0).Item("IDescr"))
                    dtItemHdr.Rows(0).Item("IDimn") = Trim(dtLastPO.Rows(0).Item("IDimn"))
                    dtItemHdr.Rows(0).Item("CBM") = Val(dtLastPO.Rows(0).Item("CBM"))
                    dtItemHdr.Rows(0).Item("Weight") = Val(dtLastPO.Rows(0).Item("Weight"))
                    dtItemHdr.Rows(0).Item("WeightUnit") = Val(dtLastPO.Rows(0).Item("WeightUnit"))
                    dtItemHdr.Rows(0).Item("ItQtyContainer") = Val(dtLastPO.Rows(0).Item("ItQtyContainer"))
                    dtItemHdr.Rows(0).Item("BarCodeCaption") = Trim(dtLastPO.Rows(0).Item("BarCodeCaption"))
                    dtItemHdr.Rows(0).Item("UPCNo") = Trim(dtLastPO.Rows(0).Item("UPCNo"))

                    dtItemHdr.Rows(0).Item("IPDescr") = Trim(dtLastPO.Rows(0).Item("IPDescr"))
                    dtItemHdr.Rows(0).Item("IPDimn") = Trim(dtLastPO.Rows(0).Item("IPDimn"))
                    dtItemHdr.Rows(0).Item("IPCBM") = Val(dtLastPO.Rows(0).Item("IPCBM"))
                    dtItemHdr.Rows(0).Item("IPWt") = Val(dtLastPO.Rows(0).Item("IPWt"))
                    dtItemHdr.Rows(0).Item("IPQty") = Val(dtLastPO.Rows(0).Item("IPQty"))
                    dtItemHdr.Rows(0).Item("InnerBarCode") = Trim(dtLastPO.Rows(0).Item("InnerBarCode"))
                    dtItemHdr.Rows(0).Item("InnerBarCodeValue") = Trim(dtLastPO.Rows(0).Item("InnerBarCodeValue"))

                    dtItemHdr.Rows(0).Item("MPType") = Trim(dtLastPO.Rows(0).Item("MPType"))
                    dtItemHdr.Rows(0).Item("OPDescr") = Trim(dtLastPO.Rows(0).Item("OPDescr"))
                    dtItemHdr.Rows(0).Item("OPCBM") = Val(dtLastPO.Rows(0).Item("OPCBM"))
                    dtItemHdr.Rows(0).Item("OPWt") = Val(dtLastPO.Rows(0).Item("OPWt"))
                    dtItemHdr.Rows(0).Item("OPQty") = Val(dtLastPO.Rows(0).Item("OPQty"))
                    dtItemHdr.Rows(0).Item("MstPackBarCode") = Trim(dtLastPO.Rows(0).Item("MstPackBarCode"))
                    dtItemHdr.Rows(0).Item("MstPackBarCodeValue") = Trim(dtLastPO.Rows(0).Item("MstPackBarCodeValue"))

                    dtItemHdr.Rows(0).Item("PalletDescr") = Trim(dtLastPO.Rows(0).Item("PalletDescr"))
                    dtItemHdr.Rows(0).Item("PalletDimn") = Trim(dtLastPO.Rows(0).Item("PalletDimn"))
                    dtItemHdr.Rows(0).Item("PalletCBM") = Val(dtLastPO.Rows(0).Item("PalletCBM"))
                    dtItemHdr.Rows(0).Item("PalletWt") = Val(dtLastPO.Rows(0).Item("PalletWt"))
                    dtItemHdr.Rows(0).Item("PalletQty") = Val(dtLastPO.Rows(0).Item("PalletQty"))
                    dtItemHdr.Rows(0).Item("PalletBarCode") = Trim(dtLastPO.Rows(0).Item("PalletBarCode"))
                    dtItemHdr.Rows(0).Item("PalletBarCodeValue") = Trim(dtLastPO.Rows(0).Item("PalletBarCodeValue"))
                End If
                ' -------------------------------------------------------------------------------------------
            Else
                ' Pull From Sample Request
                If dtLastSR.Rows.Count > 0 Then
                    If Trim(dtLastSR.Rows(0).Item("CustRefNo")) <> "" Then dtItemHdr.Rows(0).Item("CustomerItemRef") = Trim(dtLastSR.Rows(0).Item("CustRefNo"))
                    If Trim(dtLastSR.Rows(0).Item("CustRefNo2")) <> "" Then dtItemHdr.Rows(0).Item("CustomerItemRef2") = Trim(dtLastSR.Rows(0).Item("CustRefNo2"))
                    If Trim(dtLastSR.Rows(0).Item("ItemDescr")) <> "" Then dtItemHdr.Rows(0).Item("CustomerItemDescr") = Trim(dtLastSR.Rows(0).Item("ItemDescr"))
                    If Trim(dtLastSR.Rows(0).Item("VenRefNo")) <> "" Then dtItemHdr.Rows(0).Item("VendorItemRef") = Trim(dtLastSR.Rows(0).Item("VenRefNo"))
                    If Trim(dtItemHdr.Rows(0).Item("UPCNo")) = "" Then
                        dtItemHdr.Rows(0).Item("BarCodeCaption") = Trim(dtLastSR.Rows(0).Item("BarCodeCaption"))
                        dtItemHdr.Rows(0).Item("UPCNo") = Trim(dtLastSR.Rows(0).Item("UPCNo"))
                    End If
                    'If Trim(dtLastSR.Rows(0).Item("CurrencyID")) = Trim(dtHdr.Rows(0).Item("CurrencyID")) Then
                    '    dtItemHdr.Rows(0).Item("Price") = dtLastSR.Rows(0).Item("RQuotedPrice")
                    'End If
                End If
            End If
            'Get Color From Sample
            'Color Wise Style Cutomization For GMAX by DK(24-JUL-15)
            If strSampleID <> "" And Not blnColorWiseStyle Then
                strColorID = Trim(dtItem.Rows(0)("ColorID"))
            End If
            ' Get Color, If applicable
            dtItemHdr.Rows(0).Item("ColorID") = Trim(strColorID)
            If dtItemHdr.Rows(0).Item("IsColor") = 1 And Trim(strColorID) <> "" Then
                dtItemHdr.Rows(0).Item("ColorDescr") = FrontObject.RetrieveInfo("GenMst", "GenID='010' And pGenRowID ='" & strColorID & "'", "MainDescr")
            End If
            ' ===========================================================================================

            ' ======= Check if Item is Repeat ===========================================================
            strQry = " Select (Select Count(AnyPOItemHdr.pRowID) " & _
                "   From POItemHdr AnyPOItemHdr " & _
                "   Inner Join POHdr AnyPOHdr on AnyPOHdr.pRowID = AnyPOItemHdr.POID " & _
                "   Where AnyPOHdr.CustomerID = POHdr.CustomerID And AnyPOItemHdr.CustomerItemRef <> '' " & _
                "           And AnyPOItemHdr.CustomerItemRef = '" & Replace(Trim(dtItemHdr.Rows(0).Item("CustomerItemRef")), "'", "''") & "' " & _
                "    And DateDiff(d, ISNULL(AnyPOHdr.ReciptDate, AnyPOHdr.recAddDt), ISNULL(POHdr.ReciptDate, POHdr.recAddDt) ) > 0 " & _
                " " & IIf(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~81") > 0, " And ISNULL(AnyPOHdr.VendorID,'') = ISNULL(POHdr.VendorID,'') ", "") & _
                " And AnyPOHdr.pRowID <> POHdr.pRowID) " & _
                " From POHdr " & _
                " Where POHdr.pRowID = '" & Trim(strHdrID) & "' "
            Dstemp = CommonFxn.GetData(strQry)
            dtItemHdr.Rows(0).Item("ItemRepeat") = Dstemp.Tables(0).Rows(0).Item(0)
            ' ===========================================================================================

            ' ======= Get Port of Loading From the Vendor ===============================================
            If Trim(dtItemHdr.Rows(0).Item("PortofLoadingID")) = "" Then
                strQry = " Select vAdd.PortofDischargeID as PortOfLoadingID, ISNULL(gdPortOfLoading.MainDescr,'') as PortOfLoading, " & _
                    " ISNULL(gdPortOfLoading.numVal1,0) As VesselSailOutDayOfWeek, ISNULL(gdPortOfLoading.numVal2,0) As CutOffDays " & _
                    " From AssoAddress vAdd " & _
                    " Inner join GenMst gdPortOfLoading on gdPortOfLoading.GenID = '177' And gdPortOfLoading.pGenRowID = vAdd.PortofDischargeID " & _
                    " Where vAdd.AssoMainID = '02' And vAdd.AssoID = '" & Trim(dtHdr.Rows(0).Item("VendorID")) & "' And vAdd.AddrType = '01' "
                Dstemp = CommonFxn.GetData(strQry)
                If Dstemp.Tables(0).Rows.Count > 0 Then
                    dtItemHdr.Rows(0).Item("PortofLoadingID") = Trim(Dstemp.Tables(0).Rows(0).Item("PortOfLoadingID"))
                    dtItemHdr.Rows(0).Item("PortofLoading") = Trim(Dstemp.Tables(0).Rows(0).Item("PortOfLoading"))
                    dtItemHdr.Rows(0).Item("VesselSailOutDayOfWeek") = Val(Dstemp.Tables(0).Rows(0).Item("VesselSailOutDayOfWeek"))
                    dtItemHdr.Rows(0).Item("CutOffDays") = Val(Dstemp.Tables(0).Rows(0).Item("CutOffDays"))
                End If
            End If
            ' ===========================================================================================

            ' ======= Get Port of Discharge from the Customer (or Ship To) ==============================
            If Trim(dtItemHdr.Rows(0).Item("PortofDischargeID")) = "" Then
                strQry = " Select vAdd.PortofDischargeID as PortofDischargeID, ISNULL(gdPortOfLoading.MainDescr,'') as PortofDischarge " & _
                    " From AssoAddress vAdd " & _
                    " Inner join GenMst gdPortOfLoading on gdPortOfLoading.GenID = '177' And gdPortOfLoading.pGenRowID = vAdd.PortofDischargeID " & _
                    " Where vAdd.AssoMainID = '01' "
                If Trim(dtHdr.Rows(0).Item("ShipToID")) = "" Then
                    strQry &= " And vAdd.AssoID = '" & Trim(dtHdr.Rows(0).Item("CustomerID")) & "' And vAdd.AddrType = '01' "
                Else
                    strQry &= " And vAdd.pRowID = '" & Trim(dtHdr.Rows(0).Item("ShipToID")) & "'"
                End If
                Dstemp = CommonFxn.GetData(strQry)
                If Dstemp.Tables(0).Rows.Count > 0 Then
                    dtItemHdr.Rows(0).Item("PortofDischargeID") = Dstemp.Tables(0).Rows(0).Item("PortofDischargeID")
                    dtItemHdr.Rows(0).Item("PortofDischarge") = Dstemp.Tables(0).Rows(0).Item("PortofDischarge")
                    dtItemHdr.Rows(0).Item("Destination") = Dstemp.Tables(0).Rows(0).Item("PortofDischarge")
                End If
            End If
            ' ===========================================================================================

            ' ======= Set PO Item Details ===============================================================
            For intLoop = 0 To dtItem.Rows.Count - 1
                Ndr = dtItemDtl.NewRow()
                Ndr.Item("pRowID") = "New" & intLoop
                Ndr.Item("QtySet") = 1
                Ndr.Item("ItemPrice") = 0
                Ndr.Item("OrderQty") = 0
                Ndr.Item("QCQty") = 0
                Ndr.Item("recDirty") = 0
                Ndr.Item("ItemID") = ""
                Ndr.Item("ItemNo") = ""
                Ndr.Item("ItemDescr") = ""
                Ndr.Item("ItemImageName") = ""
                Ndr.Item("TnAID") = ""
                Ndr.Item("IsColor") = 0
                Ndr.Item("IsSize") = 0
                Ndr.Item("ColorID") = ""
                Ndr.Item("ColorDescr") = ""
                Ndr.Item("DefaultSizeID") = ""

                If dtItem.Rows.Count > 0 Then
                    Ndr.Item("ItemID") = Trim(dtItem.Rows(intLoop).Item("SubItemID"))
                    Ndr.Item("ItemNo") = Trim(dtItem.Rows(intLoop).Item("SubItemNo"))
                    Ndr.Item("ItemDescr") = Trim(dtItem.Rows(intLoop).Item("SubItemDescr"))
                    Ndr.Item("ItemImageName") = Trim(dtItem.Rows(intLoop).Item("ItemImageName"))
                    Ndr.Item("IsColor") = dtItem.Rows(intLoop).Item("IsItemColor")
                    Ndr.Item("IsSize") = dtItem.Rows(intLoop).Item("IsItemSize")
                    Ndr.Item("TnAID") = Trim(dtItem.Rows(intLoop).Item("TnAID"))
                    Ndr.Item("QtySet") = dtItem.Rows(intLoop).Item("SetQty")
                    Ndr.Item("OrderQty") = dtItem.Rows(intLoop).Item("SetQty")
                    Ndr.Item("ProductID") = dtItem.Rows(0).Item("ProductID")
                End If

                ' Get Color, If applicable
                Ndr.Item("ColorID") = Trim(strColorID)
                If Ndr.Item("IsColor") = 1 And Trim(strColorID) <> "" Then
                    Ndr.Item("ColorDescr") = FrontObject.RetrieveInfo("GenMst", "GenID='010' And pGenRowID ='" & strColorID & "'", "MainDescr")
                End If

                Ndr.Item("POTnAMessage") = ""
                dtItemDtl.Rows.Add(Ndr)

                ' -- Set Item Size Matrix Details -----------------
                If dtItemHdr.Rows(0).Item("IsSet") > 0 And dtItemDtl.Rows(intLoop).Item("IsSize") > 0 Then
                    LoadItemSizeMatrix(dtItemHdr.Rows(0).Item("ItemID"), dtItemDtl.Rows(intLoop).Item("ItemID"), dtItemDtl.Rows(intLoop).Item("pRowID"))
                End If
                ' -------------------------------------------------
            Next
            ' ===========================================================================================

        End Sub
        Private Function GetLastPO_OrderType() As Int32
            ' ======= Check if Last PO was Promotional ==================================================
            strQry = " Select OrderType = ISNULL((Select Top 1 AnyPOHdr.OrderType " & _
                "                           From POItemHdr AnyPOItemHdr " & _
                "                           Inner Join POHdr AnyPOHdr on AnyPOHdr.pRowID = AnyPOItemHdr.POID " & _
                "                           Where AnyPOHdr.CustomerID = POHdr.CustomerID And AnyPOItemHdr.CustomerItemRef <> '' " & _
                "                               And AnyPOItemHdr.CustomerItemRef = '" & Replace(Trim(dtItemHdr.Rows(0).Item("CustomerItemRef")), "'", "''") & "' " & _
                "                               And DateDiff(d, ISNULL(AnyPOHdr.ReciptDate, AnyPOHdr.recAddDt), ISNULL(POHdr.ReciptDate, POHdr.recAddDt) ) > 0 " & _
                "                               And AnyPOHdr.pRowID <> POHdr.pRowID " & _
                "                           Order by ISNULL(AnyPOHdr.ReciptDate, AnyPOHdr.recAddDt) Desc " & _
                "                           ),0) " & _
                " From POHdr " & _
                " Where POHdr.pRowID = '" & Trim(strHdrID) & "' "
            Dstemp = CommonFxn.GetData(strQry)
            If Dstemp Is Nothing OrElse Dstemp.Tables.Count < 1 OrElse Dstemp.Tables(0).Rows.Count < 1 Then Return -1
            Return CInt(Dstemp.Tables(0).Rows(0).Item("OrderType"))
            ' ===========================================================================================
        End Function

        Private Sub LoadItemSizeMatrix(ByVal strSetID As String, ByVal strItemID As String, ByVal strItemMatrixRowID As String)
            Dim intCount As Integer
            Dim ds As DataSet
            Dim newDR As DataRow
            If dtItemHdr.Rows(0).Item("IsSet") = 0 Or Trim(strSetID) = "" Or Trim(strItemID) = "" Or Trim(strItemMatrixRowID) = "" Then Exit Sub

            strQry = " Select ISNULL(ssm.SetSizeID,'') As SetSizeID, ssm.ItemSizeID " & _
                " From ItemSetSizeMatrix ssm " & _
                " Inner Join ItemSetMatrix iMat on iMat.pRowID = ssm.ItemMatrixRowID " & _
                " Where ssm.SetID = '" & Trim(strSetID) & "' And iMat.ItemID = '" & Trim(strItemID) & "' "
            ds = CommonFxn.GetData(strQry)
            For intCount = 0 To ds.Tables(0).Rows.Count - 1
                newDR = dtItemSizeMatrix.NewRow()
                newDR("POItemDtlID") = Trim(strItemMatrixRowID)
                newDR("SetSizeID") = Trim(ds.Tables(0).Rows(intCount).Item("SetSizeID"))
                newDR("ItemSizeID") = Trim(ds.Tables(0).Rows(intCount).Item("ItemSizeID"))
                dtItemSizeMatrix.Rows.Add(newDR)

            Next
        End Sub
#End Region

#Region " Display Data "
#Region " Display PO Header "
        Public Sub DisplayPOHeader()
            Dim strStatusValue, strStatusValue2, strToolTip As String

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "POHeader")

            ' ====== PO Header ======================================================================================
            ' --------- Customer, Buyer PO No., & Buyer PO Date -------------------------------------
            Response.Write("<tr height='22px' id='exPOHeaderNot' name='exPOHeaderNot' " _
                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "none", "") & "'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop BorderLeft'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                " onclick='ShowTree(" & Chr(34) & "POHeader" & Chr(34) & ", true)' " & _
                " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                        & "/sysImages/plus.gif' " & _
                " name='exImgPOHeader' id='exImgPOHeader' />")
            Response.Write("</td>")

            Response.Write("<td nowrap width='49%' colspan='5' valign='middle' class='BorderRight BorderTop questext2'>")
            strStatusValue2 = IIf(blnShowCustomer, dtHdr.Rows(0).Item("Customer"), dtHdr.Rows(0).Item("CompanyName"))
            strStatusValue = "&nbsp;" & IIf(blnShowCustomer, dtHdr.Rows(0).Item("Customer"), dtHdr.Rows(0).Item("CompanyName")) & "," _
                & "&nbsp;" & IIf(blnShowVendor, dtHdr.Rows(0).Item("Vendor"), dtHdr.Rows(0).Item("CompanyName")) & ""
            Response.Write("<a class='questions' href='javascript:ShowTree(" & Chr(34) & "POHeader" & Chr(34) & ", true)'>" & strStatusValue & "</a></td>")

            Response.Write("<td width='2%' nowrap  valign='middle' class='BorderRight BorderTop questext2'>")
            If Trim(dtHdr.Rows(0).Item("BuyerPONo")) <> "" Then
                Response.Write("&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " No.&nbsp;")
            Else
                Response.Write("&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypeID) < 50, "72~21~21", "72~31~31"))) & "&nbsp;")
            End If
            Response.Write("</td>")

            Response.Write("<td width='28%' nowrap  valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "BPO" & Chr(34) & "," & Chr(34) & dtHdr.Rows(0).Item("pRowID") & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & ")' class='questions Bold'>")
            If Trim(dtHdr.Rows(0).Item("BuyerPONo")) <> "" Then
                Response.Write(Trim(dtHdr.Rows(0).Item("BuyerPONo")))
            Else
                Response.Write(Trim(dtHdr.Rows(0).Item("IIPONo")))
            End If
            Response.Write("</a>")
            strStatusValue = IIf(dtHdr.Rows(0).Item("Status") = "65", "Closed", IIf(dtHdr.Rows(0).Item("Status") = "50", "Cancel", IIf(dtHdr.Rows(0).Item("Status") = "70", "Approved", IIf(dtHdr.Rows(0).Item("Status") = "20", "On Hold", IIf(IsPOApprovalEnabled, "Pending", "")))))
            strToolTip = ""
            If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                strToolTip = IIf(dtHdr.Rows(0).Item("Status") = "50" And Trim(dtHdr.Rows(0).Item("POCancelReasonDescr")) <> "", "title='header=[Cancelled] body=[" & Replace(Trim(dtHdr.Rows(0).Item("POCancelReasonDescr")), "'", "&#039;") & "]'", "")
            End If
            Response.Write("&nbsp;<span class='ErrorMessage Bold' " & strToolTip & "><sup>" & strStatusValue & "</sup></span>")
            Response.Write("</td>")

            Response.Write("<td width='2%' nowrap  valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write("&nbsp;" & IIf(blnShowCustomer, "Receipt", "Issue") & " Date&nbsp;</td>")
            Response.Write("<td nowrap width='18%' valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write("" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ReciptDate")) & "")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ---------------------------------------------------------------------------------------

            ' --------- Customer, Buyer PO No., & Buyer PO Date -------------------------------------
            Response.Write("<tr height='22px' id='exPOHeader' name='exPOHeader' " _
                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop BorderLeft'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                " onclick='ShowTree(" & Chr(34) & "POHeader" & Chr(34) & ", true)' " & _
                " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                        & "/sysImages/minus.gif' " & _
                " name='exImgPOHeader' id='exImgPOHeader' />")
            Response.Write("</td>")

            Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write("&nbsp;<a class='questions' href='javascript:ShowTree(" & Chr(34) & "POHeader" & Chr(34) & ", true)'>" & IIf(blnShowCustomer, "Customer", "Company") & "</a></td>")
            Response.Write("<td nowrap " & IIf(blnCommission, "width='27%", "width='47%' colspan='4'") & " valign='middle' class='BorderRight BorderTop questext2'>")
            If blnShowCustomer Then
                Response.Write("<a href='javascript:CallForm(" & Chr(34) & "CUS" & Chr(34) & "," & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ")' class='questions Bold'>" & dtHdr.Rows(0).Item("Customer") & "</a>&nbsp;")
            Else
                Response.Write("<a href='javascript:CallForm(" & Chr(34) & "COENTRY" & Chr(34) & "," & Chr(34) & dtHdr.Rows(0).Item("CompanyID") & Chr(34) & ")' class='questions Bold'>" & dtHdr.Rows(0).Item("CompanyName") & "</a>&nbsp;")
            End If
            Response.Write("</td>")

            If blnCommission Then
                Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                If intMode > 0 Then Response.Write("<a class='questions' href='javascript:GetCommPage(" & Chr(34) & "01" & Chr(34) & ")'>")
                Response.Write("Commission</a>&nbsp;</td>")
                Response.Write("<td nowrap width='17%' colspan='2' valign='middle' class='BorderRight BorderTop questext2'>")
                ''Code  Added By Niraj for Customer Commision Amount 22-Aprl-2015
                Dim sCboCusCom As String
                sCboCusCom = "<select id='CboCAmtType' name='cCboCAmtType' onchange = SetAmountType('CboCAmtType','hdCboCAmtType'); class='InputBorder questext2' style='width:90px;font-size:x-small;height:22px;'> " & _
                    "<option value='0'>Percentage</option><option value='1'>Amount</option></select>"
                Response.Write("<input type='hidden' id='hdCboCAmtType' name='hdCboCAmtType' value='" & Val(dtItemHdr.Rows(0).Item("CustomerComAmtType")) & "'/>")
                Response.Write("<input type='hidden' id='hdCommSettingType' name='hdCommSettingType' value='" & dtItemHdr.Rows(0).Item("CommSettingType") & "'/>")

                ''--------------------------------------------------------------

                'Variable blnModifyCommission For Disable Commission(Divine) By Deepak(21Jul2015)
                blnModifyCommission = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~97")) > 0 Or CommonFxn.User.IsAdmin Or strpRowID = ""
                Response.Write("<input type='text' name='txtCommissionCustomerPage' id='txtCommissionCustomerPage' " & IIf(intMode > 0, " oncblur='checkPercentage(this)' ", " readOnly ") & " value='" & Format(dtItemHdr.Rows(0).Item("CommissionCustomerPage"), "##0.##") & "' class='InputNoBorder questext2' style='width:60px;text-align:right' TabIndex='14' " & IIf(blnModifyCommission, "", "readonly") & "/>&nbsp; " & IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "043"), sCboCusCom, "<span id='CommCType' name='CommCType'>" & IIf(Val(dtItemHdr.Rows(0).Item("CustomerComAmtType")) > 0, "Amt", "%") & "</span>") & "")
                Response.Write("</td>")
            End If

            Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write("&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " No.&nbsp;</td>")
            Response.Write("<td nowrap width='28%' valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write("<input type='text' id='txtBuyerPO' name='txtBuyerPO' class='InputNoBorder questext2 Bold' readonly value='" & Replace(dtHdr.Rows(0).Item("BuyerPONo"), "'", "&#039;") & "' style='width: 98%'/> ")
            Response.Write("</td>")

            Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write("&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " Date&nbsp;</td>")
            Response.Write("<td nowrap width='18%' valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write("<input id='txtBuyerPODt' name='txtBuyerPODt' type='text' readonly value='" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("BuyerPODt")) & "' class='InputNoBorder questext2' style='width:75px' >")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ---------------------------------------------------------------------------------------

            ' --------- Vendor, PO No., & Receipt PO Date -------------------------------------------
            Response.Write("<tr height='22px' id='exPOHeader' name='exPOHeader' " _
                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop BorderLeft'>&nbsp;</td>")
            Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write("&nbsp;" & IIf(blnShowVendor, "Vendor", "Company") & "&nbsp;</td>")
            Response.Write("<td nowrap " & IIf(blnCommission, "width='27%", "width='47%' colspan='4'") & " valign='middle' class='BorderRight BorderTop questext2'>")
            If blnShowVendor Then
                Response.Write("<a href='javascript:CallForm(" & Chr(34) & "VEN" & Chr(34) & "," & Chr(34) & dtHdr.Rows(0).Item("VendorID") & Chr(34) & ")' class='questions Bold'>" & dtHdr.Rows(0).Item("Vendor") & "</a>&nbsp;")
            Else
                Response.Write("<a href='javascript:CallForm(" & Chr(34) & "COENTRY" & Chr(34) & "," & Chr(34) & dtHdr.Rows(0).Item("CompanyID") & Chr(34) & ")' class='questions Bold'>" & dtHdr.Rows(0).Item("CompanyName") & "</a>&nbsp;")
            End If
            If Not blnCommission Then   'save commission values even if user have no right to see commission values
                'Variable blnModifyCommission For Disable Commission(Divine) By Deepak(21Jul2015)
                blnModifyCommission = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~97")) > 0 Or CommonFxn.User.IsAdmin Or strpRowID = ""
                Response.Write("<input type='text' name='txtCommissionCustomerPage' id='txtCommissionCustomerPage' readOnly value='" & Format(dtItemHdr.Rows(0).Item("CommissionCustomerPage"), "##0.##") & "' class='InputNoBorder questext2' style='width:60px;text-align:right; display:none;' " & IIf(blnModifyCommission, "", "readonly") & " />")
                Response.Write("<input type='text' name='txtCommissionVendorPage' id='txtCommissionVendorPage' readOnly value='" & Format(dtItemHdr.Rows(0).Item("CommissionVendorPage"), "##0.##") & "' class='InputNoBorder questext2' style='width:60px;text-align:right; display:none' " & IIf(blnModifyCommission, "", "readonly") & " />")
                Response.Write("<input type='hidden' id='hdCboCAmtType' name='hdCboCAmtType' value='" & Val(dtItemHdr.Rows(0).Item("CustomerComAmtType")) & "'/>")
                Response.Write("<input type='hidden' id='hdCommSettingType' name='hdCommSettingType' value='" & dtItemHdr.Rows(0).Item("CommSettingType") & "'/>")
                Response.Write("<input type='hidden' id='hdCboVAmtType' name='hdCboVAmtType' value='" & dtItemHdr.Rows(0).Item("VendorComAmtType") & "'/>")
            End If
            Response.Write("</td>")

            If blnCommission Then
                Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                If blnShowVendor Then
                    If intMode > 0 Then Response.Write("<a class='questions' href='javascript:GetCommPage(" & Chr(34) & "02" & Chr(34) & ")'>")
                    Response.Write("Commission</a>&nbsp;</td>")

                    ''Code  Added By Niraj for Vendor Commision Amount 22-Aprl-2015
                    Dim sCboVenCom As String
                    sCboVenCom = "<select id='CboVAmtType' name='cCboVAmtType' onchange = SetAmountType('CboVAmtType','hdCboVAmtType'); class='InputBorder questext2' style='width:90px;font-size:x-small;height:22px;'> " & _
                        "<option value='0'>Percentage</option><option value='1'>Amount</option></select>" & _
                        "<input type='hidden' id='hdCboVAmtType' name='hdCboVAmtType' value='" & dtItemHdr.Rows(0).Item("VendorComAmtType") & "'/>"
                    ''CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "043")
                    ''------------------------------------------------------
                    'Variable blnModifyCommission For Disable Commission(Divine) By Deepak(21Jul2015)
                    blnModifyCommission = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~97")) > 0 Or CommonFxn.User.IsAdmin Or strpRowID = ""
                    Response.Write("<td nowrap width='17%' colspan='2' valign='middle' class='BorderRight BorderTop questext2'>")
                    Response.Write("<input type='text' name='txtCommissionVendorPage' id='txtCommissionVendorPage' " & IIf(intMode > 0, " oncblur='checkPercentage(this)' ", " readOnly ") & " value='" & Format(dtItemHdr.Rows(0).Item("CommissionVendorPage"), "##0.##") & "' class='InputNoBorder questext2' style='width:60px;text-align:right' TabIndex='14' " & IIf(blnModifyCommission, "", "readonly") & " />&nbsp; " & IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "043"), sCboVenCom, "%") & "")
                Else
                    Response.Write("<td nowrap width='17%' colspan='2' valign='middle' class='BorderRight BorderTop questext2'>")
                    Response.Write("</td>")
                End If
            End If

            Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write("&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypeID) < 50, "72~21~21", "72~31~31"))) & "&nbsp;</td>")
            Response.Write("<td nowrap width='28%' valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "BPO" & Chr(34) & "," & Chr(34) & dtHdr.Rows(0).Item("pRowID") & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & ")' class='questions Bold'>")
            Response.Write(Trim(dtHdr.Rows(0).Item("IIPONo")) & "</a>")
            Response.Write("</td>")

            Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write("&nbsp;" & IIf(blnShowCustomer, "Receipt", "Issue") & " Date&nbsp;</td>")
            Response.Write("<td nowrap width='18%' valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write("<input id='txtReciptDate' name='txtReciptDate' type='text' maxLength='11' value='" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ReciptDate")) & "' readonly class='InputNoBorder questext2' style='width:75px'>")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ---------------------------------------------------------------------------------------

            ' --------- Team, Coordinator, L R ------------------------------------------------------
            Response.Write("<tr height='22px' id='exPOHeader' name='exPOHeader' " _
                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop BorderLeft'>&nbsp;</td>")
            Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "&nbsp;</td>")
            Response.Write("<td nowrap width='47%' colspan='" & IIf(CommonFxn.GetValidationValue("111") > 0, "1", "4") & "' valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write(Trim(dtHdr.Rows(0).Item("Team")) & "&nbsp;</td>")

            If blnCommission AndAlso CommonFxn.GetValidationValue("111") > 0 Then
                Response.Write("<td nowrap width='1%' align='left' valign='middle' class='BorderTop BorderRight'>&nbsp;DC %</td>")
                Response.Write("<td nowrap width='1%' colspan='2' align='left' valign='middle' class='BorderTop BorderRight'>")
                Response.Write("<input id='txtDCPage' name='txtDCPage' type='text' onblur='checkInteger(this,0)' value='" & dtItemHdr.Rows(0).Item("DCPage") & "' class='InputNoBorder questext2' style='width:60px; text-align:right;' TabIndex='50'>")

                Response.Write("&nbsp;&nbsp;&nbsp;&nbsp;PM %&nbsp;")

                Response.Write("<input id='txtPMPage' name='txtPMPage' type='text' onblur='checkInteger(this,0)' value='" & dtItemHdr.Rows(0).Item("PMPage") & "' class='InputNoBorder questext2' style='width:40px; text-align:right;' TabIndex='50'>")
                Response.Write("</td>")
            End If

            strStatusValue = "" : strStatusValue2 = "" : strToolTip = ""
            strStatusValue2 = IIf(dtHdr.Rows(0).Item("Status") = "65", "Closed", IIf(dtHdr.Rows(0).Item("Status") = "50", "Cancel", IIf(dtHdr.Rows(0).Item("Status") = "70", "Approved", IIf(dtHdr.Rows(0).Item("Status") = "20", "On Hold", IIf(IsPOApprovalEnabled, "Pending", "")))))
            If dtHdr.Rows(0).Item("OrderType") > 0 Then strStatusValue &= IIf(dtHdr.Rows(0).Item("OrderType") = 2, "Promotional", "Repeat")
            strStatusValue &= IIf(Trim(strStatusValue) <> "" And Trim(strStatusValue2) <> "", "&nbsp;/&nbsp;", "") & Trim(strStatusValue2)

            If Trim(strStatusValue) <> "" Then
                If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 And dtHdr.Rows(0).Item("Status") = "50" And Trim(dtHdr.Rows(0).Item("POCancelReasonDescr")) <> "" Then
                    strToolTip = "title='header=[Cancelled] body=[" & Replace(Trim(dtHdr.Rows(0).Item("POCancelReasonDescr")), "'", "&#039;") & "]'"
                End If
                Response.Write("<td nowrap width='30%' colspan=2' align='center' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                Response.Write("<sup class='ErrorMessage Bold' " & strToolTip & ">" & strStatusValue & "</sup>")
                Response.Write("&nbsp;</td>")
            Else
                Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")) & "&nbsp;</td>")
                Response.Write("<td nowrap width='28%' valign='middle' class='BorderRight BorderTop questext2'>")
                Response.Write(Trim(dtHdr.Rows(0).Item("TeamCoOrdinator")) & "&nbsp;</td>")
            End If

            Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;L R&nbsp;</td>")
            Response.Write("<td nowrap width='18%' valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write(Trim(dtHdr.Rows(0).Item("LR")) & "&nbsp;</td>")
            Response.Write("</tr>")
            ' ---------------------------------------------------------------------------------------

            ' --------- MR, QR, QPA -----------------------------------------------------------------
            Response.Write("<tr height='22px' id='exPOHeader' name='exPOHeader' " _
                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop BorderLeft'>&nbsp;</td>")
            Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;M R&nbsp;</td>")
            Response.Write("<td nowrap " & IIf(blnShowCustomer AndAlso Not IsNothing(dtCustomerStore) AndAlso dtCustomerStore.Rows.Count > 1, "width='27%'", "width='47%' colspan='4'") & " valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write(Trim(dtHdr.Rows(0).Item("MR")) & "&nbsp;</td>")

            '' Customer Address
            If blnShowCustomer AndAlso Not IsNothing(dtCustomerStore) AndAlso dtCustomerStore.Rows.Count > 2 Then
                Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                Response.Write("<a href='javascript:CallForm(" & Chr(34) & "CUS" & Chr(34) & "," & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ")' class='questions'>")
                Response.Write("Store</a>&nbsp;</td>")
                Response.Write("<td nowrap width='17%' colspan='2' valign='middle' class='BorderRight BorderTop questext2'>")
                Response.Write(FrontObject.BuildHTMLCombo(dtCustomerStore, "cboCustomerStore", Trim(dtItemHdr.Rows(0).Item("CustomerStoreID")), "", 0, intMode > 0, "98%", "", "", 0))
                Response.Write("</td>")
            End If

            '' QR
            Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;Q R&nbsp;</td>")

            Response.Write("<td nowrap width='28%' valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write(Trim(dtHdr.Rows(0).Item("QR")) & "&nbsp; <input type='hidden' name='hdQrID' id='hdQrID' value='" & dtHdr.Rows(0).Item("QrID") & "' /> <input type='hidden' name='hdpotype' id='hdpotype' value='" & dtHdr.Rows(0).Item("potype") & "' /></td>") ''Hidden Field Added by Niraj for the ID OF QR 25-Aprl-2015

            Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;Q P A&nbsp;</td>")
            Response.Write("<td nowrap width='18%' valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write(Trim(dtHdr.Rows(0).Item("QPA")) & "&nbsp;</td>")
            Response.Write("</tr>")

            '================Design Charge 
            If blnSoneModification Then
                Response.Write("<tr height='22px' id='exPOHeader' name='exPOHeader' " _
                   & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop BorderLeft'>&nbsp;</td>")
                'Design Charge Customer
                Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                If intMode > 0 Then Response.Write("<a class='questions' href='javascript:GetCommPage(" & Chr(34) & "02" & Chr(34) & ")'>")
                Response.Write("Customer (DC)</a>&nbsp;</td>")
                Dim sCboDesignChrg As String
                sCboDesignChrg = "<select id='CboDesignCharge' name='CboDesignCharge' onchange = SetAmountType('CboDesignCharge','hdDesignCharge'); class='InputBorder questext2' style='width:90px;font-size:x-small;height:22px;'> " & _
                    "<option value='0'>Percentage</option><option value='1'>Amount</option></select>" & _
                    "<input type='hidden' id='hdDesignCharge' name='hdDesignCharge' value='" & dtItemHdr.Rows(0).Item("DesignAmtType") & "'/>"
                Response.Write("<td nowrap width='17%'  valign='middle' class='BorderRight BorderTop questext2'>")
                Response.Write("<input type='text' name='txtDesignCharge' id='txtDesignCharge' " & IIf(intMode > 0, " oncblur='checkPercentage(this)' ", " readOnly ") & " value='" & Format(dtItemHdr.Rows(0).Item("DesignCharge"), "##0.##") & "' class='InputNoBorder questext2' style='width:60px;text-align:right' TabIndex='14'/>&nbsp; " & sCboDesignChrg & "")
                Response.Write("</td>")
                'End Design Charge

                'Design Charge Vendor
                Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                If intMode > 0 Then Response.Write("<a class='questions' href='javascript:GetCommPage(" & Chr(34) & "02" & Chr(34) & ")'>")
                Response.Write("Vendor (DC)</a>&nbsp;</td>")
                Dim sCboDesignChrgVEndor As String
                sCboDesignChrgVEndor = "<select id='CboDesignChargeVen' name='CboDesignChargeVen' onchange = SetAmountType('CboDesignChargeVen','hdDesignChargeVen'); class='InputBorder questext2' style='width:90px;font-size:x-small;height:22px;'> " & _
                    "<option value='0'>Percentage</option><option value='1'>Amount</option></select>" & _
                    "<input type='hidden' id='hdDesignChargeVen' name='hdDesignChargeVen' value='" & dtItemHdr.Rows(0).Item("DesignAmtTypeVen") & "'/>"
                Response.Write("<td nowrap width='17%' colspan='2' valign='middle' class='BorderRight BorderTop questext2'>")
                Response.Write("<input type='text' name='txtDesignChargeVen' id='txtDesignChargeVen' " & IIf(intMode > 0, " oncblur='checkPercentage(this)' ", " readOnly ") & " value='" & Format(dtItemHdr.Rows(0).Item("DesignChargeVen"), "##0.##") & "' class='InputNoBorder questext2' style='width:60px;text-align:right' TabIndex='14'/>&nbsp; " & sCboDesignChrgVEndor & "")
                Response.Write("</td>")
                'End Design Charge

                Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                If intMode > 0 Then Response.Write("<a class='questions' href='javascript:GetCommPage(" & Chr(34) & "02" & Chr(34) & ")'>")
                Response.Write("Bill To (DC)</a>&nbsp;</td>")
                Dim sCboBillToDc As String
                sCboBillToDc = "<select id='CboBillToDc' name='CboBillToDc' onchange = SetAmountType('CboBillToDc','hdCboBillToDc'); class='InputBorder questext2' style='width:90px;font-size:x-small;height:22px;'> " & _
                    "<option value='0'>Customer</option><option value='1'>Vendor</option></select>" & _
                    "<input type='hidden' id='hdCboBillToDc' name='hdCboBillToDc' value='" & dtItemHdr.Rows(0).Item("BillToDc") & "'/>"
                Response.Write("<td nowrap width='17%'  valign='middle' class='BorderRight BorderTop questext2'>")
                Response.Write("" & sCboBillToDc & "")
                Response.Write("</td>")

                Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                If intMode > 0 Then Response.Write("<a class='questions' href='javascript:GetCommPage(" & Chr(34) & "02" & Chr(34) & ")'>")
                Response.Write("Miscellaneous</a>&nbsp;</td>")
                Dim sCbomiscellaneous As String
                sCbomiscellaneous = "<select id='CboMiscellaneous' name='CboMiscellaneous' onchange = SetAmountType('CboMiscellaneous','hdCboMiscellaneous'); class='InputBorder questext2' style='width:90px;font-size:x-small;height:22px;'> " & _
                     "<option value='0'>None</option><option value='1'>Customer</option><option value='2'>Vendor</option></select>" & _
                    "<input type='hidden' id='hdCboMiscellaneous' name='hdCboMiscellaneous' value='" & dtItemHdr.Rows(0).Item("Miscellaneous") & "'/>"
                Response.Write("<td nowrap width='17%' colspan='2' valign='middle' class='BorderRight BorderTop questext2'>")
                Response.Write("" & sCbomiscellaneous & "")
                Response.Write("</td>")
                Response.Write("</tr>")
            End If
            '==================================================
            '================Agent Commission======================================================= 
            If blnAgentCommission Then
                Response.Write("<tr height='22px' id='exPOHeader' name='exPOHeader' " _
                   & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop BorderLeft'>&nbsp;</td>")
                '========Agent Details=======================================
                Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderTop questext2'>")
                Response.Write("&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "54")) & "</td>")
                Response.Write("<td nowrap " & IIf(blnCommission, "width='27%", "width='47%' colspan='4'") & " valign='middle' class='BorderRight BorderTop questext2'>")
                Response.Write("<a href='javascript:CallForm(" & Chr(34) & "CUS" & Chr(34) & "," & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ")' class='questions Bold'>" & dtHdr.Rows(0).Item("Agent") & "</a>&nbsp;")
                Response.Write("</td>")
                '========End Agent Details====================================
                '========Agent Commission=====================================
                Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;Commission&nbsp;</td>")
                Response.Write("<td nowrap width='17%' colspan='2' valign='middle' class='BorderRight BorderTop questext2'>")
                Response.Write("<input type='text' name='txtCommissionAgentPage' id='txtCommissionAgentPage' " & IIf(intMode > 0, " oncblur='checkPercentage(this)' ", " readOnly ") & " value='" & Format(dtItemHdr.Rows(0).Item("CommissionAgentPage"), "##0.##") & "' class='InputNoBorder questext2' style='width:60px;text-align:right' TabIndex='16'/>&nbsp;")
                Dim sCboAgentCom As String
                sCboAgentCom = "<select id='cboAgentCommType' name='cboAgentCommType' onchange = SetAmountType('cboAgentCommType','hdAgentCommType'); class='InputBorder questext2' style='width:90px;font-size:x-small;height:22px;'> " & _
                    "<option value='0'>Percentage</option><option value='1'>Amount</option></select>" & _
                    "<input type='hidden' id='hdAgentCommType' name='hdAgentCommType' value='" & dtItemHdr.Rows(0).Item("AgentCommType") & "'/>"
                Response.Write(IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "043"), sCboAgentCom, "%"))
                Response.Write("</td>")
                '========End Agent Commission=================================

                '========Empty <td>=============================================
                Response.Write("<td valign='middle' class='BorderRight BorderTop questext2' colspan='4'>&nbsp;")
                Response.Write("</td>")
                '========End Empty </td>========================================
                Response.Write("</tr>")
            End If
            '==================================================
            ' ---------------------------------------------------------------------------------------
            ' ====== End - PO Header ================================================================================

        End Sub
        Public Sub DisplayPOItemDetail()
            Dim iLoop As Integer
            Dim strValue, strAddOnString, strTooltip As String
            Dim i As Boolean = CommonFxn.GetValidationValue(20) 'Check Licence key Hanger Attachment in the POItemEntry.
            Dim blnPOItem As Boolean = CommonFxn.GetValidationValue(97)
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "POItemDetail")

            ' ====== PO Item Details ================================================================================
            ' --------- Customer Ref No. Vendor Ref. No. Customer Item Description ------------------
            Response.Write("<tr height='22px'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop BorderLeft'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                " onclick='ShowTree(" & Chr(34) & "POItemDetail" & Chr(34) & ", true)' " & _
                " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                        & "/sysImages/" & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                " name='exImgPOItemDetail' id='exImgPOItemDetail' />")
            Response.Write("</td>")

            If Val(strPOTypeID) < 50 Then
                Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                Response.Write("<a class='questions' href='javascript:ShowTree(" & Chr(34) & "POItemDetail" & Chr(34) & ", true)'>")
                Response.Write("" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "32")) & "</a>&nbsp;</td>")
                Response.Write("<td nowrap " & IIf(InStr("__21__26__", "_" & Format(Val(strPOTypeID), "00") & "_") < 1, "width='27%'", "colspan='4' width='47%'") & " valign='middle' class='BorderRight BorderTop questext2'>")
                Response.Write("<input type='text' name='txtCustItemRef' id='txtCustItemRef' value='" & Replace(dtItemHdr.Rows(0).Item("CustomerItemRef"), "'", "&#039;") & "' " & IIf(intMode > 0, "", " readOnly ") & " maxlength='50' class='InputNoBorder questext2' style='width:99%' TabIndex='24' />")
                Response.Write("</td>")
            End If

            If InStr("__21__26__", "_" & Format(Val(strPOTypeID), "00") & "_") < 1 Then
                Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                If Val(strPOTypeID) > 50 Then Response.Write("<a class='questions' href='javascript:ShowTree(" & Chr(34) & "POItemDetail" & Chr(34) & ", true)'>")
                Response.Write("" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "33")) & "</a>&nbsp;</td>")
                Response.Write("<td nowrap " & IIf(Val(strPOTypeID) < 50, "colspan='2' width='18%'", "colspan='4' width='47%'") & " valign='middle' class='BorderRight BorderTop questext2'>")
                Response.Write("<input type='text' name='txtVendorItemRef' id='txtVendorItemRef' value='" & Replace(dtItemHdr.Rows(0).Item("VendorItemRef"), "'", "&#039;") & "' " & IIf(intMode > 0, "", " readOnly ") & " maxlength='50' class='InputNoBorder questext2' style='width:96%' TabIndex='22'/>")
                Response.Write("</td>")
            End If

            strAddOnString = "" : strValue = "" : strTooltip = ""
            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~41")) = 0 Then strAddOnString = IIf(dtItemHdr.Rows(0).Item("ItemRepeat") > 0, "Repeat", "New")
            If Val(dtItemHdr.Rows(0).Item("Status")) >= 20 Then
                If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                    strTooltip = IIf(dtItemHdr.Rows(0).Item("Status") = "50" And Trim(dtItemHdr.Rows(0).Item("POItemCancelReasonDescr")) <> "", "title='header=[Cancelled] body=[" & Replace(Trim(dtItemHdr.Rows(0).Item("POItemCancelReasonDescr")), "'", "&#039;") & "]'", "")
                End If
                strAddOnString &= IIf(Trim(strAddOnString) <> "", "<br />&nbsp;&nbsp;&nbsp;&nbsp;", "") & IIf(dtItemHdr.Rows(0).Item("Status") = "65", "Closed", IIf(dtItemHdr.Rows(0).Item("Status") = "50", "Cancel", IIf(dtItemHdr.Rows(0).Item("Status") = "20", "On Hold", "")))
            End If
            strAddOnString = "&nbsp;<sup class='ErrorMessage Bold' " & strTooltip & ">" & strAddOnString & "</sup>&nbsp;"
            strAddOnString &= "<input type='hidden' name='txtSetCode' id='txtSetCode' value='" & dtItemHdr.Rows(0).Item("ItemSet") & "' />" _
                & "<input type='hidden' name='txtSetItemID' id='txtSetItemID' value='" & dtItemHdr.Rows(0).Item("ItemID") & "'  />"

            Response.Write("<td id='exPOItemDetail' name='exPOItemDetail' " _
                    & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "' " _
                    & " width='2%' rowspan='5' valign='top' class='BorderRight BorderTop questext2'>&nbsp;" _
                    & IIf(Val(strPOTypeID) < 50, "Customer", "Vendor") & "<br />&nbsp;Item Descr" _
                    & IIf(Trim(strAddOnString) = "", "", "<br />&nbsp;&nbsp;" & strAddOnString & "&nbsp;") _
                    & "</td>")
            Response.Write("<td id='exPOItemDetail' name='exPOItemDetail' " _
                    & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "' " _
                    & " nowrap width='48%' colspan='3' rowspan='6' valign='top' class='BorderRight BorderTop questext2'>")
            Response.Write("<textarea id='txtCustomerDescr' name='txtCustomerDescr' TabIndex='13' rows='6' class='inputNoBorder questext2' style='width: 99%;height: " + IIf((i Or (blnPOItem)), "120px", "100px") + "' onblur='javascript:CheckTextAreaLength(this,2000)' " & IIf(intMode > 0, "", " readOnly ") & ">" & Replace(Trim(dtItemHdr.Rows(0).Item("CustomerItemDescr")), "'", "&#039;") & "</textarea>")
            Response.Write("</td>")

            Response.Write("<td id='exPOItemDetailNot' name='exPOItemDetailNot' " _
                    & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "none", "") & "' " _
                    & " nowrap width='2%' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;" _
                    & IIf(Trim(dtItemHdr.Rows(0).Item("ItemID")) <> "", "Item Code", "Item") & "&nbsp;")
            Response.Write("<img src='" & POFxn.GetPOItemVisibilityIcon(dtItemHdr.Rows(0).Item("HotStatus")) & "' name='imgHotStatus' id='imgHotStatus' />")
            Response.Write("</td>")
            Response.Write("<td id='exPOItemDetailNot' name='exPOItemDetailNot' " _
                    & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "none", "") & "' " _
                    & " nowrap width='28%' valign='middle' class='BorderRight BorderTop questext2'>")
            If Trim(dtItemHdr.Rows(0).Item("ItemID")) <> "" Then
                If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                    strValue = Trim(dtItemHdr.Rows(0).Item("ItemNo"))
                Else
                    strValue = FrontObject.removeZeros(dtItemHdr.Rows(0).Item("ItemNo"))
                End If
            Else
                strValue = Trim(dtItemHdr.Rows(0).Item("ItemSet"))
            End If
            If Trim(dtItemHdr.Rows(0).Item("ColorDescr")) <> "" Then strValue &= " (" & Trim(dtItemHdr.Rows(0).Item("ColorDescr")) & ")"
            Response.Write(strValue & strAddOnString & "</td>")

            Response.Write("<td id='exPOItemDetailNot' name='exPOItemDetailNot' " _
                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "none", "") & "' " _
                & " nowrap width='2%' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;T &amp; A&nbsp;</td>")
            Response.Write("<td id='exPOItemDetailNot' name='exPOItemDetailNot' " _
                    & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "none", "") & "' " _
                    & " nowrap width='18%' valign='middle' class='BorderRight BorderTop questext2'>")
            strValue = ""
            If dtItemDtl.Rows.Count > 1 Then
                If Not IsDBNull(dtItemHdr.Rows(0).Item("MinConfirmDelDt")) Then
                    strValue = CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("MinConfirmDelDt"))
                Else : strValue = "Multiple Routes"
                End If
            Else
                If Trim(dtHdr.Rows(0).Item("QRID")) = "" Or Trim(dtHdr.Rows(0).Item("LRID")) = "" Or Trim(dtHdr.Rows(0).Item("QPAID")) = "" _
                        Or IsDBNull(dtItemHdr.Rows(0).Item("ConfirmDelDt")) Or IsDBNull(dtItemHdr.Rows(0).Item("ExFactory")) Then
                    strValue = "<span class='ErrorMessage XXSmall'>"
                    If Trim(dtHdr.Rows(0).Item("QRID")) = "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & "QR"
                    If Trim(dtHdr.Rows(0).Item("LRID")) = "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & "LR"
                    'If Trim(dtHdr.Rows(0).Item("QPAID")) = "" Then strValue &= Iif(Trim(strValue)="","",", ") & "QPA"
                    If IsDBNull(dtItemHdr.Rows(0).Item("ConfirmDelDt")) Then strValue &= IIf(Trim(strValue) = "", "", ", ") & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22"))
                    If IsDBNull(dtItemHdr.Rows(0).Item("ExFactory")) Then strValue &= IIf(Trim(strValue) = "", "", ", ") & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24"))
                    strValue &= " missing</span>"

                ElseIf dtItemDtl.Rows.Count > 0 Then
                    If Trim(dtItemDtl.Rows(0).Item("TnAID")) = "" Then
                        strValue &= "<a href='javascript:CallForm(" & Chr(34) & "SET" & Chr(34) & ", " & Chr(34) & dtItemDtl.Rows(0).Item("ItemID") & Chr(34) & ")' class='ErrorMessage XXSmall'>Production Route missing</a>"
                    ElseIf IsDBNull(dtItemDtl.Rows(0).Item("EndDt")) Then
                        If dtHdr.Rows(0).Item("IsTnAOwner") > 0 _
                                And Val(dtHdr.Rows(0).Item("Status")) = IIf(IsPOApprovalEnabled, 70, 0) And dtItemHdr.Rows(0).Item("Status") = 0 Then
                            strValue &= "<a href='javascript:CallForm(" & Chr(34) & "TNA" & Chr(34) & ", " & Chr(34) & dtItemDtl.Rows(0).Item("pRowID") & Chr(34) & ", " & Chr(34) & IIf(Val(strPOTypeID) > 50, "302016000", "301016000") & Chr(34) & ")' class='questions XXSmall'>Generate</a>"
                        End If
                    Else
                        strValue &= "<a href='javascript:CallForm(" & Chr(34) & "CAL" & Chr(34) & ", " & Chr(34) & dtItemDtl.Rows(0).Item("pRowID") & Chr(34) & ", " & Chr(34) & IIf(Val(strPOTypeID) > 50, "302016000", "301016000") & Chr(34) & ")' class='questions XXSmall'>"
                        strValue &= "" & CommonFxn.DateCheck.DateToString(dtItemDtl.Rows(0).Item("EndDt")) & "</a>"
                    End If
                End If
            End If
            Response.Write(strValue & "</td>")

            Response.Write("</tr>")
            ' ---------------------------------------------------------------------------------------

            ' --------- Article No., Bar-code, & Customer Item Description --------------------------
            Response.Write("<tr height='22px' id='exPOItemDetail' name='exPOItemDetail' " _
                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop BorderLeft'>&nbsp;</td>")
            Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "31")) & "&nbsp;</td>")
            Response.Write("<td nowrap width='27%' valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write("<input type='text' name='txtCustItemRef2' id='txtCustItemRef2' value='" & Replace(dtItemHdr.Rows(0).Item("CustomerItemRef2"), "'", "&#039;") & "' " & IIf(intMode > 0, "", " readOnly ") & " maxlength='50' class='InputNoBorder questext2' style='width:99%' TabIndex='24' />")
            Response.Write("</td>")

            Response.Write("<td width='2%' nowrap  valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write("&nbsp;Bar-Code&nbsp;</td>")
            Response.Write("<td width='18%' colspan='2' nowrap  valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write("<input type='text' name='txtBarCodeCaption' maxlength='20' id='txtBarCodeCaption' value='" & Replace(dtItemHdr.Rows(0).Item("BarCodeCaption"), "'", "&#039;") & "' " & IIf(intMode > 0, " onchange='CopyFieldValue(document.Form1.txtBarCodeCaption, document.Form1.txtItemBarCode)' ", " readOnly ") & " class='InputNoBorder questext2' style='width:40px' TabIndex='25' />")
            Response.Write("<span class='BorderRight' width='1px'>&nbsp;</span>")
            Response.Write("<input type='text' name='txtUPC' maxlength='20' id='txtUPC' value='" & Replace(dtItemHdr.Rows(0).Item("UPCNo"), "'", "&#039;") & "' " & IIf(intMode > 0, " onchange='CopyFieldValue(document.Form1.txtUPC, document.Form1.txtItemBarCodeValue)' ", " readOnly ") & " class='InputNoBorder questext2' style='width:70px' TabIndex='25' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ---------------------------------------------------------------------------------------

            ' --------- Theme & Item Brief Descr ----------------------------------------------------
            Response.Write("<tr height='22px' id='exPOItemDetail' name='exPOItemDetail' " _
                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop BorderLeft'>&nbsp;</td>")
            Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "&nbsp;</td>")
            Response.Write("<td nowrap width='27%' valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write("<input type='text' name='txtThemeDescr' maxlength='100' id='txtThemeDescr' value='" & Replace(dtItemHdr.Rows(0).Item("ThemeDescr"), "'", "&#039;") & "'readOnly class='InputNoBorder questext2' style='width:99%' TabIndex='25' />")
            Response.Write("</td>")

            Response.Write("<td width='2%' nowrap  valign='middle' class='BorderRight BorderTop questext2'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~22")) & "&nbsp;</td>")
            Response.Write("<td width='18%' colspan='2' nowrap  valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write("<input type='text' name='txtItemBriefDescr' maxlength='100' id='txtItemBriefDescr' value='" & Replace(dtItemHdr.Rows(0).Item("ItemBriefDescr"), "'", "&#039;") & "'readOnly class='InputNoBorder questext2' style='width:96%' TabIndex='25' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ---------------------------------------------------------------------------------------

            ' --------- Sample Ref No. Or Customer PO Ref. No. --------------------------------------
            Response.Write("<tr height='22px' id='exPOItemDetail' name='exPOItemDetail' " _
                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop BorderLeft'>&nbsp;</td>")
            Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;" & IIf(Val(strPOTypeID) > 50, "Customer PO Ref.", "Sample Ref.") & "&nbsp;</td>")

            If Val(strPOTypeID) < 50 And Trim(dtItemHdr.Rows(0).Item("SRID")) <> "" Then
                Response.Write("<td nowrap " & IIf(dtItemHdr.Rows(0).Item("SRPrice") > 0, "width='27%'", "width='47%' colspan='4'") & " valign='middle' class='BorderRight BorderTop questext2'>")
                Response.Write("<a href='javascript:CallForm(" & Chr(34) & "SRE" & Chr(34) & "," & Chr(34) & dtItemHdr.Rows(0).Item("SRID") & Chr(34) & ")' class='AncHomePage'>")
                Response.Write("" & FrontObject.removeZeros(dtItemHdr.Rows(0).Item("SRID"), 3) & "")
                Response.Write("&nbsp;dtd&nbsp;" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("SRRqstDT")) & "")
                Response.Write("</a>")
                Response.Write("&nbsp;</td>")
                If dtItemHdr.Rows(0).Item("SRPrice") > 0 Then
                    strValue = ""
                    If Trim(dtItemHdr.Rows(0).Item("SRCurrencyDs")) <> "" Then strValue &= Trim(dtItemHdr.Rows(0).Item("SRCurrencyDs")) & " "
                    If Trim(dtItemHdr.Rows(0).Item("SRPriceTermDs")) <> "" Then strValue &= Trim(dtItemHdr.Rows(0).Item("SRPriceTermDs")) & " "
                    strValue &= Format(dtItemHdr.Rows(0).Item("SRPrice"), "##,##0.00##")
                    Response.Write("<td width='2%' nowrap  valign='middle' class='BorderRight BorderTop questext2'>")
                    Response.Write("&nbsp;Price Quoted&nbsp;</td>")
                    Response.Write("<td width='18%' colspan='2' nowrap  valign='middle' " _
                        & " class='BorderRight BorderTop " & IIf(CommonFxn.DateCheck.GetDatesDifference(dtItemHdr.Rows(0).Item("SRPriceValidity"), Now()) < 0, "ErrorMessage Bold", "questext2") & "'>")
                    Response.Write(strValue & "&nbsp;</td>")
                End If
            ElseIf Val(strPOTypeID) > 50 Then
                Response.Write("<td nowrap width='47%' colspan='4' valign='middle' class='BorderRight BorderTop questext2'>")
                Response.Write("<input type='hidden' name='hdSOID' id='hdSOID' value='" & Trim(dtItemHdr.Rows(0).Item("SOID")) & "' />")
                Response.Write("<input type='hidden' name='hdSOItemHdrID' id='hdSOItemHdrID' value='" & Trim(dtItemHdr.Rows(0).Item("SOItemHdrID")) & "' />")
                Response.Write("<input type='hidden' name='hdSOItemDtlID' id='hdSOItemDtlID' value='" & Trim(dtItemHdr.Rows(0).Item("SOItemDtlID")) & "' />")
                Response.Write("<input type='hidden' name='hdSOID2' id='hdSOID2' value='" & Trim(FrontObject.removeZeros(dtItemHdr.Rows(0).Item("SOID"), 3)) & "' />")
                Response.Write("<input type='hidden' name='hdSOBuyerPONo' id='hdSOBuyerPONo' value='" & Trim(dtItemHdr.Rows(0).Item("SOBuyerPONo")) & "' />")
                Response.Write("<input type='hidden' name='hdSOReciptDate' id='SOReciptDate' value='" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("SOReciptDate")) & "' />")
                Response.Write("<input type='hidden' name='hdSODeliveryDate' id='hdSODeliveryDate' value='" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("SODeliveryDate")) & "' />")
                Response.Write("<input id='hdAddSOItem' style='WIDTH: 0px; HEIGHT: 0px' onfocus='CallSalesOrderDtlForm()' type='text' name='hdAddSOItem' />")

                strValue = "&nbsp;NONE&nbsp;"
                If Trim(dtItemHdr.Rows(0).Item("SOItemDtlID")) <> "" Then
                    strValue = "&nbsp;<a href='javascript:CallSalesOrder()' class='AncHomePage'>"
                    strValue &= IIf(Trim(dtItemHdr.Rows(0).Item("SOBuyerPONo")) <> "", Trim(dtItemHdr.Rows(0).Item("SOBuyerPONo")), Trim(FrontObject.removeZeros(dtItemHdr.Rows(0).Item("SOID"), 3)))
                    If Not IsDBNull(dtItemHdr.Rows(0).Item("SODeliveryDate")) Then
                        strValue &= " Deliver by: " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("SODeliveryDate"))
                    ElseIf Not IsDBNull(dtItemHdr.Rows(0).Item("SOReciptDate")) Then
                        strValue &= " Received on: " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("SOReciptDate"))
                    End If
                    strValue &= "</a>"
                End If
                Response.Write("<input type='checkbox' name='chkSOItemDtl' id='chkSOItemDtl' value='1' " & IIf(intMode > 0, "", " disabled ") & " " & IIf(Trim(dtItemHdr.Rows(0).Item("SOItemDtlID")) = "", "style='visibility:hidden'", " checked ") & " onclick='SetSalesOrderCheckBox()' />")
                Response.Write("<span id='divSOItemDtl' class=questions'>" & strValue & "</span>")
                If intMode <> 0 And Trim(strpRowID) <> "" And dtItemHdr.Rows(0).Item("IsSet") = 0 And Trim(dtItemHdr.Rows(0).Item("ItemID")) <> "" Then
                    Response.Write("&nbsp;&nbsp;<img style='CURSOR: pointer' onclick='AddSalesOrder2PO()' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp'  />")
                End If
                Response.Write("&nbsp;</td>")
            Else
                Response.Write("<td nowrap width='47%' colspan='4' valign='middle' class='BorderRight BorderTop questext2'>")
                Response.Write("&nbsp;</td>")
            End If
            Response.Write("</tr>")
            ' ---------------------------------------------------------------------------------------

            ' --------- Hot Status, Is SKU Repeat ---------------------------------------------------
            Response.Write("<tr height='22px' id='exPOItemDetail' name='exPOItemDetail' " _
                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop BorderLeft'>&nbsp;</td>")
            Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;" & IIf(Val(CommonFxn.GetValidationValue(10)) < 1, "", "Visibility") & "&nbsp;</td>")
            Response.Write("<td nowrap width='27%' valign='middle' class='BorderRight BorderTop ErrorMessage'>")
            Response.Write("<input type=hidden id='hdHotStatus' name='hdHotStatus' value='" & Val(dtItemHdr.Rows(0).Item("HotStatus")) & "' />")
            If Val(CommonFxn.GetValidationValue(10)) < 1 Then
                Response.Write("&nbsp;&nbsp;&nbsp;&nbsp;")
            Else
                For iLoop = 0 To Val(CommonFxn.GetValidationValue(10))
                    strValue = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & (51 + iLoop).ToString("00")))
                    If Trim(strValue) = "" Then strValue = "Visibility " & (iLoop)
                    Response.Write("<input type='radio' id='rdHotStatus' name='rdHotStatus' value='" & iLoop & "' TabIndex='357' " _
                        & " " & IIf(Val(dtItemHdr.Rows(0).Item("HotStatus")) = iLoop, " checked ", "") & " " _
                        & " " & IIf(intMode > 0, " onclick='SetHotStatus(" & iLoop & ")' ", " disabled ") & " />")
                    Response.Write("<img style='CURSOR: pointer'  alt='Set PO Item Visibility As " & Replace(strValue, "'", "&#039;") & "' " _
                        & " onclick='javascript:SetHotStatus(" & iLoop & ")' " _
                        & " src='" & POFxn.GetPOItemVisibilityIcon(iLoop) & "' name='imgHotStatus" & iLoop & "' id='imgHotStatus" & iLoop & "' />")
                    Response.Write("<a class='questext' " & IIf(intMode <> 1, "href='javascript:SetHotStatus(" & iLoop & ")'", "") & ">" & strValue & "</a>")
                    Response.Write("&nbsp;&nbsp;&nbsp;&nbsp;")
                Next
            End If




            Response.Write("</td>")

            '' Response.Write("<td width='2%' nowrap  valign='middle' class='BorderRight BorderTop questions'>&nbsp;</td>")
            Response.Write("<td width='20%' colspan='3' nowrap  valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write("<input type='hidden' id='hdItemRepeat' name='hdItemRepeat' value='" & Val(dtItemHdr.Rows(0).Item("ItemRepeat")) & "' />")
            Response.Write("<input type=radio id='rdItemRepeat' name='rdItemRepeat' value='0' " & IIf(Val(dtItemHdr.Rows(0).Item("ItemRepeat")) = 0, " checked ", "") & " " & IIf(intMode > 0, " onclick='SetRadioLabel(document.Form1.rdItemRepeat[0],document.Form1.hdItemRepeat)' ", " disabled ") & " TabIndex='' />")
            Response.Write("<a class='questext' " & IIf(intMode > 0, "href='javascript:SetRadioLabel(document.Form1.rdItemRepeat[0],document.Form1.hdItemRepeat)'", "") & " />New Item</a>")
            Response.Write("&nbsp;")
            Response.Write("<input type=radio id='rdItemRepeat' name='rdItemRepeat' value='1' " & IIf(Val(dtItemHdr.Rows(0).Item("ItemRepeat")) <> 0, " checked ", "") & " " & IIf(intMode > 0, " onclick='SetRadioLabel(document.Form1.rdItemRepeat[1],document.Form1.hdItemRepeat)' ", " disabled ") & " TabIndex='' />")
            Response.Write("<a class='questext' " & IIf(intMode > 0, "href='javascript:SetRadioLabel(document.Form1.rdItemRepeat[1],document.Form1.hdItemRepeat)'", "") & " />Repeat Item</a>")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' ---------------------------------------------------------------------------------------
            If Request.QueryString("HangerAttached") Is Nothing Then
                strHangerAttached = dtItemHdr.Rows(0)("HangerAttached")

            Else
                strHangerAttached = Request.QueryString("HangerAttached")
            End If
            '===========================================by vijay 15-05-2015==================================================
            If blnGMaxModification Then
                Response.Write("<tr height='22px'>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop questext2'>")
                Response.Write("</td>")
                Response.Write("<td nowrap width='1%' align='left' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;Item Distribution ")
                Response.Write("</td>")
                Response.Write("<td height='22px' align='center' class='BorderRight BorderTop questext2'>")
                Response.Write("<select id='CboPercentForItem' name='CboPercentForItem' onchange='SetItemPercValue();' class='InputBorder questext2' style='width: 90px; font-size: x-small; height: 22px; visibility: visible;'>")
                Response.Write("<option value='0'>Percentage</option>")
                Response.Write("<option value='1'>Ratio</option>")
                Response.Write("<option value='2'>Manual</option>")
                Response.Write("</select>")
                Response.Write(" &nbsp;&nbsp;<input type='text' name='txtItemPercForItem' onchange='ChangeTotalDistribution(" & IIf(blnMultiColor, "1", "0") & ")' id='txtItemPercForItem' " + IIf(intMode > 0, "", "readonly") + " class='InputNoBorder questext2' style='width:50px;text-align:right'>")
                Response.Write("</td>")
                Response.Write("<td height='22px' class='BorderRight BorderTop questext2'> Quality ")
                Response.Write("</td>")
                Response.Write("<td height='22px' align='center' class='BorderRight BorderTop questext2'>")
                Response.Write("<input type='text' name='txtQuality' id='txtQuality' value='' " + IIf(intMode > 0, "", "readonly") + " class='InputNoBorder questext2' style='width:200px;text-align:right'>")
                Response.Write("</td>")
                Response.Write("")
                Response.Write("</tr>")
            End If

            If i Then
                Response.Write("<tr>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop BorderLeft'>&nbsp;</td>")
                Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;" & "" & "&nbsp;</td>")
                Response.Write("<td nowrap width='27%' valign='top' class='BorderRight BorderTop ErrorMessage'>")
                Response.Write("<a><input type='checkbox' class='AncHomePage' " + IIf(strHangerAttached, "checked='true'", "") + " value='1'  id='rdo1' name='rdo1' onclick='javascript:SetHangerValue();' " + IIf(intMode = 0, "disabled='disabled'", "") + " />")
                Response.Write("     <label for='rdo1' class='AncHomePage'>Hanger Packed</label></a> ")
                Response.Write("<input type='hidden' id='txtHanger' name='txtHanger' value='" + strHangerAttached + "' />")
                Response.Write("</td>")

                '' Response.Write("<td width='2%' nowrap  valign='middle' class='BorderRight BorderTop questions'>&nbsp;</td>")
                Response.Write("<td width='20%' colspan='3' nowrap  valign='middle' class='BorderRight BorderTop questext2'>")

                Response.Write("&nbsp;</td>")
                Response.Write("</tr>")
            End If
            '===========================================by vijay 15-05-2015================================================



            ' --------- Set Item Detail -------------------------------------------------------------
            If dtItemHdr.Rows(0).Item("IsSet") > 0 Then
                Response.Write("<tr height='22px' id='exPOItemDetail' name='exPOItemDetail' " _
                    & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop BorderLeft'>&nbsp;</td>")
                Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;Set Code&nbsp;</td>")
                Response.Write("<td nowrap " & IIf(dtItemHdr.Rows(0).Item("IsColor") > 0, "width='27%'", "colspan='4' width='47%'") & " valign='middle' class='BorderRight BorderTop questext2'>")
                Response.Write("<a class='questions Bold' href='javascript:CallForm(" & Chr(34) & "SET" & Chr(34) & "," & Chr(34) & dtItemHdr.Rows(0).Item("ItemID") & Chr(34) & ")'>")
                If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                    Response.Write(Trim(dtItemHdr.Rows(0).Item("ItemNo")) & "<a>")
                Else
                    Response.Write(FrontObject.removeZeros(dtItemHdr.Rows(0).Item("ItemNo")) & "<a>")
                End If
                Response.Write("&nbsp;</td>")

                If dtItemHdr.Rows(0).Item("IsColor") > 0 Then
                    Response.Write("<td width='2%' nowrap  valign='middle' class='BorderRight BorderTop questext2'>")
                    Response.Write("&nbsp;<a class='questions' href='javascript:CallForm(" & Chr(34) & "010" & Chr(34) & ")'>Color</a>&nbsp;</td>")
                    Response.Write("<td width='17%' nowrap  valign='middle' class='BorderTop questext2'>")
                    Response.Write("<input type='text' id='txtColor' name='txtColor' readonly class='InputNoBorder questext2' style='width:100%' value='" & dtItemHdr.Rows(0).Item("ColorDescr") & "' />")
                    Response.Write("<input type='hidden' id='hdColorhID' name='hdColorhID' value='" & dtItemHdr.Rows(0).Item("ColorID") & "' />")
                    Response.Write("</td>")
                    Response.Write("<td nowrap width='1%' valign='middle' class='BorderRight BorderTop questext2'>")
                    If intMode > 0 Then
                        Response.Write("<img style='CURSOR: pointer' onclick='javascript:OpenHelp(" & Chr(34) & "252" & Chr(34) & ", " & Chr(34) & "txtColor" & Chr(34) & ", " & Chr(34) & "hdColorhID" & Chr(34) & ")' alt='Select Color' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelpColor' TabIndex='95' />")
                    Else : Response.Write("&nbsp;")
                    End If
                    Response.Write("</td>")
                End If
                Response.Write("<td width='2%' nowrap  valign='middle' class='BorderRight BorderTop questext2'>&nbsp;Description&nbsp;</td>")
                Response.Write("<td nowrap width='48%' colspan='3' valign='middle' class='BorderRight BorderTop questext2'>")
                Response.Write((dtItemHdr.Rows(0).Item("ItemDescr")) & "&nbsp;</td>")
                Response.Write("</tr>")
            End If
            ' ---------------------------------------------------------------------------------------
            ' ====== End - PO Item Details ==========================================================================

        End Sub
#End Region

        Public Sub DisplayPOitemNo_MaterialNo_PPk_etc()

            'itemNo,Material No,Pre-Pack quantity,total-PrePackQuantity,Pre-Pack Price  --added by VivekSingh-----(Montrose Customization)
            If blnPrePack Then

                Response.Write("<tr><td nowrap colspan='11' valign='middle' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
                Response.Write("<tr style='width:100%' >")
                Response.Write("<td style='width:100%' colspan='11'>")
                Response.Write("<table style='width:90%'>")
                Response.Write("<tr height='22px' width='100%' id='exPOItemDetail' name='exPOItemDetail' " _
                 & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
                Response.Write("<td nowrap width='1%' align='right' vsalign='middle' class='BorderTop BorderLeft'>&nbsp;&nbsp;&nbsp;</td>")
                Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;Item No.</td>")
                Response.Write("<td nowrap width='15%'  valign='middle' class='BorderRight BorderTop questext2'>")
                Response.Write("<input type='text' name='txtitemNo' maxlength='100' id='txtitemNo' value='" & Trim(dtItemHdr.Rows(0).Item("POitemhdr_Itemno")) & "'  class='InputNoBorder questext2' style='width:96%' TabIndex='25' />")
                Response.Write("</td>")

                Response.Write("<td width='2%' nowrap  valign='middle' class='BorderRight BorderTop questext2'>&nbsp;Material No.&nbsp;</td>")
                Response.Write("<td width='15%' colspan='3' nowrap  valign='middle' class='BorderRight BorderTop questext2'>")
                Response.Write("<input type='text' name='txtmaterialno' maxlength='50' id='txtmaterialno' value='" & Format(dtItemHdr.Rows(0).Item("MaterialNo"), "") & "' class='InputNoBorder questext2' style='width:96%' TabIndex='25' />")
                Response.Write("</td>")

                Response.Write("<td width='2%' nowrap  valign='middle' class='BorderRight BorderTop questext2'>&nbsp;Pre-Pack Qty&nbsp;</td>")
                Response.Write("<td width='13%' colspan='3' nowrap  valign='middle'   class='BorderRight BorderTop questext2'>")
                Response.Write("<input type='text' name='txtppqty' maxlength='50' id='txtppqty' onblur='changeValueofOrderQtynvalue()' value='" & Format(dtItemHdr.Rows(0).Item("PPKQty"), "##0") & "' class='InputNoBorder questext2' style='width:96%' TabIndex='25' />")
                Response.Write("</td>")
                Response.Write("<td width='2%' nowrap  valign='middle' class='BorderRight BorderTop questext2'>&nbsp;Total Pre-Pack&nbsp;</td>")
                Response.Write("<td width='13%' colspan='3' nowrap  valign='middle'  class='BorderRight BorderTop questext2'>")
                Response.Write("<input type='text' name='txttppack' maxlength='50' id='txttppack' onblur='changeValueofOrderQtynvalue()' value='" & Format(dtItemHdr.Rows(0).Item("PPKTotal"), "##0.00") & "' class='InputNoBorder questext2' style='width:96%' TabIndex='25' />")
                Response.Write("</td>")

                Response.Write("<td width='2%' nowrap  valign='middle' class='BorderRight BorderTop questext2'>&nbsp;Pre-Pack Price &nbsp;</td>")
                Response.Write("<td width='13%' colspan='3' nowrap  valign='middle' class='BorderRight BorderTop questext2'>")
                Response.Write("<input type='text' name='txtppprice' maxlength='50' id='txtppprice' onblur='changeValueofOrderQtynvalue()' value='" & Format(dtItemHdr.Rows(0).Item("PPKPrice"), "##0.00") & "' class='InputNoBorder questext2' style='width:96%' TabIndex='25' />")
                Response.Write("</td>")

                Response.Write("<td width='2%' nowrap  valign='middle' class='BorderRight BorderTop questext2'>&nbsp;Total Amount &nbsp;</td>")
                Response.Write("<td width='15%' colspan='3' nowrap  valign='middle' class='BorderRight BorderTop questext2'>")
                Response.Write("<input type='text' name='txtTotalAmt' maxlength='50' id='txtTotalAmt' readonly onblur='changeValueofOrderQtynvalue()' value='" & Format(Val(dtItemHdr.Rows(0).Item("PPKPrice")) * Val(dtItemHdr.Rows(0).Item("PPKTotal")), "##0.00") & "' class='InputNoBorder questext2' style='width:96%' TabIndex='25' />")
                Response.Write("</td>")

                Response.Write("</td>")
                Response.Write("</tr>")
                Response.Write("</table>")
                Response.Write("</td>")
                Response.Write("</tr>")
            End If
            ' -----------------------------------------------------------------------------------End----VivekSingh


        End Sub

#Region " Quantities "
        Public Sub DisplayPOItemQuantities()
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "POItemQuantities")

            Response.Write("<table name='exHdrPOItemQuantities' id='exHdrPOItemQuantities' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "POItemQuantities" & Chr(34) & ", true)' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgPOItemQuantities' id='exImgPOItemQuantities' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='2' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='POItemQuantities' name='POItemQuantities' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "POItemQuantities" & Chr(34) & ", true)'>")
            Response.Write("Quantities</a></td>")
            Response.Write("<td id='exPOItemQuantitiesNot' name='exPOItemQuantitiesNot' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "none", "") & "' " _
                & " nowrap colspan='2' align='right' valign='middle' class='BorderTopSilver BorderLeftWhite questext2'>")
            Response.Write("<input type='text' name='txtOrderQtyHdr' id='txtOrderQtyHdr' value='" & Format(dtItemHdr.Rows(0).Item("Qty"), "##0.##") & "' readOnly class='InputNoBorder questions Bold XXSmall' style='width:60px;text-align:right;background-color:transparent; margin-right: 4px' TabIndex='13' />")
            Response.Write("</td>")

            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver BorderRightSilver BorderLeftWhite'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")

            Response.Write("</tr>")

            Response.Write("<tr id='exPOItemQuantities' name='exPOItemQuantities' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderRightSilver white'>")
            DisplayPOItemQuantityDetails()
            Response.Write("</td>")
            Response.Write("</tr>")


            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub
        Public Sub DisplayPOItemQuantityDetails()
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "POItemDates")

            Dim intRow As Integer
            Dim strValue As String
            Dim dblValue As Double
            Dim blnSizeBreakup, blnShipToBreakup As Boolean
            Dim drSz() As DataRow
            ' --------- Initialize Variables --------------------------------------------------------
            blnSizeBreakup = dtSetSizes.Rows.Count > 1 And Trim(dtSetSizes.Rows(0).Item("SizeID")) <> ""
            If Trim(strpRowID) <> "" And dtItemHdr.Rows(0).Item("Qty") > 0 And dtShipToQty.Rows.Count < 1 Then
                blnShipToBreakup = False
            Else
                blnShipToBreakup = dtShipTo.Rows.Count > 1
            End If
            ' ---------------------------------------------------------------------------------------

            Response.Write("<table cellpadding='1' cellspacing='0' border='0' width='100%'>")

            ' --------- Column Heading --------------------------------------------------------------
            If blnSizeBreakup Then
                Response.Write("<tr class='silver'>")
                Response.Write("<td nowrap width='11%' colspan='5' align='right' valign='middle' class='BorderTopWhite questext2 Bold'>Total&nbsp;</td>")
                For intSzCol = 0 To dtSetSizes.Rows.Count - 1
                    Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderLeftWhite BorderTopWhite questext2 Bold'>")
                    Response.Write(Trim(dtSetSizes.Rows(intSzCol).Item("SizeDescr")) _
                        & "<input type='hidden' name='hdSetSizeID' id='hdSetSizeID' value='" & Trim(dtSetSizes.Rows(intSzCol).Item("SizeID")) & "' />")
                    Response.Write("&nbsp;</td>")
                Next
                Response.Write("</tr>")
            End If
            ' ---------------------------------------------------------------------------------------

            '===========================Added by Vinay Rai on 13-Jul-2015 to calculate Distribution============================
            If (blnGMaxModification OrElse bln_Divine_ItemDistribution) And blnSizeBreakup Then
                Response.Write("<tr id='trDist' name='trDist' style='Display:" & IIf(Val(dtItemHdr.Rows(0).Item("ItemDistribution")) = 2, "none", "''") & ";'>")
                Response.Write("<td nowrap width='11%' colspan='5' align='right' valign='middle' class='BorderTopWhite questext2 Bold'>Distribution&nbsp;</td>")
                For intRatio = 0 To dtSetSizes.Rows.Count - 1
                    dblValue = 0 : strSzID = Trim(dtSetSizes.Rows(intRatio).Item("SizeID"))
                    drSz = dtItemSizes.Select("SizeID = '" & strSzID & "'")
                    If drSz.Length > 0 Then dblValue = drSz(0).Item("DstFactor")
                    Response.Write("<td nowrap width='1%' valign='middle' class='BorderLeft BorderTop questext2'>")
                    Response.Write("<input type='text' name='txtDistr" & Trim(dtSetSizes.Rows(intRatio).Item("SizeID")) & "' id='txtDistr" & Trim(dtSetSizes.Rows(intRatio).Item("SizeID")) & "' " _
                        & " value='" & Format(dblValue, "##0.##") & "' " _
                        & " " & IIf(intMode > 0, IIf(blnShipToBreakup, IIf(bln_Divine_ItemDistribution, " onchange='CalcShipToOrderQty_ColorWiseStyle()' ", " onchange='CalculateMultiColor(1)' "), IIf(bln_Divine_ItemDistribution, " onchange='calOrderQty1()' ", " onchange='calOrderQty()' ")), " readOnly ") & " " _
                        & " class='InputNoBorder questext2' style='width:40px;text-align:right; margin-right: 2px' TabIndex='13' />")
                    Response.Write("</td>")
                Next
                Response.Write("</tr>")
            End If
            '=================================================================================================================
            ' --------- Ship To Rows ----------------------------------------------------------------
            If blnShipToBreakup Then
                For intRow = 0 To dtShipTo.Rows.Count - 1
                    Response.Write("<tr>")
                    Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop'>&nbsp;</td>")
                    Response.Write("<td nowrap width='9%' colspan='3' valign='middle' class='BorderTop questext2'>")
                    Response.Write("&nbsp;&nbsp;&nbsp;&nbsp;" & Trim(dtShipTo.Rows(intRow).Item("ShipToName")) & "&nbsp;</td>")

                    Response.Write("<td nowrap width='1%' valign='middle' class='BorderLeft BorderTop questext2'>")
                    dblValue = 0 : strValue = ""
                    drSz = dtShipToQty.Select("ShipToID = '" & Trim(dtShipTo.Rows(intRow).Item("ShipToID")) & "'")
                    If drSz.Length > 0 Then dblValue = drSz(0).Item("OrderQty") : strValue = drSz(0).Item("pRowID")

                    Response.Write("<input type='hidden' name='hdQtyShipToRowID' id='hdQtyShipToRowID' value='" & Trim(strValue) & "' />")
                    Response.Write("<input type='hidden' name='hdQtyShipToID' id='hdQtyShipToID' value='" & Trim(dtShipTo.Rows(intRow).Item("ShipToID")) & "' />")

                    If blnMultiColor And blnColorWiseStyle Then
                        Response.Write("<input type='text' name='txtShipToOrderQty' id='txtShipToOrderQty' value='" & Format(dblValue, "##0.##") & "' " _
                       & " " & IIf(intMode > 0 And Not blnSizeBreakup, " onchange='CalcShipToOrderQty()' ", " onchange='CalcShipToOrderQty_ColorWiseStyle()' ") & " " _
                       & " class='InputNoBorder questext2" & IIf(blnSizeBreakup, " Bold", "") & "'" & IIf(Val(dtItemHdr.Rows(0).Item("ItemDistribution")) = 2, " readOnly ", "") & " style='width:80px;text-align:right; margin-right: 2px' TabIndex='13' />")
                    Else
                        Response.Write("<input type='text' name='txtShipToOrderQty' id='txtShipToOrderQty' value='" & Format(dblValue, "##0.##") & "' " _
                       & " " & IIf(intMode > 0 And Not blnSizeBreakup, " onchange='CalcShipToOrderQty()' ", IIf(bln_Divine_ItemDistribution, " onchange='CalcShipToOrderQty_ColorWiseStyle()' ", " readOnly ")) & " " _
                       & " class='InputNoBorder questions" & IIf(blnSizeBreakup, " Bold", "") & "' " & IIf(Val(dtItemHdr.Rows(0).Item("ItemDistribution")) = 2, " readOnly ", "") & " style='width:80px;text-align:right; margin-right: 2px' TabIndex='13' />")
                    End If
                   

                    Response.Write("</td>")
                    If blnSizeBreakup Then
                        For intSzCol = 0 To dtSetSizes.Rows.Count - 1
                            dblValue = 0 : strSzID = Trim(dtSetSizes.Rows(intSzCol).Item("SizeID"))
                            drSz = dtShipToSzQty.Select("ShipToID = '" & Trim(dtShipTo.Rows(intRow).Item("ShipToID")) & "' " _
                                & " And SizeID = '" & Trim(dtSetSizes.Rows(intSzCol).Item("SizeID")) & "'")
                            If drSz.Length > 0 Then dblValue = drSz(0).Item("OrderQty")

                            Response.Write("<td nowrap width='1%' valign='middle' class='BorderLeft BorderTop questext2'>")
                            If blnMultiColor And blnColorWiseStyle Then
                                Response.Write("<input type='text' name='txtShipToOrderQty" & strSzID & "' id='txtShipToOrderQty" & strSzID & "' " _
                              & " value='" & Format(dblValue, "##0.##") & "' " _
                              & " class='InputNoBorder questext2' style='width:40px;text-align:right; margin-right: 2px' TabIndex='13' " _
                              & IIf(blnGMaxModification, " " & IIf(intMode > 0, " onchange='CalcShipToSizeOrderQty(" & intRow & ", " & Chr(34) & strSzID & Chr(34) & ")' ", " readOnly ") & " ", "readOnly") & " />")
                            Else
                                Response.Write("<input type='text' name='txtShipToOrderQty" & strSzID & "' id='txtShipToOrderQty" & strSzID & "' " _
                              & " value='" & Format(dblValue, "##0.##") & "' " _
                              & " " & IIf(intMode > 0, " onchange='CalcShipToSizeOrderQty(" & intRow & ", " & Chr(34) & strSzID & Chr(34) & ")' ", " readOnly ") & " " _
                              & " class='InputNoBorder questext2' style='width:40px;text-align:right; margin-right: 2px' TabIndex='13' />")
                            End If
                          
                            Response.Write("</td>")
                        Next
                    End If
                    Response.Write("</tr>")
                Next
            End If
            ' ---------------------------------------------------------------------------------------
            If blnGMaxModification Then
                ' --------- Order Qty -------------------------------------------------------------------
                Response.Write("<tr>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop" & IIf(blnShipToBreakup, " Bold BorderBottom", "") & "'>&nbsp;</td>")
                Response.Write("<td nowrap width='8%' colspan='2' valign='middle' class='BorderTop questext2" & IIf(blnShipToBreakup, " Bold BorderBottom", "") & "'>")
                Response.Write("&nbsp;Order Qty&nbsp;</td>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderLeft BorderTop questext2" & IIf(blnShipToBreakup, " Bold BorderBottom", "") & "'>")
                Response.Write(FrontObject.FillHTMLComboGenDef("cboUnit", "050", Trim(dtItemHdr.Rows(0).Item("UnitID")), intMode > 0, "", "", "", "", "", "50px"))
                Response.Write("</td>")
                Response.Write("<td nowrap width='1%' valign='middle' class='BorderLeft BorderTop questext2" & IIf(blnShipToBreakup, " Bold BorderBottom", "") & "'>")

                'Response.Write("<input type='text' name='txtOrderQty' id='txtOrderQty' value='" & Format(dtItemHdr.Rows(0).Item("Qty"), "##0.##") & "' " _
                '    & " " & IIf(intMode > 0, IIf(blnGMaxModification, "onchange='calOrderQty()'", " onchange='CalcSetOrderQty()' "), " readOnly ") & " " _
                '    & " class='InputNoBorder questext2" & IIf(blnSizeBreakup Or blnShipToBreakup, " Bold", "") & "' style='width:80px;text-align:right; margin-right: 2px' TabIndex='13' />")

                Response.Write("<input type='text' name='txtOrderQty' id='txtOrderQty' value='" & Format(dtItemHdr.Rows(0).Item("Qty"), "##0.##") & "' " _
                    & " " & IIf(intMode > 0, IIf(blnShipToBreakup, " readOnly ", IIf(blnSizeBreakup AndAlso CStr(dtItemHdr.Rows(0).Item("ItemDistribution")) = "2", " readOnly ", "")), " readOnly ") & " " _
                    & " " & IIf(intMode > 0 And blnShipToBreakup, " onchange='CalcSetOrderQty()' ", IIf(bln_Divine_ItemDistribution, " onchange='calOrderQty1()' ", " onchange='calOrderQty()' ")) & " " _
                    & " class='InputNoBorder questext2 Bold' style='width:80px;text-align:right; margin-right: 2px' TabIndex='13' />")


                Response.Write("</td>")

                If blnSizeBreakup Then
                    For intSzCol = 0 To dtSetSizes.Rows.Count - 1
                        dblValue = 0 : strSzID = Trim(dtSetSizes.Rows(intSzCol).Item("SizeID"))
                        drSz = dtItemSizes.Select("SizeID = '" & strSzID & "'")
                        If drSz.Length > 0 Then dblValue = drSz(0).Item("OrderQty")

                        Response.Write("<td nowrap width='1%' valign='middle' class='BorderLeft BorderTop questext2" & IIf(blnShipToBreakup, " Bold BorderBottom", "") & "'>")
                        Response.Write("<input type='text' name='txtOrderQty" & strSzID & "' id='txtOrderQty" & strSzID & "' " _
                            & " value='" & Format(dblValue, "##0.##") & "' " _
                            & " onchange='CalcSizeOrderQty()' " & IIf(intMode > 0 And Not blnShipToBreakup And CStr(dtItemHdr.Rows(0).Item("ItemDistribution")) = "2", " ", " readOnly ") & " " _
                            & " class='InputNoBorder questext2 " & IIf(blnShipToBreakup, " Bold", "") & "' style='width:40px;text-align:right; margin-right: 2px' TabIndex='13' />")
                        Response.Write("</td>")
                    Next
                End If
                Response.Write("</tr>")
                ' ---------------------------------------------------------------------------------------
            Else
                ' --------- Order Qty -------------------------------------------------------------------
                Response.Write("<tr>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop" & IIf(blnShipToBreakup, " Bold BorderBottom", "") & "'>&nbsp;</td>")
                Response.Write("<td nowrap width='8%' colspan='2' valign='middle' class='BorderTop questext2" & IIf(blnShipToBreakup, " Bold BorderBottom", "") & "'>")
                Response.Write("&nbsp;Order Qty&nbsp;</td>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderLeft BorderTop questext2" & IIf(blnShipToBreakup, " Bold BorderBottom", "") & "'>")
                Response.Write(FrontObject.FillHTMLComboGenDef("cboUnit", "050", Trim(dtItemHdr.Rows(0).Item("UnitID")), intMode > 0, "", "", "", "", "", "50px"))
                Response.Write("</td>")
                Response.Write("<td nowrap width='1%' valign='middle' class='BorderLeft BorderTop questext2" & IIf(blnShipToBreakup, " Bold BorderBottom", "") & "'>")
                Response.Write("<input type='text' name='txtOrderQty' id='txtOrderQty' value='" & Format(dtItemHdr.Rows(0).Item("Qty"), "##0.##") & "' " _
                    & " " & IIf(intMode > 0 And Not blnSizeBreakup And Not blnShipToBreakup, " onchange='CalcSetOrderQty()' ", IIf(bln_Divine_ItemDistribution, " onchange='calOrderQty1()' ", " readOnly ")) & " " _
                    & " class='InputNoBorder questext2" & IIf(blnSizeBreakup Or blnShipToBreakup, " Bold", "") & "' style='width:80px;text-align:right; margin-right: 2px' TabIndex='13' />")
                Response.Write("</td>")
                If blnSizeBreakup Then
                    For intSzCol = 0 To dtSetSizes.Rows.Count - 1
                        dblValue = 0 : strSzID = Trim(dtSetSizes.Rows(intSzCol).Item("SizeID"))
                        drSz = dtItemSizes.Select("SizeID = '" & strSzID & "'")
                        If drSz.Length > 0 Then dblValue = drSz(0).Item("OrderQty")

                        Response.Write("<td nowrap width='1%' valign='middle' class='BorderLeft BorderTop questext2" & IIf(blnShipToBreakup, " Bold BorderBottom", "") & "'>")
                        Response.Write("<input type='text' name='txtOrderQty" & strSzID & "' id='txtOrderQty" & strSzID & "' " _
                            & " value='" & Format(dblValue, "##0.##") & "' " _
                            & " " & IIf(intMode > 0 And Not blnShipToBreakup, " onchange=" & IIf(blnGMaxModification, "'calOrderQty()'", "'CalcSizeOrderQty()' ") & "", " readOnly ") & " " _
                            & " class='InputNoBorder questext2 " & IIf(blnShipToBreakup, " Bold", "") & "' style='width:40px;text-align:right; margin-right: 2px' TabIndex='13' />")
                        Response.Write("</td>")
                    Next
                End If
                Response.Write("</tr>")
                ' ---------------------------------------------------------------------------------------

            End If
            ' --------- Price -----------------------------------------------------------------------
            If blnShowCommercialInfo Then
                Response.Write("<tr>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop'>&nbsp;</td>")
                Response.Write("<td nowrap width='8%' colspan='2' valign='middle' class='BorderTop questext2'>")
                Response.Write("&nbsp;Price&nbsp;</td>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderLeft BorderTop questext2'>")
                Response.Write("&nbsp;" & Trim(dtHdr.Rows(0).Item("CurrencyName")) & "&nbsp;")
                Response.Write("</td>")
                Response.Write("<td nowrap width='1%' valign='middle' class='BorderTop questext2'>")
                Response.Write("<input type='hidden' name='hdPrice' id='hdPrice'  value='" & Format(dtItemHdr.Rows(0).Item("Price"), "##0.00###") & "' />")
                Response.Write("<input type='text' name='txtPrice' id='txtPrice' onblur='changeValueofOrderQtynvalue()' " _
                    & " value='" & Format(dtItemHdr.Rows(0).Item("Price"), "##0.00###") & "' " _
                    & " " & IIf(blnEditPrice, " onchange=" & IIf(blnGMaxModification, "'calOrderQty();", "'CalcSizeOrderQty(); ") & IIf(blnModificationLog AndAlso Trim(strpRowID) <> "", "OpenReasonBox(this," & Chr(34) & "hdPriceChangeReason" & Chr(34) & ")'", ""), " readOnly ") _
                    & " class='InputNoBorder questext2" & IIf(blnSizeBreakup, " Bold", "") & "' style='width:80px;text-align:right;' TabIndex='13' />")
                Response.Write("<input type='hidden' name='hdPrice' id='hdPrice' value='" & Format(dtItemHdr.Rows(0).Item("Price"), "##0.00###") & "' />")
                Response.Write("</td>")
                If blnSizeBreakup Then
                    For intSzCol = 0 To dtSetSizes.Rows.Count - 1
                        dblValue = 0 : strSzID = Trim(dtSetSizes.Rows(intSzCol).Item("SizeID"))
                        drSz = dtItemSizes.Select("SizeID = '" & strSzID & "'")
                        If drSz.Length > 0 Then dblValue = drSz(0).Item("Price")
                        If dblValue <= 0 Then dblValue = dtItemHdr.Rows(0).Item("Price")

                        Response.Write("<td nowrap width='1%' valign='middle' class='BorderLeft BorderTop questext2'>")
                        Response.Write("<input type='text' name='txtPrice" & strSzID & "' id='txtPrice" & strSzID & "' " _
                            & " value='" & Format(dblValue, "##0.00###") & "' " _
                            & " " & IIf(blnEditPrice, " onchange=" & IIf(blnGMaxModification, "'calOrderQty()'", "'CalcSizeOrderQty()' ") & "", " readOnly ") & " " _
                            & " class='InputNoBorder questext2' style='width:40px;text-align:right; margin-right: 2px;" & IIf(blnGMaxModification, "Visibility:hidden", "") & "' TabIndex='13' />")
                        Response.Write("</td>")
                    Next
                End If
                Response.Write("</tr>")
            End If
            ' ---------------------------------------------------------------------------------------

            ' --------- Amount ----------------------------------------------------------------------
            If blnShowCommercialInfo Then
                Response.Write("<tr>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop'>&nbsp;</td>")
                Response.Write("<td nowrap width='8%' colspan='2' valign='middle' class='BorderTop questext2'>")
                Response.Write("&nbsp;Amount&nbsp;</td>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderLeft BorderTop questext2'>")
                Response.Write("&nbsp;" & Trim(dtHdr.Rows(0).Item("CurrencyName")) & "&nbsp;")
                Response.Write("</td>")
                Response.Write("<td nowrap width='1%' valign='middle' class='BorderTop questext2'>")
                If blnGMaxModification Then
                    Response.Write("<input type='text' name='txtAmount' id='txtAmount' readOnly value='" & Format(dtItemHdr.Rows(0).Item("Qty") * dtItemHdr.Rows(0).Item("Price"), "##0.00") & "' class='InputNoBorder questext2 Bold XXSmall' style='width:80px;text-align:right;' />")
                Else
                    Response.Write("<input type='text' name='txtAmount' id='txtAmount' readOnly value='" & Format(dtItemHdr.Rows(0).Item("Qty") * IIf(dtItemHdr.Rows(0).Item("AvgPrice") > 0, dtItemHdr.Rows(0).Item("AvgPrice"), dtItemHdr.Rows(0).Item("Price")), "##0.00") & "' class='InputNoBorder questext2 Bold XXSmall' style='width:80px;text-align:right;' />")
                End If

                Response.Write("</td>")
                If blnSizeBreakup Then
                    Response.Write("<td nowrap width='" & dtSetSizes.Rows.Count & "%' colspan='" & dtSetSizes.Rows.Count & "' valign='middle' class='BorderLeft BorderTop questext2'>&nbsp;</td>")
                End If
                Response.Write("</tr>")
            End If
            ' ---------------------------------------------------------------------------------------

            ' --------- Purchase Price --------------------------------------------------------------
            If Val(strPOTypeID) = 41 Or blnVendorPrice Then
                Response.Write("<tr>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop'>&nbsp;</td>")
                Response.Write("<td nowrap width='8%' colspan='2' valign='middle' class='BorderTop questext2'>")
                Response.Write("&nbsp;Purchase Price&nbsp;</td>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderLeft BorderTop questext2'>")
                Response.Write("<input type='text' name='hdPurCurrencyName' id='hdPurCurrencyName' value='" & dtHdr.Rows(0).Item("PurCurrencyName") & "' style=width:0px; height:0px' TabIndex='961' onfocus='ShowPurCurrency()' />")
                Response.Write("<input type='hidden' name='hdPurCurrencyID' id='hdPurCurrencyID' value='" & dtHdr.Rows(0).Item("PurCurrencyID") & "' />")
                If intMode > 0 Then Response.Write("<a class='questions' id='ancPurCurrName' href='javascript:OpenCurrencyHelp()'>")
                Response.Write("" & dtHdr.Rows(0).Item("PurCurrencyName") & "</a>&nbsp;")
                Response.Write("</td>")
                Response.Write("<td nowrap width='1%' valign='middle' class='BorderTop questext2'>")
                Response.Write("<input type='text' name='txtPurPrice' id='txtPurPrice' " _
                    & " value='" & Format(dtItemHdr.Rows(0).Item("PurPrice"), "##0.00###") & "' " _
                    & " " & IIf(intMode > 0, " onchange=" & IIf(blnGMaxModification, "'calOrderQty()'", "'CalcSizeOrderQty()' ") & "", " readOnly ") _
                    & " class='InputNoBorder questext2" & IIf(blnSizeBreakup, " Bold", "") & "' style='width:80px;text-align:right;' TabIndex='13' />")
                Response.Write("<input type='hidden' name='hdPurPrice' id='hdPurPrice' value='" & Format(dtItemHdr.Rows(0).Item("PurPrice"), "##0.00###") & "' />")
                Response.Write("</td>")
                If blnSizeBreakup Then
                    For intSzCol = 0 To dtSetSizes.Rows.Count - 1
                        dblValue = 0 : strSzID = Trim(dtSetSizes.Rows(intSzCol).Item("SizeID"))
                        drSz = dtItemSizes.Select("SizeID = '" & strSzID & "'")
                        If drSz.Length > 0 Then dblValue = drSz(0).Item("PurPrice")
                        If dblValue <= 0 Then dblValue = dtItemHdr.Rows(0).Item("PurPrice")

                        Response.Write("<td nowrap width='1%' valign='middle' class='BorderLeft BorderTop questext2'>")
                        Response.Write("<input type='text' name='txtPurPrice" & strSzID & "' id='txtPurPrice" & strSzID & "' value='" & Format(dblValue, "##0.00###") & "' " _
                            & " " & IIf(intMode > 0, " onchange=" & IIf(blnGMaxModification, "'calOrderQty()'", "'CalcSizeOrderQty()' ") & "", " readOnly ") & " " _
                            & " class='InputNoBorder questext2' style='width:40px;text-align:right; margin-right: 2px;" & IIf(blnGMaxModification, "Visibility:hidden", "") & "' TabIndex='13' />")
                        Response.Write("</td>")
                    Next
                End If
                Response.Write("</tr>")
            End If
            ' ---------------------------------------------------------------------------------------

            ' --------- Purchase Amount -------------------------------------------------------------
            If Val(strPOTypeID) = 41 Or blnVendorPrice Then
                Response.Write("<tr>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop'>&nbsp;</td>")
                Response.Write("<td nowrap width='8%' colspan='2' valign='middle' class='BorderTop questext2'>")
                Response.Write("&nbsp;Purchase Amount&nbsp;</td>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderLeft BorderTop questext2'>")
                If intMode > 0 Then Response.Write("<a class='questions' id='ancPurCurrName' href='javascript:OpenCurrencyHelp()'>")
                Response.Write("" & dtHdr.Rows(0).Item("PurCurrencyName") & "</a>&nbsp;")
                Response.Write("</td>")
                Response.Write("<td nowrap width='1%' valign='middle' class='BorderTop questext2'>")
                If blnGMaxModification Then
                    Response.Write("<input type='text' name='txtPurAmount' id='txtPurAmount' readOnly value='" & Format(dtItemHdr.Rows(0).Item("Qty") * dtItemHdr.Rows(0).Item("PurPrice"), "##0.00") & "' class='InputNoBorder questext2 Bold XXSmall' style='width:80px;text-align:right' />")
                Else
                    Response.Write("<input type='text' name='txtPurAmount' id='txtPurAmount' readOnly value='" & Format(dtItemHdr.Rows(0).Item("Qty") * IIf(dtItemHdr.Rows(0).Item("AvgPurPrice") > 0, dtItemHdr.Rows(0).Item("AvgPurPrice"), dtItemHdr.Rows(0).Item("PurPrice")), "##0.00") & "' class='InputNoBorder questext2 Bold XXSmall' style='width:80px;text-align:right' />")
                End If

                Response.Write("</td>")
                If blnSizeBreakup Then
                    Response.Write("<td nowrap width='" & dtSetSizes.Rows.Count & "%' colspan='" & dtSetSizes.Rows.Count & "' valign='middle' class='BorderLeft BorderTop questext2'>&nbsp;</td>")
                End If
                Response.Write("</tr>")
            End If
            ' ---------------------------------------------------------------------------------------

            ' --------- Retail Price ----------------------------------------------------------------
            If blnShowCommercialInfo Then
                Response.Write("<tr>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop'>&nbsp;</td>")
                Response.Write("<td nowrap width='8%' colspan='2' valign='middle' class='BorderTop questext2'>")
                'Response.Write("&nbsp;Retail Price&nbsp;</td>")
                ''Dynamic Caption Added By Niraj For Client Source One Date 20-Aprl-2015
                Response.Write("&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "60")) & "&nbsp;</td>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderLeft BorderTop questext2'>")
                Response.Write("&nbsp;" & Trim(dtHdr.Rows(0).Item("CurrencyName")) & "&nbsp;")
                Response.Write("</td>")
                Response.Write("<td nowrap width='1%' valign='middle' class='BorderTop questext2'>")
                Response.Write("<input type='text' name='txtRetailPrice' id='txtRetailPrice' " & IIf(blnEditPrice, " onblur='checkNumeric(this,0)' ", " readOnly ") & " value='" & Format(dtItemHdr.Rows(0).Item("LDP"), "##0.00###") & "' class='InputNoBorder questext2' style='width: 80px; text-align:right;' TabIndex='13' />")
                Response.Write("</td>")
                If blnSizeBreakup Then
                    Response.Write("<td nowrap width='" & dtSetSizes.Rows.Count & "%' colspan='" & dtSetSizes.Rows.Count & "' valign='middle' class='BorderLeft BorderTop questext2'>&nbsp;</td>")
                End If
                Response.Write("</tr>")
            End If
            ' ---------------------------------------------------------------------------------------

            ' --------- Shipped Qty -----------------------------------------------------------------
            If Trim(strpRowID) <> "" Then
                Response.Write("<tr>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop'>&nbsp;</td>")
                Response.Write("<td nowrap width='8%' colspan='2' valign='middle' class='BorderTop questext2'>")
                Response.Write("&nbsp;Shipped Qty&nbsp;</td>")
                Response.Write("<td nowrap width='1%' colspan='2' valign='middle' class='BorderLeft BorderTop questions'>")
                Response.Write("<input type='text' name='txtShippedQty' id='txtShippedQty' value='" & Format(dtItemHdr.Rows(0).Item("ShippedQty"), "##0.##") & "' readOnly onclick='OpenInvoice(" & Chr(34) & strpRowID & Chr(34) & ")' class='InputNoBorder questions Bold' style='width:95%;text-align:right; cursor: pointer' TabIndex='13' />")
                Response.Write("</td>")
                If blnSizeBreakup Then
                    Response.Write("<td nowrap width='" & dtSetSizes.Rows.Count & "%' colspan='" & dtSetSizes.Rows.Count & "' valign='middle' class='BorderLeft BorderTop questext2'>&nbsp;</td>")
                End If
                Response.Write("</tr>")
            End If
            ' ---------------------------------------------------------------------------------------
            ' --------- Original Price --------------------------------------------------------------
            'If blnOriginalPrice Then
            Response.Write("<tr>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop'>&nbsp;</td>")
            Response.Write("<td nowrap width='8%' colspan='2' valign='middle' class='BorderTop questext2'>")
            Response.Write("&nbsp;Original Price&nbsp;</td>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderLeft BorderTop questext2'>")
            Response.Write("&nbsp;</td>")
            Response.Write("<td nowrap width='1%' valign='middle' class='BorderTop questext2'>")
            If (IsDBNull(dtItemHdr.Rows(0).Item("OriginalPrice"))) Then
                dtItemHdr.Rows(0).Item("OriginalPrice") = dtItemHdr.Rows(0).Item("Price")
            End If
            Response.Write("<input type='text' name='txtOriginalPrice' id='txtOriginalPrice' " _
                & " value='" & Format(dtItemHdr.Rows(0).Item("OriginalPrice"), "##0.00###") & "' " _
                & " " & IIf(intMode > 0 And blnOriginalPrice, " onchange=" & IIf(blnGMaxModification, "'calOrderQty()'", "'CalcSizeOriginalPrice()' ") & "", " readOnly ") _
                & " class='InputNoBorder questext2" & IIf(blnSizeBreakup, " Bold", "") & "' style='width:80px;text-align:right;' TabIndex='13' />")
            Response.Write("<input type='hidden' name='hdOriginalPrice' id='hdOriginalPrice' value='" & Format(dtItemHdr.Rows(0).Item("OriginalPrice"), "##0.00###") & "' />")
            Response.Write("</td>")
            If blnSizeBreakup Then
                For intSzCol = 0 To dtSetSizes.Rows.Count - 1
                    dblValue = 0 : strSzID = Trim(dtSetSizes.Rows(intSzCol).Item("SizeID"))
                    drSz = dtItemSizes.Select("SizeID = '" & strSzID & "'")
                    If drSz.Length > 0 Then dblValue = IIf(IsDBNull(drSz(0).Item("OriginalPrice")), 0, drSz(0).Item("OriginalPrice"))
                    If dblValue <= 0 Then dblValue = dtItemHdr.Rows(0).Item("OriginalPrice")

                    Response.Write("<td nowrap width='1%' valign='middle' class='BorderLeft BorderTop questext2'>")
                    Response.Write("<input type='text' name='txtOriginalPrice" & strSzID & "' id='txtOriginalPrice" & strSzID & "' value='" & Format(dblValue, "##0.00###") & "' " _
                        & " " & IIf(intMode > 0 And blnOriginalPrice, " onchange=" & IIf(blnGMaxModification, "'calOrderQty()'", "'CalcSizeOriginalPrice()' ") & "", " readOnly ") & " " _
                        & " class='InputNoBorder questext2' style='width:40px;text-align:right; margin-right: 2px;" & IIf(blnGMaxModification, "Visibility:hidden", "") & "' TabIndex='13' />")
                    Response.Write("</td>")
                Next
            End If
            Response.Write("</tr>")
            'End If
            ' ---------------------------------------------------------------------------------------

            Response.Write("</table>")

        End Sub

#End Region
#Region " PO WITH BARCODES "
        Public Sub DisplayPOItemWithBarcode()


            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "POItemBarcode")
            Response.Write("<table name='exHdrPOItemBarcode' id='exHdrPOItemBarcode' " _
                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "POItemBarcode" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgPOItemBarcode' id='exImgPOItemBarcode' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='3' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='ancPOItemBarcode' name='ancPOItemBarcode' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "POItemBarcode" & Chr(34) & ")'>")
            Response.Write("Size group with barcode and item ID</a></td>")

            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver BorderLeftWhite'>")
            If intMode <> 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='CallSubmit()'/>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "POItemBarcode" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr id='exPOItemBarcode' name='exPOItemBarcode' " _
                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderRightSilver silver'>")
            DisplayPOItemWithBarcodeDetails()
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub

        Public Sub DisplayPOItemWithBarcodeDetails()

            Dim intRow As Integer
            Dim strValue As String
            Dim dblValue As String
            Dim blnSizeBreakup, blnShipToBreakup As Boolean
            Dim drSz() As DataRow
            ' --------- Initialize Variables --------------------------------------------------------
            blnSizeBreakup = dtSetSizes.Rows.Count > 1 And Trim(dtSetSizes.Rows(0).Item("SizeID")) <> ""
            If Trim(strpRowID) <> "" And dtItemHdr.Rows(0).Item("Qty") > 0 And dtShipToQty.Rows.Count < 1 Then
                blnShipToBreakup = False
            Else
                blnShipToBreakup = dtShipTo.Rows.Count > 1
            End If
            ' ---------------------------------------------------------------------------------------

            Response.Write("<table cellpadding='1' cellspacing='0' border='0' width='100%'>")

            ' --------- Column Heading --------------------------------------------------------------
            If blnSizeBreakup Then
                Response.Write("<tr class='silver'>")
                Response.Write("<td nowrap width='11%' colspan='5' align='left' valign='middle' class='BorderTopWhite questext2 Bold'>Style:" & Replace(dtItemHdr.Rows(0).Item("CustomerItemRef"), "'", "&#039;") & "</td>")
                For intSzCol = 0 To dtSetSizes.Rows.Count - 1
                    Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderLeftWhite BorderTopWhite questext2 Bold'>")
                    Response.Write(Trim(dtSetSizes.Rows(intSzCol).Item("SizeDescr")) _
                        & "<input type='hidden' name='hdSetSizeID' id='hdSetSizeID' value='" & Trim(dtSetSizes.Rows(intSzCol).Item("SizeID")) & "' />")
                    Response.Write("&nbsp;</td>")
                Next
                Response.Write("</tr>")
            End If
            ' ---------------------------------------------------------------------------------------

            '===========================Added by Vinay Rai on 13-Jul-2015 to calculate Distribution============================
            If (blnGMaxModification OrElse bln_Divine_ItemDistribution) And blnSizeBreakup Then
                Response.Write("<tr id='trDist' name='trDist' style='Display:" & IIf(Val(dtItemHdr.Rows(0).Item("ItemDistribution")) = 2, "none", "''") & ";'>")
                Response.Write("<td nowrap width='11%' colspan='5' align='right' valign='middle' class='BorderTopWhite questext2 Bold'>Distribution&nbsp;</td>")
                For intRatio = 0 To dtSetSizes.Rows.Count - 1
                    dblValue = 0 : strSzID = Trim(dtSetSizes.Rows(intRatio).Item("SizeID"))
                    drSz = dtItemSizes.Select("SizeID = '" & strSzID & "'")
                    If drSz.Length > 0 Then dblValue = drSz(0).Item("DstFactor")
                    Response.Write("<td nowrap width='1%' valign='middle' class='BorderLeft BorderTop questext2'>")
                    Response.Write("<input type='text' name='txtDistr" & Trim(dtSetSizes.Rows(intRatio).Item("SizeID")) & "' id='txtDistr" & Trim(dtSetSizes.Rows(intRatio).Item("SizeID")) & "' " _
                        & " value='" & Format(dblValue, "##0.##") & "' " _
                        & " " & IIf(intMode > 0, IIf(blnShipToBreakup, IIf(bln_Divine_ItemDistribution, " onchange='CalcShipToOrderQty_ColorWiseStyle()' ", " onchange='CalculateMultiColor(1)' "), IIf(bln_Divine_ItemDistribution, " onchange='calOrderQty1()' ", " onchange='calOrderQty()' ")), " readOnly ") & " " _
                        & " class='InputNoBorder questext2' style='width:40px;text-align:right;' TabIndex='13' />")
                    Response.Write("</td>")
                Next
                Response.Write("</tr>")
            End If
            '=================================================================================================================

            ' ---------------------------------------------------------------------------------------
            If blnGMaxModification Then
                ' --------- Order Qty -------------------------------------------------------------------
                Response.Write("<tr>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop" & IIf(blnShipToBreakup, " Bold BorderBottom", "") & "'>&nbsp;</td>")
                Response.Write("<td nowrap width='8%' colspan='2' valign='middle' class='BorderTop questext2" & IIf(blnShipToBreakup, " Bold BorderBottom", "") & "'>")
                Response.Write("&nbsp;EAN No&nbsp;</td>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderLeft BorderTop questext2" & IIf(blnShipToBreakup, " Bold BorderBottom", "") & "'>")
                Response.Write(FrontObject.FillHTMLComboGenDef("cboUnit", "050", Trim(dtItemHdr.Rows(0).Item("UnitID")), intMode > 0, "", "", "", "", "", "50px"))
                Response.Write("</td>")
                Response.Write("<td nowrap width='1%' valign='middle' class='BorderLeft BorderTop questext2" & IIf(blnShipToBreakup, " Bold BorderBottom", "") & "'>")

                'Response.Write("<input type='text' name='txtOrderQty' id='txtOrderQty' value='" & Format(dtItemHdr.Rows(0).Item("Qty"), "##0.##") & "' " _
                '    & " " & IIf(intMode > 0, IIf(blnGMaxModification, "onchange='calOrderQty()'", " onchange='CalcSetOrderQty()' "), " readOnly ") & " " _
                '    & " class='InputNoBorder questext2" & IIf(blnSizeBreakup Or blnShipToBreakup, " Bold", "") & "' style='width:80px;text-align:right; margin-right: 2px' TabIndex='13' />")

                Response.Write("<input type='text' name='txtOrderQty' id='txtOrderQty' value='" & Format(dtItemHdr.Rows(0).Item("Qty"), "##0.##") & "' " _
                    & " " & IIf(intMode > 0, IIf(blnShipToBreakup, " readOnly ", IIf(blnSizeBreakup AndAlso CStr(dtItemHdr.Rows(0).Item("ItemDistribution")) = "2", " readOnly ", "")), " readOnly ") & " " _
                    & " " & IIf(intMode > 0 And blnShipToBreakup, " onchange='CalcSetOrderQty()' ", IIf(bln_Divine_ItemDistribution, " onchange='calOrderQty1()' ", " onchange='calOrderQty()' ")) & " " _
                    & " class='InputNoBorder questext2 Bold' style='width:40px;text-align:right;' TabIndex='13' />")


                Response.Write("</td>")

                If blnSizeBreakup Then
                    For intSzCol = 0 To dtSetSizes.Rows.Count - 1
                        dblValue = 0 : strSzID = Trim(dtSetSizes.Rows(intSzCol).Item("SizeID"))
                        drSz = dtItemSizes.Select("SizeID = '" & strSzID & "'")
                        If drSz.Length > 0 Then dblValue = drSz(0).Item("OrderQty")

                        Response.Write("<td nowrap width='1%' valign='middle' class='BorderLeft BorderTop questext2" & IIf(blnShipToBreakup, " Bold BorderBottom", "") & "'>")
                        Response.Write("<input type='text' name='txtOrderQty" & strSzID & "' id='txtOrderQty" & strSzID & "' " _
                            & " value='" & Format(dblValue, "##0.##") & "' " _
                            & " onchange='CalcSizeOrderQty()' " & IIf(intMode > 0 And Not blnShipToBreakup And CStr(dtItemHdr.Rows(0).Item("ItemDistribution")) = "2", " ", " readOnly ") & " " _
                            & " class='InputNoBorder questext2 " & IIf(blnShipToBreakup, " Bold", "") & "' style='width:120px;text-align:left' TabIndex='13' />")
                        Response.Write("</td>")
                    Next
                End If
                Response.Write("</tr>")
                ' ---------------------------------------------------------------------------------------
            Else
                ' --------- EAN No  -------------------------------------------------------------------
                Response.Write("<tr>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop" & IIf(blnShipToBreakup, " Bold BorderBottom", "") & "'>&nbsp;</td>")
                Response.Write("<td nowrap width='8%' colspan='2' valign='middle' class='BorderTop questext2" & IIf(blnShipToBreakup, " Bold BorderBottom", "") & "'>")
                Response.Write("&nbsp;EAN No&nbsp;</td>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderLeft BorderTop questext2" & IIf(blnShipToBreakup, " Bold BorderBottom", "") & "'>")

                Response.Write("</td>")
                Response.Write("<td nowrap width='1%' valign='middle' class='BorderLeft BorderTop questext2" & IIf(blnShipToBreakup, " Bold BorderBottom", "") & "'>")

                Response.Write("</td>")
                If blnSizeBreakup Then
                    For intSzCol = 0 To dtSetSizes.Rows.Count - 1
                        dblValue = 0 : strSzID = Trim(dtSetSizes.Rows(intSzCol).Item("SizeID"))
                        drSz = dtItemSizes.Select("SizeID = '" & strSzID & "'")
                        If drSz.Length > 0 Then
                            If Not IsDBNull(drSz(0).Item("EANNo").ToString()) Then
                                dblValue = drSz(0).Item("EANNo").ToString()
                            End If

                        End If


                        Response.Write("<td nowrap width='1%' valign='middle' class='BorderLeft BorderTop questext2" & IIf(blnShipToBreakup, " Bold BorderBottom", "") & "'>")
                        Response.Write("<input type='text' name='txtBarcode" & strSzID & "' id='txtBarcode" & strSzID & "' " _
                            & " value='" & dblValue & "' " _
                            & " " & " " _
                            & " class='InputNoBorder questext2 " & IIf(blnShipToBreakup, " Bold", "") & "' style='width:120px;text-align:left;' TabIndex='13' />")
                        Response.Write("</td>")
                    Next
                End If
                Response.Write("</tr>")
                ' ---------------------------------------------------------------------------------------

            End If
            ' ---------  -----------------------------------------------------------------------
            If blnShowCommercialInfo Then
                Response.Write("<tr>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop'>&nbsp;</td>")
                Response.Write("<td nowrap width='8%' colspan='2' valign='middle' class='BorderTop questext2'>")
                Response.Write("&nbsp;Item Id&nbsp;</td>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderLeft BorderTop questext2'>")

                Response.Write("</td>")
                Response.Write("<td nowrap width='1%' valign='middle' class='BorderTop questext2'>")

                Response.Write("</td>")
                If blnSizeBreakup Then
                    For intSzCol = 0 To dtSetSizes.Rows.Count - 1
                        dblValue = 0 : strSzID = Trim(dtSetSizes.Rows(intSzCol).Item("SizeID"))
                        drSz = dtItemSizes.Select("SizeID = '" & strSzID & "'")
                        If drSz.Length > 0 Then
                            If Not IsDBNull(drSz(0).Item("ItemCode").ToString()) Then
                                dblValue = drSz(0).Item("ItemCode").ToString()
                            End If

                        End If

                        Response.Write("<td nowrap width='1%' valign='middle' class='BorderLeft BorderTop questext2'>")
                        Response.Write("<input type='text' name='txtItemId" & strSzID & "' id='txtItemId" & strSzID & "' " _
                            & " value='" & dblValue & "' " _
                            & " " & " " _
                            & " class='InputNoBorder questext2' style='width:120px;text-align:left;" & IIf(blnGMaxModification, "Visibility:hidden", "") & "' TabIndex='13' />")
                        Response.Write("</td>")
                    Next
                End If
                Response.Write("</tr>")
            End If
            ' ---------------------------------------------------------------------------------------

            Response.Write("</table>")

        End Sub




#End Region
#Region " PO Item - Delivery Dates "
        Public Sub DisplayPOItemDates()
            Dim strDateSummary As String

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "POItemDates")

            ' --------- Calulate Date Summaries -----------------------------------------------------
            strDateSummary = ""
            If Not IsDBNull(dtItemHdr.Rows(0).Item("ShipDt")) Then
                strDateSummary = "Shipment Date " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ShipDt"))
            ElseIf Not IsDBNull(dtItemHdr.Rows(0).Item("ExtendedDt")) Then
                If dtItemHdr.Rows(0).Item("NoOfExtension") > 0 Then strDateSummary &= FrontObject.GetNthString(dtItemHdr.Rows(0).Item("NoOfExtension")) & "&nbsp;"
                strDateSummary &= "Delivery Extn.:&nbsp;" _
                    & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ExtendedDt"))
            ElseIf Not IsDBNull(dtItemHdr.Rows(0).Item("ShipTargetDt")) Then
                strDateSummary = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & ":&nbsp;" _
                    & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ShipTargetDt"))
            ElseIf blnShowCommercialInfo And Not IsDBNull(dtItemHdr.Rows(0).Item("ConfirmDelDt")) Then
                strDateSummary = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & ":&nbsp;" _
                    & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ConfirmDelDt"))
            Else
                strDateSummary = IIf(blnShowCustomer, "Receipt", "Issue") & " Date:&nbsp;" _
                    & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ReciptDate"))
            End If
            ' ---------------------------------------------------------------------------------------

            Response.Write("<table name='exHdrPOItemDates' id='exHdrPOItemDates' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "POItemDates" & Chr(34) & ", true)' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgPOItemDates' id='exImgPOItemDates' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='2' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='POItemDates' name='POItemDates' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "POItemDates" & Chr(34) & ", true)'>")
            Response.Write("Delivery Dates")
            Response.Write("</a></td>")
            Response.Write("<td id='exPOItemDatesNot' name='exPOItemDatesNot' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "none", "") & "' " _
                & " nowrap colspan='2' align='right' valign='middle' class='BorderTopSilver BorderLeftWhite questext2'>")
            Response.Write("&nbsp;" & strDateSummary & "&nbsp;</td>")

            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver BorderRightSilver BorderLeftWhite'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")

            Response.Write("</tr>")

            Response.Write("<tr id='exPOItemDates' name='exPOItemDates' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderRightSilver white'>")
            DisplayPOItemDateList()
            Response.Write("</td>")
            Response.Write("</tr>")


            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub
        Public Sub DisplayPOItemDateList()
            Dim bEditable As Boolean
            Dim dblDays As Double

            ' ====== PO Item Dates ==================================================================================
            Response.Write("<table cellpadding='1' cellspacing='0' border='0' width='100%'>")
            ' --------- Delivery Date ---------------------------------------------------------------
            Response.Write("<tr style='display: " & IIf(blnShowCommercialInfo, "", "none") & "'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop'>&nbsp;</td>")
            Response.Write("<td nowrap width='98%' valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write("&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "&nbsp;</td>")
            Response.Write("<td nowrap width='1%' valign='middle' class='BorderTop questext2'>")

            Response.Write(FrontObject.GetC1DateTextHTML("txtDelvTgtDt", "hdDelvTgtDt", CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("DeliveryDt")), , intMode > 0, False, , , "OnDeliveryDateChanged(false)"))
            Response.Write("<input id='hdDelvTgtDt2' name='hdDelvTgtDt2' type='hidden' value='" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("DeliveryDt")) & "' />")
            Response.Write("</td>")
            ' ---------------------------------------------------------------------------------------

            ' --------- Vessel Sail-Out Day Of Week -------------------------------------------------
            Response.Write("<tr id='trVesselSailOutDayOfWeek' name='trVesselSailOutDayOfWeek' style='display: " & IIf(blnShowCommercialInfo And Val(dtItemHdr.Rows(0).Item("VesselSailOutDayOfWeek")) > 0, "", "none") & "'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop BorderLeft'>&nbsp;</td>")
            Response.Write("<td nowrap width='98%' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;Vessel Sail-Out&nbsp;</td>")
            Response.Write("<td nowrap width='1%' valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write("<input type='text' name='txtVesselSailOutDayOfWeek' id='txtVesselSailOutDayOfWeek' value='" & Convert.ToDateTime("07-Apr-2012").AddDays(Val(dtItemHdr.Rows(0).Item("VesselSailOutDayOfWeek"))).ToString("dddd") & "' readonly class='InputNoBorder questext2' style='width:120px' />")
            Response.Write("<input type='hidden' name='hdVesselSailOutDayOfWeek' id='hdVesselSailOutDayOfWeek' value='" & Format(dtItemHdr.Rows(0).Item("VesselSailOutDayOfWeek"), "##0.##") & "' />")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' ---------------------------------------------------------------------------------------

            ' --------- Padding Days ----------------------------------------------------------------
            If IsPaddingFromConfirmDeliveryDate Then
                Response.Write("<tr style='display: " & IIf(blnShowCommercialInfo And Val(dtHdr.Rows(0).Item("PaddingDays")) > 0, "", "none") & "'>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop BorderLeft'>&nbsp;</td>")
                Response.Write("<td nowrap width='98%' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;Padding&nbsp;</td>")
                Response.Write("<td nowrap width='1%' valign='middle' class='BorderRight BorderTop questext2'>")
                Response.Write("<input type='text' name='txtPaddingDays' id='txtPaddingDays' value='" & Format(dtHdr.Rows(0).Item("PaddingDays"), "##0.##") & "' readonly class='InputNoBorder questext2' style='width:60px;text-align:right' />")
                Response.Write("&nbsp;days</td>")
                Response.Write("</tr>")
            End If
            ' ---------------------------------------------------------------------------------------

            ' --------- Confirm Delivery Date -------------------------------------------------------
            bEditable = intMode > 0 And IsDBNull(dtItemHdr.Rows(0).Item("ExtendedDt"))
            Response.Write("<tr style='display: " & IIf(blnShowCommercialInfo, "", "none") & "'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop'>&nbsp;</td>")
            Response.Write("<td nowrap width='98%' valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write("&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "&nbsp;</td>")
            Response.Write("<td nowrap width='1%' valign='middle' class='BorderTop questext2'>")
            Response.Write(FrontObject.GetC1DateTextHTML("txtConfirmDelDt", "hdConfirmDelDt", CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ConfirmDelDt")), , bEditable, True, , , "OnConfirmDeliveryDateChanged(false)"))
            Response.Write("<input id='hdConfirmDelDt2' name='hdConfirmDelDt2' type='hidden' value='" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ConfirmDelDt")) & "' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ---------------------------------------------------------------------------------------

            ' --------- Padding Days ----------------------------------------------------------------
            If Not IsPaddingFromConfirmDeliveryDate Then
                Response.Write("<tr style='display: " & IIf(blnShowCommercialInfo And Val(dtHdr.Rows(0).Item("PaddingDays")) > 0, "", "none") & "'>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop BorderLeft'>&nbsp;</td>")
                Response.Write("<td nowrap width='98%' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;Padding&nbsp;</td>")
                Response.Write("<td nowrap width='1%' valign='middle' class='BorderRight BorderTop questext2'>")
                Response.Write("<input type='text' name='txtPaddingDays' id='txtPaddingDays' value='" & Format(dtHdr.Rows(0).Item("PaddingDays"), "##0.##") & "' readonly class='InputNoBorder questext2' style='width:60px;text-align:right' />")
                Response.Write("&nbsp;days</td>")
                Response.Write("</tr>")
            End If
            ' ---------------------------------------------------------------------------------------

            ' --------- Cut-off Days ----------------------------------------------------------------
            Response.Write("<tr id='trCutOffDay' name='trCutOffDay' style='display: " & IIf(blnShowCommercialInfo And Val(dtItemHdr.Rows(0).Item("CutOffDays")) > 0, "", "none") & "'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop BorderLeft'>&nbsp;</td>")
            Response.Write("<td nowrap width='98%' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;Cut-off&nbsp;</td>")
            Response.Write("<td nowrap width='1%' valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write("<input type='text' name='txtCutOffDays' id='txtCutOffDays' value='" & Format(dtItemHdr.Rows(0).Item("CutOffDays"), "##0.##") & "' readOnly class='InputNoBorder questext2' style='width:60px;text-align:right' />")
            Response.Write("&nbsp;days</td>")
            Response.Write("</tr>")
            ' ---------------------------------------------------------------------------------------

            ' --------- Shipment Target Date --------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop'>&nbsp;</td>")
            Response.Write("<td nowrap width='98%' valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write("&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & "&nbsp;</td>")
            Response.Write("<td nowrap width='1%' valign='middle' class='BorderTop questext2'>")
            Response.Write(FrontObject.GetC1DateTextHTML("txtShipTargetDt", "hdShipTargetDt", CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ShipTargetDt")), , intMode > 0, False, , , "OnShipTargetDateChanged(false)"))
            Response.Write("<input id='hdShipTargetDt2' name='hdShipTargetDt2' type='hidden' value='" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ShipTargetDt")) & "' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ---------------------------------------------------------------------------------------

            ' --------- Ship Term Days --------------------------------------------------------------
            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~76")) > 0 Then
                dblDays = Val(dtHdr.Rows(0).Item("VendorShipTermDays"))
            Else : dblDays = Val(dtHdr.Rows(0).Item("ShipTermDays"))
            End If
            Response.Write("<tr style='display: " & IIf(dblDays > 0, "", "none") & "'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop BorderLeft'>&nbsp;</td>")
            Response.Write("<td nowrap width='98%' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;Transportation&nbsp;</td>")
            Response.Write("<td nowrap width='1%' valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write("<input type='text' name='txtShipTermDays' id='txtShipTermDays' value='" & Format(dblDays, "##0.##") & "' readOnly class='InputNoBorder questext2' style='width:60px;text-align:right' />")
            Response.Write("&nbsp;days</td>")
            Response.Write("</tr>")
            ' ---------------------------------------------------------------------------------------

            ' --------- Ex Factory Date -------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop'>&nbsp;</td>")
            Response.Write("<td nowrap width='98%' valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write("&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "&nbsp;</td>")
            Response.Write("<td nowrap width='1%' valign='middle' class='BorderTop questext2'>")
            Response.Write(FrontObject.GetC1DateTextHTML("txtExFactoryDt", "hdExFactoryDt", CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ExFactory")), , bEditable, False))
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ---------------------------------------------------------------------------------------

            ' --------- In DC Date ------------------------------------------------------------------
            Response.Write("<tr style='display: " & IIf(blnShowCommercialInfo, "", "none") & "'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop'>&nbsp;</td>")
            Response.Write("<td nowrap width='98%' valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write("&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "26")) & "&nbsp;</td>")
            Response.Write("<td nowrap width='1%' valign='middle' class='BorderTop questext2'>")
            Response.Write(FrontObject.GetC1DateTextHTML("txtDCDt", "hdDCDt", CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("InDCDate")), , intMode > 0, False))
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ---------------------------------------------------------------------------------------

            ' --------- In Store Date ---------------------------------------------------------------
            Response.Write("<tr style='display: " & IIf(blnShowCommercialInfo, "", "none") & "'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop'>&nbsp;</td>")
            Response.Write("<td nowrap width='98%' valign='middle' class='BorderRight BorderTop questext2'>")
            Response.Write("&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "27")) & "&nbsp;</td>")
            Response.Write("<td nowrap width='1%' valign='middle' class='BorderTop questext2'>")
            Response.Write(FrontObject.GetC1DateTextHTML("txtStoreDt", "hdStoreDt", CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("InStoreDate")), , intMode > 0, False))
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ---------------------------------------------------------------------------------------

            ' --------- PO ETD ----------------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop'>&nbsp;</td>")
            Response.Write("<td nowrap width='98%' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & "&nbsp;</td>")
            Response.Write("<td nowrap width='1%' valign='middle' class='BorderTop questext2'>")
            Response.Write(FrontObject.GetC1DateTextHTML("txtETD", "hdETD", CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ETD")), , intMode > 0, False))
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ---------------------------------------------------------------------------------------

            ' --------- Delivery Extension ----------------------------------------------------------
            If Trim(dtItemHdr.Rows(0).Item("pRowID")) <> "" And Not IsDBNull(dtItemHdr.Rows(0).Item("ConfirmDelDt")) And Not IsDBNull(dtItemHdr.Rows(0).Item("MinConfirmDelDt")) Then
                'Response.Write("<tr>")
                Response.Write("<tr style='display: " & IIf(blnShowCommercialInfo, "", "none") & "'>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop'>&nbsp;</td>")
                Response.Write("<td nowrap width='98%' valign='middle' class='BorderRight BorderTop questext2'>")
                If dtItemHdr.Rows(0).Item("NoOfExtension") > 0 Then
                    Response.Write("&nbsp;" & FrontObject.GetNthString(dtItemHdr.Rows(0).Item("NoOfExtension")))
                End If
                Response.Write("&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "28")) & "&nbsp;</td>")
                Response.Write("<td nowrap width='1%' valign='middle' class='BorderTop questext2'>")
                Response.Write("<input id='txtExtendedDt' name='txtExtendedDt' type='text' maxLength='11' value='" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ExtendedDt")) & "' readonly class='InputNoBorder questext2' style='width:90px' />")
                Response.Write("<IMG style='CURSOR: pointer' onclick='javascript:CallForm(" & Chr(34) & "EXDLY" & Chr(34) & "," & Chr(34) & Chr(34) & ")' alt='Delivery " & Replace(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "28")), "'", "") & "' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/redo.gif' name='imgDlyExtn' TabIndex='83'>")
                Response.Write("</td>")
                Response.Write("</tr>")
            End If
            ' ---------------------------------------------------------------------------------------

            ' --------- Shipped On ------------------------------------------------------------------
            If Not IsDBNull(dtItemHdr.Rows(0).Item("ShipDt")) Then
                Response.Write("<tr>")
                Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTop'>&nbsp;</td>")
                Response.Write("<td nowrap width='98%' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;Shipment Date&nbsp;</td>")
                Response.Write("<td nowrap width='1%' valign='middle' class='BorderTop questext2'>")
                Response.Write("<input id='txtActualShipDt' name='txtActualShipDt' type='text' maxLength='11' value='" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ShipDt")) & "' readonly class='InputNoBorder questext2' style='width:90px' />")
                Response.Write("</td>")
                Response.Write("</tr>")
            End If
            ' ---------------------------------------------------------------------------------------
            Response.Write("</table>")
            ' ====== End - PO Item Dates ============================================================================

        End Sub
#End Region

#Region " PO Item Matrix "
        Public Sub DisplayPOItemMatrix()
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "POItemMatrix")
            '================= PO Item Matrix Table ===================================================================
            Response.Write("<table name='exHdrPOItemMatrix' id='exHdrPOItemMatrix' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "POItemMatrix" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgPOItemMatrix' id='exImgPOItemMatrix' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='2' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='Items' name='Items' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "POItemMatrix" & Chr(34) & ")'>")
            Response.Write("Item Matrix - Set Details")
            If dtItemDtl.Rows.Count > 0 Then Response.Write(" [" & Format(dtItemDtl.Rows.Count, "##,##0") & "]")
            Response.Write("</a></td>")
            Response.Write("<td nowrap id='exPOItemMatrix' name='exPOItemMatrix' align='right' valign='middle' class='BorderTopSilver' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<input type='text' id='hdSetItem' name='hdSetItem' style='WIDTH: 0px; HEIGHT: 0px' onfocus='POItemEntryItemMatrix_ItemSelected()' />")
            Response.Write("<input type='hidden' id='hdSetitemids' name='hdSetitemids' />")
            If intMode <> 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='CallSubmit()'/>")
            If intMode <> 0 And dtItemHdr.Rows(0).Item("IsSet") = 0 Then
                Response.Write("<input type='button' name='btnAddItem' id='btnAddItem' value='Add Item to the Set' " _
                    & " class='InputTopButton AncHomePage' style='width: 140px' " _
                    & " onclick='openItemHelp(-1," & Chr(34) & "hdSetItem" & Chr(34) & ", " & Chr(34) & "hdSetitemids" & Chr(34) & ")' />")
            End If
            Response.Write("&nbsp;</td>")
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver BorderLeftWhite'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "POItemMatrix" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr id='exPOItemMatrix' name='exPOItemMatrix' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderRightSilver BorderBottomSilver silver'>")
            Response.Write("<table id='POItemEntryItemMatrix_Table' name='POItemEntryItemMatrix_Table' width='100%' cellpadding='2' cellspacing='0' border='0' bordercolor='silver'></table>")
            Response.Write("</td>")
            Response.Write("</tr>")

            If Trim(dtItemHdr.Rows(0).Item("pRowID")) <> "" And intMode > 0 Then
                Response.Write("<tr id='exPOItemMatrix' name='exPOItemMatrix' " _
                    & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
                Response.Write("<td colspan='6' class='BorderLeftSilver BorderRightSilver'>&nbsp;")
                Response.Write("<input type='button' name='btnSplit' id='btnSplit' value='Split...' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px; margin-top: 4px; margin-bottom: 4px' onclick='CallForm(" & Chr(34) & "SPLIT" & Chr(34) & ")' />")
                Response.Write("<input type='button' name='btnMove' id='btnMove' value='Move...' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px; margin-top: 4px; margin-bottom: 4px' onclick='CallForm(" & Chr(34) & "MOVE" & Chr(34) & ")' />&nbsp;")
                Response.Write("</td>")
                Response.Write("</tr>")
            End If

            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '================= End - PO Item Matrix Table =============================================================
        End Sub
        Protected Function BuildClientSideScript_POItemEntry_ItemMatrix() As String

            Dim iLoop, jLoop, IsEnableMRP As Integer
            Dim strSomeScript, strSizeComboString, strSizeString, strPOItemDtlID, strValue, strTnAMsg, strMRPMsg As String
            Dim drSz() As DataRow
            Dim arrMRP() As String

            IsEnableMRP = IIf(Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~46")) > 0 AndAlso Trim(strPOTypeID) <> "" AndAlso InStr("_21_26_", strPOTypeID) > 0, 1, 0)

            strSomeScript = ""
            '' ---------- Initialize Grid ------------------------------------------------------------------
            strSomeScript &= FrontObject.JSComboArrayX(dtSetSizes, "SetSizes", False, "")
            strSomeScript &= "POItemEntryItemMatrix_setVars(" & intMode & ", " & CommonFxn.User.ScreenType & ", " _
                & " " & dtItemHdr.Rows(0).Item("IsSet") & ", " & IIf(blnIsTnAOwner, 1, 0) & ", " _
                & " " & IIf(Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~26")) > 0, 1, 0) & ", " _
                & " " & IIf(blnShowCommercialInfo, 1, 0) & ", " & Val(strPOTypeID) & ", " _
                & " " & IsEnableMRP & "," & IIf(blnColorWiseStyle And blnMultiColor, "1", "0") & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            ' ===== Put Details =======================================================================================
            For iLoop = 0 To dtItemDtl.Rows.Count - 1
                strSizeComboString = FrontObject.GetSizesForAnItem(dtItemDtl.Rows(iLoop).Item("ItemID"))
                strPOItemDtlID = Trim(dtItemDtl.Rows(iLoop).Item("pRowID"))
                strTnAMsg = Trim(dtItemDtl.Rows(iLoop).Item("POTnAMessage"))
                arrMRP = dtItemDtl.Rows(iLoop).Item("POMRPMessage").ToString().Split("|")
                strMRPMsg = arrMRP(0)
                If (IsEnableMRP > 0) Then
                    If Trim(strMRPMsg) = "" Then
                        If arrMRP.Length > 1 Then
                            strMRPMsg &= arrMRP(1)
                        End If
                    End If
                End If
                strSizeString = ""
                For jLoop = 0 To dtSetSizes.Rows.Count - 1
                    drSz = dtItemSizeMatrix.Select("POItemDtlID = '" & Trim(dtItemDtl.Rows(iLoop).Item("pRowID")) & "' " & _
                        " And SetSizeID = '" & Trim(dtSetSizes.Rows(jLoop).Item("SizeID")) & "'")
                    If drSz.Length > 0 Then
                        strSizeString &= "|" & Trim(drSz(0).Item("ItemSizeID"))
                    ElseIf Trim(dtSetSizes.Rows(jLoop).Item("SizeID")) <> "" And InStr(strSizeComboString, "~" & Trim(dtSetSizes.Rows(jLoop).Item("SizeID"))) > 0 Then
                        strSizeString &= "|" & Trim(dtSetSizes.Rows(jLoop).Item("SizeID"))
                    ElseIf InStr(strSizeComboString, "~" & Trim(dtItemDtl.Rows(iLoop).Item("DefaultSizeID"))) > 0 Then
                        strSizeString &= "|" & Trim(dtItemDtl.Rows(iLoop).Item("DefaultSizeID"))
                    Else
                        strSizeString &= "|"
                    End If
                Next
                strSomeScript &= "POItemEntryItemMatrix_addItem('" & strPOItemDtlID & "', " _
                    & " '" & Trim(dtItemDtl.Rows(iLoop).Item("ItemID")) & "', " _
                    & " '" & Replace(Trim(FrontObject.removeZeros(dtItemDtl.Rows(iLoop).Item("ItemNo"))), "'", "&#039;") & "', " _
                    & " '" & Replace(Replace(Replace(Replace(dtItemDtl.Rows(iLoop).Item("ItemDescr"), "'", "&#039;"), Chr(34), ""), Chr(10), ""), Chr(13), "\n") & "', " _
                    & " '" & Trim(dtItemDtl.Rows(iLoop).Item("ColorID")) & "', " _
                    & " '" & Replace(Trim(dtItemDtl.Rows(iLoop).Item("ColorDescr")), "'", "&#039;") & "', " _
                    & " " & Val(dtItemDtl.Rows(iLoop).Item("IsColor")) & ", " _
                    & " " & Format(dtItemDtl.Rows(iLoop).Item("ItemPrice"), "0.00##") & ", " _
                    & " " & Format(dtItemDtl.Rows(iLoop).Item("QtySet"), "0") & ", " _
                    & " " & Format(dtItemDtl.Rows(iLoop).Item("OrderQty"), "0") & ", " _
                    & " " & Format(dtItemDtl.Rows(iLoop).Item("QCQty"), "0") & ", " _
                    & " '" & Trim(dtItemDtl.Rows(iLoop).Item("TnAID")) & "', " _
                    & " '" & CommonFxn.DateCheck.DateToString(dtItemDtl.Rows(iLoop).Item("EndDt")) & "', " _
                    & " '" & Replace(Trim(strTnAMsg), "'", "&#039;") & "', " _
                    & " '" & Replace(Trim(strSizeString), "'", "&#039;") & "', " _
                    & " '" & Replace(Trim(strSizeComboString), "'", "&#039;") & "', " _
                    & "  " & Format(IsEnableMRP, "0") & ", " _
                    & " '" & Replace(Trim(strMRPMsg), "'", "&#039;") & "',"
                If (arrMRP.Length > 2) Then
                    strSomeScript &= "'" & Replace(Trim(arrMRP(2)), "'", "&#039;") & "') " & vbNewLine
                Else
                    strSomeScript &= "'' );" & vbNewLine
                End If
                If Trim(dtItemDtl.Rows(iLoop).Item("ItemImageName")) <> "" Then
                    strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) _
                           & "Images\" & Trim(dtItemDtl.Rows(iLoop).Item("ItemImageName"))
                    strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                         "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(Replace(strValue, "/", "!~|"), " ", "%20") & _
                         "&Width=120&Height=120"
                    strValue = Replace(Replace(strValue, "\", "\\"), "'", "&#039;")
                    strSomeScript &= "SetAttributeByID('imgDtlItemImg_" & strPOItemDtlID & "', 'img', 'src', '" & strValue & "');" & vbNewLine
                Else
                    strSomeScript &= "SetAttributeByID('imgDtlItemImg_" & strPOItemDtlID & "', 'img', 'display', 'none');" & vbNewLine
                End If
            Next
            ' ===== End - Put Details =================================================================================

            '' ---------- Hide Color Column ----------------------------------------------------------------
            If dtItemDtl.Select("IsColor > 0").Length < 1 Then
                strSomeScript &= "POItemEntryItemMatrix_HideColumn('tdPOItemEntryItemMatrix_ColorColumn',false);" & vbNewLine
            End If
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "POItemEntryItemMatrix_SetIndex(POItemEntryItemMatrix_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function

        'Public Sub FillPOItemMatrix()
        '    Dim intRowLoop, intColLoop As Integer
        '    Dim strValueDescr, strValueID, strRowString, strSizeString, strSizeComboString, strTnAMsg As String
        '    Dim drSz() As DataRow

        '    ' ===== Put Heading =======================================================================================
        '    strValueDescr = "&nbsp;" & _
        '        "|<A class=""AncHomePage XXSmall"" href=javascript:CallForm(""ITEM"")>Item<br />Code†</a>" & _
        '        "|Particulars" & _
        '        "|<a class=""AncHomePage XXSmall"" href=javascript:CallForm(""010"")>Color†</a>" & _
        '        "" & IIf(Val(strPOTypeID) > 20, "|Price", "") & "" & _
        '        "|Qty<br />per<br />Set|Total<br />Qty" & _
        '        "|T n A"
        '    For intColLoop = 0 To dtSetSizes.Rows.Count - 1
        '        strValueDescr &= "|" & Trim(dtSetSizes.Rows(intColLoop).Item("SizeDescr")) _
        '            & "<input type='hidden' name='hdSetSizeID' id='hdSetSizeID' value=" & Trim(dtSetSizes.Rows(intColLoop).Item("SizeID")) & ">"
        '    Next

        '    Response.Write("tblItemDtl.heading = '" & strValueDescr & "';" & vbNewLine)
        '    ' ===== End - Put Heading =================================================================================

        '    ' ===== Put Details =======================================================================================
        '    For intRowLoop = 0 To dtItemDtl.Rows.Count - 1
        '        strSizeComboString = FrontObject.GetSizesForAnItem(dtItemDtl.Rows(intRowLoop).Item("ItemID"))
        '        strTnAMsg = Trim(dtItemDtl.Rows(intRowLoop).Item("POTnAMessage"))

        '        strSizeString = ""
        '        For intColLoop = 0 To dtSetSizes.Rows.Count - 1
        '            drSz = dtItemSizeMatrix.Select("POItemDtlID = '" & Trim(dtItemDtl.Rows(intRowLoop).Item("pRowID")) & "' " & _
        '                " And SetSizeID = '" & Trim(dtSetSizes.Rows(intColLoop).Item("SizeID")) & "'")
        '            If drSz.Length > 0 Then
        '                strSizeString &= "|" & Trim(drSz(0).Item("ItemSizeID"))
        '            ElseIf Trim(dtSetSizes.Rows(intColLoop).Item("SizeID")) <> "" And InStr(strSizeComboString, "~" & Trim(dtSetSizes.Rows(intColLoop).Item("SizeID"))) > 0 Then
        '                strSizeString &= "|" & Trim(dtSetSizes.Rows(intColLoop).Item("SizeID"))
        '            ElseIf InStr(strSizeComboString, "~" & Trim(dtItemDtl.Rows(intRowLoop).Item("DefaultSizeID"))) > 0 Then
        '                strSizeString &= "|" & Trim(dtItemDtl.Rows(intRowLoop).Item("DefaultSizeID"))
        '            Else
        '                strSizeString &= "|"
        '            End If
        '        Next

        '        strValueID = IIf(Trim(dtItemDtl.Rows(intRowLoop).Item("pRowID")) = "", "New" & intRowLoop, Trim(dtItemDtl.Rows(intRowLoop).Item("pRowID")))
        '        strValueDescr = (intRowLoop + 1) & _
        '            "|" & Trim(FrontObject.removeZeros(dtItemDtl.Rows(intRowLoop).Item("ItemNo"))) & _
        '            "|" & Replace(Replace(Replace(Replace(dtItemDtl.Rows(intRowLoop).Item("ItemDescr"), "'", "&#039;"), Chr(34), ""), Chr(10), ""), Chr(13), "\n") & _
        '            "|" & Trim(dtItemDtl.Rows(intRowLoop).Item("ColorID")) & _
        '                "~" & Trim(dtItemDtl.Rows(intRowLoop).Item("ColorDescr")) & _
        '                "~" & Trim(dtItemDtl.Rows(intRowLoop).Item("IsColor")) & _
        '            "|" & Format(dtItemDtl.Rows(intRowLoop).Item("ItemPrice"), "0.00##") & _
        '            "|" & Format(dtItemDtl.Rows(intRowLoop).Item("QtySet"), "0") & _
        '                "~" & Format(dtItemDtl.Rows(intRowLoop).Item("QCQty"), "0") & _
        '            "|" & Format(dtItemDtl.Rows(intRowLoop).Item("OrderQty"), "0") & _
        '            "|" & CommonFxn.DateCheck.DateToString(dtItemDtl.Rows(intRowLoop).Item("EndDt")) & _
        '                "~" & Trim(dtItemDtl.Rows(intRowLoop).Item("TnAID")) & _
        '                "~" & Trim(strTnAMsg) & _
        '            strSizeString

        '        strRowString = "'" & strValueDescr & "', '" & strValueID & "', " & _
        '            "'" & Trim(dtItemDtl.Rows(intRowLoop).Item("ItemID")) & "', " & _
        '            "" & intMode & ", " & _
        '            "" & dtItemHdr.Rows(0).Item("IsSet") & ", " & _
        '            "" & dtSetSizes.Rows.Count & ", " & _
        '            "'" & Replace(Replace(strSizeComboString, "|", "#%$"), "'", "&#39;") & "', " & _
        '            "" & IIf(blnIsTnAOwner, 1, 0) & ", " & 0 & ", " & Val(strPOTypeID) & ", " & _
        '            "" & IIf(Trim(dtItemDtl.Rows(intRowLoop).Item("ItemImageName")) <> "" And Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~26")) > 0, 1, 0) & ", " & _
        '            "" & IIf(blnShowCommercialInfo, 1, 0) & ""

        '        Response.Write("tblItemDtl.addItem(" & strRowString & ");" & vbNewLine)
        '    Next
        '    If dtItemDtl.Select("IsColor > 0").Length < 1 Then Response.Write("tblItemDtl.HideColumn(3,false);" & vbNewLine)
        '    ' ===== End - Put Details =================================================================================

        '    ' ===== Show Images =======================================================================================
        '    If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~26")) > 0 Then
        '        For intRowLoop = 0 To dtItemDtl.Rows.Count - 1
        '            strValueID = IIf(Trim(dtItemDtl.Rows(intRowLoop).Item("pRowID")) = "", "New" & intRowLoop, Trim(dtItemDtl.Rows(intRowLoop).Item("pRowID")))
        '            strRowString = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) _
        '                   & "Images\" & Trim(dtItemDtl.Rows(intRowLoop).Item("ItemImageName"))
        '            strRowString = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
        '                 "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(Replace(strRowString, "/", "!~|"), " ", "%20") & _
        '                 "&Width=120&Height=120"
        '            Response.Write("if(document.all.imgDtlItemImg" & strValueID & " != null) " & vbNewLine)
        '            Response.Write("document.all.imgDtlItemImg" & strValueID & ".src = '" & Replace(strRowString, "\", "\\") & "';" & vbNewLine)
        '        Next
        '    End If
        '    ' ===== End - Show Images =================================================================================
        'End Sub
#End Region

#Region " PO Item Product Specification "
        Public Sub DisplayProductSpecification()
            If Trim(dtItemHdr.Rows(0).Item("ProductID")) = "" Then Exit Sub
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
            If intMode <> 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='CallSubmit()'/>")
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
            Response.Write("<a class='AncHomePage' href='" & "javascript:jsCallMasterForm(" & Chr(34) & "GEN_ENTRY" & Chr(34) & ", " & Chr(34) & "035" & Chr(34) & ", " & Chr(34) & "05" & Chr(34) & ", " & Chr(34) & "301085000" & Chr(34) & ", " & Chr(34) & Trim(dtItemHdr.Rows(0).Item("ProductID")) & Chr(34) & ")" & "' >")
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
                Response.Write("<input type='hidden' id='hdProdSpec_ProdSpecsID_" & intLoop & "' name='hdProdSpec_ProdSpecsID_" & intLoop & "' value='" & Trim(dtProdSpecs.Rows(intLoop).Item("ProdSpecsID")) & "' /> ")
                Response.Write("</td>")

                ' Parameter
                Response.Write("<td width='40%' colspan='2' align='left' valign='top' class='BorderRight BorderTopSilver questext2'>")
                Response.Write("&nbsp;" & Trim(dtProdSpecs.Rows(intLoop).Item("ProdSpecsDs")) & "&nbsp;")
                Response.Write("</td>")

                ' Specification
                Response.Write("<td width='59%' colspan='3' align='left' valign='top' class='BorderTopSilver'>")
                Response.Write("<input type='text' id='txtProdSpec_POProdDescr_" & intLoop & "' name='txtProdSpec_POProdDescr_" & intLoop & "' " & _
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
                strSomeScript &= "            + jFldSep + GetValueByID('txtProdSpec_POProdDescr_' + i, '');" & vbNewLine
                strSomeScript &= "    } // for " & vbNewLine
            End If
            strSomeScript &= "    SetValueByID('hdProductSpecification_Save','',sSaveStr); " & vbNewLine
            strSomeScript &= "    return true; 	 " & vbNewLine
            strSomeScript &= " } " & vbNewLine
            '------------------------------------------------------------------------
            Return strSomeScript
        End Function
#End Region

#Region " Display PO Item Logistic Details "
        Public Sub DisplayPOItemLogisticDetails()

            Dim strValue, arrOPVal(), arrItemVal(), arrIPVal(), arrPalletVal(), arrIPMargin(), arrIPNo(), arrOPMargin() As String
            arrOPVal = Split(dtItemHdr.Rows(0).Item("OPDescr"), "x")
            If arrOPVal.Length < 4 Then ReDim Preserve arrOPVal(3)

            arrItemVal = Split(dtItemHdr.Rows(0).Item("IDimn"), "x")
            If arrItemVal.Length < 4 Then ReDim Preserve arrItemVal(3)

            arrIPVal = Split(dtItemHdr.Rows(0).Item("IPDimn"), "x")
            If arrIPVal.Length < 4 Then ReDim Preserve arrIPVal(3)

            arrPalletVal = Split(dtItemHdr.Rows(0).Item("PalletDimn"), "x")
            If arrPalletVal.Length < 4 Then ReDim Preserve arrPalletVal(3)

            arrIPMargin = Split(dtItemHdr.Rows(0).Item("IPMargin"), "x")
            If arrIPMargin.Length < 4 Then ReDim Preserve arrIPMargin(3)

            arrIPNo = Split(dtItemHdr.Rows(0).Item("IPNo"), "x")
            If arrIPNo.Length < 4 Then ReDim Preserve arrIPNo(3)

            arrOPMargin = Split(dtItemHdr.Rows(0).Item("OPMargin"), "x")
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
            If intMode <> 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='CallSubmit()'/>")
            If intMode > 0 And Trim(strpRowID) <> "" And Trim(dtItemHdr.Rows(0).Item("SRID")) <> "" Then
                Response.Write("<a class='AncHomePage XXSmall' href='javascript:jsRefreshLogisticDetails(" & Chr(34) & Trim(dtItemHdr.Rows(0).Item("SRID")) & Chr(34) & ")'>Refresh</a>")
            End If
            Response.Write("&nbsp;</td>")

            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver BorderLeftWhite'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "LogisticVoyage" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr id='exLogisticVoyage' name='exLogisticVoyage' " _
                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderRightSilver silver'>")
            ' ================= Inner Table ===========================================================================
            Response.Write("<table cellpadding='1' cellspacing='0' border='0' width='100%' class='silver'>")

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
            If blnLoadability Then Response.Write("<td nowrap align='center' valign='middle' rowspan='3' width='1%' class='BorderLeftSilver BorderTopSilver Bold XXSmall'>&nbsp;Loadability&nbsp;<br />&nbsp;" & Trim(dtHdr.Rows(0).Item("Container")) & "&nbsp;</td>")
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
            Response.Write("<input type=radio id='rdOPWt' name='rdOPWt' value='0' " & IIf(dtItemHdr.Rows(0).Item("WeightUnit") = 0, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & "  onclick='javascript:SetRadioLabel(document.Form1.rdOPWt[0], document.Form1.hdWeightUnit)'' TabIndex='153' />")
            Response.Write("<a class='questext' " & IIf(intMode > 0, "href='javascript:SetRadioLabel(document.Form1.rdOPWt[0], document.Form1.hdWeightUnit)'", "") & " />Kgs</a>")
            Response.Write("&nbsp;")
            Response.Write("<input type=radio id='rdOPWt' name='rdOPWt' value='1' " & IIf(dtItemHdr.Rows(0).Item("WeightUnit") = 1, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & "  onclick='javascript:SetRadioLabel(document.Form1.rdOPWt[1], document.Form1.hdWeightUnit)'' TabIndex='154' />")
            Response.Write("<a class='questext' " & IIf(intMode > 0, "href='javascript:SetRadioLabel(document.Form1.rdOPWt[1], document.Form1.hdWeightUnit)'", "") & " />Lbs</a>")
            Response.Write("<input type='hidden' id='hdWeightUnit' name='hdWeightUnit' value='" & dtItemHdr.Rows(0).Item("WeightUnit") & "' >")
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
            Response.Write("<input type='text' id='txtIDescr' name='txtIDescr' value='" & Replace(dtItemHdr.Rows(0).Item("IDescr"), "'", "&#39;") & "' " & IIf(intMode > 0, "", "readonly") & " class='InputBorder XXSmall' style='width:100%' TabIndex='162' />")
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
            Response.Write("<input type='hidden' id='txtIDimn' name='txtIDimn' value='" & dtItemHdr.Rows(0).Item("IDimn") & "' />")
            Response.Write("</td>")

            Response.Write("<td nowrap align='right' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver'>")
            Response.Write("<input type='text' id='txtItemBarCode' name='txtItemBarCode' value='" & Replace(dtItemHdr.Rows(0).Item("BarCodeCaption"), "'", "&#039;") & "' " & IIf(intMode > 0, " onchange='CopyFieldValue(document.Form1.txtItemBarCode, document.Form1.txtBarCodeCaption)' ", "readonly") & " class='InputBorder XXSmall' maxlength='10' style='width:40px;text-align:right' TabIndex='167' />")
            Response.Write("</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeft BorderTopSilver questext2'>")
            Response.Write("<input type='text' id='txtItemBarCodeValue' name='txtItemBarCodeValue' value='" & Replace(Trim(dtItemHdr.Rows(0).Item("UPCNo")), "'", "&#39;") & "' " & IIf(intMode > 0, " onchange='CopyFieldValue(document.Form1.txtItemBarCodeValue, document.Form1.txtUPC)' ", "readonly") & " class='InputBorder XXSmall' maxlength='50' style='width:90px;text-align:left' TabIndex='168' />")
            Response.Write("</td>")

            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver questext2'>")
            Response.Write("<input type='text' id='txtWeight' name='txtWeight' value='" & Format(Convert.ToDouble(dtItemHdr.Rows(0).Item("Weight")), "##0.###") & "' " & IIf(intMode > 0, " onblur='checkNumeric(this,0)' ", "readonly") & " class='InputBorder XXSmall' style='width:90px;text-align:right' TabIndex='169' />")
            Response.Write("</td>")

            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver questext2'>")
            Response.Write("<input type='text' id='txtCBM' name='txtCBM' value='" & Format(Convert.ToDouble(dtItemHdr.Rows(0).Item("CBM")), "##0.####") & "' " & IIf(intMode > 0, " onchange='OnChangeItemCBM()' ", "readonly") & " class='InputBorder XXSmall' style='width:70px;text-align:right' TabIndex='170' />")
            Response.Write("</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver questext2'>&nbsp;</td>")

            If blnLoadability Then
                Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver questext2'>") ' 
                Response.Write("<input type='text' id='txtItQtyContainer' name='txtItQtyContainer' value='" & Format(Convert.ToDouble(dtItemHdr.Rows(0).Item("ItQtyContainer")), "##0.##") & "' " & IIf(intMode > 0, " onchange='OnLoadabilityItemQtyChange()' ", "readonly") & " class='InputBorder XXSmall' style='width:60px;text-align:right' TabIndex='171' />")
                Response.Write("</td>")
            End If

            Response.Write("<td nowrap align='left' valign='middle' width='2%' class='BorderLeftSilver BorderTopSilver questext2 XXSmall'>")
            Response.Write("&nbsp;<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "175" & Chr(34) & ")'>Ship Via</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='38%' class='BorderLeft BorderTopSilver BorderRightSilver questext2 XXSmall'>")
            Response.Write(FrontObject.FillHTMLComboGenDef("cboShipVia", "175", Trim(dtItemHdr.Rows(0).Item("ShipModeID")), intMode > 0, IIf(blnModificationLog AndAlso Trim(strpRowID) <> "", "OpenReasonBox(this," & Chr(34) & "hdShipViaChangeReason" & Chr(34) & ",1 )", ""), "", "", "[not selected]", ""))
            Response.Write("<input type='hidden' id='hdShipViaChangeReason' name='hdShipViaChangeReason' value='' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ==========================================================================

            ' -- IP Margin ---------------------------------------------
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
                Response.Write("<input type='hidden' id='txtIPMargin' name='txtIPMargin' value='" & Trim(dtItemHdr.Rows(0).Item("IPMargin")) & "' />")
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
            Response.Write("<input type='text' id='txtIPDescr' name='txtIPDescr' value='" & Replace(dtItemHdr.Rows(0).Item("IPDescr"), "'", "&#39;") & "' " & IIf(intMode > 0, "", "readonly") & " class='InputBorder XXSmall' style='width:100%' TabIndex='172' />")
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
            Response.Write("<input type='hidden' id='txtIPDimn' name='txtIPDimn' value='" & dtItemHdr.Rows(0).Item("IPDimn") & "' />")
            Response.Write("</td>")

            Response.Write("<td nowrap align='right' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver'>")
            Response.Write("<input type='text' id='txtInnerBarCode' name='txtInnerBarCode' value='" & IIf(Trim(dtItemHdr.Rows(0).Item("InnerBarCode")) = "", "BarCode", Replace(Trim(dtItemHdr.Rows(0).Item("InnerBarCode")), "'", "&#39;")) & "' " & IIf(intMode > 0, "", "readonly") & " class='InputBorder XXSmall' maxlength='10' style='width:40px;text-align:right' TabIndex='176' />")
            Response.Write("</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeft BorderTopSilver questext2'>")
            Response.Write("<input type='text' id='txtInnerBarCodeValue' name='txtInnerBarCodeValue' value='" & Replace(Trim(dtItemHdr.Rows(0).Item("InnerBarCodeValue")), "'", "&#39;") & "' " & IIf(intMode > 0, "", "readonly") & " class='InputBorder XXSmall' maxlength='50' style='width:90px;text-align:left' TabIndex='177' />")
            Response.Write("</td>")

            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver questext2'>")
            Response.Write("<input type='text' id='txtIWt' name='txtIWt' value='" & Format(Val(dtItemHdr.Rows(0).Item("IPWt")), "##0.###") & "' " & IIf(intMode > 0, " onblur='checkNumeric(this,0)' ", "readonly") & " class='InputBorder XXSmall' style='width:90px;text-align:right' TabIndex='178' />")
            Response.Write("</td>")

            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver questext2'>")
            Response.Write("<input type='text' id='txtICBM' name='txtICBM' value='" & Format(Val(dtItemHdr.Rows(0).Item("IPCBM")), "##0.####") & "' " & IIf(intMode > 0, " onchange='OnChangeInnerPackCBM()' ", "readonly") & " class='InputBorder XXSmall' style='width:70px;text-align:right' TabIndex='179' />")
            Response.Write("</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver questext2'>")
            Response.Write("<input type='text' id='txtIQty' name='txtIQty' value='" & Format(Val(dtItemHdr.Rows(0).Item("IPQty")), "##0") & "' " & IIf(intMode > 0, " onchange='CalcLoadability(this, document.Form1.txtIPQtyContainer)' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:right' TabIndex='180' />")
            Response.Write("</td>")

            If blnLoadability Then
                Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver questext2'>")
                Response.Write("<input type='text' id='txtIPQtyContainer' name='txtIPQtyContainer' value='" & Format(IIf(Val(dtItemHdr.Rows(0).Item("IPQty")) > 0, Val(dtItemHdr.Rows(0).Item("ItQtyContainer")) / Val(dtItemHdr.Rows(0).Item("IPQty")), 0), "##0.##") & "' readonly class='InputBorder XXSmall Bold silver' style='width:60px;text-align:right' TabIndex='499' />")
                Response.Write("</td>")
            End If

            Response.Write("<td nowrap align='left' valign='middle' width='2%' class='BorderLeftSilver BorderTop XXSmall questext2'>")
            Response.Write("&nbsp;<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "177" & Chr(34) & ")'>Port of Loading</a>&nbsp;")
            Response.Write("<input type='button' id='btnPortofLoadingSelected' name='btnPortofLoadingSelected' value='' style='width:0px; Height:0px; display:none' onclick='PortofLoadingSelected()' />")
            Response.Write("<input type='hidden' id='txtPortofLoading2' name='txtPortofLoading2' value='' />")
            Response.Write("<input type='hidden' id='hdPortofLoadingID' name='hdPortofLoadingID' value='" & dtItemHdr.Rows(0).Item("PortofLoadingID") & "' />")
            Response.Write("</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='38%' class='BorderLeft BorderTop BorderRightSilver questext2'>")
            Response.Write("<input type='text' id='txtPortofLoading' name='txtPortofLoading' value='" & dtItemHdr.Rows(0).Item("PortofLoading") & "' readonly class='InputNoBorder questext2 silver' style='width:86%' TabIndex='355' />")
            If intMode <> 0 Then
                strValue = "jsOpenHelp('240','txtPortofLoading2','hdPortofLoadingID','btnPortofLoadingSelected')"
                Response.Write("<img style='cursor: pointer' onclick=javascript:" & strValue & " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' name='imgHelp' TabIndex=''>")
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
                Response.Write("<input type='hidden' id='txtIPNo' name='txtIPNo' value='" & Trim(dtItemHdr.Rows(0).Item("IPNo")) & "' />")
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
                Response.Write("<input type='hidden' id='txtOPMargin' name='txtOPMargin' value='" & Trim(dtItemHdr.Rows(0).Item("OPMargin")) & "' />")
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
            Response.Write(FrontObject.FillHTMLComboSysData("cboMPType", "40", "", Trim(dtItemHdr.Rows(0).Item("MPType")), intMode > 0, "", "", "", "[not selected]"))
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
            Response.Write("<input type='hidden' id='txtODescr' name='txtODescr' value='" & dtItemHdr.Rows(0).Item("OPDescr") & "' />")
            Response.Write("</td>")

            Response.Write("<td nowrap align='right' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver'>")
            Response.Write("<input type='text' id='txtBarCode' name='txtBarCode' value='" & IIf(Trim(dtItemHdr.Rows(0).Item("MstPackBarCode")) = "", "BarCode", Replace(Trim(dtItemHdr.Rows(0).Item("MstPackBarCode")), "'", "&#39;")) & "' " & IIf(intMode > 0, "", "readonly") & " class='InputBorder XXSmall' maxlength='10' style='width:40px;text-align:right' TabIndex='185' />")
            Response.Write("</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeft BorderTopSilver questext2'>")
            Response.Write("<input type='text' id='txtBarCodeValue' name='txtBarCodeValue' value='" & Replace(Trim(dtItemHdr.Rows(0).Item("MstPackBarCodeValue")), "'", "&#39;") & "' " & IIf(intMode > 0, "", "readonly") & " class='InputBorder XXSmall' maxlength='50' style='width:90px;text-align:left' TabIndex='186' />")
            Response.Write("</td>")

            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver questext2'>")
            Response.Write("<input type='text' id='txtOWt' name='txtOWt' value='" & Format(Val(dtItemHdr.Rows(0).Item("OPWt")), "##0.###") & "' " & IIf(intMode > 0, " onblur='checkNumeric(this,0);calculateCBM();' ", "readonly") & " class='InputBorder XXSmall' style='width:90px;text-align:right' TabIndex='187' />")
            Response.Write("</td>")

            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver questext2'>")
            Response.Write("<input type='text' id='txtOCBM' name='txtOCBM' value='" & Format(Val(dtItemHdr.Rows(0).Item("OPCBM")), "##0.####") & "' " & IIf(intMode > 0, " onchange='CalcItemCBMFromOPQty(1)' ", "readonly") & " class='InputBorder XXSmall' style='width:70px;text-align:right' TabIndex='188' />")
            Response.Write("</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver questext2'>")
            Response.Write("<input type='text' id='txtOQty' name='txtOQty' value='" & Format(Val(dtItemHdr.Rows(0).Item("OPQty")), "##0") & "' " & IIf(intMode > 0, " onchange='CalcItemCBMFromOPQty(2);calculateCBM();" & IIf(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~94") > 0, "CalcMasterQty();", "") & "' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:right' TabIndex='189' />")
            Response.Write("</td>")

            If blnLoadability Then
                Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver questext2'>")
                Response.Write("<input type='text' id='txtOPQtyContainer' name='txtOPQtyContainer' value='" & Format(IIf(dtItemHdr.Rows(0).Item("OPQty") > 0, dtItemHdr.Rows(0).Item("ItQtyContainer") / dtItemHdr.Rows(0).Item("OPQty"), 0), "##0.##") & "' readonly class='InputBorder XXSmall Bold silver' style='width:60px;text-align:right' TabIndex='499' />")
                Response.Write("</td>")
            End If

            Response.Write("<td nowrap align='left' valign='middle' width='2%' class='BorderLeftSilver BorderTop questext2 XXSmall'>")
            If dtShipTo.Rows.Count < 1 Or blnColorWiseStyle Then
                Response.Write("&nbsp;<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "177" & Chr(34) & ")'>Port of Discharge</a>&nbsp;")
            Else : Response.Write("&nbsp;")
            End If
            Response.Write("<input type='button' id='btnPortofDischargeSelected' name='btnPortofDischargeSelected' value='' style='width:0px; Height:0px; display:none' onclick='PortofDischargeSelected()' />")
            Response.Write("<input type='hidden' id='hdPortofDischargeID' name='hdPortofDischargeID' value='" & dtItemHdr.Rows(0).Item("PortofDischargeID") & "' />")
            Response.Write("</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='38%' class='BorderLeft BorderTop BorderRightSilver questext2 XXSmall'>")
            Response.Write("<input type='text' id='txtPortofDischarge' name='txtPortofDischarge' value='" & dtItemHdr.Rows(0).Item("PortofDischarge") & "' readonly class='InputNoBorder questext2 silver' style='width:86%; " & IIf(dtShipTo.Rows.Count < 1 OrElse blnColorWiseStyle, "", "visibility: hidden") & "' TabIndex='361' />")
            If intMode <> 0 And dtShipTo.Rows.Count < 1 Or blnColorWiseStyle Then
                strValue = "jsOpenHelp('240','txtPortofDischarge','hdPortofDischargeID','btnPortofDischargeSelected')"
                Response.Write("<img style='cursor: pointer' onclick=javascript:" & strValue & " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' name='imgHelp' TabIndex=''>")
            End If
            Response.Write("</tr>")
            ' ==========================================================================

            ' ===== Pallet =============================================================
            Response.Write("<tr>")
            Response.Write("<td nowrap align='left' valign='middle' width='10%' class='BorderLeftSilver BorderTopSilver XXSmall Bold'>Pallet</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='20%' class='BorderLeftSilver BorderTopSilver XXSmall'>")
            Response.Write("<input type='text' id='txtPalletDescr' name='txtPalletDescr' value='" & Replace(dtItemHdr.Rows(0).Item("PalletDescr"), "'", "&#39;") & "' " & IIf(intMode > 0, "", "readonly") & " class='InputBorder XXSmall' style='width:100%' TabIndex='191' />")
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
            Response.Write("<input type='hidden' id='txtPalletDimn' name='txtPalletDimn' value='" & dtItemHdr.Rows(0).Item("PalletDimn") & "' />")
            Response.Write("</td>")

            Response.Write("<td nowrap align='right' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver'>")
            Response.Write("<input type='text' id='txtPalletBarCode' name='txtPalletBarCode' value='" & IIf(Trim(dtItemHdr.Rows(0).Item("PalletBarCode")) = "", "BarCode", Replace(Trim(dtItemHdr.Rows(0).Item("PalletBarCode")), "'", "&#39;")) & "' " & IIf(intMode > 0, "", "readonly") & " class='InputBorder XXSmall' maxlength='10' style='width:40px;text-align:right' TabIndex='195' />")
            Response.Write("</td>")
            Response.Write("<td nowrap align='left' valign='middle' width='1%' class='BorderLeft BorderTopSilver questext2'>")
            Response.Write("<input type='text' id='txtPalletBarCodeValue' name='txtPalletBarCodeValue' value='" & Replace(Trim(dtItemHdr.Rows(0).Item("PalletBarCodeValue")), "'", "&#39;") & "' " & IIf(intMode > 0, "", "readonly") & " class='InputBorder XXSmall' maxlength='50' style='width:90px;text-align:left' TabIndex='196' />")
            Response.Write("</td>")

            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver questext2'>")
            Response.Write("<input type='text' id='txtPalletWt' name='txtPalletWt' value='" & Format(Val(dtItemHdr.Rows(0).Item("PalletWt")), "##0.###") & "' " & IIf(intMode > 0, " onblur='checkNumeric(this,0)' ", "readonly") & " class='InputBorder XXSmall' style='width:90px;text-align:right' TabIndex='197' />")
            Response.Write("</td>")

            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver questext2'>")
            Response.Write("<input type='text' id='txtPalletCBM' name='txtPalletCBM' value='" & Format(Val(dtItemHdr.Rows(0).Item("PalletCBM")), "##0.####") & "' " & IIf(intMode > 0, " onchange='OnChangePalletCBM()' ", "readonly") & " class='InputBorder XXSmall' style='width:70px;text-align:right' TabIndex='198' />")
            Response.Write("</td>")
            Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver questext2'>")
            Response.Write("<input type='text' id='txtPalletQty' name='txtPalletQty' value='" & Format(Val(dtItemHdr.Rows(0).Item("PalletQty")), "##0") & "' " & IIf(intMode > 0, " onchange='CalcLoadability(this, document.Form1.txtPalletQtyContainer)' ", "readonly") & " class='InputBorder XXSmall' style='width:40px;text-align:right' TabIndex='199' />")
            Response.Write("</td>")

            If blnLoadability Then
                Response.Write("<td nowrap align='center' valign='middle' width='1%' class='BorderLeftSilver BorderTopSilver questext2'>")
                Response.Write("<input type='text' id='txtPalletQtyContainer' name='txtPalletQtyContainer' value='" & Format(IIf(Val(dtItemHdr.Rows(0).Item("PalletQty")) > 0, Val(dtItemHdr.Rows(0).Item("ItQtyContainer")) / Val(dtItemHdr.Rows(0).Item("PalletQty")), 0), "##0.##") & "' readonly class='InputBorder XXSmall Bold silver' style='width:60px;text-align:right' TabIndex='499' />")
                Response.Write("</td>")
            End If

            Response.Write("<td nowrap align='left' valign='middle' width='2%' class='BorderLeftSilver BorderSilver questext2 XXSmall'>")
            If dtShipTo.Rows.Count < 1 OrElse blnColorWiseStyle Then
                Response.Write("&nbsp;Destination&nbsp;")
            Else : Response.Write("&nbsp;")
            End If
            Response.Write("</td>")

            Response.Write("<td nowrap align='left' valign='middle' width='38%' class='BorderLeft BorderSilver BorderRightSilver questext2 XXSmall'>")
            Response.Write("<input id='txtDestination' name='txtDestination' type='text' maxLength='100' value='" & dtItemHdr.Rows(0).Item("Destination") & "' " & IIf(intMode > 0, " ", " readonly ") & " class='InputBorder questext2' style='width:98%; " & IIf(dtShipTo.Rows.Count < 1 OrElse blnColorWiseStyle, "", "visibility: hidden") & "' TabIndex='365' />")
            Response.Write("</td>")
            Response.Write("</tr>")


            '--------------------Container Loadabily by Vinay Kumar Rai--------------------------
            If blnContainerCapacity Then
                Response.Write("<tr>")
                Response.Write("<td colspan='17'><Div><table>")
                Response.Write("<tr>")
                Response.Write("<td nowrap align='left' valign='middle' width='7%' class='BorderTopSilver BorderLeftSilver XXSmall Bold'>20 FT Min</td>")
                Response.Write("<td nowrap align='left' valign='middle' width='9%' class='BorderLeft BorderSilver BorderRightSilver questext2 XXSmall'>")
                Response.Write("<input id='txt20min' name='txt20min' type='text' maxLength='100' readonly value='" & Format(Val(dtItemHdr.Rows(0).Item("Min_20Ft")), "##0") & "' class='InputBorder questext2' style='width:98%; ' TabIndex='366' />")
                Response.Write("</td>")
                Response.Write("<td nowrap align='left' valign='middle' width='7%' class='BorderTopSilver BorderLeftSilver XXSmall Bold'>20 FT Max</td>")
                Response.Write("<td nowrap align='left' valign='middle' width='9%' class='BorderLeft BorderSilver BorderRightSilver questext2 XXSmall'>")
                Response.Write("<input id='txt20max' name='txt20max' type='text' maxLength='100' readonly value='" & Format(Val(dtItemHdr.Rows(0).Item("Max_20Ft")), "##0") & "' class='InputBorder questext2' style='width:98%; ' TabIndex='367' />")
                Response.Write("</td>")
                Response.Write("<td nowrap align='left' valign='middle' width='7%' class='BorderTopSilver BorderLeftSilver XXSmall Bold'>40 FT Min</td>")
                Response.Write("<td nowrap align='left' valign='middle' width='9%' class='BorderLeft BorderSilver BorderRightSilver questext2 XXSmall'>")
                Response.Write("<input id='txt40min' name='txt40min' type='text' maxLength='100' readonly value='" & Format(Val(dtItemHdr.Rows(0).Item("Min_40Ft")), "##0") & "'  class='InputBorder questext2' style='width:98%; ' TabIndex='368' />")
                Response.Write("</td>")
                Response.Write("<td nowrap align='left' valign='middle' width='7%' class='BorderTopSilver BorderLeftSilver XXSmall Bold'>40 FT Max</td>")
                Response.Write("<td nowrap align='left' valign='middle' width='9%' class='BorderLeft BorderSilver BorderRightSilver questext2 XXSmall'>")
                Response.Write("<input id='txt40max' name='txt40max' type='text' maxLength='100' readonly value='" & Format(Val(dtItemHdr.Rows(0).Item("Max_40Ft")), "##0") & "'  class='InputBorder questext2' style='width:98%; ' TabIndex='369' />")
                Response.Write("</td>")
                Response.Write("<td nowrap align='left' valign='middle' width='7%' class='BorderTopSilver BorderLeftSilver XXSmall Bold'>40 FT HQ Min</td>")
                Response.Write("<td nowrap align='left' valign='middle' width='9%' class='BorderLeft BorderSilver BorderRightSilver questext2 XXSmall'>")
                Response.Write("<input id='txt40hcmin' name='txt40hcmin' type='text' maxLength='100' readonly value='" & Format(Val(dtItemHdr.Rows(0).Item("Min_40Ft_HC")), "##0") & "'  class='InputBorder questext2' style='width:98%; ' TabIndex='370' />")
                Response.Write("</td>")
                Response.Write("<td nowrap align='left' valign='middle' width='7%' class='BorderTopSilver BorderLeftSilver XXSmall Bold'>40 FT HQ Max</td>")
                Response.Write("<td nowrap align='left' valign='middle' width='9%' class='BorderLeft BorderSilver BorderRightSilver questext2 XXSmall'>")
                Response.Write("<input id='txt40hcmax' name='txt40hcmax' type='text' maxLength='100' readonly value='" & Format(Val(dtItemHdr.Rows(0).Item("Max_40Ft_HC")), "##0") & "'  class='InputBorder questext2' style='width:98%; ' TabIndex='371' />")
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
                Response.Write("<input id='txt20BlncCBM' name='txt20BlncCBM' type='text' maxLength='100' readonly value='" & dtItemHdr.Rows(0).Item("CbmBlnc_20") & "' class='InputBorder questext2' style='width:98%; ' TabIndex='366' />")
                Response.Write("</td>")
                Response.Write("<td nowrap align='left' valign='middle' width='7%' class='BorderTopSilver BorderLeftSilver XXSmall Bold'>BALANCE CBM (40 FT)</td>")
                Response.Write("<td nowrap align='left' valign='middle' width='9%' class='BorderLeft BorderSilver BorderRightSilver questext2 XXSmall'>")
                Response.Write("<input id='txt40BlncCBM' name='txt40BlncCBM' type='text' maxLength='100' readonly value='" & dtItemHdr.Rows(0).Item("CbmBlnc_40") & "' class='InputBorder questext2' style='width:98%; ' TabIndex='367' />")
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
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetLogisticDetailsFromSR(ByVal strSRID As String) As String
            Dim strSQL00, arrDimn() As String
            Dim ds00 As DataSet

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            '----- Load Sample Details ----------------------------------------
            strSQL00 = " SELECT OpWtDescr As WeightUnit, IDescr, IDimn, UPC, UPCValue, IWt, ICBM, " & _
                "   IPDescr, IPDimn, InnerBarCode, InnerBarCodeValue, IPWt, IPCBM, IPQty, " & _
                "   ISNULL(MPType,'') as MPType, OPDescr, MstPackBarCode, MstPackBarCodeValue, OPWt, OPCBM, OPQty, " & _
                "   PalletDescr, PalletDimn, PalletBarCode, PalletBarCodeValue, PalletWt, PalletCBM, PalletQty, " & _
                "   IPMargin, IPNo, OPMargin " & _
                " FROM  SampleRqstHdr " & _
                " WHERE pRowID = '" & Trim(strSRID) & "' "
            ds00 = CommonFxn.GetData(strSQL00)
            '------------------------------------------------------------------

            strSQL00 = ""
            If ds00.Tables(0).Rows.Count > 0 Then
                '' Item
                arrDimn = Split(Trim(ds00.Tables(0).Rows(0).Item("IDimn")), "x")
                If arrDimn.Length < 4 Then ReDim Preserve arrDimn(3)
                strSQL00 = Format(Val(ds00.Tables(0).Rows(0).Item("WeightUnit")), "0") _
                    & "|" & Trim(ds00.Tables(0).Rows(0).Item("IDescr")) _
                    & "|" & Val(arrDimn(0)) & "|" & Val(arrDimn(1)) & "|" & Val(arrDimn(2)) & "|" & Val(arrDimn(3)) _
                    & "|" & Trim(ds00.Tables(0).Rows(0).Item("UPC")) _
                    & "|" & Trim(ds00.Tables(0).Rows(0).Item("UPCValue")) _
                    & "|" & Format(Val(ds00.Tables(0).Rows(0).Item("IWt")), "0.000#") _
                    & "|" & Format(Val(ds00.Tables(0).Rows(0).Item("ICBM")), "0.000#") _
                    & "|"

                '' Inner Pack
                arrDimn = Split(Trim(ds00.Tables(0).Rows(0).Item("IPDimn")), "x")
                If arrDimn.Length < 4 Then ReDim Preserve arrDimn(3)
                strSQL00 &= "|" & Trim(ds00.Tables(0).Rows(0).Item("IPDescr")) _
                     & "|" & Val(arrDimn(0)) & "|" & Val(arrDimn(1)) & "|" & Val(arrDimn(2)) & "|" & Val(arrDimn(3)) _
                    & "|" & Trim(ds00.Tables(0).Rows(0).Item("InnerBarCode")) _
                    & "|" & Trim(ds00.Tables(0).Rows(0).Item("InnerBarCodeValue")) _
                    & "|" & Format(Val(ds00.Tables(0).Rows(0).Item("IPWt")), "0.000#") _
                    & "|" & Format(Val(ds00.Tables(0).Rows(0).Item("IPCBM")), "0.000#") _
                    & "|" & Format(Val(ds00.Tables(0).Rows(0).Item("IPQty")), "0")

                '' Master Pack
                arrDimn = Split(Trim(ds00.Tables(0).Rows(0).Item("OPDescr")), "x")
                If arrDimn.Length < 4 Then ReDim Preserve arrDimn(3)
                strSQL00 &= "|" & Trim(ds00.Tables(0).Rows(0).Item("MPType")) _
                    & "|" & Val(arrDimn(0)) & "|" & Val(arrDimn(1)) & "|" & Val(arrDimn(2)) & "|" & Val(arrDimn(3)) _
                    & "|" & Trim(ds00.Tables(0).Rows(0).Item("MstPackBarCode")) _
                    & "|" & Trim(ds00.Tables(0).Rows(0).Item("MstPackBarCodeValue")) _
                    & "|" & Format(Val(ds00.Tables(0).Rows(0).Item("OPWt")), "0.000#") _
                    & "|" & Format(Val(ds00.Tables(0).Rows(0).Item("OPCBM")), "0.000#") _
                    & "|" & Format(Val(ds00.Tables(0).Rows(0).Item("OPQty")), "0")

                '' Pallet
                arrDimn = Split(Trim(ds00.Tables(0).Rows(0).Item("PalletDimn")), "x")
                If arrDimn.Length < 4 Then ReDim Preserve arrDimn(3)
                strSQL00 &= "|" & Trim(ds00.Tables(0).Rows(0).Item("PalletDescr")) _
                     & "|" & Val(arrDimn(0)) & "|" & Val(arrDimn(1)) & "|" & Val(arrDimn(2)) & "|" & Val(arrDimn(3)) _
                    & "|" & Trim(ds00.Tables(0).Rows(0).Item("PalletBarCode")) _
                    & "|" & Trim(ds00.Tables(0).Rows(0).Item("PalletBarCodeValue")) _
                    & "|" & Format(Val(ds00.Tables(0).Rows(0).Item("PalletWt")), "0.000#") _
                    & "|" & Format(Val(ds00.Tables(0).Rows(0).Item("PalletCBM")), "0.000#") _
                    & "|" & Format(Val(ds00.Tables(0).Rows(0).Item("PalletQty")), "0")

                '' IP Margin
                arrDimn = Split(Trim(ds00.Tables(0).Rows(0).Item("IPMargin")), "x")
                If arrDimn.Length < 4 Then ReDim Preserve arrDimn(3)
                strSQL00 &= "|" & Val(arrDimn(0)) & "|" & Val(arrDimn(1)) & "|" & Val(arrDimn(2)) & "|" & Val(arrDimn(3))

                '' IP No
                arrDimn = Split(Trim(ds00.Tables(0).Rows(0).Item("IPNo")), "x")
                If arrDimn.Length < 4 Then ReDim Preserve arrDimn(3)
                strSQL00 &= "|" & Val(arrDimn(0)) & "|" & Val(arrDimn(1)) & "|" & Val(arrDimn(2)) & "|" & Val(arrDimn(3))

                '' OP Margin
                arrDimn = Split(Trim(ds00.Tables(0).Rows(0).Item("OPMargin")), "x")
                If arrDimn.Length < 4 Then ReDim Preserve arrDimn(3)
                strSQL00 &= "|" & Val(arrDimn(0)) & "|" & Val(arrDimn(1)) & "|" & Val(arrDimn(2)) & "|" & Val(arrDimn(3))

            End If
            Return strSQL00
        End Function
#End Region

#Region " PO Item Critical Analysis "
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
            If intMode <> 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='CallSubmit()'/>")
            If intMode <> 0 Or intMode > 0 Then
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
        Public Function BuildClientSideScript_Critical() As String
            Dim iLoop As Integer
            Dim strSomeScript, sIsDefect As String

            strSomeScript = ""
            '' --- Put Heading & Initiate JS --------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("CriticalJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Sampling/AddOns/Critical.js")
            strSomeScript &= FrontObject.JSComboArrayX(FrontObject.GetGenMstDataTable("045", "", "LocID='SYS'", "", "pGenRowID"), "InspectionStage")
            strSomeScript &= "Critical_setVars( " & intMode & ", " & CommonFxn.User.ScreenType & ");" & vbNewLine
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

        Private Function SaveCriticalAnalysis() As Boolean
            Dim i As Integer
            Dim strNewRowID As String

            For i = 0 To dtCritical.Rows.Count - 1
                If Trim(dtCritical.Rows(i).Item("pRowID")) = "" Then
                    If Trim(dtCritical.Rows(i).Item("DefectDescr")) <> "" And Val(dtCritical.Rows(i).Item("IsSelected")) > 0 Then  ' Insert
                        strNewRowID = CommonFxn.GenerateNewID("POItemHdrCritical")
                        strQry = "Insert into POItemHdrCritical ( pRowID, LocID, POItemHdrID, " & _
                            " DefectDescr, ActivityID, IsCritical, IsMajor, IsMinor, " & _
                            " recDirty, recEnable, recAddUser, recUser) " & _
                            " Values ('" & Trim(strNewRowID) & "', " & _
                            " '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & Trim(strpRowID) & "', " & _
                            " '" & Replace(Trim(dtCritical.Rows(i).Item("DefectDescr")), "'", "''") & "', " & _
                            " " & IIf(Trim(dtCritical.Rows(i).Item("ActivityID")) = "", "NULL", "'" & Trim(dtCritical.Rows(i).Item("ActivityID")) & "'") & ", " & _
                            " " & Val(dtCritical.Rows(i).Item("IsCritical")) & ", " & _
                            " " & Val(dtCritical.Rows(i).Item("IsMajor")) & ", " & _
                            " " & Val(dtCritical.Rows(i).Item("IsMinor")) & ", " & _
                            " 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not insert the Critical Analysis Details!")
                            Return False
                        End If
                    End If
                Else
                    If Trim(dtCritical.Rows(i).Item("DefectDescr")) <> "" And Val(dtCritical.Rows(i).Item("IsSelected")) > 0 Then  ' Update
                        strQry = "Update POItemHdrCritical Set " & _
                            " DefectDescr = '" & Replace(Trim(dtCritical.Rows(i).Item("DefectDescr")), "'", "''") & "', " & _
                            " ActivityID = " & IIf(Trim(dtCritical.Rows(i).Item("ActivityID")) = "", "NULL", "'" & Trim(dtCritical.Rows(i).Item("ActivityID")) & "'") & ", " & _
                            " IsCritical = " & Val(dtCritical.Rows(i).Item("IsCritical")) & ", " & _
                            " IsMajor = " & Val(dtCritical.Rows(i).Item("IsMajor")) & ", " & _
                            " IsMinor = " & Val(dtCritical.Rows(i).Item("IsMinor")) & ", " & _
                            " recDt = getdate(), recUser =  '" & CommonFxn.User.ID & "' " & _
                            " Where pRowID = '" & Trim(dtCritical.Rows(i).Item("pRowID")) & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not Update the Critical Analysis Details!")
                            Return False
                        End If
                    Else                                                    ' Delete
                        strQry = "Delete POItemHdrCritical " & _
                            " Where pRowID = '" & dtCritical.Rows(i).Item("pRowID") & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not Delete the Critical Analysis Details!")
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

#Region " PO Item Remarks "
        Public Sub DisplayPOItemRemarks()
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "POItemRemarks")
            Response.Write("<table name='exHdrPOItemRemarks' id='exHdrPOItemRemarks' " _
                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "POItemRemarks" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgPOItemRemarks' id='exImgPOItemRemarks' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='3' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='ancPOItemRemarks' name='ancPOItemRemarks' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "POItemRemarks" & Chr(34) & ")'>")
            Response.Write("Remarks</a></td>")

            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver BorderLeftWhite'>")
            If intMode <> 0 Then Response.Write("<input class='exHdrbtnSave' style='width:50px; height:18px; margin-right: 4px; display:none;' type='button' value='Save' onclick='CallSubmit()'/>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "POItemRemarks" & Chr(34) & ",true)' " & _
                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr id='exPOItemRemarks' name='exPOItemRemarks' " _
                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderRightSilver silver'>")
            Response.Write("<textarea id='txtPOItemRemarks' name='txtPOItemRemarks' TabIndex='189' rows='5' class='inputNoBorder questext2' style='width:100%' onblur='javascript:CheckTextAreaLength(this,2000)' " & IIf(intMode > 0, "", " readOnly ") & ">" & Replace(dtItemHdr.Rows(0).Item("Remarks"), "'", "&#039;") & "</textarea>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub
#End Region

#Region " AJAX Functions "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetCommissionPage(ByVal strAssoMainID As String, ByVal strAssoID As String, ByVal strDeptID As String, ByVal strProdID As String) As Double
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            POFxn = New POClass(CommonFxn)
            GetCommissionPage = POFxn.GetCommissionPage(strAssoMainID, strAssoID, strDeptID, strProdID)
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetCommissionSetting(ByVal strPOID As String, ByVal Amount As String) As String
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            Dim blnCommissionSetting = CommonFxn.GetValidationValue(108) > 0
            If blnCommissionSetting Then
                Dim sql = "Select dbo.GetCommissionPercentage('" & strPOID & "', " & Val(Amount) & ")"
                Dim ds = CommonFxn.GetData(sql)
                If Not ds Is Nothing AndAlso ds.Tables(0).Rows.Count > 0 Then
                    Return ds.Tables(0).Rows(0)(0).ToString()
                End If
            End If
            GetCommissionSetting = ""
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetPortOfLoadingValues(ByVal strPortOfLoading As String) As String
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            GetPortOfLoadingValues = FrontObject.RetrieveInfo("GenMst", "GenID = '177' And pGenRowID = '" & Trim(strPortOfLoading) & "'", _
                "CONVERT(varchar,ISNULL(numVal1,0)) +'|'+ CONVERT(varchar,ISNULL(numVal2,0)) " & _
                    " + '|' + (CASE WHEN ISNULL(numVal1,0) > 0 THEN DATENAME(dw, DateAdd(dd, ISNULL(numVal1,0), Convert(datetime, '07-Apr-2012'))) ELSE '' END)")
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetComments() As String
            GetComments = "" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " No. - " & Replace(Trim(dtHdr.Rows(0).Item("BuyerPONo")), "'", "&#039;") & "; " _
                & "" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "31")) & " - " & Trim(dtHdr.Rows(0).Item("IIPONo")) & "; " _
                & "Customer - " & Replace(Trim(dtHdr.Rows(0).Item("Customer")), "'", "&#039;") & "; " _
                & "Vendor - " & Replace(Trim(dtHdr.Rows(0).Item("Vendor")), "'", "&#039;") & "; " _
                & "SKU - " & FrontObject.removeZeros(dtItemHdr.Rows(0).Item("ItemNo"), 2) & "; " _
                & "Customer Item Description - " & Replace(Replace(Replace(Replace(dtItemHdr.Rows(0).Item("CustomerItemDescr"), Chr(34), ""), "'", "&#039;"), Chr(10), ""), Chr(13), "\n") & "; " _
                & "" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "32")) & " - " & Replace(Replace(Replace(Trim(dtItemHdr.Rows(0).Item("CustomerItemRef")), Chr(34), ""), "'", "&#039;"), "\", "") & "; " _
                & "" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "31")) & " - " & Replace(Replace(Replace(Trim(dtItemHdr.Rows(0).Item("CustomerItemRef2")), Chr(34), ""), "'", "&#039;"), "\", "") & "; " _
                & "" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "33")) & " - " & Replace(Replace(Replace(Trim(dtItemHdr.Rows(0).Item("VendorItemRef")), "'", "&#039;"), "\", ""), Chr(34), "")
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetSalesOrderRef(ByVal strSOItemDtlID As String) As String
            Dim strSQL00 As String
            Dim ds00 As DataSet

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            strSQL00 = " Select ISNULL(POHdr.pRowID,'') As SOID, " & _
                " ISNULL(POItemHdr.pRowID,'') As SOItemHdrID, POItemDtl.pRowID As SOItemDtlID, " & _
                " ISNULL(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) As SOBuyerPONo, " & _
                " POHdr.ReciptDate As SOReciptDate, " & _
                " ISNULL(POItemHdr.ExtendedDt, ISNULL(POItemHdr.DeliveryDt, POItemHdr.ConfirmDelDt)) As SODeliveryDate " & _
                " From POItemDtl " & _
                " Inner Join POItemHdr On POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                " Inner Join POHdr On POHdr.pRowID = POItemHdr.POID " & _
                " Where POItemDtl.pRowID = '" & Trim(strSOItemDtlID) & "' " & _
                " Order by POItemDtl.pRowID Desc "
            ds00 = CommonFxn.GetData(strSQL00)

            strSQL00 = ""
            If ds00.Tables(0).Rows.Count > 0 Then
                strSQL00 = ds00.Tables(0).Rows(0).Item("SOItemDtlID") _
                    & "~" & ds00.Tables(0).Rows(0).Item("SOItemHdrID") _
                    & "~" & ds00.Tables(0).Rows(0).Item("SOID") _
                    & "~" & FrontObject.removeZeros(ds00.Tables(0).Rows(0).Item("SOID"), 3) _
                    & "~" & ds00.Tables(0).Rows(0).Item("SOBuyerPONo") _
                    & "~" & CommonFxn.DateCheck.DateToString(ds00.Tables(0).Rows(0).Item("SOReciptDate")) _
                    & "~" & CommonFxn.DateCheck.DateToString(ds00.Tables(0).Rows(0).Item("SODeliveryDate"))
            End If
            Return strSQL00
        End Function
#End Region

#Region " Courier Section "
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
            Response.Write("<input type='text' id='TxtAirWayNo' name='TxtAirWayNo' maxLength='50' class='InputBorder questext2' value='" & Trim(dtItemHdr.Rows(0).Item("CR_AirWayNo")) & "' style='width:36%' TabIndex='51' />&nbsp;&nbsp;")
            Response.Write("</td>")
            Response.Write("<td  width='2%' width='2%' nowrap colspan='1' rowspan='3' align='left' valign='top' class='BorderTop BorderRight questext2'>Description:</td>")
            Response.Write("<td  nowrap colspan='1' rowspan='3' align='left' valign='top' class='BorderTop BorderRight'>")
            Response.Write("<textarea id='txtCSRemarks' name='txtCSRemarks' MaxLength='100' rows='5' class='inputNoBorder questions' style='width:95%' " & IIf(intMode > 0, "", " readOnly ") & ">" & Replace(dtItemHdr.Rows(0).Item("CR_Desc"), "'", "&#039;") & "</textarea>")
            Response.Write("</td>")
            Response.Write("</tr>")


            Response.Write("<tr style='height:24px;'>")
            Response.Write("<td width='2%' nowrap colspan='1' align='left' valign='middle' class='BorderTop BorderLeft BorderRight questext2'>Dispatch Date:</td>")
            Response.Write("<td width='28%' nowrap colspan='1' align='left' valign='middle' class='BorderTop BorderRight'>")
            Response.Write(FrontObject.GetC1DateTextHTML("txtCSDispatchDt", "hdCSDispatchDt", CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("CR_DispatchDt")), , intMode > 0))
            Response.Write("</td>")
            Response.Write("<td width='2%' nowrap colspan='1' align='left' valign='middle' class='BorderTop BorderRight questext2'>Received Date:</td>")
            Response.Write("<td  width='28%' nowrap colspan='1' align='left' valign='middle' class='BorderTop BorderRight'>")
            Response.Write(FrontObject.GetC1DateTextHTML("txtCSReceivedDt", "hdCSReceivedDt", CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("CR_ReceivedDt")), , intMode > 0))
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr style='height:24px;'>")
            Response.Write("<td width='2%' nowrap colspan='1' align='left' valign='middle' class='BorderTop BorderLeft BorderRight questext2'>From:</td>")
            Response.Write("<td width='28%' nowrap colspan='1' align='left' valign='middle' class='BorderTop BorderRight'>")
            Response.Write("<input type='text' id='TxtCSSource' name='TxtCSSource' maxLength='50' class='InputBorder questext2' value='" & Trim(dtItemHdr.Rows(0).Item("CR_From")) & "' style='width:80%' TabIndex='51' />&nbsp;&nbsp;")
            Response.Write("</td>")
            Response.Write("<td  width='2%' nowrap colspan='1' align='left' valign='middle' class='BorderTop BorderRight questext2'>To:</td>")
            Response.Write("<td nowrap colspan='1' align='left' valign='middle' class='BorderTop BorderRight'>")
            Response.Write("<input type='text' id='TxtCSDestination' name='TxtCSDestination' maxLength='50' class='InputBorder questext2' value='" & Trim(dtItemHdr.Rows(0).Item("CR_To")) & "' style='width:80%' TabIndex='51' />&nbsp;&nbsp;")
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
#End Region

#End Region

#Region " Save Data "
        Protected Sub btnSubmit_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSubmit.ServerClick
            Dim blnItemDtlDirty, blnItemHdrProdSpecsDirty, blnSetSizeMatrixDirty, blnShipToQtyDirty, blnShipToSzQtyDirty, blnCriticalDirty As Boolean


            ' -- Get Values from Form to DataTables -------------------------------------------
            blnHdrDirty = GetPOItemHeader()
            blnItemHdrProdSpecsDirty = GetProductSpecs()
            blnSetSizeMatrixDirty = GetSetSizeMatrix()
            blnShipToQtyDirty = GetShipToBreakUp()
            blnShipToSzQtyDirty = GetShipToSizeBreakUp()
            blnItemDtlDirty = GetItemMatrix()
            blnCriticalDirty = GetCriticalAnalysis()
            If Not blnHdrDirty AndAlso Not blnItemHdrProdSpecsDirty AndAlso Not blnItemDtlDirty AndAlso Not blnSetSizeMatrixDirty _
                AndAlso Not blnShipToQtyDirty AndAlso Not blnShipToSzQtyDirty AndAlso Not blnCriticalDirty Then Exit Sub
            ' ---------------------------------------------------------------------------------

            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If
            strHangerAttached = Request("txtHanger")
            ' -- Save Item Header -------------------------------------------------------------
            If blnHdrDirty Then
                'Color Wise Style Cutomization For GMAX by DK(24-JUL-15)
                If blnColorWiseStyle And blnMultiColor Then dtItemHdr.Rows(0).Item("ColorID") = ""
                If Trim(strpRowID) = "" Then
                    blnItemDtlDirty = True : blnSetSizeMatrixDirty = True : blnShipToQtyDirty = True : blnShipToSzQtyDirty = True
                    blnItemHdrProdSpecsDirty = True : blnCriticalDirty = True
                    strpRowID = CommonFxn.GenerateNewID("POItemHdr")
                    strpRowIDItemHdr = strpRowID
                    strQry = " Insert into POItemHdr (pRowID, LocID, POID, ItemID, ColorID, SizeGroupID, CustomerStoreID, " & _
                        " ItemSet, CustomerItemDescr, CustomerItemRef, CustomerItemRef2, VendorItemRef, BarCodeCaption, " & _
                        " UPCNo, UnitID, ItemLevelID, Qty, Price, AvgPrice, PurPrice, AvgPurPrice, LDP, CommissionCustomerPage, CommissionVendorPage, CustomerComAmtType, VendorComAmtType, " & _
                        " DeliveryDt, ConfirmDelDt, ShipTargetDt, ETD, ExFactory, ExtendedDt, " & _
                        " InDCDate, InStoreDate, " & _
                        " ShipModeID, PortofLoadingID, PortofDischargeID, Destination, " & _
                        " SRID, SOItemDtlID, " & _
                        " IDescr, IDimn, CBM, Weight, WeightUnit, ItQtyContainer, " & _
                        " IPDescr, IPDimn, IPMargin, IPNo, IPWt, IPCBM, IPQty, InnerBarCode, InnerBarCodeValue, " & _
                        " MPType, OPDescr, OPMargin, OPWt, OPCBM, OPQty, MstPackBarCode, MstPackBarCodeValue, " & _
                        " PalletDescr, PalletDimn, PalletWt, PalletCBM, PalletQty, PalletBarCode, PalletBarCodeValue, " & _
                        "  Min_20Ft,Max_20Ft,Min_40Ft,Max_40Ft,Min_40Ft_HC,Max_40Ft_HC,CbmBlnc_20,CbmBlnc_40, " & _
                        " Remarks, ItemRepeat, HotStatus,PPKQty,PPKPrice,PPKTotal,MaterialNo,ItemNo, DesignAmtType,DesignCharge,DesignAmtTypeVen,DesignChargeVen," & _
                        " BillToDc,Miscellaneous, recDirty,  recEnable, recUser,HangerAttached,CommissionAgentPage," & _
                        " CR_AirWayNo,CR_DispatchDt,CR_ReceivedDt,CR_From,CR_To,CR_Desc,ItemDistribution,ItemDistributionValue,ItemQuality," & _
                        " Attribute, AgentCommType, CommSettingType, DCPage, PMPage,OriginalPrice" & _
                        " ) " & _
                        " values('" & strpRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & strHdrID & "', " & _
                        " " & IIf(Trim(dtItemHdr.Rows(0).Item("ItemID")) = "", "Null", "'" & dtItemHdr.Rows(0).Item("ItemID") & "'") & ", " & _
                        " " & IIf(Trim(dtItemHdr.Rows(0).Item("ColorID")) = "", "Null", "'" & dtItemHdr.Rows(0).Item("ColorID") & "'") & ", " & _
                        " " & IIf(Trim(dtItemHdr.Rows(0).Item("SizeGroupID")) = "", "Null", "'" & dtItemHdr.Rows(0).Item("SizeGroupID") & "'") & ", " & _
                        " " & IIf(Trim(dtItemHdr.Rows(0).Item("CustomerStoreID")) = "", "Null", "'" & dtItemHdr.Rows(0).Item("CustomerStoreID") & "'") & ", " & _
                        " '" & dtItemHdr.Rows(0).Item("ItemSet") & "', " & _
                        " '" & Replace(dtItemHdr.Rows(0).Item("CustomerItemDescr"), "'", "''") & "', " & _
                        " '" & Replace(dtItemHdr.Rows(0).Item("CustomerItemRef"), "'", "''") & "', " & _
                        " '" & Replace(dtItemHdr.Rows(0).Item("CustomerItemRef2"), "'", "''") & "', " & _
                        " '" & Replace(dtItemHdr.Rows(0).Item("VendorItemRef"), "'", "''") & "', " & _
                        " '" & Replace(dtItemHdr.Rows(0).Item("BarCodeCaption"), "'", "''") & "', " & _
                        " '" & Replace(dtItemHdr.Rows(0).Item("UPCNo"), "'", "''") & "', " & _
                        " " & IIf(Trim(dtItemHdr.Rows(0).Item("UnitID")) = "", "Null", "'" & dtItemHdr.Rows(0).Item("UnitID") & "'") & ", " & _
                        " " & IIf(Trim(dtItemHdr.Rows(0).Item("ItemLevelID")) = "", "Null", "'" & dtItemHdr.Rows(0).Item("ItemLevelID") & "'") & ", " & _
                        " " & dtItemHdr.Rows(0).Item("Qty") & ", " & _
                        " " & dtItemHdr.Rows(0).Item("Price") & ", " & _
                        " " & IIf(dtItemHdr.Rows(0).Item("AvgPrice") > 0 And System.Math.Round(dtItemHdr.Rows(0).Item("AvgPrice"), 4) <> System.Math.Round(dtItemHdr.Rows(0).Item("Price"), 4), dtItemHdr.Rows(0).Item("AvgPrice"), "null") & ", " & _
                        " " & dtItemHdr.Rows(0).Item("PurPrice") & ", " & _
                        " " & IIf(dtItemHdr.Rows(0).Item("AvgPurPrice") > 0 And System.Math.Round(dtItemHdr.Rows(0).Item("AvgPurPrice"), 4) <> System.Math.Round(dtItemHdr.Rows(0).Item("PurPrice"), 4), dtItemHdr.Rows(0).Item("AvgPurPrice"), "null") & ", " & _
                        " " & dtItemHdr.Rows(0).Item("LDP") & ", " & _
                        " " & dtItemHdr.Rows(0).Item("CommissionCustomerPage") & ", " & _
                        " " & dtItemHdr.Rows(0).Item("CommissionVendorPage") & ", " & _
                        " " & dtItemHdr.Rows(0).Item("CustomerComAmtType") & ", " & _
                        " " & dtItemHdr.Rows(0).Item("VendorComAmtType") & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("DeliveryDt"))) & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ConfirmDelDt"))) & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ShipTargetDt"))) & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ETD"))) & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ExFactory"))) & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ExtendedDt"))) & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("InDCDate"))) & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("InStoreDate"))) & ", " & _
                        " " & IIf(Trim(dtItemHdr.Rows(0).Item("ShipModeID")) = "", "Null", "'" & dtItemHdr.Rows(0).Item("ShipModeID") & "'") & ", " & _
                        " " & IIf(Trim(dtItemHdr.Rows(0).Item("PortofLoadingID")) = "", "Null", "'" & dtItemHdr.Rows(0).Item("PortofLoadingID") & "'") & ", " & _
                        " " & IIf(Trim(dtItemHdr.Rows(0).Item("PortofDischargeID")) = "", "Null", "'" & dtItemHdr.Rows(0).Item("PortofDischargeID") & "'") & ", " & _
                        " '" & Replace(dtItemHdr.Rows(0).Item("Destination"), "'", "''") & "'," & _
                        " " & IIf(Trim(strSampleID) = "", "Null", "'" & strSampleID & "'") & ", " & _
                        " " & IIf(Trim(dtItemHdr.Rows(0).Item("SOItemDtlID")) = "" Or Val(dtItemHdr.Rows(0).Item("SORef")) < 1, "Null", "'" & dtItemHdr.Rows(0).Item("SOItemDtlID") & "'") & ", " & _
                        " '" & Replace(dtItemHdr.Rows(0).Item("IDescr"), "'", "''") & "', " & _
                        " '" & Replace(dtItemHdr.Rows(0).Item("IDimn"), "'", "''") & "', " & _
                        " " & dtItemHdr.Rows(0).Item("CBM") & ", " & _
                        " " & dtItemHdr.Rows(0).Item("Weight") & ", " & _
                        " " & dtItemHdr.Rows(0).Item("WeightUnit") & ", " & _
                        " " & dtItemHdr.Rows(0).Item("ItQtyContainer") & ", " & _
                        " '" & Replace(dtItemHdr.Rows(0).Item("IPDescr"), "'", "''") & "', " & _
                        " '" & Replace(dtItemHdr.Rows(0).Item("IPDimn"), "'", "''") & "', " & _
                        " '" & Replace(dtItemHdr.Rows(0).Item("IPMargin"), "'", "''") & "', " & _
                        " '" & Replace(dtItemHdr.Rows(0).Item("IPNo"), "'", "''") & "', " & _
                        " " & dtItemHdr.Rows(0).Item("IPWt") & ", " & _
                        " " & dtItemHdr.Rows(0).Item("IPCBM") & ", " & _
                        " " & dtItemHdr.Rows(0).Item("IPQty") & ", " & _
                        " '" & Replace(dtItemHdr.Rows(0).Item("InnerBarCode"), "'", "''") & "', " & _
                        " '" & Replace(dtItemHdr.Rows(0).Item("InnerBarCodeValue"), "'", "''") & "', " & _
                        " '" & dtItemHdr.Rows(0).Item("MPType") & "', " & _
                        " '" & Replace(dtItemHdr.Rows(0).Item("OPDescr"), "'", "''") & "', " & _
                        " '" & Replace(dtItemHdr.Rows(0).Item("OPMargin"), "'", "''") & "', " & _
                        " " & dtItemHdr.Rows(0).Item("OPWt") & ", " & _
                        " " & dtItemHdr.Rows(0).Item("OPCBM") & ", " & _
                        " " & dtItemHdr.Rows(0).Item("OPQty") & ", " & _
                        " '" & Replace(dtItemHdr.Rows(0).Item("MstPackBarCode"), "'", "''") & "', " & _
                        " '" & Replace(dtItemHdr.Rows(0).Item("MstPackBarCodeValue"), "'", "''") & "', " & _
                        " '" & Replace(dtItemHdr.Rows(0).Item("PalletDescr"), "'", "''") & "', " & _
                        " '" & Replace(dtItemHdr.Rows(0).Item("PalletDimn"), "'", "''") & "', " & _
                        " " & dtItemHdr.Rows(0).Item("PalletWt") & ", " & _
                        " " & dtItemHdr.Rows(0).Item("PalletCBM") & ", " & _
                        " " & dtItemHdr.Rows(0).Item("PalletQty") & ", " & _
                        " '" & Replace(dtItemHdr.Rows(0).Item("PalletBarCode"), "'", "''") & "', " & _
                        " '" & Replace(dtItemHdr.Rows(0).Item("PalletBarCodeValue"), "'", "''") & "', " & _
                        " " & IIf(Trim(dtItemHdr.Rows(0).Item("Min_20Ft")) = "", "NULL", "'" & Trim(dtItemHdr.Rows(0).Item("Min_20Ft")) & "'") & ",  " & _
                        " " & IIf(Trim(dtItemHdr.Rows(0).Item("Max_20Ft")) = "", "NULL", "'" & Trim(dtItemHdr.Rows(0).Item("Max_20Ft")) & "'") & ",  " & _
                        " " & IIf(Trim(dtItemHdr.Rows(0).Item("Min_40Ft")) = "", "NULL", "'" & Trim(dtItemHdr.Rows(0).Item("Min_40Ft")) & "'") & ",  " & _
                        " " & IIf(Trim(dtItemHdr.Rows(0).Item("Max_40Ft")) = "", "NULL", "'" & Trim(dtItemHdr.Rows(0).Item("Max_40Ft")) & "'") & ",  " & _
                        " " & IIf(Trim(dtItemHdr.Rows(0).Item("Min_40Ft_HC")) = "", "NULL", "'" & Trim(dtItemHdr.Rows(0).Item("Min_40Ft_HC")) & "'") & ",  " & _
                        " " & IIf(Trim(dtItemHdr.Rows(0).Item("Max_40Ft_HC")) = "", "NULL", "'" & Trim(dtItemHdr.Rows(0).Item("Max_40Ft_HC")) & "'") & ",  " & _
                        " " & IIf(Trim(dtItemHdr.Rows(0).Item("CbmBlnc_20")) = "", "NULL", "'" & Trim(dtItemHdr.Rows(0).Item("CbmBlnc_20")) & "'") & ",  " & _
                        " " & IIf(Trim(dtItemHdr.Rows(0).Item("CbmBlnc_40")) = "", "NULL", "'" & Trim(dtItemHdr.Rows(0).Item("CbmBlnc_40")) & "'") & ",  " & _
                        " '" & Replace(dtItemHdr.Rows(0).Item("Remarks"), "'", "''") & "', " & _
                        " " & Val(dtItemHdr.Rows(0).Item("ItemRepeat")) & ", " & _
                        " " & Val(dtItemHdr.Rows(0).Item("HotStatus")) & ", " & _
                         " " & Val(dtItemHdr.Rows(0).Item("PPKQty")) & ", " & _
                        " " & Val(dtItemHdr.Rows(0).Item("PPKPrice")) & ", " & _
                        " " & Val(dtItemHdr.Rows(0).Item("PPKTotal")) & ", " & _
                         " '" & Trim(dtItemHdr.Rows(0).Item("MaterialNo")) & "', " & _
                        " '" & Trim(dtItemHdr.Rows(0).Item("POitemhdr_Itemno")) & "', " & _
                         " " & Trim(dtItemHdr.Rows(0).Item("DesignAmtType")) & ", " & _
                        " " & Trim(dtItemHdr.Rows(0).Item("DesignCharge")) & ", " & _
                        " " & Trim(dtItemHdr.Rows(0).Item("DesignAmtTypeVen")) & ", " & _
                        " " & Trim(dtItemHdr.Rows(0).Item("DesignChargeVen")) & ", " & _
                        " " & Trim(dtItemHdr.Rows(0).Item("BillToDc")) & ", " & _
                        " " & Trim(dtItemHdr.Rows(0).Item("Miscellaneous")) & ", " & _
                        " 1, 1, '" & CommonFxn.User.ID & "','" + strHangerAttached + "'," & _
                        " " & IIf(Trim(dtItemHdr.Rows(0).Item("CommissionAgentPage")) = "", "NULL", "'" & Trim(dtItemHdr.Rows(0).Item("CommissionAgentPage")) & "'") & ", " & _
                        " '" & Trim(dtItemHdr.Rows(0).Item("CR_AirWayNo")) & "', " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("CR_DispatchDt"))) & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("CR_ReceivedDt"))) & ", " & _
                        " '" & Trim(dtItemHdr.Rows(0).Item("CR_From")) & "', " & _
                        " '" & Trim(dtItemHdr.Rows(0).Item("CR_To")) & "', " & _
                        " '" & Trim(dtItemHdr.Rows(0).Item("CR_Desc")) & "', " & _
                        IIf(Trim(Request("CboPercentForItem")) = Nothing, "Null", "'" + Trim(Request("CboPercentForItem")) + "'") & ", " & _
                        IIf(Trim(Request("txtItemPercForItem")) = Nothing, "Null", "'" + Trim(Request("txtItemPercForItem")) + "'") & ", " & _
                        IIf(Trim(Request("txtQuality")) = Nothing, "Null", "'" + Trim(Request("txtQuality")) + "'") & ", " & _
                        IIf(Trim(dtItemHdr.Rows(0).Item("Attribute")) = "", "NULL", "'" & Replace(Trim(dtItemHdr.Rows(0).Item("Attribute")), "'", "''") & "'") & ", " & _
                        " " & dtItemHdr.Rows(0).Item("AgentCommType") & "," & _
                        " " & IIf(IsDBNull(dtItemHdr.Rows(0).Item("CommSettingType")), "NULL", dtItemHdr.Rows(0).Item("CommSettingType")) & "," & _
                        " " & Val(dtItemHdr.Rows(0).Item("DCPage")) & ", " & _
                        " " & Val(dtItemHdr.Rows(0).Item("PMPage")) & ", " & _
                        " " & Val(dtItemHdr.Rows(0).Item("OriginalPrice")) & " " & _
                        ")"
                    If CommonFxn.ExecuteQuery(strQry, strpRowID, "Insertion", "POItemHdr") < 0 Then
                        strpRowID = ""
                        ErrorCode2Msg("Could not Insert Item's Header Information !!")
                        CommonFxn.ExecuteQuery("Rollback Tran")
                        Exit Sub
                    End If
                    strQry = "select StyleRemarks from ItemMst where prowid= '" & dtItemHdr.Rows(0).Item("ItemID") & "'"
                    DsRemark = CommonFxn.GetData(strQry)
                    If CommonFxn.ExecuteQuery(strQry, strpRowID, "Updation", "POHdr") < 0 Then
                        strpRowID = ""
                        ErrorCode2Msg("Could not Update Item Remark  !!")
                        CommonFxn.ExecuteQuery("Rollback Tran")
                        Exit Sub
                    End If
                    POFxn.InsertModLogIfSKUAddedAfterTnA(strHdrID, strpRowID, IIf(dtItemHdr.Rows(0).Item("CustomerItemRef") <> "", dtItemHdr.Rows(0).Item("CustomerItemRef"), IIf(dtItemHdr.Rows(0).Item("ItemNo") <> "", dtItemHdr.Rows(0).Item("ItemNo"), dtItemHdr.Rows(0).Item("ItemSet"))))
                Else
                    strpRowIDItemHdr = strpRowID
                    strQry = "Update POItemHdr Set " & _
                        " ItemID = " & IIf(Trim(dtItemHdr.Rows(0).Item("ItemID")) = "", "Null", "'" & dtItemHdr.Rows(0).Item("ItemID") & "'") & ", " & _
                        " ColorID = " & IIf(Trim(dtItemHdr.Rows(0).Item("ColorID")) = "", "Null", "'" & dtItemHdr.Rows(0).Item("ColorID") & "'") & ", " & _
                        " CustomerStoreID = " & IIf(Trim(dtItemHdr.Rows(0).Item("CustomerStoreID")) = "", "Null", "'" & dtItemHdr.Rows(0).Item("CustomerStoreID") & "'") & ", " & _
                        " ItemSet = '" & dtItemHdr.Rows(0).Item("ItemSet") & "', " & _
                        " CustomerItemDescr = '" & Replace(dtItemHdr.Rows(0).Item("CustomerItemDescr"), "'", "''") & "', " & _
                        " CustomerItemRef = '" & Replace(dtItemHdr.Rows(0).Item("CustomerItemRef"), "'", "''") & "', " & _
                        " CustomerItemRef2 = '" & Replace(dtItemHdr.Rows(0).Item("CustomerItemRef2"), "'", "''") & "', " & _
                        " VendorItemRef = '" & Replace(dtItemHdr.Rows(0).Item("VendorItemRef"), "'", "''") & "', " & _
                        " BarCodeCaption = '" & Replace(dtItemHdr.Rows(0).Item("BarCodeCaption"), "'", "''") & "', " & _
                        " UPCNo = '" & Replace(dtItemHdr.Rows(0).Item("UPCNo"), "'", "''") & "', " & _
                        " UnitID = " & IIf(Trim(dtItemHdr.Rows(0).Item("UnitID")) = "", "Null", "'" & dtItemHdr.Rows(0).Item("UnitID") & "'") & ", " & _
                        " ItemLevelID = " & IIf(Trim(dtItemHdr.Rows(0).Item("ItemLevelID")) = "", "Null", "'" & dtItemHdr.Rows(0).Item("ItemLevelID") & "'") & ", " & _
                        " Qty = " & dtItemHdr.Rows(0).Item("Qty") & ", " & _
                        " Price = " & dtItemHdr.Rows(0).Item("Price") & ", " & _
                        " AvgPrice = " & IIf(dtItemHdr.Rows(0).Item("AvgPrice") > 0 And System.Math.Round(dtItemHdr.Rows(0).Item("AvgPrice"), 4) <> System.Math.Round(dtItemHdr.Rows(0).Item("Price"), 4), dtItemHdr.Rows(0).Item("AvgPrice"), "null") & ", " & _
                        " PurPrice = " & dtItemHdr.Rows(0).Item("PurPrice") & ", " & _
                        " AvgPurPrice = " & IIf(dtItemHdr.Rows(0).Item("AvgPurPrice") > 0 And System.Math.Round(dtItemHdr.Rows(0).Item("AvgPurPrice"), 4) <> System.Math.Round(dtItemHdr.Rows(0).Item("PurPrice"), 4), dtItemHdr.Rows(0).Item("AvgPurPrice"), "null") & ", " & _
                        " LDP = " & dtItemHdr.Rows(0).Item("LDP") & ", " & _
                        " CommissionCustomerPage = " & dtItemHdr.Rows(0).Item("CommissionCustomerPage") & ", " & _
                        " CommissionVendorPage = " & dtItemHdr.Rows(0).Item("CommissionVendorPage") & ", " & _
                        " CustomerComAmtType = " & dtItemHdr.Rows(0).Item("CustomerComAmtType") & ", " & _
                        " VendorComAmtType = " & dtItemHdr.Rows(0).Item("VendorComAmtType") & ", " & _
                        " DeliveryDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("DeliveryDt"))) & ", " & _
                        " ConfirmDelDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ConfirmDelDt"))) & ", " & _
                        " ShipTargetDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ShipTargetDt"))) & ", " & _
                        " ETD = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ETD"))) & ", " & _
                        " ExFactory = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ExFactory"))) & ", " & _
                        " ExtendedDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ExtendedDt"))) & ", " & _
                        " ShipModeID = " & IIf(Trim(dtItemHdr.Rows(0).Item("ShipModeID")) = "", "Null", "'" & dtItemHdr.Rows(0).Item("ShipModeID") & "'") & ", " & _
                        " PortofLoadingID = " & IIf(Trim(dtItemHdr.Rows(0).Item("PortofLoadingID")) = "", "Null", "'" & dtItemHdr.Rows(0).Item("PortofLoadingID") & "'") & ", " & _
                        " PortofDischargeID = " & IIf(Trim(dtItemHdr.Rows(0).Item("PortofDischargeID")) = "", "Null", "'" & dtItemHdr.Rows(0).Item("PortofDischargeID") & "'") & ", " & _
                        " Destination = '" & Replace(dtItemHdr.Rows(0).Item("Destination"), "'", "''") & "', " & _
                        " InDCDate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("InDCDate"))) & ", " & _
                        " InStoreDate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("InStoreDate"))) & ", " & _
                        " /* SRID = " & IIf(Trim(strSampleID) = "", "Null", "'" & strSampleID & "'") & ", */ " & _
                        " SOItemDtlID = " & IIf(Trim(dtItemHdr.Rows(0).Item("SOItemDtlID")) = "" Or Val(dtItemHdr.Rows(0).Item("SORef")) < 1, "Null", "'" & dtItemHdr.Rows(0).Item("SOItemDtlID") & "'") & ", " & _
                        " IDescr = '" & Replace(dtItemHdr.Rows(0).Item("IDescr"), "'", "''") & "', " & _
                        " IDimn = '" & Replace(dtItemHdr.Rows(0).Item("IDimn"), "'", "''") & "', " & _
                        " CBM = " & dtItemHdr.Rows(0).Item("CBM") & ", " & _
                        " Weight = " & dtItemHdr.Rows(0).Item("Weight") & ", " & _
                        " WeightUnit = " & dtItemHdr.Rows(0).Item("WeightUnit") & ", " & _
                        " ItQtyContainer = " & dtItemHdr.Rows(0).Item("ItQtyContainer") & ", " & _
                        " IPDescr = '" & Replace(dtItemHdr.Rows(0).Item("IPDescr"), "'", "''") & "', " & _
                        " IPDimn = '" & Replace(dtItemHdr.Rows(0).Item("IPDimn"), "'", "''") & "', " & _
                        " IPMargin = '" & Replace(dtItemHdr.Rows(0).Item("IPMargin"), "'", "''") & "', " & _
                        " IPNo = '" & Replace(dtItemHdr.Rows(0).Item("IPNo"), "'", "''") & "', " & _
                        " IPWt = " & dtItemHdr.Rows(0).Item("IPWt") & ", " & _
                        " IPCBM = " & dtItemHdr.Rows(0).Item("IPCBM") & ", " & _
                        " IPQty = " & dtItemHdr.Rows(0).Item("IPQty") & ", " & _
                        " InnerBarCode = '" & Replace(dtItemHdr.Rows(0).Item("InnerBarCode"), "'", "''") & "', " & _
                        " InnerBarCodeValue = '" & Replace(dtItemHdr.Rows(0).Item("InnerBarCodeValue"), "'", "''") & "', " & _
                        " MPType = '" & dtItemHdr.Rows(0).Item("MPType") & "', " & _
                        " OPDescr = '" & Replace(dtItemHdr.Rows(0).Item("OPDescr"), "'", "''") & "', " & _
                        " OPMargin = '" & Replace(dtItemHdr.Rows(0).Item("OPMargin"), "'", "''") & "', " & _
                        " OPWt = " & dtItemHdr.Rows(0).Item("OPWt") & ", " & _
                        " OPCBM = " & dtItemHdr.Rows(0).Item("OPCBM") & ", " & _
                        " OPQty = " & dtItemHdr.Rows(0).Item("OPQty") & ", " & _
                        " MstPackBarCode = '" & Replace(dtItemHdr.Rows(0).Item("MstPackBarCode"), "'", "''") & "', " & _
                        " MstPackBarCodeValue = '" & Replace(dtItemHdr.Rows(0).Item("MstPackBarCodeValue"), "'", "''") & "', " & _
                        " PalletDescr = '" & Replace(dtItemHdr.Rows(0).Item("PalletDescr"), "'", "''") & "', " & _
                        " PalletDimn = '" & Replace(dtItemHdr.Rows(0).Item("PalletDimn"), "'", "''") & "', " & _
                        " PalletWt = " & dtItemHdr.Rows(0).Item("PalletWt") & ", " & _
                        " PalletCBM = " & dtItemHdr.Rows(0).Item("PalletCBM") & ", " & _
                        " PalletQty = " & dtItemHdr.Rows(0).Item("PalletQty") & ", " & _
                        " PalletBarCode = '" & Replace(dtItemHdr.Rows(0).Item("PalletBarCode"), "'", "''") & "', " & _
                        " PalletBarCodeValue = '" & Replace(dtItemHdr.Rows(0).Item("PalletBarCodeValue"), "'", "''") & "', " & _
                        " Min_20Ft= " & IIf(Trim(dtItemHdr.Rows(0).Item("Min_20Ft")) = "", "NULL", "'" & Trim(dtItemHdr.Rows(0).Item("Min_20Ft")) & "'") & ",  " & _
                        " Max_20Ft= " & IIf(Trim(dtItemHdr.Rows(0).Item("Max_20Ft")) = "", "NULL", "'" & Trim(dtItemHdr.Rows(0).Item("Max_20Ft")) & "'") & ",  " & _
                        " Min_40Ft= " & IIf(Trim(dtItemHdr.Rows(0).Item("Min_40Ft")) = "", "NULL", "'" & Trim(dtItemHdr.Rows(0).Item("Min_40Ft")) & "'") & ",  " & _
                        " Max_40Ft= " & IIf(Trim(dtItemHdr.Rows(0).Item("Max_40Ft")) = "", "NULL", "'" & Trim(dtItemHdr.Rows(0).Item("Max_40Ft")) & "'") & ",  " & _
                        " Min_40Ft_HC= " & IIf(Trim(dtItemHdr.Rows(0).Item("Min_40Ft_HC")) = "", "NULL", "'" & Trim(dtItemHdr.Rows(0).Item("Min_40Ft_HC")) & "'") & ",  " & _
                        " Max_40Ft_HC= " & IIf(Trim(dtItemHdr.Rows(0).Item("Max_40Ft_HC")) = "", "NULL", "'" & Trim(dtItemHdr.Rows(0).Item("Max_40Ft_HC")) & "'") & ",  " & _
                        " CbmBlnc_20= " & IIf(Trim(dtItemHdr.Rows(0).Item("CbmBlnc_20")) = "", "NULL", "'" & Trim(dtItemHdr.Rows(0).Item("CbmBlnc_20")) & "'") & ",  " & _
                        " CbmBlnc_40= " & IIf(Trim(dtItemHdr.Rows(0).Item("CbmBlnc_40")) = "", "NULL", "'" & Trim(dtItemHdr.Rows(0).Item("CbmBlnc_40")) & "'") & ",  " & _
                        " Remarks = '" & Replace(dtItemHdr.Rows(0).Item("Remarks"), "'", "''") & "', " & _
                        " ItemRepeat = " & Val(dtItemHdr.Rows(0).Item("ItemRepeat")) & ", " & _
                        " HotStatus = " & Val(dtItemHdr.Rows(0).Item("HotStatus")) & ", " & _
                        " recEnable=1, recDirty=1, recDt = getDate(), recUser='" & CommonFxn.User.ID & "', " & _
                        " PPKQty= " & dtItemHdr.Rows(0).Item("PPKQty") & ", " & _
                        " PPKPrice = " & dtItemHdr.Rows(0).Item("PPKPrice") & ", " & _
                        " PPKTotal = " & dtItemHdr.Rows(0).Item("PPKTotal") & ", " & _
                        " MaterialNo = '" & dtItemHdr.Rows(0).Item("MaterialNo") & "', " & _
                        " ItemNo = '" & dtItemHdr.Rows(0).Item("POitemhdr_Itemno") & "', " & _
                        " DesignAmtType=" & Trim(dtItemHdr.Rows(0).Item("DesignAmtType")) & ", " & _
                        " DesignCharge=" & Trim(dtItemHdr.Rows(0).Item("DesignCharge")) & " ," & _
                         " DesignAmtTypeVen=" & Trim(dtItemHdr.Rows(0).Item("DesignAmtTypeVen")) & ", " & _
                        " DesignChargeVen=" & Trim(dtItemHdr.Rows(0).Item("DesignChargeVen")) & " ," & _
                        " BillToDc=" & Trim(dtItemHdr.Rows(0).Item("BillToDc")) & ", " & _
                        " Miscellaneous=" & Trim(dtItemHdr.Rows(0).Item("Miscellaneous")) & ", " & _
                        " HangerAttached = '" & strHangerAttached & "', " & _
                        " CR_AirWayNo='" & Trim(dtItemHdr.Rows(0).Item("CR_AirWayNo")) & "', " & _
                        " CR_DispatchDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("CR_DispatchDt"))) & ", " & _
                        " CR_ReceivedDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("CR_ReceivedDt"))) & ", " & _
                        " CR_From='" & Trim(dtItemHdr.Rows(0).Item("CR_From")) & "', " & _
                        " CR_To='" & Trim(dtItemHdr.Rows(0).Item("CR_To")) & "', " & _
                        " ItemDistribution=" & IIf(Trim(Request("CboPercentForItem")) = Nothing, "Null", "'" + Trim(Request("CboPercentForItem")) + "'") & ", " & _
                        " ItemDistributionValue=" & IIf(Trim(Request("txtItemPercForItem")) = Nothing, "Null", "'" + Trim(Request("txtItemPercForItem")) + "'") & ", " & _
                        " ItemQuality=" & IIf(Trim(Request("txtQuality")) = Nothing, "Null", "'" + Trim(Request("txtQuality")) + "'") & ", " & _
                        " CR_Desc='" & Trim(dtItemHdr.Rows(0).Item("CR_Desc")) & "', " & _
                        " CommissionAgentPage=" & IIf(Trim(dtItemHdr.Rows(0).Item("CommissionAgentPage")) = "", "NULL", Trim(dtItemHdr.Rows(0).Item("CommissionAgentPage"))) & "," & _
                        " AgentCommType = " & dtItemHdr.Rows(0).Item("AgentCommType") & ", " & _
                        " Attribute = " & IIf(Trim(dtItemHdr.Rows(0).Item("Attribute")) = "", "NULL", "'" & Replace(Trim(dtItemHdr.Rows(0).Item("Attribute")), "'", "''") & "'") & "," & _
                        " CommSettingType = " & IIf(IsDBNull(dtItemHdr.Rows(0).Item("CommSettingType")), "NULL", dtItemHdr.Rows(0).Item("CommSettingType")) & "," & _
                        " DCPage = " & Val(dtItemHdr.Rows(0).Item("DCPage")) & ", " & _
                        " PMPage = " & Val(dtItemHdr.Rows(0).Item("PMPage")) & ", " & _
                        " OriginalPrice = " & Val(dtItemHdr.Rows(0).Item("OriginalPrice")) & " " & _
                        " Where pRowID = '" & strpRowID & "' "
                    If CommonFxn.ExecuteQuery(strQry, strpRowID, "Updation", "POItemHdr") < 0 Then
                        ErrorCode2Msg("Could not Update Item's Header Information !!")
                        CommonFxn.ExecuteQuery("Rollback Tran")
                        Exit Sub
                    End If
                    POFxn.UpdateModLog(dtModLog)

                    ' Update Test Report ActualDt in TnA, Added by Mohit on 25 Aug,2017 for Indian Inc
                    If CommonFxn.GetValidationValue(22) > 0 Then
                        POFxn.ValidateTestReport(strpRowID)
                    End If

                End If
            End If
            ' ---------------------------------------------------------------------------------

            ' -- Save Item Header Size Matrix -------------------------------------------------
            If blnItemHdrProdSpecsDirty Then
                If Not SaveProductSpecs() Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Exit Sub
                End If
            End If
            ' ---------------------------------------------------------------------------------

            ' -- Save Item Header Size Matrix -------------------------------------------------
            If blnSetSizeMatrixDirty Then
                If Not SaveSetSizeMatrix() Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Exit Sub
                End If
            End If
            ' ---------------------------------------------------------------------------------

            ' -- Save Ship To Quantity Break-up -----------------------------------------------
            If blnShipToQtyDirty Then
                'Color Wise Style Cutomization For GMAX by DK(25-JUL-15)
                If blnColorWiseStyle Then
                    If Not SaveShipToBreakUp_ColorWiseStyle() Then
                        CommonFxn.ExecuteQuery("Rollback Tran")
                        Exit Sub
                    End If
                Else
                    If Not SaveShipToBreakUp() Then
                        CommonFxn.ExecuteQuery("Rollback Tran")
                        Exit Sub
                    End If
                End If

            End If
            ' ---------------------------------------------------------------------------------

            ' -- Save Ship To & Size Quantity Break-up ----------------------------------------
            If blnShipToSzQtyDirty Then

                'Color Wise Style Cutomization For GMAX by DK(25-JUL-15)
                If blnColorWiseStyle Then
                    If Not SaveShipToSizeBreakUp_ColorWiseStyle() Then
                        CommonFxn.ExecuteQuery("Rollback Tran")
                        Exit Sub
                    End If
                Else
                    If Not SaveShipToSizeBreakUp() Then
                        CommonFxn.ExecuteQuery("Rollback Tran")
                        Exit Sub
                    End If
                End If

            End If
            ' ---------------------------------------------------------------------------------

            ' -- Save Item Matrix -------------------------------------------------------------
            If blnItemDtlDirty Then
                If Not SaveItemMatrix() Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Exit Sub
                End If
            End If
            ' ---------------------------------------------------------------------------------

            ' -- Save Item Matrix -------------------------------------------------------------
            If blnCriticalDirty Then
                If Not SaveCriticalAnalysis() Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Exit Sub
                End If
            End If
            ' ---------------------------------------------------------------------------------

            ' -- Save Item Status(Enable/Disable) ---------------------------------------------
            If Val(Request("ItemStatus")) > 0 Then
                strQry = "|"
                If Trim(dtHdr.Rows(0).Item("BuyerPONo")) <> "" Then
                    strQry &= Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " No. " & Trim(dtHdr.Rows(0).Item("BuyerPONo"))
                Else
                    strQry &= Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypeID) < 50, "72~21~21", "72~31~31"))) & " " & Trim(dtHdr.Rows(0).Item("IIPONo"))
                End If
                strQry &= " Received|"
                If Not IsDBNull(dtHdr.Rows(0).Item("BuyerPODt")) Then
                    strQry &= CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("BuyerPODt"))
                Else
                    strQry &= CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ReciptDate"))
                End If
                If Not POFxn.SaveItemStatus(Trim(dtItemHdr.Rows(0).Item("ItemID")), 1, strQry, FrontObject.removeZeros(dtItemHdr.Rows(0).Item("ItemNo"))) Then
                    ErrorCode2Msg("Unable to change Item Status")
                End If
            End If
            ' -----------------------------------------------------------------------------

            ' -- Save PO Header -----------------------------------------------------------
            strQry = ""
            If Trim(strhdPOOrderType) <> "" Then
                strQry &= " OrderType = " & IIf(Trim(strhdPOOrderType) = "R", "1", "0") & ", "
            End If
            If Val(strPOTypeID) = 41 And dtHdr.Rows(0).Item("PurCurrencyDirty") = 1 Then
                strQry &= " PurCurrencyID = " & IIf(Trim(dtHdr.Rows(0).Item("PurCurrencyID")) = "", "Null", "'" & dtHdr.Rows(0).Item("PurCurrencyID") & "'") & ", "
            End If
            If Trim(strQry) <> "" Then
                strQry = "Update POHdr set " & strQry & " " & _
                    " recDt=getDate(), recUser='" & CommonFxn.User.ID & "' " & _
                    " Where pRowID = '" & strHdrID & "' "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not Update PO Header Information!!")
                    Exit Sub
                End If
            End If
            ' -----------------------------------------------------------------------------

            CommonFxn.ExecuteQuery("Commit Tran")
            'If blnAgentCommission Then
            '    SaveAgentCommissionWithItem()
            'End If
            ErrorCode2Msg("")
            LoadDataTables()
            blnRefresh = True
        End Sub
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) & Trim(strRemoveStatus) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode) _
                & IIf(Trim(str0ErrCode) <> "" And Trim(strRemoveStatus) <> "", " PLUS ", "") _
                & IIf(Trim(strRemoveStatus) <> "", "Some of the Address(es) could not be removed", "")
        End Sub
        Protected Sub btnClose_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnClose.ServerClick, btnCancel.ServerClick, btnHold.ServerClick, btnRework.ServerClick
            Dim strErrMsg As String
            strErrMsg = POFxn.SavePOItemStatus(strpRowID, IIf(UCase(sender.id) = "BTNCANCEL", 50, IIf(UCase(sender.id) = "BTNCLOSE", 65, IIf(UCase(sender.id) = "BTNHOLD", 20, 0))), Trim(Request("hdCancelReason")))
            If Trim(strErrMsg) <> "" Then
                ErrorCode2Msg(strErrMsg)
                Exit Sub
            End If
            intCloseMe = IIf(UCase(sender.id) = "BTNCANCEL", 1, IIf(UCase(sender.id) = "BTNCLOSE", 1, 0))
            If intCloseMe = 0 Then LoadDataTables()
            blnRefresh = True
        End Sub
        Protected Sub btnRemove_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnRemove.ServerClick
            Dim strTemp As String
            strTemp = POFxn.RemoveSetItem(strpRowID)
            ErrorCode2Msg(strTemp)
            If Trim(strTemp) = "" Then intCloseMe = 1 : blnRefresh = True
        End Sub

#Region " Get Item Header "
        Private Function GetPOItemHeader() As Boolean
            Dim blnDirty, blnCurrDirty, blnADirty() As Boolean
            ReDim blnADirty(4)

            If Trim(strpRowID) = "" Then
                blnDirty = True
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "Qty", Val(Request("txtOrderQty")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "Price", Val(Request("txtPrice")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "DeliveryDt", Trim(Request("txtDelvTgtDt")), blnDirty, "D")
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "ConfirmDelDt", Trim(Request("txtConfirmDelDt")), blnDirty, "D")
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "ETD", Trim(Request("txtETD")), blnDirty, "D")
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "ExFactory", Trim(Request("txtExFactoryDt")), blnDirty, "D")
            Else
                If blnEditPrice And blnModificationLog AndAlso Trim(Request("hdPriceChangeReason")) <> "" Then
                    blnADirty(1) = POFxn.SetValueToDataRowX(dtItemHdr.Rows(0), "Price", Val(Request("txtPrice")), dtModLog, "032", strpRowID, "POItemHdr", "Price changed from " & Trim(dtHdr.Rows(0).Item("CurrencyName")) & " #old# to " & dtHdr.Rows(0).Item("CurrencyName") & " #new# Reason: " & Trim(Split(Request("hdPriceChangeReason"), "~")(0)), "N", 4)
                ElseIf blnEditPrice Then
                    blnADirty(1) = POFxn.SetValueToDataRowX(dtItemHdr.Rows(0), "Price", Val(Request("txtPrice")), dtModLog, "032", strpRowID, "POItemHdr", "Price changed from " & Trim(dtHdr.Rows(0).Item("CurrencyName")) & " #old# to " & dtHdr.Rows(0).Item("CurrencyName") & " #new#", "N", 4)
                End If
                If intMode > 0 Then
                    blnADirty(0) = POFxn.SetValueToDataRowX(dtItemHdr.Rows(0), "Qty", Val(Request("txtOrderQty")), dtModLog, "031", strpRowID, "POItemHdr", "Qty changed from #old# " & Trim(dtItemHdr.Rows(0).Item("UnitDs")) & " to #new# " & Trim(dtItemHdr.Rows(0).Item("UnitDs")), "N")
                    blnADirty(2) = POFxn.SetValueToDataRowX(dtItemHdr.Rows(0), "DeliveryDt", Trim(Request("txtDelvTgtDt")), dtModLog, "036", strpRowID, "POItemHdr", "Delivery date changed from #old# to #new#", "D")
                    blnADirty(3) = POFxn.SetValueToDataRowX(dtItemHdr.Rows(0), "ConfirmDelDt", Trim(Request("txtConfirmDelDt")), dtModLog, "037", strpRowID, "POItemHdr", "Conf. Delivery date changed from #old# to #new#", "D")
                    blnADirty(3) = POFxn.SetValueToDataRowX(dtItemHdr.Rows(0), "ETD", Trim(Request("txtETD")), dtModLog, "039", strpRowID, "POItemHdr", "PO ETD changed from #old# to #new#", "D")
                    blnADirty(4) = POFxn.SetValueToDataRowX(dtItemHdr.Rows(0), "ExFactory", Trim(Request("txtExFactoryDt")), dtModLog, "038", strpRowID, "POItemHdr", "Ex-factory date changed from #old# to #new#", "D")
                    If blnModificationLog AndAlso Trim(Request("hdShipViaChangeReason")) <> "" Then
                        blnDirty = POFxn.SetValueToDataRowX(dtItemHdr.Rows(0), "ShipMode", Trim(Split(Request("hdShipViaChangeReason"), "~")(1)) & ".", dtModLog, "040", strpRowID, "POItemHdr", "Shipment Mode changed from #old# to #new# Reason: " & Trim(Split(Request("hdShipViaChangeReason"), "~")(0)), "T")
                    End If
                End If
            End If

            dtItemHdr.Rows(0).Item("AvgPrice") = dtItemHdr.Rows(0).Item("Price")

            If blnEditPrice Then
                'blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "LDP", Val(Request("txtRetailPrice")), blnDirty)
                'Add Feild in Modification Log For Krimson Cutomization---By DK(21July2015)
                blnADirty(1) = POFxn.SetValueToDataRowX(dtItemHdr.Rows(0), "LDP", Val(Request("txtRetailPrice")), dtModLog, "033", strpRowID, "POItemHdr", "Retail Price changed from #old# to #new# ")
            End If

            If intMode > 0 Then
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "CustomerStoreID", Trim(Request("cboCustomerStore")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "UnitID", Trim(Request("cboUnit")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "ShipTargetDt", Trim(Request("txtShipTargetDt")), blnDirty, "D")

                If blnCommission Or Trim(strpRowID) = "" Then
                    'Add Feild in Modification Log For Krimson Cutomization---By DK(21July2015)
                    blnADirty(1) = POFxn.SetValueToDataRowX(dtItemHdr.Rows(0), "CommissionCustomerPage", Val(Request("txtCommissionCustomerPage")), dtModLog, "034", strpRowID, "POItemHdr", "Customer Commission changed from #old# to #new# ")
                    blnADirty(2) = POFxn.SetValueToDataRowX(dtItemHdr.Rows(0), "CommissionVendorPage", Val(Request("txtCommissionVendorPage")), dtModLog, "035", strpRowID, "POItemHdr", "Vendor Commission changed from #old# to #new# ")
                    If blnCommissionSetting Then
                        FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "CommSettingType", IIf(Request("hdCommSettingType") = "", DBNull.Value, Val(Request("hdCommSettingType"))), blnDirty)
                    End If
                    'blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "CommissionCustomerPage", Val(Request("txtCommissionCustomerPage")), blnDirty)
                    'blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "CommissionVendorPage", Val(Request("txtCommissionVendorPage")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "DesignCharge", Val(Request("txtDesignCharge")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "DesignChargeVen", Val(Request("txtDesignChargeVen")), blnDirty)
                    '' Comission Amount type Section Added By Niraj 22-Aprl-2015
                    blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "CustomerComAmtType", Val(Request("hdCboCAmtType")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "VendorComAmtType", Val(Request("hdCboVAmtType")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "DesignAmtType", Val(Request("hdDesignCharge")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "DesignAmtTypeVen", Val(Request("hdDesignChargeVen")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "BillToDc", Val(Request("hdCboBillToDc")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "Miscellaneous", Val(Request("hdCboMiscellaneous")), blnDirty)

                    If blnCommission AndAlso CommonFxn.GetValidationValue("111") > 0 Then
                        blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "DCPage", Val(Request("txtDCPage")), blnDirty)
                        blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "PMPage", Val(Request("txtPMPage")), blnDirty)
                    End If
                End If

                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "BarCodeCaption", Trim(Request("txtBarCodeCaption")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "UPCNo", Trim(Request("txtUPC")), blnDirty)
                ' added by Vivek Singh for Montrose
                If blnPrePack Then
                    blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "POItemhdr_Itemno", Trim(Request("txtitemNo")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "MaterialNo", Trim(Request("txtmaterialno")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "PPKQty", Val(Request("txtppqty")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "PPKTotal", Val(Request("txttppack")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "PPKPrice", Val(Request("txtppprice")), blnDirty)
                End If
                ' End vivek
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "ItemRepeat", Val(Request("hdItemRepeat")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "HotStatus", Val(Request("hdHotStatus")), blnDirty)
                If blnAgentCommission Then
                    blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "CommissionAgentPage", Val(Request("txtCommissionAgentPage")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "AgentCommType", Val(Request("hdAgentCommType")), blnDirty)
                End If

                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "ShipModeID", Trim(Request("cboShipVia")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "CustomerItemRef", Trim(Request("txtCustItemRef")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "CustomerItemRef2", Trim(Request("txtCustItemRef2")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "VendorItemRef", Trim(Request("txtVendorItemRef")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "CustomerItemDescr", HttpUtility.UrlDecode(Trim(Request("txtCustomerDescr"))), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "Remarks", Trim(Request("txtPOItemRemarks")), blnDirty)

                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "ExtendedDt", Trim(Request("txtExtendedDt")), blnDirty, "D")
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "ItemSet", Trim(Request("txtSetCode")), blnDirty)

                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "PortofLoading", Trim(Request("txtPortofLoading")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "PortofLoadingID", Trim(Request("hdPortofLoadingID")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "VesselSailOutDayOfWeek", Val(Request("hdVesselSailOutDayOfWeek")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "CutOffDays", Val(Request("txtCutOffDays")), blnDirty)

                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "PortofDischarge", Trim(Request("txtPortofDischarge")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "PortofDischargeID", Trim(Request("hdPortofDischargeID")), blnDirty)

                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "Destination", Trim(Request("txtDestination")), blnDirty)

                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "ColorID", Trim(Request("hdColorhID")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "ColorDescr", Trim(Request("txtColor")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "InDCDate", Trim(Request("txtDCDt")), blnDirty, "D")
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "InStoreDate", Trim(Request("txtStoreDt")), blnDirty, "D")
                'blnDirty =  FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "ItemID", Request("txtSetItemID"), blnDirty)

                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "IDescr", Trim(Request("txtIDescr")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "IDimn", Trim(Request("txtIDimn")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "CBM", Val(Request("txtCBM")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "Weight", Val(Request("txtWeight")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "WeightUnit", Val(Request("hdWeightUnit")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "ItQtyContainer", Val(Request("txtItQtyContainer")), blnDirty)

                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "IPDescr", Trim(Request("txtIPDescr")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "IPDimn", Trim(Request("txtIPDimn")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "IPMargin", Trim(Request("txtIPMargin")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "IPNo", Trim(Request("txtIPNo")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "IPWt", Val(Request("txtIWt")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "IPCBM", Val(Request("txtICBM")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "IPQty", Val(Request("txtIQty")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "InnerBarCode", Trim(Request("txtInnerBarCode")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "InnerBarCodeValue", Trim(Request("txtInnerBarCodeValue")), blnDirty)

                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "MPType", Trim(Request("cboMPType")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "OPDescr", Trim(Request("txtODescr")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "OPMargin", Trim(Request("txtOPMargin")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "OPWt", Val(Request("txtOWt")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "OPCBM", Val(Request("txtOCBM")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "OPQty", Val(Request("txtOQty")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "MstPackBarCode", Trim(Request("txtBarCode")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "MstPackBarCodeValue", Trim(Request("txtBarCodeValue")), blnDirty)

                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "PalletDescr", Trim(Request("txtPalletDescr")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "PalletDimn", Trim(Request("txtPalletDimn")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "PalletWt", Val(Request("txtPalletWt")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "PalletCBM", Val(Request("txtPalletCBM")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "PalletQty", Val(Request("txtPalletQty")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "PalletBarCode", Trim(Request("txtPalletBarCode")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "PalletBarCodeValue", Trim(Request("txtPalletBarCodeValue")), blnDirty)

                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "SORef", Val(Request("chkSOItemDtl")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "SOItemDtlID", Trim(Request("hdSOItemDtlID")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "SOID", Trim(Request("hdSOID")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "SOItemHdrID", Trim(Request("hdSOItemHdrID")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "SOBuyerPONo", Trim(Request("hdSOBuyerPONo")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "SOReciptDate", Trim(Request("SOReciptDate")), blnDirty, "D")
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "SODeliveryDate", Trim(Request("hdSODeliveryDate")), blnDirty, "D")
                If blnContainerCapacity Then
                    'Container Cubic Capcity-----------------------------------------------
                    blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "Min_20Ft", Val(Request("txt20min")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "Max_20Ft", Val(Request("txt20max")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "Min_40Ft", Val(Request("txt40min")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "Max_40Ft", Val(Request("txt40max")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "Min_40Ft_HC", Val(Request("txt40hcmin")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "Max_40Ft_HC", Val(Request("txt40hcmax")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "CbmBlnc_20", Val(Request("txt20BlncCBM")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "CbmBlnc_40", Val(Request("txt40BlncCBM")), blnDirty)
                End If
                '-----------------------
            End If
            'Courier Detail By Deepak 29June2015
            blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "CR_AirWayNo", Trim(Request("TxtAirWayNo")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "CR_From", Trim(Request("TxtCSSource")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "CR_To", Trim(Request("TxtCSDestination")), blnDirty)

            blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "CR_Desc", Trim(Request("txtCSRemarks")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "CR_DispatchDt", Trim(Request("txtCSDispatchDt")), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "CR_ReceivedDt", Trim(Request("txtCSReceivedDt")), blnDirty, "D")

            If Val(strPOTypeID) = 41 Or blnVendorPrice Then
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "PurPrice", Val(Request("txtPurPrice")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "AvgPurPrice", Val(Request("txtPurPrice")), blnDirty)
                blnCurrDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PurCurrencyID", Trim(Request("hdPurCurrencyID")), False)
                If blnCurrDirty Then
                    dtHdr.Rows(0).Item("PurCurrencyName") = Trim(Request("hdPurCurrencyName"))
                    dtHdr.Rows(0).Item("PurCurrencyDirty") = 1
                End If
            End If

            blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "OriginalPrice", Val(Request("txtOriginalPrice")), blnDirty)

            If blnAttribute Then
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "Attribute", Trim(Request("txtAttribute")), blnDirty)
            Else
                blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "Attribute", " ", blnDirty)
            End If

            'Item Level Added by amit on 08-Dec-2015
            blnDirty = FrontObject.SetValueToDataRow(dtItemHdr.Rows(0), "ItemLevelID", cboItemLevel.SelectedValue, blnDirty)

            ' ---- Return, if Dirty ---------------------------------
            If blnDirty Then Return True
            Dim i As Int16
            For i = 0 To blnADirty.Length - 1
                If blnADirty(i) Then Return True
            Next
            Return False
        End Function
        'Private Function GetOneValuesToOneField(ByVal strFieldName As String, ByVal strObjectValue As Object, ByVal blnDirty As Boolean, Optional ByVal strDataType As String = "") As Boolean
        '    If strDataType = "D" Then
        '        Dim strObjVal As String
        '        strObjVal = CommonFxn.DateCheck.GetNearestDate(strObjectValue)
        '        If Not IsDBNull(dtItemHdr.Rows(0).Item(strFieldName)) And strObjVal = "Null" Then
        '            dtItemHdr.Rows(0).Item(strFieldName) = DBNull.Value
        '            Return True
        '        ElseIf IsDBNull(dtItemHdr.Rows(0).Item(strFieldName)) And strObjVal <> "Null" Then
        '            dtItemHdr.Rows(0).Item(strFieldName) = strObjVal
        '            Return True
        '        ElseIf Not IsDBNull(dtItemHdr.Rows(0).Item(strFieldName)) And strObjVal <> "Null" Then
        '            If dtItemHdr.Rows(0).Item(strFieldName) <> strObjVal Then
        '                dtItemHdr.Rows(0).Item(strFieldName) = strObjVal
        '                Return True
        '            End If
        '        End If
        '    Else
        '        If dtItemHdr.Rows(0).Item(strFieldName) <> strObjectValue Then
        '            dtItemHdr.Rows(0).Item(strFieldName) = strObjectValue
        '            Return True
        '        End If
        '    End If
        '    Return blnDirty
        'End Function
#End Region

#Region " Get And Save Product Specification "
        Private Function SaveProductSpecs() As Boolean
            Dim i As Integer
            Dim strNewRowID As String

            strNewRowID = ""
            For i = 0 To dtProdSpecs.Rows.Count - 1
                strNewRowID = Trim(dtProdSpecs.Rows(i).Item("pRowID"))
                If strNewRowID = "" Then
                    If Trim(dtProdSpecs.Rows(i).Item("ProdSpecsValue")) <> "" Then       ' Insert
                        strNewRowID = CommonFxn.GenerateNewID("POItemHdrProdSpecs")
                        strQry = "INSERT INTO POItemHdrProdSpecs " & _
                            " (pRowID, LocID, POItemHdrID, ProdSpecsID, Descr, " & _
                            " recAddDt, recDt, recEnable, recDirty, recAddUser, recUser) " & _
                            " Values ('" & Trim(strNewRowID) & "', " & _
                            " '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & strpRowID & "', " & _
                            " '" & Trim(dtProdSpecs.Rows(i).Item("ProdSpecsID")) & "', " & _
                            " '" & Replace(Trim(dtProdSpecs.Rows(i).Item("ProdSpecsValue")), "'", "''") & "', " & _
                            " getdate(), getDate(), 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not insert the Item Product Specification!")
                            Return False
                        End If
                    End If
                ElseIf Val(dtProdSpecs.Rows(i).Item("recDirty")) > 0 Then
                    If Trim(dtProdSpecs.Rows(i).Item("ProdSpecsValue")) <> "" Then       ' Update
                        strQry = "UPDATE POItemHdrProdSpecs SET " & _
                            " Descr = '" & Replace(Trim(dtProdSpecs.Rows(i).Item("ProdSpecsValue")), "'", "''") & "', " & _
                            " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                            " WHERE pRowID = '" & dtProdSpecs.Rows(i).Item("pRowID") & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not Update the Item Product Specification!")
                            Return False
                        End If
                    Else                                                                ' Delete
                        strQry = " DELETE POItemHdrProdSpecs WHERE pRowID = '" & dtProdSpecs.Rows(i).Item("pRowID") & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not Delete the Item Product Specification!")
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

            blnDirty = (Trim(strpRowID) = "")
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

#Region " Get & Save Ship To break-up "
        Private Function SaveShipToBreakUp() As Boolean
            Dim intCount As Integer
            Dim strpNewProcRowID As String
            strpNewProcRowID = ""

            For intCount = 0 To dtShipToQty.Rows.Count - 1
                strQry = "Select pRowID From POItemHdrShipToDtl " & _
                   " Where POItemHdrID = '" & strpRowID & "' " & _
                   "   And ShipToID = '" & dtShipToQty.Rows(intCount).Item("ShipToID") & "' "

                DataSet = CommonFxn.GetData(strQry)

                If DataSet.Tables(0).Rows.Count < 1 Then
                    If dtShipToQty.Rows(intCount).Item("OrderQty") <> 0 Then
                        strpNewProcRowID = CommonFxn.GenerateNewID("POItemHdrShipToDtl")
                        strQry = "Insert into POItemHdrShipToDtl (pRowID, LocID, " & _
                            " POItemHdrID,ShipToID, OrderQty,recDirty, recEnable, recUser,ComponentType) " & _
                            " Values ( '" & strpNewProcRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & strpRowID & "', " & _
                            " '" & dtShipToQty.Rows(intCount).Item("ShipToID") & "', " & _
                            " " & dtShipToQty.Rows(intCount).Item("OrderQty") & ", " & _
                            " 1, 1, '" & CommonFxn.User.ID & "',0)"
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not Insert Ship To Break-up in Item Detail Table")
                            Return False
                        End If
                        dtShipToQty.Rows(intCount).Item("pRowID") = strpNewProcRowID
                    End If
                Else
                    If dtShipToQty.Rows(intCount).Item("OrderQty") <> 0 Then
                        strQry = "Update POItemHdrShipToDtl set " & _
                            " OrderQty  = " & dtShipToQty.Rows(intCount).Item("OrderQty") & ", " & _
                            " recEnable=1, recDirty=1, recDt=getDate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " Where pRowID = '" & DataSet.Tables(0).Rows(0).Item("pRowID") & "'"
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not Update Ship To Break-up in Item Detail Table")
                            Return False
                        End If
                    Else
                        strQry = "Delete POItemHdrShipToDtl " & _
                            " Where pRowID = '" & DataSet.Tables(0).Rows(0).Item("pRowID") & "'"
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not remove Ship To Break-up in Item Detail Table")
                            Return False
                        End If
                    End If

                End If
            Next
            Return True
        End Function
        Private Function GetShipToBreakUp() As Boolean
            Dim i As Integer
            Dim strTemp, arrRow(), arr() As String
            Dim dRow(), Ndr As DataRow

            strTemp = Trim(Request("hdSaveShipToWiseQty"))
            If Trim(strTemp) = "" Then Return False
            arrRow = Split(strTemp, "|~!")
            If IsNothing(arrRow) Then Return False

            For i = 0 To arrRow.Length - 1
                arr = Split(arrRow(i), "!~|")
                If arr.Length < 3 Then ReDim Preserve arr(2)

                dRow = dtShipToQty.Select("ShipToID = '" & Trim(arr(0)) & "'")
                If dRow.Length < 1 Then
                    Ndr = dtShipToQty.NewRow
                    Ndr.Item("ShipToID") = Trim(arr(0))
                    Ndr.Item("pRowID") = Trim(arr(1))
                    Ndr.Item("OrderQty") = Val(arr(2))
                    Ndr.Item("ShippedQty") = 0
                    Ndr.Item("recDirty") = 1
                    dtShipToQty.Rows.Add(Ndr)
                    GetShipToBreakUp = True
                Else
                    If dRow(0).Item("OrderQty") <> Val(arr(2)) Then
                        dRow(0).Item("OrderQty") = Val(arr(2))
                        dRow(0).Item("recDirty") = 1
                        GetShipToBreakUp = True
                    End If
                End If
            Next
        End Function

        Private Function SaveShipToBreakUp_ColorWiseStyle() As Boolean
            Dim intCount As Integer
            Dim strpNewProcRowID As String
            strpNewProcRowID = ""

            For intCount = 0 To dtShipToQty.Rows.Count - 1
                strQry = "Select pRowID From POItemHdrShipToDtl " & _
                   " Where POItemHdrID = '" & strpRowID & "' " & _
                   " And ColorID = '" & dtShipToQty.Rows(intCount).Item("ShipToID") & "' "

                DataSet = CommonFxn.GetData(strQry)

                If DataSet.Tables(0).Rows.Count < 1 Then
                    'If dtShipToQty.Rows(intCount).Item("OrderQty") <> 0 Then
                    strpNewProcRowID = CommonFxn.GenerateNewID("POItemHdrShipToDtl")
                    strQry = "Insert into POItemHdrShipToDtl (pRowID, LocID, " & _
                        " POItemHdrID,ColorID, OrderQty,recDirty, recEnable, recUser,ComponentType) " & _
                        " Values ( '" & strpNewProcRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & strpRowID & "', " & _
                        " '" & dtShipToQty.Rows(intCount).Item("ShipToID") & "', " & _
                        " " & dtShipToQty.Rows(intCount).Item("OrderQty") & ", " & _
                        " 1, 1, '" & CommonFxn.User.ID & "',1)"
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorCode2Msg("Could not Insert Color To Break-up in Item Detail Table")
                        Return False
                    End If
                    dtShipToQty.Rows(intCount).Item("pRowID") = strpNewProcRowID
                    'End If
                Else
                    'If dtShipToQty.Rows(intCount).Item("OrderQty") <> 0 Then
                    strQry = "Update POItemHdrShipToDtl set " & _
                        " OrderQty  = " & dtShipToQty.Rows(intCount).Item("OrderQty") & ", " & _
                        " recEnable=1, recDirty=1, recDt=getDate(), recUser='" & CommonFxn.User.ID & "' " & _
                        " Where pRowID = '" & DataSet.Tables(0).Rows(0).Item("pRowID") & "'"
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorCode2Msg("Could not Update Color To Break-up in Item Detail Table")
                        Return False
                    End If
                    'Else
                    '    strQry = "Delete POItemHdrShipToDtl " & _
                    '        " Where pRowID = '" & DataSet.Tables(0).Rows(0).Item("pRowID") & "'"
                    '    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    '            ErrorCode2Msg("Could not remove Color To Break-up in Item Detail Table")
                    '        Return False
                    '    End If
                    'End If

                End If
            Next
            Return True
        End Function
#End Region

#Region " Get & Save Ship To * Size break-up "
        Private Function SaveShipToSizeBreakUp() As Boolean
            Dim intCount As Integer
            Dim strpNewProcRowID As String
            strpNewProcRowID = ""

            For intCount = 0 To dtShipToSzQty.Rows.Count - 1
                strQry = "Select pRowID From POItemHdrShipToSizeDtl " & _
                   " Where POItemHdrID = '" & strpRowID & "' "
                'Color Wise Style Cutomization For GMAX by DK(24-JUL-15)
                If blnColorWiseStyle Then
                    strQry &= "And ColorID = '" & dtShipToSzQty.Rows(intCount).Item("ShipToID") & "' "
                Else
                    strQry &= "And ShipToID = '" & dtShipToSzQty.Rows(intCount).Item("ShipToID") & "' "
                End If
                strQry &= "        And SizeID = '" & dtShipToSzQty.Rows(intCount).Item("SizeID") & "' "

                DataSet = CommonFxn.GetData(strQry)

                If DataSet.Tables(0).Rows.Count < 1 Then
                    If dtShipToSzQty.Rows(intCount).Item("OrderQty") <> 0 Then
                        strpNewProcRowID = CommonFxn.GenerateNewID("POItemHdrShipToSizeDtl")
                        strQry = "Insert into POItemHdrShipToSizeDtl (pRowID, LocID, " & _
                            " POItemHdrID," & IIf(blnColorWiseStyle, "ColorID", "ShipToID") & ", SizeID, OrderQty, recDirty, recEnable, recUser,ComponentType) " & _
                            " Values ( '" & strpNewProcRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & strpRowID & "', " & _
                            " '" & dtShipToSzQty.Rows(intCount).Item("ShipToID") & "', " & _
                            " '" & dtShipToSzQty.Rows(intCount).Item("SizeID") & "', " & _
                            " " & dtShipToSzQty.Rows(intCount).Item("OrderQty") & ", " & _
                            " 1, 1, '" & CommonFxn.User.ID & "'," & IIf(blnColorWiseStyle, "1", "0") & ")"
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not Insert Ship To & Size Break-up in Item Detail Table")
                            Return False
                        End If
                        dtShipToSzQty.Rows(intCount).Item("pRowID") = strpNewProcRowID
                    End If
                Else
                    If dtShipToSzQty.Rows(intCount).Item("OrderQty") <> 0 Then
                        strQry = "Update POItemHdrShipToSizeDtl set " & _
                            " OrderQty  = " & dtShipToSzQty.Rows(intCount).Item("OrderQty") & ", " & _
                            " recEnable=1, recDirty=1, recDt=getDate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " Where pRowID = '" & DataSet.Tables(0).Rows(0).Item("pRowID") & "'"
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not Update Ship To & Size Break-up in Item Detail Table")
                            Return False
                        End If
                    Else
                        strQry = "Delete POItemHdrShipToSizeDtl " & _
                            " Where pRowID = '" & DataSet.Tables(0).Rows(0).Item("pRowID") & "'"
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not remove Ship To & Size Break-up in Item Detail Table")
                            Return False
                        End If
                    End If

                End If
            Next
            Return True
        End Function
        Private Function GetShipToSizeBreakUp() As Boolean
            Dim i As Integer
            Dim strTemp, arrRow(), arr() As String
            Dim dRow(), Ndr As DataRow

            strTemp = Trim(Request("hdSaveShipToSizeWiseQty"))
            If Trim(strTemp) = "" Then Return False
            arrRow = Split(strTemp, "|~!")
            If IsNothing(arrRow) Then Return False

            For i = 0 To arrRow.Length - 1
                arr = Split(arrRow(i), "!~|")
                If arr.Length < 3 Then ReDim Preserve arr(2)

                dRow = dtShipToSzQty.Select("ShipToID = '" & Trim(arr(0)) & "' And SizeID = '" & Trim(arr(1)) & "'")
                If dRow.Length < 1 Then
                    Ndr = dtShipToSzQty.NewRow
                    Ndr.Item("pRowID") = ""
                    Ndr.Item("ShipToID") = Trim(arr(0))
                    Ndr.Item("SizeID") = Trim(arr(1))
                    Ndr.Item("OrderQty") = Val(arr(2))
                    Ndr.Item("ShippedQty") = 0
                    Ndr.Item("recDirty") = 1
                    dtShipToSzQty.Rows.Add(Ndr)
                    GetShipToSizeBreakUp = True
                Else
                    If dRow(0).Item("OrderQty") <> Val(arr(2)) Then
                        dRow(0).Item("OrderQty") = Val(arr(2))
                        dRow(0).Item("recDirty") = 1
                        GetShipToSizeBreakUp = True
                    End If
                End If
            Next
        End Function

        Private Function SaveShipToSizeBreakUp_ColorWiseStyle() As Boolean
            Dim intCount As Integer
            Dim strpNewProcRowID As String
            strpNewProcRowID = ""

            For intCount = 0 To dtShipToSzQty.Rows.Count - 1
                strQry = "Select pRowID From POItemHdrShipToSizeDtl " & _
                   " Where POItemHdrID = '" & strpRowID & "' " & _
                   " And ColorID = '" & dtShipToSzQty.Rows(intCount).Item("ShipToID") & "'  " & _
                   " And SizeID = '" & dtShipToSzQty.Rows(intCount).Item("SizeID") & "' "

                DataSet = CommonFxn.GetData(strQry)

                If DataSet.Tables(0).Rows.Count < 1 Then
                    'If dtShipToSzQty.Rows(intCount).Item("OrderQty") <> 0 Then
                    strpNewProcRowID = CommonFxn.GenerateNewID("POItemHdrShipToSizeDtl")
                    strQry = "Insert into POItemHdrShipToSizeDtl (pRowID, LocID, " & _
                        " POItemHdrID,ColorID, SizeID, OrderQty, recDirty, recEnable, recUser,ComponentType) " & _
                        " Values ( '" & strpNewProcRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & strpRowID & "', " & _
                        " '" & dtShipToSzQty.Rows(intCount).Item("ShipToID") & "', " & _
                        " '" & dtShipToSzQty.Rows(intCount).Item("SizeID") & "', " & _
                        " " & dtShipToSzQty.Rows(intCount).Item("OrderQty") & ", " & _
                        " 1, 1, '" & CommonFxn.User.ID & "',1)"
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorCode2Msg("Could not Insert Color To & Size Break-up in Item Detail Table")
                        Return False
                    End If
                    dtShipToSzQty.Rows(intCount).Item("pRowID") = strpNewProcRowID
                    'End If
                Else
                    ' If dtShipToSzQty.Rows(intCount).Item("OrderQty") <> 0 Then
                    strQry = "Update POItemHdrShipToSizeDtl set " & _
                        " OrderQty  = " & dtShipToSzQty.Rows(intCount).Item("OrderQty") & ", " & _
                        " recEnable=1, recDirty=1, recDt=getDate(), recUser='" & CommonFxn.User.ID & "' " & _
                        " Where pRowID = '" & DataSet.Tables(0).Rows(0).Item("pRowID") & "'"
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorCode2Msg("Could not Update Color To & Size Break-up in Item Detail Table")
                        Return False
                    End If
                    'Else
                    '    strQry = "Delete POItemHdrShipToSizeDtl " & _
                    '        " Where pRowID = '" & DataSet.Tables(0).Rows(0).Item("pRowID") & "'"
                    '    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    '        ErrorCode2Msg("Could not remove Color To & Size Break-up in Item Detail Table")
                    '        Return False
                    '    End If
                    'End If

                End If
            Next
            Return True
        End Function
#End Region

#Region " Get & Save Size Matrix "
        Private Function SaveSetSizeMatrix() As Boolean
            Dim intCount As Integer
            Dim strpNewProcRowID As String
            strpNewProcRowID = ""
            If intPOWithBarcode <> 0 Then
                For intCount = 0 To dtItemSizes.Rows.Count - 1
                    strQry = "Select pRowID From POItemHdrSizeDtl " & _
                       " Where POItemHdrID = '" & strpRowID & "' " & _
                       "        And SizeID = '" & dtItemSizes.Rows(intCount).Item("SizeID") & "' "
                    DataSet = CommonFxn.GetData(strQry)

                    If DataSet.Tables(0).Rows.Count < 1 Then
                        Dim dbl1 As Double = IIf(IsDBNull(dtItemSizes.Rows(intCount).Item("DstFactor")), 0, dtItemSizes.Rows(intCount).Item("DstFactor"))
                        If dtItemSizes.Rows(intCount).Item("OrderQty") <> 0 Then
                            strpNewProcRowID = CommonFxn.GenerateNewID("POItemHdrSizeDtl")
                            strQry = "Insert into POItemHdrSizeDtl (pRowID, LocID, " & _
                                " POItemHdrID, SizeID, OrderQty, Price, PurPrice, EANNo,ItemCode,DstFactor,OriginalPrice," & _
                                " recDirty, recEnable, recUser) " & _
                                " Values ( '" & strpNewProcRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                                " '" & strpRowID & "', " & _
                                " '" & dtItemSizes.Rows(intCount).Item("SizeID") & "', " & _
                                " " & dtItemSizes.Rows(intCount).Item("OrderQty") & ", " & _
                                " " & IIf(dtItemSizes.Rows(intCount).Item("Price") > 0, dtItemSizes.Rows(intCount).Item("Price"), "null") & ", " & _
                                " " & IIf(dtItemSizes.Rows(intCount).Item("PurPrice") > 0, dtItemSizes.Rows(intCount).Item("PurPrice"), "null") & ", " & _
                                " '" & dtItemSizes.Rows(intCount).Item("EANNo") & "', " & _
                                  " '" & dtItemSizes.Rows(intCount).Item("ItemCode") & "', " & _
                                " " & IIf(dbl1 > 0, dbl1, "null") & ", " & _
                               " " & dtItemSizes.Rows(intCount).Item("OriginalPrice") & ", " & _
                                " 1, 1, '" & CommonFxn.User.ID & "')"
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                ErrorCode2Msg("Could not Insert Size Break-up in Item Detail Table")
                                Return False
                            End If
                            dtItemSizes.Rows(intCount).Item("pRowID") = strpNewProcRowID
                        End If
                    Else
                        Dim dbl1 As Double = IIf(IsDBNull(dtItemSizes.Rows(intCount).Item("DstFactor")), 0, dtItemSizes.Rows(intCount).Item("DstFactor"))
                        If dtItemSizes.Rows(intCount).Item("OrderQty") <> 0 Then
                            strQry = "Update POItemHdrSizeDtl set " & _
                                " OrderQty  = " & dtItemSizes.Rows(intCount).Item("OrderQty") & ", " & _
                                " Price = " & IIf(dtItemSizes.Rows(intCount).Item("Price") > 0, dtItemSizes.Rows(intCount).Item("Price"), "null") & ", " & _
                                " PurPrice = " & IIf(dtItemSizes.Rows(intCount).Item("PurPrice") > 0, dtItemSizes.Rows(intCount).Item("PurPrice"), "null") & ", " & _
                                 " EANNo  = '" & dtItemSizes.Rows(intCount).Item("EANNo") & "', " & _
                                  " ItemCode  = '" & dtItemSizes.Rows(intCount).Item("ItemCode") & "', " & _
                                " DstFactor = " & IIf(dbl1 > 0, dbl1, "null") & ", " & _
                                " OriginalPrice = " & dtItemSizes.Rows(intCount).Item("OriginalPrice") & ", " & _
                                " recEnable=1, recDirty=1, recDt=getDate(), recUser='" & CommonFxn.User.ID & "' " & _
                                " Where pRowID = '" & DataSet.Tables(0).Rows(0).Item("pRowID") & "'"
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                ErrorCode2Msg("Could not Update Size Break-up in Item Detail Table")
                                Return False
                            End If
                        Else
                            strQry = "Delete POItemHdrSizeDtl " & _
                                " Where pRowID = '" & DataSet.Tables(0).Rows(0).Item("pRowID") & "'"
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                ErrorCode2Msg("Could not remove Size Break-up in Item Detail Table")
                                Return False
                            End If
                        End If

                    End If
                Next

            Else


                For intCount = 0 To dtItemSizes.Rows.Count - 1
                    strQry = "Select pRowID From POItemHdrSizeDtl " & _
                       " Where POItemHdrID = '" & strpRowID & "' " & _
                       "        And SizeID = '" & dtItemSizes.Rows(intCount).Item("SizeID") & "' "
                    DataSet = CommonFxn.GetData(strQry)

                    If DataSet.Tables(0).Rows.Count < 1 Then
                        Dim dbl1 As Double = IIf(IsDBNull(dtItemSizes.Rows(intCount).Item("DstFactor")), 0, dtItemSizes.Rows(intCount).Item("DstFactor"))
                        If dtItemSizes.Rows(intCount).Item("OrderQty") <> 0 Then
                            strpNewProcRowID = CommonFxn.GenerateNewID("POItemHdrSizeDtl")
                            strQry = "Insert into POItemHdrSizeDtl (pRowID, LocID, " & _
                                " POItemHdrID, SizeID, OrderQty, Price, PurPrice, DstFactor,OriginalPrice," & _
                                " recDirty, recEnable, recUser) " & _
                                " Values ( '" & strpNewProcRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                                " '" & strpRowID & "', " & _
                                " '" & dtItemSizes.Rows(intCount).Item("SizeID") & "', " & _
                                " " & dtItemSizes.Rows(intCount).Item("OrderQty") & ", " & _
                                " " & IIf(dtItemSizes.Rows(intCount).Item("Price") > 0, dtItemSizes.Rows(intCount).Item("Price"), "null") & ", " & _
                                " " & IIf(dtItemSizes.Rows(intCount).Item("PurPrice") > 0, dtItemSizes.Rows(intCount).Item("PurPrice"), "null") & ", " & _
                                " " & IIf(dbl1 > 0, dbl1, "null") & ", " & _
                                " " & dtItemSizes.Rows(intCount).Item("OriginalPrice") & ", " & _
                                " 1, 1, '" & CommonFxn.User.ID & "')"
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                ErrorCode2Msg("Could not Insert Size Break-up in Item Detail Table")
                                Return False
                            End If
                            dtItemSizes.Rows(intCount).Item("pRowID") = strpNewProcRowID
                        End If
                    Else
                        Dim dbl1 As Double = IIf(IsDBNull(dtItemSizes.Rows(intCount).Item("DstFactor")), 0, dtItemSizes.Rows(intCount).Item("DstFactor"))
                        If dtItemSizes.Rows(intCount).Item("OrderQty") <> 0 Then
                            strQry = "Update POItemHdrSizeDtl set " & _
                                " OrderQty  = " & dtItemSizes.Rows(intCount).Item("OrderQty") & ", " & _
                                " Price = " & IIf(dtItemSizes.Rows(intCount).Item("Price") > 0, dtItemSizes.Rows(intCount).Item("Price"), "null") & ", " & _
                                " PurPrice = " & IIf(dtItemSizes.Rows(intCount).Item("PurPrice") > 0, dtItemSizes.Rows(intCount).Item("PurPrice"), "null") & ", " & _
                                " DstFactor = " & IIf(dbl1 > 0, dbl1, "null") & ", " & _
                                " OriginalPrice = " & dtItemSizes.Rows(intCount).Item("OriginalPrice") & ", " & _
                                " recEnable=1, recDirty=1, recDt=getDate(), recUser='" & CommonFxn.User.ID & "' " & _
                                " Where pRowID = '" & DataSet.Tables(0).Rows(0).Item("pRowID") & "'"
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                ErrorCode2Msg("Could not Update Size Break-up in Item Detail Table")
                                Return False
                            End If
                        Else
                            strQry = "Delete POItemHdrSizeDtl " & _
                                " Where pRowID = '" & DataSet.Tables(0).Rows(0).Item("pRowID") & "'"
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                ErrorCode2Msg("Could not remove Size Break-up in Item Detail Table")
                                Return False
                            End If
                        End If

                    End If
                Next

            End If
            
            Return True
        End Function
        Private Function GetSetSizeMatrix() As Boolean
            Dim i As Integer
            Dim strTemp, arrRow(), arr() As String
            Dim dblPrice, dblPurPrice, dblTQty, dblTValue, dblTPurValue, dblOriginalPrice As Double
            Dim dRow(), Ndr As DataRow

            strTemp = Trim(Request("hdSaveSizeWiseQty"))
            If Trim(strTemp) = "" Then Return False
            arrRow = Split(strTemp, "|~!")
            If IsNothing(arrRow) Then Return False
            
            dblTQty = 0 : dblTValue = 0 : dblTPurValue = 0 : dblOriginalPrice = 0
            For i = 0 To arrRow.Length - 1
                arr = Split(arrRow(i), "!~|")
                If arr.Length < 9 Then ReDim Preserve arr(8)

                dblPrice = Val(arr(2)) : dblPurPrice = Val(arr(3))
                If dblPrice = dtItemHdr.Rows(0).Item("Price") Then dblPrice = 0
                If dblPurPrice = dtItemHdr.Rows(0).Item("PurPrice") Then dblPurPrice = 0
                dblTQty += Val(arr(1))
                dblTValue += (Val(arr(1)) * IIf(dblPrice > 0, dblPrice, dtItemHdr.Rows(0).Item("Price")))
                dblTPurValue += (Val(arr(1)) * IIf(dblPurPrice > 0, dblPurPrice, dtItemHdr.Rows(0).Item("PurPrice")))

                dRow = dtItemSizes.Select("SizeID = '" & Trim(arr(0)) & "'")
                If dRow.Length < 1 Then
                    Ndr = dtItemSizes.NewRow
                    Ndr.Item("pRowID") = ""
                    Ndr.Item("SizeID") = Trim(arr(0))
                    Ndr.Item("OrderQty") = Val(arr(1))
                    Ndr.Item("Price") = dblPrice
                    Ndr.Item("PurPrice") = dblPurPrice
                    If blnGMaxModification OrElse bln_Divine_ItemDistribution Then
                        Ndr.Item("DstFactor") = Val(arr(4))
                    End If
                    If intPOWithBarcode <> 0 Then
                        Ndr.Item("EANNO") = arr(5)
                        Ndr.Item("ItemCode") = arr(6)
                    End If
                    Ndr.Item("OriginalPrice") = IIf(arr(7) = Nothing, dblPrice, arr(7))
                    Ndr.Item("recDirty") = 1
                    dtItemSizes.Rows.Add(Ndr)
                    GetSetSizeMatrix = True
                Else
                    If dRow(0).Item("OrderQty") <> Val(arr(1)) Or dRow(0).Item("Price") <> dblPrice Or dRow(0).Item("PurPrice") <> dblPurPrice Or blnGMaxModification OrElse bln_Divine_ItemDistribution Then
                        dRow(0).Item("OrderQty") = Val(arr(1))
                        dRow(0).Item("Price") = dblPrice
                        dRow(0).Item("PurPrice") = dblPurPrice
                        If blnGMaxModification OrElse bln_Divine_ItemDistribution Then
                            dRow(0).Item("DstFactor") = Val(arr(4))
                        End If
                        If intPOWithBarcode <> 0 Then
                            dRow(0).Item("EANNO") = arr(5)
                            dRow(0).Item("ItemCode") = arr(6)
                        End If
                        dRow(0).Item("recDirty") = 1
                        dRow(0).Item("OriginalPrice") = IIf(arr(7) = Nothing, dblPrice, arr(7))
                        GetSetSizeMatrix = True
                    Else
                        If intPOWithBarcode <> 0 Then
                            dRow(0).Item("EANNO") = arr(5)
                            dRow(0).Item("ItemCode") = arr(6)
                            dRow(0).Item("OriginalPrice") = arr(7)
                            GetSetSizeMatrix = True
                        End If
                    End If
                End If
            Next

            If dblTQty > 0 Then
                dtItemHdr.Rows(0).Item("AvgPrice") = dblTValue / dblTQty
                dtItemHdr.Rows(0).Item("AvgPurPrice") = dblTPurValue / dblTQty
            End If
        End Function
        Private Function GetSetSizeMatrixV1() As Boolean
            Dim i As Integer

            Dim arrSizeID(), arrSizeQty(), arrSizePrice(), arrSizePurPrice() As String
            Dim dblPrice, dblPurPrice, dblTQty, dblTValue As Double
            Dim dRow(), Ndr As DataRow

            arrSizeID = Request.Form.GetValues("hdSetSizeID")
            arrSizeQty = Request.Form.GetValues("txtSetSizeQty")
            arrSizePrice = Request.Form.GetValues("txtSetSizePrice")
            arrSizePurPrice = Request.Form.GetValues("txtSetSizePurPrice")
            If IsNothing(arrSizeQty) Then Return False
            If IsNothing(arrSizePurPrice) Then ReDim Preserve arrSizePurPrice(arrSizePrice.Length - 1)

            dblTQty = 0 : dblTValue = 0
            For i = 0 To arrSizeQty.Length - 1
                dblPrice = Val(arrSizePrice(i))
                If dblPrice = dtItemHdr.Rows(0).Item("Price") Then dblPrice = 0
                If i < arrSizePurPrice.Length Then dblPurPrice = Val(arrSizePurPrice(i))
                If dblPurPrice = dtItemHdr.Rows(0).Item("PurPrice") Then dblPurPrice = 0
                dblTQty += Val(arrSizeQty(i)) : dblTValue += (Val(arrSizeQty(i)) * IIf(dblPrice > 0, dblPrice, dtItemHdr.Rows(0).Item("Price")))

                dRow = dtItemSizes.Select("SizeID = '" & Trim(arrSizeID(i)) & "'")
                If dRow.Length < 1 Then
                    Ndr = dtItemSizes.NewRow
                    Ndr.Item("pRowID") = ""
                    Ndr.Item("SizeID") = Trim(arrSizeID(i))
                    Ndr.Item("OrderQty") = Val(arrSizeQty(i))
                    Ndr.Item("Price") = dblPrice
                    Ndr.Item("PurPrice") = dblPurPrice
                    Ndr.Item("recDirty") = 1
                    dtItemSizes.Rows.Add(Ndr)
                    GetSetSizeMatrixV1 = True
                Else
                    If dRow(0).Item("OrderQty") <> Val(arrSizeQty(i)) Or dRow(0).Item("Price") <> dblPrice Or dRow(0).Item("PurPrice") <> dblPurPrice Then
                        dRow(0).Item("OrderQty") = Val(arrSizeQty(i))
                        dRow(0).Item("Price") = dblPrice
                        dRow(0).Item("PurPrice") = dblPurPrice
                        dRow(0).Item("recDirty") = 1
                        GetSetSizeMatrixV1 = True
                    End If
                End If
            Next
            If dblTQty > 0 Then
                dtItemHdr.Rows(0).Item("AvgPrice") = dblTValue / dblTQty
            End If
        End Function
#End Region

#Region " Get & Save Item Matrix "
        Private Function SaveItemMatrix() As Boolean
            Dim intCount As Integer
            Dim strpNewProcRowID As String
            strpNewProcRowID = ""

            For intCount = 0 To dtItemDtl.Rows.Count - 1
                strQry = "Select pRowID From POItemDtl " & _
                   " Where POItemHdrID = '" & strpRowID & "' " & _
                   "        And pRowID = '" & dtItemDtl.Rows(intCount).Item("pRowID") & "' "
                DataSet = CommonFxn.GetData(strQry)

                If DataSet.Tables(0).Rows.Count < 1 Then
                    If dtItemDtl.Rows(intCount).Item("OrderQty") <> 0 Then
                        'Color Wise Style Cutomization For GMAX by DK(25-JUL-15)
                        If blnColorWiseStyle And blnMultiColor Then dtItemDtl.Rows(intCount).Item("ColorID") = ""
                        strpNewProcRowID = CommonFxn.GenerateNewID("POItemDTL")
                        strQry = "Insert into POItemDTL (pRowID, LocID, " & _
                            " POItemHdrID, ItemID, ColorID, QtySet, ItemPrice, OrderQty, " & _
                            " recDirty, recEnable, recUser) " & _
                            " Values ( '" & strpNewProcRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & strpRowID & "', " & _
                            " '" & dtItemDtl.Rows(intCount).Item("ItemID") & "', " & _
                            " " & IIf(Trim(dtItemDtl.Rows(intCount).Item("ColorID")) = "", "Null", "'" & dtItemDtl.Rows(intCount).Item("ColorID") & "'") & ", " & _
                            " " & dtItemDtl.Rows(intCount).Item("QtySet") & ", " & _
                            " " & dtItemDtl.Rows(intCount).Item("ItemPrice") & ", " & _
                            " " & dtItemDtl.Rows(intCount).Item("OrderQty") & ", " & _
                            " 1, 1, '" & CommonFxn.User.ID & "')"
                        If CommonFxn.ExecuteQuery(strQry, strpRowID & "|" & strpNewProcRowID, "OC Item Insertion", "POItemDTL") < 0 Then
                            ErrorCode2Msg("Could not Insert Item Break-up in Item Detail Table")
                            Return False
                        End If
                    End If
                    If Not SaveItemMatixSizes(dtItemDtl.Rows(intCount).Item("pRowID"), strpNewProcRowID) Then
                        ErrorCode2Msg("Could not Update Item Size Mapping")
                        Return False
                    End If
                Else
                    'Color Wise Style Cutomization For GMAX by DK(25-JUL-15)
                    If blnColorWiseStyle And blnMultiColor Then dtItemDtl.Rows(intCount).Item("ColorID") = ""
                    If dtItemDtl.Rows(intCount).Item("OrderQty") <> 0 Then
                        strQry = "Update POItemDTL set " & _
                            " ItemID = '" & dtItemDtl.Rows(intCount).Item("ItemID") & "', " & _
                            " ColorID = " & IIf(Trim(dtItemDtl.Rows(intCount).Item("ColorID")) = "", "Null", "'" & dtItemDtl.Rows(intCount).Item("ColorID") & "'") & ", " & _
                            " QtySet = " & dtItemDtl.Rows(intCount).Item("QtySet") & ", " & _
                            " ItemPrice = " & dtItemDtl.Rows(intCount).Item("ItemPrice") & ", " & _
                            " OrderQty  = " & dtItemDtl.Rows(intCount).Item("OrderQty") & ", " & _
                            " recEnable=1, recDirty=1, " & _
                            " recUser='" & CommonFxn.User.ID & "', " & _
                            " recDt = getDate() " & _
                            " Where pRowID = '" & DataSet.Tables(0).Rows(0).Item("pRowID") & "'"
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not Update Item Break-up in Item Detail Table")
                            Return False
                        End If

                        strQry = " Delete POItemDtlSizeDtl Where POItemDtlID = '" & DataSet.Tables(0).Rows(0).Item("pRowID") & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not Update Item Size Mapping")
                            Return False
                        End If

                        If Not SaveItemMatixSizes(dtItemDtl.Rows(intCount).Item("pRowID"), DataSet.Tables(0).Rows(0).Item("pRowID")) Then
                            ErrorCode2Msg("Could not Update Item Size Mapping")
                            Return False
                        End If

                    Else
                        If Not POFxn.RemoveItem(DataSet.Tables(0).Rows(0).Item("pRowID")) Then
                            ErrorCode2Msg("Could not remove Item Break-up in Item Detail Table")
                            Return False
                        End If
                    End If

                End If
            Next
            Return True
        End Function
        Private Function SaveItemMatixSizes(ByVal strItemMatrixRowID As String, ByVal strNewItemMatrixRowID As String) As Boolean
            Dim intColLoop As Integer
            Dim Qry, strNewSzRowID, strOldSzRowID, strItemSizeID As String
            Dim drSize() As DataRow

            If Trim(strItemMatrixRowID) = "" Then Return True
            For intColLoop = 0 To dtSetSizes.Rows.Count - 1
                drSize = dtItemSizeMatrix.Select("POItemDtlID = '" & Trim(strItemMatrixRowID) & "' " & _
                    " And SetSizeID = '" & Trim(dtSetSizes.Rows(intColLoop).Item("SizeID")) & "'")
                If drSize.Length > 0 Then
                    strItemSizeID = drSize(0).Item("ItemSizeID")
                Else
                    strItemSizeID = ""
                End If

                Qry = "Select pRowID From POItemDtlSizeDtl " & _
                    " Where POItemHdrID = '" & Trim(strpRowID) & "' " & _
                    "       And POItemDtlID = '" & Trim(strNewItemMatrixRowID) & "' " & _
                    "       And SetSizeID " & IIf(Trim(dtSetSizes.Rows(intColLoop).Item("SizeID")) = "", "is null", " = '" & Trim(dtSetSizes.Rows(intColLoop).Item("SizeID")) & "'") & " "
                DataSet = CommonFxn.GetData(Qry)

                If DataSet.Tables(0).Rows.Count < 1 Then
                    If Trim(strItemSizeID) <> "" Then
                        strNewSzRowID = CommonFxn.GenerateNewID("POItemDtlSizeDtl")
                        Qry = " Insert into POItemDtlSizeDtl (pRowID, LocID, " & _
                            " POItemHdrID, POItemDtlID, SetSizeID, ItemSizeID, recDirty, recEnable, recUser) " & _
                            " Values ('" & strNewSzRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & strpRowID & "', '" & Trim(strNewItemMatrixRowID) & "', " & _
                            " " & IIf(Trim(dtSetSizes.Rows(intColLoop).Item("SizeID")) = "", "Null", "'" & Trim(dtSetSizes.Rows(intColLoop).Item("SizeID")) & "'") & ", " & _
                            " '" & Trim(strItemSizeID) & "', " & _
                            " 1, 1, '" & CommonFxn.User.ID & "')"
                        If CommonFxn.ExecuteQuery(Qry) < 0 Then Return False
                    End If
                Else
                    strOldSzRowID = DataSet.Tables(0).Rows(0).Item(0)
                    If Trim(strItemSizeID) <> "" Then
                        Qry = " Update POItemDtlSizeDtl set ItemSizeID = '" & Trim(strItemSizeID) & "', " & _
                            " recDirty=1, recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " Where pRowID = '" & strOldSzRowID & "' "
                        If CommonFxn.ExecuteQuery(Qry) < 0 Then Return False
                    Else
                        Qry = " Delete POItemDtlSizeDtl Where pRowID = '" & strOldSzRowID & "' "
                        If CommonFxn.ExecuteQuery(Qry) < 0 Then Return False
                    End If
                End If
            Next
            Return True
        End Function
        Private Function GetItemMatrix() As Boolean
            Dim i As Integer
            Dim strTemp, arrItemBreakup(), arrTemp() As String
            Dim dRow(), Ndr As DataRow

            Dim strItemSetDescr, strItemSetID, strItemID, strColorID As String, dblSetPieces As Double

            strTemp = Trim(Request("hdSaveItemDtl"))
            If Trim(strTemp) = "" Then Return True
            arrItemBreakup = Split(strTemp, "|~!")
            If IsNothing(arrItemBreakup) Then Return True

            strItemSetDescr = "" : strItemSetID = "" : strItemID = "" : strColorID = "" : dblSetPieces = 0
            For i = 0 To arrItemBreakup.Length - 1
                arrTemp = Split(arrItemBreakup(i), "!~|")
                If arrTemp.Length < 10 Then ReDim Preserve arrTemp(9)

                If Val(arrTemp(4)) > 0 Then
                    dblSetPieces += Val(arrTemp(4))
                    strItemID = Trim(arrTemp(1)) : strColorID = Trim(arrTemp(7))
                    strItemSetDescr &= IIf(Trim(strItemSetDescr) <> "", " + ", "") _
                            & Format(Val(arrTemp(4)), "0") & " " & Trim(arrTemp(2)) _
                            & IIf(Trim(arrTemp(7)) = "", "", " (" & Trim(arrTemp(6)) & ")")
                    strItemSetID &= IIf(Trim(strItemSetID) <> "", "|", "") _
                        & Trim(arrTemp(1)) & "~" & Trim(arrTemp(7)) & "~" & Format(Val(arrTemp(4)), "0")
                End If

                'dRow = dtItemDtl.Select("ItemID = '" & arrTemp(2) & "' And ColorID = '" & arrTemp(7) & "'")
                dRow = dtItemDtl.Select("pRowID = '" & arrTemp(0) & "'")
                If dRow.Length < 1 Then
                    Ndr = dtItemDtl.NewRow
                    Ndr.Item("pRowID") = ""
                    Ndr.Item("ItemID") = Trim(arrTemp(1))
                    Ndr.Item("ItemNo") = Trim(arrTemp(2))
                    Ndr.Item("ItemDescr") = Trim(arrTemp(3))
                    Ndr.Item("ItemImageName") = ""
                    Ndr.Item("ItemPrice") = Val(arrTemp(9))
                    Ndr.Item("QtySet") = Val(arrTemp(4))
                    Ndr.Item("OrderQty") = Val(arrTemp(4)) * dtItemHdr.Rows(0).Item("Qty")
                    Ndr.Item("ColorDescr") = Trim(arrTemp(6))
                    Ndr.Item("ColorID") = Trim(arrTemp(7))
                    Ndr.Item("IsColor") = Val(arrTemp(8))
                    Ndr.Item("DefaultSizeID") = Val(arrTemp(8))

                    Ndr.Item("TnAID") = ""
                    Ndr.Item("POTnAMessage") = ""
                    Ndr.Item("IsSize") = 0
                    Ndr.Item("QCQty") = 0
                    Ndr.Item("recDirty") = 1
                    dtItemDtl.Rows.Add(Ndr)
                    GetItemMatrix = True
                Else
                    If dRow(0).Item("ItemPrice") <> Val(arrTemp(9)) _
                            Or dRow(0).Item("QtySet") <> Val(arrTemp(4)) _
                            Or dRow(0).Item("OrderQty") <> Val(arrTemp(4)) * dtItemHdr.Rows(0).Item("Qty") _
                            Or dRow(0).Item("ColorDescr") <> Trim(arrTemp(6)) _
                            Or dRow(0).Item("ColorID") <> Trim(arrTemp(7)) Then

                        dRow(0).Item("ItemPrice") = Val(arrTemp(9))
                        dRow(0).Item("QtySet") = Val(arrTemp(4))
                        dRow(0).Item("OrderQty") = Val(arrTemp(4)) * dtItemHdr.Rows(0).Item("Qty")
                        dRow(0).Item("ColorDescr") = Trim(arrTemp(6))
                        dRow(0).Item("ColorID") = Trim(arrTemp(7))
                        dRow(0).Item("recDirty") = 1
                        GetItemMatrix = True
                    End If
                End If
                If GetItemMatixSizes(Trim(arrTemp(0)), i) Then GetItemMatrix = True
            Next
            If dtItemHdr.Rows(0).Item("IsSet") > 0 Then     ' Set Item
                ' DO Nothing
            ElseIf dblSetPieces > 1 Then                    ' Packed together
                dtItemHdr.Rows(0).Item("ItemSet") = "Set of " & strItemSetDescr
                dtItemHdr.Rows(0).Item("ItemSetIDs") = strItemSetID
                dtItemHdr.Rows(0).Item("ItemID") = ""
                dtItemHdr.Rows(0).Item("ColorID") = ""
                blnHdrDirty = True
            Else                                            ' Individual Item
                dtItemHdr.Rows(0).Item("ItemSet") = strItemSetDescr
                dtItemHdr.Rows(0).Item("ItemSetIDs") = strItemSetID
                dtItemHdr.Rows(0).Item("ItemID") = strItemID
                dtItemHdr.Rows(0).Item("ColorID") = strColorID
            End If
        End Function
        Private Function GetItemMatixSizes(ByVal strItemMatrixRowID As String, ByVal intRow As Integer) As Boolean
            Dim intColLoop As Integer
            Dim strItemSizeID As String
            Dim drSz(), NdrSz As DataRow

            If Trim(strItemMatrixRowID) = "" Then Return False
            For intColLoop = 0 To dtSetSizes.Rows.Count - 1
                strItemSizeID = Trim(Request("hdItemSizeID_" & intColLoop + 1 & "_" & intRow))  ' Added 1 in intColLoop for managing columns for Devine Sourcing On 30-Apr-2015 By Amit Tiwari
                drSz = dtItemSizeMatrix.Select("POItemDtlID = '" & Trim(strItemMatrixRowID) & "' " & _
                    " And SetSizeID = '" & Trim(dtSetSizes.Rows(intColLoop).Item("SizeID")) & "'")

                If drSz.Length < 1 Then
                    NdrSz = dtItemSizeMatrix.NewRow()
                    NdrSz("POItemDtlID") = Trim(strItemMatrixRowID)
                    NdrSz("SetSizeID") = Trim(dtSetSizes.Rows(intColLoop).Item("SizeID"))
                    NdrSz("ItemSizeID") = strItemSizeID
                    dtItemSizeMatrix.Rows.Add(NdrSz)
                    GetItemMatixSizes = True
                Else
                    drSz(0).Item("ItemSizeID") = strItemSizeID
                    GetItemMatixSizes = True
                End If
            Next
        End Function
#End Region

        Public Sub ValidatePOItemDetails()
            Dim strMsg As String

            ' ----- Load Commission Value from Department wise Commission Setting -------------------
            If blnCommissionSetting AndAlso Trim(strpRowID) = "" AndAlso blnCommission Then
                Response.Write("if(getNumeric(GetValueByID('txtCommissionCustomerPage')) < 1){" & vbNewLine)
                Response.Write("    GetCommPage('01');" & vbNewLine)
                Response.Write("}" & vbNewLine)
            End If
            '' --------------------------------------------------------------------------------------

            '' ----- Check Order Qty ---------------------------------------------------------------- 
            Response.Write("if(getNumeric(document.Form1.txtOrderQty.value) " & IIf(dtItemHdr.Rows(0).Item("QCQty") > 0, "<" & dtItemHdr.Rows(0).Item("QCQty"), "<=0") & ") {" & vbNewLine)
            Response.Write("alert('" & IIf(dtItemHdr.Rows(0).Item("QCQty") > 0, Format(dtItemHdr.Rows(0).Item("QCQty"), "##,##0.##") & " unit(s) has already being inspected / released\n\nCannot reduce the quantity lesser than that", "Set/Item Qty cannot be ZERO") & "');" & vbNewLine)
            Response.Write("return false;" & vbNewLine)
            Response.Write("}" & vbNewLine)
            '' --------------------------------------------------------------------------------------

            '' ----- Check if Confirmed Delivery Date is later than the PO Receipt Date ------------- 
            If IsDBNull(dtItemHdr.Rows(0).Item("ExtendedDt")) Then
                Response.Write("if(compareDateV5(document.Form1.txtReciptDate.value, document.Form1.txtConfirmDelDt.value, 0) >= 0) {" & vbNewLine)
                Response.Write("alert('" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) _
                    & " cannot be earlier than the PO Receipt Date');" & vbNewLine)
                Response.Write("document.Form1.txtConfirmDelDt.focus();" & vbNewLine)
                Response.Write("return false;" & vbNewLine)
                Response.Write("}" & vbNewLine)
            End If
            '' --------------------------------------------------------------------------------------

            '' ----- Validate Ex factory should be ealier than Latest Delivery Date -----------------
            If IsDBNull(dtItemHdr.Rows(0).Item("ExtendedDt")) Then
                Response.Write("if(compareDateV5(document.Form1.txtExFactoryDt.value, document.Form1.txtConfirmDelDt.value, 0) > 0) {" & vbNewLine)
                Response.Write("alert('" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & " cannot be later than " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & "');" & vbNewLine)
            Else
                Response.Write("if(compareDateV5(document.Form1.txtExFactoryDt.value, '" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("ExtendedDt")) & "', 0) > 0) {" & vbNewLine)
                Response.Write("alert('" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & " cannot be later than he Extended Date');" & vbNewLine)
            End If
            Response.Write("document.Form1.txtExFactoryDt.focus();" & vbNewLine)
            Response.Write("return false;" & vbNewLine)
            Response.Write("}" & vbNewLine)
            '' --------------------------------------------------------------------------------------

            '' ----- Check If Confirmed Delivery Date is less than Any TnA's End Date ---------------
            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~53")) < 2 _
                    And Not IsDBNull(dtItemHdr.Rows(0).Item("MinConfirmDelDt")) And IsDBNull(dtItemHdr.Rows(0).Item("ExtendedDt")) Then
                Response.Write("if(compareDateV5('" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("MinConfirmDelDt")) & "', document.Form1.txtConfirmDelDt.value, 0) > 0) {" & vbNewLine)
                Response.Write("alert('" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) _
                    & "  cannot be earlier than the delivery target of " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("MinConfirmDelDt")) & "');" & vbNewLine)
                Response.Write("document.Form1.txtConfirmDelDt.focus();" & vbNewLine)
                Response.Write("return false;" & vbNewLine)
                Response.Write("}" & vbNewLine)
            ElseIf Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~53")) = 2 _
                    And Not IsDBNull(dtItemHdr.Rows(0).Item("MinConfirmDelDt")) Then
                Response.Write("if(document.Form1.txtETD != null && !IsBlank(document.Form1.txtETD.value) && compareDateV5('" & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("MinConfirmDelDt")) & "', document.Form1.txtETD.value, 0) > 0) {" & vbNewLine)
                Response.Write("alert('" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "~25")) _
                    & "  cannot be earlier than the delivery target of " & CommonFxn.DateCheck.DateToString(dtItemHdr.Rows(0).Item("MinConfirmDelDt")) & "');" & vbNewLine)
                Response.Write("document.Form1.txtETD.focus();" & vbNewLine)
                Response.Write("return false;" & vbNewLine)
                Response.Write("}" & vbNewLine)
            End If
            '' --------------------------------------------------------------------------------------

            '' ----- Check Item Repeat versus PO Repeat ---------------------------------------------
            '' Response.Write("var sItemRepeat = " & dtItemHdr.Rows(0).Item("ItemRepeat") & ";" & vbNewLine)
            Dim LastPO_OrderType As Int32
            LastPO_OrderType = GetLastPO_OrderType()

            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypeID) < 50, "21", "31") & "~41")) = 0 _
                    And ((dtItemHdr.Rows(0).Item("ItemRepeat") > 0 And dtHdr.Rows(0).Item("OrderType") = 0) _
                            Or (dtItemHdr.Rows(0).Item("ItemRepeat") = 0 And dtHdr.Rows(0).Item("OrderType") = 1) _
                            Or (LastPO_OrderType = 2 And dtHdr.Rows(0).Item("OrderType") = 1)) Then
                strMsg = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "32")) _
                    & " is a " & IIf(dtItemHdr.Rows(0).Item("ItemRepeat") > 0, "REPEAT", "NEW") & ", " _
                    & "whereas the PO is marked as " & IIf(dtHdr.Rows(0).Item("OrderType") = 0, "INITIAL", "REPEAT") & " PO.\n\n" _
                    & IIf(LastPO_OrderType = 2, "and last PO was marked as Promotional PO\n\n", "") & "" _
                    & "Click 'OK' to update the PO Type to '" & IIf(dtItemHdr.Rows(0).Item("ItemRepeat") > 0, "REPEAT", "INITIAL") & "'.\n" _
                    & "Click 'CANCEL' to continue saving retaining the PO Type."
                Response.Write("if(confirm(" & Chr(34) & strMsg & Chr(34) & ") ) " & vbNewLine)
                Response.Write("document.Form1.hdPOOrderType.value = '" & IIf(dtItemHdr.Rows(0).Item("ItemRepeat") > 0, "R", "I") & "';" & vbNewLine)
            End If
            '' --------------------------------------------------------------------------------------

            '' ----- Check if Commission applicable -------------------------------------------------
            If blnCommission Then
                Dim intCmm As Integer
                intCmm = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~92"))
                If intCmm > 0 Then
                    If intCmm = 1 OrElse intCmm = 3 Then
                        Response.Write("if(getNumeric(document.Form1.txtCommissionCustomerPage.value) < 1) {" & vbNewLine)
                        Response.Write("alert('Please enter customer commission value.');" & vbNewLine)
                        Response.Write("document.Form1.txtCommissionCustomerPage.focus();" & vbNewLine)
                        Response.Write("return false;" & vbNewLine)
                        Response.Write("}" & vbNewLine)
                    End If
                    If intCmm = 2 OrElse intCmm = 3 Then
                        Response.Write("if(getNumeric(document.Form1.txtCommissionVendorPage.value) < 1) {" & vbNewLine)
                        Response.Write("alert('Please enter vendor commission value.');" & vbNewLine)
                        Response.Write("document.Form1.txtCommissionVendorPage.focus();" & vbNewLine)
                        Response.Write("return false;" & vbNewLine)
                        Response.Write("}" & vbNewLine)
                    End If

                End If
            End If
            '' --------------------------------------------------------------------------------------
        End Sub
#End Region

#Region "Validate Qr Availblity " '' Function Added bY Niraj 25-Aprl-2015 Client Source One for Check QA Availiblity
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function ValidateQr(ByVal strQAID As String, ByVal strBuyerpoDate As String, ByVal strDelDate As String, ByVal sDtype As String, ByVal strPOtype As String) As String
            CommonFxn = Session("CommonFxn")
            Dim strError As String
            Dim IsQAalert As Boolean

            IsQAalert = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~21")) > 0

            If IsQAalert Then '' Check Rules & Policy Feature applicable or not

                Dim sDcaption = ""
                Dim strCaptionConfigPre = "76~" & IIf(Val(strPOtype) < 50, "21", "31") & "~"

                If sDtype = "D" Then
                    sDcaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPre & "21"))
                Else
                    sDcaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPre & "22"))
                End If

                Dim dsItem As DataSet
                strQry = " select ph.pRowID As pRowID, ph.BuyerPONO As BuyerPONO, ph.BuyerPOdt As BuyerPOdt, ph.ReciptDate As ReciptDate, pih.DeliveryDt As DeliveryDt, " & _
                         " pih.ConfirmDelDt As ConfirmDelDt from pohdr ph Inner Join POItemHdr pih on ph.pRowID = pih.poID " & _
                         " where ph.Qrid='" & strQAID & "' and ph.ReciptDate >= '" & strBuyerpoDate & "' and Isnull(pih.DeliveryDt,pih.ConfirmDelDt) <= '" & strDelDate & "' "
                dsItem = CommonFxn.GetData(strQry)

                If dsItem.Tables(0).Rows.Count > 0 Then
                    strError = "Selected Q R have " & dsItem.Tables(0).Rows.Count & " Work Between Receipt Date and " & sDcaption & ""
                    Return strError
                Else
                    Return ""
                End If

            Else

                Return ""

            End If
        End Function
#End Region

#Region "Refresh MRP"
        Protected Sub btnRefresh_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnRefresh.ServerClick
            blnRefresh = True
        End Sub
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.POItemEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            Page.ClientScript.RegisterClientScriptInclude("DateFunctions_JS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/DateFunctions.js")
            Page.ClientScript.RegisterClientScriptInclude("CalculateCBMJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/CalculateCBM.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('POITEMENTRY', POItemEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ----------------------------------------------------------------------

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            '--------- Tab View Related Functions ----------------------------------            
            sbScript.Append("var isTabView = " & IIf(IsTabView = 1, "true", "false") & ";" & vbNewLine)

            sbScript.Append("SaveClassicViewSetting('exHdrPOItemQuantities|exHdrPOItemDates');" & vbNewLine)

            sbScript.Append(" HideAllTabs(); " & vbNewLine)
            If IsTabView Then sbScript.Append(" ResetTabs(GetValueByID('hdSelectedTab'));" & vbNewLine)
            '-----------------------------------------------------------------------

            '' ---- Item Matrix -----------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("POItemEntry_ItemMatrixHTC_JS", "POItemEntry_ItemMatrix.js")
            sbScript.Append(BuildClientSideScript_POItemEntry_ItemMatrix())
            '' ----------------------------------------------------------------------

            '' ---- Product Specification -------------------------------------------
            sbScript.Append(BuildClientSideScript_ProductSpecification())
            '' ----------------------------------------------------------------------

            '' ---- Critical --------------------------------------------------------
            sbScript.Append(BuildClientSideScript_Critical())
            '' ----------------------------------------------------------------------

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------

            ' ---- Call Submit ------------------------------------------------------
            sbScript.Append("function CallSubmit() {" & vbNewLine)
            sbScript.Append("  var btn = document.getElementById('btnSubmit');" & vbNewLine)
            sbScript.Append("   if(btn != null) btn.click();" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' -----------------------------------------------------------------------
            ' ---- On Page Load -----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If blnRefresh Then
                sbScript.Append("var oObj, oForm = GetParentObjectByID('Form1');" & vbNewLine)
                sbScript.Append("if(oForm != null) {" & vbNewLine)
                If Trim(strhdPOOrderType) <> "" Then
                    sbScript.Append("   oObj = GetParentObjectByID('cboOrderType');" & vbNewLine)
                    sbScript.Append("   if(oObj != null) oObj.value = " & IIf(Trim(strhdPOOrderType) = "R", "1", "0") & ";" & vbNewLine)
                End If
                If CommonFxn.GetValidationValue(113) > 0 Then 'For Something Else travel Style remark from syle to PO by rajeev 0n 11-Jun-2018
                    If (Not DsRemark Is Nothing AndAlso DsRemark.Tables.Count > 0 AndAlso DsRemark.Tables(0).Rows.Count > 0) Then
                        sbScript.Append("   var txt = GetParentObjectByID('txtPORemarks');" & vbNewLine)
                        sbScript.Append("   txt.value +=(!IsBlank(txt.value)?'\n':'') + '" & DsRemark.Tables(0).Rows(0)(0) & "'; ")
                    End If
                End If
                sbScript.Append("   oObj = GetParentObjectByID('btnSubmit');" & vbNewLine)
                sbScript.Append("   if(oObj != null) oObj.click();" & vbNewLine)
                sbScript.Append("}" & vbNewLine)
            End If
            If intCloseMe = 1 Then sbScript.Append("CloseME();" & vbNewLine)
            If Not Page.IsPostBack Then
                sbScript.Append("   jsSetWindowPosition(900, screen.availHeight - 20, true);" & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            sbScript.Append("SetValueByID('CboCAmtType', 'cboidx', GetValueByID('hdCboCAmtType'))" & vbNewLine) '' //For set Customer Amount type in hidden field added by Niraj 22-Aprl-2015 onPageLoad
            sbScript.Append("SetValueByID('CboVAmtType', 'cboidx', GetValueByID('hdCboVAmtType'))" & vbNewLine) '' //For set Vendor Amount type in hidden field added by Niraj 22-Aprl-2015 onPageLoad
            sbScript.Append("SetValueByID('cboAgentCommType', 'cboidx', GetValueByID('hdAgentCommType'))" & vbNewLine)
            sbScript.Append("SetValueByID('CboDesignCharge', 'cboidx', GetValueByID('hdDesignCharge'))" & vbNewLine) '' 
            sbScript.Append("SetValueByID('CboDesignChargeVen', 'cboidx', GetValueByID('hdDesignChargeVen'))" & vbNewLine) ''
            sbScript.Append("SetValueByID('CboBillToDc', 'cboidx', GetValueByID('hdCboBillToDc'))" & vbNewLine) ''
            sbScript.Append("SetValueByID('CboMiscellaneous', 'cboidx', GetValueByID('hdCboMiscellaneous'))" & vbNewLine) ''

            If Trim(dtItemHdr.Rows(0).Item("ItemDistribution")) <> "" Then sbScript.Append("SetValueByID('CboPercentForItem', 'cboidx','" + dtItemHdr.Rows(0).Item("ItemDistribution").ToString() + "')" & vbNewLine) '' 
            sbScript.Append("SetValueByID('txtItemPercForItem', '','" + IIf(DBNull.Value.Equals(dtItemHdr.Rows(0).Item("ItemDistributionValue")), "100", Math.Round(dtItemHdr.Rows(0).Item("ItemDistributionValue"), 0).ToString()) + "')" & vbNewLine) '' 

            sbScript.Append("SetValueByID('txtQuality', '','" + dtItemHdr.Rows(0).Item("ItemQuality").ToString() + "')" & vbNewLine) '' 
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

            'Handle any special character for Customer Item Descr field
            ScriptManager.RegisterOnSubmitStatement(Me, Me.GetType(), "SubmitScript", "SetValueByID('txtCustomerDescr','',escape(GetValueByID('txtCustomerDescr')));")
        End Sub

#End Region


#Region "Set Multiple Agent Commission With Item"
        Private Sub FillAgentCommissionDetails()
            Dim Qrys As String
            Dim Drow As DataRow
            Dim strSaleCommissionTypeid As String = ""
            Qrys = "EXEC CheckItem_MultipleAgentCommissionEntry @PORowID = '" & Trim(strHdrID) & "' ,@itemRowID='" & Trim(strpRowID) & "' "
            DataSet = CommonFxn.GetData(Qrys)
            AgentDetails = DataSet.Tables(0)
            If AgentDetails.Rows.Count > 0 Then
                strSaleCommissionTypeid = AgentDetails.Rows(0)("SubID").ToString()
            End If
            LoadAgentCommissionType()
            LoadAgent()

            BindSaleCommissionType(strSaleCommissionTypeid)
            BindAgentCommissionDetails(AgentDetails)

        End Sub
        Public Sub LoadAgent()
            Dim strQry As String
            If strCustID <> "" Then
                strQry = "Select aa.AllianceID as pRowID, al.DisplayName As Name, al.Roles,1 As IsSelected From AssoAlliances aa  Inner Join AssoHeader al on al.pRowID = aa.AllianceID  Where aa.AssoID = '" & strCustID & "'  Order by Name"
            Else
                strQry = "Select aa.AllianceID as pRowID, al.DisplayName As Name, al.Roles,1 As IsSelected From AssoAlliances aa  Inner Join AssoHeader al on al.pRowID = aa.AllianceID  Where aa.AssoID = '" & Trim(dtHdr.Rows(0).Item("CustomerID")) & "'  Order by Name"
            End If

            DataSetAgent = CommonFxn.GetData(strQry)
        End Sub
        Public Sub LoadAgentCommissionType()
            Dim strQry As String
            strQry = "Select SubID, SubDescr FROM Sysdata22 where GENID=103 Order By SubId"
            DatasetSaleCommissionType = CommonFxn.GetData(strQry)
        End Sub
        Public Sub BindSaleCommissionType(strSaleCommissionTypeid As String)
            Dim strQry As String
            Dim SalesCommissionwithOneRep As New DataSet
            strQry = "Select SubID, SubDescr FROM Sysdata22 where GENID=103 Order By SubId"
            SalesCommissionwithOneRep = CommonFxn.GetData(strQry)

            cboSaleCommissionType.DataSource = SalesCommissionwithOneRep
            cboSaleCommissionType.DataTextField = "SubDescr"
            cboSaleCommissionType.DataValueField = "SubID"

            cboSaleCommissionType.DataBind()
            If strSaleCommissionTypeid <> "" Then
                cboSaleCommissionType.SelectedValue = strSaleCommissionTypeid
            End If

        End Sub
        Protected Sub BindAgentCommissionDetails(AgentDetails As DataTable)
            gvDetails.DataSource = AgentDetails
            ViewState("Curtbl") = AgentDetails
            gvDetails.DataBind()

        End Sub
        Protected Sub OnRowDataBound(ByVal sender As Object, ByVal e As GridViewRowEventArgs)
            If (e.Row.RowType = DataControlRowType.DataRow) Then
                Dim Index As Integer = e.Row.RowIndex
                'Find the DropDownList in the Row
                Dim strQry As String
                Dim ddlAgency As DropDownList = CType(e.Row.FindControl("ddlAgency"), DropDownList)
                'strQry = "Select pRowID,Name from AssoHeaderEx where AssociateTypeID='21'"
                'DataSetAgent = CommonFxn.GetData(strQry)
                ddlAgency.DataSource = DataSetAgent
                ddlAgency.DataTextField = "Name"
                ddlAgency.DataValueField = "pRowID"
                ddlAgency.DataBind()
                'ddlAgency.Items.Insert(0, New ListItem("Please select Agent/Buyer"))
                ''strQry = "Select SubID, SubDescr FROM Sysdata22 where GENID=103 Order By SubId"
                ''DatasetProwIdDet = CommonFxn.GetData(strQry)
                Dim txtCommission As TextBox = CType(e.Row.FindControl("txtCommission"), TextBox)
                Dim ddlSaleCommissiontype As DropDownList = CType(e.Row.FindControl("ddlSaleCommissiontype"), DropDownList)


                ddlSaleCommissiontype.DataSource = DatasetSaleCommissionType
                ddlSaleCommissiontype.DataTextField = "SubDescr"
                ddlSaleCommissiontype.DataValueField = "SubID"
                ddlSaleCommissiontype.DataBind()

                ddlSaleCommissiontype.Items.Insert(0, New ListItem("Please select Sale Commission"))
                'Add Default Item in the DropDownList

                If AgentDetails IsNot Nothing Then
                    If AgentDetails.Rows.Count > 0 Then
                        If AgentDetails.Rows(Index)("pRowID").ToString() <> "" Then

                            ddlAgency.Items.FindByValue(AgentDetails.Rows(Index)("pRowID")).Selected = True


                            ddlSaleCommissiontype.Items.FindByValue(AgentDetails.Rows(Index)("SubID")).Selected = True
                            txtCommission.Text = AgentDetails.Rows(Index)("AgentSalesCommission")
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
        Private Sub SaveAgentCommissionWithItem()
            Dim strAgentDeatilsQry, strSetMultipleAgentCommission As String
            Dim strNewID As String

            strSetMultipleAgentCommission = "Delete From SetAgentCommissionwithItem where POID= '" & strHdrID & "' and ItemID='" & strpRowIDItemHdr & "'"
            CommonFxn.ExecuteQuery(strSetMultipleAgentCommission)

            For Each row As GridViewRow In gvDetails.Rows
                Dim ddlAgency As DropDownList = (TryCast(row.FindControl("ddlAgency"), DropDownList))
                Dim ddlSaleCommissiontype As DropDownList = (TryCast(row.FindControl("ddlSaleCommissiontype"), DropDownList))
                Dim txtCommission As TextBox = CType(row.FindControl("txtCommission"), TextBox)
                strNewID = CommonFxn.GenerateNewID("SetAgentCommissionwithItem")
                strAgentDeatilsQry = " EXEC Insert_AgentCommissionWithItemLevel @pRowID='" & strNewID & "', @LocID='" & CommonFxn.ApplicationValues.Item("Location") & "',@POID='" & strHdrID & "' ,@pRowIDItemHdr='" & strpRowIDItemHdr & "',@ItemID='" & dtItemHdr.Rows(0).Item("ItemID") & "', @LiasionAgency='" & ddlAgency.SelectedValue & "' , @AgentCommissionTypeId= '" & cboSaleCommissionType.SelectedValue & "',@AgentSalesCommission= '" & txtCommission.Text & "',  @recEnable=1, @recUser='" & CommonFxn.User.ID & "', @recDt= ''"
                If CommonFxn.ExecuteQuery(strAgentDeatilsQry, strpRowID, "Insertion", "pRowID") < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not Agent Commission Details!!")
                    Exit Sub
                End If
            Next

        End Sub
#End Region
    End Class

End Namespace

