Namespace BuyerEaseBH

    Partial Class POEDIEntry
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public EDIFxn As EDIImport
        Public POFxn As POClass

        Public DataSet, dsOtherData, Dstemp As DataSet
        Public dtEDIHdr, dtEDIDtl, dtPOHdr, dtPODtl, dt_PaymentMode As DataTable

        Public strOptionID, strpRowID, strAuditLog, strQry, strShipTermDays As String
        Public intDtFormat, intMode, intCloseMe, intRefresh, iWorkType As Integer
        Public blnProcess, blnProcessTeam, blnMap, blnLinkAnyPO, blnIsTnA, blnIsInspection, blnIsInvoice, blnAttribute As Boolean

#Region " Web Form Designer Generated Code "

        'This call is required by the Web Form Designer.
        <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()

        End Sub
        ' Protected WithEvents btnUpdate As System.Web.UI.HtmlControls.HtmlInputButton


        Private Sub Page_Init(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Init
            'CODEGEN: This method call is required by the Web Form Designer
            'Do not modify it using the code editor.
            InitializeComponent()
        End Sub

#End Region

        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here
            Ajax.Utility.RegisterTypeForAjax(GetType(POEDIEntry))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            EDIFxn = New EDIImport(CommonFxn)
            POFxn = New POClass(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strpRowID = Trim(Request("pRowID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("DateFormat")) = 2, 2, 1)
            blnAttribute = CommonFxn.GetValidationValue(101) > 0 ' For FlatWorld
            If Not LoadDataTables() Then Response.Redirect(CommonFxn.GErrorPage)

            btnUpdate.Attributes.Add("onclick", "return callSubmit(0)")
            btnProcess.Attributes.Add("onclick", "return callSubmit(1)")

            Me.Title = "EDI Customer Purchase Order"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#Region " Load Data "
        Private Function LoadCommonObject() As Boolean
            If Not IsPostBack Then
                FrontObject.FillCompany(cboCompany)
                FrontObject.FindDropDown(cboCompany, dtEDIHdr.Rows(0).Item("CompanyID"))

                LoadPaymentMode()
                FrontObject.FillGenDef(cboContainer, "325", "", "", "[Custom]")
                strQry = "AddrType = 23"
                FrontObject.FillAssociateAddress(cboWareHause, "01", dtEDIHdr.Rows(0).Item("CustomerID"), strQry, "[Not Selected]")
                strQry = "ContType <= '30'"
                FrontObject.FillAssociateContact(cboNotify1, "01", dtEDIHdr.Rows(0).Item("CustomerID"), "[Not Selected]", "", strQry)
                FrontObject.FillAssociateContact(cboNotify2, "01", dtEDIHdr.Rows(0).Item("CustomerID"), "[Not Selected]", "", strQry)
                FrontObject.FillGenDef(cboPOCategory, "450", "", "", "[Not Selected]")
                FrontObject.FindDropDown(cboPOCategory, dtEDIHdr.Rows(0).Item("POCategoryID"))
                'If Val(strPOTypeID) < 50 Then
                FrontObject.FillAssociateAddress(cboForwarder, "01", dtEDIHdr.Rows(0).Item("CustomerID"), "AddrType in ('39', '42')", "[Not Selected]")
                'Else
                'FrontObject.FillAssociateAddress(cboForwarder, "91", dtEDIHdr.Rows(0).Item("CompanyID"), "AddrType in ('39', '42')", "[Not Selected]")
                ' End If
                If iWorkType > 0 Then
                    FrontObject.FillSysData(cboVendAcceptStatus, "97", "", "", "", "[Not Selected]")
                    FrontObject.FindDropDown(cboVendAcceptStatus, dtEDIHdr.Rows(0).Item("VendorAcceptStatusID"))
                    FrontObject.FillGenDef(cboProduct, "035", "", IIf(dtEDIHdr.Rows(0).Item("IsProduct") > 0, "pGenRowID = '" & Trim(dtEDIHdr.Rows(0).Item("ProductID")) & "'", ""), IIf(dtEDIHdr.Rows(0).Item("IsProduct") > 0, "", "[Not Selected]"))
                    FrontObject.FindDropDown(cboProduct, dtEDIHdr.Rows(0).Item("ProductID"))
                End If
            End If

            Return True
        End Function
        Private Function GetOtherData(ByVal sHdrRowID As String) As Boolean
            strQry = "Select E0.pRowID As EDI0ID,E2.* from EDIImportFileData2 E2 Inner Join EDIImportFileData1 E1 on E1.pRowID=E2.EDIData1ID  " & _
            "Inner Join EDIImportFileData0 E0 on E0.pRowID=E1.EDIData0ID Where E0.pRowID='" & sHdrRowID & "' "
            strQry &= "         " & Chr(253) & "            "
            strQry &= "Select E0.pRowID As EDI0ID,E3.* from EDIImportFileData3 E3 Inner Join EDIImportFileData1 E1 on E1.pRowID=E3.EDIData1ID " & _
                "Inner Join EDIImportFileData0 E0 on E0.pRowID=E1.EDIData0ID Where E0.pRowID='" & sHdrRowID & "' "
            strQry &= "         " & Chr(253) & "            "

            If iWorkType = 3 Then
                strQry &= "Select E0.pRowID As EDI0ID,E1.pRowID As EDI1ID,Isnull(E1.ColorID,'') As ConsigneePortID,E4.* from EDIImportFileData4  E4 Inner Join EDIImportFileData1 E1 on E1.pRowID=E4.EDIData1ID " & _
            "Inner Join EDIImportFileData0 E0 on E0.pRowID=E1.EDIData0ID Where E0.pRowID='" & sHdrRowID & "' " & _
            " Union " & _
            "Select E0.pRowID As EDI0ID,E1.pRowID As EDI1ID,Isnull(E2.ColorID,'') As ConsigneePortID,E4.* from EDIImportFileData4  E4 Inner Join EDIImportFileData2 E2 on E2.pRowID=E4.EDIData2ID " & _
            "Inner Join EDIImportFileData1 E1 on E1.pRowID=E2.EDIData1ID Inner Join EDIImportFileData0 E0 on E0.pRowID=E1.EDIData0ID " & _
            "Where E0.pRowID='" & sHdrRowID & "' " & _
            ""
            Else
                strQry &= "Select E0.pRowID As EDI0ID,E1.pRowID As EDI1ID,Isnull(E1.ConsigneePortID,'') As ConsigneePortID,E4.* from EDIImportFileData4  E4 Inner Join EDIImportFileData1 E1 on E1.pRowID=E4.EDIData1ID " & _
              "Inner Join EDIImportFileData0 E0 on E0.pRowID=E1.EDIData0ID Where E0.pRowID='" & sHdrRowID & "' " & _
              " Union " & _
              "Select E0.pRowID As EDI0ID,E1.pRowID As EDI1ID,Isnull(E3.ConsigneePortID,'') As ConsigneePortID,E4.* from EDIImportFileData4  E4 Inner Join EDIImportFileData3 E3 on E3.pRowID=E4.EDIData3ID " & _
              "Inner Join EDIImportFileData1 E1 on E1.pRowID=E3.EDIData1ID Inner Join EDIImportFileData0 E0 on E0.pRowID=E1.EDIData0ID " & _
              "Where E0.pRowID='" & sHdrRowID & "' " & _
              ""
            End If
            dsOtherData = CommonFxn.GetData(strQry)
            If IsNothing(dsOtherData) Then Return False
            Return True
        End Function

        Private Function LoadDataTables() As Boolean
            Dim intExistingPOClosed As Int16

            ' ======== Load Header ==========================================================================
            strQry = " Select d0.pRowID, d0.EDIFileID, d0.IsMapped, d0.IsMapped0, d0.IsMapped1, d0.NewPO, " & _
                " d0.POType, ISNULL(d0.BuyerPOID,'') As BuyerPOID, ISNULL(d0.NewPOID,'') As NewPOID, " & _
                " d0.BuyerPONo AS BuyerPONo, " & _
                " d0.MasterBuyerPONo, d0.BuyerPODt, d0.MasterBuyerPODt, " & _
                " d0.PORemarks, d0.MasterPORemarks, d0.LCNo, d0.MasterLCNo, " & _
                " " & _
                " ISNULL(d0.CustomerID,'') As CustomerID, d0.CustomerName, ISNULL(cust.DisplayName,'') as MasterCustomerName, " & _
                " ISNULL(d0.DeptID,'') As DeptID, d0.DeptName, " & _
                " ISNULL(d0.BuyerID,'') As BuyerID, d0.BuyerName, " & _
                " ISNULL(d0.ShipToID,'') As ShipToID, d0.ShipToName, " & _
                " ISNULL(d0.BillToID,'') As BillToID, d0.BillToName, " & _
                " ISNULL(d0.VendorID,'') As VendorID, d0.VendorName, ISNULL(vend.DisplayName,'') as MasterVendorName, " & _
                " ISNULL(d0.VendorContactID,'') As VendorContactID, d0.VendorContactName, " & _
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
                " d0.PaddingDays, d0.MappingString, " & _
                " (Select Count(*) From SubTeamDtl sd Where sd.SubTeamHdrID = d0.MRID And sd.UserID = '" & CommonFxn.User.ID & "') as IsMyTeam, " & _
                " " & _
                " pl.EDIType, sys.MainDescr as EDITypeDs, " & _
                " ISNULL(fl.EDIProfileID,'') As EDIProfileID, pl.ProfileName, " & _
                " fl.pRowID as FileLogID, ISNull(fl.EDIFileName,'') As EDIFileName, " & _
                " fl.ImportDt, fl.EDIFileCreationDate, fl.EDIFileModificationDate, fl.EDIFileSize, fl.EDIFileExtn, " & _
                " ISNULL((Select Top 1 ft.FileIcon From FileTypes ft Where ft.FileExtn = Upper(fl.EDIFileExtn)),'') As FileIcon, " & _
                " d0.recSkipDt, d0.recProcessDt, d0.recAddDt, d0.recUser, d0.recDt, ISNULL(um.UserName,'') As recUserName,Isnull(pl.WorkType,0) As WorkType, " & _
                " " & _
                " ISNULL(d0.CompanyID, '') as CompanyID,ISNULL(d0.CompanyName, '') as CompanyName, " & _
                " ISNULL(d0.VendorID2, '') as VendorID2,ISNULL(d0.VendorID2Name, '') as VendorID2Name, " & _
                " ISNULL(d0.ForwarderID, '') as ForwarderID,ISNULL(d0.ForwarderName, '') as ForwarderName, " & _
                " ISNULL(d0.ContainerID, '') as ContainerID,ISNULL(d0.ContainerName, '') as ContainerName, " & _
                " ISNULL(d0.NotifyID1, '') as NotifyID1,ISNULL(d0.NotifyID1Name, '') as NotifyID1Name, " & _
                " ISNULL(d0.NotifyID2, '') as NotifyID2,ISNULL(d0.NotifyID2Name, '') as NotifyID2Name, " & _
                " ISNULL(d0.WareHouse, '') as WareHouse,ISNULL(d0.WareHouseName, '') as WareHouseName, " & _
                " ISNULL(d0.POCategoryID, '') as POCategoryID,ISNULL(d0.POCategoryName, '') as POCategoryName, " & _
                " ISNULL(d0.AgentID, '') as AgentID,ISNULL(d0.AgentName, '') as AgentName, " & _
                " ISNULL(d0.PaymentModeID, '') as advPayment_ID,ISNULL(d0.PaymentModeName, '') as PaymentModeName, " & _
                " ISNULL(d0.RefNo, '') as advPayment_No, ISNULL(d0.RefName, '') as advPayment_Name,d0.PaymentDate As advPayment_Date, " & _
                " ISNULL(d0.ContainerTEU, 0) as ContainerTEU, ISNULL(d0.ContainerTEUDs, '') as ContainerTEUDs,ISNULL(d0.CBM, 0) as CBM,ISNULL(d0.Weight, 0) as Weight,ISNULL(d0.WeightUnit, 0) as WeightUnit, " & _
                " ISNULL(d0.RevisionNumber, '') as RevisionNumber, ISNULL(d0.FileNumber, '') as FileNumber,ISNULL(d0.ProjectName, '') as ProjectName,ISNULL(d0.CustomerCode, '') as CustomerCode, " & _
                " ISNULL(d0.Freight, 0) as vFreight,ISNULL(d0.Insurance, 0) as vInsurance,ISNULL(d0.Duty, 0) as vDuty,ISNULL(d0.Forwarding, 0) as vForwarding,ISNULL(d0.Commission, 0) as vCommission,ISNULL(d0.Discount, 0) as vDiscount,ISNULL(d0.OtherDeductions, 0) as vOtherDdn,ISNULL(d0.AdvancePayment, 0) as vAdditionalCharges,ISNULL(d0.HandlingCharges, 0) as vHandlingCharges, " & _
                " ISNULL(d0.FreightType, 0) as FOBFreight,ISNULL(d0.InsuranceType, 0) as FOBInsurance,ISNULL(d0.DutyType, 0) as FOBDuty,ISNULL(d0.ForwardingType, 0) as FOBForwarding,ISNULL(d0.CommissionType, 0) as FOBCommission,ISNULL(d0.DiscountType, 0) as FOBDiscount,ISNULL(d0.OtherDeductionsType, 0) as FOBOtherDdn,ISNULL(d0.AdvancePaymentType, 0) as FOBAdditionalCharges,ISNULL(d0.HandlingChargesType, 0) as FOBHandlingCharges, " & _
                " ISNULL(d0.VendorAcceptStatusID,'') As VendorAcceptStatusID, d0.VendorAcceptDate, ISNULL(d0.VendorAcceptStatusDs,'') As VendorAcceptStatusDs, " & _
                " " & _
                " ProductID = (Case When ISNULL(d0.ProductID,'') <> '' Then ISNULL(d0.ProductID,'') " & _
                "               Else ISNULL((Select ISNULL(chrVal1,'') From GenMst Where GenID = '315' And pGenRowID = (Select DeptID From AssoDepartment Where pRowID = d0.DeptID And recEnable = 1)),'') End), " & _
                " " & _
                " IsProduct =ISNULL((Select Case When ISNULL(ChrVal1,'') <> '' Then 1 Else 0 End From GenMst Where GenID = '315' " & _
                "           And dbo.GetFuzzyDescr(MainDescr) = dbo.GetFuzzyDescr(d0.DeptName) And recEnable=1),0)" & _
                " From EDIImportFileData0 d0 " & _
                " Inner Join EDIUploadFileLog fl on fl.pRowID = d0.EDIFileID " & _
                " Inner Join EDIProfileHdr pl on pl.pRowID = fl.EDIProfileID " & _
                " Inner Join sysData22 sys on sys.GenID = '61' And sys.MainID = pl.EDIType " & _
                " " & _
                " Left Join AssoHeader Cust On Cust.pRowID = d0.CustomerID " & _
                " Left Join AssoHeader Vend On Vend.pRowID = d0.VendorID " & _
                " " & _
                " Left Join UserMaster um on um.pUserID = d0.recUser " & _
                " Where d0.pRowID = '" & strpRowID & "' "
            DataSet = CommonFxn.GetData(strQry)
            dtEDIHdr = DataSet.Tables(0)
            If dtEDIHdr.Rows.Count < 1 Then Return False
            ' ===============================================================================================
            iWorkType = Val(dtEDIHdr.Rows(0).Item("WorkType"))
            LoadCommonObject()
            If Not GetOtherData(strpRowID) Then Return False

            ' ======== Load Addiional Data ==================================================================
            ' -- Load Existing PO Details ---------------------------------------------
            strQry = "Select d0.pRowID, d0.BuyerPONo + (CASE ISNULL(d0.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(d0.RevisionNumber,'') END) AS BuyerPONo, " & _
                " d0.BuyerPODt, d0.IIPoNo, d0.ReciptDate, d0.Status, d0.OrderType, d0.CustomerCode, d0.PORemarks, " & _
                " " & _
                " ISNULL(d0.CustomerID,'') As CustomerID, ISNULL(cust.DisplayName,'') as CustomerName, " & _
                " ISNULL(d0.DeptID,'') As DeptID, ISNULL(gdDept.MainDescr,'') as DeptName, " & _
                " ISNULL(d0.BuyerID,'') As BuyerID, ISNULL(AssoBuy.DisplayName,'') as BuyerName, " & _
                " ISNULL(d0.VendorID,'') As VendorID, ISNULL(vend.DisplayName,'') as VendorName, " & _
                " ISNULL(d0.MerchID,'') As VendorContactID, ISNULL(Mer.DisplayName,'') as VendorContactName, " & _
                " ISNULL(addShip.DisplayName,'') As ShipToName, ISNULL(addBill.DisplayName,'') As BillToName, " & _
                " " & _
                " ISNULL(d0.CurrencyID,'') As CurrencyID, " & _
                " CurrencyName = (Case ISNULL(GenC.Abbrv,'') When '' Then ISNULL(GenC.MainDescr,'') Else ISNULL(GenC.Abbrv,'') End), " & _
                " ISNULL(d0.PaymentID,'') As PayTermID, " & _
                " PayTermName = (Case ISNULL(GenPay.Abbrv,'') When '' Then ISNULL(GenPay.MainDescr,'') Else ISNULL(GenPay.Abbrv,'') End), " & _
                " ISNULL(d0.PriceTermID,'') As PriceTermID, " & _
                " PriceTermName = (Case ISNULL(GenP.Abbrv,'') When '' Then ISNULL(GenP.MainDescr,'') Else ISNULL(GenP.Abbrv,'') End), " & _
                " ISNULL(d0.ShipmentTerms,'') As ShipmentTermsID, ISNULL(GenS.MainDescR,'') as ShipmentTermsName, " & _
                " ISNULL(d0.SeasonID,'') As SeasonID, ISNULL(GenSea.MainDescR,'') as SeasonName, " & _
                " ISNULL(d0.POLevelID,'') As POLevelID, ISNULL(gdPOLevel.MainDescR,'') as POLevelName, " & _
                " d0.PaddingDays, d0.LCNo, " & _
                " ISNULL(d0.TeamID, '') as TeamID, ISNULL(Team.TeamDescr,'') as TeamName, " & _
                " ISNULL(d0.MRTeam, '') as MRID, ISNULL(umMR.UserName,'') as MRName, " & _
                " ISNULL(d0.QRID, '') as QRID, ISNULL(umQR.UserName,'') as QRName, " & _
                " ISNULL(d0.LRID, '') as LRID, ISNULL(umLR.UserName,'') as LRName, " & _
                " ISNULL(d0.QPAID, '') as QPAID, ISNULL(umQPA.UserName,'') as QPAName, " & _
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
                " d0.recAddDt, d0.recUser, d0.recDt, ISNULL(um.UserName,'') As recUserName, " & _
                " " & _
                " ISNULL(d0.VendorAcceptStatus,'') As VendorAcceptStatusID, d0.VendorAcceptDate, ISNULL(sysV.MainDescr,'') As VendorAcceptStatusDs " & _
                " " & _
                " From POHdr d0 " & _
                " Left Join AssoHeader Cust On Cust.pRowID = d0.CustomerID " & _
                " Left Join AssoHeader Vend On Vend.pRowID = d0.VendorID " & _
                " Left Join AssoContact AssoBuy On AssoBuy.pRowID = d0.BuyerID " & _
                " Left Join AssoContact Mer On Mer.pRowID = d0.MerchID " & _
                " Left Join AssoAddress addShip On addShip.pRowID = d0.ShipTo " & _
                " Left Join AssoAddress addBill On addBill.pRowID = d0.BillTo " & _
                " Left Join AssoDepartment AssoDept on AssoDept.AssoID = Cust.pRowID and AssoDept.pRowID = d0.DeptID " & _
                " Left Join GenMst gdDept On gdDept.pGenRowID = AssoDept.DeptID " & _
                " " & _
                " Left Join TeamHdr Team On Team.pRowID = d0.TeamID " & _
                " Left Join SubTeamHeader umMR on umMR.pRowID = d0.MRTeam " & _
                " Left Join SubTeamHeader umQR on umQR.pRowID = d0.QRID " & _
                " Left Join SubTeamHeader umLR on umLR.pRowID = d0.LRID " & _
                " Left Join SubTeamHeader umQPA on umQPA.pRowID = d0.QPAID " & _
                " " & _
                " Left Join GenMst GenC On GenC.pGenRowID = d0.CurrencyID " & _
                " Left Join GenMst GenP On GenP.pGenRowID = d0.PriceTermID " & _
                " Left Join GenMst GenPay On GenPay.pGenRowID = d0.PaymentID " & _
                " Left Join GenMst GenS On GenS.pGenRowID = d0.ShipmentTerms " & _
                " Left Join GenMst GenSea On GenSea.pGenRowID = d0.SeasonID " & _
                " Left Join GenMst gdPOLevel On gdPOLevel.GenID='350' And gdPOLevel.pGenRowID = d0.POLevelID " & _
                " Left Join UserMaster um on um.pUserID = d0.recUser " & _
                " Left Join SysData22 sysV On sysV.GenID = '97' And sysV.MainID = d0.VendorAcceptStatus " & _
                " Where d0.pRowID = '" & dtEDIHdr.Rows(0).Item("BuyerPOID") & "' "
            ' -------------------------------------------------------------------------

            ' -- Load EDI PO Item Details ---------------------------------------------
            strQry &= "          " & Chr(253) & "                " & _
                " Select d1.pRowID, ISNULL(d1.POItemHdrID,'') As POItemHdrID, ISNULL(d1.NewPOItemHdrID,'') As NewPOItemHdrID, " & _
                " d1.IsMapped, ISNULL(it.ProdID,'') As ProductID, ISNULL(gdProd.numVal2,0) As IsColor, " & _
                " ISNULL(d1.ItemID,'') As ItemID, ISNULL(it.ItemNo,'') As ItemNo, " & _
                " ISNULL(it.ItemDescr,'') As ItemDescr, ISNULL(it.SizeGroupID,'') As SizeGroupID, " & _
                " ISNULL(d1.ColorID,'') As ColorID, d1.ColorName, ISNULL(gdColor.MainDescr,'') As MasterColorName, " & _
                " d1.CustomerItemRef, d1.CustomerItemDescr, d1.VendorItemRef, d1.Barcode, " & _
                " " & _
                " ISNULL(d1.UnitID,'') As UnitID, d1.UnitName, " & _
                " MasterUnitName = (Case ISNULL(gdUnitID.Abbrv,'') When '' Then ISNULL(gdUnitID.MainDescr,'') Else ISNULL(gdUnitID.Abbrv,'') End), " & _
                " " & _
                " d1.Qty, ISNULL(d1.MasterQty,d1.Qty) As MasterQty, d1.Price, d1.MasterPrice, " & _
                " d1.DeliveryDt, d1.MasterDeliveryDt, d1.ConfirmDelDt, d1.MasterConfirmDelDt, d1.ExFactory, d1.MasterExFactory, " & _
                " d1.ExtendedDt, d1.MasterExtendedDt, d1.InDCDate, d1.MasterInDCDate, d1.InStoreDate, d1.MasterInStoreDate, " & _
                " d1.LDP, d1.MasterLDP, d1.IPQty, d1.MasterIPQty, d1.OPQty, d1.MasterOPQty, d1.Destination, d1.MasterDestination, " & _
                " ISNULL(d1.ShipModeID,'') As ShipModeID, d1.ShipModeName, ISNULL(gdShipVia.MainDescr,'') As MasterShipModeName, " & _
                " ISNULL(d1.PortofLoadingID,'') As PortofLoadingID, d1.PortofLoadingName, ISNULL(gdPortLoad.MainDescr,'') As MasterPortofLoadingName, " & _
                " ISNULL(d1.PortofDischargeID,'') As PortofDischargeID, d1.PortofDischargeName, ISNULL(gdPortDisc.MainDescr,'') As MasterPortofDischargeName, " & _
                " d1.Status, d1.StatusName, d1.MasterStatus, d1.MappingString, d1.UserAction, 0 as recDirty, " & _
                " isnull(d1.ConsigneePortID,'') As ConsigneePortID,isnull(d1.ConsigneePortName,'') As ConsigneePortName, " & _
                " isnull(d1.AgentCommission,0) As AgentCommission,isnull(d1.CustomerCommission,0) As CustomerCommission,isnull(d1.VendorCommission,0) As VendorCommission, " & _
                " isnull(d1.MasterCustomerCommission,isnull(d1.CustomerCommission,0)) As MasterCustomerCommission,isnull(d1.MasterVendorCommission,isnull(d1.VendorCommission,0)) As MasterVendorCommission,isnull(d1.MasterAgentCommission,isnull(d1.AgentCommission,0)) As MasterAgentCommission, " & _
                " isnull(d1.ItemDistribution,0) As ItemDistribution,isnull(d1.ItemDistributionvalue,0) As ItemDistributionvalue,isnull(d1.itemquality,'') As itemquality, " & _
                " isnull(d1.Masteritemquality,isnull(d1.itemquality,'')) As Masteritemquality,isnull(d1.MasterItemDistributionvalue,isnull(d1.ItemDistributionvalue,0)) As MasterItemDistributionvalue,isnull(d1.MasterItemDistribution,isnull(d1.ItemDistribution,0)) As MasterItemDistribution, " & _
                " isnull(d1.PurchasePrice,0) As PurchasePrice,isnull(d1.QtyPerSet,0) As QtyPerSet,d1.ShipTargetDt,d1.ETD,Isnull(d1.BarCodeCaption,'') As BarCodeCaption, " & _
                " isnull(d1.MasterPurchasePrice,isnull(d1.PurchasePrice,0)) As MasterPurchasePrice,isnull(d1.MasterQtyPerSet,isnull(d1.QtyPerSet,0)) As MasterQtyPerSet,-1 As iRowID, " & _
                " isnull(d1.Attribute,'') As Attribute " & _
                " From EDIImportFileData1 d1 " & _
                " Left Join ItemMst it On it.pRowID = d1.ItemID " & _
                " Left Join GenMst gdProd on gdProd.GenID = '035' And gdProd.pGenRowID = it.ProdID " & _
                " Left Join GenMst gdColor On gdColor.pGenRowID = d1.ColorID " & _
                " Left join GenMst gdUnitID On gdUnitID.pGenRowID = d1.UnitID " & _
                " Left Join GenMst gdShipVia On gdShipVia.pGenRowID = d1.ShipModeID " & _
                " Left Join GenMst gdPortLoad On gdPortLoad.pGenRowID = d1.PortofLoadingID " & _
                " Left Join GenMst gdPortDisc On gdPortDisc.pGenRowID = d1.PortofDischargeID " & _
                " Where d1.EDIData0ID = '" & dtEDIHdr.Rows(0).Item("pRowID") & "' " & _
                " Order by CustomerItemRef, ColorID "

            ' -------------------------------------------------------------------------
            ' -- Load Existing PO Item Details ----------------------------------------
            strQry &= "          " & Chr(253) & "                " & _
                " Select d1.pRowID, d1.POID, ISNULL(gdProd.numVal2,0) As IsColor, " & _
                " ISNULL(d1.ItemID,'') As ItemID, ISNULL(it.ItemNo,'') As ItemNo, ISNULL(it.ItemDescr,'') As ItemDescr, " & _
                " ISNULL(d1.ColorID,'') As ColorID, ISNULL(gdColor.MainDescr,'') As ColorName, " & _
                " d1.CustomerItemRef, d1.CustomerItemDescr, d1.VendorItemRef, d1.UPCNo As Barcode, " & _
                " UnitName = (Case ISNULL(gdUnitID.Abbrv,'') When '' Then ISNULL(gdUnitID.MainDescr,'') Else ISNULL(gdUnitID.Abbrv,'') End), " & _
                " d1.Qty, ISNULL(d1.ShippedQty,0) As ShippedQty, d1.Price, " & _
                " d1.DeliveryDt, d1.ConfirmDelDt, d1.ExFactory, d1.ExtendedDt, d1.InDCDate, d1.InStoreDate, " & _
                " d1.LDP, d1.IPQty, d1.OPQty, d1.Destination, " & _
                " ISNULL(d1.ShipModeID,'') As ShipModeID, ISNULL(gdShipVia.MainDescr,'') As ShipModeName, " & _
                " ISNULL(d1.PortofLoadingID,'') As PortofLoadingID, ISNULL(gdPortLoad.MainDescr,'') As PortofLoadingName, " & _
                " ISNULL(d1.PortofDischargeID,'') As PortofDischargeID, ISNULL(gdPortDisc.MainDescr,'') As PortofDischargeName, " & _
                " " & _
                " (Select Max(POItemDtl.EndDt) From POItemDtl Where POItemDtl.POItemHdrID = d1.pRowID) As MinConfirmDelDt, " & _
                " (Select Count(*) From POItemHdrDeliveryExtension DlyExtn Where DlyExtn.POItemHdrID = d1.pRowID) As NoOfExtension, " & _
                " " & _
                " d1.Status, 0 As IsMapped " & _
                " From POItemHdr d1 " & _
                " Left Join ItemMst it On it.pRowID = d1.ItemID " & _
                " Left Join GenMst gdProd on gdProd.GenID = '035' And gdProd.pGenRowID = it.ProdID " & _
                " Left Join GenMst gdColor On gdColor.pGenRowID = d1.ColorID " & _
                " Left join GenMst gdUnitID On gdUnitID.pGenRowID = d1.UnitID " & _
                " Left Join GenMst gdShipVia On gdShipVia.pGenRowID = d1.ShipModeID " & _
                " Left Join GenMst gdPortLoad On gdPortLoad.pGenRowID = d1.PortofLoadingID " & _
                " Left Join GenMst gdPortDisc On gdPortDisc.pGenRowID = d1.PortofDischargeID " & _
                " Where d1.POID = '" & dtEDIHdr.Rows(0).Item("BuyerPOID") & "' " & _
                "           And " & IIf(dtEDIHdr.Rows(0).Item("NewPO") = 1, "1=2", "1=1") & " " & _
                " Order by CustomerItemRef, ColorID "
            ' -------------------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            dtPOHdr = DataSet.Tables(0)
            dtEDIDtl = DataSet.Tables(1)
            dtPODtl = DataSet.Tables(2)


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

            '----- Load User Rights ---------------------------------------------------
            blnProcess = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "002")
            blnProcessTeam = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "004")
            blnMap = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")
            blnLinkAnyPO = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "014")
            ' -------------------------------------------------------------------------

            '----- Audit Log ----------------------------------------------------------
            strAuditLog = "Created on " & Format(dtEDIHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
            If dtEDIHdr.Rows(0).Item("recAddDt") < dtEDIHdr.Rows(0).Item("recDt") Then
                strAuditLog &= ", last modified on " & Format(dtEDIHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
            End If
            strAuditLog &= " by " & Trim(dtEDIHdr.Rows(0).Item("recUserName"))
            ' -------------------------------------------------------------------------

            If Not Page.IsPostBack Then
                '----- Load Combo -------------------------------------------------
                FrontObject.FillCustomerDepartment(cboDept, dtEDIHdr.Rows(0).Item("CustomerID"), "", "", Not blnProcess)
                FrontObject.FillAssociateContact(cboBuyer, "01", dtEDIHdr.Rows(0).Item("CustomerID"), "[Not Selected]", dtEDIHdr.Rows(0).Item("BuyerID"))
                FrontObject.FillAssociateAddress(cboShipTo, "01", dtEDIHdr.Rows(0).Item("CustomerID"), "AddrType < 30", "[Not Selected]")
                FrontObject.FillAssociateAddress(cboBillTo, "01", dtEDIHdr.Rows(0).Item("CustomerID"), "AddrType < 30", "[Not Selected]")


                FrontObject.FillDropDown(cboOrderType, "Initial~0|Repeat~1|Promotional~2")
                FrontObject.FillGenDef(cboPOLevel, "350", "", "", "[not selected]", "pGenRowID")
                FrontObject.FillGenDef(cboCurrency, "180", "MainDescr + Case Abbrv When '' Then '' Else ' ('+ Abbrv +')' End", "", "[not selected]")
                FrontObject.FillGenDef(cboPriceTerm, "165", "", "", "[not selected]")
                FrontObject.FillGenDef(cboPayTerm, "170", "", "", "[not selected]")
                FrontObject.FillGenDef(cboSeason, "005", "", "", "[Not Selected]")
                '------------------------------------------------------------------

                '----- Set Combo --------------------------------------------------
                FrontObject.FindDropDown(cboDept, dtEDIHdr.Rows(0).Item("DeptID"))
                FrontObject.FindDropDown(cboBuyer, dtEDIHdr.Rows(0).Item("BuyerID"))
                FrontObject.FindDropDown(cboShipTo, dtEDIHdr.Rows(0).Item("ShipToID"))
                FrontObject.FindDropDown(cboBillTo, dtEDIHdr.Rows(0).Item("BillToID"))
                FrontObject.FindDropDown(cboOrderType, dtEDIHdr.Rows(0).Item("POType"))

                FrontObject.FindDropDown(cboOrderType, dtEDIHdr.Rows(0).Item("POType"))
                FrontObject.FindDropDown(cboPOLevel, dtEDIHdr.Rows(0).Item("POLevelID"))
                FrontObject.FindDropDown(cboCurrency, dtEDIHdr.Rows(0).Item("CurrencyID"))
                FrontObject.FindDropDown(cboPriceTerm, dtEDIHdr.Rows(0).Item("PriceTermID"))
                FrontObject.FindDropDown(cboPayTerm, dtEDIHdr.Rows(0).Item("PayTermID"))
                FrontObject.FindDropDown(cboSeason, dtEDIHdr.Rows(0).Item("SeasonID"))
                '------------------------------------------------------------------
            End If

            ' Shipment Terms
            LoadShipTerm()
            FrontObject.FindDropDown(cboShipmentTerms, dtEDIHdr.Rows(0).Item("ShipmentTermsID"))

            ' Vendor Contact
            FrontObject.FillDropDown(cboVendorContact, LoadTeam("98", dtEDIHdr.Rows(0).Item("VendorID"), "[Not Selected]"))
            FrontObject.FindDropDown(cboVendorContact, dtEDIHdr.Rows(0).Item("VendorContactID"))

            '----- Team Combo -------------------------------------------------
            ' MR
            strQry = ""
            If cboDept.Items.Count > 0 Then strQry = cboDept.SelectedValue
            FrontObject.FillDropDown(cboMR, LoadMR(dtEDIHdr.Rows(0).Item("CustomerID"), strQry, dtEDIHdr.Rows(0).Item("DeptName")))
            FrontObject.FindDropDown(cboMR, dtEDIHdr.Rows(0).Item("MRID"))

            ' Team
            strQry = ""
            If cboMR.Items.Count > 0 Then strQry = cboMR.SelectedValue
            FrontObject.FillDropDown(cboTeam, LoadTeam("99", strQry))
            FrontObject.FindDropDown(cboTeam, dtEDIHdr.Rows(0).Item("TeamID"))

            ' QR
            strQry = ""
            If cboTeam.Items.Count > 0 Then strQry = cboTeam.SelectedValue
            FrontObject.FillDropDown(cboQR, LoadTeam("03", strQry))
            FrontObject.FindDropDown(cboQR, dtEDIHdr.Rows(0).Item("QRID"))

            ' LR
            FrontObject.FillDropDown(cboLR, LoadTeam("02", strQry))
            FrontObject.FindDropDown(cboLR, dtEDIHdr.Rows(0).Item("LRID"))

            ' QPA
            FrontObject.FillDropDown(cboQPA, LoadTeam("04", strQry))
            FrontObject.FindDropDown(cboQPA, dtEDIHdr.Rows(0).Item("QPAID"))
            '------------------------------------------------------------------

            ' ------------------- Set Mode --------------------------------------------
            If blnMap And IsDBNull(dtEDIHdr.Rows(0).Item("recProcessDt")) _
                    And IsDBNull(dtEDIHdr.Rows(0).Item("recSkipDt")) Then
                intMode = 2
            Else
                intMode = 0
            End If

            cboDept.Visible = cboDept.Items.Count > 1 And intMode > 0
            cboBuyer.Visible = cboBuyer.Items.Count > 1 And intMode > 0
            cboShipTo.Visible = cboShipTo.Items.Count > 1 And intMode > 0
            cboBillTo.Visible = cboBillTo.Items.Count > 1 And intMode > 0
            cboVendorContact.Visible = intMode > 0
            cboVendorContact.Enabled = cboVendorContact.Items.Count > 1

            cboOrderType.Visible = cboOrderType.Items.Count > 1 And intMode > 0
            cboPOLevel.Visible = cboPOLevel.Items.Count > 1 And intMode > 0
            cboCurrency.Visible = cboCurrency.Items.Count > 1 And intMode > 0
            cboPriceTerm.Visible = cboPriceTerm.Items.Count > 1 And intMode > 0
            cboPayTerm.Visible = cboPayTerm.Items.Count > 1 And intMode > 0
            cboSeason.Visible = cboSeason.Items.Count > 1 And intMode > 0
            cboShipmentTerms.Visible = cboShipmentTerms.Items.Count > 1 And intMode > 0

            cboMR.Visible = intMode > 0 And Not blnIsTnA : cboMR.Enabled = cboMR.Items.Count > 1
            cboTeam.Visible = intMode > 0 And Not blnIsTnA : cboTeam.Enabled = cboTeam.Items.Count > 1
            cboQR.Visible = intMode > 0 And Not blnIsTnA : cboQR.Enabled = cboQR.Items.Count > 1
            cboLR.Visible = intMode > 0 And Not blnIsTnA : cboLR.Enabled = cboLR.Items.Count > 1
            cboQPA.Visible = intMode > 0 And Not blnIsTnA : cboQPA.Enabled = cboQPA.Items.Count > 1

            btnUpdate.Visible = intMode > 0
            btnProcess.Visible = (blnProcess Or (blnProcessTeam And dtEDIHdr.Rows(0).Item("IsMyTeam") > 0)) _
                    And dtEDIHdr.Rows(0).Item("IsMapped") = 1 _
                    And IsDBNull(dtEDIHdr.Rows(0).Item("recProcessDt")) _
                    And IsDBNull(dtEDIHdr.Rows(0).Item("recSkipDt"))
            btnProcess.Disabled = intExistingPOClosed > 0
            btnProcess.Value = IIf(Trim(dtEDIHdr.Rows(0).Item("BuyerPOID")) = "" Or dtEDIHdr.Rows(0).Item("NewPO") = 1, "Insert", "Update") & " Purchase Order"
            ' -------------------------------------------------------------------------

            If intExistingPOClosed > 0 And Trim(lblErrorMsg.Text) = "" Then ErrorCode2Msg("Mark the PO as OPEN before it can be Updated!")
            Return True
        End Function

#Region " Fill Combo "
        Public Sub LoadShipTerm()
            Dim intLoop As Integer
            Dim strQry As String

            strQry = " Select pGenRowID, MainDescr, numVal1 " & _
                " From GenMst Where GenID = '160' And recEnable = 1 " & _
                "             UNION           " & _
                " Select '' As pGenRowID, '[Not Selected]' As MainDescr, 0 As numVal1 " & _
                " Order By MainDescr "
            DataSet = CommonFxn.GetData(strQry)

            strShipTermDays = "" : cboShipmentTerms.Items.Clear()
            For intLoop = 0 To DataSet.Tables(0).Rows.Count - 1
                FrontObject.Add2DropDown(cboShipmentTerms, DataSet.Tables(0).Rows(intLoop).Item(1), DataSet.Tables(0).Rows(intLoop).Item(0))
                strShipTermDays &= Format(DataSet.Tables(0).Rows(intLoop).Item(2), "0") & "|"
            Next
        End Sub
        Private Function LoadMR(ByVal strCustomerID As String, ByVal strDeptID As String, ByVal strDeptName As String) As DataTable
            Dim strQry As String
            Dim ds As DataSet

            strQry = " Select distinct sh.pRowID As recID, sh.UserName As recDs, 1 as recType  " & _
                " From TeamAssociate ta " & _
                " Inner join SubTeamHeader sh on sh.pRowID = ta.SubTeamID " & _
                " Where ta.AssoID='" & Trim(strCustomerID) & "' "
            If Trim(strDeptName) <> "" Then strQry &= " And ta.DeptID='" & Trim(strDeptID) & "' "
            If Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "002") Then
                strQry &= " And sh.pRowID in " & _
                    "           ( Select sd.SubTeamHdrID From SubTeamDtl sd " & _
                    "                       Where sd.SubTeamHdrID = sh.pRowID And sd.UserID = '" & CommonFxn.User.ID & "' " & _
                    "           ) "
            End If

            strQry &= " Order by recDs "
            ds = CommonFxn.GetData(strQry)
            Return ds.Tables(0)
        End Function
        Public Function LoadTeam(ByVal strTeamType As String, ByVal strParam1 As String, Optional ByVal strNoneItem As String = "") As DataTable
            Dim strQry As String
            Dim ds As DataSet
            Select Case strTeamType
                Case "98"                   ' Asso Contact
                    strQry = " Select pRowID as recID, DisplayName as recDs, 1 as recType " & _
                        " From AssoContact " & _
                        " Where AssoMainID = '02' And AssoID  = '" & Trim(strParam1) & "' And recEnable=1 "
                    If Trim(strNoneItem) <> "" Then
                        strQry &= " UNION Select '' As recID, '" & Trim(strNoneItem) & "' As recDs, 0 as recType "
                    End If
                    strQry &= " Order By recType, recDs "

                Case "99"                   ' Team
                    strQry = " Select th.pRowID As recID, th.TeamDescr As recDs, 1 as recType  " & _
                        " From TeamDtl td  " & _
                        " Inner Join TeamHdr th on th.pRowID = td.TeamHdrID  " & _
                        " Where td.UserType = '01' And td.SubTeamID = '" & Trim(strParam1) & "' "
                    If Trim(strNoneItem) <> "" Then
                        strQry &= " UNION Select '' As recID, '" & Trim(strNoneItem) & "' As recDs, 0 as recType "
                    End If
                    strQry &= " Order By recType, recDs "

                Case Else                   ' Sub Team
                    strQry = " Select sh.pRowID As recID, sh.UserName As recDs, 1 as recType  " & _
                        " From SubTeamHeader sh  " & _
                        " Inner Join TeamDtl td On td.SubTeamID = sh.pRowID And td.TeamHdrID = '" & Trim(strParam1) & "'  " & _
                        " Where sh.UserType in ('" & Trim(strTeamType) & "')  "
                    If Trim(strNoneItem) <> "" Then
                        strQry &= " UNION Select '' As recID, '" & Trim(strNoneItem) & "' As recDs, 0 as recType "
                    End If
                    strQry &= " Order By recType, recDs "
            End Select
            ds = CommonFxn.GetData(strQry)
            Return ds.Tables(0)
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetComboValue(ByVal strComboType As String, ByVal strParam1 As String, ByVal strParam2 As String, ByVal strParam3 As String, Optional ByVal strNoneItem As String = "") As String
            Dim strReturnString As String
            Dim i As Integer
            Dim dt As DataTable

            CommonFxn = HttpContext.Current.Session("CommonFxn")

            Select Case strComboType
                Case "01"
                    dt = LoadMR(strParam1, strParam2, strParam3)
                Case Else
                    dt = LoadTeam(strComboType, strParam1, strNoneItem)
            End Select
            If dt.Rows.Count < 1 Then Return ""

            strReturnString = ""
            For i = 0 To dt.Rows.Count - 1
                strReturnString &= IIf(Trim(strReturnString) <> "", "|", "") _
                    & Trim(dt.Rows(i).Item("recDs")) & "~" & Trim(dt.Rows(i).Item("recID"))
            Next
            Return strReturnString
        End Function
#End Region

#Region " Display Item "
        Public Sub DiplayItemGrid()
            If IsNothing(dtEDIDtl) Then Exit Sub
            If dtEDIDtl.Rows.Count < 1 Then Exit Sub

            ' ------ Format Table Header -------------------------------------------------
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            Response.Write("<tr class='silver' style='height:22'>")
            Response.Write("<td colspan='" & IIf(iWorkType > 2, "24", IIf(iWorkType > 0, "23", "21")) & "' class='BorderLeftSilver BorderTopSilver BorderBottomWhite'>")
            Response.Write("<a id='Items' name='Items' class='questions Bold SmallCaps'>&nbsp;Item Details</a>")
            Response.Write("</td>")
            Response.Write("<td align='right' valign='middle' class='BorderRightSilver BorderTopSilver BorderBottomWhite'>&nbsp;&nbsp;<a href='#Top' class='AncHomePage XXSmall'>Top</a>&nbsp;</td>")
            Response.Write("</tr>")
            ' ----------------------------------------------------------------------------

            ' ------ Format Column Headings ----------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td rowspan='2' align='center' valign='middle' class='silver BorderLeftSilver BorderRightWhite BorderTopSilver questions Bold XXSmall'>&nbsp;</td>")
            Response.Write("<td colspan='" & 4 + IIf(blnAttribute, 1, 0) & "' align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver questions Bold XXSmall'>Item Particulars</td>")
            Response.Write("<td rowspan='2' align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver questions Bold XXSmall'>Color</td>")
            Response.Write("<td colspan='3' align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver questions Bold XXSmall'>Qty</td>")
            Response.Write("<td colspan='2' align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver questions Bold XXSmall'>Price</td>")
            Response.Write("<td colspan='2' align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver questions Bold XXSmall'>Packing</td>")
            If iWorkType > 0 Then
                Response.Write("<td colspan='" & IIf(iWorkType > 2, "3", "2") & "' align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver questions Bold XXSmall'>Commission</td>")
            End If
            Response.Write("<td colspan='3' align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver questions Bold XXSmall'>Delivery</td>")
            Response.Write("<td colspan='4' align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver questions Bold XXSmall'>Voyage</td>")
            Response.Write("<td rowspan='2' align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver questions Bold XXSmall'>Status</td>")
            Response.Write("<td rowspan='2' align='center' valign='middle' class='silver BorderRightSilver BorderTopSilver questions Bold XXSmall'>Action</td>")
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td width='2%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questions Bold XXSmall'>Customer<br />Item Ref</td>")
            Response.Write("<td width='2%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questions Bold XXSmall'><a href='javascript:CallForm(" & Chr(34) & "ITEM" & Chr(34) & ")' class='AncHomePage XXSmall'>" & Replace(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~11~11")), " ", "<br />") & "†</a></td>")
            Response.Write("<td width='2%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questions Bold XXSmall'>Vendor<br />Item Ref</td>")
            Response.Write("<td width='2%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questions Bold XXSmall'>Barcode</td>")
            If blnAttribute Then Response.Write("<td width='2%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questions Bold XXSmall'>Attribute</td>")

            Response.Write("<td width='2%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questions Bold XXSmall'>Unit</td>")
            Response.Write("<td width='2%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questions Bold XXSmall'>Order</td>")
            Response.Write("<td width='2%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questions Bold XXSmall'>Shipped</td>")

            Response.Write("<td width='2%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questions Bold XXSmall'>Price</td>")
            Response.Write("<td width='2%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questions Bold XXSmall'>Retail<br />Price</td>")

            Response.Write("<td width='2%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questions Bold XXSmall'>Qty per<br />Inner Pack</td>")
            Response.Write("<td width='2%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questions Bold XXSmall'>Qty per<br />Master Pack</td>")
            If iWorkType > 0 Then
                Response.Write("<td width='2%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questions Bold XXSmall'>Customer Commission</td>")
                Response.Write("<td width='2%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questions Bold XXSmall'>Vendor Commission</td>")
                If iWorkType > 2 Then Response.Write("<td width='2%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questions Bold XXSmall'>Agent Commission</td>")
            End If
            
            Response.Write("<td width='2%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questions Bold XXSmall'>Delivery<br />Date</td>")
            Response.Write("<td width='2%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questions Bold XXSmall'>Conf.<br />Delivery</td>")
            Response.Write("<td width='2%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questions Bold XXSmall'>Ex-factory<br />Date</td>")
            ''Response.Write("<td width='2%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questions Bold XXSmall'>Extended<br />Date</td>")
            ''Response.Write("<td width='2%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questions Bold XXSmall'>In DC<br />Date</td>")
            ''Response.Write("<td width='2%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questions Bold XXSmall'>In Store<br />Date</td>")

            Response.Write("<td width='2%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questions Bold XXSmall'>Ship<br />Via</td>")
            Response.Write("<td width='2%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questions Bold XXSmall'>Port of<br />Loading</td>")
            Response.Write("<td width='2%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questions Bold XXSmall'>Port of<br />Discharge</td>")
            Response.Write("<td width='2%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite questions Bold XXSmall'>Final<br />Destination</td>")
            Response.Write("</tr>")
            ' ----------------------------------------------------------------------------

            ' ------ Format Item Table ---------------------------------------------------
            Dim intLoop, intLoop2, intSrNo, intMasterStatus As Integer
            Dim strValue, strUserAction, strNewPOItemAnchor, strTooltip As String
            Dim drPO() As DataRow

            intSrNo = 0
            For intLoop = 0 To dtEDIDtl.Rows.Count - 1

                ' ------ Map to Existing PO --------------------------------------------------
                drPO = dtPODtl.Select("CustomerItemRef = '" & Trim(dtEDIDtl.Rows(intLoop).Item("CustomerItemRef")) & "' " & _
                    " And ColorID = '" & Trim(dtEDIDtl.Rows(intLoop).Item("ColorID")) & "' ", "pRowID")
                ' ----------------------------------------------------------------------------

                ' ------ Set Variables -------------------------------------------------------
                ' If PO is processed, Build Anchor string to open PO Item Emtry
                strNewPOItemAnchor = ""
                If Trim(dtEDIHdr.Rows(0).Item("NewPOID")) <> "" And Trim(dtEDIDtl.Rows(intLoop).Item("NewPOItemHdrID")) <> "" Then
                    strNewPOItemAnchor = "javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & Trim(dtEDIHdr.Rows(0).Item("NewPOID")) & Chr(34) & "," & Chr(34) & Trim(dtEDIDtl.Rows(intLoop).Item("NewPOItemHdrID")) & Chr(34) & ")"
                End If

                ' Set / Initalize Item Status
                If (dtEDIDtl.Rows(intLoop).Item("MasterStatus") >= 50) _
                        Or (dtEDIDtl.Rows(intLoop).Item("MasterStatus") = 0 And Val(dtEDIDtl.Rows(intLoop).Item("Status")) = 50) Then
                    intMasterStatus = 50                ' Add Item with Status 'Cancelled'
                Else
                    intMasterStatus = 20                ' Add Item with Status 'Open'
                End If

                ' Set / Initalize User Action
                If dtEDIDtl.Rows(intLoop).Item("UserAction") < 0 Then
                    strUserAction = "SKIP"
                Else
                    If drPO.Length > 0 Then
                        strUserAction = dtEDIDtl.Rows(intLoop).Item("POItemHdrID")
                        If Trim(strUserAction) = "" Then strUserAction = drPO(drPO.Length - 1).Item("pRowID")
                    Else
                        strUserAction = "ADD"
                        If dtEDIDtl.Rows(intLoop).Item("UserAction") = 0 And Val(dtEDIDtl.Rows(intLoop).Item("Status")) = 50 Then
                            strUserAction = "SKIP"
                        End If
                    End If
                End If
                ' ----------------------------------------------------------------------------

                ' ------- Build Tooltip ------------------------------------------------------
                strTooltip = ""
                If IsDBNull(dtEDIHdr.Rows(0).Item("recProcessDt")) And IsDBNull(dtEDIHdr.Rows(0).Item("recSkipDt")) _
                        And Val(dtEDIDtl.Rows(intLoop).Item("IsMapped")) < 1 And Trim(dtEDIDtl.Rows(intLoop).Item("MappingString")) <> "" Then
                    strTooltip = "title='header=[Not Mapped] body=[" & Replace(Trim(dtEDIDtl.Rows(intLoop).Item("MappingString")), "'", "&#039;") & "]'"
                End If
                ' ----------------------------------------------------------------------------

                ' ------ Row 1 ---------------------------------------------------------------
                Response.Write("<tr>")

                ' Sr No.
                intSrNo += 1
                Response.Write("<td width='1%' " & strTooltip & " rowspan='" & (2 + (drPO.Length * 2)) & "' align='right' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver XXSmall'>&nbsp;" & Format(intSrNo, "0") & ".&nbsp;</td>")

                ' Customer Item Reference
                Response.Write("<td width='2%' align='left' valign='top' class='BorderRight BorderTopSilver questions XXSmall'>")
                Response.Write("<input type='hidden' name='hdEDIDtlRowID' id='hdEDIDtlRowID' value='" & dtEDIDtl.Rows(intLoop).Item("pRowID") & "' />")
                Response.Write("<input type='text' id='txtCustomerItemRef' name='txtCustomerItemRef' maxlength='50' class='InputNoBorder' " & IIf(intMode > 0, "", "readonly") & " value='" & Replace(Trim(dtEDIDtl.Rows(intLoop).Item("CustomerItemRef")), "'", "&#39;") & "' style='width: 80px" & IIf(Trim(strNewPOItemAnchor) <> "", ";cursor:pointer", "") & "' TabIndex='2' " & IIf(Trim(strNewPOItemAnchor) <> "", " onclick='" & strNewPOItemAnchor & "'", "") & " />")
                Response.Write("</td>")

                ' Item Code
                Response.Write("<td width='2%' noWrap align='left' valign='top' class='BorderRight BorderTopSilver questions XXSmall'>")
                Response.Write("<input type='text' id='txtItemNo' name='txtItemNo' value='" & Replace(FrontObject.removeZeros(dtEDIDtl.Rows(intLoop).Item("ItemNo"), 2), "'", "&#39;") & "' readonly class='InputNoBorder AncHomePage' style='cursor: pointer; width:75px' onclick='javascript:OpenItemEntry(" & intLoop & ")' />")
                Response.Write("<input type='hidden' name='hdItemID' id='hdItemID' value='" & dtEDIDtl.Rows(intLoop).Item("ItemID") & "' />")
                Response.Write("<input type='hidden' name='hdIsColor' id='hdIsColor' value='" & dtEDIDtl.Rows(intLoop).Item("IsColor") & "' />")
                Response.Write("<input type='text' id='txtItemNo2' name='txtItemNo2' value='' readonly style='width:0px;height:0px' onfocus='javascript:ItemSelected(" & intLoop & ")' />")
                Response.Write("<input type='hidden' name='hdProdID' id='hdProdID' value='' />")
                Response.Write("<input type='text' id='txtProdDescr' name='txtProdDescr' value='' readonly style='width:0px;height:0px' onfocus='javascript:ProductSelected(" & intLoop & ")' />")
                If intMode > 0 Then
                    Response.Write("<img style='CURSOR: pointer' onclick='OpenItemHelp(" & Chr(34) & "ITHELP" & Chr(34) & "," & intLoop & ", " & Chr(34) & "hdItemID" & Chr(34) & ", " & Chr(34) & "txtItemNo2" & Chr(34) & ")' alt='Select Item' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='5' />")
                    Response.Write("<span class='FourPX'>&nbsp;</span>")
                    Response.Write("<img style='CURSOR: pointer' onclick='OpenItemHelp(" & Chr(34) & "256" & Chr(34) & "," & intLoop & ", " & Chr(34) & "hdProdID" & Chr(34) & ", " & Chr(34) & "txtProdDescr" & Chr(34) & ")' alt='Add an Item' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/add.gif' name='imgHelp' TabIndex='5' />")
                End If
                Response.Write("</td>")

                ' Vendor Item Reference
                Response.Write("<td width='2%' align='left' valign='top' class='BorderRight BorderTopSilver questions XXSmall'>")
                Response.Write("<input type='text' id='txtVendorItemRef' name='txtVendorItemRef' maxlength='50' class='InputNoBorder' " & IIf(intMode > 0, "", "readonly") & " value='" & Replace(Trim(dtEDIDtl.Rows(intLoop).Item("VendorItemRef")), "'", "&#39;") & "' style='width: 80px" & IIf(Trim(strNewPOItemAnchor) <> "", ";cursor:pointer", "") & "' TabIndex='2' " & IIf(Trim(strNewPOItemAnchor) <> "", " onclick='" & strNewPOItemAnchor & "'", "") & " />")
                Response.Write("</td>")

                ' Barcode
                Response.Write("<td width='2%' align='left' valign='top' class='BorderRight BorderTopSilver questions XXSmall'>")
                Response.Write("<input type='text' id='txtBarcode' name='txtBarcode' maxlength='50' class='InputNoBorder' " & IIf(intMode > 0, "", "readonly") & " value='" & Replace(Trim(dtEDIDtl.Rows(intLoop).Item("Barcode")), "'", "&#39;") & "' style='width: 80px" & IIf(Trim(strNewPOItemAnchor) <> "", ";cursor:pointer", "") & "' TabIndex='2' " & IIf(Trim(strNewPOItemAnchor) <> "", " onclick='" & strNewPOItemAnchor & "'", "") & " />")
                Response.Write("</td>")

                If blnAttribute Then
                    ' Attribute
                    Response.Write("<td width='2%' align='left' valign='top' class='BorderRight BorderTopSilver questions XXSmall'>")
                    Response.Write("<input type='text' id='txtAttribute' name='txtAttribute' maxlength='100' class='InputNoBorder' readonly value='" & Replace(Trim(dtEDIDtl.Rows(intLoop).Item("Attribute")), "'", "&#39;") & "' style='width: 90px;' TabIndex='2' />")
                    Response.Write("</td>")
                End If

                ' Color
                Response.Write("<td rowspan='2' width='2%' noWrap align='left' valign='top' class='BorderRight BorderTopSilver questions XXSmall'>")
                Response.Write("<input type='text' id='txtColorName' name='txtColorName' value='" & Replace(Trim(dtEDIDtl.Rows(intLoop).Item("MasterColorName")), "'", "&#39;") & "' readonly class='InputNoBorder' style='width:75px" & IIf(dtEDIDtl.Rows(intLoop).Item("IsColor") = 1, "", ";visibility:hidden") & "" & IIf(Trim(strNewPOItemAnchor) <> "", ";cursor:pointer", "") & "' " & IIf(Trim(strNewPOItemAnchor) <> "", " onclick='" & strNewPOItemAnchor & "'", "") & " />")
                Response.Write("<input type='hidden' name='hdColorID' id='hdColorID' value='" & dtEDIDtl.Rows(intLoop).Item("ColorID") & "' />")
                If intMode > 0 Then
                    Response.Write("<img onclick='OpenItemHelp(" & Chr(34) & "252" & Chr(34) & "," & intLoop & ", " & Chr(34) & "hdColorID" & Chr(34) & ", " & Chr(34) & "txtColorName" & Chr(34) & ")' alt='Select Color' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgColorHelp' TabIndex='5' style='CURSOR: pointer" & IIf(dtEDIDtl.Rows(intLoop).Item("IsColor") = 1, "", ";visibility:hidden") & "' />")
                End If
                If Trim(dtEDIDtl.Rows(intLoop).Item("ColorName")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIDtl.Rows(intLoop).Item("ColorName") & "&nbsp;</span>")
                Response.Write("</td>")

                'Unit
                Response.Write("<td rowspan='2' width='2%' noWrap align='left' valign='top' class='BorderRight BorderTopSilver questions XXSmall'>")
                Response.Write("<input type='text' id='txtUnitName' name='txtUnitName' value='" & Replace(Trim(dtEDIDtl.Rows(intLoop).Item("MasterUnitName")), "'", "&#39;") & "' readonly class='InputNoBorder' style='width:50px" & IIf(Trim(strNewPOItemAnchor) <> "", ";cursor:pointer", "") & "' " & IIf(Trim(strNewPOItemAnchor) <> "", " onclick='" & strNewPOItemAnchor & "'", "") & " />")
                Response.Write("<input type='hidden' name='hdUnitID' id='hdUnitID' value='" & dtEDIDtl.Rows(intLoop).Item("UnitID") & "' />")
                If intMode > 0 Then
                    Response.Write("<img style='CURSOR: pointer' onclick='OpenItemHelp(" & Chr(34) & "269" & Chr(34) & "," & intLoop & ", " & Chr(34) & "hdUnitID" & Chr(34) & ", " & Chr(34) & "txtUnitName" & Chr(34) & ")' alt='Select Color' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='5' />")
                End If
                If Trim(dtEDIDtl.Rows(intLoop).Item("UnitName")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIDtl.Rows(intLoop).Item("UnitName") & "&nbsp;</span>")
                Response.Write("</td>")

                ' Order Qty
                Response.Write("<td rowspan='2' width='2%' " & IIf(iWorkType > 0, " title='SizeWise Breakup' style='cursor:pointer;' id='TDQTY_" & intLoop & "' name='TDQTY_" & intLoop & "'  onclick=javascript:toggleTable(" & intLoop & "); ", "") & "  noWrap align='right' valign='top' class='BorderRight BorderTopSilver XXSmall' >")

                If Trim(dtEDIHdr.Rows(0)("EDIProfileID")) = "DEL0000001" Then    'For Indian Inc on 29-Apr-2017 (Show actual MasterQty)
                    Response.Write("<input type='text' id='txtQty' name='txtQty' value='" & Format(dtEDIDtl.Rows(intLoop).Item("MasterQty"), "0") & "' " & IIf(intMode > 0, " onblur='javascript:checkNumeric(this,0)' ", " readonly ") & " class='InputNoBorder' style='width:50px; Text-Align:right" & IIf(Trim(strNewPOItemAnchor) <> "", ";cursor:pointer", "") & "' " & IIf(Trim(strNewPOItemAnchor) <> "", " onclick='" & strNewPOItemAnchor & "'", "") & " />")
                Else
                    Response.Write("<input type='text' id='txtQty' name='txtQty' value='" & Format(IIf(dtEDIDtl.Rows(intLoop).Item("MasterQty") <> 0, dtEDIDtl.Rows(intLoop).Item("MasterQty"), dtEDIDtl.Rows(intLoop).Item("Qty")), "0") & "' " & IIf(intMode > 0, " onblur='javascript:checkNumeric(this,0)' ", " readonly ") & " class='InputNoBorder' style='width:50px; Text-Align:right" & IIf(Trim(strNewPOItemAnchor) <> "", ";cursor:pointer", "") & "' " & IIf(Trim(strNewPOItemAnchor) <> "", " onclick='" & strNewPOItemAnchor & "'", "") & " />")
                End If

                If dtEDIDtl.Rows(intLoop).Item("Qty") <> 0 Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Format(dtEDIDtl.Rows(intLoop).Item("Qty"), "0") & "&nbsp;</span>")
                Response.Write("</td>")

                ' Shipped Qty
                Response.Write("<td rowspan='2' width='2%' noWrap align='right' valign='top' class='BorderRight BorderTopSilver questions XXSmall'>&nbsp;")
                Response.Write("</td>")

                ' Price
                Response.Write("<td rowspan='2' width='2%' noWrap align='right' valign='top' class='BorderRight BorderTopSilver questions XXSmall'>")
                Response.Write("<input type='text' id='txtPrice' name='txtPrice' value='" & Format(IIf(dtEDIDtl.Rows(intLoop).Item("MasterPrice") <> 0, dtEDIDtl.Rows(intLoop).Item("MasterPrice"), dtEDIDtl.Rows(intLoop).Item("Price")), "0.00##") & "' " & IIf(intMode > 0, " onblur='javascript:checkNumeric(this,0)' ", " readonly ") & " class='InputNoBorder' style='width:50px; Text-Align:right" & IIf(Trim(strNewPOItemAnchor) <> "", ";cursor:pointer", "") & "' " & IIf(Trim(strNewPOItemAnchor) <> "", " onclick='" & strNewPOItemAnchor & "'", "") & " />")
                If dtEDIDtl.Rows(intLoop).Item("Price") <> 0 Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Format(dtEDIDtl.Rows(intLoop).Item("Price"), "##,##0.00##") & "&nbsp;</span>")
                Response.Write("</td>")

                ' Retail Price
                Response.Write("<td rowspan='2' width='2%' noWrap align='right' valign='top' class='BorderRight BorderTopSilver questions XXSmall'>")
                Response.Write("<input type='text' id='txtLDP' name='txtLDP' value='" & Format(IIf(dtEDIDtl.Rows(intLoop).Item("MasterLDP") <> 0, dtEDIDtl.Rows(intLoop).Item("MasterLDP"), dtEDIDtl.Rows(intLoop).Item("LDP")), "0.00##") & "' " & IIf(intMode > 0, " onblur='javascript:checkNumeric(this,0)' ", " readonly ") & " class='InputNoBorder' style='width:50px; Text-Align:right" & IIf(Trim(strNewPOItemAnchor) <> "", ";cursor:pointer", "") & "' " & IIf(Trim(strNewPOItemAnchor) <> "", " onclick='" & strNewPOItemAnchor & "'", "") & " />")
                If dtEDIDtl.Rows(intLoop).Item("LDP") <> 0 Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Format(dtEDIDtl.Rows(intLoop).Item("LDP"), "##,##0.00##") & "&nbsp;</span>")
                Response.Write("</td>")

                ' Inner Pack Qty
                Response.Write("<td rowspan='2' width='2%' noWrap align='right' valign='top' class='BorderRight BorderTopSilver questions XXSmall'>")
                Response.Write("<input type='text' id='txtIPQty' name='txtIPQty' value='" & Format(IIf(dtEDIDtl.Rows(intLoop).Item("MasterIPQty") <> 0, dtEDIDtl.Rows(intLoop).Item("MasterIPQty"), dtEDIDtl.Rows(intLoop).Item("IPQty")), "0") & "' " & IIf(intMode > 0, " onblur='javascript:checkNumeric(this,0)' ", " readonly ") & " class='InputNoBorder' style='width:50px; Text-Align:right" & IIf(Trim(strNewPOItemAnchor) <> "", ";cursor:pointer", "") & "' " & IIf(Trim(strNewPOItemAnchor) <> "", " onclick='" & strNewPOItemAnchor & "'", "") & " />")
                If dtEDIDtl.Rows(intLoop).Item("IPQty") <> 0 Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Format(dtEDIDtl.Rows(intLoop).Item("IPQty"), "0") & "&nbsp;</span>")
                Response.Write("</td>")

                ' Masper Pack Qty
                Response.Write("<td rowspan='2' width='2%' noWrap align='right' valign='top' class='BorderRight BorderTopSilver questions XXSmall'>")
                Response.Write("<input type='text' id='txtOPQty' name='txtOPQty' value='" & Format(IIf(dtEDIDtl.Rows(intLoop).Item("MasterOPQty") <> 0, dtEDIDtl.Rows(intLoop).Item("MasterOPQty"), dtEDIDtl.Rows(intLoop).Item("OPQty")), "0") & "' " & IIf(intMode > 0, " onblur='javascript:checkNumeric(this,0)' ", " readonly ") & " class='InputNoBorder' style='width:50px; Text-Align:right" & IIf(Trim(strNewPOItemAnchor) <> "", ";cursor:pointer", "") & "' " & IIf(Trim(strNewPOItemAnchor) <> "", " onclick='" & strNewPOItemAnchor & "'", "") & " />")
                If dtEDIDtl.Rows(intLoop).Item("OPQty") <> 0 Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Format(dtEDIDtl.Rows(intLoop).Item("OPQty"), "0") & "&nbsp;</span>")
                Response.Write("</td>")

                If iWorkType > 0 Then
                    Response.Write("<td rowspan='2' width='2%' noWrap align='right' valign='top' class='BorderRight BorderTopSilver questions XXSmall'>")
                    Response.Write("<input type='text' id='txtCustComm' name='txtCustComm' value='" & Format(Val(dtEDIDtl.Rows(intLoop).Item("CustomerCommission")), "0") & "' " & IIf(intMode > 0, " onblur='javascript:checkNumeric(this,0)' ", " readonly ") & " class='InputNoBorder' style='width:50px; Text-Align:right" & IIf(Trim(strNewPOItemAnchor) <> "", ";cursor:pointer", "") & "' " & IIf(Trim(strNewPOItemAnchor) <> "", " onclick='" & strNewPOItemAnchor & "'", "") & " />")

                    Response.Write("<br /><span class='silver Bold'>&nbsp;" & Format(dtEDIDtl.Rows(intLoop).Item("MasterCustomerCommission"), "0") & "&nbsp;</span>")
                    Response.Write("<input type='hidden' id='hdCustComm' name='hdCustComm' value='" & Val(dtEDIDtl.Rows(intLoop).Item("MasterCustomerCommission")) & "' />")


                    Response.Write("</td>")

                    Response.Write("<td rowspan='2' width='2%' noWrap align='right' valign='top' class='BorderRight BorderTopSilver questions XXSmall'>")
                    Response.Write("<input type='text' id='txtVenComm' name='txtVenComm' value='" & Format(Val(dtEDIDtl.Rows(intLoop).Item("VendorCommission")), "0") & "' " & IIf(intMode > 0, " onblur='javascript:checkNumeric(this,0)' ", " readonly ") & " class='InputNoBorder' style='width:50px; Text-Align:right" & IIf(Trim(strNewPOItemAnchor) <> "", ";cursor:pointer", "") & "' " & IIf(Trim(strNewPOItemAnchor) <> "", " onclick='" & strNewPOItemAnchor & "'", "") & " />")
                    Response.Write("<br /><span class='silver Bold'>&nbsp;" & Format(dtEDIDtl.Rows(intLoop).Item("MasterVendorCommission"), "0") & "&nbsp;</span>")
                    Response.Write("<input type='hidden' id='hdVenComm' name='hdVenComm' value='" & Val(dtEDIDtl.Rows(intLoop).Item("MasterVendorCommission")) & "' />")
                    Response.Write("</td>")


                    If iWorkType > 2 Then
                        Response.Write("<td rowspan='2' width='2%' noWrap align='right' valign='top' class='BorderRight BorderTopSilver questions XXSmall'>")
                        Response.Write("<input type='text' id='txtAgentComm' name='txtAgentComm' value='" & Format(IIf(dtEDIDtl.Rows(intLoop).Item("MasterAgentCommission") <> 0, dtEDIDtl.Rows(intLoop).Item("MasterAgentCommission"), dtEDIDtl.Rows(intLoop).Item("AgentCommission")), "0") & "' " & IIf(intMode > 0, " onblur='javascript:checkNumeric(this,0)' ", " readonly ") & " class='InputNoBorder' style='width:50px; Text-Align:right" & IIf(Trim(strNewPOItemAnchor) <> "", ";cursor:pointer", "") & "' " & IIf(Trim(strNewPOItemAnchor) <> "", " onclick='" & strNewPOItemAnchor & "'", "") & " />")

                        Response.Write("<br /><span class='silver Bold'>&nbsp;" & Format(dtEDIDtl.Rows(intLoop).Item("MasterAgentCommission"), "0") & "&nbsp;</span>")
                        Response.Write("<input type='hidden' id='hdAgentComm' name='hdAgentComm' value='" & Val(dtEDIDtl.Rows(intLoop).Item("MasterAgentCommission")) & "' />")
                        Response.Write("</td>")
                    Else
                        Response.Write("<input type='hidden' id='txtAgentComm' name='txtAgentComm' value='" & Val(dtEDIDtl.Rows(intLoop).Item("AgentCommission")) & "' />")
                        Response.Write("<input type='hidden' id='hdAgentComm' name='hdAgentComm' value='" & Val(dtEDIDtl.Rows(intLoop).Item("MasterAgentCommission")) & "' />")
                    End If

                Else
                    Response.Write("<input type='hidden' id='txtCustComm' name='txtCustComm' value='" & Val(dtEDIDtl.Rows(intLoop).Item("CustomerCommission")) & "' />")
                    Response.Write("<input type='hidden' id='txtVenComm' name='txtVenComm' value='" & Val(dtEDIDtl.Rows(intLoop).Item("VendorCommission")) & "' />")
                    Response.Write("<input type='hidden' id='txtAgentComm' name='txtAgentComm' value='" & Val(dtEDIDtl.Rows(intLoop).Item("AgentCommission")) & "' />")
                    Response.Write("<input type='hidden' id='hdAgentComm' name='hdAgentComm' value='" & Val(dtEDIDtl.Rows(intLoop).Item("MasterAgentCommission")) & "' />")
                    Response.Write("<input type='hidden' id='hdVenComm' name='hdVenComm' value='" & Val(dtEDIDtl.Rows(intLoop).Item("MasterVendorCommission")) & "' />")
                    Response.Write("<input type='hidden' id='hdCustComm' name='hdCustComm' value='" & Val(dtEDIDtl.Rows(intLoop).Item("MasterCustomerCommission")) & "' />")
                End If


                ' Delivery Date
                Response.Write("<td rowspan='2' width='2%' noWrap align='left' valign='top' class='BorderRight BorderTopSilver questions XXSmall'>")
                Response.Write("<input id='txtDeliveryDt' name='txtDeliveryDt' type='text' value='" & CommonFxn.DateCheck.DateToString(IIf(IsDBNull(dtEDIDtl.Rows(intLoop).Item("MasterDeliveryDt")), dtEDIDtl.Rows(intLoop).Item("DeliveryDt"), dtEDIDtl.Rows(intLoop).Item("MasterDeliveryDt")), intDtFormat) & "' " & IIf(intMode > 0, " onblur='CopyDeliveryDate(" & intLoop & ")' ", " readOnly ") & " class='InputBorder' style='width:90px" & IIf(Trim(strNewPOItemAnchor) <> "", ";cursor:pointer", "") & "' TabIndex='3' " & IIf(Trim(strNewPOItemAnchor) <> "", " onclick='" & strNewPOItemAnchor & "'", "") & " />")
                If intMode > 0 Then
                    Response.Write("<img style='CURSOR: pointer' onclick='OpenItemHelp(" & Chr(34) & "DATE" & Chr(34) & "," & intLoop & ", " & Chr(34) & "txtDeliveryDt" & Chr(34) & ", " & Chr(34) & "txtDeliveryDt" & Chr(34) & ")' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/DateTime.gif' name='imgHelp' />")
                End If
                If Not IsDBNull(dtEDIDtl.Rows(intLoop).Item("DeliveryDt")) Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & CommonFxn.DateCheck.DateToString(dtEDIDtl.Rows(intLoop).Item("DeliveryDt"), intDtFormat, True, True) & "&nbsp;</span>")
                Response.Write("</td>")

                ' Confirmed Delivery Date
                Response.Write("<td rowspan='2' width='2%' noWrap align='left' valign='top' class='BorderRight BorderTopSilver questions XXSmall'>")
                Response.Write("<input id='txtConfirmDelDt' name='txtConfirmDelDt' type='text' value='" & CommonFxn.DateCheck.DateToString(IIf(IsDBNull(dtEDIDtl.Rows(intLoop).Item("MasterConfirmDelDt")), dtEDIDtl.Rows(intLoop).Item("ConfirmDelDt"), dtEDIDtl.Rows(intLoop).Item("MasterConfirmDelDt")), intDtFormat) & "' " & IIf(intMode > 0, " onblur='CalcExFactory(" & intLoop & ")' ", " readOnly ") & " class='InputBorder' style='width:90px" & IIf(Trim(strNewPOItemAnchor) <> "", ";cursor:pointer", "") & "' TabIndex='3' " & IIf(Trim(strNewPOItemAnchor) <> "", " onclick='" & strNewPOItemAnchor & "'", "") & " />")
                If intMode > 0 Then
                    Response.Write("<img style='CURSOR: pointer' onclick='OpenItemHelp(" & Chr(34) & "DATE" & Chr(34) & "," & intLoop & ", " & Chr(34) & "txtConfirmDelDt" & Chr(34) & ", " & Chr(34) & "txtConfirmDelDt" & Chr(34) & ")' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/DateTime.gif' name='imgHelp' />")
                End If
                If Not IsDBNull(dtEDIDtl.Rows(intLoop).Item("ConfirmDelDt")) Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & CommonFxn.DateCheck.DateToString(dtEDIDtl.Rows(intLoop).Item("ConfirmDelDt"), intDtFormat, True, True) & "&nbsp;</span>")
                Response.Write("</td>")

                ' Ex-Factory Date
                Response.Write("<td rowspan='2' width='2%' noWrap align='left' valign='top' class='BorderRight BorderTopSilver questions XXSmall'>")
                Response.Write("<input id='txtExFactory' name='txtExFactory' type='text' value='" & CommonFxn.DateCheck.DateToString(IIf(IsDBNull(dtEDIDtl.Rows(intLoop).Item("MasterExFactory")), dtEDIDtl.Rows(intLoop).Item("ExFactory"), dtEDIDtl.Rows(intLoop).Item("MasterExFactory")), intDtFormat) & "' " & IIf(intMode > 0, " onblur='checkDate(this," & intDtFormat & ",0)' ", " readOnly ") & " class='InputBorder' style='width:90px" & IIf(Trim(strNewPOItemAnchor) <> "", ";cursor:pointer", "") & "' TabIndex='3' " & IIf(Trim(strNewPOItemAnchor) <> "", " onclick='" & strNewPOItemAnchor & "'", "") & " />")
                If intMode > 0 Then
                    Response.Write("<img style='CURSOR: pointer' onclick='OpenItemHelp(" & Chr(34) & "DATE" & Chr(34) & "," & intLoop & ", " & Chr(34) & "txtExFactory" & Chr(34) & ", " & Chr(34) & "txtExFactory" & Chr(34) & ")' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/DateTime.gif' name='imgHelp' />")
                End If
                If Not IsDBNull(dtEDIDtl.Rows(intLoop).Item("ExFactory")) Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & CommonFxn.DateCheck.DateToString(dtEDIDtl.Rows(intLoop).Item("ExFactory"), intDtFormat, True, True) & "&nbsp;</span>")
                Response.Write("</td>")

                ' '' Extended Delivery Date
                ''Response.Write("<td rowspan='2' width='2%' noWrap align='left' valign='top' class='BorderRight BorderTopSilver questions XXSmall'>")
                ''Response.Write("<input id='txtExtendedDt' name='txtExtendedDt' type='text' value='" & CommonFxn.DateCheck.DateToString(IIf(IsDBNull(dtEDIDtl.Rows(intLoop).Item("MasterExtendedDt")), dtEDIDtl.Rows(intLoop).Item("ExtendedDt"), dtEDIDtl.Rows(intLoop).Item("MasterExtendedDt")), intDtFormat) & "' " & IIf(intMode > 0, " onblur='checkDate(this," & intDtFormat & ",0)' ", " readOnly ") & " class='InputBorder' style='width:90px" & IIf(Trim(strNewPOItemAnchor) <> "", ";cursor:pointer", "") & "' TabIndex='3' " & IIf(Trim(strNewPOItemAnchor) <> "", " onclick='" & strNewPOItemAnchor & "'", "") & " />")
                ''If intMode > 0 Then
                ''    Response.Write("<img style='CURSOR: pointer' onclick='OpenItemHelp(" & Chr(34) & "DATE" & Chr(34) & "," & intLoop & ", " & Chr(34) & "txtExtendedDt" & Chr(34) & ", " & Chr(34) & "txtExtendedDt" & Chr(34) & ")' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/DateTime.gif' name='imgHelp' />")
                ''End If
                ''If Not IsDBNull(dtEDIDtl.Rows(intLoop).Item("ExtendedDt")) Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & CommonFxn.DateCheck.DateToString(dtEDIDtl.Rows(intLoop).Item("ExtendedDt"), intDtFormat, True, True) & "&nbsp;</span>")
                ''Response.Write("</td>")

                ' '' In DC Date
                ''Response.Write("<td rowspan='2' width='2%' noWrap align='left' valign='top' class='BorderRight BorderTopSilver questions XXSmall'>")
                ''Response.Write("<input id='txtInDCDate' name='txtInDCDate' type='text' value='" & CommonFxn.DateCheck.DateToString(IIf(IsDBNull(dtEDIDtl.Rows(intLoop).Item("MasterInDCDate")), dtEDIDtl.Rows(intLoop).Item("InDCDate"), dtEDIDtl.Rows(intLoop).Item("MasterInDCDate")), intDtFormat) & "' " & IIf(intMode > 0, " onblur='checkDate(this," & intDtFormat & ",0)' ", " readOnly ") & " class='InputBorder' style='width:90px" & IIf(Trim(strNewPOItemAnchor) <> "", ";cursor:pointer", "") & "' TabIndex='3' " & IIf(Trim(strNewPOItemAnchor) <> "", " onclick='" & strNewPOItemAnchor & "'", "") & " />")
                ''If intMode > 0 Then
                ''    Response.Write("<img style='CURSOR: pointer' onclick='OpenItemHelp(" & Chr(34) & "DATE" & Chr(34) & "," & intLoop & ", " & Chr(34) & "txtInDCDate" & Chr(34) & ", " & Chr(34) & "txtInDCDate" & Chr(34) & ")' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/DateTime.gif' name='imgHelp' />")
                ''End If
                ''If Not IsDBNull(dtEDIDtl.Rows(intLoop).Item("InDCDate")) Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & CommonFxn.DateCheck.DateToString(dtEDIDtl.Rows(intLoop).Item("InDCDate"), intDtFormat, True, True) & "&nbsp;</span>")
                ''Response.Write("</td>")

                ' '' In Store Date
                ''Response.Write("<td rowspan='2' width='2%' noWrap align='left' valign='top' class='BorderRight BorderTopSilver questions XXSmall'>")
                ''Response.Write("<input id='txtInStoreDate' name='txtInStoreDate' type='text' value='" & CommonFxn.DateCheck.DateToString(IIf(IsDBNull(dtEDIDtl.Rows(intLoop).Item("MasterInStoreDate")), dtEDIDtl.Rows(intLoop).Item("InStoreDate"), dtEDIDtl.Rows(intLoop).Item("MasterInStoreDate")), intDtFormat) & "' " & IIf(intMode > 0, " onblur='checkDate(this," & intDtFormat & ",0)' ", " readOnly ") & " class='InputBorder' style='width:90px" & IIf(Trim(strNewPOItemAnchor) <> "", ";cursor:pointer", "") & "' TabIndex='3' " & IIf(Trim(strNewPOItemAnchor) <> "", " onclick='" & strNewPOItemAnchor & "'", "") & " />")
                ''If intMode > 0 Then
                ''    Response.Write("<img style='CURSOR: pointer' onclick='OpenItemHelp(" & Chr(34) & "DATE" & Chr(34) & "," & intLoop & ", " & Chr(34) & "txtInStoreDate" & Chr(34) & ", " & Chr(34) & "txtInStoreDate" & Chr(34) & ")' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/DateTime.gif' name='imgHelp' />")
                ''End If
                ''If Not IsDBNull(dtEDIDtl.Rows(intLoop).Item("InStoreDate")) Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & CommonFxn.DateCheck.DateToString(dtEDIDtl.Rows(intLoop).Item("InStoreDate"), intDtFormat, True, True) & "&nbsp;</span>")
                ''Response.Write("</td>")

                ' Ship Via
                Response.Write("<td rowspan='2' width='2%' noWrap align='left' valign='top' class='BorderRight BorderTopSilver questions XXSmall'>")
                Response.Write("<input type='text' id='txtShipModeName' name='txtShipModeName' value='" & Replace(Trim(dtEDIDtl.Rows(intLoop).Item("MasterShipModeName")), "'", "&#39;") & "' readonly class='InputNoBorder' style='width:50px" & IIf(Trim(strNewPOItemAnchor) <> "", ";cursor:pointer", "") & "' " & IIf(Trim(strNewPOItemAnchor) <> "", " onclick='" & strNewPOItemAnchor & "'", "") & " />")
                Response.Write("<input type='hidden' name='hdShipModeID' id='hdShipModeID' value='" & dtEDIDtl.Rows(intLoop).Item("ShipModeID") & "' />")
                If intMode > 0 Then
                    Response.Write("<img style='CURSOR: pointer' onclick='OpenItemHelp(" & Chr(34) & "225" & Chr(34) & "," & intLoop & ", " & Chr(34) & "hdShipModeID" & Chr(34) & ", " & Chr(34) & "txtShipModeName" & Chr(34) & ")' alt='Select Color' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='5' />")
                End If
                If Trim(dtEDIDtl.Rows(intLoop).Item("ShipModeName")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIDtl.Rows(intLoop).Item("ShipModeName") & "&nbsp;</span>")
                Response.Write("</td>")

                ' Port of Loading
                Response.Write("<td rowspan='2' width='2%' noWrap align='left' valign='top' class='BorderRight BorderTopSilver questions XXSmall'>")
                Response.Write("<input type='text' id='txtPortofLoadingName' name='txtPortofLoadingName' value='" & Replace(Trim(dtEDIDtl.Rows(intLoop).Item("MasterPortofLoadingName")), "'", "&#39;") & "' readonly class='InputNoBorder' style='width:75px" & IIf(Trim(strNewPOItemAnchor) <> "", ";cursor:pointer", "") & "' " & IIf(Trim(strNewPOItemAnchor) <> "", " onclick='" & strNewPOItemAnchor & "'", "") & " />")
                Response.Write("<input type='hidden' name='hdPortofLoadingID' id='hdPortofLoadingID' value='" & dtEDIDtl.Rows(intLoop).Item("PortofLoadingID") & "' />")
                If intMode > 0 Then
                    Response.Write("<img style='CURSOR: pointer' onclick='OpenItemHelp(" & Chr(34) & "240" & Chr(34) & "," & intLoop & ", " & Chr(34) & "hdPortofLoadingID" & Chr(34) & ", " & Chr(34) & "txtPortofLoadingName" & Chr(34) & ")' alt='Select Color' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='5' />")
                End If
                If Trim(dtEDIDtl.Rows(intLoop).Item("PortofLoadingName")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIDtl.Rows(intLoop).Item("PortofLoadingName") & "&nbsp;</span>")
                Response.Write("</td>")

                ' Port of Discharge
                Response.Write("<td rowspan='2' width='2%' noWrap align='left' valign='top' class='BorderRight BorderTopSilver questions XXSmall'>")
                Response.Write("<input type='text' id='txtPortofDischargeName' name='txtPortofDischargeName' value='" & Replace(Trim(dtEDIDtl.Rows(intLoop).Item("MasterPortofDischargeName")), "'", "&#39;") & "' readonly class='InputNoBorder' style='width:75px" & IIf(Trim(strNewPOItemAnchor) <> "", ";cursor:pointer", "") & "' " & IIf(Trim(strNewPOItemAnchor) <> "", " onclick='" & strNewPOItemAnchor & "'", "") & " />")
                Response.Write("<input type='text' id='txtPortofDischargeName2' name='txtPortofDischargeName2' value='' readonly style='width:0px;height:0px' onfocus='javascript:PortofDischargeSelected(" & intLoop & ")' />")
                Response.Write("<input type='hidden' name='hdPortofDischargeID' id='hdPortofDischargeID' value='" & dtEDIDtl.Rows(intLoop).Item("PortofDischargeID") & "' />")
                If intMode > 0 Then
                    Response.Write("<img style='CURSOR: pointer' onclick='OpenItemHelp(" & Chr(34) & "240" & Chr(34) & "," & intLoop & ", " & Chr(34) & "hdPortofDischargeID" & Chr(34) & ", " & Chr(34) & "txtPortofDischargeName2" & Chr(34) & ")' alt='Select Color' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='5' />")
                End If
                If Trim(dtEDIDtl.Rows(intLoop).Item("PortofDischargeName")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIDtl.Rows(intLoop).Item("PortofDischargeName") & "&nbsp;</span>")
                Response.Write("</td>")

                ' Final Destination
                Response.Write("<td rowspan='2' width='2%' noWrap align='left' valign='top' class='BorderRight BorderTopSilver questions XXSmall'>")
                Response.Write("<input type='text' id='txtDestination' name='txtDestination' value='" & Replace(IIf(Trim(dtEDIDtl.Rows(intLoop).Item("MasterDestination")) <> "", dtEDIDtl.Rows(intLoop).Item("MasterDestination"), dtEDIDtl.Rows(intLoop).Item("Destination")), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputNoBorder' style='width:75px" & IIf(Trim(strNewPOItemAnchor) <> "", ";cursor:pointer", "") & "' " & IIf(Trim(strNewPOItemAnchor) <> "", " onclick='" & strNewPOItemAnchor & "'", "") & " />")
                If Trim(dtEDIDtl.Rows(intLoop).Item("Destination")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIDtl.Rows(intLoop).Item("Destination")) & "&nbsp;</span>")
                Response.Write("</td>")

                ' Status
                Response.Write("<td rowspan='2' width='2%' noWrap align='left' valign='top' class='BorderRight BorderTopSilver questions XXSmall'>")
                Response.Write("<input type='hidden' name='hdStatus" & intLoop & "' id='hdStatus" & intLoop & "' value='" & intMasterStatus & "' />")
                strValue = "javascript:SelectStatusRadio(" & intLoop & ", " & Chr(34) & "20" & Chr(34) & ")"
                Response.Write("&nbsp;<input type=radio name='rdStatus" & intLoop & "' id='rdStatus" & intLoop & "' value='20' " & IIf(intMasterStatus < 50, " checked ", "") & " onclick='" & strValue & "' " & IIf(intMode > 0, "", " disabled ") & " />")
                Response.Write("<a class='questext Italic' href='" & strValue & "' />Open</a><br />")
                strValue = "javascript:SelectStatusRadio(" & intLoop & ", " & Chr(34) & "50" & Chr(34) & ")"
                Response.Write("&nbsp;<input type=radio name='rdStatus" & intLoop & "' id='rdStatus" & intLoop & "' value='50' " & IIf(intMasterStatus >= 50, " checked ", "") & " onclick='" & strValue & "' " & IIf(intMode > 0, "", " disabled ") & " />")
                Response.Write("<a class='questext Italic' href='" & strValue & "' />Cancel</a>")
                If Trim(dtEDIDtl.Rows(intLoop).Item("StatusName")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & Trim(dtEDIDtl.Rows(intLoop).Item("StatusName")) & "&nbsp;</span>")
                Response.Write("</td>")

                ' Action
                Response.Write("<td rowspan='2' width='2%' noWrap align='left' valign='top' class='BorderRightSilver BorderTopSilver questions XXSmall'>")
                Response.Write("<input type='hidden' name='hdAction" & intLoop & "' id='hdAction" & intLoop & "' value='" & strUserAction & "' />")
                If drPO.Length < 1 Then
                    strValue = "javascript:SelectActionRadio(" & intLoop & ", " & Chr(34) & "ADD" & Chr(34) & ")"
                    Response.Write("&nbsp;<input type=radio name='rdAction" & intLoop & "' id='rdAction" & intLoop & "' value='ADD' " & IIf(strUserAction <> "SKIP", " checked ", "") & " onclick='" & strValue & "' " & IIf(intMode > 0, "", " disabled ") & " />")
                    Response.Write("<a class='questext Italic' href='" & strValue & "' />Add</a><br />")
                End If
                strValue = "javascript:SelectActionRadio(" & intLoop & ", " & Chr(34) & "SKIP" & Chr(34) & ")"
                Response.Write("&nbsp;<input type=radio name='rdAction" & intLoop & "' id='rdAction" & intLoop & "' value='SKIP' " & IIf(strUserAction = "SKIP", " checked ", "") & " onclick='" & strValue & "' " & IIf(intMode > 0, "", " disabled ") & " />")
                Response.Write("<a class='questext Italic' href='" & strValue & "' />Skip</a>")
                Response.Write("&nbsp;</td>")

                Response.Write("</tr>")
                ' ----------------------------------------------------------------------------

                ' ------ Row 2 ---------------------------------------------------------------
                Response.Write("<tr>")
                'Item Description
                Response.Write("<td colspan='" & 4 + IIf(blnAttribute, 1, 0) & "' align='left' valign='top' class='BorderRight BorderTop questions XXSmall'>")
                Response.Write("<input type='text' id='txtItemDescr' name='txtItemDescr' class='InputNoBorder' readonly value='" & Replace(Trim(dtEDIDtl.Rows(intLoop).Item("ItemDescr")), "'", "&#39;") & "' style='width: 100%' TabIndex='2' />")
                Response.Write("<input type='hidden' id='hdCustomerItemDescr' name='hdCustomerItemDescr' value='" & Replace(Trim(dtEDIDtl.Rows(intLoop).Item("CustomerItemDescr")), "'", "&#39;") & "' />")
                If Trim(dtEDIDtl.Rows(intLoop).Item("CustomerItemDescr")) <> "" Then Response.Write("<br /><span class='silver Bold'>&nbsp;" & dtEDIDtl.Rows(intLoop).Item("CustomerItemDescr") & "&nbsp;</span>")
                Response.Write("</td>")

                Response.Write("</tr>")
                ' ----------------------------------------------------------------------------


                ' ------ Existing PO ---------------------------------------------------------
                For intLoop2 = 0 To drPO.Length - 1
                    DisplayPOItem(drPO(intLoop2), 0, strUserAction, intLoop)
                    drPO(intLoop2).Item("IsMapped") = 1
                Next
                ' ----------------------------------------------------------------------------
                If iWorkType > 0 Then
                    Response.Write(POItemSizeBreakup(dtEDIDtl.Rows(intLoop), intLoop))
                End If
            Next

            ' ------ Existing PO ---------------------------------------------------------
            drPO = dtPODtl.Select("IsMapped=0")
            If drPO.Length > 0 Then
                Response.Write("<tr><td colspan='22' class='questions Bold SmallCaps Bold BorderTopSilver BorderLeftSilver BorderRightSilver yellow'>&nbsp;Item(s) in Purchase Order, but not in EDI Data&nbsp;</td></tr>")
            End If
            For intLoop2 = 0 To drPO.Length - 1
                DisplayPOItem(drPO(intLoop2), intLoop2 + 1)
            Next
            ' ----------------------------------------------------------------------------

            ' ------ Format Footer -------------------------------------------------------
            Response.Write("<tr><td colspan='" & 22 + IIf(blnAttribute, 1, 0) & "' class='NinePX BorderTopSilver'>&nbsp;</td></tr>")
            Response.Write("</table>")
            ' ----------------------------------------------------------------------------

        End Sub
        Private Sub DisplayPOItem(ByRef drPO As DataRow, ByVal intAction As Int16, Optional ByVal strPOItemHdrID As String = "", Optional ByVal intLoop As Int16 = 0)
            Dim strPOAnchor, strValue As String

            strPOAnchor = "<a class='Green' href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & Trim(drPO.Item("POID")) & Chr(34) & "," & Chr(34) & Trim(drPO.Item("pRowID")) & Chr(34) & ")'>"
            ' ------ Row 1 ---------------------------------------------------------------
            Response.Write("<tr>")

            ' Sr No.
            If intAction > 0 Then
                Response.Write("<td width='1%' rowspan='2' align='right' valign='top' class='BorderLeftSilver BorderRight BorderTop XXSmall'>&nbsp;" & Format(intAction, "0") & ".&nbsp;</td>")
            End If

            ' Customer Item Reference
            Response.Write("<td width='2%' align='left' valign='top' class='BorderRight BorderTop Green XXSmall'>")
            Response.Write("&nbsp;" & strPOAnchor & "" & Trim(drPO.Item("CustomerItemRef")) & "</a>&nbsp;</td>")

            ' Item Code
            Response.Write("<td width='2%' noWrap align='left' valign='top' class='BorderRight BorderTop Green XXSmall'>")
            Response.Write("&nbsp;" & strPOAnchor & "" & FrontObject.removeZeros(drPO.Item("ItemNo")) & "</a>&nbsp;</td>")

            ' Vendor Item Reference
            Response.Write("<td width='2%' align='left' valign='top' class='BorderRight BorderTop Green XXSmall'>")
            Response.Write("&nbsp;" & strPOAnchor & "" & strPOAnchor & "" & Trim(drPO.Item("VendorItemRef")) & "</a>&nbsp;</td>")

            ' Barcode
            Response.Write("<td width='2%' align='left' valign='top' class='BorderRight BorderTop Green XXSmall'>")
            Response.Write("&nbsp;" & strPOAnchor & "" & Trim(drPO.Item("Barcode")) & "</a>&nbsp;</td>")

            ' Color
            Response.Write("<td rowspan='2' width='2%' noWrap align='left' valign='top' class='BorderRight BorderTop Green XXSmall'>")
            Response.Write("&nbsp;" & strPOAnchor & "" & strPOAnchor & "" & Trim(drPO.Item("ColorName")) & "</a>&nbsp;</td>")

            ' Unit
            Response.Write("<td rowspan='2' width='2%' noWrap align='left' valign='top' class='BorderRight BorderTop Green XXSmall'>")
            Response.Write("&nbsp;" & strPOAnchor & "" & drPO.Item("UnitName") & "</a>&nbsp;</td>")

            ' Order Qty
            Response.Write("<td rowspan='2' width='2%' noWrap align='right' valign='top' class='BorderRight BorderTop Green XXSmall'>")
            If drPO.Item("Qty") > 0 Then Response.Write("&nbsp;" & strPOAnchor & "" & Format(drPO.Item("Qty"), "0") & "</a>")
            Response.Write("&nbsp;</td>")

            ' Shipped Qty
            Response.Write("<td rowspan='2' width='2%' noWrap align='right' valign='top' class='BorderRight BorderTop Green XXSmall'>&nbsp;")
            If drPO.Item("ShippedQty") > 0 Then Response.Write("&nbsp;" & strPOAnchor & "" & Format(drPO.Item("ShippedQty"), "0") & "</a>")
            Response.Write("&nbsp;</td>")

            ' Price
            Response.Write("<td rowspan='2' width='2%' noWrap align='right' valign='top' class='BorderRight BorderTop Green XXSmall'>")
            If drPO.Item("Price") > 0 Then Response.Write("&nbsp;" & strPOAnchor & "" & Format(drPO.Item("Price"), "##,##0.00##") & "</a>")
            Response.Write("&nbsp;</td>")

            ' Retail Price
            Response.Write("<td rowspan='2' width='2%' noWrap align='right' valign='top' class='BorderRight BorderTop Green XXSmall'>")
            If drPO.Item("LDP") > 0 Then Response.Write("&nbsp;" & strPOAnchor & "" & Format(drPO.Item("LDP"), "##,##0.00##") & "</a>")
            Response.Write("&nbsp;</td>")

            ' Inner Pack Qty
            Response.Write("<td rowspan='2' width='2%' noWrap align='right' valign='top' class='BorderRight BorderTop Green XXSmall'>")
            If drPO.Item("IPQty") > 0 Then Response.Write("&nbsp;" & strPOAnchor & "" & Format(drPO.Item("IPQty"), "0") & "</a>")
            Response.Write("&nbsp;</td>")

            ' Masper Pack Qty
            Response.Write("<td rowspan='2' width='2%' noWrap align='right' valign='top' class='BorderRight BorderTop Green XXSmall'>")
            If drPO.Item("OPQty") > 0 Then Response.Write("&nbsp;" & strPOAnchor & "" & Format(drPO.Item("OPQty"), "0") & "</a>")
            Response.Write("&nbsp;</td>")

            ' Delivery Date
            Response.Write("<td rowspan='2' width='2%' noWrap align='left' valign='top' class='BorderRight BorderTop Green XXSmall'>")
            Response.Write("&nbsp;" & strPOAnchor & "" & CommonFxn.DateCheck.DateToString(drPO.Item("DeliveryDt"), intDtFormat, True, True) & "</a>&nbsp;</td>")

            ' Confirmed Delivery Date
            Response.Write("<td rowspan='2' width='2%' noWrap align='left' valign='top' class='BorderRight BorderTop Green XXSmall'>")
            Response.Write("&nbsp;" & strPOAnchor & "")
            If Not IsDBNull(drPO.Item("ExtendedDt")) Then
                Response.Write("" & FrontObject.ConvertInt2String(drPO.Item("NoOfExtension")) & ":&nbsp;")
                Response.Write(CommonFxn.DateCheck.DateToString(drPO.Item("ExtendedDt"), intDtFormat, True, True))
            Else
                Response.Write(CommonFxn.DateCheck.DateToString(drPO.Item("ConfirmDelDt"), intDtFormat, True, True))
            End If
            Response.Write("</a>&nbsp;</td>")

            ' Ex-Factory Date
            Response.Write("<td rowspan='2' width='2%' noWrap align='left' valign='top' class='BorderRight BorderTop Green XXSmall'>")
            Response.Write("&nbsp;" & strPOAnchor & "" & CommonFxn.DateCheck.DateToString(drPO.Item("ExFactory"), intDtFormat, True, True) & "</a>&nbsp;</td>")

            ' '' Extended Delivery Date
            ''Response.Write("<td rowspan='2' width='2%' noWrap align='left' valign='top' class='BorderRight BorderTop Green XXSmall'>")
            ''Response.Write("&nbsp;" & strPOAnchor & "" & CommonFxn.DateCheck.DateToString(drPO.Item("ExtendedDt"), intDtFormat, True, True) & "</a>&nbsp;</td>")

            ' '' In DC Date
            ''Response.Write("<td rowspan='2' width='2%' noWrap align='left' valign='top' class='BorderRight BorderTop Green XXSmall'>")
            ''Response.Write("&nbsp;" & strPOAnchor & "" & CommonFxn.DateCheck.DateToString(drPO.Item("InDCDate"), intDtFormat, True, True) & "</a>&nbsp;</td>")

            ' '' In Store Date
            ''Response.Write("<td rowspan='2' width='2%' noWrap align='left' valign='top' class='BorderRight BorderTop Green XXSmall'>")
            ''Response.Write("&nbsp;" & strPOAnchor & "" & CommonFxn.DateCheck.DateToString(drPO.Item("InStoreDate"), intDtFormat, True, True) & "</a>&nbsp;</td>")

            ' Ship Via
            Response.Write("<td rowspan='2' width='2%' noWrap align='left' valign='top' class='BorderRight BorderTop Green XXSmall'>")
            Response.Write("&nbsp;" & strPOAnchor & "" & drPO.Item("ShipModeName") & "</a>&nbsp;</td>")

            ' Port of Loading
            Response.Write("<td rowspan='2' width='2%' noWrap align='left' valign='top' class='BorderRight BorderTop Green XXSmall'>")
            Response.Write("&nbsp;" & strPOAnchor & "" & drPO.Item("PortofLoadingName") & "</a>&nbsp;</td>")

            ' Port of Discharge
            Response.Write("<td rowspan='2' width='2%' noWrap align='left' valign='top' class='BorderRight BorderTop Green XXSmall'>")
            Response.Write("&nbsp;" & strPOAnchor & "" & drPO.Item("PortofDischargeName") & "</a>&nbsp;</td>")

            ' Final Destination
            Response.Write("<td rowspan='2' width='2%' noWrap align='left' valign='top' class='BorderRight BorderTop Green XXSmall'>")
            Response.Write("&nbsp;" & strPOAnchor & "" & Trim(drPO.Item("Destination")) & "</a>&nbsp;</td>")

            ' Status
            strValue = IIf(drPO.Item("Status") = "65", "Closed", IIf(drPO.Item("Status") = "50", "Cancel", IIf(drPO.Item("Status") = "20", "On Hold", "Open")))
            Response.Write("<td rowspan='2' width='2%' noWrap align='left' valign='top' class='BorderRight BorderTop Green XXSmall'>")
            Response.Write("&nbsp;" & strPOAnchor & "" & Trim(strValue) & "</a>&nbsp;</td>")

            ' Action
            Response.Write("<td rowspan='2' width='2%' noWrap align='left' valign='top' class='BorderRightSilver BorderTop'>")
            If intAction > 0 Then
                Response.Write("&nbsp;<span class='questions Italic'>Skip</span>")
            Else
                strValue = "javascript:SelectActionRadio(" & intLoop & ", " & Chr(34) & drPO.Item("pRowID") & Chr(34) & ")"
                Response.Write("&nbsp;<input type=radio name='rdAction" & intLoop & "' id='rdAction" & intLoop & "' value='" & drPO.Item("pRowID") & "' " & IIf(drPO.Item("pRowID") = strPOItemHdrID, " checked ", "") & " onclick='" & strValue & "' " & IIf(intMode > 0, "", " disabled ") & " />")
                Response.Write("<a class='questext Italic' href='" & strValue & "' />Update</a>")
            End If
            Response.Write("&nbsp;</td>")

            Response.Write("</tr>")
            ' ----------------------------------------------------------------------------

            ' ------ Row 2 ---------------------------------------------------------------
            Response.Write("<tr>")
            'Item Description
            Response.Write("<td colspan='4' align='left' valign='top' class='BorderRight BorderTop XXSmall'>")
            Response.Write("&nbsp;" & strPOAnchor & "" & Trim(drPO.Item("CustomerItemDescr")) & "</a>&nbsp;</td>")
            Response.Write("</tr>")
            ' ----------------------------------------------------------------------------
        End Sub
#End Region

#End Region

#Region " Save Data "
        Private Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            If Not SaveEDIDetails() Then Exit Sub

            LoadDataTables()
            intCloseMe = 0 : intRefresh = 1
        End Sub
        Private Function SaveEDIDetails() As Boolean
            Dim blnHdrDirty, blnItemDirty As Boolean

            ' -- Get Data from Forms to DataTables ------------------------------------
            blnHdrDirty = GetPOHeader()
            blnItemDirty = GetItemDetails()
            ' -------------------------------------------------------------------------

            ' -- Server-side Validation -----------------------------------------------
            '       - None -
            ' -------------------------------------------------------------------------

            ' == Save Data ==========================================================================
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Return False
            End If

            ' -- Save EDI Header ------------------------------------------------------
            If blnHdrDirty Then
                strQry = " Update EDIImportFileData0 Set " & _
                    " CompanyID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("CompanyID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("CompanyID") & "'") & ", " & _
                    " ContainerID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("ContainerID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("ContainerID") & "'") & ", " & _
                    " ForwarderID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("ForwarderID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("ForwarderID") & "'") & ", " & _
                     " NotifyID1 = " & IIf(Trim(dtEDIHdr.Rows(0).Item("NotifyID1")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("NotifyID1") & "'") & ", " & _
                      " NotifyID2 = " & IIf(Trim(dtEDIHdr.Rows(0).Item("NotifyID2")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("NotifyID2") & "'") & ", " & _
                       " WareHouse = " & IIf(Trim(dtEDIHdr.Rows(0).Item("WareHouse")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("WareHouse") & "'") & ", " & _
                        " AgentID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("AgentID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("AgentID") & "'") & ", " & _
                         " PaymentModeID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("advPayment_ID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("advPayment_ID") & "'") & ", " & _
                          " WeightUnit = " & Val(dtEDIHdr.Rows(0).Item("WeightUnit")) & ", " & _
                           " CBM = " & Val(dtEDIHdr.Rows(0).Item("CBM")) & ", " & _
                            " Weight = " & Val(dtEDIHdr.Rows(0).Item("Weight")) & ", " & _
                             " Freight = " & Val(dtEDIHdr.Rows(0).Item("vFreight")) & ", " & _
                    " FreightType = " & Val(dtEDIHdr.Rows(0).Item("FOBFreight")) & ", " & _
                     " Insurance = " & Val(dtEDIHdr.Rows(0).Item("vInsurance")) & ", " & _
                      " InsuranceType = " & Val(dtEDIHdr.Rows(0).Item("FOBInsurance")) & ", " & _
                       " Duty = " & Val(dtEDIHdr.Rows(0).Item("vDuty")) & ", " & _
                        " DutyType = " & Val(dtEDIHdr.Rows(0).Item("FOBDuty")) & ", " & _
                         " Forwarding = " & Val(dtEDIHdr.Rows(0).Item("vForwarding")) & ", " & _
                          " ForwardingType = " & Val(dtEDIHdr.Rows(0).Item("FOBForwarding")) & ", " & _
                           " Commission = " & Val(dtEDIHdr.Rows(0).Item("vCommission")) & ", " & _
                    " CommissionType = " & Val(dtEDIHdr.Rows(0).Item("FOBCommission")) & ", " & _
                     " OtherDeductions = " & Val(dtEDIHdr.Rows(0).Item("vOtherDdn")) & ", " & _
                      " OtherDeductionsType = " & Val(dtEDIHdr.Rows(0).Item("FOBOtherDdn")) & ", " & _
                       " HandlingCharges = " & Val(dtEDIHdr.Rows(0).Item("vHandlingCharges")) & ", " & _
                        " HandlingChargesType = " & Val(dtEDIHdr.Rows(0).Item("FOBHandlingCharges")) & ", " & _
                         " AdvancePayment = " & Val(dtEDIHdr.Rows(0).Item("vAdditionalCharges")) & ", " & _
                          " AdvancePaymentType = " & Val(dtEDIHdr.Rows(0).Item("FOBAdditionalCharges")) & ", " & _
                    " Discount = " & Val(dtEDIHdr.Rows(0).Item("vDiscount")) & ", " & _
                     " DiscountType = " & Val(dtEDIHdr.Rows(0).Item("FOBDiscount")) & ", " & _
                         " ContainerTEU = " & Val(dtEDIHdr.Rows(0).Item("ContainerTEU")) & ", " & _
                          " ContainerTEUDs = '" & Trim(dtEDIHdr.Rows(0).Item("ContainerTEUDs")) & "', " & _
                           " CustomerCode = '" & Trim(dtEDIHdr.Rows(0).Item("CustomerCode")) & "', " & _
                            " POCategoryID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("POCategoryID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("POCategoryID") & "'") & ", " & _
                             " VendorID2 = " & IIf(Trim(dtEDIHdr.Rows(0).Item("VendorID2")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("VendorID2") & "'") & ", " & _
                    " FileNumber = '" & Trim(dtEDIHdr.Rows(0).Item("FileNumber")) & "', " & _
                    " MasterBuyerPODt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("MasterBuyerPODt"), intDtFormat), intDtFormat) & ", " & _
                    " MasterPORemarks = '" & Replace(dtEDIHdr.Rows(0).Item("MasterPORemarks"), "'", "''") & "', " & _
                    " MasterLCNo = '" & Replace(dtEDIHdr.Rows(0).Item("MasterLCNo"), "'", "''") & "', " & _
                    " PaddingDays = " & Val(dtEDIHdr.Rows(0).Item("PaddingDays")) & ", " & _
                    " BuyerPOID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("BuyerPOID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("BuyerPOID") & "'") & ", " & _
                    " NewPO = " & Val(dtEDIHdr.Rows(0).Item("NewPO")) & ", " & _
                    " " & _
                    " VendorID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("VendorID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("VendorID") & "'") & ", " & _
                    " DeptID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("DeptID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("DeptID") & "'") & ", " & _
                    " BuyerID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("BuyerID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("BuyerID") & "'") & ", " & _
                    " ShipToID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("ShipToID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("ShipToID") & "'") & ", " & _
                    " BillToID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("BillToID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("BillToID") & "'") & ", " & _
                    " VendorContactID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("VendorContactID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("VendorContactID") & "'") & ", " & _
                    " " & _
                    " POType = '" & Trim(dtEDIHdr.Rows(0).Item("POType")) & "', " & _
                    " CurrencyID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("CurrencyID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("CurrencyID") & "'") & ", " & _
                    " PayTermID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("PayTermID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("PayTermID") & "'") & ", " & _
                    " PriceTermID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("PriceTermID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("PriceTermID") & "'") & ", " & _
                    " ShipmentTermsID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("ShipmentTermsID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("ShipmentTermsID") & "'") & ", " & _
                    " SeasonID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("SeasonID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("SeasonID") & "'") & ", " & _
                    " POLevelID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("POLevelID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("POLevelID") & "'") & ", " & _
                    " " & _
                    " MRID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("MRID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("MRID") & "'") & ", " & _
                    " TeamID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("TeamID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("TeamID") & "'") & ", " & _
                    " QRID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("QRID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("QRID") & "'") & ", " & _
                    " LRID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("LRID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("LRID") & "'") & ", " & _
                    " QPAID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("QPAID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("QPAID") & "'") & ", " & _
                    " " & _
                    " RevisionNumber = '" & Trim(dtEDIHdr.Rows(0).Item("RevisionNumber")) & "', " & _
                    " RefNo = '" & Trim(dtEDIHdr.Rows(0).Item("advPayment_No")) & "', " & _
                    " RefName = '" & Trim(dtEDIHdr.Rows(0).Item("advPayment_Name")) & "', " & _
                    " PaymentDate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("advPayment_Date"), intDtFormat), intDtFormat) & ", " & _
                    " VendorAcceptStatusID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("VendorAcceptStatusID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("VendorAcceptStatusID") & "'") & ", " & _
                    " VendorAcceptDate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("VendorAcceptDate"), intDtFormat), intDtFormat) & ", " & _
                    " ProductID = " & IIf(Trim(dtEDIHdr.Rows(0).Item("ProductID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("ProductID") & "'") & ", " & _
                    " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                    " Where pRowID = '" & strpRowID & "' "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not Update Header Information !!")
                    Return False
                End If
            End If
            ' -------------------------------------------------------------------------

            ' -- Save EDI Details -----------------------------------------------------
            If blnItemDirty Then
                If Not SaveItemDetails() Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Return False
                End If
                If iWorkType > 0 Then
                    If Not SaveOtherData() Then
                        CommonFxn.ExecuteQuery("Rollback Tran")
                        ErrorCode2Msg("Could not Update Item Detail Information !!")
                        Return False
                    End If
                End If
            End If


            ' -------------------------------------------------------------------------
            CommonFxn.ExecuteQuery("Commit Tran")
            ' =======================================================================================
            ErrorCode2Msg("")

            ' -- Try to Map -----------------------------------------------------------
            EDIFxn.MapEDIData(Trim(dtEDIHdr.Rows(0).Item("EDIType")), strpRowID, "")
            ' -------------------------------------------------------------------------

            Return True
        End Function
        Public Function SaveItemDetails() As Boolean
            Dim j As Integer
            For j = 0 To dtEDIDtl.Rows.Count - 1
                If dtEDIDtl.Rows(j).Item("recDirty") = 1 Then
                    strQry = " Update EDIImportFileData1 set " & _
                        " CustomerItemRef = '" & Replace(dtEDIDtl.Rows(j).Item("CustomerItemRef"), "'", "''") & "', " & _
                        " ItemID = " & IIf(Trim(dtEDIDtl.Rows(j).Item("ItemID")) = "", "Null", "'" & dtEDIDtl.Rows(j).Item("ItemID") & "'") & ", " & _
                        " VendorItemRef = '" & Replace(dtEDIDtl.Rows(j).Item("VendorItemRef"), "'", "''") & "', " & _
                        " Barcode = '" & Replace(dtEDIDtl.Rows(j).Item("Barcode"), "'", "''") & "', " & _
                        " ColorID = " & IIf(Trim(dtEDIDtl.Rows(j).Item("ColorID")) = "", "Null", "'" & dtEDIDtl.Rows(j).Item("ColorID") & "'") & ", " & _
                        " ConsigneePortID = " & IIf(Trim(dtEDIDtl.Rows(j).Item("ConsigneePortID")) = "", "Null", "'" & dtEDIDtl.Rows(j).Item("ConsigneePortID") & "'") & ", " & _
                        " MasterQty = " & dtEDIDtl.Rows(j).Item("MasterQty") & ", " & _
                        " MasterPrice = " & dtEDIDtl.Rows(j).Item("MasterPrice") & ", " & _
                        " MasterLDP = " & dtEDIDtl.Rows(j).Item("MasterLDP") & ", " & _
                        " MasterIPQty = " & dtEDIDtl.Rows(j).Item("MasterIPQty") & ", " & _
                        " MasterOPQty = " & dtEDIDtl.Rows(j).Item("MasterOPQty") & ", " & _
                        " MasterDeliveryDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIDtl.Rows(j).Item("MasterDeliveryDt"), intDtFormat), intDtFormat) & ", " & _
                        " MasterConfirmDelDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIDtl.Rows(j).Item("MasterConfirmDelDt"), intDtFormat), intDtFormat) & ", " & _
                        " MasterExFactory = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIDtl.Rows(j).Item("MasterExFactory"), intDtFormat), intDtFormat) & ", " & _
                        " UnitID = " & IIf(Trim(dtEDIDtl.Rows(j).Item("UnitID")) = "", "Null", "'" & dtEDIDtl.Rows(j).Item("UnitID") & "'") & ", " & _
                        " ShipModeID = " & IIf(Trim(dtEDIDtl.Rows(j).Item("ShipModeID")) = "", "Null", "'" & dtEDIDtl.Rows(j).Item("ShipModeID") & "'") & ", " & _
                        " PortofLoadingID = " & IIf(Trim(dtEDIDtl.Rows(j).Item("PortofLoadingID")) = "", "Null", "'" & dtEDIDtl.Rows(j).Item("PortofLoadingID") & "'") & ", " & _
                        " PortofDischargeID = " & IIf(Trim(dtEDIDtl.Rows(j).Item("PortofDischargeID")) = "", "Null", "'" & dtEDIDtl.Rows(j).Item("PortofDischargeID") & "'") & ", " & _
                        " MasterDestination = '" & Replace(dtEDIDtl.Rows(j).Item("MasterDestination"), "'", "''") & "', " & _
                        " MasterStatus = " & dtEDIDtl.Rows(j).Item("MasterStatus") & ", " & _
                        " UserAction = " & dtEDIDtl.Rows(j).Item("UserAction") & ", " & _
                        " POItemHdrID = " & IIf(Trim(dtEDIDtl.Rows(j).Item("POItemHdrID")) = "", "Null", "'" & dtEDIDtl.Rows(j).Item("POItemHdrID") & "'") & ", " & _
                        " CustomerCommission = " & Val(dtEDIDtl.Rows(j).Item("CustomerCommission")) & ", " & _
                        " VendorCommission = " & Val(dtEDIDtl.Rows(j).Item("VendorCommission")) & ", " & _
                        " AgentCommission = " & Val(dtEDIDtl.Rows(j).Item("AgentCommission")) & ", " & _
                        " MasterCustomerCommission = " & Val(dtEDIDtl.Rows(j).Item("MasterCustomerCommission")) & ", " & _
                        " MasterVendorCommission = " & Val(dtEDIDtl.Rows(j).Item("MasterVendorCommission")) & ", " & _
                        " MasterAgentCommission = " & Val(dtEDIDtl.Rows(j).Item("MasterAgentCommission")) & ", " & _
                        " itemquality = '" & Trim(dtEDIDtl.Rows(j).Item("Masteritemquality")) & "', " & _
                        " ItemDistribution = " & Val(dtEDIDtl.Rows(j).Item("MasterAgentCommission")) & ", " & _
                        " ItemDistributionvalue = " & Val(dtEDIDtl.Rows(j).Item("MasterAgentCommission")) & ", " & _
                        " MasterItemDistribution = " & Val(dtEDIDtl.Rows(j).Item("MasterItemDistribution")) & ", " & _
                        " MasterItemDistributionvalue = " & Val(dtEDIDtl.Rows(j).Item("MasterItemDistributionvalue")) & ", " & _
                        " Masteritemquality = '" & Trim(dtEDIDtl.Rows(j).Item("Masteritemquality")) & "', " & _
                        " PurchasePrice = " & Val(dtEDIDtl.Rows(j).Item("PurchasePrice")) & ", " & _
                        " MasterPurchasePrice = " & Val(dtEDIDtl.Rows(j).Item("MasterPurchasePrice")) & ", " & _
                        " QtyPerSet = " & Val(dtEDIDtl.Rows(j).Item("QtyPerSet")) & ", " & _
                        " MasterQtyPerSet = " & Val(dtEDIDtl.Rows(j).Item("MasterQtyPerSet")) & ", " & _
                        " BarCodeCaption = '" & Trim(dtEDIDtl.Rows(j).Item("BarCodeCaption")) & "', " & _
                        " ShipTargetDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIDtl.Rows(j).Item("ShipTargetDt"), intDtFormat), intDtFormat) & ", " & _
                        " ETD = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIDtl.Rows(j).Item("ETD"), intDtFormat), intDtFormat) & ", " & _
                        " recUser='" & CommonFxn.User.ID & "', recDt=getDate() " & _
                        " Where pRowID = '" & Trim(dtEDIDtl.Rows(j).Item("pRowID")) & "' "

                    If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                End If
            Next
            Return True
        End Function
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub

        Public Function SaveOtherData() As Boolean
            Dim j As Integer

            For j = 0 To dsOtherData.Tables(2).Rows.Count - 1
                If Val(dsOtherData.Tables(2).Rows(j).Item("recEnable")) = 1 Then
                    strQry = " Update EDIImportFileData4 set " & _
                        " Qty = '" & Val(dsOtherData.Tables(2).Rows(j).Item("Qty")) & "', " & _
                        " recUser='" & CommonFxn.User.ID & "', recDt=getDate() " & _
                        " Where pRowID = '" & Trim(dsOtherData.Tables(2).Rows(j).Item("pRowID")) & "' "

                    If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                End If
            Next
            Return True
        End Function
#End Region

#Region " Get Data "
        Private Function GetPOHeader() As Boolean
            Dim blnDirty As Boolean
            Dim strValue As String

            strValue = ""

            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterBuyerPONo", Trim(Request("txtBuyerPONo")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterBuyerPODt", Trim(Request("txtBuyerPODt")), blnDirty, "D", intDtFormat)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterPORemarks", Trim(Request("txtPORemarks")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "PaddingDays", Val(Request("txtPadding")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterLCNo", Trim(Request("txtLCNo")), blnDirty)

            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "BuyerPOID", Trim(Request("hdBuyerPOID")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "NewPO", Val(Request("chkNewPO")), blnDirty)

            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "VendorID", Trim(Request("hdVendorID")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MasterVendorName", Trim(Request("txtVendor")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "DeptID", FrontObject.GetDropDownValue(cboDept), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "BuyerID", FrontObject.GetDropDownValue(cboBuyer), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "ShipToID", FrontObject.GetDropDownValue(cboShipTo), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "BillToID", FrontObject.GetDropDownValue(cboBillTo), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "VendorContactID", Trim(Request("cboVendorContact")), blnDirty)

            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "POType", FrontObject.GetDropDownValue(cboOrderType), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "CurrencyID", FrontObject.GetDropDownValue(cboCurrency), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "PayTermID", FrontObject.GetDropDownValue(cboPayTerm), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "PriceTermID", FrontObject.GetDropDownValue(cboPriceTerm), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "ShipmentTermsID", Trim(Request("cboShipmentTerms")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "SeasonID", FrontObject.GetDropDownValue(cboSeason), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "POLevelID", FrontObject.GetDropDownValue(cboPOLevel), blnDirty)

            If Not (blnIsTnA Or blnIsInspection Or blnIsInvoice) Then
                blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "MRID", Trim(Request("cboMR")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "TeamID", Trim(Request("cboTeam")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "QRID", Trim(Request("cboQR")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "LRID", Trim(Request("cboLR")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "QPAID", Trim(Request("cboQPA")), blnDirty)
            End If

            If iWorkType > 0 Then
                blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "RevisionNumber", Trim(Request("txtRevisionNumber")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "CompanyID", FrontObject.GetDropDownValue(cboCompany), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "POCategoryID", FrontObject.GetDropDownValue(cboPOCategory), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "ContainerID", FrontObject.GetDropDownValue(cboContainer), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "ForwarderID", FrontObject.GetDropDownValue(cboForwarder), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "NotifyID1", FrontObject.GetDropDownValue(cboNotify1), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "NotifyID2", FrontObject.GetDropDownValue(cboNotify2), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "WareHouse", FrontObject.GetDropDownValue(cboWareHause), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "WeightUnit", Val(Request("hdWeightUnit")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "CBM", Val(Request("txtCBM")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "Weight", Val(Request("txtTotalWeight")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "VendorAcceptStatusID", FrontObject.GetDropDownValue(cboVendAcceptStatus), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "VendorAcceptDate", Trim(Request("txtVenAcceptDt")), blnDirty, "D", intDtFormat)
                blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "ProductID", Trim(Request("cboProduct")), blnDirty)
                If iWorkType = 3 Then
                    blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "AgentID", Trim(Request("hdAgentID")), blnDirty)
                End If
                If iWorkType = 2 Then
                    '
                    blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "vFreight", Val(Request("txtFreight")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "FOBFreight", Val(Request("hdFreight")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "vInsurance", Val(Request("txtInsurance")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "FOBInsurance", Val(Request("hdInsurance")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "vDuty", Val(Request("txtDuty")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "FOBDuty", Val(Request("hdDuty")), blnDirty)

                    blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "vDuty", Val(Request("txtDuty")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "FOBDuty", Val(Request("hdDuty")), blnDirty)

                    blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "vForwarding", Val(Request("txtForwarding")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "FOBForwarding", Val(Request("hdForwarding")), blnDirty)

                    blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "vCommission", Val(Request("txtCommission")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "FOBCommission", Val(Request("hdCommission")), blnDirty)

                    blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "vDiscount", Val(Request("txtDiscount")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "FOBDiscount", Val(Request("hdDiscount")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "vOtherDdn", Val(Request("txtOtherDeductions")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "FOBOtherDdn", Val(Request("hdOtherDdn")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "vHandlingCharges", Val(Request("txtHandlingCharges")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "FOBHandlingCharges", Val(Request("hdHandlingCharges")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "vAdditionalCharges", Val(Request("txtAdvancePayment")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "FOBAdditionalCharges", Val(Request("hdAPayment")), blnDirty)
                End If
                blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "advPayment_ID", Trim(Request("hdPaymentModeID")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "advPayment_No", Trim(Request("txtRefNo")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "advPayment_Name", Trim(Request("txtRefName")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtEDIHdr.Rows(0), "advPayment_Date", Trim(Request("txtPaymentDate")), blnDirty, "D", intDtFormat)
            End If

            Return blnDirty
        End Function
        Private Function GetItemDetails() As Boolean
            Dim strTemp, arrTemp(), arr() As String
            Dim i, intUserAction As Integer
            Dim dr() As DataRow
            Dim blnItemDirty As Boolean

            strTemp = Trim(Request("hdSaveItemDtl"))
            arrTemp = Split(strTemp, "|~!")
            'arrTemp = strTemp.Split(Chr(27))
            If Trim(strTemp) = "" Or IsNothing(arrTemp) Then Exit Function

            For i = 0 To arrTemp.Length - 1
                If Trim(arrTemp(i)) <> "" Then
                    arr = Split(arrTemp(i), "!~|")
                    If arr.Length < 29 Then ReDim Preserve arr(28)

                    dr = dtEDIDtl.Select("pRowID='" & Trim(arr(0)) & "'")
                    If dr.Length > 0 Then
                        intUserAction = IIf(Trim(arr(26)) = "SKIP", -2, IIf(Trim(arr(26)) = "ADD", 2, 1))
                        'If dr(0).Item("CustomerItemRef") <> Trim(arr(1)) _
                        '        Or dr(0).Item("ItemNo") <> Trim(arr(2)) _
                        '        Or dr(0).Item("ItemID") <> Trim(arr(3)) _
                        '        Or dr(0).Item("IsColor") <> Trim(arr(4)) _
                        '        Or dr(0).Item("ItemDescr") <> Trim(arr(5)) _
                        '        Or dr(0).Item("VendorItemRef") <> Trim(arr(6)) _
                        '        Or dr(0).Item("Barcode") <> Trim(arr(7)) _
                        '        Or dr(0).Item("MasterColorName") <> Trim(arr(8)) _
                        '        Or dr(0).Item("ColorID") <> Trim(arr(9)) _
                        '        Or dr(0).Item("MasterQty") <> Val(arr(10)) _
                        '        Or dr(0).Item("MasterPrice") <> Val(arr(11)) _
                        '        Or dr(0).Item("MasterLDP") <> Val(arr(12)) _
                        '        Or dr(0).Item("MasterIPQty") <> Val(arr(13)) _
                        '        Or dr(0).Item("MasterOPQty") <> Val(arr(14)) _
                        '        Or dr(0).Item("MasterDeliveryDt") <> Val(arr(15)) _
                        '        Or dr(0).Item("MasterConfirmDelDt") <> Val(arr(16)) _
                        '        Or dr(0).Item("MasterExFactory") <> Trim(arr(17)) _
                        '        Or dr(0).Item("MasterShipModeName") <> Trim(arr(18)) _
                        '        Or dr(0).Item("ShipModeID") <> Trim(arr(19)) _
                        '        Or dr(0).Item("MasterPortofLoadingName") <> Trim(arr(20)) _
                        '        Or dr(0).Item("PortofLoadingID") <> Trim(arr(21)) _
                        '        Or dr(0).Item("MasterPortofDischargeName") <> Trim(arr(22)) _
                        '        Or dr(0).Item("PortofDischargeID") <> Trim(arr(23)) _
                        '        Or dr(0).Item("MasterDestination") <> Trim(arr(24)) _
                        '        Or dr(0).Item("MasterStatus") <> Val(arr(25)) _
                        '        Or dr(0).Item("UserAction") <> intUserAction _
                        '        Or dr(0).Item("POItemHdrID") <> IIf(intUserAction = 1, Trim(arr(26)), "") Then

                        dr(0).Item("CustomerItemRef") = Trim(arr(1))
                        dr(0).Item("ItemNo") = Trim(arr(2))
                        dr(0).Item("ItemID") = Trim(arr(3))
                        dr(0).Item("IsColor") = Trim(arr(4))
                        dr(0).Item("ItemDescr") = Trim(arr(5))
                        dr(0).Item("VendorItemRef") = Trim(arr(6))
                        dr(0).Item("Barcode") = Trim(arr(7))
                        dr(0).Item("MasterColorName") = Trim(arr(8))
                        dr(0).Item("ColorID") = Trim(arr(9))
                        dr(0).Item("MasterQty") = Val(arr(10))
                        dr(0).Item("MasterPrice") = Val(arr(11))
                        dr(0).Item("MasterLDP") = Val(arr(12))
                        dr(0).Item("MasterIPQty") = Val(arr(13))
                        dr(0).Item("MasterOPQty") = Val(arr(14))
                        dr(0).Item("MasterDeliveryDt") = CommonFxn.DateCheck.GetStringToDate(arr(15), intDtFormat)
                        dr(0).Item("MasterConfirmDelDt") = CommonFxn.DateCheck.GetStringToDate(arr(16), intDtFormat)
                        dr(0).Item("MasterExFactory") = CommonFxn.DateCheck.GetStringToDate(arr(17), intDtFormat)
                        dr(0).Item("MasterShipModeName") = Trim(arr(18))
                        dr(0).Item("ShipModeID") = Trim(arr(19))
                        dr(0).Item("MasterPortofLoadingName") = Trim(arr(20))
                        dr(0).Item("PortofLoadingID") = Trim(arr(21))
                        dr(0).Item("MasterPortofDischargeName") = Trim(arr(22))
                        dr(0).Item("PortofDischargeID") = Trim(arr(23))
                        dr(0).Item("MasterDestination") = Trim(arr(24))
                        dr(0).Item("MasterStatus") = Val(arr(25))
                        dr(0).Item("UserAction") = intUserAction
                        dr(0).Item("POItemHdrID") = IIf(intUserAction = 1, Trim(arr(26)), "")
                        dr(0).Item("MasterUnitName") = Trim(arr(27))
                        dr(0).Item("UnitID") = Trim(arr(28))

                        If iWorkType > 0 Then
                            dr(0).Item("CustomerCommission") = Val(arr(29))
                            dr(0).Item("MasterCustomerCommission") = Val(arr(32))
                            dr(0).Item("VendorCommission") = Val(arr(30))
                            dr(0).Item("MasterVendorCommission") = Val(arr(33))
                            If iWorkType > 3 Then
                                dr(0).Item("AgentCommission") = Val(arr(31))
                                dr(0).Item("MasterAgentCommission") = Val(arr(34))
                            End If
                            dr(0).Item("iRowID") = Val(arr(35))
                            If Not GetOtherDataDtl(Val(arr(35))) Then Return False
                        End If
                        '

                        dr(0).Item("recDirty") = 1
                        blnItemDirty = True
                        'End If
                    End If
                End If
            Next
            Return blnItemDirty
        End Function
        Public Function GetOtherDataDtl(ByRef iRowID As Integer) As Boolean
            Dim iOP As Integer
            Dim iSizeDS, sSaveData, sPortID, sQty As String
            Dim ssTop(), ssMiddle(), ssLow(), sMiniLow() As String
            If iRowID < 0 Then Return True
            Dim dr() As DataRow
            iOP = Val(Request("hdOP_" & iRowID))
            iSizeDS = Trim(Request("SIZEDATA_" & iRowID))
            sSaveData = Trim(Request("hdRowSave_" & iRowID))
            If iOP = 1 Then
                ssTop = sSaveData.Split("|")
                For M = 0 To ssTop.Length - 1
                    ssMiddle = ssTop(M).Split("~")

                    If ssMiddle.Length > 1 Then
                        sPortID = ssMiddle(0)
                        sQty = ssMiddle(1)
                        ssLow = sQty.Split("^")
                        For S = 0 To ssLow.Length - 1
                            sMiniLow = ssLow(S).Split("!")
                            dr = dsOtherData.Tables(2).Select(" ConsigneePortID='" & sPortID & "' And SizeID='" & sMiniLow(0) & "' ")
                            If dr.Length > 0 Then
                                dr(0).Item("Qty") = Val(sMiniLow(1))
                            End If
                        Next
                        
                    End If
                   

                Next

            ElseIf iOP = 2 Then
                ssTop = sSaveData.Split("|")
                For M = 0 To ssTop.Length - 1
                    ssMiddle = ssTop(M).Split("~")
                    If ssMiddle.Length > 1 Then
                        dr = dsOtherData.Tables(2).Select(" SizeID='" & ssMiddle(0) & "' ")
                        If dr.Length > 0 Then
                            dr(0).Item("Qty") = Val(ssMiddle(1))
                        End If
                    End If
                Next
            ElseIf iOP = 3 Then
                ssTop = sSaveData.Split("|")
                For M = 0 To ssTop.Length - 1
                    ssMiddle = ssTop(M).Split("~")
                    dr = dsOtherData.Tables(2).Select(" ConsigneePortID='" & ssMiddle(0) & "' ")
                    If dr.Length > 0 Then
                        dr(0).Item("Qty") = Val(ssMiddle(1))
                    End If
                Next
            End If
            Return True
        End Function
#End Region

#Region " Process - Update Purchase Order "
        Private Sub btnProcess_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnProcess.ServerClick
            If Not SaveEDIDetails() Then Exit Sub
            'If Not UpdatePurchaseOrder() Then Exit Sub

            Dim EDIProc As New EDIUpdatePO(CommonFxn, strOptionID)
            ' ----- Process EDI Data ---------------------------------------------
            If Not EDIProc.ProcessEDIData(dtEDIHdr.Rows(0).Item("EDIType"), strpRowID, "", iWType:=iWorkType) Then
                ErrorCode2Msg(EDIProc.ErrorMessage)
                Exit Sub
            End If
            ' --------------------------------------------------------------------

            LoadDataTables()
            intCloseMe = 0 : intRefresh = 1
        End Sub
#End Region

#Region "PO Calculations"
        Public Sub POCalCulationHTML()
            If iWorkType <> 2 Then Exit Sub
            Response.Write("<br/><br/><table cellpadding='1' cellspacing='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' style='height:26'>")
            Response.Write("<td nowrap align='left' colspan='5' class='BorderLeftSilver BorderRight BorderTopSilver'>")
            Response.Write("<a id='A3' class='questions Bold SmallCaps href='#Top'>&nbsp;PO Calculation Detail</a>")
            Response.Write("</td>")
            Response.Write("<td align='right' valign='middle' class='BorderRightSilver BorderTopSilver'>&nbsp;&nbsp;<a href='#Top' class='AncHomePage XXSmall'>Top</a>&nbsp;</td>")
            Response.Write("</tr>")
            Response.Write("")

            Response.Write("<tr style='height: 22px'>")
            Response.Write("<td width='2%' nowrap class='BorderLeft BorderRight BorderBottom' valign='top'>&nbsp;Freight&nbsp;</td>")
            Response.Write("<td width='38%' class='BorderRight BorderBottom' valign='top'>&nbsp;")
            Response.Write("<input type='text' class='InputBorder' style='width: 50px;padding-right:2px;' value='" & Val(dtEDIHdr.Rows(0).Item("vFreight")) & "' id='txtFreight'  name='txtFreight' onblur=javascript:checkNumeric(this,0) >")
            Response.Write("<select id='cboFreight' name='cboFreight' class='InputBorder questext2' style='width: 45%; font-size: x-small; height: 22px; visibility: visible;' onchange=javascript:SetComboBoxByID('" & "cboFreight" & "','" & "hdFreight" & "');>")
            Response.Write("<option value='0' " & IIf(Val(dtEDIHdr.Rows(0).Item("FOBFreight")) = 0, "selected", "") & " >No Effect </option>")
            Response.Write("<option value='1' " & IIf(Val(dtEDIHdr.Rows(0).Item("FOBFreight")) = 1, "selected", "") & " >Add</option>")
            Response.Write("<option value='2' " & IIf(Val(dtEDIHdr.Rows(0).Item("FOBFreight")) = 2, "selected", "") & " >Less</option></select>")
            Response.Write("<input type='hidden' name='hdFreight' id='hdFreight' value='" & Val(dtEDIHdr.Rows(0).Item("FOBFreight")) & "' />")
            Response.Write("&nbsp;</td>")
            Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom' valign='top'>&nbsp;Insurance&nbsp;</td>")
            Response.Write("<td width='38%'class='BorderRight BorderBottom' valign='top' >&nbsp;")
            Response.Write("<input type='text' style='width: 50px;padding-right:2px;' class='InputBorder' value='" & Val(dtEDIHdr.Rows(0).Item("vInsurance")) & "' id='txtInsurance'  name='txtInsurance' onblur=javascript:checkNumeric(this,0) >")
            Response.Write("<select id='cboInsurance' name='cboInsurance' class='InputBorder questext2' style='width: 45%; font-size: x-small; height: 22px; visibility: visible;' onchange=javascript:SetComboBoxByID('" & "cboInsurance" & "','" & "hdInsurance" & "');>")
            Response.Write("<option value='0' " & IIf(Val(dtEDIHdr.Rows(0).Item("FOBInsurance")) = 0, "selected", "") & " >No Effect </option>")
            Response.Write("<option value='1' " & IIf(Val(dtEDIHdr.Rows(0).Item("FOBInsurance")) = 1, "selected", "") & " >Add</option>")
            Response.Write("<option value='2' " & IIf(Val(dtEDIHdr.Rows(0).Item("FOBInsurance")) = 2, "selected", "") & " >Less</option></select>")
            Response.Write("<input type='hidden' name='hdInsurance' id='hdInsurance' value='" & Val(dtEDIHdr.Rows(0).Item("FOBInsurance")) & "' />")
            Response.Write("&nbsp;</td>")
            Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom' valign='top'>&nbsp;Duty&nbsp;</td>")
            Response.Write("<td width='18%' nowrap class='BorderRight BorderBottom' valign='top'>&nbsp;")
            Response.Write("<input type='text' style='width: 50px;padding-right:2px;' class='InputBorder' value='" & Val(dtEDIHdr.Rows(0).Item("vDuty")) & "' id='txtDuty'  name='txtDuty' onblur=javascript:checkNumeric(this,0) >")
            Response.Write("<select id='cboDuty' name='cboDuty' class='InputBorder questext2' style='width: 45%; font-size: x-small; height: 22px; visibility: visible;' onchange=javascript:SetComboBoxByID('" & "cboDuty" & "','" & "hdDuty" & "');>")
            Response.Write("<option value='0' " & IIf(Val(dtEDIHdr.Rows(0).Item("FOBDuty")) = 0, "selected", "") & " >No Effect </option>")
            Response.Write("<option value='1' " & IIf(Val(dtEDIHdr.Rows(0).Item("FOBDuty")) = 1, "selected", "") & " >Add</option>")
            Response.Write("<option value='2' " & IIf(Val(dtEDIHdr.Rows(0).Item("FOBDuty")) = 2, "selected", "") & " >Less</option></select>")
            Response.Write("<input type='hidden' name='hdDuty' id='hdDuty' value='" & Val(dtEDIHdr.Rows(0).Item("FOBDuty")) & "' />")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")




            Response.Write("<tr style='height: 22px'>")
            Response.Write("<td width='2%' nowrap class='BorderLeft BorderRight BorderBottom' valign='top'>&nbsp;Forwarding&nbsp;</td>")
            Response.Write("<td width='38%' class='BorderRight BorderBottom' valign='top'>&nbsp;")
            Response.Write("<input type='text' style='width: 50px;padding-right:2px;' class='InputBorder' value='" & Val(dtEDIHdr.Rows(0).Item("vForwarding")) & "' id='txtForwarding'  name='txtForwarding' onblur=javascript:checkNumeric(this,0) >")
            Response.Write("<select id='cboForwarding' name='cboForwarding' class='InputBorder questext2' style='width: 45%; font-size: x-small; height: 22px; visibility: visible;' onchange=javascript:SetComboBoxByID('" & "cboForwarding" & "','" & "hdForwarding" & "');>")
            Response.Write("<option value='0' " & IIf(Val(dtEDIHdr.Rows(0).Item("FOBForwarding")) = 0, "selected", "") & " >No Effect </option>")
            Response.Write("<option value='1' " & IIf(Val(dtEDIHdr.Rows(0).Item("FOBForwarding")) = 1, "selected", "") & " >Add</option>")
            Response.Write("<option value='2' " & IIf(Val(dtEDIHdr.Rows(0).Item("FOBForwarding")) = 2, "selected", "") & " >Less</option></select>")

            Response.Write("<input type='hidden' name='hdForwarding' id='hdForwarding' value='" & Val(dtEDIHdr.Rows(0).Item("FOBForwarding")) & "' />")
            Response.Write("&nbsp;</td>")
            Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom' valign='top'>&nbsp;Commission&nbsp;</td>")
            Response.Write("<td  width='38%'class='BorderRight BorderBottom' valign='top' >&nbsp;")
            Response.Write("<input type='text' style='width: 50px;padding-right:2px;' class='InputBorder' value='" & Val(dtEDIHdr.Rows(0).Item("vCommission")) & "' id='txtCommission'  name='txtCommission' onblur=javascript:checkNumeric(this,0) >")
            Response.Write("<select id='cboCommission' name='cboCommission' class='InputBorder questext2' style='width: 45%; font-size: x-small; height: 22px; visibility: visible;' onchange=javascript:SetComboBoxByID('" & "cboCommission" & "','" & "hdCommission" & "');>")
            Response.Write("<option value='0' " & IIf(Val(dtEDIHdr.Rows(0).Item("FOBCommission")) = 0, "selected", "") & " >No Effect </option>")
            Response.Write("<option value='1' " & IIf(Val(dtEDIHdr.Rows(0).Item("FOBCommission")) = 1, "selected", "") & " >Add</option>")
            Response.Write("<option value='2' " & IIf(Val(dtEDIHdr.Rows(0).Item("FOBCommission")) = 2, "selected", "") & " >Less</option></select>")
            Response.Write("<input type='hidden' name='hdCommission' id='hdCommission' value='" & Val(dtEDIHdr.Rows(0).Item("FOBCommission")) & "' />")
            Response.Write("&nbsp;</td>")
            Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom' valign='top'>&nbsp;Discount&nbsp;</td>")
            Response.Write("<td width='18%' nowrap class='BorderRight BorderBottom' valign='top'>&nbsp;")
            Response.Write("<input type='text' style='width: 50px;padding-right:2px;' class='InputBorder' value='" & Val(dtEDIHdr.Rows(0).Item("vDiscount")) & "' id='txtDiscount'  name='txtDiscount' onblur=javascript:checkNumeric(this,0) >")
            Response.Write("<select id='cboDiscount' name='cboDiscount' class='InputBorder questext2' style='width: 45%; font-size: x-small; height: 22px; visibility: visible;' onchange=javascript:SetComboBoxByID('" & "cboDiscount" & "','" & "hdDiscount" & "');>")
            Response.Write("<option value='0' " & IIf(Val(dtEDIHdr.Rows(0).Item("FOBDiscount")) = 0, "selected", "") & " >No Effect </option>")
            Response.Write("<option value='1' " & IIf(Val(dtEDIHdr.Rows(0).Item("FOBDiscount")) = 1, "selected", "") & " >Add</option>")
            Response.Write("<option value='2' " & IIf(Val(dtEDIHdr.Rows(0).Item("FOBDiscount")) = 2, "selected", "") & " >Less</option></select>")
            Response.Write("<input type='hidden' name='hdDiscount' id='hdDiscount' value='" & Val(dtEDIHdr.Rows(0).Item("FOBDiscount")) & "' />")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr style='height: 22px'>")
            Response.Write("<td width='2%' nowrap class='BorderLeft BorderRight BorderBottom' valign='top'>&nbsp;Other Deductions&nbsp;</td>")
            Response.Write("<td width='38%' class='BorderRight BorderBottom' valign='top'>&nbsp;")
            Response.Write("<input type='text' style='width: 50px;padding-right:2px;' class='InputBorder' value='" & Val(dtEDIHdr.Rows(0).Item("vOtherDdn")) & "' id='txtOtherDeductions'  name='txtOtherDeductions' onblur=javascript:checkNumeric(this,0) >")
            Response.Write("<select id='cboOtherDdn' name='cboOtherDdn' class='InputBorder questext2' style='width: 45%; font-size: x-small; height: 22px; visibility: visible;' onchange=javascript:SetComboBoxByID('" & "cboOtherDdn" & "','" & "hdOtherDdn" & "');>")
            Response.Write("<option value='0' " & IIf(Val(dtEDIHdr.Rows(0).Item("FOBOtherDdn")) = 0, "selected", "") & " >No Effect </option>")
            Response.Write("<option value='1' " & IIf(Val(dtEDIHdr.Rows(0).Item("FOBOtherDdn")) = 1, "selected", "") & " >Add</option>")
            Response.Write("<option value='2' " & IIf(Val(dtEDIHdr.Rows(0).Item("FOBOtherDdn")) = 2, "selected", "") & " >Less</option></select>")
            Response.Write("<input type='hidden' name='hdOtherDdn' id='hdOtherDdn' value='" & Val(dtEDIHdr.Rows(0).Item("FOBOtherDdn")) & "' /><br/>")
            Response.Write("&nbsp;</td>")
            Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom' valign='top'>&nbsp;Handling Charges&nbsp;</td>")
            Response.Write("<td  width='38%'class='BorderRight BorderBottom' valign='top' >&nbsp;")
            Response.Write("<input type='text' style='width: 50px;padding-right:2px;' class='InputBorder' value='" & Val(dtEDIHdr.Rows(0).Item("vHandlingCharges")) & "' id='txtHandlingCharges'  name='txtHandlingCharges' onblur=javascript:checkNumeric(this,0) >")
            Response.Write("<select id='cboHandlingCharges' name='cboHandlingCharges' class='InputBorder questext2' style='width: 45%; font-size: x-small; height: 22px; visibility: visible;' onchange=javascript:SetComboBoxByID('" & "cboHandlingCharges" & "','" & "hdHandlingCharges" & "');>")
            Response.Write("<option value='0' " & IIf(Val(dtEDIHdr.Rows(0).Item("FOBHandlingCharges")) = 0, "selected", "") & " >No Effect </option>")
            Response.Write("<option value='1' " & IIf(Val(dtEDIHdr.Rows(0).Item("FOBHandlingCharges")) = 1, "selected", "") & " >Add</option>")
            Response.Write("<option value='2' " & IIf(Val(dtEDIHdr.Rows(0).Item("FOBHandlingCharges")) = 2, "selected", "") & " >Less</option></select>")
            Response.Write("<input type='hidden' name='hdHandlingCharges' id='hdHandlingCharges' value='" & Val(dtEDIHdr.Rows(0).Item("FOBHandlingCharges")) & "' />")
            Response.Write("&nbsp;</td>")
            Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom' valign='top'>&nbsp;Advance Payment&nbsp;</td>")
            Response.Write("<td width='18%' nowrap class='BorderRight BorderBottom' valign='top'>&nbsp;")
            Response.Write("<input type='text' style='width: 50px;padding-right:2px;' class='InputBorder' value='" & Val(dtEDIHdr.Rows(0).Item("vAdditionalCharges")) & "' id='txtAdvancePayment'  name='txtAdvancePayment' onblur=javascript:checkNumeric(this,0) >")
            Response.Write("<select id='cboAPayment' name='cboAPayment' class='InputBorder questext2' style='width: 45%; font-size: x-small; height: 22px; visibility: visible;' onchange=javascript:SetComboBoxByID('" & "cboAPayment" & "','" & "hdAPayment" & "');>")
            Response.Write("<option value='0' " & IIf(Val(dtEDIHdr.Rows(0).Item("FOBAdditionalCharges")) = 0, "selected", "") & " >No Effect </option>")
            Response.Write("<option value='1' " & IIf(Val(dtEDIHdr.Rows(0).Item("FOBAdditionalCharges")) = 1, "selected", "") & " >Add</option>")
            Response.Write("<option value='2' " & IIf(Val(dtEDIHdr.Rows(0).Item("FOBAdditionalCharges")) = 2, "selected", "") & " >Less</option></select>")
            Response.Write("<input type='hidden' name='hdAPayment' id='hdAPayment' value='" & Val(dtEDIHdr.Rows(0).Item("FOBAdditionalCharges")) & "' />")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")




            Response.Write("<tr style='height: 22px'>")
            Response.Write("<td width='2%' nowrap class='BorderLeft BorderRight BorderBottom' valign='top'>&nbsp;Payment Mode&nbsp;</td>")
            Response.Write("<td width='38%' class='BorderRight BorderBottom' valign='top'>&nbsp;")
            Response.Write("<select id='cboPaymentMode' name='cboPaymentMode' class='InputBorder questext2' style='width: 53%; font-size: x-small; height: 22px; visibility: visible;' onchange=javascript:SetComboBoxByID('" & "cboPaymentMode" & "','" & "hdPaymentModeID" & "');>")
            Response.Write("</select>")
            Response.Write("<input type='hidden' name='hdPaymentModeID' id='hdPaymentModeID' value='" & Trim(dtEDIHdr.Rows(0).Item("advPayment_ID")) & "' />&nbsp;<br/>")
            Response.Write("<span class='silver Bold'>&nbsp;" & Trim(dtEDIHdr.Rows(0).Item("PaymentModeName")) & "&nbsp;</span>")
            Response.Write("</td>")
            Response.Write("<td nowrap width='2%' class='BorderBottom' valign='top'>&nbsp;&nbsp;</td>")
            Response.Write("<td  width='38%'class='BorderBottom' valign='top' >&nbsp;")

            Response.Write("&nbsp;</td>")
            Response.Write("<td nowrap width='2%' class='BorderBottom' valign='top'>&nbsp;&nbsp;</td>")
            Response.Write("<td width='18%' nowrap class='BorderBottom' valign='top'>&nbsp;")

            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr style='height: 22px'>")
            Response.Write("<td width='2%' nowrap class='BorderLeft BorderRight BorderBottom ' valign='top'>&nbsp;Ref No:&nbsp;</td>")
            Response.Write("<td width='38%' class='BorderRight BorderBottom' valign='top'>&nbsp;")
            Response.Write("<input type='text' class='InputBorder' value='" & Trim(dtEDIHdr.Rows(0).Item("advPayment_No")) & "' id='txtRefNo'  name='txtRefNo' >")
            Response.Write("&nbsp;</td>")
            Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom' valign='top'>&nbsp;Ref Name:&nbsp;</td>")
            Response.Write("<td  width='38%'class='BorderRight BorderBottom' valign='top' >&nbsp;")
            Response.Write("<input type='text' class='InputBorder' maxlength='50'  value='" & Trim(dtEDIHdr.Rows(0).Item("advPayment_Name")) & "' id='txtRefName'  name='txtRefName' >")
            Response.Write("&nbsp;</td>")
            Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom ' valign='top'>&nbsp;Payment Date:&nbsp;</td>")
            Response.Write("<td width='18%' nowrap class='BorderRight BorderBottom' valign='top'>&nbsp;")
            Response.Write(FrontObject.GetC1DateTextHTML("txtPaymentDate", "hdAPaymentDate", CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("advPayment_Date")), True, True))
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")



            Response.Write("")
            Response.Write("")
            Response.Write("")
            Response.Write("")
            Response.Write("")
            Response.Write("</table><br/><br/>")
        End Sub
        Private Sub LoadPaymentMode()
            strQry = "Select Isnull(MainDescr,'') As Descr,pGenRowID As ID,Numval1,Numval2,Numval3 from GenMSt Where GenID='110' Order By Isnull(MainDescr,'') "
            DataSet = CommonFxn.GetData(strQry)
            If IsNothing(DataSet) Then Exit Sub
            dt_PaymentMode = DataSet.Tables(0)
        End Sub
        Public Function POItemSizeBreakup(ByVal drEDI_DTL_RowID As DataRow, ByVal iRowID As Integer) As String
            Dim dSize As DataSet
            Dim foundRows(), drOtherRow(), drOtherSizeRow() As DataRow
            Dim OP As Integer = 0
            Dim sSizeData As String = ""

            If iWorkType = 1 Or iWorkType = 2 Then
                If Trim(drEDI_DTL_RowID.Item("ConsigneePortID")) = "" And Trim(drEDI_DTL_RowID.Item("SizeGroupID")) = "" Then Return ""
            Else
                If Trim(drEDI_DTL_RowID.Item("ColorID")) = "" And Trim(drEDI_DTL_RowID.Item("SizeGroupID")) = "" Then Return ""
            End If
            POItemSizeBreakup = "<tr>"
            POItemSizeBreakup &= "<td colspan='6' noWrap align='left' valign='top' class='BorderRight XXSmall'></td>"
            POItemSizeBreakup &= "<td colspan='7' noWrap align='left' valign='top' class='BorderRight XXSmall'>"

            If Trim(drEDI_DTL_RowID.Item("SizeGroupID")) <> "" Or Trim(drEDI_DTL_RowID.Item(IIf(iWorkType = 3, "ColorID", "ConsigneePortID"))) <> "" Then
                OP = 1
            ElseIf Trim(drEDI_DTL_RowID.Item("SizeGroupID")) <> "" Then
                OP = 2
            ElseIf Trim(drEDI_DTL_RowID.Item(IIf(iWorkType = 3, "ColorID", "ConsigneePortID"))) <> "" Then
                OP = 3
            End If


            If Trim(drEDI_DTL_RowID.Item("SizeGroupID")) <> "" Then
                dSize = CommonFxn.GetData("Select pRowID,Isnull(SizeGroupDescr,'') As SizeGroupDescr from GenSizeGroupMst Where GenRowID='" & Trim(drEDI_DTL_RowID.Item("SizeGroupID")) & "'")
            End If

            If IsNothing(dsOtherData) Then Return ""
            POItemSizeBreakup &= "<div style='width:100%;display:none;'  id='TBL_BREAKUP" & iRowID & "' name='TBL_BREAKUP" & iRowID & "'><table width='100%' id='TBL_WORK" & iRowID & "' name='TBL_WORK" & iRowID & "' style='border: #e2e2e2 1px solid;'   border='0' align='center' cellpadding='1' cellspacing='0' >"
            If iWorkType = 1 Or iWorkType = 2 Then

                'Size Wise Heading Start
                POItemSizeBreakup &= "<tr height='22px;'>"
                If Trim(drEDI_DTL_RowID.Item("ConsigneePortID")) <> "" Then
                    POItemSizeBreakup &= "<th class='BorderRight BorderTop silver bold XXSmall'>Consignee Name</th>"
                End If
                If Trim(drEDI_DTL_RowID.Item("SizeGroupID")) <> "" Then
                    If dSize.Tables(0).Rows.Count > 0 Then
                        For S = 0 To dSize.Tables(0).Rows.Count - 1
                            sSizeData &= IIf(sSizeData = "", "", "|") & dSize.Tables(0).Rows(S).Item("pRowID")
                            POItemSizeBreakup &= "<th class='BorderRight BorderTop  silver bold XXSmall''>" & dSize.Tables(0).Rows(S).Item("SizeGroupDescr") & "</th>"
                        Next
                    End If
                ElseIf Trim(drEDI_DTL_RowID.Item("ConsigneePortID")) <> "" Then
                    POItemSizeBreakup &= "<th class='BorderRight BorderTop  silver bold XXSmall''>Qty</th>"
                End If
                POItemSizeBreakup &= "</tr>"
                'Size Wise Heading End

                'Size Wise Master Row Data Start
                POItemSizeBreakup &= "<tr height='22px;'>"
                If Trim(drEDI_DTL_RowID.Item("ConsigneePortID")) <> "" Then
                    POItemSizeBreakup &= "<td class='BorderRight BorderTop'>" & Trim(drEDI_DTL_RowID.Item("ConsigneePortName")) & " "
                    POItemSizeBreakup &= "<input type='hidden' id='HdConsigneeID_" & iRowID & "_0' name='HdConsigneeID_" & iRowID & "_0' value='" & Trim(drEDI_DTL_RowID.Item("ConsigneePortID")) & "' />"
                    POItemSizeBreakup &= "</td>"
                End If
                If Trim(drEDI_DTL_RowID.Item("SizeGroupID")) <> "" Then
                    If dSize.Tables(0).Rows.Count > 0 Then
                        For S = 0 To dSize.Tables(0).Rows.Count - 1
                            foundRows = dsOtherData.Tables(2).Select("EDIData1ID='" & Trim(drEDI_DTL_RowID.Item("pRowID")) & "' And SizeID='" & dSize.Tables(0).Rows(S).Item("pRowID") & "' ")
                            If foundRows.Length > 0 Then
                                POItemSizeBreakup &= "<td class='BorderRight BorderTop'>"
                                POItemSizeBreakup &= "<input type='text' id='txtSizeBreak_" & iRowID & "_0_" & Trim(dSize.Tables(0).Rows(S).Item("pRowID")) & "' id='txtSizeBreak_" & iRowID & "_0_" & Trim(dSize.Tables(0).Rows(S).Item("pRowID")) & "' value='" & Val(foundRows(0).Item("Qty")) & "'  style='width:30px; Text-Align:right' class='InputBorder' onblur=javascript:checkNumeric(this,0) />"
                                POItemSizeBreakup &= "</td>"
                            Else
                                POItemSizeBreakup &= "<td class='BorderRight BorderTop'>"
                                POItemSizeBreakup &= "<input type='text' id='txtSizeBreak_" & iRowID & "_0_" & Trim(dSize.Tables(0).Rows(S).Item("pRowID")) & "' id='txtSizeBreak_" & iRowID & "_0_" & Trim(dSize.Tables(0).Rows(S).Item("pRowID")) & "' value='0'  style='width:30px; Text-Align:right' readonly class='InputNoBorder' onblur=javascript:checkNumeric(this,0) />"
                                POItemSizeBreakup &= "</td>"
                            End If
                        Next
                    End If
                ElseIf Trim(drEDI_DTL_RowID.Item("ConsigneePortID")) <> "" Then
                    POItemSizeBreakup &= "<td class='BorderRight'>"
                    POItemSizeBreakup &= "<input type='text' id='txtSizeBreak_" & iRowID & "_0' id='txtSizeBreak_" & iRowID & "_0' value='" & Val(drEDI_DTL_RowID.Item("OPQty")) & "'  style='width:30px; Text-Align:right' class='InputBorder' onblur=javascript:checkNumeric(this,0) />"
                    POItemSizeBreakup &= "</td>"
                End If
                POItemSizeBreakup &= "</tr>"
                'Size Wise Master Row Data End


                'Extra ConsigneePort Start
                drOtherRow = dsOtherData.Tables(1).Select(" EDIData1ID='" & Trim(drEDI_DTL_RowID.Item("pRowID")) & "' ")
                If drOtherRow.Length > 0 Then
                    For I = 0 To drOtherRow.Length - 1
                        POItemSizeBreakup &= "<tr height='22px;'>"
                        If Trim(drEDI_DTL_RowID.Item("ConsigneePortID")) <> "" Then
                            POItemSizeBreakup &= "<td class='BorderRight BorderTop'>" & Trim(drOtherRow(I).Item("ConsigneePortName")) & " "
                            POItemSizeBreakup &= "<input type='hidden' id='HdConsigneeID_" & iRowID & "_" & (I + 1) & "' name='HdConsigneeID_" & iRowID & "_" & (I + 1) & "' value='" & Trim(drOtherRow(I).Item("ConsigneePortID")) & "' />"
                            POItemSizeBreakup &= "</td>"
                        End If
                        If Trim(drEDI_DTL_RowID.Item("SizeGroupID")) <> "" Then
                            If dSize.Tables(0).Rows.Count > 0 Then
                                For S = 0 To dSize.Tables(0).Rows.Count - 1
                                    foundRows = dsOtherData.Tables(2).Select("EDIData3ID='" & Trim(drOtherRow(I).Item("pRowID")) & "' And SizeID='" & dSize.Tables(0).Rows(S).Item("pRowID") & "' ")
                                    If foundRows.Length > 0 Then
                                        POItemSizeBreakup &= "<td class='BorderRight BorderTop' >"
                                        POItemSizeBreakup &= "<input type='text' id='txtSizeBreak_" & iRowID & "_" & (I + 1) & "_" & Trim(dSize.Tables(0).Rows(S).Item("pRowID")) & "' id='txtSizeBreak_" & iRowID & "_" & (I + 1) & "_" & Trim(dSize.Tables(0).Rows(S).Item("pRowID")) & "' value='" & Val(foundRows(0).Item("Qty")) & "' style='width:30px; Text-Align:right' class='InputBorder' onblur=javascript:checkNumeric(this,0) />"
                                        POItemSizeBreakup &= "</td>"
                                    Else
                                        POItemSizeBreakup &= "<td class='BorderRight BorderTop'>"
                                        POItemSizeBreakup &= "<input type='text' id='txtSizeBreak_" & iRowID & "_" & (I + 1) & "_" & Trim(dSize.Tables(0).Rows(S).Item("pRowID")) & "' name='txtSizeBreak_" & iRowID & "_" & (I + 1) & "_" & Trim(dSize.Tables(0).Rows(S).Item("pRowID")) & "' value='0' style='width:30px; Text-Align:right' readonly class='InputNoBorder' onblur=javascript:checkNumeric(this,0) />"
                                        POItemSizeBreakup &= "</td>"
                                    End If
                                Next
                            End If
                        ElseIf Trim(drEDI_DTL_RowID.Item("ConsigneePortID")) <> "" Then
                            POItemSizeBreakup &= "<td class='BorderRight BorderTop'>"
                            POItemSizeBreakup &= "<input type='text' id='txtSizeBreak_" & iRowID & "_" & (I + 1) & "' id='txtSizeBreak_" & iRowID & "_" & (I + 1) & "' value='" & Val(drOtherRow(I).Item("Qty")) & "'  style='width:30px; Text-Align:right'  class='InputBorder' onblur=javascript:checkNumeric(this,0) />"
                            POItemSizeBreakup &= "</td>"
                        End If
                        POItemSizeBreakup &= "</tr>"
                    Next
                End If
                'Extra ConsigneePort End

            ElseIf iWorkType = 3 Then
                'Color Wise Qty BreakUp Start-------------------------------For GMAX
                'Size Wise Heading Start
                POItemSizeBreakup &= "<tr>"
                If Trim(drEDI_DTL_RowID.Item("ColorID")) <> "" Then
                    POItemSizeBreakup &= "<th class='BorderRight BorderTop'>Color Name</th>"
                End If
                If Trim(drEDI_DTL_RowID.Item("SizeGroupID")) <> "" Then
                    If dSize.Tables(0).Rows.Count > 0 Then
                        For S = 0 To dSize.Tables(0).Rows.Count - 1
                            sSizeData &= IIf(sSizeData = "", "", "|") & dSize.Tables(0).Rows(S).Item("pRowID")
                            POItemSizeBreakup &= "<th>" & dSize.Tables(0).Rows(S).Item("SizeGroupDescr") & "</th>"
                        Next
                    End If
                ElseIf Trim(drEDI_DTL_RowID.Item("ColorID")) <> "" Then
                    POItemSizeBreakup &= "<th class='BorderRight BorderTop'>Qty</th>"
                End If
                POItemSizeBreakup &= "</tr>"
                'Size Wise Heading End

                'Size Wise Master Row Data Start
                POItemSizeBreakup &= "<tr>"
                If Trim(drEDI_DTL_RowID.Item("ColorID")) <> "" Then
                    POItemSizeBreakup &= "<td class='BorderRight BorderTop'>" & Trim(drEDI_DTL_RowID.Item("ColorName")) & ""
                    POItemSizeBreakup &= "<input type='hidden' id='HdConsigneeID_" & iRowID & "_0' name='HdConsigneeID_" & iRowID & "_0' value='" & Trim(drEDI_DTL_RowID.Item("ColorID")) & "' />"
                    POItemSizeBreakup &= "</td>"
                End If
                If Trim(drEDI_DTL_RowID.Item("SizeGroupID")) <> "" Then
                    If dSize.Tables(0).Rows.Count > 0 Then
                        For S = 0 To dSize.Tables(0).Rows.Count - 1
                            foundRows = dsOtherData.Tables(2).Select("EDIData1ID='" & Trim(drEDI_DTL_RowID.Item("pRowID")) & "' And SizeID='" & dSize.Tables(0).Rows(S).Item("pRowID") & "' ")
                            If foundRows.Length > 0 Then
                                POItemSizeBreakup &= "<td class='BorderRight BorderTop'>"
                                POItemSizeBreakup &= "<input type='text' id='txtSizeBreak_" & iRowID & "_0_" & Trim(dSize.Tables(0).Rows(S).Item("pRowID")) & "' id='txtSizeBreak_" & iRowID & "_0_" & Trim(dSize.Tables(0).Rows(S).Item("pRowID")) & "' value='" & Val(foundRows(0).Item("Qty")) & "'  style='width:30px; Text-Align:right' class='InputBorder' onblur=javascript:checkNumeric(this,0) />"
                                POItemSizeBreakup &= "</td>"
                            Else
                                POItemSizeBreakup &= "<td class='BorderRight BorderTop'>"
                                POItemSizeBreakup &= "<input type='text' id='txtSizeBreak_" & iRowID & "_0_" & Trim(dSize.Tables(0).Rows(S).Item("pRowID")) & "' id='txtSizeBreak_" & iRowID & "_0_" & Trim(dSize.Tables(0).Rows(S).Item("pRowID")) & "' value='0'  style='width:30px; Text-Align:right' readonly class='InputNoBorder' onblur=javascript:checkNumeric(this,0) />"
                                POItemSizeBreakup &= "</td>"
                            End If
                        Next
                    End If
                ElseIf Trim(drEDI_DTL_RowID.Item("ColorID")) <> "" Then
                    POItemSizeBreakup &= "<td class='BorderRight'>"
                    POItemSizeBreakup &= "<input type='text' id='txtSizeBreak_" & iRowID & "_0' id='txtSizeBreak_" & iRowID & "_0' value='" & Val(drEDI_DTL_RowID.Item("OPQty")) & "'  style='width:30px; Text-Align:right' class='InputBorder' onblur=javascript:checkNumeric(this,0) />"
                    POItemSizeBreakup &= "</td>"
                End If
                POItemSizeBreakup &= "</tr>"
                'Size Wise Master Row Data End


                'Extra Color Start
                drOtherRow = dsOtherData.Tables(0).Select(" EDIData1ID='" & Trim(drEDI_DTL_RowID.Item("pRowID")) & "' ")
                If drOtherRow.Length > 0 Then
                    For I = 0 To drOtherRow.Length - 1
                        POItemSizeBreakup &= "<tr>"
                        If Trim(drEDI_DTL_RowID.Item("ColorID")) <> "" Then
                            POItemSizeBreakup &= "<td class='BorderRight BorderTop'>" & Trim(drOtherRow(I).Item("ColorName")) & ""
                            POItemSizeBreakup &= "<input type='hidden' id='HdConsigneeID_" & iRowID & "_" & (I + 1) & "' name='HdConsigneeID_" & iRowID & "_" & (I + 1) & "' value='" & Trim(drOtherRow(I).Item("ColorID")) & "' />"
                            POItemSizeBreakup &= "</td>"
                        End If
                        If Trim(drEDI_DTL_RowID.Item("SizeGroupID")) <> "" Then
                            If dSize.Tables(0).Rows.Count > 0 Then
                                For S = 0 To dSize.Tables(0).Rows.Count - 1
                                    foundRows = dsOtherData.Tables(2).Select("EDIData2ID='" & Trim(drOtherRow(I).Item("pRowID")) & "' And SizeID='" & dSize.Tables(0).Rows(S).Item("pRowID") & "' ")
                                    If foundRows.Length > 0 Then
                                        POItemSizeBreakup &= "<td class='BorderRight BorderTop'>"
                                        POItemSizeBreakup &= "<input type='text' id='txtSizeBreak_" & iRowID & "_" & (I + 1) & "_" & Trim(dSize.Tables(0).Rows(S).Item("pRowID")) & "' id='txtSizeBreak_" & iRowID & "_" & (I + 1) & "_" & Trim(dSize.Tables(0).Rows(S).Item("pRowID")) & "' value='" & Val(foundRows(0).Item("Qty")) & "' style='width:30px; Text-Align:right' class='InputBorder' onblur=javascript:checkNumeric(this,0) />"
                                        POItemSizeBreakup &= "</td>"
                                    Else
                                        POItemSizeBreakup &= "<td class='BorderRight BorderTop'>"
                                        POItemSizeBreakup &= "<input type='text' id='txtSizeBreak_" & iRowID & "_" & (I + 1) & "_" & Trim(dSize.Tables(0).Rows(S).Item("pRowID")) & "' name='txtSizeBreak_" & iRowID & "_" & (I + 1) & "_" & Trim(dSize.Tables(0).Rows(S).Item("pRowID")) & "' value='0' style='width:30px; Text-Align:right' readonly class='InputNoBorder' onblur=javascript:checkNumeric(this,0) />"
                                        POItemSizeBreakup &= "</td>"
                                    End If
                                Next
                            End If
                        ElseIf Trim(drEDI_DTL_RowID.Item("ColorID")) <> "" Then
                            POItemSizeBreakup &= "<td class='BorderRight BorderTop'>"
                            POItemSizeBreakup &= "<input type='text' id='txtSizeBreak_" & iRowID & "_" & (I + 1) & "' id='txtSizeBreak_" & iRowID & "_" & (I + 1) & "' value='" & Val(drOtherRow(I).Item("Qty")) & "'  style='width:30px; Text-Align:right'  class='InputBorder' onblur=javascript:checkNumeric(this,0) />"
                            POItemSizeBreakup &= "</td>"
                        End If
                        POItemSizeBreakup &= "</tr>"
                    Next
                End If
                'Extra Color End


                'Color Wise Qty BreakUp End---------------------------------For GMAX
            End If
            POItemSizeBreakup &= "</table></div>"
            POItemSizeBreakup &= "<input type='hidden' id='SIZEDATA_" & iRowID & "' name='SIZEDATA_" & iRowID & "' value='" & sSizeData & "' />"
            POItemSizeBreakup &= "<input type='hidden' id='hdOP_" & iRowID & "' name='hdOP_" & iRowID & "' value='" & OP & "' />"
            POItemSizeBreakup &= "<input type='hidden' id='hdRowSave_" & iRowID & "' name='hdRowSave_" & iRowID & "' value='' />"
            POItemSizeBreakup &= "</td>"
            POItemSizeBreakup &= "<td colspan='" & IIf(iWorkType > 2, "11", "10") & "' noWrap align='left' valign='top' class='BorderRight questions XXSmall'></td>"
            POItemSizeBreakup &= "</tr>"
        End Function
#End Region

#Region " Process - Update Purchase Order - Commented Code "
        'Private Function UpdatePurchaseOrder() As Boolean
        '    Dim strNewPOID, strValue As String
        '    Dim colPODef As Collection

        '    ' -- Server-side Validation -----------------------------------------------
        '    ' Varify, if ready to process
        '    If dtEDIHdr.Rows(0).Item("IsMapped") <> 1 _
        '            Or Not IsDBNull(dtEDIHdr.Rows(0).Item("recProcessDt")) _
        '            Or Not IsDBNull(dtEDIHdr.Rows(0).Item("recSkipDt")) Then
        '        ErrorCode2Msg("Could not process your request!")
        '        Return False
        '    End If

        '    ' Validate Mandatory Fields
        '    If Trim(dtEDIHdr.Rows(0).Item("CustomerID")) = "" _
        '            Or Trim(dtEDIHdr.Rows(0).Item("VendorID")) = "" _
        '            Or Trim(dtEDIHdr.Rows(0).Item("MRID")) = "" _
        '            Or Trim(dtEDIHdr.Rows(0).Item("TeamID")) = "" Then
        '        strValue = ""
        '        If Trim(dtEDIHdr.Rows(0).Item("CustomerID")) = "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & "Customer"
        '        If Trim(dtEDIHdr.Rows(0).Item("VendorID")) = "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & "Vendor"
        '        If Trim(dtEDIHdr.Rows(0).Item("MRID")) = "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & "M R"
        '        If Trim(dtEDIHdr.Rows(0).Item("TeamID")) = "" Then strValue &= IIf(Trim(strValue) = "", "", ", ") & "Team"
        '        ErrorCode2Msg(strValue & " are manadatory fields.  Cannot update purchase order!")
        '        Return False
        '    End If
        '    ' -------------------------------------------------------------------------

        '    ' == Save Data ==========================================================================
        '    If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
        '        ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
        '        Return False
        '    End If

        '    ' -- Save EDI Header ------------------------------------------------------
        '    If Trim(dtEDIHdr.Rows(0).Item("BuyerPOID")) = "" _
        '            Or Val(dtEDIHdr.Rows(0).Item("NewPO")) = 1 _
        '            Or dtPOHdr.Rows.Count < 1 Then
        '        strNewPOID = CommonFxn.GenerateNewID("POHdr")
        '        colPODef = GetNewPODefault(dtEDIHdr.Rows(0))
        '        strQry = " Insert into POHdr (pRowID, LocID, BuyerPONo, BuyerPODt, IIPoNo, ReciptDate, " & _
        '            " CustomerID, DeptID, BuyerID, ShipTo, BillTo, VendorID, MerchID, MRTeam, TeamID, QRID, LRID, QPAID, " & _
        '            " CurrencyID, PaymentID, PriceTermID, ShipmentTerms, SeasonID, POLevelID, " & _
        '            " OrderType, PaddingDays, PORemarks, LCNo, CustomerCode, ColorID, Status, " & _
        '            " recAddDt, recEnable, recDirty, recUser, recAddUser) " & _
        '            " values( '" & strNewPOID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
        '            " '" & Replace(dtEDIHdr.Rows(0).Item("MasterBuyerPONo"), "'", "''") & "', " & _
        '            " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("MasterBuyerPODt"), intDtFormat), intDtFormat) & ", " & _
        '            " '" & strNewPOID & "', getDate(), " & _
        '            " " & IIf(Trim(dtEDIHdr.Rows(0).Item("CustomerID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("CustomerID") & "'") & ", " & _
        '            " " & IIf(Trim(dtEDIHdr.Rows(0).Item("DeptID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("DeptID") & "'") & ", " & _
        '            " " & IIf(Trim(dtEDIHdr.Rows(0).Item("BuyerID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("BuyerID") & "'") & ", " & _
        '            " " & IIf(Trim(dtEDIHdr.Rows(0).Item("ShipToID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("ShipToID") & "'") & ", " & _
        '            " " & IIf(Trim(dtEDIHdr.Rows(0).Item("BillToID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("BillToID") & "'") & ", " & _
        '            " " & IIf(Trim(dtEDIHdr.Rows(0).Item("VendorID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("VendorID") & "'") & ", " & _
        '            " " & IIf(Trim(dtEDIHdr.Rows(0).Item("VendorContactID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("VendorContactID") & "'") & ", " & _
        '            " " & IIf(Trim(dtEDIHdr.Rows(0).Item("MRID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("MRID") & "'") & ", " & _
        '            " " & IIf(Trim(dtEDIHdr.Rows(0).Item("TeamID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("TeamID") & "'") & ", " & _
        '            " " & IIf(Trim(dtEDIHdr.Rows(0).Item("QRID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("QRID") & "'") & ", " & _
        '            " " & IIf(Trim(dtEDIHdr.Rows(0).Item("LRID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("LRID") & "'") & ", " & _
        '            " " & IIf(Trim(dtEDIHdr.Rows(0).Item("QPAID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("QPAID") & "'") & ", " & _
        '            " " & IIf(Trim(dtEDIHdr.Rows(0).Item("CurrencyID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("CurrencyID") & "'") & ", " & _
        '            " " & IIf(Trim(dtEDIHdr.Rows(0).Item("PayTermID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("PayTermID") & "'") & ", " & _
        '            " " & IIf(Trim(dtEDIHdr.Rows(0).Item("PriceTermID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("PriceTermID") & "'") & ", " & _
        '            " " & IIf(Trim(dtEDIHdr.Rows(0).Item("ShipmentTermsID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("ShipmentTermsID") & "'") & ", " & _
        '            " " & IIf(Trim(dtEDIHdr.Rows(0).Item("SeasonID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("SeasonID") & "'") & ", " & _
        '            " " & IIf(Trim(dtEDIHdr.Rows(0).Item("POLevelID")) = "", "Null", "'" & dtEDIHdr.Rows(0).Item("POLevelID") & "'") & ", " & _
        '            " '" & Trim(dtEDIHdr.Rows(0).Item("POType")) & "', " & _
        '            " " & Val(dtEDIHdr.Rows(0).Item("PaddingDays")) & ", " & _
        '            " '" & Replace(dtEDIHdr.Rows(0).Item("MasterPORemarks"), "'", "''") & "', " & _
        '            " '" & Replace(dtEDIHdr.Rows(0).Item("MasterLCNo"), "'", "''") & "', " & _
        '            " " & _
        '            " '" & Replace(colPODef.Item("CustomerCode"), "'", "''") & "', " & _
        '            " " & colPODef.Item("Status") & ", " & colPODef.Item("ColorID") & ", " & _
        '            " getDate(), 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "') "
        '        If CommonFxn.ExecuteQuery(strQry, strpRowID, "Insertion", "POHdr") < 0 Then
        '            CommonFxn.ExecuteQuery("Rollback Tran")
        '            ErrorCode2Msg("Could not Generate Purchase Order!!")
        '            Return False
        '        End If

        '        ' Save Color Code Value 
        '        strValue = CommonFxn.GenerateNewID("AssoColor")
        '        strQry = " Insert into AssoColor (pRowID, LocID, AssoID, AssoType, NewColorID, recDirty, recEnable, recUser, recAddDt, recDt ) " & _
        '                 " Values ('" & strValue & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
        '                 " '" & strNewPOID & "', '21', " & colPODef.Item("ColorID") & ", " & _
        '                 " 1, 1, '" & CommonFxn.User.ID & "', getDate(), getdate())"
        '        If CommonFxn.ExecuteQuery(strQry) < 0 Then
        '            CommonFxn.ExecuteQuery("Rollback Tran")
        '            ErrorCode2Msg("Could not Insert the Color Code!!")
        '            Return False
        '        End If
        '    Else
        '        strNewPOID = Trim(dtEDIHdr.Rows(0).Item("BuyerPOID"))
        '        strQry = " Update POHdr set "
        '        If Trim(dtEDIHdr.Rows(0).Item("MasterBuyerPONo")) <> "" Then strQry &= " BuyerPONo = '" & Replace(dtEDIHdr.Rows(0).Item("MasterBuyerPONo"), "'", "''") & "', "
        '        If Not IsDBNull(dtEDIHdr.Rows(0).Item("MasterBuyerPODt")) Then strQry &= " BuyerPODt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIHdr.Rows(0).Item("MasterBuyerPODt"), intDtFormat), intDtFormat) & ", "
        '        If Trim(dtEDIHdr.Rows(0).Item("MasterPORemarks")) <> "" Then strQry &= " PORemarks = '" & Replace(dtEDIHdr.Rows(0).Item("MasterPORemarks"), "'", "''") & "', "
        '        If Trim(dtEDIHdr.Rows(0).Item("MasterLCNo")) <> "" Then strQry &= " LCNo = '" & Replace(dtEDIHdr.Rows(0).Item("MasterLCNo"), "'", "''") & "', "

        '        If Not blnIsInspection And Not blnIsInvoice Then
        '            If Trim(dtEDIHdr.Rows(0).Item("CustomerID")) <> "" Then strQry &= " CustomerID = '" & dtEDIHdr.Rows(0).Item("CustomerID") & "', "
        '            If Trim(dtEDIHdr.Rows(0).Item("VendorID")) <> "" Then strQry &= " VendorID = '" & dtEDIHdr.Rows(0).Item("VendorID") & "', "
        '        End If

        '        If Not blnIsTnA And Not blnIsInspection And Not blnIsInvoice Then
        '            If Trim(dtEDIHdr.Rows(0).Item("MRID")) <> "" Then strQry &= " MRTeam = '" & dtEDIHdr.Rows(0).Item("MRID") & "', "
        '            If Trim(dtEDIHdr.Rows(0).Item("TeamID")) <> "" Then strQry &= " TeamID = '" & dtEDIHdr.Rows(0).Item("TeamID") & "', "
        '            If Trim(dtEDIHdr.Rows(0).Item("QRID")) <> "" Then strQry &= " QRID = '" & dtEDIHdr.Rows(0).Item("QRID") & "', "
        '            If Trim(dtEDIHdr.Rows(0).Item("LRID")) <> "" Then strQry &= " LRID = '" & dtEDIHdr.Rows(0).Item("LRID") & "', "
        '            If Trim(dtEDIHdr.Rows(0).Item("QPAID")) <> "" Then strQry &= " QPAID = '" & dtEDIHdr.Rows(0).Item("QPAID") & "', "
        '        End If

        '        If Trim(dtEDIHdr.Rows(0).Item("DeptID")) <> "" Then strQry &= " DeptID = '" & dtEDIHdr.Rows(0).Item("DeptID") & "', "
        '        If Trim(dtEDIHdr.Rows(0).Item("BuyerID")) <> "" Then strQry &= " BuyerID = '" & dtEDIHdr.Rows(0).Item("BuyerID") & "', "
        '        If Trim(dtEDIHdr.Rows(0).Item("ShipToID")) <> "" Then strQry &= " ShipTo = '" & dtEDIHdr.Rows(0).Item("ShipToID") & "', "
        '        If Trim(dtEDIHdr.Rows(0).Item("BillToID")) <> "" Then strQry &= " BillTo = '" & dtEDIHdr.Rows(0).Item("BillToID") & "', "
        '        If Trim(dtEDIHdr.Rows(0).Item("VendorContactID")) <> "" Then strQry &= " MerchID = '" & dtEDIHdr.Rows(0).Item("VendorContactID") & "', "

        '        If Trim(dtEDIHdr.Rows(0).Item("CurrencyID")) <> "" Then strQry &= " CurrencyID = '" & dtEDIHdr.Rows(0).Item("CurrencyID") & "', "
        '        If Trim(dtEDIHdr.Rows(0).Item("PayTermID")) <> "" Then strQry &= " PaymentID = '" & dtEDIHdr.Rows(0).Item("PayTermID") & "', "
        '        If Trim(dtEDIHdr.Rows(0).Item("PriceTermID")) <> "" Then strQry &= " PriceTermID = '" & dtEDIHdr.Rows(0).Item("PriceTermID") & "', "
        '        If Trim(dtEDIHdr.Rows(0).Item("ShipmentTermsID")) <> "" Then strQry &= " ShipmentTerms = '" & dtEDIHdr.Rows(0).Item("ShipmentTermsID") & "', "
        '        If Trim(dtEDIHdr.Rows(0).Item("SeasonID")) <> "" Then strQry &= " SeasonID = '" & dtEDIHdr.Rows(0).Item("SeasonID") & "', "
        '        If Trim(dtEDIHdr.Rows(0).Item("POLevelID")) <> "" Then strQry &= " POLevelID = '" & dtEDIHdr.Rows(0).Item("POLevelID") & "', "

        '        strQry &= "  " & _
        '            " OrderType = '" & Trim(dtEDIHdr.Rows(0).Item("POType")) & "', " & _
        '            " PaddingDays = " & Val(dtEDIHdr.Rows(0).Item("PaddingDays")) & ", " & _
        '            " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
        '            " Where pRowID = '" & strNewPOID & "' "
        '        If CommonFxn.ExecuteQuery(strQry, strNewPOID, "Updation", "POHdr") < 0 Then
        '            CommonFxn.ExecuteQuery("Rollback Tran")
        '            ErrorCode2Msg("Could not Update Header Information !!")
        '            Return False
        '        End If
        '        POFxn.InsertModLog(dtEDIHdr.Rows(0), dtPOHdr.Rows(0), "MasterBuyerPONo", "BuyerPONo", "021", strNewPOID, "POHdr", "Buyer PO No. changed from #old# to #new#")
        '        POFxn.InsertModLog(dtEDIHdr.Rows(0), dtPOHdr.Rows(0), "MasterBuyerPODt", "BuyerPODt", "022", strNewPOID, "POHdr", "Buyer PO date changed from #old# to #new#", "D", intDtFormat)
        '    End If
        '    ' -------------------------------------------------------------------------

        '    ' -- Save EDI Details -----------------------------------------------------
        '    If Not UpdatePOItemDetails(strNewPOID) Then
        '        CommonFxn.ExecuteQuery("Rollback Tran")
        '        Return False
        '    End If
        '    ' -------------------------------------------------------------------------

        '    ' -- Update EDI Data ------------------------------------------------------
        '    strQry = " Update EDIImportFileData0 set NewPOID = '" & strNewPOID & "', " & _
        '        " recProcessDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
        '        " Where pRowID = '" & strpRowID & "' "
        '    If CommonFxn.ExecuteQuery(strQry) < 0 Then
        '        CommonFxn.ExecuteQuery("Rollback Tran")
        '        ErrorCode2Msg("Could not Mark EDI Information as processed!")
        '        Return False
        '    End If
        '    ' -------------------------------------------------------------------------

        '    CommonFxn.ExecuteQuery("Commit Tran")
        '    ' =======================================================================================
        '    ErrorCode2Msg("")

        '    Return True
        'End Function
        'Private Function UpdatePOItemDetails(ByVal strPOID As String) As Boolean
        '    Dim sreNewPOItemHdrID, sreNewPOItemDtlID, strDlyExtRowID, strQry, strSQL As String
        '    Dim intLoop, intDays, intStatus As Integer
        '    Dim dblCommissionCustomerPage, dblCommissionVendorPage As Double
        '    Dim blnUpdateConfDelivery As Boolean

        '    For intLoop = 0 To dtEDIDtl.Rows.Count - 1
        '        If dtEDIDtl.Rows(intLoop).Item("UserAction") >= 0 Then
        '            blnUpdateConfDelivery = False
        '            ' -- Load Commission %age -------------------------------------------------
        '            dblCommissionCustomerPage = POFxn.GetCommissionPage("01", dtEDIHdr.Rows(0).Item("CustomerID"), dtEDIHdr.Rows(0).Item("DeptID"), dtEDIDtl.Rows(intLoop).Item("ProductID"))
        '            dblCommissionVendorPage = POFxn.GetCommissionPage("02", dtEDIHdr.Rows(0).Item("VendorID"), "", dtEDIDtl.Rows(intLoop).Item("ProductID"))
        '            ' -------------------------------------------------------------------------

        '            ' -- Load Existing PO Item Details ----------------------------------------
        '            sreNewPOItemHdrID = Trim(dtEDIDtl.Rows(intLoop).Item("POItemHdrID"))
        '            strQry = " Select d1.pRowID, d1.POID, ISNULL(gdProd.numVal2,0) As IsColor, " & _
        '                " ISNULL(d1.ItemID,'') As ItemID, " & _
        '                " ISNULL(d1.ColorID,'') As ColorID, " & _
        '                " d1.CustomerItemRef, d1.CustomerItemDescr, d1.VendorItemRef, d1.UPCNo As Barcode, " & _
        '                " d1.Qty, ISNULL(d1.ShippedQty,0) As ShippedQty, d1.Price, " & _
        '                " d1.DeliveryDt, d1.ConfirmDelDt, d1.ExFactory, d1.ExtendedDt, d1.InDCDate, d1.InStoreDate, " & _
        '                " d1.LDP, d1.IPQty, d1.OPQty, d1.Destination, ISNULL(d1.ShipModeID,'') As ShipModeID, " & _
        '                " ISNULL(d1.PortofLoadingID,'') As PortofLoadingID, ISNULL(d1.PortofDischargeID,'') As PortofDischargeID, " & _
        '                " " & _
        '                " (Select Max(POItemDtl.EndDt) From POItemDtl Where POItemDtl.POItemHdrID = d1.pRowID) As MinConfirmDelDt, " & _
        '                " (Select Count(*) From POItemHdrDeliveryExtension DlyExtn Where DlyExtn.POItemHdrID = d1.pRowID) As NoOfExtension, " & _
        '                " " & _
        '                " d1.Status, 0 As IsMapped " & _
        '                " From POItemHdr d1 " & _
        '                " Left Join ItemMst it On it.pRowID = d1.ItemID " & _
        '                " Left Join GenMst gdProd on gdProd.GenID = '035' And gdProd.pGenRowID = it.ProdID " & _
        '                " Where d1.POID = '" & strPOID & "' And d1.pRowID = '" & sreNewPOItemHdrID & "' " & _
        '                " Order by CustomerItemRef, ColorID "
        '            DataSet = CommonFxn.GetData(strQry)
        '            ' -------------------------------------------------------------------------

        '            If DataSet.Tables(0).Rows.Count < 1 Then
        '                ' -- Insert PO Item Header Details ----------------------------------------
        '                sreNewPOItemHdrID = CommonFxn.GenerateNewID("POItemHdr")
        '                strQry = " Insert into POItemHdr(pRowID, LocID, POID, ItemID, ColorID, SizeGroupID, " & _
        '                    " ItemSet, CustomerItemRef, CustomerItemDescr, VendorItemRef, UPCNo, BarCodeCaption, " & _
        '                    " UnitID, CommissionCustomerPage, CommissionVendorPage, Qty, Price, LDP, IPQty, OPQty, " & _
        '                    " DeliveryDt, ConfirmDelDt, ETD, ExFactory, " & _
        '                    " UnitID, ShipModeID, PortofLoadingID, PortofDischargeID, Destination, " & _
        '                    " Status, recDirty, recEnable, recUser) " & _
        '                    " values ( '" & sreNewPOItemHdrID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
        '                    " '" & strPOID & "', " & _
        '                    " " & IIf(Trim(dtEDIDtl.Rows(intLoop).Item("ItemID")) = "", "Null", "'" & dtEDIDtl.Rows(intLoop).Item("ItemID") & "'") & ", " & _
        '                    " " & IIf(Trim(dtEDIDtl.Rows(intLoop).Item("ColorID")) = "", "Null", "'" & dtEDIDtl.Rows(intLoop).Item("ColorID") & "'") & ", " & _
        '                    " " & IIf(Trim(dtEDIDtl.Rows(intLoop).Item("SizeGroupID")) = "", "Null", "'" & dtEDIDtl.Rows(intLoop).Item("SizeGroupID") & "'") & ", " & _
        '                    " '" & Replace(FrontObject.removeZeros(dtEDIDtl.Rows(intLoop).Item("ItemNo")), "'", "''") & "', " & _
        '                    " '" & Replace(dtEDIDtl.Rows(intLoop).Item("CustomerItemRef"), "'", "''") & "', " & _
        '                    " '" & Replace(dtEDIDtl.Rows(intLoop).Item("CustomerItemDescr"), "'", "''") & "', " & _
        '                    " '" & Replace(dtEDIDtl.Rows(intLoop).Item("VendorItemRef"), "'", "''") & "', " & _
        '                    " '" & Replace(dtEDIDtl.Rows(intLoop).Item("BarCode"), "'", "''") & "', " & _
        '                    " 'UPC', null, " & dblCommissionCustomerPage & ", " & dblCommissionVendorPage & ", " & _
        '                    " " & dtEDIDtl.Rows(intLoop).Item("MasterQty") & ", " & _
        '                    " " & dtEDIDtl.Rows(intLoop).Item("MasterPrice") & ", " & _
        '                    " " & dtEDIDtl.Rows(intLoop).Item("MasterLDP") & ", " & _
        '                    " " & dtEDIDtl.Rows(intLoop).Item("MasterIPQty") & ", " & _
        '                    " " & dtEDIDtl.Rows(intLoop).Item("MasterOPQty") & ", " & _
        '                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIDtl.Rows(intLoop).Item("MasterDeliveryDt"), intDtFormat), intDtFormat) & ", " & _
        '                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIDtl.Rows(intLoop).Item("MasterConfirmDelDt"), intDtFormat), intDtFormat) & ", " & _
        '                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIDtl.Rows(intLoop).Item("MasterConfirmDelDt"), intDtFormat), intDtFormat) & ", " & _
        '                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIDtl.Rows(intLoop).Item("MasterExFactory"), intDtFormat), intDtFormat) & ", " & _
        '                    " " & IIf(Trim(dtEDIDtl.Rows(intLoop).Item("UnitID")) = "", "Null", "'" & dtEDIDtl.Rows(intLoop).Item("UnitID") & "'") & ", " & _
        '                    " " & IIf(Trim(dtEDIDtl.Rows(intLoop).Item("ShipModeID")) = "", "Null", "'" & dtEDIDtl.Rows(intLoop).Item("ShipModeID") & "'") & ", " & _
        '                    " " & IIf(Trim(dtEDIDtl.Rows(intLoop).Item("PortofLoadingID")) = "", "Null", "'" & dtEDIDtl.Rows(intLoop).Item("PortofLoadingID") & "'") & ", " & _
        '                    " " & IIf(Trim(dtEDIDtl.Rows(intLoop).Item("PortofDischargeID")) = "", "Null", "'" & dtEDIDtl.Rows(intLoop).Item("PortofDischargeID") & "'") & ", " & _
        '                    " '" & Replace(dtEDIDtl.Rows(intLoop).Item("MasterDestination"), "'", "''") & "', " & _
        '                    " " & IIf(dtEDIDtl.Rows(intLoop).Item("MasterStatus") < 50, "0", "50") & ", " & _
        '                    " 1, 1, '" & CommonFxn.User.ID & "')"
        '                If CommonFxn.ExecuteQuery(strQry) < 0 Then
        '                    ErrorCode2Msg("Could not Insert Item / Set details in Item Header Table")
        '                    Return False
        '                End If
        '                ' -------------------------------------------------------------------------

        '                ' -- Insert PO Item Detail ------------------------------------------------
        '                sreNewPOItemDtlID = CommonFxn.GenerateNewID("POItemDtl")
        '                strQry = "Insert into POItemDTL (pRowID, LocID, POItemHdrID, ItemID, ColorID, " & _
        '                    " QtySet, OrderQty, recDirty, recEnable, recUser) " & _
        '                    " values ( '" & sreNewPOItemDtlID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
        '                    " '" & sreNewPOItemHdrID & "', " & _
        '                    " '" & Trim(dtEDIDtl.Rows(intLoop).Item("ItemID")) & "', " & _
        '                    " " & IIf(Trim(dtEDIDtl.Rows(intLoop).Item("ColorID")) = "", "Null", "'" & dtEDIDtl.Rows(intLoop).Item("ColorID") & "'") & ", " & _
        '                    " 1, " & dtEDIDtl.Rows(intLoop).Item("MasterQty") & ", " & _
        '                    " 1, 1, '" & CommonFxn.User.ID & "')"
        '                If CommonFxn.ExecuteQuery(strQry) < 0 Then
        '                    ErrorCode2Msg("Could not Insert Item details in Item Detail Table")
        '                    Return False
        '                End If
        '                ' -------------------------------------------------------------------------
        '                POFxn.InsertModLogIfSKUAddedAfterTnA(strPOID, sreNewPOItemHdrID, IIf(Trim(dtEDIDtl.Rows(intLoop).Item("CustomerItemRef")) <> "", Trim(dtEDIDtl.Rows(intLoop).Item("CustomerItemRef")), FrontObject.removeZeros(dtEDIDtl.Rows(intLoop).Item("ItemNo"))))
        '            Else
        '                ' -- Update PO Item Header Details ----------------------------------------
        '                sreNewPOItemHdrID = Trim(DataSet.Tables(0).Rows(0).Item("pRowID"))

        '                strQry = " Update POItemHdr set "
        '                If IsDBNull(DataSet.Tables(0).Rows(0).Item("MinConfirmDelDt")) Then   ' TnA not Made
        '                    If Trim(dtEDIDtl.Rows(intLoop).Item("ItemID")) <> "" Then strQry &= " ItemID = '" & dtEDIDtl.Rows(intLoop).Item("ItemID") & "', "
        '                    If Trim(dtEDIDtl.Rows(intLoop).Item("ItemNo")) <> "" Then strQry &= " ItemSet = '" & Replace(FrontObject.removeZeros(dtEDIDtl.Rows(intLoop).Item("ItemNo")), "'", "''") & "', "
        '                End If
        '                If Not IsDBNull(dtEDIDtl.Rows(intLoop).Item("MasterConfirmDelDt")) Then
        '                    If Not IsDBNull(DataSet.Tables(0).Rows(0).Item("ExtendedDt")) Then        ' Already Extended
        '                        intDays = DateDiff(DateInterval.Day, DataSet.Tables(0).Rows(0).Item("ExtendedDt"), dtEDIDtl.Rows(intLoop).Item("MasterConfirmDelDt"))
        '                        If intDays < 0 Then
        '                            ErrorCode2Msg(Trim(dtEDIDtl.Rows(intLoop).Item("CustomerItemRef")) & " is already extended to " & CommonFxn.DateCheck.DateToString(DataSet.Tables(0).Rows(0).Item("ExtendedDt"), intDtFormat, True, True) & ".  Cannot prepone the Delivery Confirmation!")
        '                            Return False
        '                        ElseIf intDays > 0 Then
        '                            strQry &= " ExtendedDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIDtl.Rows(intLoop).Item("MasterConfirmDelDt"), intDtFormat), intDtFormat) & ", "
        '                            ' Save Extended Delivery Date
        '                            strDlyExtRowID = CommonFxn.GenerateNewID("POItemHdrDeliveryExtension")
        '                            strSQL = " Insert into POItemHdrDeliveryExtension (pRowID, LocID, POItemHdrID, " & _
        '                                " ExtendedDt, ExFactory, ExtnRemarks, recDirty, recEnable, recUser) " & _
        '                                " values( '" & strDlyExtRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
        '                                " '" & Trim(sreNewPOItemHdrID) & "', " & _
        '                                " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIDtl.Rows(intLoop).Item("MasterConfirmDelDt"), intDtFormat), intDtFormat) & ", " & _
        '                                " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIDtl.Rows(intLoop).Item("MasterExFactory"), intDtFormat), intDtFormat) & ", " & _
        '                                " '" & Replace("Delivery extended through EDI", "'", "''") & "', " & _
        '                                " 1, 1, '" & CommonFxn.User.ID & "')"
        '                            If CommonFxn.ExecuteQuery(strSQL) < 0 Then
        '                                ErrorCode2Msg("Could not update Delivery Extension Log for " & Trim(dtEDIDtl.Rows(intLoop).Item("CustomerItemRef")) & "!")
        '                                Return False
        '                            End If
        '                            POFxn.InsertModLog("041", sreNewPOItemHdrID, "POItemHdr", "Delivery date is extended to " & CommonFxn.DateCheck.DateToString(dtEDIDtl.Rows(intLoop).Item("MasterConfirmDelDt"), intDtFormat, True, False) & "")
        '                        Else
        '                            ' Do Nothing
        '                        End If
        '                    ElseIf Not IsDBNull(DataSet.Tables(0).Rows(0).Item("MinConfirmDelDt")) Then    ' TnA is made
        '                        intDays = DateDiff(DateInterval.Day, DataSet.Tables(0).Rows(0).Item("MinConfirmDelDt"), dtEDIDtl.Rows(intLoop).Item("MasterConfirmDelDt"))
        '                        If intDays < 0 Then
        '                            ErrorCode2Msg("TnA has been made for " & Trim(dtEDIDtl.Rows(intLoop).Item("CustomerItemRef")) & ". Cannot comfirm delivery prior to " & CommonFxn.DateCheck.DateToString(DataSet.Tables(0).Rows(0).Item("MinConfirmDelDt"), intDtFormat, True, True) & "!")
        '                            Return False
        '                        Else
        '                            blnUpdateConfDelivery = True
        '                        End If
        '                    Else
        '                        blnUpdateConfDelivery = True
        '                    End If
        '                End If
        '                If blnUpdateConfDelivery Then
        '                    strQry &= " ConfirmDelDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIDtl.Rows(intLoop).Item("MasterConfirmDelDt"), intDtFormat), intDtFormat) & ", "
        '                    POFxn.InsertModLog(dtEDIDtl.Rows(intLoop), DataSet.Tables(0).Rows(0), "MasterConfirmDelDt", "ConfirmDelDt", "037", sreNewPOItemHdrID, "POItemHdr", "Conf. Delivery date changed from #old# to #new#", "D", intDtFormat)
        '                End If

        '                If dtEDIDtl.Rows(intLoop).Item("MasterStatus") = 50 And DataSet.Tables(0).Rows(0).Item("Status") <> 50 Then
        '                    intStatus = IIf(DataSet.Tables(0).Rows(0).Item("ShippedQty") > 0, "65", "50")
        '                    strQry &= " Status = " & intStatus & ", "
        '                    POFxn.InsertModLog(IIf(intStatus = 50, "047", "048"), sreNewPOItemHdrID, "POItemHdr", "PO Item Status changed to " & IIf(intStatus = 50, "Cancelled", "Closed"))

        '                ElseIf dtEDIDtl.Rows(intLoop).Item("MasterStatus") < 50 And DataSet.Tables(0).Rows(0).Item("Status") = 50 Then
        '                    strQry &= " Status = 0, "
        '                End If

        '                If Not IsDBNull(dtEDIDtl.Rows(intLoop).Item("MasterDeliveryDt")) Then strQry &= " DeliveryDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIDtl.Rows(intLoop).Item("MasterDeliveryDt"), intDtFormat), intDtFormat) & ", "
        '                If Not IsDBNull(dtEDIDtl.Rows(intLoop).Item("MasterExFactory")) Then strQry &= " ExFactory = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtEDIDtl.Rows(intLoop).Item("MasterExFactory"), intDtFormat), intDtFormat) & ", "

        '                If Trim(dtEDIDtl.Rows(intLoop).Item("ColorID")) <> "" Then strQry &= " ColorID = '" & dtEDIDtl.Rows(intLoop).Item("ColorID") & "', "
        '                If Trim(dtEDIDtl.Rows(intLoop).Item("CustomerItemRef")) <> "" Then strQry &= " CustomerItemRef = '" & Replace(Trim(dtEDIDtl.Rows(intLoop).Item("CustomerItemRef")), "'", "''") & "', "
        '                If Trim(dtEDIDtl.Rows(intLoop).Item("CustomerItemDescr")) <> "" Then strQry &= " CustomerItemDescr = '" & Replace(dtEDIDtl.Rows(intLoop).Item("CustomerItemDescr"), "'", "''") & "', "
        '                If Trim(dtEDIDtl.Rows(intLoop).Item("VendorItemRef")) <> "" Then strQry &= " VendorItemRef = '" & Replace(dtEDIDtl.Rows(intLoop).Item("VendorItemRef"), "'", "''") & "', "
        '                If Trim(dtEDIDtl.Rows(intLoop).Item("BarCode")) <> "" Then strQry &= " UPCNo = '" & Replace(dtEDIDtl.Rows(intLoop).Item("BarCode"), "'", "''") & "', "

        '                If dtEDIDtl.Rows(intLoop).Item("MasterQty") > 0 Then strQry &= " Qty = " & dtEDIDtl.Rows(intLoop).Item("MasterQty") & ", "
        '                If dtEDIDtl.Rows(intLoop).Item("MasterPrice") > 0 Then strQry &= " Price = " & dtEDIDtl.Rows(intLoop).Item("MasterPrice") & ", "
        '                If dtEDIDtl.Rows(intLoop).Item("MasterLDP") > 0 Then strQry &= " LDP = " & dtEDIDtl.Rows(intLoop).Item("MasterLDP") & ", "
        '                If dtEDIDtl.Rows(intLoop).Item("MasterIPQty") > 0 Then strQry &= " IPQty = " & dtEDIDtl.Rows(intLoop).Item("MasterIPQty") & ", "
        '                If dtEDIDtl.Rows(intLoop).Item("MasterOPQty") > 0 Then strQry &= " OPQty = " & dtEDIDtl.Rows(intLoop).Item("MasterOPQty") & ", "

        '                If Trim(dtEDIDtl.Rows(intLoop).Item("UnitID")) <> "" Then strQry &= " UnitID = '" & Trim(dtEDIDtl.Rows(intLoop).Item("UnitID")) & "', "
        '                If Trim(dtEDIDtl.Rows(intLoop).Item("ShipModeID")) <> "" Then strQry &= " ShipModeID = '" & Trim(dtEDIDtl.Rows(intLoop).Item("ShipModeID")) & "', "
        '                If Trim(dtEDIDtl.Rows(intLoop).Item("PortofLoadingID")) <> "" Then strQry &= " PortofLoadingID = '" & Trim(dtEDIDtl.Rows(intLoop).Item("PortofLoadingID")) & "', "
        '                If Trim(dtEDIDtl.Rows(intLoop).Item("PortofDischargeID")) <> "" Then strQry &= " PortofDischargeID = '" & Trim(dtEDIDtl.Rows(intLoop).Item("PortofDischargeID")) & "', "
        '                If Trim(dtEDIDtl.Rows(intLoop).Item("MasterDestination")) <> "" Then strQry &= " Destination = '" & Replace(dtEDIDtl.Rows(intLoop).Item("MasterDestination"), "'", "''") & "', "

        '                strQry &= " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
        '                    " Where pRowID = '" & sreNewPOItemHdrID & "' "
        '                If CommonFxn.ExecuteQuery(strQry) < 0 Then
        '                    ErrorCode2Msg("Could not Update Header Information!")
        '                    Return False
        '                End If
        '                '' -------------------------------------------------------------------------

        '                ' -- Update PO Item Detail ------------------------------------------------
        '                strQry = "Update POItemDtl set "
        '                If IsDBNull(DataSet.Tables(0).Rows(0).Item("MinConfirmDelDt")) Then   ' TnA not Made
        '                    If Trim(dtEDIDtl.Rows(intLoop).Item("ItemID")) <> "" Then strQry &= " ItemID = '" & dtEDIDtl.Rows(intLoop).Item("ItemID") & "', "
        '                End If
        '                If Trim(dtEDIDtl.Rows(intLoop).Item("ColorID")) <> "" Then strQry &= " ColorID = '" & dtEDIDtl.Rows(intLoop).Item("ColorID") & "', "
        '                If dtEDIDtl.Rows(intLoop).Item("MasterQty") > 0 Then strQry &= " OrderQty = " & dtEDIDtl.Rows(intLoop).Item("MasterQty") & ", "
        '                strQry &= "  " & _
        '                    " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
        '                    " Where pRowID = '" & sreNewPOItemHdrID & "' "
        '                If CommonFxn.ExecuteQuery(strQry) < 0 Then
        '                    ErrorCode2Msg("Could not Update Item details in Item Detail Table")
        '                    Return False
        '                End If
        '                ' -------------------------------------------------------------------------
        '                POFxn.InsertModLog(dtEDIDtl.Rows(intLoop), DataSet.Tables(0).Rows(0), "MasterQty", "Qty", "031", sreNewPOItemHdrID, "POItemHdr", "Qty changed from #old# to #new#", "N")
        '                POFxn.InsertModLog(dtEDIDtl.Rows(intLoop), DataSet.Tables(0).Rows(0), "MasterPrice", "Price", "032", sreNewPOItemHdrID, "POItemHdr", "Price changed from #old# to #new#", "N", 4)
        '                POFxn.InsertModLog(dtEDIDtl.Rows(intLoop), DataSet.Tables(0).Rows(0), "MasterDeliveryDt", "DeliveryDt", "036", sreNewPOItemHdrID, "POItemHdr", "Delivery date changed from #old# to #new#", "D", intDtFormat)
        '                POFxn.InsertModLog(dtEDIDtl.Rows(intLoop), DataSet.Tables(0).Rows(0), "MasterExFactory", "ExFactory", "038", sreNewPOItemHdrID, "POItemHdr", "Ex-factory date changed from #old# to #new#", "D", intDtFormat)
        '            End If
        '            ' -------------------------------------------------------------------------
        '        End If
        '    Next

        '    Return True
        'End Function
        'Private Function GetNewPODefault(ByVal drEDI As DataRow) As Collection
        '    Dim strValue As String
        '    Dim dCol As New Collection

        '    ' -- Load Default Values --------------------------------------------------
        '    ' Get Customer's Vendor Code
        '    strQry = " Select TOP 1 CustomerCode From POHdr " & _
        '        " Where CustomerID = '" & Trim(drEDI.Item("CustomerID")) & "' " & _
        '        "       And VendorID = '" & Trim(drEDI.Item("VendorID")) & "' " & _
        '        "       And CustomerCode <> '' " & _
        '        " Order by pRowID Desc "
        '    ' Get Min Color For Customer And Vendor
        '    strQry &= "          " & Chr(253) & "            " & _
        '      " Select ISNULL(Min(NewColorID),2) As NewColorID from AssoColor " & _
        '      " Where AssoID in ('" & Trim(dtEDIHdr.Rows(0).Item("CustomerID")) & "', '" & Trim(dtEDIHdr.Rows(0).Item("VendorID")) & "')"
        '    DataSet = CommonFxn.GetData(strQry)
        '    ' -------------------------------------------------------------------------

        '    '-------- Get Customer's Vendor Code ----------------------------------
        '    strValue = ""
        '    If DataSet.Tables(0).Rows.Count > 0 Then strValue = DataSet.Tables(0).Rows(0).Item("CustomerCode")
        '    dCol.Add(strValue, "CustomerCode")
        '    ' -------------------------------------------------------------------------

        '    '-------- Get Color Code --------------------------------------------------
        '    strValue = ""
        '    If DataSet.Tables(1).Rows.Count > 0 Then strValue = DataSet.Tables(1).Rows(0).Item("NewColorID")
        '    dCol.Add(strValue, "ColorID")
        '    ' -------------------------------------------------------------------------

        '    '-------- Get Default Status for New PO -----------------------------------
        '    strValue = "00"
        '    If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~06")) > 0 Then
        '        strQry = FrontObject.RetrieveInfo("SubTeamHdr", "pRowID = '" & Trim(drEDI.Item("MRID")) & "'", "AutoApprovePO")
        '        If Val(strQry) < 1 Then
        '            strValue = Format(Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~06")), "00")
        '        End If
        '    End If
        '    dCol.Add(strValue, "Status")
        '    ' -------------------------------------------------------------------------
        '    Return dCol
        'End Function
#End Region
#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.POEDIEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            Page.ClientScript.RegisterClientScriptInclude("EDIJSJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/EDI/EDIJS.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('POEDIENTRY', POEDIEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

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

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class


End Namespace
