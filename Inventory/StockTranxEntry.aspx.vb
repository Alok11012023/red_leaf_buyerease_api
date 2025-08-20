Imports C1.Web.UI.Controls.C1Menu
Namespace BuyerEaseBH

    Partial Class StockTranxEntry
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Dim ds As DataSet
        Public dtHdr, dtItem, dt_ChlIssueAgainstRec As DataTable
        Public strOptionID, strTrxTypeID, strTrxTypeDs, strChallanHdrID, strStoreID, strCompanyID, strItemIDUpdatedViaChildForm, strSearchPageForString, strQry, strAuditLog, strHelpValue, strNewHelpValue, strMaterialType, strFeedBackEntry As String
        Public intDtFormat, intMode, intPageSize, intSelectedPage, intTotalPages, intSuccess, intCloseMe As Integer
        Public blnDelete, blnApprove, blnMatInsp, blnErr As Boolean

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

#Region " Load Form "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(StockTranxEntry))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strStoreID = Trim(Request("StoreID"))
            strTrxTypeID = Trim(Request("TrxTypeID"))
            strChallanHdrID = Trim(Request("ChallanHdrID"))
            strMaterialType = IIf(strOptionID = "302021000", "1", "0") '------------Added By Vinay Kumar Rai-------OptionID=302021000 is for FG and 302022000 is for RM 
            strFeedBackEntry = ""
            strFeedBackEntry = Trim(Request("FeedbackParam"))

            If Trim(Request("hdChallanHdrID")) <> "" Then strChallanHdrID = Trim(Request("hdChallanHdrID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = 0 ' IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            ' ----- Work on Paging ---------------------------------------------
            strItemIDUpdatedViaChildForm = Trim(Request("hdItemIDNot2Save"))
            strSearchPageForString = Trim(Request("hdSearchPageForString"))

            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' ------------------------------------------------------------------

            If Not LoadData() Then Response.Redirect(CommonFxn.GErrorPage)
            ErrorCode2Msg()
            btnUpdate.Attributes.Add("onclick", "return CallSubmit()")
            btnReady.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to READY the " & Trim(dtHdr.Rows(0).Item("TrxTypeName")) & "')")
            btnCancel.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to CANCEL the " & Trim(dtHdr.Rows(0).Item("TrxTypeName")) & "')")
            btnApprove.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to Approve the " & Trim(dtHdr.Rows(0).Item("TrxTypeName")) & "')")
            btnDelete.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to DELETE the " & Trim(dtHdr.Rows(0).Item("TrxTypeName")) & "')")
            If Val(strTrxTypeID) = 81 Then cboYear.Attributes.Add("onchange", "javascript:FinYearChange(this.value)")

            Me.Title = strTrxTypeDs
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#End Region

#Region " Load Data "
        Private Function LoadData() As Boolean
            Dim strQry As String
            Dim dRow As DataRow
            Dim IsChallanUsed As Boolean

            ' -- Load Header -----------------------------------------
            strQry = " Select cHdr.pRowID, cHdr.TrxDt, cHdr.StockDt, cHdr.ChallanNo, cHdr.ChallanSrNo, " & _
                " cHdr.TrxType, ISNULL(opt.OptionName,'') As TrxTypeName, cHdr.recType, cHdr.Remarks, cHdr.Status, " & _
                " " & _
                " ISNULL(cHdr.StoreID,'') As StoreID, ISNULL(gdStore.MainDescr,'') As StoreName, " & _
                " ISNULL(cHdr.CompanyID,'') As CompanyID, ISNULL(gdCompany.DisplayName,'') As CompanyName, " & _
                " ISNULL(cHdr.FinYearID,'') As FinYearID, ISNULL(FinYr.YearName,'') As FinYearName, " & _
                " ISNULL(cHdr.VendorID,'') As VendorID, ISNULL(gdVendor.DisplayName,'') As VendorName, " & _
                " ISNULL(cHdr.ToStoreID,'') As ToStoreID, ISNULL(gdStore2.MainDescr,'') As ToStoreName, ISNULL(gdStore2.NumVal3,0) As ToStoreType, " & _
                " " & _
                " cHdr.ChallanRefNo, cHdr.ChallanRefDt, " & _
                " ISNULL(cHdr.ChallanRefID,'') As ChallanRefID, ISNULL(cIssueRef.ChallanNo,'') As RefIssueChallanNo, cIssueRef.StockDt As RefIssueChallanDt, " & _
                " ISNULL(cRecvRef.pRowID,'') As RefRecvChallanID, ISNULL(cRecvRef.ChallanNo,'') As RefRecvChallanNo, cRecvRef.StockDt As RefRecvChallanDt, " & _
                " ISNULL(cHdr.InvoiceRefID,'') As InvoiceRefID, ISNULL(iHdrRef.InvNo,'') As RefInvoiceNo, " & _
                " iHdrRef.InvDt As RefInvoiceDt, iHdrRefVsl.ETD As RefVesselETD, iHdrRefVsl.ActETD as RefVesselActETD, " & _
                " " & _
                " (Select Count(*) from Enclosures e1 Where e1.ContextType = '36' And e1.ContextID = cHdr.pRowID) As EnclCount, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",cHdr.recAddDt) recAddDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",cHdr.recDt) recDt, " & _
                " ISNULL(um.UserName,'') As recUserName, ISNULL(Addum.UserName,'') As recAddUserName, " & _
                " cHdr.recEnable, cHdr.recDirty " & _
                " From ChallanHdr cHdr " & _
                " Inner Join GenMst gdStore on gdStore.pGenRowID = cHdr.StoreID " & _
                " Inner Join OptionTable opt on opt.OptionID Like '900071%' And Substring(opt.OptionID,8,2) = cHdr.TrxType " & _
                " Inner Join Assoheader gdCompany on gdCompany.pRowID = cHdr.CompanyID " & _
                " Inner Join FinancialYear FinYr on FinYr.pRowID = cHdr.FinYearID " & _
                " Left Join Assoheader gdVendor on gdVendor.pRowID = cHdr.VendorID " & _
                " Left Join GenMst gdStore2 on gdStore2.pGenRowID = cHdr.ToStoreID " & _
                " Left Join ChallanHdr cIssueRef on cIssueRef.pRowID = cHdr.ChallanRefID " & _
                " Left Join ChallanHdr cRecvRef on cRecvRef.ChallanRefID = cHdr.pRowID " & _
                " Left Join InvoiceHdr iHdrRef on iHdrRef.pRowID = cHdr.InvoiceRefID " & _
                " Left join VesselAWBDtl iHdrRefAWB On iHdrRefAWB.pRowID = iHdrRef.AWBNo " & _
                " Left join VesselHeader iHdrRefVsl On iHdrRefVsl.pRowID = iHdrRefAWB.VesselHdrID " & _
                " Left Join UserMaster um On um.pUserID = cHdr.recUser " & _
                " Left Join UserMaster Addum On Addum.pUserID = cHdr.recAddUser " & _
                " Where cHdr.pRowID = '" & Trim(strChallanHdrID) & "' "
            ds = CommonFxn.GetData(strQry)
            dtHdr = ds.Tables(0)
            ' --------------------------------------------------------

            ' -- Set Add Mode ----------------------------------------
            If dtHdr.Rows.Count < 1 Then        ' Add Mode
                intMode = 1
                strChallanHdrID = ""
                dRow = dtHdr.NewRow()
                dRow.Item("pRowID") = "" : dRow.Item("TrxDt") = Date.Now : dRow.Item("StockDt") = Date.Now
                dRow.Item("recType") = "" : dRow.Item("TrxType") = strTrxTypeID
                dRow.Item("ChallanNo") = "" : dRow.Item("ChallanSrNo") = 0
                dRow.Item("TrxTypeName") = FrontObject.RetrieveInfo("OptionTable", "OptionID = '9000710" & Format(Val(strTrxTypeID), "00") & "'", "OptionName")

                dRow.Item("StoreID") = "" : dRow.Item("StoreName") = ""
                dRow.Item("CompanyID") = "" : dRow.Item("CompanyName") = ""
                dRow.Item("FinYearID") = "" : dRow.Item("FinYearName") = ""
                'If InStr("__11__36__46__13__23__33__53__14__24__34__54__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then
                dRow.Item("VendorID") = "" : dRow.Item("VendorName") = ""
                'End If
                dRow.Item("ToStoreID") = "" : dRow.Item("ToStoreName") = ""



                dRow.Item("ChallanRefNo") = "" : dRow.Item("ChallanRefDt") = DBNull.Value
                dRow.Item("ChallanRefID") = "" : dRow.Item("RefIssueChallanNo") = "" : dRow.Item("RefIssueChallanDt") = DBNull.Value
                dRow.Item("RefRecvChallanID") = "" : dRow.Item("RefRecvChallanNo") = "" : dRow.Item("RefRecvChallanDt") = DBNull.Value
                dRow.Item("InvoiceRefID") = "" : dRow.Item("RefInvoiceNo") = "" : dRow.Item("RefInvoiceDt") = DBNull.Value

                dRow.Item("recDt") = Format(Now, "dd/MMM/yyyy")
                dRow.Item("recAddDt") = Format(Now, "dd/MMM/yyyy")
                dRow.Item("recUserName") = CommonFxn.User.Name
                dRow.Item("recAddUserName") = CommonFxn.User.Name
                dRow.Item("Remarks") = ""
                dRow.Item("Status") = 0 : dRow.Item("EnclCount") = 0 : dRow.Item("recEnable") = 0 : dRow.Item("recDirty") = 0
                dtHdr.Rows.Add(dRow)
                strStoreID = "" : strCompanyID = ""
            Else
                intMode = 0
                strTrxTypeID = dtHdr.Rows(0).Item("TrxType")
                strStoreID = dtHdr.Rows(0).Item("StoreID")
                strCompanyID = dtHdr.Rows(0).Item("CompanyID")
                ' Audit Trail
                strAuditLog = "Created on " & Format(dtHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
                If dtHdr.Rows(0).Item("recAddDt") < dtHdr.Rows(0).Item("recDt") Then
                    strAuditLog &= ", last modified on " & Format(dtHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                End If
                strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recUserName"))
            End If
            ' --------------------------------------------------------

            If Not IsPostBack And Trim(strChallanHdrID) = "" Then
                '----- Load Combo -------------------------------------------------
                strQry = " pGenRowID in (Select ur.ExtraParam From UserRight ur " & _
                    " Where ur.ExtraParam = GenMst.pGenRowID And ur.UserID = '" & CommonFxn.User.ID & "' " & _
                    " And ur.OptionID = '" & Trim(Mid(strOptionID, 1, 6)) & "001" & "')"
                FrontObject.FillGenDef(cboStores, "445", "", strQry)
                FrontObject.FillCompany(cboCompany)

                If Val(strTrxTypeID) = 81 Then FrontObject.FillFiscalYear(cboYear)
                '------------------------------------------------------------------

                '----- Set Combo --------------------------------------------------
                FrontObject.FindDropDown(cboStores, Trim(strStoreID))
                If Val(strTrxTypeID) = 81 Then
                    strQry = CommonFxn.GetFiscalYear().Item("FiscalYearID")
                    FrontObject.FindDropDown(cboYear, strQry)
                    strQry = GetFinYearOpeningDate(cboYear.SelectedValue)
                    If Trim(strQry) <> "" Then
                        dtHdr.Rows(0).Item("StockDt") = CommonFxn.DateCheck.GetStringToDate(strQry, intDtFormat)
                    End If
                End If
                '------------------------------------------------------------------
            End If

            '----- Check Mode -------------------------------------------------
            If Trim(strChallanHdrID) = "" Then
                If Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001") Then Return False
            Else
                If dtHdr.Rows(0).Item("Status") < 20 And CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011", Trim(dtHdr.Rows(0).Item("StoreID"))) Then
                    intMode = 2
                End If
                blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021", Trim(dtHdr.Rows(0).Item("StoreID")))
                blnApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "012", Trim(dtHdr.Rows(0).Item("StoreID")))
            End If

            blnMatInsp = CommonFxn.GetOption("302027000") AndAlso InStr("_11_13_31_", "_" & Trim(strTrxTypeID) & "_") > 0 AndAlso strMaterialType = "0"

            '------------------------------------------------------------------

            '----- Load Item Details ------------------------------------------
            LoadItemDetails()
            '------------------------------------------------------------------

            '----- Set Caption ------------------------------------------------
            strTrxTypeDs = "Stock Transactions - " & Trim(dtHdr.Rows(0).Item("TrxTypeName"))
            '------------------------------------------------------------------

            '----- Set Objects ------------------------------------------------
            cboStores.Visible = Trim(strChallanHdrID) = "" And intMode > 0 And cboStores.Items.Count > 1
            cboCompany.Visible = Trim(strChallanHdrID) = "" And intMode > 0 And cboCompany.Items.Count > 0
            cboYear.Visible = Trim(strChallanHdrID) = "" And intMode > 0 And Val(strTrxTypeID) = 81 And cboYear.Items.Count > 1

            IsChallanUsed = POFxn.IsChallanInUse(strTrxTypeID, strChallanHdrID)

            btnUpdate.Visible = intMode > 0
            btnCalculateOpeningBalance.Visible = intMode > 0 And Val(strTrxTypeID) = 81

            btnReady.Visible = Trim(strChallanHdrID) <> "" And intMode > 0 _
                And dtHdr.Rows(0).Item("Status") < 20 And dtItem.Select("Qty+PhysicalStockQty > 0").Length > 0
            btnDelete.Visible = Trim(strChallanHdrID) <> "" And blnDelete And dtHdr.Rows(0).Item("Status") < 20

            'Old 25APR 2015 DK
            'btnApprove.Visible = Trim(strChallanHdrID) <> "" And blnApprove And Val(strTrxTypeID) = 86 And dtHdr.Rows(0).Item("Status") = 20
            btnApprove.Visible = Trim(strChallanHdrID) <> "" And blnApprove And dtHdr.Rows(0).Item("Status") = 20


            btnCancel.Visible = Trim(strChallanHdrID) <> "" And (intMode > 0 Or blnApprove) And dtHdr.Rows(0).Item("Status") <> 50 And dtHdr.Rows(0).Item("Status") > 0 _
                And Not IsChallanUsed And (blnApprove Or dtHdr.Rows(0).Item("Status") <> 65) ' If Approved, need Approval rights to Cancel

            btnRework.Visible = Trim(strChallanHdrID) <> "" And (intMode > 0 Or blnApprove) And dtHdr.Rows(0).Item("Status") > 0 _
                And Not IsChallanUsed And (blnApprove Or dtHdr.Rows(0).Item("Status") <> 65) ' If Approved, need Approval rights to Rework

            BuildDocMenu()
            '------------------------------------------------------------------
            Return True
        End Function

#Region " Load Item Data "
        Private Sub LoadItemDetails()

            ' == Load Challan Details ===================================================================================
            ' ----- Build Query ------------------------------------------------
            If Val(strMaterialType) = 1 Then
                strQry = " Select Convert(int,0) as SrNo, cDtl.recType, ISNULL(cDtl.ItemID,'') As ItemID, ISNULL(itm.ItemNo,'') As ItemNo, " & _
                    " ISNULL(itm.IntroCode,'') As ItemRef, ISNULL(itm.ItemDescr,'') As ItemDescr, " & _
                    " ISNULL(gdProd.numVal2,0) As IsColor, ISNULL(gdProd.numVal3,0) As IsSize, ISNULL(gdProd.numVal4,0) As IsExpiry, " & _
                    " ISNULL(cDtl.ColorID,'') As ColorID, ISNULL(gdColor.MainDescr,'') As ColorDescr, " & _
                    " cDtl.Remarks, ISNULL(cDtl.UnitID, ISNULL(itm.UnitID,'')) As UnitID, " & _
                    " UnitDs = (Case When gdUnit.pGenRowID is not null Then (Case When lTrim(rTrim(ISNULL(gdUnit.Abbrv,''))) <> '' Then lTrim(rTrim(ISNULL(gdUnit.Abbrv,''))) Else lTrim(rTrim(ISNULL(gdUnit.MainDescr,''))) End) Else (Case When lTrim(rTrim(ISNULL(gdItmUnit.Abbrv,''))) <> '' Then lTrim(rTrim(ISNULL(gdItmUnit.Abbrv,''))) Else lTrim(rTrim(ISNULL(gdItmUnit.MainDescr,''))) End) End), " & _
                    " MAX(cDtl.Rate) As Rate, MIN(cDtl.pRowID) As ChallanDtlRowID, MIN(cDtl.StockDt) As StockDt, MAX(cDtl.ExpiryDt) As ExpiryDt, " & _
                    " SUM(cDtl.Qty) As Qty, SUM(cDtl.PhysicalQty) As PhysicalQty, SUM(cDtl.AcceptedQty) As AcceptedQty, SUM(cDtl.RejectedQty) As RejectedQty, SUM(cDtl.PhysicalStockQty) As PhysicalStockQty, SUM(cDtl.StockQty) As StockQty, " & _
                    " Count(*) As NoOfRecords, 0 As removeFlag, 0 As recDirty,Isnull(cDtl.GSM,0) As GSM,ISNULL(cDtl.IsGSMApplicable,0) As IsGSMApplicable,Isnull(cDtl.SizeID,'') As SizeID " & _
                    " From ChallanDtl cDtl " & _
                    " Inner Join ChallanHdr cHdr on cHdr.pRowID = cDtl.ChallanHdrID " & _
                    " Left Join ItemMst itm On itm.pRowID = cDtl.ItemID " & _
                    " Left Join GenMst gdProd On gdProd.GenID = '035' And gdProd.pGenRowID = itm.ProdID " & _
                    " Left Join GenMst gdColor On gdColor.GenID = '010' And gdColor.pGenRowID = cDtl.ColorID " & _
                    " Left Join GenMst gdUnit On gdUnit.GenID = '050' And gdUnit.pGenRowID = cDtl.UnitID " & _
                    " Left Join GenMst gdItmUnit On gdItmUnit.GenID = '050' And gdItmUnit.pGenRowID = itm.UnitID " & _
                    " Where cDtl.ChallanHdrID = '" & Trim(strChallanHdrID) & "' " & _
                    " Group by cDtl.recType, ISNULL(cDtl.ItemID,''), ISNULL(itm.ItemNo,''), ISNULL(itm.IntroCode,''), ISNULL(itm.ItemDescr,''), " & _
                    " ISNULL(gdProd.numVal2,0), ISNULL(gdProd.numVal3,0), ISNULL(gdProd.numVal4,0), " & _
                    " ISNULL(cDtl.ColorID,''), ISNULL(gdColor.MainDescr,''), cDtl.Remarks, " & _
                    " ISNULL(cDtl.UnitID, ISNULL(itm.UnitID,'')), " & _
                    " (Case When gdUnit.pGenRowID is not null Then (Case When lTrim(rTrim(ISNULL(gdUnit.Abbrv,''))) <> '' Then lTrim(rTrim(ISNULL(gdUnit.Abbrv,''))) Else lTrim(rTrim(ISNULL(gdUnit.MainDescr,''))) End) Else (Case When lTrim(rTrim(ISNULL(gdItmUnit.Abbrv,''))) <> '' Then lTrim(rTrim(ISNULL(gdItmUnit.Abbrv,''))) Else lTrim(rTrim(ISNULL(gdItmUnit.MainDescr,''))) End) End),Isnull(cDtl.GSM,0),Isnull(cDtl.IsGSMApplicable,0),Isnull(cDtl.SizeID,'') " & _
                    " Order by ISNULL(cDtl.ItemID,''), ChallanDtlRowID, ISNULL(cDtl.ColorID,'') "

                '====================Added By Vinay Kumar Rai ========== For Row Material=========

                'Ref ItemWise Challan Ref----By DK Toram Customization 28APR15
                strQry &= "          " & Chr(253) & "            "
                strQry &= " Select Isnull(ChallanNo,'') As ChallanNo,CIR.pRowID,Isnull(CIR.ChallanDtlID_I,'') As ChallanDtlID_I,Isnull(CIR.ChallanPODtlID_R,'') As ChallanPODtlID_R,Isnull(CIR.Qty,0) As Qty ,CIR.recDirty,CIR.recEnable,Isnull(CIR.Qty,0) As RemQty, "
                strQry &= " CHdr.pRowID As ChallanHdrID "
                strQry &= " from ChallanIssueAgainstReceived CIR "
                strQry &= " Inner join ChallanPODtl CPDTL on CPDTL.pRowID=CIR.ChallanPODtlID_R "
                strQry &= " Inner join ChallanDtl CDTL on CDTL.pRowID=CPDTL.ChallanDtlID "
                strQry &= " Inner join ChallanHdr CHdr on CHdr.pRowID=CDTL.ChallanHdrID "
                strQry &= " Where CIR.ChallanDtlID_I in (Select pRowID from ChallanDtl Where ChallanHdrID = '" & Trim(strChallanHdrID) & "') "

            ElseIf Val(strMaterialType) = 0 Then
                strQry = "     Select Convert(int,0) as SrNo, cDtl.recType, ISNULL(cDtl.ItemID,'') As ItemID, ISNULL(mMst.ItemNo,'') As ItemNo, " & _
                    " ISNULL(mMst.ItemNo,'') As ItemRef, ISNULL(mMst.ItemDescr,'') As ItemDescr, " & _
                    " ISNULL(mMst.Numval1,0) As IsColor,ISNULL(mMst.Numval2,0) As IsSize, 0 As IsExpiry, " & _
                    " ISNULL(cDtl.ColorID,'') As ColorID, ISNULL(gdColor.MainDescr,'') As ColorDescr, " & _
                    " cDtl.Remarks,  UnitID = (case when cDtl.UnitID is null then (case when mMst.PurchUnitid2 is null then ISNULL(mMst.PurchUnitID,'') else ISNULL(mMst.PurchUnitid2,'') End) else ISNULL(cDtl.UnitID,'') end),  " & _
                    " UnitDs = (Case When gdUnit.pGenRowID is not null Then (Case When lTrim(rTrim(ISNULL(gdUnit.Abbrv,''))) <> '' Then lTrim(rTrim(ISNULL(gdUnit.Abbrv,''))) Else lTrim(rTrim(ISNULL(gdUnit.MainDescr,''))) End) Else (Case When lTrim(rTrim(ISNULL(gdItmUnit.Abbrv,''))) <> '' Then lTrim(rTrim(ISNULL(gdItmUnit.Abbrv,''))) Else lTrim(rTrim(ISNULL(gdItmUnit.MainDescr,''))) End) End), " & _
                    " MAX(cDtl.Rate) As Rate, MIN(cDtl.pRowID) As ChallanDtlRowID, MIN(cDtl.StockDt) As StockDt, MAX(cDtl.ExpiryDt) As ExpiryDt, " & _
                    " SUM(cDtl.Qty) As Qty, SUM(cDtl.PhysicalQty) As PhysicalQty, SUM(cDtl.AcceptedQty) As AcceptedQty, SUM(cDtl.RejectedQty) As RejectedQty, SUM(cDtl.PhysicalStockQty) As PhysicalStockQty, SUM(cDtl.StockQty) As StockQty, " & _
                    " Count(*) As NoOfRecords, 0 As removeFlag, 0 As recDirty,Isnull(cDtl.GSM,0) As GSM,ISNULL(mMst.Numval5,0) As IsGSMApplicable, " & _
                    " ISNULL(mi.pRowID,'') As MatInspID, ISNULL(mi.Status,'') As MatInspStatus, mi.recAddDt As MatInspDt, " & _
                    " ISNULL(sysStatus.MainDescr,'') As StatusDescr,Isnull(cDtl.SizeID,'') As SizeID " & _
                    " From ChallanDtl cDtl " & _
                    " Inner Join ChallanHdr cHdr on cHdr.pRowID = cDtl.ChallanHdrID " & _
                    " Left Join vwMaterialmst mMst on mMst.pRowid=cDtl.ItemID " & _
                    " LEFT join SysData22 Sys On Sys.GenID = '03' And Sys.MainID = mMSt.ItemTypeiD " & _
                    " Left Join GenMst gdColor On gdColor.GenID = '010' And gdColor.pGenRowID = cDtl.ColorID " & _
                    " Left Join GenMst gdUnit On gdUnit.GenID = '050' And gdUnit.pGenRowID = cDtl.UnitID " & _
                    " Left Join GenMst gdItmUnit On gdItmUnit.GenID = '050' And gdItmUnit.pGenRowID = ISNULL(mMst.PurchUnitid2,mMst.PurchUnitID) " & _
                    " Left Join MaterialInspection mi On mi.ChallanDtlID = cDtl.pRowID " & _
                    " Left Join sysdata22 sysStatus On sysStatus.GenID = '36' And CONVERT(INT, sysStatus.MainID) = CONVERT(INT, mi.Status) " & _
                    " Where cDtl.ChallanHdrID = '" & Trim(strChallanHdrID) & "' " & _
                    " Group by cDtl.recType, ISNULL(cDtl.ItemID,''), ISNULL(mMst.ItemNo,''), ISNULL(mMst.ItemDescr,''), " & _
                    " ISNULL(cDtl.ColorID,''), ISNULL(gdColor.MainDescr,''), cDtl.Remarks,ISNULL(mMst.Numval1,0),ISNULL(mMst.Numval2,0),ISNULL(mMst.Numval5,0), " & _
                    " (case when cDtl.UnitID is null then (case when mMst.PurchUnitid2 is null then ISNULL(mMst.PurchUnitID,'') else ISNULL(mMst.PurchUnitid2,'') End) else ISNULL(cDtl.UnitID,'') end), " & _
                    " (Case When gdUnit.pGenRowID is not null Then (Case When lTrim(rTrim(ISNULL(gdUnit.Abbrv,''))) <> '' Then lTrim(rTrim(ISNULL(gdUnit.Abbrv,''))) Else lTrim(rTrim(ISNULL(gdUnit.MainDescr,''))) End) Else (Case When lTrim(rTrim(ISNULL(gdItmUnit.Abbrv,''))) <> '' Then lTrim(rTrim(ISNULL(gdItmUnit.Abbrv,''))) Else lTrim(rTrim(ISNULL(gdItmUnit.MainDescr,''))) End) End), Isnull(cDtl.GSM,0), ISNULL(mi.pRowID,''), ISNULL(mi.Status,''), mi.recAddDt, ISNULL(sysStatus.MainDescr,''),Isnull(cDtl.SizeID,'') " & _
                    " Order by ISNULL(cDtl.ItemID,''), ChallanDtlRowID, ISNULL(cDtl.ColorID,'') "
                'Ref ItemWise Challan Ref----By DK Toram Customization 28APR15
                strQry &= "          " & Chr(253) & "            "
                strQry &= "Select Isnull(ChallanNo,'') As ChallanNo,CIR.pRowID,Isnull(CIR.ChallanDtlID_I,'') As ChallanDtlID_I,Isnull(CIR.ChallanPODtlID_R,'') As ChallanPODtlID_R,Isnull(CIR.Qty,0) As Qty ,CIR.recDirty,CIR.recEnable,Isnull(CIR.Qty,0) As RemQty, "
                strQry &= " CHdr.pRowID As ChallanHdrID "
                strQry &= " from ChallanIssueAgainstReceived CIR "
                strQry &= " Inner join ChallanPODtl CPDTL on CPDTL.pRowID=CIR.ChallanPODtlID_R "
                strQry &= " Inner join ChallanDtl CDTL on CDTL.pRowID=CPDTL.ChallanDtlID "
                strQry &= " Inner join ChallanHdr CHdr on CHdr.pRowID=CDTL.ChallanHdrID "
                strQry &= " Where CIR.ChallanDtlID_I in (Select pRowID from ChallanDtl Where ChallanHdrID = '" & Trim(strChallanHdrID) & "') "
            End If

            ' ------------------------------------------------------------------
            ds = CommonFxn.GetData(strQry)
            dtItem = ds.Tables(0)
            ' ===========================================================================================================
            dt_ChlIssueAgainstRec = ds.Tables(1)
            ' == Put Row Sr No. =========================================================================================
            Dim intLoop As Integer
            For intLoop = 0 To dtItem.Rows.Count - 1
                dtItem.Rows(intLoop).Item("SrNo") = intLoop
            Next
            ' ===========================================================================================================

            ' ==== Work on Paging =======================================================================================
            ' ---- Compute No. of Pages ----------------------------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(dtItem.Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            ' ------------------------------------------------------------------

            ' ----- Search Pages for an Item -----------------------------------
            If Trim(strSearchPageForString) <> "" Or Trim(strItemIDUpdatedViaChildForm) <> "" Then
                Dim drSearchPage() As DataRow
                If Trim(strItemIDUpdatedViaChildForm) <> "" Then
                    drSearchPage = dtItem.Select("ItemID = '" & Trim(strItemIDUpdatedViaChildForm) & "' ")
                Else
                    drSearchPage = dtItem.Select("ItemNo = '" & Trim(Replace(strSearchPageForString, "'", "''")) & "' " _
                        & " Or ItemNo = '" & FrontObject.PadZeros(Trim(Replace(strSearchPageForString, "'", "''")), 2) & "'" _
                        & " Or ItemRef = '" & Trim(Replace(strSearchPageForString, "'", "''")) & "' ")
                End If
                If drSearchPage.Length > 0 Then
                    '' Calculate Page No for drSearchPage(0).item("SrNo")
                    intSelectedPage = System.Math.DivRem(drSearchPage(0).Item("SrNo"), intPageSize, intRemainder)
                End If
            End If
            ' ------------------------------------------------------------------
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' ============================================================================================================
        End Sub
#End Region

        Private Sub BuildDocMenu()


            Dim c1MenuItem As New C1MenuItem
            mnuDocPrint.Items.Clear()
            ' === Build Menu =================================
            ' -------Update ---------------------------------
            If btnUpdate.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, "Save", "javascript:ClickServerSizeButton(" & Chr(34) & btnUpdate.ClientID & Chr(34) & ")")
                mnuDocPrint.Items.Add(c1MenuItem)
            End If
            ' -----------------------------------------------

            ' -------Ready ----------------------------------
            If btnReady.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, "Ready", "javascript:ClickServerSizeButton(" & Chr(34) & btnReady.ClientID & Chr(34) & ")")
                mnuDocPrint.Items.Add(c1MenuItem)
            End If
            ' -----------------------------------------------

            ' --------Cancel -------------------------------
            If btnCancel.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, "Cancel", "javascript:ClickServerSizeButton(" & Chr(34) & btnCancel.ClientID & Chr(34) & ")")
                mnuDocPrint.Items.Add(c1MenuItem)
            End If
            ' -----------------------------------------------

            ' -------Approve --------------------------------
            If btnApprove.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, "Approve", "javascript:ClickServerSizeButton(" & Chr(34) & btnApprove.ClientID & Chr(34) & ")")
                mnuDocPrint.Items.Add(c1MenuItem)
            End If
            ' -----------------------------------------------

            ' --------Delete --------------------------------
            If btnDelete.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, "Delete", "javascript:ClickServerSizeButton(" & Chr(34) & btnDelete.ClientID & Chr(34) & ")")
                mnuDocPrint.Items.Add(c1MenuItem)
            End If
            ' -----------------------------------------------

            ' --------Rework --------------------------------
            If btnRework.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, "Rework", "javascript:ClickServerSizeButton(" & Chr(34) & btnRework.ClientID & Chr(34) & ")")
                mnuDocPrint.Items.Add(c1MenuItem)
            End If
            ' -----------------------------------------------

            '' --------Print --------------------------------
            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~14")) < 1 Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, "Print", "")
                mnuDocPrint.Items.Add(c1MenuItem)
                FrontObject.CreateChildC1MenuItem(c1MenuItem, 0, Trim(dtHdr.Rows(0).Item("TrxTypeName")), "javascript:jsCallMasterForm(" & Chr(34) & "PDF_VIA_CR" & Chr(34) & "," & Chr(34) & "3" & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & "," & Chr(34) & Trim(strChallanHdrID) & Chr(34) & "," & Chr(34) & Trim(dtHdr.Rows(0).Item("TrxTypeName")) & Chr(34) & "," & Chr(34) & Trim(dtHdr.Rows(0).Item("TrxTypeName")) & Chr(34) & ")")
            End If
            '' -----------------------------------------------
            ''================================================

            mnuDocPrint.ClickToOpen = CBool(CommonFxn.User.ScreenType)

        End Sub

#End Region

#Region " Display Data "

#Region " Display Header Data "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetFinYearOpeningDate(ByVal strFinYrID As String) As String
            Dim strQry, strValue As String
            Dim ds0 As DataSet
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            strQry = " Select FromDate From FinancialYear " & _
                " Where pRowID = '" & strFinYrID & "' "
            ds0 = CommonFxn.GetData(strQry)
            If ds0.Tables(0).Rows.Count < 1 Then Return ""

            strValue = CommonFxn.DateCheck.DateToString(ds0.Tables(0).Rows(0).Item(0), intDtFormat)
            Return strValue
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetIssue2StoreChallanDetails(ByVal strIssueChallanNo As String, ByVal strCompanyID As String, ByVal strIStoreID As String, ByVal strRStoreID As String, Optional ByVal intCodeType As Int16 = 0) As String
            Dim strQry, strValue As String
            Dim ds00 As DataSet

            strQry = ""

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            If Trim(strIssueChallanNo) = "" Then Return ""

            ' -- Load Issued Challans -------------------------------------------------
            strQry = "Select pRowID, ChallanNo, StockDt, TrxDt" & _
                " From ChallanHdr " & _
                " Where Convert(int, TrxType) = 26 And Status = 20 " & _
                "       And pRowID not in (Select cHdrR.ChallanRefID From ChallanHdr cHdrR " & _
                "               Where Convert(int, cHdrR.TrxType) = 31 And Status <> 50 And cHdrR.ChallanRefID = ChallanHdr.pRowID) " & _
                "       And StoreID = '" & Trim(strIStoreID) & "' " & _
                "       And CompanyID = '" & Trim(strCompanyID) & "' " & _
                "       And ToStoreID = '" & Trim(strRStoreID) & "' "
            If intCodeType > 0 Then
                strQry &= " And (ChallanNo = '" & Replace(strIssueChallanNo, "'", "''") & "'   " & _
                    " Or pRowID = '" & Replace(strIssueChallanNo, "'", "''") & "' " & _
                    " Or pRowID = '" & Replace(FrontObject.PadZeros(strIssueChallanNo, 2), "'", "''") & "' " & _
                    " ) "
            Else
                strQry &= " And (pRowID = '" & Replace(strIssueChallanNo, "'", "''") & "') "
            End If
            ds00 = CommonFxn.GetData(strQry)
            If ds00.Tables(0).Rows.Count < 1 Then Return ""
            ' -------------------------------------------------------------------------

            strValue = Trim(ds00.Tables(0).Rows(0).Item("ChallanNo")) _
                & "|" & CommonFxn.DateCheck.DateToString(ds00.Tables(0).Rows(0).Item("StockDt"), intDtFormat)
            Return strValue
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetDispatchInvoiceDetails(ByVal strShipInvNo As String, ByVal strCompanyID As String, ByVal strCustomerID As String, Optional ByVal intCodeType As Int16 = 0) As String
            Dim strQry, strValue As String
            Dim ds00 As DataSet

            strQry = ""

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            If Trim(strShipInvNo) = "" Then Return ""

            ' -- Load Shipping Invoice ------------------------------------------------
            strQry = "Select iHdrRef.pRowID, iHdrRef.InvNo, iHdrRef.InvDt, iHdrRefVsl.ETD, iHdrRefVsl.ActETD " & _
                " From InvoiceHdr iHdrRef " & _
                " Left join VesselAWBDtl iHdrRefAWB On iHdrRefAWB.pRowID = iHdrRef.AWBNo " & _
                " Left join VesselHeader iHdrRefVsl On iHdrRefVsl.pRowID = iHdrRefAWB.VesselHdrID " & _
                " Where Convert(int, iHdrRef.POType) in (21, 26) And iHdrRef.Status = 20 " & _
                "       And iHdrRef.pRowID not in (Select cHdrR.InvoiceRefID From ChallanHdr cHdrR " & _
                "               Where Convert(int, cHdrR.TrxType) = 46 And iHdrRef.Status <> 50 And cHdrR.InvoiceRefID = iHdrRef.pRowID) " & _
                "       And iHdrRef.CompanyID = '" & Trim(strCompanyID) & "' " & _
                "       And iHdrRef.CustomerID = '" & Trim(strCustomerID) & "' "
            If intCodeType > 0 Then
                strQry &= " And (iHdrRef.InvNo = '" & Replace(strShipInvNo, "'", "''") & "'   " & _
                    " Or iHdrRef.pRowID = '" & Replace(strShipInvNo, "'", "''") & "' " & _
                    " Or iHdrRef.pRowID = '" & Replace(FrontObject.PadZeros(strShipInvNo, 3), "'", "''") & "' " & _
                    " ) "
            Else
                strQry &= " And (iHdrRef.pRowID = '" & Replace(strShipInvNo, "'", "''") & "') "
            End If
            ds00 = CommonFxn.GetData(strQry)
            If ds00.Tables(0).Rows.Count < 1 Then Return ""
            ' -------------------------------------------------------------------------

            strValue = Trim(ds00.Tables(0).Rows(0).Item("pRowID")) _
                & "|" & Trim(ds00.Tables(0).Rows(0).Item("InvNo")) _
                & "|" & CommonFxn.DateCheck.DateToString(ds00.Tables(0).Rows(0).Item("InvDt"), intDtFormat) _
                & "|" & CommonFxn.DateCheck.DateToString(ds00.Tables(0).Rows(0).Item("ETD"), intDtFormat) _
                & "|" & CommonFxn.DateCheck.DateToString(ds00.Tables(0).Rows(0).Item("ActETD"), intDtFormat)
            Return strValue
        End Function
        '-----Added By Vinay Kumar Rai------to get issue challan No and challan date -------------
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetIssueChallanDetails(ByVal strChallanNo As String, ByVal strCompanyID As String, ByVal strVendorIdID As String, Optional ByVal intCodeType As Int16 = 0) As String
            Dim strQry, strValue As String
            Dim ds00 As DataSet

            strQry = ""

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            If Trim(strChallanNo) = "" Then Return ""

            ' -- Load Shipping Invoice ------------------------------------------------
            strQry = "Select pRowid ,ChallanNo,StockDt as ChallanDt " & _
                " From challanhdr where trxtype in (23,33,24,34) and pRowID not in " & _
                " (Select ChallanRefID from challanhdr where challanrefid is not null)  " & _
                " and status >=20 " & _
                "       And CompanyID = '" & Trim(strCompanyID) & "' " & _
                "       And VendorID = '" & Trim(strVendorIdID) & "' " & _
                " And pRowId = '" & Replace(strChallanNo, "'", "''") & "'"
            ds00 = CommonFxn.GetData(strQry)
            If ds00.Tables(0).Rows.Count < 1 Then Return ""
            ' -------------------------------------------------------------------------

            strValue = Trim(ds00.Tables(0).Rows(0).Item("pRowid")) _
                & "|" & Trim(ds00.Tables(0).Rows(0).Item("ChallanNo")) _
                & "|" & CommonFxn.DateCheck.DateToString(ds00.Tables(0).Rows(0).Item("ChallanDt"), intDtFormat) 
            Return strValue
        End Function
#End Region

#Region " Display Item Data "
        '---------------Changed By Vinay Kumar Rai for Material and Item-------------------------
        Public Sub DisplayItemDetails()
            If Trim(strChallanHdrID) = "" Then Exit Sub
            Dim dr_Chl() As DataRow
            Dim hdChallanNo, hdChallanRowID, txtChallanNo, sRemQty As String


            Dim intLoop, intItemRows, intViewMode, intColumns, intQtyColumns, iRowCount As Integer
            Dim strValue, strChlnItemAnchor, strPOItemAnchor, strToolTip, strItemID As String
            Dim blnDataHasColor, blnDataHasExpiry, blnShowRate, blnShowStockInHand, blnShowRef As Boolean
            Dim blnItemRepeat, blnAutoPhysical, blnAutoAccept, blnEditable, blnClickable, blnDataHasGSM As Boolean
            Dim dblValue As Double

            ' -- Work on Paging ------------------------------------------------
            Dim intStartRow, intLastRow As Integer
            intStartRow = (intSelectedPage * intPageSize)
            intLastRow = ((intSelectedPage + 1) * intPageSize) - 1
            If intLastRow >= dtItem.Rows.Count - 1 Then intLastRow = dtItem.Rows.Count - 1
            ' ------------------------------------------------------------------
            blnDataHasGSM = dtItem.Select("IsGSMApplicable > 0 And SrNo >= " & intStartRow & " And SrNo <= " & intLastRow & "").Length > 0
            blnDataHasColor = dtItem.Select("IsColor > 0 And SrNo >= " & intStartRow & " And SrNo <= " & intLastRow & "").Length > 0
            blnDataHasExpiry = dtItem.Select("IsExpiry > 0 And SrNo >= " & intStartRow & " And SrNo <= " & intLastRow & "").Length > 0
            blnAutoPhysical = dtItem.Select("Qty <> PhysicalQty").Length < 1
            blnAutoAccept = dtItem.Select("PhysicalQty <> AcceptedQty").Length < 1
            blnShowRate = InStr("__11__81__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0
            blnShowRef = InStr("__11__13__14__23__24__53__54__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 OrElse (Val(strTrxTypeID) = 26 AndAlso Val(dtHdr.Rows(0).Item("ToStoreType")) > 0)
            blnShowStockInHand = InStr("__23__24__26__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0
            If Val(strTrxTypeID) = 81 Then
                blnShowStockInHand = dtItem.Select("StockQty > 0 And SrNo >= " & intStartRow & " And SrNo <= " & intLastRow & "").Length > 0
            ElseIf Val(strTrxTypeID) = 86 Then
                blnShowStockInHand = dtHdr.Rows(0).Item("Status") = 65 Or (blnApprove And dtHdr.Rows(0).Item("Status") = 20)
            End If

            intQtyColumns = 1
            If blnShowStockInHand Then intQtyColumns += 1
            If (InStr("__11__13__14__31__33__34__36__53__54__46__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0) _
                Or (Val(strTrxTypeID) = 86 And dtHdr.Rows(0).Item("Status") = 65) Then intQtyColumns += 1
            If (InStr("__11__13__14__53__54__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0) _
                Or (Val(strTrxTypeID) = 86 And dtHdr.Rows(0).Item("Status") = 65) Then intQtyColumns += 1

            intColumns = IIf(blnDataHasGSM, 1, 0) + IIf(blnDataHasColor, 1, 0) + IIf(blnDataHasExpiry, 1, 0) _
                + IIf(blnShowRate, 1, 0) + IIf(Val(strTrxTypeID) = 81, 1, 0) + 1 + intQtyColumns + IIf(blnShowRef, 1, 0) + 1 + IIf(blnMatInsp, 1, 0)

            ' -- Table Heading -------------------------------------------------
            Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='22'>")
            Response.Write("<td colspan='3' class='BorderLeftSilver BorderTopSilver BorderBottomWhite'>")
            Response.Write("<a id='Items' name='Items' class='questext Bold SmallCaps'>&nbsp;")
            Response.Write(IIf(Val(strMaterialType) = 1, "Item", "Material") & " Details</a>")
            Response.Write("</td>")
            Response.Write("<td colspan='" & intColumns & "' align='right' class='BorderTopSilver BorderBottomWhite BorderRightSilver questext'>&nbsp;")
            Response.Write("<a href='javascript:OpenStockItemTransaction(" & Chr(34) & Trim(strChallanHdrID) & Chr(34) & "," & Chr(34) & Chr(34) & ",-1)' class='questions XXSmall'>")
            Response.Write("Add " & IIf(Val(strMaterialType) = 1, "Item", "Material") & "</a>")
            Response.Write("&nbsp;&nbsp;<span class='AncHomePage XXSmall'>|</span>&nbsp;&nbsp;")
            If intTotalPages < 2 Then
                strValue = IIf(btnUpdate.Visible, btnUpdate.ClientID, btnPageReload.ClientID)
                Response.Write("<a href='javascript:GoToPageByID(0, " & intTotalPages & ", " & Chr(34) & strValue & Chr(34) & ", " & Chr(34) & "Item Code" & Chr(34) & ")' class='questions XXSmall'>Paging</a>&nbsp;")
                Response.Write("&nbsp;&nbsp;<span class='AncHomePage XXSmall'>|</span>&nbsp;&nbsp;")
            End If
            Response.Write("<a href='#Top' class='questions XXSmall'>Top</a>&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------

            ' -- Work on Paging ------------------------------------------------
            If intTotalPages > 1 Then
                Response.Write("<tr class='silver' height='22'>")
                Response.Write("<td colspan='1' class='BorderLeftSilver BorderBottomWhite'>&nbsp;</td>")
                Response.Write("<td colspan='2' class='BorderBottomWhite questions Bold'>")
                Response.Write("Pages: " & Format(intSelectedPage + 1, "##,##0") & " of " & Format(intTotalPages, "##,##0") & "")
                Response.Write("</td>")
                Response.Write("<td colspan='" & intColumns & "' align='right' class='BorderBottomWhite BorderRightSilver'>&nbsp;")

                strValue = IIf(btnUpdate.Visible, btnUpdate.ClientID, btnPageReload.ClientID)
                If intSelectedPage > 0 Then
                    Response.Write("<a href='javascript:GoToPageByID(-1, " & intTotalPages & ", " & Chr(34) & strValue & Chr(34) & ", " & Chr(34) & "Item Code" & Chr(34) & ")' class='AncHomePage XXSmall'>Previous Page</a>&nbsp;")
                    Response.Write("&nbsp;&nbsp;<span class='AncHomePage XXSmall'>|</span>&nbsp;&nbsp;")
                End If

                Response.Write("<a href='javascript:GoToPageByID(0, " & intTotalPages & ", " & Chr(34) & strValue & Chr(34) & ", " & Chr(34) & "Item Code" & Chr(34) & ")' class='AncHomePage XXSmall'>Go to Page...</a>&nbsp;")

                If intSelectedPage < intTotalPages - 1 Then
                    Response.Write("&nbsp;&nbsp;<span class='AncHomePage XXSmall'>|</span>&nbsp;&nbsp;")
                    Response.Write("<a href='javascript:GoToPageByID(1, " & intTotalPages & ", " & Chr(34) & strValue & Chr(34) & ", " & Chr(34) & "Item Code" & Chr(34) & ")' class='AncHomePage XXSmall'>Next Page</a>&nbsp;")
                End If

                Response.Write("</tr>")
            End If
            ' ------------------------------------------------------------------

            ' -- Column Heading ------------------------------------------------
            ' Row 1
            Response.Write("<tr>")
            Response.Write("<td nowrap width='1%' " & IIf(intQtyColumns > 1, "rowspan='2'", "") & " align='center' valign='middle' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall'>&nbsp;</td>")
            Response.Write("<td colspan='" & IIf(blnDataHasColor, 3, 2) & "' " & IIf(intQtyColumns > 1, "rowspan='2'", "") & " align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Particulars</td>")
            If blnDataHasGSM Then Response.Write("<td nowrap width='4%' " & IIf(intQtyColumns > 1, "rowspan='2'", "") & " align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>GSM</td>")
            If blnShowRate Then Response.Write("<td nowrap width='4%' " & IIf(intQtyColumns > 1, "rowspan='2'", "") & " align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Rate</td>")
            If blnDataHasExpiry Then Response.Write("<td nowrap width='6%' " & IIf(intQtyColumns > 1, "rowspan='2'", "") & " align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Expiry<br />Date</td>")
            If Val(strTrxTypeID) = 81 Then Response.Write("<td nowrap width='6%' " & IIf(intQtyColumns > 1, "rowspan='2'", "") & " align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Stock<br />Date</td>")
            Response.Write("<td colspan='" & (intQtyColumns + 1) & "' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & IIf(intQtyColumns > 1, "Quantity", POFxn.GetChallanQtyCaption(strTrxTypeID)) & "</td>")

            If blnShowRef Then
                If InStr("__13__23__33__53__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then
                    Response.Write("<td nowrap width='14%' " & IIf(intQtyColumns > 1, "rowspan='2'", "") & " align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Processor PO <br />Reference</td>")
                ElseIf intMode > 0 And InStr("__14__24__34__54__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then
                    Response.Write("<td nowrap width='14%' " & IIf(intQtyColumns > 1, "rowspan='2'", "") & " align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Jobworker PO <br />Reference</td>")
                Else
                    Response.Write("<td nowrap width='14%' " & IIf(intQtyColumns > 1, "rowspan='2'", "") & " align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & IIf(Val(strTrxTypeID) = 11, IIf(Val(strMaterialType) = 1, "Vendor PO", "Supplier PO"), IIf(Val(strTrxTypeID) = 12, "Customer PO", "Vendor<br />Challan")) & "<br />Reference</td>")
                End If

            End If

            If blnMatInsp Then
                Response.Write("<td nowrap width='10%' " & IIf(intQtyColumns > 1, "rowspan='2'", "") & " align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Material</br>Inspection</td>")
            End If

            Response.Write("<td " & IIf(intQtyColumns > 1, "rowspan='2'", "") & " align='center' valign='middle' class='silver BorderRightSilver Bold XXSmall'>")
            If intMode > 0 And InStr("__31__46__", "_" & Format(Val(strTrxTypeID), "00") & "_") < 1 Then
                Response.Write("Select")
                If dtItem.Rows.Count > 1 Then
                    Response.Write("<br /><input type='checkbox' name='chkRemoveAll' id='chkRemoveAll' value='1' onclick=SetArrayNValueByID('chkRemove','chk',this.checked,'hdCheckBoxCount',true) />")
                    'Response.Write("<br /><input type='checkbox' name='chkAll' id='chkAll' value='1' onclick='checkAll(document.Form1.chkRemove, this.checked, true)'>")
                End If
            Else
                Response.Write("Item<br />Code")
            End If
            Response.Write("</td>")
            Response.Write("</tr>")

            If intQtyColumns > 1 Then  ' Row 2
                Response.Write("<tr>")
                If blnShowStockInHand Then      ' Stock in-hand
                    Response.Write("<td align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>Stock<br />in-hand</td>")
                End If
                Response.Write("<td  colspan='2' align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>" & POFxn.GetChallanQtyCaption(strTrxTypeID) & "</td>")

                If (InStr("__11__13__14__31__33__34__36__46__53__54__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0) _
                        Or (Val(strTrxTypeID) = 86 And dtHdr.Rows(0).Item("Status") = 65) Then    ' Physical
                    Response.Write("<td align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>" & POFxn.GetChallanQtyCaption(strTrxTypeID, 1) & "")
                    If Val(strTrxTypeID) <> 86 Then Response.Write("<br /><input type='checkbox' id='chkAutoFillPhysicalQty' name='chkAutoFillPhysicalQty' value=1 " & IIf(blnAutoPhysical, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & " onclick='AutoFillField(this.checked, " & Chr(34) & "txtItemPhysicalQty" & Chr(34) & ", " & Chr(34) & "txtItemQty" & Chr(34) & ", 2)' />")
                    Response.Write("</td>")
                End If
                If (Val(strTrxTypeID) = 11) Or Val(strTrxTypeID) = 13 Or Val(strTrxTypeID) = 14 Or Val(strTrxTypeID) = 53 Or Val(strTrxTypeID) = 54 Or (Val(strTrxTypeID) = 86 And dtHdr.Rows(0).Item("Status") = 65) Then              ' Accepted
                    Response.Write("<td align='center' valign='middle' class='silver BorderTopWhite BorderRightWhite Bold XXSmall'>" & POFxn.GetChallanQtyCaption(strTrxTypeID, 2) & "")
                    If Val(strTrxTypeID) <> 86 Then Response.Write("<br /><input type='checkbox' id='chkAutoFillAcceptedQty' name='chkAutoFillAcceptedQty' value=1 " & IIf(blnAutoAccept, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & " onclick='AutoFillField(this.checked, " & Chr(34) & "txtItemAcceptedQty" & Chr(34) & "," & Chr(34) & "txtItemPhysicalQty" & Chr(34) & ", 3)' />")
                    Response.Write("</td>")
                End If
                Response.Write("</tr>")
            End If
            ' ------------------------------------------------------------------


            ' == Item Details ====================================================================================================
            intLoop = intStartRow : strItemID = "" : iRowCount = 0
            While intLoop <= intLastRow

                ' -- Initialize Variables ------------------------------------------
                strToolTip = ""
                blnItemRepeat = Trim(strItemID) = Trim(dtItem.Rows(intLoop).Item("ItemID"))
                strItemID = Trim(dtItem.Rows(intLoop).Item("ItemID"))
                strChlnItemAnchor = "javascript:OpenStockItemTransaction(" & Chr(34) & Trim(strChallanHdrID) & Chr(34) & "," & Chr(34) & Trim(dtItem.Rows(intLoop).Item("ChallanDtlRowID")) & Chr(34) & "," & intLoop & ")"
                strPOItemAnchor = "javascript:OpenStockItemPORef(" & Chr(34) & Trim(strChallanHdrID) & Chr(34) & "," & Chr(34) & Trim(dtItem.Rows(intLoop).Item("ChallanDtlRowID")) & Chr(34) & "," & intLoop & ")"
                If dtItem.Rows(intLoop).Item("IsSize") > 0 Or dtItem.Rows(intLoop).Item("NoOfRecords") > 1 Then     '' View Only
                    intViewMode = 0
                    'Change By Deepak For Toram Customization----30July2015 Because Material Qty and Issue Place Not Update---Start
                    If Val(strMaterialType) = 0 OrElse Val(strMaterialType) = 1 Then
                        intViewMode = 2
                        If dtItem.Rows(intLoop).Item("IsColor") > 0 Or dtItem.Rows(intLoop).Item("IsExpiry") > 0 _
                            Or InStr("__11__12__13__14__23__24__33__34__53__54__36__81__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then    ' Edit Here && Open Item Detail Window
                            intViewMode = 1
                        End If
                    End If
                    'Change By Deepak For Toram Customization----30July2015 Because Material Qty and Issue Place Not Update---Start
                Else
                    intViewMode = 2
                    If dtItem.Rows(intLoop).Item("IsColor") > 0 Or dtItem.Rows(intLoop).Item("IsExpiry") > 0 _
                            Or InStr("__11__12__13__14__23__24__33__34__53__54__36__81__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then    ' Edit Here && Open Item Detail Window
                        intViewMode = 1
                    End If
                End If
                ' ------------------------------------------------------------------
                Response.Write("<tr>")

                ' Sr No.
                Response.Write("<td " & strToolTip & " nowrap width='2%' class='BorderLeftSilver BorderRight BorderTop questext' align='right' valign='top'>")
                Response.Write("" & Format(dtItem.Rows(intLoop).Item("SrNo") + 1, "0") & ".")
                Response.Write("<input type='hidden' name='hdItemChallanDtlID_" & iRowCount & "' id='hdItemChallanDtlID_" & iRowCount & "' value='" & Trim(dtItem.Rows(intLoop).Item("ChallanDtlRowID")) & "' />")
                Response.Write("<input type='hidden' name='hdItemViewMode_" & iRowCount & "' id='hdItemViewMode_" & iRowCount & "' value='" & intViewMode & "' />")
                Response.Write("<input type='hidden' name='hdItemItemID_" & iRowCount & "' id='hdItemItemID_" & iRowCount & "' value='" & Trim(dtItem.Rows(intLoop).Item("ItemID")) & "' />")
                Response.Write("<input type='hidden' name='hdItemColorID_" & iRowCount & "' id='hdItemColorID_" & iRowCount & "' value='" & Trim(dtItem.Rows(intLoop).Item("ColorID")) & "' />")
                'Toram Cutomization By DK(24July15)
                Response.Write("<input type='hidden' name='hdItemIsSize_" & iRowCount & "' id='hdItemIsSize_" & iRowCount & "' value='" & Val(dtItem.Rows(intLoop).Item("IsSize")) & "' />")
                Response.Write("<input type='hidden' name='hdItemSizeID_" & iRowCount & "' id='hdItemSizeID_" & iRowCount & "' value='" & Trim(dtItem.Rows(intLoop).Item("SizeID")) & "' />")
                Response.Write("&nbsp;</td>")

                ' Item Ref
                If Not blnItemRepeat Then
                    intItemRows = dtItem.Select("ItemID = '" & Trim(strItemID) & "' And SrNo >= " & intStartRow & " And SrNo <= " & intLastRow & "").Length
                    strValue = FrontObject.removeZeros(dtItem.Rows(intLoop).Item("ItemNo"), 2)
                    If Trim(dtItem.Rows(intLoop).Item("ItemRef")) <> "" Then strValue &= " (" & Trim(dtItem.Rows(intLoop).Item("ItemRef")) & ")"
                    Response.Write("<td " & strToolTip & " rowspan=" & intItemRows & " width='4%' class='BorderRight BorderTop questext' align='left' valign='top'>")
                    If intViewMode < 2 Then Response.Write("<a class='questions' href='" & strChlnItemAnchor & "'>")
                    Response.Write("" & strValue & "")
                    Response.Write("</a>&nbsp;")
                    Response.Write("</td>")
                End If

                ' Item Description
                If Not blnItemRepeat Then
                    Response.Write("<td " & strToolTip & " rowspan=" & intItemRows & " class='BorderRight BorderTop questext' align='left' valign='top'>")
                    If intViewMode < 2 Then Response.Write("<a class='questions' href='" & strChlnItemAnchor & "'>")
                    Response.Write("" & Replace(Replace(Replace(dtItem.Rows(intLoop).Item("ItemDescr"), "'", "&#39;"), Chr(10), ""), Chr(13), "<br />") & "")
                    Response.Write("</a>&nbsp;</td>")
                End If

                If blnDataHasColor Then            ' Color
                    Response.Write("<td " & strToolTip & " width='6%' class='BorderRight BorderTop questext' align='left' valign='top'>")
                    If dtItem.Rows(intLoop).Item("IsColor") > 0 Then
                        If intViewMode < 2 Then Response.Write("<a class='questions' href='" & strChlnItemAnchor & "'>")
                        Response.Write("" & Trim(dtItem.Rows(intLoop).Item("ColorDescr")) & "")
                    End If
                    Response.Write("</a>&nbsp;</td>")
                End If
                If blnDataHasGSM Then         ' Rate
                    Response.Write("<td " & strToolTip & " width='6%' class='BorderRight BorderTop questext' align='left' valign='top'>")
                    If dtItem.Rows(intLoop).Item("IsGSMApplicable") > 0 Then
                        If intViewMode < 2 Then Response.Write("<a class='questions' href='" & strChlnItemAnchor & "'>")
                        Response.Write("" & Trim(dtItem.Rows(intLoop).Item("GSM")) & "")
                    End If
                    Response.Write("</a>&nbsp;</td>")
                End If
                If blnShowRate Then         ' Rate
                    blnEditable = intMode > 0 And intViewMode > 0 : blnClickable = intViewMode < 1
                    Response.Write("<td " & strToolTip & " nowrap width='2%' class='BorderRight BorderTop questext' align='center' valign='top'>")
                    Response.Write("<input type='text' name='txtItemRate_" & iRowCount & "' id='txtItemRate_" & iRowCount & "' " _
                        & " value='" & Format(dtItem.Rows(intLoop).Item("Rate"), "0.00##") & "' " _
                        & " " & IIf(blnEditable, " onblur='checkNumeric(this,0)' ", " readOnly ") & " " _
                        & " " & IIf(blnClickable, " onclick='" & strChlnItemAnchor & "' ", "") & " " _
                        & " class='" & IIf(blnEditable, "InputBorder", "InputNoBorder") & " questext' " _
                        & " style='width: 70px; text-align:right; " & IIf(blnClickable, "cursor: pointer;", "") & " background-color: transparent;' />")
                    Response.Write("</td>")
                End If

                If blnDataHasExpiry Then         ' Expiry Date
                    blnEditable = intMode > 0 And intViewMode > 0 And InStr("__31__33__34__36__", "_" & Format(Val(strTrxTypeID), "00") & "_") < 1
                    blnClickable = intViewMode < 1
                    Response.Write("<td " & strToolTip & " nowrap width='2%' class='BorderRight BorderTop questext' align='center' valign='top'>")
                    If dtItem.Rows(intLoop).Item("IsExpiry") > 0 Then

                        If blnEditable Then
                            Response.Write(FrontObject.GetC1DateTextHTML("txtItemExpiryDt_" & iRowCount, "hdItemExpiryDt_" & iRowCount, _
                                                                                                 CommonFxn.DateCheck.DateToString(dtItem.Rows(intLoop).Item("ExpiryDt")), , blnEditable))
                        ElseIf blnClickable Then
                            Response.Write("<a class='questions' href='" & strChlnItemAnchor & "'>" & CommonFxn.DateCheck.DateToString(dtItem.Rows(intLoop).Item("ExpiryDt"), intDtFormat) & "</a>")
                        Else
                            Response.Write(CommonFxn.DateCheck.DateToString(dtItem.Rows(intLoop).Item("ExpiryDt"), intDtFormat))

                        End If

                        '    Response.Write("<input type='text' name='txtItemExpiryDt_" & iRowCount & "' id='txtItemExpiryDt_" & iRowCount & "' " _
                        '        & " value='" & CommonFxn.DateCheck.DateToString(dtItem.Rows(intLoop).Item("ExpiryDt"), intDtFormat) & "' " _
                        '        & " " & IIf(blnEditable, " onblur='checkDate(this, " & intDtFormat & ", 0)' ", " readOnly ") & " " _
                        '        & " " & IIf(blnClickable, " onclick='" & strChlnItemAnchor & "' ", "") & " " _
                        '        & " class='" & IIf(blnEditable, "InputBorder", "InputNoBorder") & " questext' " _
                        '        & " style='width: 80px; " & IIf(blnClickable, "cursor: pointer;", "") & " background-color: transparent;' />")
                        '    If blnEditable Then
                        '        Response.Write("<img style='CURSOR: pointer' alt='' onclick='javascript:MyShowCalendar(" & Chr(34) & "txtItemExpiryDt" & Chr(34) & "," & intLoop & ")' src='../sysImages/DateTime.gif' name='imgDt' id='imgDt' />")
                        '    End If
                        'Else
                        '    Response.Write("<input type='text' name='txtItemExpiryDt_" & iRowCount & "' id='txtItemExpiryDt_" & iRowCount & "' value='' readOnly style='visibility:hidden' />")
                    End If
                    Response.Write("</td>")
                End If

                If Val(strTrxTypeID) = 81 Then         ' Stock Date
                    blnEditable = intMode > 0 And intViewMode > 0 : blnClickable = intViewMode < 1
                    Response.Write("<td " & strToolTip & " nowrap width='2%' class='BorderRight BorderTop questext' align='center' valign='top'>")


                    If blnEditable Then
                        Response.Write(FrontObject.GetC1DateTextHTML("txtItemStockDt_" & iRowCount, "hdItemStockDt_" & iRowCount, _
                                                                                             CommonFxn.DateCheck.DateToString(dtItem.Rows(intLoop).Item("StockDt")), , blnEditable))
                    ElseIf blnClickable Then
                        Response.Write("<a class='questions' href='" & strChlnItemAnchor & "'>" & CommonFxn.DateCheck.DateToString(dtItem.Rows(intLoop).Item("StockDt")) & "</a>")
                    Else
                        Response.Write(CommonFxn.DateCheck.DateToString(dtItem.Rows(intLoop).Item("StockDt")))

                    End If

                    'Response.Write("<input type='text' name='txtItemStockDt_" & iRowCount & "' id='txtItemStockDt_" & iRowCount & "' " _
                    '    & " value='" & CommonFxn.DateCheck.DateToString(dtItem.Rows(intLoop).Item("StockDt"), intDtFormat) & "' " _
                    '    & " " & IIf(blnEditable, " onblur='checkDate(this, " & intDtFormat & ", 0)' ", " readOnly ") & " " _
                    '    & " " & IIf(blnClickable, " onclick='" & strChlnItemAnchor & "' ", "") & " " _
                    '    & " class='" & IIf(blnEditable, "InputBorder", "InputNoBorder") & " questext' " _
                    '    & " style='width: 80px; " & IIf(blnClickable, "cursor: pointer;", "") & " background-color: transparent;' />")
                    'If blnEditable Then
                    '    Response.Write("&nbsp;<img style='cursor: pointer' alt='' onclick='javascript:MyShowCalendar(" & Chr(34) & "txtItemStockDt" & Chr(34) & "," & intLoop & ")' src='../sysImages/DateTime.gif' name='imgDt' id='imgDt' />")
                    'End If

                    Response.Write("</td>")
                End If

                If blnShowStockInHand Then         ' Stock in-Hand
                    If intMode > 0 And intViewMode > 0 And InStr("__23__24__26__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then
                        GetStockInHand(dtHdr.Rows(0), dtItem.Rows(intLoop))
                    End If
                    Response.Write("<td " & strToolTip & " nowrap width='2%' class='BorderRight BorderTop questext' align='center' valign='top'>")
                    Response.Write("<input type='text' name='txtItemStockInHand_" & iRowCount & "' id='txtItemStockInHand_" & iRowCount & "' " _
                        & " value='" & Format(dtItem.Rows(intLoop).Item("StockQty"), "0.##") & "' readOnly " _
                        & " " & IIf(intViewMode > 1, "", " onclick='" & strChlnItemAnchor & "' ") & " " _
                        & " class='InputNoBorder questext' " _
                        & " style='width: 70px; text-align:right; " & IIf(intViewMode > 1, "", "cursor: pointer;") & " background-color: transparent;' />")
                    If Val(strTrxTypeID) = 23 OrElse Val(strTrxTypeID) = 24 Then
                        hdChallanNo = "" : txtChallanNo = "" : hdChallanRowID = "" : sRemQty = ""

                        dr_Chl = dt_ChlIssueAgainstRec.Select("ChallanDtlID_I='" & Trim(dtItem.Rows(intLoop).Item("ChallanDtlRowID")) & "'")
                        If dr_Chl.Length > 0 Then
                            hdChallanNo = Trim(dr_Chl(0).Item("ChallanPODtlID_R"))
                            txtChallanNo = Trim(dr_Chl(0).Item("ChallanNo"))
                            hdChallanRowID = Trim(dr_Chl(0).Item("pRowID"))
                            sRemQty = Trim(dr_Chl(0).Item("RemQty"))
                        End If
                        'RemQty
                        Response.Write("<table cellspacing='0' cellpadding='0' border='0'>")
                        Response.Write("<tr>")
                        Response.Write("<td width='1%' align='center' class='BorderTop BorderRight'>")
                        Response.Write("<input type='text' id='txtChallanNo_" & iRowCount & "' name='txtChallanNo_" & iRowCount & "' value='" & txtChallanNo & "' class='InputNoBorder AncHomePage' readonly style='100px; cursor:pointer;' ")
                        If dr_Chl.Length > 0 Then
                            Response.Write(" onclick='javascript:jsCallMasterForm(" & Chr(34) & "CHLNENTMAT" & Chr(34) & "," & Chr(34) & Trim(dr_Chl(0).Item("ChallanHdrID")) & Chr(34) & ")'>")
                        End If
                        Response.Write("</input>")
                        Response.Write("<input type='hidden' id='hdChallanNo_" & iRowCount & "' name='hdChallanNo_" & iRowCount & "' value='" & hdChallanNo & "'  ></input>")
                        Response.Write("<input type='hidden' id='hdChallanRowID_" & iRowCount & "' name='hdChallanRowID_" & iRowCount & "' value='" & hdChallanRowID & "'  ></input>")
                        Response.Write("</td>")
                        Response.Write("<td align='center' class='BorderTop' width='1%'>")
                        Response.Write("<input type='text' id='txtRemQty_" & iRowCount & "' name='txtRemQty_" & iRowCount & "' value='" & IIf(Val(sRemQty) = 0, "", Val(sRemQty)) & "' class='InputNoBorder' style='50px;text-align:center' readonly ></input>")
                        Response.Write("</td>")
                        Response.Write("</tr>")
                        Response.Write("<tr>")
                        Response.Write("<td align='center' class='BorderTop' colspan='2'>")
                        If Val(dtHdr.Rows(0).Item("Status")) = 0 AndAlso Not POFxn.IsChallanInUse("101", Trim(dtHdr.Rows(0).Item("pRowID"))) Then Response.Write("<a class='AncHomePage' href=javascript:IssueStockList(" & iRowCount & ") id='aChallanNo_" & iRowCount & "' name='aChallanNo_" & iRowCount & "' >Select Issue Stock</a>")
                        Response.Write("</td>")
                        Response.Write("</tr>")
                        Response.Write("</table>")
                    End If

                    Response.Write("</td>")
                End If

                ' Unit
                ' If InStr("__13__14__53__54__", "_" & Format(Val(strTrxTypeID), "00") & "_") <= 0 Then
                Response.Write("<td " & strToolTip & " class='BorderRight BorderTop questext' align='left' valign='top'>")
                If intViewMode < 2 Then Response.Write("<a class='questions' href='" & strChlnItemAnchor & "'>")
                Response.Write("" & Trim(dtItem.Rows(intLoop).Item("UnitDs")) & "")
                Response.Write("</a>&nbsp;</td>")
                ' -- End If


                ' Qty
                blnEditable = intMode > 0 And intViewMode > 0 And InStr("__12__31__33__34__36__46__", "_" & Format(Val(strTrxTypeID), "00") & "_") < 1
                blnClickable = intViewMode < 1
                dblValue = IIf(Val(strTrxTypeID) = 86, dtItem.Rows(intLoop).Item("PhysicalStockQty"), dtItem.Rows(intLoop).Item("Qty"))
                Response.Write("<td " & strToolTip & " nowrap width='2%' class='BorderRight BorderTop questext' align='center' valign='top'>")
                Response.Write("<input type='text' name='txtItemQty_" & iRowCount & "' id='txtItemQty_" & iRowCount & "' " _
                    & " value='" & Format(dblValue, "0.##") & "' " _
                    & " " & IIf(blnEditable, "", "readOnly") & " onchange='CalcQty(" & intLoop & ")' " _
                    & " " & IIf(blnClickable, " onclick='" & strChlnItemAnchor & "' ", "") & " " _
                    & " class='" & IIf(blnEditable, "InputBorder", "InputNoBorder") & " questext' " _
                    & " style='width: 70px; text-align:right; " & IIf(blnClickable, "cursor: pointer;", "") & " background-color: transparent;' />")
                Response.Write("</td>")

                If (InStr("__11__13__14__31__33__34__36__46__53__54__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0) _
                        Or (Val(strTrxTypeID) = 86 And dtHdr.Rows(0).Item("Status") = 65) Then    ' Physical Qty
                    blnEditable = intMode > 0 And intViewMode > 0 : blnClickable = intViewMode < 1
                    If Val(strTrxTypeID) <> 86 Then
                        dblValue = dtItem.Rows(intLoop).Item("PhysicalQty")
                    ElseIf dtItem.Rows(intLoop).Item("recType") = "O" Then
                        dblValue = dtItem.Rows(intLoop).Item("Qty")
                    Else : dblValue = 0
                    End If
                    Response.Write("<td " & strToolTip & " nowrap width='2%' class='BorderRight BorderTop questext' align='center' valign='top'>")
                    Response.Write("<input type='text' name='txtItemPhysicalQty_" & iRowCount & "' id='txtItemPhysicalQty_" & iRowCount & "' " _
                        & " value='" & IIf(dblValue > 0, Format(dblValue, "0.##"), "") & "' " _
                        & " " & IIf(blnEditable And Not blnAutoPhysical, " ", " readOnly ") & " onchange='CalcPhysicalQty(" & intLoop & ")' " _
                        & " " & IIf(blnClickable, " onclick='" & strChlnItemAnchor & "' ", "") & " " _
                        & " class='" & IIf(blnEditable, "InputBorder", "InputNoBorder") & " questext' " _
                        & " style='width: 70px; text-align:right; " & IIf(blnClickable, "cursor: pointer;", "") & " " & IIf(blnAutoPhysical, "border-width: 0;", "") & " background-color: transparent;' />")
                    Response.Write("</td>")
                End If

                If (Val(strTrxTypeID) = 11) Or (Val(strTrxTypeID) = 13) Or (Val(strTrxTypeID) = 14) Or (Val(strTrxTypeID) = 53) Or (Val(strTrxTypeID) = 54) Or (Val(strTrxTypeID) = 86 And dtHdr.Rows(0).Item("Status") = 65) Then    ' Accepted Qty
                    blnEditable = intMode > 0 And intViewMode > 0 : blnClickable = intViewMode < 1
                    If Val(strTrxTypeID) <> 86 Then
                        dblValue = dtItem.Rows(intLoop).Item("AcceptedQty")
                    ElseIf dtItem.Rows(intLoop).Item("recType") = "I" Then
                        dblValue = dtItem.Rows(intLoop).Item("Qty")
                    Else : dblValue = 0
                    End If
                    Response.Write("<td " & strToolTip & " nowrap width='2%' class='BorderRight BorderTop questext' align='center' valign='top'>")
                    Response.Write("<input type='text' name='txtItemAcceptedQty_" & iRowCount & "' id='txtItemAcceptedQty_" & iRowCount & "' " _
                        & " value='" & IIf(dblValue > 0, Format(dblValue, "0.##"), "") & "' " _
                        & " " & IIf(blnEditable, " ", " readOnly ") & " onchange='CalcAcceptedQty(" & intLoop & ")' " _
                        & " " & IIf(blnClickable, " onclick='" & strChlnItemAnchor & "' ", "") & " " _
                        & " class='" & IIf(blnEditable, "InputBorder", "InputNoBorder") & " questext' " _
                        & " style='width: 70px; text-align:right; " & IIf(blnClickable, "cursor: pointer;", "") & " " & IIf(blnAutoAccept, "border-width: 0;", "") & "background-color: transparent;' />")
                    Response.Write("</td>")
                End If

                ' Reference
                If blnShowRef Then
                    If InStr("__11__13__14__53__54__23__24__26__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then      ' Vendor/Supplier/Processor/Jobworker PO/ Internal Work Order Reference No.
                        strValue = BuildVendorPOReference(strChallanHdrID, dtItem.Rows(intLoop).Item("ItemID"), dtItem.Rows(intLoop).Item("ColorID"), dtItem.Rows(intLoop).Item("SizeID"))
                    ElseIf Val(strTrxTypeID) = 12 Then      ' Customer PO Reference No.
                        strValue = BuildPOProducedReference(strChallanHdrID, dtItem.Rows(intLoop).Item("ItemID"), dtItem.Rows(intLoop).Item("ColorID"))
                    Else                                ' Vendor Challan Reference No.
                        strValue = BuildVendorChallanReference(strChallanHdrID, dtItem.Rows(intLoop).Item("ItemID"), dtItem.Rows(intLoop).Item("ColorID"))
                    End If
                    Response.Write("<td " & strToolTip & " class='BorderRight BorderTop questext' align='center' valign='top'>")
                    Response.Write("<a class='questions' href='" & IIf(InStr("__11__13__14__53__54__23__24__26__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0, strPOItemAnchor, strChlnItemAnchor) & "'>")
                    Response.Write("" & IIf(Trim(strValue) = "", " - none - ", strValue) & "")
                    Response.Write("</a>&nbsp;</td>")
                End If

                If blnMatInsp Then
                    Dim strValue1 As String

                    Response.Write("<td " & strToolTip & " class='BorderRight BorderTop questext' align='center' valign='top'>")
                    If Val(dtItem.Rows(intLoop).Item("MatInspStatus")) >= 60 And Val(dtItem.Rows(intLoop).Item("MatInspStatus")) < 70 Then          '' 65- OnHold, Status <> 65- Rejected
                        strValue = FrontObject.GetIcon(IIf(Val(dtItem.Rows(intLoop).Item("MatInspStatus")) <> 65, BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CrossRed, BuyerEaseBH.FrontCommon.IconInfoTypeEnum.HandIcon))
                    ElseIf Val(dtItem.Rows(intLoop).Item("MatInspStatus")) = 40 Then                                                  '' Accepted
                        strValue = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptIcon)
                    ElseIf Val(dtItem.Rows(intLoop).Item("MatInspStatus")) > 40 And Val(dtItem.Rows(intLoop).Item("MatInspStatus")) <= 50 Then      '' Accepted with deviations
                        strValue = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptRed)
                    ElseIf Val(dtItem.Rows(intLoop).Item("MatInspStatus")) = 30 Then                                                  '' Feedback Inprogress
                        strValue = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.EditIcon)
                    ElseIf Val(dtItem.Rows(intLoop).Item("MatInspStatus")) = 20 Then                                                  '' Plan Aborted
                        strValue = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CrossBlue)
                    ElseIf Val(dtItem.Rows(intLoop).Item("MatInspStatus")) = 10 Then                                                  '' Plan Ready
                        strValue = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.OpenBlue)
                    Else                                                                                                '' Making A Plan
                        strValue = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.Hourglass)
                    End If

                    strValue1 = Replace(Trim(dtItem.Rows(intLoop).Item("StatusDescr")), "'", "''")

                    If Not IsDBNull(dtItem.Rows(intLoop).Item("MatInspDt")) Then
                        Response.Write("<img src='" & strValue & "' title='" & strValue1 & "' alt='" & strValue1 & "' />")
                        'If blnFail Then Response.Write("&nbsp;<span class='ErrorMessage Bold'>F</span>")
                    End If

                    Response.Write("<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "MATINSP" & Chr(34) & "," & Chr(34) & Trim(dtItem.Rows(intLoop).Item("ChallanDtlRowID")) & Chr(34) & "," & Chr(34) & Trim(dtItem.Rows(intLoop).Item("MatInspID")) & Chr(34) & ")'>")
                    Response.Write("" & IIf(IsDBNull(dtItem.Rows(intLoop).Item("MatInspDt")), " Inspect ", Format(IIf(IsDBNull(dtItem.Rows(intLoop).Item("MatInspDt")), "", dtItem.Rows(intLoop).Item("MatInspDt")), "dd-MMM-yyyy")) & "")
                    Response.Write("</a>&nbsp;</td>")
                End If

                If intMode > 0 And InStr("__31__46__", "_" & Format(Val(strTrxTypeID), "00") & "_") < 1 Then
                    ' Delete Item + [Color]
                    Response.Write("<td width='6%' align='center' valign='top' class='BorderRightSilver BorderTop questext'>&nbsp;")
                    Response.Write("<input type='checkbox' name='chkRemove_" & iRowCount & "' id='chkRemove_" & iRowCount & "' value='" & dtItem.Rows(intLoop).Item("ChallanDtlRowID") & "' />")
                    Response.Write("&nbsp;</td>")
                Else
                    ' Item Ref
                    If Not blnItemRepeat Then
                        Response.Write("<td " & strToolTip & " rowspan=" & intItemRows & " width='2%' class='BorderRightSilver BorderTop questext' align='left' valign='top'>")
                        If intViewMode < 2 Then Response.Write("<a class='questions' href='" & strChlnItemAnchor & "'>")
                        Response.Write("" & FrontObject.removeZeros(dtItem.Rows(intLoop).Item("ItemNo"), 2) & "")
                        Response.Write("</a>&nbsp;</td>")
                    End If
                End If

                Response.Write("</tr>")
                intLoop += 1
                iRowCount += 1
            End While

            Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='" & iRowCount & "' />")

            ' ====================================================================================================================

            Response.Write("<tr><td colspan='" & intColumns + 3 & "' align='right' class='NinePx BorderTopSilver'>&nbsp;")
            If intMode > 0 And InStr("__31__46__", "_" & Format(Val(strTrxTypeID), "00") & "_") < 1 And dtItem.Rows.Count > 0 Then
                Response.Write("<input name='btnDeleteMe' id='btnDeleteMe' class='InputButtonBorder XXSmall' style='width: 98px; height: 22px' onclick='javascript:BulkAction(7, " & Chr(34) & "Delete" & Chr(34) & ", " & Chr(34) & "" & btnDeleteItem.ClientID & "" & Chr(34) & ")' type='button' value='Delete Item(s)' />")
            End If
            Response.Write("</td></tr>")
            Response.Write("</table>")
        End Sub
        Private Sub GetStockInHand(ByRef drHdr As DataRow, ByRef drItem As DataRow)
            Dim dblStockInHand As Object
            Dim colKey As New Collection()

            ' -- Initialize Collection Valiables -------------------------------
            colKey.Add(0, "StoreWise")
            colKey.Add(0, "CompanyWise")
            colKey.Add(drHdr.Item("StoreID"), "StoreID")
            colKey.Add(drHdr.Item("CompanyID"), "CompanyID")
            colKey.Add(drHdr.Item("FinYearID"), "FinYearID")
            colKey.Add(CommonFxn.DateCheck.DateToString(drHdr.Item("StockDt"), intDtFormat), "AsOnDate")

            colKey.Add(0, "ColorWise")
            colKey.Add(0, "SizeWise")
            colKey.Add(0, "ExpiryWise")
            colKey.Add(drItem.Item("ItemID"), "ItemID")
            colKey.Add(drItem.Item("IsColor"), "IsColor")
            colKey.Add(drItem.Item("IsSize"), "IsSize")
            colKey.Add(drItem.Item("IsExpiry"), "IsExpiry")
            colKey.Add(drItem.Item("ColorID"), "ColorID")
            'Toram Customization Because InHand Stock Not Display Properly if Material Width Is Applicable By DK(30JUL2015)
            If Val(strMaterialType) = 0 Then
                colKey.Add(drItem.Item("SizeID"), "SizeID")
            Else
                colKey.Add("", "SizeID")
            End If

            colKey.Add("", "ExpiryDt")
            ' ------------------------------------------------------------------

            ' -- Get Stock-in-hand ---------------------------------------------
            dblStockInHand = POFxn.StockInHand(colKey, False).Compute("Sum(StockQty)", "1=1")
            If IsDBNull(dblStockInHand) Then dblStockInHand = 0
            drItem.Item("StockQty") = dblStockInHand
            ' ------------------------------------------------------------------

        End Sub
        Private Function BuildVendorPOReference(ByVal strChallanHdrIDPO As String, ByVal strItemIDPO As String, ByVal strColorIDPO As String, Optional ByVal strSizeID As String = "") As String
            Dim intPOLoop As Integer
            Dim strSQL, strPONo, strPOString As String
            Dim dsPO As DataSet

            ' ----- Build Query ------------------------------------------------
            If Val(strTrxTypeID) = 11 And Val(strMaterialType) = 1 Then
                strSQL = " SELECT DISTINCT POHdr.BuyerPONo  + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS BuyerPONo, " & _
                    " POHdr.IIPONo, POHdr.ReciptDate, POHdr.BuyerPODt " & _
                    " From ChallanDtl cDtl " & _
                    " Inner Join ChallanPODtl cPODtl on cPODtl.ChallanDtlID = cDtl.pRowID " & _
                    " Inner Join POItemDtl on POItemDtl.pRowID =  cPODtl.POItemDtlID " & _
                    " Inner Join POItemHdr on POItemHdr.pRowID =  POItemDtl.POItemHdrID " & _
                    " Inner Join POHdr on POHdr.pRowID =  POItemHdr.POID " & _
                    " Where cDtl.ChallanHdrID = '" & Trim(strChallanHdrIDPO) & "' " & _
                    "           And cDtl.ItemID = '" & Trim(strItemIDPO) & "' " & _
                    "           And cDtl.ColorID " & IIf(Trim(strColorIDPO) = "", " is null", " = '" & Trim(strColorIDPO) & "' ") & " "

                '---------------Change By Vinay Kumar Rai for Material------------------
            ElseIf InStr("__54__34__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then
                strSQL = " Select DISTINCT vHdr.IIVPoNo AS BuyerPONo, " & _
                  " ISNULL(vHdr.IIVPoNo,'') as IIPONo,'' ReciptDate, Convert(varchar(11),vHdr.vPoDate) BuyerPODt " & _
                 " From ChallanDtl cDtl   " & _
                " Inner Join ChallanPODtl cPODtl on cPODtl.ChallanDtlID = cDtl.pRowID   " & _
                " Inner Join vPOHdr vHdr On vHdr.pRowID = cPODtl.VPOInputItemDtlID " & _
                 " Where cDtl.ChallanHdrID = '" & Trim(strChallanHdrIDPO) & "' " & _
                    "           And cDtl.ItemID = '" & Trim(strItemIDPO) & "' " & _
                    "           And cDtl.ColorID " & IIf(Trim(strColorIDPO) = "", " is null", " = '" & Trim(strColorIDPO) & "' ") & " "
            ElseIf Val(strTrxTypeID) = 23 Then
                strSQL = " Select DISTINCT vHdr.IIVPoNo AS BuyerPONo, " & _
                  " ISNULL(vHdr.IIVPoNo,'') as IIPONo,'' ReciptDate, Convert(varchar(11),vHdr.vPoDate) BuyerPODt " & _
               " From ChallanDtl cDtl  " & _
               " Inner Join ChallanPODtl cPODtl on cPODtl.ChallanDtlID = cDtl.pRowID  " & _
               " Inner Join VPoRawMaterial vIdtl on vIdtl.pRowID=cPODtl.vpoInputItemDtlID " & _
               " Inner Join VpoItemDtl vMRef on vMref.pRowID=vIdtl.VpoItemDtlId  Inner Join vPOHdr " & _
               " vHdr On vHdr.pRowID = vMref.VPoHdrId  " & _
                 " Where cDtl.ChallanHdrID = '" & Trim(strChallanHdrIDPO) & "' " & _
                    "           And cDtl.ItemID = '" & Trim(strItemIDPO) & "' " & _
                    "           And cDtl.ColorID " & IIf(Trim(strColorIDPO) = "", " is null", " = '" & Trim(strColorIDPO) & "' ") & " "
            ElseIf Val(strTrxTypeID) = 24 OrElse Val(strTrxTypeID) = 26 Then
                strSQL = " Select DISTINCT vHdr.IIVPoNo AS BuyerPONo, " & _
                  " ISNULL(vHdr.IIVPoNo,'') as IIPONo,'' ReciptDate, Convert(varchar(11),vHdr.vPoDate) BuyerPODt " & _
               " From ChallanDtl cDtl  " & _
               " Inner Join ChallanPODtl cPODtl on cPODtl.ChallanDtlID = cDtl.pRowID  " & _
               " Inner Join vpoInPutmaterialdtl vIdtl on vIdtl.pRowID=cPODtl.vpoInputItemDtlID " & _
               " Inner Join VpoMrpRef vMRef on vMref.pRowID=vIdtl.VPOMRPRefID  Inner Join vPOHdr " & _
               " vHdr On vHdr.pRowID = vMref.VPoHdrId  " & _
                 " Where cDtl.ChallanHdrID = '" & Trim(strChallanHdrIDPO) & "' " & _
                    "           And cDtl.ItemID = '" & Trim(strItemIDPO) & "' " & _
                    "           And cDtl.ColorID " & IIf(Trim(strColorIDPO) = "", " is null", " = '" & Trim(strColorIDPO) & "' ") & " "
            ElseIf Val(strTrxTypeID) = 14 Then
                strSQL = " Select DISTINCT vHdr.IIVPoNo AS BuyerPONo, " & _
                  " ISNULL(vHdr.IIVPoNo,'') as IIPONo,'' ReciptDate, Convert(varchar(11),vHdr.vPoDate) BuyerPODt " & _
               " From ChallanDtl cDtl  " & _
               " Inner Join ChallanPODtl cPODtl on cPODtl.ChallanDtlID = cDtl.pRowID  " & _
               " Inner Join vpoOutPutmaterialdtl vIdtl on vIdtl.pRowID=cPODtl.vpoInputItemDtlID " & _
               " Inner Join VpoMrpRef vMRef on vMref.pRowID=vIdtl.VPOMRPRefID  Inner Join vPOHdr " & _
               " vHdr On vHdr.pRowID = vMref.VPoHdrId  " & _
                 " Where cDtl.ChallanHdrID = '" & Trim(strChallanHdrIDPO) & "' " & _
                    "           And cDtl.ItemID = '" & Trim(strItemIDPO) & "' " & _
                    "           And cDtl.ColorID " & IIf(Trim(strColorIDPO) = "", " is null", " = '" & Trim(strColorIDPO) & "' ") & " "
            Else

                strSQL = " Select DISTINCT vHdr.IIVPoNo AS BuyerPONo, " & _
                " ISNULL(vHdr.IIVPoNo,'') as IIPONo,'' ReciptDate, Convert(varchar(11),vHdr.vPoDate) BuyerPODt " & _
                 " From ChallanDtl cDtl " & _
                " Inner Join ChallanPODtl cPODtl on cPODtl.ChallanDtlID = cDtl.pRowID " & _
                 "Inner Join VPOItemDtl vIDtl On vIDtl.pRowID = cPODtl.vPOItemDtlID " & _
                " Inner Join vPOHdr vHdr On vHdr.pRowID = vIDtl.vPohdrID " & _
                 " Where cDtl.ChallanHdrID = '" & Trim(strChallanHdrIDPO) & "' " & _
                    "           And cDtl.ItemID = '" & Trim(strItemIDPO) & "' " & _
                    "           And cDtl.ColorID " & IIf(Trim(strColorIDPO) = "", " is null", " = '" & Trim(strColorIDPO) & "' ") & " "
                strSQL &= IIf(strTrxTypeID = "13" AndAlso Trim(strSizeID) <> "", " And cDtl.SizeID = '" & strSizeID & "'", "")
            End If
            dsPO = CommonFxn.GetData(strSQL)
            ' ------------------------------------------------------------------

            ' ----- Build String -----------------------------------------------
            strPOString = ""
            For intPOLoop = 0 To dsPO.Tables(0).Rows.Count - 1
                strPONo = ""
                If Trim(dsPO.Tables(0).Rows(intPOLoop).Item("BuyerPONo")) <> "" Then
                    strPONo &= Trim(dsPO.Tables(0).Rows(intPOLoop).Item("BuyerPONo"))
                Else
                    strPONo &= Trim(dsPO.Tables(0).Rows(intPOLoop).Item("IIPONo"))
                End If


                'If Not IsDBNull(dsPO.Tables(0).Rows(intPOLoop).Item("BuyerPODt")) Then
                '    strPONo &= " dtd " & CommonFxn.DateCheck.DateToString(dsPO.Tables(0).Rows(intPOLoop).Item("BuyerPONo"), intDtFormat, True)
                'ElseIf Not IsDBNull(dsPO.Tables(0).Rows(intPOLoop).Item("BuyerPODt")) Then
                '    strPONo &= " dtd " & CommonFxn.DateCheck.DateToString(dsPO.Tables(0).Rows(intPOLoop).Item("ReciptDate"), intDtFormat, True)
                'End If
                If InStr(strPOString, strPONo) < 1 Then
                    strPOString &= IIf(Trim(strPOString) = "", "", ", ") & strPONo
                End If
            Next
            ' ------------------------------------------------------------------
            Return strPOString
        End Function
        Private Function BuildVendorChallanReference(ByVal strChallanHdrIDPO As String, ByVal strItemIDPO As String, ByVal strColorIDPO As String) As String
            Dim intPOLoop As Integer
            Dim strSQL, strPONo, strPOString As String
            Dim dsPO As DataSet

            ' ----- Build Query ------------------------------------------------
            strSQL = " Select DISTINCT cHdrRef.ChallanNo, cHdrRef.StockDt, cHdrRef.ChallanRefNo, cHdrRef.ChallanRefDt " & _
                " From ChallanDtl cDtl " & _
                " Inner Join ChallanDtl cDtlRef on cDtlRef.pRowID = cDtl.ChallanDtlID " & _
                " Inner Join ChallanHdr cHdrRef on cHdrRef.pRowID = cDtlRef.ChallanHdrID " & _
                " Where cDtl.ChallanHdrID = '" & Trim(strChallanHdrIDPO) & "' " & _
                "           And cDtl.ItemID = '" & Trim(strItemIDPO) & "' " & _
                "           And cDtl.ColorID " & IIf(Trim(strColorIDPO) = "", " is null", " = '" & Trim(strColorIDPO) & "' ") & " "
            dsPO = CommonFxn.GetData(strSQL)
            ' ------------------------------------------------------------------

            ' ----- Build String -----------------------------------------------
            strPOString = ""
            For intPOLoop = 0 To dsPO.Tables(0).Rows.Count - 1
                strPONo = Trim(dsPO.Tables(0).Rows(intPOLoop).Item("ChallanNo"))
                'If Not IsDBNull(dsPO.Tables(0).Rows(intPOLoop).Item("StockDt")) Then
                '    strPONo &= " dtd " & CommonFxn.DateCheck.DateToString(dsPO.Tables(0).Rows(intPOLoop).Item("StockDt"), intDtFormat, True)
                'End If
                If InStr(strPOString, strPONo) < 1 Then
                    strPOString &= IIf(Trim(strPOString) = "", "", "; ") & strPONo
                End If
            Next
            ' ------------------------------------------------------------------
            Return strPOString
        End Function
        Private Function BuildPOProducedReference(ByVal strChallanHdrIDPO As String, ByVal strItemIDPO As String, ByVal strColorIDPO As String) As String
            Dim intPOLoop As Integer
            Dim strSQL, strPONo, strPOString As String
            Dim dsPO As DataSet

            ' ----- Build Query ------------------------------------------------
            strSQL = " Select DISTINCT POHdr.BuyerPONo + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS BuyerPONo," & _
                " POHdr.IIPONo, POHdr.ReciptDate, POHdr.BuyerPODt " & _
                " From ChallanDtl cDtl " & _
                " Inner Join POItemDtl on POItemDtl.pRowID = cDtl.POItemDtlID " & _
                " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                " Where cDtl.ChallanHdrID = '" & Trim(strChallanHdrIDPO) & "' " & _
                "           And cDtl.ItemID = '" & Trim(strItemIDPO) & "' " & _
                "           And cDtl.ColorID " & IIf(Trim(strColorIDPO) = "", " is null", " = '" & Trim(strColorIDPO) & "' ") & " "
            dsPO = CommonFxn.GetData(strSQL)
            ' ------------------------------------------------------------------

            ' ----- Build String -----------------------------------------------
            strPOString = ""
            For intPOLoop = 0 To dsPO.Tables(0).Rows.Count - 1
                strPONo = ""
                If Trim(dsPO.Tables(0).Rows(intPOLoop).Item("BuyerPONo")) <> "" Then
                    strPONo &= Trim(dsPO.Tables(0).Rows(intPOLoop).Item("BuyerPONo"))
                Else
                    strPONo &= Trim(dsPO.Tables(0).Rows(intPOLoop).Item("IIPONo"))
                End If
                If InStr(strPOString, strPONo) < 1 Then
                    strPOString &= IIf(Trim(strPOString) = "", "", "; ") & strPONo
                End If
            Next
            ' ------------------------------------------------------------------
            Return strPOString
        End Function
#End Region

#End Region

#Region " Save Data "

        Private Sub BtnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick, btnReady.ServerClick
            Dim blnHdrDirty, blnItemDirty, blnMakeItReady As Boolean

            ' -- Get Data from Forms to DataTables ------------------------------------
            blnMakeItReady = UCase(sender.id) = "BTNREADY"
            blnHdrDirty = GetChallanHeader()
            blnItemDirty = GetItemDetails()
            ' -------------------------------------------------------------------------

            ' == Server Size Validation =================================================================================
            ' -- Check if Challan No. is exists ---------------------------------------
            If CommonFxn.CodeGenerationLogic.IsFeedable("41") And Val(strTrxTypeID) <> 81 Then
                strQry = " Select pRowID, TrxDt from ChallanHdr " & _
                    " Where StoreID = '" & Trim(dtHdr.Rows(0).Item("StoreID")) & "' " & _
                    "       And CompanyID = '" & Trim(dtHdr.Rows(0).Item("CompanyID")) & "' " & _
                    "       And FinYearID = '" & Trim(dtHdr.Rows(0).Item("FinYearID")) & "' " & _
                    "       And ChallanNo = '" & Replace(Trim(dtHdr.Rows(0).Item("ChallanNo")), "'", "''") & "' " & _
                    "       And pRowID <> '" & Trim(strChallanHdrID) & "' "
                ds = CommonFxn.GetData(strQry)
                If ds.Tables(0).Rows.Count > 0 Then
                    ErrorCode2Msg("The " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~41~41")) & " (" & Trim(dtHdr.Rows(0).Item("ChallanNo")) & ") has already being entered " _
                        & "on " & CommonFxn.DateCheck.DateToString(ds.Tables(0).Rows(0).Item("TrxDt"), intDtFormat, True, True) & ". " _
                        & "Cannot save.")
                    Exit Sub
                End If
            End If
            ' -------------------------------------------------------------------------

            ' -- Check if Opening Stock (or Physical Stock-taking exists --------------
            If Trim(strChallanHdrID) = "" And InStr("__81__86__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then
                strQry = " Select pRowID from ChallanHdr " & _
                    " Where TrxType = '" & Format(Val(strTrxTypeID), "00") & "' " & _
                    "       And StoreID = '" & Trim(dtHdr.Rows(0).Item("StoreID")) & "' " & _
                    "       And CompanyID = '" & Trim(dtHdr.Rows(0).Item("CompanyID")) & "' "
                If Val(strTrxTypeID) = 81 Then
                    strQry &= " And FinYearID = '" & Trim(dtHdr.Rows(0).Item("FinYearID")) & "' "
                Else
                    strQry &= " And StockDt = '" & Format(dtHdr.Rows(0).Item("StockDt"), "dd-MMM-yyyy") & "' "
                End If
                ds = CommonFxn.GetData(strQry)
                If ds.Tables(0).Rows.Count > 0 Then
                    ErrorCode2Msg("Loading pre-existing " & Trim(dtHdr.Rows(0).Item("TrxTypeName")) & " data.")
                    strChallanHdrID = ds.Tables(0).Rows(0).Item(0)
                    LoadData()
                    Exit Sub
                End If
            End If
            ' -------------------------------------------------------------------------

            ' -- Check If Vendor Challan Ref exists -----------------------------------
            If Trim(dtHdr.Rows(0).Item("ChallanRefNo")) <> "" And InStr("__11__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 And Val(strMaterialType) = 1 Then
                strQry = " Select pRowID, TrxDt from ChallanHdr " & _
                    " Where TrxType = '" & Format(Val(strTrxTypeID), "00") & "' " & _
                    "       And VendorID = '" & Trim(dtHdr.Rows(0).Item("VendorID")) & "' " & _
                    "       And ChallanRefNo = '" & Replace(Trim(dtHdr.Rows(0).Item("ChallanRefNo")), "'", "''") & "' " & _
                    "       And pRowID <> '" & Trim(strChallanHdrID) & "' "
                ds = CommonFxn.GetData(strQry)
                If ds.Tables(0).Rows.Count > 0 Then
                    ErrorCode2Msg("The vendor challan (reference: " & Trim(dtHdr.Rows(0).Item("ChallanRefNo")) & ") has already being entered " _
                        & "on " & CommonFxn.DateCheck.DateToString(ds.Tables(0).Rows(0).Item("TrxDt"), intDtFormat, True, True) & ". " _
                        & "Cannot save.")
                    Exit Sub
                End If
            End If
            ' -- Check If Supplier Challan Ref exists -----------------------------------
            If Trim(dtHdr.Rows(0).Item("ChallanRefNo")) <> "" And InStr("__11__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 And Val(strMaterialType) = 0 Then
                strQry = " Select pRowID, TrxDt from ChallanHdr " & _
                    " Where TrxType = '" & Format(Val(strTrxTypeID), "00") & "' " & _
                    "       And VendorID = '" & Trim(dtHdr.Rows(0).Item("VendorID")) & "' " & _
                    "       And ChallanRefNo = '" & Replace(Trim(dtHdr.Rows(0).Item("ChallanRefNo")), "'", "''") & "' " & _
                    "       And pRowID <> '" & Trim(strChallanHdrID) & "' "
                ds = CommonFxn.GetData(strQry)
                If ds.Tables(0).Rows.Count > 0 Then
                    ErrorCode2Msg("The vendor challan (reference: " & Trim(dtHdr.Rows(0).Item("ChallanRefNo")) & ") has already being entered " _
                        & "on " & CommonFxn.DateCheck.DateToString(ds.Tables(0).Rows(0).Item("TrxDt"), intDtFormat, True, True) & ". " _
                        & "Cannot save.")
                    Exit Sub
                End If
            End If
            ' -------------------------------------------------------------------------
            ' ===========================================================================================================

            ' == Save Data ==============================================================================================
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If

            ' -- Save Challan Header --------------------------------------------------
            If Not SaveChallanHeader(blnHdrDirty) Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                ErrorCode2Msg("Could not Update Header Information!!")
                Exit Sub
            End If
            ' -------------------------------------------------------------------------




            ' -- Save Challan Item Details --------------------------------------------
            If blnItemDirty Then
                If Not SavaItemDetails() Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not Update Item Information!!")
                    Exit Sub
                End If

                If Val(strTrxTypeID) = 23 OrElse Val(strTrxTypeID) = 24 Then
                    If Not Save_ChallanIssueAgainstReceived() Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not Save Issue Stock Information!!")
                        Exit Sub
                    End If
                End If


            End If
            ' -------------------------------------------------------------------------

            ' -- Set Auto Physical & Accepted Qty -------------------------------------
            If Not SavaAutoFillQty() Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                ErrorCode2Msg("Could not set Item quantities!")
                Exit Sub
            End If
            ' -------------------------------------------------------------------------

            ' -- Update Stock in-hand -------------------------------------------------
            If InStr("__23__24__26__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then
                If Not POFxn.UpdateStockInHand(strTrxTypeID, strChallanHdrID) Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not Update Stock in-hand!")
                    Exit Sub
                End If
            End If
            ' -------------------------------------------------------------------------

            ' -- Make it Ready ----------Changed by--Vinay Rai-------------------------
            If blnMakeItReady Then
                If InStr("__23__24__26__", "_" & Format(Val(strTrxTypeID), "00") & "_") < 1 OrElse (InStr("__23__24__26__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 AndAlso dt_ChlIssueAgainstRec.Rows.Count > 0) Then
                    If ValidateRefQty(Val(strTrxTypeID)) Then
                        If Not POFxn.SaveStockTransactionStatus(dtHdr.Rows(0).Item("StoreID"), strTrxTypeID, strChallanHdrID, dtHdr.Rows(0).Item("Status"), 20, strMaterialType) Then
                            ErrorCode2Msg("Could not " & Mid(UCase(sender.id), 4) & " the Stock Transaction " & Trim(dtHdr.Rows(0).Item("TrxTypeName")) & "!")
                        End If
                    Else
                        ErrorCode2Msg("Could not Ready the Stock Transaction " & Trim(dtHdr.Rows(0).Item("TrxTypeName")) & "! Issue Qty is greater than reference qty.")
                        blnErr = True
                    End If
                Else
                    ErrorCode2Msg("Could not Ready the Stock Transaction " & Trim(dtHdr.Rows(0).Item("TrxTypeName")) & "! Issue Stock is not selected.")
                    blnErr = True
                End If
            End If
            ' -------------------------------------------------------------------------
            ' ===========================================================================================================
            CommonFxn.ExecuteQuery("Commit Tran")
            If intMode = 1 Then intSuccess = 1
            If Not blnErr Then ErrorCode2Msg("")
            LoadData()
        End Sub

        Private Function ValidateRefQty(ByVal trxType As Int16) As Boolean
            If trxType <> 23 AndAlso trxType <> 24 AndAlso trxType <> 26 Then Return True
            Dim dr_Chl() As DataRow
            For i = 0 To dtItem.Rows.Count - 1
                dr_Chl = dt_ChlIssueAgainstRec.Select("ChallanDtlID_I='" & Trim(dtItem.Rows(i).Item("ChallanDtlRowID")) & "'")
                If dr_Chl.Length > 0 Then
                    If dtItem.Rows(i).Item("Qty") > Val(dr_Chl(0).Item("RemQty")) Then Return False
                End If
            Next
            Return True
        End Function

        Private Sub ErrorCode2Msg(Optional ByVal strErr As String = "")
            lblErrorMsg.Text = Trim(strErr)
            lblErrorMsg.Visible = Trim(strErr) <> ""
        End Sub


#Region " Save & Get Challan Header "
        '---------------FeedBack Entry By Deepak
        Private Function SaveFeedBackIssueEntry(ByVal strCallhdrID As String) As Boolean
            If Trim(strFeedBackEntry) = "" Then Return True
            Dim SArray(), strChallDtlpRowID, strItemID, strVPOID, ColorID, SizeID, UnitID As String
            SArray = strFeedBackEntry.Split("^")
            ColorID = "" : SizeID = "" : UnitID = ""
            If SArray.Length < 3 Then Return False

            strVPOID = SArray(0)
            strItemID = SArray(1)
            UnitID = SArray(3)
            ColorID = SArray(4)
            SizeID = SArray(5)
            If strItemID = "" Or strVPOID = "" Then Return True

            strChallDtlpRowID = CommonFxn.GenerateNewID("ChallanDtl")
            strQry = " Insert Into ChallanDtl( pRowID, LocID, ChallanHdrID, ItemID, UnitID, ColorID, SizeID, " & _
                            " Rate,  StockDt, " & _
                            " Qty, PhysicalQty, AcceptedQty, RejectedQty, PhysicalStockQty, StockQty, " & _
                            " Remarks, recType, recDirty, recEnable, recUser, recDt, recAddUser, recAddDt ) " & _
                            " values ( '" & Trim(strChallDtlpRowID) & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & Trim(strCallhdrID) & "', '" & Trim(strItemID) & "', " & _
                              " " & IIf(Trim(UnitID) = "", "NULL", "'" & Trim(UnitID) & "'") & ", " & _
                              " " & IIf(Trim(ColorID) = "", "NULL", "'" & Trim(ColorID) & "'") & ", " & _
                              " " & IIf(Trim(SizeID) = "", "NULL", "'" & Trim(SizeID) & "'") & ", " & _
                            " 0, " & _
                            " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("StockDt"), intDtFormat), intDtFormat) & ", " & _
                            " " & Val(SArray(2)) & ", " & _
                            " " & Val(0) & ", " & _
                            " " & Val(0) & ", " & _
                            " " & Val(0) & ", " & _
                            " " & Val(0) & ", " & _
                            " " & Val(0) & ", " & _
                            " '', " & _
                            " '" & IIf(InStr("__26__33__34__36__46__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0, "O", "I") & "', " & _
                            " 1, 1, '" & Trim(CommonFxn.User.ID) & "', getdate(), '" & Trim(CommonFxn.User.ID) & "', getdate()) "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False



            Return True
        End Function

        Private Function SaveChallanHeader(ByVal blnDirty As Boolean) As Boolean

            If Trim(strChallanHdrID) = "" Then
                ' POFxn.GenerateChallanNo(dtHdr.Rows(0))
                strChallanHdrID = CommonFxn.GenerateNewID("ChallanHdr")
                If Trim(dtHdr.Rows(0).Item("ChallanNo")) = "" Then dtHdr.Rows(0).Item("ChallanNo") = FrontObject.removeZeros(strChallanHdrID, 3)
                strQry = "Insert Into ChallanHdr ( pRowID, LocID, StoreID, CompanyID, TrxType, recType, " & _
                    " FinYearID, VendorID, ToStoreID, StockDt, TrxDt, ChallanNo, ChallanSrNo, " & _
                    " ChallanRefNo, ChallanRefDt, ChallanRefID, InvoiceRefID, Remarks, Status, " & _
                    " recDirty, recEnable, recUser, recDt, recAddUser, recAddDt,numval1) " & _
                    " Values ( '" & Trim(strChallanHdrID) & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & Trim(dtHdr.Rows(0).Item("StoreID")) & "', " & _
                    " '" & Trim(dtHdr.Rows(0).Item("CompanyID")) & "', " & _
                    " '" & Format(Val(strTrxTypeID), "00") & "', " & _
                    " '" & Trim(dtHdr.Rows(0).Item("recType")) & "', " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("FinYearID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("FinYearID")) & "'") & ", " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("VendorID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("VendorID")) & "'") & ", " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("ToStoreID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("ToStoreID")) & "'") & ", " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("StockDt"), intDtFormat), intDtFormat) & ", " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("TrxDt"), intDtFormat), intDtFormat) & ", " & _
                    " '" & Replace(Trim(dtHdr.Rows(0).Item("ChallanNo")), "'", "''") & "', " & _
                    " " & dtHdr.Rows(0).Item("ChallanSrNo") & ", " & _
                    " '" & Replace(Trim(dtHdr.Rows(0).Item("ChallanRefNo")), "'", "''") & "', " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ChallanRefDt"), intDtFormat), intDtFormat) & ", " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("ChallanRefID")) = "", "null", "'" & Trim(dtHdr.Rows(0).Item("ChallanRefID")) & "'") & ", " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("InvoiceRefID")) = "", "null", "'" & Trim(dtHdr.Rows(0).Item("InvoiceRefID")) & "'") & ", " & _
                    " '" & Replace(Trim(dtHdr.Rows(0).Item("Remarks")), "'", "''") & "', " & _
                    " 0, 1, 1, '" & CommonFxn.User.ID & "', getdate(), '" & CommonFxn.User.ID & "', getDate()," & Val(strMaterialType) & ") "
                'Added Tracking on (CommonFxn.ExecuteQuery) DataAudit by Vivek Singh 22-Jan-2016
                If CommonFxn.ExecuteQuery(strQry, strChallanHdrID, "Insert TrxTypeID=" & strTrxTypeID & "", "ChallanHdr") < 0 Then strChallanHdrID = "" : Return False

                '---------------FeedBack Entry By Deepak
                If Not SaveFeedBackIssueEntry(strChallanHdrID) Then Return False
                '---------------FeedBack Entry By Deepak

                If Not CommonFxn.CodeGenerationLogic.GenerateNumber("41", strChallanHdrID) Then strChallanHdrID = "" : Return False

                If Val(strTrxTypeID) = 46 Then
                    If Not SaveDispatchChallanItemDetails(strChallanHdrID, Trim(dtHdr.Rows(0).Item("InvoiceRefID"))) < 0 Then
                        strChallanHdrID = ""
                        Return False
                    End If
                ElseIf Val(strTrxTypeID) = 31 Then
                    If Not SaveReceiveFromStoreChallanItemDetails(strChallanHdrID, Trim(dtHdr.Rows(0).Item("ChallanRefID"))) < 0 Then
                        strChallanHdrID = ""
                        Return False
                    End If
                ElseIf Val(strTrxTypeID) = 81 Then
                    If Not SaveOpeningStockFromPreviousYear(strChallanHdrID, dtHdr.Rows(0)) < 0 Then
                        strChallanHdrID = ""
                        Return False
                    End If
                End If



            ElseIf blnDirty Then
                strQry = " Update ChallanHdr Set " & _
                    " ChallanNo = '" & Replace(Trim(dtHdr.Rows(0).Item("ChallanNo")), "'", "''") & "', " & _
                    " ChallanRefNo = '" & Replace(Trim(dtHdr.Rows(0).Item("ChallanRefNo")), "'", "''") & "', " & _
                    " ChallanRefDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ChallanRefDt"), intDtFormat), intDtFormat) & ", " & _
                    " ChallanRefID = " & IIf(Trim(dtHdr.Rows(0).Item("ChallanRefID")) = "", "null", "'" & Trim(dtHdr.Rows(0).Item("ChallanRefID")) & "'") & ", " & _
                    " InvoiceRefID = " & IIf(Trim(dtHdr.Rows(0).Item("InvoiceRefID")) = "", "null", "'" & Trim(dtHdr.Rows(0).Item("InvoiceRefID")) & "'") & ", " & _
                    " Remarks = '" & Replace(Trim(dtHdr.Rows(0).Item("Remarks")), "'", "''") & "', " & _
                    " recUser = '" & CommonFxn.User.ID & "', recDt = getdate() " & _
                    " Where pRowID = '" & Trim(strChallanHdrID) & "' "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            End If
            Return True
        End Function

        '----------Changed By Vinay Kumar Rai supplier/Processo/Jobworker Challan------------------------------------ 

        Private Function GetChallanHeader() As Boolean
            Dim blnDirty As Boolean

            If Trim(strChallanHdrID) = "" Then
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ChallanNo", Trim(Request("txtChallanNo")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "TrxDt", Trim(Request("txtTrxDt")), blnDirty, "D", intDtFormat)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "StockDt", Trim(Request("txtStockDt")), blnDirty, "D", intDtFormat)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "StoreID", cboStores.SelectedValue, blnDirty)
                If Val(strTrxTypeID) = 81 Then
                    blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "FinYearID", cboYear.SelectedValue, blnDirty)
                Else
                    dtHdr.Rows(0).Item("FinYearID") = CommonFxn.GetFiscalYear(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("StockDt"), intDtFormat), , intDtFormat).Item("FiscalYearID")
                End If
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CompanyID", cboCompany.SelectedValue, blnDirty)

                If InStr("__11__36__46__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 And Val(strMaterialType) = 1 Then
                    blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "VendorName", Trim(Request("txtVendorName")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "VendorID", Trim(Request("txtVendorID")), blnDirty)
                End If
                If InStr("__11__36__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 And Val(strMaterialType) = 0 Then
                    blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "VendorName", Trim(Request("txtSupplierName")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "VendorID", Trim(Request("txtSupplierID")), blnDirty)
                End If
                If InStr("__13__23__33__53__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then
                    blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "VendorName", Trim(Request("txtProcessorName")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "VendorID", Trim(Request("txtProcessorID")), blnDirty)
                End If
                If InStr("__14__24__34__54__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then
                    blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "VendorName", Trim(Request("txtJobworkerName")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "VendorID", Trim(Request("txtJobworkerID")), blnDirty)
                End If
                If InStr("__26__31__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then
                    blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ToStoreName", Trim(Request("txtToStoreName")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ToStoreID", Trim(Request("txtToStoreID")), blnDirty)
                End If

                If InStr("__11__12__13__14__31__53__54__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then            ' Receipt
                    dtHdr.Rows(0).Item("recType") = "R"
                ElseIf InStr("__23__24__26__33__34__36__46__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then    ' Issues
                    dtHdr.Rows(0).Item("recType") = "I"
                Else        ' Opening Stock, Physical Stock-taking
                    dtHdr.Rows(0).Item("recType") = IIf(Val(strTrxTypeID) = 86, "P", IIf(Val(strTrxTypeID) = 81, "O", "F"))
                End If
            End If
            If InStr("__13__53__14__54", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ChallanRefID", Trim(Request("hdChallanID")), blnDirty)
            Else
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ChallanRefID", Trim(Request("hdRefIssueChallanID")), blnDirty)
            End If
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "RefIssueChallanNo", Trim(Request("hdRefIssueChallanNo")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "RefIssueChallanDt", Trim(Request("txtRefIssueChallanDt")), blnDirty, "D", intDtFormat)

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "InvoiceRefID", Trim(Request("hdRefInvoiceID")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "RefInvoiceNo", Trim(Request("hdRefInvoiceNo")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "RefInvoiceDt", Trim(Request("txtRefInvoiceDt")), blnDirty, "D", intDtFormat)

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ChallanRefNo", Trim(Request("txtChallanRefNo")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ChallanRefDt", Trim(Request("txtChallanRefDt")), blnDirty, "D", intDtFormat)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Remarks", Trim(Request("txtRemarks")), blnDirty)
            '----------------------------------------------------
            Return blnDirty
        End Function
#End Region

#Region " Save & Get Challan Item Details "
        Private Function SavaItemDetails() As Boolean
            Dim i As Integer
            Dim blnUpdateDirty, blnKeepRecord As Boolean

            For i = 0 To dtItem.Rows.Count - 1
                blnUpdateDirty = dtItem.Rows(i).Item("removeFlag") = 0 And dtItem.Rows(i).Item("recDirty") = 1 _
                    And dtItem.Rows(i).Item("NoOfRecords") < 2 And dtItem.Rows(i).Item("IsSize") < 1 _
                    And Trim(dtItem.Rows(i).Item("ItemID")) <> Trim(strItemIDUpdatedViaChildForm)

                blnKeepRecord = (Val(strTrxTypeID) = 86 And (dtItem.Rows(i).Item("PhysicalStockQty") + dtItem.Rows(i).Item("StockQty")) > 0) _
                    Or (Val(strTrxTypeID) <> 86 And dtItem.Rows(i).Item("Qty") > 0)

                If blnUpdateDirty Then
                    If blnKeepRecord Then   ' Update
                        strQry = " Update ChallanDtl set " & _
                            " Rate = " & Val(dtItem.Rows(i).Item("Rate")) & ", " & _
                            " ExpiryDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtItem.Rows(i).Item("ExpiryDt"), intDtFormat), intDtFormat) & ", " & _
                            " StockDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtItem.Rows(i).Item("StockDt"), intDtFormat), intDtFormat) & ", " & _
                            " " & _
                            " Qty = " & Val(dtItem.Rows(i).Item("Qty")) & ", " & _
                            " PhysicalQty = " & Val(dtItem.Rows(i).Item("PhysicalQty")) & ", " & _
                            " AcceptedQty = " & Val(dtItem.Rows(i).Item("AcceptedQty")) & ", " & _
                            " RejectedQty = " & Val(dtItem.Rows(i).Item("RejectedQty")) & ", " & _
                            " PhysicalStockQty = " & Val(dtItem.Rows(i).Item("PhysicalStockQty")) & ", " & _
                            " StockQty = " & Val(dtItem.Rows(i).Item("StockQty")) & ", " & _
                            " Remarks = '" & Replace(Trim(dtItem.Rows(i).Item("Remarks")), "'", "&#39;") & "', " & _
                            " recType = '" & IIf(InStr("__26__36__46__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0, "O", "I") & "', " & _
                            " recDirty=1, recEnable=1, recUser='" & Trim(CommonFxn.User.ID) & "', recDt=getdate() " & _
                            " Where pRowID = '" & Trim(dtItem.Rows(i).Item("ChallanDtlRowID")) & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    Else                    ' Delete
                        strQry = " Delete ChallanDtl " & _
                            " Where pRowID = '" & Trim(dtItem.Rows(i).Item("ChallanDtlRowID")) & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    End If
                End If
            Next
            Return True
        End Function
        Private Function GetItemDetails() As Boolean
            Dim strTemp, arrTemp(), arr() As String
            Dim i As Integer
            Dim dr() As DataRow
            Dim dblQty, dblPhysicalQty, dblAcceptedQty As Double

            strTemp = Trim(Request("hdSaveItem"))
            If Trim(strTemp) = "" Then Return False
            arrTemp = Split(strTemp, "|~!")

            For i = 0 To arrTemp.Length - 1
                arr = Split(arrTemp(i), "!~|")
                dr = dtItem.Select("ChallanDtlRowID = '" & Trim(arr(0)) & "' and ItemID = '" & Trim(arr(1)) & "'")

                dblQty = IIf(Val(strTrxTypeID) <> 86, Val(arr(8)), 0)
                dblPhysicalQty = Val(arr(9))
                If InStr("__26__81__86__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 _
                        Or Val(Request("chkAutoFillPhysicalQty")) > 0 Then dblPhysicalQty = dblQty

                dblAcceptedQty = Val(arr(10))
                If InStr("__12__26__31__36__46__81__86__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 _
                        Or Val(Request("chkAutoFillAcceptedQty")) > 0 Then dblAcceptedQty = dblPhysicalQty

                If dr.Length > 0 And Val(arr(3)) > 0 Then
                    dr(0).Item("Rate") = Val(arr(4))
                    dr(0).Item("ExpiryDt") = IIf(Trim(arr(5)) = "", DBNull.Value, CommonFxn.DateCheck.GetNearestDate(arr(5), intDtFormat))
                    dr(0).Item("StockDt") = IIf(Trim(arr(6)) = "", DBNull.Value, CommonFxn.DateCheck.GetNearestDate(arr(6), intDtFormat))

                    dr(0).Item("StockQty") = Val(arr(7))
                    dr(0).Item("Qty") = dblQty
                    dr(0).Item("PhysicalStockQty") = IIf(Val(strTrxTypeID) = 86, Val(arr(8)), 0)
                    dr(0).Item("PhysicalQty") = dblPhysicalQty
                    dr(0).Item("AcceptedQty") = dblAcceptedQty
                    dr(0).Item("RejectedQty") = System.Math.Max(0, dblPhysicalQty - dblAcceptedQty)

                    dr(0).Item("removeFlag") = 0
                    dr(0).Item("recDirty") = 1

                    'Ref ItemWise Challan Ref----By DK Toram Customization 28APR15
                    If InStr("__23__24__", "_" & Format(Val(strTrxTypeID), "00") & "_") Then
                        ChlIssueAgainstRec(Trim(arr(11)), Trim(arr(12)), Trim(arr(0)), dblQty)
                    End If
                    'Ref ItemWise Challan Ref----By DK Toram Customization 28APR15

                    GetItemDetails = True
                End If
            Next
        End Function
        Private Function SavaAutoFillQty() As Boolean

            If Val(Request("chkAutoFillPhysicalQty")) > 0 Then
                strQry = " Update ChallanDtl set PhysicalQty = Qty, " & _
                    " recDirty=1, recEnable=1, recUser='" & Trim(CommonFxn.User.ID) & "', recDt=getdate() " & _
                    " Where ChallanHdrID = '" & Trim(strChallanHdrID) & "' "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            End If

            If Val(Request("chkAutoFillAcceptedQty")) > 0 Then
                strQry = " Update ChallanDtl set AcceptedQty = PhysicalQty, RejectedQty=0, " & _
                    " recDirty=1, recEnable=1, recUser='" & Trim(CommonFxn.User.ID) & "', recDt=getdate() " & _
                    " Where ChallanHdrID = '" & Trim(strChallanHdrID) & "' "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            End If
            Return True
        End Function
#End Region

#Region " Save & Get ChallanIssueAgainstReceived"
        Private Function ChlIssueAgainstRec(ByVal sRefID As String, ByVal ChallanPODtl_R As String, ByVal challanDTLID_I As String, ByVal IssueQty As Decimal) As Boolean
            Dim dr(), Ndr As DataRow
            If ChallanPODtl_R = "" Then Return True
            dr = dt_ChlIssueAgainstRec.Select("pRowID = '" & sRefID & "' And pRowID<>'' ")
            If dr.Length < 1 Then
                Ndr = dt_ChlIssueAgainstRec.NewRow()
                Ndr("pRowID") = ""
                Ndr("ChallanDtlID_I") = challanDTLID_I
                Ndr("ChallanPODtlID_R") = ChallanPODtl_R
                Ndr("Qty") = IssueQty
                Ndr("recDirty") = 1
                Ndr("recEnable") = 1
                dt_ChlIssueAgainstRec.Rows.Add(Ndr)
            Else
                dr(0).Item("ChallanDtlID_I") = challanDTLID_I
                dr(0).Item("ChallanPODtlID_R") = ChallanPODtl_R
                dr(0).Item("Qty") = IssueQty
            End If
            'dt_ChlIssueAgainstRec
            Return True
        End Function

        Private Function Save_ChallanIssueAgainstReceived() As Boolean
            Dim i, recEnable As Integer
            Dim strQry, strChallanIssueAgainstReceived_pRowID As String
            Dim dsTemp As DataSet

            For i = 0 To dt_ChlIssueAgainstRec.Rows.Count - 1
                If dt_ChlIssueAgainstRec.Rows(i).Item("recDirty") < 1 Then Continue For
                strChallanIssueAgainstReceived_pRowID = Trim(dt_ChlIssueAgainstRec.Rows(i).Item("pRowID"))
                recEnable = Val(dt_ChlIssueAgainstRec.Rows(i).Item("recEnable"))
                If recEnable > 0 Then


                    If strChallanIssueAgainstReceived_pRowID = "" Then
                        strChallanIssueAgainstReceived_pRowID = CommonFxn.GenerateNewID("ChallanIssueAgainstReceived")
                        strQry = "Insert into ChallanIssueAgainstReceived (pRowID, LocID,ChallanDtlID_I, ChallanPODtlID_R, Qty,recDirty, " & _
                             " recEnable, recAddUser,recUser,recDt,recAddDt) " & _
                         " Values( '" & strChallanIssueAgainstReceived_pRowID & "', " & _
                         " '" & CommonFxn.ApplicationValues.Item("Location") & "'," & _
                         " '" & Trim(dt_ChlIssueAgainstRec.Rows(i).Item("ChallanDtlID_I")) & "', " & _
                         " '" & Trim(dt_ChlIssueAgainstRec.Rows(i).Item("ChallanPODtlID_R")) & "', " & _
                         " " & Val(dt_ChlIssueAgainstRec.Rows(i).Item("Qty")) & ", " & _
                         " 1,1,'" & CommonFxn.User.ID & "','" & CommonFxn.User.ID & "',getDate(),getDate()) "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not insert Challan issue references!")
                            Return False
                        End If
                    Else

                        strQry = "Update ChallanIssueAgainstReceived Set " & _
                         " ChallanDtlID_I = '" & Trim(dt_ChlIssueAgainstRec.Rows(i).Item("ChallanDtlID_I")) & "', " & _
                         " ChallanPODtlID_R = '" & Trim(dt_ChlIssueAgainstRec.Rows(i).Item("ChallanPODtlID_R")) & "', " & _
                         " Qty = " & Val(dt_ChlIssueAgainstRec.Rows(i).Item("Qty")) & ", " & _
                         " recEnable=1, recDirty=1,recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                         " Where pRowID = '" & strChallanIssueAgainstReceived_pRowID & "'"
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not update Challan issue references!")
                            Return False
                        End If
                    End If

                    ' ===== Update Rate in ChallanDtl ===========================

                    ' -- Get Rate in case of Supplier
                    strQry = "Select (Case When ISNULL(ch.Rate,0) > 0 Then ch.Rate Else ISNULL(dtl.ItemPrice,0) End) As Rate, VPOHdr.VPOTypeID " & _
                        " From ChallanDtl ch " & _
                        " Inner Join ChallanPODtl chp On chp.ChallanDtlID = ch.pRowID " & _
                        " Left Join VPOItemDtl dtl On dtl.pRowID = chp.VPOItemDtlID " & _
                        " Left Join VPOOutputMaterialDtl VOut On VOut.pRowID = chp.VPOInputItemDtlID " & _
                        " Inner Join VPOHdr On VPOHdr.pRowID = ISNULL(dtl.VPOHdrID,VOut.VPOHdrID) " & _
                        " Where chp.pRowID = '" & Trim(dt_ChlIssueAgainstRec.Rows(i).Item("ChallanPODtlID_R")) & "'"
                    dsTemp = CommonFxn.GetData(strQry)

                    ' -- Get Rate in case of Processor
                    If Trim(dsTemp.Tables(0).Rows(0).Item("VPOTypeID")) = "11" Then
                        strQry = "Select (t.IssueValue / t.IssuedQty) + t.ProcRate As Rate " & _
                            "   From (" & _
                            "	    Select dtl.pRowID, " & _
                            "		Isnull((Select Sum(Isnull(CPDTL.Qty,0)) " & _
                            "			from ChallanPODTL CPDTL " & _
                            "			Inner Join ChallanDTL CDTL on CDTL.pRowID=Isnull(CPDTL.ChallanDTLID,'')" & _
                            "			Inner Join ChallanHdr CHdr on CHdr.pRowID=Isnull(CDTL.ChallanHdrID,'')" & _
                            "			Inner Join VPORawMaterial TRW on TRW.pRowID=Isnull(CPDTL.VPOInputItemDTLID,'')" & _
                            "			Where  CHdr.TrxType='23'  And CHdr.Status='70' And TRW.VPOItemDtlID=dtl.pRowID" & _
                            "			),0) As IssuedQty," & _
                            "		Isnull((Select Sum(Isnull(CPDTL.Qty,0) * ISNULL(CDTL.Rate,0))" & _
                            "			from ChallanPODTL CPDTL" & _
                            "			Inner Join ChallanDTL CDTL on CDTL.pRowID=Isnull(CPDTL.ChallanDTLID,'')" & _
                            "			Inner Join ChallanHdr CHdr on CHdr.pRowID=Isnull(CDTL.ChallanHdrID,'')" & _
                            "			Inner Join VPORawMaterial TRW on TRW.pRowID=Isnull(CPDTL.VPOInputItemDTLID,'')" & _
                            "			Where  CHdr.TrxType='23'  And CHdr.Status='70' And TRW.VPOItemDtlID=dtl.pRowID" & _
                            "			),0) As IssueValue," & _
                            "		ISNULL((Select SUM(Distinct ISNULL( MProc.Rate,0))" & _
                            "			From  VPOItemProcess MProc" & _
                            "			Where MProc.VPOItemDtlID = dtl.pRowID" & _
                            "			),0) As ProcRate	" & _
                            "	    From VPOItemDtl dtl	" & _
                            "	    )t" & _
                            "   Inner Join VPOItemDtl dtl1 On dtl1.pRowID = t.pRowID" & _
                            "   Inner Join ChallanPODtl po On po.VPOItemDtlID = dtl1.pRowID" & _
                            "   Where po.pRowID = '" & Trim(dt_ChlIssueAgainstRec.Rows(i).Item("ChallanPODtlID_R")) & "' And t.IssuedQty > 0"
                        dsTemp = CommonFxn.GetData(strQry)

                    ElseIf Trim(dsTemp.Tables(0).Rows(0).Item("VPOTypeID")) = "31" Then
                        ' -- Get Rate in case of JobWorker
                        strQry = "Select (IssueValue / TotalQty) + ISNULL(Rate,0) As Rate " & _
                           "   From (" & _
                           "	    Select VOut.pRowID, Ref.Rate, " & _
                           "		Isnull((Select Sum(Isnull(CPDTL.Qty,0) * ISNULL(CDTL.Rate,0)) " & _
                           "			from ChallanPODTL CPDTL " & _
                           "			Inner Join ChallanDTL CDTL on CDTL.pRowID=Isnull(CPDTL.ChallanDTLID,'') " & _
                           "			Inner Join ChallanHdr CHdr on CHdr.pRowID=Isnull(CDTL.ChallanHdrID,'') " & _
                           "			Inner Join VPOInputMaterialDtl VIn On VIn.pRowID = ISNULL(CPDTL.VPOInputItemDtlID,'') " & _
                           "			Where  CHdr.TrxType='24' And CHdr.Status='70' And VIn.VPOMRPRefID=Ref.pRowID " & _
                           "			),0) As IssueValue, " & _
                           "        ISNULL((Select Sum(VOut1.Qty) " & _
                           "            From VPOOutputMaterialDtl VOut1 " & _
                           "            Inner Join VPOMRPRef ref1 On ref1.pRowID = VOut1.VPOMRPRefID " & _
                           "            Where ref1.prowID = Ref.pRowID),0) As TotalQty " & _
                           "	    From VPOOutputMaterialDtl VOut " & _
                           "        Inner Join VPOMRPRef Ref on Ref.pRowID=VOut.VPOMRPRefID " & _
                           "	    )t " & _
                           "   Inner Join VPOOutputMaterialDtl dtl1 On dtl1.pRowID = t.pRowID " & _
                           "   Inner Join ChallanPODtl po On po.VPOInputItemDtlID = dtl1.pRowID " & _
                           "   Where po.pRowID = '" & Trim(dt_ChlIssueAgainstRec.Rows(i).Item("ChallanPODtlID_R")) & "'"
                        dsTemp = CommonFxn.GetData(strQry)
                    End If

                    ' -- Update Rate in ChallanDtl table
                    If dsTemp.Tables(0).Rows.Count > 0 Then
                        strQry = "Update ChallanDtl Set Rate = " & Val(dsTemp.Tables(0).Rows(0).Item("Rate")) & ", " & _
                            " recDt = getDate(), " & _
                            " recUser = '" & CommonFxn.User.ID & "'" & _
                            " Where pRowID = '" & Trim(dt_ChlIssueAgainstRec.Rows(i).Item("ChallanDtlID_I")) & "'"
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not update Challan issue references!")
                            Return False
                        End If
                    End If
                    ' ======================================================


                Else

                    If strChallanIssueAgainstReceived_pRowID = "" Then Continue For


                    strQry = "Delete From ChallanIssueAgainstReceived " & _
                       " Where pRowID = '" & strChallanIssueAgainstReceived_pRowID & "'"
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorCode2Msg("Could not delete Challan issue references!")
                        Return False
                    End If

                End If

            Next
            Return True
        End Function
#End Region

#Region " Generate Challan Item Details - Receipt from Store (31); Dispatch to Customer(46) "
        Private Function SaveDispatchChallanItemDetails(ByVal strChlnHdrID As String, ByVal strInvID As String) As Boolean
            Dim j, k As Integer
            Dim strNewRowID As String
            Dim ds0 As DataSet
            Dim dtInvPO, dtSetDtl As DataTable

            '' -- Load Invoice PO Item Details ----------------------------------------
            strQry = " Select InvItem.pRowID As InvPOItemDtlID, ISNULL(InvoicePOSizeDtl.pRowID,'') As InvoicePOSizeDtlRowID, " & _
                " ISNULL(InvoicePOSizeDtl.ShippedQty,InvItem.ShippedQty) As InvoicedQty, " & _
                " ISNULL(POItemHdr.POID,'') as POID, ISNULL(POItemHdr.pRowID,'') As POItemHdrID, " & _
                " ISNULL(POItemHdr.ItemID,'') As ItemID, ISNULL(POItemHdr.ColorID,'') as ColorID, " & _
                " ISNULL(POItemHdr.SizeGroupID,'') as SizeGroupID, ISNULL(InvoicePOSizeDtl.SizeID,'') As SizeID, " & _
                " ISNULL(POItemHdr.UnitID,'') as UnitID " & _
                " From InvoicePODtl InvItem " & _
                " Inner Join InvoiceHdr On InvoiceHdr.pRowID = InvItem.InvHdrID " & _
                " Inner Join POItemHdr On POItemHdr.pRowID = InvItem.POItemHdrID " & _
                " Left Join InvoicePOSizeDtl On InvoicePOSizeDtl.InvPODtlID = InvItem.pRowID " & _
                " Where InvItem.InvHdrID = '" & Trim(strInvID) & "' "

            ds0 = CommonFxn.GetData(strQry)
            dtInvPO = ds0.Tables(0)
            ''-------------------------------------------------------------------------

            For j = 0 To dtInvPO.Rows.Count - 1

                ' -------- Load PO Item Details ----------------------------------------------
                strQry = " Select POItemDtl.pRowID, POItemDtl.QtySet as QtySet, POItemDtl.OrderQty, " & _
                    " ISNULL(POItemDtl.ItemID,'') As ItemID, ISNULL(POItemDtl.ColorID,'') As ColorID, ISNULL(ItemSizeID,'') As SizeID " & _
                    " From POItemDtl " & _
                    " Left join POItemDtlSizeDtl On POItemDtlSizeDtl.POItemHdrID = POItemDtl.POItemHdrID And POItemDtlSizeDtl.POItemDtlID = POItemDtl.pRowID " & _
                    "           And ISNULL(POItemDtlSizeDtl.SetSizeID,'') = '" & Trim(dtInvPO.Rows(j).Item("SizeID")) & "' " & _
                    " Where POItemDtl.POItemHdrID = '" & dtInvPO.Rows(j).Item("POItemHdrID") & "' "
                ds0 = CommonFxn.GetData(strQry)
                dtSetDtl = ds0.Tables(0)
                ' ----------------------------------------------------------------------------

                For k = 0 To dtSetDtl.Rows.Count - 1

                    ' -------- Insert Item Details -----------------------------------------------
                    strNewRowID = CommonFxn.GenerateNewID("ChallanDtl")
                    strQry = " Insert Into ChallanDtl( pRowID, LocID, ChallanHdrID, ItemID, UnitID, ColorID, SizeID, " & _
                        " Rate, ExpiryDt, StockDt, ChallanDtlID, " & _
                        " Qty, PhysicalQty, AcceptedQty, RejectedQty, PhysicalStockQty, StockQty, " & _
                        " Remarks, recType, recDirty, recEnable, recUser, recDt, recAddUser, recAddDt ) " & _
                        " values ( '" & Trim(strNewRowID) & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & Trim(strChlnHdrID) & "', '" & Trim(dtSetDtl.Rows(k).Item("ItemID")) & "', " & _
                        " " & IIf(Trim(dtInvPO.Rows(j).Item("UnitID")) = "", "null", "'" & Trim(dtInvPO.Rows(j).Item("UnitID")) & "'") & ", " & _
                        " " & IIf(Trim(dtSetDtl.Rows(k).Item("ColorID")) = "", "null", "'" & Trim(dtSetDtl.Rows(k).Item("ColorID")) & "'") & ", " & _
                        " " & IIf(Trim(dtSetDtl.Rows(k).Item("SizeID")) = "", "null", "'" & Trim(dtSetDtl.Rows(k).Item("SizeID")) & "'") & ", " & _
                        " 0, null, null, null, " & _
                        " " & _
                        " " & Val(dtSetDtl.Rows(k).Item("QtySet")) * Val(dtInvPO.Rows(j).Item("InvoicedQty")) & ", " & _
                        " " & Val(dtSetDtl.Rows(k).Item("QtySet")) * Val(dtInvPO.Rows(j).Item("InvoicedQty")) & ", " & _
                        " " & Val(dtSetDtl.Rows(k).Item("QtySet")) * Val(dtInvPO.Rows(j).Item("InvoicedQty")) & ", " & _
                        " 0, 0, 0, '', 'O', 1, 1, '" & Trim(CommonFxn.User.ID) & "', getdate(), '" & Trim(CommonFxn.User.ID) & "', getdate()) "
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    ' ----------------------------------------------------------------------------
                Next
            Next

            Return True
        End Function
        Private Function SaveReceiveFromStoreChallanItemDetails(ByVal strChlnHdrID As String, ByVal strIssueChlnID As String) As Boolean
            Dim j As Integer
            Dim strNewRowID As String
            Dim ds0 As DataSet
            Dim dtIssueChln As DataTable

            '' -- Load Invoice PO Item Details ----------------------------------------
            strQry = " Select cDtl.pRowID, cDtl.ItemID, ISNULL(cDtl.ColorID,'') As ColorID, ISNULL(cDtl.SizeID,'') As SizeID, " & _
                " ISNULL(cDtl.UnitID,'') As UnitID, cDtl.Qty, cDtl.ExpiryDt, cDtl.Remarks " & _
                " From ChallanDtl cDtl " & _
                " Where cDtl.ChallanHdrID = '" & Trim(strIssueChlnID) & "' "
            ds0 = CommonFxn.GetData(strQry)
            dtIssueChln = ds0.Tables(0)
            ''-------------------------------------------------------------------------

            For j = 0 To dtIssueChln.Rows.Count - 1

                ' -------- Insert Item Details -----------------------------------------------
                strNewRowID = CommonFxn.GenerateNewID("ChallanDtl")
                strQry = " Insert Into ChallanDtl( pRowID, LocID, ChallanHdrID, ItemID, UnitID, ColorID, SizeID, " & _
                    " Rate, StockDt, ExpiryDt, ChallanDtlID, " & _
                    " Qty, PhysicalQty, AcceptedQty, RejectedQty, PhysicalStockQty, StockQty, " & _
                    " Remarks, recType, recDirty, recEnable, recUser, recDt, recAddUser, recAddDt ) " & _
                    " values ( '" & Trim(strNewRowID) & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & Trim(strChlnHdrID) & "', '" & Trim(dtIssueChln.Rows(j).Item("ItemID")) & "', " & _
                    " " & IIf(Trim(dtIssueChln.Rows(j).Item("UnitID")) = "", "null", "'" & Trim(dtIssueChln.Rows(j).Item("UnitID")) & "'") & ", " & _
                    " " & IIf(Trim(dtIssueChln.Rows(j).Item("ColorID")) = "", "null", "'" & Trim(dtIssueChln.Rows(j).Item("ColorID")) & "'") & ", " & _
                    " " & IIf(Trim(dtIssueChln.Rows(j).Item("SizeID")) = "", "null", "'" & Trim(dtIssueChln.Rows(j).Item("SizeID")) & "'") & ", " & _
                    " " & _
                    " 0, null, " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtIssueChln.Rows(j).Item("ExpiryDt"), intDtFormat), intDtFormat) & ", " & _
                    " '" & Trim(dtIssueChln.Rows(j).Item("pRowID")) & "', " & _
                    " " & _
                    " " & Val(dtIssueChln.Rows(j).Item("Qty")) & ", " & _
                    " " & Val(dtIssueChln.Rows(j).Item("Qty")) & ", " & _
                    " " & Val(dtIssueChln.Rows(j).Item("Qty")) & ", " & _
                    " 0, 0, 0, '', 'I', 1, 1, '" & Trim(CommonFxn.User.ID) & "', getdate(), '" & Trim(CommonFxn.User.ID) & "', getdate()) "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                ' ----------------------------------------------------------------------------
            Next
            Return True
        End Function
#End Region

#End Region

#Region " Compute Opening Balance from the previous year "
        Protected Sub btnCalculateOpeningBalance_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnCalculateOpeningBalance.ServerClick

            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If

            ' -- Calculate Opening Balance --------------------------------------------
            If Not SaveOpeningStockFromPreviousYear(strChallanHdrID, dtHdr.Rows(0)) Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                ErrorCode2Msg("Could not Calculate Opening Balance from the previous year!")
                Exit Sub
            End If
            ' -------------------------------------------------------------------------
            CommonFxn.ExecuteQuery("Commit Tran")
            ErrorCode2Msg("")
            LoadData()
        End Sub
        Private Function SaveOpeningStockFromPreviousYear(ByVal strChlnHdrID As String, ByVal drHdr As DataRow) As Boolean
            Dim intItemLoop, intRLoop As Integer
            Dim dblIssuedQty, dblAdjust As Double
            Dim strOpQry, strNewRowID As String
            Dim dsOp As DataSet
            Dim dtItemKey As DataTable
            Dim colLFinYear As Collection

            ' == Load Stock Data ========================================================================================
            '' -- Get Previous Fiscal year --------------------------------------------
            colLFinYear = CommonFxn.GetFiscalYear(CommonFxn.DateCheck.DateToString(drHdr.Item("StockDt").AddYears(-1), intDtFormat), , intDtFormat)
            ''-------------------------------------------------------------------------

            '' -- Load Item Key dealt in previous year --------------------------------
            strOpQry = " Select DISTINCT cDtl.ItemID, ISNULL(cDtl.ColorID,'') As ColorID, cDtl.ExpiryDt, ISNULL(cDtl.SizeID,'') As SizeID " & _
                " From ChallanDtl cDtl " & _
                " Inner Join ChallanHdr cHdr on cHdr.pRowID = cDtl.ChallanHdrID " & _
                " Where ( (Convert( int, cHdr.TrxType) in (11, 12, 26, 31, 46, 81) And Convert( int, cHdr.Status) = 20) " & _
                "           Or (Convert( int, cHdr.TrxType) in (86) And Convert( int, cHdr.Status) = 65) ) " & _
                "   And cHdr.StoreID = '" & drHdr.Item("StoreID") & "' " & _
                "   And cHdr.CompanyID = '" & drHdr.Item("CompanyID") & "' " & _
                "   And cHdr.FinYearID = '" & colLFinYear.Item("FiscalYearID") & "' " & _
                " Order by ItemID, ColorID, ExpiryDt, SizeID "
            dsOp = CommonFxn.GetData(strOpQry)
            dtItemKey = dsOp.Tables(0)
            ''-------------------------------------------------------------------------
            ' ===========================================================================================================

            '' -- Delete Records ------------------------------------------------------
            strQry = " Delete ChallanDtl Where ChallanHdrID = '" & strChlnHdrID & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            ''-------------------------------------------------------------------------

            ' == Calculate Closing Stock ================================================================================
            For intItemLoop = 0 To dtItemKey.Rows.Count - 1

                '' -- Load Receipts of Last year ------------------------------------------
                strOpQry = " Select cDtl.Rate, ISNULL(cDtl.StockDt,cHdr.StockDt) As StockDt, " & _
                    " ISNULL(Sum(Case When Convert( int, cHdr.TrxType) = 11 Then cDtl.AcceptedQty " & _
                    "   When Convert( int, cHdr.TrxType) in (12, 31) Then cDtl.PhysicalQty " & _
                    "   When Convert( int, cHdr.TrxType) = 81 Then cDtl.Qty " & _
                    "   When Convert( int, cHdr.TrxType) = 86 And cDtl.recType = 'I' Then cDtl.Qty " & _
                    "   Else 0 End),0) As RQty " & _
                    " From ChallanDtl cDtl " & _
                    " Inner Join ChallanHdr cHdr on cHdr.pRowID = cDtl.ChallanHdrID " & _
                    " Where ( (Convert( int, cHdr.TrxType) in (11, 12, 26, 31, 46, 81) And Convert( int, cHdr.Status) = 20) " & _
                    "           Or (Convert( int, cHdr.TrxType) in (86) And Convert( int, cHdr.Status) = 65) ) " & _
                    "   And cDtl.recType = 'I' " & _
                    "   And cHdr.StoreID = '" & drHdr.Item("StoreID") & "' " & _
                    "   And cHdr.CompanyID = '" & drHdr.Item("CompanyID") & "' " & _
                    "   And cHdr.FinYearID = '" & colLFinYear.Item("FiscalYearID") & "' " & _
                    "   And cDtl.ItemID = '" & dtItemKey.Rows(intItemLoop).Item("ItemID") & "' " & _
                    "   And ISNULL(cDtl.ColorID,'') = '" & Trim(dtItemKey.Rows(intItemLoop).Item("ColorID")) & "' " & _
                    "   And ISNULL(cDtl.SizeID,'') = '" & Trim(dtItemKey.Rows(intItemLoop).Item("SizeID")) & "' "
                If IsDBNull(dtItemKey.Rows(intItemLoop).Item("ExpiryDt")) Then
                    strOpQry &= "   And cDtl.ExpiryDt is null "
                Else
                    strOpQry &= "   And cDtl.ExpiryDt = '" & Format(dtItemKey.Rows(intItemLoop).Item("ExpiryDt"), "dd-MMM-yyyy") & "' "
                End If
                strOpQry &= " Group by cDtl.Rate, ISNULL(cDtl.StockDt,cHdr.StockDt) " & _
                " Order by StockDt, Rate "
                ''-------------------------------------------------------------------------

                '' -- Load Total Issues during Last year ----------------------------------
                strOpQry &= "          " & Chr(253) & "            " & _
                    " Select ISNULL(Sum(Case When Convert( int, cHdr.TrxType) = 26 Then cDtl.Qty " & _
                    "   When Convert( int, cHdr.TrxType) = 46 Then cDtl.PhysicalQty " & _
                    "   When Convert( int, cHdr.TrxType) = 86 And cDtl.recType = 'O' Then cDtl.Qty " & _
                    "   Else 0 End),0) As IQty " & _
                    " From ChallanDtl cDtl " & _
                    " Inner Join ChallanHdr cHdr on cHdr.pRowID = cDtl.ChallanHdrID " & _
                    " Where ( (Convert( int, cHdr.TrxType) in (11, 12, 26, 31, 46, 81) And Convert( int, cHdr.Status) = 20) " & _
                    "           Or (Convert( int, cHdr.TrxType) in (86) And Convert( int, cHdr.Status) = 65) ) " & _
                    "   And cDtl.recType = 'O' " & _
                    "   And cHdr.StoreID = '" & drHdr.Item("StoreID") & "' " & _
                    "   And cHdr.CompanyID = '" & drHdr.Item("CompanyID") & "' " & _
                    "   And cHdr.FinYearID = '" & colLFinYear.Item("FiscalYearID") & "' " & _
                    "   And cDtl.ItemID = '" & dtItemKey.Rows(intItemLoop).Item("ItemID") & "' " & _
                    "   And ISNULL(cDtl.ColorID,'') = '" & dtItemKey.Rows(intItemLoop).Item("ColorID") & "' " & _
                    "   And ISNULL(cDtl.SizeID,'') = '" & dtItemKey.Rows(intItemLoop).Item("SizeID") & "' "
                If IsDBNull(dtItemKey.Rows(intItemLoop).Item("ExpiryDt")) Then
                    strOpQry &= "   And cDtl.ExpiryDt is null "
                Else
                    strOpQry &= "   And cDtl.ExpiryDt = '" & Format(dtItemKey.Rows(intItemLoop).Item("ExpiryDt"), "dd-MMM-yyyy") & "' "
                End If
                ''-------------------------------------------------------------------------
                dsOp = CommonFxn.GetData(strOpQry)

                '' -- Adjust Issues from Receipts -----------------------------------------
                dblIssuedQty = dsOp.Tables(1).Rows(0).Item("IQty")
                For intRLoop = 0 To dsOp.Tables(0).Rows.Count - 1
                    dblAdjust = System.Math.Min(dblIssuedQty, dsOp.Tables(0).Rows(intRLoop).Item("RQty"))
                    dblIssuedQty -= dblAdjust
                    dsOp.Tables(0).Rows(intRLoop).Item("RQty") -= dblAdjust
                    If System.Math.Round(dsOp.Tables(0).Rows(intRLoop).Item("RQty")) < 1 Then dsOp.Tables(0).Rows(intRLoop).Item("RQty") = 0
                    If System.Math.Round(dblIssuedQty) < 1 Then Exit For
                Next
                ''-------------------------------------------------------------------------

                '' -- Insert Records ------------------------------------------------------
                For intRLoop = 0 To dsOp.Tables(0).Rows.Count - 1
                    If System.Math.Round(dsOp.Tables(0).Rows(intRLoop).Item("RQty")) > 0 Then
                        strNewRowID = CommonFxn.GenerateNewID("ChallanDtl")
                        strOpQry = " Insert Into ChallanDtl( pRowID, LocID, ChallanHdrID, ItemID, ColorID, SizeID, " & _
                            " ExpiryDt, Rate, StockDt, ChallanDtlID, POItemDtlID, UnitID, " & _
                            " Qty, StockQty, PhysicalQty, AcceptedQty, RejectedQty, PhysicalStockQty, " & _
                            " Remarks, recType, recDirty, recEnable, recUser, recDt, recAddUser, recAddDt ) " & _
                            " values ( '" & Trim(strNewRowID) & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & Trim(strChlnHdrID) & "', '" & Trim(dtItemKey.Rows(intItemLoop).Item("ItemID")) & "', " & _
                            " " & IIf(Trim(dtItemKey.Rows(intItemLoop).Item("ColorID")) = "", "null", "'" & Trim(dtItemKey.Rows(intItemLoop).Item("ColorID")) & "'") & ", " & _
                            " " & IIf(Trim(dtItemKey.Rows(intItemLoop).Item("SizeID")) = "", "null", "'" & Trim(dtItemKey.Rows(intItemLoop).Item("SizeID")) & "'") & ", " & _
                            " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtItemKey.Rows(intItemLoop).Item("ExpiryDt"), intDtFormat), intDtFormat) & ", " & _
                            " " & _
                            " " & dsOp.Tables(0).Rows(intRLoop).Item("Rate") & ", " & _
                            " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dsOp.Tables(0).Rows(intRLoop).Item("StockDt"), intDtFormat), intDtFormat) & ", " & _
                            " null, null, null, " & _
                            " " & _
                            " " & Val(dsOp.Tables(0).Rows(intRLoop).Item("RQty")) & ", " & _
                            " " & Val(dsOp.Tables(0).Rows(intRLoop).Item("RQty")) & ", " & _
                            " 0, 0, 0, 0, '', 'I', 1, 1, '" & Trim(CommonFxn.User.ID) & "', getdate(), " & _
                            " '" & Trim(CommonFxn.User.ID) & "', getdate()) "
                        If CommonFxn.ExecuteQuery(strOpQry) < 0 Then Return False
                    End If
                Next
                ''-------------------------------------------------------------------------
            Next
            ' ===========================================================================================================

            Return True
        End Function
#End Region

#Region " Delete, Cancel, Approve, Rework "
        Private Sub btnSetStatus_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnDelete.ServerClick, btnCancel.ServerClick, btnApprove.ServerClick, btnRework.ServerClick
            Dim blnSuccess As Boolean

            If UCase(sender.id) = "BTNDELETE" Then
                blnSuccess = POFxn.RemoveStockTransaction(dtHdr.Rows(0).Item("StoreID"), strTrxTypeID, strChallanHdrID, dtHdr.Rows(0).Item("Status"))
            Else
                If UCase(sender.id) = "BTNREWORK" Then
                    If IsInInvoice() Then
                        ErrorCode2Msg("Could not " & Mid(UCase(sender.id), 4) & " the Stock Transaction " & Trim(dtHdr.Rows(0).Item("TrxTypeName")) & "!")
                        Exit Sub
                    End If
                End If
                blnSuccess = POFxn.SaveStockTransactionStatus(dtHdr.Rows(0).Item("StoreID"), strTrxTypeID, strChallanHdrID, dtHdr.Rows(0).Item("Status"), IIf(UCase(sender.id) = "BTNCANCEL", 50, IIf(UCase(sender.id) = "BTNAPPROVE", 70, IIf(UCase(sender.id) = "BTNCLOSE", 65, IIf(UCase(sender.id) = "BTNREADY", 20, 0)))), strMaterialType)
            End If

            If Not blnSuccess Then
                ErrorCode2Msg("Could not " & Mid(UCase(sender.id), 4) & " the Stock Transaction " & Trim(dtHdr.Rows(0).Item("TrxTypeName")) & "!")
                Exit Sub
            End If

            intSuccess = 1
            If InStr("__BTNDELETE__BTNCANCEL__", "_" & UCase(sender.id) & "_") > 0 Then
                intCloseMe = 1
            Else
                LoadData()
            End If
        End Sub
        Private Function IsInInvoice() As Boolean
            Dim dsTemp As DataSet
            If InStr("_11_13_14_", "_" & strTrxTypeID & "_") < 0 Then Return False
            strQry = "Select invPO.pRowID " & _
                " From VPOInvoicePOdtl invPO" & _
                " Inner Join VPOInvoiceHdr Inv On Inv.pRowID = invPO.InvoiceHdrID" & _
                " Inner Join ChallanPOdtl chPO On chPO." & IIf(strTrxTypeID = "14", "VPOInputItemDtlID", "VPOItemDtlID") & " = invPO." & IIf(strTrxTypeID = "14", "VPOItemProcessID", "VPOItemDtlID") & _
                " Inner Join ChallanDtl chDtl On chDtl.pRowID = chPO.ChallanDtlID" & _
                " Where chDtl.ChallanHdrID = '" & strChallanHdrID & "' And Inv.Status = 70 And Inv.OrderType = " & IIf(strTrxTypeID = "11", "01", IIf(strTrxTypeID = "13", "11", "31"))
            dsTemp = CommonFxn.GetData(strQry)
            If Not dsTemp Is Nothing AndAlso dsTemp.Tables(0).Rows.Count > 0 Then Return True
            Return False
        End Function

        Protected Sub btnDeleteItem_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnDeleteItem.ServerClick
            Dim i As Integer
            Dim strTemp, arrCheck() As String
            Dim blnError As Boolean

            strTemp = Request("hdBulkActionParameter")
            If Trim(strTemp) = "" Then Exit Sub
            arrCheck = Split(strTemp, "~")

            ' == Remove Items ===========================================================================================
            blnError = False
            For i = 0 To arrCheck.Length - 1
                If Not POFxn.RemoveStockTransactionDetail(strChallanHdrID, arrCheck(i), False) Then
                    If Not blnError Then blnError = True
                End If
            Next
            ' ===========================================================================================================
            ErrorCode2Msg(IIf(blnError, "Could not remove some of the item(s)", ""))
            LoadData()
        End Sub
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.StockTranxEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('STOCKTRANXENTRY', StockTranxEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append("//====== Page Load =======================================================" & vbNewLine & vbNewLine)
            sbScript.Append(" function pload() {" & vbNewLine)
            If intSuccess = 1 Then
                sbScript.Append("   SetParentAttributeByID('btnSearchGo', '', 'click', '');" & vbNewLine)
            End If
            If intCloseMe = 1 Then
                sbScript.Append("   CloseME();" & vbNewLine)
            End If
            sbScript.Append(" }" & vbNewLine)

            sbScript.Append("//========================================================================" & vbNewLine & vbNewLine)


            sbScript.Append("//====== Helps ===========================================================" & vbNewLine & vbNewLine)
            sbScript.Append(" function OpenStoreHelp() {" & vbNewLine)
            sbScript.Append("   var jSearchOn = " & Chr(34) & "pGenRowID <> '" & Chr(34) & " + GetValueByID('" & cboStores.ClientID & "', 'vcbo') + " & Chr(34) & "'" & Chr(34) & ";" & vbNewLine)
            sbScript.Append("   jsOpenHelp('1050','txtToStoreName','txtToStoreID','btnStoreHelpSelected',jSearchOn)" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)

            sbScript.Append(" function StoreSelected() {" & vbNewLine)
            sbScript.Append("   if (IsBlank(GetValueByID('txtToStoreName'))) return;" & vbNewLine)
            sbScript.Append("   var sVal;" & vbNewLine)
            sbScript.Append("   sVal = GetValueByID('txtToStoreID').split('~');" & vbNewLine)
            sbScript.Append("   SetValueByID('txtToStoreID','',sVal[0]);" & vbNewLine)
            sbScript.Append("   SetValueByID('hdFromStoreType','',sVal[1]);" & vbNewLine)
            sbScript.Append("   SetAttributeByID('hdRefIssueChallanNo', 'txt', 'readOnly', IsBlank(GetValueByID('txtToStoreName')));" & vbNewLine)
            sbScript.Append("   SetAttributeByID('imgRefIssueChallanHelp', 'img', 'display', (IsBlank(GetValueByID('txtToStoreName') ? 'none' : '')));" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)

            sbScript.Append(" function VendorSelected() {" & vbNewLine)
            sbScript.Append("   if (IsBlank(GetValueByID('txtVendorName'))) return;" & vbNewLine)
            sbScript.Append("   SetAttributeByID('hdRefInvoiceNo', 'txt', 'readOnly', IsBlank(GetValueByID('txtVendorName')));" & vbNewLine)
            sbScript.Append("   SetAttributeByID('imgRefInvoiceHelp', 'img', 'display', (IsBlank(GetValueByID('txtVendorName') ? 'none' : '')));" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)
            sbScript.Append("//========================================================================" & vbNewLine & vbNewLine)

            sbScript.Append("//====== Issue Challan Help =========Vinay Kumar Rai=====================================" & vbNewLine & vbNewLine)

            sbScript.Append(" function OpenIssuedChallanHelp() {" & vbNewLine)
            sbScript.Append("   var jSearchOn='', jCompanyID='', jIStore='', jRStore='';" & vbNewLine)
            sbScript.Append("   jCompanyID = GetValueByID('" & cboCompany.ClientID & "','vcbo');" & vbNewLine)
            sbScript.Append("   jRStore = GetValueByID('" & cboStores.ClientID & "','vcbo');" & vbNewLine)
            sbScript.Append("   jIStore = GetValueByID('txtToStoreID');" & vbNewLine)

            sbScript.Append("   if (IsBlank(jIStore)) {" & vbNewLine)
            sbScript.Append("       alert('Please select the issuing store first.');" & vbNewLine)
            sbScript.Append("       SetAttributeByID('txtToStoreName', 'txt', 'focus', '');" & vbNewLine)
            sbScript.Append("       return false;" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)

            sbScript.Append("   jSearchOn = " & Chr(34) & "StoreID = '" & Chr(34) & " + ( GetValueByID('hdFromStoreType') > 0? jRStore : jIStore)  + " & Chr(34) & "' And ToStoreID = '" & Chr(34) & " + ( GetValueByID('hdFromStoreType') > 0? jIStore : jRStore) + " & _
                            Chr(34) & "' And CompanyID = '" & Chr(34) & " + jCompanyID + " & Chr(34) & "'" & Chr(34) & ";" & vbNewLine)
            sbScript.Append("   jsOpenHelp('926','hdRefIssueChallanNo','hdRefIssueChallanID','btnRefIssueChallanNoHelpSelected',jSearchOn)" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)

            '=====================Added By Vinay Kumar Rai =====for supplier/Processor/Jobworker Challandetail===================

            sbScript.Append(" function LoadIssueChallanDetails(jCalledFrom) {" & vbNewLine)
            sbScript.Append("   var arr, jChlnString='', jChlnRef='', jCompany='', jIStore='', jRStore='';" & vbNewLine)
            sbScript.Append("   if(jCalledFrom > 0) jChlnRef = GetValueByID('hdRefIssueChallanNo');" & vbNewLine)
            sbScript.Append("   else jChlnRef = GetValueByID('hdRefIssueChallanID');" & vbNewLine)
            sbScript.Append("   jCompany = GetValueByID('" & cboCompany.ClientID & "','vcbo');" & vbNewLine)
            sbScript.Append("   jRStore = GetValueByID('" & cboStores.ClientID & "','vcbo');" & vbNewLine)
            sbScript.Append("   jIStore = GetValueByID('txtToStoreID');" & vbNewLine)
            sbScript.Append("   jChlnString = StockTranxEntry.GetIssue2StoreChallanDetails(jChlnRef, jCompany, jIStore, jRStore, jCalledFrom).value;" & vbNewLine)
            sbScript.Append("   if (!IsBlank(jChlnString)) {" & vbNewLine)
            sbScript.Append("       arr = jChlnString.split('|');" & vbNewLine)
            sbScript.Append("       SetValueByID('hdRefIssueChallanNo', '', arr[0]);" & vbNewLine)
            sbScript.Append("       if(arr.length > 1) SetValueByID('txtRefIssueChallanDt', '', arr[1]);" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   else SetValueByID('txtRefIssueChallanDt', '', '');" & vbNewLine)
            sbScript.Append("   if (jCalledFrom > 0 && IsBlank(jChlnString)) {" & vbNewLine)
            sbScript.Append("       alert('The specified " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~41~41")) & " does not exist" & _
                                        "\nOr is not issued from the selected store and/or company\n\nPlease select the issuing " & _
                                        Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~41~41")) & ".');" & vbNewLine)
            sbScript.Append("       SetAttributeByID('hdRefIssueChallanNo', '', 'focus', '');  " & vbNewLine)
            sbScript.Append("       return;" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   return true;" & vbNewLine)
            sbScript.Append(" }" & vbNewLine & vbNewLine)
            sbScript.Append("//========================================================================" & vbNewLine)

            sbScript.Append(" //====== Peocessor/Jobworker Issue Help ===========================================" & vbNewLine)
            sbScript.Append(" function OpenVendorIsuueChallanHelp() {" & vbNewLine)
            sbScript.Append("   var jSearchOn='', jCompanyID='', jVendorID='';" & vbNewLine)
            sbScript.Append("   jCompanyID = GetValueByID('" & cboCompany.ClientID & "','vcbo');" & vbNewLine)
            If Val(strTrxTypeID) = 53 Or Val(strTrxTypeID) = 13 Then sbScript.Append("   jVendorID = GetValueByID('txtProcessorID');" & vbNewLine)
            If Val(strTrxTypeID) = 54 Or Val(strTrxTypeID) = 14 Then sbScript.Append("   jVendorID = GetValueByID('txtJobworkerID');" & vbNewLine)
            sbScript.Append("   if (IsBlank(jVendorID)) {" & vbNewLine)
            If Val(strTrxTypeID) = 53 Or Val(strTrxTypeID) = 13 Then sbScript.Append("       alert('Please select the Processor first.');" & vbNewLine)
            If Val(strTrxTypeID) = 54 Or Val(strTrxTypeID) = 14 Then sbScript.Append("       alert('Please select the Jobworker first.');" & vbNewLine)
            sbScript.Append("       SetAttributeByID('txtVendorName', 'txt', 'focus', '');" & vbNewLine)
            sbScript.Append("       return false;" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   jSearchOn = " & Chr(34) & "VendorID = '" & Chr(34) & " + jVendorID + " & Chr(34) & _
                                "' And CompanyID = '" & Chr(34) & " + jCompanyID + " & Chr(34) & "'" & Chr(34) & ";" & vbNewLine)
            sbScript.Append("   jsOpenHelp('1003', 'txtChallanRefNo', 'hdChallanID','btnIssueChallanHelpSelected', jSearchOn)" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)
            sbScript.Append("//========================================================================" & vbNewLine)

            sbScript.Append(" function LoadVendorIssueChallanDetails(jCalledFrom) {" & vbNewLine)
            sbScript.Append("   var arr, jChlnString='', jChlnRef='', jCompany='', jVendor='', jVal1='', jVal2='';" & vbNewLine)
            sbScript.Append("   if(jCalledFrom > 0) jChlnRef = GetValueByID('txtChallanRefNo');" & vbNewLine)
            sbScript.Append("   else jChlnRef = GetValueByID('hdChallanID');" & vbNewLine)
            sbScript.Append("   jCompany = GetValueByID('" & cboCompany.ClientID & "','vcbo');" & vbNewLine)
            If Val(strTrxTypeID) = 53 Or Val(strTrxTypeID) = 13 Then sbScript.Append("   jVendor = GetValueByID('txtProcessorID');" & vbNewLine)
            If Val(strTrxTypeID) = 54 Or Val(strTrxTypeID) = 14 Then sbScript.Append("   jVendor = GetValueByID('txtJobworkerID');" & vbNewLine)
            sbScript.Append("   jChlnString = StockTranxEntry.GetIssueChallanDetails(jChlnRef, jCompany, jVendor, jCalledFrom).value;" & vbNewLine)
            sbScript.Append("   if(!IsBlank(jChlnString)) {" & vbNewLine)
            sbScript.Append("       arr = jChlnString.split('|');" & vbNewLine)
            sbScript.Append("       SetValueByID('hdChallanID','',arr[0]);" & vbNewLine)
            sbScript.Append("       SetValueByID('txtChallanRefNo','',arr[1]);" & vbNewLine)
            sbScript.Append("   SetValueByID('txtChallanRefDt','',arr[2]);" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   if (jCalledFrom > 0 && IsBlank(jChlnString)) {" & vbNewLine)
            sbScript.Append("       alert('The specified Challan  number does not exist\nPlease select the Challan number.');" & vbNewLine)
            sbScript.Append("       SetAttributeByID('txtChallanRefNo', '', 'focus', '');" & vbNewLine)
            sbScript.Append("       return;" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   return true;" & vbNewLine)
            sbScript.Append(" }" & vbNewLine & vbNewLine)
            sbScript.Append("//========================================================================" & vbNewLine)


            sbScript.Append(" //====== Dispatch Invoice Help ===========================================" & vbNewLine)
            sbScript.Append(" function OpenDispatchInvoiceHelp() {" & vbNewLine)
            sbScript.Append("   var jSearchOn='', jCompanyID='', jCustomerID='';" & vbNewLine)
            sbScript.Append("   jCompanyID = GetValueByID('" & cboCompany.ClientID & "','vcbo');" & vbNewLine)
            sbScript.Append("   jCustomerID = GetValueByID('txtVendorID');" & vbNewLine)
            sbScript.Append("   if (IsBlank(jCustomerID)) {" & vbNewLine)
            sbScript.Append("       alert('Please select the customer first.');" & vbNewLine)
            sbScript.Append("       SetAttributeByID('txtVendorName', 'txt', 'focus', '');" & vbNewLine)
            sbScript.Append("       return false;" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   jSearchOn = " & Chr(34) & "iHdrRef.CustomerID = '" & Chr(34) & " + jCustomerID + " & Chr(34) & _
                                "' And iHdrRef.CompanyID = '" & Chr(34) & " + jCompanyID + " & Chr(34) & "'" & Chr(34) & ";" & vbNewLine)
            sbScript.Append("   jsOpenHelp('946', 'hdRefInvoiceNo', 'hdRefInvoiceID','btnDispatchInvoiceHelpSelected', jSearchOn)" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)

            sbScript.Append(" function LoadDispatchInvoiceDetails(jCalledFrom) {" & vbNewLine)
            sbScript.Append("   var arr, jChlnString='', jChlnRef='', jCompany='', jCustomer='', jVal1='', jVal2='';" & vbNewLine)
            sbScript.Append("   if(jCalledFrom > 0) jChlnRef = GetValueByID('hdRefInvoiceNo');" & vbNewLine)
            sbScript.Append("   else jChlnRef = GetValueByID('hdRefInvoiceID');" & vbNewLine)
            sbScript.Append("   jCompany = GetValueByID('" & cboCompany.ClientID & "','vcbo');" & vbNewLine)
            sbScript.Append("   jCustomer = GetValueByID('txtVendorID');" & vbNewLine)
            sbScript.Append("   jChlnString = StockTranxEntry.GetDispatchInvoiceDetails(jChlnRef, jCompany, jCustomer, jCalledFrom).value;" & vbNewLine)
            sbScript.Append("   if(!IsBlank(jChlnString)) {" & vbNewLine)
            sbScript.Append("       arr = jChlnString.split('|');" & vbNewLine)
            sbScript.Append("       SetValueByID('hdRefInvoiceID','',arr[0]);" & vbNewLine)
            sbScript.Append("       SetValueByID('hdRefInvoiceNo','',arr[1]);" & vbNewLine)
            sbScript.Append("       if(arr.length > 4 && !IsBlank(arr[4])) {" & vbNewLine)
            sbScript.Append("           jVal1='&nbsp;Sailed-out&nbsp;';" & vbNewLine)
            sbScript.Append("           jVal2=arr[4];" & vbNewLine)
            sbScript.Append("       }" & vbNewLine)
            sbScript.Append("       else if(arr.length > 3 && !IsBlank(arr[3])) {" & vbNewLine)
            sbScript.Append("           jVal1='&nbsp;ETD&nbsp;';" & vbNewLine)
            sbScript.Append("           jVal2=arr[3];" & vbNewLine)
            sbScript.Append("       }" & vbNewLine)
            sbScript.Append("       else if(arr.length > 2 && !IsBlank(arr[2])) {" & vbNewLine)
            sbScript.Append("           jVal1='&nbsp;Dated&nbsp;';" & vbNewLine)
            sbScript.Append("           jVal2=arr[2];" & vbNewLine)
            sbScript.Append("       }" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   SetValueByID('tdRefInvoiceDt','html',jVal1 + '&nbsp;');" & vbNewLine)
            sbScript.Append("   SetValueByID('txtRefInvoiceDt','',jVal2);" & vbNewLine)
            sbScript.Append("   if (jCalledFrom > 0 && IsBlank(jChlnString)) {" & vbNewLine)
            sbScript.Append("       alert('The specified shipping invoice number does not exist\nOr it has not being raised to the selected customer and/or company\n\nPlease select the shipping invoice number.');" & vbNewLine)
            sbScript.Append("       SetAttributeByID('hdRefInvoiceNo', '', 'focus', '');" & vbNewLine)
            sbScript.Append("       return;" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   return true;" & vbNewLine)
            sbScript.Append(" }" & vbNewLine & vbNewLine)
            sbScript.Append("//========================================================================" & vbNewLine)

            sbScript.Append("//====== Header level Functions ==========================================" & vbNewLine & vbNewLine)
            sbScript.Append(" function FinYearChange(jFinYrID) {" & vbNewLine)
            sbScript.Append("   var jDt = StockTranxEntry.GetFinYearOpeningDate(jFinYrID).value;" & vbNewLine)
            sbScript.Append("   if (!IsBlank(jDt)) SetValueByID('txtStockDt', '', jDt);" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)
            sbScript.Append("//========================================================================" & vbNewLine & vbNewLine)

            sbScript.Append("//====== Save Details ====================================================" & vbNewLine & vbNewLine)

            sbScript.Append("function CallSubmit()  { " & vbNewLine)
            ' '' '' '' ''<%
            '' ----- Check if Challan No. is feedable & blank ---------------------------------------
            If CommonFxn.CodeGenerationLogic.IsFeedable("41") And Val(strTrxTypeID) <> 81 Then
                sbScript.Append("   if(IsBlank(GetValueByID('txtChallanNo'))) {" & vbNewLine)
                sbScript.Append("       alert('Please specify the " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~41~41")) & "');" & vbNewLine)
                sbScript.Append("       SetAttributeByID('txtChallanNo', 'txt', 'focus', '');" & vbNewLine)
                sbScript.Append("       return false;" & vbNewLine)
                sbScript.Append("   }" & vbNewLine)
            End If
            '' --------------------------------------------------------------------------------------

            '' ----- Check if Tranx Date is blank ---------------------------------------------------
            sbScript.Append("   if(IsBlank(GetValueByID('txtTrxDt'))) {" & vbNewLine)
            sbScript.Append("       alert('Please specify the Date when the stock should be effected.');" & vbNewLine)
            sbScript.Append("       SetAttributeByID('txtTrxDt', 'txt', 'focus', '');" & vbNewLine)
            sbScript.Append("       return false;" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            '' --------------------------------------------------------------------------------------

            '' ----- Check if Stock Date is blank ---------------------------------------------------
            sbScript.Append("   if(IsBlank(GetValueByID('txtStockDt'))) {" & vbNewLine)
            sbScript.Append("       alert('Please specify the Date when the stock should be effected.');" & vbNewLine)
            sbScript.Append("       SetAttributeByID('txtStockDt', 'txt', 'focus', '');" & vbNewLine)
            sbScript.Append("       return false;" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            '' --------------------------------------------------------------------------------------

            '' ----- Check if Stock Date is later than the Transaction Date -------------------------
            sbScript.Append("   if(compareDate(GetValueByID('txtStockDt'), GetValueByID('txtTrxDt'), " & intDtFormat & ") > 0) {" & vbNewLine)
            sbScript.Append("       alert('Stock date cannot be earlier than the date of transaction.');" & vbNewLine)
            sbScript.Append("       SetAttributeByID('txtTrxDt', 'txt', 'focus', '');" & vbNewLine)
            sbScript.Append("       return false;" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            '' --------------------------------------------------------------------------------------

            '' ----- Check Vendor -------------------------------------------------------------------
            If intMode > 0 And Trim(strChallanHdrID) = "" Then
                If InStr("__11__36__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 And Val(strMaterialType) = 1 Then
                    sbScript.Append("   if(IsBlank(GetValueByID('txtVendorID'))) {" & vbNewLine)
                    sbScript.Append("       alert('Please specify the vendor.');" & vbNewLine)
                    sbScript.Append("       SetAttributeByID('txtVendorName', 'txt', 'focus', '');" & vbNewLine)
                    sbScript.Append("       return false;" & vbNewLine)
                    sbScript.Append("   }" & vbNewLine)
                ElseIf InStr("__11__36__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 And Val(strMaterialType) = 0 Then
                    sbScript.Append("   if(IsBlank(GetValueByID('txtSupplierID'))) {" & vbNewLine)
                    sbScript.Append("       alert('Please specify the vendor.');" & vbNewLine)
                    sbScript.Append("       SetAttributeByID('txtSupplierName', 'txt', 'focus', '');" & vbNewLine)
                    sbScript.Append("       return false;" & vbNewLine)
                    sbScript.Append("   }" & vbNewLine)
                ElseIf InStr("__26__31__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then
                    sbScript.Append("   if(IsBlank(GetValueByID('txtToStoreID'))) {" & vbNewLine)
                    sbScript.Append("       alert('Please specify the other store.');" & vbNewLine)
                    sbScript.Append("       SetAttributeByID('txtToStoreName', 'txt', 'focus', '');" & vbNewLine)
                    sbScript.Append("       return false;" & vbNewLine)
                    sbScript.Append("   }" & vbNewLine)
                Else
                End If
                If Val(strTrxTypeID) = 31 Then
                    sbScript.Append("   if(IsBlank(GetValueByID('hdRefIssueChallanID'))) {" & vbNewLine)
                    sbScript.Append("       alert('Please specify the issue " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~41~41")) & "');" & vbNewLine)
                    sbScript.Append("       SetAttributeByID('hdRefIssueChallanNo', 'txt', 'focus', '');" & vbNewLine)
                    sbScript.Append("       return false;" & vbNewLine)
                    sbScript.Append("   }" & vbNewLine)
                End If
            End If
            '' --------------------------------------------------------------------------------------
            If InStr("__11__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then
                sbScript.Append("   if(!IsBlank(GetValueByID('txtChallanRefNo')) && IsBlank(GetValueByID('txtChallanRefDt'))) {" & vbNewLine)
                sbScript.Append("       alert('Please specify the vendor challan reference date.');" & vbNewLine)
                sbScript.Append("       SetAttributeByID('txtChallanRefDt', 'txt', 'focus', '');" & vbNewLine)
                sbScript.Append("       return false;" & vbNewLine)
                sbScript.Append("   }" & vbNewLine)
            End If
            If InStr("__26__31__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then
                sbScript.Append("   if(GetValueByID('txtToStoreID') == GetValueByID('" & cboStores.ClientID & "','vcbo')) {" & vbNewLine)
                sbScript.Append("       alert('Please specify the other store.');" & vbNewLine)
                sbScript.Append("       SetAttributeByID('txtToStoreName', 'txt', 'focus', '');" & vbNewLine)
                sbScript.Append("       return false;" & vbNewLine)
                sbScript.Append("   }" & vbNewLine)
            End If
            ' '' '' '' ''%>
            sbScript.Append("   if(!SaveItemDetails()) return false;" & vbNewLine)
            sbScript.Append("   return true;" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)

            sbScript.Append(" function SaveItemDetails() {" & vbNewLine)
            sbScript.Append("   var i, rowcount=1, jItemDtlStr='', jRowSep='|~!', jFldSep='!~|', jQty, jQty0, jQty1, jQty2, jQty3;" & vbNewLine)
            sbScript.Append("   rowcount = getInteger(GetValueByID('hdCheckBoxCount'));" & vbNewLine)
            sbScript.Append("   if (rowcount == 0) return true;" & vbNewLine)
            sbScript.Append("   for(i = 0; i < rowcount; i++) {" & vbNewLine)
            sbScript.Append("       if( getNumeric(GetValueByID('hdItemViewMode_'+ i)) < 1) continue;" & vbNewLine)
            sbScript.Append("       // ------ Validate Data ---------------------------------" & vbNewLine)
            sbScript.Append("       jQty = getNumeric(GetValueByID('txtItemQty_' + i));" & vbNewLine)
            sbScript.Append("       jQty1 = getNumeric(GetValueByID('txtItemPhysicalQty_' + i));" & vbNewLine)
            sbScript.Append("       jQty2 = getNumeric(GetValueByID('txtItemAcceptedQty_' + i));" & vbNewLine)
            sbScript.Append("       if(jQty2 > jQty1) {" & vbNewLine)
            sbScript.Append("           alert('Accepted quantity is more than the physical quantity.\n\nCannot proceed with Saving.');" & vbNewLine)
            sbScript.Append("           SetAttributeByID('txtItemAcceptedQty', 'txt', 'focus', '');" & vbNewLine)
            sbScript.Append("           return false;" & vbNewLine)
            sbScript.Append("       }" & vbNewLine)
            sbScript.Append("       // ------------------------------------------------------" & vbNewLine)


            If InStr("__23__24__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then
                sbScript.Append("     var IssueSelectedQty=getNumeric(GetValueByID('txtRemQty_'+ i)); " & vbNewLine)
                sbScript.Append("     var hdChallanNo=GetValueByID('hdChallanNo_'+ i); " & vbNewLine)
                sbScript.Append("     if(! IsBlank(hdChallanNo)) " & vbNewLine)
                sbScript.Append("     { " & vbNewLine)
                sbScript.Append(" if(jQty>IssueSelectedQty){ alert('Material Issue qty cound not greater than selected issue stock!'); return false; }     " & vbNewLine)

                sbScript.Append("     } " & vbNewLine)
            End If

            sbScript.Append("       // ------ Build Row String ------------------------------" & vbNewLine)
            sbScript.Append("       jItemDtlStr += ( IsBlank(jItemDtlStr) ? '' : jRowSep ) " & vbNewLine)
            sbScript.Append("           + GetValueByID('hdItemChallanDtlID_' + i)" & vbNewLine)
            sbScript.Append("           + jFldSep + GetValueByID('hdItemItemID_' + i)" & vbNewLine)
            sbScript.Append("           + jFldSep + GetValueByID('hdItemColorID_' + i)" & vbNewLine)
            sbScript.Append("           + jFldSep + GetValueByID('hdItemViewMode_' + i)" & vbNewLine)
            sbScript.Append("           + jFldSep + GetValueByID('txtItemRate_' + i)" & vbNewLine)
            sbScript.Append("           + jFldSep + GetValueByID('txtItemExpiryDt_' + i)" & vbNewLine)
            sbScript.Append("           + jFldSep + GetValueByID('txtItemStockDt_' + i)" & vbNewLine)
            sbScript.Append("           + jFldSep + GetValueByID('txtItemStockInHand_' + i)" & vbNewLine)
            sbScript.Append("           + jFldSep + jQty" & vbNewLine)
            sbScript.Append("           + jFldSep + jQty1" & vbNewLine)
            sbScript.Append("           + jFldSep + jQty2" & vbNewLine)
            sbScript.Append("           + jFldSep + GetValueByID('hdChallanRowID_' + i)" & vbNewLine)
            sbScript.Append("           + jFldSep + GetValueByID('hdChallanNo_' + i);" & vbNewLine)
            sbScript.Append("       // ------------------------------------------------------" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   SetValueByID('hdSaveItem','hidden',jItemDtlStr);" & vbNewLine)
            sbScript.Append("   return true;" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)

            sbScript.Append("function BulkAction(iAction, sAction, sObj) {" & vbNewLine)
            sbScript.Append("   var oObj, iLen, str = '';" & vbNewLine)
            sbScript.Append("   iLen = getInteger(GetValueByID('hdCheckBoxCount'));" & vbNewLine)

            sbScript.Append("   " & vbNewLine)
            sbScript.Append("   for( i = 0; i < iLen; i++) {" & vbNewLine)
            sbScript.Append("       oObj = GetObjectByID('chkRemove_' + i);" & vbNewLine)
            sbScript.Append("       if(oObj == null || !oObj.checked) continue;" & vbNewLine)
            sbScript.Append("       " & vbNewLine)
            sbScript.Append("       str += (IsBlank(str) ? '' : '~') + oObj.value;" & vbNewLine)
            sbScript.Append("   } // for " & vbNewLine)
            sbScript.Append("   " & vbNewLine)

            sbScript.Append("   if(IsBlank(str)) { " & vbNewLine)
            sbScript.Append("       alert('Please select at least ONE Item from the Challan.'); return; }" & vbNewLine)

            sbScript.Append("   if(!confirm('Are you sure to ' + sAction + ' the selected Item from the Challan?')) return;" & vbNewLine)

            sbScript.Append("   SetValueByID('hdBulkActionType', '', iAction);" & vbNewLine)
            sbScript.Append("   SetValueByID('hdBulkActionParameter', '', str);" & vbNewLine)
            sbScript.Append("   SetAttributeByID(sObj, '', 'click', '');" & vbNewLine)
            sbScript.Append("   return;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            sbScript.Append(" function CalculateOpeningBalance() {" & vbNewLine)
            sbScript.Append("   if(!confirm('This shall compute the closing stock of the previous fiscal year\n\nAre you sure to continue?') ) return;" & vbNewLine)
            sbScript.Append("   SetAttributeByID('" & btnCalculateOpeningBalance.ClientID & "', 'btn', 'click', '');" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            sbScript.Append("//========================================================================" & vbNewLine & vbNewLine)

            sbScript.Append("//====== Item Details ====================================================" & vbNewLine & vbNewLine)

            sbScript.Append(" function AutoFillField(chkVal, sFillFld, sFillFrom, execFx) {" & vbNewLine)
            sbScript.Append("   var iLen, objFillFld, objFillFrom;" & vbNewLine)
            sbScript.Append("   iLen = getInteger(GetValueByID('hdCheckBoxCount'));" & vbNewLine)
            sbScript.Append("   for(i = 0; i < iLen; i++) {" & vbNewLine)
            sbScript.Append("       if(getNumeric(GetValueByID('hdItemViewMode_' + i)) > 0) {" & vbNewLine)
            sbScript.Append("           objFillFld = GetObjectByID(sFillFld + '_' + i);" & vbNewLine)
            sbScript.Append("           objFillFrom = GetObjectByID(sFillFrom + '_' + i);" & vbNewLine)
            sbScript.Append("           if(objFillFld != null || objFillFrom != null) {" & vbNewLine)
            sbScript.Append("               if(chkVal) objFillFld.value = objFillFrom.value;" & vbNewLine)
            sbScript.Append("               objFillFld.readOnly = chkVal;" & vbNewLine)
            sbScript.Append("               objFillFld.style.borderwidth = (chkVal ? '0' : '1');" & vbNewLine)
            sbScript.Append("               if(chkVal) objFillFld.style.borderColor =  '';" & vbNewLine)
            sbScript.Append("           }" & vbNewLine)
            sbScript.Append("           if(execFx == 1) CalcQty(i);" & vbNewLine)
            sbScript.Append("               else if(execFx == 2) CalcPhysicalQty(i);" & vbNewLine)
            sbScript.Append("                   else if(execFx == 3) CalcAcceptedQty(i);" & vbNewLine)
            sbScript.Append("       }" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)

            sbScript.Append(" function CalcQty(jIdx) {" & vbNewLine)
            sbScript.Append("   if(GetObjectByID('txtItemQty_' + jIdx) == null) return;" & vbNewLine)
            sbScript.Append("   var jAutoFillPhysical = GetValueByID('chkAutoFillPhysicalQty','chk');" & vbNewLine)
            sbScript.Append("   SetValueByID('txtItemQty_' + jIdx , 'txt', getNumeric(GetValueByID('txtItemQty_' + jIdx)));" & vbNewLine)
            sbScript.Append("   if (jAutoFillPhysical) {" & vbNewLine)
            sbScript.Append("       SetValueByID('txtItemPhysicalQty_' + jIdx , 'txt', getNumeric(GetValueByID('txtItemQty_' + jIdx)));" & vbNewLine)
            sbScript.Append("       CalcPhysicalQty(jIdx);" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)

            sbScript.Append(" function CalcPhysicalQty(jIdx) {" & vbNewLine)
            sbScript.Append("   if(GetObjectByID('txtItemPhysicalQty_' + jIdx) == null) return;" & vbNewLine)
            sbScript.Append("   var jAutoFillAccepted = GetValueByID('chkAutoFillAcceptedQty','chk');" & vbNewLine)
            sbScript.Append("   SetValueByID('txtItemPhysicalQty_' + jIdx , 'txt', getNumeric(GetValueByID('txtItemPhysicalQty_' + jIdx)));" & vbNewLine)
            sbScript.Append("   if(jAutoFillAccepted) {" & vbNewLine)
            sbScript.Append("       SetValueByID('txtItemAcceptedQty_' + jIdx , 'txt', getNumeric(GetValueByID('txtItemPhysicalQty_' + jIdx)));" & vbNewLine)
            sbScript.Append("       CalcAcceptedQty(jIdx);" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)

            sbScript.Append(" function CalcAcceptedQty(jIdx)  {" & vbNewLine)
            sbScript.Append("   if(GetObjectByID('txtItemAcceptedQty_' + jIdx) == null) return;" & vbNewLine)
            sbScript.Append("   SetValueByID('txtItemAcceptedQty_' + jIdx , 'txt', getNumeric(GetValueByID('txtItemAcceptedQty_' + jIdx)));" & vbNewLine)
            sbScript.Append("   SetAttributeByID('txtItemAcceptedQty_' + jIdx, 'txt', 'borderColor', ((getNumeric(GetValueByID('txtItemAcceptedQty_' + jIdx)) > getNumeric(GetValueByID('txtItemPhysicalQty_' + jIdx))) ? 'red' : ''))" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)

            sbScript.Append(" function OpenStockItemTransaction(jTrxHdrID, jTrxDtlID, jIdx) {" & vbNewLine)
            sbScript.Append("   var jAutoFillPhysical = 0, jAutoFillAccepted = 0;" & vbNewLine)
            sbScript.Append("   jAutoFillPhysical = GetValueByID('chkAutoFillPhysicalQty', 'nchk');" & vbNewLine)
            sbScript.Append("   jAutoFillAccepted = GetValueByID('chkAutoFillAcceptedQty', 'nchk');" & vbNewLine)
            sbScript.Append("   window.open(jRootPath + '/Inventory/StockTranxItemEntry.aspx?OptionID=" & strOptionID & "&ChallanHdrID=' + jTrxHdrID + '" & _
                                "&ChallanDtlID=' + jTrxDtlID + '&ChallanDtlIndex=' + jIdx + '&AutoPhysicalQty=' + jAutoFillPhysical + '&AutoAcceptedQty=' + jAutoFillAccepted);" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)

            sbScript.Append(" function OpenStockItemPORef(jTrxHdrID, jTrxDtlID, jIdx) {" & vbNewLine)
            sbScript.Append("   var jAutoFillPhysical = 0, jAutoFillAccepted = 0;" & vbNewLine)
            sbScript.Append("   jAutoFillPhysical = GetValueByID('chkAutoFillPhysicalQty', 'nchk');" & vbNewLine)
            sbScript.Append("   jAutoFillAccepted = GetValueByID('chkAutoFillAcceptedQty', 'nchk');" & vbNewLine)
            sbScript.Append("  window.open(jRootPath + '/Inventory/StockTranxItemPOEntry.aspx?OptionID=" & strOptionID & "&TrxTypeID=" & strTrxTypeID & "&MaterialType=" & strMaterialType & "&ChallanHdrID=' + jTrxHdrID + '" & _
                               "&ChallanDtlID=' + jTrxDtlID + '&ChallanDtlIndex=' + jIdx + '&AutoPhysicalQty=' + jAutoFillPhysical + '&AutoAcceptedQty=' + jAutoFillAccepted);" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)

            sbScript.Append("//========================================================================" & vbNewLine & vbNewLine)

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            ' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            ' ----------------------------------------------------------------------
            'hdItemItemID_0
            sbScript.Append("function IssueStockList(iRowCount) " & vbNewLine)
            sbScript.Append(" {" & vbNewLine)
            sbScript.Append(" var STOREID='',COMPANYID=''; " & vbNewLine)

            sbScript.Append("  var RMatID = GetValueByID('hdItemItemID_' + iRowCount); " & vbNewLine)

            sbScript.Append("  STOREID = '" & strStoreID & "'; " & vbNewLine)
            sbScript.Append("  COMPANYID = '" & strCompanyID & "'; " & vbNewLine)

            sbScript.Append("  var TXTCHID = ('txtChallanNo_' + iRowCount); " & vbNewLine)
            sbScript.Append("  var HDCHID = ('hdChallanNo_' + iRowCount); " & vbNewLine)
            sbScript.Append("  var TXTREMQTY = ('txtRemQty_' + iRowCount); " & vbNewLine)
            sbScript.Append("  var ColorID = GetValueByID('hdItemColorID_' + iRowCount); " & vbNewLine)
            sbScript.Append("  var IsSIze = getNumeric(GetValueByID('hdItemIsSize_' + iRowCount)); " & vbNewLine)
            sbScript.Append("  var SIZEID = GetValueByID('hdItemSizeID_' + iRowCount); " & vbNewLine)
            sbScript.Append(" if(IsSIze<1){  SIZEID=''; } " & vbNewLine)
            sbScript.Append(" window.open(jRootPath + '/Inventory/Vendor PO/PreviousStock.aspx?HelpType=STK&OptionID=302044000&RMATID=' + RMatID + '&COLORID=' + ColorID + '&TXTID=' + TXTCHID + '&HDID=' + HDCHID + '&TXTCHRMQTY=' + TXTREMQTY +'&STOREID=' + STOREID + '&COMPANYID=' + COMPANYID + '&SIZEID=' + SIZEID + '','_blank','toolbar=no, status=yes, scrollbars, width=700, height=450'); " & vbNewLine)
            sbScript.Append(" " & vbNewLine)
            sbScript.Append(" }" & vbNewLine)

            sbScript.Append("function IssueStockListValidation(iRowCount) " & vbNewLine)
            sbScript.Append(" {" & vbNewLine)

            sbScript.Append(" return true; " & vbNewLine)
            sbScript.Append(" }" & vbNewLine)

            sbScript.Append(" </script> " & vbNewLine)


            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class
End Namespace
