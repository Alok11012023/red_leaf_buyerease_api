Namespace BuyerEaseBH

    Partial Class StockTranxItemEntry
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Dim ds As DataSet
        Public dtHdr, dtItem, dtMaterial As DataTable
        Public strOptionID, strTrxTypeID, strTrxTypeDs, strChallanHdrID, strChallanDtlID, strPLoadFx, strQry, strQryMaterial, strAuditLog, strHelpValue, strNewHelpValue, strMaterialType As String
        Public intChallanDtlIndex, intDtFormat, intMode, intSuccess, intCloseMe As Integer
        Public blnAutoPhysicalQty, blnAutoAcceptedQty, blnApprove, blnShowStockInHand As Boolean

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
            Ajax.Utility.RegisterTypeForAjax(GetType(StockTranxItemEntry))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strChallanHdrID = Trim(Request("ChallanHdrID"))
            strChallanDtlID = Trim(Request("ChallanDtlID"))
            intChallanDtlIndex = Val(Request("ChallanDtlIndex"))
            blnAutoPhysicalQty = Val(Request("AutoPhysicalQty")) > 0
            blnAutoAcceptedQty = Val(Request("AutoAcceptedQty")) > 0
            strMaterialType = IIf(strOptionID = "302021000", "1", "0") '------------Added By Vinay Kumar Rai-------OptionID=302021000 is for FG and 302022000 is for RM 
            If Trim(Request("hdChallanDtlID")) <> "" Then strChallanDtlID = Trim(Request("hdChallanDtlID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = 0 ' IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            If Not LoadData() Then Response.Redirect(CommonFxn.GErrorPage)
            ErrorCode2Msg()
            Me.Title = strTrxTypeDs

            '  btnUpdate.Attributes.Add("onclick", "return CallSubmit()")
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#End Region

#Region " Load Data "
        Private Function LoadData() As Boolean
            Dim strQry As String

            ' -- Load Header for Style --------------------------------------------------
            If Val(strMaterialType) = 1 Then
                strQry = " Select cHdr.pRowID As ChallanHdrID, cHdr.TrxDt, cHdr.StockDt, cHdr.ChallanNo, cHdr.Status, " & _
                    " cHdr.TrxType, ISNULL(opt.OptionName,'') As TrxTypeName, cHdr.recType, " & _
                    " " & _
                    " ISNULL(cHdr.StoreID,'') As StoreID, ISNULL(gdStore.MainDescr,'') As StoreName, " & _
                    " ISNULL(cHdr.CompanyID,'') As CompanyID, ISNULL(gdCompany.DisplayName,'') As CompanyName, " & _
                    " ISNULL(cHdr.FinYearID,'') As FinYearID, ISNULL(FinYr.YearName,'') As FinYearName, " & _
                    " ISNULL(cHdr.VendorID,'') As VendorID, ISNULL(gdVendor.DisplayName,'') As VendorName, " & _
                    " ISNULL(cHdr.ToStoreID,'') As ToStoreID, ISNULL(gdStore2.MainDescr,'') As ToStoreName, " & _
                    " " & _
                    " cHdr.ChallanRefNo, cHdr.ChallanRefDt, " & _
                    " ISNULL(cHdr.ChallanRefID,'') As ChallanRefID, ISNULL(cIssueRef.ChallanNo,'') As RefIssueChallanNo, cIssueRef.StockDt As RefIssueChallanDt, " & _
                    " ISNULL(cRecvRef.pRowID,'') As RefRecvChallanID, ISNULL(cRecvRef.ChallanNo,'') As RefRecvChallanNo, cRecvRef.StockDt As RefRecvChallanDt, " & _
                    " ISNULL(cHdr.InvoiceRefID,'') As InvoiceRefID, ISNULL(iHdrRef.InvNo,'') As RefInvoiceNo, iHdrRef.InvDt As RefInvoiceDt, " & _
                    " " & _
                    " ISNULL(cDtl.pRowID,'') As ChallanDtlID, " & _
                    " ISNULL(cDtl.ItemID,'') As ItemID, ISNULL(itm.ItemNo,'') As ItemNo, ISNULL(itm.IntroCode, '') As ItemRef, " & _
                    " ISNULL(itm.ItemDescr,'') As ItemDescr, ISNULL(itm.SizeGroupID,'') As SizeGroupID, " & _
                    " ISNULL(itm.ProdID,'') As ProductID, ISNULL(gdProd.MainDescr,'') As ProductName, " & _
                    " ISNULL(gdProd.numVal2,0) As IsColor, ISNULL(gdProd.numVal3,0) As IsSize, ISNULL(gdProd.numVal4,0) As IsExpiry, " & _
                    " ISNULL(itm.ProdID,'') As ProductID, ISNULL(cDtl.ColorID,'') As ColorID, " & _
                    " ISNULL(cDtl.UnitID, ISNULL(itm.UnitID,'')) As UnitID, " & _
                    " UnitDs = (Case When gdUnit.pGenRowID is not null Then (Case When lTrim(rTrim(ISNULL(gdUnit.Abbrv,''))) <> '' Then lTrim(rTrim(ISNULL(gdUnit.Abbrv,''))) Else lTrim(rTrim(ISNULL(gdUnit.MainDescr,''))) End) Else (Case When lTrim(rTrim(ISNULL(gdItmUnit.Abbrv,''))) <> '' Then lTrim(rTrim(ISNULL(gdItmUnit.Abbrv,''))) Else lTrim(rTrim(ISNULL(gdItmUnit.MainDescr,''))) End) End), " & _
                    " ISNULL(cDtl.Rate,0) As Rate, cDtl.StockDt, cDtl.ExpiryDt, ISNULL(cDtl.Remarks,'') As Remarks,ISNULL(cDtl.IsGSMApplicable,0) As IsGSMApplicable,ISNULL(cDtl.GSM,0) As GSM, " & _
                    " ISNULL(cDtl.Qty,0) As Qty, ISNULL(cDtl.PhysicalQty,0) As PhysicalQty, ISNULL(cDtl.AcceptedQty,0) As AcceptedQty, " & _
                    " ISNULL(cDtl.RejectedQty,0) As RejectedQty, ISNULL(cDtl.PhysicalStockQty,0) As PhysicalStockQty, ISNULL(cDtl.StockQty,0) As StockQty, " & _
                    " ISNULL(cDtl.ChallanDtlID,'') As ChallanDtlID, " & _
                    " " & _
                    " DateAdd(ss," & CommonFxn.User.TimeDiff & ",cDtl.recAddDt) As recAddDt, " & _
                    " DateAdd(ss," & CommonFxn.User.TimeDiff & ",cDtl.recDt) As recDt, " & _
                    " ISNULL(um.UserName,'') As recUserName, ISNULL(Addum.UserName,'') As recAddUserName, " & _
                    " ISNULL(cDtl.recEnable,cHdr.recEnable) As recEnable, ISNULL(cDtl.recDirty,cHdr.recDirty) As recDirty " & _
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
                    " " & _
                    " Left Join ChallanDtl cDtl on cDtl.ChallanHdrID = cHdr.pRowID And cDtl.pRowID = '" & Trim(strChallanDtlID) & "' " & _
                    " Left Join ItemMst itm On itm.pRowID = cDtl.ItemID " & _
                    " Left Join GenMst gdProd On gdProd.GenID = '035' And gdProd.pGenRowID = itm.ProdID " & _
                    " Left Join GenMst gdUnit On gdUnit.GenID = '050' And gdUnit.pGenRowID = cDtl.UnitID " & _
                    " Left Join GenMst gdItmUnit On gdItmUnit.GenID = '050' And gdItmUnit.pGenRowID = itm.UnitID " & _
                    " Left Join UserMaster um On um.pUserID = cDtl.recUser " & _
                    " Left Join UserMaster Addum On Addum.pUserID = cDtl.recAddUser " & _
                    " Where cHdr.pRowID = '" & Trim(strChallanHdrID) & "' "

                '--------------Added By vinay Rai ------------- To get Material data 
            ElseIf Val(strMaterialType) = 0 Then
                strQry = " Select cHdr.pRowID As ChallanHdrID, cHdr.TrxDt, cHdr.StockDt, cHdr.ChallanNo, cHdr.Status, cHdr.TrxType, " & _
                    " ISNULL(opt.OptionName,'') As TrxTypeName, cHdr.recType,   ISNULL(cHdr.StoreID,'') As StoreID, " & _
                    " ISNULL(gdStore.MainDescr,'') As StoreName, ISNULL(cHdr.CompanyID,'') As CompanyID, ISNULL(gdCompany.DisplayName,'') " & _
                    " As CompanyName, ISNULL(cHdr.FinYearID,'') As FinYearID, ISNULL(FinYr.YearName,'') As FinYearName,  " & _
                    " ISNULL(cHdr.VendorID,'') As VendorID, ISNULL(gdVendor.DisplayName,'') As VendorName,  ISNULL(cHdr.ToStoreID,'') " & _
                    " As ToStoreID, ISNULL(gdStore2.MainDescr,'') As ToStoreName,   cHdr.ChallanRefNo, cHdr.ChallanRefDt,  " & _
                    " ISNULL(cHdr.ChallanRefID,'') As ChallanRefID, ISNULL(cIssueRef.ChallanNo,'') As RefIssueChallanNo, " & _
                    " cIssueRef.StockDt As RefIssueChallanDt,  ISNULL(cRecvRef.pRowID,'') As RefRecvChallanID, ISNULL(cRecvRef.ChallanNo,'') " & _
                    " As RefRecvChallanNo, cRecvRef.StockDt As RefRecvChallanDt,  ISNULL(cHdr.InvoiceRefID,'') As InvoiceRefID, ISNULL(iHdrRef.InvNo,'') " & _
                    " As RefInvoiceNo, iHdrRef.InvDt As RefInvoiceDt,   ISNULL(cDtl.pRowID,'') As ChallanDtlID, ISNULL(mMst.ItemTypeId,0) as ItemTypeId,ISNULL(mMst.CategoryID,'') as CategoryID , " & _
                    " ISNULL(cDtl.ItemID,'') As ItemID, ISNULL(mMst.ItemNo,'') As ItemNo, ISNULL(mMst.ItemNo, '') As ItemRef,ISNULL(mMst.ItemDescr,'') " & _
                    " As ItemDescr, '' As SizeGroupID,  ISNULL(sys.genid,'') As ProductID,  ISNULL(sys.maindescr,'') As ProductName, Isnull(mMst.numval1,0) As IsColor, " & _
                    " Isnull(mMst.numval2,0) As IsSize,0 As IsExpiry, ISNULL(cDtl.ColorID,'') As ColorID , UnitID = (case when cDtl.UnitID is null then (case when mMst.PurchUnitid2 " & _
                    " is null then ISNULL(mMst.PurchUnitID,'') else ISNULL(mMst.PurchUnitid2,'') End) else ISNULL(cDtl.UnitID,'') end),  UnitDs = " & _
                    " (Case When gdUnit.pGenRowID is not null Then (Case When lTrim(rTrim(ISNULL(gdUnit.Abbrv,''))) <> '' Then lTrim(rTrim(ISNULL(gdUnit.Abbrv,''))) " & _
                    " Else lTrim(rTrim(ISNULL(gdUnit.MainDescr,''))) End) Else (Case When lTrim(rTrim(ISNULL(gdItmUnit.Abbrv,''))) <> '' Then " & _
                    " lTrim(rTrim(ISNULL(gdItmUnit.Abbrv,''))) Else lTrim(rTrim(ISNULL(gdItmUnit.MainDescr,''))) End) End),  ISNULL(cDtl.Rate,0) As Rate, cDtl.StockDt, " & _
                    " cDtl.ExpiryDt, ISNULL(cDtl.Remarks,'') As Remarks,  ISNULL(cDtl.Qty,0) As Qty, ISNULL(cDtl.PhysicalQty,0) As PhysicalQty, " & _
                    " ISNULL(cDtl.AcceptedQty,0) As AcceptedQty,  ISNULL(cDtl.RejectedQty,0) As RejectedQty, ISNULL(cDtl.PhysicalStockQty,0) As PhysicalStockQty, " & _
                    " ISNULL(cDtl.StockQty,0) As StockQty,  ISNULL(cDtl.ChallanDtlID,'') As ChallanDtlID,   DateAdd(ss,1,cDtl.recAddDt) As recAddDt, " & _
                    " DateAdd(ss,1,cDtl.recDt) As recDt,  ISNULL(um.UserName,'') As recUserName, ISNULL(Addum.UserName,'') As recAddUserName,  " & _
                    " ISNULL(cDtl.recEnable,cHdr.recEnable) As recEnable, ISNULL(cDtl.recDirty,cHdr.recDirty) As recDirty,ISNULL(cDtl.IsGSMApplicable,0) As IsGSMApplicable,ISNULL(cDtl.GSM,0) As GSM  " & _
                    " From ChallanHdr cHdr  Inner Join GenMst gdStore on gdStore.pGenRowID = cHdr.StoreID " & _
                    " Inner Join OptionTable opt on opt.OptionID Like '900071%' And Substring(opt.OptionID,8,2) = cHdr.TrxType " & _
                    " Inner Join Assoheader gdCompany on gdCompany.pRowID = cHdr.CompanyID  " & _
                    " Inner Join FinancialYear FinYr on FinYr.pRowID = cHdr.FinYearID  " & _
                    " Left Join Assoheader gdVendor on gdVendor.pRowID = cHdr.VendorID " & _
                    " Left Join GenMst gdStore2 on gdStore2.pGenRowID = cHdr.ToStoreID " & _
                    " Left Join ChallanHdr cIssueRef on cIssueRef.pRowID = cHdr.ChallanRefID  " & _
                    " Left Join ChallanHdr cRecvRef on cRecvRef.ChallanRefID = cHdr.pRowID  " & _
                    " Left Join InvoiceHdr iHdrRef on iHdrRef.pRowID = cHdr.InvoiceRefID  " & _
                    " Left Join ChallanDtl cDtl on cDtl.ChallanHdrID = cHdr.pRowID  And cDtl.pRowID = '" & Trim(strChallanDtlID) & "' " & _
                    " Left Join vwMaterialmst mMst on mMst.pRowid=cDtl.ItemID " & _
                    " Left join SysData22 Sys On Sys.GenID = '03' And Sys.MainID = mMSt.ItemTypeiD  " & _
                    " Left Join GenMst gdUnit On gdUnit.GenID = '050' And gdUnit.pGenRowID = ISNULL(mMst.PurchUnitid2,mMst.PurchUnitID) " & _
                    " Left Join GenMst gdItmUnit On gdItmUnit.GenID = '050' And gdItmUnit.pGenRowID = ISNULL(mMst.PurchUnitid2,mMst.PurchUnitID) " & _
                    " Left Join UserMaster um On um.pUserID = cDtl.recUser  Left Join UserMaster Addum On Addum.pUserID = cDtl.recAddUser  Where cHdr.pRowID ='" & Trim(strChallanHdrID) & "'  "
            End If

            ds = CommonFxn.GetData(strQry)
            dtHdr = ds.Tables(0)
            If dtHdr.Rows.Count < 1 Then Return False
            '------------------------------------------------------------------

            ' -- Add Mode -----------------------------------------------------
            intMode = 0
            strTrxTypeID = dtHdr.Rows(0).Item("TrxType")
            If Trim(dtHdr.Rows(0).Item("ChallanDtlID")) = "" Then           ' Add Mode
                strChallanDtlID = ""
            Else
                strAuditLog = "Created on " & Format(dtHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
                If dtHdr.Rows(0).Item("recAddDt") < dtHdr.Rows(0).Item("recDt") Then
                    strAuditLog &= ", last modified on " & Format(dtHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                End If
                strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recUserName"))
            End If
            '------------------------------------------------------------------

            '----- Check Mode -------------------------------------------------
            If dtHdr.Rows(0).Item("Status") < 20 _
                And CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011", Trim(dtHdr.Rows(0).Item("StoreID"))) Then
                intMode = 2
            End If
            blnApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "012", Trim(dtHdr.Rows(0).Item("StoreID")))
            If Trim(strChallanDtlID) = "" And intMode < 2 Then Return False
            '------------------------------------------------------------------

            '----- Load Size Details ------------------------------------------
            LoadItemDetails()
            '------------------------------------------------------------------

            '----- Set Caption ------------------------------------------------
            strTrxTypeDs = "Stock Transactions - " & Trim(dtHdr.Rows(0).Item("TrxTypeName"))
            ' blnShowStockInHand = Val(strTrxTypeID) = 26 Or (Val(strTrxTypeID) = 86 And Trim(strChallanDtlID) <> "" And (blnApprove Or dtHdr.Rows(0).Item("Status") = 65))
            blnShowStockInHand = Val(strTrxTypeID) = 26
            If Val(strTrxTypeID) = 81 Then
                blnShowStockInHand = dtItem.Select("StockQty > 0").Length > 0
            ElseIf Val(strTrxTypeID) = 86 Then
                blnShowStockInHand = dtHdr.Rows(0).Item("Status") = 65 Or (blnApprove And dtHdr.Rows(0).Item("Status") = 20)
            End If
            '------------------------------------------------------------------

            '----- Set Objects ------------------------------------------------
            btnUpdate.Visible = intMode > 0
            btnDelete.Visible = intMode > 0 And Trim(strChallanDtlID) <> ""
            '------------------------------------------------------------------
            Return True
        End Function

#Region " Load Item Data "
        Private Sub LoadItemDetails()
            Dim strSelect, strJoin As String

            ' == Load Challan Details ===================================================================================
            strSelect = "" : strJoin = ""
            ' ----- Return to Vendor -------------------------------------------
            If Val(strTrxTypeID) = 12 Then
                strSelect &= "ISNULL(POHdr.pRowID,'') As ChallanID, " & _
                    " ChallanNo = (Case When ISNULL(POHdr.BuyerPONo,'') <> '' Then ISNULL(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) " & _
                    "                   When ISNULL(POHdr.IIPONo,'') <> '' Then " & _
                    "                           Substring(POHdr.IIPoNo,1,3) + Convert(varchar,Convert(int,Substring(POHdr.IIPoNo,4,7))) Else '' End), " & _
                    " ISNULL(POHdr.BuyerPODt,POHdr.ReciptDate) As ChallanDt, " & _
                    " ChallanRefNo = (Case When ISNULL(POItemHdr.CustomerItemRef,'') <> '' Then ISNULL(POItemHdr.CustomerItemRef,'') " & _
                    "                      When ISNULL(POItemHdr.ItemSet,'') <> '' Then ISNULL(POItemHdr.ItemSet,'') Else '' End), " & _
                    " ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt) As ChallanRefDt, "
                strJoin &= "Left Join POItemDtl On POItemDtl.pRowID = cDtl.POItemDtlID " & _
                    " Left Join POItemHdr On POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                    " Left Join POHdr On POHdr.pRowID = POItemHdr.POID "
            ElseIf (Val(strTrxTypeID) = 36 Or Val(strTrxTypeID) = 33 Or Val(strTrxTypeID) = 34) Then
                strSelect &= "ISNULL(cRtnHdr.pRowID,'') As ChallanID,  ISNULL(cRtnHdr.ChallanNo,'') As ChallanNo, cRtnHdr.StockDt As ChallanDt, " & _
                    " ISNULL(cRtnHdr.ChallanRefNo,'') As ChallanRefNo, cRtnHdr.ChallanRefDt,  "
                strJoin &= "Left Join ChallanDtl cRtnDtl On cRtnDtl.pRowID = cDtl.ChallanDtlID " & _
                    " Left Join ChallanHdr cRtnHdr On cRtnHdr.pRowID = cRtnDtl.ChallanHdrID "
            Else
                strSelect &= "Convert(char(10), '') As ChallanID, Convert(varchar(50), '') As ChallanNo, Convert(datetime, null) As ChallanDt, " & _
                    " Convert(varchar(50), '') As ChallanRefNo, Convert(datetime, null) As ChallanRefDt, "
            End If
            ' ------------------------------------------------------------------

            ' ----- Item Details -----------------------------------------------
            strQry = " Select cDtl.pRowID, " & strSelect & " " & _
                " ISNULL(cDtl.ColorID,'') As ColorID, ISNULL(gdColor.MainDescr,'') As ColorDescr, " & _
                " ISNULL(cDtl.SizeID,'') As SizeID, cDtl.Rate, cDtl.Remarks, " & _
                " cDtl.StockDt, ISNULL(DatePart(d,cDtl.StockDt) + (DatePart(m,cDtl.StockDt)*100) + (DatePart(yy,cDtl.StockDt)*1000),0) As intStockDt, " & _
                " cDtl.ExpiryDt, ISNULL(DatePart(d,cDtl.ExpiryDt) + (DatePart(m,cDtl.ExpiryDt)*100) + (DatePart(yy,cDtl.ExpiryDt)*1000),0) As intExpiryDt, " & _
                " cDtl.Qty, cDtl.PhysicalQty, cDtl.AcceptedQty, cDtl.RejectedQty, cDtl.PhysicalStockQty, cDtl.StockQty, " & _
                " ISNULL(cDtl.POItemDtlID,'') As POItemDtlID, ISNULL(cDtl.ChallanDtlID,'') As ChallanDtlID, " & _
                " cDtl.recType, 0 As RemoveFlag, 0 as recDirty,Isnull(cDtl.IsGSMApplicable,0) As IsGSMApplicable,Isnull(cDtl.GSM,0) As GSM " & _
                " From ChallanDtl cDtl " & _
                " Left Join GenMst gdColor On gdColor.GenID = '010' And gdColor.pGenRowID = cDtl.ColorID " & _
                " " & strJoin & " " & _
                " Where cDtl.ChallanHdrID = '" & Trim(dtHdr.Rows(0).Item("ChallanHdrID")) & "' " & _
                "           And cDtl.ItemID = '" & Trim(dtHdr.Rows(0).Item("ItemID")) & "' "

            ' In case of Receipt from Process Order, display only single entry, - Mohit, 23 Jan 2016
            strQry &= IIf(Val(strTrxTypeID) = 13, " And cDtl.pRowID = '" & Trim(dtHdr.Rows(0).Item("ChallanDtlID")) & "' ", "")

            strQry &= " Order by ISNULL(cDtl.ColorID,''), cDtl.Rate, cDtl.StockDt, cDtl.ExpiryDt, ISNULL(cDtl.POItemDtlID,''), ISNULL(cDtl.ChallanDtlID,''), cDtl.SizeID "
            ' ------------------------------------------------------------------
            ds = CommonFxn.GetData(strQry)
            dtItem = ds.Tables(0)
            ' ===========================================================================================================

        End Sub
#End Region

#End Region


#Region " Display Data "
        '--------------Change By Vinay Kumar Rai -------------------For all type of Stock trnx------
#Region " Display Challan Header Data "
        Public Sub DisplayChallanHeader()
            Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")
            '' ----- Captions -------------------------------------------
            FrontObject.GetPageHeader("StockTranxEntry", False, False, 5, 1, strTrxTypeDs, "<input id='btnbck' class='InputTopButton' style='width: 46px; height: 22px' onclick='javascript:CloseME()' type='button' value='Exit' name='btnbck' />&nbsp; ")
            Response.Write("<tr><td colspan='6' class='BorderBottom'><br></td></tr>")
            'Response.Write("<tr class='GroupHead' style='height:22'>")
            'Response.Write("<td nowrap align='left' colspan='5'><a id='Top' class='GroupHead'>&nbsp;" & strTrxTypeDs & "</a>&nbsp;</td>")
            'Response.Write("<td nowrap align='right'>&nbsp;")
            'Response.Write("<input id='btnbck' class='InputTopButton' style='width: 46px; height: 22px' onclick='javascript:CloseME()' type='button' value='Exit' name='btnbck' />")
            'Response.Write("</td>")
            'Response.Write("</tr>")

            '' ----- Stores, Challan No., Stock Date --------------------
            Response.Write("<tr>")
            If InStr("__23__24__26__33__34__36__46__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then
                Response.Write("<td nowrap width='2%' class='BorderLeft BorderRight BorderBottom questext' valign='middle'>&nbsp;From Store&nbsp;</td>")
            End If
            If InStr("__11__13__14__31__54__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then
                Response.Write("<td nowrap width='2%' class='BorderLeft BorderRight BorderBottom questext' valign='middle'>&nbsp;To Store&nbsp;</td>")
            End If
            If InStr("__81__86__76__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then
                Response.Write("<td nowrap width='2%' class='BorderLeft BorderRight BorderBottom questext' valign='middle'>&nbsp;Store&nbsp;</td>")
            End If
            Response.Write("<td width='38%' class='BorderRight BorderBottom questext'>")
            Response.Write("&nbsp;" & Trim(dtHdr.Rows(0).Item("StoreName")) & "&nbsp;")
            Response.Write("</td>")
            Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext' valign='middle' nowrap>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~41~41")) & "&nbsp;</td>")
            Response.Write("<td width='28%' class='BorderRight BorderBottom questext'>")
            Response.Write("&nbsp;" & Trim(dtHdr.Rows(0).Item("ChallanNo")) & "&nbsp;")
            Response.Write("</td>")
            Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext' valign='middle' nowrap>&nbsp;Stock Date&nbsp;</td>")
            Response.Write("<td width='28%' class='BorderRight BorderBottom questext'>")
            Response.Write("&nbsp;" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("StockDt"), intDtFormat) & "&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")

            '' ----- Company, Tranx Date --------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap width='2%' class='BorderLeft BorderRight BorderBottom questext' valign='middle'>&nbsp;Company&nbsp;</td>")
            Response.Write("<td colspan='3' width='68%' class='BorderRight BorderBottom questext'>")
            Response.Write("&nbsp;" & Trim(dtHdr.Rows(0).Item("CompanyName")) & "&nbsp;")
            Response.Write("</td>")
            Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext' valign='middle' nowrap>&nbsp;Trx Date&nbsp;</td>")
            Response.Write("<td width='28%' class='BorderRight BorderBottom questext'>")
            Response.Write("&nbsp;" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("TrxDt"), intDtFormat) & "&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")

            '' ----- Processor, Processor Challan Ref No., Processor Challan Ref Date -------By--Vinay Kr Rai-------06/Oct/2014------
            If InStr("__13__23__33__53__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then
                Response.Write("<tr>")

                Response.Write("<td nowrap width='2%' class='BorderLeft BorderRight BorderBottom questext' valign='middle'>")
                Response.Write("&nbsp;" & IIf(Val(strTrxTypeID) = 23, "To", IIf(Val(strTrxTypeID) = 33, "To", "From")) & " Processor</a>&nbsp;")
                Response.Write("</td>")

                Response.Write("<td width='38%' class='BorderRight BorderBottom'>")
                Response.Write("&nbsp;<a class='AncHomePage' " & IIf(Trim(dtHdr.Rows(0).Item("VendorID")) = "", "", "href='javascript:jsCallMasterForm(" & Chr(34) & "PROCESS" & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("VendorID")) & Chr(34) & ")'") & " >")
                Response.Write("" & Trim(dtHdr.Rows(0).Item("VendorName")) & "</a>&nbsp;")
                Response.Write("</td>")
                If Val(strTrxTypeID) = 13 Then   ''-----------Receipt from Processor----By--Vinay Kr Rai -----06/Oct/2014----------
                    Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext' valign='middle' nowrap>&nbsp;Challan Ref. No.&nbsp;</td>")
                    Response.Write("<td width='28%' class='BorderRight BorderBottom questext'>")
                    Response.Write("&nbsp;" & Trim(dtHdr.Rows(0).Item("ChallanRefNo")) & "&nbsp;")
                    Response.Write("</td>")
                    Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext' valign='middle' nowrap>&nbsp;Ref. Date&nbsp;</td>")
                    Response.Write("<td width='28%' class='BorderRight BorderBottom questext'>")
                    Response.Write("&nbsp;" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ChallanRefDt"), intDtFormat) & "&nbsp;")
                    Response.Write("</td>")
                ElseIf Val(strTrxTypeID) = 53 Then  ''-----------Return from Processor----By--Vinay Kr Rai -----06/Oct/2014----------
                    Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext' valign='middle' nowrap>&nbsp;Challan Ref. No.&nbsp;</td>")
                    Response.Write("<td width='28%' class='BorderRight BorderBottom questext'>")
                    Response.Write("&nbsp;" & Trim(dtHdr.Rows(0).Item("ChallanRefNo")) & "&nbsp;")
                    Response.Write("</td>")
                    Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext' valign='middle' nowrap>&nbsp;Issued Date&nbsp;</td>")
                    Response.Write("<td width='28%' class='BorderRight BorderBottom questext'>")
                    Response.Write("&nbsp;" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ChallanRefDt"), intDtFormat) & "&nbsp;")
                    Response.Write("</td>")
                Else

                    Response.Write("<td nowrap colspan='4' width='60%' class='BorderRight BorderBottom questext' valign='middle' nowrap>&nbsp;</td>")
                End If
                Response.Write("</tr>")
            End If
            '' --changed by Vinay Rai--- Jobworker, Jobworker Challan Ref No., Jobworker Challan Ref Date --------By--Vinay Kr Rai--------06/Oct/2014----
            If InStr("__14__24__34__54__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then
                Response.Write("<tr>")

                Response.Write("<td nowrap width='2%' class='BorderLeft BorderRight BorderBottom questext' valign='middle'>")
                Response.Write("&nbsp;" & IIf(Val(strTrxTypeID) = 24, "To", IIf(Val(strTrxTypeID) = 34, "To", "From")) & " Jobworker</a>&nbsp;")
                Response.Write("</td>")

                Response.Write("<td width='38%' class='BorderRight BorderBottom'>")
                Response.Write("&nbsp;<a class='AncHomePage' " & IIf(Trim(dtHdr.Rows(0).Item("VendorID")) = "", "", "href='javascript:jsCallMasterForm(" & Chr(34) & "JOBWO" & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("VendorID")) & Chr(34) & ")'") & " >")
                Response.Write("" & Trim(dtHdr.Rows(0).Item("VendorName")) & "</a>&nbsp;")
                Response.Write("</td>")
                If Val(strTrxTypeID) = 14 Then   ''-----------Receipt from Jobworker----By--Vinay Kr Rai -----06/Oct/2014----------
                    Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext' valign='middle' nowrap>&nbsp;Challan Ref. No.&nbsp;</td>")
                    Response.Write("<td width='28%' class='BorderRight BorderBottom questext'>")
                    Response.Write("&nbsp;" & Trim(dtHdr.Rows(0).Item("ChallanRefNo")) & "&nbsp;")
                    Response.Write("</td>")
                    Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext' valign='middle' nowrap>&nbsp;Ref. Date&nbsp;</td>")
                    Response.Write("<td width='28%' class='BorderRight BorderBottom questext'>")
                    Response.Write("&nbsp;" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ChallanRefDt"), intDtFormat) & "&nbsp;")
                    Response.Write("</td>")
                ElseIf Val(strTrxTypeID) = 54 Then ''-----------Return from Jobworker----By--Vinay Kr Rai -----06/Oct/2014----------
                    Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext' valign='middle' nowrap>&nbsp;Challan Ref. No.&nbsp;</td>")
                    Response.Write("<td width='28%' class='BorderRight BorderBottom questext'>")
                    Response.Write("&nbsp;" & Trim(dtHdr.Rows(0).Item("ChallanRefNo")) & "&nbsp;")
                    Response.Write("</td>")
                    Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext' valign='middle' nowrap>&nbsp;Issued Date&nbsp;</td>")
                    Response.Write("<td width='28%' class='BorderRight BorderBottom questext'>")
                    Response.Write("&nbsp;" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ChallanRefDt"), intDtFormat) & "&nbsp;")
                    Response.Write("</td>")
                Else

                    Response.Write("<td nowrap colspan='4' width='60%' class='BorderRight BorderBottom questext' valign='middle' nowrap>&nbsp;</td>")
                End If
                Response.Write("</tr>")
            End If
            '' --changed by Vinay Rai--- Vendor, Vendor Challan Ref No., Vendor Challan Ref Date --------------------
            If InStr("__11__36__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then
                Response.Write("<tr>")
                If Val(strMaterialType) = 1 Then
                    Response.Write("<td nowrap width='2%' class='BorderLeft BorderRight BorderBottom questext' valign='middle'>")
                    Response.Write("&nbsp;" & IIf(Val(strTrxTypeID) = 11, "From", "To") & " Vendor&nbsp;")
                    Response.Write("</td>")

                    Response.Write("<td width='38%' class='BorderRight BorderBottom'>")
                    Response.Write("&nbsp;<a class='AncHomePage' " & IIf(Trim(dtHdr.Rows(0).Item("VendorID")) = "", "", "href='javascript:jsCallMasterForm(" & Chr(34) & "VEN" & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("VendorID")) & Chr(34) & ")'") & " >")
                    Response.Write("" & Trim(dtHdr.Rows(0).Item("VendorName")) & "</a>&nbsp;")
                    Response.Write("</td>")
                Else
                    Response.Write("<td nowrap width='2%' class='BorderLeft BorderRight BorderBottom questext' valign='middle'>")
                    Response.Write("&nbsp;" & IIf(Val(strTrxTypeID) = 11, "From", "To") & " Supplier&nbsp;")
                    Response.Write("</td>")

                    Response.Write("<td width='38%' class='BorderRight BorderBottom'>")
                    Response.Write("&nbsp;<a class='AncHomePage' " & IIf(Trim(dtHdr.Rows(0).Item("VendorID")) = "", "", "href='javascript:jsCallMasterForm(" & Chr(34) & "SUPP" & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("VendorID")) & Chr(34) & ")'") & " >")
                    Response.Write("" & Trim(dtHdr.Rows(0).Item("VendorName")) & "</a>&nbsp;")
                    Response.Write("</td>")
                End If



                If Val(strTrxTypeID) = 11 Then  ' Receipt from Vendor
                    Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext' valign='middle' nowrap>&nbsp;Challan Ref. No.&nbsp;</td>")
                    Response.Write("<td width='28%' class='BorderRight BorderBottom questext'>")
                    Response.Write("&nbsp;" & Trim(dtHdr.Rows(0).Item("ChallanRefNo")) & "&nbsp;")
                    Response.Write("</td>")
                    Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext' valign='middle' nowrap>&nbsp;Ref. Date&nbsp;</td>")
                    Response.Write("<td width='28%' class='BorderRight BorderBottom questext'>")
                    Response.Write("&nbsp;" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ChallanRefDt"), intDtFormat) & "&nbsp;")
                    Response.Write("</td>")
                Else
                    Response.Write("<td nowrap colspan='4' width='60%' class='BorderRight BorderBottom questext' valign='middle' nowrap>&nbsp;</td>")
                End If
                Response.Write("</tr>")
            End If

            '' -changed by Vinay Rai---- Store, Issue Challan Ref No., Issue Challan Ref Date -------------------->
            If InStr("__26__31__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then
                Response.Write("<tr>")
                Response.Write("<td nowrap width='2%' class='BorderLeft BorderRight BorderBottom questext' valign='middle'>")
                Response.Write("&nbsp;" & IIf(Val(strTrxTypeID) = 31, "From", "To") & " Store</a>&nbsp;")
                Response.Write("</td>")

                Response.Write("<td width='38%' class='BorderRight BorderBottom'>")
                Response.Write("&nbsp;" & Trim(dtHdr.Rows(0).Item("VendorName")) & "&nbsp;")
                Response.Write("</td>")

                If Val(strTrxTypeID) = 31 Then  ' Receipt from Store
                    Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext' valign='middle' nowrap>&nbsp;Issue " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~41~41")) & "&nbsp;</td>")
                    Response.Write("<td width='28%' class='BorderRight BorderBottom questext'>")
                    Response.Write("&nbsp;<a class='AncHomePage' " & IIf(Trim(dtHdr.Rows(0).Item("ChallanRefID")) = "", "", "href='javascript:jsCallMasterForm(" & Chr(34) & "CHLNENT" & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("ChallanRefID")) & Chr(34) & ")'") & " >")
                    Response.Write("" & Replace(dtHdr.Rows(0).Item("RefIssueChallanNo"), "'", "&#39;") & "</a>")
                    Response.Write("</td>")
                    Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext' valign='middle' nowrap>&nbsp;Issued on&nbsp;</td>")
                    Response.Write("<td width='28%' class='BorderRight BorderBottom questext'>")
                    Response.Write("&nbsp;" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("RefIssueChallanDt"), intDtFormat) & "&nbsp;")
                    Response.Write("</td>")
                ElseIf Trim(dtHdr.Rows(0).Item("RefRecvChallanNo")) <> "" Then
                    Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext' valign='middle' nowrap>&nbsp;Receipt " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~41~41")) & "&nbsp;</td>")
                    Response.Write("<td width='28%' class='BorderRight BorderBottom questext'>")
                    Response.Write("&nbsp;<a class='AncHomePage' " & IIf(Trim(dtHdr.Rows(0).Item("RefRecvChallanID")) = "", "", "href='javascript:jsCallMasterForm(" & Chr(34) & "CHLNENT" & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("RefRecvChallanID")) & Chr(34) & ")'") & " >")
                    Response.Write("" & Replace(dtHdr.Rows(0).Item("RefRecvChallanNo"), "'", "&#39;") & "</a>")
                    Response.Write("</td>")
                    Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext' valign='middle' nowrap>&nbsp;Received on&nbsp;</td>")
                    Response.Write("<td width='28%' class='BorderRight BorderBottom questext'>")
                    Response.Write("&nbsp;" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("RefRecvChallanDt"), intDtFormat) & "&nbsp;")
                    Response.Write("</td>")
                Else
                    Response.Write("<td nowrap colspan='4' width='60%' class='BorderRight BorderBottom ErrorMessage' valign='middle' nowrap>&nbsp;")
                    If dtHdr.Rows(0).Item("Status") > 0 Then Response.Write("Pending to Receive&nbsp;")
                    Response.Write("</td>")
                End If
                Response.Write("</tr>")
            End If

            '' ----- Customer, Invoice No., Invoice Date --------------------------->
            If Val(strTrxTypeID) = 46 Then
                Response.Write("<tr>")
                Response.Write("<td nowrap width='2%' class='BorderLeft BorderRight BorderBottom questext' valign='middle'>&nbsp;Customer&nbsp;</td>")
                Response.Write("<td width='38%' class='BorderRight BorderBottom questext'>")
                Response.Write("&nbsp;<a class='AncHomePage' " & IIf(Trim(dtHdr.Rows(0).Item("VendorID")) = "", "", "href='javascript:jsCallMasterForm(" & Chr(34) & "CUS" & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("VendorID")) & Chr(34) & ")'") & " >")
                Response.Write("" & Trim(dtHdr.Rows(0).Item("VendorName")) & "</a>&nbsp;")
                Response.Write("</td>")
                Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext' valign='middle' nowrap>&nbsp;Invoice No.&nbsp;</td>")
                Response.Write("<td width='28%' class='BorderRight BorderBottom questext'>")
                Response.Write("&nbsp;<a class='AncHomePage'" & IIf(Trim(dtHdr.Rows(0).Item("InvoiceRefID")) = "", "", "href='javascript:jsCallMasterForm(" & Chr(34) & "INVE" & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("InvoiceRefID")) & Chr(34) & ")'") & " >")
                Response.Write("" & Trim(dtHdr.Rows(0).Item("RefInvoiceNo")) & "</a>&nbsp;")
                Response.Write("</td>")
                Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext' valign='middle' nowrap>&nbsp;Invoice Date&nbsp;</td>")
                Response.Write("<td width='28%' class='BorderRight BorderBottom questext'>")
                Response.Write("&nbsp;" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("RefInvoiceDt"), intDtFormat) & "&nbsp;")
                Response.Write("</td>")
                Response.Write("</tr>")
            End If

            '' ----- GAP ----------------------------------------------------------->
            Response.Write("<tr><td colspan='6' class='NinePx'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub
#End Region

#Region " Display Item Header "
        Public Sub DisplayItemDetails()
            Dim strValue, strValue2 As String

            strHelpValue = "ShowHelpObject(this, " & Chr(34) & "Always" & Chr(34) & ", " & Chr(34) & "OnMouseOver" & Chr(34) & ", " _
                   & " " & "true" & ", " & Chr(34) & "##ICON##" & Chr(34) & ", " & Chr(34) & "##ICON##" & Chr(34) & ", ##SHOW##)"

            ' -- Table Heading -------------------------------------------------
            Response.Write("<table cellspacing='0' cellpadding='2' width='600px' border='0' align='center'>")
            Response.Write("<tr class='silver' height='22'>")
            Response.Write("<td colspan='4' class='BorderLeftSilver BorderTopSilver BorderBottom'>")
            Response.Write("<a id='Items' name='Items' class='questext Bold SmallCaps'>&nbsp;" & IIf(Trim(strChallanDtlID) = "", "Select Item", "Item Details") & "&nbsp;</a>")
            Response.Write("</td>")
            Response.Write("<td nowrap width='5%' colspan='2' align='right' class='BorderRightSilver BorderTopSilver BorderBottom'>")
            If btnDelete.Visible And intMode > 0 And Trim(strChallanDtlID) <> "" _
                    And InStr("__31__46__", "_" & Format(Val(strTrxTypeID), "00") & "_") < 1 Then
                Response.Write("<a class='AncHomePage' href='javascript:DeleteItem()'>Delete</a>")
            End If
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------

            ' -- Product --------change By vinay Rai-----------------------------------------------

            If Val(strMaterialType) = 1 Then
                If intMode > 0 And Trim(strChallanDtlID) = "" Then
                    Response.Write("<tr>")
                    Response.Write("<td nowrap width='5%' valign='middle' class='BorderLeftSilver BorderRight BorderTop'>")
                    Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "035" & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ")' class='questions'>")
                    Response.Write("Product</a>&nbsp;</td>")

                    strNewHelpValue = Replace(strHelpValue, "##ICON##", "imgProduct")
                    Response.Write("<td colspan='5' nowrap width='90%' class='BorderTop BorderRightSilver' " _
                                            & "onmouseover='" & Replace(strNewHelpValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strNewHelpValue, "##SHOW##", "false") & "' >")

                    Response.Write("&nbsp;<input type='text' id='hdProduct' name='hdProduct' maxLength='100' readonly " & _
                                   "value='" & Replace(dtHdr.Rows(0).Item("ProductName"), "'", "&#39;") & "' " & _
                                   "class='InputNoBorder AncHomePage'  style='width:75%' TabIndex='71' />&nbsp;")

                    If intMode > 0 And Trim(strChallanDtlID) = "" Then
                        Response.Write("<input type='button' id='btnProductHelpSelected' name='btnProductHelpSelected' value='' style='display:none' onclick='javascript:ProductSelected()'  />")
                        Response.Write("<img id='imgProduct' name='imgProduct' " & _
                              "style='cursor: pointer;" & IIf((CommonFxn.User.ScreenType = 0), "visibility:hidden", "") & "'  " & _
                              "onclick=" & Chr(34) & "javaScript:jsOpenHelp('779','hdProduct','hdProductID','btnProductHelpSelected','')" & Chr(34) & "  " & _
                              "alt='Select Product' " & CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Select Product") & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' TabIndex='92' />")
                    End If

                    'Response.Write("<input type='text' id='hdProduct' name='hdProduct' value='" & Replace(dtHdr.Rows(0).Item("ProductName"), "'", "&#39;") & "' readonly class='InputNoBorder' style='width:100%' TabIndex='71' />")
                    'Response.Write("<input type='text' id='hdProduct2' name='hdProduct2' value='' style='width:0px; height: 0px' onfocus='ProductSelected()' TabIndex='72' />")
                    'Response.Write("</td>")
                    'Response.Write("<td nowrap width='5%' colspan='2' class='BorderRightSilver BorderTop'>")
                    'If intMode > 0 And Trim(strChallanDtlID) = "" Then
                    '    Response.Write("<img style='CURSOR: pointer' onclick='OpenHelp(" & Chr(34) & "779" & Chr(34) & ", " & Chr(34) & "hdProduct2" & Chr(34) & ", " & Chr(34) & "hdProductID" & Chr(34) & ", " & Chr(34) & Chr(34) & ")' alt='Select Product' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='92' />")
                    'End If
                    Response.Write("</td>")
                    Response.Write("</tr>")
                End If
                ' ------------------------------------------------------------------

                ' -- Item Code -----------------------------------------------------

                Response.Write("<tr>")
                Response.Write("<td nowrap width='5%' valign='middle' class='BorderLeftSilver BorderRight BorderTop'>")
                Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "ITEMNAV" & Chr(34) & ")' class='questions'>")
                Response.Write("Item Code</a>&nbsp;</td>")

                strValue = dtHdr.Rows(0).Item("ItemRef")
                If Trim(strValue) = "" Then strValue = FrontObject.removeZeros(dtHdr.Rows(0).Item("ItemNo"), 2)

                If Not (intMode > 0 And Trim(strChallanDtlID) = "") AndAlso Trim(dtHdr.Rows(0).Item("ProductName")) <> "" Then
                    strValue &= " - " & Trim(dtHdr.Rows(0).Item("ProductName")) & ""
                End If

                strNewHelpValue = Replace(strHelpValue, "##ICON##", "imgItemRef")
                Response.Write("<td nowrap width='44%' colspan='1' class='BorderTop' " _
                                  & "onmouseover='" & Replace(strNewHelpValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strNewHelpValue, "##SHOW##", "false") & "' >")

                Response.Write("&nbsp;<input type='" & IIf(intMode > 0 And Trim(strChallanDtlID) = "", "text", "hidden") & "' " & _
                               "id='hdItemRef' name='hdItemRef' maxLength='100' " & _
                               "value='" & Replace(strValue, "'", "&#39;") & "' " & _
                               IIf(intMode > 0 And Trim(strChallanDtlID) = "", " onchange='javascript:LoadItemDetails(1)' ", " readonly ") & _
                               "  class='InputNoBorder questext2 Bold' style='width:75%' TabIndex='31'/>&nbsp;")

                Response.Write("<input type='text' id='hdItemRef2' name='hdItemRef2' value='' style='width:0px; height: 0px'  onfocus='javascript:ItemSelected()' TabIndex='73' />")

                If intMode > 0 And Trim(strChallanDtlID) = "" Then
                    'Response.Write("<input type='button' id='btnItemRefHelpSelected' name='btnItemRefHelpSelected' value='' style='display:none' onclick='javascript:ItemSelected()'  />")

                    Response.Write("<img id='imgItemRef' name='imgItemRef' " & _
                          "style='cursor: pointer;" & IIf(CommonFxn.User.ScreenType = 0, "visibility:hidden", "") & "'  " & _
                          "onclick=" & Chr(34) & "javaScript:OpenItemHelp('234','1','hdItemRef2','hdItemID')" & Chr(34) & " " & _
                          "alt='Select Item Code' " & CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Select Item Code") & "  " & _
                          "src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' TabIndex='93' />")
                Else
                    Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "SET" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("ItemID") & Chr(34) & ", " & Chr(34) & Chr(34) & ")' class='AncHomePage'>")
                    Response.Write("" & Replace(strValue, "'", "&#39;") & "</a>")
                End If



                'If intMode > 0 And Trim(strChallanDtlID) = "" Then
                '    Response.Write("<input type='text' id='hdItemRef' name='hdItemRef' value='" & Replace(strValue, "'", "&#39;") & "' " & IIf(intMode > 0 And Trim(strChallanDtlID) = "", " onchange='LoadItemDetails(1)' ", " readOnly ") & " class='InputNoBorder' style='width:160px' TabIndex='31' />")
                '    Response.Write("<input type='text' id='hdItemRef2' name='hdItemRef2' value='' style='width:0px; height: 0px' onfocus='ItemSelected()' TabIndex='73' />")
                '    Response.Write("&nbsp;<img style='CURSOR: pointer' onclick='OpenItemHelp(" & Chr(34) & "234" & Chr(34) & ", " & Chr(34) & "hdItemRef2" & Chr(34) & ", " & Chr(34) & "hdItemID" & Chr(34) & ")' alt='Select Item' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='93' />")
                'Else
                '    Response.Write("<a href='javascript:CallForm(" & Chr(34) & "ITEMENT" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("ItemID") & Chr(34) & ", " & Chr(34) & Chr(34) & ")' class='questions'>")
                '    If Trim(dtHdr.Rows(0).Item("ProductName")) <> "" Then strValue &= " - " & Trim(dtHdr.Rows(0).Item("ProductName")) & ""
                '    Response.Write("" & strValue & "</a>&nbsp;")
                '    Response.Write("<input type='hidden' id='hdItemRef' name='hdItemRef' value='" & Replace(strValue, "'", "&#39;") & "' />")
                'End If


                Response.Write("<input type='hidden' id='hdItemID' name='hdItemID' value='" & dtHdr.Rows(0).Item("ItemID") & "' />")
                Response.Write("<input type='hidden' id='hdItemChallanRowID' name='hdItemChallanRowID' value='' />")
                Response.Write("<input type='hidden' name='hdSizeGroup' id='hdSizeGroup' value='" & dtHdr.Rows(0).Item("SizeGroupID") & "' />")
                strValue2 = GetSizeString(dtHdr.Rows(0).Item("SizeGroupID"))
                Response.Write("<input type='hidden' name='hdSizeString' id='hdSizeString' value='" & strValue2 & "' />")

                Response.Write("<input type='hidden' id='hdProductID' name='hdProductID' value='" & dtHdr.Rows(0).Item("ProductID") & "' />")
                Response.Write("<input type='hidden' id='hdItemColor' name='hdItemColor' value='" & dtHdr.Rows(0).Item("IsColor") & "' />")
                Response.Write("<input type='hidden' id='hdItemSize' name='hdItemSize' value='" & dtHdr.Rows(0).Item("IsSize") & "' />")
                Response.Write("<input type='hidden' id='hdItemExpiry' name='hdItemExpiry' value='" & dtHdr.Rows(0).Item("IsExpiry") & "' />")
                'GSM Applicable Or Not-------Deepak(18May15)
                Response.Write("<input type='hidden' id='hdIsGSM' name='hdIsGSM' value='" & Val(dtHdr.Rows(0).Item("IsGSMApplicable")) & "'  />")
                Response.Write("&nbsp;<sup id='supItemMsg' class='ErrorMessage'>" & IIf(Trim(dtHdr.Rows(0).Item("ItemID")) = "" And Trim(dtHdr.Rows(0).Item("ItemRef")) <> "", "New", "&nbsp;") & "</sup>")
                Response.Write("</td>")

                ' Color & Size
                Response.Write("<td nowrap width='46%' colspan='4' class='BorderRightSilver BorderTop'>")
                If intMode > 0 And Trim(strChallanDtlID) = "" Then
                    ' Size
                    Response.Write("<span id='trSizeGroup' " & IIf(dtHdr.Rows(0).Item("IsSize") > 0 And Trim(strChallanDtlID) = "" And Trim(dtHdr.Rows(0).Item("ItemID")) = "", "", "style='visibility:hidden'") & ">")
                    Response.Write("&nbsp;&nbsp;&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "025" & Chr(34) & ")' class='questions'>Size Group</a>:&nbsp;")
                    Response.Write(FrontObject.FillHTMLComboGenDef("cboSizeGroup", "025", dtHdr.Rows(0).Item("SizeGroupID"), True, "SizeGroupSelected()", , , , , "120px"))
                    'Response.Write("<select id='cboSizeGroup' name='cboSizeGroup' onchange='SizeGroupSelected()' class='InputBorder questions' style='width:120px;'></select>")
                    Response.Write("</span>")
                End If
                Response.Write("&nbsp;</td>")
                Response.Write("</tr>")

                '--------------------Material--------------Added By Vinay Kumar Rai-------------------------

            ElseIf Val(strMaterialType) = 0 Then
                If intMode > 0 And Trim(strChallanDtlID) = "" Then
                    Response.Write("<tr>")
                    Response.Write("<td nowrap width='5%' valign='middle' class='BorderLeftSilver BorderRight BorderTop'>")
                    Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "035" & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ")' class='questions'>")
                    Response.Write("Material Type</a>&nbsp;</td>")

                    strNewHelpValue = Replace(strHelpValue, "##ICON##", "imgProduct")
                    Response.Write("<td colspan='5' nowrap width='90%' class='BorderTop BorderRightSilver' " _
                                            & "onmouseover='" & Replace(strNewHelpValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strNewHelpValue, "##SHOW##", "false") & "' >")

                    Response.Write("&nbsp;<input type='text' id='hdProduct' name='hdProduct' maxLength='100' readonly " & _
                                   "value='" & Replace(dtHdr.Rows(0).Item("ProductName"), "'", "&#39;") & "' " & _
                                   "class='InputNoBorder AncHomePage'  style='width:75%' TabIndex='71' />&nbsp;")

                    If intMode > 0 And Trim(strChallanDtlID) = "" Then
                        Response.Write("<input type='button' id='btnProductHelpSelected' name='btnProductHelpSelected' value='' style='display:none' onclick='javascript:ProductSelected()'  />")
                        Response.Write("<img id='imgProduct' name='imgProduct' " & _
                              "style='cursor: pointer;" & IIf((CommonFxn.User.ScreenType = 0), "visibility:hidden", "") & "'  " & _
                              "onclick=" & Chr(34) & "javaScript:jsOpenHelp('1001','hdProduct','hdProductID','btnProductHelpSelected','')" & Chr(34) & "  " & _
                              "alt='Select Material Type' " & CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Select Material Type") & "  src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' TabIndex='92' />")
                    End If

                    'Response.Write("<input type='text' id='hdProduct' name='hdProduct' value='" & Replace(dtHdr.Rows(0).Item("ProductName"), "'", "&#39;") & "' readonly class='InputNoBorder' style='width:100%' TabIndex='71' />")
                    'Response.Write("<input type='text' id='hdProduct2' name='hdProduct2' value='' style='width:0px; height: 0px' onfocus='ProductSelected()' TabIndex='72' />")
                    'Response.Write("</td>")
                    'Response.Write("<td nowrap width='5%' colspan='2' class='BorderRightSilver BorderTop'>")
                    'If intMode > 0 And Trim(strChallanDtlID) = "" Then
                    '    Response.Write("<img style='CURSOR: pointer' onclick='OpenHelp(" & Chr(34) & "779" & Chr(34) & ", " & Chr(34) & "hdProduct2" & Chr(34) & ", " & Chr(34) & "hdProductID" & Chr(34) & ", " & Chr(34) & Chr(34) & ")' alt='Select Product' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='92' />")
                    'End If
                    Response.Write("</td>")
                    Response.Write("</tr>")
                End If
                '----------Material Code--------------------------------------------------------
                '-------------------------------------------------------------------------------
                Response.Write("<tr>")
                Response.Write("<td nowrap width='5%' valign='middle' class='BorderLeftSilver BorderRight BorderTop'>")
                Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "MATERIALNAV" & Chr(34) & ")' class='questions'>")
                Response.Write("Materail Code</a>&nbsp;</td>")

                strValue = dtHdr.Rows(0).Item("ItemRef")
                If Trim(strValue) = "" Then strValue = FrontObject.removeZeros(dtHdr.Rows(0).Item("ItemNo"), 2)

                If Not (intMode > 0 And Trim(strChallanDtlID) = "") AndAlso Trim(dtHdr.Rows(0).Item("ProductName")) <> "" Then
                    strValue &= " - " & Trim(dtHdr.Rows(0).Item("ProductName")) & ""
                End If

                strNewHelpValue = Replace(strHelpValue, "##ICON##", "imgItemRef")
                Response.Write("<td nowrap width='44%' colspan='1' class='BorderTop' " _
                                  & "onmouseover='" & Replace(strNewHelpValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strNewHelpValue, "##SHOW##", "false") & "' >")

                Response.Write("&nbsp;<input type='" & IIf(intMode > 0 And Trim(strChallanDtlID) = "", "text", "hidden") & "' " & _
                               "id='hdItemRef' name='hdItemRef' maxLength='100' " & _
                               "value='" & Replace(strValue, "'", "&#39;") & "' " & _
                               IIf(intMode > 0 And Trim(strChallanDtlID) = "", " onchange='javascript:RawMaterial_OnHelpSelected()' ", " readonly ") & _
                               "  class='InputNoBorder questext2 Bold' style='width:75%' TabIndex='31'/>&nbsp;")

                Response.Write("<input type='text' id='hdItemRef2' name='hdItemRef2' value='' style='width:0px; height: 0px'  onfocus='javascript:ItemSelected()' TabIndex='73' />")

                If intMode > 0 And Trim(strChallanDtlID) = "" Then
                    'Response.Write("<input type='button' id='btnItemRefHelpSelected' name='btnItemRefHelpSelected' value='' style='display:none' onclick='javascript:ItemSelected()'  />")

                    Response.Write("<img id='imgItemRef' name='imgItemRef' " & _
                          "style='cursor: pointer;" & IIf(CommonFxn.User.ScreenType = 0, "visibility:hidden", "") & "'  " & _
                          "onclick=" & Chr(34) & "javaScript:OpenRawMatHelp('301068000','hdItemRef2','hdItemID','','','')" & Chr(34) & " " & _
                          "alt='Select Material Code' " & CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Select Material Code") & "  " & _
                          "src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' TabIndex='93' />")
                Else
                    Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "MATERIALENT" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("ItemTypeId") & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CategoryID") & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("ItemID") & Chr(34) & ")' class='AncHomePage'>")
                    Response.Write("" & Replace(strValue, "'", "&#39;") & "</a>")
                End If



                'If intMode > 0 And Trim(strChallanDtlID) = "" Then
                '    Response.Write("<input type='text' id='hdItemRef' name='hdItemRef' value='" & Replace(strValue, "'", "&#39;") & "' " & IIf(intMode > 0 And Trim(strChallanDtlID) = "", " onchange='LoadItemDetails(1)' ", " readOnly ") & " class='InputNoBorder' style='width:160px' TabIndex='31' />")
                '    Response.Write("<input type='text' id='hdItemRef2' name='hdItemRef2' value='' style='width:0px; height: 0px' onfocus='ItemSelected()' TabIndex='73' />")
                '    Response.Write("&nbsp;<img style='CURSOR: pointer' onclick='OpenItemHelp(" & Chr(34) & "234" & Chr(34) & ", " & Chr(34) & "hdItemRef2" & Chr(34) & ", " & Chr(34) & "hdItemID" & Chr(34) & ")' alt='Select Item' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='93' />")
                'Else
                '    Response.Write("<a href='javascript:CallForm(" & Chr(34) & "ITEMENT" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("ItemID") & Chr(34) & ", " & Chr(34) & Chr(34) & ")' class='questions'>")
                '    If Trim(dtHdr.Rows(0).Item("ProductName")) <> "" Then strValue &= " - " & Trim(dtHdr.Rows(0).Item("ProductName")) & ""
                '    Response.Write("" & strValue & "</a>&nbsp;")
                '    Response.Write("<input type='hidden' id='hdItemRef' name='hdItemRef' value='" & Replace(strValue, "'", "&#39;") & "' />")
                'End If


                Response.Write("<input type='hidden' id='hdItemID' name='hdItemID' value='" & dtHdr.Rows(0).Item("ItemID") & "' />")
                Response.Write("<input type='hidden' id='hdItemChallanRowID' name='hdItemChallanRowID' value='' />")
                Response.Write("<input type='hidden' name='hdSizeGroup' id='hdSizeGroup' value='" & dtHdr.Rows(0).Item("SizeGroupID") & "' />")
                strValue2 = GetSizeString(dtHdr.Rows(0).Item("SizeGroupID"))
                Response.Write("<input type='hidden' name='hdSizeString' id='hdSizeString' value='" & strValue2 & "' />")

                Response.Write("<input type='hidden' id='hdProductID' name='hdProductID' value='" & dtHdr.Rows(0).Item("ProductID") & "' />")
                Response.Write("<input type='hidden' id='hdItemColor' name='hdItemColor' value='" & dtHdr.Rows(0).Item("IsColor") & "' />")
                Response.Write("<input type='hidden' id='hdItemSize' name='hdItemSize' value='" & dtHdr.Rows(0).Item("IsSize") & "' />")
                Response.Write("<input type='hidden' id='hdItemExpiry' name='hdItemExpiry' value='" & dtHdr.Rows(0).Item("IsExpiry") & "' />")
                'GSM Applicable Or Not-------Deepak(18May15)
                Response.Write("<input type='hidden' id='hdIsGSM' name='hdIsGSM' value='" & Val(dtHdr.Rows(0).Item("IsGSMApplicable")) & "' />")

                Response.Write("&nbsp;<sup id='supItemMsg' class='ErrorMessage'>" & IIf(Trim(dtHdr.Rows(0).Item("ItemID")) = "" And Trim(dtHdr.Rows(0).Item("ItemRef")) <> "", "New", "&nbsp;") & "</sup>")
                Response.Write("</td>")

                ' Color & Size
                Response.Write("<td nowrap width='46%' colspan='4' class='BorderRightSilver BorderTop'>")
                If intMode > 0 And Trim(strChallanDtlID) = "" Then
                    ' Size
                    Response.Write("<span id='trSizeGroup' " & IIf(dtHdr.Rows(0).Item("IsSize") > 0 And Trim(strChallanDtlID) = "" And Trim(dtHdr.Rows(0).Item("ItemID")) = "", "", "style='visibility:hidden'") & ">")
                    Response.Write("&nbsp;&nbsp;&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "025" & Chr(34) & ")' class='questions'>Size Group</a>:&nbsp;")
                    Response.Write(FrontObject.FillHTMLComboGenDef("cboSizeGroup", "025", dtHdr.Rows(0).Item("SizeGroupID"), True, "SizeGroupSelected()", , , , , "120px"))
                    'Response.Write("<select id='cboSizeGroup' name='cboSizeGroup' onchange='SizeGroupSelected()' class='InputBorder questions' style='width:120px;'></select>")
                    Response.Write("</span>")
                End If
                Response.Write("&nbsp;</td>")
                Response.Write("</tr>")
              
            End If

            ' ------------------------------------------------------------------

            ' -- Item Description ----------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap width='5%' valign='top' class='BorderLeftSilver BorderRight BorderTop BorderBottomSilver questext'>&nbsp;Description&nbsp;</td>")
            Response.Write("<td nowrap width='95%' colspan='5' class='BorderRightSilver BorderTop BorderBottomSilver questext'>")
            If intMode > 0 And Trim(strChallanDtlID) = "" Then
                Response.Write("<textarea id='txtItemDescr' name='txtItemDescr'  " & CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Enter Description") & " " _
                    & " rows='3' cols='108' class='InputBorder questext' style='width:100%; " _
                    & " " & IIf(intMode > 0 And Trim(strChallanDtlID) = "" And Trim(dtHdr.Rows(0).Item("ItemID")) = "", "", " readOnly ") & " " _
                    & " onblur='javascript:CheckTextAreaLength(this,255)' TabIndex='35'>" _
                    & Replace(Replace(Replace(dtHdr.Rows(0).Item("ItemDescr"), "'", "&#39;"), Chr(10), ""), Chr(13), "") & "</textarea>")
            Else
                Response.Write("" & Replace(Replace(Replace(dtHdr.Rows(0).Item("ItemDescr"), "'", "&#39;"), Chr(10), ""), Chr(13), "<br />") & "")
            End If
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------
            ' =====================================================================================================

            ' =========== Qty =====================================================================================
            Dim blnItemSelected As Boolean
            blnItemSelected = Trim(dtHdr.Rows(0).Item("ItemID")) <> "" Or Trim(dtHdr.Rows(0).Item("ItemRef")) <> ""
            'Response.Write("<tr class ='BorderLeftSilver BorderRightSilver BorderBottomSilver questext'><td  width='100%' colspan='6'>")
            'Response.Write("<table id='trStockValues' name='trStockValues'  " & IIf(blnItemSelected, "", "style='visibility:hidden'") & " width='100%' cellspacing='0' cellpadding='2' border='0'>")
            Response.Write("<tr id='trStockValues' name='trStockValues'  " & IIf(blnItemSelected, "", "style='visibility:hidden'") & ">")
            Response.Write("<td id='tdQty' name='tdQty' nowrap width='96%' rowspan='2' colspan='4' valign='top' align='center' class='BorderLeftSilver BorderBottomSilver BorderRight FourPX' >")
            Response.Write("<table id='StockTransaction_Table' name='StockTransaction_Table' width='100%' cellspacing='0' cellpadding='2' border='0'></table><br />")
            'Response.Write("<table class='MultiListItem' name='tblItem' id='tblItem' onload='FormatStockValues(2)' width='100%' cellpadding='2' cellspacing='0' font='Arial' border='1' bordercolor='silver'></table>")
            Response.Write("</td>")
            Response.Write("<td id='tdQtyBtn' name='tdQtyBtn' nowrap width='5%' colspan='2' valign='top' align='right' class='BorderRightSilver FourPX' >&nbsp;")
            Response.Write("<input id='btnAddItemRow' name='btnAddItemRow' class='InputButtonBorder XXSmall' style='width: 60px; height: 22px' onclick='javascript:AddStockValueRows()' type='button' value='Add'/>")
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr id='trStockValuesSave' name='trStockValuesSave'  " & IIf(blnItemSelected, "", "style='visibility:hidden'") & ">")
            Response.Write("<td nowrap width='5%' colspan='2' valign='bottom' align='right' class='BorderBottomSilver BorderRightSilver'>&nbsp;")
            If btnUpdate.Visible And intMode > 0 Then
                Response.Write("<input name='btnSaveMe' id='btnSaveMe' class='InputButtonBorder XXSmall' style='width: 60px; height: 22px' onclick='javascript:CallSubmit()' type='button' value='Save' />")
            End If
            Response.Write("</td>")
            Response.Write("</tr>")
            'Response.Write("</table>")
            'Response.Write("</td></tr>")

            ' ------------------------------------------------------------------

            ' Response.Write("<tr><td colspan='5' align='right' class='FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub
#End Region

#Region " Display Item Grid "
        Public Sub DisplayStockValuesInEditMode()
            Dim intItSzLoop, intSzLoop As Integer
            Dim strRowKey, strRowKey2, strValueID, strValueDs, arrSz(), strSizeString As String
            Dim drSz() As DataRow
            Dim dblStockInHand As Double

            strSizeString = GetSizeString(dtHdr.Rows(0).Item("SizeGroupID"))
            arrSz = strSizeString.Split("~")(0).Split("|")

            Response.Write("var jAutoHide='';" & vbNewLine)
            Response.Write("jAutoHide += (document.Form1.chkcolor != null && document.Form1.chkcolor.checked) ? '1' : '0';" & vbNewLine)
            Response.Write("jAutoHide += (document.Form1.chkrate != null && document.Form1.chkrate.checked) ? '1' : '0';" & vbNewLine)
            Response.Write("jAutoHide += (document.Form1.chkexpirydate != null && document.Form1.chkexpirydate.checked) ? '1' : '0';" & vbNewLine)
            Response.Write("jAutoHide += (document.Form1.chkstockdate != null && document.Form1.chkstockdate.checked) ? '1' : '0';" & vbNewLine)

            ' ===== Put Details =======================================================================================
            intItSzLoop = 0
            While intItSzLoop < dtItem.Rows.Count
                ' -- Build Row Key -------------------------------------------------
                strRowKey = Replace(dtItem.Rows(intItSzLoop).Item("ColorDescr"), "'", "&#039;") _
                        & "~" & dtItem.Rows(intItSzLoop).Item("ColorID") _
                    & "|" & Format(dtItem.Rows(intItSzLoop).Item("Rate"), "0.00##") _
                    & "|" & CommonFxn.DateCheck.DateToString(dtItem.Rows(intItSzLoop).Item("ExpiryDt"), intDtFormat) _
                    & "|" & CommonFxn.DateCheck.DateToString(dtItem.Rows(intItSzLoop).Item("StockDt"), intDtFormat) _
                    & "|" & "" _
                        & "~" & dtItem.Rows(intItSzLoop).Item("ChallanID") _
                        & "~" & Replace(dtItem.Rows(intItSzLoop).Item("ChallanNo"), "'", "&#039;") _
                        & "~" & CommonFxn.DateCheck.DateToString(dtItem.Rows(intItSzLoop).Item("ChallanDt"), intDtFormat) _
                        & "~" & Replace(dtItem.Rows(intItSzLoop).Item("ChallanRefNo"), "'", "&#039;") _
                        & "~" & CommonFxn.DateCheck.DateToString(dtItem.Rows(intItSzLoop).Item("ChallanRefDt"), intDtFormat)
                ' ------------------------------------------------------------------

                ' -- Fetch Size wise Quantities ------------------------------------
                strValueDs = Format(intItSzLoop + 1, "0") & "|" & strRowKey
                For intSzLoop = 0 To arrSz.Length - 1

                    strRowKey2 = " SizeID = '" & Trim(arrSz(intSzLoop)) & "' " _
                        & " And ColorID = '" & Trim(dtItem.Rows(intItSzLoop).Item("ColorID")) & "' " _
                        & " And Rate = " & dtItem.Rows(intItSzLoop).Item("Rate") & " " _
                        & " And intExpiryDt = " & dtItem.Rows(intItSzLoop).Item("intExpiryDt") & " " _
                        & " And intStockDt = " & dtItem.Rows(intItSzLoop).Item("intStockDt") & " "
                    drSz = dtItem.Select(strRowKey2)
                    dblStockInHand = 0
                    If intMode > 0 And Val(strTrxTypeID) = 26 Then
                        dblStockInHand = POFxn.GetStockInHand(dtHdr.Rows(0).Item("StoreID"), dtHdr.Rows(0).Item("CompanyID"), _
                            dtHdr.Rows(0).Item("FinYearID"), CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("StockDt"), intDtFormat), _
                            dtHdr.Rows(0).Item("ItemID"), dtHdr.Rows(0).Item("IsColor"), _
                            dtHdr.Rows(0).Item("IsSize"), dtHdr.Rows(0).Item("IsExpiry"), _
                            dtItem.Rows(intItSzLoop).Item("ColorID"), CommonFxn.DateCheck.DateToString(dtItem.Rows(intItSzLoop).Item("ExpiryDt"), _
                            intDtFormat), arrSz(intSzLoop))
                    End If
                    If drSz.Length > 0 Then
                        strValueDs &= "|" & drSz(0).Item("pRowID") & "~" & Trim(arrSz(intSzLoop)) _
                            & "~" & Format(IIf(dblStockInHand > 0, dblStockInHand, drSz(0).Item("StockQty")), "0.##") _
                            & "~" & Format(IIf(Val(strTrxTypeID) <> 86, drSz(0).Item("Qty"), drSz(0).Item("PhysicalStockQty")), "0.##") _
                            & "~" & Format(IIf(Val(strTrxTypeID) <> 86, drSz(0).Item("PhysicalQty"), IIf(drSz(0).Item("recType") = "O", drSz(0).Item("Qty"), 0)), "0.##") _
                            & "~" & Format(IIf(Val(strTrxTypeID) <> 86, drSz(0).Item("AcceptedQty"), IIf(drSz(0).Item("recType") = "I", drSz(0).Item("Qty"), 0)), "0.##") _
                            & "~" & IIf(Val(strTrxTypeID) = 12, drSz(0).Item("POItemDtlID"), drSz(0).Item("ChallanDtlID"))
                    Else : strValueDs &= "|New" & Format(intItSzLoop + 1, "0") & Trim(arrSz(intSzLoop)) _
                                & "~" & Trim(arrSz(intSzLoop)) _
                                & "~" & Format(dblStockInHand, "0.##") _
                                & "~0~0~0~"
                    End If
                Next
                ' ------------------------------------------------------------------

                ' -- Add Row to Grid -----------------------------------------------
                strValueID = Trim(dtItem.Rows(intItSzLoop).Item("pRowID"))
                If Trim(strValueID) = "" Then strValueID = "New" & Format(intItSzLoop + 1, "0")

                Response.Write("tblItem.addItem('" & Replace(strValueDs, "'", "&#039;") & "', '" & strValueID & "', " _
                    & " " & intMode & ", " & intDtFormat & ", " _
                    & " getNumeric(document.Form1.hdItemColor.value), " _
                    & " getNumeric(document.Form1.hdItemExpiry.value), " _
                    & " " & Val(strTrxTypeID) & ", " _
                    & " " & dtHdr.Rows(0).Item("Status") & ", " _
                    & "" & IIf(blnShowStockInHand, "true", "false") & ", " _
                    & "" & IIf(blnAutoPhysicalQty, "true", "false") & ", " _
                    & "" & IIf(blnAutoAcceptedQty, "true", "false") & ", " _
                    & "'" & Replace(strSizeString, "'", "&#039;") & "', jAutoHide);" & vbNewLine)

                ' ------------------------------------------------------------------

                ' -- Skip Records for the Row Key ----------------------------------
                Do While intItSzLoop < dtItem.Rows.Count
                    strRowKey2 = Replace(dtItem.Rows(intItSzLoop).Item("ColorDescr"), "'", "&#039;") _
                            & "~" & dtItem.Rows(intItSzLoop).Item("ColorID") _
                        & "|" & Format(dtItem.Rows(intItSzLoop).Item("Rate"), "0.00##") _
                        & "|" & CommonFxn.DateCheck.DateToString(dtItem.Rows(intItSzLoop).Item("ExpiryDt"), intDtFormat) _
                        & "|" & CommonFxn.DateCheck.DateToString(dtItem.Rows(intItSzLoop).Item("StockDt"), intDtFormat) _
                        & "|" & "" _
                            & "~" & dtItem.Rows(intItSzLoop).Item("ChallanID") _
                            & "~" & Replace(dtItem.Rows(intItSzLoop).Item("ChallanNo"), "'", "&#039;") _
                            & "~" & CommonFxn.DateCheck.DateToString(dtItem.Rows(intItSzLoop).Item("ChallanDt"), intDtFormat) _
                            & "~" & Replace(dtItem.Rows(intItSzLoop).Item("ChallanRefNo"), "'", "&#039;") _
                            & "~" & CommonFxn.DateCheck.DateToString(dtItem.Rows(intItSzLoop).Item("ChallanRefDt"), intDtFormat)
                    If strRowKey2 <> strRowKey Then Exit Do
                    intItSzLoop += 1
                Loop
                ' ------------------------------------------------------------------
            End While
            ' ===== End - Put Details =================================================================================
        End Sub
        ''====================Change By Vinay Rai for caption of all Trnx type========================

        Public Sub DisplayStockValuesColumnHeading()

            Response.Write("tblItem.clear();" & vbNewLine)

            Dim strValue As String
            strValue = ""
            ' -- Left Columns --------------------------------------------------
            ' Sr No.
            Response.Write("var jColHead='&nbsp;', jQtyString='', jSizeString='', jAutoHide='0';" & vbNewLine)

            If Val(strTrxTypeID) = 12 Then          ' Receipt from Production
                Response.Write("jColHead += '|PO No.|Item Ref';" & vbNewLine)
                Response.Write("jAutoHide += '00';" & vbNewLine)
            ElseIf Val(strTrxTypeID) = 36 Then      ' Return to Vendor/Supplier
                Response.Write("jColHead += '|" & Trim(Replace(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~41~41"), "'", "")) & "|" & IIf(Val(strMaterialType) = 1, "Vendor", "Supplier") & "Challan No.';" & vbNewLine)
                Response.Write("jAutoHide += '00';" & vbNewLine)
            ElseIf (Val(strTrxTypeID) = 33 Or Val(strTrxTypeID) = 34) Then      ' Return to Processor/Jobworker
                Response.Write("jColHead += '|" & Trim(Replace(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~41~41"), "'", "")) & "|" & IIf(Val(strTrxTypeID) = 33, "Processor", "Jobworker") & "Challan No.';" & vbNewLine)
                Response.Write("jAutoHide += '00';" & vbNewLine)
            End If


            ' Color
            Response.Write("if(getNumeric(document.Form1.hdItemColor.value) == 1) {" & vbNewLine)
            Response.Write("jColHead += '|Color';" & vbNewLine)
            ' Response.Write("jColHead += '|<a href=javascript:jsCallMasterForm(""010"","""") class=questions>Color</a>';" & vbNewLine)
            Response.Write("jAutoHide += '" & IIf(InStr("__12__31__33__34__36__46__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0, "0", IIf(FrontObject.IsDataSingle(dtItem, "ColorID", "C"), "2", "1")) & "';" & vbNewLine)
            Response.Write("}" & vbNewLine)

            ' Rate
            If InStr("__11__12__81__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then
                Response.Write("jColHead += '|Rate';" & vbNewLine)
                Response.Write("jAutoHide += '" & IIf(InStr("__12__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0, "0", IIf(FrontObject.IsDataSingle(dtItem, "Rate", "N"), "2", "1")) & "';" & vbNewLine)
                ' Response.Write("jAutoHide += '" & IIf(FrontObject.IsDataSingle(dtItem, "Rate", "N"), "2", "1") & "';" & vbNewLine)
            End If

            ' Expiry Date
            Response.Write("if(getNumeric(document.Form1.hdItemExpiry.value) == 1) {" & vbNewLine)
            Response.Write("jColHead += '|Expiry Date';" & vbNewLine)
            Response.Write("jAutoHide += '" & IIf(InStr("__12__31__33__34__36__46__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0, "0", IIf(FrontObject.IsDataSingle(dtItem, "intExpiryDt", "N"), "2", "1")) & "';" & vbNewLine)
            Response.Write("}" & vbNewLine)

            ' Stock Date
            If Val(strTrxTypeID) = 81 Then
                Response.Write("jColHead += '|Stock Date';" & vbNewLine)
                Response.Write("jAutoHide += '" & IIf(FrontObject.IsDataSingle(dtItem, "intStockDt", "N"), "2", "1") & "';" & vbNewLine)
            End If
            ' ------------------------------------------------------------------

            ' -- Size Strng ----------------------------------------------------
            Response.Write("if(document.Form1.hdSizeString != null) jSizeString += document.Form1.hdSizeString.value;" & vbNewLine)
            ' ------------------------------------------------------------------

            ' -- Qty String ----------------------------------------------------
            strValue = ""
            ' Stock in-hand
            If blnShowStockInHand Then strValue &= "Stock<br />in-hand"

            strValue &= IIf(Trim(strValue) = "", "", "|") & POFxn.GetChallanQtyCaption(strTrxTypeID)

            If (InStr("__11__13__14__31__33__34__36__46__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0) _
                    Or (Val(strTrxTypeID) = 86 And dtHdr.Rows(0).Item("Status") = 65) Then
                strValue &= IIf(blnAutoPhysicalQty, ", ", "|") & POFxn.GetChallanQtyCaption(strTrxTypeID, 1)
            End If
            If (InStr("__11__13__14__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0) Or (Val(strTrxTypeID) = 86 And dtHdr.Rows(0).Item("Status") = 65) Then strValue &= IIf(blnAutoAcceptedQty, ", ", "|") & POFxn.GetChallanQtyCaption(strTrxTypeID, 2)
            Response.Write("jQtyString = '" & Replace(strValue, "'", "&#39;") & "';" & vbNewLine)
            ' ------------------------------------------------------------------
            Response.Write("tblItem.setHeading(jColHead, jQtyString, jSizeString, jAutoHide, " & intMode & ");" & vbNewLine)

            ' -- Set Add Button ------------------------------------------------
            'Response.Write("if(document.Form1.btnAddItemRow != null) {" & vbNewLine)
            'Response.Write("var ShowButton=false;" & vbNewLine)
            'If InStr("__11__12__36__81__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 And intMode > 0 Then
            '    Response.Write("ShowButton = true;" & vbNewLine)
            'ElseIf InStr("__26__86__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 And intMode > 0 Then
            '    Response.Write("ShowButton = (getNumeric(document.Form1.hdItemColor.value) == 1) || (getNumeric(document.Form1.hdItemExpiry.value) == 1);" & vbNewLine)
            'End If
            'Response.Write("document.Form1.btnAddItemRow.style.visibility = (ShowButton ? '' : 'hidden');" & vbNewLine)
            'Response.Write("}" & vbNewLine)
            ' ------------------------------------------------------------------
        End Sub


#End Region

#Region " AJAX Support Functions "
        Public Function LoadJSComboValue() As String
            If Trim(strChallanDtlID) <> "" Then Return ""
            Dim strQry, strFxName As String
            Dim dsCombo As DataSet

            ' =========== Load Combo Data =========================================================================
            ' -- Size Group -----------------------------------------------------------------------
            strQry = " Select pGenRowID, MainDescr " & _
                " From GenMst Where GenID = '025' And recEnable = 1 " & _
                " Order By MainDescr "
            ' -------------------------------------------------------------------------------------
            dsCombo = CommonFxn.GetData(strQry)
            ' =====================================================================================================

            ' =========== Fill Combo Data =========================================================================
            strFxName = FrontObject.FillDropDownJS(dsCombo.Tables(0), "cboSizeGroup", "hdSizeGroup", "document.Form1.", True)
            ' =====================================================================================================

            Return strFxName
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetItemDetails(ByVal strItemCode As String, ByVal strChallanRowID As String, Optional ByVal intCodeType As Int16 = 0) As String
            Dim strQry, strItemString, strChallanDtlID As String
            Dim dsItem As DataSet

            strQry = ""

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            If Trim(strItemCode) = "" Then Return ""

            '-- Load Item ---------------------------------------------------
            strQry = " Select gdProd.pGenRowID As ProdID, gdProd.MainDescr As ProdDescr, " & _
                " gdProd.NumVal2 as IsColor, gdProd.NumVal3 as IsSize, gdProd.NumVal4 as IsExpiry, " & _
                " itm.pRowID As ItemID, itm.ItemNo, itm.IntroCode As ItemRef, " & _
                " ISNULL(itm.SizeGroupID,'') As SizeGroupID, itm.ItemDescr,0 As IsGSM " & _
                " From Itemmst itm " & _
                " Left Join GenMst gdProd on gdProd.pGenRowID = itm.ProdID And gdProd.GenID = '035' " & _
                " Where 1=1 "
            If intCodeType > 0 Then
                strQry &= " And (itm.IntroCode = '" & Replace(strItemCode, "'", "''") & "'   " & _
                    " Or itm.ItemNo = '" & Replace(strItemCode, "'", "''") & "' " & _
                    " Or itm.ItemNo = '" & Replace(FrontObject.PadZeros(strItemCode, 2), "'", "''") & "' " & _
                    " ) "
            Else
                strQry &= " And (itm.pRowID = '" & Replace(strItemCode, "'", "''") & "') "
            End If


            dsItem = CommonFxn.GetData(strQry)
            If dsItem.Tables(0).Rows.Count < 1 Then Return ""
            ' ---------------------------------------------------------------

            '-- Check If Item already added to Challan ----------------------
            strChallanDtlID = FrontObject.RetrieveInfo("ChallanDtl", " ChallanHdrID = '" & Trim(strChallanRowID) & "' And ItemID = '" & Trim(dsItem.Tables(0).Rows(0).Item("ItemID")) & "'", "pRowID")
            ' ---------------------------------------------------------------

            '-- Build Item String -------------------------------------------
            If Trim(dsItem.Tables(0).Rows(0).Item("ItemRef")) <> "" _
                    And Trim(dsItem.Tables(0).Rows(0).Item("ItemRef")) = Trim(strItemCode) Then
                strItemString = Trim(dsItem.Tables(0).Rows(0).Item("ItemRef"))
            Else
                strItemString = Trim(dsItem.Tables(0).Rows(0).Item("ItemRef"))
                ' strItemString = FrontObject.removeZeros(dsItem.Tables(0).Rows(0).Item("ItemNo"), 2)
            End If

            strItemString = Trim(dsItem.Tables(0).Rows(0).Item("ItemID")) _
                & "|" & strItemString _
                & "|" & Trim(dsItem.Tables(0).Rows(0).Item("ItemDescr")) _
                & "|" & Trim(dsItem.Tables(0).Rows(0).Item("ProdID")) _
                & "|" & Trim(dsItem.Tables(0).Rows(0).Item("ProdDescr")) _
                & "|" & Format(dsItem.Tables(0).Rows(0).Item("IsColor"), "0") _
                & "|" & Format(dsItem.Tables(0).Rows(0).Item("IsSize"), "0") _
                & "|" & Format(dsItem.Tables(0).Rows(0).Item("IsExpiry"), "0") _
                & "|" & Trim(dsItem.Tables(0).Rows(0).Item("SizeGroupID")) _
                & "|" & Trim(strChallanDtlID) _
                & "|" & Format(dsItem.Tables(0).Rows(0).Item("IsGSM"), "0") _
            ' ---------------------------------------------------------------

            Return strItemString
        End Function
        '--------------Added By VInay rai to get material Detail on selection---------------

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetMaterialDetails(ByVal strItemCode As String, ByVal strChallanRowID As String, Optional ByVal intCodeType As Int16 = 0, Optional ByVal sTrxType As Int16 = 0) As String
            Dim strQry, strItemString, strChallanDtlID As String
            Dim dsItem As DataSet

            strQry = ""

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            If Trim(strItemCode) = "" Then Return ""

            '-- Load Material ---------------------------------------------------

            strQry = "select sys.genid ProdID,sys.maindescr as ProdDescr,mMSt.numVal1 as IsColor," & _
                " mMSt.numVal2 as IsSize,0 as IsExpiry,mMSt.pRowID as ItemID,mMst.ItemNo as ItemNo," & _
                " mMst.ItemNo as ItemRef,'' as SizeGroupID,mMst.ItemDescr,mMSt.ItemTypeId,mMSt.CategoryID,Isnull(mMSt.numVal5,0) As IsGSM from " & _
                " vwMaterialmst mMSt Inner join SysData22 Sys On Sys.GenID = '03' " & _
                " And Sys.MainID = mMSt.ItemTypeiD" & _
                " Where 1=1  And mMst.pRowID = '" & Replace(strItemCode, "'", "''") & "'"


            dsItem = CommonFxn.GetData(strQry)
            If dsItem.Tables(0).Rows.Count < 1 Then Return ""
            ' ---------------------------------------------------------------

            '-- Check If Item already added to Challan ----------------------
            strChallanDtlID = FrontObject.RetrieveInfo("ChallanDtl", " ChallanHdrID = '" & Trim(strChallanRowID) & "' And ItemID = '" & Trim(dsItem.Tables(0).Rows(0).Item("ItemID")) & "'", "pRowID")
            ' ---------------------------------------------------------------

            '-- Build Item String -------------------------------------------
            If Trim(dsItem.Tables(0).Rows(0).Item("ItemRef")) <> "" _
                    And Trim(dsItem.Tables(0).Rows(0).Item("ItemRef")) = Trim(strItemCode) Then
                strItemString = Trim(dsItem.Tables(0).Rows(0).Item("ItemRef"))
            Else
                strItemString = Trim(dsItem.Tables(0).Rows(0).Item("ItemRef"))
                ' strItemString = FrontObject.removeZeros(dsItem.Tables(0).Rows(0).Item("ItemNo"), 2)
            End If

            ' Following condition is added to support addition of same material multiple times - for different color OR size
            If sTrxType = 13 Or sTrxType = 33 Or sTrxType = 24 Then
                strChallanDtlID = ""
            End If

            strItemString = Trim(dsItem.Tables(0).Rows(0).Item("ItemID")) _
                & "|" & strItemString _
                & "|" & Trim(dsItem.Tables(0).Rows(0).Item("ItemDescr")) _
                & "|" & Trim(dsItem.Tables(0).Rows(0).Item("ProdID")) _
                & "|" & Trim(dsItem.Tables(0).Rows(0).Item("ProdDescr")) _
                & "|" & Format(dsItem.Tables(0).Rows(0).Item("IsColor"), "0") _
                & "|" & Format(dsItem.Tables(0).Rows(0).Item("IsSize"), "0") _
                & "|" & Format(dsItem.Tables(0).Rows(0).Item("IsExpiry"), "0") _
                & "|" & Trim(dsItem.Tables(0).Rows(0).Item("SizeGroupID")) _
                & "|" & Trim(strChallanDtlID) _
                & "|" & IIf(Val(sTrxType) = 13, Trim(dsItem.Tables(0).Rows(0).Item("IsGSM")), "0")
            ' ---------------------------------------------------------------

            Return strItemString
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetColorID(ByVal strColorDescr As String) As String
            FrontObject = New FrontCommon(HttpContext.Current.Session("CommonFxn"))
            GetColorID = FrontObject.MapGenDef("010", strColorDescr)
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetSizeString(ByVal strSzGrpID As String) As String
            Dim i As Integer
            Dim strQry, strSzStringDs, strSzStringID As String
            Dim dsSz As DataSet

            If Trim(strSzGrpID) = "" Then Return ""

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            ' ----- Load Size Grid ---------------------------------------------
            strQry = " Select pRowID As SizeID, SizeGroupDescr As SizeDescr " & _
                " From GenSizeGroupMst " & _
                " Where GenRowID = '" & Trim(strSzGrpID) & "' " & _
                " Order by SeqNo "
            dsSz = CommonFxn.GetData(strQry)
            ' ------------------------------------------------------------------

            ' ----- Build Size String ------------------------------------------
            strSzStringDs = "" : strSzStringID = ""
            For i = 0 To dsSz.Tables(0).Rows.Count - 1
                strSzStringDs &= IIf(Trim(strSzStringDs) = "", "", "|") & dsSz.Tables(0).Rows(i).Item("SizeDescr")
                strSzStringID &= IIf(Trim(strSzStringID) = "", "", "|") & dsSz.Tables(0).Rows(i).Item("SizeID")
            Next
            ' ---------------------------------------------------------------
            Return strSzStringID & "~" & strSzStringDs
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetPOProducedDetailsForReceipt(ByVal strPOID As String, ByVal strItemID As String, ByVal strSizeString As String, ByVal intRowCount As Integer) As String
            Dim strQry, strItemString As String
            Dim dsItem As DataSet

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            '-- Load Item that thar is produced -----------------------------
            strQry = " Select POItemDtl.pRowID as POItemDtlID, POHdr.pRowID As POID, " & _
                " PO_No = (Case When ISNULL(POHdr.BuyerPONo,'') <> '' Then ISNULL(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) " & _
                "                   When ISNULL(POHdr.IIPONo,'') <> '' Then " & _
                "                           Substring(POHdr.IIPoNo,1,3) + Convert(varchar,Convert(int,Substring(POHdr.IIPoNo,4,7))) Else '' End), " & _
                " ISNULL(POHdr.BuyerPODt,POHdr.ReciptDate) As PO_Date, " & _
                " Item_Ref = (Case When ISNULL(POItemHdr.CustomerItemRef,'') <> '' Then ISNULL(POItemHdr.CustomerItemRef,'') " & _
                "                      When ISNULL(POItemHdr.ItemSet,'') <> '' Then ISNULL(POItemHdr.ItemSet,'') Else '' End), " & _
                " ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt) As Deliver_by, " & _
                " ISNULL(POItemDtl.ColorID,'') As ColorID, ISNULL(gdColor.MainDescr,'') As ColorDescr, " & _
                " ISNULL(POItemDtlSizeDtl.ItemSizeID,'') As SizeID, " & _
                " Convert(datetime, null) As StockDt, 0 As intStockDt, Convert(datetime, null) As ExpiryDt, 0 As intExpiryDt, " & _
                " POItemDtl.ProdCost As Rate, " & _
                " ISNULL(POItemDtlSizeDtl.ProdQty, POItemDtl.ProdQty) As Qty " & _
                " From POItemDtl " & _
                " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                " Left Join GenMst gdColor On gdColor.GenID = '010' And gdColor.pGenRowID = POItemDtl.ColorID " & _
                " Left Join POItemDtlSizeDtl on POItemDtlSizeDtl.POItemDtlID = POItemDtl.pRowID " & _
                " Where Convert(int, POHdr.POType) Between 21 And 30 And Convert(int, POHdr.Status) < 65 " & _
                " 	And POItemDtl.ProdQty > 0 And POItemDtl.pRowID " & _
                " not in (Select cRtnDtl.ChallanDtlID From ChallanDtl cRtnDtl " & _
                " 	Inner Join ChallanHdr cRtnHdr on cRtnHdr.pRowID = cRtnDtl.ChallanHdrID " & _
                " 	Where cRtnDtl.POItemDtlID = POItemDtl.pRowID And cRtnHdr.Status <> 50 ) " & _
                " And POHdr.pRowID = '" & Trim(strPOID) & "' And POItemDtl.ItemID = '" & Trim(strItemID) & "' " & _
                " Order by ColorID, Rate, POItemDtlID, SizeID "

            dsItem = CommonFxn.GetData(strQry)
            If dsItem.Tables(0).Rows.Count < 1 Then Return ""
            ' ---------------------------------------------------------------

            ' ===== Build Item String =================================================================================
            Dim intItSzLoop, intSzLoop As Integer
            Dim strRowKey, strRowKey2, strValueDs, arrSz() As String
            Dim drSz() As DataRow

            arrSz = strSizeString.Split("~")(0).Split("|")

            intItSzLoop = 0 : strItemString = ""
            While intItSzLoop < dsItem.Tables(0).Rows.Count
                ' -- Build Row Key -------------------------------------------------
                strRowKey = Replace(dsItem.Tables(0).Rows(intItSzLoop).Item("ColorDescr"), "'", "&#039;") _
                        & "~" & dsItem.Tables(0).Rows(intItSzLoop).Item("ColorID") _
                    & "|" & Format(dsItem.Tables(0).Rows(intItSzLoop).Item("Rate"), "0.00##") _
                    & "|" & "|" & "|" & "" & "|" & "" _
                        & "~" & dsItem.Tables(0).Rows(intItSzLoop).Item("POID") _
                        & "~" & Replace(dsItem.Tables(0).Rows(intItSzLoop).Item("PO_No"), "'", "&#039;") _
                        & "~" & CommonFxn.DateCheck.DateToString(dsItem.Tables(0).Rows(intItSzLoop).Item("PO_Date"), intDtFormat) _
                        & "~" & Replace(dsItem.Tables(0).Rows(intItSzLoop).Item("Item_Ref"), "'", "&#039;") _
                        & "~" & CommonFxn.DateCheck.DateToString(dsItem.Tables(0).Rows(intItSzLoop).Item("Deliver_by"), intDtFormat)
                ' ------------------------------------------------------------------

                ' -- Fetch Size wise Quantities ------------------------------------
                strValueDs = Format(intItSzLoop + intRowCount + 1, "0") & "|" & strRowKey
                For intSzLoop = 0 To arrSz.Length - 1

                    strRowKey2 = " SizeID = '" & Trim(arrSz(intSzLoop)) & "' " _
                        & " And ColorID = '" & Trim(dsItem.Tables(0).Rows(intItSzLoop).Item("ColorID")) & "' " _
                        & " And Rate = " & dsItem.Tables(0).Rows(intItSzLoop).Item("Rate") & " "
                    drSz = dsItem.Tables(0).Select(strRowKey2)
                    If drSz.Length > 0 Then
                        strValueDs &= "|New" & Format(intItSzLoop + intRowCount + 1, "0") & Trim(arrSz(intSzLoop)) _
                            & "~" & Trim(arrSz(intSzLoop)) _
                            & "~" & Format(0, "0.##") _
                            & "~" & Format(drSz(0).Item("Qty"), "0.##") _
                            & "~" & Format(drSz(0).Item("Qty"), "0.##") _
                            & "~" & Format(drSz(0).Item("Qty"), "0.##") _
                            & "~" & drSz(0).Item("POItemDtlID")
                    Else : strValueDs &= "|New" & Format(intItSzLoop + intRowCount + 1, "0") & Trim(arrSz(intSzLoop)) _
                                & "~" & Trim(arrSz(intSzLoop)) & "~0~0~0~0~"
                    End If
                Next
                ' ------------------------------------------------------------------

                ' -- Add Row to Grid -----------------------------------------------
                strItemString &= IIf(Trim(strItemString) = "", "", "!-!") & strValueDs
                ' ------------------------------------------------------------------

                ' -- Skip Records for the Row Key ----------------------------------
                Do While intItSzLoop < dsItem.Tables(0).Rows.Count
                    strRowKey2 = Replace(dsItem.Tables(0).Rows(intItSzLoop).Item("ColorDescr"), "'", "&#039;") _
                            & "~" & dsItem.Tables(0).Rows(intItSzLoop).Item("ColorID") _
                        & "|" & Format(dsItem.Tables(0).Rows(intItSzLoop).Item("Rate"), "0.00##") _
                        & "|" & "|" & "|" & "" & "|" & "" _
                            & "~" & dsItem.Tables(0).Rows(intItSzLoop).Item("POID") _
                            & "~" & Replace(dsItem.Tables(0).Rows(intItSzLoop).Item("PO_No"), "'", "&#039;") _
                            & "~" & CommonFxn.DateCheck.DateToString(dsItem.Tables(0).Rows(intItSzLoop).Item("PO_Date"), intDtFormat) _
                            & "~" & Replace(dsItem.Tables(0).Rows(intItSzLoop).Item("Item_Ref"), "'", "&#039;") _
                            & "~" & CommonFxn.DateCheck.DateToString(dsItem.Tables(0).Rows(intItSzLoop).Item("Deliver_by"), intDtFormat)
                    If strRowKey2 <> strRowKey Then Exit Do
                    intItSzLoop += 1
                Loop
                ' ------------------------------------------------------------------
            End While
            ' ===== End - Put Details =================================================================================

            Return strItemString
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetVendorChallanDetailsForReturn(ByVal strVendorChallanHdrID As String, ByVal strItemID As String, ByVal strSizeString As String, ByVal intRowCount As Integer) As String
            Dim strQry, strItemString, sMatType As String
            Dim dsItem As DataSet

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            '-- Load Item that can be returned ------------------------------
            strQry = " Select cDtl.pRowID, cHdr.pRowID As ChallanID, cHdr.ChallanNo, cHdr.StockDt As ChallanDt, " & _
                " ISNULL(cHdr.ChallanRefNo,'') As ChallanRefNo, cHdr.ChallanRefDt, " & _
                " ISNULL(cDtl.ColorID,'') As ColorID, ISNULL(gdColor.MainDescr,'') As ColorDescr, " & _
                " ISNULL(cDtl.SizeID,'') As SizeID, cDtl.Rate, cDtl.Remarks, " & _
                " cDtl.StockDt, ISNULL(DatePart(d,cDtl.StockDt) + (DatePart(m,cDtl.StockDt)*100) + (DatePart(yy,cDtl.StockDt)*1000),0) As intStockDt, " & _
                " cDtl.ExpiryDt, ISNULL(DatePart(d,cDtl.ExpiryDt) + (DatePart(m,cDtl.ExpiryDt)*100) + (DatePart(yy,cDtl.ExpiryDt)*1000),0) As intExpiryDt, " & _
                " (cDtl.PhysicalQty - cDtl.AcceptedQty) As Qty, cDtl.PhysicalQty, cDtl.AcceptedQty, cDtl.RejectedQty, cDtl.PhysicalStockQty, cDtl.StockQty, " & _
                " ISNULL(cDtl.ChallanDtlID,'') As ChallanDtlID, 0 As RemoveFlag, 0 as recDirty,Isnull(cHdr.Numval1,0) As sMatType " & _
                " From ChallanDtl cDtl Inner Join ChallanHdr cHdr on cHdr.pRowID = cDtl.ChallanHdrID " & _
                " Left Join GenMst gdColor On gdColor.GenID = '010' And gdColor.pGenRowID = cDtl.ColorID " & _
                " Where Convert(int, cHdr.TrxType) in (11,13,14,53,54) And cHdr.Status = 70 " & _
                "       And cDtl.PhysicalQty > cDtl.AcceptedQty " & _
                "       And cDtl.pRowID not in (Select cRtnDtl.ChallanDtlID From ChallanDtl cRtnDtl Where cRtnDtl.ChallanDtlID = cDtl.pRowID) " & _
                "       And cDtl.ChallanHdrID = '" & Trim(strVendorChallanHdrID) & "' " & _
                "       And cDtl.ItemID = '" & Trim(strItemID) & "' " & _
                " Order by ISNULL(cDtl.ColorID,''), cDtl.Rate, cDtl.StockDt, cDtl.ExpiryDt, ISNULL(cDtl.ChallanDtlID,''), cDtl.SizeID "
            dsItem = CommonFxn.GetData(strQry)
            If dsItem.Tables(0).Rows.Count < 1 Then Return ""
            ' ---------------------------------------------------------------

            ' ===== Build Item String =================================================================================
            Dim intItSzLoop, intSzLoop As Integer
            Dim strRowKey, strRowKey2, strValueDs, arrSz() As String
            Dim drSz() As DataRow

            arrSz = strSizeString.Split("~")(0).Split("|")

            intItSzLoop = 0 : strItemString = ""
            While intItSzLoop < dsItem.Tables(0).Rows.Count

                sMatType = dsItem.Tables(0).Rows(0).Item("sMatType") 'Toram Customization---By DK(14APR15)
                ' -- Build Row Key -------------------------------------------------
                strRowKey = Replace(dsItem.Tables(0).Rows(intItSzLoop).Item("ColorDescr"), "'", "&#039;") _
                        & "~" & dsItem.Tables(0).Rows(intItSzLoop).Item("ColorID") _
                    & "|" & Format(dsItem.Tables(0).Rows(intItSzLoop).Item("Rate"), "0.00##") _
                    & "|0" _
                    & "|" & CommonFxn.DateCheck.DateToString(dsItem.Tables(0).Rows(intItSzLoop).Item("ExpiryDt"), intDtFormat) _
                    & "|" & CommonFxn.DateCheck.DateToString(dsItem.Tables(0).Rows(intItSzLoop).Item("StockDt"), intDtFormat) _
                    & "|" & IIf(Val(sMatType) = 0, Trim(dsItem.Tables(0).Rows(intItSzLoop).Item("SizeID")), "") _
                    & "|" & "" _
                        & "~" & dsItem.Tables(0).Rows(intItSzLoop).Item("ChallanID") _
                        & "~" & Replace(dsItem.Tables(0).Rows(intItSzLoop).Item("ChallanNo"), "'", "&#039;") _
                        & "~" & CommonFxn.DateCheck.DateToString(dsItem.Tables(0).Rows(intItSzLoop).Item("ChallanDt"), intDtFormat) _
                        & "~" & Replace(dsItem.Tables(0).Rows(intItSzLoop).Item("ChallanRefNo"), "'", "&#039;") _
                        & "~" & CommonFxn.DateCheck.DateToString(dsItem.Tables(0).Rows(intItSzLoop).Item("ChallanRefDt"), intDtFormat)
                ' ------------------------------------------------------------------

                ' -- Fetch Size wise Quantities ------------------------------------
                strValueDs = Format(intItSzLoop + intRowCount + 1, "0") & "|" & strRowKey
                For intSzLoop = 0 To arrSz.Length - 1

                    strRowKey2 = " SizeID = '" & IIf(Val(sMatType) = 0, Trim(dsItem.Tables(0).Rows(intItSzLoop).Item("SizeID")), Trim(arrSz(intSzLoop))) & "' " _
                        & " And ColorID = '" & Trim(dsItem.Tables(0).Rows(intItSzLoop).Item("ColorID")) & "' " _
                        & " And Rate = " & dsItem.Tables(0).Rows(intItSzLoop).Item("Rate") & " " _
                        & " And intExpiryDt = " & dsItem.Tables(0).Rows(intItSzLoop).Item("intExpiryDt") & " " _
                        & " And intStockDt = " & dsItem.Tables(0).Rows(intItSzLoop).Item("intStockDt") & " "
                    drSz = dsItem.Tables(0).Select(strRowKey2)
                    If drSz.Length > 0 Then
                        strValueDs &= "|New" & Format(intItSzLoop + intRowCount + 1, "0") & Trim(arrSz(intSzLoop)) _
                            & "~" & Trim(arrSz(intSzLoop)) _
                            & "~" & Format(drSz(0).Item("StockQty"), "0.##") _
                            & "~" & Format(drSz(0).Item("Qty"), "0.##") _
                            & "~" & Format(drSz(0).Item("Qty"), "0.##") _
                            & "~" & Format(drSz(0).Item("Qty"), "0.##") _
                            & "~" & drSz(0).Item("pRowID")
                    Else : strValueDs &= "|New" & Format(intItSzLoop + intRowCount + 1, "0") & Trim(arrSz(intSzLoop)) _
                                & "~" & Trim(arrSz(intSzLoop)) & "~0~0~0~0~"
                    End If
                Next
                ' ------------------------------------------------------------------

                ' -- Add Row to Grid -----------------------------------------------
                strItemString &= IIf(Trim(strItemString) = "", "", "!-!") & strValueDs
                ' ------------------------------------------------------------------

                ' -- Skip Records for the Row Key ----------------------------------
                Do While intItSzLoop < dsItem.Tables(0).Rows.Count
                    strRowKey2 = Replace(dsItem.Tables(0).Rows(intItSzLoop).Item("ColorDescr"), "'", "&#039;") _
                            & "~" & dsItem.Tables(0).Rows(intItSzLoop).Item("ColorID") _
                        & "|" & Format(dsItem.Tables(0).Rows(intItSzLoop).Item("Rate"), "0.00##") _
                        & "|0" _
                        & "|" & CommonFxn.DateCheck.DateToString(dsItem.Tables(0).Rows(intItSzLoop).Item("ExpiryDt"), intDtFormat) _
                        & "|" & CommonFxn.DateCheck.DateToString(dsItem.Tables(0).Rows(intItSzLoop).Item("StockDt"), intDtFormat) _
                        & "|" & IIf(Val(sMatType) = 0, Trim(dsItem.Tables(0).Rows(intItSzLoop).Item("SizeID")), "") _
                        & "|" & "" _
                            & "~" & dsItem.Tables(0).Rows(intItSzLoop).Item("ChallanID") _
                            & "~" & Replace(dsItem.Tables(0).Rows(intItSzLoop).Item("ChallanNo"), "'", "&#039;") _
                            & "~" & CommonFxn.DateCheck.DateToString(dsItem.Tables(0).Rows(intItSzLoop).Item("ChallanDt"), intDtFormat) _
                            & "~" & Replace(dsItem.Tables(0).Rows(intItSzLoop).Item("ChallanRefNo"), "'", "&#039;") _
                            & "~" & CommonFxn.DateCheck.DateToString(dsItem.Tables(0).Rows(intItSzLoop).Item("ChallanRefDt"), intDtFormat)
                    If strRowKey2 <> strRowKey Then Exit Do
                    intItSzLoop += 1
                Loop
                ' ------------------------------------------------------------------
            End While
            ' ===== End - Put Details =================================================================================

            Return strItemString
        End Function
#End Region

#Region " Compute Stock in-hand "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function CalcStockInHand(ByVal strStoreID As String, ByVal strCompanyID As String, ByVal strFinYearID As String, ByVal strStockDt As String, ByVal strItemID As String, ByVal intIsColor As Int16, ByVal intIsSize As Int16, ByVal intIsExpiry As Int16, ByVal strColorID As String, ByVal dtExpiryDt As String, ByVal strSizeString As String, ByVal sMaterialType As String, Optional ByVal sMatWidth As String = "") As String
            Dim intSzLoop As Integer
            Dim strExpiryDt, strSizeStock, arrSizeIDs() As String
            Dim dblStockQty As Double

            ' -- Set Session Values --------------------------------------------
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            POFxn = New POClass(CommonFxn)
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            ' ------------------------------------------------------------------

            ' -- Initialize Valiables ------------------------------------------
            strExpiryDt = CommonFxn.DateCheck.DateToString(CommonFxn.DateCheck.GetStringToDate(dtExpiryDt, intDtFormat), intDtFormat)
            arrSizeIDs = strSizeString.Split("~")(0).Split("|")
            ' ------------------------------------------------------------------

            ' -- Get Stock-in-hand ---------------------------------------------
            strSizeStock = ""
            For intSzLoop = 0 To arrSizeIDs.Length - 1
                dblStockQty = POFxn.GetStockInHand(strStoreID, strCompanyID, strFinYearID, strStockDt, _
                    strItemID, intIsColor, intIsSize, intIsExpiry, strColorID, strExpiryDt, IIf(Val(strMaterialType) = 0, sMatWidth, arrSizeIDs(intSzLoop)), sMaterialType)
                strSizeStock &= IIf(Trim(strSizeStock) = "", "", "|") & Format(dblStockQty, "0.##")
                ' & arrSizeIDs(intSzLoop) & "~" & Format(dblStockQty, "0.##")
            Next
            ' ------------------------------------------------------------------

            Return strSizeStock
        End Function
#End Region


#End Region

#Region " Save Data "
        Private Sub BtnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim blnHdrDirty, blnItemDirty As Boolean
            Dim strValue, strMsg As String

            ' -- Get Data from Forms to DataTables ------------------------------------
            blnHdrDirty = GetItemHeader()
            blnItemDirty = GetItemDetails()
            ' -------------------------------------------------------------------------

            ' == Server Size Validation =================================================================================
            '' Check for duplicate item
            'If InStr("_13_", "_" & strTrxTypeID & "_") Then
            '    strQry = "Select pRowID From ChallanDtl Where ChallanHdrID = '" & Trim(strChallanHdrID) & "' " & _
            '        " And pRowID <> '" & Trim(strChallanDtlID) & "' " & _
            '        " And ItemId = '" & Trim(dtHdr.Rows(0).Item("ItemID")) & "' "
            '    If dtHdr.Rows(0).Item("IsSize") > 0 Then strQry &= " And SizeId = '" & Trim(dtItem.Rows(0).Item("SizeID")) & "' "
            '    If dtHdr.Rows(0).Item("IsColor") > 0 Then strQry &= " And ColorID = '" & Trim(dtItem.Rows(0).Item("ColorID")) & "' "
            '    Dim dsTemp As DataSet
            '    dsTemp = CommonFxn.GetData(strQry)
            '    If Not dsTemp Is Nothing AndAlso dsTemp.Tables.Count > 0 AndAlso dsTemp.Tables(0).Rows.Count > 0 Then
            '        ErrorCode2Msg("Duplicate Item not allowed." & IIf(dtHdr.Rows(0).Item("IsSize") > 0 OrElse dtHdr.Rows(0).Item("IsColor") > 0, " Please enter different color or size.", ""))
            '        Exit Sub
            '    End If
            'End If
            ' ===========================================================================================================

            ' == Save Data ==============================================================================================
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If

            ' -- Add a New Item and Color ---------------------------------------------
            If Trim(dtHdr.Rows(0).Item("ItemID")) = "" Then
                strValue = "" : strMsg = ""
                If Not POFxn.SaveItemMaster(dtHdr.Rows(0).Item("ProductID"), dtHdr.Rows(0).Item("ItemDescr"), dtHdr.Rows(0).Item("ItemRef"), dtHdr.Rows(0).Item("SizeGroupID"), strValue, strMsg) Then
                    ErrorCode2Msg(strMsg)
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    Exit Sub
                End If
                dtHdr.Rows(0).Item("ItemID") = strValue
            End If
            ' -------------------------------------------------------------------------

            ' -- Save Challan Item Details --------------------------------------------
            If blnItemDirty Then
                If Not SavaItemDetails() Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not Update Item Information!!")
                    Exit Sub
                End If
            End If
            ' -------------------------------------------------------------------------
            ' ===========================================================================================================
            CommonFxn.ExecuteQuery("Commit Tran")
            intSuccess = 1

            ' Close Window If View Mode = 2, i.e., Edit via Challan Entry
            If InStr("__26__31__46__86__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 _
                And dtHdr.Rows(0).Item("IsColor") < 1 And dtHdr.Rows(0).Item("IsSize") < 1 And dtHdr.Rows(0).Item("IsExpiry") < 1 Then
                intCloseMe = 1
            End If
            ErrorCode2Msg("")
            LoadData()
        End Sub
        Private Sub ErrorCode2Msg(Optional ByVal strErr As String = "")
            lblErrorMsg.Text = Trim(strErr)
            lblErrorMsg.Visible = Trim(strErr) <> ""
        End Sub

#Region " Save & Get Challan Item Details "
        Private Function SavaItemDetails() As Boolean
            Dim intLoop As Integer
            Dim strNewRowID, strValue As String
            Dim blnValidRecord As Boolean

            strNewRowID = ""
            For intLoop = 0 To dtItem.Rows.Count - 1

                blnValidRecord = (Val(strTrxTypeID) = 86 And (dtItem.Rows(intLoop).Item("PhysicalStockQty") + dtItem.Rows(intLoop).Item("StockQty")) > 0) _
                    Or (Val(strTrxTypeID) <> 86 And dtItem.Rows(intLoop).Item("Qty") > 0)

                If blnValidRecord And Trim(dtHdr.Rows(0).Item("IsColor")) > 0 _
                        And Trim(dtItem.Rows(intLoop).Item("ColorDescr")) <> "" And Trim(dtItem.Rows(intLoop).Item("ColorID")) = "" Then
                    strValue = ""
                    If Not FrontObject.SaveGenDef("010", "Color", Trim(dtItem.Rows(intLoop).Item("ColorDescr")), strValue) Then
                        Return False
                    End If
                    dtItem.Rows(intLoop).Item("ColorID") = strValue
                End If

                If Trim(dtItem.Rows(intLoop).Item("pRowID")) = "" Then        ' Insert
                    If blnValidRecord Then
                        strNewRowID = CommonFxn.GenerateNewID("ChallanDtl")
                        strQry = " Insert Into ChallanDtl( pRowID, LocID, ChallanHdrID, ItemID, UnitID, ColorID, SizeID, " & _
                            " Rate, ExpiryDt, StockDt, ChallanDtlID, POItemDtlID, " & _
                            " Qty, PhysicalQty, AcceptedQty, RejectedQty, PhysicalStockQty, StockQty,IsGSMApplicable,GSM, " & _
                            " Remarks, recType, recDirty, recEnable, recUser, recDt, recAddUser, recAddDt ) " & _
                            " values ( '" & Trim(strNewRowID) & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & Trim(strChallanHdrID) & "', '" & Trim(dtHdr.Rows(0).Item("ItemID")) & "', " & _
                            " " & IIf(Trim(dtHdr.Rows(0).Item("UnitID")) = "", "null", "'" & Trim(dtHdr.Rows(0).Item("UnitID")) & "'") & ", " & _
                            " " & IIf(Trim(dtItem.Rows(intLoop).Item("ColorID")) = "", "null", "'" & Trim(dtItem.Rows(intLoop).Item("ColorID")) & "'") & ", " & _
                            " " & IIf(Trim(dtItem.Rows(intLoop).Item("SizeID")) = "", "null", "'" & Trim(dtItem.Rows(intLoop).Item("SizeID")) & "'") & ", " & _
                            " " & _
                            " " & Val(dtItem.Rows(intLoop).Item("Rate")) & ", " & _
                            " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtItem.Rows(intLoop).Item("ExpiryDt"), intDtFormat), intDtFormat) & ", " & _
                            " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtItem.Rows(intLoop).Item("StockDt"), intDtFormat), intDtFormat) & ", " & _
                            " " & IIf(Trim(dtItem.Rows(intLoop).Item("ChallanDtlID")) = "", "null", "'" & Trim(dtItem.Rows(intLoop).Item("ChallanDtlID")) & "'") & ", " & _
                            " " & IIf(Trim(dtItem.Rows(intLoop).Item("POItemDtlID")) = "", "null", "'" & Trim(dtItem.Rows(intLoop).Item("POItemDtlID")) & "'") & ", " & _
                            " " & _
                            " " & Val(dtItem.Rows(intLoop).Item("Qty")) & ", " & _
                            " " & Val(dtItem.Rows(intLoop).Item("PhysicalQty")) & ", " & _
                            " " & Val(dtItem.Rows(intLoop).Item("AcceptedQty")) & ", " & _
                            " " & Val(dtItem.Rows(intLoop).Item("RejectedQty")) & ", " & _
                            " " & Val(dtItem.Rows(intLoop).Item("PhysicalStockQty")) & ", " & _
                            " " & Val(dtItem.Rows(intLoop).Item("StockQty")) & ", " & _
                            " " & Val(dtItem.Rows(intLoop).Item("IsGSMApplicable")) & ", " & _
                            " " & Val(dtItem.Rows(intLoop).Item("GSM")) & ", " & _
                            " '" & Replace(Trim(dtItem.Rows(intLoop).Item("Remarks")), "'", "&#39;") & "', " & _
                            " '" & IIf(InStr("__26__33__34__36__46__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0, "O", "I") & "', " & _
                            " 1, 1, '" & Trim(CommonFxn.User.ID) & "', getdate(), '" & Trim(CommonFxn.User.ID) & "', getdate()) "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    End If
                Else
                    If blnValidRecord Then      ' Update
                        strQry = " Update ChallanDtl set " & _
                            " UnitID = " & IIf(Trim(dtHdr.Rows(0).Item("UnitID")) = "", "null", "'" & Trim(dtHdr.Rows(0).Item("UnitID")) & "'") & ", " & _
                            " ColorID = " & IIf(Trim(dtItem.Rows(intLoop).Item("ColorID")) = "", "null", "'" & Trim(dtItem.Rows(intLoop).Item("ColorID")) & "'") & ", " & _
                            " SizeID = " & IIf(Trim(dtItem.Rows(intLoop).Item("SizeID")) = "", "null", "'" & Trim(dtItem.Rows(intLoop).Item("SizeID")) & "'") & ", " & _
                            " " & _
                            " Rate = " & Val(dtItem.Rows(intLoop).Item("Rate")) & ", " & _
                            " ExpiryDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtItem.Rows(intLoop).Item("ExpiryDt"), intDtFormat), intDtFormat) & ", " & _
                            " StockDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtItem.Rows(intLoop).Item("StockDt"), intDtFormat), intDtFormat) & ", " & _
                            " ChallanDtlID = " & IIf(Trim(dtItem.Rows(intLoop).Item("ChallanDtlID")) = "", "null", "'" & Trim(dtItem.Rows(intLoop).Item("ChallanDtlID")) & "'") & ", " & _
                            " POItemDtlID = " & IIf(Trim(dtItem.Rows(intLoop).Item("POItemDtlID")) = "", "null", "'" & Trim(dtItem.Rows(intLoop).Item("POItemDtlID")) & "'") & ", " & _
                            " " & _
                            " Qty = " & Val(dtItem.Rows(intLoop).Item("Qty")) & ", " & _
                            " PhysicalQty = " & Val(dtItem.Rows(intLoop).Item("PhysicalQty")) & ", " & _
                            " AcceptedQty = " & Val(dtItem.Rows(intLoop).Item("AcceptedQty")) & ", " & _
                            " RejectedQty = " & Val(dtItem.Rows(intLoop).Item("RejectedQty")) & ", " & _
                            " PhysicalStockQty = " & Val(dtItem.Rows(intLoop).Item("PhysicalStockQty")) & ", " & _
                            " StockQty = " & Val(dtItem.Rows(intLoop).Item("StockQty")) & ", " & _
                            " IsGSMApplicable = " & Val(dtItem.Rows(intLoop).Item("IsGSMApplicable")) & ", " & _
                            " GSM = " & Val(dtItem.Rows(intLoop).Item("GSM")) & ", " & _
                            " Remarks = '" & Replace(Trim(dtItem.Rows(intLoop).Item("Remarks")), "'", "&#39;") & "', " & _
                            " recType = '" & IIf(InStr("__26__33__34__36__46__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0, "O", "I") & "', " & _
                            " recDirty=1, recEnable=1, recUser='" & Trim(CommonFxn.User.ID) & "', recDt=getdate() " & _
                            " Where pRowID = '" & Trim(dtItem.Rows(intLoop).Item("pRowID")) & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    Else                        ' Delete
                        strQry = " Delete ChallanDtl " & _
                            " Where pRowID = '" & Trim(dtItem.Rows(intLoop).Item("pRowID")) & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    End If
                End If
            Next

            If Trim(strChallanDtlID) = "" And Trim(strNewRowID) <> "" Then strChallanDtlID = strNewRowID
            Return True
        End Function
        Private Function GetItemDetails() As Boolean
            Dim intItSzLoop As Integer
            Dim strTemp, arrTemp(), arrItRow() As String
            Dim dr(), Ndr As DataRow
            Dim dblQty, dblPhysicalQty, dblAcceptedQty, dblPhysicalStockQty, dblStockQty As Double

            strTemp = Request("hdQtyString")        ' jRowSep='|~!', jFldSep='!~|'

            If Trim(strTemp) = "" Then Return False
            arrTemp = Split(strTemp, "|~!")
            For intItSzLoop = 0 To arrTemp.Length - 1
                arrItRow = Split(arrTemp(intItSzLoop), "!~|")
                If arrItRow.Length < 17 Then ReDim Preserve arrItRow(16)

                dblStockQty = Val(arrItRow(12))

                dblQty = IIf(Val(strTrxTypeID) <> 86, Val(arrItRow(13)), 0)
                dblPhysicalStockQty = IIf(Val(strTrxTypeID) = 86, Val(arrItRow(13)), 0)

                dblPhysicalQty = Val(arrItRow(14))
                If InStr("__26__81__86__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Or blnAutoPhysicalQty Then dblPhysicalQty = dblQty

                dblAcceptedQty = Val(arrItRow(15))
                If InStr("__12__26__31__33__34__36__46__81__86__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Or blnAutoAcceptedQty Then dblAcceptedQty = dblPhysicalQty

                dr = dtItem.Select("pRowID = '" & Trim(arrItRow(0)) & "'")
                If dr.Length > 0 Then
                    dr(0).Item("ColorDescr") = Trim(arrItRow(1)) : dr(0).Item("ColorID") = Trim(arrItRow(2))
                    dr(0).Item("Rate") = Val(arrItRow(3))

                    dr(0).Item("ExpiryDt") = IIf(Trim(arrItRow(4)) = "", DBNull.Value, CommonFxn.DateCheck.GetNearestDate(arrItRow(4), intDtFormat))
                    dr(0).Item("intExpiryDt") = 0
                    If Not IsDBNull(dr(0).Item("ExpiryDt")) Then
                        dr(0).Item("intExpiryDt") = dr(0).Item("ExpiryDt").Day + (dr(0).Item("ExpiryDt").Month * 100) + (dr(0).Item("ExpiryDt").Year * 1000)
                    End If

                    dr(0).Item("StockDt") = IIf(Trim(arrItRow(5)) = "", DBNull.Value, CommonFxn.DateCheck.GetNearestDate(arrItRow(5), intDtFormat))
                    dr(0).Item("intStockDt") = 0
                    If Not IsDBNull(dr(0).Item("StockDt")) Then
                        dr(0).Item("intStockDt") = dr(0).Item("StockDt").Day + (dr(0).Item("StockDt").Month * 100) + (dr(0).Item("StockDt").Year * 1000)
                    End If

                    If Val(strTrxTypeID) = 12 Then
                        dr(0).Item("POItemDtlID") = Trim(arrItRow(16))
                    Else
                        dr(0).Item("ChallanDtlID") = Trim(arrItRow(16))
                    End If
                    dr(0).Item("ChallanID") = Trim(arrItRow(6))
                    dr(0).Item("ChallanNo") = Trim(arrItRow(7)) : dr(0).Item("ChallanRefNo") = Trim(arrItRow(9))
                    dr(0).Item("ChallanDt") = IIf(Trim(arrItRow(8)) = "", DBNull.Value, CommonFxn.DateCheck.GetNearestDate(arrItRow(8), intDtFormat))
                    dr(0).Item("ChallanDt") = IIf(Trim(arrItRow(10)) = "", DBNull.Value, CommonFxn.DateCheck.GetNearestDate(arrItRow(10), intDtFormat))


                    dr(0).Item("SizeID") = Trim(arrItRow(11))


                    dr(0).Item("StockQty") = dblStockQty : dr(0).Item("Qty") = dblQty
                    dr(0).Item("PhysicalQty") = dblPhysicalQty : dr(0).Item("AcceptedQty") = dblAcceptedQty
                    dr(0).Item("RejectedQty") = System.Math.Max(0, dblPhysicalQty - dblAcceptedQty)
                    dr(0).Item("PhysicalStockQty") = dblPhysicalStockQty

                    dr(0).Item("RemoveFlag") = 0 : dr(0).Item("recDirty") = 1

                    dr(0).Item("IsGSMApplicable") = Val(arrItRow(17))
                    dr(0).Item("GSM") = Val(arrItRow(18))

                    GetItemDetails = True

                ElseIf dblQty + dblPhysicalQty + dblAcceptedQty + dblPhysicalStockQty + dblStockQty > 0 Then
                    Ndr = dtItem.NewRow
                    Ndr.Item("pRowID") = ""
                    Ndr.Item("ColorDescr") = Trim(arrItRow(1)) : Ndr.Item("ColorID") = Trim(arrItRow(2))
                    Ndr.Item("Rate") = Val(arrItRow(3))

                    Ndr.Item("ExpiryDt") = IIf(Trim(arrItRow(4)) = "", DBNull.Value, CommonFxn.DateCheck.GetNearestDate(arrItRow(4), intDtFormat))
                    Ndr.Item("intExpiryDt") = 0
                    If Not IsDBNull(Ndr.Item("ExpiryDt")) Then
                        Ndr.Item("intExpiryDt") = Ndr.Item("ExpiryDt").Day + (Ndr.Item("ExpiryDt").Month * 100) + (Ndr.Item("ExpiryDt").Year * 1000)
                    End If

                    Ndr.Item("StockDt") = IIf(Trim(arrItRow(5)) = "", DBNull.Value, CommonFxn.DateCheck.GetNearestDate(arrItRow(5), intDtFormat))
                    Ndr.Item("intStockDt") = 0
                    If Not IsDBNull(Ndr.Item("StockDt")) Then
                        Ndr.Item("intStockDt") = Ndr.Item("StockDt").Day + (Ndr.Item("StockDt").Month * 100) + (Ndr.Item("StockDt").Year * 1000)
                    End If

                    Ndr.Item("POItemDtlID") = "" : Ndr.Item("ChallanDtlID") = ""
                    If Val(strTrxTypeID) = 12 Then
                        Ndr.Item("POItemDtlID") = Trim(arrItRow(16))
                    Else
                        Ndr.Item("ChallanDtlID") = Trim(arrItRow(16))
                    End If

                    Ndr.Item("ChallanID") = Trim(arrItRow(6))
                    Ndr.Item("ChallanNo") = Trim(arrItRow(7)) : Ndr.Item("ChallanRefNo") = Trim(arrItRow(9))
                    Ndr.Item("ChallanDt") = IIf(Trim(arrItRow(8)) = "", DBNull.Value, CommonFxn.DateCheck.GetNearestDate(arrItRow(8), intDtFormat))
                    Ndr.Item("ChallanDt") = IIf(Trim(arrItRow(10)) = "", DBNull.Value, CommonFxn.DateCheck.GetNearestDate(arrItRow(10), intDtFormat))

                    Ndr.Item("SizeID") = Trim(arrItRow(11))

                  

                    Ndr.Item("StockQty") = dblStockQty : Ndr.Item("Qty") = dblQty
                    Ndr.Item("PhysicalQty") = dblPhysicalQty : Ndr.Item("AcceptedQty") = dblAcceptedQty
                    Ndr.Item("RejectedQty") = System.Math.Max(0, dblPhysicalQty - dblAcceptedQty)
                    Ndr.Item("PhysicalStockQty") = dblPhysicalStockQty

                    Ndr.Item("Remarks") = ""

                    Ndr.Item("IsGSMApplicable") = Val(arrItRow(17))
                    Ndr.Item("GSM") = Val(arrItRow(18))

                    Ndr.Item("RemoveFlag") = 0 : Ndr.Item("recDirty") = 1


                    dtItem.Rows.Add(Ndr)
                    GetItemDetails = True
                End If
            Next
        End Function
#End Region

#Region " Get Item Header "
        Private Function GetItemHeader() As Boolean
            Dim blnDirty As Boolean
            blnDirty = False
            If Trim(strChallanDtlID) = "" Then
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ProductName", Trim(Request("hdProduct")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ProductID", Trim(Request("hdProductID")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "IsColor", Val(Request("hdItemColor")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "IsSize", Val(Request("hdItemSize")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "IsExpiry", Val(Request("hdItemExpiry")), blnDirty)

                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ItemID", Trim(Request("hdItemID")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ItemRef", Trim(Request("hdItemRef")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ItemNo", Trim(Request("hdItemRef")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ItemDescr", Trim(Request("txtItemDescr")), blnDirty)

                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SizeGroupID", Trim(Request("hdSizeGroup")), blnDirty)
            End If
            '----------------------------------------------------
            Return blnDirty
        End Function
#End Region

#End Region

#Region " Delete Item "
        Private Sub btnDelete_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnDelete.ServerClick

            If Not POFxn.RemoveStockTransactionDetail(strChallanHdrID, strChallanDtlID, True) Then
                ErrorCode2Msg("Could not delete the Item!")
                Exit Sub
            End If

            intSuccess = 1 : intCloseMe = 1
        End Sub
#End Region
#Region " Client Side Script "
        Protected Function BuildClientSideScript_StockTransaction() As String
            Dim strSomeScript As String
            Dim iLoop As Integer
            strSomeScript = ""

            ' ---------- Initiate JS ----------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("StockTransactionJS", "Scripts/StockTranxItemDetail.js")
            strSomeScript &= "StockTransaction_setVars(" & intMode & ", " & CommonFxn.User.ScreenType & ", " _
                        & " " & Val(strTrxTypeID) & ", " _
                        & " " & dtHdr.Rows(0).Item("Status") & ", " _
                        & " " & IIf(blnShowStockInHand, "true", "false") & ", " _
                        & " " & IIf(blnAutoPhysicalQty, "true", "false") & ", " _
                        & " " & IIf(blnAutoAcceptedQty, "true", "false") & ", '" & strTrxTypeDs & "'," & Val(strMaterialType) & ");" & vbNewLine
            ' ---------------------------------------------------------------------------------------------
            If Trim(strChallanDtlID) <> "" Then strSomeScript &= "StockTransaction_FormatStockValues(2)" & vbNewLine

            Return strSomeScript
        End Function
        Protected Function BuildClientSideScript_DisplayStockValuesColumnHeading() As String
            Dim strValue, strSomeScript As String
            strValue = "" : strSomeScript = ""
            ' -- Left Columns --------------------------------------------------
            ' Sr No.
            strSomeScript &= "var jColHead='&nbsp;', jQtyString='', jSizeString='', jAutoHide='0';" & vbNewLine

            If Val(strTrxTypeID) = 12 Then          ' Receipt from Production
                strSomeScript &= "jColHead += '|PO No.|Item Ref';" & vbNewLine
                strSomeScript &= "jAutoHide += '00';" & vbNewLine
            ElseIf Val(strTrxTypeID) = 36 Then      ' Return to Vendor/Supplier
                strSomeScript &= "jColHead += '|" & Trim(Replace(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~41~41"), "'", "")) & "|" & IIf(Val(strMaterialType) = 1, "Vendor", "Suppler") & " Challan No.';" & vbNewLine
                strSomeScript &= "jAutoHide += '00';" & vbNewLine
            ElseIf (Val(strTrxTypeID) = 33 Or Val(strTrxTypeID) = 34) Then      ' Return to Processor/Jobworker
                strSomeScript &= "jColHead += '|" & Trim(Replace(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~41~41"), "'", "")) & "|" & IIf(Val(strTrxTypeID) = 33, "Processor", "Jobworker") & " Challan No.';" & vbNewLine
                strSomeScript &= "jAutoHide += '00';" & vbNewLine
            End If


            'GSM
            strSomeScript &= "if(getNumeric(GetValueByID('hdIsGSM')) == 1) {" & vbNewLine
            strSomeScript &= "jColHead += '|GSM';" & vbNewLine
            strSomeScript &= "jAutoHide += '" & IIf(InStr("__12__31__33__34__36__46__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0, "0", IIf(FrontObject.IsDataSingle(dtItem, "GSM", "N"), "2", "1")) & "';" & vbNewLine
            strSomeScript &= "}" & vbNewLine

            ' Color
            strSomeScript &= "if(getNumeric(GetValueByID('hdItemColor')) == 1) {" & vbNewLine
            strSomeScript &= "jColHead += '|Color';" & vbNewLine
            strSomeScript &= "jAutoHide += '" & IIf(InStr("__12__31__33__34__36__46__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0, "0", IIf(FrontObject.IsDataSingle(dtItem, "ColorID", "C"), "2", "1")) & "';" & vbNewLine
            strSomeScript &= "}" & vbNewLine


         


            'Width(In Material)----By Deepak 13APR2015
            If Val(strMaterialType) = 0 Then
                strSomeScript &= "if(getNumeric(GetValueByID('hdItemSize')) == 1) {" & vbNewLine
                strSomeScript &= "jColHead += '|Width';" & vbNewLine
                strSomeScript &= "jAutoHide += '" & IIf(InStr("__12__31__33__34__36__46__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0, "0", IIf(FrontObject.IsDataSingle(dtItem, "SizeID", "S"), "2", "1")) & "';" & vbNewLine
                strSomeScript &= "}" & vbNewLine
            End If
            
            ' Rate
            If InStr("__11__12__81__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then
                strSomeScript &= "jColHead += '|Rate';" & vbNewLine
                strSomeScript &= "jAutoHide += '" & IIf(InStr("__12__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0, "0", IIf(FrontObject.IsDataSingle(dtItem, "Rate", "N"), "2", "1")) & "';" & vbNewLine
            End If



            ' Expiry Date
            strSomeScript &= "if(getNumeric(GetValueByID('hdItemExpiry')) == 1) {" & vbNewLine
            strSomeScript &= "jColHead += '|Expiry Date';" & vbNewLine
            strSomeScript &= "jAutoHide += '" & IIf(InStr("__12__31__33__34__36__46__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0, "0", IIf(FrontObject.IsDataSingle(dtItem, "intExpiryDt", "N"), "2", "1")) & "';" & vbNewLine
            strSomeScript &= "}" & vbNewLine

            ' Stock Date
            If Val(strTrxTypeID) = 81 Then
                strSomeScript &= "jColHead += '|Stock Date';" & vbNewLine
                strSomeScript &= "jAutoHide += '" & IIf(FrontObject.IsDataSingle(dtItem, "intStockDt", "N"), "2", "1") & "';" & vbNewLine
            End If
            ' ------------------------------------------------------------------




            ' -- Size Strng ----------------------------------------------------
            strSomeScript &= "jSizeString += GetValueByID('hdSizeString');" & vbNewLine
            ' ------------------------------------------------------------------

            ' -- Qty String ----------------------------------------------------
            strValue = ""
            ' Stock in-hand
            If blnShowStockInHand Then strValue &= "Stock<br />in-hand"

            strValue &= IIf(Trim(strValue) = "", "", "|") & POFxn.GetChallanQtyCaption(strTrxTypeID)

            If (InStr("__11__13__14__31__33__34__36__46__53__54__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0) _
                    Or (Val(strTrxTypeID) = 86 And dtHdr.Rows(0).Item("Status") = 65) Then
                strValue &= IIf(blnAutoPhysicalQty, ", ", "|") & POFxn.GetChallanQtyCaption(strTrxTypeID, 1)
            End If
            If (InStr("__11__13__14__53__54__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0) Or (Val(strTrxTypeID) = 86 And dtHdr.Rows(0).Item("Status") = 65) Then strValue &= IIf(blnAutoAcceptedQty, ", ", "|") & POFxn.GetChallanQtyCaption(strTrxTypeID, 2)
            strSomeScript &= "jQtyString = '" & Replace(strValue, "'", "&#39;") & "';" & vbNewLine
            ' ------------------------------------------------------------------
            strSomeScript &= "StockTransaction_putHeading(jColHead, jQtyString, jSizeString, jAutoHide);" & vbNewLine

            ' -- Set Add Button ------------------------------------------------
            strSomeScript &= "if(GetObjectByID('btnAddItemRow') != null) {" & vbNewLine
            strSomeScript &= "    var ShowButton=false;" & vbNewLine
            If InStr("__11__12__33__34__36__81__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 And intMode > 0 Then
                strSomeScript &= "    ShowButton = true;" & vbNewLine
            ElseIf InStr("__26__86__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 And intMode > 0 Then
                strSomeScript &= "    ShowButton = (getNumeric(GetValueByID('hdItemColor')) == 1) || (getNumeric(GetValueByID('hdItemExpiry')) == 1);" & vbNewLine
            End If
            strSomeScript &= "    SetAttributeByID('btnAddItemRow', 'btn', 'visibility', (ShowButton ? '' : 'hidden'));" & vbNewLine
            strSomeScript &= "}" & vbNewLine
            ' ------------------------------------------------------------------

            Return strSomeScript
        End Function

        Protected Function BuildClientSideScript_DisplayStockValuesInEditMode() As String
            Dim intItSzLoop, intSzLoop As Integer
            Dim strRowKey, strRowKey2, strValueID, strValueDs, arrSz(), strSizeString, strSomeScript, strMat_WIdth As String
            Dim drSz() As DataRow
            Dim dblStockInHand As Double

            strSomeScript = ""

            strSizeString = GetSizeString(dtHdr.Rows(0).Item("SizeGroupID"))
            arrSz = strSizeString.Split("~")(0).Split("|")

            strSomeScript &= "var jAutoHide='';" & vbNewLine
            strSomeScript &= "jAutoHide += GetValueByID('chkcolor','nchk');" & vbNewLine
            strSomeScript &= "jAutoHide += GetValueByID('chkrate','nchk');" & vbNewLine
            strSomeScript &= "jAutoHide += GetValueByID('chkexpirydate','nchk');" & vbNewLine
            strSomeScript &= "jAutoHide += GetValueByID('chkgsm','nchk');" & vbNewLine
            strSomeScript &= "jAutoHide += GetValueByID('chkstockdate','nchk');" & vbNewLine

            ' ===== Put Details =======================================================================================
            intItSzLoop = 0
            While intItSzLoop < dtItem.Rows.Count
                strMat_WIdth = IIf(Val(strMaterialType) = 0, Trim(dtItem.Rows(intItSzLoop).Item("SizeID")), "")
                ' -- Build Row Key -------------------------------------------------
                strRowKey = Replace(dtItem.Rows(intItSzLoop).Item("ColorDescr"), "'", "&#039;") _
                        & "~" & dtItem.Rows(intItSzLoop).Item("ColorID") _
                    & "|" & Format(dtItem.Rows(intItSzLoop).Item("Rate"), "0.00##") _
                    & "|" & Format(dtItem.Rows(intItSzLoop).Item("GSM"), "0.00##") _
                    & "|" & CommonFxn.DateCheck.DateToString(dtItem.Rows(intItSzLoop).Item("ExpiryDt"), intDtFormat) _
                    & "|" & CommonFxn.DateCheck.DateToString(dtItem.Rows(intItSzLoop).Item("StockDt"), intDtFormat) _
                    & "|" & Trim(strMat_WIdth) _
                    & "|" & "" _
                        & "~" & dtItem.Rows(intItSzLoop).Item("ChallanID") _
                        & "~" & Replace(dtItem.Rows(intItSzLoop).Item("ChallanNo"), "'", "&#039;") _
                        & "~" & CommonFxn.DateCheck.DateToString(dtItem.Rows(intItSzLoop).Item("ChallanDt"), intDtFormat) _
                        & "~" & Replace(dtItem.Rows(intItSzLoop).Item("ChallanRefNo"), "'", "&#039;") _
                        & "~" & CommonFxn.DateCheck.DateToString(dtItem.Rows(intItSzLoop).Item("ChallanRefDt"), intDtFormat)
                ' ------------------------------------------------------------------

                ' -- Fetch Size wise Quantities ------------------------------------
                strValueDs = Format(intItSzLoop + 1, "0") & "|" & strRowKey



                For intSzLoop = 0 To arrSz.Length - 1

                    strRowKey2 = " SizeID = '" & IIf(Val(strMaterialType) = 0, strMat_WIdth, Trim(arrSz(intSzLoop))) & "' " _
                        & " And ColorID = '" & Trim(dtItem.Rows(intItSzLoop).Item("ColorID")) & "' " _
                        & " And Rate = " & dtItem.Rows(intItSzLoop).Item("Rate") & " " _
                        & " And GSM = " & dtItem.Rows(intItSzLoop).Item("GSM") & " " _
                        & " And intExpiryDt = " & dtItem.Rows(intItSzLoop).Item("intExpiryDt") & " " _
                        & " And intStockDt = " & dtItem.Rows(intItSzLoop).Item("intStockDt") & " "
                    drSz = dtItem.Select(strRowKey2)
                    dblStockInHand = 0
                    If intMode > 0 And Val(strTrxTypeID) = 26 Then
                        dblStockInHand = POFxn.GetStockInHand(dtHdr.Rows(0).Item("StoreID"), dtHdr.Rows(0).Item("CompanyID"), _
                            dtHdr.Rows(0).Item("FinYearID"), CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("StockDt"), intDtFormat), _
                            dtHdr.Rows(0).Item("ItemID"), dtHdr.Rows(0).Item("IsColor"), _
                            dtHdr.Rows(0).Item("IsSize"), dtHdr.Rows(0).Item("IsExpiry"), _
                            dtItem.Rows(intItSzLoop).Item("ColorID"), CommonFxn.DateCheck.DateToString(dtItem.Rows(intItSzLoop).Item("ExpiryDt"), _
                            intDtFormat), arrSz(intSzLoop))
                    End If
                    If drSz.Length > 0 Then
                        strValueDs &= "|" & drSz(0).Item("pRowID") & "~" & Trim(arrSz(intSzLoop)) _
                            & "~" & Format(IIf(dblStockInHand > 0, dblStockInHand, drSz(0).Item("StockQty")), "0.##") _
                            & "~" & Format(IIf(Val(strTrxTypeID) <> 86, drSz(0).Item("Qty"), drSz(0).Item("PhysicalStockQty")), "0.##") _
                            & "~" & Format(IIf(Val(strTrxTypeID) <> 86, drSz(0).Item("PhysicalQty"), IIf(drSz(0).Item("recType") = "O", drSz(0).Item("Qty"), 0)), "0.##") _
                            & "~" & Format(IIf(Val(strTrxTypeID) <> 86, drSz(0).Item("AcceptedQty"), IIf(drSz(0).Item("recType") = "I", drSz(0).Item("Qty"), 0)), "0.##") _
                            & "~" & IIf(Val(strTrxTypeID) = 12, drSz(0).Item("POItemDtlID"), drSz(0).Item("ChallanDtlID"))
                    Else : strValueDs &= "|New" & Format(intItSzLoop + 1, "0") & Trim(arrSz(intSzLoop)) _
                                & "~" & Trim(arrSz(intSzLoop)) _
                                & "~" & Format(dblStockInHand, "0.##") _
                                & "~0~0~0~"
                    End If
                Next
                ' ------------------------------------------------------------------

                ' -- Add Row to Grid -----------------------------------------------
                'strValueID = Trim(dtItem.Rows(intItSzLoop).Item("pRowID"))
                'If Trim(strValueID) = "" Then strValueID = "New" & Format(intItSzLoop + 1, "0")

                'StockTransaction_addItem(sText, sRowID, jIsColor, jIsExpiry, sAutoHide) 
                'StockTransaction_addItem(sText, sItemData, jMode, sDate, jIsColor, jIsExpiry, jTrxTypeID, jStatus, jShowStock, jAutoPhysical, jAutoAccept, sSizeString, sAutoHide) 

                'StockTransaction_putHeading(sHeading, sQtyString, sSizeString, sAutoHide);
                'StockTransaction_setVars(iMode, iScreenType, jTrxTypeID, jStatus, jShowStock, jAutoPhysical, jAutoAccept) 

                strSomeScript &= "StockTransaction_addItem('" & Replace(strValueDs, "'", "&#039;") & "', '" & Trim(dtItem.Rows(intItSzLoop).Item("pRowID")) & "', " _
                    & " getNumeric(GetValueByID('hdItemColor')), " _
                    & " getNumeric(GetValueByID('hdItemSize')), " _
                    & " getNumeric(GetValueByID('hdItemExpiry')), " _
                    & " getNumeric(GetValueByID('hdIsGSM')), " _
                    & "'" & Replace(strSizeString, "'", "&#039;") & "', jAutoHide);" & vbNewLine

                ' ------------------------------------------------------------------

                ' -- Skip Records for the Row Key ----------------------------------
                Do While intItSzLoop < dtItem.Rows.Count
                    strRowKey2 = Replace(dtItem.Rows(intItSzLoop).Item("ColorDescr"), "'", "&#039;") _
                            & "~" & dtItem.Rows(intItSzLoop).Item("ColorID") _
                        & "|" & Format(dtItem.Rows(intItSzLoop).Item("Rate"), "0.00##") _
                        & "|" & Format(dtItem.Rows(intItSzLoop).Item("GSM"), "0.00##") _
                        & "|" & CommonFxn.DateCheck.DateToString(dtItem.Rows(intItSzLoop).Item("ExpiryDt"), intDtFormat) _
                        & "|" & CommonFxn.DateCheck.DateToString(dtItem.Rows(intItSzLoop).Item("StockDt"), intDtFormat) _
                        & "|" & IIf(Val(strMaterialType) = 0, Trim(dtItem.Rows(intItSzLoop).Item("SizeID")), "") _
                        & "|" & "" _
                            & "~" & dtItem.Rows(intItSzLoop).Item("ChallanID") _
                            & "~" & Replace(dtItem.Rows(intItSzLoop).Item("ChallanNo"), "'", "&#039;") _
                            & "~" & CommonFxn.DateCheck.DateToString(dtItem.Rows(intItSzLoop).Item("ChallanDt"), intDtFormat) _
                            & "~" & Replace(dtItem.Rows(intItSzLoop).Item("ChallanRefNo"), "'", "&#039;") _
                            & "~" & CommonFxn.DateCheck.DateToString(dtItem.Rows(intItSzLoop).Item("ChallanRefDt"), intDtFormat)
                    If strRowKey2 <> strRowKey Then Exit Do
                    intItSzLoop += 1
                Loop
                ' ------------------------------------------------------------------
            End While
            ' ===== End - Put Details =================================================================================
            Return strSomeScript
        End Function

        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            sbScript.Append("<style type='text/css'>.MultiListItem { BEHAVIOR: url(HTC/StockTranxItemDetail.htc)}</style>" & vbNewLine)

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.StockTranxItemEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('STOCKTRANXITEMENTRY', StockTranxItemEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------       

            ' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            ' ----------------------------------------------------------------------

            ' ---- Item Ref --------------------------------------------------------
            sbScript.Append(BuildClientSideScript_StockTransaction() & vbNewLine)
            ' ----------------------------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If intSuccess = 1 Then
                sbScript.Append("   SetParentValueByID('hdItemIDNot2Save', '', '" & dtHdr.Rows(0).Item("ItemID") & "');" & vbNewLine)
                sbScript.Append("   SetParentAttributeByID('btnUpdate', '', 'click', '');" & vbNewLine)
            End If
            If intCloseMe = 1 Then
                sbScript.Append("   CloseME();" & vbNewLine)
            End If
            'sbScript.Append(strPLoadFx & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            sbScript.Append("//====== Save Details ====================================================" & vbNewLine & vbNewLine)
            sbScript.Append("function CallSubmit() {" & vbNewLine)
            sbScript.Append("   if(!ValidateItemInAddMode()) return false;" & vbNewLine)
            'sbScript.Append("   if(!ValidateQty()) return false;" & vbNewLine)
            sbScript.Append("   if(!StockTransaction_ValidateQty()) return false;" & vbNewLine)
            sbScript.Append("   SetAttributeByID('" & btnUpdate.ClientID & "', '', 'click', '');" & vbNewLine)
            sbScript.Append("   return true;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            sbScript.Append("function DeleteItem() {" & vbNewLine)
            sbScript.Append("   if(!confirm('Are you sure to remove the item from the challan?') ) return;" & vbNewLine)
            sbScript.Append("   SetAttributeByID('" & btnDelete.ClientID & "', '', 'click', '');" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            sbScript.Append("function ValidateItemInAddMode() {" & vbNewLine)
            If Trim(strChallanDtlID) <> "" Then sbScript.Append("   return true;" & vbNewLine)
            sbScript.Append("   // ---- Validate Item ------------------------------------------" & vbNewLine)
            sbScript.Append("   var strMsg = '';" & vbNewLine)
            sbScript.Append("   if(IsBlank(GetValueByID('hdProductID'))) strMsg += ( ( IsBlank(strMsg) ) ? '' : ', ') + 'Product';" & vbNewLine)
            sbScript.Append("   if(IsBlank(GetValueByID('hdItemRef'))) strMsg += ( ( IsBlank(strMsg) ) ? '' : ', ') + 'Item Ref';" & vbNewLine)
            sbScript.Append("   if(IsBlank(GetValueByID('txtItemDescr'))) strMsg += ( ( IsBlank(strMsg) ) ? '' : ', ') + 'Item Description';" & vbNewLine)
            sbScript.Append("   if(getNumeric(GetValueByID('hdItemSize')) == 1 && IsBlank(GetValueByID('hdItemID')) && IsBlank(GetValueByID('hdSizeGroup'))) strMsg += ( ( IsBlank(strMsg) ) ? '' : ', ') + 'Size Group';" & vbNewLine)
            sbScript.Append("   if (!IsBlank(strMsg))  {" & vbNewLine)
            sbScript.Append("       alert(strMsg + ' are not specified\n\nCannot proceed with " & strTrxTypeDs & ".');" & vbNewLine)
            sbScript.Append("       return false;" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   if (IsBlank(GetValueByID('hdItemID'))) {" & vbNewLine)
            If Not CommonFxn.GetOption("301061001") Then
                sbScript.Append("   alert('You do not have rights to add a NEW Item');" & vbNewLine)
                sbScript.Append("   return false;" & vbNewLine)
            End If
            sbScript.Append("       if(!confirm('Please confirm if you want to add a NEW Item?')) return false;" & vbNewLine)
            sbScript.Append("   }                      " & vbNewLine)
            sbScript.Append("   // ---- END - Validate Item ------------------------------------" & vbNewLine)
            sbScript.Append("   return true;" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)


            sbScript.Append("//========================================================================" & vbNewLine & vbNewLine)

            sbScript.Append("//====== Item Selection Functions ========================================" & vbNewLine & vbNewLine)
            sbScript.Append("function ProductSelected() {" & vbNewLine)
            sbScript.Append("   if(IsBlank(GetValueByID('hdProduct'))) return;" & vbNewLine)
            sbScript.Append("   strItemDs = GetValueByID('hdProductID');" & vbNewLine)
            sbScript.Append("   arrIDs = strItemDs.split('|');" & vbNewLine)
            sbScript.Append("   SetValueByID('hdProductID','',arrIDs[0]);" & vbNewLine)
            sbScript.Append("   if (arrIDs.length > 1) SetValueByID('hdItemColor','',getInteger(arrIDs[1]));" & vbNewLine)
            sbScript.Append("   if (arrIDs.length > 2) SetValueByID('hdItemSize','',getInteger(arrIDs[2]));" & vbNewLine)
            sbScript.Append("   if (arrIDs.length > 3) SetValueByID('hdItemExpiry','',getInteger(arrIDs[3]));" & vbNewLine)
            sbScript.Append("   // Reset Item" & vbNewLine)
            sbScript.Append("   LoadItemDetails(2);" & vbNewLine)
            sbScript.Append("}" & vbNewLine)


            sbScript.Append(" function ItemSelected() {" & vbNewLine)
            sbScript.Append("   if (IsBlank(GetValueByID('hdItemRef2'))) return;" & vbNewLine)
            sbScript.Append("   SetValueByID('hdItemRef','', GetValueByID('hdItemRef2'));" & vbNewLine)
            sbScript.Append("   SetValueByID('hdItemRef2','', '');" & vbNewLine)
            sbScript.Append("   strItemDs =  GetValueByID('hdItemID');" & vbNewLine)
            sbScript.Append("   arrIDs = strItemDs.split('|');" & vbNewLine)
            sbScript.Append("   SetValueByID('hdItemID','', arrIDs[0]);" & vbNewLine)
            sbScript.Append("   if (arrIDs.length > 2) SetValueByID('hdItemSize','', arrIDs[2]);" & vbNewLine)
            sbScript.Append("   LoadItemDetails(0);" & vbNewLine)
            sbScript.Append(" } " & vbNewLine)

            'sbScript.Append("function ItemSelected() {" & vbNewLine)
            'sbScript.Append("   if (IsBlank(GetValueByID('hdItemRef'))) return;" & vbNewLine)
            'sbScript.Append("   strItemDs = GetValueByID('hdItemID');" & vbNewLine)
            'sbScript.Append("   arrIDs = strItemDs.split('|');" & vbNewLine)
            'sbScript.Append("   SetValueByID('hdItemID','',arrIDs[0]);" & vbNewLine)
            'sbScript.Append("   if (arrIDs.length > 2)  SetValueByID('hdItemSize','',arrIDs[2]);" & vbNewLine)
            'sbScript.Append("   LoadItemDetails(0);" & vbNewLine)
            'sbScript.Append("} " & vbNewLine)

            '=============Change By Vinay Rai to Load item and material data

            sbScript.Append("function LoadItemDetails(jCalledFrom) {" & vbNewLine)
            sbScript.Append("   var jItemString='', jChlnID='', jItemRef, IsNewItem=true;" & vbNewLine)
            sbScript.Append("   if(jCalledFrom > 0) jItemRef = GetValueByID('hdItemRef');" & vbNewLine)
            sbScript.Append("       else jItemRef = GetValueByID('hdItemID');" & vbNewLine)
            If Val(strMaterialType) = 1 Then sbScript.Append("   jItemString = StockTranxItemEntry.GetItemDetails(jItemRef, '" & Trim(strChallanHdrID) & "', jCalledFrom).value;" & vbNewLine)
            If Val(strMaterialType) = 0 Then sbScript.Append("   jItemString = StockTranxItemEntry.GetMaterialDetails(jItemRef, '" & Trim(strChallanHdrID) & "', jCalledFrom," & Val(strTrxTypeID) & ").value;" & vbNewLine)
            sbScript.Append("   if (jItemString != null && !IsBlank(jItemString)) {" & vbNewLine)
            sbScript.Append("       arrItem = jItemString.split('|');" & vbNewLine)
            sbScript.Append("       if(arrItem.length > 5) IsNewItem = false;" & vbNewLine)
            sbScript.Append("       if(jCalledFrom == 2 && !IsBlank(GetValueByID('hdProductID')) && allTrim(arrItem[3]) != allTrim(GetValueByID('hdProductID')))" & vbNewLine)
            sbScript.Append("           IsNewItem = true;" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)

            sbScript.Append("   if (IsNewItem) {" & vbNewLine)
            sbScript.Append("       SetValueByID('hdItemID','','');" & vbNewLine)
            sbScript.Append("       SetValueByID('hdItemChallanRowID','','');" & vbNewLine)
            sbScript.Append("       if(!IsBlank(GetValueByID('hdSizeGroup'))) SetValueByID('cboSizeGroup','',GetValueByID('hdSizeGroup'));" & vbNewLine)
            sbScript.Append("       SetItemDetailsApplicability();" & vbNewLine)
            sbScript.Append("       return;" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)

            sbScript.Append("       SetValueByID('hdItemID','',arrItem[0]);" & vbNewLine)
            sbScript.Append("       SetValueByID('hdItemRef','',arrItem[1]);" & vbNewLine)
            sbScript.Append("       SetValueByID('txtItemDescr','',arrItem[2]);" & vbNewLine)

            sbScript.Append("   if (jCalledFrom < 2) {" & vbNewLine)
            sbScript.Append("       SetValueByID('hdProductID','',arrItem[3]);" & vbNewLine)
            sbScript.Append("       SetValueByID('hdProduct','',arrItem[4]);" & vbNewLine)
            sbScript.Append("       SetValueByID('hdItemColor','',arrItem[5]);" & vbNewLine)
            sbScript.Append("       SetValueByID('hdItemSize','',arrItem[6]);" & vbNewLine)
            sbScript.Append("       SetValueByID('hdItemExpiry','',arrItem[7]);" & vbNewLine)
            sbScript.Append("       SetValueByID('hdSizeGroup','',arrItem[8]);" & vbNewLine)
            sbScript.Append("       SetValueByID('hdItemChallanRowID','',arrItem[9]);" & vbNewLine)
            sbScript.Append("       SetValueByID('hdIsGSM','',arrItem[10]);" & vbNewLine)
            sbScript.Append("       SetValueByID('chkGSMApp','nchk',arrItem[10]);" & vbNewLine)
            sbScript.Append("       SetAttributeByID('chkGSMApp','nchk','visibility','visible');" & vbNewLine)
            sbScript.Append("       jChlnID = arrItem[9];" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   SetItemDetailsApplicability(jChlnID);" & vbNewLine)
            sbScript.Append("   // Show Qty" & vbNewLine)
            sbScript.Append("   if(IsBlank(jChlnID)) StockTransaction_FormatStockValues(0);" & vbNewLine)
            'sbScript.Append("   if(IsBlank(jChlnID)) FormatStockValues(0);" & vbNewLine)
            sbScript.Append("   if(!IsBlank(jChlnID)) {" & vbNewLine)
            sbScript.Append("       ShowHideID(trStockValues, false);" & vbNewLine)
            sbScript.Append("       ShowHideID(trStockValuesSave, false);" & vbNewLine)
            sbScript.Append("       if (confirm(" & Chr(34) & "The Item " & Chr(34) & " + strTrans(GetValueByID('hdItemRef'), " & Chr(34) & "'" & Chr(34) & ", " & _
                            "" & Chr(34) & "&#39;" & Chr(34) & ") + " & Chr(34) & " already exists in the challan.\n\nClick 'OK' to navigate to the Item.\n\nClick 'Cancel' to add another Item." & Chr(34) & ")) " & vbNewLine)
            sbScript.Append("   parent.location = 'StockTranxItemEntry.aspx?OptionID=" & strOptionID & "&ChallanHdrID=" & Trim(strChallanHdrID) & _
                            "&ChallanDtlID=' + jChlnID + '&ChallanDtlIndex=-1&AutoPhysicalQty=" & IIf(blnAutoPhysicalQty, 1, 0) & _
                            "&AutoAcceptedQty=" & IIf(blnAutoAcceptedQty, 1, 0) & "';" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("} " & vbNewLine)

            sbScript.Append("function SetItemDetailsApplicability() {" & vbNewLine)
            sbScript.Append("   // Item Description" & vbNewLine)
            sbScript.Append("   SetAttributeByID('txtItemDescr', 'txt', 'readOnly', !IsBlank(GetValueByID('hdItemID')))" & vbNewLine)
            sbScript.Append("   SetValueByID('supItemMsg', 'html',  (IsBlank(GetValueByID('hdItemID')) && !IsBlank(GetValueByID('hdItemRef')) ? 'New' : '&nbsp;'));" & vbNewLine)
            sbScript.Append("   // Sizes" & vbNewLine)
            sbScript.Append("   ShowHideID(trSizeGroup, getNumeric(GetValueByID('hdItemSize')) == 1 && IsBlank(GetValueByID('hdItemID')) )" & vbNewLine)
            sbScript.Append("   FetchSizes();" & vbNewLine)
            sbScript.Append("} " & vbNewLine)

            sbScript.Append("function SizeGroupSelected() {" & vbNewLine)
            sbScript.Append("   SetComboValue(GetValueByID('cboSizeGroup', 'vcbo'), GetObjectByID('hdSizeGroup'));" & vbNewLine)
            sbScript.Append("   FetchSizes();" & vbNewLine)
            sbScript.Append("   // Show Qty" & vbNewLine)
            sbScript.Append("   StockTransaction_FormatStockValues(0);" & vbNewLine)
            'sbScript.Append("   FormatStockValues(0);" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            sbScript.Append("function FetchSizes() {" & vbNewLine)
            sbScript.Append("   if(GetObjectByID('hdSizeGroup') == null) return;" & vbNewLine)
            sbScript.Append("   var jSzString = '';" & vbNewLine)
            sbScript.Append("   if(!IsBlank(GetValueByID('hdSizeGroup')) && getNumeric(GetValueByID('hdItemSize')) == 1)" & vbNewLine)
            sbScript.Append("   jSzString = StockTranxItemEntry.GetSizeString(GetValueByID('hdSizeGroup')).value;" & vbNewLine)
            sbScript.Append("   SetValueByID('hdSizeString','',jSzString);" & vbNewLine)
            sbScript.Append("} " & vbNewLine)


            sbScript.Append("//========================================================================" & vbNewLine & vbNewLine)

            sbScript.Append("//====== Format Stock Values =============================================" & vbNewLine & vbNewLine)

            sbScript.Append("function AddStockValueRows() {" & vbNewLine)
            If InStr("__12__33__34__36__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then
                sbScript.Append("OpenChallanRefHelp();" & vbNewLine)
            Else
                'sbScript.Append("AddARows();" & vbNewLine)
                'sbScript.Append("ComputeStockInHand();" & vbNewLine)

                sbScript.Append("StockTransaction_AddARows();" & vbNewLine)
                sbScript.Append("StockTransaction_ComputeStockInHand();" & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)

            sbScript.Append(" function StockTransaction_ShowStockValuesColumnHeading() {" & vbNewLine)
            sbScript.Append(BuildClientSideScript_DisplayStockValuesColumnHeading() & vbNewLine)
            sbScript.Append(" }" & vbNewLine)

            sbScript.Append("function StockTransaction_FormatStockValues(jCalledFrom) {" & vbNewLine)
            sbScript.Append("   if(IsBlank(GetValueByID('hdItemID')) && IsBlank(GetValueByID('hdItemRef'))){" & vbNewLine)
            sbScript.Append("       ShowHideID(trStockValues, false);" & vbNewLine)
            sbScript.Append("       ShowHideID(trStockValuesSave, false);" & vbNewLine)
            sbScript.Append("       return;" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   StockTransaction_ShowStockValuesColumnHeading();" & vbNewLine)
            'sbScript.Append(BuildClientSideScript_DisplayStockValuesColumnHeading() & vbNewLine)
            sbScript.Append("   if(jCalledFrom > 0) StockTransaction_LoadStockValuesInEditMode();" & vbNewLine)
            If InStr("__12__33__34__36__", "_" & Format(Val(strTrxTypeID), "00") & "_") < 1 Then sbScript.Append("  else AddStockValueRows();" & vbNewLine)
            sbScript.Append("   ShowHideID(trStockValues, true);" & vbNewLine)
            sbScript.Append("   ShowHideID(trStockValuesSave, true);" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            sbScript.Append("function StockTransaction_ComputeStockInHand(jIdx)  {" & vbNewLine)
            sbScript.Append("   if(jIdx < 0) return;" & vbNewLine)
            sbScript.Append("   ValidatingDateField(GetObjectByID('txtszexpirydate_' + jIdx) ,0,'hdszexpirydate_' + jIdx ,-1,0);" & vbNewLine)
            sbScript.Append("   // ------ Get Form Values -------------------------------" & vbNewLine)
            If intMode <= 0 Or InStr("__23__24__26__", "_" & Format(Val(strTrxTypeID), "00") & "_") < 1 Then sbScript.Append("return;" & vbNewLine)
            sbScript.Append("   var jMaterialType = '" & Val(strMaterialType) & "';" & vbNewLine)
            sbScript.Append("   var jStoreID = '" & dtHdr.Rows(0).Item("StoreID") & "';" & vbNewLine)
            sbScript.Append("   var jCompanyID = '" & dtHdr.Rows(0).Item("CompanyID") & "';" & vbNewLine)
            sbScript.Append("   var jFinYearID = '" & dtHdr.Rows(0).Item("FinYearID") & "';" & vbNewLine)
            sbScript.Append("   var jStockDt = '" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("StockDt"), intDtFormat) & "';" & vbNewLine)
            sbScript.Append("   var jItemID='', jIsColor=0, jIsSize=0, jIsExpiry=0, jColorID='', jExpiryDt='', jSizeString, jStockString='',jMatWidth='';" & vbNewLine)
            sbScript.Append("   jItemID = GetValueByID('hdItemID');" & vbNewLine)
            sbScript.Append("   jIsColor = getNumeric(GetValueByID('hdItemColor'));" & vbNewLine)
            sbScript.Append("   jIsSize = getNumeric(GetValueByID('hdItemSize'));" & vbNewLine)
            sbScript.Append("   jIsExpiry = getNumeric(GetValueByID('hdItemExpiry'));" & vbNewLine)
            sbScript.Append("   if(jIsColor > 0) jColorID = GetValueByID('txtszcolorid_' + (((GetValueByID('chkcolor','chk')) ? StockTransaction_Heading_Rows : jIdx ))); " & vbNewLine)
            sbScript.Append("   if(jIsExpiry > 0) jExpiryDt = GetValueByID('txtszexpirydate_' + (((GetValueByID('chkexpirydate','chk')) ? StockTransaction_Heading_Rows : jIdx ))); " & vbNewLine)
            If Val(strMaterialType) = 0 Then
                sbScript.Append("   if(jIsSize > 0) { " & vbNewLine)
                sbScript.Append("  jMatWidth=GetValueByID('txtMatWidth_'+ jIdx);  " & vbNewLine)
                sbScript.Append("   } " & vbNewLine)
            End If
            sbScript.Append("   jSizeString = GetValueByID('hdSizeString');" & vbNewLine)
            sbScript.Append("   // ------------------------------------------------------" & vbNewLine)
            sbScript.Append("   // ------ Get Stock in-hand -----------------------------" & vbNewLine)
            sbScript.Append("   if (AjaxObj == null) return; " & vbNewLine)
            sbScript.Append("   jStockString = AjaxObj.CalcStockInHand(jStoreID, jCompanyID, jFinYearID, jStockDt, jItemID, jIsColor, jIsSize, jIsExpiry, jColorID, jExpiryDt, jSizeString,jMaterialType,jMatWidth).value;" & vbNewLine)
            sbScript.Append("   if (IsBlank(jStockString)) return;" & vbNewLine)
            sbScript.Append("   // ------------------------------------------------------" & vbNewLine)
            sbScript.Append("   // ------ Fetch Values ----------------------------------" & vbNewLine)
            sbScript.Append("   var i, str, objQty, szArr, stkArr, jTot=0, jStk=0, jTotStk=0;" & vbNewLine)
            sbScript.Append("   stkArr = jStockString.split('|');" & vbNewLine)
            sbScript.Append("   szArr = jSizeString.split('~')[0].split('|');" & vbNewLine)
            sbScript.Append("   if(szArr.length>1) jTot=1;" & vbNewLine)
            sbScript.Append("   // ------------------------------------------------------" & vbNewLine)
            sbScript.Append("   // ------ Show Values -----------------------------------" & vbNewLine)
            sbScript.Append("   for (i = 0; i < szArr.length + jTot; i++) {" & vbNewLine)
            sbScript.Append("       jStk = ((i < stkArr.length) ?  getNumeric(stkArr[i]) : 0); " & vbNewLine)
            sbScript.Append("       jTotStk += jStk;" & vbNewLine)
            sbScript.Append("   jSzID = ((i<szArr.length) ?  szArr[i] : 'total');" & vbNewLine)
            sbScript.Append("   str = 'txtszstockinhand_1';" & vbNewLine)
            sbScript.Append("   str = str.toLowerCase(); " & vbNewLine)
            sbScript.Append("   objQty = GetObjectByID(str);" & vbNewLine)
            sbScript.Append("   SetValueByID(str, 'txt',  ((i < szArr.length) ?  jStk : jTotStk));" & vbNewLine)
            sbScript.Append("   StockTransaction_CalcColumnTotal('txtszstockinhand', jSzID);" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            sbScript.Append("// ------------------------------------------------------" & vbNewLine)

            sbScript.Append("}" & vbNewLine)

            sbScript.Append("function StockTransaction_LoadStockValuesInEditMode() {" & vbNewLine)
            sbScript.Append(BuildClientSideScript_DisplayStockValuesInEditMode() & vbNewLine)
            sbScript.Append("   StockTransaction_AddStockValueFooter();" & vbNewLine)
            sbScript.Append("}" & vbNewLine)


            sbScript.Append("//========================================================================" & vbNewLine & vbNewLine)

            sbScript.Append("//====== Navigate to Other Forms =========================================" & vbNewLine & vbNewLine)
            sbScript.Append("function OpenItemHelp(jHelpID, MaterialType , TxtText, txtID) {" & vbNewLine)
            sbScript.Append("   window.open('../PO/MadeUpHelpList.aspx?HelpNo=70&MaterialType=' + MaterialType + '&IdField=' + txtID + '&TextField=' + TxtText + '" & _
                            "&ProdID=' + GetValueByID('hdProductID') + '&TextAlso=T&FieldIndex=-1');" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            sbScript.Append("//========================================================================" & vbNewLine & vbNewLine)

            sbScript.Append("//====== PO Produced Help ================================================" & vbNewLine & vbNewLine)
            sbScript.Append(" function OpenPOProducedHelp() {" & vbNewLine)
            sbScript.Append("   var jSearchOn = " & Chr(34) & "POItemDtl.ItemID = '" & Chr(34) & " + allTrim(GetValueByID('hdItemID')) + " & Chr(34) & "'" & Chr(34) & ";" & vbNewLine)
            If Val(strTrxTypeID) <> 12 Then sbScript.Append("   return;" & vbNewLine)
            sbScript.Append("   jSearchOn += " & Chr(34) & " And POHdr.CompanyID = '" & Trim(dtHdr.Rows(0).Item("CompanyID")) & "'" & Chr(34) & ";" & vbNewLine)
            sbScript.Append("   jsOpenHelp('912', 'hdRefVendorChallanNo2', 'hdRefVendorChallanID','', jSearchOn);" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)
            sbScript.Append("//========================================================================" & vbNewLine & vbNewLine)

            sbScript.Append("//====== Vendor/Supplier/Processor/JobWorker Challan Help =============================================" & vbNewLine & vbNewLine)

            sbScript.Append(" function OpenVendorChallanHelp() {" & vbNewLine)
            sbScript.Append("   var jSearchOn =  " & Chr(34) & "cDtl.ItemID = '" & Chr(34) & " + allTrim(GetValueByID('hdItemID')) + " & Chr(34) & "'" & Chr(34) & ";" & vbNewLine)
            If (InStr("__33__34__36__", "_" & Format(Val(strTrxTypeID), "00") & "_") <= 0) Then sbScript.Append("   return;" & vbNewLine)
            sbScript.Append("   jSearchOn += " & Chr(34) & " And cHdr.StoreID = '" & Trim(dtHdr.Rows(0).Item("StoreID")) & "'" & Chr(34) & ";" & vbNewLine)
            sbScript.Append("   jSearchOn += " & Chr(34) & " And cHdr.CompanyID = '" & Trim(dtHdr.Rows(0).Item("CompanyID")) & "'" & Chr(34) & ";" & vbNewLine)
            sbScript.Append("   jSearchOn += " & Chr(34) & " And cHdr.VendorID = '" & Trim(dtHdr.Rows(0).Item("VendorID")) & "'" & Chr(34) & ";" & vbNewLine)
            If (Val(strTrxTypeID) = 36 And (strMaterialType) = 1) Then sbScript.Append("   jsOpenHelp('936', 'hdRefVendorChallanNo2', 'hdRefVendorChallanID','', jSearchOn);" & vbNewLine)
            If (Val(strTrxTypeID) = 36 And Val(strMaterialType) = 0) Then sbScript.Append("   jsOpenHelp('998', 'hdRefVendorChallanNo2', 'hdRefVendorChallanID','', jSearchOn);" & vbNewLine)
            If Val(strTrxTypeID) = 33 Then sbScript.Append("   jsOpenHelp('999', 'hdRefVendorChallanNo2', 'hdRefVendorChallanID','', jSearchOn);" & vbNewLine)
            If Val(strTrxTypeID) = 34 Then sbScript.Append("   jsOpenHelp('1000', 'hdRefVendorChallanNo2', 'hdRefVendorChallanID','', jSearchOn);" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)

            sbScript.Append("//========================================================================" & vbNewLine & vbNewLine)

            sbScript.Append("//====== PO Produced Help ================================================" & vbNewLine & vbNewLine)

            sbScript.Append("function ChallanRefSelected() {" & vbNewLine)
            If Val(strTrxTypeID) = 12 Then          ' Receipt from Production
                sbScript.Append("   StockTransaction_POProducedSelected();" & vbNewLine)
            ElseIf Val(strTrxTypeID) = 36 Then      ' Return to Vendor/Supplier/Processor/Jobworker
                sbScript.Append("    StockTransaction_VendorChallanSelected();" & vbNewLine)
            ElseIf Val(strTrxTypeID) = 33 Then
                sbScript.Append("    StockTransaction_VendorChallanSelected();" & vbNewLine)
            ElseIf Val(strTrxTypeID) = 34 Then
                sbScript.Append("    StockTransaction_VendorChallanSelected();" & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)

            sbScript.Append("function OpenChallanRefHelp() {" & vbNewLine)
            If Val(strTrxTypeID) = 12 Then          ' Receipt from Production
                sbScript.Append("   OpenPOProducedHelp();" & vbNewLine)
            ElseIf (Val(strTrxTypeID) = 36 Or Val(strTrxTypeID) = 33 Or Val(strTrxTypeID) = 34) Then      ' Return to Vendor/Supplier/Processor/Jobworker
                sbScript.Append("   OpenVendorChallanHelp();" & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)

            sbScript.Append("//========================================================================" & vbNewLine & vbNewLine)


            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
