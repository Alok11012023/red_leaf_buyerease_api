Namespace BuyerEaseBH

    Partial Class StockTranxItemPOEntry
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Dim ds As DataSet
        Public dtHdr, dtDtl, dtItem As DataTable
        Public strOptionID, strTrxTypeID, strTrxTypeDs, strChallanHdrID, strChallanDtlID, strQry, strAuditLog, strMaterialType As String
        Public intChallanDtlIndex, intDtFormat, intMode, intSuccess, intCloseMe As Integer
        Public blnAutoPhysicalQty, blnAutoAcceptedQty, blnApprove, blnRcvQtyApproval, IsVPOApprovalEnabled As Boolean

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
            Ajax.Utility.RegisterTypeForAjax(GetType(StockTranxItemPOEntry))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strMaterialType = Trim(Request("MaterialType")) '------------Added By Vinay Kumar Rai-------0is for FG and 1 is for RM 
            strChallanHdrID = Trim(Request("ChallanHdrID"))
            strChallanDtlID = Trim(Request("ChallanDtlID"))
            intChallanDtlIndex = Val(Request("ChallanDtlIndex"))
            blnAutoPhysicalQty = Val(Request("AutoPhysicalQty")) > 0
            blnAutoAcceptedQty = Val(Request("AutoAcceptedQty")) > 0

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            If Not LoadData() Then Response.Redirect(CommonFxn.GErrorPage)
            ErrorCode2Msg()
            Me.Title = strTrxTypeDs
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#End Region

#Region " Load Data "
        Private Function LoadData() As Boolean
            Dim strQry As String

            '=========== Load Data ==============================================================================================
            ' -- Load Header --------------------------------------------------
            '----------'------------Chanegd By Vinay Kumar Rai-------Load header for style
            If Val(strMaterialType) = 1 Then
                strQry = " Select cHdr.pRowID As ChallanHdrID, cHdr.TrxDt, cHdr.StockDt, cHdr.ChallanNo, cHdr.Status, " & _
                    " cHdr.TrxType, ISNULL(opt.OptionName,'') As TrxTypeName, cHdr.recType, " & _
                    " " & _
                    " ISNULL(cHdr.StoreID,'') As StoreID, ISNULL(gdStore.MainDescr,'') As StoreName, " & _
                    " ISNULL(cHdr.ToStoreID,'') As ToStoreID, ISNULL(gdToStore.MainDescr,'') As ToStoreName," & _
                    " ISNULL(cHdr.CompanyID,'') As CompanyID, ISNULL(gdCompany.DisplayName,'') As CompanyName, " & _
                    " ISNULL(cHdr.FinYearID,'') As FinYearID, ISNULL(FinYr.YearName,'') As FinYearName, " & _
                    " ISNULL(cHdr.VendorID,'') As VendorID, ISNULL(gdVendor.DisplayName,'') As VendorName, " & _
                    " cHdr.ChallanRefNo, cHdr.ChallanRefDt, " & _
                    " " & _
                    " ISNULL(cDtl.pRowID,'') As ChallanDtlID, " & _
                    " ISNULL(cDtl.ItemID,'') As ItemID, ISNULL(itm.ItemNo,'') As ItemNo, ISNULL(itm.IntroCode, '') As ItemRef, " & _
                    " ISNULL(itm.ItemDescr,'') As ItemDescr, ISNULL(itm.SizeGroupID,'') As SizeGroupID, " & _
                    " ISNULL(itm.ProdID,'') As ProductID, ISNULL(gdProd.MainDescr,'') As ProductName, " & _
                    " ISNULL(gdProd.numVal2,0) As IsColor, ISNULL(gdProd.numVal3,0) As IsSize, ISNULL(gdProd.numVal4,0) As IsExpiry, " & _
                    " ISNULL(cDtl.ColorID,'') As ColorID, ISNULL(gdColor.MainDescr,'') As ColorDescr, " & _
                    " ISNULL(cDtl.UnitID, ISNULL(itm.UnitID,'')) As UnitID, " & _
                    " UnitDs = (Case When gdUnit.pGenRowID is not null Then (Case When lTrim(rTrim(ISNULL(gdUnit.Abbrv,''))) <> '' Then lTrim(rTrim(ISNULL(gdUnit.Abbrv,''))) Else lTrim(rTrim(ISNULL(gdUnit.MainDescr,''))) End) Else (Case When lTrim(rTrim(ISNULL(gdItmUnit.Abbrv,''))) <> '' Then lTrim(rTrim(ISNULL(gdItmUnit.Abbrv,''))) Else lTrim(rTrim(ISNULL(gdItmUnit.MainDescr,''))) End) End), " & _
                    " ISNULL(cDtl.Rate,0) As Rate, cDtl.ExpiryDt, ISNULL(cDtl.Remarks,'') As Remarks, " & _
                    " ISNULL(cDtl.Qty,0) As Qty, ISNULL(cDtl.PhysicalQty,0) As PhysicalQty, ISNULL(cDtl.AcceptedQty,0) As AcceptedQty, " & _
                    " ISNULL(cDtl.RejectedQty,0) As RejectedQty, ISNULL(cDtl.PhysicalStockQty,0) As PhysicalStockQty, ISNULL(cDtl.StockQty,0) As StockQty, " & _
                    " ISNULL(cDtl.ChallanDtlID,'') As ChallanDtlID, " & _
                    " " & _
                    " DateAdd(ss," & CommonFxn.User.TimeDiff & ",cDtl.recAddDt) As recAddDt, " & _
                    " DateAdd(ss," & CommonFxn.User.TimeDiff & ",cDtl.recDt) As recDt, " & _
                    " ISNULL(um.UserName,'') As recUserName, ISNULL(Addum.UserName,'') As recAddUserName, " & _
                    " ISNULL(cDtl.recEnable,cHdr.recEnable) As recEnable, ISNULL(cDtl.recDirty,cHdr.recDirty) As recDirty,0 As GSM,0 As IsGSMApplicable,'' As MatWidth " & _
                    " From ChallanDtl cDtl " & _
                    " Inner Join ChallanHdr cHdr on cHdr.pRowID = cDtl.ChallanHdrID " & _
                    " " & _
                    " Inner Join GenMst gdStore on gdStore.pGenRowID = cHdr.StoreID " & _
                    " Left Join GenMst gdToStore on gdToStore.pGenRowID = cHdr.ToStoreID And gdToStore.GenID = '445' " & _
                    " Inner Join OptionTable opt on opt.OptionID Like '900071%' And Substring(opt.OptionID,8,2) = cHdr.TrxType " & _
                    " Inner Join Assoheader gdCompany on gdCompany.pRowID = cHdr.CompanyID " & _
                    " Inner Join FinancialYear FinYr on FinYr.pRowID = cHdr.FinYearID " & _
                    " Left Join Assoheader gdVendor on gdVendor.pRowID = cHdr.VendorID " & _
                    " " & _
                    " Left Join ItemMst itm On itm.pRowID = cDtl.ItemID " & _
                    " Left Join GenMst gdProd On gdProd.GenID = '035' And gdProd.pGenRowID = itm.ProdID " & _
                    " Left Join GenMst gdUnit On gdUnit.GenID = '050' And gdUnit.pGenRowID = cDtl.UnitID " & _
                    " Left Join GenMst gdItmUnit On gdItmUnit.GenID = '050' And gdItmUnit.pGenRowID = itm.UnitID " & _
                    " Left Join GenMst gdColor On gdColor.GenID = '010' And gdColor.pGenRowID = cDtl.ColorID " & _
                    " Left Join UserMaster um On um.pUserID = cDtl.recUser " & _
                    " Left Join UserMaster Addum On Addum.pUserID = cDtl.recAddUser " & _
                    " Where cDtl.pRowID = '" & Trim(strChallanDtlID) & "' "
                '----------'------------Chanegd By Vinay Kumar Rai-------Load header for Material
            ElseIf Val(strMaterialType) = 0 Then
                strQry = "Select cHdr.pRowID As ChallanHdrID, cHdr.TrxDt, cHdr.StockDt, cHdr.ChallanNo, cHdr.Status,  cHdr.TrxType, " & _
                    " ISNULL(opt.OptionName,'') As TrxTypeName, cHdr.recType,   ISNULL(cHdr.StoreID,'') As StoreID, ISNULL(gdStore.MainDescr,'') As StoreName, " & _
                    " ISNULL(cHdr.ToStoreID,'') As ToStoreID, ISNULL(gdToStore.MainDescr,'') As ToStoreName," & _
                    " ISNULL(cHdr.CompanyID,'') As CompanyID, ISNULL(gdCompany.DisplayName,'') As CompanyName,  ISNULL(cHdr.FinYearID,'') As FinYearID, " & _
                    " ISNULL(FinYr.YearName,'') As FinYearName,  ISNULL(cHdr.VendorID,'') As VendorID, ISNULL(gdVendor.DisplayName,'') As VendorName, " & _
                    " cHdr.ChallanRefNo, cHdr.ChallanRefDt,   ISNULL(cDtl.pRowID,'') As ChallanDtlID,  ISNULL(cDtl.ItemID,'') As ItemID, ISNULL(mMst.ItemNo,'') As ItemNo, " & _
                    " ISNULL(mMst.ItemNo, '') As ItemRef,  ISNULL(mMst.ItemDescr,'') As ItemDescr, '' As SizeGroupID,  ISNULL(mMst.ItemTypeID,'') As ProductID, ISNULL(mMst.CategoryID,'') As CategoryID , " & _
                    " ISNULL(Sys.MainDescr,'') As ProductName,  Isnull(mMst.NumVal1,0) As IsColor, Isnull(mMst.NumVal2,0) As IsSize,0 As IsExpiry, " & _
                    " ISNULL(cDtl.ColorID,'') As ColorID, ISNULL(gdColor.MainDescr,'') As ColorDescr,  " & _
                    " UnitID = (case when cDtl.UnitID is null then (case when mMst.PurchUnitid2 is null then ISNULL(mMst.PurchUnitID,'') else ISNULL(mMst.PurchUnitid2,'') End) else ISNULL(cDtl.UnitID,'') end), " & _
                    " UnitDs = (Case When gdUnit.pGenRowID is not null Then (Case When lTrim(rTrim(ISNULL(gdUnit.Abbrv,''))) <> '' Then lTrim(rTrim(ISNULL(gdUnit.Abbrv,''))) Else lTrim(rTrim(ISNULL(gdUnit.MainDescr,''))) End) " & _
                    " Else (Case When lTrim(rTrim(ISNULL(gdItmUnit.Abbrv,''))) <> '' Then lTrim(rTrim(ISNULL(gdItmUnit.Abbrv,''))) Else lTrim(rTrim(ISNULL(gdItmUnit.MainDescr,''))) End) End),  ISNULL(cDtl.Rate,0) As Rate, cDtl.ExpiryDt, ISNULL(cDtl.Remarks,'') As Remarks, " & _
                    " ISNULL(cDtl.Qty,0) As Qty, ISNULL(cDtl.PhysicalQty,0) As PhysicalQty, ISNULL(cDtl.AcceptedQty,0) As AcceptedQty,  ISNULL(cDtl.RejectedQty,0) As RejectedQty, " & _
                    " ISNULL(cDtl.PhysicalStockQty,0) As PhysicalStockQty, ISNULL(cDtl.StockQty,0) As StockQty,  ISNULL(cDtl.ChallanDtlID,'') As ChallanDtlID,   DateAdd(ss,1,cDtl.recAddDt) As recAddDt, " & _
                    " DateAdd(ss,1,cDtl.recDt) As recDt,  ISNULL(um.UserName,'') As recUserName, ISNULL(Addum.UserName,'') As recAddUserName,  ISNULL(cDtl.recEnable,cHdr.recEnable) As recEnable, ISNULL(cDtl.recDirty,cHdr.recDirty) As recDirty,Isnull(GSM,0) As GSM,ISNULL(mMst.Numval5,0) As IsGSMApplicable,ISNULL(cDtl.SizeID,'') As MatWidth  " & _
                    " From ChallanDtl cDtl  Inner Join ChallanHdr cHdr on cHdr.pRowID = cDtl.ChallanHdrID   " & _
                    " Inner Join GenMst gdStore on gdStore.pGenRowID = cHdr.StoreID  " & _
                    " Left Join GenMst gdToStore on gdToStore.pGenRowID = cHdr.ToStoreID And gdToStore.GenID = '445' " & _
                    " Inner Join OptionTable opt on opt.OptionID Like '900071%' And Substring(opt.OptionID,8,2) = cHdr.TrxType " & _
                    " Inner Join Assoheader gdCompany on gdCompany.pRowID = cHdr.CompanyID  " & _
                    " Inner Join FinancialYear FinYr on FinYr.pRowID = cHdr.FinYearID " & _
                    " Left Join Assoheader gdVendor on gdVendor.pRowID = cHdr.VendorID " & _
                    " Left Join vwMaterialmst mMst on mMst.pRowid=cDtl.ItemID " & _
                    " Left join SysData22 Sys On Sys.GenID = '03' And Sys.MainID = mMSt.ItemTypeiD  " & _
                    " Left Join GenMst gdUnit On gdUnit.GenID = '050' And gdUnit.pGenRowID = cDtl.UnitID " & _
                    " Left Join GenMst gdItmUnit On gdItmUnit.GenID = '050' And gdItmUnit.pGenRowID = ISNULL(mMst.PurchUnitid2,mMst.PurchUnitID) " & _
                    " Left Join GenMst gdColor On gdColor.GenID = '010' And gdColor.pGenRowID = cDtl.ColorID  " & _
                    " Left Join UserMaster um On um.pUserID = cDtl.recUser " & _
                    " Left Join UserMaster Addum On Addum.pUserID = cDtl.recAddUser  Where chdr.numval1=0 and cDtl.pRowID = '" & Trim(strChallanDtlID) & "'"
            End If
            ' -----------------------------------------------------------------
            ds = CommonFxn.GetData(strQry)
            dtHdr = ds.Tables(0)
            If dtHdr.Rows.Count < 1 Then Return False
            '====================================================================================================================

            ' -- Audit Log ----------------------------------------------------
            intMode = 0
            strChallanHdrID = Trim(dtHdr.Rows(0).Item("ChallanHdrID"))
            strTrxTypeID = dtHdr.Rows(0).Item("TrxType")
            strTrxTypeDs = "Stock Transactions - " & Trim(dtHdr.Rows(0).Item("TrxTypeName"))

            strAuditLog = "Created on " & Format(dtHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
            If dtHdr.Rows(0).Item("recAddDt") < dtHdr.Rows(0).Item("recDt") Then
                strAuditLog &= ", last modified on " & Format(dtHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
            End If
            strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recUserName"))
            '------------------------------------------------------------------

            '----- Check Mode -------------------------------------------------
            If dtHdr.Rows(0).Item("Status") < 20 _
                And CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011", Trim(dtHdr.Rows(0).Item("StoreID"))) Then
                intMode = 2
            End If
            blnApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "012", Trim(dtHdr.Rows(0).Item("StoreID")))
            blnRcvQtyApproval = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "022")
            If blnAutoAcceptedQty OrElse strTrxTypeID = "23" OrElse strTrxTypeID = "24" Then hdRcvQtyApproval.Value = "1"
            '------------------------------------------------------------------

            '----- Load Size Details ------------------------------------------
            LoadItemDetails()
            '------------------------------------------------------------------

            '----- Set Objects ------------------------------------------------
            btnUpdate.Visible = intMode > 0
            '------------------------------------------------------------------
            Return True
        End Function
        Private Sub LoadItemDetails()
            ' == Load Challan Details ===================================================================================
            ' ----- Load Item Details ------------------------------------------
            strQry = " Select ISNULL(cDtl.SizeID,'') As SizeID, ISNULL(gdSz.SizeGroupDescr,'') As SizeDescr, " & _
                " Min(cDtl.ExpiryDt) As ExpiryDt, Min(cDtl.pRowID) As ChallanDtlID, " & _
                " Sum(cDtl.Qty) As Qty, Sum(cDtl.PhysicalQty) As PhysicalQty, Sum(cDtl.AcceptedQty) As AcceptedQty " & _
                " From ChallanDtl cDtl " & _
                " Left join GenSizeGroupMst gdSz On gdSz.pRowID = cDtl.SizeID " & _
                " Where cDtl.ChallanHdrID = '" & Trim(dtHdr.Rows(0).Item("ChallanHdrID")) & "' " & _
                "           And cDtl.ItemID = '" & Trim(dtHdr.Rows(0).Item("ItemID")) & "' " & _
                "           And ISNULL(cDtl.ColorID,'') = '" & Trim(dtHdr.Rows(0).Item("ColorID")) & "' " & IIf(Val(dtHdr.Rows(0).Item("IsGSMApplicable")) > 0, "  And ISNULL(cDtl.GSM,'') = " & Val(dtHdr.Rows(0).Item("GSM")) & "  ", "") & "  "

            ' In case of Receipt from Processor load data size wise
            strQry &= IIf(strTrxTypeID = "13", " And ISNULL(cDtl.SizeID,'') = '" & Trim(dtHdr.Rows(0).Item("MatWidth")) & "'", "")

            strQry &= " Group by ISNULL(cDtl.SizeID,''), ISNULL(gdSz.SizeGroupDescr,'') " & _
                " Order by ISNULL(cDtl.SizeID,'') "
            ' ------------------------------------------------------------------

            ' --chenged by Vinay Rai--- Load PO Item Details ------for style---------------------------------
            If Val(strTrxTypeID) = 11 And Val(strMaterialType) = 1 Then
                strQry &= "         " & Chr(253) & "            " & _
                    " Select POHdr.pRowID as POID, POHdr.BuyerPONo  + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS BuyerPONo, " & _
                    " POHdr.IIPONo, POHdr.BuyerPODt, POHdr.ReciptDate, POItemHdr.pRowID as POItemHdrID, ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt) As DeliveryBy, " & _
                    " POItemDtl.pRowID as POItemDtlID, " & _
                    " ISNULL(POItemHdrSizeDtl.OrderQty,POItemHdr.Qty*POItemDtl.QtySet) As OrderQty, " & _
                    " " & _
                    " cDtl.pRowID As ChallanDtlID, ISNULL(cDtl.SizeID,'') As SizeID, " & _
                    " cPODtl.pRowID As ChallanPODtlID, cPODtl.Qty, cPODtl.PhysicalQty, cPODtl.AcceptedQty,cPODtl.IsRcvQtyApprove, " & _
                    " RecdQty = (Case When vPO.RecdQty > cPODtl.Qty Then vPO.RecdQty - cPODtl.Qty Else 0 End), " & _
                    " 0 As RemoveFlag, 0 As recDirty,0 As GSM,0 As IsGSMApplicable " & _
                    " From ChallanDtl cDtl " & _
                    " Inner Join ChallanPODtl cPODtl on cPODtl.ChallanDtlID = cDtl.pRowID " & _
                    " Inner Join POItemDtl On POItemDtl.pRowID = cPODtl.POItemDtlID " & _
                    " Inner Join POItemHdr On POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                    " Inner Join POHdr On POHdr.pRowID = POItemHdr.POID " & _
                    " " & _
                    " Left join POItemDtlSizeDtl On POItemDtlSizeDtl.POItemHdrID = POItemDtl.POItemHdrID And POItemDtlSizeDtl.POItemDtlID = POItemDtl.pRowID " & _
                    "           And ISNULL(POItemDtlSizeDtl.ItemSizeID,'') = ISNULL(cDtl.SizeID,'') " & _
                    " Left join POItemHdrSizeDtl On POItemHdrSizeDtl.POItemHdrID = POItemDtl.POItemHdrID " & _
                    "           And ISNULL(POItemHdrSizeDtl.SizeID,'') = ISNULL(POItemDtlSizeDtl.SetSizeID,'') " & _
                    " " & _
                    " Left join StockVendorPOReceipts vPO On vPO.POItemDtlID = POItemDtl.pRowID And ISNULL(vPO.SizeID,'') = ISNULL(cDtl.SizeID,'') " & _
                    " " & _
                    " Where cDtl.ChallanHdrID = '" & Trim(dtHdr.Rows(0).Item("ChallanHdrID")) & "' " & _
                    "           And cDtl.ItemID = '" & Trim(dtHdr.Rows(0).Item("ItemID")) & "' " & _
                    "           And ISNULL(cDtl.ColorID,'') = '" & Trim(dtHdr.Rows(0).Item("ColorID")) & "' " & _
                    " Order by POItemDtlID, ISNULL(cDtl.SizeID,'') "

            ElseIf InStr("__54__34__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then
                strQry &= "         " & Chr(253) & "            " & _
                    " Select vHdr.pRowID as POID,ISNULL(vHdr.IIVPoNo,'') as IIPONo,vHdr.IIVPoNo as BuyerPONo, " & _
                    " vHdr.vPoDate BuyerPODt,'' ReciptDate, vHdr.pRowID as POItemHdrID, ISNULL(vHdr.DelvDate,'') As DeliveryBy, " & _
                    " vHdr.pRowID as POItemDtlID, " & _
                    " Sum(vIdtl.qty) As OrderQty, " & _
                    " " & _
                    " cDtl.pRowID As ChallanDtlID, ISNULL(cDtl.SizeID,'') As SizeID, " & _
                    " cPODtl.pRowID As ChallanPODtlID, cPODtl.Qty, cPODtl.PhysicalQty, cPODtl.AcceptedQty,cPODtl.IsRcvQtyApprove, " & _
                    " RecdQty = 0, " & _
                    " 0 As RemoveFlag, 0 As recDirty,0 As GSM,0 As IsGSMApplicable " & _
                    " From ChallanDtl cDtl " & _
                    " Inner Join ChallanPODtl cPODtl on cPODtl.ChallanDtlID = cDtl.pRowID " & _
                    " Inner Join vPOHdr vHdr On vHdr.pRowID = cPODtl.vPOInputItemDtlId " & _
                    " Inner Join  vpoinputmaterialdtl vIdtl on  vIdtl.vpohdrid=vHdr.pRowID " & _
                    " Where cDtl.ChallanHdrID = '" & strChallanHdrID & "' " & _
                    " And vIdtl.MaterialID = '" & Trim(dtHdr.Rows(0).Item("ItemID")) & "' " & _
                    " And ISNULL(cDtl.ColorID,'') = '" & Trim(dtHdr.Rows(0).Item("ColorID")) & "' " & _
                    " Group by vHdr.pRowID,vHdr.IIVPoNo,vHdr.vPoDate,vHdr.DelvDate,cDtl.pRowID,cDtl.SizeID," & _
                    " cPODtl.pRowID,cPODtl.Qty, cPODtl.PhysicalQty, cPODtl.AcceptedQty,cPODtl.IsRcvQtyApprove "
            ElseIf Val(strTrxTypeID) = 24 OrElse Val(strTrxTypeID) = 26 Then
                strQry &= "         " & Chr(253) & "            " & _
                    " Select vHdr.pRowID as POID,ISNULL(vHdr.IIVPoNo,'') as IIPONo,vHdr.IIVPoNo as BuyerPONo, " & _
                    " vHdr.vPoDate BuyerPODt,'' ReciptDate, vHdr.pRowID as POItemHdrID, ISNULL(vHdr.DelvDate,'') As DeliveryBy, " & _
                    " vHdr.pRowID as POItemDtlID, " & _
                    " /*Sum(vIdtl.qty) As OrderQty,*/ " & _
                    " vIdtl.qty - ISNULL((Select Isnull(Sum(po.Qty),0) " & _
                    "                       From ChallanPoDtl po " & _
                    "                       Inner Join ChallanDtl dtl On dtl.pRowID = po.ChallanDtlID " & _
                    "                       Inner Join ChallanHdr hdr On hdr.pRowID = dtl.ChallanHdrID And hdr.TrxType = '24'" & _
                    "                       Where po.VpoInputItemDtlId = vIdtl.pRowID And po.ChallanDtlID <> cDtl.pRowID),0) As OrderQty, " & _
                    " " & _
                    " cDtl.pRowID As ChallanDtlID, ISNULL(cDtl.SizeID,'') As SizeID, " & _
                    " cPODtl.pRowID As ChallanPODtlID, cPODtl.Qty, cPODtl.PhysicalQty, cPODtl.AcceptedQty,cPODtl.IsRcvQtyApprove, " & _
                    " RecdQty = 0, " & _
                    " 0 As RemoveFlag, 0 As recDirty,0 As GSM,0 As IsGSMApplicable, " & _
                    " ISNULL(MRPHDR.pRowID,'') As MRPID " & _
                    " From ChallanDtl cDtl " & _
                    " Inner Join ChallanPODtl cPODtl on cPODtl.ChallanDtlID = cDtl.pRowID " & _
                    " Inner Join vpoInputmaterialdtl vIdtl on vIdtl.pRowID=cPODtl.vpoInputItemDtlID " & _
                    " Inner Join VpoMrpRef vMRef on vMref.pRowID=vIdtl.VPOMRPRefID " & _
                    " Left Join  POMRPCOSTSheet CS on CS.pRowID=vMRef.MRPCostSheetID " & _
                    " Left Join POMRPHdr MRPHDR on CS.POMRPHdrID=MRPHDR.pRowID" & _
                    " Inner Join vPOHdr vHdr On vHdr.pRowID = vMref.VPoHdrId " & _
                    " Where cDtl.ChallanHdrID = '" & Trim(dtHdr.Rows(0).Item("ChallanHdrID")) & "' " & _
                    " And vIdtl.MaterialID = '" & Trim(dtHdr.Rows(0).Item("ItemID")) & "' " & _
                    " And ISNULL(cDtl.ColorID,'') = '" & Trim(dtHdr.Rows(0).Item("ColorID")) & "' " & _
                    " Group by vHdr.pRowID,vHdr.IIVPoNo,vHdr.vPoDate,vHdr.DelvDate,cDtl.pRowID,cDtl.SizeID," & _
                    " cPODtl.pRowID,cPODtl.Qty, cPODtl.PhysicalQty, cPODtl.AcceptedQty,cPODtl.IsRcvQtyApprove, ISNULL(MRPHDR.pRowID,''), vIdtl.qty, vIdtl.pRowID "
            ElseIf Val(strTrxTypeID) = 23 Then
                strQry &= "         " & Chr(253) & "            " & _
                    " Select vHdr.pRowID as POID,ISNULL(vHdr.IIVPoNo,'') as IIPONo,vHdr.IIVPoNo as BuyerPONo, " & _
                    " vHdr.vPoDate BuyerPODt,'' ReciptDate, vHdr.pRowID as POItemHdrID, ISNULL(vHdr.DelvDate,'') As DeliveryBy, " & _
                    " vHdr.pRowID as POItemDtlID, " & _
                    " /*Sum(vIdtl.Issueqty) As OrderQty,*/ " & _
                    " vIdtl.Issueqty -  ISNULL((Select Isnull(Sum(po.Qty),0) " & _
                        "                       From challanPoDtl po " & _
                        "                       Inner Join ChallanDtl dtl On dtl.pRowID = po.ChallanDtlID " & _
                        "                       Inner Join ChallanHdr hdr On hdr.pRowID = dtl.ChallanHdrID And hdr.TrxType = '23'" & _
                        "                       Where po.VpoInputItemDtlId=vIdtl.pRowID And po.ChallanDtlID <> cDtl.pRowID),0) As OrderQty," & _
                    " " & _
                    " cDtl.pRowID As ChallanDtlID, ISNULL(cDtl.SizeID,'') As SizeID, " & _
                    " cPODtl.pRowID As ChallanPODtlID, cPODtl.Qty, cPODtl.PhysicalQty, cPODtl.AcceptedQty,cPODtl.IsRcvQtyApprove, " & _
                    " RecdQty = 0, " & _
                    " 0 As RemoveFlag, 0 As recDirty,0 As GSM,0 As IsGSMApplicable " & _
                    " From ChallanDtl cDtl " & _
                    " Inner Join ChallanPODtl cPODtl on cPODtl.ChallanDtlID = cDtl.pRowID " & _
                    " Inner Join vpoRawMaterial vIdtl on vIdtl.pRowID=cPODtl.vpoInputItemDtlID " & _
                    " Inner Join VpoItemDtl vMRef on vMref.pRowID=vIdtl.VpoItemDtlId " & _
                    " Inner Join vPOHdr vHdr On vHdr.pRowID = vMref.VPoHdrId " & _
                    " Where cDtl.ChallanHdrID = '" & Trim(dtHdr.Rows(0).Item("ChallanHdrID")) & "' " & _
                    " And vIdtl.rMaterialID = '" & Trim(dtHdr.Rows(0).Item("ItemID")) & "' " & _
                    " And ISNULL(cDtl.ColorID,'') = '" & Trim(dtHdr.Rows(0).Item("ColorID")) & "' " & _
                    " Group by vHdr.pRowID,vHdr.IIVPoNo,vHdr.vPoDate,vHdr.DelvDate,cDtl.pRowID,cDtl.SizeID," & _
                    " cPODtl.pRowID,cPODtl.Qty, cPODtl.PhysicalQty, cPODtl.AcceptedQty,cPODtl.IsRcvQtyApprove, vIdtl.pRowID, vIdtl.Issueqty "
            ElseIf Val(strTrxTypeID) = 14 Then
                strQry &= "         " & Chr(253) & "            " & _
                    " Select vHdr.pRowID as POID,ISNULL(vHdr.IIVPoNo,'') as IIPONo,vHdr.IIVPoNo as BuyerPONo, " & _
                    " vHdr.vPoDate BuyerPODt,'' ReciptDate, vHdr.pRowID as POItemHdrID, ISNULL(vHdr.DelvDate,'') As DeliveryBy, " & _
                    " vHdr.pRowID as POItemDtlID, " & _
                    " Sum(vIdtl.qty) As OrderQty, " & _
                    " " & _
                    " cDtl.pRowID As ChallanDtlID, ISNULL(cDtl.SizeID,'') As SizeID, " & _
                    " cPODtl.pRowID As ChallanPODtlID, cPODtl.Qty, cPODtl.PhysicalQty, cPODtl.AcceptedQty,cPODtl.IsRcvQtyApprove, " & _
                    " RecdQty = 0, " & _
                    " 0 As RemoveFlag, 0 As recDirty,Isnull(vIdtl.GSM,0) As GSM,Isnull(vIdtl.IsGSMApplicable,0) As IsGSMApplicable, " & _
                    " ISNULL(MRPHDR.pRowID,'') As MRPID" & _
                    " From ChallanDtl cDtl " & _
                    " Inner Join ChallanPODtl cPODtl on cPODtl.ChallanDtlID = cDtl.pRowID " & _
                    " Inner Join vpoOutPutmaterialdtl vIdtl on vIdtl.pRowID=cPODtl.vpoInputItemDtlID " & _
                    " Inner Join VpoMrpRef vMRef on vMref.pRowID=vIdtl.VPOMRPRefID " & _
                    " Left Join  POMRPCOSTSheet CS on CS.pRowID=vMRef.MRPCostSheetID " & _
                    " Left Join POMRPHdr MRPHDR on CS.POMRPHdrID=MRPHDR.pRowID" & _
                    " Inner Join vPOHdr vHdr On vHdr.pRowID = vMref.VPoHdrId " & _
                    " Where cDtl.ChallanHdrID = '" & Trim(dtHdr.Rows(0).Item("ChallanHdrID")) & "' " & _
                    " And vIdtl.MaterialID = '" & Trim(dtHdr.Rows(0).Item("ItemID")) & "' " & _
                    " And ISNULL(cDtl.ColorID,'') = '" & Trim(dtHdr.Rows(0).Item("ColorID")) & "' " & _
                    " Group by vHdr.pRowID,vHdr.IIVPoNo,vHdr.vPoDate,vHdr.DelvDate,cDtl.pRowID,cDtl.SizeID," & _
                    " cPODtl.pRowID,cPODtl.Qty, cPODtl.PhysicalQty, cPODtl.AcceptedQty,cPODtl.IsRcvQtyApprove,vIdtl.GSM ,vIdtl.IsGSMApplicable, ISNULL(MRPHDR.pRowID,'') "
            Else
                strQry &= "         " & Chr(253) & "            " & _
                    "  Select vHdr.pRowID as POID,ISNULL(vHdr.IIVPoNo,'') as IIPONo,vHdr.IIVPoNo as BuyerPONo, " & _
                    " vHdr.vPoDate BuyerPODt,'' ReciptDate, vIDtl.pRowID as POItemHdrID, ISNULL(vHdr.DelvDate,'') As DeliveryBy, " & _
                    " vIDtl.pRowID as POItemDtlID, "
                If Val(strTrxTypeID) <> 23 Then
                    'strQry &= " ISNULL(vIdtl.OrderQty,0) As OrderQty, "
                    strQry &= " ISNULL(vIdtl.OrderQty,0) - ISNULL((Select Isnull(Sum(po.AcceptedQty),0) " & _
                        "                                       From challanPoDtl po " & _
                        "                                       Where po.VpoItemDtlId=vIdtl.pRowID And po.ChallanDtlID <> cDtl.pRowID),0) As OrderQty,"
                Else
                    strQry &= " ISNULL(vIdtl.IssueQty,0) As OrderQty, "
                End If

                strQry &= " " & _
                        " cDtl.pRowID As ChallanDtlID, ISNULL(cDtl.SizeID,'') As SizeID, " & _
                        " cPODtl.pRowID As ChallanPODtlID, cPODtl.Qty, cPODtl.PhysicalQty, cPODtl.AcceptedQty,cPODtl.IsRcvQtyApprove, " & _
                        " RecdQty = 0, " & _
                        " 0 As RemoveFlag, 0 As recDirty,Isnull(vIDtl.GSM,0) As GSM,Isnull(vIDtl.IsGSMApplicable,0) As IsGSMApplicable " & _
                        " From ChallanDtl cDtl " & _
                        " Inner Join ChallanPODtl cPODtl on cPODtl.ChallanDtlID = cDtl.pRowID " & _
                        " Inner Join VPOItemDtl vIDtl On vIDtl.pRowID = cPODtl.vPOItemDtlID " & _
                        " Inner Join vPOHdr vHdr On vHdr.pRowID = vIDtl.vPohdrID " & _
                        " " & _
                        " Where cDtl.ChallanHdrID = '" & Trim(dtHdr.Rows(0).Item("ChallanHdrID")) & "' " & _
                        " And cDtl.ItemID = '" & Trim(dtHdr.Rows(0).Item("ItemID")) & "' " & _
                        " And ISNULL(cDtl.ColorID,'') = '" & Trim(dtHdr.Rows(0).Item("ColorID")) & "' "

                ' In case of Receipt from Processor load size wise data - Mohit, 23 jan 2016
                strQry &= IIf(strTrxTypeID = "13", " And ISNULL(cDtl.SizeID,'') = '" & Trim(dtHdr.Rows(0).Item("MatWidth")) & "' ", "")

                strQry &= " Order by POItemDtlID, ISNULL(cDtl.SizeID,'') "
            End If
         
            ' ------------------------------------------------------------------
            ds = CommonFxn.GetData(strQry)
            dtDtl = ds.Tables(0)
            dtItem = ds.Tables(1)

            ' ===========================================================================================================

        End Sub
        Public Function GetSizeString() As String
            Dim i As Integer
            Dim strSzStringDs, strSzStringID As String

            ' ----- Build Size String ------------------------------------------
            strSzStringDs = "" : strSzStringID = ""
            For i = 0 To dtDtl.Rows.Count - 1
                strSzStringDs &= IIf(Trim(strSzStringDs) = "", "", "|") & Trim(dtDtl.Rows(i).Item("SizeDescr"))
                strSzStringID &= IIf(Trim(strSzStringID) = "", "", "|") & Trim(dtDtl.Rows(i).Item("SizeID"))
            Next
            ' ---------------------------------------------------------------
            Return strSzStringID & "~" & strSzStringDs
        End Function
#End Region

#Region " Display Data "

#Region " Display Challan Header Data "
        Public Sub DisplayChallanHeader()
            Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")
            '' ----- Captions -------------------------------------------

            FrontObject.GetPageHeader("StockTranxEntry", False, False, 5, 1, strTrxTypeDs, "<input id='btnbck' class='InputTopButton' style='width: 46px; height: 22px' onclick='javascript:CloseME()' type='button' value='Exit' name='btnbck' />&nbsp; ")
            Response.Write("<tr><td colspan='6' class='BorderBottom'><br></td></tr>")


            '' ----- Stores, Challan No., Stock Date --------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap width='2%' class='BorderLeft BorderRight BorderBottom questext' valign='middle'>&nbsp;" & IIf(InStr("__26__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0, "From", "To") & " Stores&nbsp;</td>")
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

            '' ----- Processor, Processor Challan Ref No., Processor Challan Ref Date -------By--Vinay Kr Rai-------11/Oct/2014------
            If InStr("__13__53__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then
                Response.Write("<tr>")
                Response.Write("<td nowrap width='2%' class='BorderLeft BorderRight BorderBottom questext' valign='middle'>")
                Response.Write("&nbsp;From Processor&nbsp;")
                Response.Write("</td>")

                Response.Write("<td width='38%' class='BorderRight BorderBottom'>")
                Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "PROCESS" & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("VendorID")) & Chr(34) & ")' class='questions'>")
                Response.Write("" & Trim(dtHdr.Rows(0).Item("VendorName")) & "</a>&nbsp;")
                Response.Write("</td>")


                Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext' valign='middle' nowrap>&nbsp;Challan Ref. No.&nbsp;</td>")
                Response.Write("<td width='28%' class='BorderRight BorderBottom questext'>")
                Response.Write("&nbsp;" & Trim(dtHdr.Rows(0).Item("ChallanRefNo")) & "&nbsp;")
                Response.Write("</td>")
                Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext' valign='middle' nowrap>&nbsp;Ref. Date&nbsp;</td>")
                Response.Write("<td width='28%' class='BorderRight BorderBottom questext'>")
                Response.Write("&nbsp;" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ChallanRefDt"), intDtFormat) & "&nbsp;")
                Response.Write("</td>")

                Response.Write("</tr>")
            End If

            '' ----- Jobworker, Jobworker Challan Ref No., Jobworker Challan Ref Date -------By--Vinay Kr Rai-------11/Oct/2014------
            If InStr("__14__54__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then
                Response.Write("<tr>")
                Response.Write("<td nowrap width='2%' class='BorderLeft BorderRight BorderBottom questext' valign='middle'>")
                Response.Write("&nbsp;From Jobworker&nbsp;")
                Response.Write("</td>")

                Response.Write("<td width='38%' class='BorderRight BorderBottom'>")
                Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "JOBWO" & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("VendorID")) & Chr(34) & ")' class='questions'>")
                Response.Write("" & Trim(dtHdr.Rows(0).Item("VendorName")) & "</a>&nbsp;")
                Response.Write("</td>")


                Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext' valign='middle' nowrap>&nbsp;Challan Ref. No.&nbsp;</td>")
                Response.Write("<td width='28%' class='BorderRight BorderBottom questext'>")
                Response.Write("&nbsp;" & Trim(dtHdr.Rows(0).Item("ChallanRefNo")) & "&nbsp;")
                Response.Write("</td>")
                Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext' valign='middle' nowrap>&nbsp;Ref. Date&nbsp;</td>")
                Response.Write("<td width='28%' class='BorderRight BorderBottom questext'>")
                Response.Write("&nbsp;" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ChallanRefDt"), intDtFormat) & "&nbsp;")
                Response.Write("</td>")

                Response.Write("</tr>")
            End If
            '' ----- Vendor, Vendor Challan Ref No., Vendor Challan Ref Date --------------------
            If InStr("__11__36__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then
                Response.Write("<tr>")
                Response.Write("<td nowrap width='2%' class='BorderLeft BorderRight BorderBottom questext' valign='middle'>")
                Response.Write("&nbsp;" & IIf(Val(strTrxTypeID) = 11, "From", "To") & " Vendor&nbsp;")
                Response.Write("</td>")

                Response.Write("<td width='38%' class='BorderRight BorderBottom'>")
                Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "VEN" & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("VendorID")) & Chr(34) & ")' class='questions'>")
                Response.Write("" & Trim(dtHdr.Rows(0).Item("VendorName")) & "</a>&nbsp;")
                Response.Write("</td>")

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

            '' ----- Store, Issue Challan Ref No., Issue Challan Ref Date -------------------->
            If InStr("__26__31__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then
                Response.Write("<tr>")
                Response.Write("<td nowrap width='2%' class='BorderLeft BorderRight BorderBottom questext' valign='middle'>")
                Response.Write("&nbsp;" & IIf(Val(strTrxTypeID) = 31, "From", "To") & " Store</a>&nbsp;")
                Response.Write("</td>")

                Response.Write("<td width='38%' class='BorderRight BorderBottom'>")
                Response.Write("&nbsp;" & Trim(dtHdr.Rows(0).Item(IIf(Val(strTrxTypeID) = 31, "VendorName", "ToStoreName"))) & "</a>&nbsp;")
                Response.Write("</td>")

                If Val(strTrxTypeID) = 31 Then  ' Receipt from Store
                    Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext' valign='middle' nowrap>&nbsp;Issue " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~41~41")) & "&nbsp;</td>")
                    Response.Write("<td width='28%' class='BorderRight BorderBottom questext'>")
                    Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "CHLNENT" & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("ChallanRefID")) & Chr(34) & ")' class='AncHomePage'>")
                    Response.Write("" & Replace(dtHdr.Rows(0).Item("RefIssueChallanNo"), "'", "&#39;") & "</a>")
                    Response.Write("</td>")
                    Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext' valign='middle' nowrap>&nbsp;Issued on&nbsp;</td>")
                    Response.Write("<td width='28%' class='BorderRight BorderBottom questext'>")
                    Response.Write("&nbsp;" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("RefIssueChallanDt"), intDtFormat) & "&nbsp;")
                    Response.Write("</td>")
                ElseIf 1 = 2 Then 'Trim(dtHdr.Rows(0).Item("RefRecvChallanNo")) <> "" Then
                    'Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext' valign='middle' nowrap>&nbsp;Receipt " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~41~41")) & "&nbsp;</td>")
                    'Response.Write("<td width='28%' class='BorderRight BorderBottom questext'>")
                    'Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "CHLNENT" & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("RefRecvChallanID")) & Chr(34) & ")' class='AncHomePage'>")
                    'Response.Write("" & Replace(dtHdr.Rows(0).Item("RefRecvChallanNo"), "'", "&#39;") & "</a>")
                    'Response.Write("</td>")
                    'Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext' valign='middle' nowrap>&nbsp;Received on&nbsp;</td>")
                    'Response.Write("<td width='28%' class='BorderRight BorderBottom questext'>")
                    'Response.Write("&nbsp;" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("RefRecvChallanDt"), intDtFormat) & "&nbsp;")
                    'Response.Write("</td>")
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
                Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "CUS" & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("VendorID")) & Chr(34) & ")' class='questions'>")
                Response.Write("" & Trim(dtHdr.Rows(0).Item("VendorName")) & "</a>&nbsp;")
                Response.Write("</td>")
                Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext' valign='middle' nowrap>&nbsp;Invoice No.&nbsp;</td>")
                Response.Write("<td width='28%' class='BorderRight BorderBottom questext'>")
                Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "INVE" & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("InvoiceRefID")) & Chr(34) & ")' class='AncHomePage'>")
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
        Public Sub DisplayItemDetails()
            Dim strValue, sGSMNumber As String
            sGSMNumber = ""
            ' -- Table Heading -------------------------------------------------
            Response.Write("<table cellspacing='0' cellpadding='2' width='600px' border='0' align='center'>")
            Response.Write("<tr class='silver' height='22'>")
            Response.Write("<td colspan='4' class='BorderLeftSilver BorderTopSilver BorderBottom'>")
            Response.Write("<a id='Items' name='Items' class='questext Bold SmallCaps'>&nbsp;" & IIf(Val(strMaterialType) = 1, "Item", "Material") & " Details&nbsp;</a>")
            Response.Write("</td>")
            Response.Write("<td nowrap width='5%' colspan='2' align='right' class='BorderRightSilver BorderTopSilver BorderBottom'>")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------

            ' -- Item Code -----------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap width='2%' valign='middle' class='BorderLeftSilver BorderRight BorderTop questext'>&nbsp;" & IIf(Val(strMaterialType) = 1, "Item", "Material") & " Code&nbsp;</td>")
            Response.Write("<td nowrap width='28%' colspan='1' class='BorderRight BorderTop Bold'>")

            If Val(strMaterialType) = 1 Then Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "SET" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("ItemID") & Chr(34) & ", " & Chr(34) & Chr(34) & ")' class='questions'>")
            If Val(strMaterialType) = 0 Then Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "MATERIALENT" & Chr(34) & "," & Chr(34) & dtHdr.Rows(0).Item("ProductID") & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("CategoryID") & Chr(34) & "," & Chr(34) & dtHdr.Rows(0).Item("ItemID") & Chr(34) & ", " & Chr(34) & Chr(34) & ")' class='questions'>")
            strValue = FrontObject.removeZeros(dtHdr.Rows(0).Item("ItemNo"), 2)
            If Trim(dtHdr.Rows(0).Item("ItemRef")) <> "" Then strValue &= " (" & Trim(dtHdr.Rows(0).Item("ItemRef")) & ")"
            Response.Write(strValue & "</a>&nbsp;</td>")

            If dtHdr.Rows(0).Item("IsColor") > 0 And Trim(dtHdr.Rows(0).Item("ColorDescr")) <> "" Then
                Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderTop questext'>&nbsp;Color&nbsp;</td>")
                Response.Write("<td nowrap width='28%' colspan='1' class='BorderRight BorderTop questext Bold'>")
                Response.Write("" & Trim(dtHdr.Rows(0).Item("ColorDescr")) & "&nbsp;</td>")
            End If
            If Val(strMaterialType) = 1 Then Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderTop questext'>&nbsp;Product&nbsp;</td>")
            If Val(strMaterialType) = 0 Then Response.Write("<td nowrap width='2%' valign='middle' class='BorderRight BorderTop questext'>&nbsp;Material Type&nbsp;</td>")
            Response.Write("<td nowrap " & IIf(dtHdr.Rows(0).Item("IsColor") > 0 And Trim(dtHdr.Rows(0).Item("ColorDescr")) <> "", "width='38%' colspan='1'", "width='68%' colspan='3'") & " class='BorderRightSilver BorderTop questext'>")
            Response.Write("" & Trim(dtHdr.Rows(0).Item("ProductName")) & "&nbsp;</td>")
            Response.Write("<input type='hidden' id='hdItemID' name='hdItemID' value='" & Trim(dtHdr.Rows(0).Item("ItemID")) & "' />")
            Response.Write("<input type='hidden' id='hdColorID' name='hdColorID' value='" & Trim(dtHdr.Rows(0).Item("ColorID")) & "' />")
            Response.Write("<input type='hidden' name='hdSizeGroup' id='hdSizeGroup' value='" & Trim(dtHdr.Rows(0).Item("SizeGroupID")) & "' />")
            Response.Write("<input type='hidden' id='hdProductID' name='hdProductID' value='" & Trim(dtHdr.Rows(0).Item("ProductID")) & "' />")
            Response.Write("<input type='hidden' id='hdItemColor' name='hdItemColor' value='" & dtHdr.Rows(0).Item("IsColor") & "' />")
            Response.Write("<input type='hidden' id='hdItemSize' name='hdItemSize' value='" & dtHdr.Rows(0).Item("IsSize") & "' />")
            Response.Write("<input type='hidden' id='hdItemExpiry' name='hdItemExpiry' value='" & dtHdr.Rows(0).Item("IsExpiry") & "' />")

            'GSM Applicable-----18May2015
            Response.Write("<input type='hidden' id='hdIsGSM' name='hdIsGSM' value='" & Val(dtHdr.Rows(0).Item("IsGSMApplicable")) & "' />")
            Response.Write("<input type='hidden' id='hdGSM' name='hdGSM' value='" & Val(dtHdr.Rows(0).Item("GSM")) & "' />")

            strValue = GetSizeString()
            Response.Write("<input type='hidden' name='hdSizeString' id='hdSizeString' value='" & strValue & "' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------

            ' -- Item Description ----------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap width='5%' valign='top' class='BorderLeftSilver BorderRight BorderTop questext'>&nbsp;Description&nbsp;</td>")
            Response.Write("<td nowrap width='95%' colspan='5' class='BorderRightSilver BorderTop questext'>")
            Response.Write("" & Replace(Replace(Replace(dtHdr.Rows(0).Item("ItemDescr"), "'", "&#39;"), Chr(10), ""), Chr(13), "<br />") & "&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------
            ' =====================================================================================================


            ' -- GSM Description ----------------------------------------------
            If Val(dtHdr.Rows(0).Item("IsGSMApplicable")) > 0 Then
                Response.Write("<tr>")
                Response.Write("<td nowrap width='5%' valign='top' class='BorderLeftSilver BorderRight BorderTop questext'>&nbsp;GSM&nbsp;</td>")
                Response.Write("<td nowrap width='95%' colspan='5' class='BorderRightSilver BorderTop questext'>")
                Response.Write("" & Val(dtHdr.Rows(0).Item("GSM")) & "&nbsp;")
                Response.Write("</td>")
                Response.Write("</tr>")
            End If
            Response.Write("<tr><td colspan='6' align='right' class='FourPX BorderTopSilver'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub
#End Region

#Region " Display PO Grid "
        Public Sub DisplayPODetails()
            ' -- Table Heading -------------------------------------------------
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0' align='center'>")
            Response.Write("<tr class='silver' height='22'>")
            Response.Write("<td colspan='4' class='BorderLeftSilver BorderTopSilver BorderBottom'>")
            Response.Write("<a id='Items' name='Items' class='questext Bold SmallCaps'>&nbsp;Purchase Order Details&nbsp;</a>")
            Response.Write("</td>")
            Response.Write("<td nowrap width='5%' colspan='2' align='right' class='BorderRightSilver BorderTopSilver BorderBottom'>")
            If btnUpdate.Visible And intMode > 0 Then
                Response.Write("<a class='AncHomePage' href='javascript:StockTransactionPO_AddVendorPO()'>Add PO</a>")
            End If
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------

            ' =========== Qty =====================================================================================
            Response.Write("<tr id='trStockValues'>")
            Response.Write("<td nowrap width='95%' colspan='4' valign='top' align='center' class='BorderLeftSilver BorderBottomSilver BorderRight FourPX' id='tdQty'>")
            Response.Write("<table id='StockTransactionPO_Table' name='StockTransactionPO_Table' width='100%' cellspacing='0' cellpadding='2' border='0'></table><br />")
            'Response.Write("<table class='MultiListItem' name='tblPO' id='tblPO' onload='LoadVendorPODetail()' width='100%' cellpadding='2' cellspacing='0' font='Arial' border='1' bordercolor='silver'></table>")
            Response.Write("</td>")
            Response.Write("<td nowrap width='5%' colspan='2' valign='bottom' align='right' class='BorderBottomSilver BorderRightSilver FourPX'>&nbsp;")
            If btnUpdate.Visible And intMode > 0 Then
                Response.Write("<input name='btnSaveMe' id='btnSaveMe' class='InputButtonBorder XXSmall' style='width: 60px; height: 22px' onclick='javascript:CallSubmit()' type='button' value='Save' />")
            End If
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------

            ' Response.Write("<tr><td colspan='5' align='right' class='FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub
        Public Sub DisplayPOGrid()
            Dim intPOItSzLoop, intSzLoop As Integer
            Dim strPOItemDtlID, strValueID, strValueDs As String
            Dim drSz() As DataRow

            ' ===== Put Details =======================================================================================
            intPOItSzLoop = 0
            While intPOItSzLoop < dtItem.Rows.Count
                ' -- Build Row Key -------------------------------------------------
                strPOItemDtlID = Trim(dtItem.Rows(intPOItSzLoop).Item("POItemDtlID"))
                ' ------------------------------------------------------------------

                ' -- Build PO String -----------------------------------------------
                strValueDs = Format(intPOItSzLoop + 1, "0") & "|" _
                    & Trim(dtItem.Rows(intPOItSzLoop).Item("POID")) _
                    & "|" & Trim(dtItem.Rows(intPOItSzLoop).Item("POItemHdrID")) _
                    & "|" & Trim(dtItem.Rows(intPOItSzLoop).Item("POItemDtlID"))
                If Trim(dtItem.Rows(intPOItSzLoop).Item("BuyerPONo")) <> "" Then
                    strValueDs &= "|" & Replace(Trim(dtItem.Rows(intPOItSzLoop).Item("BuyerPONo")), "'", "&#039;")
                Else : strValueDs &= "|" & Trim(dtItem.Rows(intPOItSzLoop).Item("IIPONo"))
                End If
                If Not IsDBNull(dtItem.Rows(intPOItSzLoop).Item("BuyerPODt")) Then
                    strValueDs &= "|" & CommonFxn.DateCheck.DateToString(dtItem.Rows(intPOItSzLoop).Item("BuyerPODt"), intDtFormat)
                Else : strValueDs &= "|" & CommonFxn.DateCheck.DateToString(dtItem.Rows(intPOItSzLoop).Item("ReciptDate"), intDtFormat)
                End If
                strValueDs &= "|" & CommonFxn.DateCheck.DateToString(dtItem.Rows(intPOItSzLoop).Item("DeliveryBy"), intDtFormat)
                ' ------------------------------------------------------------------

                ' -- Fetch Size wise Quantities ------------------------------------
                For intSzLoop = 0 To dtDtl.Rows.Count - 1
                    drSz = dtItem.Select(" POItemDtlID = '" & Trim(dtItem.Rows(intPOItSzLoop).Item("POItemDtlID")) & "' " & _
                        " And SizeID = '" & Trim(dtDtl.Rows(intSzLoop).Item("SizeID")) & "' ")
                    If drSz.Length > 0 Then
                        strValueDs &= "|" & drSz(0).Item("ChallanPODtlID") & "~" & Trim(dtDtl.Rows(intSzLoop).Item("SizeID")) _
                            & "~" & Format(drSz(0).Item("OrderQty"), "0.##") _
                            & "~" & Format(drSz(0).Item("RecdQty"), "0.##") _
                            & "~" & Format(drSz(0).Item("Qty"), "0.##") _
                            & "~" & Format(drSz(0).Item("PhysicalQty"), "0.##") _
                            & "~" & Format(drSz(0).Item("AcceptedQty"), "0.##")
                    Else : strValueDs &= "|New" & Format(intPOItSzLoop + 1, "0") & Trim(dtDtl.Rows(intSzLoop).Item("SizeID")) _
                                & "~" & Trim(dtDtl.Rows(intSzLoop).Item("SizeID")) _
                                & "~0~0~0~0~0"
                    End If
                Next
                ' ------------------------------------------------------------------

                ' -- Add Row to Grid -----------------------------------------------
                strValueID = Trim(dtItem.Rows(intPOItSzLoop).Item("POItemDtlID"))
                If Trim(strValueID) = "" Then strValueID = "New" & Format(intPOItSzLoop + 1, "0")
                Response.Write("tblPO.addItem('" & Replace(strValueDs, "'", "&#039;") & "', '" & strValueID & "');" & vbNewLine)
                ' ------------------------------------------------------------------

                ' -- Skip Records for the Row Key ----------------------------------
                Do While intPOItSzLoop < dtItem.Rows.Count
                    If strPOItemDtlID <> Trim(dtItem.Rows(intPOItSzLoop).Item("POItemDtlID")) Then Exit Do
                    intPOItSzLoop += 1
                Loop
                ' ------------------------------------------------------------------
            End While
            ' ===== End - Put Details =================================================================================
        End Sub
        Public Sub DisplayPOGridItemRow()
            Dim intSzLoop As Integer
            Dim strValueDs As String

            ' -- Build Row Key -------------------------------------------------
            strValueDs = "1||||||"
            For intSzLoop = 0 To dtDtl.Rows.Count - 1
                strValueDs &= "|" & "" _
                    & "~" & Trim(dtDtl.Rows(intSzLoop).Item("SizeID")) _
                    & "~" & Format(0, "0.##") _
                    & "~" & Format(0, "0.##") _
                    & "~" & Format(dtDtl.Rows(intSzLoop).Item("Qty"), "0.##") _
                    & "~" & Format(dtDtl.Rows(intSzLoop).Item("PhysicalQty"), "0.##") _
                    & "~" & Format(dtDtl.Rows(intSzLoop).Item("AcceptedQty"), "0.##")
            Next
            ' ------------------------------------------------------------------

            ' -- Put Row -------------------------------------------------------
            Response.Write("tblPO.addItem('" & Replace(strValueDs, "'", "&#039;") & "', '##ITEM##');" & vbNewLine)
            ' ------------------------------------------------------------------
        End Sub
        Public Sub DisplayPOGridHeading()
            Dim strValue As String
            strValue = ""

            '=========== Set Grid Heading =======================================================================================
            ' -- Left Columns --------------------------------------------------
            Response.Write("var jColHead='', jQtyString='', jSizeString='';" & vbNewLine)
            Response.Write("jColHead = '&nbsp;|PO No.|PO Date|Deliver by';" & vbNewLine)
            ' ------------------------------------------------------------------

            ' -- Size Strng ----------------------------------------------------
            Response.Write("if(document.Form1.hdSizeString != null) jSizeString += document.Form1.hdSizeString.value;" & vbNewLine)
            ' ------------------------------------------------------------------

            ' -- Qty String ----------------------------------------------------
            strValue = "Ordered"
            strValue &= "|" & POFxn.GetChallanQtyCaption(strTrxTypeID) & "-T-D"
            strValue &= "|" & POFxn.GetChallanQtyCaption(strTrxTypeID)
            strValue &= IIf(blnAutoPhysicalQty, ", ", "|") & POFxn.GetChallanQtyCaption(strTrxTypeID, 1)
            strValue &= IIf(blnAutoAcceptedQty, ", ", "|") & POFxn.GetChallanQtyCaption(strTrxTypeID, 2)
            Response.Write("jQtyString = '" & Replace(strValue, "'", "&#39;") & "';" & vbNewLine)
            ' ------------------------------------------------------------------

            ' -- Put Heading Row -----------------------------------------------
            Response.Write("tblPO.setHeading(jColHead, jQtyString, jSizeString, " _
                & "" & intMode & ", " & intDtFormat & ", " _
                & "" & IIf(blnAutoPhysicalQty, "true", "false") & ", " _
                & "" & IIf(blnAutoAcceptedQty, "true", "false") & ");" & vbNewLine)
            ' ------------------------------------------------------------------
            '====================================================================================================================
        End Sub

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetVendorPODetailsForReceipt(ByVal strPOItemDtlID As String, ByVal strItemID As String, ByVal strColorID As String, ByVal strSizeString As String, ByVal intRowCount As Integer) As String
            Dim strQry, strItemString As String
            Dim dsItem As DataSet

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            '-- Load PO Item Details ----------------------------------------
            strQry = " Select vPO.POID, vPO.IIPONo, vPO.ReciptDate, vPO.BuyerPONo, vPO.BuyerPODt, " & _
                " vPO.POItemHdrID, ISNULL(vPO.ExtendedDt,vPO.ConfirmDelDt) As DeliveryBy, " & _
                " vPO.POItemDtlID, vPO.ItemID, ISNULL(vPO.ColorID,'') As ColorID, ISNULL(vPO.SizeID,'') As SizeID, " & _
                " vPO.OrderQty, vPO.RecdQty " & _
                " From StockVendorPOReceipts vPO " & _
                " Where vPO.POItemDtlID = '" & Trim(strPOItemDtlID) & "' " & _
                "           And vPO.ItemID = '" & Trim(strItemID) & "' " & _
                "           And ISNULL(vPO.ColorID,'') = '" & Trim(strColorID) & "' " & _
                "           And vPO.OrderQty > vPO.RecdQty " & _
                " Order by ISNULL(vPO.SizeID,'') "


            dsItem = CommonFxn.GetData(strQry)
            If dsItem.Tables(0).Rows.Count < 1 Then Return ""
            ' ---------------------------------------------------------------

            ' ===== Build Item String =================================================================================
            Dim intPOItSzLoop, intSzLoop As Integer
            Dim strValueDs, arrSz() As String
            Dim drSz() As DataRow

            arrSz = strSizeString.Split("~")(0).Split("|")

            intPOItSzLoop = 0 : strItemString = ""
            While intPOItSzLoop < dsItem.Tables(0).Rows.Count
                ' -- Build Row Key -------------------------------------------------
                strPOItemDtlID = Trim(dsItem.Tables(0).Rows(intPOItSzLoop).Item("POItemDtlID"))
                ' ------------------------------------------------------------------

                ' -- Build PO String -----------------------------------------------
                strValueDs = Format(intPOItSzLoop + 1, "0") & "|" _
                    & Trim(dsItem.Tables(0).Rows(intPOItSzLoop).Item("POID")) _
                    & "|" & Trim(dsItem.Tables(0).Rows(intPOItSzLoop).Item("POItemHdrID")) _
                    & "|" & Trim(dsItem.Tables(0).Rows(intPOItSzLoop).Item("POItemDtlID"))
                If Trim(dsItem.Tables(0).Rows(intPOItSzLoop).Item("BuyerPONo")) <> "" Then
                    strValueDs &= "|" & Replace(Trim(dsItem.Tables(0).Rows(intPOItSzLoop).Item("BuyerPONo")), "'", "&#039;")
                Else : strValueDs &= "|" & Trim(dsItem.Tables(0).Rows(intPOItSzLoop).Item("IIPONo"))
                End If
                If Not IsDBNull(dsItem.Tables(0).Rows(intPOItSzLoop).Item("BuyerPODt")) Then
                    strValueDs &= "|" & CommonFxn.DateCheck.DateToString(dsItem.Tables(0).Rows(intPOItSzLoop).Item("BuyerPODt"), intDtFormat)
                Else : strValueDs &= "|" & CommonFxn.DateCheck.DateToString(dsItem.Tables(0).Rows(intPOItSzLoop).Item("ReciptDate"), intDtFormat)
                End If
                strValueDs &= "|" & CommonFxn.DateCheck.DateToString(dsItem.Tables(0).Rows(intPOItSzLoop).Item("DeliveryBy"), intDtFormat)
                ' ------------------------------------------------------------------

                ' -- Fetch Size wise Quantities ------------------------------------
                For intSzLoop = 0 To arrSz.Length - 1
                    drSz = dsItem.Tables(0).Select("POItemDtlID = '" & Trim(dsItem.Tables(0).Rows(intPOItSzLoop).Item("POItemDtlID")) & "' " _
                        & " And SizeID = '" & Trim(arrSz(intSzLoop)) & "' ")
                    If drSz.Length > 0 Then
                        strValueDs &= "|New" & Format(intPOItSzLoop + intRowCount + 1, "0") & Trim(arrSz(intSzLoop)) _
                            & "~" & Trim(arrSz(intSzLoop)) _
                            & "~" & Format(drSz(0).Item("OrderQty"), "0.##") _
                            & "~" & Format(drSz(0).Item("RecdQty"), "0.##") _
                            & "~" & Format(0, "0.##") _
                            & "~" & Format(0, "0.##") _
                            & "~" & Format(0, "0.##")
                    Else : strValueDs &= "|New" & Format(intPOItSzLoop + intRowCount + 1, "0") & Trim(arrSz(intSzLoop)) _
                                & "~" & Trim(arrSz(intSzLoop)) & "~0~0~0~0"
                    End If
                Next
                ' ------------------------------------------------------------------

                ' -- Add Row to Grid -----------------------------------------------
                strItemString &= IIf(Trim(strItemString) = "", "", "!-!") & strValueDs
                ' ------------------------------------------------------------------

                ' -- Skip Records for the Row Key ----------------------------------
                Do While intPOItSzLoop < dsItem.Tables(0).Rows.Count
                    If strPOItemDtlID <> Trim(dsItem.Tables(0).Rows(intPOItSzLoop).Item("POItemDtlID")) Then Exit Do
                    intPOItSzLoop += 1
                Loop
                ' ------------------------------------------------------------------
            End While
            ' ===== End - Put Details =================================================================================

            Return strItemString
        End Function
        '---------Added By Vinay Rai for supplier/processor------------ 
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetJobOrderDetailsForIssue(ByVal strPOItemDtlID As String, ByVal strItemID As String, ByVal strColorID As String, ByVal strSizeString As String, ByVal intRowCount As Integer) As String
            Dim strQry, strItemString As String
            Dim dsItem As DataSet

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            '-- Load JO  Details ----------------------------------------
            'strQry = " Select vhdr.pRowID as POID,vHdr.IIVPoNo IIPONo,vhdr.recAddDt as ReciptDate,vHdr.IIVPoNo as BuyerPONo , " & _
            '     " vhdr.recAddDt AS BuyerPODt,vIDtl.VPOhdrID as POItemHdrID , vHdr.DelvDAte DeliveryBy,vIdtl.pRowId as POItemDtlID , " & _
            '     "  vIdtl.ItemID, " & _
            '     " '' as ColorID,'' As SizeID,  vIdtl.issueqty OrderQty, 0 as " & _
            '  " RecdQty from vpohdr vHdr inner JOin VpoItemDtl vIDtl on vIdtl.VPOhdrid=vhdr.pRowId and ISnull(vIdtl.vpoItemDtlID,'')<>'' " & _
            '    " where vIdtl.pRowId='" & Trim(strPOItemDtlID) & "' " & _
            '     " and vIdtl.ItemID='" & Trim(strItemID) & "' "

            strQry = " Select vhdr.pRowID as POID,vHdr.IIVPoNo IIPONo,vhdr.recAddDt as ReciptDate,vHdr.IIVPoNo as BuyerPONo , " & _
               " vhdr.recAddDt AS BuyerPODt,vIDtl.VPOhdrID as POItemHdrID , vHdr.DelvDAte DeliveryBy,RM.pRowId as POItemDtlID , " & _
               "  RM.RMaterialID As ItemID, " & _
               " Isnull(RM.ColorID,'') as ColorID,Isnull(RM.Width,'') As SizeID,  RM.issueqty OrderQty, 0 as " & _
               " RecdQty  " & _
               "" & _
               "from vpohdr vHdr " & _
               "inner Join VpoItemDtl vIDtl on vIdtl.VPOhdrid=vhdr.pRowId " & _
               "Inner Join  VPORawMaterial RM on  RM.vpoItemDtlID=vIDtl.pRowid   " & _
               "  where RM.pRowId='" & Trim(strPOItemDtlID) & "' " & _
               " and RM.RMaterialID='" & Trim(strItemID) & "' "

            dsItem = CommonFxn.GetData(strQry)
            If dsItem.Tables(0).Rows.Count < 1 Then Return ""
            ' ---------------------------------------------------------------

            ' ===== Build Item String =================================================================================
            Dim intPOItSzLoop, intSzLoop As Integer
            Dim strValueDs, arrSz() As String
            Dim drSz() As DataRow

            arrSz = strSizeString.Split("~")(0).Split("|")

            intPOItSzLoop = 0 : strItemString = ""
            While intPOItSzLoop < dsItem.Tables(0).Rows.Count
                ' -- Build Row Key -------------------------------------------------
                strPOItemDtlID = Trim(dsItem.Tables(0).Rows(intPOItSzLoop).Item("POItemDtlID"))
                ' ------------------------------------------------------------------

                ' -- Build PO String -----------------------------------------------
                strValueDs = Format(intPOItSzLoop + 1, "0") & "|" _
                    & Trim(dsItem.Tables(0).Rows(intPOItSzLoop).Item("POID")) _
                    & "|" & Trim(dsItem.Tables(0).Rows(intPOItSzLoop).Item("POItemHdrID")) _
                    & "|" & Trim(dsItem.Tables(0).Rows(intPOItSzLoop).Item("POItemDtlID"))
                If Trim(dsItem.Tables(0).Rows(intPOItSzLoop).Item("BuyerPONo")) <> "" Then
                    strValueDs &= "|" & Replace(Trim(dsItem.Tables(0).Rows(intPOItSzLoop).Item("BuyerPONo")), "'", "&#039;")
                Else : strValueDs &= "|" & Trim(dsItem.Tables(0).Rows(intPOItSzLoop).Item("IIPONo"))
                End If
                If Not IsDBNull(dsItem.Tables(0).Rows(intPOItSzLoop).Item("BuyerPODt")) Then
                    strValueDs &= "|" & CommonFxn.DateCheck.DateToString(dsItem.Tables(0).Rows(intPOItSzLoop).Item("BuyerPODt"), intDtFormat)
                Else : strValueDs &= "|" & CommonFxn.DateCheck.DateToString(dsItem.Tables(0).Rows(intPOItSzLoop).Item("ReciptDate"), intDtFormat)
                End If
                strValueDs &= "|" & CommonFxn.DateCheck.DateToString(dsItem.Tables(0).Rows(intPOItSzLoop).Item("DeliveryBy"), intDtFormat)
                ' ------------------------------------------------------------------

                ' -- Fetch Size wise Quantities ------------------------------------
                For intSzLoop = 0 To arrSz.Length - 1
                    drSz = dsItem.Tables(0).Select("POItemDtlID = '" & Trim(dsItem.Tables(0).Rows(intPOItSzLoop).Item("POItemDtlID")) & "' " _
                        & " And SizeID = '" & Trim(arrSz(intSzLoop)) & "' ")
                    If drSz.Length > 0 Then
                        strValueDs &= "|New" & Format(intPOItSzLoop + intRowCount + 1, "0") & Trim(arrSz(intSzLoop)) _
                            & "~" & Trim(arrSz(intSzLoop)) _
                            & "~" & Format(drSz(0).Item("OrderQty"), "0.##") _
                            & "~" & Format(drSz(0).Item("RecdQty"), "0.##") _
                            & "~" & Format(0, "0.##") _
                            & "~" & Format(0, "0.##") _
                            & "~" & Format(0, "0.##")
                    Else : strValueDs &= "|New" & Format(intPOItSzLoop + intRowCount + 1, "0") & Trim(arrSz(intSzLoop)) _
                                & "~" & Trim(arrSz(intSzLoop)) & "~0~0~0~0"
                    End If
                Next
                ' ------------------------------------------------------------------

                ' -- Add Row to Grid -----------------------------------------------
                strItemString &= IIf(Trim(strItemString) = "", "", "!-!") & strValueDs
                ' ------------------------------------------------------------------

                ' -- Skip Records for the Row Key ----------------------------------
                Do While intPOItSzLoop < dsItem.Tables(0).Rows.Count
                    If strPOItemDtlID <> Trim(dsItem.Tables(0).Rows(intPOItSzLoop).Item("POItemDtlID")) Then Exit Do
                    intPOItSzLoop += 1
                Loop
                ' ------------------------------------------------------------------
            End While
            ' ===== End - Put Details =================================================================================

            Return strItemString
        End Function
        '---------Added By Vinay Rai for supplier/processor------------ 
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetJobOrderDetailsForReceipt(ByVal strPOItemDtlID As String, ByVal strItemID As String, ByVal strColorID As String, ByVal strSizeString As String, ByVal intRowCount As Integer, ByVal strTranxID As String) As String
            Dim strQry, strItemString As String
            Dim dsItem As DataSet
            Dim sMatTypeID As Integer = 1
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            If Val(strTranxID) = 53 Then
                sMatTypeID = 0
                '-- Load for Return From Processor Details ----------------------------------------
                strQry = "  Select vhdr.pRowID as POID,vHdr.IIVPoNo IIPONo,vhdr.recAddDt as ReciptDate,vHdr.IIVPoNo as BuyerPONo , " & _
                    " vhdr.recAddDt AS BuyerPODt,vIDtl.VPOhdrID as POItemHdrID , vHdr.DelvDAte DeliveryBy,vIdtl.pRowId as POItemDtlID ,vIdtl.ItemID, " & _
                    " Isnull(vIdtl.ColorID,'') as ColorID,Isnull(vIdtl.SizeID,'') As SizeID,  vIdtl.OrderQty-(Select  Isnull(Sum(AcceptedQty),0) from challanPoDtl   where VpoItemDtlId=vIdtl.pRowId) OrderQty,Isnull(vIDtl.ItemPrice,0) As Rate, 0 as " & _
                    " RecdQty,Isnull(vIDtl.IsGSMApplicable,0) As IsGSMApplicable,Isnull(vIDtl.GSM,0) As GSM from vpohdr vHdr inner JOin VpoItemDtl vIDtl on vIdtl.VPOhdrid=vhdr.pRowId  left join VPORawMaterial VPIP on VPIP.VPOItemDtlID=vIDtl.pRowID " & _
                    " where vIdtl.pRowId='" & Trim(strPOItemDtlID) & "' " & _
                    " and VPIP.RMaterialID='" & Trim(strItemID) & "' "
            ElseIf Val(strTranxID) = 13 Then
                sMatTypeID = 0
                strQry = "  Select vhdr.pRowID as POID,vHdr.IIVPoNo IIPONo,vhdr.recAddDt as ReciptDate,vHdr.IIVPoNo as BuyerPONo , " & _
                   " vhdr.recAddDt AS BuyerPODt,vIDtl.VPOhdrID as POItemHdrID , vHdr.DelvDAte DeliveryBy,vIdtl.pRowId as POItemDtlID ,vIdtl.ItemID, " & _
                   " Isnull(vIdtl.ColorID,'') as ColorID,Isnull(vIdtl.SizeID,'') As SizeID,  vIdtl.OrderQty-(Select  Isnull(Sum(AcceptedQty),0) from challanPoDtl   where VpoItemDtlId=vIdtl.pRowId) OrderQty,Isnull(vIDtl.ItemPrice,0) As Rate, 0 as " & _
                   " RecdQty,Isnull(vIDtl.IsGSMApplicable,0) As IsGSMApplicable,Isnull(vIDtl.GSM,0) As GSM from vpohdr vHdr inner JOin VpoItemDtl vIDtl on vIdtl.VPOhdrid=vhdr.pRowId " & _
                   " where vIdtl.pRowId='" & Trim(strPOItemDtlID) & "' " & _
                   " and vIDtl.ItemID='" & Trim(strItemID) & "' "

            Else
                '-- Load JO  Details ----------------------------------------
                strQry = "  Select vhdr.pRowID as POID,vHdr.IIVPoNo IIPONo,vhdr.recAddDt as ReciptDate,vHdr.IIVPoNo as BuyerPONo , " & _
                    " vhdr.recAddDt AS BuyerPODt,vIDtl.VPOhdrID as POItemHdrID , vHdr.DelvDAte DeliveryBy,vIdtl.pRowId as POItemDtlID ,vIdtl.ItemID, " & _
                    " Isnull(vIdtl.ColorID,'') as ColorID,Isnull(vIdtl.SizeID,'') As SizeID,  vIdtl.OrderQty-(Select  Isnull(Sum(AcceptedQty),0) from challanPoDtl   where VpoItemDtlId=vIdtl.pRowId) OrderQty,Isnull(vIDtl.ItemPrice,0) As Rate, 0 as " & _
                    " RecdQty,Isnull(vIDtl.IsGSMApplicable,0) As IsGSMApplicable,Isnull(vIDtl.GSM,0) As GSM from vpohdr vHdr inner JOin VpoItemDtl vIDtl on vIdtl.VPOhdrid=vhdr.pRowId " & _
                    " where vIdtl.pRowId='" & Trim(strPOItemDtlID) & "' " & _
                    " and vIdtl.ItemId='" & Trim(strItemID) & "' "
            End If

            dsItem = CommonFxn.GetData(strQry)
            If dsItem.Tables(0).Rows.Count < 1 Then Return ""
            ' ---------------------------------------------------------------

            ' ===== Build Item String =================================================================================
            Dim intPOItSzLoop, intSzLoop As Integer
            Dim strValueDs, arrSz() As String
            Dim drSz() As DataRow

            arrSz = strSizeString.Split("~")(0).Split("|")

            intPOItSzLoop = 0 : strItemString = ""
            While intPOItSzLoop < dsItem.Tables(0).Rows.Count

                ' -- Build Row Key -------------------------------------------------
                strPOItemDtlID = Trim(dsItem.Tables(0).Rows(intPOItSzLoop).Item("POItemDtlID"))
                ' ------------------------------------------------------------------

                ' -- Build PO String -----------------------------------------------
                strValueDs = Format(intPOItSzLoop + 1, "0") & "|" _
                    & Trim(dsItem.Tables(0).Rows(intPOItSzLoop).Item("POID")) _
                    & "|" & Trim(dsItem.Tables(0).Rows(intPOItSzLoop).Item("POItemHdrID")) _
                    & "|" & Trim(dsItem.Tables(0).Rows(intPOItSzLoop).Item("POItemDtlID"))
                If Trim(dsItem.Tables(0).Rows(intPOItSzLoop).Item("BuyerPONo")) <> "" Then
                    strValueDs &= "|" & Replace(Trim(dsItem.Tables(0).Rows(intPOItSzLoop).Item("BuyerPONo")), "'", "&#039;")
                Else : strValueDs &= "|" & Trim(dsItem.Tables(0).Rows(intPOItSzLoop).Item("IIPONo"))
                End If
                If Not IsDBNull(dsItem.Tables(0).Rows(intPOItSzLoop).Item("BuyerPODt")) Then
                    strValueDs &= "|" & CommonFxn.DateCheck.DateToString(dsItem.Tables(0).Rows(intPOItSzLoop).Item("BuyerPODt"), intDtFormat)
                Else : strValueDs &= "|" & CommonFxn.DateCheck.DateToString(dsItem.Tables(0).Rows(intPOItSzLoop).Item("ReciptDate"), intDtFormat)
                End If
                strValueDs &= "|" & CommonFxn.DateCheck.DateToString(dsItem.Tables(0).Rows(intPOItSzLoop).Item("DeliveryBy"), intDtFormat)
                ' ------------------------------------------------------------------

                ' -- Fetch Size wise Quantities ------------------------------------
                For intSzLoop = 0 To arrSz.Length - 1
                    drSz = dsItem.Tables(0).Select("POItemDtlID = '" & Trim(dsItem.Tables(0).Rows(intPOItSzLoop).Item("POItemDtlID")) & "' " _
                        & " And SizeID = '" & IIf(sMatTypeID > 0, Trim(arrSz(intSzLoop)), Trim(dsItem.Tables(0).Rows(intPOItSzLoop).Item("SizeID"))) & "' ")
                    If drSz.Length > 0 Then
                        strValueDs &= "|New" & Format(intPOItSzLoop + intRowCount + 1, "0") & Trim(arrSz(intSzLoop)) _
                            & "~" & Trim(arrSz(intSzLoop)) _
                            & "~" & Format(drSz(0).Item("OrderQty"), "0.##") _
                            & "~" & Format(drSz(0).Item("RecdQty"), "0.##") _
                            & "~" & Format(0, "0.##") _
                            & "~" & Format(0, "0.##") _
                            & "~" & Format(0, "0.##")
                    Else : strValueDs &= "|New" & Format(intPOItSzLoop + intRowCount + 1, "0") & Trim(arrSz(intSzLoop)) _
                                & "~" & Trim(arrSz(intSzLoop)) & "~0~0~0~0"
                    End If
                Next
                ' ------------------------------------------------------------------
                strValueDs &= "|" & Val(dsItem.Tables(0).Rows(intPOItSzLoop).Item("GSM")) & ""
                ' -- Add Row to Grid -----------------------------------------------
                strItemString &= IIf(Trim(strItemString) = "", "", "!-!") & strValueDs
                ' ------------------------------------------------------------------

                ' -- Skip Records for the Row Key ----------------------------------
                Do While intPOItSzLoop < dsItem.Tables(0).Rows.Count
                    If strPOItemDtlID <> Trim(dsItem.Tables(0).Rows(intPOItSzLoop).Item("POItemDtlID")) Then Exit Do
                    intPOItSzLoop += 1
                Loop
                ' ------------------------------------------------------------------
            End While
            ' ===== End - Put Details =================================================================================

            Return strItemString
        End Function
        '---------Added By Vinay Rai for JobWorkerr------------ 
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetJobOrderDetailsFoJobWorker(ByVal strPOItemDtlID As String, ByVal strItemID As String, ByVal strColorID As String, ByVal strSizeString As String, ByVal intRowCount As Integer, ByVal strTranxID As String) As String
            Dim strQry, strItemString, strWidth, sArray(), strValue As String
            Dim dsItem As DataSet

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            '-- Load JO  Details ----------------------------------------
            'strQry = " Select vhdr.pRowID as POID,vHdr.IIVPoNo IIPONo,vhdr.recAddDt as ReciptDate,vHdr.IIVPoNo as BuyerPONo , " & _
            '    " vhdr.recAddDt AS BuyerPODt,vIdtl.VPOhdrID as POItemHdrID , vHdr.DelvDAte DeliveryBy,vhdr.pRowID as POItemDtlID ,vIdtl.materialID ItemID, " & _
            '    " '' as ColorID,'' As SizeID,  sum(CONVERT(INTEGER, vIdtl.qty)) OrderQty, 0 as " & _
            '    " RecdQty() " & _
            '    "  from vPoHdr vHdr " & _
            '    "  Inner Join  vpoinputmaterialdtl vIdtl on  vIdtl.vpohdrid=vHdr.pRowid " & _
            '    "  where vIdtl.vpohdrid='" & Trim(strPOItemDtlID) & "' " & _
            '    " and vIdtl.MaterialId='" & Trim(strItemID) & "' " & _
            '    " group By vhdr.pRowID ,vHdr.IIVPoNo ,vhdr.recAddDt ,vHdr.IIVPoNo, " & _
            '    "  vhdr.recAddDt,vIdtl.vpohdrID,  vHdr.DelvDAte,vIdtl.materialID "
            If Val(strTranxID) = 24 OrElse Val(strTranxID) = 26 Then
                strWidth = ""
                sArray = strSizeString.Split("~")(0).Split("|")
                If sArray.Length > 0 Then strWidth = sArray(0)
                strQry = " Select V_Hdr.pRowID as POID,V_Hdr.IIVPoNo IIPONo,V_Hdr.recAddDt as ReciptDate,V_Hdr.IIVPoNo as BuyerPONo ," & _
              "  V_Hdr.recAddDt AS BuyerPODt,V_Inp.pRowID as POItemHdrID , V_Hdr.DelvDAte DeliveryBy,V_Inp.pRowID as POItemDtlID " & _
              " ,V_Inp.materialID ItemID, Isnull(V_Inp.ColorID,'') As ColorID,Isnull(V_Inp.MatWidth,0) As SizeID,  ISNULL( V_Inp.qty,'')-(Select  Isnull(Sum(chPoDtl.AcceptedQty),0) from " & _
              " challanPoDtl chPoDtl Inner Join ChallanDtl cDtl on cDtl.pRowID=chPoDtl.ChallanDtlID   where chPoDtl.VPOInputItemDtlId=V_Inp.pRowID) OrderQty , " & _
              " 0 as  RecdQty   " & _
              " from VPOInPutMaterialDtl V_Inp Inner Join VPOMRPRef V_Ref on V_Ref.pRowID=V_Inp.VPOMRPRefID  " & _
              " Inner Join VPOHdr V_Hdr on V_Hdr.pRowID=Isnull(V_Ref.VPOHDRID,'')   " & _
              " Left Join ItemMst iMst on iMst.pRowID=V_Inp.MaterialId   " & _
              " Left Join vwMaterialMst iMat on iMat.pRowID=V_Inp.MaterialId   " & _
              " where V_Ref.ComponentType=2 And V_Inp.pRowID='" & Trim(strPOItemDtlID) & "'  and V_Inp.MaterialId='" & Trim(strItemID) & "' "
                'If Val(strWidth) > 0 Then strQry &= " And "
            ElseIf Val(strTranxID) = 14 Then
                strQry = " Select Hdr.pRowID as POID,Hdr.IIVPoNo IIPONo,Hdr.recAddDt as ReciptDate,Hdr.IIVPoNo as BuyerPONo ," & _
              "  Hdr.recAddDt AS BuyerPODt,VOTBL.pRowID as POItemHdrID , Hdr.DelvDAte DeliveryBy,VOTBL.pRowID as POItemDtlID " & _
              " ,VOTBL.materialID ItemID,  '' as ColorID, ISNULL(imst.SizeGroupID,'') As SizeID, CONVERT(INTEGER, VOTBL.qty)-(Select  Isnull(Sum(chPoDtl.AcceptedQty),0) from " & _
              " challanPoDtl chPoDtl Inner Join ChallanDtl cDtl on cDtl.pRowID=chPoDtl.ChallanDtlID And cDtl.ItemID = VOTBL.MaterialID where chPoDtl.VpoItemDtlId=VOTBL.pRowID) OrderQty , " & _
              " 0 as  RecdQty   " & _
              " From vpoOutPutmaterialdtl VOTBL " & _
              " Inner Join VpoMrpRef vMrpRef on vMrpRef.pRowID=VOTBL.VPOMRPRefID " & _
              " Inner Join VpoHdr Hdr on Hdr.pRowID=vMrpRef.VPOHdrID " & _
              " Inner Join ItemMst iMst on iMst.pRowID=VOTBL.MaterialId   " & _
              " Where VOTBL.pRowID='" & Trim(strPOItemDtlID) & "'  and imst.pRowID='" & Trim(strItemID) & "' "
            Else
                strQry = " Select Hdr.pRowID as POID,Hdr.IIVPoNo IIPONo,Hdr.recAddDt as ReciptDate,Hdr.IIVPoNo as BuyerPONo ," & _
              "  Hdr.recAddDt AS BuyerPODt,VOTBL.pRowID as POItemHdrID , Hdr.DelvDAte DeliveryBy,VOTBL.pRowID as POItemDtlID " & _
              " ,VOTBL.materialID ItemID,  '' as ColorID,'' As SizeID,  CONVERT(INTEGER, VOTBL.qty)-(Select  Isnull(Sum(chPoDtl.AcceptedQty),0) from " & _
              " challanPoDtl chPoDtl Inner Join ChallanDtl cDtl on cDtl.pRowID=chPoDtl.ChallanDtlID   where chPoDtl.VpoItemDtlId=VOTBL.pRowID) OrderQty , " & _
              " 0 as  RecdQty   " & _
              " from vpoOutPutmaterialdtl VOTBL Inner Join VpoMrpRef vMrpRef on vMrpRef.pRowID=VOTBL.VPOMRPRefID " & _
              " Inner Join VpoHdr Hdr on Hdr.pRowID=vMrpRef.VPOHdrID inner Join ItemMst iMst on iMst.pRowID=VOTBL.MaterialId   " & _
              " where VOTBL.pRowID='" & Trim(strPOItemDtlID) & "'  and imst.pRowID='" & Trim(strItemID) & "' "
            End If


            dsItem = CommonFxn.GetData(strQry)
            If dsItem.Tables(0).Rows.Count < 1 Then Return ""
            ' ---------------------------------------------------------------

            ' ===== Build Item String =================================================================================
            Dim intPOItSzLoop, intSzLoop As Integer
            Dim strValueDs, arrSz() As String
            Dim drSz() As DataRow

            arrSz = strSizeString.Split("~")(0).Split("|")

            intPOItSzLoop = 0 : strItemString = ""
            While intPOItSzLoop < dsItem.Tables(0).Rows.Count
                ' -- Build Row Key -------------------------------------------------
                strPOItemDtlID = Trim(dsItem.Tables(0).Rows(intPOItSzLoop).Item("POItemDtlID"))
                ' ------------------------------------------------------------------

                ' -- Build PO String -----------------------------------------------
                strValueDs = Format(intPOItSzLoop + 1, "0") & "|" _
                    & Trim(dsItem.Tables(0).Rows(intPOItSzLoop).Item("POID")) _
                    & "|" & Trim(dsItem.Tables(0).Rows(intPOItSzLoop).Item("POItemHdrID")) _
                    & "|" & Trim(dsItem.Tables(0).Rows(intPOItSzLoop).Item("POItemDtlID"))
                If Trim(dsItem.Tables(0).Rows(intPOItSzLoop).Item("BuyerPONo")) <> "" Then
                    strValueDs &= "|" & Replace(Trim(dsItem.Tables(0).Rows(intPOItSzLoop).Item("BuyerPONo")), "'", "&#039;")
                Else : strValueDs &= "|" & Trim(dsItem.Tables(0).Rows(intPOItSzLoop).Item("IIPONo"))
                End If
                If Not IsDBNull(dsItem.Tables(0).Rows(intPOItSzLoop).Item("BuyerPODt")) Then
                    strValueDs &= "|" & CommonFxn.DateCheck.DateToString(dsItem.Tables(0).Rows(intPOItSzLoop).Item("BuyerPODt"), intDtFormat)
                Else : strValueDs &= "|" & CommonFxn.DateCheck.DateToString(dsItem.Tables(0).Rows(intPOItSzLoop).Item("ReciptDate"), intDtFormat)
                End If
                strValueDs &= "|" & CommonFxn.DateCheck.DateToString(dsItem.Tables(0).Rows(intPOItSzLoop).Item("DeliveryBy"), intDtFormat)
                ' ------------------------------------------------------------------

                ' -- Fetch Size wise Quantities ------------------------------------
                For intSzLoop = 0 To arrSz.Length - 1
                    If Val(strTranxID) = 24 Then
                        strValue = "POItemDtlID = '" & Trim(dsItem.Tables(0).Rows(intPOItSzLoop).Item("POItemDtlID")) & "'"
                        If Val(arrSz(intSzLoop)) > 0 Then strValue &= "And SizeID = '" & Trim(arrSz(intSzLoop)) & "'"
                        drSz = dsItem.Tables(0).Select(strValue)
                    ElseIf Val(strTranxID) = 14 Then
                        Dim sizeGroupID As String = ""
                        Dim ds As DataSet
                        If Trim(arrSz(intSzLoop)) <> "" Then
                            strQry = " Select ISNULL(GenRowID,'') As SizeGroupID From GenSizeGroupMst Where pRowID = '" & Trim(arrSz(intSzLoop)) & "'"
                            ds = CommonFxn.GetData(strQry)
                            If Not ds Is Nothing AndAlso ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then
                                sizeGroupID = Trim(ds.Tables(0).Rows(0).Item("SizeGroupID"))
                            End If
                        End If

                        drSz = dsItem.Tables(0).Select("POItemDtlID = '" & Trim(dsItem.Tables(0).Rows(intPOItSzLoop).Item("POItemDtlID")) & "' " _
                      & " And SizeID = '" & sizeGroupID & "' ")
                    Else
                        drSz = dsItem.Tables(0).Select("POItemDtlID = '" & Trim(dsItem.Tables(0).Rows(intPOItSzLoop).Item("POItemDtlID")) & "' " _
                      & " And SizeID = '" & Trim(arrSz(intSzLoop)) & "' ")
                    End If

                    If drSz.Length > 0 Then
                        strValueDs &= "|New" & Format(intPOItSzLoop + intRowCount + 1, "0") & Trim(arrSz(intSzLoop)) _
                            & "~" & Trim(arrSz(intSzLoop)) _
                            & "~" & Format(drSz(0).Item("OrderQty"), "0.##") _
                            & "~" & Format(drSz(0).Item("RecdQty"), "0.##") _
                            & "~" & Format(0, "0.##") _
                            & "~" & Format(0, "0.##") _
                            & "~" & Format(0, "0.##")
                    Else : strValueDs &= "|New" & Format(intPOItSzLoop + intRowCount + 1, "0") & Trim(arrSz(intSzLoop)) _
                                & "~" & Trim(arrSz(intSzLoop)) & "~1~0~0~0"
                    End If
                Next
                ' ------------------------------------------------------------------

                ' -- Add Row to Grid -----------------------------------------------
                strItemString &= IIf(Trim(strItemString) = "", "", "!-!") & strValueDs
                ' ------------------------------------------------------------------

                ' -- Skip Records for the Row Key ----------------------------------
                Do While intPOItSzLoop < dsItem.Tables(0).Rows.Count
                    If strPOItemDtlID <> Trim(dsItem.Tables(0).Rows(intPOItSzLoop).Item("POItemDtlID")) Then Exit Do
                    intPOItSzLoop += 1
                Loop
                ' ------------------------------------------------------------------
            End While
            ' ===== End - Put Details =================================================================================

            Return strItemString
        End Function
#End Region



#End Region

#Region " Save Data "
        Private Sub BtnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim blnItemDirty As Boolean

            ' -- Get Data from Forms to DataTables ------------------------------------
            blnItemDirty = GetItemDetails()
            ' -------------------------------------------------------------------------

            ' == Server Size Validation =================================================================================
            ' - None -
            ' ===========================================================================================================

            ' == Save Data ==============================================================================================
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If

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
            intSuccess = 1 : intCloseMe = 0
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
            Dim strNewRowID As String
            '-----------------Change by vinay rai to save detail for vendor-------------
            If Val(strTrxTypeID) = 11 And Val(strMaterialType) = 1 Then
                strNewRowID = ""
                For intLoop = 0 To dtItem.Rows.Count - 1
                    If Trim(dtItem.Rows(intLoop).Item("ChallanPODtlID")) = "" Then        ' Insert
                        If dtItem.Rows(intLoop).Item("Qty") > 0 Then
                            strNewRowID = CommonFxn.GenerateNewID("ChallanPODtl")
                            strQry = " Insert Into ChallanPODtl ( pRowID, LocID, ChallanDtlID, POItemDtlID, " & _
                                " Qty, PhysicalQty, AcceptedQty,IsRcvQtyApprove, " & _
                                " recDirty, recEnable, recUser, recDt, recAddUser, recAddDt) " & _
                                " values ( '" & Trim(strNewRowID) & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                                " '" & Trim(dtItem.Rows(intLoop).Item("ChallanDtlID")) & "', " & _
                                " '" & Trim(dtItem.Rows(intLoop).Item("POItemDtlID")) & "', " & _
                                " " & Val(dtItem.Rows(intLoop).Item("Qty")) & ", " & _
                                " " & Val(dtItem.Rows(intLoop).Item("PhysicalQty")) & ", " & _
                                " " & Val(dtItem.Rows(intLoop).Item("AcceptedQty")) & ", " & _
                                " " & Val(dtItem.Rows(intLoop).Item("IsRcvQtyApprove")) & ", " & _
                                " 1, 1, '" & Trim(CommonFxn.User.ID) & "', getdate(), '" & Trim(CommonFxn.User.ID) & "', getdate()) "
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                        End If
                    Else
                        If dtItem.Rows(intLoop).Item("Qty") > 0 Then      ' Update
                            strQry = " Update ChallanPODtl set " & _
                                " Qty = " & Val(dtItem.Rows(intLoop).Item("Qty")) & ", " & _
                                " PhysicalQty = " & Val(dtItem.Rows(intLoop).Item("PhysicalQty")) & ", " & _
                                " AcceptedQty = " & Val(dtItem.Rows(intLoop).Item("AcceptedQty")) & ", " & _
                                " IsRcvQtyApprove=" & Val(dtItem.Rows(intLoop).Item("IsRcvQtyApprove")) & ", " & _
                                " recDirty=1, recEnable=1, recUser='" & Trim(CommonFxn.User.ID) & "', recDt=getdate() " & _
                                " Where pRowID = '" & Trim(dtItem.Rows(intLoop).Item("ChallanPODtlID")) & "' "
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                        Else                        ' Delete
                            strQry = " Delete ChallanPODtl " & _
                                " Where pRowID = '" & Trim(dtItem.Rows(intLoop).Item("ChallanPODtlID")) & "' "
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                        End If
                    End If
                Next
            ElseIf InStr("__24__26__14__54__34__23__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then
                '-----------------Change by vinay rai to save detail for Supplier/Jobworker/Processor-------------
                strNewRowID = ""
                For intLoop = 0 To dtItem.Rows.Count - 1
                    If Trim(dtItem.Rows(intLoop).Item("ChallanPODtlID")) = "" Then        ' Insert
                        If dtItem.Rows(intLoop).Item("Qty") > 0 Then
                            strNewRowID = CommonFxn.GenerateNewID("ChallanPODtl")
                            strQry = " Insert Into ChallanPODtl ( pRowID, LocID, ChallanDtlID, " & _
                                " Qty, PhysicalQty, AcceptedQty, IsRcvQtyApprove," & _
                                " recDirty, recEnable, recUser, recDt, recAddUser, recAddDt,VPOInputItemDtlID ) " & _
                                " values ( '" & Trim(strNewRowID) & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                                " '" & Trim(dtItem.Rows(intLoop).Item("ChallanDtlID")) & "', " & _
                                " " & Val(dtItem.Rows(intLoop).Item("Qty")) & ", " & _
                                " " & Val(dtItem.Rows(intLoop).Item("PhysicalQty")) & ", " & _
                                " " & Val(dtItem.Rows(intLoop).Item("AcceptedQty")) & ", " & _
                                " " & Val(dtItem.Rows(intLoop).Item("IsRcvQtyApprove")) & ", " & _
                                " 1, 1, '" & Trim(CommonFxn.User.ID) & "', getdate(), '" & Trim(CommonFxn.User.ID) & "', getdate(), " & _
                                " '" & Trim(dtItem.Rows(intLoop).Item("POItemDtlID")) & "') "
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                            'If Not UpdateVpo(Trim(dtItem.Rows(intLoop).Item("POItemDtlID")), "") Then Return False
                        End If
                    Else
                        If dtItem.Rows(intLoop).Item("Qty") > 0 Then      ' Update
                            strQry = " Update ChallanPODtl set " & _
                                " Qty = " & Val(dtItem.Rows(intLoop).Item("Qty")) & ", " & _
                                " PhysicalQty = " & Val(dtItem.Rows(intLoop).Item("PhysicalQty")) & ", " & _
                                " AcceptedQty = " & Val(dtItem.Rows(intLoop).Item("AcceptedQty")) & ", " & _
                                 " IsRcvQtyApprove=" & Val(dtItem.Rows(intLoop).Item("IsRcvQtyApprove")) & ", " & _
                                " recDirty=1, recEnable=1, recUser='" & Trim(CommonFxn.User.ID) & "', recDt=getdate() " & _
                                " Where pRowID = '" & Trim(dtItem.Rows(intLoop).Item("ChallanPODtlID")) & "' "
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                            'If Not UpdateVpo(Trim(dtItem.Rows(intLoop).Item("POItemDtlID")), "") Then Return False
                        Else                        ' Delete
                            strQry = " Delete ChallanPODtl " & _
                                " Where pRowID = '" & Trim(dtItem.Rows(intLoop).Item("ChallanPODtlID")) & "' "
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                        End If
                    End If
                Next
            Else
                '-----------------Change by vinay rai to save detail for Supplier/Jobworker/Processor-------------
                strNewRowID = ""
                For intLoop = 0 To dtItem.Rows.Count - 1
                    If Trim(dtItem.Rows(intLoop).Item("ChallanPODtlID")) = "" Then        ' Insert
                        If dtItem.Rows(intLoop).Item("Qty") > 0 Then
                            strNewRowID = CommonFxn.GenerateNewID("ChallanPODtl")
                            strQry = " Insert Into ChallanPODtl ( pRowID, LocID, ChallanDtlID, " & _
                                " Qty, PhysicalQty, AcceptedQty,IsRcvQtyApprove, " & _
                                " recDirty, recEnable, recUser, recDt, recAddUser, recAddDt,VPOItemDtlID ) " & _
                                " values ( '" & Trim(strNewRowID) & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                                " '" & Trim(dtItem.Rows(intLoop).Item("ChallanDtlID")) & "', " & _
                                " " & Val(dtItem.Rows(intLoop).Item("Qty")) & ", " & _
                                " " & Val(dtItem.Rows(intLoop).Item("PhysicalQty")) & ", " & _
                                " " & Val(dtItem.Rows(intLoop).Item("AcceptedQty")) & ", " & _
                                " " & Val(dtItem.Rows(intLoop).Item("IsRcvQtyApprove")) & ", " & _
                                " 1, 1, '" & Trim(CommonFxn.User.ID) & "', getdate(), '" & Trim(CommonFxn.User.ID) & "', getdate(), " & _
                                " '" & Trim(dtItem.Rows(intLoop).Item("POItemDtlID")) & "') "
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                            'If Not UpdateVpo("", Trim(dtItem.Rows(intLoop).Item("POItemDtlID"))) Then Return False
                        End If
                    Else
                        If dtItem.Rows(intLoop).Item("Qty") > 0 Then      ' Update
                            strQry = " Update ChallanPODtl set " & _
                                " Qty = " & Val(dtItem.Rows(intLoop).Item("Qty")) & ", " & _
                                " PhysicalQty = " & Val(dtItem.Rows(intLoop).Item("PhysicalQty")) & ", " & _
                                " AcceptedQty = " & Val(dtItem.Rows(intLoop).Item("AcceptedQty")) & ", " & _
                                " IsRcvQtyApprove=" & Val(dtItem.Rows(intLoop).Item("IsRcvQtyApprove")) & ", " & _
                                " recDirty=1, recEnable=1, recUser='" & Trim(CommonFxn.User.ID) & "', recDt=getdate() " & _
                                " Where pRowID = '" & Trim(dtItem.Rows(intLoop).Item("ChallanPODtlID")) & "' "
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                            'If Not UpdateVpo("", Trim(dtItem.Rows(intLoop).Item("POItemDtlID"))) Then Return False
                        Else                        ' Delete
                            strQry = " Delete ChallanPODtl " & _
                                " Where pRowID = '" & Trim(dtItem.Rows(intLoop).Item("ChallanPODtlID")) & "' "
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                        End If
                    End If
                Next
            End If

            Return True
        End Function
#Region "Update Close Status in Vpo.. tbls"
        Public Function UpdateVpo(Optional ByVal strVpoHdrID As String = "", Optional ByVal strVpoItemDtlId As String = "") As Boolean
            If Trim(strVpoHdrID) <> "" Then
                strQry = " Update Vpohdr set Status='65' where pRowID='" & Trim(strVpoHdrID) & "'"
            End If
            If Trim(strVpoItemDtlId) <> "" Then
                strQry = " Update Vpohdr set Status='65' where pRowID=(select VpoHdrID from VPOItemDtl where pRowId='" & Trim(strVpoItemDtlId) & "')"
            End If
            If Trim(strQry) <> "" Then
                If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            End If
            Return True
        End Function
#End Region
        Private Function GetItemDetails() As Boolean
            Dim intItSzLoop As Integer
            Dim strTemp, arrTemp(), arrItRow() As String
            Dim dr(), Ndr As DataRow

            strTemp = Request("hdQtyString")        ' jRowSep='|~!', jFldSep='!~|'
            If Trim(strTemp) = "" Then Return False
            arrTemp = Split(strTemp, "|~!")
            For intItSzLoop = 0 To arrTemp.Length - 1
                arrItRow = Split(arrTemp(intItSzLoop), "!~|")
                If arrItRow.Length < 13 Then ReDim Preserve arrItRow(12)

                dr = dtItem.Select("ChallanPODtlID = '" & Trim(arrItRow(0)) & "'")
                If dr.Length > 0 Then
                    dr(0).Item("Qty") = Val(arrItRow(10))
                    dr(0).Item("PhysicalQty") = IIf(blnAutoPhysicalQty, Val(arrItRow(10)), Val(arrItRow(11)))
                    dr(0).Item("AcceptedQty") = IIf(blnAutoAcceptedQty, Val(arrItRow(10)), Val(arrItRow(12)))
                    dr(0).Item("IsRcvQtyApprove") = Val(arrItRow(13))
                    dr(0).Item("RemoveFlag") = 0 : dr(0).Item("recDirty") = 1
                    GetItemDetails = True

                ElseIf Val(arrItRow(10)) > 0 Then
                    dr = dtDtl.Select("SizeID = '" & Trim(arrItRow(7)) & "' ")
                    If dr.Length > 0 Then
                        Ndr = dtItem.NewRow
                        Ndr.Item("ChallanPODtlID") = ""
                        Ndr.Item("POID") = Trim(arrItRow(1))
                        Ndr.Item("POItemHdrID") = Trim(arrItRow(2))
                        Ndr.Item("POItemDtlID") = Trim(arrItRow(3))
                        Ndr.Item("ChallanDtlID") = dr(0).Item("ChallanDtlID")
                        Ndr.Item("IIPONo") = "" : Ndr.Item("BuyerPONo") = Trim(arrItRow(4))
                        Ndr.Item("ReciptDate") = IIf(Trim(arrItRow(5)) = "", DBNull.Value, CommonFxn.DateCheck.GetStringToDate(arrItRow(5), 0))
                        Ndr.Item("BuyerPODt") = IIf(Trim(arrItRow(5)) = "", DBNull.Value, CommonFxn.DateCheck.GetStringToDate(arrItRow(5), 0))
                        Ndr.Item("DeliveryBy") = IIf(Trim(arrItRow(6)) = "", DBNull.Value, CommonFxn.DateCheck.GetStringToDate(arrItRow(6), 0))
                        Ndr.Item("SizeID") = Trim(arrItRow(7))

                        Ndr.Item("OrderQty") = Val(arrItRow(8))
                        Ndr.Item("RecdQty") = Val(arrItRow(9))
                        Ndr.Item("Qty") = Val(arrItRow(10))
                        Ndr.Item("PhysicalQty") = IIf(blnAutoPhysicalQty, Val(arrItRow(10)), Val(arrItRow(11)))
                        Ndr.Item("AcceptedQty") = IIf(blnAutoAcceptedQty, Val(arrItRow(10)), Val(arrItRow(12)))
                        Ndr.Item("IsRcvQtyApprove") = Val(arrItRow(13))
                        Ndr.Item("RemoveFlag") = 0 : Ndr.Item("recDirty") = 1
                        dtItem.Rows.Add(Ndr)
                        GetItemDetails = True
                    End If
                End If
            Next
        End Function
#End Region

#End Region
#Region " Client Side Script "
        Protected Function BuildClientSideScript_StockTransactionPO() As String
            Dim strSomeScript As String
            Dim iLoop As Integer
            strSomeScript = ""

            ' ---------- Initiate JS ----------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("StockTransactionPOJS", "Scripts/StockTranxItemPODetail.js")
            strSomeScript &= "  StockTransactionPO_setVars(" & intMode & ", " & CommonFxn.User.ScreenType & ", " _
                        & " " & IIf(blnAutoPhysicalQty, "true", "false") & ", " _
                        & " " & IIf(blnAutoAcceptedQty, "true", "false") & "," & strMaterialType & "," & strTrxTypeID & ");" & vbNewLine
            ' ---------------------------------------------------------------------------------------------
            strSomeScript &= "  StockTransactionPO_LoadVendorPODetail()" & vbNewLine

            Return strSomeScript
        End Function
        Public Function BuildClientSideScript_DisplayPOGrid() As String
            Dim intPOItSzLoop, intSzLoop As Integer
            Dim strPOItemDtlID, strValueID, strValueDs, strSomeScript As String
            Dim drSz() As DataRow
            strSomeScript = ""
            ' ===== Put Details =======================================================================================
            intPOItSzLoop = 0
            While intPOItSzLoop < dtItem.Rows.Count
                ' -- Build Row Key -------------------------------------------------
                strPOItemDtlID = Trim(dtItem.Rows(intPOItSzLoop).Item("POItemDtlID"))
                ' ------------------------------------------------------------------

                ' -- Build PO String -----------------------------------------------
                strValueDs = Format(intPOItSzLoop + 1, "0") & "|" _
                    & Trim(dtItem.Rows(intPOItSzLoop).Item("POID")) _
                    & "|" & Trim(dtItem.Rows(intPOItSzLoop).Item("POItemHdrID")) _
                    & "|" & Trim(dtItem.Rows(intPOItSzLoop).Item("POItemDtlID"))
                If Trim(dtItem.Rows(intPOItSzLoop).Item("BuyerPONo")) <> "" Then
                    strValueDs &= "|" & Replace(Trim(dtItem.Rows(intPOItSzLoop).Item("BuyerPONo")), "'", "&#039;")
                Else : strValueDs &= "|" & Trim(dtItem.Rows(intPOItSzLoop).Item("IIPONo"))
                End If
                If Not IsDBNull(dtItem.Rows(intPOItSzLoop).Item("BuyerPODt")) Then
                    strValueDs &= "|" & CommonFxn.DateCheck.DateToString(dtItem.Rows(intPOItSzLoop).Item("BuyerPODt"), intDtFormat)
                Else : strValueDs &= "|" & CommonFxn.DateCheck.DateToString(dtItem.Rows(intPOItSzLoop).Item("ReciptDate"), intDtFormat)
                End If
                strValueDs &= "|" & CommonFxn.DateCheck.DateToString(dtItem.Rows(intPOItSzLoop).Item("DeliveryBy"), intDtFormat)
                ' ------------------------------------------------------------------

                ' -- Fetch Size wise Quantities ------------------------------------
                For intSzLoop = 0 To dtDtl.Rows.Count - 1
                    drSz = dtItem.Select(" POItemDtlID = '" & Trim(dtItem.Rows(intPOItSzLoop).Item("POItemDtlID")) & "' " & _
                        " And SizeID = '" & Trim(dtDtl.Rows(intSzLoop).Item("SizeID")) & "' ")
                    If drSz.Length > 0 Then
                        strValueDs &= "|" & drSz(0).Item("ChallanPODtlID") & "~" & Trim(dtDtl.Rows(intSzLoop).Item("SizeID")) _
                            & "~" & Format(drSz(0).Item("OrderQty"), "0.##") _
                            & "~" & Format(drSz(0).Item("RecdQty"), "0.##") _
                            & "~" & Format(drSz(0).Item("Qty"), "0.##") _
                            & "~" & Format(drSz(0).Item("PhysicalQty"), "0.##") _
                            & "~" & Format(drSz(0).Item("AcceptedQty"), "0.##") _
                            & "~" & drSz(0).Item("IsRcvQtyApprove")
                    Else : strValueDs &= "|New" & Format(intPOItSzLoop + 1, "0") & Trim(dtDtl.Rows(intSzLoop).Item("SizeID")) _
                                & "~" & Trim(dtDtl.Rows(intSzLoop).Item("SizeID")) _
                                & "~0~0~0~0~0~0"
                    End If
                Next
                ' ------------------------------------------------------------------
                strValueDs &= "|" & Val(dtItem.Rows(intPOItSzLoop).Item("GSM"))
                If InStr("_14_24_", "_" & strTrxTypeID & "_") Then strValueDs &= "|" & Trim(dtItem.Rows(intPOItSzLoop).Item("MRPID"))
                ' -- Add Row to Grid -----------------------------------------------
                strValueID = Trim(dtItem.Rows(intPOItSzLoop).Item("POItemDtlID"))
                If Trim(strValueID) = "" Then strValueID = "New" & Format(intPOItSzLoop + 1, "0")
                strSomeScript &= "  StockTransactionPO_addItem('" & Replace(strValueDs, "'", "&#039;") & "', '" & strValueID & "');" & vbNewLine
                ' ------------------------------------------------------------------

                If InStr("_14_24_", "_" & strTrxTypeID & "_") Then
                    intPOItSzLoop += 1
                Else
                    ' -- Skip Records for the Row Key ----------------------------------
                    Do While intPOItSzLoop < dtItem.Rows.Count
                        If strPOItemDtlID <> Trim(dtItem.Rows(intPOItSzLoop).Item("POItemDtlID")) Then Exit Do
                        intPOItSzLoop += 1
                    Loop
                    ' ------------------------------------------------------------------
                End If

            End While
            ' ===== End - Put Details =================================================================================
            Return strSomeScript
        End Function
        Public Function BuildClientSideScript_DisplayPOGridHeading() As String
            Dim strValue, strSomeScript As String
            strValue = "" : strSomeScript = ""

            '=========== Set Grid Heading =======================================================================================
            ' -- Left Columns --------------------------------------------------
            strSomeScript &= "  var jColHead='', jQtyString='', jSizeString='';" & vbNewLine
            strSomeScript &= "  jColHead = '&nbsp;|PO No.|PO Date|" & IIf(InStr("_14_24_", "_" & strTrxTypeID & "_"), "MRP Ref|", "") & "Deliver by';" & vbNewLine
            ' ------------------------------------------------------------------
            If Val(dtHdr.Rows(0).Item("IsGSMApplicable")) > 0 Then strSomeScript &= " jColHead+='|GSM'; "
            ' -- Size Strng ----------------------------------------------------
            strSomeScript &= "  jSizeString += GetValueByID('hdSizeString');" & vbNewLine
            ' ------------------------------------------------------------------

            ' -- Qty String ----------------------------------------------------
            strValue = "Ordered"
            strValue &= "|" & POFxn.GetChallanQtyCaption(strTrxTypeID) & "-T-D"
            strValue &= "|" & POFxn.GetChallanQtyCaption(strTrxTypeID)
            If InStr("__23__24__", "_" & Format(Val(strTrxTypeID), "00") & "_") <= 0 Then
                strValue &= IIf(blnAutoPhysicalQty, ", ", "|") & POFxn.GetChallanQtyCaption(strTrxTypeID, 1)
                strValue &= IIf(blnAutoAcceptedQty, ", ", "|") & POFxn.GetChallanQtyCaption(strTrxTypeID, 2)
            End If

            strSomeScript &= "  jQtyString = '" & Replace(strValue, "'", "&#39;") & "';" & vbNewLine
            ' ------------------------------------------------------------------

            ' -- Put Heading Row -----------------------------------------------
            strSomeScript &= "  StockTransactionPO_putHeading(jColHead, jQtyString, jSizeString);" & vbNewLine
            strSomeScript &= "  SetValueByID('TrnxType', '', '" + strTrxTypeID + "');" & vbNewLine
            ' ------------------------------------------------------------------
            '====================================================================================================================
            Return strSomeScript
        End Function
        Public Function BuildClientSideScript_DisplayPOGridItemRow() As String
            Dim intSzLoop As Integer
            Dim strValueDs, strSomeScript As String
            strSomeScript = ""
            ' -- Build Row Key -------------------------------------------------
            strValueDs = "1||||||"
            For intSzLoop = 0 To dtDtl.Rows.Count - 1
                strValueDs &= "|" & "" _
                    & "~" & Trim(dtDtl.Rows(intSzLoop).Item("SizeID")) _
                    & "~" & Format(0, "0.##") _
                    & "~" & Format(0, "0.##") _
                    & "~" & Format(dtDtl.Rows(intSzLoop).Item("Qty"), "0.##") _
                    & "~" & Format(dtDtl.Rows(intSzLoop).Item("PhysicalQty"), "0.##") _
                    & "~" & Format(dtDtl.Rows(intSzLoop).Item("AcceptedQty"), "0.##")
                'strValueDs &= "|"
            Next
            ' ------------------------------------------------------------------

            ' -- Put Row -------------------------------------------------------
            strSomeScript &= "  StockTransactionPO_addItem('" & Replace(strValueDs, "'", "&#039;") & "', '##ITEM##');" & vbNewLine
            ' ------------------------------------------------------------------
            Return strSomeScript
        End Function

        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder
            If InStr("__11__36__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then
                IsVPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~32~08")) > 0
            ElseIf InStr("__13__23__33__53__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then
                IsVPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~34~08")) > 0
            ElseIf InStr("__24__54__14__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then
                IsVPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~36~08")) > 0
            ElseIf InStr("__26__31__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then
                IsVPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~38~08")) > 0
            End If




            'sbScript.Append("<style type='text/css'>.MultiListItem { BEHAVIOR: url(HTC/StockTranxItemPODetail.htc)}</style>" & vbNewLine)

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.StockTranxItemPOEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('STOCKTRANXITEMPOENTRY', StockTranxItemPOEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            ' ---- Item Ref PO -----------------------------------------------------
            sbScript.Append(BuildClientSideScript_StockTransactionPO() & vbNewLine)
            ' ----------------------------------------------------------------------

            sbScript.Append("function pload() {" & vbNewLine)
            If intSuccess = 1 Then
                sbScript.Append("   SetParentValueByID('hdItemIDNot2Save', '', '" & dtHdr.Rows(0).Item("ItemID") & "');" & vbNewLine)
                sbScript.Append("   SetParentAttributeByID('btnUpdate', '', 'click', '');" & vbNewLine)
            End If
            If intCloseMe = 1 Then
                sbScript.Append("   CloseME();" & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)

            sbScript.Append("//====== Navigate to Other Forms =========================================" & vbNewLine & vbNewLine)
            sbScript.Append(" function OpenItemHelp(jHelpID, TxtText, txtID) {" & vbNewLine)
            sbScript.Append("   window.open('../PO/MadeUpHelpList.aspx?HelpNo=70&IdField=' + txtID + '&TextField=' + TxtText + '&ProdID=' + GetValueByID('hdProductID') + " & _
                                "'&TextAlso=T&FieldIndex=-1');" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)
            sbScript.Append("//========================================================================" & vbNewLine & vbNewLine)

            sbScript.Append("//====== Vendor PO Grid ==================================================" & vbNewLine & vbNewLine)
            sbScript.Append("function StockTransactionPO_LoadVendorPODetail() {" & vbNewLine)
            sbScript.Append(BuildClientSideScript_DisplayPOGridHeading() & vbNewLine)
            sbScript.Append(BuildClientSideScript_DisplayPOGridItemRow() & vbNewLine)
            sbScript.Append(BuildClientSideScript_DisplayPOGrid() & vbNewLine)

            'sbScript.Append("if(tblPO.records > tblPO.headCount) tblPO.listIndex = getInteger(tblPO.headCount)+1;" & vbNewLine)
            sbScript.Append("   StockTransactionPO_AddStockValueFooter();" & vbNewLine)
            sbScript.Append("}" & vbNewLine)



            sbScript.Append(" function StockTransactionPO_AddVendorPO() {" & vbNewLine)
            sbScript.Append("   var jSearchOn = '';" & vbNewLine)
            sbScript.Append("   jSearchOn += " & Chr(34) & "t.CompanyID='" & Trim(dtHdr.Rows(0).Item("CompanyID")) & "' " & Chr(34) & "" & vbNewLine)
            If Not InStr("__26__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then
                sbScript.Append("   + " & Chr(34) & "And t.VendorID='" & Trim(dtHdr.Rows(0).Item("VendorID")) & "' " & Chr(34) & "" & vbNewLine)
            End If
            sbScript.Append("   + " & Chr(34) & "And t.ItemID='" & Trim(dtHdr.Rows(0).Item("ItemID")) & "' " & Chr(34) & "" & vbNewLine)
            If InStr("__11__13__24__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 And Val(strMaterialType) = 0 Then
                sbScript.Append("   + " & Chr(34) & "And t.Status='" & IIf(IsVPOApprovalEnabled, "70", "20") & "' " & Chr(34) & "" & vbNewLine)
                If strTrxTypeID = "24" Then sbScript.Append("   + " & Chr(34) & "And t.SizeID='" & IIf(Val(dtHdr.Rows(0).Item("MatWidth")) > 0 And Val(dtHdr.Rows(0).Item("IsSize")) > 0, Val(dtHdr.Rows(0).Item("MatWidth")), "") & "' " & Chr(34) & "" & vbNewLine)
                If strTrxTypeID = "13" Then sbScript.Append("   + " & Chr(34) & "/*And t.Width='" & IIf(Val(dtHdr.Rows(0).Item("MatWidth")) > 0 And Val(dtHdr.Rows(0).Item("IsSize")) > 0, Val(dtHdr.Rows(0).Item("MatWidth")), "") & "'*/ " & Chr(34) & "" & vbNewLine)
            End If
            If InStr("__31__14__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 And Val(strMaterialType) = 1 Then
                sbScript.Append("   + " & Chr(34) & "And t.Status='" & IIf(IsVPOApprovalEnabled, "70", "20") & "' " & Chr(34) & "" & vbNewLine)
                If Format(Val(strTrxTypeID), "00") = "31" Then sbScript.Append("   + " & Chr(34) & "And t.StoreID='" & Trim(dtHdr.Rows(0).Item("StoreID")) & "' " & Chr(34) & "" & vbNewLine)
            End If

            If InStr("__24__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then
                sbScript.Append("   + " & Chr(34) & "And t.NumVal1=" & IIf(Val(strMaterialType) = 0, "0", "1") & " " & Chr(34) & "" & vbNewLine)
            End If
            sbScript.Append("   + " & Chr(34) & "And ISNULL(t.ColorID,'')='" & Trim(dtHdr.Rows(0).Item("ColorID")) & "' " & Chr(34) & ";" & vbNewLine)
            '---------------Change by Vinay Rai-------for Vendor

            If Val(strMaterialType) = 1 And Val(strTrxTypeID) = 11 Then sbScript.Append("   jsOpenHelp('911', 'hdVendorPODs2', 'hdVendorPOID2','btnVendorPOHelp', jSearchOn);" & vbNewLine)
            If InStr("__14__54__34__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then sbScript.Append("   jsOpenHelp('1010', 'hdVendorPODs2', 'hdVendorPOID2','btnVendorPOHelp', jSearchOn);" & vbNewLine)
            If InStr("__24__26__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then sbScript.Append("   jsOpenHelp('1026', 'hdVendorPODs2', 'hdVendorPOID2','btnVendorPOHelp', jSearchOn);" & vbNewLine)
            '---------------Change by Vinay Rai-------for Supplier/Processor/Jobworker
            If Val(strMaterialType) = 0 And Val(strTrxTypeID) = 23 Then sbScript.Append("   jsOpenHelp('1011', 'hdVendorPODs2', 'hdVendorPOID2','btnVendorPOHelp', jSearchOn);" & vbNewLine)
            If Val(strMaterialType) = 0 And InStr("__11__13__33__", "_" & Format(Val(strTrxTypeID), "00") & "_") > 0 Then sbScript.Append("   jsOpenHelp('1002', 'hdVendorPODs2', 'hdVendorPOID2','btnVendorPOHelp', jSearchOn);" & vbNewLine)
            If Val(strMaterialType) = 0 And Val(strTrxTypeID) = 53 Then sbScript.Append("   jsOpenHelp('1048', 'hdVendorPODs2', 'hdVendorPOID2','btnVendorPOHelp', jSearchOn);" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)
            sbScript.Append("//========================================================================" & vbNewLine & vbNewLine)

            sbScript.Append("//====== Save Details ====================================================" & vbNewLine & vbNewLine)
            sbScript.Append(" function CallSubmit() {" & vbNewLine)
            'sbScript.Append("   if(!ValidateQty()) return false;" & vbNewLine)
            sbScript.Append("   if(!StockTransactionPO_ValidateQty()) return false;" & vbNewLine)
            sbScript.Append("   SetAttributeByID('btnUpdate', 'btn', 'click', '');" & vbNewLine)
            sbScript.Append("   return true;" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)
            sbScript.Append("//========================================================================" & vbNewLine & vbNewLine)

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class
End Namespace
