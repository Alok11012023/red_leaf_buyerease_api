Imports C1.Web.UI.Controls.C1Menu
Namespace BuyerEaseBH

    Partial Class StockTranxNAV
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public DataSet As New DataSet
        Public dtDtl As DataTable

        Public strOptionID, strStoreID, strStockDescr, strParamString, strParamText, arrParamString(), strRemoveStatus, strVal, strMaterialType, strIssuePendingTrxn, strVPOItemDtlID, strTrxTypeMode, strVPOInputItemDtlID As String
        Public intDtFormat, intOpenMode, intPageSize, intSelectedPage, intTotalPages, intMaterialType, iRefMode As Integer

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
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            intOpenMode = Request("OpenMode")
            strStoreID = Trim(Request("StoreID"))
            strParamString = Trim(Request("ParamInfo"))
            strMaterialType = Request("MaterialType") '===========================Added By Vinay Kumar Rai ===MaterialType=0 use for material and MaterialType=1 use for material
            strIssuePendingTrxn = Request("TrxnTypes")

            'VPORefMode Open Filter By DK(24APR2015)
            iRefMode = Val(Request("RefMode"))
            If iRefMode > 0 Then
                strVPOItemDtlID = Trim(Request("VPOItemDtlID"))
                strVPOInputItemDtlID = Trim(Request("VPOInputDtlID"))
                strTrxTypeMode = Trim(Request("STTrxType"))
                intOpenMode = 1
            End If
            'VPORefMode Open Filter By DK(24APR2015)


            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            ' ----- Work on Paging ---------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' ------------------------------------------------------------------

            ' -- Advance Search String -------------------------------------
            Dim intLoop As Integer
            If Trim(Replace(Request("hdParam"), "$", "'")) <> "" Then strParamString = Trim(Replace(Request("hdParam"), "$", "'"))
            If Trim(Trim(Request("hdParamText"))) <> "" Then strParamText = Trim(Request("hdParamText"))
            arrParamString = strParamString.Split("|")
            If arrParamString.Length < 100 Then ReDim Preserve arrParamString(101)
            For intLoop = 81 To 99
                If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                    arrParamString(intLoop) = "'" & Replace(arrParamString(intLoop), ",", "','") & "'"
                End If
            Next
            ' --------------------------------------------------------------

            If Not Page.IsPostBack Then
                If Not FillStores() Then Response.Redirect(CommonFxn.GErrorPage)
                BtnSearchGo_ServerClick(sender, e)
            End If
            BuildAddStkTrxMenu()
            dtDtl = FillData()

            'btnDelete.Attributes.Add("onclick", "return CheckItemSelection('Are you sure to DELETE the selected Stock Transaction(s)?')")
            'btnReady.Attributes.Add("onclick", "return CheckItemSelection('Are you sure to READY the selected Stock Transaction(s)?')")
            'btnCancel.Attributes.Add("onclick", "return CheckItemSelection('Are you sure to CANCEL the selected Stock Transaction(s)?')")
            'btnApprove.Attributes.Add("onclick", "return CheckItemSelection('Are you sure to APPROVE the selected Stock Transaction(s)?')")
            Me.Title = strStockDescr
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            ' -- Stock Transaction Cattion String --------------------------
            If strMaterialType = "1" Then  '====================Modified by Vinay Kumar Rai====to display Header========= 
                strStockDescr = "Stock Transaction-FG"
            Else
                strStockDescr = "Stock Transaction-RM"
            End If
            If cboStores.Items.Count > 0 Then
                If Trim(cboStores.SelectedValue) <> "" Then
                    strStockDescr &= " for " & Trim(cboStores.SelectedItem.Text)
                End If
            End If
            ' --------------------------------------------------------------
            BuildClientSideScript()
            Me.Title = strStockDescr
        End Sub
        Private Function FillStores() As Boolean
            Dim strQry As String

            ' -- Check Stores ---------------------------------------------------
            strQry = " Select gdStores.pGenRowID As MainID, gdStores.MainDescr " & _
                " From GenMst gdStores " & _
                " Where gdStores.GenID = '445' And gdStores.pGenRowID " & _
                "       in (Select ur.ExtraParam From UserRight ur " & _
                "                   Where ur.UserID = '" & CommonFxn.User.ID & "' " & _
                "                           And ur.OptionID like '" & Mid(strOptionID, 1, 6) & "%' " & _
                "                           And ur.ExtraParam = gdStores.pGenRowID ) " & _
                " Order by MainDescr "
            DataSet = CommonFxn.GetData(strQry)
            If DataSet.Tables(0).Rows.Count < 1 Then Return False
            ' -------------------------------------------------------------------

            ' -- Load Stores ----------------------------------------------------
            If DataSet.Tables(0).Rows.Count > 1 Then
                strQry = " Select Convert(char(10), '') As pGenRowID, Convert(varchar(100),'[All Stores]') As MainDescr " & _
                    " UNION " & strQry & " "
                DataSet = CommonFxn.GetData(strQry)
            End If
            ' -------------------------------------------------------------------

            FrontObject.FillDropDown(cboStores, DataSet.Tables(0))
            FrontObject.FindDropDown(cboStores, strStoreID)
            cboStores.Visible = (Trim(strStoreID) = "" Or cboStores.SelectedValue <> Trim(strStoreID)) And cboStores.Items.Count > 1
            Return True
        End Function
        Private Sub BuildAddStkTrxMenu()
            Dim intLoop As Integer
            Dim dtStkTrxTypes As DataTable

            mnuAddStkTrxType.DisplayVisible = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001", Trim(cboStores.SelectedValue))
            If Not mnuAddStkTrxType.DisplayVisible Then Exit Sub

            ' ------- Load Stock Transaction Types -----------------------------
            '=============================Changed By Vinay Kumar Rai to load menu for materail or style==============
            dtStkTrxTypes = CommonFxn.LoadStockTransTypes(CommonFxn.User.ID, "", strMaterialType)
            If dtStkTrxTypes.Rows.Count < 1 Then
                dtStkTrxTypes = CommonFxn.LoadStockTransTypes()
            End If
            ' ------------------------------------------------------------------

            ' ------- If No Transation is allowed for the user or Community ----
            If dtStkTrxTypes.Rows.Count < 1 Then
                mnuAddStkTrxType.DisplayVisible = False
                Exit Sub
            End If
            ' ------------------------------------------------------------------

            ' ------- If Only One Transaction is allowed -----------------------
            Dim c1MenuItem As New C1MenuItem
            mnuAddStkTrxType.Items.Clear()
            If dtStkTrxTypes.Rows.Count < 2 Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, "Add", "javascript:OpenStockTransaction('" & Trim(dtStkTrxTypes.Rows(0).Item("OptionID")) & "','')")
                mnuAddStkTrxType.Items.Add(c1MenuItem)
                Exit Sub
            End If
            ' ------------------------------------------------------------------

            ' --- Build Menu ---------------------------------------------------
            c1MenuItem = FrontObject.CreateC1MenuItem(0, "Add", DBNull.Value.ToString)
            mnuAddStkTrxType.Items.Add(c1MenuItem)

            For intLoop = 0 To dtStkTrxTypes.Rows.Count - 1
                FrontObject.CreateChildC1MenuItem(c1MenuItem, 100 + Val(dtStkTrxTypes.Rows(intLoop).Item("OptionID")), Trim(dtStkTrxTypes.Rows(intLoop).Item("OptionName")), "javascript:OpenStockTransaction('" & Trim(dtStkTrxTypes.Rows(intLoop).Item("OptionID")) & "','')")
            Next
            ' -----------------------------------------------------------------
            mnuAddStkTrxType.ClickToOpen = CBool(CommonFxn.User.ScreenType)
        End Sub
        Private Sub BtnSearchGo_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick, cboStores.SelectedIndexChanged
            intSelectedPage = 0
        End Sub
#End Region

#Region " Fill Data "
        Private Function FillData(Optional ByVal strList As String = "") As DataTable
            Dim strSql, strValue As String

            ' == Load Data =================================================================================
            strSql = " Select cHdr.pRowID, cHdr.ChallanNo, cHdr.TrxDt, cHdr.StockDt, cHdr.Remarks, cHdr.Status, " & _
                " cHdr.TrxType, ISNULL(opt.OptionName,'') As TrxTypeName, cHdr.recType, " & _
                " " & _
                " ISNULL(cHdr.StoreID,'') As StoreID, ISNULL(gdStore.MainDescr,'') As StoreName, " & _
                " ISNULL(cHdr.CompanyID,'') As CompanyID, ISNULL(gdCompany.DisplayName,'') As CompanyName, " & _
                " ISNULL(cHdr.VendorID,'') As VendorID, ISNULL(gdVendor.DisplayName,'') As VendorName, " & _
                " ISNULL(cHdr.ToStoreID,'') As ToStoreID, ISNULL(gdStore2.MainDescr,'') As ToStoreName, " & _
                " ISNULL(cHdr.FinYearID,'') As FinYearID, ISNULL(FinYr.YearName,'') As FinYearName, " & _
                " " & _
                " cHdr.ChallanRefNo, cHdr.ChallanRefDt, " & _
                " ISNULL(cHdr.ChallanRefID,'') As ChallanRefID, ISNULL(cIssueRef.ChallanNo,'') As RefIssueChallanNo, cIssueRef.StockDt As RefIssueChallanDt, " & _
                " ISNULL(cRecvRef.ChallanNo,'') As RefRecvChallanNo, cRecvRef.StockDt As RefRecvChallanDt, " & _
                " ISNULL(cHdr.InvoiceRefID,'') As InvoiceRefID, ISNULL(iHdrRef.InvNo,'') As RefInvoiceNo, iHdrRef.InvDt As RefInvoiceDt, " & _
                " " & _
                " (Select Count(*) from Enclosures e1 Where e1.ContextType = '36' And e1.ContextID = cHdr.pRowID) As EnclCount, " & _
                " cHdr.recUser, cHdr.recDt, cHdr.recAddUser, cHdr.recAddDt " & _
                " From ChallanHdr cHdr " & _
                " Inner Join GenMst gdStore on gdStore.pGenRowID = cHdr.StoreID " & _
                " Inner Join OptionTable opt on opt.OptionID Like '900071%' And Substring(opt.OptionID,8,2) = cHdr.TrxType " & _
                " Inner Join Assoheader gdCompany on gdCompany.pRowID = cHdr.CompanyID " & _
                " Inner Join FinancialYear FinYr on FinYr.pRowID = cHdr.FinYearID " & _
                " Left Join Assoheader gdVendor on gdVendor.pRowID = cHdr.VendorID " & _
                " Left Join GenMst gdStore2 on gdStore2.pGenRowID = cHdr.ToStoreID " & _
                " Left Join ChallanHdr cIssueRef on Convert(int, cIssueRef.TrxType) = 26 And Convert(int, cHdr.TrxType) = 31 And cIssueRef.pRowID = cHdr.ChallanRefID " & _
                " Left Join ChallanHdr cRecvRef on Convert(int, cRecvRef.TrxType) = 31 And Convert(int, cHdr.TrxType) = 26 And cRecvRef.ChallanRefID = cHdr.pRowID " & _
                " Left Join InvoiceHdr iHdrRef on iHdrRef.pRowID = cHdr.InvoiceRefID " & _
                " Where 1=1 "

            If iRefMode > 0 Then
                strSql &= "And cHdr.pRowID in "
                strSql &= " (Select Hdr.pRowID from ChallanHdr Hdr Inner Join  ChallanDtl DTL on DTL.ChallanHdrID=Hdr.pRowID "
                strSql &= "Inner Join  ChallanPoDtl PDTL on PDTL.ChallanDtlID=DTL.pRowID "
                strSql &= "Where TrxType='" & strTrxTypeMode & "' "
                If Val(strTrxTypeMode) = 11 Or Val(strTrxTypeMode) = 13 Or Val(strTrxTypeMode) = 53 Then
                    strSql &= " And Isnull(PDTL.VPOItemDtlID,'')='" & strVPOItemDtlID & "' "
                Else
                    strSql &= " And Isnull(PDTL.VPOInputItemDtlID,'')='" & strVPOInputItemDtlID & "' "
                End If
                strSql &= "  ) "
            End If

            If iRefMode < 1 Then


                If strList <> "" Then strSql &= " And " & strList

                ' -- Store -----------------------------------------------
                If Trim(cboStores.SelectedValue) <> "" Then strSql &= " And cHdr.StoreID = '" & Trim(cboStores.SelectedValue) & "' "
                ' -- End - Store -----------------------------------------

                ' -- Quick Search ----------------------------------------
                If Trim(txtSearch.Value) <> "" Or (Trim(arrParamString(46)) <> "" And Val(arrParamString(30)) = 0) Then
                    strValue = IIf(Trim(txtSearch.Value) <> "", Trim(txtSearch.Value), Trim(arrParamString(46)))
                    strSql &= " And (cHdr.ChallanNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or cHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or cHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                        " Or ISNULL(opt.OptionName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(gdStore.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(gdCompany.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(FinYr.YearName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(gdVendor.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(gdStore2.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(cHdr.ChallanRefNo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(cIssueRef.ChallanNo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(cRecvRef.ChallanNo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or ISNULL(iHdrRef.InvNo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "   ) "
                End If
                ' --------------------------------------------------------
                If Trim(strIssuePendingTrxn) <> "" Then
                    strSql &= " And Convert(int, cHdr.TrxType) in (" & strIssuePendingTrxn & ") "
                End If
                ' == Advance Search ============================================================================
                ' -- Stock Transaction Types -----------------------------
                If Val(arrParamString(22)) > 0 Then
                    strSql &= " And Convert(int, cHdr.TrxType) = " & Val(arrParamString(22)) & " "
                End If
                If Trim(CommonFxn.User.UserPreferences.Item("StockTrxTypes")) <> "" Then
                    strSql &= " And Convert(int, cHdr.TrxType) in (" & Trim(CommonFxn.User.UserPreferences.Item("StockTrxTypes")) & ") "
                End If
                ' -- End - Stock Transaction Types -----------------------

                ' -- Transaction Action ----------------------------------
                Select Case Val(arrParamString(23))
                    Case 11                     ' 11 - Rejected, but yet not returned
                        strSql &= " And Convert(int, cHdr.trxType) = 11 And cHdr.Status = 20 " & _
                            " And cHdr.pRowID in (Select cDtl.ChallanHdrID From ChallanDtl cDtl " & _
                            "                       Where cDtl.ChallanHdrID = cHdr.pRowID And cDtl.PhysicalQty > cDtl.AcceptedQty " & _
                            "                           And cDtl.pRowID not in (Select cRtnDtl.ChallanDtlID From ChallanDtl cRtnDtl " & _
                            "                                                   Where cRtnDtl.ChallanDtlID = cDtl.pRowID) " & _
                            "   ) "

                    Case 26                     ' 26 - Issued to Store, but yet not received
                        strSql &= " And Convert(int, cHdr.TrxType) = 26 And cHdr.Status = 20 And cRecvRef.pRowID is null "

                    Case 12, 31, 36, 46         '   31 - Received from Store, but different than issued
                        '                           36 - Returned to Vendor, but different than rejected
                        '                           12 - Received from Production, but different than produced
                        '                           46 - Dispatched to Customer, but different than invoiced
                        strValue = Val(arrParamString(23))
                        strSql &= " And Convert(int, cHdr.trxType) = " & strValue & " And cHdr.Status = 20 " & _
                            " And cHdr.pRowID in (Select cDtl.ChallanHdrID From ChallanDtl cDtl " & _
                            "                       Where cDtl.ChallanHdrID = cHdr.pRowID And cDtl.PhysicalQty <> cDtl.Qty " & _
                            "                   ) "

                    Case 31, 32                     ' 31 - Comments Unread, 32- Have Comments
                        strValue = " Select cp1.pRowID, cp1.ContextType, cp1.ContextID " & _
                            " From Comment cp1 Where cp1.ContextType = '51' "

                        strSql &= " And (Select Count(*) from (" & strValue & ") c1 " & _
                            "               Where c1.ContextID = POHdr.pRowID "
                        If Val(arrParamString(23)) = 31 Then
                            strSql &= " /* Comment Not Read by User */ " & _
                                " And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
                                "                           Where cl1.CommentHdrID = c1.pRowID " & _
                                "                               And cl1.recUser = '" & CommonFxn.User.ID & "') "
                        End If
                        strSql &= "           ) > 0 "
                    Case 50                     ' Goods received but pending to inspect
                        strSql &= " and (Select Count(pRowID) from  MaterialInspection where ChallanDtlID in (Select pRowID from challandtl where challanHDrID=cHdr.pRowID))<1  And Convert(int, cHdr.TrxType) in (11,13,31) "

                    Case 51                     ' Goods inspected but pending to accept
                        strSql &= " and (Select Count(pRowID) from  MaterialInspection where Convert(int, Status)<40 And  ChallanDtlID in (Select pRowID from challandtl where challanHDrID=cHdr.pRowID))>0  And Convert(int, cHdr.TrxType) in (11,13,31) "

                    Case Else       ' ALL
                        ' DO Nothing
                End Select
                ' -- End - Action ----------------------------------------

                ' -- Period ----------------------------------------------
                Select Case Val(arrParamString(24))
                    Case 1, 2, 98, 99               ' 1 - Transaction Date; 2 - Effective Date; 98 - Date of Modified; 99 - Date of Creation
                        strValue = IIf(Val(arrParamString(24)) = 99, "recAddDt", IIf(Val(arrParamString(24)) = 98, "recDt", IIf(Val(arrParamString(24)) = 2, "StockDt", "TrxDt")))
                        strSql &= " And cHdr." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                            " And DateAdd(d, -1, cHdr." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

                    Case Else       ' ALL
                        ' DO Nothing
                End Select
                ' -- End - Period ----------------------------------------

                ' -- Fiscal Year -----------------------------------------
                If Trim(arrParamString(25)) <> "" Then strSql &= " and cHdr.FinYearID = '" & Trim(arrParamString(25)) & "' "
                ' -- End - Fiscal Year -----------------------------------

                ' -- Transaction Status ----------------------------------
                Select Case Val(arrParamString(26))
                    Case 0                  ' 0 - Open
                        strSql &= " And ((Convert(int,cHdr.Status) <= 20) or (Convert(int,cHdr.Status) = 70)) "

                    Case 20                  ' 20 - Ready
                        strSql &= " And (Convert(int,cHdr.Status) = 20) "

                    Case 50                  ' 50 - Cancelled
                        strSql &= " And (Convert(int,cHdr.Status) = 50) "

                    Case 65                  ' 65 - Close
                        strSql &= " And (Convert(int,cHdr.Status) = 65) "
                    Case 70                  ' 70 - Approved
                        strSql &= " And (Convert(int,cHdr.Status) = 70) "

                    Case Else       ' ALL
                        ' DO Nothing
                End Select
                ' -- End - Transaction Status ----------------------------

                ' -- Search ----------------------------------------------
                If Trim(arrParamString(46)) <> "" Then
                    strValue = Trim(arrParamString(46))
                    Select Case Val(arrParamString(30))
                        Case 11             ' 11 - Challan
                            strSql &= " And (cHdr.ChallanNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or cHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or cHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                                " Or ISNULL(opt.OptionName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ISNULL(gdStore.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ISNULL(gdCompany.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ISNULL(FinYr.YearName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ISNULL(gdVendor.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ISNULL(gdStore2.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ISNULL(cHdr.ChallanRefNo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ISNULL(cIssueRef.ChallanNo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ISNULL(cRecvRef.ChallanNo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                " Or ISNULL(iHdrRef.InvNo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                "   ) "

                        Case 21             ' 21 - Item
                            strSql &= " And cHdr.pRowID in (Select cDtl.ChallanHdrID From ChallanDtl cDtl " & _
                                "           Inner Join ItemMst itm on itm.pRowID = cDtl.ItemID " & _
                                "           Inner Join GenMst gdP on gdP.pGenRowID = itm.ProdID " & _
                                "           Inner Join GenMst gdSC on gdSC.pGenRowID = gdP.chrVal3 " & _
                                "           Inner Join GenMst gdC on gdC.pGenRowID = gdSC.chrVal1 " & _
                                "           Left join GenMst gdClr On gdClr.pGenRowID = cDtl.ColorID " & _
                                "           Left join GenSizeGroupMst gdSz On gdSz.GenRowID = cDtl.SizeID " & _
                                "           Where cDtl.ChallanHdrID = cHdr.pRowID " & _
                                "               And ( cDtl.ItemID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                "                   Or itm.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                "                   Or itm.ItemNo like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                                "                   Or itm.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                "                   Or ISNULL(gdClr.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                "                   Or ISNULL(gdSz.SizeGroupDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                "                   Or ISNULL(gdP.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                "                   Or ISNULL(gdSC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                "                   Or ISNULL(gdC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                "                   ) " & _
                                "       ) "

                        Case Else           ' ALL
                            ' DO Nothing
                    End Select
                End If
                ' -- End - Search ----------------------------------------

                ' -- Selection Criteria ----------------------------------
                ' Company, Party, Other Store
                strSql &= FrontObject.GetMultiSelectionHelp("cHdr.CompanyID ", Trim(arrParamString(81)))
                strSql &= FrontObject.GetMultiSelectionHelp("cHdr.VendorID ", Trim(arrParamString(82)))
                strSql &= FrontObject.GetMultiSelectionHelp("cHdr.ToStoreID ", Trim(arrParamString(83)))

                ' Product Category
                strSql &= FrontObject.GetMultiSelectionHelp("gdSC.chrVal1 ", Trim(arrParamString(84)), "cHdr.pRowID in (Select cDtl.ChallanHdrID From ChallanDtl cDtl " & _
                    " Inner Join ItemMst itm on itm.pRowID = cDtl.ItemID " & _
                    " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
                    " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
                    " Where cDtl.ChallanHdrID = cHdr.pRowID ##WHERE## )")

                ' Product Sub Category
                strSql &= FrontObject.GetMultiSelectionHelp("gdProd.chrVal3 ", Trim(arrParamString(85)), "cHdr.pRowID in (Select cDtl.ChallanHdrID From ChallanDtl cDtl " & _
                    " Inner Join ItemMst itm on itm.pRowID = cDtl.ItemID " & _
                    " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
                    " Where cDtl.ChallanHdrID = cHdr.pRowID ##WHERE## )")


                ' Product
                strSql &= FrontObject.GetMultiSelectionHelp("Itm.ProdID ", Trim(arrParamString(86)), "cHdr.pRowID in (Select cDtl.ChallanHdrID From ChallanDtl cDtl " & _
                    " Inner Join ItemMst itm on itm.pRowID = cDtl.ItemID " & _
                    " Where cDtl.ChallanHdrID = cHdr.pRowID ##WHERE## )")

                ' -- End - Selection Criteria ----------------------------
                ' == End - Advance Search ======================================================================
            End If

            '=====For Material And Style Vinay Kumar Rai====================================================
            strSql &= "and cHdr.numVal1=" & Val(strMaterialType) & " Order by cHdr.StockDt Desc, cHdr.pRowID Desc "


            DataSet = CommonFxn.GetData(strSql)
            FillData = DataSet.Tables(0)
            ' == End - Load Data ===========================================================================

            ' --- To Compute Total Number of Pages -------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(DataSet.Tables(0).Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' --------------------------------------------------------
        End Function
        Public Sub FillGrid()

            'btnReady.Visible = False : btnApprove.Visible = False : btnRework.Visible = False
            'btnCancel.Visible = False : btnDelete.Visible = False
            If IsNothing(dtDtl) Then Exit Sub

            Dim strAnchorString, strValue, strValue1, strValue2 As String
            Dim intAllCommentCount, intUnreadCommentCount As Int16
            Dim intReady, intApprove, intRework, intCancel, intDelete As Integer
            Dim blnEdit, blnApprove, blnDelete, IsChallanUsed, blnCanReady, blnCanApprove, blnCanRework, blnCanCancel, blnCanDelete, blnShowCheckBox As Boolean

            ' ---------------- Init Variables ----------------------------------------------------------
            If Trim(cboStores.SelectedValue) <> "" Then
                blnEdit = CommonFxn.GetOption(Mid(strOptionID, 1, 7) & "11", Trim(cboStores.SelectedValue))
                blnApprove = CommonFxn.GetOption(Mid(strOptionID, 1, 7) & "12", Trim(cboStores.SelectedValue))
                blnDelete = CommonFxn.GetOption(Mid(strOptionID, 1, 7) & "21", Trim(cboStores.SelectedValue))
            End If
            ' ------------------------------------------------------------------------------------------

            ' ---------------- Heading -----------------------------------------------------------------
            Response.Write("<table cellSpacing='0' cellPadding='1' width='100%' border='0'>")
            ' Row 1
            Response.Write("<tr>")
            Response.Write("<td nowrap width='23%' colspan='7' align='center' valign='middle' class='silver Bold XXSmall BorderLeftSilver BorderRightWhite BorderTopSilver'>Challan Details</td>")
            If Trim(cboStores.SelectedValue) = "" Then
                Response.Write("<td nowrap width='12%' rowspan='2' align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderBottomSilver BorderTopSilver'>Store/PU</td>")
            End If
            Response.Write("<td nowrap width='18%' rowspan='2' align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderBottomSilver BorderTopSilver'>Company</td>")
            Response.Write("<td nowrap width='30%' rowspan='2' align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderBottomSilver BorderTopSilver'>Particulars</td>")
            Response.Write("<td nowrap width='16%' colspan='2' align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>Reference</td>")
            Response.Write("<td nowrap width='2%' rowspan='2' align='center' valign='middle' class='silver Bold XXSmall BorderRightSilver BorderBottomSilver BorderTopSilver'>Select")
            If dtDtl.Rows.Count > 1 Then Response.Write("<br /><input type='checkbox' id='chkAll' name='chkAll' value='1' onclick=SetArrayNValueByID('chkRemove','chk',this.checked,'hdCheckBoxCount',true) />")
            Response.Write("</td>")
            Response.Write("</tr>")

            ' Row 2
            Response.Write("<tr>")
            Response.Write("<td nowrap width='3%' colspan='3' align='center' valign='middle' class='silver Bold XXSmall BorderLeftSilver BorderRightWhite BorderBottomSilver BorderTopWhite'>&nbsp;</td>")
            Response.Write("<td nowrap width='2%' align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderBottomSilver BorderTopWhite'>ID</td>")
            Response.Write("<td nowrap width='6%' align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderBottomSilver BorderTopWhite'>Number</td>")
            Response.Write("<td nowrap width='6%' align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderBottomSilver BorderTopWhite'>Stock Date</td>")
            Response.Write("<td nowrap width='6%' align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderBottomSilver BorderTopWhite'>Tranx Date</td>")
            Response.Write("<td nowrap width='8%' align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderBottomSilver BorderTopWhite'>Number</td>")
            Response.Write("<td nowrap width='8%' align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderBottomSilver BorderTopWhite'>Date</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------

            ' ---------------- Put Data ----------------------------------------------------------------
            Dim j, intStartRow, iCheckbox As Integer
            intStartRow = (intSelectedPage * intPageSize)
            intReady = 0 : intApprove = 0 : intRework = 0 : intCancel = 0 : intDelete = 0 : iCheckbox = 0
            For j = intStartRow To dtDtl.Rows.Count - 1
                If j >= ((intSelectedPage + 1) * intPageSize) Then Exit For

                ' -- Init Variables -------------------------------
                If Trim(cboStores.SelectedValue) = "" Then
                    blnEdit = CommonFxn.GetOption(Mid(strOptionID, 1, 7) & "11", Trim(dtDtl.Rows(j).Item("StoreID")))
                    blnApprove = CommonFxn.GetOption(Mid(strOptionID, 1, 7) & "12", Trim(dtDtl.Rows(j).Item("StoreID")))
                    blnDelete = CommonFxn.GetOption(Mid(strOptionID, 1, 7) & "21", Trim(dtDtl.Rows(j).Item("StoreID")))
                End If

                IsChallanUsed = POFxn.IsChallanInUse(dtDtl.Rows(j).Item("TrxType"), dtDtl.Rows(j).Item("pRowID"))
                blnCanReady = blnEdit And dtDtl.Rows(j).Item("Status") < 20
                blnCanDelete = blnDelete And dtDtl.Rows(j).Item("Status") < 20
                'Toram Customization(Approval Button---25APR2015)
                'blnCanApprove = blnApprove And Val(dtDtl.Rows(j).Item("TrxType")) = 86 And dtDtl.Rows(j).Item("Status") = 20
                blnCanApprove = blnApprove And dtDtl.Rows(j).Item("Status") = 20

                blnCanCancel = (blnEdit Or blnApprove) And dtDtl.Rows(j).Item("Status") <> 50 And dtDtl.Rows(j).Item("Status") > 0 _
                    And Not IsChallanUsed And (blnApprove Or dtDtl.Rows(j).Item("Status") <> 65) ' If Approved, need Approval rights to Cancel
                blnCanRework = (blnEdit > 0 Or blnApprove) And dtDtl.Rows(j).Item("Status") > 0 _
                    And Not IsChallanUsed And (blnApprove Or dtDtl.Rows(j).Item("Status") <> 65) ' If Approved, need Approval rights to Rework
                blnShowCheckBox = blnCanReady Or blnCanApprove Or blnCanRework Or blnCanCancel Or blnCanDelete

                strAnchorString = "javascript:OpenStockTransaction(" & Chr(34) & dtDtl.Rows(j).Item("TrxType") & Chr(34) & "," & Chr(34) & dtDtl.Rows(j).Item("pRowID") & Chr(34) & ")"
                ' -------------------------------------------------

                ' -- Format Row -----------------------------------
                Response.Write("<tr>")

                ' Status
                Response.Write("<td nowrap align='center' valign='top' class='BorderLeftSilver BorderRight BorderTop XXSmall'>")
                strValue = StockTranxStatus(Val(dtDtl.Rows(j).Item("Status")), FrontCommon.StatusType.Icon)
                strValue2 = StockTranxStatus(Val(dtDtl.Rows(j).Item("Status")), FrontCommon.StatusType.Caption)
                ''strValue = FrontObject.PurchaseOrderStatus(Val(dtDtl.Rows(j).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Icon)
                ''strValue2 = FrontObject.PurchaseOrderStatus(Val(dtDtl.Rows(j).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Caption)
                Response.Write("<img src='" & strValue & "' title='" & strValue2 & "' alt='" & strValue2 & "' />")
                Response.Write("</td>")

                ' Comment
                strValue1 = "" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~41~41")) & " - " & Replace(Trim(dtDtl.Rows(j).Item("ChallanNo")), "'", "&#39;") & "; " _
                    & "Store - " & Replace(Trim(dtDtl.Rows(j).Item("StoreName")), "'", "&#39;") & "; " _
                    & "Transaction - " & Replace(Trim(dtDtl.Rows(j).Item("TrxTypeName")), "'", "&#39;") & "; " _
                    & "Company - " & Replace(Trim(dtDtl.Rows(j).Item("CompanyName")), "'", "&#39;") & "; "
                If Trim(dtDtl.Rows(j).Item("VendorName")) <> "" Then strValue1 &= "Vendor - " & Replace(Trim(dtDtl.Rows(j).Item("VendorName")), "'", "&#39;") & "; "
                If Trim(dtDtl.Rows(j).Item("ToStoreName")) <> "" Then strValue1 &= "Other Store - " & Replace(Trim(dtDtl.Rows(j).Item("ToStoreName")), "'", "&#39;") & "; "

                strValue = "javascript:jsCallMasterForm(" & Chr(34) & "COMMENTS" & Chr(34) & "," _
                            & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," _
                            & Chr(34) & "36" & Chr(34) & "," & Chr(34) & FrontObject.removeZeros(dtDtl.Rows(j).Item("pRowID"), 3) & Chr(34) & " , " _
                            & Chr(34) & Chr(34) & " , " & Chr(34) & strValue1 & Chr(34) & ")"

                intAllCommentCount = 0 : intUnreadCommentCount = 0
                strValue1 = POFxn.GetCommentIcon("36", Trim(dtDtl.Rows(j).Item("pRowID")), intAllCommentCount, intUnreadCommentCount, CommonFxn.User.ID)
                strValue2 = IIf(intAllCommentCount < 1, "", IIf(intUnreadCommentCount < 1, "", Format(intUnreadCommentCount, "#") & " of ") & Format(intAllCommentCount, "#") & " ") & "Comments"
                Response.Write("<td nowrap align='center' valign='top' class='BorderRight BorderTop XXSmall'>")
                Response.Write("<img style='CURSOR: pointer' alt='" & strValue2 & "' src='" & strValue1 & "' onclick='" & strValue & "' />")
                Response.Write("</td>")

                ' Enclosures
                Response.Write("<td nowrap align='center' valign='top' class='BorderRight BorderTop XXSmall'>")
                If dtDtl.Rows(j).Item("EnclCount") > 0 Then
                    strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/icon_saveall.gif"
                    Response.Write("<img style='CURSOR: pointer' alt='" & Format(dtDtl.Rows(j).Item("EnclCount"), "0") & " Enclosure(s)' src='" & strValue1 & "' onclick='" & strAnchorString & "'>")
                Else
                    Response.Write("&nbsp;")
                End If
                Response.Write("</td>")
                '--------------------------------------------------------------

                ' Challan ID
                Response.Write("<td nowrap align='left' valign='top' class='BorderRight BorderTop XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorString & "'>" & FrontObject.removeZeros(dtDtl.Rows(j).Item("pRowID"), 3) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Challan No.
                Response.Write("<td nowrap align='left' valign='top' class='BorderRight BorderTop XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorString & "'>" & Trim(dtDtl.Rows(j).Item("ChallanNo")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Stock Date
                Response.Write("<td nowrap align='left' valign='top' class='BorderRight BorderTop XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorString & "'>" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("StockDt"), intDtFormat, True, False) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Tranx Date
                Response.Write("<td nowrap align='left' valign='top' class='BorderRight BorderTop XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorString & "'>" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("TrxDt"), intDtFormat, True, False) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Store
                If Trim(cboStores.SelectedValue) = "" Then
                    Response.Write("<td nowrap align='left' valign='top' class='BorderRight BorderTop XXSmall'>")
                    Response.Write("<a class='questions'  href='" & strAnchorString & "'>" & Trim(dtDtl.Rows(j).Item("StoreName")) & "</a>")
                    Response.Write("&nbsp;</td>")
                End If

                ' Company
                Response.Write("<td nowrap align='left' valign='top' class='BorderRight BorderTop XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorString & "'>" & Trim(dtDtl.Rows(j).Item("CompanyName")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Particulars
                strValue = Trim(dtDtl.Rows(j).Item("TrxTypeName"))
                '==============================Modified for supplier / Processor/JobWorker=======Vinay Kumar Rai========== 
                If InStr("__11__13__14__23__24__33__34__36__46__53__54__", "_" & Format(Val(dtDtl.Rows(j).Item("TrxType")), "00") & "_") > 0 Then
                    strValue &= IIf(Trim(strValue) = "", "", "<br />") _
                        & "&nbsp;<small>(" & Trim(dtDtl.Rows(j).Item("VendorName")) & ")</small>"
                ElseIf InStr("__26__31__", "_" & Format(Val(dtDtl.Rows(j).Item("TrxType")), "00") & "_") > 0 Then
                    strValue &= IIf(Trim(strValue) = "", "", "<br />") _
                        & "&nbsp;<small>(" & Trim(dtDtl.Rows(j).Item("ToStoreName")) & ")</small>"
                End If
                Response.Write("<td nowrap align='left' valign='top' class='BorderRight BorderTop XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorString & "'>" & Trim(strValue) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Challan Ref No.
                strValue = "" : strValue1 = ""
                '==============================Modified for supplier / Processor/JobWorker=======Vinay Kumar Rai========== 
                If InStr("__11__13__23__33__53__14__24__34__54__", "_" & Format(Val(dtDtl.Rows(j).Item("TrxType")), "00") & "_") > 0 Then
                    strValue = Trim(dtDtl.Rows(j).Item("ChallanRefNo"))
                    strValue1 = CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("ChallanRefDt"), intDtFormat, True, False)

                ElseIf InStr("__46__", "_" & Format(Val(dtDtl.Rows(j).Item("TrxType")), "00") & "_") > 0 Then
                    strValue = Trim(dtDtl.Rows(j).Item("RefInvoiceNo"))
                    strValue1 = CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("RefInvoiceDt"), intDtFormat, True, False)

                ElseIf InStr("__26__", "_" & Format(Val(dtDtl.Rows(j).Item("TrxType")), "00") & "_") > 0 Then
                    strValue = Trim(dtDtl.Rows(j).Item("RefRecvChallanNo"))
                    strValue1 = CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("RefRecvChallanDt"), intDtFormat, True, False)

                ElseIf InStr("__31__", "_" & Format(Val(dtDtl.Rows(j).Item("TrxType")), "00") & "_") > 0 Then
                    strValue = Trim(dtDtl.Rows(j).Item("RefIssueChallanNo"))
                    strValue1 = CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("RefIssueChallanDt"), intDtFormat, True, False)

                ElseIf InStr("__12__81__86__", "_" & Format(Val(dtDtl.Rows(j).Item("TrxType")), "00") & "_") > 0 Then
                    strValue = "" : strValue1 = ""
                    ' No Reference
                End If
                Response.Write("<td nowrap align='left' valign='top' class='BorderRight BorderTop XXSmall'>")
                If Trim(strValue) <> "" Then Response.Write("<a class='questions' href='" & strAnchorString & "'>" & Trim(strValue) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Challan Ref Date
                Response.Write("<td nowrap align='left' valign='top' class='BorderRight BorderTop XXSmall'>")
                If Trim(strValue1) <> "" Then Response.Write("<a class='questions' href='" & strAnchorString & "'>" & strValue1 & "</a>")
                Response.Write("&nbsp;</td>")

                ' Remove Checkbox
                Response.Write("<td nowrap align='center' valign='top' class='BorderRightSilver BorderTop XXSmall'>&nbsp;")
                Response.Write("<input type='checkbox' id='chkRemove_" & iCheckbox & "' name='chkRemove_" & iCheckbox & "' value='" & dtDtl.Rows(j).Item("StoreID") & "|" & dtDtl.Rows(j).Item("TrxType") & "|" & dtDtl.Rows(j).Item("pRowID") & "|" & Format(dtDtl.Rows(j).Item("Status"), "0") & "|" & Replace(dtDtl.Rows(j).Item("ChallanNo"), "'", "&#39;") & "' " & IIf(blnShowCheckBox, "", " disabled ") & " />")
                iCheckbox += 1
                Response.Write("&nbsp;</td>")

                Response.Write("</tr>")
                ' -------------------------------------------------
                If blnCanReady Then intReady += 1
                If blnCanApprove Then intApprove += 1
                If blnCanRework Then intRework += 1
                If blnCanCancel Then intCancel += 1
                If blnCanDelete Then intDelete += 1
            Next
            '-- ---------------- Footer --------------------------------------------------------------------
            Response.Write("<tr><td nowrap colspan='" & (12 + IIf(Trim(cboStores.SelectedValue) = "", 1, 0)) & "' class='FourPX BorderTopSilver'>&nbsp;")
            Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='" & iCheckbox & "' />")
            Response.Write("</td></tr>")
            Response.Write("</table>")

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            Response.Write("       <tr>")
            Response.Write("           <td nowrap align='left' class='questext2'>&nbsp;")

            Response.Write("&nbsp;<img alt='Open' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.OpenBlue) & "' />&nbsp;Open;&nbsp;")
            Response.Write("&nbsp;<img alt='Ready' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.Ready) & "' />&nbsp;Ready;&nbsp;")
            Response.Write("&nbsp;<img alt='Approved' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptIcon) & "' />&nbsp;Approved;&nbsp;")
            Response.Write("&nbsp;<img alt='Cancelled' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CrossBlue) & "' />&nbsp;Cancelled;&nbsp;")

            Response.Write("            </td>")
            Response.Write("            <td align='right' valign='top'>")
            If intReady > 0 Then Response.Write("<input type='button' id='btnReady' name='btnReady' value='Ready' runat='server' class='InputButtonBorder XXSmall' style='width: 60px; height: 20px' onclick=" & Chr(34) & "javascript:BulkAction(20,'Ready')" & Chr(34) & ";/>")
            If intCancel > 0 Then Response.Write("<input type='button' id='btnCancel' name='btnCancel' value='Cancel' runat='server' class='InputButtonBorder XXSmall' style='width: 60px; height: 20px' onclick=" & Chr(34) & "javascript:BulkAction(50,'Cancel')" & Chr(34) & "; />")
            If intApprove > 0 Then Response.Write("<input type='button' id='btnApprove' name='btnApprove' value='Approve' runat='server' class='InputButtonBorder XXSmall' style='width: 60px; height: 20px' onclick=" & Chr(34) & "javascript:BulkAction(70,'Approve')" & Chr(34) & "; />")
            If intDelete > 0 Then Response.Write("<input type='button' id='btnDelete' name='btnDelete' value='Delete' runat='server' class='InputButtonBorder XXSmall' style='width: 60px; height: 20px' onclick=" & Chr(34) & "javascript:BulkAction(7,'Delete')" & Chr(34) & "; />")
            If intRework > 0 Then Response.Write("<input type='button' id='btnRework' name='btnRework' value='Rework' runat='server' class='InputButtonBorder XXSmall' style='width: 60px; height: 20px' onclick=" & Chr(34) & "javascript:BulkAction(0,'Rework')" & Chr(34) & "; />")
            Response.Write("                &nbsp;")
            Response.Write("            </td>")
            Response.Write("        </tr>")
            Response.Write("</table>")

            'btnReady.Visible = intReady > 0
            'btnApprove.Visible = intApprove > 0
            'btnRework.Visible = intRework > 0
            'btnCancel.Visible = intCancel > 0
            'btnDelete.Visible = intDelete > 0
        End Sub
#End Region

#Region " Status Image "
        Public Function StockTranxStatus(ByVal iStatus As Integer, Optional ByVal statusType__1 As FrontCommon.StatusType = FrontCommon.StatusType.Icon) As String
            Dim strValue As String = ""
            Select Case iStatus
                Case 50            '' Cancel
                    If statusType__1 = FrontCommon.StatusType.Caption Then
                        strValue = "Cancelled"
                    Else : strValue = FrontObject.GetIcon(FrontCommon.IconInfoTypeEnum.CrossBlue)
                    End If
                Case 65            '' Approve
                    If statusType__1 = FrontCommon.StatusType.Caption Then
                        strValue = "Close"
                    Else : strValue = FrontObject.GetIcon(FrontCommon.IconInfoTypeEnum.CloseBlue)
                    End If
                Case 70            '' Approve
                    If statusType__1 = FrontCommon.StatusType.Caption Then
                        strValue = "Approved"
                    Else : strValue = FrontObject.GetIcon(FrontCommon.IconInfoTypeEnum.AcceptIcon)
                    End If
                Case 20            '' Ready
                    If statusType__1 = FrontCommon.StatusType.Caption Then
                        strValue = "Ready"
                    Else : strValue = FrontObject.GetIcon(FrontCommon.IconInfoTypeEnum.Ready)
                    End If
                Case 0             '' Open
                    If statusType__1 = FrontCommon.StatusType.Caption Then
                        strValue = "Open"
                    Else : strValue = FrontObject.GetIcon(FrontCommon.IconInfoTypeEnum.OpenBlue)
                    End If
            End Select
            Return strValue
        End Function
#End Region

#Region " Delete, Ready, Cancel, Approve, Rework "
        'Protected Sub btnSetStatus_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnDelete.ServerClick, btnCancel.ServerClick, btnApprove.ServerClick, btnReady.ServerClick, btnRework.ServerClick
        '    Dim i As Integer
        '    Dim strTemp, arrCheck(), arrRow() As String
        '    Dim blnSuccess As Boolean

        '    strTemp = Request("chkRemove")
        '    If Trim(strTemp) = "" Then Exit Sub
        '    arrCheck = Split(strTemp, ",")
        '    For i = 0 To arrCheck.Length - 1
        '        arrRow = Split(arrCheck(i), "|")
        '        If arrRow.Length > 3 Then
        '            If UCase(sender.id) = "BTNDELETE" Then
        '                blnSuccess = POFxn.RemoveStockTransaction(arrRow(0), arrRow(1), arrRow(2), Val(arrRow(3)))
        '            Else
        '                blnSuccess = POFxn.SaveStockTransactionStatus(arrRow(0), arrRow(1), arrRow(2), Val(arrRow(3)), IIf(UCase(sender.id) = "BTNCANCEL", 50, IIf(UCase(sender.id) = "BTNAPPROVE", 65, IIf(UCase(sender.id) = "BTNREADY", 20, 0))))
        '            End If
        '            strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") _
        '                & IIf(blnSuccess, 1, 0) & "`" & IIf(Trim(arrRow(4)) = "", FrontObject.removeZeros(arrRow(2), 3), arrRow(4))
        '        End If
        '    Next
        '    dtDtl = FillData()
        'End Sub

        Private Sub btnBulkUpdate_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnBulkUpdate.ServerClick
            Dim i, iAction As Int16
            Dim arrCheck(), arrChk() As String
            Dim blnSuccess As Boolean

            iAction = (Request("hdBulkActionType"))
            'If iAction < 1 Then Exit Sub
            arrCheck = Split(Trim(Request("hdBulkActionParameter")), "~")

            For i = 0 To arrCheck.Length - 1
                arrChk = Split(arrCheck(i), "|")
                If Trim(arrChk(0)) = "" Or arrChk.Length < 2 Then Continue For

                If iAction = 70 And Val(arrChk(3)) <> 20 Then Continue For
                If iAction = 20 And Val(arrChk(3)) <> 0 Then Continue For
                blnSuccess = CommonFxn.ExecuteQuery("Begin Tran") >= 0
                If iAction = 7 Then
                    If blnSuccess And Val(arrChk(3)) = 0 Then
                        blnSuccess = POFxn.RemoveStockTransaction(arrChk(0), arrChk(1), arrChk(2), Val(arrChk(3)))
                    Else
                        blnSuccess = False
                    End If

                Else
                    ''IIf(UCase(sender.id) = "BTNCANCEL", 50, IIf(UCase(sender.id) = "BTNAPPROVE", 65, IIf(UCase(sender.id) = "BTNREADY", 20, 0)))
                    If blnSuccess Then blnSuccess = POFxn.SaveStockTransactionStatus(arrChk(0), arrChk(1), arrChk(2), Val(arrChk(3)), iAction)
                End If

                If blnSuccess Then
                    CommonFxn.ExecuteQuery("Commit Tran")
                Else : CommonFxn.ExecuteQuery("Rollback Tran")
                End If

                strRemoveStatus = strRemoveStatus & IIf(strRemoveStatus <> "", "|", "") _
                    & IIf(blnSuccess, 1, 0) & "`" & arrChk(1)
            Next
            dtDtl = FillData()
        End Sub
#End Region

#Region " Client Side Script "

        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('STOCKTRANXNAV', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            '----------Global Variable Intialization for C1 Window Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            ' ---- Save Values -----------------------------------------------------
            sbScript.Append("function BulkAction(iAction, sAction) {" & vbNewLine)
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
            sbScript.Append("       alert('Please select at least ONE Name.'); return; }" & vbNewLine)

            sbScript.Append("   if(!confirm('Are you sure to ' + sAction + ' the selected Record?')) return;" & vbNewLine)

            sbScript.Append("   SetValueByID('hdBulkActionType', '', iAction);" & vbNewLine)
            sbScript.Append("   SetValueByID('hdBulkActionParameter', '', str);" & vbNewLine)
            sbScript.Append("   SetAttributeByID('" & btnBulkUpdate.ClientID & "', '', 'click', '');" & vbNewLine)
            sbScript.Append("   return;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- Open Stock Transaction ------------------------------------------
            sbScript.Append("function OpenStockTransaction(jTrxType, jTrxID) {" & vbNewLine)
            sbScript.Append("   var jStoreID = GetValueByID('cboStores','vcbo');" & vbNewLine)
            sbScript.Append("   jsCallMasterForm('STOCKTRANX', jTrxID, " & strOptionID & ", jTrxType, jStoreID)" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            ' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If Trim(strRemoveStatus) <> "" Then
                sbScript.Append(" setTimeout(" & Chr(34) & "jsShowRemoveList('" & FrontObject.FixURL(Trim(strRemoveStatus), False) & "')" & Chr(34) & ", 500);" & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub

#End Region
    End Class
End Namespace
