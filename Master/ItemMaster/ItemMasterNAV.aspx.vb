Imports C1.Web.UI.Controls.C1Menu
Namespace BuyerEaseBH

    Partial Class ItemMasterNAV
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As BuyerEaseBH.FrontCommon
        Public POFxn As POClass

        Public Dataset As New DataSet
        Public dtMaterial As DataTable
        Public dRow() As DataRow

        Public strOptionID, strStyleID, strAdvQry, sValue As String
        Public strRemoveStatus, strParamString, strParamText, arrParamString() As String
        Public intDtFormat, intOpenMode As Integer
        Public intPageSize, intTotalPages As Integer
        Public intSelectedPage As Integer = 1
        Public isAdvanceSearch As Boolean = False


        'Public PageSize As Integer = 20
        'Public CurrentPageIndex As Integer = 1
        'Public TotalPage As Integer = 0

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

        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here
            Dim intLoop As Integer

            CommonFxn = Session("CommonFxn")
            FrontObject = New BuyerEaseBH.FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Request("OptionID")
            intOpenMode = Request("OpenMode")
            strParamString = Trim(Request("ParamInfo"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")

            ' -- Advance Search String -------------------------------------
            If Trim(Request("hdLoadStyleID")) <> "" Then strStyleID = Trim(Request("hdLoadStyleID"))
            ' --------------------------------------------------------------

            ' -- Advance Search String -----------------------------------------
            If Trim(Replace(Request("hdParam"), "$", "'")) <> "" Then strParamString = Trim(Replace(Request("hdParam"), "$", "'"))
            If Trim(Trim(Request("hdParamText"))) <> "" Then strParamText = Trim(Request("hdParamText"))
           

            arrParamString = strParamString.Split("|")
            If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)

            For intLoop = 81 To 119
                If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                    arrParamString(intLoop) = "'" & Replace(arrParamString(intLoop), ",", "','") & "'"
                End If
            Next
            ' -----------------------------------------------------------------

            ' ----- Work on Paging --------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            ' If intSelectedPage = 0 Then intSelectedPage += 1
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' -------------------------------------------------------------
            If Trim(strParamString) <> "" Then
                isAdvanceSearch = True
                'intPageSize = 100
            Else
                isAdvanceSearch = False
            End If
            If Not Page.IsPostBack Then
                FrontObject.FillDropDown(cboSearchType, "Any Field~0|Item Description~1")
                btnSearchGo_ServerClick(sender, e)

            End If
            CalculateTotalPages(isAdvanceSearch)
            If Not IsPostBack() Then
                dtMaterial = FillDetail()
            Else
                dtMaterial = FillDetail("", intSelectedPage)
            End If
            'dtMaterial = FillDetail()
            BuildBulkUpdateMenu()
            ButtDisable.Attributes.Add("onclick", "javascript:BulkAction(1,'Disable','" & btnBulkUpdate.ClientID & "')")
            ButtEnable.Attributes.Add("onclick", "javascript:BulkAction(2,'Enable','" & btnBulkUpdate.ClientID & "')")
            ''ButtRemove.Attributes.Add("onclick", "return CheckItemSelection('Are you sure to DELETE selected Items?',0)")
            ErrorCode2Msg()

            Me.Title = "Item Master"
        End Sub

        Private Sub BuildBulkUpdateMenu()
            mnuBulkUpdate.DisplayVisible = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020")
            If Not mnuBulkUpdate.Visible Then Exit Sub
            Dim sVal As String
            ' --- Build Menu ---------------------------------
            mnuBulkUpdate.Items.Clear()
            Dim c1MenuItem As New C1MenuItem
            c1MenuItem = FrontObject.CreateC1MenuItem(0, "Bulk Update", "")
            mnuBulkUpdate.Items.Add(c1MenuItem)
            ''btnApprove.Attributes.Add("onclick", "callSubmit();  return confirm('Are you sure to Approge the Product Offer No. " & dtHdr.Rows(0).Item("OfferNo") & "')")
            FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 1, "Generate SKU No.", "javascript:RegerateSKUNo()")
            FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 2, "Change Product", "javascript:BulkUpdatePromptForHelp('256','Product','ProdID')")
            FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 3, "Change Collection", "javascript:BulkUpdatePromptForHelp('954','Collection','CollectionID')")
            FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 4, "Change Production Route", "javascript:BulkUpdatePromptForHelp('229','Production Route','TnAID')")
            FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 5, "Change Season", "javascript:BulkUpdatePromptForHelp('203','Season','SeasonID')")

            sVal = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")
            FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 6, "Change " & sVal, "javascript:BulkUpdatePromptForHelp('973','" & sVal & "','ThemeID')")
            FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 7, "Change Brand", "javascript:BulkUpdatePromptForHelp('975','Brand','BrandID')")

            sVal = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~26")

            FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 8, "Change " & sVal, "javascript:BulkUpdatePromptForHelp('974','" & sVal & "','ClassificationID')")
            FrontObject.CreateChildC1MenuItem(c1MenuItem, 111 + 4, "Change Customer", "javascript:BulkUpdatePromptForHelp('979','Customer','CustomerID')")
            FrontObject.CreateChildC1MenuItem(c1MenuItem, 111 + 5, "Change Vendor", "javascript:BulkUpdatePromptForHelp('960','Vendor','VendorID')")
            FrontObject.CreateChildC1MenuItem(c1MenuItem, 111 + 6, "Change Factory", "javascript:BulkUpdatePromptForHelp('960','Factory','VendorID2')")
            '-----------------------------------------------
            mnuBulkUpdate.ClickToOpen = CBool(CommonFxn.User.ScreenType)
        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub

        Protected Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick
            intSelectedPage = 0
        End Sub

#Region " Fill Data "
        Private Function FillDetail(Optional ByVal strProcRange As String = "", Optional ByVal intPage As Integer = 0) As DataTable
            Dim strQry, strSearch, strValue As String

            strSearch = Trim(txtSearch.Value)
            If strSearch = "" And isAdvanceSearch Then strSearch = arrParamString(47)
            ' ---- Load Items -----------------------------------------------------------
            If intPage = 0 Then
                strQry = " Select Top " & intPageSize & " Itm.pRowID As pRowID, ISNULL(Itm.ItemNo,'') As ItemNo, Itm.IntroCode, IsNull(Itm.IntroCode2,'') As IntroCode2, " & _
                    " ISNULL(Itm.ItemDescr,'') As ItemDescr, ISNULL(Itm.ItemBriefDescr,'') as ItemBriefDescr, " & _
                    " ISNULL(Itm.SeasonID,'') As SeasonID, ISNULL(GenSeason.MainDescr,'') As SeasonDescr, " & _
                    " ISNULL(Itm.ThemeID,'') As ThemeID, ISNULL(GenTheme.MainDescr,'') As ThemeDescr, " & _
                    " ISNULL(Itm.BrandID,'') As BrandID, ISNULL(GenBrand.MainDescr,'') As BrandDescr, " & _
                    " ISNULL(Itm.ClassificationID,'') As ClassificationID, ISNULL(GenClass.MainDescr,'') As ClassificationDescr, " & _
                    " ISNULL(Itm.VendorID,'') as VendorID, ISNULL(ven.DisplayName,'') as Vendor, " & _
                    " ISNULL(Itm.CustomerID,'') As CustomerID, ISNULL(Cust.DisplayName,'') as Customer, " & _
                    " " & _
                    " ISNULL(GenP.NumVal1, 0)As IsSet, ISNULL(GenP.NumVal3, 0) As IsSize," & _
                    " ISNULL(GenC.MainDescr,'') As CatgDescr, ISNULL(GenSC.MainDescr,'') As SCatgDescr," & _
                    " ISNULL(Genp.MainDescr,'') As ProdDescr, ISNULL(GenSize.MainDescr,'') As SizeDescr," & _
                    " ISNULL(Itm.ImageName,'') As ImageName, ISNULL(Itm.ImageExtn,'') As ImageExtn," & _
                    " ISNULL(ItmMatMst.pRowID,'') As SubRowID, ISNULL(ItmMatMst.ItemNo,'') As SubItemNo, " & _
                    " ISNULL(ItmMatMst.ItemDescr,'') As SubItemDescr, ISNULL(ItmMat.Qty,0) As SubQty," & _
                    " CountSKU.ColorID, " & _
                    " Itm.recEnable, Itm.recDirty, ISNULL(ft.FileIcon,'') As FileIcon, " & _
                    " (Select Count(*) from Enclosures e1 Where e1.ContextType = '11' And e1.ContextID = Itm.pRowID) As EnclCount, " & _
                    " " & _
                    " Itm.StatusDate, ISNULL(Itm.StatusCancelID, '') as StatusChangeID, " & _
                    " ISNULL(gdStatusReason.MainDescr, Itm.StatusCancelDescr) as StatusChangeDescr " & _
                    " " & _
                    " From ItemMst Itm " & _
                    " Inner Join CountSKU on CountSKU.pRowID = Itm.pRowID " & _
                    " Left Join GenMst GenP On GenP.pGenRowID = Itm.ProdID And GenP.GenID = '035'" & _
                    " Left Join GenMst GenSC On GenSC.pGenRowID = GenP.ChrVal3 And GenSC.GenID = '020'" & _
                    " Left Join GenMst GenC On GenC.pGenRowID = GenSC.ChrVal1 And GenC.GenID = '015'" & _
                    " Left outer join GenMst GenSize On GenSize.pGenRowID = Itm.SizeGroupID" & _
                    " Left outer join GenMst GenSeason On GenSeason.pGenRowID = Itm.SeasonID " & _
                    " Left outer join GenMst GenTheme On GenTheme.pGenRowID = Itm.ThemeID " & _
                    " Left outer join GenMst GenBrand On GenBrand.pGenRowID = Itm.BrandID " & _
                    " Left outer join GenMst GenClass On GenClass.pGenRowID = Itm.ClassificationID " & _
                    " Left Join AssoHeader ven on ven.pRowID = itm.VendorID " & _
                    " Left Join AssoHeader Cust On Cust.pRowID = Itm.CustomerID " & _
                    " Left Join FileTypes ft On ft.FileExtn = Upper(Itm.ImageExtn)" & _
                    " Left Join ItemSetMatrix ItmMat On ItmMat.ItemMstID = Itm.pRowID" & _
                    " Left Join ItemMSt ItmMatMst On ItmMatMst.pRowID = ItmMat.ItemID" & _
                    " Left Join Genmst gdStatusReason on gdStatusReason.pGenRowID = itm.StatusCancelID " & _
                    " Where 1=1 "

                If strProcRange <> "" Then strQry &= " And " & strProcRange

                ' -- Quick Search -----------------------------------------------------------
                If strSearch <> "" Then
                    strQry &= " And (Itm.ItemDescr like '%" & Replace(strSearch, "'", "''") & "%' "
                    strQry &= " Or Itm.ItemBriefDescr like '%" & Replace(strSearch, "'", "''") & "%' "
                    If cboSearchType.SelectedValue = 0 Then
                        strQry &= " Or Itm.ItemNo like '%" & Replace(strSearch, "'", "''") & "%' "
                        strQry &= " Or ISNULL(Itm.HologramNo,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strQry &= " Or Itm.ItemNo like '%" & Replace(FrontObject.PadZeros(strSearch, 2), "'", "''") & "%' "
                        strQry &= " Or Itm.IntroCode like '%" & Replace(strSearch, "'", "''") & "%' "
                        strQry &= " Or Itm.IntroCode2 like '%" & Replace(strSearch, "'", "''") & "%' "
                        strQry &= " Or Itm.HSCode like '%" & Replace(strSearch, "'", "''") & "%' "
                        strQry &= " Or ISNULL(ItmMatMst.ItemNo,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strQry &= " Or ISNULL(ItmMatMst.ItemNo,'') like '%" & Replace(FrontObject.PadZeros(strSearch, 2), "'", "''") & "%' "
                        strQry &= " Or ISNULL(ItmMatMst.IntroCode,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strQry &= " Or ISNULL(ItmMatMst.ItemDescr,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strQry &= " Or ISNULL(GenC.MainDescr,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strQry &= " Or ISNULL(GenSC.MainDescr,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strQry &= " Or ISNULL(GenP.MainDescr,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strQry &= " Or ISNULL(GenSize.MainDescr,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strQry &= " Or ISNULL(GenSeason.MainDescr,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strQry &= " Or ISNULL(GenTheme.MainDescr,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strQry &= " Or ISNULL(GenBrand.MainDescr,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strQry &= " Or ISNULL(GenClass.MainDescr,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strQry &= " Or ISNULL(ven.DisplayName,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strQry &= " Or ISNULL(Cust.DisplayName,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                    End If
                    strQry &= " ) "
                End If
                ' ---------------------------------------------------------------------------

                ' ---- Advance Search -------------------------------------------------------
                ' -- Period ------------------------------------
                Select Case Val(arrParamString(24))
                    Case 1, 2     ' 1 - Date of Creation; 2 - Date of Modification; 0 - All
                        strValue = IIf(Val(arrParamString(24)) = 1, "recAddDt", "recDt")
                        strQry &= " And Itm." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                            " And DateAdd(d, -1, Itm." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                    Case 3, 4     ' 3 - Date Discontinued; 2 - Date Recontinued; 0 - All
                        strQry &= " And Itm.StatusDate >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                            " And DateAdd(d, -1, Itm.StatusDate) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " " & _
                            " And Itm.StatusDate is not null " & _
                            " And " & IIf(Val(arrParamString(24)) = 3, "itm.recEnable = 0", " Itm.recEnable = 1") & ""

                    Case 12         ' 12 - Date Sample Request Recieved
                        strQry &= " And Itm.pRowID in (Select sr.ItemID From SampleRqstHdr sr " & _
                            "                           Where sr.ItemID = Itm.pRowID " & _
                            "                               And ISNULL(sr.RqstDt,sr.RecvdDt) >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                            "                               And DateAdd(d, -1, ISNULL(sr.RqstDt,sr.RecvdDt)) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " " & _
                            "                           ) "
                    Case 22, 42         ' 22 - Date PO Recieved; 42 - Shipped / Target
                        strValue = IIf(Val(arrParamString(24)) = 42, "ISNULL(POItemHdr.ShipDt,ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt))", "ISNULL(POHdr.BuyerPODt,POHdr.ReciptDate)")
                        strQry &= " And Itm.pRowID in (Select POItemDtl.ItemID From POItemDtl " & _
                            "                           Inner join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                            "                           Inner join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                            "                           Where POItemDtl.ItemID = Itm.pRowID " & _
                            "                               And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                            "                               And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " " & _
                            "                           ) "
                    Case Else       ' ALL
                        ' DO Nothing
                End Select
                ' -- End - Period ------------------------------

                ' -- Status ------------------------------------
                Select Case Val(arrParamString(25))

                    Case 1     ' 1 - Approved
                        strQry &= " And Itm.Status = '3' "
                    Case 2     ' 2 - Not Approved
                        strQry &= " And Itm.Status <> '3' "
                    Case 3     ' 3 - Discontinued
                        strQry &= " And Itm.recEnable = 0 And itm.StatusDate is not null "
                    Case 4     ' 2 - Recontinued
                        strQry &= " And Itm.recEnable = 1 And Itm.StatusDate is not null "

                    Case 11, 12, 15     ' Sample Request => 11 - Recieved; 12 - In Progress; 15 - Rejected
                        If Val(arrParamString(25)) = 15 Then            ' 15 - Rejected
                            strValue = " And Convert(int,sr.Status) in (50,65) "
                        ElseIf Val(arrParamString(25)) = 12 Then        ' 12 - In Progress
                            strValue = " And Convert(int,sr.Status) = 20 "
                        Else : strValue = ""                            ' 11 - Recieved
                        End If
                        strQry &= " And Itm.pRowID in (Select sr.ItemID From SampleRqstHdr sr Where sr.ItemID = Itm.pRowID " & strValue & " ) "

                    Case 21, 22, 41     ' PO => 21 - Recieved; 22 - In Progress; 41 - Shipped
                        If Val(arrParamString(25)) = 41 Then            ' 41 - Shipped
                            strValue = " And POItemHdr.ShipDt is not null "
                        ElseIf Val(arrParamString(25)) = 22 Then        ' 22 - In Progress
                            strValue = " And Convert(int,POHdr.Status) in (0,20) And Convert(int,POItemHdr.Status) in (0,20) "
                        Else : strValue = ""                            ' 21 - Recieved
                        End If

                        strQry &= " And Itm.pRowID in (Select POItemDtl.ItemID From POItemDtl " & _
                            "                           Inner join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                            "                           Inner join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                            "                           Where POItemDtl.ItemID = Itm.pRowID " & strValue & " ) "

                    Case Else       ' ALL
                        ' DO Nothing
                End Select
                ' -- End - Status ------------------------------

                ' -- Image -------------------------------------
                Select Case Val(arrParamString(26))

                    Case 1     ' 1 - Loaded
                        strQry &= " And Itm.ImageName <> ''  And Itm.ImageExtn <> '' "

                    Case 2     ' 2 - Not Loaded
                        strQry &= " And Itm.ImageName = ''  And Itm.ImageExtn = '' "

                    Case Else       ' ALL
                        ' DO Nothing
                End Select
                ' -- End - Image -------------------------------

                ' -- Comments ----------------------------------
                Select Case Val(arrParamString(27))
                    Case 1        ' Have comments unread
                        strQry &= " And (Select Count(*) from Comment c1 " & _
                            "               Where c1.ContextType = '11' And c1.ContextID = Itm.pRowID " & _
                            "                       /* Comment Not Read by User */ " & _
                            "                   And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
                            "                                Where cl1.CommentHdrID = c1.pRowID " & _
                            "                                       And cl1.recUser = '" & CommonFxn.User.ID & "') " & _
                            "           ) > 0 "
                    Case 2        ' Have comments
                        strQry &= " And (Select Count(pRowID) from Comment c1 " & _
                            " Where c1.ContextType = '11' And c1.ContextID = Itm.pRowID) > 0 "
                    Case Else        'All
                        ' - DO Nothing
                End Select
                ' -- End - Comments ----------------------------

                ' -- Usage -------------------------------------
                Select Case Val(arrParamString(28))
                    Case 1     ' 1 - Not Used
                        strQry &= " And CountSKU.SKUCountSR + CountSKU.SKUCountPO + CountSKU.SKUCountInsp + CountSKU.SKUCountShip = 0 "
                    Case 2     ' 2 - Used in Sample Request
                        strQry &= " And CountSKU.SKUCountSR > 0 "
                    Case 3     ' 3 - Used in Purchase Order
                        strQry &= " And CountSKU.SKUCountPO > 0 "
                    Case 4     ' 4 - Final Inspection Done
                        strQry &= " And CountSKU.SKUCountInsp > 0 "
                    Case 5     ' 5 - Shupped
                        strQry &= " And CountSKU.SKUCountShip > 0 "

                    Case Else       ' ALL
                        ' DO Nothing
                End Select
                ' -- End - Image -------------------------------

                ' -- Color Code --------------------------------
                If Val(arrParamString(29)) > 0 Then
                    strQry &= " And CountSKU.ColorID = " & (Val(arrParamString(29)) - 1) & " "
                End If
                ' -- End - Color Code --------------------------
                '----------------------------------------------------------------------------------
                '------Item Show-------------------
                Select Case Val(arrParamString(30))
                    Case 0
                        strQry &= " And Itm.ItemShow = '0' "
                    Case 1
                        strQry &= " And Itm.ItemShow = '1' "
                    Case 2
                        strQry &= " And Itm.ItemShow = '2' "
                    Case Else
                        ' DO Nothing
                End Select
                '------End Item Show-------------------

                ' -- Selection Criteria ------------------------
                ' Customer
                strValue = " ( Itm.CustomerID ##WHERE## " & _
                        "       OR Itm.pRowID in ( Select ItemID from poitemhdr Inner Join PoHdr on PoHdr.pRowID=PoitemHdr.POID where PoHdr.CustomerID  ##WHERE##  Union Select ItemID from SampleRqstHdr where CustomerID ##WHERE## ) " & _
                        "    ) "
                strQry &= FrontObject.GetMultiSelectionHelpEx(strValue, Trim(arrParamString(81)))

                'DepartMent
                strValue = " ( Itm.pRowID in ( Select ItemID from poitemhdr Inner Join PoHdr on PoHdr.pRowID=PoitemHdr.POID where PoHdr.DeptID  ##WHERE##  Union Select ItemID from SampleRqstHdr where CustDeptID ##WHERE## ) " & _
                        "    ) "
                strQry &= FrontObject.GetMultiSelectionHelpEx(strValue, Trim(arrParamString(82)))

                ' Vendor
                strValue = " ( Itm.VendorID ##WHERE## Or Itm.VendorID2 ##WHERE## " & _
                        "       OR Itm.pRowID in (Select ItemID from poitemhdr Inner Join PoHdr on PoHdr.pRowID=PoitemHdr.POID where PoHdr.VendorID  ##WHERE##  Union Select ItemID from SampleRqstHdr where VendorID ##WHERE## ) " & _
                        "    ) "
                strQry &= FrontObject.GetMultiSelectionHelpEx(strValue, Trim(arrParamString(83)))

                'Category
                strQry &= FrontObject.GetMultiSelectionHelp("Itm.CatgID", Trim(arrParamString(84)))

                'Sub Category
                strQry &= FrontObject.GetMultiSelectionHelp("Itm.SubCatgID", Trim(arrParamString(85)))

                'Product
                strQry &= FrontObject.GetMultiSelectionHelp("Itm.ProdID", Trim(arrParamString(86)))

                ' Collection
                strQry &= FrontObject.GetMultiSelectionHelp("col.CollectionID", Trim(arrParamString(87)), _
                                "Itm.pRowID in (Select ItemID From ItemCollection col inner join ItemMst Itm on Itm.pRowID=col.ItemID where 1=1 ##WHERE## )")

                ' Size Group
                strQry &= FrontObject.GetMultiSelectionHelp("Itm.SizeGroupID", Trim(arrParamString(88)))

                ' Composition
                strQry &= FrontObject.GetMultiSelectionHelp("Itm.ComposID", Trim(arrParamString(88)))

                ' Quota Category
                strQry &= FrontObject.GetMultiSelectionHelp("Itm.QCatgID", Trim(arrParamString(90)))

                ' Season
                strQry &= FrontObject.GetMultiSelectionHelp("Itm.SeasonID", Trim(arrParamString(91)))

                ' Theme
                strQry &= FrontObject.GetMultiSelectionHelp("Itm.ThemeID", Trim(arrParamString(92)))

                ' Brand
                strQry &= FrontObject.GetMultiSelectionHelp("Itm.BrandID", Trim(arrParamString(93)))

                ' Classification
                strQry &= FrontObject.GetMultiSelectionHelp("Itm.ClassificationID", Trim(arrParamString(94)))
                ' -- End - Selection Criteria ------------------
                ' ---------------------------------------------------------------------------
                If (arrParamString(64) > 0) Then

                    strQry &= " Order by Itm.pRowID desc, SubRowID "
                Else
                    strQry &= " Order by Itm.pRowID, SubRowID "
                End If

            Else
                Dim startindex As Integer = 0
                Dim PreviouspageLimit As Integer = (intPage) * intPageSize
                If intPageSize = PreviouspageLimit Then
                    startindex = 0
                Else
                    startindex = intPageSize
                End If
                strQry = " Select * from ( Select ROW_NUMBER() OVER(ORDER BY Itm.pRowID) NUM, Itm.pRowID As pRowID, ISNULL(Itm.ItemNo,'') As ItemNo, Itm.IntroCode, IsNull(Itm.IntroCode2,'') As IntroCode2, " & _
                                   " ISNULL(Itm.ItemDescr,'') As ItemDescr, ISNULL(Itm.ItemBriefDescr,'') as ItemBriefDescr, " & _
                                   " ISNULL(Itm.SeasonID,'') As SeasonID, ISNULL(GenSeason.MainDescr,'') As SeasonDescr, " & _
                                   " ISNULL(Itm.ThemeID,'') As ThemeID, ISNULL(GenTheme.MainDescr,'') As ThemeDescr, " & _
                                   " ISNULL(Itm.BrandID,'') As BrandID, ISNULL(GenBrand.MainDescr,'') As BrandDescr, " & _
                                   " ISNULL(Itm.ClassificationID,'') As ClassificationID, ISNULL(GenClass.MainDescr,'') As ClassificationDescr, " & _
                                   " ISNULL(Itm.VendorID,'') as VendorID, ISNULL(ven.DisplayName,'') as Vendor, " & _
                                   " ISNULL(Itm.CustomerID,'') As CustomerID, ISNULL(Cust.DisplayName,'') as Customer, " & _
                                   " " & _
                                   " ISNULL(GenP.NumVal1, 0)As IsSet, ISNULL(GenP.NumVal3, 0) As IsSize," & _
                                   " ISNULL(GenC.MainDescr,'') As CatgDescr, ISNULL(GenSC.MainDescr,'') As SCatgDescr," & _
                                   " ISNULL(Genp.MainDescr,'') As ProdDescr, ISNULL(GenSize.MainDescr,'') As SizeDescr," & _
                                   " ISNULL(Itm.ImageName,'') As ImageName, ISNULL(Itm.ImageExtn,'') As ImageExtn," & _
                                   " ISNULL(ItmMatMst.pRowID,'') As SubRowID, ISNULL(ItmMatMst.ItemNo,'') As SubItemNo, " & _
                                   " ISNULL(ItmMatMst.ItemDescr,'') As SubItemDescr, ISNULL(ItmMat.Qty,0) As SubQty," & _
                                   " CountSKU.ColorID, " & _
                                   " Itm.recEnable, Itm.recDirty, ISNULL(ft.FileIcon,'') As FileIcon, " & _
                                   " (Select Count(*) from Enclosures e1 Where e1.ContextType = '11' And e1.ContextID = Itm.pRowID) As EnclCount, " & _
                                   " " & _
                                   " Itm.StatusDate, ISNULL(Itm.StatusCancelID, '') as StatusChangeID, " & _
                                   " ISNULL(gdStatusReason.MainDescr, Itm.StatusCancelDescr) as StatusChangeDescr " & _
                                   " " & _
                                   " From ItemMst Itm " & _
                                   " Inner Join CountSKU on CountSKU.pRowID = Itm.pRowID " & _
                                   " Left Join GenMst GenP On GenP.pGenRowID = Itm.ProdID And GenP.GenID = '035'" & _
                                   " Left Join GenMst GenSC On GenSC.pGenRowID = GenP.ChrVal3 And GenSC.GenID = '020'" & _
                                   " Left Join GenMst GenC On GenC.pGenRowID = GenSC.ChrVal1 And GenC.GenID = '015'" & _
                                   " Left outer join GenMst GenSize On GenSize.pGenRowID = Itm.SizeGroupID" & _
                                   " Left outer join GenMst GenSeason On GenSeason.pGenRowID = Itm.SeasonID " & _
                                   " Left outer join GenMst GenTheme On GenTheme.pGenRowID = Itm.ThemeID " & _
                                   " Left outer join GenMst GenBrand On GenBrand.pGenRowID = Itm.BrandID " & _
                                   " Left outer join GenMst GenClass On GenClass.pGenRowID = Itm.ClassificationID " & _
                                   " Left Join AssoHeader ven on ven.pRowID = itm.VendorID " & _
                                   " Left Join AssoHeader Cust On Cust.pRowID = Itm.CustomerID " & _
                                   " Left Join FileTypes ft On ft.FileExtn = Upper(Itm.ImageExtn)" & _
                                   " Left Join ItemSetMatrix ItmMat On ItmMat.ItemMstID = Itm.pRowID" & _
                                   " Left Join ItemMSt ItmMatMst On ItmMatMst.pRowID = ItmMat.ItemID" & _
                                   " Left Join Genmst gdStatusReason on gdStatusReason.pGenRowID = itm.StatusCancelID " & _
                                   " Where 1=1  "

                If strProcRange <> "" Then strQry &= " And " & strProcRange

                ' -- Quick Search -----------------------------------------------------------
                If strSearch <> "" Then
                    strQry &= " And (Itm.ItemDescr like '%" & Replace(strSearch, "'", "''") & "%' "
                    strQry &= " Or Itm.ItemBriefDescr like '%" & Replace(strSearch, "'", "''") & "%' "
                    If cboSearchType.SelectedValue = 0 Then
                        strQry &= " Or Itm.ItemNo like '%" & Replace(strSearch, "'", "''") & "%' "
                        strQry &= " Or Itm.ItemNo like '%" & Replace(FrontObject.PadZeros(strSearch, 2), "'", "''") & "%' "
                        strQry &= " Or Itm.IntroCode like '%" & Replace(strSearch, "'", "''") & "%' "
                        strQry &= " Or Itm.IntroCode2 like '%" & Replace(strSearch, "'", "''") & "%' "
                        strQry &= " Or Itm.HSCode like '%" & Replace(strSearch, "'", "''") & "%' "
                        strQry &= " Or ISNULL(ItmMatMst.ItemNo,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strQry &= " Or ISNULL(ItmMatMst.ItemNo,'') like '%" & Replace(FrontObject.PadZeros(strSearch, 2), "'", "''") & "%' "
                        strQry &= " Or ISNULL(ItmMatMst.IntroCode,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strQry &= " Or ISNULL(ItmMatMst.ItemDescr,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strQry &= " Or ISNULL(GenC.MainDescr,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strQry &= " Or ISNULL(GenSC.MainDescr,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strQry &= " Or ISNULL(GenP.MainDescr,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strQry &= " Or ISNULL(GenSize.MainDescr,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strQry &= " Or ISNULL(GenSeason.MainDescr,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strQry &= " Or ISNULL(GenTheme.MainDescr,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strQry &= " Or ISNULL(GenBrand.MainDescr,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strQry &= " Or ISNULL(GenClass.MainDescr,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strQry &= " Or ISNULL(ven.DisplayName,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strQry &= " Or ISNULL(Cust.DisplayName,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                    End If
                    strQry &= " ) "
                End If
                ' ---------------------------------------------------------------------------

                ' ---- Advance Search -------------------------------------------------------
                ' -- Period ------------------------------------
                Select Case Val(arrParamString(24))
                    Case 1, 2     ' 1 - Date of Creation; 2 - Date of Modification; 0 - All
                        strValue = IIf(Val(arrParamString(24)) = 1, "recAddDt", "recDt")
                        strQry &= " And Itm." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                            " And DateAdd(d, -1, Itm." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                    Case 3, 4     ' 3 - Date Discontinued; 2 - Date Recontinued; 0 - All
                        strQry &= " And Itm.StatusDate >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                            " And DateAdd(d, -1, Itm.StatusDate) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " " & _
                            " And Itm.StatusDate is not null " & _
                            " And " & IIf(Val(arrParamString(24)) = 3, "itm.recEnable = 0", " Itm.recEnable = 1") & ""

                    Case 12         ' 12 - Date Sample Request Recieved
                        strQry &= " And Itm.pRowID in (Select sr.ItemID From SampleRqstHdr sr " & _
                            "                           Where sr.ItemID = Itm.pRowID " & _
                            "                               And ISNULL(sr.RqstDt,sr.RecvdDt) >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                            "                               And DateAdd(d, -1, ISNULL(sr.RqstDt,sr.RecvdDt)) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " " & _
                            "                           ) "
                    Case 22, 42         ' 22 - Date PO Recieved; 42 - Shipped / Target
                        strValue = IIf(Val(arrParamString(24)) = 42, "ISNULL(POItemHdr.ShipDt,ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt))", "ISNULL(POHdr.BuyerPODt,POHdr.ReciptDate)")
                        strQry &= " And Itm.pRowID in (Select POItemDtl.ItemID From POItemDtl " & _
                            "                           Inner join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                            "                           Inner join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                            "                           Where POItemDtl.ItemID = Itm.pRowID " & _
                            "                               And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                            "                               And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " " & _
                            "                           ) "
                    Case Else       ' ALL
                        ' DO Nothing
                End Select
                ' -- End - Period ------------------------------

                ' -- Status ------------------------------------
                Select Case Val(arrParamString(25))

                    Case 1     ' 1 - Approved
                        strQry &= " And Itm.Status = '3' "
                    Case 2     ' 2 - Not Approved
                        strQry &= " And Itm.Status <> '3' "
                    Case 3     ' 3 - Discontinued
                        strQry &= " And Itm.recEnable = 0 And itm.StatusDate is not null "
                    Case 4     ' 2 - Recontinued
                        strQry &= " And Itm.recEnable = 1 And Itm.StatusDate is not null "

                    Case 11, 12, 15     ' Sample Request => 11 - Recieved; 12 - In Progress; 15 - Rejected
                        If Val(arrParamString(25)) = 15 Then            ' 15 - Rejected
                            strValue = " And Convert(int,sr.Status) in (50,65) "
                        ElseIf Val(arrParamString(25)) = 12 Then        ' 12 - In Progress
                            strValue = " And Convert(int,sr.Status) = 20 "
                        Else : strValue = ""                            ' 11 - Recieved
                        End If
                        strQry &= " And Itm.pRowID in (Select sr.ItemID From SampleRqstHdr sr Where sr.ItemID = Itm.pRowID " & strValue & " ) "

                    Case 21, 22, 41     ' PO => 21 - Recieved; 22 - In Progress; 41 - Shipped
                        If Val(arrParamString(25)) = 41 Then            ' 41 - Shipped
                            strValue = " And POItemHdr.ShipDt is not null "
                        ElseIf Val(arrParamString(25)) = 22 Then        ' 22 - In Progress
                            strValue = " And Convert(int,POHdr.Status) in (0,20) And Convert(int,POItemHdr.Status) in (0,20) "
                        Else : strValue = ""                            ' 21 - Recieved
                        End If

                        strQry &= " And Itm.pRowID in (Select POItemDtl.ItemID From POItemDtl " & _
                            "                           Inner join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                            "                           Inner join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                            "                           Where POItemDtl.ItemID = Itm.pRowID " & strValue & " ) "

                    Case Else       ' ALL
                        ' DO Nothing
                End Select
                ' -- End - Status ------------------------------

                ' -- Image -------------------------------------
                Select Case Val(arrParamString(26))

                    Case 1     ' 1 - Loaded
                        strQry &= " And Itm.ImageName <> ''  And Itm.ImageExtn <> '' "

                    Case 2     ' 2 - Not Loaded
                        strQry &= " And Itm.ImageName = ''  And Itm.ImageExtn = '' "

                    Case Else       ' ALL
                        ' DO Nothing
                End Select
                ' -- End - Image -------------------------------

                ' -- Comments ----------------------------------
                Select Case Val(arrParamString(27))
                    Case 1        ' Have comments unread
                        strQry &= " And (Select Count(*) from Comment c1 " & _
                            "               Where c1.ContextType = '11' And c1.ContextID = Itm.pRowID " & _
                            "                       /* Comment Not Read by User */ " & _
                            "                   And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
                            "                                Where cl1.CommentHdrID = c1.pRowID " & _
                            "                                       And cl1.recUser = '" & CommonFxn.User.ID & "') " & _
                            "           ) > 0 "
                    Case 2        ' Have comments
                        strQry &= " And (Select Count(pRowID) from Comment c1 " & _
                            " Where c1.ContextType = '11' And c1.ContextID = Itm.pRowID) > 0 "
                    Case Else        'All
                        ' - DO Nothing
                End Select
                ' -- End - Comments ----------------------------

                ' -- Usage -------------------------------------
                Select Case Val(arrParamString(28))
                    Case 1     ' 1 - Not Used
                        strQry &= " And CountSKU.SKUCountSR + CountSKU.SKUCountPO + CountSKU.SKUCountInsp + CountSKU.SKUCountShip = 0 "
                    Case 2     ' 2 - Used in Sample Request
                        strQry &= " And CountSKU.SKUCountSR > 0 "
                    Case 3     ' 3 - Used in Purchase Order
                        strQry &= " And CountSKU.SKUCountPO > 0 "
                    Case 4     ' 4 - Final Inspection Done
                        strQry &= " And CountSKU.SKUCountInsp > 0 "
                    Case 5     ' 5 - Shupped
                        strQry &= " And CountSKU.SKUCountShip > 0 "

                    Case Else       ' ALL
                        ' DO Nothing
                End Select
                ' -- End - Image -------------------------------

                ' -- Color Code --------------------------------
                If Val(arrParamString(29)) > 0 Then
                    strQry &= " And CountSKU.ColorID = " & (Val(arrParamString(29)) - 1) & " "
                End If
                ' -- End - Color Code --------------------------
                '----------------------------------------------------------------------------------


                ' -- Selection Criteria ------------------------
                ' Customer
                strValue = " ( Itm.CustomerID ##WHERE## " & _
                        "       OR Itm.pRowID in ( Select ItemID from poitemhdr Inner Join PoHdr on PoHdr.pRowID=PoitemHdr.POID where PoHdr.CustomerID  ##WHERE##  Union Select ItemID from SampleRqstHdr where CustomerID ##WHERE## ) " & _
                        "    ) "
                strQry &= FrontObject.GetMultiSelectionHelpEx(strValue, Trim(arrParamString(81)))

                'DepartMent
                strValue = " ( Itm.pRowID in ( Select ItemID from poitemhdr Inner Join PoHdr on PoHdr.pRowID=PoitemHdr.POID where PoHdr.DeptID  ##WHERE##  Union Select ItemID from SampleRqstHdr where CustDeptID ##WHERE## ) " & _
                        "    ) "
                strQry &= FrontObject.GetMultiSelectionHelpEx(strValue, Trim(arrParamString(82)))

                ' Vendor
                strValue = " ( Itm.VendorID ##WHERE## Or Itm.VendorID2 ##WHERE## " & _
                        "       OR Itm.pRowID in (Select ItemID from poitemhdr Inner Join PoHdr on PoHdr.pRowID=PoitemHdr.POID where PoHdr.VendorID  ##WHERE##  Union Select ItemID from SampleRqstHdr where VendorID ##WHERE## ) " & _
                        "    ) "
                strQry &= FrontObject.GetMultiSelectionHelpEx(strValue, Trim(arrParamString(83)))

                'Category
                strQry &= FrontObject.GetMultiSelectionHelp("Itm.CatgID", Trim(arrParamString(84)))

                'Sub Category
                strQry &= FrontObject.GetMultiSelectionHelp("Itm.SubCatgID", Trim(arrParamString(85)))

                'Product
                strQry &= FrontObject.GetMultiSelectionHelp("Itm.ProdID", Trim(arrParamString(86)))

                ' Collection
                strQry &= FrontObject.GetMultiSelectionHelp("col.CollectionID", Trim(arrParamString(87)), _
                                "Itm.pRowID in (Select ItemID From ItemCollection col inner join ItemMst Itm on Itm.pRowID=col.ItemID where 1=1 ##WHERE## )")

                ' Size Group
                strQry &= FrontObject.GetMultiSelectionHelp("Itm.SizeGroupID", Trim(arrParamString(88)))

                ' Composition
                strQry &= FrontObject.GetMultiSelectionHelp("Itm.ComposID", Trim(arrParamString(89)))

                ' Quota Category
                strQry &= FrontObject.GetMultiSelectionHelp("Itm.QCatgID", Trim(arrParamString(90)))

                ' Season
                strQry &= FrontObject.GetMultiSelectionHelp("Itm.SeasonID", Trim(arrParamString(91)))

                ' Theme
                strQry &= FrontObject.GetMultiSelectionHelp("Itm.ThemeID", Trim(arrParamString(92)))

                ' Brand
                strQry &= FrontObject.GetMultiSelectionHelp("Itm.BrandID", Trim(arrParamString(93)))

                ' Classification
                strQry &= FrontObject.GetMultiSelectionHelp("Itm.ClassificationID", Trim(arrParamString(94)))
                strQry &= " ) A WHERE NUM >" & intPageSize + (PreviouspageLimit - intPageSize) & " AND NUM <=" & intPageSize + PreviouspageLimit & ""
                ' -- End - Selection Criteria ------------------
                ' ---------------------------------------------------------------------------
                'strQry &= " Order by Itm.pRowID, SubRowID "

            End If
            Dataset = CommonFxn.GetData(strQry)
            FillDetail = Dataset.Tables(0)


            ' --- To Compute Total Number of Pages ------------------
            'Dim intRemainder As Integer
            'intRemainder = 0
            'intTotalPages = System.Math.DivRem(Dataset.Tables(0).Rows.Count, intPageSize, intRemainder)
            'If intRemainder > 0 Then intTotalPages += 1
            'intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' --------------------------------------------------------
        End Function
#End Region

#Region "Work For Paging"
        Private Sub CalculateTotalPages(ByVal IsAdvanceSearch As Boolean)
            Dim intReminder As Integer
            Dim strqr, strValue, strSearch As String
            strSearch = Trim(txtSearch.Value)
            If strSearch = "" And IsAdvanceSearch Then strSearch = arrParamString(47)
            If Not IsAdvanceSearch Then
                strqr = " Select count(cntItm.pRowID) Total  From ItemMst cntItm Left Join CountSKUinSR sr on sr.ItemID = cntItm.pRowID  " & _
                  " Left Join CountSKUinPO po on po.ItemID = cntItm.pRowID Left Join CountSKUinInsp insp on insp.ItemID = cntItm.pRowID  " & _
                  " Left Join CountSKUinShip ship on ship.ItemID = cntItm.pRowID  " & _
                  " Left Join GenMst GenP On GenP.pGenRowID = cntItm.ProdID And GenP.GenID = '035'" & _
                  " Left Join GenMst GenSC On GenSC.pGenRowID = GenP.ChrVal3 And GenSC.GenID = '020'" & _
                  " Left Join GenMst GenC On GenC.pGenRowID = GenSC.ChrVal1 And GenC.GenID = '015'" & _
                  " Left outer join GenMst GenSize On GenSize.pGenRowID = cntItm.SizeGroupID" & _
                  " Left outer join GenMst GenSeason On GenSeason.pGenRowID = cntItm.SeasonID " & _
                  " Left outer join GenMst GenTheme On GenTheme.pGenRowID = cntItm.ThemeID " & _
                  " Left outer join GenMst GenBrand On GenBrand.pGenRowID = cntItm.BrandID " & _
                  " Left outer join GenMst GenClass On GenClass.pGenRowID = cntItm.ClassificationID " & _
                  " Left Join AssoHeader ven on ven.pRowID = cntItm.VendorID " & _
                  " Left Join AssoHeader Cust On Cust.pRowID = cntItm.CustomerID " & _
                  " Left Join FileTypes ft On ft.FileExtn = Upper(cntItm.ImageExtn)" & _
                  " Left Join ItemSetMatrix ItmMat On ItmMat.ItemMstID = cntItm.pRowID" & _
                  " Left Join ItemMSt ItmMatMst On ItmMatMst.pRowID = ItmMat.ItemID" & _
                  " Left Join Genmst gdStatusReason on gdStatusReason.pGenRowID = cntItm.StatusCancelID " & _
                      "Where 1=1 "
                ' -- Quick Search -----------------------------------------------------------
                If strSearch <> "" Then
                    strqr &= " And (cntItm.ItemDescr like '%" & Replace(strSearch, "'", "''") & "%' "
                    strqr &= " Or cntItm.ItemBriefDescr like '%" & Replace(strSearch, "'", "''") & "%' "
                    If cboSearchType.SelectedValue = 0 Then
                        strqr &= " Or cntItm.ItemNo like '%" & Replace(strSearch, "'", "''") & "%' "
                        strqr &= " Or cntItm.ItemNo like '%" & Replace(FrontObject.PadZeros(strSearch, 2), "'", "''") & "%' "
                        strqr &= " Or cntItm.IntroCode like '%" & Replace(strSearch, "'", "''") & "%' "
                        strqr &= " Or cntItm.IntroCode2 like '%" & Replace(strSearch, "'", "''") & "%' "
                        strqr &= " Or cntItm.HSCode like '%" & Replace(strSearch, "'", "''") & "%' "
                        strqr &= " Or ISNULL(ItmMatMst.ItemNo,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strqr &= " Or ISNULL(ItmMatMst.ItemNo,'') like '%" & Replace(FrontObject.PadZeros(strSearch, 2), "'", "''") & "%' "
                        strqr &= " Or ISNULL(ItmMatMst.IntroCode,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strqr &= " Or ISNULL(ItmMatMst.ItemDescr,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strqr &= " Or ISNULL(GenC.MainDescr,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strqr &= " Or ISNULL(GenSC.MainDescr,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strqr &= " Or ISNULL(GenP.MainDescr,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strqr &= " Or ISNULL(GenSize.MainDescr,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strqr &= " Or ISNULL(GenSeason.MainDescr,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strqr &= " Or ISNULL(GenTheme.MainDescr,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strqr &= " Or ISNULL(GenBrand.MainDescr,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strqr &= " Or ISNULL(GenClass.MainDescr,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strqr &= " Or ISNULL(ven.DisplayName,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strqr &= " Or ISNULL(Cust.DisplayName,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                    End If
                    strqr &= " ) "
                End If
            Else
                strqr = " Select count(cntItm.pRowID) Total  From ItemMst cntItm Left Join CountSKUinSR sr on sr.ItemID = cntItm.pRowID  " & _
                  " Left Join CountSKUinPO po on po.ItemID = cntItm.pRowID Left Join CountSKUinInsp insp on insp.ItemID = cntItm.pRowID  " & _
                  " Left Join CountSKUinShip ship on ship.ItemID = cntItm.pRowID  " & _
                  " Left Join GenMst GenP On GenP.pGenRowID = cntItm.ProdID And GenP.GenID = '035'" & _
                  " Left Join GenMst GenSC On GenSC.pGenRowID = GenP.ChrVal3 And GenSC.GenID = '020'" & _
                  " Left Join GenMst GenC On GenC.pGenRowID = GenSC.ChrVal1 And GenC.GenID = '015'" & _
                  " Left outer join GenMst GenSize On GenSize.pGenRowID = cntItm.SizeGroupID" & _
                  " Left outer join GenMst GenSeason On GenSeason.pGenRowID = cntItm.SeasonID " & _
                  " Left outer join GenMst GenTheme On GenTheme.pGenRowID = cntItm.ThemeID " & _
                  " Left outer join GenMst GenBrand On GenBrand.pGenRowID = cntItm.BrandID " & _
                  " Left outer join GenMst GenClass On GenClass.pGenRowID = cntItm.ClassificationID " & _
                  " Left Join AssoHeader ven on ven.pRowID = cntItm.VendorID " & _
                  " Left Join AssoHeader Cust On Cust.pRowID = cntItm.CustomerID " & _
                  " Left Join FileTypes ft On ft.FileExtn = Upper(cntItm.ImageExtn)" & _
                  " Left Join ItemSetMatrix ItmMat On ItmMat.ItemMstID = cntItm.pRowID" & _
                  " Left Join ItemMSt ItmMatMst On ItmMatMst.pRowID = ItmMat.ItemID" & _
                  " Left Join Genmst gdStatusReason on gdStatusReason.pGenRowID = cntItm.StatusCancelID " & _
                      "Where 1=1 "
                ' -- Quick Search -----------------------------------------------------------
                If strSearch <> "" Then
                    strqr &= " And (cntItm.ItemDescr like '%" & Replace(strSearch, "'", "''") & "%' "
                    strqr &= " Or cntItm.ItemBriefDescr like '%" & Replace(strSearch, "'", "''") & "%' "
                    If cboSearchType.SelectedValue = 0 Then
                        strqr &= " Or cntItm.ItemNo like '%" & Replace(strSearch, "'", "''") & "%' "
                        strqr &= " Or cntItm.ItemNo like '%" & Replace(FrontObject.PadZeros(strSearch, 2), "'", "''") & "%' "
                        strqr &= " Or cntItm.IntroCode like '%" & Replace(strSearch, "'", "''") & "%' "
                        strqr &= " Or cntItm.IntroCode2 like '%" & Replace(strSearch, "'", "''") & "%' "
                        strqr &= " Or cntItm.HSCode like '%" & Replace(strSearch, "'", "''") & "%' "
                        strqr &= " Or ISNULL(ItmMatMst.ItemNo,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strqr &= " Or ISNULL(ItmMatMst.ItemNo,'') like '%" & Replace(FrontObject.PadZeros(strSearch, 2), "'", "''") & "%' "
                        strqr &= " Or ISNULL(ItmMatMst.IntroCode,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strqr &= " Or ISNULL(ItmMatMst.ItemDescr,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strqr &= " Or ISNULL(GenC.MainDescr,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strqr &= " Or ISNULL(GenSC.MainDescr,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strqr &= " Or ISNULL(GenP.MainDescr,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strqr &= " Or ISNULL(GenSize.MainDescr,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strqr &= " Or ISNULL(GenSeason.MainDescr,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strqr &= " Or ISNULL(GenTheme.MainDescr,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strqr &= " Or ISNULL(GenBrand.MainDescr,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strqr &= " Or ISNULL(GenClass.MainDescr,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strqr &= " Or ISNULL(ven.DisplayName,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                        strqr &= " Or ISNULL(Cust.DisplayName,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                    End If
                    strqr &= " ) "
                End If
                ' -- Period ------------------------------------
                Select Case Val(arrParamString(24))
                    Case 1, 2     ' 1 - Date of Creation; 2 - Date of Modification; 0 - All
                        strValue = IIf(Val(arrParamString(24)) = 1, "recAddDt", "recDt")
                        strqr &= " And cntItm." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                            " And DateAdd(d, -1, cntItm." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                    Case 3, 4     ' 3 - Date Discontinued; 2 - Date Recontinued; 0 - All
                        strqr &= " And cntItm.StatusDate >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                            " And DateAdd(d, -1, cntItm.StatusDate) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " " & _
                            " And cntItm.StatusDate is not null " & _
                            " And " & IIf(Val(arrParamString(24)) = 3, "cntItm.recEnable = 0", " cntItm.recEnable = 1") & ""

                    Case 12         ' 12 - Date Sample Request Recieved
                        strqr &= " And cntItm.pRowID in (Select sr.ItemID From SampleRqstHdr sr " & _
                            "                           Where sr.ItemID = cntItm.pRowID " & _
                            "                               And ISNULL(sr.RqstDt,sr.RecvdDt) >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                            "                               And DateAdd(d, -1, ISNULL(sr.RqstDt,sr.RecvdDt)) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " " & _
                            "                           ) "
                    Case 22, 42         ' 22 - Date PO Recieved; 42 - Shipped / Target
                        strValue = IIf(Val(arrParamString(24)) = 42, "ISNULL(POItemHdr.ShipDt,ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt))", "ISNULL(POHdr.BuyerPODt,POHdr.ReciptDate)")
                        strqr &= " And cntItm.pRowID in (Select POItemDtl.ItemID From POItemDtl " & _
                            "                           Inner join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                            "                           Inner join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                            "                           Where POItemDtl.ItemID = cntItm.pRowID " & _
                            "                               And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                            "                               And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " " & _
                            "                           ) "
                    Case Else       ' ALL
                        ' DO Nothing
                End Select
                ' -- End - Period ------------------------------

                ' -- Status ------------------------------------
                Select Case Val(arrParamString(25))

                    Case 1     ' 1 - Approved
                        strqr &= " And cntItm.Status = '3' "
                    Case 2     ' 2 - Not Approved
                        strqr &= " And cntItm.Status <> '3' "
                    Case 3     ' 3 - Discontinued
                        strqr &= " And cntItm.recEnable = 0 And cntItm.StatusDate is not null "
                    Case 4     ' 2 - Recontinued
                        strqr &= " And cntItm.recEnable = 1 And cntItm.StatusDate is not null "

                    Case 11, 12, 15     ' Sample Request => 11 - Recieved; 12 - In Progress; 15 - Rejected
                        If Val(arrParamString(25)) = 15 Then            ' 15 - Rejected
                            strValue = " And Convert(int,sr.Status) in (50,65) "
                        ElseIf Val(arrParamString(25)) = 12 Then        ' 12 - In Progress
                            strValue = " And Convert(int,sr.Status) = 20 "
                        Else : strValue = ""                            ' 11 - Recieved
                        End If
                        strqr &= " And cntItm.pRowID in (Select sr.ItemID From SampleRqstHdr sr Where sr.ItemID = cntItm.pRowID " & strValue & " ) "

                    Case 21, 22, 41     ' PO => 21 - Recieved; 22 - In Progress; 41 - Shipped
                        If Val(arrParamString(25)) = 41 Then            ' 41 - Shipped
                            strValue = " And POItemHdr.ShipDt is not null "
                        ElseIf Val(arrParamString(25)) = 22 Then        ' 22 - In Progress
                            strValue = " And Convert(int,POHdr.Status) in (0,20) And Convert(int,POItemHdr.Status) in (0,20) "
                        Else : strValue = ""                            ' 21 - Recieved
                        End If

                        strqr &= " And cntItm.pRowID in (Select POItemDtl.ItemID From POItemDtl " & _
                            "                           Inner join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                            "                           Inner join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                            "                           Where POItemDtl.ItemID = cntItm.pRowID " & strValue & " ) "

                    Case Else       ' ALL
                        ' DO Nothing
                End Select
                ' -- End - Status ------------------------------

                ' -- Image -------------------------------------
                Select Case Val(arrParamString(26))

                    Case 1     ' 1 - Loaded
                        strqr &= " And cntItm.ImageName <> ''  And cntItm.ImageExtn <> '' "

                    Case 2     ' 2 - Not Loaded
                        strqr &= " And cntItm.ImageName = ''  And cntItm.ImageExtn = '' "

                    Case Else       ' ALL
                        ' DO Nothing
                End Select
                ' -- End - Image -------------------------------

                ' -- Comments ----------------------------------
                Select Case Val(arrParamString(27))
                    Case 1        ' Have comments unread
                        strqr &= " And (Select Count(*) from Comment c1 " & _
                            "               Where c1.ContextType = '11' And c1.ContextID = cntItm.pRowID " & _
                            "                       /* Comment Not Read by User */ " & _
                            "                   And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
                            "                                Where cl1.CommentHdrID = c1.pRowID " & _
                            "                                       And cl1.recUser = '" & CommonFxn.User.ID & "') " & _
                            "           ) > 0 "
                    Case 2        ' Have comments
                        strqr &= " And (Select Count(pRowID) from Comment c1 " & _
                            " Where c1.ContextType = '11' And c1.ContextID = cntItm.pRowID) > 0 "
                    Case Else        'All
                        ' - DO Nothing
                End Select
                ' -- End - Comments ----------------------------

                ' -- Usage -------------------------------------
                Select Case Val(arrParamString(28))
                    Case 1     ' 1 - Not Used
                        strqr &= " And sr.SKUCount + po.SKUCount + insp.SKUCount + ship.SKUCount = 0 "
                    Case 2     ' 2 - Used in Sample Request
                        strqr &= " And sr.SKUCount  > 0 "
                    Case 3     ' 3 - Used in Purchase Order
                        strqr &= " And po.SKUCount > 0 "
                    Case 4     ' 4 - Final Inspection Done
                        strqr &= "and insp.SKUCount> 0 "
                    Case 5     ' 5 - Shupped
                        strqr &= " And ship.SKUCount > 0 "

                    Case Else       ' ALL
                        ' DO Nothing
                End Select
                ' -- End - Image -------------------------------

                ' -- Color Code --------------------------------
                If Val(arrParamString(29)) > 0 Then
                    ' strqr &= " And CountSKU.ColorID = " & (Val(arrParamString(29)) - 1) & " "
                End If
                ' -- Selection Criteria ------------------------
                ' Customer
                strValue = " ( cntItm.CustomerID ##WHERE## " & _
                        "       OR cntItm.pRowID in ( Select ItemID from poitemhdr Inner Join PoHdr on PoHdr.pRowID=PoitemHdr.POID where PoHdr.CustomerID  ##WHERE##  Union Select ItemID from SampleRqstHdr where CustomerID ##WHERE## ) " & _
                        "    ) "
                strqr &= FrontObject.GetMultiSelectionHelpEx(strValue, Trim(arrParamString(81)))

                'DepartMent
                strValue = " ( cntItm.pRowID in ( Select ItemID from poitemhdr Inner Join PoHdr on PoHdr.pRowID=PoitemHdr.POID where PoHdr.DeptID  ##WHERE##  Union Select ItemID from SampleRqstHdr where CustDeptID ##WHERE## ) " & _
                        "    ) "
                strqr &= FrontObject.GetMultiSelectionHelpEx(strValue, Trim(arrParamString(82)))

                ' Vendor
                strValue = " ( cntItm.VendorID2 ##WHERE## " & _
                        "       OR cntItm.pRowID in (Select ItemID from poitemhdr Inner Join PoHdr on PoHdr.pRowID=PoitemHdr.POID where PoHdr.VendorID  ##WHERE##  Union Select ItemID from SampleRqstHdr where VendorID ##WHERE## ) " & _
                        "    ) "
                strqr &= FrontObject.GetMultiSelectionHelpEx(strValue, Trim(arrParamString(83)))

                ' -- End - Color Code --------------------------
                '----------------------------------------------------------------------------------


            End If
            strAdvQry = strqr
            Dataset = CommonFxn.GetData(strqr)
            Me.intTotalPages = System.Math.DivRem(Dataset.Tables(0).Rows(0)("Total"), intPageSize, intReminder)
           
            If intReminder > 0 Then
                Me.intTotalPages += 1
            End If
        End Sub
        Public Function builSqlQry(ByVal Page As Integer) As String
            Dim strqr, strValue As String
            If Not isAdvanceSearch Then
                strqr = " Select TOP " & Page & " cntItm.pRowID Total From ItemMst cntItm Inner Join CountSKU on CountSKU.pRowID = cntItm.pRowID "

            Else
                strqr = " Select TOP " & Page & " cntItm.pRowID Total From ItemMst cntItm Left Join CountSKUinSR sr on sr.ItemID = cntItm.pRowID  " & _
                  " Left Join CountSKUinPO po on po.ItemID = cntItm.pRowID Left Join CountSKUinInsp insp on insp.ItemID = cntItm.pRowID  " & _
                  " Left Join CountSKUinShip ship on ship.ItemID = cntItm.pRowID  Where 1=1 "
                ' -- Period ------------------------------------
                Select Case Val(arrParamString(24))
                    Case 1, 2     ' 1 - Date of Creation; 2 - Date of Modification; 0 - All
                        strValue = IIf(Val(arrParamString(24)) = 1, "recAddDt", "recDt")
                        strqr &= " And cntItm." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                            " And DateAdd(d, -1, cntItm." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                    Case 3, 4     ' 3 - Date Discontinued; 2 - Date Recontinued; 0 - All
                        strqr &= " And cntItm.StatusDate >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                            " And DateAdd(d, -1, cntItm.StatusDate) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " " & _
                            " And cntItm.StatusDate is not null " & _
                            " And " & IIf(Val(arrParamString(24)) = 3, "cntItm.recEnable = 0", " cntItm.recEnable = 1") & ""

                    Case 12         ' 12 - Date Sample Request Recieved
                        strqr &= " And cntItm.pRowID in (Select sr.ItemID From SampleRqstHdr sr " & _
                            "                           Where sr.ItemID = cntItm.pRowID " & _
                            "                               And ISNULL(sr.RqstDt,sr.RecvdDt) >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                            "                               And DateAdd(d, -1, ISNULL(sr.RqstDt,sr.RecvdDt)) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " " & _
                            "                           ) "
                    Case 22, 42         ' 22 - Date PO Recieved; 42 - Shipped / Target
                        strValue = IIf(Val(arrParamString(24)) = 42, "ISNULL(POItemHdr.ShipDt,ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt))", "ISNULL(POHdr.BuyerPODt,POHdr.ReciptDate)")
                        strqr &= " And cntItm.pRowID in (Select POItemDtl.ItemID From POItemDtl " & _
                            "                           Inner join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                            "                           Inner join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                            "                           Where POItemDtl.ItemID = cntItm.pRowID " & _
                            "                               And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                            "                               And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " " & _
                            "                           ) "
                    Case Else       ' ALL
                        ' DO Nothing
                End Select
                ' -- End - Period ------------------------------

                ' -- Status ------------------------------------
                Select Case Val(arrParamString(25))

                    Case 1     ' 1 - Approved
                        strqr &= " And cntItm.Status = '3' "
                    Case 2     ' 2 - Not Approved
                        strqr &= " And cntItm.Status <> '3' "
                    Case 3     ' 3 - Discontinued
                        strqr &= " And cntItm.recEnable = 0 And cntItm.StatusDate is not null "
                    Case 4     ' 2 - Recontinued
                        strqr &= " And cntItm.recEnable = 1 And cntItm.StatusDate is not null "

                    Case 11, 12, 15     ' Sample Request => 11 - Recieved; 12 - In Progress; 15 - Rejected
                        If Val(arrParamString(25)) = 15 Then            ' 15 - Rejected
                            strValue = " And Convert(int,sr.Status) in (50,65) "
                        ElseIf Val(arrParamString(25)) = 12 Then        ' 12 - In Progress
                            strValue = " And Convert(int,sr.Status) = 20 "
                        Else : strValue = ""                            ' 11 - Recieved
                        End If
                        strqr &= " And cntItm.pRowID in (Select sr.ItemID From SampleRqstHdr sr Where sr.ItemID = cntItm.pRowID " & strValue & " ) "

                    Case 21, 22, 41     ' PO => 21 - Recieved; 22 - In Progress; 41 - Shipped
                        If Val(arrParamString(25)) = 41 Then            ' 41 - Shipped
                            strValue = " And POItemHdr.ShipDt is not null "
                        ElseIf Val(arrParamString(25)) = 22 Then        ' 22 - In Progress
                            strValue = " And Convert(int,POHdr.Status) in (0,20) And Convert(int,POItemHdr.Status) in (0,20) "
                        Else : strValue = ""                            ' 21 - Recieved
                        End If

                        strqr &= " And cntItm.pRowID in (Select POItemDtl.ItemID From POItemDtl " & _
                            "                           Inner join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                            "                           Inner join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                            "                           Where POItemDtl.ItemID = cntItm.pRowID " & strValue & " ) "

                    Case Else       ' ALL
                        ' DO Nothing
                End Select
                ' -- End - Status ------------------------------

                ' -- Image -------------------------------------
                Select Case Val(arrParamString(26))

                    Case 1     ' 1 - Loaded
                        strqr &= " And cntItm.ImageName <> ''  And cntItm.ImageExtn <> '' "

                    Case 2     ' 2 - Not Loaded
                        strqr &= " And cntItm.ImageName = ''  And cntItm.ImageExtn = '' "

                    Case Else       ' ALL
                        ' DO Nothing
                End Select
                ' -- End - Image -------------------------------

                ' -- Comments ----------------------------------
                Select Case Val(arrParamString(27))
                    Case 1        ' Have comments unread
                        strqr &= " And (Select Count(*) from Comment c1 " & _
                            "               Where c1.ContextType = '11' And c1.ContextID = cntItm.pRowID " & _
                            "                       /* Comment Not Read by User */ " & _
                            "                   And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
                            "                                Where cl1.CommentHdrID = c1.pRowID " & _
                            "                                       And cl1.recUser = '" & CommonFxn.User.ID & "') " & _
                            "           ) > 0 "
                    Case 2        ' Have comments
                        strqr &= " And (Select Count(pRowID) from Comment c1 " & _
                            " Where c1.ContextType = '11' And c1.ContextID = cntItm.pRowID) > 0 "
                    Case Else        'All
                        ' - DO Nothing
                End Select
                ' -- End - Comments ----------------------------

                ' -- Usage -------------------------------------
                Select Case Val(arrParamString(28))
                    Case 1     ' 1 - Not Used
                        strqr &= " And sr.SKUCount + po.SKUCount + insp.SKUCount + ship.SKUCount = 0 "
                    Case 2     ' 2 - Used in Sample Request
                        strqr &= " And sr.SKUCount  > 0 "
                    Case 3     ' 3 - Used in Purchase Order
                        strqr &= " And po.SKUCount > 0 "
                    Case 4     ' 4 - Final Inspection Done
                        strqr &= "and insp.SKUCount> 0 "
                    Case 5     ' 5 - Shupped
                        strqr &= " And ship.SKUCount > 0 "

                    Case Else       ' ALL
                        ' DO Nothing
                End Select
                ' -- End - Image -------------------------------

                ' -- Color Code --------------------------------
                If Val(arrParamString(29)) > 0 Then
                    ' strqr &= " And CountSKU.ColorID = " & (Val(arrParamString(29)) - 1) & " "
                End If
                strqr &= " Order by cntItm.pRowID "
            End If
            Return strqr
        End Function
        Protected Sub btnPageNext_Click(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnPageNext.Click
        End Sub

        Protected Sub btnPageBack_Click(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnPageBack.Click
        End Sub
#End Region

#Region " Delete, Disable, Enable "
        'Private Sub ButtDisable_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles ButtDisable.ServerClick, ButtEnable.ServerClick
        '    DelEnableDisable(IIf(UCase(Trim(sender.id)) = "BUTTENABLE", 1, 0))
        '    dtMaterial = FillDetail()
        'End Sub
        'Private Sub DelEnableDisable(ByVal intEnable As Int16)
        '    Dim arrCheck(), arrChk(), strErrMsg As String
        '    Dim strQry As String
        '    Dim ds As DataSet
        '    Dim intLoop, intCanDelete As Int16

        '    strQry = "" : strErrMsg = ""
        '    arrCheck = Request.Form.GetValues("chkRemAdd")
        '    If IsNothing(arrCheck) Then Exit Sub

        '    For intLoop = 0 To UBound(arrCheck)
        '        arrChk = Split(arrCheck(intLoop), "|")
        '        If arrChk.Length < 2 Then ReDim Preserve arrChk(1)

        '        intCanDelete = CommonFxn.ExecuteQuery("Begin Tran")
        '        If intCanDelete >= 0 Then
        '            intCanDelete = IIf(POFxn.SaveItemStatus(arrChk(0), intEnable, Trim(Request("hdReason")), arrChk(1)), 0, -1)
        '        End If
        '        If intCanDelete < 0 Then
        '            SetRemoveStatus(0, arrChk(1))
        '            CommonFxn.ExecuteQuery("Rollback Tran")
        '        Else
        '            SetRemoveStatus(1, arrChk(1))
        '            CommonFxn.ExecuteQuery("Commit Tran")
        '        End If
        '    Next
        'End Sub
        'Private Sub ButtRemove_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles ButtRemove.ServerClick
        '    Dim strQry, arrCheck(), arrChk() As String
        '    Dim intLoop, intCanDelete As Int16

        '    arrCheck = Request.Form.GetValues("chkRemAdd")
        '    For intLoop = 0 To UBound(arrCheck)
        '        arrChk = Split(arrCheck(intLoop), "|")
        '        If arrChk.Length < 2 Then ReDim Preserve arrChk(1)

        '        intCanDelete = IIf(CommonFxn.CheckForeignKey("ITMMST", strStyleID, arrChk(0)), -1, 0)

        '        If intCanDelete >= 0 Then intCanDelete = CommonFxn.ExecuteQuery("Begin Tran")
        '        If intCanDelete >= 0 Then intCanDelete = IIf(POFxn.DeleteComment("11", Trim(arrChk(0))), 0, -1)
        '        If intCanDelete >= 0 Then intCanDelete = IIf(POFxn.DeleteEnclosures("11", Trim(arrChk(0))), 0, -1)
        '        If intCanDelete >= 0 Then intCanDelete = IIf(POFxn.DeleteUDPs("11", Trim(arrChk(0))), 0, -1)

        '        If intCanDelete >= 0 Then
        '            strQry = " Delete From ItemSetSizeMatrix Where SetID = '" & Trim(arrChk(0)) & "'"
        '            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        '        End If

        '        If intCanDelete >= 0 Then
        '            strQry = " Delete From ItemSetMatrix Where ItemMstID = '" & Trim(arrChk(0)) & "'"
        '            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        '        End If

        '        If intCanDelete >= 0 Then
        '            strQry = " Delete From ItemMstColor Where ItemID = '" & Trim(arrChk(0)) & "'"
        '            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        '        End If

        '        If intCanDelete >= 0 Then
        '            strQry = " Delete From ItemMstSizePackDetails " _
        '                & " Where ItemSizePackID in (Select h.pRowID FROM ItemMstSizePack h " _
        '                & "                             Where h.pRowID = ItemMstSizePackDetails.ItemSizePackID " _
        '                & "                                 AND h.ItemID = '" & Trim(arrChk(0)) & "'" _
        '                & "                         )"
        '            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        '        End If

        '        If intCanDelete >= 0 Then
        '            strQry = " Delete From ItemMstSizePack Where ItemID = '" & Trim(arrChk(0)) & "'"
        '            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        '        End If

        '        If intCanDelete >= 0 Then
        '            strQry = " Delete From ItemCollection Where ItemID = '" & Trim(arrChk(0)) & "'"
        '            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        '        End If

        '        If intCanDelete >= 0 Then
        '            strQry = " Delete From ItemKeywords Where ItemID = '" & Trim(arrChk(0)) & "'"
        '            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        '        End If

        '        If intCanDelete >= 0 Then
        '            strQry = " Delete From MaterialStockTable Where StyleID = '" & Trim(arrChk(0)) & "'"
        '            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        '        End If

        '        If intCanDelete >= 0 Then
        '            strQry = " Delete From RateList Where ItemID = '" & Trim(arrChk(0)) & "'"
        '            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        '        End If

        '        If intCanDelete >= 0 Then
        '            strQry = " Delete From ItemCostsheet Where ItemID = '" & Trim(arrChk(0)) & "'"
        '            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        '        End If

        '        If intCanDelete >= 0 Then
        '            strQry = "Delete From ItemMst where pRowID = '" & arrChk(0) & "'"
        '            intCanDelete = CommonFxn.ExecuteQuery(strQry, strStyleID, "Deletion", "ItemMst")
        '        End If
        '        If intCanDelete >= 0 Then
        '            SetRemoveStatus(1, arrChk(1))
        '            CommonFxn.ExecuteQuery("Commit Tran")
        '        Else
        '            SetRemoveStatus(0, arrChk(1))
        '            CommonFxn.ExecuteQuery("Rollback Tran")
        '        End If
        '    Next
        '    dtMaterial = FillDetail()
        'End Sub
        Private Sub SetRemoveStatus(ByVal intErrorCode As Int16, ByVal strErrorMsg As String)
            strRemoveStatus = strRemoveStatus & IIf(strRemoveStatus <> "", "|", "") _
                & IIf(intErrorCode, 1, 0) & "`" & strErrorMsg
        End Sub
        Private Sub btnBulkUpdate_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnBulkUpdate.ServerClick
            Dim i, iAction, intJobDone, intCounter As Int16
            Dim strQry, arrCheck(), arrChk(), strFilePath As String
            iAction = 0

            iAction = (Request("hdBulkActionType"))
            If iAction < 1 Then Exit Sub

            arrCheck = Split(Trim(Request("hdBulkActionParameter")), "~")

            For i = 0 To arrCheck.Length - 1
                arrChk = Split(arrCheck(i), "|")
                If Trim(arrChk(0)) = "" Or arrChk.Length < 2 Then Continue For

                intJobDone = CommonFxn.ExecuteQuery("Begin Tran")
                If iAction = 7 Then

                    intJobDone = IIf(CommonFxn.CheckForeignKey("ITMMST", strStyleID, arrChk(0)), -1, 0)

                    If intJobDone >= 0 Then intJobDone = IIf(POFxn.DeleteComment("11", Trim(arrChk(0))), 0, -1)
                    If intJobDone >= 0 Then intJobDone = IIf(POFxn.DeleteEnclosures("11", Trim(arrChk(0))), 0, -1)
                    If intJobDone >= 0 Then intJobDone = IIf(POFxn.DeleteUDPs("11", Trim(arrChk(0))), 0, -1)

                    If intJobDone >= 0 Then
                        strQry = " Delete From ItemSetSizeMatrix Where SetID = '" & Trim(arrChk(0)) & "'"
                        intJobDone = CommonFxn.ExecuteQuery(strQry)
                    End If

                    If intJobDone >= 0 Then
                        strQry = " Delete From ItemSetMatrix Where ItemMstID = '" & Trim(arrChk(0)) & "'"
                        intJobDone = CommonFxn.ExecuteQuery(strQry)
                    End If

                    If intJobDone >= 0 Then
                        strQry = " Delete From ItemMstColor Where ItemID = '" & Trim(arrChk(0)) & "'"
                        intJobDone = CommonFxn.ExecuteQuery(strQry)
                    End If

                    If intJobDone >= 0 Then
                        strQry = " Delete From ItemMstSizePackDetails " _
                            & " Where ItemSizePackID in (Select h.pRowID FROM ItemMstSizePack h " _
                            & "                             Where h.pRowID = ItemMstSizePackDetails.ItemSizePackID " _
                            & "                                 AND h.ItemID = '" & Trim(arrChk(0)) & "'" _
                            & "                         )"
                        intJobDone = CommonFxn.ExecuteQuery(strQry)
                    End If

                    If intJobDone >= 0 Then
                        strQry = " Delete From ItemMstSizePack Where ItemID = '" & Trim(arrChk(0)) & "'"
                        intJobDone = CommonFxn.ExecuteQuery(strQry)
                    End If

                    If intJobDone >= 0 Then
                        strQry = " Delete From ItemCollection Where ItemID = '" & Trim(arrChk(0)) & "'"
                        intJobDone = CommonFxn.ExecuteQuery(strQry)
                    End If

                    If intJobDone >= 0 Then
                        strQry = " Delete From ItemKeywords Where ItemID = '" & Trim(arrChk(0)) & "'"
                        intJobDone = CommonFxn.ExecuteQuery(strQry)
                    End If

                    If intJobDone >= 0 Then
                        strQry = " Delete From MaterialStockTable Where StyleID = '" & Trim(arrChk(0)) & "'"
                        intJobDone = CommonFxn.ExecuteQuery(strQry)
                    End If

                    If intJobDone >= 0 Then
                        strQry = " Delete From RateList Where ItemID = '" & Trim(arrChk(0)) & "'"
                        intJobDone = CommonFxn.ExecuteQuery(strQry)
                    End If

                    If intJobDone >= 0 Then
                        strQry = " Delete From ItemCostsheet Where ItemID = '" & Trim(arrChk(0)) & "'"
                        intJobDone = CommonFxn.ExecuteQuery(strQry)
                    End If

                    If intJobDone >= 0 Then
                        strQry = "Delete From ItemMst where pRowID = '" & arrChk(0) & "'"
                        intJobDone = CommonFxn.ExecuteQuery(strQry, strStyleID, "Deletion", "ItemMst")
                    End If

                ElseIf iAction = 1 Or iAction = 2 Then
                    If intJobDone >= 0 Then
                        intJobDone = IIf(POFxn.SaveItemStatus(arrChk(0), (iAction - 1), Trim(Request("hdReason")), arrChk(1)), 0, -1)
                    End If
                End If

                If intJobDone >= 0 Then
                    CommonFxn.ExecuteQuery("Commit Tran")
                    SetRemoveStatus(1, arrChk(1))
                Else
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    SetRemoveStatus(0, arrChk(1))
                End If

            Next
            dtMaterial = FillDetail()
        End Sub
#End Region

#Region " Update Product and Code regeneration "
        Protected Sub btnBulkUpdateChangeNow_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnBulkUpdateChangeNow.ServerClick
            Dim strQry, arrCheck(), arrChk(), strItemIDs, strBulkUpdateQualifier, strBulkUpdateID, strFieldName As String
            Dim intLoop As Int16

            strBulkUpdateQualifier = Trim(Request("hdBulkUpdateQualifier"))
            If Trim(strBulkUpdateQualifier) = "" Then Exit Sub

            strBulkUpdateID = Trim(Request("hdBulkUpdateID"))
            If Trim(strBulkUpdateID) = "" Then Exit Sub
            arrCheck = Split(Trim(Request("hdBulkActionParameter")), "~")
            ''arrCheck = Request.Form.GetValues("chkRemAdd")
            If IsNothing(arrCheck) Then Exit Sub

            strItemIDs = "" : strFieldName = ""
            For intLoop = 0 To arrCheck.Length - 1
                arrChk = Split(arrCheck(intLoop), "|")
                If Trim(arrChk(0)) <> "" Then
                    strItemIDs &= IIf(Trim(strItemIDs) = "", "", ",") & "'" + arrChk(0) + "'"
                End If
            Next

            If Trim(strBulkUpdateQualifier).ToUpper().StartsWith("COLLECTION") Then
                strQry = " Insert INTO ItemCollection(LocID,ItemID,CollectionID) " & _
                     " Select '" & CommonFxn.ApplicationValues.Item("Location") & "', pRowID, '" & strBulkUpdateID & "' " & _
                     " from ItemMst where pRowID in (" & strItemIDs & ")  and pRowID not in " & _
                     " (Select ItemID From ItemCollection where  ItemID in (" & strItemIDs & ") " & _
                     " and CollectionID = '" & strBulkUpdateID & "') "
            Else
                strQry = "Update ItemMst set " & strBulkUpdateQualifier & " = '" & strBulkUpdateID & "' " & _
                        " where pRowID in (" & strItemIDs & ") "
            End If
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                SetRemoveStatus(0, hdBulkUpdateDescr.Value)
            Else
                SetRemoveStatus(1, hdBulkUpdateDescr.Value)
            End If

            dtMaterial = FillDetail()
        End Sub
        'Protected Sub btnChangeProductNow_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnChangeProductNow.ServerClick
        '    Dim strQry, arrCheck(), arrChk(), strProductID As String
        '    Dim intLoop As Int16

        '    strProductID = Trim(Request("hdProdID"))
        '    If Trim(strProductID) = "" Then Exit Sub

        '    arrCheck = Request.Form.GetValues("chkRemAdd")
        '    If IsNothing(arrCheck) Then Exit Sub

        '    For intLoop = 0 To UBound(arrCheck)
        '        arrChk = Split(arrCheck(intLoop), "|")
        '        If arrChk.Length < 2 Then ReDim Preserve arrChk(1)

        '        strQry = "Update ItemMst set ProdID = '" & strProductID & "' " & _
        '                " where pRowID = '" & arrChk(0) & "' "
        '        If CommonFxn.ExecuteQuery(strQry) < 0 Then
        '            SetRemoveStatus(0, arrChk(1))
        '        Else
        '            SetRemoveStatus(1, arrChk(1))
        '        End If
        '    Next
        '    dtMaterial = FillDetail()
        'End Sub
        'Protected Sub btnChangeCollectionNow_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnChangeCollectionNow.ServerClick
        '    Dim strQry, arrCheck(), arrChk(), strItemIDs, strCollectionID As String
        '    Dim intLoop As Int16

        '    strCollectionID = Trim(Request("hdCollectionID"))
        '    If Trim(strCollectionID) = "" Then Exit Sub


        '    arrCheck = Request.Form.GetValues("chkRemAdd")
        '    If IsNothing(arrCheck) Then Exit Sub

        '    strItemIDs = ""
        '    For intLoop = 0 To UBound(arrCheck)
        '        arrChk = Split(arrCheck(intLoop), "|")
        '        strItemIDs &= "'" + arrChk(0) + "'"
        '        strItemIDs &= IIf((intLoop <> UBound(arrCheck)), ",", "")
        '    Next

        '    strQry = " Insert INTO ItemCollection(LocID,ItemID,CollectionID) " & _
        '         " Select '" & CommonFxn.ApplicationValues.Item("Location") & "', pRowID, '" & strCollectionID & "' " & _
        '         " from ItemMst where pRowID in (" & strItemIDs & ")  and pRowID not in " & _
        '         " (Select ItemID From ItemCollection where  ItemID in (" & strItemIDs & ") " & _
        '         " and CollectionID = '" & strCollectionID & "') "

        '    If CommonFxn.ExecuteQuery(strQry) < 0 Then
        '        SetRemoveStatus(0, hdCollectionDescr.Value)
        '    Else
        '        SetRemoveStatus(1, hdCollectionDescr.Value)
        '    End If

        '    dtMaterial = FillDetail()
        'End Sub

        Protected Sub btnRegerateSKUNoNow_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnRegerateSKUNoNow.ServerClick
            Dim intLoop, intSrNo As Integer
            Dim strQry, strProdPref As String
            Dim dtItem As DataTable

            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database")
                Exit Sub
            End If
            ' ---- Load Item Data ---------------------------------------------------
            strQry = " Select itm.pRowID, Substring(Upper(gdProd.Abbrv+'__'),1,2) As ProdPref " & _
                " From ItemMst Itm " & _
                " Inner Join GenMst gdProd On gdProd.GenID = '035' And gdProd.pGenRowID = itm.ProdID " & _
                " Where 1=1 " & _
                " Order by ProdPref, pRowID"
            Dataset = CommonFxn.GetData(strQry)
            dtItem = Dataset.Tables(0)
            ' -----------------------------------------------------------------------

            ' ---- Generate SKU No. -------------------------------------------------
            intLoop = 0
            While intLoop < dtItem.Rows.Count
                strProdPref = Trim(dtItem.Rows(intLoop).Item("ProdPref"))
                intSrNo = 1

                Do While intLoop < dtItem.Rows.Count
                    If Trim(dtItem.Rows(intLoop).Item("ProdPref")) <> strProdPref Then Exit Do

                    strQry = " Update ItemMst set ItemNo = '" & strProdPref & Right("0000000000" & intSrNo, 8) & "' " & _
                        " Where pRowID = '" & Trim(dtItem.Rows(intLoop).Item("pRowID")) & "' "
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        CommonFxn.ExecuteQuery("Rollback Tran")
                        ErrorCode2Msg("Error generateing SKU No")
                        Exit Sub
                    End If

                    intSrNo += 1 : intLoop += 1
                Loop

            End While
            ' -----------------------------------------------------------------------
            CommonFxn.ExecuteQuery("Commit Tran")

            dtMaterial = FillDetail()
        End Sub
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.ItemMasterNAV,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOver_JS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('ItemMasterNAV', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            ' ---- Save Values -----------------------------------------------------
            sbScript.Append("function BulkAction(iAction, sAction, sObj) {" & vbNewLine)
            sbScript.Append("   var oObj, iLen, str = '';" & vbNewLine)
            sbScript.Append("   iLen = getInteger(GetValueByID('hdCheckBoxCount'));" & vbNewLine)

            sbScript.Append("   " & vbNewLine)
            sbScript.Append("   for( i = 0; i < iLen; i++) {" & vbNewLine)
            sbScript.Append("       oObj = GetObjectByID('chkSelect_' + i);" & vbNewLine)
            sbScript.Append("       if(oObj == null || !oObj.checked) continue;" & vbNewLine)
            sbScript.Append("       " & vbNewLine)
            sbScript.Append("       str += (IsBlank(str) ? '' : '~') + oObj.value;" & vbNewLine)
            sbScript.Append("   } // for " & vbNewLine)
            sbScript.Append("   " & vbNewLine)

            sbScript.Append("   if(IsBlank(str)) { " & vbNewLine)
            sbScript.Append("       alert('Please select at least ONE Item'); return; }" & vbNewLine)
            sbScript.Append("   if(IsBlank(sAction)) { }" & vbNewLine)
            sbScript.Append("    else { " & vbNewLine)
            sbScript.Append("   if(!confirm('Are you sure to ' + sAction + ' the selected Record?')) return false;" & vbNewLine)
            sbScript.Append("         } " & vbNewLine)
            sbScript.Append("   SetValueByID('hdBulkActionType', '', iAction);" & vbNewLine)
            sbScript.Append("   SetValueByID('hdBulkActionParameter', '', str);" & vbNewLine)
            sbScript.Append("   SetAttributeByID(sObj, '', 'click', '');" & vbNewLine)
            sbScript.Append("   return true;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---------Regerate SKU No.---------------------------------------------
            sbScript.Append("function RegerateSKUNo() {" & vbNewLine)
            sbScript.Append("if(!confirm('This shall regenerate the SKU No. for all the items.\n\nPlease confirm?')) return;" & vbNewLine)
            sbScript.Append("SetAttributeByID('btnRegerateSKUNoNow', '', 'click', '');" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---------------BulkUpdate---------------------------------------------
            sbScript.Append("function BulkUpdateSaveNow()  {" & vbNewLine)
            sbScript.Append("if(IsBlank( GetValueByID('hdBulkUpdateID',''))) return;" & vbNewLine)
            sbScript.Append("SetAttributeByID('btnBulkUpdateChangeNow', '', 'click', '');" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            ' ------------Check Item Selection--------------------------------------
            sbScript.Append("function CheckItemSelection(jConfirmMessage,jStatus,sButton)  {" & vbNewLine)
            sbScript.Append(" var i, chkCount=0;" & vbNewLine)
            sbScript.Append("  if (!BulkAction('', '', '')) return;" & vbNewLine)
            sbScript.Append("  if(jStatus == 343 || jStatus == 340)  { " & vbNewLine)
            sbScript.Append("   jsC1Window_Show(jRootPath + '/Helps/CancellationReason.aspx?GenId=' + jStatus + '&OptionID=" & strOptionID & "&ReturnField=hdReason&PostActionButton=' + sButton + '', jConfirmMessage, 1, false, false, 360, 250);" & vbNewLine)
            sbScript.Append("   return;" & vbNewLine)
            sbScript.Append("  }" & vbNewLine)
            sbScript.Append(" return ConfirmMessage(jConfirmMessage);" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)

            ' ----------------------------------------------------------------------

            ' ---------------Call Entry--------------------------------------------
            sbScript.Append("function jsCallEntryForm()  {" & vbNewLine)
            sbScript.Append(" var jProdID = GetValueByID('hdProdID','')  " & vbNewLine)

            sbScript.Append("   SetValueByID('hdProdID', '', '');" & vbNewLine)
            sbScript.Append("   SetValueByID('hdProdDescr', '', '');" & vbNewLine)
            sbScript.Append("   if (jProdID != '')" & vbNewLine)
            sbScript.Append("       jsCallMasterForm('ITEM_PROD_HELP', '', jProdID, 1," & strOptionID & ");" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---------------Bulk Update Prompt For Help----- For Uplad enclosure------23/12/2014-----------------

            sbScript.Append("function BulkUpdatePromptForHelp(sHelpID, sCaption, sQualifierID) {" & vbNewLine)
            sbScript.Append("   if (!BulkAction('', '', '')) return;" & vbNewLine)
            sbScript.Append("   SetValueByID('hdBulkUpdateQualifier', '', sQualifierID)" & vbNewLine)
            sbScript.Append("   jsOpenHelp(sHelpID, 'hdBulkUpdateDescr', 'hdBulkUpdateID')" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------
            'Added By Vinay Kumar Rai ---------------------------------------------
            '=======================================================================

            sbScript.Append("function UplaodEnclo() {" & vbNewLine)
            sbScript.Append("   var oObj, iLen,arr, str = '',strItemID='';" & vbNewLine)
            sbScript.Append("   iLen = getInteger(GetValueByID('hdCheckBoxCount'));" & vbNewLine)
            sbScript.Append("   " & vbNewLine)
            sbScript.Append("   for( i = 0; i < iLen; i++) {" & vbNewLine)
            sbScript.Append("       oObj = GetObjectByID('chkSelect_' + i);" & vbNewLine)
            sbScript.Append("       if(oObj == null || !oObj.checked) continue;" & vbNewLine)
            sbScript.Append("       " & vbNewLine)
            sbScript.Append("       str += (IsBlank(str) ? '' : '~') + oObj.value;" & vbNewLine)
            sbScript.Append("       arr=  oObj.value.split('|');" & vbNewLine)
            sbScript.Append("       strItemID += '~' + arr[0];" & vbNewLine)
            sbScript.Append("   } // for " & vbNewLine)
            sbScript.Append("   " & vbNewLine)

            sbScript.Append("   if(IsBlank(str)) { " & vbNewLine)
            sbScript.Append("       alert('Please select at least ONE Item'); return; }" & vbNewLine)
            sbScript.Append(" window.open( 'ItemEnclEntry.aspx?OptionID=" & Trim(strOptionID) & "&ContextID='+ strItemID +'&ContextType=11&EnclType=&Mode=1&pRowID=&IsMandatory=&NumVal=0', 'Enclouser_Details', 'toolbars=no, scrollbars=no, status, width=450, height=150')" & vbNewLine)
            'sbScript.Append(" alert(strItemID)" & vbNewLine)
            sbScript.Append("   return true;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            '========================================================================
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
