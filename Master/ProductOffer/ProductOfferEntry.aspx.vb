
Namespace BuyerEaseBH
    Partial Class ProductOfferEntry
        Inherits System.Web.UI.Page

        Public DataSet, Dstemp As DataSet
        Public dtItem As DataTable
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public dtHdr, dtDtl, dtSize, dtItemDtl, dtTnAMst, dtPOTnA, dtEnclosure, dtItemHdr, dtItemDt, dtModLog As DataTable
        Public dr(), drSz(), drSzVal(), Ndr As DataRow
        Public drTemp() As DataRow
        Public dttable As New HtmlTable
        Public strOptionID, strpRowID, strRemoveStatus, strCommunityID, strShipTermDays As String
        Public strCommDescr, strPOTypeID, strPOTypeDescr, strPOEncl, strAuditLog, strTnAMsg, strSRID, strsql As String
        Public intDtFormat, intMode, intButton, intCloseMe As Integer
        Public blnCanGenerate, blnRefresh, blnItemDirty, blnPadding, blnColorChange As Boolean
        Public blnShowCustomer, blnShowVendor As Boolean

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

        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here
            Ajax.Utility.RegisterTypeForAjax(GetType(ProductOfferEntry))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            strOptionID = Trim(Request("OptionID"))
            strpRowID = Trim(Request("pRowID"))
            strCommunityID = Trim(Request("CommunityID"))
            '            strPOTypeID = Trim(Request("POType"))
            strShipTermDays = Trim(Request("hdShipTermDays"))

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("DateFormat")) = 2, 2, 1)

            If Not LoadDataTables() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            ErrorCode2Msg()

            If intMode = 1 Then
                btnSubmit.Visible = True
                btnArchive.Visible = False
                btnPublished.Visible = False
                btnReady.Visible = False
            End If
            btnArchive.Visible = False
            btnPublished.Visible = False
            btnReady.Visible = False
            btnRework.Visible = False
            btnSubmit.Visible = True

            btnSubmit.Attributes.Add("onclick", "return callSubmit()")
            btnRemove.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to DELETE the selected item(s) ') ")
            'btnSubmit.Visible = intMode = 1
            'btnRework.Visible = intMode = 2
            Me.Title = "Catalog Entry"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#Region " Load Data "
        Private Function LoadDataTables() As Boolean
            Dim strQry As String
            Dim drStyle As DataRow

            ' -- Load Style Header -------------------------------------------
            strQry = "Select CtlHdr.PRowID, CtlHdr.LocID, CtlHdr.CatgName, CtlHdr.CatgStartDt, CtlHdr.CatgEndDt, " & _
               " ISNULL(CtlHdr.Status, '') as Status, ISNULL(CtlHdr.MarkUp, 0) as MarkUp, IsNull(CtlHdr.Currency, '') As Currency, " & _
               " CtlHdr.ShowVendor, CtlHdr.ShowCurrency, ISNULL(CtlHdr.CatRemarks,'') as CatRemarks, " & _
               " ISNULL(ah.Name,'') as VendorName, ISNULL(CtlHdr.SourceID,'') as SourceID, " & _
               " ISNULL(CtlHdr.SourceType,0) As SourceType, " & _
               " DateAdd(ss," & CommonFxn.User.TimeDiff & ",CtlHdr.recAddDt) recAddDt, " & _
               " DateAdd(ss," & CommonFxn.User.TimeDiff & ",CtlHdr.recDt) recDt, " & _
               " ISNULL(um.UserName, '') as recUserName, ISNULL(Addum.UserName,'') as recAddUserName " & _
               " From Productoffer CtlHdr " & _
               " Left Join UserMaster um On um.pUserID = CtlHdr.recUser " & _
               " Left Join UserMaster Addum On Addum.pUserID = CtlHdr.recAddUser " & _
               " Left outer join AssoHeader ah On ah.pRowID = CtlHdr.SourceID " & _
               " Where CtlHdr.pRowID = '" & strpRowID & "'"

            DataSet = CommonFxn.GetData(strQry)
            dtHdr = DataSet.Tables(0)

            If dtHdr.Rows.Count > 0 Then
                intMode = 2
                ' Audit Trail
                strAuditLog = "Created on " & Format(dtHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
                If dtHdr.Rows(0).Item("recAddDt") < dtHdr.Rows(0).Item("recDt") Then
                    strAuditLog &= ", last modified on " & Format(dtHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                End If
                strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recUserName"))
            Else
                '' -- Get Catg & SubCatg --------------------------------
                'strQry = "Select ISNULL(gdC.pGenRowID,'') As CategoryID, ISNULL(gdC.MainDescr,'') As CategoryDescr, " & _
                '    " ISNULL(gdS.pGenRowID,'') As SubCategoryID, ISNULL(gdS.MainDescr,'') As SubCategoryDescr, " & _
                '    " gdP.pGenRowID As ProductID, gdP.MainDescr As ProductDescr, gdP.NumVal1 As SetNo, ISNULL(gdP.Abbrv,'__') As ProdAbbrv, " & _
                '    " gdP.NumVal2 As IsColor, gdP.NumVal3 As IsSize, ISNULL(gdP.chrVal1,'') As UnitID " & _
                '    " From GenMst gdP " & _
                '    " Left Join GenMst gdS on gdS.GenID ='020' and gdS.pGenRowID = gdP.chrVal3 " & _
                '    " Left Join GenMst gdC on gdC.GenID ='015' and gdC.pGenRowID = gdS.chrVal1 " & _
                '    " Where gdP.GenID ='035' And gdP.pGenRowID = '" & strProdID & "' "
                'ds = CommonFxn.GetData(strQry)
                'If ds.Tables(0).Rows.Count < 1 Then Return False
                '' ------------------------------------------------------
                intMode = 1
                strpRowID = ""
                drStyle = dtHdr.NewRow()
                drStyle("pRowID") = ""
                drStyle("CatgName") = ""
                drStyle("CatgStartDt") = Now.Date
                drStyle("CatgEndDt") = Now.Date
                drStyle("Status") = "0"
                drStyle("MarkUp") = 0
                drStyle("Currency") = ""
                drStyle("ShowVendor") = 0
                drStyle("ShowCurrency") = 0
                drStyle("SourceID") = ""
                drStyle("CatRemarks") = ""
                drStyle("VendorName") = ""
                drStyle("SourceType") = 0
                drStyle("SourceID") = ""
                drStyle("recDt") = Now.Date
                drStyle("recAddDt") = Now.Date
                drStyle("recUserName") = CommonFxn.User.Name
                dtHdr.Rows.Add(drStyle)
            End If

            '' ===================================Commented===============================================================
            ' ===========================================================================================================
            'IsColor = Val(dtHdr.Rows(0).Item("IsColor"))
            'If strProdID = "" Then strProdID = dtHdr.Rows(0).Item("ProdID")

            'If Not Page.IsPostBack Then
            '    FrontObject.FillGenDef(cboUnit, "050", "", "")
            '    FrontObject.FindDropDown(cboUnit, dtHdr.Rows(0).Item("UnitID"))
            'End If
            ' ===========================================================================================================

            'Dim strFileName, strFilePath As String
            'strFileName = Trim(dtHdr.Rows(0).Item("ImageName"))
            'strFilePath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) _
            ' & "Images\" & strFileName
            'If Trim(strFileName) <> "" And UCase(Dir(strFilePath)) = UCase(strFileName) Then
            '    strImageFileName = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) _
            '     & "Images/" & strFileName
            'End If



            ' ===== If Set, Load Sub Item Details =======================================================================
            'LoadItemMatrix()
            ' ===========================================================================================================

            '' == Check User Rights ======================================================================================
            'blnCanApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020")
            'blnEditItem = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")

            'blnEditRateList = False : blnEditStockLevel = False : blnEditCostsheet = False
            'blnViewRateList = False : blnViewStockLevel = False : blnViewCostsheet = False

            'If intMode = 1 Then
            '    If Not CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "001") Then Return False
            '    blnEditItem = True
            'Else
            '    intMode = IIf(blnEditItem And dtHdr.Rows(0).Item("Status") <> 3, 2, 0)
            '    If dtHdr.Rows(0).Item("Status") <> 3 Then
            '        blnEditRateList = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "013")
            '        blnEditStockLevel = True     'CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "014")
            '        blnEditCostsheet = True     ' CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "015")
            '    End If

            '    blnViewRateList = blnEditRateList Or CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "017")
            '    blnViewStockLevel = blnEditStockLevel Or CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "018")
            '    blnViewCostsheet = blnEditCostsheet Or CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "019")
            'End If

            'btnUpdate.Visible = intMode > 0 Or blnEditRateList Or blnEditStockLevel Or blnEditCostsheet
            'btnCopy.Visible = intMode > 0 And Trim(strpRowID) <> ""
            'btnApprove.Visible = dtHdr.Rows(0).Item("Status") <> 3 And blnCanApprove
            'btnRemImage.Visible = intMode > 0 And Trim(strpRowID) <> "" And Trim(strImageFileName) <> ""
            'cboUnit.Enabled = intMode > 0 And cboUnit.Items.Count > 1

            '' =======================================Commented End=======================================================
            If Not IsPostBack Then
                FrontObject.FillGenDef(cboCurrency, "180", "MainDescr + Case Abbrv When '' Then '' Else ' ('+ Abbrv +')' End", "", "[Not Selected]")
                FrontObject.FindDropDown(cboCurrency, dtHdr.Rows(0).Item("Currency"))
                FrontObject.FillDropDown(cboIntro, "Self~0|Customer~1|Vendor~2")
                FrontObject.FindDropDown(cboIntro, dtHdr.Rows(0).Item("SourceType"))
            End If

            btnRework.Visible = IIf(dtHdr.Rows(0).Item("Status") = "0", False, True)
            btnSubmit.Visible = intMode = 1 And IIf(dtHdr.Rows(0).Item("Status") = "0", True, False)
            btnReady.Visible = IIf(dtHdr.Rows(0).Item("Status") = "0", True, False)
            '' ===========================================================================================================

            LoadItemDataTables()
            Return True
        End Function

        Private Function LoadItemDataTables() As Boolean
            Dim strQry As String

            '======== Load Query ==========================================================================
            ''-------- Load Header ---------------------------------------------
            'strQry = "Select CtlHdr.PRowID,CtlHdr.CatgName,CtlHdr.CatgStartDt,CtlHdr.CatgEndDt," & _
            '" ISNULL(CtlHdr.SourceID,'') as SourceID ,ISNULL(CtlHdr.Status,'') as Status, " & _
            '" ISNULL(CtlHdr.CatRemarks,'') as CatRemarks, " & _
            '" DateAdd(ss," & CommonFxn.User.TimeDiff & ",CtlHdr.recAddDt) recAddDt, " & _
            '" DateAdd(ss," & CommonFxn.User.TimeDiff & ",CtlHdr.recDt) recDt, " & _
            '" ISNULL(um.UserName,'') As recUserName, ISNULL(Addum.UserName,'') As recAddUserName " & _
            '" From Productoffer CtlHdr " & _
            '" Left Join UserMaster um On um.pUserID = CtlHdr.recUser " & _
            '" Left Join UserMaster Addum On Addum.pUserID = CtlHdr.recAddUser " & _
            '" Where CtlHdr.pRowID = '" & strpRowID & "'"

            'If CommonFxn.User.ContactType = 1 Then          ' Customer
            '    strQry &= " And CtlHdr.CustomerID = '" & CommonFxn.User.ContactID & "' "
            '    If Trim(CommonFxn.User.AssoContactID) <> "" Then strQry &= " And CtlHdr.BuyerID = '" & Trim(CommonFxn.User.AssoContactID) & "' "
            'ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
            '    strQry &= " And CtlHdr.SourceID = '" & CommonFxn.User.ContactID & "' "
            '    If Trim(CommonFxn.User.AssoContactID) <> "" Then strQry &= " And CtlHdr.MerchID = '" & Trim(CommonFxn.User.AssoContactID) & "' "
            'End If

            'DataSet = CommonFxn.GetData(strQry)
            'dtHdr = DataSet.Tables(0)
            'If dtHdr.Rows.Count < 1 Then Return True
            ''If Val(dtHdr.Rows(0).Item("TeamMode")) < 0 Then Return False
            ''==============================================================================================

            '----- Audit Log --------------------------------------------------
            'strAuditLog = "Created on " & Format(dtHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
            'strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recAddUserName"))
            'If dtHdr.Rows(0).Item("recAddDt") < dtHdr.Rows(0).Item("recDt") Then
            '    strAuditLog &= ", last modified on " & Format(dtHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
            '    strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recUserName"))
            'End If

            ''----- Check Mode -------------------------------------------------
            CheckMode()
            '------------------------------------------------------------------
            strQry = " Select Dtl.pRowID, Dtl.Active, Dtl.CatalogID, IsNulL(Dtl.ItemID,'') As ItemID, IsNulL(Dtl.ItemID2,'') As ItemID2, " & _
                     " ISNULL(IM.ItemDescr, '') AS ItemDescr, ISNULL(IM2.ItemDescr,'') AS ItemDescr2, ISNULL(IM.IntroCode,'') AS RefNo, " & _
                     " ISNULL(IM.ItemNo,'') AS ItemCode, ISNULL(IM2.ItemNo,'') AS ItemCode2, " & _
                     " ISNULL(IM.ProdID,'') AS ProductID, ISNULL(GenProd.MainDescr,'') As ProductName,  " & _
                     " ISNULL(GenProd2.MainDescr,'') As ProductName2," & _
                     " ISNULL(GenProd.NumVal4,0) AS IsExpiry, ISNULL(Dtl.ItemRate,0) As ItemRate, " & _
                     " ISNULL(Dtl.CatalogItemRate,0) As CatalogItemRate, Dtl.LocID, " & _
                     " Dtl.recDirty, Dtl.recEnable, Dtl.recUser, Dtl.recDt, Dtl.EdiDt, Dtl.recAddUser, Dtl.recAdddt, " & _
                     " ISNULL(IM.ImageName, '') As ItemImageName, '' AS ItemSet, 0 As RemoveItem " & _
                     " From CatalogDtl Dtl " & _
                     " Left Join ItemMst As IM On Im.pRowID = Dtl.ItemID " & _
                     " Left Join CatalogItemmst As IM2 On IM2.pRowID = Dtl.ItemID2 " & _
                     " Left Join GenMst As GenProd On GenProd.pGenRowID = IM.ProdID " & _
                     " Left Join GenMst As GenProd2 On GenProd2.pGenRowID = IM2.ProdID " & _
                     " Where Dtl.CatalogID = '" & Trim(strpRowID) & "' "

            DataSet = CommonFxn.GetData(strQry)
            dtItem = DataSet.Tables(0)
            Return True
        End Function
        Private Sub CheckMode()
            Dim blnApprove, blnClose, blnDelete As Boolean

            ' --------------------------------------------------------------------------------
            'blnApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020")
            'blnClose = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "024")
            'blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")
            ' --------------------------------------------------------------------------------
            If Val(dtHdr.Rows(0).Item("Status")) >= 50 Then      ' Cancelled, Closed
                intMode = 0
            Else
                'intMode = IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011"), 2, 0)
            End If

            ' ---- Set Header Level Buttons --------------------------------------------------
            'btnSubmit.Visible = intMode > 0
            'btnPublished.Visible = intMode > 0
            'btnDelete.Visible = intMode > 0 And blnDelete
            'btnClose.Visible = intMode > 0 And blnApprove And blnClose
            'btnHold.Visible = Val(dtHdr.Rows(0).Item("Status")) < 20 And blnApprove
            btnRework.Visible = Val(dtHdr.Rows(0).Item("Status")) >= 20
            ' --------------------------------------------------------------------------------
        End Sub

#End Region

#Region " Save Data "
        Private Sub btnSubmit_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSubmit.ServerClick    '', btnApprove.ServerClick
            Dim blnHdrDirty, blnItemDirty As Boolean
            Dim strQry As String

            ' -- Get Data from Forms to DataTables ------------------------------------
            blnHdrDirty = GetCatalogHeader()
            'blnItemDirty = GetCatalogItemHdr()
            ' -------------------------------------------------------------------------

            '-- Server Side Validation -----------------------------------------------
            If Trim(dtHdr.Rows(0).Item("SourceID")) <> "" Then
                strQry = " Select CatgName From Productoffer " & _
                    " Where CatgName = '" & Replace(Trim(dtHdr.Rows(0).Item("CatgName")), "'", "''") & " ' " & _
                    " And SourceID " & IIf(Trim(dtHdr.Rows(0).Item("SourceID")) = "", "is null", "='" & dtHdr.Rows(0).Item("SourceID") & "'") & " " & _
                    " And pRowID <> '" & dtHdr.Rows(0).Item("pRowID") & "' "
                DataSet = CommonFxn.GetData(strQry)
                If DataSet.Tables(0).Rows.Count > 0 Then
                    ErrorCode2Msg("Catalog Name already exists for this Vendor!!!")
                    Exit Sub
                End If
            End If
            '-------------------------------------------------------------------------
            '-- Save Data ------------------------------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If
            If strpRowID = "" And intMode = 1 Then
                strpRowID = CommonFxn.GenerateNewID("Productoffer")

                'Inserting the Data
                strQry = " Insert into Productoffer " & _
                        " (pRowID, LocID, CatgName, CatgStartDt, CatgEndDt, Status, MarkUp, Currency, ShowVendor, " & _
                        " ShowCurrency, SourceID, CatRemarks, SourceType, recDirty, recEnable, recUser, recAddUser) " & _
                        " Values " & _
                        " ( '" & strpRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("CatgName")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("CatgName")) & "'") & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("CatgStartDt"), intDtFormat), intDtFormat) & ", " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("CatgEndDt"), intDtFormat), intDtFormat) & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("Status")) = "", 0, "'" & Trim(dtHdr.Rows(0).Item("Status")) & "'") & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("Markup")) = "", 0, "'" & Trim(dtHdr.Rows(0).Item("Markup")) & "'") & ", " & _
                        " '" & Trim(dtHdr.Rows(0).Item("Currency")) & "', " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("ShowVendor")) = 0, 0, "'" & Val(dtHdr.Rows(0).Item("ShowVendor")) & "'") & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("ShowCurrency")) = 0, 0, "'" & Val(dtHdr.Rows(0).Item("ShowCurrency")) & "'") & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("SourceID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("SourceID")) & "'") & ", " & _
                        " '" & Replace(Trim(dtHdr.Rows(0).Item("CatRemarks")), "'", "''") & "', " & _
                        " " & dtHdr.Rows(0).Item("SourceType") & ", " & _
                        " 1, 1, '" & CommonFxn.User.ID & "','" & CommonFxn.User.ID & "')"
                If CommonFxn.ExecuteQuery(strQry, strpRowID, "Insertion of Catalog Header", "Productoffer") < 0 Then
                    strpRowID = ""
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not insert Catalog Master record!")
                    Exit Sub
                End If
            Else
                strQry = " Update Productoffer Set " & _
                      " CatgStartDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("CatgStartDt"), intDtFormat), intDtFormat) & ", " & _
                      " CatgEndDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("CatgEndDt"), intDtFormat), intDtFormat) & ", " & _
                      " Status = " & Trim(dtHdr.Rows(0).Item("Status")) & ", " & _
                      " MarkUp = " & IIf(Val(dtHdr.Rows(0).Item("MarkUp")) = 0, 0, "'" & dtHdr.Rows(0).Item("MarkUp") & "'") & ", " & _
                      " ShowVendor = " & IIf(Val(dtHdr.Rows(0).Item("ShowVendor")) = 0, 0, "'" & dtHdr.Rows(0).Item("ShowVendor") & "'") & ", " & _
                      " Currency = " & IIf(Trim(dtHdr.Rows(0).Item("Currency")) = "", "Null", "'" & dtHdr.Rows(0).Item("Currency") & "'") & ", " & _
                      " ShowCurrency = " & IIf(Val(dtHdr.Rows(0).Item("ShowCurrency")) = 0, 0, "'" & dtHdr.Rows(0).Item("ShowCurrency") & "'") & ", " & _
                      " CatRemarks  = " & IIf(Trim(dtHdr.Rows(0).Item("CatRemarks")) = "", "Null", "'" & dtHdr.Rows(0).Item("CatRemarks") & "'") & ", " & _
                      " recEnable=1, recDirty=1, recUser='" & CommonFxn.User.ID & "', recDt=getdate() " & _
                      " Where pRowID = '" & strpRowID & "' "
                If CommonFxn.ExecuteQuery(strQry, strpRowID, "Updation of Catalog Header", "Productoffer") < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not Update Catalog Header Information !!")
                    Exit Sub
                End If
            End If

            If blnItemDirty Then
                If Not SavaItemDtls() Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not Update Detail Information!!")
                    Exit Sub
                End If
            End If
            ' ------------------------------Save Item Details  ------------------------------
            CommonFxn.ExecuteQuery("Commit Tran")

            ErrorCode2Msg("")
            LoadDataTables()
            blnRefresh = True
            btnReady.Visible = intMode = 2
            btnSubmit.Visible = True
        End Sub
        Private Function SavaItemDtls() As Boolean
            Dim strNewItemRowID As String
            Dim i As Integer
            Dim strQry As String

            'Item Details
            For i = 0 To dtItem.Rows.Count - 1
                If dtItem.Rows(i).Item("ItemID") <> "" Or dtItem.Rows(i).Item("ItemID2") <> "" Then          'INSERT
                    If Val(dtItem.Rows(i).Item("RemoveItem")) = 0 Then
                        If dtItem.Rows(i).Item("pRowID") = "" Then
                            strNewItemRowID = CommonFxn.GenerateNewID("CatalogDtl")
                            strQry = " Insert Into CatalogDtl " & _
                                " (pRowID, CatalogID, LocID, Active, ItemID, ItemID2, ItemRate, " & _
                                " CatalogItemRate, recDirty, recEnable, recUser, recDt, EdiDt, recAddUser, recAddDt) " & _
                                " Values " & _
                                " ( '" & Trim(strNewItemRowID) & "','" & Trim(dtItem.Rows(i).Item("CatalogID")) & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                                " " & Val(dtItem.Rows(i).Item("Active")) & ", " & _
                                " " & IIf(Trim(dtItem.Rows(i).Item("ItemID")) = "", "Null", "'" & Trim(dtItem.Rows(i).Item("ItemID")) & "'") & ", " & _
                                " " & IIf(Trim(dtItem.Rows(i).Item("ItemID2")) = "", "Null", "'" & Trim(dtItem.Rows(i).Item("ItemID2")) & "'") & ", " & _
                                " " & Val(Format(dtItem.Rows(i).Item("ItemRate"), "0.###")) & ",  " & _
                                " " & Val(Format(dtItem.Rows(i).Item("CatalogItemRate"), "0.###")) & ",  " & _
                                " 1, 1, '" & Trim(CommonFxn.User.ID) & "', GetDate(), NULL , '" & Trim(CommonFxn.User.ID) & "', Getdate()) "
                            If CommonFxn.ExecuteQuery(Trim(strQry), Trim(strNewItemRowID), "Insertion of Catalog Item Details", "CatalogDtl") < 0 Then
                                CommonFxn.ExecuteQuery("Rollback Tran")
                                ErrorCode2Msg("Could not Insert Catalog Item Details Information !!")
                                Return False
                            End If
                        Else                                                                                  'UPDATE
                            strQry = " Update CatalogDtl Set " & _
                                " Active = " & IIf(Val(dtItem.Rows(i).Item("Active")) = 0, 0, "'" & Val(dtItem.Rows(i).Item("Active")) & "'") & ", " & _
                                " ItemRate = " & IIf(Val(dtItem.Rows(i).Item("ItemRate")) = 0, 0, Format(dtItem.Rows(i).Item("ItemRate"), "0.###")) & ", " & _
                                " CatalogItemRate = " & IIf(Val(dtItem.Rows(i).Item("CatalogItemRate")) = 0, 0, Format(dtItem.Rows(i).Item("CatalogItemRate"), "0.###")) & ", " & _
                                " recUser = '" & Trim(CommonFxn.User.ID) & "', " & _
                                " recDt = getDate() " & _
                                " Where pRowID = '" & Trim(dtItem.Rows(i).Item("pRowID")) & "' "
                            If CommonFxn.ExecuteQuery(Trim(strQry), Trim(dtItem.Rows(i).Item("pRowID")), "Updation of Catalog Item Details", "CatalogDtl") < 0 Then
                                CommonFxn.ExecuteQuery("Rollback Tran")
                                ErrorCode2Msg("Could not Update Catalog Item Details Information !!")
                                Return False
                            End If
                        End If
                    Else
                        strQry = "Delete From CatalogDtl " & _
                                " Where pRowID = '" & Trim(dtItem.Rows(i).Item("pRowID")) & "' "
                        If CommonFxn.ExecuteQuery(Trim(strQry), Trim(dtItem.Rows(i).Item("pRowID")), "Deletion", "CatalogDtl") < 0 Then
                            Return False
                        End If
                    End If
                End If
            Next
            Return True
        End Function
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

#Region " Get Data "
        Private Function GetCatalogItemHdr() As Boolean
            Dim strTemp, arrTemp(), arr() As String
            Dim i As Integer
            Dim dr(), Ndr As DataRow

            strTemp = Request("hdSaveItem")

            If Trim(strTemp) = "" Then Return False
            arrTemp = Split(strTemp, "|~!")

            For i = 0 To arrTemp.Length - 1
                arr = Split(arrTemp(i), "!~|")
                dr = dtItem.Select("pRowId = '" & Trim(arr(0)) & "'")

                If dr.Length = 0 Then
                    Ndr = dtItem.NewRow
                    Ndr.Item("pRowID") = ""
                    Ndr.Item("CatalogID") = strpRowID
                    If arr(4) = "1" Then
                        Ndr.Item("ItemID") = Trim(arr(1))
                        Ndr.Item("ItemID2") = ""
                    Else
                        Ndr.Item("ItemID2") = Trim(arr(1))
                        Ndr.Item("ItemID") = ""
                    End If
                    Ndr.Item("ItemRate") = Val(arr(2))
                    Ndr.Item("CatalogItemRate") = Val(arr(3))
                    Ndr.Item("Active") = Val(arr(5))
                    Ndr.Item("RemoveItem") = Val(arr(6))
                    Ndr.Item("recDirty") = 1
                    dtItem.Rows.Add(Ndr)
                    GetCatalogItemHdr = True
                Else
                    dr(0).Item("pRowID") = Trim(arr(0))
                    dr(0).Item("CatalogID") = strpRowID
                    If arr(4) = "1" Then
                        dr(0).Item("ItemID") = Trim(arr(1))
                        dr(0).Item("ItemID2") = ""
                    Else
                        dr(0).Item("ItemID2") = Trim(arr(1))
                        dr(0).Item("ItemID") = ""
                    End If
                    dr(0).Item("ItemRate") = Val(arr(2))
                    dr(0).Item("CatalogItemRate") = Val(arr(3))
                    dr(0).Item("Active") = Val(arr(5))
                    dr(0).Item("RemoveItem") = Val(arr(6))
                    dr(0).Item("recDirty") = 1
                    GetCatalogItemHdr = True
                End If
            Next
        End Function
        Private Function GetItemInformation(ByVal strItemHdrPRowID As String, ByVal strItemBreakup As String, ByVal dblSetQty As Double, ByVal intIsSet As Int16) As String
            Dim i As Integer
            Dim strItemSetDescr, arrItemBreakup(), arrTemp() As String
            Dim dblSetPieces As Double
            Dim Drow(), Ndr As DataRow

            strItemSetDescr = ""

            arrItemBreakup = Split(strItemBreakup, "@#$%^")
            If arrItemBreakup Is Nothing Then Return strItemSetDescr

            For i = 0 To arrItemBreakup.Length - 1
                arrTemp = Split(arrItemBreakup(i), "~")
                If arrTemp.Length < 5 Then ReDim Preserve arrTemp(4)
                'arrItemBreakup.Length

                dblSetPieces += Val(arrTemp(2))
                If Val(arrTemp(2)) > 0 Then
                    strItemSetDescr &= IIf(Trim(strItemSetDescr) <> "", " + ", "") _
                        & Val(arrTemp(2)) & " " & Trim(arrTemp(0))
                End If

                Drow = dtItemDtl.Select("ItemID='" & arrTemp(3) & "'")
                If Drow.Length = 0 Then
                    Ndr = dtItemDtl.NewRow
                    Ndr.Item("pRowId") = ""
                    Ndr.Item("POItemHdrID") = strItemHdrPRowID
                    Ndr.Item("ItemNo") = Trim(arrTemp(0))
                    Ndr.Item("Particulars") = Trim(arrTemp(1))
                    Ndr.Item("QtySet") = Val(arrTemp(2))
                    Ndr.Item("ItemID") = Trim(arrTemp(3))
                    Ndr.Item("OrderQty") = Val(arrTemp(2)) * Val(dblSetQty)
                    Ndr.Item("recDirty") = 1
                    dtItemDtl.Rows.Add(Ndr)
                Else
                    'Drow(0).Item("RemoveFlag") = 0
                    If Drow(0).Item("QtySet") <> Val(arrTemp(2)) _
                        Or Drow(0).Item("OrderQty") <> Val(arrTemp(2)) * Val(dblSetQty) Then

                        Drow(0).Item("QtySet") = Val(arrTemp(2))
                        Drow(0).Item("OrderQty") = Val(arrTemp(2)) * Val(dblSetQty)
                        Drow(0).Item("recDirty") = 1
                    End If
                End If
            Next
            If dblSetPieces > 1 And intIsSet <> 8 Then
                Return "Set of " & strItemSetDescr
            Else
                Return ""
            End If
        End Function
        Private Function GetCatalogHeader() As Boolean
            Dim blnDirty, blnADirty() As Boolean

            ReDim blnADirty(1)

            blnDirty = True
            blnDirty = GetOneValuesToOneField("CatgName", Trim(Request("txtCatName")), blnDirty)
            blnDirty = GetOneValuesToOneField("CatgStartDt", Request("txtStDate"), blnDirty, "D")
            blnDirty = GetOneValuesToOneField("CatgEndDt", Request("txtEndDate"), blnDirty, "D")
            blnDirty = GetOneValuesToOneField("MarkUp", Val(Request("txtmarkup")), blnDirty)
            blnDirty = GetOneValuesToOneField("SourceID", Trim(Request("txtVendorID")), blnDirty)
            blnDirty = GetOneValuesToOneField("VendorName", Trim(Request("txtVname")), blnDirty)
            blnDirty = GetOneValuesToOneField("CatRemarks", Request("txtCatRemarks"), blnDirty)
            blnDirty = GetOneValuesToOneField("Currency", cboCurrency.SelectedValue, blnDirty)
            blnDirty = GetOneValuesToOneField("ShowVendor", IIf(Request("chkvcat") = "on", 1, 0), blnDirty)
            blnDirty = GetOneValuesToOneField("ShowCurrency", IIf(Request("chkrcat") = "on", 1, 0), blnDirty)
            blnDirty = GetOneValuesToOneField("SourceType", cboIntro.SelectedValue, blnDirty)

            ' ---- Return, if Dirty ---------------------------------
            If blnDirty Then Return True
            Dim i As Int16
            For i = 0 To blnADirty.Length - 1
                If blnADirty(i) Then Return True
            Next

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
#End Region

#Region " Update Status "

        Private Sub SaveStatus_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnRework.ServerClick
            Dim strQry As String

            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If

            strQry = " Update Productoffer Set " & _
                    " Status = '" & IIf(Val(dtHdr.Rows(0).Item("Status")) = 20, "00", "20") & "', recDt=getdate() " & _
                    " Where pRowID = '" & strpRowID & "' "
            If CommonFxn.ExecuteQuery(Trim(strQry), Trim(strpRowID), "Update Staus", "Productoffer") < 0 Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                ErrorCode2Msg("Could not Update Staus!!")
                Exit Sub
            End If

            CommonFxn.ExecuteQuery("Commit Tran")
            intCloseMe = IIf(InStr("--BTNCANCEL--BTNCLOSE--", UCase(sender.id)) > 0, 1, 0)
            If intCloseMe = 0 Then LoadDataTables()
            'blnRefresh = True
            btnSubmit.Visible = True
            btnReady.Visible = True
            btnArchive.Visible = False
            btnPublished.Visible = False
            btnRework.Visible = False
        End Sub
        Protected Sub btnReady_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnReady.ServerClick
            Dim strQry As String

            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If

            'UPDATE
            strQry = "Update Productoffer Set " & _
                    " Status = '" & IIf(Val(dtHdr.Rows(0).Item("Status")) = 20, "00", "20") & "', " & _
                    " recDt = getdate() Where pRowID = '" & strpRowID & "' "
            If CommonFxn.ExecuteQuery(Trim(strQry), Trim(strpRowID), "Update Staus", "Productoffer") < 0 Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                ErrorCode2Msg("Could not Update Staus!!")
                Exit Sub
            End If
            CommonFxn.ExecuteQuery("Commit Tran")
            intCloseMe = IIf(InStr("--BTNCANCEL--BTNCLOSE--", UCase(sender.id)) > 0, 1, 0)
            If intCloseMe = 0 Then LoadDataTables()
            'blnRefresh = True
            btnSubmit.Visible = True
            btnReady.Visible = False
            'btnRework.Visible = True
            'btnPublished.Visible = True
            'btnArchive.Visible = True
        End Sub
        Protected Sub btnPublished_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnPublished.ServerClick
            Dim strQry As String

            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If

            'UPDATE
            strQry = "Update Productoffer Set " & _
                    " Status = '" & IIf(Val(dtHdr.Rows(0).Item("Status")) = 65, "00", "65") & "', " & _
                    " recDt=getdate() Where pRowID = '" & strpRowID & "' "
            If CommonFxn.ExecuteQuery(Trim(strQry), Trim(strpRowID), "Update Staus", "Productoffer") < 0 Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                ErrorCode2Msg("Could not Update Staus!!")
                Exit Sub
            End If
            CommonFxn.ExecuteQuery("Commit Tran")
            intCloseMe = IIf(InStr("--BTNCANCEL--BTNCLOSE--", UCase(sender.id)) > 0, 1, 0)
            If intCloseMe = 0 Then LoadDataTables()
            'blnRefresh = True
            'btnSubmit.Visible = False
            'btnReady.Visible = False
            btnRework.Visible = True
            btnArchive.Visible = True
            btnPublished.Visible = False
        End Sub
        Protected Sub btnArchive_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnArchive.ServerClick
            Dim strQry As String

            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If

            'UPDATE
            strQry = "Update Productoffer Set " & _
                    " Status = '" & IIf(Val(dtHdr.Rows(0).Item("Status")) = 50, "00", "50") & "', " & _
                    " recDt = getdate() Where pRowID = '" & strpRowID & "' "
            If CommonFxn.ExecuteQuery(Trim(strQry), Trim(strpRowID), "Update Staus", "Productoffer") < 0 Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                ErrorCode2Msg("Could not Update Staus!!")
                Exit Sub
            End If
            CommonFxn.ExecuteQuery("Commit Tran")
            intCloseMe = IIf(InStr("--BTNCANCEL--BTNCLOSE--", UCase(sender.id)) > 0, 1, 0)
            If intCloseMe = 0 Then LoadDataTables()
            'blnRefresh = True
            btnSubmit.Visible = True
            'btnReady.Visible = False
            'btnRework.Visible = True
            'btnPublished.Visible = True
            'btnArchive.Visible = False
        End Sub

#End Region

#Region " Delete Offer "
        Protected Sub btnRemove_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnRemove.ServerClick
            Dim strTemp, arrCheck(), arrchk() As String
            Dim i As Integer
            Dim blnError As Boolean

            strTemp = Request("chkItemRemove")
            If Trim(strTemp) = "" Then Exit Sub
            arrCheck = Split(strTemp, ",")
            For i = 0 To arrCheck.Length - 1
                arrchk = Split(arrCheck(i), "|")
                strTemp = RemoveCatalogItem(arrchk(0))
                If Not blnError Then blnError = Trim(strTemp) <> ""
                strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") _
                    & IIf(Trim(strTemp) <> "", 0, 1) & "`" & arrchk(1)
            Next
            If blnError Then ErrorCode2Msg("Some of the item(s) could not be removed")
            LoadDataTables()
        End Sub
        Public Function RemoveCatalogItem(ByVal strOfferItemHdrRowID As String) As String
            Dim intCanDelete As Int16
            Dim strQry As String


            intCanDelete = 0
            intCanDelete = CommonFxn.ExecuteQuery("Begin Tran")

            '---------------------- OfferItemDtl -------------------
            If intCanDelete >= 0 Then
                strQry = "Delete From CatalogDtl Where pRowID = '" & strOfferItemHdrRowID & "' "
                intCanDelete = CommonFxn.ExecuteQuery(strQry)
            End If

            If intCanDelete < 0 Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                Return "Could not Delete this Item"
            Else
                CommonFxn.ExecuteQuery("Commit Tran")
                Return ""
            End If
        End Function

#End Region

#Region "Fetch data through Ajax"
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetItemDscr(ByVal strpRowID As String) As String
            Dim strQry, strProdID, strItemCode, strProdDscr, strColorDscr, strItemString, strRate As String
            Dim dsItem As DataSet
            Dim strQty As Double

            strQry = "" : strProdID = "" : strProdDscr = "" : strColorDscr = "" : strItemString = "" : strItemCode = "" : strQty = 0 : strRate = ""

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            If Trim(strpRowID) = "" Then Return strItemString

            strQry = " Select ItmDet.pRowID As ItemID, ItmDet.LocID As LocID ,ItmDet.ItemNo," & _
                     " ItmDet.ProdID As ProdID ,ItmDet.ItemDescr As ProdDescr,ISNULL(Icost.Rate ,0) As Rate, " & _
                     " ISNULL(GenColor.Abbrv,'') As Abbrv , ISNULL(GenColor.MainDescr,'') As ColorName ,ISNULL(MST.ColorID,'') As ColorID, " & _
                     " ItmDet.recDirty, ItmDet.recEnable, ItmDet.recAddDt, " & _
                     " ItmDet.recUser, ItmDet.recDt, ItmDet.ediDt " & _
                     " FROM ItemMst ItmDet " & _
                     " Left Join MaterialStockTable MST1 ON MST1.StyleID = ItmDet.pRowID " & _
                     " Left Join MaterialStockTable MST ON MST.StyleID = ItmDet.pRowID " & _
                     " Left Join GenMst GenColor ON GenColor.pGenRowID = MST.ColorID AND GenID = '010' " & _
                     " Left Join ItemCostSheet Icost on Icost.pRowID = ItmDet.pRowID " & _
                     " Where ItmDet.pRowID ='" & Trim(strpRowID) & "' "

            dsItem = CommonFxn.GetData(strQry)
            If dsItem.Tables(0).Rows.Count < 1 Then Return strItemString

            strpRowID = Trim(dsItem.Tables(0).Rows(0).Item("ItemID"))
            If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                strItemCode = Trim(dsItem.Tables(0).Rows(0).Item("ItemNo"))
            Else
                strItemCode = FrontObject.removeZeros(dsItem.Tables(0).Rows(0).Item("ItemNo"), 2)
            End If
            strProdID = Trim(dsItem.Tables(0).Rows(0).Item("ProdID"))
            strProdDscr = Trim(dsItem.Tables(0).Rows(0).Item("ProdDescr"))
            strRate = Trim(dsItem.Tables(0).Rows(0).Item("Rate"))

            strItemString = strProdID _
                    & "|!|" & strProdDscr _
                    & "|!|" & strpRowID _
                    & "|!|" & strItemCode _
                    & "|!|" & strRate

            Return strItemString

        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetItemDscr2(ByVal strpRowID As String) As String
            Dim strQry, strProdID, strItemCode, strProdDscr, strColorDscr, _
                strItemString, strColorID, strRate, strQty As String
            Dim dsItem As DataSet


            strQry = "" : strProdID = "" : strProdDscr = "" : strColorDscr = ""
            strItemString = "" : strItemCode = "" : strQty = "" : strColorID = ""

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            If Trim(strpRowID) = "" Then Return strItemString

            strQry = " Select ItmDet.pRowID As ItemID, ItmDet.LocID As LocID, ItmDet.ItemNo, ItmDet.ProdID As ProdID, " & _
                    " ItmDet.ItemDescr As ProdDescr,ISNULL(ItmDet.Itemprice, 0) As Rate, ItmDet.recDirty, ItmDet.recEnable, " & _
                    " ItmDet.recAddDt, ItmDet.recUser, ItmDet.recDt, ItmDet.ediDt " & _
                    " FROM CatalogItemMst ItmDet " & _
                    " Where ItmDet.pRowID ='" & Trim(strpRowID) & "' "


            dsItem = CommonFxn.GetData(strQry)
            If dsItem.Tables(0).Rows.Count < 1 Then Return strItemString


            strpRowID = Trim(dsItem.Tables(0).Rows(0).Item("ItemID"))
            strItemCode = Trim(dsItem.Tables(0).Rows(0).Item("ItemNo"))
            strProdID = Trim(dsItem.Tables(0).Rows(0).Item("ProdID"))
            strProdDscr = Trim(dsItem.Tables(0).Rows(0).Item("ProdDescr"))
            strRate = Trim(dsItem.Tables(0).Rows(0).Item("Rate"))

            strItemString = strProdID _
                    & "|!|" & strProdDscr _
                    & "|!|" & strpRowID _
                    & "|!|" & strItemCode _
                    & "|!|" & strRate

            Return strItemString
        End Function
#End Region

#Region " Associated Child "
        Public Sub DisplayChild()
            If intMode < 0 Or IsNothing(dtItem) Then Exit Sub
            Dim intCount1, intDate, strActive As Integer
            Dim strQry, strValue, strItemName, strItemRate, strOffertemRate, strValue1, strItemID, strItemID2, sType, strItemCode, _
                strItemDesc, strProductID, strItemRef, strItemDescr, strPrice As String

            intDate = 1 : strQry = "" : strItemID = "" : strItemName = "" : strItemCode = ""
            strProductID = "" : strItemRef = "" : strItemDescr = "" : strPrice = ""

            For intCount1 = 0 To dtItem.Rows.Count - 1
                strValue1 = IIf(Trim(dtItem.Rows(intCount1).Item("pRowID")) = "", "New " & intCount1, Trim(dtItem.Rows(intCount1).Item("pRowID")))
                strActive = Val(dtItem.Rows(intCount1).Item("Active"))
                strItemID = IIf(Trim(dtItem.Rows(intCount1).Item("ItemID")) = "", Trim(dtItem.Rows(intCount1).Item("ItemID2")), Trim(dtItem.Rows(intCount1).Item("ItemID")))
                sType = IIf(Trim(dtItem.Rows(intCount1).Item("ItemID")) = "", 1, 2)
                strItemRate = Trim(Format(dtItem.Rows(intCount1).Item("ItemRate"), "0.###"))
                strOffertemRate = Trim(Format(dtItem.Rows(intCount1).Item("CatalogItemRate"), "0.###"))
                If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                    strItemCode = IIf(Trim(dtItem.Rows(intCount1).Item("ItemID")) = "", Trim(dtItem.Rows(intCount1).Item("ItemCode2")), Trim(dtItem.Rows(intCount1).Item("ItemCode")))
                Else
                    strItemCode = IIf(Trim(dtItem.Rows(intCount1).Item("ItemID")) = "", Trim(dtItem.Rows(intCount1).Item("ItemCode2")), FrontObject.removeZeros(dtItem.Rows(intCount1).Item("ItemCode"), 2))
                End If
                strProductID = Trim(dtItem.Rows(intCount1).Item("ProductID"))
                strItemDesc = IIf(Trim(dtItem.Rows(intCount1).Item("ItemID")) = "", Trim(dtItem.Rows(intCount1).Item("ItemDescr2")), Trim(dtItem.Rows(intCount1).Item("ItemDescr")))

                strValue = "&nbsp;|" + strItemDesc + "|" + strItemCode
                Response.Write("tblItem.addItem('" & strValue & "','" & strValue1 & "', " & intMode & ", '" & strItemID & "','" & strProductID & "','" & strItemRate & "','" & strOffertemRate & "','" & strActive & "', '" & sType & "');" & vbNewLine)
            Next
        End Sub
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            sbScript.Append("<style type='text/css'>.MultiListItem { BEHAVIOR: url(HTC/ProductOfferEntry_AddItem.htc)}</style>" & vbNewLine)

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('PRODUCTOFFERENTRY', ProductOfferEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
