Imports C1.Web.UI.Controls.C1Menu

Namespace BuyerEaseBH
    Partial Class PONav
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public Dataset As New DataSet
        Public dtDtl, dtItem As DataTable
        Public arrMRP() As String
        Public sbPageScript, strOptionID, strStyleID, strPOTypes, strPOTypesDescr, strParamString, strUserID, strParamText, arrParamString() As String
        Public strCaptionTempPONo, strCaptionBuyerPO, strCaptionConfigPrefix, sValue, strLoggedInQPAID As String
        Public strRemoveStatus, strCboValue, strPOView, strImg() As String
        Public intDtFormat, intMode, intLoadUserSelection, intPOMode, intOpenMode, intItemHotStatusRule, intActivityColumns As Integer
        Public intPageSize, intSelectedPage, intTotalPages As Integer
        Public blnAdd, blnEdit, blnApprove, blnHold, blnDelete, blnMoveTnA, blnBulkUpdateTnA, blnShowCommercialInfo, IsPOApprovalEnabled, blnCanPlanOnHoliday, IsMRPEnabled, blnAdvanceMode As Boolean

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
            Ajax.Utility.RegisterTypeForAjax(GetType(PONav))

            'Put user code to initialize the page here
            Dim intLoop As Integer

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)

            strOptionID = Trim(Request("OptionID"))
            strPOTypes = Trim(Request("POTypes"))
            intOpenMode = Val(Request("OpenMode"))
            intPOMode = Val(Request("POMode"))
            strParamString = FrontObject.FixURL(Trim(Request("ParamInfo")))
            strParamText = FrontObject.FixURL(Trim(Request("ParamText")))
            If Not Page.IsPostBack Then txtSearch.Value = FrontObject.FixURL(Trim(Request("QuickSearchValue")))
            intLoadUserSelection = Val(Request("LoadUserSelection"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            blnCanPlanOnHoliday = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~22")) > 0
            intItemHotStatusRule = Val(CommonFxn.GetValidationValue(10))

            '----- Rules & Policy for MRP--------'
            IsMRPEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~46")) > 0
            blnAdvanceMode = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~71")) > 0
            strPOTypesDescr = POFxn.GetPOTypeDescr(strPOTypes) _
                & IIf(intPOMode = 2, " - Responsibility Transfer", IIf(intPOMode = 1, " Tracking", ""))
            strPOView = "POView" & IIf(Val(strPOTypes) = 900012, "12", "")
            blnShowCommercialInfo = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011") _
                Or Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "044")

            blnAdd = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001")
            blnEdit = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")
            blnApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020")
            blnHold = blnApprove : If Not blnHold Then blnHold = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "018")
            blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")
            blnMoveTnA = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "055")
            blnBulkUpdateTnA = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "056")

            ' ----- Set Caption String -----------------------------------------
            strCaptionConfigPrefix = "76~" & IIf(Val(strPOTypes) = 900012, "31", "21") & "~"
            strCaptionTempPONo = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypes) = 900012, "72~31~31", "72~21~21")))
            strCaptionBuyerPO = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16"))
            IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(Val(strPOTypes) = 900012, "31", "21") & "~08")) > 0
            ' ------------------------------------------------------------------

            ' ----- Work on Paging ---------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' ------------------------------------------------------------------

            ' -- Advance Search String -----------------------------------------
            If intLoadUserSelection > 0 Then strParamString = FrontObject.LoadUserSelection("009", strParamText)
            strStyleID = Trim(Request("hdStyleID"))
            If Trim(Replace(Request("hdParam"), "$", "'")) <> "" Then strParamString = Trim(Replace(Request("hdParam"), "$", "'"))
            If Trim(Trim(Request("hdParamText"))) <> "" Then strParamText = Trim(Request("hdParamText"))
            arrParamString = strParamString.Split("|")
            If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)
            For intLoop = 81 To 119
                If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                    arrParamString(intLoop) = "'" & Replace(arrParamString(intLoop), ",", "','") & "'"
                End If
            Next
            ' --------------------------------------------------------------

            If Not Page.IsPostBack Then
                btnSearchGo_ServerClick(sender, e)
            End If
            dtDtl = FillData()

            intMode = IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011"), 2, IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001"), 1, 0))
            strLoggedInQPAID = FrontObject.RetrieveInfo("SubTeamHdr", "HeadUserID = '" & CommonFxn.User.ID & "' And CONVERT(INT, UserType) = 4 AND recEnable = 1", "pRowID", True, "pRowID Desc")
            btnProcess.Visible = CommonFxn.User.IsAdmin

            ErrorCode2Msg()

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

        End Sub
        Private Sub btnProcess_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnProcess.ServerClick
            POFxn.UpdateShipValue("", 0)
        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            btnView.Visible = intPOMode = 0
            btnView.Value = IIf(CommonFxn.User.UserPreferences.Item(strPOView) = 1, "Classic", "Hierarchial")
            txtSearch.Visible = CommonFxn.User.UserPreferences.Item(strPOView) = 0 Or intPOMode > 0
            If CommonFxn.User.UserPreferences.Item(strPOView) = 0 Or intPOMode > 0 Then
                btnSearchGo.Style.Add("visibility", "")
            Else
                btnSearchGo.Style.Add("visibility", "hidden")
            End If

            BuildPOReportMenu()
            BuildClientSideScript()
        End Sub
        Private Sub BuildPOReportMenu()
            mnuPOReports.DisplayVisible = False
            If intPOMode = 2 Then Exit Sub

            mnuPOReports.Items.Clear()
            Dim c1MenuItem As New C1MenuItem

            ' --- Build Menu --------------------------------------------------------------
            If CommonFxn.User.ContactType < 1 Then
                c1MenuItem = FrontObject.CreateC1MenuItem(98, "Add New PO", "javascript:AddPO()") '' " & Replace(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "01"), "'", "&#39;") & "
                mnuPOReports.Items.Add(c1MenuItem) : mnuPOReports.Items(mnuPOReports.Items.Count - 1).DisplayVisible = blnAdd

                c1MenuItem = FrontObject.CreateC1MenuItem(98, "Transfer", "javascript:TransferPO(" & Chr(34) & IIf(Val(strPOTypes) = 900012, "302015000", "301015000") & Chr(34) & ")")
                mnuPOReports.Items.Add(c1MenuItem) : mnuPOReports.Items(mnuPOReports.Items.Count - 1).DisplayVisible = blnApprove

                c1MenuItem = FrontObject.CreateC1MenuItem(99, btnView.Value, "javascript:ChangePOView()")
                mnuPOReports.Items.Add(c1MenuItem)
            End If
            ' -----------------------------------------------------------------------------

            '' ========== Build Report Menu =============================================================================
            c1MenuItem = FrontObject.CreateC1MenuItem(0, "Reports", "")
            mnuPOReports.Items.Add(c1MenuItem)

            If (Val(strPOTypes) = 900011 And CommonFxn.GetOption("401031")) Or (Val(strPOTypes) = 900012 And CommonFxn.GetOption("302071")) Then
                FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 1, "Purchase Order Listing", "javascript:CallForm('LIST','" & IIf(Val(strPOTypes) = 900012, "017PO", "017") & "','" & IIf(Val(strPOTypes) = 900012, "302071000", "401031000") & "') ")
            End If
            If (Val(strPOTypes) = 900011 And CommonFxn.GetOption("401032")) Or (Val(strPOTypes) = 900012 And CommonFxn.GetOption("302072")) Then
                FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 2, "Purchase Order Tracking", "javascript:CallForm('LIST','" & IIf(Val(strPOTypes) = 900012, "217PO", "217") & "','" & IIf(Val(strPOTypes) = 900012, "302072000", "401032000") & "') ")
            End If
            If (Val(strPOTypes) = 900011 And CommonFxn.GetOption("401040")) Then
                FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 3, "Pre Production Report", "javascript:CallForm('LIST','218','401040000') ")
            End If

            If (Val(strPOTypes) = 900011 And CommonFxn.GetOption("401035")) Then
                FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 4, "Purchase Order  History", "javascript:CallForm('LIST','317','401035000') ")
            End If

            If (Val(strPOTypes) = 900011 And CommonFxn.GetOption("401081")) Then
                FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 5, "Purchase Order Statistics", "javascript:CallForm('STAT') ")
            End If
            ' -----------------------------------------------------------------------------
            mnuPOReports.Items(mnuPOReports.Items.Count - 1).DisplayVisible = mnuPOReports.Items(mnuPOReports.Items.Count - 1).Items.Count > 0
            ' ==========================================================================================================

            ' ========== Build Buld Update Menu ========================================================================
            ' --- Build Menu --------------------------------------------------------------
            If dtDtl.Rows.Count > 0 Then
                c1MenuItem = FrontObject.CreateC1MenuItem(100, "Bulk Update", "")
                mnuPOReports.Items.Add(c1MenuItem)
                If CommonFxn.User.ContactType < 1 Then
                    'FrontObject.CreateChildC1MenuItem(c1MenuItem, 201 + 0, "Update PO CBM & Weight", "javascript:CheckItemSelection('Are you sure to Update CBM & Weight From Item Master into the selected PO Nos.',99) ")
                    'If blnApprove Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 201 + 1, "Approve Purchase Order", "javascript:CheckItemSelection('Are you sure to APPROVE & LOCK the selected PO Nos.',70) ")
                    'FrontObject.CreateChildC1MenuItem(c1MenuItem, 201 + 7, "Generate TnA", "javascript:CheckItemSelection('Are you sure to Generate TnA for selected PO Nos?',101)")
                    'If blnHold Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 201 + 2, "Hold Purchase Order", "javascript:CheckItemSelection('Are you sure to HOLD the selected PO Nos.',20) ")
                    'If blnApprove Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 201 + 3, "Cancel Purchase Order", "javascript:CheckItemSelection('Are you sure to CANCEL the selected PO Nos.',50) ")
                    'If blnApprove Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 201 + 4, "Close Purchase Order", "javascript:CheckItemSelection('Are you sure to CLOSE the selected PO Nos.?',65)")
                    'If blnDelete Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 201 + 5, "Delete Purchase Order", "javascript:CheckItemSelection('Are you sure to DELETE the selected PO No.?',93)")
                    'If (blnApprove Or blnHold) Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 201 + 6, "Rework", "javascript:CheckItemSelection('Are you sure to OPEN the selected PO No.?',90)")
                    'If (blnApprove Or blnHold) Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 201 + 10, "Upload a File...", "javascript:UploadAFileToSelectedPOs()")

                    FrontObject.CreateChildC1MenuItem(c1MenuItem, 201 + 0, "Update PO CBM & Weight", "javascript:BulkAction(99,'Update CBM & Weight From Item Master into')")
                    If IsPOApprovalEnabled AndAlso blnApprove Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 201 + 1, "Approve Purchase Order", "javascript:BulkAction(70,'APPROVE & LOCK') ")
                    If blnBulkUpdateTnA Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 201 + 7, "Generate TnA", "javascript:BulkAction(101,'Generate TnA')")
                    If blnHold Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 201 + 2, "Hold Purchase Order", "javascript:BulkAction(20,'HOLD') ")
                    If blnApprove Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 201 + 3, "Cancel Purchase Order", "javascript:BulkAction(50,'CANCEL') ")
                    If blnApprove Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 201 + 4, "Close Purchase Order", "javascript:BulkAction(65,'CLOSE')")
                    If blnDelete Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 201 + 5, "Delete Purchase Order", "javascript:BulkAction(93,'DELETE')")
                    If (blnApprove Or blnHold) Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 201 + 6, "Rework", "javascript:BulkAction(90,'OPEN')")
                    If (blnApprove Or blnHold) Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 201 + 10, "Upload a File...", "javascript:UploadAFileToSelectedPOs()")
                End If
                If Trim(strLoggedInQPAID) <> "" Then
                    sValue = "Change " & CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04") '' & " to " & CommonFxn.User.Name
                    sValue = Replace(sValue, "'", "&#39;")
                    FrontObject.CreateChildC1MenuItem(c1MenuItem, 301, sValue, "javascript:BulkAction(110, '" & sValue & "') ")
                End If

                mnuPOReports.Items(mnuPOReports.Items.Count - 1).DisplayVisible = mnuPOReports.Items(mnuPOReports.Items.Count - 1).Items.Count > 0
            End If
            ' -----------------------------------------------------------------------------
            ' ==========================================================================================================
            mnuPOReports.DisplayVisible = intPOMode = 0 And mnuPOReports.Items.Count > 0
            mnuPOReports.ClickToOpen = CBool(CommonFxn.User.ScreenType)

        End Sub
        Protected Sub btnView_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnView.ServerClick
            ' --- Set User Preferences -------------------------------------------------
            FrontObject.SetCollection(CommonFxn.User.UserPreferences, IIf(CommonFxn.User.UserPreferences.Item(strPOView) = 1, 0, 1), strPOView)
            CommonFxn.ExecuteQuery("Update UserMaster set POView" & IIf(Val(strPOTypes) = 900012, "12", "") & " = " & CommonFxn.User.UserPreferences.Item(strPOView) & " Where pUserID = '" & CommonFxn.User.ID & "' ")
            ' --------------------------------------------------------------------------

            ' --- Reload Data ----------------------------------------------------------
            dtDtl = FillData()
            ' --------------------------------------------------------------------------
        End Sub
        Private Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick, btnRefresh.ServerClick
            If UCase(sender.id) = "BTNSEARCHGO" Then intSelectedPage = 0
        End Sub
#End Region

#Region " Fill Data "
        Private Function FillData(Optional ByVal strList As String = "") As DataTable
            Dim strSql, strValue, strValue1, strCommentView, strJoin As String

            ' ---------------------------------------------------------------------------
            strSql = "SELECT ROW_NUMBER() OVER(ORDER BY POHdr.pRowID DESC) AS RowNumber, POHdr.pRowID, Convert(int, POHdr.POType) As POTypeID, POHdr.IIPONo, POHdr.ReciptDate, POHdr.Status, " & _
                " ISNULL(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS BuyerPONo, " & _
                " POHdr.BuyerPODt, POHdr.VendorIssueDt, " & _
                " " & _
                " POHdr.recAddDt As TnAGenerate_POEntryDt, getdate() As TnAGenerate_SystemDt, " & _
                " ISNULL(POHdr.ReciptDate,POHdr.recAddDt) As TnAGenerate_POReceiptDt, " & _
                " ISNULL(POHdr.BuyerPODt,ISNULL(POHdr.ReciptDate,POHdr.recAddDt)) As TnAGenerate_BuyerPODt, " & _
                " " & _
                " POHdr.CustomerID, ISNULL(Cust.DisplayName,'') as Customer, " & _
                " ISNULL(POHdr.BuyerID,'') As BuyerID, ISNULL(AssoBuy.DisplayName,'') as BuyerDescr, " & _
                " ISNULL(POHdr.DeptID,'') As CustomerDepartmentID, ISNULL(GenDept.MainDescr,'') as CustomerDepartment, " & _
                " POHdr.VendorID, ISNULL(Ven.DisplayName,'') as Vendor, " & _
                " ISNULL(POHdr.CompanyID,'') As CompanyID, ISNULL(Co.DisplayName,'') as CompanyName, " & _
                " ISNULL(POHdr.MerchID,'') As MerchendiserID, ISNULL(Mer.DisplayName,'') as Merchendiser, " & _
                " ISNULL(POHdr.TeamID, '') as TeamID, ISNULL(Team.TeamDescr,'') as TeamDescr, ISNULL(teamCo.UserName,'') as Coordinator, " & _
                " ISNULL(POHdr.MRTeam, '') as MRTeam, ISNULL(umMR.UserName,'') as MR,  " & _
                " ISNULL(POHdr.QRID, '') as QRID, ISNULL(umQR.UserName,'') as QR, " & _
                " ISNULL(POHdr.LRID, '') as LRID, ISNULL(umLR.UserName,'') as LR, " & _
                " ISNULL(POHdr.QPAID, '') as QPAID, ISNULL(umQPA.UserName,'') as QPA, " & _
                " ISNULL(GenPOLvl.MainDescr,'') as POLevelDescr, ISNULL(GenPrjName.MainDescr,'') as ProjectNameDescr, ISNULL(GenPOCatg.MainDescr,'') as POCategoryDescr," & _
                " POHdr.OrderType, " & _
                " ISNULL(GenC.MainDescr,'') as CurrencyDescr, ISNULL(GenP.MainDescr,'') as PriceTermDescr, " & _
                " ISNULL(GenPay.MainDescr, '') as PaymentDescr, ISNULL(GenSea.MainDescr, '') as SeasonDescr, " & _
                " ISNULL(POHdr.ShipmentTerms,'') as ShipmentTerms, ISNULL(GenS.MainDescr,'') as ShipModeDescr, " & _
                " ISNULL(POHdr.POCancelReasonID, '') as POCancelReasonID, " & _
                " ISNULL(gdCancelReason.MainDescr, POHdr.POCancelReasonDescr) as POCancelReasonDescr, " & _
                " POHdr.ColorID, "

            strSql &= " " & POFxn.GetUserInPOTeamCount("0, 1, 4, 5, 12") & " As TeamMode, "
            strSql &= " " & POFxn.GetUserInPOTeamCount("0,5") & " As IsCoordinator, "

            ' strSql &= " IsCordinator = (Case When Team.CoUserID = '" & CommonFxn.User.ID & "' Then 1 Else 0 End), "
            If intPOMode = 0 Then
                strSql &= " " & POFxn.GetUserInPOTeamCount("0," & Val(CommonFxn.Company.Company.Item("POTnAOwner"))) & " As IsTnAOwner, "
            Else : strSql &= " 0 As IsTnAOwner, "
            End If

            strSql &= " (Select Count(*) from Enclosures e1 Where e1.ContextType = '51' And e1.ContextID = POHdr.pRowID) As EnclCount, " & _
                " (Select Count(*) from Enclosures e2 Where e2.ContextType = '51' And e2.ContextID = POHdr.pRowID And e2.IsMandatory = 1 ) As MandEnclCount, " & _
                " ISNULL(um.UserName,'') As recUserName, 0 as recDirty " & _
                " FROM POHdr " & _
                " INNER JOIN AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
                " INNER JOIN AssoHeader Ven On Ven.pRowID = POHdr.VendorID " & _
                " INNER JOIN GetSubTeamHdrUser('1') umMR on umMR.pRowID = POHdr.MRTeam " & _
                " LEFT JOIN AssoHeader Co On Co.pRowID = POHdr.CompanyID " & _
                " LEFT JOIN TeamHdr Team On Team.pRowID = POHdr.TeamID " & _
                " LEFT JOIN UserMaster teamCO On teamCO.pUserID = team.CoUserID " & _
                " LEFT JOIN GetSubTeamHdrUser('3') umQR on umQR.pRowID = POHdr.QRID " & _
                " LEFT JOIN GetSubTeamHdrUser('2') umLR on umLR.pRowID = POHdr.LRID " & _
                " LEFT JOIN GetSubTeamHdrUser('4') umQPA on umQPA.pRowID = POHdr.QPAID  " & _
                " LEFT JOIN AssoContact AssoBuy On AssoBuy.pRowID = POHdr.BuyerID " & _
                " LEFT JOIN AssoDepartment aDept On aDept.pRowID = POHdr.DeptID " & _
                " LEFT JOIN GenMst GenDept On GenDept.pGenRowID = aDept.DeptID " & _
                " LEFT JOIN AssoContact Mer On Mer.pRowID = POHdr.MerchID " & _
                " LEFT JOIN GenMst GenPOLvl On GenPOLvl.pGenRowID = POHdr.POLevelID " & _
                " LEFT JOIN GenMst GenPrjName On GenPrjName.pGenRowID = POHdr.ProjectName " & _
                " LEFT JOIN GenMst GenPOCatg On GenPOCatg.pGenRowID = POHdr.POCatgID " & _
                " LEFT JOIN GenMst GenC On GenC.pGenRowID = POHdr.CurrencyID " & _
                " LEFT JOIN GenMst GenP On GenP.pGenRowID = POHdr.PriceTermID " & _
                " LEFT JOIN GenMst GenPay On GenPay.pGenRowID = POHdr.PaymentID " & _
                " LEFT JOIN GenMst GenS On GenS.pGenRowID = POHdr.ShipmentTerms " & _
                " LEFT JOIN GenMst GenSea On GenSea.pGenRowID = POHdr.SeasonID " & _
                " LEFT JOIN UserMaster um On um.pUserID = POHdr.recUser " & _
                " LEFT JOIN GenMst gdCancelReason On gdCancelReason.GenID = '345' And gdCancelReason.pGenRowID = POHdr.POCancelReasonID " & _
                " WHERE 1=1 "

            '" Inner Join SubTeamHeader umMR on umMR.pRowID = POHdr.MRTeam " & _
            '" Left Join SubTeamHeader umQR on umQR.pRowID = POHdr.QRID " & _
            '" Left Join SubTeamHeader umLR on umLR.pRowID = POHdr.LRID " & _
            '" Left Join SubTeamHeader umQPA on umQPA.pRowID = POHdr.QPAID "

            If strList <> "" Then strSql &= " And " & strList

            ' -- Associate Login -------------------------------------
            strSql &= " And " & POFxn.GetUserInPOTeamCount() & " > 0 "
            ' --------------------------------------------------------

            ' -- Quick Search ----------------------------------------
            If Trim(txtSearch.Value) <> "" Or (Trim(arrParamString(46)) <> "" And Val(arrParamString(30)) = 0) Then
                strValue = IIf(Trim(txtSearch.Value) <> "", Trim(txtSearch.Value), Trim(arrParamString(46)))
                strSql &= " And (POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or POHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or POHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or POHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                    " Or POHdr.FileNumber like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Cust.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(AssoBuy.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(GenDept.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Ven.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Mer.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Co.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Team.TeamDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(teamCo.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(umMR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(umQR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(umLR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(umQPA.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(GenC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(GenC.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(GenP.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(GenP.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(GenPay.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(GenPay.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(GenS.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(GenS.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(GenSea.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(GenSea.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(um.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or (POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                    "           Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                    "           Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                    "           Where POItemHdr.POID = POHdr.pRowID " & _
                    "               And ( POItemHdr.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   Or POItemHdr.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   Or POItemHdr.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   Or POItemHdr.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   Or POItemHdr.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   Or POItemHdr.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   Or itm.IntroCode like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   Or itm.IntroCode2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   Or itm.ItemBriefDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   Or itm.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   Or itm.ItemNo like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                    "                   Or itm.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   ) " & _
                    "       ) " & _
                    "   ) " & _
                    ") "
            End If
            ' --------------------------------------------------------

            ' == Advance Search ============================================================================
            ' -- PO Types --------------------------------------------
            If Val(arrParamString(22)) > 0 Then
                If Val(arrParamString(22)) < 20 Then
                    strSql &= " And Convert(int, POHdr.POType) < 20 "
                Else
                    strSql &= " And Convert(int, POHdr.POType) = " & Val(arrParamString(22)) & " "
                End If
            End If
            If Val(strPOTypes) = 900012 Then
                strSql &= " And Convert(int, POHdr.POType) > 50 "
                If Trim(CommonFxn.User.UserPreferences.Item("POTypes")) <> "" Then
                    strSql &= " And Convert(int, POHdr.POType) in (" & Trim(CommonFxn.User.UserPreferences.Item("POTypes")) & ") "
                End If
            Else
                strSql &= " And Convert(int, POHdr.POType) < 50 "
                If Trim(CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then
                    strSql &= " And Convert(int, POHdr.POType) in (" & Trim(CommonFxn.User.UserPreferences.Item("SOTypes")) & ") "
                End If
            End If
            ' -- End - PO Types --------------------------------------

            ' -- Company ---------------------------------------------
            If Trim(arrParamString(23)) <> "" Then strSql &= " And POHdr.CompanyID = '" & Trim(arrParamString(23)) & "' "
            ' -- End - Company ---------------------------------------

            ' -- Period ----------------------------------------------
            If Trim(arrParamString(2)) <> "" Or Trim(arrParamString(3)) <> "" Then
                Select Case Val(arrParamString(24))
                    Case 1, 2, 98, 99           ' 1 - Receiving Period; 2 - Buyer PO Date; 98 - Date of Modified; 99 - Date of Creation
                        strValue = IIf(Val(arrParamString(24)) = 99, "recAddDt", IIf(Val(arrParamString(24)) = 98, "recDt", IIf(Val(arrParamString(24)) = 2, "BuyerPODt", "ReciptDate")))
                        If Trim(arrParamString(2)) <> "" Then strSql &= " And POHdr." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " "
                        If Trim(arrParamString(3)) <> "" Then strSql &= " And DateAdd(d, -1, POHdr." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

                    Case 82, 87                 ' 82 - PI Sent ON; 87 - LC Receipt ON
                        strValue = IIf(Val(arrParamString(24)) = 87, "LCReceivedON", "PISentON")
                        strSql &= " And POHdr." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                            " And DateAdd(d, -1, POHdr." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

                    Case 11, 12, 13, 14, 15, 17, 18, 19         ' 11 - Delivery Date; 12 - Confirmed for; 13 - Ex-Factory; 14 - Ext. Delivery Date; 15 - Latest Delivery Date; 17-ETD; 18-Shipment Target; 19-Ship Date
                        strValue = IIf(Val(arrParamString(24)) = 19, "POItemHdr.ShipDt", IIf(Val(arrParamString(24)) = 18, "ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt)", IIf(Val(arrParamString(24)) = 17, "ISNULL(POItemHdr.ETD,ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt)))", IIf(Val(arrParamString(24)) = 15, "ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt))", IIf(Val(arrParamString(24)) = 14, "POItemHdr.ExtendedDt", IIf(Val(arrParamString(24)) = 13, "POItemHdr.ExFactory", IIf(Val(arrParamString(24)) = 12, "POItemHdr.ConfirmDelDt", "POItemHdr.DeliveryDt")))))))
                        strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                            " Where POItemHdr.POID = POHdr.pRowID "
                        If Trim(arrParamString(2)) <> "" Then strSql &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " "
                        If Trim(arrParamString(3)) <> "" Then strSql &= " And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                        strSql &= "   ) "

                    Case 16                     ' 16 - Shipment Planned for
                        strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                            "   Inner Join VesselPOItemDtl vslItm on vslItm.POItemHdrRowID = POItemHdr.pRowID " & _
                            "   Inner Join VesselHeader vsl on vsl.pRowID = vslItm.VesselHdrID " & _
                            "   Where POItemHdr.POID = POHdr.pRowID "
                        If Trim(arrParamString(2)) <> "" Then strSql &= " And vsl.ETD >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " "
                        If Trim(arrParamString(3)) <> "" Then strSql &= " And DateAdd(d, -1, vsl.ETD) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                        strSql &= "   ) "

                    Case 26, 27, 29                    ' 26 - TnA Start Date; 27 - TnA End Date; 29 - TnA Generation Date
                        strValue = IIf(Val(arrParamString(24)) = 26, "StartDt", IIf(Val(arrParamString(24)) = 27, "EndDt", "TnAAddDt"))
                        strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                            "   Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                            "   Where POItemHdr.POID = POHdr.pRowID "
                        If Trim(arrParamString(2)) <> "" Then strSql &= " And POItemDtl." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " "
                        If Trim(arrParamString(3)) <> "" Then strSql &= " And DateAdd(d, -1, POItemDtl." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                        strSql &= "   ) "

                    Case 30, 31, 32, 33, 50, 51, 52, 53                     ' Activity Target/Actual: 30/50 - Any Activity; 31/51 - Inline; 32/52 - Mid; 33/53 - Final
                        strValue = "" : strValue1 = ""
                        If Val(arrParamString(24)) < 50 Then
                            strValue = "POTnA.EstimatedDt"
                            strValue1 &= " And POTnA.ActualDt is null "
                        Else
                            strValue = "ISNULL(POTnA.ActualDt,POTnA.StartActualDt)"
                        End If

                        If InStr("--30--50--", Val(arrParamString(24))) > 0 Then
                            strValue1 &= FrontObject.GetMultiSelectionHelp("POTnA.ActivityID", arrParamString(111))
                        ElseIf InStr("--31--51--", Val(arrParamString(24))) > 0 Then
                            strValue1 &= " And POTnA.ActivityID = 'SYS0000001' "
                        ElseIf InStr("--32--52--", Val(arrParamString(24))) > 0 Then
                            strValue1 &= " And POTnA.ActivityID = 'SYS0000002' "
                        ElseIf InStr("--33--53--", Val(arrParamString(24))) > 0 Then
                            strValue1 &= " And POTnA.ActivityID = 'SYS0000003' "
                        End If

                        strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                            "   Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                            "   Inner Join POTnA on POTnA.POItemDtlRowID = POItemDtl.pRowID " & _
                            "   Where POItemHdr.POID = POHdr.pRowID "
                        If Trim(arrParamString(2)) <> "" Then strSql &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " "
                        If Trim(arrParamString(3)) <> "" Then strSql &= " And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                        strSql &= "       " & strValue1 & " ) "

                    Case Else       ' ALL
                        ' DO Nothing
                End Select
            End If
            ' -- End - Period ----------------------------------------

            ' -- Order Type ------------------------------------------
            If Val(arrParamString(25)) > 0 Then strSql &= " and POHdr.OrderType = " & (Val(arrParamString(25)) - 1) & " "
            ' -- End - Order Type ------------------------------------

            ' -- Order Status ----------------------------------------
            strValue = ""
            Select Case Val(arrParamString(26))
                Case 0                  ' 0 - Open or On Hold
                    strValue &= " And Convert(int,POHdr.Status) in (0,20,70) And Convert(int,POIH.Status) in (0,20)  "
                Case 11                  ' 11 - Open Only
                    strValue &= " And Convert(int,POHdr.Status) in (0,70) And Convert(int,POIH.Status) in (0)  "
                Case 20                 ' 20 - Hold
                    strValue &= " And ( ( Convert(int,POHdr.Status) in (20) And ISNULL(POIH.Status,0) in (0,20) ) Or ( Convert(int,POHdr.Status) in (0,20,70) And ISNULL(POIH.Status,0) = 20) ) "
                Case 10                 ' 10 - Pending to Approve
                    If IsPOApprovalEnabled Then strValue &= " And ( Convert(int,POHdr.Status) in (0) And ISNULL(POIH.Status,0) in (0,20) ) "
                Case 70                 ' 70 - Approved
                    If IsPOApprovalEnabled Then strValue &= " And ( Convert(int,POHdr.Status) in (70) And ISNULL(POIH.Status,0) in (0,20) ) "

                Case 50                  ' 50 - Cancelled
                    strValue &= " And ((POHdr.Status = '50' And ISNULL(POIH.Status,0) <> 65) Or ISNULL(POIH.Status,0) = 50) "
                Case 65                  ' 65 - Closed
                    strValue &= " And ( (POHdr.Status = '65' And ISNULL(POIH.Status,0) <> 50) Or ISNULL(POIH.Status,0) = 65) "

                Case 95                  ' 95 - Open POos
                    strValue &= " And Convert(int,POHdr.Status) in (0) "
                Case 96                  ' 96 - Not Cancelled
                    strValue &= " And Convert(int,POHdr.Status) not in (50) AND ISNULL(POIH.Status,0) not in (50) "
                Case 97                  ' 97 - Balance to Ship
                    strValue &= " And Convert(int,POHdr.Status) in (0,20,70) AND ISNULL(POIH.Status,0) in (0,20) AND ISNULL(POIH.Qty,0) > ISNULL(POIH.ShippedQty,0) "
                Case 98                  ' 98 - Business (Open, Shipped, Hold), i.e., Shipped + Balance to Ship > 0
                    strValue &= " And ( ISNULL(POIH.ShippedQty,0) > 0 " & _
                        "                   Or ( " & _
                        "                           Convert(int,POHdr.Status) in (0,20,70) And ISNULL(POIH.Status,0) in (0,20) " & _
                        "                               And ISNULL(POIH.Qty,0) >= ISNULL(POIH.ShippedQty,0) " & _
                        "                       ) " & _
                        "           ) "

                Case Else       ' ALL
                    ' DO Nothing
            End Select
            If Trim(strValue) <> "" Then
                strSql &= " And POHdr.pRowID in (Select POIH.POID From POItemHdr POIH " & _
                    "                       Where POIH.POID = POHdr.pRowID " & Trim(strValue) & " ) "
            End If
            ' -- End - Order Status ----------------------------------

            ' -- Order Action ----------------------------------------
            Select Case Val(arrParamString(27))
                Case 81, 82                 ' 81 - PI Not Sent; 82 - PI Sent
                    strSql &= " And POHdr.PISentOn is " & IIf(Val(arrParamString(27)) = 82, "not", "") & " Null "
                Case 86, 87                 ' 86 - LC not Received; 87 - LC Received
                    strSql &= " And POHdr.LCReceivedOn is " & IIf(Val(arrParamString(27)) = 87, "not", "") & " Null "
                Case 85                     ' 85 - PI Sent, but LC not Received
                    strSql &= " AND ISNULL(POHdr.LCNotRequired,0) < 1 AND POHdr.PISentOn IS NOT NULL AND POHdr.LCReceivedOn IS NULL "

                Case 80        ' 80 - Less Shipment Days Allowed
                    strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                        "   Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                        "   INNER JOIN ItemMst I2 on I2.pRowID = POItemDtl.ItemID " & _
                        "   INNER join GenMst GenProd On GenProd.pGenRowID = I2.ProdID " & _
                        "   INNER Join TnAMasterRoute TnAMst on TnAMst.pRowID = ISNULL(I2.TnAID,ISNULL(Cust.WorkFlowID,GenProd.ChrVal2)) " & _
                        "   Where POItemHdr.POID = POHdr.pRowID " & _
                        "      AND ISNULL(DateDiff(d, POItemDtl.StartDt, POItemDtl.EndDt),0) > 0 AND ISNULL(DateDiff(d, POItemDtl.StartDt, POItemDtl.EndDt),0) < ISNULL(TnAMst.CalenderDays,0) " & _
                        "   ) "

                Case 44                  ' 44 - POs not Confirmed
                    strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                        " Where POItemHdr.POID = POHdr.pRowID And POItemHdr.ConfirmDelDt is Null ) "

                Case 41, 42              ' 41 - T & A not made; 42 - Me as Owner
                    strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                        "   Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                        "   Where POItemHdr.POID = POHdr.pRowID And POItemHdr.Status in (0,20) " & _
                        "       And POItemDtl.pRowID not in (Select POTnA.POItemDtlRowID From POTnA " & _
                        "                   Where POTnA.POItemDtlRowID = POItemDtl.pRowID) " & _
                        "   ) "
                    If Val(arrParamString(27)) = 42 Then strSql &= " And " & POFxn.GetUserInPOTeamCount(Val(CommonFxn.Company.Company.Item("POTnAOwner"))) & " > 0 "

                Case 36, 37              ' 36 - T&A is planned beyond End Date; 37 - T&A is planned beyond Latest Delivery Date
                    strValue = IIf(Val(arrParamString(27)) = 37, "ISNULL(POItemHdr.ExtendedDt, POItemHdr.ConfirmDelDt)", "POItemDtl.EndDt")
                    strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POTnA " & _
                        "   INNER JOIN POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
                        "   INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                        "   Where POItemHdr.POID = POHdr.pRowID And POItemHdr.Status in (0,20) " & _
                        "      AND POTnA.PlanDt is not null AND DATEDIFF(dd, " & strValue & ", POTnA.PlanDt) > 0 " & _
                        "   ) "

                Case 46, 47              ' 46 - POs having Material missing; 47 -POs having Less Material defined
                    strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                        "   Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                        "   Inner Join ItemMst I1 on I1.PRowID = POItemDtl.ItemID " & _
                        "   Inner Join GenMst GenProd on GenProd.pGenRowID = I1.ProdID " & _
                        "   Where POItemHdr.POID = POHdr.pRowID And POItemHdr.Status in (0,20) " & _
                        "       And (Select Count(*) From ItemCostsheet itmBOM Where itmBOM.ItemID = I1.pRowID And itmBOM.ComponentType = 1) " & _
                        "            < " & IIf(Val(arrParamString(27)) = 47, "ISNULL(GenProd.numVal5,0)", "1") & " " & _
                        "   ) "

                Case 88                         ' 88 - PO Received after Work has started for the Item
                    strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemDtl " & _
                        "   Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                        "   Where POItemDtl.ItemID IN ( " & _
                        "           			Select POItemDtlOther.ItemID " & _
                        "           			From POTnA POTnAOther " & _
                        "           			Inner Join POItemDtl POItemDtlOther on POItemDtlOther.pRowID = POTnAOther.POItemDtlRowID " & _
                        "           			Inner Join POItemHdr POItemHdrOther on POItemHdrOther.pRowID = POItemDtlOther.POItemHdrID " & _
                        "           			Inner Join POHdr POHdrOther on POHdrOther.pRowID = POItemHdrOther.POID " & _
                        "                               Where ISNULL(POTnAOther.ActualDt, POTnAOther.StartActualDt) Is Not null " & _
                        "           				AND DATEDIFF(dd, ISNULL(POTnAOther.ActualDt,POTnAOther.StartActualDt), POHdr.recAddDt) > 0 " & _
                        "           				And POItemDtlOther.ItemID = POItemDtl.ItemID " & _
                        "           				And ISNULL(POHdrOther.CustomerID,'') = ISNULL(POHdr.CustomerID,'') " & _
                        "           				And ISNULL(POHdrOther.VendorID,'') = ISNULL(POHdr.VendorID,'') " & _
                        "           				And ISNULL(POHdrOther.SeasonID,'') = ISNULL(POHdr.SeasonID,'') " & _
                        "           				AND POHdrOther.pRowID <> POHdr.pRowID " & _
                        "           ) " & _
                        "   ) "

                Case 31, 32                     ' 31 - Comments Unread, 32- Have Comments
                    strCommentView = " Select cp1.pRowID, cp1.ContextType, cp1.ContextID " & _
                        " From Comment cp1 " & _
                        " Where cp1.ContextType = '51' " & _
                        " UNION " & _
                        " Select cp2.pRowID, cp2.ContextType, POItemHdr.POID as ContextID " & _
                        " From Comment cp2 " & _
                        " Inner Join POItemHdr on POItemHdr.pRowID = cp2.ContextID " & _
                        " Where cp2.ContextType = '52' " & _
                        " UNION " & _
                        " Select cp3.pRowID, cp3.ContextType, POItemHdr.POID as ContextID " & _
                        " From Comment cp3 " & _
                        " Inner Join POTnA on POTnA.pRowID = cp3.ContextID " & _
                        " Inner Join POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
                        " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                        " Where cp3.ContextType = '41' "

                    strSql &= " And (Select Count(*) from (" & strCommentView & ") c1 " & _
                        "               Where c1.ContextID = POHdr.pRowID "
                    If Val(arrParamString(27)) = 31 Then
                        strSql &= " /* Comment Not Read by User */ " & _
                            " And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
                            "                           Where cl1.CommentHdrID = c1.pRowID " & _
                            "                               And cl1.recUser = '" & CommonFxn.User.ID & "') " & _
                            " /* Comment have No Attention or Me as Attention */ " & _
                            " And ( " & _
                            " 	        ( c1.pRowID not in (Select ca1.CommentID From CommentAttention ca1 Where ca1.CommentID = c1.pRowID) ) " & _
                            "       OR " & _
                            " 	        ( c1.pRowID in (Select ca1.CommentID From CommentAttention ca1 Where ca1.CommentID = c1.pRowID And ca1.UserID = '" & CommonFxn.User.ID & "') ) " & _
                            "      ) "
                    End If
                    strSql &= "           ) > 0 "

                Case 51, 52, 53, 56                     ' 50 - Any Activity; 51 - Inline; 52 - Mid; 53 - Final; 56 - Activity Not done
                    If InStr("--31--51--", Val(arrParamString(27))) > 0 Then
                        strValue1 = " And POTnA.ActivityID = 'SYS0000001' "
                    ElseIf InStr("--32--52--", Val(arrParamString(27))) > 0 Then
                        strValue1 = " And POTnA.ActivityID = 'SYS0000002' "
                    ElseIf InStr("--33--53--", Val(arrParamString(27))) > 0 Then
                        strValue1 = " And POTnA.ActivityID = 'SYS0000003' "
                    Else
                        strValue1 = FrontObject.GetMultiSelectionHelp("POTnA.ActivityID", arrParamString(111))
                    End If

                    strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                        "   Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                        "   Inner Join POTnA on POTnA.POItemDtlRowID = POItemDtl.pRowID " & _
                        "   Where POItemHdr.POID = POHdr.pRowID " & _
                        "       And POTnA.ActualDt is null " & _
                        "       " & strValue1 & " " & _
                        "   ) "
                Case 60                                ' 60 - PO Ready for Invoicing
                    strSql &= " And POHdr.pRowID in (Select tbl.POID " & _
                        "           From (" & POFxn.GetShippablePOView(False, True) & ") tbl " & _
                        "           Where  tbl.POID = POHdr.pRowID) "
                Case 61, 62, 63, 66                    ' 61 - Invoice not made; 62 - Invoice made, but MR Approval pending; 63 - Invoice not Ready; 66 - Invoice Ready, but not Loaded
                    strValue = "" : strValue1 = ""
                    If Val(arrParamString(27)) = 62 Then            ' 62 - Invoice made, but MR Approval pending
                        strValue = " And inv.MRApproval is null "
                    ElseIf Val(arrParamString(27)) = 63 Then        ' 63 - Invoice not Ready
                        strValue = " And invH.Status <> '20' "
                    ElseIf Val(arrParamString(27)) = 66 Then        ' 66 - Invoice Ready, but not Loaded 
                        strValue = " And invH.Status = '20' And invH.AWBNo is null "
                    End If
                    strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                        "               Where POItemHdr.POID = POHdr.pRowID " & _
                        "                   And POItemHdr.pRowID " & IIf(Val(arrParamString(27)) = 61, "not", "") & " in " & _
                        "                       ( Select inv.POItemHdrID From InvoicePODtl inv " & _
                        "                               Inner Join InvoiceHdr invH on invH.pRowID = inv.InvHdrID And InvH.Status <> '50' " & _
                        "                               Where inv.POItemHdrID = POItemHdr.pRowID " & strValue & " ) " & _
                        "           ) "

                Case 81, 82, 83                    ' 81 - Goods not received; 82 - Goods received, but QC pending; 83 - Goods received and QC done

                Case 71, 79             ' 71 - Invoice Loaded, but not Shipped; 79 - Invoice Shipped
                    strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                        "               Where POItemHdr.POID = POHdr.pRowID " & _
                        "                   And POItemHdr.pRowID in " & _
                        "                       ( Select inv.POItemHdrID From InvoicePODtl inv " & _
                        "                               Inner Join InvoiceHdr invH on invH.pRowID = inv.InvHdrID And InvH.Status = '20' " & _
                        "                               Inner Join VesselAWBDtl awb on awb.pRowID = invH.AWBNo " & _
                        "                               Inner Join VesselHeader vsl on vsl.pRowID = awb.VesselHdrID " & _
                        "                               Where inv.POItemHdrID = POItemHdr.pRowID " & _
                        "                                   And vsl.ActETD is " & IIf(Val(arrParamString(27)) = 79, "not", "") & " null  ) " & _
                        "           ) "

                Case 78        ' 78 - Intial Consolidation not done
                    strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                        "   Where POItemHdr.POID = POHdr.pRowID " & _
                        "       And POItemHdr.pRowID not in (Select vslItm.POItemHdrRowID From VesselPOItemDtl vslItm " & _
                        "                   Where vslItm.POItemHdrRowID = POItemHdr.pRowID) " & _
                        "   ) "

                Case 90, 91, 92, 93, 94, 95        ' T & A Can Not Generate (90 - All; 91 - Team(s) is missing; 92 - ConfirmDelDt is missing; 93 - ExFactory is missing; 94 - Production Route is missing; 95 - Material is missing )
                    strSql &= " AND POHdr.pRowID IN (SELECT POItemHdr.POID FROM POItemDtl " & _
                        "               INNER JOIN POItemHdr ON POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                        "               WHERE POItemHdr.POID = POHdr.pRowID " & _
                        "                   AND ISNULL(dbo.GetPOTnAMessage(POItemDtl.pRowID, " & (Val(arrParamString(27)) - 90) & "),'') <> '' " & _
                        "           ) "
                Case 100        ' MRP not generated
                    strSql &= " and (Select Count(pRowID) from POMRPHdr where poItemDtlID in (Select PoIDtl.pRowID from poItemDtl PoIDtl Inner Join PoItemHdr PoIHdr on PoIHdr.pRowID=PoIDtl.POItemHdrID and PoIHdr.POID=POHdr.pRowID))<1  and POHdr.POTYPE in ('21','26') "
                Case 101        ' MRP generated but pending to verify
                    strSql &= " and (Select Count(MRP.pRowID) from POMRPHdr MRP where MRP.Status in ('00','20')  and MRP.poItemDtlID in (Select PoIDtl.pRowID from poItemDtl PoIDtl Inner Join PoItemHdr PoIHdr on PoIHdr.pRowID=PoIDtl.POItemHdrID and PoIHdr.POID=POHdr.pRowID))>0 and POHdr.POTYPE in ('21','26') "
                Case 102        ' MRP verified but pending to approve
                    strSql &= " and (Select Count(MRP.pRowID) from POMRPHdr MRP where MRP.Status='75'  and MRP.poItemDtlID in (Select PoIDtl.pRowID from poItemDtl PoIDtl Inner Join PoItemHdr PoIHdr on PoIHdr.pRowID=PoIDtl.POItemHdrID and PoIHdr.POID=POHdr.pRowID))>0 and POHdr.POTYPE in ('21','26') "
                Case 103        ' Pending to purchase order for materials (Customer Po wise)
                    strSql &= "  "
                Case 104        ' Pending to allocate material
                    strSql &= " and (Select Count(Mat.pRowID) from POMaterialAllocationDtl Mat where  Mat.poItemDtlID in (Select PoIDtl.pRowID from poItemDtl PoIDtl Inner Join PoItemHdr PoIHdr on PoIHdr.pRowID=PoIDtl.POItemHdrID and PoIHdr.POID=POHdr.pRowID))<1 "
                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - Order Status ----------------------------------

            ' -- Color Code ------------------------------------------
            If Val(arrParamString(28)) > 0 Then
                strSql &= " And POHdr.ColorID = " & (Val(arrParamString(28)) - 1) & " "
            End If
            ' -- End - Color Code ------------------------------------

            ' -- PO Level --------------------------------------------
            If Trim(arrParamString(29)) <> "" Then
                strSql &= " And POHdr.POLevelID = '" & Trim(arrParamString(29)) & "' "
            End If
            ' -- End - PO Level --------------------------------------

            ' -- Item - New / Repeat ---------------------------------
            If Val(arrParamString(31)) > 0 Then
                strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                    "   Where POItemHdr.POID = POHdr.pRowID " & _
                    "       And (Case When POItemHdr.ItemRepeat is not null Then POItemHdr.ItemRepeat Else dbo.IsSKURepeat(POItemHdr.pRowID) End) " & IIf(Val(arrParamString(31)) = 1, " < 1", " > 0") & " ) "
            End If
            ' -- End - Item - New / Repeat ---------------------------

            ' -- Item Visibility -------------------------------------
            If Val(arrParamString(33)) > 0 Then
                strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                    "   Where POItemHdr.POID = POHdr.pRowID " & _
                    "       And POItemHdr.HotStatus = " & (Val(arrParamString(33)) - 1) & " ) "
            End If
            ' -- End - Item Visibility -------------------------------

            ' -- Search ----------------------------------------------
            If Trim(arrParamString(46)) <> "" Then
                strValue = Trim(arrParamString(46))
                Select Case Val(arrParamString(30))
                    Case 11             ' 11 - PO
                        strSql &= " And (" & _
                            "  POHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                            " Or POHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.FileNumber like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenSea.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenSea.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenC.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenP.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenP.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenPay.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenPay.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenS.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenS.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(um.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "

                    Case 12             ' 12 - Customer
                        strSql &= " And (ISNULL(Cust.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(AssoBuy.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(GenDept.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "

                    Case 13             ' 13 - Vendor
                        strSql &= " And (ISNULL(Ven.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(Mer.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "

                    Case 14             ' 14 - Team
                        strSql &= " And (ISNULL(Team.TeamDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(teamCo.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(umMR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(umQR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(umLR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(umQPA.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "

                    Case 16             ' 16 - Company
                        strSql &= " And (ISNULL(Co.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%') "

                    Case 21             ' 21 - Item
                        strSql &= " And (POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                            "           Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                            "           Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                            "           Inner Join GenMst gdP on gdP.pGenRowID = itm.ProdID " & _
                            "           Inner Join GenMst gdSC on gdSC.pGenRowID = gdP.chrVal3 " & _
                            "           Inner Join GenMst gdC on gdC.pGenRowID = gdSC.chrVal1 " & _
                            "           Left join GenMst gdHdrClr On gdHdrClr.pGenRowID = POItemHdr.ColorID And gdHdrClr.GenID = '010' " & _
                            "           Left join GenMst gdDtlClr On gdDtlClr.pGenRowID = POItemDtl.ColorID And gdDtlClr.GenID = '010' " & _
                            "           Where POItemHdr.POID = POHdr.pRowID " & _
                            "               And ( POItemHdr.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or POItemHdr.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or POItemHdr.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or POItemHdr.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or POItemHdr.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or POItemHdr.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or itm.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or itm.ItemNo like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                            "                   Or itm.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or ISNULL(gdHdrClr.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or ISNULL(gdDtlClr.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or ISNULL(gdP.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or ISNULL(gdSC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or ISNULL(gdC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or itm.IntroCode like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or itm.IntroCode2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or itm.ItemBriefDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   ) " & _
                            "       ) " & _
                            "   ) "
                    Case 22             ' 22 - Voyage
                        strSql &= " And (POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                            "           Inner Join GenMst GenShipM on GenShipM.pGenRowID = POItemHdr.ShipModeID " & _
                            "           Inner Join GenMst GenPortL on GenPortL.pGenRowID = POItemHdr.PortOfLoadingID " & _
                            "           Inner Join GenMst GenPortD on GenPortD.pGenRowID = POItemHdr.PortOfDischargeID " & _
                            "           Where POItemHdr.POID = POHdr.pRowID " & _
                            "               And ( POItemHdr.Destination like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or ISNULL(GenShipM.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or ISNULL(GenShipM.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or ISNULL(GenPortL.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or ISNULL(GenPortL.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or ISNULL(GenPortD.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   Or ISNULL(GenPortD.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "                   ) " & _
                            "       ) " & _
                            "   ) "

                    Case Else           ' ALL
                        ' DO Nothing
                End Select
            End If
            ' -- End - Search ----------------------------------------

            ' -- PO Search -------------------------------------------
            If Trim(arrParamString(47)) <> "" Then
                strValue = Trim(arrParamString(47))
                strSql &= " And (POHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or POHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                    " Or POHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or POHdr.FileNumber like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " ) "
            End If
            ' -- End - PO Search -------------------------------------

            ' -- Item Search -----------------------------------------
            If Trim(arrParamString(48)) <> "" Then
                strValue = Trim(arrParamString(48))
                strSql &= " And POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                    "           Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                    "           Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                    "           Inner Join GenMst gdP on gdP.pGenRowID = itm.ProdID " & _
                    "           Inner Join GenMst gdSC on gdSC.pGenRowID = gdP.chrVal3 " & _
                    "           Inner Join GenMst gdC on gdC.pGenRowID = gdSC.chrVal1 " & _
                    "           Left join GenMst gdHdrClr On gdHdrClr.pGenRowID = POItemHdr.ColorID And gdHdrClr.GenID = '010' " & _
                    "           Left join GenMst gdDtlClr On gdDtlClr.pGenRowID = POItemDtl.ColorID And gdDtlClr.GenID = '010' " & _
                    "           Where POItemHdr.POID = POHdr.pRowID " & _
                    "               And ( POItemHdr.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   Or POItemHdr.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   Or POItemHdr.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   Or POItemHdr.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   Or POItemHdr.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   Or POItemHdr.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   Or itm.IntroCode like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   Or itm.IntroCode2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   Or itm.ItemBriefDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   Or itm.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   Or itm.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "                   Or itm.ItemNo like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                    "                   ) " & _
                    "       ) "
            End If
            ' -- End - Item Search -----------------------------------

            ' -- Selection Criteria ----------------------------------
            ' Customer; Buyer; Department; Customer Country
            If Val(strPOTypes) = 900012 Then            ' Company; ____; ____; ____
                strSql &= FrontObject.GetMultiSelectionHelp("POHdr.CompanyID", Trim(arrParamString(81)))
            Else                                        ' Customer; Buyer; Department; Customer Country
                strSql &= FrontObject.GetMultiSelectionHelp("POHdr.CustomerID", Trim(arrParamString(81)))
                strSql &= FrontObject.GetMultiSelectionHelp("POHdr.BuyerID", Trim(arrParamString(83)))
                strSql &= FrontObject.GetMultiSelectionHelp("POHdr.DeptID", Trim(arrParamString(84)))
                strSql &= FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(85)), "POHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
                    " Where aAddr.AssoID = POHdr.CustomerID And aAddr.AddrType = '01'  ##WHERE## )")
            End If

            ' Vendor; Vendor Contact; Vendor Country; Vendor Zone
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.VendorID", Trim(arrParamString(82)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.MerchID", Trim(arrParamString(86)))
            strSql &= FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(87)), "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
                " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE## )")
            strSql &= FrontObject.GetMultiSelectionHelp("aAddr.ZoneID", Trim(arrParamString(88)), "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
                " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE## )")

            ' Product Category
            strSql &= FrontObject.GetMultiSelectionHelp("gdSC.chrVal1", Trim(arrParamString(89)), "POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                " Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
                " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
                " Where POItemHdr.POID = POHdr.pRowID ##WHERE## )")

            ' Product Sub Category
            strSql &= FrontObject.GetMultiSelectionHelp("gdProd.chrVal3", Trim(arrParamString(90)), "POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                " Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
                " Where POItemHdr.POID = POHdr.pRowID ##WHERE## )")

            ' Product
            strSql &= FrontObject.GetMultiSelectionHelp("itm.ProdID", Trim(arrParamString(91)), "POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                " Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                " Where POItemHdr.POID = POHdr.pRowID ##WHERE## )")

            ' Team; MR; QR; LR; QPA
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.TeamID", Trim(arrParamString(92)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.MRTeam", Trim(arrParamString(93)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.QRID", Trim(arrParamString(94)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.LRID", Trim(arrParamString(95)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.QPAID", Trim(arrParamString(96)))

            ' Season; Currency; Price Term; Payment Term; Shipment Term
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.SeasonID", Trim(arrParamString(97)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.CurrencyID", Trim(arrParamString(98)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.PriceTermID", Trim(arrParamString(99)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.PaymentID", Trim(arrParamString(100)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.ShipmentTerms", Trim(arrParamString(101)))

            ' Base Material Category
            strSql &= FrontObject.GetMultiSelectionHelp("mm.CategoryID", Trim(arrParamString(102)), "POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                " Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                " Inner Join vwItemMstMaterials im on im.ItemID = POItemDtl.ItemID " & _
                " Inner Join MaterialMst mm On mm.pRowID = im.MaterialID " & _
                " Where POItemHdr.POID = POHdr.pRowID ##WHERE## )")

            ' Base Material
            strSql &= FrontObject.GetMultiSelectionHelp("im.MaterialID", Trim(arrParamString(103)), "POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                " Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                " Inner Join vwItemMstMaterials im on im.ItemID = POItemDtl.ItemID " & _
                " Where POItemHdr.POID = POHdr.pRowID ##WHERE## )")

            ' Production Route; Composition; Quota Category, Theme, Size Group
            strJoin = "POHdr.pRowID in (Select POItemHdr.POID From POItemHdr " & _
                " Inner Join POItemDtl on POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
                " Where POItemHdr.POID = POHdr.pRowID  ##WHERE## )"
            strSql &= FrontObject.GetMultiSelectionHelp("itm.TnAID", Trim(arrParamString(104)), strJoin)
            strSql &= FrontObject.GetMultiSelectionHelp("itm.ComposID", Trim(arrParamString(105)), strJoin)
            strSql &= FrontObject.GetMultiSelectionHelp("itm.QCatgID", Trim(arrParamString(106)), strJoin)
            strSql &= FrontObject.GetMultiSelectionHelp("itm.ThemeID", Trim(arrParamString(113)), strJoin)
            strSql &= FrontObject.GetMultiSelectionHelp("ISNULL(POItemHdr.SizeGroupID, itm.SizeGroupID)", Trim(arrParamString(114)), strJoin)

            ' Ship Via; Port of Loading; Port of Discharge
            strJoin = "POHdr.pRowID in (Select POItemHdr.POID From POItemHdr  Where POItemHdr.POID = POHdr.pRowID  ##WHERE## )"
            strSql &= FrontObject.GetMultiSelectionHelp("POItemHdr.ShipModeID", Trim(arrParamString(107)), strJoin)
            strSql &= FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfLoadingID", Trim(arrParamString(108)), strJoin)
            strSql &= FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfDischargeID", Trim(arrParamString(109)), strJoin)

            ' Project Name
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.ProjectName", Trim(arrParamString(110)))

            ' Activity
            strJoin = " POHdr.pRowID in (SELECT POItemHdr.POID FROM POItemHdr" & _
                " INNER JOIN POItemDtl ON POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                " INNER JOIN POTnA ON POTnA.POItemDtlRowID = POItemDtl.pRowID " & _
                " WHERE POItemHdr.POID = POHdr.pRowID ##WHERE##) "
            strSql &= FrontObject.GetMultiSelectionHelp("POTnA.ActivityID", arrParamString(111), strJoin)

            ' Team Co-Ordinator
            strSql &= FrontObject.GetMultiSelectionHelp("Team.CoUserID", arrParamString(112))

            ' Responsibility
            strJoin = " POHdr.pRowID in (SELECT POItemHdr.POID FROM POItemHdr" & _
                " INNER JOIN POItemDtl ON POItemDtl.POItemHdrID = POItemHdr.pRowID " & _
                " INNER JOIN POTnA ON POTnA.POItemDtlRowID = POItemDtl.pRowID " & _
                " INNER JOIN SubTeamHeader res ON res.pRowID = POTnA.SubTeamID " & _
                " WHERE POItemHdr.POID = POHdr.pRowID ##WHERE##) "
            strSql &= FrontObject.GetMultiSelectionHelp("res.HeadUserID", Trim(arrParamString(115)), strJoin)

            ' Season + Part
            strJoin = "POHdr.pRowID in (SELECT PO1.pRowID FROM POHdr PO1 " & _
               " INNER JOIN POItemHdr Hdr1 ON Hdr1.POID = PO1.pRowID " & _
               " INNER JOIN POItemDtl Dtl1 ON Dtl1.POItemHdrID = Hdr1.pRowID " & _
               " Inner Join ItemMst itm on itm.pRowID = POItemDtl.ItemID " & _
               " Where PO1.pRowID = POHdr.pRowID  ##WHERE## )"
            strSql &= FrontObject.GetMultiSelectionHelp("ISNULL(PO1.SeasonID, itm.SeasonID) + ')SI(' + ISNULL(itm.IntroCode2,'')", Trim(arrParamString(116)), strJoin)
            ' -- End - Selection Criteria ----------------------------
            ' == End - Advance Search ======================================================================

            strSql = " WITH ROW_TABLE AS (" & strSql & ") " & _
                "   SELECT *, (SELECT COUNT(*) FROM ROW_TABLE) As TotalRecords " & _
                "   FROM ROW_TABLE " & _
                "   WHERE RowNumber > " & (intSelectedPage * intPageSize) & " " & _
                "       AND RowNumber <= " & ((intSelectedPage + 1) * intPageSize) & " " & _
                "   ORDER BY RowNumber  "

            ' strSql = "select tbl.* from (" & strSql & ") tbl Where tbl.TeamMode >=0 "
            ' strSql &= " Order By POHdr.pRowID Desc"
            ' --------------------------------------------------------
            Dataset = CommonFxn.GetData(strSql)
            If IsNothing(Dataset) OrElse Dataset.Tables.Count < 1 Then Return Nothing
            FillData = Dataset.Tables(0)

            ReDim strImg(Dataset.Tables(0).Rows.Count)
            'gvItemDetail.DataSource = Dataset.Tables(0)
            'gvItemDetail.DataBind()

            ' --- Compute Total Number of Pages ----------------------
            Dim intRemainder As Integer
            intRemainder = 0 : intTotalPages = 1
            If Dataset.Tables(0).Rows.Count > 0 Then intTotalPages = Val(Dataset.Tables(0).Rows(0)("TotalRecords"))
            intTotalPages = System.Math.DivRem(intTotalPages, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' --------------------------------------------------------
        End Function

        Public Sub FillGrid()
            btnSaveTransfer.Visible = False
            '' mnuBulkUpdate.DisplayVisible = False

            If IsNothing(dtDtl) Then Exit Sub
            If dtDtl.Rows.Count < 1 Then Exit Sub

            btnSaveTransfer.Visible = blnApprove And (intPOMode = 2)

            If CommonFxn.User.UserPreferences.Item(strPOView) = 1 And intPOMode = 0 Then       ' Hierarchial View
                FillGridTree()
            Else                                                            ' Classic View
                FillGridList()
            End If
        End Sub

        Private Function GetActivities(Optional ByVal strPOItemDtlRowID As String = "") As DataTable
            Dim strSql As String

            If intActivityColumns > 0 Then
                strSql = "Select GenMst.pGenRowID As ActivityID, GenMst.MainDescr As ActivityDescr, " & _
                    "   MIN(Conf.SeqNO) As SeqNO, MAX(ISNULL(POTnA.pRowID,'')) As POTnARowID," & _
                    "   MIN(POTnA.EstimatedDt) As EstimatedDt, MAX(POTnA.ActualDt) As ActualDt   " & _
                    " From GenMst " & _
                    " Inner Join PoTrackingConfig Conf on Conf.RepID = '045' And Conf.ColumnNo = GenMst.pGenRowID " & _
                    "           And Conf.UserID = '" & CommonFxn.User.ID & "' " & _
                    " Left Join POTnA on POTnA.ActivityID = GenMst.pGenRowID " & _
                    "           And POTnA.POItemDtlRowID = '" & IIf(Trim(strPOItemDtlRowID) = "", "##NONE##", strPOItemDtlRowID) & "' " & _
                    " Where GenMst.GenID = '045' " & _
                    " Group by GenMst.pGenRowID, GenMst.MainDescr " & _
                    " Order by SeqNO, ActivityID "
            Else
                strSql = "Select GenMst.pGenRowID As ActivityID, GenMst.MainDescr As ActivityDescr, " & _
                    "   0 As SeqNO, MAX(ISNULL(POTnA.pRowID,'')) As POTnARowID," & _
                    "   MIN(POTnA.EstimatedDt) As EstimatedDt, MAX(POTnA.ActualDt) As ActualDt   " & _
                    " From GenMst " & _
                    " Left Join POTnA on POTnA.ActivityID = GenMst.pGenRowID " & _
                    "           And POTnA.POItemDtlRowID = '" & IIf(Trim(strPOItemDtlRowID) = "", "##NONE##", strPOItemDtlRowID) & "' " & _
                    " Where GenMst.GenID = '045' And GenMst.pGenRowID Like 'SYS%' " & _
                    " Group by GenMst.pGenRowID, GenMst.MainDescr " & _
                    " Order by SeqNO, ActivityID "
            End If
            Dataset = CommonFxn.GetData(strSql)
            Return Dataset.Tables(0)
        End Function

#Region " Classic View "
        Private Sub FillGridList()
            If Not blnAdvanceMode Then
                Dim strSql, strValue, strValue1, strValue2, strTnAMsg, strAnchorPOEntry, strAnchorPOItem, strPORowID, strSetRowID, strErrorInRelation, strToolTip, strMRPMsg, strAnchorMRP As String
                Dim strPORef, strItemRef, strItemBody, strBlankImg, strCommunityRoot As String
                Dim j, intLoop, intRow, intPOTypeID, intExporterMode, intAct, intPOGenerateTnA, iVal, _
                    intRework, intRework20, intInspReportCount, intShippingCount, intAllCommentCount, intUnreadCommentCount, iCheckbox, lnNewWidth, lnNewHeight As Integer
                Dim blnPORepeat, blnSetRepeat, blnItemWiseSqn As Boolean
                Dim dtActivity As DataTable
                Dim dRow(), dRow0() As DataRow
                Dim blnPO, blnShowCustomer, blnShowVendor, blnShowSeason, blnShowItemBriefDescr, blnShowTheme, blnGenerateTnA As Boolean

                intRework = 0 : intRework20 = 0 : iCheckbox = 0
                blnItemWiseSqn = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~28")) > 0
                'strBlankImg = Server.MapPath("../sysImages/blank.gif")
                'strBlankImg = Convert.ToBase64String(System.IO.File.ReadAllBytes(strBlankImg))
                strCommunityRoot = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot)
                ' -- Parse PO Type --------------------------------------------------------
                blnPO = Val(strPOTypes) = 900012
                intExporterMode = 1
                If Not blnPO Then
                    j = dtDtl.Select("POTypeID < 20 Or (POTypeID > 40 And POTypeID < 50) ").Length  ' Coordination Order
                    intLoop = dtDtl.Select("POTypeID > 20 And POTypeID < 30 ").Length               ' Sales Order
                    If j > 0 And intLoop > 0 Then
                        intExporterMode = 3
                    ElseIf j < 1 And intLoop > 0 Then
                        intExporterMode = 2
                    End If
                End If
                ' -------------------------------------------------------------------------

                intActivityColumns = FrontObject.RetrieveInfo("PoTrackingConfig", "RepID = '045' And UserID = '" & CommonFxn.User.ID & "'", "ISNULL(COUNT(*),0)")
                dtActivity = GetActivities()
                blnShowSeason = blnShowItemBriefDescr = blnShowTheme = False
                blnShowSeason = dtDtl.Select("ISNULL(SeasonDescr,'')<>''").Length > 0

                Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

                ' ---------------- Heading -----------------------------------------------------------------
                Response.Write("<tr>")
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftSilver BorderBottomWhite BorderTopSilver' colspan='" & IIf(intPOMode = 2, IIf(blnPO, 8, 10), 10 + IIf(blnShowSeason, 1, 0)) & "'>PO Details</td>")
                If intPOMode = 2 Then
                    Response.Write("<td nowrap align='right' valign='middle' class='silver Bold XXSmall BorderBottomWhite BorderTopSilver'>")
                    Response.Write("<img style='cursor: pointer'  alt='Help for Error in Relations' onclick='javascript:RelationLegend()' src='../sysImages/question.gif' name='imgHelpIcon' id='imgHelpIcon' />")
                    Response.Write("&nbsp;</td>")
                End If
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderRightWhite BorderBottomWhite BorderTopSilver' colspan='" & IIf(intPOMode = 2, 6, 2) & "'>Team Details</td>")
                Response.Write("<td id='tdItemDescr' name='tdItemDescr' nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderBottomWhite BorderTopSilver' colspan='" & IIf(intPOMode = 2, 6, 9) & "'>Item Details</td>")
                '-------------------------------------------------------------------------------------------

                If intPOMode = 0 Or intPOMode = 2 Then                                       ' PO Nav & Transfer
                    Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderBottomWhite BorderTopSilver' colspan='" & IIf(intPOMode = 2, 4, 7 + IIf(blnMoveTnA, 1, 0)) + IIf(IsMRPEnabled, 1, 0) & "'>Deliveries</td>")
                    '----------------------------------------------------------------------------------------------
                    If intPOMode = 0 And (blnHold Or blnApprove Or blnDelete) Then
                        Response.Write("<td rowspan=2 valign=middle align=center class='silver Bold XXSmall BorderLeftWhite BorderRightSilver BorderTopSilver'>Select")
                        Response.Write("<br /><input type='checkbox' name='chkSelectAll' id='chkSelectAll' value='1' onclick=SetArrayNValueByID('chkSelect','chk',this.checked,'hdCheckBoxCount',true) />")
                        '' Response.Write("<br /><input type='checkbox' name='chkAll' id='chkAll' value='1' onclick='checkAll(document.Form1.chkRemAdd, this.checked)'>")
                        Response.Write("</TD>")
                    End If
                Else
                    Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderBottomWhite BorderTopSilver BorderRightWhite' colspan='1'>Deliveries</td>")
                    If intPOMode = 1 And dtActivity.Rows.Count > 0 Then     ' PO Track
                        Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightSilver BorderBottomWhite BorderTopSilver' colspan='" & dtActivity.Rows.Count & "'>")
                        Response.Write("<a class='AncHomePage' href='javascript:AddActivity()'>&nbsp;T &amp; A&nbsp;</a>")
                        Response.Write("</td>")
                    End If
                End If
                Response.Write("</tr>")

                Response.Write("<tr>")
                Response.Write("<td align='center' valign='middle' colspan='" & (4 + IIf(intPOMode = 2, 0, 1)) & "' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall'>&nbsp;</td>")
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>" & strCaptionBuyerPO & " No.</td>")

                ' Temporary PO No.
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>")
                Response.Write("<input type='hidden' name='hdPORowID' id='hdPORowID' value=''>")
                Response.Write("<input type='hidden' name='hdPOTeamMode' id='hdPOTeamMode' value=''>")
                Response.Write("<input type='hidden' name='hdPOTypeID' id='hdPOTypeID' value=''>")
                Response.Write(strCaptionTempPONo & "</td>")

                If intPOMode = 2 Then               ' PO Transfer
                    ' Customer
                    Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>")
                    Response.Write("<input type='text' name='txtCustomerDescr' id='txtCustomerDescr' value='' readOnly style='height: 0px; width: 0px' />")
                    Response.Write("<input type='hidden' name='hdCustomerID' id='hdCustomerID' value=''>")
                    Response.Write(IIf(blnPO, "Company", "Customer") & "</td>")

                    If Not blnPO Then
                        ' Customer's Department
                        Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>")
                        Response.Write("<input type='text' name='txtCustomerDeptDescr' id='txtCustomerDeptDescr' value='' readOnly style='height: 0px; width: 0px'>")
                        Response.Write("<input type='hidden' name='hdCustomerDeptID' id='hdCustomerDeptID' value=''>")
                        Response.Write("<input type='text' name='txtCustomerDeptDescr1' id='txtCustomerDeptDescr1' value='' readOnly style='height: 0px; width: 0px'>")
                        Response.Write("<input type='hidden' name='hdCustomerDeptID1' id='hdCustomerDeptID1' value=''>")
                        Response.Write("Department</td>")

                        ' Buyer
                        Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>")
                        Response.Write("<input type='text' name='txtBuyerDescr' id='txtBuyerDescr' value='' readOnly style='height: 0px; width: 0px'>")
                        Response.Write("<input type='hidden' name='hdBuyerID' id='hdBuyerID' value=''>")
                        Response.Write("<input type='hidden' name='hdBuyerID1' id='hdBuyerID1' value=''>")
                        Response.Write("<input type='text' name='txtBuyerDescr1' id='txtBuyerDescr1' value='' readOnly style='height: 0px; width: 0px'>")
                        Response.Write("Buyer</td>")
                    End If

                    ' Vendor
                    Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>")
                    Response.Write("<input type='text' name='txtVendorDescr' id='txtVendorDescr' value='' readOnly style='height: 0px; width: 0px'>")
                    Response.Write("<input type='hidden' name='hdVendorID' id='hdVendorID' value=''>")
                    Response.Write("<input type='hidden' name='hdVendorID1' id='hdVendorID1' value=''>")
                    Response.Write("<input type='text' name='txtVendorDescr1' id='txtVendorDescr1' value='' style='height: 0px; width: 0px' onfocus='javascript:SetALLSubTeamDescr(txtVendorDescr, txtVendorDescr1, hdVendorID, hdVendorID1, hdVendorUsage)'>")
                    Response.Write("<input type='hidden' name='hdVendorUsage' id='hdVendorUsage' value='' />")
                    If intMode > 0 And intExporterMode < 3 Then
                        Response.Write("<a class='AncHomePage XXSmall' href='javascript:OpenHelp(" & IIf(intExporterMode = 2, "791", "209") & "," & Chr(34) & "txtVendorDescr1" & Chr(34) & "," & Chr(34) & "hdVendorID1" & Chr(34) & ",0)'>")
                    End If
                    Response.Write(IIf(intExporterMode = 2, "Company", "Vendor") & "</td>")

                    ' Vendor's Merchandiser
                    Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall'>")
                    Response.Write("<input type='text' name='txtVendMerchDescr' id='txtVendMerchDescr' value='' readOnly style='height: 0px; width: 0px'>")
                    Response.Write("<input type='hidden' name='hdVendMerchID' id='hdVendMerchID' value=''>")
                    Response.Write("<input type='hidden' name='hdVendMerchID1' id='hdVendMerchID1' value=''>")
                    Response.Write("<input type='text' name='txtVendMerchDescr1' id='txtVendMerchDescr1' value='' readOnly style='height: 0px; width: 0px'>")
                    Response.Write("Vendor's<br />Contact<br />Person</td>")

                    ' Team
                    Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderRightWhite'>")
                    Response.Write("<input type='text' name='txtTeamDescr' id='txtTeamDescr' value='' readOnly style='height: 0px; width: 0px'>")
                    Response.Write("<input type='hidden' name='hdTeamID' id='hdTeamID' value=''>")
                    Response.Write("<input type='hidden' name='hdTeamID1' id='hdTeamID1' value=''>")
                    Response.Write("<input type='text' name='txtTeamDescr1' id='txtTeamDescr1' value='' style='height: 0px; width: 0px' onfocus='javascript:SetALLTeamDescr()'>")
                    If intMode > 0 Then
                        Response.Write("<a class='AncHomePage XXSmall' href='javascript:OpenHelp(350," & Chr(34) & "txtTeamDescr1" & Chr(34) & "," & Chr(34) & "hdTeamID1" & Chr(34) & ",0)'>")
                    End If
                    Response.Write("" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "</a></td>")

                    ' Coordinator
                    Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>")
                    Response.Write("<input type='text' name='txtCoordinator' id='txtCoordinator' value='' readOnly style='height: 0px; width: 0px'>")
                    Response.Write("" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")) & "</td>")

                    ' MR
                    Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>")
                    Response.Write("<input type='text' name='txtMRTeamDescr' id='txtMRTeamDescr' value='' readOnly style='height: 0px; width: 0px'>")
                    Response.Write("<input type='hidden' name='hdMRTeamID' id='hdMRTeamID' value=''>")
                    Response.Write("<input type='hidden' name='hdMRTeamID1' id='hdMRTeamID1' value=''>")
                    Response.Write("<input type='text' name='txtMRTeamDescr1' id='txtMRTeamDescr1' value='' style='height: 0px; width: 0px' onfocus='javascript:SetALLSubTeamDescr(txtMRTeamDescr, txtMRTeamDescr1, hdMRTeamID, hdMRTeamID1)'>")
                    If intMode > 0 Then
                        Response.Write("<a class='AncHomePage XXSmall' href='javascript:OpenHelp(248," & Chr(34) & "txtMRTeamDescr1" & Chr(34) & "," & Chr(34) & "hdMRTeamID1" & Chr(34) & ",0)'>")
                    End If
                    Response.Write(Replace(Replace(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01"), " ", "<br />"), "'", "&#39;") & "</a></td>")

                    ' QR
                    Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>")
                    Response.Write("<input type='text' name='txtQRTeamDescr' id='txtQRTeamDescr' value='' readOnly style='height: 0px; width: 0px'>")
                    Response.Write("<input type='hidden' name='hdQRTeamID' id='hdQRTeamID' value=''>")
                    Response.Write("<input type='hidden' name='hdQRTeamID1' id='hdQRTeamID1' value=''>")
                    Response.Write("<input type='text' name='txtQRTeamDescr1' id='txtQRTeamDescr1' value='' style='height: 0px; width: 0px' onfocus='javascript:SetALLSubTeamDescr(txtQRTeamDescr, txtQRTeamDescr1, hdQRTeamID, hdQRTeamID1)'>")
                    '' Response.Write("<input type='text' name='txtQRTeamDescr1' id='txtQRTeamDescr1' value='' style='height: 0px; width: 0px' onfocus='javascript:SetALLSubTeamDescr(txtQRTeamDescr, txtQRTeamDescr1, hdQRTeamID, hdQRTeamID1, hdQRTeamUsage)'>")
                    Response.Write("<input type='hidden' name='hdQRTeamUsage' id='hdQRTeamUsage' value=''>")

                    If intMode > 0 Then
                        Response.Write("<a class='AncHomePage XXSmall' href='javascript:OpenHelp(249," & Chr(34) & "txtQRTeamDescr1" & Chr(34) & "," & Chr(34) & "hdQRTeamID1" & Chr(34) & ",0)'>")
                    End If
                    Response.Write(Replace(Replace(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03"), " ", "<br />"), "'", "&#39;") & "</a></td>")

                    ' LR
                    Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>")
                    Response.Write("<input type='text' name='txtLRTeamDescr' id='txtLRTeamDescr' value='' readOnly style='height: 0px; width: 0px'>")
                    Response.Write("<input type='hidden' name='hdLRTeamID' id='hdLRTeamID' value=''>")
                    Response.Write("<input type='hidden' name='hdLRTeamID1' id='hdLRTeamID1' value=''>")
                    Response.Write("<input type='text' name='txtLRTeamDescr1' id='txtLRTeamDescr1' value='' style='height: 0px; width: 0px' onfocus='javascript:SetALLSubTeamDescr(txtLRTeamDescr, txtLRTeamDescr1, hdLRTeamID, hdLRTeamID1, hdLRTeamUsage)'>")
                    Response.Write("<input type='hidden' name='hdLRTeamUsage' id='hdLRTeamUsage' value=''>")

                    If intMode > 0 Then
                        Response.Write("<a class='AncHomePage XXSmall' href='javascript:OpenHelp(250," & Chr(34) & "txtLRTeamDescr1" & Chr(34) & "," & Chr(34) & "hdLRTeamID1" & Chr(34) & ",0)'>")
                    End If
                    Response.Write(Replace(Replace(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02"), " ", "<br />"), "'", "&#39;") & "</a></td>")

                    ' QPA
                    Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>")
                    Response.Write("<input type='text' name='txtQPATeamDescr' id='txtQPATeamDescr' value='' readOnly style='height: 0px; width: 0px'>")
                    Response.Write("<input type='hidden' name='hdQPATeamID' id='hdQPATeamID' value=''>")
                    Response.Write("<input type='hidden' name='hdQPATeamID1' id='hdQPATeamID1' value=''>")
                    Response.Write("<input type='text' name='txtQPATeamDescr1' id='txtQPATeamDescr1' value='' style='height: 0px; width: 0px' onfocus='javascript:SetALLSubTeamDescr(txtQPATeamDescr, txtQPATeamDescr1, hdQPATeamID, hdQPATeamID1)'>")
                    If intMode > 0 Then
                        Response.Write("<a class='AncHomePage XXSmall' href='javascript:OpenHelp(251," & Chr(34) & "txtQPATeamDescr1" & Chr(34) & "," & Chr(34) & "hdQPATeamID1" & Chr(34) & ",0)'>")
                    End If
                    Response.Write(Replace(Replace(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04"), " ", "<br />"), "'", "&#39;") & "</a></td>")

                Else
                    Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>" & IIf(blnPO, "Company", "Customer") & "</td>")
                    Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>" & IIf(intExporterMode = 2, "Company", "Vendor") & "</td>")
                    If blnShowSeason Then Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall'>Season</td>")
                    Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderRightWhite'>Order<br/>Type</td>")
                    Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>" & Replace(Replace(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01"), " ", "<br />"), "'", "&#39;") & "</td>")
                    Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>" & Replace(Replace(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03"), " ", "<br />"), "'", "&#39;") & "</td>")
                End If

                Response.Write("<td align='center' valign='middle' colspan='4' class='silver BorderRightWhite Bold XXSmall'>&nbsp;</td>")
                Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & Replace("Set " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~11~11")), " ", "<br />") & "</td>")
                Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Order<br />Quantity</td>")
                Response.Write("<td id='extdItemBriefDescr' name='extdItemBriefDescr' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~22")) & "</td>")
                Response.Write("<td id='extdTheme' name='extdTheme' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "</td>")
                If intPOMode <> 2 Then
                    Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & Replace(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~11~11")), " ", "<br />") & "</td>")
                    Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Particulars</td>")
                    Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Quantity<br />per Set</td>")
                End If
                If intPOMode = 1 Then
                    Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Port of<br />Discharge</td>")
                End If
                If intPOMode = 0 Or intPOMode = 2 Then                                       ' PO Nav & Transfer
                    Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Port of<br />Discharge</td>")
                    Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Ship<br />Via</td>")
                    Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & IIf(blnShowCommercialInfo, "22", "23"))) & "</td>")
                    Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "</td>")
                    '--------- MRP Header cell ---------------------------------'
                    If (IsMRPEnabled) Then
                        Response.Write("<td align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>MRP</td>")

                    End If
                    If intPOMode = 0 Then
                        Response.Write("<td colspan='" & (3 + IIf(blnMoveTnA, 1, 0)) & "' align='center' valign='middle' class='silver Bold XXSmall'>T &amp; A")
                        '' Response.Write("<br /><input type='checkbox' name='chkGenerateTnAAll' id='chkGenerateTnAAll' value='1' onclick='checkAll(document.Form1.chkGenerateTnA, this.checked, true)' />")
                        If blnBulkUpdateTnA Then Response.Write("<br /><input type='checkbox' name='chkGenerateTnASelectAll' id='chkGenerateTnASelectAll' value='1'  onclick=SetArrayNValueByID('chkGenerateTnASelect','chk',this.checked,'hdCheckBoxCountGenerateTnA',true) />")
                        Response.Write("</td>")
                    End If


                ElseIf intPOMode = 1 And dtActivity.Rows.Count > 0 Then     ' PO Track
                    For intAct = 0 To dtActivity.Rows.Count - 1
                        Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall " & IIf(intAct = dtActivity.Rows.Count - 1, "BorderRightSilver", "BorderRightWhite") & "'>" & dtActivity.Rows(intAct).Item("ActivityDescr") & "</td>")
                    Next
                End If
                Response.Write("</tr>")
                ' ------------------------------------------------------------------------------------------

                '----------------------------- Columns Value -----------------------------------------------
                strPORowID = "" : strPORef = "" : intRow = 0 : intPOGenerateTnA = 0
                For j = 0 To dtDtl.Rows.Count - 1
                    intPOTypeID = Val(dtDtl.Rows(j).Item("POTypeID"))
                    blnShowCustomer = intPOTypeID < 50
                    blnShowVendor = intPOTypeID < 10 Or intPOTypeID > 40
                    intInspReportCount = 0 : intShippingCount = 0 : strErrorInRelation = ""

                    strItemRef = ""
                    If blnItemWiseSqn Then
                        If blnShowCustomer Then
                            strItemRef = "ISNULL(Hdr.CustomerItemRef,'')"
                        Else
                            strItemRef = "ISNULL(Hdr.VendorItemRef,'')"
                        End If
                        strItemRef = "(CASE WHEN " & strItemRef & " <> '' THEN " & strItemRef & " WHEN ISNULL(Hdr.ItemID,'') = '' THEN ISNULL(Hdr.ItemSet,'') ELSE (CASE WHEN Hdr.SRID is Null then ISNULL(Itm.ItemNo, '') ELSE ISNULL(ItemM.ItemNo,'') END) END), ISNULL(GenMst.MainDescr,''), "
                    End If

                    ' -- Load PO Item Details ------------------------------------------
                    strSql = "Select ISNULL(Hdr.pRowID,'') as pRowID, POHdr.pRowID AS POID, ISNULL(Hdr.ItemID,'') as SetItemID, " & _
                        " ISNULL(Hdr.ItemSet,'') As ItemSet, ISNULL(Hdr.CustomerItemRef,'') As CustomerItemRef, ISNULL(Hdr.CustomerItemRef2,'') As CustomerItemRef2, " & _
                        " ISNULL(Hdr.VendorItemRef,'') As VendorItemRef, ISNULL(Hdr.CustomerItemDescr,'') As CustomerItemDescr, ISNULL(GenCompos.MainDescr,'') As ComposDescr, " & _
                        " ISNULL(Hdr.Qty,0) As Qty, " & _
                        " Hdr.DeliveryDt, Hdr.ConfirmDelDt, Hdr.ShipTargetDt, " & _
                        " Hdr.ExFactory, Hdr.ExtendedDt, Hdr.InStoreDate, Hdr.InDCDate, " & _
                        " ISNULL(Hdr.ExtendedDt,ISNULL(Hdr.ConfirmDelDt,Hdr.DeliveryDt)) As LatestDeliveryDt, " & _
                        " ISNULL(Hdr.ETD,ISNULL(Hdr.ExtendedDt,ISNULL(Hdr.ConfirmDelDt,Hdr.DeliveryDt))) As ETD, " & _
                        " " & _
                        " Hdr.DeliveryDt As TnAGenerate_21_DeliveryDt, " & _
                        " ISNULL(Hdr.ConfirmDelDt,Hdr.DeliveryDt) As TnAGenerate_22_ConfirmDelDt, " & _
                        " ISNULL(Hdr.ShipTargetDt,ISNULL(Hdr.ETD,ISNULL(Hdr.ConfirmDelDt,Hdr.DeliveryDt))) As TnAGenerate_23_ShipTargetDt, " & _
                        " ISNULL(Hdr.ETD,ISNULL(Hdr.ShipTargetDt,ISNULL(Hdr.ConfirmDelDt,Hdr.DeliveryDt))) As TnAGenerate_25_ETD, " & _
                        " ISNULL(Hdr.ExFactory,ISNULL(Hdr.ConfirmDelDt,Hdr.DeliveryDt)) As TnAGenerate_23_ExFactoryDt, " & _
                        " " & _
                        " ISNULL(shp.MainDescr,'') As ShipmentTerm, ISNULL(gdShipVia.MainDescr, '') As ShipVia, " & _
                        " ISNULL(gdLoading.MainDescr, '') as PortofLoading, " & _
                        " ISNULL(gdDischarge.MainDescr, '') as PortofDischarge, ISNULL(Hdr.Destination,'') As Destination, " & _
                        " (Select Count(*) From POItemHdrDeliveryExtension DlyExtn Where DlyExtn.POItemHdrID = Hdr.pRowID) As NoOfExtension, " & _
                        " (Select Count(*) from Enclosures e1 Where e1.ContextType = '52' And e1.ContextID = Hdr.pRowID) As EnclCount, " & _
                        " (Select Count(*) from Enclosures e2 Where e2.ContextType = '52' And e2.ContextID = Hdr.pRowID And e2.IsMandatory = 1) As MandEnclCount, " & _
                        " 0 as RemoveFlag, " & _
                        " SetItemNo = (Case When Hdr.SRID is Null then ISNULL(Itm.ItemNo, '') Else ISNULL(ItemM.ItemNo,'') End), " & _
                        " ISNULL(Itm.ProdID, '') as ProdID, ISNULL(Itm.TnAID, '') as SetTnaID, " & _
                        " ISNULL(Dtl.pRowID,'') as DtlRowID, ISNULL(Dtl.ItemID,'') as SubItemID,  " & _
                        " ISNULL(Dtl.QtySet,0) as QtySet, " & _
                        " ItemNo = (Case When Hdr.SRID is Null then ISNULL(DtlItm.ItemNo,'') Else ISNULL(ItemM.ItemNo,'') End),  " & _
                        " ISNULL(Itm.ProdID, '') as ProdID, ISNULL(DtlItm.TnAID,ISNULL(cust.WorkFlowID,ISNULL(gdProd.ChrVal2,''))) as TnaID, " & _
                        " ISNULL(Dtl.QCQty, 0) as QCQty, Dtl.StartDt, Dtl.EndDt, ISNULL(Hdr.Status,0) as Status, " & _
                        " Particulars = (Case When Hdr.SRID is Null then ISNULL(DtlItm.ItemDescr,'') Else ISNULL(SmplR.ItemDescr,'') End), " & _
                        " ISNULL(DtlItm.ImageName,'') As ItemImageName, " & _
                        " ISNULL(Hdr.ColorID,'') As SetColorID, ISNULL(GenMst.MainDescr,'') As ColorDescr, " & _
                        " ISNULL(Dtl.ColorID,'') As SubColorID, ISNULL(genClr.MainDescr,'') As ColorDescrDtl, " & _
                        " ISNULL(Hdr.POItemCancelReasonID, '') as POItemCancelReasonID, " & _
                        " ISNULL(gdCancelReason.MainDescr, ISNULL(Hdr.POItemCancelReasonDescr,'')) as POItemCancelReasonDescr, " & _
                        " ISNULL(Hdr.HotStatus,0) As HotStatus, " & _
                        " ISNULL(DtlItm.BaseMatID,'') As BaseMatID, ISNULL(mm.ItemDescr,'') As BaseMatDescr, " & _
                        " ISNULL(Itm.ItemBriefDescr,'') As ItemBriefDescr, ISNULL(genTheme.MainDescr,'') As Theme, ISNULL(GenSeason.MainDescr, '') as SeasonDescr, " & _
                        " [dbo].[POTnAWorkStatusEx](Dtl.pRowID,0) As TnAWorkStarted, " & _
                        " ISNULL(dbo.GetPOTnAMessage(Dtl.pRowID, 0),'') As POTnAMessage,ISNULL(dbo.GetPOMRPMessage(Dtl.pRowID),'') As POMRPMessage " & _
                        " From POHdr " & _
                        " Left Join POItemHdr Hdr on POHdr.pRowID = Hdr.POID " & _
                        " Left Join AssoHeader cust on cust.pRowID = POHdr.CustomerID " & _
                        " Left Join ItemMst Itm On Itm.pRowID = Hdr.ItemID  " & _
                        " Left Join POItemDtl Dtl  On Dtl.POItemHdrID = Hdr.pRowID " & _
                        " Left Join ItemMst DtlItm On DtlItm.pRowID = Dtl.ItemID  " & _
                        " Left join gdProduct gdProd On gdProd.pGenRowID = DtlItm.ProdID " & _
                        " Left outer join vwMaterialMst mm On mm.pRowID = DtlItm.BaseMatID " & _
                        " Left Join SampleRqstHdr SmplR on SmplR.pRowID = Hdr.SRID " & _
                        " Left Join ItemMst ItemM on ItemM.pRowID = SmplR.ItemID " & _
                        " Left join gdProduct gdProduct On gdProduct.pGenRowID = Itm.ProdID " & _
                        " Left Join GenMst shp On shp.pGenRowID = POHdr.ShipmentTerms " & _
                        " Left join GenMst gdShipVia On gdShipVia.pGenRowID = Hdr.ShipModeID " & _
                        " Left Join GenMst gdLoading On gdLoading.pGenRowID = Hdr.PortofLoadingID " & _
                        " Left Join GenMst gdDischarge On gdDischarge.pGenRowID = Hdr.PortofDischargeID " & _
                        " Left join GenMst gdUnitID On gdUnitID.pGenRowID = Hdr.UnitID  " & _
                        " Left join GenMst On GenMst.pGenRowID = Hdr.ColorID And GenMst.GenID = '010' " & _
                        " Left join GenMst genClr On genClr.pGenRowID = Dtl.ColorID And genClr.GenID = '010' " & _
                        " Left Join GenMst gdCancelReason On gdCancelReason.GenID = '345' And gdCancelReason.pGenRowID = Hdr.POItemCancelReasonID " & _
                        " Left join GenMst genTheme On genTheme.pGenRowID = Itm.ThemeID And genTheme.GenID = '007' " & _
                        " Left Join GenMst GenSeason On GenSeason.pGenRowID = Itm.SeasonID " & _
                        " Left Join GenMst GenCompos On GenCompos.pGenRowID = Itm.ComposID " & _
                        " Where POHdr.pRowID = '" & dtDtl.Rows(j).Item("pRowID") & "' "
                    ' -- Order Action ----------------------------------------
                    Select Case Val(arrParamString(27))
                        '============================ Added By Vinay Rai for MRP Action =================================================  
                        Case 100        ' MRP not generated
                            strSql &= " and (Select Count(pRowID) from POMRPHdr where poItemDtlID=Dtl.pRowID)<1 "
                        Case 101        ' MRP generated but pending to verify
                            strSql &= " and (Select Count(MRP.pRowID) from POMRPHdr MRP where MRP.poItemDtlID=Dtl.pRowID and MRP.Status in ('00','20'))>0 "
                        Case 102        ' MRP verified but pending to approve
                            strSql &= " and (Select Count(MRP.pRowID) from POMRPHdr MRP where MRP.poItemDtlID=Dtl.pRowID and MRP.Status ='75')>0 "
                        Case 103        ' Pending to purchase order for materials (Customer Po wise)
                            strSql &= "  "
                        Case 104        ' Pending to allocate material
                            strSql &= " and (Select Count(Mat.pRowID) from POMaterialAllocationDtl Mat where  Mat.poItemDtlID =Dtl.pRowID)<1 "
                        Case Else       ' ALL
                            ' DO Nothing
                    End Select
                            '============================ End Of MRP Action ====================================================================
                        
                    ' -- End - Order Action ----------------------------------
                    strSql &= " ORDER BY " & strItemRef & " Hdr.pRowID "
                    ' ------------------------------------------------------------------

                    ' -- Load PO Usage -------------------------------------------------
                    If intPOMode = 2 Then
                        ' PO Usage in Inspection Report
                        strSql &= "         " & Chr(253) & "            " & _
                            " Select Count(*) As Cnt From QRPOItemDtl QRItem " & _
                            " Inner Join POItemDtl on POItemDtl.pRowID = QRItem.POItemDtlRowID " & _
                            " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                            " Where POItemHdr.POID = '" & dtDtl.Rows(j).Item("pRowID") & "' "
                        ' Load PO Usage in Invoice & Initial Consolidation
                        strSql &= "         " & Chr(253) & "            " & _
                            " Select Sum(cnt) As Cnt From (Select Count(*) As Cnt From VesselPOItemDtl VesselPO " & _
                            " Inner Join POItemHdr on POItemHdr.pRowID = VesselPO.POItemHdrRowID " & _
                            " Where POItemHdr.POID = '" & dtDtl.Rows(j).Item("pRowID") & "' " & _
                            "               UNION                " & _
                            " Select Count(*) As Cnt From InvoicePODtl InvoicePO " & _
                            " Inner Join POItemHdr on POItemHdr.pRowID = InvoicePO.POItemHdrID " & _
                            " Where POItemHdr.POID = '" & dtDtl.Rows(j).Item("pRowID") & "') tbl "
                    End If
                    ' ------------------------------------------------------------------
                   

                    Dataset = CommonFxn.GetData(strSql)
                    dtItem = Dataset.Tables(0)

                    If Dataset.Tables.Count > 1 Then
                        intInspReportCount = Dataset.Tables(1).Rows(0).Item("Cnt")
                        intShippingCount = Dataset.Tables(2).Rows(0).Item("Cnt")
                        strErrorInRelation = CheckTeamRelation(dtDtl.Rows(j).Item("TeamID"), dtDtl.Rows(j).Item("MRTeam"), dtDtl.Rows(j).Item("LRID"), dtDtl.Rows(j).Item("QRID"), dtDtl.Rows(j).Item("QPAID"), dtDtl.Rows(j).Item("CustomerID"), dtDtl.Rows(j).Item("VendorID"), dtDtl.Rows(j).Item("CustomerDepartmentID"), dtDtl.Rows(j).Item("MerchendiserID"), intPOTypeID)
                    End If

                    strPORef = IIf(Trim(dtDtl.Rows(j).Item("BuyerPONo")) <> "", Trim(dtDtl.Rows(j).Item("BuyerPONo")), IIf(Trim(dtDtl.Rows(j).Item("IIPONo")) <> "", Trim(dtDtl.Rows(j).Item("IIPONo")), FrontObject.removeZeros(Trim(dtDtl.Rows(j).Item("pRowID")), 3)))

                    strSetRowID = "" : strItemRef = "" : strItemBody = ""
                    For intLoop = 0 To Math.Max(1, dtItem.Rows.Count) - 1
                        blnPORepeat = dtDtl.Rows(j).Item("pRowID") = Trim(strPORowID)
                        blnSetRepeat = dtItem.Rows(intLoop).Item("pRowID") = Trim(strSetRowID)
                        dRow = dtItem.Select("pRowID = '" & dtItem.Rows(intLoop).Item("pRowID") & "' ")

                        strAnchorPOEntry = "javascript:CallForm(" & Chr(34) & "BPO" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & ", " & Chr(34) & IIf(intPOTypeID > 50, "302015000", "301015000") & Chr(34) & ")"

                        If Trim(dtItem.Rows(intLoop).Item("pRowID")) = "" Then
                            strAnchorPOItem = strAnchorPOEntry
                        Else
                            strAnchorPOItem = "javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," & Chr(34) & dtItem.Rows(intLoop).Item("pRowID") & Chr(34) & ", " & Chr(34) & IIf(intPOTypeID > 50, "302015000", "301015000") & Chr(34) & ")"
                        End If

                        Response.Write("<tr>")

                        If Not blnPORepeat Then
                            ' Icon
                            Response.Write("<td nowrap  rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderLeftSilver BorderTopSilver XXSmall'>")
                            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~33")) > 0 Then
                                strValue = IIf(Val(dtDtl.Rows(j).Item("ColorID")) = 2, "green", IIf(Val(dtDtl.Rows(j).Item("ColorID")) = 1, "yellow", "red"))
                                Response.Write("&nbsp;<span style='background-color:" & strValue & "'>&nbsp;&nbsp;&nbsp;</span>&nbsp;")
                            End If
                            strValue = FrontObject.PurchaseOrderStatus(Val(dtDtl.Rows(j).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Icon, IsPOApprovalEnabled)
                            strValue2 = FrontObject.PurchaseOrderStatus(Val(dtDtl.Rows(j).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled)
                            Response.Write("<img src='" & strValue & "' title='" & strValue2 & "' alt='" & strValue2 & "' />")
                            Response.Write("</td>")

                            ' Comment
                            strValue = "javascript:CallForm(" & Chr(34) & "COM" & Chr(34) & "," _
                                & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," _
                                & Chr(34) & "51" & Chr(34) & "," _
                                & Chr(34) & FrontObject.removeZeros(dtDtl.Rows(j).Item("pRowID"), 3) & Chr(34) & "," _
                                & Chr(34) & strCaptionBuyerPO & " No. - " & Replace(Trim(dtDtl.Rows(j).Item("BuyerPONo")), "'", "&#39;") & "; " _
                                        & strCaptionTempPONo & " - " & Replace(Trim(dtDtl.Rows(j).Item("IIPONo")), "'", "&#39;") & "; " _
                                        & "PO ID - " & FrontObject.removeZeros(dtDtl.Rows(j).Item("pRowID"), 3) & "; " _
                                        & "Customer - " & Replace(Trim(dtDtl.Rows(j).Item("Customer")), "'", "&#39;") & "; " _
                                        & "Vendor - " & Replace(Trim(dtDtl.Rows(j).Item("Vendor")), "'", "&#39;") & Chr(34) & ")"

                            intAllCommentCount = 0 : intUnreadCommentCount = 0
                            strValue1 = POFxn.GetCommentIcon("51", Trim(dtDtl.Rows(j).Item("pRowID")), intAllCommentCount, intUnreadCommentCount, CommonFxn.User.ID)
                            strValue2 = IIf(intAllCommentCount < 1, "", IIf(intUnreadCommentCount < 1, "", Format(intUnreadCommentCount, "#") & " of ") & Format(intAllCommentCount, "#") & " ") & "Comments"
                            Response.Write("<td nowrap  rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderTopSilver XXSmall'>")
                            Response.Write("<img style='cursor: pointer' alt='" & strValue2 & "' title='" & strValue2 & "' src='" & strValue1 & "' onclick='" & strValue & "' />")
                            Response.Write("</td>")

                            ' Enclosures                            
                            If Format(dtDtl.Rows(j).Item("MandEnclCount"), "0") > 0 Then
                                strValue = "javascript:CallForm(" & Chr(34) & "MandEncl" & Chr(34) & "," _
                                    & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," _
                                    & Chr(34) & Replace(Trim(dtDtl.Rows(j).Item("IIPONo")), "'", "&#39;") & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & ")"
                            ElseIf Format(dtDtl.Rows(j).Item("EnclCount"), "0") > 0 Then
                                strValue = "javascript:CallForm(" & Chr(34) & "Encl" & Chr(34) & "," _
                                    & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," _
                                    & Chr(34) & Replace(Trim(dtDtl.Rows(j).Item("IIPONo")), "'", "&#39;") & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & ")"
                            Else
                                strValue = strAnchorPOEntry
                            End If
                            Response.Write("<td nowrap  rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderTopSilver XXSmall'>")
                            If dtDtl.Rows(j).Item("EnclCount") > 0 Then
                                'strValue = strAnchorPOEntry
                                strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/icon_saveall.gif"
                                strValue2 = Format(dtDtl.Rows(j).Item("EnclCount"), "0") & " Enclosure(s)"
                                Response.Write("<img style='cursor: pointer' alt='" & strValue2 & "' title='" & strValue2 & "' src='" & strValue1 & "' onclick='" & strValue & "'>")
                            Else
                                Response.Write("&nbsp;")
                            End If
                            Response.Write("</td>")

                            ' Link to Partners' site
                            Response.Write("<td nowrap  rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                            strValue = ""
                            If Trim(dtDtl.Rows(j).Item("BuyerPONo")) <> "" Then
                                strValue = FrontObject.GetPartnersURL("01", Trim(dtDtl.Rows(j).Item("CustomerID")), Trim(dtDtl.Rows(j).Item("VendorID")))
                            End If
                            If Trim(strValue) <> "" Then
                                strValue = Replace(Replace(strValue, "##NO##", Trim(dtDtl.Rows(j).Item("BuyerPONo"))), "'", "&#039;")
                                strValue = "javascript:CallForm(" & Chr(34) & "WEBLINK" & Chr(34) & "," _
                                    & Chr(34) & strValue & Chr(34) & ")"
                                strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/wlink.gif"
                                Response.Write("<img style='cursor: pointer' alt='Open PO' title='Open PO' src='" & strValue1 & "' onclick='" & Trim(strValue) & "' >")
                            Else
                                Response.Write("&nbsp;")
                            End If
                            Response.Write("</td>")

                            If intPOMode <> 2 Then
                                Response.Write("<td nowrap  rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                                dRow0 = dtItem.Select("Status = 0")
                                If dRow0.Length > 0 AndAlso dtDtl.Rows(j).Item("TeamMode") > 0 And CommonFxn.User.ContactType < 1 Then '' AndAlso Val(dtDtl.Rows(j).Item("Status")) <= 20
                                    strValue = "javascript:CallForm(" & Chr(34) & "POWIZ" & Chr(34) & "," & Chr(34) & Trim(dRow0(0).Item("pRowID")) & Chr(34) & ", " & Chr(34) & IIf(intPOTypeID > 50, "302015000", "301015000") & Chr(34) & ")"
                                    strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/wizard.gif"
                                    Response.Write("<img style='cursor: pointer' alt='PO Wizard...' title='PO Wizard...' src='" & strValue1 & "' onclick='" & Trim(strValue) & "' />")
                                Else : Response.Write("&nbsp;")
                                End If
                                Response.Write("</td>")
                            End If
                            '--------------------------------------------------------------

                            ' ------ Build Tooltip Text --------------------------------------------------
                            strItemBody = "PO ID - " & FrontObject.removeZeros(dtDtl.Rows(j).Item("pRowID"), 3) & "<br />"
                            If Trim(dtDtl.Rows(j).Item("BuyerPONo")) <> "" Then strItemBody &= "<b>" & strCaptionBuyerPO & " No.:</b> " & Replace(Trim(dtDtl.Rows(j).Item("BuyerPONo")), "'", "&#039;") & "<br />"
                            If Not IsDBNull(dtDtl.Rows(j).Item("BuyerPODt")) Then strItemBody &= "<b>" & strCaptionBuyerPO & " Date:</b> " & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("BuyerPODt"), intDtFormat, True, False) & "<br />"
                            If Trim(dtDtl.Rows(j).Item("IIPONo")) <> "" Then strItemBody &= "<b>" & strCaptionTempPONo & ":</b> " & Replace(Trim(dtDtl.Rows(j).Item("IIPONo")), "'", "&#039;") & "<br />"
                            If Not IsDBNull(dtDtl.Rows(j).Item("ReciptDate")) Then strItemBody &= "<b>" & IIf(blnShowCustomer, "Received", "Issued") & " On:</b> " & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("ReciptDate"), intDtFormat, True, False) & "<br />"
                            If dtDtl.Rows(j).Item("POTypeID") = 41 And Not IsDBNull(dtDtl.Rows(j).Item("VendorIssueDt")) Then strItemBody &= "<b>Issued On:</b> " & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("VendorIssueDt"), intDtFormat, True, False) & "<br />"
                            strItemBody &= "<b>PO ID:</b> " & FrontObject.removeZeros(dtDtl.Rows(j).Item("pRowID"), 3) & "<br />"
                            If dtDtl.Rows(j).Item("OrderType") > 0 Then strItemBody &= "<b>Type:</b> " & IIf(dtDtl.Rows(j).Item("OrderType") = 2, "Promotional", "Repeat") & "<br />"
                            If dtDtl.Rows(j).Item("ColorID") < 2 Then strItemBody &= " PO Color is <b>" & IIf(dtDtl.Rows(j).Item("ColorID") = 0, "Red", "Yellow") & "</b><br />"
                            If Trim(dtDtl.Rows(j).Item("ProjectNameDescr")) <> "" Then strItemBody &= "<b>Project:</b> " & Replace(Trim(dtDtl.Rows(j).Item("ProjectNameDescr")), "'", "&#039;") & "<br />"
                            If Trim(dtDtl.Rows(j).Item("POLevelDescr")) <> "" Then strItemBody &= "<b>Level:</b> " & Replace(Trim(dtDtl.Rows(j).Item("POLevelDescr")), "'", "&#039;") & "<br />"
                            If Trim(dtDtl.Rows(j).Item("POCategoryDescr")) <> "" Then strItemBody &= "<b>PO Category:</b> " & Replace(Trim(dtDtl.Rows(j).Item("POCategoryDescr")), "'", "&#039;") & "<br />"

                            strToolTip = ""
                            If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                                strToolTip = "title='header=[" & Replace(Trim(strPORef), "'", "&#039;") & "&nbsp;" _
                                    & "<sup class=ErrorMessage>" & FrontObject.PurchaseOrderStatus(Val(dtDtl.Rows(j).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled) & "</sup>" _
                                    & "] " _
                                    & "body=[<span>" & strItemBody & "</span>]'"
                            End If
                            ' ----------------------------------------------------------------------------

                            ' BuyerPONo
                            Response.Write("<td style='word-wrap: break-word' width='250' " & strToolTip & " rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                            Response.Write("<a class='questions'  href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("BuyerPoNo")) & "</a>")
                            Response.Write("&nbsp;</td>")

                            ' IIPO No
                            Response.Write("<td " & strToolTip & " rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                            Response.Write("<a class='questions'  href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("IIPONo")) & "</a>")
                            Response.Write("<input type='hidden' name='hdPORowID' id='hdPORowID' value='" & Trim(dtDtl.Rows(j).Item("pRowID")) & "' />")
                            Response.Write("<input type='hidden' name='hdPOTeamMode' id='hdPOTeamMode' value='" & IIf(True Or Val(dtDtl.Rows(j).Item("Status")) <= 20, Trim(dtDtl.Rows(j).Item("IsCoordinator")), "") & "' />")
                            Response.Write("<input type='hidden' name='hdPOTypeID' id='hdPOTypeID' value='" & intPOTypeID & "' />")
                            Response.Write("&nbsp;</td>")

                            ' Team 
                            If intPOMode = 2 Then               ' PO Transfer
                                ' Customer
                                Response.Write("<td rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                                Response.Write("<input type='text' name='txtCustomerDescr' id='txtCustomerDescr' value='" & Replace(Trim(dtDtl.Rows(j).Item("Customer")), "'", "&#39;") & "' readOnly class='InputNoBorder XXSmall ' style='Width:80px; " & IIf(Val(Mid(strErrorInRelation, 5, 1)) = 1 And Not blnPO, "color: red;", "") & " cursor: pointer' onclick='javascript:CallForm(" & Chr(34) & IIf(blnShowCustomer, "CUS", "COENTRY") & Chr(34) & ",hdCustomerID[" & (j + 1) & "].value," & Chr(34) & Chr(34) & ")' />")
                                Response.Write("<input type='hidden' name='hdCustomerID' id='hdCustomerID' value='" & Trim(dtDtl.Rows(j).Item("CustomerID")) & "'>")
                                Response.Write("&nbsp;</td>")

                                If Not blnPO Then
                                    ' Customer's Department
                                    Response.Write("<td rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                                    Response.Write("<input type='text' name='txtCustomerDeptDescr' id='txtCustomerDeptDescr' value='" & Replace(Trim(dtDtl.Rows(j).Item("CustomerDepartment")), "'", "&#39;") & "' readOnly class='InputNoBorder XXSmall' style='Width:80px; " & IIf(Val(Mid(strErrorInRelation, 7, 1)) = 1, "color: red;", "") & " ' />")
                                    Response.Write("<input type='hidden' name='hdCustomerDeptID' id='hdCustomerDeptID' value='" & Trim(dtDtl.Rows(j).Item("CustomerDepartmentID")) & "'>")
                                    Response.Write("<input type='hidden' name='hdCustomerDeptID1' id='hdCustomerDeptID1' value='" & Trim(dtDtl.Rows(j).Item("CustomerDepartmentID")) & "'>")
                                    Response.Write("<input type='text' name='txtCustomerDeptDescr1' id='txtCustomerDeptDescr1' value='' style='height: 0px; width: 0px' onfocus='javascript:SetSubTeamDescr(txtCustomerDeptDescr, txtCustomerDeptDescr1, hdCustomerDeptID, hdCustomerDeptID1, " & (j + 1) & ")' />")
                                    If intMode > 0 And Val(dtDtl.Rows(j).Item("IsCoordinator")) > 0 Then ' And Val(dtDtl.Rows(j).Item("Status")) <= 20 Then
                                        Response.Write("<img style='cursor: pointer'  alt='Select Buyer' onclick='javascript:OpenHelp(10," & Chr(34) & "txtCustomerDeptDescr1" & Chr(34) & "," & Chr(34) & "hdCustomerDeptID1" & Chr(34) & "," & (j + 1) & ")' src='../sysImages/file.gif' name='imgTeam' id='imgTeam' />")
                                    End If
                                    Response.Write("&nbsp;</td>")

                                    ' Buyer
                                    Response.Write("<td rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                                    Response.Write("<input type='text' name='txtBuyerDescr' id='txtBuyerDescr' value='" & Replace(Trim(dtDtl.Rows(j).Item("BuyerDescr")), "'", "&#39;") & "' readOnly class='InputNoBorder XXSmall' style='Width:80px' />")
                                    Response.Write("<input type='hidden' name='hdBuyerID' id='hdBuyerID' value='" & Trim(dtDtl.Rows(j).Item("BuyerID")) & "'>")
                                    Response.Write("<input type='hidden' name='hdBuyerID1' id='hdBuyerID1' value='" & Trim(dtDtl.Rows(j).Item("BuyerID")) & "'>")
                                    Response.Write("<input type='text' name='txtBuyerDescr1' id='txtBuyerDescr1' value='' style='height: 0px; width: 0px' onfocus='javascript:SetSubTeamDescr(txtBuyerDescr, txtBuyerDescr1, hdBuyerID, hdBuyerID1, " & (j + 1) & ")' />")
                                    If intMode > 0 And Val(dtDtl.Rows(j).Item("TeamMode")) > 0 Then 'And Val(dtDtl.Rows(j).Item("Status")) <= 20 Then
                                        Response.Write("<img style='cursor: pointer'  alt='Select Buyer' onclick='javascript:OpenHelp(231," & Chr(34) & "txtBuyerDescr1" & Chr(34) & "," & Chr(34) & "hdBuyerID1" & Chr(34) & "," & (j + 1) & ")' src='../sysImages/file.gif' name='imgTeam' id='imgTeam' />")
                                    End If
                                    Response.Write("&nbsp;</td>")
                                End If

                                ' Vendor
                                Response.Write("<td rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                                Response.Write("<input type='text' name='txtVendorDescr' id='txtVendorDescr' value='" & Replace(Trim(dtDtl.Rows(j).Item("Vendor")), "'", "&#39;") & "' readOnly class='InputNoBorder XXSmall' style='Width:80px; " & IIf(Val(Mid(strErrorInRelation, 6, 1)) = 1, "color: red;", "") & " cursor: pointer' onclick='javascript:CallForm(" & Chr(34) & "VEN" & Chr(34) & ",hdVendorID1[" & (j + 1) & "].value," & Chr(34) & Chr(34) & ")' />")
                                Response.Write("<input type='hidden' name='hdVendorID' id='hdVendorID' value='" & Trim(dtDtl.Rows(j).Item("VendorID")) & "'>")
                                Response.Write("<input type='hidden' name='hdVendorID1' id='hdVendorID1' value='" & Trim(dtDtl.Rows(j).Item("VendorID")) & "'>")
                                Response.Write("<input type='text' name='txtVendorDescr1' id='txtVendorDescr1' value='' style='height: 0px; width: 0px' onfocus='javascript:SetSubTeamDescr(txtVendorDescr, txtVendorDescr1, hdVendorID, hdVendorID1, " & (j + 1) & ")' />")
                                Response.Write("<input type='hidden' name='hdVendorUsage' id='hdVendorUsage' value='" & (intInspReportCount + intShippingCount) & "'>")
                                If intMode > 0 And Val(dtDtl.Rows(j).Item("TeamMode")) > 0 Then 'And Val(dtDtl.Rows(j).Item("Status")) <= 20 Then
                                    If (intInspReportCount + intShippingCount) > 0 Then
                                        Response.Write("<img style='cursor: pointer' alt='Cannot select Vendor' onclick='javascript:alert(" & Chr(34) & "Inspection Report / Shipping Invoice has been made.\n\nCannot modify Vendor" & Chr(34) & ")' src='../sysImages/redfile.gif' name='imgTeam' id='imgTeam' />")
                                    Else
                                        Response.Write("<img style='cursor: pointer'  alt='Select Vendor' onclick='javascript:OpenHelp(" & IIf(intPOTypeID > 20 And intPOTypeID < 30, "791", "209") & "," & Chr(34) & "txtVendorDescr1" & Chr(34) & "," & Chr(34) & "hdVendorID1" & Chr(34) & "," & (j + 1) & ")' src='../sysImages/file.gif' name='imgTeam' id='imgTeam' />")
                                    End If
                                End If
                                Response.Write("&nbsp;</td>")

                                ' Vendor's Merchandiser
                                Response.Write("<td rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                                Response.Write("<input type='text' name='txtVendMerchDescr' id='txtVendMerchDescr' value='" & Replace(Trim(dtDtl.Rows(j).Item("Merchendiser")), "'", "&#39;") & "' readOnly class='InputNoBorder XXSmall' style='Width:80px; " & IIf(Val(Mid(strErrorInRelation, 8, 1)) = 1, "color: red;", "") & IIf(blnShowVendor, "", "visibilit:hidden;") & "' />")
                                Response.Write("<input type='hidden' name='hdVendMerchID' id='hdVendMerchID' value='" & Trim(dtDtl.Rows(j).Item("MerchendiserID")) & "'>")
                                Response.Write("<input type='hidden' name='hdVendMerchID1' id='hdVendMerchID1' value='" & Trim(dtDtl.Rows(j).Item("MerchendiserID")) & "'>")
                                Response.Write("<input type='text' name='txtVendMerchDescr1' id='txtVendMerchDescr1' value='' style='height: 0px; width: 0px' onfocus='javascript:SetSubTeamDescr(txtVendMerchDescr, txtVendMerchDescr1, hdVendMerchID, hdVendMerchID1, " & (j + 1) & ")' />")
                                If intMode > 0 And blnShowVendor And Val(dtDtl.Rows(j).Item("TeamMode")) > 0 Then 'And Val(dtDtl.Rows(j).Item("Status")) <= 20 Then
                                    Response.Write("<img style='cursor: pointer'  alt='Select Vendor Merchandiser' onclick='javascript:OpenHelp(233," & Chr(34) & "txtVendMerchDescr1" & Chr(34) & "," & Chr(34) & "hdVendMerchID1" & Chr(34) & "," & (j + 1) & ")' src='../sysImages/file.gif' name='imgTeam' id='imgTeam' />")
                                End If
                                Response.Write("&nbsp;</td>")

                                ' Team
                                Response.Write("<td rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderRight BorderTopSilver yellow XXSmall'>")
                                Response.Write("<input type='text' name='txtTeamDescr' id='txtTeamDescr' value='" & Replace(Trim(dtDtl.Rows(j).Item("TeamDescr")), "'", "&#39;") & "' readOnly class='InputNoBorder yellow XXSmall' style='Width:120px; cursor: pointer' onclick='javascript:CallForm(" & Chr(34) & "TEM" & Chr(34) & ",hdTeamID1[" & (j + 1) & "].value," & Chr(34) & Chr(34) & ")' />")
                                Response.Write("<input type='hidden' name='hdTeamID' id='hdTeamID' value='" & Trim(dtDtl.Rows(j).Item("TeamID")) & "'>")
                                Response.Write("<input type='hidden' name='hdTeamID1' id='hdTeamID1' value='" & Trim(dtDtl.Rows(j).Item("TeamID")) & "'>")
                                Response.Write("<input type='text' name='txtTeamDescr1' id='txtTeamDescr1' value='' style='height: 0px; width: 0px' onfocus='javascript:SetTeamDescr(" & (j + 1) & ")'>")
                                If intMode > 0 And Val(dtDtl.Rows(j).Item("IsCoordinator")) > 0 And Val(dtDtl.Rows(j).Item("Status")) <= 20 Then
                                    Response.Write("<img style='cursor: pointer'  alt='Select Team' onclick='javascript:OpenHelp(350," & Chr(34) & "txtTeamDescr1" & Chr(34) & "," & Chr(34) & "hdTeamID1" & Chr(34) & "," & (j + 1) & ")' src='../sysImages/file.gif' name='imgTeam' id='imgTeam' />")
                                End If
                                Response.Write("&nbsp;</td>")

                                ' Team Coordinator
                                Response.Write("<td rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderRight BorderTopSilver yellow XXSmall'>")
                                Response.Write("<input type='text' name='txtCoordinator' id='txtCoordinator' value='" & Replace(Trim(dtDtl.Rows(j).Item("Coordinator")), "'", "&#39;") & "' readOnly class='InputNoBorder yellow XXSmall' style='Width:80px'>")
                                ' Response.Write("<a class='questext2' href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("Coordinator")) & "</a>")
                                Response.Write("&nbsp;</td>")

                                ' Team MR
                                Response.Write("<td rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderRight BorderTopSilver yellow XXSmall'>")
                                Response.Write("<input type='text' name='txtMRTeamDescr' id='txtMRTeamDescr' value='" & Replace(Trim(dtDtl.Rows(j).Item("MR")), "'", "&#39;") & "' readOnly class='InputNoBorder yellow XXSmall' style='Width:80px; " & IIf(Val(Mid(strErrorInRelation, 1, 1)) = 1, "color: red;", "") & " cursor: pointer' onclick='javascript:CallForm(" & Chr(34) & "MR" & Chr(34) & ",hdMRTeamID1[" & (j + 1) & "].value," & Chr(34) & "01" & Chr(34) & ")' />")
                                Response.Write("<input type='hidden' name='hdMRTeamID' id='hdMRTeamID' value='" & Trim(dtDtl.Rows(j).Item("MRTeam")) & "'>")
                                Response.Write("<input type='hidden' name='hdMRTeamID1' id='hdMRTeamID1' value='" & Trim(dtDtl.Rows(j).Item("MRTeam")) & "'>")
                                Response.Write("<input type='text' name='txtMRTeamDescr1' id='txtMRTeamDescr1' value='' style='height: 0px; width: 0px' onfocus='javascript:SetSubTeamDescr(txtMRTeamDescr, txtMRTeamDescr1, hdMRTeamID, hdMRTeamID1, " & (j + 1) & ")'>")
                                If intMode > 0 And Val(dtDtl.Rows(j).Item("IsCoordinator")) > 0 Then 'And Val(dtDtl.Rows(j).Item("Status")) <= 20 Then
                                    Response.Write("<img style='cursor: pointer'  alt='Select MR Team' onclick='javascript:OpenHelp(248," & Chr(34) & "txtMRTeamDescr1" & Chr(34) & "," & Chr(34) & "hdMRTeamID1" & Chr(34) & "," & (j + 1) & ")' src='../sysImages/file.gif' name='imgTeam' id='imgTeam' />")
                                End If
                                Response.Write("&nbsp;</td>")

                                ' Team QR
                                Response.Write("<td rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderRight BorderTopSilver yellow XXSmall'>")
                                Response.Write("<input type='text' name='txtQRTeamDescr' id='txtQRTeamDescr' value='" & Replace(Trim(dtDtl.Rows(j).Item("QR")), "'", "&#39;") & "' readOnly class='InputNoBorder yellow XXSmall' style='Width:80px; " & IIf(Val(Mid(strErrorInRelation, 3, 1)) = 1, "color: red;", "") & " cursor: pointer' onclick='javascript:CallForm(" & Chr(34) & "MR" & Chr(34) & ",hdQRTeamID1[" & (j + 1) & "].value," & Chr(34) & "03" & Chr(34) & ")' />")
                                Response.Write("<input type='hidden' name='hdQRTeamID' id='hdQRTeamID' value='" & Trim(dtDtl.Rows(j).Item("QRID")) & "'>")
                                Response.Write("<input type='hidden' name='hdQRTeamID1' id='hdQRTeamID1' value='" & Trim(dtDtl.Rows(j).Item("QRID")) & "'>")
                                Response.Write("<input type='text' name='txtQRTeamDescr1' id='txtQRTeamDescr1' value='' style='height: 0px; width: 0px' onfocus='javascript:SetSubTeamDescr(txtQRTeamDescr, txtQRTeamDescr1, hdQRTeamID, hdQRTeamID1, " & (j + 1) & ")'>")
                                Response.Write("<input type='hidden' name='hdQRTeamUsage' id='hdQRTeamUsage' value='" & intInspReportCount & "'>")

                                If intMode > 0 And Val(dtDtl.Rows(j).Item("IsCoordinator")) > 0 Then 'And Val(dtDtl.Rows(j).Item("Status")) <= 20 Then
                                    'If intInspReportCount > 0 Then
                                    '    Response.Write("<img style='cursor: pointer' alt='Select QR Team' onclick='javascript:alert(" & Chr(34) & "Inspection Report has been made.\n\nCannot modify QR" & Chr(34) & ")' src='../sysImages/redfile.gif' name='imgTeam' id='imgTeam' />")
                                    'Else
                                    '    Response.Write("<img style='cursor: pointer'  alt='Select QR Team' onclick='javascript:OpenHelp(249," & Chr(34) & "txtQRTeamDescr1" & Chr(34) & "," & Chr(34) & "hdQRTeamID1" & Chr(34) & "," & (j + 1) & ")' src='../sysImages/file.gif' name='imgTeam' id='imgTeam' />")
                                    'End If
                                    Response.Write("<img style='cursor: pointer'  alt='Select QR Team' name='imgTeam' id='imgTeam' " _
                                        & " src='../sysImages/" & IIf(intInspReportCount > 0, "redfile.gif", "file.gif") & "' " _
                                        & " onclick='javascript:OpenHelp(249," & Chr(34) & "txtQRTeamDescr1" & Chr(34) & "," & Chr(34) & "hdQRTeamID1" & Chr(34) & "," & (j + 1) & ")' />")
                                End If
                                Response.Write("&nbsp;</td>")

                                ' Team LR
                                Response.Write("<td rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderRight BorderTopSilver yellow XXSmall'>")
                                Response.Write("<input type='text' name='txtLRTeamDescr' id='txtLRTeamDescr' value='" & Replace(Trim(dtDtl.Rows(j).Item("LR")), "'", "&#39;") & "' readOnly class='InputNoBorder yellow XXSmall' style='Width:80px; " & IIf(Val(Mid(strErrorInRelation, 2, 1)) = 1, "color: red;", "") & " cursor: pointer' onclick='javascript:CallForm(" & Chr(34) & "MR" & Chr(34) & ",hdLRTeamID1[" & (j + 1) & "].value," & Chr(34) & "02" & Chr(34) & ")' />")
                                Response.Write("<input type='hidden' name='hdLRTeamID' id='hdLRTeamID' value='" & Trim(dtDtl.Rows(j).Item("LRID")) & "'>")
                                Response.Write("<input type='hidden' name='hdLRTeamID1' id='hdLRTeamID1' value='" & Trim(dtDtl.Rows(j).Item("LRID")) & "'>")
                                Response.Write("<input type='text' name='txtLRTeamDescr1' id='txtLRTeamDescr1' value='' style='height: 0px; width: 0px' onfocus='javascript:SetSubTeamDescr(txtLRTeamDescr, txtLRTeamDescr1, hdLRTeamID, hdLRTeamID1, " & (j + 1) & ")'>")
                                Response.Write("<input type='hidden' name='hdLRTeamUsage' id='hdLRTeamUsage' value='" & intShippingCount & "'>")

                                If intMode > 0 And Val(dtDtl.Rows(j).Item("IsCoordinator")) > 0 Then 'And Val(dtDtl.Rows(j).Item("Status")) <= 20 Then
                                    If intShippingCount > 0 Then
                                        Response.Write("<img style='cursor: pointer' alt='Select LR Team' onclick='javascript:alert(" & Chr(34) & "Invoicing and/or Initial Consolidation has been done.\n\nCannot modify LR" & Chr(34) & ")' src='../sysImages/redfile.gif' name='imgTeam' id='imgTeam' />")
                                    Else
                                        Response.Write("<img style='cursor: pointer' alt='Select LR Team' onclick='javascript:OpenHelp(250," & Chr(34) & "txtLRTeamDescr1" & Chr(34) & "," & Chr(34) & "hdLRTeamID1" & Chr(34) & "," & (j + 1) & ")' src='../sysImages/file.gif' name='imgTeam' id='imgTeam' />")
                                    End If
                                End If
                                Response.Write("&nbsp;</td>")

                                ' Team QPA
                                Response.Write("<td rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderRight BorderTopSilver yellow XXSmall'>")
                                Response.Write("<input type='text' name='txtQPATeamDescr' id='txtQPATeamDescr' value='" & Replace(Trim(dtDtl.Rows(j).Item("QPA")), "'", "&#39;") & "' readOnly class='InputNoBorder yellow XXSmall' style='Width:80px; " & IIf(Val(Mid(strErrorInRelation, 4, 1)) = 1, "color: red;", "") & " cursor: pointer' onclick='javascript:CallForm(" & Chr(34) & "MR" & Chr(34) & ",hdQPATeamID1[" & (j + 1) & "].value," & Chr(34) & "04" & Chr(34) & ")' />")
                                Response.Write("<input type='hidden' name='hdQPATeamID' id='hdQPATeamID' value='" & Trim(dtDtl.Rows(j).Item("QPAID")) & "'>")
                                Response.Write("<input type='hidden' name='hdQPATeamID1' id='hdQPATeamID1' value='" & Trim(dtDtl.Rows(j).Item("QPAID")) & "'>")
                                Response.Write("<input type='text' name='txtQPATeamDescr1' id='txtQPATeamDescr1' value='' style='height: 0px; width: 0px' onfocus='javascript:SetSubTeamDescr(txtQPATeamDescr, txtQPATeamDescr1, hdQPATeamID, hdQPATeamID1, " & (j + 1) & ")'>")
                                If intMode > 0 And Val(dtDtl.Rows(j).Item("IsCoordinator")) > 0 Then 'And Val(dtDtl.Rows(j).Item("Status")) <= 20 Then
                                    Response.Write("<img style='cursor: pointer'  alt='Select QPA Team' onclick='javascript:OpenHelp(251," & Chr(34) & "txtQPATeamDescr1" & Chr(34) & "," & Chr(34) & "hdQPATeamID1" & Chr(34) & "," & (j + 1) & ")' src='../sysImages/file.gif' name='imgTeam' id='imgTeam' />")
                                End If
                                Response.Write("&nbsp;</td>")
                            Else
                                ' ------ Build Tooltip Text --------------------------------------------------
                                strItemBody = ""
                                If blnShowCustomer Then
                                    If Trim(dtDtl.Rows(j).Item("Customer")) <> "" Then strItemBody &= "<b>Customer:</b> " & Replace(Trim(dtDtl.Rows(j).Item("Customer")), "'", "&#039;") & "<br />"
                                    If Trim(dtDtl.Rows(j).Item("BuyerDescr")) <> "" Then strItemBody &= "<b>Buyer:</b> " & Replace(Trim(dtDtl.Rows(j).Item("BuyerDescr")), "'", "&#039;") & "<br />"
                                    If Trim(dtDtl.Rows(j).Item("CustomerDepartment")) <> "" Then strItemBody &= "<b>Department:</b> " & Replace(Trim(dtDtl.Rows(j).Item("CustomerDepartment")), "'", "&#039;") & "<br />"
                                Else
                                    If Trim(dtDtl.Rows(j).Item("CompanyName")) <> "" Then strItemBody &= "<b>Company:</b> " & Replace(Trim(dtDtl.Rows(j).Item("CompanyName")), "'", "&#039;") & "<br />"
                                End If
                                If Trim(strItemBody) <> "" Then strItemBody &= "<br />"

                                If blnShowCustomer And blnShowVendor And Trim(dtDtl.Rows(j).Item("CompanyName")) <> "" Then strItemBody &= "<b>Company:</b> " & Replace(Trim(dtDtl.Rows(j).Item("CompanyName")), "'", "&#039;") & "<br />"

                                If blnShowVendor Then
                                    If Trim(dtDtl.Rows(j).Item("Vendor")) <> "" Then strItemBody &= "<b>Vendor:</b> " & Replace(Trim(dtDtl.Rows(j).Item("Vendor")), "'", "&#039;") & "<br />"
                                    If Trim(dtDtl.Rows(j).Item("Merchendiser")) <> "" Then strItemBody &= "<b>Merchendiser:</b> " & Replace(Trim(dtDtl.Rows(j).Item("Merchendiser")), "'", "&#039;") & "<br />"
                                Else
                                    If Trim(dtDtl.Rows(j).Item("CompanyName")) <> "" Then strItemBody &= "<b>Company:</b> " & Replace(Trim(dtDtl.Rows(j).Item("CompanyName")), "'", "&#039;") & "<br />"
                                End If
                                If Trim(strItemBody) <> "" Then strItemBody &= "<br />"

                                If Trim(dtDtl.Rows(j).Item("TeamDescr")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & ":</b> " & Replace(Trim(dtDtl.Rows(j).Item("TeamDescr")), "'", "&#039;") & "<br />"
                                If Trim(dtDtl.Rows(j).Item("Coordinator")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")) & ":</b> " & Replace(Trim(dtDtl.Rows(j).Item("Coordinator")), "'", "&#039;") & "<br />"
                                If Trim(dtDtl.Rows(j).Item("MR")) <> "" Then strItemBody &= "<b>MR:</b> " & Replace(Trim(dtDtl.Rows(j).Item("MR")), "'", "&#039;") & "<br />"
                                If Trim(dtDtl.Rows(j).Item("QR")) <> "" Then strItemBody &= "<b>QR:</b> " & Replace(Trim(dtDtl.Rows(j).Item("QR")), "'", "&#039;") & "<br />"
                                If Trim(dtDtl.Rows(j).Item("LR")) <> "" Then strItemBody &= "<b>LR:</b> " & Replace(Trim(dtDtl.Rows(j).Item("LR")), "'", "&#039;") & "<br />"
                                If Trim(dtDtl.Rows(j).Item("QPA")) <> "" Then strItemBody &= "<b>QPA:</b> " & Replace(Trim(dtDtl.Rows(j).Item("QPA")), "'", "&#039;") & "<br />"

                                strToolTip = ""
                                If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                                    strToolTip = "title='header=[" & Replace(Trim(strPORef), "'", "&#039;") & "&nbsp;" _
                                        & "<sup class=ErrorMessage>" & FrontObject.PurchaseOrderStatus(Val(dtDtl.Rows(j).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled) & "</sup>" _
                                        & "] " _
                                        & "body=[<span>" & strItemBody & "</span>]'"
                                End If
                                ' ----------------------------------------------------------------------------

                                ' Customer
                                Response.Write("<td " & strToolTip & " rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                                Response.Write("<a class='questions'  href='" & strAnchorPOEntry & "'>" & IIf(blnShowCustomer, Trim(dtDtl.Rows(j).Item("Customer")), Trim(dtDtl.Rows(j).Item("CompanyName"))) & "")
                                If blnShowCustomer Then
                                    If Trim(dtDtl.Rows(j).Item("BuyerDescr")) <> "" Or Trim(dtDtl.Rows(j).Item("CustomerDepartment")) <> "" Then Response.Write("<br />(")
                                    If Trim(dtDtl.Rows(j).Item("CustomerDepartment")) <> "" Then Response.Write(Trim(dtDtl.Rows(j).Item("CustomerDepartment")))
                                    If Trim(dtDtl.Rows(j).Item("BuyerDescr")) <> "" And Trim(dtDtl.Rows(j).Item("CustomerDepartment")) <> "" Then Response.Write(" - ")
                                    If Trim(dtDtl.Rows(j).Item("BuyerDescr")) <> "" Then Response.Write(Trim(dtDtl.Rows(j).Item("BuyerDescr")))
                                    If Trim(dtDtl.Rows(j).Item("BuyerDescr")) <> "" Or Trim(dtDtl.Rows(j).Item("CustomerDepartment")) <> "" Then Response.Write(")")
                                End If
                                Response.Write("</a>&nbsp;</td>")

                                ' Vendor
                                Response.Write("<td " & strToolTip & " rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                                Response.Write("<a class='questions'  href='" & strAnchorPOEntry & "'>" & IIf(blnShowVendor, Trim(dtDtl.Rows(j).Item("Vendor")), Trim(dtDtl.Rows(j).Item("CompanyName"))) & "</a>")
                                Response.Write("&nbsp;</td>")

                                ' Season
                                If blnShowSeason Then
                                    Response.Write("<td " & strToolTip & " rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                                    Response.Write("<a class='questions'  href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("SeasonDescr")) & "</a>")
                                    Response.Write("&nbsp;</td>")
                                End If

                                ' Order Type 
                                Response.Write("<td " & strToolTip & " rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderRight BorderTopSilver questext2 XXSmall'>")
                                Response.Write("<input type='hidden' name='hdPORowID_" & j & "' id='hdPORowID_" & j & "' value='" & Trim(dtDtl.Rows(j).Item("pRowID")) & "' />")
                                iVal = Val(dtDtl.Rows(j).Item("OrderType"))  ' 0~Initial(IN)|1~Repeat(RE)|2~Promotional(PR)
                                strValue = IIf(iVal > 0, IIf(iVal > 1, "PR", "RE"), "IN")
                                'strValue2 = IIf(iVal > 0, IIf(iVal > 1, "Promotional", "Repeat"), "Initial")
                                'Response.Write("<a id='ancPOOrderType_" & j & "' name='ancPOOrderType_" & j & "' class='AncHomePage' title='" & strValue2 & "' href='javascript:SetPOOrderType(" & j & ");'>" & strValue & "</a>")
                                Response.Write(strValue & "</td>")

                                ' Team MR
                                Response.Write("<td " & strToolTip & " rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                                Response.Write("<a class='questions'  href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("MR")) & "</a>")
                                Response.Write("&nbsp;</td>")

                                ' Team QR
                                Response.Write("<td " & strToolTip & " rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                                Response.Write("<a class='questions' href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("QR")) & "</a>")
                                Response.Write("&nbsp;</td>")
                            End If
                        End If

                        If Not blnSetRepeat Then

                            strItemRef = ""
                            If blnShowCustomer Then
                                strItemRef = Trim(dtItem.Rows(intLoop).Item("CustomerItemRef"))
                            Else
                                strItemRef = Trim(dtItem.Rows(intLoop).Item("VendorItemRef"))
                            End If
                            If Trim(strItemRef) <> "" Then
                                If Trim(dtItem.Rows(intLoop).Item("ColorDescr")) <> "" Then strItemRef &= " (" & Trim(dtItem.Rows(intLoop).Item("ColorDescr")) & ")"
                            ElseIf Trim(dtItem.Rows(intLoop).Item("SetItemID")) = "" Then
                                strItemRef = Trim(dtItem.Rows(intLoop).Item("ItemSet"))
                            Else
                                strItemRef = FrontObject.removeZeros(dtItem.Rows(intLoop).Item("SetItemNo"), 2)
                                If Trim(dtItem.Rows(intLoop).Item("ColorDescr")) <> "" Then strItemRef &= " (" & Trim(dtItem.Rows(intLoop).Item("ColorDescr")) & ")"
                            End If

                            ' Hot Status
                            Response.Write("<td nowrap rowspan='" & dRow.Length & "' align='center' valign='top' class='" & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & " XXSmall'>")
                            Response.Write("<img alt='Set Item Visibility' title='Set Item Visibility' " _
                             & " src='" & POFxn.GetPOItemVisibilityIcon(Val(dtItem.Rows(intLoop).Item("HotStatus")), intItemHotStatusRule) & "' " _
                             & " " & IIf(intMode > 0, "style='cursor: pointer' onclick='javascript:TogglePOItemVisibility(this," & Chr(34) & Trim(dtItem.Rows(intLoop).Item("pRowID")) & Chr(34) & "," & intItemHotStatusRule & ")' ", "") & " " _
                             & " name='imgPODtlItemVisibility' id='imgPODtlItemVisibility' />")
                            Response.Write("</td>")

                            ' Icon
                            Response.Write("<td nowrap rowspan='" & dRow.Length & "' align='center' valign='top' class='" & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & " XXSmall'>")
                            strValue = FrontObject.PurchaseOrderStatus(Val(dtItem.Rows(intLoop).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Icon)
                            strValue2 = FrontObject.PurchaseOrderStatus(Val(dtItem.Rows(intLoop).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Caption)
                            Response.Write("<img src='" & strValue & "' title='" & strValue2 & "' />")
                            Response.Write("</td>")

                            ' Comment 
                            strValue = "javascript:CallForm(" & Chr(34) & "COM" & Chr(34) & "," _
                                & Chr(34) & Trim(dtItem.Rows(intLoop).Item("pRowID")) & Chr(34) & "," _
                                & Chr(34) & "52" & Chr(34) & "," _
                                & Chr(34) & Trim(dtDtl.Rows(j).Item("IIPONo")) _
                                        & " - " & FrontObject.removeZeros(dtItem.Rows(intLoop).Item("SetItemNo"), 2) _
                                        & Chr(34) & "," _
                                & Chr(34) & "" & strCaptionBuyerPO & " No. - " & Replace(Trim(dtDtl.Rows(j).Item("BuyerPONo")), "'", "&#39;") & "; " _
                                        & "" & strCaptionTempPONo & " - " & Trim(dtDtl.Rows(j).Item("IIPONo")) & "; " _
                                        & "PO ID - " & FrontObject.removeZeros(dtDtl.Rows(j).Item("pRowID"), 3) & "; " _
                                        & IIf(blnShowCustomer, "Customer - " & Replace(Trim(dtDtl.Rows(j).Item("Customer")), "'", "&#39;") & "; ", "") _
                                        & IIf(blnShowVendor, "Vendor - " & Replace(Trim(dtDtl.Rows(j).Item("Vendor")), "'", "&#39;") & "; ", "") _
                                        & IIf(blnShowCustomer And blnShowVendor And Trim(dtDtl.Rows(j).Item("CompanyName")) <> "", "Company - " & Replace(Trim(dtDtl.Rows(j).Item("CompanyName")), "'", "&#39;") & "; ", "") _
                                        & "SKU - " & FrontObject.removeZeros(dtItem.Rows(intLoop).Item("SetItemNo"), 2) & "; " _
                                        & "" & IIf(blnShowCustomer, "Customer", "Vendor") & " Item Description - " & Trim(Replace(Replace(Replace(Replace(dtItem.Rows(intLoop).Item("CustomerItemDescr"), Chr(34), ""), "'", "&#039;"), Chr(10), ""), Chr(13), "")) _
                                        & IIf(blnShowCustomer, "Customer Ref. - " & Replace(Replace(Replace(Trim(dtItem.Rows(intLoop).Item("CustomerItemRef")), Chr(34), ""), "'", "&#039;"), "\", "") & "; ", "") _
                                        & "" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "31")) & " - " & Replace(Replace(Replace(Trim(dtItem.Rows(intLoop).Item("CustomerItemRef2")), Chr(34), ""), "'", "&#039;"), "\", "") & "; " _
                                        & IIf(blnShowVendor, "Vendor Ref. - " & Replace(Replace(Replace(Trim(dtItem.Rows(intLoop).Item("VendorItemRef")), "'", "&#039;"), "\", ""), Chr(34), ""), "") _
                                        & Chr(34) & ")"

                            intAllCommentCount = 0 : intUnreadCommentCount = 0
                            strValue1 = POFxn.GetCommentIcon("52", Trim(dtItem.Rows(intLoop).Item("pRowID")), intAllCommentCount, intUnreadCommentCount, CommonFxn.User.ID)
                            strValue2 = IIf(intAllCommentCount < 1, "", IIf(intUnreadCommentCount < 1, "", Format(intUnreadCommentCount, "#") & " of ") & Format(intAllCommentCount, "#") & " ") & "Comments"
                            Response.Write("<td nowrap rowspan='" & dRow.Length & "' align='center' valign='top' class='" & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & " XXSmall'>")
                            Response.Write("<img style='cursor: pointer' alt='" & strValue2 & "' title='" & strValue2 & "' src='" & strValue1 & "' onclick='" & strValue & "' />")
                            Response.Write("</td>")


                            ' Enclosures
                            If Format(dtDtl.Rows(j).Item("MandEnclCount"), "0") > 0 Then
                                strValue = "javascript:CallForm(" & Chr(34) & "MandEncl" & Chr(34) & "," _
                                    & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," _
                                    & Chr(34) & Replace(Trim(dtDtl.Rows(j).Item("IIPONo")), "'", "&#39;") & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & ")"
                            ElseIf Format(dtDtl.Rows(j).Item("EnclCount"), "0") > 0 Then
                                strValue = "javascript:CallForm(" & Chr(34) & "Encl" & Chr(34) & "," _
                                    & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," _
                                    & Chr(34) & Replace(Trim(dtDtl.Rows(j).Item("IIPONo")), "'", "&#39;") & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & ")"
                            Else
                                strValue = strAnchorPOEntry
                            End If
                            Response.Write("<td nowrap rowspan='" & dRow.Length & "' align='center' valign='top' class='BorderRight" & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & " XXSmall'>")
                            If dtItem.Rows(intLoop).Item("EnclCount") > 0 Then
                                'strValue = strAnchorPOItem
                                strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/icon_saveall.gif"
                                strValue2 = Format(dtItem.Rows(intLoop).Item("EnclCount"), "0") & " Enclosure(s)"
                                Response.Write("<img style='cursor: pointer' alt='" & strValue2 & "' title='" & strValue2 & "' src='" & strValue1 & "' onclick='" & strValue & "'>")
                            Else
                                Response.Write("&nbsp;")
                            End If
                            Response.Write("</td>")
                            '--------------------------------------------------------------
                        End If

                        ' ------ Build Tooltip Text --------------------------------------------------
                        strItemBody = ""
                        If blnShowCustomer And Trim(dtItem.Rows(intLoop).Item("CustomerItemRef")) <> "" Then strItemBody &= "<b>Customer Ref:</b> " & Replace(Trim(dtItem.Rows(intLoop).Item("CustomerItemRef")), "'", "&#039;") & "<br />"
                        If blnShowVendor And Trim(dtItem.Rows(intLoop).Item("VendorItemRef")) <> "" Then strItemBody &= "<b>Vendor Ref:</b> " & Replace(Trim(dtItem.Rows(intLoop).Item("VendorItemRef")), "'", "&#039;") & "<br />"
                        If Trim(dtItem.Rows(intLoop).Item("CustomerItemRef2")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "31")) & ":</b> " & Replace(Trim(dtItem.Rows(intLoop).Item("CustomerItemRef2")), "'", "&#039;") & "<br />"
                        If Trim(dtItem.Rows(intLoop).Item("CustomerItemDescr")) <> "" Then strItemBody &= "<b>Description:</b> " & Replace(Replace(Replace(dtItem.Rows(intLoop).Item("CustomerItemDescr"), "'", "&#039;"), Chr(10), ""), Chr(13), "<br />") & "<br />"
                        If Trim(dtItem.Rows(intLoop).Item("ItemBriefDescr")) <> "" Then strItemBody &= "<b>" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~22") & ":</b> " & Replace(Trim(dtItem.Rows(intLoop).Item("ItemBriefDescr")), "'", "&#039;") & "<br />"
                        If Trim(dtItem.Rows(intLoop).Item("SeasonDescr")) <> "" Then strItemBody &= "<b>Season:</b> " & Replace(Trim(dtItem.Rows(intLoop).Item("SeasonDescr")), "'", "&#039;") & "<br />"
                        If Trim(dtItem.Rows(intLoop).Item("Theme")) <> "" Then strItemBody &= "<b>" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25") & ":</b> " & Replace(Trim(dtItem.Rows(intLoop).Item("Theme")), "'", "&#039;") & "<br />"
                        If Trim(dtItem.Rows(intLoop).Item("ComposDescr")) <> "" Then strItemBody &= "<b>Composition:</b> " & Replace(Trim(dtItem.Rows(intLoop).Item("ComposDescr")), "'", "&#039;") & "<br />"

                        strToolTip = ""
                        If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                            strToolTip = "title='header=[" & Replace(Trim(strPORef), "'", "&#039;") & "&nbsp;-&nbsp;" & Replace(Trim(strItemRef), "'", "&#039;") & "&nbsp;" _
                                & "<sup class=ErrorMessage>" & FrontObject.PurchaseOrderStatus(Val(dtItem.Rows(intLoop).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Caption) & "</sup>" _
                                & "] " _
                                & "body=[<span>" & strItemBody & "</span>]'"
                        End If
                        ' ----------------------------------------------------------------------------

                        If Not blnSetRepeat Then
                            ' Item Sets
                            Response.Write("<td " & strToolTip & " rowspan='" & dRow.Length & "' align=Left valign=top class='BorderRight " & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & "'>")
                            Response.Write("<a class='questions' href='" & strAnchorPOItem & "'>" & strItemRef & "</a>&nbsp;</td>")

                            ' Qty
                            Response.Write("<td rowspan='" & dRow.Length & "' align=right valign=top class='BorderRight " & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & "'>&nbsp;")
                            Response.Write("<a class='questions'  href='" & strAnchorPOItem & "'>" & Format(dtItem.Rows(intLoop).Item("Qty"), "##,###.##") & "</a>")
                            Response.Write("</td>")

                            ' Item Brief Descr
                            If Trim(dtItem.Rows(intLoop).Item("ItemBriefDescr")) <> "" Then blnShowItemBriefDescr = True
                            Response.Write("<td  " & strToolTip & " id='extdItemBriefDescr' name='extdItemBriefDescr' rowspan='" & dRow.Length & "' align=left valign=top class='BorderRight " & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & "'>&nbsp;")
                            Response.Write("<a class='questions'  href='" & strAnchorPOItem & "'>" & Trim(dtItem.Rows(intLoop).Item("ItemBriefDescr")) & "</a>")
                            Response.Write("</td>")

                            ' Theme
                            If Trim(dtItem.Rows(intLoop).Item("Theme")) <> "" Then blnShowTheme = True
                            Response.Write("<td  " & strToolTip & " id='extdTheme' name='extdTheme' rowspan='" & dRow.Length & "' align=left valign=top class='BorderRight " & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & "'>&nbsp;")
                            Response.Write("<a class='questions'  href='" & strAnchorPOItem & "'>" & Trim(dtItem.Rows(intLoop).Item("Theme")) & "</a>")
                            Response.Write("</td>")
                        End If

                        If intPOMode <> 2 Then
                            ' Item Code
                            Response.Write("<td " & strToolTip & " align=Left valign=top class='BorderRight " & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & "'>")
                            Response.Write("<a class='questions'  href='" & strAnchorPOItem & "'>")
                            If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                                Response.Write(Trim(dtItem.Rows(intLoop).Item("ItemNo")))
                            Else
                                Response.Write(FrontObject.removeZeros(dtItem.Rows(intLoop).Item("ItemNo")))
                            End If
                            If Trim(dtItem.Rows(intLoop).Item("BaseMatDescr")) <> "" Then Response.Write(" (" & Trim(dtItem.Rows(intLoop).Item("BaseMatDescr")) & ")")
                            If Trim(dtItem.Rows(intLoop).Item("ColorDescrDtl")) <> "" Then Response.Write(" (" & Trim(dtItem.Rows(intLoop).Item("ColorDescrDtl")) & ")")
                            Response.Write("</a>&nbsp;</td>")

                            ' Patrticulars
                            Response.Write("<td " & strToolTip & " align=Left valign=top class='BorderRight " & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & "' >")
                            Response.Write("<a class='questions'  href='" & strAnchorPOItem & "'>" & Trim(dtItem.Rows(intLoop).Item("Particulars")) & "</a>")
                            If Trim(dtItem.Rows(intLoop).Item("ItemImageName")) <> "" And Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~26")) > 0 Then
                                strValue = strCommunityRoot _
                                       & "Images\" & Trim(dtItem.Rows(intLoop).Item("ItemImageName"))

                                strImg(j) &= IIf(intLoop > 0, "^", "") & Trim(dtItem.Rows(intLoop).Item("ItemImageName"))

                                'strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                                '     "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(strValue, "/", "!~|") & _
                                '     "&Width=120&Height=120"
                                lnNewHeight = 0 : lnNewWidth = 0
                                GetHeightWidth(strValue, 120, 120, lnNewWidth, lnNewHeight)
                                Response.Write("<br/><img id = 'img_" & j & "_" & intLoop & "' name = 'img_" & j & "_" & intLoop & "' src='' height='" & lnNewHeight & "' width='" & lnNewWidth & "'  style='cursor: pointer; visibility:hidden;' alt='Item Images' " _
                                    & " onclick='javascript:CallForm(" & Chr(34) & "SET" & Chr(34) & ", " & Chr(34) & dtItem.Rows(intLoop).Item("SubItemID") & Chr(34) & ")' />")
                            Else
                                strImg(j) &= IIf(intLoop > 0, "^", "") & Trim(dtItem.Rows(intLoop).Item("ItemImageName"))
                            End If
                            Response.Write("&nbsp;</td>")

                            ' Set Qty
                            Response.Write("<td align=right valign=top class='BorderRight " & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & "' >&nbsp;")
                            Response.Write("<a class='questions' href='" & strAnchorPOItem & "'>" & Format(dtItem.Rows(intLoop).Item("QtySet"), "##,###.##") & "</a>")
                            Response.Write("</td>")
                        End If

                        ' ------ Build Tooltip Text --------------------------------------------------
                        strItemBody = ""
                        If Not IsDBNull(dtItem.Rows(intLoop).Item("ExtendedDt")) Then
                            strItemBody &= "<span class=ErrorMessage>" _
                            & "<b>" & FrontObject.ConvertInt2String(dtItem.Rows(intLoop).Item("NoOfExtension")) & " " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "28")) & ":</b> " _
                            & CommonFxn.DateCheck.DateToString(dtItem.Rows(intLoop).Item("ExtendedDt"), intDtFormat, True, False) _
                            & "</span><br />"
                        End If
                        If Not IsDBNull(dtItem.Rows(intLoop).Item("ETD")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItem.Rows(intLoop).Item("ETD"), intDtFormat, True, False) & "<br />"
                        If Not IsDBNull(dtItem.Rows(intLoop).Item("ShipTargetDt")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItem.Rows(intLoop).Item("ShipTargetDt"), intDtFormat, True, False) & "<br />"
                        If blnShowCommercialInfo And Not IsDBNull(dtItem.Rows(intLoop).Item("ConfirmDelDt")) Then
                            strItemBody &= "<span " & IIf(IsDBNull(dtItem.Rows(intLoop).Item("ExtendedDt")), "class=ErrorMessage", "") & "><b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItem.Rows(intLoop).Item("ConfirmDelDt"), intDtFormat, True, False) & "</span><br />"
                        End If
                        If Trim(dtItem.Rows(intLoop).Item("Theme")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & ":</b> " & Replace(Trim(dtItem.Rows(intLoop).Item("Theme")), "'", "&#039;") & "<br />"
                        If Trim(dtItem.Rows(intLoop).Item("ItemBriefDescr")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~22")) & ":</b> " & Replace(Trim(dtItem.Rows(intLoop).Item("ItemBriefDescr")), "'", "&#039;") & "<br />"
                        If Not IsDBNull(dtItem.Rows(intLoop).Item("ExFactory")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItem.Rows(intLoop).Item("ExFactory"), intDtFormat, True, False) & "<br />"
                        If blnShowCommercialInfo And Not IsDBNull(dtItem.Rows(intLoop).Item("DeliveryDt")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItem.Rows(intLoop).Item("DeliveryDt"), intDtFormat, True, False) & "<br />"
                        If blnShowCommercialInfo And Not IsDBNull(dtItem.Rows(intLoop).Item("InStoreDate")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "27")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItem.Rows(intLoop).Item("InStoreDate"), intDtFormat, True, False) & "<br />"
                        If blnShowCommercialInfo And Not IsDBNull(dtItem.Rows(intLoop).Item("InDCDate")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "26")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItem.Rows(intLoop).Item("InDCDate"), intDtFormat, True, False) & "<br />"
                        If Trim(strItemBody) <> "" Then strItemBody &= "<br />"
                        If Trim(dtItem.Rows(intLoop).Item("ShipVia")) <> "" Then strItemBody &= "<b>Ship Via:</b> " & Replace(Trim(dtItem.Rows(intLoop).Item("ShipVia")), "'", "&#039;") & "<br />"
                        If Trim(dtItem.Rows(intLoop).Item("ShipmentTerm")) <> "" Then strItemBody &= "<b>Ship Term:</b> " & Replace(Trim(dtItem.Rows(intLoop).Item("ShipmentTerm")), "'", "&#039;") & "<br />"
                        If Trim(dtItem.Rows(intLoop).Item("PortofLoading")) <> "" Then strItemBody &= "<b>Port of Loading:</b> " & Replace(Trim(dtItem.Rows(intLoop).Item("PortofLoading")), "'", "&#039;") & "<br />"
                        If Trim(dtItem.Rows(intLoop).Item("PortofDischarge")) <> "" Then strItemBody &= "<b>Port of Discharge:</b> " & Replace(Trim(dtItem.Rows(intLoop).Item("PortofDischarge")), "'", "&#039;") & "<br />"
                        If Trim(dtItem.Rows(intLoop).Item("Destination")) <> "" Then strItemBody &= "<b>Final Desitinition:</b> " & Replace(Trim(dtItem.Rows(intLoop).Item("Destination")), "'", "&#039;") & "<br />"

                        strToolTip = ""
                        If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                            strToolTip = "title='header=[" & Replace(Trim(strPORef), "'", "&#039;") & "&nbsp;-&nbsp;" & Replace(Trim(strItemRef), "'", "&#039;") & "&nbsp;" _
                                & "<sup class=ErrorMessage>" & FrontObject.PurchaseOrderStatus(Val(dtItem.Rows(intLoop).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Caption) & "</sup>" _
                                & "] " _
                                & "body=[<span>" & strItemBody & "</span>]'"
                        End If
                        ' ----------------------------------------------------------------------------

                        If intPOMode = 1 Then
                            If Not blnSetRepeat Then
                                ' Port of Discharge
                                Response.Write("<td " & strToolTip & " rowspan='" & dRow.Length & "' align=left valign=top class='BorderRight " & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & "'>")
                                Response.Write("<a class='questions'  href='" & strAnchorPOItem & "'>" & Trim(dtItem.Rows(intLoop).Item("PortofDischarge")) & "</a>")
                                Response.Write("&nbsp;</td>")
                            End If
                        End If

                        If intPOMode = 0 Or intPOMode = 2 Then                                       ' PO Nav & Transfer
                            If Not blnSetRepeat Then

                                ' Port of Discharge
                                Response.Write("<td " & strToolTip & " rowspan='" & dRow.Length & "' align=left valign=top class='BorderRight " & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & "'>")
                                Response.Write("<a class='questions'  href='" & strAnchorPOItem & "'>" & Trim(dtItem.Rows(intLoop).Item("PortofDischarge")) & "</a>")
                                Response.Write("&nbsp;</td>")

                                ' ShipVia
                                Response.Write("<td " & strToolTip & " rowspan='" & dRow.Length & "' align=left valign=top class='BorderRight " & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & "'>")
                                Response.Write("<a class='questions'  href='" & strAnchorPOItem & "'>" & Trim(dtItem.Rows(intLoop).Item("Shipvia")) & "</a>")
                                Response.Write("&nbsp;</td>")

                                ' Delivery 
                                Response.Write("<td " & strToolTip & " nowrap rowspan='" & dRow.Length & "' align=left valign=top class='BorderRight " & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & "'>")
                                Response.Write("<a class='questions'  href='" & strAnchorPOItem & "'>" & CommonFxn.DateCheck.DateToString(dtItem.Rows(intLoop).Item(IIf(blnShowCommercialInfo, "LatestDeliveryDt", "ShipTargetDt")), intDtFormat, True, False) & "</a>")
                                Response.Write("&nbsp;</td>")

                                ' Ex-Factory
                                Response.Write("<td " & strToolTip & " nowrap rowspan='" & dRow.Length & "' align=left valign=top class='BorderRight " & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & "'>")
                                Response.Write("<a class='questions'  href='" & strAnchorPOItem & "'>" & CommonFxn.DateCheck.DateToString(dtItem.Rows(intLoop).Item("ExFactory"), intDtFormat, True, False) & "</a>")
                                Response.Write("&nbsp;</td>")
                            End If
                            'Written By Virendra 09/2014
                            ' --- Show MRP Cells -----------------------------------------------
                            arrMRP = dtItem.Rows(intLoop).Item("POMRPMessage").ToString().Split("|")
                            strMRPMsg = arrMRP(0)
                            If IsMRPEnabled AndAlso (intPOTypeID = 21 OrElse intPOTypeID = 26) Then
                                If Trim(strMRPMsg) <> "" Then
                                    strAnchorMRP = "javascript:jsCallMasterForm(" & Chr(34) & "MRP" & Chr(34) & "," & Chr(34) & "302031000" & Chr(34) & "," & Chr(34) & Trim(dtItem.Rows(intLoop).Item("DtlRowID")) & Chr(34) & "," & 0 & ")"
                                    Response.Write("<td align=left valign=top class='BorderRight BorderTopSilver'>")
                                    Response.Write("<a href='" & strAnchorMRP & "' class='ErrorMessage XXSmall'>" & Trim(strMRPMsg) & "</a>&nbsp;</a>")
                                    Response.Write("</td>")
                                Else
                                    If arrMRP.Length > 1 Then
                                        strMRPMsg &= arrMRP(1)
                                    End If
                                    strAnchorMRP = "javascript:jsCallMasterForm(" & Chr(34) & "MRP" & Chr(34) & "," & Chr(34) & "302031000" & Chr(34) & "," & Chr(34) & Trim(dtItem.Rows(intLoop).Item("DtlRowID")) & Chr(34) & "," & 1 & "," & Chr(34) & ""
                                    If (arrMRP.Length > 2) Then
                                        strAnchorMRP &= Trim(arrMRP(2))
                                    End If
                                    strAnchorMRP &= Chr(34) & ")"
                                    Response.Write("<td align=left valign=top class='BorderRight BorderTopSilver'>")
                                    Response.Write("<a class='AncHomePage XXSmall' href='" & strAnchorMRP & "'>" & Trim(strMRPMsg) & "</a>&nbsp;</a>")
                                    Response.Write("<img title='General Order Tracking' style='cursor:pointer;' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/OrderTracking1.png' onclick='javascript:jsCallMasterForm(" & Chr(34) & "GOT" & Chr(34) & "," & Chr(34) & Trim(arrMRP(2)) & Chr(34) & ")'/>")
                                    Response.Write("</td>")
                                End If
                            ElseIf IsMRPEnabled Then
                                Response.Write("<td align=left valign=top class='BorderRight BorderTopSilver'>&nbsp;</td>")
                            End If
                            If intPOMode = 0 Then
                                '----- TnA Message ------------------------------------------------
                                strTnAMsg = Trim(dtItem.Rows(intLoop).Item("POTnAMessage"))
                                '------------------------------------------------------------------

                                ' --- Generate TnA ------------------------------------------------
                                blnGenerateTnA = Trim(strTnAMsg) = "" And Val(dtDtl.Rows(j).Item("IsTnAOwner")) > 0 _
                                    And Val(dtDtl.Rows(j).Item("Status")) = IIf(IsPOApprovalEnabled, 70, 0) And dtItem.Rows(intLoop).Item("Status") = 0 _
                                    And Val(dtItem.Rows(intLoop).Item("TnAWorkStarted")) < 1
                                ' ------------------------------------------------------------------

                                ' --- Show TnA Cells -----------------------------------------------
                                If Trim(strTnAMsg) <> "" Then
                                    Response.Write("<td align=left colspan='" & (2 + IIf(blnMoveTnA, 1, 0)) & "' valign=top class='BorderRight" & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & "' >")
                                    Response.Write("<a class='ErrorMessage XXSmall' href='" & strAnchorPOItem & "'>" & Trim(strTnAMsg) & "</a>&nbsp;</a>")
                                    Response.Write("</td>")
                                Else
                                    '' Generate Checkbox
                                    Response.Write("<td width='1%' align=center valign=top class='" & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & "' >")
                                    If blnGenerateTnA AndAlso blnBulkUpdateTnA Then
                                        strValue1 = CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("TnAGenerate_POEntryDt"), intDtFormat) _
                                            & Chr(7) & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("TnAGenerate_POReceiptDt"), intDtFormat) _
                                            & Chr(7) & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("TnAGenerate_BuyerPODt"), intDtFormat) _
                                            & Chr(7) & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("TnAGenerate_SystemDt"), intDtFormat)

                                        strValue2 = CommonFxn.DateCheck.DateToString(dtItem.Rows(intLoop).Item("TnAGenerate_21_DeliveryDt"), intDtFormat) _
                                            & Chr(7) & CommonFxn.DateCheck.DateToString(dtItem.Rows(intLoop).Item("TnAGenerate_22_ConfirmDelDt"), intDtFormat) _
                                            & Chr(7) & CommonFxn.DateCheck.DateToString(dtItem.Rows(intLoop).Item("TnAGenerate_23_ShipTargetDt"), intDtFormat) _
                                            & Chr(7) & CommonFxn.DateCheck.DateToString(dtItem.Rows(intLoop).Item("TnAGenerate_25_ETD"), intDtFormat) _
                                            & Chr(7) & CommonFxn.DateCheck.DateToString(dtItem.Rows(intLoop).Item("TnAGenerate_23_ExFactoryDt"), intDtFormat)

                                        strValue = Trim(dtItem.Rows(intLoop).Item("DtlRowID")) & "|" & Trim(strPORef) & " - " & Trim(strItemRef) _
                                            & "|" & Trim(strValue1) & "|" & Trim(strValue2)
                                        Response.Write("<input type='checkbox' id='chkGenerateTnASelect_" & intPOGenerateTnA & "' name='chkGenerateTnASelect_" & intPOGenerateTnA & "' value='" & Replace(Replace(strValue, ",", "~"), "'", "&#039;") & "' />")
                                        ''Response.Write("<input type='checkbox' id='chkGenerateTnA' name='chkGenerateTnA' value='" & Replace(Replace(strValue, ",", "~"), "'", "&#039;") & "' />")
                                        ''Response.Write("&nbsp;<a class='questext' href='javascript:SetCheckBox(document.Form1.chkGenerateTnA," & intPOGenerateTnA & ")'>Generate</a>&nbsp;")
                                        intPOGenerateTnA += 1
                                    Else : Response.Write("&nbsp;")
                                    End If
                                    Response.Write("</td>")
                                    'Response.Write("</a>")

                                    ''  TnA String
                                    Response.Write("<td nowrap align=left valign=top class='BorderRight" & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & "' >")
                                    If Not IsDBNull(dtItem.Rows(intLoop).Item("EndDt")) Then
                                        Response.Write("<div nowrap><a class='questext2' href='javascript:CallForm(" & Chr(34) & "CAL" & Chr(34) & ", " & Chr(34) & dtItem.Rows(intLoop).Item("DtlRowID") & Chr(34) & ", " & Chr(34) & IIf(intPOTypeID > 50, "302016000", "301016000") & Chr(34) & ")'>")

                                        ' Comment 
                                        intAllCommentCount = 0 : intUnreadCommentCount = 0 : strValue2 = ""
                                        strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/"

                                        intAllCommentCount = POFxn.POTnAHasComments(Trim(dtItem.Rows(intLoop).Item("DtlRowID")), CommonFxn.User.ID, POClass.CommentUnreadEnum.All, POClass.CommentForEnum.Anybody)
                                        If intAllCommentCount < 1 Then
                                            strValue1 &= "clipempty.gif"
                                        Else
                                            intUnreadCommentCount = POFxn.POTnAHasComments(Trim(dtItem.Rows(intLoop).Item("DtlRowID")), CommonFxn.User.ID, POClass.CommentUnreadEnum.UnreadOnly, POClass.CommentForEnum.ForMeOnly)
                                            If intUnreadCommentCount > 0 Then
                                                strValue1 &= "clipred.gif"
                                                strValue2 &= Format(intUnreadCommentCount, "#") & " of "
                                            Else : strValue1 &= "clip.gif"
                                            End If
                                            strValue2 &= Format(intAllCommentCount, "#") & " "
                                        End If
                                        strValue2 &= "Comments"
                                        Response.Write("&nbsp;<img style='cursor: pointer' alt='" & strValue2 & "' title='" & strValue2 & "' src='" & strValue1 & "' border='0' />")
                                        Response.Write("<span style='cursor: pointer' class='questions'>" & CommonFxn.DateCheck.DateToString(dtItem.Rows(intLoop).Item("EndDt"), intDtFormat, True, False) & "</span></a></div>")

                                    ElseIf blnGenerateTnA Then
                                        Response.Write("<a class='AncHomePage XXSmall' href='javascript:CallForm(" & Chr(34) & "TNA" & Chr(34) & ", " & Chr(34) & dtItem.Rows(intLoop).Item("DtlRowID") & Chr(34) & ", " & Chr(34) & IIf(intPOTypeID > 50, "302016000", "301016000") & Chr(34) & ")'>Generate</a>&nbsp;")
                                    Else : Response.Write("&nbsp;")
                                    End If
                                    Response.Write("</td>")

                                    ''  Move TnA
                                    If blnMoveTnA Then
                                        Response.Write("<td width='1%' align=left valign=top class='BorderRight" & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & "' >")
                                        If blnGenerateTnA Then
                                            strValue2 = "Convert(int, POHdr.[Status]) in (0,20,70) AND POItemHdr.[Status] in (0,20,70) " _
                                                & " And POHdr.CustomerID = '" & Trim(dtDtl.Rows(j).Item("CustomerID")) & "' " _
                                                & " And POItemDtl.ItemID = '" & Trim(dtItem.Rows(intLoop).Item("SubItemID")) & "' " _
                                                & " And POItemDtl.pRowID <> '" & Trim(dtItem.Rows(intLoop).Item("DtlRowID")) & "' "
                                            '' & " And POItemDtl.ColorID = '" & Trim(dtItem.Rows(intLoop).Item("SubColorID")) & "' "
                                            strValue = "javascript:MoveTnAOpenHelp(" & Chr(34) & strValue2 & Chr(34) & "," & Chr(34) & Trim(dtItem.Rows(intLoop).Item("DtlRowID")) & Chr(34) & ")"
                                            strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/redo.gif"
                                            Response.Write("<img style='cursor: pointer' alt='Move TnA...' title='Move TnA...' src='" & strValue1 & "' onclick='" & Replace(strValue, "'", "!~!") & "' />")
                                        Else : Response.Write("&nbsp;")
                                        End If
                                        Response.Write("</td>")
                                    End If
                                    ' Response.Write("</td>")
                                End If

                                Response.Write("<td width='1%' align=left valign=top class='BorderRight" & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & "' >")
                                If Not IsDBNull(dtItem.Rows(intLoop).Item("EndDt")) And CommonFxn.User.ContactType < 1 Then
                                    strValue = "javascript:CallForm(" & Chr(34) & "POTnAWIZ" & Chr(34) & "," & Chr(34) & Trim(dtItem.Rows(intLoop).Item("DtlRowID")) & Chr(34) & ", " & Chr(34) & IIf(intPOTypeID > 50, "302016000", "301016000") & Chr(34) & ")"
                                    strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/wizard.gif"
                                    Response.Write("<img style='cursor: pointer' alt='PO TnA Wizard...' title='PO TnA Wizard...' src='" & strValue1 & "' onclick='" & Trim(strValue) & "' />")
                                Else : Response.Write("&nbsp;")
                                End If
                                Response.Write("</td>")
                                ' ------------------------------------------------------------------

                                ' Remove Checkbox
                                If (blnHold Or blnApprove Or blnDelete) Then
                                    Response.Write("<td align='center' valign='top' class='BorderRightSilver" & IIf(blnPORepeat, "", " BorderTopSilver") & " XXSmall'>")

                                    If Not blnPORepeat And dtDtl.Rows(j).Item("TeamMode") > 0 Then
                                        strValue = Trim(dtDtl.Rows(j).Item("pRowID")) & "|" & Trim(strPORef)
                                        Response.Write("<input type='checkbox' id='chkSelect_" & iCheckbox & "' name='chkSelect_" & iCheckbox & "' value='" & Replace(Replace(strValue, ",", "~"), "'", "&#039;") & "' />")
                                        iCheckbox += 1
                                    End If
                                    Response.Write("&nbsp;</td>")
                                End If
                            End If

                        ElseIf intPOMode = 1 Then '' And dtActivity.Rows.Count > 0 Then     ' PO Track
                            dtActivity = GetActivities(dtItem.Rows(intLoop).Item("DtlRowID"))

                            For intAct = 0 To dtActivity.Rows.Count - 1

                                Response.Write("<td nowrap align=Left valign=top class='BorderRight " & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & IIf(intAct = dtActivity.Rows.Count - 1, " BorderRightSilver", " BorderRight") & "' >")

                                If Trim(dtActivity.Rows(intAct).Item("POTnARowID")) <> "" Then          ' Comment 
                                    strValue = "javascript:CallForm(" & Chr(34) & "COM" & Chr(34) & "," _
                                        & Chr(34) & Trim(dtActivity.Rows(intAct).Item("POTnARowID")) & Chr(34) & "," _
                                        & Chr(34) & "41" & Chr(34) & "," _
                                        & Chr(34) & Trim(dtDtl.Rows(j).Item("IIPONo")) _
                                                & " - " & FrontObject.removeZeros(dtItem.Rows(intLoop).Item("SetItemNo"), 2) _
                                                & " - " & Replace(Replace(Trim(dtActivity.Rows(intAct).Item("ActivityDescr")), "'", "&#039;"), Chr(34), "") _
                                                & Chr(34) & "," _
                                        & Chr(34) & "" & strCaptionBuyerPO & " No. - " & Replace(Trim(dtDtl.Rows(j).Item("BuyerPONo")), "'", "&#39;") & "; " _
                                                & "" & strCaptionTempPONo & " - " & Trim(dtDtl.Rows(j).Item("IIPONo")) & "; " _
                                                & "PO ID - " & FrontObject.removeZeros(dtDtl.Rows(j).Item("pRowID"), 3) & "; " _
                                                & "Customer - " & Replace(Trim(dtDtl.Rows(j).Item("Customer")), "'", "&#39;") & "; " _
                                                & "Vendor - " & Replace(Trim(dtDtl.Rows(j).Item("Vendor")), "'", "&#39;") & "; " _
                                                & "SKU - " & FrontObject.removeZeros(dtItem.Rows(intLoop).Item("SetItemNo"), 2) & "; " _
                                                & "Customer Item Description - " & Replace(Replace(Replace(Replace(dtItem.Rows(intLoop).Item("CustomerItemDescr"), Chr(34), ""), "'", "&#039;"), Chr(10), ""), Chr(13), "\n") & "; " _
                                                & "Customer Ref. - " & Replace(Replace(Trim(dtItem.Rows(intLoop).Item("CustomerItemRef")), Chr(34), ""), "'", "&#039;") & "; " _
                                                & "Vendor Ref. - " & Replace(Replace(Replace(Trim(dtItem.Rows(intLoop).Item("VendorItemRef")), "'", "&#039;"), Chr(34), ""), "\", "") & "; " _
                                                & "" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "31")) & " - " & Replace(Replace(Replace(Trim(dtItem.Rows(intLoop).Item("CustomerItemRef2")), Chr(34), ""), "'", "&#039;"), "\", "") & "; " _
                                                & "Activity - " & Replace(Replace(Replace(Trim(dtActivity.Rows(intAct).Item("ActivityDescr")), "'", "&#039;"), Chr(34), ""), "\", "") _
                                                & Chr(34) & ")"

                                    intAllCommentCount = 0 : intUnreadCommentCount = 0
                                    strValue1 = POFxn.GetCommentIcon("41", Trim(dtActivity.Rows(intAct).Item("POTnARowID")), intAllCommentCount, intUnreadCommentCount, CommonFxn.User.ID)
                                    strValue2 = IIf(intAllCommentCount < 1, "", IIf(intUnreadCommentCount < 1, "", Format(intUnreadCommentCount, "#") & " of ") & Format(intAllCommentCount, "#") & " ") & "Comments"
                                    Response.Write("&nbsp;<img style='cursor: pointer' alt='" & strValue2 & "' title='" & strValue2 & "' src='" & strValue1 & "' onclick='" & strValue & "' />")
                                End If
                                '----------------------

                                If Not IsDBNull(dtActivity.Rows(intAct).Item("ActualDt")) Then
                                    Response.Write("<img alt='Done' title='Done' border='0' src='" & IIf(CommonFxn.DateCheck.GetDatesDifference(dtActivity.Rows(intAct).Item("EstimatedDt"), dtActivity.Rows(intAct).Item("ActualDt")) >= 0, FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptIcon), FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptRed)) & "' />")
                                    Response.Write("<a class='" & IIf(CommonFxn.DateCheck.GetDatesDifference(dtActivity.Rows(intAct).Item("EstimatedDt"), dtActivity.Rows(intAct).Item("ActualDt")) >= 0, "questions", "ErrorMessage XXSmall") & "' href='javascript:CallForm(" & Chr(34) & "CAL" & Chr(34) & ", " & Chr(34) & dtItem.Rows(intLoop).Item("DtlRowID") & Chr(34) & ", " & Chr(34) & IIf(intPOTypeID > 50, "302016000", "301016000") & Chr(34) & ")'>")
                                    Response.Write("&nbsp;" & CommonFxn.DateCheck.DateToString(dtActivity.Rows(intAct).Item("ActualDt"), intDtFormat, True, False) & "</a>")
                                ElseIf Not IsDBNull(dtActivity.Rows(intAct).Item("EstimatedDt")) Then
                                    Response.Write("<img alt='Pending' title='Pending' border='0' src='" & IIf(CommonFxn.DateCheck.GetDatesDifference(dtActivity.Rows(intAct).Item("EstimatedDt"), Now) >= 0, FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.Hourglass), FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.HourglassMinus)) & "' />")
                                    Response.Write("<a class='" & IIf(CommonFxn.DateCheck.GetDatesDifference(dtActivity.Rows(intAct).Item("EstimatedDt"), Now) >= 0, "questions", "ErrorMessage XXSmall Bold") & "' href='javascript:CallForm(" & Chr(34) & "CAL" & Chr(34) & ", " & Chr(34) & dtItem.Rows(intLoop).Item("DtlRowID") & Chr(34) & ", " & Chr(34) & IIf(intPOTypeID > 50, "302016000", "301016000") & Chr(34) & ")'>")
                                    Response.Write("&nbsp;" & CommonFxn.DateCheck.DateToString(dtActivity.Rows(intAct).Item("EstimatedDt"), intDtFormat, True, False) & "</a>")
                                Else : Response.Write("&nbsp")
                                End If
                                Response.Write("</td>")
                            Next
                        End If
                        Response.Write("</tr>")
                        intRow += 1
                        strSetRowID = Trim(dtItem.Rows(intLoop).Item("pRowID"))
                        strPORowID = Trim(dtDtl.Rows(j).Item("pRowID"))
                        If InStr("__20__50__65__70__", "_" & Val(dtDtl.Rows(j).Item("Status")).ToString("00") & "_") > 0 Then intRework += 1
                        If InStr("__20__", "_" & Val(dtDtl.Rows(j).Item("Status")).ToString("00") & "_") > 0 Then intRework20 += 1
                    Next
                Next
                intLoop = IIf(blnShowSeason, 1, 0) + IIf(blnShowTheme, 1, 0) + IIf(blnShowItemBriefDescr, 1, 0)
                Response.Write("<tr><td class='FourPX BorderTopSilver' colspan='" & 15 + IIf(intPOMode = 2, 0, 1) + IIf(intPOMode = 0, 13 + intLoop + IIf(blnMoveTnA, 1, 0), IIf(intPOMode = 2, 10 + IIf(blnPO, 0, 2), 5 + dtActivity.Rows.Count + intLoop)) & "'>")
                Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='" & iCheckbox & "' />")
                Response.Write("<input type='hidden' id='hdCheckBoxCountGenerateTnA' name='hdCheckBoxCountGenerateTnA' value='" & intPOGenerateTnA & "' />")
                Response.Write("&nbsp;</td></tr>")
                Response.Write("</table>")

                ' ========== Fill Grid - Java Script =======================================================================
                Dim sbScript As New System.Text.StringBuilder
                sbScript.Append("<script type='text/javascript' language='javascript'>" & vbNewLine)

                ' ---------- Hide Theme & Item Brief Descr ------------------------------------
                intLoop = 2
                If Not blnShowItemBriefDescr Then
                    sbScript.Append("ShowTree('tdItemBriefDescr', false);" & vbNewLine)
                    intLoop -= 1
                End If

                If Not blnShowTheme Then
                    sbScript.Append("ShowTree('tdTheme', false);" & vbNewLine)
                    intLoop -= 1
                End If
                If (intLoop > 0) Then
                    sbScript.Append("var tdItemDescr = document.getElementById('tdItemDescr');" & vbNewLine)
                    sbScript.Append("tdItemDescr.colSpan = tdItemDescr.colSpan + " & intLoop & ";" & vbNewLine)
                End If
                ' -----------------------------------------------------------------------------

                ' ---------- TnA Generation ---------------------------------------------------
                If intPOGenerateTnA < 1 Then
                    'sbScript.Append("if(document.Form1.chkGenerateTnAAll != null)" & vbNewLine)
                    'sbScript.Append("   document.Form1.chkGenerateTnAAll.style.visibility = 'hidden';" & vbNewLine)
                    sbScript.Append("   SetAttributeByID('chkGenerateTnASelectAll', 'chk', 'visibility', 'hidden');" & vbNewLine)
                End If
                ' -----------------------------------------------------------------------------
                sbScript.Append("</script>" & vbNewLine)
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@FillGrid_JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
                ' ==========================================================================================================

                '' ========== Build Menu ====================================================================================
                '' --- Build Menu --------------------------------------------------------------
                'mnuBulkUpdate.Items.Clear()
                'Dim c1MenuItem As New C1MenuItem
                'c1MenuItem = FrontObject.CreateC1MenuItem(0, "Bulk Update", "")
                'mnuBulkUpdate.Items.Add(c1MenuItem)

                'If intPOMode = 0 Then
                '    FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 0, " &nbsp; Update PO CBM & Weight &nbsp; &nbsp; ", "javascript:CheckItemSelection('Are you sure to Update CBM & Weight From Item Master into the selected PO Nos.',99) ")
                '    If blnApprove Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 1, " &nbsp; Approve Purchase Order &nbsp; &nbsp; ", "javascript:CheckItemSelection('Are you sure to APPROVE & LOCK the selected PO Nos.',70) ")
                '    If intPOGenerateTnA > 0 Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 7, " &nbsp; Generate TnA &nbsp; &nbsp; ", "javascript:CheckItemSelection('Are you sure to Generate TnA for selected PO Nos?',101)")
                '    If blnHold Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 2, " &nbsp; Hold Purchase Order &nbsp; &nbsp; ", "javascript:CheckItemSelection('Are you sure to HOLD the selected PO Nos.',20) ")
                '    If blnApprove Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 3, " &nbsp; Cancel Purchase Order &nbsp; &nbsp; ", "javascript:CheckItemSelection('Are you sure to CANCEL the selected PO Nos.',50) ")
                '    If blnApprove Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 4, " &nbsp; Close Purchase Order &nbsp; &nbsp; ", "javascript:CheckItemSelection('Are you sure to CLOSE the selected PO Nos.?',65)")
                '    If blnDelete Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 5, " &nbsp; Delete Purchase Order &nbsp; &nbsp; ", "javascript:CheckItemSelection('Are you sure to DELETE the selected PO No.?',93)")
                '    If ((intRework > 0 And blnApprove) Or (intRework20 > 0 And blnHold)) Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 6, " &nbsp; Rework  ", "javascript:CheckItemSelection('Are you sure to OPEN the selected PO No.?',90)")
                'End If
                '' -----------------------------------------------------------------------------
                'Try
                '    mnuBulkUpdate.DisplayVisible = mnuBulkUpdate.Items(0).Items.Count > 0
                'Catch ex As Exception

                'End Try
                '' ==========================================================================================================

            Else
                Dim strSql, strValue, strValue1, strValue2, strTnAMsg, strAnchorPOEntry, strAnchorPOItem, strPORowID, strSetRowID, strErrorInRelation, strToolTip, strMRPMsg, strAnchorMRP As String
                Dim strPORef, strItemRef, strItemBody As String
                Dim j, intLoop, intRow, intPOTypeID, intExporterMode, intAct, intPOGenerateTnA, iVal, _
                    intRework, intRework20, intInspReportCount, intShippingCount, intAllCommentCount, intUnreadCommentCount, iCheckbox As Integer
                Dim blnPORepeat, blnSetRepeat, blnItemWiseSqn As Boolean
                Dim dtActivity As DataTable
                Dim dRow(), dRow0() As DataRow
                Dim blnPO, blnShowCustomer, blnShowVendor, blnShowSeason, blnShowItemBriefDescr, blnShowTheme, blnGenerateTnA As Boolean

                intRework = 0 : intRework20 = 0 : iCheckbox = 0
                blnItemWiseSqn = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~28")) > 0
                ' -- Parse PO Type --------------------------------------------------------
                blnPO = Val(strPOTypes) = 900012
                intExporterMode = 1
                If Not blnPO Then
                    j = dtDtl.Select("POTypeID < 20 Or (POTypeID > 40 And POTypeID < 50) ").Length  ' Coordination Order
                    intLoop = dtDtl.Select("POTypeID > 20 And POTypeID < 30 ").Length               ' Sales Order
                    If j > 0 And intLoop > 0 Then
                        intExporterMode = 3
                    ElseIf j < 1 And intLoop > 0 Then
                        intExporterMode = 2
                    End If
                End If
                ' -------------------------------------------------------------------------

                intActivityColumns = FrontObject.RetrieveInfo("PoTrackingConfig", "RepID = '045' And UserID = '" & CommonFxn.User.ID & "'", "ISNULL(COUNT(*),0)")
                dtActivity = GetActivities()
                blnShowSeason = blnShowItemBriefDescr = blnShowTheme = False
                blnShowSeason = dtDtl.Select("ISNULL(SeasonDescr,'')<>''").Length > 0

                Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

                ' ---------------- Heading -----------------------------------------------------------------
                Response.Write("<tr>")
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftSilver BorderBottomWhite BorderTopSilver' colspan='" & IIf(intPOMode = 2, IIf(blnPO, 8, 11), 11 + IIf(blnShowSeason, 1, 0)) & "'>PO Details</td>")
                If intPOMode = 2 Then
                    Response.Write("<td nowrap align='right' valign='middle' class='silver Bold XXSmall BorderBottomWhite BorderTopSilver'>")
                    Response.Write("<img style='cursor: pointer'  alt='Help for Error in Relations' onclick='javascript:RelationLegend()' src='../sysImages/question.gif' name='imgHelpIcon' id='imgHelpIcon' />")
                    Response.Write("&nbsp;</td>")
                End If
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderRightWhite BorderBottomWhite BorderTopSilver' colspan='" & IIf(intPOMode = 2, 6, 2) & "'>Team Details</td>")
                Response.Write("<td id='tdItemDescr' name='tdItemDescr' nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderBottomWhite BorderTopSilver' colspan='" & IIf(intPOMode = 2, 6, 9) & "'>Item Details</td>")
                '-------------------------------------------------------------------------------------------

                If intPOMode = 0 Or intPOMode = 2 Then                                       ' PO Nav & Transfer
                    Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderBottomWhite BorderTopSilver' colspan='" & IIf(intPOMode = 2, 4, 7 + IIf(blnMoveTnA, 1, 0)) + IIf(IsMRPEnabled, 1, 0) & "'>Deliveries</td>")
                    '----------------------------------------------------------------------------------------------
                    If intPOMode = 0 And (blnHold Or blnApprove Or blnDelete) Then
                        Response.Write("<td rowspan=2 valign=middle align=center class='silver Bold XXSmall BorderLeftWhite BorderRightSilver BorderTopSilver'>Select")
                        Response.Write("<br /><input type='checkbox' name='chkSelectAll' id='chkSelectAll' value='1' onclick=SetArrayNValueByID('chkSelect','chk',this.checked,'hdCheckBoxCount',true) />")
                        '' Response.Write("<br /><input type='checkbox' name='chkAll' id='chkAll' value='1' onclick='checkAll(document.Form1.chkRemAdd, this.checked)'>")
                        Response.Write("</TD>")
                    End If
                Else
                    Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderBottomWhite BorderTopSilver BorderRightWhite' colspan='1'>Deliveries</td>")
                    If intPOMode = 1 And dtActivity.Rows.Count > 0 Then     ' PO Track
                        Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightSilver BorderBottomWhite BorderTopSilver' colspan='" & dtActivity.Rows.Count & "'>")
                        Response.Write("<a class='AncHomePage' href='javascript:AddActivity()'>&nbsp;T &amp; A&nbsp;</a>")
                        Response.Write("</td>")
                    End If
                End If
                Response.Write("</tr>")

                Response.Write("<tr>")



                Response.Write("<td align='center' valign='middle' colspan='" & (4 + IIf(intPOMode = 2, 0, 1)) & "' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall'>&nbsp;</td>")
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Po Received Date</td>") '' Added By Niraj 28 Mar 2015
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>" & strCaptionBuyerPO & " No.</td>")

                ' Temporary PO No.
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>")
                Response.Write("<input type='hidden' name='hdPORowID' id='hdPORowID' value=''>")
                Response.Write("<input type='hidden' name='hdPOTeamMode' id='hdPOTeamMode' value=''>")
                Response.Write("<input type='hidden' name='hdPOTypeID' id='hdPOTypeID' value=''>")
                Response.Write(strCaptionTempPONo & "</td>")

                If intPOMode = 2 Then               ' PO Transfer
                    ' Customer
                    Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>")
                    Response.Write("<input type='text' name='txtCustomerDescr' id='txtCustomerDescr' value='' readOnly style='height: 0px; width: 0px' />")
                    Response.Write("<input type='hidden' name='hdCustomerID' id='hdCustomerID' value=''>")
                    Response.Write(IIf(blnPO, "Company", "Customer") & "</td>")

                    If Not blnPO Then
                        ' Customer's Department
                        Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>")
                        Response.Write("<input type='text' name='txtCustomerDeptDescr' id='txtCustomerDeptDescr' value='' readOnly style='height: 0px; width: 0px'>")
                        Response.Write("<input type='hidden' name='hdCustomerDeptID' id='hdCustomerDeptID' value=''>")
                        Response.Write("<input type='text' name='txtCustomerDeptDescr1' id='txtCustomerDeptDescr1' value='' readOnly style='height: 0px; width: 0px'>")
                        Response.Write("<input type='hidden' name='hdCustomerDeptID1' id='hdCustomerDeptID1' value=''>")
                        Response.Write("Department</td>")

                        ' Buyer
                        Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>")
                        Response.Write("<input type='text' name='txtBuyerDescr' id='txtBuyerDescr' value='' readOnly style='height: 0px; width: 0px'>")
                        Response.Write("<input type='hidden' name='hdBuyerID' id='hdBuyerID' value=''>")
                        Response.Write("<input type='hidden' name='hdBuyerID1' id='hdBuyerID1' value=''>")
                        Response.Write("<input type='text' name='txtBuyerDescr1' id='txtBuyerDescr1' value='' readOnly style='height: 0px; width: 0px'>")
                        Response.Write("Buyer</td>")
                    End If

                    ' Vendor
                    Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>")
                    Response.Write("<input type='text' name='txtVendorDescr' id='txtVendorDescr' value='' readOnly style='height: 0px; width: 0px'>")
                    Response.Write("<input type='hidden' name='hdVendorID' id='hdVendorID' value=''>")
                    Response.Write("<input type='hidden' name='hdVendorID1' id='hdVendorID1' value=''>")
                    Response.Write("<input type='text' name='txtVendorDescr1' id='txtVendorDescr1' value='' style='height: 0px; width: 0px' onfocus='javascript:SetALLSubTeamDescr(txtVendorDescr, txtVendorDescr1, hdVendorID, hdVendorID1, hdVendorUsage)'>")
                    Response.Write("<input type='hidden' name='hdVendorUsage' id='hdVendorUsage' value='' />")
                    If intMode > 0 And intExporterMode < 3 Then
                        Response.Write("<a class='AncHomePage XXSmall' href='javascript:OpenHelp(" & IIf(intExporterMode = 2, "791", "209") & "," & Chr(34) & "txtVendorDescr1" & Chr(34) & "," & Chr(34) & "hdVendorID1" & Chr(34) & ",0)'>")
                    End If
                    Response.Write(IIf(intExporterMode = 2, "Company", "Vendor") & "</td>")

                    ' Vendor's Merchandiser
                    Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall'>")
                    Response.Write("<input type='text' name='txtVendMerchDescr' id='txtVendMerchDescr' value='' readOnly style='height: 0px; width: 0px'>")
                    Response.Write("<input type='hidden' name='hdVendMerchID' id='hdVendMerchID' value=''>")
                    Response.Write("<input type='hidden' name='hdVendMerchID1' id='hdVendMerchID1' value=''>")
                    Response.Write("<input type='text' name='txtVendMerchDescr1' id='txtVendMerchDescr1' value='' readOnly style='height: 0px; width: 0px'>")
                    Response.Write("Vendor's<br />Contact<br />Person</td>")

                    ' Team
                    Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderRightWhite'>")
                    Response.Write("<input type='text' name='txtTeamDescr' id='txtTeamDescr' value='' readOnly style='height: 0px; width: 0px'>")
                    Response.Write("<input type='hidden' name='hdTeamID' id='hdTeamID' value=''>")
                    Response.Write("<input type='hidden' name='hdTeamID1' id='hdTeamID1' value=''>")
                    Response.Write("<input type='text' name='txtTeamDescr1' id='txtTeamDescr1' value='' style='height: 0px; width: 0px' onfocus='javascript:SetALLTeamDescr()'>")
                    If intMode > 0 Then
                        Response.Write("<a class='AncHomePage XXSmall' href='javascript:OpenHelp(350," & Chr(34) & "txtTeamDescr1" & Chr(34) & "," & Chr(34) & "hdTeamID1" & Chr(34) & ",0)'>")
                    End If
                    Response.Write("" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "</a></td>")

                    ' Coordinator
                    Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>")
                    Response.Write("<input type='text' name='txtCoordinator' id='txtCoordinator' value='' readOnly style='height: 0px; width: 0px'>")
                    Response.Write("" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")) & "</td>")

                    ' MR
                    Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>")
                    Response.Write("<input type='text' name='txtMRTeamDescr' id='txtMRTeamDescr' value='' readOnly style='height: 0px; width: 0px'>")
                    Response.Write("<input type='hidden' name='hdMRTeamID' id='hdMRTeamID' value=''>")
                    Response.Write("<input type='hidden' name='hdMRTeamID1' id='hdMRTeamID1' value=''>")
                    Response.Write("<input type='text' name='txtMRTeamDescr1' id='txtMRTeamDescr1' value='' style='height: 0px; width: 0px' onfocus='javascript:SetALLSubTeamDescr(txtMRTeamDescr, txtMRTeamDescr1, hdMRTeamID, hdMRTeamID1)'>")
                    If intMode > 0 Then
                        Response.Write("<a class='AncHomePage XXSmall' href='javascript:OpenHelp(248," & Chr(34) & "txtMRTeamDescr1" & Chr(34) & "," & Chr(34) & "hdMRTeamID1" & Chr(34) & ",0)'>")
                    End If
                    Response.Write(Replace(Replace(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01"), " ", "<br />"), "'", "&#39;") & "</a></td>")

                    ' QR
                    Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>")
                    Response.Write("<input type='text' name='txtQRTeamDescr' id='txtQRTeamDescr' value='' readOnly style='height: 0px; width: 0px'>")
                    Response.Write("<input type='hidden' name='hdQRTeamID' id='hdQRTeamID' value=''>")
                    Response.Write("<input type='hidden' name='hdQRTeamID1' id='hdQRTeamID1' value=''>")
                    Response.Write("<input type='text' name='txtQRTeamDescr1' id='txtQRTeamDescr1' value='' style='height: 0px; width: 0px' onfocus='javascript:SetALLSubTeamDescr(txtQRTeamDescr, txtQRTeamDescr1, hdQRTeamID, hdQRTeamID1)'>")
                    '' Response.Write("<input type='text' name='txtQRTeamDescr1' id='txtQRTeamDescr1' value='' style='height: 0px; width: 0px' onfocus='javascript:SetALLSubTeamDescr(txtQRTeamDescr, txtQRTeamDescr1, hdQRTeamID, hdQRTeamID1, hdQRTeamUsage)'>")
                    Response.Write("<input type='hidden' name='hdQRTeamUsage' id='hdQRTeamUsage' value=''>")

                    If intMode > 0 Then
                        Response.Write("<a class='AncHomePage XXSmall' href='javascript:OpenHelp(249," & Chr(34) & "txtQRTeamDescr1" & Chr(34) & "," & Chr(34) & "hdQRTeamID1" & Chr(34) & ",0)'>")
                    End If
                    Response.Write(Replace(Replace(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03"), " ", "<br />"), "'", "&#39;") & "</a></td>")

                    ' LR
                    Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>")
                    Response.Write("<input type='text' name='txtLRTeamDescr' id='txtLRTeamDescr' value='' readOnly style='height: 0px; width: 0px'>")
                    Response.Write("<input type='hidden' name='hdLRTeamID' id='hdLRTeamID' value=''>")
                    Response.Write("<input type='hidden' name='hdLRTeamID1' id='hdLRTeamID1' value=''>")
                    Response.Write("<input type='text' name='txtLRTeamDescr1' id='txtLRTeamDescr1' value='' style='height: 0px; width: 0px' onfocus='javascript:SetALLSubTeamDescr(txtLRTeamDescr, txtLRTeamDescr1, hdLRTeamID, hdLRTeamID1, hdLRTeamUsage)'>")
                    Response.Write("<input type='hidden' name='hdLRTeamUsage' id='hdLRTeamUsage' value=''>")

                    If intMode > 0 Then
                        Response.Write("<a class='AncHomePage XXSmall' href='javascript:OpenHelp(250," & Chr(34) & "txtLRTeamDescr1" & Chr(34) & "," & Chr(34) & "hdLRTeamID1" & Chr(34) & ",0)'>")
                    End If
                    Response.Write(Replace(Replace(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02"), " ", "<br />"), "'", "&#39;") & "</a></td>")

                    ' QPA
                    Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>")
                    Response.Write("<input type='text' name='txtQPATeamDescr' id='txtQPATeamDescr' value='' readOnly style='height: 0px; width: 0px'>")
                    Response.Write("<input type='hidden' name='hdQPATeamID' id='hdQPATeamID' value=''>")
                    Response.Write("<input type='hidden' name='hdQPATeamID1' id='hdQPATeamID1' value=''>")
                    Response.Write("<input type='text' name='txtQPATeamDescr1' id='txtQPATeamDescr1' value='' style='height: 0px; width: 0px' onfocus='javascript:SetALLSubTeamDescr(txtQPATeamDescr, txtQPATeamDescr1, hdQPATeamID, hdQPATeamID1)'>")
                    If intMode > 0 Then
                        Response.Write("<a class='AncHomePage XXSmall' href='javascript:OpenHelp(251," & Chr(34) & "txtQPATeamDescr1" & Chr(34) & "," & Chr(34) & "hdQPATeamID1" & Chr(34) & ",0)'>")
                    End If
                    Response.Write(Replace(Replace(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04"), " ", "<br />"), "'", "&#39;") & "</a></td>")

                Else
                    Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>" & IIf(blnPO, "Company", "Customer") & "</td>")
                    Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>" & IIf(intExporterMode = 2, "Company", "Vendor") & "</td>")
                    If blnShowSeason Then Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall'>Season</td>")
                    Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderRightWhite'>Order<br/>Type</td>")
                    Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>" & Replace(Replace(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01"), " ", "<br />"), "'", "&#39;") & "</td>")
                    Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>" & Replace(Replace(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03"), " ", "<br />"), "'", "&#39;") & "</td>")
                End If

                Response.Write("<td align='center' valign='middle' colspan='4' class='silver BorderRightWhite Bold XXSmall'>&nbsp;</td>")
                Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & Replace("Set " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~11~11")), " ", "<br />") & "</td>")
                Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Order<br />Quantity</td>")
                Response.Write("<td id='extdItemBriefDescr' name='extdItemBriefDescr' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~22")) & "</td>")
                Response.Write("<td id='extdTheme' name='extdTheme' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "</td>")
                If intPOMode <> 2 Then
                    Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>" & Replace(Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~11~11")), " ", "<br />") & "</td>")
                    Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Particulars</td>")
                    Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Quantity<br />per Set</td>")
                End If
                If intPOMode = 1 Then
                    Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Port of<br />Discharge</td>")
                End If
                If intPOMode = 0 Or intPOMode = 2 Then                                       ' PO Nav & Transfer
                    Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Port of<br />Discharge</td>")
                    Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Ship<br />Via</td>")
                    Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & IIf(blnShowCommercialInfo, "22", "23"))) & "</td>")
                    Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & "</td>")
                    '--------- MRP Header cell ---------------------------------'
                    If (IsMRPEnabled) Then
                        Response.Write("<td align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>MRP</td>")

                    End If
                    If intPOMode = 0 Then
                        Response.Write("<td colspan='" & (3 + IIf(blnMoveTnA, 1, 0)) & "' align='center' valign='middle' class='silver Bold XXSmall'>T &amp; A")
                        '' Response.Write("<br /><input type='checkbox' name='chkGenerateTnAAll' id='chkGenerateTnAAll' value='1' onclick='checkAll(document.Form1.chkGenerateTnA, this.checked, true)' />")
                        If blnBulkUpdateTnA Then Response.Write("<br /><input type='checkbox' name='chkGenerateTnASelectAll' id='chkGenerateTnASelectAll' value='1'  onclick=SetArrayNValueByID('chkGenerateTnASelect','chk',this.checked,'hdCheckBoxCountGenerateTnA',true) />")
                        Response.Write("</td>")
                    End If


                ElseIf intPOMode = 1 And dtActivity.Rows.Count > 0 Then     ' PO Track
                    For intAct = 0 To dtActivity.Rows.Count - 1
                        Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall " & IIf(intAct = dtActivity.Rows.Count - 1, "BorderRightSilver", "BorderRightWhite") & "'>" & dtActivity.Rows(intAct).Item("ActivityDescr") & "</td>")
                    Next
                End If
                Response.Write("</tr>")
                ' ------------------------------------------------------------------------------------------

                '----------------------------- Columns Value -----------------------------------------------
                strPORowID = "" : strPORef = "" : intRow = 0 : intPOGenerateTnA = 0
                For j = 0 To dtDtl.Rows.Count - 1
                    intPOTypeID = Val(dtDtl.Rows(j).Item("POTypeID"))
                    blnShowCustomer = intPOTypeID < 50
                    blnShowVendor = intPOTypeID < 10 Or intPOTypeID > 40
                    intInspReportCount = 0 : intShippingCount = 0 : strErrorInRelation = ""

                    strItemRef = ""
                    If blnItemWiseSqn Then
                        If blnShowCustomer Then
                            strItemRef = "ISNULL(Hdr.CustomerItemRef,'')"
                        Else
                            strItemRef = "ISNULL(Hdr.VendorItemRef,'')"
                        End If
                        strItemRef = "(CASE WHEN " & strItemRef & " <> '' THEN " & strItemRef & " WHEN ISNULL(Hdr.ItemID,'') = '' THEN ISNULL(Hdr.ItemSet,'') ELSE (CASE WHEN Hdr.SRID is Null then ISNULL(Itm.ItemNo, '') ELSE ISNULL(ItemM.ItemNo,'') END) END), ISNULL(GenMst.MainDescr,''), "
                    End If

                    ' -- Load PO Item Details ------------------------------------------
                    strSql = "Select ISNULL(Hdr.pRowID,'') as pRowID, POHdr.pRowID AS POID, ISNULL(Hdr.ItemID,'') as SetItemID, " & _
                        " ISNULL(Hdr.ItemSet,'') As ItemSet, ISNULL(Hdr.CustomerItemRef,'') As CustomerItemRef, ISNULL(Hdr.CustomerItemRef2,'') As CustomerItemRef2, " & _
                        " ISNULL(Hdr.VendorItemRef,'') As VendorItemRef, ISNULL(Hdr.CustomerItemDescr,'') As CustomerItemDescr, ISNULL(GenCompos.MainDescr,'') As ComposDescr, " & _
                        " ISNULL(Hdr.Qty,0) As Qty, " & _
                        " Hdr.DeliveryDt, Hdr.ConfirmDelDt, Hdr.ShipTargetDt, " & _
                        " Hdr.ExFactory, Hdr.ExtendedDt, Hdr.InStoreDate, Hdr.InDCDate, " & _
                        " ISNULL(Hdr.ExtendedDt,ISNULL(Hdr.ConfirmDelDt,Hdr.DeliveryDt)) As LatestDeliveryDt, " & _
                        " ISNULL(Hdr.ETD,ISNULL(Hdr.ExtendedDt,ISNULL(Hdr.ConfirmDelDt,Hdr.DeliveryDt))) As ETD, " & _
                        " " & _
                        " Hdr.DeliveryDt As TnAGenerate_21_DeliveryDt, " & _
                        " ISNULL(Hdr.ConfirmDelDt,Hdr.DeliveryDt) As TnAGenerate_22_ConfirmDelDt, " & _
                        " ISNULL(Hdr.ShipTargetDt,ISNULL(Hdr.ETD,ISNULL(Hdr.ConfirmDelDt,Hdr.DeliveryDt))) As TnAGenerate_23_ShipTargetDt, " & _
                        " ISNULL(Hdr.ETD,ISNULL(Hdr.ShipTargetDt,ISNULL(Hdr.ConfirmDelDt,Hdr.DeliveryDt))) As TnAGenerate_25_ETD, " & _
                        " ISNULL(Hdr.ExFactory,ISNULL(Hdr.ConfirmDelDt,Hdr.DeliveryDt)) As TnAGenerate_23_ExFactoryDt, " & _
                        " " & _
                        " ISNULL(shp.MainDescr,'') As ShipmentTerm, ISNULL(gdShipVia.MainDescr, '') As ShipVia, " & _
                        " ISNULL(gdLoading.MainDescr, '') as PortofLoading, " & _
                        " ISNULL(gdDischarge.MainDescr, '') as PortofDischarge, ISNULL(Hdr.Destination,'') As Destination, " & _
                        " (Select Count(*) From POItemHdrDeliveryExtension DlyExtn Where DlyExtn.POItemHdrID = Hdr.pRowID) As NoOfExtension, " & _
                        " (Select Count(*) from Enclosures e1 Where e1.ContextType = '52' And e1.ContextID = Hdr.pRowID) As EnclCount, " & _
                        " 0 as RemoveFlag, " & _
                        " SetItemNo = (Case When Hdr.SRID is Null then ISNULL(Itm.ItemNo, '') Else ISNULL(ItemM.ItemNo,'') End), " & _
                        " ISNULL(Itm.ProdID, '') as ProdID, ISNULL(Itm.TnAID, '') as SetTnaID, " & _
                        " ISNULL(Dtl.pRowID,'') as DtlRowID, ISNULL(Dtl.ItemID,'') as SubItemID,  " & _
                        " ISNULL(Dtl.QtySet,0) as QtySet, " & _
                        " ItemNo = (Case When Hdr.SRID is Null then ISNULL(DtlItm.ItemNo,'') Else ISNULL(ItemM.ItemNo,'') End),  " & _
                        " ISNULL(Itm.ProdID, '') as ProdID, ISNULL(DtlItm.TnAID,ISNULL(cust.WorkFlowID,ISNULL(gdProd.ChrVal2,''))) as TnaID, " & _
                        " ISNULL(Dtl.QCQty, 0) as QCQty, Dtl.StartDt, Dtl.EndDt, ISNULL(Hdr.Status,0) as Status, " & _
                        " Particulars = (Case When Hdr.SRID is Null then ISNULL(DtlItm.ItemDescr,'') Else ISNULL(SmplR.ItemDescr,'') End), " & _
                        " ISNULL(DtlItm.ImageName,'') As ItemImageName, " & _
                        " ISNULL(Hdr.ColorID,'') As SetColorID, ISNULL(GenMst.MainDescr,'') As ColorDescr, " & _
                        " ISNULL(Dtl.ColorID,'') As SubColorID, ISNULL(genClr.MainDescr,'') As ColorDescrDtl, " & _
                        " ISNULL(Hdr.POItemCancelReasonID, '') as POItemCancelReasonID, " & _
                        " ISNULL(gdCancelReason.MainDescr, ISNULL(Hdr.POItemCancelReasonDescr,'')) as POItemCancelReasonDescr, " & _
                        " ISNULL(Hdr.HotStatus,0) As HotStatus, " & _
                        " ISNULL(DtlItm.BaseMatID,'') As BaseMatID, ISNULL(mm.ItemDescr,'') As BaseMatDescr, " & _
                        " ISNULL(Itm.ItemBriefDescr,'') As ItemBriefDescr, ISNULL(genTheme.MainDescr,'') As Theme, ISNULL(GenSeason.MainDescr, '') as SeasonDescr, " & _
                        " [dbo].[POTnAWorkStatusEx](Dtl.pRowID,0) As TnAWorkStarted, " & _
                        " ISNULL(dbo.GetPOTnAMessage(Dtl.pRowID, 0),'') As POTnAMessage,ISNULL(dbo.GetPOMRPMessage(Dtl.pRowID),'') As POMRPMessage " & _
                        " From POHdr " & _
                        " Left Join POItemHdr Hdr on POHdr.pRowID = Hdr.POID " & _
                        " Left Join AssoHeader cust on cust.pRowID = POHdr.CustomerID " & _
                        " Left Join ItemMst Itm On Itm.pRowID = Hdr.ItemID  " & _
                        " Left Join POItemDtl Dtl  On Dtl.POItemHdrID = Hdr.pRowID " & _
                        " Left Join ItemMst DtlItm On DtlItm.pRowID = Dtl.ItemID  " & _
                        " Left join gdProduct gdProd On gdProd.pGenRowID = DtlItm.ProdID " & _
                        " Left outer join vwMaterialMst mm On mm.pRowID = DtlItm.BaseMatID " & _
                        " Left Join SampleRqstHdr SmplR on SmplR.pRowID = Hdr.SRID " & _
                        " Left Join ItemMst ItemM on ItemM.pRowID = SmplR.ItemID " & _
                        " Left join gdProduct gdProduct On gdProduct.pGenRowID = Itm.ProdID " & _
                        " Left Join GenMst shp On shp.pGenRowID = POHdr.ShipmentTerms " & _
                        " Left join GenMst gdShipVia On gdShipVia.pGenRowID = Hdr.ShipModeID " & _
                        " Left Join GenMst gdLoading On gdLoading.pGenRowID = Hdr.PortofLoadingID " & _
                        " Left Join GenMst gdDischarge On gdDischarge.pGenRowID = Hdr.PortofDischargeID " & _
                        " Left join GenMst gdUnitID On gdUnitID.pGenRowID = Hdr.UnitID  " & _
                        " Left join GenMst On GenMst.pGenRowID = Hdr.ColorID And GenMst.GenID = '010' " & _
                        " Left join GenMst genClr On genClr.pGenRowID = Dtl.ColorID And genClr.GenID = '010' " & _
                        " Left Join GenMst gdCancelReason On gdCancelReason.GenID = '345' And gdCancelReason.pGenRowID = Hdr.POItemCancelReasonID " & _
                        " Left join GenMst genTheme On genTheme.pGenRowID = Itm.ThemeID And genTheme.GenID = '007' " & _
                        " Left Join GenMst GenSeason On GenSeason.pGenRowID = Itm.SeasonID " & _
                        " Left Join GenMst GenCompos On GenCompos.pGenRowID = Itm.ComposID " & _
                        " Where POHdr.pRowID = '" & dtDtl.Rows(j).Item("pRowID") & "' "

                    ' ------------------------------------------------------------------
                    '---------Advance Search----------------------------------------
                    ' -- Order Action ----------------------------------------
                    Select Case Val(arrParamString(27))
                        '============================ Added By Vinay Rai for MRP Action =================================================  

                        Case 100        ' MRP not generated
                            strSql &= " and (Select Count(pRowID) from POMRPHdr where poItemDtlID=Dtl.pRowID)<1 "
                        Case 101        ' MRP generated but pending to verify
                            strSql &= " and (Select Count(MRP.pRowID) from POMRPHdr MRP where MRP.poItemDtlID=Dtl.pRowID and MRP.Status in ('00','20'))>0 "
                        Case 102        ' MRP verified but pending to approve
                            strSql &= " and (Select Count(MRP.pRowID) from POMRPHdr MRP where MRP.poItemDtlID=Dtl.pRowID and MRP.Status ='75')>0 "
                        Case 103        ' Pending to purchase order for materials (Customer Po wise)
                            strSql &= "  "
                        Case 103        ' Pending to purchase order for materials (Customer Po wise)
                            strSql &= " and (Select Count(Mat.pRowID) from POMaterialAllocationDtl Mat where  Mat.poItemDtlID =Dtl.pRowID) <1 "

                        Case Else       ' ALL
                            ' DO Nothing
                    End Select
                    '============================ End Of MRP Action ====================================================================
                    ' -- End - Order Action ----------------------------------
                    strSql &= " ORDER BY " & strItemRef & " Hdr.pRowID "

                    ' -- Load PO Usage -------------------------------------------------
                    If intPOMode = 2 Then
                        ' PO Usage in Inspection Report
                        strSql &= "         " & Chr(253) & "            " & _
                            " Select Count(*) As Cnt From QRPOItemDtl QRItem " & _
                            " Inner Join POItemDtl on POItemDtl.pRowID = QRItem.POItemDtlRowID " & _
                            " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                            " Where POItemHdr.POID = '" & dtDtl.Rows(j).Item("pRowID") & "' "
                        ' Load PO Usage in Invoice & Initial Consolidation
                        strSql &= "         " & Chr(253) & "            " & _
                            " Select Sum(cnt) As Cnt From (Select Count(*) As Cnt From VesselPOItemDtl VesselPO " & _
                            " Inner Join POItemHdr on POItemHdr.pRowID = VesselPO.POItemHdrRowID " & _
                            " Where POItemHdr.POID = '" & dtDtl.Rows(j).Item("pRowID") & "' " & _
                            "               UNION                " & _
                            " Select Count(*) As Cnt From InvoicePODtl InvoicePO " & _
                            " Inner Join POItemHdr on POItemHdr.pRowID = InvoicePO.POItemHdrID " & _
                            " Where POItemHdr.POID = '" & dtDtl.Rows(j).Item("pRowID") & "') tbl "
                    End If
                    ' ------------------------------------------------------------------

                    Dataset = CommonFxn.GetData(strSql)
                    dtItem = Dataset.Tables(0)

                    If Dataset.Tables.Count > 1 Then
                        intInspReportCount = Dataset.Tables(1).Rows(0).Item("Cnt")
                        intShippingCount = Dataset.Tables(2).Rows(0).Item("Cnt")
                        strErrorInRelation = CheckTeamRelation(dtDtl.Rows(j).Item("TeamID"), dtDtl.Rows(j).Item("MRTeam"), dtDtl.Rows(j).Item("LRID"), dtDtl.Rows(j).Item("QRID"), dtDtl.Rows(j).Item("QPAID"), dtDtl.Rows(j).Item("CustomerID"), dtDtl.Rows(j).Item("VendorID"), dtDtl.Rows(j).Item("CustomerDepartmentID"), dtDtl.Rows(j).Item("MerchendiserID"), intPOTypeID)
                    End If

                    strPORef = IIf(Trim(dtDtl.Rows(j).Item("BuyerPONo")) <> "", Trim(dtDtl.Rows(j).Item("BuyerPONo")), IIf(Trim(dtDtl.Rows(j).Item("IIPONo")) <> "", Trim(dtDtl.Rows(j).Item("IIPONo")), FrontObject.removeZeros(Trim(dtDtl.Rows(j).Item("pRowID")), 3)))

                    strSetRowID = "" : strItemRef = "" : strItemBody = ""
                    For intLoop = 0 To Math.Max(1, dtItem.Rows.Count) - 1
                        blnPORepeat = dtDtl.Rows(j).Item("pRowID") = Trim(strPORowID)
                        blnSetRepeat = dtItem.Rows(intLoop).Item("pRowID") = Trim(strSetRowID)
                        dRow = dtItem.Select("pRowID = '" & dtItem.Rows(intLoop).Item("pRowID") & "' ")

                        strAnchorPOEntry = "javascript:CallForm(" & Chr(34) & "BPO" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & ", " & Chr(34) & IIf(intPOTypeID > 50, "302015000", "301015000") & Chr(34) & ")"

                        If Trim(dtItem.Rows(intLoop).Item("pRowID")) = "" Then
                            strAnchorPOItem = strAnchorPOEntry
                        Else
                            strAnchorPOItem = "javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," & Chr(34) & dtItem.Rows(intLoop).Item("pRowID") & Chr(34) & ", " & Chr(34) & IIf(intPOTypeID > 50, "302015000", "301015000") & Chr(34) & ")"
                        End If

                        Response.Write("<tr>")

                        If Not blnPORepeat Then
                            ' Icon
                            Response.Write("<td nowrap  rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderLeftSilver BorderTopSilver XXSmall'>")
                            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~33")) > 0 Then
                                strValue = IIf(Val(dtDtl.Rows(j).Item("ColorID")) = 2, "green", IIf(Val(dtDtl.Rows(j).Item("ColorID")) = 1, "yellow", "red"))
                                Response.Write("&nbsp;<span style='background-color:" & strValue & "'>&nbsp;&nbsp;&nbsp;</span>&nbsp;")
                            End If
                            strValue = FrontObject.PurchaseOrderStatus(Val(dtDtl.Rows(j).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Icon, IsPOApprovalEnabled)
                            strValue2 = FrontObject.PurchaseOrderStatus(Val(dtDtl.Rows(j).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled)
                            Response.Write("<img src='" & strValue & "' title='" & strValue2 & "' alt='" & strValue2 & "' />")
                            Response.Write("</td>")

                            ' Comment
                            strValue = "javascript:CallForm(" & Chr(34) & "COM" & Chr(34) & "," _
                                & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," _
                                & Chr(34) & "51" & Chr(34) & "," _
                                & Chr(34) & FrontObject.removeZeros(dtDtl.Rows(j).Item("pRowID"), 3) & Chr(34) & "," _
                                & Chr(34) & strCaptionBuyerPO & " No. - " & Replace(Trim(dtDtl.Rows(j).Item("BuyerPONo")), "'", "&#39;") & "; " _
                                        & strCaptionTempPONo & " - " & Replace(Trim(dtDtl.Rows(j).Item("IIPONo")), "'", "&#39;") & "; " _
                                        & "PO ID - " & FrontObject.removeZeros(dtDtl.Rows(j).Item("pRowID"), 3) & "; " _
                                        & "Customer - " & Replace(Trim(dtDtl.Rows(j).Item("Customer")), "'", "&#39;") & "; " _
                                        & "Vendor - " & Replace(Trim(dtDtl.Rows(j).Item("Vendor")), "'", "&#39;") & Chr(34) & ")"

                            intAllCommentCount = 0 : intUnreadCommentCount = 0
                            strValue1 = POFxn.GetCommentIcon("51", Trim(dtDtl.Rows(j).Item("pRowID")), intAllCommentCount, intUnreadCommentCount, CommonFxn.User.ID)
                            strValue2 = IIf(intAllCommentCount < 1, "", IIf(intUnreadCommentCount < 1, "", Format(intUnreadCommentCount, "#") & " of ") & Format(intAllCommentCount, "#") & " ") & "Comments"
                            Response.Write("<td nowrap  rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderTopSilver XXSmall'>")
                            Response.Write("<img style='cursor: pointer' alt='" & strValue2 & "' title='" & strValue2 & "' src='" & strValue1 & "' onclick='" & strValue & "' />")
                            Response.Write("</td>")

                            ' Enclosures
                            If Format(dtDtl.Rows(j).Item("MandEnclCount"), "0") > 0 Then
                                strValue = "javascript:CallForm(" & Chr(34) & "MandEncl" & Chr(34) & "," _
                                    & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," _
                                    & Chr(34) & Replace(Trim(dtDtl.Rows(j).Item("IIPONo")), "'", "&#39;") & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & ")"
                            ElseIf Format(dtDtl.Rows(j).Item("EnclCount"), "0") > 0 Then
                                strValue = "javascript:CallForm(" & Chr(34) & "Encl" & Chr(34) & "," _
                                    & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," _
                                    & Chr(34) & Replace(Trim(dtDtl.Rows(j).Item("IIPONo")), "'", "&#39;") & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & ")"
                            Else
                                strValue = strAnchorPOEntry
                            End If
                            Response.Write("<td nowrap  rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderTopSilver XXSmall'>")
                            If dtDtl.Rows(j).Item("EnclCount") > 0 Then
                                'strValue = strAnchorPOEntry
                                strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/icon_saveall.gif"
                                strValue2 = Format(dtDtl.Rows(j).Item("EnclCount"), "0") & " Enclosure(s)"
                                Response.Write("<img style='cursor: pointer' alt='" & strValue2 & "' title='" & strValue2 & "' src='" & strValue1 & "' onclick='" & strValue & "'>")
                            Else
                                Response.Write("&nbsp;")
                            End If
                            Response.Write("</td>")

                            ' Link to Partners' site
                            Response.Write("<td nowrap  rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                            strValue = ""
                            If Trim(dtDtl.Rows(j).Item("BuyerPONo")) <> "" Then
                                strValue = FrontObject.GetPartnersURL("01", Trim(dtDtl.Rows(j).Item("CustomerID")), Trim(dtDtl.Rows(j).Item("VendorID")))
                            End If
                            If Trim(strValue) <> "" Then
                                strValue = Replace(Replace(strValue, "##NO##", Trim(dtDtl.Rows(j).Item("BuyerPONo"))), "'", "&#039;")
                                strValue = "javascript:CallForm(" & Chr(34) & "WEBLINK" & Chr(34) & "," _
                                    & Chr(34) & strValue & Chr(34) & ")"
                                strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/wlink.gif"
                                Response.Write("<img style='cursor: pointer' alt='Open PO' title='Open PO' src='" & strValue1 & "' onclick='" & Trim(strValue) & "' >")
                            Else
                                Response.Write("&nbsp;")
                            End If
                            Response.Write("</td>")

                            If intPOMode <> 2 Then
                                Response.Write("<td nowrap  rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                                dRow0 = dtItem.Select("Status = 0")
                                If dRow0.Length > 0 AndAlso dtDtl.Rows(j).Item("TeamMode") > 0 And CommonFxn.User.ContactType < 1 Then '' AndAlso Val(dtDtl.Rows(j).Item("Status")) <= 20
                                    strValue = "javascript:CallForm(" & Chr(34) & "POWIZ" & Chr(34) & "," & Chr(34) & Trim(dRow0(0).Item("pRowID")) & Chr(34) & ", " & Chr(34) & IIf(intPOTypeID > 50, "302015000", "301015000") & Chr(34) & ")"
                                    strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/wizard.gif"
                                    Response.Write("<img style='cursor: pointer' alt='PO Wizard...' title='PO Wizard...' src='" & strValue1 & "' onclick='" & Trim(strValue) & "' />")
                                Else : Response.Write("&nbsp;")
                                End If
                                Response.Write("</td>")
                            End If
                            '--------------------------------------------------------------

                            ' ------ Build Tooltip Text --------------------------------------------------
                            strItemBody = "PO ID - " & FrontObject.removeZeros(dtDtl.Rows(j).Item("pRowID"), 3) & "<br />"
                            If Trim(dtDtl.Rows(j).Item("BuyerPONo")) <> "" Then strItemBody &= "<b>" & strCaptionBuyerPO & " No.:</b> " & Replace(Trim(dtDtl.Rows(j).Item("BuyerPONo")), "'", "&#039;") & "<br />"
                            If Not IsDBNull(dtDtl.Rows(j).Item("BuyerPODt")) Then strItemBody &= "<b>" & strCaptionBuyerPO & " Date:</b> " & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("BuyerPODt"), intDtFormat, True, False) & "<br />"
                            If Trim(dtDtl.Rows(j).Item("IIPONo")) <> "" Then strItemBody &= "<b>" & strCaptionTempPONo & ":</b> " & Replace(Trim(dtDtl.Rows(j).Item("IIPONo")), "'", "&#039;") & "<br />"
                            If Not IsDBNull(dtDtl.Rows(j).Item("ReciptDate")) Then strItemBody &= "<b>" & IIf(blnShowCustomer, "Received", "Issued") & " On:</b> " & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("ReciptDate"), intDtFormat, True, False) & "<br />"
                            If dtDtl.Rows(j).Item("POTypeID") = 41 And Not IsDBNull(dtDtl.Rows(j).Item("VendorIssueDt")) Then strItemBody &= "<b>Issued On:</b> " & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("VendorIssueDt"), intDtFormat, True, False) & "<br />"
                            strItemBody &= "<b>PO ID:</b> " & FrontObject.removeZeros(dtDtl.Rows(j).Item("pRowID"), 3) & "<br />"
                            If dtDtl.Rows(j).Item("OrderType") > 0 Then strItemBody &= "<b>Type:</b> " & IIf(dtDtl.Rows(j).Item("OrderType") = 2, "Promotional", "Repeat") & "<br />"
                            If dtDtl.Rows(j).Item("ColorID") < 2 Then strItemBody &= " PO Color is <b>" & IIf(dtDtl.Rows(j).Item("ColorID") = 0, "Red", "Yellow") & "</b><br />"
                            If Trim(dtDtl.Rows(j).Item("ProjectNameDescr")) <> "" Then strItemBody &= "<b>Project:</b> " & Replace(Trim(dtDtl.Rows(j).Item("ProjectNameDescr")), "'", "&#039;") & "<br />"
                            If Trim(dtDtl.Rows(j).Item("POLevelDescr")) <> "" Then strItemBody &= "<b>Level:</b> " & Replace(Trim(dtDtl.Rows(j).Item("POLevelDescr")), "'", "&#039;") & "<br />"
                            If Trim(dtDtl.Rows(j).Item("POCategoryDescr")) <> "" Then strItemBody &= "<b>PO Category:</b> " & Replace(Trim(dtDtl.Rows(j).Item("POCategoryDescr")), "'", "&#039;") & "<br />"

                            strToolTip = ""
                            If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                                strToolTip = "title='header=[" & Replace(Trim(strPORef), "'", "&#039;") & "&nbsp;" _
                                    & "<sup class=ErrorMessage>" & FrontObject.PurchaseOrderStatus(Val(dtDtl.Rows(j).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled) & "</sup>" _
                                    & "] " _
                                    & "body=[<span>" & strItemBody & "</span>]'"
                            End If
                            ' ----------------------------------------------------------------------------

                            ''Po Received Date 

                            Response.Write("<td style='word-wrap: break-word' width='250' " & strToolTip & " rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                            Response.Write("<a class='questions'  href='" & strAnchorPOEntry & "'>" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("ReciptDate"), intDtFormat, True, False) & "</a>")
                            Response.Write("&nbsp;</td>")


                            ' BuyerPONo
                            Response.Write("<td style='word-wrap: break-word' width='250' " & strToolTip & " rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                            Response.Write("<a class='questions'  href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("BuyerPoNo")) & "</a>")
                            Response.Write("&nbsp;</td>")

                            ' IIPO No
                            Response.Write("<td " & strToolTip & " rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                            Response.Write("<a class='questions'  href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("IIPONo")) & "</a>")
                            Response.Write("<input type='hidden' name='hdPORowID' id='hdPORowID' value='" & Trim(dtDtl.Rows(j).Item("pRowID")) & "' />")
                            Response.Write("<input type='hidden' name='hdPOTeamMode' id='hdPOTeamMode' value='" & IIf(True Or Val(dtDtl.Rows(j).Item("Status")) <= 20, Trim(dtDtl.Rows(j).Item("IsCoordinator")), "") & "' />")
                            Response.Write("<input type='hidden' name='hdPOTypeID' id='hdPOTypeID' value='" & intPOTypeID & "' />")
                            Response.Write("&nbsp;</td>")

                            ' Team 
                            If intPOMode = 2 Then               ' PO Transfer
                                ' Customer
                                Response.Write("<td rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                                Response.Write("<input type='text' name='txtCustomerDescr' id='txtCustomerDescr' value='" & Replace(Trim(dtDtl.Rows(j).Item("Customer")), "'", "&#39;") & "' readOnly class='InputNoBorder XXSmall ' style='Width:80px; " & IIf(Val(Mid(strErrorInRelation, 5, 1)) = 1 And Not blnPO, "color: red;", "") & " cursor: pointer' onclick='javascript:CallForm(" & Chr(34) & IIf(blnShowCustomer, "CUS", "COENTRY") & Chr(34) & ",hdCustomerID[" & (j + 1) & "].value," & Chr(34) & Chr(34) & ")' />")
                                Response.Write("<input type='hidden' name='hdCustomerID' id='hdCustomerID' value='" & Trim(dtDtl.Rows(j).Item("CustomerID")) & "'>")
                                Response.Write("&nbsp;</td>")

                                If Not blnPO Then
                                    ' Customer's Department
                                    Response.Write("<td rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                                    Response.Write("<input type='text' name='txtCustomerDeptDescr' id='txtCustomerDeptDescr' value='" & Replace(Trim(dtDtl.Rows(j).Item("CustomerDepartment")), "'", "&#39;") & "' readOnly class='InputNoBorder XXSmall' style='Width:80px; " & IIf(Val(Mid(strErrorInRelation, 7, 1)) = 1, "color: red;", "") & " ' />")
                                    Response.Write("<input type='hidden' name='hdCustomerDeptID' id='hdCustomerDeptID' value='" & Trim(dtDtl.Rows(j).Item("CustomerDepartmentID")) & "'>")
                                    Response.Write("<input type='hidden' name='hdCustomerDeptID1' id='hdCustomerDeptID1' value='" & Trim(dtDtl.Rows(j).Item("CustomerDepartmentID")) & "'>")
                                    Response.Write("<input type='text' name='txtCustomerDeptDescr1' id='txtCustomerDeptDescr1' value='' style='height: 0px; width: 0px' onfocus='javascript:SetSubTeamDescr(txtCustomerDeptDescr, txtCustomerDeptDescr1, hdCustomerDeptID, hdCustomerDeptID1, " & (j + 1) & ")' />")
                                    If intMode > 0 And Val(dtDtl.Rows(j).Item("IsCoordinator")) > 0 Then ' And Val(dtDtl.Rows(j).Item("Status")) <= 20 Then
                                        Response.Write("<img style='cursor: pointer'  alt='Select Buyer' onclick='javascript:OpenHelp(10," & Chr(34) & "txtCustomerDeptDescr1" & Chr(34) & "," & Chr(34) & "hdCustomerDeptID1" & Chr(34) & "," & (j + 1) & ")' src='../sysImages/file.gif' name='imgTeam' id='imgTeam' />")
                                    End If
                                    Response.Write("&nbsp;</td>")

                                    ' Buyer
                                    Response.Write("<td rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                                    Response.Write("<input type='text' name='txtBuyerDescr' id='txtBuyerDescr' value='" & Replace(Trim(dtDtl.Rows(j).Item("BuyerDescr")), "'", "&#39;") & "' readOnly class='InputNoBorder XXSmall' style='Width:80px' />")
                                    Response.Write("<input type='hidden' name='hdBuyerID' id='hdBuyerID' value='" & Trim(dtDtl.Rows(j).Item("BuyerID")) & "'>")
                                    Response.Write("<input type='hidden' name='hdBuyerID1' id='hdBuyerID1' value='" & Trim(dtDtl.Rows(j).Item("BuyerID")) & "'>")
                                    Response.Write("<input type='text' name='txtBuyerDescr1' id='txtBuyerDescr1' value='' style='height: 0px; width: 0px' onfocus='javascript:SetSubTeamDescr(txtBuyerDescr, txtBuyerDescr1, hdBuyerID, hdBuyerID1, " & (j + 1) & ")' />")
                                    If intMode > 0 And Val(dtDtl.Rows(j).Item("TeamMode")) > 0 Then 'And Val(dtDtl.Rows(j).Item("Status")) <= 20 Then
                                        Response.Write("<img style='cursor: pointer'  alt='Select Buyer' onclick='javascript:OpenHelp(231," & Chr(34) & "txtBuyerDescr1" & Chr(34) & "," & Chr(34) & "hdBuyerID1" & Chr(34) & "," & (j + 1) & ")' src='../sysImages/file.gif' name='imgTeam' id='imgTeam' />")
                                    End If
                                    Response.Write("&nbsp;</td>")
                                End If

                                ' Vendor
                                Response.Write("<td rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                                Response.Write("<input type='text' name='txtVendorDescr' id='txtVendorDescr' value='" & Replace(Trim(dtDtl.Rows(j).Item("Vendor")), "'", "&#39;") & "' readOnly class='InputNoBorder XXSmall' style='Width:80px; " & IIf(Val(Mid(strErrorInRelation, 6, 1)) = 1, "color: red;", "") & " cursor: pointer' onclick='javascript:CallForm(" & Chr(34) & "VEN" & Chr(34) & ",hdVendorID1[" & (j + 1) & "].value," & Chr(34) & Chr(34) & ")' />")
                                Response.Write("<input type='hidden' name='hdVendorID' id='hdVendorID' value='" & Trim(dtDtl.Rows(j).Item("VendorID")) & "'>")
                                Response.Write("<input type='hidden' name='hdVendorID1' id='hdVendorID1' value='" & Trim(dtDtl.Rows(j).Item("VendorID")) & "'>")
                                Response.Write("<input type='text' name='txtVendorDescr1' id='txtVendorDescr1' value='' style='height: 0px; width: 0px' onfocus='javascript:SetSubTeamDescr(txtVendorDescr, txtVendorDescr1, hdVendorID, hdVendorID1, " & (j + 1) & ")' />")
                                Response.Write("<input type='hidden' name='hdVendorUsage' id='hdVendorUsage' value='" & (intInspReportCount + intShippingCount) & "'>")
                                If intMode > 0 And Val(dtDtl.Rows(j).Item("TeamMode")) > 0 Then 'And Val(dtDtl.Rows(j).Item("Status")) <= 20 Then
                                    If (intInspReportCount + intShippingCount) > 0 Then
                                        Response.Write("<img style='cursor: pointer' alt='Cannot select Vendor' onclick='javascript:alert(" & Chr(34) & "Inspection Report / Shipping Invoice has been made.\n\nCannot modify Vendor" & Chr(34) & ")' src='../sysImages/redfile.gif' name='imgTeam' id='imgTeam' />")
                                    Else
                                        Response.Write("<img style='cursor: pointer'  alt='Select Vendor' onclick='javascript:OpenHelp(" & IIf(intPOTypeID > 20 And intPOTypeID < 30, "791", "209") & "," & Chr(34) & "txtVendorDescr1" & Chr(34) & "," & Chr(34) & "hdVendorID1" & Chr(34) & "," & (j + 1) & ")' src='../sysImages/file.gif' name='imgTeam' id='imgTeam' />")
                                    End If
                                End If
                                Response.Write("&nbsp;</td>")

                                ' Vendor's Merchandiser
                                Response.Write("<td rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                                Response.Write("<input type='text' name='txtVendMerchDescr' id='txtVendMerchDescr' value='" & Replace(Trim(dtDtl.Rows(j).Item("Merchendiser")), "'", "&#39;") & "' readOnly class='InputNoBorder XXSmall' style='Width:80px; " & IIf(Val(Mid(strErrorInRelation, 8, 1)) = 1, "color: red;", "") & IIf(blnShowVendor, "", "visibilit:hidden;") & "' />")
                                Response.Write("<input type='hidden' name='hdVendMerchID' id='hdVendMerchID' value='" & Trim(dtDtl.Rows(j).Item("MerchendiserID")) & "'>")
                                Response.Write("<input type='hidden' name='hdVendMerchID1' id='hdVendMerchID1' value='" & Trim(dtDtl.Rows(j).Item("MerchendiserID")) & "'>")
                                Response.Write("<input type='text' name='txtVendMerchDescr1' id='txtVendMerchDescr1' value='' style='height: 0px; width: 0px' onfocus='javascript:SetSubTeamDescr(txtVendMerchDescr, txtVendMerchDescr1, hdVendMerchID, hdVendMerchID1, " & (j + 1) & ")' />")
                                If intMode > 0 And blnShowVendor And Val(dtDtl.Rows(j).Item("TeamMode")) > 0 Then 'And Val(dtDtl.Rows(j).Item("Status")) <= 20 Then
                                    Response.Write("<img style='cursor: pointer'  alt='Select Vendor Merchandiser' onclick='javascript:OpenHelp(233," & Chr(34) & "txtVendMerchDescr1" & Chr(34) & "," & Chr(34) & "hdVendMerchID1" & Chr(34) & "," & (j + 1) & ")' src='../sysImages/file.gif' name='imgTeam' id='imgTeam' />")
                                End If
                                Response.Write("&nbsp;</td>")

                                ' Team
                                Response.Write("<td rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderRight BorderTopSilver yellow XXSmall'>")
                                Response.Write("<input type='text' name='txtTeamDescr' id='txtTeamDescr' value='" & Replace(Trim(dtDtl.Rows(j).Item("TeamDescr")), "'", "&#39;") & "' readOnly class='InputNoBorder yellow XXSmall' style='Width:120px; cursor: pointer' onclick='javascript:CallForm(" & Chr(34) & "TEM" & Chr(34) & ",hdTeamID1[" & (j + 1) & "].value," & Chr(34) & Chr(34) & ")' />")
                                Response.Write("<input type='hidden' name='hdTeamID' id='hdTeamID' value='" & Trim(dtDtl.Rows(j).Item("TeamID")) & "'>")
                                Response.Write("<input type='hidden' name='hdTeamID1' id='hdTeamID1' value='" & Trim(dtDtl.Rows(j).Item("TeamID")) & "'>")
                                Response.Write("<input type='text' name='txtTeamDescr1' id='txtTeamDescr1' value='' style='height: 0px; width: 0px' onfocus='javascript:SetTeamDescr(" & (j + 1) & ")'>")
                                If intMode > 0 And Val(dtDtl.Rows(j).Item("IsCoordinator")) > 0 And Val(dtDtl.Rows(j).Item("Status")) <= 20 Then
                                    Response.Write("<img style='cursor: pointer'  alt='Select Team' onclick='javascript:OpenHelp(350," & Chr(34) & "txtTeamDescr1" & Chr(34) & "," & Chr(34) & "hdTeamID1" & Chr(34) & "," & (j + 1) & ")' src='../sysImages/file.gif' name='imgTeam' id='imgTeam' />")
                                End If
                                Response.Write("&nbsp;</td>")

                                ' Team Coordinator
                                Response.Write("<td rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderRight BorderTopSilver yellow XXSmall'>")
                                Response.Write("<input type='text' name='txtCoordinator' id='txtCoordinator' value='" & Replace(Trim(dtDtl.Rows(j).Item("Coordinator")), "'", "&#39;") & "' readOnly class='InputNoBorder yellow XXSmall' style='Width:80px'>")
                                ' Response.Write("<a class='questext2' href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("Coordinator")) & "</a>")
                                Response.Write("&nbsp;</td>")

                                ' Team MR
                                Response.Write("<td rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderRight BorderTopSilver yellow XXSmall'>")
                                Response.Write("<input type='text' name='txtMRTeamDescr' id='txtMRTeamDescr' value='" & Replace(Trim(dtDtl.Rows(j).Item("MR")), "'", "&#39;") & "' readOnly class='InputNoBorder yellow XXSmall' style='Width:80px; " & IIf(Val(Mid(strErrorInRelation, 1, 1)) = 1, "color: red;", "") & " cursor: pointer' onclick='javascript:CallForm(" & Chr(34) & "MR" & Chr(34) & ",hdMRTeamID1[" & (j + 1) & "].value," & Chr(34) & "01" & Chr(34) & ")' />")
                                Response.Write("<input type='hidden' name='hdMRTeamID' id='hdMRTeamID' value='" & Trim(dtDtl.Rows(j).Item("MRTeam")) & "'>")
                                Response.Write("<input type='hidden' name='hdMRTeamID1' id='hdMRTeamID1' value='" & Trim(dtDtl.Rows(j).Item("MRTeam")) & "'>")
                                Response.Write("<input type='text' name='txtMRTeamDescr1' id='txtMRTeamDescr1' value='' style='height: 0px; width: 0px' onfocus='javascript:SetSubTeamDescr(txtMRTeamDescr, txtMRTeamDescr1, hdMRTeamID, hdMRTeamID1, " & (j + 1) & ")'>")
                                If intMode > 0 And Val(dtDtl.Rows(j).Item("IsCoordinator")) > 0 Then 'And Val(dtDtl.Rows(j).Item("Status")) <= 20 Then
                                    Response.Write("<img style='cursor: pointer'  alt='Select MR Team' onclick='javascript:OpenHelp(248," & Chr(34) & "txtMRTeamDescr1" & Chr(34) & "," & Chr(34) & "hdMRTeamID1" & Chr(34) & "," & (j + 1) & ")' src='../sysImages/file.gif' name='imgTeam' id='imgTeam' />")
                                End If
                                Response.Write("&nbsp;</td>")

                                ' Team QR
                                Response.Write("<td rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderRight BorderTopSilver yellow XXSmall'>")
                                Response.Write("<input type='text' name='txtQRTeamDescr' id='txtQRTeamDescr' value='" & Replace(Trim(dtDtl.Rows(j).Item("QR")), "'", "&#39;") & "' readOnly class='InputNoBorder yellow XXSmall' style='Width:80px; " & IIf(Val(Mid(strErrorInRelation, 3, 1)) = 1, "color: red;", "") & " cursor: pointer' onclick='javascript:CallForm(" & Chr(34) & "MR" & Chr(34) & ",hdQRTeamID1[" & (j + 1) & "].value," & Chr(34) & "03" & Chr(34) & ")' />")
                                Response.Write("<input type='hidden' name='hdQRTeamID' id='hdQRTeamID' value='" & Trim(dtDtl.Rows(j).Item("QRID")) & "'>")
                                Response.Write("<input type='hidden' name='hdQRTeamID1' id='hdQRTeamID1' value='" & Trim(dtDtl.Rows(j).Item("QRID")) & "'>")
                                Response.Write("<input type='text' name='txtQRTeamDescr1' id='txtQRTeamDescr1' value='' style='height: 0px; width: 0px' onfocus='javascript:SetSubTeamDescr(txtQRTeamDescr, txtQRTeamDescr1, hdQRTeamID, hdQRTeamID1, " & (j + 1) & ")'>")
                                Response.Write("<input type='hidden' name='hdQRTeamUsage' id='hdQRTeamUsage' value='" & intInspReportCount & "'>")

                                If intMode > 0 And Val(dtDtl.Rows(j).Item("IsCoordinator")) > 0 Then 'And Val(dtDtl.Rows(j).Item("Status")) <= 20 Then
                                    'If intInspReportCount > 0 Then
                                    '    Response.Write("<img style='cursor: pointer' alt='Select QR Team' onclick='javascript:alert(" & Chr(34) & "Inspection Report has been made.\n\nCannot modify QR" & Chr(34) & ")' src='../sysImages/redfile.gif' name='imgTeam' id='imgTeam' />")
                                    'Else
                                    '    Response.Write("<img style='cursor: pointer'  alt='Select QR Team' onclick='javascript:OpenHelp(249," & Chr(34) & "txtQRTeamDescr1" & Chr(34) & "," & Chr(34) & "hdQRTeamID1" & Chr(34) & "," & (j + 1) & ")' src='../sysImages/file.gif' name='imgTeam' id='imgTeam' />")
                                    'End If
                                    Response.Write("<img style='cursor: pointer'  alt='Select QR Team' name='imgTeam' id='imgTeam' " _
                                        & " src='../sysImages/" & IIf(intInspReportCount > 0, "redfile.gif", "file.gif") & "' " _
                                        & " onclick='javascript:OpenHelp(249," & Chr(34) & "txtQRTeamDescr1" & Chr(34) & "," & Chr(34) & "hdQRTeamID1" & Chr(34) & "," & (j + 1) & ")' />")
                                End If
                                Response.Write("&nbsp;</td>")

                                ' Team LR
                                Response.Write("<td rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderRight BorderTopSilver yellow XXSmall'>")
                                Response.Write("<input type='text' name='txtLRTeamDescr' id='txtLRTeamDescr' value='" & Replace(Trim(dtDtl.Rows(j).Item("LR")), "'", "&#39;") & "' readOnly class='InputNoBorder yellow XXSmall' style='Width:80px; " & IIf(Val(Mid(strErrorInRelation, 2, 1)) = 1, "color: red;", "") & " cursor: pointer' onclick='javascript:CallForm(" & Chr(34) & "MR" & Chr(34) & ",hdLRTeamID1[" & (j + 1) & "].value," & Chr(34) & "02" & Chr(34) & ")' />")
                                Response.Write("<input type='hidden' name='hdLRTeamID' id='hdLRTeamID' value='" & Trim(dtDtl.Rows(j).Item("LRID")) & "'>")
                                Response.Write("<input type='hidden' name='hdLRTeamID1' id='hdLRTeamID1' value='" & Trim(dtDtl.Rows(j).Item("LRID")) & "'>")
                                Response.Write("<input type='text' name='txtLRTeamDescr1' id='txtLRTeamDescr1' value='' style='height: 0px; width: 0px' onfocus='javascript:SetSubTeamDescr(txtLRTeamDescr, txtLRTeamDescr1, hdLRTeamID, hdLRTeamID1, " & (j + 1) & ")'>")
                                Response.Write("<input type='hidden' name='hdLRTeamUsage' id='hdLRTeamUsage' value='" & intShippingCount & "'>")

                                If intMode > 0 And Val(dtDtl.Rows(j).Item("IsCoordinator")) > 0 Then 'And Val(dtDtl.Rows(j).Item("Status")) <= 20 Then
                                    If intShippingCount > 0 Then
                                        Response.Write("<img style='cursor: pointer' alt='Select LR Team' onclick='javascript:alert(" & Chr(34) & "Invoicing and/or Initial Consolidation has been done.\n\nCannot modify LR" & Chr(34) & ")' src='../sysImages/redfile.gif' name='imgTeam' id='imgTeam' />")
                                    Else
                                        Response.Write("<img style='cursor: pointer' alt='Select LR Team' onclick='javascript:OpenHelp(250," & Chr(34) & "txtLRTeamDescr1" & Chr(34) & "," & Chr(34) & "hdLRTeamID1" & Chr(34) & "," & (j + 1) & ")' src='../sysImages/file.gif' name='imgTeam' id='imgTeam' />")
                                    End If
                                End If
                                Response.Write("&nbsp;</td>")

                                ' Team QPA
                                Response.Write("<td rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderRight BorderTopSilver yellow XXSmall'>")
                                Response.Write("<input type='text' name='txtQPATeamDescr' id='txtQPATeamDescr' value='" & Replace(Trim(dtDtl.Rows(j).Item("QPA")), "'", "&#39;") & "' readOnly class='InputNoBorder yellow XXSmall' style='Width:80px; " & IIf(Val(Mid(strErrorInRelation, 4, 1)) = 1, "color: red;", "") & " cursor: pointer' onclick='javascript:CallForm(" & Chr(34) & "MR" & Chr(34) & ",hdQPATeamID1[" & (j + 1) & "].value," & Chr(34) & "04" & Chr(34) & ")' />")
                                Response.Write("<input type='hidden' name='hdQPATeamID' id='hdQPATeamID' value='" & Trim(dtDtl.Rows(j).Item("QPAID")) & "'>")
                                Response.Write("<input type='hidden' name='hdQPATeamID1' id='hdQPATeamID1' value='" & Trim(dtDtl.Rows(j).Item("QPAID")) & "'>")
                                Response.Write("<input type='text' name='txtQPATeamDescr1' id='txtQPATeamDescr1' value='' style='height: 0px; width: 0px' onfocus='javascript:SetSubTeamDescr(txtQPATeamDescr, txtQPATeamDescr1, hdQPATeamID, hdQPATeamID1, " & (j + 1) & ")'>")
                                If intMode > 0 And Val(dtDtl.Rows(j).Item("IsCoordinator")) > 0 Then 'And Val(dtDtl.Rows(j).Item("Status")) <= 20 Then
                                    Response.Write("<img style='cursor: pointer'  alt='Select QPA Team' onclick='javascript:OpenHelp(251," & Chr(34) & "txtQPATeamDescr1" & Chr(34) & "," & Chr(34) & "hdQPATeamID1" & Chr(34) & "," & (j + 1) & ")' src='../sysImages/file.gif' name='imgTeam' id='imgTeam' />")
                                End If
                                Response.Write("&nbsp;</td>")
                            Else
                                ' ------ Build Tooltip Text --------------------------------------------------
                                strItemBody = ""
                                If blnShowCustomer Then
                                    If Trim(dtDtl.Rows(j).Item("Customer")) <> "" Then strItemBody &= "<b>Customer:</b> " & Replace(Trim(dtDtl.Rows(j).Item("Customer")), "'", "&#039;") & "<br />"
                                    If Trim(dtDtl.Rows(j).Item("BuyerDescr")) <> "" Then strItemBody &= "<b>Buyer:</b> " & Replace(Trim(dtDtl.Rows(j).Item("BuyerDescr")), "'", "&#039;") & "<br />"
                                    If Trim(dtDtl.Rows(j).Item("CustomerDepartment")) <> "" Then strItemBody &= "<b>Department:</b> " & Replace(Trim(dtDtl.Rows(j).Item("CustomerDepartment")), "'", "&#039;") & "<br />"
                                Else
                                    If Trim(dtDtl.Rows(j).Item("CompanyName")) <> "" Then strItemBody &= "<b>Company:</b> " & Replace(Trim(dtDtl.Rows(j).Item("CompanyName")), "'", "&#039;") & "<br />"
                                End If
                                If Trim(strItemBody) <> "" Then strItemBody &= "<br />"

                                If blnShowCustomer And blnShowVendor And Trim(dtDtl.Rows(j).Item("CompanyName")) <> "" Then strItemBody &= "<b>Company:</b> " & Replace(Trim(dtDtl.Rows(j).Item("CompanyName")), "'", "&#039;") & "<br />"

                                If blnShowVendor Then
                                    If Trim(dtDtl.Rows(j).Item("Vendor")) <> "" Then strItemBody &= "<b>Vendor:</b> " & Replace(Trim(dtDtl.Rows(j).Item("Vendor")), "'", "&#039;") & "<br />"
                                    If Trim(dtDtl.Rows(j).Item("Merchendiser")) <> "" Then strItemBody &= "<b>Merchendiser:</b> " & Replace(Trim(dtDtl.Rows(j).Item("Merchendiser")), "'", "&#039;") & "<br />"
                                Else
                                    If Trim(dtDtl.Rows(j).Item("CompanyName")) <> "" Then strItemBody &= "<b>Company:</b> " & Replace(Trim(dtDtl.Rows(j).Item("CompanyName")), "'", "&#039;") & "<br />"
                                End If
                                If Trim(strItemBody) <> "" Then strItemBody &= "<br />"

                                If Trim(dtDtl.Rows(j).Item("TeamDescr")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & ":</b> " & Replace(Trim(dtDtl.Rows(j).Item("TeamDescr")), "'", "&#039;") & "<br />"
                                If Trim(dtDtl.Rows(j).Item("Coordinator")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")) & ":</b> " & Replace(Trim(dtDtl.Rows(j).Item("Coordinator")), "'", "&#039;") & "<br />"
                                If Trim(dtDtl.Rows(j).Item("MR")) <> "" Then strItemBody &= "<b>MR:</b> " & Replace(Trim(dtDtl.Rows(j).Item("MR")), "'", "&#039;") & "<br />"
                                If Trim(dtDtl.Rows(j).Item("QR")) <> "" Then strItemBody &= "<b>QR:</b> " & Replace(Trim(dtDtl.Rows(j).Item("QR")), "'", "&#039;") & "<br />"
                                If Trim(dtDtl.Rows(j).Item("LR")) <> "" Then strItemBody &= "<b>LR:</b> " & Replace(Trim(dtDtl.Rows(j).Item("LR")), "'", "&#039;") & "<br />"
                                If Trim(dtDtl.Rows(j).Item("QPA")) <> "" Then strItemBody &= "<b>QPA:</b> " & Replace(Trim(dtDtl.Rows(j).Item("QPA")), "'", "&#039;") & "<br />"

                                strToolTip = ""
                                If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                                    strToolTip = "title='header=[" & Replace(Trim(strPORef), "'", "&#039;") & "&nbsp;" _
                                        & "<sup class=ErrorMessage>" & FrontObject.PurchaseOrderStatus(Val(dtDtl.Rows(j).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled) & "</sup>" _
                                        & "] " _
                                        & "body=[<span>" & strItemBody & "</span>]'"
                                End If
                                ' ----------------------------------------------------------------------------

                                ' Customer
                                Response.Write("<td " & strToolTip & " rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                                Response.Write("<a class='questions'  href='" & strAnchorPOEntry & "'>" & IIf(blnShowCustomer, Trim(dtDtl.Rows(j).Item("Customer")), Trim(dtDtl.Rows(j).Item("CompanyName"))) & "")
                                If blnShowCustomer Then
                                    If Trim(dtDtl.Rows(j).Item("BuyerDescr")) <> "" Or Trim(dtDtl.Rows(j).Item("CustomerDepartment")) <> "" Then Response.Write("<br />(")
                                    If Trim(dtDtl.Rows(j).Item("CustomerDepartment")) <> "" Then Response.Write(Trim(dtDtl.Rows(j).Item("CustomerDepartment")))
                                    If Trim(dtDtl.Rows(j).Item("BuyerDescr")) <> "" And Trim(dtDtl.Rows(j).Item("CustomerDepartment")) <> "" Then Response.Write(" - ")
                                    If Trim(dtDtl.Rows(j).Item("BuyerDescr")) <> "" Then Response.Write(Trim(dtDtl.Rows(j).Item("BuyerDescr")))
                                    If Trim(dtDtl.Rows(j).Item("BuyerDescr")) <> "" Or Trim(dtDtl.Rows(j).Item("CustomerDepartment")) <> "" Then Response.Write(")")
                                End If
                                Response.Write("</a>&nbsp;</td>")

                                ' Vendor
                                Response.Write("<td " & strToolTip & " rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                                Response.Write("<a class='questions'  href='" & strAnchorPOEntry & "'>" & IIf(blnShowVendor, Trim(dtDtl.Rows(j).Item("Vendor")), Trim(dtDtl.Rows(j).Item("CompanyName"))) & "</a>")
                                Response.Write("&nbsp;</td>")

                                ' Season
                                If blnShowSeason Then
                                    Response.Write("<td " & strToolTip & " rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                                    Response.Write("<a class='questions'  href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("SeasonDescr")) & "</a>")
                                    Response.Write("&nbsp;</td>")
                                End If

                                ' Order Type 
                                Response.Write("<td " & strToolTip & " rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderRight BorderTopSilver questext2 XXSmall'>")
                                Response.Write("<input type='hidden' name='hdPORowID_" & j & "' id='hdPORowID_" & j & "' value='" & Trim(dtDtl.Rows(j).Item("pRowID")) & "' />")
                                iVal = Val(dtDtl.Rows(j).Item("OrderType"))  ' 0~Initial(IN)|1~Repeat(RE)|2~Promotional(PR)
                                strValue = IIf(iVal > 0, IIf(iVal > 1, "PR", "RE"), "IN")
                                'strValue2 = IIf(iVal > 0, IIf(iVal > 1, "Promotional", "Repeat"), "Initial")
                                'Response.Write("<a id='ancPOOrderType_" & j & "' name='ancPOOrderType_" & j & "' class='AncHomePage' title='" & strValue2 & "' href='javascript:SetPOOrderType(" & j & ");'>" & strValue & "</a>")
                                Response.Write(strValue & "</td>")

                                ' Team MR
                                Response.Write("<td " & strToolTip & " rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                                Response.Write("<a class='questions'  href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("MR")) & "</a>")
                                Response.Write("&nbsp;</td>")

                                ' Team QR
                                Response.Write("<td " & strToolTip & " rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                                Response.Write("<a class='questions' href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("QR")) & "</a>")
                                Response.Write("&nbsp;</td>")
                            End If
                        End If

                        If Not blnSetRepeat Then

                            strItemRef = ""
                            If blnShowCustomer Then
                                strItemRef = Trim(dtItem.Rows(intLoop).Item("CustomerItemRef"))
                            Else
                                strItemRef = Trim(dtItem.Rows(intLoop).Item("VendorItemRef"))
                            End If
                            If Trim(strItemRef) <> "" Then
                                If Trim(dtItem.Rows(intLoop).Item("ColorDescr")) <> "" Then strItemRef &= " (" & Trim(dtItem.Rows(intLoop).Item("ColorDescr")) & ")"
                            ElseIf Trim(dtItem.Rows(intLoop).Item("SetItemID")) = "" Then
                                strItemRef = Trim(dtItem.Rows(intLoop).Item("ItemSet"))
                            Else
                                strItemRef = FrontObject.removeZeros(dtItem.Rows(intLoop).Item("SetItemNo"), 2)
                                If Trim(dtItem.Rows(intLoop).Item("ColorDescr")) <> "" Then strItemRef &= " (" & Trim(dtItem.Rows(intLoop).Item("ColorDescr")) & ")"
                            End If

                            ' Hot Status
                            Response.Write("<td nowrap rowspan='" & dRow.Length & "' align='center' valign='top' class='" & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & " XXSmall'>")
                            Response.Write("<img alt='Set Item Visibility' title='Set Item Visibility' " _
                             & " src='" & POFxn.GetPOItemVisibilityIcon(Val(dtItem.Rows(intLoop).Item("HotStatus")), intItemHotStatusRule) & "' " _
                             & " " & IIf(intMode > 0, "style='cursor: pointer' onclick='javascript:TogglePOItemVisibility(this," & Chr(34) & Trim(dtItem.Rows(intLoop).Item("pRowID")) & Chr(34) & "," & intItemHotStatusRule & ")' ", "") & " " _
                             & " name='imgPODtlItemVisibility' id='imgPODtlItemVisibility' />")
                            Response.Write("</td>")

                            ' Icon
                            Response.Write("<td nowrap rowspan='" & dRow.Length & "' align='center' valign='top' class='" & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & " XXSmall'>")
                            strValue = FrontObject.PurchaseOrderStatus(Val(dtItem.Rows(intLoop).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Icon)
                            strValue2 = FrontObject.PurchaseOrderStatus(Val(dtItem.Rows(intLoop).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Caption)
                            Response.Write("<img src='" & strValue & "' title='" & strValue2 & "' />")
                            Response.Write("</td>")

                            ' Comment 
                            strValue = "javascript:CallForm(" & Chr(34) & "COM" & Chr(34) & "," _
                                & Chr(34) & Trim(dtItem.Rows(intLoop).Item("pRowID")) & Chr(34) & "," _
                                & Chr(34) & "52" & Chr(34) & "," _
                                & Chr(34) & Trim(dtDtl.Rows(j).Item("IIPONo")) _
                                        & " - " & FrontObject.removeZeros(dtItem.Rows(intLoop).Item("SetItemNo"), 2) _
                                        & Chr(34) & "," _
                                & Chr(34) & "" & strCaptionBuyerPO & " No. - " & Replace(Trim(dtDtl.Rows(j).Item("BuyerPONo")), "'", "&#39;") & "; " _
                                        & "" & strCaptionTempPONo & " - " & Trim(dtDtl.Rows(j).Item("IIPONo")) & "; " _
                                        & "PO ID - " & FrontObject.removeZeros(dtDtl.Rows(j).Item("pRowID"), 3) & "; " _
                                        & IIf(blnShowCustomer, "Customer - " & Replace(Trim(dtDtl.Rows(j).Item("Customer")), "'", "&#39;") & "; ", "") _
                                        & IIf(blnShowVendor, "Vendor - " & Replace(Trim(dtDtl.Rows(j).Item("Vendor")), "'", "&#39;") & "; ", "") _
                                        & IIf(blnShowCustomer And blnShowVendor And Trim(dtDtl.Rows(j).Item("CompanyName")) <> "", "Company - " & Replace(Trim(dtDtl.Rows(j).Item("CompanyName")), "'", "&#39;") & "; ", "") _
                                        & "SKU - " & FrontObject.removeZeros(dtItem.Rows(intLoop).Item("SetItemNo"), 2) & "; " _
                                        & "" & IIf(blnShowCustomer, "Customer", "Vendor") & " Item Description - " & Trim(Replace(Replace(Replace(Replace(dtItem.Rows(intLoop).Item("CustomerItemDescr"), Chr(34), ""), "'", "&#039;"), Chr(10), ""), Chr(13), "")) _
                                        & IIf(blnShowCustomer, "Customer Ref. - " & Replace(Replace(Replace(Trim(dtItem.Rows(intLoop).Item("CustomerItemRef")), Chr(34), ""), "'", "&#039;"), "\", "") & "; ", "") _
                                        & "" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "31")) & " - " & Replace(Replace(Replace(Trim(dtItem.Rows(intLoop).Item("CustomerItemRef2")), Chr(34), ""), "'", "&#039;"), "\", "") & "; " _
                                        & IIf(blnShowVendor, "Vendor Ref. - " & Replace(Replace(Replace(Trim(dtItem.Rows(intLoop).Item("VendorItemRef")), "'", "&#039;"), "\", ""), Chr(34), ""), "") _
                                        & Chr(34) & ")"

                            intAllCommentCount = 0 : intUnreadCommentCount = 0
                            strValue1 = POFxn.GetCommentIcon("52", Trim(dtItem.Rows(intLoop).Item("pRowID")), intAllCommentCount, intUnreadCommentCount, CommonFxn.User.ID)
                            strValue2 = IIf(intAllCommentCount < 1, "", IIf(intUnreadCommentCount < 1, "", Format(intUnreadCommentCount, "#") & " of ") & Format(intAllCommentCount, "#") & " ") & "Comments"
                            Response.Write("<td nowrap rowspan='" & dRow.Length & "' align='center' valign='top' class='" & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & " XXSmall'>")
                            Response.Write("<img style='cursor: pointer' alt='" & strValue2 & "' title='" & strValue2 & "' src='" & strValue1 & "' onclick='" & strValue & "' />")
                            Response.Write("</td>")


                            ' Enclosures
                            If Format(dtDtl.Rows(j).Item("MandEnclCount"), "0") > 0 Then
                                strValue = "javascript:CallForm(" & Chr(34) & "MandEncl" & Chr(34) & "," _
                                    & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," _
                                    & Chr(34) & Replace(Trim(dtDtl.Rows(j).Item("IIPONo")), "'", "&#39;") & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & ")"
                            ElseIf Format(dtDtl.Rows(j).Item("EnclCount"), "0") > 0 Then
                                strValue = "javascript:CallForm(" & Chr(34) & "Encl" & Chr(34) & "," _
                                    & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," _
                                    & Chr(34) & Replace(Trim(dtDtl.Rows(j).Item("IIPONo")), "'", "&#39;") & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & ")"
                            Else
                                strValue = strAnchorPOEntry
                            End If
                            Response.Write("<td nowrap rowspan='" & dRow.Length & "' align='center' valign='top' class='BorderRight" & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & " XXSmall'>")
                            If dtItem.Rows(intLoop).Item("EnclCount") > 0 Then
                                'strValue = strAnchorPOItem
                                strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/icon_saveall.gif"
                                strValue2 = Format(dtItem.Rows(intLoop).Item("EnclCount"), "0") & " Enclosure(s)"
                                Response.Write("<img style='cursor: pointer' alt='" & strValue2 & "' title='" & strValue2 & "' src='" & strValue1 & "' onclick='" & strValue & "'>")
                            Else
                                Response.Write("&nbsp;")
                            End If
                            Response.Write("</td>")
                            '--------------------------------------------------------------
                        End If

                        ' ------ Build Tooltip Text --------------------------------------------------
                        strItemBody = ""
                        If blnShowCustomer And Trim(dtItem.Rows(intLoop).Item("CustomerItemRef")) <> "" Then strItemBody &= "<b>Customer Ref:</b> " & Replace(Trim(dtItem.Rows(intLoop).Item("CustomerItemRef")), "'", "&#039;") & "<br />"
                        If blnShowVendor And Trim(dtItem.Rows(intLoop).Item("VendorItemRef")) <> "" Then strItemBody &= "<b>Vendor Ref:</b> " & Replace(Trim(dtItem.Rows(intLoop).Item("VendorItemRef")), "'", "&#039;") & "<br />"
                        If Trim(dtItem.Rows(intLoop).Item("CustomerItemRef2")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "31")) & ":</b> " & Replace(Trim(dtItem.Rows(intLoop).Item("CustomerItemRef2")), "'", "&#039;") & "<br />"
                        If Trim(dtItem.Rows(intLoop).Item("CustomerItemDescr")) <> "" Then strItemBody &= "<b>Description:</b> " & Replace(Replace(Replace(dtItem.Rows(intLoop).Item("CustomerItemDescr"), "'", "&#039;"), Chr(10), ""), Chr(13), "<br />") & "<br />"
                        If Trim(dtItem.Rows(intLoop).Item("ItemBriefDescr")) <> "" Then strItemBody &= "<b>" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~22") & ":</b> " & Replace(Trim(dtItem.Rows(intLoop).Item("ItemBriefDescr")), "'", "&#039;") & "<br />"
                        If Trim(dtItem.Rows(intLoop).Item("SeasonDescr")) <> "" Then strItemBody &= "<b>Season:</b> " & Replace(Trim(dtItem.Rows(intLoop).Item("SeasonDescr")), "'", "&#039;") & "<br />"
                        If Trim(dtItem.Rows(intLoop).Item("Theme")) <> "" Then strItemBody &= "<b>" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25") & ":</b> " & Replace(Trim(dtItem.Rows(intLoop).Item("Theme")), "'", "&#039;") & "<br />"
                        If Trim(dtItem.Rows(intLoop).Item("ComposDescr")) <> "" Then strItemBody &= "<b>Composition:</b> " & Replace(Trim(dtItem.Rows(intLoop).Item("ComposDescr")), "'", "&#039;") & "<br />"

                        strToolTip = ""
                        If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                            strToolTip = "title='header=[" & Replace(Trim(strPORef), "'", "&#039;") & "&nbsp;-&nbsp;" & Replace(Trim(strItemRef), "'", "&#039;") & "&nbsp;" _
                                & "<sup class=ErrorMessage>" & FrontObject.PurchaseOrderStatus(Val(dtItem.Rows(intLoop).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Caption) & "</sup>" _
                                & "] " _
                                & "body=[<span>" & strItemBody & "</span>]'"
                        End If
                        ' ----------------------------------------------------------------------------

                        If Not blnSetRepeat Then
                            ' Item Sets
                            Response.Write("<td " & strToolTip & " rowspan='" & dRow.Length & "' align=Left valign=top class='BorderRight " & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & "'>")
                            Response.Write("<a class='questions' href='" & strAnchorPOItem & "'>" & strItemRef & "</a>&nbsp;</td>")

                            ' Qty
                            Response.Write("<td rowspan='" & dRow.Length & "' align=right valign=top class='BorderRight " & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & "'>&nbsp;")
                            Response.Write("<a class='questions'  href='" & strAnchorPOItem & "'>" & Format(dtItem.Rows(intLoop).Item("Qty"), "##,###.##") & "</a>")
                            Response.Write("</td>")

                            ' Item Brief Descr
                            If Trim(dtItem.Rows(intLoop).Item("ItemBriefDescr")) <> "" Then blnShowItemBriefDescr = True
                            Response.Write("<td  " & strToolTip & " id='extdItemBriefDescr' name='extdItemBriefDescr' rowspan='" & dRow.Length & "' align=left valign=top class='BorderRight " & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & "'>&nbsp;")
                            Response.Write("<a class='questions'  href='" & strAnchorPOItem & "'>" & Trim(dtItem.Rows(intLoop).Item("ItemBriefDescr")) & "</a>")
                            Response.Write("</td>")

                            ' Theme
                            If Trim(dtItem.Rows(intLoop).Item("Theme")) <> "" Then blnShowTheme = True
                            Response.Write("<td  " & strToolTip & " id='extdTheme' name='extdTheme' rowspan='" & dRow.Length & "' align=left valign=top class='BorderRight " & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & "'>&nbsp;")
                            Response.Write("<a class='questions'  href='" & strAnchorPOItem & "'>" & Trim(dtItem.Rows(intLoop).Item("Theme")) & "</a>")
                            Response.Write("</td>")
                        End If

                        If intPOMode <> 2 Then
                            ' Item Code
                            Response.Write("<td " & strToolTip & " align=Left valign=top class='BorderRight " & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & "'>")
                            Response.Write("<a class='questions'  href='" & strAnchorPOItem & "'>")
                            Response.Write(FrontObject.removeZeros(dtItem.Rows(intLoop).Item("ItemNo")))
                            If Trim(dtItem.Rows(intLoop).Item("BaseMatDescr")) <> "" Then Response.Write(" (" & Trim(dtItem.Rows(intLoop).Item("BaseMatDescr")) & ")")
                            If Trim(dtItem.Rows(intLoop).Item("ColorDescrDtl")) <> "" Then Response.Write(" (" & Trim(dtItem.Rows(intLoop).Item("ColorDescrDtl")) & ")")
                            Response.Write("</a>&nbsp;</td>")

                            ' Patrticulars
                            Response.Write("<td " & strToolTip & " align=Left valign=top class='BorderRight " & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & "' >")
                            Response.Write("<a class='questions'  href='" & strAnchorPOItem & "'>" & Trim(dtItem.Rows(intLoop).Item("Particulars")) & "</a>")
                            If Trim(dtItem.Rows(intLoop).Item("ItemImageName")) <> "" And Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~26")) > 0 Then
                                strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) _
                                       & "Images\" & Trim(dtItem.Rows(intLoop).Item("ItemImageName"))
                                strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                                     "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(strValue, "/", "!~|") & _
                                     "&Width=120&Height=120"
                                Response.Write("<br/><img src='" & strValue & "' style='cursor: pointer' alt='Item Images' " _
                                    & " onclick='javascript:CallForm(" & Chr(34) & "SET" & Chr(34) & ", " & Chr(34) & dtItem.Rows(intLoop).Item("SubItemID") & Chr(34) & ")' />")
                            End If
                            Response.Write("&nbsp;</td>")

                            ' Set Qty
                            Response.Write("<td align=right valign=top class='BorderRight " & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & "' >&nbsp;")
                            Response.Write("<a class='questions' href='" & strAnchorPOItem & "'>" & Format(dtItem.Rows(intLoop).Item("QtySet"), "##,###.##") & "</a>")
                            Response.Write("</td>")
                        End If

                        ' ------ Build Tooltip Text --------------------------------------------------
                        strItemBody = ""
                        If Not IsDBNull(dtItem.Rows(intLoop).Item("ExtendedDt")) Then
                            strItemBody &= "<span class=ErrorMessage>" _
                            & "<b>" & FrontObject.ConvertInt2String(dtItem.Rows(intLoop).Item("NoOfExtension")) & " " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "28")) & ":</b> " _
                            & CommonFxn.DateCheck.DateToString(dtItem.Rows(intLoop).Item("ExtendedDt"), intDtFormat, True, False) _
                            & "</span><br />"
                        End If
                        If Not IsDBNull(dtItem.Rows(intLoop).Item("ETD")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "25")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItem.Rows(intLoop).Item("ETD"), intDtFormat, True, False) & "<br />"
                        If Not IsDBNull(dtItem.Rows(intLoop).Item("ShipTargetDt")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "23")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItem.Rows(intLoop).Item("ShipTargetDt"), intDtFormat, True, False) & "<br />"
                        If blnShowCommercialInfo And Not IsDBNull(dtItem.Rows(intLoop).Item("ConfirmDelDt")) Then
                            strItemBody &= "<span " & IIf(IsDBNull(dtItem.Rows(intLoop).Item("ExtendedDt")), "class=ErrorMessage", "") & "><b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "22")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItem.Rows(intLoop).Item("ConfirmDelDt"), intDtFormat, True, False) & "</span><br />"
                        End If
                        If Trim(dtItem.Rows(intLoop).Item("Theme")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & ":</b> " & Replace(Trim(dtItem.Rows(intLoop).Item("Theme")), "'", "&#039;") & "<br />"
                        If Trim(dtItem.Rows(intLoop).Item("ItemBriefDescr")) <> "" Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~22")) & ":</b> " & Replace(Trim(dtItem.Rows(intLoop).Item("ItemBriefDescr")), "'", "&#039;") & "<br />"
                        If Not IsDBNull(dtItem.Rows(intLoop).Item("ExFactory")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "24")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItem.Rows(intLoop).Item("ExFactory"), intDtFormat, True, False) & "<br />"
                        If blnShowCommercialInfo And Not IsDBNull(dtItem.Rows(intLoop).Item("DeliveryDt")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItem.Rows(intLoop).Item("DeliveryDt"), intDtFormat, True, False) & "<br />"
                        If blnShowCommercialInfo And Not IsDBNull(dtItem.Rows(intLoop).Item("InStoreDate")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "27")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItem.Rows(intLoop).Item("InStoreDate"), intDtFormat, True, False) & "<br />"
                        If blnShowCommercialInfo And Not IsDBNull(dtItem.Rows(intLoop).Item("InDCDate")) Then strItemBody &= "<b>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "26")) & ":</b> " & CommonFxn.DateCheck.DateToString(dtItem.Rows(intLoop).Item("InDCDate"), intDtFormat, True, False) & "<br />"
                        If Trim(strItemBody) <> "" Then strItemBody &= "<br />"
                        If Trim(dtItem.Rows(intLoop).Item("ShipVia")) <> "" Then strItemBody &= "<b>Ship Via:</b> " & Replace(Trim(dtItem.Rows(intLoop).Item("ShipVia")), "'", "&#039;") & "<br />"
                        If Trim(dtItem.Rows(intLoop).Item("ShipmentTerm")) <> "" Then strItemBody &= "<b>Ship Term:</b> " & Replace(Trim(dtItem.Rows(intLoop).Item("ShipmentTerm")), "'", "&#039;") & "<br />"
                        If Trim(dtItem.Rows(intLoop).Item("PortofLoading")) <> "" Then strItemBody &= "<b>Port of Loading:</b> " & Replace(Trim(dtItem.Rows(intLoop).Item("PortofLoading")), "'", "&#039;") & "<br />"
                        If Trim(dtItem.Rows(intLoop).Item("PortofDischarge")) <> "" Then strItemBody &= "<b>Port of Discharge:</b> " & Replace(Trim(dtItem.Rows(intLoop).Item("PortofDischarge")), "'", "&#039;") & "<br />"
                        If Trim(dtItem.Rows(intLoop).Item("Destination")) <> "" Then strItemBody &= "<b>Final Desitinition:</b> " & Replace(Trim(dtItem.Rows(intLoop).Item("Destination")), "'", "&#039;") & "<br />"

                        strToolTip = ""
                        If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                            strToolTip = "title='header=[" & Replace(Trim(strPORef), "'", "&#039;") & "&nbsp;-&nbsp;" & Replace(Trim(strItemRef), "'", "&#039;") & "&nbsp;" _
                                & "<sup class=ErrorMessage>" & FrontObject.PurchaseOrderStatus(Val(dtItem.Rows(intLoop).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Caption) & "</sup>" _
                                & "] " _
                                & "body=[<span>" & strItemBody & "</span>]'"
                        End If
                        ' ----------------------------------------------------------------------------

                        If intPOMode = 1 Then
                            If Not blnSetRepeat Then
                                ' Port of Discharge
                                Response.Write("<td " & strToolTip & " rowspan='" & dRow.Length & "' align=left valign=top class='BorderRight " & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & "'>")
                                Response.Write("<a class='questions'  href='" & strAnchorPOItem & "'>" & Trim(dtItem.Rows(intLoop).Item("PortofDischarge")) & "</a>")
                                Response.Write("&nbsp;</td>")
                            End If
                        End If

                        If intPOMode = 0 Or intPOMode = 2 Then                                       ' PO Nav & Transfer
                            If Not blnSetRepeat Then

                                ' Port of Discharge
                                Response.Write("<td " & strToolTip & " rowspan='" & dRow.Length & "' align=left valign=top class='BorderRight " & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & "'>")
                                Response.Write("<a class='questions'  href='" & strAnchorPOItem & "'>" & Trim(dtItem.Rows(intLoop).Item("PortofDischarge")) & "</a>")
                                Response.Write("&nbsp;</td>")

                                ' ShipVia
                                Response.Write("<td " & strToolTip & " rowspan='" & dRow.Length & "' align=left valign=top class='BorderRight " & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & "'>")
                                Response.Write("<a class='questions'  href='" & strAnchorPOItem & "'>" & Trim(dtItem.Rows(intLoop).Item("Shipvia")) & "</a>")
                                Response.Write("&nbsp;</td>")

                                ' Delivery 
                                Response.Write("<td " & strToolTip & " nowrap rowspan='" & dRow.Length & "' align=left valign=top class='BorderRight " & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & "'>")
                                Response.Write("<a class='questions'  href='" & strAnchorPOItem & "'>" & CommonFxn.DateCheck.DateToString(dtItem.Rows(intLoop).Item(IIf(blnShowCommercialInfo, "LatestDeliveryDt", "ShipTargetDt")), intDtFormat, True, False) & "</a>")
                                Response.Write("&nbsp;</td>")

                                ' Ex-Factory
                                Response.Write("<td " & strToolTip & " nowrap rowspan='" & dRow.Length & "' align=left valign=top class='BorderRight " & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & "'>")
                                Response.Write("<a class='questions'  href='" & strAnchorPOItem & "'>" & CommonFxn.DateCheck.DateToString(dtItem.Rows(intLoop).Item("ExFactory"), intDtFormat, True, False) & "</a>")
                                Response.Write("&nbsp;</td>")
                            End If
                            'Written By Virendra 09/2014
                            ' --- Show MRP Cells -----------------------------------------------
                            arrMRP = dtItem.Rows(intLoop).Item("POMRPMessage").ToString().Split("|")
                            strMRPMsg = arrMRP(0)
                            If IsMRPEnabled Then
                                If Trim(strMRPMsg) <> "" Then
                                    strAnchorMRP = "javascript:jsCallMasterForm(" & Chr(34) & "MRP" & Chr(34) & "," & Chr(34) & "302031000" & Chr(34) & "," & Chr(34) & Trim(dtItem.Rows(intLoop).Item("DtlRowID")) & Chr(34) & "," & 0 & ")"
                                    Response.Write("<td align=left valign=top class='BorderRight BorderTopSilver'>")
                                    Response.Write("<a href='" & strAnchorMRP & "' class='ErrorMessage XXSmall'>" & Trim(strMRPMsg) & "</a>&nbsp;</a>")
                                    Response.Write("</td>")
                                Else
                                    If arrMRP.Length > 1 Then
                                        strMRPMsg &= arrMRP(1)
                                    End If
                                    strAnchorMRP = "javascript:jsCallMasterForm(" & Chr(34) & "MRP" & Chr(34) & "," & Chr(34) & "302031000" & Chr(34) & "," & Chr(34) & Trim(dtItem.Rows(intLoop).Item("DtlRowID")) & Chr(34) & "," & 1 & "," & Chr(34) & ""
                                    If (arrMRP.Length > 2) Then
                                        strAnchorMRP &= Trim(arrMRP(2))
                                    End If
                                    strAnchorMRP &= Chr(34) & ")"
                                    Response.Write("<td align=left valign=top class='BorderRight BorderTopSilver'>")
                                    Response.Write("<a class='ErrorMessage XXSmall' href='" & strAnchorMRP & "'>" & Trim(strMRPMsg) & "</a>&nbsp;</a>")
                                    Response.Write("</td>")
                                End If
                            End If
                            If intPOMode = 0 Then
                                '----- TnA Message ------------------------------------------------
                                strTnAMsg = Trim(dtItem.Rows(intLoop).Item("POTnAMessage"))
                                '------------------------------------------------------------------

                                ' --- Generate TnA ------------------------------------------------
                                blnGenerateTnA = Trim(strTnAMsg) = "" And Val(dtDtl.Rows(j).Item("IsTnAOwner")) > 0 _
                                    And Val(dtDtl.Rows(j).Item("Status")) = IIf(IsPOApprovalEnabled, 70, 0) And dtItem.Rows(intLoop).Item("Status") = 0 _
                                    And Val(dtItem.Rows(intLoop).Item("TnAWorkStarted")) < 1
                                ' ------------------------------------------------------------------

                                ' --- Show TnA Cells -----------------------------------------------
                                If Trim(strTnAMsg) <> "" Then
                                    Response.Write("<td align=left colspan='" & (2 + IIf(blnMoveTnA, 1, 0)) & "' valign=top class='BorderRight" & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & "' >")
                                    Response.Write("<a class='ErrorMessage XXSmall' href='" & strAnchorPOItem & "'>" & Trim(strTnAMsg) & "</a>&nbsp;</a>")
                                    Response.Write("</td>")
                                Else
                                    '' Generate Checkbox
                                    Response.Write("<td width='1%' align=center valign=top class='" & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & "' >")
                                    If blnGenerateTnA AndAlso blnBulkUpdateTnA Then
                                        strValue1 = CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("TnAGenerate_POEntryDt"), intDtFormat) _
                                            & Chr(7) & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("TnAGenerate_POReceiptDt"), intDtFormat) _
                                            & Chr(7) & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("TnAGenerate_BuyerPODt"), intDtFormat) _
                                            & Chr(7) & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("TnAGenerate_SystemDt"), intDtFormat)

                                        strValue2 = CommonFxn.DateCheck.DateToString(dtItem.Rows(intLoop).Item("TnAGenerate_21_DeliveryDt"), intDtFormat) _
                                            & Chr(7) & CommonFxn.DateCheck.DateToString(dtItem.Rows(intLoop).Item("TnAGenerate_22_ConfirmDelDt"), intDtFormat) _
                                            & Chr(7) & CommonFxn.DateCheck.DateToString(dtItem.Rows(intLoop).Item("TnAGenerate_23_ShipTargetDt"), intDtFormat) _
                                            & Chr(7) & CommonFxn.DateCheck.DateToString(dtItem.Rows(intLoop).Item("TnAGenerate_25_ETD"), intDtFormat) _
                                            & Chr(7) & CommonFxn.DateCheck.DateToString(dtItem.Rows(intLoop).Item("TnAGenerate_23_ExFactoryDt"), intDtFormat)

                                        strValue = Trim(dtItem.Rows(intLoop).Item("DtlRowID")) & "|" & Trim(strPORef) & " - " & Trim(strItemRef) _
                                            & "|" & Trim(strValue1) & "|" & Trim(strValue2)
                                        Response.Write("<input type='checkbox' id='chkGenerateTnASelect_" & intPOGenerateTnA & "' name='chkGenerateTnASelect_" & intPOGenerateTnA & "' value='" & Replace(Replace(strValue, ",", "~"), "'", "&#039;") & "' />")
                                        ''Response.Write("<input type='checkbox' id='chkGenerateTnA' name='chkGenerateTnA' value='" & Replace(Replace(strValue, ",", "~"), "'", "&#039;") & "' />")
                                        ''Response.Write("&nbsp;<a class='questext' href='javascript:SetCheckBox(document.Form1.chkGenerateTnA," & intPOGenerateTnA & ")'>Generate</a>&nbsp;")
                                        intPOGenerateTnA += 1
                                    Else : Response.Write("&nbsp;")
                                    End If
                                    Response.Write("</td>")
                                    'Response.Write("</a>")

                                    ''  TnA String
                                    Response.Write("<td nowrap align=left valign=top class='BorderRight" & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & "' >")
                                    If Not IsDBNull(dtItem.Rows(intLoop).Item("EndDt")) Then
                                        Response.Write("<div nowrap><a class='questext2' href='javascript:CallForm(" & Chr(34) & "CAL" & Chr(34) & ", " & Chr(34) & dtItem.Rows(intLoop).Item("DtlRowID") & Chr(34) & ", " & Chr(34) & IIf(intPOTypeID > 50, "302016000", "301016000") & Chr(34) & ")'>")

                                        ' Comment 
                                        intAllCommentCount = 0 : intUnreadCommentCount = 0 : strValue2 = ""
                                        strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/"

                                        intAllCommentCount = POFxn.POTnAHasComments(Trim(dtItem.Rows(intLoop).Item("DtlRowID")), CommonFxn.User.ID, POClass.CommentUnreadEnum.All, POClass.CommentForEnum.Anybody)
                                        If intAllCommentCount < 1 Then
                                            strValue1 &= "clipempty.gif"
                                        Else
                                            intUnreadCommentCount = POFxn.POTnAHasComments(Trim(dtItem.Rows(intLoop).Item("DtlRowID")), CommonFxn.User.ID, POClass.CommentUnreadEnum.UnreadOnly, POClass.CommentForEnum.ForMeOnly)
                                            If intUnreadCommentCount > 0 Then
                                                strValue1 &= "clipred.gif"
                                                strValue2 &= Format(intUnreadCommentCount, "#") & " of "
                                            Else : strValue1 &= "clip.gif"
                                            End If
                                            strValue2 &= Format(intAllCommentCount, "#") & " "
                                        End If
                                        strValue2 &= "Comments"
                                        Response.Write("&nbsp;<img style='cursor: pointer' alt='" & strValue2 & "' title='" & strValue2 & "' src='" & strValue1 & "' border='0' />")
                                        Response.Write("<span style='cursor: pointer' class='questions'>" & CommonFxn.DateCheck.DateToString(dtItem.Rows(intLoop).Item("EndDt"), intDtFormat, True, False) & "</span></a></div>")

                                    ElseIf blnGenerateTnA Then
                                        Response.Write("<a class='AncHomePage XXSmall' href='javascript:CallForm(" & Chr(34) & "TNA" & Chr(34) & ", " & Chr(34) & dtItem.Rows(intLoop).Item("DtlRowID") & Chr(34) & ", " & Chr(34) & IIf(intPOTypeID > 50, "302016000", "301016000") & Chr(34) & ")'>Generate</a>&nbsp;")
                                    Else : Response.Write("&nbsp;")
                                    End If
                                    Response.Write("</td>")

                                    ''  Move TnA
                                    If blnMoveTnA Then
                                        Response.Write("<td width='1%' align=left valign=top class='BorderRight" & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & "' >")
                                        If blnGenerateTnA Then
                                            strValue2 = "Convert(int, POHdr.[Status]) in (0,20,70) AND POItemHdr.[Status] in (0,20,70) " _
                                                & " And POHdr.CustomerID = '" & Trim(dtDtl.Rows(j).Item("CustomerID")) & "' " _
                                                & " And POItemDtl.ItemID = '" & Trim(dtItem.Rows(intLoop).Item("SubItemID")) & "' " _
                                                & " And POItemDtl.pRowID <> '" & Trim(dtItem.Rows(intLoop).Item("DtlRowID")) & "' "
                                            '' & " And POItemDtl.ColorID = '" & Trim(dtItem.Rows(intLoop).Item("SubColorID")) & "' "
                                            strValue = "javascript:MoveTnAOpenHelp(" & Chr(34) & strValue2 & Chr(34) & "," & Chr(34) & Trim(dtItem.Rows(intLoop).Item("DtlRowID")) & Chr(34) & ")"
                                            strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/redo.gif"
                                            Response.Write("<img style='cursor: pointer' alt='Move TnA...' title='Move TnA...' src='" & strValue1 & "' onclick='" & Replace(strValue, "'", "!~!") & "' />")
                                        Else : Response.Write("&nbsp;")
                                        End If
                                        Response.Write("</td>")
                                    End If
                                    ' Response.Write("</td>")
                                End If

                                Response.Write("<td width='1%' align=left valign=top class='BorderRight" & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & "' >")
                                If Not IsDBNull(dtItem.Rows(intLoop).Item("EndDt")) And CommonFxn.User.ContactType < 1 Then
                                    strValue = "javascript:CallForm(" & Chr(34) & "POTnAWIZ" & Chr(34) & "," & Chr(34) & Trim(dtItem.Rows(intLoop).Item("DtlRowID")) & Chr(34) & ", " & Chr(34) & IIf(intPOTypeID > 50, "302016000", "301016000") & Chr(34) & ")"
                                    strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/wizard.gif"
                                    Response.Write("<img style='cursor: pointer' alt='PO TnA Wizard...' title='PO TnA Wizard...' src='" & strValue1 & "' onclick='" & Trim(strValue) & "' />")
                                Else : Response.Write("&nbsp;")
                                End If
                                Response.Write("</td>")
                                ' ------------------------------------------------------------------

                                ' Remove Checkbox
                                If (blnHold Or blnApprove Or blnDelete) Then
                                    Response.Write("<td align='center' valign='top' class='BorderRightSilver" & IIf(blnPORepeat, "", " BorderTopSilver") & " XXSmall'>")

                                    If Not blnPORepeat And dtDtl.Rows(j).Item("TeamMode") > 0 Then
                                        strValue = Trim(dtDtl.Rows(j).Item("pRowID")) & "|" & Trim(strPORef)
                                        Response.Write("<input type='checkbox' id='chkSelect_" & iCheckbox & "' name='chkSelect_" & iCheckbox & "' value='" & Replace(Replace(strValue, ",", "~"), "'", "&#039;") & "' />")
                                        iCheckbox += 1
                                    End If
                                    Response.Write("&nbsp;</td>")
                                End If
                            End If

                        ElseIf intPOMode = 1 Then '' And dtActivity.Rows.Count > 0 Then     ' PO Track
                            dtActivity = GetActivities(dtItem.Rows(intLoop).Item("DtlRowID"))

                            For intAct = 0 To dtActivity.Rows.Count - 1

                                Response.Write("<td nowrap align=Left valign=top class='BorderRight " & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & IIf(intAct = dtActivity.Rows.Count - 1, " BorderRightSilver", " BorderRight") & "' >")

                                If Trim(dtActivity.Rows(intAct).Item("POTnARowID")) <> "" Then          ' Comment 
                                    strValue = "javascript:CallForm(" & Chr(34) & "COM" & Chr(34) & "," _
                                        & Chr(34) & Trim(dtActivity.Rows(intAct).Item("POTnARowID")) & Chr(34) & "," _
                                        & Chr(34) & "41" & Chr(34) & "," _
                                        & Chr(34) & Trim(dtDtl.Rows(j).Item("IIPONo")) _
                                                & " - " & FrontObject.removeZeros(dtItem.Rows(intLoop).Item("SetItemNo"), 2) _
                                                & " - " & Replace(Replace(Trim(dtActivity.Rows(intAct).Item("ActivityDescr")), "'", "&#039;"), Chr(34), "") _
                                                & Chr(34) & "," _
                                        & Chr(34) & "" & strCaptionBuyerPO & " No. - " & Replace(Trim(dtDtl.Rows(j).Item("BuyerPONo")), "'", "&#39;") & "; " _
                                                & "" & strCaptionTempPONo & " - " & Trim(dtDtl.Rows(j).Item("IIPONo")) & "; " _
                                                & "PO ID - " & FrontObject.removeZeros(dtDtl.Rows(j).Item("pRowID"), 3) & "; " _
                                                & "Customer - " & Replace(Trim(dtDtl.Rows(j).Item("Customer")), "'", "&#39;") & "; " _
                                                & "Vendor - " & Replace(Trim(dtDtl.Rows(j).Item("Vendor")), "'", "&#39;") & "; " _
                                                & "SKU - " & FrontObject.removeZeros(dtItem.Rows(intLoop).Item("SetItemNo"), 2) & "; " _
                                                & "Customer Item Description - " & Replace(Replace(Replace(Replace(dtItem.Rows(intLoop).Item("CustomerItemDescr"), Chr(34), ""), "'", "&#039;"), Chr(10), ""), Chr(13), "\n") & "; " _
                                                & "Customer Ref. - " & Replace(Replace(Trim(dtItem.Rows(intLoop).Item("CustomerItemRef")), Chr(34), ""), "'", "&#039;") & "; " _
                                                & "Vendor Ref. - " & Replace(Replace(Replace(Trim(dtItem.Rows(intLoop).Item("VendorItemRef")), "'", "&#039;"), Chr(34), ""), "\", "") & "; " _
                                                & "" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "31")) & " - " & Replace(Replace(Replace(Trim(dtItem.Rows(intLoop).Item("CustomerItemRef2")), Chr(34), ""), "'", "&#039;"), "\", "") & "; " _
                                                & "Activity - " & Replace(Replace(Replace(Trim(dtActivity.Rows(intAct).Item("ActivityDescr")), "'", "&#039;"), Chr(34), ""), "\", "") _
                                                & Chr(34) & ")"

                                    intAllCommentCount = 0 : intUnreadCommentCount = 0
                                    strValue1 = POFxn.GetCommentIcon("41", Trim(dtActivity.Rows(intAct).Item("POTnARowID")), intAllCommentCount, intUnreadCommentCount, CommonFxn.User.ID)
                                    strValue2 = IIf(intAllCommentCount < 1, "", IIf(intUnreadCommentCount < 1, "", Format(intUnreadCommentCount, "#") & " of ") & Format(intAllCommentCount, "#") & " ") & "Comments"
                                    Response.Write("&nbsp;<img style='cursor: pointer' alt='" & strValue2 & "' title='" & strValue2 & "' src='" & strValue1 & "' onclick='" & strValue & "' />")
                                End If
                                '----------------------

                                If Not IsDBNull(dtActivity.Rows(intAct).Item("ActualDt")) Then
                                    Response.Write("<img alt='Done' title='Done' border='0' src='" & IIf(CommonFxn.DateCheck.GetDatesDifference(dtActivity.Rows(intAct).Item("EstimatedDt"), dtActivity.Rows(intAct).Item("ActualDt")) >= 0, FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptIcon), FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptRed)) & "' />")
                                    Response.Write("<a class='" & IIf(CommonFxn.DateCheck.GetDatesDifference(dtActivity.Rows(intAct).Item("EstimatedDt"), dtActivity.Rows(intAct).Item("ActualDt")) >= 0, "questions", "ErrorMessage XXSmall") & "' href='javascript:CallForm(" & Chr(34) & "CAL" & Chr(34) & ", " & Chr(34) & dtItem.Rows(intLoop).Item("DtlRowID") & Chr(34) & ", " & Chr(34) & IIf(intPOTypeID > 50, "302016000", "301016000") & Chr(34) & ")'>")
                                    Response.Write("&nbsp;" & CommonFxn.DateCheck.DateToString(dtActivity.Rows(intAct).Item("ActualDt"), intDtFormat, True, False) & "</a>")
                                ElseIf Not IsDBNull(dtActivity.Rows(intAct).Item("EstimatedDt")) Then
                                    Response.Write("<img alt='Pending' title='Pending' border='0' src='" & IIf(CommonFxn.DateCheck.GetDatesDifference(dtActivity.Rows(intAct).Item("EstimatedDt"), Now) >= 0, FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.Hourglass), FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.HourglassMinus)) & "' />")
                                    Response.Write("<a class='" & IIf(CommonFxn.DateCheck.GetDatesDifference(dtActivity.Rows(intAct).Item("EstimatedDt"), Now) >= 0, "questions", "ErrorMessage XXSmall Bold") & "' href='javascript:CallForm(" & Chr(34) & "CAL" & Chr(34) & ", " & Chr(34) & dtItem.Rows(intLoop).Item("DtlRowID") & Chr(34) & ", " & Chr(34) & IIf(intPOTypeID > 50, "302016000", "301016000") & Chr(34) & ")'>")
                                    Response.Write("&nbsp;" & CommonFxn.DateCheck.DateToString(dtActivity.Rows(intAct).Item("EstimatedDt"), intDtFormat, True, False) & "</a>")
                                Else : Response.Write("&nbsp")
                                End If
                                Response.Write("</td>")
                            Next
                        End If
                        Response.Write("</tr>")
                        intRow += 1
                        strSetRowID = Trim(dtItem.Rows(intLoop).Item("pRowID"))
                        strPORowID = Trim(dtDtl.Rows(j).Item("pRowID"))
                        If InStr("__20__50__65__70__", "_" & Val(dtDtl.Rows(j).Item("Status")).ToString("00") & "_") > 0 Then intRework += 1
                        If InStr("__20__", "_" & Val(dtDtl.Rows(j).Item("Status")).ToString("00") & "_") > 0 Then intRework20 += 1
                    Next
                Next
                intLoop = IIf(blnShowSeason, 1, 0) + IIf(blnShowTheme, 1, 0) + IIf(blnShowItemBriefDescr, 1, 0)
                Response.Write("<tr><td class='FourPX BorderTopSilver' colspan='" & 15 + IIf(intPOMode = 2, 0, 1) + IIf(intPOMode = 0, 13 + intLoop + IIf(blnMoveTnA, 1, 0), IIf(intPOMode = 2, 10 + IIf(blnPO, 0, 2), 5 + dtActivity.Rows.Count + intLoop)) & "'>")
                Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='" & iCheckbox & "' />")
                Response.Write("<input type='hidden' id='hdCheckBoxCountGenerateTnA' name='hdCheckBoxCountGenerateTnA' value='" & intPOGenerateTnA & "' />")
                Response.Write("&nbsp;</td></tr>")
                Response.Write("</table>")

                ' ========== Fill Grid - Java Script =======================================================================
                Dim sbScript As New System.Text.StringBuilder
                sbScript.Append("<script type='text/javascript' language='javascript'>" & vbNewLine)

                ' ---------- Hide Theme & Item Brief Descr ------------------------------------
                intLoop = 2
                If Not blnShowItemBriefDescr Then
                    sbScript.Append("ShowTree('tdItemBriefDescr', false);" & vbNewLine)
                    intLoop -= 1
                End If

                If Not blnShowTheme Then
                    sbScript.Append("ShowTree('tdTheme', false);" & vbNewLine)
                    intLoop -= 1
                End If
                If (intLoop > 0) Then
                    sbScript.Append("var tdItemDescr = document.getElementById('tdItemDescr');" & vbNewLine)
                    sbScript.Append("tdItemDescr.colSpan = tdItemDescr.colSpan + " & intLoop & ";" & vbNewLine)
                End If
                ' -----------------------------------------------------------------------------

                ' ---------- TnA Generation ---------------------------------------------------
                If intPOGenerateTnA < 1 Then
                    'sbScript.Append("if(document.Form1.chkGenerateTnAAll != null)" & vbNewLine)
                    'sbScript.Append("   document.Form1.chkGenerateTnAAll.style.visibility = 'hidden';" & vbNewLine)
                    sbScript.Append("   SetAttributeByID('chkGenerateTnASelectAll', 'chk', 'visibility', 'hidden');" & vbNewLine)
                End If
                ' -----------------------------------------------------------------------------
                sbScript.Append("</script>" & vbNewLine)
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@FillGrid_JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
                ' ==========================================================================================================

                '' ========== Build Menu ====================================================================================
                '' --- Build Menu --------------------------------------------------------------
                'mnuBulkUpdate.Items.Clear()
                'Dim c1MenuItem As New C1MenuItem
                'c1MenuItem = FrontObject.CreateC1MenuItem(0, "Bulk Update", "")
                'mnuBulkUpdate.Items.Add(c1MenuItem)

                'If intPOMode = 0 Then
                '    FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 0, " &nbsp; Update PO CBM & Weight &nbsp; &nbsp; ", "javascript:CheckItemSelection('Are you sure to Update CBM & Weight From Item Master into the selected PO Nos.',99) ")
                '    If blnApprove Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 1, " &nbsp; Approve Purchase Order &nbsp; &nbsp; ", "javascript:CheckItemSelection('Are you sure to APPROVE & LOCK the selected PO Nos.',70) ")
                '    If intPOGenerateTnA > 0 Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 7, " &nbsp; Generate TnA &nbsp; &nbsp; ", "javascript:CheckItemSelection('Are you sure to Generate TnA for selected PO Nos?',101)")
                '    If blnHold Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 2, " &nbsp; Hold Purchase Order &nbsp; &nbsp; ", "javascript:CheckItemSelection('Are you sure to HOLD the selected PO Nos.',20) ")
                '    If blnApprove Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 3, " &nbsp; Cancel Purchase Order &nbsp; &nbsp; ", "javascript:CheckItemSelection('Are you sure to CANCEL the selected PO Nos.',50) ")
                '    If blnApprove Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 4, " &nbsp; Close Purchase Order &nbsp; &nbsp; ", "javascript:CheckItemSelection('Are you sure to CLOSE the selected PO Nos.?',65)")
                '    If blnDelete Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 5, " &nbsp; Delete Purchase Order &nbsp; &nbsp; ", "javascript:CheckItemSelection('Are you sure to DELETE the selected PO No.?',93)")
                '    If ((intRework > 0 And blnApprove) Or (intRework20 > 0 And blnHold)) Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 6, " &nbsp; Rework  ", "javascript:CheckItemSelection('Are you sure to OPEN the selected PO No.?',90)")
                'End If
                '' -----------------------------------------------------------------------------
                'Try
                '    mnuBulkUpdate.DisplayVisible = mnuBulkUpdate.Items(0).Items.Count > 0
                'Catch ex As Exception

                'End Try
                '' ==========================================================================================================

            End If
        End Sub
#End Region

#Region " Hierarchial View "
        Private Sub FillGridTree()
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            Response.Write("<tr>")
            Response.Write("<td width='20%' align='center'>&nbsp;</td>")
            Response.Write("<td width='60%' align='center'>")
            Response.Write("<iframe id='ifrBody' name='ifrBody' frameborder='no' width='100%' height='100%' src='../sysImages/blank.gif'></iframe>")
            Response.Write("</td>")
            Response.Write("<td width='20%' align='center'>&nbsp;</td>")
            Response.Write("</tr>")
            Response.Write("</table>")
        End Sub
#End Region

#Region " Ajax "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SetPOItemVisibility(ByVal strPOItemHdrID As String, ByVal intHotStatus As Int16) As Int16
            POFxn = New POClass(HttpContext.Current.Session("CommonFxn"))
            Return POFxn.SetPOItemVisibility(strPOItemHdrID, intHotStatus)
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function CheckTeamRelation(ByVal strTeamID As String, ByVal strMRID As String, ByVal strLRID As String, ByVal strQRID As String, ByVal strQPAID As String, ByVal strCustomerID As String, ByVal strVendorID As String, ByVal strDeptID As String, ByVal strMerchID As String, ByVal intPOTypeID As Integer) As String
            Dim strQuery, strRelationError As String
            Dim intLoop As Integer

            CommonFxn = HttpContext.Current.Session("CommonFxn")

            ' --- Get Team versus MR ----------------------------------------------
            strQuery = " Select Count(*) As Cnt From TeamDtl " & _
                " Where TeamHdrID = '" & strTeamID & "' And UserType = '01' And SubTeamID = '" & strMRID & "' "
            ' --- Get Team versus LR ----------------------------------------------
            strQuery &= "           " & Chr(253) & "            " & _
                " Select Count(*) As Cnt From TeamDtl " & _
                " Where TeamHdrID = '" & strTeamID & "' And UserType = '02' And SubTeamID = '" & strLRID & "' "
            ' --- Get Team versus QR ----------------------------------------------
            strQuery &= "           " & Chr(253) & "            " & _
                " Select Count(*) As Cnt From TeamDtl " & _
                " Where TeamHdrID = '" & strTeamID & "' And UserType = '03' And SubTeamID = '" & strQRID & "' "
            ' --- Get Team versus QPA ---------------------------------------------
            strQuery &= "           " & Chr(253) & "            " & _
                " Select Count(*) As Cnt From TeamDtl " & _
                " Where TeamHdrID = '" & strTeamID & "' And UserType = '04' And SubTeamID = '" & strQPAID & "' "
            ' --- Get MR versus Customer ------------------------------------------
            strQuery &= "           " & Chr(253) & "            " & _
                " Select Count(*) As Cnt From TeamAssociate " & _
                " Where AssoID = '" & strCustomerID & "' And AssoMainID = '01' And SubTeamID = '" & strMRID & "' "
            ' --- Get QR versus Vendor --------------------------------------------
            strQuery &= "           " & Chr(253) & "            " & _
                " Select Count(*) As Cnt From TeamAssociate " & _
                " Where AssoID = '" & strVendorID & "' And AssoMainID = '02' And SubTeamID = '" & strQRID & "' "
            Dataset = CommonFxn.GetData(strQuery)
            ' ---------------------------------------------------------------------
            ' --- Get Department versus Customer ----------------------------------
            strQuery &= "           " & Chr(253) & "            " & _
                " Select Count(*) As Cnt From AssoDepartment " & _
                " Where AssoID = '" & strCustomerID & "' And AssoMainID = '01' And pRowID = '" & strDeptID & "' "
            ' ---------------------------------------------------------------------
            ' --- Get Merchandiser versus Vendor ----------------------------------
            strQuery &= "           " & Chr(253) & "            " & _
                " Select Count(*) As Cnt From AssoContact " & _
                " Where AssoID = '" & strVendorID & "' And AssoMainID = '02' And pRowID = '" & strMerchID & "' "
            Dataset = CommonFxn.GetData(strQuery)
            ' ---------------------------------------------------------------------

            strRelationError = ""
            For intLoop = 0 To Dataset.Tables.Count - 1
                If (intLoop = 4 And intPOTypeID > 50) _
                        Or (intLoop = 5 And intPOTypeID > 20 And intPOTypeID < 30) _
                        Or (intLoop = 6 And intPOTypeID > 50) _
                        Or (intLoop = 7 And intPOTypeID > 20 And intPOTypeID < 30) Then
                    strRelationError &= "0"
                Else
                    strRelationError &= IIf(Dataset.Tables(intLoop).Rows(0).Item(0) > 0, "0", "1")
                End If
            Next

            Return strRelationError
        End Function

        '<Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.ReadWrite)> _
        'Public Function SetPOOrderType_SaveViaAJAX(ByVal strPOID As String, ByVal sOrderType As String) As String
        '    CommonFxn = HttpContext.Current.Session("CommonFxn")
        '    FrontObject = New FrontCommon(CommonFxn)

        '    If Trim(strPOID) = "" OrElse Trim(sOrderType) = "" Then Return "Incorrect Parameters."
        '    If CommonFxn.ExecuteQuery("UPDATE POHdr SET OrderType = " & Val(sOrderType) & " WHERE pRowID = '" & Trim(strPOID) & "' ") < 0 Then Return "Could not Update Order Type."
        '    Return ""
        'End Function
#End Region

#End Region

#Region " Delete, Hold, Approve, Cancel, Close, Rework, Generate TnA "
        Protected Sub btnBulkUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnBulkUpdate.ServerClick
            Dim strTemp, arrCheck(), arrRow(), strStatus, strAddOnParam As String
            Dim i, iStatus As Integer

            iStatus = Val(Request("hdBulkActionType"))
            If iStatus < 1 Then Exit Sub

            '' Move TnA
            strAddOnParam = Trim(Request("hdBulkUpdateAddParam"))

            If iStatus = 177 Then '' Move TnA
                arrRow = Split(strAddOnParam, "|")
                If arrRow.Length < 2 Then ReDim Preserve arrRow(1)
                If Not POFxn.MovePOTnA(arrRow(0), arrRow(1)) Then
                    ErrorCode2Msg("Count Not Move TnA")
                End If
                dtDtl = FillData()
                Exit Sub
            End If
            ''
            strTemp = Trim(Request("hdBulkActionParameter"))
            'If iStatus = 101 Then
            '    strTemp = Request("chkGenerateTnA")
            'Else : strTemp = Trim(Request("hdBulkActionParameter"))
            'End If

            If Trim(strTemp) = "" Then Exit Sub

            arrCheck = Split(strTemp, "~")

            For i = 0 To arrCheck.Length - 1
                arrRow = Split(arrCheck(i), "|")
                If Trim(arrRow(0)) = "" Or arrRow.Length < 2 Then Continue For

                If arrRow.Length < 4 Then ReDim Preserve arrRow(3)
                If iStatus = 93 Then
                    strTemp = POFxn.RemovePO(arrRow(0))
                ElseIf iStatus = 99 Then
                    strTemp = POFxn.ComputePO_CBM_Weight(arrRow(0))
                ElseIf iStatus = 101 Then
                    strTemp = GeneratePOTnA(arrRow(0), strAddOnParam, arrRow(2), arrRow(3))
                ElseIf iStatus = 110 Then                   ' Change QPA
                    strTemp = POFxn.UpdatePOTeams(arrRow(0), strLoggedInQPAID, "QPAID", "04")
                Else
                    strStatus = Format(IIf(iStatus < 90, iStatus, 0), "00")
                    strTemp = POFxn.SavePOStatus(arrRow(0), strStatus, strAddOnParam)
                End If
                strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") _
                    & IIf(Trim(strTemp) <> "", 0, 1) _
                    & "`" & IIf(Trim(arrRow(1)) <> "", Trim(arrRow(1)), FrontObject.removeZeros(arrRow(0), 3)) _
                    & "`" & strTemp
            Next
            dtDtl = FillData()
        End Sub
        'Protected Sub btnRemove_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnBulkUpdate.ServerClick
        '    Dim strTemp, arrCheck(), arrRow(), strStatus, strAddOnParam As String
        '    Dim i, iStatus As Integer

        '    iStatus = Val(Request("hdBulkActionType"))
        '    If iStatus < 1 Then Exit Sub
        '    strAddOnParam = Trim(Request("hdBulkUpdateAddParam"))

        '    If iStatus = 177 Then '' Move TnA
        '        arrRow = Split(strAddOnParam, "|")
        '        If arrRow.Length < 2 Then ReDim Preserve arrRow(1)
        '        If Not POFxn.MovePOTnA(arrRow(0), arrRow(1)) Then
        '            ErrorCode2Msg("Count Not Move TnA")
        '        End If
        '        dtDtl = FillData()
        '        Exit Sub
        '    End If

        '    If iStatus = 101 Then
        '        strTemp = Request("chkGenerateTnA")
        '    Else : strTemp = Request("chkRemAdd")
        '    End If

        '    If Trim(strTemp) = "" Then Exit Sub

        '    arrCheck = Split(strTemp, ",")
        '    For i = 0 To arrCheck.Length - 1
        '        arrRow = Split(Replace(arrCheck(i), "~", ","), "|")
        '        If arrRow.Length < 4 Then ReDim Preserve arrRow(3)
        '        If iStatus = 93 Then
        '            strTemp = POFxn.RemovePO(arrRow(0))
        '        ElseIf iStatus = 99 Then
        '            strTemp = POFxn.ComputePO_CBM_Weight(arrRow(0))
        '        ElseIf iStatus = 101 Then
        '            strTemp = GeneratePOTnA(arrRow(0), strAddOnParam, arrRow(2), arrRow(3))
        '        Else
        '            strStatus = Format(IIf(iStatus < 90, iStatus, 0), "00")
        '            strTemp = POFxn.SavePOStatus(arrRow(0), strStatus, strAddOnParam)
        '        End If
        '        strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") _
        '            & IIf(Trim(strTemp) <> "", 0, 1) _
        '            & "`" & IIf(Trim(arrRow(1)) <> "", Trim(arrRow(1)), FrontObject.removeZeros(arrRow(0), 3)) _
        '            & "`" & strTemp
        '    Next
        '    dtDtl = FillData()
        'End Sub
        Private Function GeneratePOTnA(ByVal strPOItemDtlID As String, ByVal strDateTypeSelection As String, ByVal strStartDates As String, ByVal strEndDates As String) As String
            Dim arrDateTypeSelection(), arrDate(), strStartDate, strEndDate, strView As String
            Dim intError, intDaysDifference As Integer
            Dim dtStartDt, dtEndDt As Object

            ' ---- Get Date Selection --------------------------------------------
            arrDateTypeSelection = Split(strDateTypeSelection, "~")
            If arrDateTypeSelection.Length < 2 Then ReDim Preserve arrDateTypeSelection(1)
            ' --------------------------------------------------------------------

            ' ---- Get Dates -----------------------------------------------------
            arrDate = Split(strStartDates, Chr(7))
            If arrDate.Length < 10 Then ReDim Preserve arrDate(9)
            strStartDate = Trim(arrDate(Val(arrDateTypeSelection(0))))

            arrDate = Split(strEndDates, Chr(7))
            If arrDate.Length < 10 Then ReDim Preserve arrDate(9)
            strEndDate = Trim(arrDate(Val(arrDateTypeSelection(1))))
            ' --------------------------------------------------------------------

            ' ---- Validate Dates ------------------------------------------------
            ' Start Date
            strView = FrontObject.IsHoliday(strStartDate, intDtFormat)
            If Trim(strView) <> "" And Not blnCanPlanOnHoliday Then
                strStartDate = FrontObject.GetWorkingDay(strStartDate, intDtFormat, 1)
            End If

            ' Delivery Target
            strView = FrontObject.IsHoliday(strEndDate, intDtFormat)
            If Trim(strView) <> "" And Not blnCanPlanOnHoliday Then
                strEndDate = FrontObject.GetWorkingDay(strEndDate, intDtFormat, -1)
            End If

            ' Day Difference
            intDaysDifference = CommonFxn.DateCheck.GetStringDatesDifference(strStartDate, strEndDate, intDtFormat)
            If intDaysDifference < 0 Then Return "Incorrect date range."
            ' -------------------------------------------------------------------------------

            ' ---- Validate Dates ------------------------------------------------
            intError = 0 : dtStartDt = DBNull.Value : dtEndDt = DBNull.Value
            Try
                dtStartDt = CommonFxn.DateCheck.GetStringToDate(strStartDate, intDtFormat)
                dtEndDt = CommonFxn.DateCheck.GetStringToDate(strEndDate, intDtFormat)
            Catch ex As Exception
                intError = 1
            End Try

            If intError < 1 Then If IsDBNull(dtStartDt) Or IsDBNull(dtEndDt) Then intError = 1
            If intError < 1 Then If CommonFxn.DateCheck.GetDatesDifference(dtStartDt, dtEndDt) < 1 Then intError = 1
            If intError > 0 Then Return "The TnA Start / End Date is invalid.  Could not generate TnA."
            ' --------------------------------------------------------------------

            ' ---- Generate TnA --------------------------------------------------
            If Not POFxn.GeneratePOTnA(strPOItemDtlID, dtStartDt, dtEndDt) Then
                Return "Could not generate TnA for some of the Items"
            End If
            ' --------------------------------------------------------------------

            Return ""
        End Function
#End Region

#Region " Transfer POs "
        Protected Sub btnSaveTransfer_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSaveTransfer.ServerClick
            Dim intLoop, intPOTypeID As Integer
            Dim strPOIDs(), strPOTypeIDs(), strVendorIDs(), strMerchIDs(), strDeptIDs(), strBuyerIDs(), strTeamIDs(), strMRIDs(), strQRIDs(), strLRIDs(), strQPAIDs(), _
                strOldVendorIDs(), strOldMerchIDs(), strOldDeptIDs(), strOldBuyerIDs(), strOldTeamIDs(), strOldMRIDs(), strOldQRIDs(), strOldLRIDs(), strOldQPAIDs(), _
                strVendorUsage(), strQRTeamUsage(), strLRTeamUsage() As String
            Dim strQry, strPOHdrQry As String
            Dim blnError As Boolean

            strPOIDs = Request.Form.GetValues("hdPORowID")
            strPOTypeIDs = Request.Form.GetValues("hdPOTypeID")
            strOldVendorIDs = Request.Form.GetValues("hdVendorID")
            strVendorIDs = Request.Form.GetValues("hdVendorID1")
            strOldMerchIDs = Request.Form.GetValues("hdVendMerchID")
            strMerchIDs = Request.Form.GetValues("hdVendMerchID1")

            strOldBuyerIDs = Request.Form.GetValues("hdBuyerID")
            strBuyerIDs = Request.Form.GetValues("hdBuyerID1")
            strOldDeptIDs = Request.Form.GetValues("hdCustomerDeptID")
            strDeptIDs = Request.Form.GetValues("hdCustomerDeptID1")

            strOldTeamIDs = Request.Form.GetValues("hdTeamID")
            strTeamIDs = Request.Form.GetValues("hdTeamID1")
            strOldMRIDs = Request.Form.GetValues("hdMRTeamID")
            strMRIDs = Request.Form.GetValues("hdMRTeamID1")
            strOldQRIDs = Request.Form.GetValues("hdQRTeamID")
            strQRIDs = Request.Form.GetValues("hdQRTeamID1")
            strOldLRIDs = Request.Form.GetValues("hdLRTeamID")
            strLRIDs = Request.Form.GetValues("hdLRTeamID1")
            strOldQPAIDs = Request.Form.GetValues("hdQPATeamID")
            strQPAIDs = Request.Form.GetValues("hdQPATeamID1")
            strVendorUsage = Request.Form.GetValues("hdVendorUsage")
            strQRTeamUsage = Request.Form.GetValues("hdQRTeamUsage")
            strLRTeamUsage = Request.Form.GetValues("hdLRTeamUsage")

            If IsNothing(strPOIDs) Then Exit Sub

            For intLoop = 1 To strPOIDs.Length - 1
                strPOHdrQry = "" : blnError = False

                intPOTypeID = Val(strPOTypeIDs(intLoop))
                If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                    ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                    Exit Sub
                End If

                ' === Update Vendor ============================================================
                If Not blnError And Trim(strVendorIDs(intLoop)) <> Trim(strOldVendorIDs(intLoop)) And Trim(strVendorIDs(intLoop)) <> "" And Val(strVendorUsage(intLoop)) < 1 Then
                    strPOHdrQry &= IIf(Trim(strPOHdrQry) = "", "", ", ") & " VendorID = '" & Trim(strVendorIDs(intLoop)) & "' "
                    If (intPOTypeID > 20 And intPOTypeID < 30) Then
                        strPOHdrQry &= IIf(Trim(strPOHdrQry) = "", "", ", ") & " CompanyID = '" & Trim(strVendorIDs(intLoop)) & "' "
                    End If
                End If
                ' ==============================================================================

                ' === Update Merchandiser ======================================================
                If (intPOTypeID < 20 Or intPOTypeID > 30) And Not blnError And Trim(strMerchIDs(intLoop)) <> Trim(strOldMerchIDs(intLoop)) And Trim(strMerchIDs(intLoop)) <> "" Then
                    strPOHdrQry &= IIf(Trim(strPOHdrQry) = "", "", ", ") & " MerchID = '" & Trim(strMerchIDs(intLoop)) & "' "
                End If
                ' ==============================================================================

                ' === Update Buyer =============================================================
                If Not IsNothing(strBuyerIDs) Then
                    If intPOTypeID < 50 And Not blnError And Trim(strBuyerIDs(intLoop)) <> Trim(strOldBuyerIDs(intLoop)) And Trim(strBuyerIDs(intLoop)) <> "" Then
                        strPOHdrQry &= IIf(Trim(strPOHdrQry) = "", "", ", ") & " BuyerID = '" & Trim(strBuyerIDs(intLoop)) & "' "
                    End If
                End If
                ' ==============================================================================

                ' === Update Department ========================================================
                If Not IsNothing(strDeptIDs) Then
                    If intPOTypeID < 50 And Not blnError And Trim(strDeptIDs(intLoop)) <> Trim(strOldDeptIDs(intLoop)) And Trim(strDeptIDs(intLoop)) <> "" Then
                        strPOHdrQry &= IIf(Trim(strPOHdrQry) = "", "", ", ") & " DeptID = '" & Trim(strDeptIDs(intLoop)) & "' "
                    End If
                End If

                ' ==============================================================================

                ' === Update Main Team =========================================================
                If Trim(strTeamIDs(intLoop)) <> Trim(strOldTeamIDs(intLoop)) And Trim(strTeamIDs(intLoop)) <> "" Then
                    strPOHdrQry &= IIf(Trim(strPOHdrQry) = "", "", ", ") & " TeamID = '" & Trim(strTeamIDs(intLoop)) & "' "
                End If
                ' ==============================================================================

                ' === Update MR Team ===========================================================
                If Not blnError And Trim(strMRIDs(intLoop)) <> Trim(strOldMRIDs(intLoop)) And Trim(strMRIDs(intLoop)) <> "" Then
                    strPOHdrQry &= IIf(Trim(strPOHdrQry) = "", "", ", ") & " MRTeam = '" & Trim(strMRIDs(intLoop)) & "' "
                    blnError = UpdatePOTnA(strPOIDs(intLoop), "01", strMRIDs(intLoop))
                End If
                ' ==============================================================================

                ' === Update LR Team ===========================================================
                If Not blnError And Trim(strLRIDs(intLoop)) <> Trim(strOldLRIDs(intLoop)) And Trim(strLRIDs(intLoop)) <> "" And Val(strLRTeamUsage(intLoop)) < 1 Then
                    strPOHdrQry &= IIf(Trim(strPOHdrQry) = "", "", ", ") & " LRID = '" & Trim(strLRIDs(intLoop)) & "' "
                    blnError = UpdatePOTnA(strPOIDs(intLoop), "02", strLRIDs(intLoop))
                End If
                ' ==============================================================================

                ' === Update QR Team ===========================================================
                If Not blnError And Trim(strQRIDs(intLoop)) <> Trim(strOldQRIDs(intLoop)) And Trim(strQRIDs(intLoop)) <> "" Then '' And Val(strQRTeamUsage(intLoop)) < 1 Then
                    strPOHdrQry &= IIf(Trim(strPOHdrQry) = "", "", ", ") & " QRID = '" & Trim(strQRIDs(intLoop)) & "' "
                    blnError = UpdatePOTnA(strPOIDs(intLoop), "03", strQRIDs(intLoop))
                    blnError = UpdateInspectionReports(strPOIDs(intLoop), strQRIDs(intLoop))
                End If
                ' ==============================================================================

                ' === Update QPA Team ==========================================================
                If Not blnError And Trim(strQPAIDs(intLoop)) <> Trim(strOldQPAIDs(intLoop)) And Trim(strQPAIDs(intLoop)) <> "" Then
                    strPOHdrQry &= IIf(Trim(strPOHdrQry) = "", "", ", ") & " QPAID = '" & Trim(strQPAIDs(intLoop)) & "' "
                    blnError = UpdatePOTnA(strPOIDs(intLoop), "04", strQPAIDs(intLoop))
                End If
                ' ==============================================================================

                ' === Update PO Header =========================================================
                If Not blnError And Trim(strPOHdrQry) <> "" Then
                    strQry = " Update POHdr set " & strPOHdrQry & " " & _
                        " Where pRowID = '" & Trim(strPOIDs(intLoop)) & "' "
                    blnError = CommonFxn.ExecuteQuery(strQry, Trim(strPOIDs(intLoop)), "Updation", "POHdr") < 0
                End If
                ' ==============================================================================

                If blnError Then
                    ErrorCode2Msg("Could not Update Team Information for PO No. " & FrontObject.removeZeros(strPOIDs(intLoop), 3) & "!")
                    CommonFxn.ExecuteQuery("Rollback Tran")
                Else
                    CommonFxn.ExecuteQuery("Commit Tran")
                End If
            Next

            dtDtl = FillData()
        End Sub
        Private Function UpdatePOTnA(ByVal strPOID As String, ByVal strSubTeamType As String, ByVal strSubTeamID As String, Optional ByVal blnLeaveDoneActivity As Boolean = False) As Boolean
            Dim strQry As String
            strQry = " Update POTnA Set SubTeamID = '" & strSubTeamID & "' From POTnA " & _
                " Inner Join POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
                " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                " Where POItemHdr.POID = '" & strPOID & "' And SubTeamType = " & Val(strSubTeamType) & " "
            If blnLeaveDoneActivity Then strQry &= " And POTnA.ActualDt is null "
            UpdatePOTnA = CommonFxn.ExecuteQuery(strQry) < 0
        End Function
        Private Function UpdateInspectionReports(ByVal strPOID As String, ByVal strSubTeamID As String) As Boolean
            Dim strQry, strHeadUserID As String
            strQry = " Update QRFeedbackHdr Set QRID = '" & strSubTeamID & "' " & _
                " From QRFeedbackHdr QRHdr " & _
                " Inner Join QRPOItemDtl QRItem on QRHdr.pRowID = QRItem.QRHdrID " & _
                " Inner Join POItemDtl on POItemDtl.pRowID = QRItem.POItemDtlRowID " & _
                " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                " Where Convert(int,QRHdr.Status) not in (20, 40, 45, 50, 60, 62) " & _
                "       And POItemHdr.POID = '" & strPOID & "' And QRHdr.QRID <> '" & strSubTeamID & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return True

            strHeadUserID = FrontObject.RetrieveInfo("SubTeamDtl", "SubTeamHdrID = '" & strSubTeamID & "' And IsHead > 0", "pRowID")
            If Trim(strHeadUserID) = "" Then Return True

            strQry = " Update QRFeedbackHdr Set InspectorID = sdQR1.pRowID " & _
                " From QRFeedbackHdr QRHdr " & _
                " Inner Join QRPOItemDtl QRItem on QRHdr.pRowID = QRItem.QRHdrID " & _
                " Inner Join POItemDtl on POItemDtl.pRowID = QRItem.POItemDtlRowID " & _
                " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                " Inner Join SubTeamDtl sdQR on sdQR.pRowID = QRHdr.InspectorID " & _
                " Inner Join SubTeamDtl sdQR1 on sdQR1.SubTeamHdrID = QRHdr.QRID And sdQR1.UserID = sdQR.UserID " & _
                " Where Convert(int,QRHdr.Status) not in (20, 40, 45, 50, 60, 62) " & _
                "       And POItemHdr.POID = '" & strPOID & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return True

            strQry = " Update QRFeedbackHdr Set InspectorID = '" & Trim(strHeadUserID) & "' " & _
                " From QRFeedbackHdr QRHdr " & _
                " Inner Join QRPOItemDtl QRItem on QRHdr.pRowID = QRItem.QRHdrID " & _
                " Inner Join POItemDtl on POItemDtl.pRowID = QRItem.POItemDtlRowID " & _
                " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                " Where Convert(int,QRHdr.Status) not in (20, 40, 45, 50, 60, 62) " & _
                "       And POItemHdr.POID = '" & strPOID & "' " & _
                "       And QRHdr.InspectorID not in (Select sdQR.pRowID From SubTeamDtl sdQR " & _
                "                                           Inner Join SubTeamHdr shQR on shQR.pRowID = sdQR.SubTeamHdrID And shQR.UserType = '03' " & _
                "                                           Where sdQR.pRowID = QRHdr.InspectorID And shQR.pRowID = QRHdr.QRID) "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return True


            Return False
        End Function
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

#Region " Client Side Script"
        Private Sub BuildClientSideScript()
            Dim sbScript As New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.PONav,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            ' ----------------------------------------------------------------------

            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('PONAV', PONav, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            ' -------------------- Page Load ----------------------------------------------

            sbScript.Append("function pload() { " & vbNewLine)

            If Trim(strRemoveStatus) <> "" Then
                sbScript.Append(" setTimeout(" & Chr(34) & "jsShowRemoveList('" & FrontObject.FixURL(Trim(strRemoveStatus), False) & "')" & Chr(34) & ", 500);" & vbNewLine)
            End If

            sbScript.Append("   var objFrame =  GetObjectByID('ifrBody');" & vbNewLine)

            sbScript.Append("   if(objFrame != null) { " & vbNewLine)
            sbScript.Append("       objFrame.height = screen.availHeight - 280; " & vbNewLine)
            sbScript.Append("       objFrame.src = jRootPath + '/PO/PO/PO.aspx?OptionID=" & strOptionID & "&POTypes=" & strPOTypes & "&Paraminfo=" & strParamString & "'; " & vbNewLine)
            sbScript.Append("   } " & vbNewLine)

            ' Load Item Images
            If intPOMode <> 2 AndAlso Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~26")) > 0 Then
                sbScript.Append(" setTimeout(" & Chr(34) & "LoadImages()" & Chr(34) & ", 100);" & vbNewLine)
            End If

            sbScript.Append("} " & vbNewLine)
            ' -----------------------------------------------------------------------------

            sbScript.Append("function RelationLegend() {" & vbNewLine)
            sbScript.Append("   var str ='';" & vbNewLine)
            If Val(strPOTypes) <> 900012 Then sbScript.Append(" str += 'Customer Name in RED - Customer is not managed by the MR.\t\n';" & vbNewLine)
            sbScript.Append("   str += 'Vendor Name in RED   - Vendor is not managed by the QR.\t\n';" & vbNewLine)
            sbScript.Append("   str += 'MR Name in RED       - MR is not part of the Team.\t\n';" & vbNewLine)
            sbScript.Append("   str += 'QR Name in RED       - MR is not part of the Team.\t\n';" & vbNewLine)
            sbScript.Append("   str += 'LR Name in RED       - MR is not part of the Team.\t\n';" & vbNewLine)
            sbScript.Append("   str += 'QPA Name in RED      - MR is not part of the Team.\t\n';" & vbNewLine)
            sbScript.Append("   str += 'QR Selection in RED  - Inspection has been done for the PO. The changes shall be affected in Pending Inspection Reports as well.\t\n';" & vbNewLine)
            sbScript.Append("   str += 'LR Selection in RED  - Shipping Invoice has been made for the PO. Cannot change LR.\t\n';" & vbNewLine)
            If Val(strPOTypes) <> 900012 Then sbScript.Append(" str += 'Department in RED    - Not defined in Customer\'s Profile.\t\n';" & vbNewLine)
            sbScript.Append("   str += 'Vendor\'s Contact Person in RED  - Not defined in Vendor\'s Profile.\t\n';" & vbNewLine)
            sbScript.Append("   alert(str);" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            ' ---- Save Values -----------------------------------------------------
            sbScript.Append("function BulkAction(iAction, sAction) {" & vbNewLine)
            sbScript.Append("   var oObj, iLen, str = '';" & vbNewLine)
            sbScript.Append("   if (iAction == 101) " & vbNewLine)
            sbScript.Append("       iLen = getInteger(GetValueByID('hdCheckBoxCountGenerateTnA'));" & vbNewLine)
            sbScript.Append("   else " & vbNewLine)
            sbScript.Append("       iLen = getInteger(GetValueByID('hdCheckBoxCount'));" & vbNewLine)

            sbScript.Append("   for( i = 0; i < iLen; i++) {" & vbNewLine)
            sbScript.Append("       if (iAction == 101) " & vbNewLine)
            sbScript.Append("           oObj = GetObjectByID('chkGenerateTnASelect_' + i);" & vbNewLine)
            sbScript.Append("       else " & vbNewLine)
            sbScript.Append("           oObj = GetObjectByID('chkSelect_' + i);" & vbNewLine)
            sbScript.Append("       if(oObj == null || !oObj.checked) continue;" & vbNewLine)
            sbScript.Append("       " & vbNewLine)
            sbScript.Append("       str += (IsBlank(str) ? '' : '~') + oObj.value;" & vbNewLine)
            sbScript.Append("   } // for " & vbNewLine)
            sbScript.Append("   " & vbNewLine)

            sbScript.Append("   if(IsBlank(str)) { " & vbNewLine)
            sbScript.Append("       alert('Please select at least ONE PO.'); return; }" & vbNewLine)

            sbScript.Append("   SetValueByID('hdBulkActionType', '', iAction);" & vbNewLine)
            sbScript.Append("   SetValueByID('hdBulkActionParameter', '', str);" & vbNewLine)

            sbScript.Append("   if(iAction == 101) {    // Generate TnA Bulk" & vbNewLine)
            sbScript.Append("       jsC1Window_Show(jRootPath + '/PO/POWizardPrompt.aspx?OptionID=" & strOptionID & "&EntryMode=55&StatusID='+iAction+'" & _
                                    "&ReturnField=hdBulkUpdateAddParam&PostActionButton=" & btnBulkUpdate.ClientID & "', 'Genarate T n A...', 1, false, false, 360, 300);" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   else if(iAction == 50) {   // Get Cancellation Reason" & vbNewLine)
            sbScript.Append("       jsC1Window_Show(jRootPath + '/Helps/CancellationReason.aspx?GenId=345&OptionID=" & strOptionID & "&CancelID=&CancelDs=" & _
                                    "&ReturnField=hdBulkUpdateAddParam&PostActionButton=" & btnBulkUpdate.ClientID & "', 'Specify Cancellation Reason...', 1, false, false, 360, 250);" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   else {                      // - Hold; Close; Approve; Rework; Update CBM..." & vbNewLine)
            sbScript.Append("       if(!confirm('Are you sure to ' + sAction + ' the selected Record?')) return;" & vbNewLine)
            sbScript.Append("       SetAttributeByID('" & btnBulkUpdate.ClientID & "', '', 'click', '');" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)

            sbScript.Append("   return;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- Set Order Type -----------------------------------------------------------------
            'sbScript.Append("function SetPOOrderType(iRow) {" & vbNewLine)
            'sbScript.Append(" if(AjaxObj == null) return;" & vbNewLine)
            'sbScript.Append(" var sVal, sPOID, sRtnVal, iStatus;" & vbNewLine)
            'sbScript.Append(" sPOID = GetValueByID('hdPORowID_' + iRow);" & vbNewLine)
            'sbScript.Append(" sVal = GetValueByID('ancPOOrderType_' + iRow,'html');" & vbNewLine)
            'sbScript.Append(" if(IsBlank(sPOID)||IsBlank(sVal)) return;" & vbNewLine)
            'sbScript.Append(" iStatus = (sVal != 'IN'? (sVal != 'RE'? 2 : 1) : 0);" & vbNewLine)      ' 0~Initial(IN)|1~Repeat(RE)|2~Promotional(PR)
            'sbScript.Append(" iStatus = (iStatus > 1 ? 0 : (iStatus + 1));" & vbNewLine)
            'sbScript.Append(" sRtnVal = AjaxObj.SetPOOrderType_SaveViaAJAX(sPOID, iStatus);" & vbNewLine)
            'sbScript.Append(" if(sRtnVal == null || sRtnVal.value == null || !IsBlank(sRtnVal.value)) { " & vbNewLine)
            'sbScript.Append("   alert(sRtnVal.value); " & vbNewLine)
            'sbScript.Append("   return;" & vbNewLine)
            'sbScript.Append("  } " & vbNewLine)
            'sbScript.Append(" sVal=(iStatus > 0 ? (iStatus > 1 ? 'PR' : 'RE') : 'IN');" & vbNewLine)
            'sbScript.Append(" sRtnVal=(iStatus > 0 ? (iStatus > 1 ? 'Promotional' : 'Repeat') : 'Initial');" & vbNewLine)
            'sbScript.Append(" SetValueByID('ancPOOrderType_' + iRow, 'html', sVal);" & vbNewLine)
            'sbScript.Append(" SetAttributeByID('ancPOOrderType_' + iRow, 'html', 'title', sRtnVal);" & vbNewLine)
            'sbScript.Append("}" & vbNewLine)
            ' -------------------------------------------------------------------------------------

            ' ----------------------------------------------------------------------
            sbScript.Append("function UploadAFileToSelectedPOs() {" & vbNewLine)
            sbScript.Append("   var oObj, iLen, str = '';" & vbNewLine)
            sbScript.Append("   iLen = getInteger(GetValueByID('hdCheckBoxCount'));" & vbNewLine)
            sbScript.Append("   for( i = 0; i < iLen; i++) {" & vbNewLine)
            sbScript.Append("       oObj = GetObjectByID('chkSelect_' + i);" & vbNewLine)
            sbScript.Append("       if(oObj == null || !oObj.checked) continue;" & vbNewLine)
            sbScript.Append("           str += (IsBlank(str) ? '' : '|') + GetValue('hdPORowID', i + 1);" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   if(IsBlank(str)) {" & vbNewLine)
            sbScript.Append("       alert('Select POs first for which the File is to be Uploaded.');" & vbNewLine)
            sbScript.Append("       return;" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   jsCallMasterForm( 'UPLOADFILE', str, '51', '" & Trim(strPOTypesDescr) & "', '1', '0', '" & Trim(strOptionID) & "');" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------  

            ' ---- Move TnA --------------------------------------------------------
            sbScript.Append("function MoveTnAOpenHelp(sSearchOn, sPOItemDtlRow) {" & vbNewLine)
            sbScript.Append("   sSearchOn = strTrans(sSearchOn,'!~!'," & Chr(34) & Chr(39) & Chr(34) & ");" & vbNewLine)
            sbScript.Append("   window.open('../helps/HelpForm.aspx?HelpNo=910&IdField=hdMoveTnA_SelectedValue&TextField=&TextAlso=&SearchOn='+sSearchOn+'" & _
                                "&AddONReturnValue='+sPOItemDtlRow+'&ButtonOnSelction=btnMoveTnA_OnHelpSelction','_blank','toolbars=no, scrollbars, status=yes, width=450, height=360');" & vbNewLine)
            sbScript.Append("}   " & vbNewLine)


            sbScript.Append("function MoveToTnA() {" & vbNewLine)
            sbScript.Append("   var sArr, sSelectedValue = GetValueByID('hdMoveTnA_SelectedValue');" & vbNewLine)
            sbScript.Append("   SetValueByID('hdMoveTnA_SelectedValue','','');" & vbNewLine)
            sbScript.Append("   if(IsBlank(sSelectedValue)) return;" & vbNewLine)
            sbScript.Append("   sArr = sSelectedValue.split('|');" & vbNewLine)
            sbScript.Append("   if(sArr.length < 2 || IsBlank(sArr[0]) || IsBlank(sArr[1])) return;" & vbNewLine)
            sbScript.Append("   SetValueByID('hdBulkActionType', '', 177);" & vbNewLine)
            sbScript.Append("   SetValueByID('hdBulkUpdateAddParam', '', sSelectedValue);" & vbNewLine)
            sbScript.Append("   SetAttributeByID('" & btnBulkUpdate.ClientID & "', '', 'click','');" & vbNewLine)
            sbScript.Append("} " & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ----------------------------------------------------------------------
            sbScript.Append("function ChangePOView() { " & vbNewLine)
            sbScript.Append("   SetAttributeByID('" & btnView.ClientID & "', '', 'click',''); " & vbNewLine)
            sbScript.Append("} " & vbNewLine)
            ' ----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

            If Not String.IsNullOrEmpty(sbPageScript) Then
                sbPageScript = "<script type='text/javascript' language='javascript'>" & vbNewLine & sbPageScript & vbNewLine & "</script>"
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@PAGEJSScript" & Convert.ToString(Me.ClientID), sbPageScript.ToString(), False)
            End If
        End Sub
#End Region
        Public Sub GetHeightWidth(ByVal lcFilename As String, ByVal lnWidth As Integer, ByVal lnHeight As Integer, ByRef lnNewWidth As Integer, ByRef lnNewHeight As Integer)
            Dim lnRatio, lnTemp As Decimal
            Dim loBMP As System.Drawing.Bitmap

            On Error GoTo errFlg
            loBMP = New System.Drawing.Bitmap(lcFilename)

            If loBMP.Width > loBMP.Height Then
                lnRatio = lnWidth / loBMP.Width
                lnNewWidth = lnWidth
                lnNewHeight = loBMP.Height * lnRatio
            Else
                lnRatio = lnHeight / loBMP.Height
                lnNewHeight = lnHeight
                lnNewWidth = loBMP.Width * lnRatio
            End If
            loBMP.Dispose()
            Exit Sub
errFlg:
        End Sub
    End Class

End Namespace
