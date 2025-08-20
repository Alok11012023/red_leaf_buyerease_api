Imports C1.Web.UI.Controls.C1Menu

Namespace BuyerEaseBH
    Partial Class POAdvanceNav
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public Dataset As New DataSet
        Public dtDtl, dtItem As DataTable
        Public arrMRP() As String
        Public sbPageScript, strOptionID, strStyleID, strPOTypes, strPOTypesDescr, strParamString, strUserID, strParamText, arrParamString() As String
        Public strCaptionTempPONo, strCaptionBuyerPO, strCaptionConfigPrefix, sValue, strLoggedInQPAID As String
        Public strRemoveStatus, strCboValue, strPOView As String
        Public intDtFormat, intMode, intLoadUserSelection, intPOMode, intOpenMode, intItemHotStatusRule, intActivityColumns As Integer
        Public intPageSize, intSelectedPage, intTotalPages As Integer
        Public blnAdd, blnEdit, blnApprove, blnHold, blnDelete, blnMoveTnA, blnBulkUpdateTnA, blnShowCommercialInfo, IsPOApprovalEnabled, blnCanPlanOnHoliday, _
            IsMRPEnabled, blnAdvanceMode, blnAdvanceReturn As Boolean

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
            Ajax.Utility.RegisterTypeForAjax(GetType(POAdvanceNav))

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

            'IsMRPEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~46")) > 0
            blnAdvanceMode = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~71")) > 0
            strPOTypesDescr = POFxn.GetPOTypeDescr(strPOTypes) _
                & IIf(intPOMode = 2, " - Responsibility Transfer", IIf(intPOMode = 1, " Tracking", ""))
            strPOView = "POView" & IIf(Val(strPOTypes) = 900012, "12", "")
            blnShowCommercialInfo = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011") _
                Or Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "044")

            'blnAdd = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001")
            blnEdit = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")
            blnAdvanceReturn = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")
            'blnApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020")
            'blnHold = blnApprove : If Not blnHold Then blnHold = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "018")
            'blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")
            'blnMoveTnA = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "055")
            'blnBulkUpdateTnA = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "056")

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

            ErrorCode2Msg()

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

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

            ' ========== Build Buld Update Menu ========================================================================
            ' --- Build Menu --------------------------------------------------------------
            If dtDtl.Rows.Count > 0 Then
                c1MenuItem = FrontObject.CreateC1MenuItem(100, "Bulk Update", "")
                mnuPOReports.Items.Add(c1MenuItem)
                If CommonFxn.User.ContactType < 1 Then

                    'FrontObject.CreateChildC1MenuItem(c1MenuItem, 201 + 0, "Update PO CBM & Weight", "javascript:BulkAction(99,'Update CBM & Weight From Item Master into')")
                    'If IsPOApprovalEnabled AndAlso blnApprove Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 201 + 1, "Approve Purchase Order", "javascript:BulkAction(70,'APPROVE & LOCK') ")
                    'If blnBulkUpdateTnA Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 201 + 7, "Generate TnA", "javascript:BulkAction(101,'Generate TnA')")
                    'If blnHold Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 201 + 2, "Hold Purchase Order", "javascript:BulkAction(20,'HOLD') ")
                    If blnAdvanceReturn Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 201 + 3, "Return PO Advance", "javascript:BulkAction(3,'RETURN PO ADVANCE') ")
                    'If blnApprove Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 201 + 4, "Close Purchase Order", "javascript:BulkAction(65,'CLOSE')")
                    'If blnDelete Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 201 + 5, "Delete Purchase Order", "javascript:BulkAction(93,'DELETE')")
                    'If (blnApprove Or blnHold) Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 201 + 6, "Rework", "javascript:BulkAction(90,'OPEN')")
                    'If (blnApprove Or blnHold) Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 201 + 10, "Upload a File...", "javascript:UploadAFileToSelectedPOs()")
                End If
                'If Trim(strLoggedInQPAID) <> "" Then
                '    sValue = "Change " & CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04") '' & " to " & CommonFxn.User.Name
                '    sValue = Replace(sValue, "'", "&#39;")
                '    FrontObject.CreateChildC1MenuItem(c1MenuItem, 301, sValue, "javascript:BulkAction(110, '" & sValue & "') ")
                'End If

                mnuPOReports.Items(mnuPOReports.Items.Count - 1).DisplayVisible = mnuPOReports.Items(mnuPOReports.Items.Count - 1).Items.Count > 0
            End If
            ' -----------------------------------------------------------------------------
            ' ==========================================================================================================
            mnuPOReports.DisplayVisible = intPOMode = 0 And mnuPOReports.Items.Count > 0
            mnuPOReports.ClickToOpen = CBool(CommonFxn.User.ScreenType)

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
                " ISNULL(gdCancelReason.MainDescr, POHdr.POCancelReasonDescr) as POCancelReasonDescr, POHdr.ColorID," & _
                " Case ISNULL(POHdr.advPayment_Status,0) When 1 Then 'Received' When 2 Then 'Adjusted' When 3 Then 'Returned' When 4 Then 'Adjusted' Else '' End  As advPayment_Status, " & _
                " POHdr.advPayment_Date, POHdr.advPayment_ID, " & _
                " ISNULL(POHdr.vAdditionalCharges,0) as vAdditionalCharges, ISNULL(POHdr.advPayment_No,'') As advPayment_No, " & _
                " ISNULL(POHdr.advPayment_Name,'') As advPayment_Name, ISNULL(GenPayMode.MainDescr,'') As PaymentMode, "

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
                " LEFT JOIN GenMst GenPayMode On GenPayMode.pGenRowID = POHdr.advPayment_ID And GenPayMode.GenID = '110' " & _
                " LEFT JOIN UserMaster um On um.pUserID = POHdr.recUser " & _
                " LEFT JOIN GenMst gdCancelReason On gdCancelReason.GenID = '345' And gdCancelReason.pGenRowID = POHdr.POCancelReasonID " & _
                " WHERE 1=1 And ISNULL(POHdr.advPayment_Status,0) > 0 "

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

            ' -- PO Advance Payment Mode -----------------------------
            If Val(Trim(arrParamString(34))) <> 0 Then
                strSql &= " And POHdr.advPayment_ID = '" & Trim(arrParamString(34)) & "' "
            End If
            ' -- End - PO Advance Payment Mode -----------------------

            ' -- PO Advance Status -----------------------------------
            If Val(Trim(arrParamString(35))) <> 0 Then
                strSql &= " And ISNULL(POHdr.advPayment_Status,0) " & IIf(Val(Trim(arrParamString(35))) = 4, " > 0 ", "= " & Val(Trim(arrParamString(35)))) & " "
            End If
            ' --------------------------------------------------------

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

            FillGridList()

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

        Private Sub FillGridList()
            Dim strSql, strValue, strValue1, strValue2, strTnAMsg, strAnchorPOEntry, strAnchorPOItem, strPORowID, strSetRowID, strErrorInRelation, strToolTip, strMRPMsg, strAnchorMRP As String
            Dim strPORef, strItemRef, strItemBody As String
            Dim j, intLoop, intRow, intPOTypeID, intExporterMode, intAct, intPOGenerateTnA, iVal, _
                intRework, intRework20, intInspReportCount, intShippingCount, intAllCommentCount, intUnreadCommentCount, iCheckbox As Integer
            Dim blnPORepeat, blnItemWiseSqn As Boolean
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
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftSilver BorderBottomWhite BorderTopSilver' colspan='" & IIf(intPOMode = 2, IIf(blnPO, 8, 10), 10 + IIf(blnShowSeason, 1, 0)) & "'>PO Details</td>")
            If intPOMode = 2 Then
                Response.Write("<td nowrap align='right' valign='middle' class='silver Bold XXSmall BorderBottomWhite BorderTopSilver'>")
                Response.Write("<img style='cursor: pointer'  alt='Help for Error in Relations' onclick='javascript:RelationLegend()' src='../sysImages/question.gif' name='imgHelpIcon' id='imgHelpIcon' />")
                Response.Write("&nbsp;</td>")
            End If
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderRightWhite BorderBottomWhite BorderTopSilver' colspan='" & IIf(intPOMode = 2, 6, 2) & "'>Team Details</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderBottomWhite BorderTopSilver' colspan='6'>PO Advances</td>")
            '-------------------------------------------------------------------------------------------

            If intPOMode = 0 Or intPOMode = 2 Then                                       ' PO Nav & Transfer
                'Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderBottomWhite BorderTopSilver' colspan='" & IIf(intPOMode = 2, 4, 7 + IIf(blnMoveTnA, 1, 0)) + IIf(IsMRPEnabled, 0, 0) & "'>Deliveries</td>")
                '----------------------------------------------------------------------------------------------
                If intPOMode = 0 And (blnAdvanceReturn) Then
                    Response.Write("<td rowspan=2 valign=middle align=center class='silver Bold XXSmall BorderRightSilver BorderTopSilver'>Select")
                    Response.Write("<br /><input type='checkbox' name='chkSelectAll' id='chkSelectAll' value='1' onclick=SetArrayNValueByID('chkSelect','chk',this.checked,'hdCheckBoxCount',true) />")
                    '' Response.Write("<br /><input type='checkbox' name='chkAll' id='chkAll' value='1' onclick='checkAll(document.Form1.chkRemAdd, this.checked)'>")
                    Response.Write("</TD>")
                End If
            Else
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

            Else
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>" & IIf(blnPO, "Company", "Customer") & "</td>")
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>" & IIf(intExporterMode = 2, "Company", "Vendor") & "</td>")
                If blnShowSeason Then Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall'>Season</td>")
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderRightWhite'>Order<br/>Type</td>")
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>" & Replace(Replace(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01"), " ", "<br />"), "'", "&#39;") & "</td>")
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>" & Replace(Replace(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03"), " ", "<br />"), "'", "&#39;") & "</td>")
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Advance Amt.</td>")
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Advance Date</td>")
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Advance Status</td>")
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Payment Mode</td>")
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Ref. No.</td>")
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Ref. Name</td>")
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

                strPORef = IIf(Trim(dtDtl.Rows(j).Item("BuyerPONo")) <> "", Trim(dtDtl.Rows(j).Item("BuyerPONo")), IIf(Trim(dtDtl.Rows(j).Item("IIPONo")) <> "", Trim(dtDtl.Rows(j).Item("IIPONo")), FrontObject.removeZeros(Trim(dtDtl.Rows(j).Item("pRowID")), 3)))

                strSetRowID = "" : strItemRef = "" : strItemBody = ""

                blnPORepeat = dtDtl.Rows(j).Item("pRowID") = Trim(strPORowID)

                strAnchorPOEntry = "javascript:CallForm(" & Chr(34) & "BPO" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & ", " & Chr(34) & IIf(intPOTypeID > 50, "302015000", "301015000") & Chr(34) & ")"

                Response.Write("<tr>")

                If Not blnPORepeat Then
                    ' Icon
                    Response.Write("<td nowrap  align='center' valign='top' class='BorderLeftSilver BorderTopSilver XXSmall'>")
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
                    Response.Write("<td nowrap  align='center' valign='top' class='BorderTopSilver XXSmall'>")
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
                    Response.Write("<td nowrap  align='center' valign='top' class='BorderTopSilver XXSmall'>")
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
                    Response.Write("<td nowrap  align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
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
                        Response.Write("<td nowrap  align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")

                        Response.Write("</td>")
                    End If
                    '--------------------------------------------------------------

                    ' BuyerPONo
                    Response.Write("<td style='word-wrap: break-word' width='250' " & strToolTip & " align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                    Response.Write("<a class='questions'  href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("BuyerPoNo")) & "</a>")
                    Response.Write("&nbsp;</td>")

                    ' IIPO No
                    Response.Write("<td " & strToolTip & " align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                    Response.Write("<a class='questions'  href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("IIPONo")) & "</a>")
                    Response.Write("<input type='hidden' name='hdPORowID' id='hdPORowID' value='" & Trim(dtDtl.Rows(j).Item("pRowID")) & "' />")
                    Response.Write("<input type='hidden' name='hdPOTeamMode' id='hdPOTeamMode' value='" & IIf(True Or Val(dtDtl.Rows(j).Item("Status")) <= 20, Trim(dtDtl.Rows(j).Item("IsCoordinator")), "") & "' />")
                    Response.Write("<input type='hidden' name='hdPOTypeID' id='hdPOTypeID' value='" & intPOTypeID & "' />")
                    Response.Write("&nbsp;</td>")

                    ' Team 
                    If intPOMode = 2 Then               ' PO Transfer

                    Else

                        ' Customer
                        Response.Write("<td " & strToolTip & " align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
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
                        Response.Write("<td " & strToolTip & " align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                        Response.Write("<a class='questions'  href='" & strAnchorPOEntry & "'>" & IIf(blnShowVendor, Trim(dtDtl.Rows(j).Item("Vendor")), Trim(dtDtl.Rows(j).Item("CompanyName"))) & "</a>")
                        Response.Write("&nbsp;</td>")

                        ' Season
                        If blnShowSeason Then
                            Response.Write("<td " & strToolTip & " align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                            Response.Write("<a class='questions'  href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("SeasonDescr")) & "</a>")
                            Response.Write("&nbsp;</td>")
                        End If

                        ' Order Type 
                        Response.Write("<td " & strToolTip & " align='center' valign='top' class='BorderRight BorderTopSilver questext2 XXSmall'>")
                        Response.Write("<input type='hidden' name='hdPORowID_" & j & "' id='hdPORowID_" & j & "' value='" & Trim(dtDtl.Rows(j).Item("pRowID")) & "' />")
                        iVal = Val(dtDtl.Rows(j).Item("OrderType"))  ' 0~Initial(IN)|1~Repeat(RE)|2~Promotional(PR)
                        strValue = IIf(iVal > 0, IIf(iVal > 1, "PR", "RE"), "IN")
                        'strValue2 = IIf(iVal > 0, IIf(iVal > 1, "Promotional", "Repeat"), "Initial")
                        'Response.Write("<a id='ancPOOrderType_" & j & "' name='ancPOOrderType_" & j & "' class='AncHomePage' title='" & strValue2 & "' href='javascript:SetPOOrderType(" & j & ");'>" & strValue & "</a>")
                        Response.Write(strValue & "</td>")

                        ' Team MR
                        Response.Write("<td " & strToolTip & " align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                        Response.Write("<a class='questions'  href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("MR")) & "</a>")
                        Response.Write("&nbsp;</td>")

                        ' Team QR
                        Response.Write("<td " & strToolTip & " align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                        Response.Write("<a class='questions' href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("QR")) & "</a>")
                        Response.Write("&nbsp;</td>")

                        ' Advance Amt
                        Response.Write("<td " & strToolTip & " align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                        Response.Write("<a class='questions' href='" & strAnchorPOEntry & "'>" & IIf(Val(dtDtl.Rows(j).Item("vAdditionalCharges")) > 0, Val(dtDtl.Rows(j).Item("vAdditionalCharges")), "") & "</a>")
                        Response.Write("&nbsp;</td>")

                        ' Advance Date
                        Response.Write("<td nowrap " & strToolTip & " align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                        Response.Write("<a class='questions' href='" & strAnchorPOEntry & "'>" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("advPayment_Date")) & "</a>")
                        Response.Write("&nbsp;</td>")

                        ' Advance Status
                        Response.Write("<td " & strToolTip & " align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                        Response.Write("<a class='questions' href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("advPayment_Status")) & "</a>")
                        Response.Write("&nbsp;</td>")

                        ' Payment Mode
                        Response.Write("<td " & strToolTip & " align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                        Response.Write("<a class='questions' href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("PaymentMode")) & "</a>")
                        Response.Write("&nbsp;</td>")

                        ' Ref No
                        Response.Write("<td nowrap " & strToolTip & " align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                        Response.Write("<a class='questions' href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("advPayment_No")) & "</a>")
                        Response.Write("&nbsp;</td>")

                        ' Ref Name
                        Response.Write("<td " & strToolTip & " align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                        Response.Write("<a class='questions' href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("advPayment_Name")) & "</a>")
                        Response.Write("&nbsp;</td>")
                    End If
                End If

                ' Select CheckBox
                If (blnAdvanceReturn) Then
                    Response.Write("<td align='center' valign='top' class='BorderRightSilver" & IIf(blnPORepeat, "", " BorderTopSilver") & " XXSmall'>")

                    If Not blnPORepeat And dtDtl.Rows(j).Item("TeamMode") > 0 Then
                        strValue = Trim(dtDtl.Rows(j).Item("pRowID")) & "|" & Trim(strPORef)
                        Response.Write("<input type='checkbox' id='chkSelect_" & iCheckbox & "' name='chkSelect_" & iCheckbox & "' value='" & Replace(Replace(strValue, ",", "~"), "'", "&#039;") & "' />")
                        iCheckbox += 1
                    End If
                    Response.Write("&nbsp;</td>")
                End If

                Response.Write("</tr>")
                intRow += 1

                strPORowID = Trim(dtDtl.Rows(j).Item("pRowID"))
                If InStr("__20__50__65__70__", "_" & Val(dtDtl.Rows(j).Item("Status")).ToString("00") & "_") > 0 Then intRework += 1
                If InStr("__20__", "_" & Val(dtDtl.Rows(j).Item("Status")).ToString("00") & "_") > 0 Then intRework20 += 1

            Next

            intLoop = IIf(blnShowSeason, 1, 0) + IIf(blnShowTheme, 1, 0) + IIf(blnShowItemBriefDescr, 1, 0)
            Response.Write("<tr><td class='FourPX BorderTopSilver' colspan='" & 18 + IIf(intPOMode = 2, 0, 0) + IIf(intPOMode = 0, 1 + intLoop + IIf(blnMoveTnA, 1, 0), IIf(intPOMode = 2, 0 + IIf(blnPO, 0, 2), 5 + intLoop)) & "'>")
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

        End Sub
#End Region

#Region " Bulk Update "
        Protected Sub btnBulkUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnBulkUpdate.ServerClick
            Dim strTemp, arrCheck(), arrRow(), strAddOnParam As String
            Dim i, iStatus As Integer

            iStatus = Val(Request("hdBulkActionType"))
            If iStatus < 1 Then Exit Sub

            strAddOnParam = Trim(Request("hdBulkUpdateAddParam"))

            strTemp = Trim(Request("hdBulkActionParameter"))

            If Trim(strTemp) = "" Then Exit Sub

            arrCheck = Split(strTemp, "~")

            For i = 0 To arrCheck.Length - 1
                arrRow = Split(arrCheck(i), "|")
                If Trim(arrRow(0)) = "" Or arrRow.Length < 2 Then Continue For

                If arrRow.Length < 4 Then ReDim Preserve arrRow(3)
                If iStatus = 3 Then
                    strTemp = SavePOAdvanceStatus(arrRow(0), 3)
                Else
                End If
                strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") _
                    & IIf(Trim(strTemp) <> "", 0, 1) _
                    & "`" & IIf(Trim(arrRow(1)) <> "", Trim(arrRow(1)), FrontObject.removeZeros(arrRow(0), 3)) _
                    & "`" & strTemp
            Next
            dtDtl = FillData()
        End Sub
#End Region

        Public Function SavePOAdvanceStatus(ByVal POID As String, ByVal Status As Integer) As String
            Dim i As Integer = -1
            Dim strQry = "Update POHdr Set advPayment_Status = 3 Where pRowID = '" & POID & "' And ISNULL(advPayment_Status,0) = 1"
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                Return "Unable to return PO Advance. Possible reason - PO Advance already adjusted."
            End If
            Return ""
        End Function

        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub

#Region " Client Side Script"
        Private Sub BuildClientSideScript()
            Dim sbScript As New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.POAdvanceNav,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            ' ----------------------------------------------------------------------

            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('POADVANCENAV', POAdvanceNav, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)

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
            sbScript.Append("       objFrame.height = screen.availHeight - 330; " & vbNewLine)
            sbScript.Append("       objFrame.src = jRootPath + '/PO/PO/PO.aspx?OptionID=" & strOptionID & "&POTypes=" & strPOTypes & "&Paraminfo=" & strParamString & "'; " & vbNewLine)
            sbScript.Append("   } " & vbNewLine)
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
            
            sbScript.Append("       if(!confirm('Are you sure to ' + sAction + ' the selected Record?')) return;" & vbNewLine)
            sbScript.Append("       SetAttributeByID('" & btnBulkUpdate.ClientID & "', '', 'click', '');" & vbNewLine)

            sbScript.Append("   return;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

            If Not String.IsNullOrEmpty(sbPageScript) Then
                sbPageScript = "<script type='text/javascript' language='javascript'>" & vbNewLine & sbPageScript & vbNewLine & "</script>"
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@PAGEJSScript" & Convert.ToString(Me.ClientID), sbPageScript.ToString(), False)
            End If
        End Sub
#End Region

    End Class

End Namespace
