Namespace BuyerEaseBH

    Partial Class CatalogNav
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon

        Public Dataset As New DataSet
        Public dtDtl, dtItem As DataTable

        Public strOptionID, strRefID, strStyleID, strParamString, strParamText, arrParamString(), strRemoveStatus As String
        Public intDtFormat, intOpenMode, intSRMode, intActivityColumns, intTechColumns, intMode As Integer
        Public intPageSize, intSelectedPage, intTotalPages As Integer
        Public blnDelete, blnApprove As Boolean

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

#Region " Form Load "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(CatalogNav))

            'Put user code to initialize the page here
            Dim intLoop As Integer

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)


            strOptionID = Trim(Request("OptionID"))
            strRefID = Trim(Request("RefID"))               ' Get SKU + Customer + Vendor from RefID - Show History for SR Combo (SKU + Customer + Vendor)
            strParamString = Trim(Request("ParamInfo"))     ' Advance Search
            intOpenMode = Val(Request("OpenMode"))
            intSRMode = Val(Request("SRMode"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")

            ' -- Advance Search String -------------------------------------
            strStyleID = Trim(Request("hdStyleID"))
            If Trim(Replace(Request("hdParam"), "$", "'")) <> "" Then strParamString = Trim(Replace(Request("hdParam"), "$", "'"))
            If Trim(Trim(Request("hdParamText"))) <> "" Then strParamText = Trim(Request("hdParamText"))
            arrParamString = strParamString.Split("|")
            If arrParamString.Length < 100 Then ReDim Preserve arrParamString(101)
            ' --------------------------------------------------------------
            For intLoop = 81 To 99
                If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                    arrParamString(intLoop) = "'" & arrParamString(intLoop) & "'"
                End If
            Next
            intSelectedPage = Val(Request("hdSelectedPage"))
            ' --------------------------------------------------------------

            blnApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020")
            blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")

            If Not Page.IsPostBack Then
                btnSearchGo_ServerClick(sender, e)
            End If

            dtDtl = FillData()

            btnRemove.Attributes.Add("onclick", "return CheckOfferSelection('Are you sure to DELETE the selected Offer No.?')")
            Me.Title = "Manage Catalog"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            btnPageBack.Visible = intSelectedPage > 0
            btnPageNext.Visible = intSelectedPage < intTotalPages - 1
            If intTotalPages > 0 Then
                PageNo.Text = (intSelectedPage + 1) & " Of " & intTotalPages
            Else
                PageNo.Text = ""
            End If
            btnRemove.Visible = blnDelete And intSRMode = 0 And CommonFxn.User.UserPreferences.Item("SRView") = 0
            If IsNothing(dtDtl) Then If dtDtl.Rows.Count < 1 Then btnRemove.Visible = False

            txtSearch.Visible = CommonFxn.User.UserPreferences.Item("SRView") = 0
            If CommonFxn.User.UserPreferences.Item("SRView") = 1 Then
                btnSearchGo.Style.Add("visibility", "hidden")
            Else
                btnSearchGo.Style.Add("visibility", "")
            End If
            BuildClientSideScript()
        End Sub
        Private Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick
            intSelectedPage = 0
        End Sub
        Private Sub btnPageNext_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnPageNext.ServerClick
            If intSelectedPage < intTotalPages - 1 Then intSelectedPage += 1
        End Sub
        Private Sub btnPageBack_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnPageBack.ServerClick
            If intSelectedPage > 0 Then intSelectedPage -= 1
        End Sub
#End Region

#Region " Load Data "
        Private Function FillData(Optional ByVal strList As String = "") As DataTable
            Dim strSql, strValue As String
            strSql = " Select CtlHdr.PRowID, CtlHdr.CatName, CtlHdr.CatStartDt, CtlHdr.CatEndDt, " & _
                     " ISNULL(CtlHdr.VendorID,'') as VendorID, ISNULL(CtlHdr.Status,'') as Status, " & _
                     " ISNULL(ah.Name,'') as VendorName, ISNULL(CtlHdr.CatRemarks,'') as CatRemarks, " & _
                     " DateAdd(ss," & CommonFxn.User.TimeDiff & ", CtlHdr.recAddDt) recAddDt, " & _
                     " DateAdd(ss," & CommonFxn.User.TimeDiff & ", CtlHdr.recDt) recDt, " & _
                     " ISNULL(um.UserName,'') As recUserName, ISNULL(Addum.UserName,'') As recAddUserName " & _
                     " From CatalogHdr CtlHdr " & _
                     " Inner Join UserMaster um On um.pUserID = CtlHdr.recUser " & _
                     " Inner Join UserMaster Addum On Addum.pUserID = CtlHdr.recAddUser " & _
                     " Inner join AssoHeader ah On ah.pRowID = CtlHdr.VendorID " & _
                     " Where 1 = 1 "
            'strSql = " Select Offer.pRowID, Offer.OfferNo, Offer.OfferDt, Offer.IssueDate, Offer.TempofNo, Offer.Status, " & _
            '        " ISNULL(Offer.CompanyID,'') As CompanyID, Offer.MRTeam, Offer.TeamID, " & _
            '        " Offer.VendorID, ISNULL(Offer.MerchID,'') as MerchID, " & _
            '        " Offer.CustomerID, ISNULL(Offer.DeptID,'') As DeptID, ISNULL(Offer.BuyerID,'') as BuyerID, " & _
            '        " ISNULL(Offer.POLevelID,'') as POLevelID, " & _
            '        " ISNULL(Offer.CurrencyID,'') as CurrencyID, " & _
            '        " ISNULL(Offer.PaymentID, '') as PaymentID, ISNULL(umMR.UserName,'') as MR, ISNULL(Team.TeamDescr,'') as Team, " & _
            '        " ISNULL(Cust.DisplayName,'') as Customer, ISNULL(Dept.MainDescr,'') as Department, " & _
            '        " ISNULL(Ven.DisplayName,'') as Vendor, " & _
            '        " ISNULL(Offer.SeasonID,'') as SeasonID, ISNULL(ShipmentTerms,'') as ShipmentTerms, " & _
            '        " Offer.OfferRemarks, " & _
            '        " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Offer.recAddDt) recAddDt, " & _
            '        " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Offer.recDt) recDt, " & _
            '        " ISNULL(um.UserName,'') As recUserName, ISNULL(Addum.UserName,'') As recAddUserName, " & _
            '        " ISNULL(COUM.UserName,'') As TeamCoOrdinator, "

            ''If CommonFxn.User.ContactType = 1 Then          ' Customer
            ''    strSql &= " (Case ISNULL(Offer.CustomerID,'') When '" & CommonFxn.User.ContactID & "' Then '05' Else '-1' End) As TeamMode, "
            ''ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
            ''    strSql &= " (Case ISNULL(Offer.VendorID,'') When '" & CommonFxn.User.ContactID & "' Then '05' Else '-1' End) As TeamMode, "
            ''Else
            ''    strSql &= " ISNULL((Select Min(Case UserTeams.UserType When '05' Then '00' Else UserTeams.UserType End) From UserTeams " & _
            ''        "           Where (UserTeams.UserType = '05' " & _
            ''        "               Or UserTeams.UserType+'|'+UserTeams.SubTeamID in ('00|'+Offer.TeamID, '01|'+Offer.MRTeam, '03|'+ISNULL(Offer.QRID, ''), '04|'+ISNULL(Offer.QPAID,''), '02|'+ISNULL(Offer.LRID, '')) ) " & _
            ''        "           And UserTeams.UserID = '" & CommonFxn.User.ID & "'),'-1') As TeamMode, "
            ''End If

            'strSql &= " (Select Count(*) from Enclosures e2 Where e2.ContextType = '51' And e2.ContextID = Offer.pRowID And e2.IsMandatory = 0) As EnclCount " & _
            '    " From VendorOffer Offer " & _
            '    " Left Join AssoHeader Cust On Cust.pRowID = Offer.CustomerID " & _
            '    " Left Join AssoHeader Ven On Ven.pRowID = Offer.VendorID " & _
            '    " Left Join TeamHdr Team On Team.pRowID = Offer.TeamID " & _
            '    " Left Join UserMaster COUM On COUM.pUserID= Team.CoUserID " & _
            '    " Left Join SubTeamHeader umMR on umMR.pRowID = Offer.MRTeam " & _
            '    " Left Join AssoDepartment BuyDept On BuyDept.AssoMainID = Cust.AssociateTypeID And BuyDept.AssoID = Cust.pRowID And BuyDept.pRowID = Offer.DeptID " & _
            '    " Left Join GenMst Dept On Dept.pGenRowID = BuyDept.DeptID " & _
            '    " Left Join UserMaster um On um.pUserID = Offer.recUser " & _
            '    " Left Join UserMaster Addum On Addum.pUserID = Offer.recAddUser " & _
            '    " Where 1=1 "

            If CommonFxn.User.ContactType = 1 Then          ' Customer
                strSql &= " And Offer.CustomerID = '" & CommonFxn.User.ContactID & "' "
                If Trim(CommonFxn.User.AssoContactID) <> "" Then strSql &= " And Offer.CustBuyerID = '" & Trim(CommonFxn.User.AssoContactID) & "' "
            ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
                strSql &= " And Offer.VendorID = '" & CommonFxn.User.ContactID & "' "
                If Trim(CommonFxn.User.AssoContactID) <> "" Then strSql &= " And Offer.VenMerchID = '" & Trim(CommonFxn.User.AssoContactID) & "' "
            Else
                'strSql &= "   And Convert(int,ISNULL((Select Min(Case UserTeams.UserType When '05' Then '00' Else UserTeams.UserType End) From UserTeams " & _
                '    "           Where (UserTeams.UserType = '05' " & _
                '    "                       Or UserTeams.SubTeamID in (Select a.TeamID From SampleRqstHdr a Where a.pRowID = Offer.pRowID " & _
                '    "                                   UNION Select a.MRTeam From SampleRqstHdr a Where a.pRowID = POHdr.pRowID " & _
                '    "                                   UNION Select ISNULL(a.QRID, '') From SampleRqstHdr a Where a.pRowID = Offer.pRowID " & _
                '    "                                   UNION Select ISNULL(a.QPAID,'') From SampleRqstHdr a Where a.pRowID = Offer.pRowID " & _
                '    "                                   UNION Select ISNULL(a.LRID, '') From SampleRqstHdr a Where a.pRowID = Offer.pRowID ) ) " & _
                '    "           And UserTeams.UserID = '" & CommonFxn.User.ID & "'),'-1')) >= 0 "
            End If


            If Trim(strList) <> "" Then strSql &= " And Offer.pRowID  in (" & strList & ")"

            '"               Or UserTeams.S From SampleRqsID, '')  From SampleRqstHdr) ) " 

            ' -- Handle Navigation Mode ------------------------------

            ' --------------------------------------------------------
            'Select CtlHdr.PRowID, CtlHdr.CatName, CtlHdr.CatStartDt, CtlHdr.CatEndDt, " & _
            '                     "ISNULL(CtlHdr.VendorID,'') as VendorID, ISNULL(CtlHdr.Status,'') as Status, " & _
            '                     " ISNULL(ah.Name,'') as VendorName, " & _
            '                     " ISNULL(CtlHdr.CatRemarks,'') as CatRemarks, " & _
            '                     " DateAdd(ss," & CommonFxn.User.TimeDiff & ", CtlHdr.recAddDt) recAddDt, " & _
            '                     " DateAdd(ss," & CommonFxn.User.TimeDiff & ", CtlHdr.recDt) recDt, " & _
            '                     " ISNULL(um.UserName,'') As recUserName, ISNULL(Addum.UserName,'') As recAddUserName " & _
            '                     " From CatalogHdr CtlHdr " & _
            '                     " Left Join UserMaster um On um.pUserID = 
            '' -- Quick Search ----------------------------------------
            If Trim(txtSearch.Value) <> "" Or Trim(arrParamString(45)) <> "" Then
                strValue = IIf(Trim(arrParamString(45)) = "", Trim(txtSearch.Value), Trim(arrParamString(45)))
                strSql &= " And ( CtlHdr.CatName Like '%" & Replace(strValue, "'", "''") & "%' " & _
                    " Or ah.Name like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or CtlHdr.PRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or CtlHdr.VendorID Like '%" & Replace(Trim(strValue), "'", "''") & "%') "
            End If
            ' --------------------------------------------------------

            ' == Advance Search ============================================================================
            ' -- Period ----------------------------------------------
            'Select Case Val(arrParamString(24))
            '    Case 1, 2, 3, 4, 5, 98, 99           ' 1 - Request Date; 2 - Original Request Date; 3 - Required By Date; 4 - Vendor's Target Date; 5 - T & A End Date; 98 - Date of Modified; 99 - Date of Creation
            '        strValue = IIf(Val(arrParamString(24)) = 99, "recAddDt", IIf(Val(arrParamString(24)) = 98, "recDt", IIf(Val(arrParamString(24)) = 5, "TnAEndDt", IIf(Val(arrParamString(24)) = 4, "VendorTargetDt", IIf(Val(arrParamString(24)) = 3, "ReqdDt", IIf(Val(arrParamString(24)) = 2, "RecvdDt", "RqstDt"))))))
            '        strSql &= " And Offer." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
            '            " And DateAdd(d, -1, Offer." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

            '    Case 81, 82           ' 81 - Approved; 82 - Archieved
            '        strValue = IIf(Val(arrParamString(24)) = 82, "'50', '65'", "'20'")
            '        strSql &= " And Offer.Status in (" & strValue & ") " & _
            '            "       And Offer.recStatusDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
            '            "       And DateAdd(d, -1, Offer.recStatusDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & ""

            '    Case 30, 50                         ' Activity Target/Actual: 30/50 - Any Activity
            '        strValue = IIf(Val(arrParamString(24)) < 50, "EstimatedDt", "ActualDt")

            '        strSql &= " And Offer.pRowID in (Select SmplTnA.SRID From SmplTnA " & _
            '            "   Where SmplTnA.SRID = Offer.pRowID " & _
            '            "       And SmplTnA." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
            '            "       And DateAdd(d, -1, SmplTnA." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " " & _
            '            "   ) "

            '    Case Else       ' ALL
            '        ' DO Nothing
            'End Select
            ' -- End - Period ----------------------------------------

            ' -- Selection Criteria ----------------------------------
            ' -- End - Period ----------------------------------------

            ' -- Selection Criteria ----------------------------------
            '' Customer; Buyer; Department; Customer Country
            'If Trim(arrParamString(81)) <> "" Then strSql &= " And Offer.CustomerID  " & IIf(InStr(Trim(LCase(arrParamString(81))), "null") > 0, " is null ", "in(" & Trim(arrParamString(81)) & ")")
            'If Trim(arrParamString(83)) <> "" Then strSql &= " And Offer.CustBuyerID " & IIf(InStr(Trim(LCase(arrParamString(83))), "null") > 0, " is null ", "in(" & Trim(arrParamString(83)) & ")")
            'If Trim(arrParamString(84)) <> "" Then strSql &= " And Offer.CustDeptID " & IIf(InStr(Trim(LCase(arrParamString(84))), "null") > 0, " is null ", "in(" & Trim(arrParamString(84)) & ")")
            'If Trim(arrParamString(85)) <> "" Then strSql &= " And Offer.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            '    " Where aAddr.AssoID = Offer.CustomerID And aAddr.AddrType = '01' " & _
            '    "   And aAddr.CountryID " & IIf(InStr(Trim(LCase(arrParamString(85))), "null") > 0, " is null ", "in(" & Trim(arrParamString(85)) & ") ") & " ) "

            '' Vendor; Vendor Contact; Vendor Country
            'If Trim(arrParamString(82)) <> "" Then strSql &= " And Offer.VendorID " & IIf(InStr(Trim(LCase(arrParamString(82))), "null") > 0, " is null ", "in(" & Trim(arrParamString(82)) & ")")
            'If Trim(arrParamString(86)) <> "" Then strSql &= " And Offer.VenMerchID " & IIf(InStr(Trim(LCase(arrParamString(86))), "null") > 0, " is null ", "in(" & Trim(arrParamString(86)) & ")")
            'If Trim(arrParamString(87)) <> "" Then strSql &= " And Offer.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            '    " Where aAddr.AssoID = Offer.VendorID And aAddr.AddrType = '01' " & _
            '    "   And aAddr.CountryID " & IIf(InStr(Trim(LCase(arrParamString(87))), "null") > 0, " is null ", "in(" & Trim(arrParamString(87)) & ") ") & " ) "

            '' Product Category
            'If Trim(arrParamString(88)) <> "" Then strSql &= " And Offer.ItemID in (Select itm.pRowID From ItemMst itm " & _
            '    " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
            '    " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
            '    " Where itm.pRowID = Offer.ItemID " & _
            '    "   And gdSC.chrVal1 " & IIf(InStr(Trim(LCase(arrParamString(88))), "null") > 0, " is null ", "in(" & Trim(arrParamString(88)) & ") ") & " ) "

            '' Product
            'If Trim(arrParamString(89)) <> "" Then strSql &= " And Offer.ItemID in (Select itm.pRowID From ItemMst itm " & _
            '    " Where itm.pRowID = Offer.ItemID " & _
            '    "       And itm.ProdID " & IIf(InStr(Trim(LCase(arrParamString(89))), "null") > 0, " is null ", "in(" & Trim(arrParamString(89)) & ") ") & " ) "

            '' Team; MR; QR; LR; QPA
            'If Trim(arrParamString(90)) <> "" Then strSql &= " And Offer.TeamID  " & IIf(InStr(Trim(LCase(arrParamString(90))), "null") > 0, " is null ", "in(" & Trim(arrParamString(90)) & ")")
            'If Trim(arrParamString(91)) <> "" Then strSql &= " And Offer.MRTeam " & IIf(InStr(Trim(LCase(arrParamString(91))), "null") > 0, " is null ", "in(" & Trim(arrParamString(91)) & ")")
            'If Trim(arrParamString(92)) <> "" Then strSql &= " And Offer.QRID " & IIf(InStr(Trim(LCase(arrParamString(92))), "null") > 0, " is null ", "in(" & Trim(arrParamString(92)) & ")")
            'If Trim(arrParamString(93)) <> "" Then strSql &= " And Offer.LRID " & IIf(InStr(Trim(LCase(arrParamString(93))), "null") > 0, " is null ", "in(" & Trim(arrParamString(93)) & ")")
            'If Trim(arrParamString(94)) <> "" Then strSql &= " And Offer.QPAID " & IIf(InStr(Trim(LCase(arrParamString(94))), "null") > 0, " is null ", "in(" & Trim(arrParamString(94)) & ")")

            '' Season; Currency; Price Term
            'If Trim(arrParamString(95)) <> "" Then strSql &= " And Offer.SeasonID  " & IIf(InStr(Trim(LCase(arrParamString(95))), "null") > 0, " is null ", "in(" & Trim(arrParamString(95)) & ")")
            'If Trim(arrParamString(96)) <> "" Then strSql &= " And Offer.CurrencyID " & IIf(InStr(Trim(LCase(arrParamString(96))), "null") > 0, " is null ", "in(" & Trim(arrParamString(96)) & ")")
            'If Trim(arrParamString(97)) <> "" Then strSql &= " And Offer.PriceTermID " & IIf(InStr(Trim(LCase(arrParamString(97))), "null") > 0, " is null ", "in(" & Trim(arrParamString(97)) & ")")
            '' -- End - Selection Criteria ----------------------------
            '' == End - Advance Search ======================================================================

            'strSql = "select tbl.* from (" & strSql & ") tbl /* Where tbl.TeamMode >= 0 */ " & _
            '    " Order By tbl.pRowID Desc "
            '' --------------------------------------------------------

            Dataset = CommonFxn.GetData(strSql)

            FillData = Dataset.Tables(0)
            intMode = IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011") Or CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020"), 2, 0)

            ' --- To Compute Total Number of Pages -------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(Dataset.Tables(0).Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' --------------------------------------------------------

        End Function
        'Private Function GetActivities(Optional ByVal strPOItemDtlRowID As String = "") As DataTable
        '    Dim strSql As String
        '    If intActivityColumns > 0 Then
        '        strSql = "Select GenMst.pGenRowID As ActivityID, GenMst.MainDescr As ActivityDescr, " & _
        '           " Min(SmplTnA.EstimatedDt) As EstimatedDt, Max(SmplTnA.ActualDt) As ActualDt " & _
        '           " From GenMst " & _
        '           " Inner Join PoTrackingConfig Conf on Conf.RepID = '047' And Conf.ColumnNo = GenMst.pGenRowID " & _
        '           "           And Conf.UserID = '" & CommonFxn.User.ID & "' " & _
        '           " Left Join SmplTnA on SmplTnA.ActivityID = GenMst.pGenRowID " & _
        '           "        And SmplTnA.SRID = '" & IIf(Trim(strPOItemDtlRowID) = "", "##NONE##", strPOItemDtlRowID) & "' " & _
        '           " Where GenMst.GenID = '047' " & _
        '           " Group by Conf.SeqNo, GenMst.pGenRowID, GenMst.MainDescr " & _
        '           " Order by Conf.SeqNo, GenMst.pGenRowID "
        '    Else
        '        strSql = "Select GenMst.pGenRowID As ActivityID, GenMst.MainDescr As ActivityDescr, " & _
        '            " Min(SmplTnA.EstimatedDt) As EstimatedDt, Max(SmplTnA.ActualDt) As ActualDt " & _
        '            " From GenMst " & _
        '            " Left Join SmplTnA on SmplTnA.ActivityID = GenMst.pGenRowID " & _
        '            "        And SmplTnA.SRID = '" & IIf(Trim(strPOItemDtlRowID) = "", "##NONE##", strPOItemDtlRowID) & "' " & _
        '            " Where GenMst.GenID = '047' And GenMst.numVal2 = 1 and GenMst.recEnable = 1 /* And GenMst.pGenRowID Like 'SYS%' */ " & _
        '            " Group by GenMst.pGenRowID, GenMst.MainDescr " & _
        '            " Order by GenMst.pGenRowID "
        '    End If
        '    Dataset = CommonFxn.GetData(strSql)
        '    Return Dataset.Tables(0)
        'End Function
        'Private Function GetTechSpecs(Optional ByVal strpRowID As String = "") As DataTable
        '    Dim strQry As String
        '    strQry = " Select Sys.MainDescr, Sys.MainID As TemplateTypeID, " & _
        '        " IsNull(SRT.pRowID,'') As pRowID, IsNulL(SRT.ExtractDescr,'') As ExtractDescr, " & _
        '        " IsNull(SRT.IsDefault,0) As IsDefault, SRT.recApproveDt, " & _
        '        " IsNulL(SRT.FileName,'') As FileName, ISNull(SRT.FileExt,'') As FileExt, " & _
        '        " ISNULL((Select Top 1 ft.FileIcon From FileTypes ft Where ft.FileExtn = Upper(SRT.FileExt)),'') As FileIcon " & _
        '        " From SysData22 Sys " & _
        '        " Left join SampleRqstTechSpecs SRT on SRT.SRID = '" & IIf(Trim(strpRowID) = "", "##NONE##", strpRowID) & "' " & _
        '        "           And SRT.TemplateTypeID = Sys.MainID " & _
        '        " " & IIf(intTechColumns > 0, " Inner ", " Left ") & " Join PoTrackingConfig Conf " & _
        '        "           On Conf.RepID = '050' And Conf.ColumnNo = Sys.MainID " & _
        '        "           And Conf.UserID = '" & CommonFxn.User.ID & "' " & _
        '        " Where Sys.GenID = '12' " & _
        '        " Order By ISNULL(Conf.SeqNo,0), Sys.MainID "
        '    Dataset = CommonFxn.GetData(strQry)
        '    GetTechSpecs = Dataset.Tables(0)
        'End Function
#End Region

#Region " Fill Data "
        Public Sub FillGrid()
            If IsNothing(dtDtl) Then Exit Sub
            If dtDtl.Rows.Count < 1 Then Exit Sub
            FillGridList()
        End Sub
#End Region

#Region " Classic View "
        Private Sub FillGridList()
            Dim j As Integer
            Dim strAnchorEntry As String
            Dim strValue, strValue2, strOfferRowID As String


            '-----------------------------------------------
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            ' ---------------- Heading -----------------------------------------------------------------
            '-------------------------------------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Status</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Catalog No.</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Catalog Name</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Vendor</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Start Date</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall'>End Date</td>")
            Response.Write("<td valign = middle align = center class = 'silver Bold XXSmall BorderLeftWhite'>Select")
            Response.Write("<br /><input type='checkbox' id='chkAll' name='chkAll' value='1' onclick='checkAll(document.Form1.chkRemove, this.checked)'>")
            Response.Write("</tr>")

            '----------------------------- Columns Value -----------------------------------------------
            Dim intStartRow, intRowCount As Integer
            intStartRow = (intSelectedPage * intPageSize)
            For j = intStartRow To dtDtl.Rows.Count - 1
                If j >= ((intSelectedPage + 1) * intPageSize) Then Exit For

                strAnchorEntry = "javascript:CallForm(" & Chr(34) & "Off" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," & Chr(34) & Chr(34) & ")"

                Response.Write("<tr>")
                ' Status
                ' Icon
                Response.Write("<td nowrap  align='center' valign='top' class='BorderLeftSilver BorderBottom XXSmall'>")
                strValue = FrontObject.PurchaseOrderStatus(Val(dtDtl.Rows(j).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Icon)
                strValue2 = FrontObject.PurchaseOrderStatus(Val(dtDtl.Rows(j).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Caption)
                Response.Write("&nbsp;<img src='" & strValue & "' title='" & strValue2 & "' alt='" & strValue2 & "' />")
                Response.Write("</td>")

                ' Offer No
                Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
                Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & FrontObject.removeZeros(dtDtl.Rows(j).Item("pRowID"), 3) & "</a>")
                Response.Write("<input type='hidden' name='hdPORowID' id='hdPORowID' value='" & Trim(dtDtl.Rows(j).Item("pRowID")) & "'>")
                Response.Write("&nbsp;</td>")

                ' Customer
                Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
                Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & Trim(dtDtl.Rows(j).Item("CatName")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Vendor
                Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
                Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & Trim(dtDtl.Rows(j).Item("VendorName")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Start Date
                Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
                Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & dtDtl.Rows(j).Item("CatStartDt") & "</a>")
                Response.Write("&nbsp;</td>")

                ' End Date
                Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
                Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & dtDtl.Rows(j).Item("CatEndDt") & "</a>")
                Response.Write("&nbsp;</td>")

                Response.Write("<td align='center'rowspan='" & intRowCount - 1 & "' valign='top' class='BorderRight BorderBottom XXSmall'>&nbsp;")
                Response.Write("<input type='checkbox' name='chkRemove' id='chkRemove' value='" & dtDtl.Rows(j).Item("pRowID") & "'>")
                Response.Write("&nbsp;</td>")

                Response.Write("</tr>")
                strOfferRowID = Trim(dtDtl.Rows(j).Item("pRowID"))
                Response.Write("</tr>")
            Next
            Response.Write("</table>")
            '--------------------------------------------------------------------
        End Sub

        Private Sub FillGridListV1()

            Dim j, intAllCommentCount, intUnreadCommentCount As Integer
            Dim strValue, strValue1, strValue2, strAnchorEntry, strStatusValue, strToolTip As String
            Dim dtTechSpecsCols As DataTable
            Dim strQry, strItemRef, strColorDscr, strOfferRowID As String
            Dim blnPORepeat As Boolean
            Dim intLoop As Integer
            Dim dRow() As DataRow



            'intTechColumns = FrontObject.RetrieveInfo("POTrackingConfig", "RepID = '050' And UserID = '" & CommonFxn.User.ID & "'", "ISNULL(COUNT(*),0)")
            'dtTechSpecsCols = GetTechSpecs()

            '-----------------------------------------------
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            ' ---------------- Heading -----------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftSilver BorderBottomWhite BorderTopSilver' colspan='6'>Offer Details</td>")
            Response.Write("<td nowrap align='right' valign='middle' class='silver Bold XXSmall BorderBottomWhite BorderTopSilver BorderRightWhite'>")
            Response.Write("&nbsp;</td>")

            'Item Details-Select
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderBottomWhite BorderTopSilver' colspan='3'>Item Details</td>")
            If (blnApprove Or blnDelete) Then
                Response.Write("<TD rowspan=2 valign=middle align=center class='silver Bold XXSmall BorderLeftWhite BorderRightSilver BorderTopSilver'>Select")
                Response.Write("<br /><input type='checkbox' id='chkAll' name='chkAll' value='1' onclick='checkAll(document.Form1.chkRemove, this.checked)'>")
                Response.Write("</TD>")
            End If
            '-------------------------------------------------------------------------------------------
            Response.Write("</tr>")

            'Catalog ID, Catalog Name, Vendor ID 
            Response.Write("<tr>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Catalog No.</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Catalog Name</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Vendor</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall'>Item Code </td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall'>Item Name</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall'>Item Name</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall'>Item Name</td>")
            Response.Write("</tr>")

            '----------------------------- Columns Value -----------------------------------------------
            strOfferRowID = ""
            Dim intStartRow, intRowCount As Integer
            intStartRow = (intSelectedPage * intPageSize)
            For j = intStartRow To dtDtl.Rows.Count - 1
                If j >= ((intSelectedPage + 1) * intPageSize) Then Exit For

                'strQry = " Select Dtl.pRowID,Dtl.LocID as LocID,ISNULL(Dtl.CatRemarks,'') AS CatRemarks,  ISNULL(DTl.CatNAme,'') AS CatName, " & _
                '        " ISNULL(IM.ItemNo,'') AS ItemCode,  ISNULL(IM.ProdID,'') AS ProductID,ISNULL(IM.ItemDescr,'') AS ItemName, " & _
                '        " ISNULL(Dtl.UnitID,'') AS UnitID,  ISNULL(GenUnit.MainDescr,'') As UnitName,ISNULL(Dtl.SizeID,'') As SizeID, " & _
                '        " ISNULL(Dtl.ColorID,'') As ColorID,  ISNULL(GenColor.MainDescr,'') As ColorName, " & _
                '        " ISNULL(IM.ImageName,'') As ItemImageName,ISNULL(Dtl.ItemID,'') as SubItemID, " & _
                '        " ISNULL(GenProd.MainDescr,'') As ProductName,  ISNULL(GenProd.NumVal4,0) AS ISExpiry, ISNULL(Dtl.Qty,0) AS Qty, Dtl.Rate, Dtl.LocID, " & _
                '        " Dtl.recDirty,Dtl.recEnable,Dtl.recUser,Dtl.recDt,Dtl.EdiDt,Dtl.recAddUser,Dtl.recAdddt,  '' AS ItemSet, " & _
                '        " 0 As RemoveItem " & _
                '        " From VendorOffer Offer " & _
                '        " Left Join VendorOfferDtl Dtl On Dtl.OfferHdrID = Offer.pRowID " & _
                '        " Left Join GenMst As GenColor On GenColor.pGenRowID = Dtl.ColorID " & _
                '        " Left Join GenMst As GenUnit On GenUnit.pGenRowID = Dtl.UnitID " & _
                '        " Left Join ItemMst As IM On Im.pRowID = Dtl.ItemID " & _
                '        " Left Join GenMst As GenProd On GenProd.pGenRowID = IM.ProdID " & _
                '        " Where 1=1 And Offer.pRowID = '" & dtDtl.Rows(j).Item("pRowID") & "' " & _
                '        " Order By Dtl.pRowID "
                strQry = "Select CtlHdr.PRowID,CtlHdr.CatName,CtlHdr.CatStartDt,CtlHdr.CatEndDt," & _
                        "ISNULL(CtlHdr.VendorID,'') as VendorID ,ISNULL(CtlHdr.Status,'') as Status, " & _
                        "ISNULL(CtlHdr.CatRemarks,'') as CatRemarks, " & _
                        " DateAdd(ss," & CommonFxn.User.TimeDiff & ",CtlHdr.recAddDt) recAddDt, " & _
                        " DateAdd(ss," & CommonFxn.User.TimeDiff & ",CtlHdr.recDt) recDt, " & _
                        " ISNULL(um.UserName,'') As recUserName, ISNULL(Addum.UserName,'') As recAddUserName " & _
                        " From CatalogHdr CtlHdr " & _
                        " Left Join UserMaster um On um.pUserID = CtlHdr.recUser " & _
                        " Left Join UserMaster Addum On Addum.pUserID = CtlHdr.recAddUser " & _
                        " Where 1=1 And CtlHdr.pRowID = '" & dtDtl.Rows(j).Item("pRowID") & "' " & _
                            " Order By CtlHdr.pRowID "


                Dataset = CommonFxn.GetData(strQry)
                dtItem = Dataset.Tables(0)
                intRowCount = dtItem.Rows.Count

                strAnchorEntry = "javascript:CallForm(" & Chr(34) & "Off" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," & Chr(34) & Chr(34) & ")"

                Response.Write("<tr>")

                ' Offer No
                Response.Write("<td align='left' rowspan='" & intRowCount & "' valign='top' class='BorderRight BorderBottom'>")
                Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & FrontObject.removeZeros(dtDtl.Rows(j).Item("pRowID"), 3) & "</a>")
                Response.Write("<input type='hidden' name='hdPORowID' id='hdPORowID' value='" & Trim(dtDtl.Rows(j).Item("pRowID")) & "'>")
                Response.Write("&nbsp;</td>")

                ' Customer
                Response.Write("<td align='left' rowspan='" & intRowCount & "' valign='top' class='BorderRight BorderBottom'>")
                Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & Trim(dtDtl.Rows(j).Item("CatName")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Vendor
                Response.Write("<td align='left' rowspan='" & intRowCount & "' valign='top' class='BorderRight BorderBottom'>")
                Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & Trim(dtDtl.Rows(j).Item("VendorName")) & "</a>")
                Response.Write("&nbsp;</td>")

                For intLoop = 0 To dtItem.Rows.Count - 1
                    '    blnPORepeat = dtDtl.Rows(j).Item("pRowID") = Trim(strOfferRowID)
                    dRow = dtItem.Select("pRowID = '" & dtItem.Rows(intLoop).Item("pRowID") & "' ")
                    '    strItemRef = Trim(dtItem.Rows(intLoop).Item("RefNo"))
                    '    If Trim(strItemRef) <> "" Then
                    '        If Trim(dtItem.Rows(intLoop).Item("ColorName")) <> "" Then strItemRef &= " (" & Trim(dtItem.Rows(intLoop).Item("ColorName")) & ")"
                    '    Else
                    '        strItemRef = FrontObject.removeZeros(dtItem.Rows(intLoop).Item("ItemCode"), 2)
                    '        If Trim(dtItem.Rows(intLoop).Item("ColorName")) <> "" Then strItemRef &= " (" & Trim(dtItem.Rows(intLoop).Item("ColorName")) & ")"
                    '    End If

                    '    strToolTip = ""

                    '    Response.Write("<tr>")

                    '    ' ItemCode
                    '    Response.Write("<td " & strToolTip & " align=Left valign=top class='BorderRight BorderBottom'>")
                    '    Response.Write("<a class='questions' href='" & strAnchorEntry & "'>" & FrontObject.removeZeros(dtItem.Rows(intLoop).Item("ItemCode")) & "</a>&nbsp;</td>")

                    '    ' RefNo
                    '    Response.Write("<td  align=right valign=top class='BorderRight BorderBottom'>&nbsp;")
                    '    Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & Trim(dtItem.Rows(intLoop).Item("RefNo")) & "</a>")
                    '    Response.Write("</td>")


                    '    ' Patrticulars
                    '    Response.Write("<td  align=right valign=top class='BorderRight BorderBottom'>&nbsp;")
                    '    'Response.Write("<td " & strToolTip & " align=Left valign=top class='BorderRight " & IIf(blnPORepeat, " BorderTop", " BorderTopSilver") & "' >")
                    '    If Trim(dtItem.Rows(intLoop).Item("ItemImageName")) <> "" And Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~26")) > 0 Then
                    '        strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) _
                    '               & "Images\" & Trim(dtItem.Rows(intLoop).Item("ItemImageName"))
                    '        strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                    '             "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(strValue, "/", "!~|") & _
                    '             "&Width=120&Height=120"
                    '        Response.Write("<img src='" & strValue & "' style='cursor: pointer' alt='Item Images' " _
                    '            & " onclick='javascript:CallForm(" & Chr(34) & "SET" & Chr(34) & ", " & Chr(34) & dtItem.Rows(intLoop).Item("SubItemID") & Chr(34) & ")' />")
                    '    Else
                    '        Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & Trim(dtItem.Rows(intLoop).Item("ItemDescr")) & "</a>")
                    '    End If

                    '    Response.Write("&nbsp;</td>")

                    '    ' Quantity
                    '    Response.Write("<td  align=right valign=top class='BorderRight BorderBottom'>&nbsp;")
                    '    Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & Format(dtItem.Rows(intLoop).Item("Qty"), "##,###.##") & "</a>")
                    '    Response.Write("</td>")

                    Response.Write("<td align='center'rowspan='" & intRowCount - 1 & "' valign='top' class='BorderRight BorderBottom XXSmall'>&nbsp;")
                    Response.Write("&nbsp;</td>")

                    Response.Write("<td align='center'rowspan='" & intRowCount - 1 & "' valign='top' class='BorderRight BorderBottom XXSmall'>&nbsp;")
                    Response.Write("&nbsp;</td>")

                    Response.Write("<td align='center'rowspan='" & intRowCount - 1 & "' valign='top' class='BorderRight BorderBottom XXSmall'>&nbsp;")
                    Response.Write("&nbsp;</td>")

                    Response.Write("<td align='center'rowspan='" & intRowCount - 1 & "' valign='top' class='BorderRight BorderBottom XXSmall'>&nbsp;")
                    Response.Write("&nbsp;</td>")

                    'If blnDelete And intLoop = 0 Then
                    Response.Write("<td align='center'rowspan='" & intRowCount - 1 & "' valign='top' class='BorderRight BorderBottom XXSmall'>&nbsp;")
                    Response.Write("<input type='checkbox' name='chkRemove' id='chkRemove' value='" & dtDtl.Rows(j).Item("pRowID") & "'>")
                    Response.Write("&nbsp;</td>")
                    'End If

                    Response.Write("</tr>")
                    strOfferRowID = Trim(dtDtl.Rows(j).Item("pRowID"))

                Next

                If dtItem.Rows.Count = 0 Then
                    ' Set Item Code
                    Response.Write("<td align=right valign=top class='BorderRight BorderBottom' >&nbsp;")
                    Response.Write("")
                    Response.Write("</td>")

                    ' Order Qty
                    Response.Write("<td align=right valign=top class='BorderRight BorderBottom' >&nbsp;")
                    Response.Write("")
                    Response.Write("</td>")

                    ' Item Code
                    Response.Write("<td align=right valign=top class='BorderRight BorderBottom' >&nbsp;")
                    Response.Write("")
                    Response.Write("</td>")

                    ' Particulars
                    Response.Write("<td align=right valign=top class='BorderRight BorderBottom' >&nbsp;")
                    Response.Write("")
                    Response.Write("</td>")

                    ' Qty Per Set
                    Response.Write("<td align=right valign=top class='BorderRight BorderBottom' >&nbsp;")
                    Response.Write("")
                    Response.Write("</td>")

                    ' Port of Discharge
                    Response.Write("<td align=right valign=top class='BorderRight BorderBottom' >&nbsp;")
                    Response.Write("")
                    Response.Write("</td>")

                    ' Ship Via 
                    Response.Write("<td align=right valign=top class='BorderRight BorderBottom' >&nbsp;")
                    Response.Write("")
                    Response.Write("</td>")

                    ' Delivery
                    Response.Write("<td align=right valign=top class='BorderRight BorderBottom' >&nbsp;")
                    Response.Write("")
                    Response.Write("</td>")

                    ' Ex Factory
                    Response.Write("<td align=right valign=top class='BorderRight BorderBottom' >&nbsp;")
                    Response.Write("")
                    Response.Write("</td>")

                    ' T&A
                    Response.Write("<td align=right valign=top class='BorderRight BorderBottom' >&nbsp;")
                    Response.Write("")
                    Response.Write("</td>")
                End If


                Response.Write("</tr>")
            Next

            'Response.Write("<tr><td class='FourPX' colspan='" & (IIf(Trim(strRefID) = "", 1, 0) + 13 + IIf(intSRMode = 0, 9 + (dtTechSpecsCols.Rows.Count * 2), 5)) & "'>&nbsp;</td></tr>")
            Response.Write("</table>")

            '--------------------------------------------------------------------

        End Sub
#End Region
#Region " Delete Offer No. "
        Protected Sub btnRemove_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnRemove.ServerClick
            Dim i, intCanDelete As Integer
            Dim strQry, strTemp, arrCheck() As String

            strTemp = Trim(Request("chkRemove"))
            If Trim(strTemp) = "" Then Exit Sub
            arrCheck = Split(strTemp, ",")


            For i = 0 To arrCheck.Length - 1
                If intCanDelete >= 0 Then intCanDelete = CommonFxn.ExecuteQuery("Begin Tran")

                'If intCanDelete >= 0 Then
                '    strQry = " Delete From VendorOfferDtl Where OfferHdrID = '" & Trim(arrCheck(0)) & "'"
                '    intCanDelete = CommonFxn.ExecuteQuery(strQry)
                'End If

                If intCanDelete >= 0 Then
                    strQry = " Delete From CatalogHdr Where pRowID = '" & Trim(arrCheck(0)) & "'"
                    intCanDelete = CommonFxn.ExecuteQuery(strQry)
                End If

                If intCanDelete >= 0 Then
                    SetRemoveStatus(1, arrCheck(0))
                    CommonFxn.ExecuteQuery("Commit Tran")
                Else
                    SetRemoveStatus(0, arrCheck(0))
                    CommonFxn.ExecuteQuery("Rollback Tran")
                End If
            Next
            dtDtl = FillData()
        End Sub
        Private Sub SetRemoveStatus(ByVal intErrorCode As Int16, ByVal strErrorMsg As String)
            strRemoveStatus = strRemoveStatus & IIf(strRemoveStatus <> "", "|", "") _
                & IIf(intErrorCode, 1, 0) & "`" & strErrorMsg
        End Sub
#End Region
#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.SmplNav,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('CATALOGNAV', CatalogNav, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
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
