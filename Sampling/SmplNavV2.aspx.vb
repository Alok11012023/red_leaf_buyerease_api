Namespace BuyerEaseBH

    Partial Class SmplNavV2
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass

        Public Dataset As New DataSet
        Public dtDtl, dtFormConfig As DataTable

        Public strOptionID, strItemID, strRefID, strStyleID, strParamString, strParamText, arrParamString(), strRemoveStatus, sValue As String
        Public intDtFormat, intLoadUserSelection, intOpenMode, intSRMode, intActivityColumns, intTechColumns, intMode As Integer
        Public intPageSize, intSelectedPage, intTotalPages As Integer
        Public IsDesignerApplicable, blnDelete, blnApprove, blnEditImage As Boolean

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
            Ajax.Utility.RegisterTypeForAjax(GetType(SmplNavV2))

            'Put user code to initialize the page here
            Dim intLoop As Integer

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strItemID = Trim(Request("ItemID"))             ' Filter Sampling for the Item - Show Last for SKU + Customer + Vendor
            strRefID = Trim(Request("RefID"))               ' Get SKU + Customer + Vendor from RefID - Show History for SR Combo (SKU + Customer + Vendor)
            strParamString = Trim(Request("ParamInfo"))     ' Advance Search
            intOpenMode = Val(Request("OpenMode"))
            intSRMode = Val(Request("SRMode"))
            intLoadUserSelection = Val(Request("LoadUserSelection"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            IsDesignerApplicable = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~13~11")) > 0

            ' -- Advance Search String -------------------------------------
            If intLoadUserSelection > 0 Then strParamString = FrontObject.LoadUserSelection("010", strParamText)
            strStyleID = Trim(Request("hdStyleID"))
            If Trim(Replace(Request("hdParam"), "$", "'")) <> "" Then strParamString = Trim(Replace(Request("hdParam"), "$", "'"))
            If Trim(Trim(Request("hdParamText"))) <> "" Then strParamText = Trim(Request("hdParamText"))
            arrParamString = strParamString.Split("|")
            If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)
            ' --------------------------------------------------------------
            For intLoop = 81 To 109
                If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                    arrParamString(intLoop) = "'" & Replace(arrParamString(intLoop), ",", "','") & "'"
                End If
            Next
            ' --------------------------------------------------------------

            ' ----- Work on Paging ----------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' -------------------------------------------------------------

            blnApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020")
            blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")
            blnEditImage = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "039")

            If Not Page.IsPostBack Then
                btnSearchGo_ServerClick(sender, e)
            End If

            dtDtl = FillData()

            '' btnRemove.Attributes.Add("onclick ", " & Chr(34) & "javascript:BulkAction(2,'Enable','" & btnBulkUpdate.ClientID & "')" & Chr(34) & "")
            ErrorCode2Msg()

            Me.Title = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~01") & " " & IIf(Trim(strRefID) = "", "Tracking", "History") & IIf(intSRMode = 2, " - Responsibility Transfer", "")

        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            'btnRemove.Visible = blnDelete And intSRMode = 0 And CommonFxn.User.UserPreferences.Item("SRView") = 0
            'If IsNothing(dtDtl) Then If dtDtl.Rows.Count < 1 Then btnRemove.Visible = False

            btnView.Visible = intSRMode = 0 And Trim(strRefID) = "" And Trim(strItemID) = ""
            btnView.Value = IIf(CommonFxn.User.UserPreferences.Item("SRView") = 1, "Classic", "Hierarchial")

            txtSearch.Visible = CommonFxn.User.UserPreferences.Item("SRView") = 0
            If CommonFxn.User.UserPreferences.Item("SRView") = 1 Then
                btnSearchGo.Style.Add("visibility", "hidden")
            Else
                btnSearchGo.Style.Add("visibility", "")
            End If
            dtFormConfig = FrontObject.GetFormConfig("SAMPLENAV")
            BuildClientSideScript()

        End Sub
#Region " Form Config - Collapsible Pabel "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SaveFormConfig(ByVal str0FormID As String, ByVal str0ContectID As String, ByVal int0ShowNoShow As Int16) As Integer
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            FrontObject.SaveFormConfig(str0FormID, str0ContectID, int0ShowNoShow)
            SaveFormConfig = FrontObject.GetFormConfigHiddenCount(str0FormID)
        End Function
#End Region

        Protected Sub btnView_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnView.ServerClick
            ' --- Set User Preferences -------------------------------------------------
            FrontObject.SetCollection(CommonFxn.User.UserPreferences, IIf(CommonFxn.User.UserPreferences.Item("SRView") = 1, 0, 1), "SRView")
            CommonFxn.ExecuteQuery("Update UserMaster set SRView = " & CommonFxn.User.UserPreferences.Item("SRView") & " Where pUserID = '" & CommonFxn.User.ID & "' ")
            ' --------------------------------------------------------------------------

            ' --- Reload Data ----------------------------------------------------------
            dtDtl = FillData()
            ' --------------------------------------------------------------------------
        End Sub
        Private Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick
            If UCase(sender.id) = "BTNSEARCHGO" Then intSelectedPage = 0
        End Sub
#End Region

#Region " Load Data "
        Private Function FillData(Optional ByVal strList As String = "") As DataTable
            Dim strSql, strValue As String
            strSql = "Select SR.pRowID, SR.RqstDT, SR.ReqdDt, SR.RecvdDt, SR.Status, " & _
                " ISNULL(SR.SeasonID,'null') As SeasonID, ISNULL(gdSea.MainDescr,'-') as Season, " & _
                " ISNULL(SR.ThemeID,'') As ThemeID, ISNULL(gdTheme.MainDescr,'') As ThemeDescr, " & _
                " ISNULL(SR.CustomerID,'null') As CustomerID, ISNULL(Cust.DisplayName,'Not Defined') as Customer, " & _
                " ISNULL(SR.CustDeptID,'') As CustDeptID, ISNULL(Dept.MainDescr,'') as Department, " & _
                " ISNULL(SR.VendorID,'null') As VendorID, ISNULL(Ven.DisplayName,'Not Defined') as Vendor, " & _
                " ISNULL(SR.TeamID, '') as TeamID, ISNULL(Team.TeamDescr,'') as TeamDescr, ISNULL(teamCo.UserName,'') as Coordinator, " & _
                " SR.MRTeam, ISNULL(mrST.UserName,'') as MR, " & _
                " " & IIf(Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~13~11")) = 2, "ISNULL(SR.DesignerTeamID,'')", "ISNULL(SR.DesignerID,'')") & " As DesignerID, " & _
                " ISNULL(umDesigner.UserName,'') As DesignerName, " & _
                " ISNULL(SR.QRID, '') as QRID, ISNULL(umQR.UserName,'') as QR, " & _
                " ISNULL(SR.LRID, '') as LRID, ISNULL(umLR.UserName,'') as LR, " & _
                " ISNULL(SR.QPAID, '') as QPAID, ISNULL(umQPA.UserName,'') as QPA, " & _
                " ISNULL(GenColor.MainDescr,'') As ColorDescr, ISNULL(GenSizeGroupMst.SizeGroupDescr,'') As SizeDescr, " & _
                " SR.ItemID, ISNULL(ItemMst.ItemNo,'') As ItemNo, ISNULL(ItemMst.ItemBriefDescr,'') As ItemBriefDescr,  " & _
                " ISNULL(gdProd.numVal2, 0) As ColorApplicable, SR.ItemDescr, SR.SQty, SR.ICBM, SR.IWt, SR.IDimension, " & _
                " ISNULL(SR.CustRefNo,'') As CustRefNo, ISNULL(SR.VenRefNo,'') As VenRefNo, ISNULL(SR.CustRefNo2,'') As CustRefNo2, " & _
                " ISNULL(sRate.QtyVolDescr, '') AS RQtyVolDescr,  ISNULL(sRate.QtyVolume, 0) as RQtyVolume, " & _
                " ISNULL(sRate.QuotedPrice, 0) as RQuotedPrice,  ISNULL(sRate.TargetCost, 0) as RTargetCost, " & _
                " ISNULL(SR.CurrencyID,'') as CurrencyID, ISNULL(SR.PriceTermID,'') as PriceTermID, " & _
                " CurrencyDescr = (Case LTRIM(RTRIM(ISNULL(curr.Abbrv,''))) When '' Then LTRIM(RTRIM(ISNULL(curr.MainDescr,''))) Else LTRIM(RTRIM(ISNULL(curr.Abbrv,''))) End), " & _
                " PriceTermDescr = (Case LTRIM(RTRIM(ISNULL(priceT.Abbrv,''))) When '' Then LTRIM(RTRIM(ISNULL(priceT.MainDescr,''))) Else LTRIM(RTRIM(ISNULL(priceT.Abbrv,''))) End), " & _
                " ISNULL(sImg.pRowID, '') as ImageRowID, ISNULL(sImg.ImageName, '') as ImageName, ISNULL(SD.MainDescr,'') As MasterPType, " & _
                " SR.recStatusDt, ISNULL(SR.SRCancelReasonID,'') As SRCancelReasonID, " & _
                " ISNULL(GenCancel.MainDescr,SR.SRCancelReasonDescr) As SRCancelReasonDescr,  "

            If CommonFxn.User.ContactType = 1 Then          ' Customer
                strSql &= " (Case ISNULL(SR.CustomerID,'') When '" & CommonFxn.User.ContactID & "' Then '05' Else '-1' End) As TeamMode, "
            ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
                strSql &= " (Case ISNULL(SR.VendorID,'') When '" & CommonFxn.User.ContactID & "' Then '05' Else '-1' End) As TeamMode, "
            Else
                strSql &= " ISNULL((Select Min(Case UserTeams.UserType When '05' Then '00' Else UserTeams.UserType End) From UserTeams " & _
                    "           Where (UserTeams.UserType = '05' " & _
                    "               Or UserTeams.UserType+'|'+UserTeams.SubTeamID in ('00|'+SR.TeamID, '01|'+SR.MRTeam, '02|'+ISNULL(SR.LRID, ''), '03|'+ISNULL(SR.QRID,''), '04|'+ISNULL(SR.QPAID, '')) ) " & _
                    "           And UserTeams.UserID = '" & CommonFxn.User.ID & "'),'-1') As TeamMode, "
            End If

            strSql &= " (Select Count(*) from Enclosures e1 Where e1.ContextType = '61' And e1.ContextID = SR.pRowID) As EnclCount, " & _
                " SR.recDt " & _
                " From SampleRqstHdr SR " & _
                " Inner Join AssoHeader Cust On Cust.pRowID = SR.CustomerID " & _
                " Inner Join AssoHeader Ven On Ven.pRowID = SR.VendorID " & _
                " Inner Join SubTeamHeader mrST on mrST.pRowID = SR.MRTeam " & _
                " Inner Join TeamHdr Team On Team.pRowID = SR.TeamID " & _
                " Left Join UserMaster teamCO On teamCO.pUserID = team.CoUserID " & _
                " Left Join SampleRqstRate sRate on sRate.pRowID = SR.SRRateRowID " & _
                " Left Join SampleRqstImage sImg on sImg.pRowID = SR.SRImageRowID "
            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~13~11")) = 2 Then
                strSql &= " Left Join SubTeamDetail umDesigner on umDesigner.pRowID = SR.DesignerTeamID "
            Else
                strSql &= " Left Join SubTeamHeader umDesigner on umDesigner.pRowID = SR.DesignerID "
            End If
            strSql &= " Left Join SubTeamHeader umQR on umQR.pRowID = SR.QRID " & _
                " Left Join SubTeamHeader umLR on umLR.pRowID = SR.LRID " & _
                " Left Join SubTeamHeader umQPA on umQPA.pRowID = SR.QPAID " & _
                " Left Join ItemMst ItemMst On ItemMst.pRowID = SR.ItemID " & _
                " Left Join GenSizeGroupMst On GenSizeGroupMst.pRowID = SR.SizeID " & _
                " Left Join GenMst gdTheme On gdTheme.pGenRowID = ISNULL(SR.ThemeID,ItemMst.ThemeID) " & _
                " Left Join GenMst gdSea On gdSea.pGenRowID = ISNULL(SR.SeasonID,ItemMst.SeasonID) " & _
                " Left Join GenMst gdProd On gdProd.pGenRowID = ItemMst.ProdID " & _
                " Left Join AssoDepartment BuyDept On BuyDept.AssoMainID = Cust.AssociateTypeID " & _
                "            And BuyDept.AssoID = Cust.pRowID And BuyDept.pRowID = SR.CustDeptID " & _
                " Left Join GenMst Dept On Dept.pGenRowID = BuyDept.DeptID " & _
                " Left Join GenMst curr On curr.pGenRowID = SR.CurrencyID " & _
                " Left Join GenMst GenColor On GenColor.pGenRowID = SR.ColorID " & _
                " Left Join GenMst priceT On priceT.pGenRowID = SR.PriceTermID " & _
                " Left Join GenMst GenCancel On GenCancel.GenID = '340' And GenCancel.pGenRowID = SR.SRCancelReasonID " & _
                " Left Join GenMst gdRecontinueReasonSR On gdRecontinueReasonSR.GenID = '343' And gdRecontinueReasonSR.pGenRowID = SR.SRCancelReasonID " & _
                " Left Join SysData22 SD on SD.MainID = SR.MPType and SD.genID='40' " & _
                " Where 1=1 "

            If CommonFxn.User.ContactType = 1 Then          ' Customer
                strSql &= " And SR.CustomerID = '" & CommonFxn.User.ContactID & "' "
                ' If Trim(CommonFxn.User.AssoContactID) <> "" Then strSql &= " And SR.CustBuyerID = '" & Trim(CommonFxn.User.AssoContactID) & "' "
            ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
                strSql &= " And SR.VendorID = '" & CommonFxn.User.ContactID & "' "
                ' If Trim(CommonFxn.User.AssoContactID) <> "" Then strSql &= " And SR.VenMerchID = '" & Trim(CommonFxn.User.AssoContactID) & "' "
            Else
                'strSql &= "   And Convert(int,ISNULL((Select Min(Case UserTeams.UserType When '05' Then '00' Else UserTeams.UserType End) From UserTeams " & _
                '    "           Where (UserTeams.UserType = '05' " & _
                '    "                       Or UserTeams.SubTeamID in (Select a.TeamID From SampleRqstHdr a Where a.pRowID = SR.pRowID " & _
                '    "                                   UNION Select a.MRTeam From SampleRqstHdr a Where a.pRowID = POHdr.pRowID " & _
                '    "                                   UNION Select ISNULL(a.QRID, '') From SampleRqstHdr a Where a.pRowID = SR.pRowID " & _
                '    "                                   UNION Select ISNULL(a.QPAID,'') From SampleRqstHdr a Where a.pRowID = SR.pRowID " & _
                '    "                                   UNION Select ISNULL(a.LRID, '') From SampleRqstHdr a Where a.pRowID = SR.pRowID ) ) " & _
                '    "           And UserTeams.UserID = '" & CommonFxn.User.ID & "'),'-1')) >= 0 "
            End If


            If Trim(strList) <> "" Then strSql &= " And SR.pRowID  in (" & strList & ")"

            '"               Or UserTeams.S From SampleRqsID, '')  From SampleRqstHdr) ) " 

            ' -- Handle Navigation Mode ------------------------------
            If Trim(strRefID) <> "" Then        ' History
                strSql &= " And ISNULL(SR.CustomerID,'') + ISNULL(SR.VendorID,'') + ISNULL(SR.ItemID,'') + ISNULL(SR.ColorID,'') " & _
                    "           in (Select Top 1 ISNULL(s1.CustomerID,'') + ISNULL(s1.VendorID,'') + ISNULL(s1.ItemID,'') + ISNULL(SR.ColorID,'') " & _
                    "               From SampleRqstHdr s1 " & _
                    "               Where s1.CustomerID = SR.CustomerID And s1.VendorID = SR.VendorID " & _
                    "               And s1.ItemID = SR.ItemID And ISNULL(s1.ColorID,'') = ISNULL(SR.ColorID,'') " & _
                    "               And s1.pRowID = '" & Trim(strRefID) & "' ) "
            Else                                ' Show Last Sampling Cycle
                strSql &= " And SR.pRowID in (Select Top 1 s1.pRowID " & _
                    "               From SampleRqstHdr s1 " & _
                    "               Where s1.CustomerID = SR.CustomerID And s1.VendorID = SR.VendorID " & _
                    "               And s1.ItemID = SR.ItemID And ISNULL(s1.ColorID,'') = ISNULL(SR.ColorID,'') " & _
                    "               Order by s1.Status Asc, s1.pRowID Desc ) "
                If Trim(strItemID) <> "" Then strSql &= " And SR.ItemID = '" & strItemID & "' "

                'Status
                Select Case Val(arrParamString(25))
                    Case 0        ' Open
                        strSql &= " And SR.Status = '00' "
                    Case 2        ' Archieve
                        strSql &= " And (SR.Status = '50' or SR.Status = '65') "
                    Case 3        ' Approved
                        strSql &= " And SR.Status = '20' "
                    Case 4        ' Cancel
                        strSql &= " And SR.Status = '65' "
                    Case 12, 14        ' 12 - Price Okay, but No PO; 14 - PO Received
                        If Val(arrParamString(25)) = 12 Then strSql &= " And ISNULL(SR.IsPriceOkay,0) > 0 "
                        strSql &= " And SR.ItemID " & IIf(Val(arrParamString(25)) = 14, " IN ", " NOT IN ") & " " & _
                            "           (SELECT POItemDtl.ItemID FROM POItemDtl " & _
                            "               INNER JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                            "               INNER JOIN POHdr on POHdr.pRowID = POItemHdr.POID " & _
                            "               WHERE POItemDtl.ItemID = SR.ItemID AND POHdr.CustomerID = SR.CustomerID " & _
                            "           ) "
                    Case 18         ' 18 - Season Changed
                        strSql &= " And ISNULL(SR.POSeasonID,'') <> '' AND ISNULL(SR.POSeasonID,'') <> ISNULL(SR.SeasonID,'') "
                    Case Else        'All
                End Select

                ' Comments
                Select Case Val(arrParamString(26))
                    Case 1        ' Have comments unread
                        strSql &= " And (Select Count(*) from Comment c1 " & _
                            "               Where c1.ContextType = '61' And c1.ContextID = SR.pRowID " & _
                            "                       /* Comment Not Read by User */ " & _
                            "                   And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
                            "                                Where cl1.CommentHdrID = c1.pRowID " & _
                            "                                       And cl1.recUser = '" & CommonFxn.User.ID & "') " & _
                            "                       /* Comment have No Attention or Me as Attention */ " & _
                            "                   And ( " & _
                            " 	                        ( c1.pRowID not in (Select ca1.CommentID From CommentAttention ca1 Where ca1.CommentID = c1.pRowID) ) " & _
                            "                       OR " & _
                            " 	                        ( c1.pRowID in (Select ca1.CommentID From CommentAttention ca1 Where ca1.CommentID = c1.pRowID And ca1.UserID = '" & CommonFxn.User.ID & "') ) " & _
                            "                       ) " & _
                            "           ) > 0 "
                    Case 2        ' Have comments
                        strSql &= " And (Select Count(pRowID) from Comment c1 " & _
                            " Where c1.ContextType = '61' And c1.ContextID = SR.pRowID) > 0 "
                    Case Else        'All
                        ' - DO Nothing
                End Select

                ' Sample MileStone
                If Trim(arrParamString(27)) <> "" Then
                    strSql &= " And SR.pRowID in (Select distinct pRowID From SampleRqstHdr SR1 " & _
                              "                    Inner Join  SmplTna on SmplTna.SRID =SR1.pRowID " & _
                              "                         AND SR1.pRowID = SR.pRowID and SmplTna.ActivityID ='" & Trim(arrParamString(27)) & "' " & _
                              "                         And SmplTna.ActualDt is not null ) "
                End If

                ' Sample Type
                If Trim(arrParamString(29)) <> "" Then strSql &= " And SR.SampleTypeID = '" & Trim(arrParamString(29)) & "'"

            End If
            ' --------------------------------------------------------

            ' -- Quick Search ----------------------------------------
            If Trim(txtSearch.Value) <> "" Or Trim(arrParamString(47)) <> "" Then
                strValue = IIf(Trim(arrParamString(47)) = "", Trim(txtSearch.Value), Trim(arrParamString(47)))
                strSql &= " And (SR.ItemDescr Like '%" & Replace(strValue, "'", "''") & "%' " & _
                    " Or SR.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or SR.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                    " Or ItemMst.ItemNo Like '%" & FrontObject.PadZeros(strValue, 2) & "%' " & _
                    " Or ItemMst.ItemNo Like '%" & Replace(strValue, "'", "''") & "%' " & _
                    " Or GenColor.MainDescr Like '%" & Replace(strValue, "'", "''") & "%' " & _
                    " Or GenSizeGroupMst.SizeGroupDescr Like '%" & Replace(strValue, "'", "''") & "%'  " & _
                    " Or SR.CustRefNo Like '%" & Replace(strValue, "'", "''") & "%' " & _
                    " Or SR.CustRefNo2 Like '%" & Replace(strValue, "'", "''") & "%' " & _
                    " Or SR.VenRefNo Like '%" & Replace(strValue, "'", "''") & "%' " & _
                    " Or SR.ItemDescr Like '%" & Replace(strValue, "'", "''") & "%' " & _
                    " Or SR.UPCValue Like '%" & Replace(strValue, "'", "''") & "%' " & _
                    " Or SR.InnerBarCodeValue Like '%" & Replace(strValue, "'", "''") & "%' " & _
                    " Or SR.MstPackBarcodeValue Like '%" & Replace(strValue, "'", "''") & "%' " & _
                    " Or SR.PalletBarCodeValue Like '%" & Replace(strValue, "'", "''") & "%' " & _
                    " Or Cust.DisplayName Like '%" & Replace(strValue, "'", "''") & "%' " & _
                    " Or Ven.DisplayName Like '%" & Replace(strValue, "'", "''") & "%' " & _
                    " Or mrST.UserName Like '%" & Replace(strValue, "'", "''") & "%' " & _
                    " Or umDesigner.UserName Like '%" & Replace(strValue, "'", "''") & "%') "
            End If
            ' --------------------------------------------------------

            ' -- Specific Search -------------------------------------
            If Trim(arrParamString(48)) <> "" Then
                strValue = Trim(arrParamString(48))
                strSql &= " And (SR.CustRefNo2 Like '%" & Replace(strValue, "'", "''") & "%') "
            End If
            If Trim(arrParamString(49)) <> "" Then
                strValue = Trim(arrParamString(49))
                strSql &= " And (ItemMst.ItemBriefDescr Like '%" & Replace(strValue, "'", "''") & "%') "
            End If
            If Trim(arrParamString(50)) <> "" Then
                strValue = Trim(arrParamString(50))
                strSql &= " And (SR.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or SR.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                    " Or ItemMst.ItemNo Like '%" & FrontObject.PadZeros(strValue, 2) & "%' " & _
                    " Or ItemMst.ItemNo Like '%" & Replace(strValue, "'", "''") & "%' " & _
                    " Or SR.CustRefNo Like '%" & Replace(strValue, "'", "''") & "%' " & _
                    " Or SR.CustRefNo2 Like '%" & Replace(strValue, "'", "''") & "%' " & _
                    " Or ItemMst.ItemBriefDescr Like '%" & Replace(strValue, "'", "''") & "%' " & _
                    " Or SR.VenRefNo Like '%" & Replace(strValue, "'", "''") & "%' )"
            End If
            ' --------------------------------------------------------

            ' == Advance Search ============================================================================

            ' -- Period ----------------------------------------------
            If Trim(arrParamString(2)) <> "" Or Trim(arrParamString(3)) <> "" Then
                Select Case Val(arrParamString(24))
                    Case 1, 2, 3, 4, 5, 98, 99           ' 1 - Request Date; 2 - Original Request Date; 3 - Required By Date; 4 - Vendor's Target Date; 5 - T & A End Date; 98 - Date of Modified; 99 - Date of Creation
                        strValue = IIf(Val(arrParamString(24)) = 99, "recAddDt", IIf(Val(arrParamString(24)) = 98, "recDt", IIf(Val(arrParamString(24)) = 5, "TnAEndDt", IIf(Val(arrParamString(24)) = 4, "VendorTargetDt", IIf(Val(arrParamString(24)) = 3, "ReqdDt", IIf(Val(arrParamString(24)) = 2, "RecvdDt", "RqstDt"))))))
                        If Trim(arrParamString(2)) <> "" Then strSql &= " And SR." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " "
                        If Trim(arrParamString(3)) <> "" Then strSql &= " And DateAdd(d, -1, SR." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

                    Case 41, 42           ' 41 - Order Projection; 42 - Shipment Projection
                        strValue = IIf(Val(arrParamString(24)) = 42, "ExpOrderShipDt", "ExpOrderDt")
                        If Trim(arrParamString(2)) <> "" Then strSql &= " And SR." & strValue & " is not null AND SR." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " "
                        If Trim(arrParamString(3)) <> "" Then strSql &= " And SR." & strValue & " is not null AND DateAdd(d, -1, SR." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

                    Case 81, 82           ' 81 - Approved; 82 - Archieved
                        strValue = IIf(Val(arrParamString(24)) = 82, "'50', '65'", "'20'")
                        strSql &= " And SR.Status in (" & strValue & ") "
                        If Trim(arrParamString(2)) <> "" Then strSql &= " And SR.recStatusDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " "
                        If Trim(arrParamString(3)) <> "" Then strSql &= " And DateAdd(d, -1, SR.recStatusDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & ""

                    Case 30, 50                         ' Activity Target/Actual: 30/50 - Any Activity
                        strValue = IIf(Val(arrParamString(24)) < 50, "EstimatedDt", "ActualDt")

                        strSql &= " And SR.pRowID in (Select SmplTnA.SRID From SmplTnA " & _
                            "   Where SmplTnA.SRID = SR.pRowID "
                        If Trim(arrParamString(2)) <> "" Then strSql &= " And SmplTnA." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " "
                        If Trim(arrParamString(3)) <> "" Then strSql &= " And DateAdd(d, -1, SmplTnA." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                        strSql &= "   ) "
                    Case 60, 61                         ' 60 - Date of Cancellation;61 - Date of Recontinue
                        strValue = " RecStatusDt"
                        strSql &= " And SR." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                            "       And DateAdd(d, -1, SR." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & "" & _
                            "       And  " & IIf(Val(arrParamString(24)) = 60, "SR.Status='65'", "SR.Status='00' And ISNULL(gdRecontinueReasonSR.MainDescr,SR.SRCancelReasonDescr) <>'' ") & ""
                    Case Else       ' ALL
                        ' DO Nothing
                End Select
            End If
            ' -- End - Period ----------------------------------------

            ' -- Selection Criteria ----------------------------------
            ' Customer; Buyer; Department; Customer Country
            strSql &= FrontObject.GetMultiSelectionHelp("SR.CustomerID", Trim(arrParamString(81)))
            strSql &= FrontObject.GetMultiSelectionHelp("SR.CustBuyerID", Trim(arrParamString(83)))
            strSql &= FrontObject.GetMultiSelectionHelp("SR.CustDeptID", Trim(arrParamString(84)))
            strSql &= FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(85)), "SR.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
                " Where aAddr.AssoID = SR.CustomerID And aAddr.AddrType = '01 ##WHERE## )")

            ' Vendor; Vendor Contact; Vendor Country; Vendor Zone
            strSql &= FrontObject.GetMultiSelectionHelp("SR.VendorID", Trim(arrParamString(82)))
            strSql &= FrontObject.GetMultiSelectionHelp("SR.VenMerchID", Trim(arrParamString(86)))
            strSql &= FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(87)), "SR.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
                " Where aAddr.AssoID = SR.VendorID And aAddr.AddrType = '01' ##WHERE## )")
            strSql &= FrontObject.GetMultiSelectionHelp("aAddr.ZoneID", Trim(arrParamString(88)), "SR.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
                " Where aAddr.AssoID = SR.VendorID And aAddr.AddrType = '01' ##WHERE## )")

            ' Product Category
            strSql &= FrontObject.GetMultiSelectionHelp("gdSC.chrVal1", Trim(arrParamString(89)), "SR.ItemID in (Select itm.pRowID From ItemMst itm " & _
                " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
                " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
                " Where itm.pRowID = SR.ItemID  ##WHERE## )")

            ' Product Sub - Category
            strSql &= FrontObject.GetMultiSelectionHelp("gdSC.pGenRowID", Trim(arrParamString(90)), "SR.ItemID in (Select itm.pRowID From ItemMst itm " & _
                " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
                " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
                " Where itm.pRowID = SR.ItemID  ##WHERE## )")

            ' Product
            strSql &= FrontObject.GetMultiSelectionHelp("itm.ProdID", Trim(arrParamString(91)), "SR.ItemID in (Select itm.pRowID From ItemMst itm " & _
                " Where itm.pRowID = SR.ItemID  ##WHERE## )")


            ' Team; MR; QR; LR; QPA
            strSql &= FrontObject.GetMultiSelectionHelp("SR.TeamID", Trim(arrParamString(92)))
            strSql &= FrontObject.GetMultiSelectionHelp("SR.MRTeam", Trim(arrParamString(93)))
            strSql &= FrontObject.GetMultiSelectionHelp("SR.QRID", Trim(arrParamString(94)))
            strSql &= FrontObject.GetMultiSelectionHelp("SR.LRID", Trim(arrParamString(95)))
            strSql &= FrontObject.GetMultiSelectionHelp("SR.QPAID", Trim(arrParamString(96)))

            ' Season; Currency; Price Term
            strSql &= FrontObject.GetMultiSelectionHelp("SR.SeasonID", Trim(arrParamString(97)))
            strSql &= FrontObject.GetMultiSelectionHelp("SR.CurrencyID", Trim(arrParamString(98)))
            strSql &= FrontObject.GetMultiSelectionHelp("SR.PriceTermID", Trim(arrParamString(99)))

            ' Theme
            strSql &= FrontObject.GetMultiSelectionHelp("SR.ThemeID", Trim(arrParamString(100)))

            ' PO Season
            strSql &= FrontObject.GetMultiSelectionHelp("SR.POSeasonID", Trim(arrParamString(101)))
            ' -- End - Selection Criteria ----------------------------
            ' == End - Advance Search ======================================================================

            strSql = "select tbl.* from (" & strSql & ") tbl Where tbl.TeamMode >= 0 " & _
                " Order By tbl.pRowID Desc "
            ' --------------------------------------------------------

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
        Private Function GetActivities(Optional ByVal strPOItemDtlRowID As String = "") As DataTable
            Dim strSql As String
            If intActivityColumns > 0 Then
                strSql = "Select GenMst.pGenRowID As ActivityID, GenMst.MainDescr As ActivityDescr, " & _
                   " Min(SmplTnA.EstimatedDt) As EstimatedDt, Max(SmplTnA.ActualDt) As ActualDt " & _
                   " From GenMst " & _
                   " Inner Join PoTrackingConfig Conf on Conf.RepID = '047' And Conf.ColumnNo = GenMst.pGenRowID " & _
                   "           And Conf.UserID = '" & CommonFxn.User.ID & "' " & _
                   " Left Join SmplTnA on SmplTnA.ActivityID = GenMst.pGenRowID " & _
                   "        And SmplTnA.SRID = '" & IIf(Trim(strPOItemDtlRowID) = "", "##NONE##", strPOItemDtlRowID) & "' " & _
                   " Where GenMst.GenID = '047' " & _
                   " Group by Conf.SeqNo, GenMst.pGenRowID, GenMst.MainDescr " & _
                   " Order by Conf.SeqNo, GenMst.pGenRowID "
            Else
                strSql = "Select GenMst.pGenRowID As ActivityID, GenMst.MainDescr As ActivityDescr, " & _
                    " Min(SmplTnA.EstimatedDt) As EstimatedDt, Max(SmplTnA.ActualDt) As ActualDt " & _
                    " From GenMst " & _
                    " Left Join SmplTnA on SmplTnA.ActivityID = GenMst.pGenRowID " & _
                    "        And SmplTnA.SRID = '" & IIf(Trim(strPOItemDtlRowID) = "", "##NONE##", strPOItemDtlRowID) & "' " & _
                    " Where GenMst.GenID = '047' And GenMst.numVal2 = 1 and GenMst.recEnable = 1 /* And GenMst.pGenRowID Like 'SYS%' */ " & _
                    " Group by GenMst.pGenRowID, GenMst.MainDescr " & _
                    " Order by GenMst.pGenRowID "
            End If
            Dataset = CommonFxn.GetData(strSql)
            Return Dataset.Tables(0)
        End Function
        Private Function GetTechSpecs(Optional ByVal strpRowID As String = "") As DataTable
            Dim strQry As String
            strQry = " Select Sys.MainDescr, Sys.MainID As TemplateTypeID, " & _
                " IsNull(SRT.pRowID,'') As pRowID, IsNulL(SRT.ExtractDescr,'') As ExtractDescr, " & _
                " IsNull(SRT.IsDefault,0) As IsDefault, SRT.recApproveDt, " & _
                " IsNulL(SRT.FileName,'') As FileName, ISNull(SRT.FileExt,'') As FileExt, " & _
                " ISNULL((Select Top 1 ft.FileIcon From FileTypes ft Where ft.FileExtn = Upper(SRT.FileExt)),'') As FileIcon " & _
                " From SysData22 Sys " & _
                " Left join SampleRqstTechSpecs SRT on SRT.SRID = '" & IIf(Trim(strpRowID) = "", "##NONE##", strpRowID) & "' " & _
                "           And SRT.TemplateTypeID = Sys.MainID " & _
                " " & IIf(intTechColumns > 0, " Inner ", " Left ") & " Join PoTrackingConfig Conf " & _
                "           On Conf.RepID = '050' And Conf.ColumnNo = Sys.MainID " & _
                "           And Conf.UserID = '" & CommonFxn.User.ID & "' " & _
                " Where Sys.GenID = '12' " & _
                " Order By ISNULL(Conf.SeqNo,0), Sys.MainID "
            Dataset = CommonFxn.GetData(strQry)
            GetTechSpecs = Dataset.Tables(0)
        End Function
#End Region

#Region " Fill Data "
        Public Sub FillGrid()
            If IsNothing(dtDtl) Then Exit Sub
            If dtDtl.Rows.Count < 1 Then Exit Sub

            If CommonFxn.User.UserPreferences.Item("SRView") = 1 And Trim(strRefID) = "" And Trim(strItemID) = "" Then       ' Hierarchial View
                FillGridTree()
            Else                                                            ' Classic View
                FillGridList()
            End If
        End Sub
#End Region

#Region " Classic View "
        Private Sub FillGridList()

            Dim j, intAct, intColCount, intColumnCount, intAllCommentCount, intUnreadCommentCount, iCheckbox As Integer
            Dim strValue, strValue1, strValue2, strAnchorEntry, strErrorInRelation, strStatusValue, strShowNoShowValue, strToolTip As String
            Dim blnSeason, blnTheme As Boolean
            Dim dtActivity, dtTechSpecsCols, dtTechSpecs As DataTable
            Dim drTechSpec() As DataRow

            Dim intExShowLogistic, intExShowPrice, intExShowTechSpec As FrontCommon.FormContentShow
            Try
                iCheckbox = 0
                intExShowLogistic = FrontObject.GetFormConfig(dtFormConfig, "LogisticDetails")
                intExShowPrice = FrontObject.GetFormConfig(dtFormConfig, "PriceQuote")
                intExShowTechSpec = FrontObject.GetFormConfig(dtFormConfig, "TechncalSpecification")

                intActivityColumns = FrontObject.RetrieveInfo("POTrackingConfig", "RepID = '047' And UserID = '" & CommonFxn.User.ID & "'", "ISNULL(COUNT(*),0)")
                dtActivity = GetActivities()
                intTechColumns = FrontObject.RetrieveInfo("POTrackingConfig", "RepID = '050' And UserID = '" & CommonFxn.User.ID & "'", "ISNULL(COUNT(*),0)")
                dtTechSpecsCols = GetTechSpecs()

                blnSeason = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~05")) > 0
                blnTheme = dtDtl.Select("ISNULL(ThemeDescr,'') <> ''").Length > 0

                Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
                ' ---------------- Heading -----------------------------------------------------------------
                ' Row 1
                intColumnCount = 0
                Response.Write("<tr class='silver  Bold SmallCaps'>")

                ' Sampling
                intColCount = (5 + IIf(Trim(strRefID) = "", 1, 0) + IIf(blnSeason, 1, 0)) : intColumnCount += intColCount
                Response.Write("<td colspan='" & intColCount & "' rowspan='2' nowrap align='center' valign='middle' class='BorderRightWhite XXSmall'>")
                Response.Write("<input type='hidden' name='hdPORowID' id='hdPORowID' value=''>")
                Response.Write("<input type='hidden' name='hdPOTeamMode' id='hdPOTeamMode' value=''>")
                Response.Write("Sampling</td>")

                '' Team
                intColCount = IIf(intSRMode = 0 And IsDesignerApplicable, 4, IIf(intSRMode = 0, 3, 9)) : intColumnCount += intColCount
                Response.Write("<td colspan='" & intColCount & "' nowrap align='center' valign='middle' class='BorderRightWhite BorderBottomWhite XXSmall'>Team</td>")

                '' Item
                intColCount = (5 + IIf(intSRMode = 0, 2, 0) + IIf(blnTheme, 1, 0)) : intColumnCount += intColCount
                Response.Write("<td colspan='" & intColCount & "' nowrap align='center' valign='middle' class='BorderRightWhite BorderBottomWhite XXSmall'>Item</td>")

                If intSRMode = 0 Then

                    '' Logistics
                    intColCount = 4 : intColumnCount += intColCount
                    strShowNoShowValue = "name='exHdrLogisticDetails' id='exHdrLogisticDetails' style='display: " & IIf(intExShowLogistic = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                    Response.Write("<td " & strShowNoShowValue & " width='1%' onclick='javascript:CloseTree(" & Chr(34) & "LogisticDetails" & Chr(34) & ")' " & _
                        " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                        " class='BorderBottomWhite AncHomePage'>&nbsp;x&nbsp;</td>")
                    Response.Write("<td " & strShowNoShowValue & " nowrap colspan='" & (intColCount - 1) & "' align='center' valign='middle' " _
                        & " class='BorderRightWhite BorderBottomWhite XXSmall'>Logistics</td>")

                    '' Price
                    intColCount = 4 : intColumnCount += intColCount
                    strShowNoShowValue = "name='exHdrPriceQuote' id='exHdrPriceQuote' style='display: " & IIf(intExShowPrice = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                    Response.Write("<td " & strShowNoShowValue & " width='1%' onclick='javascript:CloseTree(" & Chr(34) & "PriceQuote" & Chr(34) & ")' " & _
                        " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                        " class='BorderBottomWhite AncHomePage'>&nbsp;x&nbsp;</td>")
                    Response.Write("<td " & strShowNoShowValue & " nowrap colspan='" & (intColCount - 1) & "' align='center' valign='middle' class='BorderRightWhite BorderBottomWhite XXSmall'>")
                    Response.Write("Price</td>")
                End If

                '' Dates
                intColCount = 2 : intColumnCount += intColCount
                Response.Write("<td colspan='" & intColCount & "' nowrap align='center' valign='middle' class='BorderRightWhite BorderBottomWhite XXSmall'>Dates</td>")

                If intSRMode = 0 Then

                    '' Technical Specifications
                    intColCount = (dtTechSpecsCols.Rows.Count * 2) : intColumnCount += intColCount
                    strShowNoShowValue = "name='exHdrTechncalSpecification' id='exHdrTechncalSpecification' style='display: " & IIf(intExShowTechSpec = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                    Response.Write("<td " & strShowNoShowValue & " colspan='" & intColCount & "' align='center' valign='middle' class='BorderRightWhite BorderBottomWhite'>")
                    Response.Write("<a class='AncHomePage' href='javascript:AddActivity(" & Chr(34) & "050" & Chr(34) & ")'>Technical Specifications</a></td>")

                    '' T & A
                    intColCount = dtActivity.Rows.Count : intColumnCount += intColCount
                    If dtActivity.Rows.Count > 0 Then
                        Response.Write("<td colspan='" & intColCount & "' align='center' valign='middle' class='XXSmall BorderRightWhite BorderBottomWhite'>")
                        Response.Write("<a class='AncHomePage' href='javascript:AddActivity(" & Chr(34) & "047" & Chr(34) & ")'>T &amp; A</a></td>")
                    End If

                    If blnDelete Then
                        intColCount = 1 : intColumnCount += intColCount
                        Response.Write("<td colspan='" & intColCount & "' rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Select")
                        Response.Write("<br /><input type='checkbox' id='chkSelectAll' name='chkSelectAll' value='1' onclick=SetArrayNValueByID('chkSelect','chk',this.checked,'hdCheckBoxCount',true) />")
                        Response.Write("</td>")
                    End If

                End If
                Response.Write("</tr>")

                ' Row 2
                Response.Write("<tr class='silver Bold'>")

                If intSRMode = 2 Then
                    ' Customer
                    Response.Write("<td nowrap align='center' valign='middle' class='BorderRightWhite XXSmall'>")
                    Response.Write("<input type='text' name='txtCustomerDescr' id='txtCustomerDescr' value='' readOnly style='height: 0px; width: 0px'>")
                    Response.Write("<input type='hidden' name='hdCustomerID' id='hdCustomerID' value=''>")
                    Response.Write("Customer</td>")

                    ' Vendor
                    Response.Write("<td nowrap align='center' valign='middle' class='BorderRightWhite XXSmall'>")
                    Response.Write("<input type='text' name='txtVendorDescr' id='txtVendorDescr' value='' readOnly style='height: 0px; width: 0px'>")
                    Response.Write("<input type='hidden' name='hdVendorID' id='hdVendorID' value=''>")
                    Response.Write("Vendor</td>")

                    ' Team
                    Response.Write("<td nowrap align='center' valign='middle' class='BorderRightWhite XXSmall'>")
                    Response.Write("<input type='text' name='txtTeamDescr' id='txtTeamDescr' value='' readOnly style='height: 0px; width: 0px'/>")
                    Response.Write("<input type='hidden' name='hdTeamID' id='hdTeamID' value='' />")
                    Response.Write("<input type='hidden' name='hdTeamID1' id='hdTeamID1' value='' />")
                    Response.Write("<input type='text' name='txtTeamDescr1' id='txtTeamDescr1' value='' style='height: 0px; width: 0px' onfocus='javascript:SetALLTeamDescr()'>")
                    If intMode > 0 Then
                        Response.Write("<a class='AncHomePage XXSmall' href='javascript:OpenHelp(350," & Chr(34) & "txtTeamDescr1" & Chr(34) & "," & Chr(34) & "hdTeamID1" & Chr(34) & ",0)'>")
                    End If
                    Response.Write("" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "</a></td>")

                    ' Coordinator
                    Response.Write("<td nowrap align='center' valign='middle' class='BorderRightWhite XXSmall'>")
                    Response.Write("<input type='text' name='txtCoordinator' id='txtCoordinator' value='' readOnly style='height: 0px; width: 0px'>")
                    Response.Write("" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")) & "</td>")

                    ' MR
                    Response.Write("<td nowrap align='center' valign='middle' class='BorderRightWhite XXSmall'>")
                    Response.Write("<input type='text' name='txtMRTeamDescr' id='txtMRTeamDescr' value='' readOnly style='height: 0px; width: 0px'>")
                    Response.Write("<input type='hidden' name='hdMRTeamID' id='hdMRTeamID' value=''>")
                    Response.Write("<input type='hidden' name='hdMRTeamID1' id='hdMRTeamID1' value=''>")
                    Response.Write("<input type='text' name='txtMRTeamDescr1' id='txtMRTeamDescr1' value='' style='height: 0px; width: 0px' onfocus='javascript:SetALLSubTeamDescr(txtMRTeamDescr, txtMRTeamDescr1, hdMRTeamID, hdMRTeamID1)'>")
                    If intMode > 0 Then
                        Response.Write("<a class='AncHomePage XXSmall' href='javascript:OpenHelp(248," & Chr(34) & "txtMRTeamDescr1" & Chr(34) & "," & Chr(34) & "hdMRTeamID1" & Chr(34) & ",0)'>")
                    End If
                    Response.Write("MR</a></td>")

                    If IsDesignerApplicable Then
                        ' Designer
                        Response.Write("<td nowrap align='center' valign='middle' class='BorderRightWhite XXSmall'>")
                        Response.Write("<input type='text' name='txtDesignerDescr' id='txtDesignerDescr' value='' readOnly style='height: 0px; width: 0px' />")
                        Response.Write("<input type='hidden' name='hdDesignerID' id='hdDesignerID' value=''>")
                        Response.Write("<input type='hidden' name='hdDesignerID1' id='hdDesignerID1' value=''>")
                        Response.Write("<input type='text' name='txtDesignerDescr1' id='txtDesignerDescr1' value='' style='height: 0px; width: 0px' onfocus='javascript:SetALLSubTeamDescr(txtDesignerDescr, txtDesignerDescr1, hdDesignerID, hdDesignerID1)'>")
                        If intMode > 0 Then
                            Response.Write("<a class='AncHomePage XXSmall' href='javascript:OpenHelp(" & IIf(Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~13~11")) = 2, "348", "351") & "," & Chr(34) & "txtDesignerDescr1" & Chr(34) & "," & Chr(34) & "hdDesignerID1" & Chr(34) & ",0)'>")
                        End If
                        Response.Write("Designer</a></td>")
                    End If

                    ' QR
                    Response.Write("<td nowrap align='center' valign='middle' class='BorderRightWhite XXSmall'>")
                    Response.Write("<input type='text' name='txtQRTeamDescr' id='txtQRTeamDescr' value='' readOnly style='height: 0px; width: 0px'>")
                    Response.Write("<input type='hidden' name='hdQRTeamID' id='hdQRTeamID' value=''>")
                    Response.Write("<input type='hidden' name='hdQRTeamID1' id='hdQRTeamID1' value=''>")
                    Response.Write("<input type='text' name='txtQRTeamDescr1' id='txtQRTeamDescr1' value='' style='height: 0px; width: 0px' onfocus='javascript:SetALLSubTeamDescr(txtQRTeamDescr, txtQRTeamDescr1, hdQRTeamID, hdQRTeamID1)'>")
                    If intMode > 0 Then
                        Response.Write("<a class='AncHomePage XXSmall' href='javascript:OpenHelp(249," & Chr(34) & "txtQRTeamDescr1" & Chr(34) & "," & Chr(34) & "hdQRTeamID1" & Chr(34) & ",0)'>")
                    End If
                    Response.Write("QR</a></td>")

                    ' LR
                    Response.Write("<td nowrap align='center' valign='middle' class='BorderRightWhite XXSmall'>")
                    Response.Write("<input type='text' name='txtLRTeamDescr' id='txtLRTeamDescr' value='' readOnly style='height: 0px; width: 0px'>")
                    Response.Write("<input type='hidden' name='hdLRTeamID' id='hdLRTeamID' value=''>")
                    Response.Write("<input type='hidden' name='hdLRTeamID1' id='hdLRTeamID1' value=''>")
                    Response.Write("<input type='text' name='txtLRTeamDescr1' id='txtLRTeamDescr1' value='' style='height: 0px; width: 0px' onfocus='javascript:SetALLSubTeamDescr(txtLRTeamDescr, txtLRTeamDescr1, hdLRTeamID, hdLRTeamID1)'>")
                    If intMode > 0 Then
                        Response.Write("<a class='AncHomePage XXSmall' href='javascript:OpenHelp(250," & Chr(34) & "txtLRTeamDescr1" & Chr(34) & "," & Chr(34) & "hdLRTeamID1" & Chr(34) & ",0)'>")
                    End If
                    Response.Write("LR<a/></td>")

                    ' QPA
                    Response.Write("<td nowrap align='center' valign='middle' class='BorderRightWhite XXSmall'>")
                    Response.Write("<input type='text' name='txtQPATeamDescr' id='txtQPATeamDescr' value='' readOnly style='height: 0px; width: 0px'>")
                    Response.Write("<input type='hidden' name='hdQPATeamID' id='hdQPATeamID' value=''>")
                    Response.Write("<input type='hidden' name='hdQPATeamID1' id='hdQPATeamID1' value=''>")
                    Response.Write("<input type='text' name='txtQPATeamDescr1' id='txtQPATeamDescr1' value='' style='height: 0px; width: 0px' onfocus='javascript:SetALLSubTeamDescr(txtQPATeamDescr, txtQPATeamDescr1, hdQPATeamID, hdQPATeamID1)'>")
                    If intMode > 0 Then
                        Response.Write("<a class='AncHomePage XXSmall' href='javascript:OpenHelp(251," & Chr(34) & "txtQPATeamDescr1" & Chr(34) & "," & Chr(34) & "hdQPATeamID1" & Chr(34) & ",0)'>")
                    End If
                    Response.Write("QPA</a></td>")

                Else
                    Response.Write("<td nowrap align='center' valign='middle' class='BorderRightWhite XXSmall'>Customer</td>")
                    Response.Write("<td nowrap align='center' valign='middle' class='BorderRightWhite XXSmall'>Vendor</td>")
                    Response.Write("<td nowrap align='center' valign='middle' class='BorderRightWhite XXSmall'>M R</td>")
                    If IsDesignerApplicable Then
                        Response.Write("<td nowrap align='center' valign='middle' class='BorderRightWhite XXSmall'>Designer</td>")
                    End If

                End If

                If intSRMode = 0 Then Response.Write("<td nowrap align='center' valign='middle' class='BorderRightWhite XXSmall'>Image</td>")

                If blnTheme Then Response.Write("<td align='center' valign='middle' class='BorderRightWhite XXSmall'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & " </td>")
                Response.Write("<td align='center' valign='middle' class='BorderRightWhite XXSmall'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~17")) & " </td>")
                Response.Write("<td nowrap align='center' valign='middle' class='BorderRightWhite XXSmall'>Item Code</td>")
                Response.Write("<td nowrap align='center' valign='middle' class='BorderRightWhite XXSmall'>Description</td>")
                Response.Write("<td nowrap align='center' valign='middle' class='BorderRightWhite XXSmall'>Color</td>")
                Response.Write("<td nowrap align='center' valign='middle' class='BorderRightWhite XXSmall'>Size</td>")

                If intSRMode = 0 Then
                    Response.Write("<td nowrap align='center' valign='middle' class='BorderRightWhite XXSmall'>Quantity</td>")

                    strShowNoShowValue = "name='exHdrLogisticDetails' id='exHdrLogisticDetails' style='display: " & IIf(intExShowLogistic = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                    Response.Write("<td " & strShowNoShowValue & " nowrap colspan='2' align='center' valign='middle' class='BorderRightWhite XXSmall'>CBM</td>")
                    Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='BorderRightWhite XXSmall'>Weight</td>")
                    Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='BorderRightWhite XXSmall'>Dimension</td>")

                    strShowNoShowValue = "name='exHdrPriceQuote' id='exHdrPriceQuote' style='display: " & IIf(intExShowPrice = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                    Response.Write("<td " & strShowNoShowValue & " nowrap colspan='2' align='center' valign='middle' class='BorderRightWhite XXSmall'>Target Price</td>")
                    Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='BorderRightWhite XXSmall'>Quoted Price</td>")
                    Response.Write("<td " & strShowNoShowValue & " nowrap align='center' valign='middle' class='BorderRightWhite XXSmall'>Qty Slab</td>")
                End If

                Response.Write("<td align='center' valign='middle' class='BorderRightWhite XXSmall'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~21")) & "</td>")
                Response.Write("<td align='center' valign='middle' class='BorderRightWhite XXSmall'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~22")) & "</td>")

                If intSRMode = 0 Then
                    strShowNoShowValue = "name='exHdrTechncalSpecification' id='exHdrTechncalSpecification' style='display: " & IIf(intExShowTechSpec = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                    For intAct = 0 To dtTechSpecsCols.Rows.Count - 1
                        Response.Write("<td " & strShowNoShowValue & " align='center' colspan='2' valign='middle' class='BorderRightWhite XXSmall'>" & dtTechSpecsCols.Rows(intAct).Item("MainDescr") & "</td>")
                    Next
                    For intAct = 0 To dtActivity.Rows.Count - 1
                        Response.Write("<td align='center' valign='middle' class='BorderRightWhite XXSmall'>" & dtActivity.Rows(intAct).Item("ActivityDescr") & "</td>")
                    Next
                End If
                Response.Write("</tr>")
                ' ------------------------------------------------------------------------------------------

                '----------------------------- Columns Value -----------------------------------------------
                strErrorInRelation = ""
                Dim intStartRow As Integer
                intStartRow = (intSelectedPage * intPageSize)
                For j = intStartRow To dtDtl.Rows.Count - 1
                    If j >= ((intSelectedPage + 1) * intPageSize) Then Exit For
                    strAnchorEntry = "javascript:CallForm(" & Chr(34) & "SRE" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," & Chr(34) & Chr(34) & ")"
                    If intSRMode = 2 Then
                        strErrorInRelation = CheckTeamRelation(dtDtl.Rows(j).Item("TeamID"), dtDtl.Rows(j).Item("MRTeam"), dtDtl.Rows(j).Item("LRID"), dtDtl.Rows(j).Item("QRID"), dtDtl.Rows(j).Item("QPAID"), dtDtl.Rows(j).Item("CustomerID"), dtDtl.Rows(j).Item("VendorID"), dtDtl.Rows(j).Item("DesignerID"))
                    End If

                    Response.Write("<tr>")

                    ' Status Icon
                    strStatusValue = IIf(dtDtl.Rows(j).Item("Status") = "65", FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CrossBlue), _
                                         IIf(dtDtl.Rows(j).Item("Status") = "50", FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CloseBlue), _
                                             IIf(dtDtl.Rows(j).Item("Status") = "20", FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.Ready), FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.OpenBlue))))
                    strToolTip = ""
                    If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 And Trim(dtDtl.Rows(j).Item("SRCancelReasonDescr")) <> "" Then
                        strToolTip = "title='header=[" & IIf(dtDtl.Rows(j).Item("Status") = "65", "Cancelled", "Re-continued") & "]" _
                        & " body=[On: " & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("recStatusDt"), intDtFormat, True) & "" _
                        & "<br />As: " & Replace(Trim(dtDtl.Rows(j).Item("SRCancelReasonDescr")), "'", "&#039;") & "]'"
                    End If
                    Response.Write("<td align='center' valign='top' class='BorderRight BorderBottom XXSmall'>&nbsp;")
                    Response.Write("&nbsp;<img src='" & strStatusValue & "' />")
                    Response.Write("&nbsp;</td>")
                    '---------------------------------------------------------------------------------------

                    ' Comments
                    strValue = "javascript:CallForm(" & Chr(34) & "COM" & Chr(34) & "," _
                        & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," _
                        & Chr(34) & "SR " & FrontObject.removeZeros(dtDtl.Rows(j).Item("pRowID"), 3) & " - " _
                                    & FrontObject.removeZeros(dtDtl.Rows(j).Item("ItemNo"), 2) _
                        & Chr(34) & ")"
                    intAllCommentCount = 0 : intUnreadCommentCount = 0
                    strValue1 = POFxn.GetCommentIcon("61", Trim(dtDtl.Rows(j).Item("pRowID")), intAllCommentCount, intUnreadCommentCount, CommonFxn.User.ID)
                    strValue2 = IIf(intAllCommentCount < 1, "", IIf(intUnreadCommentCount < 1, "", Format(intUnreadCommentCount, "#") & " of ") & Format(intAllCommentCount, "#") & " ") & "Comments"
                    Response.Write("<td align='center' valign='top' class='BorderRight BorderBottom XXSmall'>&nbsp;")
                    Response.Write("<img style='cursor: pointer' alt='" & strValue2 & "' src='" & strValue1 & "' onclick='" & strValue & "' />")
                    Response.Write("&nbsp;</td>")

                    ' Enclosures
                    Response.Write("<td align='center' valign='top' class='BorderRight BorderBottom XXSmall'>&nbsp;")
                    strValue = "javascript:CallForm(" & Chr(34) & "ENCL" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," & Chr(34) & "SR " & FrontObject.removeZeros(dtDtl.Rows(j).Item("pRowID"), 3) & " - " & FrontObject.removeZeros(dtDtl.Rows(j).Item("ItemNo"), 2) & Chr(34) & ")"
                    strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/"
                    If dtDtl.Rows(j).Item("EnclCount") > 0 Then
                        strValue1 &= "icon_saveall.gif"
                    Else
                        strValue1 &= "icon_saveallempty.gif"
                    End If
                    Response.Write("<IMG style='CURSOR: pointer' alt='" & Format(dtDtl.Rows(j).Item("EnclCount"), "0") & " Enclosure(s)' src='" & strValue1 & "' onclick='" & strValue & "'>")
                    Response.Write("&nbsp;</td>")

                    ' History
                    If Trim(strRefID) = "" Then
                        Response.Write("<td align='center' valign='top' class='BorderRight BorderBottom XXSmall'>&nbsp;")
                        strValue = "javascript:CallForm(" & Chr(34) & "HIS" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," & Chr(34) & Chr(34) & ")"
                        strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/icon_wwwfolder.gif"
                        Response.Write("<IMG style='CURSOR: pointer' alt='Sampling History' src='" & strValue1 & "' onclick='" & strValue & "'>")
                        Response.Write("&nbsp;</td>")
                    End If

                    ' Link to Partners' site
                    Response.Write("<td align='center' valign='top' class='BorderRight BorderBottom XXSmall'>&nbsp;")
                    strValue = ""
                    If Trim(dtDtl.Rows(j).Item("CustRefNo")) <> "" Then
                        strValue = FrontObject.GetPartnersURL("02", Trim(dtDtl.Rows(j).Item("CustomerID")), Trim(dtDtl.Rows(j).Item("VendorID")))
                    End If
                    If strValue <> "" Then
                        strValue = Replace(Replace(strValue, "##NO##", Trim(dtDtl.Rows(j).Item("CustRefNo"))), "'", "&#039;")
                        strValue = "javascript:CallForm(" & Chr(34) & "WEBLINK" & Chr(34) & "," & Chr(34) & Trim(strValue) & Chr(34) & ")"
                        strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/wlink.gif"
                        Response.Write("<IMG style='CURSOR: pointer' alt='Open Web SR' src='" & strValue1 & "' onclick='" & strValue & "'>")
                    End If
                    Response.Write("&nbsp;</td>")

                    ' SR No
                    Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
                    Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & FrontObject.removeZeros(dtDtl.Rows(j).Item("pRowID"), 3) & "</a>")
                    Response.Write("<input type='hidden' name='hdPORowID' id='hdPORowID' value='" & Trim(dtDtl.Rows(j).Item("pRowID")) & "'>")
                    Response.Write("<input type='hidden' name='hdPOTeamMode' id='hdPOTeamMode' value='" & Trim(dtDtl.Rows(j).Item("TeamMode")) & "'>")
                    Response.Write("&nbsp;</td>")

                    ' Season
                    If blnSeason Then
                        Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
                        Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & Trim(dtDtl.Rows(j).Item("Season")) & "</a>")
                        Response.Write("&nbsp;</td>")
                    End If

                    If intSRMode = 2 Then
                        ' Customer
                        Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
                        Response.Write("<input type='text' name='txtCustomerDescr' id='txtCustomerDescr' value='" & Replace(Trim(dtDtl.Rows(j).Item("Customer")), "'", "&#39;") & "' readOnly class='InputNoBorder XXSmall' style='Width:80px; " & IIf(Val(Mid(strErrorInRelation, 5, 1)) = 1, "color: red;", "") & " cursor: pointer' onclick='javascript:CallForm(" & Chr(34) & "CUS" & Chr(34) & ",hdCustomerID[" & (j + 1) & "].value," & Chr(34) & Chr(34) & ")' />")
                        Response.Write("<input type='hidden' name='hdCustomerID' id='hdCustomerID' value='" & Trim(dtDtl.Rows(j).Item("CustomerID")) & "'>")
                        Response.Write("&nbsp;</td>")

                        ' Vendor
                        Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
                        Response.Write("<input type='text' name='txtVendorDescr' id='txtVendorDescr' value='" & Replace(Trim(dtDtl.Rows(j).Item("Vendor")), "'", "&#39;") & "' readOnly class='InputNoBorder XXSmall' style='Width:80px; " & IIf(Val(Mid(strErrorInRelation, 6, 1)) = 1, "color: red;", "") & " cursor: pointer' onclick='javascript:CallForm(" & Chr(34) & "VEN" & Chr(34) & ",hdVendorID[" & (j + 1) & "].value," & Chr(34) & Chr(34) & ")' />")
                        Response.Write("<input type='hidden' name='hdVendorID' id='hdVendorID' value='" & Trim(dtDtl.Rows(j).Item("VendorID")) & "'>")
                        Response.Write("&nbsp;</td>")

                        ' Team
                        Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom yellow'>")
                        Response.Write("<input type='text' name='txtTeamDescr' id='txtTeamDescr' value='" & Replace(Trim(dtDtl.Rows(j).Item("TeamDescr")), "'", "&#39;") & "' readOnly class='InputNoBorder yellow XXSmall' style='Width:120px; cursor: pointer' onclick='javascript:CallForm(" & Chr(34) & "TEM" & Chr(34) & ",hdTeamID1[" & (j + 1) & "].value," & Chr(34) & Chr(34) & ")' />")
                        Response.Write("<input type='hidden' name='hdTeamID' id='hdTeamID' value='" & Trim(dtDtl.Rows(j).Item("TeamID")) & "'>")
                        Response.Write("<input type='hidden' name='hdTeamID1' id='hdTeamID1' value='" & Trim(dtDtl.Rows(j).Item("TeamID")) & "'>")
                        Response.Write("<input type='text' name='txtTeamDescr1' id='txtTeamDescr1' value='' style='height: 0px; width: 0px' onfocus='javascript:SetTeamDescr(" & (j + 1) & ")'>")
                        If intMode > 0 And Val(dtDtl.Rows(j).Item("TeamMode")) = 0 Then
                            Response.Write("<IMG style='CURSOR: pointer'  alt='Select Team' onclick='javascript:OpenHelp(350," & Chr(34) & "txtTeamDescr1" & Chr(34) & "," & Chr(34) & "hdTeamID1" & Chr(34) & "," & (j + 1) & ")' src='../sysImages/file.gif' name='imgTeam' id='imgTeam' />")
                        End If
                        Response.Write("&nbsp;</td>")

                        ' Coordinator
                        Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom yellow'>")
                        Response.Write("<input type='text' name='txtCoordinator' id='txtCoordinator' value='" & Replace(Trim(dtDtl.Rows(j).Item("Coordinator")), "'", "&#39;") & "' readOnly class='InputNoBorder yellow XXSmall' style='Width:80px'>")
                        Response.Write("&nbsp;</td>")

                        ' MR
                        Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom yellow'>")
                        Response.Write("<input type='text' name='txtMRTeamDescr' id='txtMRTeamDescr' value='" & Replace(Trim(dtDtl.Rows(j).Item("MR")), "'", "&#39;") & "' readOnly class='InputNoBorder yellow XXSmall' style='Width:80px; " & IIf(Val(Mid(strErrorInRelation, 1, 1)) = 1, "color: red;", "") & " cursor: pointer' onclick='javascript:CallForm(" & Chr(34) & "MR" & Chr(34) & ",hdMRTeamID1[" & (j + 1) & "].value," & Chr(34) & "01" & Chr(34) & ")' />")
                        Response.Write("<input type='hidden' name='hdMRTeamID' id='hdMRTeamID' value='" & Trim(dtDtl.Rows(j).Item("MRTeam")) & "'>")
                        Response.Write("<input type='hidden' name='hdMRTeamID1' id='hdMRTeamID1' value='" & Trim(dtDtl.Rows(j).Item("MRTeam")) & "'>")
                        Response.Write("<input type='text' name='txtMRTeamDescr1' id='txtMRTeamDescr1' value='' style='height: 0px; width: 0px' onfocus='javascript:SetSubTeamDescr(txtMRTeamDescr, txtMRTeamDescr1, hdMRTeamID, hdMRTeamID1, " & (j + 1) & ")'>")
                        If intMode > 0 And Val(dtDtl.Rows(j).Item("TeamMode")) = 0 Then
                            Response.Write("<IMG style='CURSOR: pointer'  alt='Select MR Team' onclick='javascript:OpenHelp(248," & Chr(34) & "txtMRTeamDescr1" & Chr(34) & "," & Chr(34) & "hdMRTeamID1" & Chr(34) & "," & (j + 1) & ")' src='../sysImages/file.gif' name='imgTeam' id='imgTeam' />")
                        End If
                        Response.Write("&nbsp;</td>")

                        If IsDesignerApplicable Then
                            ' Designer
                            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom yellow'>")
                            Response.Write("<input type='text' name='txtDesignerDescr' id='txtDesignerDescr' value='" & Replace(Trim(dtDtl.Rows(j).Item("DesignerName")), "'", "&#39;") & "' readOnly class='InputNoBorder yellow XXSmall' style='Width:80px; " & IIf(Val(Mid(strErrorInRelation, 7, 1)) = 1, "color: red;", "") & "' />")
                            Response.Write("<input type='hidden' name='hdDesignerID' id='hdDesignerID' value='" & Trim(dtDtl.Rows(j).Item("DesignerID")) & "'>")
                            Response.Write("<input type='hidden' name='hdDesignerID1' id='hdDesignerID1' value='" & Trim(dtDtl.Rows(j).Item("DesignerID")) & "'>")
                            Response.Write("<input type='text' name='txtDesignerDescr1' id='txtDesignerDescr1' value='' style='height: 0px; width: 0px' onfocus='javascript:SetSubTeamDescr(txtDesignerDescr, txtDesignerDescr1, hdDesignerID, hdDesignerID1, " & (j + 1) & ")'>")
                            If intMode > 0 And Val(dtDtl.Rows(j).Item("TeamMode")) = 0 Then
                                Response.Write("<IMG style='CURSOR: pointer'  alt='Select Designer' onclick='javascript:OpenHelp(" & IIf(Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~13~11")) = 2, "348", "351") & "," & Chr(34) & "txtDesignerDescr1" & Chr(34) & "," & Chr(34) & "hdDesignerID1" & Chr(34) & "," & (j + 1) & ")' src='../sysImages/file.gif' name='imgTeam' id='imgTeam' />")
                            End If
                            Response.Write("&nbsp;</td>")
                        End If


                        ' QR
                        Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom yellow'>")
                        Response.Write("<input type='text' name='txtQRTeamDescr' id='txtQRTeamDescr' value='" & Replace(Trim(dtDtl.Rows(j).Item("QR")), "'", "&#39;") & "' readOnly class='InputNoBorder yellow XXSmall' style='Width:80px; " & IIf(Val(Mid(strErrorInRelation, 3, 1)) = 1, "color: red;", "") & " cursor: pointer' onclick='javascript:CallForm(" & Chr(34) & "MR" & Chr(34) & ",hdQRTeamID1[" & (j + 1) & "].value," & Chr(34) & "03" & Chr(34) & ")' />")
                        Response.Write("<input type='hidden' name='hdQRTeamID' id='hdQRTeamID' value='" & Trim(dtDtl.Rows(j).Item("QRID")) & "'>")
                        Response.Write("<input type='hidden' name='hdQRTeamID1' id='hdQRTeamID1' value='" & Trim(dtDtl.Rows(j).Item("QRID")) & "'>")
                        Response.Write("<input type='text' name='txtQRTeamDescr1' id='txtQRTeamDescr1' value='' style='height: 0px; width: 0px' onfocus='javascript:SetSubTeamDescr(txtQRTeamDescr, txtQRTeamDescr1, hdQRTeamID, hdQRTeamID1, " & (j + 1) & ")'>")
                        If intMode > 0 And Val(dtDtl.Rows(j).Item("TeamMode")) = 0 Then
                            Response.Write("<IMG style='CURSOR: pointer'  alt='Select QR Team' onclick='javascript:OpenHelp(249," & Chr(34) & "txtQRTeamDescr1" & Chr(34) & "," & Chr(34) & "hdQRTeamID1" & Chr(34) & "," & (j + 1) & ")' src='../sysImages/file.gif' name='imgTeam' id='imgTeam' />")
                        End If
                        Response.Write("&nbsp;</td>")

                        ' LR
                        Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom yellow'>")
                        Response.Write("<input type='text' name='txtLRTeamDescr' id='txtLRTeamDescr' value='" & Replace(Trim(dtDtl.Rows(j).Item("LR")), "'", "&#39;") & "' readOnly class='InputNoBorder yellow XXSmall' style='Width:80px; " & IIf(Val(Mid(strErrorInRelation, 2, 1)) = 1, "color: red;", "") & " cursor: pointer' onclick='javascript:CallForm(" & Chr(34) & "MR" & Chr(34) & ",hdLRTeamID1[" & (j + 1) & "].value," & Chr(34) & "02" & Chr(34) & ")' />")
                        Response.Write("<input type='hidden' name='hdLRTeamID' id='hdLRTeamID' value='" & Trim(dtDtl.Rows(j).Item("LRID")) & "'>")
                        Response.Write("<input type='hidden' name='hdLRTeamID1' id='hdLRTeamID1' value='" & Trim(dtDtl.Rows(j).Item("LRID")) & "'>")
                        Response.Write("<input type='text' name='txtLRTeamDescr1' id='txtLRTeamDescr1' value='' style='height: 0px; width: 0px' onfocus='javascript:SetSubTeamDescr(txtLRTeamDescr, txtLRTeamDescr1, hdLRTeamID, hdLRTeamID1, " & (j + 1) & ")'>")
                        If intMode > 0 And Val(dtDtl.Rows(j).Item("TeamMode")) = 0 Then
                            Response.Write("<IMG style='CURSOR: pointer' alt='Select LR Team' onclick='javascript:OpenHelp(250," & Chr(34) & "txtLRTeamDescr1" & Chr(34) & "," & Chr(34) & "hdLRTeamID1" & Chr(34) & "," & (j + 1) & ")' src='../sysImages/file.gif' name='imgTeam' id='imgTeam' />")
                        End If
                        Response.Write("&nbsp;</td>")

                        ' QPA
                        Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom yellow'>")
                        Response.Write("<input type='text' name='txtQPATeamDescr' id='txtQPATeamDescr' value='" & Replace(Trim(dtDtl.Rows(j).Item("QPA")), "'", "&#39;") & "' readOnly class='InputNoBorder yellow XXSmall' style='Width:80px; " & IIf(Val(Mid(strErrorInRelation, 4, 1)) = 1, "color: red;", "") & " cursor: pointer' onclick='javascript:CallForm(" & Chr(34) & "MR" & Chr(34) & ",hdQPATeamID1[" & (j + 1) & "].value," & Chr(34) & "04" & Chr(34) & ")' />")
                        Response.Write("<input type='hidden' name='hdQPATeamID' id='hdQPATeamID' value='" & Trim(dtDtl.Rows(j).Item("QPAID")) & "'>")
                        Response.Write("<input type='hidden' name='hdQPATeamID1' id='hdQPATeamID1' value='" & Trim(dtDtl.Rows(j).Item("QPAID")) & "'>")
                        Response.Write("<input type='text' name='txtQPATeamDescr1' id='txtQPATeamDescr1' value='' style='height: 0px; width: 0px' onfocus='javascript:SetSubTeamDescr(txtQPATeamDescr, txtQPATeamDescr1, hdQPATeamID, hdQPATeamID1, " & (j + 1) & ")'>")
                        If intMode > 0 And Val(dtDtl.Rows(j).Item("TeamMode")) = 0 Then
                            Response.Write("<IMG style='CURSOR: pointer'  alt='Select QPA Team' onclick='javascript:OpenHelp(251," & Chr(34) & "txtQPATeamDescr1" & Chr(34) & "," & Chr(34) & "hdQPATeamID1" & Chr(34) & "," & (j + 1) & ")' src='../sysImages/file.gif' name='imgTeam' id='imgTeam' />")
                        End If
                        Response.Write("&nbsp;</td>")

                    Else
                        ' Customer
                        Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
                        Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & Trim(dtDtl.Rows(j).Item("Customer")) & "</a>")
                        Response.Write("&nbsp;</td>")

                        ' Vendor
                        Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
                        Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & Trim(dtDtl.Rows(j).Item("Vendor")) & "</a>")
                        Response.Write("&nbsp;</td>")

                        ' Team MR
                        Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
                        Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & Trim(dtDtl.Rows(j).Item("MR")) & "</a>")
                        Response.Write("&nbsp;</td>")

                        If IsDesignerApplicable Then
                            ' Designer
                            Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
                            Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & Trim(dtDtl.Rows(j).Item("DesignerName")) & "</a>")
                            Response.Write("&nbsp;</td>")
                        End If

                    End If

                    If intSRMode = 0 Then

                        Response.Write("<td align='center' valign='top' class='BorderRight BorderBottom XXSmall'>")
                        'If Trim(dtDtl.Rows(j).Item("ImageRowID")) <> "" Then
                        If Trim(dtDtl.Rows(j).Item("ImageName")) <> "" Then
                            strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) _
                                       & "SRImage\" & Trim(dtDtl.Rows(j).Item("ImageName"))
                            strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                                 "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(strValue1, "/", "!~|") & _
                                 "&Width=120&Height=120"
                            Response.Write("<IMG style='cursor: pointer' onclick='" & strAnchorEntry & "' alt='View Image' src='" & strValue1 & "' >")
                        ElseIf Val(dtDtl.Rows(j).Item("Status")) = 0 And intMode > 0 Then

                            strValue1 = "SR No.~" & Trim(dtDtl.Rows(j).Item("pRowID"))
                            strValue1 &= "|Season~" & Trim(dtDtl.Rows(j).Item("Season"))
                            strValue1 &= "|Customer~" & Trim(dtDtl.Rows(j).Item("Customer"))
                            strValue1 &= "|Theme~" & Trim(dtDtl.Rows(j).Item("ThemeDescr"))
                            strValue1 &= "|Vendor~" & Trim(dtDtl.Rows(j).Item("Vendor"))
                            If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                                strValue1 &= "|Style No. ~" & Trim(dtDtl.Rows(j).Item("ItemNo"))
                            Else
                                strValue1 &= "|Style No. ~" & FrontObject.removeZeros(dtDtl.Rows(j).Item("ItemNo"), 2)
                            End If
                            If dtDtl.Rows(0).Item("ColorApplicable") = 1 And Trim(dtDtl.Rows(j).Item("ColorDescr")) <> "" Then strValue1 &= " - " & Trim(dtDtl.Rows(j).Item("ColorDescr"))
                            strValue1 &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~" & Trim(dtDtl.Rows(j).Item("TeamDescr"))
                            If InStr(Trim(dtDtl.Rows(j).Item("TeamDescr")), Trim(dtDtl.Rows(j).Item("Coordinator"))) < 1 Then strValue1 &= " - " & Trim(dtDtl.Rows(j).Item("Coordinator"))

                            strValue1 &= "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~22")) & "~" & Trim(dtDtl.Rows(j).Item("ItemBriefDescr"))
                            ' ---------------------------------------------

                            Response.Write("<a class='questions' href='javascript:Upload_SRImageEntry(" & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," & Chr(34) & FrontObject.FixURL(strValue1, False) & Chr(34) & ")'>Upload</a>")
                        Else
                            Response.Write("&nbsp;")
                        End If
                        Response.Write("</td>")
                    End If

                    ' Theme
                    If blnTheme Then
                        Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
                        Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & Trim(dtDtl.Rows(j).Item("ThemeDescr")) & "</a>")
                        Response.Write("&nbsp;</td>")
                    End If

                    ' Customer Ref
                    Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
                    Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & Trim(dtDtl.Rows(j).Item("CustRefNo")) & "</a>")
                    Response.Write("&nbsp;</td>")

                    '' Vendor Ref
                    Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
                    If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                        Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & Trim(dtDtl.Rows(j).Item("ItemNo")) & "</a>")
                    Else
                        Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & FrontObject.removeZeros(dtDtl.Rows(j).Item("ItemNo"), 2) & "</a>")
                    End If
                    Response.Write("&nbsp;</td>")

                    ' Item Description
                    Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom XXSmall'>")
                    Response.Write("<a class='questions XXSmall'  href='" & strAnchorEntry & "'>" & Replace(Replace(Trim(dtDtl.Rows(j).Item("ItemDescr")), Chr(10), ""), Chr(13), "<<br />") & "</a>")
                    Response.Write("&nbsp;</td>")

                    '' Color Description
                    Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
                    Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & Trim(dtDtl.Rows(j).Item("ColorDescr")) & "</a>")
                    Response.Write("&nbsp;</td>")

                    '' Size
                    Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
                    Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & Trim(dtDtl.Rows(j).Item("SizeDescr")) & "</a>")
                    Response.Write("&nbsp;</td>")

                    If intSRMode = 0 Then
                        ' Qty
                        Response.Write("<td align='right' valign='top' class='BorderRight BorderBottom XXSmall'>")
                        Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & Format(dtDtl.Rows(j).Item("SQty"), "###") & "</a>")
                        Response.Write("&nbsp;</td>")

                        strShowNoShowValue = "name='exHdrLogisticDetails' id='exHdrLogisticDetails' style='display: " & IIf(intExShowLogistic = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                        ' CBM
                        Response.Write("<td " & strShowNoShowValue & " colspan='2' align='right' valign='top' class='BorderRight BorderBottom XXSmall'>")
                        Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & Format(dtDtl.Rows(j).Item("ICBM"), "###.####") & "</a>")
                        Response.Write("&nbsp;</td>")

                        ' Wt
                        Response.Write("<td " & strShowNoShowValue & " align='right' valign='top' class='BorderRight BorderBottom XXSmall'>")
                        Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & Format(dtDtl.Rows(j).Item("IWt"), "###.###") & "</a>")
                        Response.Write("&nbsp;</td>")

                        ' Dimension
                        Response.Write("<td " & strShowNoShowValue & " align='left' valign='top' class='BorderRight BorderBottom XXSmall'>")
                        Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & Trim(dtDtl.Rows(j).Item("IDimension")) & " " & Trim(dtDtl.Rows(j).Item("MasterPType")) & "</a>")  'Pooja [23-Oct-2007] Added the MasterPtype 
                        Response.Write("&nbsp;</td>")

                        strShowNoShowValue = "name='exHdrPriceQuote' id='exHdrPriceQuote' style='display: " & IIf(intExShowPrice = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                        ' Target Price
                        Response.Write("<td " & strShowNoShowValue & " colspan='2' align='right' valign='top' class='BorderRight BorderBottom XXSmall'>")
                        Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & IIf(dtDtl.Rows(j).Item("RTargetCost") = 0, "", Trim(dtDtl.Rows(j).Item("CurrencyDescr")) & " " & Format(dtDtl.Rows(j).Item("RTargetCost"), "###.####")) & "</a>")  'Pooja [22-Oct-2007] added a check for RTargetCost if the value id there then Currency is shown otherwise Not
                        Response.Write("&nbsp;</td>")

                        ' Quoted Price
                        Response.Write("<td " & strShowNoShowValue & " align='right' valign='top' class='BorderRight BorderBottom XXSmall'>")
                        Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & Trim(dtDtl.Rows(j).Item("PriceTermDescr")) & " " & Trim(dtDtl.Rows(j).Item("CurrencyDescr")) & " " & Format(dtDtl.Rows(j).Item("RQuotedPrice"), "###.####") & "</a>")
                        Response.Write("&nbsp;</td>")

                        ' Qty Slab 
                        Response.Write("<td " & strShowNoShowValue & " align='right' valign='top' class='BorderRight BorderBottom XXSmall'>")
                        Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & Trim(dtDtl.Rows(j).Item("RQtyVolDescr")) & Format(dtDtl.Rows(j).Item("RQtyVolume"), "###") & "</a>")
                        Response.Write("&nbsp;</td>")
                    End If

                    ' Request Dt
                    Response.Write("<td nowrap align=Left valign=top class='BorderRight BorderBottom'>")
                    If Not IsDBNull(dtDtl.Rows(j).Item("RqstDT")) Then
                        Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("RqstDT"), 1, True, False) & "</a>")
                    End If
                    Response.Write("&nbsp;</td>")

                    ' Required by
                    Response.Write("<td nowrap align=Left valign=top class='BorderRight BorderBottom'>")
                    If Not IsDBNull(dtDtl.Rows(j).Item("ReqdDt")) Then
                        Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("ReqdDt"), 1, True, False) & "</a>")
                    End If
                    Response.Write("&nbsp;</td>")

                    If intSRMode = 0 Then
                        ' Technical Specs 
                        dtTechSpecs = GetTechSpecs(dtDtl.Rows(j).Item("pRowID"))
                        strShowNoShowValue = "name='exHdrTechncalSpecification' id='exHdrTechncalSpecification' style='display: " & IIf(intExShowTechSpec = FrontCommon.FormContentShow.NoShow, "none", "") & "' "
                        For intAct = 0 To dtTechSpecsCols.Rows.Count - 1
                            drTechSpec = dtTechSpecs.Select("TemplateTypeID = '" & dtTechSpecsCols.Rows(intAct).Item("TemplateTypeID") & "'", "IsDefault Desc, pRowID")

                            strValue = "" : strValue1 = "" : strValue2 = ""
                            If drTechSpec.Length > 0 Then
                                strValue1 = Trim(drTechSpec(0).Item("FileName"))
                                strValue2 = Trim(drTechSpec(0).Item("FileIcon"))
                            End If

                            Response.Write("<td " & strShowNoShowValue & "nowrap align='center' valign='top' class='BorderBottom'>")
                            If Trim(strValue1) <> "" Then
                                If Trim(strValue2) <> "" Then
                                    strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) & "images/" & Trim(strValue2)
                                Else
                                    strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/file.gif"
                                End If
                                strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Output/TechSpecs/" & Trim(strValue1)
                                Response.Write("<IMG style='CURSOR: pointer' alt='View Attachment' src='" & strValue & "' onclick='window.open(" & Chr(34) & strValue1 & Chr(34) & ")'>")
                            Else
                                Response.Write("&nbsp;")
                            End If
                            Response.Write("</td>")

                            strValue1 = "" : strValue2 = "questions"
                            If drTechSpec.Length > 0 Then
                                If Not IsDBNull(drTechSpec(0).Item("recApproveDt")) Then strValue2 = "Green"
                                If Trim(drTechSpec(0).Item("ExtractDescr")) <> "" Then
                                    strValue1 = Replace(Replace(drTechSpec(0).Item("ExtractDescr"), Chr(10), ""), Chr(13), "<<br />")
                                End If
                            End If
                            If Trim(strValue1) = "" And Val(dtDtl.Rows(j).Item("Status")) = 0 And intMode > 0 Then
                                strValue1 = "- None -"
                            End If
                            strValue = "javascript:CallForm(" & Chr(34) & "SPEC" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," & Chr(34) & Trim(dtTechSpecsCols.Rows(intAct).Item("TemplateTypeID")) & Chr(34) & ")"

                            Response.Write("<td " & strShowNoShowValue & " " & IIf(strValue1 = "- None -", "nowrap", "") & " align=Left valign=top class='BorderRight BorderBottom' >")
                            Response.Write("<a class='" & strValue2 & " XXSmall' href='" & strValue & "'>" & strValue1 & "</a>&nbsp;</td>")

                        Next

                        ' T n A
                        strValue = "javascript:CallForm(" & Chr(34) & "CAL" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," & Chr(34) & Chr(34) & ")"
                        dtActivity = GetActivities(dtDtl.Rows(j).Item("pRowID"))
                        For intAct = 0 To dtActivity.Rows.Count - 1
                            Response.Write("<td nowrap align='center' valign=top class='BorderRight BorderBottom' >")
                            If Not IsDBNull(dtActivity.Rows(intAct).Item("ActualDt")) Then
                                Response.Write("<img alt='Completed' title='Completed' border='0' src='" & IIf(CommonFxn.DateCheck.GetDatesDifference(dtActivity.Rows(intAct).Item("EstimatedDt"), dtActivity.Rows(intAct).Item("ActualDt")) <= 0, FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptIcon), FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptRed)) & "' />")
                                Response.Write("&nbsp;<a class='" & IIf(CommonFxn.DateCheck.GetDatesDifference(dtActivity.Rows(intAct).Item("EstimatedDt"), dtActivity.Rows(intAct).Item("ActualDt")) <= 0, "questions", "ErrorMessage") & "' href='" & strValue & "'>")
                                Response.Write("" & CommonFxn.DateCheck.DateToString(dtActivity.Rows(intAct).Item("ActualDt"), 1, True, False) & "</a>")
                            ElseIf Not IsDBNull(dtActivity.Rows(intAct).Item("EstimatedDt")) Then
                                Response.Write("<img alt='Pending' title='Pending' border='0' src='" & IIf(CommonFxn.DateCheck.GetDatesDifference(dtActivity.Rows(intAct).Item("EstimatedDt"), Now) <= 0, FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.Hourglass), FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.HourglassMinus)) & "' />")
                                Response.Write("&nbsp;<a class='" & IIf(CommonFxn.DateCheck.GetDatesDifference(dtActivity.Rows(intAct).Item("EstimatedDt"), Now) <= 0, "questions", "ErrorMessage Bold") & "' href='" & strValue & "'>")
                                Response.Write("" & CommonFxn.DateCheck.DateToString(dtActivity.Rows(intAct).Item("EstimatedDt"), 1, True, False) & "</a>")
                            Else
                                Response.Write("<a class='questions' " & IIf(intMode > 0, "href='" & strValue & "'", "") & ">- N A -</a>")
                            End If
                            Response.Write("&nbsp;</td>")
                        Next

                        If blnDelete Then
                            Response.Write("<td align='center' valign='top' class='BorderRight BorderBottom XXSmall'>&nbsp;")
                            Response.Write("<input type='checkbox' id='chkSelect_" & iCheckbox & "' name='chkSelect_" & iCheckbox & "' value='" & dtDtl.Rows(j).Item("pRowID") & "'>")
                            iCheckbox += 1
                            Response.Write("&nbsp;</td>")

                        End If
                    End If

                    Response.Write("</tr>")
                Next

                ' ---------------- Footer ------------------------------------------------------------------
                Response.Write("<tr>")
                Response.Write("<td nowrap colspan='" & intColumnCount & "' align='right' valign='top'>")
                If blnDelete And dtDtl.Rows.Count > 0 Then
                    Response.Write("<input type='button' id='btnRemoveJS' name='btnRemoveJS' value='Remove' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick=" & Chr(34) & "javascript:BulkAction(7,'Delete','" & btnBulkUpdate.ClientID & "')" & Chr(34) & "; />&nbsp;")
                End If
                Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='" & iCheckbox & "' />")
                Response.Write("&nbsp;</td>")
                Response.Write("</tr>")
                ' ------------------------------------------------------------------------------------------

                Response.Write("<tr><td class='FourPX' colspan='" & intColumnCount & "'>&nbsp;</td></tr>")
                Response.Write("</table>")

            Catch ex As Exception
                Response.Write(ex.Message)
            End Try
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
        Private Sub FillGridTreeViaHTML()
            '    Dim dr() As DataRow
            '    Dim arrSelectedIDs() As String

            '    Dim intLoop As Integer
            '    Dim strGroupID0, strGroupDs0, strGroupID1, strGroupDs1, strGroupID2, strGroupDs2, strDetailID, strDetailDs As String

            '    strSelectedIDs = Trim(Request("hdSelectedIDs"))
            '    arrSelectedIDs = strSelectedIDs.Split("|")
            '    If arrSelectedIDs.Length < 4 Then ReDim Preserve arrSelectedIDs(3)

            '    dr = dtDtl.Select("", "SeasonID")

            '    Response.Write("<table cellspacing='0' cellpadding='1' width='400px' border='0' align='center>")
            '    ' ---------------- Heading -----------------------------------------------------------------
            '    intLoop = 0
            '    Do While intLoop < dr.Length - 1            ' Season Loop
            '        strGroupID0 = dr(intLoop).Item("SeasonID")
            '        strGroupDs0 = dr(intLoop).Item("Season")

            '        ' ------- Print Group 0 ------------------------------
            '        Response.Write("<tr>")
            '        Response.Write("<td width='1%' align='left'>&nbsp;&nbsp;&nbsp;&nbsp;</td>")
            '        Response.Write("<td align='left' colspan='4'>")
            '        Response.Write("<a class='questions' href='javascript:ExpandTree(" & Chr(34) & Trim(strGroupID0) & Chr(34) & ")'>" & Trim(strGroupDs0) & "</a>")
            '        Response.Write("&nbsp;</td>")
            '        Response.Write("<td colspan='12'>&nbsp;</td>")
            '        Response.Write("</tr>")
            '        ' ----------------------------------------------------

            '        While intLoop < dr.Length - 1       ' Customer Loop for One Season
            '            If strGroupID0 <> dr(intLoop).Item("SeasonID") Then Exit While
            '            strGroupID1 = dr(intLoop).Item("CustomerID")
            '            strGroupDs1 = dr(intLoop).Item("Customer")

            '            ' ------- Print Group 1 ------------------------------
            '            If strGroupID0 = arrSelectedIDs(0) Then
            '                Response.Write("<tr>")
            '                Response.Write("<td width='1%' class='questions' align='left'>&nbsp;&nbsp;&nbsp;&nbsp;</td>")
            '                Response.Write("<td width='1%' class='questions' align='left'>&nbsp;&nbsp;&nbsp;&nbsp;</td>")
            '                Response.Write("<td class='questions' align='left' colspan='3'>")
            '                Response.Write("<a class='questions' href='javascript:ExpandTree(" & Chr(34) & Trim(strGroupID0) & "|" & Trim(strGroupID1) & Chr(34) & ")'>" & Trim(strGroupDs1) & "</a>")
            '                Response.Write("&nbsp;</td>")
            '                Response.Write("<td class='questions' colspan='12'>&nbsp;</td>")
            '                Response.Write("</tr>")
            '            End If
            '            ' ----------------------------------------------------
            '            Do While intLoop < dr.Length - 1            ' Vendor Loop for One Customer & One Season
            '                If strGroupID0 <> dr(intLoop).Item("SeasonID") Or strGroupID1 <> dr(intLoop).Item("CustomerID") Then Exit Do

            '                strGroupID2 = dr(intLoop).Item("VendorID")
            '                strGroupDs2 = dr(intLoop).Item("Vendor")
            '                ' ------- Print Group 2 ------------------------------
            '                If strGroupID0 = arrSelectedIDs(0) And strGroupID1 = arrSelectedIDs(1) Then
            '                    Response.Write("<tr>")
            '                    Response.Write("<td width='1%' class='questions' align='left'>&nbsp;&nbsp;&nbsp;&nbsp;</td>")
            '                    Response.Write("<td width='1%' class='questions' align='left'>&nbsp;&nbsp;&nbsp;&nbsp;</td>")
            '                    Response.Write("<td width='1%' class='questions' align='left'>&nbsp;&nbsp;&nbsp;&nbsp;</td>")
            '                    Response.Write("<td class='questions' align='left' colspan='2'>")
            '                    Response.Write("<a class='questions' href='javascript:ExpandTree(" & Chr(34) & Trim(strGroupID0) & "|" & Trim(strGroupID1) & "|" & Trim(strGroupID2) & Chr(34) & ")'>" & Trim(strGroupDs2) & "</a>")
            '                    Response.Write("&nbsp;</td>")
            '                    Response.Write("<td class='questions' colspan='12'>&nbsp;</td>")
            '                    Response.Write("</tr>")
            '                End If
            '                ' ----------------------------------------------------

            '                While intLoop < dr.Length - 1            ' SR Loop for One Vendor, One Customer & One Season
            '                    If strGroupID0 <> dr(intLoop).Item("SeasonID") Or strGroupID1 <> dr(intLoop).Item("CustomerID") Or strGroupID2 <> dr(intLoop).Item("VendorID") Then Exit While

            '                    strDetailID = dr(intLoop).Item("pRowID")
            '                    strDetailDs = dr(intLoop).Item("pRowID")
            '                    intLoop += 1
            '                End While           ' End - SR Loop for One Vendor, One Customer & One Season

            '            Loop                ' End - Vendor Loop for One Customer & One Season

            '        End While               ' End - Customer Loop for One Season
            '    Loop                ' End - Season Loop

            '    ' ------------------------------------------------------------------------------------------
            '    Response.Write("<tr><td class='FourPX' colspan='13'>&nbsp;</td></tr>")
            '    Response.Write("</table>")

        End Sub
#End Region

#Region " Display Data "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function CheckTeamRelation(ByVal strTeamID As String, ByVal strMRID As String, ByVal strLRID As String, ByVal strQRID As String, ByVal strQPAID As String, ByVal strCustomerID As String, ByVal strVendorID As String, ByVal strDesignerID As String) As String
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
            ' --- Get MR versus Designer ------------------------------------------
            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~13~11")) = 2 Then
                strQuery &= "           " & Chr(253) & "            " & _
                    " Select Count(*) As Cnt From TeamDtl " & _
                    " Where TeamHdrID = '" & strTeamID & "' And UserType = '11' And SubTeamID = '" & strDesignerID & "' "
            Else
                strQuery &= "           " & Chr(253) & "            " & _
                    " Select Count(*) As Cnt From SubTeamDtl sd, SubTeamHdr sh " & _
                    " Where sd.SubTeamHdrID = sh.pRowID And sh.UserType = '01' " & _
                    "       And sd.SubTeamHdrID = '" & strMRID & "' And sd.pRowID = '" & strDesignerID & "' "
            End If
            Dataset = CommonFxn.GetData(strQuery)
            ' ---------------------------------------------------------------------

            strRelationError = ""
            For intLoop = 0 To Dataset.Tables.Count - 1
                strRelationError &= IIf(Dataset.Tables(intLoop).Rows(0).Item(0) > 0, "0", "1")
            Next

            Return strRelationError
        End Function
#End Region

#Region " Delete Sample Request "
        'Protected Sub btnRemove_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnRemove.ServerClick
        '    Dim i As Integer
        '    Dim strTemp, arrCheck() As String
        '    Dim blnDeleted As Boolean

        '    strTemp = Trim(Request("chkRemove"))
        '    If Trim(strTemp) = "" Then Exit Sub
        '    arrCheck = Split(strTemp, ",")

        '    For i = 0 To arrCheck.Length - 1
        '        blnDeleted = POFxn.RemoveSR(arrCheck(i))
        '        strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") _
        '            & IIf(blnDeleted, 1, 0) & "`" & FrontObject.removeZeros(arrCheck(i), 3)
        '    Next
        '    dtDtl = FillData()
        'End Sub

        Private Sub btnBulkUpdate_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnBulkUpdate.ServerClick
            Dim i, iAction, intJobDone As Int16
            Dim strQry, arrCheck(), arrChk() As String
            Dim blnDeleted As Boolean
            iAction = Val(Request("hdBulkActionType"))
            If iAction < 1 Then Exit Sub

            arrCheck = Split(Trim(Request("hdBulkActionParameter")), "~")

            For i = 0 To arrCheck.Length - 1
                arrChk = Split(arrCheck(i), "|")
                If Trim(arrChk(0)) = "" Or arrChk.Length < 1 Then Continue For

                intJobDone = CommonFxn.ExecuteQuery("Begin Tran")
                If iAction = 7 Then
                    If intJobDone >= 0 Then

                        blnDeleted = POFxn.RemoveSR(arrCheck(i))
                        strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") _
                            & IIf(blnDeleted, 1, 0) & "`" & FrontObject.removeZeros(arrCheck(i), 3)

                    End If
                End If
                If blnDeleted = True Then
                    CommonFxn.ExecuteQuery("Commit Tran")
                Else : CommonFxn.ExecuteQuery("Rollback Tran")
                End If
            Next
            dtDtl = FillData()
        End Sub
#End Region

#Region " Transfer POs "
        Protected Sub btnSaveTransfer_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSaveTransfer.ServerClick
            Dim intLoop As Integer
            Dim strSRIDs(), strTeamIDs(), strMRIDs(), strQRIDs(), strLRIDs(), strQPAIDs(), strDesignerIDs(), _
                strOldTeamIDs(), strOldMRIDs(), strOldQRIDs(), strOldLRIDs(), strOldQPAIDs(), strOldDesignerIDs() As String
            Dim strQry, strSRHdrQry As String
            Dim blnError As Boolean

            strSRIDs = Request.Form.GetValues("hdPORowID")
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
            If IsDesignerApplicable Then
                strOldDesignerIDs = Request.Form.GetValues("hdDesignerID")
                strDesignerIDs = Request.Form.GetValues("hdDesignerID1")
            End If
            If IsNothing(strSRIDs) Then Exit Sub

            For intLoop = 1 To strSRIDs.Length - 1
                strSRHdrQry = "" : blnError = False

                If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                    ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                    Exit Sub
                End If

                ' === Update Main Team =========================================================
                If Trim(strTeamIDs(intLoop)) <> Trim(strOldTeamIDs(intLoop)) And Trim(strTeamIDs(intLoop)) <> "" Then
                    strSRHdrQry &= IIf(Trim(strSRHdrQry) = "", "", ", ") & " TeamID = '" & Trim(strTeamIDs(intLoop)) & "' "
                End If
                ' ==============================================================================

                ' === Update MR Team ===========================================================
                If Not blnError And Trim(strMRIDs(intLoop)) <> Trim(strOldMRIDs(intLoop)) And Trim(strMRIDs(intLoop)) <> "" Then
                    strSRHdrQry &= IIf(Trim(strSRHdrQry) = "", "", ", ") & " MRTeam = '" & Trim(strMRIDs(intLoop)) & "' "
                    blnError = UpdateSRTnA(strSRIDs(intLoop), "01", strMRIDs(intLoop))
                End If
                ' ==============================================================================

                ' === Update LR Team ===========================================================
                If Not blnError And Trim(strLRIDs(intLoop)) <> Trim(strOldLRIDs(intLoop)) And Trim(strLRIDs(intLoop)) <> "" Then
                    strSRHdrQry &= IIf(Trim(strSRHdrQry) = "", "", ", ") & " LRID = '" & Trim(strLRIDs(intLoop)) & "' "
                    blnError = UpdateSRTnA(strSRIDs(intLoop), "02", strLRIDs(intLoop))
                End If
                ' ==============================================================================

                ' === Update QR Team ===========================================================
                If Not blnError And Trim(strQRIDs(intLoop)) <> Trim(strOldQRIDs(intLoop)) And Trim(strQRIDs(intLoop)) <> "" Then
                    strSRHdrQry &= IIf(Trim(strSRHdrQry) = "", "", ", ") & " QRID = '" & Trim(strQRIDs(intLoop)) & "' "
                    blnError = UpdateSRTnA(strSRIDs(intLoop), "03", strQRIDs(intLoop))
                End If
                ' ==============================================================================

                ' === Update QPA Team ==========================================================
                If Not blnError And Trim(strQPAIDs(intLoop)) <> Trim(strOldQPAIDs(intLoop)) And Trim(strQPAIDs(intLoop)) <> "" Then
                    strSRHdrQry &= IIf(Trim(strSRHdrQry) = "", "", ", ") & " QPAID = '" & Trim(strQPAIDs(intLoop)) & "' "
                    blnError = UpdateSRTnA(strSRIDs(intLoop), "04", strQPAIDs(intLoop))
                End If
                ' ==============================================================================

                If IsDesignerApplicable Then
                    ' === Update Designer ==========================================================
                    If Not blnError And Trim(strDesignerIDs(intLoop)) <> Trim(strOldDesignerIDs(intLoop)) And Trim(strDesignerIDs(intLoop)) <> "" Then
                        strSRHdrQry &= IIf(Trim(strSRHdrQry) = "", "", ", ") _
                            & " " & IIf(Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~13~11")) = 2, "DesignerTeamID", "DesignerID") & " " _
                            & " = '" & Trim(strDesignerIDs(intLoop)) & "' "
                    End If
                End If
                ' ==============================================================================

                ' === Update SR Header =========================================================
                If Not blnError And Trim(strSRHdrQry) <> "" Then
                    strQry = " Update SampleRqstHdr set " & strSRHdrQry & " " & _
                        " Where pRowID = '" & Trim(strSRIDs(intLoop)) & "' "
                    blnError = CommonFxn.ExecuteQuery(strQry, Trim(strSRIDs(intLoop)), "Updation", "SampleRqstHdr") < 0
                End If
                ' ==============================================================================

                If blnError Then
                    ErrorCode2Msg("Could not Update Team Information for SR No. " & FrontObject.removeZeros(strSRIDs(intLoop), 3) & "!")
                    CommonFxn.ExecuteQuery("Rollback Tran")
                Else
                    CommonFxn.ExecuteQuery("Commit Tran")
                End If
            Next

            dtDtl = FillData()
        End Sub
        Private Function UpdateSRTnA(ByVal strPOID As String, ByVal strSubTeamType As String, ByVal strSubTeamID As String) As Boolean
            Dim strQry As String
            strQry = " Update SmplTnA Set SubTeamID = '" & strSubTeamID & "' " & _
                " Where SRID = '" & strPOID & "' And SubTeamType = " & Val(strSubTeamType) & " "
            UpdateSRTnA = CommonFxn.ExecuteQuery(strQry) < 0
        End Function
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
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.SmplNavV2,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('SAMPLENAV', SmplNav, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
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
            sbScript.Append("       alert('Please select at least ONE Sample.'); return; }" & vbNewLine)

            sbScript.Append("   if(!confirm('Are you sure to ' + sAction + ' the selected Record?')) return;" & vbNewLine)

            sbScript.Append("   SetValueByID('hdBulkActionType', '', iAction);" & vbNewLine)
            sbScript.Append("   SetValueByID('hdBulkActionParameter', '', str);" & vbNewLine)
            sbScript.Append("   SetAttributeByID(sObj, '', 'click', '');" & vbNewLine)
            sbScript.Append("   return;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------


            '------ Upload Multiple Image(s) ----------------------------------------
            sbScript.Append(" function Upload_SRImageEntry(sSRID, sSetText) { " & vbNewLine)
            sbScript.Append("  if(sSRID==null || IsBlank(sSRID)) return; " & vbNewLine)
            sbScript.Append("  if (sSetText == undefined || sSetText == null) sSetText = ''; " & vbNewLine)
            sbScript.Append("   SetValueByID('hdSRID','',sSRID); " & vbNewLine)
            sbScript.Append("   jsShowUploadExpress('64', ''+sSRID +'|',''+ jsFixURL(sSetText, false) +'','" & strOptionID & "', 'btnShowSREntry', 'center~center');" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)
            '------------------------------------------------------------------------

            '------ Open SR Entry After Upload Image --------------------------------
            sbScript.Append(" function Open_SREntry() { " & vbNewLine)
            sbScript.Append("   var sSRID = GetValueByID('hdSRID',''); " & vbNewLine)
            sbScript.Append("   SetValueByID('hdSRID','',''); " & vbNewLine)
            sbScript.Append("   if(IsBlank(sSRID)) return; " & vbNewLine)
            sbScript.Append("   jsCallMasterForm('SRE', sSRID); " & vbNewLine)
            sbScript.Append("   SetAttributeByID('btnRefresh','','click',''); " & vbNewLine)
            sbScript.Append(" }" & vbNewLine)
            '------------------------------------------------------------------------

            ' ---- Page Load --------------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If Trim(strRemoveStatus) <> "" Then
                sbScript.Append(" setTimeout(" & Chr(34) & "jsShowRemoveList('" & FrontObject.FixURL(Trim(strRemoveStatus), False) & "')" & Chr(34) & ", 500);" & vbNewLine)
            End If
            sbScript.Append("   var objFrame =  GetObjectByID('ifrBody');" & vbNewLine)
            sbScript.Append("   if(objFrame != null) { " & vbNewLine)
            sbScript.Append("       objFrame.height = screen.availHeight - 330; " & vbNewLine)
            sbScript.Append("       objFrame.src = jRootPath + '/Sampling/Sample/Sample.aspx?OptionID=" & strOptionID & "&Paraminfo=" & strParamString & "'; " & vbNewLine)
            sbScript.Append("   } " & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region

    End Class

End Namespace
