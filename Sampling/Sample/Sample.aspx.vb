Namespace BuyerEaseBH

    Partial Class Sample
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public dtDtl As DataTable
        Public Dataset As New DataSet
        Public strGenTypeID, strOptionID, strGenID, strMainID, strpRowID, _
             strParamText, strRefID, strItemID, strParamString, arrParamString() As String
        Public intMode, intDtFormat, intPosition As Integer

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
            FrontObject = New FrontCommon(CommonFxn)
            strOptionID = Trim(Request("OptionID"))
            strParamString = Trim(Request("ParamInfo"))     ' Advance Search
            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            ' -- Advance Search String -------------------------------------
            arrParamString = strParamString.Split("|")
            If arrParamString.Length < 100 Then ReDim Preserve arrParamString(101)
            ' --------------------------------------------------------------
            For intLoop = 81 To 99
                If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                    arrParamString(intLoop) = "'" & arrParamString(intLoop) & "'"
                End If
            Next

            dtDtl = FillData()
            Me.Title = "Sampling"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#Region " Load Data "
        Private Function FillData(Optional ByVal strList As String = "") As DataTable

            Dim strSql, strValue As String
            strSql = "Select SR.pRowID, SR.RqstDT, SR.ReqdDt, SR.RecvdDt, SR.Status, " & _
                " ISNULL(SR.SeasonID,'null') As SeasonID, ISNULL(gdSea.MainDescr,'[Not Defined]') as Season, " & _
                " ISNULL(SR.CustomerID,'null') As CustomerID, ISNULL(Cust.DisplayName,'[Not Defined]') as Customer, " & _
                " ISNULL(SR.CustDeptID,'') As CustDeptID, ISNULL(Dept.MainDescr,'') as Department, " & _
                " ISNULL(SR.VendorID,'null') As VendorID, ISNULL(Ven.DisplayName,'[Not Defined]') as Vendor, " & _
                " ISNULL(SR.TeamID, '') as TeamID, ISNULL(Team.TeamDescr,'') as TeamDescr, ISNULL(teamCo.UserName,'') as Coordinator, " & _
                " SR.MRTeam, ISNULL(mrST.UserName,'') as MR, " & _
                " ISNULL(SR.DesignerID,'') As DesignerID, ISNULL(umDesigner.UserName,'') As DesignerName, " & _
                " ISNULL(SR.QRID, '') as QRID, ISNULL(umQR.UserName,'') as QR, " & _
                " ISNULL(SR.LRID, '') as LRID, ISNULL(umLR.UserName,'') as LR, " & _
                " ISNULL(SR.QPAID, '') as QPAID, ISNULL(umQPA.UserName,'') as QPA, " & _
                " ISNULL(GenColor.MainDescr,'') As ColorDescr, " & _
                " ISNULL(GenSizeGroupMst.SizeGroupDescr,'') As SizeDescr, " & _
                " SR.ItemID, ISNULL(ItemMst.ItemNo,'') As ItemNo, SR.ItemDescr, SR.SQty, SR.ICBM, SR.IWt, SR.IDimension, " & _
                " ISNULL(SR.CustRefNo,'') As CustRefNo, ISNULL(SR.VenRefNo,'') As VenRefNo, " & _
                " ISNULL(sRate.QtyVolDescr, '') AS RQtyVolDescr,  ISNULL(sRate.QtyVolume, 0) as RQtyVolume, " & _
                " ISNULL(sRate.QuotedPrice, 0) as RQuotedPrice,  ISNULL(sRate.TargetCost, 0) as RTargetCost, " & _
                " ISNULL(SR.CurrencyID,'') as CurrencyID, ISNULL(SR.PriceTermID,'') as PriceTermID, " & _
                " CurrencyDescr = (Case LTRIM(RTRIM(ISNULL(curr.Abbrv,''))) When '' Then LTRIM(RTRIM(ISNULL(curr.MainDescr,''))) Else LTRIM(RTRIM(ISNULL(curr.Abbrv,''))) End), " & _
                " PriceTermDescr = (Case LTRIM(RTRIM(ISNULL(priceT.Abbrv,''))) When '' Then LTRIM(RTRIM(ISNULL(priceT.MainDescr,''))) Else LTRIM(RTRIM(ISNULL(priceT.Abbrv,''))) End), " & _
                " ISNULL(sImg.pRowID, '') as ImageRowID, ISNULL(sImg.ImageName, '') as ImageName, ISNULL(SD.MainDescr,'') As MasterPType, " & _
                " ISNULL(SR.SRCancelReasonID,'') As SRCancelReasonID, ISNULL(GenCancel.MainDescr,SR.SRCancelReasonDescr) As SRCancelReasonDescr,  "

            If CommonFxn.User.ContactType = 1 Then          ' Customer
                strSql &= " (Case ISNULL(SR.CustomerID,'') When '" & CommonFxn.User.ContactID & "' Then '05' Else '-1' End) As TeamMode, "
            ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
                strSql &= " (Case ISNULL(SR.VendorID,'') When '" & CommonFxn.User.ContactID & "' Then '05' Else '-1' End) As TeamMode, "
            Else
                strSql &= " ISNULL((Select Min(Case UserTeams.UserType When '05' Then '00' Else UserTeams.UserType End) From UserTeams " & _
                    "           Where (UserTeams.UserType = '05' " & _
                    "               Or UserTeams.SubTeamID in (SR.TeamID, SR.MRTeam, ISNULL(SR.QRID, ''), ISNULL(SR.QPAID,''), ISNULL(SR.LRID, '')) ) " & _
                    "           And UserTeams.UserID = '" & CommonFxn.User.ID & "'),'-1') As TeamMode, "
            End If

            strSql &= " Sr.TnAEndDt, SR.recDt " & _
                " From SampleRqstHdr SR " & _
                " Left Join SampleRqstRate sRate on sRate.pRowID = SR.SRRateRowID " & _
                " Left Join SampleRqstImage sImg on sImg.pRowID = SR.SRImageRowID " & _
                " Left Join AssoHeader Cust On Cust.pRowID = SR.CustomerID " & _
                " Left Join AssoHeader Ven On Ven.pRowID = SR.VendorID " & _
                " Left Join GenMst gdSea On gdSea.pGenRowID = SR.SeasonID " & _
                " Left Join TeamHdr Team On Team.pRowID = SR.TeamID " & _
                " Left Join UserMaster teamCO On teamCO.pUserID = team.CoUserID " & _
                " Left Join SubTeamHeader mrST on mrST.pRowID = SR.MRTeam "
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
                " Left Join AssoDepartment BuyDept On BuyDept.AssoMainID = Cust.AssociateTypeID " & _
                "            And BuyDept.AssoID = Cust.pRowID And BuyDept.pRowID = SR.CustDeptID " & _
                " Left Join GenMst Dept On Dept.pGenRowID = BuyDept.DeptID " & _
                " Left Join GenMst curr On curr.pGenRowID = SR.CurrencyID " & _
                " Left Join GenMst GenColor On GenColor.pGenRowID = SR.ColorID " & _
                " Left Join GenMst priceT On priceT.pGenRowID = SR.PriceTermID " & _
                " /*    Lalit   29-May-2008     To Load CancellationID and CancellationDescription */ " & _
                " Left Join GenMst GenCancel On GenCancel.GenID = '340' And GenCancel.pGenRowID = SR.SRCancelReasonID " & _
                " /* ------------------------------------------------------------------------------ */ " & _
                " Left Join SysData22 SD on SD.MainID = SR.MPType and SD.genID='40' " & _
                " Where 1=1 "

            If CommonFxn.User.ContactType = 1 Then          ' Customer
                strSql &= " And SR.CustomerID = '" & CommonFxn.User.ContactID & "' "
            ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
                strSql &= " And SR.VendorID = '" & CommonFxn.User.ContactID & "' "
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
                    Case 1        ' Open
                        strSql &= " And SR.Status = '00' "
                    Case 2        ' Archieve
                        strSql &= " And (SR.Status = '50' or SR.Status = '65') "
                    Case 3        ' Approved
                        strSql &= " And SR.Status = '20' "
                    Case 4        ' Cancel
                        strSql &= " And SR.Status = '65' "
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

            End If
            ' --------------------------------------------------------

            ' -- Quick Search ----------------------------------------
            If Trim(arrParamString(45)) <> "" Then
                strValue = Trim(arrParamString(45))
                strSql &= " And (SR.ItemDescr Like '%" & Replace(strValue, "'", "''") & "%' " & _
                    " Or SR.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or SR.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                    " Or ItemMst.ItemNo Like '%" & FrontObject.PadZeros(strValue, 2) & "%' " & _
                    " Or ItemMst.ItemNo Like '%" & Replace(strValue, "'", "''") & "%' " & _
                    " Or GenColor.MainDescr Like '%" & Replace(strValue, "'", "''") & "%' " & _
                    " Or GenSizeGroupMst.SizeGroupDescr Like '%" & Replace(strValue, "'", "''") & "%'  " & _
                    " Or SR.CustRefNo Like '%" & Replace(strValue, "'", "''") & "%' " & _
                    " Or SR.VenRefNo Like '%" & Replace(strValue, "'", "''") & "%' " & _
                    " Or SR.ItemDescr Like '%" & Replace(strValue, "'", "''") & "%' " & _
                    " Or Cust.DisplayName Like '%" & Replace(strValue, "'", "''") & "%' " & _
                    " Or Ven.DisplayName Like '%" & Replace(strValue, "'", "''") & "%' " & _
                    " Or mrST.UserName Like '%" & Replace(strValue, "'", "''") & "%' " & _
                    " Or umDesigner.UserName Like '%" & Replace(strValue, "'", "''") & "%') "
            End If
            ' --------------------------------------------------------

            ' == Advance Search ============================================================================
            ' -- Period ----------------------------------------------
            Select Case Val(arrParamString(24))
                Case 1, 2, 3, 4, 5, 98, 99           ' 1 - Request Date; 2 - Original Request Date; 3 - Required By Date; 4 - Vendor's Target Date; 5 - T & A End Date; 98 - Date of Modified; 99 - Date of Creation
                    strValue = IIf(Val(arrParamString(24)) = 99, "recAddDt", IIf(Val(arrParamString(24)) = 98, "recDt", IIf(Val(arrParamString(24)) = 5, "TnAEndDt", IIf(Val(arrParamString(24)) = 4, "VendorTargetDt", IIf(Val(arrParamString(24)) = 3, "ReqdDt", IIf(Val(arrParamString(24)) = 2, "RecvdDt", "RqstDt"))))))
                    strSql &= " And SR." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        " And DateAdd(d, -1, SR." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

                Case 81, 82           ' 81 - Approved; 82 - Archieved
                    strValue = IIf(Val(arrParamString(24)) = 82, "'50', '65'", "'20'")
                    strSql &= " And SR.Status in (" & strValue & ") " & _
                        "       And SR.recStatusDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        "       And DateAdd(d, -1, SR.recStatusDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & ""

                Case 30, 50                         ' Activity Target/Actual: 30/50 - Any Activity
                    strValue = IIf(Val(arrParamString(24)) < 50, "EstimatedDt", "ActualDt")

                    strSql &= " And SR.pRowID in (Select SmplTnA.SRID From SmplTnA " & _
                        "   Where SmplTnA.SRID = SR.pRowID " & _
                        "       And SmplTnA." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        "       And DateAdd(d, -1, SmplTnA." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " " & _
                        "   ) "

                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - Period ----------------------------------------

            ' -- Selection Criteria ----------------------------------
            ' -- End - Period ----------------------------------------

            ' -- Selection Criteria ----------------------------------
            ' Customer; Buyer; Department; Customer Country
            If Trim(arrParamString(81)) <> "" Then strSql &= " And SR.CustomerID  " & IIf(InStr(Trim(LCase(arrParamString(81))), "null") > 0, " is null ", "in(" & Trim(arrParamString(81)) & ")")
            If Trim(arrParamString(83)) <> "" Then strSql &= " And SR.CustBuyerID " & IIf(InStr(Trim(LCase(arrParamString(83))), "null") > 0, " is null ", "in(" & Trim(arrParamString(83)) & ")")
            If Trim(arrParamString(84)) <> "" Then strSql &= " And SR.CustDeptID " & IIf(InStr(Trim(LCase(arrParamString(84))), "null") > 0, " is null ", "in(" & Trim(arrParamString(84)) & ")")
            If Trim(arrParamString(85)) <> "" Then strSql &= " And SR.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
                " Where aAddr.AssoID = SR.CustomerID And aAddr.AddrType = '01' " & _
                "   And aAddr.CountryID " & IIf(InStr(Trim(LCase(arrParamString(85))), "null") > 0, " is null ", "in(" & Trim(arrParamString(85)) & ") ") & " ) "

            ' Vendor; Vendor Contact; Vendor Country
            If Trim(arrParamString(82)) <> "" Then strSql &= " And SR.VendorID " & IIf(InStr(Trim(LCase(arrParamString(82))), "null") > 0, " is null ", "in(" & Trim(arrParamString(82)) & ")")
            If Trim(arrParamString(86)) <> "" Then strSql &= " And SR.VenMerchID " & IIf(InStr(Trim(LCase(arrParamString(86))), "null") > 0, " is null ", "in(" & Trim(arrParamString(86)) & ")")
            If Trim(arrParamString(87)) <> "" Then strSql &= " And SR.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
                " Where aAddr.AssoID = SR.VendorID And aAddr.AddrType = '01' " & _
                "   And aAddr.CountryID " & IIf(InStr(Trim(LCase(arrParamString(87))), "null") > 0, " is null ", "in(" & Trim(arrParamString(87)) & ") ") & " ) "

            ' Product Category
            If Trim(arrParamString(88)) <> "" Then strSql &= " And SR.ItemID in (Select itm.pRowID From ItemMst itm " & _
                " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
                " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
                " Where itm.pRowID = SR.ItemID " & _
                "   And gdSC.chrVal1 " & IIf(InStr(Trim(LCase(arrParamString(88))), "null") > 0, " is null ", "in(" & Trim(arrParamString(88)) & ") ") & " ) "

            ' Product
            If Trim(arrParamString(89)) <> "" Then strSql &= " And SR.ItemID in (Select itm.pRowID From ItemMst itm " & _
                " Where itm.pRowID = SR.ItemID " & _
                "       And itm.ProdID " & IIf(InStr(Trim(LCase(arrParamString(89))), "null") > 0, " is null ", "in(" & Trim(arrParamString(89)) & ") ") & " ) "

            ' Team; MR; QR; LR; QPA
            If Trim(arrParamString(90)) <> "" Then strSql &= " And SR.TeamID  " & IIf(InStr(Trim(LCase(arrParamString(90))), "null") > 0, " is null ", "in(" & Trim(arrParamString(90)) & ")")
            If Trim(arrParamString(91)) <> "" Then strSql &= " And SR.MRTeam " & IIf(InStr(Trim(LCase(arrParamString(91))), "null") > 0, " is null ", "in(" & Trim(arrParamString(91)) & ")")
            If Trim(arrParamString(92)) <> "" Then strSql &= " And SR.QRID " & IIf(InStr(Trim(LCase(arrParamString(92))), "null") > 0, " is null ", "in(" & Trim(arrParamString(92)) & ")")
            If Trim(arrParamString(93)) <> "" Then strSql &= " And SR.LRID " & IIf(InStr(Trim(LCase(arrParamString(93))), "null") > 0, " is null ", "in(" & Trim(arrParamString(93)) & ")")
            If Trim(arrParamString(94)) <> "" Then strSql &= " And SR.QPAID " & IIf(InStr(Trim(LCase(arrParamString(94))), "null") > 0, " is null ", "in(" & Trim(arrParamString(94)) & ")")

            ' Season; Currency; Price Term
            If Trim(arrParamString(95)) <> "" Then strSql &= " And SR.SeasonID  " & IIf(InStr(Trim(LCase(arrParamString(95))), "null") > 0, " is null ", "in(" & Trim(arrParamString(95)) & ")")
            If Trim(arrParamString(96)) <> "" Then strSql &= " And SR.CurrencyID " & IIf(InStr(Trim(LCase(arrParamString(96))), "null") > 0, " is null ", "in(" & Trim(arrParamString(96)) & ")")
            If Trim(arrParamString(97)) <> "" Then strSql &= " And SR.PriceTermID " & IIf(InStr(Trim(LCase(arrParamString(97))), "null") > 0, " is null ", "in(" & Trim(arrParamString(97)) & ")")
            ' -- End - Selection Criteria ----------------------------
            ' == End - Advance Search ======================================================================

            strSql = "select tbl.* from (" & strSql & ") tbl Where tbl.TeamMode >= 0 " & _
                " /* Order By tbl.pRowID Desc */ " & _
                " Order By tbl.Season, tbl.Customer, tbl.Vendor, Tbl.CustRefNo, Tbl.ItemNo, Tbl.pRowID  "
            ' --------------------------------------------------------

            Dataset = CommonFxn.GetData(strSql)

            FillData = Dataset.Tables(0)
            intMode = IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011") Or CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020"), 2, 0)

        End Function
#End Region
        Public Sub Filltree()
            'Dim key, pkey, xstring, lastadded As String
            Dim intLoop As Integer
            Dim strGroupID0, strGroupDs0, strKey0, strGroupID1, strGroupDs1, strKey1, _
                strGroupID2, strGroupDs2, strKey2, strGroupID3, strGroupDs3, strKey3, strParam, strStatus As String

            ' ---------------- Add Root Node -----------------------------------------------------------
            Response.Write("foldersTree=gFld('Sampling', '');" & vbNewLine)
            Response.Write("foldersTree.treeID='SR';" & vbNewLine)
            ' ------------------------------------------------------------------------------------------
            '  Exit Sub
            intLoop = 0
            Do While intLoop < dtDtl.Rows.Count     ' All Seasons
                strGroupID0 = Trim(dtDtl.Rows(intLoop).Item("SeasonID"))
                strGroupDs0 = Trim(dtDtl.Rows(intLoop).Item("Season"))
                strKey0 = Trim(strGroupID0) & "X"
                strParam = "javascript:LoadRight" & strGroupID0 & ")"
                Response.Write("L0" & strKey0 & "=insFld( foldersTree, gFld('" & Replace(strGroupDs0, "'", "") & "',''), 1 ,'" & strParam & "');" & Chr(13))

                While intLoop < dtDtl.Rows.Count            ' One Season All Customer
                    If strGroupID0 <> Trim(dtDtl.Rows(intLoop).Item("SeasonID")) Then Exit While

                    strGroupID1 = Trim(dtDtl.Rows(intLoop).Item("CustomerID"))
                    strGroupDs1 = Trim(dtDtl.Rows(intLoop).Item("Customer"))
                    strKey1 = strGroupID0 & "X" & strGroupID1
                    strParam = "javascript:LoadRight" & strGroupID1 & ")"
                    Response.Write("L1" & strKey1 & "=insFld(L0" & strKey0 & ", gFld('" & Replace(strGroupDs1, "'", "&#39;") & "','' )," & 1 & ",'" & strParam & "');" & Chr(13))

                    Do While intLoop < dtDtl.Rows.Count            ' One Season One Customer All Vendor
                        If strGroupID0 <> Trim(dtDtl.Rows(intLoop).Item("SeasonID")) _
                                Or strGroupID1 <> Trim(dtDtl.Rows(intLoop).Item("CustomerID")) Then Exit Do

                        strGroupID2 = Trim(dtDtl.Rows(intLoop).Item("VendorID"))
                        strGroupDs2 = Trim(dtDtl.Rows(intLoop).Item("Vendor"))
                        strKey2 = strGroupID0 & "X" & strGroupID1 & "X" & strGroupID2
                        strParam = "javascript:LoadRight" & strGroupID2 & ")"
                        Response.Write("L2" & strKey2 & "=insFld(L1" & strKey1 & ", gFld('" & Replace(strGroupDs2, "'", "&#39;") & "','' )," & 1 & ",'" & strParam & "');" & Chr(13))

                        While intLoop < dtDtl.Rows.Count            ' One Season One Customer One Vendor All Styles
                            If strGroupID0 <> Trim(dtDtl.Rows(intLoop).Item("SeasonID")) _
                                    Or strGroupID1 <> Trim(dtDtl.Rows(intLoop).Item("CustomerID")) _
                                    Or strGroupID2 <> Trim(dtDtl.Rows(intLoop).Item("VendorID")) Then Exit While

                            strGroupID3 = Trim(dtDtl.Rows(intLoop).Item("pRowID"))
                            If Trim(dtDtl.Rows(intLoop).Item("CustRefNo")) <> "" Then
                                strGroupDs3 = Trim(dtDtl.Rows(intLoop).Item("CustRefNo"))
                            Else
                                If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                                    strGroupDs3 = Trim(dtDtl.Rows(intLoop).Item("ItemNo"))
                                Else
                                    strGroupDs3 = FrontObject.removeZeros(dtDtl.Rows(intLoop).Item("ItemNo"), 2)
                                End If
                            End If

                            strKey3 = strGroupID0 & "X" & strGroupID1 & "X" & strGroupID2 & "X" & strGroupID3
                            strParam = "" ' "javascript:OpenSRE(" & intLoop & ",0)"
                            strStatus = ""
                            ' Response.Write("L3" & strKey3 & "=insFld(L2" & strKey2 & ", gFld('" & Replace(strGroupDs3, "'", "&#39;") & "','' )," & 1 & ",'" & strParam & "');" & Chr(13))
                            If InStr("--50--65--", dtDtl.Rows(intLoop).Item("Status")) > 0 Then
                                strStatus = "Archieve"
                            ElseIf dtDtl.Rows(intLoop).Item("Status") = "20" Then
                                strStatus = "Approved"
                            ElseIf dtDtl.Rows(intLoop).Item("Status") = "65" Then
                                strStatus = "Cancel"
                            ElseIf Not IsDBNull(dtDtl.Rows(intLoop).Item("TnAEndDt")) Then
                                strStatus = "Target: " & CommonFxn.DateCheck.DateToString(dtDtl.Rows(intLoop).Item("TnAEndDt"), intDtFormat) & ""
                            End If

                            Response.Write("insDoc(L2" & strKey2 & ", gLnk('S','" & Replace("<a href=javascript:OpenSRE(" & intLoop & ",0)>" & strGroupDs3, "'", "&#39;") & IIf(Trim(strStatus) = "", "", " <sup>" & strStatus & "</sup>") & "</a>" _
                                & "&nbsp;<img style=cursor:pointer onclick=javascript:OpenSRE(" & intLoop & ",1) alt=TnA src=" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/DateTime.gif />" _
                                & "<input type=hidden name=hdSRIDs id=hdSRIDs value=" & Chr(34) & strGroupID3 & Chr(34) & ">','" & strParam & "'));" & Chr(13))

                            Do While intLoop < dtDtl.Rows.Count            ' One Season One Customer One Vendor One Styles
                                If strGroupID0 <> Trim(dtDtl.Rows(intLoop).Item("SeasonID")) _
                                        Or strGroupID1 <> Trim(dtDtl.Rows(intLoop).Item("CustomerID")) _
                                        Or strGroupID2 <> Trim(dtDtl.Rows(intLoop).Item("VendorID")) _
                                        Or strGroupID3 <> Trim(dtDtl.Rows(intLoop).Item("pRowID")) Then Exit Do

                                intLoop += 1
                            Loop            ' End - One Season One Customer One Vendor One Styles
                        End While            ' End - One Season One Customer One Vendor All Styles
                    Loop           ' End - One Season One Customer All Vendor
                End While            ' End - One Season All Customer

            Loop        ' End - All Seasons
        End Sub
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
            sbScript.Append(" InitJS('SAMPLE', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
