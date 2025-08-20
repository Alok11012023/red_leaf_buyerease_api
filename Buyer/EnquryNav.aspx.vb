Namespace BuyerEaseBH
    Partial Class EnquryNav
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public Dataset As New DataSet
        Public dtDtl, dtItem As DataTable
        Dim intLoop As Integer
        Public blnAdd, blnEdit, blnApprove, blnView, blnDelete, blnAddItem, blnAddOffer, blnAddSample, isPriceShow, hidedropdownEnqryNav As Boolean
        Public strOptionID, strStyleID, strParamString, strParamText, arrParamString(), EnquryStatus, strlinnkOffr, strRemoveStatus, sValue As String
        Public intDtFormat, intMode, intLoadUserSelection, intOpenMode As Integer
        Public intPageSize, intSelectedPage, intTotalPages As Integer
        Public blnFromMaster As Boolean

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
            Ajax.Utility.RegisterTypeForAjax(GetType(EnquryNav))

            'Put user code to initialize the page here
            Dim intLoop As Integer

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strRemoveStatus = ""
            intDtFormat = intMode = intLoadUserSelection = intOpenMode = 0
            strOptionID = Trim(Request("OptionID"))
            intOpenMode = Val(Request("OpenMode"))

            strParamString = Trim(Request("ParamInfo"))
            strParamText = Trim(Request("ParamText"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID, False) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("DateFormat")) = 2, 2, 1)
            isPriceShow = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~09~15")) > 0
            'Initialize user rights
            '==================================================================================================
            blnAdd = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001")
            blnEdit = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")
            blnView = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "016")
            blnApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020")
            blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")
            '==================================================================================================
            blnFromMaster = CommonFxn.GetOption("301026002")

            intMode = IIf(blnEdit, 2, IIf(blnAdd, 1, 0))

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
            EnquryStatus = cboStatus.SelectedValue

            hidedropdownEnqryNav = CommonFxn.GetOption("301007000")
            If hidedropdownEnqryNav = False Then
                cboStatus.Visible = False
            End If
            ' --------------------------------------------------------------
            If Not Page.Request.Params("__EVENTTARGET") Is Nothing AndAlso Page.Request.Params("__EVENTTARGET").ToString() <> "" Then
                If Page.FindControl(Page.Request.Params("__EVENTTARGET")).ID = "cboStatus" Then
                    intSelectedPage = 0
                End If
            End If

            If Not Page.IsPostBack Then
                If blnFromMaster Then
                    FrontObject.FillDropDown(cboStatus, FrontObject.FillSysData("101"), 0)
                Else
                    cboStatus.Items.Add(New ListItem("Pending", "0"))
                    cboStatus.Items.Add(New ListItem("Responded", "1"))
                End If
                cboStatus.Items.Add(New ListItem("All", ""))
                btnSearchGo_ServerClick(sender, e)
            End If
            dtDtl = FillData()
            ErrorCode2Msg()

            Me.Title = "Enqury Details"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Protected Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick
            intSelectedPage = 0
        End Sub
#End Region

#Region " Fill Data "
        Private Function FillData(Optional ByVal strList As String = "") As DataTable
            Dim strSql, strValue As String
            If blnFromMaster Then
                strSql = " Select Row_Number() Over(Order by en.EnquiryDt desc, en.pRowID desc) As RowNumber, en.pRowID, ISNULL(umMR.UserName,'') as MRName, Isnull(th.TeamDescr,'') As Division, Isnull(ah.DisplayName,'') as CustomerName, " & _
                    " ISNULL(gdDept.MainDescr,'') As DeptDescr, Isnull(en.Subject,'') As Subject, Isnull(en.Message,'') As Message, en.EnquryType, " & _
                    " Isnull(sd.MainDescr,'') As StatusDescr, ISNULL(en.Status,'00') As Status, en.recDt,ISNULL(gdEnqSource.MainDescr,'') As ModeofCommunication, EnquiryDt " & _
                    " From Enqury en " & _
                    " left join TeamHdr th On th.pRowID=en.TeamID " & _
                    " left join AssoHeader ah On ah.pRowID=en.CustomerID " & _
                    " left join AssoDepartment AD On AD.pRowID=en.DeptID " & _
                    " left join GenMst gdDept On gdDept.pGenRowID=ad.DeptID And gdDept.GenID='315' " & _
                    " Left Join SubTeamHeader umMR On umMR.pRowID = en.MRTeam " & _
                    " Left Join SysData22 sd On sd.MainID = en.Status And sd.GenID = '101'" & _
                    " Left Join GenMst gdEnqSource On gdEnqSource.pGenRowID = en.EnqSource And gdEnqSource.GenID = '580'" & _
                    " Where en.EnquryType = 0 "
                If cboStatus.SelectedValue <> "" Then
                    strSql &= " And Convert(int,en.Status) = Convert(int,'" & cboStatus.SelectedValue & "') "
                End If

                ' -- Advance Search ----------------------------------------
                strSql &= " And ( " ' Only relevant user can see the records
                ' Self
                strSql &= "      en.MRTeam in (Select sd.SubTeamHdrID From SubTeamDtl sd where sd.SubTeamHdrID = en.MRTeam And sd.UserID = '" & CommonFxn.User.ID & "') "

                ' Coordinator
                strSql &= "      Or ("
                strSql &= "          en.MRTeam not in (Select sd.SubTeamHdrID From SubTeamDtl sd where sd.SubTeamHdrID = en.MRTeam And sd.UserID = '" & CommonFxn.User.ID & "') "
                strSql &= "         And en.TeamID in (Select sd.SubTeamID From UserTeams sd where sd.UserType = '00' And sd.SubTeamID = en.TeamID And sd.UserID = '" & CommonFxn.User.ID & "') "
                strSql &= "         )"

                ' Senior Management
                strSql &= "      Or ("
                strSql &= "          en.MRTeam not in (Select sd.SubTeamHdrID From SubTeamDtl sd where sd.SubTeamHdrID = en.MRTeam And sd.UserID = '" & CommonFxn.User.ID & "') "
                strSql &= "         And '" & CommonFxn.User.ID & "' in (Select sd.UserID From UserTeams sd where sd.UserType = '05' And sd.UserID = '" & CommonFxn.User.ID & "') "
                strSql &= "         )"

                ' Team
                strSql &= "      Or ("
                strSql &= "          en.MRTeam not in (Select sd.SubTeamHdrID From SubTeamDtl sd where sd.SubTeamHdrID = en.MRTeam And sd.UserID = '" & CommonFxn.User.ID & "') "
                strSql &= "	        And en.MRTeam in (Select sd.SubTeamID From UserTeams sd where sd.UserType = '01' And sd.SubTeamID = en.MRTeam And sd.UserID = '" & CommonFxn.User.ID & "') "
                strSql &= "          ) "

                strSql &= "      ) "


                ' -- Period ----------------------------------------------
                strValue = ""
                Select Case Val(arrParamString(24))
                    Case 1           ' 1 - Enquiry Date
                        strValue = "EnquiryDt"
                        strSql &= " And en." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                            " And DateAdd(d, -1, en." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                    Case Else       ' ALL
                        ' DO Nothing
                End Select
                ' -- End - Period ----------------------------------------

                ' Search
                strValue = IIf(Trim(txtSearch.Value) <> "", Trim(txtSearch.Value), Trim(arrParamString(47)))
                If strValue <> "" Then
                    strSql &= "AND (en.pRowID like '%" & Replace(Trim(strValue), "'", "") & "%' Or dbo.removeZero(en.pRowID,3) like '%" & FrontObject.removeZeros(Replace(Trim(strValue), "'", ""), 3) & "%' ) "
                End If

                ' Mode Of Communication
                If Trim(arrParamString(26)) <> "" Then strSql &= " And en.EnqSource ='" + Trim(arrParamString(26)) + "'"

                ' Customer; Department; Customer Country
                strSql &= FrontObject.GetMultiSelectionHelp("en.CustomerID", Trim(arrParamString(81)))
                strSql &= FrontObject.GetMultiSelectionHelp("en.DeptID", Trim(arrParamString(82)))
                strSql &= FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(83)), "en.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
                    " Where aAddr.AssoID = en.CustomerID And aAddr.AddrType = '01'  ##WHERE## )")

                ' MR;
                strSql &= FrontObject.GetMultiSelectionHelp("en.MRTeam", Trim(arrParamString(84)))

                '' -- End - Selection Criteria ----------------------------
            Else
                ' ---------------------------------------------------------------------------
                strSql = " Select cHdr.pRowID, ISNULL(EnqS.MainDescr,'Buyer') As EnquirySource, en.FirstName + ' ' + En.LastName as Buyer, En.CompanyName, " & _
                    " ISNULL(Gm.MainDescr,'') As Country, " & _
                    " ISNULL(En.subject,'') As  Subject , cHdr.RequestDate As recDt, en.Status, en.pRowId as BuyerID, ISNULL(pHdr.pRowID,'') as OfferId " & _
                    " From Enqury En " & _
                    " Inner Join CartHdr cHdr on cHdr.UserId = En.pRowID " & _
                    " Left Join GenMst Gm on en.CountryCode = gm.pGenRowID and Gm.GenID = '185' " & _
                    " Left Join GenMst EnqS on EnqS.pGenRowID = cHdr.EnquirySourceID And EnqS.GenID = '580' " & _
                    " Left Join product_OfferHdr pHdr on pHdr.EnquiryID = cHdr.pRowID " & _
                    " Where en.recEnable=1 "
                ' If strList <> "" Then strSql &= " And " & strList

                If (hdIgnoreSelCriteria.Value = "" OrElse hdIgnoreSelCriteria.Value = "1") Then 'DropDown Search
                    If EnquryStatus <> "" Then
                        strSql &= " And cHdr.IsRequestSent='" & EnquryStatus & "'"
                    End If
                Else ' -- Advance Search ---------------------------------------
                    ' Select Period
                    If Val(arrParamString(24)) > 0 Then
                        strSql &= " And cHdr.RequestDate >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " "
                        strSql &= " And DateAdd(d, -1, cHdr.RequestDate) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                    End If

                    ' Status
                    If arrParamString(26) <> "" Then
                        strSql &= " And (Case When ISNULL(pHdr.pRowID,'') <> '' Then 1 Else 0 End) = " & Val(arrParamString(26)) & " "
                    End If

                    ' Item ID
                    If (Trim(arrParamString(60)) <> "") Then strSql &= " And cHdr.pRowID in (Select CartItemDtl.CartHdrID From CartItemDtl Where CartItemDtl.CartHdrID = " & _
                        " cHdr.pRowID And ItemID = '" & Trim(arrParamString(60)) & "') "

                    ' Customer
                    If Trim(arrParamString(81)) <> "" Then strSql &= FrontObject.GetMultiSelectionHelp("pHdr.CustomerID", Trim(arrParamString(81)))

                    ' Buyer
                    If Trim(arrParamString(82)) <> "" Then strSql &= FrontObject.GetMultiSelectionHelp("En.pRowID", arrParamString(82))

                    ' Country
                    If Trim(arrParamString(83)) <> "" Then strSql &= FrontObject.GetMultiSelectionHelp("En.CountryCode", arrParamString(83))

                    ' Enquiry Source
                    If Trim(arrParamString(84)) <> "" Then strSql &= FrontObject.GetMultiSelectionHelp("cHdr.EnquirySourceID", arrParamString(84))

                    ' Product Category
                    strSql &= FrontObject.GetMultiSelectionHelp("gdSC.chrVal1", Trim(arrParamString(85)), "cHdr.pRowID in (Select CartItemDtl.CartHdrID From CartItemDtl " & _
                        " Inner Join ItemMst itm on itm.pRowID = CartItemDtl.ItemID " & _
                        " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
                        " Inner Join GenMst gdSc on gdSC.pGenRowID = gdProd.chrVal3 " & _
                        " Where CartItemDtl.CartHdrID = cHdr.pRowID ##WHERE## )")

                    ' Product Sub Category
                    strSql &= FrontObject.GetMultiSelectionHelp("gdProd.chrVal3", Trim(arrParamString(86)), "cHdr.pRowID in (Select CartItemDtl.CartHdrID From CartItemDtl " & _
                        " Inner Join ItemMst itm on itm.pRowID = CartItemDtl.ItemID " & _
                        " Inner Join GenMst gdProd on gdProd.pGenRowID = Itm.ProdID " & _
                        " Where CartItemDtl.CartHdrID = cHdr.pRowID ##WHERE## )")

                    ' Product
                    strSql &= FrontObject.GetMultiSelectionHelp("itm.ProdID", Trim(arrParamString(87)), "cHdr.pRowID in (Select CartItemDtl.CartHdrID From CartItemDtl " & _
                        " Inner Join ItemMst itm on itm.pRowID = CartItemDtl.ItemID " & _
                        " Where CartItemDtl.CartHdrID = cHdr.pRowID ##WHERE## )")

                End If
                ' --------------------------------------------------------

                '' -- Quick Search ---------------------------------------
                If Trim(txtSearch.Value) <> "" Then
                    strValue = Trim(txtSearch.Value)

                    strSql &= " AND ( en.FirstName like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                       " Or En.LastName like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        " Or En.companyName like '%" & Replace(Trim(strValue), "'", "''") & "%') "
                    '    "   "
                End If
                strSql &= " Order By cHdr.pRowID Desc"

            End If
            If blnFromMaster Then
                ' Load Selected Data Only
                strSql = " WITH ROW_TABLE AS (" & strSql & ") " & _
                   "   SELECT *, (SELECT COUNT(*) FROM ROW_TABLE) As TotalRecords " & _
                   "   FROM ROW_TABLE " & _
                   "   WHERE RowNumber > " & (intSelectedPage * intPageSize) & " " & _
                   "       AND RowNumber <= " & ((intSelectedPage + 1) * intPageSize) & " " & _
                   "   ORDER BY RowNumber  "
            End If
            ' --------------------------------------------------------
            'Dataset = CommonFxn.GetData(strSql)
            'FillData = Dataset.Tables(0)

            Dataset = CommonFxn.GetData(strSql)
            If IsNothing(Dataset) OrElse Dataset.Tables.Count < 1 Then Return Nothing
            FillData = Dataset.Tables(0)




            ' --- Compute Total Number of Pages ----------------------
            Dim intRemainder As Integer
            intRemainder = 0
            If blnFromMaster Then
                intTotalPages = 1
                If Dataset.Tables.Count > 0 Then If Dataset.Tables(0).Rows.Count > 0 Then intTotalPages = Val(Dataset.Tables(0).Rows(0)("TotalRecords"))
                intTotalPages = System.Math.DivRem(intTotalPages, intPageSize, intRemainder)
                If intRemainder > 0 Then intTotalPages += 1
                intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            Else
                intTotalPages = System.Math.DivRem(Dataset.Tables(0).Rows.Count, intPageSize, intRemainder)
                If intRemainder > 0 Then intTotalPages += 1
                intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            End If
            ' --------------------------------------------------------

        End Function

        Public Sub FillGrid()
            If IsNothing(dtDtl) Then Exit Sub
            If dtDtl.Rows.Count < 1 Then Exit Sub
            FillGridList()
        End Sub

        Private Sub FillGridList()
            Dim strSql, strValue1, strItemMst, strOfferEnrty, strValue2, strSIRowID, strDate, strHdrMsg, strItemBody, strToolTip, strSiItemsBody, strSiItemToolTip As String
            Dim j, intLoop, intCnt00, intCnt20, intAllCommentCount, intUnreadCommentCount As Integer
            Dim blnHdrhasItem As Boolean
            If Not blnFromMaster Then
                Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

                '------------ Header--------------------------------------------------------
                Response.Write("<tr>")

                'Response.Write("<td nowrap rowspan='2' align='center' valign='middle' colspan='3' class='silver Bold XSmall BorderRightWhite'>")
                'Response.Write(" </td>")

                'Enqury Date
                Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver Bold XSmall BorderRightWhite'>")
                Response.Write("Enquiry Date </td>")

                'Enqury Source
                Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver Bold XSmall BorderRightWhite'>")
                Response.Write("Enquiry Soruce </td>")


                ' Buyer
                Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver Bold XSmall BorderRightWhite'>")
                Response.Write("Buyer</td>")

                ' Company Name
                Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver Bold XSmall BorderRightWhite'>")
                Response.Write("Company Name </td>")

                '' Country
                'Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver Bold XSmall BorderRightWhite'>")
                'Response.Write("Country </td>")

                '' Subject
                'Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver Bold XSmall BorderRightWhite'>")
                'Response.Write("Subject </td>")

                'Items
                Response.Write("<td nowrap  align='center' valign='middle' colspan='" & IIf(isPriceShow = True, "5", "4") & "' class='silver Bold XSmall BorderRightWhite BorderBottomWhite'>")
                Response.Write("Items</td>")

                If Not blnFromMaster Then
                    If hidedropdownEnqryNav Then
                        'Quotation
                        Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver Bold XSmall BorderRightWhite'>")
                        Response.Write("Quotation </td>")
                    End If
                End If

                'Remove
                Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver Bold XSmall BorderRightWhite'>Select")
                Response.Write("<br /><input type='checkbox' name='chkAll' id='chkAll' value='1' onclick=SetArrayNValueByID('chkRemAdd','chk',this.checked,'hdCheckBoxCount',true) />")
                Response.Write("&nbsp;</td>")
                Response.Write("</tr>")

                ' Row Heading 2
                Response.Write("<tr>")
                Response.Write("<td nowrap  align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite '>")
                Response.Write("Item </td>")
                Response.Write("<td nowrap  align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite '>")
                Response.Write("Item Code</td>")
                Response.Write("<td nowrap  align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite '>")
                Response.Write("Qty.</td>")
                Response.Write("<td nowrap  align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite '>")
                Response.Write("Patrticulars</td>")
                If isPriceShow Then
                    Response.Write("<td nowrap  align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite '>")
                    Response.Write("Price</td>")
                End If
                Response.Write("</tr>")

                ' ------------------------------------------------------------------------------------------

                '----------------------------- Columns Value -----------------------------------------------
                strSIRowID = ""
                Dim intStartRow, intRowCount As Integer
                Dim strStatusValue, strValue, strImgName As String

                intStartRow = (intSelectedPage * intPageSize)
                intRowCount = 0

                For j = intStartRow To dtDtl.Rows.Count - 1
                    If j >= ((intSelectedPage + 1) * intPageSize) Then Exit For
                    ' -- Load SI Item Details ------------------------------------------
                    strSql = " Select cIDtl.pRowID, iMst.prowID as ItemId, cIDtl.carthdrID, ISNULL(iMst.IntroCode,'') as ItemCode, " & _
                        " ISNULL(LTRIM(RTRIM(iMst.ItemDescr)),'') as  Particulars, Isnull(iMst.ImageName,'') as ImageName,  " & _
                        " Price = ISNULL(iMst.Cost1,0) + ISNULL(iMst.Cost2,0) + ISNULL(iMst.Cost8,0) + ISNULL(iMst.Cost9,0), ciDtl.Qty " & _
                        " From Enqury En " & _
                        " Left Join CartHdr cHdr on cHdr.UserId=en.ProwID " & _
                        " Left Join cartItemDtl ciDtl on cIDtl.carthdrID=cHdr.pRowID " & _
                        " Left join ItemMst iMst on iMst.pRowID=ciDtl.ItemId " & _
                        " Where cIDtl.carthdrID = '" & dtDtl.Rows(j).Item("pRowID") & "' " & _
                        " Order By cIDtl.pRowID"

                    ' ------------------------------------------------------------------

                    Dataset = CommonFxn.GetData(strSql)
                    dtItem = Dataset.Tables(0)

                    strHdrMsg = "Enquiry"
                    strStatusValue = "" : strValue = ""

                    blnHdrhasItem = dtItem.Rows.Count > 0
                    For intLoop = 0 To Math.Max(1, dtItem.Rows.Count) - 1

                        Response.Write("<tr>")
                        If strSIRowID <> dtDtl.Rows(j).Item("pRowID") Then

                            ' Icon
                            strStatusValue = IIf(dtDtl.Rows(j).Item("Status") = "65", FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CloseBlue), _
                                                 IIf(dtDtl.Rows(j).Item("Status") = "50", FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CrossBlue), _
                                                     IIf(dtDtl.Rows(j).Item("Status") = "20", FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptIcon), FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.OpenBlue))))
                            strToolTip = ""
                            intCnt00 = intCnt00 + IIf(Val(Trim(dtDtl.Rows(j).Item("Status"))) = 0, 1, 0)
                            intCnt20 = intCnt20 + IIf((Val(Trim(dtDtl.Rows(j).Item("Status"))) > 0) And (Val(Trim(dtDtl.Rows(j).Item("Status"))) <> 60) And (Val(Trim(dtDtl.Rows(j).Item("Status"))) <> 65), 1, 0)
                            'Response.Write("<td nowrap  rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderLeft BorderBottom XXSmall'>")
                            'Response.Write("<img src='" & strStatusValue & "' />")
                            'Response.Write("</td>")

                            ' Comment

                            'strValue = "javascript:jsCallMasterForm(" & Chr(34) & "COMMENTS" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," _
                            ' & Chr(34) & "85" & Chr(34) & "," _
                            '& Chr(34) & FrontObject.removeZeros(dtDtl.Rows(j).Item("pRowID"), 3) & Chr(34) & "," _
                            '& Chr(34) & strOptionID & Chr(34) & "," _
                            '& Chr(34) & "Buyer PO No. - " & Replace(Trim(dtDtl.Rows(j).Item("SampleNo")), "'", "&#39;") & "; " _
                            '& "Customer - " & Replace(Trim(dtDtl.Rows(j).Item("CustomerID")), "'", "&#39;") & Chr(34) & ")"

                            intAllCommentCount = 0 : intUnreadCommentCount = 0
                            strValue1 = POFxn.GetCommentIcon("85", Trim(dtDtl.Rows(j).Item("pRowID")), intAllCommentCount, intUnreadCommentCount, CommonFxn.User.ID)
                            strValue2 = IIf(intAllCommentCount < 1, "", IIf(intUnreadCommentCount < 1, "", Format(intUnreadCommentCount, "#") & " of ") & Format(intAllCommentCount, "#") & " ") & "Comments"
                            'Response.Write("<td nowrap  rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderBottom XXSmall'>")
                            'Response.Write("<img style='cursor: pointer' alt='" & strValue2 & "' src='" & strValue1 & "' onclick='" & strValue & "' />")
                            'Response.Write("</td>")

                            strValue = "javascript:jsCallMasterForm(" & Chr(34) & "ENCLOSURES" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," _
                                & Chr(34) & "85" & Chr(34) & "," & Chr(34) & "" & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & ")" '& "," _

                            'Response.Write("<td nowrap  rowspan='" & dtItem.Rows.Count & "' align='center' valign='top' class='BorderBottom BorderRight XXSmall'>")
                            ''If dtDtl.Rows(j).Item("EnclCount") > 0 Then
                            ''    strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/" & cmpID & "/sysimages/icon_saveall.gif"
                            ''    Response.Write("<img style='cursor: pointer' alt='" & Format(dtDtl.Rows(j).Item("EnclCount"), "0") & " Enclosure(s)' src='" & strValue1 & "' onclick='" & strValue & "'>")
                            ''Else
                            'Response.Write("&nbsp;")
                            ''End If
                            'Response.Write("</td>")

                            strDate = CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("recDt"), intDtFormat)
                            ' ------ Build Tooltip Text --------------------------------------------------
                            strItemBody = ""
                            strItemBody = "Equry ID - " & FrontObject.removeZeros(dtDtl.Rows(j).Item("pRowID"), 3) & "<br />"
                            If dtDtl.Rows(j).Item("Buyer") <> "" Then strItemBody &= "<b>Buyer:</b> " & Trim(dtDtl.Rows(j).Item("Buyer")) & "<br />"
                            If Trim(dtDtl.Rows(j).Item("recDt")) <> "" Then strItemBody &= "<b>Enqury Date:</b> " & strDate & "<br />"
                            If Trim(dtDtl.Rows(j).Item("companyName")) <> "" Then strItemBody &= "<b>Company:</b> " & Trim(dtDtl.Rows(j).Item("companyName")) & "<br />"

                            strToolTip = ""
                            strHdrMsg = dtDtl.Rows(j).Item("pRowID")
                            If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                                strToolTip = "title='header=[" & Replace(Trim(strHdrMsg), "'", "&#039;") & " &nbsp; " _
                                    & "<sup class=ErrorMessage>" & IIf(Val(dtDtl.Rows(j).Item("Status")) = 0, "Open", IIf(Val(dtDtl.Rows(j).Item("Status")) = 20, "Ready", IIf(Val(dtDtl.Rows(j).Item("Status")) = 50, "Cancel", "Closed"))) & "</sup>" _
                                    & "] " _
                                    & "body=[<span>" & strItemBody & "</span>]'"
                            End If

                            strValue1 = "javascript:jsCallMasterForm(" & Chr(34) & "Enqury" & Chr(34) & ", " & _
                                        "" & Chr(34) & Trim(dtDtl.Rows(j).Item("BuyerID")) & Chr(34) & "," & Chr(34) & intMode & Chr(34) & ", " & _
                                        "" & Chr(34) & strOptionID & Chr(34) & ")"

                            strOfferEnrty = " javascript:jsCallMasterForm(" & Chr(34) & "PRESALES_ProdOfferEntry" & Chr(34) & ", " & _
                                        "" & Chr(34) & Trim(dtDtl.Rows(j).Item("OfferId")) & Chr(34) & "," & Chr(34) & "2" & Chr(34) & "," & _
                                        "" & Chr(34) & "301007000" & Chr(34) & ")"

                            strlinnkOffr = "javascript:jsCallMasterForm(" & Chr(34) & "New_Offer" & Chr(34) & ", " & _
                                        "900011," & Chr(34) & intMode & Chr(34) & ", " & _
                                        "" & Chr(34) & "301007000" & Chr(34) & "," & Chr(34) & dtDtl.Rows(j).Item("pRowID") & Chr(34) & ")"
                            ' Enqury Date
                            Response.Write("<td " & strToolTip & " rowspan='" & dtItem.Rows.Count & "' align='Center'  valign='top' class='BorderRight BorderBottom questext2'>")
                            Response.Write("" & strDate & "")
                            Response.Write("</td>")


                            ' Enqury Source
                            Response.Write("<td " & strToolTip & " rowspan='" & dtItem.Rows.Count & "' align='Center'  valign='top' class='BorderRight BorderBottom questext2'>")
                            Response.Write(Trim(dtDtl.Rows(j).Item("EnquirySource")))
                            Response.Write("</td>")


                            'Buyer
                            Response.Write("<td " & strToolTip & " rowspan='" & dtItem.Rows.Count & "'  align='left' valign='top' class='BorderRight BorderBottom questext2'>")
                            Response.Write("<a class='questions'href='" & strValue1 & "'>" & Trim(dtDtl.Rows(j).Item("Buyer")) & "</a>")
                            Response.Write("&nbsp;</td>")

                            'Company Name
                            Response.Write("<td " & strToolTip & " rowspan='" & dtItem.Rows.Count & "'  align='left'  valign='top' class='BorderRight BorderBottom questext2'>")
                            Response.Write("<a class='questions' href='" & strValue1 & "'>" & Trim(dtDtl.Rows(j).Item("companyName")) & "</a>")
                            Response.Write("&nbsp;</td>")

                            ' Country
                            'Response.Write("<td " & strToolTip & " rowspan='" & dtItem.Rows.Count & "'  align='left'   valign='top' class='BorderRight BorderBottom'>")
                            'Response.Write("<a class='questions' href='" & strValue1 & "'>" & Trim(dtDtl.Rows(j).Item("Country")) & "</a>")
                            'Response.Write("&nbsp;</td>")

                            'Subject
                            'Response.Write("<td " & strToolTip & " rowspan='" & dtItem.Rows.Count & "'  align='left'   valign='top' class='BorderRight BorderBottom'>")
                            'Response.Write("<a class='questions' href='" & strValue1 & "'>" & Trim(dtDtl.Rows(j).Item("subject")) & "</a>")
                            'Response.Write("&nbsp;</td>")

                            'Action
                            'Response.Write("<td " & strToolTip & " rowspan='" & dtItem.Rows.Count & "'  align='left'   valign='top' class='BorderRight BorderBottom'>")
                            'Response.Write("<a class='questions' href='" & strlinnkOffr & "'>Genrate Quotation</a>")
                            'Response.Write("&nbsp;</td>")

                        End If
                        If blnHdrhasItem Then
                            strItemMst = "javascript:jsCallMasterForm(" & Chr(34) & "SET" & Chr(34) & ", " & _
                                        "" & Chr(34) & Trim(dtItem.Rows(intLoop).Item("ItemId")) & Chr(34) & ") "
                            strItemBody = ""
                            '------ToolTip-------------
                            strSiItemsBody = ""
                            If Trim(dtDtl.Rows(j).Item("pRowID")) <> "" Then strSiItemsBody &= "<b> Enqury No.:</b> " & Replace(Trim(dtDtl.Rows(j).Item("pRowID")), "'", "&#039;") & "<br />"
                            If dtItem.Rows(intLoop).Item("ItemCode") <> "" Then strSiItemsBody &= "<b>Item Code:</b> " & Trim(dtItem.Rows(intLoop).Item("ItemCode")) & "<br />"
                            'If dtItem.Rows(intLoop).Item("Particulars") <> "" Then strSiItemsBody &= "<b>Particulars:</b> " & Trim(dtItem.Rows(intLoop).Item("Particulars")) & "<br />"

                            strSiItemToolTip = ""
                            If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                                strSiItemToolTip = "title='header=[" & Replace(Trim(strHdrMsg), "'", "&#039;") & "&nbsp;" _
                                        & "<sup class=ErrorMessage>" & IIf(Val(dtDtl.Rows(j).Item("Status")) = 0, "Open", IIf(Val(dtDtl.Rows(j).Item("Status")) = 20, "Ready", IIf(Val(dtDtl.Rows(j).Item("Status")) = 50, "Cancel", "Closed"))) & "</sup>" _
                                        & "] " _
                                        & "body=[<span>" & strSiItemsBody & "</span>]'"
                            End If
                            'Image

                            Response.Write("<td  align=Left  valign=top class='BorderRight  BorderBottom' >")

                            strImgName = IIf(Trim(dtItem.Rows(intLoop).Item("ImageName")) = "", "spacer.gif", Trim(dtItem.Rows(intLoop).Item("ImageName")))
                            strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) _
                                   & "Images\" & strImgName
                            strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                                 "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(strValue, "/", "!~|") & _
                                 IIf(Trim(dtItem.Rows(intLoop).Item("ImageName")) = "", "&Width=10&Height=10", "&Width=120&Height=120")
                            Response.Write("<img src='" & strValue & "' style='cursor: pointer' alt='Item Images' " _
                                & " onclick='#' />")
                            Response.Write("&nbsp;</td>")

                            ' Item Code
                            Response.Write("<td " & strSiItemToolTip & " align='Left'  valign='top' class='BorderRight BorderBottom questext2' >")
                            Response.Write("<a class='questions'  href='" & strItemMst & "'>")
                            Response.Write(FrontObject.removeZeros(dtItem.Rows(intLoop).Item("ItemCode")))
                            Response.Write("</a>&nbsp;</td>")

                            ' Qty
                            Response.Write("<td " & strSiItemToolTip & " align='Right'  valign='top' class='BorderRight BorderBottom questext2' >")
                            Response.Write("<a class='questions'  href='" & strItemMst & "'>")
                            Response.Write(Format(dtItem.Rows(intLoop).Item("Qty"), "0.00"))
                            Response.Write("</a>&nbsp;</td>")

                            ' Patrticular
                            Response.Write("<td " & strSiItemToolTip & " align='Left'  valign='top' class='BorderRight BorderBottom questext2' style='width:20%'>")
                            Response.Write("<a class='questions'  href='" & strItemMst & "'>")
                            Response.Write("<div class='ViewMoreTxt'>" & Trim(dtItem.Rows(intLoop).Item("Particulars")) & "</div>")
                            Response.Write("</a>&nbsp;</td>")
                            'Price
                            If isPriceShow Then
                                Response.Write("<td " & strSiItemToolTip & " align='Left'  valign='top' class='BorderRight BorderBottom questext2' >")
                                Response.Write("<a class='questions'  href='" & strItemMst & "'>")
                                Response.Write("" & Trim(dtItem.Rows(intLoop).Item("Price")) & "")
                                Response.Write("</a>&nbsp;</td>")
                            End If

                        Else
                            'image
                            Response.Write("<td  align='Left'  valign='top' class='BorderRight BorderBottom questext2'>")
                            Response.Write("&nbsp;</td>")

                            ' Item Code
                            Response.Write("<td  align='Left'  valign='top' class='BorderRight BorderBottom questext2'>")
                            Response.Write("&nbsp;</td>")

                            ' Qty
                            Response.Write("<td  align='Center' valign='top' class='BorderRight BorderBottom questext2'>")
                            Response.Write("&nbsp;</td>")

                            ' Patrticulars
                            Response.Write("<td  align='Left'  valign='top'  class='BorderRight BorderBottom questext2'>")
                            Response.Write("&nbsp;</td>")
                            If isPriceShow Then
                                Response.Write("<td  align='Left'  valign='top'  class='BorderRight BorderBottom questext2'>")
                                Response.Write("&nbsp;</td>")
                            End If
                        End If

                        ' Quotation

                        If strSIRowID <> dtDtl.Rows(j).Item("pRowID") Then
                            If hidedropdownEnqryNav Then
                                Response.Write("<td align='center' rowspan='" & dtItem.Rows.Count & "' valign='top' class='BorderRight BorderBottom'>")
                                ' Remove Checkbox
                                If Trim(dtDtl.Rows(j).Item("OfferId")) = "" Then
                                    If Not blnFromMaster Then
                                        Response.Write("<a class='ErrorMessage XXSmall' href='" & strlinnkOffr & "'>Genrate Quotation</a>")
                                    End If

                                Else
                                    Dim offerref = Trim(FrontObject.removeZeros(dtDtl.Rows(j).Item("OfferId"), 5))
                                    Response.Write("<a class='ErrorMessage XXSmall' href='" & strOfferEnrty & "'>" & offerref & "</a>")
                                End If
                                'If (blnApprove Or blnDelete) Then
                                '    Response.Write("<input type='checkbox'  id='chkRemAdd_" & j & "' name='chkRemAdd_" & j & "'" & IIf((dtDtl.Rows(j).Item("Status") = "60" Or dtDtl.Rows(j).Item("Status") = "65"), "disabled", "") & " " & _
                                '                "   value='" & dtDtl.Rows(j).Item("Status") & "|" & dtDtl.Rows(j).Item("pRowID") & "|" & dtDtl.Rows(j).Item("pRowID") & "' />")
                                'End If
                                Response.Write("&nbsp;</td>")
                            End If
                        End If

                        strSIRowID = dtDtl.Rows(j).Item("pRowID")


                        Response.Write("<td align='center' rowspan='" & dtItem.Rows.Count & "' valign='top' class='BorderRight BorderBottom'><td>")
                        Response.Write("</tr>")
                    Next
                Next
                Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='" & dtDtl.Rows.Count & "' />")
                Response.Write("</table>")
            End If

            If blnFromMaster Then
                Dim sLink As String = ""

                Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

                Response.Write("<tr>")

                'Sr. No.
                Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver Bold XSmall BorderRightWhite questext2'>Sr. No.</td>")

                'Enqury No.
                Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver Bold XSmall BorderRightWhite questext2'>Enquiry No. </td>")

                'Enqury Date
                Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver Bold XSmall BorderRightWhite questext2'>Enquiry Date </td>")

                'Subject
                Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver Bold XSmall BorderRightWhite questext2'>Subject</td>")

                'Customer Name
                Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver Bold XSmall BorderRightWhite questext2'>Customer Name </td>")

                'Department
                Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver Bold XSmall BorderRightWhite questext2'>Department </td>")

                'MR
                Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver Bold XSmall BorderRightWhite questext2'>MR </td>")

                'Divison
                Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver Bold XSmall BorderRightWhite questext2'>Divison </td>")

                'Mode of communication
                Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver Bold XSmall BorderRightWhite questext2'>Mode of communication </td>")

                'Status
                Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver Bold XSmall BorderRightWhite questext2'>Status </td>")

                'Remove
                Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver Bold XSmall BorderRightWhite'>Select")
                Response.Write("<br /><input type='checkbox' name='chkAll' id='chkAll' value='1' onclick=SetArrayNValueByID('chkRemAdd','chk',this.checked,'hdCheckBoxCount',true) />")
                Response.Write("&nbsp;</td>")

                Response.Write("</tr>")

                Response.Write("<tr>")
                Response.Write("</tr>")

                For intLoop = 0 To dtDtl.Rows.Count - 1
                    sLink = "javascript:jsCallMasterForm(" & Chr(34) & "Enquiry" & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & "," & _
                                        Chr(34) & Trim(dtDtl.Rows(intLoop).Item("pRowID")) & Chr(34) & ")"

                    strDate = CommonFxn.DateCheck.DateToString(dtDtl.Rows(intLoop).Item("EnquiryDt"), 0)

                    Response.Write("<tr>")

                    'Sr. No.
                    Response.Write("<td align='Center' valign='top' class='BorderRight BorderBottom questext2'>&nbsp;")
                    Response.Write(intLoop + 1)
                    Response.Write("&nbsp;</td>")

                    'Enquiry No.
                    Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom questext2 Bold'>&nbsp;")
                    Response.Write("<a class='AncHomePage'href='" & sLink & "'>" & FrontObject.removeZeros(Trim(dtDtl.Rows(intLoop).Item("pRowID")), 3) & "</a>")
                    Response.Write("&nbsp;</td>")

                    'EnquiryDt
                    Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom questext2'>&nbsp;")
                    Response.Write("<a class='questions'href='" & sLink & "'>" & strDate & "</a>")
                    Response.Write("&nbsp;</td>")

                    'Subject
                    Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom questext2'>&nbsp;")
                    Response.Write("<a class='questions'href='" & sLink & "'>" & Trim(dtDtl.Rows(intLoop).Item("Subject")) & "</a>")
                    Response.Write("&nbsp;</td>")

                    'CustomerName
                    Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom questext2'>&nbsp;")
                    Response.Write("<a class='questions'href='" & sLink & "'>" & Trim(dtDtl.Rows(intLoop).Item("CustomerName")) & "</a>")
                    Response.Write("&nbsp;</td>")

                    'Department
                    Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom questext2'>&nbsp;")
                    Response.Write("<a class='questions'href='" & sLink & "'>" & Trim(dtDtl.Rows(intLoop).Item("DeptDescr")) & "</a>")
                    Response.Write("&nbsp;</td>")

                    'MRName
                    Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom questext2'>&nbsp;")
                    Response.Write("<a class='questions'href='" & sLink & "'>" & Trim(dtDtl.Rows(intLoop).Item("MRName")) & "</a>")
                    Response.Write("&nbsp;</td>")

                    'Division
                    Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom questext2'>&nbsp;")
                    Response.Write("<a class='questions'href='" & sLink & "'>" & Trim(dtDtl.Rows(intLoop).Item("Division")) & "</a>")
                    Response.Write("&nbsp;</td>")

                    'ModeofCommunication
                    Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom questext2'>&nbsp;")
                    Response.Write("<a class='questions'href='" & sLink & "'>" & Trim(dtDtl.Rows(intLoop).Item("ModeofCommunication")) & "</a>")
                    Response.Write("&nbsp;</td>")

                    'Status
                    Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom questext2'>&nbsp;")
                    Response.Write("<a class='questions'href='" & sLink & "'>" & Trim(dtDtl.Rows(intLoop).Item("StatusDescr")) & "</a>")
                    Response.Write("&nbsp;</td>")

                    ' Remove
                    Response.Write("<td align='center' valign='top' class='BorderRight BorderBottom questext2'>&nbsp;")
                    Response.Write("<input type='checkbox'  id='chkRemAdd_" & intLoop & "' name='chkRemAdd_" & intLoop & "'" & IIf(blnDelete, "", " disabled ") & _
                                "   value='" & dtDtl.Rows(intLoop).Item("Status") & "|" & dtDtl.Rows(intLoop).Item("pRowID") & "' />")
                    Response.Write("&nbsp;</td>")

                    Response.Write("</tr>")
                Next
                Response.Write("<tr>")
                Response.Write("<td colspan='10'>")
                Response.Write("<input id='btnDelete' class='InputButtonBorder XXSmall' style='width:80px; float:right; height:20px; margin-left:2px;' onclick='javascript:BulkAction(70," & Chr(34) & "Delete" & Chr(34) & ");' type='button' value='Delete' name='btnDelete' />")
                Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='" & dtDtl.Rows.Count & "' />")
                Response.Write("</td>")
                Response.Write("</tr>")
                Response.Write("</table>")

            End If
        End Sub
#End Region

#Region " Delete, Cancel, Close, Rework "
        Private Sub btnBulkUpdate_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnBulkUpdate.ServerClick
            Dim i, iAction As Int16
            Dim strTemp, arrCheck(), arrChk() As String
            If Trim(Request("hdBulkActionParameter")) = "" Then Exit Sub
            strTemp = ""
            iAction = Val(Request("hdBulkActionType"))
            arrCheck = Split(Trim(Request("hdBulkActionParameter")), "~")
            If blnFromMaster Then
                For i = 0 To arrCheck.Length - 1
                    arrChk = Split(arrCheck(i), "|")
                    If iAction = 70 Then
                        strTemp = RemoveEnquiry(arrChk(1))
                    End If
                    strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") & IIf(Trim(strTemp) <> "", 0, 1) & "`" & arrChk(1)
                Next
            Else
                For i = 0 To arrCheck.Length - 1
                    arrChk = Split(arrCheck(i), "|")
                    If arrChk(0) <> 60 And arrChk(0) <> 65 Then ' if dispatched or deliverd then not remove,ready,rework
                        If iAction = 7 Then
                            strTemp = POFxn.RemoveSample_Invoice(arrCheck(i))
                        ElseIf iAction = 20 Or iAction = 0 Then
                            strTemp = POFxn.SaveSample_InvoiceStatus(arrCheck(i), iAction, Trim(Request("hdCancelReason")))
                            strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") _
                                                   & IIf(Trim(strTemp) <> "", 0, 1) & "`" & arrChk(2)
                        End If
                    End If
                Next
            End If

            dtDtl = FillData()
        End Sub

        Private Function RemoveEnquiry(ByVal pRowID As String) As String
            Dim intCanDelete As Int16
            Dim strQry As String

            intCanDelete = CommonFxn.ExecuteQuery("BEGIN TRAN")

            '--------------- Enclosures ------------------
            If intCanDelete >= 0 Then
                strQry = "Delete Enclosures Where (ContextType = '97' Or ContextType = '98') " & _
                    "                           AND ContextID in (Select pRowID From EnquiryFollowUp Where EnquiryID = '" & pRowID & "')"
                intCanDelete = CommonFxn.ExecuteQuery(strQry, pRowID, "Deletion of Enclosures", "Enquiry FollowUp Enclosures")
            End If

            '--------------- Enquiry FollowUp ------------
            If intCanDelete >= 0 Then
                strQry = "Delete EnquiryFollowUp Where EnquiryID ='" & pRowID & "'"
                intCanDelete = CommonFxn.ExecuteQuery(strQry, pRowID, "Deletion of FollowUp", "EnquiryFollowUp")
            End If

            '---------------- Enquiry --------------------
            If intCanDelete >= 0 Then
                strQry = "Delete Enqury Where pRowID = '" & pRowID & "'"
                intCanDelete = CommonFxn.ExecuteQuery(strQry, pRowID, "Deletion of Enqury", "Enqury")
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

        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            tblError.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub

#Region " Client Side Script"
        Private Sub BuildClientSideScript()
            Dim sbScript As New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.EnquryNav,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")

            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('ENQURYNAV', EnquryNav, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)

            '---------- Global Variable Intialization for C1 Wondow Object ----------------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '------------------------------------------------------------------------------

            ' -------------------- Page Load ----------------------------------------------

            sbScript.Append("function pload() { " & vbNewLine)
            If Trim(strRemoveStatus) <> "" Then
                sbScript.Append("   setTimeout('jsShowRemoveList(" & Chr(34) & FrontObject.FixURL(Trim(strRemoveStatus), False) & Chr(34) & ")', 500);" & vbNewLine)
            End If
            sbScript.Append("} " & vbNewLine)
            ' -----------------------------------------------------------------------------

            ' ---- Save Values ------------------------------------------------------------
            sbScript.Append("function BulkAction(iAction, sAction) {" & vbNewLine)
            sbScript.Append("   var iLen, str = '';" & vbNewLine)
            sbScript.Append("   iLen = getInteger(GetValueByID('hdCheckBoxCount'));" & vbNewLine)

            sbScript.Append("   for( i = 0; i < iLen; i++) {" & vbNewLine)
            sbScript.Append("       if(GetValueByID('chkRemAdd_' + i, 'chk')){" & vbNewLine)
            sbScript.Append("           str += (IsBlank(str) ? '' : '~') + GetValueByID('chkRemAdd_' + i);" & vbNewLine)
            sbScript.Append("       }" & vbNewLine)
            sbScript.Append("   } // for " & vbNewLine)

            sbScript.Append("   if(IsBlank(str)) { " & vbNewLine)
            sbScript.Append("       alert('Please select at least one Invoice No.'); return; }" & vbNewLine)

            sbScript.Append("   if(!confirm('Are you sure to ' + sAction + ' the selected Enquiry?')) return;" & vbNewLine)

            sbScript.Append("   SetValueByID('hdBulkActionType', '', iAction);" & vbNewLine)
            sbScript.Append("   SetValueByID('hdBulkActionParameter', '', str);" & vbNewLine)
            sbScript.Append("   SetAttributeByID('" & btnBulkUpdate.ClientID & "', '', 'click', '');" & vbNewLine)
            sbScript.Append("   return;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class
End Namespace
