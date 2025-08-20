Namespace BuyerEaseBH
    Partial Class ProductOfferNAV
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public Dataset As New DataSet
        Public dtDtl, dtItem As DataTable
        Public blnAdd, blnEdit, blnApprove, blnDelete, blnView As Boolean
        Public strOptionID, strStyleID, strParamString, strParamText, arrParamString(), strPOTypes, strRemoveStatus, strCriteria As String
        'Public strCaptionConfigPrefix As String
        Public intDtFormat, intMode, intLoadUserSelection As Integer
        Public intPageSize, intSelectedPage, intTotalPages As Integer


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
            Ajax.Utility.RegisterTypeForAjax(GetType(ProductOfferNAV))

            'Put user code to initialize the page here
            '==================================================================================================
            Dim intLoop As Integer
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strRemoveStatus = ""
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            intMode = intLoadUserSelection = 0
            strOptionID = Trim(Request("OptionID"))
            strPOTypes = Trim(Request("POTypes"))

            strParamString = Trim(Request("ParamInfo"))
            strParamText = Trim(Request("ParamText"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            '==================================================================================================
           
            'Initialize user rights
            '==================================================================================================
            blnAdd = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001")
            blnEdit = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")
            blnView = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "016")
            blnApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020")
            blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")
            '==================================================================================================

            'Work on Paging 
            '==================================================================================================
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            '==================================================================================================

            ' -- Advance Search String -----------------------------------------
            If intLoadUserSelection > 0 Then strParamString = FrontObject.LoadUserSelection("009", strParamText)
            strStyleID = Trim(Request("hdStyleID"))
            If Trim(Replace(Request("hdParam"), "$", "'")) <> "" Then strParamString = Trim(Replace(Request("hdParam"), "$", "'"))
            If Trim(Trim(Request("hdParamText"))) <> "" Then strParamText = Trim(Request("hdParamText"))
            arrParamString = strParamString.Split("|")
            If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)
            For intLoop = 81 To 119
                If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                    arrParamString(intLoop) = "'" & arrParamString(intLoop) & "'"
                End If
            Next
            ' --------------------------------------------------------------

            ' --------------------------------------------------------------
            If Not Page.IsPostBack Then
                btnSearchGo_ServerClick(sender, e)
            End If
            dtDtl = FillData()

            intMode = IIf(blnEdit, 2, IIf(blnAdd, 1, 0))
            ErrorCode2Msg()
        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            txtSearch.Visible = True
            btnSearchGo.Style.Add("visibility", "")
            BuildClientSideScript()
        End Sub

        Private Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick
            intSelectedPage = 0
        End Sub
#End Region

#Region " Fill Data "
        Private Function FillData(Optional ByVal strList As String = "") As DataTable
            Dim strSql, strValue As String
            ' ---------------------------------------------------------------------------
            strSql = "Select PoOfHdr.pRowID, PoOfHdr.OfferNo As OfferNo, PoOfHdr.OfferName As OfferName, " & _
                " PoOfHdr.OfferDt, ISNULL(PoOfHdr.OfferValidDt,'') as OfferValidDt, " & _
                " PoOfHdr.CustomerID, ISNULL(Cust.DisplayName,'') as Customer, " & _
                " ISNULL(PoOfHdr.BuyerID,'') As BuyerID, ISNULL(AssoBuy.DisplayName,'') as BuyerDescr, " & _
                " ISNULL(GenDept.MainDescr,'') as CustomerDepartment, " & _
                " PoOfHdr.VendorID, ISNULL(Ven.DisplayName,'') as Vendor, " & _
                " ISNULL(Co.DisplayName,'') as CompanyName, " & _
                " ISNULL(Mer.DisplayName,'') as Merchendiser, " & _
                " ISNULL(Team.TeamDescr,'') as TeamDescr, ISNULL(teamCo.UserName,'') as Coordinator, " & _
                " ISNULL(umMR.UserName,'') as MR,  " & _
                " ISNULL(GenC.MainDescr,'') as CurrencyDescr, ISNULL(GenP.MainDescr,'') as PriceTermDescr, " & _
                " ISNULL(GenPay.MainDescr, '') as PaymentDescr, ISNULL(GenSea.MainDescr, '') as SeasonDescr, " & _
                " ISNULL(PoOfHdr.Status,0) as Status, PoOfHdr.OfferDt, PoOfHdr.OfferValidDt , "

            strSql &= " (Select Count(*) from Enclosures e1 Where e1.ContextType = '86' And e1.ContextID = PoOfHdr.pRowID) As EnclCount, " & _
                " ISNULL(um.UserName,'') As recUserName, 0 as recDirty " & _
                " From Product_OfferHdr PoOfHdr " & _
                " Inner Join AssoHeader Cust On Cust.pRowID = PoOfHdr.CustomerID " & _
                " Left Join AssoHeader Ven On Ven.pRowID = PoOfHdr.VendorID " & _
                " Left Join AssoHeader Co On Co.pRowID = PoOfHdr.CompanyID " & _
                " Left Join TeamHdr Team On Team.pRowID = PoOfHdr.TeamID " & _
                " Left Join UserMaster teamCO On teamCO.pUserID = team.CoUserID " & _
                " Left Join SubTeamHeader umMR on umMR.pRowID = PoOfHdr.MRTeam " & _
                " Left Join AssoContact AssoBuy On AssoBuy.pRowID = PoOfHdr.BuyerID   And AssoBuy.ContType <= '30' " & _
                " Left Join AssoDepartment aDept On aDept.pRowID = PoOfHdr.DeptID " & _
                " Left Join GenMst GenDept On GenDept.pGenRowID = aDept.DeptID " & _
                " Left Join AssoContact Mer On Mer.pRowID = PoOfHdr.MerchID " & _
                " Left Join GenMst GenC On GenC.pGenRowID = PoOfHdr.CurrencyID " & _
                " Left Join GenMst GenP On GenP.pGenRowID = PoOfHdr.PriceTermID " & _
                " Left Join GenMst GenPay On GenPay.pGenRowID = PoOfHdr.PaymentID " & _
                " Left Join GenMst GenSea On GenSea.pGenRowID = PoOfHdr.SeasonID " & _
                " Left Join UserMaster um On um.pUserID = PoOfHdr.recUser " & _
                " Where 1=1 "

            If strList <> "" Then strSql &= " And " & strList

            ' -- Quick Search ----------------------------------------
            If Trim(txtSearch.Value) <> "" Or Trim(arrParamString(47)) <> "" Then
                strValue = IIf(Trim(txtSearch.Value) <> "", Trim(txtSearch.Value), Trim(arrParamString(47)))
                strSql &= "AND ( PoOfHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or PoOfHdr.OfferNo like '%" & Replace(Trim(strValue), "'", "") & "%' ) "
            End If
            If Trim(arrParamString(2)) <> "" Then strSql &= " And  PoOfHdr.OfferDt >=" + CommonFxn.DateCheck.GetStr2DateToSave(Replace(arrParamString(2), "'", ""), intDtFormat) + ""
            If Trim(arrParamString(3)) <> "" Then strSql &= " And  PoOfHdr.OfferDt <=" + CommonFxn.DateCheck.GetStr2DateToSave(Replace(arrParamString(3), "'", ""), intDtFormat) + ""

            If Trim(arrParamString(23)) <> "" Then strSql &= " And  PoOfHdr.CompanyID ='" + arrParamString(23) + "'"
            If Trim(arrParamString(26)) <> "" And Val(Trim(arrParamString(26))) <> 99 Then strSql &= " And  PoOfHdr.Status =" + arrParamString(26) + ""
          
            If Trim(arrParamString(81)) <> "" Then strSql &= FrontObject.GetMultiSelectionHelp("POOfHdr.CustomerID", Trim(arrParamString(81)))
            If Trim(arrParamString(82)) <> "" Then strSql &= FrontObject.GetMultiSelectionHelp("POOfHdr.pRowID", "(Select OfferHdrID From Product_OfferDtl Where VendorID = " & Trim(arrParamString(82)) & ")")
            If Trim(arrParamString(83)) <> "" Then strSql &= FrontObject.GetMultiSelectionHelp("POOfHdr.SeasonID", Trim(arrParamString(83)))
            If Trim(arrParamString(84)) <> "" Then strSql &= FrontObject.GetMultiSelectionHelp("POOfHdr.CurrencyID", Trim(arrParamString(84)))
            If Trim(arrParamString(85)) <> "" Then strSql &= FrontObject.GetMultiSelectionHelp("POOfHdr.PriceTermID", Trim(arrParamString(85)))
            If Trim(arrParamString(86)) <> "" Then strSql &= FrontObject.GetMultiSelectionHelp("POOfHdr.PaymentID", Trim(arrParamString(86)))

            ' --------------------------------------------------------

            strSql &= " Order By POOfHdr.pRowID Desc"
            Dataset = CommonFxn.GetData(strSql)
            FillData = Dataset.Tables(0)


            ' --- Compute Total Number of Pages ----------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(Dataset.Tables(0).Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' --------------------------------------------------------
        End Function

        Public Sub FillGrid()
            If IsNothing(dtDtl) Then Exit Sub
            If dtDtl.Rows.Count < 1 Then Exit Sub

            FillGridList() ' Classic View
        End Sub

        Private Sub FillGridList()
            Dim strSql, strStatusValue, strValue, strValue1, strValue2, strItmHdrMsg, strPORowID, strSetRowID As String
            Dim strPORef, strItemRef, strItemBody, strToolTip, strPoItemsBody, strPoItemToolTip, strImgName As String
            Dim j, intLoop, intApproved, intPending, intUnreadCommentCount, intAllCommentCount, ColCount As Integer
            Dim blnHdrhasItem, blnDepartment, blnVendor, blnteam, blnbuyer As Boolean
            ColCount = 7
            blnDepartment = dtDtl.Select("CustomerDepartment <> ''").Length > 0
            'blnVendor = dtDtl.Select("Vendor <> ''").Length > 0
            blnVendor = True
            blnteam = dtDtl.Select("TeamDescr <> ''").Length > 0
            blnbuyer = dtDtl.Select("BuyerID <> ''").Length > 0

            If blnDepartment Then ColCount = ColCount + 1
            If blnbuyer Then ColCount = ColCount + 1
           
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            '------------ Header--------------------------------------------------------
            Response.Write("<tr>")

            'Offer Details
            Response.Write("<td nowrap  align='center' valign='middle' colspan='" & ColCount & "'  class='silver Bold XSmall BorderRightWhite BorderBottomWhite'>")
            Response.Write("Offer Details</td>")

            'Team
            If blnteam Then
                Response.Write("<td nowrap  align='center' valign='middle' colspan='2' class='silver Bold XSmall BorderRightWhite BorderBottomWhite'>")
                Response.Write("Team</td>")
            End If

            'Items
            Response.Write("<td nowrap  align='center' valign='middle' colspan='" & 5 + IIf(Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~26")) > 0, 1, 0) & "' class='silver Bold XSmall BorderRightWhite BorderBottomWhite'>")
            Response.Write("Items</td>")

            'Remove

            Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver Bold XSmall BorderRightSilver'>Select")
            If (blnApprove Or blnDelete) Then
                Response.Write("<br /><input type='checkbox' name='chkAll' id='chkAll' value='1' onclick=javaScript:SetArrayNValueByID('chkRemAdd','chk',this.checked,'hdCheckBoxCount',true) />")

            End If

            Response.Write("&nbsp;</td>")

            Response.Write("</tr>")

            Response.Write("<tr>")

            'Offer No
            Response.Write("<td nowrap align='center' valign='middle' colspan='3' class='silver BorderLeftSilver BorderRightWhite Bold XSmall'>&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XSmall BorderRightWhite'>Offer No.</td>")

            'Offer Name
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XSmall BorderRightWhite'>Offer Name</td>")

            ' Customer
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XSmall BorderRightWhite'>")
            Response.Write("Customer </td>")

            If blnDepartment Then
                ' Customer's Department
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XSmall BorderRightWhite'>")
                Response.Write("Department</td>")
            End If

            If blnbuyer Then
                ' Buyer
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XSmall BorderRightWhite'>")
                Response.Write("Buyer</td>")
            End If

            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XSmall BorderRightWhite'>")
            Response.Write("Season</td>")

            If blnteam Then
                ' MR 
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XSmall BorderRightWhite'>")
                Response.Write("MR</td>")

                ' Coordinator 
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XSmall BorderRightWhite'>")
                Response.Write("Coordinator</td>")
            End If

            ' Vendor
            If blnVendor Then
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XSmall BorderRightWhite'>")
                Response.Write(" Vendor </td>")
            End If

            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~26")) > 0 Then
                Response.Write("<td nowrap  align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite '>")
                Response.Write("Item</td>")
            End If
            Response.Write("<td nowrap  align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite '>")
            Response.Write("Item Code</td>")
            Response.Write("<td nowrap  align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite '>")
            Response.Write("Patrticulars</td>")
            Response.Write("<td nowrap  align='center' valign='middle'  class='silver Bold XXSmall BorderRightWhite '>")
            Response.Write("Rate</td>")
            Response.Write("<td nowrap  align='center' valign='middle'  class='silver Bold XXSmall BorderRightWhite '>")
            Response.Write("Quantity</td>")

            Response.Write("</tr>")

            ' ------------------------------------------------------------------------------------------

            '----------------------------- Columns Value -----------------------------------------------
            strPORowID = "" : strPORef = "" : strSetRowID = ""
            Dim intStartRow As Integer

            intStartRow = (intSelectedPage * intPageSize)

            For j = intStartRow To dtDtl.Rows.Count - 1
                If j >= ((intSelectedPage + 1) * intPageSize) Then Exit For

                If Val(dtDtl.Rows(j).Item("Status")) > 0 Then
                    intApproved += 1
                Else : intPending += 1
                End If

                ' -- Load PO Item Details ------------------------------------------
                strSql = "Select pdtl.pRowID, pdtl.StyleID, pdtl.OfferHdrID, " & _
                        " im.itemNo, ISNULL(im.IntroCode, '') As IntroCode, pdtl.StyleRefNo, ISNULL(pdtl.Particulars,'') As Particulars,  ISNULL(im.ImageName,'') as ImageName, " & _
                        " ISNULL(pdtl.SampleRequestID,'') as SRID, ISNULL(pdtl.Rate,0) As Rate, ISNULL(pdtl.Qty,0) as Qty, clr.MainDescr as ColorDescr, " & _
                        " pdtl.VendorID, ISNULL(Ven.DisplayName,'') as Vendor " & _
                        " FROM Product_OfferDtl pdtl " & _
                        " Inner join ItemMst im on im.pRowID=pdtl.StyleID " & _
                        " Left join genMst clr on clr.pGenrowID=pdtl.ColorID " & _
                        " Left Join AssoHeader Ven On Ven.pRowID = pdtl.VendorID " & _
                        " Where pdtl.OfferHdrID = '" & dtDtl.Rows(j).Item("pRowID") & "' " & _
                        " Order By pdtl.StyleID"
                Dataset = CommonFxn.GetData(strSql)
                dtItem = Dataset.Tables(0)
                ' ------------------------------------------------------------------

                ' ------------------------------------------------------------------
                blnHdrhasItem = dtItem.Rows.Count > 0
                For intLoop = 0 To Math.Max(1, dtItem.Rows.Count) - 1
                    Response.Write("<tr>")
                    If strPORowID <> dtDtl.Rows(j).Item("pRowID") Then
                        ' Icon
                        strStatusValue = IIf(Val(Trim(dtDtl.Rows(j).Item("Status"))) > 0, IIf(Val(Trim(dtDtl.Rows(j).Item("Status"))) = 20, FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.FlagYellow), FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CloseBlue)), "")

                        strToolTip = ""
                        If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                            strToolTip = " title='header=[" & Replace(Trim(dtDtl.Rows(j).Item("OfferNo")), "'", "''") & "]'"
                        End If
                        'strStatusValue &= "_black"
                        Response.Write("<td nowrap  rowspan='" & Math.Max(dtItem.Rows.Count, 1) & "' align='center' valign='top' class='BorderLeft BorderRight BorderBottom XXSmall'>")
                        If Val(Trim(dtDtl.Rows(j).Item("Status"))) > 0 Then
                            Response.Write("<img alt='Flag' src='" & strStatusValue & "' />")
                        Else
                            Response.Write("&nbsp;")
                        End If

                        ' Comment
                        strValue = "javascript:jsCallMasterForm(" & Chr(34) & "COMMENTS" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," _
                                                   & Chr(34) & "86" & Chr(34) & "," _
                                                   & Chr(34) & FrontObject.removeZeros(dtDtl.Rows(j).Item("OfferNo"), 3) & Chr(34) & "," _
                                                   & Chr(34) & strOptionID & Chr(34) & "," _
                                                   & Chr(34) & "Offer No. - " & Replace(Trim(dtDtl.Rows(j).Item("OfferNo")), "'", "&#39;") & "; " _
                                                           & "Customer - " & Replace(Trim(dtDtl.Rows(j).Item("CustomerID")), "'", "&#39;") & "; " _
                                                           & "Vendor - " & Replace(Trim(dtDtl.Rows(j).Item("Vendor")), "'", "&#39;") & Chr(34) & ")"

                        intAllCommentCount = 0 : intUnreadCommentCount = 0
                        strValue1 = POFxn.GetCommentIcon("86", Trim(dtDtl.Rows(j).Item("pRowID")), intAllCommentCount, intUnreadCommentCount, CommonFxn.User.ID)
                        strValue2 = IIf(intAllCommentCount < 1, "", IIf(intUnreadCommentCount < 1, "", Format(intUnreadCommentCount, "#") & " of ") & Format(intAllCommentCount, "#") & " ") & "Comments"
                        Response.Write("<td nowrap rowspan='" & Math.Max(dtItem.Rows.Count, 1) & "' align='center' valign='top' class='BorderBottom BorderRight XXSmall'>")
                        Response.Write("<img style='cursor: pointer' alt='" & strValue2 & "' src='" & strValue1 & "' onclick='" & strValue & "' />")
                        Response.Write("</td>")

                        ' Enclosures
                        Response.Write("<td nowrap rowspan='" & Math.Max(dtItem.Rows.Count, 1) & "' align='center' valign='top' class='BorderBottom BorderRight XXSmall'>")
                        If dtDtl.Rows(j).Item("EnclCount") > 0 Then
                            strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/icon_saveall.gif"
                            Response.Write("<img style='cursor: pointer' alt='" & Format(dtDtl.Rows(j).Item("EnclCount"), "0") & " Enclosure(s)' src='" & strValue1 & "' onclick='javascript:jsCallMasterForm(" & Chr(34) & "ENCLOSURES" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & ", 86) ' />")
                        Else
                            Response.Write("&nbsp;")
                        End If
                        Response.Write("</td>")

                        ' ------ Build Tooltip Text --------------------------------------------------
                        strItemBody = ""
                        strItemBody = "Offer ID - " & FrontObject.removeZeros(dtDtl.Rows(j).Item("pRowID"), 3) & "<br />"
                        If Trim(dtDtl.Rows(j).Item("OfferNo")) <> "" Then strItemBody &= "<b> Offer No.:</b> " & Replace(Trim(dtDtl.Rows(j).Item("OfferNo")), "'", "&#039;") & "<br />"
                        If Trim(dtDtl.Rows(j).Item("OfferDt")) <> "" Then strItemBody &= "<b>Date:</b> " & Format(dtDtl.Rows(j).Item("OfferDt"), "MMM d, yyyy") & "<br />"
                        If Trim(dtDtl.Rows(j).Item("OfferValidDt")) <> "" Then strItemBody &= "<b>Validity:</b> " & Format(dtDtl.Rows(j).Item("OfferValidDt"), "MMM d, yyyy") & "<br />"
                        If dtDtl.Rows(j).Item("Customer") <> "" Then strItemBody &= "<b>Customer:</b> " & Replace(Trim(dtDtl.Rows(j).Item("Customer")), "'", "&#039;") & "<br />"
                        If Trim(dtDtl.Rows(j).Item("Vendor")) <> "" Then strItemBody &= "<b>Vendor:</b> " & Replace(Trim(dtDtl.Rows(j).Item("Vendor")), "'", "&#039;") & "<br />"
                        If Trim(dtDtl.Rows(j).Item("BuyerDescr")) <> "" Then strItemBody &= "<b>Buyer:</b> " & Replace(Trim(dtDtl.Rows(j).Item("BuyerDescr")), "'", "&#039;") & "<br />"
                        If dtDtl.Rows(j).Item("CustomerDepartment") <> "" Then strItemBody &= "<b>Department:</b> " & Replace(Trim(dtDtl.Rows(j).Item("CustomerDepartment")), "'", "&#039;") & "<br />"
                        If Trim(dtDtl.Rows(j).Item("Coordinator")) <> "" Then strItemBody &= "<b>Coordinator:</b> " & Replace(Trim(dtDtl.Rows(j).Item("Coordinator")), "'", "&#039;") & "<br />"
                        If Trim(dtDtl.Rows(j).Item("TeamDescr")) <> "" Then strItemBody &= "<b>Team:</b> " & Replace(Trim(dtDtl.Rows(j).Item("TeamDescr")), "'", "&#039;") & "<br />"
                        If Trim(dtDtl.Rows(j).Item("PriceTermDescr")) <> "" Then strItemBody &= "<b>Price Term:</b> " & Trim(dtDtl.Rows(j).Item("PriceTermDescr")) & "<br />"
                        If Trim(dtDtl.Rows(j).Item("PaymentDescr")) <> "" Then strItemBody &= "<b>Payment Term:</b> " & Trim(dtDtl.Rows(j).Item("PaymentDescr")) & "<br />"
                        If Trim(dtDtl.Rows(j).Item("PaymentDescr")) <> "" Then strItemBody &= "<b>Payment Term:</b> " & Trim(dtDtl.Rows(j).Item("PaymentDescr")) & "<br />"
                        If Trim(dtDtl.Rows(j).Item("SeasonDescr")) <> "" Then strItemBody &= "<b>Season:</b> " & Trim(dtDtl.Rows(j).Item("SeasonDescr")) & "<br />"

                        strToolTip = ""
                        If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                            strToolTip = "title='header=[Product Offer &nbsp; " _
                                & "<sup class=ErrorMessage>" & IIf(Val(dtDtl.Rows(j).Item("Status")) = 0, "Open", IIf(Val(dtDtl.Rows(j).Item("Status")) = 20, "Approved", "")) & "</sup>] " _
                                & "body=[<span>" & strItemBody & "</span>]'"
                        End If

                        'OfferNumber
                        Response.Write("<td " & strToolTip & " rowspan='" & Math.Max(dtItem.Rows.Count, 1) & "' align='left'  valign='top' class='BorderRight BorderBottom'>")
                        Response.Write("<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "PRESALES_ProdOfferEntry" & Chr(34) & ", " & Chr(34) & Trim(dtDtl.Rows(j).Item("prowId")) & Chr(34) & "," & Chr(34) & IIf(blnEdit, "2", "0") & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & ")'>" & Trim(dtDtl.Rows(j).Item("OfferNo")) & "</a>")
                        Response.Write("</td>")

                        'OfferName
                        Response.Write("<td " & strToolTip & " rowspan='" & Math.Max(dtItem.Rows.Count, 1) & "' align='left'  valign='top' class='BorderRight BorderBottom'>")
                        Response.Write("<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "PRESALES_ProdOfferEntry" & Chr(34) & ", " & Chr(34) & Trim(dtDtl.Rows(j).Item("prowId")) & Chr(34) & "," & Chr(34) & IIf(blnEdit, "2", "0") & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & ")'>" & Trim(dtDtl.Rows(j).Item("OfferName")) & "</a>")
                        Response.Write("</td>")

                        ' Customer
                        Response.Write("<td " & strToolTip & " rowspan='" & Math.Max(dtItem.Rows.Count, 1) & "'  align='left' valign='top' class='BorderRight BorderBottom'>")
                        Response.Write("<a class='questions'href='javascript:jsCallMasterForm(" & Chr(34) & "PRESALES_ProdOfferEntry" & Chr(34) & ", " & Chr(34) & Trim(dtDtl.Rows(j).Item("prowId")) & Chr(34) & "," & Chr(34) & IIf(blnEdit, "2", "0") & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & ")'>" & Trim(dtDtl.Rows(j).Item("Customer")) & "</a>")
                        Response.Write("&nbsp;</td>")

                        ' Department
                        If blnDepartment Then
                            'Customer Department
                            Response.Write("<td " & strToolTip & " rowspan='" & Math.Max(dtItem.Rows.Count, 1) & "'  align='left'  valign='top' class='BorderRight BorderBottom'>")
                            Response.Write("<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "PRESALES_ProdOfferEntry" & Chr(34) & ", " & Chr(34) & Trim(dtDtl.Rows(j).Item("prowId")) & Chr(34) & "," & Chr(34) & IIf(blnEdit, "2", "0") & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & ")'>" & Trim(dtDtl.Rows(j).Item("CustomerDepartment")) & "</a>")
                            Response.Write("&nbsp;</td>")
                        End If

                        ' Buyer
                        If blnbuyer Then
                            Response.Write("<td " & strToolTip & " rowspan='" & Math.Max(dtItem.Rows.Count, 1) & "'  align='left'   valign='top' class='BorderRight BorderBottom'>")
                            Response.Write("<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "PRESALES_ProdOfferEntry" & Chr(34) & ", " & Chr(34) & Trim(dtDtl.Rows(j).Item("prowId")) & Chr(34) & "," & Chr(34) & IIf(blnEdit, "2", "0") & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & ")'>" & Trim(dtDtl.Rows(j).Item("BuyerDescr")) & "</a>")
                            Response.Write("&nbsp;</td>")
                        End If

                        Response.Write("<td " & strToolTip & " rowspan='" & Math.Max(dtItem.Rows.Count, 1) & "'  align='left'  valign='top' class='BorderRight BorderBottom'>")
                        Response.Write("<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "PRESALES_ProdOfferEntry" & Chr(34) & ", " & Chr(34) & Trim(dtDtl.Rows(j).Item("prowId")) & Chr(34) & "," & Chr(34) & IIf(blnEdit, "2", "0") & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & ")'>" & Trim(dtDtl.Rows(j).Item("SeasonDescr")) & "</a>")
                        Response.Write("&nbsp;</td>")

                        ' MR
                        If blnteam Then
                            Response.Write("<td " & strToolTip & " rowspan='" & Math.Max(dtItem.Rows.Count, 1) & "'  align='left'  valign='top' class='BorderRight BorderBottom'>")
                            Response.Write("<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "PRESALES_ProdOfferEntry" & Chr(34) & ", " & Chr(34) & Trim(dtDtl.Rows(j).Item("prowId")) & Chr(34) & "," & Chr(34) & IIf(blnEdit, "2", "0") & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & ")'>" & Trim(dtDtl.Rows(j).Item("MR")) & "</a>")
                            Response.Write("&nbsp;</td>")

                            Response.Write("<td " & strToolTip & " rowspan='" & Math.Max(dtItem.Rows.Count, 1) & "'  align='left'  valign='top' class='BorderRight BorderBottom'>")
                            Response.Write("<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "PRESALES_ProdOfferEntry" & Chr(34) & ", " & Chr(34) & Trim(dtDtl.Rows(j).Item("prowId")) & Chr(34) & "," & Chr(34) & IIf(blnEdit, "2", "0") & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & ")'>" & Trim(dtDtl.Rows(j).Item("Coordinator")) & "</a>")
                            Response.Write("&nbsp;</td>")
                        End If
                    End If

                    If blnHdrhasItem Then
                        strSetRowID = "" : strItemRef = "" : strItemBody = ""
                        '------ToolTip-------------
                        strPoItemsBody = ""
                        strItmHdrMsg = " Offer No.: " & Replace(Trim(dtDtl.Rows(j).Item("OfferNo")), "'", "&#039;") & " "
                        If dtItem.Rows(intLoop).Item("itemNo") <> "" Then strPoItemsBody &= "<b>Item No.:</b> " & Trim(dtItem.Rows(intLoop).Item("itemNo")) & "<br />"
                        If dtItem.Rows(intLoop).Item("Particulars") <> "" Then strPoItemsBody &= "<b>Particulars:</b> " & Trim(dtItem.Rows(intLoop).Item("Particulars")) & "<br />"
                        If dtItem.Rows(intLoop).Item("Qty").ToString() <> "" Then strPoItemsBody &= "<b>Qty:</b> " & Trim(Format(dtItem.Rows(intLoop).Item("Qty"), "##,###.##")) & "<br />"
                        If dtItem.Rows(intLoop).Item("Rate").ToString() <> "" Then strPoItemsBody &= "<b>Rate:</b> " & Trim(Format(dtItem.Rows(intLoop).Item("Rate"), "##,###.##")) & "<br />"
                        If dtItem.Rows(intLoop).Item("Qty").ToString() <> "" Then strPoItemsBody &= "<b>Qty:</b> " & Trim(Format(dtItem.Rows(intLoop).Item("Qty"), "##,###.##")) & "<br />"
                        If dtItem.Rows(intLoop).Item("ColorDescr").ToString() <> "" Then strPoItemsBody &= "<b>Color:</b> " & Trim(dtItem.Rows(intLoop).Item("ColorDescr")) & "<br />"


                        strPoItemToolTip = ""
                        If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                            strPoItemToolTip = "title='header=[Product Offer : " & dtDtl.Rows(j).Item("OfferNo") & " &nbsp; " _
                               & "<sup class=ErrorMessage>" & IIf(Val(dtDtl.Rows(j).Item("Status")) = 0, "Open", IIf(Val(dtDtl.Rows(j).Item("Status")) = 20, "Approved", "")) & "</sup>] " _
                               & "body=[<span>" & strPoItemsBody & "</span>]'"
                        End If
                        'strAnchorEntry = "javascript:jsCallMasterForm(" & Chr(34) & "ITEM" & Chr(34) & ", " & Chr(34) & Trim(dtItem.Rows(intLoop).Item("StyleID")) & Chr(34) & ")"

                        ' Vendor
                        If blnVendor Then
                            Response.Write("<td " & strPoItemToolTip & " align='left' valign='top' class='BorderRight  BorderBottom' >")
                            Response.Write("<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "PRESALES_ProdOfferEntry" & Chr(34) & ", " & Chr(34) & Trim(dtDtl.Rows(j).Item("prowId")) & Chr(34) & "," & Chr(34) & IIf(blnEdit, "2", "0") & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & ")'>" & Trim(dtItem.Rows(intLoop).Item("Vendor")) & "</a>")
                            Response.Write("&nbsp;</td>")
                        End If

                        Response.Write("<td " & strPoItemToolTip & " align=Left  valign=top class='BorderRight  BorderBottom' >")
                        If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~26")) > 0 Then
                            strImgName = IIf(Trim(dtItem.Rows(intLoop).Item("ImageName")) = "", "spacer.gif", Trim(dtItem.Rows(intLoop).Item("ImageName")))
                            strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) _
                                   & "Images\" & strImgName
                            strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                                 "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(strValue, "/", "!~|") & _
                                 IIf(Trim(dtItem.Rows(intLoop).Item("ImageName")) = "", "&Width=10&Height=10", "&Width=120&Height=120")
                            Response.Write("<img src='" & strValue & "' style='cursor: pointer' alt='Item Images' " _
                                & " onclick='javascript:jsCallMasterForm(" & Chr(34) & "PRESALES_ProdOfferEntry" & Chr(34) & ", " & Chr(34) & Trim(dtDtl.Rows(j).Item("prowId")) & Chr(34) & "," & Chr(34) & IIf(blnEdit, "2", "0") & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & ")' />")
                        End If
                        Response.Write("&nbsp;</td>")

                        ' Item Code
                        Response.Write("<td " & strPoItemToolTip & " align='left' valign='top' class='BorderRight  BorderBottom' >")
                        Response.Write("<a class='questions'  href='javascript:jsCallMasterForm(" & Chr(34) & "PRESALES_ProdOfferEntry" & Chr(34) & ", " & Chr(34) & Trim(dtDtl.Rows(j).Item("prowId")) & Chr(34) & "," & Chr(34) & IIf(blnEdit, "2", "0") & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & ")'>")
                        If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                            Response.Write(Replace(dtItem.Rows(intLoop).Item("IntroCode"), "'", "&#39;") & " (" & Trim(dtItem.Rows(intLoop).Item("itemNo")) & ")")
                        Else
                            Response.Write(Replace(dtItem.Rows(intLoop).Item("IntroCode"), "'", "&#39;") & " (" & FrontObject.removeZeros(Trim(dtItem.Rows(intLoop).Item("itemNo")), 3) & ")")
                        End If
                        Response.Write("</a>&nbsp;</td>")

                        ' Particulars
                        Response.Write("<td " & strPoItemToolTip & " align='left' valign='top'  class='BorderRight  BorderBottom' >")
                        Response.Write("<a class='questions'  href='javascript:jsCallMasterForm(" & Chr(34) & "PRESALES_ProdOfferEntry" & Chr(34) & ", " & Chr(34) & Trim(dtDtl.Rows(j).Item("prowId")) & Chr(34) & "," & Chr(34) & IIf(blnEdit, "2", "0") & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & ")'>")
                        Response.Write("" & Trim(dtItem.Rows(intLoop).Item("Particulars")) & "")
                        Response.Write("</a>&nbsp;</td>")

                        ' Rate
                        Response.Write("<td " & strPoItemToolTip & " align='right' valign='top' class='BorderRight  BorderBottom' >")
                        Response.Write("<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "PRESALES_ProdOfferEntry" & Chr(34) & ", " & Chr(34) & Trim(dtDtl.Rows(j).Item("prowId")) & Chr(34) & "," & Chr(34) & IIf(blnEdit, "2", "0") & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & ")'>" & Trim(Format(dtItem.Rows(intLoop).Item("Rate"), "##,###.##")) & "</a>")
                        Response.Write("&nbsp;</td>")

                        ' EOQ
                        Response.Write("<td " & strPoItemToolTip & " align='right' valign='top' class='BorderRight  BorderBottom' >")
                        Response.Write("<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "PRESALES_ProdOfferEntry" & Chr(34) & ", " & Chr(34) & Trim(dtDtl.Rows(j).Item("prowId")) & Chr(34) & "," & Chr(34) & IIf(blnEdit, "2", "0") & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & ")'>" & Trim(Format(dtItem.Rows(intLoop).Item("Qty"), "##,###.##")) & "</a>")
                        Response.Write("&nbsp;</td>")

                    Else
                        If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~26")) > 0 Then
                            Response.Write("<td  align='left' valign='top' class='BorderRight  BorderBottom' >")
                            Response.Write("&nbsp;</td>")
                        End If

                        ' Vendor
                        Response.Write("<td  align='left' valign='top' class='BorderRight  BorderBottom' >")
                        Response.Write("&nbsp;</td>")

                        ' Item Code
                        Response.Write("<td  align='left' valign='top' class='BorderRight  BorderBottom' >")
                        Response.Write("&nbsp;</td>")

                        ' Patrticulars
                        Response.Write("<td  align='left' valign='top'  class='BorderRight  BorderBottom' >")
                        Response.Write("&nbsp;</td>")

                        ' Rate
                        Response.Write("<td  align='right' valign='top' class='BorderRight  BorderBottom' >")
                        Response.Write("&nbsp;</td>")

                        ' EOQ
                        Response.Write("<td  align='right' valign='top' class='BorderRight  BorderBottom' >")
                        Response.Write("&nbsp;</td>")

                    End If

                    If strPORowID <> dtDtl.Rows(j).Item("pRowID") Then
                        Response.Write("<td align='center' rowspan='" & Math.Max(dtItem.Rows.Count, 1) & "' valign='top' class='BorderRight BorderBottom'>")

                        ' Remove Checkbox
                        If (blnApprove Or blnDelete) Then '' And dtDtl.Rows(j).Item("Status") <> "20" Then
                            Response.Write("<input type='checkbox' id='chkRemAdd_" & j & "' name='chkRemAdd_" & j & "'" & IIf(Val(Trim(dtDtl.Rows(j).Item("Status"))) = 65, "disabled", "") & " value='" & dtDtl.Rows(j).Item("Status") & "|" & dtDtl.Rows(j).Item("pRowID") & "|" & dtDtl.Rows(j).Item("OfferNo") & "'/>")
                        End If
                        Response.Write("&nbsp;</td>")
                    End If
                    strPORowID = dtDtl.Rows(j).Item("pRowID")
                    Response.Write("</tr>")
                Next
            Next
            Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='" & j & "' />")
            Response.Write("</table>")
            '--------------------------------Footer----------------------------

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            Response.Write("<tr>")
            Response.Write("<td nowrap align='left' class='questext2' >")
            Response.Write("&nbsp;<img alt ='Approved' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.FlagYellow) & "' />&nbsp;Approved&nbsp;")
            Response.Write("&nbsp;<img alt ='Closed' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CloseBlue) & "' />&nbsp;Closed&nbsp;")
            Response.Write("&nbsp;&nbsp;&nbsp;<img alt ='No Comments' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.ClipEmpty) & "' />No Comments</span>&nbsp;")
            Response.Write("&nbsp;<img alt ='Comments' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.ClipIcon) & "' />Comments</span>&nbsp;")
            Response.Write("&nbsp;<img alt ='Comments Unread' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.ClipRed) & "' />Comments Unread</span>&nbsp;")
            Response.Write(" </td>")

            Response.Write(" <td align='right' valign='top'> ")
            If intPending > 0 And blnApprove Then
                Response.Write("<input type='button' id='btnApprove' name='btnApprove' value='Approve' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick=" & Chr(34) & "javascript:BulkAction(2,'Approve')" & Chr(34) & "; />&nbsp;")
            End If
            If intApproved > 0 And blnApprove Then
                Response.Write("<input type='button' id='btnRework' name='btnRework' value='Rework' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick=" & Chr(34) & "javascript:BulkAction(1,'Rework')" & Chr(34) & "; />&nbsp;")
            End If
            If blnDelete Then
                Response.Write("<input type='button' id='btnRemove' name='btnRemove' value='Remove' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick=" & Chr(34) & "javascript:BulkAction(7,'Remove')" & Chr(34) & "; />&nbsp;")
            End If
            Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='" & j & "' />")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            Response.Write("</table>")
            '--------------------------------Footer----------------------------
        End Sub

#End Region

#Region " Delete, Approve, Rework "
        Private Sub btnBulkUpdate_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnBulkUpdate.ServerClick
            Dim i, iAction As Int16
            Dim strQry, arrCheck(), arrChk() As String
            iAction = Val(Request("hdBulkActionType"))
            If iAction < 1 Then Exit Sub
            arrCheck = Split(Trim(Request("hdBulkActionParameter")), "~")

            For i = 0 To arrCheck.Length - 1
                arrChk = Split(arrCheck(i), "|")
                If iAction = 7 Then
                    strQry = POFxn.RemoveProduct_Offer(arrCheck(i))
                ElseIf iAction = 1 Or iAction = 2 Then
                    strQry = POFxn.SaveProduct_offerStatus(arrCheck(i), IIf(iAction < 2, "00", "20"), "")
                End If

                strRemoveStatus = strRemoveStatus & IIf(strRemoveStatus <> "", "|", "") _
                    & IIf(strQry = "", 1, 0) & "`" & arrChk(2)
            Next
            dtDtl = FillData()
        End Sub
#End Region

        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.ProductOfferNAV,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('PRODUCTOFFERNAV', ProductOfferNAV, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            ' ---- Save Values -----------------------------------------------------
            sbScript.Append("function BulkAction(iAction, sAction) {" & vbNewLine)
            sbScript.Append("   var oObj, iLen, str = '';" & vbNewLine)
            sbScript.Append("   iLen = getInteger(GetValueByID('hdCheckBoxCount'));" & vbNewLine)

            sbScript.Append("   " & vbNewLine)
            sbScript.Append("   for( i = 0; i < iLen; i++) {" & vbNewLine)
            sbScript.Append("       oObj = GetObjectByID('chkRemAdd_' + i);" & vbNewLine)
            sbScript.Append("       if(oObj == null || !oObj.checked) continue;" & vbNewLine)
            sbScript.Append("       " & vbNewLine)
            sbScript.Append("       str += (IsBlank(str) ? '' : '~') + oObj.value;" & vbNewLine)
            sbScript.Append("   } // for " & vbNewLine)
            sbScript.Append("   " & vbNewLine)

            sbScript.Append("   if(IsBlank(str)) { " & vbNewLine)
            sbScript.Append("       alert('Please select at least one Offer.'); return; }" & vbNewLine)

            sbScript.Append("   if(!confirm('Are you sure to ' + sAction + ' the selected Offer(s)?')) return;" & vbNewLine)

            sbScript.Append("   SetValueByID('hdBulkActionType', '', iAction);" & vbNewLine)
            sbScript.Append("   SetValueByID('hdBulkActionParameter', '', str);" & vbNewLine)
            sbScript.Append("   SetAttributeByID('" & btnBulkUpdate.ClientID & "', '', 'click', '');" & vbNewLine)
            sbScript.Append("   return;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- Page Load -------------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If Trim(strRemoveStatus) <> "" Then sbScript.Append(" setTimeout(" & Chr(34) & "jsShowRemoveList('" & FrontObject.FixURL(Trim(strRemoveStatus), False) & "')" & Chr(34) & ", 500);" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class

End Namespace
