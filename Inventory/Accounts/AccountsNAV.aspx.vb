Imports C1.Web.UI.Controls.C1Menu

Namespace BuyerEaseBH
    Partial Class AccountsNAV
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public Dataset As New DataSet
        Public dtHdr, dtDtlHdr As DataTable
        '
        Public sbPageScript, strOptionID, strStyleID, strVPOID, strPOTypes, strPOTypesDescr, strParamString, strUserID, strParamText, arrParamString() As String
        Public strCaptionTempPONo, strCaptionBuyerPO, strCaptionConfigPrefix, sValue, strLoggedInQPAID, strSql As String
        Public strRemoveStatus, strCboValue, strPOView, strCaptionMainID As String
        Public intDtFormat, intMode, intLoadUserSelection, intPOMode, intItemHotStatusRule As Integer
        Public intPageSize, intSelectedPage, intTotalPages As Integer
        Public blnAdd, blnEdit, blnApprove, blnHold, blnDelete, blnClose, blnCancel, blnView, blnShowCommercialInfo, IsPOApprovalEnabled, blnCanPlanOnHoliday As Boolean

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
            Ajax.Utility.RegisterTypeForAjax(GetType(AccountsNAV))

            'Put user code to initialize the page here
            Dim intLoop As Integer

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)

            strOptionID = Trim(Request("OptionID"))
            strPOTypes = Trim(Request("POTypeID"))
            strVPOID = Trim(Request("POTypeID"))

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

            strPOView = "POView"

            blnShowCommercialInfo = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011") _
                Or Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "044")

            'Set Caption String -----------------------------------------
            blnAdd = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001")
            blnEdit = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")
            blnApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020")
            blnHold = blnApprove : If Not blnHold Then blnHold = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "018")
            blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")
            blnClose = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "024")
            blnView = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "016")
            'Set Caption String -----------------------------------------

           
            strCaptionConfigPrefix = "76~" & IIf(Val(strPOTypes) = 900012, "31", "21") & "~"
            strCaptionTempPONo = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypes) = 900012, "72~31~31", "72~21~21")))
            strCaptionBuyerPO = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16"))
            IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & strCaptionMainID & "~08")) > 0
            ' ------------------------------------------------------------------

            ' ----- Work on Paging ---------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' ------------------------------------------------------------------

            ' -- Advance Search String -----------------------------------------
            If intLoadUserSelection > 0 Then strParamString = FrontObject.LoadUserSelection("VPO_PaymentDetails", strParamText)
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
            'Fill Gridview Detail By Amit(25 Feb 2015)
            If Not FillData() Then Exit Sub
            'Fill Gridview Detail By Amit(25 Feb 2015)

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

            BuildMenu()
            BuildClientSideScript()
        End Sub

        Private Sub BuildMenu()
            mnuPOReports.DisplayVisible = False
            If intPOMode = 2 Then Exit Sub

            mnuPOReports.Items.Clear()
            Dim c1MenuItem As New C1MenuItem
            Dim btnCaption, JsAddPaymentEntry As String
            JsAddPaymentEntry = "javascript:VPOCallForm(" & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & Chr(34) & "," & Chr(34) & "VPOPaymentHelp" & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & "," & Chr(34) & "" & Chr(34) & "," & Chr(34) & "" & Chr(34) & "," & Chr(34) & 0 & Chr(34) & ")"
            btnCaption = "Entry"
            ' --- Build Menu --------------------------------------------------------------
            If blnAdd Then
                c1MenuItem = FrontObject.CreateC1MenuItem(98, "Add Payment " & btnCaption & "", JsAddPaymentEntry)
                mnuPOReports.Items.Add(c1MenuItem) : mnuPOReports.Items(mnuPOReports.Items.Count - 1).DisplayVisible = blnAdd
                mnuPOReports.Items.Add(c1MenuItem)
            End If
            ' -----------------------------------------------------------------------------

            ' ==========================================================================================================
            mnuPOReports.DisplayVisible = mnuPOReports.Items.Count > 0
            mnuPOReports.ClickToOpen = CBool(CommonFxn.User.ScreenType)
        End Sub

        Protected Sub btnView_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnView.ServerClick
            ' --- Set User Preferences -------------------------------------------------
            FrontObject.SetCollection(CommonFxn.User.UserPreferences, IIf(CommonFxn.User.UserPreferences.Item(strPOView) = 1, 0, 1), strPOView)
            CommonFxn.ExecuteQuery("Update UserMaster set POView" & IIf(Val(strPOTypes) = 900012, "12", "") & " = " & CommonFxn.User.UserPreferences.Item(strPOView) & " Where pUserID = '" & CommonFxn.User.ID & "' ")
            ' --------------------------------------------------------------------------
        End Sub

        Private Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick
            If UCase(sender.id) = "BTNSEARCHGO" Then intSelectedPage = 0
        End Sub

#End Region

#Region " Fill Data "

        Public Sub FillGrid()
            If IsNothing(dtHdr) Then Exit Sub
            If dtHdr.Rows.Count < 1 Then Exit Sub
            FillGridList()
        End Sub

        Private Function FillData(Optional ByVal strList As String = "") As Boolean
            Dim strSql, strValue As String

            strSql = "Select  Distinct ROW_NUMBER() OVER(ORDER BY PD.pRowID DESC) AS RowNumber,PD.pRowID,Isnull(PD.PaymentNo,'') As PaymentNo,PD.PayMentDate,PD.OrderType,PD.CompanyID,PD.VendorID,ISNULL(Ven.DisplayName,'') As VendorDS,ISNULL(Co.DisplayName,'') As CompanyDS,Isnull(PD.Status,'00') As Status, " & _
                    "ISNULL(PD.CurrencyID,'') As CurrencyID,PD.recAddDt,PD.recDt,ISNULL(PD.TotalAmt,'0.00') As TotalAmt, " & _
                    "(Case When PD.OrderType='01' Then 'Supplier Purchase Order' When PD.OrderType='11' Then 'Process Order' When PD.OrderType='31' " & _
                    "Then 'Job Work Order' When PD.OrderType='36' Then 'Internal Work Order' When PD.OrderType='41' Then 'Vendor PO' Else 'General' End) As OrderDS " & _
                    "from PaymentDetails PD " & _
                    "Left JOIN AssoHeader Ven On Ven.pRowID = PD.VendorID " & _
                    "Left JOIN AssoHeader co on co.pRowID = PD.CompanyID " & _
                    " Where PD.recEnable=1 "


            '-- Quick Search ----------------------------------------
            If Trim(txtSearch.Value) <> "" Or (Trim(arrParamString(46)) <> "" And Val(arrParamString(30)) = 0) Then
                strValue = IIf(Trim(txtSearch.Value) <> "", Trim(txtSearch.Value), Trim(arrParamString(46)))
                strSql &= " And (PD.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or PD.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                    " Or ISNULL(PD.PaymentNo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Co.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Ven.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%') "
            End If

            ' == Advance Search Start=======================================================By Amit(25 Feb 2015)
            'Company Start
            If Trim(arrParamString(23)) <> "" Then strSql &= " And PD.CompanyID = '" & Trim(arrParamString(23)) & "' "
            'Company End

             '' -- Order Type ----------------------------------------------
            If Val(arrParamString(26)) > 0 Then strSql &= " And PD.OrderType = " & Trim(arrParamString(26)) & " "

            '' -- Status ----------------------------------------------
            If Val(arrParamString(25)) > 0 Then strSql &= " And PD.Status = " & IIf(Trim(arrParamString(25)) = 1, 0, Val(arrParamString(25))) & " "

            'Period Start
            If Trim(arrParamString(2)) <> "" Or Trim(arrParamString(3)) <> "" Then
                Select Case Val(arrParamString(24))
                    Case 1, 98, 99    ' 1 - Payment Date; 2 - Due Date; 98 - Date of Modified; 99 - Date of Creation
                        strValue = IIf(Val(arrParamString(24)) = 1, "PaymentDate", IIf(Val(arrParamString(24)) = 2, "PaymentDueDate", IIf(Val(arrParamString(24)) = 98, "recDt", "recAddDt")))
                        strSql &= " And PD." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                           " And DateAdd(d, -1, PD." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                End Select
            End If
            'Period End

            'VPO Order NO Start
            If Trim(arrParamString(47)) <> "" Then
                strValue = Trim(arrParamString(47))
                strSql &= " And (PD.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or PD.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                    " Or PD.PaymentNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " ) "
            End If
            'VPO Order NO End


            '' -- Selection Critera -----------------------------------
            strSql &= FrontObject.GetMultiSelectionHelp("PD.VendorID", Trim(arrParamString(81)))
            strSql &= FrontObject.GetMultiSelectionHelp("PD.VendorID", Trim(arrParamString(82)))
            strSql &= FrontObject.GetMultiSelectionHelp("PD.PaymentMode", Trim(arrParamString(83)))
            strSql &= FrontObject.GetMultiSelectionHelp("PD.CurrencyID", Trim(arrParamString(84)))
            '' -- End - Selection Critera -----------------------------

            ' -- Selection Criteria ----------------------------------
            'If Trim(arrParamString(82)) <> "" Then strSql &= " And PD.OrderType = '01' " & FrontObject.GetMultiSelectionHelp("PD.VendorID", Trim(arrParamString(82)))
            'If Trim(arrParamString(83)) <> "" Then strSql &= " And PD.OrderType = '11' " & FrontObject.GetMultiSelectionHelp("PD.VendorID", Trim(arrParamString(83)))
            'If Trim(arrParamString(84)) <> "" Then strSql &= " And PD.OrderType = '31' " & FrontObject.GetMultiSelectionHelp("PD.VendorID", Trim(arrParamString(84)))
            'If Trim(arrParamString(85)) <> "" Then strSql &= " And PD.OrderType = '36' " & FrontObject.GetMultiSelectionHelp("PD.VendorID", Trim(arrParamString(85)))
            'If Trim(arrParamString(86)) <> "" Then strSql &= FrontObject.GetMultiSelectionHelp("mm.ItemTypeID", Trim(arrParamString(86)))
            'If Trim(arrParamString(87)) <> "" Then strSql &= FrontObject.GetMultiSelectionHelp("mm.CategoryID", Trim(arrParamString(87)))
            'If Trim(arrParamString(88)) <> "" Then strSql &= FrontObject.GetMultiSelectionHelp("GenC.pGenRowID", Trim(arrParamString(88)))
            'If Trim(arrParamString(89)) <> "" Then strSql &= FrontObject.GetMultiSelectionHelp("gdPActivity.pGenRowID", Trim(arrParamString(89)))

            ' == Advance Search End=========================================================By Amit(25 Feb 2015)

            'Paging Area Start==By Amit(25 Feb 2015)
            strSql = " WITH ROW_TABLE AS (" & strSql & ") " & _
               "   SELECT *, (SELECT COUNT(*) FROM ROW_TABLE) As TotalRecords " & _
               "   FROM ROW_TABLE " & _
               "   WHERE RowNumber > " & (intSelectedPage * intPageSize) & " " & _
               "       AND RowNumber <= " & ((intSelectedPage + 1) * intPageSize) & " " & _
               "   ORDER BY RowNumber  "
            'Paging Area End==By Amit(25 Feb 2015)


            ' --------------------------------------------------------
            Dataset = CommonFxn.GetData(strSql)
            If IsNothing(Dataset) Then Return False

            If Dataset.Tables.Count < 1 Then Return False

            dtHdr = Dataset.Tables(0) 'PaymentDetsils Header Part'

            ' --- Compute Total Number of Pages Start----------------------By AMIT 25 Feb,2015
            Dim intRemainder As Integer
            intRemainder = 0 : intTotalPages = 1
            If Dataset.Tables.Count > 0 Then If Dataset.Tables(0).Rows.Count > 0 Then intTotalPages = Val(Dataset.Tables(0).Rows(0)("TotalRecords"))
            intTotalPages = System.Math.DivRem(intTotalPages, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' --- Compute Total Number of Pages Start----------------------By AMIT 25 FEB,2015

            Return True

        End Function

        Private Sub FillGridList()
            Dim strValue, strAnchorCNEntry, strAnchorInvoiceEntry As String
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            'Top Header Start
            Response.Write("<tr height='20'>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftSilver BorderBottomWhite BorderTopSilver' colspan='6'> Vendor Details </td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftSilver BorderBottomWhite BorderTopSilver' colspan='4'> Invoice & Payment Details </td>")
            If (blnApprove Or blnDelete) And dtHdr.Rows.Count > 0 Then
                Response.Write("<td rowspan='2' valign='middle' align='center' class='silver BorderRightSilver BorderTopSilver Bold XXSmall'>Select")
                Response.Write("<br /><input type='checkbox' id='chkAll' name='chkAll' value='1' onclick=SetArrayNValueByID('chkRemAdd','chk',this.checked,'hdCheckBoxCount',true) />")
                Response.Write("</td>")
            End If
            Response.Write("</tr>")
            'Top Header End

            'Header Start
            Response.Write("<tr height='26'>")

            'Logo
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>")
            Response.Write("")
            Response.Write("</td>")

            'PaymentNo
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>")
            Response.Write("Payment No")
            Response.Write("</td>")

            'Payment Date
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>")
            Response.Write("Payment Date")
            Response.Write("</td>")

            'Order Type
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>")
            Response.Write("Order Type")
            Response.Write("</td>")

            'Company Name
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>")
            Response.Write("Company ")
            Response.Write("</td>")

          

            'Party Type
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>")
            Response.Write("Party")
            Response.Write("</td>")


          
            '8
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>")
            Response.Write("Invoice No")
            Response.Write("</td>")

            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Invoice Date</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>")
            Response.Write("Invoice Amt")
            Response.Write("</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>")
            Response.Write("Paid Amount")
            Response.Write("</td>")

           

            Response.Write("</tr>")
            'Header Start

            For I = 0 To dtHdr.Rows.Count - 1
                strSql = "Select PRRD.pRowID,Isnull(PRRD.ActualPaidAmt,0) As ActualPaidAmt,PRRD.VPOInvoiceHdrID,VIV.InvoiceNo,VIV.TempInvoiceNo,VIV.InvoiceDate,VIV.TotalValue As InvoiceAmt from PaymentDetailRcptDtl PRRD Inner Join VPOInvoice_View VIV on VIV.pRowID=PRRD.VPOInvoiceHdrID  Where PRRD.PaymentDetailID='" & Trim(dtHdr.Rows(I).Item("pRowID")) & "' "
                Dataset = CommonFxn.GetData(strSql)
                dtDtlHdr = Dataset.Tables(0)
                strAnchorCNEntry = "javascript:jsCallMasterForm(" & Chr(34) & "VPOPaymentEntry" & Chr(34) & "," & Chr(34) & "302049000" & Chr(34) & "," & Chr(34) & Trim(dtHdr.Rows(I).Item("pRowID")) & Chr(34) & ",1)"
                Response.Write("<tr>")
                ' Icon
                strValue = FrontObject.CommonStatus(Val(dtHdr.Rows(I).Item("Status")), FrontCommon.StatusType.Caption, "CA")
                Response.Write("<td nowrap align='center' rowspan='" & dtDtlHdr.Rows.Count & "' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver XXSmall'>")
                Response.Write("    <img title='" & strValue & "' alt='" & strValue & "' src='" & FrontObject.CommonStatus(Val(dtHdr.Rows(I).Item("Status")), sType:="CA") & "' />")
                Response.Write("</td>")

                Response.Write("<td nowrap align='center' rowspan='" & dtDtlHdr.Rows.Count & "' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorCNEntry & "'>" & Trim(dtHdr.Rows(I).Item("PaymentNo")) & "</a>")
                Response.Write("&nbsp;</td>")

                Response.Write("<td nowrap rowspan='" & dtDtlHdr.Rows.Count & "' align='left' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorCNEntry & "'>" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(I).Item("PayMentDate"), intDtFormat, True) & "</a>")
                Response.Write("&nbsp;</td>")

                Response.Write("<td nowrap rowspan='" & dtDtlHdr.Rows.Count & "' align='left' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorCNEntry & "'>" & Trim(dtHdr.Rows(I).Item("OrderDS")) & "</a>")
                Response.Write("&nbsp;</td>")

                Response.Write("<td nowrap rowspan='" & dtDtlHdr.Rows.Count & "' align='left' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorCNEntry & "'>" & Trim(dtHdr.Rows(I).Item("CompanyDS")) & "</a>")
                Response.Write("&nbsp;</td>")

                Response.Write("<td nowrap rowspan='" & dtDtlHdr.Rows.Count & "' align='left' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorCNEntry & "'>" & Trim(dtHdr.Rows(I).Item("VendorDS")) & "</a>")
                Response.Write("&nbsp;</td>")

                For k = 0 To dtDtlHdr.Rows.Count - 1
                    strAnchorInvoiceEntry = "javascript:jsCallMasterForm(" & Chr(34) & "VPOINV" & Chr(34) & "," & Chr(34) & Trim(dtDtlHdr.Rows(k).Item("VPOInvoiceHdrID")) & Chr(34) & "," & Chr(34) & Trim(dtHdr.Rows(I).Item("OrderType")) & Chr(34) & "," & Chr(34) & "301033000" & Chr(34) & ")"
                    ' Invoice No
                    Response.Write("<td  align='right' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                    Response.Write("<a class='questions' href='" & strAnchorInvoiceEntry & "'>" & dtDtlHdr.Rows(k).Item("InvoiceNo") & "</a>")
                    Response.Write("&nbsp;</td>")

                    Response.Write("<td nowrap align='left' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                    Response.Write("<a class='questions' href='" & strAnchorCNEntry & "'>" & CommonFxn.DateCheck.DateToString(dtDtlHdr.Rows(k).Item("InvoiceDate"), intDtFormat, True) & "</a>")
                    Response.Write("&nbsp;</td>")

                    ' Invoice Value
                    Response.Write("<td  align='right' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                    Response.Write("<a class='questions' href='" & strAnchorInvoiceEntry & "'>" & Math.Round(dtDtlHdr.Rows(k).Item("InvoiceAmt"), 2) & "</a>")
                    Response.Write("&nbsp;</td>")


                    Response.Write("<td  align='right' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                    Response.Write("<a class='questions' href='" & strAnchorCNEntry & "'>" & Math.Round(dtDtlHdr.Rows(k).Item("ActualPaidAmt"), 2) & "</a>")
                    Response.Write("&nbsp;</td>")

                    If k = 0 Then
                        If (blnApprove Or blnDelete) Then
                            Response.Write("<td nowrap rowspan='" & dtDtlHdr.Rows.Count & "' align='center' valign='top' class='BorderRightSilver BorderTopSilver XXSmall'>")
                            If Val(dtHdr.Rows(k).Item("Status")) <> 65 Then Response.Write("<input type='checkbox' id='chkRemAdd_" & I & "' name='chkRemAdd_" & I & "' value='" & dtHdr.Rows(I).Item("pRowID") & "' />")
                            Response.Write("</td>")
                        End If
                    End If

                    If dtDtlHdr.Rows.Count = k Then Response.Write("</tr>")
                    If dtDtlHdr.Rows.Count > 0 Then Response.Write("</tr><tr>")
                Next

                
            Next
          
            Response.Write("<tr><td align='center' colspan='" & IIf((blnApprove Or blnDelete), "11", "10") & "' valign='top' class='BorderTopSilver'><input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='" & dtHdr.Rows.Count & "' /></td></tr>")
            Response.Write("</table>")

            Response.Write("<tr><td class='FourPX BorderTopSilver' colspan='" & (22 + 0 + IIf(blnApprove Or blnDelete, 1, 0)) & "'>")
            Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='" & dtHdr.Rows.Count & "' /></td></tr>")
            Response.Write("</table>")

            Response.Write(" <table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            Response.Write("<td nowrap align='left' class='questext2'>")
            Response.Write("&nbsp;<img src='" & FrontObject.CommonStatus(0, sType:="CA") & "' />" _
                                                   & " &nbsp;" & FrontObject.CommonStatus(0, BuyerEaseBH.FrontCommon.StatusType.Caption, "CA") & ";&nbsp;")
            Response.Write("&nbsp;<img src='" & FrontObject.CommonStatus(18, sType:="CA") & "' />" _
                & " &nbsp;" & FrontObject.CommonStatus(18, BuyerEaseBH.FrontCommon.StatusType.Caption, "CA") & ";&nbsp;")
            Response.Write("&nbsp;<img src='" & FrontObject.CommonStatus(65, sType:="CA") & "' />" _
                & " &nbsp;" & FrontObject.CommonStatus(65, BuyerEaseBH.FrontCommon.StatusType.Caption, "CA") & ";&nbsp;")
            Response.Write("&nbsp;<img src='" & FrontObject.CommonStatus(70, sType:="CA") & "' />" _
                & " &nbsp;" & FrontObject.CommonStatus(70, BuyerEaseBH.FrontCommon.StatusType.Caption, "CA") & ";&nbsp;")
            Response.Write("&nbsp;<img src='" & FrontObject.CommonStatus(50, sType:="CA") & "' />" _
                & " &nbsp;" & FrontObject.CommonStatus(50, BuyerEaseBH.FrontCommon.StatusType.Caption, "CA") & ";&nbsp;")

            Response.Write("</td>")
            Response.Write("<td align='right' valign='top'>")

           
            If blnApprove Then
                Response.Write("<input type='button' id='btnApprove' name='btnApprove' value='Approve' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick='javascript:BulkAction(70," & Chr(34) & "Approve" & Chr(34) & ");' />&nbsp;")
            End If
            If blnHold Then
                Response.Write("<input type='button' id='btnHold' name='btnHold' value='Hold' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick='javascript:BulkAction(18," & Chr(34) & "Hold" & Chr(34) & ")' />&nbsp;")
            End If
            If blnCancel Then
                Response.Write("<input type='button' id='btnCancel' name='btnCancel' value='Cancel' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick='javascript:BulkAction(50," & Chr(34) & "Cancel" & Chr(34) & ");' />&nbsp;")
            End If
            If blnClose Then
                Response.Write("<input type='button' id='btnClose' name='btnClose' value='Close' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick='javascript:BulkAction(65," & Chr(34) & "Close" & Chr(34) & ");' />&nbsp;")
            End If
            If blnHold Then
                Response.Write("<input type='button' id='btnRework' name='btnRework' value='Rework' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick='javascript:BulkAction(0," & Chr(34) & "Rework" & Chr(34) & ");' />&nbsp;")
            End If
            If blnDelete Then
                Response.Write("<input type='button' id='btnRemove' name='btnRemove' value='Remove' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick='javascript:BulkAction(7," & Chr(34) & "Remove" & Chr(34) & ");' />&nbsp;")
            End If

            Response.Write("&nbsp;")
            Response.Write("</td")
            Response.Write("</tr>")
            Response.Write("</table>")

            Dim sbScript As New System.Text.StringBuilder
            sbScript.Append("<script type='text/javascript' language='javascript'>" & vbNewLine)
            sbScript.Append("</script>" & vbNewLine)
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@FillGrid_JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region

#Region " Client Side Script"

        Private Sub BuildClientSideScript()
            Dim sbScript As New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../../../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../../../ajax/BuyerEaseBH.AccountsNAV,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            ' ----------------------------------------------------------------------

            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('AccountsNAV', AccountsNAV, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------
            ' ---- Save Values -----------------------------------------------------
            sbScript.Append("function BulkAction(iAction, sAction) {" & vbNewLine)
            sbScript.Append("   var iLen, str = '';" & vbNewLine)
            sbScript.Append("   iLen = getInteger(GetValueByID('hdCheckBoxCount'));" & vbNewLine)

            sbScript.Append("   for( i = 0; i < iLen; i++) {" & vbNewLine)
            sbScript.Append("       if(GetValueByID('chkRemAdd_' + i, 'chk')){" & vbNewLine)
            sbScript.Append("           str += (IsBlank(str) ? '' : '~') + GetValueByID('chkRemAdd_' + i);" & vbNewLine)
            sbScript.Append("       }" & vbNewLine)
            sbScript.Append("   } // for " & vbNewLine)

            sbScript.Append("   if(IsBlank(str)) { " & vbNewLine)
            sbScript.Append("       alert('Please select at least one Commission Note.'); return; }" & vbNewLine)
            sbScript.Append("   if(!confirm('Are you sure to ' + sAction + ' the selected Vendor Payment Detail?')) return;" & vbNewLine)

            sbScript.Append("   SetValueByID('hdBulkActionType', '', iAction);" & vbNewLine)
            sbScript.Append("   SetValueByID('hdBulkActionParameter', '', str);" & vbNewLine)
            sbScript.Append("   SetAttributeByID('" & btnBulkUpdate.ClientID & "', '', 'click', '');" & vbNewLine)
            sbScript.Append("   return;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------
            ' -------------------- Page Load ----------------------------------------------

            sbScript.Append("function pload() { " & vbNewLine)

            If Trim(strRemoveStatus) <> "" Then
                sbScript.Append(" setTimeout(" & Chr(34) & "jsShowRemoveList('" & FrontObject.FixURL(Trim(strRemoveStatus), False) & "')" & Chr(34) & ", 500);" & vbNewLine)
            End If

            sbScript.Append("   var objFrame =  GetObjectByID('ifrBody');" & vbNewLine)

            sbScript.Append("   if(objFrame != null) { " & vbNewLine)
            sbScript.Append("       objFrame.height = screen.availHeight - 330; " & vbNewLine)
            sbScript.Append("   } " & vbNewLine)
            sbScript.Append("} " & vbNewLine)
            ' -----------------------------------------------------------------------------
            'Add New Payment Entry By DK 15/07/15--Start
            sbScript.Append(" function AddHelpSelected() { " & vbNewLine)
            sbScript.Append("  var ReturnValue = GetValueByID('hdNewPaymentHelp'); " & vbNewLine)
            sbScript.Append(" if (IsBlank(ReturnValue)) { return; } " & vbNewLine)
            sbScript.Append(" SetValueByID('hdNewPaymentHelp', '', ''); " & vbNewLine)
            sbScript.Append(" var SplitValue=ReturnValue.split('|'); " & vbNewLine)
            sbScript.Append(" var OrderTypeID = SplitValue[0]; " & vbNewLine)
            sbScript.Append(" var CompanyID = SplitValue[1];" & vbNewLine)
            sbScript.Append(" var VendorID = SplitValue[2];" & vbNewLine)
            sbScript.Append(" VPOCallForm(jRootPath, 'VPOPaymentEntry','" & strOptionID & "','',CompanyID,OrderTypeID,VendorID,0); " & vbNewLine)
            sbScript.Append(" } " & vbNewLine)
            'Add New Payment Entry By DK 15/07/15--End

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

            If Not String.IsNullOrEmpty(sbPageScript) Then
                sbPageScript = "<script type='text/javascript' language='javascript'>" & vbNewLine & sbPageScript & vbNewLine & "</script>"
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@PAGEJSScript" & Convert.ToString(Me.ClientID), sbPageScript.ToString(), False)
            End If
        End Sub

        Private Sub btnBulkUpdate_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnBulkUpdate.ServerClick
            Dim i, iAction As Int16
            Dim strQry, arrCheck(), arrChk() As String
            strQry = ""
            If Trim(Request("hdBulkActionParameter")) = "" Then Exit Sub
            iAction = Val(Request("hdBulkActionType"))

            arrCheck = Split(Trim(Request("hdBulkActionParameter")), "~")

            For i = 0 To arrCheck.Length - 1
                arrChk = Split(arrCheck(i), "|")
                If Trim(arrChk(0)) = "" Then Continue For
                If iAction = 7 Then
                    strQry = POFxn.RemoveVendorPaymentDtl(arrCheck(i))
                ElseIf iAction = 20 Or iAction = 0 Or iAction = 50 Or iAction = 65 Or iAction = 70 Or iAction = 18 Then
                    strQry = POFxn.SaveVendorPaymentstatus(arrCheck(i), iAction)
                End If

                strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") _
                   & IIf(Trim(strQry) <> "", 0, 1) & "`" & FrontObject.removeZeros(arrCheck(i), 3)


            Next
            FillData()

        End Sub
#End Region
        
#Region "Common Function"

        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub

#End Region
    End Class

End Namespace
