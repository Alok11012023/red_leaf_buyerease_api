
Imports C1.Web.UI.Controls.C1Menu
Imports System.Reflection
Namespace BuyerEaseBH

    Partial Class VPOPaymentEntry
        Inherits System.Web.UI.Page

        Public DataSet As DataSet
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public dtHdr, dtDtl, dtVPODtl, dtModLog, dtFormConfig, dtCostsheet, dtdtl_Material, dtMaterialProcess, dtMRPRef_JWO, dtMRPRef_I_JWO, dtMRPRef_O_JWO, dt_PaymentMode As DataTable
        Public strVPOTypeID, strpRowIDHdr, strIIVPONo As String
        Public strOptionID, strRemoveStatus, strQry, strAssoType, strCommunityID, strCaptionConfigPrefix, strAuditLog As String

        'MRP Ref For JWO And IWO
        Public strMRPCostSheetID, strPActivityID, strPActivityName, strItemID, strItemDescr, strColorID, strColorName, strSizeGroupID, strSizeGroup, strItemAddOn As String

        Public strVPOTypeDescr, strVPOCaptionMainID, strsql, strVPOName, strVenderName, strInvoiceHdrID As String
        Public intDtFormat, intMode, iVPOMode, iReadonly, intButton, intCloseMe, iReadonlyMode, iInsertFlag, strPaymentHistoryLink As Integer
        Public blnRefresh, blnAddMaterial, blnAddMRPRef As Boolean
        Public blnShowCommercialInfo, blnShowCustomer, blnShowVendor, IsVPOApprovalEnabled As Boolean
        Public intExShowNoShow As FrontCommon.FormContentShow
        Public sCSID_Mainstr, sCSID_MainArray(), sCSID_Materialstr, sCSID_MaterialArray(), sCSID_VenID, sCSID_VenName As String
        Public iCSID_Mode, IsStatus, IsReadOnly As Integer
        Public strCompanyID, strVenderID, strOrderType, StrOrderDs As String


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

#Region " Page Load"
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here
            Ajax.Utility.RegisterTypeForAjax(GetType(VPOPaymentEntry))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
            'strOptionID = Trim(Request("OptionID"))
            'strVPOTypeID = Trim(Request("VPOTypeID")) 'Use For VPO Type ID
            'strpRowIDHdr = Trim(Request("pRowID")) 'If in Edit Mode PaymentDetails pRowID
            'strPaymentHistoryLink = Trim(Request("PaymentHistoryLink"))
            'strInvoiceHdrID = Trim(Request("VPOInvoiceHdrID"))

            'New Param By Deepak(15July15)--Start
            strOptionID = Trim(Request("OptionID"))
            intMode = Val(Request("Mode"))
            strpRowIDHdr = Trim(Request("pRowID"))
            strCompanyID = Trim(Request("CompanyID"))
            strVenderID = Trim(Request("VendorID"))
            strOrderType = Trim(Request("OrderType"))
            'New Param By Deepak(15July15)--End

            If CommonFxn.User.ContactType > 0 Then
                strAssoType = IIf(CommonFxn.User.ContactType = 2, "02", "01")
            End If


            If Not CommonFxn.CheckUserState(Request.RawUrl, Trim(strOptionID)) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("DateFormat")) = 2, 2, 1)
            blnShowCommercialInfo = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011") _
                Or Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "044")

            If strOptionID = "" Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            If Not IsPostBack Then If Not LoadCommonObject() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))

            'If Not IsPostBack Then
            If Not LoadDataTables() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            'End If
            ErrorCode2Msg()

            cboCurrency.Attributes.Add("onChange", " return OnChangeCurrency();")

            btnSubmit.Attributes.Add("onclick", "return CallSubmitN()")

            btnHold.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to HOLD the Vendor Payment Entry?');")
            btnClose.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to CLOSE the Vendor Payment Entry?');")
            btnCancel.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to CANCEL the Vendor Payment Entry?');")
            btnDelete.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to DELETE the Vendor Payment Entry?');")
            btnRework.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to REWORK the Vendor Payment Entry?');")
            btnApprove.Attributes.Add("onclick", "return ValidationRule();")
            Me.Title = "Payment Entry"

        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender

            dtFormConfig = FrontObject.GetFormConfig("VPOPAYMENTENTRY")
            BuildDocMenu()
            ' ----- Build Client Side Script -----------------------------------
            BuildClientSideScript()
            ' ------------------------------------------------------------------
        End Sub
#End Region


#Region " Load Data "
        Private Function LoadDataTables() As Boolean
            If intMode = 0 And strpRowIDHdr = "" Then
                strQry = "Select Top 1 '' As pRowID,(Case When VIV.OrderType='' Then '46' Else VIV.OrderType End) As OrderType,VIV.OrderDS,ISNULL(VIV.CompanyID,'') as CompanyID,ISNULL(Co.DisplayName,'') As CompanyDS, " & _
                    "VIV.VendorID,ISNULL(Ven.DisplayName,'') As VendorDS,'' As CurrencyID,GetDate() AS PaymentDate,'00' AS Status,1 As ComputedType,0 recEnable,0 As recDirty, " & _
                    "'' As PaymentMode,'' As Remarks,'' As recAddDt,'' As recAddUser,Convert(money,0) As TotalAmt,'' RefNo,'' As BankName,'' As TranDate,'' As CancelReason,'' As PayMentNo,0 As PayMentSrNo " & _
                    "from VPOInvoice_View VIV " & _
                    "Left JOIN AssoHeader Ven On Ven.pRowID = VIV.VendorID " & _
                    "Left JOIN AssoHeader co on co.pRowID = VIV.CompanyID " & _
                    "Where VIV.VendorID='" & strVenderID & "' And VIV.CompanyID='" & strCompanyID & "' " & _
                    "And (Case When VIV.OrderType='' Then '46' Else VIV.OrderType End)='" & strOrderType & "' "

             

            Else
                strQry = "Select PD.pRowID,PD.OrderType,(Case When PD.OrderType='01' Then 'Supplier Purchase Order' When PD.OrderType='11' Then 'Process Order' When PD.OrderType='31' " & _
                    "Then 'Job Work Order' When PD.OrderType='36' Then 'Internal Work Order' When PD.OrderType='41' Then 'Vendor PO' Else 'General' End) As OrderDS, " & _
                    "ISNULL(PD.CompanyID,'') As CompanyID,ISNULL(Co.DisplayName,'') As CompanyDS,ISNULL(PD.VendorID,'') as VendorID ,ISNULL(Ven.DisplayName,'') As VendorDS,PD.CurrencyID,PD.PaymentDate, " & _
                    "ISNULL(PD.Status,'0') As Status,Isnull(PD.ComputedType,0) As ComputedType,PD.recEnable,PD.recDirty,PD.PaymentMode,PD.Remarks,PD.recAddDt,PD.recAddUser,PD.TotalAmt,PD.RefNo,PD.BankName,PD.TranDate,'' As CancelReason,Isnull(PD.PayMentNo,'') As PayMentNo,Isnull(PD.PayMentSrNo,0) As PayMentSrNo " & _
                    "from PaymentDetails PD " & _
                    "Left JOIN AssoHeader Ven On Ven.pRowID = PD.VendorID " & _
                    "Left JOIN AssoHeader co on co.pRowID = PD.CompanyID " & _
                    "Where PD.pRowID='" & strpRowIDHdr & "' "
              

            End If
            DataSet = CommonFxn.GetData(strQry)
            If IsNothing(DataSet) Then Return False
            dtHdr = DataSet.Tables(0)
            strCompanyID = dtHdr.Rows(0).Item("CompanyID")
            strVenderID = dtHdr.Rows(0).Item("VendorID")
            strOrderType = dtHdr.Rows(0).Item("OrderType")
            'Detail part
            If intMode = 0 And strpRowIDHdr = "" Then
                strQry = "Select '' As pRowID,'' As PaymentDetailID,VIV.pRowID As VPOInvoiceHdrID,VIV.InvoiceNo,VIV.TempInvoiceNo,VIV.InvoiceDate, " & _
                    "VIV.TotalValue As InvoiceAmt,VIV.PaidAmt As AlreadyPaid,(VIV.TotalValue-VIV.PaidAmt) As BalanceToPaid, " & _
                    "Convert(money,0) As ActualPaidAmt,1 AS  CurrConv,0 As recEnable,0 As recDirty  " & _
                    "from VPOInvoice_View VIV " & _
                    "Where VIV.Status='70' And VIV.TotalValue-VIV.PaidAmt>0 " & _
                    "And VIV.VendorID='" & strVenderID & "' And VIV.CompanyID='" & strCompanyID & "' And (Case When VIV.OrderType='' Then '46' Else VIV.OrderType End)='" & strOrderType & "' "
            Else
                strQry = "Select * from ( "
                strQry &= "Select *,Isnull(InvoiceAmt,0)-Isnull(AlreadyPaid,0) As BalanceToPaid From ( " & _
                   "Select PRRD.pRowID, PRRD.PaymentDetailID,PRRD.VPOInvoiceHdrID,VIV.InvoiceNo,VIV.TempInvoiceNo,VIV.InvoiceDate,VPODH.DNAmount," & _
                   "Isnull (VIV.TotalValue,0) - Isnull(VPODH.DNAmount,0)  As InvoiceAmt, " & _
                   "Isnull((Select Sum(ActualPaidAmt) from PaymentDetailRcptDtl PDR Inner Join PaymentDetails PD on PD.pRowID=PDR.PaymentDetailID Where PD.pRowID<>'" & strpRowIDHdr & "' And PD.Status<>'50' And PDR.PaymentDetailID=PRRD.PaymentDetailID ),0) AS AlreadyPaid, " & _
                   "PRRD.ActualPaidAmt,PRRD.CurrConv,PRRD.recEnable,PRRD.recDirty " & _
                   "From PaymentDetailRcptDtl PRRD " & _
                   "Inner Join VPOInvoice_View VIV on VIV.pRowID=PRRD.VPOInvoiceHdrID " & _
                   "left join VpoDnHdr VPODH on VPODH.InvHdrId=VIV.pRowID" & _
                   " Where  PRRD.PaymentDetailID='" & strpRowIDHdr & "' " & _
                   ") As T2 "

                strQry &= "       Union      "

                strQry &= "Select '' As pRowID,'' As PaymentDetailID,VIV.pRowID As VPOInvoiceHdrID,VIV.pRowID,VIV.InvoiceNo,VIV.TempInvoiceNo,VPODH.DNAmount, " & _
                  "VIV.TotalValue As InvoiceAmt,VIV.PaidAmt As AlreadyPaid, " & _
                  "Convert(money,0) As ActualPaidAmt,1 AS  CurrConv,0 As recEnable,0 As recDirty,((VIV.TotalValue)-(VIV.PaidAmt + VPODH.DNAmount)) As BalanceToPaid  " & _
                  "from VPOInvoice_View VIV " & _
                  "left join VpoDnHdr VPODH on VPODH.InvHdrId=VIV.pRowID" & _
                  " Where VIV.Status='65' And (VIV.TotalValue-(VIV.PaidAmt + VPODH.DNAmount)) > 0 " & _
                  "And VIV.VendorID='" & strVenderID & "' And VIV.CompanyID='" & strCompanyID & "' And (Case When VIV.OrderType='' Then '46' Else VIV.OrderType End)='" & strOrderType & "' " & _
                  "And  VIV.pRowID Not In (Select VPOInvoiceHdrID from PaymentDetailRcptDtl Where PaymentDetailID='" & strpRowIDHdr & "') "

                strQry &= "       ) YU order By  YU.recEnable Desc     "
            End If
            'Detail part
            DataSet = CommonFxn.GetData(strQry)
            dtDtl = DataSet.Tables(0)
            dtModLog = POFxn.CreateModLog

            FillPaymentMode()

            '----- Set Combo --------------------------------------------------
            If Not IsPostBack Then
                If Not dtHdr.Rows(0).Item("CurrencyID").ToString() = "" Then
                    FrontObject.FindDropDown(cboCurrency, dtHdr.Rows(0).Item("CurrencyID"))
                End If
                FrontObject.FindDropDown(cboPaymentMode, dtHdr.Rows(0).Item("PaymentMode"))
            End If
            CheckMode()
            
            cboCurrency.Visible = iReadonly = 0 And cboCurrency.Items.Count > 1


            Return True
        End Function

        Private Function LoadCommonObject() As Boolean
            If Not IsPostBack Then
                FrontObject = New FrontCommon(CommonFxn)
                FrontObject.FillGenDef(cboCurrency, "180", "MainDescr + Case Abbrv When '' Then '' Else ' ('+ Abbrv +')' End", "", "[Not Selected]")
            End If

            Return True
        End Function

        Private Function FillPaymentMode() As Boolean
            FrontObject = New FrontCommon(CommonFxn)
            Dim strQry As String
            strQry = " Select '' pGenRowID,'[Not Selected]'  MainDescr ,0 numVal1,0 numVal2,0 numVal3 " & _
                    " Union " & _
                    " Select pGenRowID, MainDescr, numVal1, numVal2, numVal3 from GenMst " & _
                     " Where GenID = '110' " & _
                     " Order by pGenRowID "
            DataSet = CommonFxn.GetData(strQry)
            If DataSet.Tables(0).Rows.Count < 1 Then Return False
            dt_PaymentMode = DataSet.Tables(0)
            If Not IsPostBack Then FrontObject.FillDropDown(cboPaymentMode, dt_PaymentMode)
            cboPaymentMode.Visible = (Trim(strAssoType) = "" Or cboPaymentMode.SelectedValue <> Trim(strAssoType)) And cboPaymentMode.Items.Count > 1
            Return True
        End Function

        Private Sub CheckMode()
            IsStatus = Val(dtHdr.Rows(0).Item("Status"))
            If IsStatus > 0 Then : IsReadOnly = 1 : Else : IsReadOnly = 0 : End If
            FrontObject = New FrontCommon(CommonFxn)
            btnSubmit.Visible = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & IIf(intMode > 0, "011", "001")) 'Edit And Add
            btnSubmit.Visible = IsStatus <> 70 And IsStatus <> 65 And IsStatus <> 50 And IsStatus <> 18
            btnApprove.Visible = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020") And IsStatus = 0 'Approve
            btnClose.Visible = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020") And IsStatus = 70 'Close
            btnDelete.Visible = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021") And IsStatus < 65 'Delete

            btnCancel.Visible = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "016") 'Cancel

            btnHold.Visible = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020") And IsStatus = 0 'Hold

            btnRework.Visible = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020") And (IsStatus = 18 Or IsStatus = 70) 'Rework
            If IsStatus = 18 Then btnHold.Visible = False : btnCancel.Visible = False : btnDelete.Visible = False : btnClose.Visible = False
            If IsStatus = 65 And IsStatus = 50 Then btnHold.Visible = False : btnRework.Visible = False : btnCancel.Visible = False : btnDelete.Visible = False : btnClose.Visible = False : btnApprove.Visible = False
            ' --------------------------------------------------------------------------------
            cboCurrency.Enabled = IsReadOnly < 1
            cboPaymentMode.Enabled = IsReadOnly < 1

        End Sub

        Private Sub BuildDocMenu()
            Dim c1MenuItem As New C1MenuItem

            C1MenuDocPrint.Items.Clear()


            ' --- Save ---------------------------------------
            If btnSubmit.Visible Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, IIf(intMode > 0, "Update", "Save"), "javascript:ClickServerSizeButton(" & Chr(34) & btnSubmit.ClientID & Chr(34) & ")", "..\..\sysImages\icon_Save.gif")
                C1MenuDocPrint.Items.Add(c1MenuItem)
            End If
            ' ------------------------------------------------

            ' --- Rework PO -----------------------------------
            If btnRework.Visible And intMode > 0 Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, " Rework", "javascript:ClickServerSizeButton(" & Chr(34) & btnRework.ClientID & Chr(34) & ")", "..\..\sysImages\undo.gif")
                C1MenuDocPrint.Items.Add(c1MenuItem)
            End If
            ' ------------------------------------------------

            ' --- Hold ---------------------------------------
            If btnHold.Visible And intMode > 0 Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, "Hold", "javascript:ClickServerSizeButton(" & Chr(34) & btnHold.ClientID & Chr(34) & ")", "..\..\sysImages\flag_red.gif")
                C1MenuDocPrint.Items.Add(c1MenuItem)
            End If
            ' ------------------------------------------------

            ' --- Approve --------------------------------------
            If btnApprove.Visible And intMode > 0 Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, " Approve", "javascript:ClickServerSizeButton(" & Chr(34) & btnApprove.ClientID & Chr(34) & ")", "..\..\sysImages\accept.gif")
                C1MenuDocPrint.Items.Add(c1MenuItem)
            End If
            ' ------------------------------------------------

            '' --- Cancel --------------------------------------
            If btnCancel.Visible And intMode > 0 Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, " Cancel", "javascript:ClickServerSizeButton(" & Chr(34) & btnCancel.ClientID & Chr(34) & ")", "..\..\sysImages\BookClosr.gif")
                C1MenuDocPrint.Items.Add(c1MenuItem)
            End If
            ' ------------------------------------------------

            ' --- Close --------------------------------------
            If btnClose.Visible And intMode > 0 Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, " Close", "javascript:ClickServerSizeButton(" & Chr(34) & btnClose.ClientID & Chr(34) & ")", "..\..\sysImages\icon_book.gif")
                C1MenuDocPrint.Items.Add(c1MenuItem)
            End If
            ' ------------------------------------------------

            ' --- Delete PO -----------------------------------
            If btnDelete.Visible And intMode > 0 Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, " Delete", "javascript:ClickServerSizeButton(" & Chr(34) & btnDelete.ClientID & Chr(34) & ")", "..\..\sysImages\delete.png")
                C1MenuDocPrint.Items.Add(c1MenuItem)
            End If
            '------------------------------------------------

            C1MenuDocPrint.Visible = C1MenuDocPrint.Items.Count > 0
            C1MenuDocPrint.ClickToOpen = CBool(CommonFxn.User.ScreenType)
        End Sub

#End Region

#Region " Form Config - Collapsible Pabel "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SaveFormConfig(ByVal str0FormID As String, ByVal str0ContectID As String, ByVal int0ShowNoShow As Int16) As Integer
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            FrontObject.SaveFormConfig(str0FormID, str0ContectID, int0ShowNoShow)
            SaveFormConfig = FrontObject.GetFormConfigHiddenCount(str0FormID)
        End Function
#End Region

#Region "Ajax Method"
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetAmountToBePaid(ByVal InvHdrId As String) As Double
            Dim dblAmtTopePaid As Double
            Dim jDs As DataSet
            Dim dtInvoiceAmt, dtPaidAmt As DataTable
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            strQry = "with vpoInvoice as ( Select Isnull(invHdr.TaxAmount,0) Tax,(Select Isnull(Sum(TotalAmt),0) from VPOInvoicePODtl " & _
                " where InvoiceHdrID=InvHdr.pRowID ) as TotalAmount from VPOInvoiceHdr invHdr where invHdr.pRowID='" & Trim(InvHdrId) & "'  " & _
                " ) Select (tax+totalAmount)as InvoiceAmt from vpoInvoice "
            strQry &= "             " & Chr(253) & "            " & _
                 " select Isnull(Sum(Isnull(PaidAmt,0)),0) PaidAmt from dbo.PaymentDetails where InvoiceHdrID='" & Trim(InvHdrId) & "'"
            jDs = CommonFxn.GetData(strQry)
            dtInvoiceAmt = jDs.Tables(0)
            dtPaidAmt = jDs.Tables(1)
            If dtInvoiceAmt.Rows.Count > 0 AndAlso dtPaidAmt.Rows.Count > 0 Then
                dblAmtTopePaid = dtInvoiceAmt.Rows(0).Item("InvoiceAmt") - dtPaidAmt.Rows(0).Item("PaidAmt")
            Else
                dblAmtTopePaid = 0
            End If
            Return dblAmtTopePaid
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function VPODateHTML(ByVal i As Integer, ByVal sDate As String, ByVal sProwID As String) As String
            Dim sHTML As String
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            sHTML = FrontObject.GetC1DateTextHTML("txtDelvDate_" & i & "", "hdDelvDate_" & i & "", sDate, intDtFormat, sProwID.Length < 2, False)
            Return sHTML
        End Function
#End Region

#Region "Display HTML"
        Public Sub InvoiceDetailSection()
            Dim strAnchorString As String
            Dim dblBalanceToPaid As Double
            Dim intShowNoShow As FrontCommon.FormContentShow
            intShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "InvDtl")
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            '======== Column Heading ======================================================================
            Response.Write("<tr class='silver' height='22'>")
            Response.Write("<td colspan='8' class='BorderLeftSilver BorderTopSilver BorderBottomWhite'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
           " onclick='ShowTree(" & Chr(34) & "InvDtl" & Chr(34) & ", true)' " & _
           " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                   & "/sysImages/" & IIf(intShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
           " name='exImg" & "InvDtl" & "' id='exImg" & "InvDtl" & "' />")



            Response.Write("&nbsp;<a id='InvoiceDetail' name='InvoiceDetail' class='questext Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "InvDtl" & Chr(34) & ", true)' style='Font-Weight:" & IIf(intShowNoShow = FrontCommon.FormContentShow.Expand, "Bold", "normal") & ";'>")
            Response.Write("Invoice Details</a>")


            Response.Write("</td>")
            Response.Write("<td  align='Left' class='BorderTopSilver  BorderRightSilver BorderBottomWhite'>")
            Response.Write("</td>")
            Response.Write("</tr>")

            'Header Row
            '-------- Row 1 ---------------------------------------------------
            Response.Write("<tr height='18' id='ex" & "InvDtl" & "' name='ex" & "InvDtl" & "' style='display: " & IIf(intShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td align='center' width='48%' colspan='5' valign='middle' class='silver BorderLeftSilver BorderRightWhite BorderBottomWhite Bold XXSmall'>Invoice Details</td>")

            Response.Write("<td align='center' width='30%' colspan='4' valign='middle' class='silver BorderRightSilver BorderBottomWhite Bold XXSmall'>Payment Details</td>")
            Response.Write("</tr>")
            '------------------------------------------------------------------
            '-------- Row 2 ---------------------------------------------------
            Response.Write("<tr height='18' id='ex" & "CNInvDtl" & "' name='ex" & "CNInvDtl" & "' style='display: " & IIf(intShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "' >")
            Response.Write("<td align='center' width='1%' align='center' valign='middle' class='silver BorderLeftSilver BorderBottomSilver Bold XXSmall'>")
            Response.Write("<input type=checkbox id='chkAllInvoice' name='chkAllInvoice' value='1' onclick=javascript:ChkAllList(this) " & IIf(IsReadOnly > 0, "disabled", "") & " />")
            Response.Write("</td>")
            Response.Write("<td align='center' colspan='1' width='9%' valign='middle' class='silver BorderRightWhite BorderBottomSilver Bold XXSmall'>Invoice No&nbsp;</td>")
            Response.Write("<td align='center' width='4%' valign='middle' class='silver BorderRightWhite BorderBottomSilver Bold XXSmall'>Invoice Date</td>")
            Response.Write("<td align='center' colspan='2' width='10%' valign='middle' class='silver BorderRightWhite BorderBottomSilver Bold XXSmall'>Invoice Amount</td>")
            Response.Write("<td align='center' colspan='2' width='10%' valign='middle' class='silver BorderRightWhite BorderBottomSilver Bold XXSmall'>Paid T-D</td>")
            Response.Write("<td align='center' colspan='1' width='6%' valign='middle' class='silver BorderRightWhite BorderBottomSilver Bold XXSmall'>Balance To Paid</td>")
            Response.Write("<td align='center' width='6%' valign='middle' class='silver BorderBottomSilver Bold XXSmall BorderRightSilver'>Payment<br>")
            Response.Write("<input type=checkbox id='chkAdjuctTotalAmt' name='chkAdjuctTotalAmt' value='" & Val(dtHdr.Rows(0).Item("ComputedType")) & "' onclick='CalculateTotalAdjustAmt()'  " & IIf(Val(dtHdr.Rows(0).Item("ComputedType")) > 0, "checked", "") & "   " & IIf(IsReadOnly > 0, "disabled", "") & "  />")
            Response.Write("</td>")
            Response.Write("</tr>")
            For I = 0 To dtDtl.Rows.Count - 1
                strAnchorString = "javascript:jsCallMasterForm(" & Chr(34) & "VPOINV" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(I).Item("VPOInvoiceHdrID")) & Chr(34) & "," & Chr(34) & Trim(dtHdr.Rows(0).Item("OrderType")) & Chr(34) & "," & Chr(34) & "301033000" & Chr(34) & ")"
                Response.Write("<tr height='18' id='ex" & "InvDtl" & "' name='ex" & "InvDtl" & "' style='display: " & IIf(intShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
                dblBalanceToPaid = Val(dtDtl.Rows(I).Item("InvoiceAmt")) - Val(dtDtl.Rows(I).Item("AlreadyPaid"))
                '1.CheckBox
                Response.Write("<td width='1%' align='center' valign='top' class='BorderLeftSilver BorderTop BorderRight questext2'>")
                Response.Write("<input type=checkbox id='chkInvoice_" & I & "' name='chkInvoice_" & I & "' value='" & Val(dtDtl.Rows(I).Item("recEnable")) & "' " & IIf(Val(dtDtl.Rows(I).Item("recEnable")) > 0, " checked ", "") & " onclick=javascript:OnChkSelect(this," & I & ")    " & IIf(IsReadOnly > 0, "disabled", "") & " />")
                Response.Write("<input type='hidden' id='hdpRowID_" & I & "' name='hdpRowID_" & I & "' value='" & Trim(dtDtl.Rows(I).Item("pRowID")) & "' />")
                Response.Write("<input type='hidden' id='hdInvoiceHdrID_" & I & "' name='hdInvoiceHdrID_" & I & "' value='" & Trim(dtDtl.Rows(I).Item("VPOInvoiceHdrID")) & "' />")
                Response.Write("<input type='hidden' id='hdInvoiceTAmt_" & I & "' name='hdInvoiceTAmt_" & I & "' value='" & Val(dtDtl.Rows(I).Item("InvoiceAmt")) & "' />")
                Response.Write("<input type='hidden' id='hdInvoiceAlreadyPaid_" & I & "' name='hdInvoiceAlreadyPaid_" & I & "' value='" & Val(dtDtl.Rows(I).Item("AlreadyPaid")) & "' />")
                Response.Write("<input type='hidden' id='hdInvoiceBalanceToPaid_" & I & "' name='hdInvoiceBalanceToPaid_" & I & "' value='" & Val(dblBalanceToPaid) & "' />")
                'Response.Write("<input type='hidden' id='hdCurrID_" & I & "' name='hdCurrID_" & I & "' value='" & Trim(dtDtl.Rows(I).Item("CurrencyID")) & "' />")
                'Response.Write("<input type='hidden' id='hdCurrDesc_" & I & "' name='hdCurrDesc_" & I & "' value='" & Trim(dtDtl.Rows(I).Item("CurrencyDescr")) & "' />")
                Response.Write("</td>")


                '2.Invoice No
                Response.Write("<td width='8%' align='left' valign='top' class='BorderTop BorderRight questext2'>")
                Response.Write("&nbsp;&nbsp;<a class='questions' href='" & strAnchorString & "'>" & Trim(dtDtl.Rows(I).Item("InvoiceNo")) & "</a>&nbsp;")
                Response.Write("<br>")
                Response.Write("<a id='advPaymentHistory' name='advPaymentHistory' class='AncHomePage' onclick=javascript:OpenC1Window('" & Trim(dtDtl.Rows(I).Item("VPOInvoiceHdrID")) & "'); >Payment History</a>")
                Response.Write("</td>")
                '3.Invoice Date
                Response.Write("<td nowrap width='4%' align='center' valign='top' class='BorderRight BorderTop questext2'>")
                Response.Write("<a class='questions' href='" & strAnchorString & "'>" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(I).Item("InvoiceDate"), intDtFormat, True, False) & "</a>&nbsp;</td>")

                '4.Total Invoice Amount
                Response.Write("<td colspan='2' nowrap width='6%' align='right' valign='top' class='BorderRight BorderTop questext2'>")
                Response.Write(Format(dtDtl.Rows(I).Item("InvoiceAmt"), "0.00"))
                Response.Write("&nbsp;&nbsp;</td>")

                '5.Paid Till Date
                Response.Write("<td colspan='2' nowrap width='6%' align='right' valign='top' class='BorderRight BorderTop questext2'>")
                Response.Write(Format(dtDtl.Rows(I).Item("AlreadyPaid"), "0.00"))
                Response.Write("&nbsp;&nbsp;</td>")


                '5.Paid Till Date
                Response.Write("<td  nowrap width='6%' align='right' valign='top' class='BorderRight BorderTop questext2'>")
                Response.Write(Format(dblBalanceToPaid, "0.00"))
                Response.Write("&nbsp;&nbsp;</td>")

                '5.Paid Till Date
                Response.Write("<td nowrap width='6%' align='center' valign='top' class='yellow BorderRight BorderTop questext2'>")
                Response.Write("<input type='text' id='txtActualPaidAmt_" & I & "' name='txtActualPaidAmt_" & I & "' value='" & Format(dtDtl.Rows(I).Item("ActualPaidAmt"), "0.00") & "' class='InputNoBorder yellow questext2' style='width:70px;text-align:right;' onchange=javascript:ValidPayment(" & I & ") " & IIf(Val(dtHdr.Rows(0).Item("ComputedType")) > 0 Or (Val(dtDtl.Rows(I).Item("recEnable")) < 1) Or IsReadOnly > 0, "readonly", "") & " />")
                Response.Write("</td>")

                Response.Write("</tr>")
            Next
            Response.Write(" <tr><td class='NinePX BorderTopSilver' colspan='9'>&nbsp;<input id='hdTotalLength' name='hdTotalLength' type='hidden' value='" & Val(dtDtl.Rows.Count) & "' /></td></tr>")

            Response.Write("</table>")
        End Sub
#End Region

#Region "Common Function"
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

#Region "Get & Save"
        Public Function GetHeader() As Boolean
            Dim blnDirty As Boolean
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CurrencyID", Trim(cboCurrency.SelectedValue), blnDirty)

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PaymentDate", Trim(Request("txtPaymentDate")), blnDirty, "D")

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PaymentMode", Trim(cboPaymentMode.SelectedValue), blnDirty)

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "Remarks", Trim(Request("txtRemarks")), blnDirty)

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "TotalAmt", Val(Request("txtBalancedAmt")), blnDirty)

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "RefNo", Trim(Request("txtRefNo")), blnDirty)

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "BankName", Trim(Request("txtBankName")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PayMentNo", Trim(Request("txtPaymentNo")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ComputedType", Val(Request("chkAdjuctTotalAmt")), blnDirty, "C")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "TranDate", Trim(Request("txtTransDate")), blnDirty, "D")
            GetHeader = blnDirty
        End Function
        Public Function GetDetail() As Boolean
            Dim arr(), arrRow() As String
            Dim intCounter As Integer
            Dim drDtl() As DataRow

            If Trim(Request("hdSaveInvDtl")) = "" Then Return False
            arrRow = Split(Trim(Request("hdSaveInvDtl")), "~")

            If IsNothing(arrRow) Then Return False
            For intCounter = 0 To arrRow.Length - 1
                arr = Split(arrRow(intCounter), "|")
                If arr.Length < 4 Then ReDim Preserve arr(4)
                drDtl = dtDtl.Select(" pRowID='" & Trim(arr(0)) & "' And VPOInvoiceHdrID='" & Trim(arr(1)) & "'")

                If drDtl.Length > 0 Then
                    drDtl(0).Item("InvoiceAmt") = Val(arr(2))
                    drDtl(0).Item("ActualPaidAmt") = Val(arr(4))
                    drDtl(0).Item("recEnable") = Val(arr(5))
                    drDtl(0).Item("recDirty") = Val(arr(5))
                    GetDetail = True

                End If
            Next
            GetDetail = True
        End Function
        Private Function SaveDetails(ByVal strHdrID As String) As Boolean
            Dim i As Integer
            Dim strNewRowID, strInvIDs As String

            ' -- Save Invoice Details -------------------------------------------------
            strNewRowID = "" : strInvIDs = ""
            For i = 0 To dtDtl.Rows.Count - 1
                If Trim(dtDtl.Rows(i).Item("pRowID")) = "" Then
                    If Val(dtDtl.Rows(i).Item("recEnable")) > 0 Then    ' Insert
                        strNewRowID = CommonFxn.GenerateNewID("PaymentDetailRcptDtl")
                        strQry = " INSERT INTO PaymentDetailRcptDtl (pRowID,LocID,PaymentDetailID,VPOInvoiceHdrID ,InvoiceAmt,CurrConv,ActualPaidAmt," & _
                            " recEnable,recDirty,recAddUser,recAddDt,recUser,recDt) " & _
                            " Values('" & Trim(strNewRowID) & "','" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & Trim(strHdrID) & "', '" & Trim(dtDtl.Rows(i).Item("VPOInvoiceHdrID")) & "', " & _
                            " '" & Trim(dtDtl.Rows(i).Item("InvoiceAmt")) & "', " & _
                            " " & Val(dtDtl.Rows(i).Item("CurrConv")) & ", " & _
                            " " & Val(dtDtl.Rows(i).Item("ActualPaidAmt")) & ", " & _
                            " 1,1,'" & CommonFxn.User.ID & "',getDate(),'" & CommonFxn.User.ID & "',getDate() )"
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not Insert PO No. " & Trim(dtDtl.Rows(i).Item("InvoiceNo")) & " in Vendor Payment Detail.")
                            Return False
                        End If
                    End If
                Else
                    If Val(dtDtl.Rows(i).Item("recEnable")) > 0 Then
                        If Val(dtDtl.Rows(i).Item("recEnable")) > 0 Then
                            strQry = " Update PaymentDetailRcptDtl set " & _
                                 " CurrConv = " & Val(dtDtl.Rows(i).Item("CurrConv")) & ", " & _
                                 " ActualPaidAmt = " & Val(dtDtl.Rows(i).Item("ActualPaidAmt")) & ", " & _
                                 " recUser='" & CommonFxn.User.ID & "', recDt=getdate() " & _
                                 " Where pRowID = '" & Trim(dtDtl.Rows(i).Item("pRowID")) & "' "

                            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                ErrorCode2Msg("Could not update Po NO. " & Trim(dtDtl.Rows(i).Item("InvoiceNo")) & " in Vendor Payment Detail.")
                                Return False
                            End If
                        End If
                    Else                                                    ' Remove
                        strQry = " Delete PaymentDetailRcptDtl " & _
                             " Where pRowID = '" & Trim(dtDtl.Rows(i).Item("pRowID")) & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not remove Invoice " & Trim(dtDtl.Rows(i).Item("InvoiceNo")) & " in Vendor Payment Detail.")
                            Return False
                        End If
                    End If
                End If
            Next
            ' -------------------------------------------------------------------------


            ' -------------------------------------------------------------------------

            Return True
        End Function
#End Region

#Region "Server Event"
        Protected Sub btnSaveDetails_Click(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSubmit.ServerClick
            Dim blnHdrDirty, blnDtlDirty As Boolean

            ' -- Get Form Values to Datatables ----------------------------------------
            blnHdrDirty = GetHeader()
            blnDtlDirty = GetDetail()
            ' -------------------------------------------------------------------------

            '-- Server Side Validation -----------------------------------------------
            If blnHdrDirty Then
                If CommonFxn.CodeGenerationLogic.IsFeedable("73") Then
                    strQry = " Select pRowID From PaymentDetails " & _
                        " Where pRowID <> '" & strpRowIDHdr & "' " & _
                        "       And CompanyID " & IIf(Trim(dtHdr.Rows(0).Item("CompanyID")) = "", " is null", " = '" & dtHdr.Rows(0).Item("CompanyID") & "'") & " " & _
                        "       And PayMentNo = '" & Replace(dtHdr.Rows(0).Item("PayMentNo"), "'", "''") & "' "
                    DataSet = CommonFxn.GetData(strQry)
                    If DataSet.Tables(0).Rows.Count > 0 Then
                        ErrorCode2Msg("Duplicate Vendor Payment No!")
                        Exit Sub
                    End If
                End If
            End If
            '-------------------------------------------------------------------------

            '======== Save Data ===========================================================================
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If

            If intMode = 0 And strpRowIDHdr = "" Then
                strpRowIDHdr = CommonFxn.GenerateNewID("PaymentDetails")
                strQry = "Insert Into PaymentDetails (pRowID, LocID, OrderType,PayMentNo,PayMentSrNo,InvoiceHdrID, CompanyID, VendorID,CurrencyID, PaymentDate, " & _
                     " TotalAmt,PaymentMode,ComputedType,Remarks,RefNo,BankName,TranDate,Status, recEnable,  " & _
                     " recDirty, recAddUser, recAddDt, recUser, recDt) " & _
                     " Values ( '" & Trim(strpRowIDHdr) & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                     " '" & Trim(dtHdr.Rows(0).Item("OrderType")) & "' ," & _
                     " '" & Trim(dtHdr.Rows(0).Item("PayMentNo")) & "' ," & _
                     " " & Trim(dtHdr.Rows(0).Item("PayMentSrNo")) & " ," & _
                     " '' ," & _
                     " '" & Trim(dtHdr.Rows(0).Item("CompanyID")) & "' ," & _
                     " '" & Trim(dtHdr.Rows(0).Item("VendorID")) & "' ," & _
                     " '" & Trim(dtHdr.Rows(0).Item("CurrencyID")) & "' ," & _
                     " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("PaymentDate"), intDtFormat), intDtFormat) & ", " & _
                     " " & Val(dtHdr.Rows(0).Item("TotalAmt")) & ", " & _
                     " '" & Trim(dtHdr.Rows(0).Item("PaymentMode")) & "' ," & _
                     " " & Val(dtHdr.Rows(0).Item("ComputedType")) & ", " & _
                     " '" & Trim(dtHdr.Rows(0).Item("Remarks")) & "' ," & _
                     " '" & Trim(dtHdr.Rows(0).Item("RefNo")) & "' ," & _
                     " '" & Trim(dtHdr.Rows(0).Item("BankName")) & "' ," & _
                     " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("TranDate"), intDtFormat), intDtFormat) & ", " & _
                     " 00,1,1,'" & CommonFxn.User.ID & "', getDate(),'" & CommonFxn.User.ID & "', getDate() ) "
                If CommonFxn.ExecuteQuery(strQry, strpRowIDHdr, "Insertion", "PaymentDetails") < 0 Then
                    ErrorCode2Msg("Could not Insert the  Header Information !!")
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    strpRowIDHdr = ""
                    Exit Sub
                End If
            Else
                strQry = " Update PaymentDetails set " & _
              " PaymentDate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("PaymentDate"), intDtFormat), intDtFormat) & ", " & _
              " TranDate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("TranDate"), intDtFormat), intDtFormat) & ", " & _
              " TotalAmt = " & Val(dtHdr.Rows(0).Item("TotalAmt")) & " ," & _
              " ComputedType = " & Val(dtHdr.Rows(0).Item("ComputedType")) & " ," & _
              " BankName = '" & Trim(dtHdr.Rows(0).Item("BankName")) & "' ," & _
              " RefNo = '" & Trim(dtHdr.Rows(0).Item("RefNo")) & "' ," & _
              " CurrencyID = '" & Trim(dtHdr.Rows(0).Item("CurrencyID")) & "' ," & _
              " PaymentMode = '" & Trim(dtHdr.Rows(0).Item("PaymentMode")) & "' ," & _
              " Remarks = '" & Trim(dtHdr.Rows(0).Item("Remarks")) & "' ," & _
              " recUser='" & Trim(CommonFxn.User.ID) & "', recdt=getDate() " & _
              " Where pRowID = '" & Trim(strpRowIDHdr) & "' "
                If CommonFxn.ExecuteQuery(strQry, strpRowIDHdr, "Updation", "PaymentDetails") < 0 Then
                    ErrorCode2Msg("Could not Update Header Information !!")
                    CommonFxn.ExecuteQuery("Rollback Tran")
                End If
            End If

            '-- Genrate Commission Note No. ------------------------------------------------
            If Not CommonFxn.CodeGenerationLogic.GenerateNumber("73", strpRowIDHdr) Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Generate Vendor Payment No!")
                strpRowIDHdr = ""
                Exit Sub
            End If


            'Detail Part Start
            If Not SaveDetails(strpRowIDHdr) Then
                CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                Exit Sub
            End If
            'Detail Part Start

            If intMode = 0 Then
                blnRefresh = True : intMode = 1
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "script", " ACN_AfterHeader('" & strpRowIDHdr & "','" & strOptionID & "','" & strOrderType & "','" & strCompanyID & "','" & strVenderID & "');", True)
            End If

            ' -------------------------------------------------------------------------
            CommonFxn.ExecuteQuery("Commit Tran")
            ErrorCode2Msg("")
            blnRefresh = True
            LoadDataTables()
        End Sub
#End Region

#Region " Update Status And Delete "
        Private Sub SaveStatus_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnClose.ServerClick, btnCancel.ServerClick, btnHold.ServerClick, btnRework.ServerClick, btnApprove.ServerClick, btnDelete.ServerClick
            Dim strErrMsg, strStatus As String
            Select Case UCase(sender.id)
                Case "BTNCANCEL"
                    strStatus = "50"
                Case "BTNCLOSE"
                    strStatus = "65"
                Case "BTNHOLD"
                    strStatus = "18"
                Case "BTNAPPROVE"
                    strStatus = "70"
                Case "BTNREADY"
                    strStatus = "20"
                Case "BTNREWORK"
                    strStatus = "00"
                Case "BTNDELETE"
                    strStatus = "90"
                Case Else
                    strStatus = "00"
            End Select

            If strStatus = "90" Then
                strErrMsg = POFxn.RemoveVendorPaymentDtl(strpRowIDHdr)
            Else
                strErrMsg = POFxn.SaveVendorPaymentstatus(strpRowIDHdr, strStatus, Trim(Request("hdCancelReason")))
            End If


            If Trim(strErrMsg) <> "" Then
                ErrorCode2Msg(strErrMsg)
                Exit Sub
            End If

            intCloseMe = IIf(InStr("--BTNCANCEL--BTNCLOSE--BTNDELETE--", UCase(sender.id)) > 0, 1, 0)

            If intCloseMe = 0 Then LoadDataTables()

            blnRefresh = True
        End Sub
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder
            Dim spaymentMode As String
            spaymentMode = ""

            If (dt_PaymentMode.Rows.Count > 0) Then
                For i = 0 To dt_PaymentMode.Rows.Count - 1
                    If spaymentMode <> "" Then spaymentMode &= "|"
                    spaymentMode &= Trim(dt_PaymentMode.Rows(i).Item("pGenRowID")) & "~"
                    spaymentMode &= Trim(dt_PaymentMode.Rows(i).Item("MainDescr")) & "~"
                    spaymentMode &= Val(dt_PaymentMode.Rows(i).Item("Numval1")) & "~"
                    spaymentMode &= Val(dt_PaymentMode.Rows(i).Item("Numval2")) & "~"
                    spaymentMode &= Val(dt_PaymentMode.Rows(i).Item("Numval3"))
                Next
            End If

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../../ajax/BuyerEaseBH.VPOPaymentEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOver_JS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            Page.ClientScript.RegisterClientScriptInclude("VPOPaymentEntryJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Inventory/Accounts/VPOPaymentEntryJs.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('VPOPaymentEntry', VPOPaymentEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            sbScript.Append(" var PaymentMode='" & spaymentMode & "';" & vbNewLine)

            sbScript.Append(" function PaymentModeChange() {")
            sbScript.Append(" var numVal1=0,numVal2=0,numVal3=0;")

            sbScript.Append("  var SelectedMode=GetValueByID('cboPaymentMode','vcbo'); " & vbNewLine)
            sbScript.Append(" SetValueByID('hdPaymentMode', '', SelectedMode); " & vbNewLine)

            sbScript.Append(" var strValue = PaymentMode.split('|');" & vbNewLine)
            sbScript.Append(" for( j = 0; j < strValue.length; j++ ) {" & vbNewLine)
            sbScript.Append(" var strValue1 = strValue[j].split('~');" & vbNewLine)
            sbScript.Append(" var ID = strValue1[0]; " & vbNewLine)
            sbScript.Append(" var Mode = strValue1[1]; " & vbNewLine)
            sbScript.Append(" if(ID==SelectedMode){" & vbNewLine)

            sbScript.Append(" numVal1 = strValue1[2]; " & vbNewLine)
            sbScript.Append(" numVal2 = strValue1[3]; " & vbNewLine)
            sbScript.Append(" numVal3 = strValue1[4]; " & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            sbScript.Append("}" & vbNewLine)

            sbScript.Append(" if(getInteger(numVal1)>0){ SetAttributeByID('RefNo','','visibility','visible'); SetAttributeByID('RefNo1','','visibility','visible');  }else{ SetAttributeByID('RefNo','','visibility','hidden'); SetAttributeByID('RefNo1','','visibility','hidden'); } " & vbNewLine)
            sbScript.Append(" if(getInteger(numVal2)>0){ SetAttributeByID('RefName','','visibility','visible'); SetAttributeByID('RefName1','','visibility','visible');  }else{ SetAttributeByID('RefName','','visibility','hidden'); SetAttributeByID('RefName1','','visibility','hidden'); } " & vbNewLine)
            sbScript.Append(" if(getInteger(numVal3)>0){ SetAttributeByID('RefDate','','visibility','visible'); SetAttributeByID('RefDate1','','visibility','visible');  }else{ SetAttributeByID('RefDate','','visibility','hidden'); SetAttributeByID('RefDate1','','visibility','hidden'); } " & vbNewLine)

            sbScript.Append(" }" & vbNewLine)

            sbScript.Append(" PaymentModeChange(); " & vbNewLine)



            sbScript.Append(BuildClientSideScript_Main())

            '' ----------------------------------------------------------------------

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            If blnRefresh = True Then
                sbScript.Append(" SetParentAttributeByID('btnRefreshFromChild','','click',''); " & vbNewLine)
            End If

            '-----------------------------------------------------------------------

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
        Protected Function BuildClientSideScript_Main() As String
            Dim sbScript As String = ""
            sbScript &= " function CallSubmitN()" & vbNewLine
            sbScript &= "{" & vbNewLine

            If CommonFxn.CodeGenerationLogic.IsFeedable("73") Then
                sbScript &= " var AutoGenerateNo=GetValueByID('txtPaymentNo'); " & vbNewLine
                sbScript &= "" & vbNewLine
                sbScript &= " if(IsBlank(AutoGenerateNo)) " & vbNewLine
                sbScript &= " { " & vbNewLine
                sbScript &= "" & vbNewLine
                sbScript &= " alert('Enter Vendor Payment number!'); " & vbNewLine
                sbScript &= "" & vbNewLine
                sbScript &= " return false; " & vbNewLine
                sbScript &= " } " & vbNewLine
            End If

            'Validation For Invoice Selection
            sbScript &= " var Result=0,ML=getInteger(GetValueByID('hdTotalLength')); " & vbNewLine
            sbScript &= " for(var RR=0;RR<ML;RR++) { if( getInteger(GetValueByID('chkInvoice_' +RR, 'nchk')) ){ Result=1;  } }  " & vbNewLine
            sbScript &= " if(Result<1){ alert('Please select at least one invoice detail!'); return false; } " & vbNewLine
            'Validation For Invoice Selection




            sbScript &= "  var GetTValue = getNumeric(GetValueByID('txtBalancedAmt')); " & vbNewLine
            sbScript &= "  var AdjustAmt=getNumeric(GetTotalValue()); " & vbNewLine
            sbScript &= " if(AdjustAmt>GetTValue) { " & vbNewLine
            sbScript &= " alert('Amount Adjusted is more than the total amount.Please verify!');  " & vbNewLine
            sbScript &= "return false; " & vbNewLine
            sbScript &= " } " & vbNewLine
            sbScript &= "" & vbNewLine
            sbScript &= " if( ! SaveAgentCNDtl() ) { return false; }" & vbNewLine
            sbScript &= "" & vbNewLine
            sbScript &= "" & vbNewLine

            sbScript &= "return true; " & vbNewLine
            sbScript &= "}" & vbNewLine



            sbScript &= " function SaveAgentCNDtl() {" & vbNewLine
            sbScript &= "  var i, str = '', strFldSep = '|'; " & vbNewLine
            sbScript &= " var MaxLength=getInteger(GetValueByID('hdTotalLength')); " & vbNewLine
            'For Loop Start 'chkInvoice_
            sbScript &= " for(var R=0;R<MaxLength;R++) { " & vbNewLine
            sbScript &= " var pRowID=GetValueByID('hdpRowID_'+R); " & vbNewLine
            sbScript &= " var InvHdrID=GetValueByID('hdInvoiceHdrID_'+R); " & vbNewLine
            sbScript &= "  str += (IsBlank(str) ? '' : '~') " & vbNewLine
            sbScript &= "      str += pRowID; //pRowID----0 " & vbNewLine
            sbScript &= "      str += strFldSep + InvHdrID; //InvoiceHdrID----1" & vbNewLine
            sbScript &= "      str += strFldSep + GetValueByID('hdInvoiceTAmt_'+R);" & vbNewLine
            sbScript &= "      str += strFldSep + GetValueByID('hdInvoiceAlreadyPaid_'+R); " & vbNewLine
            sbScript &= "      str += strFldSep + GetValueByID('txtActualPaidAmt_'+R); " & vbNewLine
            sbScript &= "      str += strFldSep + getInteger(GetValueByID('chkInvoice_' +R, 'nchk'));" & vbNewLine
            sbScript &= "" & vbNewLine
            sbScript &= "}" & vbNewLine
            'For Loop End 
            sbScript &= " " & vbNewLine
            sbScript &= " SetValueByID('hdSaveInvDtl', '', str); " & vbNewLine
            sbScript &= "return true ; }" & vbNewLine


            sbScript &= " function ValidationRule() {" & vbNewLine
            sbScript &= " var Result=0; " & vbNewLine
            sbScript &= " var MaxLength=getInteger(GetValueByID('hdTotalLength')); " & vbNewLine

            sbScript &= "  for(var R=0;R<MaxLength;R++) { " & vbNewLine
            sbScript &= " if( getInteger(GetValueByID('chkInvoice_' +R, 'nchk')) ){ Result=1;  } " & vbNewLine
            sbScript &= " } " & vbNewLine
            sbScript &= "" & vbNewLine
            sbScript &= " if(Result<1){ alert('Please select at least one invoice detail!'); return false; } " & vbNewLine
            sbScript &= " else{ " & vbNewLine
            sbScript &= " var s = confirm('Are you sure to APPROVE the the Payment Entry Details?'); " & vbNewLine
            sbScript &= " if (s == true) { return true;} else{ return false; }  " & vbNewLine
            sbScript &= "}" & vbNewLine

            sbScript &= "}" & vbNewLine

            Return sbScript
        End Function
#End Region
    End Class

End Namespace
