Namespace BuyerEaseBH

    Partial Class LCPaymentNav
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public Dataset As New DataSet
        Public dtDtl, dtItem As DataTable

        Public strOptionID, strStyleID, strParamString, strInviceID, strParamText, arrParamString(), strValue, strAnchorString As String
        Public intDtFormat, intMode As Integer
        Public intPageSize, intSelectedPage, intTotalPages, CountLength As Integer
        Public blnRaiseDebitNote, blnDebitNote As Boolean
        Public POFxn As POClass
        '----------------------------------------------------------------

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

            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
            '-------------------------------------------------------

            strOptionID = Trim(Request("OptionID"))
            strParamString = Trim(Request("ParamInfo"))
            strInviceID = Trim(Request("pRowID"))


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
                    arrParamString(intLoop) = "'" & Replace(arrParamString(intLoop), ",", "','") & "'"
                End If
            Next
            If Not Page.IsPostBack And CommonFxn.User.UserPreferences.Item("PaymentView") = 1 And arrParamString(25) = 0 Then
                arrParamString(25) = 18
            End If
            ' ----- Work on Paging ---------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' ------------------------------------------------------------------
            If Trim(strInviceID) <> "" Then arrParamString(25) = 99
            '--------------------------

            If Not Page.IsPostBack Then
                btnSearchGo_ServerClick(sender, e)
            End If
            dtDtl = FillData()

            btnSubmit.Attributes.Add("onclick", "return callSubmit()")
            ErrorCode2Msg()
            Me.Title = "LC Payment(s)"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub

        Private Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick
            intSelectedPage = 0
        End Sub

#Region " Fill Data "
        Private Function FillData(Optional ByVal strList As String = "") As DataTable
            Dim strSql, strValue As String

            ' ---------------------------------------------------------------------------
            strSql = " Select  InvoiceHdr.pROwID As pRowID, Convert(int, InvoiceHdr.POType) As POTypeID, InvoiceHdr.InvDt, VesselAWBDtl.AWBDate,  " & _
                " InvoiceHdr.GoodRecDt, InvoiceHdr.DcoumentRecDt, ISNULL(VesselHeader.ActETD,VesselHeader.ETD) As SailedOutDt, ISNULL(VesselHeader.ActETA,VesselHeader.ETA) As InStoreDt, " & _
                " InvoiceHdr.CustomerID, InvoiceHdr.VendorID,  " & _
                " ISNULL(Cust.DisplayName,'') as Customer, ISNULL(Ven.DisplayName,'') as Vendor,  " & _
                " InvoiceHdr.InvNo, ISNULL(lrST.UserName,'') as LR, " & _
                " IsNulL(InvoiceHdr.vInvoiceValue, 0) As vInvoiceValue,  " & _
                " IsNulL(InvoiceHdr.vGoodsValue, 0) As vGoodsValue, " & _
                " InvoiceHdr.CommissionDt, InvoiceHdr.FCRNo, InvoiceHdr.FCRDate, InvoiceHdr.PaymentDueDt, " & _
                " DateAdd(d, ISNulL(GenP.NumVal1, 0), InvoiceHdr.FCRDate) As CalcPaymentDueDt, " & _
                " ISNULL(DateDiff(d,  DateAdd(d, ISNulL(GenP.NumVal1, 0), InvoiceHdr.FCRDate), getdate()),0) as OverdueDays, " & _
                " InvoiceHdr.DocSentDt, InvoiceHdr.DocRcptDt, IsNulL(InvoiceHdr.vPaid,0) As vPaid, InvoiceHdr.PayDt, " & _
                " NetvPaid = (IsNulL(InvoiceHdr.vPaid,0) - IsNulL(InvoiceHdr.vPaidBC,0)), IsNulL(InvoiceHdr.vPaidBC,0) As vPaidBC, " & _
                " IsNull(GenP.MainDescr, '') As PaymentDescr, ISNulL(GenP.NumVal1, 0) As NoOfDays, " & _
                " InvoiceHdr.AWBNO, VesselHeader.ActETD, InvoiceHdr.recEnable, " & _
                " ClaimAdjusted = Isnull((Select Sum(AdjustNow) From ClaimAdjustDtl Where ClaimAdjustDtl.InvID = InvoiceHdr.pRowID), 0), " & _
                " InvoiceHdr.CurrencyID, IsNull(GenCurr.Abbrv, GenCurr.MainDescr) As Currency " & _
                " From InvoiceHdr " & _
                " Inner Join AssoHeader Cust On Cust.pRowID = InvoiceHdr.CustomerID  " & _
                " Inner Join AssoHeader Ven On Ven.pRowID = InvoiceHdr.VendorID " & _
                " Inner Join GenMst GenP On GenP.pGenRowID = InvoiceHdr.PaymentID  " & _
                " Inner Join GenMst GenCurr On GenCurr.pGenRowID = InvoiceHdr.CurrencyID " & _
                " Left Join SubTeamHeader lrST on lrST.pRowID = InvoiceHdr.LRID  " & _
                " Inner Join VesselAWBDtl On VesselAWBDtl.pRowID = InvoiceHdr.AWBNO " & _
                " Inner Join VesselHeader On VesselHeader.pRowID = VesselAWBDtl.VesselHdrID " & _
                " Where InvoiceHdr.AWBNO is Not Null and VesselHeader.ACTETD is Not Null "

            If strList <> "" Then strSql &= " And " & strList

            If CommonFxn.User.ContactType > 0 Then
                strSql &= " And " & IIf(CommonFxn.User.ContactType = 2, "InvoiceHdr.VendorID", "InvoiceHdr.CustomerID") _
                    & " = '" & CommonFxn.User.ContactID & "' "
                If CommonFxn.User.ContactType = 2 Then strSql &= " And Convert(int, InvoiceHdr.POType) <> 41 "
            End If

            ' -- Quick Search ----------------------------------------
            If Trim(txtSearch.Value) <> "" Then
                strSql = strSql & " And InvoiceHdr.InvNo Like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " or Cust.DisplayName Like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " or Ven.DisplayName Like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " or InvoiceHdr.InvNo Like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " or VesselAWBDtl.AWBNO Like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' "
            End If
            ' --------------------------------------------------------

            ' Period
            strValue = ""
            Select Case Val(arrParamString(24))
                Case 1        ' Date of Invoice
                    strValue = "InvoiceHdr.InvDt"
                Case 11          ' Date of AWB
                    strValue = "VesselAWBDtl.AWBDate"
                Case 12          ' Date of AWB
                    strValue = "VesselHeader.ActETD"
                Case 19         ' Commission Note Date
                    strValue = "InvoiceHdr.CommissionDt"
                Case 21         ' FCR Date
                    strValue = "InvoiceHdr.FCRDate"
                Case 22         ' Payment Due
                    strValue = "InvoiceHdr.PaymentDueDt"
                Case 23         ' Doc Sent Due
                    strValue = "InvoiceHdr.DocSentDt"
                Case 24         ' Confirm Rec Date
                    strValue = "InvoiceHdr.DocRcptDt"
                Case 25         ' Payment Receipt Date
                    strValue = "InvoiceHdr.PayDt"
                Case Else       ' ALL
                    ' DO Nothing
            End Select
            If Trim(strValue) <> "" Then
                strSql &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        " And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & ""
            End If
            ' Status
            Select Case Val(arrParamString(25))
                Case 0        ' Payment Not Received
                    strSql &= " And InvoiceHdr.PayDt is null "
                Case 1        ' FCR Not Define
                    strSql &= " And InvoiceHdr.FCRDate is null "
                Case 2        ' Docs Sent Date
                    strSql &= " And InvoiceHdr.DocSentDt is null "
                Case 3        ' Docs Not Recipt
                    strSql &= " And InvoiceHdr.DocRcptDt is null "
                Case 18       ' Commission Note Pending
                    strSql &= " And InvoiceHdr.CommissionDt is null "
                Case 19       ' Commission Note Raised
                    strSql &= " And InvoiceHdr.CommissionDt is not null "
                Case Else        'All
            End Select

            ' Comments
            Select Case Val(arrParamString(26))
                Case 1        ' Have comments unread
                    strSql &= " And (Select Count(*) from Comment c1 " & _
                        "               Where c1.ContextType = '68' And c1.ContextID = InvoiceHdr.pRowID " & _
                        "                       /* Comment Not Read by User */ " & _
                        "                   And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
                        "                                Where cl1.CommentHdrID = c1.pRowID " & _
                        "                                       And cl1.recUser = '" & CommonFxn.User.ID & "') " & _
                        "           ) > 0 "
                Case 2        ' Have comments
                    strSql &= " And (Select Count(pRowID) from Comment c1 " & _
                        " Where c1.ContextType = '68' And c1.ContextID = InvoiceHdr.pRowID) > 0 "
                Case Else        'All
                    ' - DO Nothing
            End Select
            '--------------------------------------------------------------------------------------

            ' PO Level
            If Trim(arrParamString(28)) <> "" Then
                strSql &= " And InvoiceHdr.pRowID in (Select InvDtl.InvHdrID From InvoicePoDtl InvDtl " & _
                           "Inner Join POItemHdr POItemHdr On POItemHdr.pRowID = InvDtl.POItemHdrID " & _
                           "Inner Join POHdr PoHdr on POhdr.pRowId=POItemHdr.POID " & _
                           " where  POHdr.POLevelID = '" & Trim(arrParamString(28)) & "' ) "
            End If
            '--------------------------------------------------------------------------------------

            'Search
            If Trim(arrParamString(81)) <> "" Then strSql &= " and (Case When Convert(int, InvoiceHdr.POType) < 50 Then ISNULL(InvoiceHdr.CustomerID,'') Else ISNULL(InvoiceHdr.CompanyID,'') End) " & _
            " " & IIf(InStr(Trim(LCase(arrParamString(81))), "null") > 0, " is null ", "in(" & Trim(arrParamString(81)) & ")")
            If Trim(arrParamString(82)) <> "" Then strSql &= " and (Case When Convert(int, InvoiceHdr.POType) < 20 Or Convert(int, InvoiceHdr.POType) > 50 Then ISNULL(InvoiceHdr.VendorID,'') Else ISNULL(InvoiceHdr.CompanyID,'') End) " & _
            " " & IIf(InStr(Trim(LCase(arrParamString(82))), "null") > 0, " is null ", "in(" & Trim(arrParamString(82)) & ")")
            If Trim(arrParamString(83)) <> "" Then strSql &= " and InvoiceHdr.LRID " & IIf(InStr(Trim(LCase(arrParamString(83))), "null") > 0, " is null ", "in(" & Trim(arrParamString(83)) & ")")
            If Trim(arrParamString(84)) <> "" Then strSql &= " and InvoiceHdr.CurrencyID " & IIf(InStr(Trim(LCase(arrParamString(84))), "null") > 0, " is null ", "in(" & Trim(arrParamString(84)) & ")")
            '--------------------------------------------------------------------------------------

            'LC Serach

            If Trim(strInviceID) <> "" Then strSql &= " And InvoiceHdr.pRowID = '" & Trim(strInviceID) & "'"

            ' Search On Combo
            strValue = Trim(arrParamString(43))
            If Trim(strValue) <> "" Then
                Select Case Val(arrParamString(27))
                    Case 0                          ' Customer
                        strSql &= " And Cust.DisplayName like '%" & Replace(Trim(strValue), "'", "''") & "%'"
                    Case 1                         ' Vendor 
                        strSql &= " And Ven.DisplayName like '%" & Replace(Trim(strValue), "'", "''") & "%'"
                    Case 2                         'Inv No
                        strSql &= " And InvoiceHdr.InvNo like '%" & Replace(Trim(strValue), "'", "''") & "%'"
                    Case 3                         'AWB No
                        strSql &= " And VesselAWBDtl.AWBNO like '%" & Replace(Trim(strValue), "'", "''") & "%'"
                    Case 4                        ' Purchase Order
                        strSql &= " And InvoiceHdr.pRowID in (Select InvDtl.InvHdrID From InvoicePoDtl InvDtl " & _
                             " Inner Join POItemHdr ItemHdr On ItemHdr.pRowID = InvDtl.POItemHdrID  " & _
                             " Inner Join POHdr POHdr On POHdr.pRowID = ItemHdr.POID " & _
                             " Where InvDtl.InvHdrID = InvoiceHdr.pRowID " & _
                             "       And (POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                             "           Or POHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                             "           Or POHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                             "           Or POHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                             "           ) " & _
                             "       ) "
                    Case 5                          ' Item
                        strSql &= " and InvoiceHdr.pRowID in (Select InvDtl.InvHdrID From InvoicePoDtl InvDtl " & _
                           "    Inner Join POItemHdr POItemHdr On POItemHdr.pRowID = InvDtl.POItemHdrID " & _
                           "    Left Join ItemMst ItemMst On ItemMst.pRowID = POItemHdr.ItemID  " & _
                           "    Where InvDtl.InvHdrID = InvoiceHdr.pRowID " & _
                           "       And (ItemMst.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "           Or ItemMst.ItemNo like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                            "           Or ItemMst.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "           Or POItemHdr.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "           Or POItemHdr.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "           Or POItemHdr.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "           Or POItemHdr.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "           ) " & _
                            "       ) "
                End Select
            End If

            strSql &= " Order By InvoiceHdr.pRowID Desc"
            ' --------------------------------------------------------

            Dataset = CommonFxn.GetData(strSql)
            FillData = Dataset.Tables(0)
            blnDebitNote = CommonFxn.GetOption("301043000")
            blnRaiseDebitNote = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "012")
            intMode = IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011"), 2, IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "016"), 0, -1))
            If blnRaiseDebitNote And intMode < 0 Then intMode = 0
            If intMode < 0 Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            btnSubmit.Visible = (intMode > 0 Or blnRaiseDebitNote) And Not IsNothing(Dataset.Tables(0)) And Dataset.Tables(0).Rows.Count > 0

            ' --- To Compute Total Number of Pages ----------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(Dataset.Tables(0).Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' --------------------------------------------------------


        End Function


#Region " Fill Data  - Full Details "
        Public Sub FillGridFull()

            If IsNothing(dtDtl) Then Exit Sub
            If dtDtl.Rows.Count < 1 Then Exit Sub

            Dim strPORowID, strValue, strValue1, strValue2, strSql, strSetRowID As String
            Dim i, j, k, intIncr, intEnable, intDisable, intAllCommentCount, intUnreadCommentCount As Integer
            Dim strSumInvValue, blnBalance, dblLCAmt As Double
            Dim blnPORepeat, blnSetRepeat, blnUpdate, blnCoordination, blnSales As Boolean
            '--------------------------------


            strValue1 = "" : strValue = "" : strPORowID = ""
            blnUpdate = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")
            blnCoordination = dtDtl.Select("POTypeID < 20").Length > 0
            blnSales = dtDtl.Select("POTypeID > 20").Length > 0

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            ' ---------------- Heading -----------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td align='center' valign='middle' class='silver GroupBorderTop GroupBorderLeft BorderRightWhite questext2 Bold' colspan='2'>&nbsp;</td>")
            Response.Write("<td align='center' valign='middle' class='silver GroupBorderTop BorderRightWhite questext2 Bold'>Customer</td>")
            Response.Write("<td align='center' valign='middle' class='silver GroupBorderTop BorderRightWhite questext2 Bold'>" & IIf(blnCoordination And blnSales, "Exporter", IIf(blnSales, "Company", "Vendor")) & "</td>")
            Response.Write("<td align='center' valign='middle' class='silver GroupBorderTop BorderRightWhite questext2 Bold'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~71~71")) & "</td>")
            Response.Write("<td align='center' valign='middle' class='silver GroupBorderTop BorderRightWhite questext2 Bold'>LR</td>")
            Response.Write("<td align='center' valign='middle' class='silver GroupBorderTop BorderRightWhite questext2 Bold'>Style</td>")
            Response.Write("<td align='center' valign='middle' class='silver GroupBorderTop BorderRightWhite questext2 Bold'>PO No</td>")
            Response.Write("<td align='center' valign='middle' class='silver GroupBorderTop BorderRightWhite questext2 Bold'>Shipped Qty</td>")
            Response.Write("<td align='center' valign='middle' class='silver GroupBorderTop BorderRightWhite questext2 Bold'>FOB $</td>")
            Response.Write("<td align='center' valign='middle' class='silver GroupBorderTop BorderRightWhite questext2 Bold'>Invoice Value</td>")
            Response.Write("<td align='center' valign='middle' class='silver GroupBorderTop BorderRightWhite questext2 Bold'>Sum of <br>Invoice Value</td>")
            'Response.Write("<td align='center' valign='middle' class='silver GroupBorderTop BorderRightWhite questext2 Bold'>Net Invoice<br>Value</td>")
            Response.Write("<td align='center' valign='middle' class='silver GroupBorderTop BorderRightWhite questext2 Bold'>LC Commission Amount</td>")

            Response.Write("<td align='center' valign='middle' class='silver GroupBorderTop BorderRightWhite questext2 Bold'>Payment Received Amount</td>")
            Response.Write("<td align='center' valign='middle' class='silver GroupBorderTop BorderRightWhite questext2 Bold'>Bank Charge</td>")
            Response.Write("<td align='center' valign='middle' class='silver GroupBorderTop BorderRightWhite questext2 Bold'>Net Payment Received Amount</td>")

            Response.Write("<td align='center' valign='middle' class='silver GroupBorderTop BorderRightWhite questext2 Bold'>")
            Response.Write("Payment Receipt Date")
            If intMode > 0 Then
                Response.Write("<br />" & FrontObject.GetC1DateTextHTML("txtTPaymentRecDate", "hdTPaymentRecDate", "", , , False, , True, "SetHdrDate(" & Chr(34) & "PaymentRecDate" & Chr(34) & ", 0)", , , "90px", "InputBorder NinePX silver"))
            End If
            Response.Write("</td>")

            Response.Write("<td align='center' valign='middle' class='silver GroupBorderTop GroupBorderRight BorderRightWhite questext2 Bold'>Balance Receive</td>")

            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------
            intIncr = 0
            k = 0
            i = 0
            Dim intStartRow As Integer
            intStartRow = (intSelectedPage * intPageSize)
            For j = intStartRow To dtDtl.Rows.Count - 1
                If j >= ((intSelectedPage + 1) * intPageSize) Then Exit For
                strSql = "Select InvoicePoDtl.pRowID, " & _
                    " ISNULL(Hdr.CustomerItemRef,'') As CustomerItemRef, ISNULL(Hdr.VendorItemRef,'') As VendorItemRef, " & _
                    " ISNULL(POHdr.IIPONO,'') As IIPONO, " & _
                    " ISNULL(PoHDr.BuyerPONO,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) As PONO, " & _
                    " ISNULL(Hdr.ItemID,'') As ItemID, ISNULL(SetItem.ItemNo,'') As ItemNo, ISNULL(Hdr.ItemSet,'') As ItemSet, " & _
                    " ISNULL(POHdr.pRowID,'') As PORowID, ISNULL(Hdr.pRowID,'') As POItemRowID, " & _
                    " ISNULL(InvoicePoDtl.ShippedQty, 0) As ShippedQty,   " & _
                    " ISNULL(InvoicePoDtl.NetPrice, 0) As NetPrice, " & _
                    " ISNULL(InvoicePoDtl.NetValue, 0) As NetValue, " & _
                    " LCAmount = (ISNULL(Hdr.Price,0) - ISNULL(Hdr.LDP,0)) * ISNULL(InvoicePoDtl.ShippedQty,0) " & _
                    " From InvoicePoDtl  " & _
                    " Left Join POItemHdr Hdr on Hdr.pRowID = InvoicePoDtl.PoItemHDrID " & _
                    " Left Join PoHdr on POHdr.pRowID = Hdr.PoID  " & _
                    " Left Join ItemMst SetItem On SetItem.pRowID = Hdr.ItemID " & _
                    " Where InvoicePoDtl.InvHDrID = '" & dtDtl.Rows(j).Item("pRowID") & "' " & _
                    " Order By InvoicePoDtl.pRowID "

                '----------------------------- Columns Value -----------------------------------------------
                strPORowID = ""
                strSetRowID = ""
                strSumInvValue = 0

                Dataset = CommonFxn.GetData(strSql)
                dtItem = Dataset.Tables(0)


                For k = 0 To dtItem.Rows.Count - 1
                    blnPORepeat = dtDtl.Rows(j).Item("pRowID") = Trim(strPORowID)
                    blnSetRepeat = dtItem.Rows(k).Item("pRowID") = Trim(strSetRowID)
                    dblLCAmt = 0

                    ' Comments
                    Response.Write("<td align='center' valign='middle' class='GroupBorderLeft BorderRight" & IIf(blnPORepeat, "", " GroupBorderTop") & " questext2'>&nbsp;")
                    If Not blnPORepeat Then strValue = "javascript:CallForm(" & Chr(34) & "COM" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," & Chr(34) & FrontObject.removeZeros(Trim(dtDtl.Rows(j).Item("pRowID")), 3) & Chr(34) & ")"
                    intAllCommentCount = 0 : intUnreadCommentCount = 0
                    If Not blnPORepeat Then strValue1 = POFxn.GetCommentIcon("68", Trim(dtDtl.Rows(j).Item("pRowID")), intAllCommentCount, intUnreadCommentCount, CommonFxn.User.ID)
                    strValue2 = IIf(intAllCommentCount < 1, "", IIf(intUnreadCommentCount < 1, "", Format(intUnreadCommentCount, "#") & " of ") & Format(intAllCommentCount, "#") & " ") & "Comments"
                    If Not blnPORepeat Then Response.Write("&nbsp;<img style='cursor: pointer' alt='" & strValue2 & "' title='" & strValue2 & "' src='" & strValue1 & "' onclick='" & strValue & "' />")
                    Response.Write("&nbsp;</td>")
                    '--------------------------------------------------------------------------------------------

                    ' Enclosures
                    Response.Write("<td align='center' valign='middle' class='BorderRight " & IIf(blnPORepeat, "", " GroupBorderTop") & " questext2'>&nbsp;")
                    If Not blnPORepeat Then
                        strValue = "javascript:CallForm(" & Chr(34) & "ENCL" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," & Chr(34) & FrontObject.removeZeros(Trim(dtDtl.Rows(j).Item("pRowID")), 3) & Chr(34) & ")"
                        strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/icon_SaveAll.GIF"
                        Response.Write("<img style='cursor: pointer' alt='Enclosures' title='Enclosures' src='" & strValue1 & "' onclick='" & strValue & "'>")
                    End If
                    Response.Write("&nbsp;</td>")

                    ' Customer
                    Response.Write("<td valign='middle' class='BorderRight " & IIf(blnPORepeat, "", " GroupBorderTop") & " questext2'>")
                    If Not blnPORepeat Then Response.Write("" & Trim(dtDtl.Rows(j).Item("Customer")) & "")
                    Response.Write("&nbsp;</td>")

                    ' Vendor
                    Response.Write("<td valign='middle' class='BorderRight " & IIf(blnPORepeat, "", " GroupBorderTop") & " questext2'>")
                    If Not blnPORepeat Then Response.Write("" & Trim(dtDtl.Rows(j).Item("Vendor")) & "")
                    Response.Write("&nbsp;</td>")

                    'Invoice No.
                    Response.Write("<td valign='top' class='BorderRight " & IIf(blnPORepeat, "", " GroupBorderTop") & " questext2'>")
                    If Not blnPORepeat Then Response.Write("<a class='questions' href='javascript:CallForm(" & Chr(34) & "INVENT" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ")' >" & Trim(dtDtl.Rows(j).Item("InvNo")) & "</a>")
                    strValue = CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("AWBDate")) _
                        & "|~!" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("GoodRecDt")) _
                        & "|~!" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("SailedOutDt")) _
                        & "|~!" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("DcoumentRecDt")) _
                        & "|~!" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("InStoreDt")) _
                        & "|~!" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("InvDt"))
                    If Not blnPORepeat Then Response.Write("<input type='hidden' name='hdInvDates' id='hdInvDates' value='" & strValue & "' />")
                    Response.Write("&nbsp;</td>")

                    'LR
                    Response.Write("<td valign='middle' class='questext2 BorderRight " & IIf(blnPORepeat, "", " GroupBorderTop") & " questext2'>")
                    If Not blnPORepeat Then Response.Write("" & Trim(dtDtl.Rows(j).Item("LR")) & "")
                    Response.Write("&nbsp;</td>")

                    'Set No
                    strValue = IIf(Trim(dtItem.Rows(k).Item("CustomerItemRef")) <> "", Trim(dtItem.Rows(k).Item("CustomerItemRef")), IIf(Trim(dtItem.Rows(k).Item("ItemID")) = "", Trim(dtItem.Rows(k).Item("ItemSet")), FrontObject.removeZeros(Trim(dtItem.Rows(k).Item("ItemNo")), 2)))
                    Response.Write("<td align=Left valign=top class='questext2 BorderRight " & IIf(blnSetRepeat, "", IIf(blnPORepeat, " BorderTop", " GroupBorderTop")) & "'>")
                    If Not blnSetRepeat Then Response.Write("<a class='questions' href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & Trim(dtItem.Rows(k).Item("PORowID")) & Chr(34) & ", " & Chr(34) & Trim(dtItem.Rows(k).Item("POItemRowID")) & Chr(34) & ")' >" & strValue & "</a>")
                    Response.Write("&nbsp;</td>")

                    ' PO NO
                    strValue = IIf(Trim(dtItem.Rows(k).Item("PONO")) <> "", Trim(dtItem.Rows(k).Item("PONO")), Trim(dtItem.Rows(k).Item("IIPONO")))
                    Response.Write("<td align=right valign=top class='questext2 BorderRight " & IIf(blnSetRepeat, "", IIf(blnPORepeat, " BorderTop", " GroupBorderTop")) & "'>&nbsp;")
                    If Not blnSetRepeat Then Response.Write("<a class='questions' href='javascript:CallForm(" & Chr(34) & "BPO" & Chr(34) & "," & Chr(34) & Trim(dtItem.Rows(k).Item("PORowID")) & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ")' >" & strValue & "</a>")
                    Response.Write("&nbsp;</td>")

                    ' Shipped Qty
                    Response.Write("<td align=right valign=top class='BorderRight " & IIf(blnSetRepeat, "", IIf(blnPORepeat, " BorderTop", " GroupBorderTop")) & " questext2'>&nbsp;")
                    If Not blnSetRepeat Then Response.Write("" & Format(dtItem.Rows(k).Item("ShippedQty"), "##0.##") & "")
                    Response.Write("&nbsp;</td>")

                    ' Invoice NetPrice
                    Response.Write("<td align=right valign=top class='BorderRight " & IIf(blnSetRepeat, "", IIf(blnPORepeat, " BorderTop", " GroupBorderTop")) & " questext2'>&nbsp;")
                    If Not blnSetRepeat Then Response.Write("" & Format(dtItem.Rows(k).Item("NetPrice"), "##0.##") & "")
                    Response.Write("&nbsp;</td>")

                    ' Invoice Value
                    Response.Write("<td align=right valign=top class='BorderRight " & IIf(blnSetRepeat, "", IIf(blnPORepeat, " BorderTop", " GroupBorderTop")) & " questext2'>&nbsp;")
                    If Not blnSetRepeat Then Response.Write("" & Format(dtItem.Rows(k).Item("NetValue"), "##0.##") & "")
                    Response.Write("&nbsp;</td>")

                    ' Sum Invoice Value
                    If Not blnPORepeat Then strSumInvValue = Format(dtItem.Compute("Sum(NetValue)", ""), "##0.##")
                    Response.Write("<td valign='top' align='right' class='BorderRight " & IIf(blnPORepeat, "", " GroupBorderTop") & " questext2'>")
                    If Not blnPORepeat Then Response.Write("" & Format(strSumInvValue, "##0.00") & "")
                    Response.Write("&nbsp;</td>")

                    ' Net Invoice Value
                    'Response.Write("<td valign='top' align='right' class='BorderRight " & IIf(blnPORepeat, "", " GroupBorderTop") & " questext2'>")
                    'If Not blnPORepeat Then Response.Write("<input id='txtInvoceValue' name='txtInvoceValue' type='text' maxLength='11' style='width:100%; text-align:right' value= '" & Format(dtDtl.Rows(j).Item("vInvoiceValue"), "0.00") & "' readonly class='InputNoBorder questext2' TabIndex='11' >")
                    'Response.Write("&nbsp;</td>")

                    ' LC Amount
                    dblLCAmt = FrontObject.ComputeDataTable(dtItem, "Sum(LCAmount)", "1=1")
                    Response.Write("<td valign='top' align='right' class='BorderRight " & IIf(blnPORepeat, "", " GroupBorderTop") & " questext2'>")
                    If Not blnPORepeat Then Response.Write("<input id='txtLCValue' name='txtLCValue' type='text' maxLength='11' style='width:100%; text-align:right' value= '" & Format(dblLCAmt, "0.00") & "' readonly class='InputNoBorder questext2' TabIndex='11' >")
                    Response.Write("&nbsp;</td>")

                    ' Payment Amount
                    Response.Write("<td valign='top' align='right' class='BorderRight " & IIf(blnPORepeat, "", " GroupBorderTop") & " XXSmall'>")
                    If Not blnPORepeat Then Response.Write("<input id='txtRecAmount' name='txtRecAmount' type='text' maxLength='8' value='" & Format(dtDtl.Rows(j).Item("vPaid"), "0.00") & "' " & IIf(intMode > 0, "", " readonly ") & "  class='" & IIf(intMode > 0, "InputBorder", "InputNoBorder") & " questext2' style='width:80px; text-align:right' TabIndex='11' onchange='CalcBalance(" & dblLCAmt & ", " & j & ",0) '>")
                    Response.Write("&nbsp;</td>")

                    ' Bank Charge On Payment Receipt
                    Response.Write("<td valign='top' align='right' class='BorderRight " & IIf(blnPORepeat, "", " GroupBorderTop") & " XXSmall'>")
                    If Not blnPORepeat Then Response.Write("<input id='txtBankCharge' name='txtBankCharge' type='text' maxLength='8' value='" & Format(dtDtl.Rows(j).Item("vPaidBC"), "0.00") & "' " & IIf(intMode > 0, "", " readonly ") & "  class='" & IIf(intMode > 0, "InputBorder", "InputNoBorder") & " questext2' style='width:80px; text-align:right' TabIndex='11' onchange='CalcNetPaymentRecAmt(" & j & ") '>")
                    Response.Write("&nbsp;</td>")

                    ' Net Payment Amount
                    Response.Write("<td valign='top' align='right' class='BorderRight " & IIf(blnPORepeat, "", " GroupBorderTop") & " XXSmall'>")
                    If Not blnPORepeat Then Response.Write("<input id='txtNetRecAmt' name='txtNetRecAmt' type='text' maxLength='8' style='width:100%; text-align:right' value= '" & Format(dtDtl.Rows(j).Item("NetvPaid"), "0.00") & "' readonly class='InputNoBorder questext2' TabIndex='11' >")
                    Response.Write("&nbsp;</td>")

                    'Payment Receipt
                    Response.Write("<td valign='top' class='BorderRight " & IIf(blnPORepeat, "", " GroupBorderTop") & " questext2' nowrap>")
                    If Not blnPORepeat Then
                        Response.Write(FrontObject.GetC1DateTextHTML("txtPaymentRecDate" & i, "hdPaymentRecDate", CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("PayDt")), , intMode > 0, False, i, True, "", , , "90px", "InputBorder"))
                    Else : Response.Write("&nbsp;")
                    End If
                    Response.Write("</td>")

                    ' Balance Receipt
                    blnBalance = dblLCAmt - dtDtl.Rows(j).Item("vPaid")
                    Response.Write("<td valign='top' align='right' class='GroupBorderRight" & IIf(blnPORepeat, "", " GroupBorderTop") & " questext2'>")
                    If Not blnPORepeat Then
                        Response.Write("<input id='txtBalance' name='txtBalance' type='text' value='" & Format(blnBalance, "0.00") & "'  readonly class='InputNoBorder questext2' style='width:100%; text-align:right' TabIndex='11'>")
                        Response.Write("<input type='hidden' id = 'hdInvID'  name='hdInvID' value = " & Trim(dtDtl.Rows(j).Item("pROwID")) & " />")
                    End If
                    Response.Write("&nbsp;</td>")

                    Response.Write("</tr>")

                    intIncr += 1
                    If dtDtl.Rows(j).Item("recEnable") = 1 Then intEnable += 1
                    If dtDtl.Rows(j).Item("recEnable") <> 1 Then intDisable += 1
                    ' If intIncr = intPageSize Then Exit For

                    strSetRowID = Trim(dtItem.Rows(k).Item("pRowID"))
                    strPORowID = Trim(dtDtl.Rows(j).Item("pRowID"))
                Next
                i = i + 1
            Next

            Response.Write("<tr><td class='FourPX GroupBorderTop' colspan='23'>&nbsp;</td></tr>")
            Response.Write("</table>")
            btnSubmit.Visible = blnUpdate
        End Sub
#End Region

#End Region

#Region " Save Payment Details "
        Protected Sub btnSubmit_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSubmit.ServerClick
            Dim intloop As Int16
            Dim strQry As String

            Dim strTemp, arrtemp(), arrItemProwId() As String
            Dim arrPayRecAmt(), arrBankCharges(), arrPayRecDate() As String


            strTemp = Request("hdInvID")
            arrtemp = Split(strTemp, "~")

            arrPayRecAmt = Request.Form.GetValues("txtRecAmount")
            arrBankCharges = Request.Form.GetValues("txtBankCharge")
            arrPayRecDate = Request.Form.GetValues("hdPaymentRecDate")
            arrItemProwId = Request.Form.GetValues("hdInvID")


            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If

            For intloop = 0 To arrItemProwId.Length - 1
                If arrItemProwId(intloop) <> "" Then   ' Update
                    strQry = "Update InvoiceHdr set "
                    If intMode > 0 Then
                        strQry &= " vPaid = " & Val(arrPayRecAmt(intloop)) & ", " & _
                            " vPaidBC = " & Val(arrBankCharges(intloop)) & ", " & _
                            " PayDt = " & CommonFxn.DateCheck.GetStr2DateToSave(arrPayRecDate(intloop)) & ", "
                    End If
                    strQry &= " recDt = getdate(), " & _
                        " recUser = '" & CommonFxn.User.ID & "' " & _
                        " Where pRowID = '" & arrItemProwId(intloop) & "' "
                    If CommonFxn.ExecuteQuery(strQry, arrItemProwId(intloop), "Updation", "InvoiceHdr") < 0 Then
                        ErrorCode2Msg("Could not Update the Detail record(s)!")
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        Exit Sub
                    End If
                End If
            Next
            CommonFxn.ExecuteQuery("Commit Tran")
            dtDtl = FillData()
        End Sub
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ---- Include Script Files ---------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' -----------------------------------------------------------------------------

            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            ' ---- C1 Calendar ------------------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            ' -----------------------------------------------------------------------------

            ' -------------------- Set Hdr Date -------------------------------------------
            sbScript.Append(" function SetHdrDate(sField, jType) {" & vbNewLine)
            sbScript.Append("   var oHdrDt, oRowHidden, i;" & vbNewLine)

            sbScript.Append("   oHdrDt = GetValueObj('txtT'+sField);" & vbNewLine)
            sbScript.Append("   if(oHdrDt == null) return;" & vbNewLine)

            sbScript.Append("   if(jType < 2) ValidatingDateField(oHdrDt, 0, 'hdT'+sField, 0, 0); " & vbNewLine)
            sbScript.Append("   if(IsBlank(oHdrDt.value)) return;" & vbNewLine)

            sbScript.Append("   oRowHidden = GetValueObj('hd'+sField);" & vbNewLine)
            sbScript.Append("   if(oRowHidden == null) return;" & vbNewLine)

            sbScript.Append("   if(oRowHidden.length == null) " & vbNewLine)
            sbScript.Append("           SetRowDate(sField, 0, oHdrDt.value, jType);" & vbNewLine)
            sbScript.Append("        else {" & vbNewLine)
            sbScript.Append("                for( i=0; i < oRowHidden.length; i++)" & vbNewLine)
            sbScript.Append("                    SetRowDate(sField, i, oHdrDt.value, jType);" & vbNewLine)
            sbScript.Append("            }" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)
            ' -----------------------------------------------------------------------------

            ' -------------------- Set Row Date -------------------------------------------
            sbScript.Append(" function SetRowDate(sField, jIdx, sHdrDateValue, jType) {" & vbNewLine)
            sbScript.Append("   if(IsBlank(sHdrDateValue)) return;" & vbNewLine)

            sbScript.Append("   var oRowDt, oRowHD; // oRowDt, oRowHD" & vbNewLine)
            sbScript.Append("   oRowDt = GetValueObj('txt'+sField+jIdx);" & vbNewLine)
            sbScript.Append("   oRowHD = GetValueObj('hd'+sField);" & vbNewLine)
            sbScript.Append("   if(oRowDt == null || oRowHD == null || oRowDt.readOnly || !IsBlank(oRowDt.value)) return;" & vbNewLine)

            sbScript.Append("   if(oRowHD.length != null && oRowHD[jIdx] != null) oRowHD = oRowHD[jIdx];" & vbNewLine)

            sbScript.Append("   oRowDt.value = sHdrDateValue;" & vbNewLine)
            sbScript.Append("   oRowHD.value = sHdrDateValue;" & vbNewLine)

            sbScript.Append("} " & vbNewLine)
            ' -----------------------------------------------------------------------------

            ' -------------------- Calculate Balance Amount --------------------------------
            sbScript.Append(" function CalcBalance(FldValue, jIdx, jAdjusted) {" & vbNewLine)
            sbScript.Append("  var oRcpt, oBal, dBal = 0.00;" & vbNewLine)

            sbScript.Append("  oRcpt = GetValueObj('txtRecAmount');" & vbNewLine)
            sbScript.Append("  oBal = GetValueObj('txtBalance');" & vbNewLine)
            sbScript.Append("   if(oRcpt == null || oBal == null) return;" & vbNewLine)

            sbScript.Append("   if(oRcpt.length != null && oRcpt[jIdx] != null) oRcpt = oRcpt[jIdx];" & vbNewLine)
            sbScript.Append("   if(oBal.length != null && oBal[jIdx] != null) oBal = oBal[jIdx];" & vbNewLine)

            sbScript.Append("   oRcpt.value = getNumeric(oRcpt.value);" & vbNewLine)

            sbScript.Append("   if(getNumeric(FldValue) <= 0) {" & vbNewLine)
            sbScript.Append("       oRcpt.value = 0;" & vbNewLine)
            sbScript.Append("       oBal.value = 0;" & vbNewLine)
            sbScript.Append("       return;" & vbNewLine)
            sbScript.Append("   } " & vbNewLine)

            sbScript.Append("   dBal = getNumeric(FldValue) - getNumeric(oRcpt.value) - getNumeric(jAdjusted);" & vbNewLine)
            '' sbScript.Append("   if(dBal < 0) oRcpt.value = getNumeric(FldValue) - getNumeric(jAdjusted);" & vbNewLine)
            sbScript.Append("   oBal.value = ((dBal > 0) ? dBal : '');" & vbNewLine)

            sbScript.Append("   CalcNetPaymentRecAmt(jIdx);" & vbNewLine)

            sbScript.Append("}" & vbNewLine)
            ' -----------------------------------------------------------------------------

            ' -------------------- Calculate Net Payment Received Amount --- (function added by Mohit on 4-Dec-2014 to support Bank Charge calc on Payment Rec. Amt.) --
            sbScript.Append(" function CalcNetPaymentRecAmt(jIdx) {" & vbNewLine)
            sbScript.Append("  var oRcpt, oNetRcpt, oBnkCh, dBal = 0.00;" & vbNewLine)

            sbScript.Append("  oRcpt = GetValueObj('txtRecAmount');" & vbNewLine)
            sbScript.Append("  oBnkCh = GetValueObj('txtBankCharge');" & vbNewLine)
            sbScript.Append("  oNetRcpt = GetValueObj('txtNetRecAmt');" & vbNewLine)

            sbScript.Append("   if(oRcpt == null || oBnkCh == null || oNetRcpt == null) return;" & vbNewLine)

            sbScript.Append("   if(oRcpt.length != null && oRcpt[jIdx] != null) oRcpt = oRcpt[jIdx];" & vbNewLine)
            sbScript.Append("   if(oNetRcpt.length != null && oNetRcpt[jIdx] != null) oNetRcpt = oNetRcpt[jIdx];" & vbNewLine)
            sbScript.Append("   if(oBnkCh.length != null && oBnkCh[jIdx] != null) oBnkCh = oBnkCh[jIdx];" & vbNewLine)

            sbScript.Append("   oBnkCh.value = getNumeric(oBnkCh.value);" & vbNewLine)

            sbScript.Append("   oNetRcpt.value = getNumeric(oRcpt.value) - getNumeric(oBnkCh.value);" & vbNewLine)

            sbScript.Append("}" & vbNewLine)
            ' -----------------------------------------------------------------------------

            ' -------------------- Calling Form -------------------------------------------
            sbScript.Append("   function CallForm(jGenID,jRowID, jType){" & vbNewLine)
            sbScript.Append("   		switch (jGenID) {" & vbNewLine)
            sbScript.Append("   		   case 'CUS' :     // Customer" & vbNewLine)
            sbScript.Append("               	window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=01&AssoType=04&AssoID='+jRowID+'&Mode=1&Param=1|','_blank','toolbar=no, status=yes, scrollbars');" & vbNewLine)
            sbScript.Append("               	break;" & vbNewLine)
            sbScript.Append("   		   case 'VEN' :     // Vendor" & vbNewLine)
            sbScript.Append("               	window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=02&AssoType=04&AssoID='+jRowID+'&Mode=1&Param=1|','_blank','toolbar=no, status=yes, scrollbars');" & vbNewLine)
            sbScript.Append("               	break;" & vbNewLine)
            sbScript.Append("              case 'BPO':     // PO Entry" & vbNewLine)
            sbScript.Append("                   window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/PO/poentry.aspx?OptionId=301015000&Mode=&pRowID='+jRowID+'&Param=','_blank','toolbar=no, status=yes, scrollbars');" & vbNewLine)
            sbScript.Append("               	break;	           	" & vbNewLine)
            sbScript.Append("              case 'POI':     // PO Item Entry" & vbNewLine)
            sbScript.Append("              		window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/PO/POItemEntry.aspx?OptionID=301015000&mode=&POID='+jRowID+'&DtlID='+jType+'&ItemID=');" & vbNewLine)
            sbScript.Append("               	break;	           	" & vbNewLine)
            sbScript.Append("              case 'INVENT' :     // Invoice Entry" & vbNewLine)
            sbScript.Append("               	window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Shipping/InvoiceEntry.aspx?OptionId=301031000&pRowID='+jRowID+'&Mode=1&Param=1|','list','toolbar=no, status=yes, scrollbars');" & vbNewLine)
            sbScript.Append("               	break;				" & vbNewLine)
            sbScript.Append("              case 'COM':" & vbNewLine)
            sbScript.Append("                   window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Comment/CommentNav.aspx?OptionID=" & strOptionID & "&ContextID='+jRowID+'&ContextType=68&ContextString='+jType+'&Mode=1&ParentID=0','_blank','toolbar=no, status=yes, scrollbars, width=700, height=450');" & vbNewLine)
            sbScript.Append("               	break;" & vbNewLine)
            sbScript.Append("              case 'ENCL':" & vbNewLine)
            sbScript.Append("                   window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Enclosures/EnclNav.aspx?OptionID=" & strOptionID & "&ContextID='+jRowID+'&ContextType=68&ContextString='+jType+'&Mode=1&ParentID=0','_blank','toolbar=no, status=yes, scrollbars, width=700, height=450');" & vbNewLine)
            sbScript.Append("               	break;" & vbNewLine)
            sbScript.Append("              case 'CLMNAV': " & vbNewLine)
            sbScript.Append("                   window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Claims/ClaimNav.aspx?OptionID=301042000&SelectPayDtlID='+jRowID+'&Mode=2&Param=');" & vbNewLine)
            sbScript.Append("                   break;" & vbNewLine)
            sbScript.Append("              case 'CLM' :  " & vbNewLine)
            sbScript.Append("                   window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Claims/ClaimEntry.aspx?OptionID=301042000&pRowID='+jRowID+'&AddInvID='+jType+'&Mode=2&Param=');" & vbNewLine)
            sbScript.Append("                   break;" & vbNewLine)
            sbScript.Append("             case 'LIST':" & vbNewLine)
            sbScript.Append("   			    window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/SelectionCriteria.aspx?ParamInfo='+jRowID+'&OptionID='+jType+'&setDefValue=" & strParamString & " &SetText=" & Replace(Replace(strParamText, "#", "%23"), "&", "%26") & " &SearchID=hdParam&SearchText=hdParamText&SearchGo=') ;" & vbNewLine)
            sbScript.Append("   			    break;" & vbNewLine)
            sbScript.Append("   		  default :" & vbNewLine)
            sbScript.Append("   				window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx?GenID='+jGenID+'&MainID='+jRowID+'&pRowID=&GenTypeID=05&OptionID=301085000','listCountry','toolbars=no, scrollbars, status=no, width=560, height=400');" & vbNewLine)
            sbScript.Append("   		}" & vbNewLine)
            sbScript.Append("   		return;" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)
            ' -----------------------------------------------------------------------------

            ' -------------------- pLoad -------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            sbScript.Append("   InitJS('LCPAYMENTNAV', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region

    End Class
End Namespace