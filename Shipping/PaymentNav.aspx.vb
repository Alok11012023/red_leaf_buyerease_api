Namespace BuyerEaseBH

    Partial Class PaymentNav
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public Dataset As New DataSet
        Public dtDtl, dtItem As DataTable

        Public strOptionID, strStyleID, strParamString, strParamText, arrParamString(), strValue, strAnchorString As String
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

            '--------------------------

            If Not Page.IsPostBack Then
                btnSearchGo_ServerClick(sender, e)
            End If
            dtDtl = FillData()

            btnSubmit.Attributes.Add("onclick", "return callSubmit()")
            ErrorCode2Msg()
            Me.Title = "Payment(s)"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Protected Sub btnView_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnView.ServerClick
            ' --- Set User Preferences -------------------------------------------------
            FrontObject.SetCollection(CommonFxn.User.UserPreferences, IIf(CommonFxn.User.UserPreferences.Item("PaymentView") = 1, 0, 1), "PaymentView")
            CommonFxn.ExecuteQuery("Update UserMaster set PaymentView = " & CommonFxn.User.UserPreferences.Item("PaymentView") & " Where pUserID = '" & CommonFxn.User.ID & "' ")
            ' --------------------------------------------------------------------------

            ' --- Reload Data ----------------------------------------------------------
            dtDtl = FillData()
            ' --------------------------------------------------------------------------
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
                'If Trim(CommonFxn.User.AssoContactID) <> "" Then
                '    strSql &= " And InvoiceHdr.pRowID in (Select InvDtl.InvHdrID From InvoicePODtl InvDtl " & _
                '        "               Inner Join POItemHdr On POItemHdr.pRowID = InvDtl.POItemHdrID  " & _
                '        "               Inner Join POHdr On POHdr.pRowID = POItemHdr.POID " & _
                '        "               Where InvDtl.InvHdrID = InvoiceHdr.pRowID " & _
                '        "                   And " & IIf(CommonFxn.User.ContactType = 2, "POHdr.MerchID", "POHdr.BuyerID") & _
                '        "                               = '" & Trim(CommonFxn.User.AssoContactID) & "' ) "
                'End If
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
        Public Sub FillGrid()
            If CommonFxn.User.UserPreferences.Item("PaymentView") = 1 Then
                FillGridCompress()
            Else
                FillGridFull()
            End If
        End Sub
#Region " Fill Data  - Commission Details "
        Private Sub FillGridCompress()

            If IsNothing(dtDtl) Then Exit Sub
            If dtDtl.Rows.Count < 1 Then Exit Sub

            Dim strValue, strValue1, strValue2, strpoNo, strSql As String
            Dim i, j, k, intIncr, intEnable, intDisable, intAllCommentCount, intUnreadCommentCount As Integer
            Dim strSumInvValue As Double
            Dim blnUpdate, blnCoordination, blnSales As Boolean
            '--------------------------------

            strValue1 = "" : strValue = "" : strpoNo = ""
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
            Response.Write("<td align='center' valign='middle' class='silver GroupBorderTop BorderRightWhite questext2 Bold'>PO No</td>")
            Response.Write("<td align='center' valign='middle' class='silver GroupBorderTop BorderRightWhite questext2 Bold'>Sum of <br>Invoice Value</td>")
            Response.Write("<td align='center' valign='middle' class='silver GroupBorderTop BorderRightWhite questext2 Bold'>Net Invoice<br>Value</td>")
            If blnDebitNote Then
                Response.Write("<td align='center' valign='middle' class='silver GroupBorderTop BorderRightWhite questext2 Bold'>")
                Response.Write("Commission Note Date")
                If blnRaiseDebitNote Then
                    Response.Write("<br />" & FrontObject.GetC1DateTextHTML("txtTCommissionDt", "hdTCommissionDt", "", , intMode > 0, False, , True, "SetHdrDate(" & Chr(34) & "CommissionDt" & Chr(34) & ", 1)", , , "80px", "InputBorder NinePX silver"))
                End If
            End If
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------
            intIncr = 0
            k = 0
            i = 0
            Dim intStartRow As Integer
            intStartRow = (intSelectedPage * intPageSize)
            For j = intStartRow To dtDtl.Rows.Count - 1
                If j >= ((intSelectedPage + 1) * intPageSize) Then Exit For

                ' ---- BUild PO String
                strSql = "Select InvoicePoDtl.pRowID, " & _
                    " ISNULL(Hdr.CustomerItemRef,'') As CustomerItemRef, ISNULL(Hdr.VendorItemRef,'') As VendorItemRef, " & _
                    " ISNULL(POHdr.IIPONO,'') As IIPONO, " & _
                    " ISNULL(PoHDr.BuyerPONO,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) As PONO, " & _
                    " ISNULL(Hdr.ItemID,'') As ItemID, ISNULL(SetItem.ItemNo,'') As ItemNo, ISNULL(Hdr.ItemSet,'') As ItemSet, " & _
                    " ISNULL(POHdr.pRowID,'') As PORowID, ISNULL(Hdr.pRowID,'') As POItemRowID, " & _
                    " ISNULL(InvoicePoDtl.ShippedQty, 0) As ShippedQty,   " & _
                    " ISNULL(InvoicePoDtl.NetPrice, 0) As NetPrice,  " & _
                    " ISNULL(InvoicePoDtl.NetValue, 0) As NetValue, " & _
                    " ISNULL(PoHdr.pRowID, 0) As POpRowID " & _
                    " From InvoicePoDtl  " & _
                    " Left Join POItemHdr Hdr on Hdr.pRowID = InvoicePoDtl.PoItemHDrID " & _
                    " Left Join PoHdr on POHdr.pRowID = Hdr.PoID  " & _
                    " Left Join ItemMst SetItem On SetItem.pRowID = Hdr.ItemID " & _
                    " Where InvoicePoDtl.InvHDrID = '" & dtDtl.Rows(j).Item("pRowID") & "' " & _
                    " Order By InvoicePoDtl.pRowID "
                Dataset = CommonFxn.GetData(strSql)
                dtItem = Dataset.Tables(0)
                strpoNo = ""
                For k = 0 To dtItem.Rows.Count - 1
                    If InStr(strpoNo, IIf(Trim(dtItem.Rows(k).Item("PONO")) <> "", Trim(dtItem.Rows(k).Item("PONO")), Trim(dtItem.Rows(k).Item("IIPONO")))) = 0 Then
                        strpoNo &= IIf(strpoNo = "", "", ", ") & IIf(Trim(dtItem.Rows(k).Item("PONO")) <> "", Trim(dtItem.Rows(k).Item("PONO")), Trim(dtItem.Rows(k).Item("IIPONO")))
                    End If
                Next

                '----------------------------- Columns Value -----------------------------------------------
                strSumInvValue = 0

                '' strSumInvValue = dtItem.Compute("Sum(NetValue)", "")
                ' Comments
                Response.Write("<td align='center' valign='middle' class='GroupBorderLeft BorderRight BorderTop questext2'>&nbsp;")
                strValue = "javascript:CallForm(" & Chr(34) & "COM" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," & Chr(34) & FrontObject.removeZeros(Trim(dtDtl.Rows(j).Item("pRowID")), 3) & Chr(34) & ")"
                intAllCommentCount = 0 : intUnreadCommentCount = 0
                strValue1 = POFxn.GetCommentIcon("68", Trim(dtDtl.Rows(j).Item("pRowID")), intAllCommentCount, intUnreadCommentCount, CommonFxn.User.ID)
                strValue2 = IIf(intAllCommentCount < 1, "", IIf(intUnreadCommentCount < 1, "", Format(intUnreadCommentCount, "#") & " of ") & Format(intAllCommentCount, "#") & " ") & "Comments"
                Response.Write("&nbsp;<img style='CURSOR: pointer' alt='" & strValue2 & "' title='" & strValue2 & "' src='" & strValue1 & "' onclick='" & strValue & "' />")
                Response.Write("&nbsp;</td>")
                '--------------------------------------------------------------------------------------------

                ' Enclosures
                Response.Write("<td align='center' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                strValue = "javascript:CallForm(" & Chr(34) & "ENCL" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," & Chr(34) & FrontObject.removeZeros(Trim(dtDtl.Rows(j).Item("pRowID")), 3) & Chr(34) & ")"
                strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/icon_SaveAll.GIF"
                Response.Write("<IMG style='CURSOR: pointer' alt='Enclosures' title='Enclosures' src='" & strValue1 & "' onclick='" & strValue & "'>")
                Response.Write("&nbsp;</td>")

                ' Customer
                Response.Write("<td valign='middle' class='BorderRight BorderTop questext2'>")
                Response.Write("" & Trim(dtDtl.Rows(j).Item("Customer")) & "")
                Response.Write("&nbsp;</td>")

                ' Vendor
                Response.Write("<td valign='middle' class='BorderRight BorderTop questext2'>")
                Response.Write("" & Trim(dtDtl.Rows(j).Item("Vendor")) & "")
                Response.Write("&nbsp;</td>")

                'Invoice No.
                Response.Write("<td valign='top' class='BorderRight BorderTop questext2'>")
                Response.Write("<a class='questext' href='javascript:CallForm(" & Chr(34) & "INVENT" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ")' >" & Trim(dtDtl.Rows(j).Item("InvNo")) & "</a>")
                strValue = CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("AWBDate")) _
                    & "|~!" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("GoodRecDt")) _
                    & "|~!" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("SailedOutDt")) _
                    & "|~!" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("DcoumentRecDt")) _
                    & "|~!" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("InStoreDt")) _
                    & "|~!" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("InvDt"))
                Response.Write("<input type='hidden' id='hdInvDates' name='hdInvDates' value='" & strValue & "' />")
                Response.Write("<input type='hidden' id='txtSailedOutDt' name='txtSailedOutDt' value = '" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("SailedOutDt")) & "' />")
                Response.Write("<input type='hidden' id = 'hdInvID'  name='hdInvID' value = " & Trim(dtDtl.Rows(j).Item("pROwID")) & " />")
                Response.Write("&nbsp;</td>")

                ' PO No.
                Response.Write("<td align=right valign=top class='questext2 BorderRight BorderTop questext2'>&nbsp;")
                Response.Write("" & strpoNo & "&nbsp;</td>")

                ' Sum Invoice Value
                If dtItem.Rows.Count > 0 Then
                    strSumInvValue = Format(dtItem.Compute("Sum(NetValue)", ""), "##0.##")
                End If


                Response.Write("<td valign='top' align='right' class='BorderRight BorderTop questext2'>")
                Response.Write("" & Trim(dtDtl.Rows(j).Item("Currency")) & "  " & Format(dtDtl.Rows(j).Item("vGoodsValue"), "##,##0.00") & "")
                Response.Write("&nbsp;</td>")

                ' Net Invoice Value
                Response.Write("<td valign='top' align='right' class='BorderRight BorderTop questext2'>")
                Response.Write("" & Trim(dtDtl.Rows(j).Item("Currency")) & "  " & Format(dtDtl.Rows(j).Item("vInvoiceValue"), "##,##0.00") & "")
                Response.Write("<input id='txtInvoceValue' name='txtInvoceValue' type='hidden' value= '" & Format(dtDtl.Rows(j).Item("vInvoiceValue"), "0.00") & "' />")
                Response.Write("&nbsp;</td>")

                ' Debit Note Date
                If blnDebitNote Then
                    Response.Write("<td valign='top' class='BorderRight BorderTop questext2' nowrap>")
                    Response.Write(FrontObject.GetC1DateTextHTML("txtCommissionDt" & i, "hdCommissionDt", CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("CommissionDt")), , intMode > 0 AndAlso blnRaiseDebitNote, False, i, True, "checkCommissionDt(" & i & ")", , , "100px", IIf(blnRaiseDebitNote, "InputBorder", "InputNoBorder")))
                    Response.Write("</td>")
                End If
                Response.Write("</tr>")

                intIncr += 1
                If dtDtl.Rows(j).Item("recEnable") = 1 Then intEnable += 1
                If dtDtl.Rows(j).Item("recEnable") <> 1 Then intDisable += 1

                i = i + 1
            Next

            Response.Write("<tr><td class='FourPX GroupBorderTop' colspan='9'>&nbsp;</td></tr>")
            Response.Write("</table>")
            btnSubmit.Visible = blnUpdate
        End Sub
#End Region

#Region " Fill Data  - Full Details "
        Private Sub FillGridFull()

            If IsNothing(dtDtl) Then Exit Sub
            If dtDtl.Rows.Count < 1 Then Exit Sub

            Dim strPORowID, strValue, strValue1, strValue2, strSql, strSetRowID As String
            Dim i, j, k, intIncr, intEnable, intDisable, intAllCommentCount, intUnreadCommentCount As Integer
            Dim strSumInvValue, blnBalance As Double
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
            Response.Write("<td align='center' valign='middle' class='silver GroupBorderTop BorderRightWhite questext2 Bold'>Set No</td>")
            Response.Write("<td align='center' valign='middle' class='silver GroupBorderTop BorderRightWhite questext2 Bold'>PO No</td>")
            Response.Write("<td align='center' valign='middle' class='silver GroupBorderTop BorderRightWhite questext2 Bold'>Shipped Qty</td>")
            Response.Write("<td align='center' valign='middle' class='silver GroupBorderTop BorderRightWhite questext2 Bold'>Invoice Net Price</td>")
            Response.Write("<td align='center' valign='middle' class='silver GroupBorderTop BorderRightWhite questext2 Bold'>Invoice Value</td>")
            Response.Write("<td align='center' valign='middle' class='silver GroupBorderTop BorderRightWhite questext2 Bold'>Sum of <br>Invoice Value</td>")
            Response.Write("<td align='center' valign='middle' class='silver GroupBorderTop BorderRightWhite questext2 Bold'>Net Invoice<br>Value</td>")

            If blnDebitNote Then
                Response.Write("<td align='center' valign='middle' class='silver GroupBorderTop BorderRightWhite questext2 Bold'>")
                Response.Write("Commission Note Date<br />")
                If blnRaiseDebitNote Then
                    Response.Write(FrontObject.GetC1DateTextHTML("txtTCommissionDt", "hdTCommissionDt", "", , intMode > 0, False, , True, "SetHdrDate(" & Chr(34) & "CommissionDt" & Chr(34) & ", 1)", , , "90px", "InputBorder NinePX silver"))
                Else : Response.Write("&nbsp;")
                End If
                Response.Write("</td>")
            End If

            Response.Write("<td align='center' valign='middle' class='silver GroupBorderTop BorderRightWhite questext2 Bold'>")
            Response.Write("FCR Date")
            If intMode > 0 Then Response.Write("&nbsp;<img style='cursor: pointer' alt='Quick Update Wizard' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/wizard.gif' onclick='javascript:CallFCRForm()' />")
            Response.Write("</td>")

            Response.Write("<td align='center' valign='middle' class='silver GroupBorderTop BorderRightWhite questext2 Bold'>Payment Due Date</td>")
            Response.Write("<td align='center' valign='middle' class='silver GroupBorderTop BorderRightWhite questext2 Bold'>No. of Days OverDue</td>")
            Response.Write("<td align='center' valign='middle' class='silver GroupBorderTop BorderRightWhite questext2 Bold'>")
            Response.Write("Document Sent Date")
            If intMode > 0 Then
                Response.Write("<br />" & FrontObject.GetC1DateTextHTML("txtTDocSent", "hdTDocSent", "", , , False, , True, "SetHdrDate(" & Chr(34) & "DocSent" & Chr(34) & ", 0)", , , "90px", "InputBorder NinePX silver"))
            End If
            Response.Write("</td>")

            Response.Write("<td align='center' valign='middle' class='silver GroupBorderTop BorderRightWhite questext2 Bold'>")
            Response.Write("Confirm Received Date")
            If intMode > 0 Then
                Response.Write("<br />" & FrontObject.GetC1DateTextHTML("txtTConfmRecDate", "hdTConfmRecDate", "", , , False, , True, "SetHdrDate(" & Chr(34) & "ConfmRecDate" & Chr(34) & ", 0)", , , "90px", "InputBorder NinePX silver"))
            End If
            Response.Write("</td>")

            Response.Write("<td align='center' valign='middle' class='silver GroupBorderTop BorderRightWhite questext2 Bold'>Payment Received Amount</td>")
            Response.Write("<td align='center' valign='middle' class='silver GroupBorderTop BorderRightWhite questext2 Bold'>Bank Charge</td>")
            Response.Write("<td align='center' valign='middle' class='silver GroupBorderTop BorderRightWhite questext2 Bold'>Net Payment Received Amount</td>")

            Response.Write("<td align='center' valign='middle' class='silver GroupBorderTop BorderRightWhite questext2 Bold'>")
            Response.Write("Payment Receipt Date")
            If intMode > 0 Then
                Response.Write("<br />" & FrontObject.GetC1DateTextHTML("txtTPaymentRecDate", "hdTPaymentRecDate", "", , , False, , True, "SetHdrDate(" & Chr(34) & "PaymentRecDate" & Chr(34) & ", 0)", , , "90px", "InputBorder NinePX silver"))
            End If
            Response.Write("</td>")

            Response.Write("<td colspan='2' align='center' valign='middle' class='silver GroupBorderTop BorderRightWhite questext2 Bold'>Claims Adjusted</td>")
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
                    " ISNULL(InvoicePoDtl.NetPrice, 0) As NetPrice,  " & _
                    " ISNULL(InvoicePoDtl.NetValue, 0) As NetValue " & _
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

                '' strSumInvValue = dtItem.Compute("Sum(NetValue)", "")


                For k = 0 To dtItem.Rows.Count - 1
                    blnPORepeat = dtDtl.Rows(j).Item("pRowID") = Trim(strPORowID)
                    blnSetRepeat = dtItem.Rows(k).Item("pRowID") = Trim(strSetRowID)

                    ' strAnchorPOEntry = "javascript:CallForm(" & Chr(34) & "CLM" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," & Chr(34) & Chr(34) & ")"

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
                    If Not blnPORepeat Then Response.Write("<a class='questext' href='javascript:CallForm(" & Chr(34) & "INVENT" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ")' >" & Trim(dtDtl.Rows(j).Item("InvNo")) & "</a>")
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
                    If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                        strValue = IIf(Trim(dtItem.Rows(k).Item("CustomerItemRef")) <> "", Trim(dtItem.Rows(k).Item("CustomerItemRef")), IIf(Trim(dtItem.Rows(k).Item("ItemID")) = "", Trim(dtItem.Rows(k).Item("ItemSet")), Trim(dtItem.Rows(k).Item("ItemNo"))))
                    Else
                        strValue = IIf(Trim(dtItem.Rows(k).Item("CustomerItemRef")) <> "", Trim(dtItem.Rows(k).Item("CustomerItemRef")), IIf(Trim(dtItem.Rows(k).Item("ItemID")) = "", Trim(dtItem.Rows(k).Item("ItemSet")), FrontObject.removeZeros(Trim(dtItem.Rows(k).Item("ItemNo")), 2)))
                    End If
                    Response.Write("<td align=Left valign=top class='questext2 BorderRight " & IIf(blnSetRepeat, "", IIf(blnPORepeat, " BorderTop", " GroupBorderTop")) & "'>")
                    If Not blnSetRepeat Then Response.Write("<a class='questext' href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & Trim(dtItem.Rows(k).Item("PORowID")) & Chr(34) & ", " & Chr(34) & Trim(dtItem.Rows(k).Item("POItemRowID")) & Chr(34) & ")' >" & strValue & "</a>")
                    Response.Write("&nbsp;</td>")

                    ' PO NO
                    strValue = IIf(Trim(dtItem.Rows(k).Item("PONO")) <> "", Trim(dtItem.Rows(k).Item("PONO")), Trim(dtItem.Rows(k).Item("IIPONO")))
                    Response.Write("<td align=right valign=top class='questext2 BorderRight " & IIf(blnSetRepeat, "", IIf(blnPORepeat, " BorderTop", " GroupBorderTop")) & "'>&nbsp;")
                    If Not blnSetRepeat Then Response.Write("<a class='questext' href='javascript:CallForm(" & Chr(34) & "BPO" & Chr(34) & "," & Chr(34) & Trim(dtItem.Rows(k).Item("PORowID")) & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ")' >" & strValue & "</a>")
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
d:

                    ' Sum Invoice Value
                    If Not blnPORepeat Then strSumInvValue = Format(dtItem.Compute("Sum(NetValue)", ""), "##0.##")
                    Response.Write("<td valign='top' align='right' class='BorderRight " & IIf(blnPORepeat, "", " GroupBorderTop") & " questext2'>")
                    If Not blnPORepeat Then Response.Write("" & Format(strSumInvValue, "##0.00") & "")
                    Response.Write("&nbsp;</td>")

                    ' Net Invoice Value
                    Response.Write("<td valign='top' align='right' class='BorderRight " & IIf(blnPORepeat, "", " GroupBorderTop") & " questext2'>")
                    If Not blnPORepeat Then Response.Write("<input id='txtInvoceValue' name='txtInvoceValue' type='text' maxLength='11' style='width:100%; text-align:right' value= '" & Format(dtDtl.Rows(j).Item("vInvoiceValue"), "0.00") & "' readonly class='InputNoBorder questext2' TabIndex='11' >")
                    Response.Write("&nbsp;</td>")
                    If blnDebitNote Then
                        ' Debit Note Date
                        Response.Write("<td valign='top' class='BorderRight " & IIf(blnPORepeat, "", " GroupBorderTop") & " questext2' nowrap>")
                        If Not blnPORepeat Then
                            Response.Write("<input id='txtSailedOutDt' name='txtSailedOutDt' type='hidden' maxLength='11' value = '" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("SailedOutDt")) & "' />")
                            Response.Write(FrontObject.GetC1DateTextHTML("txtCommissionDt" & i, "hdCommissionDt", CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("CommissionDt")), , intMode > 0 AndAlso blnRaiseDebitNote, False, i, True, "checkCommissionDt(" & i & ")", , , "90px", IIf(blnRaiseDebitNote, "InputBorder", "InputNoBorder")))
                        Else : Response.Write("&nbsp;")
                        End If
                        Response.Write("</td>")

                    End If
                    ' FCR Date
                    Response.Write("<td valign='top' class='BorderRight " & IIf(blnPORepeat, "", " GroupBorderTop") & " questext2' nowrap>")
                    If Not blnPORepeat Then Response.Write("<input id='hdNoOfDays' name='hdNoOfDays' type='hidden' value = '" & Format(dtDtl.Rows(j).Item("NoOfDays"), "0") & "' />")
                    If Not blnPORepeat Then
                        Response.Write(FrontObject.GetC1DateTextHTML("txtFCRDate" & i, "hdFCRDate", CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("FCRDate")), , intMode > 0, False, i, True, "CalcPaymentDue(" & j & ")", , , "90px", IIf(blnRaiseDebitNote, "InputBorder", "InputNoBorder")))
                    Else : Response.Write("&nbsp;")
                    End If
                    Response.Write("</td>")

                    ' Payment Due Date
                    Response.Write("<td valign='top' class='BorderRight " & IIf(blnPORepeat, "", " GroupBorderTop") & " questext2'>")
                    If Not blnPORepeat Then
                        Response.Write("<input id='txtPaymentDue' name='txtPaymentDue' type='text' style='width:80px' onblur='checkDate(this," & intDtFormat & ",0)' value= '" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("CalcPaymentDueDt")) & "'  readonly class='InputNoBorder questext2' TabIndex='11' />")
                    Else : Response.Write("&nbsp;")
                    End If
                    Response.Write("&nbsp;</td>")

                    ' No of Days OverDue
                    Response.Write("<td valign='top' align='right' class='BorderRight " & IIf(blnPORepeat, "", " GroupBorderTop") & " questext2'>")
                    If Not blnPORepeat Then Response.Write("<input id='txtPaymentDueDays' name='txtPaymentDueDays' type='text' value= '" & IIf(dtDtl.Rows(j).Item("OverdueDays") > 0, Format(dtDtl.Rows(j).Item("OverdueDays"), "0"), "") & "'  readonly class='InputNoBorder questext2' style='width:100%; Text-align:right;' TabIndex='11'>")
                    Response.Write("&nbsp;</td>")

                    ' Document Sent
                    Response.Write("<td valign='top' class='BorderRight " & IIf(blnPORepeat, "", " GroupBorderTop") & " questext2' nowrap>")
                    If Not blnPORepeat Then
                        Response.Write(FrontObject.GetC1DateTextHTML("txtDocSent" & i, "hdDocSent", CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("DocSentDt")), , intMode > 0, False, i, True, "", , , "90px", IIf(blnRaiseDebitNote, "InputBorder", "InputNoBorder")))
                    Else : Response.Write("&nbsp;")
                    End If
                    Response.Write("</td>")

                    ' Confirm Receipt
                    Response.Write("<td valign='top' class='BorderRight " & IIf(blnPORepeat, "", " GroupBorderTop") & " questext2' nowrap>")
                    If Not blnPORepeat Then
                        Response.Write(FrontObject.GetC1DateTextHTML("txtConfmRecDate" & i, "hdConfmRecDate", CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("DocRcptDt")), , intMode > 0, False, i, True, "", , , "90px", IIf(blnRaiseDebitNote, "InputBorder", "InputNoBorder")))
                    Else : Response.Write("&nbsp;")
                    End If
                    Response.Write("</td>")

                    ' Payment Amount
                    Response.Write("<td valign='top' align='right' class='BorderRight " & IIf(blnPORepeat, "", " GroupBorderTop") & " XXSmall'>")
                    If Not blnPORepeat Then Response.Write("<input id='txtRecAmount' name='txtRecAmount' type='text' maxLength='8' value='" & Format(dtDtl.Rows(j).Item("vPaid"), "0.00") & "' " & IIf(intMode > 0, "", " readonly ") & "  class='" & IIf(intMode > 0, "InputBorder", "InputNoBorder") & " questext2' style='width:80px; text-align:right' TabIndex='11' onchange='CalcBalance(" & Val(dtDtl.Rows(j).Item("vInvoiceValue")) & ", " & j & "," & dtDtl.Rows(j).Item("ClaimAdjusted") & ") '>")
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
                        Response.Write(FrontObject.GetC1DateTextHTML("txtPaymentRecDate" & i, "hdPaymentRecDate", CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("PayDt")), , intMode > 0, False, i, True, "", , , "90px", IIf(blnRaiseDebitNote, "InputBorder", "InputNoBorder")))
                    Else : Response.Write("&nbsp;")
                    End If
                    Response.Write("</td>")

                    'Claim Adjusted

                    Response.Write("<td valign='top' align='right' class='BorderRight " & IIf(blnPORepeat, "", " GroupBorderTop") & " questext2'>")
                    strAnchorString = "onclick='javascript:CallForm(" & Chr(34) & "CLMNAV" & Chr(34) & ", " & Chr(34) & dtDtl.Rows(i).Item("pRowID") & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ")'"
                    If Not blnPORepeat Then Response.Write("<input type='text' id='txtDtlClaimSettledAmount' name='txtDtlClaimSettledAmount' " _
                       & " value='" & IIf(dtDtl.Rows(i).Item("ClaimAdjusted") > 0, Format(dtDtl.Rows(j).Item("ClaimAdjusted"), "##,###"), "") & "' " _
                       & " readOnly class='InputNoBorder questext2' " _
                       & " style='width:100%;text-align:right;" & IIf(dtDtl.Rows(i).Item("ClaimAdjusted") > 0, "cursor:pointer", "") & "' " _
                       & " " & IIf(dtDtl.Rows(i).Item("ClaimAdjusted") > 0, strAnchorString, "") & " />")
                    ''If Not blnPORepeat Then Response.Write("" & Format(dtDtl.Rows(j).Item("ClaimAdjusted"), "##,###") & "")
                    Response.Write("&nbsp;</td>")

                    Response.Write("<td nowrap width='1%' align='right' valign='top'  class='BorderRight " & IIf(blnPORepeat, "", " GroupBorderTop") & " questext2'>")
                    Response.Write("<img style='cursor: pointer; alt='Adjust Claims' " _
                        & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/add.gif' " _
                        & " name='imgClaimSettleAdd' id='imgClaimSettleAdd' onclick='javascript:SelectClaimSettle_Help(" & Chr(34) & Trim(dtDtl.Rows(i).Item("pRowID")) & Chr(34) & ")' />")
                    Response.Write("</td>")

                    ' Balance Receipt
                    blnBalance = dtDtl.Rows(j).Item("vInvoiceValue") - dtDtl.Rows(j).Item("vPaid") - dtDtl.Rows(j).Item("ClaimAdjusted")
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
            Dim intloop, intNAVView As Int16
            Dim strQry As String

            Dim strTemp, arrtemp(), arrItemProwId() As String
            Dim arrCommissionDt(), arrFCRDate(), arrPaymentDate(), arrDocumentsent(), _
            arrConfirmRec(), arrPayRecAmt(), arrBankCharges(), arrPayRecDate() As String

            intNAVView = CommonFxn.User.UserPreferences.Item("PaymentView")
            strTemp = Request("hdInvID")
            arrtemp = Split(strTemp, "~")

            arrCommissionDt = Request.Form.GetValues("hdCommissionDt")
            arrFCRDate = Request.Form.GetValues("hdFCRDate")
            arrPaymentDate = Request.Form.GetValues("txtPaymentDue")
            arrDocumentsent = Request.Form.GetValues("hdDocSent")
            arrConfirmRec = Request.Form.GetValues("hdConfmRecDate")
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
                    If blnRaiseDebitNote Then strQry &= " CommissionDt =  " & CommonFxn.DateCheck.GetStr2DateToSave(arrCommissionDt(intloop)) & ", "
                    If intMode > 0 And intNAVView < 1 Then
                        strQry &= " FCRDate =  " & CommonFxn.DateCheck.GetStr2DateToSave(arrFCRDate(intloop)) & ", " & _
                            " PaymentDueDt =  " & CommonFxn.DateCheck.GetStr2DateToSave(arrPaymentDate(intloop)) & ", " & _
                            " DocSentDt =  " & CommonFxn.DateCheck.GetStr2DateToSave(arrDocumentsent(intloop)) & ", " & _
                            " DocRcptDt =  " & CommonFxn.DateCheck.GetStr2DateToSave(arrConfirmRec(intloop)) & ", " & _
                            " vPaid = " & Val(arrPayRecAmt(intloop)) & ", " & _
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

            sbScript.Append("   if(jType == 1) checkCommissionDt(jIdx);" & vbNewLine)
            sbScript.Append("} " & vbNewLine)
            ' -----------------------------------------------------------------------------

            ' -------------------- Check Commission Date ----------------------------------
            sbScript.Append(" function checkCommissionDt(jIdx) {" & vbNewLine)
            sbScript.Append("  var oCommissionDt, oCommissionHD, oSailedOutDt, iDay;" & vbNewLine)

            sbScript.Append("   oCommissionDt = GetValueObj('txtCommissionDt'+jIdx);" & vbNewLine)
            sbScript.Append("   oCommissionHD = GetValueObj('hdCommissionDt');" & vbNewLine)
            sbScript.Append("   if(oCommissionDt == null || oCommissionHD == null || oCommissionDt.readOnly) return;" & vbNewLine)
            sbScript.Append("   if(oCommissionHD.length != null && oCommissionHD[jIdx] != null) oCommissionHD = oCommissionHD[jIdx];" & vbNewLine)

            sbScript.Append("   ValidatingDateField(oCommissionDt, 0, 'hdCommissionDt', jIdx, 0);" & vbNewLine)
            sbScript.Append("   if(IsBlank(oCommissionDt.value)) return;" & vbNewLine)

            sbScript.Append("   oSailedOutDt = GetValueObj('txtSailedOutDt');" & vbNewLine)
            sbScript.Append("   if(oSailedOutDt == null) return;" & vbNewLine)
            sbScript.Append("   if(oSailedOutDt.length != null && oSailedOutDt[jIdx] != null) oSailedOutDt = oSailedOutDt[jIdx];" & vbNewLine)

            sbScript.Append("   iDay = compareDateV5(oCommissionDt.value, oSailedOutDt.value, 0);" & vbNewLine)
            sbScript.Append("   if(iDay < 0) { " & vbNewLine)
            sbScript.Append("       oCommissionDt.value = oSailedOutDt.value;" & vbNewLine)
            sbScript.Append("       oCommissionHD.value = oSailedOutDt.value;" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' -----------------------------------------------------------------------------

            ' -------------------- Calculate Payment DueDate & Days -----------------------
            sbScript.Append("function CalcPaymentDue(jIdx) {" & vbNewLine)
            sbScript.Append("  var oFCRDt, oFCRHD, oPayDt, oDay, sDtVal, iDays=0;" & vbNewLine)

            sbScript.Append("   oFCRDt = GetValueObj('txtFCRDate'+jIdx);" & vbNewLine)
            sbScript.Append("   oFCRHD = GetValueObj('hdFCRDate');" & vbNewLine)
            sbScript.Append("   if(oFCRDt == null || oFCRHD == null || oFCRDt.readOnly) return;" & vbNewLine)

            sbScript.Append("   ValidatingDateField(oFCRDt, 0, 'hdFCRDate', jIdx, 0);" & vbNewLine)
            sbScript.Append("   sDtVal = oFCRDt.value;" & vbNewLine)

            sbScript.Append("   oDay = GetValueObj('hdNoOfDays');" & vbNewLine)
            sbScript.Append("   if(oDay != null && oDay.length != null && oDay[jIdx] != null) oDay = oDay[jIdx];" & vbNewLine)
            sbScript.Append("   iDays = 0; if(oDay != null) iDays = getNumeric(oDay.value);" & vbNewLine)

            sbScript.Append("  if(!IsBlank(sDtVal) && iDays > 0) sDtVal = jsDateAdd(sDtVal, iDays, 0, 0);" & vbNewLine)

            sbScript.Append("   oDay = GetValueObj('txtPaymentDue');" & vbNewLine)
            sbScript.Append("   if(oDay != null && oDay.length != null && oDay[jIdx] != null) oDay = oDay[jIdx];" & vbNewLine)
            sbScript.Append("   if(oDay != null) oDay.value = sDtVal;" & vbNewLine)

            sbScript.Append("  iDays = 0; if(!IsBlank(sDtVal)) iDays = DateDifference(GetSystemDateV5(0), sDtVal, 0);" & vbNewLine)
            sbScript.Append("  oDay = GetValueObj('txtPaymentDueDays');" & vbNewLine)
            sbScript.Append("  if(oDay != null && oDay.length != null && oDay[jIdx] != null) oDay = oDay[jIdx];" & vbNewLine)
            sbScript.Append("  if(oDay != null) oDay.value = ( (iDays > 0) ? iDays : '');" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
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
          
            ' -------------------- Call FCR Form ------------------------------------------
            sbScript.Append("function CallFCRForm() {" & vbNewLine)
            sbScript.Append(" jsC1Window_Show(jRootPath +'/Shipping/SelectFCR.aspx?ReturnField=hdCallFCR&PostActionButton=btnCallFCR_OnSelected', 'Set FCR Date', 1, false, false, 400, 280); " & vbNewLine)
            'sbScript.Append("  sRtnVal = window.showModalDialog(jRootPath +'/Shipping/SelectFCR.aspx','windFCR','dialogWidth:30;dialogHeight:12'); " & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            sbScript.Append("function CallFCR_OnSelected() {" & vbNewLine)
            sbScript.Append("  var i, iDtInx, sRtnVal, oFCRDt, oFCRHDt, oFCRHDt0, oInvDt, oInvDt0, arrDates, arrType;" & vbNewLine)
            sbScript.Append("  sRtnVal = GetValueByID('hdCallFCR');" & vbNewLine)
            sbScript.Append("  if(sRtnVal == null || IsBlank(sRtnVal)) return;" & vbNewLine)
            sbScript.Append("  arrType = sRtnVal.split('|');" & vbNewLine)
            sbScript.Append("  iDtInx = getInteger(arrType[0]) - 1;" & vbNewLine)

            sbScript.Append("   oInvDt = GetValueObj('hdInvDates');" & vbNewLine)
            sbScript.Append("   oFCRHDt = GetValueObj('hdFCRDate');" & vbNewLine)
            sbScript.Append("   if(oInvDt == null || oFCRHDt == null) return;" & vbNewLine)

            sbScript.Append("   for(i = 0; i < ((oInvDt.length == null) ? 1 : oInvDt.length); i++) { " & vbNewLine)
            sbScript.Append("       oInvDt0 = oInvDt; " & vbNewLine)
            sbScript.Append("       if(oInvDt0.length != null && oInvDt0[i] != null) oInvDt0 = oInvDt0[i];" & vbNewLine)
            sbScript.Append("       oFCRHDt0 = oFCRHDt; " & vbNewLine)
            sbScript.Append("       if(oFCRHDt0.length != null && oFCRHDt0[i] != null) oFCRHDt0 = oFCRHDt0[i];" & vbNewLine)
            sbScript.Append("       if(oFCRHDt0 == null) continue;" & vbNewLine)
            sbScript.Append("       if(!IsBlank(oFCRHDt0.value) && getInteger(arrType[1]) != 2) continue;" & vbNewLine)

            sbScript.Append("       arrDates = oInvDt0.value.split('|~!'); " & vbNewLine)
            sbScript.Append("       if(iDtInx < 0 || iDtInx >= arrDates.length) continue;" & vbNewLine)
            sbScript.Append("       if(IsBlank(arrDates[iDtInx])) continue;" & vbNewLine)

            sbScript.Append("       oFCRDate = GetValueObj('txtFCRDate'+i);" & vbNewLine)
            sbScript.Append("       if(oFCRDate != null) oFCRDate.value = arrDates[iDtInx];" & vbNewLine)
            sbScript.Append("       oFCRHDt0.value = arrDates[iDtInx];" & vbNewLine)
            sbScript.Append("       CalcPaymentDue(i);" & vbNewLine)
            sbScript.Append("   } // for " & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' -----------------------------------------------------------------------------
           
            '' -------------------- Call FCR Form ------------------------------------------
            'sbScript.Append(" function CallFCRForm() {" & vbNewLine)
            'sbScript.Append("  var ohdInvDates, oFCRDate;" & vbNewLine)
            'sbScript.Append("  ohdInvDates  = GetValueObj('hdInvDates');" & vbNewLine)
            'sbScript.Append("  oFCRDate = GetValueObj('txtFCRDate');" & vbNewLine)
            'sbScript.Append("  if(ohdInvDates == null) return;" & vbNewLine)
            'sbScript.Append("  var i, jDateType = '00', arrDates, arrType;" & vbNewLine)
            'sbScript.Append("  jDateType = window.showModalDialog('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Shipping/SelectFCR.aspx','windFCR','dialogWidth:30;dialogHeight:12'); " & vbNewLine)
            'sbScript.Append("  if(jDateType == null) return;" & vbNewLine)
            'sbScript.Append("  arrType = jDateType.split('|');" & vbNewLine)
            'sbScript.Append("  if(ohdInvDates.length == null)" & vbNewLine)
            'sbScript.Append("    {" & vbNewLine)
            'sbScript.Append("       arrDates = ohdInvDates.value.split('|~!');" & vbNewLine)
            'sbScript.Append("        if(getInteger(arrType[0]) > 0 && getInteger(arrType[0]) <= arrDates.length) " & vbNewLine)
            'sbScript.Append("         {" & vbNewLine)
            'sbScript.Append("          if( !IsBlank(arrDates[getInteger(arrType[0])-1]) )" & vbNewLine)
            'sbScript.Append("             {" & vbNewLine)
            'sbScript.Append("                oFCRDate.value = arrDates[getInteger(arrType[0])-1];" & vbNewLine)
            'sbScript.Append("                CalcPaymentDue(0);" & vbNewLine)
            'sbScript.Append("             }" & vbNewLine)
            'sbScript.Append("          }" & vbNewLine)
            'sbScript.Append("     }" & vbNewLine)
            'sbScript.Append("     else {" & vbNewLine)
            'sbScript.Append("       for(i=0; i<ohdInvDates.length; i++)" & vbNewLine)
            'sbScript.Append("          {" & vbNewLine)
            'sbScript.Append("           if( IsBlank(oFCRDate[i].value) || getInteger(arrType[1]) == 2) {" & vbNewLine)
            'sbScript.Append("               arrDates = ohdInvDates[i].value.split('|~!');" & vbNewLine)
            'sbScript.Append("               if(getInteger(arrType[0]) > 0 && getInteger(arrType[0]) <= arrDates.length) " & vbNewLine)
            'sbScript.Append("                {" & vbNewLine)
            'sbScript.Append("                 if( !IsBlank(arrDates[getInteger(arrType[0])-1]) )" & vbNewLine)
            'sbScript.Append("                  {" & vbNewLine)
            'sbScript.Append("                    oFCRDate[i].value = arrDates[getInteger(arrType[0])-1];" & vbNewLine)
            'sbScript.Append("                    CalcPaymentDue(i);" & vbNewLine)
            'sbScript.Append("                  }" & vbNewLine)
            'sbScript.Append("                 }" & vbNewLine)
            'sbScript.Append("              }" & vbNewLine)
            'sbScript.Append("            }//for" & vbNewLine)
            'sbScript.Append("       }" & vbNewLine)
            'sbScript.Append("   }" & vbNewLine)
            '' -----------------------------------------------------------------------------

            ' -------------------- Call Submit --------------------------------------------
            sbScript.Append(" function callSubmit() {" & vbNewLine)
            sbScript.Append("        if(!confirm('Do you wish to save changes?')) return false;" & vbNewLine)
            sbScript.Append("        return ;" & vbNewLine)
            sbScript.Append(" } " & vbNewLine)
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

            ' -------------------- Claim Settle -------------------------------------------  
            sbScript.Append(" function SelectClaimSettle_Help(jPayDtlID) {" & vbNewLine)
            sbScript.Append(" var strsearch ;" & vbNewLine)
            If dtDtl.Rows.Count > 0 Then
                sbScript.Append(" strsearch =" & Chr(34) & "CustomerID='" & dtDtl.Rows(0).Item("CustomerID") & "'" & Chr(34) & ";" & vbNewLine)
            End If
            sbScript.Append("   strsearch += " & Chr(34) & " AND ClaimHdr.pRowID not in (" & _
                                "Select ClaimAdjustDtl.ClaimHdrID From ClaimAdjustDtl Where ClaimAdjustDtl.ClaimHdrID = ClaimHdr.pRowID And ClaimAdjustDtl.InvID='" & Chr(34) & "+jPayDtlID +" & Chr(34) & "'" & _
                                ")" & Chr(34) & "; " & vbNewLine)
            sbScript.Append("   SetValueByID('txtSelectClaimSettlePayDtlID','',jPayDtlID);" & vbNewLine)
            sbScript.Append("   jsOpenHelp('280', 'txtSelectClaimSettleText', 'txtSelectClaimSettleID', 'btnClaimSettle_OnSelected', strsearch, -1, 1);" & vbNewLine)
            sbScript.Append(" } " & vbNewLine)

            sbScript.Append("function SelectClaimSettle_Add() { " & vbNewLine)
            sbScript.Append("  if(IsBlank(GetValueByID('txtSelectClaimSettlePayDtlID')) || IsBlank(GetValueByID('txtSelectClaimSettleText'))) return;" & vbNewLine)
            sbScript.Append("  var sPayDtlID, sClaimHdrID, sClaimHdrNo;" & vbNewLine)
            sbScript.Append("  sClaimHdrNo = strTrans(GetValueByID('txtSelectClaimSettleText'),'//','/');" & vbNewLine)
            sbScript.Append("  sClaimHdrID = strTrans(GetValueByID('txtSelectClaimSettleID'),'//','/');" & vbNewLine)
            sbScript.Append("  sPayDtlID = strTrans(GetValueByID('txtSelectClaimSettlePayDtlID'),'//','/');" & vbNewLine)
            sbScript.Append("  SetValueByID('txtSelectClaimSettleText','','');" & vbNewLine)
            sbScript.Append("  SetValueByID('txtSelectClaimSettleID','','');" & vbNewLine)
            sbScript.Append("  SetValueByID('txtSelectClaimSettlePayDtlID','','');" & vbNewLine)
            sbScript.Append("  CallForm('CLM',sClaimHdrID, sPayDtlID); " & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            ' -----------------------------------------------------------------------------

            ' -------------------- Open Claim Form ----------------------------------------
            sbScript.Append("  function Claim() {" & vbNewLine)
            sbScript.Append("      window.location = '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Claims/ClaimNav.aspx?OptionId=301042000&pRowID=&Mode=2';" & vbNewLine)
            sbScript.Append("  }" & vbNewLine)
            ' -----------------------------------------------------------------------------

            ' -------------------- Home ---------------------------------------------------            
            sbScript.Append(" function Home() {" & vbNewLine)
            sbScript.Append("   parent.location='" & CommonFxn.GMainPage & "';" & vbNewLine)
            sbScript.Append("  }" & vbNewLine)
            ' -----------------------------------------------------------------------------

            ' -------------------- pLoad -------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            sbScript.Append("   InitJS('PAYMENTNAV', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region

    End Class

End Namespace

