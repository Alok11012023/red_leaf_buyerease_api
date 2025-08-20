Imports C1.Web.UI.Controls.C1Menu

Namespace BuyerEaseBH
    Partial Class VPOInvoiceNAV
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public Dataset As New DataSet
        Public dtHdr, dtDtlHdr As DataTable
        '
        Public sbPageScript, strOptionID, strStyleID, strVPOID, strPOTypes, strPOTypesDescr, strParamString, strUserID, strParamText, arrParamString() As String
        Public strCaptionTempPONo, strCaptionBuyerPO, strCaptionConfigPrefix, sValue, strLoggedInQPAID, strSql As String
        Public strRemoveStatus, strCboValue, strPOView, strCaptionMainID, strOrderType As String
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
            Ajax.Utility.RegisterTypeForAjax(GetType(VPOInvoiceNAV))

            'Put user code to initialize the page here
            Dim intLoop As Integer

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)

            strOptionID = Trim(Request("OptionID"))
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

            ' ----- Work on Paging ---------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' ------------------------------------------------------------------

            ' -- Advance Search String -----------------------------------------
            If intLoadUserSelection > 0 Then strParamString = FrontObject.LoadUserSelection("VPO_InvoiceNav", strParamText)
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
            dtHdr = FillData()

            intMode = IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011"), 2, IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001"), 1, 0))
            strLoggedInQPAID = FrontObject.RetrieveInfo("SubTeamHdr", "HeadUserID = '" & CommonFxn.User.ID & "' And CONVERT(INT, UserType) = 4 AND recEnable = 1", "pRowID", True, "pRowID Desc")
            ErrorCode2Msg()
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildMenu()
            BuildClientSideScript()
        End Sub
        Private Sub BuildMenu()
            mnuPOReports.DisplayVisible = False
            If intPOMode = 2 Then Exit Sub

            mnuPOReports.Items.Clear()
            Dim c1MenuItem As New C1MenuItem
            Dim btnCaption, JsAddInvoiceEntry As String
            JsAddInvoiceEntry = "javascript:jsInvoiceCallForm(" & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & Chr(34) & "," & Chr(34) & "NewInvoiceAddEntry" & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & "," & Chr(34) & "" & Chr(34) & ")"
            btnCaption = "Entry"
            ' --- Build Menu --------------------------------------------------------------
            If blnAdd Then
                c1MenuItem = FrontObject.CreateC1MenuItem(98, "Add Invoice " & btnCaption & "", JsAddInvoiceEntry)
                mnuPOReports.Items.Add(c1MenuItem) : mnuPOReports.Items(mnuPOReports.Items.Count - 1).DisplayVisible = blnAdd
                mnuPOReports.Items.Add(c1MenuItem)
            End If
            FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 1, "Add Invoice Entry", "javascript:jsInvoiceCallForm(" & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & Chr(34) & "," & Chr(34) & "NewInvoiceAddEntry" & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & "," & Chr(34) & "" & Chr(34) & ")")
            FrontObject.CreateChildC1MenuItem(c1MenuItem, 101 + 2, "General Invoice Entry", "javascript:jsInvoiceCallForm(" & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & Chr(34) & "," & Chr(34) & "GeneralInvoiceAddEntry" & Chr(34) & ",'301035000'," & Chr(34) & "" & Chr(34) & ")")
            ' -----------------------------------------------------------------------------
            mnuPOReports.DisplayVisible = mnuPOReports.Items.Count > 0
            mnuPOReports.ClickToOpen = CBool(CommonFxn.User.ScreenType)
        End Sub
        Private Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick
            If UCase(sender.id) = "BTNSEARCHGO" Then intSelectedPage = 0
        End Sub
#End Region

#Region " Fill Data "
        'FillGrid For Excute on RunTime Or Common Function By Amit 13 Mar, 2015
        'FillData For Fill Data in DataTable By Amit 13 Mar, 2015
        'FillGridList For Fill Header Data in Grid By Amit 13 Mar, 2015
        Public Sub FillGrid()
            If IsNothing(dtHdr) Then Exit Sub
            If dtHdr.Rows.Count < 1 Then Exit Sub
            FillGridList()
        End Sub

        Private Function FillData(Optional ByVal strList As String = "") As DataTable
            Dim strSql, strValue As String

            strSql = " Select Distinct ROW_NUMBER() OVER(ORDER BY InvHdr.pRowID DESC) AS RowNumber, ISNULL(InvHdr.pRowID,'') As pRowID, ISNULL(InvHdr.InvoiceNo,'') As InvoiceNo, ISNULL(InvHdr.InvoiceDate,'') As InvoiceDate, ISNULL(InvHdr.AssoType,'') As AssoTypeID, " & _
                     " ISNULL((Case When InvHdr.OrderType = '01' Then 'Supplier Purchase Order' When InvHdr.OrderType = '11' Then 'Process Order' When InvHdr.OrderType = '31' Then 'JobWorker Order' When InvHdr.OrderType = '36' Then 'Internal Jobworker Order' When InvHdr.OrderType = '' Then 'General Invoice' When InvHdr.OrderType = '41' Then 'Vendor Invoice' End),'') As AssoTypeName, " & _
                     " ISNULL(AssH.DisplayName,'NIL') As AssociateName, ISNULL(InvHdr.Status,'') As InvoiceStatus, ISNULL(InvHdr.OrderType,'') As OrderType  " & _
                     " From VPOInvoiceHdr InvHdr " & _
                     " Left Join VPOHdr VPO On VPO.pRowID = InvHdr.VPOID " & _
                     " Left Join AssoHeader AssH On AssH.pRowID = InvHdr.VendorID " & _
                     " Where InvHdr.recEnable=1 "

            '-- Quick Search ----------------------------------------
            If Trim(txtSearch.Value) <> "" Or (Trim(arrParamString(46)) <> "" And Val(arrParamString(30)) = 0) Then
                strValue = IIf(Trim(txtSearch.Value) <> "", Trim(txtSearch.Value), Trim(arrParamString(46)))
                strSql &= " And (InvHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or InvHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                    " Or ISNULL(InvHdr.InvoiceNo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(AssH.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(VPO.IIVPONo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%') "
            End If

            ' == Advance Search Start=======================================================By Amit(14 Mar 2015)

            'AssoType/AssoName Start
            If Trim(arrParamString(25)) <> "" AndAlso Trim(arrParamString(25)) <> "00" Then
                strSql &= " And InvHdr.OrderType = '" & Trim(arrParamString(25)) & "' "
            ElseIf Trim(arrParamString(25)) <> "" AndAlso Trim(arrParamString(25)) = "00" Then
                strSql &= " And InvHdr.AssoType = '" & Trim(arrParamString(25)) & "' "
            Else
                strSql &= ""
            End If
            'AssoType/AssoName End

            'Period Start
            If Trim(arrParamString(2)) <> "" Or Trim(arrParamString(3)) <> "" Then
                Select Case Val(arrParamString(24))
                    Case 1, 2, 98, 99    ' 1 - Invoice Date; 2 - PO Order Date; 98 - Date of Modified; 99 - Date of Creation
                        strValue = IIf(Val(arrParamString(24)) = 1, "InvoiceDate", IIf(Val(arrParamString(24)) = 2, "VPODate", IIf(Val(arrParamString(24)) = 98, "recDt", "recAddDt")))
                        strSql &= " And " & IIf(Val(arrParamString(24)) = 2, "VPO.", "InvHdr.") & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                           " And DateAdd(d, -1," & IIf(Val(arrParamString(24)) = 2, "VPO.", "InvHdr.") & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                End Select
            End If
            'Period End

            ' -- Invoice Status -------------------------------------------
            If Val(arrParamString(26)) > 0 Then
                Select Case Val(arrParamString(26))
                    Case 8                      '00 -Open
                        strSql &= " And Convert(int,InvHdr.Status) in (0,20,70)  "
                    Case 10                      '10 - Pending to Approve
                        strSql &= " And Convert(int,InvHdr.Status) in (0,20)  "
                    Case 70                      '10 - Pending to Approve
                        strSql &= " And Convert(int,InvHdr.Status) in (70)  "
                    Case 20                     ' 20 - Hold
                        strSql &= " And (InvHdr.Status = '20' Or Convert(int,InvHdr.Status) in (0,20,70)) "
                    Case 50                     ' 50 - Cancelled
                        strSql &= " And InvHdr.Status = '50' "
                    Case 65                     ' 65 - Closed
                        strSql &= " And InvHdr.Status = '65' "
                    Case 80                     ' 80 - Approved but not paid
                        strSql &= " And InvHdr.Status = '70' And InvHdr.pRowID not in (Select InvoiceHdrID From PaymentDetails where InvoiceHdrID = InvHdr.pRowID) "
                    Case Else       ' ALL
                        ' DO Nothing
                End Select
                'strSql &= " ) "
            End If
            ' -- End - PO Status -------------------------------------

            ' -- PO Status -------------------------------------------
            If Val(arrParamString(27)) > 0 Then
                strSql &= " And InvHdr.pRowID in (Select InvDtl.InvoiceHdrID From VPOInvoicePoDtl InvDtl " & _
                          " Inner Join VPOHdr On VPOHdr.pRowID = InvDtl.ItemID " & _
                          " Where InvDtl.InvoiceHdrID = InvHdr.pRowID "
                Select Case Val(arrParamString(27))
                    Case 8                      '00 -Open
                        strSql &= " And Convert(int,VPOHdr.Status) in (0,20,70)  "
                    Case 10                      '10 - Pending to Approve
                        strSql &= " And Convert(int,VPOHdr.Status) in (0,20)  "
                    Case 70                      '10 - Pending to Approve
                        strSql &= " And Convert(int,VPOHdr.Status) in (70)  "
                    Case 20                     ' 20 - Hold
                        strSql &= " And (VPOHdr.Status = '20' Or Convert(int,VPOHdr.Status) in (0,20,70)) "
                    Case 50                     ' 50 - Cancelled
                        strSql &= " And VPOHdr.Status = '50' "
                    Case 65                     ' 65 - Closed
                        strSql &= " And VPOHdr.Status = '65' "

                    Case Else       ' ALL
                        ' DO Nothing
                End Select
                strSql &= " ) "
            End If
            ' -- End - PO Status -------------------------------------

            ' -- Items in Invoice ------------------------------------
            If Val(arrParamString(31)) > 0 Then
                strSql &= " And InvHdr.pRowID " & IIf(Val(arrParamString(31)) = 2, "not in", "in") & " " & _
                          " ( Select InvDtl.InvoiceHdrID From VPOInvoicePoDtl InvDtl " & _
                          " Where InvDtl.InvoiceHdrID = InvHdr.pRowID ) "
            End If
            ' -- End - Items -----------------------------------------

            ' -- Search (PO No And Item No) ----------------------------------------------
            strValue = Trim(arrParamString(46))
            If Trim(strValue) <> "" Then
                Select Case Val(arrParamString(30))
                    Case 1                         ' Purchase Order
                        strSql &= " And (VPO.IIVPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "           Or VPO.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "           Or VPO.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                            "       ) "
                    Case 2                         ' Item
                        strSql &= " And InvHdr.pRowID in (Select InvPODtl.InvoiceHdrID From VPOInvoicePODtl InvPODtl " & _
                                  " Inner Join VPOInvoiceHdr InvHdr On InvHdr.pRowID = InvPODtl.InvoiceHdrID " & _
                                  " Left Join VPOHDR VPO on VPO.pRowID = InvHdr.VPOID " & _
                                  " Inner Join vwMaterialMst MM On MM.pRowID = InvPODtl.ItemID  " & _
                                  " Where InvPODtl.InvoiceHdrID = InvHdr.pRowID " & _
                                  "       And (MM.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                  "           Or MM.ItemNo like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                                  "           Or MM.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                                  "           ) " & _
                                  "       ) "
                End Select
            End If
            ' -- End Search ----------------------------------------

            ' -- Selection Criteria ----------------------------------
            If Trim(arrParamString(82)) <> "" Then strSql &= " And VPO.VPOTypeID = '01' " & FrontObject.GetMultiSelectionHelp("PD.VendorID", Trim(arrParamString(82)))
            If Trim(arrParamString(83)) <> "" Then strSql &= " And VPO.VPOTypeID = '11' " & FrontObject.GetMultiSelectionHelp("PD.VendorID", Trim(arrParamString(83)))
            If Trim(arrParamString(84)) <> "" Then strSql &= " And VPO.VPOTypeID = '31' " & FrontObject.GetMultiSelectionHelp("PD.VendorID", Trim(arrParamString(84)))
            'If Trim(arrParamString(85)) <> "" Then strSql &= " And VPO.VPOTypeID = '36' " & FrontObject.GetMultiSelectionHelp("PD.VendorID", Trim(arrParamString(85)))
            'If Trim(arrParamString(86)) <> "" Then strSql &= FrontObject.GetMultiSelectionHelp("mm.ItemTypeID", Trim(arrParamString(86)))
            'If Trim(arrParamString(87)) <> "" Then strSql &= FrontObject.GetMultiSelectionHelp("mm.CategoryID", Trim(arrParamString(87)))
            'If Trim(arrParamString(88)) <> "" Then strSql &= FrontObject.GetMultiSelectionHelp("GenC.pGenRowID", Trim(arrParamString(88)))
            'If Trim(arrParamString(89)) <> "" Then strSql &= FrontObject.GetMultiSelectionHelp("gdPActivity.pGenRowID", Trim(arrParamString(89)))

            '' == Advance Search End=========================================================By Amit(16 Mar 2015)

            'Paging Area Start==By Amit(14 Mar 2015)
            strSql = " WITH ROW_TABLE AS (" & strSql & ") " & _
               "   SELECT *, (SELECT COUNT(*) FROM ROW_TABLE) As TotalRecords " & _
               "   FROM ROW_TABLE " & _
               "   WHERE RowNumber > " & (intSelectedPage * intPageSize) & " " & _
               "       AND RowNumber <= " & ((intSelectedPage + 1) * intPageSize) & " " & _
               "   ORDER BY RowNumber  "
            'Paging Area End==By Amit(14 Mar 2015)
            ' --------------------------------------------------------

            Dataset = CommonFxn.GetData(strSql)
            FillData = Dataset.Tables(0)
            'strOrderType = FillData.Rows(0).Item("OrderType").ToString()

            ' --- Compute Total Number of Pages Start----------------------By AMIT 14 Mar 2015
            Dim intRemainder As Integer
            intRemainder = 0 : intTotalPages = 1
            If Dataset.Tables.Count > 0 Then If Dataset.Tables(0).Rows.Count > 0 Then intTotalPages = Val(Dataset.Tables(0).Rows(0)("TotalRecords"))
            intTotalPages = System.Math.DivRem(intTotalPages, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' --- Compute Total Number of Pages Start----------------------By AMIT 14 Mar 2015

        End Function

        Public Sub FillGridList()

            If IsNothing(dtHdr) Then Exit Sub
            If dtHdr.Rows.Count < 1 Then Exit Sub

            Dim j As Integer
            Dim strQry, strAnchorInvoiceEntry As String
            Dim blnDelete As Boolean
            '--------------------------------

            blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")

            '----------------------------------------------------------
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            Response.Write("<tr height='26'>")
            Response.Write("<td nowrap align='center' colspan='2' valign='middle' class='silver BorderRightWhite BorderTopSilver Bold XXSmall'>&nbsp;Invoice Detail&nbsp;</td>")
            Response.Write("<td nowrap align='center' colspan='2' valign='middle' class='silver BorderRightWhite BorderTopSilver Bold XXSmall'>&nbsp;Associate Detail&nbsp;</td>")
            'Response.Write("<td nowrap align='center' colspan='1' valign='middle' class='silver BorderRightWhite BorderTopSilver Bold XXSmall'>&nbsp;Po Detail&nbsp;</td>")
            Response.Write("<td nowrap align='center' colspan='6' valign='middle' class='silver BorderRightWhite BorderTopSilver Bold XXSmall'>&nbsp;PO And Item Detail&nbsp;</td>")
            If blnDelete Then Response.Write("<td nowrap align='center' colspan='1' valign='middle' class='silver BorderRightSilver BorderTopSilver Bold XXSmall'>&nbsp;Select&nbsp;</td>")
            Response.Write("</tr>")


            ' ---------------- Heading -----------------------------------------------------------------
            Response.Write("<tr height='26'>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver Bold XXSmall'>&nbsp;Invoice No.&nbsp;</td>")
            ' silver Bold XXSmall BorderLeftWhite
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver Bold XXSmall'>&nbsp;Invoice Date&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver Bold XXSmall'>&nbsp;Order Type&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver Bold XXSmall'>&nbsp;Party Name&nbsp;</td>")

            'Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver Bold XXSmall'>&nbsp;PO No.&nbsp;</td>")
            'silver BorderLeftWhite Bold XXSmall
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver Bold XXSmall'>&nbsp;PO No.&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver Bold XXSmall'>&nbsp;Sr No.&nbsp;</td>")
            'Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver Bold XXSmall'>&nbsp;PO Date&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver Bold XXSmall'>&nbsp;Item Desc.&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver Bold XXSmall'>&nbsp;Invoice Qty.&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver Bold XXSmall'>&nbsp;Price&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver Bold XXSmall'>&nbsp;Total Amount&nbsp;</td>")
            'Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite BorderTopSilver Bold XXSmall'>&nbspDelivery Date&nbsp;</td>")

            If blnDelete Then
                'silver BorderLeftWhite BorderRightWhite Bold XXSmall
                Response.Write("<td align='center' valign='middle' class='silver BorderRightSilver Bold XXSmall'>")
                Response.Write("<br /><input type='checkbox' name='chkAll' id='chkAll' value='1' onclick=SetArrayNValueByID('chkRemove','chk',this.checked,'hdCheckBoxCount',true) />")
                Response.Write("</td>")
            End If
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------

            For j = 0 To dtHdr.Rows.Count - 1
                strOrderType = Trim(dtHdr.Rows(j).Item("OrderType")).ToString()
                If strOrderType = "01" Or strOrderType = "11" Or strOrderType = "31" Or strOrderType = "36" Then
                    strQry = " Select Distinct ISNULL(InvPODtl.pRowID, '') As pRowID, InvPODtl.InvoiceHdrID, " & _
                            " ISNULL(VPO.IIVPONo,'') As IIVPONo, ISNULL(MM.ItemNo,'') As ItemNo, ISNULL(MM.ItemDescr,'') As ItemDescr, " & _
                            " ISNULL(InvPODtl.InvoiceQty,'') As InvoiceQty, ISNULL(InvPODtl.InvoicePrice,'') As InvoicePrice, " & _
                            " ISNULL(InvPODtl.TotalAmt,'') As TotalAmt, ISNULL(InvPODtl.PurchaseOrderNo,'') As PurchaseOrderNo, ISNULL(InvPODtl.ItemDescr,'') As GItemDescr, " & _
                            " ISNULL(InvPODtl.OrderQty,'') As OrderQty, ISNULL(InvPODtl.ItemPrice,'') As ItemPrice " & _
                            " From VPOInvoicePODtl InvPODtl " & _
                            " Left Join VPOHDR VPO on VPO.pRowID = InvPODtl.VPOHdrID "
                    strQry &= IIf(strOrderType = "31" Or strOrderType = "36", " Left Join VPOOutputMaterialDtl OutDtl On OutDtl.pRowID = Isnull(InvPODtl.VPOItemProcessID,'') ", " Left Join VPOItemDtl ItmDtl On ItmDtl.pRowID = InvPoDtl.VPOItemDtlID ")
                    strQry &= IIf(strOrderType = "31" Or strOrderType = "36", " Left Join ItemMst MM On MM.pRowID = InvPoDtl.ItemID ", "Left Join vwMaterialMst MM On MM.pRowID = InvPoDtl.ItemID ")
                    strQry &= IIf(strOrderType = "31" Or strOrderType = "36", " Inner Join ChallanPODtl CPODtl On CPODtl.VPOInputItemDtlID = InvPODtl.VPOItemProcessID  ", "Inner Join ChallanPODtl CPODtl On CPODtl.VPOItemDtlID = ItmDtl.pRowID ") & _
                             " Inner Join ChallanDtl CDtl On CDtl.pRowID = CPODtl.ChallanDtlID " & _
                             " Inner Join ChallanHdr CHdr On CHdr.pRowID = CDtl.ChallanHdrID " & _
                            " Where InvPODtl.InvoiceHdrID = '" & dtHdr.Rows(j).Item("pRowID") & "' "
                ElseIf strOrderType = "" Then
                    strQry = " Select Distinct ISNULL(InvPODtl.pRowID, '') As pRowID, InvPODtl.InvoiceHdrID, " & _
                            " ISNULL(VPO.IIVPONo,'') As IIVPONo, ISNULL(MM.ItemNo,'') As ItemNo, ISNULL(MM.ItemDescr,'') As ItemDescr, " & _
                            " ISNULL(InvPODtl.InvoiceQty,'') As InvoiceQty, ISNULL(InvPODtl.InvoicePrice,'') As InvoicePrice, " & _
                            " ISNULL(InvPODtl.TotalAmt,'') As TotalAmt, ISNULL(InvPODtl.PurchaseOrderNo,'') As PurchaseOrderNo, ISNULL(InvPODtl.ItemDescr,'') As GItemDescr, " & _
                            " ISNULL(InvPODtl.OrderQty,'') As OrderQty, ISNULL(InvPODtl.ItemPrice,'') As ItemPrice " & _
                            " From VPOInvoicePODtl InvPODtl " & _
                            " Left Join VPOHDR VPO on VPO.pRowID = InvPODtl.VPOHdrID " & _
                            " Left Join VPOItemDtl ItmDtl On ItmDtl.pRowID = InvPoDtl.VPOItemDtlID " & _
                            " Left Join vwMaterialMst MM On MM.pRowID = InvPoDtl.ItemID " & _
                            " Where InvPODtl.InvoiceHdrID = '" & dtHdr.Rows(j).Item("pRowID") & "' "
                Else
                    strQry = "Select Distinct ISNULL(InvPODtl.pRowID, '') As pRowID, InvPODtl.InvoiceHdrID,  " & _
                            " ISNULL(CHdr.ChallanNo,'') As IIVPONo, ISNULL(IM.ItemNo,'') As ItemNo, ISNULL(IM.ItemDescr,'') As ItemDescr,  " & _
                            " ISNULL(InvPODtl.InvoiceQty,'') As InvoiceQty, ISNULL(InvPODtl.InvoicePrice,'') As InvoicePrice,  " & _
                            " ISNULL(InvPODtl.TotalAmt,'') As TotalAmt, ISNULL(InvPODtl.PurchaseOrderNo,'') As PurchaseOrderNo, ISNULL(InvPODtl.ItemDescr,'') As GItemDescr, " & _
                            " ISNULL(InvPODtl.OrderQty,'') As OrderQty, ISNULL(InvPODtl.ItemPrice,'') As ItemPrice " & _
                            " From VPOInvoicePODtl InvPODtl " & _
                            " Left Join ChallanHdr CHdr on CHdr.pRowID = InvPODtl.VPOHdrID  " & _
                            " Left Join ItemMst IM On IM.pRowID = InvPODtl.ItemID" & _
                            " Where InvPODtl.InvoiceHdrID = '" & dtHdr.Rows(j).Item("pRowID") & "' "
                End If
                Dataset = CommonFxn.GetData(strQry)
                dtDtlHdr = Dataset.Tables(0)

                strAnchorInvoiceEntry = ""
                If blnView Then
                    If strOrderType = "" Then
                        strAnchorInvoiceEntry = "javascript:jsInvoiceCallForm(" & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & Chr(34) & "," & Chr(34) & "GeneralInvoiceEntry" & Chr(34) & "," & Chr(34) & "301035000" & Chr(34) & ",1," & Chr(34) & Trim(dtHdr.Rows(j).Item("pRowID")) & Chr(34) & ")"
                    Else
                        strAnchorInvoiceEntry = "javascript:jsInvoiceCallForm(" & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & Chr(34) & "," & Chr(34) & "NewInvoiceEntry" & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & "," & Chr(34) & Trim(dtHdr.Rows(j).Item("OrderType")) & Chr(34) & "," & Chr(34) & Trim(dtHdr.Rows(j).Item("pRowID")) & Chr(34) & ")"
                    End If
                End If
                Response.Write("<tr height='26'>")

                ' Inv No
                Response.Write("<td style='word-wrap: break-word' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorInvoiceEntry & "'>" & Trim(dtHdr.Rows(j).Item("InvoiceNo")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Inv Date 
                Response.Write("<td style='word-wrap: break-word' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'>")
                If Not IsDBNull(dtHdr.Rows(j).Item("InvoiceDate")) Then
                    Response.Write("<a class='questions'  href='" & strAnchorInvoiceEntry & "'>" & Format(dtHdr.Rows(j).Item("InvoiceDate"), "MMM/d/yyyy") & "</a>")
                End If
                Response.Write("&nbsp;</td>")

                ' Associate Type
                Response.Write("<td style='word-wrap: break-word' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorInvoiceEntry & "'>" & Trim(dtHdr.Rows(j).Item("AssoTypeName")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Associate Name
                Response.Write("<td style='word-wrap: break-word' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorInvoiceEntry & "'>" & Trim(dtHdr.Rows(j).Item("AssociateName")) & "</a>")
                Response.Write("&nbsp;</td>")

                'Po And Item Detial

                Dim chkCreate As Integer = 0
                Fill_ItemDetails(Trim(dtHdr.Rows(j).Item("pRowID")), chkCreate, dtDtlHdr, dtHdr.Rows(j).Item("pRowID"), j)
                'Po And Item Detial

                If blnDelete Then
                    If chkCreate < 1 Then
                        Response.Write("<td valign='top' align='center' class='BorderLeft BorderTopSilver XXSmall'>&nbsp;")
                        Response.Write("<input type='checkbox' id='chkRemove_" & j & "' name='chkRemove_" & j & "' value='" & dtHdr.Rows(j).Item("pRowID") & "' />")
                        Response.Write("&nbsp;</td>")
                    Else
                        Response.Write("<td style='word-wrap: break-word' align='center' valign='top' class='BorderLeft XXSmall'></td>")
                    End If
                End If

                Response.Write("</tr>")
            Next
            Response.Write("<tr><td align='center' colspan='12' valign='top' class='BorderBottomSilver'></td></tr>")
            Response.Write("</table>")
            Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='" & dtHdr.Rows.Count & "' />")

            '===================================Footer=============================================
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            Response.Write("<tr>")
            Response.Write("<td nowrap align='left' class='questext2' >")

            Response.Write("&nbsp;<img alt='Open' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.OpenBlue) & "' />&nbsp;Open;&nbsp;")
            Response.Write("&nbsp;<img alt='Ready' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.Ready) & "' />&nbsp;Ready;&nbsp;")
            Response.Write("&nbsp;<img alt='Loaded' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.LoadedIcon) & "' />&nbsp;Loaded;&nbsp;")
            Response.Write("&nbsp;<img alt='Sailed-out' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.SailedIcon) & "' />&nbsp;Sailed-out;&nbsp;")
            Response.Write("&nbsp;<img alt='Paid' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CloseBlue) & "' />&nbsp;Paid;&nbsp;")

            Response.Write("&nbsp;<img alt='Cancel' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CrossBlue) & "' />&nbsp;Cancel;&nbsp;")
            Response.Write("&nbsp;<img alt='Overdue' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.HourglassRed) & "' />&nbsp;<span class='ErrorMessage Bold'>Overdue;</span>&nbsp;")
            Response.Write("&nbsp;<img alt='Completed' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptIcon) & "' />&nbsp;Completed;&nbsp;")
            Response.Write("&nbsp;<img alt='Delayed' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptRed) & "' />&nbsp;<span class='ErrorMessage'>Delayed;</span>&nbsp;")

            Response.Write("</td>")
            Response.Write("<td align='right' valign='top' class='questext2'>")
            If blnDelete Then
                Response.Write("<input id='btnRemove' class='InputButtonBorder XXSmall' name='btnRemove' value='Remove' style='width: 60px; height: 20px' type='button' onclick='javascript:BulkAction()'; />")
            End If

            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            Response.Write("</table>")
            '======================================================================================

            Dim sbScript As New System.Text.StringBuilder
            sbScript.Append("<script type='text/javascript' language='javascript'>" & vbNewLine)
            sbScript.Append("</script>" & vbNewLine)
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@FillGrid_JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
            '======================================================================================
        End Sub

        Private Sub Fill_ItemDetails(ByVal spRowID As String, ByRef iChkBox As Integer, ByRef dt As DataTable, ByVal Value As String, ByVal iRowIndex As Integer)
            Dim dRow_Output As DataRow()
            Dim sPONo As String
            Dim blnPOFlag As Boolean
            dRow_Output = dtDtlHdr.Select(" InvoiceHdrID='" & spRowID & "' ")
            If dRow_Output.Length < 1 Then
                Response.Write("<td style='word-wrap: break-word' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'></td>")
                Response.Write("<td colspan='1' style='word-wrap: break-word' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'></td>")
                Response.Write("<td colspan='1' style='word-wrap: break-word' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'></td>")
                Response.Write("<td colspan='1' style='word-wrap: break-word' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'></td>")
                Response.Write("<td colspan='1' style='word-wrap: break-word' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'></td>")
                Response.Write("<td colspan='1' style='word-wrap: break-word' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'></td>")
                Exit Sub
            End If
            sPONo = ""
            For D = 0 To dRow_Output.Length - 1
                If strOrderType <> "" Then
                    If sPONo = Trim(dRow_Output(D)("IIVPONO")) Then
                        sPONo = Trim(dRow_Output(D)("IIVPONO"))
                        blnPOFlag = False
                    Else
                        sPONo = Trim(dRow_Output(D)("IIVPONO"))
                        blnPOFlag = True
                    End If
                Else
                    If sPONo = Trim(dRow_Output(D)("PurchaseOrderNo")) Then
                        sPONo = Trim(dRow_Output(D)("PurchaseOrderNo"))
                        blnPOFlag = False
                    Else
                        sPONo = Trim(dRow_Output(D)("PurchaseOrderNo"))
                        blnPOFlag = True
                    End If
                End If

                If D > 0 Then
                    If blnDelete Then
                        If D = 1 Then
                            iChkBox = 1
                            Response.Write("<td valign='top' align='center' class='BorderLeft BorderTopSilver XXSmall'>&nbsp;")
                            Response.Write("<input type='checkbox' id='chkRemove_" & iRowIndex & "' name='chkRemove_" & iRowIndex & "' value='" & Value & "' />")
                            Response.Write("&nbsp;</td>")
                        Else
                            Response.Write("<td style='word-wrap: break-word' align='center' valign='top' class='BorderLeft XXSmall'></td>")
                        End If
                    End If
                    Response.Write("</tr>")
                    Response.Write("<tr height='22px'>")
                    Response.Write("<td colspan='1' style='word-wrap: break-word' align='center' valign='top' class='BorderLeft XXSmall'></td>")
                    Response.Write("<td colspan='1' style='word-wrap: break-word' align='center' valign='top' class='BorderLeft XXSmall'></td>")
                    Response.Write("<td colspan='1' style='word-wrap: break-word' align='center' valign='top' class='BorderLeft XXSmall'></td>")
                    Response.Write("<td colspan='1' style='word-wrap: break-word'  align='center' valign='top' class='BorderLeft XXSmall'></td>")
                End If


                Response.Write("<td style='word-wrap: break-word' align='center' valign='top' class='BorderLeft XXSmall " & IIf(blnPOFlag, "BorderTopSilver", "") & "'>" & IIf(blnPOFlag, sPONo, "") & "</td>")
                Response.Write("<td colspan='1' style='word-wrap: break-word' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'>" & D + 1 & ".</td>")
                If strOrderType <> "" Then
                    Response.Write("<td colspan='1' style='word-wrap: break-word' align='left' valign='top' class='BorderLeft BorderTopSilver XXSmall'>" & Trim(dRow_Output(D)("ItemDescr")) & "</td>")
                Else
                    Response.Write("<td colspan='1' style='word-wrap: break-word' align='left' valign='top' class='BorderLeft BorderTopSilver XXSmall'>" & Trim(dRow_Output(D)("GItemDescr")) & "</td>")
                End If

                If strOrderType <> "" Then
                    Response.Write("<td colspan='1' style='word-wrap: break-word' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'>" & Trim(dRow_Output(D)("InvoiceQty")) & "</td>")
                Else
                    Response.Write("<td colspan='1' style='word-wrap: break-word' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'>" & Trim(dRow_Output(D)("OrderQty")) & "</td>")
                End If

                If strOrderType <> "" Then
                    Response.Write("<td colspan='1' style='word-wrap: break-word' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'>" & Trim(dRow_Output(D)("InvoicePrice")) & "</td>")
                Else
                    Response.Write("<td colspan='1' style='word-wrap: break-word' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'>" & Trim(dRow_Output(D)("ItemPrice")) & "</td>")
                End If

                Response.Write("<td colspan='1' style='word-wrap: break-word' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'>" & Trim(dRow_Output(D)("TotalAmt")) & "</td>")
            Next
        End Sub

#End Region

#Region " Client Side Script"

        Private Sub BuildClientSideScript()
            Dim sbScript As New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            'sbScript.Append("<script type='text/javascript' language='javascript' src='../../../ajax/common.ashx'></script>" & vbNewLine)
            'sbScript.Append("<script type='text/javascript' language='javascript' src='../../../ajax/BuyerEaseBH.VPOInvoiceNAV,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            ' ----------------------------------------------------------------------

            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('VPOInvoiceNAV', VPOInvoiceNAV, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)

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
            sbScript.Append("   } " & vbNewLine)
            sbScript.Append("} " & vbNewLine)
            ' -----------------------------------------------------------------------------

            ' ---- Check, checkbox is selected or not -----------------------------------------------------
            sbScript.Append("function BulkAction() {" & vbNewLine)
            sbScript.Append("   var iLen, str = '';" & vbNewLine)
            sbScript.Append("   iLen = getInteger(GetValueByID('hdCheckBoxCount'));" & vbNewLine)

            sbScript.Append("   for( i = 0; i < iLen; i++) {" & vbNewLine)
            sbScript.Append("       if(GetValueByID('chkRemove_' + i, 'chk')){" & vbNewLine)
            sbScript.Append("           str += (IsBlank(str) ? '' : '~') + GetValueByID('chkRemove_' + i);" & vbNewLine)
            sbScript.Append("       }" & vbNewLine)
            sbScript.Append("   } // for " & vbNewLine)

            sbScript.Append("   if(IsBlank(str)) { " & vbNewLine)
            sbScript.Append("       alert('Please select at least ONE Invoice.'); return; }" & vbNewLine)

            sbScript.Append("   if(!confirm('Are you sure to remove selected Invoice(s) ?')) return;" & vbNewLine)

            sbScript.Append("   SetValueByID('hdChkDelInvoice', '', str);" & vbNewLine)
            sbScript.Append("   SetAttributeByID('" & btnView.ClientID & "', '', 'click', '');" & vbNewLine)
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

#Region "Common Function"

        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub

#End Region

#Region " Delete Invoices "
        Protected Sub btnView_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnView.ServerClick
            Dim i As Int16
            Dim strTemp, arrCheck(), arrChk() As String
            If Trim(Request("hdChkDelInvoice")) = "" Then Exit Sub

            arrCheck = Split(Trim(Request("hdChkDelInvoice")), "~")

            For i = 0 To arrCheck.Length - 1
                arrChk = Split(arrCheck(i), "|")
                strTemp = POFxn.RemoveNewInvoice(arrCheck(i))
                strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") _
                    & IIf(Trim(strTemp) = "", 1, 0) & "`" & FrontObject.removeZeros(arrCheck(i), 3)
            Next
            dtHdr = FillData()
        End Sub
#End Region

    End Class

End Namespace
