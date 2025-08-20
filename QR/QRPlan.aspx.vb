Namespace BuyerEaseBH

    Partial Class QRPlan
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public Dataset As New DataSet
        Public dtDtl, dtItem As DataTable
        Public strOptionID, strStyleID, strParamString, strUserID, strParamText, arrParamString() As String
        Public strRemoveStatus As String
        Public intDtFormat, intPageSize, intMode, intQRMode, intOpenMode As Integer
        Private intActivityColumns As Integer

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
            intOpenMode = Val(Request("OpenMode"))
            intQRMode = Val(Request("QRMode"))
            strParamString = Trim(Request("ParamInfo"))

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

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
            If Not Page.IsPostBack Then
                btnSearchGo_ServerClick(sender, e)
            End If

            intMode = IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011"), 2, IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001"), 1, 0))

            btnCancel.Attributes.Add("onclick", "return CheckItemSelection('Are you sure to CANCEL the selected PO Nos.') ")
            btnClose.Attributes.Add("onclick", "return CheckItemSelection('Are you sure to CLOSE the selected PO Nos. ')")
            btnRemove.Attributes.Add("onclick", "return CheckItemSelection('Are you sure to DELETE the selected PO No. ')")
            Me.Title = "Quality Inspection"
        End Sub
        Private Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick
            FillPageCombo()
            btnPageGo_ServerClick(sender, e)
        End Sub

#Region " Fill Data "
        Private Sub FillPageCombo()
            Dim intLoop, intCount, intPage, intPageNo As Int16
            Dim strCboText, strCboValue, strKey, strText As String
            Dim dtTemp As DataTable
            Dim litem As ListItem

            strCboValue = "" : strCboText = "" : strText = ""

            dtTemp = FillData()
            cboPage.Items.Clear()
            intPage = 0 : intCount = 0 : intPageNo = 0
            If dtTemp Is Nothing Then Exit Sub

            For intLoop = 0 To dtTemp.Rows.Count - 1
                strKey = dtTemp.Rows(intLoop).Item("pRowID")
                strText = Trim(dtTemp.Rows(intLoop).Item("IIPONo"))

                strCboValue &= IIf(Trim(strCboValue) = "", "", ", ") & "'" & strKey & "'"
                intCount += 1

                If strKey = strStyleID Then
                    intPageNo = intPage
                End If

                If intCount = 1 Then
                    strCboText = (intPage + 1) & " [" & strText & " - "
                End If

                If intCount = intPageSize Then
                    litem = New ListItem()
                    litem.Text = strCboText & strText & " ]"
                    litem.Value = " POHdr.pRowID  in (" & strCboValue & ")"
                    cboPage.Items.Add(litem)
                    intPage = intPage + 1
                    intCount = 0 : strCboValue = ""
                End If
            Next

            If intCount >= 1 Then
                litem = New ListItem()
                litem.Text = strCboText & strText & " ]"
                litem.Value = " POHdr.pRowID  in (" & strCboValue & ")"
                cboPage.Items.Add(litem)
            End If

            If cboPage.Items.Count > 0 Then
                cboPage.SelectedIndex = intPageNo
            End If

            cboPage.Visible = cboPage.Items.Count > 1
            btnPageGo.Visible = cboPage.Items.Count > 1
            btnPageBack.Visible = cboPage.Items.Count > 1 And cboPage.SelectedIndex > 0
            btnPageNext.Visible = cboPage.Items.Count > 1 And cboPage.SelectedIndex < cboPage.Items.Count - 1
        End Sub
        Private Function FillData(Optional ByVal strList As String = "") As DataTable
            Dim strSql, strCommentCountm As String


            strCommentCountm = ""
            ' --- Get Unread Comment Count ----------------------------------------------
            'strCommentCount = " ISNULL((Select Count(Comment.pRowID) From Comment " & _
            '    " Where Comment.ContextType = 51 And Comment.ContextID = POHdr.pRowID " & _
            '    "       And Comment.pRowID Not in (Select Commentlog.CommentHdrID From Commentlog " & _
            '    "           Where Commentlog.CommentHdrID = Comment.pRowID " & _
            '    "           And Commentlog.recUser = '" & CommonFxn.User.ID & "') ),0) "

            ' ---------------------------------------------------------------------------
            strSql = "Select POHdr.pRowID, POHdr.IIPoNo, " & _
                " ISNULL(Cust.DisplayName,'') as Customer, ISNULL(AssoBuy.DisplayName,'') as BuyerDescr, " & _
                " ISNULL(POHdr.BuyerPONo,'') AS BuyerPONo , " & _
                " ISNULL(Ven.DisplayName,'') as Vendor, ISNULL(Mer.DisplayName,'') as Merchendiser, " & _
                " ISNULL(GenC.MainDescr,'') as CurrencyDescr, ISNULL(GenP.MainDescr,'') as PriceTermDescr, " & _
                " ISNULL(GenPay.MainDescr, '') as PaymentDescr, ISNULL(POHdr.ShipmentTerms,'') as ShipmentTerms, " & _
                " ISNULL(GenS.MainDescr,'') as ShipModeDescr, " & _
                " ISNULL(Team.TeamDescr,'') as TeamDescr, " & _
                " ISNULL(umMR.UserName,'') as MR,  POHdr.Status, " & _
                " ISNULL(POHdr.QRID, '') as QRID, ISNULL(umQR.UserName,'') as QR, " & _
                " ISNULL(POHdr.LRID, '') as LRID, ISNULL(POHdr.QPAID, '') as QPAID, " & _
                " ISNULL(um.UserName,'') As recUserName , " & _
                " ISNULL((Select Min(Case UserTeams.UserType When '05' Then '00' Else UserTeams.UserType End) From UserTeams " & _
                "           Where (UserTeams.UserType = '05' " & _
                "               Or UserTeams.SubTeamID in (POHdr.TeamID, POHdr.MRTeam, ISNULL(POHdr.QRID, ''), ISNULL(POHdr.QPAID,''), ISNULL(POHdr.LRID, '')) ) " & _
                "           And UserTeams.UserID = '" & CommonFxn.User.ID & "'),'-1') As TeamMode " & _
                " From POHdr " & _
                " Left Join SubTeamHdr th on th.pRowID = POHdr.MRTeam " & _
                " Left Join UserMaster umMR on umMR.pUserID = th.HeadUserID " & _
                " Left Join subteamHDr SQR on SQR.pRowID = POHdr.QRID " & _
                " Left Join UserMaster umQR on umQR.pUserID = SQR.HeadUserID " & _
                " Inner Join AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
                " Left Join AssoContact AssoBuy On AssoBuy.pRowID = POHdr.BuyerID " & _
                " Inner Join AssoHeader Ven On Ven.pRowID = POHdr.VendorID " & _
                " Left Join AssoContact Mer On Mer.pRowID = POHdr.MerchID " & _
                " Left Join GenMst GenC On GenC.pGenRowID = POHdr.CurrencyID " & _
                " Left Join GenMst GenP On GenP.pGenRowID = POHdr.PriceTermID " & _
                " Left Join GenMst GenPay On GenPay.pGenRowID = POHdr.PaymentID " & _
                " Left Join GenMst GenS On GenS.pGenRowID = POHdr.ShipmentTerms " & _
                " Left Join TeamHdr Team On Team.pRowID = POHdr.TeamID " & _
                " Left Join GenMst Dept On Dept.pGenRowID = POHdr.DeptID " & _
                " Left Join UserMaster um On um.pUserID = POHdr.recUser " & _
                " Where convert(int,ISNULL((Select Top 1 UserType From UserTeams " & _
                "           Where UserTeams.UserID = '" & CommonFxn.User.ID & "' " & _
                "           And UserTeams.SubTeamID in (POHdr.TeamID, POHdr.MRTeam, ISNULL(POHdr.QRID, ''), ISNULL(POHdr.QPAID,''), ISNULL(POHdr.LRID, '')) " & _
                "           Order by UserTeams.UserType),'-1')) >= 0 "

            If strList <> "" Then strSql &= " And " & strList

            ' -- Quick Search ----------------------------------------
            'Search to be Check fOr User PO Wise NT
            If Trim(txtSearch.Value) <> "" Then
                strSql = strSql & " And POHdr.BuyerPONo Like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or POHdr.IIPoNo Like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or POHdr.pRowID Like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or POHdr.pRowID Like '%" & FrontObject.PadZeros(Replace(Trim(txtSearch.Value), "'", "''"), 3) & "%' " & _
                    " Or Cust.DisplayName Like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or Ven.DisplayName Like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or umMR.UserName Like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or umQR.UserName Like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' "
            End If
            ' --------------------------------------------------------

            ' -- Advance Search --------------------------------------
            Select Case Val(arrParamString(21))
                Case 0         ' ConfirmDelDate From POItem
                    If Val(arrParamString(24)) = 1 Then         ' Since
                        strSql &= "And POHdr.pRoWID IN (SELECT pRowID FROM PoItemHDr "
                        strSql &= " WHERE ConfirmDelDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & ") "
                    ElseIf Val(arrParamString(24)) = 2 Then     '    Period
                        strSql &= "And POHdr.pRoWID IN (SELECT pRowID FROM PoItemHDr "
                        strSql &= " WHERE ConfirmDelDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                            "       And DateAdd(d, -1, WHERE ConfirmDelDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & ") "
                    End If
                Case 1          ' Po Date From POHdr
                    If Val(arrParamString(24)) = 1 Then         ' Since
                        strSql &= " And POHdr.ReciptDate >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " "
                    ElseIf Val(arrParamString(24)) = 2 Then     ' Period
                        strSql &= " And POHdr.ReciptDate >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                            "       And DateAdd(d, -1, POHdr.ReciptDate) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                    End If
                Case 2          ' Deliver Date From POItem
                    If Val(arrParamString(24)) = 1 Then         ' Since
                        strSql &= "And POHdr.pRoWID IN (SELECT pRowID FROM PoItemHDr "
                        strSql &= " WHERE DeliveryDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & ") "
                    ElseIf Val(arrParamString(24)) = 2 Then     '    Period
                        strSql &= "And POHdr.pRoWID IN (SELECT pRowID FROM PoItemHDr "
                        strSql &= " WHERE DeliveryDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                            "       And DateAdd(d, -1, WHERE DeliveryDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & ") "
                    End If
                Case 3          ' Extended Date From POItem
                    If Val(arrParamString(24)) = 1 Then         ' Since
                        strSql &= "And POHdr.pRoWID IN (SELECT pRowID FROM PoItemHDr "
                        strSql &= " WHERE ExTendedDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & ") "
                    ElseIf Val(arrParamString(24)) = 2 Then     '    Period
                        strSql &= "And POHdr.pRoWID IN (SELECT pRowID FROM PoItemHDr "
                        strSql &= " WHERE ExTendedDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                            "       And DateAdd(d, -1, WHERE ExTendedDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & ") "
                    End If
                Case 4          ' Ex-Factory Date From POItem
                    If Val(arrParamString(24)) = 1 Then         ' Since
                        strSql &= "And POHdr.pRoWID IN (SELECT pRowID FROM PoItemHDr "
                        strSql &= " WHERE ExFactory >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & ") "
                    ElseIf Val(arrParamString(24)) = 2 Then     '    Period
                        strSql &= "And POHdr.pRoWID IN (SELECT pRowID FROM PoItemHDr "
                        strSql &= " WHERE ExFactory >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                            "       And DateAdd(d, -1, WHERE ExFactory) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & ") "
                    End If
                Case 5          ' PO Closed From POHDr
                    If Val(arrParamString(24)) = 1 Then         ' Since
                        strSql &= " And POHdr.recDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " And POHdr.Status = ''"
                    ElseIf Val(arrParamString(24)) = 2 Then     ' Period
                        strSql &= " And ( (POHdr.recDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                            "       And DateAdd(d, -1, POHdr.recDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & ") " & _
                            "   Or (PODtl.recDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                            "       And DateAdd(d, -1, PODtl.recDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & ") ) And POHdr.Status = ''"
                    End If
                Case 6          ' PO Created From POHDr
                    If Val(arrParamString(24)) = 1 Then         ' Since
                        strSql &= " And POHdr.recAddDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " "
                    ElseIf Val(arrParamString(24)) = 2 Then     ' Period
                        strSql &= " And POHdr.recAddDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                            " And DateAdd(d, -1, POHdr.recAddDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                    End If
                Case 7          ' PO Cancelled From POHDr
                    If Val(arrParamString(24)) = 1 Then         ' Since
                        strSql &= " And POHdr.recDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " And POHdr.Status = '' "
                    ElseIf Val(arrParamString(24)) = 2 Then     ' Period
                        strSql &= " And ( (POHdr.recDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                            "       And DateAdd(d, -1, POHdr.recDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & ") " & _
                            "   Or (PODtl.recDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                            "       And DateAdd(d, -1, PODtl.recDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & ") ) And POHdr.Status = ''"
                    End If
                Case Else       ' ALL
                    ' DO Nothing
            End Select

            'Status
            If Trim(arrParamString(25)) <> "" And arrParamString(25) <> "0" Then
                Select Case Val(arrParamString(25))
                    Case 1        ' Active
                        strSql &= " And POHdr.Status = '00' "
                    Case 2        ' Closed
                        strSql &= " And POHdr.Status = '65' "
                    Case 3        ' Cancelled
                        strSql &= " And POHdr.Status = '50' "
                        'Case 4        ' Shipped
                        '    strSql &= " And POHdr.Status = '00' "
                        'Case 5        ' Delayed
                        '    strSql &= " And POHdr.Status = '00' "
                    Case Else        'All
                End Select
            End If

            If Trim(arrParamString(26)) <> "" And arrParamString(26) <> "0" Then
                Select Case Val(arrParamString(26))
                    Case 1        ' Active
                        strSql &= "And POHdr.pRoWID IN (SELECT pRowID FROM PoItemHDr "
                        strSql &= " Where PoItemHDr.Status = '00')"
                    Case 2        ' Closed
                        strSql &= "And POHdr.pRoWID IN (SELECT pRowID FROM PoItemHDr "
                        strSql &= " Where POHdr.Status = '65')"
                    Case 3        ' Cancelled
                        strSql &= "And POHdr.pRoWID IN (SELECT pRowID FROM PoItemHDr "
                        strSql &= " Where POHdr.Status = '50')"
                        'Case 4        ' T&A Not Gen.
                        '    strSql &= " And POHdr.Status = '00' "
                    Case Else        'All
                End Select
            End If
            'Search
            If Trim(arrParamString(81)) <> "" Then strSql &= " and POHdr.CustomerID  " & IIf(InStr(Trim(LCase(arrParamString(81))), "null") > 0, " is null ", "in(" & Trim(arrParamString(81)) & ")")
            If Trim(arrParamString(82)) <> "" Then strSql &= " and POHdr.DeptID " & IIf(InStr(Trim(LCase(arrParamString(82))), "null") > 0, " is null ", "in(" & Trim(arrParamString(82)) & ")")
            If Trim(arrParamString(83)) <> "" Then strSql &= " and POHdr.BuyerID " & IIf(InStr(Trim(LCase(arrParamString(83))), "null") > 0, " is null ", "in(" & Trim(arrParamString(83)) & ")")
            If Trim(arrParamString(84)) <> "" Then strSql &= " and POHdr.VenDorID " & IIf(InStr(Trim(LCase(arrParamString(84))), "null") > 0, " is null ", "in(" & Trim(arrParamString(84)) & ")")
            If Trim(arrParamString(85)) <> "" Then strSql &= " and POHdr.MerchID " & IIf(InStr(Trim(LCase(arrParamString(85))), "null") > 0, " is null ", "in(" & Trim(arrParamString(85)) & ")")
            If Trim(arrParamString(86)) <> "" Then strSql &= " and POHdr.CurrencyID " & IIf(InStr(Trim(LCase(arrParamString(86))), "null") > 0, " is null ", "in(" & Trim(arrParamString(86)) & ")")
            If Trim(arrParamString(87)) <> "" Then strSql &= " and POHdr.PriceTermID " & IIf(InStr(Trim(LCase(arrParamString(87))), "null") > 0, " is null ", "in(" & Trim(arrParamString(87)) & ")")
            If Trim(arrParamString(88)) <> "" Then strSql &= " and POHdr.PaymentID " & IIf(InStr(Trim(LCase(arrParamString(88))), "null") > 0, " is null ", "in(" & Trim(arrParamString(88)) & ")")
            If Trim(arrParamString(89)) <> "" Then strSql &= " and POHdr.ShipModeID " & IIf(InStr(Trim(LCase(arrParamString(89))), "null") > 0, " is null ", "in(" & Trim(arrParamString(89)) & ")")



            'Search On Combo
            Select Case Val(arrParamString(27))
                Case 0                          'Set Description From Item
                    If Trim(arrParamString(43)) <> "" Then strSql &= " and PoItem.ItemDescr  like '%" & Replace(arrParamString(43), "'", "''") & "%'"
                Case 1                          'Item Description From Item
                    'And POHdr.pRoWID IN (SELECT pRowID  FROM ItemMSt
                    'WHERE ItemMSt.pRowID IN (SELECT pRowID FROM PoItemHdr
                    'WHERE PoItemHdr.ItemID IN (SELECT pRowID FROM POItemDtl
                    '                    WHERE(POItemDtl.POItemHdrID = PoItemHDr.pRowID)
                    'and ItemMSt.ItemDescr like '%Bo%' )))
                    If Trim(arrParamString(43)) <> "" Then strSql &= " and PoItem.ItemDescr   like '%" & Replace(arrParamString(43), "'", "''") & "%'"
                Case 2                         'VendOr Description From Asso
                    If Trim(arrParamString(43)) <> "" Then strSql &= " and Ven.DisplayName    like '%" & Replace(arrParamString(43), "'", "''") & "%'"
                Case 3                          'Customer Description From Asso
                    If Trim(arrParamString(43)) <> "" Then strSql &= " and Cust.DisplayName like '%" & Replace(arrParamString(43), "'", "''") & "%'"
                Case 4                          'Customer Contact Description From Asso Contact
                    If Trim(arrParamString(43)) <> "" Then strSql &= " and AssoBuy.DisplayName like '%" & Replace(arrParamString(43), "'", "''") & "%'"
                Case 5                          'VendOr Contact Description From Asso Contact
                    If Trim(arrParamString(43)) <> "" Then strSql &= " and Mer.DisplayName like '%" & Replace(arrParamString(43), "'", "''") & "%'"
                Case 6                         'Activity Description From Activity
                    If Trim(arrParamString(43)) <> "" Then strSql &= " and Activity like '%" & Replace(arrParamString(43), "'", "''") & "%'"
            End Select


            If Val(arrParamString(33)) = 1 Then
                strSql &= " and POHdr.OrderType = 0 "
            ElseIf Val(arrParamString(33)) = 2 Then
                strSql &= " and POHdr.OrderType = 1  "
            End If

            'If Trim(arrParamString(34)) = "" Or Trim(arrParamString(35)) = "" Or Trim(arrParamString(36)) = "" Or Trim(arrParamString(37)) = "" Or Trim(arrParamString(38)) = "" Then
            '    strSql &= " And recAddUser ='" & Trim(CommonFxn.User.ID) & "'  "
            'Else
            '    If Trim(arrParamString(34)) <> "" Then strSql &= " and POHdr.TeamID = '" & Trim(arrParamString(34)) & "' "
            '    If Trim(arrParamString(35)) <> "" Then strSql &= " and POHdr.MRTeam = '" & Trim(arrParamString(35)) & "'"
            '    If Trim(arrParamString(36)) <> "" Then strSql &= " and POHdr.QRID = '" & Trim(arrParamString(36)) & "'"
            '    If Trim(arrParamString(37)) <> "" Then strSql &= " and POHdr.QPAID = '" & Trim(arrParamString(37)) & "'"
            '    If Trim(arrParamString(38)) <> "" Then strSql &= " and POHdr.LRID = '" & Trim(arrParamString(38)) & "'"
            'End If


            strSql &= "Order By POHdr.pROwID Desc"
            ' --------------------------------------------------------

            Dataset = CommonFxn.GetData(strSql)
            dtDtl = Dataset.Tables(0)

            FillData = dtDtl

        End Function
        Public Sub FillGrid()
            btnRework.Visible = False
            btnCancel.Visible = False
            btnClose.Visible = False
            btnRemove.Visible = False

            If IsNothing(dtDtl) Then Exit Sub
            If dtDtl.Rows.Count < 1 Then Exit Sub

            Dim strSql, strTnAMsg, strAnchorPOEntry, strAnchorPOItem, strPORowID, strSetRowID, strValue, strValue2 As String
            Dim j, intLoop, intAct, intRework As Integer
            Dim blnApprove, blnDelete, blnPORepeat, blnSetRepeat As Boolean
            Dim dtActivity As DataTable

            intActivityColumns = FrontObject.RetrieveInfo("PoTrackingConfig", "RepID = '045' And UserID = '" & CommonFxn.User.ID & "'", "ISNULL(COUNT(*),0)")
            dtActivity = GetActivities()

            blnApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020")
            blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            ' ---------------- Heading -----------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderBottomWhite GroupBorderTop' colspan='5'>PO Details</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderBottomWhite GroupBorderTop' colspan='2'>Team Details</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderBottomWhite GroupBorderTop' colspan='6'>Item Details</td>")
            If intQRMode = 0 Then
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderBottomWhite GroupBorderTop' colspan='4'>Deliveries</td>")
                If blnApprove Or blnDelete Then
                    Response.Write("<TD rowspan=2 valign=middle align=center class='silver Bold XXSmall BorderLeftWhite GroupBorderTop'>Select")
                    Response.Write("<br /><input type='checkbox' name='chkAll' id='chkAll' value='1' onclick='checkAll(document.Form1.chkRemAdd, this.checked)'>")
                    Response.Write("</TD>")
                End If
            ElseIf dtActivity.Rows.Count > 0 Then
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderBottomWhite GroupBorderTop' colspan='" & dtActivity.Rows.Count & "'>")
                Response.Write("<a class='AncHomePage' href='javascript:AddActivity()'>&nbsp;T &amp; A&nbsp;</a>")
                Response.Write("</td>")
            End If
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>PO No.</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Temp PO#</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Customer</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Vendor</td>")

            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>MR</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>QR</td>")

            Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>&nbsp;</td>")
            Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Set<br />Code</td>")
            Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Item<br />Code</td>")
            Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Particulars</td>")
            Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Quantity<br />per Set</td>")
            Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Quantity<br />Ordered</td>")
            If intQRMode = 0 Then
                Response.Write("<td align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Ship<br />Via</td>")
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Delivery</td>")
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Ex-Factory</td>")
                Response.Write("<td align='center' valign='middle' class='silver Bold XXSmall'>T &amp; A</td>")
            ElseIf dtActivity.Rows.Count > 0 Then
                For intAct = 0 To dtActivity.Rows.Count - 1
                    Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>" & dtActivity.Rows(intAct).Item("ActivityDescr") & "</td>")
                Next
            End If
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------

            '----------------------------- Columns Value -----------------------------------------------
            strPORowID = ""
            For j = 0 To dtDtl.Rows.Count - 1
                strSql = "Select ISNULL(Hdr.pRowID,'') as pRowID, POHdr.pRowID AS POID, ISNULL(Hdr.ItemID,'') as SetItemID, " & _
                      " ISNULL(Hdr.ItemSet,'') As ItemSet, ISNULL(Hdr.Qty,0) As Qty, " & _
                      " Hdr.DeliveryDt, Hdr.ConfirmDelDt, Hdr.ExFactory, " & _
                      " ISNULL(gd.MainDescr, '') ShipVia, 0 as RemoveFlag, ISNULL(Itm.ItemNo, '') as SetItemNo, " & _
                      " ISNULL(Itm.ProdID, '') as ProdID, ISNULL(Itm.TnAID, '') as SetTnaID, " & _
                      " ISNULL(Dtl.pRowID,'') as DtlRowID, ISNULL(Dtl.ItemID,'') as SubItemID,  " & _
                      " ISNULL(Dtl.QtySet,0) as QtySet, ISNULL(DtlItm.ItemNo,'') As ItemNo, " & _
                      " ISNULL(Itm.ProdID, '') as ProdID, ISNULL(DtlItm.TnAID, '') as TnaID, " & _
                      " ISNULL(Dtl.QCQty, 0) as QCQty, Dtl.StartDt, Dtl.EndDt, ISNULL(Hdr.Status,0) as Status, " & _
                      " ISNULL(DtlItm.ItemDescr,'') As Particulars " & _
                      " From POHdr " & _
                      " Left Join POItemHdr Hdr on Hdr.POID = POHdr.pRowID " & _
                      " Left Join ItemMst Itm On Itm.pRowID = Hdr.ItemID  " & _
                      " Left Join POItemDtl Dtl  On Dtl.POItemHdrID = Hdr.pRowID " & _
                      " Left Join ItemMst DtlItm On DtlItm.pRowID = Dtl.ItemID  " & _
                      " Left join gdProduct gdProduct On gdProduct.pGenRowID = Itm.ProdID " & _
                      " Left join GenMst gd On gd.pGenRowID = Hdr.ShipModeID " & _
                      " Left join GenMst gdUnitID On gdUnitID.pGenRowID = Hdr.UnitID  " & _
                      " Where POHdr.pRowID = '" & dtDtl.Rows(j).Item("pRowID") & "' " & _
                      " Order By Hdr.pRowID "
                Dataset = CommonFxn.GetData(strSql)
                dtItem = Dataset.Tables(0)

                strSetRowID = ""
                For intLoop = 0 To dtItem.Rows.Count - 1
                    blnPORepeat = dtDtl.Rows(j).Item("pRowID") = Trim(strPORowID)
                    blnSetRepeat = dtItem.Rows(intLoop).Item("pRowID") = Trim(strSetRowID)
                    strAnchorPOEntry = "javascript:CallForm(" & Chr(34) & "BPO" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," & Chr(34) & Chr(34) & ")"
                    If Trim(dtItem.Rows(intLoop).Item("pRowID")) = "" Then
                        strAnchorPOItem = strAnchorPOEntry
                    Else
                        strAnchorPOItem = "javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," & Chr(34) & dtItem.Rows(intLoop).Item("pRowID") & Chr(34) & ")"
                    End If

                    Response.Write("<tr>")

                    ' Icon
                    Response.Write("<td align='center' valign='top' class='BorderLeft BorderRight" & IIf(blnPORepeat, "", " GroupBorderTop") & " XXSmall'>")
                    If Not blnPORepeat Then
                        strValue = FrontObject.PurchaseOrderStatus(Val(dtDtl.Rows(j).Item("ItemStatus")), BuyerEaseBH.FrontCommon.StatusType.Icon)
                        strValue2 = FrontObject.PurchaseOrderStatus(Val(dtDtl.Rows(j).Item("ItemStatus")), BuyerEaseBH.FrontCommon.StatusType.Caption)
                        Response.Write("&nbsp;<img src='" & strValue & "' title='" & strValue & "' alt='" & strValue & "' />&nbsp;")
                    End If
                    Response.Write("&nbsp;</td>")

                    ' BuyerPONo
                    Response.Write("<td align='center' valign='top' class='BorderRight" & IIf(blnPORepeat, "", " GroupBorderTop") & " XXSmall'>")
                    If Not blnPORepeat Then Response.Write("<a class='AncHomePage'  href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("BuyerPONo")) & "</a>")
                    Response.Write("&nbsp;</td>")

                    ' IIPO No
                    Response.Write("<td align='center' valign='top' class='BorderRight" & IIf(blnPORepeat, "", " GroupBorderTop") & " XXSmall'>")
                    If Not blnPORepeat Then Response.Write("<a class='AncHomePage'  href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("IIPoNo")) & "</a>")
                    Response.Write("&nbsp;</td>")

                    ' Customer
                    Response.Write("<td align='center' valign='top' class='BorderRight" & IIf(blnPORepeat, "", " GroupBorderTop") & " XXSmall'>")
                    If Not blnPORepeat Then Response.Write("<a class='AncHomePage'  href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("Customer")) & "</a>")
                    Response.Write("&nbsp;</td>")

                    ' Vendor
                    Response.Write("<td align='center' valign='top' class='BorderRight" & IIf(blnPORepeat, "", " GroupBorderTop") & " XXSmall'>")
                    If Not blnPORepeat Then Response.Write("<a class='AncHomePage'  href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("Vendor")) & "</a>")
                    Response.Write("&nbsp;</td>")

                    ' Team MR
                    Response.Write("<td align='center' valign='top' class='BorderRight" & IIf(blnPORepeat, "", " GroupBorderTop") & " XXSmall'>")
                    If Not blnPORepeat Then Response.Write("<a class='AncHomePage'  href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("MR")) & "</a>")
                    Response.Write("&nbsp;</td>")

                    ' Team QR
                    Response.Write("<td align='center' valign='top' class='BorderRight" & IIf(blnPORepeat, "", " GroupBorderTop") & " XXSmall'>")
                    If Not blnPORepeat Then Response.Write("<a class='AncHomePage'  href='" & strAnchorPOEntry & "'>" & Trim(dtDtl.Rows(j).Item("QR")) & "</a>")
                    Response.Write("&nbsp;</td>")


                    ' Icon
                    Response.Write("<td align='center' valign='top' class='BorderRight" & IIf(blnSetRepeat, "", IIf(blnPORepeat, " BorderTop", " GroupBorderTop")) & " XXSmall'>")
                    If Not blnPORepeat Then
                        strValue = FrontObject.PurchaseOrderStatus(Val(dtDtl.Rows(j).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Icon)
                        strValue2 = FrontObject.PurchaseOrderStatus(Val(dtDtl.Rows(j).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Caption)
                        Response.Write("&nbsp;<img src='" & strValue & "' title='" & strValue & "' alt='" & strValue & "' />&nbsp;")
                    End If
                    Response.Write("&nbsp;</td>")

                    ' Item Sets
                    Response.Write("<td align=Left valign=top class='BorderRight " & IIf(blnSetRepeat, "", IIf(blnPORepeat, " BorderTop", " GroupBorderTop")) & "'>")
                    If Not blnSetRepeat Then
                        Response.Write("<a class='AncHomePage'  href='" & strAnchorPOItem & "'>")
                        If Trim(dtItem.Rows(intLoop).Item("SetItemID")) = "" Then
                            Response.Write(Trim(dtItem.Rows(intLoop).Item("ItemSet")))
                        Else
                            Response.Write(FrontObject.removeZeros(dtItem.Rows(intLoop).Item("SetItemNo"), 2))
                        End If
                        Response.Write("</a>")
                    End If
                    Response.Write("&nbsp;</td>")

                    ' Item Code
                    Response.Write("<td align=Left valign=top class='BorderRight " & IIf(blnPORepeat, " BorderTop", " GroupBorderTop") & "'>")
                    If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                        Response.Write("<a class='AncHomePage'  href='" & strAnchorPOItem & "'>" & Trim(dtItem.Rows(intLoop).Item("ItemNo")) & "</a>")
                    Else
                        Response.Write("<a class='AncHomePage'  href='" & strAnchorPOItem & "'>" & FrontObject.removeZeros(dtItem.Rows(intLoop).Item("ItemNo")) & "</a>")
                    End If
                    Response.Write("&nbsp;</td>")

                    ' Patrticulars
                    Response.Write("<td align=Left valign=top class='BorderRight " & IIf(blnPORepeat, " BorderTop", " GroupBorderTop") & "' >")
                    Response.Write("<a class='AncHomePage'  href='" & strAnchorPOItem & "'>" & Trim(dtItem.Rows(intLoop).Item("Particulars")) & "</a>")
                    Response.Write("&nbsp;</td>")

                    ' Set Qty
                    Response.Write("<td align=right valign=top class='BorderRight " & IIf(blnPORepeat, " BorderTop", " GroupBorderTop") & "' >&nbsp;")
                    Response.Write("<a class='AncHomePage'  href='" & strAnchorPOItem & "'>" & Format(dtItem.Rows(intLoop).Item("QtySet"), "##,###.##") & "</a>")
                    Response.Write("</td>")

                    ' Qty
                    Response.Write("<td align=right valign=top class='BorderRight " & IIf(blnSetRepeat, "", IIf(blnPORepeat, " BorderTop", " GroupBorderTop")) & "'>&nbsp;")
                    If Not blnSetRepeat Then Response.Write("<a class='AncHomePage'  href='" & strAnchorPOItem & "'>" & Format(dtItem.Rows(intLoop).Item("Qty"), "##,###.##") & "</a>")
                    Response.Write("</td>")

                    If intQRMode = 0 Then
                        ' ShipVia
                        Response.Write("<td align=Left valign=top class='BorderRight " & IIf(blnSetRepeat, "", IIf(blnPORepeat, " BorderTop", " GroupBorderTop")) & "'>")
                        If Not blnSetRepeat Then Response.Write("<a class='AncHomePage'  href='" & strAnchorPOItem & "'>" & Trim(dtItem.Rows(intLoop).Item("Shipvia")) & "</a>")
                        Response.Write("&nbsp;</td>")


                        ' Delivery 
                        Response.Write("<td align=Left valign=top class='BorderRight " & IIf(blnSetRepeat, "", IIf(blnPORepeat, " BorderTop", " GroupBorderTop")) & "'>")
                        If Not blnSetRepeat And Not IsDBNull(dtItem.Rows(intLoop).Item("DeliveryDt")) Then
                            Response.Write("<a class='AncHomePage'  href='" & strAnchorPOItem & "'>" & Format(dtItem.Rows(intLoop).Item("DeliveryDt"), "MMM/d/yyyy") & "</a>")
                        End If
                        Response.Write("&nbsp;</td>")

                        ' Ex-Factory
                        Response.Write("<td align=Left valign=top class='BorderRight " & IIf(blnSetRepeat, "", IIf(blnPORepeat, " BorderTop", " GroupBorderTop")) & "'>")
                        If Not blnSetRepeat And Not IsDBNull(dtItem.Rows(intLoop).Item("ExFactory")) Then
                            Response.Write("<a class='AncHomePage'  href='" & strAnchorPOItem & "'>" & Format(dtItem.Rows(intLoop).Item("ExFactory"), "MMM/d/yyyy") & "</a>")
                        End If
                        Response.Write("&nbsp;</td>")

                        Response.Write("<td align=Left valign=top class='BorderRight" & IIf(blnPORepeat, " BorderTop", " GroupBorderTop") & "' >")
                        strTnAMsg = ""
                        If Trim(dtDtl.Rows(j).Item("QRID")) = "" Or Trim(dtDtl.Rows(j).Item("LRID")) = "" Or Trim(dtDtl.Rows(j).Item("QPAID")) = "" Or IsDBNull(dtItem.Rows(intLoop).Item("ExFactory")) Then
                            If Trim(dtDtl.Rows(j).Item("QRID")) = "" Then strTnAMsg &= IIf(Trim(strTnAMsg) = "", "", ", ") & "QR"
                            If Trim(dtDtl.Rows(j).Item("LRID")) = "" Then strTnAMsg &= IIf(Trim(strTnAMsg) = "", "", ", ") & "LR"
                            If Trim(dtDtl.Rows(j).Item("QPAID")) = "" Then strTnAMsg &= IIf(Trim(strTnAMsg) = "", "", ", ") & "QPA"
                            If IsDBNull(dtItem.Rows(intLoop).Item("ExFactory")) Then strTnAMsg &= IIf(Trim(strTnAMsg) = "", "", ", ") & "Ex-Factory"
                            strTnAMsg &= " missing"
                        ElseIf Trim(dtItem.Rows(intLoop).Item("TnAID")) = "" Then
                            strTnAMsg = "Production Route missing"
                        End If
                        If Trim(strTnAMsg) <> "" Then
                            Response.Write("<a class='ErrorMessage XXSmall' href='" & strAnchorPOItem & "'>" & Trim(strTnAMsg) & "</a>&nbsp;")
                        ElseIf IsDBNull(dtItem.Rows(intLoop).Item("EndDt")) Then
                            Response.Write("<a class='ErrorMessage XXSmall' href='javascript:CallForm(" & Chr(34) & "TNA" & Chr(34) & ", " & Chr(34) & dtItem.Rows(intLoop).Item("DtlRowID") & Chr(34) & ")'>Generate</a>&nbsp;")
                        ElseIf Not IsDBNull(dtItem.Rows(intLoop).Item("EndDt")) Then
                            Response.Write("<a class='AncHomePage XXSmall' href='javascript:CallForm(" & Chr(34) & "CAL" & Chr(34) & ", " & Chr(34) & dtItem.Rows(intLoop).Item("DtlRowID") & Chr(34) & ")'>" & Format(dtItem.Rows(intLoop).Item("EndDt"), "MMM/d/yyyy") & "</a>&nbsp;")
                        Else
                            Response.Write("&nbsp;")
                        End If
                        Response.Write("&nbsp;</td>")

                        ' Remove Checkbox
                        If (blnApprove Or blnDelete) Then
                            Response.Write("<td align='center' valign='top' class='BorderRight" & IIf(blnPORepeat, "", " GroupBorderTop") & " XXSmall'>")
                            If Not blnPORepeat And InStr("--00--01--", dtDtl.Rows(j).Item("TeamMode")) > 0 Then Response.Write("<input type=checkbox id=chkRemAdd name=chkRemAdd value='" & dtDtl.Rows(j).Item("pRowID") & "'>")
                            Response.Write("&nbsp;</td>")
                        End If
                    Else
                        dtActivity = GetActivities(dtItem.Rows(intLoop).Item("DtlRowID"))

                        For intAct = 0 To dtActivity.Rows.Count - 1
                            Response.Write("<td align=Left valign=top class='BorderRight " & IIf(blnPORepeat, " BorderTop", " GroupBorderTop") & "' >")
                            If Not IsDBNull(dtActivity.Rows(intAct).Item("ActualDt")) Then
                                Response.Write("<a class='" & IIf(CommonFxn.DateCheck.GetDatesDifference(dtActivity.Rows(intAct).Item("EstimatedDt"), dtActivity.Rows(intAct).Item("ActualDt")) >= 0, "AncHomePage", "ErrorMessage") & "' href='javascript:CallForm(" & Chr(34) & "CAL" & Chr(34) & ", " & Chr(34) & dtItem.Rows(intLoop).Item("DtlRowID") & Chr(34) & ")'>")
                                Response.Write("&nbsp;<img src='" & FrontObject.GetIcon(IIf(CommonFxn.DateCheck.GetDatesDifference(dtActivity.Rows(intAct).Item("EstimatedDt"), dtActivity.Rows(intAct).Item("ActualDt")) >= 0, BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptIcon, BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptRed)) & "' />")
                                Response.Write(Format(dtActivity.Rows(intAct).Item("ActualDt"), "MMM/d/yyyy") & "</a>")
                            ElseIf Not IsDBNull(dtActivity.Rows(intAct).Item("EstimatedDt")) Then
                                Response.Write("<a class='" & IIf(CommonFxn.DateCheck.GetDatesDifference(dtActivity.Rows(intAct).Item("EstimatedDt"), Now) >= 0, "AncHomePage", "ErrorMessage Bold") & "' href='javascript:CallForm(" & Chr(34) & "CAL" & Chr(34) & ", " & Chr(34) & dtItem.Rows(intLoop).Item("DtlRowID") & Chr(34) & ")'>")
                                Response.Write("&nbsp;<img src='" & FrontObject.GetIcon(IIf(CommonFxn.DateCheck.GetDatesDifference(dtActivity.Rows(intAct).Item("EstimatedDt"), Now) >= 0, BuyerEaseBH.FrontCommon.IconInfoTypeEnum.Hourglass, BuyerEaseBH.FrontCommon.IconInfoTypeEnum.HourglassRed)) & "' />")
                                Response.Write(Format(dtActivity.Rows(intAct).Item("EstimatedDt"), "MMM/d/yyyy") & "</a>")
                            Else
                                'Response.Write("<a class='questions' href='" & strAnchorPOItem & "'>N. A.</a>")
                            End If
                            Response.Write("&nbsp;</td>")
                        Next
                    End If

                    Response.Write("</tr>")

                    strSetRowID = Trim(dtItem.Rows(intLoop).Item("pRowID"))
                    strPORowID = Trim(dtDtl.Rows(j).Item("pRowID"))
                    If InStr("--50--65--", dtDtl.Rows(j).Item("Status")) > 0 Then intRework += 1
                Next
            Next

            Response.Write("<tr><td class='FourPX GroupBorderTop' colspan='" & 13 + IIf(intQRMode = 0, 5, dtActivity.Rows.Count) & "'>&nbsp;</td></tr>")
            Response.Write("</table>")

            btnRework.Visible = intRework > 0 And blnApprove And intQRMode = 0
            btnCancel.Visible = blnApprove And intQRMode = 0
            btnClose.Visible = blnApprove And intQRMode = 0
            btnRemove.Visible = blnDelete And intQRMode = 0
        End Sub
        Private Function GetActivities(Optional ByVal strPOItemDtlRowID As String = "") As DataTable
            Dim strSql As String

            If intActivityColumns > 0 Then
                strSql = "Select GenMst.pGenRowID As ActivityID, GenMst.MainDescr As ActivityDescr, " & _
                    " POTnA.EstimatedDt, POTnA.ActualDt " & _
                    " From GenMst " & _
                    " Inner Join PoTrackingConfig Conf on Conf.RepID = '045' And Conf.ColumnNo = GenMst.pGenRowID " & _
                    "           And Conf.UserID = '" & CommonFxn.User.ID & "' " & _
                    " Left Join POTnA on POTnA.ActivityID = GenMst.pGenRowID " & _
                    "           And POTnA.POItemDtlRowID = '" & IIf(Trim(strPOItemDtlRowID) = "", "##NONE##", strPOItemDtlRowID) & "' " & _
                    " Where GenMst.GenID = '045' " & _
                    " Order by Conf.SeqNO, GenMst.pGenRowID "
            Else
                strSql = "Select GenMst.pGenRowID As ActivityID, GenMst.MainDescr As ActivityDescr, " & _
                    " POTnA.EstimatedDt, POTnA.ActualDt " & _
                    " From GenMst " & _
                    " Left Join POTnA on POTnA.ActivityID = GenMst.pGenRowID " & _
                    "           And POTnA.POItemDtlRowID = '" & IIf(Trim(strPOItemDtlRowID) = "", "##NONE##", strPOItemDtlRowID) & "' " & _
                    " Where GenMst.GenID = '045' And GenMst.pGenRowID Like 'SYS%' " & _
                    " Order by GenMst.pGenRowID "
            End If
            Dataset = CommonFxn.GetData(strSql)
            Return Dataset.Tables(0)
        End Function
#End Region

#Region " Page Combo "
        Private Sub btnPageGo_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnPageGo.ServerClick
            btnPageBack.Visible = cboPage.SelectedIndex > 0
            btnPageNext.Visible = cboPage.SelectedIndex < cboPage.Items.Count - 1
            If cboPage.Items.Count > 0 Then
                dtDtl = FillData(cboPage.SelectedValue)
            Else
                dtDtl = FillData()
            End If
        End Sub
        Private Sub btnPageNext_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnPageNext.ServerClick
            If cboPage.SelectedIndex < cboPage.Items.Count - 1 Then
                cboPage.SelectedIndex = cboPage.SelectedIndex + 1
            End If
            btnPageGo_ServerClick(sender, e)
        End Sub
        Private Sub btnPageBack_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnPageBack.ServerClick
            If cboPage.SelectedIndex > 0 Then
                cboPage.SelectedIndex = cboPage.SelectedIndex - 1
            End If
            btnPageGo_ServerClick(sender, e)
        End Sub
#End Region

#Region " Navigation Column "
        '' --- Get Unread Comment Count ----------------------------------------------
        '    strCommentCount = " ISNULL((Select Count(Comment.pRowID) From Comment " & _
        '        " Where Comment.ContextType = 51 And Comment.ContextID = POHdr.pRowID " & _
        '        "       And Comment.pRowID Not in (Select Commentlog.CommentHdrID From Commentlog " & _
        '        "           Where Commentlog.CommentHdrID = Comment.pRowID " & _
        '        "           And Commentlog.recUser = '" & CommonFxn.User.ID & "') ),0) "
        '' ---------------------------------------------------------------------------
        '    strSql = "Select POHdr.pRowID, POHdr.IIPoNo, POHdr.ReciptDate, POHdr.OrderType, " & _
        '        " ISNULL(Cust.DisplayName,'') as Customer, ISNULL(Dept.MainDescr,'') as Department, " & _
        '        " ISNULL(POHdr.BuyerID,'') as BuyerID, ISNULL(AssoBuy.DisplayName,'') as BuyerDescr, " & _
        '        " ISNULL(POHdr.BuyerPONo,'') AS BuyerPONo , POHdr.BuyerPODt, POHdr.CancelDt,  " & _
        '        " ISNULL(Ven.DisplayName,'') as Vendor, ISNULL(Mer.DisplayName,'') as Merchendiser, POHdr.ExFactory,  " & _
        '        " ISNULL(POHdr.CurrencyID,'') as CurrencyID,  " & _
        '        " ISNULL(GenC.MainDescr,'') as CurrencyDescr,  " & _
        '        " ISNULL(POHdr.PriceTermID,'') as PriceTermID, " & _
        '        " ISNULL(GenP.MainDescr,'') as PriceTermDescr,  " & _
        '        " ISNULL(POHdr.PaymentID, '') as PaymentID, " & _
        '        " ISNULL(GenPay.MainDescr, '') as PaymentDescr, " & _
        '        " ISNULL(POHdr.ShipmentTerms,'') as ShipmentTerms, " & _
        '        " ISNULL(GenS.MainDescr,'') as ShipModeDescr, " & _
        '        " ISNULL(POHdr.ShipTo,'') as ShipTo, ISNULL(AssoAddS.DisplayName,'') as ShipToDescr, " & _
        '        " ISNULL(POHdr.BillTo,'') as BillTo,  ISNULL(AssoAddB.DisplayName,'') as BillToDescr, " & _
        '        " ISNULL(POHdr.CorporateAdd ,'') as CorporateAdd, ISNULL(AssoAddC.DisplayName,'') as CorporateAddDescr, " & _
        '        " ISNULL(POHdr.PaddingDays, 0) As PaddingDays,  " & _
        '        " ISNULL(POHdr.TeamID,'') As TeamID, ISNULL(Team.TeamDescr,'') as TeamDescr, " & _
        '        " POHdr.MRTeam, ISNULL(umMR.UserName,'') as MR,  " & _
        '        " ISNULL(POHdr.LRID, '') as LRID, ISNULL(umLR.UserName,'') as LR,  " & _
        '        " ISNULL(POHdr.QRID, '') as QRID, ISNULL(umQR.UserName,'') as QR, " & _
        '        " ISNULL(POHdr.QPAID,'') as QPAID, ISNULL(umQPA.UserName,'') as QPA, " & _
        '        " ISNULL(um.UserName,'') As recUserName, POHdr.DelvTgtDt, " & _
        '        " ISNULL(POHdr.CustomerCode, '') As CustomerCode  " & _
        '        " From POHdr " & _
        '        " Left Join SubTeamHdr th on th.pRowID = POHdr.MRTeam " & _
        '        " Left Join UserMaster umMR on umMR.pUserID = th.HeadUserID " & _
        '        " Left Join subteamHDr SLR on SLR.pRowID = POHdr.LRID " & _
        '        " Left Join UserMaster umLR on umLR.pUserID = SLR.HeadUserID " & _
        '        " Left Join subteamHDr SQR on SQR.pRowID = POHdr.QRID " & _
        '        " Left Join UserMaster umQR on umQR.pUserID = SQR.HeadUserID " & _
        '        " Left Join subteamHDr SQPA on SQPA.pRowID = POHdr.QPAID " & _
        '        " Left Join UserMaster umQPA on umQPA.pUserID = SQPA.HeadUserID " & _
        '        " Inner Join AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
        '        " Left Join AssoContact AssoBuy On AssoBuy.pRowID = POHdr.BuyerID " & _
        '        " Inner Join AssoHeader Ven On Ven.pRowID = POHdr.VendorID " & _
        '        " Left Join AssoContact Mer On Mer.pRowID = POHdr.MerchID " & _
        '        " Left Join GenMst GenC On GenC.pGenRowID = POHdr.CurrencyID " & _
        '        " Left Join GenMst GenP On GenP.pGenRowID = POHdr.PriceTermID " & _
        '        " Left Join GenMst GenPay On GenPay.pGenRowID = POHdr.PaymentID " & _
        '        " Left Join GenMst GenS On GenS.pGenRowID = POHdr.ShipmentTerms " & _
        '        " Left Join AssoAddress AssoAddS On AssoAddS.pRowID = POHdr.ShipTo " & _
        '        " Left Join AssoAddress AssoAddB On AssoAddB.pRowID = POHdr.BillTo " & _
        '        " Left Join AssoAddress AssoAddC On AssoAddC.pRowID = POHdr.CorporateAdd " & _
        '        " Left Join TeamHdr Team On Team.pRowID = POHdr.TeamID " & _
        '        " Left Join GenMst Dept On Dept.pGenRowID = POHdr.DeptID  " & _
        '        " Left Join UserMaster um On um.pUserID = POHdr.recUser " & _
        '        " Where 1=1 "
        '    If strList <> "" Then strSql &= " And " & strList

        '' -- Filter Buyer and/Or VendOr based on Logged-in User --
        ''If Trim(CommonFxn.User.CommunityID) <> "" Then
        ''    strSql &= " and POHdr.CommunityID = '" & Trim(CommonFxn.User.CommunityID) & "' "
        ''    If Trim(CommonFxn.User.ContactID) <> "" Then
        ''        strSql &= " " & IIf(CommonFxn.User.UserPreferences("ContactType") = 51, " and POHdr.VendorID", " and POHdr.BuyerID") & " = '" & Trim(CommonFxn.User.ContactID) & "' "
        ''    End If
        ''End If
        ' '' --------------------------------------------------------

        '' -- Quick Search ----------------------------------------
        ''Search to be Check fOr User PO Wise NT
        '    If Trim(txtSearch.Value) <> "" Then
        '        strSql = strSql & " And POHdr.BuyerPONo Like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
        '            " Or Cust.DisplayName Like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
        '            " Or Dept.MainDescr Like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
        '            " Or AssoBuy.DisplayName Like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
        '            " Or Ven.DisplayName Like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
        '            " Or Mer.DisplayName Like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' "
        '    End If
        '' --------------------------------------------------------

        '' -- Advance Search --------------------------------------
        '    Select Case Val(arrParamString(21))
        '        Case 1          ' Purchase Order Date
        '            If Val(arrParamString(24)) = 1 Then         ' Since
        '                strSql &= " And POHdr.ReciptDate >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " "
        '            ElseIf Val(arrParamString(24)) = 2 Then     ' Period
        '                strSql &= " And POHdr.ReciptDate >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
        '                    "       And DateAdd(d, -1, POHdr.ReciptDate) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
        '            End If
        '        Case 2          ' Delivery Target
        '            If Val(arrParamString(24)) = 1 Then         ' Since
        '                strSql &= " And POHdr.DelvTgtDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " "
        '            ElseIf Val(arrParamString(24)) = 2 Then     ' Period
        '                strSql &= " And POHdr.DelvTgtDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
        '                    "       And DateAdd(d, -1, POHdr.DelvTgtDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
        '            End If
        '        Case 3          ' Accepted
        '            If Val(arrParamString(24)) = 1 Then         ' Since
        '                strSql &= " And POHdr.AcceptanceDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " "
        '            ElseIf Val(arrParamString(24)) = 2 Then     ' Period
        '                strSql &= " And POHdr.AcceptanceDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
        '                    "       And DateAdd(d, -1, POHdr.AcceptanceDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
        '            End If

        '        Case 4          ' Closed
        '            If Val(arrParamString(24)) = 1 Then         ' Since
        '                strSql &= " And POHdr.CloseDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " "
        '            ElseIf Val(arrParamString(24)) = 2 Then     ' Period
        '                strSql &= " And POHdr.CloseDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
        '                    "       And DateAdd(d, -1, POHdr.CloseDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
        '            End If

        '        Case 5          ' Added
        '            If Val(arrParamString(24)) = 1 Then         ' Since
        '                strSql &= " And POHdr.recAddDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " "
        '            ElseIf Val(arrParamString(24)) = 2 Then     ' Period
        '                strSql &= " And POHdr.recAddDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
        '                    " And DateAdd(d, -1, POHdr.recAddDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
        '            End If
        '        Case 6          ' Modified
        '            If Val(arrParamString(24)) = 1 Then         ' Since
        '                strSql &= " And POHdr.recDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " "
        '            ElseIf Val(arrParamString(24)) = 2 Then     ' Period
        '                strSql &= " And ( (POHdr.recDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
        '                    "       And DateAdd(d, -1, POHdr.recDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & ") " & _
        '                    "   Or (PODtl.recDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
        '                    "       And DateAdd(d, -1, PODtl.recDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & ") ) "
        '            End If

        '        Case Else       ' ALL
        '' DO Nothing
        '    End Select

        '' Search
        '    If Trim(arrParamString(42)) <> "" Then
        '        Select Case Val(arrParamString(26))
        '            Case 0        ' Vendor
        '                strSql &= " and Vendor.DisplayName like '%" & Replace(arrParamString(42), "'", "''") & "%' "
        '            Case 1        ' Buyer
        '                strSql &= " and Buyer.DisplayName like '%" & Replace(arrParamString(42), "'", "''") & "%' "
        ''Case 3        ' Season
        ''    strSql &= " and Season.MainDescr like '%" & Replace(arrParamString(42), "'", "''") & "%' "
        ''Case 4        ' Product Type
        ''    strSql &= " and ProductType.MainDescr like '%" & Replace(arrParamString(42), "'", "''") & "%' "
        ''Case 5        ' Collection Group
        ''    strSql &= " and ColGrp.MainDescr like '%" & Replace(arrParamString(42), "'", "''") & "%' "
        ''Case 6        ' Product 
        ''    strSql &= " and Product.MainDescr like '%" & Replace(arrParamString(42), "'", "''") & "%' "
        ''Case 7        ' Fabric
        ''    strSql &= " and Fabric.MainDescr like '%" & Replace(arrParamString(42), "'", "''") & "%' "
        ''Case 8        ' Size Group
        ''    strSql &= " and Size.MainDescr like '%" & Replace(arrParamString(42), "'", "''") & "%' "
        ''Case 9        ' Color
        ''    strSql &= " And Color.MainDescr like '%" & Replace(arrParamString(42), "'", "''") & "%' "
        ''Case Else        ' Style No.
        ''    strSql &= " And (Sm.StyleNo like '%" & Replace(arrParamString(42), "'", "''") & "%' " & _
        ''        "  Or sm.StyleDescr like '%" & Replace(arrParamString(42), "'", "''") & "%') "
        '        End Select
        '    End If

        ''Status
        '    If Trim(arrParamString(25)) <> "" And arrParamString(25) <> "0" Then strSql &= " and POHdr.Status='" & arrParamString(25) & "'"

        '' Unread Comments
        '    If Val(arrParamString(32)) = 1 Then strSql &= " And " & strCommentCount & " > 0 "

        '    If Val(arrParamString(33)) = 1 Then
        '        strSql &= " and POHdr.OrderType = 0 "
        '    ElseIf Val(arrParamString(33)) = 2 Then
        '        strSql &= " and POHdr.OrderType = 1  "
        '    End If

        '    If Trim(arrParamString(34)) = "" Or Trim(arrParamString(35)) = "" Or Trim(arrParamString(36)) = "" Or Trim(arrParamString(37)) = "" Or Trim(arrParamString(38)) = "" Then
        '        strSql &= " And recAddUser ='" & Trim(CommonFxn.User.ID) & "'  "
        '    Else
        '        If Trim(arrParamString(34)) <> "" Then strSql &= " and POHdr.TeamID = '" & Trim(arrParamString(34)) & "' "
        '        If Trim(arrParamString(35)) <> "" Then strSql &= " and POHdr.MRTeam = '" & Trim(arrParamString(35)) & "'"
        '        If Trim(arrParamString(36)) <> "" Then strSql &= " and POHdr.QRID = '" & Trim(arrParamString(36)) & "'"
        '        If Trim(arrParamString(37)) <> "" Then strSql &= " and POHdr.QPAID = '" & Trim(arrParamString(37)) & "'"
        '        If Trim(arrParamString(38)) <> "" Then strSql &= " and POHdr.LRID = '" & Trim(arrParamString(38)) & "'"
        '    End If

        ''Search
        '    If Trim(arrParamString(81)) <> "" Then strSql &= " and POHdr.CustomerID " & IIf(InStr(Trim(LCase(arrParamString(81))), "null") > 0, " is null ", "in(" & Trim(arrParamString(81)) & ")")
        '    If Trim(arrParamString(82)) <> "" Then strSql &= " and POHdr.BuyerID " & IIf(InStr(Trim(LCase(arrParamString(82))), "null") > 0, " is null ", "in(" & Trim(arrParamString(82)) & ")")
        '    If Trim(arrParamString(83)) <> "" Then strSql &= " and POHdr.VendorID " & IIf(InStr(Trim(LCase(arrParamString(83))), "null") > 0, " is null ", "in(" & Trim(arrParamString(83)) & ")")
        '    If Trim(arrParamString(84)) <> "" Then strSql &= " and POHdr.MerchID " & IIf(InStr(Trim(LCase(arrParamString(84))), "null") > 0, " is null ", "in(" & Trim(arrParamString(84)) & ")")
        '    If Trim(arrParamString(85)) <> "" Then strSql &= " and POHdr.CurrencyID " & IIf(InStr(Trim(LCase(arrParamString(85))), "null") > 0, " is null ", "in(" & Trim(arrParamString(85)) & ")")
        '    If Trim(arrParamString(86)) <> "" Then strSql &= " and POHdr.PriceTermID " & IIf(InStr(Trim(LCase(arrParamString(86))), "null") > 0, " is null ", "in(" & Trim(arrParamString(86)) & ")")
        '    If Trim(arrParamString(87)) <> "" Then strSql &= " and POHdr.PaymentID " & IIf(InStr(Trim(LCase(arrParamString(87))), "null") > 0, " is null ", "in(" & Trim(arrParamString(87)) & ")")
        '    If Trim(arrParamString(88)) <> "" Then strSql &= " and POHdr.shipModeID " & IIf(InStr(Trim(LCase(arrParamString(88))), "null") > 0, " is null ", "in(" & Trim(arrParamString(88)) & ")")

        ''Group By 
        ''strSql &= "Group By POHdr.pRowID, POHdr.IIPONo, " & _
        ''    " POHdr.ReciptDate, POHdr.BuyerID, POHdr.VendorID, "
        ''strSql &= " Group By POHdr.pRowID, POHdr.LocID, POHdr.CommunityID, " & _
        ''    " POHdr.PONo, POHdr.PODt, POHdr.DelvTgtDt, POHdr.BuyerID, POHdr.VendorID ,  " & _
        ''    " ISNULL(POHdr.Status,'') , Status.MainDescr, " & _
        ''    " ISNULL(PODTL.pRowID, ''), ISNULL(PODtl.StyleID, ''), " & _
        ''    " ISNULL(Sm.StyleNo, '') , ISNULL(PODtl.OrderQty, 0), " & _
        ''    " ISNULL(PODtl.Rate, 0), ISNULL(PODtl.OrderValue, 0), " & _
        ''    " POType, ISNULL(POTYPE.MainDescr, '')," & _
        ''    " ISNULL(Vendor.DisplayName, ''), ISNULL(Buyer.DisplayName, '')  "

        ''Order By
        '    Select Case Val(arrParamString(31))
        '        Case 1
        '            strSql &= "Order By Buyer, Vendor, BuyerPONo"
        '        Case 2
        '            strSql &= "Order By Vendor, Buyer, BuyerPONo"
        '        Case Else
        '            strSql &= "Order By BuyerPONo"
        '    End Select
        '' --------------------------------------------------------

        '    Dataset = CommonFxn.GetData(strSql)
        '    dtDtl = Dataset.Tables(0)
        '    FillData = dtDtl
        'End Function

        '<%
        '        Dim strAnchorString As String
        '        Dim intIncr As Integer
        '			    If Not IsNothing(dtDtl) Then
        '			        If dtDtl.Rows.Count > 0 Then
        '			            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
        '			            Response.Write("<tr>")
        '			            Response.Write("<td nowrap align='center' valign='middle' class='silver AncHomePage XXSmall BorderRightWhite BorderBottomWhite' colspan='4'>PO Details</td>")
        '			            Response.Write("<td nowrap align='center' valign='middle' class='silver AncHomePage XXSmall BorderRightWhite BorderBottomWhite' colspan='5'>Customer Details</td>")
        '			            Response.Write("<td nowrap align='center' valign='middle' class='silver AncHomePage XXSmall BorderRightWhite BorderBottomWhite' colspan='3'>VendOr Details</td>")
        '			            Response.Write("<td nowrap align='center' valign='middle' class='silver AncHomePage XXSmall BorderRightWhite BorderBottomWhite' colspan='5'>Team Details</td>")
        '			            Response.Write("<td nowrap align='center' valign='middle' class='silver AncHomePage XXSmall BorderRightWhite BorderBottomWhite' colspan='4'>Terms Details</td>")
        '			            Response.Write("<td nowrap align='center' valign='middle' class='silver AncHomePage XXSmall BorderRightWhite BorderBottomWhite' colspan='3'>Address Details</td>")
        '			            If dtDtl.Rows.Count > 0 Then
        '			                Response.Write("<TD valign=middle align=center class='silver BorderLeftWhite AncHomePage XXSmall'>Select")
        '			                If dtDtl.Rows.Count > 1 Then
        '			                    Response.Write("<br><input type='checkbox' name='chkAll' value='1' onclick='checkAll(document.Form1.chkRemAdd, this.checked)'>")
        '			                End If
        '			                Response.Write("</TD>")
        '			            End If

        '			            Response.Write("</tr>")
        '			            Response.Write("<tr>")
        '        'Response.Write("<td align='center' valign='middle' class='silver AncHomePage XXSmall BorderRightWhite'>Po No.</td>")
        '        'Response.Write("<td align='center' valign='middle' class='silver AncHomePage XXSmall BorderRightWhite'>Po Date</td>")
        '			            Response.Write("<td nowrap align='center' valign='middle' class='silver AncHomePage XXSmall BorderRightWhite'>PO No.</td>")
        '			            Response.Write("<td nowrap align='center' valign='middle' class='silver AncHomePage XXSmall BorderRightWhite'>Receipt Date</td>")
        '			            Response.Write("<td nowrap align='center' valign='middle' class='silver AncHomePage XXSmall BorderRightWhite'>Padding Days</td>")
        '			            Response.Write("<td nowrap align='center' valign='middle' class='silver AncHomePage XXSmall BorderRightWhite'>Order Type</td>")
        '			            Response.Write("<td nowrap align='center' valign='middle' class='silver AncHomePage XXSmall BorderRightWhite'>Name</td>")
        '        'Response.Write("<td nowrap align='center' valign='middle' class='silver AncHomePage XXSmall BorderRightWhite'>")
        '        'Response.Write("<a href='javascript:CallForm(315)' class='AncHomePage'>Department&nbsp;†</a>")
        '        'Response.Write("</td>")
        '			            Response.Write("<td nowrap align='center' valign='middle' class='silver AncHomePage XXSmall BorderRightWhite'>Department</td>")
        '			            Response.Write("<td nowrap align='center' valign='middle' class='silver AncHomePage XXSmall BorderRightWhite'>Buyer</td>")
        '			            Response.Write("<td nowrap align='center' valign='middle' class='silver AncHomePage XXSmall BorderRightWhite'>No</td>")
        '			            Response.Write("<td nowrap align='center' valign='middle' class='silver AncHomePage XXSmall BorderRightWhite'>Date</td>")
        '			            Response.Write("<td nowrap align='center' valign='middle' class='silver AncHomePage XXSmall BorderRightWhite'>Name</td>")
        '			            Response.Write("<td nowrap align='center' valign='middle' class='silver AncHomePage XXSmall BorderRightWhite'>Merchndiser</td>")
        '			            Response.Write("<td nowrap align='center' valign='middle' class='silver AncHomePage XXSmall BorderRightWhite'>Ex-Factory</td>")
        '			            Response.Write("<td nowrap align='center' valign='middle' class='silver AncHomePage XXSmall BorderRightWhite'>Team</td>")
        '			            Response.Write("<td nowrap align='center' valign='middle' class='silver AncHomePage XXSmall BorderRightWhite'>MR</td>")
        '			            Response.Write("<td nowrap align='center' valign='middle' class='silver AncHomePage XXSmall BorderRightWhite'>QR</td>")
        '			            Response.Write("<td nowrap align='center' valign='middle' class='silver AncHomePage XXSmall BorderRightWhite'>LR</td>")
        '			            Response.Write("<td nowrap align='center' valign='middle' class='silver AncHomePage XXSmall BorderRightWhite'>QPA</td>")
        '			            Response.Write("<td nowrap align='center' valign='middle' class='silver AncHomePage XXSmall BorderRightWhite'>Currency</td>")
        '			            Response.Write("<td nowrap align='center' valign='middle' class='silver AncHomePage XXSmall BorderRightWhite'>Price</td>")
        '			            Response.Write("<td nowrap align='center' valign='middle' class='silver AncHomePage XXSmall BorderRightWhite'>Payment</td>")
        '			            Response.Write("<td nowrap align='center' valign='middle' class='silver AncHomePage XXSmall BorderRightWhite'>Shipment</td>")
        '			            Response.Write("<td nowrap align='center' valign='middle' class='silver AncHomePage XXSmall BorderRightWhite'>Ship To</td>")
        '			            Response.Write("<td nowrap align='center' valign='middle' class='silver AncHomePage XXSmall BorderRightWhite'>Bill To</td>")
        '			            Response.Write("<td nowrap align='center' valign='middle' class='silver AncHomePage XXSmall BorderRightWhite'>Corporate</td>")
        '			            Response.Write("<td nowrap align='center' valign='middle' class='silver AncHomePage XXSmall BorderRightWhite'>&nbsp;</td>")
        '			            Response.Write("</tr>")

        '			            FOr j = 0 To dtDtl.Rows.Count - 1
        '			                strAnchorString = "javascript:editPO( 2, " & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," & Chr(34) & Chr(34) & ")"
        '			                Response.Write("<tr>")

        '        ' PO No
        '        'Response.Write("<td align=Left valign=top class='BorderLeft BorderRight BorderBottom'>")
        '        'Response.Write("<a class='AncHomePage'  href='" & strAnchorString & "'>" & Trim(dtDtl.Rows(j).Item("pRowID")) & "&nbsp;</a>")
        '        'Response.Write("</td>")

        '        ' PO Date
        '        'Response.Write("<td  align=Left valign=top class='BorderRight BorderBottom'>")
        '        'If Not IsDBNull(dtDtl.Rows(j).Item("ReciptDate")) then
        '        '   Response.Write("<a class='AncHomePage'  href='" & strAnchorString & "'>" & Format(dtDtl.Rows(j).Item("ReciptDate"), "MMM/d/yyyy") & "&nbsp;</a>")
        '        'Else
        '        '	Response.Write("&nbsp;")
        '        'End If
        '        'Response.Write("</td>")

        '        ' IIPO No
        '			                Response.Write("<td align=Left valign=top class='BorderLeft BorderRight BorderBottom'>")
        '			                Response.Write("<a class='AncHomePage'  href='" & strAnchorString & "'>" & FrontObject.removeZeros(Trim(dtDtl.Rows(j).Item("IIPoNo")), 3) & "&nbsp;</a>")
        '			                Response.Write("</td>")

        '        ' Recipt Date
        '			                Response.Write("<td nowrap align=Left valign=top class='BorderRight BorderBottom'>")
        '			                If Not IsDBNull(dtDtl.Rows(j).Item("ReciptDate")) Then
        '			                    Response.Write("<a class='AncHomePage'  href='" & strAnchorString & "'>" & Format(dtDtl.Rows(j).Item("ReciptDate"), "MMM/d/yyyy") & "</a>")
        '			                Else
        '			                    Response.Write("&nbsp;")
        '			                End If
        '			                Response.Write("</td>")

        '        ' Padding Days
        '			                Response.Write("<td align=right valign=top class='BorderLeft BorderRight BorderBottom'>")
        '			                Response.Write("<a class='AncHomePage'  href='" & strAnchorString & "'>" & Val(dtDtl.Rows(j).Item("PaddingDays")) & "&nbsp;</a>")
        '			                Response.Write("</td>")

        '        ' Order Type
        '			                Response.Write("<td align=right valign=top class='BorderLeft BorderRight BorderBottom'>")
        '			                Response.Write("<a class='AncHomePage'  href='" & strAnchorString & "'>" & IIf(Val(dtDtl.Rows(j).Item("OrderType")) = 0, "Initial", "Repeat") & "&nbsp;</a>")
        '			                Response.Write("</td>")

        '        ' Customer
        '			                Response.Write("<td align=Left valign=top class='BorderRight BorderBottom'>")
        '			                Response.Write("<a class='AncHomePage'  href='" & strAnchorString & "'>" & Trim(dtDtl.Rows(j).Item("Customer")) & "&nbsp;</a>")
        '			                Response.Write("</td>")

        '        ' Customer Derpt
        '			                Response.Write("<td align=Left valign=top class='BorderRight BorderBottom'>")
        '			                Response.Write("<a class='AncHomePage'  href='" & strAnchorString & "'>" & Trim(dtDtl.Rows(j).Item("Department")) & "&nbsp;</a>")
        '			                Response.Write("</td>")

        '        ' Buyer
        '			                Response.Write("<td  align=Left valign=top class='BorderRight BorderBottom'>")
        '			                Response.Write("<a class='AncHomePage'  href='" & strAnchorString & "'>" & Trim(dtDtl.Rows(j).Item("BuyerDescr")) & "&nbsp;</a>")
        '			                Response.Write("</td>")

        '        ' BuyerPONo
        '			                Response.Write("<td align=Left valign=top class='BorderRight BorderBottom'>")
        '			                Response.Write("<a class='AncHomePage'  href='" & strAnchorString & "'>" & Trim(dtDtl.Rows(j).Item("BuyerPONo")) & "&nbsp;</a>")
        '			                Response.Write("</td>")

        '        ' Buyer PO Date
        '			                Response.Write("<td nowrap align=Left valign=top class='BorderRight BorderBottom'>")
        '			                If Not IsDBNull(dtDtl.Rows(j).Item("BuyerPODt")) Then
        '			                    Response.Write("<a class='AncHomePage'  href='" & strAnchorString & "'>" & Format(dtDtl.Rows(j).Item("BuyerPODt"), "MMM/d/yyyy") & "&nbsp;</a>")
        '			                Else
        '			                    Response.Write("&nbsp;")
        '			                End If
        '			                Response.Write("</td>")

        '        ' Vendor
        '			                Response.Write("<td align=Left valign=top class='BorderRight BorderBottom'>")
        '			                Response.Write("<a class='AncHomePage'  href='" & strAnchorString & "'>" & Trim(dtDtl.Rows(j).Item("Vendor")) & "&nbsp;</a>")
        '			                Response.Write("</td>")

        '        ' VendOr Merch.
        '			                Response.Write("<td align=Left valign=top class='BorderRight BorderBottom'>")
        '			                Response.Write("<a class='AncHomePage'  href='" & strAnchorString & "'>" & Trim(dtDtl.Rows(j).Item("Merchendiser")) & "&nbsp;</a>")
        '			                Response.Write("</td>")

        '        ' Ex-Fact
        '			                Response.Write("<td align=Left valign=top class='BorderRight BorderBottom'>")
        '			                If Not IsDBNull(dtDtl.Rows(j).Item("ExFactory")) Then
        '			                    Response.Write("<a class='AncHomePage'  href='" & strAnchorString & "'>" & Format(dtDtl.Rows(j).Item("ExFactory"), "MMM/d/yyyy") & "&nbsp;</a>")
        '			                Else
        '			                    Response.Write("&nbsp;")
        '			                End If
        '			                Response.Write("</td>")

        '        ' Team
        '			                Response.Write("<td align=Left valign=top class='BorderRight BorderBottom'>")
        '			                Response.Write("<a class='AncHomePage'  href='" & strAnchorString & "'>" & Trim(dtDtl.Rows(j).Item("TeamDescr")) & "&nbsp;</a>")
        '			                Response.Write("</td>")

        '        ' Team MR
        '			                Response.Write("<td align=Left valign=top class='BorderRight BorderBottom'>")
        '			                Response.Write("<a class='AncHomePage'  href='" & strAnchorString & "'>" & Trim(dtDtl.Rows(j).Item("MR")) & "&nbsp;</a>")
        '			                Response.Write("</td>")

        '        ' Team QR
        '			                Response.Write("<td align=Left valign=top class='BorderRight BorderBottom'>")
        '			                Response.Write("<a class='AncHomePage'  href='" & strAnchorString & "'>" & Trim(dtDtl.Rows(j).Item("QR")) & "&nbsp;</a>")
        '			                Response.Write("</td>")

        '        ' Team LR
        '			                Response.Write("<td align=Left valign=top class='BorderRight BorderBottom'>")
        '			                Response.Write("<a class='AncHomePage'  href='" & strAnchorString & "'>" & Trim(dtDtl.Rows(j).Item("LR")) & "&nbsp;</a>")
        '			                Response.Write("</td>")

        '        ' Team QPA
        '			                Response.Write("<td align=Left valign=top class='BorderRight BorderBottom'>")
        '			                Response.Write("<a class='AncHomePage'  href='" & strAnchorString & "'>" & Trim(dtDtl.Rows(j).Item("QPA")) & "&nbsp;</a>")
        '			                Response.Write("</td>")

        '        ' Currency
        '			                Response.Write("<td align=Left valign=top class='BorderRight BorderBottom'>")
        '			                Response.Write("<a class='AncHomePage'  href='" & strAnchorString & "'>" & Trim(dtDtl.Rows(j).Item("CurrencyDescr")) & "&nbsp;</a>")
        '			                Response.Write("</td>")

        '        ' Price
        '			                Response.Write("<td align=Left valign=top class='BorderRight BorderBottom'>")
        '			                Response.Write("<a class='AncHomePage'  href='" & strAnchorString & "'>" & Trim(dtDtl.Rows(j).Item("PriceTermDescr")) & "&nbsp;</a>")
        '			                Response.Write("</td>")

        '        ' Payment
        '			                Response.Write("<td align=Left valign=top class='BorderRight BorderBottom'>")
        '			                Response.Write("<a class='AncHomePage'  href='" & strAnchorString & "'>" & Trim(dtDtl.Rows(j).Item("PaymentDescr")) & "&nbsp;</a>")
        '			                Response.Write("</td>")

        '        ' Shipment
        '			                Response.Write("<td align=Left valign=top class='BorderRight BorderBottom'>")
        '			                Response.Write("<a class='AncHomePage'  href='" & strAnchorString & "'>" & Trim(dtDtl.Rows(j).Item("ShipModeDescr")) & "&nbsp;</a>")
        '			                Response.Write("</td>")

        '        ' Ship To
        '			                Response.Write("<td align=Left valign=top class='BorderRight BorderBottom'>")
        '			                Response.Write("<a class='AncHomePage'  href='" & strAnchorString & "'>" & Trim(dtDtl.Rows(j).Item("ShipToDescr")) & "&nbsp;</a>")
        '			                Response.Write("</td>")

        '        ' Bill To
        '			                Response.Write("<td align=Left valign=top class='BorderRight BorderBottom'>")
        '			                Response.Write("<a class='AncHomePage'  href='" & strAnchorString & "'>" & Trim(dtDtl.Rows(j).Item("BillToDescr")) & "&nbsp;</a>")
        '			                Response.Write("</td>")

        '        ' Corporate
        '			                Response.Write("<td align=Left valign=top class='BorderRight BorderBottom'>")
        '			                Response.Write("<a class='AncHomePage'  href='" & strAnchorString & "'>" & Trim(dtDtl.Rows(j).Item("CorporateAddDescr")) & "&nbsp;</a>")
        '			                Response.Write("</td>")

        '			                Response.Write("<td valign=top align=center class='BorderLeft BorderRight BorderTop BorderBottom'>")
        '			                Response.Write("<input type=checkbox id=chkRemAdd name=chkRemAdd value='" & dtDtl.Rows(j).Item("IIPoNo") & "|" & FrontObject.removeZeros(Trim(dtDtl.Rows(j).Item("IIPoNo")), 3) & "'>")
        '			                Response.Write("</td>")

        '			                Response.Write("</tr>")
        '			                intIncr += 1
        '			            Next
        '			            Response.Write("</table>")
        '			        End If
        '			    End If
        '			    %> 


        'Dim strItemSet, strItemDesc, strItemCode, strShipVia, strDelDate, strExFacDate As String
        'Dim dblQtySet, dblOrdQty, dblOrderVal As Double

        '        Do While intItemLoop < dtTemp1.Rows.Count - 1
        '            strItemSet = dtTemp1.Rows(intLoop).Item("ItemSet")
        '            strItemCode = dtTemp1.Rows(intLoop).Item("ItemNo")
        '            strItemDesc = dtTemp1.Rows(intLoop).Item("Particulars")
        '            dblQtySet = dtTemp1.Rows(intLoop).Item("QtySet")
        '            dblOrdQty = dtTemp1.Rows(intLoop).Item("Qty")
        '            strShipVia = dtTemp1.Rows(intLoop).Item("Shipvia")
        '            strDelDate = dtTemp1.Rows(intLoop).Item("DeliveryDt")
        '            strExFacDate = dtTemp1.Rows(intLoop).Item("ExFactory")
        '            intItemLoop += 1
        '        Loop
        ''                " '' As ItemNo, '' As Particulars, 0 As QtySet, 0 As Qty, '' As Shipvia, " & _
        ''" '' As DeliveryDt, '' As ExFactory " & _
        '        dtTemp.Rows(intLoop).Item("ItemSet") = strItemSet
        '        dtTemp.Rows(intLoop).Item("ItemNo") = strItemCode
        '        dtTemp.Rows(intLoop).Item("Particulars") = strItemDesc
        '        dtTemp.Rows(intLoop).Item("QtySet") = dblQtySet
        '        dtTemp.Rows(intLoop).Item("Qty") = dblOrdQty
        '        dtTemp.Rows(intLoop).Item("Shipvia") = strShipVia
        '        dtTemp.Rows(intLoop).Item("DeliveryDt") = strDelDate
        '        dtTemp.Rows(intLoop).Item("ExFactory") = strExFacDate
#End Region

#Region " Delete, Cancel, Close, Rework "
        Protected Sub btnRemove_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnRemove.ServerClick, btnCancel.ServerClick, btnClose.ServerClick, btnRework.ServerClick
            Dim strTemp, arrCheck() As String
            Dim i As Integer
            strTemp = Request("chkRemAdd")
            If Trim(strTemp) = "" Then Exit Sub
            arrCheck = Split(strTemp, ",")
            For i = 0 To arrCheck.Length - 1
                If UCase(sender.id) = "BTNDELETE" Then
                    ' strTemp = POFxn.RemovePO(arrCheck(i))
                    strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") _
                        & IIf(Trim(strTemp) <> "", 0, 1) & "`" & FrontObject.removeZeros(arrCheck(i), 3)
                Else
                    '  POFxn.SavePOStatus(arrCheck(i), IIf(UCase(sender.id) = "BTNCANCEL", "50", IIf(UCase(sender.id) = "BTNCLOSE", "65", "00")))
                End If
            Next
            btnSearchGo_ServerClick(sender, e)
        End Sub
#End Region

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
            sbScript.Append(" InitJS('QRPLAN', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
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
