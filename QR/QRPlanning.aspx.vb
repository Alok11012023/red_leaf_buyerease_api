Namespace BuyerEaseBH

    Partial Class QRPlanning
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public Dataset As New DataSet
        Public dtDtl, dtItem As DataTable

        Public strOptionID, strRemoveStatus, strItemID, arrParamString(), strParamstring As String
        Public strParamText, strpRowID As String
        Public intDtFormat, intPageSize, intMode As Integer

        Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load


            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            strOptionID = Trim(Request("OptionID"))
            'intOpenMode = Val(Request("OpenMode"))
            'intQRMode = Val(Request("QRMode"))
            strParamstring = Trim(Request("ParamInfo"))

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            'Dim strpRowID As String
            '' -- Advance Search String -------------------------------------
            'strStyleID = Trim(Request("hdStyleID"))
            'If Trim(Replace(Request("hdParam"), "$", "'")) <> "" Then strParamstring = Trim(Replace(Request("hdParam"), "$", "'"))
            'If Trim(Trim(Request("hdParamText"))) <> "" Then strParamText = Trim(Request("hdParamText"))
            'arrParamString = strParamstring.Split("|")
            'If arrParamString.Length < 100 Then ReDim Preserve arrParamString(101)
            '' --------------------------------------------------------------
            'For intLoop = 81 To 99
            '    If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
            '        arrParamString(intLoop) = "'" & arrParamString(intLoop) & "'"
            '    End If
            'Next
            If Not Page.IsPostBack Then
                btnSearchGo_ServerClick(sender, e)
            End If

            intMode = IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011"), 2, IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001"), 1, 0))

            'btnCancel.Attributes.Add("onclick", "return CheckItemSelection('Are you sure to CANCEL the selected PO Nos.') ")
            'btnClose.Attributes.Add("onclick", "return CheckItemSelection('Are you sure to CLOSE the selected PO Nos. ')")
            'btnRemove.Attributes.Add("onclick", "return CheckItemSelection('Are you sure to DELETE the selected PO No. ')")
            Me.Title = "QR Planning"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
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
                strText = dtTemp.Rows(intLoop).Item("pRowID")

                strCboValue &= IIf(Trim(strCboValue) = "", "", ", ") & "'" & strKey & "'"
                intCount += 1

                'If strKey = strStyleID Then
                '    intPageNo = intPage
                'End If

                If intCount = 1 Then
                    strCboText = (intPage + 1) & " [" & strText & " - "
                End If

                If intCount = intPageSize Then
                    litem = New ListItem()
                    litem.Text = strCboText & strText & " ]"
                    litem.Value = " QRHdr.pRowID  in (" & strCboValue & ")"
                    cboPage.Items.Add(litem)
                    intPage = intPage + 1
                    intCount = 0 : strCboValue = ""
                End If
            Next

            If intCount >= 1 Then
                litem = New ListItem()
                litem.Text = strCboText & strText & " ]"
                litem.Value = " QRHdr.pRowID  in (" & strCboValue & ")"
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
            Dim strQry As String


            strQry = " Select QRHdr.pRowID,  ISNULL(QRHdr.Activityid, '')  as Activityid, QRHdr.ResponsibilityID, QRHdr.CustomerId, QRHdr.VendorId, QRHdr.InspectorId,QRHdr.QRID,  " & _
                   " QRHdr.InspectionDt, ISNULL(QRHdr.VendorAddress, '') as VendorAddressID, ISNULL(QRHdr.InspectionLevel, '') as InspectionLevelId, " & _
                   " ISNULL(QRHdr.QLMajor,'') as QLMajorId, ISNULL(QRHdr.QLMinor, '') as QLMinorId, " & _
                   " QRHdr.AvailableQty, QRHdr.CartonsPacked,QRHdr.CartonsInspected,  " & _
                   " QRHdr.Allowedinspectionqty, QRHdr.InspectedQty, QRHdr.Noofdefectivepiece , " & _
                   " QRHdr.Criticaldefect, QRHdr.MajorDefect,  QRHdr.MinorDefect," & _
                   " ISNULL(QRHdr.Status, '') as StatusID, ISNULL(QRHdr.StatusComments,'') as StatusComments, " & _
                   " QRHdr.AcceptedQty, QRHdr.Reinspectiondt, " & _
                   " ISNULL(Cust.DisplayName,'') as Customer, " & _
                   " ISNULL(Ven.DisplayName,'') as Vendor, " & _
                   " ISNULL(umIns.UserName,'') as Inspector, " & _
                   " DateAdd(ss," & CommonFxn.User.TimeDiff & ",QRHdr.recAddDt) recAddDt, " & _
                   " DateAdd(ss," & CommonFxn.User.TimeDiff & ",QRHdr.recDt) recDt, " & _
                   " ISNULL(umQR.UserName,'') As QR, " & _
                   " ISNULL(um.UserName,'') As recUserName, " & _
                   " ISNULL(Addum.UserName,'') As recAddUserName, " & _
                   " IsNull(QLMa.QualityLevel, '') as   QLMajorDescr, " & _
                   " IsNull(QLMi.QualityLevel, '') as   QLMinorDescr, " & _
                   " Isnull(Act.MainDescr, '') as Activity, " & _
                   " IsNull(IL.InspDescr, '') as InspectionLvl, " & _
                   " Isnull(Addr.DisplayName, '') as VendorAddr " & _
                   " From QRFeedbackhdr QRHdr " & _
                   " Left Join UserMaster umIns on umIns.pUserID = QRHdr.InspectorId " & _
                   " Left Join UserMaster umQR on umQR.pUserID = QRHdr.QRID " & _
                   " Left Join AssoHeader Cust On Cust.pRowID = QRHdr.CustomerID " & _
                   " Left Join AssoHeader Ven On Ven.pRowID = QRHdr.VendorID " & _
                   " Left Join UserMaster um On um.pUserID = QRHdr.recUser " & _
                   " Left Join UserMaster Addum On Addum.pUserID = QRHdr.recAddUser " & _
                   " Left Join QualityLevel QLMa On QLMa.pRowID = QRHDr.QLMajor " & _
                   " Left Join QualityLevel QLMi On QLMi.pRowID = QRHDr.QLMinor " & _
                   " Left Join GenMst Act On Act.pGenRowID = QRHdr.ActivityID " & _
                   " Left Join InsplvlHdr IL On IL.pRowID = QRHdr.InspectionLevel " & _
                   " Left Join AssoAddress Addr On Addr.pRowID = QRHdr.VendorAddress " & _
                   " Where 1=1 "
            If strList <> "" Then strQry &= " And " & strList

            ' -- Quick Search ----------------------------------------
            'Search to be Check for User PO Wise NT
            If Trim(txtSearch.Value) <> "" Then
                strQry &= " And ( " & _
                     " umIns.UserName Like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                     " or Cust.DisplayName Like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                     " or Ven.DisplayName Like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                     " or Act.MainDescr Like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%'" & _
                     " or QLMa.QualityLevel Like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%'" & _
                     " or QLMi.QualityLevel Like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%'" & _
                     " or IL.InspDescr Like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%'" & _
                     " or Addr.DisplayName Like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%'" & _
                     " ) "
            End If
            ' --------------------------------------------------------

            ' -- Advance Search --------------------------------------
            'Select Case Val(arrParamString(21))
            '    Case 0         ' ConfirmDelDate From POItem
            '        If Val(arrParamString(24)) = 1 Then         ' Since
            '            strSql &= "And Pohdr.pRoWID IN (SELECT pRowID FROM PoItemHDr "
            '            strSql &= " WHERE ConfirmDelDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & ") "
            '        ElseIf Val(arrParamString(24)) = 2 Then     '    Period
            '            strSql &= "And Pohdr.pRoWID IN (SELECT pRowID FROM PoItemHDr "
            '            strSql &= " WHERE ConfirmDelDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
            '                "       And DateAdd(d, -1, WHERE ConfirmDelDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & ") "
            '        End If
            '    Case 1          ' Po Date From POHdr
            '        If Val(arrParamString(24)) = 1 Then         ' Since
            '            strSql &= " And POHdr.ReciptDate >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " "
            '        ElseIf Val(arrParamString(24)) = 2 Then     ' Period
            '            strSql &= " And POHdr.ReciptDate >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
            '                "       And DateAdd(d, -1, POHdr.ReciptDate) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
            '        End If
            '    Case 2          ' Deliver Date From POItem
            '        If Val(arrParamString(24)) = 1 Then         ' Since
            '            strSql &= "And Pohdr.pRoWID IN (SELECT pRowID FROM PoItemHDr "
            '            strSql &= " WHERE DeliveryDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & ") "
            '        ElseIf Val(arrParamString(24)) = 2 Then     '    Period
            '            strSql &= "And Pohdr.pRoWID IN (SELECT pRowID FROM PoItemHDr "
            '            strSql &= " WHERE DeliveryDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
            '                "       And DateAdd(d, -1, WHERE DeliveryDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & ") "
            '        End If
            '    Case 3          ' Extended Date From POItem
            '        If Val(arrParamString(24)) = 1 Then         ' Since
            '            strSql &= "And Pohdr.pRoWID IN (SELECT pRowID FROM PoItemHDr "
            '            strSql &= " WHERE ExTendedDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & ") "
            '        ElseIf Val(arrParamString(24)) = 2 Then     '    Period
            '            strSql &= "And Pohdr.pRoWID IN (SELECT pRowID FROM PoItemHDr "
            '            strSql &= " WHERE ExTendedDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
            '                "       And DateAdd(d, -1, WHERE ExTendedDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & ") "
            '        End If
            '    Case 4          ' Ex-Factory Date From POItem
            '        If Val(arrParamString(24)) = 1 Then         ' Since
            '            strSql &= "And Pohdr.pRoWID IN (SELECT pRowID FROM PoItemHDr "
            '            strSql &= " WHERE ExFactory >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & ") "
            '        ElseIf Val(arrParamString(24)) = 2 Then     '    Period
            '            strSql &= "And Pohdr.pRoWID IN (SELECT pRowID FROM PoItemHDr "
            '            strSql &= " WHERE ExFactory >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
            '                "       And DateAdd(d, -1, WHERE ExFactory) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & ") "
            '        End If
            '    Case 5          ' PO Closed From POHDr
            '        If Val(arrParamString(24)) = 1 Then         ' Since
            '            strSql &= " And POHdr.recDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " And POHdr.Status = ''"
            '        ElseIf Val(arrParamString(24)) = 2 Then     ' Period
            '            strSql &= " And ( (POHdr.recDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
            '                "       And DateAdd(d, -1, POHdr.recDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & ") " & _
            '                "   Or (PODtl.recDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
            '                "       And DateAdd(d, -1, PODtl.recDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & ") ) And POHdr.Status = ''"
            '        End If
            '    Case 6          ' PO Created From POHDr
            '        If Val(arrParamString(24)) = 1 Then         ' Since
            '            strSql &= " And POHdr.recAddDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " "
            '        ElseIf Val(arrParamString(24)) = 2 Then     ' Period
            '            strSql &= " And POHdr.recAddDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
            '                " And DateAdd(d, -1, POHdr.recAddDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
            '        End If
            '    Case 7          ' PO Cancelled From POHDr
            '        If Val(arrParamString(24)) = 1 Then         ' Since
            '            strSql &= " And POHdr.recDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " And POHdr.Status = '' "
            '        ElseIf Val(arrParamString(24)) = 2 Then     ' Period
            '            strSql &= " And ( (POHdr.recDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
            '                "       And DateAdd(d, -1, POHdr.recDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & ") " & _
            '                "   Or (PODtl.recDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
            '                "       And DateAdd(d, -1, PODtl.recDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & ") ) And POHdr.Status = ''"
            '        End If
            '    Case Else       ' ALL
            '        ' DO Nothing
            'End Select

            ''Status
            'If Trim(arrParamString(25)) <> "" And arrParamString(25) <> "0" Then
            '    Select Case Val(arrParamString(25))
            '        Case 1        ' Active
            '            strSql &= " And POHdr.Status = '00' "
            '        Case 2        ' Closed
            '            strSql &= " And POHdr.Status = '65' "
            '        Case 3        ' Cancelled
            '            strSql &= " And POHdr.Status = '50' "
            '            'Case 4        ' Shipped
            '            '    strSql &= " And POHdr.Status = '00' "
            '            'Case 5        ' Delayed
            '            '    strSql &= " And POHdr.Status = '00' "
            '        Case Else        'All
            '    End Select
            'End If

            'If Trim(arrParamString(26)) <> "" And arrParamString(26) <> "0" Then
            '    Select Case Val(arrParamString(26))
            '        Case 1        ' Active
            '            strSql &= "And Pohdr.pRoWID IN (SELECT pRowID FROM PoItemHDr "
            '            strSql &= " Where PoItemHDr.Status = '00')"
            '        Case 2        ' Closed
            '            strSql &= "And Pohdr.pRoWID IN (SELECT pRowID FROM PoItemHDr "
            '            strSql &= " Where POHdr.Status = '65')"
            '        Case 3        ' Cancelled
            '            strSql &= "And Pohdr.pRoWID IN (SELECT pRowID FROM PoItemHDr "
            '            strSql &= " Where POHdr.Status = '50')"
            '            'Case 4        ' T&A Not Gen.
            '            '    strSql &= " And POHdr.Status = '00' "
            '        Case Else        'All
            '    End Select
            'End If
            ''Search
            'If Trim(arrParamString(81)) <> "" Then strSql &= " and PoHdr.CustomerID  " & IIf(InStr(Trim(LCase(arrParamString(81))), "null") > 0, " is null ", "in(" & Trim(arrParamString(81)) & ")")
            'If Trim(arrParamString(82)) <> "" Then strSql &= " and PoHDr.DeptID " & IIf(InStr(Trim(LCase(arrParamString(82))), "null") > 0, " is null ", "in(" & Trim(arrParamString(82)) & ")")
            'If Trim(arrParamString(83)) <> "" Then strSql &= " and PoHdr.BuyerID " & IIf(InStr(Trim(LCase(arrParamString(83))), "null") > 0, " is null ", "in(" & Trim(arrParamString(83)) & ")")
            'If Trim(arrParamString(84)) <> "" Then strSql &= " and PoHdr.VenDorID " & IIf(InStr(Trim(LCase(arrParamString(84))), "null") > 0, " is null ", "in(" & Trim(arrParamString(84)) & ")")
            'If Trim(arrParamString(85)) <> "" Then strSql &= " and PoHdr.MerchID " & IIf(InStr(Trim(LCase(arrParamString(85))), "null") > 0, " is null ", "in(" & Trim(arrParamString(85)) & ")")
            'If Trim(arrParamString(86)) <> "" Then strSql &= " and PoHDr.CurrencyID " & IIf(InStr(Trim(LCase(arrParamString(86))), "null") > 0, " is null ", "in(" & Trim(arrParamString(86)) & ")")
            'If Trim(arrParamString(87)) <> "" Then strSql &= " and PoHdr.PriceTermID " & IIf(InStr(Trim(LCase(arrParamString(87))), "null") > 0, " is null ", "in(" & Trim(arrParamString(87)) & ")")
            'If Trim(arrParamString(88)) <> "" Then strSql &= " and PoHDr.PaymentID " & IIf(InStr(Trim(LCase(arrParamString(88))), "null") > 0, " is null ", "in(" & Trim(arrParamString(88)) & ")")
            'If Trim(arrParamString(89)) <> "" Then strSql &= " and PoHdr.ShipModeID " & IIf(InStr(Trim(LCase(arrParamString(89))), "null") > 0, " is null ", "in(" & Trim(arrParamString(89)) & ")")



            ''Search On Combo
            'Select Case Val(arrParamString(27))
            '    Case 0                          'Set Description From Item
            '        If Trim(arrParamString(43)) <> "" Then strSql &= " and PoItem.ItemDescr  like '%" & Replace(arrParamString(43), "'", "''") & "%'"
            '    Case 1                          'Item Description From Item
            '        'And Pohdr.pRoWID IN (SELECT pRowID  FROM ItemMSt
            '        'WHERE ItemMSt.pRowID IN (SELECT pRowID FROM PoItemHdr
            '        'WHERE PoItemHdr.ItemID IN (SELECT pRowID FROM POItemDtl
            '        '                    WHERE(POItemDtl.POItemHdrID = PoItemHDr.pRowID)
            '        'and ItemMSt.ItemDescr like '%Bo%' )))
            '        If Trim(arrParamString(43)) <> "" Then strSql &= " and PoItem.ItemDescr   like '%" & Replace(arrParamString(43), "'", "''") & "%'"
            '    Case 2                         'Vendor Description From Asso
            '        If Trim(arrParamString(43)) <> "" Then strSql &= " and Ven.DisplayName    like '%" & Replace(arrParamString(43), "'", "''") & "%'"
            '    Case 3                          'Customer Description From Asso
            '        If Trim(arrParamString(43)) <> "" Then strSql &= " and Cust.DisplayName like '%" & Replace(arrParamString(43), "'", "''") & "%'"
            '    Case 4                          'Customer Contact Description From Asso Contact
            '        If Trim(arrParamString(43)) <> "" Then strSql &= " and AssoBuy.DisplayName like '%" & Replace(arrParamString(43), "'", "''") & "%'"
            '    Case 5                          'Vendor Contact Description From Asso Contact
            '        If Trim(arrParamString(43)) <> "" Then strSql &= " and Mer.DisplayName like '%" & Replace(arrParamString(43), "'", "''") & "%'"
            '    Case 6                         'Activity Description From Activity
            '        If Trim(arrParamString(43)) <> "" Then strSql &= " and Activity like '%" & Replace(arrParamString(43), "'", "''") & "%'"
            'End Select


            'If Val(arrParamString(33)) = 1 Then
            '    strSql &= " and POHdr.OrderType = 0 "
            'ElseIf Val(arrParamString(33)) = 2 Then
            '    strSql &= " and POHdr.OrderType = 1  "
            'End If

            ''If Trim(arrParamString(34)) = "" Or Trim(arrParamString(35)) = "" Or Trim(arrParamString(36)) = "" Or Trim(arrParamString(37)) = "" Or Trim(arrParamString(38)) = "" Then
            ''    strSql &= " And recAddUser ='" & Trim(CommonFxn.User.ID) & "'  "
            ''Else
            ''    If Trim(arrParamString(34)) <> "" Then strSql &= " and POHdr.TeamID = '" & Trim(arrParamString(34)) & "' "
            ''    If Trim(arrParamString(35)) <> "" Then strSql &= " and POHdr.MRTeam = '" & Trim(arrParamString(35)) & "'"
            ''    If Trim(arrParamString(36)) <> "" Then strSql &= " and POHdr.QRID = '" & Trim(arrParamString(36)) & "'"
            ''    If Trim(arrParamString(37)) <> "" Then strSql &= " and POHdr.QPAID = '" & Trim(arrParamString(37)) & "'"
            ''    If Trim(arrParamString(38)) <> "" Then strSql &= " and POHdr.LRID = '" & Trim(arrParamString(38)) & "'"
            ''End If


            strQry &= "Order By QRHdr.pROwID Desc"
            ' --------------------------------------------------------

            Dataset = CommonFxn.GetData(strQry)
            dtDtl = Dataset.Tables(0)

            FillData = dtDtl

        End Function

        Public Function FillGrid()
            Dim strQry As String
            Dim stDate, sLDate As Date
            Dim strTemp As String
            Dim intdays, intLoop, intLastday As Integer
            Dim strString1, strString2 As String
            intLoop = 1
            strTemp = Trim(Request("txtPeriodDate"))
            If Trim(strTemp) = "" Then strTemp = CommonFxn.DateCheck.DateToString(Now(), intDtFormat)
            stDate = CommonFxn.DateCheck.GetNearestDate(strTemp, intDtFormat)
            sLDate = CommonFxn.DateCheck.GetLastDateOfMonth(stDate)
            strQry = "Select DateName(dw, '" & stDate & "') as WeekDay, Day('" & stDate & "'), Day('" & sLDate & "') "
            Dataset = CommonFxn.GetData(strQry)
            intLoop = Dataset.Tables(0).Rows(0).Item(1)
            intLastday = Dataset.Tables(0).Rows(0).Item(2)
            stDate = CommonFxn.DateCheck.GetFirstDateOfMonth(stDate)
            'sLDate = CommonFxn.DateCheck.GetLastDateOfMonth(stDate)
            intdays = CommonFxn.DateCheck.GetStringDatesDifference(strTemp, CommonFxn.DateCheck.DateToString(CommonFxn.DateCheck.GetLastDateOfMonth(stDate), intDtFormat), intDtFormat)


            ' ---- Adding Heading as Days of the Month-----
            strString1 = "" : strString2 = ""
            Do While intLoop <= intLastday
                strString1 &= "<td align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>"
                strString1 &= intLoop
                strString1 &= "</td>"

                strString2 &= "<td align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>"
                strString2 &= Left(WeekdayName(Weekday(intLoop & "/" & DatePart(DateInterval.Month, stDate) & "/" & DatePart(DateInterval.Year, stDate))), 3)
                strString2 &= "</td>"
                intLoop += 1
            Loop

            Response.Write("<table cellspacing='0' cellpadding='0' border='0' width='100%'>")
            Response.Write("<tr>")
            Response.Write("<td rowspan='2' align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>&nbsp;</td>")

            Response.Write(strString1)
            Response.Write("</tr>")
            Response.Write("<tr>")
            Response.Write(strString2)
            Response.Write("</tr>")
            Response.Write("</table>")
            strQry = ""


        End Function

#Region "Server Click"

        Protected Sub btnPageBack_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnPageBack.ServerClick
            If cboPage.SelectedIndex > 0 Then
                cboPage.SelectedIndex = cboPage.SelectedIndex - 1
            End If
            btnPageGo_ServerClick(sender, e)
        End Sub

        Protected Sub btnPageNext_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnPageNext.ServerClick
            If cboPage.SelectedIndex < cboPage.Items.Count - 1 Then
                cboPage.SelectedIndex = cboPage.SelectedIndex + 1
            End If
            btnPageGo_ServerClick(sender, e)
        End Sub

        Protected Sub btnPageGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnPageGo.ServerClick
            btnPageBack.Visible = cboPage.SelectedIndex > 0
            btnPageNext.Visible = cboPage.SelectedIndex < cboPage.Items.Count - 1
            If cboPage.Items.Count > 0 Then
                dtDtl = FillData(cboPage.SelectedValue)
            Else
                dtDtl = FillData()
            End If
        End Sub


        Protected Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick
            FillPageCombo()
            btnPageGo_ServerClick(sender, e)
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
            sbScript.Append(" InitJS('QRPLANNING', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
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