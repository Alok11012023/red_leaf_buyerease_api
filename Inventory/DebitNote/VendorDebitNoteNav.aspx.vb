Namespace BuyerEaseBH

    Partial Class VendorDebitNoteNav
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public Dataset As New DataSet
        Public dtDtl, DtHdr As DataTable

        Public strOptionID, strRemoveStatus, strParamString, strParamText, arrParamString(), strValue As String
        Public intDtFormat, intMode As Integer
        Public intPageSize, intSelectedPage, intTotalPages, intCanDelete As Integer

#Region " Page Load "
        Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
            Dim intLoop As Integer
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strParamString = Trim(Request("ParamInfo"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")

            '' -- Advance Search String -------------------------------------
            If Trim(Replace(Request("hdParam"), "$", "'")) <> "" Then strParamString = Trim(Replace(Request("hdParam"), "$", "'"))
            If Trim(Trim(Request("hdParamText"))) <> "" Then strParamText = Trim(Request("hdParamText"))
            arrParamString = strParamString.Split("|")
            If arrParamString.Length < 100 Then ReDim Preserve arrParamString(101)
            For intLoop = 81 To 99
                If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                    arrParamString(intLoop) = "'" & Replace(arrParamString(intLoop), ",", "','") & "'"
                End If
            Next
            ' ---------------------------------------------------------------

            ' ----- Work on Paging ------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' ---------------------------------------------------------------

            If Not Page.IsPostBack Then
                btnSearchGo_ServerClick(sender, e)
            End If
            DtHdr = FillData()
            intMode = IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011"), 2, IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001"), 1, 0))

            '  btnHold.Attributes.Add("onclick", "return CheckItemSelection('Are you sure to HOLD the selected Commission Note(s)?') ")
            '  btnCancel.Attributes.Add("onclick", "return CheckItemSelection('Are you sure to CANCEL the selected Commission Note(s)?') ")
            ' btnClose.Attributes.Add("onclick", "return CheckItemSelection('Are you sure to CLOSE the selected Commission Note(s)?')")
            ' btnRework.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to REWORK the selected Commission Note(s)');")
            '  btnRemove.Attributes.Add("onclick", "return CheckItemSelection('Are you sure to DELETE the selected Commission Note(s)?')")
            ErrorCode2Msg()

            Me.Title = "Commission Note(s)"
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

            ' ---------------------------------------------------------------------------
            strSql = " SELECT DnHdr.pRowID,DnHdr.DNno,DnHdr.Status,DnHdr.DnDt,DnHdr.AssoID,DNAmount,OrderType=Case DnHdr.VPOType " & _
            " when '01' then 'Supplier Purchase Order' when '11' then 'Process Order' when '31' then 'Job Work Order' " & _
            " when '36' then 'Internal Work Order' End,Asso.DisPlayName Party,DnHdr.InvHdrId," & _
            " InvHdr.InvoiceNO,InvAmount=(Select Isnull(Sum(Amount),0) from VpoDnDtl where VpoDnDtl.vpoDnhdrId=DnHdr.pRowId) " & _
            " FROM VPODNHDR DnHdr Inner Join vPOInvoiceHdr InvHdr on InvHdr.pRowID=DnHdr.InvHdrID " & _
            " Inner Join AssoHeader Asso on Asso.pRowID=DnHdr.AssoID Where 1 = 1 "

            ' -- Quick Search ----------------------------------------
            If Trim(txtSearch.Value) <> "" Or Trim(arrParamString(47)) <> "" Then
                strValue = IIf(Trim(txtSearch.Value) <> "", Trim(txtSearch.Value), Trim(arrParamString(47)))
                strSql &= " And ( DnHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or DnHdr.pRowID Like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                    " Or ISNULL(DNHdr.DNNo,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Asso.DisplayName,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(sys.SubDescr,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%'  ) "
            End If
            ' --------------------------------------------------------

            ' == Advance Search ============================================================================
            ' -- Period ----------------------------------------------
            strValue = ""
            If InStr("__1__", "_" & Format(Val(arrParamString(24)), "0") & "_") > 0 Then
                ' 1 - Debit Note Date; - Date of Creation
                strValue = IIf(Val(arrParamString(24)) = 99, "DNHdr.recAddDt", IIf(Val(arrParamString(24)) = 98, "DNHdr.recDt", IIf(Val(arrParamString(24)) = 2, "ISNULL(DNHdr.DNDueDt,DNHdr.DNDt)", "DNHdr.DNDt")))
                strSql &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

            End If
            '' -- End - Period ----------------------------------------

            ' -- Status ----------------------------------------------
            Select Case Val(arrParamString(26))
                Case 0                  ' 0 - Open or 20 - On Hold
                    strSql &= " And DNHdr.Status in (0,20) "

                Case 20                  ' 20 - Hold
                    strSql &= " And DNHdr.Status = 20 "

                Case 50                  ' 50 - Cancelled
                    strSql &= " And DNHdr.Status = 50 "

                Case 65                  ' 65 - Closed
                    strSql &= " And DNHdr.Status = 65 "

                Case Else       ' ALL
                    ' DO Nothing
            End Select
            '' -- End - Status ----------------------------------------

            '' -- Selection Criteria ----------------------------------
            '' Party
            strSql &= FrontObject.GetMultiSelectionHelp("DNHdr.AssoID ", Trim(arrParamString(81)))
            strSql &= FrontObject.GetMultiSelectionHelp("DNHdr.AssoID ", Trim(arrParamString(82)))
            strSql &= FrontObject.GetMultiSelectionHelp("DNHdr.AssoID ", Trim(arrParamString(83)))

            strSql &= " Order By DnHdr.pRowID Desc"
            ' --------------------------------------------------------

            Dataset = CommonFxn.GetData(strSql)
            FillData = Dataset.Tables(0)

            ' --- To Compute Total Number of Pages --------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(Dataset.Tables(0).Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' ----------------------------------------------------------
        End Function
        Public Sub FillGrid()
            

            If IsNothing(DtHdr) Then Exit Sub
            If DtHdr.Rows.Count < 1 Then Exit Sub

            Dim strSql, strValue, strAnchorDebitEntry, strAnchorInvoiceEntry, strAnchorAWBEntry, strAnchorVesselEntry, strDebitRowID As String
            Dim intLoop, intStartRow, j, k, intRework As Integer
            Dim blnApprove, blnDelete, blnDebitNoteRepeat, blnShowClaim As Boolean

            blnApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020")
            blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")
            blnShowClaim = Val(CommonFxn.GetValidationValue(51)) > 0

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            ' ---------------- Heading -----------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap colspan='9' align='center' valign='middle' class='silver BorderLeftSilver BorderRightSilver BorderBottomWhite BorderTopSilver Bold XXSmall'>Debit Note Details</td>")
            Response.Write("<td nowrap colspan='4' align='center' valign='middle' class='silver BorderRightWhite BorderBottomWhite BorderTopSilver Bold XXSmall'>Item Details</td>")

            If (blnApprove Or blnDelete) And DtHdr.Rows.Count > 0 Then
                Response.Write("<td rowspan='2' valign='middle' align='center' class='silver BorderRightSilver BorderTopSilver Bold XXSmall'>Select")
                Response.Write("<br /><input type='checkbox' id='chkAll' name='chkAll' value='1' onclick=SetArrayNValueByID('chkRemAdd','chk',this.checked,'hdCheckBoxCount',true) />")
                Response.Write("</td>")
            End If
            Response.Write("</tr>")

            Response.Write("<tr>")
            '===========DN Details===================================
            Response.Write("<td align='center' valign='middle' class='silver BorderLeftSilver BorderRightWhite'>&nbsp;</td>")
            Response.Write("<td colspan='2' nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Number</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Date</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightSilver Bold XXSmall'>Debit Note </br>Amount</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Order Type</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Party</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Invoice No.</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightSilver Bold XXSmall'>Invoice Amount</td>")
            '========================================================

            '=========Item Details===================================
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Item Description</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Qty</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Rate</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Amount</td>")
            Response.Write("</tr>")
            '========================================================
            ' ------------------------------------------------------------------------------------------

            ' ---------------------------- Columns Value -----------------------------------------------
            strDebitRowID = ""
            intStartRow = (intSelectedPage * intPageSize)
            For j = intStartRow To DtHdr.Rows.Count - 1
                If j = 0 Then blnDebitNoteRepeat = True
                blnDebitNoteRepeat = DtHdr.Rows(j).Item("pRowID") = Trim(strDebitRowID)

                If j >= ((intSelectedPage + 1) * intPageSize) Then Exit For
                ' -- Load PO Item Details ------------------------------------------
                strSql = " SELECT DnDtl.pRowID,Dndtl.ItemId,iMst.ItemDescr,DnDtl.Rate,DnDtl.Qty,DnDtl.Amount FROM VPODNHDR DnHdr " & _
                     " Inner Join VPODNDtl DnDtl on DnDtl.VpoDnhdrID=DNHdr.ProwId " & _
                     " Inner Join vwMaterialmst iMst  on iMst.pRowId=DnDtl.ItemID " & _
                     " Where DnHdr.pRowID='" & DtHdr.Rows(j).Item("pRowId") & "' " & _
                     " Order By DnDtl.pRowID "
                Dataset = CommonFxn.GetData(strSql)
                dtDtl = Dataset.Tables(0)
                'strAnchorDebitEntry = "javascript:jsCallMasterForm(" & Chr(34) & "VENDORDEBITNOTE_ENTRY" & Chr(34) & "," & Chr(34) & Trim(DtHdr.Rows(j).Item("pRowID")) & Chr(34) & "," & Trim(DtHdr.Rows(j).Item("InvHdrId")) & "," & Chr(34) & strOptionID & Chr(34) & ")"
                strAnchorDebitEntry = "javascript:jsCallMasterForm(" & Chr(34) & "VENDORDEBITNOTE_ENTRY" & Chr(34) & "," & Chr(34) & Trim(DtHdr.Rows(j).Item("pRowID")) & Chr(34) & "," & Chr(34) & Trim(DtHdr.Rows(j).Item("InvHdrId")) & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & ")"
                ' ------------------------------------------------------------------
                Response.Write("<tr>")

                ' Icon
                strValue = FrontObject.PurchaseOrderStatus(Val(DtHdr.Rows(j).Item("Status")), FrontCommon.StatusType.Caption)
                Response.Write("<td nowrap  rowspan='" & dtDtl.Rows.Count & "' align='center' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver XXSmall'>")
                Response.Write("    <img title='" & strValue & "' alt='" & strValue & "' src='" & FrontObject.PurchaseOrderStatus(Val(DtHdr.Rows(j).Item("Status"))) & "' />")
                Response.Write("</td>")

                ' Temp DN No.
                Response.Write("<td nowrap rowspan='" & dtDtl.Rows.Count & "' align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorDebitEntry & "'>" & FrontObject.removeZeros(Trim(DtHdr.Rows(j).Item("pRowID")), 3) & "</a>")
                Response.Write("&nbsp;</td>")

                ' DN No.
                Response.Write("<td nowrap rowspan='" & dtDtl.Rows.Count & "' align='left' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorDebitEntry & "'>" & Trim(DtHdr.Rows(j).Item("DNNo")) & "</a>")
                Response.Write("&nbsp;</td>")



                ' DN Date
                Response.Write("<td nowrap rowspan='" & dtDtl.Rows.Count & "' align='left' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorDebitEntry & "'>" & CommonFxn.DateCheck.DateToString(DtHdr.Rows(j).Item("DNDt"), intDtFormat, True) & "</a>")
                Response.Write("&nbsp;</td>")


                ' Debit Amount
                Response.Write("<td nowrap rowspan='" & dtDtl.Rows.Count & "' align='right' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorDebitEntry & "'> " & Format(DtHdr.Rows(j).Item("DNAmount"), "##,##0.00") & "</a>")
                Response.Write("&nbsp;</td>")

                ' Order Type
                Response.Write("<td nowrap rowspan='" & dtDtl.Rows.Count & "' align='left' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorDebitEntry & "'>" & Trim(DtHdr.Rows(j).Item("OrderType")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Party
                Response.Write("<td nowrap rowspan='" & dtDtl.Rows.Count & "' align='left' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorDebitEntry & "'>" & Trim(DtHdr.Rows(j).Item("Party")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Invoice No
                Response.Write("<td nowrap rowspan='" & dtDtl.Rows.Count & "' align='left' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorDebitEntry & "'>" & Trim(DtHdr.Rows(j).Item("InvoiceNO")) & "</a>")
                Response.Write("&nbsp;</td>")



                ' Invoice Amount
                Response.Write("<td nowrap rowspan='" & dtDtl.Rows.Count & "' align='right' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorDebitEntry & "'> " & Format(DtHdr.Rows(j).Item("InvAmount"), "##,##0.00") & "</a>")
                Response.Write("&nbsp;</td>")

                For k = 0 To dtDtl.Rows.Count - 1
                    ' ItemRef
                    Response.Write("<td  align='right' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                    Response.Write("<a class='questions' href='" & strAnchorDebitEntry & "'>" & dtDtl.Rows(k).Item("ItemDescr") & "</a>")
                    Response.Write("&nbsp;</td>")

                    'Item Qty
                    Response.Write("<td  align='right' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                    Response.Write("<a class='questions' href='" & strAnchorDebitEntry & "'>" & dtDtl.Rows(k).Item("Qty") & " </a>")
                    Response.Write("&nbsp;</td>")

                    'Item Rate
                    Response.Write("<td  align='right' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                    Response.Write("<a class='questions' href='" & strAnchorDebitEntry & "'>" & dtDtl.Rows(k).Item("Rate") & " </a>")
                    Response.Write("&nbsp;</td>")

                    'Item Amount
                    Response.Write("<td nowrap  align='right' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                    Response.Write("<a class='questions' href='" & strAnchorDebitEntry & "'>" & Format(dtDtl.Rows(k).Item("Amount"), "##,##0.00") & "</a>")
                    Response.Write("&nbsp;</td>")
                    ' Remove Checkbox
                    If Not blnDebitNoteRepeat And k = 0 Then
                        If (blnApprove Or blnDelete) Then
                            Response.Write("<td nowrap rowspan='" & dtDtl.Rows.Count & "' align='center' valign='top' class='BorderRightSilver BorderTopSilver XXSmall'>")
                            Response.Write("<input type='checkbox' id='chkRemAdd_" & j & "' name='chkRemAdd_" & j & "' value='" & DtHdr.Rows(j).Item("pRowID") & "' />")
                            Response.Write("</td></tr>")
                        End If

                    End If
                    Response.Write("</tr>")
                Next

                strDebitRowID = Trim(DtHdr.Rows(j).Item("pRowID"))
                If Trim(DtHdr.Rows(j).Item("Status")) > 0 Then intRework += 1
                'Response.Write("</tr>")
            Next

            Response.Write("<tr><td class='FourPX BorderTopSilver' colspan='" & (22 + IIf(blnShowClaim, 1, 0) + IIf(blnApprove Or blnDelete, 1, 0)) & "'>")
            Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='" & dtDtl.Rows.Count & "' /></td></tr>")
            Response.Write("</table>")

            Response.Write(" <table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            Response.Write("<td nowrap align='left' class='questext2'>")
            Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(0) & "' />" _
                                                   & " &nbsp;" & FrontObject.PurchaseOrderStatus(0, BuyerEaseBH.FrontCommon.StatusType.Caption) & ";&nbsp;")
            Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(20) & "' />" _
                & " &nbsp;" & FrontObject.PurchaseOrderStatus(20, BuyerEaseBH.FrontCommon.StatusType.Caption) & ";&nbsp;")
            Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(65) & "' />" _
                & " &nbsp;" & FrontObject.PurchaseOrderStatus(65, BuyerEaseBH.FrontCommon.StatusType.Caption) & ";&nbsp;")
            Response.Write("&nbsp;<img src='" & FrontObject.PurchaseOrderStatus(50) & "' />" _
                & " &nbsp;" & FrontObject.PurchaseOrderStatus(50, BuyerEaseBH.FrontCommon.StatusType.Caption) & ";&nbsp;")

            Response.Write("</td>")
            Response.Write("<td align='right' valign='top'>")

            'btnRework.Visible = intRework > 0 And blnApprove
            'btnHold.Visible = blnApprove
            'btnCancel.Visible = blnApprove
            'btnClose.Visible = blnApprove
            'btnRemove.Visible = blnDelete

            If blnApprove Then
                Response.Write("<input type='button' id='btnHold' name='btnHold' value='Hold' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick='javascript:BulkAction(20," & Chr(34) & "Hold" & Chr(34) & ")' />&nbsp;")
            End If
            If blnApprove Then
                Response.Write("<input type='button' id='btnCancel' name='btnCancel' value='Cancel' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick='javascript:BulkAction(50," & Chr(34) & "Cancel" & Chr(34) & ");' />&nbsp;")
            End If
            If blnApprove Then
                Response.Write("<input type='button' id='btnClose' name='btnClose' value='Close' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick='javascript:BulkAction(65," & Chr(34) & "Close" & Chr(34) & ");' />&nbsp;")
            End If
            If intRework > 0 And blnApprove Then
                Response.Write("<input type='button' id='btnRework' name='btnRework' value='Rework' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick='javascript:BulkAction(0," & Chr(34) & "Rework" & Chr(34) & ");' />&nbsp;")
            End If
            If blnDelete Then
                Response.Write("<input type='button' id='btnRemove' name='btnRemove' value='Remove' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick='javascript:BulkAction(7," & Chr(34) & "Remove" & Chr(34) & ");' />&nbsp;")
            End If

            Response.Write("&nbsp;")
            Response.Write("</td")
            Response.Write("</tr>")
            Response.Write(" </table>")

        End Sub
#End Region

#Region " Delete, Cancel, Close, Rework "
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
                    strQry = POFxn.RemoveDeVendorbitNote(arrCheck(i))
                ElseIf iAction = 20 Or iAction = 0 Or iAction = 50 Or iAction = 65 Then
                    strQry = POFxn.SaveVendoDebitNoteStatus(arrCheck(i), iAction)
                End If

                strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") _
                   & IIf(Trim(strQry) <> "", 0, 1) & "`" & FrontObject.removeZeros(arrCheck(i), 3)


            Next
            DtHdr = FillData()
        End Sub
        'Protected Sub btnRemove_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnRemove.ServerClick, btnCancel.ServerClick, btnClose.ServerClick, btnHold.ServerClick, btnRework.ServerClick
        '    Dim strTemp, arrCheck() As String
        '    Dim i As Integer

        '    strTemp = Request("chkRemAdd")
        '    If Trim(strTemp) = "" Then Exit Sub
        '    arrCheck = Split(strTemp, ",")
        '    For i = 0 To arrCheck.Length - 1
        '        If UCase(sender.id) = "BTNREMOVE" Then
        '            strTemp = POFxn.RemoveDebitNote(arrCheck(i))
        '        Else
        '            strTemp = POFxn.SaveDebitNoteStatus(arrCheck(i), IIf(UCase(sender.id) = "BTNCANCEL", "50", IIf(UCase(sender.id) = "BTNCLOSE", "65", IIf(UCase(sender.id) = "BTNHOLD", "20", "00"))))
        '        End If
        '        strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") _
        '            & IIf(Trim(strTemp) <> "", 0, 1) & "`" & FrontObject.removeZeros(arrCheck(i), 3)
        '    Next
        '    dtDtl = FillData()

        'End Sub
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('VENDORDEBITNOTENAV', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)

            '----- Global Variable Intialization for C1 Wondow Object ---------------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '------------------------------------------------------------------------

            '----- Page Load ---------------------------------------------------------
            sbScript.Append("function pload()" & vbNewLine)
            sbScript.Append(" {" & vbNewLine)
            If Trim(strRemoveStatus) <> "" Then
                sbScript.Append("   setTimeout('jsShowRemoveList(" & Chr(34) & FrontObject.FixURL(Trim(strRemoveStatus), False) & Chr(34) & ")', 500);" & vbNewLine)
            End If
            sbScript.Append(" }" & vbNewLine)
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
            sbScript.Append("   if(!confirm('Are you sure to ' + sAction + ' the selected Commission Note(s)?')) return;" & vbNewLine)

            sbScript.Append("   SetValueByID('hdBulkActionType', '', iAction);" & vbNewLine)
            sbScript.Append("   SetValueByID('hdBulkActionParameter', '', str);" & vbNewLine)
            sbScript.Append("   SetAttributeByID('" & btnBulkUpdate.ClientID & "', '', 'click', '');" & vbNewLine)
            sbScript.Append("   return;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            sbScript.Append(" function CallEntry()" & vbNewLine)
            sbScript.Append("       {" & vbNewLine)
            sbScript.Append("       if(IsBlank(GetValueByID('txtInvNO'))) return;" & vbNewLine)
            sbScript.Append("           SetValueByID('txtAssoName','','');" & vbNewLine)
            sbScript.Append("           var strInvId=GetValueByID('hdInvID');" & vbNewLine)
            sbScript.Append("        javascript:jsCallMasterForm(" & Chr(34) & "VENDORDEBITNOTE_ENTRY" & Chr(34) & "," & Chr(34) & Chr(34) & "," & "strInvId" & "," & Chr(34) & strOptionID & Chr(34) & ")" & vbNewLine)
            sbScript.Append("       return;" & vbNewLine)
            sbScript.Append("       }" & vbNewLine)
            ' ----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
    End Class

End Namespace