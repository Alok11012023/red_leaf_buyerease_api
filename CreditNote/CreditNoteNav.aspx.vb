Namespace BuyerEaseBH

    Partial Class CreditNoteNav
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public Dataset As New DataSet
        Public dtDtl, DtHdr As DataTable

        Public strOptionID, strRemoveStatus, strParamString, strParamText, arrParamString(), strValue As String
        Public intDtFormat, intMode As Integer
        Public intPageSize, intSelectedPage, intTotalPages, intCanDelete As Integer
        Public blnAssoCiate As Boolean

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
            blnAssoCiate = CommonFxn.User.ContactType = 21
            ' ---------------------------------------------------------------------------
            strSql = " Select Hdr.pROwID,Isnull(Hdr.CANo,'') as CNNO,Hdr.CADt ,Isnull(Agent.DisplayName,'') as Agent, " & _
               " ISNULL(Comp.DisplayName,'') as Company,Hdr.Status,Isnull(Hdr.AssoId,'') AssoID " & _
               " From CANoteHdr Hdr Inner Join AssoHeader Agent on Agent.pRowID=Hdr.AssoID and Agent.AssociateTypeId='21' " & _
               " Inner Join AssoHeader Comp on Comp.pRowID=Hdr.CompanyID and Comp.AssociateTypeId='91'  Where 1=1 "

            If blnAssoCiate Then strSql &= " And Hdr.AssoID='" & CommonFxn.User.ContactID & "'"
            

            ' -- Quick Search ----------------------------------------
            If Trim(txtSearch.Value) <> "" Or Trim(arrParamString(47)) <> "" Then
                strValue = IIf(Trim(txtSearch.Value) <> "", Trim(txtSearch.Value), Trim(arrParamString(47)))
                strSql &= " And ( Hdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or Hdr.pRowID Like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                    " Or ISNULL(Hdr.CANo,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Agent.DisplayName,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Comp.DisplayName,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%'  ) "
            End If
            ' --------------------------------------------------------

            ' == Advance Search ============================================================================
            ' -- Period ----------------------------------------------
            strValue = ""
            If InStr("__1__", "_" & Format(Val(arrParamString(24)), "0") & "_") > 0 Then
                strValue = IIf(Val(arrParamString(24)) = 99, "Hdr.recAddDt", IIf(Val(arrParamString(24)) = 98, "Hdr.recDt", "Hdr.CADt"))
                strSql &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
            End If
            '' -- End - Period ----------------------------------------


            ' -- Status ----------------------------------------------
            Select Case Val(arrParamString(26))
                Case 1                  ' 0 - In Progress
                    strSql &= " And Hdr.Status = 0 "
                Case 18                  ' 18 - Hold
                    strSql &= " And Hdr.Status = 18 "
                Case 50                  ' 50 - Cancelled
                    strSql &= " And Hdr.Status = 50 "

                Case 65                  ' 65 - Closed
                    strSql &= " And Hdr.Status = 65 "

                Case 70                  ' 65 - Approved
                    strSql &= " And Hdr.Status = 70 "

                Case Else       ' ALL
                    ' DO Nothing
            End Select
            '' -- End - Status ----------------------------------------


            ' '' -- Selection Criteria ----------------------------------
            ' '' Agent
            strSql &= FrontObject.GetMultiSelectionHelp("Hdr.AssoID ", Trim(arrParamString(81)))


            strSql &= " Order By Hdr.pRowID Desc"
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

            Dim strSql, strValue, strAnchorCNEntry, strAnchorInvoiceEntry, strAnchorAWBEntry, strAnchorVesselEntry, strCNRowID As String
            Dim intLoop, intStartRow, j, k, intRework As Integer
            Dim blnApprove, blnDelete, blnCNRepeat As Boolean

            blnApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020")
            blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            ' ---------------- Heading -----------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap colspan='7' align='center' valign='middle' class='silver BorderLeftSilver BorderRightSilver BorderBottomWhite BorderTopSilver Bold XXSmall'>Commission Note Details</td>")
            Response.Write("<td nowrap colspan='5' align='center' valign='middle' class='silver BorderRightWhite BorderBottomWhite BorderTopSilver Bold XXSmall'>Invoice Details</td>")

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
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightSilver Bold XXSmall'>Company</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightSilver Bold XXSmall'>Agent</td>")
            '========================================================

            '=========Item Details===================================
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Invoice No.</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Invoice Value</td>")
            Response.Write("<td nowrap align='center' colspan='2' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Commission Value</td>")
            Response.Write("<td nowrap align='center' colspan='2' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Payment</td>")
            Response.Write("</tr>")
            '========================================================
            ' ----------------------------Column Value--------------------------------------------------------------
            strCNRowID = ""
            intStartRow = (intSelectedPage * intPageSize)
            For j = intStartRow To DtHdr.Rows.Count - 1
                If j = 0 Then blnCNRepeat = True
                blnCNRepeat = DtHdr.Rows(j).Item("pRowID") = Trim(strCNRowID)

                If j >= ((intSelectedPage + 1) * intPageSize) Then Exit For
                ' -- Load PO Item Details ------------------------------------------
                strSql = " Select CANoteDtl.pRowID,CDtl.InvHdrId,Isnull(CDtl.InvoiceNo,'') as InvoiceNo,Isnull(CDtl.InvAmount,0) as " & _
                " InvAmount, Isnull(CANoteDtl.CalcCAAmount,0) as CnAmount,Isnull(CANoteDtl.CAAmount,0) PaymentTD, " & _
                "CurrencyDescr_Inv = (Case ISNULL(gdCurr_Inv.Abbrv,'') When '' Then ISNULL(gdCurr_Inv.MainDescr,'') Else ISNULL(gdCurr_Inv.Abbrv,'') End), " & _
                "CurrencyDescr_Note = (Case ISNULL(gdCurr_Note.Abbrv,'') When '' Then ISNULL(gdCurr_Note.MainDescr,'') Else ISNULL(gdCurr_Note.Abbrv,'') End) " & _
                " from CANoteDtl Inner Join AgentCommissionDtl CDtl on  CDtl.InvHdrID=CANoteDtl.InvHdrID " & _
                "Inner Join CANoteHdr on  CANoteHdr.pRowID=CANoteDtl.CANoteHdrID  " & _
                "Left Join GenMst gdCurr_Inv on gdCurr_Inv.pGenRowID = CDtl.CurrencyID " & _
                "Left Join GenMst gdCurr_Note on gdCurr_Note.pGenRowID = CANoteHdr.CurrencyID " & _
                " Where CANoteHdrID='" & DtHdr.Rows(j).Item("pRowId") & "'" & _
                     " Order By CANoteDtl.pRowID "
                Dataset = CommonFxn.GetData(strSql)
                dtDtl = Dataset.Tables(0)
                strAnchorCNEntry = "javascript:jsCallMasterForm(" & Chr(34) & "AGENTNOTE_ENTRY" & Chr(34) & "," & Chr(34) & Trim(DtHdr.Rows(j).Item("pRowID")) & Chr(34) & "," & Chr(34) & Trim(DtHdr.Rows(j).Item("AssoID")) & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & ",1)"

                ' ------------------------------------------------------------------
                Response.Write("<tr>")

                ' Icon
                strValue = FrontObject.CommonStatus(Val(DtHdr.Rows(j).Item("Status")), FrontCommon.StatusType.Caption, "CA")
                Response.Write("<td nowrap  rowspan='" & dtDtl.Rows.Count & "' align='center' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver XXSmall'>")
                Response.Write("    <img title='" & strValue & "' alt='" & strValue & "' src='" & FrontObject.CommonStatus(Val(DtHdr.Rows(j).Item("Status")), sType:="CA") & "' />")
                Response.Write("</td>")

                ' Temp CN No.
                Response.Write("<td nowrap rowspan='" & dtDtl.Rows.Count & "' align='center' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorCNEntry & "'>" & FrontObject.removeZeros(Trim(DtHdr.Rows(j).Item("pRowID")), 3) & "</a>")
                Response.Write("&nbsp;</td>")

                ' CN No.
                Response.Write("<td nowrap rowspan='" & dtDtl.Rows.Count & "' align='left' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorCNEntry & "'>" & Trim(DtHdr.Rows(j).Item("CNNO")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' DN Date
                Response.Write("<td nowrap rowspan='" & dtDtl.Rows.Count & "' align='left' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorCNEntry & "'>" & CommonFxn.DateCheck.DateToString(DtHdr.Rows(j).Item("CADt"), intDtFormat, True) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Company
                Response.Write("<td nowrap rowspan='" & dtDtl.Rows.Count & "' align='left' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorCNEntry & "'>" & Trim(DtHdr.Rows(j).Item("Company")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Agent
                Response.Write("<td nowrap rowspan='" & dtDtl.Rows.Count & "' align='left' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorCNEntry & "'>" & Trim(DtHdr.Rows(j).Item("Agent")) & "</a>")
                Response.Write("&nbsp;</td>")

                For k = 0 To dtDtl.Rows.Count - 1
                    strAnchorInvoiceEntry = "javascript:jsCallMasterForm(" & Chr(34) & "INVE" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(k).Item("InvHdrId")) & Chr(34) & ")"
                    ' Invoice No
                    Response.Write("<td  align='right' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                    Response.Write("<a class='questions' href='" & strAnchorInvoiceEntry & "'>" & dtDtl.Rows(k).Item("InvoiceNo") & "</a>")
                    Response.Write("&nbsp;</td>")

                    ' Invoice Value
                    Response.Write("<td  align='right' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                    Response.Write("<a class='questions' href='" & strAnchorInvoiceEntry & "'>" & Math.Round(dtDtl.Rows(k).Item("InvAmount"), 2) & "</a>")
                    Response.Write("&nbsp;</td>")

                    ' Commission
                    Response.Write("<td width='1%'  align='right' valign='top' class='BorderTopSilver XXSmall'>")
                    Response.Write("<a class='questions' href='" & strAnchorInvoiceEntry & "'>" & Trim(dtDtl.Rows(k).Item("CurrencyDescr_Inv")) & "</a>&nbsp;</td>")

                    Response.Write("<td  align='right' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                    Response.Write("<a class='questions' href='" & strAnchorInvoiceEntry & "'>" & Math.Round(dtDtl.Rows(k).Item("CnAmount"), 2) & "</a>")
                    Response.Write("&nbsp;</td>")

                    ' Payment T-D
                    Response.Write("<td width='1%'  align='right' valign='top' class='BorderTopSilver XXSmall'>")
                    Response.Write("<a class='questions' href='" & strAnchorInvoiceEntry & "'>" & Trim(dtDtl.Rows(k).Item("CurrencyDescr_Note")) & "</a>&nbsp;</td>")
                    Response.Write("<td  align='right' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                    Response.Write("<a class='questions' href='" & strAnchorInvoiceEntry & "'>" & Math.Round(dtDtl.Rows(k).Item("PaymentTD"), 2) & "</a>")
                    Response.Write("&nbsp;</td>")

                    ' Remove Checkbox
                    If Not blnCNRepeat And k = 0 Then
                        If (blnApprove Or blnDelete) Then
                            Response.Write("<td nowrap rowspan='" & dtDtl.Rows.Count & "' align='center' valign='top' class='BorderRightSilver BorderTopSilver XXSmall'>")
                            Response.Write("<input type='checkbox' id='chkRemAdd_" & j & "' name='chkRemAdd_" & j & "' value='" & DtHdr.Rows(j).Item("pRowID") & "' />")
                            Response.Write("</td></tr>")
                        End If

                    End If
                    Response.Write("</tr>")
                Next

                strCNRowID = Trim(DtHdr.Rows(j).Item("pRowID"))
                If Trim(DtHdr.Rows(j).Item("Status")) > 0 Then intRework += 1
            Next
            Response.Write("<tr><td class='FourPX BorderTopSilver' colspan='" & (22 + 0 + IIf(blnApprove Or blnDelete, 1, 0)) & "'>")
            Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='" & DtHdr.Rows.Count & "' /></td></tr>")
            Response.Write("</table>")

            Response.Write(" <table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            Response.Write("<td nowrap align='left' class='questext2'>")
            Response.Write("&nbsp;<img src='" & FrontObject.CommonStatus(0, sType:="CA") & "' />" _
                                                   & " &nbsp;" & FrontObject.CommonStatus(0, BuyerEaseBH.FrontCommon.StatusType.Caption, "CA") & ";&nbsp;")
            Response.Write("&nbsp;<img src='" & FrontObject.CommonStatus(20, sType:="CA") & "' />" _
                & " &nbsp;" & FrontObject.CommonStatus(20, BuyerEaseBH.FrontCommon.StatusType.Caption, "CA") & ";&nbsp;")
            Response.Write("&nbsp;<img src='" & FrontObject.CommonStatus(65, sType:="CA") & "' />" _
                & " &nbsp;" & FrontObject.CommonStatus(65, BuyerEaseBH.FrontCommon.StatusType.Caption, "CA") & ";&nbsp;")
            Response.Write("&nbsp;<img src='" & FrontObject.CommonStatus(70, sType:="CA") & "' />" _
                & " &nbsp;" & FrontObject.CommonStatus(70, BuyerEaseBH.FrontCommon.StatusType.Caption, "CA") & ";&nbsp;")
            Response.Write("&nbsp;<img src='" & FrontObject.CommonStatus(50, sType:="CA") & "' />" _
                & " &nbsp;" & FrontObject.CommonStatus(50, BuyerEaseBH.FrontCommon.StatusType.Caption, "CA") & ";&nbsp;")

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
                    strQry = POFxn.RemoveAgentCommissionNote(arrCheck(i))
                ElseIf iAction = 20 Or iAction = 0 Or iAction = 50 Or iAction = 65 Or iAction = 70 Then
                    strQry = POFxn.SaveAgentCommissionNoteStatus(arrCheck(i), iAction)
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
            sbScript.Append(" InitJS('CreditNoteNav', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)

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
            sbScript.Append("           var strReturnValues=GetValueByID('hdInvID');" & vbNewLine)
            sbScript.Append("           var arrayrow = strReturnValues.split('|'); " & vbNewLine)
            sbScript.Append("           var strAssoID=arrayrow[1]; " & vbNewLine)
            sbScript.Append("           var strCompanyID=arrayrow[0]; " & vbNewLine)
            sbScript.Append("        javascript:jsCallMasterForm(" & Chr(34) & "AGENTNOTE_ENTRY" & Chr(34) & "," & Chr(34) & Chr(34) & "," & "strCompanyID" & "," & Chr(34) & strOptionID & Chr(34) & ",0," & "strAssoID" & ")" & vbNewLine)
            sbScript.Append("       return;" & vbNewLine)
            sbScript.Append("       }" & vbNewLine)
            ' ----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
    End Class

End Namespace