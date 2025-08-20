Namespace BuyerEaseBH

    Partial Class CommissionReceiptNav
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public Dataset As New DataSet
        Public dtDtl, dtInvoice As DataTable
        Public TaxStatus As Boolean = False
        Public strOptionID, strRemoveStatus, strParamString, strParamText, arrParamString(), strValue, strVal As String
        Public intDtFormat, intMode As Integer
        Public intPageSize, intSelectedPage, intTotalPages, intCanDelete As Integer

#Region " Page Load "
        Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
            Dim intLoop As Integer
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            TaxStatus = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~93~01")) > 0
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
            dtDtl = FillData()
            intMode = IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011"), 2, IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001"), 1, 0))
            ErrorCode2Msg()

            Me.Title = "Commission Receipt(s)"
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
            strSql = "Select DNRcptHdr.pRowID, DNRcptHdr.RcptDt, DNRcptHdr.RcptAmount,  " & _
               IIf(TaxStatus = False, " DNRcptHdr.UnadjustedAmount, ", " isnull(DNRcptHdr.TaxAmount,0) TaxAmount,DNRcptHdr.UnadjustedAmount as TotalAmount,convert(numeric(18,2),(CASE WHEN DNRcptHdr.NetAmount IS NULL THEN isnull(DNRcptHdr.UnadjustedAmount,0) else isnull(DNRcptHdr.NetAmount ,0) END )) UnadjustedAmount , ") & _
               " DNRcptHdr.RcptRemarks, " & _
                " DNRcptHdr.AssociateTypeID, Asso.DisplayName + ' ('+ sys.SubDescr +')' As RaisedTo, " & _
                " DNRcptHdr.AssoID, ISNULL(Asso.DisplayName,'') as AssoName, " & _
                " ISNULL(DNRcptHdr.CurrencyID,'') as CurrencyID, " & _
                " CurrencyDescr = (Case ISNULL(gdCurr.Abbrv,'') When '' Then ISNULL(gdCurr.MainDescr,'') Else ISNULL(gdCurr.Abbrv,'') End), " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ", DNRcptHdr.recAddDt) As recAddDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ", DNRcptHdr.recDt) As recDt, " & _
                " ISNULL(um.UserName,'') As recUserName, DNRcptHdr.Status " & _
                " From DNRcptHdr " & _
                " Inner Join sysData22 sys on sys.GenID='31' And sys.MainID='10' And sys.SubID = DNRcptHdr.AssociateTypeID " & _
                " Inner Join AssoHeader Asso On Asso.pRowID = DNRcptHdr.AssoID " & _
                " Left Join GenMst gdCurr on gdCurr.pGenRowID = DNRcptHdr.CurrencyID " & _
                " Left Join UserMaster um On um.pUserID = DNRcptHdr.recUser " & _
                " Where 1=1 "

            If strList <> "" Then strSql &= " And " & strList
            If CommonFxn.User.ContactType > 0 Then
                strSql &= " And Convert(int,DNRcptHdr.AssociateTypeID) = " & CommonFxn.User.ContactType & " " & _
                    " And DNRcptHdr.AssoID = '" & CommonFxn.User.ContactID & "' "
                If Trim(CommonFxn.User.AssoContactID) <> "" Then strSql &= " And DNRcptHdr.AssoContactID = '" & Trim(CommonFxn.User.AssoContactID) & "' "
            End If

            ' -- Quick Search ----------------------------------------
            If Trim(txtSearch.Value) <> "" Or Trim(arrParamString(47)) <> "" Then
                strValue = IIf(Trim(txtSearch.Value) <> "", Trim(txtSearch.Value), Trim(arrParamString(47)))
                strSql &= " And ( DNRcptHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or DNRcptHdr.pRowID Like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                    " Or ISNULL(DNRcptHdr.RcptAmount,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Asso.DisplayName,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(sys.SubDescr,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " /*Or ISNULL(GenDept.MainDescr,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(AssoBuy.DisplayName,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%'*/ " & _
                    " Or ISNULL(gdCurr.Abbrv,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(gdCurr.MainDescr,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(um.UserName,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " ) "
            End If
            ' --------------------------------------------------------

            ' == Advance Search ============================================================================
            ' -- Period ----------------------------------------------
            strValue = ""
            If InStr("__1__2__98__99__", "_" & Format(Val(arrParamString(24)), "0") & "_") > 0 Then
                ' 1 - Debit Note Date; 2 - Debit Note Due Date; 98 - Date of Modified; 99 - Date of Creation
                strValue = IIf(Val(arrParamString(24)) = 99, "DNRcptHdr.recAddDt", IIf(Val(arrParamString(24)) = 98, "DNRcptHdr.recDt", "DNRcptHdr.RcptDt"))
                strSql &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    " And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

            ElseIf Val(arrParamString(24)) > 10 And Val(arrParamString(24)) < 50 Then
                If Val(arrParamString(24)) > 40 Then                ' 41 - Debit Note Date; 42 - Debit Note Due Date
                    strValue = IIf(Val(arrParamString(24)) = 42, "DNHdr.DNDueDt", "DNHdr.DNDt")
                ElseIf Val(arrParamString(24)) > 30 Then            ' 32 - FCR Date; 33 - Payment Due Date; 34 - Document Sent Date; 35 - Document Receiving Date; 36 - Payment Date
                    strValue = IIf(Val(arrParamString(24)) = 36, "iHdr.PayDt", IIf(Val(arrParamString(24)) = 35, "iHdr.DocRcptDt", IIf(Val(arrParamString(24)) = 34, "iHdr.DocSentDt", IIf(Val(arrParamString(33)) = 33, "iHdr.PaymentDueDt", "iHdr.FCRDate"))))
                ElseIf Val(arrParamString(24)) > 20 Then            ' 21 - ETD; 22 - ETA; 23 - Sailed Out; 24 - In-store; 25 - AWB/BL Date
                    strValue = IIf(Val(arrParamString(24)) = 25, "vAWB.AwbDate", IIf(Val(arrParamString(24)) = 24, "VH.ActETA", IIf(Val(arrParamString(24)) = 23, "VH.ActETD", IIf(Val(arrParamString(24)) = 22, "VH.ETA", "VH.ActETD"))))
                Else                                                ' 11 - Date of Invoice; 12 - Date of Good Received; 13 - Date of Document Received; 14 - Ex-factory Date
                    strValue = IIf(Val(arrParamString(24)) = 14, "iHdr.ExFactoryDt", IIf(Val(arrParamString(24)) = 13, "iHdr.DcoumentRecDt", IIf(Val(arrParamString(24)) = 12, "iHdr.GoodRecDt", "iHdr.InvDt")))
                End If
                If Trim(strValue) <> "" Then
                    strSql &= " And DNRcptHdr.pRowID in (Select DNRcptDtl.RcptHdrID From DNRcptDtl " & _
                        " Inner Join DNDtl on DNDtl.pRowID = DNRcptDtl.DNDtlID " & _
                        " Inner Join DNHdr on DNHdr.pRowID = DNDtl.DNHdrID " & _
                        " Inner Join InvoiceHdr iHdr on iHdr.pRowID = DNDtl.InvHdrID " & _
                        " Inner Join VesselAwbDtl vAWB on vAWB.pRowID = iHdr.AWBNo " & _
                        " Inner Join VesselHeader VH on VH.pRowID = vAWB.VesselHdrID " & _
                        " Where DNRcptDtl.RcptHdrID = DNRcptHdr.pRowID " & _
                        "       And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        "       And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " " & _
                        "   ) "
                End If

            Else       ' ALL
                ' DO Nothing
            End If
            ' -- End - Period ----------------------------------------

            ' -- Status ----------------------------------------------
            Select Case Val(arrParamString(26))
                Case 0                  ' 0 - Open or 20 - On Hold
                    strSql &= " And DNRcptHdr.Status in (0,20) "

                Case 20                  ' 20 - Hold
                    strSql &= " And DNRcptHdr.Status = 20 "

                Case 50                  ' 50 - Cancelled
                    strSql &= " And DNRcptHdr.Status = 50 "

                Case 65                  ' 65 - Closed
                    strSql &= " And DNRcptHdr.Status = 65 "

                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - Status ----------------------------------------

            ' -- Selection Criteria ----------------------------------
            ' Customer
            strSql &= FrontObject.GetMultiSelectionHelp("Convert(int,DNRcptHdr.AssociateTypeID) = 1 And DNRcptHdr.AssoID ", Trim(arrParamString(81)))
            '            If Trim(arrParamString(81)) <> "" Then strSql &= " And Convert(int,DNRcptHdr.AssociateTypeID) = 1 And DNRcptHdr.AssoID " & IIf(InStr(Trim(LCase(arrParamString(81))), "null") > 0, " is null ", "in(" & Trim(arrParamString(81)) & ")")

            ' Vendor
            strSql &= FrontObject.GetMultiSelectionHelp("Convert(int,DNRcptHdr.AssociateTypeID) = 2 And DNRcptHdr.AssoID ", Trim(arrParamString(82)))
            '           If Trim(arrParamString(82)) <> "" Then strSql &= " And Convert(int,DNRcptHdr.AssociateTypeID) = 2 And DNRcptHdr.AssoID " & IIf(InStr(Trim(LCase(arrParamString(82))), "null") > 0, " is null ", "in(" & Trim(arrParamString(82)) & ")")

            ' Currency
            strSql &= FrontObject.GetMultiSelectionHelp("DNRcptHdr.CurrencyID ", Trim(LCase(arrParamString(83))))
            'If Trim(arrParamString(83)) <> "" Then strSql &= " and DNRcptHdr.CurrencyID " & IIf(InStr(Trim(LCase(arrParamString(83))), "null") > 0, " is null ", "in(" & Trim(arrParamString(83)) & ")")
            ' -- End - Selection Criteria ----------------------------
            ' == End - Advance Search ======================================================================

            strSql &= " Order By DNRcptHdr.pRowID Desc "
            ' --------------------------------------------------------

            Dataset = CommonFxn.GetData(strSql)
            FillData = Dataset.Tables(0)

            ' ---To Compute Total Number of Pages ----------------------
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

            Dim strSql, strValue, strAnchorReceiptEntry, strAnchorDebitEntry, strAnchorInvoiceEntry, strAnchorAWBEntry, strAnchorVesselEntry, strReceiptRowID, strDebitRowID As String
            Dim intLoop, intStartRow, j, intRework, iCheckbox As Integer
            Dim blnApprove, blnDelete, blnDebitNoteRepeat As Boolean        ' blnReceiptRepeat, , 

            blnApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020")
            blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")
            iCheckbox = 0
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            ' ---------------- Heading -----------------------------------------------------------------
            Response.Write("<tr>")
            If TaxStatus = False Then
                Response.Write("<td nowrap colspan='6' align='center' valign='middle' class='silver BorderLeftSilver BorderRightSilver BorderBottomWhite BorderTopSilver Bold XXSmall'>Receipt Details</td>")
                Response.Write("<td nowrap colspan='3' align='center' valign='middle' class='silver BorderRightSilver BorderBottomWhite BorderTopSilver Bold XXSmall'>Commission Note Details</td>")
            Else
                Response.Write("<td nowrap colspan='8' align='center' valign='middle' class='silver BorderLeftSilver BorderRightSilver BorderBottomWhite BorderTopSilver Bold XXSmall'>Receipt Details</td>")
                Response.Write("<td nowrap colspan='3' align='center' valign='middle' class='silver BorderRightSilver BorderBottomWhite BorderTopSilver Bold XXSmall'>Commission Note Details</td>")
            End If
            Response.Write("<td nowrap colspan='6' align='center' valign='middle' class='silver BorderRightWhite BorderBottomWhite BorderTopSilver Bold XXSmall'>Invoice Details</td>")
            Response.Write("<td nowrap colspan='2' align='center' valign='middle' class='silver BorderRightWhite BorderBottomWhite BorderTopSilver Bold XXSmall'>BL / AWB</td>")
            If TaxStatus = False Then
                Response.Write("<td nowrap colspan='2' align='center' valign='middle' class='silver BorderRightSilver BorderBottomWhite BorderTopSilver Bold XXSmall'>Vessel</td>")
            Else
                Response.Write("<td nowrap colspan='2' align='center' valign='middle' class='silver BorderRightSilver BorderBottomWhite BorderTopSilver Bold XXSmall'>Vessel</td>")
            End If
            If (blnApprove Or blnDelete) And dtDtl.Rows.Count > 1 Then
                Response.Write("<td rowspan='2' valign=middle align=center class='silver BorderRightSilver BorderTopSilver Bold XXSmall'>Select")
                Response.Write("<br /><input type='checkbox' id='chkSelectAll' name='chkSelectAll' value='1' onclick=SetArrayNValueByID('chkSelect','chk',this.checked,'hdCheckBoxCount',true) />")
                Response.Write("</td>")
            End If
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td nowrap colspan='2' align='center' valign='middle' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall'>Receipt<br />Number</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Date of<br />Receipt</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Received<br />From</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Receipt<br />Amount</td>")

            If TaxStatus = False Then
                Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightSilver Bold XXSmall'>Unadjusted<br />Amount</td>")
            Else
                Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightSilver Bold XXSmall'>Tax<br />Amount</td>")
                Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightSilver Bold XXSmall'>Total<br />Amount</td>")
                Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightSilver Bold XXSmall'>Unadjusted<br />Amount</td>")
            End If

            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Number</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Date</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightSilver Bold XXSmall'>Due Date</td>")

            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Number</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Date</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Invoice<br/> Amount</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Commission<br/>Amount</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Amount<br/>Received</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Amount<br/>Waived</td>")
            ' Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>LR</td>")

            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Number</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall' Bold XXSmall>Date</td>")

            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>Name</td>")
            Response.Write("<td nowrap align='center' valign='middle'  class='silver BorderRightSilver Bold XXSmall'>Sailed-out<br />Date</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------

            ' ---------------------------- Columns Value -----------------------------------------------
            strReceiptRowID = "" : strDebitRowID = ""
            intStartRow = (intSelectedPage * intPageSize)
            For j = intStartRow To dtDtl.Rows.Count - 1
                If j >= ((intSelectedPage + 1) * intPageSize) Then Exit For

                blnDebitNoteRepeat = False
                ' -- Load PO Item Details ------------------------------------------
                strSql = " Select ISNULL(DNRcptDtl.pRowID,'') As DtlID, ISNULL(DNRcptDtl.RcptAmount,0) As RcptAmount, ISNULL(DNRcptDtl.WaivedAmount,0) As WaivedAmount, " & _
                    " " & _
                    " ISNULL(DNHdr.pRowID,'') As DNHdrID, ISNULL(DNHdr.DNNo,'') As DNNo, ISNULL(DNHdr.DNRefNo,'') As DNRefNo, DNHdr.DNDt, DNHdr.DNDueDt, " & _
                    " ISNULL(DNDtl.pRowID,'') As DNDtlID, ISNULL(DNDtl.DNAmount,0) As DNAmount, " & _
                    " ISNULL(DNHdr.CurrencyID,'') As DNCurrencyID, " & _
                    " DNCurrencyDescr = (Case ISNULL(gdCurrDN.Abbrv,'') When '' Then ISNULL(gdCurrDN.MainDescr,'') Else ISNULL(gdCurrDN.Abbrv,'') End), " & _
                    " " & _
                    " ISNULL(dn.AssoID2,'') As AssoID2, ISNULL(AH.DisplayName,'') As Party, " & _
                    " ISNULL(dn.InvAmount,0) As InvAmount, ISNULL(dn.CommissionAmount,0) As CommissionAmount, " & _
                    " ISNULL(dn.CurrencyID,'') As CurrencyID, " & _
                    " CurrencyDescr = (Case ISNULL(gdCurr.Abbrv,'') When '' Then ISNULL(gdCurr.MainDescr,'') Else ISNULL(gdCurr.Abbrv,'') End), " & _
                    " " & _
                    " ISNULL(iHdr.pRowID,'') As InvoiceID, ISNULL(iHdr.InvNo,'') As InvNo, iHdr.InvDt, ISNULL(umLR.UserName,'') As LR, " & _
                    " ISNULL(vAwb.pRowID,'') as AWBID, ISNULL(vAwb.AWBNo,'') As AWBNo, vAwb.AWBDate, " & _
                    " ISNULL(VH.pRowID,'') as VesselID, ISNULL(VH.VesselDescr,'') As VesselDescr, VH.ETD, VH.ActETD " & _
                    " " & _
                    " From DNRcptHdr " & _
                    " Left Join DNRcptDtl on DNRcptDtl.RcptHdrID = DNRcptHdr.pRowID " & _
                    " Left Join DNDtl on DNDtl.pRowID = DNRcptDtl.DNDtlID " & _
                    " Left Join DNHdr on DNHdr.pRowID = DNDtl.DNHdrID " & _
                    " Left Join DNInvoiceDtl dn on DNHdr.AssociateTypeID = dn.AssociateTypeID " & _
                    "           And DNHdr.AssoID = dn.AssoID And DNDtl.InvHdrID = dn.InvHdrID " & _
                    " Left Join GenMst gdCurrDN on gdCurrDN.pGenRowID = DNHdr.CurrencyID " & _
                    " " & _
                    " Left Join InvoiceHdr iHdr on iHdr.pRowID=DNDtl.InvHdrID " & _
                    " Left Join VesselAwbDtl vAWB on Vawb.pRowID=iHdr.AwbNo " & _
                    " Left Join VesselHeader VH on VH.pRowID=Vawb.VesselHdrID " & _
                    " Left Join AssoHeader AH on AH.pRowID=dn.AssoId2 " & _
                    " Left Join SubTeamHeader umLR on umLR.pRowID=iHdr.LRID " & _
                    " Left Join GenMst gdCurr on gdCurr.pGenRowID=dn.CurrencyID " & _
                    " Where DNRcptHdr.pRowID = '" & Trim(dtDtl.Rows(j).Item("pRowID")) & "' " & _
                    " Order By DNHdr.pRowID, DNRcptDtl.pRowID "
                Dataset = CommonFxn.GetData(strSql)
                dtInvoice = Dataset.Tables(0)
                ' ------------------------------------------------------------------

                For intLoop = 0 To dtInvoice.Rows.Count - 1
                    '                     blnReceiptRepeat = dtDtl.Rows(j).Item("pRowID") = Trim(strReceiptRowID)
                    blnDebitNoteRepeat = dtInvoice.Rows(intLoop).Item("DNHdrID") = Trim(strDebitRowID) And intLoop > 0
                    'strAnchorReceiptEntry = "javascript:CallForm(" & Chr(34) & "DBNRCPT" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & ")"
                    strAnchorReceiptEntry = "javascript:jsCallMasterForm(" & Chr(34) & "CommissionReceiptEntry" & Chr(34) & ", " & Chr(34) & strOptionID & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & ")"
                    'jsCallMasterForm(, 301045000, jType, jType2, jRowID)
                    If Trim(dtInvoice.Rows(intLoop).Item("DtlID")) = "" Then
                        strAnchorDebitEntry = strAnchorReceiptEntry
                        strAnchorInvoiceEntry = strAnchorReceiptEntry
                        strAnchorAWBEntry = strAnchorReceiptEntry
                        strAnchorVesselEntry = strAnchorReceiptEntry
                    Else
                        strAnchorDebitEntry = "javascript:jsCallMasterForm(" & Chr(34) & "DEBITNOTE" & Chr(34) & ", " & Chr(34) & Trim(dtInvoice.Rows(intLoop).Item("DNHdrID")) & Chr(34) & ")"
                        'strAnchorDebitEntry = "javascript:CallForm(" & Chr(34) & "DBN" & Chr(34) & "," & Chr(34) & Trim(dtInvoice.Rows(intLoop).Item("DNHdrID")) & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & ")"
                        strAnchorInvoiceEntry = "javascript:jsCallMasterForm(" & Chr(34) & "INVE" & Chr(34) & ", " & Chr(34) & Trim(dtInvoice.Rows(intLoop).Item("InvoiceID")) & Chr(34) & ")"
                        'strAnchorInvoiceEntry = "javascript:CallForm(" & Chr(34) & "INVENT" & Chr(34) & "," & Chr(34) & Trim(dtInvoice.Rows(intLoop).Item("InvoiceID")) & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & ")"
                        ''strAnchorAWBEntry = "javascript:CallForm(" & Chr(34) & "AWB" & Chr(34) & "," & Chr(34) & Trim(dtInvoice.Rows(intLoop).Item("VesselID")) & Chr(34) & "," & Chr(34) & Trim(dtInvoice.Rows(intLoop).Item("AWBID")) & Chr(34) & ")"
                        strAnchorAWBEntry = "javascript:jsCallMasterForm(" & Chr(34) & "VESS_AWB" & Chr(34) & ", " & Chr(34) & Trim(dtInvoice.Rows(intLoop).Item("AWBID")) & Chr(34) & ", " & Chr(34) & Trim(dtInvoice.Rows(intLoop).Item("VesselID")) & Chr(34) & ", " & Chr(34) & "301034000" & Chr(34) & ")"
                        strAnchorVesselEntry = "javascript:jsCallMasterForm(" & Chr(34) & "VESS" & Chr(34) & ", " & Chr(34) & Trim(dtInvoice.Rows(intLoop).Item("VesselID")) & Chr(34) & ")"
                        'strAnchorVesselEntry = "javascript:CallForm(" & Chr(34) & "VESSEL" & Chr(34) & "," & Chr(34) & Trim(dtInvoice.Rows(intLoop).Item("VesselID")) & Chr(34) & ")"
                    End If

                    Response.Write("<tr>")
                    If intLoop = 0 Then
                        ' Icon
                        strValue = FrontObject.PurchaseOrderStatus(Val(dtDtl.Rows(j).Item("Status")), FrontCommon.StatusType.Caption)
                        Response.Write("<td nowrap rowspan='" & dtInvoice.Rows.Count & "' align='center' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver XXSmall'>")
                        Response.Write("    <img title='" & strValue & "' alt='" & strValue & "' src='" & FrontObject.PurchaseOrderStatus(Val(dtDtl.Rows(j).Item("Status"))) & "' />")
                        Response.Write("</td>")

                        ' Receipt No.
                        Response.Write("<td nowrap rowspan='" & dtInvoice.Rows.Count & "' align='left' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                        Response.Write("<a class='questions' href='" & strAnchorReceiptEntry & "'>" & FrontObject.removeZeros(dtDtl.Rows(j).Item("pRowID"), 3) & "</a>")
                        Response.Write("&nbsp;</td>")

                        ' Receipt Date
                        Response.Write("<td nowrap rowspan='" & dtInvoice.Rows.Count & "' align='left' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                        Response.Write("<a class='questions' href='" & strAnchorReceiptEntry & "'>" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("RcptDt"), intDtFormat, True) & "</a>")
                        Response.Write("&nbsp;</td>")

                        ' Received From
                        Response.Write("<td rowspan='" & dtInvoice.Rows.Count & "' align='left' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                        Response.Write("<a class='questions' href='" & strAnchorReceiptEntry & "'>" & Trim(dtDtl.Rows(j).Item("RaisedTo")) & "</a>")
                        Response.Write("&nbsp;</td>")

                        ' Received Amount
                        Response.Write("<td nowrap rowspan='" & dtInvoice.Rows.Count & "' align='right' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                        If dtDtl.Rows(j).Item("RcptAmount") > 0 Then Response.Write("<a class='questions' href='" & strAnchorReceiptEntry & "'>" & dtDtl.Rows(j).Item("CurrencyDescr") & " " & Format(dtDtl.Rows(j).Item("RcptAmount"), "##,##0.00") & "</a>")
                        Response.Write("&nbsp;</td>")

                        ' Unadjusted Amount
                        If TaxStatus = False Then
                            Response.Write("<td nowrap rowspan='" & dtInvoice.Rows.Count & "' align='right' valign='top' class='BorderRightSilver BorderTopSilver XXSmall'>")
                            If dtDtl.Rows(j).Item("UnadjustedAmount") > 0 Then Response.Write("<a class='questions' href='" & strAnchorReceiptEntry & "'>" & dtDtl.Rows(j).Item("CurrencyDescr") & " " & Format(dtDtl.Rows(j).Item("UnadjustedAmount"), "##,##0.00") & "</a>")
                            Response.Write("&nbsp;</td>")
                        Else

                            Response.Write("<td nowrap rowspan='" & dtInvoice.Rows.Count & "' align='right' valign='top' class='BorderRightSilver BorderTopSilver XXSmall'>")
                           
                                If (dtDtl.Rows(j).Item("TaxAmount") > 0) Then
                                    Response.Write("<a class='questions' href='" & strAnchorReceiptEntry & "'>" & dtDtl.Rows(j).Item("CurrencyDescr") & " " & Format(dtDtl.Rows(j).Item("TaxAmount"), "##,##0.00") & "</a>")
                                    Response.Write("&nbsp;</td>")
                                End If

                            Response.Write("<td nowrap rowspan='" & dtInvoice.Rows.Count & "' align='right' valign='top' class='BorderRightSilver BorderTopSilver XXSmall'>")
                            If dtDtl.Rows(j).Item("TotalAmount") > 0 Then Response.Write("<a class='questions' href='" & strAnchorReceiptEntry & "'>" & dtDtl.Rows(j).Item("CurrencyDescr") & " " & Format(dtDtl.Rows(j).Item("TotalAmount"), "##,##0.00") & "</a>")
                            Response.Write("&nbsp;</td>")

                            Response.Write("<td nowrap rowspan='" & dtInvoice.Rows.Count & "' align='right' valign='top' class='BorderRightSilver BorderTopSilver XXSmall'>")
                            If dtDtl.Rows(j).Item("UnadjustedAmount") > 0 Then Response.Write("<a class='questions' href='" & strAnchorReceiptEntry & "'>" & dtDtl.Rows(j).Item("CurrencyDescr") & " " & Format(dtDtl.Rows(j).Item("UnadjustedAmount"), "##,##0.00") & "</a>")
                            Response.Write("&nbsp;</td>")
                        End If
                    End If

                    ' DN No.
                    Response.Write("<td nowrap align='left' valign='top' class='BorderRight" & IIf(intLoop = 0, " BorderTopSilver", IIf(Not blnDebitNoteRepeat, " BorderTop", "")) & " XXSmall'>")
                    If Not blnDebitNoteRepeat Then
                        strValue = Trim(dtInvoice.Rows(intLoop).Item("DNNo"))
                        If Trim(strValue) = "" Then strValue = FrontObject.removeZeros(Trim(dtInvoice.Rows(intLoop).Item("DNHdrID")), 3)
                        If Trim(dtInvoice.Rows(intLoop).Item("DNRefNo")) <> "" Then strValue &= " (" & Trim(dtInvoice.Rows(intLoop).Item("DNRefNo")) & ")"

                        Response.Write("<a class='questions' href='" & strAnchorDebitEntry & "'>" & strValue & "</a>")
                    End If
                    Response.Write("&nbsp;</td>")

                    ' DN Date
                    Response.Write("<td nowrap align='left' valign='top' class='BorderRight" & IIf(intLoop = 0, " BorderTopSilver", IIf(Not blnDebitNoteRepeat, " BorderTop", "")) & " XXSmall'>")
                    If Not blnDebitNoteRepeat Then
                        Response.Write("<a class='questions' href='" & strAnchorDebitEntry & "'>" & CommonFxn.DateCheck.DateToString(dtInvoice.Rows(intLoop).Item("DNDt"), intDtFormat, True) & "</a>")
                    End If
                    Response.Write("&nbsp;</td>")

                    ' DN Due Date
                    Response.Write("<td nowrap align='left' valign='top' class='BorderRightSilver" & IIf(intLoop = 0, " BorderTopSilver", IIf(Not blnDebitNoteRepeat, " BorderTop", "")) & " XXSmall'>")
                    If Not blnDebitNoteRepeat Then
                        Response.Write("<a class='questions' href='" & strAnchorDebitEntry & "'>")
                        If Not IsDBNull(dtInvoice.Rows(intLoop).Item("DNDueDt")) Then
                            Response.Write(CommonFxn.DateCheck.DateToString(dtInvoice.Rows(intLoop).Item("DNDueDt"), intDtFormat, True))
                        ElseIf Not IsDBNull(dtInvoice.Rows(intLoop).Item("DNDt")) Then
                            Response.Write(CommonFxn.DateCheck.DateToString(dtInvoice.Rows(intLoop).Item("DNDt"), intDtFormat, True) & "<sup class='ErrorMessage'>*</sup>")
                        End If
                        Response.Write("</a>")
                    End If
                    Response.Write("&nbsp;</td>")

                    ' Invoice No
                    Response.Write("<td nowrap align='left' valign='top' class='BorderRight" & IIf(intLoop = 0, " BorderTopSilver", " BorderTop") & " XXSmall'>")
                    Response.Write("<a class='questions' href='" & strAnchorInvoiceEntry & "'>" & Trim(dtInvoice.Rows(intLoop).Item("InvNo")) & "</a>")
                    Response.Write("&nbsp;</td>")

                    ' Invoice Date
                    Response.Write("<td nowrap align='left' valign='top' class='BorderRight" & IIf(intLoop = 0, " BorderTopSilver", " BorderTop") & " XXSmall'>")
                    Response.Write("<a class='questions' href='" & strAnchorInvoiceEntry & "'>" & CommonFxn.DateCheck.DateToString(dtInvoice.Rows(intLoop).Item("InvDt"), intDtFormat, True) & "</a>")
                    Response.Write("&nbsp;</td>")

                    ' Invoice Amount
                    Response.Write("<td nowrap  align='right' valign='top' class='BorderRight" & IIf(intLoop = 0, " BorderTopSilver", " BorderTop") & " XXSmall'>")
                    If dtInvoice.Rows(intLoop).Item("InvAmount") > 0 Then Response.Write("<a class='questions' href='" & strAnchorInvoiceEntry & "'>" & dtInvoice.Rows(intLoop).Item("CurrencyDescr") & " " & Format(dtInvoice.Rows(intLoop).Item("InvAmount"), "##,##0.00") & "</a>")
                    Response.Write("&nbsp;</td>")

                    ' Commision Amount
                    Response.Write("<td nowrap align='right' valign='top' class='BorderRight" & IIf(intLoop = 0, " BorderTopSilver", " BorderTop") & " XXSmall'>")
                    If dtInvoice.Rows(intLoop).Item("DNAmount") > 0 Then Response.Write("<a class='questions' href='" & strAnchorInvoiceEntry & "'>" & dtInvoice.Rows(intLoop).Item("DNCurrencyDescr") & " " & Format(dtInvoice.Rows(intLoop).Item("DNAmount"), "##,##0.00") & "</a>")
                    Response.Write("&nbsp;</td>")

                    ' Received Amount
                    Response.Write("<td nowrap align='right' valign='top' class='BorderRight" & IIf(intLoop = 0, " BorderTopSilver", " BorderTop") & " XXSmall'>")
                    If dtInvoice.Rows(intLoop).Item("RcptAmount") > 0 Then Response.Write("<a class='questions' href='" & strAnchorInvoiceEntry & "'>" & dtDtl.Rows(j).Item("CurrencyDescr") & " " & Format(dtInvoice.Rows(intLoop).Item("RcptAmount"), "##,##0.00") & "</a>")
                    Response.Write("&nbsp;</td>")

                    ' Waived Amount
                    Response.Write("<td nowrap align='right' valign='top' class='BorderRight" & IIf(intLoop = 0, " BorderTopSilver", " BorderTop") & " XXSmall'>")
                    If dtInvoice.Rows(intLoop).Item("WaivedAmount") > 0 Then Response.Write("<a class='questions' href='" & strAnchorInvoiceEntry & "'>" & dtDtl.Rows(j).Item("CurrencyDescr") & " " & Format(dtInvoice.Rows(intLoop).Item("WaivedAmount"), "##,##0.00") & "</a>")
                    Response.Write("&nbsp;</td>")

                    '' LR
                    'Response.Write("<td  align='left' valign='top' class='BorderRight" & IIf(intLoop = 0, " BorderTopSilver", " BorderTop") & " XXSmall'>")
                    'Response.Write("<a class='questions' href='" & strAnchorInvoiceEntry & "'>" & Trim(dtInvoice.Rows(intLoop).Item("LR")) & "</a>")
                    'Response.Write("&nbsp;</td>")

                    ' BL/AWB No.
                    Response.Write("<td  align='left' valign='top' class='BorderRight" & IIf(intLoop = 0, " BorderTopSilver", " BorderTop") & " XXSmall'>")
                    Response.Write("<a class='questions' href='" & strAnchorAWBEntry & "'>" & Trim(dtInvoice.Rows(intLoop).Item("AwbNo")) & "</a>")
                    Response.Write("&nbsp;</td>")

                    ' Date
                    Response.Write("<td nowrap  align='left' valign='top' class='BorderRight" & IIf(intLoop = 0, " BorderTopSilver", " BorderTop") & " XXSmall'>")
                    Response.Write("<a class='questions' href='" & strAnchorAWBEntry & "'>" & CommonFxn.DateCheck.DateToString(dtInvoice.Rows(intLoop).Item("AWBDate"), intDtFormat, True) & "</a>")
                    Response.Write("&nbsp;</td>")

                    ' Vessel Name
                    Response.Write("<td  align='left' valign='top' class='BorderRight" & IIf(intLoop = 0, " BorderTopSilver", " BorderTop") & " XXSmall'>")
                    Response.Write("<a class='questions' href='" & strAnchorVesselEntry & "'>" & Trim(dtInvoice.Rows(intLoop).Item("VesselDescr")) & "</a>")
                    Response.Write("&nbsp;</td>")

                    ' Vessel Date
                    strValue = ""
                    If Not IsDBNull(dtInvoice.Rows(intLoop).Item("ActETD")) Then
                        strValue = CommonFxn.DateCheck.DateToString(dtInvoice.Rows(intLoop).Item("ActETD"), intDtFormat, True)
                    ElseIf Not IsDBNull(dtInvoice.Rows(intLoop).Item("ActETD")) Then
                        strValue = "" & CommonFxn.DateCheck.DateToString(dtInvoice.Rows(intLoop).Item("ETD"), intDtFormat, True) & "<sup class='ErrorMessage'>*</sup>"
                    End If
                    Response.Write("<td nowrap align='left' valign='top' class='BorderRightSilver" & IIf(intLoop = 0, " BorderTopSilver", " BorderTop") & " XXSmall'>")
                    Response.Write("<a class='questions' href='" & strAnchorVesselEntry & "'>" & Trim(strValue) & "</a>")
                    Response.Write("&nbsp;</td>")

                    ' Remove Checkbox
                    If intLoop = 0 Then
                        If (blnApprove Or blnDelete) Then
                            Response.Write("<td nowrap rowspan='" & dtInvoice.Rows.Count & "' align='center' valign='top' class='BorderRightSilver BorderTopSilver XXSmall'>")
                            Response.Write("<br/><input type='checkbox' id='chkSelect_" & iCheckbox & "' name='chkSelect_" & iCheckbox & "' value='" & dtDtl.Rows(j).Item("pRowID") & "' />")
                            iCheckbox += 1
                            Response.Write("</td>")
                        End If
                    End If

                    strReceiptRowID = Trim(dtDtl.Rows(j).Item("pRowID"))
                    strDebitRowID = Trim(dtInvoice.Rows(intLoop).Item("DNHdrID"))
                    If Trim(dtDtl.Rows(j).Item("Status")) > 0 Then intRework += 1
                Next
            Next

            Response.Write("<tr><td class='FourPX BorderTopSilver' colspan='" & (20 + IIf(blnApprove Or blnDelete, 1, 0)) & "'>&nbsp;</td></tr>")
            Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='" & iCheckbox & "' />")
            Response.Write("</table>")
            ''----------Format Footer------------------------------------------------------
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            'Response.Write("<% If lblErrorMsg.Visible Then %>")
            'Response.Write("<tr>")
            'Response.Write("<td align='left' colspan='2' valign='top' class='BorderLeft BorderBottom'>")
            'Response.Write("<asp:label id='lblErrorMsg' Runat='server' Font-Bold='True' Font-Size='XX-Small' ForeColor='Red'></asp:label>&nbsp;")
            'Response.Write("</td>")
            'Response.Write("</tr>")
            'Response.Write("<%end if%>")
            Response.Write("<tr>")
            Response.Write("<td align='right' valign='middle'>")
            If blnApprove Then
                Response.Write("<input id='btnHold' name='btnHold' class='InputButtonBorder XXSmall' style='width: 60px; height: 20px;text-align:center' value='Hold' runat='server' onclick=" & Chr(34) & "javascript:BulkAction(20,'Hold')" & Chr(34) & "; />&nbsp;")
                Response.Write("<input id='btnCancel' name='btnCancel' class='InputButtonBorder XXSmall' style='width: 60px; height: 20px;text-align:center' value='Cancel' runat='server' onclick=" & Chr(34) & "javascript:BulkAction(50,'Cancel')" & Chr(34) & "; />&nbsp;")
                Response.Write("<input id='btnClose' name='btnClose' class='InputButtonBorder XXSmall' style='width: 60px; height: 20px;text-align:center' value='Close' runat='server' onclick=" & Chr(34) & "javascript:BulkAction(65,'Close')" & Chr(34) & "; />&nbsp;")
            End If
            If blnApprove And intRework > 0 Then
                Response.Write("<input id='btnRework' name='btnRework' class='InputButtonBorder XXSmall' style='width: 60px; height: 20px;text-align:center' value='Rework' runat='server' onclick=" & Chr(34) & "javascript:BulkAction(0,'Rework')" & Chr(34) & "; />&nbsp;")
            End If
            If blnDelete Then
                Response.Write("<input id='btnRemove' name='btnRemove' class='InputButtonBorder XXSmall' style='width: 60px; height: 20px;text-align:center' value='Remove' runat='server' onclick=" & Chr(34) & "javascript:BulkAction(7,'Remove')" & Chr(34) & "; />&nbsp;")
            End If
            Response.Write("&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")
            ' Response.Write("<td nowrap colspan='16' align='right' valign='middle' class='BorderTopSilver questext2'>")
            'btnRework.Visible = intRework > 0 And blnApprove
            'btnHold'.Visible = blnApprove
            'btnCancel.Visible = blnApprove
            'btnClose.Visible = blnApprove
            'btnRemove.Visible = blnDelete

        End Sub
#End Region

#Region " Delete, Cancel, Close, Rework "
        'Protected Sub btnRemove_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnRemove.ServerClick, btnCancel.ServerClick, btnClose.ServerClick, btnHold.ServerClick, btnRework.ServerClick
        '    Dim strTemp, arrCheck() As String
        '    Dim i As Integer

        '    strTemp = Request("chkRemAdd")
        '    If Trim(strTemp) = "" Then Exit Sub
        '    arrCheck = Split(strTemp, ",")
        '    For i = 0 To arrCheck.Length - 1
        '        If UCase(sender.id) = "BTNREMOVE" Then
        '            strTemp = POFxn.RemoveCommissionReceipt(arrCheck(i))
        '        Else
        '            strTemp = POFxn.SaveCommissionReceiptStatus(arrCheck(i), IIf(UCase(sender.id) = "BTNCANCEL", "50", IIf(UCase(sender.id) = "BTNCLOSE", "65", IIf(UCase(sender.id) = "BTNHOLD", "20", "00"))))
        '        End If
        '        strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") _
        '            & IIf(Trim(strTemp) <> "", 0, 1) & "`" & FrontObject.removeZeros(arrCheck(i), 3)
        '    Next
        '    dtDtl = FillData()

        'End Sub

        Private Sub btnBulkUpdate_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnBulkUpdate.ServerClick
            Dim i, iAction, intJobDone As Int16
            Dim strQry, arrCheck(), arrChk(), strTemp As String
            iAction = 0
            strTemp = ""
            iAction = (Request("hdBulkActionType"))
            If iAction < 0 Then Exit Sub

            arrCheck = Split(Trim(Request("hdBulkActionParameter")), "~")
            strQry = sender.id
            For i = 0 To arrCheck.Length - 1
                arrChk = Split(arrCheck(i), "|")
                If Trim(arrChk(0)) = "" Or arrChk.Length < 1 Then Continue For

                'intJobDone = CommonFxn.ExecuteQuery("Begin Tran")
                If iAction = 7 Then

                    strTemp = POFxn.RemoveCommissionReceipt(arrCheck(i))

                ElseIf iAction = 50 Or iAction = 65 Or iAction = 20 Or iAction = 0 Then

                    strTemp = POFxn.SaveCommissionReceiptStatus(arrCheck(i), iAction)

                End If

                'If intJobDone >= 0 Then
                '    CommonFxn.ExecuteQuery("Commit Tran")
                'Else : CommonFxn.ExecuteQuery("Rollback Tran")
                'End If

                'strRemoveStatus = strRemoveStatus & IIf(strRemoveStatus <> "", "|", "") _
                '    & IIf(intJobDone >= 0, 1, 0) & "`" & arrChk(1)

                strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") _
                   & IIf(Trim(strTemp) <> "", 0, 1) & "`" & FrontObject.removeZeros(arrCheck(0), 3)
            Next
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

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")

            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)

            sbScript.Append(" InitJS('COMMISSIONRECEIPTNAV', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            ' ---- Save Values -----------------------------------------------------
            sbScript.Append("function BulkAction(iAction, sAction) {" & vbNewLine)
            sbScript.Append("   var oObj, iLen, str = '';" & vbNewLine)
            sbScript.Append("   iLen = getInteger(GetValueByID('hdCheckBoxCount'));" & vbNewLine)

            sbScript.Append("   " & vbNewLine)
            sbScript.Append("   for( i = 0; i < iLen; i++) {" & vbNewLine)
            sbScript.Append("       oObj = GetObjectByID('chkSelect_' + i);" & vbNewLine)
            sbScript.Append("       if(oObj == null || !oObj.checked) continue;" & vbNewLine)
            sbScript.Append("       " & vbNewLine)
            sbScript.Append("       str += (IsBlank(str) ? '' : '~') + oObj.value;" & vbNewLine)
            sbScript.Append("   } // for " & vbNewLine)
            sbScript.Append("   " & vbNewLine)

            sbScript.Append("   if(IsBlank(str)) { " & vbNewLine)
            sbScript.Append("       alert('Please select at least ONE Name.'); return; }" & vbNewLine)

            sbScript.Append("   if(!confirm('Are you sure to ' + sAction + ' the selected Record?')) return;" & vbNewLine)

            sbScript.Append("   SetValueByID('hdBulkActionType', '', iAction);" & vbNewLine)
            sbScript.Append("   SetValueByID('hdBulkActionParameter', '', str);" & vbNewLine)
            sbScript.Append("   SetAttributeByID('" & btnBulkUpdate.ClientID & "', '', 'click', '');" & vbNewLine)
            sbScript.Append("   return;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' -----------Call Entry-------------------------------------------------
            sbScript.Append("function jsCallEntry()  {" & vbNewLine)

            sbScript.Append("   if(IsBlank(GetValueByID('txtAssoName',''))) return;" & vbNewLine)
            sbScript.Append("   SetValueByID('txtAssoName', '', '');" & vbNewLine)
            sbScript.Append("   var strTempStr=GetValueByID('hdAssoID','').split('|');" & vbNewLine)
            sbScript.Append("   if (strTempStr.length > 1)" & vbNewLine)
            ''CallForm( 'DBNRCPT', '', strTempStr[0], strTempStr[1]);
            sbScript.Append("       jsCallMasterForm('CommissionReceiptEntry','" & strOptionID & "' ,strTempStr[0] ,strTempStr[1],'');" & vbNewLine)
            sbScript.Append("   return;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If Trim(strRemoveStatus) <> "" Then
                sbScript.Append(" setTimeout(" & Chr(34) & "jsShowRemoveList('" & FrontObject.FixURL(Trim(strRemoveStatus), False) & "')" & Chr(34) & ", 500);" & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class

End Namespace